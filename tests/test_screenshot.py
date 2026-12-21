"""take_screenshot / process_batch flow with the screen and browser faked."""
import os
from datetime import date

import pytest
from PIL import Image, ImageDraw

import screenshot
from checks import BlankPage, DailyLimitReached, ViewCounter

BLANK = Image.new("RGB", (300, 200), (255, 255, 255))


def chart():
    img = Image.new("RGB", (300, 200), (255, 255, 255))
    d = ImageDraw.Draw(img)
    d.rectangle([0, 0, 300, 50], fill=(20, 40, 90))
    d.rectangle([10, 120, 290, 190], fill=(60, 160, 60))
    return img


@pytest.fixture
def env(tmp_path, monkeypatch):
    monkeypatch.setenv("OUTPUT_DIR", str(tmp_path / "shots"))
    for k in ("WINDOW_SETTLE_DELAY", "REFRESH_WAIT", "CLICK_WAIT", "SEARCH_WAIT", "POST_SCROLL_WAIT"):
        monkeypatch.setenv(k, "0")
    monkeypatch.setenv("SCROLL_DOWN_COUNT", "0")
    monkeypatch.setenv("MAX_RETRIES", "3")
    for k in ("PAYWALL_PHRASES", "SKIP_SYMBOLS", "INDEX_SYMBOLS", "CHART_LEFT", "PAYWALL_CHECK",
              "MAX_CONSECUTIVE_BLANKS", "DAILY_VIEW_LIMIT", "VIEW_COUNT_FILE"):
        monkeypatch.delenv(k, raising=False)
    monkeypatch.setattr(screenshot.time, "sleep", lambda s: None)
    monkeypatch.setattr(screenshot, "bring_window_to_front", lambda kw: True)
    monkeypatch.setattr(screenshot, "get_foreground_title", lambda: "QBTS Put/Call - Barchart.com - Chrome")
    return tmp_path


def fake_screen(monkeypatch, frames, page_text="Put/Call Ratios QBTS 0.62"):
    """frames: list of images returned by successive captures (last one repeats)."""
    frames = list(frames)
    presses = []

    def capture():
        return frames.pop(0) if len(frames) > 1 else frames[0]

    monkeypatch.setattr(screenshot, "capture_screenshot", capture)
    monkeypatch.setattr(screenshot.pyautogui, "press", lambda k: presses.append(k), raising=False)
    text = page_text if callable(page_text) else (lambda: page_text)
    monkeypatch.setattr(screenshot, "read_page_text", text)
    return presses


def saved_files(tmp_path):
    out = tmp_path / "shots"
    return sorted(p for p in out.rglob("*.png")) if out.exists() else []


def counter(tmp_path, limit=20):
    return ViewCounter(str(tmp_path / "views.json"), limit, today=date(2026, 12, 21))


def test_good_page_is_saved_with_timestamp(env, monkeypatch):
    fake_screen(monkeypatch, [chart()])
    path = screenshot.take_screenshot("QBTS", counter=counter(env))
    assert path and os.path.exists(path)
    name = os.path.basename(path)
    assert name.startswith("barchart_QBTS_put_call_ratios_") and name.endswith(".png")
    assert len(name) == len("barchart_QBTS_put_call_ratios_20261221_090000.png")


def test_blank_page_is_not_saved(env, monkeypatch):
    presses = fake_screen(monkeypatch, [BLANK])
    c = counter(env)
    with pytest.raises(BlankPage):
        screenshot.take_screenshot("QBTS", counter=c)
    assert saved_files(env) == []
    assert presses.count("f5") == 2
    assert c.views == 3  # one load + two refreshes


def test_blank_then_good_after_refresh(env, monkeypatch):
    fake_screen(monkeypatch, [BLANK, chart()])
    assert screenshot.take_screenshot("QBTS", counter=counter(env))
    assert len(saved_files(env)) == 1


def test_paywall_text_stops_without_saving(env, monkeypatch):
    fake_screen(monkeypatch, [chart()], page_text="You've reached your page view limit. Sign up")
    with pytest.raises(DailyLimitReached):
        screenshot.take_screenshot("QBTS", counter=counter(env))
    assert saved_files(env) == []


def test_paywall_in_title_stops(env, monkeypatch):
    fake_screen(monkeypatch, [chart()])
    monkeypatch.setattr(screenshot, "get_foreground_title", lambda: "Sign up to continue - Barchart")
    with pytest.raises(DailyLimitReached):
        screenshot.take_screenshot("QBTS", counter=counter(env))


def test_paywall_check_can_be_turned_off(env, monkeypatch):
    monkeypatch.setenv("PAYWALL_CHECK", "false")
    fake_screen(monkeypatch, [chart()], page_text="page view limit")
    assert screenshot.take_screenshot("QBTS", counter=counter(env))


def test_counter_at_limit_does_not_open_page(env, monkeypatch):
    fake_screen(monkeypatch, [chart()])
    navigated = []
    monkeypatch.setattr(screenshot, "search_stock", lambda s: navigated.append(s))
    c = counter(env, limit=2)
    c.record(); c.record()
    with pytest.raises(DailyLimitReached):
        screenshot.take_screenshot("QBTS", counter=c)
    assert navigated == []


def test_batch_stops_at_limit_and_lists_not_run(env, monkeypatch):
    fake_screen(monkeypatch, [chart()])
    monkeypatch.setattr(screenshot, "search_stock", lambda s: None)
    results = screenshot.process_batch(["AAA", "BBB", "CCC", "DDD"], counter=counter(env, limit=2))
    assert results["success"] == ["AAA", "BBB"]
    assert results["not_run"] == ["CCC", "DDD"]
    assert results["failed"] == []
    assert results["stopped"]
    assert len(saved_files(env)) == 2


def test_batch_stops_when_paywall_appears(env, monkeypatch):
    calls = {"n": 0}

    def text():
        calls["n"] += 1
        return "Put/Call Ratios" if calls["n"] <= 1 else "reached your limit of free page views"

    fake_screen(monkeypatch, [chart()], page_text=text)
    monkeypatch.setattr(screenshot, "search_stock", lambda s: None)
    monkeypatch.setenv("SKIP_SYMBOLS", "DDD")
    results = screenshot.process_batch(["AAA", "BBB", "CCC", "DDD"], counter=counter(env))
    assert results["success"] == ["AAA"]
    assert results["not_run"] == ["BBB", "CCC"]
    assert len(saved_files(env)) == 1


def test_batch_stops_after_blanks_in_a_row(env, monkeypatch):
    fake_screen(monkeypatch, [BLANK])
    monkeypatch.setattr(screenshot, "search_stock", lambda s: None)
    results = screenshot.process_batch(["AAA", "BBB", "CCC"], counter=counter(env, limit=0))
    assert results["success"] == []
    assert results["failed"] == ["AAA", "BBB"]
    assert results["not_run"] == ["CCC"]
    assert saved_files(env) == []


def test_missing_symbols_file_is_reported(env, monkeypatch, capsys):
    monkeypatch.setenv("STOCK_SYMBOLS_FILE", str(env / "nope.txt"))
    monkeypatch.setenv("STOCK_SYMBOL", "")
    screenshot.main()
    assert "STOCK_SYMBOLS_FILE not found" in capsys.readouterr().out
