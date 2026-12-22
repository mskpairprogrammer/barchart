import json
import os
from datetime import date, datetime

import pytest
from PIL import Image, ImageDraw

from checks import (
    DEFAULT_PAYWALL_PHRASES,
    DailyLimitReached,
    ViewCounter,
    build_filepath,
    find_paywall_phrase,
    get_paywall_phrases,
    is_screenshot_blank,
)


def chart_like_image():
    img = Image.new("RGB", (400, 300), (255, 255, 255))
    d = ImageDraw.Draw(img)
    d.rectangle([0, 0, 400, 60], fill=(20, 40, 90))
    for x in range(0, 400, 20):
        d.line([x, 280, x + 10, 120 + (x * 7) % 150], fill=(200, 30, 30), width=3)
    d.rectangle([20, 200, 380, 290], fill=(60, 160, 60))
    return img


class TestBlank:
    def test_white_page_is_blank(self):
        assert is_screenshot_blank(Image.new("RGB", (200, 100), (255, 255, 255)))

    def test_flat_grey_overlay_is_blank(self):
        assert is_screenshot_blank(Image.new("RGB", (200, 100), (90, 90, 90)))

    def test_flat_dark_page_is_blank(self):
        assert is_screenshot_blank(Image.new("RGB", (200, 100), (10, 10, 12)))

    def test_chart_is_not_blank(self):
        assert not is_screenshot_blank(chart_like_image())

    def test_rgba_input_works(self):
        assert not is_screenshot_blank(chart_like_image().convert("RGBA"))

    def test_mostly_white_with_small_text_counts_as_blank(self):
        img = Image.new("RGB", (400, 300), (255, 255, 255))
        ImageDraw.Draw(img).text((10, 10), "Loading...", fill=(0, 0, 0))
        assert is_screenshot_blank(img)


class TestPaywall:
    def test_default_phrases_when_unset(self):
        assert get_paywall_phrases(None) == DEFAULT_PAYWALL_PHRASES
        assert get_paywall_phrases("  ") == DEFAULT_PAYWALL_PHRASES

    def test_custom_phrases(self):
        assert get_paywall_phrases("Foo Bar| baz ||") == ["foo bar", "baz"]

    def test_finds_phrase_across_line_breaks_and_case(self):
        text = "QBTS Put/Call Ratios\nYou have reached your\n  PAGE VIEW   limit for today"
        assert find_paywall_phrase(text, DEFAULT_PAYWALL_PHRASES) == "page view limit"

    def test_normal_page_has_no_phrase(self):
        text = "Put/Call Ratios QBTS  Put/Call Volume Ratio 0.62  Put/Call OI Ratio 0.85"
        assert find_paywall_phrase(text, DEFAULT_PAYWALL_PHRASES) is None

    def test_empty_text(self):
        assert find_paywall_phrase("", DEFAULT_PAYWALL_PHRASES) is None
        assert find_paywall_phrase(None, DEFAULT_PAYWALL_PHRASES) is None


class TestViewCounter:
    def test_counts_and_stops_at_limit(self, tmp_path):
        c = ViewCounter(str(tmp_path / "v.json"), limit=3, today=date(2026, 12, 21))
        for _ in range(3):
            c.check()
            c.record()
        assert c.remaining == 0
        with pytest.raises(DailyLimitReached):
            c.check()

    def test_count_survives_restart_same_day(self, tmp_path):
        p = str(tmp_path / "sub" / "v.json")
        c = ViewCounter(p, limit=20, today=date(2026, 12, 21))
        c.record(); c.record()
        again = ViewCounter(p, limit=20, today=date(2026, 12, 21))
        assert again.views == 2 and again.remaining == 18

    def test_new_day_resets(self, tmp_path):
        p = str(tmp_path / "v.json")
        with open(p, "w") as f:
            json.dump({"date": "2026-12-20", "views": 20}, f)
        c = ViewCounter(p, limit=20, today=date(2026, 12, 21))
        assert c.views == 0
        c.check()

    def test_corrupt_file_starts_at_zero(self, tmp_path):
        p = tmp_path / "v.json"
        p.write_text("not json")
        assert ViewCounter(str(p), limit=20).views == 0

    def test_limit_zero_turns_off(self, tmp_path):
        c = ViewCounter(str(tmp_path / "v.json"), limit=0)
        for _ in range(50):
            c.record()
        c.check()
        assert c.remaining is None


class TestFilepath:
    def test_has_timestamp_and_symbol(self):
        p = build_filepath(os.path.join("out", "QBTS"), "barchart", "put_call_ratios",
                           "QBTS", when=datetime(2026, 12, 21, 9, 5, 7))
        assert p == os.path.join("out", "QBTS", "barchart_QBTS_put_call_ratios_20261221_090507.png")

    def test_no_symbol(self):
        p = build_filepath("out", "barchart", "pcr", "", when=datetime(2026, 1, 2, 3, 4, 5))
        assert p == os.path.join("out", "barchart_pcr_20260102_030405.png")

    def test_two_runs_do_not_collide(self):
        a = build_filepath("o", "b", "s", "X", when=datetime(2026, 12, 21, 9, 0, 0))
        b = build_filepath("o", "b", "s", "X", when=datetime(2026, 12, 21, 9, 0, 1))
        assert a != b


def test_real_capture_in_repo_is_not_blank():
    path = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                        "screenshots", "barchart_QBTS_put_call_ratios_20251208_211917.png")
    assert not is_screenshot_blank(Image.open(path))
