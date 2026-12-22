"""
Pure helper logic for screenshot.py.

Nothing in here touches the screen, the mouse or Windows APIs, so it can be
unit tested on any machine.
"""

import json
import os
from datetime import date, datetime

from PIL import Image, ImageStat


# Phrases that mean Barchart is showing its page-view limit / sign-up wall
# instead of the put-call page. Matched case-insensitively against the page
# text and the window title. Override with PAYWALL_PHRASES in .env
# (separate phrases with '|').
DEFAULT_PAYWALL_PHRASES = [
    "page view limit",
    "reached your limit",
    "reached the limit",
    "free page views",
    "out of free",
    "log in or sign up to continue",
    "sign up to continue",
    "upgrade to continue",
]


class DailyLimitReached(Exception):
    """Barchart's daily page-view limit was hit; later pages will be paywalled."""


class BlankPage(Exception):
    """The page stayed blank after every retry, so nothing was saved."""


def is_screenshot_blank(image: Image.Image,
                        white_threshold: float = 240.0,
                        flat_stddev: float = 6.0) -> bool:
    """
    True when the screenshot has nothing useful in it.

    Two cases count as blank:
    - mostly white (every RGB channel mean above white_threshold), or
    - almost one flat colour (every RGB channel's spread below flat_stddev),
      such as a grey or dark overlay with no chart.
    """
    try:
        stat = ImageStat.Stat(image.convert("RGB"))
    except Exception:
        return False
    means = stat.mean[:3]
    spreads = stat.stddev[:3]
    if all(m > white_threshold for m in means):
        return True
    if all(s < flat_stddev for s in spreads):
        return True
    return False


def get_paywall_phrases(raw: str | None) -> list[str]:
    """Parse PAYWALL_PHRASES ('|' separated); fall back to the defaults."""
    if raw is None or not raw.strip():
        return list(DEFAULT_PAYWALL_PHRASES)
    return [p.strip().lower() for p in raw.split("|") if p.strip()]


def find_paywall_phrase(text: str | None, phrases: list[str]) -> str | None:
    """Return the first paywall phrase found in text, or None."""
    if not text:
        return None
    lowered = " ".join(text.lower().split())
    for phrase in phrases:
        if phrase and phrase.lower() in lowered:
            return phrase
    return None


class ViewCounter:
    """
    Counts Barchart page loads per calendar day in a small JSON file, so a
    run can stop before it goes past the free daily limit.

    limit <= 0 turns the counter off (for example with a paid account).
    """

    def __init__(self, path: str, limit: int, today: date | None = None):
        self.path = path
        self.limit = limit
        self.today = (today or date.today()).isoformat()
        self.views = self._load()

    def _load(self) -> int:
        try:
            with open(self.path, "r", encoding="utf-8") as f:
                data = json.load(f)
            if data.get("date") == self.today:
                return int(data.get("views", 0))
        except (OSError, ValueError, TypeError, AttributeError):
            pass
        return 0

    def _save(self) -> None:
        folder = os.path.dirname(self.path)
        if folder:
            os.makedirs(folder, exist_ok=True)
        with open(self.path, "w", encoding="utf-8") as f:
            json.dump({"date": self.today, "views": self.views}, f)

    @property
    def enabled(self) -> bool:
        return self.limit > 0

    @property
    def remaining(self) -> int | None:
        if not self.enabled:
            return None
        return max(self.limit - self.views, 0)

    def check(self) -> None:
        """Raise DailyLimitReached if another page load would pass the limit."""
        if self.enabled and self.views >= self.limit:
            raise DailyLimitReached(
                f"{self.views} Barchart page views used today "
                f"(limit {self.limit}). Stopping before the paywall."
            )

    def record(self) -> None:
        """Count one page load (navigation or refresh)."""
        self.views += 1
        try:
            self._save()
        except OSError as e:
            print(f"  [WARN] Could not save view count: {e}")


def build_filepath(output_dir: str, prefix: str, suffix: str,
                   symbol: str | None, when: datetime | None = None) -> str:
    """Screenshot path with a timestamp, so runs don't overwrite each other."""
    stamp = (when or datetime.now()).strftime("%Y%m%d_%H%M%S")
    symbol_part = f"{symbol}_" if symbol else ""
    return os.path.join(output_dir, f"{prefix}_{symbol_part}{suffix}_{stamp}.png")
