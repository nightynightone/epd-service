"""Version shown in the page footer and returned by GET /version.

The commit on Railway is ``RAILWAY_GIT_COMMIT_SHA``. Otherwise the value comes
from git, or from ``EPD_GIT_COMMIT`` / ``EPD_BUILT_AT`` written at build time.
A missing piece is the word «неизвестно».
"""

from __future__ import annotations

import os
import subprocess
from datetime import datetime
from pathlib import Path

VERSION = "0.2.2"
UNKNOWN = "неизвестно"
_cached_info: dict | None = None


def reset_info_cache() -> None:
    """Drop the cached footer. Tests call this when they change the environment."""
    global _cached_info
    _cached_info = None


def _git(args: list[str]) -> str:
    root = Path(__file__).resolve().parent.parent
    try:
        output = subprocess.check_output(
            ["git", *args],
            cwd=root,
            text=True,
            timeout=2,
            stderr=subprocess.DEVNULL,
        )
    except (OSError, subprocess.SubprocessError):
        return ""
    return output.strip()


def _short_commit(value: str) -> str:
    text = (value or "").strip()
    if not text:
        return ""
    token = text.split()[0]
    if token.lower() in {UNKNOWN, "unknown"}:
        return UNKNOWN
    return token[:7]


def commit() -> str:
    for key in ("RAILWAY_GIT_COMMIT_SHA", "EPD_GIT_COMMIT", "GIT_COMMIT", "SOURCE_VERSION"):
        found = _short_commit(os.environ.get(key, ""))
        if found:
            return found
    found = _short_commit(_git(["rev-parse", "HEAD"]))
    return found or UNKNOWN


def built_at() -> str:
    """Build or commit date as ``DD.MM.YYYY``."""
    raw = os.environ.get("EPD_BUILT_AT", "").strip()
    if not raw:
        raw = _git(["log", "-1", "--format=%cs"])
    if not raw:
        return UNKNOWN
    cleaned = raw.replace("Z", "+00:00")
    try:
        return datetime.fromisoformat(cleaned).strftime("%d.%m.%Y")
    except ValueError:
        pass
    for pattern in ("%d.%m.%Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(raw[:10], pattern).strftime("%d.%m.%Y")
        except ValueError:
            continue
    return UNKNOWN


def info() -> dict:
    """Version, commit and date. Git runs once per process, not on every request."""
    global _cached_info
    if _cached_info is None:
        _cached_info = {"version": VERSION, "commit": commit(), "built_at": built_at()}
    return dict(_cached_info)


def footer_text() -> str:
    current = info()
    return f"Версия {current['version']} · {current['commit']} · {current['built_at']}"
