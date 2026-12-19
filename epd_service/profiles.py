"""Per-access-key letter signature profiles stored in the data directory."""

from __future__ import annotations

import json
import os
import threading
from pathlib import Path
from typing import Any

from .intake.directory import store_path

_LOCK = threading.Lock()

PROFILE_FIELDS = (
    "greeting_name",
    "sender_name",
    "sender_position",
    "company",
    "phone",
    "email",
)


def profiles_path() -> Path:
    """Profiles store path. EPD_PROFILES_PATH wins; otherwise next to directory store."""
    raw = (os.environ.get("EPD_PROFILES_PATH") or "").strip()
    if raw:
        return Path(raw)
    return store_path().parent / "profiles.json"


def empty_profile() -> dict[str, str]:
    return {field: "" for field in PROFILE_FIELDS}


def normalize_profile(raw: dict[str, Any] | None) -> dict[str, str]:
    result = empty_profile()
    if not isinstance(raw, dict):
        return result
    for field in PROFILE_FIELDS:
        value = raw.get(field)
        if value is None:
            result[field] = ""
        else:
            result[field] = str(value).strip()
    return result


def profile_is_empty(profile: dict[str, Any] | None) -> bool:
    norm = normalize_profile(profile)
    return not any(norm.values())


def _read_all(path: Path) -> dict[str, dict[str, str]]:
    if not path.exists():
        return {}
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}
    if not isinstance(data, dict):
        return {}
    out: dict[str, dict[str, str]] = {}
    for key, value in data.items():
        if isinstance(key, str) and isinstance(value, dict):
            out[key] = normalize_profile(value)
    return out


def _write_all(path: Path, data: dict[str, dict[str, str]]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_suffix(path.suffix + ".tmp")
    tmp.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    os.replace(tmp, path)


def load_profile(user_id: str | None) -> dict[str, str]:
    if not user_id:
        return empty_profile()
    path = profiles_path()
    with _LOCK:
        all_profiles = _read_all(path)
        return dict(all_profiles.get(user_id) or empty_profile())


def save_profile(user_id: str, raw: dict[str, Any] | None) -> dict[str, str]:
    if not user_id:
        raise ValueError("user_id is required")
    normalized = normalize_profile(raw)
    path = profiles_path()
    with _LOCK:
        all_profiles = _read_all(path)
        all_profiles[user_id] = normalized
        _write_all(path, all_profiles)
    return dict(normalized)
