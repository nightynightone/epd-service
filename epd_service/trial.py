"""Timing of a short trial: import to download, and which field codes changed.

The log stores field codes and timestamps only. It does not store values,
names, or documents.
"""

from __future__ import annotations

import json
import os
import re
import threading
import time
import uuid
from pathlib import Path

_LOCK = threading.Lock()
_CODE = re.compile(r"^[a-z][a-z0-9_.]{0,80}$")


def trial_path() -> Path:
    raw = (os.environ.get("EPD_TRIAL_PATH") or "").strip()
    if raw:
        return Path(raw)
    from .intake.directory import store_path

    return store_path().with_name("trial_log.json")


def start_trial() -> str:
    item = {
        "id": uuid.uuid4().hex,
        "imported_at": time.time(),
        "downloaded_at": None,
        "seconds": None,
        "document": "",
        "changed": [],
    }
    with _LOCK:
        rows = _read()
        rows.append(item)
        _write(rows)
    return item["id"]


def finish_trial(trial_id: str, changed: list[str] | None, document: str) -> None:
    code = (trial_id or "").strip()
    if not code:
        return
    codes = []
    for item in changed or []:
        text = str(item or "").strip()
        if _CODE.fullmatch(text) and text not in codes:
            codes.append(text)
        if len(codes) == 40:
            break
    kind = document if document in {"pe1", "ezz", "etrn", "xlsm"} else ""
    with _LOCK:
        rows = _read()
        for item in rows:
            if item.get("id") != code:
                continue
            downloaded = time.time()
            item["downloaded_at"] = downloaded
            imported = item.get("imported_at") or downloaded
            item["seconds"] = round(downloaded - float(imported), 3)
            item["document"] = kind
            item["changed"] = codes
            break
        _write(rows)


def export_rows() -> list[dict]:
    with _LOCK:
        rows = _read()
    exported = []
    for item in rows:
        exported.append({
            "id": item.get("id") or "",
            "imported_at": item.get("imported_at"),
            "downloaded_at": item.get("downloaded_at"),
            "seconds": item.get("seconds"),
            "document": item.get("document") or "",
            "changed": list(item.get("changed") or []),
        })
    return exported


def export_csv() -> str:
    lines = ["id,imported_at,downloaded_at,seconds,document,changed"]
    for item in export_rows():
        changed = ";".join(item["changed"])
        seconds = "" if item["seconds"] is None else item["seconds"]
        downloaded = "" if item["downloaded_at"] is None else item["downloaded_at"]
        lines.append(
            f"{item['id']},{item['imported_at']},{downloaded},{seconds},{item['document']},{changed}"
        )
    return "\n".join(lines) + "\n"


def _read() -> list[dict]:
    path = trial_path()
    if not path.is_file():
        return []
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return []
    if not isinstance(data, list):
        return []
    return [item for item in data if isinstance(item, dict)]


def _write(rows: list[dict]) -> None:
    path = trial_path()
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(rows, ensure_ascii=False), encoding="utf-8")
