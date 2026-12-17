"""The operating company's own requisites.

One object, set by the operator. An empty profile does not stand in for a
company: no name, tax id, or ЭДО id is filled in here.
"""

from __future__ import annotations

import json
import os
from pathlib import Path

from .intake.common import digits

PROFILE_FIELDS = (
    "name",
    "short_name",
    "type",
    "inn",
    "kpp",
    "ogrn",
    "ati_code",
    "address",
    "index",
    "phone",
    "email",
    "contact_person",
    "edo_id",
    "signatory_fio",
    "signatory_position",
    "signatory_basis",
    "bank_name",
    "bank_bik",
    "bank_account",
    "bank_corr",
)

# The format's own mark for "no operator", not an invented box id.
MISSING_BOX_ID = "000"


def company_profile() -> dict:
    """Read ``EPD_COMPANY_PROFILE``: a JSON object, or a path to a JSON file.

    Missing variable means an empty profile. A value that is not a JSON object
    raises ``ValueError`` so a typo does not silently export the wrong company.
    """
    raw = (os.environ.get("EPD_COMPANY_PROFILE") or "").strip()
    if not raw:
        return {}
    if raw.startswith("{"):
        try:
            data = json.loads(raw)
        except json.JSONDecodeError as exc:
            raise ValueError("EPD_COMPANY_PROFILE: нужен JSON-объект") from exc
    else:
        path = Path(raw)
        if not path.is_file():
            raise ValueError("EPD_COMPANY_PROFILE: файл не найден")
        try:
            data = json.loads(path.read_text(encoding="utf-8"))
        except json.JSONDecodeError as exc:
            raise ValueError("EPD_COMPANY_PROFILE: файл не JSON-объект") from exc
    if not isinstance(data, dict):
        raise ValueError("EPD_COMPANY_PROFILE: нужен JSON-объект")
    profile = {}
    for key in PROFILE_FIELDS:
        text = str(data.get(key) or "").strip()
        if text:
            profile[key] = text
    return profile


def party_from_profile(parties: list[dict] | None) -> dict:
    """The profile, filled out from the directory row with the same INN.

    The directory row is used only when the profile itself names that INN.
    Nothing is chosen by a hardcoded name, and the first directory row is
    never treated as the company.
    """
    profile = company_profile()
    if not profile:
        return {}
    inn = digits(profile.get("inn"))
    base = {}
    if inn:
        for item in parties or []:
            if digits(item.get("inn")) == inn:
                base = dict(item)
                break
    if not base and not profile.get("name") and not profile.get("inn"):
        return {}
    merged = dict(base)
    for key, value in profile.items():
        merged[key] = value
    return merged


def box_id(value: str | None) -> str:
    text = (value or "").strip()
    return text or MISSING_BOX_ID
