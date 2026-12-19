"""Counterparty directory CRUD, Excel (.xlsx) import and UI page (#65)."""

from __future__ import annotations

import io
from pathlib import Path
from typing import Any

from fastapi import APIRouter, File, Form, HTTPException, Query, Request, UploadFile
from fastapi.responses import HTMLResponse
from openpyxl import load_workbook
from pydantic import BaseModel, Field

from ..intake.common import classify_party, compact_edo, digits, fold
from ..intake.directory import (
    COUNTERPARTY_COLUMNS,
    clean,
    ensure_short_name,
    load_directory,
    save_directory,
)
from ..auth import require_work

router = APIRouter()

_ROOT = Path(__file__).resolve().parent.parent.parent
_PAGE_PATH = _ROOT / "directory.html"

EDITABLE_FIELDS = (
    "name",
    "short_name",
    "type",
    "role",
    "inn",
    "kpp",
    "ogrn",
    "address",
    "index",
    "phone",
    "email",
    "contact_person",
    "edo_id",
    "ati_code",
    "signatory_fio",
    "signatory_position",
    "signatory_basis",
    "bank_name",
    "bank_bik",
    "bank_account",
    "bank_corr",
    "contract_number",
    "contract_date",
    "note",
)

_SEARCH_FIELDS = (
    "inn",
    "kpp",
    "name",
    "short_name",
    "role",
    "type",
    "signatory_fio",
    "signatory_position",
    "edo_id",
    "phone",
    "address",
    "ati_code",
    "email",
    "contact_person",
)

_HEADER_MAP = {
    "короткое имя": "short_name",
    "короткое имя (ключ для выпадающего списка)": "short_name",
    "краткое наименование": "short_name",
    "краткое название": "short_name",
    "тип": "type",
    "тип: юл / ип / фл": "type",
    "опф": "type",
    "роль": "role",
    "полное название": "name",
    "полное наименование": "name",
    "наименование": "name",
    "название": "name",
    "организация": "name",
    "компания": "name",
    "контрагент": "name",
    "инн": "inn",
    "кпп": "kpp",
    "огрн": "ogrn",
    "огрнип": "ogrn",
    "огрн / огрнип": "ogrn",
    "огрн/огрнип": "ogrn",
    "адрес": "address",
    "адрес юридический": "address",
    "юридический адрес": "address",
    "юр. адрес": "address",
    "юр адрес": "address",
    "индекс": "index",
    "телефон": "phone",
    "тел": "phone",
    "тел.": "phone",
    "e-mail": "email",
    "email": "email",
    "почта": "email",
    "контактное лицо": "contact_person",
    "контакт": "contact_person",
    "2bm-id (ящик эдо)": "edo_id",
    "2bm-id": "edo_id",
    "эдо id": "edo_id",
    "эдо": "edo_id",
    "id эдо": "edo_id",
    "идентификатор эдо": "edo_id",
    "код ати": "ati_code",
    "код в ати": "ati_code",
    "ати": "ati_code",
    "расчетный счет": "bank_account",
    "р/с": "bank_account",
    "банк": "bank_name",
    "бик": "bank_bik",
    "корр. счет": "bank_corr",
    "к/с": "bank_corr",
    "подписант": "signatory_fio",
    "подписант фио": "signatory_fio",
    "подписант фио (полностью)": "signatory_fio",
    "фио подписанта": "signatory_fio",
    "должность": "signatory_position",
    "должность подписанта": "signatory_position",
    "основание": "signatory_basis",
    "основание (укэп / мчд)": "signatory_basis",
    "основание подписанта": "signatory_basis",
    "договор": "contract_number",
    "номер договора": "contract_number",
    "дата договора": "contract_date",
    "примечание": "note",
    "откуда данные": "note",
}


class PartyPayload(BaseModel):
    fields: dict[str, Any] = Field(default_factory=dict)


@router.get("/directory/", include_in_schema=False)
@router.get("/directory")
def directory_page():
    if not _PAGE_PATH.exists():
        raise HTTPException(status_code=404, detail="Страница справочника не найдена.")
    return HTMLResponse(
        _PAGE_PATH.read_text(encoding="utf-8"),
        headers={"Cache-Control": "no-store"},
    )


@router.get("/api/directory/parties")
def list_parties(request: Request, q: str = Query("")):
    require_work(request)
    directory = load_directory()
    parties = directory.get("counterparties") or []
    needle = fold(q)
    items = []
    for idx, party in enumerate(parties):
        if not isinstance(party, dict):
            continue
        if needle:
            haystack = " ".join(fold(str(party.get(f) or "")) for f in _SEARCH_FIELDS)
            if needle not in haystack:
                continue
        entry = {k: party.get(k, "") for k in EDITABLE_FIELDS if party.get(k) not in (None, "")}
        entry["_index"] = idx
        items.append(entry)
    return {"total": len(parties), "matched": len(items), "items": items}


@router.post("/api/directory/parties")
def create_party(body: PartyPayload, request: Request):
    require_work(request)
    directory = load_directory()
    parties = directory.setdefault("counterparties", [])
    record = _sanitize_party(body.fields)
    if not record.get("name") and not record.get("inn"):
        raise HTTPException(status_code=400, detail="Укажите хотя бы наименование или ИНН.")
    inn = digits(record.get("inn") or "")
    if inn:
        for existing in parties:
            if digits(existing.get("inn") or "") == inn:
                raise HTTPException(status_code=409, detail=f"Контрагент с ИНН {inn} уже есть в справочнике.")
    if not record.get("type"):
        record["type"] = classify_party(record.get("name", ""), record.get("inn", ""))
    if not record.get("short_name"):
        record["short_name"] = ensure_short_name(record, parties)
    parties.append(record)
    save_directory(directory)
    return {"status": "created", "index": len(parties) - 1, "party": record}


@router.put("/api/directory/parties/{idx}")
def edit_party(idx: int, body: PartyPayload, request: Request):
    require_work(request)
    directory = load_directory()
    parties = directory.setdefault("counterparties", [])
    if idx < 0 or idx >= len(parties):
        raise HTTPException(status_code=404, detail="Запись контрагента не найдена.")
    updated = dict(parties[idx])
    for key in EDITABLE_FIELDS:
        if key not in body.fields:
            continue
        val = _normalize_field(key, body.fields[key])
        if val:
            updated[key] = val
        else:
            updated.pop(key, None)
    if not updated.get("name") and not updated.get("inn"):
        raise HTTPException(status_code=400, detail="У записи должны остаться наименование или ИНН.")
    if not updated.get("short_name"):
        others = [p for i, p in enumerate(parties) if i != idx]
        updated["short_name"] = ensure_short_name(updated, others)
    parties[idx] = updated
    save_directory(directory)
    return {"status": "updated", "index": idx, "party": updated}


@router.delete("/api/directory/parties/{idx}")
def delete_party(idx: int, request: Request):
    require_work(request)
    directory = load_directory()
    parties = directory.setdefault("counterparties", [])
    if idx < 0 or idx >= len(parties):
        raise HTTPException(status_code=404, detail="Запись контрагента не найдена.")
    removed = parties.pop(idx)
    save_directory(directory)
    return {"status": "deleted", "index": idx, "removed": removed.get("name") or removed.get("short_name") or "", "remaining": len(parties)}


@router.post("/api/directory/import/preview")
async def preview_import(request: Request, file: UploadFile = File(...)):
    require_work(request)
    data = await file.read()
    parsed = parse_counterparties_excel(data)
    directory = load_directory()
    existing_inns = {digits(p.get("inn") or "") for p in (directory.get("counterparties") or []) if digits(p.get("inn") or "")}
    existing_names = {fold(p.get("name") or "") for p in (directory.get("counterparties") or []) if p.get("name")}

    rows = []
    new_count = 0
    existing_count = 0
    for rec in parsed["records"]:
        inn = digits(rec.get("inn") or "")
        matched = (inn in existing_inns) if inn else (fold(rec.get("name") or "") in existing_names)
        status = "existing" if matched else "new"
        if matched:
            existing_count += 1
        else:
            new_count += 1
        rows.append({
            "status": status,
            "inn": rec.get("inn", ""),
            "kpp": rec.get("kpp", ""),
            "name": rec.get("name") or rec.get("short_name") or "",
            "role": rec.get("role", ""),
            "phone": rec.get("phone", ""),
            "edo_id": rec.get("edo_id", ""),
            "ati_code": rec.get("ati_code", ""),
            "signatory_fio": rec.get("signatory_fio", ""),
            "fields": sorted(rec.keys()),
        })

    return {
        "sheet": parsed["sheet"],
        "recognized_columns": parsed["recognized_columns"],
        "total_rows": len(rows),
        "new_count": new_count,
        "existing_count": existing_count,
        "warnings": parsed["warnings"],
        "rows": rows,
    }


@router.post("/api/directory/import/apply")
async def apply_import(
    request: Request,
    file: UploadFile = File(...),
    mode: str = Form("skip"),
):
    require_work(request)
    mode_norm = (mode or "skip").strip().lower()
    if mode_norm not in {"skip", "overwrite"}:
        raise HTTPException(status_code=400, detail="Режим импорта должен быть skip или overwrite.")
    data = await file.read()
    parsed = parse_counterparties_excel(data)
    directory = load_directory()
    parties = directory.setdefault("counterparties", [])

    by_inn: dict[str, int] = {}
    by_name: dict[str, int] = {}
    for i, item in enumerate(parties):
        inn = digits(item.get("inn") or "")
        if inn:
            by_inn[inn] = i
        nm = fold(item.get("name") or "")
        if nm:
            by_name[nm] = i

    added = 0
    updated = 0
    skipped = 0

    for rec in parsed["records"]:
        inn = digits(rec.get("inn") or "")
        nm = fold(rec.get("name") or "")
        hit = by_inn.get(inn) if inn else by_name.get(nm)
        if hit is None:
            new_rec = dict(rec)
            if not new_rec.get("type"):
                new_rec["type"] = classify_party(new_rec.get("name", ""), new_rec.get("inn", ""))
            if not new_rec.get("short_name"):
                new_rec["short_name"] = ensure_short_name(new_rec, parties)
            parties.append(new_rec)
            idx = len(parties) - 1
            if inn:
                by_inn[inn] = idx
            if nm:
                by_name[nm] = idx
            added += 1
        elif mode_norm == "skip":
            skipped += 1
        else:
            target = dict(parties[hit])
            for key, val in rec.items():
                if val not in (None, ""):
                    target[key] = val
            if not target.get("short_name"):
                others = [p for i, p in enumerate(parties) if i != hit]
                target["short_name"] = ensure_short_name(target, others)
            parties[hit] = target
            updated += 1

    save_directory(directory)
    return {
        "status": "imported",
        "mode": mode_norm,
        "added": added,
        "updated": updated,
        "skipped": skipped,
        "total": len(parties),
        "warnings": parsed["warnings"],
    }


def parse_counterparties_excel(blob: bytes) -> dict:
    """Parse counterparties from an .xlsx/.xlsm workbook (UFZ 'Контрагенты' or generic table)."""
    try:
        wb = load_workbook(io.BytesIO(blob), data_only=True, read_only=True)
    except Exception as exc:
        raise HTTPException(status_code=400, detail=f"Не удалось открыть файл Excel (.xlsx): {exc}") from exc

    warnings: list[str] = []
    try:
        sheet = wb["Контрагенты"] if "Контрагенты" in wb.sheetnames else wb.active
        sheet_name = sheet.title
        rows_iter = sheet.iter_rows(values_only=True)
        header_row = next(rows_iter, None)
        if not header_row:
            raise HTTPException(status_code=400, detail="Лист Excel пуст.")

        col_map: dict[int, str] = {}
        for idx, raw_cell in enumerate(header_row):
            label = fold(str(raw_cell or "")).strip(" :;")
            if not label:
                continue
            mapped = _HEADER_MAP.get(label)
            if not mapped:
                for key, target in _HEADER_MAP.items():
                    if key in label and len(key) >= 4:
                        mapped = target
                        break
            if mapped and mapped not in col_map.values():
                col_map[idx] = mapped

        # Fallback for our UFZ 'Контрагенты' sheet if headers were edited
        if not col_map and sheet_name == "Контрагенты":
            for idx, (_letter, field) in enumerate(COUNTERPARTY_COLUMNS):
                if field in EDITABLE_FIELDS:
                    col_map[idx] = field

        if not col_map or not ({"inn", "name", "short_name"} & set(col_map.values())):
            raise HTTPException(
                status_code=400,
                detail="Не найдены колонки с ИНН или Наименованием. Проверьте заголовки первой строки.",
            )

        records: list[dict] = []
        for row_num, row in enumerate(rows_iter, start=2):
            if not row or all(cell in (None, "") for cell in row):
                continue
            rec: dict[str, str] = {}
            for col_idx, field in col_map.items():
                if col_idx >= len(row):
                    continue
                val = _normalize_field(field, row[col_idx])
                if val:
                    rec[field] = val
            if not rec.get("name") and not rec.get("inn") and not rec.get("short_name"):
                warnings.append(f"Строка {row_num} пропущена: нет ИНН и наименования.")
                continue
            if not rec.get("name") and rec.get("short_name"):
                rec["name"] = rec["short_name"]
            records.append(rec)

        return {
            "sheet": sheet_name,
            "recognized_columns": [col_map[i] for i in sorted(col_map)],
            "records": records,
            "warnings": warnings,
        }
    finally:
        wb.close()


def _normalize_field(key: str, value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        text = str(int(value))
    elif hasattr(value, "strftime"):
        text = value.strftime("%Y-%m-%d")
    else:
        text = clean(value)
    if not text:
        return ""
    if key == "inn":
        return digits(text)[:12]
    if key == "kpp":
        return digits(text)[:9]
    if key == "ogrn":
        return digits(text)[:15]
    if key == "ati_code":
        return digits(text)
    if key == "edo_id":
        return compact_edo(text)
    return text


def _sanitize_party(fields: dict[str, Any]) -> dict[str, str]:
    rec: dict[str, str] = {}
    for key in EDITABLE_FIELDS:
        if key not in fields:
            continue
        val = _normalize_field(key, fields[key])
        if val:
            rec[key] = val
    return rec
