"""Regression and end-to-end tests for counterparty directory UI, CRUD and Excel import (#65).

All companies, people, addresses and codes here are fictional.
"""

import io
import json
from pathlib import Path

import openpyxl
from fastapi.testclient import TestClient

from epd_service.api.main import app
from tests.session_login import login_work

ROOT = Path(__file__).resolve().parent.parent


def _isolated_store(tmp_path: Path, monkeypatch, initial: list[dict] | None = None) -> Path:
    store = tmp_path / "directory_store.json"
    store.write_text(
        json.dumps({"counterparties": list(initial or []), "drivers": []}, ensure_ascii=False),
        encoding="utf-8",
    )
    monkeypatch.setenv("EPD_DIRECTORY_PATH", str(store))
    return store


def _make_xlsx(rows: list[list], sheet_name: str = "Лист1") -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet_name
    for row in rows:
        ws.append(row)
    buf = io.BytesIO()
    wb.save(buf)
    wb.close()
    return buf.getvalue()


def test_directory_api_requires_work_auth(tmp_path, monkeypatch):
    _isolated_store(tmp_path, monkeypatch)
    from epd_service.auth import TOKEN_ENV
    monkeypatch.setenv(TOKEN_ENV, "secret-test-token")
    client = TestClient(app)

    assert client.get("/api/directory/parties").status_code == 401
    assert client.post("/api/directory/parties", json={"fields": {"name": "ООО «ПРИМЕР»"}}).status_code == 401
    assert client.put("/api/directory/parties/0", json={"fields": {"name": "ООО «ПРИМЕР»"}}).status_code == 401
    assert client.delete("/api/directory/parties/0").status_code == 401
    xlsx = _make_xlsx([["ИНН", "Наименование"], ["9696000180", "ООО «ПРИМЕР»"]])
    assert client.post(
        "/api/directory/import/preview",
        files={"file": ("parties.xlsx", xlsx, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")},
    ).status_code == 401
    assert client.post(
        "/api/directory/import/apply",
        files={"file": ("parties.xlsx", xlsx, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")},
        data={"mode": "skip"},
    ).status_code == 401


def test_directory_crud_and_search(tmp_path, monkeypatch):
    _isolated_store(tmp_path, monkeypatch, [
        {
            "name": "ООО «ПРИМЕР»",
            "short_name": "ПРИМЕР",
            "inn": "9696000180",
            "kpp": "969601001",
            "role": "Заказчик",
            "phone": "+7-000-000-00-01",
            "address": "190000, г. Примерск, ул. Учебная, д. 1",
            "edo_id": "2BM-9696000180-969601001-TEST",
            "signatory_fio": "Образцов Пётр Учебнович",
            "ati_code": "111222",
        },
    ])
    client = TestClient(app)
    login_work(client, monkeypatch)

    # Search by INN, ATI, signatory, role, EDO
    for q in ("9696000180", "111222", "Образцов", "Заказчик", "2BM-9696000180", "Учебная"):
        res = client.get("/api/directory/parties", params={"q": q})
        assert res.status_code == 200
        assert res.json()["matched"] == 1

    assert client.get("/api/directory/parties", params={"q": "несуществующий"}).json()["matched"] == 0

    # Create new party
    created = client.post("/api/directory/parties", json={
        "fields": {
            "name": "ООО «Образец-Перевозчик»",
            "inn": "9696000254",
            "role": "Перевозчик",
            "ati_code": "777888",
            "phone": "+7-000-000-00-02",
        },
    })
    assert created.status_code == 200
    idx = created.json()["index"]
    assert created.json()["party"]["ati_code"] == "777888"

    # Duplicate INN rejected with 409
    dup = client.post("/api/directory/parties", json={"fields": {"name": "Дубль", "inn": "9696000254"}})
    assert dup.status_code == 409

    # Edit party
    edited = client.put(f"/api/directory/parties/{idx}", json={
        "fields": {
            "signatory_fio": "Примернов Иван Сергеевич",
            "ati_code": "999000",
            "phone": "",  # clear phone
        },
    })
    assert edited.status_code == 200
    assert edited.json()["party"]["ati_code"] == "999000"
    assert edited.json()["party"]["signatory_fio"] == "Примернов Иван Сергеевич"
    assert "phone" not in edited.json()["party"]

    # Delete party
    deleted = client.delete(f"/api/directory/parties/{idx}")
    assert deleted.status_code == 200
    assert deleted.json()["remaining"] == 1


def test_directory_excel_import_preview_skip_and_overwrite(tmp_path, monkeypatch):
    store = _isolated_store(tmp_path, monkeypatch, [
        {
            "name": "ООО «ПРИМЕР»",
            "short_name": "ПРИМЕР",
            "inn": "9696000180",
            "phone": "+7-000-000-00-01",
            "ati_code": "111111",
        },
    ])
    client = TestClient(app)
    login_work(client, monkeypatch)

    xlsx = _make_xlsx([
        ["ИНН", "КПП", "Наименование", "Адрес", "Телефон", "ЭДО ID", "Подписант", "Должность", "Код АТИ"],
        ["9696000180", "969601001", "ООО «ПРИМЕР» (обновлённый)", "190000, г. Примерск, д. 10", "+7-000-000-00-99", "2BM-9696000180-969601001-TEST", "Образцов И.И.", "Директор", "222222"],
        ["9696000333", "969603001", "ООО «Образец-Новый»", "190001, г. Образцов, д. 5", "+7-000-000-00-03", "", "Примернов П.П.", "Менеджер", "333333"],
    ])
    file_tuple = ("parties.xlsx", xlsx, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

    # 1. Preview does not modify store
    prev = client.post("/api/directory/import/preview", files={"file": file_tuple})
    assert prev.status_code == 200
    pdata = prev.json()
    assert pdata["total_rows"] == 2
    assert pdata["new_count"] == 1
    assert pdata["existing_count"] == 1
    assert "inn" in pdata["recognized_columns"]
    assert "ati_code" in pdata["recognized_columns"]
    assert len(json.loads(store.read_text(encoding="utf-8"))["counterparties"]) == 1

    # 2. Apply with mode=skip (default): adds new, keeps existing untouched
    res_skip = client.post("/api/directory/import/apply", files={"file": file_tuple}, data={"mode": "skip"})
    assert res_skip.status_code == 200
    sdata = res_skip.json()
    assert sdata["added"] == 1
    assert sdata["skipped"] == 1
    assert sdata["updated"] == 0
    saved = json.loads(store.read_text(encoding="utf-8"))["counterparties"]
    existing = next(p for p in saved if p["inn"] == "9696000180")
    assert existing["ati_code"] == "111111"
    assert existing["phone"] == "+7-000-000-00-01"

    # 3. Apply with mode=overwrite: updates existing
    res_ow = client.post("/api/directory/import/apply", files={"file": file_tuple}, data={"mode": "overwrite"})
    assert res_ow.status_code == 200
    odata = res_ow.json()
    assert odata["updated"] == 2
    assert odata["added"] == 0
    saved2 = json.loads(store.read_text(encoding="utf-8"))["counterparties"]
    updated = next(p for p in saved2 if p["inn"] == "9696000180")
    assert updated["ati_code"] == "222222"
    assert updated["phone"] == "+7-000-000-00-99"
    assert updated["signatory_fio"] == "Образцов И.И."


def test_directory_ui_page_navigation_and_dockerfile():
    client = TestClient(app)
    res = client.get("/directory")
    assert res.status_code == 200
    html = res.text
    assert "/theme.css" in html
    assert "Справочник контрагентов" in html
    assert 'id="import-file"' in html
    assert 'id="btn-preview"' in html
    assert 'id="btn-apply-import"' in html

    # Navigation tab on /intake, /excel, /directory — NOT on public /client
    assert 'href="/directory"' in (ROOT / "intake.html").read_text(encoding="utf-8")
    assert 'href="/directory"' in (ROOT / "excel_to_xml.html").read_text(encoding="utf-8")
    assert 'href="/directory"' not in (ROOT / "client.html").read_text(encoding="utf-8")

    # Dockerfile copies directory.html
    assert "directory.html" in (ROOT / "Dockerfile").read_text(encoding="utf-8")


def test_directory_layout_regressions():
    html = (ROOT / "directory.html").read_text(encoding="utf-8")
    theme = (ROOT / "theme.css").read_text(encoding="utf-8")
    # one add button, editor is a modal with sticky actions
    assert "btn-new-top" not in html
    assert html.count('id="btn-new"') == 1
    assert 'class="dir-modal" id="editor-card"' in html
    assert "dir-form-actions" in html
    # directory styles outrank theme page-excel rules
    assert "body.epd-linear.page-directory .dir-mode-row label" in html
    # every text-like input on page-excel pages is styled (not only type=text)
    assert 'body.epd-linear.page-excel input:not([type="checkbox"]):not([type="radio"]):not([type="file"])' in theme
    # app bar tabs wrap instead of clipping on phones
    assert "white-space: normal" in theme.split("App bar on phones")[1]


def test_intake_profile_and_defaults_are_separate_cards():
    html = (ROOT / "intake.html").read_text(encoding="utf-8")
    theme = (ROOT / "theme.css").read_text(encoding="utf-8")
    profile = html.index('<details id="profile-panel"')
    defaults = html.index('<details id="defaults-panel"')
    assert html.index("</details>", profile) < defaults  # siblings, not nested
    assert "body.epd-linear.page-intake #profile-panel,\nbody.epd-linear.page-intake #defaults-panel {" in theme
    assert "#profile-form .grid" in theme
