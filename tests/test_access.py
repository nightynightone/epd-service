"""Public demo stays off the real directory. An export carries one trip."""

import io
import zipfile

from fastapi.testclient import TestClient

from epd_service.api.main import app, shipments
from epd_service.intake.directory import SEED_PATH, load_directory
from tests.session_login import WORK_TOKEN, login_work

SEED_PLATE = "К788РВ147"
SEED_PASSPORT = "843572"


def test_directory_is_closed_without_a_token(monkeypatch, tmp_path):
    monkeypatch.delenv("EPD_AUTH_TOKEN", raising=False)
    monkeypatch.setenv("EPD_DIRECTORY_PATH", str(tmp_path / "directory.json"))
    shipments.clear()
    with TestClient(app) as client:
        assert client.get("/intake/directory").status_code == 503
        refused = client.post("/login", data={"password": "anything"})
        assert refused.status_code == 503
        assert "EPD_AUTH_TOKEN" in refused.json()["detail"]
        assert client.put("/intake/directory", json={"counterparties": [], "drivers": []}).status_code == 503
        assert client.get("/shipments/1").status_code == 503
    assert not (tmp_path / "directory.json").exists()


def test_wrong_password_and_demo_do_not_reveal_drivers(monkeypatch, tmp_path):
    monkeypatch.setenv("EPD_AUTH_TOKEN", WORK_TOKEN)
    monkeypatch.setenv("EPD_DIRECTORY_PATH", str(tmp_path / "directory.json"))
    shipments.clear()
    with TestClient(app) as client:
        page = client.get("/intake")
        assert page.status_code == 200
        assert "Образцов" in page.text
        assert SEED_PLATE not in page.text
        assert client.post("/login", data={"password": "nope"}).status_code == 401
        assert client.get("/intake/directory").status_code == 401
        session = client.get("/intake/session").json()
        assert session["mode"] == "demo"
        demo = client.get("/intake/demo").json()
        assert demo["drivers"][0]["plate"] == "А000АА00"
        assert SEED_PLATE not in str(demo)
        forwarder = client.get("/client/forwarder").json()["party"]
        assert forwarder["name"] == "ООО «Образец-экспедитор»"
        assert "inn" not in forwarder
        assert "phone" not in forwarder
        review = client.post("/intake/review", json={
            "doc_number": "ОБРАЗЕЦ-1",
            "parties": {"client": {"name": "ООО «Образец-заказчик»"}},
            "driver": {"last_name": "Образцов", "plate": "А000АА00"},
            "shipment": {"cargo.name": "образец"},
        })
        assert review.status_code == 200
        assert not (tmp_path / "directory.json").exists()
        xlsm = client.post("/intake/xlsm", json={
            "doc_number": "ОБРАЗЕЦ-1",
            "parties": {"client": {"name": "ООО «Образец-заказчик»", "short_name": "Образец-заказчик"}},
            "driver": {"last_name": "Образцов", "first_name": "Пётр", "plate": "А000АА00"},
            "shipment": {"cargo.name": "образец"},
        })
        assert xlsm.status_code == 200
        packed = _unzipped(xlsm.content)
        assert SEED_PLATE.encode("utf-8") not in packed
        assert SEED_PASSPORT.encode("utf-8") not in packed
        assert not (tmp_path / "directory.json").exists()


def test_work_mode_saves_the_directory_but_the_file_has_one_trip(monkeypatch, tmp_path):
    monkeypatch.setenv("EPD_DIRECTORY_PATH", str(tmp_path / "directory.json"))
    shipments.clear()
    with TestClient(app) as client:
        login_work(client, monkeypatch)
        opened = client.get("/intake/directory")
        assert opened.status_code == 200
        assert len(opened.json()["drivers"]) == len(load_directory()["drivers"])
        body = {
            "doc_number": "РЕЙС-1",
            "parties": {
                "client": {"name": "ООО «Образец-заказчик»", "short_name": "Образец-заказчик"},
            },
            "driver": {"last_name": "Образцов", "first_name": "Пётр", "plate": "А000АА00"},
            "shipment": {"cargo.name": "образец"},
        }
        xlsm = client.post("/intake/xlsm", json=body)
        assert xlsm.status_code == 200
        stored = client.get("/intake/directory").json()
        assert not any(item.get("plate") == "А000АА00" for item in stored["drivers"])
        blob = _unzipped(xlsm.content)
        assert SEED_PASSPORT.encode("utf-8") not in blob
        assert "А000АА00".encode("utf-8") in blob
        seed = SEED_PATH.read_text(encoding="utf-8")
        assert SEED_PASSPORT in seed


def _unzipped(content: bytes) -> bytes:
    book = zipfile.ZipFile(io.BytesIO(content))
    return b"".join(book.read(name) for name in book.namelist())
