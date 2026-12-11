"""Problem reports become GitHub issues. The API is mocked."""

import io
import json
import urllib.error

import pytest
from fastapi.testclient import TestClient

from epd_service.api.main import app
from epd_service.feedback import mask_secrets
from tests.session_login import login_work

TOKEN = "github_pat_testtokenvalue123"
REPO = "nightynightone/epd-service"


@pytest.fixture()
def client(monkeypatch):
    monkeypatch.delenv("GITHUB_TOKEN", raising=False)
    monkeypatch.delenv("GITHUB_API_URL", raising=False)
    monkeypatch.setenv("GITHUB_REPO", REPO)
    monkeypatch.setenv("GIT_COMMIT", "abc1234")
    with TestClient(app) as test_client:
        yield test_client


def _http_error(url: str, status: int, payload: dict):
    return urllib.error.HTTPError(
        url,
        status,
        "error",
        hdrs=None,
        fp=io.BytesIO(json.dumps(payload).encode("utf-8")),
    )


class _Response:
    def __init__(self, payload: dict):
        self._raw = json.dumps(payload).encode("utf-8")

    def read(self):
        return self._raw

    def __enter__(self):
        return self

    def __exit__(self, *args):
        return False


def _install(monkeypatch, issue_status=201, issue_body=None):
    calls = []

    def fake(request, timeout):
        payload = json.loads(request.data.decode("utf-8")) if request.data else None
        calls.append({
            "url": request.full_url,
            "method": request.get_method(),
            "body": payload,
            "auth": request.get_header("Authorization"),
        })
        if request.full_url.endswith("/labels"):
            raise _http_error(request.full_url, 422, {
                "message": "Validation Failed",
                "errors": [{"code": "already_exists"}],
            })
        if request.full_url.endswith("/issues"):
            if issue_status != 201:
                raise _http_error(request.full_url, issue_status, issue_body or {"message": "boom"})
            return _Response({
                "number": 42,
                "html_url": f"https://github.com/{REPO}/issues/42",
            })
        raise AssertionError(request.full_url)

    monkeypatch.setattr("epd_service.feedback._urlopen", fake)
    return calls


def test_success_includes_context_and_masks_secrets(client, monkeypatch):
    monkeypatch.setenv("GITHUB_TOKEN", TOKEN)
    calls = _install(monkeypatch)
    secret = "ghp_" + "a" * 20
    response = client.post("/feedback", data={
        "page": "/client",
        "text": f"Не скачался XML. Ожидал файл. token={secret}",
        "fields": "cargo.name, client.inn=0000000025",
        "attach": "true",
        "error": "Не заполнены обязательные поля: cargo.weight_net_kg",
        "review": json.dumps({"parties": {"client": {"inn": "0000000025"}}}, ensure_ascii=False),
    }, files={"files": ("order.txt", "Заказчик: пример".encode("utf-8"), "text/plain")})
    assert response.status_code == 200
    body = response.json()
    assert body["number"] == 42
    assert body["url"].endswith("/issues/42")
    issue_calls = [item for item in calls if item["url"].endswith("/issues")]
    assert len(issue_calls) == 1
    issue = issue_calls[0]["body"]
    assert issue["title"].endswith("(/client)")
    assert issue["title"].startswith("Не скачался XML")
    assert issue["labels"] == ["feedback", "client"]
    assert issue_calls[0]["auth"] == f"Bearer {TOKEN}"
    text = issue["body"]
    assert "/client" in text
    assert "abc1234" in text
    assert "cargo.name" in text
    assert "0000000025" not in text
    assert "Заказчик: пример" not in text
    assert "cargo.weight_net_kg" not in text
    assert secret not in text
    assert TOKEN not in text
    assert "[скрыто]" in text
    assert all("/gists" not in item["url"] for item in calls)
    assert {item["url"].rsplit("/", 1)[-1] for item in calls} <= {"labels", "issues"}


def test_without_attachment_omits_card_and_files(client, monkeypatch):
    monkeypatch.setenv("GITHUB_TOKEN", TOKEN)
    calls = _install(monkeypatch)
    response = client.post(
        "/feedback",
        data={
            "page": "/intake",
            "text": "Кнопка XML молчит",
            "fields": "unload.address",
            "attach": "false",
            "review": json.dumps({"inn": "0000000025"}),
            "error": "HTTP 400",
        },
        files={"files": ("note.txt", b"secret-file-body", "text/plain")},
    )
    assert response.status_code == 200
    issue = [item for item in calls if item["url"].endswith("/issues")][0]["body"]
    assert issue["labels"] == ["feedback", "intake"]
    assert "Кнопка XML молчит" in issue["body"]
    assert "unload.address" in issue["body"]
    assert "HTTP 400" not in issue["body"]
    assert "0000000025" not in issue["body"]
    assert "secret-file-body" not in issue["body"]


def test_missing_token_is_503(client, monkeypatch):
    def fail(request, timeout):
        raise AssertionError("GitHub was called without a token")

    monkeypatch.setattr("epd_service.feedback._urlopen", fail)
    response = client.post("/feedback", data={"page": "/client", "text": "Сломалось"})
    assert response.status_code == 503
    assert "GITHUB_TOKEN" in response.json()["detail"]


def test_github_api_error(client, monkeypatch):
    monkeypatch.setenv("GITHUB_TOKEN", TOKEN)
    _install(monkeypatch, issue_status=500, issue_body={"message": f"nope {TOKEN}"})
    response = client.post("/feedback", data={"page": "/intake", "text": "Сервер GitHub упал"})
    assert response.status_code == 502
    detail = response.json()["detail"]
    assert "500" in detail
    assert TOKEN not in detail
    assert "[скрыто]" in detail


def test_work_mode_does_not_post_to_the_public_tracker(client, monkeypatch):
    monkeypatch.setenv("GITHUB_TOKEN", TOKEN)
    monkeypatch.delenv("EPD_ALLOW_PUBLIC_FEEDBACK", raising=False)
    calls = _install(monkeypatch)
    login_work(client, monkeypatch)
    response = client.post("/feedback", data={
        "page": "/intake",
        "text": "Водитель Образцов, договор Договор-образец, госномер А000АА77",
    })
    assert response.status_code == 403
    assert "публичный трекер" in response.json()["detail"]
    assert calls == []

    monkeypatch.setenv("EPD_ALLOW_PUBLIC_FEEDBACK", "1")
    allowed = client.post("/feedback", data={"page": "/intake", "text": "Проверка флага, без реквизитов"})
    assert allowed.status_code == 200, allowed.text
    assert len([item for item in calls if str(item["url"]).endswith("/issues")]) == 1


def test_pages_have_the_button(client):
    for path in ("/intake", "/client", "/excel"):
        page = client.get(path)
        assert page.status_code == 200
        assert 'src="/version.js"' in page.text
    for path in ("/intake", "/client"):
        page = client.get(path)
        assert "Сообщить о проблеме" in page.text
        assert 'src="/feedback.js"' in page.text
    version = client.get("/version.js")
    assert version.status_code == 200
    assert version.headers["cache-control"] == "no-store"
    assert "Вышла новая версия" in version.text
    script = client.get("/feedback.js")
    assert script.status_code == 200
    assert script.headers["cache-control"] == "no-store"
    assert "приложить загруженные файлы и распознанные данные" not in script.text
    assert "Спасибо, задача #" in script.text
    assert ".feedback-backdrop.open" in script.text


def test_mask_secrets_hides_assignment_and_pat():
    raw = "password=hunter2 and github_pat_" + "b" * 16
    masked = mask_secrets(raw)
    assert "hunter2" not in masked
    assert "github_pat_" not in masked
    assert "[скрыто]" in masked
