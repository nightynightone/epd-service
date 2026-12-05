"""Log a TestClient into the working directory."""

WORK_TOKEN = "test-token"


def login_work(client, monkeypatch, token: str = WORK_TOKEN):
    monkeypatch.setenv("EPD_AUTH_TOKEN", token)
    response = client.post("/login", data={"password": token})
    assert response.status_code == 200, response.text
    return client
