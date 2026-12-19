"""Shared password for the working directory. Public pages stay in demo mode.

Railway sets ``EPD_AUTH_TOKEN``. The cookie is an HMAC of an expiry, keyed by
that token. If the variable is missing, login is refused and every working
endpoint stays closed.
"""

from __future__ import annotations

import hashlib
import hmac
import os
import time

from fastapi import HTTPException, Request

TOKEN_ENV = "EPD_AUTH_TOKEN"
COOKIE = "epd_session"
MAX_AGE = 14 * 24 * 60 * 60


def configured() -> bool:
    return bool(_token())


def _token() -> str:
    return os.environ.get(TOKEN_ENV, "").strip()


def issue_session(password: str) -> str:
    token = _token()
    if not token:
        raise HTTPException(
            status_code=503,
            detail=(
                "Вход не настроен: на сервере нет EPD_AUTH_TOKEN. "
                "Рабочий справочник закрыт."
            ),
        )
    offered = password or ""
    if not hmac.compare_digest(offered.encode("utf-8"), token.encode("utf-8")):
        raise HTTPException(status_code=401, detail="Неверный ключ доступа.")
    expiry = int(time.time()) + MAX_AGE
    payload = f"v1.{expiry}"
    signature = hmac.new(token.encode("utf-8"), payload.encode("utf-8"), hashlib.sha256).hexdigest()
    return f"{payload}.{signature}"


def session_valid(cookie: str | None) -> bool:
    token = _token()
    if not token or not cookie or cookie.count(".") != 2:
        return False
    version, expiry, signature = cookie.split(".", 2)
    payload = f"{version}.{expiry}"
    expected = hmac.new(token.encode("utf-8"), payload.encode("utf-8"), hashlib.sha256).hexdigest()
    if not hmac.compare_digest(signature, expected):
        return False
    try:
        expires_at = int(expiry)
    except ValueError:
        return False
    return expires_at >= int(time.time())


def is_work(request: Request) -> bool:
    return session_valid(request.cookies.get(COOKIE))


def require_work(request: Request) -> None:
    if is_work(request):
        return
    if not configured():
        raise HTTPException(
            status_code=503,
            detail=(
                "Рабочий режим не настроен: на сервере нет EPD_AUTH_TOKEN. "
                "Справочник и рейсы закрыты."
            ),
        )
    raise HTTPException(status_code=401, detail="Нужен вход. Рабочие данные закрыты.")
