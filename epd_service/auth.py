"""Access keys for the working directory. Public pages stay in demo mode.

Supports either a single shared key (EPD_AUTH_TOKEN) or multiple named keys
(EPD_AUTH_TOKENS as JSON {"id": "key"}), or both at once.

Cookies use v2.<id>.<expiry>.<sig> signed with that key's secret. Legacy
v1.<expiry>.<sig> cookies signed with EPD_AUTH_TOKEN remain valid and
map to the "default" key id.
"""

from __future__ import annotations

import hashlib
import hmac
import json
import os
import re
import time

from fastapi import HTTPException, Request

TOKEN_ENV = "EPD_AUTH_TOKEN"
TOKENS_ENV = "EPD_AUTH_TOKENS"
DEFAULT_USER = "default"
COOKIE = "epd_session"
MAX_AGE = 14 * 24 * 60 * 60

_USER_ID_RE = re.compile(r"^[A-Za-z0-9_-]{1,64}$")


def _single_token() -> str:
    return os.environ.get(TOKEN_ENV, "").strip()


def _tokens() -> dict[str, str]:
    tokens: dict[str, str] = {}
    raw = os.environ.get(TOKENS_ENV, "").strip()
    if raw:
        try:
            parsed = json.loads(raw)
        except ValueError:
            parsed = None
        if isinstance(parsed, dict):
            for key, value in parsed.items():
                if not isinstance(key, str) or not isinstance(value, str):
                    continue
                user_id = key.strip()
                secret = value.strip()
                if user_id and secret and _USER_ID_RE.match(user_id):
                    tokens[user_id] = secret
    single = _single_token()
    if single and DEFAULT_USER not in tokens:
        tokens[DEFAULT_USER] = single
    return tokens


def configured() -> bool:
    return bool(_tokens())


def _sign(secret: str, payload: str) -> str:
    return hmac.new(secret.encode("utf-8"), payload.encode("utf-8"), hashlib.sha256).hexdigest()


def authenticate(password: str) -> tuple[str, str]:
    tokens = _tokens()
    if not tokens:
        raise HTTPException(
            status_code=503,
            detail=(
                "Вход не настроен: на сервере нет EPD_AUTH_TOKEN. "
                "Рабочий справочник закрыт."
            ),
        )
    offered = (password or "").encode("utf-8")
    matched_id: str | None = None
    matched_secret: str | None = None
    for user_id, secret in tokens.items():
        if hmac.compare_digest(offered, secret.encode("utf-8")):
            matched_id = user_id
            matched_secret = secret
    if matched_id is None or matched_secret is None:
        raise HTTPException(status_code=401, detail="Неверный ключ доступа.")
    expiry = int(time.time()) + MAX_AGE
    payload = f"v2.{matched_id}.{expiry}"
    signature = _sign(matched_secret, payload)
    return matched_id, f"{payload}.{signature}"


def issue_session(password: str) -> str:
    _, cookie = authenticate(password)
    return cookie


def session_user(cookie: str | None) -> str | None:
    if not cookie:
        return None
    parts = cookie.split(".")
    now = int(time.time())
    if len(parts) == 4 and parts[0] == "v2":
        version, user_id, expiry, signature = parts
        if not _USER_ID_RE.match(user_id):
            return None
        secret = _tokens().get(user_id)
        if not secret:
            return None
        payload = f"{version}.{user_id}.{expiry}"
        expected = _sign(secret, payload)
        if not hmac.compare_digest(signature, expected):
            return None
        try:
            expires_at = int(expiry)
        except ValueError:
            return None
        return user_id if expires_at >= now else None
    if len(parts) == 3 and parts[0] == "v1":
        version, expiry, signature = parts
        secret = _single_token()
        if not secret:
            return None
        payload = f"{version}.{expiry}"
        expected = _sign(secret, payload)
        if not hmac.compare_digest(signature, expected):
            return None
        try:
            expires_at = int(expiry)
        except ValueError:
            return None
        return DEFAULT_USER if expires_at >= now else None
    return None


def session_valid(cookie: str | None) -> bool:
    return session_user(cookie) is not None


def current_user(request: Request) -> str | None:
    return session_user(request.cookies.get(COOKIE))


def is_work(request: Request) -> bool:
    return current_user(request) is not None


def require_work(request: Request) -> str:
    user = current_user(request)
    if user is not None:
        return user
    if not configured():
        raise HTTPException(
            status_code=503,
            detail=(
                "Рабочий режим не настроен: на сервере нет EPD_AUTH_TOKEN. "
                "Справочник и рейсы закрыты."
            ),
        )
    raise HTTPException(status_code=401, detail="Нужен вход. Рабочие данные закрыты.")
