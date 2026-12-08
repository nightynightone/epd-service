"""Turn a page report into a GitHub issue.

The issue gets the user's description, field codes, the page, and the app
version. Cards, file extracts, and error text are not accepted: a public
issue must not carry a trip or a document.
"""

from __future__ import annotations

import json
import os
import re
import subprocess
import urllib.error
import urllib.request

DEFAULT_REPO = "nightynightone/epd-service"
API_ROOT = "https://api.github.com"
MAX_TEXT = 5000
_REPO_RE = re.compile(r"^[A-Za-z0-9_.-]+/[A-Za-z0-9_.-]+$")

_LABELS = {
    "feedback": ("D93F0B", "Сообщение с кнопки «Сообщить о проблеме»"),
    "intake": ("1D76DB", "Страница /intake"),
    "client": ("0E8A16", "Страница /client"),
}

_SECRET_RES = (
    re.compile(r"\b(?:ghp|gho|ghu|ghs|ghr)_[A-Za-z0-9_]{10,}\b"),
    re.compile(r"\bgithub_pat_[A-Za-z0-9_]{10,}\b"),
    re.compile(r"\b(?:sk|rk)-[A-Za-z0-9]{16,}\b"),
    re.compile(r"(?i)\bbearer\s+[A-Za-z0-9._\-]{8,}"),
    re.compile(
        r"(?i)\b(token|password|passwd|secret|api[_-]?key)\b(\s*[:=]\s*)(\S+)"
    ),
)


class FeedbackError(Exception):
    def __init__(self, status: int, detail: str) -> None:
        super().__init__(detail)
        self.status = status
        self.detail = detail


class GitHubError(Exception):
    def __init__(self, status: int, message: str) -> None:
        super().__init__(message)
        self.status = status
        self.message = message


def mask_secrets(text: str) -> str:
    if not text:
        return ""

    def hide_assignment(match: re.Match) -> str:
        return f"{match.group(1)}{match.group(2)}[скрыто]"

    masked = text
    for pattern in _SECRET_RES:
        if pattern.groups == 3:
            masked = pattern.sub(hide_assignment, masked)
        else:
            masked = pattern.sub("[скрыто]", masked)
    token = os.environ.get("GITHUB_TOKEN", "").strip()
    if len(token) >= 8 and token in masked:
        masked = masked.replace(token, "[скрыто]")
    return masked


def configured() -> bool:
    return bool(os.environ.get("GITHUB_TOKEN", "").strip())


_SOURCES = {
    "заявка",
    "справочник",
    "карточка перевозчика",
    "данные водителя",
    "введено вручную",
}


def submit_feedback(
    *,
    page: str,
    text: str,
    fields: str = "",
    field_name: str = "",
    source: str = "",
) -> dict:
    token = os.environ.get("GITHUB_TOKEN", "").strip()
    if not token:
        raise FeedbackError(
            503,
            "Обратная связь не настроена: на сервере нет GITHUB_TOKEN. "
            "Задачу в GitHub создать нельзя.",
        )
    repo = _repo()
    normalized = _page(page)
    message = mask_secrets((text or "").strip())
    if not message:
        raise FeedbackError(400, "Опишите, что пошло не так и что вы ожидали.")
    if len(message) > MAX_TEXT:
        message = message[:MAX_TEXT].rstrip() + "\n…(текст обрезан)"
    label = normalized.strip("/")
    title = _title(message, normalized)
    body = _body(
        message=message,
        page=normalized,
        fields=field_codes(fields),
        field_name=_field_name(field_name),
        source=_source(source),
    )
    _ensure_labels(repo, token, ("feedback", label))
    created = _create_issue(repo, token, title, body, ["feedback", label])
    number = created.get("number")
    url = created.get("html_url") or f"https://github.com/{repo}/issues/{number}"
    if not number:
        raise FeedbackError(502, "GitHub не вернул номер задачи.")
    return {"number": number, "url": url}


def _repo() -> str:
    repo = os.environ.get("GITHUB_REPO", DEFAULT_REPO).strip() or DEFAULT_REPO
    if not _REPO_RE.fullmatch(repo):
        raise FeedbackError(503, "GITHUB_REPO должен быть в виде owner/name.")
    return repo


def _page(value: str) -> str:
    text = (value or "").strip()
    if text in {"intake", "/intake"}:
        return "/intake"
    if text in {"client", "/client"}:
        return "/client"
    raise FeedbackError(400, "Страница должна быть /intake или /client.")


def _title(message: str, page: str) -> str:
    flat = " ".join(message.split())
    for sep in (".", "!", "?", "\n"):
        if sep in flat:
            flat = flat.split(sep, 1)[0]
            break
    summary = flat.strip() or "Проблема на странице"
    suffix = f" ({page})"
    limit = 120
    if len(summary) + len(suffix) > limit:
        summary = summary[: limit - len(suffix) - 1].rstrip() + "…"
    return summary + suffix


_FIELD_RE = re.compile(r"^[a-z][a-z0-9_.]{0,80}$")


def field_codes(raw: str) -> list[str]:
    found: list[str] = []
    for part in re.split(r"[\s,;]+", raw or ""):
        code = part.strip()
        if not _FIELD_RE.fullmatch(code) or code in found:
            continue
        found.append(code)
        if len(found) == 40:
            break
    return found


def _field_name(value: str) -> str:
    text = " ".join((value or "").split())[:80]
    if re.search(r"\d{6,}", text) or "2BM" in text or "2MH" in text:
        return ""
    return text


def _source(value: str) -> str:
    text = " ".join((value or "").split())
    return text if text in _SOURCES else ""


def _body(*, message: str, page: str, fields: list[str], field_name: str = "", source: str = "") -> str:
    version = _version()
    commit = _commit()
    version_line = version if not commit else f"{version} ({commit})"
    listed = "\n".join(f"- `{code}`" for code in fields) or "- коды полей не указаны"
    parts = [
        "## Сообщение",
        message,
        "",
        "## Поля",
        listed,
    ]
    if field_name or source:
        parts.extend([
            "",
            "## Поле",
            f"- Код: `{fields[0] if fields else ''}`",
            f"- Название: {field_name or 'не указано'}",
            f"- Источник: {source or 'не указан'}",
        ])
    parts.extend([
        "",
        "## Где",
        f"- Страница: `{page}`",
        f"- Версия: {version_line}",
    ])
    return "\n".join(parts)



def _version() -> str:
    override = os.environ.get("APP_VERSION", "").strip()
    if override:
        return override
    try:
        from .api.main import app

        return str(app.version or "0.2.2")
    except Exception:
        return "0.2.2"


def _commit() -> str:
    for key in ("RAILWAY_GIT_COMMIT_SHA", "GIT_COMMIT", "SOURCE_VERSION"):
        value = os.environ.get(key, "").strip()
        if value:
            return value[:40]
    try:
        root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        output = subprocess.check_output(
            ["git", "rev-parse", "--short", "HEAD"],
            cwd=root,
            text=True,
            timeout=2,
            stderr=subprocess.DEVNULL,
        )
        return output.strip()
    except Exception:
        return ""


def _ensure_labels(repo: str, token: str, names: tuple[str, ...]) -> None:
    for name in names:
        color, description = _LABELS[name]
        try:
            github_json(
                "POST",
                f"/repos/{repo}/labels",
                token,
                {"name": name, "color": color, "description": description},
            )
        except GitHubError as exc:
            if exc.status == 422 and "already_exists" in exc.message:
                continue
            raise FeedbackError(_public_status(exc), _public_github_detail(exc)) from exc


def _create_issue(repo: str, token: str, title: str, body: str, labels: list[str]) -> dict:
    try:
        return github_json(
            "POST",
            f"/repos/{repo}/issues",
            token,
            {"title": title, "body": body, "labels": labels},
        )
    except GitHubError as exc:
        raise FeedbackError(_public_status(exc), _public_github_detail(exc)) from exc


def _public_status(exc: GitHubError) -> int:
    if exc.status in {401, 403, 404, 422}:
        return 502
    if not exc.status:
        return 502
    return 502


def _public_github_detail(exc: GitHubError) -> str:
    if exc.status in {401, 403}:
        return (
            "GitHub отклонил токен. Нужен fine-grained GITHUB_TOKEN "
            "с правом Issues: Read and write на этот репозиторий."
        )
    if exc.status == 404:
        return "Репозиторий не найден. Проверьте GITHUB_REPO и доступ токена."
    if not exc.status:
        return "Не удалось связаться с GitHub. Повторите позже."
    message = mask_secrets(exc.message or "").strip()
    if len(message) > 300:
        message = message[:300].rstrip() + "…"
    return f"GitHub ответил {exc.status}: {message or 'ошибка'}"


def github_json(method: str, path: str, token: str, payload: dict | None = None) -> dict:
    root = os.environ.get("GITHUB_API_URL", API_ROOT).strip().rstrip("/") or API_ROOT
    data = None if payload is None else json.dumps(payload, ensure_ascii=False).encode("utf-8")
    request = urllib.request.Request(root + path, data=data, method=method)
    request.add_header("Authorization", f"Bearer {token}")
    request.add_header("Accept", "application/vnd.github+json")
    request.add_header("X-GitHub-Api-Version", "2022-11-28")
    request.add_header("User-Agent", "epd-service")
    if data is not None:
        request.add_header("Content-Type", "application/json")
    try:
        with _urlopen(request, 20) as response:
            raw = response.read()
    except urllib.error.HTTPError as exc:
        raw = exc.read() if exc.fp else b""
        raise _github_error(exc.code, raw, exc.reason) from exc
    except urllib.error.URLError as exc:
        raise GitHubError(0, "нет соединения с GitHub") from exc
    if not raw:
        return {}
    try:
        parsed = json.loads(raw.decode("utf-8"))
    except json.JSONDecodeError as exc:
        raise GitHubError(502, "GitHub вернул не JSON") from exc
    return parsed if isinstance(parsed, dict) else {"data": parsed}


def _urlopen(request, timeout):
    return urllib.request.urlopen(request, timeout=timeout)


def _github_error(status: int, raw: bytes, reason) -> GitHubError:
    message = str(reason or "ошибка GitHub")
    try:
        parsed = json.loads(raw.decode("utf-8") or "{}")
    except Exception:
        parsed = {}
    if isinstance(parsed, dict):
        errors = parsed.get("errors") or []
        codes = [item.get("code") for item in errors if isinstance(item, dict)]
        if "already_exists" in codes:
            message = "already_exists"
        elif parsed.get("message"):
            message = str(parsed["message"])
    return GitHubError(status, mask_secrets(message))
