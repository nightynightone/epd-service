"""Turn a page report into a GitHub issue. Files are not committed or stored.

GitHub issues cannot take binary attachments through the API, and the token
only needs Issues access. When the user opts in, the issue body gets the
review JSON and a text extract of each upload. The bytes are dropped after
that extract.
"""

from __future__ import annotations

import json
import os
import re
import subprocess
import tempfile
import urllib.error
import urllib.request
from datetime import datetime
from zoneinfo import ZoneInfo

from .intake.order_parser import docx_text

DEFAULT_REPO = "nightynightone/epd-service"
API_ROOT = "https://api.github.com"
MAX_TEXT = 5000
MAX_REVIEW = 20000
MAX_EXTRACT = 6000
MAX_FILE_BYTES = 1_500_000
MAX_FILES = 6
_REPO_RE = re.compile(r"^[A-Za-z0-9_.-]+/[A-Za-z0-9_.-]+$")
_STOCKHOLM = ZoneInfo("Europe/Stockholm")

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


def submit_feedback(
    *,
    page: str,
    text: str,
    attach: bool,
    review: str,
    error: str,
    uploads: list[tuple[str, bytes]],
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
        error=mask_secrets(error or ""),
        attach=attach,
        review=review or "",
        uploads=uploads if attach else [],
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


def _body(
    *,
    message: str,
    page: str,
    error: str,
    attach: bool,
    review: str,
    uploads: list[tuple[str, bytes]],
) -> str:
    now = datetime.now(_STOCKHOLM)
    stamp = now.strftime("%Y-%m-%d %H:%M")
    version = _version()
    commit = _commit()
    parts = [
        "## Сообщение",
        message,
        "",
        "## Где",
        f"- Страница: `{page}`",
        f"- Время: {stamp} (Europe/Stockholm, {now.tzname() or 'CET'})",
        f"- Версия: {version}",
        f"- Коммит: {commit or 'не определён'}",
        "",
        "## Последняя ошибка",
        error.strip() or "Нет текста ошибки или списка недостающих полей.",
    ]
    if not attach:
        parts.extend([
            "",
            "## Карточка и файлы",
            "Пользователь не приложил загруженные файлы и распознанные данные.",
        ])
        return "\n".join(parts)[:60000]

    parts.extend(["", "## Карточка", _review_block(review)])
    parts.extend(["", "## Файлы", _files_block(uploads)])
    parts.extend([
        "",
        "---",
        "Файлы в репозиторий не коммитятся. GitHub Issues API не принимает "
        "бинарные вложения, поэтому выше только текстовые выдержки.",
    ])
    return "\n".join(parts)[:60000]


def _review_block(review: str) -> str:
    raw = (review or "").strip()
    if not raw:
        return "Карточка не передана."
    try:
        parsed = json.loads(raw)
        rendered = json.dumps(parsed, ensure_ascii=False, indent=2)
    except json.JSONDecodeError:
        rendered = raw
    rendered = mask_secrets(rendered)
    if len(rendered) > MAX_REVIEW:
        rendered = rendered[:MAX_REVIEW].rstrip() + "\n…(карточка обрезана)"
    return "```json\n" + rendered.replace("```", "'''") + "\n```"


def _files_block(uploads: list[tuple[str, bytes]]) -> str:
    if not uploads:
        return "Файлы не выбраны."
    chunks = []
    extra = uploads[MAX_FILES:]
    for name, data in uploads[:MAX_FILES]:
        chunks.append(_one_file(name, data))
    if extra:
        chunks.append(f"Ещё файлов не включено: {len(extra)}.")
    return "\n\n".join(chunks)


def _one_file(name: str, data: bytes) -> str:
    safe = mask_secrets(os.path.basename(name or "file")) or "file"
    size = len(data or b"")
    if size > MAX_FILE_BYTES:
        return (
            f"### {safe}\n"
            f"{size} байт. Файл больше лимита выдержки и в задачу не вставлен. "
            "На сервере он не сохраняется."
        )
    extract = mask_secrets(_extract(safe, data or b""))
    if len(extract) > MAX_EXTRACT:
        extract = extract[:MAX_EXTRACT].rstrip() + "\n…(выдержка обрезана)"
    if not extract.strip():
        extract = (
            "Текст из файла не извлечён. Бинарное вложение в задачу не кладётся "
            "и на сервере не сохраняется."
        )
    extract = extract.replace("```", "'''")
    return f"### {safe}\n{size} байт\n\n```\n{extract}\n```"


def _extract(name: str, data: bytes) -> str:
    ext = os.path.splitext(name.lower())[1]
    if ext in {".txt", ".text", ".csv", ".json", ".xml", ".md", ".html"} or not ext:
        if b"\x00" in data[:4000]:
            return ""
        return data.decode("utf-8", errors="replace")
    if ext == ".docx":
        return _via_temp(data, ".docx", docx_text)
    if ext == ".pdf":
        return _pdf(data)
    if ext in {".xlsx", ".xlsm"}:
        return _xlsx(data)
    if ext == ".xls":
        return _xls(data)
    if b"\x00" not in data[:4000]:
        sample = data.decode("utf-8", errors="replace")
        if sample.strip():
            return sample
    return ""


def _via_temp(data: bytes, suffix: str, reader) -> str:
    path = ""
    try:
        with tempfile.NamedTemporaryFile(delete=False, suffix=suffix) as tmp:
            tmp.write(data)
            path = tmp.name
        return reader(path) or ""
    except Exception:
        return ""
    finally:
        if path and os.path.exists(path):
            os.unlink(path)


def _pdf(data: bytes) -> str:
    from .intake.common import pdf_text

    def read(path: str) -> str:
        text, _warnings = pdf_text(path)
        return text or ""

    return _via_temp(data, ".pdf", read)


def _xlsx(data: bytes) -> str:
    import io

    from openpyxl import load_workbook

    try:
        workbook = load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    except Exception:
        return ""
    try:
        return _sheet_lines(
            (sheet.title, sheet.iter_rows(values_only=True, max_row=80))
            for sheet in workbook.worksheets
        )
    finally:
        workbook.close()


def _xls(data: bytes) -> str:
    try:
        import xlrd
    except ImportError:
        return ""
    try:
        book = xlrd.open_workbook(file_contents=data)
    except Exception:
        return ""
    sheets = []
    for sheet in book.sheets():
        rows = []
        for index in range(min(sheet.nrows, 80)):
            rows.append(tuple(sheet.row_values(index)))
        sheets.append((sheet.name, rows))
    return _sheet_lines(sheets)


def _sheet_lines(sheets) -> str:
    lines = []
    for title, rows in sheets:
        lines.append(f"# {title}")
        for row in rows:
            cells = []
            for value in row:
                if value in (None, ""):
                    continue
                cells.append(str(value).strip())
            if cells:
                lines.append(" | ".join(cells))
            if len(lines) > 200:
                return "\n".join(lines)
    return "\n".join(lines).strip()


def _version() -> str:
    override = os.environ.get("APP_VERSION", "").strip()
    if override:
        return override
    try:
        from .api.main import app

        return str(app.version or "0.2.1")
    except Exception:
        return "0.2.1"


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
