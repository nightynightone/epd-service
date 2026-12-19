"""HTTP side of the in-page problem report. Nothing is written to disk."""

from __future__ import annotations

import os

from fastapi import APIRouter, File, Form, HTTPException, Request, UploadFile
from fastapi.responses import FileResponse

from ..auth import is_work
from ..feedback import FeedbackError, submit_feedback

router = APIRouter()


def _script():
    candidates = [
        "/app/feedback.js",
        os.path.join(os.getcwd(), "feedback.js"),
        os.path.join(os.path.dirname(__file__), "..", "..", "feedback.js"),
    ]
    for path in candidates:
        if os.path.exists(path):
            return FileResponse(
                path,
                media_type="text/javascript; charset=utf-8",
                headers={"Cache-Control": "no-store"},
            )
    raise HTTPException(status_code=404, detail="feedback script not found")


@router.get("/feedback.js", include_in_schema=False)
def feedback_script():
    return _script()


def _version_script():
    candidates = [
        "/app/version.js",
        os.path.join(os.getcwd(), "version.js"),
        os.path.join(os.path.dirname(__file__), "..", "..", "version.js"),
    ]
    for path in candidates:
        if os.path.exists(path):
            return FileResponse(
                path,
                media_type="text/javascript; charset=utf-8",
                headers={"Cache-Control": "no-store"},
            )
    raise HTTPException(status_code=404, detail="version script not found")


@router.get("/version.js", include_in_schema=False)
def version_script():
    return _version_script()


def _theme_stylesheet():
    candidates = [
        "/app/theme.css",
        os.path.join(os.getcwd(), "theme.css"),
        os.path.join(os.path.dirname(__file__), "..", "..", "theme.css"),
    ]
    for path in candidates:
        if os.path.exists(path):
            return FileResponse(
                path,
                media_type="text/css; charset=utf-8",
                headers={"Cache-Control": "no-store"},
            )
    raise HTTPException(status_code=404, detail="theme stylesheet not found")


@router.get("/theme.css", include_in_schema=False)
def theme_stylesheet():
    return _theme_stylesheet()


def _public_feedback_allowed(request: Request) -> bool:
    """Work mode does not publish client data unless the operator turns the flag on."""
    if os.environ.get("EPD_ALLOW_PUBLIC_FEEDBACK", "").strip() == "1":
        return True
    return not is_work(request)


@router.post("/feedback")
async def post_feedback(
    request: Request,
    page: str = Form(""),
    text: str = Form(""),
    fields: str = Form(""),
    field_name: str = Form(""),
    source: str = Form(""),
    attach: str = Form(""),
    review: str = Form(""),
    error: str = Form(""),
    files: list[UploadFile] | None = File(default=None),
):
    # Older pages posted a card and files. Read and drop them so they never reach GitHub.
    for upload in files or []:
        if upload is not None:
            await upload.read()
    del attach, review, error
    if not _public_feedback_allowed(request):
        raise HTTPException(
            status_code=403,
            detail=(
                "В рабочем режиме отправка в публичный трекер отключена, "
                "чтобы данные клиентов и водителей не попали в открытый репозиторий. "
                "Включить её может только переменная EPD_ALLOW_PUBLIC_FEEDBACK=1."
            ),
        )
    try:
        return submit_feedback(page=page, text=text, fields=fields, field_name=field_name, source=source)
    except FeedbackError as exc:
        raise HTTPException(status_code=exc.status, detail=exc.detail) from exc
