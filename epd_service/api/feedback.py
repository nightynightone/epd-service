"""HTTP side of the in-page problem report. Nothing is written to disk."""

from __future__ import annotations

import os

from fastapi import APIRouter, File, Form, HTTPException, UploadFile
from fastapi.responses import FileResponse

from ..feedback import FeedbackError, submit_feedback

router = APIRouter()

_TRUE = {"1", "true", "yes", "on", "да"}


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


@router.post("/feedback")
async def post_feedback(
    page: str = Form(""),
    text: str = Form(""),
    attach: str = Form(""),
    review: str = Form(""),
    error: str = Form(""),
    files: list[UploadFile] | None = File(default=None),
):
    uploads: list[tuple[str, bytes]] = []
    for upload in files or []:
        if upload is None or not upload.filename:
            continue
        uploads.append((upload.filename, await upload.read()))
    try:
        return submit_feedback(
            page=page,
            text=text,
            attach=(attach or "").strip().casefold() in _TRUE,
            review=review,
            error=error,
            uploads=uploads,
        )
    except FeedbackError as exc:
        raise HTTPException(status_code=exc.status, detail=exc.detail) from exc
