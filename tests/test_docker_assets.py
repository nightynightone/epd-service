"""The image only contains files the Dockerfile copies.

Pages and scripts are served from the repo root (`/app` in the image).
A file the app looks up there has to be on a COPY line, or production
returns 404 while the tests still pass from the checkout.
"""

import os
import re
import shutil
import subprocess
import sys
import textwrap
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
DOCKERFILE = ROOT / "Dockerfile"
PAGE_SUFFIXES = {".html", ".js", ".css"}


def _copied_root_files(dockerfile: str) -> set[str]:
    copied: set[str] = set()
    logical = dockerfile.replace("\\\n", " ")
    for raw in logical.splitlines():
        line = raw.split("#", 1)[0].strip()
        if not line.startswith("COPY "):
            continue
        parts = line.split()
        if len(parts) < 3:
            continue
        for source in parts[1:-1]:
            if "/" in source or source.startswith("$"):
                continue
            if (ROOT / source).is_file():
                copied.add(source)
    return copied


def _served_root_files() -> set[str]:
    """Basenames the running app reads from the repo root."""
    quoted = re.compile(
        r"""["'](?:/app/)?([A-Za-z0-9_.-]+\.(?:html|js|css))["']"""
    )
    found: set[str] = set()
    for path in (ROOT / "epd_service").rglob("*.py"):
        for match in quoted.finditer(path.read_text(encoding="utf-8")):
            name = match.group(1)
            if (ROOT / name).is_file():
                found.add(name)
    markup = re.compile(r"""(?:src|href)=["'](/[^"'#?\s]+)["']""")
    for name in list(found):
        page = ROOT / name
        if page.suffix != ".html":
            continue
        for match in markup.finditer(page.read_text(encoding="utf-8")):
            relative = match.group(1).lstrip("/")
            if "/" in relative or Path(relative).suffix not in PAGE_SUFFIXES:
                continue
            if (ROOT / relative).is_file():
                found.add(relative)
    return found


def test_dockerfile_copies_every_served_page_and_script():
    copied = _copied_root_files(DOCKERFILE.read_text(encoding="utf-8"))
    served = _served_root_files()
    missing = sorted(served - copied)
    assert served
    assert missing == []
    assert {"client.html", "feedback.js", "intake.html", "excel_to_xml.html"} <= served


def test_staged_copy_serves_client_page_and_feedback_script(tmp_path):
    """Serve from a directory that contains only what the image COPY lines include."""
    stage = tmp_path / "app"
    stage.mkdir()
    shutil.copytree(
        ROOT / "epd_service",
        stage / "epd_service",
        ignore=shutil.ignore_patterns("__pycache__"),
    )
    dockerfile = DOCKERFILE.read_text(encoding="utf-8")
    for name in _copied_root_files(dockerfile):
        shutil.copy2(ROOT / name, stage / name)
    script = textwrap.dedent(
        """
        import os
        from fastapi.testclient import TestClient
        from epd_service.api.main import app

        os.chdir(os.environ["STAGE"])
        client = TestClient(app)
        for path in ("/client", "/client/", "/feedback.js", "/intake", "/excel", "/client/sample"):
            response = client.get(path)
            print(path, response.status_code)
            assert response.status_code == 200, path
        assert "Сообщить о проблеме" in client.get("/client").text
        assert "Сообщить о проблеме" in client.get("/intake").text
        """
    )
    env = os.environ.copy()
    env["PYTHONPATH"] = str(stage)
    env["STAGE"] = str(stage)
    completed = subprocess.run(
        [sys.executable, "-c", script],
        cwd=stage,
        env=env,
        capture_output=True,
        text=True,
        check=False,
    )
    assert completed.returncode == 0, completed.stdout + completed.stderr
