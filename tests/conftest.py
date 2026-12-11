"""Keep the test run off the real directory file and a stale version cache."""

import pytest


@pytest.fixture(autouse=True)
def isolated_directory(tmp_path, monkeypatch):
    """A missing path makes the store return the seed and never touch /data."""
    monkeypatch.setenv("EPD_DIRECTORY_PATH", str(tmp_path / "directory.json"))
    from epd_service.buildinfo import reset_info_cache

    reset_info_cache()
