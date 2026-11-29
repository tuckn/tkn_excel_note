from __future__ import annotations

import pytest

import excel_catalog_pipeline.context_provider as context_provider
import excel_catalog_pipeline.paths as paths


@pytest.fixture(autouse=True)
def retry_waits(tmp_path, monkeypatch):
    """Record the waits between AI attempts instead of sleeping, and keep saved
    descriptions out of the user's own cache folder."""
    waits: list[float] = []
    monkeypatch.setattr(context_provider, "_sleep", waits.append)
    monkeypatch.setattr(paths, "cache_root", lambda: tmp_path / "user-cache")
    return waits
