"""The test suite must never read or update the user's preferences."""

import pytest


@pytest.fixture(autouse=True)
def isolate_preferences(tmp_path, monkeypatch):
    monkeypatch.setenv("PPTX_FORGE_HOME", str(tmp_path / "設定"))
