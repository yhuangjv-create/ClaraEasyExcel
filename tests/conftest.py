"""Shared test setup: never write into the repository's real config.json.

Opening a feature in a test now records it as "last used", and a normal test
run must not leave that state in the tracked config file (it would change the
home screen of the next run).
"""

import os

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import pytest

from mkr.config import Config


@pytest.fixture(autouse=True)
def isolated_config(tmp_path, monkeypatch):
    """Point Config's persistence at a temp file and start from a clean slate."""
    cfg = Config.get()
    monkeypatch.setattr(cfg, "_path", tmp_path / "config.json")
    cfg.recent_features = []
    cfg.last_feature = None
    cfg.open_page = "home"
    cfg.recent_limit = 6
    cfg.recent_hidden = False
    yield
