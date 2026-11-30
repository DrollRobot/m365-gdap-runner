"""Fixtures for the example tests."""

from __future__ import annotations

import os
from pathlib import Path

import pytest

from m365_gdap_runner.config.paths import CONFIG_DIR_ENV
from m365_gdap_runner.config.schema import ENV_PREFIX


@pytest.fixture(autouse=True)
def _isolated_config(
    request: pytest.FixtureRequest, monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    """Strip this package's env vars and point the config dir at a temp dir.

    Live tests are left alone, because they run on the real configuration.
    """
    if request.node.get_closest_marker("live") is not None:
        return
    for key in list(os.environ):
        if key.startswith(ENV_PREFIX):
            monkeypatch.delenv(key)
    monkeypatch.setenv(CONFIG_DIR_ENV, str(tmp_path))
