"""Shared test setup: keep QSettings away from the user's real settings."""

import pytest
from PySide6.QtCore import QSettings


@pytest.fixture(autouse=True, scope="session")
def isolated_settings(tmp_path_factory):
    """Point the default QSettings at a temporary ini folder for the whole run."""
    folder = tmp_path_factory.mktemp("settings")
    QSettings.setDefaultFormat(QSettings.Format.IniFormat)
    QSettings.setPath(QSettings.Format.IniFormat, QSettings.Scope.UserScope, str(folder))
    yield
