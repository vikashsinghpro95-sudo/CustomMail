"""Cross-platform application paths and resource resolution."""

from __future__ import annotations

import os
import sys
from pathlib import Path

from platformdirs import user_data_dir

APP_NAME = "CutomMail"


def get_project_root() -> Path:
    """Return the root directory of bundled resources or source checkout."""
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        return Path(getattr(sys, "_MEIPASS")).resolve()
    return Path(__file__).resolve().parent.parent


def resource_path(*parts: str) -> Path:
    """Resolve a path inside the application bundle or repository."""
    return get_project_root().joinpath(*parts)


def get_data_dir() -> Path:
    """Return the writable per-user application data directory."""
    override = os.environ.get("CUTOMMAIL_DATA_DIR", "").strip()
    if override:
        data_dir = Path(override).expanduser().resolve()
    else:
        data_dir = Path(user_data_dir(APP_NAME, appauthor=False)).resolve()
    data_dir.mkdir(parents=True, exist_ok=True)
    return data_dir


def get_db_path() -> Path:
    """Return the SQLite database file path."""
    return get_data_dir() / "cutommail.db"


def get_logs_dir() -> Path:
    """Return the directory for rotating log files."""
    logs_dir = get_data_dir() / "logs"
    logs_dir.mkdir(parents=True, exist_ok=True)
    return logs_dir


def get_default_simulations_dir() -> Path:
    """Return the default folder where SimulatorSender writes .eml files."""
    sim_dir = get_data_dir() / "simulations"
    sim_dir.mkdir(parents=True, exist_ok=True)
    return sim_dir
