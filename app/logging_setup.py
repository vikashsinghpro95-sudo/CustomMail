"""Rotating file logging setup without sensitive email body contents."""

from __future__ import annotations

import logging
from logging.handlers import RotatingFileHandler
from pathlib import Path

from app.paths import get_logs_dir

LOG_FORMAT = "%(asctime)s | %(levelname)-8s | %(name)s | %(message)s"


def setup_logging(level: int = logging.INFO) -> Path:
    """Configure root application logging to a rotating file and return its path."""
    logs_dir = get_logs_dir()
    log_file = logs_dir / "cutommail.log"

    root_logger = logging.getLogger("cutommail")
    root_logger.setLevel(level)
    root_logger.propagate = False

    if not root_logger.handlers:
        file_handler = RotatingFileHandler(
            log_file,
            maxBytes=2 * 1024 * 1024,
            backupCount=5,
            encoding="utf-8",
        )
        file_handler.setFormatter(logging.Formatter(LOG_FORMAT))
        root_logger.addHandler(file_handler)

    return log_file
