from __future__ import annotations

import logging
from logging.handlers import RotatingFileHandler

from app_config import AppConfig


def get_logger(name: str = "liquimech_erp") -> logging.Logger:
    AppConfig.ensure_directories()
    logger = logging.getLogger(name)
    if logger.handlers:
        return logger

    logger.setLevel(logging.INFO)
    log_path = AppConfig.TEMP_DIR / "liquimech_erp.log"
    handler = RotatingFileHandler(log_path, maxBytes=1_000_000, backupCount=5, encoding="utf-8")
    handler.setFormatter(logging.Formatter("%(asctime)s %(levelname)s [%(name)s] %(message)s"))
    logger.addHandler(handler)
    return logger


def log_exception(message: str, exc: BaseException | None = None, name: str = "liquimech_erp") -> None:
    logger = get_logger(name)
    if exc is None:
        logger.exception(message)
    else:
        logger.exception("%s: %s", message, exc)
