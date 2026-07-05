from __future__ import annotations

import logging
from datetime import datetime

from config import AppConfig


class AppLogger:
    """Creates timestamped file and console loggers."""

    @staticmethod
    def create_logger() -> logging.Logger:
        AppConfig.ensure_directories()

        logger = logging.getLogger(AppConfig.APP_NAME)
        logger.setLevel(logging.INFO)
        logger.propagate = False

        if logger.handlers:
            return logger

        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        log_file = AppConfig.LOGS_DIR / f"excel_automation_{timestamp}.log"

        formatter = logging.Formatter(
            "%(asctime)s | %(levelname)s | %(name)s | %(message)s",
            datefmt="%Y-%m-%d %H:%M:%S",
        )

        file_handler = logging.FileHandler(log_file, encoding="utf-8")
        file_handler.setLevel(logging.INFO)
        file_handler.setFormatter(formatter)

        console_handler = logging.StreamHandler()
        console_handler.setLevel(logging.INFO)
        console_handler.setFormatter(formatter)

        logger.addHandler(file_handler)
        logger.addHandler(console_handler)
        logger.info("Logger initialized: %s", log_file)

        return logger
