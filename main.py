from __future__ import annotations

from gui import ExcelAutomationApp
from logger import AppLogger


def main() -> None:
    """Application entry point."""
    logger = AppLogger.create_logger()
    app = ExcelAutomationApp(logger=logger)
    app.run()


if __name__ == "__main__":
    main()
