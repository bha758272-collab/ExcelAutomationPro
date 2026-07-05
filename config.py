from __future__ import annotations

from pathlib import Path


class AppConfig:
    """Central application configuration."""

    APP_NAME: str = "Excel Automation Pro"
    APP_VERSION: str = "1.0.0"
    WINDOW_SIZE: str = "920x620"
    MIN_WINDOW_WIDTH: int = 820
    MIN_WINDOW_HEIGHT: int = 560

    BASE_DIR: Path = Path(__file__).resolve().parent
    ASSETS_DIR: Path = BASE_DIR / "assets"
    INPUT_DIR: Path = BASE_DIR / "input"
    OUTPUT_DIR: Path = BASE_DIR / "output"
    LOGS_DIR: Path = BASE_DIR / "logs"

    SUPPORTED_FILE_TYPES: tuple[tuple[str, str], ...] = (
        ("Excel Workbooks", "*.xlsx"),
        ("All Files", "*.*"),
    )

    HEADER_FILL_COLOR: str = "1F6AA5"
    HEADER_FONT_COLOR: str = "FFFFFF"
    BORDER_COLOR: str = "4A5568"
    MAX_COLUMN_WIDTH: int = 60
    MIN_COLUMN_WIDTH: int = 10

    @classmethod
    def ensure_directories(cls) -> None:
        for directory in (
            cls.ASSETS_DIR,
            cls.INPUT_DIR,
            cls.OUTPUT_DIR,
            cls.LOGS_DIR,
        ):
            directory.mkdir(parents=True, exist_ok=True)
