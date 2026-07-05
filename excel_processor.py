from __future__ import annotations

import logging
from collections.abc import Callable
from datetime import datetime
from pathlib import Path
from typing import Any

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from config import AppConfig


ProgressCallback = Callable[[float, str], None]


class ExcelProcessingError(Exception):
    """Raised when an Excel workbook cannot be processed."""


class ExcelProcessor:
    """Cleans and formats Excel workbooks using openpyxl only."""

    def __init__(self, logger: logging.Logger) -> None:
        self._logger = logger

    def process_workbook(
        self,
        source_path: Path,
        progress_callback: ProgressCallback | None = None,
    ) -> Path:
        source_path = source_path.expanduser().resolve()
        self._validate_source_file(source_path)

        try:
            self._report(progress_callback, 0.05, "Opening workbook...")
            workbook = load_workbook(source_path)
            worksheets = workbook.worksheets

            if not worksheets:
                raise ExcelProcessingError("The workbook does not contain any worksheets.")

            total_steps = max(len(worksheets) * 7, 1)
            completed_steps = 0

            for worksheet in worksheets:
                self._logger.info("Processing worksheet: %s", worksheet.title)

                self._trim_text_cells(worksheet)
                completed_steps = self._advance(
                    progress_callback,
                    completed_steps,
                    total_steps,
                    f"Trimming text in {worksheet.title}...",
                )

                self._remove_empty_rows(worksheet)
                completed_steps = self._advance(
                    progress_callback,
                    completed_steps,
                    total_steps,
                    f"Removing empty rows in {worksheet.title}...",
                )

                self._remove_empty_columns(worksheet)
                completed_steps = self._advance(
                    progress_callback,
                    completed_steps,
                    total_steps,
                    f"Removing empty columns in {worksheet.title}...",
                )

                self._remove_duplicate_rows(worksheet)
                completed_steps = self._advance(
                    progress_callback,
                    completed_steps,
                    total_steps,
                    f"Removing duplicates in {worksheet.title}...",
                )

                self._style_header_row(worksheet)
                completed_steps = self._advance(
                    progress_callback,
                    completed_steps,
                    total_steps,
                    f"Formatting headers in {worksheet.title}...",
                )

                self._format_used_cells(worksheet)
                completed_steps = self._advance(
                    progress_callback,
                    completed_steps,
                    total_steps,
                    f"Adding borders in {worksheet.title}...",
                )

                self._auto_adjust_column_widths(worksheet)
                completed_steps = self._advance(
                    progress_callback,
                    completed_steps,
                    total_steps,
                    f"Adjusting columns in {worksheet.title}...",
                )

            output_path = self._build_output_path(source_path)
            self._report(progress_callback, 0.96, "Saving cleaned workbook...")
            workbook.save(output_path)
            workbook.close()

            self._report(progress_callback, 1.0, "Processing completed successfully.")
            self._logger.info("Workbook saved successfully: %s", output_path)
            return output_path

        except ExcelProcessingError:
            self._logger.exception("Workbook processing failed.")
            raise
        except PermissionError as exc:
            self._logger.exception("Permission error while processing workbook.")
            raise ExcelProcessingError(
                "The file could not be accessed. Close it in Excel and try again."
            ) from exc
        except Exception as exc:
            self._logger.exception("Unexpected error while processing workbook.")
            raise ExcelProcessingError(f"Unable to process the workbook: {exc}") from exc

    def _validate_source_file(self, source_path: Path) -> None:
        if not source_path.exists():
            raise ExcelProcessingError("The selected file does not exist.")

        if not source_path.is_file():
            raise ExcelProcessingError("The selected path is not a file.")

        if source_path.suffix.lower() != ".xlsx":
            raise ExcelProcessingError("Please select a valid .xlsx Excel workbook.")

    def _build_output_path(self, source_path: Path) -> Path:
        AppConfig.ensure_directories()
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        safe_stem = "".join(
            character if character.isalnum() or character in (" ", "-", "_") else "_"
            for character in source_path.stem
        ).strip()
        file_name = f"{safe_stem or 'workbook'}_cleaned_{timestamp}.xlsx"
        return AppConfig.OUTPUT_DIR / file_name

    def _trim_text_cells(self, worksheet: Worksheet) -> None:
        for row in worksheet.iter_rows():
            for cell in row:
                if isinstance(cell.value, str):
                    cell.value = cell.value.strip()

    def _remove_empty_rows(self, worksheet: Worksheet) -> None:
        for row_index in range(worksheet.max_row, 0, -1):
            values = [
                worksheet.cell(row=row_index, column=column_index).value
                for column_index in range(1, worksheet.max_column + 1)
            ]
            if all(self._is_empty(value) for value in values):
                worksheet.delete_rows(row_index, 1)

    def _remove_empty_columns(self, worksheet: Worksheet) -> None:
        for column_index in range(worksheet.max_column, 0, -1):
            values = [
                worksheet.cell(row=row_index, column=column_index).value
                for row_index in range(1, worksheet.max_row + 1)
            ]
            if all(self._is_empty(value) for value in values):
                worksheet.delete_cols(column_index, 1)

    def _remove_duplicate_rows(self, worksheet: Worksheet) -> None:
        seen_rows: set[tuple[Any, ...]] = set()
        rows_to_delete: list[int] = []

        for row_index in range(2, worksheet.max_row + 1):
            row_values = tuple(
                self._normalize_value(worksheet.cell(row=row_index, column=column_index).value)
                for column_index in range(1, worksheet.max_column + 1)
            )

            if row_values in seen_rows:
                rows_to_delete.append(row_index)
            else:
                seen_rows.add(row_values)

        for row_index in reversed(rows_to_delete):
            worksheet.delete_rows(row_index, 1)

    def _style_header_row(self, worksheet: Worksheet) -> None:
        if worksheet.max_row < 1 or worksheet.max_column < 1:
            return

        fill = PatternFill(
            fill_type="solid",
            fgColor=AppConfig.HEADER_FILL_COLOR,
        )
        font = Font(bold=True, color=AppConfig.HEADER_FONT_COLOR)
        alignment = Alignment(horizontal="center", vertical="center")

        for cell in worksheet[1]:
            cell.fill = fill
            cell.font = font
            cell.alignment = alignment

        worksheet.freeze_panes = "A2"

    def _format_used_cells(self, worksheet: Worksheet) -> None:
        if worksheet.max_row < 1 or worksheet.max_column < 1:
            return

        side = Side(style="thin", color=AppConfig.BORDER_COLOR)
        border = Border(left=side, right=side, top=side, bottom=side)

        for row in worksheet.iter_rows(
            min_row=1,
            max_row=worksheet.max_row,
            min_col=1,
            max_col=worksheet.max_column,
        ):
            for cell in row:
                cell.border = border

    def _auto_adjust_column_widths(self, worksheet: Worksheet) -> None:
        for column_cells in worksheet.columns:
            column_letter = get_column_letter(column_cells[0].column)
            max_length = 0

            for cell in column_cells:
                if cell.value is not None:
                    max_length = max(max_length, len(str(cell.value)))

            width = min(
                max(max_length + 2, AppConfig.MIN_COLUMN_WIDTH),
                AppConfig.MAX_COLUMN_WIDTH,
            )
            worksheet.column_dimensions[column_letter].width = width

    def _advance(
        self,
        progress_callback: ProgressCallback | None,
        completed_steps: int,
        total_steps: int,
        message: str,
    ) -> int:
        completed_steps += 1
        progress = min(completed_steps / total_steps, 0.95)
        self._report(progress_callback, progress, message)
        return completed_steps

    def _report(
        self,
        progress_callback: ProgressCallback | None,
        progress: float,
        message: str,
    ) -> None:
        self._logger.info(message)
        if progress_callback is not None:
            progress_callback(progress, message)

    @staticmethod
    def _is_empty(value: Any) -> bool:
        return value is None or (isinstance(value, str) and value.strip() == "")

    @staticmethod
    def _normalize_value(value: Any) -> Any:
        if isinstance(value, str):
            return value.strip()
        return value
