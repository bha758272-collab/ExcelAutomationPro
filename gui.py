from __future__ import annotations

import logging
import threading
from pathlib import Path
from tkinter import filedialog, messagebox

import customtkinter as ctk
from PIL import Image, ImageDraw

from config import AppConfig
from excel_processor import ExcelProcessingError, ExcelProcessor


class ExcelAutomationApp:
    """Modern desktop interface for Excel Automation Pro."""

    def __init__(self, logger: logging.Logger) -> None:
        self._logger = logger
        self._processor = ExcelProcessor(logger=logger)
        self._selected_file: Path | None = None
        self._is_processing = False

        AppConfig.ensure_directories()
        ctk.set_appearance_mode("dark")
        ctk.set_default_color_theme("blue")

        self._root = ctk.CTk()
        self._root.title(AppConfig.APP_NAME)
        self._root.geometry(AppConfig.WINDOW_SIZE)
        self._root.minsize(AppConfig.MIN_WINDOW_WIDTH, AppConfig.MIN_WINDOW_HEIGHT)

        self._logo_image = self._create_logo_image()
        self._build_interface()
        self._logger.info("Application interface initialized.")

    def run(self) -> None:
        self._root.mainloop()

    def _build_interface(self) -> None:
        self._root.grid_columnconfigure(0, weight=1)
        self._root.grid_rowconfigure(1, weight=1)

        header = ctk.CTkFrame(self._root, fg_color="#111827", corner_radius=0)
        header.grid(row=0, column=0, sticky="ew")
        header.grid_columnconfigure(1, weight=1)

        logo_label = ctk.CTkLabel(header, image=self._logo_image, text="")
        logo_label.grid(row=0, column=0, padx=(28, 16), pady=22)

        title_block = ctk.CTkFrame(header, fg_color="transparent")
        title_block.grid(row=0, column=1, sticky="w", pady=20)

        title = ctk.CTkLabel(
            title_block,
            text=AppConfig.APP_NAME,
            font=ctk.CTkFont(size=28, weight="bold"),
            text_color="#F9FAFB",
        )
        title.grid(row=0, column=0, sticky="w")

        subtitle = ctk.CTkLabel(
            title_block,
            text="Clean, format, and export Excel workbooks with one focused workflow.",
            font=ctk.CTkFont(size=14),
            text_color="#9CA3AF",
        )
        subtitle.grid(row=1, column=0, sticky="w", pady=(4, 0))

        content = ctk.CTkFrame(self._root, fg_color="#0B1220", corner_radius=0)
        content.grid(row=1, column=0, sticky="nsew")
        content.grid_columnconfigure(0, weight=1)
        content.grid_rowconfigure(1, weight=1)

        selection_panel = ctk.CTkFrame(content, fg_color="#111827", corner_radius=8)
        selection_panel.grid(row=0, column=0, sticky="ew", padx=28, pady=(28, 18))
        selection_panel.grid_columnconfigure(0, weight=1)

        file_label = ctk.CTkLabel(
            selection_panel,
            text="Selected Excel Workbook",
            font=ctk.CTkFont(size=15, weight="bold"),
            text_color="#E5E7EB",
        )
        file_label.grid(row=0, column=0, sticky="w", padx=22, pady=(18, 8))

        self._file_path_var = ctk.StringVar(value="No file selected")
        file_path = ctk.CTkEntry(
            selection_panel,
            textvariable=self._file_path_var,
            height=44,
            fg_color="#0B1220",
            border_color="#374151",
            text_color="#D1D5DB",
            state="readonly",
        )
        file_path.grid(row=1, column=0, sticky="ew", padx=(22, 12), pady=(0, 20))

        self._browse_button = ctk.CTkButton(
            selection_panel,
            text="Browse",
            width=130,
            height=44,
            command=self._browse_file,
        )
        self._browse_button.grid(row=1, column=1, sticky="e", padx=(0, 22), pady=(0, 20))

        workspace = ctk.CTkFrame(content, fg_color="transparent")
        workspace.grid(row=1, column=0, sticky="nsew", padx=28, pady=(0, 28))
        workspace.grid_columnconfigure(0, weight=3)
        workspace.grid_columnconfigure(1, weight=2)
        workspace.grid_rowconfigure(0, weight=1)

        processing_panel = ctk.CTkFrame(workspace, fg_color="#111827", corner_radius=8)
        processing_panel.grid(row=0, column=0, sticky="nsew", padx=(0, 18))
        processing_panel.grid_columnconfigure(0, weight=1)

        process_title = ctk.CTkLabel(
            processing_panel,
            text="Processing",
            font=ctk.CTkFont(size=20, weight="bold"),
            text_color="#F3F4F6",
        )
        process_title.grid(row=0, column=0, sticky="w", padx=24, pady=(24, 8))

        self._status_var = ctk.StringVar(value="Ready to process a workbook.")
        status = ctk.CTkLabel(
            processing_panel,
            textvariable=self._status_var,
            anchor="w",
            justify="left",
            wraplength=500,
            font=ctk.CTkFont(size=14),
            text_color="#CBD5E1",
        )
        status.grid(row=1, column=0, sticky="ew", padx=24, pady=(4, 26))

        self._progress_bar = ctk.CTkProgressBar(processing_panel, height=18)
        self._progress_bar.grid(row=2, column=0, sticky="ew", padx=24, pady=(0, 20))
        self._progress_bar.set(0)

        self._start_button = ctk.CTkButton(
            processing_panel,
            text="Start Processing",
            height=48,
            font=ctk.CTkFont(size=15, weight="bold"),
            command=self._start_processing,
        )
        self._start_button.grid(row=3, column=0, sticky="ew", padx=24, pady=(0, 24))

        details_panel = ctk.CTkFrame(workspace, fg_color="#111827", corner_radius=8)
        details_panel.grid(row=0, column=1, sticky="nsew")
        details_panel.grid_columnconfigure(0, weight=1)

        details_title = ctk.CTkLabel(
            details_panel,
            text="Workbook Cleanup",
            font=ctk.CTkFont(size=20, weight="bold"),
            text_color="#F3F4F6",
        )
        details_title.grid(row=0, column=0, sticky="w", padx=24, pady=(24, 14))

        tasks = (
            "Remove duplicate rows",
            "Remove empty rows and columns",
            "Trim text spacing",
            "Format headers and freeze first row",
            "Add borders and adjust widths",
            "Save a cleaned copy to output",
        )

        for index, task in enumerate(tasks, start=1):
            label = ctk.CTkLabel(
                details_panel,
                text=f"{index}. {task}",
                anchor="w",
                font=ctk.CTkFont(size=14),
                text_color="#D1D5DB",
            )
            label.grid(row=index, column=0, sticky="ew", padx=24, pady=6)

        footer = ctk.CTkLabel(
            details_panel,
            text=f"Logs are written to: {AppConfig.LOGS_DIR}",
            anchor="w",
            justify="left",
            wraplength=310,
            font=ctk.CTkFont(size=12),
            text_color="#9CA3AF",
        )
        footer.grid(row=8, column=0, sticky="ew", padx=24, pady=(26, 24))

    def _browse_file(self) -> None:
        if self._is_processing:
            return

        file_path = filedialog.askopenfilename(
            title="Select Excel Workbook",
            initialdir=AppConfig.INPUT_DIR,
            filetypes=AppConfig.SUPPORTED_FILE_TYPES,
        )

        if file_path:
            self._selected_file = Path(file_path)
            self._file_path_var.set(str(self._selected_file))
            self._set_status("Workbook selected. Ready to process.")
            self._logger.info("Selected workbook: %s", self._selected_file)

    def _start_processing(self) -> None:
        if self._is_processing:
            return

        if self._selected_file is None:
            messagebox.showwarning(
                AppConfig.APP_NAME,
                "Please select an Excel workbook before starting.",
            )
            return

        self._is_processing = True
        self._set_controls_enabled(False)
        self._progress_bar.set(0)
        self._set_status("Starting processing...")

        worker = threading.Thread(
            target=self._process_selected_file,
            name="ExcelProcessingThread",
            daemon=True,
        )
        worker.start()

    def _process_selected_file(self) -> None:
        try:
            if self._selected_file is None:
                raise ExcelProcessingError("No workbook was selected.")

            output_path = self._processor.process_workbook(
                self._selected_file,
                progress_callback=self._schedule_progress_update,
            )
            self._root.after(0, self._handle_success, output_path)

        except ExcelProcessingError as exc:
            self._root.after(0, self._handle_error, str(exc))
        except Exception as exc:
            self._logger.exception("Unhandled UI processing error.")
            self._root.after(
                0,
                self._handle_error,
                f"An unexpected error occurred: {exc}",
            )

    def _schedule_progress_update(self, progress: float, message: str) -> None:
        self._root.after(0, self._update_progress, progress, message)

    def _update_progress(self, progress: float, message: str) -> None:
        self._progress_bar.set(progress)
        self._set_status(message)

    def _handle_success(self, output_path: Path) -> None:
        self._progress_bar.set(1)
        self._set_status(f"Completed successfully. Saved to: {output_path}")
        self._set_controls_enabled(True)
        self._is_processing = False
        messagebox.showinfo(
            AppConfig.APP_NAME,
            f"Workbook processed successfully.\n\nSaved to:\n{output_path}",
        )

    def _handle_error(self, message: str) -> None:
        self._set_status("Processing failed. Please check the details and try again.")
        self._set_controls_enabled(True)
        self._is_processing = False
        self._logger.error("Processing failed: %s", message)
        messagebox.showerror(AppConfig.APP_NAME, message)

    def _set_status(self, message: str) -> None:
        self._status_var.set(message)

    def _set_controls_enabled(self, enabled: bool) -> None:
        state = "normal" if enabled else "disabled"
        self._browse_button.configure(state=state)
        self._start_button.configure(state=state)

    def _create_logo_image(self) -> ctk.CTkImage:
        size = 64
        image = Image.new("RGBA", (size, size), (0, 0, 0, 0))
        draw = ImageDraw.Draw(image)

        draw.rounded_rectangle(
            (4, 4, 60, 60),
            radius=14,
            fill=(31, 106, 165, 255),
            outline=(96, 165, 250, 255),
            width=2,
        )
        draw.rectangle((18, 17, 46, 47), fill=(249, 250, 251, 255))
        draw.line((18, 27, 46, 27), fill=(31, 106, 165, 255), width=2)
        draw.line((18, 37, 46, 37), fill=(31, 106, 165, 255), width=2)
        draw.line((28, 17, 28, 47), fill=(31, 106, 165, 255), width=2)
        draw.line((38, 17, 38, 47), fill=(31, 106, 165, 255), width=2)

        return ctk.CTkImage(light_image=image, dark_image=image, size=(48, 48))
