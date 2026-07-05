# Excel Automation Pro

Excel Automation Pro is a professional desktop application for cleaning and formatting Excel workbooks. It provides a modern dark interface, background processing, timestamped logging, and reliable workbook cleanup using `openpyxl`.

## Features

- Modern dark CustomTkinter desktop interface
- Browse and select `.xlsx` workbooks
- Display the selected file path before processing
- Background processing so the interface remains responsive
- Progress bar and live status updates
- Timestamped logs saved inside the `logs` folder
- Success and error dialogs
- Cleaned files saved inside the `output` folder

## Excel Processing

The application processes workbooks with `openpyxl` only. It does not use pandas, numpy, pyarrow, or scipy.

Each worksheet is cleaned and formatted by:

- Removing duplicate rows
- Removing completely empty rows
- Removing completely empty columns
- Trimming leading and trailing spaces from text cells
- Auto-adjusting column widths
- Styling the header row with bold text and color
- Freezing the first row
- Adding borders to all used cells
- Center-aligning header cells

## Project Structure

```text
ExcelAutomationPro/
├── main.py
├── gui.py
├── excel_processor.py
├── logger.py
├── config.py
├── requirements.txt
├── README.md
├── assets/
├── input/
├── output/
└── logs/
```

## Requirements

- Python 3.12 or newer
- Windows, macOS, or Linux with Tk support

## Installation

1. Open a terminal inside the project folder.

2. Create and activate a virtual environment:

```bash
python -m venv .venv
```

Windows:

```bash
.venv\Scripts\activate
```

macOS/Linux:

```bash
source .venv/bin/activate
```

3. Install the requirements:

```bash
pip install -r requirements.txt
```

## Usage

1. Start the application:

```bash
python main.py
```

2. Click **Browse** and select an `.xlsx` workbook.

3. Click **Start Processing**.

4. Wait for the progress bar to complete.

5. Find the cleaned workbook in the `output` folder.

6. Review detailed logs in the `logs` folder when needed.

## Screenshots

Add screenshots of the main window, file selection flow, and successful processing dialog here.

## Notes

- Keep source workbooks closed in Excel while processing to avoid permission errors.
- The app creates required folders automatically if they are missing.
- The original workbook is never overwritten. A cleaned copy is always created in `output`.
