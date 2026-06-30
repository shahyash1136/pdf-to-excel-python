# PDF to Excel Extractor

This project is a desktop application that lets you upload a PDF file, extract tables from it, and save the result as an Excel workbook.

## What the app does

The app can:

- Open a PDF from your computer
- Detect whether the PDF is digital or scanned
- Extract tables from each page
- Use OCR for scanned pages when needed
- Merge tables with the same headers into a single worksheet
- Save the final workbook to the Output folder
- Show progress and error messages while processing

## Features

- Browse and select a PDF file
- Enter a password for password-protected PDFs
- Extract tables from digital PDFs
- Extract tables from scanned PDFs using OCR
- Generate a workbook with one sheet per merged table group
- Open the output folder after conversion

## Requirements

- Python 3.10+
- Tesseract OCR installed and available on PATH for scanned PDFs

## Installation

1. Open the project folder in PowerShell.
2. Create and activate a virtual environment:

```powershell
python -m venv .venv
.venv\Scripts\Activate.ps1
```

3. Install the required packages:

```powershell
python -m pip install --upgrade pip
pip install -r requirements.txt
```

## Install Tesseract (Windows)

1. Download and install Tesseract from the official installer.
2. Make sure the `tesseract` executable is available in your PATH.
3. Verify the install:

```powershell
tesseract --version
```

## How to start the app

From the project folder, run:

```powershell
python main.py
```

You can also use:

```powershell
python run_app.py
```

## How to use it

1. Launch the app.
2. Click Browse and select a PDF file.
3. If the PDF is password protected, enter the password.
4. Click Generate Excel.
5. Wait for the processing to finish.
6. The Excel file will be created in the Output folder.

## Project structure

```text
project/
├── main.py
├── ui.py
├── pdf_processor.py
├── table_extractor.py
├── table_merger.py
├── excel_writer.py
├── utils.py
├── config.py
├── requirements.txt
├── README.md
├── .gitignore
├── Output/
├── Logs/
└── Assets/
```

## Git ignore note

This repository ignores generated files and local data such as:

- PDF files
- Excel files
- Output and Log folders
- Virtual environments

This helps protect sensitive PDFs and avoid committing generated artifacts.

## Troubleshooting

- If OCR fails, confirm that Tesseract is installed and available in PATH.
- If a PDF is password-protected, enter the password in the password field.
- If no tables are found, the PDF may contain no structured tables or may be image-based.
- If PowerShell blocks activation of the virtual environment, run:

```powershell
Set-ExecutionPolicy -Scope CurrentUser RemoteSigned
```

## Notes

This project uses a modular backend and a desktop UI so it can be run locally as a complete application.
