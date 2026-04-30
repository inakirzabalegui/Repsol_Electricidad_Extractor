# Repsol Electricity Invoice Extractor

## Overview

This Python utility is designed to automate the extraction of billing information from Repsol electricity invoices in PDF format. It parses the data (handling both standard text-based PDFs and scanned/image-based PDFs via OCR) and consolidates all extracted information into a single, organized Excel spreadsheet.

The tool is particularly useful for managing multiple invoices from different months and years, providing a structured view of consumption, costs, and contract details.

## Key Features

- **Hybrid Extraction**: Uses `pdfplumber` for direct text extraction and `Tesseract OCR` as a fallback for scanned documents.
- **Automated Consolidation**: Automatically scans an input directory and updates a master Excel file.
- **Robust Parsing**: Uses highly tolerant regular expressions designed to overcome common OCR errors (e.g., character substitutions like `0` vs `O`, or `º` vs `°`).
- **Standardized Renaming**: Includes an optional feature to rename original PDF files to a standardized, readable format based on the invoice content.
- **Multi-Layout Support**: Handles both legacy (single-page) and current (multi-page) Repsol invoice layouts.

## Prerequisites

### System Dependencies

Before running the script, ensure the following system-level tools are installed and available in your `PATH`:

1.  **Poppler (for `pdftoppm`)**: Used to convert PDF pages to images for OCR processing.
    - *macOS*: `brew install poppler`
    - *Ubuntu/Debian*: `sudo apt-get install poppler-utils`
2.  **Tesseract OCR**: The OCR engine used for scanned PDFs.
    - *macOS*: `brew install tesseract tesseract-lang` (ensure Spanish `spa` pack is included)
    - *Ubuntu/Debian*: `sudo apt-get install tesseract-ocr tesseract-ocr-spa`

### Python Dependencies

The project requires Python 3.10+. You can install the necessary Python packages using `pip`:

```bash
pip install pdfplumber openpyxl
```

## Project Structure

- `Inbound/`: Place your raw Repsol PDF invoices here.
- `XLS/`: The destination directory for the generated Excel spreadsheet (`facturas_repsol_electricidad.xlsx`).
- `extract.py`: The main execution script.
- `AGENTS.md`: Documentation for developers and AI agents working on the codebase.

## Usage

### 1. Basic Extraction
To scan the `Inbound/` folder, extract data from all found PDFs, and update the Excel file:

```bash
python3 extract.py
```

### 2. Extraction and File Renaming
If you want to extract the data **and** rename the original PDF files in the `Inbound/` folder to a standardized format (e.g., `Factura_Luz_Bloque_..._date_range.pdf`), use the `--rename` flag:

```bash
python3 extract.py --rename
```

**⚠️ Warning:** The `--rename` operation is destructive. It modifies the original filenames in your `Inbound/` directory.

## Example Workflow

1.  **Prepare**: Drop your downloaded Repsol PDFs into the `Inbound/` folder.
2.  **Run**: Execute `python3 extract.py`.
3.  **Result**: Open `X/facturas_repsol_electricidad.xlsx` to see a complete table containing:
    - Invoice number, Contract number, and CUPS.
    - Billing period (months and year).
    - Energy consumption (kWh).
    - Detailed costs (Fixed term, Energy, VAT, Electricity Tax, etc.).
    - Total invoice amount.

## Error Handling

The script is designed to be resilient. If a specific PDF is corrupted or fails to parse, the script will:
1. Log an error to `stderr` with a ❌ icon.
2. Skip the problematic file.
3. Continue processing the remaining PDFs in the queue.
