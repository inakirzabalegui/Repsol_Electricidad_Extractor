# AGENTS.md

This document provides essential information for any agentic coding agent working on the Repsol Electricity Extractor codebase.

## Overview
This project is a single-purpose Python utility designed to extract billing information from Repsol electricity invoices (PDF format) and consolidate the data into a single Excel spreadsheet. It handles both standard PDF text extraction and OCR fallback for scanned documents.

## Commands

### Running the Extractor
The primary way to interact with this project is by running the `extract.py` script.

- **Extract and Generate Excel**:
  ```bash
  python3 extract.py
  ```
  This scans the `Inbound/` directory for PDFs, parses them, and updates `XLS/facturas_repsol_electricidad.xlsx`.

- **Extract, Generate Excel, and Rename Source PDFs**:
  ```bash
  python3 extract.py --rename
  ```
  **Warning**: This is a destructive operation. It renames the original PDFs in `Inbound/` to a standardized format (e.g., `Factura_Luz_Bloque_6106..._01012025-01022025.pdf`).

### Dependencies

#### Python Packages
Ensure these are installed in your environment:
- `pdfplumber`
- `openpyxl`

#### System Tools
The script relies on the following system-level binaries being available in the `PATH`:
- `pdftoppm` (part of `poppler-utils`): Used to convert PDF pages to images for OCR.
- `tesseract` (with `spa` language data): Used to perform OCR on scanned pages.

## Code Style & Conventions

### Naming Conventions
- **Functions & Variables**: Use `snake_case`.
- **Classes**: Use `PascalCase` (e.g., `Invoice`).
- **Constants**: Use `UPPER_CASE` (e.g., `INBOUND`, `OUTPUT_XLSX`).
- **Private Helpers**: Prefix internal helper functions with an underscore (e.g., `_num_es`, `_find_first`).

### Typing
- Use Python type hints extensively.
- Use `from __future__ import annotations` (already present).
- Use modern union types (e.g., `float | None` instead of `Optional[float]`).
- Use `pathlib.Path` for all filesystem paths instead of string manipulation.

### Regex & Parsing Logic
The parser is heavily reliant on regular expressions. Because the input is often OCR-derived, regexes must be **highly tolerant** of common OCR errors:
- **Character Substitutions**: Handle `º`, `°`, `*`, `?`, `2`, `"`, `'` as variants of the "number" symbol.
- **Digit Confusion**: Handle `O` vs `0` and `D` vs `0` in numeric strings (especially for CUPS and Contador).
- **Format Variations**: Handle both `DD.MM.YYYY` and `DD/MM/YYYY`.
- **Whitespace**: Use `\s*` and `[\s\S]*?` to account for unexpected line breaks or extra spaces caused by multi-column reflow.

### Error Handling
- Do **not** let a single failing PDF crash the entire extraction process.
- Wrap the per-file processing logic in a `try...except` block within the main loop.
- Log errors (using `print(..., file=sys.stderr)`) with clear identifiers (e.g., `❌ Error processing <filename>: <error_message>`).
- Use `check=True` when running `subprocess` commands to ensure system tool failures are caught.

### Data Structures
- Use `@dataclass` for structured data like `Invoice`.
- The `Invoice` dataclass is the single source of truth for the Excel output.

## Architecture Notes

### Two PDF Layouts
The parser must support two distinct layouts:
1. **Layout A (Legacy)**: Single-page bills.
2. **Layout B (Current)**: Multi-page bills (Page 1: Summary, Page 3: Contract details).

The parser should attempt Layout B patterns first and fall back to Layout A.

### OCR Pipeline
1. Try `pdfplumber` text extraction.
2. If a page returns no text, invoke `pdftoppm` to create a high-resolution (300 DPI) PNG.
3. Run `tesseract` with the `spa` (Spanish) language pack on the PNG.
4. Concatenate all page contents into a single string for parsing.

## Adding New Fields
When adding a new field to the extraction process, you **must** update three locations:
1. The `Invoice` dataclass definition.
2. The `parse_invoice` function logic (regex/extraction).
3. The `COLUMNS` list (to ensure the new field appears in the Excel output).
4. If the field is monetary, add its key to `eur_fields` in `write_excel`.
