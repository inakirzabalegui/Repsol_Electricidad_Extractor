# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## What this project does

Single-purpose extractor for electricity bills issued by **Repsol Comercializadora de Electricidad y Gas** to a homeowners' association ("comunidad de vecinos"). PDFs are dropped in `Inbound/`, the script extracts billing fields, and writes a consolidated workbook to `XLS/facturas_repsol_electricidad.xlsx`. Optionally renames the original PDFs to `Factura_Luz_Bloque_<numfactura>_<periodo>.pdf`.

## Commands

```bash
python3 extract.py             # extract all PDFs in Inbound/ and (re)write the Excel
python3 extract.py --rename    # also rename the original PDFs in Inbound/ (destructive, in place)
```

Dependencies: `pdfplumber`, `openpyxl` (Python), and the system tools `tesseract` (with `spa` language data) + `pdftoppm` for OCR fallback.

There are no tests, no linter, no build step.

## Architecture

The whole pipeline lives in `extract.py`. Three things are non-obvious and worth understanding before editing:

**1. Two PDF flavors, one parser.** Repsol PDFs in this dataset are scans where every page is one big image. `extract_text()` tries `pdfplumber` page-by-page; if a page has no extractable chars it falls back to `pdftoppm -r 300` + `tesseract -l spa`. All pages are concatenated because some fields (e.g. `Nº de contador`) only appear on page 3 of the newer layout. Downstream regexes are tolerant of typical OCR confusions — `kWh` may render as `kwh`, `kKWh`, `kwWh`; `º` may render as `*`, `°`, `?`, `2`, `"` or `'`; the first `0` of the CUPS may render as `O`; `21` inside `(21 %)` may OCR as `Q1` or `2I` or `Z1`.

**2. Two bill layouts, one parser.** Repsol changed the invoice template around March 2025:

- *Layout A* (Enero/Febrero 2025): single-page bill, top-right block has `TOTAL FACTURA`, period reads `del DD.MM.YYYY al DD.MM.YYYY`, breakdown table has `Término fijo punta + valle`, `Consumo Punta + Llano + Valle`, `Equipos de medida + Financiación Bono Social`. Emission date appears as `Fecha y N* Factura: DD.MM.YYYY / 6106…`.
- *Layout B* (Marzo 2025 →): multi-page bill, page 1 has a customer-friendly summary with top-level totals (`Término fijo`, `Energía`, `Otros conceptos`, `Impuestos`), period reads `DD/MM/YYYY - DD/MM/YYYY`, and `N° de contador` lives on page 3. Inside Layout B, early bills (Junio/Agosto 2025) skip `Fecha de emisión` and only carry `Fecha de cobro` (used as fallback). Some 2026 bills (e.g. Marzo 26) come back with the breakdown reflowed into a separate column block by OCR, so `Impuesto Eléctrico` and `IVA` values do not sit next to their labels — those values are recovered by computation (see quirks below).

The parser tries the Layout-B regex first and falls back to Layout-A patterns for each field, so adding a new bill in either format should work without conditional branching.

**3. Multi-column reflow on page 3 (Layout B).** The contract page presents `Nº de contador`, `Nº contrato de acceso`, `Referencia` as a 3-column header above a 3-row of values. OCR linearizes this row-by-row, so the contador value (`0060020221`) is *not* the first number after the label — it's the first number on the line *after* the header line. The contador regex spans newlines (`[\s\S]{0,300}?`) and pins on the exact 10-digit shape `[D0O]\d{9}` (the doc-issued contador IDs always start with `0`).

The `Invoice` dataclass is the single source of truth for what gets written to Excel; `COLUMNS` maps its fields to the spreadsheet header in order.

## Data quirks specific to these bills

- `Nº Contrato` is always `4302700855` for this comunidad. `CUPS` is always `ES0021000005517382KR1F`. `Nº de contador` is always `0060020221`. Use them as sanity checks.
- The CUPS is the field most damaged by OCR. The first `0` after `ES` is regularly read as `O` (giving 22 chars `ESO021…`) and occasionally OCR doubles the digit (giving 23 chars `ESO0021…`). `_normalize_cups()` undoes both: replaces `O→0` in the digit zone, and trims a single duplicated leading `0` when the digit run has 17 instead of 16 digits.
- `IVA` is normally 21 % but Repsol issued bills at 10 % during the temporary government rebates (e.g. Marzo 2026). The IVA regex accepts any 1–2 digit percentage; do **not** hard-code 21.
- When OCR reflows the page-2 breakdown into a separate column block (observed in Marzo 2026), `Impuesto Eléctrico` and `IVA` cannot be matched on the same line as their labels. We fall back to computation: `IVA = pct × base` (from the `IVA (X %) de YYY,YY` line) and `Impuesto Eléctrico = total Impuestos − IVA` (from the page-1 summary).
- `Otros conceptos` in the spreadsheet aggregates what Repsol displays as separate buckets:
  - Layout A: `Equipos de medida + Financiación Bono Social`.
  - Layout B: `Conceptos de distribuidora + Otros conceptos` (the page-1 summary may show one or both — sum what is present).
- `Consumo en este periodo (kWh)` has three sources, tried in order: (a) the explicit `Consumo en este periodo X,XX kWh` line in Layout B, (b) summing the three integer Punta/Llano/Valle readings on Layout A's `Consumo del periodo (Real) hasta DD.MM.YYYY` line, (c) summing the three decimal `Consumo Punta/Llano/Valle … kWh x …` lines from the calculations block.

## When adding new bill fields

New fields live in three places that must stay in sync: the `Invoice` dataclass, the `parse_invoice()` body, and the `COLUMNS` list (plus `eur_fields` in `write_excel()` if it's monetary). For any field that lives in the page-2 breakdown block, test against at least one Layout-A bill, one normal Layout-B bill, and one Layout-B bill where the breakdown reflowed into separate columns (e.g. `1.- REPSOL MARZO 26.pdf`) — that last variant is where regexes break.
