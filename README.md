# Lottery Ticket Generator

Generate printable lottery tickets as an Excel spreadsheet (.xlsx) with optional PDF export. Built for the school lottery fundraiser at Lycée Français René Cassin / Den Franske Skolen (Oslo).

## Overview

The generator produces a multi-sheet Excel workbook where:

- A **Config** sheet holds all editable text (school names, descriptions, draw date, price, etc.). Changing a value there updates every ticket automatically via formulas.
- **Ticket sheets** each contain 200 tickets (8 rows x 25 columns), with embedded sponsor logo and QR code on every ticket.
- Duplicate images are automatically deduplicated inside the `.xlsx` to keep file size manageable.

Each ticket includes:
- Ticket number
- School names in French and Norwegian
- Lottery description in both languages
- Buyer name and phone fields
- Draw date, ticket price, and results URL
- Sponsor logo and QR code

## Quick Start

```bash
./build.sh
```

This will:
1. Create the virtual environment and install dependencies via `uv run` (if needed)
2. Generate the Excel file with 7000 tickets
3. Export to PDF via LibreOffice

## Requirements

- [uv](https://docs.astral.sh/uv/) (installs Python 3.13 itself if missing)
- LibreOffice (for PDF export only, must be installed at `/Applications/LibreOffice.app` on macOS)

Python dependencies are declared in `pyproject.toml` and locked in `uv.lock`; `uv run` installs them automatically.

## Scripts

### `generate_lottery_tickets.py`

Main generator. Creates the Excel workbook from scratch.

```bash
uv run generate_lottery_tickets.py [OPTIONS]
```

| Option | Default | Description |
|---|---|---|
| `--tickets N` | 7600 | Total number of tickets (rounded up to a multiple of 200) |
| `--start N` | 1 | First ticket number |
| `--logo FILE` | none | Sponsor logo image file |
| `--logo-bw` | off | Convert logo to pure black & white |
| `--logo-px N` | 80 | Logo display size in pixels |
| `--qr-url URL` | `https://www.lfo.no` | URL encoded in the QR code |
| `--qr-px N` | 80 | QR code display size in pixels |
| `-o, --output FILE` | `loterie_2026_template.xlsx` | Output file path |

### `apply_formatting.py`

Re-applies font sizes from the Config sheet (column D) to all tickets. Useful after manually editing font sizes in the Config sheet.

```bash
uv run apply_formatting.py loterie_2026_template.xlsx
uv run apply_formatting.py input.xlsx -o output.xlsx
```

### `propagate_layout.py`

Copies column widths and row heights from the first ticket sheet to all others. Optionally also applies font sizes from the Config sheet.

```bash
uv run propagate_layout.py loterie_2026_template.xlsx
uv run propagate_layout.py input.xlsx --fonts       # also apply font sizes
uv run propagate_layout.py input.xlsx -o output.xlsx
```

### `export_pdf.py`

Exports the ticket sheets to PDF using LibreOffice (the Config sheet is hidden before export).

```bash
uv run export_pdf.py loterie_2026_template.xlsx
uv run export_pdf.py input.xlsx -o output.pdf
```

## Ticket Layout

Each ticket occupies an 8-column x 8-row block in the spreadsheet:

```
+-----------------------------------------------+
| [No. XXXX]                      [No. XXXX]    |
| School (FR)        med    School (NO)     [QR] |
|                   [logo]                       |
| Lottery desc (FR)         Lottery desc (NO)    |
| Nom: ___________          Trekning: 30 avr.    |
| Tel.: ___________                              |
| Results (FR)              Results (NO)   Price |
|                                                |
+-----------------------------------------------+
```

The left half is a buyer stub (French), the right half is the organizer stub (Norwegian). Both share the same ticket number.

## Workflow

1. **Generate** the Excel file with `generate_lottery_tickets.py`
2. **Edit** text and font sizes in the Config sheet using Excel/LibreOffice
3. **Apply formatting** changes with `apply_formatting.py` (if font sizes were changed)
4. **Propagate layout** with `propagate_layout.py` (if column/row dimensions were changed)
5. **Export** to PDF with `export_pdf.py`
