# PDF_BULK_FILL

Excel-driven bulk PDF filler supporting:
- **Native PDF AcroForm Comb Fields & Checkboxes** (one letter per box, e.g., `RR-Form.pdf`, with configurable sequential or word-wrap box filling via `CombWrap` / `CombLeadingSpace` and `FormatNameWithInitials`)
- **DocType-Matched Data-Driven & Static Image Overlays** (e.g., Old/New employee ID card front & back, company logos/stamps, EXIF orientation normalization, clockwise rotation, and aspect-preserving centering)
- **Coordinate-Based Text Overlays** (full backward compatibility with legacy `TEMPLATE.xlsx`, encrypted `.xlsx` workbooks, `!<CONCAT>`, `SrinkToFit`, and CLDR/Babel `Decimal` currency & locale formatting)

> **Full Manual (for Users & AI Assistants):** See **[docs/USER_GUIDE.md](docs/USER_GUIDE.md)** for the complete, self-contained specification of every CLI flag, `TEMPLATE.xlsx` sheet/tag, `Settings` option, preprocessing function signature, overlay engine default, `session.json` schema, and copy-paste recipes — no source-code inspection required.

## Quick Start

```bash
# Install in a virtual environment
python3 -m venv .venv
source .venv/bin/activate
pip install -e ".[dev]"

# Run headless CLI with a self-contained dataset folder (e.g. data/Test/)
# Reads data/Test/employees.xlsx & data/Test/ids/, writes PDFs to data/Test/output/
pdf-bulk-fill \
  --pdf templates/pdf/RR-Form.pdf \
  --template data/Test/TEMPLATE.xlsx \
  --flatten

# Or override source/image/output paths explicitly:
# pdf-bulk-fill \
#   --pdf templates/pdf/RR-Form.pdf \
#   --template data/Test/TEMPLATE.xlsx \
#   --source-dir data/Test \
#   --image-dir data/Test \
#   --output-dir data/Test/output \
#   --flatten

# Optional flags:
#   --allow-truncation      Truncate overlength AcroForm values with warnings instead of failing
#   --skip-missing-images   Skip missing image files with warnings instead of failing
#   --currency LKR          Default expected ISO 4217 currency code
#   --input-locale en_US    Default input number locale
#   --save-session out.json Save resolved paths and options to a reusable session file

# Or run using a saved session.json
pdf-bulk-fill --session session.json

# Or launch interactive Tkinter file/password dialogs
pdf-bulk-fill --gui
```

## Local Dataset Layout (`data/`, gitignored)
Each company or batch lives in its own folder under `data/<dataset>/`:
```text
data/<dataset>/
├── TEMPLATE.xlsx    # Cloned from templates/excel/RR-Form_TEMPLATE.xlsx
├── employees.xlsx   # Source employee data (Sheet: Employees, <Location=ids>)
├── ids/             # Normalized <EmpID>_front.png & <EmpID>_back.png images
├── output/          # Default output directory when --output-dir is omitted
└── raw/             # Optional untouched HR drops (source sheets & raw NIC folders)
```

## Template Formatting & Comb Options (`TEMPLATE.xlsx`)
- **Preprocessors (`Overlay` → `PreProcess`):** `changeTextCase(text, UPPER|lower|Title)`, `FormatNameWithInitials(text[, UPPER|lower|Title|keep])`, `FormatDate(text, %Y/%m/%d)`, `NumberToText(...)`, `NumberToCurrency(...)`, `FormatNumber(...)`, `AddSpace(...)`.
- **Comb-group layout options** (precedence: per-field `Overlay` → `Param` > optional `Settings` sheet > defaults):
  - `<CombWrap=continuous|word>` (default `continuous` — fills comb boxes sequentially in order with 1 space between words)
  - `<CombLeadingSpace=False|True>` (default `False` — omits a boundary space at box 1 of a new line when `CombWrap=continuous`)

## Running Tests & Coverage
```bash
pytest -v
```
All commits require passing tests with **≥ 80% code coverage** (enforced automatically by `pyproject.toml`).

## Documentation
- **[End-User & Reference Guide](docs/USER_GUIDE.md)** — Complete manual for humans & AI agents (CLI, `TEMPLATE.xlsx`, preprocessors, overlays, `session.json`, recipes, troubleshooting)
- [Requirements](docs/REQUIREMENTS.md)
- [Project Rules](rules.md)
- [Project Board](https://github.com/users/vipulasrilanka/projects/2)
