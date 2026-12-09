# PDF_BULK_FILL

Excel-driven bulk PDF filler supporting:
- **Native PDF AcroForm Comb Fields & Checkboxes** (one letter per box, e.g., `RR-Form.pdf`, with configurable sequential or word-wrap box filling via `CombWrap` / `CombLeadingSpace` and `FormatNameWithInitials`)
- **DocType-Matched Data-Driven & Static Image Overlays** (e.g., Old/New employee ID card front & back, company logos/stamps, EXIF orientation normalization, clockwise rotation, and aspect-preserving centering)
- **Coordinate-Based Text Overlays** (full backward compatibility with legacy `TEMPLATE.xlsx`, encrypted `.xlsx` workbooks, `!<CONCAT>`, `SrinkToFit`, and CLDR/Babel `Decimal` currency & locale formatting)

## Quick Start

```bash
# Install in a virtual environment
python3 -m venv .venv
source .venv/bin/activate
pip install -e ".[dev]"

# Run headless CLI with RR-Form.pdf
pdf-bulk-fill \
  --pdf templates/pdf/RR-Form.pdf \
  --template templates/excel/RR-Form_TEMPLATE.xlsx \
  --source-dir data/input \
  --image-dir data/input \
  --output-dir data/output \
  --flatten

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
- [Project Rules](rules.md)
- [Requirements](docs/REQUIREMENTS.md)
- [Project Board](https://github.com/users/vipulasrilanka/projects/2)
