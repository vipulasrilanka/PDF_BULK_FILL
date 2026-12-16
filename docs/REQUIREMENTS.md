# Requirements — PDF_BULK_FILL

## 1. Objective
Build a clean, extensible Python application to bulk-fill PDF documents from Excel data sources, supporting:
1. **Native PDF AcroForm Comb Fields & Checkboxes** — e.g., `RR-Form.pdf`, where each fillable box holds exactly **one character**, plus checkbox selection (`Internet`, `SMS`).
2. **Image Placement** — inserting two employee ID card images (**front** and **back**) cleanly into the top area of `RR-Form.pdf`.
3. **Legacy Coordinate-Based Text Overlays** — full feature parity with the existing overlay workflow (`TEMPLATE.xlsx`, multi-workbook lookups, encrypted Excel files, preprocessors, `!<CONCAT>`, `SrinkToFit`, `session.json`, and Tkinter pickers).

---

## 2. Functional Requirements

### FR-1: Excel Data & Encrypted Workbook Support
- Read record lists (`Data` sheet) and mapping definitions (`Overlay` sheet) from a `TEMPLATE.xlsx` workbook.
- Support looking up values across multiple external `.xlsx` source files by primary key (supporting both numeric and alphanumeric keys). Each lookup must uniquely match a single source row; if multiple rows in the same workbook, worksheet, and key column normalize to the requested key (e.g., numeric `1` and text `"1"`), fail the affected record with an error identifying the workbook, worksheet, key column, normalized key, and all conflicting Excel row numbers while continuing to process records with unique matches.
- Detect and decrypt password-protected `.xlsx` workbooks — both mapping templates (`TEMPLATE.xlsx`) and external source workbooks (`msoffcrypto`) — strictly in memory without writing plaintext temporary files to disk.
- Index loaded sheets once in memory for fast batch lookups.

### FR-2: Template Parsing & Text Preprocessing
- Preserve compatibility with `<key=value>` template definitions, immediate text values, `!<CONCAT><TargetName>` concatenation, and `!<OVERFLOW><TargetName>` (`<Type=Overflow>`) continuation overlays for truncated `FormField` values.
- Support all preprocessors:
  - `changeTextCase` (`UPPER`, `lower`, `Title`)
  - `FormatNameWithInitials` (removes `.` punctuation, separates each initial and surname word with a single space, collapses extra whitespace, and applies optional case `UPPER` default, `lower`, `Title`, or `keep` — e.g., `J.S.DOE` → `J S DOE`)
  - `FormatDate`
  - `NumberToText` (`Integer`, `Floating Point`)
  - `NumberToCurrency` (with Unicode CLDR/Babel currency code & symbol recognition on either side, `Decimal` precision, locale-aware decimal/grouping separators, currency mismatch & ambiguity rejection, optional template-level `Settings` sheet defaults and per-field overrides)
  - `FormatNumber` (same `Decimal` & locale-aware numeric validation)
  - `AddSpace`
- Support fixed-box comb line splitting (e.g., **Full Name** across `22 / 31 / 31` boxes and **Name with Initials** across `20 / 31` boxes) with configurable parameters following layered precedence (**per-field `Overlay` `Param` > optional `Settings` sheet > Python API defaults**):
  - `CombWrap` (`continuous` default | `word` legacy): `continuous` fills boxes sequentially in order with a single space between words (no wasted trailing boxes when a word crosses a line boundary); `word` wraps at word boundaries.
  - `CombLeadingSpace` (`False` default | `True`, applies to `CombWrap=continuous`): when `False`, a word-separator space falling at the start of a new line is consumed so new lines begin cleanly at box 1 (and trailing spaces at line ends are trimmed); when `True`, the separator space is kept in box 1 of the new line.
  - Invalid `CombWrap` or `CombLeadingSpace` values raise `TemplateParseError`.

### FR-3: AcroForm Comb Fields & Checkboxes (`RR-Form.pdf`)
- Populate native AcroForm fields by field name, respecting each field's `MaxLen` and comb spacing (1 character per box):
  - `Serial No` (text)
  - `Zone` (1), `Emp No` (6), `Mem No` (6), `NIC` (12)
  - `Name 1` (22), `Name 2` (31), `Name 3` (31)
  - `Name INI1` (20), `Name INI 2` (31)
  - `Mobile` (10), `Email` (27; lowercase in `RR-Form_TEMPLATE.xlsx` via `changeTextCase(text, lower)`)
  - `Internet` (checkbox), `SMS` (checkbox)
- Enforce strict `MaxLen` and comb-group capacity validation by default (failing overlength records), with two opt-in handling paths:
  - Per-field **`!<OVERFLOW><TargetName>`** (`<Type=Overflow>`) continuation text overlays in `TEMPLATE.xlsx`, which route truncated remainder characters to explicit coordinates using all coordinate text-overlay features (`X`, `Y`, `Origin`, `Align`, `Font`, `FontSize`, `LineSpace`, `SrinkToFit`) and succeed in strict mode with an audit warning (zero data lost).
  - Global `--allow-truncation` to drop excess characters with warnings when no `!<OVERFLOW>` overlay is configured.
- Render crisp appearances so every character sits centered inside its box across macOS Preview, Adobe Acrobat, web browsers, and printing.
- Support both editable and flattened (print-ready) PDF output modes.

### FR-4: Generic DocType-Matched Data-Driven & Constant Image Overlays
- Support two line-by-line `Type=Image` modes in `TEMPLATE.xlsx` (`Overlay` sheet):
  1. **Data-Driven Images** (e.g., Old & New Sri Lankan NIC front/back):
     - `TEMPLATE.xlsx` defines slot geometry (`X`, `Y`, `Width`, `Height`, `Origin`) and accepted `DocType` in `Param`, plus the source workbook/column in `Content`.
     - The data workbook (`employees.xlsx`) stores image asset properties (`<DocType=...><FileName=...><Location=...><Rotation=...><KeepAspect=...>`, with defaults `Location=""`, `Rotation=0`, `KeepAspect=True`).
     - If `image.DocType != slot.DocType` or the source cell is empty, log a warning and skip that overlay slot cleanly. If a referenced image file does not exist on disk, fail the record unless `--skip-missing-images` is enabled.
  2. **Constant / Static Images** (e.g., company logo or rubber stamp):
     - `TEMPLATE.xlsx` defines `FileName`, optional `Location`, `Rotation`, `KeepAspect` directly in `Content` and placement (`X`, `Y`, `Width`, `Height`, `Origin`) in `Param`.
- Apply EXIF orientation normalization and explicit clockwise `Rotation`, preserve aspect ratio when `KeepAspect=True`, and support common formats (`.jpg`, `.jpeg`, `.png`, `.bmp`, `.webp`).

### FR-5: Legacy Coordinate-Based Text Overlays
- Support drawing text at explicit `(X, Y)` coordinates with `pt`, `mm`, and `in` units.
- Automatically detect each PDF template's actual page dimensions (A4, Letter, Legal, etc.).
- Support `Font`, `FontSize`, `LineSpace`, horizontal `Align` (`left` default, `center`, `right`), and `SrinkToFit` / `ShrinkToFit` (word-wrap + font-size reduction within max width/lines and optional first-line indent).

### FR-6: Batch Execution, Session Persistence & UI
- Support both interactive GUI mode (Tkinter file pickers & password prompt) and headless CLI mode (`session.json` / CLI arguments including `--flatten`, `--allow-truncation`, `--skip-missing-images`, `--currency`, `--input-locale`, `--password-env`, `--password-file`, interactive terminal `getpass` fallback, and `--save-session`).
- Save and reload `session.json` for repeatable runs.
- Detect output filename collisions across case-insensitive and Unicode-equivalent filenames before writing.
- Generate one output PDF per record named `<key>-<identifier>.pdf` in the configured output folder, reporting per-record success/failure clearly.

---

## 3. Non-Functional Requirements
- **Code Quality & Modularity**: Clean Python 3.10+ package structure with type hints and clear separation of concerns (Excel loader, template parser, preprocessors, PDF engine, CLI/GUI runner).
- **Testing & Coverage**: Automated `pytest` suite covering all modules with **≥ 80% code coverage** enforced before commit.
- **No External Side Effects**: Temporary decrypted files must always be deleted (even on errors).
