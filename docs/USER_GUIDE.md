# PDF_BULK_FILL — End-User & Reference Guide

> **Complete self-contained specification (human- and AI-readable).**
> Everything required to install, configure, author `TEMPLATE.xlsx`, invoke `pdf-bulk-fill`, replay `session.json`, or call the Python API is documented here without needing to inspect `src/`.

## Table of Contents

1. [Overview & Data Flow](#1-overview--data-flow)
2. [Installation & Dataset Layout](#2-installation--dataset-layout)
3. [CLI Reference (`pdf-bulk-fill`)](#3-cli-reference-pdf-bulk-fill)
4. [`TEMPLATE.xlsx` Specification](#4-templatexlsx-specification)
   - [4.1 `Data` Sheet](#41-data-sheet-record-list)
   - [4.2 `Overlay` Sheet & `<key=value>` Grammar](#42-overlay-sheet--keyvalue-grammar)
   - [4.3 `!<CONCAT><TargetName>` Directive](#43-concattargetname-directive)
   - [4.4 `!<OVERFLOW><TargetName>` Directive (Truncated Box Continuation)](#44-overflowtargetname-directive-truncated-box-continuation)
   - [4.5 Optional `Settings` Sheet & Precedence Rules](#45-optional-settings-sheet--precedence-rules)
5. [Preprocessing Functions Reference (`PreProcess` Column)](#5-preprocessing-functions-reference-preprocess-column)
   - [5.1 `changeTextCase`](#51-changetextcase)
   - [5.2 `FormatNameWithInitials`](#52-formatnamewithinitials)
   - [5.3 `FormatDate`](#53-formatdate)
   - [5.4 `NumberToText`](#54-numbertotext)
   - [5.5 `NumberToCurrency`](#55-numbertocurrency)
   - [5.6 `FormatNumber`](#56-formatnumber)
   - [5.7 `AddSpace`](#57-addspace)
6. [Overlay Engines & Critical Defaults](#6-overlay-engines--critical-defaults)
   - [6.1 AcroForm Comb Fields & Checkboxes (`Type=FormField`)](#61-acroform-comb-fields--checkboxes-typeformfield)
   - [6.2 Image Overlays (`Type=Image`)](#62-image-overlays-typeimage)
   - [6.3 Coordinate-Based Text Overlays (`Type=File` / `Type=Text`)](#63-coordinate-based-text-overlays-typefile--typetext)
7. [`session.json` Schema & Replay Rules](#7-sessionjson-schema--replay-rules)
8. [Encrypted Excel Workbooks](#8-encrypted-excel-workbooks)
9. [Copy-Paste End-to-End Recipes](#9-copy-paste-end-to-end-recipes)
10. [Troubleshooting & Common Errors](#10-troubleshooting--common-errors)
11. [Python Library API Summary](#11-python-library-api-summary)

---

## 1. Overview & Data Flow

`PDF_BULK_FILL` generates one output PDF per record listed in `TEMPLATE.xlsx` by combining:
1. **Native PDF AcroForm fields** — comb boxes (1 character per box), standard text fields, and checkboxes (`Type=FormField`).
2. **Image overlays** — data-driven `DocType`-matched images (e.g., Old vs. New ID cards) and constant/static images like logos or rubber stamps (`Type=Image`).
3. **Coordinate-based text overlays** — drawing text at `(X, Y)` coordinates with `pt`/`mm`/`in` units, multi-line wrapping, and `SrinkToFit` / `ShrinkToFit` (`Type=File`, `Type=Text`).

```mermaid
flowchart LR
    T["TEMPLATE.xlsx\n(Data, Overlay, Settings?)"] --> R["pdf-bulk-fill Runner"]
    S["Source .xlsx Workbook(s)\n(e.g., employees.xlsx)"] --> R
    I["Image Assets\n(e.g., ids/*.png)"] --> R
    P["PDF Template\n(e.g., RR-Form.pdf)"] --> R
    J["Optional session.json\n& CLI Flags"] --> R
    R --> O["Output PDFs\n<output-dir>/<key>-<identifier>.pdf"]
```

### Rendering Order per Page
For each record on the selected PDF page (`--page`, default `0`), overlays execute in this exact order:
1. **Image overlays** (`Type=Image`)
2. **Coordinate text overlays** (`Type=File`, `Type=Text`)
3. **AcroForm fields & checkboxes** (`Type=FormField`)
4. **Overflow continuation text overlays** (`!<OVERFLOW><TargetName>`, `Type=Overflow`) — drawn only for fields that exceeded `MaxLen` / comb-group capacity
5. **Optional flattening** (`--flatten` bakes AcroForm widgets into static page content so they display identically in every viewer and printer)

---

## 2. Installation & Dataset Layout

### Requirements & Installation
- **Python:** 3.10+
- **Install:**
  ```bash
  python3 -m venv .venv
  source .venv/bin/activate
  pip install -e ".[dev]"
  ```
- This registers the `pdf-bulk-fill` console command.

### Recommended Per-Dataset Folder Layout (`data/`, gitignored)
Store each dataset in its own self-contained directory under `data/<dataset>/`:

```text
data/<dataset>/
├── TEMPLATE.xlsx     # Cloned from templates/excel/RR-Form_TEMPLATE.xlsx
├── employees.xlsx    # Source data workbook (referenced by Overlay Content)
├── ids/              # Normalized images (e.g., EMP001_front.png, EMP001_back.png)
├── output/           # Default output directory when --output-dir is omitted
└── raw/              # Optional untouched source drops (originals / raw scans)
```

When you use this layout, you only need `--pdf` and `--template`:
- `--source-dir` defaults to the directory containing `TEMPLATE.xlsx` (`data/<dataset>/`).
- `--image-dir` defaults to `--source-dir` (`data/<dataset>/`).
- `--output-dir` defaults to `<template_dir>/output` (`data/<dataset>/output/`).

---

## 3. CLI Reference (`pdf-bulk-fill`)

```bash
pdf-bulk-fill [OPTIONS]
```

### All Command-Line Options

| Flag | Type / Action | Default | Description |
| :--- | :--- | :--- | :--- |
| `--pdf PATH` | string | `None` (or from `--session`) | Path to the base PDF template (e.g., `templates/pdf/RR-Form.pdf`). |
| `--template PATH` | string | `None` (or from `--session`) | Path to `TEMPLATE.xlsx`. |
| `--output-dir DIR` | string | `<template_dir>/output` | Directory where generated PDFs are written (created automatically if missing). |
| `--source-dir DIR` | string | `<template_dir>` | Base directory for resolving external `.xlsx` files named in `Overlay` → `Content`. Takes precedence over `sourceFiles` paths in `--session`. |
| `--image-dir DIR` | string | Effective `--source-dir` | Base directory for resolving relative image paths (`<Location>` + `<FileName>`). |
| `--page INT` | int | `0` | Zero-based page index in the PDF template to fill. |
| `--flatten` / `--no-flatten` | boolean | `False` | Bake AcroForm widgets into static print-ready content (`doc.bake(annots=False, widgets=True)`). |
| `--allow-truncation` / `--no-allow-truncation` | boolean | `False` | Truncate overlength AcroForm fields or comb groups with `[WARN]` messages instead of failing the record. |
| `--skip-missing-images` / `--no-skip-missing-images` | boolean | `False` | Skip missing image files on disk with `[WARN]` messages instead of failing the record. |
| `--currency CODE` | string | `None` | Default expected ISO 4217 currency code (e.g., `LKR`, `USD`, `EUR`) or unambiguous symbol. Validated eagerly before any PDF is generated. |
| `--input-locale LOCALE` | string | `None` | Default input number locale (e.g., `en_US`, `en_LK`, `de_DE`, `fr_FR`, `fr_CA`). Validated eagerly before any PDF is generated. |
| `--session PATH` | string | `None` | Path to a `session.json` file supplying paths and options. Any explicit CLI flag overrides the corresponding value in `session.json`. |
| `--save-session PATH` | string | `None` | Save the resolved absolute paths and effective execution options to a reusable JSON session file (never saves workbook passwords). |
| `--password-env VAR` | string | `None` | Name of an environment variable holding the password for encrypted Excel workbooks (for unattended headless runs). Mutually exclusive with `--password-file`. |
| `--password-file PATH` | string | `None` | Path to a UTF-8 secret file containing either a single-line workbook password or a JSON object mapping filenames to passwords (e.g., `{"TEMPLATE.xlsx": "...", "employees.xlsx": "...", "*": "default"}`). Mutually exclusive with `--password-env`. |
| `--gui` | flag | `False` | Launch Tkinter file pickers and encrypted-workbook password dialogs for missing inputs. |

### Interactive GUI Auto-Trigger
If you invoke `pdf-bulk-fill` with **none** of `--session`, `--pdf`, or `--template` (or pass `--gui`), Tkinter dialogs automatically open to select missing files and prompt for Excel passwords if an encrypted workbook is encountered.

### Output Format & Exit Codes
- **stdout:** Summary line (`Completed: <succeeded>/<total> succeeded, <failed> failed.`) and one `[OK]   <key> -> <output_path>` line per succeeded record.
- **stderr:** Per-record `[FAIL] <key> (<identifier>): <error>` lines, `[WARN] <key>: <warning>` lines, and top-level `Error: <message>` lines.
- **Exit code `0`:** All records succeeded (`failed == 0`).
- **Exit code `1`:** One or more records failed, or a configuration/template/session error occurred before batch processing.

---

## 4. `TEMPLATE.xlsx` Specification

A template workbook contains two required sheets (**`Data`** and **`Overlay`**) and one optional sheet (**`Settings`**). All cells are read with `data_only=True` (cached formula results are used).

### 4.1 `Data` Sheet (Record List)

Defines which records to generate and in what order.

| Column | Index (0-based) | Name | Required | Rules |
| :---: | :---: | :--- | :---: | :--- |
| **A** | `0` | `Index` | Yes | Positive integer (`1`, `2`, `3`, ...). Non-digit header row (e.g., `"Index"`) is skipped. **Reading stops immediately at the first empty cell in Column A.** |
| **B** | `1` | `PrimaryKey` | Yes | Record lookup key (numeric or alphanumeric). Normalized by stripping whitespace and converting integer floats (`1001.0` → `"1001"`). Reading stops if blank. |
| **C** | `2` | `Notes` | No | Ignored by parser (useful for human notes like `OLD NIC \| MemNo 000001`). |
| **D** | `3` | `Reserved` | No | Ignored by parser. |
| **E** | `4` | `Identifier` | No | Suffix for the output filename. Defaults to `PrimaryKey` if empty. |

#### Output Filenames & Collision Detection
- Each record is written to `<output-dir>/<PrimaryKey>-<Identifier>.pdf`.
- Both segments are Unicode-normalized (NFC), unsafe path characters (`\x00-\x1f<>:"/\|?*`) are replaced with `_`, and outer spaces/dots are stripped (falling back to `record` if empty).
- Before writing any file, the batch checks for **canonical caseless Unicode filename collisions** (`NFD(casefold(NFD(name)))`) to protect case-insensitive filesystems (macOS APFS/HFS+, Windows NTFS). Colliding records fail cleanly without overwriting each other.

---

### 4.2 `Overlay` Sheet & `<key=value>` Grammar

Defines every field, text overlay, concatenation, and image slot mapped onto the PDF.

| Column | Index (0-based) | Name | Required | Purpose |
| :---: | :---: | :--- | :---: | :--- |
| **A** | `0` | `Index` | Yes | Integer (`1`, `2`, ...). Non-digit header skipped; **reading stops at first blank cell in Column A or blank Column C**. |
| **B** | `1` | `Name` | Yes | Logical name of the overlay (or `!<CONCAT><TargetName>`). Used as the default PDF field name for `FormField` if `<Field=...>` is omitted. |
| **C** | `2` | `Content` | Yes | `<key=value>` tags specifying `<Type=...>` and data source. |
| **D** | `3` | `Param` | Depends | `<key=value>` tags controlling placement, PDF field mapping, comb wrapping, font/size, or image slot geometry. |
| **E** | `4` | `PreProcess` | No | `<key=value>` tags specifying a `<Function=...>` preprocessor and optional per-field `<Currency=...>` / `<Locale=...>` / `<InputLocale=...>`. |

#### `<key=value>` Parsing Rules
- A cell contains zero or more `<Key=Value>` tags concatenated without delimiters, e.g.:
  `<Type=FormField><File=employees.xlsx><Sheet=Employees><PrimaryKey=A><Value=G>`
- Empty cells or literal `None` parse as `None`.
- Values for **literal-string keys** are always preserved as trimmed strings (preserving leading zeros and precision):
  `Text`, `FileName`, `DocType`, `Field`, `PrimaryKey`, `PrimeryKey`, `Sheet`, `File`, `Value`, `Location`, `Currency`, `Locale`, `InputLocale`, `CombWrap`, `CombLeadingSpace`, `Align`.
- Values for all other keys are auto-converted to `int` or `float` when numeric, or parsed as a function call when matching `FuncName(arg1, arg2, ...)`.
- Legacy typo `<PrimeryKey=...>` is automatically accepted as an alias for `<PrimaryKey=...>`.

#### Supported `Content` Types (`<Type=...>`)

| `Type` | Purpose | Required `Content` Keys |
| :--- | :--- | :--- |
| `FormField` | Populate a PDF AcroForm text field, comb group, or checkbox. | External lookup: `<File=...><Sheet=...><PrimaryKey=COL><Value=COL>` **or** static text: `<Text=...>` |
| `Image` | Place a data-driven or constant/static image inside a box. | Data-driven: `<File=...><Sheet=...><PrimaryKey=COL><Value=COL>` **or** constant/static: `<FileName=...>` (plus optional `<Location=...>`, `<Rotation=...>`, `<KeepAspect=...>`) |
| `File` | Coordinate-based text overlay sourced from an external `.xlsx` file. | `<File=...><Sheet=...><PrimaryKey=COL><Value=COL>` |
| `Text` | Coordinate-based text overlay using static literal text. | `<Text=...>` |
| `Overflow` | Coordinate-based text overlay receiving truncated remainder characters from a previously defined `FormField` (requires `Name = !<OVERFLOW><TargetName>`). | `<Type=Overflow>` (plus `X`, `Y`, and optional `Origin`/`Align`/`Font`/`FontSize`/`LineSpace`/`Function=SrinkToFit(...)` in `Param`) |

*Note on Excel lookups:* `PrimaryKey` and `Value` take Excel column letters (e.g., `A`, `G`, `AA`). Source sheets are indexed starting at **row 2** (row 1 is treated as headers). If a primary key is missing in the source sheet, that record fails with `ExcelLoadError`. Empty cells return `""` without failing.

---

### 4.3 `!<CONCAT><TargetName>` Directive

To concatenate multiple columns or literal separators into a single text overlay **or** AcroForm field:
1. Define the target overlay row first (with `Name = TargetName`).
2. Add one or more subsequent `Overlay` rows with `Name = !<CONCAT><TargetName>`.
3. Each concat row's resolved (and preprocessed) value is appended in order to `TargetName`'s string.

**Example:** Combining `FirstName`, a space, and `LastName` into `ApplicantName`:

| Index | Name | Content | Param | PreProcess |
| :---: | :--- | :--- | :--- | :--- |
| 1 | `ApplicantName` | `<Type=File><File=employees.xlsx><Sheet=Employees><PrimaryKey=A><Value=B>` | `<X=72><Y=650><Font=Helvetica><FontSize=11>` | `<Function=AddSpace(text, 1)>` |
| 2 | `!<CONCAT><ApplicantName>` | `<Type=File><File=employees.xlsx><Sheet=Employees><PrimaryKey=A><Value=C>` | | `<Function=changeTextCase(text, UPPER)>` |

- `TargetName` must match a **previously defined** row in `Overlay` (otherwise `TemplateParseError` is raised).
- Works identically for both `Type=FormField` and `Type=File`/`Type=Text` targets.

---

### 4.4 `!<OVERFLOW><TargetName>` Directive (Truncated Box Continuation)

Fixed-box AcroForm fields (like 27-box `Email` or multi-line `FullName` `[22, 31, 31]`) enforce hard `MaxLen` box limits and cannot shrink font size inside the comb boxes. To automatically print any truncated trailing characters in a dedicated continuation area on the PDF (for example, right above the right edge of the `Email` boxes or inside a remarks area):

1. Define the `Type=FormField` row first (`Name = TargetName`).
2. Add a companion row below it with:
   - **`Name`:** `!<OVERFLOW><TargetName>`
   - **`Content`:** `<Type=Overflow>`
   - **`Param`:** Full coordinate text-overlay parameters (`X`, `Y`, `Origin`, `Align`, `Font`, `FontSize`, `LineSpace`, and optional `Function=SrinkToFit(maxWidth, maxLines[, firstLineIndent])` / `ShrinkToFit(...)` — see Section 6.3).
   - **`PreProcess`:** Optional preprocessor applied to the overflow remainder (e.g., `changeTextCase`, `AddSpace`).

**Example (`RR-Form_TEMPLATE.xlsx` — `Email` overflow above the right edge of the `Email` comb box without colliding with `Mobile No.`):**

| Index | Name | Content | Param | PreProcess |
| :---: | :--- | :--- | :--- | :--- |
| 9 | `Email` | `<Type=FormField><File=employees.xlsx><Sheet=Employees><PrimaryKey=A><Value=J>` | `<Field=Email>` | `<Function=changeTextCase(text, lower)>` |
| 10 | `!<OVERFLOW><Email>` | `<Type=Overflow>` | `<X=280><Y=650><Origin=top-left><Align=right><Font=Helvetica><FontSize=13.5><Function=SrinkToFit(279, 1)>` | |

**How it behaves:**
- **When the value fits inside the box:** Nothing is drawn and no warning is emitted.
- **When the value overflows:** The first `MaxLen` characters (or full comb-group capacity, in either `continuous` or `word` mode) fill the AcroForm boxes, and the exact remainder is drawn at the `!<OVERFLOW>` coordinates using all normal text-overlay features (font, alignment, max width, max lines, shrink-to-fit).
- **Strict-mode validation (no `--allow-truncation` needed):** Because zero data is lost when an explicit `!<OVERFLOW>` handler is configured, the record **succeeds in default strict mode** and emits an informational `[WARN]` (`Routed field 'Email' overflow (...) to overflow overlay.`). Any other `FormField` *without* a `!<OVERFLOW>` row still fails fast on overflow unless `--allow-truncation` is passed.
- **Template validation rules (`TemplateParseError`):** `TargetName` must match a previously defined `Type=FormField` row, duplicates for the same target are rejected, `<Type=Overflow>` must pair with `!<OVERFLOW><TargetName>`, and both `X` and `Y` are required in `Param`.
- **Overflow box still too small:** If `!<OVERFLOW>` specifies `SrinkToFit(...)` and the remainder cannot fit even at `6.0pt`, the record fails with `PdfRenderError`.

---

### 4.5 Optional `Settings` Sheet & Precedence Rules

Add an optional sheet named **`Settings`** to `TEMPLATE.xlsx` with **Column A = setting name** (case-insensitive) and **Column B = value**:

| Setting Key (Col A) | Accepted Aliases | Valid Values | Default |
| :--- | :--- | :--- | :--- |
| `Currency` | `DefaultCurrency`, `default_currency` | ISO 4217 code (e.g., `LKR`, `USD`, `EUR`) or unambiguous currency symbol | `None` |
| `InputLocale` | `input_locale`, `Locale` | CLDR/Babel locale (e.g., `en_US`, `en_LK`, `de_DE`, `fr_FR`, `fr_CA`, `en_IN`) | `None` (`.` decimal, `,` grouping) |
| `CombWrap` | `comb_wrap` | `continuous` \| `word` | `continuous` |
| `CombLeadingSpace` | `comb_leading_space`, `LeadingSpaceOnNewLine`, `leading_space_on_newline` | `True`/`False` (also `yes`/`no`, `1`/`0`, `on`/`off`) | `False` |

Invalid `CombWrap` or `CombLeadingSpace` values raise `TemplateParseError` immediately on load. Invalid `Currency` or `InputLocale` values raise `PreprocessError` before any PDF is written.

#### Configuration Precedence Matrices

**1. Currency & Input Locale (highest → lowest):**
1. Positional function argument inside `PreProcess` (e.g., `NumberToCurrency(text, 2, USD, en_US)`)
2. Per-field key in `PreProcess` cell (`<Currency=...>`, `<InputLocale=...>`, or `<Locale=...>`)
3. CLI flag (`--currency`, `--input-locale`)
4. `session.json` (`currency` / `inputLocale`)
5. `TEMPLATE.xlsx` `Settings` sheet (`Currency` / `InputLocale`)
6. Built-in default (`None` currency, `.` decimal / `,` 3-digit grouping)

**2. Comb-Group Wrapping (`CombWrap` & `CombLeadingSpace`, highest → lowest):**
1. Per-field `Overlay` → `Param` (`<CombWrap=...>`, `<CombLeadingSpace=...>`)
2. `TEMPLATE.xlsx` `Settings` sheet (`CombWrap`, `CombLeadingSpace`)
3. Built-in default (`CombWrap=continuous`, `CombLeadingSpace=False`)

---

## 5. Preprocessing Functions Reference (`PreProcess` Column)

Place `<Function=FuncName(text, ...)>` in Column E (`PreProcess`) of the `Overlay` sheet. The first argument (`text`) is a placeholder representing the resolved field value. Optional per-field overrides `<Currency=...>` and `<InputLocale=...>` (or `<Locale=...>`) can be placed alongside `<Function=...>` in the same cell, e.g.:
`<Function=NumberToCurrency(text, 2)><Currency=LKR><InputLocale=en_LK>`

### 5.1 `changeTextCase`
- **Syntax:** `<Function=changeTextCase(text, MODE)>`
- **Parameters:** `MODE` ∈ `UPPER`, `lower`, `Title` (case-sensitive; unknown mode returns text unchanged).
- **Examples:**
  | Input | Spec | Output |
  | :--- | :--- | :--- |
  | `Jane Susan Doe` | `<Function=changeTextCase(text, UPPER)>` | `JANE SUSAN DOE` |
  | `Jane.Doe@Example.COM` | `<Function=changeTextCase(text, lower)>` | `jane.doe@example.com` |
  | `jane susan doe` | `<Function=changeTextCase(text, Title)>` | `Jane Susan Doe` |

### 5.2 `FormatNameWithInitials`
Designed for comb-box forms requiring space-separated initials without periods. Replaces `.` with a space, collapses multiple spaces into a single space, strips outer whitespace, and applies the requested casing.
- **Syntax:** `<Function=FormatNameWithInitials(text[, CASE])>`
- **Parameters:** `CASE` (optional, default `UPPER`) ∈ `UPPER`, `lower`, `Title`, `keep` (alias `preserve`). Any other value raises `PreprocessError`.
- **Examples:**
  | Input | Spec | Output |
  | :--- | :--- | :--- |
  | `J.S.DOE` | `<Function=FormatNameWithInitials(text)>` | `J S DOE` |
  | `A.B.C.D Smith` | `<Function=FormatNameWithInitials(text)>` | `A B C D SMITH` |
  | `E.F.G. Van Berg` | `<Function=FormatNameWithInitials(text, Title)>` | `E F G Van Berg` |
  | `J.S. McDonald` | `<Function=FormatNameWithInitials(text, keep)>` | `J S McDonald` |

### 5.3 `FormatDate`
Formats native Excel `datetime` cells or date strings using Python `strftime` format codes.
- **Syntax:** `<Function=FormatDate(text[, FORMAT])>`
- **Parameters:** `FORMAT` (optional, default `%Y/%m/%d`).
- **Accepted input string formats** (tried in order): `FORMAT`, `%Y-%m-%d %H:%M:%S`, `%Y/%m/%d %H:%M:%S`, `%Y-%m-%d`, `%Y/%m/%d`, `%d/%m/%Y`. Native Excel date cells (`datetime`) are formatted directly. Unrecognized strings are returned unchanged.
- **Examples:**
  | Input | Spec | Output |
  | :--- | :--- | :--- |
  | `2026-04-15 00:00:00` | `<Function=FormatDate(text, %Y/%m/%d)>` | `2026/04/15` |
  | `15/04/2026` | `<Function=FormatDate(text, %d-%b-%Y)>` | `15-Apr-2026` |
  | *(empty cell)* | `<Function=FormatDate(text, %Y/%m/%d)>` | `""` |

### 5.4 `NumberToText`
Converts a validated numeric/currency amount into capitalized English cardinal words (via `num2words`).
- **Syntax:** `<Function=NumberToText(text[, MODE[, LOCALE[, CURRENCY]]])>`
- **Parameters:**
  - `MODE`: `Integer` (rounds with `ROUND_HALF_UP` to nearest integer) or `Floating Point` (default; preserves fractional digits).
  - `LOCALE` (optional): overrides input locale for parsing the source string.
  - `CURRENCY` (optional): expected ISO 4217 currency code for validating currency-tagged inputs.
- **Examples:**
  | Input | Spec | Output |
  | :--- | :--- | :--- |
  | `1250.60` | `<Function=NumberToText(text, Integer)>` | `One thousand, two hundred and fifty-one` |
  | `LKR 1,250.50` | `<Function=NumberToText(text, Floating Point, en_LK, LKR)>` | `One thousand, two hundred and fifty point five` |

### 5.5 `NumberToCurrency`
Validates a numeric or currency-tagged value with **exact `Decimal` precision** using Unicode CLDR/Babel locale rules and formats it with thousands separators.
- **Syntax:** `<Function=NumberToCurrency(text[, DECIMALS[, CURRENCY[, LOCALE]]])>`
- **Parameters:**
  - `DECIMALS` (optional, default `2`): non-negative integer decimal places.
  - `CURRENCY` (optional, default `""` or inherited expected currency): expected ISO 4217 currency code (e.g., `LKR`, `USD`, `EUR`) and output prefix label.
  - `LOCALE` (optional): CLDR/Babel input locale for parsing string inputs (e.g., `en_US`, `en_LK`, `de_DE`, `fr_FR`, `fr_CA`, `en_IN`).
- **Strict Parsing & Validation Rules:**
  - **Native Excel numbers (`int`, `float`, `Decimal`)** preserve their numeric value directly without string re-parsing.
  - **Currency markers** are recognized as **prefix or suffix**, with or without spaces (including NBSP / narrow-NBSP):
    - Any uppercase 3-letter **ISO 4217** code (`LKR`, `USD`, `EUR`, `GBP`, `INR`, `JPY`, ...).
    - **Unambiguous symbols:** `€` (EUR), `£` (GBP), `₹` (INR), `₩` (KRW), `zł` (PLN), `R$` (BRL), `රු.` / `රු` / `SLR` / `SLRs` (LKR), `US$` (USD), `CA$` / `C$` (CAD), `AU$` / `A$` (AUD), `NZ$` (NZD), `S$` (SGD), `HK$` (HKD).
    - **Ambiguous symbols:** `$`, `Rs.` / `Rs` / `RS.` / `RS`, `¥`, `kr` — accepted **only** when disambiguated by an expected `CURRENCY` or a matching `LOCALE` territory (e.g., `en_LK` resolves `Rs.` → `LKR`; `en_US` resolves `$` → `USD`). Otherwise raises `PreprocessError`.
  - **Sri Lankan terminators:** Trailing `/=` and `/-` (e.g., `Rs. 1,250/=`) are accepted cleanly.
  - **Signs:** Leading `-` / `+` before or after the currency symbol (e.g., `-$100`, `USD -100`, Unicode minus `−100`) are supported.
  - **Rejections (`PreprocessError`):** Currency mismatches (e.g., `EUR 50` when `LKR` is expected), unresolved ambiguous symbols, malformed locale grouping (e.g., `1,23.45`), non-finite values (`NaN`/`Inf`), booleans, empty strings, or multiple currency markers (`USD 100 EUR`).
- **Examples:**
  | Input | Spec | Output |
  | :--- | :--- | :--- |
  | `Rs. 125,000/=` | `<Function=NumberToCurrency(text, 2, LKR, en_LK)>` | `LKR 125,000.00` |
  | `1.250,75 €` | `<Function=NumberToCurrency(text, 2, EUR, de_DE)>` | `EUR 1,250.75` |
  | `98765432109876543.21` | `<Function=NumberToCurrency(text, 2, USD)>` | `USD 98,765,432,109,876,543.21` |
  | `EUR 50.00` | `<Function=NumberToCurrency(text, 2, LKR)>` | *Raises `PreprocessError` (currency mismatch)* |

### 5.6 `FormatNumber`
Formats a validated numeric/currency value as exact `Decimal` with thousands separators plus optional custom prefix and suffix.
- **Syntax:** `<Function=FormatNumber(text[, DECIMALS[, PREFIX[, SUFFIX[, LOCALE[, CURRENCY]]]]])>`
- **Parameters:**
  - `DECIMALS` (optional, default `2`)
  - `PREFIX` (optional, default `""`)
  - `SUFFIX` (optional, default `""`)
  - `LOCALE` (optional): overrides input locale
  - `CURRENCY` (optional): expected ISO 4217 currency for validation
- **Examples:**
  | Input | Spec | Output |
  | :--- | :--- | :--- |
  | `12500.5` | `<Function=FormatNumber(text, 2, Rs. , /=)>` | `Rs. 12,500.50/=` |
  | `1 234,50` | `<Function=FormatNumber(text, 1, , %, fr_FR)>` | `1,234.5%` |

### 5.7 `AddSpace`
Appends `COUNT` trailing space characters (useful right before a `!<CONCAT>` row).
- **Syntax:** `<Function=AddSpace(text[, COUNT])>`
- **Parameters:** `COUNT` (optional, default `1`; negative values clamped to `0`).
- **Example:** `Jane` with `<Function=AddSpace(text, 1)>` → `"Jane "`.

---

## 6. Overlay Engines & Critical Defaults

> **CRITICAL COORDINATE GOTCHA:**
> - `Type=Image` defaults to **`<Origin=top-left>`** (`Y` measured downward from the top edge of the page).
> - `Type=File` and `Type=Text` default to **`<Origin=bottom-left>`** (`Y` measured upward from the bottom edge of the page, matching legacy PDF coordinates).
> Always specify `<Origin=top-left>` or `<Origin=bottom-left>` explicitly when mixing overlay types.

### 6.1 AcroForm Comb Fields & Checkboxes (`Type=FormField`)

Populates native PDF widgets on `--page` by exact field name.

#### `Param` Keys for `Type=FormField`
| Key | Required | Default | Description |
| :--- | :---: | :--- | :--- |
| `Field` | No | `Overlay.Name` | Exact AcroForm field name in the PDF, **or** a built-in comb-group name (`FullName`, `NameWithInitials`). |
| `CombWrap` | No | `continuous` (or `Settings`) | `continuous` (fill boxes sequentially in order with 1 empty box between words) or `word` (legacy word-boundary wrap). |
| `CombLeadingSpace` | No | `False` (or `Settings`) | Applies when `CombWrap=continuous`. `False` consumes a space landing at box 1 of a new line (and trims trailing line-end spaces); `True` preserves that space in box 1. |

#### Built-In Multi-Line Comb Groups (`RR-Form.pdf`)
| High-Level `Field` | Target PDF Fields | Box Capacities | Total Max |
| :--- | :--- | :---: | :---: |
| `FullName` | `Name 1`, `Name 2`, `Name 3` | `22`, `31`, `31` | `84` chars |
| `NameWithInitials` | `Name INI1`, `Name INI 2` | `20`, `31` | `51` chars |

- **Comb wrap example (`FullName` = `"ALEXANDRA CHARLOTTE PERERA"`, line 1 = 22 boxes):**
  - `CombWrap=continuous`, `CombLeadingSpace=False`: Line 1 = `ALEXANDRA CHARLOTTE PE` (22), Line 2 = `RERA` (no wasted boxes).
  - `CombWrap=word`: Line 1 = `ALEXANDRA CHARLOTTE` (19, 3 empty trailing boxes), Line 2 = `PERERA`.
- **Uppercasing note:** Multi-line comb groups (`FullName`, `NameWithInitials`) always normalize text to uppercase block letters. Single AcroForm fields (like `Email`) preserve whatever casing `PreProcess` produces (e.g., `<Function=changeTextCase(text, lower)>`).

#### `RR-Form.pdf` Standard AcroForm Fields
| PDF Field Name | Widget Type | `MaxLen` / Boxes | Notes |
| :--- | :--- | :---: | :--- |
| `Serial No` | Text | — | e.g., `0001` |
| `Zone` | Comb Text | `1` | e.g., `B` |
| `Emp No` | Comb Text | `6` | 6-digit zero-padded text |
| `Mem No` | Comb Text | `6` | 6-digit zero-padded text |
| `NIC` | Comb Text | `12` | 10-char old (`...V`) or 12-digit new |
| `Name 1`, `Name 2`, `Name 3` | Comb Text | `22`, `31`, `31` | Filled via `<Field=FullName>` |
| `Name INI1`, `Name INI 2` | Comb Text | `20`, `31` | Filled via `<Field=NameWithInitials>` |
| `Mobile` | Comb Text | `10` | 10-digit leading-zero text (`07XXXXXXXX`) |
| `Email` | Comb Text | `27` | Lowercased via `changeTextCase(text, lower)` |
| `Internet` | Checkbox | — | Checked when truthy |
| `SMS` | Checkbox | — | Checked when truthy |

#### Strict Length, Overflow Routing & Unknown-Field Validation
- **Unknown field names:** Always raise `PdfRenderError` listing available field names in the PDF.
- **Overlength values (`len > MaxLen` or comb-group overflow):**
  - If a matching **`!<OVERFLOW><TargetName>`** row is configured in `TEMPLATE.xlsx`, the truncated remainder is drawn in that continuation overlay and the record **succeeds without `--allow-truncation`** (logging an audit `[WARN]`).
  - Otherwise, the record fails with `PdfRenderError` by default; pass `--allow-truncation` to drop excess characters and emit a `[WARN]`.

#### Checkbox Values (Case-Insensitive)
- **Checked (truthy):** Python `True`, any non-zero number, or string in `1`, `yes`, `y`, `true`, `on`, `x`, `✓`, `√`.
- **Unchecked (falsy):** Python `False`, `None`, `0`, or string in `""`, `0`, `no`, `n`, `false`, `off`.
- **Anything else:** Raises `PdfRenderError`.

---

### 6.2 Image Overlays (`Type=Image`)

Supports two modes evaluated strictly row-by-row from `Overlay`:

#### Mode 1: Data-Driven Images (e.g., Old/New ID Cards)
- **`Overlay` → `Content`:** `<Type=Image><File=employees.xlsx><Sheet=Employees><PrimaryKey=A><Value=N>`
- **`Overlay` → `Param`:** `<X=45><Y=140><Width=245><Height=250><Origin=top-left><DocType=OLD>`
- **Source workbook cell value (e.g., `employees.xlsx` Col `N`):**
  `<DocType=OLD><FileName=EMP001_front.png><Location=ids><Rotation=0><KeepAspect=True>`

#### Mode 2: Constant / Static Images (e.g., Company Logo or Rubber Stamp)
- **`Overlay` → `Content`:** `<Type=Image><FileName=company_stamp.png><Location=assets><Rotation=0><KeepAspect=True>`
- **`Overlay` → `Param`:** `<X=420><Y=720><Width=120><Height=60><Origin=top-left>`

#### Image Asset Properties (Cell or Constant `Content`)
| Key | Required | Default | Description |
| :--- | :---: | :--- | :--- |
| `FileName` | Yes | — | Image filename (must stay within `--image-dir` when `base_dir` is set). If extension is omitted, automatically probes `.jpg`, `.jpeg`, `.png`, `.bmp`, `.webp` in order. |
| `DocType` | No | `None` | Logical image category (e.g., `OLD`, `NEW`). Matched case-insensitively against slot `Param` `<DocType=...>`. |
| `Location` | No | `""` | Subfolder relative to `--image-dir`. If `--image-dir` already ends with `Location`'s folder name, deduplication avoids `ids/ids/...`. Paths, symlinks, or absolute locations escaping `--image-dir` are blocked with `ImageOverlayError`. |
| `Rotation` | No | `0` | Explicit **clockwise** rotation in degrees (applied *after* automatic EXIF orientation normalization). |
| `KeepAspect` | No | `True` | `True` fits and centers the image inside `(Width, Height)` preserving aspect ratio; `False` stretches to fill the target box. |

#### Image Slot `Param` Properties
| Key | Required | Default | Description |
| :--- | :---: | :--- | :--- |
| `X`, `Y`, `Width`, `Height` | Yes | — | Target box geometry. Accepts numbers (PDF points) or unit strings (`pt`, `mm`, `in` — e.g., `25mm`, `1.5in`). `Width` and `Height` must be `> 0`. |
| `Origin` | No | `top-left` | `top-left` (`Y` from top edge downward) or `bottom-left` (`Y` from bottom edge upward to bottom of image box). |
| `DocType` | No | `None` | When set, the image is placed only if `asset.DocType` matches (case-insensitive); mismatches log `[WARN]` and skip that slot cleanly. |

- **Empty metadata cell:** Logs `[WARN]` and skips the slot cleanly.
- **Missing image file on disk:** Fails the record with `ImageOverlayError` by default; pass `--skip-missing-images` to log `[WARN]` and continue.
- **Supported formats:** `.jpg`, `.jpeg`, `.png`, `.bmp`, `.webp` (EXIF orientation auto-normalized via Pillow; RGBA/RGB/grayscale transparency preserved).
- **Migrating from pre-Rev A (`Path` / `Slot`) image templates:** Legacy `<Path=...>` and `<Slot=ID_FRONT|ID_BACK>` keys are not supported in Rev A and raise a migration error. Replace `<Path=...>` with `<DocType=OLD|NEW><FileName=...><Location=ids>` in your source workbook (or constant `Content`), and replace `<Slot=...>` with explicit `<X=...><Y=...><Width=...><Height=...><Origin=top-left><DocType=...>` slot rows as provided in `templates/excel/RR-Form_TEMPLATE.xlsx`.

---

### 6.3 Coordinate-Based Text Overlays (`Type=File` / `Type=Text`)

Draws plain text directly onto the PDF page at explicit coordinates (automatically adapting to the template PDF's actual page dimensions — A4, Letter, Legal, etc.).

#### `Param` Properties
| Key | Required | Default | Description |
| :--- | :---: | :--- | :--- |
| `X`, `Y` | Yes | — | Baseline coordinates in `pt` (default), `mm`, or `in` (e.g., `<X=20mm><Y=1.5in>`). |
| `Origin` | No | `bottom-left` | `bottom-left` (`Y` upward from bottom edge) or `top-left` (`Y` downward from top edge). |
| `Align` | No | `left` | Horizontal alignment: `left`, `center`, or `right` (case-insensitive). Without `SrinkToFit`, `X` is the anchor point (`left` starts at `X`, `center` centers on `X`, `right` ends flush at `X`). With `SrinkToFit(maxWidth, ...)`, aligns each wrapped line inside `[X, X + maxWidth]`. Invalid values raise `TemplateParseError` / `PdfRenderError`. |
| `Font` | No | `Helvetica` | Any Base-14 PDF font name or code (case-insensitive; unknown names fall back to `Helvetica`): `Helvetica` (`helv`), `Helvetica-Bold` (`hebo`), `Helvetica-Oblique` / `Helvetica-Italic` (`heit`), `Helvetica-BoldOblique` (`hebi`), `Times-Roman` / `Times` (`tiro`), `Times-Bold` (`tibo`), `Times-Italic` (`tiit`), `Times-BoldItalic` (`tibi`), `Courier` (`cour`), `Courier-Bold` (`cobo`), `Courier-Oblique` (`coit`), `Courier-BoldOblique` (`cobi`). |
| `FontSize` | No | `12.0` | Font size in points. |
| `LineSpace` | No | `1.2X` | Distance between wrapped baselines: multiplier string (e.g., `1.2X`, `1.5X`) or fixed measure (`14`, `5mm`, `0.2in`). |
| `Function` | No | `None` | Optional wrapping/fitting function: `SrinkToFit(maxWidth, maxLines[, firstLineIndent])` or `ShrinkToFit(maxWidth, maxLines[, firstLineIndent])`. |

#### `SrinkToFit` / `ShrinkToFit` Behavior
- Word-wraps text to fit within `maxWidth` (supports `pt`/`mm`/`in`) and at most `maxLines` lines, with optional `firstLineIndent` on line 1 (`0 <= indent < maxWidth`).
- If the text overflows, decreases font size by `1.0pt` per step down to a minimum of **`6.0pt`**.
- If the text still cannot fit at `6.0pt`, fails the record with `PdfRenderError`.

---

## 7. `session.json` Schema & Replay Rules

Save a run's resolved configuration with `--save-session session.json` and replay it later with `pdf-bulk-fill --session session.json`.

Both **`camelCase`** (legacy-compatible, written by `--save-session`) and **`snake_case`** keys are accepted on load:

```json
{
    "pdfFileName": "/path/to/templates/pdf/RR-Form.pdf",
    "templateFileName": "/path/to/data/MyBatch/TEMPLATE.xlsx",
    "sourceFiles": [
        {
            "name": "employees.xlsx",
            "path": "/path/to/data/MyBatch",
            "filePath": "/path/to/data/MyBatch/employees.xlsx"
        }
    ],
    "outputDir": "/path/to/data/MyBatch/output",
    "sourceDir": "/path/to/data/MyBatch",
    "imageDir": "/path/to/data/MyBatch",
    "pageIndex": 0,
    "flatten": true,
    "skipMissingImages": false,
    "allowTruncation": true,
    "currency": "LKR",
    "inputLocale": "en_LK"
}
```

### Key Reference

| `camelCase` Key | `snake_case` / Alias Key(s) | Required | Type | Default |
| :--- | :--- | :---: | :--- | :--- |
| `pdfFileName` | `pdf_file` | Yes | string | — |
| `templateFileName` | `template_file` | Yes | string | — |
| `sourceFiles` | `source_files` | No | array of `{name, path[, filePath/file_path]}` | `[]` |
| `outputDir` | `output_dir` | No | string | `<template_dir>/output` |
| `sourceDir` | `source_dir` | No | string | `<template_dir>` |
| `imageDir` | `image_dir` | No | string | effective `sourceDir` |
| `pageIndex` | `page_index` | No | int | `0` |
| `flatten` | `flatten` | No | bool | `false` |
| `skipMissingImages` | `skip_missing_images` | No | bool | `false` |
| `allowTruncation` | `allow_truncation` | No | bool | `false` |
| `currency` | `defaultCurrency`, `default_currency` | No | string | `null` |
| `inputLocale` | `input_locale`, `locale` | No | string | `null` |

### CLI Override Behavior
- Any explicitly provided CLI option (including `--no-flatten`, `--no-allow-truncation`, `--no-skip-missing-images`) overrides the corresponding value in `session.json`.
- Passing `--source-dir` explicitly overrides `sourceFiles` entries from `session.json` (looking up each required workbook in the explicit `--source-dir`).

---

## 8. Encrypted Excel Workbooks

- **Both mapping templates (`TEMPLATE.xlsx`) and external `.xlsx` source workbooks** referenced in `Overlay` → `Content` can be password-protected (MS Office encryption via `msoffcrypto`).
- **Headless / Unattended CLI (Recommended for scripts & CI):**
  - **Environment variable:** `HR_XLSX_PASS='...' pdf-bulk-fill --pdf ... --template ... --password-env HR_XLSX_PASS`
  - **Secret file (plain single line or JSON per-file map):** `pdf-bulk-fill --pdf ... --template ... --password-file ~/.secrets/hr_passwords.json` (JSON format: `{"TEMPLATE.xlsx": "pass1", "employees.xlsx": "pass2", "*": "fallback"}`).
  - **Interactive terminal prompt:** When running in an interactive terminal (`stdin.isatty()`) without `--gui`, `--password-env`, or `--password-file`, the CLI securely prompts via `getpass` (input hidden). Non-interactive pipes without `--password-env` or `--password-file` fail fast with `EncryptedFileError`.
- **GUI mode (`--gui`):** Prompts interactively once per encrypted workbook (`TEMPLATE.xlsx` and each encrypted source workbook).
- **Python API:** Pass `password_provider=lambda filename: ...` to `run_batch(...)`, `load_record_list(...)`, `load_overlay_definitions(...)`, `load_template_settings(...)`, or `open_workbook(..., password=...)`.
- **Security guarantees:**
  - Plaintext `--password` CLI arguments are intentionally not supported (to avoid leaking secrets in process lists and shell history), and credentials are never written to `session.json`.
  - Decryption happens strictly in RAM (`io.BytesIO`) — no plaintext decrypted `.xlsx` temporary file is ever written to disk.

---

## 9. Copy-Paste End-to-End Recipes

*(All examples below use synthetic placeholder data.)*

### Recipe 1: Bulk-Fill `RR-Form.pdf` with AcroForm Comb Fields & Old/New ID Images

1. **`data/SampleBatch/employees.xlsx`** (Sheet: `Employees`, formatted as Text `@` for ID/code columns):

   | A (`EmpID`) | B (`SerialNo`) | C (`Zone`) | D (`EmpNo`) | E (`MemNo`) | F (`NIC`) | G (`FullName`) | H (`NameINI`) | I (`Mobile`) | J (`Email`) | K (`Internet`) | L (`SMS`) | M (`CertDate`) | N (`FrontImage`) | O (`BackImage`) |
   | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- |
   | `EMP001` | `0001` | `B` | `012345` | `000001` | `199012304567` | `Jane Susan Doe` | `J.S.Doe` | `0771234567` | `Jane.Doe@example.com` | `Yes` | `Yes` | | `<DocType=NEW><FileName=EMP001_front.png><Location=ids><Rotation=0><KeepAspect=True>` | `<DocType=NEW><FileName=EMP001_back.png><Location=ids><Rotation=0><KeepAspect=True>` |

2. **`data/SampleBatch/TEMPLATE.xlsx`** (copy from `templates/excel/RR-Form_TEMPLATE.xlsx`):
   - `Data` sheet: Row 2 = `1 | EMP001 | NEW NIC | | J.S. Doe`
   - `Overlay` sheet (already configured in `RR-Form_TEMPLATE.xlsx`):
     - `FullName`: `Param` = `<Field=FullName><CombWrap=continuous><CombLeadingSpace=False>`, `PreProcess` = `<Function=changeTextCase(text, UPPER)>`
     - `NameWithInitials`: `Param` = `<Field=NameWithInitials><CombWrap=continuous><CombLeadingSpace=False>`, `PreProcess` = `<Function=FormatNameWithInitials(text)>`
     - `Email`: `Param` = `<Field=Email>`, `PreProcess` = `<Function=changeTextCase(text, lower)>`
     - `!<OVERFLOW><Email>`: `Content` = `<Type=Overflow>`, `Param` = `<X=280><Y=650><Origin=top-left><Align=right><Font=Helvetica><FontSize=13.5><Function=SrinkToFit(279, 1)>` (automatically draws any >27-char email tail cleanly above the right edge of `Email`)
     - `IDFront_old` / `IDBack_old` (`<DocType=OLD>`) and `IDFront_new` / `IDBack_new` (`<DocType=NEW>`)

3. **Run:**
   ```bash
   pdf-bulk-fill \
     --pdf templates/pdf/RR-Form.pdf \
     --template data/SampleBatch/TEMPLATE.xlsx \
     --flatten
   ```
   Output: `data/SampleBatch/output/EMP001-J.S. Doe.pdf` (with `J S DOE` in `Name INI1`, `jane.doe@example.com` in `Email`, and both NEW ID images centered in the landscape slots).

### Recipe 2: Coordinate Text Letter with Currency, Concatenation, `SrinkToFit` & Static Stamp

`TEMPLATE.xlsx` → **`Settings`** sheet:
- Row 1: `Currency` | `LKR`
- Row 2: `InputLocale` | `en_LK`

`TEMPLATE.xlsx` → **`Overlay`** sheet:

| Index | Name | Content | Param | PreProcess |
| :---: | :--- | :--- | :--- | :--- |
| 1 | `LetterDate` | `<Type=File><File=offers.xlsx><Sheet=Offers><PrimaryKey=A><Value=B>` | `<X=25mm><Y=250mm><Origin=bottom-left><Font=Helvetica><FontSize=10>` | `<Function=FormatDate(text, %Y/%m/%d)>` |
| 2 | `SalaryLine` | `<Type=Text><Text=Monthly Salary: >` | `<X=25mm><Y=210mm><Font=Helvetica-Bold><FontSize=11>` | |
| 3 | `!<CONCAT><SalaryLine>` | `<Type=File><File=offers.xlsx><Sheet=Offers><PrimaryKey=A><Value=C>` | | `<Function=NumberToCurrency(text, 2)>` |
| 4 | `SalaryWords` | `<Type=File><File=offers.xlsx><Sheet=Offers><PrimaryKey=A><Value=C>` | `<X=25mm><Y=198mm><Font=Helvetica><FontSize=10><LineSpace=1.3X><Function=SrinkToFit(150mm, 2, 10mm)>` | `<Function=NumberToText(text, Integer)>` |
| 5 | `CompanyStamp` | `<Type=Image><FileName=stamp.png><Location=assets><KeepAspect=True>` | `<X=140mm><Y=220mm><Width=40mm><Height=25mm><Origin=top-left>` | |

### Recipe 3: Save & Replay a Session
```bash
# First run: validate, generate, and persist resolved paths/options
pdf-bulk-fill \
  --pdf templates/pdf/RR-Form.pdf \
  --template data/SampleBatch/TEMPLATE.xlsx \
  --allow-truncation \
  --flatten \
  --save-session sample_session.json

# Subsequent runs: replay identically (or override a single flag like --no-flatten)
pdf-bulk-fill --session sample_session.json
pdf-bulk-fill --session sample_session.json --no-flatten
```

---

## 10. Troubleshooting & Common Errors

| Error / Warning | Cause | Fix |
| :--- | :--- | :--- |
| `Value for field 'Email' (30 chars) exceeds MaxLen of 27.` | Email (or other AcroForm field) is longer than the PDF comb boxes and no `!<OVERFLOW>` handler is configured. | Add a `!<OVERFLOW><Email>` continuation row in `TEMPLATE.xlsx` (included by default in `RR-Form_TEMPLATE.xlsx`), shorten the value in Excel, or pass `--allow-truncation`. |
| `Value for field 'FullName' exceeds comb box capacity [22, 31, 31]` | Total characters exceed all comb boxes in the group. | Check `<CombWrap=continuous>` (packs tighter than `word`), shorten input, or pass `--allow-truncation`. |
| `Unknown PDF form field(s): ... Available fields: ...` | `<Field=...>` or `Overlay.Name` does not match an actual AcroForm widget name on `--page`. | Inspect exact names using `list_form_fields("your.pdf")` and fix `TEMPLATE.xlsx`. |
| `Invalid checkbox value: ...` | Checkbox source cell contains text outside the truthy/falsy sets. | Use `Yes`/`No`, `True`/`False`, `1`/`0`, or empty cell. |
| `Image file not found: ...` | Referenced image is missing under `--image-dir` / `<Location>`. | Check `--image-dir`, `<Location>`, and `<FileName>`, or pass `--skip-missing-images`. |
| `Image location '...' escapes configured image directory` / `Image path '...' escapes configured image directory` | `<Location>` or `<FileName>` uses `..`, a symlink, or an absolute path outside `--image-dir`. | Keep image files inside `--image-dir`, or point `--image-dir` to the directory containing them. |
| `Skipping image overlay '...': image DocType 'OLD' does not match slot DocType 'NEW'.` | Normal expected warning when `TEMPLATE.xlsx` has both `OLD` and `NEW` image slot rows. | Informational only — the matching slot placed the image. |
| `Ambiguous currency marker '$' ...` or `Currency mismatch ...` | Input has `$` / `Rs.` without a configured currency/locale, or has a different currency than expected. | Set `--currency` / `--input-locale`, add `Settings` sheet defaults, or add `<Currency=...><InputLocale=...>` to `PreProcess`. |
| `Ambiguous lookup in workbook '...', sheet '...', column '...': normalized key '...' matches multiple rows (...)` | Two or more rows in the source Excel sheet normalize to the same primary key (e.g., numeric `1` and text `"1"`). | Deduplicate the listed Excel rows in the source workbook so each lookup key matches exactly one row; unique records in the same batch still succeed. |
| `Output filename collision: '...' is targeted by multiple records` | Two rows in `Data` produce the same `<PrimaryKey>-<Identifier>.pdf` (case-insensitively or under Unicode NFD/NFC). | Make `PrimaryKey` or `Identifier` unique in `TEMPLATE.xlsx` → `Data`. |
| `Excel file '...' is encrypted and requires a password.` | `TEMPLATE.xlsx` or a source workbook is password-protected and no credential was provided. | Pass `--password-env VAR` or `--password-file PATH` for unattended CLI, run interactively in a TTY/`--gui`, or pass `password_provider` in the Python API. |
| Numeric codes appear as `12345.0` or lose leading zeros (`771234567`) | Excel stored the column as a numeric float instead of Text. | Format code/ID/phone columns in Excel as Text (`@`) with explicit leading zeros. |
| Only the first N rows were generated | `Data` sheet has a blank cell in Column A (`Index`) or Column B (`PrimaryKey`) mid-table. | Fill continuous integer indexes in Column A with no blank gaps. |

---

## 11. Python Library API Summary

Import directly from `pdf_bulk_fill`:

```python
from pdf_bulk_fill import (
    run_batch,
    render_record_pdf,
    list_form_fields,
    fill_acroform,
    add_image_overlays_to_pdf,
    add_text_overlays_to_pdf,
    load_session,
    save_session,
    WorkbookStore,
)
```

### Key Entry Points
- **`run_batch(pdf_template, template_excel, output_dir, *, session=None, source_dir=None, image_dir=None, page_index=0, flatten=False, skip_missing_images=False, strict_unknown_fields=True, allow_truncation=False, default_currency=None, input_locale=None, record_sheet="Data", overlay_sheet="Overlay", settings_sheet="Settings", password_provider=None, file_locator=None, save_session_path=None) -> BatchSummary`** — Full batch execution returning `BatchSummary(total, succeeded, failed, results: list[RecordResult])`.
- **`list_form_fields(pdf_path, page_index=0) -> dict[str, dict]`** — Inspect all AcroForm widget names, types, `max_len`, `is_comb`, `rect`, and checkbox `on_state` on a PDF page.
- **`render_record_pdf(template_pdf, output_pdf, *, form_fields=None, text_overlays=None, image_overlays=None, ...)`** — Render a single record combining all three overlay engines.
- **`fill_acroform(template_pdf, output_pdf, field_values, ...)`** — Standalone AcroForm & comb-group filler.
- **`add_image_overlays_to_pdf(...)` / `add_text_overlays_to_pdf(...)`** — Standalone single-engine helpers.

### Exception Hierarchy (`pdf_bulk_fill.errors`)
```text
PdfBulkFillError
├── SessionError
├── ExcelLoadError
│   └── EncryptedFileError
├── TemplateParseError
├── PreprocessError
└── PdfRenderError
    └── ImageOverlayError
```
