# Project Rules — PDF_BULK_FILL

These rules apply to all contributors and AI agents working on `PDF_BULK_FILL`.

## 1. Repository & Project Board
- **Repository**: `git@github.com:vipulasrilanka/PDF_BULK_FILL.git`
- **Project Board**: `https://github.com/users/vipulasrilanka/projects/2`
- All work must be tracked as GitHub Issues in `vipulasrilanka/PDF_BULK_FILL`.
- Never modify files outside this repository (specifically, keep the legacy reference `../src/` folder untouched).

## 2. Ticket Workflow & Approval Gate
1. **Plan First**: Every feature, bugfix, or chore must have a GitHub Issue describing scope, requirements reference, and acceptance criteria.
2. **Approval Required Before Implementation**: No ticket may be implemented until explicitly approved by the project owner (`vipulasrilanka`).
3. **Update & Close**: Once implementation and tests pass, update the GitHub Issue with a summary of changes, test results, and code coverage percentage, then close the issue.

## 3. Testing, Coverage & Documentation Sync Gate
- Every ticket **must** include corresponding automated test cases (`pytest`) covering happy paths, edge cases, and error handling.
- **Minimum 80% code coverage** (`--cov-fail-under=80`) is strictly required.
- Whenever CLI flags, `TEMPLATE.xlsx` tags/sheets, `Settings` keys, preprocessing functions, overlay options, or `session.json` fields are added or changed, **`docs/USER_GUIDE.md` must be updated in the same commit** (verified automatically by `tests/test_docs_sync.py`).
- All tests must pass **before** any code is committed or pushed to GitHub.

## 4. Folder Organization
```text
PDF_BULK_FILL/
├── rules.md                  # Common project & workflow rules
├── README.md                 # Project overview & quick start
├── docs/
│   ├── USER_GUIDE.md         # Complete end-user & AI-readable reference manual
│   └── REQUIREMENTS.md       # Brief functional & non-functional requirements
├── src/
│   └── pdf_bulk_fill/        # Application source code
├── tests/                    # Automated unit & integration tests
├── templates/
│   ├── pdf/                  # PDF form & letterhead templates (e.g., RR-Form.pdf)
│   └── excel/                # Mapping template workbooks (e.g., TEMPLATE.xlsx)
└── data/                     # Local per-dataset workspaces (gitignored except .gitkeep)
    └── <dataset>/
        ├── TEMPLATE.xlsx     # Dataset-specific Data & Overlay mappings
        ├── employees.xlsx    # Prepared employee data workbook
        ├── ids/              # Extracted employee ID images (<EmpID>_front/back.png)
        ├── output/           # Generated output PDFs
        └── raw/              # Optional untouched HR source files & raw NIC folders
```

## 5. Git & Security Hygiene
- Never commit sensitive employee data, real NIC images, passwords, session files, or generated output PDFs (`data/*` remains gitignored, except `data/.gitkeep`).
- Reference the relevant issue number (e.g., `Refs #1` or `Closes #1`) in commit messages.
- Keep commits focused to a single approved ticket.
