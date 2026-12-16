# Security Policy

## Reporting a Vulnerability

If you discover a security vulnerability in `PDF_BULK_FILL`, **please do not open a public GitHub issue** with exploit details or sensitive data.

Instead, report it privately using **GitHub Security Advisories**:
- Go to **Security → Advisories → Report a vulnerability** on `https://github.com/vipulasrilanka/PDF_BULK_FILL`, or contact the repository owner directly.

Please include:
1. A clear description of the issue and affected module(s).
2. Minimal reproduction steps using **synthetic (non-PII) sample data only**.
3. Potential impact (e.g., data exposure, file handling, dependency CVE).

We aim to acknowledge reports within 72 hours and release a fix promptly.

---

## Security Architecture & Local-Only Guarantee

`PDF_BULK_FILL` is designed for processing sensitive HR, payroll, and employee identity records (such as Sri Lanka EPF RR-Forms and NIC copies):

- **100% Local Execution**: The tool performs **zero network requests** and transmits no employee data, Excel sheets, images, or generated PDFs to external servers.
- **XML Hardening**: `defusedxml` is required as a core dependency so `openpyxl` automatically protects against XML entity expansion / quadratic blowup attacks in `.xlsx` files.
- **EXIF Metadata Stripping**: Embedded employee ID images are normalized and re-encoded via Pillow, stripping phone camera EXIF and GPS metadata before insertion into PDFs.
- **No Plaintext CLI Passwords**: Workbook passwords are never accepted via command-line arguments and are never persisted in `session.json`.

---

## HR Data Hygiene Best Practices

When running `PDF_BULK_FILL` on real employee datasets:

1. **Keep datasets private**: Store working HR spreadsheets, NIC images, `session.json`, and generated PDFs under `data/<dataset>/` (which is gitignored) and never commit real employee PII to version control.
2. **Use password-protected Excel workbooks** when storing HR spreadsheets on shared drives or laptops.
3. **Use `--flatten`** when generating final forms for signing, stamping, and external submission so embedded form widgets are baked into static print-ready content.
4. **Restrict access to output folders**: Store generated PDFs on encrypted drives (FileVault / BitLocker) with owner-only folder permissions and delete temporary copies after submission.
5. **Keep dependencies current**: Periodically run `pip install --upgrade -e .` to pick up security patches in `pymupdf`, `Pillow`, `openpyxl`, `defusedxml`, and `cryptography`.
