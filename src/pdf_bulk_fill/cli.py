"""Command-line interface (with optional Tkinter GUI pickers) for PDF_BULK_FILL."""

from __future__ import annotations

import argparse
import getpass
import json
import os
import sys
from pathlib import Path
from typing import Callable, Sequence

from pdf_bulk_fill.errors import EncryptedFileError, PdfBulkFillError
from pdf_bulk_fill.gui import pick_excel_file, pick_pdf_file, prompt_password
from pdf_bulk_fill.runner import run_batch
from pdf_bulk_fill.session import SessionConfig, load_session


def _build_cli_password_provider(
    *,
    password_env: str | None,
    password_file: str | None,
    use_gui: bool,
) -> Callable[[str], str | None] | None:
    """Resolve the workbook password provider for CLI execution.

    Credentials are never accepted as plaintext CLI arguments or saved to session.json.
    """
    if password_env and password_file:
        raise EncryptedFileError(
            "Cannot specify both --password-env and --password-file; choose one credential source."
        )

    if password_env:
        env_var = password_env.strip()
        if not env_var:
            raise EncryptedFileError("--password-env requires a non-empty environment variable name.")
        value = os.environ.get(env_var)
        if not value:
            raise EncryptedFileError(
                f"Environment variable '{env_var}' specified by --password-env is unset or empty."
            )
        return lambda _fname: value

    if password_file:
        pw_path = Path(password_file)
        if not pw_path.exists() or not pw_path.is_file():
            raise EncryptedFileError(f"Password file not found: {pw_path}")
        try:
            raw = pw_path.read_text(encoding="utf-8")
        except OSError as exc:
            raise EncryptedFileError(f"Could not read password file '{pw_path}': {exc}") from exc
        stripped = raw.rstrip("\r\n")
        if not stripped:
            raise EncryptedFileError(f"Password file '{pw_path}' is empty.")

        # Support either a JSON object mapping workbook filenames -> passwords or a plain password line
        if stripped.lstrip().startswith("{"):
            try:
                mapping = json.loads(stripped)
            except json.JSONDecodeError as exc:
                raise EncryptedFileError(
                    f"Malformed JSON in password file '{pw_path}': {exc}"
                ) from exc
            if not isinstance(mapping, dict) or not all(
                isinstance(k, str) and isinstance(v, str) for k, v in mapping.items()
            ):
                raise EncryptedFileError(
                    f"JSON password file '{pw_path}' must map workbook filenames to string passwords."
                )

            def _lookup_mapping(file_name: str) -> str | None:
                return mapping.get(file_name) or mapping.get("*") or mapping.get("default")

            return _lookup_mapping

        return lambda _fname: stripped

    if use_gui:
        return prompt_password

    if sys.stdin is not None and sys.stdin.isatty():
        return lambda fname: getpass.getpass(f"Enter password for {fname}: ")

    return None


def build_parser() -> argparse.ArgumentParser:
    """Create the CLI argument parser."""
    parser = argparse.ArgumentParser(
        prog="pdf-bulk-fill",
        description=(
            "Bulk-fill PDF forms (AcroForm comb fields, checkboxes, employee ID images, "
            "and coordinate text overlays) from Excel workbooks."
        ),
    )
    parser.add_argument(
        "--session",
        type=str,
        default=None,
        help="Path to a session.json file specifying PDF, template, and source file paths.",
    )
    parser.add_argument("--pdf", type=str, default=None, help="Path to PDF template.")
    parser.add_argument("--template", type=str, default=None, help="Path to TEMPLATE.xlsx.")
    parser.add_argument(
        "--output-dir",
        type=str,
        default=None,
        help="Output directory for generated PDFs (default: <template_dir>/output).",
    )
    parser.add_argument(
        "--source-dir",
        type=str,
        default=None,
        help="Directory containing source Excel workbooks.",
    )
    parser.add_argument(
        "--image-dir",
        type=str,
        default=None,
        help="Base directory for resolving relative employee ID card images.",
    )
    parser.add_argument(
        "--page",
        type=int,
        default=None,
        help="Zero-based page index in the PDF template (default: 0).",
    )
    parser.add_argument(
        "--flatten",
        action=argparse.BooleanOptionalAction,
        default=None,
        help="Flatten AcroForm widgets into static print-ready content.",
    )
    parser.add_argument(
        "--skip-missing-images",
        action=argparse.BooleanOptionalAction,
        default=None,
        help="Skip missing image overlays instead of failing the record.",
    )
    parser.add_argument(
        "--allow-truncation",
        action=argparse.BooleanOptionalAction,
        default=None,
        help="Truncate overlength AcroForm values with warnings instead of failing the record.",
    )
    parser.add_argument(
        "--currency",
        type=str,
        default=None,
        help="Default expected ISO 4217 currency code (e.g., LKR, USD, EUR).",
    )
    parser.add_argument(
        "--input-locale",
        type=str,
        default=None,
        help="Default input number locale (e.g., en_US, en_LK, de_DE, fr_FR, fr_CA).",
    )
    parser.add_argument(
        "--save-session",
        type=str,
        default=None,
        help="Optional path to save resolved session paths and options as JSON.",
    )
    parser.add_argument(
        "--password-env",
        type=str,
        default=None,
        help="Name of an environment variable holding the password for encrypted Excel workbooks.",
    )
    parser.add_argument(
        "--password-file",
        type=str,
        default=None,
        help=(
            "Path to a UTF-8 file containing the workbook password (single line) or a JSON "
            "object mapping workbook filenames to passwords."
        ),
    )
    parser.add_argument(
        "--gui",
        action="store_true",
        help="Use Tkinter file/password dialogs to select missing inputs.",
    )
    return parser


def main(argv: Sequence[str] | None = None) -> int:
    """Run the pdf-bulk-fill CLI and return a process exit code."""
    parser = build_parser()
    args = parser.parse_args(list(argv) if argv is not None else None)

    session: SessionConfig | None = None
    try:
        if args.session:
            session = load_session(args.session)

        pdf_file = args.pdf or (session.pdf_file if session else None)
        template_file = args.template or (session.template_file if session else None)
        # Pass explicit CLI overrides only; run_batch() falls back to session values when None.
        source_dir = args.source_dir
        image_dir = args.image_dir
        page_index = (
            args.page
            if args.page is not None
            else (session.page_index if session else 0)
        )
        flatten = (
            args.flatten
            if args.flatten is not None
            else (session.flatten if session else False)
        )
        skip_missing_images = (
            args.skip_missing_images
            if args.skip_missing_images is not None
            else (session.skip_missing_images if session else False)
        )
        allow_truncation = (
            args.allow_truncation
            if args.allow_truncation is not None
            else (session.allow_truncation if session else False)
        )

        use_gui = args.gui or (not args.session and not pdf_file and not template_file)
        if use_gui:
            if not pdf_file:
                pdf_file = pick_pdf_file("Select PDF Template", Path.cwd())
            if not template_file:
                template_file = pick_excel_file("Select TEMPLATE.xlsx", Path.cwd())

        if not pdf_file or not template_file:
            print(
                "Error: Both --pdf and --template (or --session) are required.",
                file=sys.stderr,
            )
            return 1

        output_dir = (
            args.output_dir
            or (session.output_dir if session and session.output_dir else None)
            or str(Path(template_file).parent / "output")
        )

        password_provider = _build_cli_password_provider(
            password_env=args.password_env,
            password_file=args.password_file,
            use_gui=use_gui,
        )

        summary = run_batch(
            pdf_file,
            template_file,
            output_dir,
            session=session,
            source_dir=source_dir,
            image_dir=image_dir,
            page_index=page_index,
            flatten=flatten,
            skip_missing_images=skip_missing_images,
            allow_truncation=allow_truncation,
            default_currency=args.currency,
            input_locale=args.input_locale,
            password_provider=password_provider,
            file_locator=(
                (lambda fname: pick_excel_file(f"Locate {fname}", Path.cwd()))
                if use_gui
                else None
            ),
            save_session_path=args.save_session,
        )

        print(
            f"Completed: {summary.succeeded}/{summary.total} succeeded, {summary.failed} failed."
        )
        for item in summary.results:
            if item.success:
                print(f"  [OK]   {item.key} -> {item.output_path}")
            else:
                print(f"  [FAIL] {item.key} ({item.identifier}): {item.error}", file=sys.stderr)
            for warning in item.warnings:
                print(f"  [WARN] {item.key}: {warning}", file=sys.stderr)

        return 0 if summary.failed == 0 else 1
    except PdfBulkFillError as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":  # pragma: no cover
    raise SystemExit(main())
