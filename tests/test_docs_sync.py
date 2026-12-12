"""Automated documentation drift checks for docs/USER_GUIDE.md (Issue #30)."""

from __future__ import annotations

import ast
import inspect
from pathlib import Path

from pdf_bulk_fill import errors as errors_module
from pdf_bulk_fill.cli import build_parser
from pdf_bulk_fill.pdf_form import RR_FORM_COMB_GROUPS
from pdf_bulk_fill.pdf_image_overlay import SUPPORTED_IMAGE_EXTENSIONS
from pdf_bulk_fill.preprocess import apply_preprocess
from pdf_bulk_fill.session import SessionConfig
from pdf_bulk_fill.template_parser import (
    DEFAULT_OVERLAY_SHEET,
    DEFAULT_RECORD_SHEET,
    DEFAULT_SETTINGS_SHEET,
    SUPPORTED_CONTENT_TYPES,
    VALID_COMB_WRAP_MODES,
    VALID_TEXT_ALIGNS,
)

REPO_ROOT = Path(__file__).resolve().parent.parent
USER_GUIDE_PATH = REPO_ROOT / "docs" / "USER_GUIDE.md"
README_PATH = REPO_ROOT / "README.md"
RULES_PATH = REPO_ROOT / "rules.md"


def _guide_text() -> str:
    assert USER_GUIDE_PATH.exists(), f"Missing user guide: {USER_GUIDE_PATH}"
    return USER_GUIDE_PATH.read_text(encoding="utf-8")


def _extract_dispatched_preprocessors() -> set[str]:
    """Parse apply_preprocess() AST to discover every handled preprocessor function name."""
    source = inspect.getsource(apply_preprocess)
    tree = ast.parse(source)
    names: set[str] = set()
    for node in ast.walk(tree):
        if isinstance(node, ast.Compare) and isinstance(node.left, ast.Name):
            if node.left.id == "name" and len(node.comparators) == 1:
                comp = node.comparators[0]
                if isinstance(comp, ast.Constant) and isinstance(comp.value, str):
                    names.add(comp.value)
    return names


def test_user_guide_documents_all_cli_options() -> None:
    """Every CLI flag defined in cli.build_parser() must appear in docs/USER_GUIDE.md."""
    guide = _guide_text()
    parser = build_parser()
    missing: list[str] = []
    for action in parser._actions:
        for opt in action.option_strings:
            if opt in ("-h", "--help"):
                continue
            if opt not in guide:
                missing.append(opt)
    assert not missing, f"CLI flags missing from docs/USER_GUIDE.md: {missing}"


def test_user_guide_documents_all_preprocessors() -> None:
    """Every preprocessor dispatched by apply_preprocess() must be documented."""
    guide = _guide_text()
    preprocessors = _extract_dispatched_preprocessors()
    assert preprocessors, "Expected at least one preprocessor in apply_preprocess()"
    missing = sorted(name for name in preprocessors if name not in guide)
    assert not missing, f"Preprocessors missing from docs/USER_GUIDE.md: {missing}"


def test_user_guide_documents_template_sheets_types_and_settings() -> None:
    """All TEMPLATE.xlsx sheets, Overlay Types, Settings keys, and CombWrap modes must be documented."""
    guide = _guide_text()

    for sheet_name in (DEFAULT_RECORD_SHEET, DEFAULT_OVERLAY_SHEET, DEFAULT_SETTINGS_SHEET):
        assert sheet_name in guide, f"Sheet '{sheet_name}' missing from docs/USER_GUIDE.md"

    for content_type in sorted(SUPPORTED_CONTENT_TYPES):
        assert content_type in guide, f"Overlay Type '{content_type}' missing from docs/USER_GUIDE.md"

    for wrap_mode in sorted(VALID_COMB_WRAP_MODES):
        assert wrap_mode in guide, f"CombWrap mode '{wrap_mode}' missing from docs/USER_GUIDE.md"

    for align_mode in sorted(VALID_TEXT_ALIGNS):
        assert align_mode in guide, f"Align mode '{align_mode}' missing from docs/USER_GUIDE.md"

    for settings_key in ("Currency", "InputLocale", "CombWrap", "CombLeadingSpace"):
        assert settings_key in guide, f"Settings key '{settings_key}' missing from docs/USER_GUIDE.md"

    assert "!<CONCAT>" in guide, "!<CONCAT> directive missing from docs/USER_GUIDE.md"
    assert "!<OVERFLOW>" in guide, "!<OVERFLOW> directive missing from docs/USER_GUIDE.md"
    assert "Align" in guide, "Align parameter missing from docs/USER_GUIDE.md"
    assert "SrinkToFit" in guide and "ShrinkToFit" in guide


def test_user_guide_documents_comb_groups_and_image_extensions() -> None:
    """Built-in RR-Form comb groups and supported image extensions must be documented."""
    guide = _guide_text()
    for group_name, (target_fields, _lengths) in RR_FORM_COMB_GROUPS.items():
        assert group_name in guide, f"Comb group '{group_name}' missing from docs/USER_GUIDE.md"
        for field_name in target_fields:
            assert field_name in guide, (
                f"Comb target field '{field_name}' missing from docs/USER_GUIDE.md"
            )

    for ext in SUPPORTED_IMAGE_EXTENSIONS:
        assert ext in guide, f"Image extension '{ext}' missing from docs/USER_GUIDE.md"


def test_user_guide_documents_session_keys_and_exceptions() -> None:
    """All serialized session.json keys and custom exception classes must be documented."""
    guide = _guide_text()
    sample = SessionConfig(
        pdf_file="a.pdf",
        template_file="b.xlsx",
        output_dir="out",
        source_dir="src",
        image_dir="img",
        page_index=1,
        flatten=True,
        skip_missing_images=True,
        allow_truncation=True,
        currency="LKR",
        input_locale="en_LK",
    )
    missing_keys = sorted(k for k in sample.to_dict() if k not in guide)
    assert not missing_keys, f"session.json keys missing from docs/USER_GUIDE.md: {missing_keys}"

    exc_names = [
        name
        for name, obj in inspect.getmembers(errors_module, inspect.isclass)
        if issubclass(obj, Exception) and obj.__module__ == errors_module.__name__
    ]
    assert exc_names
    missing_excs = sorted(name for name in exc_names if name not in guide)
    assert not missing_excs, f"Exception classes missing from docs/USER_GUIDE.md: {missing_excs}"


def test_readme_and_rules_reference_user_guide() -> None:
    """README.md and rules.md must both point to docs/USER_GUIDE.md."""
    readme = README_PATH.read_text(encoding="utf-8")
    rules = RULES_PATH.read_text(encoding="utf-8")
    assert "docs/USER_GUIDE.md" in readme
    assert "USER_GUIDE.md" in rules
