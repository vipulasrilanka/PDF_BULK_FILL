"""Packaging, dependency floor, and CI configuration verification tests."""

from __future__ import annotations

import re
from pathlib import Path

import pymupdf

REPO_ROOT = Path(__file__).resolve().parents[1]


def _parse_version_tuple(version_str: str) -> tuple[int, ...]:
    return tuple(int(part) for part in version_str.split("."))


def _get_pyproject_dependencies() -> list[str]:
    text = (REPO_ROOT / "pyproject.toml").read_text(encoding="utf-8")
    match = re.search(r"dependencies\s*=\s*\[(.*?)\]", text, re.DOTALL)
    assert match is not None, "Could not locate [project].dependencies in pyproject.toml"
    return re.findall(r'"([^"]+)"', match.group(1))


def test_issue_23_pymupdf_minimum_version_and_required_interfaces() -> None:
    """Issue #23: Declared PyMuPDF floor must support `import pymupdf` (1.24.3+) and `Document.bake()` (1.24.2+)."""
    deps = _get_pyproject_dependencies()
    pymupdf_specs = [d for d in deps if d.lower().startswith("pymupdf")]
    assert len(pymupdf_specs) == 1

    match = re.search(r">=\s*(\d+(?:\.\d+)+)", pymupdf_specs[0])
    assert match is not None, f"Expected >= version floor in {pymupdf_specs[0]!r}"
    assert _parse_version_tuple(match.group(1)) >= (1, 24, 3)

    # Verify interfaces used by pdf_bulk_fill exist on the imported pymupdf module
    assert callable(getattr(pymupdf, "open", None))
    assert callable(getattr(pymupdf, "get_text_length", None))
    assert hasattr(pymupdf, "PDF_TX_FIELD_IS_COMB")
    assert hasattr(pymupdf, "PDF_WIDGET_TYPE_CHECKBOX")
    assert callable(getattr(pymupdf.Document, "bake", None))


def test_issue_23_ci_workflow_tests_minimum_pymupdf_release() -> None:
    """Issue #23: CI must test the declared minimum supported PyMuPDF release."""
    ci_path = REPO_ROOT / ".github" / "workflows" / "ci.yml"
    assert ci_path.exists(), "Missing .github/workflows/ci.yml"
    ci_text = ci_path.read_text(encoding="utf-8")
    assert "pymupdf==1.24.3" in ci_text
    assert "pytest" in ci_text
    assert "contents: read" in ci_text
