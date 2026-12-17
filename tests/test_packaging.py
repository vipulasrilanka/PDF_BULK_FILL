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
    assert "--no-upgrade" not in ci_text
    assert "pytest" in ci_text
    assert "contents: read" in ci_text


def test_issue_34_defusedxml_pillow_floor_and_security_md() -> None:
    """Issue #34: Require defusedxml>=0.7.1 (active in openpyxl), Pillow>=10.3.0, and SECURITY.md."""
    import openpyxl.xml

    deps = _get_pyproject_dependencies()

    defused_specs = [d for d in deps if d.lower().startswith("defusedxml")]
    assert len(defused_specs) == 1, "defusedxml must be declared in pyproject.toml dependencies"
    defused_match = re.search(r">=\s*(\d+(?:\.\d+)+)", defused_specs[0])
    assert defused_match is not None
    assert _parse_version_tuple(defused_match.group(1)) >= (0, 7, 1)
    assert openpyxl.xml.DEFUSEDXML is True, "openpyxl must detect installed defusedxml"

    pillow_specs = [d for d in deps if d.lower().startswith("pillow")]
    assert len(pillow_specs) == 1
    pillow_match = re.search(r">=\s*(\d+(?:\.\d+)+)", pillow_specs[0])
    assert pillow_match is not None
    assert _parse_version_tuple(pillow_match.group(1)) >= (10, 3, 0)

    security_md = REPO_ROOT / "SECURITY.md"
    assert security_md.exists(), "Missing root SECURITY.md"
    sec_text = security_md.read_text(encoding="utf-8")
    assert "Reporting a Vulnerability" in sec_text
    assert "defusedxml" in sec_text
    assert "--flatten" in sec_text


def test_package_version_matches_pyproject() -> None:
    """Verify pdf_bulk_fill.__version__ matches [project].version in pyproject.toml."""
    import pdf_bulk_fill

    text = (REPO_ROOT / "pyproject.toml").read_text(encoding="utf-8")
    match = re.search(r'^version\s*=\s*"([^"]+)"', text, re.MULTILINE)
    assert match is not None
    assert pdf_bulk_fill.__version__ == match.group(1)
