"""Tests for Issue #31: !<OVERFLOW> continuation overlays and text <Align=left|center|right>."""

from __future__ import annotations

from pathlib import Path
from typing import Any

import openpyxl
import pymupdf
import pytest

from pdf_bulk_fill import (
    PdfRenderError,
    TemplateParseError,
    add_text_overlays_to_pdf,
    load_overlay_definitions,
    parse_overflow_target,
    parse_text_align,
    run_batch,
    split_for_comb_with_overflow,
)
from pdf_bulk_fill.pdf_form import apply_form_fields_to_page, expand_comb_groups

REPO_ROOT = Path(__file__).resolve().parent.parent
RR_FORM_PDF = REPO_ROOT / "templates" / "pdf" / "RR-Form.pdf"
RR_FORM_TEMPLATE = REPO_ROOT / "templates" / "excel" / "RR-Form_TEMPLATE.xlsx"


def _write_workbook(path: Path, sheets: dict[str, list[list[Any]]]) -> Path:
    wb = openpyxl.Workbook()
    first = True
    for name, rows in sheets.items():
        ws = wb.active if first else wb.create_sheet(name)
        ws.title = name
        first = False
        for row in rows:
            ws.append(row)
    wb.save(path)
    return path


def _make_blank_pdf(path: Path, width: float = 595.0, height: float = 842.0) -> Path:
    doc = pymupdf.open()
    doc.new_page(width=width, height=height)
    doc.save(path)
    doc.close()
    return path


# =============================================================================
# 1. Template parser: Align & !<OVERFLOW> validation
# =============================================================================


class TestOverflowAndAlignParsing:
    def test_parse_text_align_valid_and_invalid(self) -> None:
        assert parse_text_align("left") == "left"
        assert parse_text_align("CENTER") == "center"
        assert parse_text_align(" Right ") == "right"
        for bad in ("", None, "justify", "top"):
            with pytest.raises(TemplateParseError, match="Invalid Align"):
                parse_text_align(bad)

    def test_parse_overflow_target_valid_and_invalid(self) -> None:
        assert parse_overflow_target("!<OVERFLOW><Email>") == "Email"
        assert parse_overflow_target("!<OVERFLOW><FullName>") == "FullName"
        for bad in ("!<OVERFLOW>Email", "!<OVERFLOW><>", "!<OVERFLOW><   >", "Email"):
            with pytest.raises(TemplateParseError, match="Invalid overflow directive"):
                parse_overflow_target(bad)

    def test_load_valid_overflow_overlay_and_align(self, tmp_path: Path) -> None:
        tpl = _write_workbook(
            tmp_path / "TEMPLATE.xlsx",
            {
                "Overlay": [
                    ["Index", "Name", "Content", "Param", "PreProcess"],
                    [
                        1,
                        "Email",
                        "<Type=FormField><File=emp.xlsx><Sheet=Employees><PrimaryKey=A><Value=B>",
                        "<Field=Email>",
                        "<Function=changeTextCase(text, lower)>",
                    ],
                    [
                        2,
                        "!<OVERFLOW><Email>",
                        "<Type=Overflow>",
                        "<X=559><Y=650><Origin=top-left><Align=RIGHT><Font=Helvetica><FontSize=13.5>",
                        None,
                    ],
                ]
            },
        )
        overlays = load_overlay_definitions(tpl)
        assert len(overlays) == 2
        assert overlays[0].is_overflow is False
        assert overlays[0].overflow_target is None
        assert overlays[1].is_overflow is True
        assert overlays[1].overflow_target == "Email"
        assert overlays[1].content_type == "Overflow"
        assert overlays[1].params["Align"] == "right"

    @pytest.mark.parametrize(
        "overlay_rows,err_match",
        [
            # Invalid Align on text overlay
            (
                [
                    [1, "Title", "<Type=Text><Text=Hello>", "<X=50><Y=700><Align=justify>", None],
                ],
                "Invalid Overlay index 1",
            ),
            # !<OVERFLOW> with wrong Content Type
            (
                [
                    [1, "Email", "<Type=FormField><Text=a@b.com>", "<Field=Email>", None],
                    [2, "!<OVERFLOW><Email>", "<Type=Text><Text=x>", "<X=50><Y=50>", None],
                ],
                "must use <Type=Overflow>",
            ),
            # <Type=Overflow> without !<OVERFLOW><...> name
            (
                [
                    [1, "Email", "<Type=FormField><Text=a@b.com>", "<Field=Email>", None],
                    [2, "EmailOverflow", "<Type=Overflow>", "<X=50><Y=50>", None],
                ],
                "must use name '!<OVERFLOW><TargetName>'",
            ),
            # Missing target
            (
                [
                    [1, "!<OVERFLOW><Email>", "<Type=Overflow>", "<X=50><Y=50>", None],
                ],
                "not found in previously defined overlays",
            ),
            # Non-FormField target
            (
                [
                    [1, "Body", "<Type=Text><Text=Hello>", "<X=50><Y=700>", None],
                    [2, "!<OVERFLOW><Body>", "<Type=Overflow>", "<X=50><Y=50>", None],
                ],
                "must be a FormField overlay",
            ),
            # Duplicate !<OVERFLOW> for same target
            (
                [
                    [1, "Email", "<Type=FormField><Text=a@b.com>", "<Field=Email>", None],
                    [2, "!<OVERFLOW><Email>", "<Type=Overflow>", "<X=50><Y=50>", None],
                    [3, "!<OVERFLOW><Email>", "<Type=Overflow>", "<X=60><Y=60>", None],
                ],
                "Duplicate !<OVERFLOW> directive",
            ),
            # Missing X or Y in Param
            (
                [
                    [1, "Email", "<Type=FormField><Text=a@b.com>", "<Field=Email>", None],
                    [2, "!<OVERFLOW><Email>", "<Type=Overflow>", "<X=50><Align=right>", None],
                ],
                "must specify both 'X' and 'Y'",
            ),
        ],
    )
    def test_invalid_overflow_and_align_rejected(
        self, tmp_path: Path, overlay_rows: list[list[Any]], err_match: str
    ) -> None:
        tpl = _write_workbook(
            tmp_path / "BAD.xlsx",
            {
                "Overlay": [["Index", "Name", "Content", "Param", "PreProcess"]] + overlay_rows,
            },
        )
        with pytest.raises(TemplateParseError, match=err_match):
            load_overlay_definitions(tpl)


# =============================================================================
# 2. Text overlay horizontal alignment: single-line & SrinkToFit
# =============================================================================


class TestTextOverlayAlignment:
    def test_single_line_left_center_right_alignment(self, tmp_path: Path) -> None:
        src = _make_blank_pdf(tmp_path / "blank.pdf")
        dst = tmp_path / "aligned.pdf"

        overlays = [
            {
                "name": "LeftText",
                "string": "LEFT",
                "param": {"X": 300, "Y": 100, "Origin": "top-left", "Align": "left", "Font": "Helvetica", "FontSize": 12},
            },
            {
                "name": "CenterText",
                "string": "CENTER",
                "param": {"X": 300, "Y": 140, "Origin": "top-left", "Align": "center", "Font": "Helvetica", "FontSize": 12},
            },
            {
                "name": "RightText",
                "string": "RIGHT",
                "param": {"X": 300, "Y": 180, "Origin": "top-left", "Align": "right", "Font": "Helvetica", "FontSize": 12},
            },
        ]
        assert add_text_overlays_to_pdf(src, dst, overlays) == 3

        doc = pymupdf.open(dst)
        words = {w[4]: (w[0], w[2]) for w in doc[0].get_text("words")}
        doc.close()

        assert abs(words["LEFT"][0] - 300.0) < 1.5
        center_mid = (words["CENTER"][0] + words["CENTER"][1]) / 2.0
        assert abs(center_mid - 300.0) < 1.5
        assert abs(words["RIGHT"][1] - 300.0) < 1.5

    def test_shrink_to_fit_left_center_right_alignment(self, tmp_path: Path) -> None:
        src = _make_blank_pdf(tmp_path / "blank.pdf")
        dst = tmp_path / "stf_aligned.pdf"

        # Box [100, 300] (max_width=200), two short words that wrap into 2 lines at smaller box or stay 1 line
        overlays = [
            {
                "name": "BoxCenter",
                "string": "ALPHA",
                "param": {
                    "X": 100,
                    "Y": 120,
                    "Origin": "top-left",
                    "Align": "center",
                    "Font": "Helvetica",
                    "FontSize": 12,
                    "Function": {"name": "SrinkToFit", "param1": 200, "param2": 2},
                },
            },
            {
                "name": "BoxRight",
                "string": "OMEGA",
                "param": {
                    "X": 100,
                    "Y": 160,
                    "Origin": "top-left",
                    "Align": "right",
                    "Font": "Helvetica",
                    "FontSize": 12,
                    "Function": {"name": "SrinkToFit", "param1": 200, "param2": 2},
                },
            },
        ]
        assert add_text_overlays_to_pdf(src, dst, overlays) == 2

        doc = pymupdf.open(dst)
        words = {w[4]: (w[0], w[2]) for w in doc[0].get_text("words")}
        doc.close()

        # Box [100, 300] midpoint is 200; right edge is 300
        alpha_mid = (words["ALPHA"][0] + words["ALPHA"][1]) / 2.0
        assert abs(alpha_mid - 200.0) < 1.5
        assert abs(words["OMEGA"][1] - 300.0) < 1.5

    def test_invalid_align_in_text_overlay_api_raises(self, tmp_path: Path) -> None:
        src = _make_blank_pdf(tmp_path / "blank.pdf")
        with pytest.raises(PdfRenderError, match="Invalid Align"):
            add_text_overlays_to_pdf(
                src,
                tmp_path / "out.pdf",
                [{"name": "Bad", "string": "Hi", "param": {"X": 50, "Y": 50, "Align": "middle"}}],
            )


# =============================================================================
# 3. Comb splitting with overflow & AcroForm overflow capture
# =============================================================================


class TestCombOverflowCapture:
    def test_split_for_comb_with_overflow_continuous_and_word(self) -> None:
        lines, ov = split_for_comb_with_overflow("ABCDEFGH", [3, 3], wrap_mode="continuous")
        assert lines == ["ABC", "DEF"]
        assert ov == "GH"

        # Space at cut boundary is stripped cleanly from overflow
        lines2, ov2 = split_for_comb_with_overflow("ABC DEF GHI", [3, 4], wrap_mode="continuous")
        assert lines2 == ["ABC", "DEF"]
        assert ov2 == "GHI"

        # Word mode returns remaining words space-joined
        lines3, ov3 = split_for_comb_with_overflow("ONE TWO THREE FOUR", [7, 5], wrap_mode="word")
        assert lines3 == ["ONE TWO", "THREE"]
        assert ov3 == "FOUR"

        # Exact fit yields empty overflow
        lines4, ov4 = split_for_comb_with_overflow("ABCDEF", [3, 3], wrap_mode="continuous")
        assert lines4 == ["ABC", "DEF"]
        assert ov4 == ""

    def test_expand_comb_groups_routes_overflow_in_strict_mode_when_configured(self) -> None:
        long_name = "ALEXANDER " * 10  # > 84 chars
        overflows: dict[str, str] = {}
        warnings: list[str] = []
        expanded = expand_comb_groups(
            {"FullName": long_name},
            strict=True,
            overflow_fields={"FullName"},
            overflows_out=overflows,
            warnings_out=warnings,
        )
        assert len(expanded["Name 1"]) == 22
        assert len(expanded["Name 2"]) == 31
        assert len(expanded["Name 3"]) == 31
        assert overflows["FullName"]
        assert any("Routed comb group 'FullName' overflow" in w for w in warnings)

        # Without overflow_fields, strict=True still fails
        with pytest.raises(PdfRenderError, match="exceeds comb box capacity"):
            expand_comb_groups({"FullName": long_name}, strict=True)

    def test_apply_form_fields_routes_email_overflow_while_failing_unhandled_field(self) -> None:
        doc = pymupdf.open(RR_FORM_PDF)
        try:
            overflows: dict[str, str] = {}
            warnings: list[str] = []
            applied = apply_form_fields_to_page(
                doc[0],
                {"Email": "alexander.benjamin.doe@example.com"},
                strict_maxlen=True,
                strict_unknown_fields=True,
                overflow_fields={"Email"},
                overflows_out=overflows,
                warnings_out=warnings,
            )
            assert applied["Email"] == "alexander.benjamin.doe@exam"
            assert overflows == {"Email": "ple.com"}
            assert any("Routed field 'Email' overflow" in w for w in warnings)

            # Unhandled field 'Mobile' (MaxLen=10) still fails in strict mode!
            with pytest.raises(PdfRenderError, match="Value for field 'Mobile'"):
                apply_form_fields_to_page(
                    doc[0],
                    {"Mobile": "07712345678"},
                    strict_maxlen=True,
                    overflow_fields={"Email"},
                )
        finally:
            doc.close()


# =============================================================================
# 4. End-to-end integration on RR-Form.pdf & RR-Form_TEMPLATE.xlsx
# =============================================================================


class TestOverflowEndToEnd:
    def test_rr_form_template_includes_email_overflow_and_handles_strict_run(
        self, tmp_path: Path
    ) -> None:
        # Verify shipped RR-Form_TEMPLATE.xlsx includes !<OVERFLOW><Email>
        shipped_overlays = load_overlay_definitions(RR_FORM_TEMPLATE)
        assert any(ov.name == "!<OVERFLOW><Email>" for ov in shipped_overlays)

        # Copy shipped RR-Form_TEMPLATE.xlsx into tmp_path and replace Data with 3 synthetic records:
        # 1) Short email (no overflow), 2) 34-char email (normal overflow), 3) 68-char email (shrinks to stay >= x=280)
        tpl_copy = tmp_path / "TEMPLATE.xlsx"
        wb = openpyxl.load_workbook(RR_FORM_TEMPLATE)
        dws = wb["Data"]
        if dws.max_row > 1:
            dws.delete_rows(2, dws.max_row - 1)
        dws.append([1, "EMP001", "Short email", None, "J.S. Doe"])
        dws.append([2, "EMP002", "Long email", None, "A.B. Doe"])
        dws.append([3, "EMP003", "Extreme email", None, "C.D. Doe"])
        wb.save(tpl_copy)

        extreme_email = "christopher.alexander.maximilian.montgomery.smith.junior@example.com"
        _write_workbook(
            tmp_path / "employees.xlsx",
            {
                "Employees": [
                    ["EmpID", "SerialNo", "Zone", "EmpNo", "MemNo", "NIC", "FullName", "NameINI", "Mobile", "Email", "Internet", "SMS", "CertDate", "FrontImage", "BackImage"],
                    ["EMP001", "0001", "B", "012345", "000001", "199012304567", "Jane Susan Doe", "J.S. Doe", "0771234567", "jane.doe@example.com", "Yes", "Yes", "", "", ""],
                    ["EMP002", "0002", "B", "012345", "000002", "199112304568", "Alexander Benjamin Doe", "A.B. Doe", "0771234568", "alexander.benjamin.doe@example.com", "Yes", "Yes", "", "", ""],
                    ["EMP003", "0003", "B", "012345", "000003", "199212304569", "Christopher Daniel Doe", "C.D. Doe", "0771234569", extreme_email, "Yes", "Yes", "", "", ""],
                ]
            },
        )

        # Strict mode (allow_truncation=False) succeeds for all 3 because !<OVERFLOW><Email> is configured!
        out_dir = tmp_path / "out"
        summary = run_batch(
            RR_FORM_PDF,
            tpl_copy,
            out_dir,
            source_dir=tmp_path,
            allow_truncation=False,
            flatten=False,
        )
        assert summary.total == 3
        assert summary.succeeded == 3
        assert summary.failed == 0

        # EMP001: short email -> no overflow warning
        assert not any("Routed field 'Email'" in w for w in summary.results[0].warnings)

        # EMP002: 34-char email -> 27 chars in widget, 'ple.com' drawn right-aligned flush at x≈559
        assert any("Routed field 'Email' overflow" in w for w in summary.results[1].warnings)
        doc2 = pymupdf.open(summary.results[1].output_path)
        email_val = next(w.field_value for w in doc2[0].widgets() if w.field_name == "Email")
        assert email_val == "alexander.benjamin.doe@exam"
        words2 = [w for w in doc2[0].get_text("words") if w[4] == "ple.com"]
        assert len(words2) == 1
        x0, y0, x1, y1 = words2[0][:4]
        assert abs(x1 - 559.0) < 2.0
        assert 635.0 <= y0 <= 654.0
        doc2.close()

        # EMP003: extreme 68-char email -> SrinkToFit(279, 1) keeps overflow strictly inside [280, 559] (no Mobile overlap!)
        doc3 = pymupdf.open(summary.results[2].output_path)
        expected_tail = extreme_email[27:]
        words3 = [w for w in doc3[0].get_text("words") if w[4] == expected_tail]
        assert len(words3) == 1
        assert words3[0][0] >= 279.0
        assert abs(words3[0][2] - 559.0) < 2.5
        doc3.close()

    def test_comb_group_overflow_with_preprocess_concat_and_flatten(self, tmp_path: Path) -> None:
        long_part_1 = "ALEXANDER BENJAMIN CHRISTOPHER DOMINIC EMMANUEL FREDERICK GREGORY HENRY "
        long_part_2 = "IGNATIUS JULIAN KENNETH"  # total > 84 chars

        _write_workbook(
            tmp_path / "employees.xlsx",
            {
                "Employees": [
                    ["EmpID", "NamePart1", "NamePart2"],
                    ["EMP010", long_part_1, long_part_2],
                ]
            },
        )
        tpl = _write_workbook(
            tmp_path / "TEMPLATE.xlsx",
            {
                "Data": [
                    ["Index", "Key", "Notes", "Res", "Identifier"],
                    [1, "EMP010", "Long Name", None, "A.B.C. Kenneth"],
                ],
                "Overlay": [
                    ["Index", "Name", "Content", "Param", "PreProcess"],
                    [
                        1,
                        "FullName",
                        "<Type=FormField><File=employees.xlsx><Sheet=Employees><PrimaryKey=A><Value=B>",
                        "<Field=FullName><CombWrap=continuous><CombLeadingSpace=False>",
                        "<Function=changeTextCase(text, UPPER)>",
                    ],
                    [
                        2,
                        "!<CONCAT><FullName>",
                        "<Type=FormField><File=employees.xlsx><Sheet=Employees><PrimaryKey=A><Value=C>",
                        None,
                        "<Function=changeTextCase(text, UPPER)>",
                    ],
                    [
                        3,
                        "!<OVERFLOW><FullName>",
                        "<Type=Overflow>",
                        "<X=280><Y=650><Origin=top-left><Align=right><Font=Helvetica><FontSize=10><Function=SrinkToFit(279, 1)>",
                        "<Function=changeTextCase(text, Title)>",
                    ],
                ],
            },
        )

        out_dir = tmp_path / "out_flat"
        summary = run_batch(
            RR_FORM_PDF,
            tpl,
            out_dir,
            source_dir=tmp_path,
            allow_truncation=False,
            flatten=True,
        )
        assert summary.succeeded == 1
        assert any("Routed comb group 'FullName' overflow" in w for w in summary.results[0].warnings)

        doc = pymupdf.open(summary.results[0].output_path)
        full_text = doc[0].get_text()
        doc.close()
        # Overflow tail was title-cased by PreProcess and baked into the flattened page
        assert "Kenneth" in full_text

    def test_overflow_slot_shrink_to_fit_failure_and_preprocess_error(self, tmp_path: Path) -> None:
        _write_workbook(
            tmp_path / "employees.xlsx",
            {
                "Employees": [
                    ["EmpID", "Email"],
                    ["EMP020", "alexander.benjamin.doe.very.long.email@example.com"],
                ]
            },
        )
        # Case A: Overflow SrinkToFit box impossibly narrow (10pt) -> fails cleanly
        tpl_tiny = _write_workbook(
            tmp_path / "TPL_TINY.xlsx",
            {
                "Data": [["Index", "Key", "N", "R", "ID"], [1, "EMP020", "", None, "Tiny"]],
                "Overlay": [
                    ["Index", "Name", "Content", "Param", "PreProcess"],
                    [
                        1,
                        "Email",
                        "<Type=FormField><File=employees.xlsx><Sheet=Employees><PrimaryKey=A><Value=B>",
                        "<Field=Email>",
                        None,
                    ],
                    [
                        2,
                        "!<OVERFLOW><Email>",
                        "<Type=Overflow>",
                        "<X=280><Y=650><Origin=top-left><Function=SrinkToFit(10, 1)>",
                        None,
                    ],
                ],
            },
        )
        summary_tiny = run_batch(RR_FORM_PDF, tpl_tiny, tmp_path / "out_tiny", source_dir=tmp_path)
        assert summary_tiny.failed == 1
        assert "too long to fit" in (summary_tiny.results[0].error or "")

        # Case B: Overflow PreProcess fails (e.g. invalid case mode in FormatNameWithInitials)
        tpl_bad_pp = _write_workbook(
            tmp_path / "TPL_BAD_PP.xlsx",
            {
                "Data": [["Index", "Key", "N", "R", "ID"], [1, "EMP020", "", None, "BadPP"]],
                "Overlay": [
                    ["Index", "Name", "Content", "Param", "PreProcess"],
                    [
                        1,
                        "Email",
                        "<Type=FormField><File=employees.xlsx><Sheet=Employees><PrimaryKey=A><Value=B>",
                        "<Field=Email>",
                        None,
                    ],
                    [
                        2,
                        "!<OVERFLOW><Email>",
                        "<Type=Overflow>",
                        "<X=559><Y=650><Origin=top-left><Align=right>",
                        "<Function=FormatNameWithInitials(text, invalid_mode)>",
                    ],
                ],
            },
        )
        summary_pp = run_batch(RR_FORM_PDF, tpl_bad_pp, tmp_path / "out_pp", source_dir=tmp_path)
        assert summary_pp.failed == 1
        assert "Overflow mapping '!<OVERFLOW><Email>'" in (summary_pp.results[0].error or "")
