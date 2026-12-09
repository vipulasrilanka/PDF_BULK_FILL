"""Tests for Issue #28: sequential comb-box filling, FormatNameWithInitials, and lowercase Email."""

from __future__ import annotations

from pathlib import Path

import openpyxl
import pymupdf
import pytest

from pdf_bulk_fill.errors import PreprocessError, TemplateParseError
from pdf_bulk_fill.pdf_form import expand_comb_groups
from pdf_bulk_fill.preprocess import (
    apply_preprocess,
    format_name_with_initials,
    split_for_comb,
)
from pdf_bulk_fill.runner import extract_comb_field_options, run_batch
from pdf_bulk_fill.template_parser import (
    TemplateSettings,
    load_overlay_definitions,
    load_template_settings,
    parse_comb_leading_space,
    parse_comb_wrap,
    parse_kv_pairs,
)

REPO_ROOT = Path(__file__).resolve().parents[1]
RR_FORM_PDF = REPO_ROOT / "templates" / "pdf" / "RR-Form.pdf"
RR_FORM_TEMPLATE = REPO_ROOT / "templates" / "excel" / "RR-Form_TEMPLATE.xlsx"


class TestFormatNameWithInitials:
    @pytest.mark.parametrize(
        ("raw", "expected"),
        [
            ("J.S.DOE", "J S DOE"),
            ("J.S. Doe", "J S DOE"),
            ("J. S. Doe", "J S DOE"),
            ("J.S.ANDERSON", "J S ANDERSON"),
            ("A.B.C.D Smith", "A B C D SMITH"),
            ("E.F.G. Van Berg", "E F G VAN BERG"),
            ("H.I.De La Cruz", "H I DE LA CRUZ"),
            ("A.B.C.D.E.Chamberlain", "A B C D E CHAMBERLAIN"),
            ("D. K. B. W. M. Carter", "D K B W M CARTER"),
            ("J..S.   Doe", "J S DOE"),
            ("M.Brooks", "M BROOKS"),
            ("A.B.C.", "A B C"),
            ("", ""),
            ("   ", ""),
            ("...", ""),
            (None, ""),
        ],
    )
    def test_variants_default_uppercase(self, raw: str | None, expected: str) -> None:
        assert format_name_with_initials(raw) == expected

    def test_case_modes_and_invalid_case(self) -> None:
        assert format_name_with_initials("J.S. Doe", case="UPPER") == "J S DOE"
        assert format_name_with_initials("J.S. Doe", case="lower") == "j s doe"
        assert format_name_with_initials("j.s.doe", case="Title") == "J S Doe"
        assert format_name_with_initials("J.S. McAllister", case="keep") == "J S McAllister"
        assert format_name_with_initials("J.S. McAllister", case="preserve") == "J S McAllister"
        assert format_name_with_initials("J.S. Doe", case=None) == "J S DOE"
        assert format_name_with_initials("J.S. Doe", case="") == "J S DOE"

        with pytest.raises(PreprocessError, match="Unsupported case mode"):
            format_name_with_initials("J.S. Doe", case="SCREAMING")

    def test_apply_preprocess_integration(self) -> None:
        spec_default = parse_kv_pairs("<Function=FormatNameWithInitials(text)>")
        assert apply_preprocess("J.S.ANDERSON", spec_default) == "J S ANDERSON"
        assert len(apply_preprocess("J.S.ANDERSON", spec_default)) == 12

        spec_title = parse_kv_pairs("<Function=FormatNameWithInitials(text, Title)>")
        assert apply_preprocess("j.s.doe", spec_title) == "J S Doe"


class TestSequentialCombBoxFilling:
    def test_sequential_filling_no_wasted_trailing_boxes(self) -> None:
        # 24 chars -> fills all 22 boxes on line 1, continues "OE" on line 2
        lines = split_for_comb("JANE SUSAN ELIZABETH DOE", [22, 31, 31])
        assert lines == ["JANE SUSAN ELIZABETH D", "OE", ""]

    def test_exact_22_char_word_boundary_leading_space_toggle(self) -> None:
        # "ALEXANDER JAMES CARTER" is exactly 22 chars; next char is space before "BROOKS"
        name = "ALEXANDER JAMES CARTER BROOKS"
        assert split_for_comb(
            name, [22, 31, 31], wrap_mode="continuous", leading_space_on_newline=False
        ) == ["ALEXANDER JAMES CARTER", "BROOKS", ""]

        assert split_for_comb(
            name, [22, 31, 31], wrap_mode="continuous", leading_space_on_newline=True
        ) == ["ALEXANDER JAMES CARTER", " BROOKS", ""]

    def test_21_char_word_boundary_trims_trailing_space(self) -> None:
        # "CHRISTOPHER PAUL REED" is 21 chars; space lands at box 22
        name = "CHRISTOPHER PAUL REED BENJAMIN CLARK"
        assert split_for_comb(
            name, [22, 31, 31], wrap_mode="continuous", leading_space_on_newline=False
        ) == ["CHRISTOPHER PAUL REED", "BENJAMIN CLARK", ""]

        assert split_for_comb(
            name, [22, 31, 31], wrap_mode="continuous", leading_space_on_newline=True
        ) == ["CHRISTOPHER PAUL REED", "BENJAMIN CLARK", ""]

    def test_boundary_capacity_difference_when_space_consumed(self) -> None:
        # 9 chars ("ABCDE FGH") in [5, 3] = 8 boxes:
        # fits when boundary space is consumed, overflows strictly when kept!
        assert split_for_comb(
            "ABCDE FGH", [5, 3], strict=True, leading_space_on_newline=False
        ) == ["ABCDE", "FGH"]

        with pytest.raises(ValueError, match="exceeds comb capacity"):
            split_for_comb("ABCDE FGH", [5, 3], strict=True, leading_space_on_newline=True)

        assert split_for_comb(
            "ABCDE FGH", [5, 3], strict=False, leading_space_on_newline=True
        ) == ["ABCDE", " FG"]

    def test_long_82_char_name_fits_continuous_but_overflows_word_wrap(self) -> None:
        long_name = (
            "Alexander Benjamin Christopher Maximilian "
            "Montgomery Featherstonehaugh Worthington"
        )
        assert len(long_name) == 82
        lines = split_for_comb(long_name, [22, 31, 31], strict=True, wrap_mode="continuous")
        assert all(len(ln) <= cap for ln, cap in zip(lines, [22, 31, 31]))
        assert "".join(lines).replace(" ", "") == long_name.upper().replace(" ", "")

        with pytest.raises(ValueError, match="exceeds comb capacity"):
            split_for_comb(long_name, [22, 31, 31], strict=True, wrap_mode="word")

    def test_invalid_wrap_mode_raises(self) -> None:
        with pytest.raises(ValueError, match="Unsupported wrap_mode"):
            split_for_comb("ABC", [10], wrap_mode="justified")

    def test_expand_comb_groups_per_field_options(self) -> None:
        expanded = expand_comb_groups(
            {
                "FullName": "ALEXANDER JAMES CARTER BROOKS",
                "NameWithInitials": "A B C D E CHAMBERLAIN",
            },
            field_options={
                "FullName": {"wrap_mode": "continuous", "leading_space_on_newline": True},
                "NameWithInitials": {"wrap_mode": "word", "leading_space_on_newline": False},
            },
        )
        assert expanded["Name 1"] == "ALEXANDER JAMES CARTER"
        assert expanded["Name 2"] == " BROOKS"
        assert expanded["Name INI1"] == "A B C D E"
        assert expanded["Name INI 2"] == "CHAMBERLAIN"


class TestCombParameterParsingAndPrecedence:
    def test_validators_accept_valid_and_reject_invalid(self) -> None:
        assert parse_comb_wrap("Continuous") == "continuous"
        assert parse_comb_wrap("WORD") == "word"
        with pytest.raises(TemplateParseError, match="Invalid CombWrap"):
            parse_comb_wrap("ragged")

        assert parse_comb_leading_space(True) is True
        assert parse_comb_leading_space(False) is False
        assert parse_comb_leading_space(1) is True
        assert parse_comb_leading_space(0) is False
        assert parse_comb_leading_space("yes") is True
        assert parse_comb_leading_space("False") is False
        with pytest.raises(TemplateParseError, match="Invalid CombLeadingSpace"):
            parse_comb_leading_space("maybe")

    def test_settings_sheet_and_overlay_param_validation(self, tmp_path: Path) -> None:
        tpl = tmp_path / "tpl.xlsx"
        wb = openpyxl.Workbook()
        ws_set = wb.active
        ws_set.title = "Settings"
        ws_set.append(["Key", "Value"])
        ws_set.append(["CombWrap", "word"])
        ws_set.append(["CombLeadingSpace", "True"])

        ws_ov = wb.create_sheet("Overlay")
        ws_ov.append(["Index", "Name", "Content", "Param", "PreProcess"])
        ws_ov.append(
            [
                1,
                "FullName",
                "<Type=FormField><File=emp.xlsx><Sheet=Employees><PrimaryKey=A><Value=B>",
                "<Field=FullName><CombWrap=continuous><CombLeadingSpace=False>",
                None,
            ]
        )
        ws_ov.append(
            [
                2,
                "NameWithInitials",
                "<Type=FormField><File=emp.xlsx><Sheet=Employees><PrimaryKey=A><Value=C>",
                "<Field=NameWithInitials>",
                "<Function=FormatNameWithInitials(text)>",
            ]
        )
        wb.save(tpl)

        settings = load_template_settings(tpl)
        assert settings == TemplateSettings(comb_wrap="word", comb_leading_space=True)

        overlays = load_overlay_definitions(tpl)
        opts = extract_comb_field_options(overlays, settings)
        # Per-field Param overrides Settings
        assert opts["FullName"] == {
            "wrap_mode": "continuous",
            "leading_space_on_newline": False,
        }
        # Unspecified field inherits Settings defaults
        assert opts["NameWithInitials"] == {
            "wrap_mode": "word",
            "leading_space_on_newline": True,
        }

    def test_invalid_param_and_settings_fail_fast(self, tmp_path: Path) -> None:
        bad_settings = tmp_path / "bad_settings.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Settings"
        ws.append(["CombWrap", "invalid_mode"])
        wb.save(bad_settings)
        with pytest.raises(TemplateParseError, match="CombWrap"):
            load_template_settings(bad_settings)

        bad_overlay = tmp_path / "bad_overlay.xlsx"
        wb2 = openpyxl.Workbook()
        ws2 = wb2.active
        ws2.title = "Overlay"
        ws2.append(["Index", "Name", "Content", "Param", "PreProcess"])
        ws2.append(
            [
                1,
                "FullName",
                "<Type=FormField><File=emp.xlsx><Sheet=Employees><PrimaryKey=A><Value=B>",
                "<Field=FullName><CombLeadingSpace=notabool>",
                None,
            ]
        )
        wb2.save(bad_overlay)
        with pytest.raises(TemplateParseError, match="CombLeadingSpace"):
            load_overlay_definitions(bad_overlay)


class TestEndToEndRRFormTemplateAndBatch:
    def test_shipped_rr_form_template_overlay_config(self) -> None:
        overlays = {ov.name: ov for ov in load_overlay_definitions(RR_FORM_TEMPLATE)}

        assert overlays["FullName"].params == {
            "Field": "FullName",
            "CombWrap": "continuous",
            "CombLeadingSpace": False,
        }
        assert overlays["NameWithInitials"].params == {
            "Field": "NameWithInitials",
            "CombWrap": "continuous",
            "CombLeadingSpace": False,
        }
        assert overlays["NameWithInitials"].preprocess == {
            "Function": {"name": "FormatNameWithInitials", "param1": "text"}
        }
        assert overlays["Email"].preprocess == {
            "Function": {"name": "changeTextCase", "param1": "text", "param2": "lower"}
        }

    def test_end_to_end_batch_lowercase_email_initials_and_comb_precedence(
        self, tmp_path: Path
    ) -> None:
        # Source data workbook (synthetic placeholder identities)
        emp_xlsx = tmp_path / "employees.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Employees"
        ws.append(["EmpID", "FullName", "NameINI", "Email"])
        ws.append([9001, "Jane Susan Elizabeth Doe", "J.S.ANDERSON", "Jane.Doe@Example.COM"])
        ws.append([9002, "Alexander James Carter Brooks", "A.J.C. Brooks", "Alex.Brooks@Example.com"])
        wb.save(emp_xlsx)

        # Build template testing Settings default (CombLeadingSpace=False) + per-field override
        tpl_xlsx = tmp_path / "tpl.xlsx"
        twb = openpyxl.Workbook()
        dws = twb.active
        dws.title = "Data"
        dws.append(["Index", "PrimaryKey", "Notes", "Reserved", "Identifier"])
        dws.append([1, 9001, "", None, "Jane"])
        dws.append([2, 9002, "", None, "Alex"])

        sws = twb.create_sheet("Settings")
        sws.append(["Key", "Value"])
        sws.append(["CombWrap", "continuous"])
        sws.append(["CombLeadingSpace", "False"])

        ows = twb.create_sheet("Overlay")
        ows.append(["Index", "Name", "Content", "Param", "PreProcess"])
        ows.append(
            [
                1,
                "FullName",
                "<Type=FormField><File=employees.xlsx><Sheet=Employees><PrimaryKey=A><Value=B>",
                "<Field=FullName>",
                "<Function=changeTextCase(text, UPPER)>",
            ]
        )
        ows.append(
            [
                2,
                "NameWithInitials",
                "<Type=FormField><File=employees.xlsx><Sheet=Employees><PrimaryKey=A><Value=C>",
                "<Field=NameWithInitials>",
                "<Function=FormatNameWithInitials(text)>",
            ]
        )
        ows.append(
            [
                3,
                "Email",
                "<Type=FormField><File=employees.xlsx><Sheet=Employees><PrimaryKey=A><Value=D>",
                "<Field=Email>",
                "<Function=changeTextCase(text, lower)>",
            ]
        )
        twb.save(tpl_xlsx)

        out_dir = tmp_path / "out_false"
        summary = run_batch(
            RR_FORM_PDF,
            tpl_xlsx,
            out_dir,
            source_dir=tmp_path,
            flatten=False,
        )
        assert summary.succeeded == 2
        assert summary.failed == 0

        doc1 = pymupdf.open(out_dir / "9001-Jane.pdf")
        try:
            w1 = {w.field_name: w.field_value for w in doc1[0].widgets()}
            assert w1["Name 1"] == "JANE SUSAN ELIZABETH D"
            assert w1["Name 2"] == "OE"
            assert w1["Name 3"] == ""
            assert w1["Name INI1"] == "J S ANDERSON"
            assert w1["Name INI 2"] == ""
            assert w1["Email"] == "jane.doe@example.com"
        finally:
            doc1.close()

        doc2 = pymupdf.open(out_dir / "9002-Alex.pdf")
        try:
            w2 = {w.field_name: w.field_value for w in doc2[0].widgets()}
            assert w2["Name 1"] == "ALEXANDER JAMES CARTER"
            assert w2["Name 2"] == "BROOKS"
            assert w2["Name INI1"] == "A J C BROOKS"
            assert w2["Email"] == "alex.brooks@example.com"
        finally:
            doc2.close()

        # Override FullName with <CombLeadingSpace=True> via Param and verify Line 2 starts with space
        twb2 = openpyxl.load_workbook(tpl_xlsx)
        twb2["Overlay"].cell(2, 4).value = "<Field=FullName><CombLeadingSpace=True>"
        twb2.save(tpl_xlsx)

        out_dir_true = tmp_path / "out_true"
        summary2 = run_batch(
            RR_FORM_PDF,
            tpl_xlsx,
            out_dir_true,
            source_dir=tmp_path,
            flatten=False,
        )
        assert summary2.succeeded == 2
        doc2_true = pymupdf.open(out_dir_true / "9002-Alex.pdf")
        try:
            w2_t = {w.field_name: w.field_value for w in doc2_true[0].widgets()}
            assert w2_t["Name 1"] == "ALEXANDER JAMES CARTER"
            assert w2_t["Name 2"] == " BROOKS"
        finally:
            doc2_true.close()
