"""Unit tests for TEMPLATE.xlsx parsing (Data & Overlay sheets)."""

from __future__ import annotations

from pathlib import Path

import openpyxl
import pytest

from pdf_bulk_fill import (
    OverlayDefinition,
    RecordEntry,
    TemplateParseError,
    apply_concat,
    get_required_source_files,
    load_overlay_definitions,
    load_record_list,
    parse_kv_pairs,
)


def _create_template_workbook(path: Path) -> Path:
    wb = openpyxl.Workbook()

    data_ws = wb.active
    data_ws.title = "Data"
    data_ws.append(["Index", "PrimaryKey", "ColC", "ColD", "Identifier"])
    data_ws.append([1, 1001, None, None, "Kamal"])
    data_ws.append([2, "EMP-002", None, None, "Nimal"])
    data_ws.append([3, 1003, None, None, None])  # fallback identifier to key
    data_ws.append([None, 1004, None, None, "Stopped"])

    overlay_ws = wb.create_sheet("Overlay")
    overlay_ws.append(["Index", "Name", "Content", "Param", "PreProcess"])
    overlay_ws.append([
        1,
        "EmpName",
        "<Type=File><File=EMP01.xlsx><Sheet=Employees><PrimeryKey=A><Value=C>",
        "<X=10mm><Y=20mm><Font=Helvetica><FontSize=12><Function=SrinkToFit(80mm, 2, 5mm)>",
        "<Function=changeTextCase(text, UPPER)>",
    ])
    overlay_ws.append([
        2,
        "!<CONCAT><EmpName>",
        "<Type=Text><Text= - Verified>",
        None,
        None,
    ])
    overlay_ws.append([
        3,
        "NIC",
        "<Type=FormField><File=EMP01.xlsx><Sheet=Employees><PrimaryKey=A><Value=B>",
        "<Field=NIC>",
        "<Function=changeTextCase(text, UPPER)>",
    ])
    overlay_ws.append([
        4,
        "IDFront",
        "<Type=Image><File=IMAGES.xlsx><Sheet=Photos><PrimaryKey=A><Value=B>",
        "<Slot=ID_FRONT>",
        None,
    ])
    overlay_ws.append([5, "StoppedRow", None, None, None])  # user-terminated

    wb.save(path)
    wb.close()
    return path


def test_parse_kv_pairs_scalars_and_functions() -> None:
    assert parse_kv_pairs(None) is None
    assert parse_kv_pairs("") is None
    assert parse_kv_pairs("None") is None
    assert parse_kv_pairs("no brackets here") is None

    parsed = parse_kv_pairs(
        "<X=100><Y=12.5><Negative=-4><Font=Helvetica><Function=FormatNumber(text, 2, Rs., /=)>"
    )
    assert parsed == {
        "X": 100,
        "Y": 12.5,
        "Negative": -4,
        "Font": "Helvetica",
        "Function": {
            "name": "FormatNumber",
            "param1": "text",
            "param2": 2,
            "param3": "Rs.",
            "param4": "/=",
        },
    }


def test_load_record_list_numeric_and_alphanumeric(tmp_path: Path) -> None:
    tpl = _create_template_workbook(tmp_path / "TEMPLATE.xlsx")
    records = load_record_list(tpl)
    assert records == [
        RecordEntry(key="1001", identifier="Kamal"),
        RecordEntry(key="EMP-002", identifier="Nimal"),
        RecordEntry(key="1003", identifier="1003"),
    ]


def test_load_record_list_stops_on_empty_key(tmp_path: Path) -> None:
    tpl = tmp_path / "stop.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"
    ws.append(["Index", "Key", "", "", "Name"])
    ws.append([1, "A1", "", "", "First"])
    ws.append([2, None, "", "", "Second"])
    ws.append([3, "A3", "", "", "Third"])
    wb.save(tpl)
    wb.close()

    assert load_record_list(tpl) == [RecordEntry(key="A1", identifier="First")]


def test_load_overlay_definitions_and_source_files(tmp_path: Path) -> None:
    tpl = _create_template_workbook(tmp_path / "TEMPLATE.xlsx")
    overlays = load_overlay_definitions(tpl)

    assert len(overlays) == 4
    assert overlays[0].name == "EmpName"
    assert overlays[0].content_type == "File"
    assert overlays[0].content["PrimaryKey"] == "A"
    assert overlays[0].params["Function"] == {
        "name": "SrinkToFit",
        "param1": "80mm",
        "param2": 2,
        "param3": "5mm",
    }
    assert overlays[1].is_concat is True
    assert overlays[2].content_type == "FormField"
    assert overlays[3].content_type == "Image"

    assert get_required_source_files(overlays) == ["EMP01.xlsx", "IMAGES.xlsx"]


def test_load_template_error_cases(tmp_path: Path) -> None:
    with pytest.raises(TemplateParseError, match="not found"):
        load_record_list(tmp_path / "missing.xlsx")

    with pytest.raises(TemplateParseError, match="not found"):
        load_overlay_definitions(tmp_path / "missing.xlsx")

    # Missing sheets
    empty_wb_path = tmp_path / "empty.xlsx"
    wb = openpyxl.Workbook()
    wb.active.title = "Other"
    wb.save(empty_wb_path)
    wb.close()

    with pytest.raises(TemplateParseError, match="Sheet 'Data' not found"):
        load_record_list(empty_wb_path)
    with pytest.raises(TemplateParseError, match="Sheet 'Overlay' not found"):
        load_overlay_definitions(empty_wb_path)


@pytest.mark.parametrize(
    "row_data,match",
    [
        ([1, "BadContent", "not_kv_format", None, None], "Malformed Content"),
        ([1, "BadType", "<Type=Unknown><Text=x>", None, None], "Unsupported overlay Type"),
        ([1, None, "<Type=Text><Text=x>", None, None], "Missing overlay name"),
    ],
)
def test_load_overlay_malformed_rows(tmp_path: Path, row_data: list, match: str) -> None:
    tpl = tmp_path / "bad_overlay.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Overlay"
    ws.append(["Index", "Name", "Content", "Param", "PreProcess"])
    ws.append(row_data)
    wb.save(tpl)
    wb.close()

    with pytest.raises(TemplateParseError, match=match):
        load_overlay_definitions(tpl)


def test_apply_concat() -> None:
    resolved = [{"name": "Address", "string": "123 Main St"}]
    apply_concat(resolved, "!<CONCAT><Address>", ", Colombo")
    assert resolved[0]["string"] == "123 Main St, Colombo"

    with pytest.raises(TemplateParseError, match="Invalid concatenation directive"):
        apply_concat(resolved, "!<CONCAT>BadFormat", "x")

    with pytest.raises(TemplateParseError, match="not found"):
        apply_concat(resolved, "!<CONCAT><MissingField>", "x")


def test_issue_18_literal_text_preserves_leading_zeros_in_parser_and_pdf(tmp_path: Path) -> None:
    """Issue #18: Literal <Text=000123> must retain leading zeros through parsing and PDF rendering."""
    import pymupdf
    from pdf_bulk_fill import run_batch

    # Parser-level checks across numeric-looking literal text values
    assert parse_kv_pairs("<Type=FormField><Text=000123>") == {
        "Type": "FormField",
        "Text": "000123",
    }
    assert parse_kv_pairs("<Type=Text><Text=000123.00>") == {
        "Type": "Text",
        "Text": "000123.00",
    }
    assert parse_kv_pairs("<Type=Text><Text=-0042>") == {
        "Type": "Text",
        "Text": "-0042",
    }

    # End-to-end batch rendering into RR-Form.pdf AcroForm & coordinate text overlays
    rr_form = Path(__file__).resolve().parents[1] / "templates" / "pdf" / "RR-Form.pdf"
    tpl = tmp_path / "TEMPLATE.xlsx"
    out_dir = tmp_path / "output"

    wb = openpyxl.Workbook()
    ws_data = wb.active
    ws_data.title = "Data"
    ws_data.append(["Index", "PrimaryKey", "ColC", "ColD", "Identifier"])
    ws_data.append([1, "1001", "", "", "ZeroPreserved"])

    ws_ov = wb.create_sheet("Overlay")
    ws_ov.append(["Index", "Name", "Content", "Param", "PreProcess"])
    ws_ov.append([1, "SerialNo", "<Type=FormField><Text=000123>", "<Field=Serial No>", None])
    ws_ov.append([2, "EmpNo", "<Type=FormField><Text=0045>", "<Field=Emp No>", None])
    ws_ov.append([3, "!<CONCAT><EmpNo>", "<Type=Text><Text=07>", None, None])
    ws_ov.append([4, "CoordZero", "<Type=Text><Text=000789>", "<X=50><Y=50><Origin=top-left>", None])
    wb.save(tpl)
    wb.close()

    summary = run_batch(rr_form, tpl, out_dir)
    assert summary.succeeded == 1
    assert summary.failed == 0

    output_pdf = summary.results[0].output_path
    assert output_pdf is not None and output_pdf.exists()

    doc = pymupdf.open(output_pdf)
    try:
        page = doc[0]
        widgets = {w.field_name: w.field_value for w in page.widgets()}
        assert widgets["Serial No"] == "000123"
        assert widgets["Emp No"] == "004507"
        assert "000789" in page.get_text()
    finally:
        doc.close()


@pytest.mark.parametrize(
    "row_index,name,content,expected_missing",
    [
        (3, "Salary", "<Type=File><File=employees.xlsx><PrimaryKey=A><Value=D>", "Sheet"),
        (4, "EmpName", "<Type=FormField><File=employees.xlsx><Sheet=><PrimaryKey=A><Value=B>", "Sheet"),
        (5, "IDFront", "<Type=Image><File=employees.xlsx><PrimaryKey=A><Value=N>", "Sheet"),
        (6, "MissingKey", "<Type=File><File=employees.xlsx><Sheet=Employees><Value=C>", "PrimaryKey"),
        (7, "MissingVal", "<Type=File><File=employees.xlsx><Sheet=Employees><PrimaryKey=A>", "Value"),
        (8, "MissingFile", "<Type=File><Sheet=Employees><PrimaryKey=A><Value=C>", "File"),
    ],
)
def test_issue_17_incomplete_file_lookup_raises_template_parse_error_with_row_info(
    tmp_path: Path,
    row_index: int,
    name: str,
    content: str,
    expected_missing: str,
) -> None:
    """Issue #17: Omitting Sheet (or other lookup keys) raises TemplateParseError identifying the row."""
    tpl = tmp_path / "missing_sheet.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Overlay"
    ws.append(["Index", "Name", "Content", "Param", "PreProcess"])
    ws.append([row_index, name, content, "<X=10><Y=10>", None])
    wb.save(tpl)
    wb.close()

    with pytest.raises(TemplateParseError) as exc_info:
        load_overlay_definitions(tpl)

    msg = str(exc_info.value)
    assert f"Overlay index {row_index}" in msg
    assert name in msg
    assert expected_missing in msg


def test_issue_17_resolve_record_payload_direct_and_cli_no_uncaught_keyerror(
    tmp_path: Path, capsys: pytest.CaptureFixture[str]
) -> None:
    """Issue #17: Direct resolve_record_payload() and CLI both report TemplateParseError cleanly."""
    from pdf_bulk_fill import WorkbookStore, resolve_record_payload
    from pdf_bulk_fill.cli import main as cli_main

    bad_overlay = OverlayDefinition(
        index=9,
        name="BrokenLookup",
        content={"Type": "File", "File": "employees.xlsx", "PrimaryKey": "A", "Value": "B"},
        params={"X": 10, "Y": 10},
    )
    with WorkbookStore() as store:
        with pytest.raises(TemplateParseError) as exc_info:
            resolve_record_payload(RecordEntry(key="1001", identifier="Test"), [bad_overlay], store)
        assert "Overlay index 9" in str(exc_info.value)
        assert "BrokenLookup" in str(exc_info.value)
        assert "Sheet" in str(exc_info.value)

    # Also verify CLI catches cleanly and prints row info to stderr (never uncaught KeyError)
    rr_form = Path(__file__).resolve().parents[1] / "templates" / "pdf" / "RR-Form.pdf"
    tpl = tmp_path / "TEMPLATE.xlsx"
    wb = openpyxl.Workbook()
    ws_data = wb.active
    ws_data.title = "Data"
    ws_data.append(["Index", "Key", "", "", "ID"])
    ws_data.append([1, "1001", "", "", "Test"])
    ws_ov = wb.create_sheet("Overlay")
    ws_ov.append(["Index", "Name", "Content", "Param", "PreProcess"])
    ws_ov.append([1, "NoSheetField", "<Type=FormField><File=employees.xlsx><PrimaryKey=A><Value=B>", "<Field=NIC>", None])
    wb.save(tpl)
    wb.close()

    exit_code = cli_main(["--pdf", str(rr_form), "--template", str(tpl), "--output-dir", str(tmp_path / "out")])
    assert exit_code == 1
    err = capsys.readouterr().err
    assert "Overlay index 1" in err
    assert "NoSheetField" in err
    assert "Sheet" in err


def test_issue_21_encrypted_template_workbook_decrypts_cleanly_once_per_run(
    tmp_path: Path,
) -> None:
    """Issue #21: Password-protected TEMPLATE.xlsx must decrypt via password_provider (never BadZipFile)."""
    import msoffcrypto
    import pymupdf
    from pdf_bulk_fill import (
        EncryptedFileError,
        load_template_settings,
        run_batch,
    )

    def _encrypt_file(src: Path, dst: Path, pw: str) -> None:
        with src.open("rb") as sf, dst.open("wb") as df:
            office = msoffcrypto.OfficeFile(sf)
            office.load_key(password=pw)
            office.encrypt(pw, df)

    # Create encrypted source workbook
    plain_src = tmp_path / "plain_employees.xlsx"
    enc_src = tmp_path / "employees.xlsx"
    wb_s = openpyxl.Workbook()
    ws_s = wb_s.active
    ws_s.title = "Employees"
    ws_s.append(["EmpID", "NIC"])
    ws_s.append(["1001", "199012345678"])
    wb_s.save(plain_src)
    wb_s.close()
    _encrypt_file(plain_src, enc_src, "src-pass")
    plain_src.unlink()

    # Create encrypted TEMPLATE.xlsx with Data, Overlay, and Settings sheets
    plain_tpl = tmp_path / "plain_tpl.xlsx"
    enc_tpl = tmp_path / "TEMPLATE.xlsx"
    wb_t = openpyxl.Workbook()
    ws_d = wb_t.active
    ws_d.title = "Data"
    ws_d.append(["Index", "PrimaryKey", "", "", "Identifier"])
    ws_d.append([1, "1001", "", "", "EncryptedTplUser"])
    ws_o = wb_t.create_sheet("Overlay")
    ws_o.append(["Index", "Name", "Content", "Param", "PreProcess"])
    ws_o.append(
        [
            1,
            "NIC",
            "<Type=FormField><File=employees.xlsx><Sheet=Employees><PrimaryKey=A><Value=B>",
            "<Field=NIC>",
            None,
        ]
    )
    ws_set = wb_t.create_sheet("Settings")
    ws_set.append(["Key", "Value"])
    ws_set.append(["Currency", "LKR"])
    wb_t.save(plain_tpl)
    wb_t.close()
    _encrypt_file(plain_tpl, enc_tpl, "tpl-pass")
    plain_tpl.unlink()

    # Without password -> EncryptedFileError (not zipfile.BadZipFile)
    with pytest.raises(EncryptedFileError, match="requires a password"):
        load_record_list(enc_tpl)
    with pytest.raises(EncryptedFileError, match="requires a password"):
        load_overlay_definitions(enc_tpl)
    with pytest.raises(EncryptedFileError, match="requires a password"):
        load_template_settings(enc_tpl)

    # Direct loaders with password succeed
    assert len(load_record_list(enc_tpl, password="tpl-pass")) == 1
    assert len(load_overlay_definitions(enc_tpl, password="tpl-pass")) == 1
    assert load_template_settings(enc_tpl, password="tpl-pass").currency == "LKR"

    # End-to-end run_batch decrypts BOTH TEMPLATE.xlsx and employees.xlsx, prompting ONCE each!
    prompted_files: list[str] = []

    def _provider(fname: str) -> str:
        prompted_files.append(fname)
        return "tpl-pass" if fname == "TEMPLATE.xlsx" else "src-pass"

    rr_form = Path(__file__).resolve().parents[1] / "templates" / "pdf" / "RR-Form.pdf"
    summary = run_batch(
        rr_form,
        enc_tpl,
        tmp_path / "output",
        password_provider=_provider,
    )
    assert summary.succeeded == 1
    assert summary.failed == 0
    assert prompted_files == ["TEMPLATE.xlsx", "employees.xlsx"]

    doc = pymupdf.open(summary.results[0].output_path)
    try:
        widgets = {w.field_name: w.field_value for w in doc[0].widgets()}
        assert widgets["NIC"] == "199012345678"
    finally:
        doc.close()
