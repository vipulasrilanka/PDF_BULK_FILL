"""Security hardening regression tests (Issues #36, #35, #33)."""

from __future__ import annotations

from pathlib import Path
from unittest.mock import patch

import openpyxl
import pytest
from PIL import Image

from pdf_bulk_fill import (
    ImageOverlayError,
    PdfRenderError,
    PreprocessError,
    add_image_overlays_to_pdf,
    add_text_overlays_to_pdf,
    apply_preprocess,
    format_number,
    measure_to_points,
    parse_image_asset,
    resolve_line_height,
    run_batch,
    wrap_shrink_to_fit,
)

RR_FORM_PATH = Path(__file__).resolve().parents[1] / "templates" / "pdf" / "RR-Form.pdf"


def test_issue_36_decompression_bomb_fails_single_record_cleanly(tmp_path: Path) -> None:
    """Issue #36: Pillow DecompressionBombError must raise ImageOverlayError and not abort the batch."""
    img_good = tmp_path / "good.png"
    img_bomb = tmp_path / "bomb.png"
    Image.new("RGB", (60, 40), (20, 120, 200)).save(img_good)
    Image.new("RGB", (60, 40), (200, 20, 20)).save(img_bomb)

    # Direct add_image_overlays_to_pdf check
    with patch.object(
        Image,
        "open",
        side_effect=Image.DecompressionBombError("Image size exceeds limit"),
    ):
        with pytest.raises(ImageOverlayError, match="Invalid or corrupt image"):
            add_image_overlays_to_pdf(
                RR_FORM_PATH,
                tmp_path / "out.pdf",
                [
                    {
                        "name": "Bomb",
                        "asset": {"FileName": str(img_bomb)},
                        "param": {"X": 100, "Y": 100, "Width": 100, "Height": 80},
                    }
                ],
            )

    # Batch run: bomb record fails cleanly, healthy record still succeeds!
    wb_src = openpyxl.Workbook()
    ws_s = wb_src.active
    ws_s.title = "Employees"
    ws_s.append(["EmpID", "Img"])
    ws_s.append(["1001", "<DocType=NEW><FileName=bomb.png>"])
    ws_s.append(["1002", "<DocType=NEW><FileName=good.png>"])
    wb_src.save(tmp_path / "employees.xlsx")
    wb_src.close()

    wb_tpl = openpyxl.Workbook()
    ws_d = wb_tpl.active
    ws_d.title = "Data"
    ws_d.append(["Index", "Key", "", "", "ID"])
    ws_d.append([1, "1001", "", "", "BombRec"])
    ws_d.append([2, "1002", "", "", "GoodRec"])
    ws_o = wb_tpl.create_sheet("Overlay")
    ws_o.append(["Index", "Name", "Content", "Param", "PreProcess"])
    ws_o.append([
        1,
        "IDFront",
        "<Type=Image><File=employees.xlsx><Sheet=Employees><PrimaryKey=A><Value=B>",
        "<X=120><Y=95><Width=355><Height=180><DocType=NEW>",
        None,
    ])
    tpl = tmp_path / "TEMPLATE.xlsx"
    wb_tpl.save(tpl)
    wb_tpl.close()

    real_open = Image.open

    def _selective_bomb(path, *args, **kwargs):
        if Path(path).name == "bomb.png":
            raise Image.DecompressionBombError("Decompression bomb detected")
        return real_open(path, *args, **kwargs)

    with patch("pdf_bulk_fill.pdf_image_overlay.Image.open", side_effect=_selective_bomb):
        summary = run_batch(RR_FORM_PATH, tpl, tmp_path / "batch_out")

    assert summary.total == 2
    assert summary.failed == 1
    assert summary.succeeded == 1
    assert summary.results[0].success is False
    assert "Decompression bomb" in (summary.results[0].error or "")
    assert summary.results[1].success is True


def test_issue_36_non_finite_and_unbounded_inputs_rejected(tmp_path: Path) -> None:
    """Issue #36: Reject NaN/Inf across coordinates/rotation/line-space and enforce defensive caps."""
    # Non-finite image rotation
    for bad_rot in ("nan", "inf", "-inf", float("nan"), float("inf")):
        with pytest.raises(ImageOverlayError, match="non-finite Rotation"):
            parse_image_asset({"FileName": "a.png", "Rotation": bad_rot})

    # Non-finite measures & line spaces
    for bad_measure in (float("nan"), float("inf"), float("-inf"), "nan", "inf", "infmm", "nanpt"):
        with pytest.raises(PdfRenderError, match="Non-finite"):
            measure_to_points(bad_measure)

    for bad_ls in (float("nan"), float("inf"), -5.0, "nanX", "infX", "-2X"):
        with pytest.raises(PdfRenderError, match="Invalid LineSpace"):
            resolve_line_height(12.0, bad_ls)

    # FontSize bounds (non-finite, <=0, >1000, bool, non-numeric)
    for bad_fs in (0, -10, 1000.5, float("nan"), float("inf"), True, "big"):
        with pytest.raises(PdfRenderError, match="FontSize"):
            wrap_shrink_to_fit(
                "Hello", font_name="helv", font_size=bad_fs, max_width=100, max_lines=1  # type: ignore[arg-type]
            )
        with pytest.raises(PdfRenderError, match="FontSize"):
            add_text_overlays_to_pdf(
                RR_FORM_PATH,
                tmp_path / "bad_fs.pdf",
                [{"name": "T", "string": "Hi", "param": {"X": 10, "Y": 10, "FontSize": bad_fs}}],
            )

    # AddSpace upper cap (<= 1000 allowed, > 1000 rejected)
    assert apply_preprocess("A", {"Function": {"name": "AddSpace", "param1": "text", "param2": 1000}}) == "A" + " " * 1000
    with pytest.raises(PreprocessError, match="AddSpace count"):
        apply_preprocess("A", {"Function": {"name": "AddSpace", "param1": "text", "param2": 1001}})

    # decimal_points upper cap (<= 20 allowed, > 20 rejected)
    assert format_number("12.34", decimal_points=20).startswith("12.34")
    with pytest.raises(PreprocessError, match="at most 20"):
        format_number("12.34", decimal_points=21)


def test_issue_35_symlink_refusal_permissions_and_windows_filenames(tmp_path: Path) -> None:
    """Issue #35: Refuse symlink targets, set 0o600 on POSIX, guard Windows reserved & long names."""
    import os
    import stat

    from pdf_bulk_fill import (
        SessionConfig,
        SessionError,
        render_record_pdf,
        sanitize_filename_part,
        save_session,
    )

    # 1. Windows reserved device names (with and without dots/mixed case) & length capping
    for reserved in ("CON", "con", "Prn", "AUX", "nul", "COM1", "com9", "LPT1", "lpt9", "CON.txt"):
        sanitized = sanitize_filename_part(reserved)
        assert sanitized.startswith("_"), f"Expected escaped reserved name for {reserved!r}, got {sanitized!r}"

    long_name = "A" * 180
    capped = sanitize_filename_part(long_name)
    assert len(capped) == 100

    # 2. Normal output PDF & session.json get 0o600 permissions on POSIX
    out_pdf = tmp_path / "out" / "1001-Test.pdf"
    render_record_pdf(RR_FORM_PATH, out_pdf, form_fields={"NIC": "199012345678"})
    assert out_pdf.exists()
    if os.name == "posix":
        assert stat.S_IMODE(out_pdf.stat().st_mode) == 0o600

    sess_file = tmp_path / "session.json"
    save_session(sess_file, SessionConfig(pdf_file="a.pdf", template_file="b.xlsx"))
    if os.name == "posix":
        assert stat.S_IMODE(sess_file.stat().st_mode) == 0o600

    # 3. Symlink overwrite refusal for both output PDF and session.json
    outside_target = tmp_path / "outside_secret.txt"
    outside_target.write_text("DO_NOT_OVERWRITE", encoding="utf-8")

    pdf_link = tmp_path / "out" / "evil.pdf"
    pdf_link.symlink_to(outside_target)
    with pytest.raises(PdfRenderError, match="symlink"):
        render_record_pdf(RR_FORM_PATH, pdf_link, form_fields={"NIC": "199012345678"})
    assert outside_target.read_text(encoding="utf-8") == "DO_NOT_OVERWRITE"

    sess_link = tmp_path / "evil_session.json"
    sess_link.symlink_to(outside_target)
    with pytest.raises(SessionError, match="symlink"):
        save_session(sess_link, SessionConfig(pdf_file="a.pdf", template_file="b.xlsx"))
    assert outside_target.read_text(encoding="utf-8") == "DO_NOT_OVERWRITE"


def test_issue_33_directory_confinement_for_excel_sources_and_images(tmp_path: Path) -> None:
    """Issue #33: Reject external/absolute/traversal/symlink image and Excel source paths."""
    from pdf_bulk_fill import (
        ExcelLoadError,
        SessionConfig,
        SourceFileEntry,
        resolve_image_file,
        resolve_source_path,
    )

    dataset_dir = tmp_path / "dataset"
    ids_dir = dataset_dir / "ids"
    outside_dir = tmp_path / "outside"
    ids_dir.mkdir(parents=True)
    outside_dir.mkdir(parents=True)

    # Create legitimate and outside files
    inside_img = ids_dir / "1001_front.png"
    outside_img = outside_dir / "secret.png"
    Image.new("RGB", (30, 30), (10, 200, 10)).save(inside_img)
    Image.new("RGB", (30, 30), (200, 10, 10)).save(outside_img)

    # Symlink inside ids_dir pointing outside dataset_dir
    escape_link = ids_dir / "escape_link.png"
    escape_link.symlink_to(outside_img)

    # 1. Image confinement checks when base_dir is set
    assert resolve_image_file("1001_front.png", location="ids", base_dir=dataset_dir) == inside_img
    assert resolve_image_file(inside_img, base_dir=dataset_dir) == inside_img

    # Absolute FileName outside base_dir -> rejected
    with pytest.raises(ImageOverlayError, match="escapes configured image directory"):
        resolve_image_file(outside_img, base_dir=dataset_dir)

    # Absolute Location outside base_dir -> rejected
    with pytest.raises(ImageOverlayError, match="escapes configured image directory"):
        resolve_image_file("secret.png", location=outside_dir, base_dir=dataset_dir)

    # Symlink inside base_dir resolving outside -> rejected
    with pytest.raises(ImageOverlayError, match="escapes configured image directory"):
        resolve_image_file("escape_link.png", location="ids", base_dir=dataset_dir)

    # Explicit opt-in allow_external_paths=True works when intentionally requested
    assert resolve_image_file(outside_img, base_dir=dataset_dir, allow_external_paths=True) == outside_img

    # 2. Excel <File=...> confinement in resolve_source_path & run_batch
    empty_sess = SessionConfig(pdf_file="form.pdf", template_file="tpl.xlsx")
    with pytest.raises(ExcelLoadError, match="escapes configured source directory"):
        resolve_source_path("../outside/payroll.xlsx", empty_sess, dataset_dir)
    with pytest.raises(ExcelLoadError, match="escapes configured source directory"):
        resolve_source_path(str(outside_dir / "payroll.xlsx"), empty_sess, dataset_dir)

    # Explicit trusted session.json mapping IS allowed
    mapped_sess = SessionConfig(
        pdf_file="form.pdf",
        template_file="tpl.xlsx",
        source_files=[
            SourceFileEntry(
                name="payroll.xlsx",
                path=str(outside_dir),
                file_path=str(outside_dir / "payroll.xlsx"),
            )
        ],
    )
    assert resolve_source_path("payroll.xlsx", mapped_sess, dataset_dir) == outside_dir / "payroll.xlsx"

    # End-to-end run_batch with ../ traversal in TEMPLATE.xlsx <File=...> fails with ExcelLoadError
    wb_out = openpyxl.Workbook()
    ws_out = wb_out.active
    ws_out.title = "Employees"
    ws_out.append(["EmpID", "NIC"])
    ws_out.append(["1001", "199012345678"])
    wb_out.save(outside_dir / "payroll.xlsx")
    wb_out.close()

    wb_tpl = openpyxl.Workbook()
    ws_d = wb_tpl.active
    ws_d.title = "Data"
    ws_d.append(["Index", "Key", "", "", "ID"])
    ws_d.append([1, "1001", "", "", "EscapeTest"])
    ws_o = wb_tpl.create_sheet("Overlay")
    ws_o.append(["Index", "Name", "Content", "Param", "PreProcess"])
    ws_o.append([
        1,
        "NIC",
        "<Type=FormField><File=../outside/payroll.xlsx><Sheet=Employees><PrimaryKey=A><Value=B>",
        "<Field=NIC>",
        None,
    ])
    tpl = dataset_dir / "TEMPLATE.xlsx"
    wb_tpl.save(tpl)
    wb_tpl.close()

    with pytest.raises(ExcelLoadError, match="escapes configured source directory"):
        run_batch(RR_FORM_PATH, tpl, dataset_dir / "out")

    with pytest.raises(ExcelLoadError, match="escapes configured source directory"):
        run_batch(RR_FORM_PATH, tpl, dataset_dir / "out", source_dir=dataset_dir)
