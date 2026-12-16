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
