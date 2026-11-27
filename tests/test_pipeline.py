"""End-to-end: build a small synthetic drawing PDF, read it, export the MES Excel."""
import sys
from pathlib import Path

import fitz

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "tool"))
import pdf_to_mes as core  # noqa: E402
import compare  # noqa: E402


def make_drawing(path):
    doc = fitz.open()
    page = doc.new_page(width=842, height=595)           # A4 landscape
    page.draw_rect(fitz.Rect(20, 20, 822, 575), width=1.5)
    # a part outline with two dimensions
    page.draw_rect(fitz.Rect(150, 150, 550, 300), width=1.2)
    page.draw_line((150, 120), (550, 120), width=0.8)
    page.insert_text((320, 112), "400.0±0.5", fontsize=16)
    page.draw_line((600, 150), (600, 300), width=0.8)
    page.insert_text((612, 232), "150", fontsize=16)
    # notes: general tolerance standard
    page.insert_text((60, 480), "5. GB/T1804-m", fontsize=12)
    doc.save(path)


def test_pipeline_reads_dimensions_and_exports(tmp_path):
    pdf = tmp_path / "P1234567-01 Test_Plate.pdf"
    make_drawing(pdf)
    img, res, area, rows = core.analyze(pdf, log=lambda *a: None)

    assert res["part_no"] == "P1234567"
    assert res["gbt"] == "m"
    dims = {r["nominal"]: r for r in rows if r["kind"] == "dim"}
    assert 400.0 in dims and 150.0 in dims
    assert dims[400.0]["spec"] == "400±0.5" and dims[400.0]["tol_source"] == "on drawing"
    assert dims[150.0]["spec"] == "150±0.5" and dims[150.0]["tol_source"] == "GB/T 1804-m"
    # no ◆ on this drawing -> dimensions with their own tolerance are pre-selected
    assert dims[400.0]["include"] and not dims[150.0]["include"]

    out = tmp_path / "out.xlsx"
    core.write_excel(rows, out, "")
    exported = compare.read_inspector_excel(out)
    assert [r["spec"] for r in exported] == ["400±0.5"]
