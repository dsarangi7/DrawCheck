"""Unit tests for the parsing and tolerance rules (no drawings needed)."""
import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "tool"))
import pdf_to_mes as core  # noqa: E402
import compare  # noqa: E402


# ---------------------------------------------------------------- names
def test_part_key_handles_special_hyphens():
    assert core.part_key("P1234567‑01 Some_Part") == "P1234567"
    assert core.part_key("W7654321-01 Assembly") == "W7654321"
    assert core.part_key("no number here") is None


def test_drawing_stem_strips_status_and_normalises_dash():
    assert core.drawing_stem("P1234567‑01 Part_A(controlled).pdf") == "P1234567-01 Part_A"


def test_rule_for_prefix_falls_back_to_default():
    assert core.rule_for("H1234567")["select"] == "all"
    assert core.rule_for("P1234567")["select"] == "diamond"
    assert core.rule_for("Z1234567")["family"] == core.RULES["_default"]["family"]


# ---------------------------------------------------------------- dimension tokens
@pytest.mark.parametrize("text,value,explicit,diamond", [
    ("848.0±0.3", 848.0, (0.3, 0.3), False),
    ("·30", 30.0, None, True),
    ("◆133.0", 133.0, None, True),
    ("12.5±0.5-", 12.5, (0.5, 0.5), False),      # trailing junk from a leader line
    ("100", 100.0, None, False),
    ("R4.5±0.2", 4.5, (0.2, 0.2), False),
    ("10+2/-1", 10.0, (2.0, 1.0), False),
])
def test_parse_dim(text, value, explicit, diamond):
    d = core.parse_dim(text, unilateral_plus=False)
    assert d["value"] == value
    assert d["explicit"] == explicit
    assert d["diamond"] == diamond


def test_parse_dim_lookalike_correction_is_flagged():
    d = core.parse_dim("25G", unilateral_plus=True)     # '0' touching a dimension line
    assert d["value"] == 250 and d["corrected"]


def test_plus_tolerance_depends_on_family():
    assert core.parse_dim("100+10", unilateral_plus=True)["explicit"] == (10.0, 0.0)
    part = core.parse_dim("67+2", unilateral_plus=False)  # '±' misread as '+'
    assert part["explicit"] == (2.0, 2.0) and part["corrected"]


@pytest.mark.parametrize("text", ["1.6~3.2", "Molex39012145", "2026/9/30", "6X7.0完全贯穿", ""])
def test_non_dimensions_are_rejected(text):
    assert core.parse_dim(text, unilateral_plus=False) is None


# ---------------------------------------------------------------- tolerance rules
@pytest.mark.parametrize("value,tol", [(2, 0.1), (25, 0.2), (30, 0.2), (68, 0.3), (211, 0.5), (828, 0.8), (1500, 1.2)])
def test_gbt1804_m(value, tol):
    assert core.gbt_tol(value, "m") == tol


def test_read_gbt_class_from_notes():
    assert core.read_gbt_class("5、未注尺寸公差按照GB/T1804-m；") == "m"
    assert core.read_gbt_class("未注尺寸公差按常用公差标准") is None


def test_read_harness_length_note():
    bands = core.read_tolerance_note("6、线束类未注尺寸公差 0<L<100，0~5；100≤L<500，0~10；500≤L，0~20")
    assert [(b["lo"], b["upper"]) for b in bands] == [(0, 5), (100, 10), (500, 20)]


def test_tolerance_priority():
    ctx = {"general": {"0": 0.5, "1": 0.1, "2": 0.05}, "gbt": "m"}
    explicit = {"value": 25.0, "decimals": 1, "explicit": (0.1, 0.1)}
    assert core.tolerance_for(explicit, ctx)[:2] == (0.1, 0.1)
    plain = {"value": 68.0, "decimals": 1, "explicit": None}
    assert core.tolerance_for(plain, ctx) == (0.3, 0.3, "GB/T 1804-m")
    ctx["gbt"] = None
    assert core.tolerance_for(plain, ctx) == (0.1, 0.1, "title block")
    ctx["bands"], ctx["band_source"] = [{"lo": 0, "hi": 100, "upper": 5, "lower": 0}], "drawing note"
    assert core.tolerance_for(plain, ctx) == (5, 0, "drawing note")


@pytest.mark.parametrize("args,expected", [((848, 0.3, 0.3), "848±0.3"), ((100, 10, 0), "100+10"),
                                           ((10, 2, 1), "10+2/-1"), ((4.5, 0.2, 0.2, "R"), "R4.5±0.2")])
def test_spec_text(args, expected):
    assert core.spec_text(*args) == expected


# ---------------------------------------------------------------- excel + comparison
def test_write_excel_only_ticked_rows(tmp_path):
    rows = [
        {"item": "长", "spec": "100+10", "tool": "直尺", "print_status": "2", "max": 110, "min": 100, "include": True},
        {"item": "长", "spec": "80+5", "tool": "直尺", "print_status": "2", "max": 85, "min": 80, "include": False},
        {"item": "导通性", "spec": None, "tool": "万用表", "print_status": "1", "max": None, "min": None},
    ]
    out = tmp_path / "x.xlsx"
    core.write_excel(rows, out, "IPQC_TEST")
    got = compare.read_inspector_excel(out)
    assert [(r["item"], r["spec"], r["max"], r["min"]) for r in got] == [
        ("长", "100+10", 110.0, 100.0), ("导通性", None, None, None)]


def test_compare_statuses():
    tool_rows = [
        {"kind": "dim", "include": True, "nominal": 100, "max": 110, "min": 100, "spec": "100+10"},
        {"kind": "dim", "include": True, "nominal": 3, "max": 3.2, "min": 2.8, "spec": "3±0.2"},
        {"kind": "dim", "include": False, "nominal": 25, "max": 25.5, "min": 24.5, "spec": "25±0.5"},
        {"kind": "dim", "include": True, "nominal": 7, "max": 7.5, "min": 6.5, "spec": "7±0.5"},
    ]
    ref = [{"item": "长", "nominal": 100, "max": 110, "min": 100, "spec": "100+10"},
           {"item": "料厚", "nominal": 3, "max": 3.1, "min": 2.9, "spec": "3.0±0.1"},
           {"item": "孔边距", "nominal": 25, "max": 25.5, "min": 24.5, "spec": "25±0.5"}]
    st = {r["status"] for r in compare.compare(tool_rows, ref)}
    assert st == {"exact", "tol_diff", "missed", "extra"}
