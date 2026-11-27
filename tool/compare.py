"""
Compare the tool's output with the inspector's Excel files.

    python tool/compare.py            (all PDFs in 'Input pdf' vs all Excel files in 'Excel Data')

Matching is by part number (e.g. P1234567). For each drawing:
  exact      - same value and same max/min
  tol_diff   - same value, different tolerance
  missed     - in the inspector's Excel, not pre-selected by the tool
               (found_unticked = the tool listed it but did not pre-select it)
  extra      - pre-selected by the tool, not in the inspector's Excel
Writes Output/comparison.xlsx.
"""
import re
import sys
from pathlib import Path

import openpyxl
from openpyxl.styles import Font, PatternFill

sys.path.insert(0, str(Path(__file__).resolve().parent))
import pdf_to_mes as core  # noqa: E402

ROOT = core.ROOT
NUM = re.compile(r"\d+(?:\.\d+)?")


def to_f(v):
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


def read_inspector_excel(path):
    ws = openpyxl.load_workbook(path).worksheets[0]
    rows = []
    for r in ws.iter_rows(min_row=3, values_only=True):
        if not r or r[0] in (None, "*"):
            continue
        spec = r[2]
        mx, mn = to_f(r[11]), to_f(r[12])
        m = NUM.search(str(spec or "")) if spec else None
        nominal = float(m.group()) if (m and mx is not None) else None
        rows.append({"item": r[1], "spec": spec, "tool": r[5], "print_status": str(r[7]),
                     "nominal": nominal, "max": mx, "min": mn})
    return rows


def close(a, b):
    return a is not None and b is not None and abs(a - b) < 1e-6


def compare(tool_rows, ref_rows):
    """Greedy multiset matching. Returns list of result dicts."""
    out = []
    pool = [dict(r, used=False) for r in tool_rows]

    def take(pred):
        for t in pool:
            if not t["used"] and pred(t):
                t["used"] = True
                return t
        return None

    for ref in ref_rows:
        if ref["nominal"] is None:            # non-dimension items (导通性, 电性能, 材质 ...)
            t = take(lambda t: t["kind"] == "extra" and t["include"] and t["item"] == ref["item"])
            out.append({"status": "exact" if t else "missed", "ref": ref, "tool": t})
            continue
        sel = lambda t: t["kind"] == "dim" and t["include"]
        t = take(lambda t: sel(t) and close(t["nominal"], ref["nominal"])
                 and close(t["max"], ref["max"]) and close(t["min"], ref["min"]))
        if t:
            out.append({"status": "exact", "ref": ref, "tool": t})
            continue
        t = take(lambda t: sel(t) and close(t["nominal"], ref["nominal"]))
        if t:
            out.append({"status": "tol_diff", "ref": ref, "tool": t})
            continue
        t = take(lambda t: t["kind"] == "dim" and not t["include"] and close(t["nominal"], ref["nominal"]))
        out.append({"status": "missed", "ref": ref, "tool": t, "found_unticked": t is not None})
    for t in pool:
        if not t["used"] and t["include"]:
            out.append({"status": "extra", "ref": None, "tool": t})
    return out


def main():
    sys.stdout.reconfigure(encoding="utf-8")
    refs = {core.part_key(f.name): f for f in (ROOT / "Excel Data").glob("*.xlsx")}
    pdfs = sorted((ROOT / "Input pdf").glob("*.pdf"))
    wb = openpyxl.Workbook()
    summ = wb.active
    summ.title = "Summary"
    summ.append(["Drawing", "Inspector Excel", "Inspector rows", "Exact", "Tolerance differs",
                 "Missed (listed, not ticked)", "Missed (not found)", "Extra pre-selected", "Score"])
    fills = {"exact": "E7F6EC", "tol_diff": "FFF2CC", "missed": "FDE2E1", "extra": "E8EFFF"}
    total = {"ref": 0, "exact": 0}

    for pdf in pdfs:
        pn = core.part_key(pdf.name)
        ref = refs.get(pn)
        if ref is None:
            print(f"\n=== {pdf.name}: no inspector Excel for {pn} - skipped")
            summ.append([pdf.name, "(none)"])
            continue
        _, res, _, rows = core.analyze(pdf, log=lambda *a: None)
        ref_rows = read_inspector_excel(ref)
        result = compare(rows, ref_rows)
        c = {k: sum(1 for r in result if r["status"] == k) for k in fills}
        unt = sum(1 for r in result if r["status"] == "missed" and r.get("found_unticked"))
        score = c["exact"] / len(ref_rows) if ref_rows else 0
        total["ref"] += len(ref_rows)
        total["exact"] += c["exact"]
        kids = ", ".join(f"{k['part_no']}{'' if k['found'] else ' (PDF missing)'}" for k in res["children"])
        print(f"\n=== {pdf.name}  vs  {ref.name}" + (f"   [sub-parts: {kids}]" if kids else ""))
        print(f"    tolerance: {res['band_source'] or ('GB/T 1804-' + res['gbt'] if res['gbt'] else 'title block')}"
              f" | exact {c['exact']}/{len(ref_rows)} | tol differs {c['tol_diff']} | missed {c['missed']}"
              f" ({unt} listed but not ticked) | extra {c['extra']}")
        for r in result:
            rf, t = r["ref"], r["tool"]
            rs = f"{rf['item']} {rf['spec'] or ''}".strip() if rf else ""
            ts = f"{t['spec'] or t['item']}" + (" ◆" if t and t.get("diamond") else "") if t else ""
            if t and t.get("src") and t["src"] != pn:
                ts += f" [{t['src']}]"
            extra = " (listed, not ticked)" if r.get("found_unticked") else ""
            print(f"    {r['status']:<8} inspector: {rs:<18} tool: {ts}{extra}")

        ws = wb.create_sheet(pn)
        ws.append(["Status", "Inspector item", "Inspector spec", "Inspector max", "Inspector min",
                   "Tool spec", "Tool max", "Tool min", "Tool tolerance source", "◆", "From drawing", "Note"])
        for cell in ws[1]:
            cell.font = Font(bold=True)
        for r in result:
            rf, t = r["ref"] or {}, r["tool"] or {}
            ws.append([r["status"], rf.get("item"), rf.get("spec"), rf.get("max"), rf.get("min"),
                       t.get("spec") or (t.get("item") if t else None), t.get("max"), t.get("min"),
                       t.get("tol_source"), "◆" if t.get("diamond") else "", t.get("src"),
                       "listed in review screen, not ticked" if r.get("found_unticked") else ""])
            for cell in ws[ws.max_row]:
                cell.fill = PatternFill("solid", fgColor=fills[r["status"]])
        for col, w in zip("ABCDEFGHIJKL", [10, 14, 16, 12, 12, 16, 10, 10, 20, 4, 12, 34]):
            ws.column_dimensions[col].width = w
        summ.append([pdf.name, ref.name, len(ref_rows), c["exact"], c["tol_diff"], unt,
                     c["missed"] - unt, c["extra"], f"{score:.0%}"])

    for cell in summ[1]:
        cell.font = Font(bold=True)
    for col, w in zip("ABCDEFGHI", [52, 40, 14, 8, 16, 24, 18, 18, 8]):
        summ.column_dimensions[col].width = w
    out = ROOT / "Output" / "comparison.xlsx"
    wb.save(out)
    if total["ref"]:
        print(f"\nOverall exact: {total['exact']}/{total['ref']} = {total['exact'] / total['ref']:.0%}")
    print(f"Report: {out}")


if __name__ == "__main__":
    main()
