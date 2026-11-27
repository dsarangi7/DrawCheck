"""
PDF drawing -> MES inspection Excel (IQCList format).

Usage:
    python pdf_to_mes.py "<drawing.pdf>" [--out <folder>]
    python pdf_to_mes.py "<folder of pdfs>"            (batch)

Steps:
 1. Render the PDF page to an image (works for scanned and CAD-exported PDFs).
 2. OCR the page at several rotations so vertical / diagonal dimensions are read
    (cached in Output/_cache, the OCR is the slow step).
 3. Find the drawing area: page minus revision table, BOM, connector table, notes, title block.
 4. Read every dimension: value, explicit tolerance (±, +a/-b), ◆ marker (IQC key characteristic).
 5. Tolerance for a dimension without its own: drawing note (harness length table,
    GB/T 1804-f/m/c/v) or the title-block general tolerance.
 6. Pre-select the rows the inspector normally uses (harness: all lengths; parts: ◆ dimensions),
    keep the rest listed so they can be ticked in the review screen.
 7. Sub-part drawings listed in the BOM (e.g. busbar inside an assembly) are read and merged
    when their PDF is in the same folder.
"""
import argparse
import json
import math
import pickle
import re
import sys
from pathlib import Path

import cv2
import fitz  # PyMuPDF
import numpy as np
import openpyxl
from openpyxl.styles import PatternFill
from rapidocr_onnxruntime import RapidOCR

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
RULES = json.loads((HERE / "rules.json").read_text(encoding="utf-8"))

HEAD_EN = ["IQCListSequence", "IQCCode", "IQCName", "IQCUp", "IQCDown", "IQCTools", "IQCUnit",
           "PrintStatues", "IPQCId", "CreateUserId", "Version", "IPQCMax", "IPQCMin"]
HEAD_CN = ["检验顺序", "检验项目", "规范/公差", "特殊特性", "检验测量方法", "检验工具", "检验单位",
           "输入值状态", "IPQCId", "创建人ID", "文件版本", "范围上限", "范围下限"]
CHECK_SCORE = 0.85
_ocr = None


def ocr_engine():
    global _ocr
    if _ocr is None:
        _ocr = RapidOCR()
    return _ocr


# ---------------------------------------------------------------- names
DASHES = dict.fromkeys(map(ord, "‐‑‒–—−－"), "-")


def drawing_stem(pdf_path):
    s = re.sub(r"\(.*?\)", "", Path(pdf_path).stem).strip()
    return s.translate(DASHES)


def part_key(text):
    """'P1234567-01 Some_Part' -> 'P1234567'."""
    m = re.search(r"([A-Z]\d{7})", str(text).upper().translate(DASHES))
    return m.group(1) if m else None


def rule_for(part_no):
    r = dict(RULES["_default"])
    r.update(RULES.get((part_no or "?")[0].upper(), {}))
    return r


# ---------------------------------------------------------------- 1. render
def render_page(pdf_path, dpi=300):
    doc = fitz.open(pdf_path)
    page = doc[0]
    pix = page.get_pixmap(dpi=dpi)  # applies the page /Rotate
    img = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.h, pix.w, pix.n)
    img = cv2.cvtColor(img, cv2.COLOR_RGB2BGR if pix.n == 3 else cv2.COLOR_RGBA2BGR)
    text_layer = page.get_text("words")  # empty for scans
    return img, text_layer


# ---------------------------------------------------------------- 2. OCR
def rotate_image(img, angle):
    """Rotate around centre, expanding canvas. Returns rotated img and 2x3 inverse affine."""
    h, w = img.shape[:2]
    M = cv2.getRotationMatrix2D((w / 2, h / 2), angle, 1.0)
    cos, sin = abs(M[0, 0]), abs(M[0, 1])
    nw, nh = int(h * sin + w * cos), int(h * cos + w * sin)
    M[0, 2] += nw / 2 - w / 2
    M[1, 2] += nh / 2 - h / 2
    rot = cv2.warpAffine(img, M, (nw, nh), borderValue=(255, 255, 255))
    return rot, cv2.invertAffineTransform(M)


def ocr_all_angles(img, angles=(0, 90, -90, 45, -45)):
    """OCR the page at several angles; return detections in original page coordinates."""
    eng = ocr_engine()
    dets = []
    for a in angles:
        rot, Minv = (img, None) if a == 0 else rotate_image(img, a)
        res, _ = eng(rot)
        for box, text, score in res or []:
            pts = np.array(box, dtype=np.float32)
            if Minv is not None:
                pts = cv2.transform(pts[None], Minv)[0]
            dets.append({"text": text.strip(), "score": float(score), "pts": pts, "angle": a})
    return dets


OCR_CACHE_VERSION = 1


def cached_ocr(pdf_path, img):
    """OCR is the slow step (~1 min per scan): keep raw results next to the outputs."""
    st = Path(pdf_path).stat()
    key = (OCR_CACHE_VERSION, st.st_size, int(st.st_mtime), img.shape)
    cache = ROOT / "Output" / "_cache" / f"{drawing_stem(pdf_path)}.ocr.pkl"
    if cache.exists():
        try:
            k, dets = pickle.loads(cache.read_bytes())
            if k == key:
                return dets
        except Exception:
            pass
    dets = ocr_all_angles(img)
    cache.parent.mkdir(parents=True, exist_ok=True)
    cache.write_bytes(pickle.dumps((key, dets)))
    return dets


def center(pts):
    return pts.mean(axis=0)


def norm_text(t):
    return t.replace(" ", "").replace("土", "±").replace("＋", "+").translate(DASHES)


# ---------------------------------------------------------------- 3. drawing area
def _anchors(dets, patterns, ymin=0.0, ymax=1e9):
    out = []
    for d in dets:
        if d["angle"] != 0:
            continue
        y = d["pts"][:, 1].min()
        if ymin <= y <= ymax and any(p in d["text"] for p in patterns):
            out.append(d)
    return out


def drawing_area(dets, shape):
    """Drawing area = page frame minus excluded zones. Returns
    {"frame": (x0,y0,x1,y1), "exclude": [(x0,y0,x1,y1), ...], "bom_parts": [...]}"""
    h, w = shape[:2]
    frame = (0.04 * w, 0.045 * h, 0.965 * w, 0.955 * h)
    excl, bom_parts = [], []
    xmin = lambda ds: min(d["pts"][:, 0].min() for d in ds)
    ymin_ = lambda ds: min(d["pts"][:, 1].min() for d in ds)

    # connector / pin table (harness): right of & below its header
    a = _anchors(dets, ["连接器规格"])
    if a:
        excl.append((xmin(a) - 40, ymin_(a) - 15, w, h))
    # technical notes: right of & below the heading (notes may sit left or right)
    a = _anchors(dets, ["技术规格", "技术要求"])
    if a:
        excl.append((xmin(a) - 40, ymin_(a) - 15, w, h))
    # title block incl. the copyright / "unless otherwise specified" boxes
    a = _anchors(dets, ["除非另有说明", "UNLESS", "COPYRIGHT", "版权所有", "CONFIDENTIAL",
                        "元件号", "零件号"], ymin=0.65 * h)
    if a:
        excl.append((xmin(a) - 40, ymin_(a) - 15, w, h))
    # revision table (top right): down to the last dated / ECN row
    a = [d for d in _anchors(dets, ["工程变更", "ECN", "ECO", "日期", "DATE", "变更内容", "DESN"],
                             ymax=0.2 * h) if not re.search(r"\d{3}", d["text"])]   # headers, not 'ECN2026..'
    if a:
        x0 = xmin(a) - 40
        rows_y = [d["pts"][:, 1].max() for d in dets if d["angle"] == 0
                  and d["pts"][:, 0].min() >= x0 and d["pts"][:, 1].max() < 0.25 * h
                  and re.search(r"\d{4}[./]\d{1,2}[./]\d{1,2}|ECN\d|ECO\d|Initial|Update|初版", d["text"])]
        y1 = max([y + 30 for y in rows_y] + [max(d["pts"][:, 1].max() for d in a) + 60])
        excl.append((x0, 0, w, y1))
    # BOM table (top left on assemblies): Item / PN / Qty / Note
    a = _anchors(dets, ["Item", "Qty", "序号", "数量"], ymax=0.2 * h)
    if len(a) >= 1:
        hdr = a + _anchors(dets, ["PN", "Note", "名称", "备注"], ymax=0.2 * h)
        x0, x1 = xmin(hdr) - 40, max(d["pts"][:, 0].max() for d in hdr) + 150
        inside = [d for d in dets if d["angle"] == 0 and x0 <= center(d["pts"])[0] <= x1
                  and center(d["pts"])[1] < 0.3 * h]
        pn = [d for d in inside if part_key(d["text"])]
        bom_parts = sorted({part_key(d["text"]) for d in pn})
        y1 = max([d["pts"][:, 1].max() for d in inside if d in pn or d in hdr] or [0.15 * h]) + 70
        excl.append((x0, 0, x1, y1))

    if not excl:                   # fallback: harness template layout
        excl = [(0.58 * w, 0, w, 0.15 * h), (0, 0.66 * h, w, h)]
    return {"frame": frame, "exclude": excl, "bom_parts": bom_parts}


def in_area(area, x, y):
    x0, y0, x1, y1 = area["frame"]
    if not (x0 <= x <= x1 and y0 <= y <= y1):
        return False
    return not any(a <= x <= c and b <= y <= d for a, b, c, d in area["exclude"])


# ---------------------------------------------------------------- 4. tolerance rules
NOTE_RE = re.compile(r"(\d+)\s*[≤<]=?\s*L\s*[<≤]\s*(\d+)\s*[,，:]?\s*0\s*[~～\-]\s*(\d+)")
NOTE_LAST_RE = re.compile(r"(\d+)\s*[≤<]=?\s*L\s*[,，:]\s*0\s*[~～\-]\s*(\d+)")
GBT_RE = re.compile(r"GB/?T\s*1804\s*-?\s*([fmcvFMCV])")
# GB/T 1804 linear tolerances; ranges (0.5,3], (3,6], (6,30], (30,120], (120,400], (400,1000], (1000,2000], (2000,4000]
GBT_LIMITS = [3, 6, 30, 120, 400, 1000, 2000, 4000]
GBT_TABLE = {"f": [0.05, 0.05, 0.1, 0.15, 0.2, 0.3, 0.5, None],
             "m": [0.1, 0.1, 0.2, 0.3, 0.5, 0.8, 1.2, 2],
             "c": [0.2, 0.3, 0.5, 0.8, 1.2, 2, 3, 4],
             "v": [None, 0.5, 1, 1.5, 2.5, 4, 6, 8]}


def page_text(dets):
    return " ".join(norm_text(d["text"]) for d in dets if d["angle"] == 0)


def read_tolerance_note(text):
    """Harness note: '0<L<100, 0~5; 100≤L<500, 0~10; 500≤L, 0~20' -> bands."""
    t = text.replace("＜", "<").replace("≦", "≤").replace("O", "0").replace("o", "0")
    bands = []
    for lo, hi, up in NOTE_RE.findall(t):
        bands.append({"lo": float(lo), "hi": float(hi), "upper": float(up), "lower": 0})
    for lo, up in NOTE_LAST_RE.findall(t):
        if not any(b["lo"] == float(lo) for b in bands):
            bands.append({"lo": float(lo), "hi": 1e9, "upper": float(up), "lower": 0})
    bands.sort(key=lambda b: b["lo"])
    if len(bands) >= 2 and bands[0]["lo"] == 0 and all(
            bands[i]["hi"] == bands[i + 1]["lo"] for i in range(len(bands) - 1)):
        return bands
    return None


def read_gbt_class(text):
    m = GBT_RE.search(text)
    return m.group(1).lower() if m else None


def gbt_tol(value, cls):
    for lim, t in zip(GBT_LIMITS, GBT_TABLE[cls]):
        if value <= lim:
            return t
    return None


def fmt(x):
    return f"{x:g}"


def spec_text(value, up, lo, prefix=""):
    v = f"{prefix}{fmt(value)}"
    if up == lo and up:
        return f"{v}±{fmt(up)}"
    if lo == 0:
        return f"{v}+{fmt(up)}"
    return f"{v}+{fmt(up)}/-{fmt(lo)}"


def tolerance_for(dim, ctx):
    """(upper, lower, source) for a parsed dimension."""
    if dim.get("explicit"):
        up, lo = dim["explicit"]
        return up, lo, "on drawing"
    v = dim["value"]
    if ctx.get("bands"):
        for b in ctx["bands"]:
            if b["lo"] <= v < b["hi"]:
                return b["upper"], b["lower"], ctx["band_source"]
        return 0, 0, ctx["band_source"]
    if ctx.get("gbt"):
        t = gbt_tol(v, ctx["gbt"])
        if t:
            return t, t, f"GB/T 1804-{ctx['gbt']}"
    g = ctx["general"]
    t = g.get(str(min(dim["decimals"], 2)), 0.5)
    return t, t, "title block"


# ---------------------------------------------------------------- 5. dimension tokens
DIM_RE = re.compile(
    r"^(?P<pre>[ØΦφ⌀R]?)(?P<num>\d{1,4}(?:\.\d{1,3})?)"
    r"(?:±(?P<tol>\d+(?:\.\d+)?)|\+(?P<up>\d+(?:\.\d+)?)(?:/?-(?P<lo>\d+(?:\.\d+)?))?)?$")
DIAMOND_CHARS = "◆♦◇•·*"
# OCR look-alikes inside a dimension number (e.g. '25G' where the 0 touches a dimension line)
LOOKALIKE = str.maketrans({"O": "0", "o": "0", "Q": "0", "D": "0", "G": "0", "C": "0", "U": "0",
                           "I": "1", "l": "1", "|": "1", "S": "5", "s": "5", "B": "8", "Z": "2"})


def parse_dim(text, unilateral_plus):
    """Parse an OCR token as a dimension. Returns dict or None."""
    t = norm_text(text)
    diamond = False
    while t and t[0] in DIAMOND_CHARS:
        diamond, t = True, t[1:]
    t = t.rstrip("-_,.;:")
    corrected = False
    m = DIM_RE.match(t)
    if not m and 2 <= len(t) <= 5 and t[0].isdigit():
        c = t.translate(LOOKALIKE)
        m = DIM_RE.match(c)
        corrected = bool(m)
    if not m:
        return None
    num = m.group("num")
    explicit = None
    if m.group("tol"):
        explicit = (float(m.group("tol")), float(m.group("tol")))
    elif m.group("up"):
        up = float(m.group("up"))
        if m.group("lo") is not None:
            explicit = (up, float(m.group("lo")))
        elif unilateral_plus:
            explicit = (up, 0.0)
        else:                      # '67+2' on a part drawing is almost always '67±2' misread
            explicit, corrected = (up, up), True
    return {"num": num, "value": float(num), "prefix": m.group("pre"),
            "decimals": len(num.split(".")[1]) if "." in num else 0,
            "explicit": explicit, "diamond": diamond, "corrected": corrected,
            "token": (m.group("pre") or "") + m.group(0)[len(m.group("pre") or ""):]}


def text_axis(pts):
    """Centre, reading-direction unit vector (along the long side), length and height of a box.
    OCR passes at other angles can return the corners rotated by 90°, so trust the shape."""
    p = np.asarray(pts, dtype=np.float32)
    e1, e2 = p[1] - p[0], p[3] - p[0]
    n1, n2 = np.linalg.norm(e1), np.linalg.norm(e2)
    if n1 >= n2:
        return center(p), e1 / max(n1, 1e-6), n1, n2
    return center(p), e2 / max(n2, 1e-6), n2, n1


def _straighten(img, d, before, after, height_pad, flip=False, axis=None):
    """Crop around a detection, rotated so its text runs left->right along the long side.
    before/after: extra length (in text heights) before the start / after the end.
    flip=True takes the other end as the start (reading direction unknown for vertical text).
    axis=(c, u, length, height) overrides the box geometry."""
    (cx, cy), u, length, height = axis or text_axis(d["pts"])
    if flip:
        u = -u
    if height < 5 or length < 3:
        return None, height
    ang = math.degrees(math.atan2(u[1], u[0]))
    r = int(length / 2 + max(before, after) * height + height) + 4
    y0, x0 = max(0, int(cy) - r), max(0, int(cx) - r)
    patch = img[y0:int(cy) + r, x0:int(cx) + r]
    pcx, pcy = cx - x0, cy - y0
    M = cv2.getRotationMatrix2D((pcx, pcy), ang, 1.0)
    rot = cv2.warpAffine(patch, M, (patch.shape[1], patch.shape[0]), borderValue=(255, 255, 255))
    xa, xb = int(pcx - length / 2 - before * height), int(pcx + length / 2 + after * height)
    ya, yb = int(pcy - height_pad * height / 2), int(pcy + height_pad * height / 2)
    crop = rot[max(0, ya):yb, max(0, xa):xb]
    return (crop if crop.size else None), height


def reread(img, d, unilateral_plus):
    """Re-read a short / truncated detection with a crop widened along its reading direction.
    Near-square boxes (1-2 characters) have no clear direction: try all four, prefer upright."""
    c, u, length, height = text_axis(d["pts"])
    tries = [(None, 0.0)]
    if length < 1.4 * height:
        side = max(length, height)
        tries = [((c, np.array([1.0, 0.0]), side, side), 0.05),     # upright text: small bonus
                 ((c, np.array([0.0, 1.0]), side, side), 0.0)]
    best = None
    for axis, bonus in tries:
        crop, _ = _straighten(img, d, 1.2, 1.2, 1.35, axis=axis)
        if crop is None:
            continue
        for k, cc in enumerate((crop, cv2.rotate(crop, cv2.ROTATE_180))):
            res, _ = ocr_engine()(cc, use_det=False, use_cls=False, use_rec=True)
            if res:
                text, score = res[0][0], float(res[0][1]) + (bonus if k == 0 else 0)
                if parse_dim(text, unilateral_plus) and (best is None or score > best[1]):
                    best = (text, min(score, 1.0))
    return best


def _diamond_in(crop, hh):
    g = cv2.cvtColor(crop, cv2.COLOR_BGR2GRAY)
    _, b = cv2.threshold(g, 140, 255, cv2.THRESH_BINARY_INV)
    n, lab, st, _ = cv2.connectedComponentsWithStats(b, 8)
    for i in range(1, n):
        x, y, w, h, area = st[i]
        if x == 0 or y == 0 or x + w >= b.shape[1] or y + h >= b.shape[0]:
            continue
        if not (0.2 * hh <= w <= 0.75 * hh and 0.2 * hh <= h <= 0.75 * hh and 0.7 <= w / h <= 1.45):
            continue
        if not 0.38 <= area / (w * h) <= 0.75:
            continue
        # compare with an ideal rhombus in the same box: rejects arrowheads, dots, digits
        ideal = np.zeros((h, w), np.uint8)
        cv2.fillConvexPoly(ideal, np.array([[w // 2, 0], [w - 1, h // 2], [w // 2, h - 1], [0, h // 2]]), 1)
        mask = (lab[y:y + h, x:x + w] == i).astype(np.uint8)
        inter, union = np.logical_and(mask, ideal).sum(), np.logical_or(mask, ideal).sum()
        if union and inter / union > 0.72:
            return True
    return False


def has_diamond(img, d):
    """Look for a small filled ◆ just before the text (IQC key-characteristic marker).
    Vertical text may read either way, so both ends are checked."""
    for flip in (False, True):
        crop, hh = _straighten(img, d, 2.2, -0.2, 1.3, flip=flip)
        if crop is None:
            continue
        keep_w = int(2.2 * hh + 1.1 * hh)      # from 2.2h before the start to 1.1h into the text
        if _diamond_in(crop[:, :max(1, min(crop.shape[1], keep_w))], hh):
            return True
    return False


def pick_dimensions(img, dets, area, rule):
    unilateral = bool(rule.get("tolerance_bands"))
    min_len = rule["min_length"]
    cands = []
    for d in dets:
        cx, cy = center(d["pts"])
        if not in_area(area, cx, cy):
            continue
        t = norm_text(d["text"])
        if not any(ch.isdigit() for ch in t) or len(t) > 16:
            continue
        dim = parse_dim(t, unilateral)
        damaged = (dim is None and len(t) <= 6) or (dim is not None and dim["corrected"]) or t.endswith("±")
        if damaged:                               # e.g. '5G' (the 0 touches a line, the 2 was cut off)
            rr = reread(img, d, unilateral)
            if rr:
                d2 = parse_dim(rr[0], unilateral)
                digits = re.sub(r"\D", "", t.translate(LOOKALIKE))
                # only accept a re-read that extends what was already seen ('5G' -> '25G', not '30' -> '202')
                if digits and digits[:2] in d2["num"].replace(".", "") and \
                        (dim is None or len(d2["token"]) > len(dim["token"])):
                    dim, d = d2, dict(d, text=rr[0], score=rr[1])
        if dim is None or dim["value"] < min_len:
            continue
        cands.append(dict(d, **dim, cx=cx, cy=cy))

    # drop fragments of longer labels, e.g. '3901' cut out of 'Molex 39012145'
    def inside_label(c):
        for o in dets:
            t = norm_text(o["text"])
            if len(t) > len(c["token"]) + 2 and c["num"] in t and not parse_dim(t, unilateral):
                xs, ys = o["pts"][:, 0], o["pts"][:, 1]
                if xs.min() - 5 <= c["cx"] <= xs.max() + 5 and ys.min() - 5 <= c["cy"] <= ys.max() + 5:
                    return True
        return False
    cands = [c for c in cands if not inside_label(c)]

    # merge duplicates of the same dimension from different rotations / passes:
    # prefer the most complete token ('220.0±0.2' over '220.0', '250' over '50'), then score
    def inside(a, b, pad=0.15):
        """centre of a inside b's bounding box (slightly enlarged)"""
        xs, ys = b["pts"][:, 0], b["pts"][:, 1]
        px, py = pad * np.ptp(xs) + 4, pad * np.ptp(ys) + 4
        return xs.min() - px <= a["cx"] <= xs.max() + px and ys.min() - py <= a["cy"] <= ys.max() + py

    cands.sort(key=lambda d: (-len(d["token"]), d["corrected"], -d["score"]))
    kept = []
    for d in cands:
        dup = next((k for k in kept if inside(d, k) or inside(k, d)), None)
        if dup is not None:
            dup["diamond"] = dup["diamond"] or d["diamond"]
            continue
        kept.append(d)
    if rule.get("select") == "diamond":
        for d in kept:
            if not d["diamond"]:
                d["diamond"] = has_diamond(img, d)
    band = 0.04 * img.shape[0]
    kept.sort(key=lambda d: (round(d["cy"] / band), d["cx"]))
    return kept


# ---------------------------------------------------------------- 6. outputs
def existing_ipqc_id(part_no):
    """Reuse IPQCId if an MES export for this part already exists in 'Excel Data'."""
    if not part_no:
        return ""
    for f in (ROOT / "Excel Data").glob("*.xlsx"):
        if part_key(f.name) != part_no:
            continue
        ws = openpyxl.load_workbook(f).worksheets[0]
        v = ws.cell(3, 9).value
        if v and v != "导出自带":
            return v
    return ""


def write_excel(rows, path, ipqc_id):
    rows = [r for r in rows if r.get("include", True)]
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "<IQCList>质量IQCList检验"
    ws.append(HEAD_EN)
    ws.append(HEAD_CN)
    low_conf = PatternFill("solid", fgColor="FFF2CC")
    for i, r in enumerate(rows, 1):
        ws.append([str(i), r["item"], r["spec"], None, None, r["tool"], None, r["print_status"],
                   ipqc_id, " " * 12, "1",
                   fmt(r["max"]) if r.get("max") is not None else None,
                   fmt(r["min"]) if r.get("min") is not None else None])
        if r.get("score", 1) < CHECK_SCORE:
            for c in ws[ws.max_row]:
                c.fill = low_conf
    ws.append(["*", "*", "*", None, None, "*", None, "*", "导出自带", None, "导出自带", "*", "*"])
    wb.create_sheet("Sheet2")
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_name(path.stem + ".~tmp.xlsx")   # write then swap: never a half-written file
    wb.save(tmp)
    try:
        tmp.replace(path)
    except PermissionError:
        tmp.unlink(missing_ok=True)
        raise


def write_review_png(img, area, rows, path, page=None):
    out = img.copy()
    shade = out.copy()
    for a, b, c, d in area["exclude"]:
        cv2.rectangle(shade, (int(a), int(b)), (int(c), int(d)), (200, 200, 200), -1)
    out = cv2.addWeighted(shade, 0.35, out, 0.65, 0)   # grey = ignored zones
    n = 0
    for r in rows:
        if not r.get("include", True):
            continue
        n += 1
        if not r.get("pts") or (page and r.get("page", page) != page):
            continue        # rows from a sub-part drawing have their boxes on that page
        pts = np.array(r["pts"], dtype=np.int32)
        color = (0, 140, 230) if r.get("score", 1) < CHECK_SCORE else (0, 170, 0)
        cv2.polylines(out, [pts], True, color, 3)
        cx, cy = pts.mean(axis=0).astype(int)
        cv2.circle(out, (cx + 40, cy - 40), 26, (255, 80, 0), -1)
        cv2.putText(out, str(n), (cx + 40 - 14 * len(str(n)), cy - 30),
                    cv2.FONT_HERSHEY_SIMPLEX, 1.0, (255, 255, 255), 3)
    cv2.imwrite(str(path), out)


# ---------------------------------------------------------------- 7. analyse one drawing
def find_pdf(part_no, folder):
    for p in Path(folder).glob("*.pdf"):
        if part_key(p.name) == part_no:
            return p
    return None


def pick_tool(rule, rows):
    by_size = rule.get("tool_by_size")
    if not by_size:
        return rule["tool"]
    used = [r["nominal"] for r in rows if r["kind"] == "dim" and r["include"]] or \
           [r["nominal"] for r in rows if r["kind"] == "dim"] or [0]
    biggest = max(used)
    for t in by_size:
        if biggest <= t["max"]:
            return t["tool"]
    return rule["tool"]


def analyze(pdf_path, log=print, _depth=0):
    """Read one drawing. Returns (img, result, area, rows). `result` is JSON-serialisable."""
    pdf_path = Path(pdf_path)
    stem = drawing_stem(pdf_path)
    part_no = part_key(stem) or stem.split()[0]
    rule = rule_for(part_no)

    img, text_layer = render_page(pdf_path)
    log(f"{'  ' * _depth}[{pdf_path.name}] {'text layer' if text_layer else 'scanned -> OCR'}")
    dets = cached_ocr(pdf_path, img)
    area = drawing_area(dets, img.shape)
    text = page_text(dets)

    ctx = {"general": rule["general_tolerance_by_decimals"]}
    if rule.get("tolerance_bands"):
        bands = read_tolerance_note(text)
        ctx["band_source"] = "drawing note" if bands else "rules.json"
        ctx["bands"] = bands or rule["tolerance_bands"]
    ctx["gbt"] = read_gbt_class(text)

    dims = pick_dimensions(img, dets, area, rule)
    select = rule.get("select", "all")
    any_diamond = any(d["diamond"] for d in dims)
    rows = []
    for d in dims:
        up, lo, src = tolerance_for(d, ctx)
        if select == "diamond":
            include = d["diamond"] if any_diamond else bool(d["explicit"])
        else:
            include = True
        rows.append({"kind": "dim", "item": rule["item"], "nominal": d["value"], "prefix": d["prefix"],
                     "upper": up, "lower": lo, "spec": spec_text(d["value"], up, lo, d["prefix"]),
                     "tool": None, "print_status": rule["print_status"],
                     "max": round(d["value"] + up, 4), "min": round(d["value"] - lo, 4),
                     "score": 0.0 if d["corrected"] else round(d["score"], 3),
                     "ocr_text": d["text"], "pts": d["pts"].round(1).tolist(),
                     "include": include, "diamond": d["diamond"], "tol_source": src, "src": part_no,
                     "page": stem})

    page = {"stem": stem, "pdf": pdf_path.name, "part_no": part_no,
            "image_size": [img.shape[1], img.shape[0]],
            "exclude": [[float(v) for v in z] for z in area["exclude"]]}
    pages = [page]

    # sub-part drawings from the BOM (assemblies): read them and merge their dimensions
    children = []
    if _depth == 0:
        for child in area["bom_parts"]:
            if child == part_no:
                continue
            cpdf = find_pdf(child, pdf_path.parent)
            if cpdf is None:
                children.append({"part_no": child, "found": False})
                continue
            _, cres, _, crows = analyze(cpdf, log, _depth + 1)
            children.append({"part_no": child, "found": True, "pdf": cpdf.name, "stem": cres["stem"]})
            pages.append(dict(cres["pages"][0], sub_part=True))
            rows.extend(crows)          # keep their boxes: they point into the sub-part page

    # assembly whose sub-part drawing was merged: the measured features come from the sub-part,
    # the assembly's own unmarked dimensions stay listed but not pre-selected
    if any(c["found"] for c in children) and not any_diamond:
        for r in rows:
            if r["kind"] == "dim" and r["src"] == part_no:
                r["include"] = False
    # the same dimension (value + tolerance) is measured once: later copies stay listed, unticked
    if rule.get("merge_same_spec", True):
        seen = set()
        for r in rows:
            if r["kind"] != "dim" or not r["include"]:
                continue
            key = (r["nominal"], r["max"], r["min"])
            if key in seen:
                r["include"], r["duplicate"] = False, True
            seen.add(key)

    tool = pick_tool(rule, rows)
    for r in rows:
        if r["kind"] == "dim" and r["src"] == part_no:
            r["tool"] = tool
    extras = list(rule.get("extra_rows", []))
    for e in rule.get("extra_rows_if_note", []):
        if any(k in text for k in e["keywords"]):
            extras.append(e)
    have = {r["item"] for r in rows if r["kind"] == "extra"}
    for e in extras:
        if e["item"] not in have:
            rows.append({"kind": "extra", "item": e["item"], "spec": e.get("spec"), "tool": e["tool"],
                         "print_status": e["print_status"], "max": None, "min": None,
                         "include": True, "src": part_no, "page": stem})
            have.add(e["item"])
    # merged child extras go last too
    rows.sort(key=lambda r: r["kind"] == "extra")

    result = {
        "stem": stem, "pdf": pdf_path.name, "part_no": part_no,
        "family": rule["family"], "ipqc_id": existing_ipqc_id(part_no),
        "bands": ctx.get("bands"), "band_source": ctx.get("band_source"), "gbt": ctx["gbt"],
        "general_tolerance": ctx["general"], "select": select, "children": children,
        "defaults": {"item": rule["item"], "tool": tool, "print_status": rule["print_status"]},
        "image_size": page["image_size"], "exclude": page["exclude"], "pages": pages,
        "scanned": not text_layer, "rows": rows,
    }
    return img, result, area, rows


def process(pdf_path, out_dir):
    img, res, area, rows = analyze(pdf_path)
    stem = res["stem"]
    out_dir = Path(out_dir)
    xlsx = out_dir / f"{stem}.xlsx"
    png = out_dir / f"{stem}_review.png"
    write_excel(rows, xlsx, res["ipqc_id"])
    write_review_png(img, area, rows, png, page=stem)
    n = 0
    for r in rows:
        if r.get("include", True):
            n += 1
            tag = f"{n:>3}"
        else:
            tag = "  -"
        flag = "  <-- CHECK" if r.get("score", 1) < CHECK_SCORE and r.get("include", True) else ""
        mark = "◆" if r.get("diamond") else " "
        src = f" [{r['src']}]" if r.get("src") != res["part_no"] else ""
        print(f" {tag} {mark} {r['item']:<4} {str(r['spec']):<14} max={r['max']} min={r['min']}"
              f" ({r.get('tol_source', '')}){src}{flag}")
    print(f"  -> {xlsx}\n  -> {png}")
    return res


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("input", help="PDF file or folder of PDFs")
    ap.add_argument("--out", default=str(ROOT / "Output"))
    a = ap.parse_args()
    p = Path(a.input)
    pdfs = sorted(p.glob("*.pdf")) if p.is_dir() else [p]
    for f in pdfs:
        process(f, a.out)


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    main()
