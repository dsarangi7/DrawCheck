"""
Review screen: local web app around pdf_to_mes.

    .venv\\Scripts\\python tool\\server.py        ->  http://127.0.0.1:5050

Flow: pick / drop a drawing PDF -> tool reads it (OCR) -> inspector checks the numbered
boxes against the editable table -> Approve & export writes the MES Excel to Output/.
"""
import csv
import datetime as dt
import json
import sys
import threading
from pathlib import Path

import cv2
from flask import Flask, abort, jsonify, request, send_file, send_from_directory

sys.path.insert(0, str(Path(__file__).resolve().parent))
import pdf_to_mes as core  # noqa: E402

ROOT = core.ROOT
INPUT = ROOT / "Input pdf"
OUTPUT = ROOT / "Output"
CACHE = OUTPUT / "_cache"
STATIC = Path(__file__).resolve().parent / "static"
for d in (INPUT, OUTPUT, CACHE):
    d.mkdir(parents=True, exist_ok=True)

RESULT_VERSION = 2                    # bump when the engine output changes: old cached reads are redone
app = Flask(__name__, static_folder=None)
ocr_lock = threading.Lock()          # the OCR engine is not thread-safe


def safe_pdf(name):
    p = INPUT / Path(name).name
    if p.suffix.lower() != ".pdf" or not p.exists():
        abort(404, "drawing not found")
    return p


def fingerprint(p):
    st = p.stat()
    return f"{st.st_size}-{int(st.st_mtime)}"


def cache_paths(stem):
    return CACHE / f"{stem}.json", CACHE / f"{stem}.jpg", CACHE / f"{stem}.approved.json"


@app.get("/")
def index():
    return send_from_directory(STATIC, "index.html")


@app.get("/static/<path:name>")
def static_file(name):
    return send_from_directory(STATIC, name)


@app.get("/api/drawings")
def drawings():
    out = []
    for p in sorted(INPUT.glob("*.pdf"), key=lambda p: -p.stat().st_mtime):
        stem = core.drawing_stem(p)
        js, _, appr = cache_paths(stem)
        status = "new"
        if appr.exists():
            status = "exported"
        elif js.exists():
            status = "read"
        out.append({"pdf": p.name, "stem": stem, "status": status})
    return jsonify(out)


@app.post("/api/upload")
def upload():
    names = []
    for f in request.files.getlist("file"):
        name = Path(f.filename or "").name
        if not name.lower().endswith(".pdf"):
            continue
        f.save(INPUT / name)
        names.append(name)
    if not names:
        abort(400, "no PDF in upload")
    return jsonify({"saved": names})


@app.post("/api/analyze")
def analyze():
    body = request.get_json(force=True)
    pdf = safe_pdf(body["pdf"])
    force = bool(body.get("force"))
    stem = core.drawing_stem(pdf)
    js, jpg, appr = cache_paths(stem)

    if not force and js.exists() and jpg.exists():
        res = json.loads(js.read_text(encoding="utf-8"))
        fresh = res.get("version") == RESULT_VERSION and all(
            (INPUT / p["pdf"]).exists() and res.get("fingerprints", {}).get(p["pdf"]) == fingerprint(INPUT / p["pdf"])
            and cache_paths(p["stem"])[1].exists() for p in res.get("pages", []))
        if fresh:
            if appr.exists():
                a = json.loads(appr.read_text(encoding="utf-8"))
                res["rows"], res["approved"] = a["rows"], a["approved"]
                res["ipqc_id"] = a.get("ipqc_id", res["ipqc_id"])
            return jsonify(res)

    with ocr_lock:
        img, res, _, _ = core.analyze(pdf)
        # page images: this drawing + any sub-part drawings merged from its BOM
        cv2.imwrite(str(jpg), img, [cv2.IMWRITE_JPEG_QUALITY, 88])
        for p in res["pages"][1:]:
            cimg, _ = core.render_page(INPUT / p["pdf"])
            cv2.imwrite(str(cache_paths(p["stem"])[1]), cimg, [cv2.IMWRITE_JPEG_QUALITY, 88])
    res["version"] = RESULT_VERSION
    res["fingerprints"] = {p["pdf"]: fingerprint(INPUT / p["pdf"]) for p in res["pages"]}
    res["read_at"] = dt.datetime.now().isoformat(timespec="seconds")
    js.write_text(json.dumps(res, ensure_ascii=False), encoding="utf-8")
    if force and appr.exists():
        appr.unlink()
    return jsonify(res)


@app.get("/api/page/<stem>.jpg")
def page_image(stem):
    _, jpg, _ = cache_paths(Path(stem).name)
    if not jpg.exists():
        abort(404)
    return send_file(jpg, max_age=0)


def clean_rows(rows):
    """Re-derive spec / max / min on the server so the Excel never disagrees with the numbers."""
    out = []
    for r in rows:
        item = str(r.get("item") or "").strip()
        if not item or r.get("include") is False:     # unticked rows never reach MES
            continue
        row = {"item": item, "tool": str(r.get("tool") or "").strip(),
               "print_status": "1" if str(r.get("print_status")) == "1" else "2",
               "spec": None, "max": None, "min": None, "score": 1}
        nom = r.get("nominal")
        if nom not in (None, ""):
            nom = float(nom)
            up, lo = float(r.get("upper") or 0), float(r.get("lower") or 0)
            row.update(spec=core.spec_text(nom, up, lo, str(r.get("prefix") or "")),
                       max=round(nom + up, 4), min=round(nom - lo, 4))
        elif r.get("spec"):
            row["spec"] = str(r["spec"])
        out.append(row)
    return out


@app.post("/api/export")
def export():
    body = request.get_json(force=True)
    pdf = safe_pdf(body["pdf"])
    stem = core.drawing_stem(pdf)
    inspector = str(body.get("inspector") or "").strip()
    if not inspector:
        abort(400, "inspector name required")
    rows = clean_rows(body.get("rows", []))
    if not rows:
        abort(400, "no rows")
    ipqc_id = str(body.get("ipqc_id") or "").strip()

    xlsx = OUTPUT / f"{stem}.xlsx"
    try:
        core.write_excel(rows, xlsx, ipqc_id)
    except PermissionError:
        abort(409, f"{xlsx.name} is open in Excel - close it and try again")

    now = dt.datetime.now().isoformat(timespec="seconds")
    approved = {"by": inspector, "at": now}
    _, _, appr = cache_paths(stem)
    appr.write_text(json.dumps({"rows": body.get("rows", []), "approved": approved,
                                "ipqc_id": ipqc_id}, ensure_ascii=False), encoding="utf-8")

    log = OUTPUT / "approval_log.csv"
    new = not log.exists()
    with log.open("a", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        if new:
            w.writerow(["time", "inspector", "drawing", "rows", "excel"])
        w.writerow([now, inspector, pdf.name, len(rows), xlsx.name])
    return jsonify({"excel": xlsx.name, "approved": approved, "rows": len(rows)})


@app.get("/api/download/<name>")
def download(name):
    p = OUTPUT / Path(name).name
    if p.suffix.lower() != ".xlsx" or not p.exists():
        abort(404)
    return send_file(p, as_attachment=True, download_name=p.name)


@app.errorhandler(400)
@app.errorhandler(404)
@app.errorhandler(409)
def err(e):
    return jsonify({"error": e.description}), e.code


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    print("Review screen: http://127.0.0.1:5050")
    app.run(host="127.0.0.1", port=5050, threaded=True)
