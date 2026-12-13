"""Local website for the Weekly Stock Scanner.

    python3 web/app.py            then open http://127.0.0.1:5000

Upload the holdings workbook; the server runs the same scan as weekly_scanner.py
and keeps the last result in memory for the table, the charts and the Excel export.
"""
import io
import math
import os
import sys
import tempfile
import threading

from flask import Flask, jsonify, request, send_file, send_from_directory

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
import weekly_scanner as ws  # noqa: E402

app = Flask(__name__, static_folder="static")
app.config["MAX_CONTENT_LENGTH"] = 20 * 1024 * 1024
_lock = threading.Lock()
_last = {}   # shortcut: one in-memory result for a single local user; use a store if this is ever shared


def _num(v):
    return None if v is None or (isinstance(v, float) and math.isnan(v)) else round(float(v), 2)


def _date(v):
    return None if v is None or v != v else f"{v:%Y-%m-%d}"


@app.get("/")
def index():
    return send_from_directory(app.static_folder, "index.html")


@app.post("/api/scan")
def scan():
    f = request.files.get("file")
    if f is None or not f.filename:
        return jsonify(error="Choose the holdings workbook (.xlsx) to upload."), 400
    if not f.filename.lower().endswith((".xlsx", ".xlsm")):
        return jsonify(error=f"“{f.filename}” is not an Excel workbook. Upload the .xlsx holdings file."), 400
    if not _lock.acquire(blocking=False):
        return jsonify(error="A scan is already running. Wait for it to finish."), 409
    try:
        with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as tmp:
            f.save(tmp.name)
        try:
            result = ws.run_scan(tmp.name)
        except SystemExit as exc:            # parse_universe reports bad files this way
            return jsonify(error=str(exc)), 400
        except Exception as exc:             # network or data source failure
            return jsonify(error=f"The scan could not finish: {exc}"), 502
        finally:
            os.unlink(tmp.name)
        buf = io.BytesIO()
        ws.write_excel(result, buf)
        _last.update(result=result, xlsx=buf.getvalue())
    finally:
        _lock.release()

    s = result["summary"]
    rows = [{
        "rank": int(r.rank), "symbol": r.symbol, "name": r.name, "industry": r.industry,
        "close": _num(r.price), "category": r.category, "both": bool(r.both),
        "black": _num(r.black), "red": _num(r.red),
        "hm_week": _date(r.hm_week), "hm_age": None if r.hm_age != r.hm_age or r.hm_age is None else int(r.hm_age),
        "bb_week": _date(r.bb_week), "bb_age": None if r.bb_age != r.bb_age or r.bb_age is None else int(r.bb_age),
        "squeeze_week": _date(r.squeeze_week), "bb_upper": _num(r.bb_upper), "bb_mid": _num(r.bb_mid),
        "bb_lower": _num(r.bb_lower), "bandwidth": _num(r.bandwidth), "pct_above": _num(r.pct_above_upper),
        "why": ws.why(r),
    } for r in result["ranked"].itertuples()]
    summary = {k: v for k, v in s.items() if isinstance(v, (int, str))}
    summary["latest_week"] = _date(s["latest_week"])
    return jsonify(summary=summary, rows=rows)


@app.get("/api/series/<symbol>")
def series(symbol):
    ind = _last.get("result", {}).get("indicators", {}).get(symbol)
    if ind is None:
        return jsonify(error="Run a scan first."), 404
    tail = ind.tail(104)   # two years of weekly candles
    return jsonify({"dates": [_date(d) for d in tail.index],
                    **{k: [_num(v) for v in tail[k]] for k in
                       ("close", "bb_upper", "bb_mid", "bb_lower", "black", "red")}})


@app.get("/api/export")
def export():
    if "xlsx" not in _last:
        return jsonify(error="Run a scan first."), 404
    return send_file(io.BytesIO(_last["xlsx"]), as_attachment=True, download_name="Weekly Scanner.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


if __name__ == "__main__":
    app.run(host="127.0.0.1", port=int(os.environ.get("PORT", 5000)), threaded=True)
