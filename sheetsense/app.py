import secrets
import time

from flask import Flask, jsonify, render_template, request, send_file
import io

from .core import analyse, cleaned_csv, read_csv_bytes, read_xlsx_bytes, report_xlsx, sample_rows

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 10 * 1024 * 1024
_CACHE = {}  # token -> (timestamp, result); in-memory only, pruned after 30 min


def _store(result):
    now = time.time()
    for token in [t for t, (ts, _) in _CACHE.items() if now - ts > 1800]:
        del _CACHE[token]
    token = secrets.token_urlsafe(16)
    _CACHE[token] = (now, result)
    return token


@app.get("/")
def index():
    return render_template("index.html")


@app.get("/health")
def health():
    return jsonify(status="ok")


@app.post("/api/analyse")
def api_analyse():
    try:
        if request.form.get("sample") == "1":
            result = analyse(sample_rows())
            name = "sample-sales-sheet"
        else:
            upload = request.files.get("file")
            if not upload or not upload.filename:
                return jsonify(error="Choose an .xlsx or .csv file first."), 400
            data = upload.read()
            lower = upload.filename.lower()
            if lower.endswith(".xlsx"):
                rows = read_xlsx_bytes(data)
            elif lower.endswith((".csv", ".tsv", ".txt")):
                rows = read_csv_bytes(data)
            else:
                return jsonify(error="Only .xlsx and .csv files are supported."), 400
            result = analyse(rows)
            name = upload.filename.rsplit(".", 1)[0]
    except ValueError as exc:
        return jsonify(error=str(exc)), 422
    except Exception:
        return jsonify(error="That file could not be read. Check it is a valid .xlsx or .csv sales sheet."), 422
    token = _store(result)
    return jsonify(token=token, name=name, summary=result["summary"],
                   quality=result["quality"], preview=result["records"][:8])


@app.get("/api/download/<token>/<kind>")
def api_download(token, kind):
    entry = _CACHE.get(token)
    if not entry:
        return jsonify(error="This report expired. Analyse the sheet again."), 404
    result = entry[1]
    if kind == "csv":
        return send_file(io.BytesIO(cleaned_csv(result["records"])),
                         mimetype="text/csv", as_attachment=True,
                         download_name="sheetsense-cleaned.csv")
    if kind == "xlsx":
        return send_file(io.BytesIO(report_xlsx(result)),
                         mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                         as_attachment=True, download_name="sheetsense-report.xlsx")
    return jsonify(error="Unknown download."), 404
