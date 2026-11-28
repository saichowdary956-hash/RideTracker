import os
import shutil
import tempfile
from pathlib import Path

from flask import Flask, request, send_file, render_template_string
from werkzeug.utils import secure_filename
from openpyxl import load_workbook

from datalog_csvsync import sync_one

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 25 * 1024 * 1024
BASE_DIR = Path(__file__).resolve().parent
SOURCE_WORKBOOK = BASE_DIR / "Daily_tracker.xlsx"

PAGE = """<!doctype html><html lang="en"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>RideTracker | CSV to Excel</title><style>
body{font:16px Arial,sans-serif;background:#f3f5f8;color:#172033;padding:25px}
main{max-width:760px;margin:45px auto;background:white;padding:30px;border-radius:12px}
input{display:block;margin:20px 0}button{background:#175cd3;color:white;border:0;
padding:13px 20px;border-radius:8px;cursor:pointer}
p{color:#586579;line-height:1.5}</style></head><body><main>
<h1>RideTracker</h1><p>Upload multiple Data Logger CSV files. Available values
are mapped into the Excel workbook; missing values remain blank.</p>
<form method="post" action="/process" enctype="multipart/form-data">
<label for="files">Select CSV files</label>
<input id="files" type="file" name="files" accept=".csv,text/csv" multiple required>
<button type="submit">Process CSVs &amp; Download Excel</button></form>
<p><strong>Import Status</strong> worksheet in the download lists the result for
<strong>every</strong> uploaded CSV, including skipped files and errors.</p>
<p>Processing is temporary: keep the downloaded workbook after each batch.
The source workbook is reset on every new upload.</p></main></body></html>"""

@app.get("/")
def home():
    return render_template_string(PAGE)

@app.get("/health")
def health():
    return {"status": "ok", "app": "RideTracker"}

@app.post("/process")
def process_csvs():
    uploads = [item for item in request.files.getlist("files")
               if item and item.filename and item.filename.lower().endswith(".csv")]
    if not uploads:
        return "Please select at least one CSV file.", 400
    if not SOURCE_WORKBOOK.is_file():
        return "Daily_tracker.xlsx is missing from the deployed repository.", 500

    work_dir = Path(tempfile.mkdtemp(prefix="ridetracker_"))
    workbook_copy = work_dir / "Daily_tracker.xlsx"
    shutil.copy2(SOURCE_WORKBOOK, workbook_copy)
    results = []
    for index, uploaded in enumerate(uploads):
        safe_name = secure_filename(uploaded.filename) or f"upload_{index}.csv"
        csv_path = work_dir / f"{index}_{safe_name}"
        try:
            uploaded.save(csv_path)
            result = sync_one(csv_path, workbook_copy)
            status = "IMPORTED" if result.startswith("IMPORTED") else "SKIPPED"
            results.append((uploaded.filename, status, result))
        except Exception as exc:
            results.append((uploaded.filename, "ERROR", str(exc)))

    workbook = load_workbook(workbook_copy)
    if "Import Status" in workbook.sheetnames:
        del workbook["Import Status"]
    status_sheet = workbook.create_sheet("Import Status")
    status_sheet.append(["CSV file", "Result", "Details"])
    for row in results:
        status_sheet.append(row)
    status_sheet.column_dimensions["A"].width = 42
    status_sheet.column_dimensions["B"].width = 16
    status_sheet.column_dimensions["C"].width = 110
    workbook.properties.title = "RideTracker Updated Daily Tracker"
    output_path = work_dir / "RideTracker_Updated.xlsx"
    workbook.save(output_path)
    response = send_file(output_path, as_attachment=True,
                         download_name="RideTracker_Updated.xlsx",
                         mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    response.call_on_close(lambda: shutil.rmtree(work_dir, ignore_errors=True))
    return response

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", "10000")))
