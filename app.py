import os
import shutil
import tempfile
from pathlib import Path

from flask import Flask, request, send_file, render_template_string
from werkzeug.utils import secure_filename
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment

from datalog_csvsync import sync_one

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 100 * 1024 * 1024

BASE_DIR = Path(__file__).resolve().parent
SOURCE_WORKBOOK = BASE_DIR / "Daily_tracker.xlsx"

PAGE = """<!doctype html>
<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<title>RideTracker | CSV to Excel</title>
<style>
body{margin:0;padding:24px;background:#f3f5f8;color:#172033;font-family:Arial,sans-serif}
main{max-width:760px;margin:36px auto}.panel{background:#fff;border-radius:14px;padding:28px;box-shadow:0 5px 22px #15233b14}
h1{margin-top:0}p{color:#586579;line-height:1.55}input{display:block;width:100%;margin:22px 0}
button{border:0;border-radius:8px;padding:13px 20px;background:#175cd3;color:#fff;font-size:16px;cursor:pointer}
.note{margin-top:22px;padding:13px;border-radius:8px;background:#fff8e6;color:#604b1d;font-size:13px;line-height:1.5}
</style></head><body><main><section class="panel">
<h1>RideTracker</h1>
<p>Select as many Data Logger CSV files as you need. Each valid CSV creates exactly one row in Excel.</p>
<form method="post" action="/process" enctype="multipart/form-data">
<label for="files"><strong>Select CSV files</strong></label>
<input id="files" type="file" name="files" accept=".csv,text/csv" multiple required>
<button type="submit">Process CSVs &amp; Download Excel</button></form>
<div class="note"><strong>Important:</strong> Category durations are copied as exact text from the CSV, including 00:00:00. Fields absent from a CSV remain blank for manual entry. Download and retain each updated workbook; the free service uses temporary storage.</div>
</section></main></body></html>"""

@app.get("/")
def home():
    return render_template_string(PAGE)

@app.get("/health")
def health():
    return {"status": "ok", "app": "RideTracker"}

@app.post("/process")
def process_csvs():
    uploads = [
        item for item in request.files.getlist("files")
      if item and item.filename and item.filename.lower().endswith(".csv")
    ]
    if not uploads:
        return "Please select at least one CSV file.", 400
    if not SOURCE_WORKBOOK.is_file():
        return "Daily_tracker.xlsx is missing from the deployed repository.", 500

    work_dir = Path(tempfile.mkdtemp(prefix="ridetracker_"))
    workbook_copy = work_dir / "Daily_tracker.xlsx"
    shutil.copy2(SOURCE_WORKBOOK, workbook_copy)

    results = []
    imported = 0
    for index, uploaded in enumerate(uploads):
        safe_name = secure_filename(uploaded.filename) or f"upload_{index + 1}.csv"
        csv_path = work_dir / f"{index:04d}_{safe_name}"
        uploaded.save(csv_path)
        try:
            message = sync_one(csv_path, workbook_copy)
            results.append((safe_name, "IMPORTED", message))
            imported += 1
        except Exception as exc:
            results.append((safe_name, "FAILED", str(exc)))

    # Always return a workbook if at least one file was imported. The report
    # sheet records every selected file so partial failures are never hidden.
    if imported == 0:
        shutil.rmtree(work_dir, ignore_errors=True)
        lines = "<br>".join(
            f"{name}: {status} - {detail}" for name, status, detail in results
        )
        return f"<h2>No files were imported</h2><p>{lines}</p><p><a href='/'>Back</a></p>", 400

    wb = load_workbook(workbook_copy)
    if "Import Status" in wb.sheetnames:
        del wb["Import Status"]
    report_ws = wb.create_sheet("Import Status")
    report_ws.append(["File Name", "Status", "Details"])
    for name, status, detail in results:
        report_ws.append([name, status, detail])
    report_ws.freeze_panes = "A2"
  report_ws.auto_filter.ref = report_ws.dimensions
    for cell in report_ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="175CD3")
        cell.alignment = Alignment(horizontal="center")
    report_ws.column_dimensions["A"].width = 42
    report_ws.column_dimensions["B"].width = 14
    report_ws.column_dimensions["C"].width = 90
    for row in report_ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)

    output_path = work_dir / "RideTracker_Updated.xlsx"
    wb.save(output_path)
    response = send_file(
        output_path, as_attachment=True, download_name="RideTracker_Updated.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
    response.call_on_close(lambda: shutil.rmtree(work_dir, ignore_errors=True))
    return response

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", "10000")))








































































        
