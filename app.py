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

PAGE = """<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>RideTracker | CSV to Excel</title>
  <style>
    * { box-sizing: border-box; }
    body { margin: 0; padding: 24px; background: #f3f5f8; color: #172033; font-family: Arial, sans-serif; }
    main { max-width: 760px; margin: 36px auto; }
    .panel { background: #fff; border-radius: 14px; padding: 28px; box-shadow: 0 5px 22px rgba(21,35,59,.08); }
    h1 { margin-top: 0; }
    p { color: #586579; line-height: 1.55; }
    input { display: block; width: 100%; margin: 22px 0; }
    button { border: 0; border-radius: 8px; padding: 13px 20px; background: #175cd3; color: #fff; font-size: 16px; cursor: pointer; }
    .note { margin-top: 22px; padding: 13px; border-radius: 8px; background: #fff8e6; color: #604b1d; font-size: 13px; line-height: 1.5; }
  </style>
</head>
<body>
<main><section class="panel">
  <h1>RideTracker</h1>
  <p>Upload one or more Data Logger CSV exports. RideTracker imports new Drive IDs into the Daily Tracker workbook and returns an updated Excel file.</p>
  <form method="post" action="/process" enctype="multipart/form-data">
    <label for="files"><strong>Select CSV files</strong></label>
    <input id="files" type="file" name="files" accept=".csv,text/csv" multiple required>
    <button type="submit">Process CSVs &amp; Download Excel</button>
  </form>
  <div class="note"><strong>Free test version:</strong> Processing is temporary. Download and keep the updated workbook after every batch. Existing Drive IDs are skipped to prevent duplicate imports. Do not upload confidential data unless your organization permits it.</div>
</section></main>
</body></html>"""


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

    messages = []
    for index, uploaded in enumerate(uploads):
        safe_name = secure_filename(uploaded.filename) or f"upload_{index}.csv"
        csv_path = work_dir / f"{index}_{safe_name}"
        uploaded.save(csv_path)
        try:
            messages.append(sync_one(csv_path, workbook_copy))
        except Exception as exc:
            messages.append(f"ERROR processing {safe_name}: {exc}")

    successful = any(
        message.startswith("IMPORTED") or message.startswith("SKIPPED")
        for message in messages
    )
    if not successful:
        report = "<h2>No CSV was imported</h2>" + "".join(
            f"<p>{message}</p>" for message in messages
        ) + '<p><a href="/">Back to RideTracker</a></p>'
        shutil.rmtree(work_dir, ignore_errors=True)
        return report, 400

    output_path = work_dir / "RideTracker_Updated.xlsx"
    workbook = load_workbook(workbook_copy)
    workbook.properties.title = "RideTracker Updated Daily Tracker"
    workbook.properties.subject = "CSV import report: " + " | ".join(messages)[:1500]
    workbook.save(output_path)

    response = send_file(
        output_path,
        as_attachment=True,
        download_name="RideTracker_Updated.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
    response.call_on_close(lambda: shutil.rmtree(work_dir, ignore_errors=True))
    return response


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", "10000")))
