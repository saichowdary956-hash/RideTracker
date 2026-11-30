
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


# =====================================================
# FRONT END
# =====================================================

PAGE = """<!doctype html>
<html lang="en">

<head>

<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">

<title>RideReport Tracker</title>

<style>

* {
    box-sizing: border-box;
}

body {
    margin: 0;
    min-height: 100vh;
    padding: 20px;
    background: #f4f6fa;
    color: #172033;
    font-family: Arial, sans-serif;

    display: flex;
    align-items: center;
    justify-content: center;
}

main {
    width: 100%;
    max-width: 460px;
}

.panel {
    background: white;
    border: 1px solid #e7ebf2;
    border-radius: 18px;
    padding: 36px 30px;

    box-shadow: 0 12px 36px rgba(20,35,60,.08);

    text-align: center;
}

h1 {
    margin: 0 0 30px;
    font-size: 28px;
    font-weight: 700;
    color: #172033;
}

.upload {
    display: block;
    padding: 20px;

    border: 1.5px dashed #aebbd0;
    border-radius: 10px;

    background: #f8faff;
    color: #24436e;

    font-size: 16px;
    font-weight: bold;

    cursor: pointer;
}

.upload:hover {
    background: #f0f5ff;
    border-color: #175cd3;
}

.upload input {
    display: none;
}

button {
    width: 100%;
    margin-top: 18px;
    padding: 16px;

    border: 0;
    border-radius: 10px;

    background: #175cd3;
    color: white;

    font-size: 16px;
    font-weight: bold;

    cursor: pointer;
}

button:hover {
    background: #124eaf;
}

button:disabled {
    background: #8798b3;
    cursor: not-allowed;
}

@media(max-width:520px) {

    body {
        padding: 16px;
    }

    .panel {
        padding: 28px 20px;
    }

}

</style>

</head>

<body>

<main>

<section class="panel">

<h1>RideReport Tracker</h1>

<form
    id="upload-form"
    method="post"
    action="/process"
    enctype="multipart/form-data"
>

<label class="upload" for="files">

<span id="upload-label">＋ Upload CSV</span>

<input
    id="files"
    type="file"
    name="files"
    accept=".csv,text/csv"
    multiple
    required
>

</label>

<button type="submit" id="submit-button">

Export &amp; Download Excel

</button>

</form>

</section>

</main>


<script>

const form = document.getElementById("upload-form");

const fileInput = document.getElementById("files");

const uploadLabel = document.getElementById("upload-label");

const submitButton = document.getElementById("submit-button");

let isProcessing = false;


// =====================================================
// CSV FILE SELECTION
// =====================================================

fileInput.addEventListener("change", function() {

    const count = this.files.length;

    if (count === 1) {

        uploadLabel.textContent = this.files[0].name;

    }
    else if (count > 1) {

        uploadLabel.textContent = count + " CSV files selected";

    }
    else {

        uploadLabel.textContent = "＋ Upload CSV";

    }

});


// =====================================================
// PROCESSING BUTTON
// =====================================================

form.addEventListener("submit", function(event) {

    if (isProcessing) {

        event.preventDefault();

        return;

    }

    if (!fileInput.files.length) {

        event.preventDefault();

        return;

    }

    isProcessing = true;

    submitButton.disabled = true;

    submitButton.textContent = "Processing...";

});


// =====================================================
// RESET BUTTON WHEN USER RETURNS TO PAGE
// =====================================================

function resetInterface() {

    isProcessing = false;

    submitButton.disabled = false;

    submitButton.textContent = "Export & Download Excel";

    fileInput.value = "";

    uploadLabel.textContent = "＋ Upload CSV";

}

window.addEventListener("pageshow", function() {

    resetInterface();

});

</script>

</body>

</html>
"""


# =====================================================
# HOME PAGE
# =====================================================

@app.get("/")
def home():

    return render_template_string(PAGE)


# =====================================================
# HEALTH CHECK
# =====================================================

@app.get("/health")
def health():

    return {
        "status": "ok",
        "app": "RideTracker"
    }


# =====================================================
# CSV PROCESSING AND EXCEL EXPORT
# =====================================================

@app.post("/process")
def process_csvs():

    uploads = [

        item for item in request.files.getlist("files")

        if item
        and item.filename
        and item.filename.lower().endswith(".csv")

    ]

    if not uploads:

        return "Please select at least one CSV file.", 400


    if not SOURCE_WORKBOOK.is_file():

        return "Daily_tracker.xlsx is missing from the deployed repository.", 500


    # =================================================
    # CREATE TEMPORARY WORKBOOK
    # =================================================

    work_dir = Path(tempfile.mkdtemp(prefix="ridetracker_"))

    workbook_copy = work_dir / "Daily_tracker.xlsx"

    shutil.copy2(SOURCE_WORKBOOK, workbook_copy)


    # =================================================
    # REMOVE INSTRUCTIONS SHEETS
    # =================================================

    wb = load_workbook(workbook_copy)

    for sheet_name in list(wb.sheetnames):

        if sheet_name.strip().lower() in (
            "instructions",
            "instruction"
        ):

            del wb[sheet_name]

    wb.save(workbook_copy)


    # =================================================
    # PROCESS CSV FILES
    # =================================================

    results = []

    imported = 0

    for index, uploaded in enumerate(uploads):

        safe_name = (

            secure_filename(uploaded.filename)

            or f"upload_{index + 1}.csv"

        )

        csv_path = work_dir / f"{index:04d}_{safe_name}"

        uploaded.save(csv_path)

        try:

            message = sync_one(csv_path, workbook_copy)

            results.append(
                (safe_name, "IMPORTED", message)
            )

            imported += 1

        except Exception as exc:

            results.append(
                (safe_name, "FAILED", str(exc))
            )


    # =================================================
    # HANDLE PROCESSING ERRORS
    # =================================================

    if imported == 0:

        shutil.rmtree(work_dir, ignore_errors=True)

        lines = "<br>".join(

            f"{name}: {status} - {detail}"

            for name, status, detail in results

        )

        return (

            f"<h2>No files were imported</h2>"

            f"<p>{lines}</p>"

            f"<p><a href='/'>Back</a></p>"

        ), 400


    # =================================================
    # CREATE IMPORT STATUS SHEET
    # =================================================

    wb = load_workbook(workbook_copy)

    if "Import Status" in wb.sheetnames:

        del wb["Import Status"]


    report_ws = wb.create_sheet("Import Status")

    report_ws.append([

        "File Name",

        "Status",

        "Details"

    ])


    for name, status, detail in results:

        report_ws.append([

            name,

            status,

            detail

        ])


    report_ws.freeze_panes = "A2"

    report_ws.auto_filter.ref = report_ws.dimensions


    # =================================================
    # FORMAT IMPORT STATUS SHEET
    # =================================================

    for cell in report_ws[1]:

        cell.font = Font(

            bold=True,

            color="FFFFFF"

        )

        cell.fill = PatternFill(

            "solid",

            fgColor="175CD3"

        )

        cell.alignment = Alignment(

            horizontal="center"

        )


    report_ws.column_dimensions["A"].width = 42

    report_ws.column_dimensions["B"].width = 14

    report_ws.column_dimensions["C"].width = 90


    for row in report_ws.iter_rows(min_row=2):

        for cell in row:

            cell.alignment = Alignment(

                vertical="top",

                wrap_text=True

            )


    # =================================================
    # SAVE EXCEL WORKBOOK
    # =================================================

    output_path = work_dir / "RideTracker_Updated.xlsx"

    wb.save(output_path)


    # =================================================
    # SEND EXCEL DOWNLOAD
    # =================================================

    response = send_file(

        output_path,

        as_attachment=True,

        download_name="RideTracker_Updated.xlsx",

        mimetype=(
            "application/vnd.openxmlformats-officedocument."
            "spreadsheetml.sheet"
        )

    )


    response.call_on_close(

        lambda: shutil.rmtree(

            work_dir,

            ignore_errors=True

        )

    )


    return response


# =====================================================
# RUN APPLICATION
# =====================================================

if __name__ == "__main__":

    app.run(

        host="0.0.0.0",

        port=int(os.environ.get("PORT", "10000"))

    )
