#!/usr/bin/env python3
"""Import available Data Logger CSV fields into the DailyTracker Excel sheet.

Missing CSV metadata or category sections are allowed and remain blank in Excel.
If Drive ID is present, it is used for duplicate detection. Without Drive ID,
the row is still imported, but duplicate detection cannot be guaranteed.
"""
from __future__ import annotations

import argparse
import csv
import re
import shutil
import time
from datetime import datetime
from pathlib import Path
from typing import Any

from openpyxl import load_workbook

CATEGORY_COLUMNS = {
    "Weather": {
        "Sunny": "Sunny", "Low Sun": "Low Sun", "Cloudy": "Cloudy",
        "Rain": "Rain", "Fog": "Fog", "Snow": "Snow",
    },
    "Roadtype": {
        "City": "City (intense traffic)", "Country": "Country",
        "Highway": "Highway", "Construction site": "Construction Site",
        "Tunnel": "Tunnel",
    },
    "Lighting": {
        "Day": "Day", "Dawn": "Dawn", "Dusk": "Dusk",
        "Lit Night": "Lit Night", "Dark Night": "Dark Night",
    },
    "Traffic": {"Flow": "Flow", "Jam": "Jam"},
    "Speed": {
        "3-18mph": "03_18 mph", "19-37mph": "18_37 mph",
        "38-55mph": "37_55 mph", "56-80mph": "55_80 mph",
        "81-155mph": "81_155 mph",
    },
}
CATEGORY_ORDER = ["Weather", "Roadtype", "Lighting", "Traffic", "Speed"]



def normalize(value):
    return re.sub(r"[^a-z0-9]+", "", str(value or "").lower())


CATEGORY_ALIASES = {
    "weather": "Weather", "roadtype": "Roadtype", "road": "Roadtype",
    "lighting": "Lighting", "traffic": "Traffic", "speed": "Speed",
}
CATEGORY_LOOKUP = {
    group: {normalize(source): dest for source, dest in columns.items()}
    for group, columns in CATEGORY_COLUMNS.items()
}
# Common Data Logger naming variants.
CATEGORY_LOOKUP["Roadtype"].update({
    "construction": "Construction Site", "constructionzone": "Construction Site",
    "cityintensetraffic": "City (intense traffic)",
})
CATEGORY_LOOKUP["Speed"].update({
    "318": "03_18 mph", "1837": "18_37 mph", "3755": "37_55 mph",
    "5580": "55_80 mph", "80155": "81_155 mph",
})


def parse_duration(value):
    """Return Excel day fraction; None for absent/unparseable values."""
    value = str(value or "").strip()
    if not value:
        return None
    parts = value.split(":")
    if len(parts) == 3 and all(p.isdigit() for p in parts):
        h, m, sec = map(int, parts)
        if m < 60 and sec < 60:
            return (h * 3600 + m * 60 + sec) / 86400
    if len(parts) == 2 and all(p.isdigit() for p in parts):
        m, sec = map(int, parts)
        if sec < 60:
            return (m * 60 + sec) / 86400
    return None

def duration_to_excel(value: str) -> float:
    """Convert HH:MM:SS or H:MM:SS to an Excel day fraction."""
    value = (value or "").strip()
    match = re.fullmatch(r"(\d+):([0-5]?\d):([0-5]?\d)", value)
    if not match:
        return 0.0
    hours, minutes, seconds = map(int, match.groups())
    return (hours * 3600 + minutes * 60 + seconds) / 86400


def read_csv_report(path: Path) -> dict[str, Any]:
    with path.open("r", encoding="utf-8-sig", newline="") as f:
        rows = list(csv.reader(f))

    metadata: dict[str, str] = {}
    for row in rows:
        if len(row) >= 2:
            key = row[0].strip().rstrip(":").lower()
            if key in {
                "driver", "annotator", "date", "vehicle", "rsu no",
                "rsu storage", "drive id", "overall session time", "comments",
            }:
                metadata[key] = row[1].strip()

    # Drive ID is optional. A row without one can still be imported.
    drive_id = metadata.get("drive id", "").strip()

    # Data Logger CSV layout: each category occupies three cells:
    # category header, condition name, elapsed duration. The export also
    # prefixes each row with an empty cell, so offsets must be inferred.
    # Accept category headings anywhere in the header row.
    header_idx = next((i for i, row in enumerate(rows)
                       if any(normalize(cell) in CATEGORY_ALIASES
                              for cell in row)), None)
    category_positions = {}
    if header_idx is not None:
        for idx, cell in enumerate(rows[header_idx]):
            group = CATEGORY_ALIASES.get(normalize(cell))
            if group:
                category_positions[group] = idx

    durations = {}
    if header_idx is not None:
        for row in rows[header_idx + 1:]:
            for group, pos in category_positions.items():
                # Most exports have a blank/category marker in pos, then
                # condition at pos+1 and duration at pos+2. Some exports
                # place the condition directly in pos instead.
                options = ((pos + 1, pos + 2), (pos, pos + 1))
                for condition_idx, duration_idx in options:
                    if duration_idx >= len(row):
                        continue
                    target = CATEGORY_LOOKUP[group].get(normalize(row[condition_idx]))
                    if not target or not row[duration_idx].strip():
                        continue
                    elapsed = parse_duration(row[duration_idx])
                    if elapsed is not None:
                        durations[target] = durations.get(target, 0) + elapsed
                    break

    raw_date = metadata.get("date", "")
    parsed_date = None
    for fmt in ("%Y-%m-%d", "%m/%d/%Y", "%m/%d/%y"):
        try:
            parsed_date = datetime.strptime(raw_date, fmt).date()
            break
        except ValueError:
            pass

    report = {
        "driver": metadata.get("driver", ""),
        "annotator": metadata.get("annotator", ""),
        "date": parsed_date,
        "vehicle": metadata.get("vehicle", ""),
        "rsu_no": metadata.get("rsu no", ""),
        "rsu_storage": metadata.get("rsu storage", "").replace("%", "").strip(),
        "drive_id": drive_id,
        "session_time": parse_duration(metadata.get("overall session time", "")),
        "comments": metadata.get("comments", ""),
        "durations": durations,
        "source_file": path.name,
    }

    # Avoid inserting a completely empty row if the file has no usable data.
    has_metadata = any(
        str(report[key]).strip()
        for key in ("driver", "annotator", "vehicle", "rsu_no",
                    "rsu_storage", "drive_id", "comments")
    )
    has_data = (
        has_metadata or report["date"] is not None
        or report["session_time"] is not None or bool(durations)
    )
    if not has_data:
        raise ValueError(
            f"No usable fields found in {path.name}. "
            "The CSV was not imported."
        )
    return report


def sync_one(csv_path: Path, workbook_path: Path,
             sheet_name: str = "DailyTracker") -> str:
    report = read_csv_report(csv_path)
    wb = load_workbook(workbook_path)
    if sheet_name not in wb.sheetnames:
        raise ValueError(f"Worksheet '{sheet_name}' not found.")
    ws = wb[sheet_name]

    headers = {
        str(c.value).strip(): c.column
        for c in ws[1] if c.value is not None
    }
    required = ["Driver", "Annotator", "Date", "Vehicle", "Drive ID"]
    missing = [h for h in required if h not in headers]
    if missing:
        raise ValueError(
            f"Workbook is missing required columns: {', '.join(missing)}"
        )

    drive_col = headers["Drive ID"]
    if report["drive_id"]:
        for r in range(2, ws.max_row + 1):
            existing = ws.cell(r, drive_col).value
            if existing is not None and str(existing).strip() == report["drive_id"]:
                return (
                    f"SKIPPED duplicate Drive ID {report['drive_id']} "
                    f"(existing row {r}); manual values untouched."
                )

    # Insert before TOTAL if present; otherwise append.
    total_row = None
    for r in range(2, ws.max_row + 1):
        if str(ws.cell(r, 1).value or "").strip().upper() == "TOTAL":
            total_row = r
            break
    target_row = total_row if total_row else ws.max_row + 1
    if total_row:
        ws.insert_rows(total_row, 1)

    def put(header_name: str, value: Any):
        col = headers.get(header_name)
        if col:
            ws.cell(target_row, col).value = value

    # Present source values are mapped to matching Excel headers.
    # Missing values are deliberately written as blank cells.
    put("Driver", report["driver"] or None)
    put("Annotator", report["annotator"] or None)
    put("Date", report["date"])
    put("Vehicle", report["vehicle"] or None)
    put("Drive ID", report["drive_id"] or None)
    put("RSU Number", report["rsu_no"] or None)
    try:
        storage_value = float(report["rsu_storage"]) if report["rsu_storage"] else None
    except ValueError:
        storage_value = report["rsu_storage"] or None
    put("RSU Storage %", storage_value)
    put("Drive cycle minutes", report["session_time"])
    put("Comments", report["comments"] or None)

    for col_name, seconds_as_days in report["durations"].items():
        put(col_name, seconds_as_days)

    # Route/day/location/start/end fields remain available for manual entry.
    for name in ("Date", "RSU Start Date"):
        col = headers.get(name)
        if col and ws.cell(target_row, col).value:
            ws.cell(target_row, col).number_format = "m/d/yyyy"
    for name in list(report["durations"].keys()) + ["Drive cycle minutes"]:
        col = headers.get(name)
        if col:
            ws.cell(target_row, col).number_format = "[h]:mm:ss"

    # Sort records chronologically; keep TOTAL at the bottom.
    data_end = target_row if total_row else ws.max_row
    if data_end >= 2:
        data_rows = []
        for r in range(2, data_end + 1):
            values = [
                ws.cell(r, c).value
                for c in range(1, ws.max_column + 1)
            ]
            if str(values[0] or "").strip().upper() == "TOTAL":
                continue
            d = values[headers["Date"] - 1]
            drive_value = values[headers["Drive ID"] - 1]
            sort_key = (
                d is None,
                d.isoformat() if hasattr(d, "isoformat") else str(d or ""),
                str(drive_value or ""),
            )
            data_rows.append((sort_key, values))
        data_rows.sort(key=lambda item: item[0])
        for idx, (_, values) in enumerate(data_rows, start=2):
            for c, value in enumerate(values, start=1):
                ws.cell(idx, c).value = value

    # Rebuild TOTAL formulas if the workbook has a TOTAL row.
    total_row_now = None
    for r in range(2, ws.max_row + 1):
        if str(ws.cell(r, 1).value or "").strip().upper() == "TOTAL":
            total_row_now = r
            break
    if total_row_now:
        for c in range(17, min(41, ws.max_column + 1)):
            letter = ws.cell(1, c).column_letter
            ws.cell(total_row_now, c).value = (
                f"=SUM({letter}2:{letter}{total_row_now - 1})"
            )
            ws.cell(total_row_now, c).number_format = "[h]:mm:ss"

    wb.save(workbook_path)
    drive_label = report["drive_id"] or "Drive ID missing"
    return (
        f"IMPORTED {drive_label} from {csv_path.name} into row {target_row}; "
        "missing CSV fields were left blank."
    )


def wait_until_stable(path: Path, checks: int = 3,
                      delay: float = 1.0) -> bool:
    previous = -1
    stable = 0
    for _ in range(checks * 4):
        try:
            current = path.stat().st_size
        except FileNotFoundError:
            return False
        if current > 0 and current == previous:
            stable += 1
            if stable >= checks:
                return True
        else:
            stable = 0
        previous = current
        time.sleep(delay)
    return False


def main():
    parser = argparse.ArgumentParser(
        description="Automatically import Data Logger CSV exports into Excel."
    )
    parser.add_argument("--watch", required=True,
                        help="Folder where Data Logger CSV files are downloaded.")
    parser.add_argument("--workbook", required=True,
                        help="Path to the Daily Tracker workbook.")
    parser.add_argument("--processed", default="Processed_DataLogger_CSV",
                        help="Archive folder for successfully imported CSVs.")
    parser.add_argument("--once", action="store_true",
                        help="Process existing CSVs once, then exit.")
    args = parser.parse_args()

    watch_dir = Path(args.watch).expanduser().resolve()
    workbook = Path(args.workbook).expanduser().resolve()
    archive = watch_dir / args.processed
    watch_dir.mkdir(parents=True, exist_ok=True)
    archive.mkdir(parents=True, exist_ok=True)

    if not workbook.exists():
        raise SystemExit(f"Workbook not found: {workbook}")

    print(f"Watching: {watch_dir}")
    print(f"Workbook: {workbook}")
    print("Close the workbook in Excel while importing, or save a copy first.")
    seen: set[str] = set()

    while True:
        for csv_path in sorted(watch_dir.glob("*.csv")):
            if csv_path.parent == archive or csv_path.name in seen:
                continue
            if not wait_until_stable(csv_path):
                continue
            try:
                result = sync_one(csv_path, workbook)
                print(result)
                if result.startswith("IMPORTED") or result.startswith("SKIPPED"):
                    destination = archive / csv_path.name
                    if destination.exists():
                        destination = archive / (
                            f"{csv_path.stem}_{int(time.time())}{csv_path.suffix}"
                        )
                    shutil.move(str(csv_path), str(destination))
                seen.add(csv_path.name)
            except PermissionError:
                print(f"Workbook/file is locked. Close Excel and retry: {csv_path.name}")
            except Exception as exc:
                print(f"ERROR processing {csv_path.name}: {exc}")
        if args.once:
            break
        time.sleep(3)


if __name__ == "__main__":
    main()
