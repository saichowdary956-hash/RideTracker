#!/usr/bin/env python3
"""RideTracker CSV importer.

Imports exactly one Excel row per uploaded CSV. Reads the Data Logger's actual
wide CSV layout (Weather/value, Road Type/value, etc.) and preserves duration
strings exactly as exported, e.g. "00:00:00" and "00:30:20".
"""
from __future__ import annotations

import csv
import re
from datetime import datetime
from pathlib import Path
from typing import Any
from openpyxl import load_workbook

# CSV condition label -> exact DailyTracker header
CONDITION_MAP = {
    "weather": {
        "sunny": "Sunny", "low sun": "Low Sun", "cloudy": "Cloudy",
        "rain": "Rain", "fog": "Fog", "snow": "Snow",
    },
    "road type": {
        "city": "City (intense traffic)", "country": "Country",
        "highway": "Highway", "construction": "Construction Site",
        "construction site": "Construction Site", "tunnel": "Tunnel",
    },
    "lighting": {
        "day": "Day", "dawn": "Dawn", "dusk": "Dusk",
        "lit night": "Lit Night", "dark night": "Dark Night",
    },
    "traffic": {"flow": "Flow", "jam": "Jam"},
    "speed": {
        "3-18mph": "03_18 mph", "3-18 mph": "03_18 mph",
        "19-37mph": "18_37 mph", "19-37 mph": "18_37 mph",
        "38-55mph": "37_55 mph", "38-55 mph": "37_55 mph",
        "56-80mph": "55_80 mph", "56-80 mph": "55_80 mph",
        "81-155mph": "81_155 mph", "81-155 mph": "81_155 mph",
    },
}

META_ALIASES = {
    "driver": ["driver"],
    "annotator": ["annotator"],
    "date": ["date"],
    "rsu_start_date": ["rsu startdate", "rsu start date"],
    "rsu_no": ["rsu no", "rsu number"],
    "rsu_storage": ["rsu storage", "rsu storage %"],
    "drive_id": ["drive id", "driveid"],
    "route": ["route no", "route number", "route"],
    "session_start": ["session starttime", "session start time"],
    "session_end": ["session endtime", "session end time"],
    "session_total": ["overall sessiontime", "overall session time", "session time"],
    "comments": ["comments", "comment"],
}

# CSV metadata -> DailyTracker column header
META_TO_EXCEL = {
    "driver": "Driver",
    "annotator": "Annotator",
    "date": "Date",
    "rsu_start_date": "RSU Start Date",
    "rsu_no": "RSU Number",
    "rsu_storage": "RSU Storage %",
    "drive_id": "Drive ID",
    "route": "Route",
    "session_start": "Drive Cycle Start Time",
    "session_end": "Drive Cycle End Time",
    "session_total": "Drive cycle minutes",
    "comments": "Comments",
}

def norm(value: Any) -> str:
    return re.sub(r"\s+", " ", str(value or "").strip().lower().replace("_", " "))

def parse_date(value: str):
    value = (value or "").strip()
    for fmt in ("%m/%d/%Y", "%m/%d/%y", "%Y-%m-%d"):
        try:
            return datetime.strptime(value, fmt).date()
        except ValueError:
            pass
    return value or None

def parse_csv(path: Path) -> dict[str, Any]:
    with path.open("r", encoding="utf-8-sig", newline="") as f:
        rows = list(csv.reader(f))
    if not rows:
        raise ValueError("CSV file is empty.")

    aliases = {alias: key for key, names in META_ALIASES.items() for alias in names}
    meta: dict[str, str] = {}
    category_values: dict[str, str] = {}

    for row in rows:
        if not row:
            continue
        key = norm(row[0]).rstrip(":")
        if key in aliases and len(row) > 1:
            meta[aliases[key]] = row[1].strip()

    # The Data Logger CSV uses a wide table. Category names are in columns
    # 1, 3, 5, 7, 9 and their exact duration strings are in the next cells.
    category_row = None
    for i, row in enumerate(rows):
        normalized = [norm(cell) for cell in row]
        if any(x in ("weather", "road type", "lighting", "traffic", "speed") for x in normalized):
            category_row = i
            break

    if category_row is not None:
        header = rows[category_row]
        group_cols = []
        for idx, cell in enumerate(header):
            label = norm(cell)
            if label in CONDITION_MAP:
                group_cols.append((label, idx))
        for row in rows[category_row + 1:]:
            for category, idx in group_cols:
                if idx >= len(row):
                    continue
                condition = norm(row[idx])
                target = CONDITION_MAP[category].get(condition)
                if target:
                    raw_duration = row[idx + 1].strip() if idx + 1 < len(row) else ""
                    # Preserve exactly what the CSV contains; do not convert
                    # to Excel fractions or normalize leading zeros.
                    category_values[target] = raw_duration if raw_duration != "" else None

    # The upload can still create a row when metadata fields are missing.
    # Reject only a truly empty/non-Data-Logger CSV with no usable data.
    usable = any(v.strip() for v in meta.values()) or bool(category_values)
    if not usable:
        raise ValueError("No recognizable Data Logger fields were found.")

    result: dict[str, Any] = dict(meta)
    result["date"] = parse_date(meta.get("date", ""))
    result["rsu_start_date"] = parse_date(meta.get("rsu_start_date", ""))
    result["category_values"] = category_values
    result["source_file"] = path.name
    return result

def _first_empty_row(ws, total_row: int | None) -> int:
    end = total_row if total_row else ws.max_row + 1
    for r in range(2, end):
        if all(ws.cell(r, c).value is None for c in range(1, ws.max_column + 1)):
            return r
    if total_row:
        ws.insert_rows(total_row, 1)
        return total_row
    return max(2, ws.max_row + 1)

def sync_one(csv_path: Path, workbook_path: Path,
             sheet_name: str = "DailyTracker") -> str:
    report = parse_csv(csv_path)
    wb = load_workbook(workbook_path)
    if sheet_name not in wb.sheetnames:
        raise ValueError(f"Worksheet '{sheet_name}' not found.")
    ws = wb[sheet_name]
    headers = {
        str(c.value).strip(): c.column
        for c in ws[1] if c.value is not None
    }

    total_row = next(
        (r for r in range(2, ws.max_row + 1)
         if str(ws.cell(r, 1).value or "").strip().upper() == "TOTAL"),
        None,
    )
    target_row = _first_empty_row(ws, total_row)

    # Map every available metadata field. Missing values are left blank.
    for source_key, excel_header in META_TO_EXCEL.items():
        col = headers.get(excel_header)
        if not col:
            continue
        value = report.get(source_key)
        if source_key == "rsu_storage" and value:
            value = value.strip()
            # Preserve the user's CSV value including percent sign as text.
        if value == "":
            value = None
        ws.cell(target_row, col).value = value

    # Import all category values, including zeros, as exact text strings.
    for excel_header, raw_duration in report["category_values"].items():
        col = headers.get(excel_header)
        if col:
            ws.cell(target_row, col).value = raw_duration

    # Calendar week can be derived only when a valid date was supplied.
    date_value = report.get("date")
    if date_value and hasattr(date_value, "isocalendar") and headers.get("Calendar Week"):
        ws.cell(target_row, headers["Calendar Week"]).value = date_value.isocalendar().week

    # Do not fabricate values for Day, Vehicle, Drive Cycle hh:mm, or other
    # fields absent from the CSV. They remain blank for manual completion.
    wb.save(workbook_path)
    drive_id = report.get("drive_id") or "(Drive ID missing)"
    return f"IMPORTED | {csv_path.name} | Drive ID: {drive_id} | Excel row: {target_row}"























































































































          
          
