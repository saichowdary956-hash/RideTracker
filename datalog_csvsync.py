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
