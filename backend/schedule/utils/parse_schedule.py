"""Extract structured per-person shift assignments from the ACR schedule Excel file.

The Excel layout repeats this block for each week:

    Row: "Operations Shift Schedule"          (week header)
    Row: <start_date> "through" <end_date>    (date range)
    Row: Mon  Tues  Wed  ...                  (day names)
    Row: <date cells in cols C-I>             (col B = "Meal Periods")
    --- Owl Shift block ---
    Row: col B = "Owl Shift",   cols C-I = EOIC names
    Row: col B = meal time,     cols C-I = operator names   (repeated)
    Row: col B = "Backup",      cols C-I = backup names
    Row: col B = meal time,     cols C-I = backup names     (repeated)
    --- Day Shift block ---
    ...same pattern...
    (optional unlabeled rows with names = Staff/Matrixed)
    --- Swing Shift block ---
    ...same pattern...

This module walks the rows as a state machine and emits one dict per
person-day-shift combination.
"""

import re
from datetime import datetime, time, timedelta
from io import BytesIO

import openpyxl

# Shift start/end times in Pacific
SHIFT_TIMES = {
    "Owl":   (time(0, 0), time(8, 0)),    # same day
    "Day":   (time(8, 0), time(16, 0)),    # same day
    "Swing": (time(16, 0), time(0, 0)),    # end is next day
}

_MEAL_RE = re.compile(r"^\d{2}:\d{2}\s*-\s*\d{2}:\d{2}$")
_DATE_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")
_DAY_NAMES = {"Mon", "Tues", "Wed", "Thurs", "Fri", "Sat", "Sun"}
_SKIP_VALUES = {"Operations Shift Schedule", "through", "Meal Periods"}


def _cell_str(val):
    """Normalise a cell value to a stripped string (or empty string)."""
    if val is None:
        return ""
    if isinstance(val, datetime):
        return val.strftime("%Y-%m-%d")
    return str(val).strip()


def _is_meal_time(s):
    return bool(_MEAL_RE.match(s))


def _is_name(s):
    """Return True if s looks like a person name (not a date, day name, or header)."""
    if not s:
        return False
    if _DATE_RE.match(s):
        return False
    if s.strip() in _DAY_NAMES:
        return False
    if s in _SKIP_VALUES:
        return False
    return True


def _shift_datetimes(date_str, shift_type):
    """Return (start, end) naive datetimes for a shift on the given date."""
    dt = datetime.strptime(date_str, "%Y-%m-%d")
    start_t, end_t = SHIFT_TIMES[shift_type]
    start = dt.replace(hour=start_t.hour, minute=start_t.minute)
    if end_t == time(0, 0):
        end = (dt + timedelta(days=1)).replace(hour=0, minute=0)
    else:
        end = dt.replace(hour=end_t.hour, minute=end_t.minute)
    return start, end


def parse_assignments(file_data):
    """Parse the Excel schedule and return a list of assignment dicts.

    Each dict has keys:
        person_name, date, shift_type, role, meal_break, shift_start, shift_end

    Dates and times are ISO-format strings.  Times are naive (Pacific).
    """
    wb = openpyxl.load_workbook(filename=BytesIO(file_data), data_only=True)
    sheet = wb[wb.sheetnames[0]]

    rows = []
    for row in sheet.iter_rows(values_only=True):
        rows.append([_cell_str(c) for c in row])

    assignments = []
    dates = []           # 7 date strings for current week
    shift_type = None    # "Owl", "Day", "Swing"
    role = None          # "EOIC", "Operator", "Backup"
    meal_break = None    # current meal break time string

    i = 0
    while i < len(rows):
        row = rows[i]
        # Pad short rows
        while len(row) < 9:
            row.append("")

        col_b = row[1]
        cells = row[2:9]  # columns C through I (Mon-Sun)

        # --- Week header: detect "Operations Shift Schedule" ---
        if any(c == "Operations Shift Schedule" for c in row):
            shift_type = None
            role = None
            meal_break = None
            i += 1
            continue

        # --- Date range row (contains "through") ---
        if any(c == "through" for c in row):
            i += 1
            continue

        # --- Day name row ---
        if any(c.strip() in _DAY_NAMES for c in cells if c):
            i += 1
            continue

        # --- Week header: detect date row ---
        if col_b == "Meal Periods":
            dates = cells
            i += 1
            continue

        # --- Shift type header ---
        if col_b in ("Owl Shift", "Day Shift", "Swing Shift"):
            shift_type = col_b.replace(" Shift", "")
            role = "EOIC"
            meal_break = None
            # The EOIC names are in this same row
            for day_idx, name in enumerate(cells):
                if _is_name(name) and day_idx < len(dates) and dates[day_idx]:
                    start, end = _shift_datetimes(dates[day_idx], shift_type)
                    assignments.append({
                        "person_name": name,
                        "date": dates[day_idx],
                        "shift_type": shift_type,
                        "role": "EOIC",
                        "meal_break": None,
                        "shift_start": start.isoformat(),
                        "shift_end": end.isoformat(),
                    })
            i += 1
            continue

        # --- Backup header ---
        if col_b == "Backup" and shift_type:
            role = "Backup"
            meal_break = None
            # Backup names may be on this row
            for day_idx, name in enumerate(cells):
                if _is_name(name) and day_idx < len(dates) and dates[day_idx]:
                    start, end = _shift_datetimes(dates[day_idx], shift_type)
                    assignments.append({
                        "person_name": name,
                        "date": dates[day_idx],
                        "shift_type": shift_type,
                        "role": "Backup",
                        "meal_break": None,
                        "shift_start": start.isoformat(),
                        "shift_end": end.isoformat(),
                    })
            i += 1
            continue

        # --- Meal break time in col B ---
        if _is_meal_time(col_b) and shift_type:
            meal_break = col_b
            current_role = role if role in ("Operator", "Backup") else "Operator"
            if role == "EOIC":
                # First meal row after EOIC row transitions to Operator
                current_role = "Operator"
                role = "Operator"
            for day_idx, name in enumerate(cells):
                if _is_name(name) and day_idx < len(dates) and dates[day_idx]:
                    start, end = _shift_datetimes(dates[day_idx], shift_type)
                    assignments.append({
                        "person_name": name,
                        "date": dates[day_idx],
                        "shift_type": shift_type,
                        "role": current_role,
                        "meal_break": meal_break,
                        "shift_start": start.isoformat(),
                        "shift_end": end.isoformat(),
                    })
            i += 1
            continue

        # --- Unlabeled row with names (continuation of current role context) ---
        has_names = any(_is_name(n) for n in cells)
        if has_names and shift_type and not col_b:
            current_role = role or "Staff"
            for day_idx, name in enumerate(cells):
                if _is_name(name) and day_idx < len(dates) and dates[day_idx]:
                    start, end = _shift_datetimes(dates[day_idx], shift_type)
                    assignments.append({
                        "person_name": name,
                        "date": dates[day_idx],
                        "shift_type": shift_type,
                        "role": current_role,
                        "meal_break": meal_break,
                        "shift_start": start.isoformat(),
                        "shift_end": end.isoformat(),
                    })
            i += 1
            continue

        # --- Empty / unrecognised row: could be gap between shifts ---
        if col_b == "" and not any(_is_name(n) for n in cells):
            # Reset meal break on blank rows
            meal_break = None

        i += 1

    # Deduplicate: same person + date + shift_type keeps only one entry
    # (prefer the one with a meal_break)
    seen = {}
    for a in assignments:
        key = (a["person_name"], a["date"], a["shift_type"])
        if key not in seen or (a["meal_break"] and not seen[key]["meal_break"]):
            seen[key] = a
    return list(seen.values())


def get_person_names(file_data):
    """Return a sorted list of unique person names in the schedule."""
    assignments = parse_assignments(file_data)
    return sorted({a["person_name"] for a in assignments})
