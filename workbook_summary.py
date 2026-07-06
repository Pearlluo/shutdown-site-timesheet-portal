"""Parse an uploaded Time Confirmation Workbook and build a summary report.

The workbook layout (client template): sheets "Day 1".."Day 10", data from
row 14. Columns: A Role, B Work Center (formula), C Pers. No., D Order No.,
E Operation No., G Start Date, H Start Time (5:30 AM = DS / 5:30 PM = NS),
I Actual Work, K Notes, M WO & Op check formula.

Loaded with data_only=True so we read the values Excel cached on last save.
"""

from datetime import datetime, time as dtime
from io import BytesIO

from openpyxl import load_workbook

DATA_START_ROW = 14
MAX_ISSUES = 200

# C is pre-filled with a placeholder in every row of the client template,
# and B/F/M are formulas — none of them mean the planner typed anything.
PLACEHOLDER_NAMES = {"charlie bird"}


def _text(value):
    return str(value).strip() if value is not None else ""


def _hours(value):
    if value is None or value == "":
        return 0.0, True
    try:
        return round(float(value), 2), True
    except (TypeError, ValueError):
        return 0.0, False


def _shift(value):
    if value is None:
        return ""
    if isinstance(value, (dtime, datetime)):
        return "DS" if value.hour < 12 else "NS"
    text = str(value).strip().lower()
    if not text:
        return ""
    if "pm" in text or text.startswith("17"):
        return "NS"
    if "am" in text or text.startswith("5"):
        return "DS"
    return ""


def _date_text(value):
    if isinstance(value, datetime):
        return value.strftime("%d.%m.%Y")
    return _text(value)


def summarize_workbook(file_bytes):
    wb = load_workbook(BytesIO(file_bytes), data_only=True, read_only=True)

    days = []
    issues = []
    lines_out = []  # per-row detail so the report page can cross-filter
    role_hours = {}
    wc_hours = {}
    wo_hours = {}
    total = {"lines": 0, "hours": 0.0, "ds_hours": 0.0, "ns_hours": 0.0}

    day_sheets = [n for n in wb.sheetnames if n.lower().startswith("day")]

    def add_issue(sheet, row, problem):
        if len(issues) < MAX_ISSUES:
            issues.append({"sheet": sheet, "row": row, "problem": problem})

    for name in day_sheets:
        ws = wb[name]
        day = {"sheet": name, "date": "", "lines": 0, "hours": 0.0,
               "ds_hours": 0.0, "ns_hours": 0.0}
        people = set()
        wos = set()
        day_lines = []

        for r, row in enumerate(ws.iter_rows(min_row=DATA_START_ROW, max_col=13),
                                start=DATA_START_ROW):
            a = _text(row[0].value)   # Role
            b = row[1].value          # Work Center (cached formula result)
            c = _text(row[2].value)   # Pers. No.
            d = _text(row[3].value)   # Order No.
            e = _text(row[4].value)   # Operation No.
            g = row[6].value          # Start Date
            h = row[7].value          # Start Time
            i = row[8].value          # Actual Work
            k = _text(row[10].value)  # Notes
            m = _text(row[12].value)  # WO & Op check

            # A row counts as data only if the planner typed something
            # beyond the template's pre-filled columns.
            if not any([a, d, e, k]) and i is None:
                continue

            hours, hours_ok = _hours(i)
            shift = _shift(h)

            day["lines"] += 1
            day["hours"] = round(day["hours"] + hours, 2)
            if shift == "DS":
                day["ds_hours"] = round(day["ds_hours"] + hours, 2)
            elif shift == "NS":
                day["ns_hours"] = round(day["ns_hours"] + hours, 2)

            if not day["date"] and g is not None:
                day["date"] = _date_text(g)

            if c and c.lower() not in PLACEHOLDER_NAMES:
                people.add(c)
            if d:
                wos.add(d)
                wo_hours[d] = round(wo_hours.get(d, 0.0) + hours, 2)
            if a:
                role_hours[a] = round(role_hours.get(a, 0.0) + hours, 2)
            wc = _text(b)
            if wc:
                wc_hours[wc] = round(wc_hours.get(wc, 0.0) + hours, 2)

            day_lines.append({
                "sheet": name,
                "date": _date_text(g),
                "role": a,
                "wc": wc,
                "wo": d,
                "op": e,
                "shift": shift,
                "hours": hours,
                "person": c if c and c.lower() not in PLACEHOLDER_NAMES else "",
            })

            # data-quality checks
            if not hours_ok:
                add_issue(name, r, f"Actual Work is not a number: '{i}'")
            if hours > 0 and (not d or not e):
                add_issue(name, r, "Has hours but Order No. / Operation No. missing")
            if not a:
                add_issue(name, r, "Role missing")
            elif wc == "" and b is not None:
                add_issue(name, r, f"Role '{a}' not recognised by Work Codes (Work Center blank)")
            if not shift:
                add_issue(name, r, "Start Time (DS/NS) missing")
            if g is None:
                add_issue(name, r, "Start Date missing")
            if m and "not found" in m.lower():
                add_issue(name, r, f"WO {d} / Op {e} not found in SAP Work Orders")

        day["people"] = len(people)
        day["wos"] = len(wos)

        if day["lines"]:
            days.append(day)
            total["lines"] += day["lines"]
            total["hours"] = round(total["hours"] + day["hours"], 2)
            total["ds_hours"] = round(total["ds_hours"] + day["ds_hours"], 2)
            total["ns_hours"] = round(total["ns_hours"] + day["ns_hours"], 2)
            for line in day_lines:
                if not line["date"]:
                    line["date"] = day["date"]
            lines_out.extend(day_lines)

    wb.close()

    top_wos = sorted(wo_hours.items(), key=lambda kv: kv[1], reverse=True)[:15]

    return {
        "day_sheets_found": len(day_sheets),
        "days": days,
        "lines": lines_out,
        "wo_hours": wo_hours,
        "total": {**total, "days_with_data": len(days)},
        "work_center_hours": sorted(wc_hours.items(), key=lambda kv: kv[1], reverse=True),
        "role_hours": sorted(role_hours.items(), key=lambda kv: kv[1], reverse=True),
        "top_work_orders": top_wos,
        "issues": issues,
        "issues_truncated": len(issues) >= MAX_ISSUES,
    }
