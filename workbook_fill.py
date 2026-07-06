"""Fill the client's Time Confirmation Workbook with form submissions.

Rules:
- Data rows start at row 14 of each "Day N" sheet.
- A date whose value already appears in a Day sheet's Start Date column is
  appended to that sheet (below the existing lines); new dates take the
  first Day sheet that has no data yet.
- Only the manual columns are written (A Role, D Order No.,
  E Operation No., G Start Date, H Start Time, I Actual Work, K Notes);
  B / F / M keep the template's formulas. Column C (Pers. No.) is not
  touched: the client keeps it hidden and identifies lines by Role only.
- Roles are matched case-insensitively against the Work Codes sheet so the
  Work Center XLOOKUP resolves; unmatched roles are written as-is and
  reported back so the planner can fix them.
"""

import json
import os
import re
import zipfile
from datetime import datetime, time as dtime
from io import BytesIO

from openpyxl import load_workbook

DATA_START_ROW = 14

# OPMS position name -> client Work Codes Position. Editable JSON so new
# roles can be added without touching code.
ROLE_MAP_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "role_map.json")

# The <ext> uri Excel uses for extended (x14) data validations — the
# cross-sheet dropdowns on columns A/D/E that openpyxl drops on save.
X14_DV_EXT_RE = re.compile(
    r'<ext[^>]*uri="\{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF\}"[^>]*>.*?</ext>',
    re.S,
)

# Prefixes the extracted block may use whose declarations live on the
# original <worksheet> root and get lost when the block is moved.
_NS_URIS = {
    "x14": "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main",
    "xm": "http://schemas.microsoft.com/office/excel/2006/main",
    "xr": "http://schemas.microsoft.com/office/spreadsheetml/2014/revision",
    "xr2": "http://schemas.microsoft.com/office/spreadsheetml/2015/revision2",
}


def _ensure_namespaces(block):
    """Make an extracted <ext> block self-contained: declare on the <ext>
    tag every prefix it uses that it does not declare itself."""
    prefixes = set(re.findall(r"[<\s/]([A-Za-z][\w]*):", block))
    additions = ""
    for prefix in sorted(prefixes):
        if f"xmlns:{prefix}=" not in block and prefix in _NS_URIS:
            additions += f' xmlns:{prefix}="{_NS_URIS[prefix]}"'
    if additions:
        block = re.sub(r"<ext\b", "<ext" + additions, block, count=1)
    return block


def _norm(value):
    return re.sub(r"\s+", " ", str(value or "").strip()).lower()


def _load_role_map():
    try:
        with open(ROLE_MAP_FILE, encoding="utf-8") as f:
            return {_norm(k): v for k, v in json.load(f).items()}
    except FileNotFoundError:
        return {}
    except Exception as e:
        print("Error reading role_map.json:", e)
        return {}


def _has_value(*values):
    return any(v not in (None, "") for v in values)


def read_work_codes(file_bytes):
    """[(Position, SAP Work Centre)] from the workbook's Work Codes sheet."""
    wb = load_workbook(BytesIO(file_bytes), read_only=True, data_only=True)
    out = []
    if "Work Codes" in wb.sheetnames:
        for row in wb["Work Codes"].iter_rows(min_row=2, max_col=4):
            if row and row[0].value:
                out.append((str(row[0].value).strip(), str(row[3].value or "").strip()))
    wb.close()
    return out


def fill_workbook(file_bytes, records, role_overrides=None):
    wb = load_workbook(BytesIO(file_bytes))

    # Planner-confirmed choices for this generation take precedence over
    # the stored role_map.json.
    overrides = {_norm(k): v for k, v in (role_overrides or {}).items() if v}

    positions = {}
    if "Work Codes" in wb.sheetnames:
        for row in wb["Work Codes"].iter_rows(min_row=2, max_col=1):
            if row[0].value:
                positions[_norm(row[0].value)] = str(row[0].value).strip()

    day_sheets = sorted(
        [n for n in wb.sheetnames if re.match(r"(?i)^day \d+$", n.strip())],
        key=lambda n: int(n.split()[1]),
    )
    if not day_sheets:
        raise ValueError("No 'Day N' sheets found in the workbook.")

    # Existing content per sheet: first Start Date value + first free row.
    sheet_state = {}
    for name in day_sheets:
        ws = wb[name]
        existing_date = None
        free_row = DATA_START_ROW
        for r in range(DATA_START_ROW, ws.max_row + 1):
            if _has_value(ws.cell(r, 1).value, ws.cell(r, 4).value,
                          ws.cell(r, 9).value, ws.cell(r, 11).value):
                free_row = r + 1
                if existing_date is None and isinstance(ws.cell(r, 7).value, datetime):
                    existing_date = ws.cell(r, 7).value.date().isoformat()
        sheet_state[name] = {"date": existing_date, "free": free_row}

    date_to_sheet = {}
    for name in day_sheets:
        d = sheet_state[name]["date"]
        if d and d not in date_to_sheet:
            date_to_sheet[d] = name
    empty_sheets = [n for n in day_sheets if sheet_state[n]["date"] is None]

    dates = sorted({str(r.get("Date", "")).strip() for r in records if r.get("Date")})
    if not dates:
        raise ValueError("No dated form submissions to fill in.")

    assignments = {}
    for d in dates:
        if d in date_to_sheet:
            assignments[d] = date_to_sheet[d]
        elif empty_sheets:
            assignments[d] = empty_sheets.pop(0)
        else:
            raise ValueError(f"No empty Day sheet left for {d} — the workbook only has {len(day_sheets)} Day sheets.")

    stats = {"rows": 0, "days": len(dates), "unmapped_roles": set(),
             "sheets": {d: assignments[d] for d in dates}}
    role_map = _load_role_map()

    for d in dates:
        ws = wb[assignments[d]]
        r = sheet_state[assignments[d]]["free"]
        date_value = datetime.strptime(d, "%Y-%m-%d")

        day_records = sorted(
            [x for x in records if str(x.get("Date", "")).strip() == d],
            key=lambda x: (str(x.get("Name", "")), str(x.get("Shift", "")),
                           str(x.get("WorkOrder", ""))),
        )

        for rec in day_records:
            role = str(rec.get("Role", "")).strip()
            # role_map translates the OPMS position name to the client's
            # Work Codes wording; direct Work Codes hits pass through.
            target = overrides.get(_norm(role)) or role_map.get(_norm(role), role)
            mapped = positions.get(_norm(target))
            if role and not mapped:
                stats["unmapped_roles"].add(role)

            # Column C (Pers. No.) is deliberately not written: the client
            # keeps it hidden and does not want employee names — one line
            # per person is identified by Role only. Names stay in our
            # Azure records for internal tracking.
            ws.cell(row=r, column=1).value = mapped or target

            wo = str(rec.get("WorkOrder", "")).strip()
            op = str(rec.get("Op", "")).strip()
            if wo:
                ws.cell(row=r, column=4).value = wo
            if op:
                ws.cell(row=r, column=5).value = op

            ws.cell(row=r, column=7).value = date_value
            ws.cell(row=r, column=7).number_format = "DD.MM.YYYY"

            shift = str(rec.get("Shift", "DS")).strip().upper()
            ws.cell(row=r, column=8).value = dtime(17, 30) if shift == "NS" else dtime(5, 30)
            ws.cell(row=r, column=8).number_format = "h:mm AM/PM"

            try:
                hours = float(rec.get("Hours") or 0)
            except (TypeError, ValueError):
                hours = 0.0
            ws.cell(row=r, column=9).value = hours

            notes = str(rec.get("Description", "")).strip()
            try:
                delay = float(rec.get("DelayHours") or 0)
            except (TypeError, ValueError):
                delay = 0.0
            if delay > 0:
                reason = str(rec.get("DelayReason", "")).strip()
                delay_note = f"Delay {delay}h" + (f" - {reason}" if reason else "")
                notes = f"{notes} | {delay_note}" if notes else delay_note
            if notes:
                ws.cell(row=r, column=11).value = notes

            r += 1
            stats["rows"] += 1

    out = BytesIO()
    wb.save(out)

    restored = _restore_x14_validations(file_bytes, out.getvalue())

    stats["unmapped_roles"] = sorted(stats["unmapped_roles"])
    return BytesIO(restored), stats


def _sheet_xml_paths(zf):
    """Map sheet name -> xl/worksheets/sheetN.xml inside an xlsx zip.

    Attribute order differs between Excel and openpyxl output (and openpyxl
    writes absolute /xl/... targets), so parse attributes individually.
    """
    workbook = zf.read("xl/workbook.xml").decode("utf-8", "ignore")
    rels = zf.read("xl/_rels/workbook.xml.rels").decode("utf-8", "ignore")

    rid_to_target = {}
    for rel in re.finditer(r"<Relationship\b[^>]*>", rels):
        tag = rel.group(0)
        rid = re.search(r'Id="([^"]+)"', tag)
        target = re.search(r'Target="([^"]+)"', tag)
        if not rid or not target or "worksheets/" not in target.group(1):
            continue
        t = target.group(1)
        rid_to_target[rid.group(1)] = t.lstrip("/") if t.startswith("/") else "xl/" + t

    mapping = {}
    for m in re.finditer(r"<sheet\b[^>]*>", workbook):
        tag = m.group(0)
        name = re.search(r'name="([^"]+)"', tag)
        rid = re.search(r'r:id="([^"]+)"', tag)
        if name and rid and rid.group(1) in rid_to_target:
            mapping[name.group(1)] = rid_to_target[rid.group(1)]
    return mapping


def _restore_x14_validations(original_bytes, generated_bytes):
    """Copy the x14 dataValidation <ext> blocks from the uploaded workbook
    back into the openpyxl-saved copy (openpyxl drops them on save)."""
    with zipfile.ZipFile(BytesIO(original_bytes)) as zf:
        original_paths = _sheet_xml_paths(zf)
        ext_blocks = {}
        for name, path in original_paths.items():
            xml = zf.read(path).decode("utf-8", "ignore")
            blocks = [_ensure_namespaces(b) for b in X14_DV_EXT_RE.findall(xml)
                      if "x14:dataValidation" in b]
            if blocks:
                ext_blocks[name] = "".join(blocks)

    if not ext_blocks:
        return generated_bytes

    out = BytesIO()
    with zipfile.ZipFile(BytesIO(generated_bytes)) as src, \
            zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as dst:
        generated_paths = _sheet_xml_paths(src)
        path_to_block = {generated_paths[n]: b for n, b in ext_blocks.items()
                         if n in generated_paths}

        for item in src.infolist():
            data = src.read(item.filename)

            block = path_to_block.get(item.filename)
            if block:
                xml = data.decode("utf-8")
                if "x14:dataValidation" not in xml:
                    if "<extLst>" in xml:
                        xml = xml.replace("</extLst>", block + "</extLst>", 1)
                    else:
                        xml = xml.replace(
                            "</worksheet>",
                            "<extLst>" + block + "</extLst></worksheet>", 1)
                data = xml.encode("utf-8")

            dst.writestr(item, data)

    return out.getvalue()
