"""Parse a shutdown schedule PDF (MS Project export) into planned man-hours.

Table columns: ID | Order Number | Operation Number | Name | Duration |
Start | Finish | Crew | Resource Names. Rows with Operation Number 0 are
work-order rollups; the real tasks are the op-level rows (op > 0), so only
those are summed to avoid double counting.

Planned man-hours per task = duration hours x crew size, where crew size
comes from the "[N]" suffix in Resource Names (e.g. "Vendor Mech[2]" = 2
people, no suffix = 1).
"""

import re
from io import BytesIO

import pdfplumber

ORDER_RE = re.compile(r"^\d{9}$")
DURATION_RE = re.compile(r"([\d.]+)\s*hrs?", re.IGNORECASE)
CREW_SIZE_RE = re.compile(r"\[(\d+)\]")


def _split(cell):
    return [part.strip() for part in (cell or "").split("\n")]


def parse_schedule_pdf(file_bytes):
    tasks = []
    rollups = {}   # order -> {"name", "duration"} from the op-0 work-order row

    with pdfplumber.open(BytesIO(file_bytes)) as pdf:
        for page in pdf.pages:
            for table in page.extract_tables():
                for raw in table:
                    if len(raw) < 9:
                        continue

                    orders = _split(raw[1])
                    ops = _split(raw[2])
                    names = _split(raw[3])
                    durations = _split(raw[4])
                    resources = _split(raw[8])

                    # A physical row can pack several logical rows separated
                    # by newlines; pair them up by position.
                    for i, order in enumerate(orders):
                        if not ORDER_RE.match(order):
                            continue

                        dur_text = durations[i] if i < len(durations) else ""
                        m = DURATION_RE.search(dur_text)
                        if not m:
                            continue
                        duration = float(m.group(1))

                        name = names[i] if i < len(names) else ""
                        op = ops[i] if i < len(ops) else ""

                        if not op or op == "0":
                            # work-order rollup row: carries the WO name and
                            # its overall planned duration
                            if order not in rollups:
                                rollups[order] = {"name": name, "duration": duration}
                            continue

                        resource = resources[i] if i < len(resources) else (
                            resources[0] if resources else "")
                        crew_match = CREW_SIZE_RE.search(resource)
                        crew_size = int(crew_match.group(1)) if crew_match else 1

                        tasks.append({
                            "order": order,
                            "op": op,
                            "name": name,
                            "duration": duration,
                            "crew_size": crew_size,
                            "man_hours": round(duration * crew_size, 2),
                        })

    # Planned hours per WO = the rollup duration from the PDF; if a WO has
    # no rollup row, fall back to the sum of its op durations.
    wo_planned = {}
    for order, info in rollups.items():
        wo_planned[order] = {"name": info["name"], "hours": info["duration"]}
    for t in tasks:
        if t["order"] not in wo_planned:
            wo_planned[t["order"]] = {"name": t["name"], "hours": 0.0}
            wo_planned[t["order"]]["_sum_ops"] = True
        if wo_planned[t["order"]].get("_sum_ops"):
            wo_planned[t["order"]]["hours"] = round(
                wo_planned[t["order"]]["hours"] + t["duration"], 2)
    for info in wo_planned.values():
        info.pop("_sum_ops", None)

    return {
        "tasks": len(tasks),
        "work_orders": len(wo_planned),
        "total_planned_hours": round(sum(i["hours"] for i in wo_planned.values()), 2),
        "total_man_hours": round(sum(t["man_hours"] for t in tasks), 2),
        "wo_planned": wo_planned,
    }
