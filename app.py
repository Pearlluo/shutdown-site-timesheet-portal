import json
import re
import time
from datetime import datetime

from flask import Flask, jsonify, render_template, request, send_file

from opms import get_rostered_workers
from schedule_pdf import parse_schedule_pdf
from schedule_store import delete_schedule, load_schedule, save_schedule, stored_schedule_name
from storage import fetch_rows, save_rows, update_work_order
import workbook_fill
from workbook_fill import fill_workbook, read_work_codes
from workbook_summary import summarize_workbook

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 30 * 1024 * 1024  # workbook uploads
# Re-read templates on change even without debug mode, so page edits show
# up with a plain refresh instead of silently serving a cached copy.
app.config["TEMPLATES_AUTO_RELOAD"] = True

TIME_PATTERN = re.compile(r"^(\d{1,2}):([0-5]\d)$")

WORKERS_CACHE_TTL_SECONDS = 15 * 60
_workers_cache = {"workers": None, "loaded_at": 0.0}


def load_workers(force=False):
    age = time.time() - _workers_cache["loaded_at"]
    if not force and _workers_cache["workers"] is not None and age < WORKERS_CACHE_TTL_SECONDS:
        return _workers_cache["workers"]

    workers = get_rostered_workers()
    _workers_cache["workers"] = workers
    _workers_cache["loaded_at"] = time.time()
    print(f"Loaded {len(workers)} rostered workers from OPMS")
    return workers


def parse_hours(value):
    """Accept decimal hours ('1.5') or clock style ('1:10') and return float hours."""
    text = str(value or "").strip()
    if not text:
        return 0.0

    match = TIME_PATTERN.match(text)
    if match:
        return round(int(match.group(1)) + int(match.group(2)) / 60, 2)

    try:
        hours = float(text)
    except ValueError:
        raise ValueError(f"Invalid hours value: '{text}'. Use e.g. 1.5 or 1:30.")

    if hours < 0 or hours > 24:
        raise ValueError(f"Hours out of range: '{text}'.")

    return round(hours, 2)


def validate_payload(data):
    if not data:
        raise ValueError("No data received.")

    date_text = str(data.get("date", "")).strip()
    name = str(data.get("name", "")).strip()
    role = str(data.get("role", "")).strip()

    if not date_text:
        raise ValueError("Date is required.")
    try:
        datetime.strptime(date_text, "%Y-%m-%d")
    except ValueError:
        raise ValueError("Date must be in YYYY-MM-DD format.")

    if not name:
        raise ValueError("Name is required.")
    if not role:
        raise ValueError("Role is required.")

    opms_id = str(data.get("opms_id", "")).strip()

    raw_rows = data.get("rows") or []
    rows = []
    for idx, raw in enumerate(raw_rows, start=1):
        op = str(raw.get("op", "")).strip()
        work_order = str(raw.get("work_order", "")).strip()
        description = str(raw.get("description", "")).strip()
        delay_reason = str(raw.get("delay_reason", "")).strip()
        hours = parse_hours(raw.get("hours"))
        delay_hours = parse_hours(raw.get("delay_hours"))

        # Skip rows the user left completely empty (shift always has a
        # default, so it does not count towards emptiness).
        if not any([op, work_order, description, delay_reason, hours, delay_hours]):
            continue

        shift = str(raw.get("shift", "")).strip().upper()
        if shift not in ("DS", "NS"):
            raise ValueError(f"Row {idx}: Shift must be DS or NS.")

        if hours <= 0 and delay_hours <= 0:
            raise ValueError(f"Row {idx}: enter Hours or Delay Hrs.")
        if delay_hours > 0 and not delay_reason:
            raise ValueError(f"Row {idx}: Delay Hrs needs a Delays Reason.")

        rows.append({
            "op": op,
            "work_order": work_order,
            "description": description,
            "shift": shift,
            "hours": hours,
            "delay_hours": delay_hours,
            "delay_reason": delay_reason,
        })

    if not rows:
        raise ValueError("Add at least one row.")

    header = {"date": date_text, "name": name, "role": role, "opms_id": opms_id}
    return header, rows


@app.route("/")
def index():
    return render_template("timesheet.html")


@app.route("/planner")
def planner():
    return render_template("planner.html")


@app.route("/api/planner/submissions")
def api_planner_submissions():
    """Everything submitted through the online form, for the planner's table."""
    try:
        rows = fetch_rows()
    except Exception as e:
        return jsonify({"error": f"Could not read the stored submissions: {e}"}), 500

    rows.sort(key=lambda r: (str(r.get("Date", "")), str(r.get("Name", "")),
                             str(r.get("RowKey", ""))))

    def _num(value):
        try:
            return float(value or 0)
        except (TypeError, ValueError):
            return 0.0

    out = [{
        "pk": r.get("PartitionKey", ""),
        "rk": r.get("RowKey", ""),
        "date": r.get("Date", ""),
        "name": r.get("Name", ""),
        "role": r.get("Role", ""),
        "shift": r.get("Shift", ""),
        "wo": r.get("WorkOrder", ""),
        "op": r.get("Op", ""),
        "description": r.get("Description", ""),
        "hours": _num(r.get("Hours")),
        "delay_hours": _num(r.get("DelayHours")),
        "delay_reason": r.get("DelayReason", ""),
        "submitted_at": r.get("SubmittedAt", ""),
    } for r in rows]

    return jsonify({
        "rows": out,
        "count": len(out),
        "total_hours": round(sum(r["hours"] for r in out), 2),
        "total_delay_hours": round(sum(r["delay_hours"] for r in out), 2),
    })


@app.route("/api/planner/schedule-info")
def api_planner_schedule_info():
    """Which schedule PDF is stored, so the page can say it out loud."""
    return jsonify({"filename": stored_schedule_name()})


@app.route("/api/planner/schedule", methods=["DELETE"])
def api_planner_schedule_delete():
    """Remove the stored schedule so the planner can upload an updated one."""
    delete_schedule()
    return jsonify({"deleted": True})


@app.route("/api/planner/fix-wo", methods=["POST"])
def api_planner_fix_wo():
    """Correct mistyped work-order numbers straight from the planner page."""
    data = request.get_json(silent=True) or {}
    fixes = data.get("fixes") or []
    fixed = 0
    for fx in fixes:
        pk = str(fx.get("pk", "")).strip()
        rk = str(fx.get("rk", "")).strip()
        wo = str(fx.get("wo", "")).strip()
        if not (pk and rk and wo):
            continue
        try:
            if update_work_order(pk, rk, wo):
                fixed += 1
        except Exception as e:
            print("fix-wo error:", e)
    return jsonify({"fixed": fixed})


@app.route("/api/planner/upload", methods=["POST"])
def api_planner_upload():
    file = request.files.get("file")
    if file is None or not file.filename:
        return jsonify({"error": "No file uploaded."}), 400

    if not file.filename.lower().endswith((".xlsx", ".xlsm")):
        return jsonify({"error": "Please upload an Excel workbook (.xlsx / .xlsm)."}), 400

    file_bytes = file.read()
    try:
        summary = summarize_workbook(file_bytes)
    except Exception as e:
        print("Error parsing workbook:", e)
        return jsonify({"error": "Could not read that workbook. Is it the Time Confirmation template?"}), 400

    if summary["day_sheets_found"] == 0:
        return jsonify({"error": "No 'Day ...' sheets found — this does not look like the Time Confirmation workbook."}), 400

    summary["filename"] = file.filename

    # Work Codes + role map let the report preview pending form lines the
    # same way Generate will write them (client Position + Work Centre).
    try:
        summary["work_codes"] = read_work_codes(file_bytes)
        summary["role_map"] = workbook_fill._load_role_map()
    except Exception as e:
        print("Error reading work codes for report:", e)
        summary["work_codes"] = []
        summary["role_map"] = {}

    # The schedule PDF is fixed for the whole job: a fresh upload replaces
    # the stored one; otherwise the stored one is used automatically.
    schedule = request.files.get("schedule")
    schedule_bytes = None
    schedule_name = None

    if schedule is not None and schedule.filename:
        if not schedule.filename.lower().endswith(".pdf"):
            return jsonify({"error": "The schedule must be a PDF."}), 400
        schedule_bytes = schedule.read()
        schedule_name = schedule.filename
    else:
        schedule_bytes, schedule_name = load_schedule()

    if schedule_bytes:
        try:
            plan = parse_schedule_pdf(schedule_bytes)
        except Exception as e:
            print("Error parsing schedule PDF:", e)
            return jsonify({"error": "Could not read the schedule PDF."}), 400

        if plan["tasks"] == 0:
            return jsonify({"error": "No planned tasks found in that PDF — is it the shutdown schedule export?"}), 400

        # Persist only after it parsed successfully.
        if schedule is not None and schedule.filename:
            try:
                save_schedule(schedule_bytes, schedule_name)
            except Exception as e:
                print("Error storing schedule PDF:", e)

        actual = summary["wo_hours"]
        all_wos = set(plan["wo_planned"]) | set(actual)
        comparison = []
        for wo in all_wos:
            info = plan["wo_planned"].get(wo)
            planned = info["hours"] if info else 0.0
            done = actual.get(wo, 0.0)
            comparison.append({
                "wo": wo,
                "name": info["name"] if info else "",
                "planned": planned,
                "actual": done,
                "diff": round(done - planned, 2),
                "in_plan": info is not None,
            })
        comparison.sort(key=lambda c: (not c["in_plan"], -c["planned"]))

        summary["plan"] = {
            "filename": schedule_name,
            "tasks": plan["tasks"],
            "work_orders": plan["work_orders"],
            "total_planned": plan["total_planned_hours"],
            "total_actual": summary["total"]["hours"],
            "comparison": comparison,
        }

    return jsonify(summary)


@app.route("/api/planner/mapping-preview", methods=["POST"])
def api_planner_mapping_preview():
    """Which roles are in the pending form data and what they will become
    in the client workbook — shown to the planner before generating."""
    file = request.files.get("file")
    if file is None or not file.filename:
        return jsonify({"error": "No workbook uploaded."}), 400
    if not file.filename.lower().endswith((".xlsx", ".xlsm")):
        return jsonify({"error": "Please upload an Excel workbook (.xlsx / .xlsm)."}), 400

    try:
        records = fetch_rows()
    except Exception as e:
        print("Error fetching form data:", e)
        return jsonify({"error": "Could not read the form submissions from storage."}), 500

    if not records:
        return jsonify({"error": "No form submissions in the database yet — nothing to fill."}), 400

    try:
        work_codes = read_work_codes(file.read())
    except Exception as e:
        print("Error reading Work Codes:", e)
        return jsonify({"error": "Could not read the Work Codes sheet in that workbook."}), 400

    positions = {workbook_fill._norm(p): (p, wc) for p, wc in work_codes}
    role_map = workbook_fill._load_role_map()

    role_counts = {}
    role_names = {}
    for rec in records:
        role = str(rec.get("Role", "")).strip()
        if role:
            role_counts[role] = role_counts.get(role, 0) + 1
            name = str(rec.get("Name", "")).strip()
            if name:
                role_names.setdefault(role, set()).add(name)

    roles = []
    for role in sorted(role_counts):
        target = role_map.get(workbook_fill._norm(role), role)
        hit = positions.get(workbook_fill._norm(target))
        roles.append({
            "role": role,
            "lines": role_counts[role],
            "names": sorted(role_names.get(role, [])),
            "client": hit[0] if hit else "",
            "work_centre": hit[1] if hit else "",
            "matched": hit is not None,
        })

    dates = sorted({str(r.get("Date", "")).strip() for r in records if r.get("Date")})
    return jsonify({
        "roles": roles,
        "client_positions": [{"name": p, "work_centre": wc} for p, wc in work_codes],
        "total_rows": len(records),
        "dates": dates,
    })


def persist_role_overrides(overrides):
    """Planner-confirmed choices are remembered for next time."""
    try:
        try:
            with open(workbook_fill.ROLE_MAP_FILE, encoding="utf-8") as f:
                data = json.load(f)
        except FileNotFoundError:
            data = {}

        changed = False
        for role, client in overrides.items():
            if client and data.get(role) != client:
                data[role] = client
                changed = True

        if changed:
            with open(workbook_fill.ROLE_MAP_FILE, "w", encoding="utf-8") as f:
                json.dump(data, f, indent=1, ensure_ascii=False, sort_keys=True)
            print(f"role_map.json updated with {len(overrides)} confirmed mapping(s)")
    except Exception as e:
        print("Error persisting role overrides:", e)


@app.route("/api/planner/generate", methods=["POST"])
def api_planner_generate():
    file = request.files.get("file")
    if file is None or not file.filename:
        return jsonify({"error": "No workbook uploaded."}), 400
    if not file.filename.lower().endswith((".xlsx", ".xlsm")):
        return jsonify({"error": "Please upload an Excel workbook (.xlsx / .xlsm)."}), 400

    try:
        records = fetch_rows()
    except Exception as e:
        print("Error fetching form data:", e)
        return jsonify({"error": "Could not read the form submissions from storage."}), 500

    if not records:
        return jsonify({"error": "No form submissions in the database yet — nothing to fill."}), 400

    role_overrides = {}
    raw_overrides = request.form.get("role_overrides", "")
    if raw_overrides:
        try:
            role_overrides = {str(k): str(v) for k, v in json.loads(raw_overrides).items()}
        except Exception:
            return jsonify({"error": "Invalid role_overrides payload."}), 400

    try:
        out, stats = fill_workbook(file.read(), records, role_overrides=role_overrides)
    except ValueError as e:
        return jsonify({"error": str(e)}), 400
    except Exception as e:
        print("Error filling workbook:", e)
        return jsonify({"error": "Could not fill that workbook. Is it the Time Confirmation template?"}), 400

    print(f"Generated workbook: {stats['rows']} rows over {stats['days']} day(s), "
          f"unmapped roles: {stats['unmapped_roles']}")

    if role_overrides:
        persist_role_overrides(role_overrides)

    response = send_file(
        out,
        as_attachment=True,
        download_name=file.filename,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
    response.headers["X-Filled-Rows"] = str(stats["rows"])
    response.headers["X-Filled-Days"] = str(stats["days"])
    response.headers["X-Unmapped-Roles"] = "; ".join(stats["unmapped_roles"])[:500]
    return response


@app.route("/api/workers", methods=["GET"])
def api_workers():
    try:
        return jsonify(load_workers())
    except Exception as e:
        print("Error in /api/workers:", e)
        return jsonify({"error": "Failed to load workers from OPMS."}), 500


@app.route("/api/refresh-workers", methods=["POST"])
def api_refresh_workers():
    try:
        workers = load_workers(force=True)
        return jsonify({"message": f"Reloaded {len(workers)} workers."})
    except Exception as e:
        print("Error in /api/refresh-workers:", e)
        return jsonify({"error": "Failed to reload workers from OPMS."}), 500


@app.route("/api/submit", methods=["POST"])
def api_submit():
    try:
        data = request.get_json()
        header, rows = validate_payload(data)
    except ValueError as e:
        return jsonify({"error": str(e)}), 400

    try:
        result = save_rows(header, rows)
    except Exception as e:
        print("Error saving submission:", e)
        return jsonify({"error": "Failed to save. Please try again or contact the office."}), 500

    working_total = round(sum(r["hours"] for r in rows), 2)
    delay_total = round(sum(r["delay_hours"] for r in rows), 2)
    print(f"Saved {result['rows']} rows for {header['name']} {header['date']} "
          f"(work {working_total}h, delay {delay_total}h) via {result['backend']}")

    return jsonify({
        "message": f"Timesheet saved: {result['rows']} row(s), "
                   f"{working_total}h work, {delay_total}h delay.",
        "submission_id": result["submission_id"],
    })


if __name__ == "__main__":
    import os
    app.run(debug=True, port=int(os.getenv("PORT", "5001")))
