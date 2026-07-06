import json
import os
import uuid
from datetime import datetime, timezone

from dotenv import load_dotenv

# Load the .env next to this file regardless of the process working directory.
load_dotenv(os.path.join(os.path.dirname(os.path.abspath(__file__)), ".env"))

TABLE_NAME = os.getenv("TIMESHEET_TABLE_NAME", "SiteTimesheet")

CONNECTION_STRING = (
    os.getenv("TIMESHEET_STORAGE_CONNECTION_STRING")
    or os.getenv("AzureWebJobsStorage")
)

LOCAL_FALLBACK_FILE = os.path.join(
    os.path.dirname(os.path.abspath(__file__)),
    "local_submissions.jsonl",
)


def build_entities(header, rows):
    submission_id = uuid.uuid4().hex
    submitted_at = datetime.now(timezone.utc).isoformat()

    entities = []
    for i, row in enumerate(rows):
        entities.append({
            "PartitionKey": header["date"],
            "RowKey": f"{submission_id}-{i:02d}",
            "SubmissionId": submission_id,
            "SubmittedAt": submitted_at,
            "Date": header["date"],
            "Name": header["name"],
            "Role": header["role"],
            "Shift": row.get("shift", ""),
            "OpmsId": header.get("opms_id", ""),
            "Op": row["op"],
            "WorkOrder": row["work_order"],
            "Description": row["description"],
            "Hours": row["hours"],
            "DelayHours": row["delay_hours"],
            "DelayReason": row["delay_reason"],
        })

    return submission_id, entities


def save_rows(header, rows):
    submission_id, entities = build_entities(header, rows)

    if CONNECTION_STRING:
        from azure.data.tables import TableServiceClient

        service = TableServiceClient.from_connection_string(CONNECTION_STRING)
        table = service.create_table_if_not_exists(TABLE_NAME)

        # All rows share the header date, hence one partition -> one atomic batch.
        table.submit_transaction([("create", e) for e in entities])

        return {
            "backend": "azure-table",
            "table": TABLE_NAME,
            "submission_id": submission_id,
            "rows": len(entities),
        }

    # No connection string configured: keep local so the form stays testable.
    with open(LOCAL_FALLBACK_FILE, "a", encoding="utf-8") as f:
        for e in entities:
            f.write(json.dumps(e, ensure_ascii=False) + "\n")

    return {
        "backend": "local-file",
        "file": LOCAL_FALLBACK_FILE,
        "submission_id": submission_id,
        "rows": len(entities),
    }


def update_work_order(pk, rk, new_wo):
    """Planner-side fix for a mistyped work-order number on one row."""
    if CONNECTION_STRING:
        from azure.data.tables import TableServiceClient, UpdateMode

        service = TableServiceClient.from_connection_string(CONNECTION_STRING)
        table = service.get_table_client(TABLE_NAME)
        table.update_entity(
            {"PartitionKey": pk, "RowKey": rk, "WorkOrder": str(new_wo)},
            mode=UpdateMode.MERGE,
        )
        return True

    rows = fetch_rows()
    changed = False
    for r in rows:
        if r.get("PartitionKey") == pk and r.get("RowKey") == rk:
            r["WorkOrder"] = str(new_wo)
            changed = True
    if changed:
        with open(LOCAL_FALLBACK_FILE, "w", encoding="utf-8") as f:
            for r in rows:
                f.write(json.dumps(r, ensure_ascii=False) + "\n")
    return changed


def fetch_rows():
    """All stored form submissions, as plain dicts."""
    if CONNECTION_STRING:
        from azure.data.tables import TableServiceClient

        service = TableServiceClient.from_connection_string(CONNECTION_STRING)
        table = service.create_table_if_not_exists(TABLE_NAME)
        return [dict(e) for e in table.list_entities()]

    rows = []
    if os.path.exists(LOCAL_FALLBACK_FILE):
        with open(LOCAL_FALLBACK_FILE, encoding="utf-8") as f:
            for line in f:
                line = line.strip()
                if line:
                    rows.append(json.loads(line))
    return rows
