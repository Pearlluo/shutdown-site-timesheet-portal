"""Persist the job's schedule PDF so the planner uploads it once per job.

Stored in Azure Blob (same storage account as the timesheet table,
container `site-timesheet-config`, blob `schedule.pdf`, original filename
kept in blob metadata). Falls back to a local file when no connection
string is configured, mirroring storage.py.
"""

import os

from storage import CONNECTION_STRING

CONTAINER_NAME = "site-timesheet-config"
BLOB_NAME = "schedule.pdf"

LOCAL_SCHEDULE_FILE = os.path.join(
    os.path.dirname(os.path.abspath(__file__)),
    "stored_schedule.pdf",
)
LOCAL_NAME_FILE = LOCAL_SCHEDULE_FILE + ".name"


def _container():
    from azure.storage.blob import BlobServiceClient

    service = BlobServiceClient.from_connection_string(CONNECTION_STRING)
    container = service.get_container_client(CONTAINER_NAME)
    if not container.exists():
        container.create_container()
    return container


def save_schedule(file_bytes, filename):
    if CONNECTION_STRING:
        blob = _container().get_blob_client(BLOB_NAME)
        blob.upload_blob(file_bytes, overwrite=True,
                         metadata={"filename": filename})
        return

    with open(LOCAL_SCHEDULE_FILE, "wb") as f:
        f.write(file_bytes)
    with open(LOCAL_NAME_FILE, "w", encoding="utf-8") as f:
        f.write(filename)


def stored_schedule_name():
    """Filename of the stored schedule without downloading it, or None."""
    if CONNECTION_STRING:
        try:
            blob = _container().get_blob_client(BLOB_NAME)
            if not blob.exists():
                return None
            props = blob.get_blob_properties()
            return (props.metadata or {}).get("filename", BLOB_NAME)
        except Exception as e:
            print("Error checking stored schedule:", e)
            return None

    if os.path.exists(LOCAL_SCHEDULE_FILE):
        if os.path.exists(LOCAL_NAME_FILE):
            with open(LOCAL_NAME_FILE, encoding="utf-8") as f:
                return f.read().strip() or BLOB_NAME
        return BLOB_NAME
    return None


def delete_schedule():
    """Planner removes the stored schedule so a new job's PDF can take over."""
    if CONNECTION_STRING:
        try:
            blob = _container().get_blob_client(BLOB_NAME)
            if blob.exists():
                blob.delete_blob()
            return True
        except Exception as e:
            print("Error deleting stored schedule:", e)
            return False

    removed = False
    for path in (LOCAL_SCHEDULE_FILE, LOCAL_NAME_FILE):
        if os.path.exists(path):
            os.remove(path)
            removed = True
    return removed


def load_schedule():
    """Return (bytes, filename) of the stored schedule, or (None, None)."""
    if CONNECTION_STRING:
        try:
            blob = _container().get_blob_client(BLOB_NAME)
            if not blob.exists():
                return None, None
            props = blob.get_blob_properties()
            filename = (props.metadata or {}).get("filename", BLOB_NAME)
            return blob.download_blob().readall(), filename
        except Exception as e:
            print("Error loading stored schedule:", e)
            return None, None

    if os.path.exists(LOCAL_SCHEDULE_FILE):
        name = BLOB_NAME
        if os.path.exists(LOCAL_NAME_FILE):
            with open(LOCAL_NAME_FILE, encoding="utf-8") as f:
                name = f.read().strip() or BLOB_NAME
        with open(LOCAL_SCHEDULE_FILE, "rb") as f:
            return f.read(), name

    return None, None
