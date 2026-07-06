"""Pull the workers rostered on the Shutdown site from OPMS.

Flow: GET /sites/employees?site_ids=<site> lists everyone attached to the
site, then GET /roster (batched, employee_ids is mandatory) keeps only the
ones with rostered days in the current week (Mon-Sun, Perth time).
"""

import os
import time
from base64 import b64encode
from datetime import datetime, timedelta
from zoneinfo import ZoneInfo

import requests
from dotenv import load_dotenv

load_dotenv(os.path.join(os.path.dirname(os.path.abspath(__file__)), ".env"))

OPMS_CLIENT_ID = os.getenv("OPMS_CLIENT_ID")
OPMS_CLIENT_SECRET = os.getenv("OPMS_CLIENT_SECRET")

OPMS_TOKEN_URL = "https://auth.opms.com.au/api/authenticate/token"
OPMS_BASE_URL = "https://api.opms.com.au"

# OPMS site whose weekly roster feeds the worker dropdown
SITE_ID = os.getenv("OPMS_SITE_ID", "17")

PERTH = ZoneInfo("Australia/Perth")

ROSTER_BATCH_SIZE = 50

_token_cache = {"token": None, "expires_at": 0.0}


def get_token():
    if _token_cache["token"] and time.time() < _token_cache["expires_at"]:
        return _token_cache["token"]

    auth = f"{OPMS_CLIENT_ID}:{OPMS_CLIENT_SECRET}"
    r = requests.post(
        OPMS_TOKEN_URL,
        headers={
            "Authorization": f"Basic {b64encode(auth.encode()).decode()}",
            "Content-Type": "application/x-www-form-urlencoded",
            "Accept": "application/json",
        },
        data={"grant_type": "client_credentials"},
        timeout=30,
    )
    r.raise_for_status()

    payload = r.json()
    token = payload.get("access_token")
    if not token:
        raise RuntimeError(f"OPMS token missing: {r.text[:300]}")

    expires_in = int(payload.get("expires_in") or 3300)
    _token_cache["token"] = token
    _token_cache["expires_at"] = time.time() + max(60, expires_in - 120)
    return token


def _get(path, params):
    headers = {"Authorization": f"Bearer {get_token()}", "Accept": "application/json"}
    r = requests.get(f"{OPMS_BASE_URL}/{path}", headers=headers, params=params, timeout=60)

    if r.status_code == 401:
        _token_cache["token"] = None
        headers["Authorization"] = f"Bearer {get_token()}"
        r = requests.get(f"{OPMS_BASE_URL}/{path}", headers=headers, params=params, timeout=60)

    r.raise_for_status()
    return r.json()


def fetch_site_employees(site_id=SITE_ID):
    """Everyone attached to the site, with their site position."""
    people = []
    params = {"site_ids": str(site_id), "page_size": 500}

    while True:
        data = _get("sites/employees", params)
        people.extend(data.get("data") or [])

        cursor = data.get("next_cursor")
        if not cursor:
            break
        params["after"] = cursor

    return people


def current_week_window():
    today = datetime.now(PERTH).date()
    monday = today - timedelta(days=today.weekday())
    return monday, monday + timedelta(days=6)


def fetch_rostered_ids(employee_ids, start_date, end_date):
    """IDs of the employees that have at least one rostered day in the window.

    Also returns the position name from the first rostered day, which is
    usually more current than the site assignment position.
    """
    rostered = {}

    for i in range(0, len(employee_ids), ROSTER_BATCH_SIZE):
        batch = employee_ids[i:i + ROSTER_BATCH_SIZE]
        data = _get("roster", {
            "employee_ids": ",".join(batch),
            "start_date": start_date.isoformat(),
            "end_date": end_date.isoformat(),
        })

        for person in data:
            days = person.get("rostered_days") or []
            if not days:
                continue

            emp_id = (person.get("employee") or {}).get("id")
            position = ((days[0].get("position") or {}).get("name") or "").strip()
            rostered[str(emp_id)] = position

    return rostered


def get_rostered_workers():
    """Workers rostered on the Shutdown site this week, for the form dropdown."""
    people = fetch_site_employees()
    ids = [str(p["employee"]["id"]) for p in people if (p.get("employee") or {}).get("id")]

    week_start, week_end = current_week_window()
    rostered = fetch_rostered_ids(ids, week_start, week_end)

    workers = []
    for p in people:
        emp = p.get("employee") or {}
        emp_id = str(emp.get("id"))
        if emp_id not in rostered:
            continue

        first = (emp.get("first_name") or "").strip()
        last = (emp.get("last_name") or "").strip()
        site_position = ((p.get("position") or {}).get("name") or "").strip()

        # Vehicles/equipment are rostered like employees but their position
        # is prefixed "Z." (Z. BUS..., Z. LIGHT VEHICLE...). People only here.
        effective_role = rostered[emp_id] or site_position
        if effective_role.upper().startswith("Z."):
            continue

        workers.append({
            "id": emp_id,
            "name": f"{first} {last}".strip(),
            "first_name": first,
            "last_name": last,
            "role": effective_role,
        })

    workers.sort(key=lambda w: (w["last_name"], w["first_name"]))
    return workers
