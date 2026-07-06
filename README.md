# Site Confirmation Timesheet — Digital Shutdown Timesheet & Planner Portal

A Flask web app that replaces the paper site confirmation timesheet on mining shutdown projects. Workers submit daily work lines from their phones; a planner portal turns the submissions into an interactive cross-filtering dashboard and generates the client's Excel Time Confirmation Workbook automatically — formulas, cascading dropdowns and all. Built for labour hire, mining, civil, and industrial shutdown operations.

---

## Screenshots

> All data shown is anonymised demonstration data — workers, roles, work orders and hours are synthetic.

### Planner portal — submissions matrix, delay register, drill-through & role mapping

![Planner overview](docs/screenshots/demo-planner-overview.png)

### Dashboard, data quality gates & worker form

![Dashboard and worker form](docs/screenshots/demo-dashboard-and-form.png)

---

## Pipeline

```mermaid
flowchart TD
    A["Worker form<br/>work order, op, hours, delays<br/>per-line DS/NS shift"] --> B["Validation<br/>required fields, minute ranges,<br/>delay reason enforcement,<br/>pre-submit confirmation"]
    R["OPMS Roster API<br/>this week's rostered crew<br/>name + position dropdown"] --> A
    B --> C["Azure Table Storage<br/>one entity per work line,<br/>atomic batch per submission"]
    C --> D["Planner portal<br/>cross-filtering dashboard,<br/>Role × Day pivot matrix,<br/>drill-through, delay register"]
    S["Shutdown schedule PDF<br/>(MS Project export)<br/>stored once per job in Blob"] --> D
    D --> E["Data quality gates<br/>invalid work orders flagged red,<br/>fixed in-page and written back"]
    E --> F["Role mapping confirmation<br/>OPMS position → client position,<br/>choices persisted for next time"]
    F --> G["Client workbook generation<br/>openpyxl fills the Day sheets,<br/>formulas + cascading dropdowns preserved"]
    G --> H["Download<br/>ready to send to the client"]

    classDef form fill:#dbeafe,stroke:#2563eb,color:#1e3a8a
    classDef source fill:#cffafe,stroke:#0891b2,color:#155e75
    classDef check fill:#dcfce7,stroke:#16a34a,color:#14532d
    classDef store fill:#e2e8f0,stroke:#475569,color:#1e293b
    classDef dash fill:#ede9fe,stroke:#7c3aed,color:#4c1d95
    classDef schedule fill:#ffedd5,stroke:#ea580c,color:#7c2d12
    classDef quality fill:#fee2e2,stroke:#dc2626,color:#7f1d1d
    classDef mapping fill:#fef9c3,stroke:#ca8a04,color:#713f12
    classDef generate fill:#d1fae5,stroke:#059669,color:#064e3b
    classDef download fill:#ccfbf1,stroke:#0d9488,color:#134e4a

    class A form
    class R source
    class B check
    class C store
    class D dash
    class S schedule
    class E quality
    class F mapping
    class G generate
    class H download
```

---

## Features

- **Paper-parity worker form** — same columns as the paper timesheet (Work Order, OP, Description, Actual Hours, Delay, Reason), so zero retraining for the crew
- **Live roster dropdown** — worker names and roles pulled from the OPMS rostering API for the current week; picking a name auto-fills the role
- **Error-proof entry** — hour + minute boxes (no "is 1.5 = 1h05m?" ambiguity), per-line day/night shift toggle, mandatory delay reasons, red-box validation and a confirmation summary before submit
- **Cross-filtering dashboard** — Power BI-style interactions: click a day, role, work centre or shift and every other chart, matrix and table filters live
- **Role × Day pivot matrix** — day-shift and night-shift hours side by side, click any cell to drill through to the individual submitted lines
- **Planned vs Actual** — the shutdown schedule PDF (MS Project export) is parsed into planned man-hours per work order and compared against recorded hours
- **Data quality gates** — work orders that don't exist in the schedule are flagged red; the planner corrects them in a modal and the fix is written back to storage
- **Role mapping with memory** — before generation, a modal confirms each OPMS position → client position mapping; confirmed choices are persisted and pre-selected next time
- **Excel that survives generation** — the client workbook's formulas, protected columns and cascading data-validation dropdowns are preserved through the fill (including the x14 extension dropdowns openpyxl normally drops)
- **Cloud-native** — Azure Table Storage for submissions, Azure Blob for the per-job schedule PDF, deployable to Azure App Service

---

## Tech Stack

| Layer | Technology |
|---|---|
| Backend | Python, Flask |
| Submissions store | Azure Table Storage (local JSONL fallback for dev) |
| Schedule store | Azure Blob Storage |
| Roster source | OPMS workforce API (client-credentials OAuth) |
| Excel generation | openpyxl + raw XML post-processing for x14 dropdowns |
| Schedule parsing | pdfplumber |
| Frontend | Vanilla JS, hand-rolled SVG charts (no chart library) |
| Hosting | Azure App Service (gunicorn) |

---

## Setup

### 1. Clone the repo

```bash
git clone https://github.com/Pearlluo/shutdown-site-timesheet-portal.git
cd shutdown-site-timesheet-portal
```

### 2. Install dependencies

```bash
pip install -r requirements.txt
```

### 3. Configure `.env`

Copy `.env.example` to `.env` and fill in your values:

```env
OPMS_CLIENT_ID=your-opms-client-id
OPMS_CLIENT_SECRET=your-opms-client-secret
OPMS_SITE_ID=17

TIMESHEET_STORAGE_CONNECTION_STRING=your-azure-storage-connection-string
```

Without an Azure connection string the app falls back to a local `local_submissions.jsonl` file, so you can run it entirely offline.

### 4. Run

```bash
python app.py
```

Visit `http://localhost:5001/` for the worker form and `http://localhost:5001/planner` for the planner portal.

---

## Usage

**Workers (daily):**

1. Open the form, pick the date and your name — the role fills itself from the roster
2. Add a line per work order: order number, operation, description, hours (hr + min), shift (DS/NS)
3. Record any delay with its reason
4. Review the confirmation summary and submit

**Planner (whenever the client needs the workbook):**

1. Open `/planner` — all form submissions load automatically into the pivot matrix and delay register
2. Fix any red-flagged work orders in the modal
3. Upload the client's Time Confirmation Workbook and click **Upload & Analyse** for the full dashboard (the schedule PDF only needs uploading once per job — it is remembered)
4. Click **Generate Client Workbook**, confirm the role mappings, and the filled workbook downloads ready to send

---

## Project Structure

```
shutdown-site-timesheet-portal/
├─ app.py                 # Flask routes: worker form, planner APIs, workbook generation
├─ opms.py                # OPMS roster integration (this week's rostered crew)
├─ storage.py             # Azure Table Storage read/write (+ local JSONL fallback)
├─ schedule_store.py      # Per-job schedule PDF persisted in Azure Blob
├─ schedule_pdf.py        # MS Project PDF → planned man-hours per work order
├─ workbook_summary.py    # Client workbook → per-line dataset for the dashboard
├─ workbook_fill.py       # Fills the workbook Day sheets (openpyxl + x14 restore)
├─ role_map.json          # OPMS position → client position mapping (self-learning)
├─ templates/
│  ├─ timesheet.html      # Worker form
│  └─ planner.html        # Planner portal
├─ requirements.txt
└─ .env.example
```

---

## Privacy

All screenshots use synthetic demo data — worker names, hours, and submissions are generated. No real employee data, client identifiers, or credentials are included in this repository; all secrets are supplied via environment variables.

---

## Notes

- **The x14 dropdown problem:** openpyxl silently drops Excel's `x14` extension data validations (the cascading Work Order → Operation dropdowns) on save. The fill step re-extracts the `<ext>` blocks from the original workbook's sheet XML — normalising namespace declarations — and re-injects them into the saved file, so the client's dropdowns keep working after generation.
- **No double counting:** pending form submissions are merged with rows already generated into the workbook using a per-line dedup key (date, role, work order, operation, shift, hours), so re-generating is idempotent.
- **Schedule once per job:** the shutdown schedule PDF is parsed and stored in Blob with its original filename in metadata; planners only re-upload when the job changes.
- **Charts are hand-rolled SVG** — the cross-filtering dashboard has zero frontend dependencies.
