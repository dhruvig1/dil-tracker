# DIL Resource Tracker — FY26

A Flask web application for the Development Innovation Lab (DIL) to track FY26 project budgets, personnel allocations, and expenses directly from Excel workbooks.

---

## What It Does

The tracker reads `.xlsx` FY26 Project Budget Template workbooks from an `uploads/` folder and presents the data in a unified dashboard. Changes made in the app (forecast edits, new expenses) are written back to the workbooks directly.

### Pages

| Page | Description |
|---|---|
| **Dashboard** | Budget vs actuals overview, funding source donut, actuals by category, project filter dropdown |
| **Burn Rate** | Monthly actuals trend, category pacing table with progress bars |
| **Personnel Allocation** | FTE % heatmap by month from `3_Personnel Allocation` sheet, base salary (admin only) |
| **Budget per Category** | Non-personnel line items from `4a/4b/4c` sheets — Travel, Professional Services, Materials, etc. |
| **Expense Lines** | All expense entries from `Expense Line Item` sheets, sortable by date/month |
| **Forecast** | Editable personnel forecast from `3a_Personnel Allocation Forecast` sheet, writes back to workbook |
| **Workbooks** | Upload and manage `.xlsx` project budget files |

---

## Access Levels

| Role | Access |
|---|---|
| **Viewer** (default) | All pages, all budget/expense data — no salary columns |
| **Admin** | Everything including base salary, monthly cost, full budget data |

---

## Workbook Structure

The app expects FY26 Project Budget Template `.xlsx` files with these sheets:

- `3_Personnel Allocation` — staff names, funding sources, monthly FTE %, base salary
- `3a_Personnel Allocation Forecas` — budgeted vs actual % by month (formula-linked to sheet above)
- `4a_GrantBudget` / `4b_GiftBudget` / `4c_IADFBudget` — non-personnel line items by category
- `2_BudgetSummary` — budget summary (formulas, used for category labels only)
- `Expense Line Item (*)` — actual expense rows exported from the university system

Multiple workbooks can be uploaded — the app aggregates across all of them.

---

## Setup

### Requirements

- Python 3.10+
- pip

### Install

```bash
git clone https://github.com/dhruvig1/dil-tracker.git
cd dil-tracker
pip install -r requirements.txt
```

### Configure

Copy `.env.example` to `.env` and set your values:

```bash
cp .env.example .env
```

```env
SECRET_KEY=your-random-secret-key
ADMIN_PIN=1234
MANAGER_PIN=5678
UPLOAD_FOLDER=uploads
```

### Run

```bash
python app.py
```
---

## Adding Workbooks

1. Go to **Workbooks** in the sidebar
2. Click **Upload Workbook** and select your `.xlsx` file
3. The dashboard updates automatically

Or drop files directly into the `uploads/` folder and refresh.

---

## Key Features

### Dashboard
- Project dropdown filters all charts and metrics to a single workbook
- Budget by Funding Source donut reads directly from `4a/4b/4c` col B (real numbers, not formula results)
- Total Budget sums across all uploaded workbooks

### Forecast Editing
- Edit actual % allocations inline in the Forecast tab
- Saves to `3a_Personnel Allocation Forecast` sheet
- Also writes back to `3_Personnel Allocation` sheet (matched by name + funding source)
- Workbook tabs switch between projects

### Expense Entry
- Add expenses from Expense Lines or Budget per Category pages
- Writes to `Expense Line Item` sheet (actuals log)
- For non-personnel categories (Travel, Professional Services, etc.), also writes the line item into the correct `4a/4b/4c` category block
- Funding source dropdown controls which budget sheet receives the entry
- Import bulk expenses from an `.xlsx` file — matched to workbooks by project number

### Budget per Category
- Reads from `4a/4b/4c` sheets using both `data_only=False` (formula descriptions) and `data_only=True` (cached amounts)
- Workbook tabs if multiple projects loaded

---

## File Structure

```
dil-tracker/
├── app.py                  # Flask backend
├── templates/
│   └── index.html          # Single-page frontend (all JS inline)
├── uploads/                # Workbook files go here (gitignored)
├── requirements.txt
├── .env.example
├── .gitignore
└── README.md
```


## Tech Stack

- **Backend:** Python / Flask / openpyxl
- **Frontend:** Vanilla JS, Chart.js, Instrument Sans (Google Fonts)
- **Storage:** `.xlsx` files directly (no database)
