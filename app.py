"""
DIL Resource Tracker — Flask App
Reads FY26 Project Budget workbooks directly.
Tracks actuals vs forecast, personnel allocation, expense entry, and visualization.
"""

from flask import Flask, render_template, jsonify, request, session
from functools import wraps
import openpyxl
from openpyxl import load_workbook
import os, json, re
from datetime import datetime, date
from collections import defaultdict
from pathlib import Path

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "dil-secret-change-me")

# ── Config ────────────────────────────────────────────────────────────────────
ADMIN_PIN        = os.environ.get("ADMIN_PIN", "1234")
MANAGER_PIN      = os.environ.get("MANAGER_PIN", "5678")   # sees forecast
UPLOAD_FOLDER    = Path(os.environ.get("UPLOAD_FOLDER", "uploads"))
UPLOAD_FOLDER.mkdir(exist_ok=True)

ANNUAL_HOURS = 2080

FY26_MONTHS = [
    "Jul25","Aug25","Sep25","Oct25","Nov25","Dec25",
    "Jan26","Feb26","Mar26","Apr26","May26","Jun26"
]

EXPENSE_CATEGORIES = [
    "Personnel","Fringe","Travel","Professional Services",
    "Materials and Supplies","Informational Technology","Subcontracts","Other General Costs"
]

# Map raw Expense Category strings from workbook → canonical names
CATEGORY_MAP = {
    "SAL: Salary and Wages":          "Personnel",
    "BEN: Employee Benefits":          "Fringe",
    "TRV: Travel":                     "Travel",
    "PRS: Professional Services":      "Professional Services",
    "SUP: Supplies and Materials":     "Materials and Supplies",
    "ITC: Information Technology":     "Informational Technology",
    "SUB: Subcontracts":               "Subcontracts",
    "OTH: Other":                      "Other General Costs",
}


# ── Auth ──────────────────────────────────────────────────────────────────────
def get_role():
    return session.get("role", "viewer")

def is_admin():    return get_role() == "admin"
def is_manager():  return get_role() in ("admin", "manager")

def admin_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        if not is_admin():
            return jsonify({"error": "Admin access required"}), 403
        return f(*args, **kwargs)
    return decorated

def manager_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        if not is_manager():
            return jsonify({"error": "Manager access required"}), 403
        return f(*args, **kwargs)
    return decorated


# ── Workbook helpers ──────────────────────────────────────────────────────────
def find_workbooks():
    """Return list of .xlsx files in the uploads folder."""
    return sorted(UPLOAD_FOLDER.glob("*.xlsx"))

def open_workbook(filename, data_only=True):
    path = UPLOAD_FOLDER / filename
    if not path.exists():
        raise FileNotFoundError(f"Workbook not found: {filename}")
    return load_workbook(path, data_only=data_only)

def save_workbook(wb, filename):
    path = UPLOAD_FOLDER / filename
    wb.save(path)


def parse_month_header(cell_value):
    """Convert a datetime or string month header to 'MonYY' format."""
    if cell_value is None:
        return None
    if isinstance(cell_value, (datetime, date)):
        return cell_value.strftime("%b%y")
    if isinstance(cell_value, str):
        cell_value = cell_value.strip()
        m = re.search(r'(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)\s*(\d{2})', cell_value, re.I)
        if m:
            return m.group(1).capitalize() + m.group(2)
        # Handle str(datetime) like '2025-07-25 00:00:00'
        m2 = re.match(r'(\d{4})-(\d{2})-\d{2}', cell_value)
        if m2:
            mo = int(m2.group(2))
            yr = m2.group(1)[2:]
            mnames = {1:'Jan',2:'Feb',3:'Mar',4:'Apr',5:'May',6:'Jun',
                      7:'Jul',8:'Aug',9:'Sep',10:'Oct',11:'Nov',12:'Dec'}
            return mnames.get(mo,'') + yr
    return None

def month_to_date(mon_yy):
    """'Jul25' → datetime(2025,7,1)"""
    abbr_map = {"Jan":1,"Feb":2,"Mar":3,"Apr":4,"May":5,"Jun":6,
                "Jul":7,"Aug":8,"Sep":9,"Oct":10,"Nov":11,"Dec":12}
    mon = mon_yy[:3]
    yr  = int("20" + mon_yy[3:5])
    return datetime(yr, abbr_map[mon], 1)


# ── Sheet parsers ─────────────────────────────────────────────────────────────

def parse_personnel_actuals(ws):
    """
    Parse sheet '3_Personnel Allocation'.
    Columns: A=Staff Name, B=Role, C=UChicago/PEO, D=Funding Source,
             E=Base Salary Rate, F=Average Annual, G-R=Jul25-Jun26 (%),
             S=Project Number
    Returns list of dicts.
    """
    rows = []
    month_cols = {}  # col_index → month key

    header = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
    for i, h in enumerate(header):
        m = parse_month_header(h)
        if m and m in FY26_MONTHS:
            month_cols[i + 1] = m  # 1-based

    for r in range(2, ws.max_row + 1):
        name = ws.cell(r, 1).value
        if not name or str(name).strip() == "":
            continue

        monthly_alloc = {}
        for col, month in month_cols.items():
            val = ws.cell(r, col).value
            monthly_alloc[month] = float(val) if val else 0.0

        row = {
            "name":           str(name).strip(),
            "role":           str(ws.cell(r, 2).value or "").strip(),
            "org":            str(ws.cell(r, 3).value or "").strip(),
            "funding_source": str(ws.cell(r, 4).value or "").strip(),
            "base_salary":    float(ws.cell(r, 5).value or 0),
            "avg_annual_pct": float(ws.cell(r, 6).value or 0),
            "project_number": str(ws.cell(r, 19).value or "").strip(),
            "monthly_alloc":  monthly_alloc,
        }
        rows.append(row)
    return rows


def resolve_cell_value(ws, cell_value):
    """
    If a cell contains a cross-sheet formula like ='3_Personnel Allocation'!A2
    and openpyxl couldn't evaluate it (returns the formula string), resolve it
    by reading the referenced sheet and cell directly.
    """
    if not isinstance(cell_value, str):
        return cell_value  # already a real value

    # Detect formula string — starts with = or is a sheet reference
    val = cell_value.strip()
    if not val.startswith('=') and '!' not in val:
        return cell_value

    # Strip leading = if present
    ref = val.lstrip('=').strip()

    # Match patterns like: '3_Personnel Allocation'!A2  or  Sheet1!B3
    m = re.match(r"'?([^'!]+)'?!([A-Za-z]+)(\d+)", ref)
    if not m:
        return cell_value  # can't parse, return as-is

    sheet_name = m.group(1).strip()
    col_letter = m.group(2).upper()
    row_num    = int(m.group(3))

    try:
        target_ws = ws.parent[sheet_name]
        col_idx   = 0
        for ch in col_letter:
            col_idx = col_idx * 26 + (ord(ch) - ord('A') + 1)
        return target_ws.cell(row_num, col_idx).value
    except Exception:
        return cell_value  # sheet not found, return raw


def parse_personnel_forecast(ws):
    """
    Parse 3a_Personnel Allocation Forecast sheet.
    Requires workbook loaded with data_only=False.
    Uses sheet_map with stripped names to handle trailing spaces.
    """
    wb = ws.parent
    sheet_map = {sname.strip(): wb[sname] for sname in wb.sheetnames}

    def resolve(cell_val):
        if cell_val is None:
            return None
        if not isinstance(cell_val, str) or not cell_val.startswith("="):
            return cell_val
        # Match ='Sheet Name'!A2
        m = re.search(r"'([^']+)'!\$?([A-Z]+)\$?(\d+)", cell_val)
        if not m:
            m = re.search(r"=([A-Za-z0-9_ ]+)!\$?([A-Z]+)\$?(\d+)", cell_val)
        if not m:
            return None
        sname  = m.group(1).strip()
        col_n  = sum(ord(c) - 64 for c in m.group(2).upper())
        row_n  = int(m.group(3))
        target = sheet_map.get(sname)
        return target.cell(row_n, col_n).value if target else None

    rows = []
    header_row = [ws.cell(3, c).value for c in range(1, ws.max_column + 1)]
    budgeted_cols = {}
    actual_cols   = {}
    for i, h in enumerate(header_row):
        if not h: continue
        s = str(h).strip()
        if s.startswith("Budgeted "):
            m = parse_month_header(s.replace("Budgeted ", ""))
            if m: budgeted_cols[i + 1] = m
        elif s.startswith("Actual "):
            m = parse_month_header(s.replace("Actual ", ""))
            if m: actual_cols[i + 1] = m

    for r in range(4, ws.max_row + 1):
        name = resolve(ws.cell(r, 1).value)
        fund = resolve(ws.cell(r, 2).value)
        if not name or str(name).strip() == "":
            continue
        budgeted = {}
        actual   = {}
        for col, month in budgeted_cols.items():
            v = ws.cell(r, col).value
            budgeted[month] = float(v) if isinstance(v, (int, float)) else 0.0
        for col, month in actual_cols.items():
            v = ws.cell(r, col).value
            actual[month] = float(v) if isinstance(v, (int, float)) else 0.0
        rows.append({
            "name":           str(name).strip(),
            "funding_source": str(fund or "").strip(),
            "budgeted":       budgeted,
            "actual":         actual,
        })
    return rows


def parse_expense_line_items(ws):
    """
    Parse 'Expense Line Item (NBER_IADF)' sheet.
    Returns list of expense dicts.
    """
    if ws.max_row < 2:
        return []

    header = [str(ws.cell(1, c).value or "").strip() for c in range(1, ws.max_column + 1)]

    col = {}
    for i, h in enumerate(header):
        hl = h.lower()
        if "project number"   in hl: col["project_number"]  = i + 1
        if "project name"     in hl: col["project_name"]    = i + 1
        if "expense category" in hl: col["expense_category"]= i + 1
        if "expense type"     in hl: col["expense_type"]    = i + 1
        if "employee name"    in hl: col["employee"]        = i + 1
        if "expenditure item date" in hl: col["date"]       = i + 1
        if "expense amt"      in hl: col["amount"]          = i + 1
        if "award funding source" in hl: col["funding_source"] = i + 1

    rows = []
    for r in range(2, ws.max_row + 1):
        proj = ws.cell(r, col.get("project_number", 1)).value
        if not proj:
            continue
        raw_cat = ws.cell(r, col.get("expense_category", 8)).value or ""
        cat = CATEGORY_MAP.get(str(raw_cat).strip(), str(raw_cat).strip())
        raw_date = ws.cell(r, col.get("date", 30)).value
        month = parse_month_header(raw_date) if raw_date else None
        amount_val = ws.cell(r, col.get("amount", 31)).value
        rows.append({
            "project_number":  str(proj).strip(),
            "project_name":    str(ws.cell(r, col.get("project_name", 2)).value or "").strip(),
            "expense_category": cat,
            "employee":        str(ws.cell(r, col.get("employee", 20)).value or "").strip(),
            "date":            raw_date.strftime("%Y-%m-%d") if isinstance(raw_date, (datetime, date)) else str(raw_date or ""),
            "month":           month,
            "amount":          float(amount_val) if amount_val else 0.0,
            "funding_source":  str(ws.cell(r, col.get("funding_source", 16)).value or "").strip(),
        })
    return rows

def parse_fund_totals(wb, workbook_filename=""):
    """
    Read funding source (B1 or B2) and compute total budget by summing
    all direct numeric entries in column B (the Amount column), skipping
    rows where column A contains section headers or formula-generated labels.
    This is necessary because the TOTAL BUDGET row in column F contains
    nested SUM formulas that openpyxl cannot evaluate without Excel running.
    """
    funds = {}

    for sname in wb.sheetnames:
        if not re.match(r'^4[a-zA-Z_]', sname):
            continue

        # Load without data_only to read real values in col B
        ws = wb[sname]

        # Funding source from B1 or B2
        fund_name = None
        for r in [1, 2]:
            val = ws.cell(r, 2).value
            if val and str(val).strip() not in ('', ' ', 'No', 'Yes'):
                fund_name = str(val).strip()
                break
        if not fund_name:
            fund_name = sname

        # Sum column B — only plain numeric values (not formulas)
        # Skip rows where col A is a section header (all caps) or known non-data label
        SKIP_PATTERNS = re.compile(
            r'^(staff name|level of effort|fringe rate|category|amount|notes|'
            r'total|indirect|personnel|fringe|travel|professional|materials|'
            r'information|subcontract|other general|funding source|internal)$',
            re.IGNORECASE
        )
        total = 0.0
        for r in range(4, ws.max_row + 1):
            a = ws.cell(r, 1).value
            b = ws.cell(r, 2).value

            # Skip rows with formula-generated labels in col A
            if a is not None:
                a_str = str(a).strip()
                if a_str.startswith('='):
                    # Formula label — but col B may still be a real number
                    pass
                elif a_str.isupper() and len(a_str) > 2:
                    continue  # section header like "TRAVEL", "SUBCONTRACTS"
                elif SKIP_PATTERNS.match(a_str):
                    continue

            # Only count plain numbers in col B, not formulas
            if isinstance(b, (int, float)) and b > 0:
                total += b

        if fund_name not in funds:
            funds[fund_name] = {"budget": 0.0, "actuals": 0.0}
        funds[fund_name]["budget"] += total

    return funds

def parse_budget_summary(ws):
    """
    Parse 2_BudgetSummary Forecast+Actuals table (rows 5-13, TOTAL row 14).
    All cells are formulas with no cached values so we only extract category names.
    Fund totals come from parse_fund_totals (col B of 4x sheets).
    """
    summary = {"categories": [], "fund_totals": {}}
    for r in range(5, 15):
        cat = ws.cell(r, 2).value
        if not cat:
            continue
        cat_str = str(cat).strip()
        if cat_str.upper() == "TOTAL":
            break
        summary["categories"].append({"category": cat_str,
                                       "total": 0, "awarded_grants": 0,
                                       "awarded_gifts": 0, "iadf_unrestricted": 0})
    return summary


def parse_burn_rate(ws):
    """Parse 'FY26 Balance & Burn Rate' sheet."""
    fund_sections = ["Awarded Grant","Awarded Gifts","Internal UChicago Grants","IADF/Unrestricted"]
    rows = []
    for r in range(3, ws.max_row + 1):
        cat = ws.cell(r, 1).value
        if not cat:
            continue
        rows.append({
            "fund":      fund_sections[0],
            "category":  str(cat).strip(),
            "budgeted":  float(ws.cell(r, 2).value or 0),
            "actuals":   float(ws.cell(r, 3).value or 0),
            "pacing":    ws.cell(r, 4).value,
        })
    return rows


def parse_forecast_changes(ws):
    """Parse '2a_Forecast Requested Changes'."""
    rows = []
    for r in range(3, ws.max_row + 1):
        narrative = ws.cell(r, 2).value
        if not narrative or str(narrative).strip() in ("", " "):
            continue
        amount = ws.cell(r, 4).value
        rows.append({
            "narrative":   str(narrative).strip(),
            "type":        str(ws.cell(r, 3).value or "").strip(),
            "amount":      float(amount) if amount and str(amount).strip() not in ("", " ") else 0.0,
            "quarter":     str(ws.cell(r, 5).value or "").strip(),
            "delivery":    str(ws.cell(r, 6).value or "").strip(),
        })
    return rows




def parse_non_personnel(wb):
    """
    Read non-personnel line items from 4a/4b/4c sheets.
    Category sections identified by ALL-CAPS headers in col E.
    Personnel/Fringe sections (rows < TRAVEL section) are skipped.
    Line items: col A = description, col B = total budget amount.
    Returns list of dicts: {category, description, amount, fund, sheet, workbook}
    """
    PERSONNEL_CATS = {"PERSONNEL (UCHICAGO)", "PERSONNEL (PEO)",
                      "FRINGE (UCHICAGO)", "FRINGE (PEO)"}
    SECTION_CATS   = {"TRAVEL", "PROFESSIONAL SERVICES", "MATERIALS AND SUPPLIES",
                      "INFORMATION TECHNOLOGY", "INFORMATIONAL TECHNOLOGY",
                      "SUBCONTRACTS", "OTHER GENERAL COSTS",
                      "TOTAL DIRECT COSTS", "INDIRECT COSTS",
                      "TOTAL BUDGET REQUEST", "TOTAL BUDGET"}

    def sheet_to_fund(sname):
        sl = sname.lower()
        if sl.startswith("4a"): return "Awarded Grants"
        if sl.startswith("4b"): return "Awarded Gifts"
        if sl.startswith("4c"): return "IADF"
        return sname

    results = []
    for sname in wb.sheetnames:
        if not re.match(r"^4[a-zA-Z_]", sname):
            continue
        ws  = wb[sname]
        fund = sheet_to_fund(sname)
        current_cat = None
        in_personnel = True  # skip until we hit TRAVEL or later

        for r in range(5, ws.max_row + 1):
            e_val = ws.cell(r, 5).value
            a_val = ws.cell(r, 1).value
            b_val = ws.cell(r, 2).value

            # Detect section header: col E is plain ALL-CAPS string
            if e_val and isinstance(e_val, str) and not e_val.startswith("="):
                e_str = e_val.strip().upper()
                if e_str in PERSONNEL_CATS:
                    in_personnel = True
                    current_cat  = None
                    continue
                if e_str in SECTION_CATS:
                    if e_str in ("TOTAL DIRECT COSTS","INDIRECT COSTS",
                                 "TOTAL BUDGET REQUEST","TOTAL BUDGET"):
                        break  # done
                    in_personnel = False
                    current_cat  = e_str.title()
                    continue

            if in_personnel or current_cat is None:
                continue

            # Resolve col A description (may be formula like =A46)
            desc = None
            if a_val and isinstance(a_val, str) and a_val.startswith("="):
                m = re.match(r"=\$?([A-Z]+)\$?(\d+)$", a_val.strip())
                if m:
                    ref_col = sum((ord(c)-64) for c in m.group(1))
                    ref_row = int(m.group(2))
                    ref_val = ws.cell(ref_row, ref_col).value
                    if ref_val and not str(ref_val).startswith("="):
                        desc = str(ref_val).strip()
            elif a_val and isinstance(a_val, str) and not a_val.startswith("="):
                desc = a_val.strip()

            if not desc or not desc.strip():
                continue

            # col B = total amount (plain number only)
            amount = float(b_val) if isinstance(b_val, (int, float)) and b_val > 0 else 0.0

            results.append({
                "category":    current_cat,
                "description": desc,
                "amount":      amount,
                "fund":        fund,
                "sheet":       sname,
            })

    return results

# ── Aggregate all workbooks ───────────────────────────────────────────────────
# Simple file-based cache — reloads only when workbook files change
_data_cache = {"data": None, "mtime_sum": -1}

def load_all_data():
    """Load data from all uploaded workbooks, cached until files change."""
    global _data_cache

    # Compute sum of all workbook modification times
    wb_paths  = list(find_workbooks())
    mtime_sum = sum(p.stat().st_mtime for p in wb_paths) if wb_paths else 0

    if _data_cache["data"] is not None and _data_cache["mtime_sum"] == mtime_sum:
        return _data_cache["data"]  # return cached copy

    # Cache miss — reload everything
    result = _load_all_data_uncached()
    _data_cache["data"]      = result
    _data_cache["mtime_sum"] = mtime_sum
    return result


def _load_all_data_uncached():
    """Actual workbook loading logic."""
    workbooks        = []
    all_expenses     = []
    all_personnel    = []
    all_forecast     = []
    all_budget_summaries = []
    all_fund_totals  = {}
    all_non_personnel = []

    for wb_path in find_workbooks():
        try:
            wb   = load_workbook(wb_path, data_only=True)
            fname        = wb_path.name
            project_name = fname.replace(".xlsx", "")

            wb_meta = {"file": fname, "project": project_name, "sheets": wb.sheetnames}
            workbooks.append(wb_meta)

            # Personnel actuals
            if "3_Personnel Allocation" in wb.sheetnames:
                rows = parse_personnel_actuals(wb["3_Personnel Allocation"])
                for r in rows:
                    r["workbook"] = fname
                all_personnel.extend(rows)

            # Personnel forecast — must use data_only=False so formula strings resolve
            for sname in wb.sheetnames:
                if "3a_Personnel" in sname or "Personnel Allocation Fore" in sname:
                    try:
                        wb_fc = load_workbook(wb_path, data_only=False)
                        rows = parse_personnel_forecast(wb_fc[sname])
                        for r in rows:
                            r["workbook"] = fname
                        all_forecast.extend(rows)
                    except Exception:
                        pass

            # Expense line items
            for sname in wb.sheetnames:
                if "Expense Line Item" in sname:
                    try:
                        rows = parse_expense_line_items(wb[sname])
                        for r in rows:
                            r["workbook"] = fname
                        all_expenses.extend(rows)
                    except Exception:
                        pass

            # Budget summary
            if "2_BudgetSummary" in wb.sheetnames:
                s = parse_budget_summary(wb["2_BudgetSummary"])
                s["workbook"] = fname
                all_budget_summaries.append(s)

            # Fund totals + non-personnel — load without data_only for real col B values
            try:
                wb_raw = load_workbook(wb_path, data_only=False)

                # Fund totals from 4x sheets
                fund_data = parse_fund_totals(wb_raw, fname)
                for fund_cat, vals in fund_data.items():
                    key = f"{project_name}|{fund_cat}"
                    if key not in all_fund_totals:
                        all_fund_totals[key] = {"budget": 0.0, "actuals": 0.0,
                                                 "project": project_name, "fund": fund_cat}
                    all_fund_totals[key]["budget"] += vals["budget"]

                # Non-personnel line items from 4x sheets
                np_rows = parse_non_personnel(wb_raw)
                for r in np_rows:
                    r["workbook"] = fname
                    r["project"]  = project_name
                all_non_personnel.extend(np_rows)

            except Exception:
                pass

        except Exception as e:
            pass  # Skip broken workbooks silently

    return {
        "workbooks":          workbooks,
        "expenses":           all_expenses,
        "personnel":          all_personnel,
        "forecast":           all_forecast,
        "budget_summaries":   all_budget_summaries,
        "fund_totals":        all_fund_totals,
        "non_personnel":      all_non_personnel,
    }


def strip_salary_data(data):
    """Remove salary/cost fields for non-admin users."""
    safe = json.loads(json.dumps(data))  # deep copy

    for p in safe.get("personnel", []):
        p.pop("base_salary", None)
        # Convert monthly_alloc to opaque percentages only (no $ values)

    return safe


def strip_forecast_data(data):
    """Remove forecast data for non-manager users."""
    safe = json.loads(json.dumps(data))
    safe.pop("forecast", None)
    safe.pop("forecast_changes", None)
    for s in safe.get("budget_summaries", []):
        # Only keep totals, not line-level detail
        s.pop("categories", None)
    return safe


# ── Routes ────────────────────────────────────────────────────────────────────

@app.route("/")
def index():
    return render_template("index.html")


# ── Auth ──────────────────────────────────────────────────────────────────────
@app.route("/api/login", methods=["POST"])
def login():
    pin = (request.get_json() or {}).get("pin", "")
    if pin == ADMIN_PIN:
        session["role"] = "admin"
        return jsonify({"role": "admin"})
    if pin == MANAGER_PIN:
        session["role"] = "manager"
        return jsonify({"role": "manager"})
    return jsonify({"error": "Invalid PIN"}), 401

@app.route("/api/logout", methods=["POST"])
def logout():
    session.pop("role", None)
    return jsonify({"ok": True})

@app.route("/api/me")
def me():
    return jsonify({"role": get_role()})


# ── Workbook upload ───────────────────────────────────────────────────────────
@app.route("/api/invalidate_cache", methods=["POST"])
def invalidate_cache():
    """Force cache refresh — called after uploads or edits."""
    global _data_cache
    _data_cache["data"]      = None
    _data_cache["mtime_sum"] = -1
    return jsonify({"ok": True})


@app.route("/api/upload", methods=["POST"])
@manager_required
def upload_workbook():
    if "file" not in request.files:
        return jsonify({"error": "No file provided"}), 400
    f = request.files["file"]
    if not f.filename.endswith(".xlsx"):
        return jsonify({"error": "Only .xlsx files accepted"}), 400
    dest = UPLOAD_FOLDER / f.filename
    f.save(dest)
    return jsonify({"ok": True, "filename": f.filename})

@app.route("/api/workbooks")
def list_workbooks():
    files = [{"name": p.name, "size": p.stat().st_size, "modified": p.stat().st_mtime}
             for p in find_workbooks()]
    return jsonify(files)


# ── Main data endpoint ────────────────────────────────────────────────────────
@app.route("/api/data")
def get_data():
    data = load_all_data()
    role = get_role()

    # Admin sees everything including salaries
    # All other roles see everything EXCEPT salary columns (stripped server-side)
    if role != "admin":
        data = strip_salary_data(data)
    # Forecast, non-personnel, etc. visible to all roles

    return jsonify(data)


@app.route("/api/non_personnel")
def get_non_personnel():
    """Return non-personnel line items from 4x sheets, filtered by role."""
    data = load_all_data()
    rows = data.get("non_personnel", [])
    # Filter to selected workbook if query param provided
    wb_filter = request.args.get("workbook")
    if wb_filter:
        rows = [r for r in rows if r.get("workbook") == wb_filter]
    # Amounts only visible to admin
    if not is_admin():
        for r in rows:
            r.pop("amount", None)
    return jsonify(rows)


# ── Summary / analytics ───────────────────────────────────────────────────────
@app.route("/api/summary")
def get_summary():
    data = load_all_data()
    role = get_role()

    # Actuals by category and month
    actuals_by_cat   = defaultdict(float)
    actuals_by_month = defaultdict(float)
    actuals_by_person= defaultdict(float)
    actuals_by_proj  = defaultdict(float)

    for exp in data["expenses"]:
        cat    = exp["expense_category"]
        month  = exp.get("month") or "Unknown"
        person = exp.get("employee") or "Unknown"
        proj   = exp.get("project_number") or "Unknown"
        amt    = exp["amount"]

        actuals_by_cat[cat]    += amt
        actuals_by_month[month]+= amt
        actuals_by_person[person] += amt
        actuals_by_proj[proj]  += amt

    # Personnel utilisation (percentages only, no $ unless admin)
    personnel_summary = []
    for p in data["personnel"]:
        avg_pct = sum(p["monthly_alloc"].values()) / 12 if p["monthly_alloc"] else 0
        row = {
            "name":    p["name"],
            "funding": p["funding_source"],
            "project": p["project_number"],
            "avg_alloc_pct": round(avg_pct, 4),
            "monthly": p["monthly_alloc"],
        }
        if role == "admin":
            row["base_salary"]  = p["base_salary"]
            row["monthly_cost"] = {
                m: round(p["base_salary"] * v, 2)
                for m, v in p["monthly_alloc"].items()
            }
        # budget totals and actuals visible to all roles (only base_salary restricted)
        personnel_summary.append(row)

    # Budget totals from all workbooks
    budget_totals = defaultdict(lambda: defaultdict(float))
    for bs in data["budget_summaries"]:
        for cat_row in bs.get("categories", []):
            c = cat_row["category"]
            budget_totals[c]["total"]           += cat_row["total"]
            budget_totals[c]["iadf"]            += cat_row["iadf_unrestricted"]
            budget_totals[c]["awarded_grants"]  += cat_row["awarded_grants"]

    total_actuals  = sum(actuals_by_cat.values())
    total_budget   = sum(v["total"] for v in budget_totals.values())
    pacing_pct     = round(total_actuals / total_budget * 100, 1) if total_budget else 0
    actuals_by_fund = defaultdict(float)
    for exp in data["expenses"]:
        fund = exp.get("funding_source") or "Unknown"
        actuals_by_fund[fund] += exp["amount"]
    
    fund_totals = data.get("fund_totals", {})

    def normalize_fund(name):
        fl = name.lower()
        if   "grant"    in fl:                          return "Awarded Grants"
        elif "gift"     in fl:                          return "Awarded Gifts"
        elif "iadf"     in fl or "unrestricted" in fl:  return "IADF"
        elif "internal" in fl or "uchicago"     in fl:  return "Internal"
        return name

    fund_summary = {
        "Awarded Grants": {"budget": 0.0, "actuals": 0.0, "projects": []},
        "Awarded Gifts":  {"budget": 0.0, "actuals": 0.0, "projects": []},
        "IADF":           {"budget": 0.0, "actuals": 0.0, "projects": []},
        "Internal":       {"budget": 0.0, "actuals": 0.0, "projects": []},
    }
    for key, vals in fund_totals.items():
        parts    = key.split("|", 1)
        proj     = parts[0]
        raw_fund = parts[1] if len(parts) > 1 else vals.get("fund", key)
        canon    = normalize_fund(raw_fund)
        if canon not in fund_summary:
            fund_summary[canon] = {"budget": 0.0, "actuals": 0.0, "projects": []}
        fund_summary[canon]["budget"]  += vals.get("budget", 0)
        fund_summary[canon]["actuals"] += vals.get("actuals", 0)
        if proj not in fund_summary[canon]["projects"]:
            fund_summary[canon]["projects"].append(proj)
    fund_summary = {k: v for k, v in fund_summary.items() if v["budget"] > 0}

    result = {
        "total_actuals":     round(total_actuals, 2),
        "total_budget":      round(total_budget, 2),
        "pacing_pct":        pacing_pct,
        "remaining":         round(total_budget - total_actuals, 2),
        "actuals_by_cat":    dict(actuals_by_cat),
        "actuals_by_month":  {k: round(v,2) for k,v in sorted(actuals_by_month.items())},
        "actuals_by_proj":   {k: round(v,2) for k,v in actuals_by_proj.items()},
        "actuals_by_fund":   {k: round(v,2) for k,v in actuals_by_fund.items()},
        "personnel":         personnel_summary,
        "budget_totals":     {k: dict(v) for k,v in budget_totals.items()},
        "fund_summary":      fund_summary,
    }

    # Forecast vs actual by category
    if role in ("admin", "manager"):
        forecast_by_cat = defaultdict(float)
        for frow in data["forecast"]:
            for month, val in frow["budgeted"].items():
                pass  # forecast is % allocation, not $ without salary
        result["actuals_by_person"] = {k: round(v,2) for k,v in actuals_by_person.items()}

    return jsonify(result)


# ── Expense data entry ────────────────────────────────────────────────────────
@app.route("/api/expense", methods=["POST"])
@manager_required
def add_expense():
    """
    Accept a new expense entry and write it into the workbook's
    'Expense Line Item' sheet.
    """
    body = request.get_json() or {}
    required = ["workbook", "project_number", "expense_category", "amount", "date"]
    for field in required:
        if not body.get(field):
            return jsonify({"error": f"Missing field: {field}"}), 400

    fname = body["workbook"]
    try:
        wb = open_workbook(fname, data_only=False)
    except FileNotFoundError:
        return jsonify({"error": "Workbook not found"}), 404

    # Find the Expense Line Item sheet
    el_sheet = None
    for sname in wb.sheetnames:
        if "Expense Line Item" in sname:
            el_sheet = wb[sname]
            break

    if el_sheet is None:
        return jsonify({"error": "Expense Line Item sheet not found in workbook"}), 400

    # Find the last non-empty row
    last_row = 1
    for r in range(1, el_sheet.max_row + 1):
        if el_sheet.cell(r, 1).value:
            last_row = r
    new_row = last_row + 1

    # Map canonical category back to workbook format
    reverse_cat_map = {v: k for k, v in CATEGORY_MAP.items()}
    raw_cat = reverse_cat_map.get(body["expense_category"], body["expense_category"])

    # Write the new row (matching Expense Line Item column order)
    el_sheet.cell(new_row, 1,  body.get("project_number", ""))
    el_sheet.cell(new_row, 2,  body.get("project_name", ""))
    el_sheet.cell(new_row, 8,  raw_cat)
    el_sheet.cell(new_row, 20, body.get("employee", ""))
    el_sheet.cell(new_row, 30, body.get("date", ""))
    el_sheet.cell(new_row, 31, float(body["amount"]))

    save_workbook(wb, fname)

    # Invalidate cache
    try:
        global _data_cache
        _data_cache["data"]      = None
        _data_cache["mtime_sum"] = -1
    except Exception:
        pass

    return jsonify({"ok": True, "row": new_row})


# ── Debug: inspect what the 3a sheet actually contains ───────────────────────
@app.route("/api/debug/forecast/<path:filename>")
@manager_required
def debug_forecast(filename):
    """
    Returns every name + funding_source the 3a sheet contains,
    plus the exact column headers found in row 3.
    Visit: http://localhost:5000/api/debug/forecast/YOUR_FILE.xlsx
    """
    try:
        wb = open_workbook(filename, data_only=True)
    except FileNotFoundError:
        return jsonify({"error": "Workbook not found"}), 404

    forecast_ws = None
    for sname in wb.sheetnames:
        if "3a_Personnel" in sname or "Personnel Allocation Fore" in sname:
            forecast_ws = wb[sname]
            break

    if forecast_ws is None:
        return jsonify({"error": "3a sheet not found", "sheets": wb.sheetnames}), 404

    # Row 1: project name
    row1 = [forecast_ws.cell(1, c).value for c in range(1, 5)]

    # Row 3: column headers
    headers = []
    for c in range(1, forecast_ws.max_column + 1):
        v = forecast_ws.cell(3, c).value
        if v:
            headers.append({"col": c, "value": str(v), "repr": repr(str(v))})

    # Rows 4+: person data — resolve cross-sheet formulas
    people = []
    for r in range(4, forecast_ws.max_row + 1):
        raw_name = forecast_ws.cell(r, 1).value
        raw_fund = forecast_ws.cell(r, 2).value
        if not raw_name:
            continue
        resolved_name = resolve_cell_value(forecast_ws, raw_name)
        resolved_fund = resolve_cell_value(forecast_ws, raw_fund)
        people.append({
            "row":       r,
            "name_raw":  repr(str(raw_name)),
            "name":      str(resolved_name or "").strip(),
            "fund_raw":  repr(str(raw_fund or "")),
            "fund":      str(resolved_fund or "").strip(),
        })

    return jsonify({
        "sheet_name": forecast_ws.title,
        "row1": row1,
        "headers_row3": headers,
        "people": people
    })


# ── Allocation update ─────────────────────────────────────────────────────────
@app.route("/api/allocation", methods=["PATCH"])
@manager_required
def update_allocation():
    """
    Update a personnel allocation percentage for a specific month
    in the 3a (forecast) sheet.
    """
    body = request.get_json() or {}
    required = ["workbook", "name", "funding_source", "month", "type", "value"]
    for field in required:
        if body.get(field) is None:
            return jsonify({"error": f"Missing: {field}"}), 400

    fname = body["workbook"]
    try:
        wb = open_workbook(fname, data_only=False)
    except FileNotFoundError:
        return jsonify({"error": "Workbook not found"}), 404

    # Find the forecast sheet
    forecast_ws = None
    for sname in wb.sheetnames:
        if "3a_Personnel" in sname or "Personnel Allocation Fore" in sname:
            forecast_ws = wb[sname]
            break

    if forecast_ws is None:
        return jsonify({"error": "3a sheet not found"}), 400

    # Parse header row (row 3)
    target_col = None
    header_prefix = "Budgeted " if body["type"] == "budgeted" else "Actual "
    for c in range(1, forecast_ws.max_column + 1):
        h = forecast_ws.cell(3, c).value
        if not h:
            continue
        s = str(h).strip()
        if s == header_prefix + body["month"]:
            target_col = c
            break

    if not target_col:
        return jsonify({"error": f"Column for {body['type']} {body['month']} not found"}), 404

    # Find the row — resolve formula references (='3_Personnel Allocation'!A2)
    # before comparing, since cells may contain cross-sheet formulas
    search_name = body["name"].strip().lower()
    search_fund = body["funding_source"].strip().lower()

    target_row = None
    candidates = []
    for r in range(4, forecast_ws.max_row + 1):
        raw_name = forecast_ws.cell(r, 1).value
        raw_fund = forecast_ws.cell(r, 2).value

        # Resolve any cross-sheet formula
        resolved_name = resolve_cell_value(forecast_ws, raw_name)
        resolved_fund = resolve_cell_value(forecast_ws, raw_fund)

        if not resolved_name:
            continue

        name_str = str(resolved_name).strip()
        fund_str = str(resolved_fund or "").strip()
        candidates.append(f"row {r}: name='{name_str}' fund='{fund_str}'")

        if name_str.lower() == search_name and fund_str.lower() == search_fund:
            target_row = r
            break

    if not target_row:
        return jsonify({
            "error": "Person not found in sheet",
            "searched_name": body["name"],
            "searched_fund": body["funding_source"],
            "sheet_rows": candidates[:20]
        }), 404

    new_value = float(body["value"]) / 100
    forecast_ws.cell(target_row, target_col).value = new_value

    # Also write back to 3_Personnel Allocation sheet if this is an Actual column
    if body["type"] == "actual":
        try:
            personnel_ws = None
            for sname in wb.sheetnames:
                if sname.strip() == "3_Personnel Allocation":
                    personnel_ws = wb[sname]
                    break

            if personnel_ws:
                # Find month column — headers are datetime objects in row 1
                month_col = None
                for c in range(1, personnel_ws.max_column + 1):
                    h = personnel_ws.cell(1, c).value
                    if h is None:
                        continue
                    parsed = parse_month_header(h)  # handles datetime and string
                    if parsed == body["month"]:
                        month_col = c
                        break

                if month_col:
                    # Find person row — match name AND funding source
                    # since same person can appear multiple times with different funding
                    search_fund_lower = body["funding_source"].strip().lower()
                    for r in range(2, personnel_ws.max_row + 1):
                        pname = personnel_ws.cell(r, 1).value
                        pfund = personnel_ws.cell(r, 4).value  # col D = Funding Source
                        if not pname:
                            continue
                        name_match = str(pname).strip().lower() == search_name
                        fund_match = str(pfund or "").strip().lower() == search_fund_lower
                        if name_match and fund_match:
                            personnel_ws.cell(r, month_col).value = new_value
                            break
        except Exception:
            pass  # 3a write succeeded; 3_Personnel write is best-effort

    save_workbook(wb, fname)

    # Invalidate cache so next load reflects the change
    try:
        global _data_cache
        _data_cache["data"]      = None
        _data_cache["mtime_sum"] = -1
    except Exception:
        pass

    return jsonify({"ok": True})


# ── Import expenses from uploaded sheet ───────────────────────────────────────
@app.route("/api/import_expenses", methods=["POST"])
@manager_required
def import_expenses():
    """
    Accept an .xlsx expense sheet upload.
    Parses rows using the same parse_expense_line_items logic.
    Matches rows to existing workbooks by project_number.
    Writes matched rows into the correct workbook's Expense Line Item sheet.
    Returns counts of rows added and workbooks matched.
    """
    if "file" not in request.files:
        return jsonify({"error": "No file provided"}), 400

    f = request.files["file"]
    if not f.filename.endswith(".xlsx"):
        return jsonify({"error": "Only .xlsx files accepted"}), 400

    # Save upload temporarily
    tmp_path = UPLOAD_FOLDER / ("_import_tmp_" + f.filename)
    f.save(tmp_path)

    try:
        wb_import = load_workbook(tmp_path, data_only=True)

        # Parse all expense rows from the import file
        imported_rows = []
        for sname in wb_import.sheetnames:
            try:
                rows = parse_expense_line_items(wb_import[sname])
                imported_rows.extend(rows)
            except Exception:
                pass

        if not imported_rows:
            return jsonify({"error": "No expense rows found in the uploaded file"}), 400

        # Build project_number -> workbook path map from existing workbooks
        proj_to_wb = {}
        for wb_path in find_workbooks():
            if wb_path.name.startswith("_import_tmp_"):
                continue
            try:
                wb_check = load_workbook(wb_path, data_only=True)
                for sname in wb_check.sheetnames:
                    if "Expense Line Item" in sname:
                        ws = wb_check[sname]
                        for r in range(2, ws.max_row + 1):
                            proj = ws.cell(r, 1).value
                            if proj and str(proj).strip():
                                proj_to_wb[str(proj).strip()] = wb_path
                                break
                # Also check Personnel sheet for project numbers
                if "3_Personnel Allocation" in wb_check.sheetnames:
                    ws_p = wb_check["3_Personnel Allocation"]
                    for r in range(2, min(ws_p.max_row + 1, 50)):
                        proj = ws_p.cell(r, 19).value  # col S
                        if proj and str(proj).strip():
                            proj_to_wb[str(proj).strip()] = wb_path
            except Exception:
                pass

        rows_added       = 0
        workbooks_matched = set()
        unmatched_projs  = set()

        # Group rows by target workbook
        wb_rows = {}
        for row in imported_rows:
            proj = row.get("project_number", "").strip()
            if not proj:
                continue
            target = proj_to_wb.get(proj)
            if target:
                wb_rows.setdefault(str(target), []).append(row)
                workbooks_matched.add(str(target))
            else:
                unmatched_projs.add(proj)

        # Write rows into each matched workbook
        reverse_cat_map = {v: k for k, v in CATEGORY_MAP.items()}
        for wb_path_str, rows in wb_rows.items():
            try:
                wb_dest = load_workbook(wb_path_str, data_only=False)
                el_sheet = None
                for sname in wb_dest.sheetnames:
                    if "Expense Line Item" in sname:
                        el_sheet = wb_dest[sname]
                        break
                if not el_sheet:
                    continue

                # Find last data row
                last_row = 1
                for r in range(1, el_sheet.max_row + 1):
                    if el_sheet.cell(r, 1).value:
                        last_row = r

                for row in rows:
                    last_row += 1
                    raw_cat = reverse_cat_map.get(row.get("expense_category",""), row.get("expense_category",""))
                    el_sheet.cell(last_row, 1,  row.get("project_number", ""))
                    el_sheet.cell(last_row, 2,  row.get("project_name", ""))
                    el_sheet.cell(last_row, 8,  raw_cat)
                    el_sheet.cell(last_row, 20, row.get("employee", ""))
                    el_sheet.cell(last_row, 30, row.get("date", ""))
                    el_sheet.cell(last_row, 31, float(row.get("amount", 0) or 0))
                    rows_added += 1

                wb_dest.save(wb_path_str)
            except Exception as e:
                pass

        # Invalidate cache
        global _data_cache
        _data_cache["data"]      = None
        _data_cache["mtime_sum"] = -1

        return jsonify({
            "ok":               True,
            "rows_added":       rows_added,
            "workbooks_matched": len(workbooks_matched),
            "unmatched_projects": list(unmatched_projs),
        })

    finally:
        try:
            tmp_path.unlink()
        except Exception:
            pass


if __name__ == "__main__":
    app.run(debug=True, port=5000)
