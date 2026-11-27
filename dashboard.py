#!/usr/bin/env python3
"""NGL Finance Dashboard — CFO/CEO edition.

Drop files in data/ → python dashboard.py → open output/dashboard.html
"""

import sys
import io
import json
from pathlib import Path
from datetime import datetime
import pandas as pd

DATA_DIR       = Path(__file__).parent / "data"
OUTPUT_DIR     = Path(__file__).parent / "output"
CHART_JS_LOCAL = Path(__file__).parent / "chartjs.min.js"
CHART_JS_CDN   = "https://cdn.jsdelivr.net/npm/chart.js@4.4.0/dist/chart.umd.min.js"

PLAN_UNITS = 1_000_000   # annual plan is in MNT millions
NGL_BANKS  = {"trade development bank", "tdb", "khan bank", "khanbank",
               "хаан банк", "худалдаа хөгжлийн банк"}
MN_MONTHS  = ["1-р сар", "2-р сар", "3-р сар", "4-р сар", "5-р сар", "6-р сар",
               "7-р сар", "8-р сар", "9-р сар", "10-р сар", "11-р сар", "12-р сар"]
EN_MONTHS  = ["Jan", "Feb", "Mar", "Apr", "May", "Jun",
               "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]

MONTH_KEY = {
    "january": (1, "Jan"), "february": (2, "Feb"), "march": (3, "Mar"),
    "april":   (4, "Apr"), "may":       (5, "May"), "june":  (6, "Jun"),
    "july":    (7, "Jul"), "august":    (8, "Aug"), "september": (9, "Sep"),
    "october": (10, "Oct"), "november": (11, "Nov"), "december": (12, "Dec"),
}

# Raw-data keywords whose values are NEGATIVE = inflow to NGL (sign-flipped for display)
INFLOW_KW = ["fund from", "income of export", "income various",
             "interest income", "ot income ("]

# Display category assignment (evaluated in order; first match wins)
CATEGORIES = [
    ("Internal funding", ["fund from"]),
    ("Inflows",          ["income of export", "income various",
                          "interest income", "ot income ("]),
    ("Stock",        ["stock"]),
    ("Fixed assets", ["fixed asset"]),
    ("Taxes",        ["tax"]),
    ("Loans",        ["loan"]),
    ("Labour",       ["labour", "social insurance"]),
    ("Opex",         ["light, power", "fuel expense", "kitchen expense",
                      "phone", "postal", "ot expense"]),
]

# Clean display names for known account codes
DISPLAY_NAMES = {
    "fund from iem":                          "IEM — internal funding",
    "fund from iepl":                         "IEPL — internal funding",
    "income of export":                       "Export income",
    "income various":                         "Other income",
    "interest income":                        "Interest income",
    "ot income (oyu tolgoi llc)":             "Oyu Tolgoi income",
    "ot expense (oyu tolgoi llc)":            "Oyu Tolgoi expense",
    "stock - fat collected":                  "Fat collection",
    "stock - uco collected":                  "UCO collection",
    "stock - production to export":           "Production to export",
    "tax- fat collection / 2024-2025 /":      "Fat collection tax",
    "tax - fat collection":                   "Fat collection tax",
    "tax - corporate income tax":             "Corporate income tax",
    "tax - wage deducted tax":                "Wage deducted tax",
    "fixed asset - gta inprovement, equipment": "Fixed assets & equipment",
    "fixed asset - gta improvement, equipment": "Fixed assets & equipment",
    "loan khanbank":                          "Loan – Khan Bank",
    "loan dbm leasing (+court cost)":         "Loan – DBM leasing",
    "loan to employees & others":             "Loans to employees",
    "labour cost - wage":                     "Wages & salaries",
    "labour cost - social insurance cost":    "Social insurance",
    "light, power, heating expense":          "Utilities (light/heat)",
    "fuel expense":                           "Fuel",
    "employee kitchen expense":               "Kitchen",
    "phone internet postal":                  "Communications",
}


# ---------------------------------------------------------------------------
# Utilities
# ---------------------------------------------------------------------------

def safe_float(v):
    try:
        f = float(v)
        return 0.0 if (f != f) else f   # NaN check
    except (TypeError, ValueError):
        return 0.0


def fmt_mnt(v, decimals=1):
    try:
        v = float(v)
        if v == 0:
            return "0"
        sign = "−" if v < 0 else ""
        av = abs(v)
        if av >= 1_000_000_000:
            return f"{sign}{av / 1_000_000_000:.{decimals}f}B"
        if av >= 1_000_000:
            return f"{sign}{av / 1_000_000:.{decimals}f}M"
        if av >= 1_000:
            return f"{sign}{av / 1_000:.0f}k"
        return f"{sign}{av:.0f}"
    except (TypeError, ValueError):
        return "—"


def fmt_usd(v, decimals=0):
    try:
        v = float(v)
        av = abs(v)
        sign = "−" if v < 0 else ""
        if av >= 1_000_000:
            return f"USD {sign}{av / 1_000_000:.2f}m"
        if av >= 1_000:
            return f"USD {sign}{av / 1_000:.{decimals}f}k"
        return f"USD {sign}{av:,.{decimals}f}"
    except (TypeError, ValueError):
        return "—"


def label_has(s, *kw):
    if not isinstance(s, str):
        return False
    sl = s.lower()
    return any(k.lower() in sl for k in kw)


def categorize(label):
    l = label.lower()
    for cat, kws in CATEGORIES:
        if any(k in l for k in kws):
            return cat
    return "Other"


def item_is_inflow(label):
    return any(k in label.lower() for k in INFLOW_KW)


def display_name(label):
    return DISPLAY_NAMES.get(label.lower(), label)


def find_col(df, *candidates):
    norm = {str(c).strip().lower(): c for c in df.columns}
    for cand in candidates:
        key = str(cand).strip().lower()
        if key in norm:
            return norm[key]
    for cand in candidates:
        key = str(cand).strip().lower()
        for col_key, col_name in norm.items():
            if key in col_key:
                return col_name
    return None


def clean_cols(df):
    df.columns = [" ".join(str(c).split()) for c in df.columns]
    return df


def open_excel(path):
    """Open an Excel file via BytesIO to avoid Windows file-lock conflicts."""
    with open(path, "rb") as f:
        return pd.ExcelFile(io.BytesIO(f.read()))


# ---------------------------------------------------------------------------
# File discovery
# ---------------------------------------------------------------------------

def _is_weekly(f):
    n = f.name.lower()
    return (any(k in n for k in ["budget", "actual"])
            and not any(k in n for k in ["annual", "plan_final", "bank"]))


def find_files():
    all_xlsx = list(DATA_DIR.glob("*.xlsx"))
    weekly = sorted([f for f in all_xlsx if _is_weekly(f)],
                    key=lambda f: f.stat().st_mtime)
    plan   = sorted([f for f in all_xlsx
                     if any(k in f.name.lower()
                            for k in ["annual_plan", "annual plan", "plan_final"])],
                    key=lambda f: f.stat().st_mtime)
    bank   = sorted([f for f in all_xlsx
                     if any(k in f.name.lower()
                            for k in ["bank_balance", "bank balance"])],
                    key=lambda f: f.stat().st_mtime)
    if not weekly:
        sys.exit("ERROR: No weekly budget/actual file found in data/")
    if not plan:
        sys.exit("ERROR: No annual plan file found in data/")
    if not bank:
        sys.exit("ERROR: No bank balance file found in data/")
    print(f"  Weekly files ({len(weekly)}):")
    for f in weekly:
        print(f"    {f.name}")
    print(f"  Plan : {plan[-1].name}")
    print(f"  Bank : {bank[-1].name}")
    return weekly, plan[-1], bank[-1]


def _col_info(path):
    """Return (col_label, sort_key) from filename."""
    stem = path.stem.lower().replace(" ", "_")
    import re
    # Week-level June files: "Jun 1–7", "Jun 1–14", "Jun 1–21"
    m = re.search(r"june_(\d{1,2})_actual", stem)
    if m:
        day = int(m.group(1))
        return f"Jun 1–{day}", (6, day)
    # Monthly files: full-month label e.g. "Jan 2026"
    parts = stem.split("_vs_")
    if len(parts) >= 2:
        actual_part = parts[1]
        for mk, (num, abbr) in MONTH_KEY.items():
            if mk in actual_part:
                return f"{abbr} 2026", (num, 0)
    return path.stem[:6], (99, 0)


# ---------------------------------------------------------------------------
# Raw actual sheet parser (col 0=label, col 1=actual, col 2=budget, col 4=explanation)
# ---------------------------------------------------------------------------

def parse_raw_sheet(path):
    """Read the raw Actual sheet: returns ({label: {actual, budget}}, {label: note}, sheet)."""
    xl = open_excel(path)
    # Prefer a dedicated "[Month] Actual" sheet over "Budget vs Actual Summary"
    actual_sheets = [s for s in xl.sheet_names if "actual" in s.lower()]
    non_summary   = [s for s in actual_sheets
                     if "summary" not in s.lower() and "budget" not in s.lower()]
    sheet = non_summary[0] if non_summary else (actual_sheets[0] if actual_sheets else xl.sheet_names[0])
    df = clean_cols(pd.read_excel(path, sheet_name=sheet, header=0))
    df = df.dropna(how="all")
    if df.shape[1] < 2:
        return {}, {}, sheet

    label_col  = df.columns[0]
    actual_col = df.columns[1]

    # Detect explanation column before assigning budget_col.
    # 5-col format (Jan/Feb/Mar/Jun files): label, actual, budget, diff, Explanation
    # 4-col format (Apr/May/Jun files, updated): label, actual, budget, Explanation (unnamed header)
    # 3-col format (older Apr/May files): label, actual, Explanation (no budget col)
    expl_col   = find_col(df, "Explanation", "Тайлбар", "Note")
    if expl_col is None and df.shape[1] == 3:
        # The third column is explanations, not budget
        expl_col   = df.columns[2]
        budget_col = None
    elif expl_col is None and df.shape[1] == 4:
        # Budget is the 3rd column; the 4th is explanations with a blank/unnamed header
        budget_col = df.columns[2]
        expl_col   = df.columns[3]
    else:
        budget_col = df.columns[2] if df.shape[1] > 2 else None

    # Row labels that are aggregation/total rows, not line items
    SKIP_LABELS = {"cash", "total", "net", "net cash", "opening balance",
                   "closing balance", "total cash flow", "sub total", "subtotal"}

    rows  = {}
    notes = {}
    for _, row in df.iterrows():
        lbl = " ".join(str(row.get(label_col, "")).split()).strip()
        if not lbl or lbl.lower() in ("nan", "none", "account code"):
            continue
        ll = lbl.lower()
        if ll in SKIP_LABELS:
            continue
        # Skip any aggregate row that starts with "total" or "grand total"
        if ll.startswith(("total ", "grand total", "total\t")):
            continue
        actual = safe_float(row.get(actual_col, 0))
        budget = safe_float(row.get(budget_col, 0)) if budget_col else 0
        rows[lbl] = {"actual": actual, "budget": budget}
        if expl_col:
            note = " ".join(str(row.get(expl_col, "")).split()).strip()
            if note and note.lower() not in ("nan", "none", ""):
                notes[lbl] = note

    return rows, notes, sheet


def parse_june_budget(path):
    """Read the June Budget sheet: returns {label: budget_value}."""
    xl = open_excel(path)
    sheet = next((s for s in xl.sheet_names if "budget" in s.lower()
                  and "actual" not in s.lower() and "summary" not in s.lower()), None)
    if not sheet:
        return {}
    df = clean_cols(pd.read_excel(path, sheet_name=sheet, header=0))
    df = df.dropna(how="all")
    label_col  = df.columns[0]
    budget_col = df.columns[1] if df.shape[1] > 1 else None
    out = {}
    for _, row in df.iterrows():
        lbl = " ".join(str(row.get(label_col, "")).split()).strip()
        if not lbl or lbl.lower() in ("nan", "none", "account code"):
            continue
        out[lbl] = safe_float(row.get(budget_col, 0)) if budget_col else 0
    print(f"    June budget items: {len(out)}")
    return out


# ---------------------------------------------------------------------------
# Line-item table builder
# ---------------------------------------------------------------------------

def parse_line_items(all_weekly):
    """
    Read all weekly files.  Returns:
      col_headers  : list of str  e.g. ['Jan','Feb','Mar','Apr','May','Jun 7','Jun 14','Jun 21']
      col_meta     : list of (sort_key, label)
      jun_budget   : {raw_label: budget_float}
      rows         : list of {label, display, category, is_inflow,
                               actuals[n], budgets[n], note}
    """
    col_data  = []   # list of (sort_key, col_label, rows_dict, notes_dict)
    jun_budget = {}
    most_recent_june = None

    for path in all_weekly:
        col_label, sort_key = _col_info(path)
        rows, notes, sheet = parse_raw_sheet(path)
        col_data.append((sort_key, col_label, rows, notes))
        print(f"    {col_label:10s} <- {path.name} [{sheet}] ({len(rows)} rows, {len(notes)} notes)")
        if sort_key[0] == 6:
            most_recent_june = path

    # Sort columns chronologically
    col_data.sort(key=lambda x: x[0])
    col_headers = [x[1] for x in col_data]

    # June full-month budget from most recent June file
    if most_recent_june:
        jun_budget = parse_june_budget(most_recent_june)

    # Collect all unique labels across all files; build latest note per label
    # (iterate chronologically so the most recent file's note wins)
    all_labels   = {}
    latest_notes = {}
    for _, _, rows, notes in col_data:
        for lbl in rows:
            if lbl not in all_labels:
                all_labels[lbl] = None
        for lbl, note in notes.items():
            if note:
                latest_notes[lbl] = note

    # Build row objects
    result_rows = []
    for lbl in all_labels:
        inflow = item_is_inflow(lbl)
        actuals = []
        budgets = []
        for _, _, rows, _ in col_data:
            entry = rows.get(lbl, {"actual": 0, "budget": 0})
            a = entry["actual"]
            b = entry["budget"]
            # Flip sign for inflows (negative raw = positive received)
            actuals.append(-a if inflow else a)
            budgets.append(-b if inflow else b)

        # Jun budget from the dedicated budget sheet (prefer over raw budget col)
        jb_raw = jun_budget.get(lbl, None)
        jb = (-jb_raw if (inflow and jb_raw is not None) else jb_raw) if jb_raw is not None else budgets[-1]

        result_rows.append({
            "label":    lbl,
            "display":  display_name(lbl),
            "category": categorize(lbl),
            "is_inflow": inflow,
            "actuals":  actuals,
            "budgets":  budgets,
            "jun_budget": abs(jb) if jb is not None else 0,
            "note":     latest_notes.get(lbl, ""),
        })

    # Sort rows: by category order, then by display name
    cat_order = {c: i for i, (c, _) in enumerate(CATEGORIES)}
    cat_order["Other"] = 99
    result_rows.sort(key=lambda r: (cat_order.get(r["category"], 99), r["display"]))

    return {
        "col_headers":   col_headers,
        "col_sort_keys": [x[0] for x in col_data],   # (month_num, day) per column
        "jun_budget":    jun_budget,
        "rows":          result_rows,
        "last_period":   col_headers[-1] if col_headers else "—",
    }


# ---------------------------------------------------------------------------
# Annual plan parser
# ---------------------------------------------------------------------------

def parse_annual_plan(path):
    try:
        xl = open_excel(path)
    except PermissionError:
        print(f"    WARNING: {path.name} is locked (close it in Excel/OneDrive and rerun to update P&L section)")
        return {"vt": {}, "monthly": {}, "file": path.name}
    out = {"vt": {}, "monthly": {}, "file": path.name}

    vt_sheet = next((s for s in xl.sheet_names if "variance" in s.lower()), None)
    if vt_sheet:
        for hr in range(5):
            df = clean_cols(pd.read_excel(path, sheet_name=vt_sheet, header=hr))
            plan_col   = find_col(df, "2026 Төлөвлөгөө", "Plan", "Төлөвлөгөө")
            actual_col = find_col(df, "2026 Гүйцэтгэл", "Performance", "Actual", "Гүйцэтгэл")
            if plan_col and actual_col:
                en_col = (find_col(df, "Indicator (English)", "Indicator")
                          or (df.columns[2] if len(df.columns) > 2 else df.columns[1]))
                for _, row in df.iterrows():
                    lbl = " ".join(str(row.get(en_col, "")).split()).strip()
                    if not lbl or lbl.lower() in ("nan", "none"):
                        continue
                    p = safe_float(row.get(plan_col,   0)) * PLAN_UNITS
                    a = safe_float(row.get(actual_col, 0)) * PLAN_UNITS
                    out["vt"][lbl] = {"plan": p, "actual": a, "variance": a - p}
                keys_safe = [k.encode("ascii", "replace").decode()
                             for k in list(out["vt"].keys())[:5]]
                print(f"    Variance tracker: {len(out['vt'])} rows -> {keys_safe}")
                break

    iscf_sheet = next(
        (s for s in xl.sheet_names if "IS" in s and "CF" in s),
        next((s for s in xl.sheet_names if "2026" in s), None)
    )
    if iscf_sheet:
        for hr in range(5):
            df = clean_cols(pd.read_excel(path, sheet_name=iscf_sheet, header=hr))
            month_cols = []
            for mn in MN_MONTHS:
                col = find_col(df, mn)
                month_cols.append(col)
            if not any(c is not None for c in month_cols):
                continue
            en_col = (find_col(df, "Indicator (English)", "Indicator")
                      or (df.columns[2] if len(df.columns) > 2 else df.columns[1]))

            def monthly_row(*kw):
                for _, row in df.iterrows():
                    if label_has(str(row.get(en_col, "")), *kw):
                        return [safe_float(row.get(mc, 0)) * PLAN_UNITS if mc else 0
                                for mc in month_cols]
                return [0] * 12

            cogs          = monthly_row("TOTAL COGS", "НИЙТ ББӨ")
            opex          = monthly_row("TOTAL OPERATING EXPENSES", "TOTAL OPEX", "Total OpEx")
            finance_costs = monthly_row("TOTAL FINANCE COSTS", "НИЙТ САНХҮҮГИЙН ЗАРДАЛ")
            out["monthly"] = {
                "labels":        EN_MONTHS,
                "revenue":       monthly_row("TOTAL REVENUE", "НИЙТ БОРЛУУЛАЛТ", "Total Revenue"),
                "gross_profit":  monthly_row("GROSS PROFIT", "Gross Profit"),
                "opex":          opex,
                "net_profit":    monthly_row("NET PROFIT", "ЦЭВЭР АШИГ", "Net Profit"),
                "investments":   monthly_row("Fixed asset purchase", "Үндсэн хөрөнгө худалдан авалт"),
                "total_costs":   [c + o + f for c, o, f in zip(cogs, opex, finance_costs)],
            }
            break

    return out


def vt(vt_dict, *kw):
    for lbl, v in vt_dict.items():
        if label_has(lbl, *kw):
            return v
    return {"plan": 0, "actual": 0, "variance": 0}


# ---------------------------------------------------------------------------
# Bank parser
# ---------------------------------------------------------------------------

def parse_bank(path):
    xl = open_excel(path)
    detail = next(
        (s for s in xl.sheet_names if any(k in s.lower() for k in ["group", "mn", "detail"])),
        xl.sheet_names[-1]
    )
    for hr in range(5):
        df = clean_cols(pd.read_excel(path, sheet_name=detail, header=hr))
        entity_col = find_col(df, "Entity", "Аж ахуйн нэгж")
        bank_col   = find_col(df, "BANK", "Bank", "Банк")
        ccy_col    = find_col(df, "Currency", "Валют")
        bal_col    = find_col(df, "Balance in original currency", "Balance")
        mnt_col    = find_col(df, "Converted balance in MNT", "MNT")
        usd_col    = find_col(df, "Converted balance in USD", "USD")
        if not (entity_col and bank_col):
            continue
        accounts = []
        for _, row in df.iterrows():
            entity = str(row.get(entity_col, "")).strip().upper()
            bank   = str(row.get(bank_col,   "")).strip()
            if entity != "NGL":
                continue
            if not any(nb in bank.lower() for nb in NGL_BANKS):
                continue
            ccy      = str(row.get(ccy_col, "MNT")).strip() if ccy_col else "MNT"
            bal_orig = safe_float(row.get(bal_col, 0)) if bal_col else 0
            bal_mnt  = safe_float(row.get(mnt_col, 0)) if mnt_col else 0
            bal_usd  = safe_float(row.get(usd_col, 0)) if usd_col else 0
            accounts.append({"bank": bank, "ccy": ccy,
                             "bal_orig": bal_orig, "bal_mnt": bal_mnt, "bal_usd": bal_usd})
        if accounts:
            total_mnt = sum(a["bal_mnt"] for a in accounts)
            total_usd = sum(a["bal_usd"] for a in accounts)
            print(f"    NGL accounts: {len(accounts)}  MNT={total_mnt:,.0f}  USD={total_usd:,.2f}")
            return {"accounts": accounts, "total_mnt": total_mnt, "total_usd": total_usd,
                    "file": path.name}
        break
    return {"accounts": [], "total_mnt": 0, "total_usd": 0, "file": path.name}


# ---------------------------------------------------------------------------
# KPI helpers — computed from the line-item table
# ---------------------------------------------------------------------------

def period_kpis(tbl, col_idx):
    """Compute total in / out / net for a given column index."""
    total_in = total_out = 0
    for r in tbl["rows"]:
        val = r["actuals"][col_idx] if col_idx < len(r["actuals"]) else 0
        if r["is_inflow"]:
            total_in  += val
        else:
            total_out += val
    return total_in, total_out, total_in - total_out


# ---------------------------------------------------------------------------
# Alert builder
# ---------------------------------------------------------------------------

def build_alerts(tbl, idx=None):
    """Return list of alert dicts sorted by impact (abs MNT variance).

    idx selects which period to evaluate: an int column index, "ytd" for a
    cumulative Jan-to-latest view, or None (default) for the latest column —
    which keeps using the dedicated full-month budget sheet for pacing.
    """
    alerts = []
    last = len(tbl["col_headers"]) - 1  # most recent column
    if idx is None:
        idx = last
    is_latest = (idx == last)
    period_label = ("YTD (" + tbl["col_headers"][0] + "–" + tbl["col_headers"][last] + ")"
                    if idx == "ytd" else tbl["col_headers"][idx])
    budget_kind  = "YTD budget" if idx == "ytd" else "full-month budget"

    # Full-month column indexes (day == 0) for catch-up payment detection
    sort_keys        = tbl.get("col_sort_keys", [])
    full_month_idxs  = [i for i, sk in enumerate(sort_keys) if sk[1] == 0]
    # Last 2 full-month columns before the evaluated period
    before            = last if idx == "ytd" else idx
    recent_fm_idxs    = [i for i in full_month_idxs if i < before][-2:]

    for r in tbl["rows"]:
        if idx == "ytd":
            actual = sum(r["actuals"])
            budget = sum(r["budgets"])
        else:
            actual = r["actuals"][idx] if idx < len(r["actuals"]) else 0
            budget = r["jun_budget"] if is_latest else (r["budgets"][idx] if idx < len(r["budgets"]) else 0)
        note   = r.get("note", "")

        if budget == 0 and actual == 0:
            continue

        # Unbudgeted: no budget but actual spend/receipt
        if budget == 0 and actual != 0:
            if r["category"] == "Internal funding":
                # Expected intercompany transfers — show as info, not warning
                alerts.append({
                    "sev":    "info",
                    "impact": actual,
                    "label":  r["display"],
                    "cat":    r["category"],
                    "text":   f"{fmt_mnt(actual)} MNT received in {period_label} — intercompany capital transfer",
                    "tag":    "Internal funding",
                    "note":   note,
                })
            else:
                alerts.append({
                    "sev":    "warn",
                    "impact": abs(actual),
                    "label":  r["display"],
                    "cat":    r["category"],
                    "text":   f"{fmt_mnt(actual)} MNT in {period_label} — no budget set (unbudgeted item)",
                    "tag":    "Unbudgeted",
                    "note":   note,
                })
            continue

        if actual == 0 and budget > 0:
            # Revenue miss: inflow expected but nothing received
            if r["is_inflow"]:
                alerts.append({
                    "sev":    "crit",
                    "impact": budget,
                    "label":  r["display"],
                    "cat":    r["category"],
                    "text":   (f"0 received in {period_label} vs {fmt_mnt(budget)} MNT {budget_kind} — "
                               f"100% shortfall"),
                    "tag":    "Revenue miss",
                    "note":   note,
                })
            continue

        if budget == 0:
            continue

        pct = (actual - budget) / budget * 100

        # Over budget (bad for costs, bad for income shortfalls)
        if r["is_inflow"]:
            if pct < -20:   # received less than 80% of expected inflow
                alerts.append({
                    "sev":    "crit" if pct < -50 else "warn",
                    "impact": abs(actual - budget),
                    "label":  r["display"],
                    "cat":    r["category"],
                    "text":   (f"{fmt_mnt(actual)} received in {period_label} vs {fmt_mnt(budget)} {budget_kind} "
                               f"({100 + pct:.0f}% of target)"),
                    "tag":    "Shortfall",
                    "note":   note,
                })
        else:
            if pct > 15:    # spending more than 115% of budget
                # Catch-up detection: flag if prior 1-2 full months had zero actual
                prior_zeros = [
                    tbl["col_headers"][i] for i in recent_fm_idxs
                    if i < len(r["actuals"]) and r["actuals"][i] == 0
                ]
                catch_up = (f" — zero in {', '.join(prior_zeros)}, possible catch-up payment"
                            if prior_zeros else "")
                alerts.append({
                    "sev":    "crit" if pct > 50 else "warn",
                    "impact": abs(actual - budget),
                    "label":  r["display"],
                    "cat":    r["category"],
                    "text":   (f"{fmt_mnt(actual)} spent in {period_label} vs {fmt_mnt(budget)} {budget_kind} "
                               f"(+{pct:.0f}% over{catch_up})"),
                    "tag":    "Over budget",
                    "note":   note,
                })

    alerts.sort(key=lambda a: (-a["impact"], a["sev"]))
    return alerts


# ---------------------------------------------------------------------------
# Period view builder — cockpit + alerts for one selectable period
# ---------------------------------------------------------------------------

def _cockpit_dynamic_html(total_in, in_bgt, card_in_cls, tag_in_cls, tag_in_txt,
                           total_out, out_bgt, card_out_cls, tag_out_cls, tag_out_txt,
                           net, net_bgt, card_net_cls, net_color,
                           internal_funding_fmt, internal_funding_detail):
    return (
        f'<div class="card {card_in_cls}">'
        f'<div class="lbl">Cash inflows</div>'
        f'<div class="val">{fmt_mnt(total_in)}</div>'
        f'<div class="sub">Budget: {fmt_mnt(in_bgt)} MNT</div>'
        f'<div class="tag {tag_in_cls}">{tag_in_txt}</div>'
        f'</div>'
        f'<div class="card {card_out_cls}">'
        f'<div class="lbl">Cash outflows</div>'
        f'<div class="val">{fmt_mnt(total_out)}</div>'
        f'<div class="sub">Budget: {fmt_mnt(out_bgt)} MNT</div>'
        f'<div class="tag {tag_out_cls}">{tag_out_txt}</div>'
        f'</div>'
        f'<div class="card {card_net_cls}">'
        f'<div class="lbl">Net cash flow</div>'
        f'<div class="val {net_color}">{fmt_mnt(net)}</div>'
        f'<div class="sub">Budget: {fmt_mnt(net_bgt)} MNT</div>'
        f'</div>'
        f'<div class="card">'
        f'<div class="lbl">Internal funding received</div>'
        f'<div class="val" style="color:var(--plan)">{internal_funding_fmt}</div>'
        f'<div class="sub">{internal_funding_detail}</div>'
        f'</div>'
    )


def build_period_view(tbl, idx):
    """Build the cockpit + alerts data for one selectable period.

    idx: an int column index (a single month), or "ytd" for a cumulative
    Jan-to-latest view. Returns a dict consumed both for the initial
    server-rendered page and as JSON for the client-side period switcher.
    """
    last = len(tbl["col_headers"]) - 1
    is_latest = (idx == last)

    if idx == "ytd":
        label = f"YTD ({tbl['col_headers'][0]}–{tbl['col_headers'][last]})"
        total_in = total_out = 0.0
        for r in tbl["rows"]:
            v = sum(r["actuals"])
            if r["is_inflow"]:
                total_in += v
            else:
                total_out += v
        in_bgt  = sum(sum(r["budgets"]) for r in tbl["rows"] if r["is_inflow"])
        out_bgt = sum(sum(r["budgets"]) for r in tbl["rows"] if not r["is_inflow"])
    else:
        label = tbl["col_headers"][idx]
        total_in, total_out, _ = period_kpis(tbl, idx)
        if is_latest:
            in_bgt  = sum(r["jun_budget"] for r in tbl["rows"] if r["is_inflow"])
            out_bgt = sum(r["jun_budget"] for r in tbl["rows"] if not r["is_inflow"])
        else:
            in_bgt  = sum(r["budgets"][idx] for r in tbl["rows"]
                          if r["is_inflow"] and idx < len(r["budgets"]))
            out_bgt = sum(r["budgets"][idx] for r in tbl["rows"]
                          if not r["is_inflow"] and idx < len(r["budgets"]))

    net     = total_in - total_out
    net_bgt = in_bgt - out_bgt

    # Internal funding breakdown for this period
    int_funding_rows = [r for r in tbl["rows"] if r["category"] == "Internal funding"]
    if idx == "ytd":
        funding_value = lambda r: sum(r["actuals"])
    else:
        funding_value = lambda r: r["actuals"][idx] if idx < len(r["actuals"]) else 0
    int_funding_total = sum(funding_value(r) for r in int_funding_rows)
    int_funding_parts = [
        f"{r['display'].split('—')[0].strip()}: {fmt_mnt(funding_value(r))}"
        for r in int_funding_rows if funding_value(r) != 0
    ]
    internal_funding_fmt    = fmt_mnt(int_funding_total) if int_funding_total else "—"
    internal_funding_detail = (" &nbsp;|&nbsp; ".join(int_funding_parts)
                                if int_funding_parts else "No transfers this period")

    in_pct  = total_in / in_bgt * 100 if in_bgt else 0
    out_pct = total_out / out_bgt * 100 if out_bgt else 0
    card_in_cls  = "card-crit" if in_pct < 20 else ("card-warn" if in_pct < 60 else "card-ok")
    card_out_cls = "card-ok" if out_pct < 60 else ("card-warn" if out_pct < 90 else "card-crit")
    card_net_cls = "card-warn" if net < 0 else "card-ok"
    net_color    = "v-bad" if net < 0 else "v-good"
    tag_in_txt   = f"{in_pct:.0f}% of budget received" if in_bgt else "No budget reference"
    tag_in_cls   = "tag-crit" if in_pct < 20 else ("tag-warn" if in_pct < 60 else "tag-ok")
    tag_out_txt  = f"{out_pct:.0f}% of budget used" if out_bgt else "No budget reference"
    tag_out_cls  = "tag-ok" if out_pct < 60 else ("tag-warn" if out_pct < 85 else "tag-crit")

    cockpit_html = _cockpit_dynamic_html(
        total_in, in_bgt, card_in_cls, tag_in_cls, tag_in_txt,
        total_out, out_bgt, card_out_cls, tag_out_cls, tag_out_txt,
        net, net_bgt, card_net_cls, net_color,
        internal_funding_fmt, internal_funding_detail,
    )

    alerts = build_alerts(tbl, idx)
    if idx == "ytd":
        alerts_period_text = f"comparing {label} cumulative actuals vs cumulative budget"
    elif is_latest:
        alerts_period_text = f"comparing {label} MTD actuals vs full {label} budget"
    else:
        alerts_period_text = f"comparing {label} actuals vs {label} budget"

    return {
        "label":              label,
        "cockpit_html":       cockpit_html,
        "n_alerts":           len(alerts),
        "alerts_html":        _alerts_html(alerts),
        "alerts_period_text": alerts_period_text,
    }


# ---------------------------------------------------------------------------
# HTML table builder
# ---------------------------------------------------------------------------

def cell_cls(actual, budget, is_inflow):
    """Return cell CSS class based on variance."""
    if budget == 0 and actual == 0:
        return "cz"         # zero — grey
    if budget == 0 and actual != 0:
        return "cy"         # unbudgeted — amber
    pct = (actual - budget) / abs(budget) * 100
    if is_inflow:
        # More received = good
        return "cg" if pct >= -10 else ("cr" if pct < -25 else "co")
    else:
        # Less spent = good
        return "cg" if pct <= 10 else ("cr" if pct > 25 else "co")


# Groups: (display title, list of category names that belong here)
TABLE_GROUPS = [
    ("Internal funding",
     ["Internal funding"],
     "Capital transfers received from IEM and IEPL — intercompany funding"),
    ("Revenue & inflows",
     ["Inflows"],
     "External revenue — export proceeds, OT income, other income"),
    ("Production costs",
     ["Stock", "Labour"],
     "Direct cost of collecting and processing tallow and UCO"),
    ("Overhead & operating expenses",
     ["Opex", "Other"],
     "Ongoing business support costs — utilities, fuel, rent, maintenance, communications"),
    ("Financing & obligations",
     ["Loans", "Fixed assets", "Taxes"],
     "Capital expenditure, debt service, and tax payments"),
]


def _make_table(group_rows, headers, title, subtitle, show_jun_budget=True):
    """Build one sub-table for a group of rows."""
    if not group_rows:
        return ""

    th_cells = "".join(f'<th class="num">{h}</th>' for h in headers)
    if show_jun_budget:
        th_cells += '<th class="num bgt-col">Jun 2026 budget</th>'

    html  = f'<div class="tbl-group-header"><span class="tbl-group-title">{title}</span>'
    html += f'<span class="tbl-group-sub">{subtitle}</span></div>'
    html += '<div class="ft-wrap">'
    html += '<table class="ft">'
    html += (
        "<thead><tr>"
        '<th class="col-item2">Line item</th>'
        + th_cells +
        "</tr></thead><tbody>"
    )

    for r in group_rows:
        actuals   = r["actuals"]
        budgets   = r["budgets"]
        jun_b     = r["jun_budget"]
        is_inflow = r["is_inflow"]

        td_vals = ""
        for i, (a, b) in enumerate(zip(actuals, budgets)):
            cls = cell_cls(a, b, is_inflow)
            txt = fmt_mnt(a) if a != 0 else "—"
            actual_attr = f"{a:,.0f} MNT"
            budget_attr = f"{b:,.0f} MNT" if b else "not set"
            td_vals += (f'<td class="num {cls}" data-actual="{actual_attr}" '
                        f'data-budget="{budget_attr}">{txt}</td>')

        jb_cell = ""
        if show_jun_budget:
            jb_txt = fmt_mnt(jun_b) if jun_b != 0 else "—"
            jb_cell = f'<td class="num bgt-col">{jb_txt}</td>'

        html += (
            f"<tr>"
            f'<td class="col-item2">{r["display"]}'
            f'<span class="item-cat">{r["category"]}</span></td>'
            f"{td_vals}{jb_cell}</tr>"
        )

    # Subtotal row
    n = len(headers)
    sums    = [sum(r["actuals"][i] for r in group_rows) for i in range(n)]
    jun_sum = sum(r["jun_budget"] for r in group_rows)
    td_sums = "".join(
        f'<td class="num tot">{fmt_mnt(s) if s != 0 else "—"}</td>'
        for s in sums
    )
    jb_sum = (f'<td class="num tot bgt-col">{fmt_mnt(jun_sum) if jun_sum else "—"}</td>'
              if show_jun_budget else "")
    html += (
        f"<tr class='total-row'>"
        f'<td class="col-item2 tot">{title} — subtotal</td>'
        f"{td_sums}{jb_sum}</tr>"
    )

    html += "</tbody></table></div>"
    return html


def build_split_tables_html(tbl, show_jun_budget=True):
    headers   = tbl["col_headers"]
    all_rows  = tbl["rows"]
    n         = len(headers)

    # Index rows by category for quick lookup
    by_cat = {}
    for r in all_rows:
        by_cat.setdefault(r["category"], []).append(r)

    html = ""
    group_sums = []   # track per-group totals for the net summary

    for title, cats, subtitle in TABLE_GROUPS:
        group_rows = []
        for cat in cats:
            group_rows.extend(by_cat.get(cat, []))
        if not group_rows:
            continue
        html += _make_table(group_rows, headers, title, subtitle, show_jun_budget)
        html += "<br>"
        grp_sums = [sum(r["actuals"][i] for r in group_rows) for i in range(n)]
        is_inflow_grp = any(r["is_inflow"] for r in group_rows)
        group_sums.append((title, grp_sums, is_inflow_grp))

    # Net cash flow summary bar
    in_row  = [0.0] * n
    out_row = [0.0] * n
    for r in all_rows:
        for i, a in enumerate(r["actuals"]):
            if r["is_inflow"]:
                in_row[i] += a
            else:
                out_row[i] += a
    net_row = [in_row[i] - out_row[i] for i in range(n)]

    in_bgt  = sum(r["jun_budget"] for r in all_rows if r["is_inflow"])
    out_bgt = sum(r["jun_budget"] for r in all_rows if not r["is_inflow"])
    net_bgt = in_bgt - out_bgt

    def net_cell(v):
        cls = "v-good" if v >= 0 else "v-bad"
        return f'<td class="num net-sum {cls}">{fmt_mnt(v) if v != 0 else "—"}</td>'

    th = "".join(f'<th class="num">{h}</th>' for h in headers)
    bgt_th = f'<th class="num bgt-col">Jun 2026 budget</th>' if show_jun_budget else ""
    in_cells  = "".join(f'<td class="num">{fmt_mnt(v) if v else "—"}</td>' for v in in_row)
    out_cells = "".join(f'<td class="num">{fmt_mnt(v) if v else "—"}</td>' for v in out_row)
    net_cells = "".join(net_cell(v) for v in net_row)
    in_bgt_c  = f'<td class="num bgt-col">{fmt_mnt(in_bgt)}</td>' if show_jun_budget else ""
    out_bgt_c = f'<td class="num bgt-col">{fmt_mnt(out_bgt)}</td>' if show_jun_budget else ""
    net_bgt_c = f'<td class="num bgt-col">{fmt_mnt(net_bgt)}</td>' if show_jun_budget else ""

    html += (
        '<div class="tbl-group-header">'
        '<span class="tbl-group-title">Net cash flow summary</span>'
        '<span class="tbl-group-sub">All periods — inflows minus total outflows</span>'
        '</div>'
        '<div class="ft-wrap">'
        '<table class="ft">'
        f'<thead><tr><th class="col-item2">Category</th>{th}{bgt_th}</tr></thead>'
        '<tbody>'
        f'<tr><td class="col-item2">Total inflows</td>{in_cells}{in_bgt_c}</tr>'
        f'<tr><td class="col-item2">Total outflows</td>{out_cells}{out_bgt_c}</tr>'
        f'<tr class="total-row"><td class="col-item2 tot">Net cash flow</td>{net_cells}{net_bgt_c}</tr>'
        '</tbody></table></div>'
    )

    return html


# ---------------------------------------------------------------------------
# HTML template
# ---------------------------------------------------------------------------

HTML = """\
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>NGL Finance Dashboard</title>
{chartjs_tag}
<style>
:root {{
  --bg:      #0f1117;
  --surface: #1a1d2e;
  --surf2:   #252840;
  --border:  #2e3150;
  --text:    #e8eaf0;
  --muted:   #8b90a8;
  --good:    #4caf82;
  --warn:    #f5a623;
  --bad:     #e05c5c;
  --plan:    #7c83e0;
  --bank:    #4fc3f7;
  --font:    'Segoe UI', Arial, sans-serif;
}}
* {{ box-sizing: border-box; margin: 0; padding: 0; }}
body {{ background: var(--bg); color: var(--text); font-family: var(--font); font-size: 13px; line-height: 1.5; }}

/* ── Layout ── */
header {{
  padding: 18px 32px 14px;
  border-bottom: 1px solid var(--border);
  display: flex; align-items: center; gap: 12px;
}}
header h1 {{ font-size: 17px; font-weight: 600; }}
.badge {{
  background: var(--surf2); border: 1px solid var(--border);
  border-radius: 6px; padding: 3px 10px; font-size: 11px; color: var(--muted);
}}
.badge-right {{ margin-left: auto; }}
.main {{ padding: 22px 32px; max-width: 1600px; margin: 0 auto; }}

.section-header {{
  font-size: 10px; font-weight: 700; text-transform: uppercase;
  letter-spacing: 1.2px; color: var(--muted);
  margin: 28px 0 12px; padding-bottom: 7px; border-bottom: 1px solid var(--border);
  display: flex; align-items: center; gap: 8px;
}}
.dot {{ width: 7px; height: 7px; border-radius: 50%; flex-shrink: 0; }}
.d-cash {{ background: var(--warn); }}
.d-plan {{ background: var(--plan); }}
.d-bank {{ background: var(--bank); }}
.d-alert {{ background: var(--bad); }}

/* ── Cockpit cards ── */
.cockpit {{
  display: grid;
  grid-template-columns: repeat(auto-fill, minmax(190px, 1fr));
  gap: 12px; margin-bottom: 20px;
}}
.card {{
  background: var(--surface); border: 1px solid var(--border);
  border-radius: 10px; padding: 16px 18px;
}}
.card .lbl {{ font-size: 9px; color: var(--muted); text-transform: uppercase;
  letter-spacing: .8px; margin-bottom: 7px; }}
.card .val {{ font-size: 24px; font-weight: 700; line-height: 1.1; }}
.card .sub {{ font-size: 11px; color: var(--muted); margin-top: 5px; }}
.card .tag {{ font-size: 10px; margin-top: 6px; font-weight: 600; }}
.tag-ok   {{ color: var(--good); }}
.tag-warn {{ color: var(--warn); }}
.tag-crit {{ color: var(--bad); }}
.card-crit {{ border-color: #e05c5c66; }}
.card-warn {{ border-color: #f5a62366; }}
.card-ok   {{ border-color: #4caf8266; }}
.v-good {{ color: var(--good); }}
.v-warn {{ color: var(--warn); }}
.v-bad  {{ color: var(--bad); }}

/* ── Collapsible alerts panel ── */
.alerts-panel {{ margin-bottom: 20px; }}
.alerts-panel > summary {{
  cursor: pointer; list-style: none; user-select: none;
  margin-bottom: 0;
}}
.alerts-panel > summary::-webkit-details-marker {{ display: none; }}
.alerts-panel[open] > summary {{ margin-bottom: 10px; }}
.alerts-period {{
  font-weight: 400; font-size: 9px; color: var(--muted);
  margin-left: 4px;
}}
.alerts-toggle {{
  margin-left: auto; font-size: 10px; color: var(--muted);
  font-weight: 400;
}}
.alerts-panel > summary .alerts-toggle::after {{ content: '▲ collapse'; }}
.alerts-panel:not([open]) > summary .alerts-toggle::after {{ content: '▼ expand'; }}

/* ── Alerts ── */
.alerts {{ margin-bottom: 10px; }}
.alert-row {{
  display: flex; align-items: baseline; gap: 10px;
  padding: 7px 14px; border-radius: 6px; margin-bottom: 5px;
  border-left: 3px solid;
}}
.alert-crit {{ background: #e05c5c0d; border-color: var(--bad); }}
.alert-warn {{ background: #f5a6230d; border-color: var(--warn); }}
.alert-info {{ background: #4fc3f70d; border-color: var(--bank); }}
.alert-dot  {{ font-size: 15px; flex-shrink: 0; }}
.alert-tag  {{ font-size: 10px; font-weight: 700; text-transform: uppercase;
  letter-spacing: .5px; min-width: 90px; flex-shrink: 0; }}
.alert-item {{ font-weight: 600; min-width: 160px; flex-shrink: 0; }}
.alert-body {{ display: flex; flex-direction: column; gap: 2px; }}
.alert-text {{ color: var(--muted); font-size: 12px; }}
.alert-note {{ color: var(--muted); font-size: 11px; font-style: italic; opacity: .8; }}

/* ── P&L cards ── */
.pl-cards {{
  display: grid;
  grid-template-columns: repeat(auto-fill, minmax(170px, 1fr));
  gap: 10px; margin-bottom: 24px;
}}
.pl-card {{
  background: var(--surface); border: 1px solid var(--border);
  border-radius: 8px; padding: 14px 16px;
}}
.pl-card .lbl {{ font-size: 9px; color: var(--muted); text-transform: uppercase;
  letter-spacing: .8px; margin-bottom: 6px; }}
.pl-card .val {{ font-size: 18px; font-weight: 700; color: var(--plan); }}
.pl-card .sub {{ font-size: 11px; color: var(--muted); margin-top: 4px; }}
.pl-card .var {{ font-size: 11px; margin-top: 4px; }}
.var-good {{ color: var(--good); }}
.var-bad  {{ color: var(--bad); }}

/* ── Bank cards ── */
.bank-cards {{
  display: grid;
  grid-template-columns: repeat(auto-fill, minmax(200px, 1fr));
  gap: 10px; margin-bottom: 24px;
}}
.bank-card {{
  background: var(--surface); border: 1px solid var(--border);
  border-radius: 8px; padding: 14px 16px;
}}
.bank-card .lbl {{ font-size: 9px; color: var(--muted); text-transform: uppercase;
  letter-spacing: .8px; margin-bottom: 6px; }}
.bank-card .val {{ font-size: 18px; font-weight: 700; color: var(--bank); }}
.bank-card .sub {{ font-size: 11px; color: var(--muted); margin-top: 4px; }}
.bank-card-total {{ border-color: #4fc3f766; }}

/* ── Table group headers ── */
.tbl-group-header {{
  display: flex; align-items: baseline; gap: 12px;
  margin: 20px 0 8px;
}}
.tbl-group-title {{
  font-size: 12px; font-weight: 700; color: var(--text);
}}
.tbl-group-sub {{
  font-size: 11px; color: var(--muted);
}}

/* ── Line-item tables ── */
.ft-wrap {{
  overflow-x: auto; border-radius: 8px;
  border: 1px solid var(--border); margin-bottom: 6px;
}}
.ft {{
  border-collapse: collapse;
  width: 100%;
  min-width: 800px;
  font-size: 12px;
}}
.ft thead tr {{ background: var(--surf2); }}
.ft th, .ft td {{
  padding: 5px 10px;
  border-bottom: 1px solid var(--border);
  border-right: 1px solid var(--border);
  white-space: nowrap;
}}
.ft th {{ font-weight: 600; font-size: 10px; text-transform: uppercase;
  letter-spacing: .5px; color: var(--muted); }}
.ft .num {{ text-align: right; }}
.col-item2 {{
  position: sticky; left: 0; z-index: 2;
  background: var(--surface); min-width: 200px;
  border-right: 2px solid var(--border) !important;
}}
.ft thead .col-item2 {{ background: var(--surf2); z-index: 3; }}
.ft .total-row {{ background: var(--surf2); }}
.ft .total-row .col-item2 {{ font-weight: 700; }}
.item-cat {{
  display: block; font-size: 10px; color: var(--muted);
  font-weight: 400; margin-top: 1px;
}}
.net-sum {{ font-weight: 700; font-size: 13px; }}
.bgt-col {{ border-left: 2px solid var(--border) !important; color: var(--muted); }}

/* Cell value classes */
.cg {{ color: var(--good); }}
.co {{ color: var(--warn); }}
.cr {{ color: var(--bad);  }}
.cy {{ color: var(--bank); font-style: italic; }}
.cz {{ color: #3a3f5c; }}
.tot {{ font-weight: 700; }}

/* Hover/click tooltip for tracker cells — see JS at bottom of page */
.ft td.num[data-actual] {{ cursor: help; }}
.value-tip {{
  position: fixed; display: none; z-index: 1000; pointer-events: none;
  background: #05060a; border: 1px solid var(--border); color: var(--text);
  padding: 6px 10px; border-radius: 6px; font-size: 11px; line-height: 1.5;
  box-shadow: 0 4px 16px rgba(0,0,0,.4); white-space: nowrap;
}}
.value-tip b {{ color: var(--muted); font-weight: 600; }}

/* ── Chart area ── */
.charts {{
  display: grid;
  grid-template-columns: repeat(auto-fill, minmax(340px, 1fr));
  gap: 16px; margin-bottom: 28px;
}}
.chart-card {{
  background: var(--surface); border: 1px solid var(--border);
  border-radius: 10px; padding: 18px;
}}
.chart-card h3 {{
  font-size: 10px; font-weight: 600; text-transform: uppercase;
  letter-spacing: .7px; color: var(--muted); margin-bottom: 4px;
}}
.chart-note {{
  font-size: 9px; color: var(--muted); opacity: .65; margin: 0 0 10px; font-style: italic;
}}

footer {{
  padding: 12px 32px; border-top: 1px solid var(--border);
  font-size: 10px; color: var(--muted);
}}

/* ── Collapsible sections (every section title click-to-expand/collapse) ── */
.collapsible-section {{ margin-bottom: 4px; }}
.collapsible-section > summary {{
  cursor: pointer; list-style: none; user-select: none;
}}
.collapsible-section > summary::-webkit-details-marker {{ display: none; }}
.section-toggle {{ margin-left: auto; font-size: 10px; color: var(--muted); font-weight: 400; }}
.collapsible-section > summary .section-toggle::after {{ content: '▲ collapse'; }}
.collapsible-section:not([open]) > summary .section-toggle::after {{ content: '▼ expand'; }}

/* ── Period switcher ── */
.period-select {{
  background: var(--surf2); border: 1px solid var(--border); color: var(--text);
  border-radius: 6px; padding: 3px 8px; font-size: 11px; font-family: var(--font);
  cursor: pointer;
}}
</style>
</head>
<body>

<header>
  <h1>NGL finance dashboard</h1>
  <span class="badge">Period: <span id="period-badge-label">{period_label}</span></span>
  <select id="period-select" class="period-select" onchange="applyPeriod(this.value)">
    {period_options_html}
  </select>
  <span class="badge badge-right">Generated {generated_at}</span>
</header>

<div class="main">

  <!-- ── Executive cockpit ── -->
  <details class="collapsible-section" open>
    <summary class="section-header">
      <span class="dot d-cash"></span>Cash position — <span id="period-badge-label2">{period_label}</span>
      <span class="section-toggle"></span>
    </summary>
    <div class="cockpit">

      <div id="cockpit-dynamic" style="display:contents">
        {cockpit_dynamic_html}
      </div>

      <div class="card">
        <div class="lbl">Bank balance (NGL)</div>
        <div class="val" style="color:var(--bank)">{bank_mnt_fmt}</div>
        <div class="sub">{bank_usd_fmt} &nbsp;|&nbsp; TDB + Khan Bank</div>
      </div>

      <div class="card {gap_cls}">
        <div class="lbl">June cash gap</div>
        <div class="val {gap_color}">{gap_fmt}</div>
        <div class="sub">Bank {bank_mnt_fmt} vs {remaining_out_fmt} remaining June obligations</div>
        <div class="tag {gap_tag_cls}">{gap_tag}</div>
      </div>

    </div>
  </details>

  <!-- ── Critical alerts (collapsible) ── -->
  <details class="collapsible-section alerts-panel" open>
    <summary class="section-header">
      <span class="dot d-alert"></span>Alerts — <span id="alerts-count">{n_alerts} items</span>
      <span class="alerts-period" id="alerts-period-text">{alerts_period_text}</span>
      <span class="section-toggle"></span>
    </summary>
    <div class="alerts" id="alerts-body">
      {alerts_html}
    </div>
  </details>

  <!-- ── P&L vs annual plan ── -->
  <details class="collapsible-section" open>
    <summary class="section-header">
      <span class="dot d-plan"></span>P&amp;L — YTD vs 2026 annual plan
      <span class="section-toggle"></span>
    </summary>
    <div class="pl-cards">
      {pl_cards_html}
    </div>
  </details>

  <!-- ── Bank balances ── -->
  <details class="collapsible-section" open>
    <summary class="section-header">
      <span class="dot d-bank"></span>NGL bank balances — TDB &amp; Khan Bank
      <span class="section-toggle"></span>
    </summary>
    <div class="bank-cards">
      {bank_cards_html}
    </div>
  </details>

  <!-- ── P&L trend charts ── -->
  <details class="collapsible-section" open>
    <summary class="section-header">
      <span class="dot d-plan"></span>2026 plan vs actuals — full year
      <span class="section-toggle"></span>
    </summary>
    <div class="charts">
      <div class="chart-card"><h3>Revenue — plan vs actuals (MNT)</h3><p class="chart-note">OT transit transactions excluded from actuals</p><canvas id="c1"></canvas></div>
      <div class="chart-card"><h3>OPEX — plan vs actuals (MNT)</h3><p class="chart-note">OT transit transactions excluded from actuals</p><canvas id="c2"></canvas></div>
      <div class="chart-card"><h3>Net profit plan (MNT) — red = loss</h3><canvas id="c3"></canvas></div>
      <div class="chart-card"><h3>Investments — plan vs actuals (MNT)</h3><p class="chart-note">Fixed asset / capex purchases only</p><canvas id="c4"></canvas></div>
      <div class="chart-card"><h3>Total costs — plan vs actuals (MNT)</h3><p class="chart-note">COGS + OPEX + finance costs. OT transit excluded from actuals</p><canvas id="c5"></canvas></div>
    </div>
  </details>

  <!-- ── Line-item tracker ── -->
  <details class="collapsible-section" open>
    <summary class="section-header">
      <span class="dot d-cash"></span>Cash flow tracker — line by line
      <span class="section-toggle"></span>
    </summary>
    <div style="font-size:11px;color:var(--muted);margin-bottom:10px;">
      {col_legend}
      Jun 2026 budget: approved full-month budget. &nbsp;
      Colours: <span class="cg">green = on/under budget</span> &nbsp;
      <span class="co">amber = moderately over</span> &nbsp;
      <span class="cr">red = significantly over or revenue missed</span> &nbsp;
      <span class="cy">italic blue = unbudgeted</span> &nbsp;
      Hover any number for the exact budget vs actual.
    </div>
    {table_html}
  </details>

</div>

<footer>
  {weekly_file} &nbsp;|&nbsp; {plan_file} &nbsp;|&nbsp; {bank_file} &nbsp;|&nbsp; Generated {generated_at}
</footer>

<script>
/* Period switcher — swaps the cockpit cards and alerts for the selected
   month (or "Year to date") using pre-built HTML per period, no reload. */
const PERIODS = {periods_json};
function applyPeriod(key) {{
  const p = PERIODS[key];
  if (!p) return;
  document.getElementById('period-badge-label').textContent  = p.label;
  document.getElementById('period-badge-label2').textContent = p.label;
  document.getElementById('cockpit-dynamic').innerHTML  = p.cockpit_html;
  document.getElementById('alerts-count').textContent   = p.n_alerts + ' items';
  document.getElementById('alerts-period-text').textContent = p.alerts_period_text;
  document.getElementById('alerts-body').innerHTML      = p.alerts_html;
}}

/* Tracker cell tooltip — shows actual vs budget on hover (desktop) and
   tap (touch/click), positioned next to the cursor to avoid clipping
   inside the horizontally-scrollable table wrapper. */
(function() {{
  const tip = document.createElement('div');
  tip.className = 'value-tip';
  document.body.appendChild(tip);

  function render(el, x, y) {{
    tip.innerHTML = `<b>Actual:</b> ${{el.dataset.actual}}<br><b>Budget:</b> ${{el.dataset.budget}}`;
    const vw = window.innerWidth, vh = window.innerHeight;
    tip.style.display = 'block';
    const tw = tip.offsetWidth, th = tip.offsetHeight;
    tip.style.left = Math.min(x + 14, vw - tw - 8) + 'px';
    tip.style.top  = Math.min(y + 14, vh - th - 8) + 'px';
  }}
  function hide() {{ tip.style.display = 'none'; }}

  document.addEventListener('mousemove', e => {{
    const el = e.target.closest('td.num[data-actual]');
    if (el) render(el, e.clientX, e.clientY); else hide();
  }});
  document.addEventListener('mouseleave', hide);
  document.addEventListener('click', e => {{
    const el = e.target.closest('td.num[data-actual]');
    if (el) {{ render(el, e.clientX, e.clientY); e.stopPropagation(); }}
    else hide();
  }});
}})();

const SCALE = {{
  x: {{ ticks: {{ color: '#8b90a8', font: {{ size: 10 }} }}, grid: {{ color: '#2e3150' }} }},
  y: {{ ticks: {{ color: '#8b90a8', font: {{ size: 10 }} }}, grid: {{ color: '#2e3150' }} }}
}};
const OPTS  = {{ responsive:true, plugins:{{ legend:{{ display:false }} }}, scales: SCALE }};
const GOPTS = {{ responsive:true, plugins:{{ legend:{{ display:true, labels:{{ color:'#8b90a8', font:{{ size:11 }} }} }} }}, scales: SCALE }};

const P = {plan_json};

/* Plan vs actual — 12-month grouped bar.
   actualData may contain null for months with no actuals (shown as gap). */
function planActual(id, planData, actualData, color, label) {{
  new Chart(document.getElementById(id), {{
    type: 'bar',
    data: {{
      labels: P.labels,
      datasets: [
        {{ label: label + ' — plan',   data: planData,   backgroundColor: color + '33',
           borderColor: color + '77', borderWidth: 1, borderRadius: 3 }},
        {{ label: label + ' — actual', data: actualData, backgroundColor: color + 'cc',
           borderColor: color,        borderWidth: 1.5, borderRadius: 3,
           skipNull: true }}
      ]
    }},
    options: GOPTS
  }});
}}

/* Net profit — per-bar color: green if positive, red if negative */
function netProfitBar(id) {{
  const data = P.net_profit;
  const bgColors  = data.map(v => v === null ? 'transparent' : (v >= 0 ? '#4caf8255' : '#e05c5c55'));
  const bdrColors = data.map(v => v === null ? 'transparent' : (v >= 0 ? '#4caf82'   : '#e05c5c'));
  new Chart(document.getElementById(id), {{
    type: 'bar',
    data: {{
      labels: P.labels,
      datasets: [{{ data, backgroundColor: bgColors, borderColor: bdrColors,
                    borderWidth: 1.5, borderRadius: 3 }}]
    }},
    options: OPTS
  }});
}}

planActual('c1', P.revenue,     P.revenue_actual,     '#7c83e0', 'Revenue');
planActual('c2', P.opex,        P.opex_actual,        '#f5a623', 'OPEX');
netProfitBar('c3');
planActual('c4', P.investments, P.investments_actual, '#4fc3f7', 'Investments');
planActual('c5', P.total_costs, P.total_costs_actual, '#e05c5c', 'Total costs');
</script>
</body>
</html>
"""


# ---------------------------------------------------------------------------
# Renderer
# ---------------------------------------------------------------------------

def _pl_card(label, kpis, is_cost=False):
    a, p = kpis["actual"], kpis["plan"]
    pct  = (a - p) / abs(p) * 100 if p else 0
    good = pct < 0 if is_cost else pct > 0
    var_cls = "var-good" if good else "var-bad"
    sign = "+" if pct > 0 else ""
    var_txt = f"{sign}{pct:.1f}% vs plan" if p else "—"
    return (
        f'<div class="pl-card">'
        f'<div class="lbl">{label}</div>'
        f'<div class="val">{fmt_mnt(a)}</div>'
        f'<div class="sub">Plan: {fmt_mnt(p)} MNT</div>'
        f'<div class="var {var_cls}">{var_txt}</div>'
        f'</div>'
    )


def _bank_cards_html(b):
    if not b["accounts"]:
        return '<div class="bank-card"><div class="lbl">No NGL accounts found</div></div>'
    html = ""
    for acc in b["accounts"]:
        orig = fmt_mnt(acc["bal_orig"]) if acc["ccy"] == "MNT" else fmt_usd(acc["bal_orig"])
        html += (
            f'<div class="bank-card">'
            f'<div class="lbl">{acc["bank"]}</div>'
            f'<div class="val">{orig} {acc["ccy"]}</div>'
            f'<div class="sub">{fmt_mnt(acc["bal_mnt"])} MNT &nbsp;|&nbsp; {fmt_usd(acc["bal_usd"])}</div>'
            f'</div>'
        )
    html += (
        f'<div class="bank-card bank-card-total">'
        f'<div class="lbl">Total NGL cash</div>'
        f'<div class="val">{fmt_mnt(b["total_mnt"])}</div>'
        f'<div class="sub">{fmt_usd(b["total_usd"])} combined</div>'
        f'</div>'
    )
    return html


def _alerts_html(alerts):
    if not alerts:
        return '<div class="alert-row alert-warn"><span class="alert-dot">—</span><span class="alert-text">No alerts generated</span></div>'
    html = ""
    for a in alerts[:12]:   # cap at 12
        cls  = ("alert-crit" if a["sev"] == "crit"
                else ("alert-info" if a["sev"] == "info" else "alert-warn"))
        dot  = ("&#9888;" if a["sev"] == "crit"
                else ("&#8505;" if a["sev"] == "info" else "&#x25CB;"))
        note = a.get("note", "")
        note_html = f'<span class="alert-note">{note}</span>' if note else ""
        html += (
            f'<div class="alert-row {cls}">'
            f'<span class="alert-dot">{dot}</span>'
            f'<span class="alert-tag">{a["tag"]}</span>'
            f'<span class="alert-item">{a["label"]}</span>'
            f'<span class="alert-body">'
            f'<span class="alert-text">{a["text"]}</span>'
            f'{note_html}'
            f'</span>'
            f'</div>'
        )
    return html


def render_html(tbl, plan, bank, all_weekly):
    generated_at = datetime.now().strftime("%d %b %Y %H:%M")

    if CHART_JS_LOCAL.exists():
        chartjs_tag = f"<script>{CHART_JS_LOCAL.read_text(encoding='utf-8')}</script>"
    else:
        chartjs_tag = f'<script src="{CHART_JS_CDN}"></script>'

    # Build cockpit + alerts for every selectable period: each month plus a
    # cumulative "Year to date" view. The header dropdown swaps between these
    # client-side (see PERIODS in the <script> block) — no regeneration needed.
    last = len(tbl["col_headers"]) - 1
    periods = {str(i): build_period_view(tbl, i) for i in range(len(tbl["col_headers"]))}
    periods["ytd"] = build_period_view(tbl, "ytd")

    default_view         = periods[str(last)]
    period_label          = default_view["label"]
    cockpit_dynamic_html  = default_view["cockpit_html"]
    n_alerts              = default_view["n_alerts"]
    alerts_html           = default_view["alerts_html"]
    alerts_period_text    = default_view["alerts_period_text"]

    period_options_html = "".join(
        f'<option value="{i}"{" selected" if i == last else ""}>{tbl["col_headers"][i]}</option>'
        for i in range(len(tbl["col_headers"]))
    ) + '<option value="ytd">Year to date</option>'

    total_bank = bank["total_mnt"]

    # June cash gap: bank balance vs remaining June budget obligations.
    # Always pinned to the latest/current period — a forward-looking runway
    # check against today's real bank balance, independent of the period picker.
    _, total_out_latest, _ = period_kpis(tbl, last)
    out_bgt_latest = sum(r["jun_budget"] for r in tbl["rows"] if not r["is_inflow"])
    remaining_out  = max(0.0, out_bgt_latest - total_out_latest)
    cash_gap       = total_bank - remaining_out   # negative = shortfall
    gap_cls        = "card-crit" if cash_gap < 0 else "card-ok"
    gap_color      = "v-bad" if cash_gap < 0 else "v-good"
    gap_tag        = ("Shortfall — bank insufficient for remaining obligations"
                      if cash_gap < 0
                      else "Bank covers remaining June obligations")
    gap_tag_cls    = "tag-crit" if cash_gap < 0 else "tag-ok"

    # Legend — auto-derive from column headers
    sort_keys = tbl.get("col_sort_keys", [])
    headers   = tbl["col_headers"]
    full_month_labels = [h for h, sk in zip(headers, sort_keys) if sk[1] == 0]
    mtd_labels        = [h for h, sk in zip(headers, sort_keys) if sk[1] != 0]
    legend_parts = []
    if full_month_labels:
        legend_parts.append(
            f"{full_month_labels[0]}–{full_month_labels[-1]} columns: full-month actuals."
            if len(full_month_labels) > 1
            else f"{full_month_labels[0]}: full-month actuals."
        )
    if mtd_labels:
        legend_parts.append(
            f"{' / '.join(mtd_labels)}: month-to-date cumulative actuals."
        )
    col_legend = " &nbsp;\n    ".join(legend_parts) + (" &nbsp;" if legend_parts else "")

    # P&L cards
    vt_dict = plan["vt"]
    pl_items = [
        ("Revenue YTD",          vt(vt_dict, "Revenue", "Total Revenue"),     False),
        ("Gross profit YTD",     vt(vt_dict, "Gross Profit"),                  False),
        ("Total OPEX YTD",       vt(vt_dict, "Total OpEx", "OpEx"),            True),
        ("Operating profit YTD", vt(vt_dict, "Operating Profit"),              False),
        ("Net profit YTD",       vt(vt_dict, "Net Profit"),                    False),
        ("EBITDA YTD",           vt(vt_dict, "EBITDA"),                        False),
    ]
    pl_cards_html = "".join(_pl_card(lbl, kpis, is_cost) for lbl, kpis, is_cost in pl_items)

    # Plan monthly for charts
    plan_monthly = plan.get("monthly") or {
        "labels": EN_MONTHS, "revenue": [0]*12, "gross_profit": [0]*12,
        "opex": [0]*12, "net_profit": [0]*12, "investments": [0]*12, "total_costs": [0]*12
    }

    # Monthly actuals from cash flow table (full-month columns only, day==0).
    # OT income/expense are Oyu Tolgoi pass-through transactions (nearly equal
    # and opposite) excluded from chart totals to avoid crushing the scale;
    # they remain visible in the line-item tables.
    OT_TRANSIT   = {"ot income", "ot expense"}
    sort_keys    = tbl.get("col_sort_keys", [])
    month_col    = {sk[0]: i for i, sk in enumerate(sort_keys)
                    if sk[1] == 0 and 1 <= sk[0] <= 12}
    act_revenue     = [None] * 12
    act_opex        = [None] * 12
    act_investments = [None] * 12
    act_total_costs = [None] * 12
    for month_num, ci in month_col.items():
        mi = month_num - 1
        act_revenue[mi] = sum(
            r["actuals"][ci] for r in tbl["rows"]
            if r["is_inflow"] and not any(t in r["label"].lower() for t in OT_TRANSIT)
        )
        act_opex[mi] = sum(
            r["actuals"][ci] for r in tbl["rows"]
            if r["category"] in ("Opex", "Other")
            and not any(t in r["label"].lower() for t in OT_TRANSIT)
        )
        act_investments[mi] = sum(
            r["actuals"][ci] for r in tbl["rows"] if r["category"] == "Fixed assets"
        )
        act_total_costs[mi] = sum(
            r["actuals"][ci] for r in tbl["rows"]
            if not r["is_inflow"] and not any(t in r["label"].lower() for t in OT_TRANSIT)
        )
    plan_monthly["revenue_actual"]     = act_revenue   # None where no data
    plan_monthly["opex_actual"]        = act_opex
    plan_monthly["investments_actual"] = act_investments
    plan_monthly["total_costs_actual"] = act_total_costs

    return HTML.format(
        chartjs_tag      = chartjs_tag,
        period_label     = period_label,
        generated_at     = generated_at,
        # Period switcher
        period_options_html = period_options_html,
        periods_json         = json.dumps(periods),
        # Cockpit — dynamic cards (inflows/outflows/net/internal funding) swap
        # per selected period; bank balance + cash gap stay pinned to latest.
        cockpit_dynamic_html = cockpit_dynamic_html,
        bank_mnt_fmt     = fmt_mnt(bank["total_mnt"]),
        bank_usd_fmt     = fmt_usd(bank["total_usd"]),
        gap_fmt          = fmt_mnt(cash_gap),
        gap_cls          = gap_cls,
        gap_color        = gap_color,
        gap_tag          = gap_tag,
        gap_tag_cls      = gap_tag_cls,
        remaining_out_fmt= fmt_mnt(remaining_out),
        # Alerts
        n_alerts             = n_alerts,
        alerts_html          = alerts_html,
        alerts_period_text   = alerts_period_text,
        # Table
        col_legend       = col_legend,
        table_html       = build_split_tables_html(tbl),
        # P&L
        pl_cards_html    = pl_cards_html,
        # Bank
        bank_cards_html  = _bank_cards_html(bank),
        # Charts data
        plan_json        = json.dumps(plan_monthly),
        # Footer
        weekly_file      = all_weekly[-1].name,
        plan_file        = plan["file"],
        bank_file        = bank["file"],
    )


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    OUTPUT_DIR.mkdir(exist_ok=True)
    print("NGL Finance Dashboard — CFO/CEO Edition")
    print("=" * 45)

    all_weekly, plan_path, bank_path = find_files()

    print("\nParsing files...")
    print("  Line-item table:")
    tbl  = parse_line_items(all_weekly)
    print(f"  Annual plan:")
    plan = parse_annual_plan(plan_path)
    print(f"  Bank:")
    bank = parse_bank(bank_path)

    print("\nRendering HTML...")
    html = render_html(tbl, plan, bank, all_weekly)

    out = OUTPUT_DIR / "dashboard.html"
    out.write_text(html, encoding="utf-8")
    print(f"\nDone. Open: {out.resolve()}")


if __name__ == "__main__":
    main()
