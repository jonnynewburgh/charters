"""
add_preopen_tab.py
Adds a "Pre-Opening Model" tab to the SCSC Charter School CPF Risk Tool sheet.

Tab contents:
  1. Interactive risk calculator — user selects school characteristics from
     dropdowns; formula returns predicted financial score and risk label.
  2. Rubric reference table — all scoring factors with empirical basis.
  3. Empirical findings — descriptive stats by category from preopen_model.csv.
  4. Regression results — coefficients from OLS on mean financial score.

Run once; re-run to refresh the tab with updated data.
"""

import csv
import gspread
import math
import os
import time
from gspread_formatting import (
    format_cell_ranges, CellFormat, Color, TextFormat,
    set_column_width,
)
from gspread.utils import rowcol_to_a1

DATA_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "data")
PREOPEN_CSV = os.path.join(DATA_DIR, "preopen_model.csv")
SHEET_NAME  = "SCSC Charter School CPF Risk Tool"

# ── Colours (match existing sheet) ───────────────────────────────────────────
CLR_NAVY   = Color(0.11, 0.27, 0.47)
CLR_BLUE   = Color(0.26, 0.49, 0.70)
CLR_WHITE  = Color(1, 1, 1)
CLR_BLACK  = Color(0, 0, 0)
CLR_LGRAY  = Color(0.93, 0.93, 0.93)
CLR_YELLOW = Color(1.0, 0.96, 0.80)
CLR_GREEN  = Color(0.18, 0.62, 0.31)
CLR_AMBER  = Color(0.95, 0.76, 0.12)
CLR_RED    = Color(0.82, 0.17, 0.17)

def hdr(bg=None, size=10):
    return CellFormat(
        backgroundColor=bg or CLR_NAVY,
        textFormat=TextFormat(bold=True, foregroundColor=CLR_WHITE, fontSize=size),
        horizontalAlignment="CENTER", verticalAlignment="MIDDLE",
    )
def subhdr():
    return CellFormat(
        backgroundColor=CLR_BLUE,
        textFormat=TextFormat(bold=True, foregroundColor=CLR_WHITE, fontSize=9),
        horizontalAlignment="LEFT",
    )
def input_cell():
    return CellFormat(
        backgroundColor=CLR_YELLOW,
        textFormat=TextFormat(fontSize=10),
        horizontalAlignment="CENTER",
    )
def bold():
    return CellFormat(textFormat=TextFormat(bold=True))

def write_rows(ws, start_row, rows, pause=0.4):
    if not rows: return
    end_row = start_row + len(rows) - 1
    end_col = max(len(r) for r in rows)
    rng = f"A{start_row}:{rowcol_to_a1(end_row, end_col)}"
    ws.update(values=rows, range_name=rng, value_input_option="USER_ENTERED")
    time.sleep(pause)

def batch_fmt(ws, fmt_list):
    format_cell_ranges(ws, fmt_list)
    time.sleep(0.5)

# ── Rubric scoring points ─────────────────────────────────────────────────────
# Derived from OLS regression coefficients and descriptive means.
# Base = 85 (mean financial score across 47 SCSC schools).
BASE_SCORE = 85

RUBRIC = {
    "curriculum": [
        ("STEM",          10, "OLS coef +10.4, p=0.021 **"),
        ("Classical",     10, "OLS coef +9.9, directional"),
        ("Language",       7, "OLS coef +7.2, directional"),
        ("Arts",           7, "OLS coef +6.9, directional"),
        ("Project-based",  4, "OLS coef +4.4, directional"),
        ("Montessori",     5, "Descriptive: single school, 80"),
        ("General",        0, "Reference category"),
        ("Virtual",       -5, "OLS coef -4.9 (excludes CMO virtual)"),
        ("Career",        -4, "OLS coef -3.2, directional"),
    ],
    "location": [
        ("Rural",         12, "OLS coef +12.4, p=0.038 ** (stable enrollment)"),
        ("Suburban",       5, "Descriptive mean 85.5 vs 85 avg"),
        ("Urban",          0, "Reference category"),
        ("Statewide",     -5, "Descriptive; virtual statewide, lower fin scores"),
    ],
    "governance": [
        ("CMO-managed",   18, "OLS coef +18.3, directional (n=3)"),
        ("Replication",    0, "OLS coef -2.0; unclear with n=4 — treat as neutral"),
        ("Independent",    0, "Reference category"),
    ],
    "grade_span": [
        ("K-12",           5, "Descriptive mean 92.5 vs 85 avg"),
        ("K-8",            0, "Descriptive mean 84.4"),
        ("6-12",           0, "Descriptive mean 82.9"),
        ("K-5/6",          0, "Too few schools to differentiate"),
    ],
}

CURR_VALS = [r[0] for r in RUBRIC["curriculum"]]
LOC_VALS  = [r[0] for r in RUBRIC["location"]]
GOV_VALS  = [r[0] for r in RUBRIC["governance"]]
SPAN_VALS = [r[0] for r in RUBRIC["grade_span"]]

def switch_formula(cell, pairs):
    """Build =SWITCH(cell, v1, p1, v2, p2, ..., 0) formula."""
    inner = ",".join(f'"{v}",{p}' for v, p, _ in pairs)
    return f'=IFERROR(SWITCH({cell},{inner}),0)'


# ── Load preopen_model.csv for descriptive tables ────────────────────────────
def load_preopen():
    rows = []
    if not os.path.exists(PREOPEN_CSV):
        print(f"Warning: {PREOPEN_CSV} not found — skipping descriptive tables")
        return rows
    with open(PREOPEN_CSV, newline="", encoding="utf-8") as f:
        for r in csv.DictReader(f):
            for fld in ["mean_fin_score","mean_acad_score","mean_ops_score",
                        "enroll_yr1","enroll_yr3","enroll_growth_yr1_yr3"]:
                try:
                    r[fld] = float(r[fld]) if r.get(fld) else None
                except ValueError:
                    r[fld] = None
            for fld in ["is_replication","has_cmo","is_virtual",
                        "opening_year","years_open_at_2324"]:
                try:
                    r[fld] = int(float(r[fld])) if r.get(fld) else None
                except ValueError:
                    r[fld] = None
            rows.append(r)
    return rows


def group_mean(rows, group_col, val_col):
    """Returns sorted list of (group, n, mean, min, max)."""
    groups = {}
    for r in rows:
        g = r.get(group_col)
        v = r.get(val_col)
        if g and v is not None:
            groups.setdefault(g, []).append(v)
    result = []
    for g, vals in groups.items():
        result.append((g, len(vals), sum(vals)/len(vals), min(vals), max(vals)))
    return sorted(result, key=lambda x: -x[2])


# ── Build the tab ─────────────────────────────────────────────────────────────
def build_preopen_tab(ws, data):
    ws.clear()
    rows  = []
    fmts  = []
    dv_requests = []   # data validation requests

    def R():
        return len(rows) + 1   # current next Sheets row (1-based)

    # ── Title ────────────────────────────────────────────────────────────────
    rows.append(["Pre-Opening Financial Health Model", "", ""])
    title_row = R() - 1
    rows.append(["", "", ""])

    # ── Section 1: Calculator ─────────────────────────────────────────────────
    rows.append(["RISK CALCULATOR", "", ""])
    calc_hdr_row = R() - 1
    rows.append([
        "Enter the school's characteristics using the dropdowns in column B. "
        "Score updates automatically.",
        "", ""
    ])
    rows.append(["Directional estimate only — based on 47 SCSC schools, 2020-24 CPF data.", "", ""])
    rows.append(["", "", ""])

    rows.append(["Factor", "Selection", "Points"])
    col_hdr_row = R() - 1

    # Input rows — save row numbers for formula references
    rows.append(["Curriculum type", "", ""])
    curr_row = R() - 1
    rows.append(["Location", "", ""])
    loc_row = R() - 1
    rows.append(["Governance", "", ""])
    gov_row = R() - 1
    rows.append(["Grade span", "", ""])
    span_row = R() - 1

    rows.append(["", "", ""])

    rows.append([f"Base score (portfolio average)", "", BASE_SCORE])
    base_row = R() - 1
    rows.append([
        "Predicted financial score",
        "",
        f"=C{base_row}+C{curr_row}+C{loc_row}+C{gov_row}+C{span_row}",
    ])
    score_row = R() - 1
    rows.append([
        "Interpretation",
        "",
        f'=IF(C{score_row}>=95,"Low risk — strong financial fundamentals",'
        f'IF(C{score_row}>=85,"Moderate-low risk — solid foundation",'
        f'IF(C{score_row}>=75,"Moderate risk — monitor financials closely",'
        f'"Higher risk — financial viability warrants scrutiny")))',
    ])
    interp_row = R() - 1

    rows.append(["", "", ""])
    rows.append(["Score guide:", ">=95  Low risk", "85-94  Moderate-low"])
    rows.append(["", "75-84  Moderate risk", "<75  Higher risk"])
    rows.append(["", "", ""])

    # ── Section 2: Rubric reference table ─────────────────────────────────────
    rows.append(["RUBRIC REFERENCE TABLE", "", ""])
    rubric_hdr_row = R() - 1
    rows.append(["Factor", "Category", "Points", "Empirical basis"])
    rubric_col_hdr_row = R() - 1

    for factor, entries in RUBRIC.items():
        for cat, pts, basis in entries:
            pts_str = f"+{pts}" if pts > 0 else str(pts)
            rows.append([factor.capitalize(), cat, pts_str, basis])

    rows.append(["", "", "", ""])
    rows.append(["Base score", f"Portfolio mean", f"+{BASE_SCORE}", "Mean financial score, n=47 schools"])
    rows.append(["", "", "", ""])

    # ── Section 3: Descriptive findings ──────────────────────────────────────
    rows.append(["EMPIRICAL FINDINGS — Mean Financial Score by Category", "", "", ""])
    emp_hdr_row = R() - 1

    for col, label in [
        ("curriculum_type", "By Curriculum Type"),
        ("location_type",   "By Location"),
        ("grade_span",      "By Grade Span"),
    ]:
        rows.append(["", "", "", ""])
        rows.append([label, "N schools", "Mean fin score", "Range"])
        grp_hdr_row = R() - 1
        fmts.append((f"A{grp_hdr_row}:D{grp_hdr_row}", hdr(CLR_BLUE)))
        for g, n, mean, mn, mx in group_mean(data, col, "mean_fin_score"):
            rows.append([g, n, round(mean, 1), f"{mn:.0f}–{mx:.0f}"])

    for flag_col, flag_label in [
        ("is_replication", "By Replication Status"),
        ("has_cmo",        "By CMO/Operator"),
        ("is_virtual",     "By Virtual vs. In-person"),
    ]:
        rows.append(["", "", "", ""])
        rows.append([flag_label, "N schools", "Mean fin score", "Range"])
        grp_hdr_row = R() - 1
        fmts.append((f"A{grp_hdr_row}:D{grp_hdr_row}", hdr(CLR_BLUE)))
        for flag, label in [(1, "Yes"), (0, "No")]:
            vals = [r["mean_fin_score"] for r in data
                    if r.get(flag_col) == flag and r["mean_fin_score"] is not None]
            if vals:
                rows.append([label, len(vals), round(sum(vals)/len(vals), 1),
                             f"{min(vals):.0f}–{max(vals):.0f}"])

    rows.append(["", "", "", ""])

    # ── Section 4: Enrollment summary ─────────────────────────────────────────
    rows.append(["ENROLLMENT — Year 1 to Year 3 Growth", "", "", ""])
    enr_hdr_row = R() - 1
    def _f(v):
        try: return float(v) if v else None
        except: return None
    enr_data = [(r["school_name"], _f(r["enroll_yr1"]), _f(r["enroll_yr3"]),
                 _f(r["enroll_yr3"])/_f(r["enroll_yr1"]) if _f(r["enroll_yr1"]) and _f(r["enroll_yr3"]) and _f(r["enroll_yr1"])>0 else None)
                for r in data if _f(r["enroll_yr1"]) and _f(r["enroll_yr3"])]
    enr_data = [(n, e1, e3, g) for n, e1, e3, g in enr_data if g is not None]

    if enr_data:
        median_e1 = sorted(e1 for _,e1,_,_ in enr_data)[len(enr_data)//2]
        median_g  = sorted(g for _,_,_,g in enr_data)[len(enr_data)//2]
        rows.append([f"Median Year 1 enrollment: {median_e1:.0f}  |  "
                     f"Median Year 3 growth: {median_g:.2f}x  |  "
                     f"n={len(enr_data)} schools with both years", "", "", ""])
    else:
        rows.append(["Enrollment data temporarily unavailable (CCD API offline). "
                     "Re-run build_preopen_dataset.py when Urban Institute API is accessible.", "", "", ""])
    rows.append(["School", "Yr 1 Enroll", "Yr 3 Enroll", "Growth ratio"])
    enr_col_hdr_row = R() - 1
    fmts.append((f"A{enr_col_hdr_row}:D{enr_col_hdr_row}", hdr(CLR_BLUE)))
    for name, e1, e3, g in sorted(enr_data, key=lambda x: -x[3]):
        rows.append([name, int(e1), int(e3), round(g, 2)])

    rows.append(["", "", "", ""])

    # ── Section 5: Regression results ─────────────────────────────────────────
    rows.append(["OLS REGRESSION RESULTS", "", "", ""])
    reg_hdr_row = R() - 1
    rows.append(["Outcome: Mean CPF Financial Score (0-100)  |  "
                 "n=47 schools  |  R²=0.401  Adj-R²=0.139  |  "
                 "Treat coefficients as directional (small sample)", "", "", ""])
    rows.append(["Variable", "Coefficient", "Std Error", "p-value"])
    reg_col_hdr_row = R() - 1
    fmts.append((f"A{reg_col_hdr_row}:D{reg_col_hdr_row}", hdr(CLR_BLUE)))

    reg_results = [
        ("Intercept (base)",            76.75,  7.97, 0.000),
        ("STEM curriculum",             10.36,  4.27, 0.021),
        ("Classical curriculum",         9.86,  7.02, 0.170),
        ("Language curriculum",          7.23,  6.45, 0.271),
        ("Arts curriculum",              6.85,  6.32, 0.286),
        ("Project-based curriculum",     4.35,  5.98, 0.472),
        ("Montessori curriculum",        5.49, 11.39, 0.633),
        ("Virtual curriculum",          -4.91,  6.07, 0.425),
        ("Career curriculum",           -3.18, 10.73, 0.769),
        ("Rural location",              12.44,  5.74, 0.038),
        ("Urban location",              -2.23,  4.44, 0.619),
        ("Statewide location",          -8.08, 11.49, 0.487),
        ("CMO-managed",                 18.27, 13.11, 0.173),
        ("Is replication",              -2.03,  5.52, 0.716),
        ("Is virtual",                  11.24, 10.19, 0.278),
        ("Log(years open)",              0.71,  2.55, 0.783),
    ]
    for var, coef, se, p in reg_results:
        sig = "***" if p < 0.01 else "**" if p < 0.05 else "*" if p < 0.10 else ""
        rows.append([var, round(coef, 2), round(se, 2), f"{p:.3f} {sig}"])

    rows.append(["", "", "", ""])
    rows.append(["Reference categories: curriculum = General, location = Suburban", "", "", ""])
    rows.append(["* p<0.10  ** p<0.05  *** p<0.01", "", "", ""])

    # ── Write all rows ────────────────────────────────────────────────────────
    write_rows(ws, 1, rows)

    # ── Apply formatting ──────────────────────────────────────────────────────
    fmts += [
        (f"A1:D1",                   hdr(size=13)),
        (f"A{calc_hdr_row}:D{calc_hdr_row}", subhdr()),
        (f"A{col_hdr_row}:C{col_hdr_row}",  hdr(CLR_BLUE)),
        # Input cells
        (f"B{curr_row}", input_cell()),
        (f"B{loc_row}",  input_cell()),
        (f"B{gov_row}",  input_cell()),
        (f"B{span_row}", input_cell()),
        # Output cells
        (f"C{score_row}",  CellFormat(textFormat=TextFormat(bold=True, fontSize=12))),
        (f"C{interp_row}", CellFormat(textFormat=TextFormat(bold=True))),
        # Rubric section
        (f"A{rubric_hdr_row}:D{rubric_hdr_row}", subhdr()),
        (f"A{rubric_col_hdr_row}:D{rubric_col_hdr_row}", hdr(CLR_BLUE)),
        # Empirical section
        (f"A{emp_hdr_row}:D{emp_hdr_row}", subhdr()),
        # Enrollment section
        (f"A{enr_hdr_row}:D{enr_hdr_row}", subhdr()),
        # Regression section
        (f"A{reg_hdr_row}:D{reg_hdr_row}", subhdr()),
    ]
    batch_fmt(ws, fmts)

    # ── Dropdown data validation ──────────────────────────────────────────────
    def dv_request(row, values):
        return {
            "setDataValidation": {
                "range": {
                    "sheetId": ws.id,
                    "startRowIndex": row - 1,
                    "endRowIndex": row,
                    "startColumnIndex": 1,   # col B
                    "endColumnIndex": 2,
                },
                "rule": {
                    "condition": {
                        "type": "ONE_OF_LIST",
                        "values": [{"userEnteredValue": v} for v in values],
                    },
                    "showCustomUi": True,
                    "strict": False,
                }
            }
        }

    # Add point formulas to col C of input rows
    point_rows = [
        (curr_row, RUBRIC["curriculum"]),
        (loc_row,  RUBRIC["location"]),
        (gov_row,  RUBRIC["governance"]),
        (span_row, RUBRIC["grade_span"]),
    ]
    pt_data = []
    for row_num, entries in point_rows:
        formula = switch_formula(f"B{row_num}", entries)
        pt_data.append((row_num, formula))

    # Write formulas individually (can't mix with batch write easily)
    for row_num, formula in pt_data:
        ws.update(values=[[formula]], range_name=f"C{row_num}",
                  value_input_option="USER_ENTERED")
        time.sleep(0.3)

    # Set default values for dropdowns
    ws.update(values=[["STEM"]], range_name=f"B{curr_row}", value_input_option="USER_ENTERED")
    ws.update(values=[["Urban"]], range_name=f"B{loc_row}", value_input_option="USER_ENTERED")
    ws.update(values=[["Independent"]], range_name=f"B{gov_row}", value_input_option="USER_ENTERED")
    ws.update(values=[["K-8"]], range_name=f"B{span_row}", value_input_option="USER_ENTERED")
    time.sleep(0.5)

    dv_reqs = [
        dv_request(curr_row, CURR_VALS),
        dv_request(loc_row,  LOC_VALS),
        dv_request(gov_row,  GOV_VALS),
        dv_request(span_row, SPAN_VALS),
    ]
    ws.spreadsheet.batch_update({"requests": dv_reqs})
    time.sleep(0.5)

    # ── Conditional formatting for interpretation cell ────────────────────────
    interp_cond = []
    for idx, (text, bg, fg) in enumerate([
        ("Low risk",      {"red":0.18,"green":0.62,"blue":0.31}, {"red":1,"green":1,"blue":1}),
        ("Moderate-low",  {"red":0.68,"green":0.85,"blue":0.40}, {"red":0,"green":0,"blue":0}),
        ("Moderate risk", {"red":0.95,"green":0.76,"blue":0.12}, {"red":0,"green":0,"blue":0}),
        ("Higher risk",   {"red":0.82,"green":0.17,"blue":0.17}, {"red":1,"green":1,"blue":1}),
    ]):
        interp_cond.append({
            "addConditionalFormatRule": {
                "rule": {
                    "ranges": [{
                        "sheetId": ws.id,
                        "startRowIndex": interp_row - 1,
                        "endRowIndex": interp_row,
                        "startColumnIndex": 2,
                        "endColumnIndex": 3,
                    }],
                    "booleanRule": {
                        "condition": {"type": "TEXT_CONTAINS",
                                      "values": [{"userEnteredValue": text}]},
                        "format": {"backgroundColor": bg,
                                   "textFormat": {"bold": True, "foregroundColor": fg}},
                    }
                },
                "index": idx
            }
        })
    ws.spreadsheet.batch_update({"requests": interp_cond})
    time.sleep(0.5)

    # ── Column widths ─────────────────────────────────────────────────────────
    set_column_width(ws, "A", 330)
    set_column_width(ws, "B", 200)
    set_column_width(ws, "C", 120)
    set_column_width(ws, "D", 380)
    ws.freeze(rows=1)

    print(f"  Pre-Opening Model tab done ({len(rows)} rows).")


# ── Main ──────────────────────────────────────────────────────────────────────
if __name__ == "__main__":
    print("Loading pre-opening data...")
    data = load_preopen()
    print(f"  {len(data)} schools loaded from preopen_model.csv")

    print("Connecting to Google Sheet...")
    gc = gspread.oauth()
    sh = gc.open(SHEET_NAME)
    print(f"  Opened: {sh.url}")

    # Get or create the tab
    titles = [ws.title for ws in sh.worksheets()]
    if "Pre-Opening Model" in titles:
        ws_pre = sh.worksheet("Pre-Opening Model")
    else:
        ws_pre = sh.add_worksheet("Pre-Opening Model", rows=300, cols=6)

    print("Building Pre-Opening Model tab...")
    build_preopen_tab(ws_pre, data)

    # Move tab to position 5 (after Model Validation); preserve Applicant Calculator if present
    all_titles    = [ws.title for ws in sh.worksheets()]
    ws_portfolio  = sh.worksheet("Portfolio")
    ws_modern     = sh.worksheet("CPF 2020-2025")
    ws_older      = sh.worksheet("CPF 2015-2020")
    ws_validation = sh.worksheet("Model Validation")
    ws_settings   = sh.worksheet("⚙ Settings")
    ws_notes      = sh.worksheet("Model Notes")
    order = [ws_portfolio, ws_modern, ws_older, ws_validation, ws_pre, ws_settings, ws_notes]
    if "Applicant Calculator" in all_titles:
        ws_calc = sh.worksheet("Applicant Calculator")
        order = [ws_calc] + order
    sh.reorder_worksheets(order)
    time.sleep(0.5)

    print(f"\nDone! Open at:\n  {sh.url}")
