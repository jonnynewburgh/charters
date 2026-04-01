"""
build_validation_tab.py
Adds a "Predicted vs. Actual" tab to the SCSC Charter School CPF Risk Tool sheet.

For each of the 47 SCSC schools with CPF financial score data, shows:
  - Pre-opening characteristics used in the model
  - Model-predicted financial score (same rubric as Applicant Calculator)
  - Actual mean CPF financial score (from 2020-24 data)
  - Prediction error (actual - predicted)

Lets the lender see how accurate/inaccurate the model is for each school type,
and understand where it over- or under-predicts before relying on it.

Run after build_preopen_dataset.py (requires preopen_model.csv).
"""

import csv
import os
import time
import gspread
from gspread_formatting import (
    format_cell_ranges, CellFormat, Color, TextFormat,
    set_column_width, ConditionalFormatRule, BooleanCondition,
    BooleanRule, GridRange,
)
from gspread.utils import rowcol_to_a1

DATA_DIR    = os.path.join(os.path.dirname(os.path.abspath(__file__)), "data")
PREOPEN_CSV = os.path.join(DATA_DIR, "preopen_model.csv")
SHEET_NAME  = "SCSC Charter School CPF Risk Tool"

# ── Colours ───────────────────────────────────────────────────────────────────
CLR_NAVY  = Color(0.11, 0.27, 0.47)
CLR_BLUE  = Color(0.26, 0.49, 0.70)
CLR_WHITE = Color(1, 1, 1)
CLR_LGRAY = Color(0.93, 0.93, 0.93)
CLR_MGRAY = Color(0.80, 0.80, 0.80)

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
def ctr():
    return CellFormat(horizontalAlignment="CENTER")
def bold():
    return CellFormat(textFormat=TextFormat(bold=True))

def write_rows(ws, start_row, rows, pause=0.5):
    if not rows:
        return
    end_row  = start_row + len(rows) - 1
    end_col  = max(len(r) for r in rows)
    rng = f"A{start_row}:{rowcol_to_a1(end_row, end_col)}"
    ws.update(values=rows, range_name=rng, value_input_option="USER_ENTERED")
    time.sleep(pause)

def batch_fmt(ws, fmt_list):
    format_cell_ranges(ws, fmt_list)
    time.sleep(0.5)


# ── Rubric (must match build_applicant_tab.py exactly) ───────────────────────
BASE_SCORE = 85

RUBRIC = {
    "curriculum_type": {
        "STEM": 10, "classical": 10, "language": 7, "arts": 7,
        "project_based": 4, "montessori": 5, "general": 0,
        "virtual": -5, "career": -4,
    },
    "location_type": {
        "rural": 12, "suburban": 5, "urban": 0, "statewide": -5,
    },
    "governance": {   # derived from is_replication / has_cmo
        "cmo":         18,
        "replication":  0,
        "independent":  0,
    },
    "grade_span": {
        "K12": 5, "ESMS": 0, "MSHS": 0, "ES": 0,
    },
}

# Map sheet display names ↔ internal codes
CURR_DISPLAY = {
    "STEM": "STEM", "classical": "Classical", "language": "Language",
    "arts": "Arts", "project_based": "Project-based", "montessori": "Montessori",
    "general": "General", "virtual": "Virtual", "career": "Career",
}
LOC_DISPLAY = {
    "rural": "Rural", "suburban": "Suburban",
    "urban": "Urban", "statewide": "Statewide",
}
SPAN_DISPLAY = {
    "K12": "K-12", "ESMS": "K-8", "MSHS": "6-12", "ES": "K-5/6",
}


def predicted_score(row):
    curr_pts  = RUBRIC["curriculum_type"].get(row["curriculum_type"], 0)
    loc_pts   = RUBRIC["location_type"].get(row["location_type"], 0)
    if int(float(row.get("has_cmo", 0) or 0)):
        gov_pts = RUBRIC["governance"]["cmo"]
    elif int(float(row.get("is_replication", 0) or 0)):
        gov_pts = RUBRIC["governance"]["replication"]
    else:
        gov_pts = RUBRIC["governance"]["independent"]
    span_pts  = RUBRIC["grade_span"].get(row["grade_span"], 0)
    return BASE_SCORE + curr_pts + loc_pts + gov_pts + span_pts


def governance_label(row):
    if int(float(row.get("has_cmo", 0) or 0)):
        return "CMO-managed"
    if int(float(row.get("is_replication", 0) or 0)):
        return "Replication"
    return "Independent"


def f(v):
    try:
        return float(v) if v else None
    except (ValueError, TypeError):
        return None


# ── Load and score data ───────────────────────────────────────────────────────
def load_scored_data():
    rows = list(csv.DictReader(open(PREOPEN_CSV, encoding="utf-8")))
    scored = []
    for r in rows:
        actual = f(r["mean_fin_score"])
        if actual is None:
            continue
        pred   = predicted_score(r)
        error  = round(actual - pred, 1)
        scored.append({
            "school_name":     r["school_name"],
            "opening_year":    r["opening_year"],
            "curriculum":      CURR_DISPLAY.get(r["curriculum_type"], r["curriculum_type"]),
            "location":        LOC_DISPLAY.get(r["location_type"], r["location_type"]),
            "governance":      governance_label(r),
            "grade_span":      SPAN_DISPLAY.get(r["grade_span"], r["grade_span"]),
            "enroll_yr1":      r["enroll_yr1"],
            "n_cpf_years":     r["n_cpf_years"],
            "predicted":       pred,
            "actual":          round(actual, 1),
            "error":           error,
            "abs_error":       abs(error),
        })
    return scored


# ── Build tab ─────────────────────────────────────────────────────────────────
def build_validation_tab(ws):
    ws.clear()
    time.sleep(0.5)

    data   = load_scored_data()
    errors = [d["error"] for d in data]
    abs_errors = [d["abs_error"] for d in data]
    n = len(data)
    mae   = sum(abs_errors) / n
    me    = sum(errors) / n
    rmse  = (sum(e**2 for e in errors) / n) ** 0.5
    within_5  = sum(1 for e in abs_errors if e <= 5)
    within_10 = sum(1 for e in abs_errors if e <= 10)

    rows = []
    fmts = []

    def R():
        return len(rows) + 1

    # ── Title ─────────────────────────────────────────────────────────────────
    rows.append(["Predicted vs. Actual — Model Validation", "", "", "", "", "", "", "", "", "", ""])
    title_row = R() - 1
    rows.append([
        "Shows how the Applicant Calculator's rubric would have predicted each school's CPF financial score "
        "before it opened, vs. its actual mean financial score (2020-24 CPF data). "
        "Use this to understand the model's accuracy and where it tends to over- or under-predict.",
        "", "", "", "", "", "", "", "", "", ""
    ])
    rows.append(["", "", "", "", "", "", "", "", "", "", ""])

    # ── Model accuracy summary ─────────────────────────────────────────────────
    rows.append(["MODEL ACCURACY SUMMARY", "", "", "", "", "", "", "", "", "", ""])
    acc_hdr_row = R() - 1
    rows.append(["Metric", "Value", "Interpretation", "", "", "", "", "", "", "", ""])
    acc_col_hdr_row = R() - 1
    rows.append(["Number of schools", n, "Schools with CPF financial score data (2020-24)", "", "", "", "", "", "", "", ""])
    rows.append(["Mean absolute error (MAE)", round(mae, 1), "Average |predicted − actual| in score points", "", "", "", "", "", "", "", ""])
    rows.append(["Mean error (bias)", round(me, 1),
                 "Positive = model under-predicts on average; Negative = over-predicts", "", "", "", "", "", "", "", ""])
    rows.append(["Root mean squared error", round(rmse, 1), "Penalizes large misses more than MAE", "", "", "", "", "", "", "", ""])
    rows.append([f"Within 5 points", f"{within_5}/{n}  ({100*within_5//n}%)", "Schools where |error| ≤ 5 points", "", "", "", "", "", "", "", ""])
    rows.append([f"Within 10 points", f"{within_10}/{n}  ({100*within_10//n}%)", "Schools where |error| ≤ 10 points", "", "", "", "", "", "", "", ""])
    rows.append(["", "", "", "", "", "", "", "", "", "", ""])

    # ── Column header ─────────────────────────────────────────────────────────
    rows.append(["SCHOOL-LEVEL PREDICTIONS", "", "", "", "", "", "", "", "", "", ""])
    data_hdr_row = R() - 1
    rows.append([
        "Sorted by prediction error descending: schools that most outperformed predictions at top, "
        "schools that most underperformed at bottom. Helps identify where the model is weakest.",
        "", "", "", "", "", "", "", "", "", ""
    ])
    rows.append(["", "", "", "", "", "", "", "", "", "", ""])

    col_hdr = [
        "School", "Opening\nYear", "Curriculum", "Location", "Governance",
        "Grade Span", "Year 1\nEnrollment", "CPF\nYears",
        "Predicted\nScore", "Actual\nScore", "Error\n(Actual − Predicted)",
    ]
    rows.append(col_hdr)
    col_hdr_row = R() - 1

    # Sort by error descending (largest over-prediction at top, under-prediction at bottom)
    sorted_data = sorted(data, key=lambda d: -d["error"])
    first_data_row = R()

    for d in sorted_data:
        enr = f"{int(float(d['enroll_yr1'])):,}" if d["enroll_yr1"] else "—"
        rows.append([
            d["school_name"],
            d["opening_year"],
            d["curriculum"],
            d["location"],
            d["governance"],
            d["grade_span"],
            enr,
            d["n_cpf_years"],
            d["predicted"],
            d["actual"],
            d["error"],
        ])

    last_data_row = R() - 1

    # ── Error legend ──────────────────────────────────────────────────────────
    rows.append(["", "", "", "", "", "", "", "", "", "", ""])
    rows.append(["Error column guide:", "", "", "", "", "", "", "", "", "", ""])
    rows.append(["  Green (≥ +5)", "Model under-predicted — school outperformed expectations", "", "", "", "", "", "", "", "", ""])
    rows.append(["  Red (≤ −5)", "Model over-predicted — school underperformed expectations", "", "", "", "", "", "", "", "", ""])
    rows.append(["  White (−4 to +4)", "Model was approximately correct (within 5 points)", "", "", "", "", "", "", "", "", ""])

    # ── Write rows ────────────────────────────────────────────────────────────
    write_rows(ws, 1, rows)

    # ── Formatting ────────────────────────────────────────────────────────────
    fmts = [
        (f"A1:K1",                               hdr(size=13)),
        (f"A{acc_hdr_row}:K{acc_hdr_row}",       subhdr()),
        (f"A{acc_col_hdr_row}:K{acc_col_hdr_row}", hdr(CLR_BLUE)),
        (f"A{data_hdr_row}:K{data_hdr_row}",     subhdr()),
        (f"A{col_hdr_row}:K{col_hdr_row}",       hdr(CLR_BLUE)),
        # Center numeric/short columns
        (f"B{first_data_row}:J{last_data_row}",  ctr()),
    ]
    batch_fmt(ws, fmts)

    # ── Conditional formatting: error column (K) ──────────────────────────────
    sheet_id = ws.id
    error_col_idx = 10  # col K = index 10 (0-based)

    cf_requests = [
        # Green: error >= 5 (model under-predicted, school outperformed)
        {
            "addConditionalFormatRule": {
                "rule": {
                    "ranges": [{
                        "sheetId": sheet_id,
                        "startRowIndex": first_data_row - 1,
                        "endRowIndex": last_data_row,
                        "startColumnIndex": error_col_idx,
                        "endColumnIndex": error_col_idx + 1,
                    }],
                    "booleanRule": {
                        "condition": {
                            "type": "NUMBER_GREATER",
                            "values": [{"userEnteredValue": "4"}],
                        },
                        "format": {
                            "backgroundColor": {"red": 0.68, "green": 0.85, "blue": 0.40},
                            "textFormat": {"foregroundColor": {"red": 0, "green": 0, "blue": 0}},
                        },
                    }
                },
                "index": 0
            }
        },
        # Red: error <= -5 (model over-predicted, school underperformed)
        {
            "addConditionalFormatRule": {
                "rule": {
                    "ranges": [{
                        "sheetId": sheet_id,
                        "startRowIndex": first_data_row - 1,
                        "endRowIndex": last_data_row,
                        "startColumnIndex": error_col_idx,
                        "endColumnIndex": error_col_idx + 1,
                    }],
                    "booleanRule": {
                        "condition": {
                            "type": "NUMBER_LESS",
                            "values": [{"userEnteredValue": "-4"}],
                        },
                        "format": {
                            "backgroundColor": {"red": 0.96, "green": 0.80, "blue": 0.80},
                            "textFormat": {"foregroundColor": {"red": 0, "green": 0, "blue": 0}},
                        },
                    }
                },
                "index": 1
            }
        },
    ]
    ws.spreadsheet.batch_update({"requests": cf_requests})
    time.sleep(0.5)

    # ── Column widths ─────────────────────────────────────────────────────────
    set_column_width(ws, "A", 260)
    set_column_width(ws, "B", 70)
    set_column_width(ws, "C", 120)
    set_column_width(ws, "D", 90)
    set_column_width(ws, "E", 110)
    set_column_width(ws, "F", 85)
    set_column_width(ws, "G", 90)
    set_column_width(ws, "H", 65)
    set_column_width(ws, "I", 80)
    set_column_width(ws, "J", 80)
    set_column_width(ws, "K", 105)
    ws.freeze(rows=col_hdr_row)

    print(f"  Predicted vs. Actual tab done ({n} schools, MAE={mae:.1f} pts).")


# ── Main ──────────────────────────────────────────────────────────────────────
if __name__ == "__main__":
    print("Connecting to Google Sheet...")
    gc = gspread.oauth()
    sh = gc.open(SHEET_NAME)
    print(f"  Opened: {sh.url}")

    titles = [ws.title for ws in sh.worksheets()]
    if "Predicted vs. Actual" in titles:
        ws_val = sh.worksheet("Predicted vs. Actual")
        print("  Existing tab found — rebuilding.")
    else:
        ws_val = sh.add_worksheet("Predicted vs. Actual", rows=80, cols=12)
        print("  Created new 'Predicted vs. Actual' tab.")

    print("Building tab...")
    build_validation_tab(ws_val)

    # Position: after Applicant Calculator, before Portfolio
    ws_calc      = sh.worksheet("Applicant Calculator")
    ws_portfolio = sh.worksheet("Portfolio")
    ws_modern    = sh.worksheet("CPF 2020-2025")
    ws_older     = sh.worksheet("CPF 2015-2020")
    ws_validation = sh.worksheet("Model Validation")
    ws_pre       = sh.worksheet("Pre-Opening Model")
    ws_settings  = sh.worksheet("⚙ Settings")
    ws_notes     = sh.worksheet("Model Notes")

    sh.reorder_worksheets([
        ws_calc, ws_val, ws_portfolio, ws_modern, ws_older,
        ws_validation, ws_pre, ws_settings, ws_notes
    ])
    time.sleep(0.5)

    print(f"\nDone! Open at:\n  {sh.url}")
