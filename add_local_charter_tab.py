"""
add_local_charter_tab.py
Adds a "Local Charter Portfolio" tab to the SCSC Charter School CPF Risk Tool sheet.

Shows all 48 Georgia locally authorized charter schools (from FY25 SCSC master list)
with CCRPI-based academic scores and FESR-based financial scores, sorted by risk score.

Data sources:
  - data/local_charter_dataset.csv  (built by build_local_charter_dataset.py)
  - CCRPI single scores: GOSA, 2023-24 school year
  - FESR star ratings: GOSA FY2024 (School_FESR_FY24_for_Display.xls)

Score methodology:
  Academic proxy  = CCRPI → Exceeds(≥80)/Meets(65-79)/Approaches(50-64)/DNM(<50) → 100/75/50/0
  Financial proxy = FESR stars → 4.5-5★=95, 3.5-4★=80, 2.5-3★=65, 1.5-2★=40, 0.5-1★=20
  Risk score      = 50% academic + 50% financial (ops not available; weights renormalize)

Run after build_local_charter_dataset.py:
  py -3.14 add_local_charter_tab.py
"""

import csv
import os
import time
import gspread
from gspread_formatting import (
    format_cell_ranges, CellFormat, Color, TextFormat,
    set_column_width,
)
from gspread.utils import rowcol_to_a1

DATA_DIR    = os.path.join(os.path.dirname(os.path.abspath(__file__)), "data")
DATASET_CSV = os.path.join(DATA_DIR, "local_charter_dataset.csv")
SHEET_NAME  = "SCSC Charter School CPF Risk Tool"
TAB_NAME    = "Local Charter Portfolio"

# ── Colours ───────────────────────────────────────────────────────────────────
CLR_NAVY    = Color(0.11, 0.27, 0.47)
CLR_BLUE    = Color(0.26, 0.49, 0.70)
CLR_TEAL    = Color(0.13, 0.45, 0.48)   # distinct from SCSC navy/blue
CLR_WHITE   = Color(1, 1, 1)
CLR_LGRAY   = Color(0.93, 0.93, 0.93)
CLR_MGRAY   = Color(0.80, 0.80, 0.80)

# Risk tier colours (match SCSC Portfolio tab)
CLR_HIGH    = Color(0.96, 0.80, 0.80)   # light red
CLR_MOD     = Color(1.00, 0.95, 0.71)   # light yellow
CLR_LOW     = Color(0.82, 0.93, 0.75)   # light green

# Risk tier thresholds
TIER_HIGH   = 50    # score < 50  → High Risk
TIER_MOD    = 75    # score 50-74 → Moderate Risk; ≥75 → Low Risk

# ── Grade span display ────────────────────────────────────────────────────────
SPAN_DISPLAY = {"K12": "K-12", "ESMS": "K-8", "MSHS": "6-12/MS-HS", "ES": "K-5/6"}

# ── Helpers ───────────────────────────────────────────────────────────────────
def hdr(bg=None, size=10):
    return CellFormat(
        backgroundColor=bg or CLR_NAVY,
        textFormat=TextFormat(bold=True, foregroundColor=CLR_WHITE, fontSize=size),
        horizontalAlignment="CENTER", verticalAlignment="MIDDLE",
    )

def subhdr(bg=None):
    return CellFormat(
        backgroundColor=bg or CLR_TEAL,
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
    end_row = start_row + len(rows) - 1
    end_col = max(len(r) for r in rows)
    rng = f"A{start_row}:{rowcol_to_a1(end_row, end_col)}"
    ws.update(values=rows, range_name=rng, value_input_option="USER_ENTERED")
    time.sleep(pause)

def batch_fmt(ws, fmt_list):
    format_cell_ranges(ws, fmt_list)
    time.sleep(0.5)

def risk_tier(score):
    if score == "" or score is None:
        return "–"
    s = float(score)
    if s < TIER_HIGH:
        return "High"
    if s < TIER_MOD:
        return "Moderate"
    return "Low"

def tier_color(score):
    t = risk_tier(score)
    if t == "High":
        return CLR_HIGH
    if t == "Moderate":
        return CLR_MOD
    if t == "Low":
        return CLR_LOW
    return CLR_WHITE

def fmt_score(v, decimals=1):
    try:
        return round(float(v), decimals)
    except (ValueError, TypeError):
        return ""

def fmt_stars(v):
    try:
        return float(v)
    except (ValueError, TypeError):
        return ""


# ── Load dataset ──────────────────────────────────────────────────────────────
def load_data():
    rows = list(csv.DictReader(open(DATASET_CSV, encoding="utf-8")))
    # Sort: missing risk score last, then ascending risk score (highest risk first)
    def sort_key(r):
        rs = r.get("risk_score", "")
        return (0 if rs == "" else 1, float(rs) if rs != "" else 999)
    return sorted(rows, key=sort_key)


# ── Build tab ─────────────────────────────────────────────────────────────────
def build_tab(ws):
    ws.clear()
    time.sleep(0.5)

    data = load_data()
    n_total = len(data)
    n_scored = sum(1 for r in data if r.get("risk_score") != "")
    n_high = sum(1 for r in data if risk_tier(r.get("risk_score")) == "High")
    n_mod  = sum(1 for r in data if risk_tier(r.get("risk_score")) == "Moderate")
    n_low  = sum(1 for r in data if risk_tier(r.get("risk_score")) == "Low")

    rows = []
    fmts = []

    def R():
        return len(rows) + 1

    # ── Title ─────────────────────────────────────────────────────────────────
    rows.append(["Local Charter Portfolio — CCRPI & FESR Risk Scores", "", "", "", "", "", "", "", "", "", "", "", ""])
    title_row = R() - 1
    rows.append([
        "Georgia locally authorized (LEA-authorized) charter schools. "
        "Academic proxy = CCRPI 2023-24 mapped to CPF designation scale. "
        "Financial proxy = FESR FY2024 stars mapped to financial score. "
        "Risk score = 50% academic + 50% financial (no ops equivalent yet). "
        "Sorted ascending by risk score — highest risk schools at top.",
        "", "", "", "", "", "", "", "", "", "", "", ""
    ])
    rows.append(["", "", "", "", "", "", "", "", "", "", "", "", ""])

    # ── Summary stats ─────────────────────────────────────────────────────────
    rows.append(["PORTFOLIO SUMMARY", "", "", "", "", "", "", "", "", "", "", "", ""])
    summ_hdr_row = R() - 1
    rows.append(["Total schools", n_total, "", "Scored (FESR+CCRPI)", n_scored, "", "", "", "", "", "", "", ""])
    rows.append(["High risk  (score < 50)", n_high, "", "Moderate risk (50–74)", n_mod, "", "Low risk  (≥ 75)", n_low, "", "", "", "", ""])
    rows.append(["", "", "", "", "", "", "", "", "", "", "", "", ""])

    # ── Methodology note ──────────────────────────────────────────────────────
    rows.append(["SCORE METHODOLOGY", "", "", "", "", "", "", "", "", "", "", "", ""])
    meth_hdr_row = R() - 1
    rows.append(["Academic proxy  (from CCRPI 2023-24)", "", "Financial proxy  (from FESR FY2024)", "", "", "", "", "", "", "", "", "", ""])
    meth_col_row = R() - 1
    rows.append(["CCRPI ≥ 80  →  Exceeds  →  100 pts", "", "★★★★★  (4.5–5.0)  →  95 pts", "", "", "", "", "", "", "", "", "", ""])
    rows.append(["CCRPI 65–79  →  Meets  →  75 pts",    "", "★★★★    (3.5–4.0)  →  80 pts", "", "", "", "", "", "", "", "", "", ""])
    rows.append(["CCRPI 50–64  →  Approaches  →  50 pts","","★★★      (2.5–3.0)  →  65 pts", "", "", "", "", "", "", "", "", "", ""])
    rows.append(["CCRPI < 50  →  DNM  →  0 pts",         "", "★★        (1.5–2.0)  →  40 pts", "", "", "", "", "", "", "", "", "", ""])
    rows.append(["",                                       "", "★          (0.5–1.0)  →  20 pts", "", "", "", "", "", "", "", "", "", ""])
    rows.append(["", "", "", "", "", "", "", "", "", "", "", "", ""])

    # ── Column header ─────────────────────────────────────────────────────────
    rows.append(["SCHOOL-LEVEL RISK SCORES", "", "", "", "", "", "", "", "", "", "", "", ""])
    data_hdr_row = R() - 1

    col_hdr = [
        "School", "Authorizer", "Opened", "Grades", "Curriculum",
        "Charter\nEnds", "CMO",
        "CCRPI\n2023-24", "FESR\nStars",
        "Academic\nProxy", "Financial\nProxy",
        "Risk\nScore", "Risk Tier",
    ]
    rows.append(col_hdr)
    col_hdr_row = R() - 1
    first_data_row = R()

    tier_row_ranges = {"High": [], "Moderate": [], "Low": [], "–": []}

    for d in data:
        span_raw = d.get("grade_span_raw") or SPAN_DISPLAY.get(d.get("grade_span", ""), d.get("grade_span", ""))
        cmo_disp = d.get("cmo_name") or ("Yes" if d.get("has_cmo") == "1" else "")
        charter_end = d.get("charter_end", "")
        ccrpi = fmt_score(d.get("ccrpi_24"), 1)
        fesr  = fmt_stars(d.get("fesr_stars"))
        acad  = fmt_score(d.get("acad_proxy"), 0)
        fin   = fmt_score(d.get("fin_proxy"), 0)
        risk  = fmt_score(d.get("risk_score"), 1)
        tier  = risk_tier(d.get("risk_score"))

        curr_map = {
            "STEM": "STEM", "classical": "Classical", "language": "Language",
            "arts": "Arts", "project_based": "Project-based", "montessori": "Montessori",
            "general": "General", "career": "Career",
        }
        curr_disp = curr_map.get(d.get("curriculum_type", ""), d.get("curriculum_type", ""))

        row_num = R()
        rows.append([
            d["school_name"], d["authorizer"], d.get("year_opened", ""),
            span_raw, curr_disp, charter_end, cmo_disp,
            ccrpi, fesr, acad, fin, risk, tier,
        ])
        tier_row_ranges[tier].append(row_num)

    last_data_row = R() - 1

    # ── Notes ─────────────────────────────────────────────────────────────────
    rows.append(["", "", "", "", "", "", "", "", "", "", "", "", ""])
    rows.append(["NOTES", "", "", "", "", "", "", "", "", "", "", "", ""])
    notes_hdr_row = R() - 1
    rows.append(["Source: FY25 SCSC Locally-Approved Charter Schools master list (scsc.georgia.gov). "
                 "1 school (Utopian Academy for the Arts 6-8/Clayton) has no FESR match — CCRPI only shown where available. "
                 "Amana Academy and Skyview Charter School had charter end dates of 6/30/2024 and may be in renewal or wind-down. "
                 "FESR measures academic performance per dollar spent; not equivalent to CPF Financial. "
                 "This model will be updated when GaDOE implements CPF-style accountability for locally authorized charters.",
                 "", "", "", "", "", "", "", "", "", "", "", ""])

    # ── Write all rows ────────────────────────────────────────────────────────
    write_rows(ws, 1, rows)

    # ── Formatting ────────────────────────────────────────────────────────────
    fmts = [
        (f"A1:M1",                               hdr(CLR_TEAL, size=13)),
        (f"A{summ_hdr_row}:M{summ_hdr_row}",     subhdr()),
        (f"A{meth_hdr_row}:M{meth_hdr_row}",     subhdr()),
        (f"A{meth_col_row}:A{meth_col_row}",      bold()),
        (f"C{meth_col_row}:C{meth_col_row}",      bold()),
        (f"A{data_hdr_row}:M{data_hdr_row}",      subhdr()),
        (f"A{col_hdr_row}:M{col_hdr_row}",        hdr(CLR_BLUE)),
        (f"A{notes_hdr_row}:M{notes_hdr_row}",    subhdr()),
        # Center numeric columns
        (f"B{first_data_row}:M{last_data_row}",   ctr()),
    ]
    # Left-align school name
    fmts.append((f"A{first_data_row}:A{last_data_row}",
                 CellFormat(horizontalAlignment="LEFT")))
    batch_fmt(ws, fmts)

    # ── Risk tier row colours ─────────────────────────────────────────────────
    tier_fmt_requests = []
    sheet_id = ws.id
    for tier, row_nums in tier_row_ranges.items():
        if not row_nums or tier == "–":
            continue
        bg = tier_color({"High": 10, "Moderate": 60, "Low": 80}.get(tier, 60))
        for rn in row_nums:
            tier_fmt_requests.append({
                "repeatCell": {
                    "range": {
                        "sheetId": sheet_id,
                        "startRowIndex": rn - 1,
                        "endRowIndex": rn,
                        "startColumnIndex": 0,
                        "endColumnIndex": 13,
                    },
                    "cell": {
                        "userEnteredFormat": {
                            "backgroundColor": {
                                "red": bg.red, "green": bg.green, "blue": bg.blue,
                            }
                        }
                    },
                    "fields": "userEnteredFormat.backgroundColor",
                }
            })
    if tier_fmt_requests:
        ws.spreadsheet.batch_update({"requests": tier_fmt_requests})
        time.sleep(0.5)

    # ── Column widths ─────────────────────────────────────────────────────────
    set_column_width(ws, "A", 270)
    set_column_width(ws, "B", 75)
    set_column_width(ws, "C", 60)
    set_column_width(ws, "D", 70)
    set_column_width(ws, "E", 110)
    set_column_width(ws, "F", 65)
    set_column_width(ws, "G", 120)
    set_column_width(ws, "H", 75)
    set_column_width(ws, "I", 55)
    set_column_width(ws, "J", 70)
    set_column_width(ws, "K", 70)
    set_column_width(ws, "L", 65)
    set_column_width(ws, "M", 80)

    ws.freeze(rows=col_hdr_row)

    print(f"  Local Charter Portfolio tab done ({n_total} schools, {n_scored} scored).")
    print(f"  Risk tiers: {n_high} High / {n_mod} Moderate / {n_low} Low")


# ── Main ──────────────────────────────────────────────────────────────────────
if __name__ == "__main__":
    print("Connecting to Google Sheet...")
    gc = gspread.oauth()
    sh = gc.open(SHEET_NAME)
    print(f"  Opened: {sh.url}")

    all_titles = [ws.title for ws in sh.worksheets()]
    if TAB_NAME in all_titles:
        ws_local = sh.worksheet(TAB_NAME)
        print(f"  Existing '{TAB_NAME}' tab found — rebuilding.")
    else:
        ws_local = sh.add_worksheet(TAB_NAME, rows=80, cols=14)
        print(f"  Created new '{TAB_NAME}' tab.")

    print("Building tab...")
    build_tab(ws_local)

    # Position: after Model Validation, before Pre-Opening Model
    all_titles = [ws.title for ws in sh.worksheets()]
    order = []
    priority = [
        "Applicant Calculator", "Predicted vs. Actual", "Portfolio",
        "CPF 2020-2025", "CPF 2015-2020", "Model Validation",
        TAB_NAME,
        "Pre-Opening Model", "⚙ Settings", "Model Notes",
    ]
    seen = set()
    for title in priority:
        if title in all_titles and title not in seen:
            order.append(sh.worksheet(title))
            seen.add(title)
    # append any remaining tabs not in priority list
    for ws in sh.worksheets():
        if ws.title not in seen:
            order.append(ws)

    sh.reorder_worksheets(order)
    time.sleep(0.5)

    print(f"\nDone! Open at:\n  {sh.url}")
