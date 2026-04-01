import sys
sys.stdout.reconfigure(encoding='utf-8')

"""
rebuild_sheet.py
Rebuilds the SCSC Charter School CPF Risk Tool into 5 clean tabs:

  1. README         — what this is, what each tab contains
  2. Portfolio      — all schools (SCSC state + locally authorized), risk scores
  3. Model          — applicant calculator + pre-opening model + validation + notes
  4. CPF Data       — all CPF records 2015-2025 in one place
  5. ⚙ Settings     — weight/threshold reference (kept from existing sheet)

All previous individual tabs are hidden (not deleted).

Run:
  py -3.14 rebuild_sheet.py

Dependencies:
  - data/cpf_all_years.csv         (SCSC CPF data)
  - data/local_charter_dataset.csv (built by build_local_charter_dataset.py)
  - data/preopen_model.csv         (built by build_preopen_dataset.py)
"""

import csv
import math
import os
import time

import gspread
from gspread_formatting import (
    format_cell_ranges, CellFormat, Color, TextFormat,
    set_column_width,
)
from gspread.utils import rowcol_to_a1

# ── Paths ─────────────────────────────────────────────────────────────────────
DATA_DIR        = os.path.join(os.path.dirname(os.path.abspath(__file__)), "data")
CPF_CSV         = os.path.join(DATA_DIR, "cpf_all_years.csv")
LOCAL_CSV       = os.path.join(DATA_DIR, "local_charter_dataset.csv")
PREOPEN_CSV     = os.path.join(DATA_DIR, "preopen_model.csv")
SHEET_NAME      = "SCSC Charter School CPF Risk Tool"

# ── Colours ───────────────────────────────────────────────────────────────────
CLR_NAVY   = Color(0.11, 0.27, 0.47)
CLR_BLUE   = Color(0.26, 0.49, 0.70)
CLR_TEAL   = Color(0.13, 0.45, 0.48)
CLR_WHITE  = Color(1, 1, 1)
CLR_BLACK  = Color(0, 0, 0)
CLR_LGRAY  = Color(0.93, 0.93, 0.93)
CLR_YELLOW = Color(1.0, 0.96, 0.80)
CLR_GREEN  = Color(0.18, 0.62, 0.31)
CLR_AMBER  = Color(0.95, 0.76, 0.12)
CLR_RED    = Color(0.82, 0.17, 0.17)

# Risk tier row background colours (lighter, used for row fills)
BG_HIGH = Color(0.96, 0.80, 0.80)
BG_MOD  = Color(1.00, 0.95, 0.71)
BG_LOW  = Color(0.82, 0.93, 0.75)

# ── Format helpers ────────────────────────────────────────────────────────────
def hdr(bg=None, size=10):
    return CellFormat(
        backgroundColor=bg or CLR_NAVY,
        textFormat=TextFormat(bold=True, foregroundColor=CLR_WHITE, fontSize=size),
        horizontalAlignment="CENTER", verticalAlignment="MIDDLE",
    )

def subhdr(bg=None):
    return CellFormat(
        backgroundColor=bg or CLR_BLUE,
        textFormat=TextFormat(bold=True, foregroundColor=CLR_WHITE, fontSize=9),
        horizontalAlignment="LEFT",
    )

def bold():
    return CellFormat(textFormat=TextFormat(bold=True))

def ctr():
    return CellFormat(horizontalAlignment="CENTER")

def input_cell():
    return CellFormat(
        backgroundColor=CLR_YELLOW,
        textFormat=TextFormat(fontSize=10),
        horizontalAlignment="CENTER",
    )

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


# ── SCSC scoring constants ────────────────────────────────────────────────────
DESIG_SCORE = {
    "Exceeds": 100, "Meets": 75, "Approaches": 50,
    "Varied": 40, "DNM": 0,
}
WEIGHTS = {"academic": 0.40, "financial": 0.40, "operational": 0.20}

SCSC_SCHOOLS = [
    ("Academy for Classical Education",              2014),
    ("Amana Academy West Atlanta",                   2022),
    ("Atlanta Heights Charter School",               2012),
    ("Atlanta SMART Academy",                        2019),
    ("Atlanta Unbound Academy",                      2019),
    ("Baconton Community Charter School",            2000),
    ("BIA Charter School",                           None),
    ("Cherokee Charter Academy",                     2011),
    ("Cirrus Academy Charter School",                2016),
    ("Coweta Charter Academy",                       2010),
    ("DeKalb Brilliance Academy",                    2022),
    ("DELTA STEAM Academy",                          2019),
    ("Destinations Career Academy of Georgia",       2023),
    ("DuBois Integrity Academy",                     2016),
    ("Ethos Classical Charter School",               2019),
    ("Fulton Leadership Academy",                    2010),
    ("Furlow Charter School",                        2016),
    ("Genesis Innovation Academy for Boys",          2017),
    ("Genesis Innovation Academy for Girls",         2017),
    ("Georgia Connections Academy",                  2011),
    ("Georgia Cyber Academy",                        2014),
    ("Georgia Fugees Academy",                       2019),
    ("Georgia School for Innovation and the Classics", 2016),
    ("International Academy of Smyrna",              2011),
    ("International Charter Academy of Georgia",     2018),
    ("International Charter School of Atlanta",      2016),
    ("Ivy Prep Academy at Kirkwood",                 2016),
    ("Liberation Academy",                           2023),
    ("Liberty Tech Charter School",                  2016),
    ("Miles Ahead Charter School",                   2023),
    ("Northwest Classical Academy",                  2021),
    ("Odyssey Charter School",                       2017),
    ("Pataula Charter Academy",                      2010),
    ("PEACE Academy Charter",                        2023),
    ("Resurgence Hall Charter School",               2017),
    ("Resurgence Hall Middle Academy",               2022),
    ("RISE Preparatory Charter School",              2023),
    ("SAIL School for Arts-Infused Learning",        2017),
    ("Sankofa Montessori",                           2023),
    ("Scintilla Charter Academy",                    2016),
    ("SLAM Academy of Atlanta",                      2018),
    ("Southwest Georgia STEM",                       2016),
    ("Spring Creek Charter Academy",                 2019),
    ("Statesboro STEAM Academy",                     2016),
    ("The Anchor School",                            2023),
    ("Utopian Academy for the Arts Charter School",  2014),
    ("Utopian Academy for the Arts Trilith",         2023),
    ("Yi Hwang Academy of Language Excellence",      2019),
    ("Zest Preparatory Academy Charter School",      2023),
]
SCHOOL_OPENING = {s[0]: s[1] for s in SCSC_SCHOOLS}

CLOSED_SCSC = {"RISE Preparatory Charter School", "Zest Preparatory Academy Charter School"}


def term_status(opening_year, current_year=2026):
    if not opening_year:
        return "Unknown", "Unknown", "No"
    age = current_year - opening_year
    term = (age // 5) + 1
    year_in_term = (age % 5) + 1
    approaching = "Yes" if year_in_term >= 4 else "No"
    return f"Term {term}", f"Year {year_in_term}", approaching


def compute_traj_penalty(school, by_school):
    history = sorted(
        [r for r in by_school.get(school, []) if r.get("ops_score")],
        key=lambda r: r["school_year"],
    )
    if len(history) < 2:
        return 0
    recent = history[-3:]
    declines = sum(
        1 for i in range(1, len(recent))
        if float(recent[i]["ops_score"]) < float(recent[i - 1]["ops_score"])
    )
    return -declines * 5


def score_scsc(rec, traj_pen, term_adj):
    acad = DESIG_SCORE.get(rec.get("academic", ""), None)
    try:
        i1 = float(rec["fin_ind1"]) if rec.get("fin_ind1") else None
        i2 = float(rec["fin_ind2"]) if rec.get("fin_ind2") else None
        fin = (i1 + i2) / 2 if (i1 and i2) else (i1 or i2)
    except (ValueError, TypeError):
        fin = None
    try:
        ops = float(rec["ops_score"]) if rec.get("ops_score") else None
    except (ValueError, TypeError):
        ops = None

    parts = {k: v for k, v in [("a", acad), ("f", fin), ("o", ops)] if v is not None}
    if not parts:
        return None
    wmap = {"a": WEIGHTS["academic"], "f": WEIGHTS["financial"], "o": WEIGHTS["operational"]}
    total_w = sum(wmap[k] for k in parts)
    raw = sum(parts[k] * (wmap[k] / total_w) for k in parts)
    return max(0, round(raw + traj_pen + term_adj, 1))


def risk_tier(score):
    if score is None:
        return "No Data"
    if score >= 75:
        return "Low"
    if score >= 50:
        return "Moderate"
    return "High"


def _f(v):
    try:
        return float(v) if v else None
    except (ValueError, TypeError):
        return None


# ═══════════════════════════════════════════════════════════════════════════════
# TAB 1 — README
# ═══════════════════════════════════════════════════════════════════════════════

def build_readme(ws):
    ws.clear()
    rows = [
        ["SCSC Charter School CPF Risk Tool", "", ""],
        ["", "", ""],
        ["WHAT THIS IS", "", ""],
        [
            "A risk scoring tool for Georgia charter school loans. "
            "Covers all 49 SCSC state-authorized charter schools and 48 locally authorized (LEA-authorized) charters.",
            "", ""
        ],
        ["Updated March 2026.", "", ""],
        ["", "", ""],
        ["TABS", "", ""],
        ["Tab", "What it contains", "When to use it"],
        ["Portfolio",
         "All 97 schools — SCSC state + locally authorized — scored by renewal risk. "
         "Sorted highest risk first. Color-coded: red=High, yellow=Moderate, green=Low.",
         "Start here. Find any school and see its risk score at a glance."],
        ["Model",
         "Applicant Calculator (predict risk before a school opens) + "
         "Pre-Opening Model data + Model Validation + Model Notes.",
         "When evaluating a new applicant, or to understand the methodology."],
        ["CPF Data",
         "All CPF records 2015-2025 for SCSC schools. "
         "Modern (2020-25): Academic/Financial/Operational designations + scores. "
         "Older (2015-20): Numeric point scores.",
         "When you need the underlying CPF history for a specific school."],
        ["⚙ Settings",
         "Model weights (Academic/Financial/Operational) and tier thresholds. "
         "For reference — SCSC portfolio scores use 40/40/20 weights by default.",
         "If you want to understand or adjust the weighting assumptions."],
        ["", "", ""],
        ["RISK SCORE", "", ""],
        ["SCSC schools",
         "Weighted average of Academic designation (40%), Financial score avg (40%), Operational score (20%). "
         "Adjustments: −5 pts per year of declining ops trend; −10 pts for Term 1 schools approaching renewal.",
         ""],
        ["Locally authorized",
         "CCRPI 2023-24 mapped to academic proxy (≥80=Exceeds, 65-79=Meets, 50-64=Approaches, <50=DNM). "
         "FESR FY2024 stars mapped to financial proxy (4.5-5★=95, 3.5-4★=80, 2.5-3★=65, 1.5-2★=40, 0.5-1★=20). "
         "50% academic + 50% financial (no ops equivalent yet).",
         ""],
        ["", "", ""],
        ["DATA SOURCES", "", ""],
        ["SCSC CPF data", "GA SCSC Comprehensive Performance Framework annual reports, 2015-16 through 2024-25.", ""],
        ["CCRPI", "GaDOE College and Career Readiness Performance Index, 2023-24 school year.", ""],
        ["FESR", "GOSA Financial Efficiency Star Rating FY2024 (download.gosa.ga.gov).", ""],
        ["Local charter list", "FY25 SCSC Locally-Approved Charter Schools master list (scsc.georgia.gov).", ""],
        ["", "", ""],
        ["TO REFRESH", "", ""],
        ["SCSC scores", "Run: build_cpf_sheet.py → build_preopen_dataset.py → add_preopen_tab.py → build_applicant_tab.py → build_validation_tab.py → rebuild_sheet.py", ""],
        ["Local charter scores", "Run: build_local_charter_dataset.py → rebuild_sheet.py", ""],
        ["Full rebuild", "Run rebuild_sheet.py after updating any source data.", ""],
    ]

    write_rows(ws, 1, rows)
    fmts = [
        ("A1:C1", hdr(size=13)),
        ("A3:C3", subhdr()),
        ("A7:C7", subhdr()),
        ("A8:C8", hdr(CLR_BLUE)),
        ("A14:C14", subhdr()),
        ("A18:C18", subhdr()),
        ("A22:C22", subhdr()),
        (f"A8", bold()), (f"A9", bold()), (f"A10", bold()),
        (f"A11", bold()), (f"A12", bold()),
    ]
    batch_fmt(ws, fmts)
    set_column_width(ws, "A", 180)
    set_column_width(ws, "B", 540)
    set_column_width(ws, "C", 220)
    ws.freeze(rows=1)
    print("  README tab done.")


# ═══════════════════════════════════════════════════════════════════════════════
# TAB 2 — COMBINED PORTFOLIO
# ═══════════════════════════════════════════════════════════════════════════════

def build_portfolio(ws, cpf_records, local_records):
    ws.clear()

    # ── Build SCSC rows ────────────────────────────────────────────────────────
    by_school = {}
    for r in cpf_records:
        by_school.setdefault(r["school_name"], []).append(r)

    current = {}
    for r in cpf_records:
        name = r["school_name"]
        if name not in current or r["school_year"] > current[name]["school_year"]:
            current[name] = r

    scsc_rows = []
    for school, opening in SCSC_SCHOOLS:
        rec = current.get(school, {})
        term_label, year_label, approaching = term_status(opening)
        traj = compute_traj_penalty(school, by_school)
        term_adj = -10 if term_label == "Term 1" and approaching == "Yes" else 0
        score = score_scsc(rec, traj, term_adj) if rec else None
        tier = risk_tier(score)

        acad = rec.get("academic", "")
        try:
            i1 = float(rec["fin_ind1"]) if rec.get("fin_ind1") else None
            i2 = float(rec["fin_ind2"]) if rec.get("fin_ind2") else None
            fin_disp = round((i1 + i2) / 2, 0) if (i1 and i2) else (i1 or i2 or "")
        except (ValueError, TypeError):
            fin_disp = ""
        ops = rec.get("ops_score", "")
        data_yr = rec.get("school_year", "No Data")
        closed_flag = "Closed" if school in CLOSED_SCSC else ""

        scsc_rows.append({
            "school": school,
            "type": "SCSC State",
            "authorizer": "SCSC",
            "opened": opening or "",
            "grades": "",
            "charter_end": "",
            "academic": acad,
            "financial": fin_disp,
            "ops": ops,
            "traj_adj": traj if traj else "",
            "score": score if score is not None else "",
            "tier": tier,
            "data_year": data_yr,
            "closed": closed_flag,
        })

    # ── Build local charter rows ───────────────────────────────────────────────
    local_rows = []
    for r in local_records:
        score = _f(r.get("risk_score"))
        ccrpi = _f(r.get("ccrpi_24"))
        fesr = _f(r.get("fesr_stars"))
        acad_proxy = r.get("acad_proxy", "")
        fin_proxy = r.get("fin_proxy", "")
        # Academic display: show CCRPI and designation
        acad_disp = f"{r.get('ccrpi_desig','')} ({ccrpi:.0f})" if ccrpi else r.get("ccrpi_desig", "")
        # Financial display: show FESR stars
        fin_disp = f"★×{fesr:.1f}" if fesr else ""

        span_map = {"K12": "K-12", "ESMS": "K-8", "MSHS": "6-12/HS", "ES": "K-5/6"}
        grades = span_map.get(r.get("grade_span", ""), r.get("grade_span", ""))

        local_rows.append({
            "school": r["school_name"],
            "type": "Local Charter",
            "authorizer": r.get("authorizer", ""),
            "opened": r.get("year_opened", ""),
            "grades": grades,
            "charter_end": r.get("charter_end", ""),
            "academic": acad_disp,
            "financial": fin_disp,
            "ops": "",
            "traj_adj": "",
            "score": round(score, 1) if score is not None else "",
            "tier": risk_tier(score),
            "data_year": "CCRPI 2023-24 / FESR FY24",
            "closed": "",
        })

    # ── Combine and sort ───────────────────────────────────────────────────────
    all_school_rows = scsc_rows + local_rows
    def sort_key(r):
        s = r["score"]
        return (0 if s == "" else 1, float(s) if s != "" else 999)
    all_school_rows.sort(key=sort_key)

    n_scsc = sum(1 for r in all_school_rows if r["type"] == "SCSC State")
    n_local = sum(1 for r in all_school_rows if r["type"] == "Local Charter")
    n_high = sum(1 for r in all_school_rows if r["tier"] == "High")
    n_mod = sum(1 for r in all_school_rows if r["tier"] == "Moderate")
    n_low = sum(1 for r in all_school_rows if r["tier"] == "Low")

    # ── Build sheet rows ───────────────────────────────────────────────────────
    rows_out = []

    def R():
        return len(rows_out) + 1

    rows_out.append(["Charter School Portfolio — Risk Scores", "", "", "", "", "", "", "", "", "", "", "", ""])
    rows_out.append([
        f"{n_scsc} SCSC state-authorized + {n_local} locally authorized = {n_scsc+n_local} total schools. "
        f"Sorted by risk score ascending (highest risk first). "
        f"SCSC scores: 40% academic / 40% financial / 20% operational + trajectory and term adjustments. "
        f"Local charter scores: 50% CCRPI-proxy / 50% FESR-proxy.",
        "", "", "", "", "", "", "", "", "", "", "", ""])
    rows_out.append(["", "", "", "", "", "", "", "", "", "", "", "", ""])

    # Summary
    rows_out.append(["SUMMARY", "", "", "", "", "", "", "", "", "", "", "", ""])
    summ_hdr = R() - 1
    rows_out.append([
        f"High risk (score < 50): {n_high}",
        f"Moderate (50–74): {n_mod}",
        f"Low risk (≥ 75): {n_low}",
        "", "", "", "", "", "", "", "", "", ""
    ])
    rows_out.append(["", "", "", "", "", "", "", "", "", "", "", "", ""])

    # Column header
    col_hdr = [
        "School", "Type", "Authorizer", "Opened", "Grades",
        "Charter\nEnds", "Academic", "Financial", "Ops",
        "Traj.\nAdj", "Risk\nScore", "Risk Tier", "Data Year",
    ]
    rows_out.append(col_hdr)
    col_hdr_row = R() - 1
    first_data_row = R()

    tier_rows = {"High": [], "Moderate": [], "Low": [], "No Data": []}

    for d in all_school_rows:
        rn = R()
        rows_out.append([
            d["school"], d["type"], d["authorizer"], d["opened"], d["grades"],
            d["charter_end"], d["academic"], d["financial"], d["ops"],
            d["traj_adj"], d["score"], d["tier"], d["data_year"],
        ])
        tier_rows[d["tier"]].append(rn)

    last_data_row = R() - 1

    write_rows(ws, 1, rows_out)

    # ── Formatting ────────────────────────────────────────────────────────────
    fmts = [
        ("A1:M1", hdr(size=13)),
        (f"A{summ_hdr}:M{summ_hdr}", subhdr()),
        (f"A{col_hdr_row}:M{col_hdr_row}", hdr(CLR_BLUE)),
        (f"B{first_data_row}:M{last_data_row}", ctr()),
        (f"A{first_data_row}:A{last_data_row}",
         CellFormat(horizontalAlignment="LEFT")),
    ]
    batch_fmt(ws, fmts)

    # Row colour by tier
    sheet_id = ws.id
    tier_colors = {
        "High":     (BG_HIGH.red, BG_HIGH.green, BG_HIGH.blue),
        "Moderate": (BG_MOD.red, BG_MOD.green, BG_MOD.blue),
        "Low":      (BG_LOW.red, BG_LOW.green, BG_LOW.blue),
    }
    batch_reqs = []
    for tier, rns in tier_rows.items():
        if tier not in tier_colors or not rns:
            continue
        r, g, b = tier_colors[tier]
        for rn in rns:
            batch_reqs.append({
                "repeatCell": {
                    "range": {"sheetId": sheet_id, "startRowIndex": rn-1,
                               "endRowIndex": rn, "startColumnIndex": 0,
                               "endColumnIndex": 13},
                    "cell": {"userEnteredFormat": {"backgroundColor": {"red": r, "green": g, "blue": b}}},
                    "fields": "userEnteredFormat.backgroundColor",
                }
            })
    if batch_reqs:
        ws.spreadsheet.batch_update({"requests": batch_reqs})
        time.sleep(0.5)

    set_column_width(ws, "A", 290)
    set_column_width(ws, "B", 100)
    set_column_width(ws, "C", 85)
    set_column_width(ws, "D", 65)
    set_column_width(ws, "E", 70)
    set_column_width(ws, "F", 65)
    set_column_width(ws, "G", 145)
    set_column_width(ws, "H", 80)
    set_column_width(ws, "I", 60)
    set_column_width(ws, "J", 55)
    set_column_width(ws, "K", 65)
    set_column_width(ws, "L", 85)
    set_column_width(ws, "M", 150)
    ws.freeze(rows=col_hdr_row)
    print(f"  Portfolio tab done ({n_scsc} SCSC + {n_local} local = {n_scsc+n_local} total; "
          f"{n_high} High / {n_mod} Moderate / {n_low} Low).")


# ═══════════════════════════════════════════════════════════════════════════════
# TAB 3 — MODEL (all analysis in one tab)
# ═══════════════════════════════════════════════════════════════════════════════

# Pre-opening rubric
BASE_SCORE = 85
RUBRIC = {
    "curriculum": [
        ("STEM",          10, "OLS coef +10.4, p=0.021 **"),
        ("Classical",     10, "OLS coef +9.9, directional"),
        ("Language",       7, "OLS coef +7.2, directional"),
        ("Arts",           7, "OLS coef +6.9, directional"),
        ("Project-based",  4, "OLS coef +4.4, directional"),
        ("Montessori",     5, "Descriptive: single school, mean 80"),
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

SPAN_GROWTH_MULT = {
    "K-8":   1.00,
    "K-12":  0.92,
    "6-12":  1.06,
    "K-5/6": 0.95,
}

# Weight sensitivity (from validate_model.py with 2024-25 data)
WEIGHT_SENSITIVITY = [
    (0.40, 0.60, 0.00,  0.0, 77.6, 77.6, "* RISE excluded (no fin/acad data)"),
    (0.50, 0.50, 0.00,  0.0, 76.8, 76.8, "* RISE excluded"),
    (0.60, 0.40, 0.00,  0.0, 76.1, 76.1, "* RISE excluded"),
    (0.60, 0.30, 0.10, 30.7, 76.0, 45.3, ""),
    (0.50, 0.40, 0.10, 31.6, 76.8, 45.2, ""),
    (0.40, 0.50, 0.10, 32.8, 77.6, 44.8, ""),
    (0.30, 0.60, 0.10, 34.6, 78.4, 43.8, ""),
    (0.60, 0.20, 0.20, 34.6, 75.9, 41.3, ""),
    (0.50, 0.30, 0.20, 35.9, 76.8, 40.9, ""),
    (0.40, 0.40, 0.20, 37.7, 77.6, 39.9, "<-- current weights"),
    (0.30, 0.50, 0.20, 40.1, 78.4, 38.3, ""),
    (0.60, 0.10, 0.30, 37.7, 75.8, 38.2, ""),
    (0.50, 0.20, 0.30, 39.2, 76.8, 37.6, ""),
    (0.40, 0.30, 0.30, 41.1, 77.6, 36.5, ""),
    (0.60, 0.00, 0.40, 40.1, 75.8, 35.7, ""),
]

def switch_formula(cell, pairs):
    inner = ",".join(f'"{v}",{p}' for v, p, *_ in pairs)
    return f'=IFERROR(SWITCH({cell},{inner}),0)'

def group_mean(rows, group_col, val_col):
    groups = {}
    for r in rows:
        g = r.get(group_col)
        v = _f(r.get(val_col))
        if g and v is not None:
            groups.setdefault(g, []).append(v)
    result = []
    for g, vals in groups.items():
        result.append((g, len(vals), sum(vals)/len(vals), min(vals), max(vals)))
    return sorted(result, key=lambda x: -x[2])


def build_model_tab(ws, preopen_data, cpf_records):
    ws.clear()
    rows_out = []
    fmts = []
    dv_requests = []

    def R():
        return len(rows_out) + 1

    # ── Master title ──────────────────────────────────────────────────────────
    rows_out.append(["Model & Analysis", "", "", "", ""])
    rows_out.append(["", "", "", "", ""])

    # ══════════════════════════════════════════════════════
    # SECTION 1 — APPLICANT CALCULATOR
    # ══════════════════════════════════════════════════════
    rows_out.append(["APPLICANT CALCULATOR", "", "", "", ""])
    calc_hdr = R() - 1
    rows_out.append([
        "Enter school characteristics in column B (yellow cells). "
        "Score updates automatically. Directional estimate — based on 47 SCSC schools.",
        "", "", "", ""
    ])
    rows_out.append(["", "", "", "", ""])

    # ── Part A: Financial score calculator ────────────────
    rows_out.append(["A. Predicted Financial Score", "", "", "", ""])
    fmts.append((f"A{R()-1}:E{R()-1}", subhdr()))
    rows_out.append(["Factor", "Selection", "Points", "", ""])
    fmts.append((f"A{R()-1}:E{R()-1}", hdr(CLR_BLUE)))

    rows_out.append(["Curriculum type", "", ""])
    curr_row = R() - 1
    rows_out.append(["Location", "", ""])
    loc_row = R() - 1
    rows_out.append(["Governance", "", ""])
    gov_row = R() - 1
    rows_out.append(["Grade span", "", ""])
    span_row = R() - 1

    rows_out.append(["", "", ""])
    rows_out.append(["Base score (portfolio average)", "", BASE_SCORE, "", ""])
    base_row = R() - 1
    rows_out.append([
        "Predicted financial score", "",
        f"=C{base_row}+C{curr_row}+C{loc_row}+C{gov_row}+C{span_row}",
        "", ""
    ])
    score_row = R() - 1
    rows_out.append([
        "Risk interpretation", "",
        f'=IF(C{score_row}>=95,"Low risk — strong financial fundamentals",'
        f'IF(C{score_row}>=85,"Moderate-low — solid foundation",'
        f'IF(C{score_row}>=75,"Moderate — monitor closely","Higher risk — warrants scrutiny")))',
        "", ""
    ])
    interp_row = R() - 1

    rows_out.append(["", "", ""])
    rows_out.append(["Score guide:", "≥ 95 = Low risk", "85–94 = Moderate-low", "75–84 = Moderate", "< 75 = Higher risk"])
    rows_out.append(["", "", "", "", ""])

    # ── Part B: Enrollment projection ─────────────────────
    rows_out.append(["B. Year 3 Enrollment Projection", "", "", "", ""])
    fmts.append((f"A{R()-1}:E{R()-1}", subhdr()))
    rows_out.append(["Input", "Value", "", "", ""])
    fmts.append((f"A{R()-1}:E{R()-1}", hdr(CLR_BLUE)))
    rows_out.append(["Proposed Year 1 enrollment", "", "", "", ""])
    yr1_prop_row = R() - 1
    rows_out.append(["Year 1 attainment rate (% of proposed that actually enroll)", "80%", "", "", ""])
    att_row = R() - 1
    rows_out.append([
        "Expected Year 1 actual enrollment",
        f"=IF(B{yr1_prop_row}<>\"\",ROUND(VALUE(B{yr1_prop_row})*VALUE(B{att_row}),0),\"\")",
        "", "", ""
    ])
    yr1_act_row = R() - 1
    rows_out.append(["Grade span (for multiplier)", "", "", "", ""])
    span2_row = R() - 1
    rows_out.append(["", "", "", "", ""])

    span_mult_formula = (
        f'=IFERROR(SWITCH(B{span2_row},'
        f'"K-8",1.00,"K-12",0.92,"6-12",1.06,"K-5/6",0.95,1.00),1.00)'
    )
    rows_out.append(["Scenario", "Growth mult.", "Span adj.", "Year 3 enrollment", ""])
    fmts.append((f"A{R()-1}:E{R()-1}", hdr(CLR_BLUE)))
    for label, mult in [("Conservative (p25)", 1.18), ("Base (median)", 1.33), ("Strong (p75)", 1.50)]:
        rows_out.append([
            label, f"{mult:.2f}×", span_mult_formula,
            f"=IF(B{yr1_act_row}<>\"\",ROUND(B{yr1_act_row}*{mult}*C{R()},0),\"\")",
            ""
        ])
    rows_out.append(["", "", "", "", ""])
    rows_out.append([
        "Growth model: 31 SCSC schools, CCD enrollment data. p25=1.18×, p50=1.33×, p75=1.50×. "
        "Grade span mult: K-8=1.00×, K-12=0.92×, 6-12=1.06×, K-5/6=0.95×.",
        "", "", "", ""
    ])
    rows_out.append(["", "", "", "", ""])

    # ── Set SWITCH formulas for input rows ──────────────────
    # (will be patched into col C after all rows are written via update)
    curr_f = switch_formula(f"B{curr_row}", RUBRIC["curriculum"])
    loc_f  = switch_formula(f"B{loc_row}",  RUBRIC["location"])
    gov_f  = switch_formula(f"B{gov_row}",  RUBRIC["governance"])
    span_f = switch_formula(f"B{span_row}", RUBRIC["grade_span"])

    # ══════════════════════════════════════════════════════
    # SECTION 2 — PRE-OPENING MODEL
    # ══════════════════════════════════════════════════════
    rows_out.append(["PRE-OPENING MODEL — Empirical Findings", "", "", "", ""])
    preopen_hdr = R() - 1
    rows_out.append([
        "Based on 47 SCSC schools with CPF financial score data (2020-25). "
        "OLS regression of mean financial score on school characteristics.",
        "", "", "", ""
    ])
    rows_out.append(["", "", "", "", ""])

    # Descriptive tables
    for col, label in [
        ("curriculum_type", "By Curriculum Type"),
        ("location_type",   "By Location"),
        ("grade_span",      "By Grade Span"),
    ]:
        rows_out.append([label, "N", "Mean fin score", "Range", ""])
        fmts.append((f"A{R()-1}:E{R()-1}", hdr(CLR_BLUE)))
        for g, n, mean, mn, mx in group_mean(preopen_data, col, "mean_fin_score"):
            rows_out.append([g, n, round(mean, 1), f"{mn:.0f}–{mx:.0f}", ""])
        rows_out.append(["", "", "", "", ""])

    for flag_col, flag_label in [
        ("is_replication", "By Replication Status"),
        ("has_cmo",        "By CMO/Operator"),
    ]:
        rows_out.append([flag_label, "N", "Mean fin score", "Range", ""])
        fmts.append((f"A{R()-1}:E{R()-1}", hdr(CLR_BLUE)))
        for flag, label_name in [(1, "Yes"), (0, "No")]:
            vals = [_f(r.get("mean_fin_score")) for r in preopen_data
                    if r.get(flag_col) in (flag, str(flag)) and _f(r.get("mean_fin_score")) is not None]
            if vals:
                rows_out.append([label_name, len(vals), round(sum(vals)/len(vals), 1),
                                  f"{min(vals):.0f}–{max(vals):.0f}", ""])
        rows_out.append(["", "", "", "", ""])

    # Predicted vs actual
    rows_out.append(["PREDICTED vs. ACTUAL — Model Accuracy", "", "", "", ""])
    pva_hdr = R() - 1
    rows_out.append([
        "Rubric-predicted score vs. actual mean CPF financial score. "
        "Sorted by error descending (schools that outperformed predictions at top).",
        "", "", "", ""
    ])
    rows_out.append(["", "", "", "", ""])

    pred_errors = []
    for r in preopen_data:
        actual = _f(r.get("mean_fin_score"))
        if actual is None:
            continue
        curr_pts = dict(RUBRIC["curriculum"]).get(r.get("curriculum_type"), (0,))[0] if False else next(
            (p for v, p, *_ in RUBRIC["curriculum"] if v.lower() == (r.get("curriculum_type") or "").lower()), 0)
        loc_pts = next(
            (p for v, p, *_ in RUBRIC["location"] if v.lower() == (r.get("location_type") or "").lower()), 0)
        if r.get("has_cmo") in (1, "1", True):
            gov_pts = next(p for v, p, *_ in RUBRIC["governance"] if v == "CMO-managed")
        elif r.get("is_replication") in (1, "1", True):
            gov_pts = 0
        else:
            gov_pts = 0
        span_map2 = {"K12": "K-12", "ESMS": "K-8", "MSHS": "6-12", "ES": "K-5/6"}
        span_label = span_map2.get(r.get("grade_span", ""), r.get("grade_span", ""))
        span_pts = next((p for v, p, *_ in RUBRIC["grade_span"] if v == span_label), 0)
        predicted = BASE_SCORE + curr_pts + loc_pts + gov_pts + span_pts
        pred_errors.append((r["school_name"], predicted, round(actual, 1), round(actual - predicted, 1)))

    mae = sum(abs(e) for _, _, _, e in pred_errors) / len(pred_errors) if pred_errors else 0
    rmse = math.sqrt(sum(e**2 for _, _, _, e in pred_errors) / len(pred_errors)) if pred_errors else 0
    within_10 = sum(1 for _, _, _, e in pred_errors if abs(e) <= 10)
    rows_out.append([f"MAE = {mae:.1f} pts  |  RMSE = {rmse:.1f} pts  |  Within 10 pts: {within_10}/{len(pred_errors)}", "", "", "", ""])
    rows_out.append(["", "", "", "", ""])

    rows_out.append(["School", "Predicted", "Actual", "Error (Actual − Pred)", ""])
    fmts.append((f"A{R()-1}:E{R()-1}", hdr(CLR_BLUE)))
    pva_first = R()
    for school, pred, actual, err in sorted(pred_errors, key=lambda x: -x[3]):
        rows_out.append([school, pred, actual, err, ""])
    rows_out.append(["", "", "", "", ""])

    # ══════════════════════════════════════════════════════
    # SECTION 3 — MODEL VALIDATION
    # ══════════════════════════════════════════════════════
    rows_out.append(["MODEL VALIDATION — Closed vs. Active Schools", "", "", "", ""])
    val_hdr = R() - 1
    rows_out.append([
        "Risk scores for closed SCSC schools vs. active schools. "
        "Higher gap = model better separates the two groups.",
        "", "", "", ""
    ])
    rows_out.append(["", "", "", "", ""])

    # Compute scores for all SCSC schools
    current = {}
    by_school_val = {}
    for r in cpf_records:
        by_school_val.setdefault(r["school_name"], []).append(r)
        name = r["school_name"]
        if name not in current or r["school_year"] > current[name]["school_year"]:
            current[name] = r

    closed_scores, active_scores = [], []
    val_rows = []
    for school, opening in SCSC_SCHOOLS:
        rec = current.get(school, {})
        if not rec:
            continue
        tl, _, ap = term_status(opening)
        traj = compute_traj_penalty(school, by_school_val)
        tadj = -10 if tl == "Term 1" and ap == "Yes" else 0
        sc = score_scsc(rec, traj, tadj)
        status = "Closed" if school in CLOSED_SCSC else "Active"
        val_rows.append((school, status, sc))
        if sc is not None:
            (closed_scores if school in CLOSED_SCSC else active_scores).append(sc)

    rows_out.append(["School", "Status", "Score", "", ""])
    fmts.append((f"A{R()-1}:E{R()-1}", hdr(CLR_BLUE)))
    for school, status, sc in sorted(val_rows, key=lambda x: (0 if x[1]=="Closed" else 1, -(x[2] or 0))):
        rows_out.append([school, status, sc if sc is not None else "N/A", "", ""])

    rows_out.append(["", "", "", "", ""])
    if closed_scores and active_scores:
        cm = sum(closed_scores)/len(closed_scores)
        am = sum(active_scores)/len(active_scores)
        rows_out.append([f"Closed mean: {cm:.1f} (n={len(closed_scores)})", f"Active mean: {am:.1f} (n={len(active_scores)})", f"Gap: {am-cm:.1f}", "", ""])
    rows_out.append(["", "", "", "", ""])

    rows_out.append(["WEIGHT SENSITIVITY", "", "", "", ""])
    fmts.append((f"A{R()-1}:E{R()-1}", subhdr()))
    rows_out.append(["Acad%", "Fin%", "Ops%", "Closed mean", "Active mean", "Gap", "Note"])
    fmts.append((f"A{R()-1}:G{R()-1}", hdr(CLR_BLUE)))
    for wa, wf, wo, cm_s, am_s, gap_s, note in WEIGHT_SENSITIVITY:
        rows_out.append([f"{wa:.0%}", f"{wf:.0%}", f"{wo:.0%}",
                          round(cm_s,1), round(am_s,1), round(gap_s,1), note])
    rows_out.append(["", "", "", "", ""])

    # ══════════════════════════════════════════════════════
    # SECTION 4 — MODEL NOTES
    # ══════════════════════════════════════════════════════
    rows_out.append(["MODEL NOTES & ASSUMPTIONS", "", "", "", ""])
    notes_hdr = R() - 1

    note_content = [
        ("RISK SCORE (SCSC)",
         "0–100. Higher = lower renewal risk. "
         "Academic 40%: Exceeds=100, Meets=75, Approaches=50, Varied=40, DNM=0. "
         "Financial 40%: avg of Ind1+Ind2 (0–100). "
         "Operational 20%: 0–100. If a component is missing, weights renormalize."),
        ("RISK SCORE (LOCAL CHARTER)",
         "Academic proxy = CCRPI 2023-24 mapped to CPF designation scale. "
         "Financial proxy = FESR FY2024 stars (1-5) mapped to score. "
         "50% academic + 50% financial. Ops not yet available for locally authorized charters."),
        ("TRAJECTORY PENALTY",
         "Deducts 5 pts per year of declining operational score in the last 3 years. "
         "Persistent decline matters more than a single bad year."),
        ("FIRST-TERM PENALTY",
         "Term 1 schools in Year 4 or 5 lose 10 additional points. "
         "First-time renewals have no track record with the authorizer."),
        ("TERM STATUS",
         "Derived from CCD (NCES) school opening year. Assumes 5-year charter terms. "
         "BIA Charter School opening year unknown — not in CCD."),
        ("LOCAL CHARTER CAVEATS",
         "FESR measures academic performance per dollar spent — not the same as CPF Financial. "
         "Georgia SB 82 will expand locally authorized charters and move them to a CPF-style framework. "
         "Update scoring when GaDOE implements it."),
        ("LIMITATIONS",
         "Validation uses n=2 modern-era closed schools. "
         "Weights (40/40/20) are judgment-based, not empirically derived. "
         "No qualitative factors: leadership turnover, governance changes, facility issues."),
    ]
    rows_out.append(["", "", "", "", ""])
    for label, text in note_content:
        rows_out.append([label, text, "", "", ""])
        fmts.append((f"A{R()-1}", bold()))
    rows_out.append(["", "", "", "", ""])

    # ── Write everything ──────────────────────────────────────────────────────
    write_rows(ws, 1, rows_out)

    # Patch SWITCH formulas into calculator input rows
    time.sleep(0.3)
    ws.update(values=[[curr_f]], range_name=f"C{curr_row}", value_input_option="USER_ENTERED")
    ws.update(values=[[loc_f]],  range_name=f"C{loc_row}",  value_input_option="USER_ENTERED")
    ws.update(values=[[gov_f]],  range_name=f"C{gov_row}",  value_input_option="USER_ENTERED")
    ws.update(values=[[span_f]], range_name=f"C{span_row}", value_input_option="USER_ENTERED")
    time.sleep(0.3)

    # ── Formatting ────────────────────────────────────────────────────────────
    fmts += [
        ("A1:E1", hdr(size=13)),
        (f"A{calc_hdr}:E{calc_hdr}", subhdr()),
        (f"A{preopen_hdr}:E{preopen_hdr}", subhdr()),
        (f"A{pva_hdr}:E{pva_hdr}", subhdr()),
        (f"A{val_hdr}:E{val_hdr}", subhdr()),
        (f"A{notes_hdr}:E{notes_hdr}", subhdr()),
        # Yellow input cells
        (f"B{curr_row}", input_cell()), (f"B{loc_row}", input_cell()),
        (f"B{gov_row}", input_cell()),  (f"B{span_row}", input_cell()),
        (f"B{yr1_prop_row}", input_cell()), (f"B{span2_row}", input_cell()),
    ]
    batch_fmt(ws, fmts)

    # Data validations for dropdowns
    dv_requests = []
    for row_num, options in [
        (curr_row, CURR_VALS), (loc_row, LOC_VALS),
        (gov_row, GOV_VALS),   (span_row, SPAN_VALS),
        (span2_row, ["K-8", "K-12", "6-12", "K-5/6"]),
    ]:
        dv_requests.append({
            "setDataValidation": {
                "range": {"sheetId": ws.id,
                           "startRowIndex": row_num-1, "endRowIndex": row_num,
                           "startColumnIndex": 1, "endColumnIndex": 2},
                "rule": {
                    "condition": {
                        "type": "ONE_OF_LIST",
                        "values": [{"userEnteredValue": v} for v in options],
                    },
                    "showCustomUi": True, "strict": True,
                }
            }
        })
    ws.spreadsheet.batch_update({"requests": dv_requests})
    time.sleep(0.5)

    set_column_width(ws, "A", 260)
    set_column_width(ws, "B", 220)
    set_column_width(ws, "C", 90)
    set_column_width(ws, "D", 120)
    set_column_width(ws, "E", 90)
    ws.freeze(rows=1)
    print(f"  Model tab done ({len(pred_errors)} schools in predicted vs actual).")


# ═══════════════════════════════════════════════════════════════════════════════
# TAB 4 — CPF DATA (combined 2015-2025)
# ═══════════════════════════════════════════════════════════════════════════════

def build_cpf_data(ws, sh):
    ws.clear()
    time.sleep(0.3)

    rows_out = []

    # Pull modern data from the existing tab (already formatted)
    try:
        modern_ws = sh.worksheet("CPF 2020-2025")
        modern_raw = modern_ws.get_all_values()
        print(f"  Read {len(modern_raw)} rows from CPF 2020-2025 tab.")
    except Exception:
        modern_raw = []
        print("  Warning: CPF 2020-2025 tab not found — using cpf_all_years.csv only.")
        modern_raw = [["School Year","School Name","Academic Designation",
                        "Financial Designation","Fiscal Viability Score (Ind 1, 0-100)",
                        "Fiscal Mgmt Score (Ind 2, 0-100)","Operational Score (0-100)",
                        "Operational Designation"]]
        with open(CPF_CSV, newline="", encoding="utf-8") as f:
            for r in csv.DictReader(f):
                modern_raw.append([r["school_year"], r["school_name"],
                                    r.get("academic",""), r.get("fin_desig",""),
                                    r.get("fin_ind1",""), r.get("fin_ind2",""),
                                    r.get("ops_score",""), r.get("ops_desig","")])

    # Pull older data
    try:
        older_ws = sh.worksheet("CPF 2015-2020")
        older_raw = older_ws.get_all_values()
        # Strip the framework key row and spacer at top (rows 1-2), keep header + data
        if len(older_raw) > 3:
            older_raw = older_raw[2:]   # drop framework row + spacer, keep header + data
        print(f"  Read {len(older_raw)} rows from CPF 2015-2020 tab.")
    except Exception:
        older_raw = []
        print("  Warning: CPF 2015-2020 tab not found — older data will be missing.")

    # Build combined output
    rows_out.append(["CPF Data — All Years (2015-16 through 2024-25)", "","","","","","",""])
    title_row = len(rows_out)
    rows_out.append(["","","","","","","",""])

    # Modern section
    rows_out.append(["MODERN FORMAT (2020-21 to 2024-25) — Text designations + numeric scores","","","","","","",""])
    mod_hdr_row = len(rows_out)
    if modern_raw:
        rows_out.extend(modern_raw)

    rows_out.append(["","","","","","","",""])
    rows_out.append(["OLDER FORMAT (2015-16 to 2019-20) — Numeric point scores (0–100)","","","","","","",""])
    old_hdr_row = len(rows_out)
    rows_out.append(["Note: Older scores use a different framework version and are not directly comparable to modern designations.","","","","","","",""])
    if older_raw:
        rows_out.extend(older_raw)

    write_rows(ws, 1, rows_out, pause=1.0)

    batch_fmt(ws, [
        (f"A1:H1", hdr(size=13)),
        (f"A{mod_hdr_row}:H{mod_hdr_row}", subhdr()),
        (f"A{mod_hdr_row+1}:H{mod_hdr_row+1}", hdr(CLR_BLUE)),  # header row
        (f"A{old_hdr_row}:H{old_hdr_row}", subhdr()),
        (f"A{old_hdr_row+2}:H{old_hdr_row+2}", hdr(CLR_BLUE)),  # header row
    ])
    set_column_width(ws, "A", 90)
    set_column_width(ws, "B", 300)
    set_column_width(ws, "C", 150)
    set_column_width(ws, "D", 170)
    set_column_width(ws, "E", 120)
    set_column_width(ws, "F", 120)
    set_column_width(ws, "G", 130)
    set_column_width(ws, "H", 170)
    ws.freeze(rows=1)
    n_mod = len(modern_raw) - 1 if modern_raw else 0
    n_old = len(older_raw) - 1 if older_raw else 0
    print(f"  CPF Data tab done ({n_mod} modern rows + {n_old} older rows).")


# ═══════════════════════════════════════════════════════════════════════════════
# MAIN
# ═══════════════════════════════════════════════════════════════════════════════

if __name__ == "__main__":
    # ── Load data ─────────────────────────────────────────────────────────────
    print("Loading data files...")
    with open(CPF_CSV, newline="", encoding="utf-8") as f:
        cpf_records = list(csv.DictReader(f))
    with open(LOCAL_CSV, newline="", encoding="utf-8") as f:
        local_records = list(csv.DictReader(f))
    with open(PREOPEN_CSV, newline="", encoding="utf-8") as f:
        preopen_data = list(csv.DictReader(f))
    print(f"  CPF records: {len(cpf_records)}")
    print(f"  Local charter records: {len(local_records)}")
    print(f"  Pre-opening records: {len(preopen_data)}")

    # ── Connect to sheet ──────────────────────────────────────────────────────
    print("\nConnecting to Google Sheet...")
    gc = gspread.oauth()
    sh = gc.open(SHEET_NAME)
    print(f"  Opened: {sh.url}")

    existing_titles = [ws.title for ws in sh.worksheets()]
    print(f"  Existing tabs: {existing_titles}")

    def get_or_create(title, rows=200, cols=15):
        if title in existing_titles:
            return sh.worksheet(title)
        ws = sh.add_worksheet(title, rows=rows, cols=cols)
        time.sleep(0.5)
        return ws

    # ── Build the 4 new tabs ──────────────────────────────────────────────────
    print("\nBuilding README...")
    ws_readme = get_or_create("README", rows=40, cols=4)
    build_readme(ws_readme)

    print("\nBuilding Portfolio (combined)...")
    ws_portfolio = get_or_create("Portfolio", rows=120, cols=14)
    build_portfolio(ws_portfolio, cpf_records, local_records)

    print("\nBuilding Model tab...")
    ws_model = get_or_create("Model", rows=300, cols=7)
    build_model_tab(ws_model, preopen_data, cpf_records)

    print("\nBuilding CPF Data tab...")
    ws_cpf = get_or_create("CPF Data", rows=500, cols=9)
    build_cpf_data(ws_cpf, sh)

    # ── Set tab order ─────────────────────────────────────────────────────────
    print("\nReordering tabs...")
    all_ws = {ws.title: ws for ws in sh.worksheets()}

    VISIBLE_ORDER = ["README", "Portfolio", "Model", "CPF Data", "⚙ Settings"]
    HIDE_PATTERNS = [
        "Applicant Calculator", "Predicted vs. Actual", "CPF 2020-2025",
        "CPF 2015-2020", "Model Validation", "Local Charter Portfolio",
        "Pre-Opening Model", "Model Notes",
    ]

    # Build reorder list: visible tabs first, then hidden
    visible = [all_ws[t] for t in VISIBLE_ORDER if t in all_ws]
    hidden  = [ws for ws in sh.worksheets() if ws.title not in VISIBLE_ORDER]

    sh.reorder_worksheets(visible + hidden)
    time.sleep(0.5)

    # Hide old tabs
    hide_requests = []
    for ws in sh.worksheets():
        if any(ws.title == pat for pat in HIDE_PATTERNS):
            hide_requests.append({
                "updateSheetProperties": {
                    "properties": {
                        "sheetId": ws.id,
                        "hidden": True,
                    },
                    "fields": "hidden",
                }
            })
    if hide_requests:
        sh.batch_update({"requests": hide_requests})
        time.sleep(0.5)
        print(f"  Hidden {len(hide_requests)} old tabs.")

    print(f"\nDone! Open at:\n  {sh.url}")
