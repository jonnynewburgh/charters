"""
build_applicant_tab.py
Adds an "Applicant Calculator" tab to the SCSC Charter School CPF Risk Tool sheet.

The tab lets a lender evaluate a new charter school applicant before it opens:
  - Enter school characteristics (curriculum, location, governance, grade span)
  - Enter expected Year 1 enrollment (from application or lender's estimate)
  - Get predicted Year 3 enrollment (conservative / base / strong scenarios)
  - Get predicted CPF financial score with risk interpretation

Enrollment model basis: 31 SCSC schools with CCD Year 1 and Year 3 data.
  Growth percentiles: p25=1.18x, p50=1.33x, p75=1.50x (excludes statewide virtual outliers)
  Statewide virtual schools (e.g. Georgia Connections) grow ~3x — handled separately.

CPF financial score model: OLS on 47 SCSC schools, 2020-24 CPF data.
  STEM curriculum and rural location are statistically significant positive predictors.
  See Pre-Opening Model tab for full regression output.
"""

import time
import gspread
from gspread_formatting import (
    format_cell_ranges, CellFormat, Color, TextFormat,
    set_column_width,
)
from gspread.utils import rowcol_to_a1

SHEET_NAME = "SCSC Charter School CPF Risk Tool"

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
CLR_DKGRN  = Color(0.12, 0.44, 0.22)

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

def right():
    return CellFormat(horizontalAlignment="RIGHT")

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


# ── Rubric: same scoring as Pre-Opening Model tab ─────────────────────────────
BASE_SCORE = 85

RUBRIC = {
    "curriculum": [
        ("STEM",          10),
        ("Classical",     10),
        ("Language",       7),
        ("Arts",           7),
        ("Project-based",  4),
        ("Montessori",     5),
        ("General",        0),
        ("Virtual",       -5),
        ("Career",        -4),
    ],
    "location": [
        ("Rural",         12),
        ("Suburban",       5),
        ("Urban",          0),
        ("Statewide",     -5),
    ],
    "governance": [
        ("CMO-managed",   18),
        ("Replication",    0),
        ("Independent",    0),
    ],
    "grade_span": [
        ("K-12",           5),
        ("K-8",            0),
        ("6-12",           0),
        ("K-5/6",          0),
    ],
}

CURR_VALS = [r[0] for r in RUBRIC["curriculum"]]
LOC_VALS  = [r[0] for r in RUBRIC["location"]]
GOV_VALS  = [r[0] for r in RUBRIC["governance"]]
SPAN_VALS = [r[0] for r in RUBRIC["grade_span"]]

def switch_formula(cell, pairs):
    """=IFERROR(SWITCH(cell, v1, p1, v2, p2, ...), 0)"""
    inner = ",".join(f'"{v}",{p}' for v, p in pairs)
    return f'=IFERROR(SWITCH({cell},{inner}),0)'

# ── Enrollment growth percentiles from 31 SCSC schools (CCD 2010-2023) ───────
# Excludes statewide virtual schools (Georgia Connections, Georgia Cyber)
# which grew ~3x due to pandemic demand — atypical for brick-and-mortar schools.
# Source: Urban Institute Education Data Portal; see build_preopen_dataset.py

GROWTH_CONSERVATIVE = 1.18   # 25th percentile
GROWTH_BASE         = 1.33   # 50th percentile (median)
GROWTH_STRONG       = 1.50   # 75th percentile

# Grade-span enrollment growth multipliers relative to K-8 baseline.
# Derived from Yr1→Yr3 median growth by grade span (29 non-statewide schools).
# K-8 baseline median = 1.32×; other spans indexed to that.
SPAN_GROWTH_MULT = {
    "K-8":   1.00,
    "K-12":  0.92,   # K-12 median 1.22× vs K-8 1.32× = 0.923 (n=4, excl. statewide)
    "6-12":  1.06,   # 6-12 median 1.41× vs K-8 1.32× = 1.061 (n=5)
    "K-5/6": 0.95,   # no ES schools with 3+ yr enrollment data; treat as directional
}

# ── Build the tab ─────────────────────────────────────────────────────────────
def build_applicant_tab(ws):
    ws.clear()
    time.sleep(0.5)

    rows = []
    fmts = []

    def R():
        return len(rows) + 1

    # ── Title ─────────────────────────────────────────────────────────────────
    rows.append(["Applicant Calculator — Pre-Opening Risk Assessment", "", "", "", ""])
    title_row = R() - 1
    rows.append(["Enter the applicant's characteristics below. Predictions are based on 47 SCSC schools (2020-24 CPF) and 31 schools with 3+ years enrollment data.", "", "", "", ""])
    rows.append(["", "", "", "", ""])

    # ── Section 1: INPUTS ─────────────────────────────────────────────────────
    rows.append(["APPLICANT INPUTS", "", "", "", ""])
    inputs_hdr_row = R() - 1
    rows.append(["Factor", "Your Selection", "", "Notes", ""])
    inputs_col_hdr_row = R() - 1

    rows.append(["Curriculum type", "", "", "Select the primary instructional model", ""])
    curr_row = R() - 1
    rows.append(["Location", "", "", "Where the school will be physically located", ""])
    loc_row = R() - 1
    rows.append(["Governance", "", "", "CMO-managed = contracted education service provider; Replication = sibling of existing charter", ""])
    gov_row = R() - 1
    rows.append(["Grade span", "", "", "Grades the school will serve at full buildout", ""])
    span_row = R() - 1
    rows.append(["Proposed Year 1 enrollment (from application)", "", "", "The enrollment target stated in the school's application or budget", ""])
    proposed_row = R() - 1
    rows.append(["Year 1 attainment rate", "", "", "Your estimate of how likely the school hits its Year 1 target. 80% is a reasonable default — new charters typically enroll 70–90% of their proposed figure in Year 1.", ""])
    attain_row = R() - 1
    rows.append([
        "Expected Year 1 actual enrollment",
        f'=IF(AND(ISNUMBER(B{proposed_row}),ISNUMBER(B{attain_row})),ROUND(B{proposed_row}*B{attain_row},0),"—")',
        "", "Proposed × Attainment rate — used for all projections below", ""
    ])
    y1_row = R() - 1   # this computed row is the enrollment input for all downstream formulas
    rows.append(["", "", "", "", ""])

    # ── Section 2: ENROLLMENT PROJECTION ──────────────────────────────────────
    rows.append(["ENROLLMENT PROJECTION (Year 3)", "", "", "", ""])
    enr_hdr_row = R() - 1
    rows.append([
        "Based on historical growth among 31 SCSC brick-and-mortar schools. "
        "Statewide virtual schools are excluded (they grew ~3x due to pandemic demand).",
        "", "", "", ""
    ])
    rows.append(["", "", "", "", ""])

    rows.append(["Scenario", "Year 3 Enrollment", "Growth Multiple", "Basis", ""])
    enr_col_hdr_row = R() - 1

    # Grade span growth factor cell (hidden in col E, referenced in formulas)
    span_factor_formula = (
        f'=IFERROR(SWITCH(B{span_row},'
        f'"K-12",{SPAN_GROWTH_MULT["K-12"]},'
        f'"K-8",{SPAN_GROWTH_MULT["K-8"]},'
        f'"6-12",{SPAN_GROWTH_MULT["6-12"]},'
        f'"K-5/6",{SPAN_GROWTH_MULT["K-5/6"]},'
        f'{SPAN_GROWTH_MULT["K-8"]}),{SPAN_GROWTH_MULT["K-8"]})'
    )

    # Conservative row
    rows.append([
        "Conservative (25th percentile)",
        f'=IF(ISNUMBER(B{y1_row}),ROUND(B{y1_row}*{GROWTH_CONSERVATIVE}*E{R()},0),"—")',
        f'=IF(ISNUMBER(B{y1_row}),{GROWTH_CONSERVATIVE}*E{R()},"—")',
        "1 in 4 SCSC schools grew less than this",
        span_factor_formula,
    ])
    cons_row = R() - 1

    rows.append([
        "Base case (median)",
        f'=IF(ISNUMBER(B{y1_row}),ROUND(B{y1_row}*{GROWTH_BASE}*E{R()},0),"—")',
        f'=IF(ISNUMBER(B{y1_row}),{GROWTH_BASE}*E{R()},"—")',
        "Median growth across SCSC schools",
        f'=E{cons_row}',
    ])
    base_row = R() - 1

    rows.append([
        "Strong case (75th percentile)",
        f'=IF(ISNUMBER(B{y1_row}),ROUND(B{y1_row}*{GROWTH_STRONG}*E{R()},0),"—")',
        f'=IF(ISNUMBER(B{y1_row}),{GROWTH_STRONG}*E{R()},"—")',
        "Only 1 in 4 SCSC schools grew this fast",
        f'=E{cons_row}',
    ])
    strong_row = R() - 1

    rows.append(["", "", "", "", ""])
    rows.append([
        f'=IF(ISNUMBER(B{y1_row}),"Grade span adjustment applied: "&TEXT(E{cons_row},"0.00")&"x (vs. K-8 baseline of 1.00x)","Enter Year 1 enrollment above to see projections.")',
        "", "", "", ""
    ])
    rows.append(["", "", "", "", ""])

    # ── Section 3: CPF FINANCIAL SCORE PREDICTION ─────────────────────────────
    rows.append(["CPF FINANCIAL SCORE PREDICTION", "", "", "", ""])
    cpf_hdr_row = R() - 1
    rows.append([
        "Directional estimate based on 47 SCSC schools (2020-24 CPF data). "
        "STEM curriculum (p=0.021) and Rural location (p=0.038) are statistically significant. "
        "All other factors are directional — treat as approximate.",
        "", "", "", ""
    ])
    rows.append(["", "", "", "", ""])

    rows.append(["Component", "Points", "How to read this", "", ""])
    cpf_col_hdr_row = R() - 1

    rows.append([f"Base score (portfolio average, n=47)", f"={BASE_SCORE}", "Mean financial score across all 47 SCSC schools in CPF data", "", ""])
    base_cpf_row = R() - 1

    curr_pts_formula = switch_formula(f"B{curr_row}", RUBRIC["curriculum"])
    loc_pts_formula  = switch_formula(f"B{loc_row}",  RUBRIC["location"])
    gov_pts_formula  = switch_formula(f"B{gov_row}",  RUBRIC["governance"])
    span_pts_formula = switch_formula(f"B{span_row}", RUBRIC["grade_span"])

    rows.append(["Curriculum adjustment", curr_pts_formula, "OLS coefficient vs. General curriculum baseline", "", ""])
    curr_pts_row = R() - 1
    rows.append(["Location adjustment", loc_pts_formula, "OLS coefficient vs. Suburban baseline", "", ""])
    loc_pts_row = R() - 1
    rows.append(["Governance adjustment", gov_pts_formula, "OLS coefficient (directional; CMO n=3)", "", ""])
    gov_pts_row = R() - 1
    rows.append(["Grade span adjustment", span_pts_formula, "Descriptive mean vs. K-8 baseline", "", ""])
    span_pts_row = R() - 1
    rows.append(["", "", "", "", ""])

    rows.append([
        "Predicted CPF financial score",
        f"=B{base_cpf_row}+B{curr_pts_row}+B{loc_pts_row}+B{gov_pts_row}+B{span_pts_row}",
        "", "", ""
    ])
    pred_cpf_row = R() - 1

    rows.append([
        "Risk interpretation",
        f'=IF(B{pred_cpf_row}>=95,"Low risk — strong financial fundamentals",'
        f'IF(B{pred_cpf_row}>=85,"Moderate-low risk — solid financial foundation",'
        f'IF(B{pred_cpf_row}>=75,"Moderate risk — monitor financials closely",'
        f'"Higher risk — financial viability warrants scrutiny")))',
        "", "", ""
    ])
    interp_row = R() - 1

    rows.append(["", "", "", "", ""])
    rows.append(["Score guide:", "≥95  Low risk", "85–94  Moderate-low", "75–84  Moderate risk", "<75  Higher risk"])
    rows.append(["", "", "", "", ""])

    # ── Section 4: COMBINED SUMMARY ───────────────────────────────────────────
    rows.append(["COMBINED SUMMARY", "", "", "", ""])
    summary_hdr_row = R() - 1
    rows.append(["Metric", "Value", "", "", ""])
    summary_col_hdr_row = R() - 1
    rows.append(["Curriculum", f"=IF(B{curr_row}<>\"\",B{curr_row},\"—\")", "", "", ""])
    rows.append(["Location", f"=IF(B{loc_row}<>\"\",B{loc_row},\"—\")", "", "", ""])
    rows.append(["Governance", f"=IF(B{gov_row}<>\"\",B{gov_row},\"—\")", "", "", ""])
    rows.append(["Grade span", f"=IF(B{span_row}<>\"\",B{span_row},\"—\")", "", "", ""])
    rows.append(["Proposed Year 1 enrollment", f"=IF(ISNUMBER(B{proposed_row}),TEXT(B{proposed_row},\"#,##0\"),\"—\")", "", "", ""])
    rows.append(["Year 1 attainment rate", f"=IF(ISNUMBER(B{attain_row}),TEXT(B{attain_row},\"0%\"),\"—\")", "", "", ""])
    rows.append(["Expected Year 1 actual enrollment", f"=IF(ISNUMBER(B{y1_row}),TEXT(B{y1_row},\"#,##0\"),\"—\")", "", "", ""])
    rows.append(["Predicted Year 3 enrollment (base case)", f"=IF(ISNUMBER(B{y1_row}),TEXT(B{base_row},\"#,##0\"),\"—\")", "", "", ""])
    rows.append(["Predicted Year 3 enrollment range", f'=IF(ISNUMBER(B{y1_row}),TEXT(B{cons_row},\"#,##0\")&\" – \"&TEXT(B{strong_row},\"#,##0\"),\"—\")', "", "", ""])
    rows.append(["Predicted CPF financial score", f"=TEXT(B{pred_cpf_row},\"0\")", "", "", ""])
    rows.append(["Risk interpretation", f"=B{interp_row}", "", "", ""])
    rows.append(["", "", "", "", ""])

    # ── Section 5: REFERENCE — Growth benchmarks ──────────────────────────────
    rows.append(["REFERENCE — Enrollment Growth Benchmarks (Year 1 → Year 3)", "", "", "", ""])
    ref_hdr_row = R() - 1
    rows.append(["Source: 31 SCSC schools with CCD enrollment data, Urban Institute Education Data Portal. Statewide virtual excluded.", "", "", "", ""])
    rows.append(["", "", "", "", ""])
    rows.append(["Percentile", "Growth Multiple", "Interpretation", "", ""])
    ref_col_hdr_row = R() - 1
    rows.append(["10th percentile", "1.06×", "Flat or slight growth — enrollment plateaued in Year 1", "", ""])
    rows.append(["25th percentile", "1.18×", "Conservative — lower-growth schools", "", ""])
    rows.append(["Median (50th)", "1.33×", "Typical SCSC school growth", "", ""])
    rows.append(["75th percentile", "1.50×", "Strong growth — above-average demand", "", ""])
    rows.append(["90th percentile", "2.40×", "Exceptional growth — very few schools", "", ""])
    rows.append(["", "", "", "", ""])
    rows.append(["Grade Span", "Growth Adjustment", "Basis", "", ""])
    gs_ref_hdr_row = R() - 1
    rows.append(["K-8", "1.00× (baseline)", "20 schools (excl. statewide); median 1.32×", "", ""])
    rows.append(["K-12", "0.92× vs. K-8", "4 schools (excl. statewide virtual); median 1.22×, mean 1.27×", "", ""])
    rows.append(["6-12", "1.06× vs. K-8", "5 schools; median 1.41×", "", ""])
    rows.append(["K-5/6", "0.95× vs. K-8", "0 schools with 3+ yr data — treat as directional", "", ""])
    rows.append(["", "", "", "", ""])
    rows.append(["REFERENCE — Year 1 Attainment Rate Guidance", "", "", "", ""])
    attain_ref_hdr_row = R() - 1
    rows.append(["Note: SCSC does not publish proposed vs. actual enrollment data. The ranges below are based on general charter school research and lender judgment.", "", "", "", ""])
    rows.append(["", "", "", "", ""])
    rows.append(["Attainment Rate", "Scenario", "When to use", "", ""])
    attain_ref_col_hdr_row = R() - 1
    rows.append(["90–100%", "Strong demand", "School in underserved area; waitlist from sibling school; strong community organizing track record", "", ""])
    rows.append(["80%", "Default / typical", "New school, reasonable plan, no major red flags — use as starting point", "", ""])
    rows.append(["70%", "Cautious", "New operator, unfamiliar market, limited pre-enrollment evidence", "", ""])
    rows.append(["60% or below", "High uncertainty", "Weak demand evidence, crowded market, governance concerns", "", ""])

    # ── Write all rows ─────────────────────────────────────────────────────────
    write_rows(ws, 1, rows)

    # ── Formatting ────────────────────────────────────────────────────────────
    fmts = [
        (f"A1:E1",                               hdr(size=13)),
        (f"A{inputs_hdr_row}:E{inputs_hdr_row}", subhdr()),
        (f"A{inputs_col_hdr_row}:E{inputs_col_hdr_row}", hdr(CLR_BLUE)),
        (f"A{enr_hdr_row}:E{enr_hdr_row}",       subhdr()),
        (f"A{enr_col_hdr_row}:E{enr_col_hdr_row}", hdr(CLR_BLUE)),
        (f"A{cpf_hdr_row}:E{cpf_hdr_row}",       subhdr()),
        (f"A{cpf_col_hdr_row}:E{cpf_col_hdr_row}", hdr(CLR_BLUE)),
        (f"A{summary_hdr_row}:E{summary_hdr_row}", subhdr()),
        (f"A{summary_col_hdr_row}:E{summary_col_hdr_row}", hdr(CLR_BLUE)),
        (f"A{ref_hdr_row}:E{ref_hdr_row}",       subhdr()),
        (f"A{ref_col_hdr_row}:E{ref_col_hdr_row}", hdr(CLR_BLUE)),
        (f"A{gs_ref_hdr_row}:E{gs_ref_hdr_row}", hdr(CLR_BLUE)),
        (f"A{attain_ref_hdr_row}:E{attain_ref_hdr_row}", subhdr()),
        (f"A{attain_ref_col_hdr_row}:E{attain_ref_col_hdr_row}", hdr(CLR_BLUE)),
        # Input cells (yellow)
        (f"B{curr_row}",      input_cell()),
        (f"B{loc_row}",       input_cell()),
        (f"B{gov_row}",       input_cell()),
        (f"B{span_row}",      input_cell()),
        (f"B{proposed_row}",  input_cell()),
        (f"B{attain_row}",    input_cell()),
        # Computed enrollment cell (light gray, not editable)
        (f"A{y1_row}:D{y1_row}", CellFormat(
            backgroundColor=CLR_LGRAY,
            textFormat=TextFormat(bold=True),
        )),
        # Prediction output cells (bold)
        (f"B{pred_cpf_row}", CellFormat(textFormat=TextFormat(bold=True, fontSize=12))),
        (f"B{interp_row}",   CellFormat(textFormat=TextFormat(bold=True))),
        (f"B{base_row}",     CellFormat(textFormat=TextFormat(bold=True))),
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
                    "startColumnIndex": 1,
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

    dv_reqs = [
        dv_request(curr_row, CURR_VALS),
        dv_request(loc_row,  LOC_VALS),
        dv_request(gov_row,  GOV_VALS),
        dv_request(span_row, SPAN_VALS),
    ]
    ws.spreadsheet.batch_update({"requests": dv_reqs})
    time.sleep(0.5)

    # Set defaults
    ws.update(values=[["STEM"]],        range_name=f"B{curr_row}",  value_input_option="USER_ENTERED")
    ws.update(values=[["Urban"]],       range_name=f"B{loc_row}",   value_input_option="USER_ENTERED")
    ws.update(values=[["Independent"]], range_name=f"B{gov_row}",   value_input_option="USER_ENTERED")
    ws.update(values=[["K-8"]],         range_name=f"B{span_row}",  value_input_option="USER_ENTERED")
    ws.update(values=[[500]],           range_name=f"B{proposed_row}", value_input_option="USER_ENTERED")
    ws.update(values=[[0.80]],          range_name=f"B{attain_row}",   value_input_option="USER_ENTERED")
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
                    "ranges": [
                        {
                            "sheetId": ws.id,
                            "startRowIndex": interp_row - 1,
                            "endRowIndex": interp_row,
                            "startColumnIndex": 1,
                            "endColumnIndex": 2,
                        },
                        # Also color the summary interpretation row
                    ],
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

    # ── Hide col E (span factor helper column) ────────────────────────────────
    ws.spreadsheet.batch_update({"requests": [{
        "updateDimensionProperties": {
            "range": {
                "sheetId": ws.id,
                "dimension": "COLUMNS",
                "startIndex": 4,
                "endIndex": 5,
            },
            "properties": {"hiddenByUser": True},
            "fields": "hiddenByUser",
        }
    }]})
    time.sleep(0.3)

    # ── Column widths ─────────────────────────────────────────────────────────
    set_column_width(ws, "A", 310)
    set_column_width(ws, "B", 200)
    set_column_width(ws, "C", 130)
    set_column_width(ws, "D", 380)
    ws.freeze(rows=1)

    print(f"  Applicant Calculator tab done ({len(rows)} rows).")


# ── Main ──────────────────────────────────────────────────────────────────────
if __name__ == "__main__":
    print("Connecting to Google Sheet...")
    gc = gspread.oauth()
    sh = gc.open(SHEET_NAME)
    print(f"  Opened: {sh.url}")

    titles = [ws.title for ws in sh.worksheets()]
    if "Applicant Calculator" in titles:
        ws_calc = sh.worksheet("Applicant Calculator")
        print("  Existing 'Applicant Calculator' tab found — rebuilding.")
    else:
        ws_calc = sh.add_worksheet("Applicant Calculator", rows=120, cols=6)
        print("  Created new 'Applicant Calculator' tab.")

    print("Building tab...")
    build_applicant_tab(ws_calc)

    # Position: first tab (before Portfolio)
    all_ws = sh.worksheets()
    ws_portfolio  = sh.worksheet("Portfolio")
    ws_modern     = sh.worksheet("CPF 2020-2025")
    ws_older      = sh.worksheet("CPF 2015-2020")
    ws_validation = sh.worksheet("Model Validation")
    ws_pre        = sh.worksheet("Pre-Opening Model")
    ws_settings   = sh.worksheet("⚙ Settings")
    ws_notes      = sh.worksheet("Model Notes")

    sh.reorder_worksheets([
        ws_calc, ws_portfolio, ws_modern, ws_older,
        ws_validation, ws_pre, ws_settings, ws_notes
    ])
    time.sleep(0.5)

    print(f"\nDone! Open at:\n  {sh.url}")
