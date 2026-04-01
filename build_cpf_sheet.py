"""
build_cpf_sheet.py
Extracts CPF data from all SCSC all-schools PDFs and builds a Google Sheet.

Tabs:
  1. Portfolio        - current year (2024-25) per school + risk score
  2. CPF 2020-2025    - modern-format data (2020-21 through 2024-25)
  3. CPF 2015-2020    - older-format data (2015-16 through 2019-20)
  4. Settings         - model weight inputs
  5. Model Notes      - assumptions and sources

Usage:
    python build_cpf_sheet.py
"""

import re
import os
import csv
import time
import pdfplumber
import gspread
from gspread_formatting import (
    format_cell_ranges, CellFormat, Color, TextFormat,
    set_column_width,
)
from gspread.utils import rowcol_to_a1

# ---------------------------------------------------------------------------
# School list (49 SCSC schools) + CCD opening years
# ---------------------------------------------------------------------------

SCHOOLS = [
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

SCHOOL_NAMES   = [s[0] for s in SCHOOLS]
SCHOOL_OPENING = {s[0]: s[1] for s in SCHOOLS}

# PDF name variants → canonical name
# Keys are lowercased/normalised; values are canonical SCSC names
PDF_ALIASES = {
    # SAIL
    "sail charter academy school for arts infused learning":   "SAIL School for Arts-Infused Learning",
    "sail school for arts infused learning":                   "SAIL School for Arts-Infused Learning",
    # DELTA
    "d e l t a steam academy":                                 "DELTA STEAM Academy",
    "delta steam academy":                                     "DELTA STEAM Academy",
    # Cirrus
    "cirrus charter academy":                                  "Cirrus Academy Charter School",
    # Liberty Tech
    "liberty tech charter academy":                            "Liberty Tech Charter School",
    # Southwest Georgia
    "southwest georgia s t e m charter academy":               "Southwest Georgia STEM",
    "southwest georgia stem charter academy":                  "Southwest Georgia STEM",
    # Ivy Prep
    "ivy preparatory academy inc":                             "Ivy Prep Academy at Kirkwood",
    "ivy preparatory academy at kirkwood":                     "Ivy Prep Academy at Kirkwood",
    "ivy preparatory academy  inc":                            "Ivy Prep Academy at Kirkwood",
    # BIA (formerly Brookhaven Innovation Academy — renamed)
    "brookhaven innovation academy":                           "BIA Charter School",
    # DuBois
    "dubois integrity academy":                                "DuBois Integrity Academy",
    # Georgia Connections / Cyber (Virtual suffix)
    "georgia connections academy (virtual)":                   "Georgia Connections Academy",
    "georgia connections academy virtual":                     "Georgia Connections Academy",
    "georgia cyber academy (virtual)":                         "Georgia Cyber Academy",
    "georgia cyber academy virtual":                           "Georgia Cyber Academy",
    # Destinations (Virtual suffix)
    "destinations career academy of georgia (virtual)":        "Destinations Career Academy of Georgia",
    "destinations career academy of georgia virtual":          "Destinations Career Academy of Georgia",
    # Georgia Fugees
    "georgia fugees academy charter school":                   "Georgia Fugees Academy",
    # PEACE
    "peace academy charter school":                            "PEACE Academy Charter",
    # Zest
    "zest preparatory academy school":                         "Zest Preparatory Academy Charter School",
    # Utopian Arts
    "utopian academy for the arts elementary school":          "Utopian Academy for the Arts Charter School",
    "utopian academy for the arts high school":                "Utopian Academy for the Arts Charter School",
}

# ---------------------------------------------------------------------------
# PDF file paths
# ---------------------------------------------------------------------------

DATA_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "data", "CPF")

MODERN_PDFS = {
    "2024-25": os.path.join(DATA_DIR, "SCSC_CPF_2024-2025SY.pdf"),
    "2023-24": os.path.join(DATA_DIR, "All Schools CPF 2023-24.pdf"),
    "2022-23": os.path.join(DATA_DIR, "All Schools CPF 2023.pdf"),
    "2021-22": os.path.join(DATA_DIR, "SCSC_CPF_2021-2022SY_AllSchools.pdf"),
    "2020-21": os.path.join(DATA_DIR, "SCSC_CPF_AllSchools_2021.pdf"),
}

OLDER_PDFS = {
    "2019-20": os.path.join(DATA_DIR, "SCSC_CPF_AllSchools_2020.pdf"),
    "2018-19": os.path.join(DATA_DIR, "CPF_2019_All_Schools_Report_newversion.pdf"),
    "2017-18": os.path.join(DATA_DIR, "2017-18 CPF Results All SCSC Schools.pdf"),
    "2016-17": os.path.join(DATA_DIR, "2016-17 CPF Results All SCSC Schools.pdf"),
    "2015-16": os.path.join(DATA_DIR, "CPF Results_All School Reports_2016_Final_June2017.pdf"),
}

# ---------------------------------------------------------------------------
# Name normalisation & matching
# ---------------------------------------------------------------------------

def _normalise(name):
    name = name.lower().strip()
    # Remove special chars, punctuation, extra spaces
    name = re.sub(r"['\u2019\u2010\u2013\u2014\-\u25ca\uf0b7\u2022]", " ", name)
    name = re.sub(r"[^\w\s]", " ", name)
    name = re.sub(r"\s+", " ", name).strip()
    return name

NORM_TO_CANONICAL = {_normalise(s): s for s in SCHOOL_NAMES}
# Add aliases
for alias_norm, canonical in PDF_ALIASES.items():
    NORM_TO_CANONICAL[_normalise(alias_norm)] = canonical


def match_school(raw_name):
    """Return canonical school name or None."""
    n = _normalise(raw_name)
    if n in NORM_TO_CANONICAL:
        return NORM_TO_CANONICAL[n]
    # Substring fallback
    for norm, canonical in NORM_TO_CANONICAL.items():
        if len(n) > 8 and (n in norm or norm in n):
            return canonical
    return None


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

DESIG_MAP = {
    "exceeds standards":      "Exceeds",
    "exceeds":                "Exceeds",
    "meets standards":        "Meets",
    "meets":                  "Meets",
    "approaches standards":   "Approaches",
    "approaches":             "Approaches",
    "varied performance":     "Varied",
    "varied":                 "Varied",
    "does not meet standards":"DNM",
    "does not meet":          "DNM",
    "dnm":                    "DNM",
    "falls far below":        "DNM",
    "na":                     "N/A",
    "n/a":                    "N/A",
}

def normalise_desig(raw):
    if not raw:
        return ""
    key = raw.strip().lower()
    return DESIG_MAP.get(key, raw.strip().title())


def term_status(opening_year, current_year=2026):
    if not opening_year:
        return "Unknown", "Unknown", "Unknown"
    age = current_year - opening_year
    term = (age // 5) + 1
    year_in_term = (age % 5) + 1
    approaching = "Yes" if year_in_term >= 4 else "No"
    return f"Term {term}", f"Year {year_in_term}", approaching


# ---------------------------------------------------------------------------
# Extraction: modern format (2020-21 to 2024-25)
# ---------------------------------------------------------------------------

def extract_modern(pdf_path, school_year):
    records = []
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            text = page.extract_text() or ""
            if "COMPREHENSIVE PERFORMANCE FRAMEWORK" not in text:
                continue
            if "Section Determination" not in text:
                continue

            lines = [l.strip() for l in text.splitlines() if l.strip()]

            # School name: line after "for State Charter School Evaluation"
            school_name = None
            for i, line in enumerate(lines):
                if "for State Charter School Evaluation" in line:
                    for j in range(i + 1, min(i + 4, len(lines))):
                        candidate = lines[j]
                        if not re.match(r"^\d{4}", candidate) and len(candidate) > 3:
                            school_name = candidate
                            break
                    break

            if not school_name:
                continue
            canonical = match_school(school_name)
            if not canonical:
                print(f"  [{school_year}] Unmatched: {school_name!r}")
                continue

            academic = fin_desig = fin_ind1 = fin_ind2 = ops_score = ops_desig = ""

            # Two-pass parse:
            # Pass 1: Section Determination block → designations only (text, no numbers)
            # Pass 2: Track Record table → current-year scores only (last column)
            sec_det_idx = next(
                (i for i, l in enumerate(lines) if "Section Determination" in l), 0
            )
            track_rec_idx = next(
                (i for i, l in enumerate(lines)
                 if "PERFORMANCE TRACK RECORD" in l or "Progress Toward Renewal" in l),
                len(lines)
            )

            # Pass 1: Section Determination block → designations (+ inline scores
            # when the PDF has a "Points Earned" column, e.g. 2021-22 format).
            for line in lines[sec_det_idx:track_rec_idx]:
                ll = line.lower()
                if ll.startswith("academic performance"):
                    rest = re.sub(r"(?i)academic performance\s*", "", line).strip()
                    academic = normalise_desig(re.sub(r"\s+\d+\s*$", "", rest).strip())

                elif ll.startswith("financial performance"):
                    rest = re.sub(r"(?i)financial performance\s*", "", line).strip()
                    m_sc = re.search(r"(\d+)\s*$", rest)
                    if m_sc:
                        fin_ind1 = m_sc.group(1)
                        rest = rest[:m_sc.start()].strip()
                    fin_desig = normalise_desig(rest)

                elif ll.startswith("operational performance"):
                    rest = re.sub(r"(?i)operational performance\s*", "", line).strip()
                    m_sc = re.search(r"(\d+)\s*$", rest)
                    if m_sc:
                        ops_score = m_sc.group(1)
                        rest = rest[:m_sc.start()].strip()
                    ops_desig = normalise_desig(rest)

            # Pass 2: Track Record table last column → overwrite scores with the
            # current-year values (authoritative, and may have X/Y split for fin).
            track_lines = lines[track_rec_idx:]
            for t_i, tline in enumerate(track_lines):
                tll = tline.lower().strip()

                if tll.startswith("financial performance"):
                    parts = tline.split()
                    last = parts[-1] if parts else ""
                    m = re.match(r"(\d+)/(\d+)$", last)
                    if m:
                        fin_ind1, fin_ind2 = m.group(1), m.group(2)
                    else:
                        m2 = re.search(r"(\d+)$", last)
                        if m2:
                            fin_ind1 = m2.group(1)

                elif tll.startswith("operational performance") or tll == "operational":
                    nums = re.findall(r"\d+", tline)
                    if nums:
                        ops_score = nums[-1]
                    elif t_i + 1 < len(track_lines):
                        next_nums = re.findall(r"\d+", track_lines[t_i + 1])
                        if next_nums:
                            ops_score = next_nums[-1]

            records.append({
                "school_year": school_year,
                "school_name": canonical,
                "academic":    academic,
                "fin_desig":   fin_desig,
                "fin_ind1":    fin_ind1,
                "fin_ind2":    fin_ind2,
                "ops_score":   ops_score,
                "ops_desig":   ops_desig,
            })

    print(f"  {school_year}: {len(records)} schools")
    return records


# ---------------------------------------------------------------------------
# Extraction: older format (2015-16 to 2019-20)
# Older reports embed a "Progress Toward Renewal" / "Historical Scores" table
# in each school's appendix, showing multi-year point scores.
# Academic is numeric (0-100), Financial is numeric (0-100), Ops is numeric.
# ---------------------------------------------------------------------------

def extract_older(pdf_path, school_year):
    """
    Two-pass extraction for older-format CPF PDFs (2015-16 to 2019-20).

    Older PDFs structure each school as a multi-page section where the school
    name appears on a cover page (with "COMPREHENSIVE PERFORMANCE FRAMEWORK")
    and historical scores appear on a SEPARATE appendix page that has NO school
    name header.  Pass A builds a cover-page → school-name map; Pass B uses
    that map to attribute each scores page to the right school.
    """
    # Build expanded year variants including full 4-digit format (e.g. "2019-2020")
    y1, y2 = school_year.split("-")
    full_year = f"{y1}-{y1[:2]}{y2}"   # "2019-20" → "2019-2020"
    year_variants = [
        school_year,
        school_year.replace("-", "\u2013"),
        full_year,
        full_year.replace("-", "\u2013"),
        y2,   # last 2 digits as final fallback
    ]

    records = []
    seen = set()   # deduplicate: (school_name,) per PDF

    with pdfplumber.open(pdf_path) as pdf:
        pages = list(pdf.pages)

        # ------------------------------------------------------------------
        # Pass A: locate school cover pages and map page_index → school name.
        # Cover pages have the school name as the first recognisable line AND
        # "COMPREHENSIVE PERFORMANCE FRAMEWORK" somewhere on the page.
        # ------------------------------------------------------------------
        page_school = {}   # page_idx (0-based) → canonical name
        skip_kw = ["COMPREHENSIVE", "PERFORMANCE", "FRAMEWORK",
                   "State Charter", "Section", "Appendix", "SCSC",
                   "Historical", "Progress", "Scoring", "TABLE", "EXECUTIVE"]
        for p_idx, page in enumerate(pages):
            text = page.extract_text() or ""
            if "COMPREHENSIVE PERFORMANCE FRAMEWORK" not in text:
                continue
            lines = [l.strip() for l in text.splitlines() if l.strip()]
            for line in lines[:6]:
                if re.match(r"^\d{4}", line):
                    continue
                if any(kw in line for kw in skip_kw):
                    continue
                if len(line) > 5:
                    canonical = match_school(line)
                    if canonical:
                        page_school[p_idx] = canonical
                    break

        # ------------------------------------------------------------------
        # Pass B: extract scores from historical-scores pages.
        # ------------------------------------------------------------------
        for p_idx, page in enumerate(pages):
            text = page.extract_text() or ""
            is_scores_page = (
                ("Historical Scores" in text or "Progress Toward Renewal" in text)
                and "Academic Performance" in text
                and "Financial Performance" in text
            )
            if not is_scores_page:
                continue

            # Which school does this page belong to?
            canonical = None
            for pi in range(p_idx, -1, -1):
                if pi in page_school:
                    canonical = page_school[pi]
                    break
            if not canonical or canonical in seen:
                continue

            lines = [l.strip() for l in text.splitlines() if l.strip()]

            # Find the column index for the target year in the header row
            col_idx = None
            for line in lines:
                for yv in year_variants:
                    if yv in line:
                        parts = re.split(r"\s{2,}|\t", line)
                        for ci, part in enumerate(parts):
                            if yv in part:
                                col_idx = ci
                                break
                        if col_idx is not None:
                            break
                if col_idx is not None:
                    break

            academic = fin_score = ops = ""
            for line in lines:
                ll = line.lower()
                if ll.startswith("academic performance"):
                    nums = re.findall(r"\d+", line)
                    if col_idx is not None and col_idx > 0 and col_idx - 1 < len(nums):
                        academic = nums[col_idx - 1]
                    elif nums:
                        academic = nums[-1]
                    elif re.search(r"\bna\b", ll):
                        academic = "N/A"

                elif ll.startswith("financial performance"):
                    nums = re.findall(r"\d+", line)
                    if col_idx is not None and col_idx > 0 and col_idx - 1 < len(nums):
                        fin_score = nums[col_idx - 1]
                    elif nums:
                        fin_score = nums[-1]

                elif ll.startswith("operational performance"):
                    nums = re.findall(r"\d+", line)
                    if col_idx is not None and col_idx > 0 and col_idx - 1 < len(nums):
                        ops = nums[col_idx - 1]
                    elif nums:
                        ops = nums[-1]

            if not any([academic, fin_score, ops]):
                continue   # page matched filter but yielded nothing useful

            seen.add(canonical)
            records.append({
                "school_year":   school_year,
                "school_name":   canonical,
                "academic_pts":  academic,
                "financial_pts": fin_score,
                "ops_pts":       ops,
            })

    print(f"  {school_year}: {len(records)} schools")
    return records


# ---------------------------------------------------------------------------
# Risk scoring
# ---------------------------------------------------------------------------

DESIG_SCORE = {
    "Exceeds": 100, "Meets": 75, "Approaches": 50,
    "Varied": 40, "DNM": 0, "N/A": None, "": None,
}

def score_record(rec, by_school, weights):
    acad  = DESIG_SCORE.get(rec.get("academic", ""), None)
    try:
        ind1 = float(rec["fin_ind1"]) if rec.get("fin_ind1") else None
        ind2 = float(rec["fin_ind2"]) if rec.get("fin_ind2") else None
        fin  = (ind1 + ind2) / 2 if (ind1 and ind2) else (ind1 or ind2)
    except (ValueError, TypeError):
        fin = None
    try:
        ops = float(rec["ops_score"]) if rec.get("ops_score") else None
    except (ValueError, TypeError):
        ops = None

    parts = {k: v for k, v in [("a", acad), ("f", fin), ("o", ops)] if v is not None}
    if not parts:
        return None

    weight_map = {"a": weights["academic"], "f": weights["financial"], "o": weights["operational"]}
    total_w = sum(weight_map[k] for k in parts)
    composite = sum(parts[k] * (weight_map[k] / total_w) for k in parts)

    # Trajectory penalty
    school = rec["school_name"]
    history = sorted(
        [r for r in by_school.get(school, []) if r.get("ops_score")],
        key=lambda r: r["school_year"],
    )
    if len(history) >= 2:
        recent = history[-3:]
        declines = sum(
            1 for i in range(1, len(recent))
            if float(recent[i]["ops_score"]) < float(recent[i - 1]["ops_score"])
        )
        composite = max(0, composite - declines * 5)

    # First-term renewal premium
    opening = SCHOOL_OPENING.get(school)
    term_label, _, approaching = term_status(opening)
    if term_label == "Term 1" and approaching == "Yes":
        composite = max(0, composite - 10)

    return round(composite, 1)


def risk_tier(score):
    if score is None: return "No Data"
    if score >= 75:   return "Low"
    if score >= 50:   return "Medium"
    return "High"


# Schools confirmed closed / non-renewed (outcome = 0 in model validation)
CLOSED_SCHOOLS = {
    "RISE Preparatory Charter School",
    "Zest Preparatory Academy Charter School",
}


def compute_adjustments(school, by_school, term_label, approaching):
    """Return (traj_adj, term_adj) as non-positive integers."""
    history = sorted(
        [r for r in by_school.get(school, []) if r.get("ops_score")],
        key=lambda r: r["school_year"],
    )
    traj_adj = 0
    if len(history) >= 2:
        recent = history[-3:]
        declines = sum(
            1 for i in range(1, len(recent))
            if float(recent[i]["ops_score"]) < float(recent[i - 1]["ops_score"])
        )
        traj_adj = -declines * 5

    term_adj = -10 if (term_label == "Term 1" and approaching == "Yes") else 0
    return traj_adj, term_adj


# ---------------------------------------------------------------------------
# Google Sheets colours & formatting helpers
# ---------------------------------------------------------------------------

CLR_NAVY   = Color(0.11, 0.27, 0.47)
CLR_BLUE   = Color(0.26, 0.49, 0.70)
CLR_LTBLUE = Color(0.88, 0.93, 0.98)
CLR_WHITE  = Color(1, 1, 1)
CLR_BLACK  = Color(0, 0, 0)
CLR_GREEN  = Color(0.18, 0.62, 0.31)
CLR_AMBER  = Color(0.95, 0.76, 0.12)
CLR_RED    = Color(0.82, 0.17, 0.17)
CLR_LGRAY  = Color(0.93, 0.93, 0.93)
CLR_YELLOW = Color(1.0, 0.96, 0.80)

def hdr(bg=None, size=10):
    return CellFormat(
        backgroundColor=bg or CLR_NAVY,
        textFormat=TextFormat(bold=True, foregroundColor=CLR_WHITE, fontSize=size),
        horizontalAlignment="CENTER",
        verticalAlignment="MIDDLE",
    )

def subhdr():
    return CellFormat(
        backgroundColor=CLR_BLUE,
        textFormat=TextFormat(bold=True, foregroundColor=CLR_WHITE, fontSize=9),
        horizontalAlignment="CENTER",
    )

def input_cell():
    return CellFormat(
        backgroundColor=CLR_YELLOW,
        textFormat=TextFormat(fontSize=10),
        horizontalAlignment="CENTER",
    )

def tier_cell(tier):
    if tier == "Low":    bg, fg = CLR_GREEN, CLR_WHITE
    elif tier == "Medium": bg, fg = CLR_AMBER, CLR_BLACK
    elif tier == "High":   bg, fg = CLR_RED, CLR_WHITE
    else:                  bg, fg = CLR_LGRAY, CLR_BLACK
    return CellFormat(
        backgroundColor=bg,
        textFormat=TextFormat(bold=True, foregroundColor=fg, fontSize=10),
        horizontalAlignment="CENTER",
    )

def batch_fmt(ws, fmt_list, pause=0.5):
    """fmt_list: list of (range_str, CellFormat). Sends in one batch call."""
    format_cell_ranges(ws, fmt_list)
    time.sleep(pause)


def write_rows(ws, start_row, rows):
    if not rows:
        return
    end_row = start_row + len(rows) - 1
    end_col = max(len(r) for r in rows)
    rng = f"A{start_row}:{rowcol_to_a1(end_row, end_col)}"
    ws.update(values=rows, range_name=rng, value_input_option="USER_ENTERED")
    time.sleep(0.5)


# ---------------------------------------------------------------------------
# Settings tab
# ---------------------------------------------------------------------------

def build_settings(ws):
    ws.clear()
    rows = [
        ["SCSC Charter Renewal Risk Tool — Settings", ""],
        ["", ""],
        ["MODEL WEIGHTS", ""],
        ["Setting", "Value"],
        ["Academic weight",    0.40],
        ["Financial weight",   0.40],
        ["Operational weight", 0.20],
        ["", ""],
        ["TRAJECTORY & TERM ADJUSTMENTS", ""],
        ["Setting", "Value"],
        ["Points deducted per declining ops year (last 3)", 5],
        ["Extra risk for Term 1 approaching renewal",       10],
        ["", ""],
        ["RISK TIER THRESHOLDS", ""],
        ["Tier",     "Min score"],
        ["Low",      75],
        ["Medium",   50],
        ["High",      0],
        ["", ""],
        ["ACADEMIC DESIGNATION → SCORE", ""],
        ["Designation", "Score"],
        ["Exceeds",        100],
        ["Meets",           75],
        ["Approaches",      50],
        ["Varied",          40],
        ["Does Not Meet",    0],
    ]
    write_rows(ws, 1, rows)

    fmts = [
        ("A1:B1", hdr(size=13)),
        ("A3:B3", subhdr()),
        ("A4:B4", hdr(CLR_BLUE)),
        ("A9:B9", subhdr()),
        ("A10:B10", hdr(CLR_BLUE)),
        ("A14:B14", subhdr()),
        ("A15:B15", hdr(CLR_BLUE)),
        ("A20:B20", subhdr()),
        ("A21:B21", hdr(CLR_BLUE)),
        # Editable cells (yellow)
        ("B5", input_cell()), ("B6", input_cell()), ("B7", input_cell()),
        ("B11", input_cell()), ("B12", input_cell()),
    ]
    batch_fmt(ws, fmts)
    set_column_width(ws, "A", 360)
    set_column_width(ws, "B", 120)
    print("  Settings tab done.")


# ---------------------------------------------------------------------------
# History tab (modern)
# ---------------------------------------------------------------------------

MODERN_HEADERS = [
    "School Year", "School Name", "Academic Designation",
    "Financial Designation", "Fiscal Viability Score (Ind 1, 0-100)",
    "Fiscal Mgmt Score (Ind 2, 0-100)",
    "Operational Score (0-100)", "Operational Designation",
]

def build_modern_history(ws, records):
    ws.clear()
    all_rows = [MODERN_HEADERS]
    for r in sorted(records, key=lambda x: (x["school_year"], x["school_name"])):
        all_rows.append([
            r["school_year"], r["school_name"], r["academic"],
            r["fin_desig"], r["fin_ind1"], r["fin_ind2"],
            r["ops_score"], r["ops_desig"],
        ])
    write_rows(ws, 1, all_rows)

    batch_fmt(ws, [("A1:H1", hdr())])

    set_column_width(ws, "A", 95)
    set_column_width(ws, "B", 300)
    set_column_width(ws, "C", 150)
    set_column_width(ws, "D", 175)
    set_column_width(ws, "E", 120)
    set_column_width(ws, "F", 120)
    set_column_width(ws, "G", 130)
    set_column_width(ws, "H", 175)
    ws.freeze(rows=1)
    print(f"  CPF 2020-2025 tab done ({len(all_rows)-1} rows).")


# ---------------------------------------------------------------------------
# History tab (older)
# ---------------------------------------------------------------------------

OLDER_HEADERS = [
    "School Year", "School Name",
    "Academic Score (0–100)", "Financial Score (0–100)", "Operational Score (0–100)",
]

# Scoring framework key row displayed beneath the main header
OLDER_FRAMEWORK_ROW = [
    "Scoring framework:",
    "Each section scored 0–100 points independently.",
    "Meets Standards: ≥ 80 pts",
    "Approaches Standards: 70–79 pts",
    "Does Not Meet Standards: < 70 pts",
]

def build_older_history(ws, records):
    ws.clear()
    if not records:
        ws.update(values=[["No data extracted from older-format PDFs."]],
                  range_name="A1")
        print("  CPF 2015-2020 tab: no records extracted from older PDFs.")
        return

    # Row 1: framework key, Row 2: spacer, Row 3: column headers, then data
    all_rows = [
        OLDER_FRAMEWORK_ROW,
        [""] * len(OLDER_HEADERS),   # spacer
        OLDER_HEADERS,
    ]
    for r in sorted(records, key=lambda x: (x["school_year"], x["school_name"])):
        all_rows.append([
            r["school_year"], r["school_name"],
            r.get("academic_pts", ""), r.get("financial_pts", ""),
            r.get("ops_pts", ""),
        ])
    write_rows(ws, 1, all_rows)

    batch_fmt(ws, [
        ("A1:E1", subhdr()),   # framework key row
        ("A3:E3", hdr()),      # column headers
    ])
    set_column_width(ws, "A", 95)
    set_column_width(ws, "B", 300)
    set_column_width(ws, "C", 160)
    set_column_width(ws, "D", 160)
    set_column_width(ws, "E", 160)
    ws.freeze(rows=3)
    print(f"  CPF 2015-2020 tab done ({len(all_rows)-3} rows).")


# ---------------------------------------------------------------------------
# Portfolio tab
# ---------------------------------------------------------------------------

PORTFOLIO_HEADERS = [
    "School Name", "CCD Opening Year", "Charter Term", "Year in Term",   # A-D
    "Approaching Renewal", "Academic (2024-25)",                          # E-F
    "Fiscal Viability (Ind 1, 0-100)", "Fiscal Mgmt (Ind 2, 0-100)",    # G-H
    "Financial Designation", "Ops Score (0-100)", "Ops Designation",     # I-K
    "Trajectory Penalty", "First-Term Penalty",                            # L-M (static, Python)
    "Risk Score", "Risk Tier",                                            # N-O (Sheets formulas)
]

# Reference to Settings tab for use in formulas
_S = "'⚙ Settings'"

def build_portfolio(ws, current_records, all_records):
    ws.clear()
    by_school = {}
    for r in all_records:
        by_school.setdefault(r["school_name"], []).append(r)

    current = {r["school_name"]: r for r in current_records}
    all_rows = [PORTFOLIO_HEADERS]

    for school_name, opening_year in SCHOOLS:
        rec = current.get(school_name, {})
        term_label, year_label, approaching = term_status(opening_year)
        traj_adj, term_adj = (
            compute_adjustments(school_name, by_school, term_label, approaching)
            if rec else (0, 0)
        )
        r = len(all_rows) + 1   # Sheets row number for this school

        # Risk Score: weighted average of available components + adjustments.
        # Weights are read from ⚙ Settings!B5/B6/B7 so changing them updates
        # all scores live without re-running the script.
        score_f = (
            f'=LET('
            f'a,IFERROR(SWITCH(F{r},"Exceeds",100,"Meets",75,"Approaches",50,"Varied",40,"DNM",0,"Does Not Meet",0),""),'
            f'f,IF(AND(G{r}<>"",H{r}<>""),AVERAGE(VALUE(G{r}),VALUE(H{r})),IF(G{r}<>"",VALUE(G{r}),IF(H{r}<>"",VALUE(H{r}),""))),'
            f'o,IF(J{r}<>"",VALUE(J{r}),""),'
            f'wa,{_S}!$B$5,'
            f'wf,{_S}!$B$6,'
            f'wo,{_S}!$B$7,'
            f'tot,IF(a<>"",wa,0)+IF(f<>"",wf,0)+IF(o<>"",wo,0),'
            f'raw,IF(tot=0,"N/A",ROUND((IF(a<>"",a*wa,0)+IF(f<>"",f*wf,0)+IF(o<>"",o*wo,0))/tot,1)),'
            f'IF(raw="N/A","N/A",MAX(0,raw+L{r}+M{r}))'
            f')'
        )
        # Risk Tier: references Settings tier thresholds (B16=Low min, B17=Medium min)
        tier_f = (
            f'=IF(N{r}="N/A","No Data",'
            f'IF(N{r}>={_S}!$B$16,"Low",'
            f'IF(N{r}>={_S}!$B$17,"Medium","High")))'
        )

        all_rows.append([
            school_name,
            opening_year if opening_year else "Unknown",
            term_label, year_label, approaching,
            rec.get("academic", ""),
            rec.get("fin_ind1", ""),
            rec.get("fin_ind2", ""),
            rec.get("fin_desig", ""),
            rec.get("ops_score", ""),
            rec.get("ops_desig", ""),
            traj_adj,   # L: always numeric (0 if no penalty)
            term_adj,   # M: always numeric (0 if no penalty)
            score_f,    # N: formula
            tier_f,     # O: formula
        ])

    write_rows(ws, 1, all_rows)

    # Static header formatting
    batch_fmt(ws, [("A1:O1", hdr())])

    # Conditional formatting for Risk Tier column O (index 14, 0-based)
    n = len(SCHOOLS)
    tier_rules = [
        ("Low",     {"red": 0.18, "green": 0.62, "blue": 0.31}, {"red": 1.0, "green": 1.0, "blue": 1.0}),
        ("Medium",  {"red": 0.95, "green": 0.76, "blue": 0.12}, {"red": 0.0, "green": 0.0, "blue": 0.0}),
        ("High",    {"red": 0.82, "green": 0.17, "blue": 0.17}, {"red": 1.0, "green": 1.0, "blue": 1.0}),
        ("No Data", {"red": 0.93, "green": 0.93, "blue": 0.93}, {"red": 0.0, "green": 0.0, "blue": 0.0}),
    ]
    cond_requests = []
    for idx, (label, bg, fg) in enumerate(tier_rules):
        cond_requests.append({
            "addConditionalFormatRule": {
                "rule": {
                    "ranges": [{
                        "sheetId": ws.id,
                        "startRowIndex": 1,
                        "endRowIndex": 1 + n,
                        "startColumnIndex": 14,
                        "endColumnIndex": 15,
                    }],
                    "booleanRule": {
                        "condition": {"type": "TEXT_EQ", "values": [{"userEnteredValue": label}]},
                        "format": {
                            "backgroundColor": bg,
                            "textFormat": {"bold": True, "foregroundColor": fg},
                        }
                    }
                },
                "index": idx
            }
        })
    ws.spreadsheet.batch_update({"requests": cond_requests})
    time.sleep(0.5)

    set_column_width(ws, "A", 300)
    set_column_width(ws, "B", 130)
    set_column_width(ws, "C", 105)
    set_column_width(ws, "D", 105)
    set_column_width(ws, "E", 155)
    for col in ["F", "G", "H", "I", "J", "K"]:
        set_column_width(ws, col, 130)
    set_column_width(ws, "L", 80)
    set_column_width(ws, "M", 80)
    set_column_width(ws, "N", 95)
    set_column_width(ws, "O", 95)
    ws.freeze(rows=1)
    print(f"  Portfolio tab done ({len(all_rows)-1} schools).")


# ---------------------------------------------------------------------------
# Model Notes tab
# ---------------------------------------------------------------------------

def build_notes(ws):
    ws.clear()
    rows = [
        ["SCSC Charter Renewal Risk Tool — Model Notes & Assumptions", ""],
        ["", ""],
        ["RISK SCORE", "0–100. Higher = lower risk. Three weighted components:"],
        ["", "1. Academic (40%): Exceeds=100, Meets=75, Approaches=50, Varied=40, DNM=0"],
        ["", "2. Financial (40%): Avg of Ind1 + Ind2 point scores (0–100 each). If only one available, uses that."],
        ["", "3. Operational (20%): Point score 0–100."],
        ["", "Weights are editable in the ⚙ Settings tab."],
        ["", ""],
        ["TRAJECTORY PENALTY", "Deducts 5 pts per year of declining operational score in the last 3 years."],
        ["", "Rationale: persistent decline matters more than a single bad year."],
        ["", ""],
        ["FIRST-TERM RENEWAL PREMIUM", "Term 1 schools in Year 4 or 5 lose 10 additional points."],
        ["", "Rationale: first-time renewals have no track record with the authorizer."],
        ["", ""],
        ["TERM STATUS", "Derived from CCD (NCES) school opening year. Assumes 5-year charter terms."],
        ["", "BIA Charter School opening year unknown — not yet in CCD as of 2023."],
        ["", ""],
        ["CPF DATA", "GA SCSC Comprehensive Performance Framework annual reports, 2015-16 through 2024-25."],
        ["", "Modern format (2020-21 to 2024-25): Academic designation + Fin Ind1/Ind2 + Ops score."],
        ["", "Older format (2015-16 to 2019-20): Numeric point scores across all three sections."],
        ["", "Older scores are NOT directly comparable to modern designations — different framework version."],
        ["", ""],
        ["LIMITATIONS", ""],
        ["", "- Validation uses n=2 modern-era closed schools (RISE, Zest). See Model Validation tab."],
        ["", "- Enrollment trend not yet included (available in CD Command Center; add in v2)."],
        ["", "- No qualitative factors: leadership turnover, governance changes, facility issues."],
        ["", "- Weights (40/40/20) are judgment-based, not empirically derived."],
        ["", ""],
        ["RED HERRING MODEL", "The Aspirational Name Index scores schools by count of ambitious words in their name."],
        ["", "It shows spurious correlation because grandiose names cluster in newer, riskier schools."],
        ["", "Any predictive power is fully explained by school age and term status (both in this model)."],
        ["", ""],
        ["NEXT STEPS", "1. Add enrollment trend from CD Command Center pipeline."],
        ["", "2. Run survival analysis (Model 3) in Python using charter_survival.py."],
        ["", "3. Validate weights if any renewal outcome data becomes available."],
    ]
    write_rows(ws, 1, rows)
    fmts = [("A1:B1", hdr(size=12))]
    bold_rows = [3, 9, 12, 15, 18, 23, 27, 30]
    for r in bold_rows:
        fmts.append((f"A{r}", CellFormat(textFormat=TextFormat(bold=True))))
    batch_fmt(ws, fmts)
    set_column_width(ws, "A", 230)
    set_column_width(ws, "B", 680)
    print("  Model Notes tab done.")


# ---------------------------------------------------------------------------
# Model Validation tab
# ---------------------------------------------------------------------------

# Weight sensitivity results from validate_model.py (2024-25 data, n=2 closed).
# Top 3 are artifacts (RISE excluded when ops weight=0); remainder are genuine.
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


def build_validation_tab(ws):
    ws.clear()

    # ── Closed / Active school lists ─────────────────────────────────────────
    closed = [s for s, _ in SCHOOLS if s in CLOSED_SCHOOLS]
    active = [s for s, _ in SCHOOLS if s not in CLOSED_SCHOOLS]

    all_rows = []

    # Title
    all_rows.append(["Model Validation — Closed vs. Active Risk Scores", ""])
    all_rows.append(["", ""])

    # Section header
    all_rows.append(["Modern Era (2024-25 CPF)  —  n=2 closed, n=47 active", "", ""])
    all_rows.append(["Risk Scores are pulled live from the Portfolio tab (formulas update when weights change).", "", ""])
    all_rows.append(["", "", ""])

    # Column headers for school table
    all_rows.append(["School", "Status", "Risk Score"])
    school_start = len(all_rows) + 1   # first data row in Sheets (1-based)

    # Closed schools
    for s in closed:
        all_rows.append([s, "Closed", f'=IFERROR(VLOOKUP(A{len(all_rows)+1},Portfolio!$A:$N,14,FALSE),"N/A")'])

    # Active schools
    for s in active:
        all_rows.append([s, "Active", f'=IFERROR(VLOOKUP(A{len(all_rows)+1},Portfolio!$A:$N,14,FALSE),"N/A")'])

    school_end = len(all_rows)   # last data row (1-based)

    all_rows.append(["", "", ""])

    # Summary rows
    sum_start = len(all_rows) + 1
    all_rows.append(["Summary", "", ""])
    all_rows.append([
        "Closed schools (n)",
        f'=COUNTIF(B{school_start}:B{school_end},"Closed")',
        "",
    ])
    closed_mean_row = len(all_rows) + 1
    all_rows.append([
        "Closed mean risk score",
        "",
        f'=IFERROR(AVERAGEIF(B{school_start}:B{school_end},"Closed",C{school_start}:C{school_end}),"No data")',
    ])
    active_mean_row = len(all_rows) + 1
    all_rows.append([
        "Active mean risk score",
        "",
        f'=IFERROR(AVERAGEIF(B{school_start}:B{school_end},"Active",C{school_start}:C{school_end}),"No data")',
    ])
    gap_row = len(all_rows) + 1
    all_rows.append([
        "Gap  (Active mean - Closed mean)",
        "",
        f'=IF(AND(ISNUMBER(C{closed_mean_row}),ISNUMBER(C{active_mean_row})),ROUND(C{active_mean_row}-C{closed_mean_row},1),"")',
    ])

    all_rows.append(["", "", ""])
    all_rows.append([
        "Higher gap = model better separates closed from active schools. "
        "Current 40/40/20 weights give ~40-pt gap with both closed schools scored.",
        "", "",
    ])
    all_rows.append(["", "", ""])

    # Weight sensitivity table
    all_rows.append(["Weight Sensitivity  (static snapshot — re-run validate_model.py to refresh)", "", ""])
    all_rows.append(["Acad", "Fin", "Ops", "Closed Mean", "Active Mean", "Gap", "Note"])
    for wa, wf, wo, cm, am, gap, note in WEIGHT_SENSITIVITY:
        all_rows.append([
            f"{wa:.0%}", f"{wf:.0%}", f"{wo:.0%}",
            round(cm, 1), round(am, 1), round(gap, 1),
            note,
        ])

    write_rows(ws, 1, all_rows)

    # Formatting
    fmts = [
        ("A1:B1", hdr(size=13)),
        ("A3:C3", subhdr()),
        (f"A6:C6", hdr(CLR_BLUE)),   # school table column headers
        (f"A{sum_start}:C{sum_start}", subhdr()),
    ]
    # Highlight gap row
    fmts.append((f"A{gap_row}:C{gap_row}", CellFormat(textFormat=TextFormat(bold=True))))

    # Weight sensitivity header rows
    ws_hdr_row = school_end + 8   # approximate — recalc from all_rows length
    sens_hdr_row = len(all_rows) - len(WEIGHT_SENSITIVITY) - 1
    sens_col_hdr_row = sens_hdr_row + 1
    fmts.append((f"A{sens_hdr_row}:G{sens_hdr_row}", subhdr()))
    fmts.append((f"A{sens_col_hdr_row}:G{sens_col_hdr_row}", hdr(CLR_BLUE)))

    # Highlight current weights row
    current_row = sens_col_hdr_row + 10   # 40/40/20 is 10th in list (1-indexed from col header)
    fmts.append((f"A{current_row}:G{current_row}", CellFormat(
        backgroundColor=CLR_YELLOW,
        textFormat=TextFormat(bold=True),
    )))

    batch_fmt(ws, fmts)

    set_column_width(ws, "A", 360)
    set_column_width(ws, "B", 100)
    set_column_width(ws, "C", 100)
    set_column_width(ws, "D", 110)
    set_column_width(ws, "E", 110)
    set_column_width(ws, "F", 80)
    set_column_width(ws, "G", 300)
    ws.freeze(rows=1)
    print("  Model Validation tab done.")


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

SHEET_NAME = "SCSC Charter School CPF Risk Tool"

def main():
    print("=" * 60)
    print("Extracting CPF data...")
    print("=" * 60)

    print("\nModern era (2020-21 to 2024-25):")
    modern_records = []
    for year, path in MODERN_PDFS.items():
        modern_records.extend(extract_modern(path, year))

    print("\nOlder era (2015-16 to 2019-20):")
    older_records = []
    for year, path in OLDER_PDFS.items():
        older_records.extend(extract_older(path, year))

    all_modern = modern_records
    current = [r for r in modern_records if r["school_year"] == "2024-25"]
    # Fall back to 2023-24 if 2024-25 extraction failed (format change guard)
    if len(current) < 10:
        print(f"  WARNING: only {len(current)} schools extracted for 2024-25 — falling back to 2023-24")
        current = [r for r in modern_records if r["school_year"] == "2023-24"]
        current_year_label = "2023-24"
    else:
        current_year_label = "2024-25"

    print(f"\nModern records: {len(modern_records)} | Older records: {len(older_records)}")
    print(f"Current year ({current_year_label}): {len(current)}")

    # Save CSV
    csv_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "data", "cpf_all_years.csv")
    with open(csv_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=list(modern_records[0].keys()) if modern_records else [])
        writer.writeheader()
        writer.writerows(modern_records)
    print(f"CSV saved: {csv_path}")

    print("\n" + "=" * 60)
    print("Building Google Sheet...")
    print("=" * 60)

    gc = gspread.oauth()

    try:
        sh = gc.open(SHEET_NAME)
        print(f"Opened existing: {sh.url}")
    except gspread.SpreadsheetNotFound:
        sh = gc.create(SHEET_NAME)
        print(f"Created new: {sh.url}")

    sh.share("jonnynewburgh@gmail.com", perm_type="user", role="writer", notify=False)

    def get_or_create(title, rows=200, cols=15):
        titles = [ws.title for ws in sh.worksheets()]
        if title in titles:
            return sh.worksheet(title)
        return sh.add_worksheet(title=title, rows=rows, cols=cols)

    # Rename legacy "CPF 2020-2024" tab to "CPF 2020-2025" if it exists
    all_titles = [ws.title for ws in sh.worksheets()]
    if "CPF 2020-2024" in all_titles and "CPF 2020-2025" not in all_titles:
        sh.worksheet("CPF 2020-2024").update_title("CPF 2020-2025")
        print("  Renamed tab: CPF 2020-2024 → CPF 2020-2025")

    ws_portfolio   = get_or_create("Portfolio", rows=60, cols=16)
    ws_modern      = get_or_create("CPF 2020-2025", rows=300, cols=10)
    ws_older       = get_or_create("CPF 2015-2020", rows=250, cols=8)
    ws_validation  = get_or_create("Model Validation", rows=120, cols=8)
    ws_settings    = get_or_create("⚙ Settings", rows=40, cols=4)
    ws_notes       = get_or_create("Model Notes", rows=60, cols=3)

    for ws in sh.worksheets():
        if ws.title == "Sheet1":
            sh.del_worksheet(ws)
            break

    print()
    build_settings(ws_settings)
    build_modern_history(ws_modern, modern_records)
    build_older_history(ws_older, older_records)
    build_portfolio(ws_portfolio, current, all_modern)
    build_validation_tab(ws_validation)
    build_notes(ws_notes)

    sh.reorder_worksheets([ws_portfolio, ws_modern, ws_older, ws_validation, ws_settings, ws_notes])
    time.sleep(0.5)

    print(f"\nDone! Open at:\n  {sh.url}")


if __name__ == "__main__":
    main()
