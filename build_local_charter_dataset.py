"""
build_local_charter_dataset.py
Builds local_charter_dataset.csv by joining:
  - data/local_charter_features.csv  (manually coded school characteristics)
  - data/School_FESR_FY24.xls        (GOSA Financial Efficiency Star Rating + CCRPI)

FESR XLS URL: https://download.gosa.ga.gov/2024/School_FESR_FY24_for_Display.xls

Score mappings
--------------
CCRPI → Academic proxy (mirrors CPF Academic designation scale):
  >= 80  → Exceeds  → 100
  65-79  → Meets    →  75
  50-64  → Approaches → 50
  < 50   → DNM      →   0

FESR stars → Financial proxy:
  4.5-5.0 → 95
  3.5-4.0 → 80
  2.5-3.0 → 65
  1.5-2.0 → 40
  0.5-1.0 → 20

Composite risk score = weighted average (acad/fin only; no ops equivalent yet).
With ops=None the 40/40/20 weights renormalize to 50/50.

Run:
  py -3.14 build_local_charter_dataset.py
Outputs:
  data/local_charter_dataset.csv
"""

import csv
import os
import urllib.request
import xlrd

DATA_DIR      = os.path.join(os.path.dirname(os.path.abspath(__file__)), "data")
FEATURES_CSV  = os.path.join(DATA_DIR, "local_charter_features.csv")
FESR_XLS      = os.path.join(DATA_DIR, "School_FESR_FY24.xls")
FESR_URL      = "https://download.gosa.ga.gov/2024/School_FESR_FY24_for_Display.xls"
OUTPUT_CSV    = os.path.join(DATA_DIR, "local_charter_dataset.csv")

# ── FESR XLS column indices ───────────────────────────────────────────────────
COL_SYSNAME   = 2   # systemname
COL_SCHOOLNAME = 4  # schoolname
COL_SS24      = 72  # single_score_24 (CCRPI 2023-24)
COL_SS23      = 73  # single_score_23 (CCRPI 2022-23)
COL_SS_AVG    = 78  # SS_Avg (3-yr avg CCRPI)
COL_PPE_AVG   = 75  # PPE_Avg (3-yr avg per-pupil expenditure)
COL_FESR      = 79  # FESR star rating (0.5–5.0)

# ── Name mapping: FESR schoolname → local_charter_features school_name ────────
# Keys are exact strings from the XLS schoolname column.
NAME_MAP = {
    # APS — Conversion
    "Centennial Place Academy (Charter)":       "Centennial Academy",
    # APS — Locally approved
    "Atlanta Classical Academy":                "Atlanta Classical Academy",
    "Atlanta Neighborhood Charter - Elementary":"Atlanta Neighborhood Charter School (ES)",
    "Atlanta Neighborhood Charter - Middle":    "Atlanta Neighborhood Charter School (MS)",
    "Charles R. Drew Charter School":           "Charles R. Drew Charter School (ES)",
    "Charles Drew Charter JA/SR Academy":       "Charles R. Drew Charter School (JA/SA)",
    "Kipp Atlanta Collegiate Charter School":   "KIPP Atlanta Collegiate",
    "KIPP Soul Academy":                        "KIPP Soul Academy",
    "KIPP Soul Primary":                        "KIPP Soul Primary",
    "Kipp Strive Charter School":               "KIPP STRIVE Academy",
    "KIPP Strive Primary Charter School":       "KIPP Strive Primary",
    "KIPP VISION Charter School":               "KIPP Vision",
    "KIPP Vision Primary Charter School":       "KIPP Vision - Primary",
    "KIPP WAYS Academy Charter School":         "KIPP WAYS",
    "Kipp WAYS Primary Charter School":         "KIPP WAYS - Primary",
    "The Kindezi School":                       "The Kindezi School",
    "Kindezi Old 4th Ward":                     "The Kindezi School Old 4th Ward",
    "Wesley International Academy Charter":     "Wesley International Academy",
    "Westside Atlanta Charter School":          "Westside Atlanta Charter School",
    # Berrien
    "Berrien Academy Performance Learning Center": "Berrien Academy Performance Learning Center",
    # Chatham
    "Coastal Empire Montessori Charter School": "Coastal Empire Montessori School",
    "Oglethorpe Charter School":               "Oglethorpe Charter School",
    "Savannah Classical Academy Charter School":"Savannah Classical Academy",
    "Savannah Classical Academy Charter High School": "Savannah Classical Academy High School",
    "Susie King Taylor Community School":      "Susie King Taylor Community School",
    "Tybee Island Maritime Academy School":    "Tybee Island Maritime Academy",
    # Clayton
    "Utopian Academy for the Arts Elementary School": "Utopian Academy for the Arts Elementary School",
    "Utopian Academy for the Arts High School": "Utopian Academy for the Arts High School",
    # DeKalb
    "DeKalb Agriculture Technology and Environment School": "DeKalb Agriculture Technology Environment",
    "DeKalb PATH Academy Charter School":      "DeKalb PATH Academy",
    "DeKalb Preparatory Academy Charter":      "DeKalb Preparatory Academy",
    "International Community School":          "International Community School",
    "Leadership Preparatory Academy":          "Leadership Preparatory Academy",
    "Tapestry Public Charter School":          "Tapestry Public Charter School",
    "GLOBE Academy Charter School I":          "The GLOBE Academy",
    "Museum School Avondale Estates":          "The Museum School of Avondale Estates",
    # Douglas
    "Brighten Academy":                        "Brighten Academy",
    # Fulton
    "Amana Academy School":                    "Amana Academy",
    "Chattahoochee Hills Charter School":      "Chattahoochee Hills Charter School",
    "Fulton Academy of Science and Technology":"Fulton Academy of Science and Technology (FAST)",
    "Hapeville Charter Career Academy":        "Hapeville Charter Career Academy",
    "KIPP South Fulton Academy School":        "KIPP South Fulton Academy",
    "Skyview High School":                     "Skyview Charter School",
    "Main Street Charter Academy":             "The Main Street Academy",
    # Greene — K-12 school reports as two entities in FESR; use the main one
    "LAKE OCONEE CHARTER":                     "Lake Oconee Academy",
    # Cobb — conversion school, FESR uses shorter name
    "Walton High School":                      "George Walton Comprehensive High School",
    # Gwinnett
    "New Life Academy of Excellence":          "New Life Academy of Excellence",
}

# ── Score conversion functions ─────────────────────────────────────────────────
def ccrpi_to_acad(score):
    """Map CCRPI single score (0–100+) to CPF-equivalent academic proxy (0/50/75/100)."""
    if score is None:
        return None
    if score >= 80:
        return 100   # Exceeds
    if score >= 65:
        return 75    # Meets
    if score >= 50:
        return 50    # Approaches
    return 0         # DNM

def ccrpi_desig(score):
    if score is None:
        return "-"
    if score >= 80:
        return "Exceeds"
    if score >= 65:
        return "Meets"
    if score >= 50:
        return "Approaches"
    return "DNM"

def fesr_to_fin(stars):
    """Map FESR star rating (0.5–5.0) to CPF-equivalent financial proxy (20–95)."""
    if stars is None:
        return None
    if stars >= 4.5:
        return 95
    if stars >= 3.5:
        return 80
    if stars >= 2.5:
        return 65
    if stars >= 1.5:
        return 40
    return 20

def weighted_score(acad, fin, wa=0.40, wf=0.40):
    """Weighted average of available components; renormalizes if one is missing."""
    parts = [(acad, wa), (fin, wf)]
    valid = [(v, w) for v, w in parts if v is not None and w > 0]
    if not valid:
        return None
    total_w = sum(w for _, w in valid)
    return sum(v * (w / total_w) for v, w in valid)

def _float(v):
    try:
        f = float(v)
        return f if f else None
    except (ValueError, TypeError):
        return None

# ── Download FESR XLS if missing ──────────────────────────────────────────────
if not os.path.exists(FESR_XLS):
    print(f"Downloading FESR file from GOSA...")
    urllib.request.urlretrieve(FESR_URL, FESR_XLS)
    print(f"  Saved to {FESR_XLS}")
else:
    print(f"Using cached FESR file: {FESR_XLS}")

# ── Load FESR XLS ─────────────────────────────────────────────────────────────
print("Parsing FESR XLS...")
wb = xlrd.open_workbook(FESR_XLS)
ws = wb.sheet_by_index(0)

fesr_lookup = {}   # csv_school_name → {ss24, ss23, ss_avg, ppe_avg, fesr_stars}
unmatched_fesr = []

for r in range(1, ws.nrows):
    row = ws.row_values(r)
    xls_name = str(row[COL_SCHOOLNAME]).strip()
    if xls_name not in NAME_MAP:
        continue
    csv_name = NAME_MAP[xls_name]
    ss24  = _float(row[COL_SS24])
    ss23  = _float(row[COL_SS23])
    ss_avg = _float(row[COL_SS_AVG])
    ppe   = _float(row[COL_PPE_AVG])
    fesr  = _float(row[COL_FESR])
    fesr_lookup[csv_name] = {
        "ccrpi_24":   ss24,
        "ccrpi_23":   ss23,
        "ccrpi_avg":  ss_avg,
        "ppe_avg":    round(ppe, 0) if ppe else None,
        "fesr_stars": fesr,
    }

print(f"  Matched {len(fesr_lookup)} schools from FESR XLS.")

# ── Load features CSV ─────────────────────────────────────────────────────────
features = list(csv.DictReader(open(FEATURES_CSV, encoding="utf-8")))
print(f"  Loaded {len(features)} schools from features CSV.")

# ── Build output dataset ──────────────────────────────────────────────────────
output_rows = []
no_fesr = []

for f in features:
    name = f["school_name"]
    fd   = fesr_lookup.get(name, {})

    ccrpi_24   = fd.get("ccrpi_24")
    fesr_stars = fd.get("fesr_stars")
    ppe_avg    = fd.get("ppe_avg")
    ccrpi_avg  = fd.get("ccrpi_avg")

    acad_score = ccrpi_to_acad(ccrpi_24)
    fin_score  = fesr_to_fin(fesr_stars)
    risk_score = weighted_score(acad_score, fin_score)

    charter_end = int(f.get("charter_end", 0) or 0)
    years_to_renewal = charter_end - 2026 if charter_end else None  # current year = 2026

    row = {
        "school_name":       name,
        "authorizer":        f["authorizer"],
        "year_opened":       f["year_opened"],
        "grade_span":        f["grade_span"],
        "curriculum_type":   f["curriculum_type"],
        "location_type":     f["location_type"],
        "has_cmo":           f["has_cmo"],
        "cmo_name":          f["cmo_name"],
        "is_conversion":     f["is_conversion"],
        "charter_end":       charter_end if charter_end else "",
        "years_to_renewal":  years_to_renewal if years_to_renewal is not None else "",
        # CCRPI data
        "ccrpi_24":       round(ccrpi_24, 1) if ccrpi_24 is not None else "",
        "ccrpi_23":       round(fd.get("ccrpi_23") or 0, 1) if fd.get("ccrpi_23") else "",
        "ccrpi_avg":      round(ccrpi_avg, 1) if ccrpi_avg is not None else "",
        "ppe_avg":        ppe_avg if ppe_avg is not None else "",
        "fesr_stars":     fesr_stars if fesr_stars is not None else "",
        # Derived scores
        "acad_proxy":     acad_score if acad_score is not None else "",
        "fin_proxy":      fin_score  if fin_score  is not None else "",
        "risk_score":     round(risk_score, 1) if risk_score is not None else "",
        "ccrpi_desig":    ccrpi_desig(ccrpi_24),
    }
    output_rows.append(row)
    if not fd:
        no_fesr.append(name)

# ── Write output CSV ──────────────────────────────────────────────────────────
fieldnames = [
    "school_name", "authorizer", "year_opened", "grade_span",
    "curriculum_type", "location_type", "has_cmo", "cmo_name", "is_conversion",
    "charter_end", "years_to_renewal",
    "ccrpi_24", "ccrpi_23", "ccrpi_avg", "ppe_avg", "fesr_stars",
    "acad_proxy", "fin_proxy", "risk_score", "ccrpi_desig",
]
with open(OUTPUT_CSV, "w", newline="", encoding="utf-8") as f:
    writer = csv.DictWriter(f, fieldnames=fieldnames)
    writer.writeheader()
    writer.writerows(output_rows)

print(f"\nWrote {len(output_rows)} rows to {OUTPUT_CSV}")

# ── Print summary table ───────────────────────────────────────────────────────
scored = [r for r in output_rows if r["risk_score"] != ""]
scored_sorted = sorted(scored, key=lambda r: float(r["risk_score"]))

print()
print("=" * 95)
print(f"{'School':<48} {'Auth':<7} {'CCRPI':>6} {'FESR':>5} {'Acad':>5} {'Fin':>5} {'Risk':>6}")
print("=" * 95)
for r in scored_sorted:
    print(
        f"{r['school_name'][:48]:<48} {r['authorizer']:<7} "
        f"{str(r['ccrpi_24']):>6} {str(r['fesr_stars']):>5} "
        f"{str(r['acad_proxy']):>5} {str(r['fin_proxy']):>5} "
        f"{str(r['risk_score']):>6}"
    )

print()
print(f"Schools with FESR data: {len(scored)}/{len(output_rows)}")
if no_fesr:
    print(f"\nNo FESR match ({len(no_fesr)} schools):")
    for n in no_fesr:
        print(f"  - {n}")

if scored:
    risks = [float(r["risk_score"]) for r in scored]
    print(f"\nRisk score stats (n={len(risks)}): "
          f"mean={sum(risks)/len(risks):.1f}, "
          f"min={min(risks):.1f}, max={max(risks):.1f}")
