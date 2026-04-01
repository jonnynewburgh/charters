"""
parse_renewal_pdfs.py
Parses SCSC renewal recommendation PDFs (FY23-FY26) to extract:
  - School name
  - Total enrollment (October of renewal year)
  - CPF academic, financial, operational scores by year

FY22: narrative-only, skipped.
FY23: uses "Academics/Finances/Operations" row labels, text-only designations.
FY24-FY26: uses "ACA/FIN/OPS" row labels, mixed numeric+text values.

Outputs:
  data/renewal_cpf.csv    — all CPF records extracted (de-duplicated against cpf_all_years.csv)
  data/renewal_enroll.csv — enrollment snapshot per school per renewal year
"""

import csv
import os
import re
import pdfplumber

DATA_DIR    = os.path.join(os.path.dirname(os.path.abspath(__file__)), "data")
CPF_CSV     = os.path.join(DATA_DIR, "cpf_all_years.csv")
OUT_CPF     = os.path.join(DATA_DIR, "renewal_cpf.csv")
OUT_ENROLL  = os.path.join(DATA_DIR, "renewal_enroll.csv")

PDF_FILES = {
    "fy23": (os.path.join(DATA_DIR, "renewal_pdfs", "fy23.pdf"), 2023),
    "fy24": (os.path.join(DATA_DIR, "renewal_pdfs", "fy24.pdf"), 2024),
    "fy25": (os.path.join(DATA_DIR, "renewal_pdfs", "fy25.pdf"), 2025),
    "fy26": (os.path.join(DATA_DIR, "renewal_pdfs", "fy26.pdf"), 2026),
}

# ── CPF designation → numeric score (for text-only rows like FY23 Academics) ─
DESIG_SCORE = {
    "Exceeds": 100, "Meets": 75, "Approaches": 50, "Varied": 40,
    "DNM": 0, "App": 50,  # "App" = Approaches in FY23 shorthand
    "Does Not Meet": 0, "Does Not meet": 0,
}

def parse_desig(val):
    """Return (designation_text, numeric_score) from a raw cell value."""
    if not val or val.strip() in {"", "NA", "-Year 6 of Term-", "Current\nSchool Year", "Current School Year"}:
        return None, None
    val = val.strip()
    # Slash-separated: "80/60" = two financial indicators; return avg
    if re.match(r'^\d+/\d+$', val):
        parts = [int(x) for x in val.split("/")]
        return None, sum(parts) / len(parts)
    # Pure numeric
    if re.match(r'^\d+(\.\d+)?$', val):
        return None, float(val)
    # Text designation
    for key in DESIG_SCORE:
        if val.lower().startswith(key.lower()):
            return val, DESIG_SCORE[key]
    # Partial match
    for key, score in DESIG_SCORE.items():
        if key.lower() in val.lower():
            return val, score
    return val, None


def clean_school_name(name):
    """Normalise school name extracted from PDF."""
    # Remove trailing slashes, extra whitespace
    name = re.sub(r'\s*/\s*$', '', name.strip())
    return name.strip()


def extract_page_fy23(text):
    """
    Parse one school page from FY23 PDF.
    Returns dict or None.
    FY23 uses: Academics / Finances / Operations row labels (text-only).
    Year columns: e.g. 2017-2018  2018-2019 ...
    """
    lines = [l.strip() for l in text.splitlines() if l.strip()]
    school = None
    enrollment = None
    year_opened = None

    for i, line in enumerate(lines):
        if re.match(r'^[A-Z][A-Z\s]+[A-Z]$', line) and len(line) > 5:
            school = line.title()
        m = re.search(r'Total Enrollment\s+(\d+)', line, re.IGNORECASE)
        if m:
            enrollment = int(m.group(1))
        m = re.search(r'Year Opened\s+([\d]{4}-[\d]{4})', line, re.IGNORECASE)
        if m:
            year_opened = m.group(1)

    if not school:
        return None

    # Find year columns line (e.g. "2017-2018  2018-2019  2019-2020 ...")
    year_cols = []
    year_col_idx = None
    year_pattern = re.compile(r'(\d{4}-\d{4})')
    for i, line in enumerate(lines):
        matches = year_pattern.findall(line)
        if len(matches) >= 2:
            year_cols = matches
            year_col_idx = i
            break

    if not year_cols:
        return {"school_name": school, "enrollment": enrollment,
                "year_opened": year_opened, "cpf_rows": []}

    # Parse Academics / Finances / Operations rows
    section_map = {}
    if year_col_idx is not None:
        for line in lines[year_col_idx + 1:]:
            tl = line.lower()
            if tl.startswith("academic"):
                section_map["academic"] = line
            elif tl.startswith("financ"):
                section_map["finance"] = line
            elif tl.startswith("operation"):
                section_map["ops"] = line
            # Stop at next section header
            if len(section_map) == 3:
                break

    cpf_rows = []
    for section_key, row_line in section_map.items():
        # Strip the label word then split remainder
        row_line = re.sub(r'^(academics?|finances?|operations?)\s*', '', row_line, flags=re.IGNORECASE).strip()
        # Split on 2+ spaces or tab
        vals = re.split(r'\s{2,}|\t', row_line)
        vals = [v.strip() for v in vals if v.strip()]
        for i, yr in enumerate(year_cols):
            val = vals[i] if i < len(vals) else None
            desig, score = parse_desig(val) if val else (None, None)
            cpf_rows.append({
                "school_year": yr[:4] + "-" + yr[7:9],  # "2020-2021" → "2020-21"
                "section": section_key,
                "raw_val": val,
                "designation": desig,
                "score": score,
            })

    return {
        "school_name": school,
        "enrollment": enrollment,
        "year_opened": year_opened,
        "cpf_rows": cpf_rows,
    }


def extract_page_fy24plus(text, fy_year):
    """
    Parse one school page from FY24, FY25, or FY26 PDF.
    Uses ACA / FIN / OPS row labels.
    Year columns: e.g. 2021-2022  2022-2023  2023-2024  2024-2025
    """
    lines = [l.strip() for l in text.splitlines() if l.strip()]
    school = None
    enrollment = None
    year_opened = None

    for i, line in enumerate(lines):
        # School name: first non-empty line, mixed or upper case, no colons
        if school is None and len(line) > 5 and ":" not in line and not line.startswith("State Charter"):
            # Skip known non-name lines
            if not re.match(r'^(Attendance|Grade Level|Total|Year Opened|Historical|Section|SCSC|Staff|Action)', line, re.IGNORECASE):
                school = clean_school_name(line)
        m = re.search(r'Total Enrollment\s+(\d[\d,]*)', line, re.IGNORECASE)
        if m:
            enrollment = int(m.group(1).replace(",", ""))
        m = re.search(r'Year Opened\s+([\d]{4}-[\d]{4})', line, re.IGNORECASE)
        if m:
            year_opened = m.group(1)

    if not school:
        return None

    # Find the track record table header line
    year_pattern = re.compile(r'(\d{4}-\d{4})')
    year_cols = []
    header_idx = None
    for i, line in enumerate(lines):
        matches = year_pattern.findall(line)
        if len(matches) >= 2:
            year_cols = matches
            header_idx = i
            break

    if not year_cols:
        return {"school_name": school, "enrollment": enrollment,
                "year_opened": year_opened, "cpf_rows": []}

    # ACA / FIN / OPS rows follow the header
    section_map = {}
    for line in lines[header_idx + 1:]:
        tl = line.upper()
        if tl.startswith("ACA"):
            section_map["academic"] = re.sub(r'^ACA\s*', '', line, flags=re.IGNORECASE).strip()
        elif tl.startswith("FIN"):
            section_map["finance"] = re.sub(r'^FIN\s*', '', line, flags=re.IGNORECASE).strip()
        elif tl.startswith("OPS"):
            section_map["ops"] = re.sub(r'^OPS\s*', '', line, flags=re.IGNORECASE).strip()
        if len(section_map) == 3:
            break

    cpf_rows = []
    for section_key, row_line in section_map.items():
        # Split on whitespace — values are like "Meets", "80", "DNM", "80/60", "NA"
        vals = row_line.split()
        # Filter out stray words that look like labels
        vals = [v for v in vals if not v.lower() in {"section", "na-current"}]
        for i, yr in enumerate(year_cols):
            val = vals[i] if i < len(vals) else None
            # Skip "Current School Year" placeholder
            if val and val.upper() in {"CURRENT", "SCHOOL", "YEAR", "NA"}:
                val = None
            desig, score = parse_desig(val) if val else (None, None)
            cpf_rows.append({
                "school_year": yr[:4] + "-" + yr[7:9],
                "section": section_key,
                "raw_val": val,
                "designation": desig,
                "score": score,
            })

    return {
        "school_name": school,
        "enrollment": enrollment,
        "year_opened": year_opened,
        "cpf_rows": cpf_rows,
    }


# ── Parse all PDFs ─────────────────────────────────────────────────────────────
print("Parsing renewal PDFs...")
all_schools = []   # [{school_name, enrollment, year_opened, fy_year, cpf_rows}]

for label, (path, fy_year) in sorted(PDF_FILES.items()):
    if not os.path.exists(path):
        print(f"  {label}: not found, skipping")
        continue

    with pdfplumber.open(path) as pdf:
        print(f"  {label}: {len(pdf.pages)} pages")
        for page in pdf.pages:
            text = page.extract_text() or ""
            # Skip cover pages and index pages
            if len(text) < 200:
                continue
            if "Staff Recommendations" in text and "Renewal Cycle" in text and len(text) < 500:
                continue

            if fy_year == 2023:
                result = extract_page_fy23(text)
            else:
                result = extract_page_fy24plus(text, fy_year)

            if result and result.get("school_name"):
                result["fy_year"] = fy_year
                all_schools.append(result)

print(f"\nExtracted {len(all_schools)} school-pages")


# ── Load existing CPF data ────────────────────────────────────────────────────
existing_keys = set()
existing_rows = list(csv.DictReader(open(CPF_CSV, encoding="utf-8")))
for r in existing_rows:
    existing_keys.add((r["school_name"].lower(), r["school_year"]))

print(f"Existing CPF keys: {len(existing_keys)}")


# ── Build output records ───────────────────────────────────────────────────────
new_cpf_rows = []
enroll_rows  = []
seen_cpf     = set()
seen_enroll  = set()

# School name normalisation aliases (renewal PDF name → canonical cpf_all_years name)
NAME_ALIAS = {
    "Genesis Innovation Academy For Boys":   "Genesis Innovation Academy for Boys",
    "Genesis Innovation Academy For Girls":  "Genesis Innovation Academy for Girls",
    "D.E.L.T.A Steam Academy":               "DELTA STEAM Academy",
    "Delta Steam Academy":                   "DELTA STEAM Academy",
    "D.E.L.T.A. Steam Academy":              "DELTA STEAM Academy",
    "Sail School For Arts-Infused Learning": "SAIL School for Arts-Infused Learning",
    "Brookhaven Innovation Academy":         "BIA Charter School",
    "Sail Charter Academy":                  "SAIL School for Arts-Infused Learning",
    "Liberty Tech Charter Academy":          "Liberty Tech Charter School",
    "Southwest Georgia S.T.E.M. Charter School": "Southwest Georgia STEM",
    "Southwest Georgia Stem Charter School": "Southwest Georgia STEM",
    "Georgia Fugees Academy Charter School": "Georgia Fugees Academy",
    "Destinations Career Academy Of Georgia": "Destinations Career Academy of Georgia",
    "Dubois Integrity Academy":              "DuBois Integrity Academy",
    "Ivy Preparatory Academy At Kirkwood":   "Ivy Prep Academy at Kirkwood",
}

# Build a lookup from cpf_all_years.csv school names for fuzzy matching
cpf_names = sorted(set(r["school_name"] for r in existing_rows))
cpf_names_lower = {n.lower(): n for n in cpf_names}

SKIP_NAMES = {"renewal eligibility standings", "staff recommendation", "state charter schools commission"}

def resolve_name(raw):
    """Return canonical CPF name for a raw renewal PDF name."""
    # Explicit alias first
    if raw in NAME_ALIAS:
        return NAME_ALIAS[raw]
    # Try title-cased version of all-caps names
    title = raw.title()
    if title in NAME_ALIAS:
        return NAME_ALIAS[title]
    # Exact match (case-insensitive) in CPF data
    lower = raw.lower()
    if lower in cpf_names_lower:
        return cpf_names_lower[lower]
    title_lower = title.lower()
    if title_lower in cpf_names_lower:
        return cpf_names_lower[title_lower]
    # Return title-cased version as best guess
    return title

for school in all_schools:
    raw_name = school["school_name"]
    if raw_name.lower() in SKIP_NAMES:
        continue
    canonical = resolve_name(raw_name)
    fy = school["fy_year"]

    # Enrollment record
    enroll_key = (canonical.lower(), fy)
    if school["enrollment"] and enroll_key not in seen_enroll:
        seen_enroll.add(enroll_key)
        enroll_rows.append({
            "school_name": canonical,
            "fy_year": fy,
            "oct_enrollment": school["enrollment"],
            "year_opened_scsc": school.get("year_opened", ""),
        })

    # CPF records — only new ones
    for cr in school.get("cpf_rows", []):
        sy = cr["school_year"]
        section = cr["section"]
        score   = cr["score"]
        if score is None:
            continue

        key = (canonical.lower(), sy, section)
        if key in seen_cpf:
            continue
        seen_cpf.add(key)

        # Check if already in cpf_all_years.csv (academic/finance checked by school+year)
        existing_key = (canonical.lower(), sy)
        in_existing = existing_key in existing_keys

        new_cpf_rows.append({
            "school_name":   canonical,
            "school_year":   sy,
            "section":       section,
            "raw_val":       cr.get("raw_val", ""),
            "designation":   cr.get("designation", ""),
            "score":         round(score, 1),
            "source_fy":     f"FY{str(fy)[2:]}",
            "already_in_cpf": "yes" if in_existing else "NO — NEW",
        })

# ── Save outputs ───────────────────────────────────────────────────────────────
with open(OUT_CPF, "w", newline="", encoding="utf-8") as f:
    w = csv.DictWriter(f, fieldnames=["school_name","school_year","section",
                                       "raw_val","designation","score",
                                       "source_fy","already_in_cpf"])
    w.writeheader()
    w.writerows(sorted(new_cpf_rows, key=lambda r: (r["school_name"], r["school_year"])))

with open(OUT_ENROLL, "w", newline="", encoding="utf-8") as f:
    w = csv.DictWriter(f, fieldnames=["school_name","fy_year","oct_enrollment","year_opened_scsc"])
    w.writeheader()
    w.writerows(sorted(enroll_rows, key=lambda r: (r["school_name"], r["fy_year"])))

print(f"\nSaved:")
print(f"  {OUT_CPF}  ({len(new_cpf_rows)} CPF records)")
print(f"  {OUT_ENROLL}  ({len(enroll_rows)} enrollment snapshots)")

# ── Summary ────────────────────────────────────────────────────────────────────
new_only = [r for r in new_cpf_rows if r["already_in_cpf"] == "NO — NEW"]
new_years = sorted(set(r["school_year"] for r in new_only))
print(f"\nNEW CPF records not in cpf_all_years.csv: {len(new_only)}")
print(f"New school-years: {new_years}")
if new_only:
    from collections import Counter
    by_school = Counter(r["school_name"] for r in new_only)
    print(f"Schools with new data:")
    for name, cnt in sorted(by_school.items()):
        yrs = sorted(set(r["school_year"] for r in new_only if r["school_name"] == name))
        print(f"  {name}: {cnt} records  {yrs}")

# Schools in enrollment data
print(f"\nEnrollment snapshots by FY year:")
from collections import Counter
by_fy = Counter(r["fy_year"] for r in enroll_rows)
for fy, cnt in sorted(by_fy.items()):
    print(f"  FY{str(fy)[2:]}: {cnt} schools")
