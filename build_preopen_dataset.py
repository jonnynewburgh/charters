"""
build_preopen_dataset.py
Pre-opening predictive model for SCSC charter school CPF performance.

Builds a school-level dataset combining:
  1. Manually coded pre-opening features (curriculum type, governance, location)
  2. CCD enrollment from Urban Institute Education Data Portal API
     (pulls all GA charter schools per year in one call, matches by name)
  3. CPF financial and academic scores from cpf_all_years.csv

Outputs:
  data/preopen_model.csv      — full joined dataset (one row per school)
  data/preopen_results.txt    — regression analysis output
"""

import csv
import json
import math
import os
import time
import urllib.parse
import urllib.request

DATA_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "data")
CPF_CSV  = os.path.join(DATA_DIR, "cpf_all_years.csv")

DESIG_SCORE = {
    "Exceeds": 100, "Meets": 75, "Approaches": 50,
    "Varied": 40, "DNM": 0,
}

# ── Pre-opening school feature coding ────────────────────────────────────────
# Tuple: (school_name, opening_year, is_replication, has_cmo, is_virtual,
#         curriculum_type, grade_span, location_type, target_pop)
#
# opening_year = first year of operation (fall of that calendar year).
# Sources: SCSC directory, press releases 2020-2025, school websites.
#
# curriculum_type: classical | STEM | arts | project_based | language |
#                  montessori | virtual | career | general
# grade_span: ES (K-5/6) | ESMS (K-8) | MSHS (6-12) | K12
# location_type: urban | suburban | rural | statewide
# target_pop: general | boys | girls | refugee

SCHOOL_FEATURES = [
    ("Academy for Classical Education",              2014, 0, 0, 0, "classical",    "ESMS", "suburban", "general"),
    ("Amana Academy West Atlanta",                   2022, 1, 0, 0, "project_based","ESMS", "urban",    "general"),
    ("Atlanta Heights Charter School",               2012, 0, 0, 0, "general",      "K12",  "urban",    "general"),
    ("Atlanta SMART Academy",                        2019, 0, 0, 0, "STEM",         "ESMS", "urban",    "general"),
    ("Atlanta Unbound Academy",                      2019, 0, 0, 1, "general",      "MSHS", "urban",    "general"),
    ("Baconton Community Charter School",            2000, 0, 0, 0, "general",      "K12",  "rural",    "general"),
    ("BIA Charter School",                           2017, 0, 0, 0, "project_based","ESMS", "suburban", "general"),
    ("Cherokee Charter Academy",                     2011, 0, 0, 0, "classical",    "ESMS", "suburban", "general"),
    ("Cirrus Academy Charter School",                2016, 0, 0, 0, "STEM",         "ESMS", "suburban", "general"),
    ("Coweta Charter Academy",                       2010, 0, 0, 0, "general",      "ESMS", "suburban", "general"),
    ("DeKalb Brilliance Academy",                    2022, 0, 0, 0, "project_based","ESMS", "urban",    "general"),
    ("DELTA STEAM Academy",                          2019, 0, 0, 0, "STEM",         "ESMS", "urban",    "general"),
    ("Destinations Career Academy of Georgia",       2023, 0, 1, 1, "career",       "MSHS", "statewide","general"),
    ("DuBois Integrity Academy",                     2016, 0, 0, 0, "general",      "ESMS", "urban",    "general"),
    ("Ethos Classical Charter School",               2019, 0, 0, 0, "classical",    "ESMS", "suburban", "general"),
    ("Fulton Leadership Academy",                    2010, 0, 0, 0, "general",      "MSHS", "urban",    "general"),
    ("Furlow Charter School",                        2016, 0, 0, 0, "general",      "K12",  "rural",    "general"),
    ("Genesis Innovation Academy for Boys",          2017, 0, 0, 0, "STEM",         "MSHS", "urban",    "boys"),
    ("Genesis Innovation Academy for Girls",         2017, 0, 0, 0, "STEM",         "MSHS", "urban",    "girls"),
    ("Georgia Connections Academy",                  2011, 0, 1, 1, "virtual",      "K12",  "statewide","general"),
    ("Georgia Cyber Academy",                        2014, 0, 1, 1, "virtual",      "K12",  "statewide","general"),
    ("Georgia Fugees Academy",                       2019, 0, 0, 0, "project_based","MSHS", "urban",    "refugee"),
    ("Georgia School for Innovation and the Classics", 2016, 0, 0, 0, "STEM",       "K12",  "urban",    "general"),
    ("International Academy of Smyrna",              2011, 0, 0, 0, "language",     "ESMS", "suburban", "general"),
    ("International Charter Academy of Georgia",     2018, 0, 0, 0, "language",     "ESMS", "suburban", "general"),
    ("International Charter School of Atlanta",      2016, 0, 0, 0, "language",     "ESMS", "urban",    "general"),
    ("Ivy Prep Academy at Kirkwood",                 2016, 1, 0, 0, "general",      "ESMS", "urban",    "girls"),
    ("Liberation Academy",                           2023, 0, 0, 0, "project_based","ESMS", "urban",    "general"),
    ("Liberty Tech Charter School",                  2016, 0, 0, 0, "STEM",         "MSHS", "suburban", "general"),
    ("Miles Ahead Charter School",                   2023, 0, 0, 0, "general",      "ESMS", "urban",    "general"),
    ("Northwest Classical Academy",                  2021, 0, 0, 0, "classical",    "ESMS", "suburban", "general"),
    ("Odyssey Charter School",                       2017, 0, 0, 0, "arts",         "ESMS", "suburban", "general"),
    ("Pataula Charter Academy",                      2010, 0, 0, 0, "general",      "K12",  "rural",    "general"),
    ("PEACE Academy Charter",                        2023, 0, 0, 0, "project_based","ESMS", "urban",    "general"),
    ("Resurgence Hall Charter School",               2017, 0, 0, 0, "STEM",         "ESMS", "urban",    "general"),
    ("Resurgence Hall Middle Academy",               2022, 1, 0, 0, "STEM",         "ESMS", "urban",    "general"),
    ("RISE Preparatory Charter School",              2023, 0, 0, 0, "general",      "ESMS", "urban",    "general"),
    ("SAIL School for Arts-Infused Learning",        2017, 0, 0, 0, "arts",         "ESMS", "suburban", "general"),
    ("Sankofa Montessori",                           2023, 0, 0, 0, "montessori",   "ES",   "urban",    "general"),
    ("Scintilla Charter Academy",                    2016, 0, 0, 0, "general",      "ESMS", "rural",    "general"),
    ("SLAM Academy of Atlanta",                      2018, 0, 0, 0, "arts",         "MSHS", "urban",    "general"),
    ("Southwest Georgia STEM",                       2016, 0, 0, 0, "STEM",         "ESMS", "rural",    "general"),
    ("Spring Creek Charter Academy",                 2019, 0, 0, 0, "general",      "ESMS", "rural",    "general"),
    ("Statesboro STEAM Academy",                     2016, 0, 0, 0, "STEM",         "ESMS", "rural",    "general"),
    ("The Anchor School",                            2023, 0, 0, 1, "virtual",      "MSHS", "statewide","general"),
    ("Utopian Academy for the Arts Charter School",  2014, 0, 0, 0, "arts",         "ESMS", "suburban", "general"),
    ("Utopian Academy for the Arts Trilith",         2023, 1, 0, 0, "arts",         "ESMS", "suburban", "general"),
    ("Yi Hwang Academy of Language Excellence",      2019, 0, 0, 0, "language",     "ESMS", "suburban", "general"),
    ("Zest Preparatory Academy Charter School",      2023, 0, 0, 0, "general",      "ESMS", "urban",    "general"),
]

# NCES name → SCSC name overrides (for matching)
NCES_TO_SCSC = {
    "brookhaven innovation academy":                  "BIA Charter School",
    "d.e.l.t.a. steam academy":                       "DELTA STEAM Academy",
    "delta steam academy":                            "DELTA STEAM Academy",
    "sail charter academy - school for arts-infused learning": "SAIL School for Arts-Infused Learning",
    "sail charter academy school for arts-infused learning":   "SAIL School for Arts-Infused Learning",
    "cirrus charter academy":                         "Cirrus Academy Charter School",
    "liberty tech charter academy":                   "Liberty Tech Charter School",
    "southwest georgia s.t.e.m. charter academy":     "Southwest Georgia STEM",
    "southwest georgia stem charter academy":         "Southwest Georgia STEM",
    "georgia fugees academy charter school":          "Georgia Fugees Academy",
    "destination career academy of georgia":          "Destinations Career Academy of Georgia",
    "destinations career academy of georgia":         "Destinations Career Academy of Georgia",
    "dubois integrity academy":                       "DuBois Integrity Academy",
    "ivy preparatory academy- inc":                   "Ivy Prep Academy at Kirkwood",
    "ivy prep academy at kirkwood":                   "Ivy Prep Academy at Kirkwood",
    "academy for classical education":                "Academy for Classical Education",
}


# ── CCD enrollment via Urban Institute Education Data Portal ─────────────────

BASE_URL = "https://educationdata.urban.org/api/v1"


def pull_ga_charters_year(year):
    """Pull all GA charter schools for a given CCD year.
    Returns dict {ncessch: {name, enrollment}} for all GA charters.
    year = CCD fiscal year (2022 = school year 2022-23)."""
    results = {}
    url = f"{BASE_URL}/schools/ccd/directory/{year}/"
    params = urllib.parse.urlencode({
        "fips": 13,          # Georgia state FIPS
        "charter": 1,
        "per_page": 250,
    })
    full_url = f"{url}?{params}"
    try:
        req = urllib.request.Request(
            full_url,
            headers={"User-Agent": "Mozilla/5.0 (research use)"}
        )
        with urllib.request.urlopen(req, timeout=45) as resp:
            data = json.loads(resp.read())
        for r in data.get("results", []):
            ncessch = r.get("ncessch")
            if ncessch:
                results[ncessch] = {
                    "name": r.get("school_name", ""),
                    "enrollment": r.get("enrollment"),
                }
    except Exception as e:
        print(f"    CCD {year}: {e}")
    return results


def build_name_index(year_data):
    """Build {normalized_name: ncessch} from year_data."""
    idx = {}
    for ncessch, info in year_data.items():
        norm = info["name"].lower().strip()
        idx[norm] = ncessch
        # Also index without common suffixes
        for sfx in [" charter school", " charter academy", " charter", " academy"]:
            if norm.endswith(sfx):
                idx[norm[:-len(sfx)].strip()] = ncessch
    return idx


def match_school(scsc_name, name_index):
    """Find ncessch for an SCSC school name. Returns ncessch or None."""
    norm = scsc_name.lower().strip()

    # Direct lookup
    if norm in name_index:
        return name_index[norm]

    # NCES alias override
    if norm in NCES_TO_SCSC:
        target = NCES_TO_SCSC[norm].lower()
        if target in name_index:
            return name_index[target]

    # Check if any NCES alias maps to this SCSC name
    for nces_name, scsc_mapped in NCES_TO_SCSC.items():
        if scsc_mapped.lower() == norm and nces_name in name_index:
            return name_index[nces_name]

    # Word-overlap fallback: need ≥60% of SCSC name words to match
    scsc_words = set(w for w in norm.split() if len(w) > 2
                     and w not in {"the", "for", "and", "of", "at", "in", "a"})
    best_ncessch, best_score = None, 0
    for nces_norm, ncessch in name_index.items():
        nces_words = set(w for w in nces_norm.split() if len(w) > 2)
        if not scsc_words:
            continue
        overlap = len(scsc_words & nces_words) / len(scsc_words)
        if overlap > best_score and overlap >= 0.6:
            best_score = overlap
            best_ncessch = ncessch
    return best_ncessch


# ── CPF data loader ───────────────────────────────────────────────────────────

def load_cpf():
    by_school = {}
    with open(CPF_CSV, newline="", encoding="utf-8") as f:
        for row in csv.DictReader(f):
            by_school.setdefault(row["school_name"], []).append(row)
    return by_school


def fin_score(row):
    try:
        v1 = float(row["fin_ind1"]) if row.get("fin_ind1") else None
        v2 = float(row["fin_ind2"]) if row.get("fin_ind2") else None
        if v1 is not None and v2 is not None:
            return (v1 + v2) / 2
        return v1 or v2
    except (ValueError, TypeError):
        return None


def acad_score(row):
    return DESIG_SCORE.get(row.get("academic", ""), None)


def ops_score_val(row):
    try:
        return float(row["ops_score"]) if row.get("ops_score") else None
    except (ValueError, TypeError):
        return None


# ── Build dataset ─────────────────────────────────────────────────────────────

print("Loading CPF data...")
cpf = load_cpf()

# Pull CCD data for years 2010-2024 (one API call per year)
# 2024 = fall 2024 enrollment (Year 1 for schools opening in 2024)
print("Pulling CCD enrollment data (one call per year)...")
ccd_by_year = {}
for yr in range(2010, 2025):
    print(f"  CCD {yr}...", end=" ", flush=True)
    data = pull_ga_charters_year(yr)
    ccd_by_year[yr] = data
    print(f"{len(data)} schools", flush=True)
    time.sleep(0.5)

print(f"\nBuilding school-level dataset...")

FIELDS = [
    "school_name", "opening_year",
    "is_replication", "has_cmo", "is_virtual",
    "curriculum_type", "grade_span", "location_type", "target_pop",
    "enroll_yr1", "enroll_yr2", "enroll_yr3", "enroll_yr4",
    "enroll_growth_yr1_yr3",
    "n_cpf_years",
    "mean_fin_score", "mean_acad_score", "mean_ops_score",
    "fin_yr1", "fin_yr2", "fin_yr3", "fin_yr4",
    "acad_yr1", "acad_yr2", "acad_yr3", "acad_yr4",
    "ops_yr1", "ops_yr2", "ops_yr3", "ops_yr4",
    "years_open_at_2324",
    "ncessch",
]

dataset = []
unmatched_enroll = []

for row_tuple in SCHOOL_FEATURES:
    (name, open_yr, repl, cmo, virt,
     curr, span, loc, pop) = row_tuple

    rec = {
        "school_name": name, "opening_year": open_yr,
        "is_replication": repl, "has_cmo": cmo, "is_virtual": virt,
        "curriculum_type": curr, "grade_span": span,
        "location_type": loc, "target_pop": pop,
    }

    # ── Enrollment ──────────────────────────────────────────────────────────
    # Find NCES ID using the most recent year this school would appear
    ref_year = min(open_yr, 2023) if open_yr >= 2010 else 2010
    name_idx = build_name_index(ccd_by_year.get(ref_year, {}))
    ncessch  = match_school(name, name_idx)

    # Try adjacent years if not found in ref year
    if not ncessch:
        for try_yr in range(2022, 2009, -1):
            name_idx = build_name_index(ccd_by_year.get(try_yr, {}))
            ncessch  = match_school(name, name_idx)
            if ncessch:
                break

    rec["ncessch"] = ncessch
    if not ncessch:
        unmatched_enroll.append(name)

    def get_enroll(ccd_yr):
        if not ncessch:
            return None
        yr_data = ccd_by_year.get(ccd_yr, {})
        info = yr_data.get(ncessch, {})
        enroll = info.get("enrollment")
        return int(enroll) if enroll is not None and str(enroll).lstrip('-').isdigit() and int(enroll) > 0 else None

    e1 = get_enroll(open_yr)          # Year 1
    e2 = get_enroll(open_yr + 1)      # Year 2
    e3 = get_enroll(open_yr + 2)      # Year 3
    e4 = get_enroll(open_yr + 3)      # Year 4

    rec["enroll_yr1"] = e1
    rec["enroll_yr2"] = e2
    rec["enroll_yr3"] = e3
    rec["enroll_yr4"] = e4
    rec["enroll_growth_yr1_yr3"] = (
        round(e3 / e1, 3) if (e1 and e3 and e1 > 0) else None
    )

    # ── CPF outcomes ─────────────────────────────────────────────────────────
    school_cpf = sorted(cpf.get(name, []), key=lambda r: r["school_year"])

    # Map CPF year to year-relative-to-opening
    # CPF "2020-21" → start year 2020 → years_open = 2020 - open_yr + 1
    cpf_by_rel = {}
    for cr in school_cpf:
        ccd_yr = int(cr["school_year"].split("-")[0])
        rel = ccd_yr - open_yr + 1
        cpf_by_rel[rel] = cr

    fins, acads, opss = [], [], []
    for cr in school_cpf:
        f = fin_score(cr)
        a = acad_score(cr)
        o = ops_score_val(cr)
        if f is not None: fins.append(f)
        if a is not None: acads.append(a)
        if o is not None: opss.append(o)

    def getrel(rel, fn):
        cr = cpf_by_rel.get(rel)
        return round(fn(cr), 1) if cr and fn(cr) is not None else None

    rec["n_cpf_years"]    = len(school_cpf)
    rec["mean_fin_score"] = round(sum(fins)  / len(fins),  1) if fins  else None
    rec["mean_acad_score"]= round(sum(acads) / len(acads), 1) if acads else None
    rec["mean_ops_score"] = round(sum(opss)  / len(opss),  1) if opss  else None

    for rel, lbl in [(1,"yr1"),(2,"yr2"),(3,"yr3"),(4,"yr4")]:
        rec[f"fin_{lbl}"]  = getrel(rel, fin_score)
        rec[f"acad_{lbl}"] = getrel(rel, acad_score)
        rec[f"ops_{lbl}"]  = getrel(rel, ops_score_val)

    rec["years_open_at_2324"] = 2025 - open_yr   # field name kept for CSV backward-compat; value = years open as of 2024-25
    dataset.append(rec)

# ── Save CSV ──────────────────────────────────────────────────────────────────
out_csv = os.path.join(DATA_DIR, "preopen_model.csv")
with open(out_csv, "w", newline="", encoding="utf-8") as f:
    writer = csv.DictWriter(f, fieldnames=FIELDS)
    writer.writeheader()
    writer.writerows(dataset)
print(f"\nDataset saved: {out_csv}  ({len(dataset)} schools)")
if unmatched_enroll:
    print(f"No CCD enrollment match: {', '.join(unmatched_enroll)}")


# ── Regression + descriptive analysis ────────────────────────────────────────

try:
    import math
    import pandas as pd
    import statsmodels.api as sm

    df = pd.DataFrame(dataset)

    lines = []

    # ── Descriptive: mean fin score by category ───────────────────────────
    lines.append("=" * 72)
    lines.append("SCSC PRE-OPENING MODEL — Descriptive Results")
    lines.append(f"Dataset: {len(df)} schools  |  CPF modern era 2020-21 to 2024-25")
    lines.append("=" * 72)

    for col, label in [
        ("curriculum_type", "MEAN FINANCIAL SCORE BY CURRICULUM TYPE"),
        ("location_type",   "MEAN FINANCIAL SCORE BY LOCATION"),
        ("grade_span",      "MEAN FINANCIAL SCORE BY GRADE SPAN"),
    ]:
        lines.append(f"\n{label}")
        lines.append("-" * 50)
        grp = df[df["mean_fin_score"].notna()].groupby(col)["mean_fin_score"]
        for cat, vals in sorted(grp, key=lambda x: -x[1].mean()):
            lines.append(f"  {cat:<20}  n={len(vals):>2}  mean={vals.mean():>5.1f}  "
                         f"range=[{vals.min():.0f}-{vals.max():.0f}]")

    lines.append("\nMEAN FINANCIAL SCORE: replication vs. independent")
    lines.append("-" * 50)
    for flag, label in [(1,"Replication"),(0,"Independent")]:
        vals = df[df["is_replication"]==flag]["mean_fin_score"].dropna()
        if len(vals):
            lines.append(f"  {label:<16}  n={len(vals):>2}  mean={vals.mean():>5.1f}  "
                         f"range=[{vals.min():.0f}-{vals.max():.0f}]")

    lines.append("\nMEAN FINANCIAL SCORE: CMO-managed vs. independent")
    lines.append("-" * 50)
    for flag, label in [(1,"CMO-managed"),(0,"Independent")]:
        vals = df[df["has_cmo"]==flag]["mean_fin_score"].dropna()
        if len(vals):
            lines.append(f"  {label:<16}  n={len(vals):>2}  mean={vals.mean():>5.1f}  "
                         f"range=[{vals.min():.0f}-{vals.max():.0f}]")

    # ── Enrollment analysis ───────────────────────────────────────────────
    df_enr = df[df["enroll_yr1"].notna() & df["enroll_yr3"].notna()].copy()
    lines.append(f"\n{'='*72}")
    lines.append(f"ENROLLMENT ANALYSIS  (schools with Year 1 and Year 3 data, n={len(df_enr)})")
    lines.append("=" * 72)
    if len(df_enr) > 0:
        df_enr["growth"] = df_enr["enroll_yr3"] / df_enr["enroll_yr1"]
        lines.append(f"  Median Year 1 enrollment:  {df_enr['enroll_yr1'].median():.0f}")
        lines.append(f"  Median Year 3 enrollment:  {df_enr['enroll_yr3'].median():.0f}")
        lines.append(f"  Median growth Yr1->Yr3:    {df_enr['growth'].median():.2f}x")
        lines.append(f"\n  {'School':<46} {'Yr1':>5} {'Yr3':>5} {'x':>6}")
        lines.append("  " + "-" * 62)
        for _, r in df_enr.sort_values("growth").iterrows():
            lines.append(f"  {r['school_name'][:46]:<46} {int(r['enroll_yr1']):>5} "
                         f"{int(r['enroll_yr3']):>5} {r['growth']:>6.2f}x")

    # ── Enrollment growth by grade span ──────────────────────────────────
    STATEWIDE_LOCS = {"statewide"}
    df_span = df_enr[~df_enr["location_type"].isin(STATEWIDE_LOCS)].copy()
    df_span["growth"] = df_span["enroll_yr3"] / df_span["enroll_yr1"]

    lines.append(f"\nENROLLMENT GROWTH BY GRADE SPAN (excl. statewide; n={len(df_span)})")
    lines.append("-" * 50)
    esms_med = None
    for span in ["ESMS", "K12", "MSHS", "ES"]:
        grp = df_span[df_span["grade_span"] == span]["growth"]
        if len(grp) == 0:
            continue
        med = grp.median()
        mn  = grp.mean()
        if span == "ESMS":
            esms_med = med
        ratio_str = f"  ratio vs K-8={med/esms_med:.3f}" if esms_med and span != "ESMS" else ""
        lines.append(f"  {span:<6}  n={len(grp):>2}  median={med:.3f}  mean={mn:.3f}{ratio_str}")

    if esms_med:
        lines.append(f"  → build_applicant_tab.py SPAN_GROWTH_MULT values to use:")
        for span, label in [("K12","K-12"), ("MSHS","6-12"), ("ES","K-5/6")]:
            grp = df_span[df_span["grade_span"] == span]["growth"]
            if len(grp) >= 2:
                ratio = round(grp.median() / esms_med, 2)
                lines.append(f"       \"{label}\": {ratio}   (n={len(grp)}, median={grp.median():.3f})")
            else:
                lines.append(f"       \"{label}\": n<2 — keep existing value")

    # ── OLS regression ────────────────────────────────────────────────────
    df_reg = df[df["mean_fin_score"].notna()].copy()
    lines.append(f"\n{'='*72}")
    lines.append(f"OLS REGRESSION — Outcome: Mean CPF Financial Score (0-100)")
    lines.append(f"Sample: {len(df_reg)} schools with financial score data")
    lines.append("=" * 72)

    df_reg["log_years_open"] = df_reg["years_open_at_2324"].apply(
        lambda x: math.log(max(x, 1))
    )

    CURR_CATS = ["STEM", "classical", "arts", "project_based",
                 "language", "montessori", "virtual", "career"]
    LOC_CATS  = ["urban", "rural", "statewide"]

    for cat in CURR_CATS:
        df_reg[f"curr_{cat}"] = (df_reg["curriculum_type"] == cat).astype(int)
    for cat in LOC_CATS:
        df_reg[f"loc_{cat}"] = (df_reg["location_type"] == cat).astype(int)

    x_cols = (
        ["is_replication", "has_cmo", "is_virtual", "log_years_open"]
        + [f"curr_{c}" for c in CURR_CATS]
        + [f"loc_{c}" for c in LOC_CATS]
    )
    x_cols = [c for c in x_cols if df_reg[c].std() > 0]

    X = sm.add_constant(df_reg[x_cols])
    y = df_reg["mean_fin_score"]
    model = sm.OLS(y, X).fit()

    lines.append(f"R² = {model.rsquared:.3f}  |  Adj R² = {model.rsquared_adj:.3f}  |  "
                 f"F({int(model.df_model)},{int(model.df_resid)})={model.fvalue:.2f}  "
                 f"p={model.f_pvalue:.3f}")
    lines.append(f"\n  {'Variable':<28} {'Coef':>8} {'SE':>8} {'t':>7} {'p':>7}")
    lines.append("  " + "-" * 60)
    for var in model.params.index:
        coef  = model.params[var]
        se    = model.bse[var]
        tval  = model.tvalues[var]
        pval  = model.pvalues[var]
        sig   = "***" if pval<0.01 else "**" if pval<0.05 else "*" if pval<0.10 else ""
        lines.append(f"  {var:<28} {coef:>8.2f} {se:>8.2f} {tval:>7.2f} {pval:>7.3f} {sig}")
    lines.append(f"\n  Reference categories: curriculum=general, location=suburban")
    lines.append(f"  * p<0.10  ** p<0.05  *** p<0.01")
    lines.append(f"  Note: small sample (n={len(df_reg)}) — treat coefficients as directional")

    # ── Per-school table ──────────────────────────────────────────────────
    lines.append(f"\n{'='*72}")
    lines.append("PER-SCHOOL SUMMARY")
    lines.append("=" * 72)
    lines.append(f"  {'School':<46} {'Open':>4} {'Repl':>4} {'CMO':>3} {'Yr1 Enr':>8} "
                 f"{'Mean Fin':>8} {'Mean Acad':>9}")
    lines.append("  " + "-" * 84)
    for _, r in df.sort_values("mean_fin_score", ascending=False, na_position="last").iterrows():
        e1 = f"{int(r['enroll_yr1']):>8}" if pd.notna(r["enroll_yr1"]) else "       -"
        mf = f"{r['mean_fin_score']:>8.1f}" if pd.notna(r["mean_fin_score"]) else "       -"
        ma = f"{r['mean_acad_score']:>9.1f}" if pd.notna(r["mean_acad_score"]) else "        -"
        lines.append(f"  {r['school_name'][:46]:<46} {int(r['opening_year']):>4} "
                     f"{int(r['is_replication']):>4} {int(r['has_cmo']):>3} {e1} {mf} {ma}")

    output = "\n".join(lines)

    results_path = os.path.join(DATA_DIR, "preopen_results.txt")
    with open(results_path, "w", encoding="utf-8") as f:
        f.write(output)
    print(f"Results saved: {results_path}")

    print("\n" + output.encode("ascii", errors="replace").decode("ascii"))

except Exception as e:
    import traceback
    print(f"\nAnalysis error: {e}")
    traceback.print_exc()
