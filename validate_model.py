"""
validate_model.py
Compares final-year CPF scores of closed schools vs. active schools to check
whether the risk model correctly ranks schools heading toward closure lower.

Closed schools (outcome = 0):
  Modern era (in 2024-25 CPF):
    - RISE Preparatory Charter School     (closed ~2024-25)
    - Zest Preparatory Academy Charter School (closing 2025-26)
  Older era / pre-modern:
    - Harriet Tubman School of Science and Tech  (surrendered July 2021, in 2020-21 CPF)
    - Coastal Plains Education Charter High School
    - Mountain Education Charter High School
    - Foothills Education Charter High School
    - Graduation Achievement Charter High School (closed Sept 2018)
    - Ivy Preparatory Academy at Gwinnett (separate from Kirkwood location)

Active schools (outcome = 1): all others in 2024-25 CPF.

The script:
  1. Loads cpf_all_years.csv (modern records)
  2. Scores each school using the current model weights
  3. Computes mean score for closed vs. active groups
  4. Tests alternative weight combinations and ranks them by separation
  5. Prints a summary table
"""

import csv
import os
import itertools

DATA_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "data")
CSV_PATH = os.path.join(DATA_DIR, "cpf_all_years.csv")

# ── Outcome labels ──────────────────────────────────────────────────────────
CLOSED = {
    "RISE Preparatory Charter School",
    "Zest Preparatory Academy Charter School",
    "Harriet Tubman School of Science and Tech",   # may appear as variant
    "Coastal Plains Education Charter High School",
    "Mountain Education Charter High School",
    "Foothills Education Charter High School",
    "Graduation Achievement Charter High School",
    "Ivy Preparatory Academy at Gwinnett",
}

# ── Score conversion ─────────────────────────────────────────────────────────
DESIG_SCORE = {
    "Exceeds": 100, "Meets": 75, "Approaches": 50,
    "Varied": 40,   "DNM": 0,
}

def acad_score(desig):
    return DESIG_SCORE.get(desig)

def fin_score(ind1, ind2):
    try:
        v1 = float(ind1) if ind1 else None
        v2 = float(ind2) if ind2 else None
        if v1 is not None and v2 is not None:
            return (v1 + v2) / 2
        return v1 or v2
    except (ValueError, TypeError):
        return None

def ops_score(score):
    try:
        return float(score) if score else None
    except (ValueError, TypeError):
        return None

def weighted_score(acad, fin, ops, wa, wf, wo):
    parts = [(acad, wa), (fin, wf), (ops, wo)]
    valid = [(v, w) for v, w in parts if v is not None and w > 0]
    if not valid:
        return None
    total_w = sum(w for _, w in valid)
    if total_w == 0:
        return None
    return sum(v * (w / total_w) for v, w in valid)

# ── Load and process ─────────────────────────────────────────────────────────
records = []
with open(CSV_PATH, newline="", encoding="utf-8") as f:
    for row in csv.DictReader(f):
        records.append(row)

# Keep only the most recent year per school
latest = {}
for r in records:
    name = r["school_name"]
    yr   = r["school_year"]
    if name not in latest or yr > latest[name]["school_year"]:
        latest[name] = r

# Score each school under current weights (40/40/20)
BASE_WEIGHTS = (0.40, 0.40, 0.20)

rows = []
for name, r in sorted(latest.items()):
    a = acad_score(r.get("academic", ""))
    f = fin_score(r.get("fin_ind1"), r.get("fin_ind2"))
    o = ops_score(r.get("ops_score"))
    score = weighted_score(a, f, o, *BASE_WEIGHTS)
    outcome = 0 if name in CLOSED else 1
    rows.append({
        "school":  name,
        "year":    r["school_year"],
        "acad":    a,
        "fin":     round(f, 1) if f is not None else None,
        "ops":     o,
        "score":   round(score, 1) if score is not None else None,
        "outcome": outcome,
    })

# ── Print per-school table ───────────────────────────────────────────────────
print("=" * 85)
print(f"{'School':<46} {'Yr':<7} {'Acad':>5} {'Fin':>5} {'Ops':>5} {'Score':>6} {'Status'}")
print("=" * 85)
closed_scores, active_scores = [], []
for r in rows:
    status = "CLOSED" if r["outcome"] == 0 else "active"
    score_str = f"{r['score']:>6.1f}" if r["score"] is not None else "   N/A"
    acad_str  = f"{r['acad']:>5.0f}" if r["acad"] is not None else "    -"
    fin_str   = f"{r['fin']:>5.1f}" if r["fin"] is not None else "    -"
    ops_str   = f"{r['ops']:>5.0f}" if r["ops"] is not None else "    -"
    print(f"{r['school'][:46]:<46} {r['year']:<7} {acad_str} {fin_str} {ops_str} {score_str}  {status}")
    if r["score"] is not None:
        (closed_scores if r["outcome"] == 0 else active_scores).append(r["score"])

print()
print(f"Closed schools  (n={len(closed_scores)}): mean score = "
      f"{sum(closed_scores)/len(closed_scores):.1f}" if closed_scores else "Closed: no scores")
print(f"Active schools  (n={len(active_scores)}): mean score = "
      f"{sum(active_scores)/len(active_scores):.1f}" if active_scores else "Active: no scores")

# ── Test alternative weight combinations ────────────────────────────────────
print()
print("=" * 60)
print("Weight sensitivity — separation between closed vs. active")
print(f"{'Acad':>5} {'Fin':>5} {'Ops':>5}  {'Closed':>7} {'Active':>7} {'Gap':>6}")
print("=" * 60)

weight_options = [0.0, 0.1, 0.2, 0.3, 0.4, 0.5, 0.6]
results = []
for wa, wf, wo in itertools.product(weight_options, repeat=3):
    if abs(wa + wf + wo - 1.0) > 0.001:
        continue
    cs, as_ = [], []
    for r in rows:
        s = weighted_score(r["acad"], r["fin"], r["ops"], wa, wf, wo)
        if s is not None:
            (cs if r["outcome"] == 0 else as_).append(s)
    if not cs or not as_:
        continue
    gap = sum(as_) / len(as_) - sum(cs) / len(cs)
    results.append((gap, wa, wf, wo, sum(cs)/len(cs), sum(as_)/len(as_)))

results.sort(reverse=True)
for gap, wa, wf, wo, cm, am in results[:15]:
    marker = " <-- current" if (wa, wf, wo) == BASE_WEIGHTS else ""
    print(f"{wa:>5.0%} {wf:>5.0%} {wo:>5.0%}  {cm:>7.1f} {am:>7.1f} {gap:>6.1f}{marker}")

print()
print("(Higher gap = closed schools score lower than active — better separation)")
