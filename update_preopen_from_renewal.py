"""
update_preopen_from_renewal.py
Updates preopen_model.csv with 2024-25 CPF data extracted from FY26 renewal PDF.
Avoids re-running the full CCD API pull.
"""
import csv

DESIG = {"Exceeds": 100, "Meets": 75, "Approaches": 50, "Varied": 40, "DNM": 0}

def load_cpf():
    by_school = {}
    for r in csv.DictReader(open("data/cpf_all_years.csv")):
        by_school.setdefault(r["school_name"], []).append(r)
    return by_school

def fin_score(row):
    try:
        v1 = float(row["fin_ind1"]) if row.get("fin_ind1") else None
        v2 = float(row["fin_ind2"]) if row.get("fin_ind2") else None
        if v1 and v2: return (v1 + v2) / 2
        return v1 or v2
    except Exception:
        return None

def acad_score(row):
    return DESIG.get(row.get("academic", ""), None)

def ops_val(row):
    try:
        return float(row["ops_score"]) if row.get("ops_score") else None
    except Exception:
        return None

cpf = load_cpf()
rows = list(csv.DictReader(open("data/preopen_model.csv")))

UPDATED = {
    "Atlanta SMART Academy",
    "Liberty Tech Charter School",
    "Northwest Classical Academy",
    "SLAM Academy of Atlanta",
}

changed = 0
for r in rows:
    if r["school_name"] not in UPDATED:
        continue
    school_cpf = sorted(cpf.get(r["school_name"], []), key=lambda x: x["school_year"])
    fins  = [fin_score(c)  for c in school_cpf if fin_score(c)  is not None]
    acads = [acad_score(c) for c in school_cpf if acad_score(c) is not None]
    opss  = [ops_val(c)    for c in school_cpf if ops_val(c)    is not None]

    open_yr = int(r["opening_year"])
    cpf_by_rel = {}
    for c in school_cpf:
        yr  = int(c["school_year"].split("-")[0])
        rel = yr - open_yr + 1
        cpf_by_rel[rel] = c

    def getrel(rel, fn):
        c = cpf_by_rel.get(rel)
        v = fn(c) if c else None
        return round(v, 1) if v is not None else ""

    r["mean_fin_score"]  = round(sum(fins)  / len(fins),  1) if fins  else ""
    r["mean_acad_score"] = round(sum(acads) / len(acads), 1) if acads else ""
    r["mean_ops_score"]  = round(sum(opss)  / len(opss),  1) if opss  else ""
    r["n_cpf_years"]     = len(school_cpf)

    for rel, lbl in [(1, "yr1"), (2, "yr2"), (3, "yr3"), (4, "yr4")]:
        r[f"fin_{lbl}"]  = getrel(rel, fin_score)
        r[f"acad_{lbl}"] = getrel(rel, acad_score)
        r[f"ops_{lbl}"]  = getrel(rel, ops_val)

    changed += 1
    print(f"  {r['school_name']}: mean_fin={r['mean_fin_score']}  n_cpf={len(school_cpf)}")

fields = list(rows[0].keys())
with open("data/preopen_model.csv", "w", newline="", encoding="utf-8") as f:
    w = csv.DictWriter(f, fieldnames=fields)
    w.writeheader()
    w.writerows(rows)

print(f"Done — updated {changed} schools in preopen_model.csv")
