"""
search_scsc_minutes.py
Downloads SCSC board meeting minutes PDFs and searches for renewal/revocation
decisions for schools that disappeared from the SCSC portfolio.
"""
import pdfplumber
import urllib.request
import os

MINUTES_URLS = {
    # 2019
    "Oct2019": "https://scsc.georgia.gov/document/document/10302019minutespdf/download",
    "Nov2019": "https://scsc.georgia.gov/document/document/11202019minutespdf/download",
    # 2020
    "Jan2020": "https://scsc.georgia.gov/document/document/january2020meetingminutespdf/download",
    "Apr2020": "https://scsc.georgia.gov/document/document/april2020meetingminutespdf/download",
    "Jun2020": "https://scsc.georgia.gov/document/document/june2020meetingminutespdf/download",
    "Aug2020": "https://scsc.georgia.gov/document/document/august2020meetingminutespdf/download",
    "Oct2020": "https://scsc.georgia.gov/document/document/october2020meetingminutespdf/download",
    # 2021
    "Jan2021": "https://scsc.georgia.gov/document/document/january2021meetingminutespdf/download",
    "Apr2021": "https://scsc.georgia.gov/document/document/april2021meetingminutespdf/download",
    "Jun2021": "https://scsc.georgia.gov/document/document/june2021meetingminutespdf/download",
    "Aug2021": "https://scsc.georgia.gov/document/document/82521-meeting-minutespdf/download",
    "Oct2021": "https://scsc.georgia.gov/document/document/october2021meetingminutespdf/download",
    # 2022
    "Jan2022": "https://scsc.georgia.gov/document/meeting-minutes/12622-jan-meeting-minutes/download",
    "Feb2022": "https://scsc.georgia.gov/document/meeting-minutes/22322-feb-meeting-minutes/download",
    "Apr2022_called": "https://scsc.georgia.gov/document/meeting-minutes/41122-april-called-meeting-minutes/download",
    "Apr2022": "https://scsc.georgia.gov/document/meeting-minutes/42722-april-meeting-minutes/download",
    "May2022": "https://scsc.georgia.gov/document/meeting-minutes/5252022-may-meeting-minutes/download",
    "Jun2022": "https://scsc.georgia.gov/document/meeting-minutes/6292022-june-meeting-minutes/download",
    "Jul2022": "https://scsc.georgia.gov/document/meeting-minutes/7272022-july-meeting-minutes-summary/download",
}

TARGET_SCHOOLS = [
    "brookhaven", "coastal plains", "foothills", "mountain education",
    "odyssey", "graduation achievement", "ivy preparatory", "gwinnett",
    "harriet tubman", "resurgence hall",
]

KEYWORDS = [
    "renew", "revoc", "non-renew", "terminat", "not renew",
    "surrender", "withdraw", "closure", "closed", "non renewal",
    "charter contract", "five-year", "three-year",
]

TMPDIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "data", "minutes_cache")
os.makedirs(TMPDIR, exist_ok=True)

# PDFs already fetched by WebFetch tool — copy into cache if not already there
PREFETCHED = {
    "Aug2021": r"C:\Users\jonny\.claude\projects\C--WINDOWS-system32\ea36a941-8492-40c1-9ff9-b93e62c49454\tool-results\webfetch-1774526310542-9xlzn3.pdf",
    "Apr2022": r"C:\Users\jonny\.claude\projects\C--WINDOWS-system32\ea36a941-8492-40c1-9ff9-b93e62c49454\tool-results\webfetch-1774525999305-xsydu4.pdf",
}
import shutil
for label, src in PREFETCHED.items():
    dst = os.path.join(TMPDIR, f"scsc_{label}.pdf")
    if not os.path.exists(dst) and os.path.exists(src):
        shutil.copy(src, dst)

results = {}

for label, url in MINUTES_URLS.items():
    path = os.path.join(TMPDIR, f"scsc_{label}.pdf")
    if not os.path.exists(path):
        try:
            req = urllib.request.Request(url, headers={
                "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/120 Safari/537.36",
                "Referer": "https://scsc.georgia.gov/board-meetings",
                "Accept": "application/pdf,*/*",
            })
            with urllib.request.urlopen(req, timeout=30) as resp, open(path, "wb") as f:
                f.write(resp.read())
        except Exception as e:
            print(f"  [{label}] Download failed: {e}")
            continue

    hits = []
    try:
        with pdfplumber.open(path) as pdf:
            for page in pdf.pages:
                text = page.extract_text() or ""
                tl = text.lower()
                if any(s in tl for s in TARGET_SCHOOLS) or any(k in tl for k in KEYWORDS):
                    for line in text.splitlines():
                        ll = line.lower().strip()
                        if any(s in ll for s in TARGET_SCHOOLS) or any(k in ll for k in KEYWORDS):
                            clean = line.strip().lstrip("•–-� ")
                            if len(clean) > 10:
                                hits.append(f"  p{page.page_number}: {clean}")
    except Exception as e:
        print(f"  [{label}] Read failed: {e}")
        continue

    if hits:
        results[label] = hits

# Print results
for label, lines in sorted(results.items()):
    print(f"\n=== {label} ===")
    for line in lines:
        print(line)

print("\n\nDone.")
