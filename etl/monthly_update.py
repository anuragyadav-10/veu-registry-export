"""Update the month-by-month VEEC creation table from per-month registry exports.

Usage: python3 -I monthly_update.py <prev monthly_creation.csv> <out monthly_creation.csv> <data_through YYYY-MM-DD> <veecs_m_YYYY_MM.xlsx> [...]
  Each export is the registry's "VEEC Selection Summary" with the Creation Date filter set to one calendar month
  (is on or after M/1/YYYY and is before the 1st of the next month).
  data_through is the last day the registry data covers (the day before the registry's Last Refreshed date).
Rows for the exported months are replaced; other months are kept. The month containing data_through is marked partial.
"""
import sys, re, csv, json, calendar, warnings
from pathlib import Path
import pandas as pd

warnings.filterwarnings("ignore")
prev, out, through = Path(sys.argv[1]), Path(sys.argv[2]), sys.argv[3]
files = [Path(f) for f in sys.argv[4:]]
ty, tm = int(through[:4]), int(through[5:7])
REFUSED = {"Registration Refusal", "Withdrawn"}
F = ["year", "month", "gross", "refused_withdrawn", "valid", "partial", "as_of"]

rows = {}
if prev.exists():
    for r in csv.DictReader(prev.open()):
        if not (r.get("year") or "").strip():
            continue
        r = {k: (v or "").strip() for k, v in r.items() if k}
        rows[(int(r["year"]), int(r["month"]))] = {k: r.get(k, "") for k in F}

report = []
for f in files:
    m = re.search(r"veecs_m_(\d{4})_(\d{2})\.xlsx$", f.name)
    if not m:
        sys.exit(f"Unexpected file name {f.name}")
    y, mo = int(m.group(1)), int(m.group(2))
    df = pd.read_excel(f, dtype=object)
    first = df.columns[0]
    col0 = df[first].astype(str)
    foot = " ".join(col0[col0.str.contains("Applied filters|No filters", na=False)].tolist()).replace("\n", " ")
    ny, nm = (y + 1, 1) if mo == 12 else (y, mo + 1)
    want = f"is on or after {mo}/01/{y} and is before {nm}/01/{ny}"
    want2 = f"is on or after 1/{mo:02d}/{y} and is before 1/{nm:02d}/{ny}"  # registry shows d/mm/yyyy
    if want not in foot and want2 not in foot:
        sys.exit(f"{f.name}: footer does not match the month ({foot!r})")
    stop = df.index[col0.str.strip().isin(["Total", "No filters applied", "Applied filters:"]) | col0.str.startswith("Applied filters")]
    t = df.loc[: stop[0] - 1] if len(stop) else df
    t = t.dropna(how="all")
    t.columns = ["owner", "creator", "activity", "status", "veecs"][: len(t.columns)]
    t = t.dropna(subset=["creator"])
    t["veecs"] = pd.to_numeric(t["veecs"]).fillna(0).astype(int)
    gross = int(t["veecs"].sum())
    refused = int(t.loc[t["status"].astype(str).str.strip().isin(REFUSED), "veecs"].sum())
    partial = (y, mo) == (ty, tm)
    rows[(y, mo)] = {"year": y, "month": mo, "gross": gross, "refused_withdrawn": refused, "valid": gross - refused,
                     "partial": "yes" if partial else "", "as_of": through if partial else ""}
    report.append({"month": f"{y}-{mo:02d}", "gross": gross, "refused_withdrawn": refused, "valid": gross - refused, "partial": partial})

# Any older row still flagged partial is now a complete month only if it was re-exported; otherwise keep the flag.
out.parent.mkdir(parents=True, exist_ok=True)
with out.open("w", newline="") as fh:
    w = csv.DictWriter(fh, fieldnames=F); w.writeheader()
    for k in sorted(rows):
        w.writerow(rows[k])
print(json.dumps({"updated": report, "months_total": len(rows)}, indent=1))
