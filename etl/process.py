"""ETL for VEU Public Registry exports (Power BI 'Export data' .xlsx files).

Usage: python3 -I process.py <raw_dir> <out_dir>
Inputs in raw_dir (any that exist are processed):
  veecs.xlsx        VEECs page - VEEC Selection Summary (Owner, Creator, Activity, Status, Count of VEECs)
  activities.xlsx   Activities page - Activity Details (Activity Type, Postcode, No. of VEECs, No. of Activities, Region)
  aps.xlsx          Accredited Persons page table
  veecs_YYYY.xlsx   optional: VEEC Selection Summary exported with the VEECs page "Creation Date" filter set to year YYYY
  activities_YYYY.xlsx  optional: Activity Details exported with the Activities page "Activity Date" filter set to year YYYY
When per-year files exist, veecs.csv / activities.csv get a `year` column: one row per key and year, plus a
year "Unknown" row for whatever the all-time export has beyond the sum of the years (e.g. VEECs with no date).
Outputs CSVs in out_dir.
"""
import re, sys, json, warnings
from pathlib import Path
import pandas as pd

warnings.filterwarnings("ignore")
raw, out = Path(sys.argv[1]), Path(sys.argv[2])
out.mkdir(parents=True, exist_ok=True)

CATS = [
    (r"^(1[A-F]|3[B-D])", "Water heating"),
    (r"^(5|6|7|9|10|23)\b|^(5|6|7|9|10)\(", "Space heating & cooling"),
    (r"^(21[A-F]|27|34|35)", "Lighting"),
    (r"^(37|38|39|40|41|42)\b", "Gas efficiency (C&I)"),
    (r"^(44)\b", "C&I heat pump water heater"),
    (r"^(47)\b", "C&I solar PV"),
    (r"^(32|43)", "Refrigeration"),
    (r"^(13|15|48)\b", "Building envelope"),
    (r"^(17|36)\b", "Water efficiency"),
    (r"^(22|24|25|30|46)\b", "Appliances"),
    (r"^(45)\b", "Home energy assessment"),
    (r"^PBA", "Project-based (PBA)"),
]

def category(act):
    for pat, name in CATS:
        if re.search(pat, act):
            return name
    return "Other"

def code(act):
    return act.split(" - ")[0].strip() if " - " in act else act

STATUS_GROUP = {
    "Available Registered": "Available (tradeable)",
    "Pending Payment": "Pending registration",
    "Pending Registration Validation": "Pending registration",
    "Invalid due to Obligatory Surrender": "Surrendered",
    "Invalid due to Mandatory Surrender": "Surrendered",
    "Invalid due to Voluntary Surrender": "Surrendered",
    "Invalid due to Expiry": "Expired",
    "Registration Refusal": "Refused / withdrawn",
    "Withdrawn": "Refused / withdrawn",
}

def split_party(s):
    s = str(s).strip()
    m = re.match(r"^(.*?)\s*-\s*([A-Z]?\d{4,7})$", s)
    return (m.group(1).strip(), m.group(2)) if m else (s, "")

def read_table(path):
    df = pd.read_excel(path, dtype=object)
    first = df.columns[0]
    stop = df.index[df[first].astype(str).str.strip().isin(["Total", "No filters applied", "Applied filters:"])]
    if len(stop):
        df = df.loc[: stop[0] - 1]
    return df.dropna(how="all")

meta = {}

def by_year(all_df, kind, keys, vals, file_cols):
    """Split an all-time table into per-year rows using <kind>_YYYY.xlsx files; remainder -> 'Unknown'."""
    files = sorted(raw.glob(f"{kind}_[12][0-9][0-9][0-9].xlsx"))
    if not files:
        return all_df, None
    parts = []
    for f in files:
        y = read_table(f)
        if len(y) == 0:
            continue
        y = y.iloc[:, : len(file_cols)]
        y.columns = file_cols
        y = y[keys + vals]
        y = y.dropna(subset=[keys[1] if kind == "veecs" else keys[0]])
        for c in vals:
            y[c] = pd.to_numeric(y[c], errors="coerce").fillna(0).astype(int)
        y["year"] = f.stem.split("_")[-1]
        parts.append(y)
    yr = pd.concat(parts, ignore_index=True)
    norm = lambda col: col.astype(str).str.strip().str.replace(r"\.0$", "", regex=True)
    for k in keys:
        yr[k] = norm(yr[k]); all_df[k] = norm(all_df[k])
    s = yr.groupby(keys, dropna=False)[vals].sum().reset_index()
    m = all_df.groupby(keys, dropna=False)[vals].sum().reset_index().merge(s, on=keys, how="left", suffixes=("", "_y")).fillna(0)
    unk = m[keys].copy()
    for c in vals:
        unk[c] = (m[c] - m[c + "_y"]).astype(int)
    over = int((unk[vals] < 0).any(axis=1).sum())
    unk = unk[(unk[vals] > 0).any(axis=1)]
    for c in vals:
        unk[c] = unk[c].clip(lower=0)
    unk["year"] = "Unknown"
    out_df = pd.concat([yr, unk], ignore_index=True)
    info = {"years": sorted(yr.year.unique().tolist()), "unknown_" + vals[0]: int(unk[vals[0]].sum()),
            "keys_where_years_exceed_all_time": over, "sum_of_years_" + vals[0]: int(yr[vals[0]].sum())}
    return out_df, info

p = raw / "veecs.xlsx"
if p.exists():
    v = read_table(p)
    v.columns = ["owner_raw", "creator_raw", "activity", "status", "veecs"]
    v = v.dropna(subset=["creator_raw"])
    v["veecs"] = pd.to_numeric(v["veecs"]).astype(int)
    v, yinfo = by_year(v, "veecs", ["owner_raw", "creator_raw", "activity", "status"], ["veecs"],
                       ["owner_raw", "creator_raw", "activity", "status", "veecs"])
    if yinfo: meta["veecs_by_year"] = yinfo
    v["activity"] = v["activity"].replace({"nan": None})
    v[["owner", "owner_id"]] = v["owner_raw"].apply(lambda s: pd.Series(split_party(s)))
    v[["creator", "creator_id"]] = v["creator_raw"].apply(lambda s: pd.Series(split_party(s)))
    v["activity"] = v["activity"].fillna("Unspecified").astype(str)
    v["activity_code"] = v["activity"].map(code)
    v["category"] = v["activity"].map(category)
    v["status_group"] = v["status"].map(STATUS_GROUP).fillna("Other")
    v["owner_type"] = v.apply(
        lambda r: "Regulator (ESC)" if r.owner_id == "000003"
        else ("Creator (self-held)" if r.owner_id == r.creator_id
              else ("Other accredited person" if str(r.owner_id).startswith("A") else "Liable entity / trader")), axis=1)
    cols = ["creator", "creator_id", "owner", "owner_id", "owner_type", "activity_code", "activity", "category", "status", "status_group"] + (["year"] if "year" in v else []) + ["veecs"]
    v[cols].sort_values("veecs", ascending=False).to_csv(out / "veecs.csv", index=False)
    meta["veecs_rows"] = len(v); meta["veecs_total"] = int(v.veecs.sum())

p = raw / "activities.xlsx"
if p.exists():
    a = read_table(p)
    a.columns = ["activity", "postcode", "veecs", "activities", "region"][: len(a.columns)]
    a = a.dropna(subset=["activity"])
    a["veecs"] = pd.to_numeric(a["veecs"], errors="coerce").fillna(0).astype(int)
    a["activities"] = pd.to_numeric(a["activities"], errors="coerce").fillna(0).astype(int)
    a, yinfo = by_year(a, "activities", ["activity", "postcode", "region"], ["veecs", "activities"],
                       ["activity", "postcode", "veecs", "activities", "region"])
    if yinfo: meta["activities_by_year"] = yinfo
    a["region"] = a["region"].replace({"nan": None})
    a["veecs"] = pd.to_numeric(a["veecs"], errors="coerce").fillna(0).astype(int)
    a["activities"] = pd.to_numeric(a["activities"], errors="coerce").fillna(0).astype(int)
    a["postcode"] = a["postcode"].astype(str).str.replace(r"\.0$", "", regex=True).str.zfill(4)
    a["activity_code"] = a["activity"].astype(str).map(code)
    a["category"] = a["activity"].astype(str).map(category)
    a["region"] = a["region"].fillna("Unknown")
    a[["activity_code", "activity", "category", "region", "postcode"] + (["year"] if "year" in a else []) + ["activities", "veecs"]].to_csv(out / "activities.csv", index=False)
    meta["activities_rows"] = len(a); meta["activities_veecs"] = int(a.veecs.sum()); meta["activities_count"] = int(a.activities.sum())

p = raw / "aps.xlsx"
if p.exists():
    ap = read_table(p)
    ap.columns = [re.sub(r"\W+", "_", str(c).strip().lower()).strip("_") for c in ap.columns]
    ap.to_csv(out / "accredited_persons.csv", index=False)
    meta["aps_rows"] = len(ap)

# Enrich VEECs with creator accreditation status from the AP register
if (out / "veecs.csv").exists() and (out / "accredited_persons.csv").exists():
    v = pd.read_csv(out / "veecs.csv", dtype=str)
    ap = pd.read_csv(out / "accredited_persons.csv", dtype=str)
    ap["last"] = pd.to_datetime(ap["month_of_last_activity"], errors="coerce").dt.strftime("%Y-%m")
    look = ap.set_index("number")
    v["creator_status"] = v["creator_id"].map(lambda i: "Currently accredited" if i in look.index else "Not on current AP register")
    v["creator_last_activity"] = v["creator_id"].map(look["last"]).fillna("")
    v.to_csv(out / "veecs.csv", index=False)
    meta["aps_current"] = int(len(ap))

# Align activity names across the two pages (they differ only in letter case)
if (out / "veecs.csv").exists() and (out / "activities.csv").exists():
    names = {s.lower(): s for s in pd.read_csv(out / "veecs.csv", dtype=str)["activity"].unique()}
    a = pd.read_csv(out / "activities.csv", dtype=str)
    a["activity"] = a["activity"].map(lambda s: names.get(str(s).lower(), s))
    a.to_csv(out / "activities.csv", index=False)

(out / "meta.json").write_text(json.dumps(meta, indent=1))
print(json.dumps(meta, indent=1))
