"""Daily snapshot history and movement for the VEU Market Monitor.

Usage: python3 -I history.py <out_dir> <prev_dir> <snapshot_date YYYY-MM-DD> "<registry Last Refreshed text>"
  out_dir   holds today's veecs.csv from process.py; history outputs are written here too
  prev_dir  holds the previous snapshots.csv and history_totals.csv (downloaded from the dashboard); may be empty
  snapshot_date  the registry's Last Refreshed date (Melbourne time). Re-running for the same date replaces it.
Outputs in out_dir:
  snapshots.csv       creator x activity x status-group VEECs for the last KEEP_DAYS snapshot dates (internal, for movement)
  history_totals.csv  category x status-group VEECs for every snapshot date (trend chart)
  movement.csv        changes vs the previous snapshot ("d1") and vs ~7 days earlier ("w1"), non-zero rows only
"""
import sys, json
from pathlib import Path
import pandas as pd

KEEP_DAYS = 15
out, prev, snap, refreshed = Path(sys.argv[1]), Path(sys.argv[2]), sys.argv[3], sys.argv[4]
pd.to_datetime(snap, format="%Y-%m-%d")  # validate

v = pd.read_csv(out / "veecs.csv", dtype={"creator_id": str, "owner_id": str})
KEYS = ["creator_id", "creator", "activity", "category", "status_group"]
today = v.groupby(KEYS, dropna=False)["veecs"].sum().reset_index()
today.insert(0, "snapshot_date", snap)

def load(name):
    p = prev / name
    return pd.read_csv(p, dtype={"creator_id": str, "snapshot_date": str}) if p.exists() else None

old = load("snapshots.csv")
snaps = today if old is None else pd.concat([old[old.snapshot_date != snap], today], ignore_index=True)
dates = sorted(snaps.snapshot_date.unique())
snaps = snaps[snaps.snapshot_date.isin(dates[-KEEP_DAYS:])]
snaps.to_csv(out / "snapshots.csv", index=False)

tot_today = v.groupby(["category", "status_group"])["veecs"].sum().reset_index()
tot_today.insert(0, "snapshot_date", snap)
tot_today["registry_refreshed"] = refreshed
oldt = load("history_totals.csv")
tots = tot_today if oldt is None else pd.concat([oldt[oldt.snapshot_date != snap], tot_today], ignore_index=True)
tots.sort_values(["snapshot_date", "category", "status_group"]).to_csv(out / "history_totals.csv", index=False)

def movement(period, base):
    a = snaps[snaps.snapshot_date == base].drop(columns="snapshot_date")
    b = snaps[snaps.snapshot_date == snap].drop(columns="snapshot_date")
    m = a.merge(b, on=KEYS, how="outer", suffixes=("_before", "_after"))
    m["before"] = m.pop("veecs_before").fillna(0).astype(int)
    m["after"] = m.pop("veecs_after").fillna(0).astype(int)
    m["change"] = m.after - m.before
    m = m[m.change != 0].copy()
    m.insert(0, "period", period); m.insert(1, "base_date", base); m.insert(2, "latest_date", snap)
    return m

dates = sorted(snaps.snapshot_date.unique())
earlier = [d for d in dates if d < snap]
parts, info = [], {"snapshot_date": snap, "snapshots_kept": len(dates)}
if earlier:
    parts.append(movement("d1", earlier[-1])); info["d1_base"] = earlier[-1]
    cutoff = (pd.Timestamp(snap) - pd.Timedelta(days=7)).strftime("%Y-%m-%d")
    wk = [d for d in earlier if d <= cutoff]
    base = wk[-1] if wk else earlier[0]
    parts.append(movement("w1", base)); info["w1_base"] = base
cols = ["period", "base_date", "latest_date"] + KEYS + ["before", "after", "change"]
mv = pd.concat(parts, ignore_index=True)[cols] if parts else pd.DataFrame(columns=cols)
mv.to_csv(out / "movement.csv", index=False)
info["movement_rows"] = len(mv)
for p in ("d1", "w1"):
    s = mv[mv.period == p]
    if len(s):
        info[p + "_net_by_status"] = s.groupby("status_group")["change"].sum().astype(int).to_dict()
print(json.dumps(info, indent=1))
