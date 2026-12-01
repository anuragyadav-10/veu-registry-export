# VEU registry export

Runs every morning on GitHub's servers (no PC needed): opens the ESC VEU Public Registry report,
uses its own "Export data" button and saves the exports to `exports/latest/`
(`veecs*.xlsx`, `activities*.xlsx`, `aps.xlsx`, `summary.json`, `run.log`).
The VEU Market Monitor dashboard's daily refresh reads them from here.

Run it by hand: **Actions** tab → **VEU registry export** → **Run workflow**.
All data comes from the public registry; there are no passwords or keys in this repository.
