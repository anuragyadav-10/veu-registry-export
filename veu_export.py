"""VEU Public Registry exporter - runs unattended on your own PC.

Opens the ESC VEU Public Registry Power BI report in a hidden Microsoft Edge window (Playwright),
uses the report's own "Export data" menu, and saves every export straight to a folder with a fixed
name - no download prompts, no .tmp files, nothing to click.

Output (default %USERPROFILE%\\Downloads\\VEU_Exports\\latest, plus a dated copy):
  veecs.xlsx, veecs_YYYY.xlsx (2017..current), veecs_m_YYYY_MM.xlsx (previous + current month),
  activities.xlsx, activities_YYYY.xlsx (2018..current), aps.xlsx, summary.json, run.log

Usage:
  python veu_export.py                 normal (hidden browser)
  python veu_export.py --headed        watch it work (use this for the first run)
  python veu_export.py --only veecs    just one section: veecs | months | activities | aps
  python veu_export.py --out D:\\some\\folder

Exit code 0 = everything exported and verified; 1 = something failed (see run.log / summary.json).
Uses only the report's UI and its export (no Power BI API calls, no token reuse).
"""
import argparse, datetime as dt, json, os, re, shutil, sys, time, traceback
from pathlib import Path

from openpyxl import load_workbook
from playwright.sync_api import sync_playwright, TimeoutError as PWTimeout

URL = "https://veu.esc.vic.gov.au/vpr/s/public-registry"
VEEC_FIRST_YEAR, ACT_FIRST_YEAR = 2017, 2018
OPERATOR_WORDS = ("is on or after", "is before", "is after", "is on or before", "is not", "is", "is blank", "is not blank")


# ----------------------------------------------------------------------------- helpers
class Run:
    def __init__(self, out: Path, headed: bool):
        self.out, self.headed = out, headed
        self.out.mkdir(parents=True, exist_ok=True)
        self.logf = open(out / "run.log", "w", encoding="utf-8")
        self.summary = {"started": dt.datetime.now().isoformat(timespec="seconds"), "files": {}, "errors": []}

    def log(self, *a):
        msg = f"{dt.datetime.now():%H:%M:%S} " + " ".join(str(x) for x in a)
        print(msg, flush=True)
        self.logf.write(msg + "\n"); self.logf.flush()

    def shot(self, page, name):
        try:
            page.screenshot(path=str(self.out / f"debug_{name}.png"), full_page=False)
        except Exception:
            pass


def footer_of(path: Path):
    """Return (row_count, footer text, total) for a Power BI export."""
    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb.worksheets[0]
    rows = list(ws.iter_rows(values_only=True))
    first = [str(r[0]).strip() if r and r[0] is not None else "" for r in rows]
    foot = " ".join(t for t in first if t.startswith("Applied filters") or t.startswith("No filters")).replace("\n", " ")
    total = None
    for r in rows:
        if r and str(r[0]).strip() == "Total":
            total = [x for x in r[1:] if isinstance(x, (int, float))]
    return len(rows), foot, total


def expected_filter(field, start: dt.date, end: dt.date):
    # registry footer prints dates as d/mm/yyyy, e.g. "Creation Date is on or after 1/01/2026 and is before 1/02/2026"
    f = lambda d: f"{d.day}/{d.month:02d}/{d.year}"
    return f"{field} is on or after {f(start)} and is before {f(end)}"


# ----------------------------------------------------------------------------- report driver
class Report:
    def __init__(self, run: Run, page):
        self.run, self.page, self.frame = run, page, None

    # -- open / reload
    def open(self):
        p = self.page
        self.run.log("opening registry")
        p.goto(URL, wait_until="domcontentloaded", timeout=120_000)
        btn = p.get_by_role("button", name=re.compile("Public Registry Report", re.I))
        btn.first.wait_for(timeout=90_000)
        btn.first.click()
        self.frame = None
        for i in range(150):
            # find the frame that actually holds the report (by its content, not its URL)
            for fr in p.frames:
                try:
                    if fr.get_by_text("Last Refreshed").count() > 0:
                        self.frame = fr
                        break
                except Exception:
                    pass
            if self.frame:
                break
            if i == 30:
                self.run.log("frames so far:", [(f.url or "")[:80] for f in p.frames])
                try:
                    btn.first.click(timeout=5_000)   # click again in case the first click came too early
                except Exception:
                    pass
            time.sleep(1)
        if not self.frame:
            self.run.log("frames:", [(f.url or "")[:100] for f in p.frames])
            raise RuntimeError("Power BI report frame did not appear")
        self.run.log("report frame:", (self.frame.url or "")[:80])
        self.wait_ready()

    def wait_ready(self, text="Last Refreshed", timeout=120):
        end = time.time() + timeout
        while time.time() < end:
            try:
                if self.frame.get_by_text(text, exact=False).first.is_visible():
                    time.sleep(3)
                    return
            except Exception:
                pass
            time.sleep(1)
        raise RuntimeError(f"report page not ready (waiting for '{text}')")

    def body_text(self):
        return self.frame.locator("body").inner_text(timeout=30_000)

    def goto_tab(self, name, ready_text):
        self.run.log("tab:", name)
        tab = self.frame.locator("[role='tab']").filter(has=self.frame.get_by_text(name, exact=True))
        if tab.count() == 0:
            tab = self.frame.get_by_text(name, exact=True)
        tab.first.click()
        self.wait_ready(ready_text, timeout=90)

    # -- summary figures on the VEECs page
    def read_summary(self):
        t = self.body_text()
        out = {}
        m = re.search(r"(\d{1,2}/\d{1,2}/\d{4}\s+\d{1,2}:\d{2}:\d{2}\s*[AP]M)", t)
        if m:
            out["last_refreshed"] = re.sub(r"\s+", " ", m.group(1))
        for key, label in (("available", "Available Registered"), ("pending", "Pending Registration"), ("total", "Total")):
            m = re.search(rf"{label}\s*\n?\s*([\d,]{{5,}})", t)
            if m:
                out[key] = int(m.group(1).replace(",", ""))
        return out

    # -- diagnostics: record how elements matching some words are built (for fixing selectors)
    def dump(self, tag, needles):
        js = """(needles) => { const out = {}; for (const nd of needles) { out[nd] = [];
          for (const e of document.querySelectorAll('*')) {
            const own = [...e.childNodes].filter(n => n.nodeType === 3).map(n => n.textContent.trim()).join(' ');
            const al = e.getAttribute('aria-label') || '', ti = e.getAttribute('title') || '', ph = e.getAttribute('placeholder') || '';
            if ((own + ' ' + al + ' ' + ti + ' ' + ph).toLowerCase().includes(nd.toLowerCase())) {
              const r = e.getBoundingClientRect(); if (!r.width) continue;
              const ch = []; let p = e; for (let i = 0; i < 5 && p; i++, p = p.parentElement) ch.push(p.tagName.toLowerCase() + (p.getAttribute('role') ? '[role=' + p.getAttribute('role') + ']' : '') + (typeof p.className === 'string' && p.className ? '.' + p.className.trim().split(/\\s+/).slice(0, 3).join('.') : ''));
              out[nd].push({tag: e.tagName.toLowerCase(), role: e.getAttribute('role'), aria: al, title: ti, ph, text: own.slice(0, 50), box: [r.x|0, r.y|0, r.width|0, r.height|0], chain: ch.join(' < ')});
              if (out[nd].length > 25) break; } } } return out; }"""
        res = {}
        for name, fr in (("report", self.frame), ("page", self.page.main_frame)):
            try:
                res[name] = fr.evaluate(js, needles)
            except Exception as e:
                res[name] = str(e)
        (self.run.out / f"debug_{tag}.json").write_text(json.dumps(res, indent=1))

    def _visible(self, loc):
        try:
            return loc.filter(visible=True)
        except TypeError:
            return loc

    def _click_text(self, text, exact=True, timeout=20_000):
        """Click the first visible element with this text, in the report frame or the page."""
        end = time.time() + timeout / 1000
        while time.time() < end:
            for fr in (self.frame, self.page.main_frame):
                for loc in (fr.get_by_role("menuitem", name=text, exact=exact), fr.get_by_role("button", name=text, exact=exact),
                            fr.get_by_text(text, exact=exact)):
                    v = self._visible(loc)
                    if v.count():
                        v.first.click()
                        return
            time.sleep(0.5)
        raise RuntimeError(f"could not find '{text}' to click")

    # -- visual export
    def visual(self, must_contain):
        """Return (visual-container, its visible body) for the table whose title or text contains must_contain."""
        groups = self.frame.locator(f"div.visualContainer[role='group'][aria-label^='{must_contain}']")
        if groups.count() == 0:
            groups = self.frame.locator("div.visualContainer[role='group']").filter(has_text=must_contain)
        n = groups.count()
        if n == 0:
            raise RuntimeError(f"no visual containing '{must_contain}'")
        best, area = None, -1
        for i in range(n):
            bb = groups.nth(i).bounding_box()
            if bb and bb["width"] * bb["height"] > area:
                best, area = groups.nth(i), bb["width"] * bb["height"]
        vc = self.frame.locator("visual-container").filter(has=best)
        return (vc.first if vc.count() else best), best

    def export(self, must_contain, dest: Path, tries=3):
        for attempt in range(1, tries + 1):
            try:
                vc, body = self.visual(must_contain)
                body.scroll_into_view_if_needed()
                bb = body.bounding_box()
                self.page.mouse.move(bb["x"] + bb["width"] / 2, bb["y"] + bb["height"] / 2)
                time.sleep(1)
                self.page.mouse.move(bb["x"] + bb["width"] - 60, bb["y"] + 40)
                time.sleep(1)
                btn = vc.locator("button.vcMenuBtn, button[aria-label='More options']")
                if btn.count() == 0:
                    btn = self._visible(self.frame.locator("button.vcMenuBtn"))
                btn.first.click(force=True)
                time.sleep(1)
                self._click_text("Export data")
                time.sleep(3)
                with self.page.expect_download(timeout=240_000) as dl:
                    self._click_text("Export", exact=True)
                tmp = dest.with_suffix(".part")
                dl.value.save_as(str(tmp))
                os.replace(tmp, dest)
                return
            except Exception as e:
                self.run.log(f"  export attempt {attempt} failed: {e.__class__.__name__}: {str(e)[:160]}")
                self.run.shot(self.page, f"export_{dest.stem}_{attempt}")
                if attempt == 1:
                    self.dump(f"export_{dest.stem}", ["Export", "More options", "Cancel", "couldn"])
                if self.frame.get_by_text(re.compile("couldn.t be created", re.I)).count():
                    raise RuntimeError("EXPORT_QUERY_ERROR")
                for _ in range(2):
                    try:
                        self.page.keyboard.press("Escape")
                    except Exception:
                        pass
                time.sleep(3)
        raise RuntimeError(f"export of '{must_contain}' failed after {tries} attempts")

    # -- date filter in the Filters pane
    def _card(self, field):
        cards = self.frame.locator("div.card.filterOutspaceModern, div.card").filter(
            has=self.frame.locator(f"[aria-label^='{field} ']"))
        if cards.count() == 0:
            raise RuntimeError(f"filter card '{field}' not found")
        return cards.last

    def _choose(self, select, option):
        select.click()
        time.sleep(0.7)
        opts = self._visible(self.frame.locator("mat-option, [role='option']").filter(
            has_text=re.compile(rf"^\s*{re.escape(option)}\s*$", re.I)))
        if opts.count() == 0:
            opts = self._visible(self.page.locator("mat-option, [role='option']").filter(
                has_text=re.compile(rf"^\s*{re.escape(option)}\s*$", re.I)))
        opts.first.click()
        time.sleep(0.7)

    def set_date_range(self, field, start: dt.date, end: dt.date):
        try:
            self._set_date_range(field, start, end)
        except Exception:
            self.dump(f"filter_{field.replace(' ', '_')}", ["Filter type", "is on or after", "is before", "yyyy", "Apply filter", field])
            raise

    def _set_date_range(self, field, start: dt.date, end: dt.date):
        card = self._card(field)
        card.scroll_into_view_if_needed()
        if self._visible(card.locator("button.applyFilter, mat-select")).count() == 0:
            card.locator("button[aria-label*='Expand or collapse']").first.click()
            time.sleep(1.5)
        ftype = card.locator("mat-select[aria-label='Filter type']")
        if ftype.count() and "advanced" not in (ftype.first.inner_text() or "").lower():
            self._choose(ftype.first, "Advanced filtering")
            time.sleep(1)
        sels = self._visible(card.locator("advanced-filter mat-select, fieldset.advanced mat-select"))
        ops = []
        for i in range(sels.count()):
            t = (sels.nth(i).inner_text() or "").strip().lower()
            if t in ("am", "pm"):
                continue
            ops.append(sels.nth(i))
        if len(ops) < 2:
            raise RuntimeError(f"found {len(ops)} operator dropdowns on '{field}'")
        if (ops[0].inner_text() or "").strip().lower() != "is on or after":
            self._choose(ops[0], "is on or after")
        if (ops[1].inner_text() or "").strip().lower() != "is before":
            self._choose(ops[1], "is before")
            time.sleep(0.7)
        inputs = self._visible(card.get_by_placeholder(re.compile("yyyy", re.I)))
        if inputs.count() < 2:
            inputs = self._visible(card.locator("advanced-filter input[type='text'], fieldset.advanced input"))
            inputs = [inputs.nth(i) for i in range(inputs.count()) if not re.fullmatch(r"\d{1,2}", inputs.nth(i).input_value() or "")]
        else:
            inputs = [inputs.nth(0), inputs.nth(1)]
        if len(inputs) < 2:
            raise RuntimeError(f"date inputs not found on '{field}'")
        for inp, d in ((inputs[0], start), (inputs[1], end)):
            inp.click()
            inp.press("Control+A")
            inp.type(f"{d.month}/{d.day}/{d.year}", delay=30)
            inp.press("Tab")
            time.sleep(0.3)
        apply = card.locator("button.applyFilter").first
        apply.click()
        time.sleep(1.5)
        want = f"{start.day}/{start.month:02d}/{start.year}"
        title = card.locator(f"[aria-label^='{field} ']").first
        for i in range(30):
            if want in (title.get_attribute("aria-label") or "") or want in (card.inner_text() or ""):
                break
            if i == 5:
                apply.click()
            time.sleep(1)
        else:
            raise RuntimeError(f"filter '{field}' did not apply ({want})")
        time.sleep(8)

    def clear_filter(self, field):
        try:
            card = self._card(field)
            card.hover()
            card.locator("button[aria-label*='Clear filter' i], button[title*='Clear filter' i]").first.click()
            time.sleep(6)
        except Exception as e:
            self.run.log(f"  could not clear {field}: {e}")


# ----------------------------------------------------------------------------- jobs
def year_ranges(first, last):
    return [(dt.date(y, 1, 1), dt.date(y + 1, 1, 1), str(y)) for y in range(first, last + 1)]


def month_ranges(data_date: dt.date):
    cur = dt.date(data_date.year, data_date.month, 1)
    prev = (cur - dt.timedelta(days=1)).replace(day=1)
    nxt = lambda d: dt.date(d.year + (d.month == 12), d.month % 12 + 1, 1)
    return [(prev, nxt(prev), f"{prev.year}_{prev.month:02d}"), (cur, nxt(cur), f"{cur.year}_{cur.month:02d}")]


def do_export(run, rep, must, dest, expect_foot):
    rep.export(must, dest)
    rows, foot, total = footer_of(dest)
    ok = (expect_foot in foot) if expect_foot else foot.startswith("No filters")
    run.log(f"  {dest.name}: {rows} rows, total={total}, footer='{foot}' -> {'OK' if ok else 'MISMATCH'}")
    if not ok:
        raise RuntimeError(f"{dest.name}: footer '{foot}' does not match '{expect_foot or 'No filters applied'}'")
    run.summary["files"][dest.name] = {"rows": rows, "total": total, "footer": foot}


def filtered_series(run, rep, field, must, prefix, ranges):
    failed = []
    for start, end, tag in ranges:
        dest = run.out / f"{prefix}{tag}.xlsx"
        for attempt in (1, 2):
            try:
                rep.set_date_range(field, start, end)
                do_export(run, rep, must, dest, expected_filter(field, start, end))
                break
            except Exception as e:
                run.log(f"  {dest.name} attempt {attempt}: {e}")
                run.shot(rep.page, f"{dest.stem}_{attempt}")
                if "EXPORT_QUERY_ERROR" in str(e):
                    raise
        else:
            failed.append(dest.name)
    rep.clear_filter(field)
    return failed


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", default=str(Path.home() / "Downloads" / "VEU_Exports" / "latest"))
    ap.add_argument("--headed", action="store_true")
    ap.add_argument("--only", choices=["veecs", "months", "activities", "aps"])
    ap.add_argument("--no-archive", action="store_true", help="don't keep a dated copy next to the output folder")
    ap.add_argument("--quick", action="store_true", help="test mode: only the current year/month plus all-time exports")
    ap.add_argument("--browser", default="msedge", help="msedge (default, built into Windows), chrome, or chromium")
    a = ap.parse_args()

    out = Path(a.out)
    if out.exists() and not a.only:
        for f in out.glob("*"):
            if f.is_file():
                f.unlink()
    run = Run(out, a.headed)
    want = lambda s: a.only in (None, s)
    status = "ok"

    with sync_playwright() as pw:
        kw = {"headless": not a.headed}
        if a.browser != "chromium":
            kw["channel"] = a.browser
        browser = pw.chromium.launch(**kw)
        ctx = browser.new_context(accept_downloads=True, viewport={"width": 1600, "height": 1000}, locale="en-AU")
        page = ctx.new_page()
        page.set_default_timeout(60_000)
        rep = Report(run, page)

        def section(name, fn, retries=2):
            nonlocal status
            for attempt in range(1, retries + 1):
                try:
                    res = fn()
                    if res:
                        run.summary["errors"].append(f"{name}: missing {', '.join(res)}")
                        status = "partial"
                    return
                except Exception as e:
                    run.log(f"[{name}] failed (attempt {attempt}): {e}")
                    run.log(traceback.format_exc()[-1500:])
                    run.shot(page, f"{name}_fail_{attempt}")
                    try:
                        rep.open()          # fresh embed token / clean state
                    except Exception as e2:
                        run.log(f"reopen failed: {e2}")
            run.summary["errors"].append(f"{name}: failed")
            status = "partial"

        try:
            rep.open()
            s = rep.read_summary()
            run.summary.update(s)
            run.log("summary:", s)
            lr = s.get("last_refreshed")
            refreshed = dt.datetime.strptime(lr, "%d/%m/%Y %I:%M:%S %p").date() if lr else dt.date.today()
            data_date = refreshed - dt.timedelta(days=1)
            run.summary["registry_date"] = refreshed.isoformat()
            run.summary["data_date"] = data_date.isoformat()

            def veecs():
                do_export(run, rep, "VEEC Selection Summary", run.out / "veecs.xlsx", None)
                return filtered_series(run, rep, "Creation Date", "VEEC Selection Summary", "veecs_",
                                       year_ranges(data_date.year if a.quick else VEEC_FIRST_YEAR, data_date.year))

            def months():
                return filtered_series(run, rep, "Creation Date", "VEEC Selection Summary", "veecs_m_", month_ranges(data_date))

            def activities():
                rep.goto_tab("Activities", "No. of Activities")
                do_export(run, rep, "No. of Activities", run.out / "activities.xlsx", None)
                return filtered_series(run, rep, "Activity Date", "No. of Activities", "activities_",
                                       year_ranges(data_date.year if a.quick else ACT_FIRST_YEAR, data_date.year))

            def aps():
                rep.goto_tab("Accredited Persons", "Business Name")
                do_export(run, rep, "Business Name", run.out / "aps.xlsx", None)

            if want("veecs"): section("veecs", veecs)
            if want("months"):
                rep.open(); section("months", months)
            if want("activities"):
                rep.open(); section("activities", activities)
            if want("aps"):
                rep.open(); section("aps", aps)
        except Exception as e:
            status = "failed"
            run.summary["errors"].append(f"fatal: {e}")
            run.log("FATAL", e, traceback.format_exc()[-1500:])
            run.shot(page, "fatal")
        finally:
            ctx.close(); browser.close()

    run.summary["status"] = status
    run.summary["finished"] = dt.datetime.now().isoformat(timespec="seconds")
    (out / "summary.json").write_text(json.dumps(run.summary, indent=1))
    run.log("STATUS:", status, run.summary["errors"])
    run.logf.close()
    if not a.only and not a.no_archive:   # keep a dated archive copy
        arch = out.parent / run.summary.get("registry_date", dt.date.today().isoformat())
        shutil.copytree(out, arch, dirs_exist_ok=True)
    sys.exit(0 if status == "ok" else 1)


if __name__ == "__main__":
    main()
