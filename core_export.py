"""CORE Markets VEEC trade-history pull - runs on GitHub's servers.

Signs in to CORE Markets with the CORE_EMAIL / CORE_PASSWORD repository secrets, opens the VEEC trade
history for the last 14 days and reads every page of the table (the same rows a person sees).
The rows are written to raw_pull.txt (the workflow encrypts it before saving - nothing readable is
published) and a status file without any trade data.

Usage: python core_export.py <out_dir>
Writes <out_dir>/raw_pull.txt (plain, NOT committed) and <out_dir>/core_status.json (committed).
Never prints trade data or credentials.
"""
import datetime as dt, json, os, re, sys, time, urllib.parse
from pathlib import Path
from zoneinfo import ZoneInfo

from playwright.sync_api import sync_playwright

MEL = ZoneInfo("Australia/Melbourne")
LOGIN = "https://app.coremarkets.co/login"
HISTORY = "https://app.coremarkets.co/markets/environmental/australia/trade-history"
DAYS_BACK = 14

SCRAPE = """async () => {
  const sleep = ms => new Promise(r => setTimeout(r, ms)); await sleep(3000);
  const out = []; const grab = () => [...document.querySelectorAll('tbody tr')].map(tr => [...tr.querySelectorAll('td')].map(td => td.textContent.trim()).join('|'));
  for (let i = 0; i < 40; i++) {
    const rows = grab(); out.push(...rows);
    const nx = document.querySelector('.ant-pagination-next');
    if (!nx || nx.classList.contains('ant-pagination-disabled') || nx.getAttribute('aria-disabled') === 'true') break;
    const first = rows[0]; (nx.querySelector('button') || nx).click();
    for (let j = 0; j < 50; j++) { await sleep(200); if (grab()[0] !== first) break; }
  }
  return out.filter(r => r.split('|').length >= 4);
}"""


def first_visible(page, selectors, timeout=15):
    end = time.time() + timeout
    while time.time() < end:
        for s in selectors:
            loc = page.locator(s)
            for i in range(loc.count()):
                if loc.nth(i).is_visible():
                    return loc.nth(i)
        time.sleep(0.5)
    return None


DIAG = {}

PAGE_INFO = """() => ({
  url: location.href.split('?')[0],
  inputs: [...document.querySelectorAll('input')].filter(i => i.offsetParent).map(i => ({type: i.type, name: i.name, id: i.id, ph: i.placeholder})),
  buttons: [...document.querySelectorAll('button, [role=button], a.ant-btn')].filter(b => b.offsetParent).map(b => b.textContent.trim().slice(0, 40)).filter(Boolean).slice(0, 15),
  messages: [...document.querySelectorAll('[role=alert], .ant-message, .ant-alert, .ant-form-item-explain, .error, [class*=error i]')].map(e => e.textContent.trim().slice(0, 120)).filter(Boolean).slice(0, 5),
  headings: [...document.querySelectorAll('h1, h2, h3')].map(h => h.textContent.trim().slice(0, 80)).filter(Boolean).slice(0, 5)
})"""


def note(page, tag):
    try:
        DIAG[tag] = page.evaluate(PAGE_INFO)
    except Exception as e:
        DIAG[tag] = str(e)[:100]


def login(page, email, password):
    page.goto(LOGIN, wait_until="domcontentloaded", timeout=90_000)
    time.sleep(3)
    note(page, "login_page")
    if "/login" not in page.url and "signin" not in page.url.lower():
        return True
    user = first_visible(page, ["input[type='email']", "input[autocomplete='username']", "input[name*='email' i]",
                                "input[id*='email' i]", "input[placeholder*='email' i]", "input[type='text']"])
    if not user:
        raise RuntimeError("login form not found (email field)")
    user.fill(email)
    pw = first_visible(page, ["input[type='password']"], timeout=3)
    if not pw:   # two-step form: email first, then password
        nxt = first_visible(page, ["button:has-text('Next')", "button:has-text('Continue')", "button[type='submit']"], timeout=5)
        if nxt:
            nxt.click()
        pw = first_visible(page, ["input[type='password']"], timeout=15)
    if not pw:
        raise RuntimeError("login form not found (password field)")
    pw.fill(password)
    btn = first_visible(page, ["button[type='submit']", "button:has-text('Log in')", "button:has-text('Login')",
                               "button:has-text('Sign in')", "button:has-text('Continue')"], timeout=5)
    if btn:
        btn.click()
    else:
        pw.press("Enter")
    for _ in range(60):
        time.sleep(1)
        try:
            path = page.evaluate("location.pathname")
            pw_visible = page.locator("input[type='password']").first.is_visible() if page.locator("input[type='password']").count() else False
        except Exception:
            continue   # page is navigating
        if not path.startswith("/login") or not pw_visible:
            time.sleep(3)
            if not page.evaluate("location.pathname").startswith("/login"):
                return True
    note(page, "after_submit")
    raise RuntimeError("still on the login page after signing in (wrong password, extra verification, or the page changed)")


def main():
    out = Path(sys.argv[1] if len(sys.argv) > 1 else "exports/core")
    out.mkdir(parents=True, exist_ok=True)
    now = dt.datetime.now(MEL)
    status = {"pulled_at": now.isoformat(timespec="seconds"), "status": "failed", "rows": 0, "window_days": DAYS_BACK}
    email, password = os.environ.get("CORE_EMAIL", ""), os.environ.get("CORE_PASSWORD", "")
    try:
        if not email or not password:
            raise RuntimeError("CORE_EMAIL / CORE_PASSWORD secrets are not set")
        off = now.strftime("%z"); off = f"{off[:3]}:{off[3:]}"
        frm = (now - dt.timedelta(days=DAYS_BACK)).strftime("%Y-%m-%d")
        to = (now + dt.timedelta(days=1)).strftime("%Y-%m-%d")
        filt = {"code": "VEEC", "tradeTime": {"from": f"{frm}T00:00:00{off}", "to": f"{to}T23:59:59{off}", "bounds": "[]"}}
        url = HISTORY + "?tradeFilter=" + urllib.parse.quote(json.dumps(filt, separators=(",", ":")))
        with sync_playwright() as pw:
            b = pw.chromium.launch(headless=True)
            ctx = b.new_context(viewport={"width": 1600, "height": 1000}, locale="en-AU", timezone_id="Australia/Melbourne")
            page = ctx.new_page()
            page.set_default_timeout(60_000)
            login(page, email, password)
            page.goto(url, wait_until="domcontentloaded", timeout=90_000)
            for _ in range(30):
                if page.locator("tbody tr").count() or page.get_by_text("No records", exact=False).count():
                    break
                time.sleep(1)
            if "/login" in page.url:
                raise RuntimeError("redirected to the login page when opening trade history")
            rows = page.evaluate(SCRAPE)
            b.close()
        (out / "raw_pull.txt").write_text("\n".join(rows) + ("\n" if rows else ""))
        status.update(status="ok" if rows else "empty", rows=len(rows), window_from=frm, window_to=to)
    except Exception as e:
        status["error"] = str(e)[:300]
        status["page"] = DIAG
    text = json.dumps(status, indent=1)
    text = re.sub(r"[\w.+-]+@[\w-]+\.[\w.]+", "[email]", text)      # never publish an email address
    if password:
        text = text.replace(password, "[hidden]")
    (out / "core_status.json").write_text(text)
    print("CORE pull:", status["status"], status["rows"], "rows", status.get("error", ""))
    sys.exit(0 if status["status"] in ("ok", "empty") else 1)


if __name__ == "__main__":
    main()
"""CORE Markets VEEC trade-history pull - runs on GitHub's servers.

Signs in to CORE Markets with the CORE_EMAIL / CORE_PASSWORD repository secrets, opens the VEEC trade
history for the last 14 days and reads every page of the table (the same rows a person sees).
The rows are written to raw_pull.txt (the workflow encrypts it before saving - nothing readable is
published) and a status file without any trade data.

Usage: python core_export.py <out_dir>
Writes <out_dir>/raw_pull.txt (plain, NOT committed) and <out_dir>/core_status.json (committed).
Never prints trade data or credentials.
"""
import datetime as dt, json, os, re, sys, time, urllib.parse
from pathlib import Path
from zoneinfo import ZoneInfo

from playwright.sync_api import sync_playwright

MEL = ZoneInfo("Australia/Melbourne")
LOGIN = "https://app.coremarkets.co/login"
HISTORY = "https://app.coremarkets.co/markets/environmental/australia/trade-history"
DAYS_BACK = 14

SCRAPE = """async () => {
  const sleep = ms => new Promise(r => setTimeout(r, ms)); await sleep(3000);
  const out = []; const grab = () => [...document.querySelectorAll('tbody tr')].map(tr => [...tr.querySelectorAll('td')].map(td => td.textContent.trim()).join('|'));
  for (let i = 0; i < 40; i++) {
    const rows = grab(); out.push(...rows);
    const nx = document.querySelector('.ant-pagination-next');
    if (!nx || nx.classList.contains('ant-pagination-disabled') || nx.getAttribute('aria-disabled') === 'true') break;
    const first = rows[0]; (nx.querySelector('button') || nx).click();
    for (let j = 0; j < 50; j++) { await sleep(200); if (grab()[0] !== first) break; }
  }
  return out.filter(r => r.split('|').length >= 4);
}"""


def first_visible(page, selectors, timeout=15):
    end = time.time() + timeout
    while time.time() < end:
        for s in selectors:
            loc = page.locator(s)
            for i in range(loc.count()):
                if loc.nth(i).is_visible():
                    return loc.nth(i)
        time.sleep(0.5)
    return None


DIAG = {}

PAGE_INFO = """() => ({
  url: location.href.split('?')[0],
  inputs: [...document.querySelectorAll('input')].filter(i => i.offsetParent).map(i => ({type: i.type, name: i.name, id: i.id, ph: i.placeholder})),
  buttons: [...document.querySelectorAll('button, [role=button], a.ant-btn')].filter(b => b.offsetParent).map(b => b.textContent.trim().slice(0, 40)).filter(Boolean).slice(0, 15),
  messages: [...document.querySelectorAll('[role=alert], .ant-message, .ant-alert, .ant-form-item-explain, .error, [class*=error i]')].map(e => e.textContent.trim().slice(0, 120)).filter(Boolean).slice(0, 5),
  headings: [...document.querySelectorAll('h1, h2, h3')].map(h => h.textContent.trim().slice(0, 80)).filter(Boolean).slice(0, 5)
})"""


def note(page, tag):
    try:
        DIAG[tag] = page.evaluate(PAGE_INFO)
    except Exception as e:
        DIAG[tag] = str(e)[:100]


def login(page, email, password):
    page.goto(LOGIN, wait_until="domcontentloaded", timeout=90_000)
    time.sleep(3)
    note(page, "login_page")
    if "/login" not in page.url and "signin" not in page.url.lower():
        return True
    user = first_visible(page, ["input[type='email']", "input[autocomplete='username']", "input[name*='email' i]",
                                "input[id*='email' i]", "input[placeholder*='email' i]", "input[type='text']"])
    if not user:
        raise RuntimeError("login form not found (email field)")
    user.fill(email)
    pw = first_visible(page, ["input[type='password']"], timeout=3)
    if not pw:   # two-step form: email first, then password
        nxt = first_visible(page, ["button:has-text('Next')", "button:has-text('Continue')", "button[type='submit']"], timeout=5)
        if nxt:
            nxt.click()
        pw = first_visible(page, ["input[type='password']"], timeout=15)
    if not pw:
        raise RuntimeError("login form not found (password field)")
    pw.fill(password)
    btn = first_visible(page, ["button[type='submit']", "button:has-text('Log in')", "button:has-text('Login')",
                               "button:has-text('Sign in')", "button:has-text('Continue')"], timeout=5)
    if btn:
        btn.click()
    else:
        pw.press("Enter")
    for _ in range(60):
        time.sleep(1)
        if "/login" not in page.url and "signin" not in page.url.lower():
            return True
    note(page, "after_submit")
    raise RuntimeError("still on the login page after signing in (wrong password, extra verification, or the page changed)")


def main():
    out = Path(sys.argv[1] if len(sys.argv) > 1 else "exports/core")
    out.mkdir(parents=True, exist_ok=True)
    now = dt.datetime.now(MEL)
    status = {"pulled_at": now.isoformat(timespec="seconds"), "status": "failed", "rows": 0, "window_days": DAYS_BACK}
    email, password = os.environ.get("CORE_EMAIL", ""), os.environ.get("CORE_PASSWORD", "")
    try:
        if not email or not password:
            raise RuntimeError("CORE_EMAIL / CORE_PASSWORD secrets are not set")
        off = now.strftime("%z"); off = f"{off[:3]}:{off[3:]}"
        frm = (now - dt.timedelta(days=DAYS_BACK)).strftime("%Y-%m-%d")
        to = (now + dt.timedelta(days=1)).strftime("%Y-%m-%d")
        filt = {"code": "VEEC", "tradeTime": {"from": f"{frm}T00:00:00{off}", "to": f"{to}T23:59:59{off}", "bounds": "[]"}}
        url = HISTORY + "?tradeFilter=" + urllib.parse.quote(json.dumps(filt, separators=(",", ":")))
        with sync_playwright() as pw:
            b = pw.chromium.launch(headless=True)
            ctx = b.new_context(viewport={"width": 1600, "height": 1000}, locale="en-AU", timezone_id="Australia/Melbourne")
            page = ctx.new_page()
            page.set_default_timeout(60_000)
            login(page, email, password)
            page.goto(url, wait_until="domcontentloaded", timeout=90_000)
            for _ in range(30):
                if page.locator("tbody tr").count() or page.get_by_text("No records", exact=False).count():
                    break
                time.sleep(1)
            if "/login" in page.url:
                raise RuntimeError("redirected to the login page when opening trade history")
            rows = page.evaluate(SCRAPE)
            b.close()
        (out / "raw_pull.txt").write_text("\n".join(rows) + ("\n" if rows else ""))
        status.update(status="ok" if rows else "empty", rows=len(rows), window_from=frm, window_to=to)
    except Exception as e:
        status["error"] = str(e)[:300]
        status["page"] = DIAG
    text = json.dumps(status, indent=1)
    text = re.sub(r"[\w.+-]+@[\w-]+\.[\w.]+", "[email]", text)      # never publish an email address
    if password:
        text = text.replace(password, "[hidden]")
    (out / "core_status.json").write_text(text)
    print("CORE pull:", status["status"], status["rows"], "rows", status.get("error", ""))
    sys.exit(0 if status["status"] in ("ok", "empty") else 1)


if __name__ == "__main__":
    main()
