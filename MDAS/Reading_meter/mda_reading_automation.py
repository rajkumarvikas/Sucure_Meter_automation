"""
MDA (mda.mahadiscom.in) - Meter Data Availability -> Excel automation
=====================================================================

Kya karta hai (recording 20261217_163336 ke hisaab se):
  1. Login (username/password + captcha aap manually daalte ho).
  2. Meter Data > Meter Data Availability:
        Attached to = Transformer, Status = ALL, Search = Meter Serial Number
  3. Excel ke har meter ko search karta hai.
  4. Reading Date ke niche kuch nahi aaya (ya "No Result(s) found") -> Excel me "Not reading".
  5. Reading Date aaya -> us par click -> naye tab me Readings History page:
        * Last reading (sabse nayi date) ka KW        -> End_Day
        * Last reading ki DATE and TIME (jaisi page par hai) -> End_Date
        * Last reading wale mahine ka 1 tareekh ka KW  -> Start_Day
          (1 tareekh ko KW khali ho to 2, phir 3 ... jab tak KW mile)
  6. Har meter ka screenshot ek folder me save hota hai.

Chalane ka tarika:
    pip install playwright openpyxl
    playwright install chromium
    python mda_reading_automation.py meters.xlsx

Password: environment variable MDA_PASSWORD me rakho, warna script puchh lega.
Excel me ye headers hone chahiye (row 1-10 me kahin bhi): Start_Day, End_Day, End_Date
aur meter number wala column (header jaise "Meter Serial Number" / "Meter No").
Header ka naam alag ho to:  --meter-col "Aapka Header"
"""

import argparse
import csv
from collections import deque
import getpass
import os
import re
import shutil
import sys
from datetime import datetime
from pathlib import Path
from urllib.parse import urljoin

from openpyxl import load_workbook
from playwright.sync_api import TimeoutError as PWTimeout
from playwright.sync_api import sync_playwright

# --------------------------------------------------------------------------
# Settings
# --------------------------------------------------------------------------
BASE_URL = "https://mda.mahadiscom.in/mda/"
SEARCH_URL = "https://mda.mahadiscom.in/mda/mda?uiActionName=getSearchDataAvailablity"
USERNAME = "99991001"

ATTACHED_TO = "Transformer"
STATUS = "ALL"
SEARCH_BY = "Meter Serial Number"

NOT_READING = "Not reading"       # Reading Date na aaye to Excel me ye likhna hai
KW_EMPTY = "KW empty"             # koi KW value hi na mile to (check karne ke liye)

# "Not reading" in teeno cells me likha jata hai
NOT_READING_COLUMNS = ("start_day", "end_day", "end_date")

METER_HEADER_CANDIDATES = [
    "meter serial number", "meter sr no", "meter sr. no.", "meter serial no",
    "meter number", "meter no", "meter",
]

NAV_TIMEOUT = 60_000


# --------------------------------------------------------------------------
# Helpers
# --------------------------------------------------------------------------
def norm(s):
    return re.sub(r"[\s_.\-]+", " ", str(s or "")).strip().lower()


DATE_RE = re.compile(
    r"(\d{1,2})-([A-Za-z]{3})-(\d{4})\s+(\d{1,2})[.:](\d{2})[.:](\d{2})\s*(AM|PM)?",
    re.I,
)


def parse_dt(text):
    """'29-Jul-2026 09.02.54 AM' -> datetime (colon ya dot dono chalega)."""
    m = DATE_RE.search(text or "")
    if not m:
        return None
    d, mon, y, hh, mm, ss, ap = m.groups()
    hh = int(hh)
    if ap:
        ap = ap.upper()
        if ap == "PM" and hh != 12:
            hh += 12
        if ap == "AM" and hh == 12:
            hh = 0
    try:
        return datetime.strptime(f"{int(d):02d}-{mon.title()}-{y}", "%d-%b-%Y").replace(
            hour=hh, minute=int(mm), second=int(ss)
        )
    except ValueError:
        return None


def parse_kw(text):
    t = (text or "").strip().replace(",", "")
    if not t:
        return None
    try:
        return float(t)
    except ValueError:
        return None


def pick_readings(rows):
    """
    rows: [{'date_text': str, 'kw_text': str}, ...]  (page ke order me)
    Return dict: start_kw, end_kw, end_date_text, start_date_text, note
    Rule:
      * Last reading  = sabse nayi DATE and TIME wali row
      * End_Day       = us row ka KW,  End_Date = us row ki date text (as is)
      * Start_Day     = earliest reading of that month with a KW that is not empty and not bigger than End_Day
    """
    parsed = []
    for r in rows:
        dt = parse_dt(r["date_text"])
        if dt is not None:
            parsed.append((dt, r["date_text"].strip(), parse_kw(r["kw_text"]), r["kw_text"].strip()))
    if not parsed:
        return None

    parsed.sort(key=lambda x: x[0])
    last = parsed[-1]
    same_month = [p for p in parsed if (p[0].year, p[0].month) == (last[0].year, last[0].month)]

    # Start_Day must never be bigger than End_Day:
    # walk the month from the earliest reading, skip empty KW and any KW > End_Day KW.
    end_kw = last[2]
    skipped_high = 0
    start = None
    for p in same_month:
        if p[2] is None:
            continue
        if end_kw is not None and p[2] > end_kw:
            skipped_high += 1
            continue
        start = p
        break

    notes = []
    if last[2] is None:
        notes.append("KW is empty for the last reading")
    if skipped_high:
        notes.append(f"skipped {skipped_high} start reading(s) bigger than End_Day")
    if start is None:
        notes.append("no start KW (<= End_Day) found this month")

    return {
        "end_kw": last[2],
        "end_date_text": last[1],
        "start_kw": start[2] if start else None,
        "start_date_text": start[1] if start else "",
        "note": "; ".join(notes),
    }


# --------------------------------------------------------------------------
# Excel
# --------------------------------------------------------------------------
class Sheet:
    def __init__(self, path, sheet_name, meter_header):
        self.path = Path(path)
        self.wb = load_workbook(self.path)
        self.ws = self.wb[sheet_name] if sheet_name else self.wb.active
        self.header_row = None
        self.cols = {}
        self._find_headers(meter_header)

    def _find_headers(self, meter_header):
        for r in range(1, 11):
            names = {}
            for c in range(1, self.ws.max_column + 1):
                v = self.ws.cell(r, c).value
                if v is not None and str(v).strip():
                    names[norm(v)] = c
            if "start day" in names and "end day" in names and "end date" in names:
                self.header_row = r
                self.cols["start_day"] = names["start day"]
                self.cols["end_day"] = names["end day"]
                self.cols["end_date"] = names["end date"]
                cands = [norm(meter_header)] if meter_header else METER_HEADER_CANDIDATES
                for cand in cands:
                    if cand in names:
                        self.cols["meter"] = names[cand]
                        break
                if "meter" not in self.cols:
                    raise SystemExit(
                        "Meter number column not found. Excel headers: "
                        f"{[self.ws.cell(r, c).value for c in range(1, self.ws.max_column + 1)]}\n"
                        'Pass it with:  --meter-col "header name"'
                    )
                return
        raise SystemExit("Start_Day / End_Day / End_Date headers not found in rows 1-10.")

    def meters(self):
        out = []
        for r in range(self.header_row + 1, self.ws.max_row + 1):
            v = self.ws.cell(r, self.cols["meter"]).value
            if v is None or not str(v).strip():
                continue
            if isinstance(v, float) and v.is_integer():
                v = int(v)
            out.append((r, str(v).strip()))
        return out

    def already_done(self, row):
        return any(
            self.ws.cell(row, self.cols[k]).value not in (None, "")
            for k in ("start_day", "end_day", "end_date")
        )

    def write(self, row, **vals):
        for k, v in vals.items():
            self.ws.cell(row, self.cols[k]).value = v
        self.save()

    def save(self):
        try:
            self.wb.save(self.path)
        except PermissionError:
            input(f"'{self.path.name}' is open in Excel. Close it and press Enter...")
            self.wb.save(self.path)


# --------------------------------------------------------------------------
# Browser steps
# --------------------------------------------------------------------------
REFERER = "https://mda.mahadiscom.in/mda/mda"

# ---- network log: session kab/kaise gayi, ye pata karne ke liye (passwords/cookie values kabhi nahi likhte)
NET_LOG_PATH = None
NET_RECENT = deque(maxlen=30)


def _short(url):
    url = re.sub(r"(jsessionid=)[^?&/#;]+", r"\1***", url, flags=re.I)
    return url.replace("https://mda.mahadiscom.in", "")[:170]


def _net_write(line):
    line = f"{datetime.now():%H:%M:%S} {line}"
    NET_RECENT.append(line)
    if NET_LOG_PATH:
        try:
            with open(NET_LOG_PATH, "a", encoding="utf-8") as f:
                f.write(line + "\n")
        except Exception:
            pass


def attach_net_log(ctx):
    def on_request(r):
        try:
            if r.resource_type in ("document", "xhr", "fetch") and "mahadiscom.in" in r.url:
                _net_write(f"REQ  {r.method} {_short(r.url)} ({r.resource_type})")
        except Exception:
            pass

    def on_response(r):
        try:
            rq = r.request
            if rq.resource_type in ("document", "xhr", "fetch") and "mahadiscom.in" in r.url:
                names = ""
                sc = r.headers.get("set-cookie", "")
                if sc:
                    names = " SET-COOKIE=" + ",".join(sorted({c.split("=")[0].strip() for c in sc.split("\n")}))
                _net_write(f"RESP {r.status} {_short(r.url)}{names}")
        except Exception:
            pass

    ctx.on("request", on_request)
    ctx.on("response", on_response)


def log_marker(ctx, text):
    try:
        names = sorted({c["name"] for c in ctx.cookies()})
    except Exception:
        names = ["?"]
    _net_write(f"===== {text} | cookie names={names}")


class SessionLost(Exception):
    """Site ne session kho di (HTTP 500 nav_hmenu.jsp / login page wapas aa gaya)."""


SESSION_TEXT_JS = "() => (document.body ? document.body.innerText : '').slice(0, 600)"


def check_session_page(pg):
    """Page 500-error ya login page ho to SessionLost raise karo."""
    try:
        txt = pg.evaluate(SESSION_TEXT_JS)
        has_login_form = pg.locator("#username").count() > 0 and pg.locator("#password").count() > 0
    except Exception:
        return
    if re.search(r"HTTP Status 500|Internal Server Error|nav_hmenu\.jsp", txt, re.I) or has_login_form:
        raise SessionLost(txt.strip().splitlines()[0] if txt.strip() else "login page")


PWD_CACHE = []


def is_logged_out(pg):
    """True only if the page really is the login page or the 500 error page."""
    try:
        if not pg.is_closed():
            check_session_page(pg)
    except SessionLost:
        return True
    return False


def relogin(page):
    """Drop the dead session cookies, log in again and open the search page."""
    page.context.clear_cookies()
    login(page)
    open_search_page(page)


def login(page):
    page.goto(BASE_URL, wait_until="domcontentloaded", timeout=NAV_TIMEOUT)
    if page.locator("#username").count() == 0:
        print("Already logged in.")
        return
    page.fill("#username", USERNAME)
    pwd = os.environ.get("MDA_PASSWORD") or (PWD_CACHE[0] if PWD_CACHE else getpass.getpass("MDA password: "))
    page.fill("#password", pwd)
    print("\a>>> Enter the CAPTCHA in the browser and click Sign in. Waiting...")
    page.wait_for_url(re.compile(r"/mda/mda"), timeout=300_000)
    page.wait_for_load_state("domcontentloaded")
    PWD_CACHE[:] = [pwd]
    print("Logged in.")


def open_search_page(page, direct=False):
    if direct:
        page.goto(SEARCH_URL, referer=REFERER, wait_until="domcontentloaded", timeout=NAV_TIMEOUT)
        page.wait_for_selector("#installpointtype", timeout=NAV_TIMEOUT)
    else:
        try:
            page.hover("text=Meter Data >> nth=0", timeout=5000)
            page.click("#dropmenu_search a:has-text('Meter Data Availability')", timeout=5000)
            page.wait_for_selector("#installpointtype", timeout=15000)
        except PWTimeout:
            page.goto(SEARCH_URL, referer=REFERER, wait_until="domcontentloaded", timeout=NAV_TIMEOUT)
            page.wait_for_selector("#installpointtype", timeout=NAV_TIMEOUT)
    page.select_option("#installpointtype", label=ATTACHED_TO)
    page.select_option("#statusresult", label=STATUS)
    page.select_option("#searchCriteria2", label=SEARCH_BY)


def search_meter(page, meter):
    page.fill("#data", meter)
    # purane page par marker lagao: search ke baad page naya load hoga to marker gayab ho jayega.
    # Isse purane meter ka stale result kabhi nahi padha jayega.
    page.evaluate(
        """() => { const t = document.querySelector('#table_grid');
                   window.__mda_old = true; window.__mda_sig = t ? t.innerText : ''; }"""
    )
    page.click("#Search")
    page.wait_for_function(
        """(m) => {
            if (document.querySelector('#username')) return true;
            if (/HTTP Status 500|Internal Server Error/i.test(document.body ? document.body.innerText : '')) return true;
            const d = document.querySelector('#data'), t = document.querySelector('#table_grid');
            if (!d || !t || d.value.trim() !== m) return false;
            if (!window.__mda_old) return true;           // naya page load ho gaya
            return t.innerText !== window.__mda_sig;       // (agar AJAX ho to table badal gayi)
        }""",
        arg=meter,
        timeout=NAV_TIMEOUT,
    )
    check_session_page(page)


GRID_JS = """
() => {
  const t = document.querySelector('#table_grid');
  const rows = Array.from(t.rows).map(r => Array.from(r.cells).map(c => c.innerText.trim()));
  return rows;
}
"""


def read_search_row(page, meter):
    """
    Return (state, data_rows_count, link_locator|None)
    state: 'no_result' | 'no_reading_date' | 'has_reading_date'
    """
    rows = page.evaluate(GRID_JS)
    if not rows:
        return "no_result", 0, None
    header = [c.lower() for c in rows[0]]
    data = [r for r in rows[1:] if any(x.strip() for x in r)]
    if not data or any("no result" in " ".join(r).lower() for r in data):
        return "no_result", 0, None
    if "reading date" not in header:
        raise RuntimeError(f"'Reading Date' column header not found: {rows[0]}")
    mi = next((i for i, h in enumerate(header) if h.startswith("meter sr")), None)
    if mi is not None and mi < len(data[0]):
        found = data[0][mi].strip().upper()
        if found != meter.strip().upper():
            raise RuntimeError(f"Result is for the wrong meter (searched: {meter}, page shows: {found}), nothing written")
    idx = header.index("reading date")  # 0-based, header aur data me same index
    cell_text = data[0][idx].strip() if idx < len(data[0]) else ""
    if not cell_text or parse_dt(cell_text) is None:
        return "no_reading_date", len(data), None
    link = page.locator(f"#table_grid tr:nth-of-type(2) > td:nth-of-type({idx + 1}) a")
    return "has_reading_date", len(data), link


HISTORY_JS = """
() => {
  const cells = Array.from(document.querySelectorAll('th, td'))
      .filter(c => /^date and time$/i.test(c.innerText.trim()));
  for (const hc of cells) {
    const hr = hc.closest('tr'); const table = hc.closest('table');
    const heads = Array.from(hr.cells).map(c => c.innerText.trim().replace(/\\s+/g, ' '));
    const di = heads.findIndex(h => /^date and time$/i.test(h));
    const ki = heads.findIndex(h => /^kw$/i.test(h));
    if (ki < 0) continue;
    const out = [];
    for (let i = hr.rowIndex + 1; i < table.rows.length; i++) {
      const r = table.rows[i];
      if (r.cells.length <= ki) continue;
      out.push({date_text: r.cells[di].innerText.trim(), kw_text: r.cells[ki].innerText.trim()});
    }
    return {heads, rows: out};
  }
  return null;
}
"""


FORCE_SHOW_JS = r"""
() => {
  const c = Array.from(document.querySelectorAll('th,td'))
      .find(c => /^date and time$/i.test(c.textContent.trim()));
  if (!c) return false;
  let e = c;
  while (e && e !== document.body) {
    const cs = getComputedStyle(e);
    const disp = e.tagName === 'TABLE' ? 'table' : e.tagName === 'TR' ? 'table-row'
               : (e.tagName === 'TD' || e.tagName === 'TH') ? 'table-cell' : 'block';
    if (cs.display === 'none') e.style.setProperty('display', disp, 'important');
    if (cs.visibility === 'hidden') e.style.setProperty('visibility', 'visible', 'important');
    e = e.parentElement;
  }
  return true;
}
"""

CLIP_JS = r"""
() => {
  const matches = Array.from(document.querySelectorAll('body *'))
      .filter(e => /Readings Import/i.test(e.textContent || ''));
  const leaf = matches.find(e => !Array.from(e.children).some(ch => /Readings Import/i.test(ch.textContent || '')));
  const cell = Array.from(document.querySelectorAll('th,td'))
      .find(c => /^date and time$/i.test(c.textContent.trim()));
  if (!leaf || !cell) return null;
  const h = leaf.getBoundingClientRect();
  const t = cell.closest('table').getBoundingClientRect();
  if (!h.width || !t.width) return null;
  const x = Math.max(0, Math.min(h.left, t.left) - 35);
  const y = Math.max(0, h.top + window.scrollY - 6);
  const w = Math.max(h.right, t.right) - x + 10;
  // Screenshot only from the heading down to the last row of the latest reading's month
  // (rows are newest-first on the page, so this covers: latest reading ... 1st of that month).
  let bottom = t.bottom;
  try {
    const table = cell.closest('table'), hr = cell.closest('tr');
    const heads = Array.from(hr.cells).map(c => c.innerText.trim());
    const di = heads.findIndex(x => /^date and time$/i.test(x));
    const MON = {jan:0,feb:1,mar:2,apr:3,may:4,jun:5,jul:6,aug:7,sep:8,oct:9,nov:10,dec:11};
    const rows = [];
    for (let i = hr.rowIndex + 1; i < table.rows.length; i++) {
      const r = table.rows[i];
      if (r.cells.length <= di) continue;
      const m = /(\d{1,2})-([A-Za-z]{3})-(\d{4})/.exec(r.cells[di].innerText);
      if (!m || !(m[2].toLowerCase() in MON)) continue;
      rows.push({r: r, ym: parseInt(m[3]) * 12 + MON[m[2].toLowerCase()]});
    }
    if (rows.length) {
      const maxYm = Math.max(...rows.map(x => x.ym));
      const b = Math.max(...rows.filter(x => x.ym === maxYm).map(x => x.r.getBoundingClientRect().bottom));
      if (b > h.top) bottom = b;
    }
  } catch (e) {}
  const hgt = (bottom + window.scrollY) - y + 10;
  return {x: x, y: y, width: w, height: hgt};
}
"""

HAS_ROWS_JS = "() => { const r = (" + HISTORY_JS.strip() + ")(); return !!(r && r.rows.length > 0); }"


ROWCOUNT_JS = "() => { const r = (" + HISTORY_JS.strip() + ")(); return r ? r.rows.length : 0; }"
IS_OPEN_JS = "() => /Hide All Readings/i.test(document.body ? document.body.innerText : '')"
IS_CLOSED_JS = "() => /View All Readings/i.test(document.body ? document.body.innerText : '')"


def settle_rows(hist):
    """Rows ki ginti stable hone tak ruko (expand ke baad rows aane me thoda time lagta hai)."""
    prev, stable = -1, 0
    for _ in range(24):
        n = hist.evaluate(ROWCOUNT_JS)
        if n > 0 and n == prev:
            stable += 1
            if stable >= 2:
                return
        else:
            stable = 0
        prev = n
        hist.wait_for_timeout(250)


def expand_readings(hist):
    """
    Heading: '[+] Readings Import (Click Here to View All Readings)'  -> band (sirf latest row dikhti hai)
             '[-] Readings Import (Click Here to Hide All Readings)'  -> khula (saari readings)
    Band ho to plus par click karke kholo. Pehle se khula ho to click NAHI karna (warna band ho jayega).
    """
    hist.wait_for_selector("text=/Readings Import/i", state="attached", timeout=NAV_TIMEOUT)
    try:
        hist.wait_for_function(
            "() => /View All Readings|Hide All Readings/i.test(document.body.innerText)", timeout=15000
        )
    except PWTimeout:
        raise RuntimeError("Readings Import heading has no 'View/Hide All Readings' text")

    if hist.evaluate(IS_OPEN_JS):
        settle_rows(hist)
        return

    title = hist.locator("text=/Readings Import/i >> visible=true").first

    def box():
        return title.bounding_box()

    def click_left_of_title():          # [+] icon heading ke bilkul left me hai
        b = box()
        hist.mouse.click(b["x"] - 12, b["y"] + b["height"] / 2)

    def click_start_of_title():         # icon heading wale element ke andar ho to
        b = box()
        hist.mouse.click(b["x"] + 8, b["y"] + b["height"] / 2)

    def click_title():
        title.click(timeout=2000)

    def click_title_js():
        title.evaluate("e => e.click()")

    def wait_open(ms):
        try:
            hist.wait_for_function(IS_OPEN_JS, timeout=ms)
            return True
        except PWTimeout:
            return False

    for fn in (click_left_of_title, click_start_of_title, click_title, click_title_js):
        try:
            fn()
        except Exception:
            continue
        if wait_open(3000):
            settle_rows(hist)
            return
        if not hist.evaluate(IS_CLOSED_JS):      # kuch alag state ho gayi to aage click na karo
            break

    # aas-paas ke img / link / onclick (sirf 'Readings' heading wali row ke andar)
    near = title.locator("xpath=ancestor::*[position()<=2]//*[self::img or self::i or @onclick]")
    try:
        n = min(near.count(), 6)
    except Exception:
        n = 0
    for i in range(n):
        try:
            near.nth(i).evaluate("e => e.click()")
        except Exception:
            continue
        if wait_open(2000):
            settle_rows(hist)
            return

    raise RuntimeError("Readings Import (+) click did not open all readings")


def shot_readings(hist, path):
    """Sirf 'Readings Import' heading + readings table ka screenshot."""
    try:
        clip = hist.evaluate(CLIP_JS)
        if clip:
            hist.screenshot(path=str(path), full_page=True, clip=clip)
            return
    except Exception:
        pass
    hist.screenshot(path=str(path), full_page=True)


def history_url(page, link):
    """Reading Date link ke onclick/href se Readings History ka URL nikalo (agar mil sake)."""
    try:
        txt = (link.get_attribute("onclick", timeout=3000) or "") + " " + (link.get_attribute("href", timeout=3000) or "")
    except Exception:
        return None
    m = re.search(r"uiActionName=getReadingsDetailsHistory[^'\"\s)]*", txt)
    if not m:
        return None
    return urljoin(page.url, "mda?" + m.group(0).rstrip("#"))


def _finish_history_open(hist):
    hist.wait_for_load_state("domcontentloaded")
    try:
        hist.wait_for_load_state("load", timeout=NAV_TIMEOUT)
        hist.wait_for_load_state("networkidle", timeout=3_000)
    except PWTimeout:
        pass
    check_session_page(hist)
    expand_readings(hist)
    hist.wait_for_function(HAS_ROWS_JS, timeout=NAV_TIMEOUT)
    return hist


def open_history(page, link, mode):
    """
    mode 'sametab': Reading Date link usi tab me khulta hai (koi nayi tab/popup nahi, session ek hi tab me rehti hai).
    mode 'popup'  : jaise aap click karte ho, nayi tab khulti hai.
    Dono me tab/popup ka jo bhi ho, page poora load hone ke baad hi aage badhte hain.
    """
    ctx = page.context
    before = set(ctx.pages)
    if mode == "sametab":
        try:
            # window.open ko usi tab me kholne par majboor karo, target hata do (Referer click se wahi rehta hai)
            page.evaluate(
                "() => { window.open = function(u) { window.location.href = new URL(u, window.location.href).href; return window; }; }"
            )
            link.evaluate("a => a.removeAttribute('target')")
        except Exception:
            pass
    link.click()

    hist = None
    for _ in range(100):                     # max ~10 second
        if "getReadingsDetailsHistory" in page.url:
            hist = page
            break
        new = [pg for pg in ctx.pages if pg not in before and not pg.is_closed()]
        if new:
            hist = new[0]
            hist.set_default_timeout(NAV_TIMEOUT)
            break
        page.wait_for_timeout(100)
    if hist is None:
        url = history_url(page, link)
        if not url:
            raise RuntimeError("History page did not open and no URL was found in the link")
        hist = page
        page.goto(url, referer=REFERER, wait_until="domcontentloaded")
    return _finish_history_open(hist)


def close_history(hist, page, mode):
    """Main search page par wapas aao. Alag tab khuli ho to sirf wahi band karo."""
    if hist is page:                       # usi tab me tha -> search page par wapas (Referer ke saath)
        open_search_page(page)
        return
    try:
        hist.close(run_before_unload=True)
    except Exception:
        try:
            hist.close()
        except Exception:
            pass
    page.bring_to_front()
    page.wait_for_timeout(500)


RELOGINS = [0]


class BrowserDead(Exception):
    pass


def start_browser(p, headless):
    """Browser kholo, login (captcha aap daalo) karo, search page set karo."""
    browser = p.chromium.launch(headless=headless, slow_mo=0)
    ctx = browser.new_context(viewport={"width": 1600, "height": 900})
    attach_net_log(ctx)
    page = ctx.new_page()
    page.set_default_timeout(NAV_TIMEOUT)
    login(page)
    open_search_page(page)
    return browser, ctx, page


def ensure_search_page(browser, ctx, page):
    """
    Browser band -> BrowserDead (main me dobara khola jata hai).
    Sirf main tab band -> koi khuli tab le lo ya nayi kholo (login session cookies me rehta hai).
    """
    if not browser.is_connected():
        raise BrowserDead()
    try:
        if not page.is_closed():
            if page.locator("#installpointtype").count() > 0:
                return page
            if not is_logged_out(page):
                try:
                    open_search_page(page)      # still logged in, just on another page
                    return page
                except Exception:
                    if not is_logged_out(page):
                        raise
            RELOGINS[0] += 1
            if RELOGINS[0] > 10:
                raise SystemExit("The site logged out 10 times, script stopped.")
            print(f"[info] session expired, logging in again ({RELOGINS[0]}/10)")
            log_marker(ctx, "LOGOUT DETECTED at loop start")
            relogin(page)
            return page
        alive = [pg for pg in ctx.pages if not pg.is_closed()]
        page = alive[0] if alive else ctx.new_page()
        page.set_default_timeout(NAV_TIMEOUT)
        page.bring_to_front()
        open_search_page(page, direct=True)
        print("[info] main tab was closed, opened the search page in a new tab")
        return page
    except Exception as e:
        if not browser.is_connected():
            raise BrowserDead()
        raise SystemExit(
            f"Could not reopen the tab or the session ended: {e}\n"
            "Run the script again; meters already filled in Excel will be skipped."
        )


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("excel", nargs="?", default="agdt_reading.xlsx",
                    help="Excel file (default: agdt_reading.xlsx, script wale folder me)")
    ap.add_argument("--sheet")
    ap.add_argument("--meter-col", help="Excel me meter number wale column ka header")
    ap.add_argument("--shots", default="screenshots", help="screenshots folder")
    ap.add_argument("--force", action="store_true", help="jin rows me data bhara hai unhe bhi dobara karo")
    ap.add_argument("--redo", default="", help="comma se alag meters jinhe dobara karna hai, e.g. X2066726,X2065973")
    ap.add_argument("--history-mode", choices=["sametab", "popup"], default="sametab",
                    help="sametab: history usi tab me (default) | popup: nayi tab. Logout hone par script khud badal leti hai")
    ap.add_argument("--headless", action="store_true")
    args = ap.parse_args()

    xl = Path(args.excel)
    bak = xl.with_name(xl.stem + "_backup" + xl.suffix)
    if not bak.exists():
        shutil.copy2(xl, bak)
        print(f"Backup created: {bak.name}")

    sheet = Sheet(xl, args.sheet, args.meter_col)
    shots = Path(args.shots)
    shots.mkdir(parents=True, exist_ok=True)
    global NET_LOG_PATH
    NET_LOG_PATH = shots / "net_log.txt"

    meters = sheet.meters()
    print(f"{len(meters)} meters found.")

    log_path = shots / "log.csv"
    new_log = not log_path.exists()
    logf = open(log_path, "a", newline="", encoding="utf-8-sig")
    log = csv.writer(logf)
    if new_log:
        log.writerow(["meter", "result", "start_date_used", "start_kw", "end_date", "end_kw", "note"])

    with sync_playwright() as p:
        browser, ctx, page = start_browser(p, args.headless)

        fails_in_row = 0
        hmode = [args.history_mode]
        seen_relogins = 0
        restarts = 0
        redo = {m.strip().upper() for m in args.redo.split(",") if m.strip()}
        todo = deque(meters)
        while todo:
            row, meter = todo.popleft()
            if not args.force and meter.upper() not in redo and sheet.already_done(row):
                print(f"[skip] {meter} (already filled in Excel)")
                continue
            print(f"[....] {meter}")
            try:
                page = ensure_search_page(browser, ctx, page)
                if RELOGINS[0] != seen_relogins:
                    seen_relogins = RELOGINS[0]
                    if seen_relogins % 2 == 0:
                        hmode[0] = "popup" if hmode[0] == "sametab" else "sametab"
                        print(f"[info] history mode changed to: {hmode[0]}")
            except BrowserDead:
                restarts += 1
                if restarts > 3:
                    logf.close()
                    raise SystemExit("Browser closed 3 times, script stopped. Check why Chromium is closing.")
                print(f"[info] browser closed, reopening it (restart {restarts}/3). Enter the CAPTCHA...")
                try:
                    browser.close()
                except Exception:
                    pass
                browser, ctx, page = start_browser(p, args.headless)
                todo.appendleft((row, meter))
                continue
            try:
                search_meter(page, meter)
                state, count, link = read_search_row(page, meter)
                page.screenshot(path=str(shots / f"{meter}_1_search.png"))

                if count > 1:
                    print(f"[WARN] {meter}: {count} records found, nothing written")
                    log.writerow([meter, "MULTIPLE_RECORDS", "", "", "", "", f"{count} records"])
                    logf.flush()
                    fails_in_row = 0
                    continue

                if state in ("no_result", "no_reading_date"):
                    sheet.write(row, **{k: NOT_READING for k in NOT_READING_COLUMNS})
                    print(f"[ OK ] {meter}: {NOT_READING} ({state})")
                    log.writerow([meter, state, "", "", "", "", ""])
                    logf.flush()
                    fails_in_row = 0
                    continue

                hist = open_history(page, link, hmode[0])
                data = hist.evaluate(HISTORY_JS)
                shot_readings(hist, shots / f"{meter}_2_readings.png")

                if not data or not data["rows"]:
                    raise RuntimeError("Readings History table (DATE and TIME / KW) not found")

                res = pick_readings(data["rows"])
                if res is None:
                    raise RuntimeError("No valid date found in history")

                sheet.write(
                    row,
                    start_day=res["start_kw"] if res["start_kw"] is not None else KW_EMPTY,
                    end_day=res["end_kw"] if res["end_kw"] is not None else KW_EMPTY,
                    end_date=res["end_date_text"],
                )
                print(
                    f"[ OK ] {meter}: Start_Day={res['start_kw']} ({res['start_date_text']}) "
                    f"End_Day={res['end_kw']} End_Date={res['end_date_text']} {res['note']}"
                )
                log.writerow([meter, "OK", res["start_date_text"], res["start_kw"],
                              res["end_date_text"], res["end_kw"], res["note"]])
                logf.flush()
                fails_in_row = 0
                close_history(hist, page, hmode[0])

            except SessionLost as e:
                RELOGINS[0] += 1
                print(f"[info] {meter}: site lost the session ({e}). Logging in again ({RELOGINS[0]}/10)")
                if RELOGINS[0] > 10:
                    logf.close()
                    raise SystemExit("Session lost 10 times, script stopped.")
                log_marker(ctx, f"SESSION LOST at meter {meter} (history mode={hmode[0]}): {e}")
                seen_relogins = RELOGINS[0]
                if seen_relogins % 2 == 0:
                    hmode[0] = "popup" if hmode[0] == "sametab" else "sametab"
                    print(f"[info] history mode changed to: {hmode[0]}")
                for pg in list(ctx.pages):
                    if pg is not page and not pg.is_closed():
                        pg.close()
                relogin(page)
                todo.appendleft((row, meter))
                continue
            except Exception as e:  # ek meter fail ho to baaki chalte rahein
                if not browser.is_connected():
                    print(f"[info] {meter}: browser closed midway, this meter will be retried")
                    todo.appendleft((row, meter))
                    continue
                if any(is_logged_out(pg) for pg in list(ctx.pages)):
                    RELOGINS[0] += 1
                    if RELOGINS[0] > 10:
                        logf.close()
                        raise SystemExit("The site logged out 10 times, script stopped.")
                    print(f"[info] {meter}: session expired, logging in again ({RELOGINS[0]}/10)")
                    log_marker(ctx, f"SESSION LOST (after error) at meter {meter}: {e}")
                    for pg in list(ctx.pages):
                        if pg is not page and not pg.is_closed():
                            pg.close()
                    relogin(page)
                    todo.appendleft((row, meter))
                    continue
                print(f"[FAIL] {meter}: {e}")
                try:
                    page.screenshot(path=str(shots / f"{meter}_ERROR.png"), full_page=True)
                except Exception:
                    pass
                log.writerow([meter, "ERROR", "", "", "", "", str(e)])
                logf.flush()
                fails_in_row += 1
                # extra tabs band karo (main tab nahi), search page par wapas aao
                try:
                    for pg in list(ctx.pages):
                        if pg is not page and not pg.is_closed():
                            pg.close()
                    if not page.is_closed():
                        open_search_page(page, direct=True)
                except Exception:
                    pass
                if fails_in_row >= 3:
                    logf.close()
                    raise SystemExit(
                        "3 meters failed in a row, so the script stopped. "
                        "Check the first [FAIL] message, it shows the real cause."
                    )

        logf.close()
        try:
            browser.close()
        except Exception:
            pass
    print("Done. Screenshots folder:", shots.resolve())


if __name__ == "__main__":
    main()
