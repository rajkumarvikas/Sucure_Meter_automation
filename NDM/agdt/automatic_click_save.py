"""
NDM (ndm.mahadiscom.in) - Add Meter automation  (Playwright, Python)

For every row:
  open DTC -> Add meter -> fill Meter No, Meter Type, Material Code -> click "Get Meter"

JS pop-up rules after "Get Meter":
  * "retrieving response.."  -> just click OK, then wait for the real result (up to 60s)
  * "Stock Is Not Available For The Given Materials"
        -> take a screenshot (with the pop-up visible), click OK, go to the next row
  * "Meter consumed successfully."
        -> click OK, wait for the form, then fill the whole form (see FORM_FIELDS below):
              - Testing Date, Received Date, Installation Date, Initial Reading Date  <- from Excel
              - every other field                                                     <- fixed values
           When PT Ratio is selected the site shows "MF IS 1, METER CONSUMPTION WILL BE CALCULATED
           WITH THIS MF ONLY" - the script clicks OK on it.
           Then the script clicks Save itself (AUTO_SAVE = True). If a pop-up that is not a known
           "saved successfully" message appears, or the save cannot be confirmed, it STOPS and hands
           over to you (Enter = next row, q = quit). Set AUTO_SAVE = False to click Save yourself.
  * Any OTHER pop-up, or no result pop-up after retrieving
        -> the script clicks NOTHING, stops, browser stays open. You take over, then press
           Enter to resume or q to quit.
Errors BEFORE Get Meter never stop the script: one retry, then the row is skipped
(ERROR_SKIPPED in result_log.csv) and it moves on. 3 failed rows in a row -> it stops and tells you.
A failure AFTER Get Meter (once the meter is consumed) is never retried - it always hands over to you.

Excel columns needed for the date step (header names, any case, spaces or underscores):
    Testing Date | Received Date | Installation Date | Initial Reading Date
Dates can be real Excel dates or text like 07-Nov-2026, 07/11/2026, 2026-11-07.
They are typed into the site as D-Mon-YYYY (e.g. 7-Nov-2026).

How to run:
    pip install playwright openpyxl pillow
    playwright install chrome          (not needed if Chrome is already installed)
    python ndm_add_meter.py              (uses meters.xlsx automatically)
    python ndm_add_meter.py meters.xlsx
    python ndm_add_meter.py meters.xlsx --start 5      # start from the 5th data row

Password: environment variable NDM_PASSWORD, otherwise the script asks (hidden input).
"""
import argparse
import asyncio
import csv
import getpass
import os
import re
import sys
import time
from datetime import date, datetime
from pathlib import Path

from openpyxl import load_workbook
from playwright.async_api import async_playwright

# ----------------------------------------------------------------------------
# CONFIG  (taken from the recording)
# ----------------------------------------------------------------------------
LOGIN_URL = "https://ndm.mahadiscom.in/ndm/jsp/unauthorized.jsp"
HOME_URL = "https://ndm.mahadiscom.in/ndm/"
USERNAME = "99991001"

TARGET_MSG = "stock is not available for the given materials"  # lowercase compare
CONSUMED_MSG = "meter consumed successfully"                   # lowercase compare, no trailing dot
MF_MSG = "mf is 1, meter consumption will be calculated with this mf only"  # after PT Ratio: just OK
REQUIRED_MSG = "required fields are missing in the request"   # screenshot + OK + next row (like stock)

# Used when the Excel column is empty
DEFAULTS = {
    "zone": "050",             # 050-KOLHAPUR ZONE
    "circle": "520",           # 520-SANGLI CIRCLE
    "division": "525",         # 525-KAVATHEMAHANKAL DIVISION
    "dtcbu": "1295",           # 1295-K.MAHANKAL
    "substation": "244099",    # 244099-33/11 KV KAROLI
    "feeder": "206",           # 206-11 KV LAXMI KHIND AG FEEDER
    "meter_type": "MAIN METER",
    "material_code": "000000077001011214",  # 3P4W40-200A FU TOD3V METINB CT and MOD FAC A
}

# The 4 date columns read from Excel: (excel column, label on the site)
DATE_FIELDS = [
    ("testing_date", "Testing Date"),
    ("received_date", "Received Date"),
    ("installation_date", "Installation Date"),
    ("initial_reading_date", "Initial Reading Date"),
]

# Everything filled AFTER "Meter consumed successfully", in this order (copied from your screenshot):
#   (key, label on the site, index inside that label's cell, value)
#   value "@column" = taken from that Excel column; anything else = fixed (static) value.
# NOT touched: HH, MI, Seal Details, Remarks (and Meter No / Meter Type / Material Code,
# which are filled before Get Meter). A field that already shows the right value is left alone.
FORM_FIELDS = [
    ("installed_from", "Meter Installed From", 0, "MSEDCL Stock"),
    ("meter_make", "Meter Make", 0, "055 - Secure"),
    ("emf", "EMF", 0, "1"),
    ("digits", "No. Of Digits", 0, "8"),
    ("meter_amp", "Meter Amp", 0, "1"),
    ("phase", "Phase of Meter", 0, "Three Phase 4 Wire"),
    ("metered_ct", "Metered CT", 0, "1/1"),
    ("metered_pt", "Metered PT", 0, "11KV/110V"),
    ("lab_no", "Laboratory No.", 0, "NA"),
    ("testing_date", "Testing Date", 0, "@testing_date"),
    ("received_date", "Received Date", 0, "@received_date"),
    ("installation_date", "Installation Date", 0, "@installation_date"),
    ("installed_by", "Installed By", 0, USERNAME),
    ("scheme_code", "Scheme Code", 0, "0 - SECURE"),
    ("reading_import", "Initial Reading", 0, "0"),    # Import box
    ("reading_export", "Initial Reading", 1, "0"),    # Export box
    ("reading_date", "Initial Reading Date", 0, "@initial_reading_date"),
    ("ie_meter", "Import-Export Meter (Bi-directional)", 0, "No"),
    ("ct_ratio", "CT Ratio", 0, "1/1"),
    ("pt_ratio", "PT Ratio", 0, "11KV/110V"),         # the "MF IS 1..." pop-up appears after this
    ("mf", "MF", 0, "1"),
    ("ctpt_date", "Date of CT/PT Assignment", 0, "@installation_date"),  # same as Installation Date
    ("assigned_by", "Assigned by", 0, USERNAME),
]
PT_RATIO_KEY = "pt_ratio"
# Fields are found by their label text. If one is not found, put its CSS selector here,
# e.g. {"testing_date": "#testingDate"}  (keys = first column of FORM_FIELDS).
FIELD_SELECTORS = {}
READY_LABEL = "Meter Make"      # the form is ready once this dropdown has its options
READY_WAIT_SEC = 30             # how long to wait for the form after clicking OK
SETTLE_SEC = 1.5                # small pause so late site scripts cannot overwrite our values

MAX_CONSECUTIVE_ERRORS = 3   # this many failed rows in a row -> stop and tell you
WAIT_FOR_POPUP_SEC = 20      # wait for the first pop-up after Get Meter
WAIT_AFTER_RETRIEVING_SEC = 60  # wait for the real result pop-up after "retrieving response.." is OK'd
ALREADY_TEXT = "Already in NDM"   # written to the ndm_status column in Excel
CONSUMED_TEXT = "Consumed - form filled"  # written to ndm_status; row is skipped on re-run
SAVED_TEXT = "Saved"                      # written to ndm_status after a confirmed save; row skipped on re-run
REQUIRED_TEXT = "Required fields missing" # written to ndm_status; the row is tried again on re-run
AUTO_SAVE = True            # True = the script clicks Save itself; False = it waits for YOU to click Save
SAVE_SELECTOR = ""          # optional CSS selector of the Save button; empty = input[value="Save"] or button "Save"
# Pop-ups after Save that count as "saved OK" (lowercase fragments). Anything else after Save = stop and hand over.
SAVE_SUCCESS_MSGS = ["saved successfully", "added successfully", "assigned successfully",
                     "successfully saved", "successfully added", "successfully assigned"]
SAVE_BAD_WORDS = ("not ", "fail", "error", "unable", "invalid", "cannot")  # never treated as success
SAVE_WAIT_SEC = 30          # how long to wait for the save result after clicking Save
# Tried in this order (after SAVE_SELECTOR, if set) to find the Save button; the first that matches wins.
SAVE_CANDIDATES = [
    'input[value="Save" i]:visible',
    'button:text-is("Save"):visible',
    'a:text-is("Save"):visible',
    'input[type="image"][alt="Save" i]:visible',
    ':text-is("Save"):visible',          # any element whose text is exactly "Save"
]
SCRIPT_VERSION = "autosave v6 (2026-11-27)"   # printed at start, so you can see which file is running
RETRIEVING_MSG = "retrieving response"  # this pop-up is only OK'd, never stops the script
OUT_DIR = Path("ndm_output")
SHOT_DIR = OUT_DIR / "screenshots"
LOG_FILE = OUT_DIR / "result_log.csv"

MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
DATE_INPUT_FORMATS = ("%d-%b-%Y", "%d-%B-%Y", "%d/%m/%Y", "%d-%m-%Y", "%Y-%m-%d",
                      "%d.%m.%Y", "%d/%m/%y", "%d-%b-%y", "%Y-%m-%d %H:%M:%S")


# ----------------------------------------------------------------------------
# Helpers
# ----------------------------------------------------------------------------
def norm(text: str) -> str:
    return re.sub(r"\s+", " ", (text or "")).strip().lower().rstrip(".")


def os_screenshot(path: Path) -> bool:
    """Full-screen screenshot (a native alert is visible in it)."""
    try:
        from PIL import ImageGrab
        ImageGrab.grab(all_screens=True).save(path)
        return True
    except Exception as e:  # noqa: BLE001
        print(f"   (could not take the screen screenshot: {e})")
        return False


def stamp() -> str:
    return datetime.now().strftime("%Y%m%d_%H%M%S")


def fmt_date(d) -> str:
    """date/datetime -> D-Mon-YYYY, the format the site uses (e.g. 7-Nov-2026)."""
    return f"{d.day}-{MONTHS[d.month - 1]}-{d.year}"


def parse_date(text: str):
    """Text -> D-Mon-YYYY, or None if it cannot be read. Day comes first (Indian format)."""
    s = (text or "").strip()
    for f in DATE_INPUT_FORMATS:
        try:
            return fmt_date(datetime.strptime(s, f))
        except ValueError:
            continue
    return None


def clean(v) -> str:
    if v is None:
        return ""
    if isinstance(v, (datetime, date)):
        return fmt_date(v)
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


STRICT_COLS = ("dtc_code", "feeder", "material_code", "makecode")  # must be filled if the column exists


def read_rows(xlsx: str):
    wb = load_workbook(xlsx, data_only=True)
    ws = wb["meters"] if "meters" in wb.sheetnames else wb.active
    headers = [clean(c.value).lower().replace(" ", "_") for c in ws[1]]
    rows, problems = [], []
    for i, r in enumerate(ws.iter_rows(min_row=2, values_only=True), start=1):
        d = {h: clean(v) for h, v in zip(headers, r) if h}
        if not any(d.values()):
            continue
        d["_n"] = i
        if d.get("skip", "").lower() in ("y", "yes", "1", "true", "skip"):
            continue
        # meter_no: use it if given, otherwise 7 zeros + makecode + serial
        meter = d.get("meter_no", "").replace(" ", "")
        if not meter and d.get("serial"):
            if d.get("makecode"):
                meter = "0000000" + d["makecode"].zfill(3) + d["serial"].replace(" ", "")
        d["meter_no"] = meter
        code = d.get("dtc_code", "")
        if code.isdigit() and len(code) < 7:
            code = code.zfill(7)  # Excel drops leading zeros
        d["dtc_code"] = code
        missing = [c for c in STRICT_COLS if c in headers and not d.get(c)]
        if not meter:
            missing.append("meter_no")
        if not code:
            missing.append("dtc_code")
        # the 4 dates used after "Meter consumed successfully"
        for key, _label in DATE_FIELDS:
            raw = d.get(key, "")
            if not raw:
                missing.append(key)
                continue
            parsed = parse_date(raw)
            if parsed:
                d[key] = parsed
            else:
                missing.append(f"{key} (cannot read date '{raw}')")
        if missing:
            problems.append((i, sorted(set(missing))))
        for k, v in DEFAULTS.items():
            d[k] = d.get(k) or v
        rows.append(d)
    return rows, problems


def log(row, status, note=""):
    OUT_DIR.mkdir(exist_ok=True)
    new = not LOG_FILE.exists()
    with open(LOG_FILE, "a", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        if new:
            w.writerow(["time", "row", "dtc_code", "meter_no", "status", "note"])
        w.writerow([datetime.now().isoformat(timespec="seconds"), row["_n"],
                    row["dtc_code"], row["meter_no"], status, note])


_FIND_JS = r"""([sel, k]) => {
    const norm = s => s.toUpperCase().replace(/[^A-Z0-9]+/g, ' ').trim();
    const s = document.querySelector(sel); if (!s) return null;
    const K = norm(k);
    const opts = [...s.options];
    // 1) option code (the part before '-') is exactly equal
    let o = opts.find(o => o.text.indexOf('-') > 0 && o.text.split('-')[0].trim().toUpperCase() === k.toUpperCase());
    // 2) by name (only when the key has a space, like 'KOLHAPUR ZONE')
    if (!o && K.indexOf(' ') > 0) o = opts.find(o => {
        const t = norm(o.text.replace(/^\s*[0-9A-Za-z]+\s*-\s*/, ''));
        return t === K || t.includes(K); });
    return o ? {v: o.value} : null; }"""


async def pick(page, sel, key, timeout=25000):
    """Choose a <select> option: first by code (like '050'), otherwise by name (like 'KOLHAPUR ZONE').
    Waits for AJAX to load the options. If not found -> error -> the script hands control to you."""
    key = str(key).strip()
    h = await page.wait_for_function(_FIND_JS, arg=[sel, key], timeout=timeout)
    value = (await h.json_value())["v"]
    await page.select_option(sel, value=value)


# --- find a form field by its label text (used after "Meter consumed successfully") ---------
_FIND_FIELD = r"""
const findField = (label, idx) => {
    const want = label.toLowerCase();
    const sel = 'input:not([type=hidden]):not([type=image]):not([type=button]), select, textarea';
    for (const c of document.querySelectorAll('td, th, label, span')) {
        const t = (c.innerText || '').replace(/[\s*:]+/g, ' ').trim().toLowerCase();
        if (t !== want) continue;
        let n = c.nextElementSibling;
        while (n) {
            const els = n.matches(sel) ? [n] : [...n.querySelectorAll(sel)];
            if (els.length > idx) return els[idx];
            n = n.nextElementSibling;
        }
    }
    return null;
};
"""
_FIELD_JS = "([label, idx]) => {" + _FIND_FIELD + " return findField(label, idx); }"
_READY_JS = ("label => {" + _FIND_FIELD +
             " const el = findField(label, 0);"
             " return !!el && el.tagName === 'SELECT' && el.options.length > 1; }")
_READ_JS = ("e => e.tagName === 'SELECT' "
            "? (e.selectedIndex >= 0 ? e.options[e.selectedIndex].text : '') : e.value")
_OPTION_INDEX_JS = """(el, want) => {
    const n = s => (s || '').replace(/\\s+/g, ' ').trim().toLowerCase();
    return [...el.options].findIndex(o => n(o.text) === n(want));
}"""
_SET_VALUE_JS = """(el, v) => {
    el.value = v;
    el.dispatchEvent(new Event('input', {bubbles: true}));
    el.dispatchEvent(new Event('change', {bubbles: true}));
    el.dispatchEvent(new Event('blur', {bubbles: true}));
}"""


# ----------------------------------------------------------------------------
# Pop-up logic (the most important part)
# ----------------------------------------------------------------------------
class PopupState:
    def __init__(self):
        self.kind = None        # None | "stock" | "consumed" | "other"
        self.message = ""
        self.manual = False     # when True the handler never touches any dialog
        self.shot_prefix = "popup"
        self.retrieving = 0     # how many times "retrieving response.." was OK'd
        self.mf_ok = 0          # how many "MF IS 1..." pop-ups were OK'd (never reset)
        self.saving = False     # True only while we wait for the result of our own Save click
        self.shot_ok = None     # did the last pop-up screenshot work? (None = no screenshot tried)
        self.last_event = 0.0   # time of the last pop-up

    def reset(self):
        self.kind = None
        self.message = ""
        self.retrieving = 0
        self.last_event = 0.0


def make_dialog_handler(state: PopupState):
    async def on_dialog(dialog):
        if state.manual:
            return  # you are in control - do nothing
        if norm(dialog.message).startswith(RETRIEVING_MSG):
            # "retrieving response.." - just click OK and wait for the real result pop-up
            state.retrieving += 1
            state.last_event = time.monotonic()
            await dialog.accept()
            return
        if norm(dialog.message) == MF_MSG:
            # "MF IS 1, METER CONSUMPTION..." appears after PT Ratio is selected - just click OK
            state.mf_ok += 1
            await dialog.accept()
            return
        state.message = dialog.message
        state.last_event = time.monotonic()
        if norm(dialog.message) == TARGET_MSG:
            SHOT_DIR.mkdir(parents=True, exist_ok=True)
            await asyncio.sleep(0.7)  # let the pop-up appear on screen
            path = SHOT_DIR / f"{state.shot_prefix}_STOCK_{stamp()}.png"
            state.shot_ok = await asyncio.to_thread(os_screenshot, path)
            try:
                await dialog.accept()
            finally:
                state.kind = "stock"  # move on only AFTER screenshot + OK are done
        elif norm(dialog.message) == REQUIRED_MSG:
            # "Required Fields Are Missing In The Request": screenshot first (pop-up visible), then OK
            SHOT_DIR.mkdir(parents=True, exist_ok=True)
            await asyncio.sleep(0.7)  # let the pop-up appear on screen
            path = SHOT_DIR / f"{state.shot_prefix}_REQUIRED_{stamp()}.png"
            state.shot_ok = await asyncio.to_thread(os_screenshot, path)
            try:
                await dialog.accept()
            finally:
                state.kind = "required"  # move on only AFTER screenshot + OK are done
        elif norm(dialog.message) == CONSUMED_MSG:
            # "Meter consumed successfully." - click OK, the date step follows
            try:
                await dialog.accept()
            finally:
                state.kind = "consumed"
        elif (state.saving and any(m in norm(dialog.message) for m in SAVE_SUCCESS_MSGS)
              and not any(b in norm(dialog.message) for b in SAVE_BAD_WORDS)):
            # "... saved successfully" after our Save click - click OK
            try:
                await dialog.accept()
            finally:
                state.kind = "saved"
        else:
            # Unknown pop-up: we neither accept nor dismiss. It stays open.
            state.kind = "other"
    return on_dialog


async def click_get_meter(page, state: PopupState):
    """Click Get Meter and see what happened. Returns: 'stock' | 'consumed' | 'other' | 'none'."""
    state.reset()
    # the click runs as a task, because with an unhandled alert the click never returns
    click_task = asyncio.create_task(page.click("#btnGetMeterData", timeout=15000))
    start = time.monotonic()
    while state.kind is None:
        await asyncio.sleep(0.25)
        if state.kind is not None:
            break
        if state.retrieving:
            limit, ref = WAIT_AFTER_RETRIEVING_SEC, state.last_event
        else:
            limit, ref = WAIT_FOR_POPUP_SEC, start
        if time.monotonic() - ref > limit:
            break
    if state.kind in ("stock", "consumed", "required"):
        try:
            await click_task
        except Exception:  # noqa: BLE001
            pass
        return state.kind
    if state.kind == "other":
        return "other"  # we do not touch click_task
    return "none"


# ----------------------------------------------------------------------------
# After "Meter consumed successfully": fill the form
# ----------------------------------------------------------------------------
def want_value(row, spec):
    return row[spec[1:]] if spec.startswith("@") else spec


def same(a, b) -> bool:
    n = lambda x: re.sub(r"\s+", " ", x or "").strip().lower()  # noqa: E731
    return n(a) == n(b)


async def get_field(page, key, label, idx):
    sel = FIELD_SELECTORS.get(key)
    if sel:
        return await page.wait_for_selector(sel, state="attached", timeout=15000)
    handle = await page.wait_for_function(_FIELD_JS, arg=[label, idx], timeout=15000)
    return handle.as_element()


async def set_field(page, key, label, idx, value) -> bool:
    """Set one field. Returns True if it had to be changed, False if it already showed the value.
    wait_for is used everywhere so an unexpected alert cannot freeze the script forever."""
    el = await get_field(page, key, label, idx)
    cur = await asyncio.wait_for(el.evaluate(_READ_JS), 15)
    if same(cur, value):
        return False
    tag = await asyncio.wait_for(el.evaluate("e => e.tagName"), 15)
    if tag == "SELECT":
        # select by INDEX, not by value: two options can share one value (e.g. "0 - SECURE" and
        # "0 - Infrastructre Plan Works"), and selecting by value would pick the first of them
        i = await asyncio.wait_for(el.evaluate(_OPTION_INDEX_JS, value), 15)
        if i is None or i < 0:
            raise RuntimeError(f"{key}: option {value!r} not found in the dropdown")
        await asyncio.wait_for(el.select_option(index=i), 20)
    else:
        await asyncio.wait_for(el.evaluate(_SET_VALUE_JS, value), 15)
    return True


async def apply_fields(page, state, row):
    for key, label, idx, spec in FORM_FIELDS:
        before = state.mf_ok
        value = want_value(row, spec)
        changed = await set_field(page, key, label, idx, value)
        if changed:
            print(f"      set {key} = {value}")
        if changed and key == PT_RATIO_KEY:
            # the "MF IS 1..." pop-up comes now; the dialog handler clicks OK (wait up to 3s for it)
            for _ in range(12):
                if state.mf_ok > before:
                    break
                await asyncio.sleep(0.25)
            await asyncio.sleep(0.5)


async def check_fields(page, row):
    bad = []
    for key, label, idx, spec in FORM_FIELDS:
        want = want_value(row, spec)
        el = await get_field(page, key, label, idx)
        cur = await asyncio.wait_for(el.evaluate(_READ_JS), 15)
        if not same(cur, want):
            bad.append(f"{key}: wanted {want!r}, shows {cur!r}")
    return bad


async def fill_after_consume(page, state, row):
    """Wait for the form, fill all FORM_FIELDS, then verify. Two rounds in case the site overwrote something."""
    await page.wait_for_function(_READY_JS, arg=READY_LABEL, timeout=READY_WAIT_SEC * 1000)
    await asyncio.sleep(SETTLE_SEC)
    bad = []
    for _ in (1, 2):
        await apply_fields(page, state, row)
        await asyncio.sleep(1.0)
        bad = await check_fields(page, row)
        if not bad:
            return
    raise RuntimeError("these fields did not keep their value - " + "; ".join(bad))


async def find_save_button(page):
    """Find the visible Save button: SAVE_SELECTOR first, then the SAVE_CANDIDATES. Uses the last match."""
    cands = ([SAVE_SELECTOR] if SAVE_SELECTOR else []) + SAVE_CANDIDATES
    for sel in cands:
        loc = page.locator(sel)
        try:
            c = await asyncio.wait_for(loc.count(), 5)
        except Exception:  # noqa: BLE001
            c = 0
        if c:
            print(f"   (Save button found with {sel!r}: {c} match(es), using the last one)")
            return loc.last
    # nothing found: list the buttons that do exist, so the right selector can be set
    try:
        info = await asyncio.wait_for(page.evaluate("""() => [...document.querySelectorAll(
            'input[type=button], input[type=submit], input[type=image], button')]
            .map(e => e.outerHTML.replace(/\\s+/g, ' ').slice(0, 140)).slice(0, 12)"""), 5)
    except Exception:  # noqa: BLE001
        info = []
    raise RuntimeError("Save button not found. Buttons on the page: " + " || ".join(info))


async def click_save(page, state, row):
    """Click Save and watch what happens. Returns 'saved' | 'other' | 'none'.
    'saved' = a known success pop-up was OK'd, or (no pop-up) the meter now shows in the Meter List.
    'other' = an unknown pop-up is open (left untouched). 'none' = nothing confirmed in SAVE_WAIT_SEC."""
    state.reset()
    state.saving = True
    try:
        btn = await find_save_button(page)

        async def do_click():
            try:
                await btn.click(timeout=10000)
            except Exception as e:  # noqa: BLE001
                # Fall back to a JS click ONLY if the real click was never dispatched. A click that was
                # dispatched but timed out may already have submitted the form - never click twice.
                if state.kind is not None or "performing click action" in str(e):
                    raise
                print(f"   ! normal click failed ({type(e).__name__}) - trying a JS click")
                await btn.evaluate("e => e.click()")

        # the click runs as a task, because with an unhandled alert the click never returns
        click_task = asyncio.create_task(do_click())
        print("   (clicking Save, waiting for the result...)")
        start = time.monotonic()
        while state.kind is None:
            await asyncio.sleep(0.5)
            if state.kind is not None:
                break
            if click_task.done() and not click_task.cancelled():
                if click_task.exception():
                    raise click_task.exception()
                try:  # click finished without a pop-up: did the meter appear in the Meter List?
                    if await asyncio.wait_for(meter_already_listed(page, row), 3):
                        state.kind = "saved"
                        break
                except Exception:  # noqa: BLE001
                    pass
            if time.monotonic() - start > SAVE_WAIT_SEC:
                break
        if state.kind == "saved":
            try:
                await asyncio.wait_for(click_task, 10)
            except Exception:  # noqa: BLE001
                pass
            return "saved"
        if state.kind == "required":
            try:
                await asyncio.wait_for(click_task, 10)
            except Exception:  # noqa: BLE001
                pass
            return "required"
        if state.kind == "other":
            return "other"  # we do not touch click_task / the pop-up
        return "none"
    finally:
        state.saving = False


# ----------------------------------------------------------------------------
# Writing the status into Excel (ndm_status column)
# ----------------------------------------------------------------------------
class ExcelStatus:
    """Writes the result into the 'ndm_status' column of meters.xlsx. If Excel has the file open
    (locked) it retries later; at the very end it saves a copy in ndm_output if still locked."""

    def __init__(self, path: str):
        self.path = path
        self.wb = load_workbook(path)
        self.ws = self.wb["meters"] if "meters" in self.wb.sheetnames else self.wb.active
        headers = [clean(c.value).lower().replace(" ", "_") for c in self.ws[1]]
        if "ndm_status" in headers:
            self.col = headers.index("ndm_status") + 1
        else:
            self.col = self.ws.max_column + 1
            self.ws.cell(1, self.col, "ndm_status")
            self.ws.column_dimensions[self.ws.cell(1, self.col).column_letter].width = 24
        self.pending = False
        self.warned = False

    def set(self, n: int, text: str):
        self.ws.cell(n + 1, self.col).value = text  # data row n = Excel row n+1
        self.pending = True
        self.flush()

    def flush(self, final: bool = False):
        if not self.pending:
            return
        try:
            self.wb.save(self.path)
            self.pending = False
            self.warned = False
        except PermissionError:
            if not self.warned:
                print("   ! The Excel file is open, could not save. Close it - the script will save again later.")
                self.warned = True
            if final:
                OUT_DIR.mkdir(exist_ok=True)
                alt = OUT_DIR / f"meters_status_{stamp()}.xlsx"
                self.wb.save(alt)
                print(f"   ! Original not saved. Copy with the status is here: {alt.resolve()}")
                self.pending = False


# ----------------------------------------------------------------------------
# Navigation
# ----------------------------------------------------------------------------
class AlreadyPresent(Exception):
    """This meter is already in the DTC's Meter List - do not add it again."""


async def meter_already_listed(page, row) -> bool:
    serial = (row.get("serial") or row["meter_no"][-8:]).strip().upper()
    if not serial:
        return False
    text = (await page.inner_text("body")).upper()
    return serial in text


async def login(page):
    pwd = os.environ.get("NDM_PASSWORD") or getpass.getpass(f"NDM password for {USERNAME}: ")
    await page.goto(LOGIN_URL)
    await page.fill("#j_username", USERNAME)
    await page.fill("#j_password", pwd)
    await page.keyboard.press("Enter")
    await page.wait_for_load_state("domcontentloaded")
    await asyncio.sleep(1.5)
    link = page.locator("a:text-is('click here')")
    if await link.count():
        await link.first.click()
    try:
        await page.wait_for_selector("#zone", timeout=30000)
    except Exception:
        await page.goto(HOME_URL)
        await page.wait_for_selector("#zone", timeout=30000)


async def goto_add_form(page, dtc_url):
    """Open the Add-meter form. First the direct URL (like the recording); if that fails, click 'Add meter'."""
    add_url = dtc_url if "mid=addMeter" in dtc_url else dtc_url + "&mid=addMeter"
    try:
        await page.goto(add_url)
        await page.wait_for_selector("#meterNo1", state="visible", timeout=15000)
    except Exception:  # noqa: BLE001
        await page.goto(dtc_url)
        await page.wait_for_load_state("load")
        await page.click("#right > a")  # "Add meter"
        await page.wait_for_selector("#meterNo1", state="visible", timeout=30000)
    return page.url


async def open_add_meter(page, row, cache):
    """Open the DTC page -> if the meter is already in the Meter List raise AlreadyPresent -> else open the Add-meter form."""
    key = "|".join([row["substation"], row["feeder"], row["dtc_code"]])
    if cache.get("dtc") == key and cache.get("dtc_url"):
        await page.goto(cache["dtc_url"])
        await page.wait_for_load_state("load")
    else:
        await page.goto(HOME_URL)
        await page.wait_for_selector("#zone", timeout=30000)
        await pick(page, "#zone", row["zone"])
        await pick(page, "#circle", row["circle"])
        await pick(page, "#division", row["division"])
        await pick(page, "#dtcBu", row["dtcbu"])
        await pick(page, "#substation", row["substation"])
        await pick(page, "#feeder", row["feeder"])
        await pick(page, "#transformer", row["dtc_code"])
        await page.click("#btn_navigation_holder > button")
        link = page.locator(f"#transMeterListForm a:text-is('{row['dtc_code']}')")
        await link.first.wait_for(timeout=30000)
        await link.first.click()
        await page.wait_for_url(re.compile("getTransformerDetailMerc"), timeout=30000)
        await page.wait_for_load_state("load")
        cache["dtc"] = key
        cache["dtc_url"] = page.url.split("&mid=")[0]
    # wait for the Meter List, then check: is this meter already listed?
    await page.wait_for_selector("text=Meter List", timeout=20000)
    if await meter_already_listed(page, row):
        raise AlreadyPresent()
    await goto_add_form(page, cache["dtc_url"])


async def fill_form(page, row):
    await page.fill("#meterNo1", row["meter_no"])
    await page.select_option('select[name="meterType1"]', label=row["meter_type"])
    await pick(page, "#optmatnr", row["material_code"])


# ----------------------------------------------------------------------------
# Manual handoff
# ----------------------------------------------------------------------------
async def hand_over(state: PopupState, row, reason, page=None, status="MANUAL_CONTROL",
                    header="STOPPED - you are in control now.",
                    prompt="When you are done press Enter = resume from the next row, q = quit script: "):
    state.manual = True
    SHOT_DIR.mkdir(parents=True, exist_ok=True)
    path = SHOT_DIR / f"row{row['_n']}_{row['meter_no']}_{status}_{stamp()}.png"
    await asyncio.to_thread(os_screenshot, path)  # not page.screenshot - it can hang when an alert is open
    where = ""
    if page is not None and state.kind != "other":
        try:
            where = page.url
            await asyncio.wait_for(page.screenshot(path=SHOT_DIR / f"row{row['_n']}_{row['meter_no']}_PAGE_{stamp()}.png"), 6)
        except Exception:  # noqa: BLE001
            pass
    log(row, status, f"{reason} | url: {where} | popup: {state.message!r}")
    print("\n" + "=" * 70)
    print(f" {header}  Row {row['_n']}  DTC {row['dtc_code']}  Meter {row['meter_no']}")
    print(f" Reason: {reason}")
    if where:
        print(f" Page  : {where}")
    if state.message:
        print(f" Pop-up: {state.message}")
    print(" The script will not click or fill anything now. The browser is open - you take it from here.")
    print("=" * 70)
    ans = await asyncio.to_thread(input, prompt)
    if ans.strip().lower().startswith("q"):
        return False
    state.manual = False
    state.reset()
    return True


# ----------------------------------------------------------------------------
# Main
# ----------------------------------------------------------------------------
async def main(xlsx, start):
    all_rows, problems = read_rows(xlsx)
    if problems:
        print("These Excel cells are empty or invalid - fix them first, then run the script again:")
        for n, cols in problems[:40]:
            print(f"   row {n}: {', '.join(cols)}")
        if len(problems) > 40:
            print(f"   ... and {len(problems) - 40} more rows")
        return
    rows = [r for r in all_rows if r["_n"] >= start]
    if not rows:
        print("No rows found in the Excel file.")
        return
    OUT_DIR.mkdir(exist_ok=True)
    SHOT_DIR.mkdir(parents=True, exist_ok=True)
    print(f"Found {len(rows)} rows. Starting...")
    print(f"Script: {SCRIPT_VERSION} | AUTO_SAVE={AUTO_SAVE}")
    try:
        import PIL  # noqa: F401
    except ImportError:
        print("   !! WARNING: Pillow is not installed - screenshots of pop-ups will NOT be saved.\n"
              "   !! Close the script and run:  pip install pillow")

    xl = ExcelStatus(xlsx)
    state = PopupState()
    cache = {}
    consecutive_errors = 0
    async with async_playwright() as p:
        try:
            browser = await p.chromium.launch(channel="chrome", headless=False,
                                              args=["--start-maximized"])
        except Exception:
            browser = await p.chromium.launch(headless=False, args=["--start-maximized"])
        ctx = await browser.new_context(no_viewport=True)
        page = await ctx.new_page()
        page.on("dialog", make_dialog_handler(state))
        await login(page)

        for row in rows:
            n, meter = row["_n"], row["meter_no"]
            prev = row.get("ndm_status", "").strip().lower()
            if prev.startswith(("already", "consumed", "saved")):
                print(f"[row {n}] {meter}: Excel already says '{row.get('ndm_status')}' - skipping")
                continue
            print(f"[row {n}] DTC {row['dtc_code']}  meter {meter}")
            state.shot_prefix = f"row{n}_{meter}"
            if len(meter) != 18:
                print(f"   ! meter no is {len(meter)} characters (should be 18)")
            # --- part BEFORE Get Meter: on error do not stop - retry once, then next row ---
            result, skip_row, stop_all = None, False, False
            for attempt in (1, 2):
                state.reset()
                try:
                    await open_add_meter(page, row, cache)
                    await fill_form(page, row)
                    result = await click_get_meter(page, state)
                    break
                except AlreadyPresent:
                    log(row, "ALREADY_IN_NDM", "meter is already in this DTC's Meter List, skipped")
                    xl.set(n, ALREADY_TEXT)
                    print("   -> This meter is already in NDM. Wrote 'Already in NDM' in Excel. Next row.")
                    skip_row, consecutive_errors = True, 0
                    break
                except Exception as e:  # noqa: BLE001
                    cache.clear()
                    msg = f"{type(e).__name__}: {str(e)[:160]}"
                    if state.kind == "other":
                        # unknown pop-up while filling the form -> do not touch it, you handle it
                        if not await hand_over(state, row, f"Unknown pop-up appeared ({msg})", page):
                            stop_all = True
                        skip_row = True
                        break
                    if attempt == 1:
                        print(f"   ! {msg}\n   ! trying once more...")
                        continue
                    consecutive_errors += 1
                    where = ""
                    try:
                        where = page.url
                        await asyncio.wait_for(page.screenshot(
                            path=SHOT_DIR / f"row{n}_{meter}_ERROR_{stamp()}.png"), 6)
                    except Exception:  # noqa: BLE001
                        pass
                    log(row, "ERROR_SKIPPED", f"{msg} | url: {where}")
                    print(f"   -> Error, row skipped (see log): {msg}")
                    skip_row = True
                    if consecutive_errors >= MAX_CONSECUTIVE_ERRORS:
                        # several rows failed in a row = probably logged out / site down; going on is pointless
                        if not await hand_over(state, row, f"{consecutive_errors} rows failed in a row (logged out / site down?)", page):
                            stop_all = True
                        consecutive_errors = 0
            if stop_all:
                break
            if skip_row:
                continue
            consecutive_errors = 0

            if result == "stock":
                try:
                    await page.screenshot(path=SHOT_DIR / f"{state.shot_prefix}_form_{stamp()}.png")
                except Exception:  # noqa: BLE001
                    pass
                log(row, "STOCK_NOT_AVAILABLE", "screenshot taken, moved on")
                shot = ("pop-up screenshot saved" if state.shot_ok
                        else "POP-UP SCREENSHOT FAILED - run: pip install pillow")
                print(f"   -> Stock not available ({shot}). Next row.")
                continue

            if result == "required":
                try:
                    await page.screenshot(path=SHOT_DIR / f"{state.shot_prefix}_REQUIRED_form_{stamp()}.png")
                except Exception:  # noqa: BLE001
                    pass
                log(row, "REQUIRED_FIELDS_MISSING", "pop-up screenshot taken, OK clicked, moved on")
                xl.set(n, REQUIRED_TEXT)
                shot = ("pop-up screenshot saved" if state.shot_ok
                        else "POP-UP SCREENSHOT FAILED - run: pip install pillow")
                print(f"   -> 'Required Fields Are Missing' ({shot}), OK clicked. Next row.")
                continue

            if result == "consumed":
                # Meter is consumed on the site. NEVER retry from here - always hand over on trouble.
                log(row, "CONSUMED", "'Meter consumed successfully' pop-up -> OK")
                print("   -> Meter consumed successfully (OK clicked). Filling the form...")
                try:
                    await fill_after_consume(page, state, row)
                except Exception as e:  # noqa: BLE001
                    msg = f"{type(e).__name__}: {str(e)[:300]}"
                    xl.set(n, "Consumed - fill form manually")
                    if state.kind == "other":
                        reason = f"Unknown pop-up appeared while filling the form ({msg})"
                    else:
                        state.message = ""
                        reason = (f"Meter is consumed but filling the form failed ({msg}). "
                                  "Finish the form and click Save yourself.")
                    if not await hand_over(state, row, reason, page, status="FORM_FILL_FAILED"):
                        break
                    cache.clear()
                    continue
                xl.set(n, CONSUMED_TEXT)
                log(row, "FORM_FILLED", " | ".join(f"{lbl}={row[k]}" for k, lbl in DATE_FIELDS))
                state.message = ""
                if not AUTO_SAVE:
                    print("   -> Form filled. Waiting for YOU to click Save.")
                    if not await hand_over(
                            state, row,
                            "Form filled. Check it and click Save yourself.",
                            page, status="WAITING_FOR_SAVE",
                            header="WAITING FOR YOUR SAVE.",
                            prompt="After you have clicked Save press Enter = next row, q = quit script: "):
                        break
                    cache.clear()  # page state is unknown after your manual work - start the next row fresh
                    continue

                print("   -> Form filled. Clicking Save...")
                try:  # full-page picture of the filled form, kept as a record of what was saved
                    await asyncio.wait_for(page.screenshot(
                        path=SHOT_DIR / f"row{n}_{meter}_BEFORE_SAVE_{stamp()}.png", full_page=True), 10)
                except Exception:  # noqa: BLE001
                    pass
                err = ""
                try:
                    outcome = await click_save(page, state, row)
                except Exception as e:  # noqa: BLE001
                    outcome, err = "error", f"{type(e).__name__}: {str(e)[:200]}"
                if outcome == "saved":
                    xl.set(n, SAVED_TEXT)
                    log(row, "SAVED", "Save clicked and confirmed")
                    print("   -> Saved. Next row.")
                    continue
                if outcome == "other":
                    reason = ("A pop-up appeared after Save that is not a known 'saved successfully' message. "
                              "Check it yourself. If it means the meter was saved, add its text to SAVE_SUCCESS_MSGS.")
                elif outcome == "required":
                    reason = ("After Save the site said 'Required Fields Are Missing In The Request' "
                              "(pop-up screenshot saved, OK clicked). The meter is consumed but NOT saved - "
                              "please check the form and save it yourself.")
                elif outcome == "error":
                    reason = f"Could not click Save ({err}). Click Save yourself."
                else:
                    reason = (f"Save was clicked but nothing confirmed it within {SAVE_WAIT_SEC}s "
                              "(no success pop-up and the meter is not in the Meter List). Please check.")
                if not await hand_over(state, row, reason, page, status="SAVE_NOT_CONFIRMED"):
                    break
                cache.clear()  # page state is unknown after manual work - start the next row fresh
                continue

            if result == "other":
                reason = "A different pop-up appeared instead of the expected ones"
            elif state.retrieving:
                reason = (f"No result pop-up for {WAIT_AFTER_RETRIEVING_SEC}s after 'retrieving response' was OK'd "
                          "(the meter may have been found)")
            else:
                reason = f"No pop-up for {WAIT_FOR_POPUP_SEC}s"
            if not await hand_over(state, row, reason, page):
                break
            cache.clear()  # page state is unknown after manual work - start the next row fresh

        xl.flush(final=True)
        print("\nDone. Log:", LOG_FILE.resolve())
        await asyncio.to_thread(input, "Press Enter to close the browser...")
        await browser.close()


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("excel", nargs="?", default="meters.xlsx",
                    help="Excel file (default: meters.xlsx)")
    ap.add_argument("--start", type=int, default=1, help="data row number (1 = first row)")
    a = ap.parse_args()
    if not Path(a.excel).exists():
        alt = Path(__file__).resolve().parent / a.excel  # look in the script's folder
        if alt.exists():
            a.excel = str(alt)
        else:
            print(f"Excel file not found: {a.excel}\nPut meters.xlsx in the script's folder.")
            sys.exit(1)
    try:
        asyncio.run(main(a.excel, a.start))
    except KeyboardInterrupt:
        sys.exit(0)
