"""
PROQ-100 ServeIT Job Module   (proq100_serveit_job.py)
ServeIT (MSEDCL ProQ_1500_FMS) job creation + assignment for PROQ-100 meters.
Used by proq100_whatsapp_job_bot.py - keep both files in the same folder.

ServeIT (MSEDCL ProQ_1500_FMS) job creation - removal / repair / breakdown

The steps are taken from removal.py and repair.py (login, hierarchy tick, exact meter selection in the grid,
reading the Job ID from the Save popup). What is new:
  * all three job types in one file (JOB_TYPES)
  * if more than one substation matches, it does not pick a wrong one - it reports an error instead
  * it logs in again if the session expires
  * --inspect: lists the form field ids (useful for the Breakdown form)

Test / find selectors:
    python proq100_serveit_job.py --inspect breakdown --substation "ANTROLI"
"""
import getpass
import os
import re
import sys
from datetime import datetime
from pathlib import Path

from playwright.sync_api import TimeoutError as PWTimeout
from playwright.sync_api import sync_playwright

# ------------------------- CONFIGURATION -------------------------
BASE = "https://ffsaws.fieldservices.online:1070"
USERNAME = os.environ.get("FFS_USER", "138VIKASK")
ASSIGN_LOGIN_USER = USERNAME                                    # the same login is used to create and to assign jobs
ASSIGN_URL = f"{BASE}/JobManagement/AssignJob"
DEFAULT_DEVICE_TYPE = "Power Transformer"

HEADLESS = False
SLOW_MO = 100
LOADING_TIMEOUT = 90_000
SELECT_TIMEOUT = 15_000
# All output in one place: output/errors (error screenshots) and output/results (jobs_log.xlsx, other screenshots)
OUTPUT_DIR = Path(__file__).resolve().parent / "output_proq100"
ERRORS_DIR = OUTPUT_DIR / "errors"
RESULTS_DIR = OUTPUT_DIR / "results"
for _d in (ERRORS_DIR, RESULTS_DIR):
    _d.mkdir(parents=True, exist_ok=True)

# Constant fields for each job type. type: select | select2 | text | checkbox
_DEVICE = {"selector": "#ddlPT_Feeder", "type": "select", "value": DEFAULT_DEVICE_TYPE,
           "label": "Select device type"}      # if the id is not found, the dropdown after this label is used
JOB_TYPES = {
    "removal": {
        "service": "Meter Removal",
        "job_type": "ProQ Meter Removal",
        "view_btn": "#btnviewSystemData",
        "save_btn": "#btnSaveSystemData",
        "fields": [_DEVICE],
    },
    "repair": {
        "service": "Meter Installation",
        "job_type": "Repaired Meter Installation",
        "view_btn": "#btnviewSystemData",
        "save_btn": "#btnSaveSystemData",
        "fields": [_DEVICE],
    },
    # BREAKDOWN (based on the screenshot): job creation mode Electrical network, service Breakdown,
    # job type Breakdown Maintenance, hierarchy MSED ticked, device type Power Transformer; the substation
    # comes from the message. Feeder / DT / Device rating / dates are left exactly as the form shows them
    # (the dates are pre-filled with today). View and Save: by id first (same as the other two), else by button text.
    "breakdown": {
        "service": "Breakdown",
        "job_type": "Breakdown Maintenance",
        "view_btn": "#btnviewSystemData",
        "save_btn": "#btnSaveSystemData",
        "fields_first": True,        # on Breakdown the substation list loads only after the device type is chosen (from the screenshot)
        "fields": [
            _DEVICE,
            # {"selector": "#ddlDT", "type": "select", "value": "..."},          # Select DT *
            # {"selector": "#ddlRating", "type": "select", "value": "..."},      # Device rating
        ],
    },
}


class SubmissionUnconfirmed(Exception):
    """Save was clicked but the confirmation popup did not appear."""


# ------------------------- proven helpers from removal.py (unchanged) -------------------------
def output_path(filename):
    """error* files -> output/errors (with date-time, never overwritten); everything else -> output/results."""
    if filename.lower().startswith("error"):
        return ERRORS_DIR / f"{datetime.now():%Y%m%d_%H%M%S}_{filename}"
    return RESULTS_DIR / filename


def safe_screenshot(page, filename):
    """Save a screenshot without allowing screenshot failure to hide the real error."""
    try:
        path = output_path(filename)
        page.screenshot(path=str(path), full_page=True, timeout=15_000)
        print(f"Screenshot saved: {path}")
        return str(path)
    except Exception as exc:
        print(f"WARNING: Could not save screenshot {filename}: {exc}")
        return None


def wait_idle(page):
    """Wait until visible loading overlays have disappeared."""
    page.wait_for_timeout(300)
    page.wait_for_function(
        """() => [...document.querySelectorAll('.loading')].every(el => {
            const rect = el.getBoundingClientRect();
            const style = getComputedStyle(el);
            return style.display === 'none'
                || style.visibility === 'hidden'
                || (rect.width === 0 && rect.height === 0);
        })""",
        timeout=LOADING_TIMEOUT,
    )


def tick_hierarchy(page):
    """Open the hierarchy and tick the MSED root node."""
    wait_idle(page)

    dropdown = page.locator(
        "#electricaljobs > div:nth-of-type(1) > "
        "div:nth-of-type(4) > div:nth-of-type(1)"
    )
    dropdown.wait_for(state="visible", timeout=15_000)

    node = page.locator(".jqx-tree-item:visible", has_text="MSED").first

    opened = False
    for attempt in range(4):
        if attempt % 2 == 0:
            dropdown.click()
        else:
            bounds = dropdown.bounding_box()
            if bounds:
                page.mouse.click(
                    bounds["x"] + bounds["width"] - 14,
                    bounds["y"] + bounds["height"] / 2,
                )
        try:
            node.wait_for(state="visible", timeout=4_000)
            opened = True
            break
        except PWTimeout:
            continue

    if not opened:
        safe_screenshot(page, "error_hierarchy.png")
        raise PWTimeout("Could not open the MSED hierarchy dropdown.")

    ticked = node.evaluate(
        """el => {
            const li = el.closest('li');
            const tree = el.closest('.jqx-tree') || li?.closest('[id]');
            try {
                const jq = window.jQuery(tree);
                jq.jqxTree('checkItem', li, true);
                return jq.jqxTree('getCheckedItems').length > 0;
            } catch (e) {
                return false;
            }
        }"""
    )

    if not ticked:
        item = page.locator("li:visible", has=node).last
        checkbox = item.locator(
            ".jqx-checkbox:visible, input[type=checkbox]:visible"
        ).first

        if checkbox.count():
            checkbox.click()
        else:
            bounds = node.bounding_box()
            if not bounds:
                raise RuntimeError("Could not locate the MSED checkbox.")
            page.mouse.click(
                bounds["x"] - 14,
                bounds["y"] + bounds["height"] / 2,
            )

    page.wait_for_timeout(500)
    safe_screenshot(page, "after_tick.png")

    page.keyboard.press("Escape")
    page.locator("body").click(position={"x": 5, "y": 400})
    wait_idle(page)


def normalize_meter(value):
    """Normalize meter serials without changing their meaningful digits."""
    return re.sub(r"[^A-Z0-9]", "", str(value or "").strip().upper())


def select_only_meter_row(page, meter_serial):
    """
    Find the exact meter serial in the device grid and select only that row.
    The header checkbox is never included because selection is row-scoped.
    """
    wanted = normalize_meter(meter_serial)
    if not wanted:
        raise ValueError("Excel meter serial number is blank.")

    # Locate a table row containing the exact meter serial in a cell.
    matching_rows = page.locator("tr").filter(
        has=page.locator("td").filter(
            has_text=re.compile(rf"^\s*{re.escape(str(meter_serial).strip())}\s*$", re.I)
        )
    )

    # Filter further to rows that actually have a device checkbox.
    candidates = []
    for i in range(matching_rows.count()):
        row = matching_rows.nth(i)
        if row.locator('input[type="checkbox"][name="group1[]"]').count():
            candidates.append(row)

    if len(candidates) != 1:
        # Fallback: inspect each checkbox's closest table row and match row text.
        rows = page.locator("tr")
        candidates = []
        for i in range(rows.count()):
            row = rows.nth(i)
            cb = row.locator('input[type="checkbox"][name="group1[]"]')
            if cb.count() and row.locator("td").count() > 0 and normalize_meter(row.inner_text()).find(wanted) >= 0:
                candidates.append(row)

    if len(candidates) != 1:
        visible_rows = []
        rows = page.locator("tr")
        for i in range(rows.count()):
            row = rows.nth(i)
            if row.locator('input[type="checkbox"][name="group1[]"]').count():
                visible_rows.append(row.inner_text().strip().replace("\n", " | "))
        raise RuntimeError(
            f"Expected exactly one grid row for meter {meter_serial!r}; "
            f"found {len(candidates)}. Device rows: {visible_rows}"
        )

    target_row = candidates[0]
    target_cb = target_row.locator(
        'input[type="checkbox"][name="group1[]"]'
    ).first

    # Only operate on device-row checkboxes. The header select-all checkbox
    # is in a different row and is deliberately excluded.
    rows = page.locator("tr")
    device_checkboxes = []
    for i in range(rows.count()):
        row = rows.nth(i)
        cb = row.locator('input[type="checkbox"][name="group1[]"]')
        if cb.count() and row.locator("td").count() > 0:
            device_checkboxes.append(cb.first)

    # Clear all device selections, then select the exact target.
    for cb in device_checkboxes:
        if cb.evaluate("(el) => el.checked"):
            cb.evaluate("(el) => el.click()")

    if not target_cb.evaluate("(el) => el.checked"):
        target_cb.evaluate("(el) => el.click()")

    selected = []
    for i, cb in enumerate(device_checkboxes):
        if cb.evaluate("(el) => el.checked"):
            selected.append(i)

    if len(selected) != 1:
        raise RuntimeError(
            f"Expected only meter {meter_serial} selected, "
            f"but selected device checkbox indexes are {selected}."
        )

    # Confirm the selected row still contains the exact requested serial.
    if wanted not in normalize_meter(target_row.inner_text()):
        raise RuntimeError(f"Selected row does not match meter {meter_serial}.")


# ------------------------- new / modified helpers -------------------------
def norm_name(s):
    return re.sub(r"\s+", " ", str(s or "")).strip().lower()


def pick_service(page, text, container_id="select2-ddlElecservice-container"):
    """Pick the exact name in the Service dropdown (Select2); fall back to "contains" if there is no exact match."""
    container = page.locator(f"#{container_id}")
    container.wait_for(state="visible", timeout=10_000)
    container.click()
    opts = page.locator(".select2-results__option:visible")
    exact = opts.filter(has_text=re.compile(rf"^\s*{re.escape(text)}\s*$", re.I))
    try:
        exact.first.wait_for(state="visible", timeout=SELECT_TIMEOUT)
        exact.first.click()
    except PWTimeout:
        loose = opts.filter(has_text=re.compile(re.escape(text), re.I)).first
        loose.wait_for(state="visible", timeout=5_000)
        loose.click()
    page.wait_for_function(
        """(id) => { const t = document.getElementById(id)?.textContent?.trim();
                     return !!t && t.toLowerCase() !== 'select'; }""",
        arg=container_id,
        timeout=5_000,
    )


class SubstationListEmpty(RuntimeError):
    """The Substation dropdown has only the placeholder (the list is empty)."""


GENERIC_WORDS = {"kv", "kva", "ss", "sub", "substation", "station", "gss", "the"}
OPTION_SEL = ".select2-results__option:not(.loading-results):not(.select2-results__message)"


def norm_key(s):
    """Ignore spaces / symbols / case: '33/11 KV ANTROLI' == '33/11KV Antroli'."""
    return re.sub(r"[^a-z0-9]", "", str(s or "").lower())


def name_words(text):
    return [w for w in re.findall(r"[A-Za-z]{3,}", text) if w.lower() not in GENERIC_WORDS]


def search_terms(text):
    """Search terms to try, whether the site searches from the start of the name or from anywhere in it."""
    t1 = re.sub(r"\s+", " ", re.sub(r"\s*/\s*", "/", text)).strip()          # '33 /11 KV' -> '33/11 KV'
    t2 = re.sub(r"(?<=\d)\s+(?=KV)", "", t1, flags=re.I)                      # '33/11 KV' -> '33/11KV'
    words = name_words(text)
    terms = [text.strip(), t1, t2, t2[:-1].strip(), t2[:-2].strip()] + ([max(words, key=len)] if words else [])
    out = []
    for t in terms:
        if t and t not in out:
            out.append(t)
    return out


def read_all_options(page, max_scrolls=40):
    """All rendered options of the dropdown (scrolls down to load paginated results too)."""
    opts = page.locator(OPTION_SEL)
    prev = -1
    for _ in range(max_scrolls):
        n = opts.count()
        if n == prev:
            break
        prev = n
        page.evaluate("""() => { const el = document.querySelector('.select2-results__options');
                                 if (el) el.scrollTop = el.scrollHeight; }""")
        page.wait_for_timeout(500)
    texts = [re.sub(r"\s+", " ", t).strip() for t in opts.all_inner_texts() if t.strip()]
    return [t for t in texts if t.lower() != "select"]               # the "Select" placeholder is not a real option


def match_substation(text, raw):
    """(chosen, None) | (None, reason). Raises RuntimeError if more than one option matches (so no wrong job is created)."""
    words = name_words(text)
    key = norm_key(text)
    levels = [
        [r for r in raw if norm_key(r) == key],                                        # exact (ignoring spacing)
        [r for r in raw if key in norm_key(r)],                                        # the name is inside the option
        [r for r in raw if words and all(norm_key(w) in norm_key(r) for w in words)],  # all the words are present
    ]
    for level in levels:
        if len(level) == 1:
            return level[0], None
        if len(level) > 1:
            raise RuntimeError(f"Several substations match '{text}': " + " | ".join(level[:6])
                               + " - send the full name")
    # Fallback: drop the last 1, then the last 2 letters of the name and check again (spelling differences). Only when exactly one option matches.
    for cut in (1, 2):
        short = key[:-cut]
        if len(short) < 8:                                   # a very short name risks a wrong match
            break
        hits = [r for r in raw if short in norm_key(r)]
        if len(hits) == 1:
            return hits[0], f"matched after dropping the last {cut} letter(s)"
        if len(hits) > 1:
            raise RuntimeError(f"Several substations match '{text}' (after dropping the last {cut} letter(s)): "
                               + " | ".join(hits[:6]) + " - send the full name")
    return None, "no match"


def pick_substation(page, text):
    """Pick the substation.
    1) First read the whole list without typing anything (so it does not depend on how the site searches) and match it here.
    2) If the list is empty (the site lists options only after typing), try several different search terms.
    Different spacing in the name (33/11 KV vs 33/11KV) is fine. A wrong or partial match raises an error."""
    container = page.locator("#select2-ddlElecSubstation-container")
    container.wait_for(state="visible", timeout=10_000)
    container.click()
    search = page.locator(".select2-search--dropdown .select2-search__field:visible").first
    search.wait_for(state="visible", timeout=5_000)
    page.wait_for_timeout(800)                              # let the list load

    raw = read_all_options(page)
    chosen, _why = match_substation(text, raw) if raw else (None, "empty list")

    if chosen is None and not raw:                          # the list appears only after typing
        for term in search_terms(text):
            search.fill("")
            search.fill(term)
            page.wait_for_timeout(1200)
            raw = read_all_options(page)
            if raw:
                chosen, _why = match_substation(text, raw)
                if chosen:
                    break

    if chosen is None:
        safe_screenshot(page, "error_substation_nooption.png")
        page.keyboard.press("Escape")
        if not raw:
            raise SubstationListEmpty(f"Substation list is empty for '{text}' (only the 'Select' placeholder). "
                                      "Check that the hierarchy and device type are selected in ServeIT.")
        import difflib
        near = difflib.get_close_matches(norm_key(text), [norm_key(r) for r in raw], n=4, cutoff=0.5)
        near_names = [next(r for r in raw if norm_key(r) == k) for k in near]       # closest first
        raise RuntimeError(f"'{text}' not found among {len(raw)} substations on ServeIT."
                           + (" Closest: " + " | ".join(near_names) if near_names else ""))

    pattern = re.compile(r"^\s*" + re.escape(chosen).replace(r"\ ", r"\s+") + r"\s*$")
    page.locator(OPTION_SEL).filter(has_text=pattern).first.click()
    page.wait_for_function(
        """() => { const t = document.getElementById('select2-ddlElecSubstation-container')?.textContent?.trim();
                   return !!t && t.toLowerCase() !== 'select'; }""",
        timeout=5_000,
    )
    return chosen


def field_locator(page, field):
    """By id first; if it is not found, use the dropdown after the label."""
    loc = page.locator(field["selector"])
    try:
        loc.wait_for(state="visible", timeout=4_000)
        return loc
    except PWTimeout:
        label = field.get("label")
        if not label:
            raise
        alt = page.locator(
            f"xpath=(//label[contains(normalize-space(.), '{label}')])[1]/following::select[1]")
        alt.wait_for(state="visible", timeout=6_000)
        return alt


def fields_ok(page, fields):
    """Do the select-type fields still show the expected value? (they may reset when a substation is chosen)"""
    for field in fields:
        if field["type"] != "select":
            continue
        try:
            loc = field_locator(page, field)
            shown = loc.evaluate("e => (e.options[e.selectedIndex] || {}).text || ''").strip()
        except Exception:                                   # noqa: BLE001
            return False
        if shown.lower() != str(field["value"]).strip().lower():
            return False
    return True


def apply_fields(page, fields):
    for field in fields:
        loc = field_locator(page, field)
        kind, value = field["type"], field["value"]
        if kind == "select":
            loc.select_option(label=value)
        elif kind == "select2":
            container = page.locator(f"#{field['selector'].lstrip('#')}")
            container.click()
            page.locator(".select2-results__option:visible", has_text=value).first.click()
        elif kind == "text":
            loc.fill(str(value))
        elif kind == "checkbox":
            if loc.is_checked() != bool(value):
                loc.click()
        else:
            raise ValueError(f"Unknown field type: {kind}")
        wait_idle(page)


def login(page, password, username=None):
    page.goto(f"{BASE}/Login", wait_until="domcontentloaded")
    page.locator("#txtUsername").fill(username or USERNAME)
    page.locator("#txtPassword").fill(password)
    page.locator("form button:has-text('Login')").click()
    page.wait_for_url(re.compile(r".*/Index"), timeout=30_000)
    print("ServeIT login successful.")


def open_create_job_form(page, kind, password):
    cfg = JOB_TYPES[kind]
    page.goto(f"{BASE}/JobManagement/CreateJob", wait_until="domcontentloaded")
    if "login" in page.url.lower():                    # the session expired
        login(page, password)
        page.goto(f"{BASE}/JobManagement/CreateJob", wait_until="domcontentloaded")
    page.locator("#tabelectricaljobs").click()
    pick_service(page, cfg["service"])
    page.locator("#ddlElecjob").select_option(label=cfg["job_type"])
    tick_hierarchy(page)


JS_VALIDATION = """() => {
  const re = /required|please select|mandatory|invalid/i;
  for (const e of document.querySelectorAll('[class*="error"], [class*="valid"], .text-danger, .alert')) {
    const r = e.getBoundingClientRect(), st = getComputedStyle(e);
    if (r.width > 0 && r.height > 0 && st.visibility !== 'hidden' && st.display !== 'none'
        && re.test(e.innerText || '')) return e.innerText.trim().slice(0, 120);
  }
  return '';
}"""


def click_btn(page, css, text):
    """By id first (the visible one); if it is not found, by the button text (View / Save)."""
    loc = page.locator(f"{css}:visible")
    if loc.count():
        loc.first.click()
        return
    btn = page.get_by_role("button", name=re.compile(rf"^\s*{re.escape(text)}\s*$", re.I))
    btn.first.wait_for(state="visible", timeout=10_000)
    btn.first.click()


def select_substation_and_fields(page, cfg, substation):
    """Set the substation and the constant fields (device type ...).
    Order: substation first for removal/repair; device type first for breakdown (fields_first).
    If the substation list is empty, apply the fields first and try again. If the fields were
    reset after choosing the substation, apply them again."""
    fields_done = False
    if cfg.get("fields_first"):
        apply_fields(page, cfg["fields"])
        fields_done = True
    try:
        chosen = pick_substation(page, substation)
    except SubstationListEmpty:
        if fields_done:
            raise
        apply_fields(page, cfg["fields"])                   # the list may only appear after the device type is chosen
        fields_done = True
        wait_idle(page)
        chosen = pick_substation(page, substation)
    wait_idle(page)
    if not fields_done or not fields_ok(page, cfg["fields"]):
        apply_fields(page, cfg["fields"])
    return chosen


def create_one_job(page, kind, substation, meter):
    cfg = JOB_TYPES[kind]
    chosen = select_substation_and_fields(page, cfg, substation)
    click_btn(page, cfg["view_btn"], "View")
    wait_idle(page)

    select_only_meter_row(page, meter)

    popup = page.locator("#popupMessage")
    click_btn(page, cfg["save_btn"], "Save")
    message, waited = None, 0
    while waited < LOADING_TIMEOUT:
        if popup.is_visible():
            message = popup.inner_text().strip()
            break
        problem = page.evaluate(JS_VALIDATION) if waited >= 3_000 else ""
        if problem:                                     # the form blocked the save (e.g. a required field is empty)
            safe_screenshot(page, "error_validation.png")
            raise RuntimeError(f"Form validation stopped the save: {problem}")
        page.wait_for_timeout(500)
        waited += 500
    if message is None:
        safe_screenshot(page, "error_save_confirmation_missing.png")
        raise SubmissionUnconfirmed(
            "Save was clicked but no confirmation appeared. Check ServeIT manually before sending again."
        )
    page.locator("#popupBox > div:nth-of-type(1) > span:nth-of-type(2)").click()
    popup.wait_for(state="hidden", timeout=10_000)

    match = re.search(r"Job\s*id\s*[-:#]?\s*(\d+)", message, re.I)
    if match:
        return {"status": "created", "job_id": match.group(1), "message": message, "substation": chosen}
    if "already created" in message.lower():
        return {"status": "duplicate", "job_id": "", "message": message, "substation": chosen}
    return {"status": "unrecognized", "job_id": "", "message": message, "substation": chosen}


# ------------------------- Assign job (steps from assign_job.py) -------------------------
JS_SELECT = """
(ids) => {
  const want = new Set(ids);
  const found = new Set();
  const boxes = Array.from(document.querySelectorAll('input[name="group1[]"]'))
                     .filter(b => b.offsetParent !== null);
  for (const cb of boxes) {
    const tr = cb.closest('tr');
    if (!tr) continue;
    const cells = Array.from(tr.querySelectorAll('td'));
    const hit = cells.map(c => c.innerText.trim()).find(t => want.has(t));
    if (hit !== undefined) {
      if (!cb.checked) cb.click();
      if (cb.checked) found.add(hit);
    }
  }
  return {total: boxes.length, found: Array.from(found)};
}
"""


def assign_open(page, password):
    page.goto(ASSIGN_URL, wait_until="domcontentloaded")
    if "login" in page.url.lower():                    # session expired
        login(page, password, ASSIGN_LOGIN_USER)
        page.goto(ASSIGN_URL, wait_until="domcontentloaded")
    page.click("#tabunassign")
    page.wait_for_selector("#select2-ddlservicename-container", state="visible")


def assign_select_job_type(page, job_type):
    try:
        page.select_option("#ddljobtype", label=job_type, timeout=5_000)
        return
    except Exception:                                   # noqa: BLE001
        opts = [o.strip() for o in page.locator("#ddljobtype option").all_inner_texts() if o.strip()]
        hit = [o for o in opts if o.lower() != "select"
               and (job_type.lower() in o.lower() or o.lower() in job_type.lower())]
        if len(hit) != 1:
            raise RuntimeError(f"Job type '{job_type}' not available on Assign Job page (options: {opts})")
        page.select_option("#ddljobtype", label=hit[0])


def view_jobs(page):
    """Click View (3 ways) and wait until the 'Assign All' button appears."""
    page.keyboard.press("Escape")
    btn = page.locator("#btnview")
    btn.wait_for(state="visible", timeout=10_000)
    for attempt in range(3):
        try:
            if attempt == 0:
                btn.click(timeout=5_000)
            elif attempt == 1:
                btn.click(force=True, timeout=5_000)
            else:
                page.evaluate("document.getElementById('btnview').click()")
        except Exception:                               # noqa: BLE001
            continue
        try:
            page.wait_for_selector("#btnassignall", state="visible", timeout=15_000)
            return True
        except PWTimeout:
            pass
    return False


def select_rows(page, job_ids):
    page.locator('input[name="group1[]"]:visible').first.wait_for(state="visible", timeout=15_000)
    res = page.evaluate(JS_SELECT, job_ids)
    found = set(res["found"])
    return [j for j in job_ids if j in found], [j for j in job_ids if j not in found], res["total"]


def pick_user(page, user_name):
    page.click("#divddlassignfusername .select2-selection")
    search = page.locator(".select2-search__field").last
    search.wait_for(state="visible", timeout=10_000)
    search.fill(user_name)
    page.wait_for_timeout(800)
    options = page.locator(".select2-results__option:not(.select2-results__message)")
    n = options.count()
    if n == 0:
        raise RuntimeError(f"User '{user_name}' not found in the dropdown")
    texts = [options.nth(i).inner_text().strip() for i in range(n)]
    want = user_name.strip().lower()
    exact = [i for i, t in enumerate(texts) if t.lower() == want or t.split(" - ")[0].strip().lower() == want]
    if exact:
        idx = exact[0]
    elif n == 1:
        idx = 0
    else:
        raise RuntimeError(f"Several users match '{user_name}': {texts[:5]} - send the full user ID")
    chosen = texts[idx]
    options.nth(idx).click()
    return chosen


def save_assign(page):
    page.click("#btnsaveassigndata")
    msg = ""
    try:
        page.wait_for_selector("#popupBox", state="visible", timeout=30_000)
        page.wait_for_timeout(1000)
        msg = page.locator("#popupBox").inner_text().replace("\n", " ")
        msg = re.sub(r"^\s*Message!?\s*", "", msg).replace("\u00d7", "").strip()
    except PWTimeout:
        pass
    try:
        page.click("#popupBox > div:nth-of-type(1) > span:nth-of-type(2)", timeout=5_000)
    except Exception:                                   # noqa: BLE001
        pass
    return msg


def assign_jobs(page, password, kind, job_ids, user_name):
    """Assign the newly created job IDs to the user. If a new job is slow to show up in the list, try once more."""
    cfg = JOB_TYPES[kind]
    matched, missing = [], list(job_ids)
    for attempt in range(2):
        assign_open(page, password)
        pick_service(page, cfg["service"], "select2-ddlservicename-container")
        page.wait_for_function("document.querySelectorAll('#ddljobtype option').length > 1", timeout=15_000)
        assign_select_job_type(page, cfg["job_type"])
        if view_jobs(page):
            page.click("#btnassignall")
            matched, missing, _total = select_rows(page, job_ids)
            if matched:
                break
        if attempt == 0:
            page.wait_for_timeout(4_000)                # let the job show up in the list, then try again
    if not matched:
        safe_screenshot(page, "error_assign_nojobs.png")
        raise RuntimeError(f"Job ID(s) {', '.join(job_ids)} not found in Unassigned jobs")

    chosen = pick_user(page, user_name)
    msg = save_assign(page)
    safe_screenshot(page, "assign_after_save.png")
    if re.search(r"success", msg or "", re.I):
        return {"status": "assigned", "assigned_ids": matched, "missing": missing, "user": chosen, "message": msg}
    return {"status": "unconfirmed", "assigned_ids": [], "missing": missing, "user": chosen,
            "message": msg or "no confirmation text captured"}


def first_line(exc):
    """First line of an exception message (never fails, even when the message is empty)."""
    lines = str(exc).splitlines()
    return lines[0] if lines else type(exc).__name__


class ServeIT:
    """A logged-in session for the bot. create_job() never raises an exception."""

    def __init__(self, page, password, dry_run=False, assign_page=None, assign_password=""):
        self.page, self.password, self.dry_run = page, password, dry_run
        self.assign_page, self.assign_password = assign_page, assign_password

    def create_job(self, kind, substation, meter):
        if self.dry_run:
            return {"status": "created", "job_id": "DRYRUN-" + datetime.now().strftime("%H%M%S"),
                    "message": "dry run", "substation": substation}
        try:
            open_create_job_form(self.page, kind, self.password)
            return create_one_job(self.page, kind, substation, meter)
        except SubmissionUnconfirmed as exc:
            safe_screenshot(self.page, f"error_submission_{meter}.png")
            return {"status": "unconfirmed", "job_id": "", "message": str(exc), "substation": substation}
        except Exception as exc:                                        # noqa: BLE001
            safe_screenshot(self.page, f"error_{meter}.png")
            return {"status": "error", "job_id": "", "substation": substation,
                    "message": f"{type(exc).__name__}: {first_line(exc)}"}

    def assign_jobs(self, kind, job_ids, user_name):
        """Never raises an exception."""
        if self.dry_run:
            return {"status": "assigned", "assigned_ids": list(job_ids), "missing": [], "user": user_name,
                    "message": "dry run"}
        if self.assign_page is None:
            return {"status": "error", "assigned_ids": [], "missing": list(job_ids), "user": user_name,
                    "message": "Assignment is not enabled (no Assign Job login was given at start)"}
        try:
            return assign_jobs(self.assign_page, self.assign_password, kind, job_ids, user_name)
        except Exception as exc:                                            # noqa: BLE001
            safe_screenshot(self.assign_page, "error_assign.png")
            return {"status": "error", "assigned_ids": [], "missing": list(job_ids), "user": user_name,
                    "message": f"{type(exc).__name__}: {first_line(exc)}"}


# ------------------------- --inspect (to find the field ids, e.g. for the Breakdown form) -------------------------
JS_DUMP = """() => [...document.querySelectorAll('select, input, textarea, button, [id^=select2-][id$=-container]')].map(e => {
  const id = e.id || '';
  const lab = (id && document.querySelector(`label[for="${id}"]`)) || e.closest('div')?.querySelector('label');
  const vis = !!(e.offsetWidth || e.offsetHeight || e.getClientRects().length);
  return { tag: e.tagName.toLowerCase(), type: e.type || '', id, name: e.name || '', visible: vis,
           disabled: !!e.disabled, label: (lab?.innerText || '').trim().slice(0, 40),
           text: (e.tagName === 'BUTTON' ? e.innerText : (e.value || e.textContent || '')).trim().slice(0, 40),
           options: e.tagName === 'SELECT' ? [...e.options].slice(0, 15).map(o => o.text.trim()) : undefined };
})"""


def inspect_form(kind, substation, password):
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=False, slow_mo=SLOW_MO)
        context = browser.new_context(ignore_https_errors=True, viewport={"width": 1530, "height": 950})
        page = context.new_page()
        page.set_default_timeout(20_000)
        login(page, password)
        open_create_job_form(page, kind, password)
        if substation:
            print("Substation:", pick_substation(page, substation))
            wait_idle(page)
            apply_fields(page, JOB_TYPES[kind]["fields"])
        page.wait_for_timeout(1000)
        rows = page.evaluate(JS_DUMP)
        out = RESULTS_DIR / f"inspect_{kind}.txt"
        with open(out, "w", encoding="utf-8") as f:
            for r in rows:
                if r["visible"] or r["tag"] == "select":
                    f.write(str(r) + "\n")
        safe_screenshot(page, f"inspect_{kind}.png")
        print(f"Saved: {out}")
        browser.close()


if __name__ == "__main__":
    import argparse
    ap = argparse.ArgumentParser()
    ap.add_argument("--inspect", choices=list(JOB_TYPES))
    ap.add_argument("--substation", default="")
    a = ap.parse_args()
    if not a.inspect:
        sys.exit("Use: python proq100_serveit_job.py --inspect breakdown --substation \"ANTROLI\"")
    pwd = os.environ.get("FFS_PASS") or getpass.getpass(f"Password for {USERNAME}: ")
    inspect_form(a.inspect, a.substation, pwd)
