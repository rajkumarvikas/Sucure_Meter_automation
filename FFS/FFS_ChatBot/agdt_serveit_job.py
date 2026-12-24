"""
AGDT ServeIT Job Module   (agdt_serveit_job.py)
ServeIT (ffsaws.fieldservices.online:1070) job creation + assignment for AGDT meters.
Used by agdt_whatsapp_job_bot.py - keep both files in the same folder.

ServeIT (ffsaws.fieldservices.online:1070) - AGDT jobs: create + assign
Job types: removal / repair / breakdown (DT FMS)

IMPORTANT - how this file was made:
  * SECTION A (removal / repair) is copied UNCHANGED from your removal_assign.py / repair_assign.py
  * SECTION B (breakdown)        is copied UNCHANGED from your fms_breakdown_assign.py
  The copied functions only got a suffix (_rr / _fms) so they can live in one file. The logic, selectors and
  waits are exactly the ones in your scripts (the Hinglish messages in section B were translated to English).
  Two things are added AROUND them and nothing else:
    1. if your script's own substation step (type the name, pick the option) finds no option, a fuzzy fallback
       is tried (spacing ignored, last 1-2 letters dropped); several matches = error, never a guess
    2. if ServeIT shows the login page (session expired), the bot logs in again
Job types:
  removal   : CreateJob page, service "Meter Replacement", job type "Burnt Meter Removal"
  repair    : CreateJob page, service "Meter Installation", job type "Repaired Meter Installation"
  breakdown : FMS_Job page,   service "FMS",                job type "DT FMS" (device type DT)
"""
import os
import re
from datetime import datetime
from pathlib import Path

from playwright.sync_api import TimeoutError as PWTimeout

# ------------------------- CONFIGURATION -------------------------
BASE = "https://ffsaws.fieldservices.online:1070"
USERNAME = os.environ.get("FFS_USER", "RoshanT")        # the same login is used to create and to assign
PASSWORD = None                                            # set by ServeIT(...) below
HEADLESS = False
SLOW_MO = 100
LOADING_TIMEOUT = 90_000
SELECT_TIMEOUT = 15_000

# All output in one place: output/errors (error screenshots) and output/results (jobs_log.xlsx, other screenshots)
OUTPUT_DIR = Path(__file__).resolve().parent / "output_agdt"
ERRORS_DIR = OUTPUT_DIR / "errors"
RESULTS_DIR = OUTPUT_DIR / "results"
for _d in (ERRORS_DIR, RESULTS_DIR):
    _d.mkdir(parents=True, exist_ok=True)

RR_DEVICE_TYPE = "Distribution Transformer"                # removal / repair (from removal_assign.py)
FMS_SERVICE = "FMS"                                        # breakdown (from fms_breakdown_assign.py)
FMS_JOB_TYPE = "DT FMS"
FMS_DEVICE_TYPE = "DT"

JOB_TYPES = {
    "removal": {"page": "CreateJob", "service": "Meter Replacement", "job_type": "Burnt Meter Removal"},
    "repair": {"page": "CreateJob", "service": "Meter Installation", "job_type": "Repaired Meter Installation"},
    "breakdown": {"page": "FMS_Job", "service": FMS_SERVICE, "job_type": FMS_JOB_TYPE},
}

CB = 'input[type="checkbox"][name="group1[]"]'


class SubmissionUnconfirmed(Exception):
    """Save was clicked but no confirmation popup appeared."""


class SubstationListEmpty(RuntimeError):
    """The Substation dropdown has only the placeholder (the list is empty)."""


# ------------------------- tiny shared helpers -------------------------
def log(msg):
    print(f"[{datetime.now():%H:%M:%S}] {msg}", flush=True)


def norm(s):
    return re.sub(r"\s+", " ", str(s or "")).strip().upper()


def exact(text):
    return re.compile(rf"^\s*{re.escape(text)}\s*$")


def output_path(filename):
    """error* files -> output/errors (with date-time, never overwritten); everything else -> output/results."""
    if filename.lower().startswith("error"):
        return ERRORS_DIR / f"{datetime.now():%Y%m%d_%H%M%S}_{filename}"
    return RESULTS_DIR / filename


def safe_screenshot(page, name):
    try:
        path = output_path(name)
        page.screenshot(path=str(path), full_page=True, timeout=15_000)
        print(f"Screenshot saved: {path}")
        return str(path)
    except Exception as exc:                                        # noqa: BLE001
        print(f"WARNING: could not save screenshot {name}: {exc}")
        return None


# ------------------------- login -------------------------
def login(page, password, username=None):
    page.goto(f"{BASE}/Login", wait_until="domcontentloaded")
    page.locator("#txtUsername").fill(username or USERNAME)
    page.locator("#txtPassword").fill(password)
    page.locator("form button:has-text('Login')").click()
    try:
        page.wait_for_url(re.compile(r".*/Index"), timeout=30_000)
    except PWTimeout:
        safe_screenshot(page, "error_login_failed.png")
        raise RuntimeError("Login failed (wrong password, or the page did not reach /Index).")
    print("ServeIT login successful.")


def goto_logged_in(page, url, password):
    """Open a page; if ServeIT sent us to the login page (session expired), log in again."""
    page.goto(url, wait_until="domcontentloaded")
    if "login" in page.url.lower():
        login(page, password)
        page.goto(url, wait_until="domcontentloaded")


# =====================================================================================
# SECTION A - REMOVAL / REPAIR: copied unchanged from removal_assign.py / repair_assign.py
# (only the function names got a _rr suffix; the one deliberate change is marked in create_one_job_rr)
# =====================================================================================

def wait_idle_rr(page):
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


def close_popups_rr(page):
    """Close any open dropdown/tree the same way removal.py does."""
    page.keyboard.press("Escape")
    page.locator("body").click(position={"x": 5, "y": 400})
    wait_idle_rr(page)


def select2_pick_rr(page, container_css, search_text=None, option_text=None):
    """Choose an item from a Select2 dropdown (exact text preferred) and verify it applied."""
    container = page.locator(container_css).first
    container.wait_for(state="visible", timeout=10_000)
    container.click()

    if search_text:
        search = page.locator(".select2-search--dropdown .select2-search__field:visible").first
        search.wait_for(state="visible", timeout=5_000)
        search.fill(search_text)
        target = search_text
    elif option_text:
        target = option_text
    else:
        raise ValueError("Provide either search_text or option_text.")

    options = page.locator(
        ".select2-results__option:visible:not(.loading-results):not(.select2-results__message)",
        has_text=re.compile(re.escape(target), re.I),
    )
    try:
        options.first.wait_for(state="visible", timeout=SELECT_TIMEOUT)
    except PWTimeout:
        safe_screenshot(page, "error_select2_nooption.png")
        raise PWTimeout(f"No Select2 option found for '{target}'.")

    page.wait_for_timeout(400)  # let the filtered list settle
    texts = [t.strip() for t in options.all_inner_texts()]
    idx = next((i for i, t in enumerate(texts) if norm(t) == norm(target)), 0)
    log(f"    picked: {texts[idx]}")
    options.nth(idx).click()

    for _ in range(10):  # verify the selection really applied
        shown = container.inner_text().strip()
        if shown and shown.lower() != "select":
            return
        page.wait_for_timeout(500)
    safe_screenshot(page, "error_select_not_applied.png")
    raise PWTimeout(f"Selection did not apply for '{target}'.")


def tick_hierarchy_rr(page):
    """Open the hierarchy and tick the MSED root node (same logic as removal.py)."""
    wait_idle_rr(page)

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
        checkbox = item.locator(".jqx-checkbox:visible, input[type=checkbox]:visible").first
        if checkbox.count():
            checkbox.click()
        else:
            bounds = node.bounding_box()
            if not bounds:
                raise RuntimeError("Could not locate the MSED checkbox.")
            page.mouse.click(bounds["x"] - 14, bounds["y"] + bounds["height"] / 2)

    page.wait_for_timeout(500)
    safe_screenshot(page, "after_tick.png")
    log("    Hierarchy: MSED ticked")

    close_popups_rr(page)


def open_create_job_form_rr(page, service, job_type):
    page.goto(f"{BASE}/JobManagement/CreateJob", wait_until="domcontentloaded")
    page.locator("#tabelectricaljobs").click()
    select2_pick_rr(page, "#select2-ddlElecservice-container", option_text=service)
    page.locator("#ddlElecjob").select_option(label=job_type)
    tick_hierarchy_rr(page)


def checked_feeder_labels_rr(page):
    """Feeders currently ticked, read from the dropdown box text (e.g. '11 KV SOYGAON,JARANDI')."""
    text = page.locator("#dropdownlistContentddlElecSSDevice").inner_text()
    return [norm(x) for x in text.split(",") if x.strip() and norm(x) != "SELECT"]


def tick_feeders_rr(page):
    """Distribution Transformer needs a feeder: tick EVERY feeder of the substation and verify."""
    box = page.locator("#dropdownlistContentddlElecSSDevice")
    box.wait_for(state="visible", timeout=15_000)
    box.click()
    page.wait_for_timeout(800)

    labels = []
    for i in range(60):
        item = page.locator(f"#listitem{i}innerListBoxddlElecSSDevice")
        if item.count() == 0:
            break
        label = " ".join(item.inner_text().split()) or f"feeder {i + 1}"
        labels.append(label)
        if norm(label) in checked_feeder_labels_rr(page):  # already ticked -> do not click (would untick)
            continue
        item.locator("xpath=./div/div/div").first.click()
        page.wait_for_timeout(400)

    if not labels:
        safe_screenshot(page, "error_no_feeder.png")
        raise RuntimeError("No feeder found for this substation.")

    got = checked_feeder_labels_rr(page)
    if len(got) != len(labels):
        safe_screenshot(page, "error_feeder_not_all_ticked.png")
        raise RuntimeError(f"Feeders in list: {labels}, ticked: {got}. Not all feeders are ticked.")
    log(f"    Feeder: all {len(labels)} ticked -> {', '.join(labels)}")
    close_popups_rr(page)


def normalize_meter_rr(value):
    return re.sub(r"[^A-Z0-9]", "", str(value or "").strip().upper())


def select_only_meter_row_rr(page, meter_serial):
    """Find the exact meter serial in the device grid and select only that row."""
    wanted = normalize_meter_rr(meter_serial)
    if not wanted:
        raise ValueError("Meter serial number is blank.")

    matching_rows = page.locator("tr").filter(
        has=page.locator("td").filter(
            has_text=re.compile(rf"^\s*{re.escape(str(meter_serial).strip())}\s*$", re.I)
        )
    )

    candidates = []
    for i in range(matching_rows.count()):
        row = matching_rows.nth(i)
        if row.locator('input[type="checkbox"][name="group1[]"]').count():
            candidates.append(row)

    if len(candidates) != 1:
        rows = page.locator("tr")
        candidates = []
        for i in range(rows.count()):
            row = rows.nth(i)
            cb = row.locator('input[type="checkbox"][name="group1[]"]')
            if cb.count() and row.locator("td").count() > 0 and normalize_meter_rr(row.inner_text()).find(wanted) >= 0:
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
            f"found {len(candidates)}. Device rows: {visible_rows[:8]}"
        )

    target_row = candidates[0]
    target_cb = target_row.locator('input[type="checkbox"][name="group1[]"]').first

    rows = page.locator("tr")
    device_checkboxes = []
    for i in range(rows.count()):
        row = rows.nth(i)
        cb = row.locator('input[type="checkbox"][name="group1[]"]')
        if cb.count() and row.locator("td").count() > 0:
            device_checkboxes.append(cb.first)

    for cb in device_checkboxes:  # clear all, then tick only the target
        if cb.evaluate("(el) => el.checked"):
            cb.evaluate("(el) => el.click()")
    if not target_cb.evaluate("(el) => el.checked"):
        target_cb.evaluate("(el) => el.click()")

    selected = [i for i, cb in enumerate(device_checkboxes) if cb.evaluate("(el) => el.checked")]
    if len(selected) != 1:
        raise RuntimeError(f"Expected only meter {meter_serial} selected, got indexes {selected}.")
    if wanted not in normalize_meter_rr(target_row.inner_text()):
        raise RuntimeError(f"Selected row does not match meter {meter_serial}.")


def fake_save_rr(page, button, label):
    """SAFE MODE: looks like a Save click (scroll, red highlight, hover, banner) but NEVER clicks."""
    button.scroll_into_view_if_needed()
    button.evaluate(
        "e => { e.dataset.oldstyle = e.style.cssText;"
        " e.style.outline = '4px solid red'; e.style.boxShadow = '0 0 14px 4px red'; }"
    )
    button.hover()
    page.evaluate(
        """t => { const d = document.createElement('div'); d.id = '__dummy_banner'; d.textContent = t;
        d.style.cssText = 'position:fixed;top:0;left:0;right:0;z-index:2147483647;background:#d32f2f;'
          + 'color:#fff;font:bold 18px Arial;padding:10px;text-align:center;';
        document.body.appendChild(d); }""",
        f"DUMMY SAVE ({label}) - button NOT clicked, nothing was saved",
    )
    page.wait_for_timeout(1800)
    safe_screenshot(page, f"dummy_save_{label.replace(' ', '_')}.png")
    page.evaluate("() => { const b = document.getElementById('__dummy_banner'); if (b) b.remove(); }")
    button.evaluate("e => { e.style.cssText = e.dataset.oldstyle || ''; }")
    log(f"    [DUMMY] Save clicked (simulated only, nothing saved) - {label}")


def read_popup_rr(page, timeout=LOADING_TIMEOUT):
    """Wait for the website's confirmation popup, read it, close it."""
    popup = page.locator("#popupMessage")
    popup.wait_for(state="visible", timeout=timeout)
    message = popup.inner_text().strip()
    page.locator("#popupBox > div:nth-of-type(1) > span:nth-of-type(2)").click()
    popup.wait_for(state="hidden", timeout=10_000)
    return message


def create_one_job_rr(page, substation, meter_serial, real_save):
    """Returns (job_id or None, message, status)."""
    pick_substation_with_fallback(
        page, substation,
        lambda: select2_pick_rr(page, "#select2-ddlElecSubstation-container", search_text=substation),
    )
    wait_idle_rr(page)

    page.locator("#ddlPT_Feeder").select_option(label=RR_DEVICE_TYPE)
    wait_idle_rr(page)
    tick_feeders_rr(page)

    page.locator("#btnviewSystemData").click()
    wait_idle_rr(page)

    print(f"    Searching grid for meter: {meter_serial}")
    select_only_meter_row_rr(page, meter_serial)
    print(f"    Selected exact meter: {meter_serial}")

    save_btn = page.locator("#btnSaveSystemData")
    if not real_save:
        fake_save_rr(page, save_btn, "create job")
        return None, "DUMMY: Save not clicked", "dummy"

    save_btn.click()
    try:
        message = read_popup_rr(page)
    except PWTimeout:
        safe_screenshot(page, "error_save_confirmation_missing.png")
        raise SubmissionUnconfirmed(
            "Save was clicked but no confirmation appeared. "
            "Check the website manually before running this meter again."
        )

    match = re.search(r"Job\s*id\s*[-:#]?\s*(\d+)", message, re.I)
    if match:
        return match.group(1), message, "created"
    if "already created" in message.lower():
        return None, message, "duplicate"
    return None, message, "unrecognized"


def tick_row_by_cell_rr(page, cell_text):
    """Tick the checkbox of the visible grid row that has a cell exactly equal to cell_text."""
    rows = (
        page.locator("tr:visible")
        .filter(has=page.locator('input[type="checkbox"][name="group1[]"]'))
        .filter(has=page.locator("td").filter(has_text=re.compile(rf"^\s*{re.escape(cell_text)}\s*$")))
    )
    if rows.count() == 0:
        return False
    cb = rows.first.locator('input[type="checkbox"][name="group1[]"]').first
    if not cb.evaluate("(el) => el.checked"):
        cb.evaluate("(el) => el.click()")
    log("    ticked: " + " ".join(rows.first.inner_text().split())[:110])
    return True


def assign_jobs_rr(page, service, job_type, job_ids, user, real_save):
    """Assign job > Unassigned job > View > Assign All > tick the new jobs > user > Save."""
    attempts = 3 if real_save else 1
    missing = list(job_ids)

    for attempt in range(1, attempts + 1):
        page.goto(f"{BASE}/JobManagement/AssignJob", wait_until="domcontentloaded")
        wait_idle_rr(page)
        page.locator("#tabunassign").click()
        select2_pick_rr(page, "#select2-ddlservicename-container", option_text=service)
        page.locator("#ddljobtype").select_option(label=job_type)
        page.locator("#btnview").click()
        wait_idle_rr(page)
        page.locator("#btnassignall").click()
        wait_idle_rr(page)
        page.wait_for_timeout(800)

        missing = [j for j in job_ids if not tick_row_by_cell_rr(page, j)]
        if not missing:
            break
        if attempt < attempts:
            log(f"    jobs not in list yet ({', '.join(missing)}), retrying in 4s ...")
            page.wait_for_timeout(4000)

    if job_ids and len(missing) == len(job_ids):
        safe_screenshot(page, "error_assign_no_match.png")
        raise RuntimeError("Created Job IDs were not found in the Unassigned list.")

    if not job_ids:
        # SAFE MODE: nothing was created, so tick the first row only to demonstrate the step
        log("    SAFE MODE: no real Job ID exists -> ticking the FIRST row as a stand-in (demo only)")
        first = page.locator("tr:visible").filter(has=page.locator('input[type="checkbox"][name="group1[]"]')).first
        first.locator('input[type="checkbox"][name="group1[]"]').first.evaluate("(el) => { if (!el.checked) el.click(); }")

    select2_pick_rr(page, "#divddlassignfusername .select2-selection", search_text=user)
    safe_screenshot(page, "assign_ready.png")

    pane = page.locator("#divddlassignfusername").locator(
        "xpath=ancestor::div[contains(@class,'tab-pane')][1]"
    )
    save_btn = pane.locator("input[value='Save']:visible, button:has-text('Save'):visible").first
    if save_btn.count() == 0:
        save_btn = page.locator("input[value='Save']:visible, button:has-text('Save'):visible").first

    if not real_save:
        fake_save_rr(page, save_btn, "assign job")
        return "DUMMY: Save not clicked", missing

    save_btn.click()
    try:
        message = read_popup_rr(page, timeout=30_000)
    except PWTimeout:
        safe_screenshot(page, "error_assign_confirmation_missing.png")
        raise SubmissionUnconfirmed("Assign Save was clicked but no confirmation popup was read. Check the website.")
    return message, missing


# =====================================================================================
# SECTION B - BREAKDOWN (DT FMS): copied unchanged from fms_breakdown_assign.py
# (function names got an _fms suffix; Hinglish messages translated to English; one marked change)
# =====================================================================================

def wait_loader_fms(page, timeout=60000):
    try:
        page.locator("text=Loading. Please wait.").first.wait_for(state="hidden", timeout=timeout)
    except PWTimeout:
        pass
    page.wait_for_load_state("networkidle")


def wait_idle_fms(page):
    """Wait until the '.loading' overlays are gone."""
    page.wait_for_timeout(300)
    try:
        page.wait_for_function(
            """() => [...document.querySelectorAll('.loading')].every(el => {
                const r = el.getBoundingClientRect(); const s = getComputedStyle(el);
                return s.display === 'none' || s.visibility === 'hidden' || (r.width === 0 && r.height === 0);
            })""",
            timeout=20_000,
        )
    except PWTimeout:
        pass
    wait_loader_fms(page)


def close_popups_fms(page):
    try:
        page.keyboard.press("Escape")
        page.mouse.click(5, 400)
    except Exception:
        pass
    page.wait_for_timeout(300)


def select2_pick_fms(page, container_css, text, search=True):
    """Select2 dropdown: pick an option (after searching) and check that it was applied."""
    container = page.locator(container_css).first
    container.wait_for(state="visible", timeout=10_000)
    container.click()
    if search:
        box = page.locator(".select2-search--dropdown .select2-search__field:visible").first
        box.wait_for(state="visible", timeout=5_000)
        box.fill(text)
    options = page.locator(
        ".select2-results__option:visible:not(.loading-results):not(.select2-results__message)",
        has_text=re.compile(re.escape(text), re.I),
    )
    try:
        options.first.wait_for(state="visible", timeout=15_000)
    except PWTimeout:
        safe_screenshot(page, "error_select2_nooption.png")
        raise PWTimeout(f"No Select2 option found for '{text}'.")
    page.wait_for_timeout(400)
    texts = [t.strip() for t in options.all_inner_texts()]
    want = norm(text)
    idx = next((i for i, t in enumerate(texts) if norm(t) == want), None)
    if idx is None:  # user list: "129Harsh12 - Name" -> pick the exact id, not 129Harsh123
        idx = next((i for i, t in enumerate(texts) if norm(t).startswith(want + " -")), 0)
    log(f"    picked: {texts[idx]}")
    options.nth(idx).click()
    for _ in range(10):
        shown = container.inner_text().strip()
        if shown and shown.lower() != "select":
            return
        page.wait_for_timeout(500)
    safe_screenshot(page, "error_select_not_applied.png")
    raise PWTimeout(f"Selection did not apply for '{text}'.")


def fake_save_fms(page, button, label):
    """DRY mode: looks like a Save click, but the button is NOT clicked."""
    button.scroll_into_view_if_needed()
    button.evaluate("e => { e.dataset.oldstyle = e.style.cssText; e.style.outline = '4px solid red'; e.style.boxShadow = '0 0 14px 4px red'; }")
    page.evaluate(
        """t => { const d = document.createElement('div'); d.id = '__dummy_banner'; d.textContent = t;
        d.style.cssText = 'position:fixed;top:0;left:0;right:0;z-index:2147483647;background:#d32f2f;color:#fff;font:bold 18px Arial;padding:10px;text-align:center;';
        document.body.appendChild(d); }""",
        f"DUMMY SAVE ({label}) - button NOT clicked, nothing was saved",
    )
    page.wait_for_timeout(1800)
    safe_screenshot(page, f"dummy_save_{label.replace(' ', '_')}.png")
    page.evaluate("() => { const b = document.getElementById('__dummy_banner'); if (b) b.remove(); }")
    button.evaluate("e => { e.style.cssText = e.dataset.oldstyle || ''; }")
    log(f"    [DUMMY] Save simulated only, nothing saved - {label}")


def popup_text_fms(page):
    """Text of an open notification popup, else None."""
    for sel in ("#popupMessage", ".modal.show .modal-body", ".modal.in .modal-body",
                ".modal-body:visible", "[role=dialog]:visible"):
        loc = page.locator(sel).first
        try:
            if loc.count() and loc.is_visible():
                t = loc.inner_text().strip()
                if t:
                    return t
        except Exception:
            pass
    return None


def read_popup_fms(page, timeout=LOADING_TIMEOUT):
    """Read the popup message (the Job id is in it) and close it for sure with its X."""
    message = None
    waited = 0
    while waited < timeout:
        message = popup_text_fms(page)
        if message:
            break
        page.wait_for_timeout(300)
        waited += 300
    if not message:
        raise PWTimeout("Notification popup did not appear.")

    close_selectors = [
        "#popupBox > div:nth-of-type(1) > span:nth-of-type(2)",   # as in repair_assign.py
        ".modal.show .btn-close", ".modal.in .btn-close",
        ".modal.show .close", ".modal.in .close",
        ".modal.show .modal-header button", ".modal.in .modal-header button",
        "[data-bs-dismiss='modal']:visible", "[data-dismiss='modal']:visible",
        "#popupBox span:visible", "#popupBox .close:visible", "#popupBox button:visible",
    ]
    for _ in range(2):
        for sel in close_selectors:
            btn = page.locator(sel).first
            if btn.count() == 0:
                continue
            try:
                btn.click(timeout=2500, force=True)
            except Exception:
                continue
            page.wait_for_timeout(700)
            if popup_text_fms(page) is None:
                log("    popup closed (X)")
                return message

        # Last resort: click the X in the right corner of the header ("Notification Job") by coordinates
        try:
            title = page.get_by_text("Notification Job").first
            header = title.locator("xpath=ancestor-or-self::*[contains(@class,'modal-header')][1]")
            if header.count() == 0:
                header = title.locator("xpath=..")
            box = header.bounding_box()
            if box:
                page.mouse.click(box["x"] + box["width"] - 30, box["y"] + box["height"] / 2)
                page.wait_for_timeout(700)
                if popup_text_fms(page) is None:
                    log("    popup closed (X, coordinates)")
                    return message
        except Exception:
            pass

        page.keyboard.press("Escape")
        page.wait_for_timeout(700)
        if popup_text_fms(page) is None:
            return message

    safe_screenshot(page, "error_popup_not_closed.png")
    log("    WARNING: the popup did not close (the message was read). See output/errors.")
    return message


def tick_hierarchy_fms(page):
    """Open the hierarchy and tick the MSED root node (removal.py logic)."""
    wait_idle_fms(page)

    # On the FMS_Job page the container id was '#consumerjobs' in the recording,
    # in removal.py it is '#electricaljobs'. Whichever exists is used.
    dropdown = page.locator(
        "#consumerjobs > div:nth-of-type(1) > div:nth-of-type(4) > div:nth-of-type(1), "
        "#electricaljobs > div:nth-of-type(1) > div:nth-of-type(4) > div:nth-of-type(1)"
    ).first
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
        raise PWTimeout("The MSED hierarchy dropdown did not open.")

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
        checkbox = item.locator(".jqx-checkbox:visible, input[type=checkbox]:visible").first
        if checkbox.count():
            checkbox.click()
        else:
            bounds = node.bounding_box()
            if not bounds:
                raise RuntimeError("Could not locate the MSED checkbox.")
            page.mouse.click(bounds["x"] - 14, bounds["y"] + bounds["height"] / 2)

    page.wait_for_timeout(500)
    safe_screenshot(page, "after_tick.png")
    log("    Hierarchy: MSED ticked")

    close_popups_fms(page)


def substation_ready_fms(page, timeout=8000):
    try:
        page.locator("#select2-ddlElecSubstation-container").wait_for(
            state="visible", timeout=timeout
        )
        return True
    except PWTimeout:
        return False


def ensure_substation_dropdown_fms(page):
    """After the GAA tick the Substation dropdown must appear. If not, retry with a real click."""
    if substation_ready_fms(page):
        return
    log("    Substation dropdown did not appear - ticking MSED again with a real mouse click")
    node = page.locator(".jqx-tree-item:visible", has_text="MSED").first
    if node.count() == 0:
        # the dropdown has probably closed, open it again
        page.locator(
            "#consumerjobs > div:nth-of-type(1) > div:nth-of-type(4) > div:nth-of-type(1), "
            "#electricaljobs > div:nth-of-type(1) > div:nth-of-type(4) > div:nth-of-type(1)"
        ).first.click()
        node.wait_for(state="visible", timeout=5000)
    # remove the API tick, then tick with a real click
    node.evaluate(
        """el => { const li = el.closest('li'); const tree = el.closest('.jqx-tree');
                   try { window.jQuery(tree).jqxTree('uncheckItem', li); } catch (e) {} }"""
    )
    page.wait_for_timeout(300)
    box = node.bounding_box()
    page.mouse.click(box["x"] - 14, box["y"] + box["height"] / 2)
    page.wait_for_timeout(500)
    close_popups_fms(page)
    if substation_ready_fms(page, 10000):
        return
    safe_screenshot(page, "error_substation_dropdown.png")
    ids = page.evaluate(
        "() => [...document.querySelectorAll('[id*=\"ubstation\"]')].map(e => e.tagName + '#' + e.id + ' visible=' + (e.offsetParent !== null))"
    )
    print("Substation-related elements:", ids)
    raise RuntimeError(
        "Substation dropdown not found. See output/errors and the element list above."
    )


def tick_feeders_fms(page):
    """Tick ALL feeders of the substation."""
    box = page.locator("#dropdownlistContentddlElecSSDevice")
    box.wait_for(state="visible", timeout=15_000)
    box.click()
    page.wait_for_timeout(800)
    n = 0
    for i in range(60):
        item = page.locator(f"#listitem{i}innerListBoxddlElecSSDevice")
        if item.count() == 0:
            break
        item.locator("xpath=./div/div/div").first.click()
        n += 1
        page.wait_for_timeout(250)
    if n == 0:
        safe_screenshot(page, "error_no_feeder.png")
        raise RuntimeError("No feeder found for this substation.")
    log(f"    Feeder: {n} ticked")
    close_popups_fms(page)


def fill_fms_form_fms(page, substation):
    page.goto(f"{BASE}/JobManagement/FMS_Job")
    page.wait_for_selector("#ddlElecservice")
    wait_loader_fms(page)
    page.select_option("#ddlElecservice", label=FMS_SERVICE)
    page.select_option("#ddlElecjob", label=FMS_JOB_TYPE)
    wait_loader_fms(page)

    tick_hierarchy_fms(page)
    ensure_substation_dropdown_fms(page)

    pick_substation_with_fallback(
        page, substation,
        lambda: select2_pick_fms(page, "#select2-ddlElecSubstation-container", substation),
    )
    wait_idle_fms(page)

    page.select_option("#ddlPT_Feeder", label=FMS_DEVICE_TYPE)
    wait_idle_fms(page)

    tick_feeders_fms(page)

    page.click("#btnviewSystemData")
    wait_idle_fms(page)


def normalize_meter_fms(value):
    return re.sub(r"[^A-Z0-9]", "", str(value or "").strip().upper())


def select_only_meter_row_fms(page, meter_serial):
    """Pick exactly one row of the exact meter in the grid (untick all others)."""
    wanted = normalize_meter_fms(meter_serial)
    rows = page.locator("tr")
    candidates = []
    for i in range(rows.count()):
        row = rows.nth(i)
        if row.locator(CB).count() and row.locator("td").count() > 0:
            cells = [normalize_meter_fms(t) for t in row.locator("td").all_inner_texts()]
            if wanted in cells:
                candidates.append(row)
    if len(candidates) != 1:
        visible = []
        for i in range(rows.count()):
            row = rows.nth(i)
            if row.locator(CB).count():
                visible.append(row.inner_text().strip().replace("\n", " | "))
        safe_screenshot(page, "error_meter_row.png")
        raise RuntimeError(
            f"Expected exactly one row for meter {meter_serial!r}, found {len(candidates)}. Rows: {visible[:8]}"
        )
    target_row = candidates[0]
    target_cb = target_row.locator(CB).first
    all_cbs = []
    for i in range(rows.count()):
        row = rows.nth(i)
        cb = row.locator(CB)
        if cb.count() and row.locator("td").count() > 0:
            all_cbs.append(cb.first)
    for cb in all_cbs:
        if cb.evaluate("el => el.checked"):
            cb.evaluate("el => el.click()")
    if not target_cb.evaluate("el => el.checked"):
        target_cb.evaluate("el => el.click()")
    selected = [i for i, cb in enumerate(all_cbs) if cb.evaluate("el => el.checked")]
    if len(selected) != 1:
        raise RuntimeError(f"Only meter {meter_serial} must be selected, got: {selected}")
    target_row.evaluate("e => { e.style.outline = '3px solid red'; }")
    print("Meter row ticked:", " | ".join(target_row.locator("td").all_inner_texts())[:200])
    safe_screenshot(page, "03_meter_ticked.png")


def save_btn_locator_fms(page):
    return page.locator(
        '#btnSaveSystemData:visible, input[value="Save"]:visible, button:has-text("Save"):visible'
    ).first


def create_job_fms(page, real):
    """Returns (job_id or None, message, status)."""
    btn = save_btn_locator_fms(page)
    start = page.locator("input:near(:text('Start date'))").first
    try:
        print("Start date field value:", repr(start.input_value()))
    except Exception:
        pass
    if not real:
        fake_save_fms(page, btn, "create job")
        return None, "DUMMY: Save not clicked", "dummy"
    btn.click()
    try:
        message = read_popup_fms(page)
    except PWTimeout:
        safe_screenshot(page, "error_save_confirmation_missing.png")
        raise SubmissionUnconfirmed(
            "Save was clicked but no confirmation appeared. Check ServeIT manually. Nothing was assigned."
        )
    print("Website message:", message)
    m = re.search(r"Job\s*id\s*[-:#]?\s*(\d+)", message, re.I)
    if m:
        return m.group(1), message, "created"
    if "already created" in message.lower():
        return None, message, "duplicate"
    return None, message, "unrecognized"


def open_multi_assign_fms(page):
    """Assign job > Unassigned job > FMS / DT FMS > View > Assign All."""
    page.goto(f"{BASE}/JobManagement/AssignJob", wait_until="domcontentloaded")
    wait_idle_fms(page)
    page.locator("#tabunassign").click()
    select2_pick_fms(page, "#select2-ddlservicename-container", FMS_SERVICE, search=False)
    page.locator("#ddljobtype").select_option(label=FMS_JOB_TYPE)
    page.locator("#btnview").click()
    wait_idle_fms(page)
    page.locator("#btnassignall").click()
    wait_idle_fms(page)
    page.wait_for_timeout(800)


def tick_row_by_cell_fms(page, cell_text):
    rows = (
        page.locator("tr:visible")
        .filter(has=page.locator(CB))
        .filter(has=page.locator("td").filter(has_text=exact(cell_text)))
    )
    if rows.count() == 0:
        return False
    cb = rows.first.locator(CB).first
    if not cb.evaluate("el => el.checked"):
        cb.evaluate("el => el.click()")
    rows.first.evaluate("e => { e.style.outline = '3px solid red'; }")
    log("    ticked: " + " ".join(rows.first.inner_text().split())[:110])
    return True


def only_this_job_fms(page, job_id):
    """Keep only the new job ticked, untick everything else, then confirm that exactly that one is ticked."""
    checked = page.evaluate(
        r"""(jobId) => {
            const CB = 'input[type="checkbox"][name="group1[]"]';
            const rows = [...document.querySelectorAll('tr')]
                .filter(r => r.offsetParent && r.querySelector(CB));
            const cells = r => [...r.querySelectorAll('td')].map(c => c.innerText.trim());
            rows.forEach(r => {
                const cb = r.querySelector(CB);
                const target = cells(r).includes(jobId);
                if (cb.checked !== target) cb.click();
            });
            return rows.filter(r => r.querySelector(CB).checked)
                       .map(r => cells(r).find(t => /^\d{4,7}$/.test(t)));
        }""",
        str(job_id),
    )
    if checked != [str(job_id)]:
        safe_screenshot(page, "error_not_only_this_job.png")
        raise RuntimeError(f"Only job {job_id} must be ticked, but ticked: {checked}. Nothing was assigned.")
    log(f"    confirmed: only job {job_id} is ticked")


def assign_job_fms(page, job_id, user, real):
    attempts = 3 if (real and job_id) else 1
    found = False
    for attempt in range(1, attempts + 1):
        open_multi_assign_fms(page)
        if not job_id:
            break
        if tick_row_by_cell_fms(page, job_id):
            found = True
            break
        if attempt < attempts:
            log(f"    job {job_id} is not in the list yet, retrying in 4s ...")
            page.wait_for_timeout(4000)
    if job_id and not found:
        safe_screenshot(page, "error_assign_no_match.png")
        raise RuntimeError(f"Job {job_id} was not found in the Unassigned list.")
    if job_id:
        only_this_job_fms(page, job_id)
    else:
        log("    DRY: no job was created, so no row is ticked")

    select2_pick_fms(page, "#divddlassignfusername .select2-selection", user)
    safe_screenshot(page, "assign_ready.png")

    pane = page.locator("#divddlassignfusername").locator(
        "xpath=ancestor::div[contains(@class,'tab-pane')][1]"
    )
    btn = pane.locator("input[value='Save']:visible, button:has-text('Save'):visible").first
    if btn.count() == 0:
        btn = page.locator("input[value='Save']:visible, button:has-text('Save'):visible").first
    if not real:
        fake_save_fms(page, btn, "assign job")
        return "DUMMY: Save not clicked"
    btn.click()
    try:
        return read_popup_fms(page, timeout=30_000)
    except PWTimeout:
        safe_screenshot(page, "error_assign_confirmation_missing.png")
        raise SubmissionUnconfirmed("Assign Save was clicked but no popup appeared. Check ServeIT.")


# =====================================================================================
# SUBSTATION FALLBACK - used ONLY when your script's own substation step finds no option
# =====================================================================================
LAST_SUBSTATION = ""                                        # the substation name that was actually used
GENERIC_WORDS = {"kv", "kva", "ss", "sub", "substation", "station", "gss", "the"}
OPTION_SEL = ".select2-results__option:not(.loading-results):not(.select2-results__message)"


def norm_key(s):
    """Ignore spaces / symbols / case: '33/11 KV ANTROLI' == '33/11KV Antroli'."""
    return re.sub(r"[^a-z0-9]", "", str(s or "").lower())


def name_words(text):
    return [w for w in re.findall(r"[A-Za-z]{3,}", text) if w.lower() not in GENERIC_WORDS]


def search_terms(text):
    """Search terms to try, whether the site searches from the start of the name or from anywhere in it."""
    t1 = re.sub(r"\s+", " ", re.sub(r"\s*/\s*", "/", text)).strip()
    t2 = re.sub(r"(?<=\d)\s+(?=KV)", "", t1, flags=re.I)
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
    return [t for t in texts if t.lower() != "select"]              # the "Select" placeholder is not a real option


def match_substation(text, raw):
    """(chosen, None) | (None, reason). Raises RuntimeError if more than one option matches."""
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
    # Fallback: drop the last 1, then the last 2 letters and check again. Only when exactly one option matches.
    for cut in (1, 2):
        short = key[:-cut]
        if len(short) < 8:                                          # a very short name risks a wrong match
            break
        hits = [r for r in raw if short in norm_key(r)]
        if len(hits) == 1:
            return hits[0], f"matched after dropping the last {cut} letter(s)"
        if len(hits) > 1:
            raise RuntimeError(f"Several substations match '{text}' (after dropping the last {cut} letter(s)): "
                               + " | ".join(hits[:6]) + " - send the full name")
    return None, "no match"


def pick_substation_fuzzy(page, text):
    """Read the whole substation list (no typing needed) and match it here; if the list is empty, try several
    search terms. Several matches or no match raises an error (never a wrong substation)."""
    container = page.locator("#select2-ddlElecSubstation-container")
    container.wait_for(state="visible", timeout=10_000)
    container.click()
    search = page.locator(".select2-search--dropdown .select2-search__field:visible").first
    search.wait_for(state="visible", timeout=5_000)
    page.wait_for_timeout(800)                                      # let the list load

    raw = read_all_options(page)
    chosen, _why = match_substation(text, raw) if raw else (None, "empty list")

    if chosen is None and not raw:                                  # the list appears only after typing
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
                                      "Check that the hierarchy is selected in ServeIT.")
        import difflib
        near = difflib.get_close_matches(norm_key(text), [norm_key(r) for r in raw], n=4, cutoff=0.5)
        near_names = [next(r for r in raw if norm_key(r) == k) for k in near]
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


def pick_substation_with_fallback(page, substation, original_pick):
    """Your script's own substation step first (type the name, pick the matching option). Only if that finds
    no option, the fuzzy matching above is tried."""
    global LAST_SUBSTATION
    LAST_SUBSTATION = substation
    try:
        original_pick()
    except PWTimeout:
        log("    typed search found no option - trying the fuzzy substation matching")
        page.keyboard.press("Escape")                               # close the dropdown the original step left open
        page.wait_for_timeout(500)
        LAST_SUBSTATION = pick_substation_fuzzy(page, substation)



def first_line(exc):
    """First line of an exception message (never fails, even when the message is empty)."""
    lines = str(exc).splitlines()
    return lines[0] if lines else type(exc).__name__


# =====================================================================================
# THE OBJECT THE BOT USES
# =====================================================================================
class ServeIT:
    """A logged-in ServeIT session for the bot. create_job() and assign_jobs() never raise an exception.
    dry_run=True: no browser is used at all (fake Job IDs). safe=True: everything runs except the Save clicks."""

    def __init__(self, page, password, dry_run=False, safe=False):
        global PASSWORD
        PASSWORD = password
        self.page, self.password, self.dry_run, self.safe = page, password, dry_run, safe
        if page is not None:                                        # your scripts accept every browser dialog
            page.on("dialog", lambda d: (log(f"  [dialog] {d.message}"), d.accept()))

    def create_job(self, kind, substation, meter):
        if self.dry_run:
            return {"status": "created", "job_id": "DRYRUN-" + datetime.now().strftime("%H%M%S"),
                    "message": "dry run", "substation": substation}
        page, real = self.page, not self.safe
        cfg = JOB_TYPES[kind]
        try:
            if kind == "breakdown":
                goto_logged_in(page, f"{BASE}/JobManagement/FMS_Job", self.password)
                fill_fms_form_fms(page, substation)
                select_only_meter_row_fms(page, meter)
                job_id, message, status = create_job_fms(page, real)
            else:
                goto_logged_in(page, f"{BASE}/JobManagement/CreateJob", self.password)
                open_create_job_form_rr(page, cfg["service"], cfg["job_type"])
                job_id, message, status = create_one_job_rr(page, substation, meter, real)
            return {"status": status, "job_id": job_id or "", "message": message,
                    "substation": LAST_SUBSTATION or substation}
        except SubmissionUnconfirmed as exc:
            safe_screenshot(page, f"error_submission_{meter}.png")
            return {"status": "unconfirmed", "job_id": "", "message": str(exc), "substation": substation}
        except Exception as exc:                                    # noqa: BLE001
            safe_screenshot(page, f"error_{meter}.png")
            return {"status": "error", "job_id": "", "substation": substation,
                    "message": f"{type(exc).__name__}: {first_line(exc)}"}

    def assign_jobs(self, kind, job_ids, user_name):
        if self.dry_run:
            return {"status": "assigned", "assigned_ids": list(job_ids), "missing": [], "user": user_name,
                    "message": "dry run"}
        page, real = self.page, not self.safe
        cfg = JOB_TYPES[kind]
        job_ids = list(job_ids)
        try:
            goto_logged_in(page, f"{BASE}/JobManagement/AssignJob", self.password)
            if kind == "breakdown":
                messages, assigned = [], []
                for jid in (job_ids or [None]):                     # your script assigns one job at a time
                    try:
                        msg = assign_job_fms(page, jid, user_name, real)
                        messages.append(f"{jid or 'demo'}: {msg}")
                        if jid and re.search(r"success", msg or "", re.I):
                            assigned.append(jid)
                    except SubmissionUnconfirmed as exc:
                        messages.append(f"{jid}: unconfirmed - {exc}")
                    except Exception as exc:                        # noqa: BLE001
                        safe_screenshot(page, f"error_assign_{jid}.png")
                        messages.append(f"{jid}: {type(exc).__name__}: {first_line(exc)}")
                message, missing = " | ".join(messages), [j for j in job_ids if j not in assigned]
            else:
                message, missing = assign_jobs_rr(page, cfg["service"], cfg["job_type"], job_ids, user_name, real)
                assigned = [j for j in job_ids if j not in missing] if re.search(r"success", message or "", re.I) else []
        except SubmissionUnconfirmed as exc:
            return {"status": "unconfirmed", "assigned_ids": [], "missing": job_ids, "user": user_name,
                    "message": str(exc)}
        except Exception as exc:                                    # noqa: BLE001
            safe_screenshot(page, "error_assign.png")
            return {"status": "error", "assigned_ids": [], "missing": job_ids, "user": user_name,
                    "message": f"{type(exc).__name__}: {first_line(exc)}"}

        if not real:
            return {"status": "dummy", "assigned_ids": [], "missing": missing, "user": user_name,
                    "message": "SAFE MODE: assign Save not clicked"}
        if assigned:
            if missing:
                message += f"  (not found in the Unassigned list: {', '.join(missing)})"
            return {"status": "assigned", "assigned_ids": assigned, "missing": missing, "user": user_name,
                    "message": message}
        return {"status": "unconfirmed", "assigned_ids": [], "missing": missing, "user": user_name, "message": message}
