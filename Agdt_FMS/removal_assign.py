"""
ServeIT: Create Job (Burnt Meter Removal) + Assign Job  - terminal input version
Built on the same working pattern as removal.py (tick_hierarchy, select2_pick,
exact-row meter selection, #btnSaveSystemData + #popupMessage Job ID).

Install:
    python -m pip install playwright openpyxl
    python -m playwright install chromium

Run:
    python removal_assign.py              # REAL MODE (default): Save buttons are really clicked
    python removal_assign.py --safe       # SAFE MODE: Save is only simulated, never clicked
    python removal_assign.py --yes        # do not ask "Proceed?" for each line

Type one line in the terminal, for example:
    removal 33 KV TONDGAON X2065302, X2065303 to 129Akash1

Login id: FFS_USER (default 138VIKASK).  Password: FFS_PASS or asked (hidden).
"""

import argparse
import getpass
import os
import re
import sys
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from playwright.sync_api import sync_playwright, TimeoutError as PWTimeout


# ------------------------- CONFIGURATION -------------------------

BASE = "https://ffsaws.fieldservices.online:1070"

USERNAME = os.environ.get("FFS_USER", "RoshanT")
PASSWORD = os.environ.get("FFS_PASS")

# first word typed in the terminal -> (service, job type)
JOB_MAP = {
    "removal": ("Meter Replacement", "Burnt Meter Removal"),
    "remove": ("Meter Replacement", "Burnt Meter Removal"),
    "burnt": ("Meter Replacement", "Burnt Meter Removal"),
}
DEVICE_TYPE = "Distribution Transformer"

RESULT_FILE = "result.xlsx"
HEADLESS = False
SLOW_MO = 100
LOADING_TIMEOUT = 90_000
SELECT_TIMEOUT = 15_000

OUTPUT_DIR = Path(__file__).resolve().parent
SHOT_DIR = OUTPUT_DIR / "run_logs"
SHOT_DIR.mkdir(exist_ok=True)


class SubmissionUnconfirmed(Exception):
    """Save was clicked but no confirmation popup appeared."""


# ------------------------- GENERAL HELPERS -------------------------

def log(msg):
    print(f"[{datetime.now():%H:%M:%S}] {msg}", flush=True)


def norm(s):
    return re.sub(r"\s+", " ", str(s or "")).strip().upper()


def output_path(filename):
    return OUTPUT_DIR / filename


def safe_screenshot(page, name):
    try:
        path = SHOT_DIR / f"{datetime.now():%H%M%S}_{name}"
        page.screenshot(path=str(path), full_page=True, timeout=15_000)
        print(f"Screenshot saved: {path}")
        return str(path)
    except Exception as exc:
        print(f"WARNING: Could not save screenshot {name}: {exc}")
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


def close_popups(page):
    """Close any open dropdown/tree the same way removal.py does."""
    page.keyboard.press("Escape")
    page.locator("body").click(position={"x": 5, "y": 400})
    wait_idle(page)


def select2_pick(page, container_css, search_text=None, option_text=None):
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


# ------------------------- INPUT PARSING -------------------------

def parse_line(line):
    """'removal 33 KV TONDGAON X2065302, X2065303 to 129Akash1' -> job word, substation, serials, user"""
    m = re.match(r"^\s*(\w+)\s+(.+)\s+to\s+(\S+)\s*$", line, re.I)
    if not m:
        raise ValueError("Format: removal <substation> <serial1, serial2 ...> to <username>\n"
                         "Example: removal 33 KV TONDGAON X2065302, X2065303 to 129Akash1")
    job_word, middle, user = m.group(1).lower(), m.group(2), m.group(3)
    if job_word not in JOB_MAP:
        raise ValueError(f"Unknown job word '{job_word}'. Known: {', '.join(sorted(JOB_MAP))}")
    serials = re.findall(r"\b[A-Za-z]{1,3}\d{5,}\b", middle)
    if not serials:
        raise ValueError("No meter serial number found (e.g. X2065302).")
    substation = middle
    for s in serials:
        substation = re.sub(rf"\b{re.escape(s)}\b", " ", substation)
    substation = re.sub(r"[,\s]+", " ", substation).strip()
    if not substation:
        raise ValueError("Substation name missing.")
    return job_word, substation, [s.upper() for s in dict.fromkeys(serials)], user


# ------------------------- LOGIN / FORM SETUP -------------------------

def login(page, dialogs):
    dialogs.clear()
    page.goto(f"{BASE}/Login", wait_until="domcontentloaded")
    page.locator("#txtUsername").fill(USERNAME)
    page.locator("#txtPassword").fill(PASSWORD)
    page.locator("form button:has-text('Login')").click()
    try:
        page.wait_for_url(re.compile(r".*/Index"), timeout=30_000)
    except PWTimeout:
        safe_screenshot(page, "login_failed.png")
        raise RuntimeError(f"Login failed: {dialogs[-1] if dialogs else 'did not reach /Index'}")
    print("Login successful.")


def tick_hierarchy(page):
    """Open the hierarchy and tick the MSED root node (same logic as removal.py)."""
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

    close_popups(page)


def open_create_job_form(page, service, job_type):
    page.goto(f"{BASE}/JobManagement/CreateJob", wait_until="domcontentloaded")
    page.locator("#tabelectricaljobs").click()
    select2_pick(page, "#select2-ddlElecservice-container", option_text=service)
    page.locator("#ddlElecjob").select_option(label=job_type)
    tick_hierarchy(page)


def checked_feeder_labels(page):
    """Feeders currently ticked, read from the dropdown box text (e.g. '11 KV SOYGAON,JARANDI')."""
    text = page.locator("#dropdownlistContentddlElecSSDevice").inner_text()
    return [norm(x) for x in text.split(",") if x.strip() and norm(x) != "SELECT"]


def tick_feeders(page):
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
        if norm(label) in checked_feeder_labels(page):  # already ticked -> do not click (would untick)
            continue
        item.locator("xpath=./div/div/div").first.click()
        page.wait_for_timeout(400)

    if not labels:
        safe_screenshot(page, "error_no_feeder.png")
        raise RuntimeError("No feeder found for this substation.")

    got = checked_feeder_labels(page)
    if len(got) != len(labels):
        safe_screenshot(page, "error_feeder_not_all_ticked.png")
        raise RuntimeError(f"Feeders in list: {labels}, ticked: {got}. Not all feeders are ticked.")
    log(f"    Feeder: all {len(labels)} ticked -> {', '.join(labels)}")
    close_popups(page)


# ------------------------- DEVICE CHECKBOX HANDLING (from removal.py) -------------------------

def normalize_meter(value):
    return re.sub(r"[^A-Z0-9]", "", str(value or "").strip().upper())


def select_only_meter_row(page, meter_serial):
    """Find the exact meter serial in the device grid and select only that row."""
    wanted = normalize_meter(meter_serial)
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
    if wanted not in normalize_meter(target_row.inner_text()):
        raise RuntimeError(f"Selected row does not match meter {meter_serial}.")


# ------------------------- SAVE (real or simulated) -------------------------

def fake_save(page, button, label):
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


def read_popup(page, timeout=LOADING_TIMEOUT):
    """Wait for the website's confirmation popup, read it, close it."""
    popup = page.locator("#popupMessage")
    popup.wait_for(state="visible", timeout=timeout)
    message = popup.inner_text().strip()
    page.locator("#popupBox > div:nth-of-type(1) > span:nth-of-type(2)").click()
    popup.wait_for(state="hidden", timeout=10_000)
    return message


# ------------------------- CREATE ONE JOB -------------------------

def create_one_job(page, substation, meter_serial, real_save):
    """Returns (job_id or None, message, status)."""
    select2_pick(page, "#select2-ddlElecSubstation-container", search_text=substation)
    wait_idle(page)

    page.locator("#ddlPT_Feeder").select_option(label=DEVICE_TYPE)
    wait_idle(page)
    tick_feeders(page)

    page.locator("#btnviewSystemData").click()
    wait_idle(page)

    print(f"    Searching grid for meter: {meter_serial}")
    select_only_meter_row(page, meter_serial)
    print(f"    Selected exact meter: {meter_serial}")

    save_btn = page.locator("#btnSaveSystemData")
    if not real_save:
        fake_save(page, save_btn, "create job")
        return None, "DUMMY: Save not clicked", "dummy"

    save_btn.click()
    try:
        message = read_popup(page)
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


# ------------------------- ASSIGN JOB -------------------------

def tick_row_by_cell(page, cell_text):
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


def assign_jobs(page, service, job_type, job_ids, user, real_save):
    """Assign job > Unassigned job > View > Assign All > tick the new jobs > user > Save."""
    attempts = 3 if real_save else 1
    missing = list(job_ids)

    for attempt in range(1, attempts + 1):
        page.goto(f"{BASE}/JobManagement/AssignJob", wait_until="domcontentloaded")
        wait_idle(page)
        page.locator("#tabunassign").click()
        select2_pick(page, "#select2-ddlservicename-container", option_text=service)
        page.locator("#ddljobtype").select_option(label=job_type)
        page.locator("#btnview").click()
        wait_idle(page)
        page.locator("#btnassignall").click()
        wait_idle(page)
        page.wait_for_timeout(800)

        missing = [j for j in job_ids if not tick_row_by_cell(page, j)]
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

    select2_pick(page, "#divddlassignfusername .select2-selection", search_text=user)
    safe_screenshot(page, "assign_ready.png")

    pane = page.locator("#divddlassignfusername").locator(
        "xpath=ancestor::div[contains(@class,'tab-pane')][1]"
    )
    save_btn = pane.locator("input[value='Save']:visible, button:has-text('Save'):visible").first
    if save_btn.count() == 0:
        save_btn = page.locator("input[value='Save']:visible, button:has-text('Save'):visible").first

    if not real_save:
        fake_save(page, save_btn, "assign job")
        return "DUMMY: Save not clicked", missing

    save_btn.click()
    try:
        message = read_popup(page, timeout=30_000)
    except PWTimeout:
        safe_screenshot(page, "error_assign_confirmation_missing.png")
        raise SubmissionUnconfirmed("Assign Save was clicked but no confirmation popup was read. Check the website.")
    return message, missing


# ------------------------- RESULT EXCEL -------------------------

def append_results(rows):
    path = output_path(RESULT_FILE)
    if path.exists():
        wb = load_workbook(path)
        ws = wb.active
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = "Result"
        ws.append(["Time", "Input", "Substation", "Meter serial", "Status", "Job id", "Remark"])
    for r in rows:
        ws.append(list(r))
    try:
        wb.save(path)
    except PermissionError:
        alt = path.with_name(f"{path.stem}_new{path.suffix}")
        wb.save(alt)
        print(f"WARNING: {path.name} is open in Excel. Saved to {alt.name} instead.")


# ------------------------- MAIN -------------------------

def main():
    global PASSWORD
    ap = argparse.ArgumentParser()
    ap.add_argument("--safe", action="store_true", help="simulate Save only (default: Save is really clicked)")
    ap.add_argument("--yes", action="store_true", help="do not ask for confirmation")
    args = ap.parse_args()
    args.real_save = not args.safe

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=HEADLESS, slow_mo=SLOW_MO)
        context = browser.new_context(ignore_https_errors=True, viewport={"width": 1530, "height": 950})
        page = context.new_page()
        page.set_default_timeout(20_000)
        dialogs = []
        page.on("dialog", lambda d: (dialogs.append(d.message), log(f"  [dialog] {d.message}"), d.accept()))

        for attempt in range(3):
            if not PASSWORD:
                PASSWORD = getpass.getpass(f"Password for {USERNAME}: ").strip()
            log(f"Logging in as {USERNAME} (password length {len(PASSWORD)}) ...")
            try:
                login(page, dialogs)
                break
            except RuntimeError as e:
                log(str(e))
                PASSWORD = None
                if attempt == 2:
                    log("3 failed logins - stopping so the account does not get locked.")
                    browser.close()
                    sys.exit(1)

        if args.real_save:
            print("\n*** REAL SAVE MODE: Save buttons WILL be clicked ***")
        else:
            print("\n*** SAFE MODE: Save is only simulated, nothing will be saved ***")
        print("\nExample: removal 33 KV TONDGAON X2065302, X2065303 to 129Akash1")
        print("Press Enter on an empty line to quit.\n")

        while True:
            line = input("Input > ").strip()
            if not line:
                break
            try:
                job_word, substation, serials, assignee = parse_line(line)
            except ValueError as e:
                print(f"  {e}\n")
                continue
            service, job_type = JOB_MAP[job_word]
            print(f"\n  Service    : {service}\n  Job type   : {job_type}\n  Substation : {substation}"
                  f"\n  Meters     : {', '.join(serials)}\n  Assign to  : {assignee}\n")
            if not args.yes and input("  Proceed? [Y/n] ").strip().lower() in ("n", "no"):
                continue

            now = datetime.now().isoformat(timespec="seconds")
            results, job_ids = [], []

            # ---- STEP 1: one job per meter (same as removal.py: one exact meter per Save) ----
            log("STEP 1: Create job")
            for meter in serials:
                print(f"\n  Meter {meter}")
                try:
                    open_create_job_form(page, service, job_type)
                    job_id, message, status = create_one_job(page, substation, meter, args.real_save)
                    if status == "created":
                        print(f"    CREATED - Job ID: {job_id}")
                        job_ids.append(job_id)
                    elif status == "duplicate":
                        print(f"    DUPLICATE - {message}")
                    elif status == "dummy":
                        pass
                    else:
                        print(f"    ERROR - Unrecognized website response: {message}")
                    results.append((now, line, substation, meter, status, job_id or "", message))
                except SubmissionUnconfirmed as exc:
                    print(f"    VERIFY MANUALLY: {exc}")
                    results.append((now, line, substation, meter, "verify manually", "", str(exc)))
                except Exception as exc:
                    print(f"    ERROR - {type(exc).__name__}: {exc}")
                    safe_screenshot(page, f"error_{meter}.png")
                    results.append((now, line, substation, meter, "error", "", f"{type(exc).__name__}: {exc}"))

            # ---- STEP 2: assign ----
            if args.real_save and not job_ids:
                log("STEP 2 skipped: no new Job ID was created (see Step 1 messages).")
            else:
                log("STEP 2: Assign job")
                try:
                    message, missing = assign_jobs(page, service, job_type, job_ids, assignee, args.real_save)
                    print(f"    Assign result: {message}")
                    if missing:
                        print(f"    WARNING: not found in Unassigned list: {', '.join(missing)}")
                    results.append((now, line, substation, ", ".join(serials), "assign", ", ".join(job_ids), message))
                except Exception as exc:
                    print(f"    ERROR - {type(exc).__name__}: {exc}")
                    safe_screenshot(page, "error_assign.png")
                    results.append((now, line, substation, ", ".join(serials), "assign error", ", ".join(job_ids),
                                    f"{type(exc).__name__}: {exc}"))

            append_results(results)
            log(f"Done. Log: {output_path(RESULT_FILE)}\n")

        context.close()
        browser.close()


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        sys.exit(0)
