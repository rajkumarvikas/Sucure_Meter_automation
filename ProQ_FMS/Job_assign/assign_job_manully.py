"""
ServeIT (MSEDCL ProQ_1500_FMS) - Bulk "Assign Job" automation

What it does
------------
1. Logs in.
2. Asks you:  (a) which task type (service name + job type)
              (b) which user name to assign the jobs to
              (c) the Excel file with job IDs (default: job_id.xlsx, column "Job id")
3. Opens Assign job > Unassigned job, selects the service/job type, clicks View.
4. Clicks "Assign All", ticks ONLY the jobs listed in the Excel file on the
   Multiple Assignment tab, picks the user, shows you the matched/missing
   counts and asks for confirmation, then Save.
5. Writes an Excel result file (assign_result_<date_time>.xlsx) showing which
   job ID was assigned to which user.

Setup (one time)
----------------
    pip install playwright openpyxl
    playwright install chromium

Run
---
    python assign_job.py

Optional environment variables (to skip the prompts for login):
    PROQ_USER   (default: proqfms)
    PROQ_PASS   (if not set, the script asks for it without echoing)
"""

import getpass
import os
import re
import sys
import time
from datetime import datetime
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from playwright.sync_api import TimeoutError as PWTimeout
from playwright.sync_api import sync_playwright

BASE = "https://ffsaws.fieldservices.online:1070"
LOGIN_URL = f"{BASE}/Login"
ASSIGN_URL = f"{BASE}/JobManagement/AssignJob"

SERVICES = ["Meter Installation", "Meter Removal", "Breakdown", "Meter Replacement"]

SHOT_DIR = Path("assign_screenshots")
SHOT_DIR.mkdir(exist_ok=True)


# ----------------------------------------------------------------- helpers
def log(msg):
    print(f"[{datetime.now():%H:%M:%S}] {msg}", flush=True)


def shot(page, name):
    path = SHOT_DIR / f"{datetime.now():%Y%m%d_%H%M%S}_{name}.png"
    try:
        page.screenshot(path=str(path), full_page=False)
    except Exception:
        pass
    return path


def ask_choice(title, options):
    print(f"\n{title}")
    for i, o in enumerate(options, 1):
        print(f"  {i}. {o}")
    while True:
        raw = input("Enter number: ").strip()
        if raw.isdigit() and 1 <= int(raw) <= len(options):
            return options[int(raw) - 1]
        print("Invalid choice, try again.")


def ask_nonempty(prompt):
    while True:
        v = input(prompt).strip()
        if v:
            return v
        print("This cannot be empty.")


def yes(prompt):
    return input(prompt + " [y/n]: ").strip().lower() in ("y", "yes")


# ----------------------------------------------------------------- steps
def login(page, username, password):
    log("Logging in...")
    page.goto(LOGIN_URL, wait_until="domcontentloaded")
    page.fill("#txtUsername", username)
    page.fill("#txtPassword", password)
    page.press("#txtPassword", "Enter")
    try:
        page.wait_for_url("**/Index*", timeout=20000)
    except PWTimeout:
        shot(page, "login_failed")
        raise RuntimeError("Login failed (did not reach the Index page). Check username/password.")
    log("Login OK.")


def open_unassigned_tab(page):
    page.goto(ASSIGN_URL, wait_until="domcontentloaded")
    page.click("#tabunassign")
    page.wait_for_selector("#select2-ddlservicename-container", state="visible")


def select_service(page, service):
    """Service name is a select2 dropdown."""
    page.click("#select2-ddlservicename-container")
    option = page.locator(".select2-results__option", has_text=service).first
    option.wait_for(state="visible", timeout=10000)
    option.click()
    # wait for job types to load
    page.wait_for_function(
        "document.querySelectorAll('#ddljobtype option').length > 1", timeout=15000
    )


def get_job_types(page):
    opts = page.locator("#ddljobtype option").all_inner_texts()
    return [o.strip() for o in opts if o.strip() and o.strip().lower() != "select"]


def view_jobs(page):
    """Click View (with a JS-click fallback) and wait for the Assign All button."""
    page.keyboard.press("Escape")  # make sure no dropdown is covering the button
    btn = page.locator("#btnview")
    btn.wait_for(state="visible", timeout=10000)
    for attempt in range(3):
        try:
            if attempt == 0:
                btn.click(timeout=5000)
            elif attempt == 1:
                btn.click(force=True, timeout=5000)
            else:
                page.evaluate("document.getElementById('btnview').click()")
        except Exception as e:
            log(f"View click attempt {attempt + 1} failed: {e}")
            continue
        try:
            page.wait_for_selector("#btnassignall", state="visible", timeout=15000)
            return True
        except PWTimeout:
            log(f"View clicked (attempt {attempt + 1}) but no jobs appeared yet...")
    return False


def load_job_ids(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb.worksheets[0]
    ids = []
    for row in ws.iter_rows(min_row=2, max_col=1, values_only=True):
        v = row[0]
        if v is None:
            continue
        v = str(v).strip()
        if v.endswith(".0"):
            v = v[:-2]
        if v:
            ids.append(v)
    return list(dict.fromkeys(ids))  # unique, keep order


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


def select_rows(page, job_ids):
    """Tick only the listed job IDs. Returns (matched_ids, missing_ids, total_rows)."""
    page.locator('input[name="group1[]"]:visible').first.wait_for(state="visible", timeout=15000)
    res = page.evaluate(JS_SELECT, job_ids)
    matched = [j for j in job_ids if j in set(res["found"])]
    missing = [j for j in job_ids if j not in set(res["found"])]
    return matched, missing, res["total"]


def pick_user(page, user_name):
    """Pick the user in the select2 box on the Multiple Assignment tab."""
    page.click("#divddlassignfusername .select2-selection")
    search = page.locator(".select2-search__field").last
    search.wait_for(state="visible", timeout=10000)
    search.fill(user_name)
    page.wait_for_timeout(800)  # let the list filter

    options = page.locator(".select2-results__option:not(.select2-results__message)")
    n = options.count()
    if n == 0:
        shot(page, "user_not_found")
        raise RuntimeError(f"User '{user_name}' not found in the dropdown.")

    texts = [options.nth(i).inner_text().strip() for i in range(n)]
    exact = [i for i, t in enumerate(texts) if t.lower() == user_name.lower()]
    if exact:
        idx = exact[0]
    elif n == 1:
        idx = 0
    else:
        print(f"\nMultiple users match '{user_name}':")
        for i, t in enumerate(texts, 1):
            print(f"  {i}. {t}")
        while True:
            raw = input("Pick the correct user number: ").strip()
            if raw.isdigit() and 1 <= int(raw) <= n:
                idx = int(raw) - 1
                break
    chosen = texts[idx]
    options.nth(idx).click()
    log(f"User selected: {chosen}")
    return chosen


def save_and_report(page):
    page.click("#btnsaveassigndata")
    msg = ""
    try:
        page.wait_for_selector("#popupBox", state="visible", timeout=30000)
        time.sleep(1)
        msg = page.locator("#popupBox").inner_text().replace("\n", " ").strip()
    except PWTimeout:
        pass
    shot(page, "after_save")
    # close the popup
    try:
        page.click("#popupBox > div:nth-of-type(1) > span:nth-of-type(2)", timeout=5000)
    except Exception:
        pass
    return msg


# ----------------------------------------------------------------- main
JS_CHECKED_ROWS = """
() => {
  const out = [];
  const boxes = Array.from(document.querySelectorAll('input[name="group1[]"]'))
                     .filter(b => b.offsetParent !== null && b.checked);
  for (const cb of boxes) {
    const tr = cb.closest('tr');
    const table = cb.closest('table');
    const heads = Array.from(table.querySelectorAll('thead th, tr th')).map(h => h.innerText.trim());
    const cells = Array.from(tr.querySelectorAll('td')).map(c => c.innerText.trim());
    const row = {};
    cells.forEach((v, i) => { if (heads[i]) row[heads[i]] = v; });
    out.push(row);
  }
  return out;
}
"""


def write_result_excel(rows, missing, chosen_user, service, job_type, msg, saved):
    """rows = dicts of the selected rows read from the screen before Save."""
    user_id, _, user_name = chosen_user.partition(" - ")
    bad = re.search(r"\b(error|fail(ed|ure)?|unable|invalid|not)\b", msg or "", re.I)
    if not saved:
        status = "Not saved"
    elif bad:
        status = "Check - server message looks like an error"
    elif msg:
        status = "Assigned"
    else:
        status = "Assigned (no confirmation message captured)"

    when = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Assignment Result"
    headers = ["Job Id", "User ID", "User Name", "Service", "Job Type",
               "GAA Name", "Created On", "Status", "Server Message", "Date Time"]
    ws.append(headers)

    for r in rows:
        ws.append([
            r.get("Job Id", ""), user_id.strip(), user_name.strip(),
            r.get("Service Name", service), r.get("Job Type", job_type),
            r.get("GAA Name", ""), r.get("Created On", ""),
            status, msg, when,
        ])
    for j in missing:
        ws.append([j, user_id.strip(), user_name.strip(), service, job_type,
                   "", "", "Not found on screen - not assigned", "", when])

    head_fill = PatternFill("solid", fgColor="5B7F9B")
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = head_fill
        c.alignment = Alignment(vertical="center")
    for i, h in enumerate(headers, 1):
        longest = max(len(str(ws.cell(row=r, column=i).value or "")) for r in range(1, ws.max_row + 1))
        ws.column_dimensions[get_column_letter(i)].width = min(max(longest + 2, 10), 60)
    ws.freeze_panes = "A2"

    path = Path(f"assign_result_{datetime.now():%Y%m%d_%H%M%S}.xlsx")
    wb.save(path)
    return path.resolve()


def run_once(page):
    # ---- questions (all asked first, so the browser never waits on you) ----
    service = ask_choice("Which service (task type)?", SERVICES)
    user_name = ask_nonempty("\nUser name to assign jobs to (e.g. 138VikramB): ")

    while True:
        xl = input("Excel file with job IDs [job_id.xlsx]: ").strip().strip('"') or "job_id.xlsx"
        if not Path(xl).exists():
            print(f"File not found: {xl}  (check the name, it must end with .xlsx)")
            continue
        job_ids = load_job_ids(xl)
        if not job_ids:
            print("No job IDs found in the first column of the first sheet.")
            continue
        break
    log(f"{len(job_ids)} job ID(s) loaded from {xl}")

    # ---- browser steps ----
    open_unassigned_tab(page)
    select_service(page, service)

    job_types = get_job_types(page)
    if not job_types:
        print("No job types available for this service.")
        return
    job_type = job_types[0] if len(job_types) == 1 else ask_choice("Which job type?", job_types)
    if len(job_types) == 1:
        log(f"Only one job type available: {job_type}")
    page.select_option("#ddljobtype", label=job_type)
    page.wait_for_timeout(500)
    shown = page.locator("#ddljobtype option:checked").inner_text().strip()
    if shown != job_type:
        raise RuntimeError(f"Job type not selected (page shows '{shown}').")
    log(f"Job type selected: {job_type}")

    # ---- act ----
    log(f"Viewing unassigned jobs: {service} / {job_type}")
    if not view_jobs(page):
        shot(page, "no_jobs")
        print("No unassigned jobs found for this selection.")
        return

    page.click("#btnassignall")
    matched, missing, total_rows = select_rows(page, job_ids)
    log(f"Selected {len(matched)} of {len(job_ids)} job IDs from Excel ({total_rows} rows on screen)")
    if missing:
        print(f"\nNot found on screen ({len(missing)}): {', '.join(missing)}")
        print("(They may already be assigned, or belong to another job type.)")
    if not matched:
        shot(page, "nothing_selected")
        print("None of the job IDs matched. Nothing to assign.")
        return

    chosen = pick_user(page, user_name)
    selected_rows = page.evaluate(JS_CHECKED_ROWS)
    shot(page, "ready_to_save")

    if not yes(f"\nAssign {len(matched)} job(s) [{service} / {job_type}] to '{chosen}'?"):
        print("Cancelled. Nothing was saved.")
        return

    msg = save_and_report(page)
    print(f"\nServer message: {msg or '(no popup text captured - check the screenshot)'}")

    out = write_result_excel(selected_rows, missing, chosen, service, job_type, msg, saved=True)
    log(f"Result Excel saved: {out}")


def main():
    username = os.environ.get("PROQ_USER", "proqfms")
    password = os.environ.get("PROQ_PASS") or getpass.getpass("Login password: ")

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=False, args=["--start-maximized"])
        context = browser.new_context(ignore_https_errors=True, no_viewport=True)
        page = context.new_page()
        page.set_default_timeout(20000)

        try:
            login(page, username, password)
            while True:
                try:
                    run_once(page)
                except Exception as e:
                    log(f"ERROR: {e}")
                    shot(page, "error")
                if not yes("\nAssign another batch?"):
                    break
        finally:
            input("\nPress Enter to close the browser...")
            browser.close()


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        sys.exit(1)
