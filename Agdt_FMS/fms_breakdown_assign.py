"""
ServeIT (ffsaws.fieldservices.online:1070) - DT FMS job banao + user ko assign karo.

Input:
    breakdown 33 KV MAHAGAON X2073338 to 129Harsh12

Default = REAL (dono Save sach me click hote hain).
Jo job is run me banegi (ID website ke popup se), SIRF wahi diye gaye user ko assign hoti hai.
    python fms_breakdown_assign.py "breakdown 33 KV MAHAGAON X2073338 to 129Harsh12"
    python fms_breakdown_assign.py --dry "..."      # Save sirf dikhava, click nahi

Login: FFS_USER (default RoshanT), password: FFS_PASS ya poochta hai.
"""
import argparse
import getpass
import os
import re
import sys
from datetime import datetime
from pathlib import Path

from playwright.sync_api import sync_playwright, TimeoutError as PWTimeout

BASE = "https://ffsaws.fieldservices.online:1070"
USERNAME = os.environ.get("FFS_USER", "RoshanT")
PASSWORD = os.environ.get("FFS_PASS")
SERVICE = "FMS"
JOB_TYPE = "DT FMS"
DEVICE_TYPE = "DT"
SLOW_MO = 150
LOADING_TIMEOUT = 90_000

SHOTS = Path(__file__).resolve().parent / "shots"
SHOTS.mkdir(exist_ok=True)

INPUT_RE = re.compile(r"^\s*(breakdown)\s+(.+?)\s+([A-Za-z]+\d+)\s+to\s+(\S+)\s*$", re.I)


class SubmissionUnconfirmed(Exception):
    """Save click hua par website ka confirmation popup nahi aaya."""


# ------------------------- helpers -------------------------
def log(msg):
    print(f"[{datetime.now():%H:%M:%S}] {msg}", flush=True)


def norm(s):
    return re.sub(r"\s+", " ", str(s or "")).strip().upper()


def exact(text):
    return re.compile(rf"^\s*{re.escape(text)}\s*$")


def safe_screenshot(page, name):
    try:
        path = SHOTS / f"{datetime.now():%H%M%S}_{name}"
        page.screenshot(path=str(path), full_page=True, timeout=15_000)
        print(f"Screenshot saved: {path}")
    except Exception as exc:
        print(f"WARNING: screenshot {name} nahi bana: {exc}")


shot = safe_screenshot


def wait_loader(page, timeout=60000):
    try:
        page.locator("text=Loading. Please wait.").first.wait_for(state="hidden", timeout=timeout)
    except PWTimeout:
        pass
    page.wait_for_load_state("networkidle")


def wait_idle(page):
    """Jab tak '.loading' overlays gayab na ho jaye."""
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
    wait_loader(page)


def close_popups(page):
    try:
        page.keyboard.press("Escape")
        page.mouse.click(5, 400)
    except Exception:
        pass
    page.wait_for_timeout(300)


def select2_pick(page, container_css, text, search=True):
    """Select2 dropdown: (search karke) option chuno aur check karo ki lag gaya."""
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
        raise PWTimeout(f"Select2 me '{text}' ka option nahi mila.")
    page.wait_for_timeout(400)
    texts = [t.strip() for t in options.all_inner_texts()]
    want = norm(text)
    idx = next((i for i, t in enumerate(texts) if norm(t) == want), None)
    if idx is None:  # user list: "129Harsh12 - Name" -> exact id wala chuno, 129Harsh123 nahi
        idx = next((i for i, t in enumerate(texts) if norm(t).startswith(want + " -")), 0)
    log(f"    picked: {texts[idx]}")
    options.nth(idx).click()
    for _ in range(10):
        shown = container.inner_text().strip()
        if shown and shown.lower() != "select":
            return
        page.wait_for_timeout(500)
    safe_screenshot(page, "error_select_not_applied.png")
    raise PWTimeout(f"'{text}' select nahi hua.")


def parse_input(text):
    m = INPUT_RE.match(text)
    if not m:
        sys.exit("Format galat. Aisa likho: breakdown 33 KV MAHAGAON X2073338 to 129Harsh12")
    _, substation, meter, user = m.groups()
    return substation.strip(), meter.strip().upper(), user.strip()


def fake_save(page, button, label):
    """DRY mode: Save jaisa dikhta hai, par click NAHI hota."""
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
    log(f"    [DUMMY] Save simulate hua, kuch save nahi hua - {label}")


def popup_text(page):
    """Koi notification popup khula ho to uska text, warna None."""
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


def read_popup(page, timeout=LOADING_TIMEOUT):
    """Popup ka message padho (Job id yahin hai) aur uska X dabakar PAKKA band karo."""
    message = None
    waited = 0
    while waited < timeout:
        message = popup_text(page)
        if message:
            break
        page.wait_for_timeout(300)
        waited += 300
    if not message:
        raise PWTimeout("Notification popup nahi aaya.")

    close_selectors = [
        "#popupBox > div:nth-of-type(1) > span:nth-of-type(2)",   # repair_assign.py wala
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
            if popup_text(page) is None:
                log("    popup band kiya (X)")
                return message

        # Aakhri tareeka: header ("Notification Job") ke daayen kone ka X coordinates se dabao
        try:
            title = page.get_by_text("Notification Job").first
            header = title.locator("xpath=ancestor-or-self::*[contains(@class,'modal-header')][1]")
            if header.count() == 0:
                header = title.locator("xpath=..")
            box = header.bounding_box()
            if box:
                page.mouse.click(box["x"] + box["width"] - 30, box["y"] + box["height"] / 2)
                page.wait_for_timeout(700)
                if popup_text(page) is None:
                    log("    popup band kiya (X, coordinates)")
                    return message
        except Exception:
            pass

        page.keyboard.press("Escape")
        page.wait_for_timeout(700)
        if popup_text(page) is None:
            return message

    safe_screenshot(page, "error_popup_not_closed.png")
    log("    WARNING: popup band nahi hua (message padh liya hai). shots/error_popup_not_closed.png bhejo.")
    return message


# ------------------------- login / form -------------------------
def login(page):
    global PASSWORD
    if not PASSWORD:
        PASSWORD = getpass.getpass(f"ServeIT password for {USERNAME}: ").strip()
    page.goto(f"{BASE}/Login")
    page.fill("#txtUsername", USERNAME)
    page.fill("#txtPassword", PASSWORD)
    page.keyboard.press("Enter")
    try:
        page.wait_for_url("**/Index", timeout=30000)
    except PWTimeout:
        safe_screenshot(page, "login_failed.png")
        sys.exit("Login fail (password galat ho sakta hai).")
    print("Login OK")


def tick_hierarchy(page):
    """Hierarchy kholo aur MSED root node tick karo (removal.py wala logic)."""
    wait_idle(page)

    # FMS_Job page par recording me container id '#consumerjobs' tha,
    # removal.py me '#electricaljobs'. Jo mile wahi use hoga.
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
        raise PWTimeout("MSED hierarchy dropdown khula nahi.")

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
                raise RuntimeError("MSED checkbox nahi mila.")
            page.mouse.click(bounds["x"] - 14, bounds["y"] + bounds["height"] / 2)

    page.wait_for_timeout(500)
    safe_screenshot(page, "after_tick.png")
    log("    Hierarchy: MSED ticked")

    close_popups(page)


def substation_ready(page, timeout=8000):
    try:
        page.locator("#select2-ddlElecSubstation-container").wait_for(
            state="visible", timeout=timeout
        )
        return True
    except PWTimeout:
        return False


def ensure_substation_dropdown(page):
    """GAA tick ke baad substation dropdown aana chahiye. Na aaye to real click se retry."""
    if substation_ready(page):
        return
    log("    Substation dropdown nahi aaya - MSED ko real mouse click se dobara tick kar raha hoon")
    node = page.locator(".jqx-tree-item:visible", has_text="MSED").first
    if node.count() == 0:
        # dropdown band ho gaya hoga, dobara kholo
        page.locator(
            "#consumerjobs > div:nth-of-type(1) > div:nth-of-type(4) > div:nth-of-type(1), "
            "#electricaljobs > div:nth-of-type(1) > div:nth-of-type(4) > div:nth-of-type(1)"
        ).first.click()
        node.wait_for(state="visible", timeout=5000)
    # API se laga tick hatao, phir asli click se lagao
    node.evaluate(
        """el => { const li = el.closest('li'); const tree = el.closest('.jqx-tree');
                   try { window.jQuery(tree).jqxTree('uncheckItem', li); } catch (e) {} }"""
    )
    page.wait_for_timeout(300)
    box = node.bounding_box()
    page.mouse.click(box["x"] - 14, box["y"] + box["height"] / 2)
    page.wait_for_timeout(500)
    close_popups(page)
    if substation_ready(page, 10000):
        return
    safe_screenshot(page, "error_substation_dropdown.png")
    ids = page.evaluate(
        "() => [...document.querySelectorAll('[id*=\"ubstation\"]')].map(e => e.tagName + '#' + e.id + ' visible=' + (e.offsetParent !== null))"
    )
    print("Substation se juday elements:", ids)
    raise RuntimeError(
        "Substation dropdown nahi mila. shots/error_substation_dropdown.png aur upar ki list bhejo."
    )


def tick_feeders(page):
    """Substation ke SAARE feeder tick karo."""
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
        raise RuntimeError("Is substation ka koi feeder nahi mila.")
    log(f"    Feeder: {n} ticked")
    close_popups(page)


def fill_fms_form(page, substation):
    page.goto(f"{BASE}/JobManagement/FMS_Job")
    page.wait_for_selector("#ddlElecservice")
    wait_loader(page)
    page.select_option("#ddlElecservice", label=SERVICE)
    page.select_option("#ddlElecjob", label=JOB_TYPE)
    wait_loader(page)

    tick_hierarchy(page)
    ensure_substation_dropdown(page)

    select2_pick(page, "#select2-ddlElecSubstation-container", substation)
    wait_idle(page)

    page.select_option("#ddlPT_Feeder", label=DEVICE_TYPE)
    wait_idle(page)

    tick_feeders(page)

    page.click("#btnviewSystemData")
    wait_idle(page)


def normalize_meter(value):
    return re.sub(r"[^A-Z0-9]", "", str(value or "").strip().upper())


CB = 'input[type="checkbox"][name="group1[]"]'


def select_only_meter_row(page, meter_serial):
    """Grid me exact meter ki ek hi row chuno (baaki sab untick)."""
    wanted = normalize_meter(meter_serial)
    rows = page.locator("tr")
    candidates = []
    for i in range(rows.count()):
        row = rows.nth(i)
        if row.locator(CB).count() and row.locator("td").count() > 0:
            cells = [normalize_meter(t) for t in row.locator("td").all_inner_texts()]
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
            f"Meter {meter_serial!r} ki exactly ek row chahiye, mili {len(candidates)}. Rows: {visible[:8]}"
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
        raise RuntimeError(f"Sirf meter {meter_serial} select hona chahiye, hua: {selected}")
    target_row.evaluate("e => { e.style.outline = '3px solid red'; }")
    print("Meter row tick hui:", " | ".join(target_row.locator("td").all_inner_texts())[:200])
    safe_screenshot(page, "03_meter_ticked.png")


def save_btn_locator(page):
    return page.locator(
        '#btnSaveSystemData:visible, input[value="Save"]:visible, button:has-text("Save"):visible'
    ).first


def create_job(page, real):
    """Returns (job_id or None, message, status)."""
    btn = save_btn_locator(page)
    start = page.locator("input:near(:text('Start date'))").first
    try:
        print("Start date field value:", repr(start.input_value()))
    except Exception:
        pass
    if not real:
        fake_save(page, btn, "create job")
        return None, "DUMMY: Save not clicked", "dummy"
    btn.click()
    try:
        message = read_popup(page)
    except PWTimeout:
        safe_screenshot(page, "error_save_confirmation_missing.png")
        raise SubmissionUnconfirmed(
            "Save click hua par confirmation nahi aaya. Website par khud check karo. Kuch assign nahi kiya."
        )
    print("Website message:", message)
    m = re.search(r"Job\s*id\s*[-:#]?\s*(\d+)", message, re.I)
    if m:
        return m.group(1), message, "created"
    if "already created" in message.lower():
        return None, message, "duplicate"
    return None, message, "unrecognized"


# ------------------------- assign -------------------------
def open_multi_assign(page):
    """Assign job > Unassigned job > FMS / DT FMS > View > Assign All."""
    page.goto(f"{BASE}/JobManagement/AssignJob", wait_until="domcontentloaded")
    wait_idle(page)
    page.locator("#tabunassign").click()
    select2_pick(page, "#select2-ddlservicename-container", SERVICE, search=False)
    page.locator("#ddljobtype").select_option(label=JOB_TYPE)
    page.locator("#btnview").click()
    wait_idle(page)
    page.locator("#btnassignall").click()
    wait_idle(page)
    page.wait_for_timeout(800)


def tick_row_by_cell(page, cell_text):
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


def only_this_job(page, job_id):
    """Sirf nayi job tick rahe, baaki sab untick; phir confirm karo ki exactly wahi ek tick hai."""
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
        raise RuntimeError(f"Sirf job {job_id} tick honi chahiye, par tick hai: {checked}. Assign nahi kiya.")
    log(f"    confirm: sirf job {job_id} tick hai")


def assign_job(page, job_id, user, real):
    attempts = 3 if (real and job_id) else 1
    found = False
    for attempt in range(1, attempts + 1):
        open_multi_assign(page)
        if not job_id:
            break
        if tick_row_by_cell(page, job_id):
            found = True
            break
        if attempt < attempts:
            log(f"    job {job_id} list me abhi nahi aayi, 4s baad dobara ...")
            page.wait_for_timeout(4000)
    if job_id and not found:
        safe_screenshot(page, "error_assign_no_match.png")
        raise RuntimeError(f"Job {job_id} Unassigned list me nahi mili.")
    if job_id:
        only_this_job(page, job_id)
    else:
        log("    DRY: job bani nahi, isliye koi row tick nahi ki")

    select2_pick(page, "#divddlassignfusername .select2-selection", user)
    safe_screenshot(page, "assign_ready.png")

    pane = page.locator("#divddlassignfusername").locator(
        "xpath=ancestor::div[contains(@class,'tab-pane')][1]"
    )
    btn = pane.locator("input[value='Save']:visible, button:has-text('Save'):visible").first
    if btn.count() == 0:
        btn = page.locator("input[value='Save']:visible, button:has-text('Save'):visible").first
    if not real:
        fake_save(page, btn, "assign job")
        return "DUMMY: Save not clicked"
    btn.click()
    try:
        return read_popup(page, timeout=30_000)
    except PWTimeout:
        safe_screenshot(page, "error_assign_confirmation_missing.png")
        raise SubmissionUnconfirmed("Assign Save click hua par popup nahi aaya. Website par check karo.")


# ------------------------- main -------------------------
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("line", nargs="*", help='breakdown <substation> <meter> to <user>')
    ap.add_argument("--dry", action="store_true", help="Save click nahi hoga")
    args = ap.parse_args()
    real = not args.dry

    text = " ".join(args.line) or input("Input (breakdown <substation> <meter> to <user>): ")
    substation, meter, user = parse_input(text)
    print(f"Substation={substation!r}  Meter={meter!r}  User={user!r}  REAL={real}")

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=False, slow_mo=SLOW_MO)
        ctx = browser.new_context(ignore_https_errors=True, viewport={"width": 1530, "height": 950})
        page = ctx.new_page()
        page.set_default_timeout(20_000)
        page.on("dialog", lambda d: (log(f"  [dialog] {d.message}"), d.accept()))

        try:
            login(page)
            job_id = None

            if not job_id:
                log("STEP 1: Job banao")
                fill_fms_form(page, substation)
                select_only_meter_row(page, meter)
                job_id, message, status = create_job(page, real)
                if status == "created":
                    print(f"CREATED - Job ID: {job_id}")
                elif status == "dummy":
                    pass
                elif status == "duplicate":
                    sys.exit(f"DUPLICATE - {message}\nNayi job nahi bani, isliye kuch assign nahi kiya.")
                else:
                    sys.exit(f"Website ka jawab samajh nahi aaya: {message}\nJob ID nahi mili, isliye kuch assign nahi kiya.")

            log("STEP 2: Assign job")
            result = assign_job(page, job_id, user, real)
            print("Assign result:", result)
        except SubmissionUnconfirmed as exc:
            print("VERIFY MANUALLY:", exc)
        except Exception as exc:
            print(f"ERROR - {type(exc).__name__}: {exc}")
            safe_screenshot(page, "error_last.png")

        input("\nKhatam. Browser band karne ke liye Enter dabao.")
        browser.close()


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        sys.exit(0)
