"""
eWatch (MSEDCL PQ) - Substation ID + Metering Location ID updater
Recording se bana: 20261218_155947

Flow (recording ke hisaab se):
  Login -> /Substation -> name search -> substation/view -> Edit -> Substation ID badlo -> Save -> Done
        -> Metering locations -> meter row -> View -> Edit -> Location ID badlo -> Save -> Done

Input  : input.xlsx   (Substation Name | New Substation ID | Meter Serial | New Location ID)
Output : result_<timestamp>.xlsx  (Pehle kya tha / Baad me kya hua / Status)

Run:
    pip install playwright openpyxl
    playwright install chromium
    python ewatch_id_update.py                 # input.xlsx use karega
    python ewatch_id_update.py --input my.xlsx --auto-location-id
    set EWATCH_USER=...  &  set EWATCH_PASS=...   (optional; warna browser me khud type karo)
Captcha hamesha manual: browser me captcha daalo, login ho jaye to script aage badhegi.
"""
import argparse
import os
import re
import sys
from collections import OrderedDict
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from playwright.sync_api import TimeoutError as PWTimeout
from playwright.sync_api import sync_playwright

LOGIN_URL = ("https://msedclpq.ewatch.online:12008/")          # app root, login pe redirect hota hai
BASE = "https://msedclpq.ewatch.online:12008"
TIMEOUT = 30_000                                                # ms

RESULT_COLS = [
    "Substation Name", "SSID",
    "Old Substation ID", "New Substation ID", "Substation Status",
    "Meter Serial", "Location Name",
    "Old Location ID", "New Location ID", "Verified Location ID (site par ab)", "Location Status",
    "Change Summary", "Remark", "Time",
]


# ----------------------------------------------------------------- input
def resolve_input(path):
    p = Path(path)
    if p.exists():
        return p
    alt = Path(__file__).resolve().parent / p.name
    if alt.exists():
        return alt
    raise SystemExit(f"Input file nahi mili: {path}\n"
                     f"Isse is folder me rakho: {Path(__file__).resolve().parent}")


def read_input(path):
    wb = load_workbook(path, data_only=True)
    ws = wb.active
    hdr = [str(c.value).strip().lower() if c.value is not None else "" for c in ws[1]]

    def col(*names):
        for n in names:
            if n in hdr:
                return hdr.index(n)
        raise SystemExit(f"Input me column nahi mila: {names}")

    c_sub = col("substation name", "substation")
    c_sid = col("new substation id", "substation id")
    c_mtr = col("meter serial", "meter s.no.", "meter no")
    c_loc = col("new location id", "location id")

    groups = OrderedDict()
    for r in ws.iter_rows(min_row=2, values_only=True):
        if not r or not r[c_sub]:
            continue
        name = str(r[c_sub]).strip()
        g = groups.setdefault(name, {"new_sid": "", "meters": []})
        if r[c_sid]:
            g["new_sid"] = str(r[c_sid]).strip()
        if r[c_mtr]:
            loc = "" if r[c_loc] is None else str(r[c_loc]).strip()
            if loc.endswith(".0"):
                loc = loc[:-2]
            g["meters"].append({"serial": str(r[c_mtr]).strip(), "new_loc": loc})
    return groups


def auto_location_ids(groups):
    """Blank New Location ID ho to pattern: <SubstationID ka _ ke baad wala hissa> + 01,02,03.."""
    for g in groups.values():
        m = re.search(r"_(\d+)$", g["new_sid"])
        if not m:
            continue
        for i, mt in enumerate(g["meters"], 1):
            if not mt["new_loc"]:
                mt["new_loc"] = f"{m.group(1)}{i:02d}"


# ----------------------------------------------------------------- result excel
class Result:
    def __init__(self, path):
        self.path = path
        self.wb = Workbook()
        self.ws = self.wb.active
        self.ws.title = "Result"
        self.ws.append(RESULT_COLS)
        for c in self.ws[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="7B0A55")
            c.alignment = Alignment(wrap_text=True, vertical="center")
        self.ws.freeze_panes = "A2"

    def add(self, row: dict):
        self.ws.append([row.get(c, "") for c in RESULT_COLS])
        r = self.ws.max_row
        changed = PatternFill("solid", fgColor="C6EFCE")
        failed = PatternFill("solid", fgColor="FFC7CE")
        for key in ("Substation Status", "Location Status"):
            cell = self.ws.cell(r, RESULT_COLS.index(key) + 1)
            if str(cell.value).startswith("Changed"):
                cell.fill = changed
            elif str(cell.value).startswith(("FAILED", "Skipped")):
                cell.fill = failed
        self.save()

    def save(self):
        for i, col in enumerate(RESULT_COLS, 1):
            width = max(len(col), *(len(str(c.value or "")) for c in self.ws[get_column_letter(i)][1:] or [type("x", (), {"value": ""})()]))
            self.ws.column_dimensions[get_column_letter(i)].width = min(max(width + 2, 12), 55)
        self.wb.save(self.path)


# ----------------------------------------------------------------- browser helpers
def login(page, user, pwd):
    page.goto(LOGIN_URL, timeout=60_000)
    page.wait_for_selector("#txtUserName, #formareamain", timeout=60_000)
    if page.locator("#txtUserName").count():
        if user:
            page.fill("#txtUserName", user)
        if pwd:
            page.fill("#txtPwd", pwd)
        print(">>> Browser me captcha daalo aur Login dabao (password khali ho to wo bhi daalo)...")
        page.wait_for_url(re.compile(r"msedclpq\.ewatch\.online:12008/?$"), timeout=300_000)
    page.wait_for_load_state("networkidle")
    print("Login ho gaya.")


def click_done(page):
    """'... saved successfully.' popup ka Done button dabata hai.
    Site par #btn_save id kai jagah ho sakti hai (chhupe hue popup me bhi), isliye
    sirf VISIBLE wala button dhundhte hain, aur kai tareeke try karte hain."""
    msg = page.get_by_text(re.compile(r"saved successfully", re.I))
    msg.first.wait_for(state="visible", timeout=TIMEOUT)
    page.wait_for_timeout(500)                      # popup ka animation khatam hone do

    candidates = [
        page.locator("input[value='Done']:visible"),
        page.locator("#btn_save:visible"),
        page.get_by_role("button", name=re.compile(r"^\s*Done\s*$", re.I)),
        page.locator("button:visible", has_text=re.compile(r"^\s*Done\s*$", re.I)),
    ]
    clicked = False
    for loc in candidates:
        try:
            if loc.count():
                loc.first.click(timeout=5_000)
                clicked = True
                break
        except Exception:                           # noqa: BLE001
            try:
                loc.first.click(force=True, timeout=3_000)   # overlay/animation ke upar bhi
                clicked = True
                break
            except Exception:                       # noqa: BLE001
                continue
    if not clicked:                                 # aakhri tareeka: seedha JS click
        clicked = page.evaluate(
            """() => { const b=[...document.querySelectorAll('input,button,a')]
                 .find(e => e.offsetParent !== null &&
                      ((e.value||e.innerText||'').trim().toLowerCase()==='done'));
               if (b) { b.click(); return true; } return false; }""")
    if not clicked:
        raise RuntimeError("Success popup ka Done button nahi mila")

    try:
        msg.first.wait_for(state="hidden", timeout=10_000)
    except PWTimeout:
        pass
    page.wait_for_load_state("networkidle")


DUP = re.compile(r"already exists", re.I)


def dup_message(page):
    """Page par visible '... already exists' validation message ho to uska text, warna ''."""
    loc = page.get_by_text(DUP)
    for i in range(loc.count()):
        if loc.nth(i).is_visible():
            return loc.nth(i).inner_text().strip()
    return ""


def save_and_check(page, state):
    """Save dabao. Success popup aaye to Done dabao aur '' return karo.
    'already exists' aaye to kuch save nahi hota; us message ka text return hota hai."""
    page.click("#btnSave")
    ok = page.get_by_text(re.compile(r"saved successfully", re.I))
    waited = 0
    while waited < TIMEOUT:
        msg = dup_message(page)
        if msg:
            return msg
        if any(ok.nth(i).is_visible() for i in range(ok.count())):
            state["save_clicked"] = True
            click_done(page)
            return ""
        page.wait_for_timeout(300)
        waited += 300
    state["save_clicked"] = True                   # na success na error - result unclear
    raise RuntimeError("After Save, neither a success popup nor an error message appeared")


def leave_edit_page(page):
    """Edit page chhodo bina save kiye (Cancel); na mile to koi baat nahi, agla step goto karta hai."""
    try:
        page.evaluate("window.scrollTo(0,0)")
        page.get_by_text("Cancel", exact=True).first.click(timeout=3_000)
        page.wait_for_load_state("networkidle")
    except Exception:                                # noqa: BLE001
        pass


def open_substation(page, name):
    page.goto(f"{BASE}/Substation", timeout=60_000)
    page.wait_for_load_state("networkidle")
    page.fill("#txtSearch", name)
    page.click("#btnSearch")

    # list aane tak ruko (Loading... hatne tak)
    try:
        page.wait_for_selector("text=Loading...", state="hidden", timeout=TIMEOUT)
    except PWTimeout:
        pass

    # list me exact naam wali row par click (search box ki value match nahi hoti, sirf grid ka text)
    cell = page.get_by_text(name, exact=True)
    try:
        cell.first.wait_for(state="visible", timeout=TIMEOUT)
    except PWTimeout:
        raise RuntimeError("Search ke baad list me ye substation nahi mila (naam check karo)")
    if cell.count() > 1:
        raise RuntimeError(f"List me '{name}' naam ki {cell.count()} rows hain, ek chahiye")

    cell.first.click()
    try:
        page.wait_for_url(re.compile(r"/substation/view\?SSID=\d+", re.I), timeout=TIMEOUT)
    except PWTimeout:
        # naam click se na khule to row ka 3-dot link
        page.locator("[id^='row'] a").last.click()
        page.wait_for_url(re.compile(r"/substation/view\?SSID=\d+", re.I), timeout=TIMEOUT)
    return re.search(r"SSID=(\d+)", page.url, re.I).group(1)


def update_substation_id(page, ssid, new_sid, state):
    page.click("#btnEdit")
    page.wait_for_url(re.compile(rf"/substation/Edit/{ssid}", re.I), timeout=TIMEOUT)
    page.wait_for_selector("#SubstationCode")
    old = page.input_value("#SubstationCode").strip()
    state["old"] = old                              # fail ho tab bhi "pehle kya tha" bacha rahe
    if old == new_sid:
        page.click("text=Cancel")                      # recording me Cancel button hai
        page.wait_for_load_state("networkidle")
        return old, "Skipped (already same)"
    page.fill("#SubstationCode", "")
    page.fill("#SubstationCode", new_sid)
    page.press("#SubstationCode", "Tab")           # validation message aksar field chhodte hi aata hai
    page.wait_for_timeout(800)
    msg = dup_message(page) or save_and_check(page, state)
    if msg:
        state["remark"] = f"Site says: {msg} (new ID {new_sid} not applied)"
        leave_edit_page(page)
        return old, "Skipped (Substation ID already exists)"
    return old, "Changed"


def grid_rows(page):
    page.wait_for_selector("[id$='Meteringloaction_grid']", timeout=TIMEOUT)
    return page.locator("[id^='row'][id$='Meteringloaction_grid']")


def find_meter_row(page, serial):
    rows = grid_rows(page)
    for i in range(rows.count()):
        row = rows.nth(i)
        if serial in row.inner_text():
            cells = [t.strip() for t in row.inner_text().split("\n") if t.strip()]
            return row, cells
    return None, None


def update_location_id(page, ssid, serial, new_loc, state):
    page.goto(f"{BASE}/meteringlocation?ssid={ssid}", timeout=60_000)
    page.wait_for_load_state("networkidle")
    row, cells = find_meter_row(page, serial)
    if row is None:
        raise RuntimeError(f"Meter {serial} metering-location grid me nahi mila")
    loc_name = cells[0] if cells else ""
    grid_old = cells[3] if len(cells) > 3 else ""
    state.update({"name": loc_name, "old": grid_old})

    # row ka serial wala cell click -> View page (recording: step 44); na khule to row ka 3-dot link
    row.get_by_text(serial, exact=False).first.click()
    try:
        page.wait_for_url(re.compile(r"/meteringlocation/View/\d+", re.I), timeout=8_000)
    except PWTimeout:
        row.locator("div:nth-of-type(5) > div > a").click()
        page.wait_for_url(re.compile(r"/meteringlocation/View/\d+", re.I), timeout=TIMEOUT)

    page.click("#btnEdit")
    page.wait_for_url(re.compile(r"/meteringlocation/Edit/\d+", re.I), timeout=TIMEOUT)
    page.wait_for_selector("#MM_LocationID")
    old = page.input_value("#MM_LocationID").strip() or grid_old
    state["old"] = old

    if old == new_loc:
        page.evaluate("window.scrollTo(0,0)")
        page.click("text=Cancel")
        page.wait_for_load_state("networkidle")
        return loc_name, old, "Skipped (already same)", old

    page.fill("#MM_LocationID", "")
    page.fill("#MM_LocationID", new_loc)
    page.press("#MM_LocationID", "Tab")
    page.wait_for_timeout(800)
    page.evaluate("window.scrollTo(0,0)")
    msg = dup_message(page) or save_and_check(page, state)
    if msg:
        state["remark"] = f"Site says: {msg} (new Location ID {new_loc} not applied)"
        leave_edit_page(page)
        return loc_name, old, "Skipped (Location ID already exists)", old

    # verify: grid dobara padh ke
    page.goto(f"{BASE}/meteringlocation?ssid={ssid}", timeout=60_000)
    page.wait_for_load_state("networkidle")
    _, cells2 = find_meter_row(page, serial)
    verified = cells2[3] if cells2 and len(cells2) > 3 else "?"
    return loc_name, old, "Changed", verified


# ----------------------------------------------------------------- main
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--input", default="input.xlsx")
    ap.add_argument("--auto-location-id", action="store_true",
                    help="New Location ID blank ho to SubstationID ke number + 01,02.. se bana do")
    ap.add_argument("--headless", action="store_true")
    a = ap.parse_args()

    groups = read_input(resolve_input(a.input))
    if a.auto_location_id:
        auto_location_ids(groups)

    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    out = Path(f"result_{stamp}.xlsx")
    shots = Path(f"errors_{stamp}")
    res = Result(out)

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=a.headless, args=["--start-maximized"])
        ctx = browser.new_context(ignore_https_errors=True, no_viewport=True)
        ctx.set_default_timeout(TIMEOUT)
        page = ctx.new_page()
        login(page, os.getenv("EWATCH_USER", ""), os.getenv("EWATCH_PASS", ""))

        for name, g in groups.items():
            base = {"Substation Name": name, "New Substation ID": g["new_sid"]}
            ssid = ""
            sub_status, old_sid = "", ""
            sstate, sub_remark = {}, ""
            try:
                ssid = open_substation(page, name)
                base["SSID"] = ssid
                if g["new_sid"]:
                    old_sid, sub_status = update_substation_id(page, ssid, g["new_sid"], sstate)
                    sub_remark = sstate.get("remark", "")
                else:
                    sub_status = "Skipped (New Substation ID blank)"
                    page.click("#btnEdit"); page.wait_for_selector("#SubstationCode")
                    old_sid = page.input_value("#SubstationCode").strip()
            except Exception as e:                                   # noqa: BLE001
                sub_status = f"FAILED: {str(e).splitlines()[0]}"
                old_sid = sstate.get("old", old_sid)
                if sstate.get("save_clicked"):
                    sub_remark = "Save click ho chuka tha - site par Substation ID check karo"
                shots.mkdir(exist_ok=True)
                page.screenshot(path=str(shots / f"{name.replace('/', '-')}_substation.png"))
            base.update({"Old Substation ID": old_sid, "Substation Status": sub_status,
                         "Remark": sub_remark})

            if not ssid:                                             # meter tak jaa hi nahi sakte
                for mt in g["meters"] or [{"serial": "", "new_loc": ""}]:
                    res.add({**base, "Meter Serial": mt["serial"], "New Location ID": mt["new_loc"],
                             "Location Status": "FAILED: substation nahi khula",
                             "Time": datetime.now().strftime("%d-%m-%Y %H:%M:%S")})
                continue

            for mt in g["meters"]:
                row = {**base, "Meter Serial": mt["serial"], "New Location ID": mt["new_loc"]}
                lstate = {}
                try:
                    if not mt["new_loc"]:
                        raise RuntimeError("New Location ID blank")
                    lname, old_loc, st, ver = update_location_id(page, ssid, mt["serial"], mt["new_loc"], lstate)
                    row.update({"Location Name": lname, "Old Location ID": old_loc,
                                "Location Status": st, "Verified Location ID (site par ab)": ver})
                    if lstate.get("remark"):
                        row["Remark"] = ((row.get("Remark") or "") + " " + lstate["remark"]).strip()
                    if st == "Changed" and ver != mt["new_loc"]:
                        row["Location Status"] = "FAILED: save ke baad value match nahi hui"
                except Exception as e:                               # noqa: BLE001
                    row["Location Status"] = f"FAILED: {str(e).splitlines()[0]}"
                    row["Location Name"] = lstate.get("name", "")
                    row["Old Location ID"] = lstate.get("old", "")
                    if lstate.get("save_clicked"):
                        row["Remark"] = ((row.get("Remark") or "") +
                                         " Save click ho chuka tha - site par Location ID check karo").strip()
                    shots.mkdir(exist_ok=True)
                    page.screenshot(path=str(shots / f"{mt['serial']}_location.png"))

                parts = []
                if str(row["Substation Status"]).startswith("Changed"):
                    parts.append(f"Substation ID: {row['Old Substation ID']} -> {row['New Substation ID']}")
                if str(row.get("Location Status", "")).startswith("Changed"):
                    parts.append(f"Location ID: {row.get('Old Location ID')} -> {row['New Location ID']}")
                row["Change Summary"] = "; ".join(parts) if parts else "Koi change nahi"
                row["Time"] = datetime.now().strftime("%d-%m-%Y %H:%M:%S")
                res.add(row)
                print(f"{name} | {mt['serial']} | {row['Substation Status']} | {row['Location Status']}")

        browser.close()
    print(f"\nResult Excel: {out.resolve()}")


if __name__ == "__main__":
    sys.exit(main())
