"""
MDA SIM Search -> IP Address lookup (Playwright, Python)

Recording: 20261211_183854 (mda.mahadiscom.in -> Meter - Modem Connection
           -> Sim Inventory -> SIM Search -> "SIM Serial Number")

Flow
----
1. Login: username + password auto-filled, CAPTCHA aapko haath se type karna hai
   aur Sign In dabana hai (script wait karega).
2. Excel se SIM numbers padhta hai (column "SIM Number", warna pehla column).
3. Har SIM ke liye:
     a) pura SIM number se search  -> IP mila to done
     b) nahi mila  -> SIM ka last digit hata kar dobara search
     c) phir bhi nahi mila -> Remark = "IP not found"
4. Result Excel me save hota hai (har row ke baad save, crash hone par bhi data safe).
   Jin rows me Remark pehle se bhara hai unhe skip karta hai (resume).

Install:
    pip install playwright openpyxl
    playwright install chromium

Run:
    set MDA_PASSWORD=your_password        (optional; warna prompt aayega)
    python mda_sim_ip_lookup.py --input sim_numbers.xlsx --output sim_ip_result.xlsx
"""

import argparse
import getpass
import os
import re
import sys
from pathlib import Path

from openpyxl import Workbook, load_workbook
from playwright.sync_api import TimeoutError as PWTimeout
from playwright.sync_api import sync_playwright

# ----------------------------------------------------------------- CONFIG ---
LOGIN_URL = "https://mda.mahadiscom.in/mda/mda?uiActionName=getSearchDataAvailablity"
SIM_SEARCH_URL = "https://mda.mahadiscom.in/mda/mda?uiActionName=getSearchSimDetails"
USERNAME = os.environ.get("MDA_USERNAME", "99991001")

SIM_COLUMN_NAME = "SIM Number"      # Excel header; na mile to pehla column use hoga
TRIM_ATTEMPTS = 1                   # kitne last digits hatane hain (user ne 1 bola)
NAV_TIMEOUT_MS = 30_000
LOGIN_WAIT_MS = 180_000             # captcha type karne ke liye 3 min

OUT_COLUMNS = ["IP Address", "Mobile Number", "Network Provider",
               "Searched With", "Remark"]

IPV4 = re.compile(r"^\d{1,3}(?:\.\d{1,3}){3}$")


# ------------------------------------------------------------------ EXCEL ---
def load_sims(path: Path):
    """Returns (workbook, worksheet, sim_col_idx, header_row_cells)."""
    if not path.exists():
        # template bana do
        wb = Workbook()
        ws = wb.active
        ws.append([SIM_COLUMN_NAME])
        ws.append(["89918740107063422724"])
        for cell in ws["A"][1:]:
            cell.number_format = "@"          # Text format (20 digit number ke liye zaroori)
        wb.save(path)
        sys.exit(f"{path} nahi mila - template bana diya hai. SIM numbers bhar ke dobara chalao "
                 f"(column ko Text format me rakhna).")

    wb = load_workbook(path)
    ws = wb.active
    headers = [str(c.value).strip() if c.value is not None else "" for c in ws[1]]

    sim_idx = headers.index(SIM_COLUMN_NAME) + 1 if SIM_COLUMN_NAME in headers else 1

    # output columns add karo (agar pehle se nahi hain)
    col_map = {}
    for name in OUT_COLUMNS:
        if name in headers:
            col_map[name] = headers.index(name) + 1
        else:
            col_map[name] = ws.max_column + 1
            ws.cell(row=1, column=col_map[name], value=name)
            headers.append(name)
    return wb, ws, sim_idx, col_map


def clean_sim(value):
    """Cell value -> (sim_string, error_or_None).

    - Sirf digits (jaise 89918740107063422724): pehle full, na mile to last digit hata ke.
    - Digits + aakhir me letter (jaise 8991874010706352157U): letter hata kar
      sirf digits wale number se EK hi baar search (aur trimming nahi).
    """
    if value is None or str(value).strip() == "":
        return None, None
    if isinstance(value, float):
        # 20 digit SIM Excel me number format me ho to precision chali jaati hai
        return None, "SIM Excel me number format me hai (precision loss) - column ko Text karo"
    s = str(value).strip().replace(" ", "")
    if not (s[:-1].isdigit() and (s[-1].isdigit() or s[-1].isalpha())):
        return None, f"Invalid SIM number: {s}"
    return s, None


def build_attempts(sim: str):
    """List of (search_value, label) - order me try honge."""
    if sim.isdigit():
        attempts = [(sim, "Full SIM")]
        for n in range(1, TRIM_ATTEMPTS + 1):
            if len(sim) - n > 0:
                attempts.append((sim[:-n], f"SIM last {n} digit removed"))
        return attempts
    # trailing letter wala SIM: letter hatao, sirf ek attempt
    return [(sim[:-1], "trailing letter removed")]


# --------------------------------------------------------------- BROWSER ----
def login_done(page) -> bool:
    """Login ho gaya? (login form gayab ya Modem Connection link dikh raha ho)"""
    try:
        if page.locator('a[title="Click for Meter Modem Connection"]').count() > 0:
            return True
        return page.locator("#username").count() == 0 and page.locator("#signin").count() == 0
    except Exception:
        return False          # page navigate ho raha hai - agli baar check hoga


def login(page, password: str):
    page.goto(LOGIN_URL, wait_until="domcontentloaded")
    page.fill("#username", USERNAME)
    page.fill("#password", password)
    page.focus("#textBox")
    print("\n>>> CAPTCHA type karke Sign In dabao - login hote hi script apne aap aage chalegi.")

    waited = 0
    while not login_done(page):
        page.wait_for_timeout(300)             # har 0.3 sec pe check, koi fixed wait nahi
        waited += 300
        if waited > LOGIN_WAIT_MS:
            raise TimeoutError("Login nahi hua (CAPTCHA galat ho sakta hai) - dobara chalao")
    page.wait_for_load_state("domcontentloaded")
    print("Login ho gaya.")


def open_sim_search(page):
    """Recording ke steps: Meter-Modem Connection -> Sim Inventory -> SIM Search."""
    try:
        page.click('a[title="Click for Meter Modem Connection"]')
        page.wait_for_load_state("domcontentloaded")
        page.click("#dropmenu_admin > div > a:nth-of-type(6)", timeout=5000)   # Sim Inventory
        page.click('a[title="Click for SIM Details"]', timeout=5000)           # SIM Search
        page.wait_for_selector("#searchCriteria", timeout=NAV_TIMEOUT_MS)
    except PWTimeout:
        # menu hover pe nahi khula to seedha URL (same session me chalta hai)
        page.goto(SIM_SEARCH_URL, wait_until="domcontentloaded")
        page.wait_for_selector("#searchCriteria", timeout=NAV_TIMEOUT_MS)


def read_result_rows(page):
    """Result table ki rows: [(provider, mobile, ip, sim), ...]"""
    rows = page.locator("tr").evaluate_all(
        "trs => trs.map(tr => Array.from(tr.querySelectorAll(':scope > td'))"
        ".map(td => td.innerText.trim()))"
    )
    found = []
    for cells in rows:
        for i, txt in enumerate(cells):
            if IPV4.match(txt):
                provider = cells[0] if i >= 2 else ""
                mobile = cells[i - 1] if i >= 1 else ""
                sim = cells[i + 1] if i + 1 < len(cells) else ""
                found.append((provider, mobile, txt, sim))
                break
    return found


def search_sim(page, sim: str):
    """Ek SIM number search karo. Returns list of (provider, mobile, ip, sim)."""
    page.select_option("#searchCriteria", label="SIM Serial Number")
    page.fill("#searchValue", sim)
    page.fill("#simnumbertorange", sim)           # TO field (range) - recording jaisa same value
    try:
        with page.expect_navigation(wait_until="load", timeout=NAV_TIMEOUT_MS):
            page.click("#Search")
    except PWTimeout:
        pass                                      # kabhi kabhi page reload nahi hota
    page.wait_for_load_state("networkidle")
    return read_result_rows(page)


def lookup(page, sim: str):
    """build_attempts ke hisaab se search. Returns dict for Excel."""
    candidates = build_attempts(sim)

    for value, label in candidates:
        rows = search_sim(page, value)
        if rows:
            provider, mobile, ip, _ = rows[0]
            remark = "Found" if label == "Full SIM" else f"Found ({label})"
            if len(rows) > 1:
                remark += f" - {len(rows)} matches, first IP taken, verify"
            return {"IP Address": ip, "Mobile Number": mobile,
                    "Network Provider": provider, "Searched With": value,
                    "Remark": remark}

    return {"IP Address": "", "Mobile Number": "", "Network Provider": "",
            "Searched With": candidates[-1][0], "Remark": "IP not found"}


# ------------------------------------------------------------------- MAIN ---
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--input", default="sim_numbers.xlsx")
    ap.add_argument("--output", default="sim_ip_result.xlsx")
    args = ap.parse_args()

    in_path, out_path = Path(args.input), Path(args.output)
    # resume: output file pehle se hai to usi me aage badho
    wb, ws, sim_col, cols = load_sims(out_path if out_path.exists() else in_path)

    password = os.environ.get("MDA_PASSWORD") or getpass.getpass("MDA password: ")

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=False)
        context = browser.new_context(viewport={"width": 1536, "height": 800})
        page = context.new_page()
        page.set_default_timeout(NAV_TIMEOUT_MS)

        login(page, password)
        open_sim_search(page)

        total = ws.max_row - 1
        for r in range(2, ws.max_row + 1):
            raw = ws.cell(row=r, column=sim_col).value
            sim, err = clean_sim(raw)
            if sim is None and err is None:
                continue                                       # khaali row
            if ws.cell(row=r, column=cols["Remark"]).value:
                continue                                       # pehle se ho chuka

            if err:
                result = {"Remark": err}
            else:
                try:
                    result = lookup(page, sim)
                except Exception as e:                         # network/page error
                    result = {"Remark": f"Error: {type(e).__name__}: {e}"[:200]}
                    try:
                        open_sim_search(page)                  # page reset karke aage badho
                    except Exception:
                        pass

            for name, val in result.items():
                ws.cell(row=r, column=cols[name], value=val)
            wb.save(out_path)                                  # har row ke baad save
            print(f"[{r - 1}/{total}] {raw} -> {result.get('IP Address') or '-'} | {result['Remark']}")

        browser.close()

    print(f"\nDone. Result: {out_path.resolve()}")


if __name__ == "__main__":
    main()
