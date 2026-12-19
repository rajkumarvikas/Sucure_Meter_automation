"""
WhatsApp message -> ServeIT job (removal / repair / breakdown) -> Job ID reply (usi chat me)

Message format (apne "Message yourself" chat me bhejo):
    removal 33/11 KV ANTROLI Q1065681
    repair  33/11 KV ANTROLI Q1065682
    breakdown 33/11 KV ANTROLI Q1065689, Q1065690      (kai meters = har meter ka alag job)
Pehla shabd job type, last me meter number(s), beech ka hissa substation ka naam.

Job banne ke turant baad assign karna ho to end me " to <user>" ya " @<user>" likho:
    removal 33/11 KV ANTROLI Q1065681 to 138VikramB
(user na likho aur --assign-user / DEFAULT_ASSIGN_USER set ho to wahi user. Dono na ho to sirf job banta hai.)

Modes
  python whatsapp_job_bot.py --mode console  --dry-run   # bina WhatsApp, bina asli job (parse + reply test)
  python whatsapp_job_bot.py --mode selfchat --dry-run   # WhatsApp Web, apna chat, asli job nahi
  python whatsapp_job_bot.py --mode selfchat             # asli jobs (ServeIT password poochega)
  python whatsapp_job_bot.py --mode whatsapp             # dusron ke message (ALLOWED_SENDERS)

Setup:  pip install playwright openpyxl   &   playwright install chromium
"""
import argparse
import getpass
import os
import re
import sys
import time
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill

import serveit_job

# ------------------------------------------------------------------ config
LOG_FILE = "jobs_log.xlsx"
SELF_NUMBER = "917256945437"         # apna number (country code ke saath, bina + / space) - selfchat ke liye
SELF_REPLY_UNKNOWN = False           # True = selfchat me job format na ho to "Not a job message" reply (debug ke liye)
BOT_MARK = "[BOT] "                  # bot ke apne reply is se shuru hote hain, dobara process nahi hote
ALLOWED_SENDERS = [                  # sirf --mode whatsapp ke liye (naam ya 91XXXXXXXXXX)
    # "Rahul Sharma", "919876543210",
]
DEFAULT_ASSIGN_USER = ""             # khali = jab tak message me "to <user>" na ho, assign nahi hoga
LOG_COLS = ["Time", "Sender", "Message", "Job type", "Substation", "Meter", "Job ID", "Status", "Remark",
            "Assigned to", "Assign status"]

KEYWORDS = {                         # message ka pehla shabd -> job type
    "removal": "removal", "remove": "removal",
    "repair": "repair", "repaired": "repair",
    "breakdown": "breakdown", "bd": "breakdown",
}
METER_RE = re.compile(r"^[A-Za-z]{0,3}\d{5,}$")           # Q1065681, 12345678
ASSIGN_RE = re.compile(r"(?:\s+to\s+|\s+@)([A-Za-z0-9_.\-]+)\s*$", re.I)
USAGE = ("Format: <removal|repair|breakdown> <substation name> <meter no> [to <user>] "
         "(e.g. removal 33/11 KV ANTROLI Q1065681 to 138VikramB)")


# ------------------------------------------------------------------ message parse
def parse_request(text):
    """(request, error). request=None, error=None => ye job message hi nahi hai (ignore)."""
    clean = re.sub(r"[,;\n]+", " ", text or "").strip()
    assign_to = ""
    m = ASSIGN_RE.search(clean)
    if m and not METER_RE.match(m.group(1)):               # "... to Q1065681" ko user na samjho
        assign_to = m.group(1)
        clean = clean[:m.start()]
    words = clean.split()
    if not words:
        return None, None
    kind = KEYWORDS.get(words[0].strip(".:-").lower())
    if not kind:
        return None, None
    rest = words[1:]
    meters = []
    while rest and METER_RE.match(rest[-1]):
        meters.insert(0, rest.pop().upper())
    substation = re.sub(r"\s+to$", "", " ".join(rest).strip(), flags=re.I)      # "... to Q123" jaisa bacha "to" hatao
    substation = re.sub(r"\s*/\s*", "/", substation)                           # "33 /11 KV" -> "33/11 KV"
    if not meters:
        return None, f"Meter number not found at the end of the message. {USAGE}"
    if not substation:
        return None, f"Substation name missing. {USAGE}"
    return {"kind": kind, "substation": substation, "meters": meters, "assign_to": assign_to}, None


# ------------------------------------------------------------------ log
class JobLog:
    def __init__(self, path):
        self.path = Path(path)
        if self.path.exists():
            self.wb = load_workbook(self.path)
            self.ws = self.wb.active
            for i in range(self.ws.max_column + 1, len(LOG_COLS) + 1):      # purani log file me naye columns
                self.ws.cell(1, i).value = LOG_COLS[i - 1]
        else:
            self.wb = Workbook()
            self.ws = self.wb.active
            self.ws.title = "Log"
            self.ws.append(LOG_COLS)
            for c in self.ws[1]:
                c.font = Font(bold=True, color="FFFFFF")
                c.fill = PatternFill("solid", fgColor="7B0A55")
            self.ws.freeze_panes = "A2"

    def add(self, sender, msg, kind, sub, meter, job_id, status, remark="", assigned_to="", assign_status=""):
        self.ws.append([datetime.now().strftime("%d-%m-%Y %H:%M:%S"), sender, msg[:200],
                        kind, sub, meter, job_id, status, remark, assigned_to, assign_status])
        try:
            self.wb.save(self.path)
        except PermissionError:
            print(f"WARNING: {self.path.name} Excel me khuli hai, log save nahi hua.")


# ------------------------------------------------------------------ core (WhatsApp se alag)
def handle_message(text, sender, log, svc, default_user=""):
    """Message se reply text banata hai. None = kuch nahi bhejna."""
    req, err = parse_request(text)
    if err:
        return err
    if not req:
        return None

    user = req["assign_to"] or default_user
    results = [(m, svc.create_job(req["kind"], req["substation"], m)) for m in req["meters"]]

    created = [r["job_id"] for _m, r in results if r["status"] == "created"]
    assign = svc.assign_jobs(req["kind"], created, user) if (user and created) else None

    lines = []
    for meter, res in results:
        st, sub = res["status"], res.get("substation") or req["substation"]
        shown = req["substation"]
        if serveit_job.norm_key(sub) != serveit_job.norm_key(shown):       # site ka naam alag mila (fuzzy match) - dikhao
            shown = f"{shown} (matched: {sub})"
        label = f"{req['kind']} | {shown} | {meter}"
        if st == "created":
            jid, a_user, a_status, suffix = res["job_id"], "", "", ""
            if assign:
                a_user = assign.get("user") or user
                if assign["status"] == "assigned" and jid in assign["assigned_ids"]:
                    a_status, suffix = "Assigned", f" - assigned to {a_user}"
                elif assign["status"] == "unconfirmed":
                    a_status = "Verify manually"
                    suffix = f" - assignment to {a_user} unconfirmed ({assign['message'][:80]}), check ServeIT"
                else:
                    a_status = "Not assigned"
                    suffix = f" - NOT assigned ({assign['message'][:100]}). Please assign manually."
            lines.append(f"{label}: Job ID {jid}{suffix}")
            log.add(sender, text, req["kind"], sub, meter, jid, "Created", "", a_user, a_status)
        elif st == "duplicate":
            lines.append(f"{label}: job already exists on ServeIT ({res['message'][:100]})")
            log.add(sender, text, req["kind"], sub, meter, "", "Duplicate", res["message"])
        elif st == "unconfirmed":
            lines.append(f"{label}: Save clicked but no confirmation - check ServeIT manually before sending again.")
            log.add(sender, text, req["kind"], sub, meter, "", "Verify manually", res["message"])
        else:
            lines.append(f"{label}: failed - {res['message'][:160]}")
            log.add(sender, text, req["kind"], sub, meter, "", "Failed" if st == "error" else "Unrecognized",
                    res["message"])
    return "\n".join(lines)


# ------------------------------------------------------------------ WhatsApp Web
def allowed(title, allow_all):
    if allow_all:
        return True
    digits = lambda s: re.sub(r"\D", "", s)                         # noqa: E731
    for a in ALLOWED_SENDERS:
        if a.lower() in title.lower() or (digits(a) and digits(a) in digits(title)):
            return True
    return False


def wa_open(ctx):
    page = ctx.new_page()
    page.goto("https://web.whatsapp.com")
    print(">>> Pehli baar QR code scan karo (Phone > Linked devices). Ho jaye to script aage badhegi...")
    page.wait_for_selector("#pane-side", timeout=300_000)
    print("WhatsApp Web ready.")
    return page


def wa_send(page, text):
    box = page.locator("#main footer div[contenteditable='true']").first
    box.click()
    for i, line in enumerate(text.split("\n")):
        if i:
            page.keyboard.press("Shift+Enter")
        page.keyboard.insert_text(line)
    page.keyboard.press("Enter")


def wa_poll_once(page, handler, allow_all):
    badge = page.locator("#pane-side span[aria-label*='unread']").first
    if badge.count() == 0:
        return False
    m = re.search(r"\d+", badge.get_attribute("aria-label") or "")
    n = int(m.group()) if m else 1
    badge.click()
    page.wait_for_selector("#main footer div[contenteditable='true']", timeout=15_000)
    title = page.locator("#main header span[dir='auto']").first.inner_text().strip()
    incoming = page.locator("#main div.message-in")
    texts = []
    for i in range(max(incoming.count() - n, 0), incoming.count()):
        texts.append(" ".join(incoming.nth(i).locator("span.selectable-text").all_inner_texts()))
    if not allowed(title, allow_all):
        print(f"[ignored] {title}: sender allowed list me nahi hai")
        return True
    for t in texts:
        print(f"[{title}] {t}")
        reply = handler(t, title)
        if reply:
            wa_send(page, reply)
    return True


# ------------------------------------------------------------------ "Message yourself" chat
JS_READ_MESSAGES = """() => [...document.querySelectorAll('#main [data-id]')].map(e => {
    let t = [...e.querySelectorAll('span.selectable-text, [data-testid="selectable-text"]')]
        .map(s => s.innerText).join(' ');
    if (!t.trim()) {
        t = (e.innerText || '').split('\\n')
            .filter(l => l.trim() && !/^\\d{1,2}:\\d{2}(\\s?[ap]m)?$/i.test(l.trim())).join(' ');
    }
    return { id: e.getAttribute('data-id'), text: t };
})"""


def wa_open_self(page, number):
    page.goto(f"https://web.whatsapp.com/send?phone={number}")
    page.wait_for_selector("#main footer div[contenteditable='true']", timeout=120_000)
    try:
        title = page.locator("#main header span[dir='auto']").first.inner_text().strip()
        print(f"Chat khula: '{title}'  (ye aapka 'Message yourself' chat hona chahiye)")
    except Exception:                                    # noqa: BLE001
        print("Chat khul gaya (title padh nahi paaya).")


def wait_chat_settled(page, quiet=3.0, max_wait=30.0):
    """WhatsApp chat ka purana history thoda thoda karke load karta hai; jab tak count na rukey, ruko."""
    start = time.time()
    last, stable_since = -1, time.time()
    while time.time() - start < max_wait:
        n = len(page.evaluate(JS_READ_MESSAGES))
        if n != last:
            last, stable_since = n, time.time()
        elif time.time() - stable_since >= quiet:
            break
        time.sleep(0.5)


def selfchat_snapshot(page):
    msgs = page.evaluate(JS_READ_MESSAGES)
    ids = [m["id"] for m in msgs]
    return {"seen": set(ids), "last": ids[-1] if ids else None}


def selfchat_step(page, state, handler):
    """Ek pass. Sirf wahi messages jo pichhle sabse naye message ke NEECHE aaye (naye aaye hue).
    Upar load hui purani history ignore hoti hai."""
    msgs = page.evaluate(JS_READ_MESSAGES)
    ids = [m["id"] for m in msgs]
    seen, last = state["seen"], state["last"]
    if last in ids:
        fresh = msgs[ids.index(last) + 1:]
    elif last is None:
        fresh = msgs
    else:                                                   # anchor screen se hat gaya
        fresh = [m for m in msgs if m["id"] not in seen]
    fresh = [m for m in fresh if m["id"] not in seen]
    seen.update(ids)                                        # pehle seen mark: error aaye to bhi loop na bane
    if ids:
        state["last"] = ids[-1]
    for m in fresh:
        text = (m["text"] or "").strip()
        if not text or text.startswith(BOT_MARK.strip()):
            continue                                        # bot ke apne reply
        print(f"[self] {text}")
        reply = handler(text, "self")
        if not reply and SELF_REPLY_UNKNOWN:
            reply = "Not a job message. " + USAGE
        if reply:
            wa_send(page, BOT_MARK + reply)                 # [BOT] se shuru, agle pass me skip


def selfchat_loop(page, handler, poll=2.0, cycles=None):
    print("Chat ka history load hone ka intezaar...")
    wait_chat_settled(page)
    state = selfchat_snapshot(page)
    print(f"{len(state['seen'])} purane messages ignore kiye. Ab apne 'Message yourself' chat me job message bhejo.")
    if not state["seen"]:
        print("WARNING: is chat me abhi koi message screen par nahi mila (khali chat ya selector badla hua).")
    n = 0
    while cycles is None or n < cycles:
        selfchat_step(page, state, handler)
        time.sleep(poll)
        n += 1
        if cycles is None and n % 15 == 0:
            print(f"(chat dekh raha hoon - {len(state['seen'])} messages screen par; naya message bhejo)")


# ------------------------------------------------------------------ main
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--mode", choices=["console", "selfchat", "whatsapp"], default="console")
    ap.add_argument("--self-number", default=SELF_NUMBER)
    ap.add_argument("--assign-user", default=DEFAULT_ASSIGN_USER,
                    help="message me \"to <user>\" na ho to is user ko assign karo")
    ap.add_argument("--dry-run", action="store_true", help="asli ServeIT job nahi banega")
    ap.add_argument("--allow-all", action="store_true", help="(whatsapp mode) kisi bhi sender ka message maano")
    a = ap.parse_args()

    if a.mode == "whatsapp" and not ALLOWED_SENDERS and not a.allow_all:
        raise SystemExit("ALLOWED_SENDERS khali hai. Script me naam/number daalo, "
                         "ya (sirf test ke liye) --allow-all lagao.")

    log_path = serveit_job.RESULTS_DIR / LOG_FILE
    for old_log in (Path(LOG_FILE), Path(__file__).resolve().parent / LOG_FILE):   # purani jobs_log.xlsx ko naye folder me le jao
        if old_log.exists() and not log_path.exists():
            old_log.replace(log_path)
            print(f"Purani {LOG_FILE} output/results me le gaya.")
    log = JobLog(log_path)
    print(f"Results: {serveit_job.RESULTS_DIR}\nErrors : {serveit_job.ERRORS_DIR}")
    from playwright.sync_api import sync_playwright
    with sync_playwright() as p:
        browser, sv_page, pwd = None, None, ""
        if not a.dry_run:
            pwd = os.environ.get("FFS_PASS") or getpass.getpass(f"ServeIT password for {serveit_job.USERNAME}: ")
            browser = p.chromium.launch(headless=serveit_job.HEADLESS, slow_mo=serveit_job.SLOW_MO)
            ctx = browser.new_context(ignore_https_errors=True, viewport={"width": 1530, "height": 950})
            sv_page = ctx.new_page()
            sv_page.set_default_timeout(20_000)
            serveit_job.login(sv_page, pwd)
        # job banane aur assign karne ka login ek hi hai: ek hi browser page / session dono ke liye
        assign_page, assign_pwd = sv_page, pwd
        svc = serveit_job.ServeIT(sv_page, pwd, a.dry_run, assign_page, assign_pwd)
        handler = lambda text, sender: handle_message(text, sender, log, svc, a.assign_user)   # noqa: E731

        if a.mode == "console":
            print(USAGE + "\n(band karne ke liye Ctrl+C)")
            while True:
                try:
                    text = input("> ")
                except (KeyboardInterrupt, EOFError):
                    break
                print(handler(text, "console") or "(job message nahi hai - ignore)")
            return

        wa_ctx = p.chromium.launch_persistent_context("profile_whatsapp", headless=False)
        wa = wa_open(wa_ctx)
        try:
            if a.mode == "selfchat":
                wa_open_self(wa, a.self_number)
                print("Bot chal raha hai (selfchat). Rokne ke liye Ctrl+C.")
                selfchat_loop(wa, handler)
            else:
                print("Bot chal raha hai. Rokne ke liye Ctrl+C.")
                while True:
                    try:
                        busy = wa_poll_once(wa, handler, a.allow_all)
                    except Exception as e:                                         # noqa: BLE001
                        print("poll error:", str(e).splitlines()[0])
                        busy = False
                    time.sleep(1 if busy else 3)
        except KeyboardInterrupt:
            print("Band.")


if __name__ == "__main__":
    sys.exit(main())
