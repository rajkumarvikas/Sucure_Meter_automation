"""
PROQ-100 WhatsApp Job Bot   (proq100_whatsapp_job_bot.py)
Creates ServeIT jobs (removal / repair / breakdown) for PROQ-100 meters (meter numbers starting with Q)
and sends the Job ID back in the same WhatsApp chat.

WhatsApp message -> ServeIT job (removal / repair / breakdown) -> Job ID reply (in the same chat)

Message format (send it in your own "Message yourself" chat):
    removal 33/11 KV ANTROLI Q1065681
    repair  33/11 KV ANTROLI Q1065682
    breakdown 33/11 KV ANTROLI Q1065689, Q1065690      (several meters = one separate job per meter)
The first word is the job type, the meter number(s) come last, and the part in between is the substation name.

To assign the job right after it is created, add " to <user>" or " @<user>" at the end:
    removal 33/11 KV ANTROLI Q1065681 to 138VikramB
(If you give no user, the --assign-user / DEFAULT_ASSIGN_USER value is used. If neither is set, the job is only created.)

Modes   (no option = --mode selfchat, the normal way to run the bot)
  python proq100_whatsapp_job_bot.py --mode console  --dry-run   # no WhatsApp, no real job (tests parsing + replies)
  python proq100_whatsapp_job_bot.py --mode selfchat --dry-run   # WhatsApp Web, your own chat, no real job
  python proq100_whatsapp_job_bot.py --mode selfchat             # real jobs (asks for the ServeIT password)
  python proq100_whatsapp_job_bot.py --mode whatsapp             # messages from other people (ALLOWED_SENDERS)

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

import proq100_serveit_job as serveit_job

# ------------------------------------------------------------------ config
BOT_TITLE = "PROQ-100 WhatsApp Job Bot"
LOG_FILE = "jobs_log.xlsx"
SELF_NUMBER = "917256945437"         # your own number (with country code, no + or spaces) - used for selfchat
SELF_REPLY_UNKNOWN = False           # True = in selfchat, reply "Not a job message" when the format is wrong (for debugging)
PROFILE_DIR = Path(__file__).resolve().parent / "whatsapp_profile_proq100"   # the WhatsApp login is saved here
ANNOUNCE = True                      # in selfchat, send a "[BOT] Online / Offline" message on start/stop
BOT_MARK = "[PROQ100] "             # this bot's replies start with this, so they are not processed again
OTHER_BOT_MARKS = ("[AGDT]", "[BOT]")   # replies of the AGDT bot (and of older versions): also ignored
ALLOWED_SENDERS = [                  # only for --mode whatsapp (name or 91XXXXXXXXXX)
    # "Rahul Sharma", "919876543210",
]
DEFAULT_ASSIGN_USER = ""             # empty = jobs are not assigned unless the message has "to <user>"
REQUIRED_METER_PREFIX = "Q"          # only PROQ-100 meters (they start with Q) are accepted; "" = accept any meter
IGNORE_METER_PREFIXES = ["X"]        # AGDT meters belong to the other bot: ignored silently (no reply). [] = reply "not a PROQ-100 meter"
LOG_COLS = ["Time", "Sender", "Message", "Job type", "Substation", "Meter", "Job ID", "Status", "Remark",
            "Assigned to", "Assign status"]

KEYWORDS = {                         # first word of the message -> job type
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
    """(request, error). request=None, error=None => this is not a job message (ignore it)."""
    clean = re.sub(r"[,;\n]+", " ", text or "").strip()
    assign_to = ""
    m = ASSIGN_RE.search(clean)
    if m and not METER_RE.match(m.group(1)):               # do not treat "... to Q1065681" as a user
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
    substation = re.sub(r"\s+to$", "", " ".join(rest).strip(), flags=re.I)      # remove a leftover "to", as in "... to Q123"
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
            for i in range(self.ws.max_column + 1, len(LOG_COLS) + 1):      # add the new columns to an old log file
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
            print(f"WARNING: {self.path.name} is open in Excel, the log could not be saved.")


# ------------------------------------------------------------------ core (independent of WhatsApp)
def handle_message(text, sender, log, svc, default_user=""):
    """Builds the reply text from a message. None = send nothing."""
    req, err = parse_request(text)
    if err:
        return err
    if not req:
        return None

    user = req["assign_to"] or default_user
    prefix = REQUIRED_METER_PREFIX.upper()
    other = tuple(p.upper() for p in IGNORE_METER_PREFIXES)
    mine = [m for m in req["meters"] if not (other and m.startswith(other))]    # the other bot's meters: silent
    if not mine:
        return None
    valid = [m for m in mine if not prefix or m.startswith(prefix)]
    rejected = [m for m in mine if m not in valid]
    results = [(m, svc.create_job(req["kind"], req["substation"], m)) for m in valid]

    created = [r["job_id"] for _m, r in results if r["status"] == "created"]
    assign = svc.assign_jobs(req["kind"], created, user) if (user and created) else None

    lines = []
    for meter, res in results:
        st, sub = res["status"], res.get("substation") or req["substation"]
        shown = req["substation"]
        if serveit_job.norm_key(sub) != serveit_job.norm_key(shown):       # the site's name differs (fuzzy match) - show it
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
    for meter in rejected:                                   # not a PROQ-100 meter: never create a job for it
        lines.append(f"{meter}: not a PROQ-100 meter (must start with {prefix}) - no job created.")
        log.add(sender, text, req["kind"], req["substation"], meter, "", "Rejected",
                f"Meter does not start with {prefix}")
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
    print(">>> First time only: scan the QR code (Phone > Linked devices). The script continues once you are in...")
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
        print(f"[ignored] {title}: sender is not in the allowed list")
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
        print(f"Chat opened: '{title}'  (this should be your 'Message yourself' chat)")
    except Exception:                                    # noqa: BLE001
        print("Chat opened (could not read the title).")


def wait_chat_settled(page, quiet=3.0, max_wait=30.0):
    """WhatsApp loads the old chat history in pieces; wait until the message count stops changing."""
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
    """One pass. Handles only messages that arrived BELOW the newest message seen before (the new ones).
    Older history that gets loaded above it is ignored."""
    msgs = page.evaluate(JS_READ_MESSAGES)
    ids = [m["id"] for m in msgs]
    seen, last = state["seen"], state["last"]
    if last in ids:
        fresh = msgs[ids.index(last) + 1:]
    elif last is None:
        fresh = msgs
    else:                                                   # the anchor message is no longer on screen
        fresh = [m for m in msgs if m["id"] not in seen]
    fresh = [m for m in fresh if m["id"] not in seen]
    seen.update(ids)                                        # mark as seen first, so an error cannot cause a loop
    if ids:
        state["last"] = ids[-1]
    for m in fresh:
        text = (m["text"] or "").strip()
        if not text or text.startswith(tuple(m.strip() for m in (BOT_MARK,) + OTHER_BOT_MARKS)):
            continue                                        # the bot's own replies
        print(f"[self] {text}")
        reply = handler(text, "self")
        if not reply and SELF_REPLY_UNKNOWN:
            reply = "Not a job message. " + USAGE
        if reply:
            wa_send(page, BOT_MARK + reply)                 # starts with the bot mark, skipped on the next pass


def selfchat_loop(page, handler, poll=2.0, cycles=None, announce=False):
    print("Waiting for the chat history to load...")
    wait_chat_settled(page)
    state = selfchat_snapshot(page)
    print(f"{len(state['seen'])} old messages ignored. Now send a job message in your 'Message yourself' chat.")
    if not state["seen"]:
        print("WARNING: no messages found on screen in this chat (empty chat, or the page layout changed).")
    if announce:
        wa_send(page, BOT_MARK + "PROQ-100 bot online.")
    n, errors = 0, 0
    while cycles is None or n < cycles:
        try:
            selfchat_step(page, state, handler)
            errors = 0
        except KeyboardInterrupt:
            raise
        except Exception as exc:                                       # noqa: BLE001
            errors += 1
            print(f"poll error ({errors}): {first_line(exc)}")
            if errors >= 10:
                print("The WhatsApp page is not responding (was the window closed?). Stopping - start the bot again.")
                return
        time.sleep(poll)
        n += 1
        if cycles is None and n % 15 == 0:
            print(f"(watching the chat - {len(state['seen'])} messages on screen; send a new message)")


# ------------------------------------------------------------------ login choice
def first_line(exc):
    """First line of an exception message (never fails, even when the message is empty)."""
    lines = str(exc).splitlines()
    return lines[0] if lines else type(exc).__name__


def choose_login(cli_user, default_user, interactive, input_fn=input):
    """Which ServeIT login id to use. --user wins; otherwise ask (Enter keeps the default shown)."""
    if cli_user:
        return cli_user.strip()
    if not interactive:
        return default_user
    typed = input_fn(f"ServeIT login id [{default_user}] (press Enter to keep it): ").strip()
    return typed or default_user


# ------------------------------------------------------------------ main
def main():
    ap = argparse.ArgumentParser(description=BOT_TITLE)
    ap.add_argument("--mode", choices=["console", "selfchat", "whatsapp"], default="selfchat",
                    help="selfchat (default) = your own WhatsApp chat; console = type messages here; whatsapp = other people")
    ap.add_argument("--self-number", default=SELF_NUMBER)
    ap.add_argument("--user", default="", help="ServeIT login id (skips the question; default: FFS_USER or the default login)")
    ap.add_argument("--assign-user", default=DEFAULT_ASSIGN_USER,
                    help="assign to this user when the message has no \"to <user>\"")
    ap.add_argument("--dry-run", action="store_true", help="do not create real ServeIT jobs")
    ap.add_argument("--allow-all", action="store_true", help="(whatsapp mode) accept messages from any sender")
    a = ap.parse_args()
    print(f"=== {BOT_TITLE} ===")

    if a.mode == "whatsapp" and not ALLOWED_SENDERS and not a.allow_all:
        raise SystemExit("ALLOWED_SENDERS is empty. Add names/numbers in the script, "
                         "or (for testing only) use --allow-all.")

    log_path = serveit_job.RESULTS_DIR / LOG_FILE
    for old_log in (Path(LOG_FILE), Path(__file__).resolve().parent / LOG_FILE,
                    Path(__file__).resolve().parent / "output" / "results" / LOG_FILE):   # an older jobs_log.xlsx
        try:
            if old_log.exists() and not log_path.exists():
                old_log.replace(log_path)
                print(f"Moved the old {LOG_FILE} to {serveit_job.RESULTS_DIR}.")
        except OSError as exc:
            print(f"WARNING: could not move the old {LOG_FILE}: {first_line(exc)}")
    log = JobLog(log_path)
    print(f"Results: {serveit_job.RESULTS_DIR}\nErrors : {serveit_job.ERRORS_DIR}")
    from playwright.sync_api import sync_playwright
    with sync_playwright() as p:
        browser, sv_page, pwd = None, None, ""
        if not a.dry_run:
            default_user = serveit_job.USERNAME                      # FFS_USER if it is set, else the default login
            login_id = choose_login(a.user, default_user, sys.stdin.isatty())
            serveit_job.USERNAME = login_id                          # used by the login and by the automatic re-login
            # FFS_PASS belongs to the default login, so it is used only when that login is kept
            pwd = os.environ.get("FFS_PASS") if login_id == default_user else None
            browser = p.chromium.launch(headless=serveit_job.HEADLESS, slow_mo=serveit_job.SLOW_MO)
            ctx = browser.new_context(ignore_https_errors=True, viewport={"width": 1530, "height": 950})
            sv_page = ctx.new_page()
            sv_page.set_default_timeout(20_000)
            for attempt in range(1, 4):                              # up to 3 tries, then a clear message (no traceback)
                if not pwd:
                    if not sys.stdin.isatty():
                        raise SystemExit("Cannot ask for the ServeIT password here. Run the script in a terminal, "
                                         "or set the FFS_PASS environment variable.")
                    pwd = getpass.getpass(f"ServeIT password for {login_id}: ")
                print(f"Logging in to ServeIT as {login_id} ...")
                try:
                    serveit_job.login(sv_page, pwd)
                    break
                except Exception as exc:                             # noqa: BLE001
                    print(f"Login failed: {first_line(exc)}")
                    pwd = None
                    if attempt == 3 or not sys.stdin.isatty():
                        raise SystemExit("Could not log in to ServeIT. Check the login id and password, "
                                         "then start the bot again.")
        # the same login is used to create and assign jobs: one browser page / session for both
        assign_page, assign_pwd = sv_page, pwd
        svc = serveit_job.ServeIT(sv_page, pwd, a.dry_run, assign_page, assign_pwd)
        handler = lambda text, sender: handle_message(text, sender, log, svc, a.assign_user)   # noqa: E731

        if a.mode == "console":
            print(USAGE + "\n(press Ctrl+C to stop)")
            while True:
                try:
                    text = input("> ")
                except (KeyboardInterrupt, EOFError):
                    break
                print(handler(text, "console") or "(not a job message - ignored)")
            return

        wa_ctx = p.chromium.launch_persistent_context(str(PROFILE_DIR), headless=False)
        wa = wa_open(wa_ctx)
        try:
            if a.mode == "selfchat":
                wa_open_self(wa, a.self_number)
                print("The bot is running (selfchat). Press Ctrl+C to stop.")
                selfchat_loop(wa, handler, announce=ANNOUNCE)
            else:
                print("The bot is running. Press Ctrl+C to stop.")
                while True:
                    try:
                        busy = wa_poll_once(wa, handler, a.allow_all)
                    except Exception as e:                                         # noqa: BLE001
                        print("poll error:", first_line(e))
                        busy = False
                    time.sleep(1 if busy else 3)
        except KeyboardInterrupt:
            if a.mode == "selfchat" and ANNOUNCE:                 # best effort: tell the chat the bot is offline
                try:
                    wa_send(wa, BOT_MARK + "PROQ-100 bot offline now. Messages sent from now on will not be processed "
                                           "until the bot is started again.")
                    time.sleep(2)
                except (Exception, KeyboardInterrupt):                                 # noqa: BLE001
                    pass
            print("Stopped.")


if __name__ == "__main__":
    sys.exit(main())
