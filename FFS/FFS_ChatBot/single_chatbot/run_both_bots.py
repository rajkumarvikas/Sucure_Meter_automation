"""
PROQ-100 + AGDT WhatsApp Job Bots - run BOTH with ONE WhatsApp login   (run_both_bots.py)

Opens WhatsApp Web once (one QR scan, one window) and runs both bots in it:
    meters starting with Q  -> PROQ-100 bot  (proq100_whatsapp_job_bot.py)
    meters starting with X  -> AGDT bot      (agdt_whatsapp_job_bot.py)
Each bot keeps its own ServeIT login, its own job log and its own rules; replies are labelled
[PROQ100] and [AGDT]. Keep these 5 files in ONE folder:
    run_both_bots.py, proq100_whatsapp_job_bot.py, proq100_serveit_job.py,
    agdt_whatsapp_job_bot.py, agdt_serveit_job.py

Run:   python .\\run_both_bots.py
       python .\\run_both_bots.py --safe        (AGDT: every step runs but Save is only simulated)
       python .\\run_both_bots.py --dry-run     (no ServeIT at all, fake Job IDs - only tests WhatsApp + replies)
Stop with Ctrl+C. The WhatsApp login is saved in the folder "whatsapp_profile_both" (scan the QR code only once).
Do not run this together with the two single bots (they would fight over WhatsApp); use one or the other.
"""
import argparse
import getpass
import os
import sys
import time
from pathlib import Path

import agdt_whatsapp_job_bot as agdt
import proq100_whatsapp_job_bot as proq

TITLE = "PROQ-100 + AGDT WhatsApp Job Bots (one WhatsApp login)"
PROFILE_DIR = Path(__file__).resolve().parent / "whatsapp_profile_both"   # the one shared WhatsApp login


def open_serveit(p, bot, label, cli_user):
    """Ask for the ServeIT login of one bot, open its browser and log in (3 tries). Returns (page, password)."""
    sj = bot.serveit_job
    print(f"\n--- {label}: ServeIT login ---")
    default_user = sj.USERNAME                                   # FFS_USER if it is set, else the default login
    login_id = bot.choose_login(cli_user, default_user, sys.stdin.isatty())
    sj.USERNAME = login_id
    pwd = os.environ.get("FFS_PASS") if login_id == default_user else None
    browser = p.chromium.launch(headless=sj.HEADLESS, slow_mo=sj.SLOW_MO)
    ctx = browser.new_context(ignore_https_errors=True, viewport={"width": 1530, "height": 950})
    page = ctx.new_page()
    page.set_default_timeout(20_000)
    for attempt in range(1, 4):
        if not pwd:
            if not sys.stdin.isatty():
                raise SystemExit("Cannot ask for the ServeIT password here. Run the script in a terminal, "
                                 "or set the FFS_PASS environment variable.")
            pwd = getpass.getpass(f"ServeIT password for {login_id} ({label}): ")
        print(f"Logging in to ServeIT as {login_id} ({label}) ...")
        try:
            sj.login(page, pwd)
            return page, pwd
        except Exception as exc:                                 # noqa: BLE001
            print(f"Login failed: {agdt.first_line(exc)}")
            pwd = None
            if attempt == 3 or not sys.stdin.isatty():
                raise SystemExit(f"Could not log in to ServeIT for the {label} bot. Check the login id and "
                                 "password, then start again.")


def main():
    ap = argparse.ArgumentParser(description=TITLE)
    ap.add_argument("--self-number", default=agdt.SELF_NUMBER)
    ap.add_argument("--agdt-user", default="", help="ServeIT login id for the AGDT bot (skips the question)")
    ap.add_argument("--proq-user", default="", help="ServeIT login id for the PROQ-100 bot (skips the question)")
    ap.add_argument("--agdt-assign-user", default=agdt.DEFAULT_ASSIGN_USER,
                    help="AGDT: assign to this user when the message has no \"to <user>\"")
    ap.add_argument("--proq-assign-user", default=proq.DEFAULT_ASSIGN_USER,
                    help="PROQ-100: assign to this user when the message has no \"to <user>\"")
    ap.add_argument("--dry-run", action="store_true", help="no ServeIT at all (fake Job IDs)")
    ap.add_argument("--safe", action="store_true", help="AGDT only: run every step but only SIMULATE the Save clicks")
    a = ap.parse_args()
    print(f"=== {TITLE} ===")

    log_agdt = agdt.JobLog(agdt.serveit_job.RESULTS_DIR / agdt.LOG_FILE)
    log_proq = proq.JobLog(proq.serveit_job.RESULTS_DIR / proq.LOG_FILE)
    print(f"AGDT results     : {agdt.serveit_job.RESULTS_DIR}")
    print(f"PROQ-100 results : {proq.serveit_job.RESULTS_DIR}")

    from playwright.sync_api import sync_playwright
    with sync_playwright() as p:
        if a.dry_run:
            svc_agdt = agdt.serveit_job.ServeIT(None, "", True, False)
            svc_proq = proq.serveit_job.ServeIT(None, "", True)
            print("*** DRY RUN: no ServeIT, fake Job IDs ***")
        else:
            page_a, pwd_a = open_serveit(p, agdt, "AGDT", a.agdt_user)
            page_p, pwd_p = open_serveit(p, proq, "PROQ-100", a.proq_user)
            if agdt.serveit_job.USERNAME.strip().lower() == proq.serveit_job.USERNAME.strip().lower():
                print("\nWARNING: both bots use the same ServeIT login id. ServeIT may log one of the two windows "
                      "out. Use two different logins if you have them.")
            svc_agdt = agdt.serveit_job.ServeIT(page_a, pwd_a, False, a.safe)
            svc_proq = proq.serveit_job.ServeIT(page_p, pwd_p, False, page_p, pwd_p)
            print("\n*** AGDT: " + ("SAFE MODE - Save is only simulated" if a.safe else "REAL MODE - Save buttons WILL be clicked")
                  + " | PROQ-100: REAL MODE ***")

        h_agdt = lambda text, sender: agdt.handle_message(text, sender, log_agdt, svc_agdt, a.agdt_assign_user)   # noqa: E731
        h_proq = lambda text, sender: proq.handle_message(text, sender, log_proq, svc_proq, a.proq_assign_user)   # noqa: E731

        ctx = p.chromium.launch_persistent_context(str(PROFILE_DIR), headless=False)
        wa = agdt.wa_open(ctx)                                    # ONE WhatsApp window for both bots
        agdt.wa_open_self(wa, a.self_number)
        print("Waiting for the chat history to load...")
        agdt.wait_chat_settled(wa)
        st_agdt, st_proq = agdt.selfchat_snapshot(wa), proq.selfchat_snapshot(wa)
        print(f"{len(st_agdt['seen'])} old messages ignored. Now send job messages in your 'Message yourself' chat "
              "(Q... meters = PROQ-100, X... meters = AGDT).")
        if agdt.ANNOUNCE:
            agdt.wa_send(wa, agdt.BOT_MARK + "AGDT bot online.")
            proq.wa_send(wa, proq.BOT_MARK + "PROQ-100 bot online.")
        print("Both bots are running. Press Ctrl+C to stop.")

        n, errors = 0, 0
        try:
            while True:
                try:
                    agdt.selfchat_step(wa, st_agdt, h_agdt)
                    proq.selfchat_step(wa, st_proq, h_proq)
                    errors = 0
                except KeyboardInterrupt:
                    raise
                except Exception as exc:                          # noqa: BLE001
                    errors += 1
                    print(f"poll error ({errors}): {agdt.first_line(exc)}")
                    if errors >= 10:
                        print("The WhatsApp page is not responding (was the window closed?). "
                              "Stopping - start the bots again.")
                        break
                time.sleep(2.0)
                n += 1
                if n % 15 == 0:
                    print(f"(watching the chat - {len(st_agdt['seen'])} messages on screen; send a new message)")
        except KeyboardInterrupt:
            if agdt.ANNOUNCE:                                     # best effort: tell the chat both bots are offline
                try:
                    agdt.wa_send(wa, agdt.BOT_MARK + "AGDT bot offline now.")
                    proq.wa_send(wa, proq.BOT_MARK + "PROQ-100 bot offline now.")
                    time.sleep(2)
                except (Exception, KeyboardInterrupt):                                 # noqa: BLE001
                    pass
            print("Stopped.")


if __name__ == "__main__":
    sys.exit(main())
