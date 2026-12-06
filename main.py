import argparse
import asyncio
import os
import sqlite3
import sys
import time
from datetime import datetime
import schedule
from dotenv import load_dotenv

load_dotenv()

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
sys.path.append(BASE_DIR)

from auditor.audit import run_auditor
from database.db import get_stats, init_db, insert_lead
from emailer.compose import run_email_composer
from emailer.send import run_sender
from reporter.export import export_leads_to_excel
from reporter.report_generator import run_report_generator
from scraper.facebook_scraper import scrape_and_store
from scraper.linkedin_scraper import scrape_and_store as scrape_linkedin_and_store
from scraper.maps_scraper import scrape_google_maps
from shortlister.shortlist import run_shortlister

# ── CONFIG (All loaded from .env) ───────────────────────
TARGET_NICHE = os.getenv("TARGET_NICHE")
TARGET_LOCATION = os.getenv("TARGET_LOCATION")
LI_TARGET_NICHE = os.getenv("LI_TARGET_NICHE") or TARGET_NICHE
LI_TARGET_LOCATION = os.getenv("LI_TARGET_LOCATION") or TARGET_LOCATION
LI_TARGET_ROLES = os.getenv(
    "LI_TARGET_ROLES",
    "CEO,Managing Director,COO,Founder,Co-Founder,Owner",
)
MAX_RESULTS = int(os.getenv("MAX_LEADS_PER_RUN", 30))
RUN_TIME = "09:00"  # run daily at 9am
DB_PATH = os.path.join(BASE_DIR, "data", "leads.db")
# ────────────────────────────────────────────────────────


def _prompt_date_filter(platform_label: str) -> str:
    date_options = {
        "1": "hour",
        "2": "day",
        "3": "week",
        "4": "month",
        "5": "year",
        "6": "all",
    }
    print(f"\nSelect {platform_label} post date range:")
    print("  [1] Last Hour")
    print("  [2] Last Day")
    print("  [3] Last Week")
    print("  [4] Last Month (recommended for more leads)")
    print("  [5] Last Year")
    print("  [6] All Time")

    d_choice = input("Enter choice (1-6, press Enter for Month): ").strip().lower()
    if not d_choice:
        return "month"
    if d_choice in date_options:
        return date_options[d_choice]
    if d_choice in date_options.values():
        return d_choice
    print("[!] Invalid choice, defaulting to 'month'.")
    return "month"


def choose_source_and_options(
    cli_source: str = None,
    cli_date: str = None,
) -> tuple[str, str]:
    """Prompt the user to choose source and date filter (Facebook only) when not passed."""
    source = cli_source
    date_filter = cli_date

    if not source:
        print("\n" + "=" * 45)
        print("  Select Lead Source to Scrape")
        print("=" * 45)
        print("  [1] Google Maps")
        print("  [2] Facebook")
        print("  [3] LinkedIn (Decision Makers)")
        print("=" * 45)

        while True:
            choice = input("Enter your choice (1, 2, or 3): ").strip().lower()
            if choice in ("1", "google", "google_maps", "maps"):
                source = "google_maps"
                break
            elif choice in ("2", "fb", "facebook"):
                source = "facebook"
                break
            elif choice in ("3", "li", "linkedin"):
                source = "linkedin"
                break
            print("[!] Invalid choice. Please enter 1 (Google Maps), 2 (Facebook), or 3 (LinkedIn).")

    if source == "facebook" and not date_filter:
        date_filter = _prompt_date_filter("Facebook")

    return source, (date_filter or "month")


async def scrape_phase(
    source: str = "google_maps",
    date_filter: str = "week",
):
    """Phase 1 — Scrape leads from the selected source only and store in DB."""
    print("\n" + "=" * 60)
    print(f"  PHASE 1 — Scraping ({source.upper()})")
    print("=" * 60)

    init_db()

    if source == "facebook":
        print(f"\n[+] Scraping Facebook Buyer-Intent Posts (Date filter: {date_filter})")
        scrape_and_store(
            location=TARGET_LOCATION or "",
            max_results=MAX_RESULTS,
            date_filter=date_filter,
        )
        get_stats()
        return
    elif source == "linkedin":
        if not LI_TARGET_NICHE:
            print("[!] Error: TARGET_NICHE (or LI_TARGET_NICHE) is missing in the .env file.")
            return
        print(
            f"\n[+] Scraping LinkedIn Decision Makers: {LI_TARGET_NICHE} "
            f"({LI_TARGET_LOCATION or 'Global'}) | Roles: {LI_TARGET_ROLES}"
        )
        scrape_linkedin_and_store(
            niche=LI_TARGET_NICHE,
            location=LI_TARGET_LOCATION,
            roles=LI_TARGET_ROLES,
            max_results=MAX_RESULTS,
        )
        get_stats()
        return
    elif source == "google_maps":
        if not TARGET_NICHE or not TARGET_LOCATION:
            print("[!] Error: TARGET_NICHE or TARGET_LOCATION is missing in the .env file.")
            return
        print(f"\n[+] Scraping Google Maps: {TARGET_NICHE} in {TARGET_LOCATION}")
        data = scrape_google_maps(TARGET_NICHE, TARGET_LOCATION, MAX_RESULTS)
    else:
        print(f"[!] Unknown source: {source}")
        return

    if not data:
        print("0 data collected")
    else:
        inserted = 0
        skipped = 0
        for business in data:
            if insert_lead(business):
                inserted += 1
            else:
                skipped += 1

        print(f"[✓] {inserted} new, {skipped} duplicates skipped")

    get_stats()


def run_pipeline(
    source: str = "google_maps",
    date_filter: str = "week",
):
    """Run the full agent pipeline."""
    print("\n" + "=" * 60)
    print(f"  EXFORGE AGENT — {datetime.now().strftime('%Y-%m-%d %H:%M')}")
    print("=" * 60)

    # ── Phase 1: Scrape ──
    asyncio.run(scrape_phase(source, date_filter))

    # Social leads stop here: already stored in DB and exported to Excel.
    if source in ("facebook", "linkedin"):
        print(f"\n  CYCLE COMPLETE — {datetime.now().strftime('%Y-%m-%d %H:%M')}")
        return

    # ── Phase 2: AI Shortlist ──
    print("\n" + "=" * 60)
    print("  PHASE 2 — AI Shortlisting")
    print("=" * 60)
    run_shortlister()

    # ── Phase 3: Website Audit ──
    print("\n" + "=" * 60)
    print("  PHASE 3 — Website Auditor")
    print("=" * 60)
    asyncio.run(run_auditor())

    # ── Phase 4: Report Generation ──
    print("\n" + "=" * 60)
    print("  PHASE 4 — Report Generator")
    print("=" * 60)
    run_report_generator()

    # ── Phase 5: Email Composition ──
    print("\n" + "=" * 60)
    print("  PHASE 5 — Email Composer")
    print("=" * 60)
    run_email_composer()

    # ── Phase 6: Send Emails ──
    print("\n" + "=" * 60)
    print("  PHASE 6 — Sending Emails")
    print("=" * 60)
    run_sender()

    # ── Phase 7: Export ──
    print("\n" + "=" * 60)
    print("  PHASE 7 — Exporting to Excel Tracker")
    print("=" * 60)
    export_leads_to_excel()

    print("\n" + "=" * 60)
    print(f"  CYCLE COMPLETE — {datetime.now().strftime('%Y-%m-%d %H:%M')}")
    print("=" * 60)
    get_stats()


def get_emails_sent_today() -> int:
    """Return how many emails were sent today."""
    os.makedirs(os.path.dirname(DB_PATH), exist_ok=True)
    conn = sqlite3.connect(DB_PATH)
    cursor = conn.cursor()

    try:
        cursor.execute("""
            SELECT COUNT(*) FROM leads
            WHERE status = 'emailed'
            AND date(emailed_at) = date('now')
        """)
        count = cursor.fetchone()[0]
    except sqlite3.OperationalError:
        count = 0

    conn.close()
    return count


def run_until_target(
    target: int = 30,
    source: str = "google_maps",
    date_filter: str = "week",
):
    """Keep running pipeline cycles until target emails sent today."""
    if source in ("facebook", "linkedin"):
        run_pipeline(source, date_filter)
        return

    print(f"\n[+] Target: {target} emails today (Source: {source})")

    max_cycles = 10  # safety limit
    cycle = 0

    while cycle < max_cycles:
        sent_today = get_emails_sent_today()
        print(f"\n[+] Emails sent today: {sent_today}/{target}")

        if sent_today >= target:
            print(f"[✓] Target reached — {sent_today} emails sent today!")
            break

        remaining = target - sent_today
        print(f"[+] Need {remaining} more — starting cycle {cycle + 1}...")

        run_pipeline(source, date_filter)
        cycle += 1

        sent_today = get_emails_sent_today()
        if sent_today >= target:
            print(f"\n[✓] Target reached — {sent_today} emails sent today!")
            break

        print(f"\n[+] Cycle {cycle} done. Sent today: {sent_today}/{target}")
        print("[+] Waiting 60 seconds before next cycle...")
        time.sleep(60)

    if cycle >= max_cycles:
        print(f"\n[!] Max cycles ({max_cycles}) reached. Sent today: {get_emails_sent_today()}")

    get_stats()


def start_scheduler(
    source: str = "google_maps",
    date_filter: str = "week",
):
    """Schedule the pipeline to run daily."""
    print(f"[+] Scheduler started — running daily at {RUN_TIME} (Source: {source})")
    print("[+] Press Ctrl+C to stop\n")

    schedule.every().day.at(RUN_TIME).do(
        run_pipeline,
        source=source,
        date_filter=date_filter,
    )

    print("[+] Running pipeline now...\n")
    run_pipeline(source, date_filter)

    while True:
        schedule.run_pending()
        time.sleep(60)


def show_sent_emails():
    """Display all emailed leads from the database."""
    if not os.path.exists(DB_PATH):
        print("[!] No database found yet.")
        return

    conn = sqlite3.connect(DB_PATH)
    cursor = conn.cursor()
    cursor.execute("SELECT name, email, website, emailed_at FROM leads WHERE status='emailed'")
    rows = cursor.fetchall()
    conn.close()

    print(f"\n{'=' * 60}")
    print(f"  EMAILS SENT — {len(rows)} total")
    print(f"{'=' * 60}")
    for row in rows:
        print(f"  Date    : {row[3]}")
        print(f"  Name    : {row[0]}")
        print(f"  Email   : {row[1]}")
        print(f"  Website : {row[2]}")
        print()


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="ExForge Lead Gen Agent")
    parser.add_argument("--now", action="store_true", help="Run pipeline once immediately")
    parser.add_argument("--target", type=int, default=30, help="Target emails per day (default: 30)")
    parser.add_argument("--schedule", action="store_true", help="Run on daily schedule")
    parser.add_argument("--scrape", action="store_true", help="Run scraper only")
    parser.add_argument("--shortlist", action="store_true", help="Run shortlister only")
    parser.add_argument("--audit", action="store_true", help="Run auditor only")
    parser.add_argument("--report", action="store_true", help="Run report generator only")
    parser.add_argument("--compose", action="store_true", help="Run email composer only")
    parser.add_argument("--send", action="store_true", help="Run email sender only")
    parser.add_argument("--sent", action="store_true", help="Show all sent emails")
    parser.add_argument(
        "--source",
        type=str,
        default=None,
        choices=["google_maps", "facebook", "linkedin"],
        help="Lead source to scrape (if omitted, prompts interactively)",
    )
    parser.add_argument(
        "--date",
        type=str,
        default=None,
        choices=["hour", "day", "week", "month", "year", "all"],
        help="Date filter for Facebook posts",
    )
    args = parser.parse_args()

    try:
        if args.schedule:
            src, dt = choose_source_and_options(args.source, args.date)
            start_scheduler(src, dt)
        elif args.now:
            src, dt = choose_source_and_options(args.source, args.date)
            run_until_target(args.target, src, dt)
        elif args.scrape:
            src, dt = choose_source_and_options(args.source, args.date)
            asyncio.run(scrape_phase(src, dt))
        elif args.shortlist:
            run_shortlister()
        elif args.audit:
            asyncio.run(run_auditor())
        elif args.report:
            run_report_generator()
        elif args.compose:
            run_email_composer()
        elif args.send:
            run_sender()
        elif args.sent:
            show_sent_emails()
        else:
            print("ExForge Lead Gen Agent")
            print("\nUsage:")
            print("  python main.py --scrape                        # interactive source menu")
            print("  python main.py --scrape --source linkedin      # scrape LinkedIn decision makers from .env niche")
            print("  python main.py --scrape --source facebook")
            print("  python main.py --scrape --source google_maps")
            print("  python main.py --now                           # run full pipeline")
            print("  python main.py --schedule --source linkedin    # run daily at 9am")
            print("  python main.py --shortlist | --audit | --report | --compose | --send | --sent")
    except KeyboardInterrupt:
        print("\n[!] Stopped by user.")