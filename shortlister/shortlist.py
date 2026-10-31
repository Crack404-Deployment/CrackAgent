import os
import sys
import json
from dotenv import load_dotenv

load_dotenv()

sys.path.append(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from database.db import get_leads_by_status, update_lead_status, get_connection

# ── CONFIG ──────────────────────────────────────────────
MIN_RATING        = 3.0
MAX_RATING        = 5.0
MIN_REVIEWS       = 50    # Increased to target established businesses with operational complexity
MAX_REVIEWS       = 5000  # Increased to capture mid-market businesses
# ────────────────────────────────────────────────────────


def get_new_leads():
    """Get all leads with status 'new' from the database."""
    conn   = get_connection()
    cursor = conn.cursor()
    cursor.execute("""
        SELECT id, name, category, address, phone, website, rating, reviews, location
        FROM leads WHERE status = 'new'
    """)
    rows = cursor.fetchall()
    conn.close()

    leads = []
    for row in rows:
        leads.append({
            "id":       row[0],
            "name":     row[1],
            "category": row[2],
            "address":  row[3],
            "phone":    row[4],
            "website":  row[5],
            "rating":   row[6],
            "reviews":  row[7],
            "location": row[8],
        })
    return leads


def pre_filter(lead: dict) -> tuple[bool, str]:
    """
    Quick rule-based filter.
    Returns (keep, reason).
    """
    # Must have a website
    if not lead["website"] or lead["website"] == "N/A":
        return False, "no website"

    # Must have a phone
    if not lead["phone"] or lead["phone"] == "N/A":
        return False, "no phone"

    # Only reject very low ratings
    try:
        rating = float(lead["rating"])
        if rating < MIN_RATING:
            return False, f"rating too low ({rating})"
    except:
        pass  # let missing ratings pass

    return True, "passed pre-filter"


def heuristic_score_lead(lead: dict) -> dict:
    """
    Rule-based scoring for custom software/ERP viability.
    Returns score (1-10) and reason.
    """
    name = lead.get('name', '').lower()
    
    try:
        reviews = int(lead.get('reviews', 0))
    except:
        reviews = 0

    # Filter out massive enterprises that already have enterprise software
    if reviews > MAX_REVIEWS:
        return {"score": 3, "reason": "Too many reviews, likely a massive enterprise with existing infrastructure", "shortlist": False}
        
    # Filter out very small/new businesses unlikely to have budget for custom ERP/Apps
    if reviews < MIN_REVIEWS:
         return {"score": 4, "reason": "Too few reviews; likely insufficient scale/budget for custom software", "shortlist": False}

    # Basic keyword filtering for massive global chains
    chain_keywords = ['walmart', 'mcdonalds', 'kfc', 'starbucks', 'subway', 'target', 'ikea', 're/max', 'century 21']
    if any(keyword in name for keyword in chain_keywords):
        return {"score": 2, "reason": "Matches known global franchise/chain using centralized software", "shortlist": False}

    # Good candidates: established local or regional businesses
    if reviews > 500:
        return {"score": 9, "reason": "Highly established mid-market business; strong candidate for ERP/automation", "shortlist": True}
    else:
        return {"score": 8, "reason": "Established local business; good candidate for web portals or mobile apps", "shortlist": True}


def update_lead_score(lead_id: int, score: int, reason: str):
    """Save score and reason to the database."""
    conn   = get_connection()
    cursor = conn.cursor()

    try:
        cursor.execute("ALTER TABLE leads ADD COLUMN ai_score INTEGER")
        cursor.execute("ALTER TABLE leads ADD COLUMN ai_reason TEXT")
        conn.commit()
    except:
        pass  # columns already exist

    cursor.execute("""
        UPDATE leads SET ai_score = ?, ai_reason = ? WHERE id = ?
    """, (score, reason, lead_id))
    conn.commit()
    conn.close()


def run_shortlister():
    """Main shortlisting pipeline."""
    leads  = get_new_leads()

    if not leads:
        print("[!] No new leads to process.")
        return

    print(f"[+] Processing {len(leads)} new leads...\n")

    shortlisted = 0
    rejected    = 0

    for lead in leads:
        name = lead['name']

        # Step 1 — Rule-based pre-filter
        keep, reason = pre_filter(lead)
        if not keep:
            update_lead_status(lead["phone"], "rejected")
            update_lead_score(lead["id"], 0, reason)
            print(f"  [✗] {name} — REJECTED ({reason})")
            rejected += 1
            continue

        # Step 2 — Heuristic scoring for software needs
        result = heuristic_score_lead(lead)
        score  = result.get("score", 0)
        reason = result.get("reason", "")
        keep   = result.get("shortlist", False)

        update_lead_score(lead["id"], score, reason)

        if keep:
            update_lead_status(lead["phone"], "approved")
            print(f"  [✓] {name} — SHORTLISTED (score: {score}) — {reason}")
            shortlisted += 1
        else:
            update_lead_status(lead["phone"], "rejected")
            print(f"  [✗] {name} — REJECTED (score: {score}) — {reason}")
            rejected += 1

    print(f"\n[DONE] {shortlisted} shortlisted, {rejected} rejected")


if __name__ == "__main__":
    run_shortlister()