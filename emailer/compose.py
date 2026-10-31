import os
import sys
import json
import pandas as pd
from datetime import datetime
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

load_dotenv()

sys.path.append(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from database.db import get_connection, update_lead_status

# ── CONFIG ──────────────────────────────────────────────
AGENCY_NAME       = "Crack404"
AGENCY_WEBSITE    = "https://crack404.pythonanywhere.com/"
AGENCY_EMAIL      = "crack404websol@gmail.com"
AGENCY_WHATSAPP   = "+8801310692122"
SENDER_NAME       = "Jyoti Prokash Anidya"
DRAFTS_DIR        = os.path.join(
    os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
    "data", "drafts"
)
TRACKER_PATH      = os.path.join(
    os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
    "data", "agency_leads_tracker.xlsx"
)
# ────────────────────────────────────────────────────────


def get_report_ready_leads():
    """Get all leads with report_ready status."""
    conn   = get_connection()
    cursor = conn.cursor()
    cursor.execute("""
        SELECT id, name, category, address, phone, website,
               rating, reviews, audit_data, screenshot_path, email
        FROM leads WHERE status = 'report_ready'
    """)
    rows = cursor.fetchall()
    conn.close()

    leads = []
    for row in rows:
        audit_data = {}
        try:
            audit_data = json.loads(row[8]) if row[8] else {}
        except:
            pass
        leads.append({
            "id":              row[0],
            "name":            row[1],
            "category":        row[2],
            "address":         row[3],
            "phone":           row[4],
            "website":         row[5],
            "rating":          row[6],
            "reviews":         row[7],
            "audit":           audit_data,
            "screenshot_path": row[9],
            "email":           row[10] or "",
        })
    return leads


def generate_static_email(lead: dict) -> dict:
    """Generate a template-based cold email pitching custom software/ERPs."""
    audit  = lead["audit"]
    issues = audit.get("issues", [])
    score  = audit.get("score", 0)

    # Build issues summary highlighting operational bottlenecks
    issues_text = "\n".join([f"- {i}" for i in issues]) if issues else "- Limited automation and self-service capabilities"

    subject = f"Scaling {lead['name']}'s operations (Quick question)"

    email_body = (
        f"Hi there,\n\n"
        f"I was researching {lead['category']} businesses in your area and noticed {lead['name']} has built an excellent reputation with {lead['reviews']} reviews. "
        f"However, we recently ran a technical review of your digital presence and noticed a few bottlenecks that might be creating unnecessary administrative work for your team:\n\n"
        f"{issues_text}\n\n"
        f"We're {AGENCY_NAME}, a software development agency specializing in building custom web applications, client portals, and ERP/POS systems. "
        f"We help growing businesses like yours automate manual tasks, improve client onboarding, and build proprietary mobile apps.\n\n"
        f"I’ve attached a brief Digital Infrastructure Review we put together for your business. I'd love to offer you a quick, free consultation to discuss how a custom software solution could streamline your operations and save your team hours every week.\n\n"
        f"Let me know if you're open to a brief chat this week.\n\n"
        f"Best regards,\n"
        f"{SENDER_NAME} | {AGENCY_NAME}\n"
        f"{AGENCY_WEBSITE}\n"
        f"WhatsApp: {AGENCY_WHATSAPP}\n\n"
        f"If you'd prefer not to hear from us, just reply with 'unsubscribe' and we'll remove you immediately."
    )

    return {
        "subject":   subject,
        "body":      email_body,
        "to_name":   lead["name"],
        "to_email":  "",  # will be filled when we add email extraction
        "website":   lead["website"],
        "score":     score,
        "issues":    issues,
    }


def save_draft(lead: dict, email: dict) -> str:
    """Save email draft as a text file."""
    os.makedirs(DRAFTS_DIR, exist_ok=True)

    safe_name = lead["name"].replace(" ", "_").replace("/", "_").replace("|", "").strip("_")[:30]
    filename  = os.path.join(DRAFTS_DIR, f"{safe_name}_draft.txt")

    with open(filename, "w", encoding="utf-8", errors="replace") as f:
        f.write(f"TO      : {lead['name']}\n")
        f.write(f"WEBSITE : {lead['website']}\n")
        f.write(f"PHONE   : {lead['phone']}\n")
        f.write(f"SUBJECT : {email['subject']}\n")
        f.write(f"SCORE   : {email['score']}/100\n")
        f.write(f"ISSUES  : {', '.join(email['issues'])}\n")
        f.write(f"DATE    : {datetime.now().strftime('%Y-%m-%d %H:%M')}\n")
        f.write("\n" + "="*60 + "\n\n")
        f.write(email["body"])
        f.write("\n\n" + "="*60 + "\n")

    return filename


def save_email_to_db(lead_id: int, email: dict):
    """Save email draft data to database."""
    conn   = get_connection()
    cursor = conn.cursor()

    for col in ["email_subject", "email_body", "email_drafted_at"]:
        try:
            cursor.execute(f"ALTER TABLE leads ADD COLUMN {col} TEXT")
            conn.commit()
        except:
            pass

    cursor.execute("""
        UPDATE leads SET
            email_subject     = ?,
            email_body        = ?,
            email_drafted_at  = ?
        WHERE id = ?
    """, (
        email["subject"],
        email["body"],
        datetime.now().strftime("%Y-%m-%d %H:%M"),
        lead_id
    ))
    conn.commit()
    conn.close()


def create_excel_tracker(path: str):
    """Creates a new, styled Excel tracker file if it doesn't exist."""
    print(f"  [+] Creating new Excel tracker at {path}")
    os.makedirs(os.path.dirname(path), exist_ok=True)

    columns = [
        "ID", "Business Name", "Category", "Location", "Website", "Phone", 
        "Email", "Google Rating", "Review Count", "Status", "Custom Needs", 
        "Audit Score", "Draft File", "Report File", "Follow-up Date", "Notes"
    ]

    wb = Workbook()
    ws = wb.active
    ws.title = "Agency Leads"

    # Add headers
    ws.append(columns)

    # Style headers
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="16213E", end_color="16213E", fill_type="solid")
    thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))

    for cell in ws[1]:
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin_border

    # Adjust column widths
    column_widths = [5, 25, 15, 20, 25, 15, 25, 15, 15, 15, 20, 15, 25, 25, 15, 30]
    for i, width in enumerate(column_widths, 1):
        ws.column_dimensions[chr(64+i)].width = width

    wb.save(path)


def safe_parse_score(json_str: str) -> int:
    """Safely parse the audit_data JSON string to extract the score."""
    if not json_str:
        return 0
    try:
        data = json.loads(json_str)
        return data.get('score', 0)
    except:
        return 0


def generate_safe_name(name: str) -> str:
    """Generate the exact file name prefix used in saving."""
    return str(name).replace(" ", "_").replace("/", "_").replace("|", "").strip("_")[:30]


def export_leads_to_excel(leads_batch: list):
    """Extract processed leads from this batch and append to the Excel tracker."""
    print("\n[+] Exporting newly drafted leads to Excel tracker...")
    
    if not leads_batch:
        print("  [!] No leads in this batch to export.")
        return
        
    # Extract IDs to query the DB for the most up-to-date statuses and data
    lead_ids = [str(lead['id']) for lead in leads_batch]
    ids_str = ",".join(lead_ids)

    conn = get_connection()
    df = pd.read_sql_query(f"""
        SELECT id, name, category, location, website, phone, email, 
               rating, reviews, status, audit_data
        FROM leads 
        WHERE id IN ({ids_str})
    """, conn)
    conn.close()

    if df.empty:
        print("  [!] No processed leads found in database to export.")
        return

    # Clean up the data to match your Excel columns
    export_df = pd.DataFrame({
        "ID": df["id"],
        "Business Name": df["name"],
        "Category": df["category"],
        "Location": df["location"],
        "Website": df["website"],
        "Phone": df["phone"],
        "Email": df["email"],
        "Google Rating": df["rating"],
        "Review Count": df["reviews"],
        "Status": df["status"],
        "Custom Needs": "Pending review",
        "Audit Score": df["audit_data"].apply(safe_parse_score),
        "Draft File": df["name"].apply(lambda n: f"{generate_safe_name(n)}_draft.txt"),
        "Report File": df["name"].apply(lambda n: f"{generate_safe_name(n)}_report.pdf"),
        "Follow-up Date": "",
        "Notes": ""
    })
    
    # Create the file if it doesn't exist
    if not os.path.exists(TRACKER_PATH):
        create_excel_tracker(TRACKER_PATH)

    # Append to existing Excel file without overwriting the styled headers
    try:
        with pd.ExcelWriter(TRACKER_PATH, engine="openpyxl", mode="a", if_sheet_exists="overlay") as writer:
            # Find the last row with data
            startrow = writer.sheets['Agency Leads'].max_row
            export_df.to_excel(writer, sheet_name="Agency Leads", startrow=startrow, index=False, header=False)
        print(f"  [✓] Successfully added {len(export_df)} leads to {TRACKER_PATH}")
    except Exception as e:
        print(f"  [✗] Failed to update Excel: {e}")


def run_email_composer():
    """Main email composition pipeline."""
    leads  = get_report_ready_leads()

    if not leads:
        print("[!] No report-ready leads to compose emails for.")
        return

    print(f"[+] Composing emails for {len(leads)} leads...\n")
    processed_leads = []

    for i, lead in enumerate(leads, 1):
        name = lead["name"]
        print(f"  [{i}/{len(leads)}] Composing email: {name}")

        try:
            email = generate_static_email(lead)
            print(f"    [✓] Subject: {email['subject']}")

            # Save draft file
            draft_path = save_draft(lead, email)
            print(f"    [✓] Draft saved: {draft_path}")

            # Save to database
            save_email_to_db(lead["id"], email)

            # Auto approve if email exists, otherwise flag for manual review
            if lead["audit"].get("email"):
                update_lead_status(lead["phone"], "approved_to_send")
            else:
                update_lead_status(lead["phone"], "email_drafted")
            
            processed_leads.append(lead)

        except Exception as e:
            print(f"    [✗] Failed: {e}")

    print(f"\n[DONE] All drafts saved to: {DRAFTS_DIR}")
    
    # Run the Step 7 export
    export_leads_to_excel(processed_leads)
    
    print(f"\n[+] Run approval gate #2 to review before sending.")


if __name__ == "__main__":
    run_email_composer()