# reporter/export.py
import os
import sys
import pandas as pd
from openpyxl import load_workbook

sys.path.append(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from database.db import get_connection

TRACKER_PATH = os.path.join(
    os.path.dirname(os.path.dirname(os.path.abspath(__file__))), 
    "data", 
    "agency_leads_tracker.xlsx"
)

def export_leads_to_excel():
    """Extract leads from database and append to the Excel tracker."""
    print("\n[+] Exporting leads to Excel tracker...")
    
    # Query leads that have been emailed or have drafts ready
    conn = get_connection()
    df = pd.read_sql_query("""
        SELECT id, name, category, location, website, phone, email, 
               rating, reviews, status, audit_data
        FROM leads 
        WHERE status IN ('email_drafted', 'approved_to_send', 'emailed')
    """, conn)
    conn.close()

    if df.empty:
        print("  [!] No processed leads found to export.")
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
        "Custom Needs": "Pending review", # You can parse this from audit_data later
        "Audit Score": df["audit_data"].apply(lambda x: eval(x).get('score', 0) if x else 0),
        "Follow-up Date": "",
        "Notes": ""
    })

    # Append to existing Excel file without overwriting the styled headers
    try:
        with pd.ExcelWriter(TRACKER_PATH, engine="openpyxl", mode="a", if_sheet_exists="overlay") as writer:
            # Find the last row with data
            startrow = writer.sheets['Agency Leads'].max_row
            export_df.to_excel(writer, sheet_name="Agency Leads", startrow=startrow, index=False, header=False)
        print(f"  [✓] Successfully added {len(export_df)} leads to {TRACKER_PATH}")
    except Exception as e:
        print(f"  [✗] Failed to update Excel: {e}")

if __name__ == "__main__":
    export_leads_to_excel()