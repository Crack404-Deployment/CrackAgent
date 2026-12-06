import sqlite3
import os

DB_PATH = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "data", "leads.db")


def get_connection():
    """Get a database connection."""
    os.makedirs(os.path.dirname(DB_PATH), exist_ok=True)
    return sqlite3.connect(DB_PATH)

def init_db():
    """Create the leads table and safely add any missing columns."""
    conn = get_connection()
    cursor = conn.cursor()

    cursor.execute('''
        CREATE TABLE IF NOT EXISTS leads (
            id                   INTEGER PRIMARY KEY AUTOINCREMENT,
            name                 TEXT,
            category             TEXT,
            address              TEXT,
            phone                TEXT UNIQUE,
            website              TEXT,
            rating               TEXT,
            reviews              TEXT,
            location             TEXT,
            source               TEXT DEFAULT 'google_maps',
            source_url           TEXT,
            status               TEXT DEFAULT 'new',
            email                TEXT,
            scraped_at           TEXT,
            audited_at           TEXT,
            emailed_at           TEXT,
            screenshot_path      TEXT,
            audit_data           TEXT,
            site_status          TEXT,
            email_subject        TEXT,
            email_body           TEXT,
            email_drafted_at     TEXT,
            ai_score             INTEGER,
            ai_reason            TEXT,
            custom_needs         TEXT,
            infrastructure_score INTEGER
        )
    ''')

    # Safe migration for existing databases
    new_columns = [
        ("custom_needs", "TEXT"),
        ("infrastructure_score", "INTEGER"),
        ("source", "TEXT DEFAULT 'google_maps'"),
        ("source_url", "TEXT"),
    ]

    for col_name, col_type in new_columns:
        try:
            cursor.execute(f"ALTER TABLE leads ADD COLUMN {col_name} {col_type}")
        except sqlite3.OperationalError:
            pass  # Column already exists

    # Create unique index on source_url (ignores NULLs, prevents duplicate social profiles)
    cursor.execute('''
        CREATE UNIQUE INDEX IF NOT EXISTS idx_leads_source_url
        ON leads(source_url) WHERE source_url IS NOT NULL
    ''')

    conn.commit()
    conn.close()
    print(f"[✓] Database initialized at: {DB_PATH}")

def insert_lead(business: dict):
    """
    Insert a business into the database.
    Skips if phone or source_url already exists.
    """
    conn = get_connection()
    cursor = conn.cursor()

    # Convert "N/A" or empty phone to None so SQLite UNIQUE allows multiple missing phones
    phone = business.get("phone")
    if not phone or phone == "N/A":
        phone = None

    data = {
        "name":       business.get("name", "N/A"),
        "category":   business.get("category", "N/A"),
        "address":    business.get("address", "N/A"),
        "phone":      phone,
        "website":    business.get("website", "N/A"),
        "rating":     business.get("rating", "N/A"),
        "reviews":    business.get("reviews", "N/A"),
        "location":   business.get("location", "N/A"),
        "source":     business.get("source", "google_maps"),
        "source_url": business.get("source_url"),
        "email":      business.get("email", ""),
        "scraped_at": business.get("scraped_at"),
        "status":     business.get("status", "new"),
        "ai_score":   business.get("ai_score"),
        "ai_reason":  business.get("ai_reason"),
    }

    try:
        cursor.execute('''
            INSERT INTO leads (
                name, category, address, phone, website, rating, reviews,
                location, source, source_url, email, scraped_at,
                status, ai_score, ai_reason
            )
            VALUES (
                :name, :category, :address, :phone, :website, :rating, :reviews,
                :location, :source, :source_url, :email, :scraped_at,
                :status, :ai_score, :ai_reason
            )
        ''', data)
        conn.commit()
        return True
    except sqlite3.IntegrityError:
        return False  # Duplicate phone or source_url
    finally:
        conn.close()


def update_lead_status_by_id(lead_id: int, status: str):
    """Update the status of a lead by its primary key ID."""
    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute("UPDATE leads SET status = ? WHERE id = ?", (status, lead_id))
    conn.commit()
    conn.close()

def get_all_leads():
    """Return all leads from the database."""
    conn   = get_connection()
    cursor = conn.cursor()
    cursor.execute("SELECT * FROM leads")
    rows = cursor.fetchall()
    conn.close()
    return rows


def get_leads_by_status(status: str):
    """Return leads filtered by status."""
    conn   = get_connection()
    cursor = conn.cursor()
    cursor.execute("SELECT * FROM leads WHERE status = ?", (status,))
    rows = cursor.fetchall()
    conn.close()
    return rows


def update_lead_status(phone: str, status: str):
    """Update the status of a lead by phone number."""
    conn   = get_connection()
    cursor = conn.cursor()
    cursor.execute("UPDATE leads SET status = ? WHERE phone = ?", (status, phone))
    conn.commit()
    conn.close()


def get_stats():
    """Print a quick summary of the database."""
    conn   = get_connection()
    cursor = conn.cursor()

    cursor.execute("SELECT COUNT(*) FROM leads")
    total = cursor.fetchone()[0]

    cursor.execute("SELECT status, COUNT(*) FROM leads GROUP BY status")
    by_status = cursor.fetchall()

    conn.close()

    print(f"\n[DB STATS]")
    print(f"  Total leads : {total}")
    for status, count in by_status:
        print(f"  {status:12} : {count}")


if __name__ == "__main__":
    init_db()
    get_stats()