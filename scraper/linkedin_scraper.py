import os
import sys
import re
import time
import sqlite3
import requests
from datetime import datetime
from urllib.parse import urlparse
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

load_dotenv()

sys.path.append(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from database.db import init_db, insert_lead

# ── ENV CONFIG ──────────────────────────────────────────────────
SERPER_API_KEY   = os.getenv("SERPER_API_KEY")
ENV_NICHE        = os.getenv("LI_TARGET_NICHE") or os.getenv("TARGET_NICHE")
ENV_LOCATION     = os.getenv("LI_TARGET_LOCATION") or os.getenv("TARGET_LOCATION")
ENV_ROLES        = os.getenv(
    "LI_TARGET_ROLES",
    "CEO,Managing Director,COO,Founder,Co-Founder,Owner",
)
MAX_LEADS        = int(os.getenv("MAX_LEADS_PER_RUN", 30))
MAX_PAGES_PER_Q  = int(os.getenv("LI_MAX_PAGES_PER_QUERY", 5))

SERPER_ENDPOINT  = "https://google.serper.dev/search"
OUTPUT_DIR       = os.path.join(
    os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "data"
)
DB_PATH          = os.path.join(OUTPUT_DIR, "leads.db")

COUNTRY_GL_MAP = {
    "united states": "us", "usa": "us", "us": "us", "america": "us",
    "united kingdom": "gb", "uk": "gb", "england": "gb",
    "canada": "ca", "australia": "au", "new zealand": "nz",
    "germany": "de", "france": "fr", "spain": "es", "italy": "it",
    "india": "in", "bangladesh": "bd", "pakistan": "pk",
    "uae": "ae", "united arab emirates": "ae", "dubai": "ae",
    "singapore": "sg", "malaysia": "my", "philippines": "ph",
    "ireland": "ie", "netherlands": "nl", "south africa": "za",
}

# Decision-maker authority tiers for scoring & validation
TOP_DECISION_ROLES = [
    "ceo", "chief executive officer", "coo", "chief operating officer",
    "managing director", "founder", "co-founder", "cofounder",
    "owner", "president", "managing partner", "broker-owner",
]
MID_DECISION_ROLES = [
    "cto", "cfo", "cmo", "vp", "vice president", "principal",
    "partner", "director", "head of", "general manager",
]

# Filter out irrelevant profiles
PROFILE_NOISE_KEYWORDS = [
    "student", "intern", "internship", "open to work", "seeking opportunities",
    "looking for my next role", "retired", "freelance web developer",
    "wordpress developer", "shopify developer", "web design agency",
    "seo agency", "digital marketing agency", "smma", "recruiter", "talent acquisition",
]

EMAIL_REGEX = re.compile(r'\b[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}\b')
PHONE_REGEX = re.compile(r'(\+?\d[\d\s\-\(\)]{8,16}\d)')
URL_REGEX   = re.compile(
    r'(?:https?://)?(?:www\.)?([a-zA-Z0-9\-]+(?:\.[a-zA-Z0-9\-]+)+(?:/[^\s"\'<>)\]]*)?)'
)

IGNORED_DOMAINS = (
    "linkedin.com", "lnkd.in", "facebook.com", "instagram.com",
    "twitter.com", "x.com", "youtube.com", "tiktok.com", "google.com",
    "apple.com", "bit.ly", "linktr.ee",
)
# ────────────────────────────────────────────────────────────────


def get_country_gl(location: str) -> str | None:
    if not location:
        return None
    return COUNTRY_GL_MAP.get(location.strip().lower())


def parse_roles(raw_roles: str | None) -> list[str]:
    text = raw_roles or ENV_ROLES
    return [r.strip() for r in text.split(",") if r.strip()]


def load_existing_from_db() -> tuple[set, set]:
    """Preload existing source_urls and phones from SQLite to skip duplicates."""
    seen_urls = set()
    seen_phones = set()

    if not os.path.exists(DB_PATH):
        return seen_urls, seen_phones

    try:
        conn = sqlite3.connect(DB_PATH)
        cur = conn.cursor()
        cur.execute("SELECT name FROM sqlite_master WHERE type='table' AND name='leads'")
        if not cur.fetchone():
            conn.close()
            return seen_urls, seen_phones

        cur.execute("PRAGMA table_info(leads)")
        cols = {row[1] for row in cur.fetchall()}

        if "source_url" in cols:
            cur.execute("SELECT source_url FROM leads WHERE source_url IS NOT NULL")
            for (url,) in cur.fetchall():
                if url:
                    seen_urls.add(url.strip().lower())

        if "phone" in cols:
            cur.execute("SELECT phone FROM leads WHERE phone IS NOT NULL")
            for (phone,) in cur.fetchall():
                if phone:
                    seen_phones.add(phone.strip())

        conn.close()
    except Exception as e:
        print(f"[!] Warning: Could not preload DB leads: {e}")

    return seen_urls, seen_phones


def extract_emails(text: str) -> list[str]:
    if not text:
        return []
    bad_exts = (".png", ".jpg", ".jpeg", ".gif", ".svg", ".webp")
    valid = []
    for email in EMAIL_REGEX.findall(text):
        e = email.lower().strip(".")
        if any(e.endswith(ext) for ext in bad_exts):
            continue
        if "example.com" in e or "linkedin.com" in e:
            continue
        if e not in valid:
            valid.append(e)
    return valid


def extract_phone(text: str) -> str | None:
    if not text:
        return None
    cleaned = re.sub(r'https?://\S+', ' ', text)
    cleaned = re.sub(
        r'\b\d[\d,\.]*\s*(?:followers|connections|likes|comments|reposts)\b',
        ' ',
        cleaned,
        flags=re.I,
    )
    for match in PHONE_REGEX.finditer(cleaned):
        candidate = match.group(1).strip()
        digits = re.sub(r'\D', '', candidate)
        if 10 <= len(digits) <= 15:
            return candidate
    return None


def extract_website(text: str) -> str:
    if not text:
        return "N/A"
    no_emails = EMAIL_REGEX.sub(" ", text)
    for match in URL_REGEX.finditer(no_emails):
        raw = match.group(0).rstrip(".,;:!?)")
        full = raw if raw.startswith("http") else "https://" + raw
        host = urlparse(full).netloc.lower().lstrip("www.")
        if not host or "." not in host:
            continue
        if host.endswith((".png", ".jpg", ".jpeg", ".pdf", ".mp4")):
            continue
        if any(host == d or host.endswith("." + d) for d in IGNORED_DOMAINS):
            continue
        return full
    return "N/A"


def serper_search(query: str, page: int = 1, gl: str | None = None) -> list[dict]:
    """Execute a single Serper organic search request."""
    headers = {
        "X-API-KEY": SERPER_API_KEY,
        "Content-Type": "application/json",
    }
    payload = {
        "q": query,
        "hl": "en",
        "num": 10,
        "page": page,
    }
    if gl:
        payload["gl"] = gl

    resp = requests.post(SERPER_ENDPOINT, headers=headers, json=payload, timeout=15)
    if resp.status_code != 200:
        print(f"  [!] Serper API Error ({resp.status_code}): {resp.text[:200]}")
        return []
    return resp.json().get("organic", [])


def extract_linkedin_profile_url(url: str) -> str:
    """Validate and canonicalize any LinkedIn personal profile URL (/in/<slug>/)."""
    if not url:
        return ""
    parsed = urlparse(url.strip())
    if "linkedin.com" not in parsed.netloc.lower():
        return ""
    parts = [p.strip() for p in parsed.path.split("/") if p.strip()]
    if len(parts) < 2 or parts[0].lower() != "in":
        return ""
    slug = parts[1].strip()
    if not slug or slug.lower() in ("dir", "pub", "search"):
        return ""
    return f"https://www.linkedin.com/in/{slug}/"


def parse_profile_title(title: str, snippet: str) -> tuple[str, str, str]:
    """
    Parse Google's LinkedIn profile title into (person_name, role, company).
    Examples:
      'John Smith - CEO - Apex Real Estate | LinkedIn'
      'Jane Doe - Managing Director at Skyline Realty | LinkedIn'
      'Michael Brown | COO, Metro Homes | LinkedIn'
    """
    cleaned = re.sub(r'\s*[\|\-–—]\s*LinkedIn.*$', '', title or "", flags=re.I).strip()
    parts = [p.strip() for p in re.split(r'\s+[\-–—\|]\s+', cleaned) if p.strip()]

    name = parts[0] if parts else "Unknown"
    role = "Decision Maker"
    company = "N/A"

    if len(parts) >= 3:
        role = parts[1]
        company = parts[2]
    elif len(parts) == 2:
        second = parts[1]
        at_split = re.split(r'\s+(?:at|@)\s+', second, maxsplit=1, flags=re.I)
        if len(at_split) == 2:
            role, company = at_split[0].strip(), at_split[1].strip()
        elif "," in second:
            c_split = second.split(",", 1)
            role, company = c_split[0].strip(), c_split[1].strip()
        else:
            role = second

    if company == "N/A" and snippet:
        exp_match = re.search(
            r'(?:Experience|at|@)\s*[:\-]?\s*([A-Z][A-Za-z0-9&\'\.\- ]{2,45}?)(?:\s*[·•\|\n\.]|$)',
            snippet,
        )
        if exp_match:
            company = exp_match.group(1).strip()

    return name, role, company


def is_profile_noise(text: str, niche: str) -> bool:
    lower = text.lower()
    niche_lower = niche.lower()
    for kw in PROFILE_NOISE_KEYWORDS:
        if kw in niche_lower:
            continue
        if re.search(r'(?<!\w)' + re.escape(kw) + r'(?!\w)', lower):
            return True
    return False


def has_target_position(role: str, text: str, target_roles: list[str]) -> bool:
    """Verify the profile actually holds one of the target or executive positions."""
    valid_roles = {r.lower() for r in target_roles} | set(TOP_DECISION_ROLES) | set(MID_DECISION_ROLES)
    haystack = f"{role} {text}".lower()
    for pos in valid_roles:
        if re.search(r'(?<!\w)' + re.escape(pos) + r'(?!\w)', haystack):
            return True
    return False


def build_decision_maker_queries(niche: str, location: str, roles: list[str]) -> list[tuple[str, str]]:
    """Build targeted site:linkedin.com/in/ queries for company position holders."""
    loc_lower = (location or "").strip().lower()
    if not loc_lower or loc_lower == "global":
        loc_clause = ""
    elif loc_lower in ("united states", "usa", "us"):
        loc_clause = '"United States"'
    else:
        loc_clause = f'"{location}"'

    primary_roles = roles[:3] if roles else ["CEO", "Managing Director", "COO"]
    secondary_roles = roles[3:] if len(roles) > 3 else ["Founder", "Co-Founder", "Owner"]

    primary_or = "(" + " OR ".join(f'"{r}"' for r in primary_roles) + ")"
    secondary_or = "(" + " OR ".join(f'"{r}"' for r in secondary_roles) + ")"
    niche_part = f'"{niche}"'
    neg = "-inurl:/dir/ -inurl:/jobs/"

    buckets = [
        (
            "Primary Position Holders",
            f'site:linkedin.com/in/ {primary_or} {niche_part} {loc_clause} {neg}',
        ),
        (
            "Secondary Executives / Founders",
            f'site:linkedin.com/in/ {secondary_or} {niche_part} {loc_clause} {neg}',
        ),
        (
            "Decision Makers with Direct Contact",
            f'site:linkedin.com/in/ {primary_or} {niche_part} ("@gmail.com" OR "email" OR ".com") {loc_clause} {neg}',
        ),
        (
            "Broader Niche Leadership",
            f'site:linkedin.com/in/ ("CEO" OR "Managing Director" OR "COO" OR "Founder" OR "Owner" OR "Managing Partner") {niche_part} {loc_clause} {neg}',
        ),
    ]
    return [(label, re.sub(r'\s+', ' ', q).strip()) for label, q in buckets]


def score_decision_maker(
    role: str,
    company: str,
    snippet: str,
    niche: str,
    email: str,
    phone: str | None,
    website: str,
) -> tuple[int, str]:
    combined = f"{role} {company} {snippet}".lower()
    score = 25
    reasons = []

    if any(r in role.lower() or r in combined for r in TOP_DECISION_ROLES):
        score += 35
        reasons.append("C-Suite / Owner Authority")
    elif any(r in role.lower() or r in combined for r in MID_DECISION_ROLES):
        score += 20
        reasons.append("Senior Decision Maker")

    if niche.lower() in combined:
        score += 15
        reasons.append(f"Niche Match ({niche})")

    if company and company != "N/A":
        score += 10

    if email:
        score += 20
        reasons.append("Direct Email")
    if phone:
        score += 15
        reasons.append("Phone Listed")
    if website and website != "N/A":
        score += 10
        reasons.append("Website Found")

    score = min(score, 100)
    reason_str = " | ".join(reasons) if reasons else "Matched Position Holder"
    return score, reason_str


def scrape_decision_makers(
    niche: str,
    location: str,
    roles: list[str],
    max_results: int,
    seen_urls: set,
    seen_phones: set,
) -> list[dict]:
    """Hunt company decision makers / position holders (CEO, Managing Director, COO, etc.) in a niche."""
    gl_code = get_country_gl(location)
    niches = [n.strip() for n in niche.split(",") if n.strip()]
    results = []
    stats = {"raw": 0, "non_profile": 0, "duplicate": 0, "noise": 0, "non_exec": 0}

    print(
        f"\n[+] LinkedIn Decision Makers | Target: {max_results} | Location: {location}"
        + (f" (gl={gl_code})" if gl_code else "")
    )
    print(f"[+] Niches: {', '.join(niches)} | Roles: {', '.join(roles)}")

    for active_niche in niches:
        if len(results) >= max_results:
            break

        buckets = build_decision_maker_queries(active_niche, location, roles)
        for idx, (label, query) in enumerate(buckets, 1):
            if len(results) >= max_results:
                break

            print(f"\n[*] [{active_niche} | {idx}/{len(buckets)} {label}] Searching...")
            b_raw, b_kept = 0, 0

            for page in range(1, MAX_PAGES_PER_Q + 1):
                if len(results) >= max_results:
                    break

                try:
                    organic = serper_search(query, page=page, gl=gl_code)
                    if not organic:
                        break

                    for item in organic:
                        if len(results) >= max_results:
                            break

                        stats["raw"] += 1
                        b_raw += 1

                        raw_link = item.get("link", "")
                        title    = item.get("title", "")
                        snippet  = item.get("snippet", "")
                        combined = f"{title} {snippet}"

                        profile_url = extract_linkedin_profile_url(raw_link)
                        if not profile_url:
                            stats["non_profile"] += 1
                            continue

                        if profile_url.lower() in seen_urls:
                            stats["duplicate"] += 1
                            continue

                        if is_profile_noise(combined, active_niche):
                            stats["noise"] += 1
                            continue

                        name, role, company = parse_profile_title(title, snippet)
                        if not has_target_position(role, combined, roles):
                            stats["non_exec"] += 1
                            continue

                        emails = extract_emails(combined)
                        email = emails[0] if emails else ""
                        phone = extract_phone(combined)
                        website = extract_website(combined)

                        if phone and phone in seen_phones:
                            stats["duplicate"] += 1
                            continue

                        score, reason = score_decision_maker(
                            role=role,
                            company=company,
                            snippet=snippet,
                            niche=active_niche,
                            email=email,
                            phone=phone,
                            website=website,
                        )

                        seen_urls.add(profile_url.lower())
                        if phone:
                            seen_phones.add(phone)

                        channel = "Email" if email else ("Phone" if phone else "LinkedIn DM")
                        lead = {
                            "name":       name,
                            "category":   f"LinkedIn | Decision Maker | {active_niche} | {role[:40]}",
                            "address":    f"{role} at {company} | {snippet[:260]}",
                            "phone":      phone,
                            "website":    website,
                            "rating":     role[:60],
                            "reviews":    company[:80],
                            "location":   location,
                            "source":     "linkedin",
                            "source_url": profile_url,
                            "email":      email,
                            "scraped_at": datetime.now().strftime("%Y-%m-%d %H:%M"),
                            "status":     "new",
                            "ai_score":   score,
                            "ai_reason":  reason,
                            # Excel helper fields
                            "_niche":     active_niche,
                            "_role":      role,
                            "_company":   company,
                            "_channel":   channel,
                            "_snippet":   snippet[:350],
                        }
                        results.append(lead)
                        b_kept += 1
                        print(f"  [{len(results)}/{max_results}] Score:{score:3d} | {name} — {role} @ {company}")

                    if len(organic) < 5:
                        break
                    time.sleep(0.4)
                except Exception as e:
                    print(f"  [!] Request error: {e}")
                    break

            print(f"  -> Summary: Scanned {b_raw} | Kept {b_kept}")

    print(
        f"[+] Decision Makers Summary -> Qualified: {len(results)} | Raw: {stats['raw']} | "
        f"Non-Profile: {stats['non_profile']} | Non-Exec: {stats['non_exec']} | "
        f"Dupes: {stats['duplicate']} | Noise: {stats['noise']}"
    )
    results.sort(key=lambda x: x.get("ai_score", 0), reverse=True)
    return results


def _style_sheet(ws, headers: list[str], rows: list[list], link_cols: list[int], score_col: int, col_widths: list[int]):
    ws.append(headers)

    header_font = Font(bold=True, color="FFFFFF", size=11)
    header_fill = PatternFill(start_color="0A66C2", end_color="0A66C2", fill_type="solid")
    alt_fill    = PatternFill(start_color="F3F6F9", end_color="F3F6F9", fill_type="solid")
    hot_fill    = PatternFill(start_color="D4EDDA", end_color="D4EDDA", fill_type="solid")
    warm_fill   = PatternFill(start_color="FFF3CD", end_color="FFF3CD", fill_type="solid")
    link_font   = Font(color="0563C1", underline="single")
    bold_font   = Font(bold=True)
    thin_border = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9"),
    )

    for cell in ws[1]:
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin_border
    ws.row_dimensions[1].height = 25

    for idx, row_vals in enumerate(rows, 1):
        ws.append(row_vals)
        row_num = idx + 1
        for col_idx in range(1, len(headers) + 1):
            cell = ws.cell(row=row_num, column=col_idx)
            cell.border = thin_border
            cell.alignment = Alignment(
                vertical="top",
                horizontal="center" if col_idx in (1, score_col) else "left",
                wrap_text=True,
            )
            if idx % 2 == 0:
                cell.fill = alt_fill

        sc = ws.cell(row=row_num, column=score_col)
        sc.font = bold_font
        score_val = row_vals[score_col - 1]
        if isinstance(score_val, (int, float)):
            if score_val >= 70:
                sc.fill = hot_fill
            elif score_val >= 45:
                sc.fill = warm_fill

        for lcol in link_cols:
            cell = ws.cell(row=row_num, column=lcol)
            val = str(cell.value or "")
            if val.startswith("http"):
                cell.hyperlink = val
                cell.font = link_font

    for col_idx, width in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{len(rows) + 1}"


def save_to_excel(decision_makers: list[dict], label: str = "linkedin") -> str:
    """Export LinkedIn decision makers to a styled Excel (.xlsx) tracker."""
    if not decision_makers:
        print("[!] No LinkedIn leads to export to Excel.")
        return ""

    os.makedirs(OUTPUT_DIR, exist_ok=True)
    slug = re.sub(r'[^a-z0-9]+', '_', (label or "linkedin").lower()).strip("_") or "linkedin"
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    filename = os.path.join(OUTPUT_DIR, f"linkedin_leads_{slug}_{timestamp}.xlsx")

    wb = Workbook()
    ws = wb.active
    ws.title = "Decision Makers"

    headers = [
        "No.", "Name", "Role / Position", "Company", "Niche",
        "Lead Score", "Best Channel", "Email", "Phone",
        "LinkedIn Profile", "Website", "Location", "Snippet / Bio",
        "Why Qualified", "Scraped At", "Status",
    ]
    rows = [
        [
            i,
            d.get("name", "N/A"),
            d.get("_role", "N/A"),
            d.get("_company", "N/A"),
            d.get("_niche", ""),
            d.get("ai_score", 0),
            d.get("_channel", "LinkedIn DM"),
            d.get("email") or "N/A",
            d.get("phone") or "N/A",
            d.get("source_url", ""),
            d.get("website", "N/A"),
            d.get("location", ""),
            d.get("_snippet", ""),
            d.get("ai_reason", ""),
            d.get("scraped_at", ""),
            "New",
        ]
        for i, d in enumerate(decision_makers, 1)
    ]
    widths = [6, 22, 24, 24, 16, 12, 14, 26, 16, 38, 28, 16, 44, 32, 18, 12]
    _style_sheet(ws, headers, rows, link_cols=[10, 11], score_col=6, col_widths=widths)

    wb.save(filename)
    print(f"[✓] Excel sheet created: {filename}")
    return filename


def scrape_and_store(
    niche: str | None = None,
    location: str | None = None,
    roles: str | None = None,
    max_results: int = MAX_LEADS,
) -> list[dict]:
    """Scrape LinkedIn company decision makers for the configured niche, store in DB, and export to Excel."""
    if not SERPER_API_KEY:
        print("[!] Error: SERPER_API_KEY is missing in .env")
        return []

    active_niche = (niche if niche is not None else ENV_NICHE) or ""
    if not active_niche.strip():
        print("[!] Error: TARGET_NICHE (or LI_TARGET_NICHE) is missing in .env")
        return []

    active_location = (location if location is not None else ENV_LOCATION) or "Global"
    role_list = parse_roles(roles)

    init_db()
    seen_urls, seen_phones = load_existing_from_db()
    print(f"[+] Preloaded DB URLs: {len(seen_urls)}")

    decision_makers = scrape_decision_makers(
        niche=active_niche,
        location=active_location,
        roles=role_list,
        max_results=max_results,
        seen_urls=seen_urls,
        seen_phones=seen_phones,
    )

    if not decision_makers:
        print("0 data collected")
        return []

    inserted = 0
    skipped = 0
    for lead in decision_makers:
        if insert_lead(lead):
            inserted += 1
        else:
            skipped += 1

    print("\n" + "=" * 60)
    print(f"[+] LinkedIn Decision Makers : {len(decision_makers)}")
    print(f"[✓] DB: {inserted} new LinkedIn leads inserted, {skipped} duplicates skipped")
    print("=" * 60)

    label = active_niche.split(",")[0].strip() or "decision_makers"
    save_to_excel(decision_makers, label=label)
    return decision_makers


if __name__ == "__main__":
    scrape_and_store(max_results=MAX_LEADS)