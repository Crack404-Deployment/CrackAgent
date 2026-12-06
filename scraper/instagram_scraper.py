import os
import sys
import re
import csv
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

# ── ENV CONFIG (Matches your .env — no hardcoded API key or default niche) ──
SERPER_API_KEY  = os.getenv("SERPER_API_KEY")
ENV_NICHE       = os.getenv("TARGET_NICHE")
ENV_LOCATION    = os.getenv("TARGET_LOCATION")
MAX_LEADS       = int(os.getenv("MAX_LEADS_PER_RUN", 30))

# Standard Serper search endpoint & scraper tuning
SERPER_ENDPOINT = "https://google.serper.dev/search"
MAX_PAGES_PER_Q = int(os.getenv("IG_MAX_PAGES_PER_QUERY", 5))
MIN_FOLLOWERS   = int(os.getenv("IG_MIN_FOLLOWERS", 500))
MAX_FOLLOWERS   = int(os.getenv("IG_MAX_FOLLOWERS", 150000))
ENRICH_LINKS    = os.getenv("IG_ENRICH_LINKS", "true").strip().lower() == "true"

OUTPUT_DIR      = os.path.join(
    os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "data"
)
DB_PATH         = os.path.join(OUTPUT_DIR, "leads.db")

# Map common country names in TARGET_LOCATION to Serper `gl` country codes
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

# Reserved Instagram paths that are NOT user/business profiles
RESERVED_IG_PATHS = {
    "p", "reel", "reels", "explore", "stories", "tv", "accounts",
    "about", "directory", "legal", "developer", "popular", "tags",
    "locations", "channel", "direct", "nametag", "challenge",
    "privacy", "terms", "web", "shop", "lite", "api", "instagram",
    "graphql", "oauth", "download", "press", "blog", "safety",
}

# Valid sub-paths that can appear right after a username: instagram.com/<handle>/<subpath>/
USER_SUBPATHS = {
    "p", "reel", "reels", "tagged", "channel", "tv",
    "followers", "following", "guide", "guides", "saved",
}

# Link-in-bio aggregators (strong signal that the business lacks a custom site/funnel)
LINK_AGGREGATOR_DOMAINS = (
    "linktr.ee", "beacons.ai", "bio.site", "linkin.bio", "carrd.co",
    "taplink.cc", "campsite.bio", "milkshake.app", "stan.store",
    "hoo.be", "lnk.bio", "shor.by", "flow.page", "solo.to", "msha.ke",
)

WHATSAPP_DOMAINS = ("wa.me", "api.whatsapp.com", "chat.whatsapp.com")

# Domains to ignore when extracting a business's real website from a Linktree/bio
IGNORED_EXTERNAL_DOMAINS = (
    "instagram.com", "facebook.com", "fb.com", "twitter.com", "x.com",
    "tiktok.com", "youtube.com", "youtu.be", "linkedin.com", "pinterest.com",
    "snapchat.com", "threads.net", "spotify.com", "apple.com", "google.com",
    "maps.google.com", "goo.gl", "amazon.com", "amzn.to", "yelp.com",
    "linktr.ee", "beacons.ai", "bio.site", "linkin.bio", "carrd.co",
    "w3.org", "schema.org", "cloudflare.com", "gravatar.com",
)

# Competing agencies, meme/fan pages, job boards, and spam to filter out
NOISE_KEYWORDS = [
    "web developer", "web design agency", "software agency", "digital marketing agency",
    "smma", "seo agency", "social media manager", "freelance developer",
    "wordpress developer", "shopify expert", "ai automation agency",
    "meme page", "memes", "fan page", "fan account", "parody",
    "daily quotes", "motivational quotes", "news portal", "job vacancy",
    "now hiring", "recruiter", "staffing agency", "onlyfans", "18+",
    "crypto signals", "forex signals", "betting tips",
]

# Pain-signal phrases detected in Instagram bios
DM_ORDER_SIGNALS = [
    "dm to order", "dm for order", "dm for orders", "order via dm",
    "dm to buy", "dm to shop", "dm for price", "dm for prices",
    "whatsapp to order", "order via whatsapp", "whatsapp for order",
    "inbox to order", "message to order",
]

MANUAL_BOOKING_SIGNALS = [
    "dm to book", "dm for booking", "dm for bookings", "dm for appointment",
    "book via dm", "book via whatsapp", "whatsapp to book",
    "text to book", "call to book", "dm us to book", "dm for appointments",
]

EMAIL_REGEX = re.compile(r'\b[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}\b')
URL_REGEX   = re.compile(
    r'(?:https?://)?(?:www\.)?([a-zA-Z0-9\-]+(?:\.[a-zA-Z0-9\-]+)+(?:/[^\s"\'<>)\]]*)?)'
)
PHONE_REGEX = re.compile(r'(\+?\d[\d\s\-\(\)]{8,16}\d)')

BROWSER_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept-Language": "en-US,en;q=0.9",
}
# ────────────────────────────────────────────────────────────────


def validate_env_config(niche: str | None, location: str | None) -> tuple[list[str], str] | None:
    """
    Validate that SERPER_API_KEY, TARGET_NICHE, and TARGET_LOCATION exist in .env.
    Never falls back to hardcoded defaults.
    """
    missing = []
    if not SERPER_API_KEY:
        missing.append("SERPER_API_KEY")

    raw_niche = (niche if niche is not None else ENV_NICHE) or ""
    niches = [n.strip() for n in raw_niche.split(",") if n.strip()]
    if not niches:
        missing.append("TARGET_NICHE")

    raw_location = (location if location is not None else ENV_LOCATION) or ""
    loc = raw_location.strip()
    if not loc:
        missing.append("TARGET_LOCATION")

    if missing:
        print("[!] Error: Missing required configuration in .env:")
        for item in missing:
            print(f"    - {item}")
        return None

    return niches, loc


def get_country_gl(location: str) -> str | None:
    """Resolve Serper's `gl` country code from TARGET_LOCATION when it matches a country."""
    return COUNTRY_GL_MAP.get(location.strip().lower())


def build_search_queries(niche: str, location: str) -> list[tuple[str, str]]:
    """
    Build high-yield Instagram profile search queries.
    When location is a whole country (like 'United States'), avoid forcing the literal
    country name in every query because businesses usually write their city/state
    and Serper's `gl` parameter handles country targeting.
    """
    loc_lower = location.strip().lower()
    is_country = loc_lower in COUNTRY_GL_MAP

    if loc_lower == "global":
        loc_clause = ""
    elif loc_lower in ("united states", "usa", "us"):
        loc_clause = '("USA" OR "US" OR "CA" OR "TX" OR "NY" OR "FL")'
    elif is_country:
        loc_clause = f'"{location}"'
    else:
        # Specific city/state/region
        loc_clause = f'"{location}"'

    niche_part = f'"{niche}"'
    profile_sig = '"Followers" "Posts"'
    neg_explore = "-inurl:/explore/ -inurl:/locations/ -inurl:/popular/"

    buckets = [
        (
            "Direct Business Profiles",
            f'site:instagram.com {niche_part} {profile_sig} "Instagram photos and videos" {neg_explore}',
        ),
        (
            "Location-Matched Profiles",
            f'site:instagram.com {niche_part} {loc_clause} {profile_sig} {neg_explore}',
        ),
        (
            "Link-in-Bio Profiles",
            f'site:instagram.com {niche_part} ("linktr.ee" OR "beacons.ai" OR "bio.site" OR "link in bio") {profile_sig} {neg_explore}',
        ),
        (
            "Direct Email / Contact Profiles",
            f'site:instagram.com {niche_part} ("@gmail.com" OR "email" OR "call" OR "book" OR "appointment") {profile_sig} {neg_explore}',
        ),
        (
            "DM Booking / Order Profiles",
            f'site:instagram.com {niche_part} ("DM to book" OR "DM for appointment" OR "DM to order" OR "WhatsApp") {neg_explore}',
        ),
    ]
    return [(label, re.sub(r'\s+', ' ', q).strip()) for label, q in buckets]


def _is_valid_handle(candidate: str) -> bool:
    """Validate that a candidate string is a real Instagram username."""
    if not candidate:
        return False
    h = candidate.strip().lower().lstrip("@").strip(".")
    if not h or h in RESERVED_IG_PATHS:
        return False
    if h.isdigit():
        return False
    return bool(re.match(r'^[a-z0-9._]{1,30}$', h))


def extract_instagram_handle(url: str, title: str = "", snippet: str = "") -> str:
    """
    Extract an Instagram handle from:
    1. Direct profile URLs:        instagram.com/<handle>/
    2. Multi-segment user URLs:    instagram.com/<handle>/reels/, /<handle>/p/<id>/, /<handle>/reel/<id>/
    3. Post/Reel URLs + metadata:  instagram.com/p/<id>/ using (@handle) or 'comments - handle on'
    """
    if not url:
        return ""

    parsed = urlparse(url.strip())
    if "instagram.com" not in parsed.netloc.lower():
        return ""

    parts = [p.strip() for p in parsed.path.split("/") if p.strip()]
    if not parts:
        return ""

    first = parts[0].lower()

    # Case 1: Direct profile URL -> instagram.com/<handle>/
    if len(parts) == 1:
        return first if _is_valid_handle(first) else ""

    # Case 2: Profile-prefixed URL -> instagram.com/<handle>/reels/ or /<handle>/p/<shortcode>/
    if first not in RESERVED_IG_PATHS and parts[1].lower() in USER_SUBPATHS:
        return first if _is_valid_handle(first) else ""

    # Case 3: Post/Reel URL without username in path -> extract handle from title or snippet
    if first in ("p", "reel", "reels", "tv"):
        combined = f"{title} {snippet}"

        # Pattern A: "Business Name (@handle) • Instagram ..."
        at_match = re.search(r'\(@([a-zA-Z0-9._]{1,30})\)', combined)
        if at_match and _is_valid_handle(at_match.group(1)):
            return at_match.group(1).lower()

        # Pattern B: "123 likes, 4 comments - handle_name on March 12, 2025:"
        meta_match = re.search(
            r'comments\s*[-–—]\s*([a-zA-Z0-9._]{1,30})\s+on\b',
            combined,
            flags=re.IGNORECASE,
        )
        if meta_match and _is_valid_handle(meta_match.group(1)):
            return meta_match.group(1).lower()

        # Pattern C: "handle_name on Instagram:"
        on_ig_match = re.search(
            r'^([a-zA-Z0-9._]{1,30})\s+on\s+Instagram',
            title.strip(),
            flags=re.IGNORECASE,
        )
        if on_ig_match and _is_valid_handle(on_ig_match.group(1)):
            return on_ig_match.group(1).lower()

    return ""


def canonical_ig_url(handle: str) -> str:
    """Standardized profile URL used as `source_url` for SQLite deduplication."""
    return f"https://www.instagram.com/{handle.lower()}/"


def clean_display_name(title: str, handle: str) -> str:
    """Clean search title into a readable business name."""
    if not title:
        return handle
    cleaned = re.sub(r'\s*\(@[^)]+\).*$', '', title)
    cleaned = re.sub(r'\s*[•\|\-]\s*Instagram.*$', '', cleaned, flags=re.IGNORECASE)
    cleaned = re.sub(r'\s+on\s+Instagram.*$', '', cleaned, flags=re.IGNORECASE)
    cleaned = cleaned.strip(" -|•:")
    return cleaned if cleaned else handle


def parse_followers(text: str) -> tuple[int | None, str]:
    """Parse follower counts from snippets (e.g. '12.4K Followers', '2,350 Followers')."""
    if not text:
        return None, "Unknown"

    match = re.search(
        r'(\d+(?:,\d{3})*(?:\.\d+)?)\s*([KMB])?\s+followers\b',
        text,
        flags=re.IGNORECASE,
    )
    if not match:
        return None, "Unknown"

    raw_num = match.group(1)
    suffix = (match.group(2) or "").upper()

    try:
        if suffix:
            num = float(raw_num.replace(",", ""))
            multiplier = {"K": 1_000, "M": 1_000_000, "B": 1_000_000_000}[suffix]
            count = int(num * multiplier)
            display = f"{raw_num}{suffix}"
        else:
            count = int(raw_num.replace(",", "").split(".")[0])
            display = f"{count:,}"
        return count, display
    except ValueError:
        return None, "Unknown"


def is_noise_profile(text: str) -> bool:
    """Filter out competing agencies, meme/fan accounts, and spam."""
    lower = text.lower()
    for kw in NOISE_KEYWORDS:
        if re.search(r'(?<!\w)' + re.escape(kw) + r'(?!\w)', lower):
            return True
    return False


def extract_emails(text: str) -> list[str]:
    """Extract clean business/contact emails while skipping junk asset filenames."""
    if not text:
        return []
    found = EMAIL_REGEX.findall(text)
    valid = []
    bad_exts = (".png", ".jpg", ".jpeg", ".gif", ".svg", ".webp", ".css", ".js")
    for email in found:
        e = email.lower().strip(".")
        if any(e.endswith(ext) for ext in bad_exts):
            continue
        if "example.com" in e or "sentry.io" in e or "instagram.com" in e:
            continue
        if e not in valid:
            valid.append(e)
    return valid


def extract_phone(text: str) -> str | None:
    """Extract a plausible phone/WhatsApp number, or return None."""
    if not text:
        return None
    cleaned = re.sub(r'https?://\S+', ' ', text)
    cleaned = re.sub(r'\b\d[\d,\.]*\s*(?:followers|following|posts|likes|comments)\b', ' ', cleaned, flags=re.IGNORECASE)

    for match in PHONE_REGEX.finditer(cleaned):
        candidate = match.group(1).strip()
        digits = re.sub(r'\D', '', candidate)
        if 10 <= len(digits) <= 15:
            return candidate
    return None


def extract_external_urls(text: str) -> tuple[str, str, str]:
    """Scan text for external URLs and categorize into (business_website, link_in_bio, whatsapp_url)."""
    if not text:
        return "", "", ""

    business_site = ""
    link_in_bio = ""
    whatsapp_url = ""
    no_emails = EMAIL_REGEX.sub(" ", text)

    for match in URL_REGEX.finditer(no_emails):
        raw = match.group(0).rstrip(".,;:!?)")
        full = raw if raw.startswith("http") else "https://" + raw
        host = urlparse(full).netloc.lower().lstrip("www.")
        if not host or "." not in host:
            continue
        if host.endswith((".png", ".jpg", ".jpeg", ".pdf", ".mp4", ".html", ".php")):
            continue

        if any(host == d or host.endswith("." + d) for d in WHATSAPP_DOMAINS):
            if not whatsapp_url:
                whatsapp_url = full
            continue

        if any(host == d or host.endswith("." + d) for d in LINK_AGGREGATOR_DOMAINS):
            if not link_in_bio:
                link_in_bio = full
            continue

        if any(host == d or host.endswith("." + d) for d in IGNORED_EXTERNAL_DOMAINS):
            continue

        if not business_site:
            business_site = full

    return business_site, link_in_bio, whatsapp_url


def enrich_external_page(url: str, is_aggregator: bool = False) -> dict:
    """Fetch an off-Instagram Linktree/business page to uncover email, WhatsApp, and real website."""
    info = {
        "email": "",
        "phone": None,
        "discovered_website": "",
        "whatsapp_url": "",
    }
    if not ENRICH_LINKS or not url or "instagram.com" in url.lower():
        return info

    try:
        resp = requests.get(url, headers=BROWSER_HEADERS, timeout=6, allow_redirects=True)
        if resp.status_code >= 400:
            return info

        html = resp.text[:150_000]
        mailto_emails = re.findall(
            r'mailto:([A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,})',
            html,
            re.I,
        )
        all_emails = extract_emails(" ".join(mailto_emails) + " " + html)
        if all_emails:
            info["email"] = all_emails[0]

        wa_match = re.search(
            r'https?://(?:api\.)?(?:wa\.me|whatsapp\.com/send\?phone=)/?(\+?\d{10,15})',
            html,
            re.I,
        )
        if wa_match:
            info["whatsapp_url"] = wa_match.group(0)
            info["phone"] = "+" + wa_match.group(1).lstrip("+")

        if is_aggregator:
            hrefs = re.findall(r'href=["\'](https?://[^"\']+)["\']', html, re.I)
            site, _, wa = extract_external_urls(" ".join(hrefs))
            if site:
                info["discovered_website"] = site
            if wa and not info["whatsapp_url"]:
                info["whatsapp_url"] = wa
    except Exception:
        pass

    return info


def score_and_diagnose_lead(
    bio: str,
    followers: int | None,
    website: str,
    link_in_bio: str,
    email: str,
    phone: str | None,
    whatsapp_url: str,
) -> tuple[int, str, str, str]:
    """Score the Instagram lead (0-100) based on ExForge buying signals."""
    bio_lower = (bio or "").lower()
    score = 20
    pains = []

    has_dm_order = any(sig in bio_lower for sig in DM_ORDER_SIGNALS)
    has_manual_booking = any(sig in bio_lower for sig in MANUAL_BOOKING_SIGNALS)

    if has_dm_order:
        score += 30
        pains.append("Manual DM/WhatsApp Ordering")

    if has_manual_booking:
        score += 25
        pains.append("Manual DM Booking")

    if link_in_bio and not website:
        score += 25
        pains.append("Link-in-Bio Only (No Custom Site)")
    elif not website and not link_in_bio:
        score += 20
        pains.append("No Website Listed")
    elif website:
        score += 10
        pains.append("Has Website (Audit Candidate)")

    if email:
        score += 20
    if phone or whatsapp_url:
        score += 15

    if followers is not None:
        if 1_000 <= followers <= 100_000:
            score += 15
        elif 500 <= followers < 1_000:
            score += 8

    score = min(score, 100)
    primary_pain = pains[0] if pains else "Growth & Automation Opportunity"

    if has_dm_order:
        pitch = "Offer an automated e-commerce store + AI DM/WhatsApp order bot to convert buyers 24/7 without manual replies."
    elif has_manual_booking:
        pitch = "Offer a branded booking website + automated calendar & reminder CRM to eliminate manual DM scheduling."
    elif link_in_bio and not website:
        pitch = "Offer a high-converting custom website & lead funnel to replace their generic Linktree page."
    elif not website:
        pitch = "Offer a modern business website + lead capture & WhatsApp automation to turn IG traffic into booked clients."
    else:
        pitch = "Run a website speed/UX audit and pitch a high-converting redesign, custom CRM, or AI lead automation."

    channels = []
    if email:
        channels.append("Email")
    if whatsapp_url or phone:
        channels.append("WhatsApp/Phone")
    best_channel = " + ".join(channels) if channels else "IG DM"

    return score, primary_pain, best_channel, pitch


def load_existing_instagram_from_db() -> tuple[set, set]:
    """Preload existing source_urls and phones from SQLite to skip duplicates immediately."""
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
        print(f"[!] Warning: Could not preload DB leads for deduplication: {e}")

    return seen_urls, seen_phones


def scrape_instagram(
    niche: str | None = None,
    location: str | None = None,
    max_results: int = MAX_LEADS,
) -> list[dict]:
    """
    Discover, enrich, score, and return qualified Instagram business leads
    strictly using SERPER_API_KEY, TARGET_NICHE, and TARGET_LOCATION from .env.
    """
    validated = validate_env_config(niche, location)
    if not validated:
        return []

    niches_to_run, loc_label = validated
    gl_code = get_country_gl(loc_label)

    headers = {
        "X-API-KEY": SERPER_API_KEY,
        "Content-Type": "application/json",
    }

    seen_urls, seen_phones = load_existing_instagram_from_db()
    results = []
    skipped_url_samples = []

    stats = {
        "raw": 0,
        "non_profile": 0,
        "duplicate": 0,
        "noise": 0,
        "follower_range": 0,
        "enriched": 0,
    }

    print(f"[+] Instagram Lead Hunter | Target: {max_results} leads | Location: {loc_label}" + (f" (gl={gl_code})" if gl_code else ""))
    print(f"[+] Niches (.env): {', '.join(niches_to_run)} | Followers: {MIN_FOLLOWERS:,}–{MAX_FOLLOWERS:,}")
    print(f"[+] Preloaded DB source URLs: {len(seen_urls)} | Link Enrichment: {'ON' if ENRICH_LINKS else 'OFF'}")

    for active_niche in niches_to_run:
        if len(results) >= max_results:
            break

        query_buckets = build_search_queries(active_niche, loc_label)

        for idx, (bucket_label, search_query) in enumerate(query_buckets, 1):
            if len(results) >= max_results:
                break

            print(f"\n[*] [{active_niche} | {idx}/{len(query_buckets)} {bucket_label}] Searching...")

            bucket_raw = 0
            bucket_kept = 0

            for page in range(1, MAX_PAGES_PER_Q + 1):
                if len(results) >= max_results:
                    break

                payload = {
                    "q": search_query,
                    "hl": "en",
                    "num": 10,
                    "page": page,
                }
                if gl_code:
                    payload["gl"] = gl_code

                try:
                    resp = requests.post(SERPER_ENDPOINT, headers=headers, json=payload, timeout=15)
                    if resp.status_code != 200:
                        print(f"  [!] Serper API Error ({resp.status_code}): {resp.text[:200]}")
                        break

                    organic = resp.json().get("organic", [])
                    if not organic:
                        break

                    for item in organic:
                        if len(results) >= max_results:
                            break

                        stats["raw"] += 1
                        bucket_raw += 1

                        raw_link = item.get("link", "")
                        title    = item.get("title", "")
                        snippet  = item.get("snippet", "")
                        combined = f"{title} {snippet}"

                        handle = extract_instagram_handle(raw_link, title=title, snippet=snippet)
                        if not handle:
                            stats["non_profile"] += 1
                            if len(skipped_url_samples) < 3:
                                skipped_url_samples.append(raw_link)
                            continue

                        profile_url = canonical_ig_url(handle)
                        if profile_url in seen_urls:
                            stats["duplicate"] += 1
                            continue

                        if is_noise_profile(combined):
                            stats["noise"] += 1
                            continue

                        followers_int, followers_str = parse_followers(combined)
                        if followers_int is not None:
                            if followers_int < MIN_FOLLOWERS or followers_int > MAX_FOLLOWERS:
                                stats["follower_range"] += 1
                                continue

                        emails = extract_emails(combined)
                        email = emails[0] if emails else ""
                        phone = extract_phone(combined)
                        business_site, link_in_bio, whatsapp_url = extract_external_urls(combined)

                        target_enrich_url = link_in_bio or business_site
                        if target_enrich_url and ENRICH_LINKS:
                            enriched = enrich_external_page(
                                target_enrich_url,
                                is_aggregator=bool(link_in_bio and target_enrich_url == link_in_bio),
                            )
                            stats["enriched"] += 1
                            if not email and enriched["email"]:
                                email = enriched["email"]
                            if not phone and enriched["phone"]:
                                phone = enriched["phone"]
                            if not whatsapp_url and enriched["whatsapp_url"]:
                                whatsapp_url = enriched["whatsapp_url"]
                            if not business_site and enriched["discovered_website"]:
                                business_site = enriched["discovered_website"]

                        if phone and phone in seen_phones:
                            stats["duplicate"] += 1
                            continue

                        score, primary_pain, best_channel, pitch = score_and_diagnose_lead(
                            bio=snippet,
                            followers=followers_int,
                            website=business_site,
                            link_in_bio=link_in_bio,
                            email=email,
                            phone=phone,
                            whatsapp_url=whatsapp_url,
                        )

                        seen_urls.add(profile_url)
                        if phone:
                            seen_phones.add(phone)

                        display_name = clean_display_name(title, handle)
                        best_site = business_site or link_in_bio or "N/A"
                        contact_phone = phone or whatsapp_url or None

                        lead = {
                            "name":       display_name,
                            "category":   f"Instagram | {active_niche} | {primary_pain}",
                            "address":    f"@{handle} | {snippet[:300]}",
                            "phone":      phone,
                            "website":    best_site,
                            "rating":     followers_str,
                            "reviews":    best_channel,
                            "location":   loc_label,
                            "source":     "instagram",
                            "source_url": profile_url,
                            "email":      email,
                            "scraped_at": datetime.now().strftime("%Y-%m-%d %H:%M"),
                            "status":     "new",
                            "ai_score":   score,
                            "ai_reason":  f"{primary_pain} | Pitch: {pitch}",
                            "_handle":    f"@{handle}",
                            "_niche":     active_niche,
                            "_followers": followers_str,
                            "_pain":      primary_pain,
                            "_channel":   best_channel,
                            "_whatsapp":  contact_phone or "N/A",
                            "_bio":       snippet[:350],
                            "_pitch":     pitch,
                        }

                        results.append(lead)
                        bucket_kept += 1

                        print(
                            f"  [{len(results)}/{max_results}] Score:{score:3d} | @{handle} "
                            f"({followers_str}) | {primary_pain} | {best_channel}"
                        )

                    if len(organic) < 5:
                        break
                    time.sleep(0.4)

                except Exception as e:
                    print(f"  [!] Request error: {e}")
                    break

            print(f"  -> Summary: Scanned {bucket_raw} | Kept {bucket_kept}")

    results.sort(key=lambda x: x.get("ai_score", 0), reverse=True)

    print("\n" + "=" * 60)
    print(f"[+] Qualified Instagram Leads     : {len(results)}")
    print(f"    Raw results scanned           : {stats['raw']}")
    print(f"    Skipped (Non-Profile URL)     : {stats['non_profile']}")
    print(f"    Skipped (Duplicates / In DB)  : {stats['duplicate']}")
    print(f"    Blocked (Agencies / Noise)    : {stats['noise']}")
    print(f"    Skipped (Outside Followers)   : {stats['follower_range']}")
    print(f"    External Links Enriched       : {stats['enriched']}")
    if skipped_url_samples:
        print(f"    Sample Skipped URLs           : {', '.join(skipped_url_samples)}")
    print("=" * 60)

    return results


def save_to_excel(data: list[dict], niche_label: str) -> str:
    """Export collected Instagram leads to a styled Excel (.xlsx) tracker."""
    if not data:
        print("[!] No Instagram leads to export to Excel.")
        return ""

    os.makedirs(OUTPUT_DIR, exist_ok=True)
    slug = re.sub(r'[^a-z0-9]+', '_', niche_label.lower()).strip("_") or "leads"
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    filename = os.path.join(OUTPUT_DIR, f"instagram_leads_{slug}_{timestamp}.xlsx")

    wb = Workbook()
    ws = wb.active
    ws.title = "Instagram Leads"

    headers = [
        "No.", "Handle", "Business / Name", "Niche", "Followers",
        "Lead Score", "Primary Pain Signal", "Best Channel", "Email",
        "Phone / WhatsApp", "Instagram URL", "Website / Link-in-Bio",
        "Bio Snippet", "Suggested Pitch", "Location", "Scraped At",
        "Status", "Notes",
    ]
    ws.append(headers)

    header_font = Font(bold=True, color="FFFFFF", size=11)
    header_fill = PatternFill(start_color="4A154B", end_color="4A154B", fill_type="solid")
    alt_fill    = PatternFill(start_color="F8F6FA", end_color="F8F6FA", fill_type="solid")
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

    for idx, lead in enumerate(data, 1):
        ig_url = lead.get("source_url", "")
        site_url = lead.get("website", "N/A")
        score = lead.get("ai_score", 0)

        row_values = [
            idx,
            lead.get("_handle", ""),
            lead.get("name", "N/A"),
            lead.get("_niche", ""),
            lead.get("_followers", lead.get("rating", "Unknown")),
            score,
            lead.get("_pain", ""),
            lead.get("_channel", lead.get("reviews", "IG DM")),
            lead.get("email") or "N/A",
            lead.get("_whatsapp", lead.get("phone") or "N/A"),
            ig_url,
            site_url,
            lead.get("_bio", ""),
            lead.get("_pitch", ""),
            lead.get("location", ""),
            lead.get("scraped_at", ""),
            "New",
            "",
        ]
        ws.append(row_values)

        row_num = idx + 1
        for col_idx in range(1, len(headers) + 1):
            cell = ws.cell(row=row_num, column=col_idx)
            cell.border = thin_border
            cell.alignment = Alignment(
                vertical="top",
                horizontal="center" if col_idx in (1, 5, 6, 8, 15, 16, 17) else "left",
                wrap_text=col_idx in (3, 7, 13, 14, 18),
            )
            if idx % 2 == 0:
                cell.fill = alt_fill

        score_cell = ws.cell(row=row_num, column=6)
        score_cell.font = bold_font
        if score >= 70:
            score_cell.fill = hot_fill
        elif score >= 45:
            score_cell.fill = warm_fill

        ig_cell = ws.cell(row=row_num, column=11)
        if ig_url.startswith("http"):
            ig_cell.hyperlink = ig_url
            ig_cell.font = link_font

        site_cell = ws.cell(row=row_num, column=12)
        if isinstance(site_url, str) and site_url.startswith("http"):
            site_cell.hyperlink = site_url
            site_cell.font = link_font

    col_widths = [
        6, 20, 26, 16, 12, 12, 28, 16, 28,
        18, 36, 32, 46, 44, 15, 18, 12, 24,
    ]
    for col_idx, width in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{len(data) + 1}"

    wb.save(filename)
    print(f"[✓] Excel sheet created: {filename}")
    return filename


def save_to_csv(data: list[dict], niche_label: str) -> str:
    """Optional CSV backup export."""
    if not data:
        return ""
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    slug = re.sub(r'[^a-z0-9]+', '_', niche_label.lower()).strip("_") or "leads"
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    filename = os.path.join(OUTPUT_DIR, f"instagram_leads_{slug}_{timestamp}.csv")

    export_keys = [
        "name", "category", "location", "rating", "reviews",
        "email", "phone", "website", "source_url", "ai_score",
        "ai_reason", "scraped_at",
    ]
    with open(filename, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=export_keys, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(data)

    print(f"[✓] CSV saved: {filename}")
    return filename


def scrape_and_store(
    niche: str | None = None,
    location: str | None = None,
    max_results: int = MAX_LEADS,
) -> list[dict]:
    """
    Full Phase-1 entry point:
    1. Validate .env configuration (no default scraping)
    2. Scrape & enrich Instagram business profiles
    3. Insert into SQLite database (`data/leads.db`)
    4. Export styled Excel file (`data/instagram_leads_*.xlsx`)
    """
    init_db()
    leads = scrape_instagram(niche=niche, location=location, max_results=max_results)

    if not leads:
        print("0 data collected")
        return []

    inserted = 0
    skipped = 0
    for lead in leads:
        if insert_lead(lead):
            inserted += 1
        else:
            skipped += 1

    print(f"[✓] DB: {inserted} new Instagram leads inserted, {skipped} duplicates skipped")
    label = (niche or ENV_NICHE or "instagram").split(",")[0].strip()
    save_to_excel(leads, niche_label=label)
    return leads


if __name__ == "__main__":
    scrape_and_store(max_results=MAX_LEADS)