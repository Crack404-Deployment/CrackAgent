import os
import sys
import re
import csv
import time
import hashlib
import requests
from datetime import datetime
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

load_dotenv()

sys.path.append(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from database.db import init_db, insert_lead

# ── CONFIG ──────────────────────────────────────────────
SERPER_API_KEY  = os.getenv("SERPER_API_KEY")
SERPER_URL      = "https://google.serper.dev/search"
OUTPUT_DIR      = os.path.join(
    os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "data"
)
MAX_LEADS       = int(os.getenv("MAX_LEADS_PER_RUN", 200))
MAX_PAGES_PER_Q = int(os.getenv("FB_MAX_PAGES_PER_QUERY", 5))
MIN_SCORE       = int(os.getenv("FB_MIN_SCORE", 50))
COUNTRY_CODE    = os.getenv("FB_COUNTRY_CODE", "").strip().lower()
LOCATION_IN_QUERY = os.getenv("FB_LOCATION_IN_QUERY", "0") == "1"
DEBUG           = os.getenv("FB_DEBUG", "0") == "1"

DATE_FILTERS = {
    "hour":  "qdr:h,sbd:1",
    "day":   "qdr:d,sbd:1",
    "week":  "qdr:w,sbd:1",
    "month": "qdr:m,sbd:1",
    "year":  "qdr:y,sbd:1",
    "all":   None,
}
MAX_POST_AGE_DAYS = {"hour": 1, "day": 2, "week": 8, "month": 35, "year": 370, "all": None}

# ── 1. NEGATIVE SIGNALS (checked on the matching sentence only) ──
HR_NEGATIVE_KEYWORDS = [
    "now hiring", "we are hiring", "we're hiring", "hiring full-time",
    "hiring full time", "full-time", "full time", "part-time", "part time",
    "job vacancy", "vacancy", "job opening", "remote job", "internship", "salary",
    "hourly rate", "benefits package", "apply now", "apply here", "apply today",
    "to apply", "submit a resume", "submit your resume", "send your cv",
    "send resume", "cover letter", "resume", "curriculum vitae",
    "equal opportunity", "staffing group", "staffing agency", "recruiting",
    "recruiter", "talent acquisition", "what you'll do", "what we're looking for",
    "key responsibilities", "job description", "qualifications",
    "preferred qualifications", "bachelor's degree", "master's degree", "on-site",
    "hybrid role", "hr manager", "human resources", "join our team",
    "join us as", "career opportunity", "career", "job offer", "job post",
    "per hour", "/hr", "work remotely", "work remote", "remote position",
    "myworkdayjobs", "workday.com", "greenhouse.io", "lever.co", "indeed.com",
    "glassdoor.com", "ziprecruiter", "bamboohr", "smartrecruiters", "icims.com",
    "linkedin.com/jobs",
    # Bengali job words
    "চাকরি", "নিয়োগ", "বেতন", "ভ্যাকেন্সি", "জব",
]

HR_REGEX_PATTERNS = [
    r'\b\d+\+?\s*years?\s+(of\s+)?experience\b',
    r'\b\d+\s*-\s*\d+\s*years?\b',
    r'\bapply\s+(at|via|online|by|before|here|now)\b',
    r'\b(competitive|base)\s+salary\b',
    r'\bsubmit\s+(your|a)\s+(application|resume|cv)\b',
    r'\bto\s+join\s+(our|my|the)\b',
    r'\b(job|work|employment|opportunit\w+|position|gig|internship|role|jobs)\b[^.?!]{0,25}\b(as|for)\s+(an?\s+)?(\w+\s+){0,2}(developer|engineer|designer|programmer)\b',
    r'\b(looking|searching|seeking)\s+for\s+(an?\s+|new\s+|any\s+|a\s+new\s+)?(job|jobs|work|employment|opportunit\w+|position|internship|gig|remote\s+work)\b',
]

# People SELLING tech services or looking for a job themselves
PROMO_NEGATIVE_KEYWORDS = [
    "link in bio", "link in our bio", "link in my bio", "link in comments",
    "swipe to learn more", "follow me for", "follow us for", "follow for more",
    "follow for follow", "subscribe to my", "watch my new", "new youtube video",
    "check out my channel", "save this post", "share this post", "tag a friend",
    "turn on notifications", "podcast episode", "webinar",
    "free masterclass", "free training", "free ebook", "free guide",
    "join my community", "affiliate link", "use my code",
    "promo code", "discount code", "sponsored", "#ad",
    "dm for services", "dm me for a", "dm us for", "dm for quote",
    "dm for pricing", "dm for details", "dm for free", "inbox for details",
    "book a free call", "book a discovery call", "book a consultation",
    "free consultation", "free audit", "schedule a call", "call us today",
    "contact us today", "visit our website", "check out my portfolio",
    "check out our portfolio", "portfolio showcase", "my agency offers",
    "our agency offers", "our services include", "services we offer",
    "looking for clients", "available for work", "open for projects",
    "open for new clients", "taking on new clients", "slots available",
    "limited slots", "limited time offer", "special offer", "affordable prices",
    "hire me", "i am a web developer", "i'm a web developer",
    "i am a software developer", "i'm a software developer",
    "i am a freelance", "i'm a freelance", "as a web developer",
    "look no further", "you're in the right place", "we've got you covered",
    "we got you covered", "i got you covered", "happy clients", "happy client",
    "clients worldwide", "100% satisfaction", "money back guarantee",
    "for your business", "grow your business", "scale your business",
    "automate your business", "transform your business", "elevate your brand",
    "boost your sales", "take your business to the next level",
    "build your website", "redesign your website", "upgrade your website",
    "build your app", "build your saas", "custom crm for your",
    "free website", "for free", "learn web development",
    "web development course", "tutorial", "bootcamp", "how to build",
    "offers custom", "we offer", "we provide", "i offer", "i provide",
    "our team of", "our expertise", "my expertise", "my portfolio",
    "my services", "our services", "delivered with care", "another project",
    "order today", "order now", "shop now", "gift", "gifts",
    # Bengali seller words
    "অর্ডার করুন", "যোগাযোগ করুন", "আমরা তৈরি করি", "আমাদের সার্ভিস",
]

PROMO_REGEX_PATTERNS = [
    r'\b(i|we)\s+(build|design|develop|create|specialize\s+in|can\s+build|can\s+develop)\s+(custom\s+|professional\s+|modern\s+)?(websites?|web\s+apps?|mobile\s+apps?|software|crms?|erps?|saas|online\s+stores?|shopify|ai\s+agents?|chatbots?|automations?)\b',
    r'\b(i|we)\s+help\s+(businesses|founders|startups|brands|companies|entrepreneurs|clients)\b',
    r'\bdo\s+you\s+need\s+an?\s+(website|app|crm|software|developer|saas|store)\b',
    r'\bare\s+you\s+looking\s+for\s+an?\s+',
    r'\b(comment|type|reply|drop)\s+["\']?(yes|info|link|guide|free|ai|crm|web|saas|me|ready|interested|website)["\']?\b',
    r'\b(starting\s+(at|from)|only\s+\$\d+|get\s+\d+%\s+off|\d+%\s+discount)\b',
    r'\b(dm|inbox|message|whatsapp|call)\s+(me|us)\s+(now|today|at|for\s+more|for\s+pricing|for\s+a\s+quote)\b',
    # "I am a professional mobile app developer", "Senior software engineer offers..."
    r"\bi\s*(am|'m|’m)\s+(an?\s+)?(\w+[\s-]+){0,4}(developer|designer|engineer|programmer|freelancer|expert)\b",
    r'\b(senior|junior|experienced|professional|freelance)\s+(\w+\s+){0,2}(developer|engineer|designer)\s+(offers|available|here|with|for\s+hire)\b',
    r'\b(we|i)\s+are\s+an?\s+(\w+\s+){0,3}(agency|company|studio|team|firm)\b',
    # Sellers hunting for THEIR clients: "looking for software contracts", "looking for clients"
    r'\blooking\s+for\s+(\w+\s+){0,2}(contracts?|clients?|customers?|gigs?)\b',
]

HR_RE    = [re.compile(r'(?<!\w)' + re.escape(k) + r'(?!\w)', re.I) for k in HR_NEGATIVE_KEYWORDS] + \
           [re.compile(p, re.I) for p in HR_REGEX_PATTERNS]
PROMO_RE = [re.compile(r'(?<!\w)' + re.escape(k) + r'(?!\w)', re.I) for k in PROMO_NEGATIVE_KEYWORDS] + \
           [re.compile(p, re.I) for p in PROMO_REGEX_PATTERNS]

# ── 2. "THIS PERSON WANTS SOMETHING BUILT" PATTERNS ─────
# A sentence only counts as a lead when the NEED and the TECH SERVICE appear
# together, close to each other, in the SAME sentence. (The old code checked
# them separately across the whole snippet, which is why gifts, online stores
# and surnames like "Erp" were being accepted.)
ROLE = (r"(?:web\s*site|website|web|app|apps|mobile\s+app|mobile|android|ios|flutter|"
        r"react(?:\s+native)?|django|laravel|php|wordpress|shopify|woocommerce|wix|webflow|"
        r"full[\s-]?stack|front[\s-]?end|back[\s-]?end|software|saas|mvp|crm|erp|pos|odoo|"
        r"ai|automation|chatbot|e-?commerce|python|node(?:\.?js)?|ui/?ux)")
PERSON = (r"(?:developers?|devs?|designers?|engineers?|programmers?|coders?|vibe\s?coders?|"
          r"experts?|specialists?|freelancers?|agency|agencies|company|companies|firm|studio|"
          r"consultants?|team|builders?)")
NEED = (r"(?:need|needs|needed|require|requires|want|wants|wanted|looking\s+(?:for|to\s+(?:hire|find|get))|"
        r"searching\s+for|seeking|in\s+search\s+of|hire|hiring|find|finding|recommend|suggest|"
        r"referral|referrals)")
BUILD = (r"(?:build|building|develop|developing|create|creating|design|designing|make|making|"
         r"code|redesign|revamp|rebuild|set\s?up|setup|upgrade|automate)")
THING = (r"(?:web\s*site|website|web\s*app\w*|mobile\s+app|android\s+app|ios\s+app|app|apps|software|"
         r"crm|erp|pos|dashboard|portal|platform|saas|mvp|online\s+store|"
         r"e-?commerce\s+(?:site|store|website|platform)|chatbot|"
         r"(?:management|booking|inventory|billing|ordering)\s+(?:system|software|app))")
NEED_B = (r"\b(?:need|needs|want|wants|wanna|planning|plan|looking|who\s+can|can\s+(?:anyone|someone)|"
          r"someone|anyone|anybody|help\s+me|hire|hiring|require)\b")
TECH_CONTEXT = re.compile(
    r"\b(?:app|apps|web\w*|site|software|code|coding|platform|system|saas|mvp|ios|android|api|"
    r"backend|frontend|crm|erp|pos|dashboard|ai|automation|website|ecommerce|shopify)\b", re.I)

PAT_HUNT_ROLE = re.compile(rf"\b{NEED}\b\W+(?:\w+\W+){{0,6}}?{ROLE}\b\W+(?:\w+\W+){{0,2}}?{PERSON}\b", re.I)
PAT_HUNT_DEV  = re.compile(rf"\b{NEED}\b\W+(?:\w+\W+){{0,3}}?(?:vibe\s?coders?|developers?|programmers?|coders?)\b", re.I)
PAT_ASK_ANY   = re.compile(rf"\b(?:any(?:one)?|anybody|someone|somebody|who)\b[^.?!]{{0,50}}?\b{ROLE}\b\W+(?:\w+\W+){{0,2}}?{PERSON}\b", re.I)
PAT_BUILD     = re.compile(rf"\b{BUILD}\b\W+(?:\w+\W+){{0,4}}?{THING}\b", re.I)
PAT_TOOL_REC  = re.compile(r"\b(?:recommend\w*|suggest\w*|which|best)\b[^.?!]{0,40}?\b(?:crm|erp|pos|booking|inventory|accounting|billing)\b", re.I)
PAT_COFOUNDER = re.compile(r"\b(?:need|looking\s+for|seeking|want)\b\W+(?:\w+\W+){0,4}?(?:technical|tech|cto)\W*(?:co-?founder|partner)\b", re.I)
# Bengali + Banglish (Bangladesh market)
BN_NEED  = r"(?:দরকার|প্রয়োজন|লাগবে|চাই|খুঁজছি|খুজছি|দরকার)"
BN_THING = r"(?:ওয়েবসাইট|ওয়েব\s?সাইট|অ্যাপ|এ্যাপ|এপ|সফটওয়্যার|সফটওয়ার|ডেভেলপার|সিআরএম|ইআরপি|পিওএস|ই-?কমার্স|প্রোগ্রামার)"
PAT_BN        = re.compile(rf"(?:{BN_THING}[^.?!।]{{0,40}}{BN_NEED}|{BN_NEED}[^.?!।]{{0,40}}{BN_THING})")
PAT_BANGLISH  = re.compile(
    r"\b(?:website|web\s*site|app|software|crm|erp|pos|developer|designer)\b[^.?!]{0,30}\b(?:lagbe|dorkar|khujchi|khujtesi|banate\s+chai|banaite\s+chai|banano)\b"
    r"|\b(?:lagbe|dorkar|khujchi|khujtesi)\b[^.?!]{0,30}\b(?:website|web\s*site|app|software|crm|erp|pos|developer|designer)\b", re.I)

# Score boosters (checked on prev + current + next sentence)
OWNERSHIP = re.compile(r"\b(?:my|our)\s+(?:\w+\s+){0,2}(?:business|company|startup|shop|store|clinic|restaurant|firm|brand|school|agency|project|idea|product|organization|ngo|hospital|pharmacy|office)\b", re.I)
BUDGET    = re.compile(r"(?:\bbudget\b|\bpaid\b|\bquote\b|\bdeadline\b|\basap\b|\burgent\w*\b|\$\s?\d|৳|\btk\.?\s?\d|\btaka\b|\bbdt\b|\busd\b|বাজেট|জরুরি)", re.I)
SMALL_BIZ = re.compile(r"\b(?:business|shop|store|clinic|restaurant|startup|company|school|pharmacy|hospital|warehouse|wholesale|retail|distribut\w+|factory)\b", re.I)

# ── 3. CATEGORY MAPPING (from the matching sentence only) ──
CATEGORY_RULES = [
    ("AI & Automation",            re.compile(r"\b(?:ai|automation|automate|chatbot|n8n|zapier|agent)\b", re.I)),
    ("CRM / ERP / Custom Software", re.compile(r"\b(?:crm|erp|pos|inventory|booking|management\s+(?:system|software)|dashboard|billing|odoo|custom\s+software|software)\b", re.I)),
    ("SaaS & Startup MVP",         re.compile(r"\b(?:saas|mvp|startup|co-?founder|cto)\b", re.I)),
    ("Mobile App",                 re.compile(r"\b(?:app|apps|android|ios|flutter|react\s+native|mobile)\b", re.I)),
    ("Web & Ecommerce",            re.compile(r"\b(?:web|website|web\s*site|wordpress|shopify|woocommerce|wix|webflow|ecommerce|e-commerce|online\s+store|landing\s+page)\b", re.I)),
]

# ── 4. SEARCH BUCKETS: tight exact phrases, not loose keyword soup ──
# Each phrase is something a BUYER actually writes. Generic words like
# "online store" or "inventory management" were pulling in shops and gift posts.
LIGHT_NEG = '-"now hiring" -resume -vacancy'

SEARCH_BUCKETS = [
    ("Web & Ecommerce",
     '("need a web developer" OR "need a website developer" OR "need a website designer" OR "looking for a web developer" OR "looking for a website developer" OR "looking for a web designer")'),
    ("Web & Ecommerce",
     '("want to build a website" OR "need a website for my" OR "build me a website" OR "redesign my website" OR "need someone to build a website")'),
    ("Web & Ecommerce",
     '("need a shopify developer" OR "looking for a shopify developer" OR "need an ecommerce developer" OR "build my online store" OR "need a wordpress developer")'),
    ("Mobile App",
     '("need an app developer" OR "looking for an app developer" OR "looking for a mobile app developer" OR "need a flutter developer" OR "want to build an app" OR "need someone to build an app")'),
    ("CRM / ERP / Custom Software",
     '("need a software developer" OR "looking for a software company" OR "need custom software" OR "custom software for my business" OR "need a software company")'),
    ("CRM / ERP / Custom Software",
     '("need a CRM" OR "looking for a CRM developer" OR "custom CRM" OR "need an ERP" OR "ERP developer" OR "need POS software" OR "need a POS system")'),
    ("CRM / ERP / Custom Software",
     '("software for my business" OR "system to manage my" OR "replace my spreadsheets" OR "inventory management software") ("need" OR "looking for" OR "want")'),
    ("SaaS & Startup MVP",
     '("need a developer for my startup" OR "build an MVP" OR "need an MVP developer" OR "looking for a technical cofounder" OR "turn my idea into an app")'),
    ("AI & Automation",
     '("need an AI developer" OR "looking for an AI developer" OR "need an AI chatbot" OR "need business automation" OR "need workflow automation")'),
    ("General",
     '("any web developer" OR "any app developer" OR "any software developer" OR "recommend a web developer" OR "recommend a developer" OR "can anyone build") ("here" OR "recommend" OR "need")'),
    # Bangladesh / Bengali / Banglish buyers
    ("Bangla / Banglish",
     '("website lagbe" OR "developer lagbe" OR "app developer lagbe" OR "software lagbe" OR "website banate chai" OR "web developer khujchi")'),
    ("Bangla / Banglish",
     '("ওয়েবসাইট" OR "অ্যাপ" OR "সফটওয়্যার") ("দরকার" OR "লাগবে" OR "চাই" OR "খুঁজছি") ("ডেভেলপার" OR "বানাতে" OR "তৈরি")'),
]

SITE_TARGETS = [
    ("Group posts",        'site:facebook.com/groups (inurl:posts OR inurl:permalink)'),
    ("Groups",             'site:facebook.com/groups'),
    ("Page/Profile posts", 'site:facebook.com (inurl:posts OR inurl:permalink OR inurl:story_fbid) -inurl:/groups/'),
]
# ────────────────────────────────────────────────────────


# ── helpers ─────────────────────────────────────────────
EMAIL_RE = re.compile(r'[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}')


def extract_phone_from_text(text: str):
    """Return a phone-looking number (10-13 digits) or None (SQLite UNIQUE friendly)."""
    for m in re.finditer(r'\+?\d[\d\s\-().]{8,18}\d', text):
        digits = re.sub(r'\D', '', m.group(0))
        if 10 <= len(digits) <= 13 and not re.fullmatch(r'(19|20)\d{2}\D*(19|20)\d{2}', m.group(0)):
            return m.group(0).strip()
    return None


def extract_email_from_text(text: str) -> str:
    m = EMAIL_RE.search(text)
    return m.group(0).lower() if m else ""


def clean_facebook_title(title: str) -> str:
    return re.sub(r'\s*[\|\-]\s*Facebook.*$', '', title, flags=re.IGNORECASE).strip()


def is_post_url(url: str) -> bool:
    u = url.lower()
    return any(x in u for x in ("/posts/", "/permalink", "story_fbid=", "/share/p/", "fbid="))


def detect_fb_source_type(url: str) -> str:
    u = url.lower()
    if "/groups/" in u:
        return "FB Group Post" if is_post_url(u) else "FB Group"
    if "profile.php" in u or "/people/" in u:
        return "FB Profile"
    if is_post_url(u):
        return "FB Page/Profile Post"
    return "FB Page"


def is_valid_facebook_url(url: str) -> bool:
    u = url.lower()
    if "facebook.com/" not in u:
        return False
    excluded = [
        "/videos/", "/reel/", "/reels/", "/photos/", "/events/", "/watch/",
        "/marketplace/", "/hashtag/", "/login", "/help/", "/jobs/", "/careers/",
        "/ads/", "/stories/", "/gaming/",
    ]
    return not any(x in u for x in excluded)


def count_hashtags(text: str) -> int:
    return len(re.findall(r'#\w+', text))


# ── snippet parsing ─────────────────────────────────────
# Google joins several unrelated posts into one snippet with " ... ", and Facebook
# group headers look like:  "Abdul Rehman ▻ I need a web developer/designer. 1w · Public ·"
# That text after ▻ is the GROUP NAME, not something the person wrote. Strip it,
# and use the age that follows it for the post that comes next.
HEADER_RE = re.compile(
    r"(?:[^\W\d_][\w'’\-]*\s+){1,4}▻[^.\n]{1,120}\.\s*(?:just now|(\d+)\s*(mo|[smhdwy]))\s*·\s*(?:Public|Private)?\s*·?",
    re.I)
NOISE_RE = re.compile(
    r"https?://\S+|www\.\S+|\b\S+\.(?:com|net|org|co|io|gov|pk|bd)\S*|"
    r"\b[\d.,]+[KkMm]?\s+(?:members?|reactions?|comments?|shares?|likes?|followers?)\b|"
    r"\b\d+\s+(?:others|more)\b|\b(?:Public|Private)\s+group\b|"
    r"\b\d+\+?\s+posts?\s+a\s+day\b|\bLIVE\b|\bSee more\b", re.I)


def _age_days(num, unit):
    n, u = int(num), unit.lower()
    return {"s": 0, "m": 0, "h": 0, "d": n, "w": n * 7, "mo": n * 30, "y": n * 365}[u]


def split_into_sentences(text: str, title: str = "", include_title: bool = False):
    """Return [(sentence, age_days_or_None), ...] with group names / noise removed."""
    chunks, pos, age = [], 0, None
    text = re.sub(r'\s+', ' ', text or "")
    for m in HEADER_RE.finditer(text):
        chunks.append((text[pos:m.start()], age))
        age = _age_days(m.group(1), m.group(2)) if m.group(1) else 0
        pos = m.end()
    chunks.append((text[pos:], age))
    if include_title and title:
        chunks.insert(0, (title, None))

    out = []
    for chunk, a in chunks:
        chunk = chunk.replace("...", "\n").replace("…", "\n")
        for line in chunk.split("\n"):
            for part in re.split(r'(?<=[.!?।])\s+|\s[•▪◼✓✔✅➡▶]\s*', line):
                part = NOISE_RE.sub(" ", part)
                part = re.sub(r'\s+', ' ', part).strip(" .·-–—")
                if len(part) >= 12:
                    out.append((part, a))
    return out


# ── classification ──────────────────────────────────────
def match_request(sentence: str):
    """Return (pattern_name, base_score) if the sentence is a request for tech work."""
    if PAT_BN.search(sentence):
        return "bengali", 55
    if PAT_BANGLISH.search(sentence):
        return "banglish", 55
    if PAT_HUNT_ROLE.search(sentence):
        return "hunt_role", 60
    if PAT_ASK_ANY.search(sentence) and ("?" in sentence or re.search(r"\b(recommend|know|suggest|refer|here|available|please|can)\b", sentence, re.I)):
        return "ask_any", 55
    if PAT_HUNT_DEV.search(sentence) and TECH_CONTEXT.search(sentence):
        return "hunt_dev", 55
    m = PAT_BUILD.search(sentence)
    if m and re.search(NEED_B, sentence, re.I) and not re.search(r"\bthe\b", m.group(0), re.I):
        return "build", 50
    if PAT_COFOUNDER.search(sentence):
        return "cofounder", 45
    if PAT_TOOL_REC.search(sentence):
        return "tool_rec", 40
    return None


def negative_reason(sentence: str) -> str:
    if count_hashtags(sentence) >= 3:
        return "promo"
    if any(r.search(sentence) for r in HR_RE):
        return "hr"
    if any(r.search(sentence) for r in PROMO_RE):
        return "promo"
    return ""


def pick_category(sentence: str, fallback: str = "Custom Software") -> str:
    for name, rx in CATEGORY_RULES:
        if rx.search(sentence):
            return name
    return fallback


def evaluate_result(title: str, snippet: str, url: str, location: str = "",
                    max_age_days=None, bucket_name: str = ""):
    """
    Return (best_candidate_or_None, reject_reason).
    candidate = {score, category, evidence, age_days, pattern}
    """
    sentences = split_into_sentences(snippet, title, include_title=is_post_url(url))
    post_level = is_post_url(url)
    loc = (location or "").strip().lower()

    best, blocked = None, {"hr": 0, "promo": 0, "stale": 0, "low_score": 0}

    for i, (sent, age) in enumerate(sentences):
        hit = match_request(sent)
        if not hit:
            continue
        pattern, score = hit

        neg = negative_reason(sent)
        if neg:
            blocked[neg] += 1
            if DEBUG:
                print(f"      [debug] blocked ({neg}): {sent[:110]}")
            continue

        if max_age_days is not None and age is not None and age > max_age_days:
            blocked["stale"] += 1
            if DEBUG:
                print(f"      [debug] stale ({age}d): {sent[:110]}")
            continue

        ctx = " ".join(s for s, _ in sentences[max(0, i - 1): i + 2])
        if OWNERSHIP.search(ctx):
            score += 10
        elif SMALL_BIZ.search(ctx):
            score += 4
        if BUDGET.search(ctx):
            score += 10
        score += 10 if post_level else -5
        if loc and loc in ctx.lower():
            score += 5
        if age is not None:
            score += 5 if age <= 7 else (-10 if age > 30 else 0)
        score = max(0, min(100, score))

        if score < MIN_SCORE:
            blocked["low_score"] += 1
            if DEBUG:
                print(f"      [debug] low score ({score}): {sent[:110]}")
            continue

        cand = {
            "score": score, "pattern": pattern, "age_days": age,
            "category": pick_category(sent, bucket_name if bucket_name not in ("General", "") else "Custom Software"),
            "evidence": sent[:300],
        }
        if best is None or cand["score"] > best["score"]:
            best = cand

    if best:
        return best, ""
    for reason in ("hr", "promo", "stale", "low_score"):
        if blocked[reason]:
            return None, reason
    return None, "no_request"


# ── main scraper ────────────────────────────────────────
def scrape_facebook(
    query: str = None,
    location: str = "",
    max_results: int = MAX_LEADS,
    date_filter: str = "month",
) -> list:
    """
    Search public Facebook groups / pages / profiles (through Google via Serper) for
    people who are ASKING for a website, app, CRM/ERP/POS, custom software, SaaS/MVP
    or AI automation.
    """
    if not SERPER_API_KEY:
        print("[!] Error: SERPER_API_KEY is missing in your .env file.")
        return []

    tbs_value    = DATE_FILTERS.get(date_filter.lower(), "qdr:m,sbd:1")
    max_age_days = MAX_POST_AGE_DAYS.get(date_filter.lower(), 35)
    location_part = f' "{location}"' if (location and LOCATION_IN_QUERY) else ""

    headers = {"X-API-KEY": SERPER_API_KEY, "Content-Type": "application/json"}

    results, seen_urls, seen_sigs = [], set(), set()
    stats = {"raw": 0, "hr": 0, "promo": 0, "stale": 0, "low_score": 0,
             "no_request": 0, "dup": 0, "bad_url": 0}

    print(f"[+] Facebook Client Scraper | Target: {max_results} leads | Date: {date_filter} | Min score: {MIN_SCORE}")
    if location:
        print(f"[+] Location: {location} ({'in query' if LOCATION_IN_QUERY else 'score bonus only'})")

    total_buckets = len(SEARCH_BUCKETS)
    for bucket_idx, (bucket_name, boolean_terms) in enumerate(SEARCH_BUCKETS, 1):
        if len(results) >= max_results:
            break

        for target_label, site_op in SITE_TARGETS:
            if len(results) >= max_results:
                break

            search_query = f"{site_op} {boolean_terms}{location_part} {LIGHT_NEG}"
            print(f"\n[*] [{bucket_idx}/{total_buckets} | {bucket_name} | {target_label}] Searching...")
            q_raw = q_kept = q_blocked = 0

            for page in range(1, MAX_PAGES_PER_Q + 1):
                if len(results) >= max_results:
                    break

                payload = {"q": search_query, "num": 10, "page": page}
                if tbs_value:
                    payload["tbs"] = tbs_value
                if COUNTRY_CODE:
                    payload["gl"] = COUNTRY_CODE

                try:
                    response = requests.post(SERPER_URL, headers=headers, json=payload, timeout=15)
                    if response.status_code != 200:
                        print(f"  [!] Serper API Error ({response.status_code}): {response.text}")
                        break

                    organic = response.json().get("organic", [])
                    if not organic:
                        break

                    for item in organic:
                        if len(results) >= max_results:
                            break

                        stats["raw"] += 1
                        q_raw += 1

                        raw_link  = item.get("link", "")
                        link      = raw_link if "profile.php" in raw_link else raw_link.split("?")[0].rstrip("/")
                        title     = item.get("title", "N/A")
                        snippet   = item.get("snippet", "")
                        post_date = item.get("date", "Unknown date")

                        if not is_valid_facebook_url(link):
                            stats["bad_url"] += 1
                            continue

                        cand, reason = evaluate_result(
                            title, snippet, link, location, max_age_days, bucket_name
                        )
                        if not cand:
                            stats[reason] = stats.get(reason, 0) + 1
                            q_blocked += 1
                            continue

                        # Dedupe on the matched sentence, not the whole snippet
                        sig = re.sub(r'\W+', '', cand["evidence"].lower())[:80]
                        if sig in seen_sigs:
                            stats["dup"] += 1
                            continue
                        key = link if is_post_url(link) else f"{link}#{hashlib.md5(sig.encode()).hexdigest()[:10]}"
                        if key in seen_urls:
                            stats["dup"] += 1
                            continue
                        seen_urls.add(key)
                        seen_sigs.add(sig)

                        source_type = detect_fb_source_type(link)
                        full_text   = f"{title} {snippet}"
                        age_txt = (f"{cand['age_days']}d ago" if cand["age_days"] is not None else post_date)

                        lead = {
                            "name":       clean_facebook_title(title),
                            "category":   f"{source_type} | {cand['category']} ({date_filter})",
                            "address":    f"Posted: {age_txt} | {cand['evidence']}",
                            "phone":      extract_phone_from_text(snippet),
                            "email":      extract_email_from_text(full_text),
                            "website":    link,
                            "rating":     age_txt,
                            "reviews":    "N/A",
                            "location":   location or "Global",
                            "source":     "facebook",
                            "source_url": key,
                            "status":     "fb_lead",
                            "scraped_at": datetime.now().strftime("%Y-%m-%d %H:%M"),
                            # extra fields (used by the Excel export / shortlister)
                            "score":      cand["score"],
                            "evidence":   cand["evidence"],
                            "ai_score":   cand["score"],
                            "ai_reason":  f"FB intent ({cand['pattern']}): {cand['evidence'][:120]}",
                        }
                        results.append(lead)
                        q_kept += 1
                        print(f"  [{len(results)}/{max_results}] [score {cand['score']}] [{source_type}] [{cand['category']}]")
                        print(f"      URL     : {link}")
                        print(f"      Evidence: {cand['evidence'][:140]}")

                    if len(organic) < 5:
                        break
                    time.sleep(0.5)

                except Exception as e:
                    print(f"[!] Request error: {e}")
                    break

            print(f"  -> Google returned {q_raw} | Kept {q_kept} | Filtered out {q_blocked}")

    print("\n" + "=" * 60)
    print(f"[+] Verified Client Leads Collected : {len(results)}")
    print(f"    Raw results scanned             : {stats['raw']}")
    print(f"    Not a request for tech work     : {stats['no_request']}")
    print(f"    Blocked (HR / job / job-seeker) : {stats['hr']}")
    print(f"    Blocked (sellers / promo)       : {stats['promo']}")
    print(f"    Blocked (old posts)             : {stats['stale']}")
    print(f"    Blocked (score < {MIN_SCORE})            : {stats['low_score']}")
    print(f"    Duplicates / bad URLs           : {stats['dup'] + stats['bad_url']}")
    print("=" * 60)

    results.sort(key=lambda l: l["score"], reverse=True)
    return results


def save_to_csv(data: list, date_filter: str = "month") -> str:
    if not data:
        print("[!] No data to save.")
        return ""
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    filename = os.path.join(
        OUTPUT_DIR, f"facebook_intent_{date_filter}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv"
    )
    with open(filename, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=data[0].keys())
        writer.writeheader()
        writer.writerows(data)
    print(f"[✓] Saved {len(data)} Facebook leads to: {filename}")
    return filename


def save_to_excel(data: list, date_filter: str = "month") -> str:
    """Save scraped Facebook leads to a styled Excel (.xlsx) file, best score first."""
    if not data:
        print("[!] No Facebook data to export to Excel.")
        return ""

    os.makedirs(OUTPUT_DIR, exist_ok=True)
    filename = os.path.join(
        OUTPUT_DIR, f"facebook_leads_{date_filter}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    )

    wb = Workbook()
    ws = wb.active
    ws.title = "Facebook Leads"

    headers = [
        "No.", "Score", "Title / Author", "Source & Category", "Post Age",
        "Post URL", "What they asked for (matched text)", "Phone", "Email",
        "Location", "Scraped At", "Status", "Notes",
    ]
    ws.append(headers)

    header_font = Font(bold=True, color="FFFFFF", size=11)
    header_fill = PatternFill(start_color="16213E", end_color="16213E", fill_type="solid")
    alt_fill    = PatternFill(start_color="F4F6F9", end_color="F4F6F9", fill_type="solid")
    hot_fill    = PatternFill(start_color="E6F4EA", end_color="E6F4EA", fill_type="solid")
    link_font   = Font(color="0563C1", underline="single")
    thin = Side(style="thin", color="D9D9D9")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for cell in ws[1]:
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border
    ws.row_dimensions[1].height = 24

    for idx, lead in enumerate(data, 1):
        raw_address = lead.get("address", "")
        evidence = lead.get("evidence") or (raw_address.split(" | ", 1)[1] if " | " in raw_address else raw_address)
        url = lead.get("website", "")

        ws.append([
            idx, lead.get("score", ""), lead.get("name", "N/A"), lead.get("category", "N/A"),
            lead.get("rating", "Unknown"), url, evidence, lead.get("phone") or "N/A",
            lead.get("email") or "N/A", lead.get("location", "Global"),
            lead.get("scraped_at", ""), "New", "",
        ])

        row_num = idx + 1
        for col_idx in range(1, len(headers) + 1):
            cell = ws.cell(row=row_num, column=col_idx)
            cell.border = border
            cell.alignment = Alignment(
                vertical="top",
                horizontal="center" if col_idx in (1, 2, 5, 8, 9, 10, 11, 12) else "left",
                wrap_text=col_idx in (3, 4, 7, 13),
            )
            if idx % 2 == 0:
                cell.fill = alt_fill
        if (lead.get("score") or 0) >= 75:
            ws.cell(row=row_num, column=2).fill = hot_fill
            ws.cell(row=row_num, column=2).font = Font(bold=True, color="1E7B34")

        url_cell = ws.cell(row=row_num, column=6)
        if url.startswith("http"):
            url_cell.hyperlink = url
            url_cell.font = link_font

    for col_idx, width in enumerate([6, 8, 30, 32, 12, 42, 60, 16, 24, 14, 18, 12, 25], 1):
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{len(data) + 1}"

    wb.save(filename)
    print(f"[✓] Excel sheet created: {filename}")
    return filename


def scrape_and_store(location: str = "", max_results: int = MAX_LEADS,
                     date_filter: str = "month") -> list:
    """Scrape Facebook -> save every lead to the DB -> write an Excel file of the NEW leads."""
    init_db()
    data = scrape_facebook(location=location, max_results=max_results, date_filter=date_filter)
    if not data:
        print("[!] No Facebook leads found.")
        return []

    new_leads, skipped = [], 0
    for lead in data:
        if insert_lead(lead):
            new_leads.append(lead)
        else:
            skipped += 1
    print(f"[✓] DB: {len(new_leads)} new leads saved, {skipped} already in DB (skipped)")

    if new_leads:
        save_to_excel(new_leads, date_filter)
    else:
        print("[!] Nothing new this run, so no Excel file was created.")
    return new_leads


if __name__ == "__main__":
    scrape_and_store(os.getenv("TARGET_LOCATION", ""), MAX_LEADS, "month")