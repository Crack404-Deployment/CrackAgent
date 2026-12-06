<div align="center">

<pre align="center">
 ██████╗██████╗  █████╗  ██████╗██╗  ██╗ █████╗  ██████╗ ███████╗███╗   ██╗████████╗
██╔════╝██╔══██╗██╔══██╗██╔════╝██║ ██╔╝██╔══██╗██╔════╝ ██╔════╝████╗  ██║╚══██╔══╝
██║     ██████╔╝███████║██║     █████═╝ ███████║██║  ███╗█████╗  ██╔██╗ ██║   ██║   
██║     ██╔══██╗██╔══██║██║     ██╔═██╗ ██╔══██║██║   ██║██╔══╝  ██║╚██╗██║   ██║   
╚██████╗██║  ██║██║  ██║╚██████╗██║ ╚██╗██║  ██║╚██████╔╝███████╗██║ ╚████║   ██║   
 ╚═════╝╚═╝  ╚═╝╚═╝  ╚═╝ ╚═════╝╚═╝  ╚═╝╚═╝  ╚═╝ ╚═════╝ ╚══════╝╚═╝  ╚═══╝   ╚═╝   
</pre>

### 🔥 Autonomous B2B Lead Generation for Custom Software & ERPs

**Find established businesses, active buyers & decision-makers → Audit digital infrastructure → Pitch custom software → Get clients. Automatically.**

[![Python](https://img.shields.io/badge/Python-3.10%2B-3776AB?style=for-the-badge&logo=python&logoColor=white)](https://python.org)
[![Playwright](https://img.shields.io/badge/Auditing-Playwright-45ba4b?style=for-the-badge&logo=playwright&logoColor=white)](https://playwright.dev)
[![Serper](https://img.shields.io/badge/Intent_Search-Serper_API-16213E?style=for-the-badge)](https://serper.dev)
[![License](https://img.shields.io/badge/License-MIT-22c55e?style=for-the-badge)](LICENSE)

<br/>

> Built by **CRACK404**  
> An enterprise-grade agent running autonomous multi-channel prospecting and outreach for software agencies.

<br/>

[🚀 Quick Start](#-quick-start) · [⚙️ How It Works](#️-how-it-works) · [📁 Project Structure](#-project-structure) · [🗺️ Roadmap](#️-roadmap)

</div>

---

## 💡 What Is CrackAgent?

CrackAgent is a **multi-channel autonomous lead generation pipeline** designed specifically for software development agencies:

1. **Outbound Business Prospecting (Google Maps):** Finds established, mid-market businesses, audits their websites for digital infrastructure gaps, generates a custom PDF review, and drafts tailored outreach pitching custom web apps, ERPs, and portals.
2. **Inbound Buyer-Intent Discovery (Facebook):** Scans public Facebook groups, pages, and profiles via Serper to capture active buyers asking for websites, mobile apps, CRM/ERP/POS systems, SaaS MVPs, or AI automation—filtering out job listings and agency spam automatically.
3. **Decision-Maker Discovery (LinkedIn):** Scrapes structured profile data for target LinkedIn professionals—such as Founders, CEOs, CTOs, IT Directors, and Operations Heads—capturing their names, roles, companies, locations, and profile URLs for high-precision B2B outreach.

```text
Set your target market → CrackAgent finds businesses, buyers & decision-makers, audits sites & prepares outreach
```

No manual prospecting. No generic templates. Every qualified lead is deduplicated in SQLite and exported to styled Excel trackers ready for your sales team.

---

## 🎬 The Pipeline at a Glance

```text
┌────────────────────┬──────────┬───────────┬──────────┬──────────┬──────────┐
│       SCRAPE       │ SHORTLIST│   AUDIT   │  REPORT  │  DRAFT   │  EXPORT  │
│                    │          │           │          │          │          │
│ • Google Maps CSVs │ Scale &  │ Playwright│ PDF per  │ Cold     │ Logs to  │
│ • Facebook Intent  │ Intent   │ checks UI,│ business │ email    │ Excel    │
│ • LinkedIn Profiles│ Scoring  │ portals   │ metrics  │ pitching │ Trackers │
│                    │          │ & forms   │ & ROI    │ ERPs     │ (.xlsx)  │
└────────────────────┴──────────┴───────────┴──────────┴──────────┴──────────┘
          ↓                                                        ↓
   leads.db tracks everything                         Ready for human review
   — no duplicate runs ever                           before final dispatch
```

---

## ✨ Features

| Feature | Details |
| --- | --- |
| 🗺️ **Google Maps Scraping** | Finds businesses by industry + location and saves timestamped CSVs |
| 🎯 **Facebook Intent Scraping** | Detects real tech buyers across public Facebook groups, pages, and profiles (English, Bangla & Banglish) |
| 💼 **LinkedIn Professional Scraping** | Extracts B2B decision-maker profiles (name, job title/headline, company, location, and LinkedIn URL) by role and region |
| 🛡️ **Noise & Spam Filtering** | Strips out HR job postings, job seekers, and competing agency/freelancer self-promotions |
| ⭐ **Lead Scoring (0–100)** | Ranks Facebook buyer intent by ownership signals, urgency/budget keywords, post freshness, and location match |
| 📊 **Scale Filtering** | Algorithmically identifies mid-market Google Maps targets, filtering out massive chains |
| 🔍 **Infrastructure Auditing** | Playwright checks for client portals, digital forms, mobile layouts, and security |
| 📸 **Visual Snapshots** | Full-page screenshot of each business's digital storefront |
| 📄 **PDF Report Generation** | Professional "Digital Infrastructure Review" with automation ROI estimates |
| 📝 **Smart Email Drafts** | Pitches custom software, ERPs, and workflow automation dynamically |
| 📈 **Excel CRM Export** | Logs Maps leads (`agency_leads_tracker.xlsx`), Facebook leads (`facebook_leads_*.xlsx`), and LinkedIn prospects (`linkedin_leads_*.xlsx`) |
| 📬 **Auto Email Sending** | SMTP dispatch with PDF attached using your agency email |
| ✅ **Approval Gate** | Built-in CLI for human review of drafts and PDFs before sending |

---

## 🚀 Quick Start

### Step 1 — Clone & Install

```bash
git clone [https://github.com/yourusername/crackagent.git](https://github.com/yourusername/crackagent.git)
cd crackagent
pip install -r requirements.txt
playwright install chromium
```

### Step 2 — Create Your `.env` File

```bash
copy .env.example .env      # Windows
cp .env.example .env        # Mac/Linux
```

Open `.env` and configure your credentials and targeting options:

```env
# ── Email (SMTP) ───────────────────────────────────────
SMTP_HOST=smtp.gmail.com
SMTP_PORT=587
SMTP_USER=you@crack404.com
SMTP_PASSWORD=your-app-password
SENDER_NAME=Your Name

# ── API Keys ───────────────────────────────────────────
GOOGLE_MAPS_API_KEY=your_google_maps_api_key_here
SERPER_API_KEY=your_serper_api_key_here

# ── Facebook Intent Scraper Configuration ──────────────
TARGET_LOCATION=Bangladesh      # Used as search term (if enabled) or +5 score bonus
FB_COUNTRY_CODE=bd              # 2-letter Google country code sent to Serper (gl)
FB_LOCATION_IN_QUERY=0          # 1 = strictly include TARGET_LOCATION in query, 0 = score bonus only
MAX_LEADS_PER_RUN=200           # Maximum verified Facebook leads per run
FB_MAX_PAGES_PER_QUERY=5        # Serper pagination depth per bucket
FB_MIN_SCORE=50                 # Minimum buyer-intent score (0-100) to keep a lead
FB_DEBUG=0                      # 1 = print rejected snippets and block reasons

# ── LinkedIn Professional Scraper (Optional) ───────────
# Uses SERPER_API_KEY / TARGET_LOCATION or your LinkedIn scraper settings
```

### Step 3 — Run It

```bash
# Run the full Google Maps outreach pipeline
python main.py

# Run the Facebook client-intent scraper
python scraper/facebook_scraper_2.py

# Run the LinkedIn professional scraper
python scraper/linkedin_scraper.py
```

Check your `data/` folder for generated PDFs, text drafts, `agency_leads_tracker.xlsx`, `facebook_leads_*.xlsx`, and `linkedin_leads_*.xlsx` workbooks.

---

## ⌨️ All Commands

```bash
# ── Full Pipeline ───────────────────────────────────────────────
python main.py                          # Run the complete Google Maps pipeline
python main.py --schedule               # Run daily at 9 AM automatically

# ── Individual Modules ─────────────────────────────────────────
python main.py --scrape                 # Only scrape Google Maps → saves CSVs
python scraper/facebook_scraper_2.py    # Scrape Facebook buyer-intent leads → DB + Excel
python scraper/linkedin_scraper.py      # Scrape LinkedIn professional profiles → DB + Excel
python main.py --shortlist              # Filter businesses by review counts and chain names
python main.py --audit                  # Run Playwright infrastructure checks
python main.py --report                 # Generate PDF infrastructure reviews
python main.py --compose                # Draft emails and export to Excel tracker
python main.py --send                   # Send all approved pending email drafts

# ── Review & Utilities ─────────────────────────────────────────
python approvals/approval_gate2.py      # Interactive CLI to review drafts & PDFs
python main.py --sent                   # View all successfully sent emails
```

---

## ⚙️ How It Works

### 🗺️ Step 1A — Google Maps Scraper (`scraper/maps_scraper.py`)

Searches Google Maps for industries prone to operational bottlenecks (e.g., Real Estate, Logistics, Healthcare). Extracts contact info, URLs, and review metrics.

### 🎯 Step 1B — Facebook Buyer-Intent Scraper (`scraper/facebook_scraper_2.py`)

Queries public Facebook groups, pages, and profiles via Serper across categorized buyer buckets (**Web & Ecommerce**, **Mobile App**, **CRM / ERP / Custom Software**, **SaaS & Startup MVP**, **AI & Automation**, and **Bangla / Banglish**). Each snippet is split by sentence, stripped of group-header noise, filtered against HR/job-post and seller/promo rules, scored (`0–100`), deduplicated into `leads.db`, and exported to a styled Excel sheet (`facebook_leads_*.xlsx`).

### 💼 Step 1C — LinkedIn Professional Scraper (`scraper/linkedin_scraper.py`)

Discovers and extracts structured profile data for key B2B professionals and decision-makers (e.g., Founders, CEOs, CTOs, Managing Directors, and Operations/IT Managers) matching your target roles, industries, and locations. Captures professional details—including full name, title/headline, current company, location, and profile URL—deduplicates contacts against `leads.db`, and exports clean prospect lists for direct decision-maker outreach.

### ⚖️ Step 2 — Target Filter (`shortlister/shortlist.py`)

Analyzes review counts and brand names to exclude massive global franchises (who already have enterprise software) and micro-businesses (who lack the budget).

### 🔍 Step 3 — Infrastructure Auditor (`auditor/audit.py`)

Playwright visits shortlisted websites looking for missing digital infrastructure: lack of customer login portals, missing dynamic quote forms, missing appointment schedulers, and poor mobile optimization.

### 📄 Step 4 — Proposal Generator (`reporter/report_generator.py`)

Generates a customized **Digital Infrastructure Review** PDF outlining how much administrative time the business is losing to manual workflows, positioning CRACK404 as the automation solution.

### ✉️ Step 5 & 6 — Emailing & CRM Logging (`emailer/compose.py`)

Drafts a concise cold email summarizing the PDF findings and automatically logs business details, infrastructure scores, and file paths into `agency_leads_tracker.xlsx`.

### ✅ Step 7 — Final Approval & Dispatch

Run `python approvals/approval_gate2.py` to review drafts and open PDFs before approving them for final SMTP delivery.

---

## 📁 Project Structure

```text
crackagent/
│
├── main.py                        # Entry point & pipeline orchestration
├── requirements.txt               # Python dependencies
├── .env                           # Your credentials & scraper configuration
├── LICENSE                        # MIT License
│
├── database/
│   └── db.py                      # SQLite initialization & lead deduplication
│
├── scraper/
│   ├── maps_scraper.py            # Google Maps business scraper
│   ├── facebook_scraper_2.py      # Facebook buyer-intent scraper (Serper)
│   └── linkedin_scraper.py        # LinkedIn professional & decision-maker scraper
│
├── shortlister/
│   └── shortlist.py               # Scale and chain-filtering logic
│
├── auditor/
│   └── audit.py                   # Playwright infrastructure checker
│
├── reporter/
│   └── report_generator.py        # ReportLab PDF builder
│
├── emailer/
│   ├── compose.py                 # Email drafting & Excel export
│   └── send.py                    # SMTP dispatch
│
├── approvals/
│   └── approval_gate2.py          # Human review CLI
│
└── data/                          # Output directory
    ├── leads.db                   # Central SQLite state tracker
    ├── agency_leads_tracker.xlsx  # Auto-updating Google Maps sales CRM
    ├── facebook_leads_*.xlsx      # Styled Facebook buyer-intent exports
    ├── linkedin_leads_*.xlsx      # Structured LinkedIn professional lead exports
    ├── drafts/                    # Email .txt drafts
    ├── reports/                   # PDF Infrastructure Reviews
    └── screenshots/               # PNG UI captures
```

---

## 🌍 Changing Your Target

* **Google Maps Targets:** Edit `SEARCH_QUERIES` inside `main.py` to target your preferred industries and cities:

```python
SEARCH_QUERIES = [
    ("real estate agency", "London, UK"),
    ("logistics company", "Manchester, UK"),
    ("manufacturing company", "Leeds, UK"),
    ("healthcare clinic", "London, UK"),
]
```

* **Facebook Country & Location:** Set `FB_COUNTRY_CODE`, `TARGET_LOCATION`, and `FB_LOCATION_IN_QUERY` in `.env`. To adjust the service niches searched on Facebook, edit `SEARCH_BUCKETS` inside `scraper/facebook_scraper_2.py`.
* **LinkedIn Roles & Regions:** Update your target job titles (e.g., Founder, CEO, CTO, Head of Operations), industries, and locations inside `scraper/linkedin_scraper.py` (or its `.env` parameters).

---

## 🗺️ Roadmap

* [x] Google Maps scraping, Playwright auditing, PDF proposals & SMTP approval gate
* [x] Facebook buyer-intent scraper with HR/promo filtering, intent scoring & Excel export
* [x] LinkedIn professional scraper for targeting B2B decision-makers
* [ ] `.env`-configurable custom niches & job-title filters across all scrapers
* [ ] Unified `main.py` CLI flags (`--facebook`, `--linkedin`) for full pipeline orchestration
* [ ] Cross-channel enrichment linking Google Maps companies with LinkedIn decision-makers

---

## ⚖️ Legal & Compliance

> Use responsibly.

* Only target businesses and professionals where B2B outreach is **legally permitted** in your region.
* Comply with **CAN-SPAM** (US), **GDPR** (EU/UK legitimate interest & right to erasure), **CASL** (Canada), and local data privacy laws.
* Respect platform terms of service and maintain a single opt-out/suppression list across all outreach channels.
* Always include your real name, business name, and a clear opt-out method.

---

**CRACK404 Solutions**

*Building robust digital infrastructure for growing enterprises.*