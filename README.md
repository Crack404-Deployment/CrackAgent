```markdown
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

**Find established businesses → Audit digital infrastructure → Pitch custom software → Get clients. Automatically.**

[![Python](https://img.shields.io/badge/Python-3.10%2B-3776AB?style=for-the-badge&logo=python&logoColor=white)](https://python.org)
[![Playwright](https://img.shields.io/badge/Scraping-Playwright-45ba4b?style=for-the-badge&logo=playwright&logoColor=white)](https://playwright.dev)
[![License](https://img.shields.io/badge/License-MIT-22c55e?style=for-the-badge)](LICENSE)

<br/>

> Built by **CRACK404**  
> An enterprise-grade agent running autonomous outreach for software agencies.

<br/>

[🚀 Quick Start](#-quick-start) · [⚙️ How It Works](#-how-it-works) · [📁 Project Structure](#-project-structure) · [🗺️ Roadmap](#-roadmap)

</div>

---

## 💡 What Is CrackAgent?

CrackAgent is a **fully autonomous lead generation pipeline** designed specifically for software development agencies. It finds established, mid-market businesses on Google Maps, analyzes their digital infrastructure for automation gaps, generates a highly professional PDF infrastructure review, and drafts personalized outreach pitching custom web apps, ERPs, and portals.

```text
You set the industry → CrackAgent handles the prospecting & pitching

```

No manual prospecting. No generic templates.
Every outreach campaign is driven by a deep, customized analysis of the prospect's actual digital presence, seamlessly exported to an Excel tracking dashboard for your sales team.

---

## 🎬 The Pipeline at a Glance

```text
┌──────────┬──────────┬───────────┬──────────┬──────────┬──────────┐
│  SCRAPE  │ SHORTLIST│   AUDIT   │  REPORT  │  DRAFT   │  EXPORT  │
│          │          │           │          │          │          │
│ Google   │ Rule-    │ Playwright│ PDF per  │ Cold     │ Logs to  │
│ Maps     │ based    │ checks UI,│ business │ email    │ Excel    │
│ → CSVs   │ scale    │ portals,  │ metrics  │ focusing │ Tracker  │
│          │ filter   │ & forms   │ & ROI    │ on ERPs  │ (.xlsx)  │
└──────────┴──────────┴───────────┴──────────┴──────────┴──────────┘
        ↓                                               ↓
  leads.db tracks everything              Ready for human review
  — no duplicate runs ever                before final dispatch

```

---

## ✨ Features

| Feature | Details |
| --- | --- |
| 🗺️ **Google Maps Scraping** | Finds businesses by industry + location, saves timestamped CSVs |
| 📊 **Scale Filtering** | Algorithmically identifies mid-market targets, filtering out massive chains |
| 🔍 **Infrastructure Auditing** | Checks for client portals, digital forms, mobile layouts, and security |
| 📸 **Visual Snapshots** | Full-page screenshot of each business's digital storefront |
| 📄 **PDF Report Generation** | Professional "Digital Infrastructure Review" with automation ROI estimates |
| 📝 **Smart Email Drafts** | Pitches custom software, ERPs, and workflow automation dynamically |
| 📈 **Excel CRM Export** | Automatically logs all qualified leads into a styled `.xlsx` tracker |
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

Open `.env` and configure your database and email credentials:

```env
# ── Email (SMTP) ───────────────────────────────────────
SMTP_HOST=smtp.gmail.com
SMTP_PORT=587
SMTP_USER=you@crack404.com
SMTP_PASSWORD=your-app-password
SENDER_NAME=Your Name

# ── Target Configuration ───────────────────────────────
GOOGLE_MAPS_API_KEY=your_google_maps_api_key_here

```

### Step 3 — Run It

```bash
python main.py

```

CrackAgent handles the rest. Check your `data/` folder for generated PDFs, text drafts, and the updated `agency_leads_tracker.xlsx`.

---

## ⌨️ All Commands

```bash
# ── Full Pipeline ───────────────────────────────────────────────
python main.py                    # Run the complete pipeline
python main.py --schedule         # Run daily at 9 AM automatically

# ── Individual Modules ─────────────────────────────────────────
python main.py --scrape           # Only scrape Google Maps → saves CSVs
python main.py --shortlist        # Filter businesses by review counts and chain names
python main.py --audit            # Run Playwright infrastructure checks
python main.py --report           # Generate PDF infrastructure reviews
python main.py --compose          # Draft emails and export to Excel tracker
python main.py --send             # Send all approved pending email drafts

# ── Utilities ──────────────────────────────────────────────────
python main.py --sent             # View all successfully sent emails

```

---

## ⚙️ How It Works

### 🗺️ Step 1 — Lead Scraper (`scraper/maps_scraper.py`)

Searches Google Maps for industries prone to operational bottlenecks (e.g., Real Estate, Logistics, Healthcare). Extracts contact info, URLs, and review metrics.

### ⚖️ Step 2 — Target Filter (`shortlister/shortlist.py`)

Analyzes review counts and brand names to exclude massive global franchises (who already have enterprise software) and micro-businesses (who lack the budget).

### 🔍 Step 3 — Infrastructure Auditor (`auditor/audit.py`)

Playwright visits the shortlisted websites looking for missing digital infrastructure: lack of customer login portals, missing dynamic quote forms, missing appointment schedulers, and poor mobile optimization.

### 📄 Step 4 — Proposal Generator (`reporter/report_generator.py`)

Generates a customized **Digital Infrastructure Review** PDF outlining exactly how much administrative time the business is losing to manual workflows, positioning CRACK404 as the automation solution.

### ✉️ Step 5 & 6 — Emailing & CRM Logging (`emailer/compose.py`)

Drafts a concise cold email summarizing the PDF findings. Automatically logs the business details, infrastructure score, and exact file paths into `agency_leads_tracker.xlsx` for the sales team.

### ✅ Step 7 — Final Approval & Dispatch

Run `python approvals/approval_gate2.py` to quickly view drafts and open PDFs before approving them for final SMTP delivery.

---

## 📁 Project Structure

```text
crackagent/
│
├── main.py                        # Entry point & pipeline orchestration
├── requirements.txt               # Python dependencies
├── .env                           # Your credentials
│
├── scraper/
│   └── maps_scraper.py            # Google Maps scraper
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
    ├── agency_leads_tracker.xlsx  # Auto-updating sales CRM
    ├── drafts/                    # Email .txt drafts
    ├── reports/                   # PDF Infrastructure Reviews
    └── screenshots/               # PNG UI captures

```

---

## 🌍 Changing Your Target

CrackAgent is optimized for businesses with operational complexity. Edit `SEARCH_QUERIES` inside `main.py` to target your preferred local markets:

```python
SEARCH_QUERIES = [
    ("real estate agency", "London, UK"),
    ("logistics company", "Manchester, UK"),
    ("manufacturing company", "Leeds, UK"),
    ("healthcare clinic", "London, UK"),
]

```

---

## ⚖️ Legal & Compliance

> Use responsibly.

* Only target businesses where cold email outreach is **legally permitted** in your region.
* Comply with **CAN-SPAM** (US), **GDPR** (EU), and local email marketing regulations.
* Always include your real name, business name, and a clear opt-out method.

---

**CRACK404 Solutions**

*Building robust digital infrastructure for growing enterprises.*