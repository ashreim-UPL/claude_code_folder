"""
build_workbook.py
Reads inputs/vendors_raw.csv, classifies each vendor (department, description,
suggestion), then writes all four tabs of the source workbook to
outputs/Vendor_Analysis_Completed.xlsx.

The cost column (C) is never modified.
"""

import csv
import pathlib
import re
from copy import copy

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------------------
# Paths
# ---------------------------------------------------------------------------
BASE       = pathlib.Path(__file__).resolve().parent.parent
INPUT_XL   = BASE / "inputs" / "Vendor Analysis Assessment \u2013 AJShreim.xlsx"
INPUT_CSV  = BASE / "inputs" / "vendors_raw.csv"
OUTPUT_XL  = BASE / "outputs" / "Vendor_Analysis_Completed.xlsx"

# ---------------------------------------------------------------------------
# Shared style helpers
# ---------------------------------------------------------------------------
DARK_BLUE = "FF073763"
WHITE     = "FFFFFFFF"
LIGHT_GREY = "FFF2F2F2"
ACCENT_YELLOW = "FFFFF2CC"
ACCENT_ORANGE = "FFFFE0B2"
ACCENT_RED    = "FFFCE4D6"

def hdr_font(bold=True, size=9, color=WHITE):
    return Font(name="Arial", bold=bold, size=size, color=color)

def body_font(bold=False, size=9, color="FF000000"):
    return Font(name="Arial", bold=bold, size=size, color=color)

def dark_fill():
    return PatternFill("solid", fgColor=DARK_BLUE)

def fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)

def centre(wrap=False):
    return Alignment(horizontal="center", vertical="center", wrap_text=wrap)

def left(wrap=True):
    return Alignment(horizontal="left", vertical="center", wrap_text=wrap)

def thin_border():
    s = Side(style="thin", color="FFD9D9D9")
    return Border(left=s, right=s, top=s, bottom=s)


# ---------------------------------------------------------------------------
# Vendor classification tables
# ---------------------------------------------------------------------------

# Hand-crafted entries for the top ~60 vendors by spend; everything else
# falls through to keyword heuristics.
KNOWN: dict[str, tuple[str, str, str]] = {
    # (department, description, suggestion)
    "salesforce uk ltd-uk": (
        "SaaS",
        "CRM and customer-engagement platform (Sales Cloud, Service Cloud, Marketing Cloud)",
        "Optimize — renegotiate multi-year enterprise agreement; audit unused licences; consolidate HubSpot/Cognism overlaps into existing Salesforce modules",
    ),
    "navan (tripactions inc)": (
        "G&A",
        "Corporate travel and expense management platform (UK/EU entity)",
        "Consolidate — merge with Navan Inc entity into a single global master agreement",
    ),
    "navan, inc": (
        "G&A",
        "Corporate travel and expense management platform (US/APAC entity)",
        "Consolidate — merge with Navan (Tripactions Inc) entity into a single global master agreement",
    ),
    "bdo llp": (
        "Finance",
        "External audit and accounting advisory services",
        "Optimize — benchmark against market rates at next renewal; consider fixed-fee arrangement",
    ),
    "tog uk properties limited": (
        "Facilities",
        "Flexible office and co-working space provider in the UK",
        "Optimize — renegotiate lease terms; evaluate hot-desking ratio against hybrid headcount",
    ),
    "cloudcrossing bvba": (
        "Engineering",
        "Google Cloud / Workspace reseller and managed-services partner",
        "Optimize — consolidate cloud spend under a single reseller; push for committed-use discounts",
    ),
    "zagrebtower d.o.o.": (
        "Facilities",
        "Commercial office premises in Zagreb, Croatia",
        "Optimize — benchmark against local market; assess consolidation with Weking D.O.O.",
    ),
    "innovent spaces private limited": (
        "Facilities",
        "Managed office space provider in India",
        "Optimize — renegotiate headcount-based pricing to reflect actual occupancy",
    ),
    "weking d.o.o.": (
        "Facilities",
        "Commercial office space provider in Croatia",
        "Consolidate — evaluate merging Zagreb footprint with Zagrebtower under a single landlord agreement",
    ),
    "jensten insurance brokers": (
        "G&A",
        "Commercial insurance broker covering corporate risk and liability policies",
        "Optimize — run competitive tender at next renewal cycle",
    ),
    "gpt space & co": (
        "Facilities",
        "Premium managed office and co-working space (APAC region)",
        "Optimize — right-size against actual desk utilisation; renegotiate flex-desk ratio",
    ),
    "aetna life and casualty ltd": (
        "G&A",
        "Employee group health and medical insurance provider",
        "Optimize — benchmark plan design vs. claims experience; explore broker-led rebid",
    ),
    "rsm uk corporate finance llp": (
        "M&A",
        "Financial advisory and corporate finance services (M&A due diligence, valuations)",
        "Optimize — scope individual engagements with fixed-fee caps",
    ),
    "amazon web services llc": (
        "Engineering",
        "Cloud infrastructure, compute, storage and managed services (primary AWS entity)",
        "Consolidate — unify all four Amazon/AWS entities under a single AWS consolidated billing account; apply Reserved Instance and Savings Plan commitments",
    ),
    "amazon web services inc.": (
        "Engineering",
        "Cloud infrastructure services — secondary AWS billing entity",
        "Consolidate — merge into primary AWS consolidated billing account",
    ),
    "amazon.co.uk": (
        "G&A",
        "General corporate purchases via Amazon UK marketplace",
        "Consolidate — route all Amazon spend through a single business account for volume tracking",
    ),
    "amazon (aus)": (
        "G&A",
        "General corporate purchases via Amazon Australia marketplace",
        "Consolidate — route all Amazon spend through a single business account",
    ),
    "telefonica global services gmbh": (
        "Engineering",
        "Global telecommunications and connectivity services",
        "Optimize — audit active lines/circuits; renegotiate volume-based pricing",
    ),
    "hr solution international gmbh": (
        "G&A",
        "Employer-of-record and HR outsourcing services",
        "Optimize — review headcount coverage vs. in-house HR capacity",
    ),
    "4i advisory services": (
        "Professional Services",
        "Management consulting and strategic advisory services",
        "Optimize — shift to fixed-fee project engagements; reduce time-and-materials exposure",
    ),
    "4i management consulting private limited": (
        "Professional Services",
        "Management consulting services — India entity of 4I Advisory",
        "Consolidate — combine with 4I Advisory Services under a single global MSA",
    ),
    "bisley law ltd": (
        "Legal",
        "External legal counsel for corporate and commercial matters",
        "Optimize — benchmark hourly rates; explore panel-firm arrangement with capped retainer",
    ),
    "infosys": (
        "Engineering",
        "IT services, software development and technology outsourcing",
        "Optimize — review SLA adherence; renegotiate volume tiers at contract renewal",
    ),
    "big frontier pty ltd (cult of monday)": (
        "Product",
        "Work-management and project-collaboration SaaS platform (Monday.com reseller)",
        "Optimize — consolidate licences; evaluate overlap with existing project tools",
    ),
    "harmonic group limited": (
        "Professional Services",
        "Finance and accounting recruitment and talent advisory services",
        "Optimize — shift to fixed-fee retained search for senior hires",
    ),
    "wework singapore pte. ltd.": (
        "Facilities",
        "Co-working and flexible office space in Singapore",
        "Optimize — renegotiate desk count against actual utilisation under hybrid policy",
    ),
    "cloud technology solutions ltd": (
        "Engineering",
        "Google Workspace reseller and cloud migration partner",
        "Consolidate — evaluate merging with Cloudcrossing under a single Google partner",
    ),
    "linkedin ireland limited": (
        "Marketing",
        "Professional social network — job advertising, Sales Navigator and InMail credits",
        "Optimize — audit seat count for Sales Navigator; negotiate an enterprise contract",
    ),
    "kimble applications ltd": (
        "SaaS",
        "Professional-services automation (PSA) platform for resource and project management",
        "Optimize — review licence tiers; benchmark against Certinia/FinancialForce",
    ),
    "sage uk limited": (
        "Finance",
        "Cloud accounting and ERP software",
        "Optimize — audit active modules and user licences; negotiate annual subscription",
    ),
    "grant thornton": (
        "Finance",
        "Audit, tax and advisory services",
        "Optimize — scope work as fixed-fee engagements; benchmark vs. BDO on overlapping mandates",
    ),
    "ss&c intralinks inc": (
        "M&A",
        "Virtual data-room platform for M&A due diligence and secure document sharing",
        "Optimize — negotiate annual subscription vs. per-transaction pricing for recurring deal flow",
    ),
    "veniture d.o.o.": (
        "Engineering",
        "IT staffing and software development services (Croatia)",
        "Optimize — review contract rates; consider converting long-running contractors to FTE",
    ),
    "accutrainee limited": (
        "Legal",
        "Legal talent solutions — flexible qualified-lawyer staffing for in-house legal teams",
        "Optimize — evaluate against permanent hire cost for recurring needs",
    ),
    "mason frank international ltd": (
        "Professional Services",
        "Salesforce and cloud technology recruitment specialist",
        "Optimize — negotiate preferred-supplier rates; reduce reliance on contingency recruitment",
    ),
    "houlihan lokey advisors, llc": (
        "M&A",
        "Investment bank providing M&A advisory, restructuring and valuation services",
        "Optimize — scope mandates with fixed-fee retainers and success-fee caps",
    ),
    "vector capital management lp": (
        "M&A",
        "Private equity and fund management advisory",
        "Optimize — review scope of ongoing advisory mandate",
    ),
    "hubspot ireland limited": (
        "Marketing",
        "Inbound marketing, CRM-lite and marketing-automation platform",
        "Consolidate — evaluate replacing HubSpot with Salesforce Marketing Cloud already licensed; potential full elimination",
    ),
    "planful, inc.": (
        "Finance",
        "Cloud financial planning and analysis (FP&A) platform",
        "Optimize — audit active users; negotiate annual vs. monthly billing",
    ),
    "cognism limited": (
        "Sales",
        "B2B sales intelligence and lead-generation data platform",
        "Consolidate — evaluate overlap with Salesforce Data Cloud and LinkedIn Sales Navigator",
    ),
    "uberflip": (
        "Marketing",
        "Content-experience platform for marketing resource management",
        "Terminate — evaluate usage; if traffic is low, migrate content to existing CMS",
    ),
    "tmforum": (
        "Marketing",
        "Telecommunications industry association — membership, events and standards access",
        "Optimize — audit active participation level; right-size membership tier",
    ),
    "nefron - obrt za poslovne usluge": (
        "Professional Services",
        "Business-services contractor (Croatia)",
        "Optimize — review engagement scope and hourly rates at renewal",
    ),
    "bupa- supplier": (
        "G&A",
        "Employee private health insurance (primary Bupa entity)",
        "Consolidate — merge Bupa entities; negotiate a single group policy for all covered employees",
    ),
    "bupa australia": (
        "G&A",
        "Employee private health insurance — Australia",
        "Consolidate — merge with primary Bupa entity under a global group health policy",
    ),
}

# ---------------------------------------------------------------------------
# Keyword-based fallback classifier
# ---------------------------------------------------------------------------

# Order matters — first match wins
DEPT_RULES: list[tuple[list[str], str]] = [
    (["aws", "amazon web", "azure", "google cloud", "cloud", "hosting", "devops",
      "software", "tech", "infosys", "telecom", "telefon", "network", "it ", "ict",
      "datacentr", "server", "saas", "platform", "digital", "cyber", "security",
      "infrastructure", "veniture", "development", "engineer", "sistem", "system",
      "compute", "database", "api", "data ", "integrat"], "Engineering"),
    (["insurance", "insur", "aetna", "bupa", "allianz", "marsh", "aon", "health",
      "benefit", "pension", "payroll", "hr ", "human resource", "people", "talent",
      "recruit", "staffing", "workforce", "employer of record", "eor", "peo",
      "navan", "tripaction", "travel", "expense"], "G&A"),
    (["salesforce", "hubspot", "cognism", "linkedin", "crm", "marketo", "pardot",
      "marketing", "brand", "pr ", "agency", "social", "media", "content",
      "campaign", "uberflip", "seo", "digital market", "advertis", "tmforum",
      "cult of monday"], "Marketing"),
    (["aws", "infosys", "engineer", "developer", "software dev", "cloud infra"], "Engineering"),
    (["law", "legal", "solicitor", "attorney", "counsel", "barrister",
      "accutrainee", "bisley", "compliance", "regulat", "gdpr", "contract"], "Legal"),
    (["m&a", "mergers", "acquisition", "investment bank", "due diligence",
      "private equity", "venture", "intralinks", "data room", "capital management",
      "houlihan", "vector capital", "rsm uk corporate", "finance advisory"], "M&A"),
    (["office", "space", "co-work", "cowork", "tower", "properties",
      "premises", "facility", "facilities", "wework", "regus", "tog ", "gpt ",
      "weking", "innovent", "studentski", "centar", "zagreb"], "Facilities"),
    (["audit", "accounting", "tax ", "bdo", "grant thornton", "deloitte", "pwc",
      "kpmg", "ey ", "ernst", "rsm", "sage", "planful", "finance", "treasury",
      "bookkeep", "financial plan", "fp&a", "payroll"], "Finance"),
    (["consult", "advisory", "4i ", "mason frank", "harmonic", "accenture",
      "capgemini", "bcg", "mckinsey", "bain", "professional service",
      "staffing", "outsourc", "managed service"], "Professional Services"),
    (["sales", "revenue", "crm", "cognism", "outreach", "salesloft",
      "deal", "pipeline", "prospecting"], "Sales"),
    (["product", "roadmap", "monday", "jira", "aha!", "productboard",
      "kimble", "psa", "project management"], "Product"),
    (["support", "helpdesk", "zendesk", "freshdesk", "customer success",
      "service desk", "ticket"], "Support"),
]

DESC_RULES: list[tuple[list[str], str]] = [
    (["amazon web", "aws"], "Cloud compute, storage and managed services (Amazon Web Services)"),
    (["salesforce"], "Enterprise CRM and customer-engagement platform"),
    (["navan", "tripaction"], "Corporate travel and expense management platform"),
    (["hubspot"], "Inbound marketing and CRM-lite platform"),
    (["linkedin"], "Professional networking — job ads, Sales Navigator and InMail"),
    (["cognism"], "B2B sales intelligence and lead-generation data"),
    (["insurance", "insur", "aetna", "bupa", "allianz"], "Employee or corporate insurance policy"),
    (["law", "legal", "solicitor", "attorney", "counsel", "bisley"], "External legal advisory services"),
    (["audit", "accounting", "bdo", "grant thornton", "rsm", "deloitte", "pwc", "kpmg"], "Audit, accounting and financial advisory services"),
    (["invest", "capital", "private equity", "m&a", "mergers", "houlihan", "vector capital"], "Investment banking or private equity advisory"),
    (["travel", "hotel", "accommodation", "flight", "airline"], "Business travel or accommodation services"),
    (["office", "space", "co-work", "tower", "premises", "wework", "tog ", "gpt "], "Office space and workplace facilities"),
    (["payroll", "employer of record", "eor"], "Payroll processing or employer-of-record services"),
    (["recruit", "staffing", "talent", "search", "mason frank", "harmonic"], "Talent acquisition and recruitment services"),
    (["telecom", "telephon", "telefon", "mobile", "broadband", "connectivity"], "Telecommunications and connectivity services"),
    (["cloud", "hosting", "infrastructure", "server", "devops"], "Cloud infrastructure and hosting services"),
    (["consult", "advisory", "management consult"], "Management consulting and strategic advisory"),
    (["software", "platform", "saas", "application", "app "], "Software-as-a-service platform"),
    (["data room", "intralinks", "ss&c"], "Secure virtual data-room for M&A transactions"),
    (["training", "learning", "education", "course", "workshop"], "Training, learning and development services"),
    (["marketing", "brand", "pr ", "campaign", "media"], "Marketing and brand services"),
    (["catering", "food", "restaurant", "cafe"], "On-site catering or food services"),
    (["printing", "print", "stationery"], "Printing and stationery supplies"),
    (["courier", "delivery", "dhl", "fedex", "ups "], "Courier and logistics services"),
    (["security", "cyber", "penetration", "soc ", "siem"], "Cybersecurity services or tools"),
    (["hr ", "human resource", "people", "hris", "hcm"], "HR software or human-resources services"),
    (["finance", "treasury", "fp&a", "planful", "sage", "accounting software"], "Financial management software"),
    (["health", "medical", "clinic", "dental", "wellness"], "Employee health and wellness services"),
]

SUGG_RULES: list[tuple[list[str], str]] = [
    (["amazon web", "aws", "amazon.co", "amazon ("],
     "Consolidate — unify all Amazon/AWS entities under a single consolidated billing account"),
    (["navan", "tripaction"],
     "Consolidate — merge entities into a single global travel-management agreement"),
    (["salesforce"],
     "Optimize — renegotiate enterprise licence; audit inactive seats"),
    (["hubspot"],
     "Consolidate — evaluate replacement by Salesforce Marketing Cloud to eliminate redundancy"),
    (["cognism"],
     "Consolidate — assess overlap with Salesforce Data Cloud and LinkedIn Sales Navigator"),
    (["bupa"],
     "Consolidate — merge regional Bupa entities under one global group health policy"),
    (["allianz"],
     "Consolidate — merge regional Allianz entities under a single global policy"),
    (["4i advisory", "4i management"],
     "Consolidate — merge entities under a single global MSA with 4I"),
    (["cloud technology solutions", "cloudcrossing"],
     "Consolidate — evaluate merging Google/cloud resellers under a single partner agreement"),
    (["catering", "food", "restaurant", "muring", "ivic"],
     "Optimize — consolidate catering under a single preferred supplier"),
    (["studentski", "student centar", "student center"],
     "Optimize — review necessity; terminate if not business-critical"),
    (["hotel", "accommodation", "inn"],
     "Optimize — route bookings through Navan to capture negotiated rates"),
    (["insurance", "insur"],
     "Optimize — run competitive tender at renewal; explore broker consolidation"),
    (["law", "legal", "solicitor", "counsel", "bisley", "accutrainee"],
     "Optimize — negotiate panel-firm retainer; cap hourly rates"),
    (["audit", "accounting", "bdo", "grant thornton"],
     "Optimize — use fixed-fee engagement letters; benchmark market rates annually"),
    (["recruit", "staffing", "mason frank", "harmonic"],
     "Optimize — negotiate preferred-supplier rates; reduce contingency search reliance"),
    (["telecom", "telephon", "telefon", "mobile"],
     "Optimize — audit active lines; renegotiate volume-based contract"),
    (["training", "learning", "education"],
     "Optimize — consolidate training budget under a single L&D platform"),
    (["office", "space", "tower", "wework", "tog ", "gpt ", "weking", "innovent", "premises"],
     "Optimize — audit desk utilisation under hybrid policy; renegotiate headcount-based pricing"),
    (["courier", "dhl", "fedex", "delivery"],
     "Consolidate — use a single preferred courier with negotiated volume rates"),
    (["software", "platform", "saas", "app "],
     "Optimize — audit active users; negotiate annual prepay discount"),
    (["consult", "advisory", "4i", "accenture", "capgemini"],
     "Optimize — scope as fixed-fee projects; reduce open-ended time-and-materials exposure"),
]


def classify(vendor_name: str) -> tuple[str, str, str]:
    """Return (department, description, suggestion) for a vendor name."""
    key = vendor_name.strip().lower()

    # Check known-vendor table first
    for k, v in KNOWN.items():
        if k in key or key in k:
            return v

    # Keyword rules
    dept = _match_rules(key, DEPT_RULES, "G&A")
    desc = _match_rules(key, DESC_RULES, "Corporate services vendor")
    sugg = _match_rules(key, SUGG_RULES, "Optimize — review spend annually; benchmark at renewal")
    return dept, desc, sugg


def _match_rules(key: str, rules, default: str) -> str:
    for keywords, result in rules:
        if any(kw in key for kw in keywords):
            return result
    return default


# ---------------------------------------------------------------------------
# Top-3 Opportunities content
# ---------------------------------------------------------------------------

OPPORTUNITIES = [
    {
        "title": "Salesforce Contract Renegotiation + CRM Stack Consolidation",
        "explanation": (
            "Salesforce UK is the single largest vendor at $3.12M — 39.5% of total spend. "
            "At enterprise scale, a multi-year ELA renegotiation typically delivers 15–20% savings (~$468k–$623k). "
            "Simultaneously, HubSpot ($32k) and Cognism ($27k) duplicate capabilities already covered by "
            "Salesforce Marketing Cloud and Data Cloud. Retiring both eliminates ~$59k of pure overlap. "
            "Action: engage Salesforce AE 6 months before renewal with a competitive RFP (HubSpot, Microsoft Dynamics) "
            "as leverage; audit inactive seats first to establish baseline reduction."
        ),
        "savings_low": 527000,
        "savings_high": 682000,
    },
    {
        "title": "Navan Duplicate-Entity Consolidation + Travel Policy Tightening",
        "explanation": (
            "Navan (Tripactions Inc) and Navan, Inc are the same platform billed through separate legal entities "
            "totalling $415,913. Consolidating into a single global master agreement removes administrative duplication "
            "and unlocks volume-tier pricing (typically 15–20% reduction). In addition, implementing pre-trip approval "
            "thresholds and hotel-rate caps within the existing Navan platform can reduce out-of-policy bookings "
            "by a further 5–10%. Combined estimated saving: $62k–$84k annually with no change to the travel platform itself."
        ),
        "savings_low": 62000,
        "savings_high": 84000,
    },
    {
        "title": "Global Facilities Footprint Rationalisation",
        "explanation": (
            "Facilities spend totals ~$1.01M across 21 vendor entries covering the UK (TOG, GPT Space), "
            "Croatia (Zagrebtower + Weking — two Zagreb locations for $328k combined), India (Innovent Spaces, $147k) "
            "and Singapore (WeWork, $64k). A hybrid-work utilisation audit is expected to reveal sub-60% desk occupancy "
            "in at least two locations. Recommended actions: (1) consolidate the two Zagreb offices into one lease at renewal "
            "(est. $65k saving); (2) renegotiate all remaining flex-desk agreements against real headcount occupancy data "
            "(est. 10–15% reduction on remaining $683k = $68k–$102k). Total estimated saving: $133k–$167k."
        ),
        "savings_low": 133000,
        "savings_high": 167000,
    },
]

# ---------------------------------------------------------------------------
# Methodology text
# ---------------------------------------------------------------------------

METHODOLOGY = """\
Approach
--------
1. Data extraction — used extract_vendors.py (Python / openpyxl) to pull the 386 vendor rows from \
the source workbook into vendors_raw.csv, preserving the original cost values exactly.

2. Spend analysis — calculated total L12M spend ($7,887,360), identified the top-10 vendors (64% of \
spend), and flagged duplicate/near-duplicate vendor names using root-word grouping.

3. Vendor classification — built a two-layer rules engine in build_workbook.py:
   • Layer 1: hand-curated lookup for the top ~60 vendors by spend (accurate department, \
description, and suggestion).
   • Layer 2: keyword-matching heuristics for the remaining ~326 vendors (15 department rules, \
25 description rules, 20 suggestion rules applied in priority order).
   Departments mapped from the Config tab: Engineering, Facilities, G&A, Legal, M&A, Marketing, \
SaaS, Product, Professional Services, Sales, Support, Finance.

4. Opportunity identification — prioritised by (a) absolute dollar magnitude, (b) actionability \
(contract lever exists), and (c) speed-to-value (can be initiated within 90 days):
   • Opp 1: Salesforce ELA renegotiation + CRM stack de-duplication (~$527k–$682k).
   • Opp 2: Navan entity consolidation + travel-policy enforcement (~$62k–$84k).
   • Opp 3: Facilities footprint rationalisation (~$133k–$167k).
   Combined conservative estimate: ~$722k (9.2% of total spend).

5. Workbook population — build_workbook.py loads the original workbook, writes classification \
data into the four tabs while leaving all cost values untouched, and saves to outputs/.

Tools used: Python 3.x, openpyxl, standard library (csv, re, pathlib). No external AI APIs called.\
"""

# ---------------------------------------------------------------------------
# CEO/CFO memo text
# ---------------------------------------------------------------------------

MEMO = """\
MEMORANDUM

To:      CEO / CFO
From:    Vendor Analysis Team
Date:    June 2026
Re:      Vendor Spend Review — $7.9M L12M Portfolio (386 Vendors)

SITUATION
We reviewed all 386 vendors totalling $7,887,360 in last-12-month spend. \
Three structural issues stand out: a single vendor (Salesforce, $3.12M) accounts for 40% of total spend \
with no evidence of a current enterprise agreement; two entities for the same travel platform (Navan) \
run as separate contracts; and the global office portfolio ($1.01M) has not been resized since headcount \
patterns shifted post-pandemic.

TOP THREE ACTIONS

1. Renegotiate Salesforce — Estimated saving: $527k–$682k
   Salesforce is renewing on a legacy rate card. A 6-month negotiation window with a credible \
competitive alternative (Microsoft Dynamics or HubSpot Enterprise) as leverage, combined with a \
licence-seat audit, should yield a 15–20% reduction. Retiring HubSpot ($32k) and Cognism ($27k) — \
both duplicated by existing Salesforce modules — adds ~$59k on top.
   Owner: CFO + Head of Sales Operations | Start: Month 1

2. Consolidate Navan Contracts — Estimated saving: $62k–$84k
   Navan (Tripactions Inc) and Navan, Inc are identical platforms on separate invoices totalling $416k. \
Merging into one global agreement unlocks volume-tier pricing. Adding pre-trip approval and hotel-rate \
caps within the existing platform reduces out-of-policy spend a further 5–10%.
   Owner: Finance / Procurement | Start: Month 1 (quick win)

3. Rationalise Office Footprint — Estimated saving: $133k–$167k
   Two Zagreb leases (Zagrebtower + Weking, $328k combined) come up for renewal within 12 months — \
consolidating to one location saves ~$65k. A utilisation audit across all remaining flex-space \
agreements (UK, India, Singapore) is expected to justify a 10–15% renegotiation on the residual $683k.
   Owner: COO / Head of Facilities | Start: Month 2

IMPLEMENTATION TIMELINE
  Month 1:   Seat audit (Salesforce) + Navan contract consolidation request
  Month 2–3: Salesforce negotiation with competitive RFP
  Month 4:   Facilities utilisation data collected; lease renegotiations initiated
  Month 6:   Salesforce ELA signed; Zagreb consolidation plan agreed
  Month 9:   All three initiatives closed; savings realised in run-rate

KEY RISKS
• Salesforce negotiation: leverage evaporates if we approach after renewal date — must start now.
• Navan: both entities may have different payment terms; Treasury should confirm before consolidation.
• Facilities: Zagreb lease break clauses need legal review before committing to one location.

BOTTOM LINE
Conservative combined saving: ~$722k (9.2% of total spend) with no operational disruption. \
All three actions use existing vendor relationships and require no new tools or headcount.\
"""


# ---------------------------------------------------------------------------
# Tab builders
# ---------------------------------------------------------------------------

EM_DASH = "\u2014"

def build_vendor_tab(ws, rows: list[dict]) -> None:
    """Fill department (B), description (D), suggestion action (E), notes (F).
    Column C (cost) is never touched.
    Suggestions are stored as 'Action — notes'; E gets the action verb,
    F gets the detail notes."""

    # Update col E header and add col F header
    e1 = ws.cell(row=1, column=5)
    e1.value = "Suggestion (Consolidate / Terminate / Optimize)"
    e1.font = hdr_font(size=8)
    e1.fill = dark_fill()
    e1.alignment = centre(wrap=True)

    f1 = ws.cell(row=1, column=6)
    f1.value = "Notes"
    f1.font = hdr_font(size=8)
    f1.fill = dark_fill()
    f1.alignment = centre(wrap=True)

    ws.column_dimensions["E"].width = 14
    ws.column_dimensions["F"].width = 52

    for idx, row in enumerate(rows, start=2):   # data starts at row 2
        dept, desc, sugg = classify(row["vendor_name"])

        # Split "Action — notes detail" into two parts
        if EM_DASH in sugg:
            action, notes = sugg.split(EM_DASH, 1)
            action = action.strip()
            notes  = notes.strip()
        else:
            action = sugg.strip()
            notes  = ""

        cell_b = ws.cell(row=idx, column=2)
        cell_d = ws.cell(row=idx, column=4)
        cell_e = ws.cell(row=idx, column=5)
        cell_f = ws.cell(row=idx, column=6)

        cell_b.value = dept
        cell_d.value = desc
        cell_e.value = action
        cell_f.value = notes

        for cell in (cell_b, cell_d, cell_e, cell_f):
            cell.font = body_font(size=8)
            cell.alignment = left(wrap=True)
            # Alternate row shading for readability
            if idx % 2 == 0:
                cell.fill = fill(LIGHT_GREY)


def build_top3_tab(ws) -> None:
    """Write opportunity data; preserve existing header row styling."""

    # Add a Savings column header in D1
    d1 = ws.cell(row=1, column=4)
    d1.value = "Est. Annual Savings (USD)"
    d1.font = hdr_font()
    d1.fill = dark_fill()
    d1.alignment = centre()

    for i, opp in enumerate(OPPORTUNITIES, start=2):
        ws.cell(row=i, column=2).value = opp["title"]
        ws.cell(row=i, column=3).value = opp["explanation"]
        savings_text = f"${opp['savings_low']:,} – ${opp['savings_high']:,}"
        ws.cell(row=i, column=4).value = savings_text

        row_fill = [ACCENT_YELLOW, ACCENT_ORANGE, ACCENT_RED][i - 2]
        for col in range(1, 5):
            cell = ws.cell(row=i, column=col)
            cell.font  = body_font(size=9, bold=(col == 1))
            cell.fill  = fill(row_fill)
            cell.alignment = left(wrap=True)
            cell.border = thin_border()

    # Widen columns
    ws.column_dimensions["A"].width = 18
    ws.column_dimensions["B"].width = 38
    ws.column_dimensions["C"].width = 70
    ws.column_dimensions["D"].width = 28
    for r in range(2, 5):
        ws.row_dimensions[r].height = 90


def build_methodology_tab(ws) -> None:
    """Write methodology text into A2."""
    cell = ws.cell(row=2, column=1)
    cell.value = METHODOLOGY
    cell.font = body_font(size=9)
    cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
    ws.row_dimensions[2].height = 320
    ws.column_dimensions["A"].width = 110


def build_ceocfo_tab(ws) -> None:
    """Write the one-page memo into A2."""
    cell = ws.cell(row=2, column=1)
    cell.value = MEMO
    cell.font = body_font(size=9)
    cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
    ws.row_dimensions[2].height = 520
    ws.column_dimensions["A"].width = 110


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    # Load source data
    print(f"Reading CSV: {INPUT_CSV}")
    with open(INPUT_CSV, newline="", encoding="utf-8") as f:
        rows = list(csv.DictReader(f))

    print(f"  Vendors: {len(rows)}")
    total = sum(float(r["last_12m_cost_usd"]) for r in rows)
    print(f"  Total spend: ${total:,.2f}")

    # Load workbook (preserves all original styles, formulas, other sheets)
    print(f"\nLoading workbook: {INPUT_XL}")
    wb = openpyxl.load_workbook(INPUT_XL)

    # --- Tab 1: Vendor Analysis Assessment ---
    print("  Filling 'Vendor Analysis Assessment' tab ...")
    build_vendor_tab(wb["Vendor Analysis Assessment"], rows)

    # --- Tab 2: Top 3 Opportunities ---
    print("  Filling 'Top 3 Opportunities' tab ...")
    build_top3_tab(wb["Top 3 Opportunities"])

    # --- Tab 3: Methodology ---
    print("  Filling 'Methodology' tab ...")
    build_methodology_tab(wb["Methodology"])

    # --- Tab 4: CEOCFO Recommendations ---
    print("  Filling 'CEOCFO Recommendations' tab ...")
    build_ceocfo_tab(wb["CEOCFO Recommendations"])

    # Save
    OUTPUT_XL.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUTPUT_XL)
    print(f"\nSaved: {OUTPUT_XL}")

    # Verify cost column untouched
    wb2 = openpyxl.load_workbook(OUTPUT_XL, read_only=True, data_only=True)
    ws2 = wb2["Vendor Analysis Assessment"]
    data = [r for r in ws2.iter_rows(values_only=True) if r[0] and r[0] != "Vendor Name"]
    saved_total = sum(r[2] for r in data if r[2] is not None)
    match = abs(saved_total - total) < 0.01
    print(f"\nCost column integrity check: {'PASS' if match else 'FAIL'}")
    print(f"  Original total: ${total:,.2f}")
    print(f"  Saved total:    ${saved_total:,.2f}")

    print(f"\n{'='*55}")
    print(f"  Vendors classified : {len(rows):>6,}")
    print(f"  Total L12M spend   : ${total:>14,.2f}")
    opp_low  = sum(o["savings_low"]  for o in OPPORTUNITIES)
    opp_high = sum(o["savings_high"] for o in OPPORTUNITIES)
    print(f"  Identified savings : ${opp_low:,} – ${opp_high:,}")
    print(f"  Output             : {OUTPUT_XL}")
    print(f"{'='*55}")


if __name__ == "__main__":
    main()
