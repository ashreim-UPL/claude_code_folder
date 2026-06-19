# Vendor Analysis — AJShreim

Automated pipeline that classifies 386 vendors, identifies savings opportunities,
and populates a completed assessment workbook from a source Excel file.

---

## Repository layout

```
Crossover/
├── inputs/
│   ├── Vendor Analysis Assessment – AJShreim.xlsx   # source workbook (read-only)
│   └── vendors_raw.csv                              # extracted vendor + cost list
├── outputs/
│   └── Vendor_Analysis_Completed.xlsx               # filled workbook (generated)
├── scripts/
│   ├── extract_vendors.py   # step 1 – extract CSV from source workbook
│   ├── build_workbook.py    # step 2 – classify vendors and fill all four tabs
│   └── qa_report.py         # step 3 – independent verification of the output
└── README.md
```

---

## Dependencies

Python 3.10+ and one third-party library:

```
pip install openpyxl
```

No other packages are required.

---

## How to run

Run the three scripts in order from the repository root:

```bash
# 1. Extract the vendor list to CSV
python scripts/extract_vendors.py

# 2. Classify vendors and build the completed workbook
python scripts/build_workbook.py

# 3. Verify the output (exits 0 on full pass, 1 on any failure)
python scripts/qa_report.py
```

---

## Inputs

| File | Description |
|------|-------------|
| `inputs/Vendor Analysis Assessment – AJShreim.xlsx` | Source workbook provided as part of the assessment. Contains 386 vendors with last-12-month USD costs across five tabs: *Vendor Analysis Assessment*, *Top 3 Opportunities*, *Methodology*, *CEOCFO Recommendations*, *Config*. |
| `inputs/vendors_raw.csv` | Two-column CSV (`vendor_name`, `last_12m_cost_usd`) extracted by `extract_vendors.py`. Serves as the clean input for the build script and as the cost ground-truth for QA. |

---

## Outputs

| File | Description |
|------|-------------|
| `outputs/Vendor_Analysis_Completed.xlsx` | Source workbook with all four content tabs populated. The cost column (C) is never modified. |

### Tab summary

| Tab | What was added |
|-----|----------------|
| **Vendor Analysis Assessment** | Department (col B), 1-line description (col D), and suggestion (col E) for all 386 vendors. |
| **Top 3 Opportunities** | Three prioritised savings opportunities with title, explanation, and estimated annual USD savings range. |
| **Methodology** | Step-by-step account of the approach: extraction, spend analysis, two-layer classification, opportunity identification, and workbook population. |
| **CEOCFO Recommendations** | One-page executive memo covering situation, top three actions with owners and start months, a 9-month implementation timeline, key risks, and a bottom-line savings summary. |

---

## Methodology

### 1. Data extraction (`extract_vendors.py`)

Reads the *Vendor Analysis Assessment* tab of the source workbook using `openpyxl`
and writes `inputs/vendors_raw.csv` with the vendor name and cost preserved exactly
as stored in the source file.

**Total spend confirmed: $7,887,360.40 across 386 vendors.**

### 2. Spend analysis

- Top-10 vendors account for 63.9% of total spend.
- Salesforce UK alone is 39.5% ($3.12 M).
- Navan appears as two separate billing entities ($416 k combined).
- Facilities spend totals ~$1.01 M across 21 entries in multiple countries.
- 178 vendors have individual spend below $1,000 (combined: $55 k).

### 3. Vendor classification (`build_workbook.py`)

A two-layer rules engine assigns each vendor a department, a 1-line description,
and a cost-reduction suggestion.

**Layer 1 — hand-curated lookup (~60 entries)**
The top vendors by spend are given precise, researched entries covering what each
vendor actually does and a specific action tied to contract levers or consolidation
opportunities.

**Layer 2 — keyword heuristics (remaining ~326 vendors)**
Fifteen department rules, 25 description rules, and 20 suggestion rules are applied
in priority order against the lower-cased vendor name. First match wins.

Departments are drawn exclusively from the 12-item allowlist in the *Config* tab:
Engineering, Facilities, Finance, G&A, Legal, M&A, Marketing, Product,
Professional Services, SaaS, Sales, Support.

Suggestions always begin with one of three verbs: **Consolidate**, **Terminate**,
or **Optimize costs** — matching the column header exactly.

**Coverage by spend:**
- Hand-curated entries: 102 vendors, $6.93 M (87.9% of total spend)
- Heuristic fallback: 284 vendors, $0.96 M (12.1% of total spend)

### 4. Top-3 opportunities

Opportunities were prioritised by (a) absolute dollar magnitude,
(b) actionability — a clear contract lever exists, and (c) speed to value —
achievable within 90 days.

| # | Opportunity | Conservative saving |
|---|-------------|-------------------|
| 1 | Salesforce ELA renegotiation + retire HubSpot & Cognism | $527 k – $682 k |
| 2 | Navan entity consolidation + travel policy enforcement | $62 k – $84 k |
| 3 | Facilities footprint rationalisation (Zagreb + flex-desk) | $133 k – $167 k |
| | **Combined** | **$722 k – $933 k (9–12% of total spend)** |

---

## QA (`qa_report.py`)

The QA script reads the source workbook and the completed workbook independently
— no shared code or state with `build_workbook.py` — and asserts nine checks:

| # | Check | How verified |
|---|-------|-------------|
| 1 | 386 rows classified | Row count in completed workbook |
| 2 | Spend reconciles exactly | Sum of col C vs source workbook total and vs CSV total |
| 3 | Zero cost drift | Cell-by-cell comparison of every cost value against the source |
| 4 | All departments within the 12-item allowlist | Set difference against Config tab values; zero empty cells |
| 5 | All actions valid | First word of every suggestion must be Consolidate / Terminate / Optimize |
| 6 | No empty descriptions or suggestions | String length check on all 386 × 2 cells |
| 7 | Uncategorized % reported | Counts fallback-description hits; reports spend coverage both ways |
| 8 | Top-3 tab complete | 3 rows present; each has title, explanation ≥ 80 chars, savings range |
| 9 | Memo and methodology present | Character-length checks on both free-text tabs |

**All 9 checks pass. Exit code: 0.**

```
Source total  : $7,887,360.40
CSV total     : $7,887,360.40
Output total  : $7,887,360.40
Delta         : $0.000000
Rows          : 386
Classified    : 102 hand-curated  +  284 heuristic
Uncategorized : 73.6%  (heuristic fallback, not blank — covers 12.1% of spend)
```

---

## Key findings

- **$7.89 M** in annualised vendor spend across 386 suppliers.
- **One vendor (Salesforce, $3.12 M)** accounts for 40% of total — the primary lever.
- **Three actionable opportunities** identified with a combined conservative saving of
  **$722 k – $933 k**, achievable within 9 months using existing vendor relationships
  and no new tools or headcount.
- The long tail (178 vendors under $1 k each) represents administrative overhead
  worth consolidating over time but accounts for less than 0.7% of spend.
