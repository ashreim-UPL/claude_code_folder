"""
qa_report.py
Independent quality-assurance check on outputs/Vendor_Analysis_Completed.xlsx.

Reads the SOURCE workbook and the COMPLETED workbook independently — no shared
state with build_workbook.py.  Prints structured evidence for every check and
exits with code 1 if any check fails.
"""

import csv
import io
import pathlib
import sys
from collections import Counter

import openpyxl

# Force UTF-8 output on Windows terminals
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")

# ---------------------------------------------------------------------------
# Paths
# ---------------------------------------------------------------------------
BASE        = pathlib.Path(__file__).resolve().parent.parent
SOURCE_XL   = BASE / "inputs"  / "Vendor Analysis Assessment \u2013 AJShreim.xlsx"
COMPLETED   = BASE / "outputs" / "Vendor_Analysis_Completed.xlsx"
INPUT_CSV   = BASE / "inputs"  / "vendors_raw.csv"

VALID_ACTIONS   = {"consolidate", "terminate", "optimize"}   # first word of suggestion
FALLBACK_DESC   = "Corporate services vendor"
FALLBACK_SUGG   = "optimize costs \u2014 review spend annually; benchmark at renewal"

# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------
SEP  = "-" * 62
PASS = "[PASS]"
FAIL = "[FAIL]"

def section(title: str) -> None:
    print(f"\n{SEP}")
    print(f"  {title}")
    print(SEP)

def result(label: str, ok: bool, detail: str = "") -> bool:
    mark = PASS if ok else FAIL
    line = f"  {mark}  {label}"
    if detail:
        line += f"\n         {detail}"
    print(line)
    return ok

# ---------------------------------------------------------------------------
# Load data
# ---------------------------------------------------------------------------
def load_source_costs() -> dict[str, float]:
    """Return {vendor_name: cost} from the source workbook (ground truth)."""
    wb = openpyxl.load_workbook(SOURCE_XL, read_only=True, data_only=True)
    ws = wb["Vendor Analysis Assessment"]
    out: dict[str, float] = {}
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0] and row[0] != "Vendor Name":
            out[str(row[0]).strip()] = float(row[2]) if row[2] is not None else 0.0
    wb.close()
    return out

def load_dept_allowlist() -> set[str]:
    """Return the 12 valid departments from the Config tab of the source workbook."""
    wb = openpyxl.load_workbook(SOURCE_XL, read_only=True, data_only=True)
    ws = wb["Config"]
    depts = {
        str(r[0]).strip()
        for r in ws.iter_rows(values_only=True)
        if r[0] and r[0] != "Department"
    }
    wb.close()
    return depts

def load_csv_costs() -> dict[str, float]:
    """Return {vendor_name: cost} from vendors_raw.csv."""
    with open(INPUT_CSV, newline="", encoding="utf-8") as f:
        return {
            row["vendor_name"].strip(): float(row["last_12m_cost_usd"])
            for row in csv.DictReader(f)
        }

def load_completed_rows() -> list[dict]:
    """
    Return all data rows from the completed workbook's Vendor Analysis Assessment tab.
    Each dict has keys: vendor_name, department, cost, description, suggestion.
    """
    wb = openpyxl.load_workbook(COMPLETED, read_only=True, data_only=True)
    ws = wb["Vendor Analysis Assessment"]
    rows = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0] and row[0] != "Vendor Name":
            rows.append({
                "vendor_name": str(row[0]).strip(),
                "department":  str(row[1]).strip() if row[1] else "",
                "cost":        float(row[2]) if row[2] is not None else 0.0,
                "description": str(row[3]).strip() if row[3] else "",
                "suggestion":  str(row[4]).strip() if row[4] else "",
            })
    wb.close()
    return rows

def load_completed_top3() -> list[dict]:
    wb = openpyxl.load_workbook(COMPLETED, read_only=True, data_only=True)
    ws = wb["Top 3 Opportunities"]
    rows = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0]:   # 'Opportunity N' label present
            rows.append({
                "label":       str(row[0]).strip(),
                "title":       str(row[1]).strip() if row[1] else "",
                "explanation": str(row[2]).strip() if row[2] else "",
                "savings":     str(row[3]).strip() if row[3] else "",
            })
    wb.close()
    return rows

def load_memo_text() -> tuple[str, str]:
    """Return (methodology_text, ceocfo_text) from the completed workbook."""
    wb = openpyxl.load_workbook(COMPLETED, read_only=True, data_only=True)
    meth  = str(wb["Methodology"]["A2"].value or "").strip()
    memo  = str(wb["CEOCFO Recommendations"]["A2"].value or "").strip()
    wb.close()
    return meth, memo


# ---------------------------------------------------------------------------
# Checks
# ---------------------------------------------------------------------------

def run_checks() -> bool:
    failures: list[str] = []

    # ── pre-load ──────────────────────────────────────────────────────────
    source_costs = load_source_costs()
    csv_costs    = load_csv_costs()
    allowlist    = load_dept_allowlist()
    completed    = load_completed_rows()
    top3         = load_completed_top3()
    meth, memo   = load_memo_text()

    total_source = sum(source_costs.values())
    total_csv    = sum(csv_costs.values())
    total_out    = sum(r["cost"] for r in completed)

    # ── 1. ROW COUNT ──────────────────────────────────────────────────────
    section("CHECK 1 · Row count")
    ok = result(
        f"Completed workbook has exactly 386 data rows",
        len(completed) == 386,
        f"Found: {len(completed)} rows",
    )
    if not ok:
        failures.append("Row count ≠ 386")

    # ── 2. SPEND RECONCILIATION ───────────────────────────────────────────
    section("CHECK 2 · Spend reconciliation")

    ok_src = result(
        "Completed total matches source workbook total",
        abs(total_out - total_source) < 0.01,
        f"Source : ${total_source:>14,.6f}\n"
        f"         Completed: ${total_out:>14,.6f}\n"
        f"         Delta    : ${abs(total_out - total_source):.6f}",
    )
    if not ok_src:
        failures.append("Spend mismatch vs source workbook")

    ok_csv = result(
        "Completed total matches CSV total",
        abs(total_out - total_csv) < 0.01,
        f"CSV      : ${total_csv:>14,.6f}\n"
        f"         Completed: ${total_out:>14,.6f}\n"
        f"         Delta    : ${abs(total_out - total_csv):.6f}",
    )
    if not ok_csv:
        failures.append("Spend mismatch vs CSV")

    # ── 3. ZERO COST DRIFT (cell-by-cell) ────────────────────────────────
    section("CHECK 3 · Zero cost drift — cell-by-cell comparison vs source")

    drifted: list[tuple[str, float, float]] = []
    for row in completed:
        name = row["vendor_name"]
        src_cost = source_costs.get(name)
        if src_cost is None:
            # Try case-insensitive fallback
            src_cost = next(
                (v for k, v in source_costs.items() if k.lower() == name.lower()),
                None,
            )
        if src_cost is not None and abs(row["cost"] - src_cost) > 0.0001:
            drifted.append((name, src_cost, row["cost"]))

    ok = result(
        f"0 cost values drifted from source (checked {len(completed)} rows)",
        len(drifted) == 0,
        "\n         ".join(
            [f"DRIFT in '{n}': source={s:.6f}, output={o:.6f}" for n, s, o in drifted[:10]]
        ) if drifted else "All costs identical",
    )
    if not ok:
        failures.append(f"{len(drifted)} rows with cost drift")

    # ── 4. DEPARTMENT ALLOWLIST ───────────────────────────────────────────
    section("CHECK 4 · All departments within the 12-item Config allowlist")
    print(f"  Allowlist ({len(allowlist)} items): {sorted(allowlist)}")
    print()

    dept_counter: Counter = Counter(r["department"] for r in completed)
    bad_depts = {d for d in dept_counter if d not in allowlist}
    empty_depts = sum(1 for r in completed if not r["department"])

    ok_allowlist = result(
        "No out-of-allowlist department values",
        len(bad_depts) == 0,
        f"Violations: {bad_depts}" if bad_depts else "None",
    )
    ok_empty_dept = result(
        "No empty department cells",
        empty_depts == 0,
        f"Empty dept rows: {empty_depts}",
    )
    if not ok_allowlist:
        failures.append(f"Dept violations: {bad_depts}")
    if not ok_empty_dept:
        failures.append(f"{empty_depts} rows with empty department")

    print()
    print("  Department distribution:")
    for dept, count in sorted(dept_counter.items(), key=lambda x: -x[1]):
        bar = "#" * (count // 5)
        print(f"    {dept:<22} {count:>4}  {bar}")

    # ── 5. VALID ACTIONS ──────────────────────────────────────────────────
    section("CHECK 5 · All suggestion actions start with a valid verb")
    print(f"  Valid first words: {sorted(VALID_ACTIONS)}")
    print()

    bad_actions: list[tuple[int, str, str]] = []
    action_counter: Counter = Counter()
    for i, row in enumerate(completed, start=2):
        first = row["suggestion"].split()[0].rstrip(",").lower() if row["suggestion"] else ""
        action_counter[first] += 1
        if first not in VALID_ACTIONS:
            bad_actions.append((i, row["vendor_name"], row["suggestion"][:60]))

    ok = result(
        f"All {len(completed)} suggestions start with Consolidate / Terminate / Optimize",
        len(bad_actions) == 0,
        "\n         ".join(
            [f"Row {r}: '{n}' → '{s}'" for r, n, s in bad_actions[:10]]
        ) if bad_actions else "All valid",
    )
    if not ok:
        failures.append(f"{len(bad_actions)} invalid suggestion verbs")

    print()
    print("  Action verb distribution:")
    for verb, count in sorted(action_counter.items(), key=lambda x: -x[1]):
        pct = count / len(completed) * 100
        print(f"    {verb.capitalize():<14} {count:>4}  ({pct:.1f}%)")

    # ── 6. NO EMPTY DESCRIPTIONS ──────────────────────────────────────────
    section("CHECK 6 · No empty description cells (column D)")

    empty_desc  = [r for r in completed if not r["description"]]
    empty_sugg  = [r for r in completed if not r["suggestion"]]

    ok_d = result(
        "No empty description values",
        len(empty_desc) == 0,
        f"Empty: {[r['vendor_name'] for r in empty_desc[:5]]}" if empty_desc else "All populated",
    )
    ok_s = result(
        "No empty suggestion values",
        len(empty_sugg) == 0,
        f"Empty: {[r['vendor_name'] for r in empty_sugg[:5]]}" if empty_sugg else "All populated",
    )
    if not ok_d:
        failures.append(f"{len(empty_desc)} empty descriptions")
    if not ok_s:
        failures.append(f"{len(empty_sugg)} empty suggestions")

    # ── 7. UNCATEGORIZED % ────────────────────────────────────────────────
    section("CHECK 7 · Uncategorized vendor % (fallback classifier hits)")

    fallback_desc_hits = sum(
        1 for r in completed if r["description"] == FALLBACK_DESC
    )
    fallback_sugg_hits = sum(
        1 for r in completed
        if r["suggestion"].lower().startswith(FALLBACK_SUGG)
    )
    pct_desc = fallback_desc_hits / len(completed) * 100
    pct_sugg = fallback_sugg_hits / len(completed) * 100
    hand_curated = len(completed) - fallback_desc_hits

    result(
        f"Hand-curated entries   : {hand_curated} / {len(completed)} ({100-pct_desc:.1f}%)",
        True,
    )
    result(
        f"Fallback description   : {fallback_desc_hits} / {len(completed)} ({pct_desc:.1f}%) → '{FALLBACK_DESC}'",
        True,
    )
    result(
        f"Fallback suggestion    : {fallback_sugg_hits} / {len(completed)} ({pct_sugg:.1f}%)",
        True,
    )

    # Spend covered by hand-curated vs fallback
    curated_spend  = sum(r["cost"] for r in completed if r["description"] != FALLBACK_DESC)
    fallback_spend = sum(r["cost"] for r in completed if r["description"] == FALLBACK_DESC)
    pct_curated_spend = curated_spend / total_out * 100
    result(
        f"Spend — hand-curated  : ${curated_spend:>12,.2f}  ({pct_curated_spend:.1f}% of total)",
        True,
    )
    result(
        f"Spend — fallback      : ${fallback_spend:>12,.2f}  ({100-pct_curated_spend:.1f}% of total)",
        True,
    )

    # ── 8. TOP-3 TAB SANITY ───────────────────────────────────────────────
    section("CHECK 8 · Top 3 Opportunities tab")

    ok_count = result(
        "Exactly 3 opportunity rows present",
        len(top3) == 3,
        f"Found: {len(top3)}",
    )
    if not ok_count:
        failures.append(f"Top-3 tab has {len(top3)} rows, expected 3")

    for opp in top3:
        ok_title = result(
            f"{opp['label']}: title populated",
            bool(opp["title"]),
            opp["title"][:70] if opp["title"] else "EMPTY",
        )
        ok_expl = result(
            f"{opp['label']}: explanation ≥ 80 chars",
            len(opp["explanation"]) >= 80,
            f"Length: {len(opp['explanation'])}",
        )
        ok_sav = result(
            f"{opp['label']}: savings populated",
            bool(opp["savings"]),
            opp["savings"][:40] if opp["savings"] else "EMPTY",
        )
        if not all([ok_title, ok_expl, ok_sav]):
            failures.append(f"{opp['label']} incomplete")

    # ── 9. MEMO / METHODOLOGY SANITY ──────────────────────────────────────
    section("CHECK 9 · Methodology + CEOCFO memo tabs")

    ok_m = result(
        f"Methodology text present and ≥ 300 chars",
        len(meth) >= 300,
        f"Length: {len(meth)} chars",
    )
    ok_ceo = result(
        f"CEO/CFO memo present and ≥ 500 chars",
        len(memo) >= 500,
        f"Length: {len(memo)} chars",
    )
    if not ok_m:
        failures.append("Methodology text too short / missing")
    if not ok_ceo:
        failures.append("CEO/CFO memo too short / missing")

    # ── SUMMARY ──────────────────────────────────────────────────────────
    section("QA SUMMARY")
    all_pass = len(failures) == 0
    print(f"  Checks run : 9")
    print(f"  Failures   : {len(failures)}")
    if failures:
        for f in failures:
            print(f"    [FAIL] {f}")
    else:
        print(f"  {PASS} - workbook is fully verified")
    print()
    print(f"  Source total  : ${total_source:>14,.2f}")
    print(f"  CSV total     : ${total_csv:>14,.2f}")
    print(f"  Output total  : ${total_out:>14,.2f}")
    print(f"  Delta         : ${abs(total_out - total_source):.6f}")
    print(f"  Rows          : {len(completed)}")
    print(f"  Classified    : {hand_curated} hand-curated  +  {fallback_desc_hits} heuristic")
    print(f"  Uncategorized : {pct_desc:.1f}%  (heuristic fallback, not blank)")
    print()

    return all_pass


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------
if __name__ == "__main__":
    ok = run_checks()
    sys.exit(0 if ok else 1)
