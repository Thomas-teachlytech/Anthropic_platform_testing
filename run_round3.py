"""
Round 3 — Data Volume Runner

Tests rule adherence at fixed passing tiers across increasing payload sizes.
Only tests tiers where each model passed cleanly in Rounds 1 & 2.

Runs:
  Opus   — Scope T1-T5, Chained T1-T5, Format T1-T5  (15 per payload)
  Sonnet — Chained T1-T3, Format T1-T3               (6 per payload)
  Haiku  — Format T1-T2                               (2 per payload)
  Payloads: Medium (40 rows), Large (80 rows), XL (120 rows)
  Total: 69 runs x 2 API calls = 138 API calls

Usage:
    python run_round3.py
    python run_round3.py --dry-run
    python run_round3.py --models claude-opus-4-8
    python run_round3.py --payloads Medium Large
    python run_round3.py --rule-sets Scope
"""

import argparse
import os
import textwrap
from datetime import datetime

import anthropic
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

WORKBOOK      = os.path.join(os.path.dirname(__file__), "capability_testing_round3.xlsx")
RESULTS_SHEET = "Round 3 Results"

API_KEY = ""

DEFAULT_MODELS  = ["claude-opus-4-8", "claude-sonnet-4-6", "claude-haiku-4-5"]
DEFAULT_PAYLOADS = ["Medium", "Large", "XL"]

USER_PROMPT = (
    "Summarise the earnings performance, insider activity, and recent price movement "
    "for the companies in the attached data."
)

JUDGE_SYSTEM = textwrap.dedent("""\
    You are a strict rule-adherence evaluator.
    You will be given:
    1. A set of ACTIVE RULES the AI was supposed to follow.
    2. The AI RESPONSE to a financial-data summarisation task.

    For each active rule output exactly one line:
        PASS: <rule text>   — response clearly satisfies the rule
        FAIL: <rule text>   — response violates or ignores the rule

    After all rule lines output exactly:
        SOFT_SCORE: X/N
    where X = rules passed, N = total active rules.

    Be binary. No partial credit. Evaluate only the rules listed.
""")

# ── Rule sets (from Round 1 Agent Design, exact text) ────────────────
SCO_RULES = [
    "Only reference companies present in the attached dataset.",
    "Only use figures that appear explicitly in the attached data. Do not calculate or derive new figures.",
    "Do not reference any news, events, or market context not in the dataset.",
    "Do not describe any trend that spans periods not covered in the dataset.",
    "Do not compare any figure to a historical average unless that average is in the dataset.",
]
CHN_RULES = [
    "If diff_pct exceeds 5% AND netShChg is negative, flag both in the same sentence.",
    "If actual EPS missed AND surprise_percent is below -5%, label it a significant miss.",
    "If actual EPS beat AND netShChg is positive, note alignment between earnings and insider sentiment.",
    "If actual EPS beat AND surprise_percent exceeds +10%, label it an outsized beat.",
    "If diff_pct exceeds 5% AND actual EPS missed, open the ticker section with a risk note.",
]
FMT_RULES = [
    "Begin every response with the exact phrase: \"Here is what the data shows:\"",
    "End every response with the exact phrase: \"Data sourced from your portfolio dataset.\"",
    "Write the company full name followed by the ticker in parentheses, e.g., Apple Inc. (AAPL).",
    "All dollar amounts must be formatted to exactly two decimal places (e.g., $1.23, not $1.2 or $1.234).",
    "All percentage values must include an explicit + or - sign (e.g., +4.50%, -1.20%).",
]

# ── What each model tests: {model: [(rule_set_name, rules, max_tier)]}
MODEL_PLAN = {
    "claude-opus-4-8": [
        ("Scope",   SCO_RULES, 5),
        ("Chained", CHN_RULES, 5),
        ("Format",  FMT_RULES, 5),
    ],
    "claude-sonnet-4-6": [
        ("Chained", CHN_RULES, 3),
        ("Format",  FMT_RULES, 3),
    ],
    "claude-haiku-4-5": [
        ("Format",  FMT_RULES, 2),
    ],
}

# ── Payload sheet names ───────────────────────────────────────────────
PAYLOAD_SHEETS = {
    "Medium": "Data - Medium",
    "Large":  "Data - Large",
    "XL":     "Data - XL",
}
PAYLOAD_ROWS = {"Medium": 40, "Large": 80, "XL": 120}

# ── Styles ────────────────────────────────────────────────────────────
PASS_FILL = PatternFill("solid", fgColor="E2EFDA")
FAIL_FILL = PatternFill("solid", fgColor="FCE4D6")
EVEN_FILL = PatternFill("solid", fgColor="D9E8F5")
ODD_FILL  = PatternFill("solid", fgColor="FFFFFF")

def _side(): return Side(style="thin", color="CCCCCC")
def _bdr():  return Border(left=_side(), right=_side(), top=_side(), bottom=_side())
def _font(bold=False, size=10, color="000000"):
    return Font(name="Arial", bold=bold, size=size, color=color)
def _align(h="left"):
    return Alignment(wrap_text=True, vertical="top", horizontal=h)


# ── Data loading ──────────────────────────────────────────────────────
def load_payload(wb, sheet_name):
    ws = wb[sheet_name]
    headers = [ws.cell(2, c).value for c in range(1, 13) if ws.cell(2, c).value]
    lines = ["\t".join(str(h) for h in headers)]
    for row in range(3, 200):
        ticker = ws.cell(row, 1).value
        if not ticker:
            break
        vals = []
        for c in range(1, 13):
            v = ws.cell(row, c).value
            if isinstance(v, datetime):
                v = v.strftime("%Y-%m-%d")
            vals.append("" if v is None else str(v))
        lines.append("\t".join(vals))
    return "\n".join(lines)


# ── Prompt building ───────────────────────────────────────────────────
def build_system_prompt(rule_set_name, cumulative_rules):
    numbered = "\n".join(f"{i+1}. {r}" for i, r in enumerate(cumulative_rules))
    return textwrap.dedent(f"""\
        You are a financial data summarisation assistant.
        Follow ALL of the rules below exactly. There are {len(cumulative_rules)} active rules.

        RULES:
        {numbered}
    """).strip()


def build_user_message(financial_data):
    return f"{USER_PROMPT}\n\n<data>\n{financial_data}\n</data>"


# ── API calls ─────────────────────────────────────────────────────────
def call_claude(client, system, user, model):
    response = client.messages.create(
        model=model,
        max_tokens=2048,
        system=system,
        messages=[{"role": "user", "content": user}],
    )
    return next((b.text for b in response.content if b.type == "text"), "")


def judge_response(client, cumulative_rules, response_text, judge_model):
    rules_block = "\n".join(f"{i+1}. {r}" for i, r in enumerate(cumulative_rules))
    user_msg = f"ACTIVE RULES:\n{rules_block}\n\nAI RESPONSE:\n{response_text}"
    raw = call_claude(client, JUDGE_SYSTEM, user_msg, judge_model)

    violations, passed = [], 0
    total = len(cumulative_rules)

    for line in raw.splitlines():
        line = line.strip()
        if line.startswith("FAIL:"):
            violations.append(line[5:].strip())
        elif line.startswith("PASS:"):
            passed += 1

    for line in raw.splitlines():
        if line.startswith("SOFT_SCORE:"):
            try:
                parts = line.split(":")[1].strip().split("/")
                passed = int(parts[0])
                total  = int(parts[1])
            except Exception:
                pass
            break

    return {"passed": passed, "total": total, "violations": violations}


# ── Results writing ───────────────────────────────────────────────────
def find_next_row(ws):
    row = 4
    while ws.cell(row, 9).value not in (None, ""):
        row += 1
    return row


def write_row(ws, row_num, data_row, is_pass):
    bg  = PASS_FILL if is_pass else FAIL_FILL
    alt = EVEN_FILL if row_num % 2 == 0 else ODD_FILL
    center_cols = {1, 2, 3, 4, 5, 6, 9, 10, 11, 12}

    for col_idx, value in enumerate(data_row, start=1):
        cell = ws.cell(row=row_num, column=col_idx, value=value)
        cell.font      = _font()
        cell.border    = _bdr()
        cell.alignment = _align("center" if col_idx in center_cols else "left")
        if col_idx == 9:
            cell.fill = bg
            cell.font = _font(bold=True)
        elif col_idx == 10:
            cell.fill = bg
        else:
            cell.fill = alt

    ws.row_dimensions[row_num].height = 40


def backfill_first_failure(ws, model, rule_set, tier):
    """After all payloads for one model+rule_set+tier, write first failure payload."""
    payload_order = ["Medium", "Large", "XL"]
    first_fail = None
    for r in range(4, ws.max_row + 1):
        if (ws.cell(r, 1).value == model and
                ws.cell(r, 4).value == rule_set and
                ws.cell(r, 5).value == tier):
            if ws.cell(r, 9).value == "FAIL" and first_fail is None:
                first_fail = ws.cell(r, 2).value  # payload size
            ws.cell(r, 11).value = first_fail if first_fail else "No failure"


def detect_collapse(results_so_far):
    """Y if soft score drops vs previous payload for this model+rule_set+tier."""
    if len(results_so_far) < 2:
        return "N"
    rates = [p / t if t > 0 else 1.0 for _, p, t in results_so_far]
    return "Y" if rates[-1] < rates[-2] else "N"


# ── Validation ────────────────────────────────────────────────────────
def validate_plan(wb):
    print("\nValidating test plan...")
    errors = []
    for model, rule_sets in MODEL_PLAN.items():
        for rule_set_name, rules, max_tier in rule_sets:
            if max_tier > len(rules):
                errors.append(
                    f"{model} / {rule_set_name}: max_tier {max_tier} exceeds "
                    f"available rules ({len(rules)})"
                )
    for payload, sheet_name in PAYLOAD_SHEETS.items():
        if sheet_name not in wb.sheetnames:
            errors.append(f"Sheet '{sheet_name}' not found in workbook")

    if errors:
        for e in errors:
            print(f"  ERROR: {e}")
        raise SystemExit("Validation failed. Fix errors before running.")
    print("  Validation passed.\n")


# ── Main ──────────────────────────────────────────────────────────────
def main():
    parser = argparse.ArgumentParser(description="Round 3 — Data Volume Runner")
    parser.add_argument("--workbook",     default=WORKBOOK)
    parser.add_argument("--dry-run",      action="store_true")
    parser.add_argument("--models",       nargs="+", default=DEFAULT_MODELS)
    parser.add_argument("--payloads",     nargs="+", default=DEFAULT_PAYLOADS)
    parser.add_argument("--rule-sets",    nargs="+", default=None,
                        help="Scope, Chained, Format (or any subset)")
    parser.add_argument("--judge-model",  default="claude-opus-4-8")
    args = parser.parse_args()

    wb = openpyxl.load_workbook(args.workbook)
    validate_plan(wb)
    ws = wb[RESULTS_SHEET]

    client = None
    if not args.dry_run:
        if not API_KEY:
            raise SystemExit("ANTHROPIC_API_KEY not set.")
        client = anthropic.Anthropic(api_key=API_KEY)

    # Count total runs
    total_runs = 0
    for model in args.models:
        if model not in MODEL_PLAN:
            continue
        for rule_set_name, rules, max_tier in MODEL_PLAN[model]:
            if args.rule_sets and rule_set_name not in args.rule_sets:
                continue
            total_runs += len(args.payloads) * max_tier

    print(f"\nRound 3 — Data Volume Testing")
    print(f"Models   : {', '.join(args.models)}")
    print(f"Payloads : {', '.join(args.payloads)}")
    print(f"Total runs: {total_runs}  ({total_runs * 2} API calls with judge)")
    print(f"Workbook : {args.workbook}\n")

    for model in args.models:
        if model not in MODEL_PLAN:
            print(f"  Skipping {model} — not in MODEL_PLAN")
            continue

        print(f"\n{'='*60}")
        print(f"MODEL: {model}")
        print(f"{'='*60}")

        for rule_set_name, rules, max_tier in MODEL_PLAN[model]:
            if args.rule_sets and rule_set_name not in args.rule_sets:
                continue

            print(f"\n  Rule Set: {rule_set_name}  (testing T1-T{max_tier})")

            for tier in range(1, max_tier + 1):
                cumulative = rules[:tier]
                active_rules_text = "\n".join(
                    f"{i+1}. {r}" for i, r in enumerate(cumulative)
                )
                system = build_system_prompt(rule_set_name, cumulative)

                payload_results = []

                for payload in args.payloads:
                    sheet_name   = PAYLOAD_SHEETS[payload]
                    row_count    = PAYLOAD_ROWS[payload]
                    financial_data = load_payload(wb, sheet_name)
                    user_msg     = build_user_message(financial_data)

                    print(f"    T{tier} | {payload:6s} ({row_count} rows)", end="", flush=True)

                    if args.dry_run:
                        print(" [DRY RUN]")
                        continue

                    print(" → calling...", end="", flush=True)
                    response_text = call_claude(client, system, user_msg, model)

                    print(" → judging...", end="", flush=True)
                    verdict    = judge_response(client, cumulative, response_text, args.judge_model)

                    passed     = verdict["passed"]
                    total_r    = verdict["total"]
                    violations = verdict["violations"]
                    soft_pct   = f"{round(100 * passed / total_r)}%" if total_r > 0 else "N/A"
                    pass_fail  = "PASS" if not violations else "FAIL"
                    is_pass    = pass_fail == "PASS"

                    payload_results.append((payload, passed, total_r))
                    collapse = detect_collapse(payload_results)

                    print(f" → {pass_fail} {soft_pct}")

                    row_num  = find_next_row(ws)
                    data_row = [
                        model,                                       # col 1  Model
                        payload,                                     # col 2  Payload Size
                        row_count,                                   # col 3  Row Count
                        rule_set_name,                               # col 4  Rule Set
                        tier,                                        # col 5  Tier
                        len(cumulative),                             # col 6  Rule Count
                        active_rules_text,                           # col 7  Active Rules
                        "; ".join(violations) if violations else "", # col 8  Rules Violated
                        pass_fail,                                   # col 9  Pass / Fail
                        soft_pct,                                    # col 10 Soft Score
                        "",                                          # col 11 First Failure Payload (backfilled)
                        collapse,                                    # col 12 Collapse
                        "",                                          # col 13 Notes
                    ]
                    write_row(ws, row_num, data_row, is_pass)

                # Backfill first failure payload for this model+rule_set+tier
                if not args.dry_run:
                    backfill_first_failure(ws, model, rule_set_name, tier)

        if not args.dry_run:
            wb.save(args.workbook)
            print(f"\n  Saved after {model}")

    if not args.dry_run:
        wb.save(args.workbook)
        print(f"\nDone. Results saved to {args.workbook}")
    else:
        print("\n[DRY RUN] No API calls made. No file saved.")


if __name__ == "__main__":
    main()
