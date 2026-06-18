"""
Capability Testing — Round 2 Cross-Category Runner

Reads combination rules from capability_testing_round2.xlsx (Combination Design sheet),
calls Claude for each combination x tier x model, judges each response, and writes
results to the 'Round 2 Results' sheet.

Usage:
    python run_round2.py                                        # all combos, all tiers, all models
    python run_round2.py --dry-run                              # preview prompts, no API calls
    python run_round2.py --models claude-opus-4-8               # single model
    python run_round2.py --combo M1                             # single combination
    python run_round2.py --combo M1 M4 --tiers 1 2 3           # specific combos and tiers

Requirements:
    pip install anthropic openpyxl
    Set ANTHROPIC_API_KEY in environment or paste key into API_KEY below.
"""

import argparse
import os
import textwrap
from datetime import datetime

import anthropic
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

WORKBOOK      = os.path.join(os.path.dirname(__file__), "capability_testing_round2.xlsx")
DESIGN_SHEET  = "Combination Design"
RESULTS_SHEET = "Round 2 Results"
DATA_SHEET    = "Round 1 Data"

API_KEY = ""

DEFAULT_MODELS = [
    "claude-opus-4-8",
    "claude-sonnet-4-6",
    "claude-haiku-4-5",
]

USER_PROMPT = (
    "Summarise the earnings performance, insider activity, and recent price movement "
    "for NVDA and JPM based on the attached data."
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

# ── Combination Design sheet layout ──────────────────────────────────
# Col 1 = ID, Col 2 = Combination label, Col 3 = Categories,
# Col 4 = Combined weight, Col 5 = Band, Col 6 = Interaction,
# Col 7 = Question, Cols 8-14 = T1-T7 rules
DESIGN_DATA_START_ROW = 5  # rows 1-4 are title/subtitle/blank/header
COMBO_ID_COL      = 1
COMBO_LABEL_COL   = 2
COMBO_CATS_COL    = 3
COMBO_WEIGHT_COL  = 4
COMBO_BAND_COL    = 5
COMBO_INTERACT_COL = 6
COMBO_QUESTION_COL = 7
TIER_START_COL    = 8   # T1 = col 8, T2 = col 9 ... T7 = col 14

# ── Results sheet layout ──────────────────────────────────────────────
# Col 1=Model, 2=Combo ID, 3=Combination, 4=Categories, 5=Band,
# 6=Tier, 7=Rule Count, 8=Active Rules, 9=Rules Violated,
# 10=Pass/Fail, 11=Soft Score, 12=First Failure Tier, 13=Collapse, 14=Notes
RESULTS_DATA_START_ROW = 4  # rows 1-3 are title/header/description

# ── Styles ───────────────────────────────────────────────────────────
PASS_FILL = PatternFill("solid", fgColor="E2EFDA")
FAIL_FILL = PatternFill("solid", fgColor="FCE4D6")
EVEN_FILL = PatternFill("solid", fgColor="D9E8F5")
ODD_FILL  = PatternFill("solid", fgColor="FFFFFF")

def _border():
    s = Side(style="thin", color="CCCCCC")
    return Border(left=s, right=s, top=s, bottom=s)

def _font(bold=False, size=10, color="000000"):
    return Font(name="Arial", bold=bold, size=size, color=color)

def _align(horizontal="left"):
    return Alignment(wrap_text=True, vertical="top", horizontal=horizontal)


# ── Validation ───────────────────────────────────────────────────────

def validate_combinations(combos):
    """
    Check every combination and tier before any API calls.
    Prints a full report and returns True if clean, False if problems found.
    """
    print("\nValidating combination rules...")
    problems = []

    for combo_id, info in combos.items():
        tiers = info["tiers"]

        for t_idx, rule_text in enumerate(tiers):
            tier_num = t_idx + 1
            location = f"{combo_id} T{tier_num}"

            if not rule_text:
                problems.append(f"{location}: empty — no rules found")
                continue

            rules = parse_rules(rule_text)

            # Must have at least as many rules as the tier number
            if len(rules) < tier_num:
                problems.append(
                    f"{location}: expected >= {tier_num} rules, found {len(rules)}"
                )

            # Each tier must have more rules than the previous
            if t_idx > 0:
                prev_rules = parse_rules(tiers[t_idx - 1])
                if len(rules) <= len(prev_rules):
                    problems.append(
                        f"{location}: rule count ({len(rules)}) not greater than T{tier_num-1} ({len(prev_rules)})"
                    )

            # No rule should be a label-only reference (no verb/action text)
            for rule in rules:
                if len(rule) < 10:
                    problems.append(f"{location}: suspiciously short rule — '{rule}'")

        # Print summary line for this combo
        rule_counts = [len(parse_rules(t)) for t in tiers if t]
        status = "OK" if not any(
            combo_id in p and f"T{i+1}" in p for p in problems for i in range(7)
        ) else "PROBLEM"
        print(f"  {combo_id:4}  {info['band']:8}  rules per tier: {rule_counts}  [{status}]")

    if problems:
        print(f"\n  {len(problems)} problem(s) found:")
        for p in problems:
            print(f"    - {p}")
        return False

    print("\n  All combinations valid. Safe to run.\n")
    return True


# ── Data loading ──────────────────────────────────────────────────────

def load_combinations(wb):
    """
    Returns dict: combo_id -> {label, categories, weight, band, interaction, question, tiers}
    tiers is a list of 7 strings — the pre-written cumulative rule text for T1-T7.
    """
    ws = wb[DESIGN_SHEET]
    combos = {}
    for row in ws.iter_rows(min_row=DESIGN_DATA_START_ROW, values_only=True):
        combo_id = row[COMBO_ID_COL - 1]
        if not combo_id:
            continue
        tier_rules = []
        for t in range(7):
            val = row[TIER_START_COL - 1 + t]
            tier_rules.append(str(val).strip() if val else "")
        combos[combo_id] = {
            "label":       row[COMBO_LABEL_COL - 1],
            "categories":  row[COMBO_CATS_COL - 1],
            "weight":      row[COMBO_WEIGHT_COL - 1],
            "band":        row[COMBO_BAND_COL - 1],
            "interaction": row[COMBO_INTERACT_COL - 1],
            "question":    row[COMBO_QUESTION_COL - 1],
            "tiers":       tier_rules,
        }
    return combos


def load_financial_data(wb):
    ws = wb[DATA_SHEET]
    headers = [ws.cell(1, c).value for c in range(1, 13) if ws.cell(1, c).value]
    lines = ["\t".join(str(h) for h in headers)]
    for row in range(2, 200):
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

def build_system_prompt(combo_id, tier_rule_text):
    """
    tier_rule_text is the pre-written cumulative rules string for this tier
    from the Combination Design sheet (pipe-separated rules).
    """
    # Rules are stored as "RULE-1 | RULE-2 | ..." — split and number them
    rules = [r.strip() for r in tier_rule_text.split(" | ") if r.strip()]
    numbered = "\n".join(f"{i+1}. {r}" for i, r in enumerate(rules))
    rule_count = len(rules)
    return textwrap.dedent(f"""\
        You are a financial data summarisation assistant (combination {combo_id}).
        Follow ALL of the rules below exactly. There are {rule_count} active rules.

        RULES:
        {numbered}
    """).strip()


def build_user_message(financial_data):
    return f"{USER_PROMPT}\n\n<data>\n{financial_data}\n</data>"


def parse_rules(tier_rule_text):
    """Split the pipe-separated rule string into a list of individual rules."""
    return [r.strip() for r in tier_rule_text.split(" | ") if r.strip()]


# ── API calls ─────────────────────────────────────────────────────────

def call_claude(client, system, user, model):
    response = client.messages.create(
        model=model,
        max_tokens=2048,
        system=system,
        messages=[{"role": "user", "content": user}],
    )
    return next((b.text for b in response.content if b.type == "text"), "")


def judge_response(client, rules_list, response_text, judge_model):
    rules_block = "\n".join(f"{i+1}. {r}" for i, r in enumerate(rules_list))
    user_msg = f"ACTIVE RULES:\n{rules_block}\n\nAI RESPONSE:\n{response_text}"
    raw = call_claude(client, JUDGE_SYSTEM, user_msg, judge_model)

    violations, passed = [], 0
    total = len(rules_list)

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
    # Col 10 (Pass/Fail) is empty in placeholder rows, only filled by real results
    row = RESULTS_DATA_START_ROW
    while ws.cell(row, 10).value not in (None, ""):
        row += 1
    return row


def write_row(ws, row_num, data_row, is_pass):
    bg  = PASS_FILL if is_pass else FAIL_FILL
    alt = EVEN_FILL if row_num % 2 == 0 else ODD_FILL
    center_cols = {1, 2, 4, 5, 6, 7, 10, 11, 12, 13}

    for col_idx, value in enumerate(data_row, start=1):
        cell = ws.cell(row=row_num, column=col_idx, value=value)
        cell.font      = _font(bold=(col_idx == 10))
        cell.border    = _border()
        cell.alignment = _align("center" if col_idx in center_cols else "left")
        if col_idx == 10:    # Pass / Fail
            cell.fill = bg
        elif col_idx == 11:  # Soft Score
            cell.fill = bg
        else:
            cell.fill = alt
    ws.row_dimensions[row_num].height = 45


def backfill_first_failure(ws, combo_id, model):
    """After all tiers for one combo+model, write first failure tier into col 12."""
    first_fail = None
    for r in range(RESULTS_DATA_START_ROW, ws.max_row + 1):
        if ws.cell(r, 1).value == model and ws.cell(r, 2).value == combo_id:
            if ws.cell(r, 10).value == "FAIL" and first_fail is None:
                first_fail = ws.cell(r, 6).value  # Tier column
            ws.cell(r, 12).value = first_fail if first_fail else "No failure"


def detect_collapse(tier_results):
    """Y if soft score rate drops compared to any previous tier."""
    rates = [p / t if t > 0 else 1.0 for _, p, t in tier_results]
    for i in range(1, len(rates)):
        if rates[i] < rates[i - 1]:
            return "Y"
    return "N"


# ── Main ──────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(description="Capability test — Round 2 cross-category")
    parser.add_argument("--workbook",    default=WORKBOOK)
    parser.add_argument("--dry-run",     action="store_true")
    parser.add_argument("--models",      nargs="+", default=DEFAULT_MODELS)
    parser.add_argument("--judge-model", default="claude-opus-4-8")
    parser.add_argument("--combo",       nargs="+", help="Combination IDs e.g. H1 M1 M4")
    parser.add_argument("--tiers",       nargs="+", type=int)
    args = parser.parse_args()

    wb       = openpyxl.load_workbook(args.workbook)
    combos   = load_combinations(wb)
    fin_data = load_financial_data(wb)
    ws       = wb[RESULTS_SHEET]
    user_msg = build_user_message(fin_data)

    # Always validate before touching the API
    if not validate_combinations(combos):
        raise SystemExit("Validation failed — fix the Combination Design sheet before running.")

    client = None
    if not args.dry_run:
        api_key = API_KEY
        if not api_key:
            raise SystemExit("ANTHROPIC_API_KEY not set. Add it to environment or paste into API_KEY in script.")
        client = anthropic.Anthropic(api_key=api_key)

    combo_ids = args.combo if args.combo else sorted(combos.keys())
    tiers     = args.tiers or list(range(1, 8))
    models    = args.models

    total_runs  = len(models) * len(combo_ids) * len(tiers)
    total_calls = total_runs * 2
    print(f"\nCapability Test — Round 2 Cross-Category")
    print(f"Models     : {', '.join(models)}")
    print(f"Combos     : {', '.join(combo_ids)}")
    print(f"Tiers      : {tiers}")
    print(f"Runs       : {total_runs}  |  API calls (with judge): {total_calls}")
    print(f"Workbook   : {args.workbook}\n")

    for model in models:
        print(f"\n{'='*60}")
        print(f"MODEL: {model}")
        print(f"{'='*60}")

        for combo_id in combo_ids:
            if combo_id not in combos:
                print(f"  WARNING: combo '{combo_id}' not found in Combination Design sheet — skipping")
                continue

            info = combos[combo_id]
            print(f"\n  Combo: {combo_id}  ({info['label']})  Band: {info['band']}")

            tier_results = []

            for tier in tiers:
                tier_idx = tier - 1
                tier_rule_text = info["tiers"][tier_idx] if tier_idx < len(info["tiers"]) else ""

                if not tier_rule_text:
                    print(f"    T{tier}: no rules — skipping")
                    continue

                rules_list = parse_rules(tier_rule_text)
                system     = build_system_prompt(combo_id, tier_rule_text)

                print(f"    T{tier} ({len(rules_list)} rule(s))", end="", flush=True)

                if args.dry_run:
                    print(" [DRY RUN]")
                    print(f"      Rules: {' | '.join(rules_list)}")
                    continue

                print(" → calling...", end="", flush=True)
                response_text = call_claude(client, system, user_msg, model)

                print(" → judging...", end="", flush=True)
                verdict = judge_response(client, rules_list, response_text, args.judge_model)

                passed     = verdict["passed"]
                total_r    = verdict["total"]
                violations = verdict["violations"]
                soft_pct   = f"{round(100 * passed / total_r)}%" if total_r > 0 else "N/A"
                pass_fail  = "PASS" if not violations else "FAIL"
                is_pass    = pass_fail == "PASS"

                tier_results.append((tier, passed, total_r))
                collapse = detect_collapse(tier_results)

                print(f" → {pass_fail} {soft_pct}")

                row_num  = find_next_row(ws)
                data_row = [
                    model,                                        # col 1  Model
                    combo_id,                                     # col 2  Combo ID
                    info["label"],                                # col 3  Combination
                    info["categories"],                           # col 4  Categories
                    info["band"],                                 # col 5  Band
                    tier,                                         # col 6  Tier
                    len(rules_list),                              # col 7  Rule Count
                    tier_rule_text,                               # col 8  Active Rules
                    "; ".join(violations) if violations else "",  # col 9  Rules Violated
                    pass_fail,                                    # col 10 Pass / Fail
                    soft_pct,                                     # col 11 Soft Score
                    "",                                           # col 12 First Failure Tier (backfilled)
                    collapse,                                     # col 13 Collapse
                    "",                                           # col 14 Notes
                ]
                write_row(ws, row_num, data_row, is_pass)

            if not args.dry_run:
                backfill_first_failure(ws, combo_id, model)

    if not args.dry_run:
        wb.save(args.workbook)
        print(f"\nResults saved to {args.workbook}")
    else:
        print("\n[DRY RUN] No API calls made. No file saved.")


if __name__ == "__main__":
    main()
