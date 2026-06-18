"""
Capability Testing — Instruction Count Runner

Reads agent rules from capability_testing.xlsx, calls Claude for each
agent x tier x model combination, judges each response, and writes
results to the 'Results — Instruction Count' sheet.

Usage:
    python run_capability.py                                    # all agents, all tiers, default model
    python run_capability.py --dry-run                          # preview prompts, no API calls
    python run_capability.py --models claude-opus-4-8           # single model
    python run_capability.py --models claude-opus-4-8 claude-sonnet-4-6 claude-haiku-4-5
    python run_capability.py --agent Cnt-1 --tiers 1 2 3        # single agent, specific tiers

Requirements:
    pip install anthropic openpyxl
    Set ANTHROPIC_API_KEY in environment.
"""

import argparse
import os
import textwrap
from datetime import datetime

import anthropic
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

WORKBOOK = os.path.join(os.path.dirname(__file__), "capability_testing.xlsx")
RESULTS_SHEET = "Results — Instruction Count"

AGENT_ROWS = {
    "Cnt": 4,   # Content
    "Fmt": 6,   # Format
    "Sty": 8,   # Style
    "Sit": 10,  # Situation
    "Exa": 12,  # Example
    "Neg": 14,  # Negation
    "Sco": 16,  # Scope
    "Pre": 18,  # Precision
    "Per": 20,  # Persona
    "Chn": 22,  # Chained
    "Pri": 24,  # Priority
}
TIER_COL_OFFSET = 3  # T1 is at col 4 (Agent ID=1, Desc=2, HowToCheck=3, T1=4)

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

# ── Styles ──
NAVY  = "1F3864"
BLUE  = "2E5FA3"
PASS_FILL  = PatternFill("solid", fgColor="E2EFDA")
FAIL_FILL  = PatternFill("solid", fgColor="FCE4D6")
EVEN_FILL  = PatternFill("solid", fgColor="D9E8F5")
ODD_FILL   = PatternFill("solid", fgColor="FFFFFF")
GRAY_FILL  = PatternFill("solid", fgColor="F2F2F2")

def _border():
    s = Side(style="thin", color="CCCCCC")
    return Border(left=s, right=s, top=s, bottom=s)

def _font(bold=False, size=10, color="000000"):
    return Font(name="Arial", bold=bold, size=size, color=color)

def _align(horizontal="left"):
    return Alignment(wrap_text=True, vertical="top", horizontal=horizontal)


# ── Data loading ──

def load_agents(wb):
    ws = wb["Agent Design"]
    agents = {}
    for agent_id, row in AGENT_ROWS.items():
        task_type = ws.cell(row, 2).value or ""  # col 2 = Description
        rules = []
        for t in range(7):
            col  = TIER_COL_OFFSET + 1 + t       # T1=col4, T2=col5 ... T7=col10
            rule = ws.cell(row, col).value or ""
            rules.append(str(rule).strip())
        agents[agent_id] = {"task_type": task_type, "rules": rules}
    return agents


def build_cumulative_rules(rules, tier):
    return [r for r in rules[:tier] if r]


def load_financial_data(wb):
    ws = wb["Round 1 Data"]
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


# ── Prompt building ──

def build_system_prompt(agent_id, cumulative_rules):
    numbered = "\n".join(f"{i+1}. {r}" for i, r in enumerate(cumulative_rules))
    return textwrap.dedent(f"""\
        You are a financial data summarisation assistant (agent {agent_id}).
        Follow ALL of the rules below exactly. There are {len(cumulative_rules)} active rules.

        RULES:
        {numbered}
    """).strip()


def build_user_message(financial_data):
    return f"{USER_PROMPT}\n\n<data>\n{financial_data}\n</data>"


# ── API calls ──

def call_claude(client, system, user, model):
    response = client.messages.create(
        model=model,
        max_tokens=2048,
        system=system,
        messages=[{"role": "user", "content": user}],
    )
    return next((b.text for b in response.content if b.type == "text"), "")


def judge_response(client, cumulative_rules, response_text, model):
    rules_block = "\n".join(f"{i+1}. {r}" for i, r in enumerate(cumulative_rules))
    user_msg = f"ACTIVE RULES:\n{rules_block}\n\nAI RESPONSE:\n{response_text}"
    raw = call_claude(client, JUDGE_SYSTEM, user_msg, model)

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


# ── Results writing ──

def find_next_row(ws):
    row = 4  # data starts at row 4 (rows 1-3 are title/header/description)
    while ws.cell(row, 1).value not in (None, ""):
        row += 1
    return row


def write_row(ws, row_num, data_row, is_pass):
    bg = PASS_FILL if is_pass else FAIL_FILL
    alt = EVEN_FILL if row_num % 2 == 0 else ODD_FILL

    for col_idx, value in enumerate(data_row, start=1):
        cell = ws.cell(row=row_num, column=col_idx, value=value)
        cell.font    = _font()
        cell.border  = _border()
        cell.alignment = _align("center" if col_idx in (1, 4, 5, 6, 9, 10, 11, 12) else "left")
        # Colour Pass/Fail cell distinctly; others use alternating rows
        if col_idx == 9:
            cell.fill = bg
            cell.font = _font(bold=True)
        elif col_idx == 10:
            cell.fill = bg
        else:
            cell.fill = alt
    ws.row_dimensions[row_num].height = 40


def backfill_first_failure(ws, agent_id, model, tiers_run):
    """After all tiers for one agent+model, write the first failure tier into col 11."""
    first_fail = None
    for r in range(4, ws.max_row + 1):
        if ws.cell(r, 1).value == model and ws.cell(r, 2).value == agent_id:
            if ws.cell(r, 9).value == "FAIL" and first_fail is None:
                first_fail = ws.cell(r, 5).value
            ws.cell(r, 11).value = first_fail if first_fail else "No failure"


def detect_collapse(tier_results):
    """Y if soft score drops vs previous tier."""
    rates = [p / t if t > 0 else 1.0 for _, p, t in tier_results]
    for i in range(1, len(rates)):
        if rates[i] < rates[i - 1]:
            return "Y"
    return "N"


# ── Main ──

def main():
    parser = argparse.ArgumentParser(description="Capability test — instruction count")
    parser.add_argument("--workbook",    default=WORKBOOK)
    parser.add_argument("--dry-run",     action="store_true")
    parser.add_argument("--models",      nargs="+", default=DEFAULT_MODELS)
    parser.add_argument("--judge-model", default="claude-opus-4-8")
    parser.add_argument("--agent",       help="Single agent ID e.g. Cnt-1")
    parser.add_argument("--tiers",       nargs="+", type=int)
    args = parser.parse_args()

    wb        = openpyxl.load_workbook(args.workbook)
    agents    = load_agents(wb)
    fin_data  = load_financial_data(wb)
    ws        = wb[RESULTS_SHEET]
    user_msg  = build_user_message(fin_data)

    client = None
    if not args.dry_run:
        api_key = ""
        if not api_key:
            raise SystemExit("ANTHROPIC_API_KEY not set.")
        client = anthropic.Anthropic(api_key=api_key)

    agent_ids = [args.agent] if args.agent else sorted(AGENT_ROWS.keys())
    tiers     = args.tiers or list(range(1, 8))
    models    = args.models

    total_calls = len(models) * len(agent_ids) * len(tiers)
    print(f"\nCapability Test — Instruction Count")
    print(f"Models : {', '.join(models)}")
    print(f"Agents : {', '.join(agent_ids)}")
    print(f"Tiers  : {tiers}")
    print(f"Total  : {total_calls} runs ({total_calls * 2} API calls with judge)")
    print(f"Workbook: {args.workbook}\n")

    for model in models:
        print(f"\n{'='*60}")
        print(f"MODEL: {model}")
        print(f"{'='*60}")

        for agent_id in agent_ids:
            info = agents[agent_id]
            print(f"\n  Agent: {agent_id}")

            tier_results = []

            for tier in tiers:
                cumulative = build_cumulative_rules(info["rules"], tier)
                if not cumulative:
                    print(f"    T{tier}: no rules — skipping")
                    continue

                active_rules_text = "\n".join(
                    f"{i+1}. {r}" for i, r in enumerate(cumulative)
                )
                system = build_system_prompt(agent_id, cumulative)

                print(f"    T{tier} ({len(cumulative)} rule(s))", end="", flush=True)

                if args.dry_run:
                    print(" [DRY RUN]")
                    print(f"      SYSTEM (first 200):\n      {system[:200]}...")
                    continue

                print(" → calling...", end="", flush=True)
                response_text = call_claude(client, system, user_msg, model)

                print(" → judging...", end="", flush=True)
                verdict = judge_response(client, cumulative, response_text, args.judge_model)

                passed     = verdict["passed"]
                total_r    = verdict["total"]
                violations = verdict["violations"]
                soft_pct   = f"{round(100 * passed / total_r)}%" if total_r > 0 else "N/A"
                pass_fail  = "PASS" if not violations else "FAIL"
                is_pass    = pass_fail == "PASS"

                tier_results.append((tier, passed, total_r))
                collapse = detect_collapse(tier_results)

                print(f" → {pass_fail} {soft_pct}")

                row_num = find_next_row(ws)
                data_row = [
                    model,                                      # col 1  Model
                    agent_id,                                   # col 2  Agent ID
                    agent_id.split("-")[0],                     # col 3  Category code
                    info["task_type"],                          # col 4  Task Type (full)
                    tier,                                       # col 5  Tier
                    len(cumulative),                            # col 6  Rule Count
                    active_rules_text,                          # col 7  Active Rules
                    "; ".join(violations) if violations else "", # col 8  Rules Violated
                    pass_fail,                                  # col 9  Pass / Fail
                    soft_pct,                                   # col 10 Soft Score
                    "",                                         # col 11 First Failure Tier (backfilled)
                    collapse,                                   # col 12 Collapse
                    "",                                         # col 13 Notes
                ]
                write_row(ws, row_num, data_row, is_pass)

            # Backfill first failure tier for all rows of this agent+model
            if not args.dry_run:
                backfill_first_failure(ws, agent_id, model, tiers)

    if not args.dry_run:
        wb.save(args.workbook)
        print(f"\nResults saved to {args.workbook}")
    else:
        print("\n[DRY RUN] No API calls made. No file saved.")


if __name__ == "__main__":
    main()
