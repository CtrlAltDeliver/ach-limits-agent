"""python -m limits_agent run <customer folder> ...   |   python -m limits_agent check"""
import argparse
import json
import sys
from decimal import Decimal
from pathlib import Path

from . import report
from .claude import Claude, ClaudeError
from .compute import compare, compute, money, review
from .read import read_application, read_customer, type_application

SAMPLES = Path("sample_data")


def run(folder, claude, saved):
    readings = read_customer(folder, claude, saved)
    txns = [t for r in readings for t in r.txns]
    application, extra = read_application(folder, claude, saved)
    limits = compare(compute(txns), application)
    problems, notes = review(readings, txns)
    return readings, txns, limits, problems, notes + extra


def run_command(folders, out, claude):
    for folder in folders:
        name, target = folder.resolve().name, out / folder.resolve().name
        readings, txns, limits, problems, notes = run(folder, claude, target / "readings")
        target.mkdir(parents=True, exist_ok=True)
        report.write(target / "limits.xlsx", name, limits, readings, txns, problems, notes)
        (target / "email.txt").write_text(report.email(name, limits, problems))
        print(f"\n{name}: {len(txns):,} transactions, " + (f"{len(problems)} to resolve" if problems else "ready for review"))
        for x in limits:
            asked = "" if x.requested is None else f"   application {money(x.requested):>12}  {x.result}"
            print(f"  {x.direction:<7}{x.measure:<22}{money(x.recommended):>12}{asked}")
        for p in problems:
            print(f"  ! {p}")
        print(f"  {target / 'limits.xlsx'}")
    return 0


def check_command(out, claude):
    """Run every sample and compare with the answers its generator wrote down."""
    wrong = 0
    for folder in sorted(p for p in SAMPLES.iterdir() if (p / "expected.json").exists()):
        _, txns, limits, problems, _ = run(folder, claude, out / folder.name / "readings")
        expected = json.loads((folder / "expected.json").read_text())
        got = {f"{x.direction} {x.measure}": x.recommended for x in limits}
        misses = [k for k, v in expected["limits"].items() if got[k] != Decimal(v)]
        if len(txns) != expected["transactions"]:
            misses.append(f"transactions ({len(txns)} read, {expected['transactions']} expected)")
        wrong += bool(misses)
        print(f"{folder.name}: {'WRONG: ' + ', '.join(misses) if misses else 'all 8 limits right'}, "
              f"{len(txns):,} transactions, {len(problems)} to resolve")
    return 1 if wrong else 0


def main(argv=None):
    ap = argparse.ArgumentParser(prog="limits_agent", description="Work out ACH limits from a customer's transactions.")
    ap.add_argument("command", choices=["run", "check"])
    ap.add_argument("folders", nargs="*", type=Path, help="one folder per customer")
    ap.add_argument("--out", type=Path, default=Path("output"))
    ap.add_argument("--ask", action="store_true", help="type in the limits from the application")
    args = ap.parse_args(argv)
    if args.command == "run" and not args.folders:
        ap.error("give at least one customer folder")
    if args.ask and args.command == "run":
        for folder in args.folders:
            type_application(folder)
    claude = Claude()
    code = check_command(args.out, claude) if args.command == "check" else run_command(args.folders, args.out, claude)
    print(f"\nClaude cost for this run: about ${claude.cost:.2f}")
    return code


if __name__ == "__main__":
    try:
        sys.exit(main())
    except (ClaudeError, ValueError, FileNotFoundError) as e:
        sys.exit(f"Error: {e}")
