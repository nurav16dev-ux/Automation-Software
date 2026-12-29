"""Store the Main Report formula rules from a known-good Daily Stock Report.

Usage:  .runtime\Scripts\python.exe seed_formula_rules.py "<report.xlsm>" [--replace]
"""
import sys
from collections import Counter
from pathlib import Path

from dotenv import load_dotenv

BASE = Path(__file__).resolve().parent
load_dotenv(BASE / ".env")
from formula_rules import seed_rules  # noqa: E402

if len(sys.argv) < 2:
    sys.exit(__doc__)
path = Path(sys.argv[1])
rules = seed_rules(path.read_bytes(), path.name, replace="--replace" in sys.argv)
print(f"Stored {len(rules)} rules from {path.name}.")
print(f"  same-row fixes: {sum(1 for r in rules if r['original'])}")
print("  per column:", dict(sorted(Counter(r['column'] for r in rules).items())))
