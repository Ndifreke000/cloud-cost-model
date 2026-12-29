#!/usr/bin/env python3
"""Build both workbooks from nothing and print the sample result."""

import sys
from pathlib import Path

from add_enhanced_samples import add_samples
from add_visualization_dashboard import add_dashboard
from create_enhanced_hybrid_model import ANALYSIS_SHEET, METRIC_ROWS, METRIC_VIEWS, create_template
from formula_values import Calculator, store_values


def build(folder="."):
    paths = [create_template(folder), add_samples(folder)]
    for path in paths:
        add_dashboard(path)
        store_values(path)
    return paths


def show(path):
    calc = Calculator(path)
    for col, view in zip("BCD", METRIC_VIEWS):
        get = lambda name: calc.cell(ANALYSIS_SHEET, f"{col}{METRIC_ROWS[name]}")
        print(f"\n{view}")
        print(f"  Net gain over five years: ₦{get('Net gain'):,.0f}")
        print(f"  ROI on setup cost: {get('ROI (net gain / setup cost)'):.1%}")
        print(f"  Payback: {get('Payback time'):.1f} months")


if __name__ == "__main__":
    folder = Path(sys.argv[1] if len(sys.argv) > 1 else ".")
    folder.mkdir(parents=True, exist_ok=True)
    built = build(folder)
    for path in built:
        print(f"Saved {path}")
    show(built[1])
