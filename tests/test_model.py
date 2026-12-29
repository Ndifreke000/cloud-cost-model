"""Rebuild the workbooks and check them against sums done without the workbook's formulas."""

import re
import sys
import tempfile
import unittest
from pathlib import Path

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from add_enhanced_samples import SAMPLE_BENEFITS, SAMPLE_COSTS, SAMPLE_NAME  # noqa: E402
from add_visualization_dashboard import DASHBOARD, add_dashboard  # noqa: E402
from build import build  # noqa: E402
from create_enhanced_hybrid_model import (  # noqa: E402
    ANALYSIS_SHEET, BENEFIT_ROWS, BENEFIT_SHEET, COST_ROWS, COST_SHEET, TEMPLATE_NAME)
from formula_values import Calculator  # noqa: E402

HIDDEN = ["Manual Workarounds", "Duplicate Tools/Licenses", "Failed Change/Rework",
          "System Downtime Losses", "Data Quality Issues"]
EXTRAS = ["Increased Staff Productivity", "Scalability Benefits", "Faster Deployment/Time-to-Market",
          "Improved Security & Compliance", "Remote Work Enablement"]


def expected(costs, extra=0):
    """Five-year result worked out one year at a time."""
    setup = sum(c[2] for c in SAMPLE_COSTS.values())
    legacy = digital = benefits = 0
    for _ in range(5):
        legacy += sum(c[0] for c in costs)
        digital += sum(c[1] for c in costs)
        benefits += extra
    gain = legacy + benefits - digital - setup
    return {"legacy": legacy, "digital": digital + setup, "gain": gain, "roi": gain / setup,
            "reduction": 1 - (digital + setup) / legacy,
            "payback": 12 * setup / ((legacy + benefits - digital) / 5)}


class ModelTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.temp = tempfile.TemporaryDirectory()
        cls.addClassCleanup(cls.temp.cleanup)
        cls.template, cls.sample = build(cls.temp.name)
        cls.calc = Calculator(cls.sample)

    def edited(self, changes, path=None):
        """Change input cells in a copy of the sample and return its calculator."""
        calc = Calculator(path or self.sample)
        for (sheet, ref), value in changes.items():
            calc.wb[sheet][ref] = value
        return calc

    def test_all_three_results_match_independent_sums(self):
        everything = list(SAMPLE_COSTS.values())
        not_hidden = [v for k, v in SAMPLE_COSTS.items() if k not in HIDDEN]
        views = {"B": expected(everything), "C": expected(not_hidden),
                 "D": expected(everything, sum(SAMPLE_BENEFITS[k] for k in EXTRAS))}
        rows = {"legacy": (12, 5), "digital": (13, 6), "gain": (15, 7), "roi": (17, 9),
                "reduction": (18, 10), "payback": (20, 11)}
        for col, result in views.items():
            for name, (analysis_row, dashboard_row) in rows.items():
                with self.subTest(view=col, figure=name):
                    self.assertAlmostEqual(self.calc.cell(ANALYSIS_SHEET, f"{col}{analysis_row}"), result[name])
                    self.assertAlmostEqual(self.calc.cell(DASHBOARD, f"{col}{dashboard_row}"), result[name])

    def test_published_sample_figures(self):
        cell = lambda ref: self.calc.cell(ANALYSIS_SHEET, ref)
        self.assertEqual([cell("B12"), cell("B13"), cell("B15")],
                         [4_665_000_000, 2_688_000_000, 1_977_000_000])
        self.assertEqual([round(cell(f"{c}17") * 100, 1) for c in "BCD"], [1251.3, 732.3, 1852.5])
        self.assertEqual([round(cell(f"{c}20"), 1) for c in "BCD"], [4.4, 7.2, 3.1])
        self.assertEqual(self.calc.cell(BENEFIT_SHEET, "B17"), 278_000_000)

    def test_cumulative_rows_end_at_the_net_gain(self):
        self.assertEqual(self.calc.cell(ANALYSIS_SHEET, "G6"), self.calc.cell(ANALYSIS_SHEET, "B15"))
        self.assertEqual(self.calc.cell(ANALYSIS_SHEET, "G9"), self.calc.cell(ANALYSIS_SHEET, "D15"))

    def test_saving_in_a_cost_line_is_not_counted_again(self):
        row = BENEFIT_ROWS["Eliminated Generator/Diesel Costs"]
        before = self.calc.cell(ANALYSIS_SHEET, "D15")
        after = self.edited({(BENEFIT_SHEET, f"B{row}"): 900_000_000})
        self.assertEqual(after.cell(ANALYSIS_SHEET, "D15"), before)
        switched = self.edited({(BENEFIT_SHEET, f"I{row}"): "Extra"})
        self.assertEqual(switched.cell(ANALYSIS_SHEET, "D15"), before + 5 * 45_000_000)

    def test_every_cost_line_reaches_the_total(self):
        for line, row in COST_ROWS.items():
            changed = self.edited({(COST_SHEET, f"C{row}"): SAMPLE_COSTS[line][0] + 1})
            self.assertEqual(changed.cell(ANALYSIS_SHEET, "B15"), 1_977_000_005, line)

    def test_chart_tables_cover_the_whole_cost(self):
        sections = sum(self.calc.cell(DASHBOARD, f"B{r}") for r in range(33, 38))
        self.assertEqual(sections, 933_000_000)

    def test_empty_template_and_no_saving_do_not_break(self):
        self.assertEqual(Calculator(self.template).cell(ANALYSIS_SHEET, "B17"), "No setup cost")
        worse = self.edited({(COST_SHEET, "D3"): 900_000_000})
        self.assertEqual(worse.cell(ANALYSIS_SHEET, "B20"), "Never")

    def test_dashboard_can_be_added_twice(self):
        add_dashboard(self.template)
        names = load_workbook(self.template).sheetnames
        self.assertEqual(names, [DASHBOARD, COST_SHEET, BENEFIT_SHEET, ANALYSIS_SHEET])

    def test_committed_workbooks_match_a_fresh_build_and_hold_results(self):
        with tempfile.TemporaryDirectory() as folder:
            for fresh, name in zip(build(folder), (TEMPLATE_NAME, SAMPLE_NAME)):
                new, saved = load_workbook(fresh), load_workbook(ROOT / name)
                results = load_workbook(ROOT / name, data_only=True)
                calc = Calculator(ROOT / name)
                self.assertEqual(new.sheetnames, saved.sheetnames)
                for sheet in new:
                    self.assertEqual([[c.value for c in r] for r in sheet],
                                     [[c.value for c in r] for r in saved[sheet.title]])
                    for ref, value in calc.formulas(sheet.title).items():
                        self.assertEqual(results[sheet.title][ref].value, value, f"{name} {sheet.title} {ref}")

    def test_readme_shows_the_workbook_figures(self):
        text = (ROOT / "README.md").read_text(encoding="utf-8")
        for col in "BCD":
            self.assertIn(f"{self.calc.cell(ANALYSIS_SHEET, f'{col}15') / 1e6:,.0f} million", text)
            self.assertIn(f"{self.calc.cell(ANALYSIS_SHEET, f'{col}17'):,.0%}", text)
            self.assertIn(f"{self.calc.cell(ANALYSIS_SHEET, f'{col}20'):.1f} months", text)
        for name in re.findall(r"`([\w./]+\.(?:py|xlsx|md))`", text):
            self.assertTrue((ROOT / name).exists(), name)


if __name__ == "__main__":
    unittest.main()
