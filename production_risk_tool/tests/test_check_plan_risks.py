import json
import sys
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from xlsx_reader import Workbook  # noqa: E402
from check_plan_risks import (  # noqa: E402
    find_header,
    collect_blocks,
    extract_plan_data,
    check_lead_time_risks,
    check_capacity_risks,
)

SAMPLE = ROOT / "samples" / "sample_production_plan.xlsx"
CONFIG = json.loads((ROOT / "config.json").read_text(encoding="utf-8"))


class TestPlanParsing(unittest.TestCase):
    def setUp(self):
        wb = Workbook(str(SAMPLE))
        self.sheet = wb.find_sheet_with_cell_value(CONFIG["header_marker"])
        self.header_row, self.ctr_col = find_header(self.sheet, CONFIG["header_marker"])
        self.blocks = collect_blocks(self.sheet, self.header_row - 1, self.ctr_col)
        self.new_plan, self.diff = extract_plan_data(
            self.sheet, self.header_row, self.ctr_col, self.blocks
        )

    def test_header_found(self):
        self.assertEqual(self.sheet.get(self.header_row, self.ctr_col), "CTR_1")

    def test_new_plan_and_diff_values(self):
        self.assertEqual(self.new_plan[("KAIROS_4-CAR", 2026, 12)], 975100)
        self.assertEqual(self.new_plan[("KAIROS_4-CAR", 2027, 1)], 1188290)
        self.assertEqual(self.diff[("KAIROS_5-CAR", 2026, 12)], -4560)

    def test_lead_time_risk_board_lt(self):
        risks = check_lead_time_risks(self.diff, 2026, 7, CONFIG)
        board_risk = [r for r in risks if r["ctr"] == "KAIROS_5-CAR" and r["month"] == 12]
        self.assertEqual(len(board_risk), 1)
        self.assertEqual(board_risk[0]["required_lt"], 6)
        self.assertEqual(board_risk[0]["months_ahead"], 5)

    def test_lead_time_no_risk_when_far_enough(self):
        risks = check_lead_time_risks(self.diff, 2025, 1, CONFIG)
        self.assertEqual(risks, [])

    def test_capacity_risk_detects_known_overage(self):
        risks = check_capacity_risks(self.new_plan, CONFIG)
        jan27 = [r for r in risks if (r["year"], r["month"]) == (2027, 1)]
        self.assertEqual(len(jan27), 1)
        self.assertEqual(jan27[0]["limit"], 1200000)
        self.assertGreater(jan27[0]["total"], 1200000)

    def test_capacity_no_risk_below_limit(self):
        risks = check_capacity_risks(self.new_plan, CONFIG)
        for r in risks:
            self.assertGreater(r["total"], r["limit"])


if __name__ == "__main__":
    unittest.main()
