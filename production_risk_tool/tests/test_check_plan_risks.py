import json
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from xlsx_reader import Workbook  # noqa: E402
from check_plan_risks import (  # noqa: E402
    find_header,
    collect_blocks,
    extract_plan_data,
    validate_extraction,
    check_lead_time_risks,
    check_capacity_risks,
)
from xlsx_writer import write_xlsx  # noqa: E402

CONFIG = json.loads((ROOT / "config.json").read_text(encoding="utf-8"))

# Fixture layout mirrors the real template (block-header row above a
# month-name/CTR-marker header row) but with fabricated CTR names/values
# only, so no real production data is embedded in the test suite.
#
#        col D        col E    col F    col G    col H    col I    col J
# row3:  (blank)       "今回生販案 FY26"          "対前回差異 FY26"
# row4:  "CTR_1"       "4月"    "5月"    "6月"    "4月"    "5月"    "6月"
# row5:  "KAIROS_4-CAR" 100000  100000  750000       0        0    50000
# row6:  "KAIROS_5-CAR"  20000   20000   90000       0        0    10000
# row7:  "TRITON_TEST"    5000    5000    5000       0        0     3000
# row8:  "生産 集計"     (subtotal row; must be skipped)
CTR_COL = 3
HEADER_ROW = 4


def build_fixture_cells():
    cells = {
        (3, 4): "今回生販案(UNIT kp) FY26",
        (3, 7): "対前回差異(UNIT kp) FY26",
        (4, CTR_COL): "CTR_1",
        (4, 4): "4月", (4, 5): "5月", (4, 6): "6月",
        (4, 7): "4月", (4, 8): "5月", (4, 9): "6月",
        (5, CTR_COL): "KAIROS_4-CAR",
        (5, 4): 100000, (5, 5): 100000, (5, 6): 750000,
        (5, 7): 0, (5, 8): 0, (5, 9): 50000,
        (6, CTR_COL): "KAIROS_5-CAR",
        (6, 4): 20000, (6, 5): 20000, (6, 6): 90000,
        (6, 7): 0, (6, 8): 0, (6, 9): 10000,
        (7, CTR_COL): "TRITON_TEST",
        (7, 4): 5000, (7, 5): 5000, (7, 6): 5000,
        (7, 7): 0, (7, 8): 0, (7, 9): 3000,
        (8, CTR_COL): "生産 集計",
        (8, 4): 125000, (8, 5): 125000, (8, 6): 845000,
    }
    return cells


class TestPlanParsing(unittest.TestCase):
    def setUp(self):
        self.tmpdir = tempfile.TemporaryDirectory()
        xlsx_path = str(Path(self.tmpdir.name) / "fixture.xlsx")
        write_xlsx(xlsx_path, "Unit サマリ", build_fixture_cells())

        wb = Workbook(xlsx_path)
        self.sheet = wb.find_sheet_with_cell_value(CONFIG["header_marker"])
        self.header_row, self.ctr_col = find_header(self.sheet, CONFIG["header_marker"])
        self.blocks = collect_blocks(self.sheet, self.header_row - 1, self.ctr_col)
        self.new_plan, self.diff, self.stats = extract_plan_data(
            self.sheet, self.header_row, self.ctr_col, self.blocks
        )

    def tearDown(self):
        self.tmpdir.cleanup()

    def test_header_found(self):
        self.assertEqual(self.header_row, HEADER_ROW)
        self.assertEqual(self.ctr_col, CTR_COL)

    def test_subtotal_row_is_excluded(self):
        for key in self.new_plan:
            self.assertNotEqual(key[0], "生産 集計")

    def test_new_plan_and_diff_values(self):
        self.assertEqual(self.new_plan[("KAIROS_4-CAR", 2026, 6)], 750000)
        self.assertEqual(self.new_plan[("KAIROS_5-CAR", 2026, 6)], 90000)
        self.assertEqual(self.diff[("KAIROS_4-CAR", 2026, 6)], 50000)
        self.assertEqual(self.diff[("TRITON_TEST", 2026, 6)], 3000)

    def test_lead_time_risk_uses_board_lt_for_listed_ctrs(self):
        # as-of 2026-03: target 2026-06 is only 3 months out.
        risks = check_lead_time_risks(self.diff, 2026, 3, CONFIG)
        by_ctr = {r["ctr"]: r for r in risks}
        self.assertEqual(by_ctr["KAIROS_4-CAR"]["required_lt"], 6)
        self.assertEqual(by_ctr["KAIROS_5-CAR"]["required_lt"], 6)
        self.assertEqual(by_ctr["TRITON_TEST"]["required_lt"], 5)
        self.assertEqual(len(risks), 3)

    def test_lead_time_no_risk_when_far_enough(self):
        risks = check_lead_time_risks(self.diff, 2024, 1, CONFIG)
        self.assertEqual(risks, [])

    def test_capacity_risk_detects_combined_overage(self):
        # KAIROS_4-CAR + KAIROS_5-CAR for 2026-06 = 750000 + 90000 = 840000
        # which exceeds the 800000 limit in effect through 2026-12.
        risks = check_capacity_risks(self.new_plan, CONFIG)
        jun26 = [r for r in risks if (r["year"], r["month"]) == (2026, 6)]
        self.assertEqual(len(jun26), 1)
        self.assertEqual(jun26[0]["total"], 840000)
        self.assertEqual(jun26[0]["limit"], 800000)

    def test_capacity_no_risk_for_months_under_limit(self):
        risks = check_capacity_risks(self.new_plan, CONFIG)
        months_with_risk = {(r["year"], r["month"]) for r in risks}
        self.assertNotIn((2026, 4), months_with_risk)
        self.assertNotIn((2026, 5), months_with_risk)

    def test_validate_extraction_passes_for_valid_fixture(self):
        self.assertEqual(validate_extraction(self.blocks, self.new_plan, self.diff, self.stats), [])


class TestValidateExtractionCatchesParseFailures(unittest.TestCase):
    """collect_blocks/extract_plan_data が「壊れて何も取れなかった」ケースで、
    validate_extraction が黙って0件を通さず、問題点を報告することを確認する。"""

    def _parse(self, cells, label_row_offset=1):
        with tempfile.TemporaryDirectory() as tmp:
            xlsx_path = str(Path(tmp) / "fixture.xlsx")
            write_xlsx(xlsx_path, "Unit サマリ", cells)
            wb = Workbook(xlsx_path)
            sheet = wb.find_sheet_with_cell_value(CONFIG["header_marker"])
            header_row, ctr_col = find_header(sheet, CONFIG["header_marker"])
            blocks = collect_blocks(sheet, header_row - label_row_offset, ctr_col)
            new_plan, diff, stats = extract_plan_data(sheet, header_row, ctr_col, blocks)
            return validate_extraction(blocks, new_plan, diff, stats)

    def test_no_blocks_when_label_row_offset_is_wrong(self):
        cells = build_fixture_cells()
        # label_row_offset=2 points collect_blocks two rows above the header
        # (a blank row in this fixture), which is exactly the template-drift
        # bug this check guards against: no block-header text lives there.
        problems = self._parse(cells, label_row_offset=2)
        self.assertTrue(problems)
        self.assertTrue(any("見出し行" in p for p in problems))

    def test_no_recognized_blocks_when_label_row_has_wrong_content(self):
        cells = build_fixture_cells()
        # label_row_offset=0 points collect_blocks at the header row itself
        # (month names like "4月"), which produces blocks but none of them
        # look like a recognized "今回"/"差異" block.
        problems = self._parse(cells, label_row_offset=0)
        self.assertTrue(problems)
        self.assertTrue(any("'今回'または'差異'" in p for p in problems))

    def test_no_recognized_blocks_when_labels_dont_match_pattern(self):
        cells = build_fixture_cells()
        cells[(3, 4)] = "参考情報 FY26"  # neither "今回" nor "差異"
        del cells[(3, 7)]
        problems = self._parse(cells)
        self.assertTrue(problems)
        self.assertTrue(any("'今回'または'差異'" in p for p in problems))

    def test_no_months_matched_when_month_labels_missing(self):
        cells = build_fixture_cells()
        for col in (4, 5, 6, 7, 8, 9):
            cells[(4, col)] = "N/A"
        problems = self._parse(cells)
        self.assertTrue(problems)
        self.assertTrue(any("月名" in p for p in problems))

    def test_no_ctr_rows_matched_when_all_rows_are_subtotals(self):
        cells = build_fixture_cells()
        for row in (5, 6, 7):
            name = cells.pop((row, CTR_COL))
            cells[(row, CTR_COL)] = name + " 集計"
        problems = self._parse(cells)
        self.assertTrue(problems)
        self.assertTrue(any("CTR名の行" in p for p in problems))


class TestHeaderNotFound(unittest.TestCase):
    def test_missing_marker_returns_none(self):
        with tempfile.TemporaryDirectory() as tmp:
            xlsx_path = str(Path(tmp) / "no_marker.xlsx")
            write_xlsx(xlsx_path, "Sheet1", {(1, 0): "何も関係ないシート"})
            wb = Workbook(xlsx_path)
            sheet = wb.find_sheet_with_cell_value(CONFIG["header_marker"])
            self.assertIsNone(sheet)


if __name__ == "__main__":
    unittest.main()
