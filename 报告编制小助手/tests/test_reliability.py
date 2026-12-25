"""结论可靠性和规范适用性回归。"""
import os
import sys
import tempfile
import unittest
from unittest.mock import patch

sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", "backend"))
from engine import chapters, reliability


class ReliabilityTests(unittest.TestCase):
    def setUp(self):
        self.form = {"road_class": "二级公路", "eval_stage": "施工图设计阶段", "design_speed": "40"}
        self.v85 = {"ok": True, "stakes": [{"p": 0, "grade": 1}],
                    "units": [{"p0": 0, "p1": 400}]}

    def test_supported_conditions_still_require_review(self):
        result = reliability.assess({}, self.form, self.v85)
        self.assertTrue(result["rules"]["v85"]["ready"])
        self.assertEqual(result["chapters"][4]["status"], "待专业复核")

    def test_unsupported_conditions_suppress_conclusions(self):
        for override in ({"road_class": "一级公路"}, {"eval_stage": "工可阶段"}, {"design_speed": "30"}):
            form = dict(self.form, **override)
            body, replaced = reliability.apply_to_chapter(4, "## 4 评价\n全部良好", {}, form, self.v85)
            self.assertTrue(replaced)
            self.assertNotIn("全部良好", body)

    def test_missing_grade_or_coverage(self):
        for stakes in ([], [{"p": 0, "grade": None}], [{"p": 100, "grade": 1}]):
            result = reliability.assess({}, self.form, dict(self.v85, stakes=stakes))
            self.assertFalse(result["rules"]["v85"]["ready"])

    def test_duplicate_blank_rows_and_terminal_stake(self):
        stakes = [{"p": 0, "grade": None}, {"p": 0, "grade": 1}, {"p": 400, "grade": None}]
        result = reliability.assess({}, self.form, dict(self.v85, stakes=stakes))
        self.assertTrue(result["rules"]["v85"]["ready"])

    def test_no_automatic_clear_zone_or_summary_verdict(self):
        for no in (3, 6, 11):
            body, replaced = reliability.apply_to_chapter(no, "## 评价\n符合要求", {}, self.form, self.v85)
            self.assertTrue(replaced)
            self.assertIn("待核定", body)
            self.assertNotIn("符合要求", body)

    def test_missing_facility_data_does_not_mean_absent(self):
        body, replaced = reliability.apply_to_chapter(8, "## 隧道\n无隧道", {}, self.form, self.v85)
        self.assertTrue(replaced)
        self.assertNotIn("无隧道", body)

    def test_provisional_appendix_keeps_figures(self):
        md = "## 12 附件\n![速度图](plot.png)"
        body, replaced = reliability.apply_to_chapter(12, md, {}, self.form, {"ok": False})
        self.assertFalse(replaced)
        self.assertIn("plot.png", body)
        self.assertIn("仅供复核", body)

    def test_full_generation_applies_policy(self):
        with tempfile.TemporaryDirectory() as folder, patch("config.GOLDEN_CH1_3", ""), patch("config.GOLDEN_CHAPTERS", {}):
            results = chapters.generate_all("测试项目", {}, self.form, {"ok": False}, folder, skills_enabled=False)
            self.assertEqual(len(results), 12)
            for no in (3, 4, 6, 7, 8, 9, 11):
                result = results[no - 1]
                self.assertTrue(result["review_replaced"])
                self.assertEqual(result["review_reliability"]["status"], "待核定")
                with open(result["path"], encoding="utf-8") as f:
                    self.assertIn("待核定", f.read())


if __name__ == "__main__":
    unittest.main()
