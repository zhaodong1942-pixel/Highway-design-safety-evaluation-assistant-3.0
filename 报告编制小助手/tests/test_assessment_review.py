"""基于公式和分级边界的回归测试，运行 python -m unittest discover -s tests。"""
import math
import os
import sys
import tempfile
import unittest

sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", "backend"))
from engine import assessment_review, v85_engine as v85
from engine.calcs import _v85_params, run_v85, sight_standards
from engine.rules import V85_INIT
from engine import data_model
from openpyxl import Workbook


class V85Tests(unittest.TestCase):
    def setUp(self):
        self.params = _v85_params(40)
        self.small = self.params["小"]

    def test_b05_table_b44_parameters(self):
        # 交通运输部公开版 JTG B05—2015 表 B.4.4-1～3。
        expected = {80: (80, 60, 105, 75), 60: (60, 40, 85, 70), 40: (40, 30, 65, 50)}
        for speed, (sv0, lv0, sve, lve) in expected.items():
            small, large = V85_INIT[speed]["small"], V85_INIT[speed]["large"]
            self.assertEqual((small["v0"], large["v0"], small["ve"], large["ve"]), (sv0, lv0, sve, lve))
            self.assertEqual((small["amin"], small["amax"], large["amin"], large["amax"]), (0.15, 0.50, 0.20, 0.25))

    def test_straight_boundary_and_formula(self):
        self.assertEqual(v85.calc_straight(40, self.small, 200)[0], 40)
        a = 0.15 + (0.50 - 0.15) * (1 - 40 / 65)
        expected = min(65, 3.6 * math.sqrt((40 / 3.6) ** 2 + 2 * a * 201))
        self.assertAlmostEqual(v85.calc_straight(40, self.small, 201)[0], expected)

    def test_curve_formula(self):
        vm = -244.123 + 0.6 * 40 + 40 * math.log(800)
        vo = -183.092 + 0.7 * vm + 30 * math.log(800)
        actual = v85.calc_curve(40, self.small, 300, True)
        self.assertAlmostEqual(actual[0], min(65, max(30, vm)))
        self.assertAlmostEqual(actual[1], min(65, max(30, vo)))

    def test_grade_boundary(self):
        self.assertAlmostEqual(v85.calc_grade(50, self.small, 4, 1000, "up")[0], 45)
        self.assertAlmostEqual(v85.calc_grade(50, self.small, 4.01, 1000, "up")[0], 42)
        self.assertAlmostEqual(v85.calc_grade(40, self.small, 4, 500, "down")[0], 50)

    def test_coordination_thresholds(self):
        def evaluate(delta, length):
            recs = [{"typ": t, "v0": 40, "v1": 40 + delta,
                     "u": {"p0": 0, "p1": length, "kind": "平直路段"}}
                    for t in self.params]
            return v85.evaluate(recs, self.params, "上行")[0]
        self.assertFalse(evaluate(15, 100))
        self.assertTrue(evaluate(15.01, 100))
        self.assertTrue(evaluate(20, 1000))

    def test_direction_and_trace(self):
        units = [{"p0": 0, "p1": 100, "grade": 0, "kind": "短平直路段"},
                 {"p0": 100, "p1": 300, "grade": 0, "kind": "平曲线路段", "R": 300}]
        up = v85.run_direction(units, self.params, "up")
        down = v85.run_direction(units, self.params, "down")
        self.assertEqual(up[0]["u"]["p0"], 0)
        self.assertEqual(down[0]["u"]["p0"], 100)
        trace = assessment_review.v85_trace({"ok": True, "params": self.params,
                                             "recs_up": up, "recs_dn": down}, ["input.xlsx"], {})
        self.assertEqual(len(trace["directions"]["上行"]), 4)
        self.assertEqual(trace["directions"]["下行"][0]["formula"], "B.4.6")


class SightTests(unittest.TestCase):
    def test_d20_stopping_and_meeting(self):
        # JTG D20—2017 第 7.9 节，双向二、三、四级公路。
        standards = sight_standards(40)
        self.assertEqual(standards["stopping"], 40)
        self.assertEqual(standards["meeting"], 2 * standards["stopping"])


class PreflightTests(unittest.TestCase):
    def test_missing_inputs_and_form_override(self):
        result = assessment_review.preflight({"design_speed": 40}, {"design_speed": "bad"})
        fields = {issue["field"] for issue in result["issues"]}
        self.assertTrue({"design_speed", "plan_sheets", "grade_sheets", "route_length"} <= fields)
        self.assertGreater(result["warning_count"], 0)

    def test_nonfinite_speed(self):
        result = assessment_review.preflight({"design_speed": "nan"})
        self.assertIn("design_speed", {issue["field"] for issue in result["issues"]})

    def test_multiple_source_workbooks(self):
        with tempfile.TemporaryDirectory() as folder:
            files = {}
            for n in range(2):
                name = "直线、曲线及转角表%d.xlsx" % n
                path = os.path.join(folder, name)
                wb = Workbook()
                wb.active.title = "标段%d" % n
                wb.save(path)
                files[name] = path
            data = data_model.extract_project_data(files)
            self.assertEqual([s["source_file"] for s in data["plan_sheets"]], list(files))
            trace = assessment_review.v85_trace({}, files, {}, data)
            self.assertEqual(trace["input_sheets"]["plan_sheets"][1]["sheet"], "标段1")

    def test_v85_trace_source_rows(self):
        row = [""] * 19
        row[0], row[5], row[13], row[17] = "JD1", "300", "K0+100", "K0+300"
        plan = [{"sheet": "平面", "source_file": "plan.xlsx", "rows": [row]}]
        grade_row = [""] * 9
        grade_row[1] = "K0+000"
        next_row = [""] * 9
        next_row[7] = "2"
        grade = [{"sheet": "纵断", "source_file": "grade.xlsx", "rows": [[], grade_row, next_row]}]
        result = run_v85(plan, grade, 40, 500)
        self.assertTrue(result["ok"], result.get("error"))
        trace = assessment_review.v85_trace(result, {}, {}, {"plan_sheets": plan, "grade_sheets": grade})
        curve = trace["directions"]["上行"][1]
        self.assertEqual(curve["source_rows"]["plan_boundary_rows"][0]["row"], 1)
        self.assertEqual(curve["source_rows"]["grade_start_rows"][0]["row"], 2)


if __name__ == "__main__":
    unittest.main()
