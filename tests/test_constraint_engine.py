# -*- coding: utf-8 -*-
import sys
import unittest
from pathlib import Path

PY_DIR = Path(__file__).resolve().parents[1] / "py"
sys.path.insert(0, str(PY_DIR))
import constraint_engine as ce  # noqa: E402


class ConstraintEngineTests(unittest.TestCase):
    def test_normalize_and_validate_all_types(self):
        fields = ["student_no", "name", "chinese", "math", "total", "grade",
                  "exam_date", "birth_date", "status"]
        raw = [
            {"type": "required", "fields": ["student_no", "name"]},
            {"type": "unique", "fields": ["student_no"]},
            {"type": "range", "field": "chinese", "min": 0, "max": 100},
            {"type": "enum", "field": "grade", "values": ["A", "B", "C"]},
            {"type": "regex", "field": "student_no", "pattern": r"^S\d{4}$"},
            {"type": "formula", "target": "total", "expr": "chinese + math", "tolerance": 0.01},
            {"type": "sum", "target": "total", "fields": ["chinese", "math"], "tolerance": 0.01},
            {"type": "ratio", "target": "chinese", "numerator": "total", "denominator": "math",
             "tolerance": 0.01},
            {"type": "date_order", "earlier": "birth_date", "later": "exam_date"},
            {"type": "count", "field": "status", "equals": "缺考", "min": 1, "max": 1},
        ]
        constraints, errors = ce.normalize_constraints(raw, fields)
        self.assertEqual(errors, [])
        self.assertEqual(len(constraints), len(raw))
        records = [
            {"student_no": "S0001", "name": "甲", "chinese": 80, "math": 90, "total": 170,
             "grade": "A", "exam_date": "2026-12-01", "birth_date": "2008-01-01", "status": "正常"},
            {"student_no": "S0002", "name": "乙", "chinese": 70, "math": 80, "total": 150,
             "grade": "B", "exam_date": "2026-12-01", "birth_date": "2008-02-02", "status": "缺考"},
        ]
        # chinese=70 != 150/80=1.875; that ratio constraint is deliberately invalid in data.
        errs = ce.validate_constraints(constraints, records)
        self.assertTrue(any("ratio" in e or "不等于" in e for e in errs), errs)
        # Drop ratio constraint and expect pass.
        ok = ce.validate_constraints([c for c in constraints if c["type"] != "ratio"], records)
        self.assertEqual(ok, [])

    def test_invalid_constraints_reported(self):
        fields = ["a", "b"]
        _, errors = ce.normalize_constraints([
            {"type": "formula", "target": "a", "expr": "__import__('os').system('echo x')"},
            {"type": "range", "field": "missing", "min": 0},
            {"type": "sum", "target": "a", "fields": ["a", "b"], "tolerance": -1},
            {"type": "regex", "field": "b", "pattern": "["},
            {"type": "unknown", "field": "a"},
        ], fields)
        self.assertGreaterEqual(len(errors), 5)
        self.assertTrue(any("不支持的语法" in e for e in errors))
        self.assertTrue(any("未知字段" in e for e in errors))

    def test_formula_failures_and_unique_and_count(self):
        fields = ["a", "b", "total", "code", "status"]
        raw = [
            {"type": "formula", "target": "total", "expr": "a + b", "tolerance": 0.01},
            {"type": "unique", "fields": ["code"]},
            {"type": "count", "field": "status", "equals": "异常", "min": 1},
        ]
        constraints, errors = ce.normalize_constraints(raw, fields)
        self.assertEqual(errors, [])
        bad = [
            {"a": 1, "b": 2, "total": 4, "code": "X1", "status": "正常"},
            {"a": 1, "b": 2, "total": 3, "code": "X1", "status": "正常"},
        ]
        errs = ce.validate_constraints(constraints, bad)
        self.assertTrue(any("不满足公式" in e for e in errs))
        self.assertTrue(any("重复" in e for e in errs))
        self.assertTrue(any("至少 1 条" in e for e in errs))


if __name__ == "__main__":
    unittest.main()
