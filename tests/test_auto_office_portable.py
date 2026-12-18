# -*- coding: utf-8 -*-
import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parents[1]
PY_DIR = ROOT / "py"


class AutoOfficePortableTests(unittest.TestCase):
    def test_plan_only_uses_explicit_roots(self):
        with tempfile.TemporaryDirectory() as tmp:
            source = Path(tmp) / "templates"
            office = source / "教务" / "学生成绩"
            office.mkdir(parents=True)
            wb = openpyxl.Workbook()
            ws = wb.active
            self.assertIsNotNone(ws)
            ws.append(["姓名", "部门", "金额"])
            for name, dept, amount in (
                ("甲一", "行政部", 100),
                ("乙二", "财务部", 200),
                ("丙三", "销售部", 300),
            ):
                ws.append([name, dept, amount])
            wb.save(office / "sample_table.xlsx")
            wb.close()

            output = Path(tmp) / "out"
            proc = subprocess.run(
                [sys.executable, str(PY_DIR / "auto_office.py"),
                 "--source-root", str(source), "--output-root", str(output), "--plan-only"],
                capture_output=True, text=True, encoding="utf-8", errors="replace",
                timeout=120,
            )
            self.assertEqual(proc.returncode, 0, proc.stdout + "\n" + proc.stderr)
            plans_path = output / "自动生成" / "_plans.json"
            self.assertTrue(plans_path.exists())
            payload = json.loads(plans_path.read_text(encoding="utf-8"))
            self.assertGreaterEqual(payload["summary"]["planned"], 1)
            kinds = {p["kind"] for p in payload["plans"]}
            self.assertIn("table", kinds)
            plan = payload["plans"][0]
            self.assertEqual(plan["category"], "自动生成/教务/学生成绩")
            self.assertTrue(plan["auto_domain"])
            self.assertIn("samples", plan["template_context"])

    def test_generate_help(self):
        proc = subprocess.run(
            [sys.executable, str(PY_DIR / "generate.py"), "--help"],
            capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=30,
        )
        self.assertEqual(proc.returncode, 0, proc.stderr)
        self.assertIn("--source-root", proc.stdout)
        self.assertIn("--output-root", proc.stdout)


if __name__ == "__main__":
    unittest.main()
