# -*- coding: utf-8 -*-
import json
import os
import subprocess
import sys
import tempfile
import threading
import unittest
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parents[1]
PY_DIR = ROOT / "py"

PROFILE = {
    "domain": "教育成绩",
    "purpose": "生成学生成绩记录",
    "review_focus": "分数范围、总分公式与学号唯一性",
    "field_hints": {
        "f_a": "学号，S 开头加 4 位数字，同一表内不重复",
        "f_b": "学生虚构中文姓名",
        "f_c": "语文分数，0~100 的数字",
        "f_d": "数学分数，0~100 的数字",
        "f_e": "总分，必须等于语文 + 数学",
    },
    "scenario": "生成 3 条成绩记录：2 条正常，1 条数学不及格",
    "rules": "- f_e = f_c + f_d\n- f_a 不重复\n- 所有分数在 0~100",
    "constraints": [
        {"type": "required", "fields": ["f_a", "f_b", "f_c", "f_d", "f_e"]},
        {"type": "unique", "fields": ["f_a"]},
        {"type": "range", "field": "f_c", "min": 0, "max": 100},
        {"type": "range", "field": "f_d", "min": 0, "max": 100},
        {"type": "formula", "target": "f_e", "expr": "f_c + f_d", "tolerance": 0.01},
    ],
}

RECORDS = {
    "records": [
        {"f_a": "S0001", "f_b": "甲一", "f_c": 88, "f_d": 92, "f_e": 180},
        {"f_a": "S0002", "f_b": "乙二", "f_c": 75, "f_d": 80, "f_e": 155},
        {"f_a": "S0003", "f_b": "丙三", "f_c": 58, "f_d": 62, "f_e": 120},
    ]
}


class FakeLlmHandler(BaseHTTPRequestHandler):
    prompts: list[str] = []

    def log_message(self, format, *args):  # noqa: A002
        pass

    def do_POST(self):  # noqa: N802
        length = int(self.headers.get("Content-Length", "0"))
        body = json.loads(self.rfile.read(length).decode("utf-8"))
        prompt = body["messages"][0]["content"]
        type(self).prompts.append(prompt)
        if "模板领域分析器" in prompt:
            content = json.dumps(PROFILE, ensure_ascii=False)
        elif "数据构造器" in prompt:
            content = json.dumps(RECORDS, ensure_ascii=False)
        elif "数据质量审查员" in prompt:
            content = json.dumps({"verdict": "pass", "issues": []}, ensure_ascii=False)
        else:
            content = json.dumps({"error": "unexpected prompt"}, ensure_ascii=False)
        payload = json.dumps({
            "id": "fake",
            "object": "chat.completion",
            "model": "fake-model",
            "choices": [{"index": 0, "message": {"role": "assistant", "content": content},
                         "finish_reason": "stop"}],
            "usage": {"prompt_tokens": 10, "completion_tokens": 10, "total_tokens": 20},
        }, ensure_ascii=False).encode("utf-8")
        self.send_response(200)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(payload)))
        self.end_headers()
        self.wfile.write(payload)


class UniversalDomainPipelineTests(unittest.TestCase):
    def test_arbitrary_domain_auto_profile_end_to_end_and_cache(self):
        FakeLlmHandler.prompts = []
        server = ThreadingHTTPServer(("127.0.0.1", 0), FakeLlmHandler)
        thread = threading.Thread(target=server.serve_forever, daemon=True)
        thread.start()
        try:
            with tempfile.TemporaryDirectory() as tmp:
                source = Path(tmp) / "templates"
                folder = source / "教务" / "成绩单"
                folder.mkdir(parents=True)
                wb = openpyxl.Workbook()
                ws = wb.active
                self.assertIsNotNone(ws)
                ws.append(["学号", "姓名", "语文", "数学", "总分"])
                for row in (
                    ("S0000", "样例甲", 80, 90, 170),
                    ("S0001", "样例乙", 70, 80, 150),
                    ("S0002", "样例丙", 60, 70, 130),
                ):
                    ws.append(list(row))
                wb.save(folder / "学生成绩表.xlsx")
                wb.close()

                output = Path(tmp) / "out"
                env = dict(os.environ)
                env.update({
                    "ATF_LLM_BASE_URL": f"http://127.0.0.1:{server.server_port}/v1",
                    "ATF_LLM_API_KEY": "test-key",
                    "ATF_LLM_MODEL": "fake-model",
                    "ATF_PROMPT_LOG": "0",
                })
                for key in ("ATF_LLM_CONFIG", "OPENAI_BASE_URL", "OPENAI_API_KEY",
                            "OPENAI_MODEL", "DEEPSEEK_API_KEY"):
                    env.pop(key, None)
                cmd = [sys.executable, str(PY_DIR / "auto_office.py"),
                       "--source-root", str(source), "--output-root", str(output), "--jobs", "1"]
                proc = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8",
                                      errors="replace", timeout=120, env=env)
                self.assertEqual(proc.returncode, 0, proc.stdout + "\n" + proc.stderr)
                out_dir = output / "自动生成" / "教务" / "成绩单" / "学生成绩表"
                for name in ("domain_profile.json", "records.json", "mapping.json",
                             "report.json", "data.xlsx", "output/学生成绩表-3行.xlsx"):
                    self.assertTrue((out_dir / name).exists(), name)

                profile = json.loads((out_dir / "domain_profile.json").read_text(encoding="utf-8"))
                self.assertEqual(profile["domain"], "教育成绩")
                self.assertTrue(any(c["type"] == "formula" and c["target"] == "f_e"
                                    for c in profile["constraints"]))
                records_payload = json.loads((out_dir / "records.json").read_text(encoding="utf-8"))
                self.assertEqual(records_payload["domain"], "教育成绩")
                self.assertEqual(records_payload["domain_profile"]["domain"], "教育成绩")
                mapping = json.loads((out_dir / "mapping.json").read_text(encoding="utf-8"))
                self.assertEqual(mapping["domain"], "教育成绩")
                self.assertTrue(mapping["template_sha256"])
                report = json.loads((out_dir / "report.json").read_text(encoding="utf-8"))
                self.assertEqual(report["domain"], "教育成绩")
                self.assertEqual(report["llm"]["domain_profile"]["domain"], "教育成绩")

                index = json.loads((output / "自动生成" / "index.json").read_text(encoding="utf-8"))
                self.assertEqual(index["summary"]["by_domain"], {"教育成绩": 1})

                wb = openpyxl.load_workbook(out_dir / "output" / "学生成绩表-3行.xlsx",
                                            data_only=False)
                ws = wb.active
                self.assertIsNotNone(ws)
                self.assertEqual([ws.cell(1, c).value for c in range(1, 6)],
                                 ["学号", "姓名", "语文", "数学", "总分"])
                self.assertEqual([ws.cell(2, c).value for c in range(1, 6)],
                                 ["S0001", "甲一", 88, 92, 180])
                self.assertEqual(ws.cell(4, 5).value, 120)
                wb.close()

                # The analyzer must run first and feed domain-specific prompts downstream.
                analyzer_prompts = [p for p in FakeLlmHandler.prompts if "模板领域分析器" in p]
                generator_prompts = [p for p in FakeLlmHandler.prompts if "数据构造器" in p]
                reviewer_prompts = [p for p in FakeLlmHandler.prompts if "数据质量审查员" in p]
                self.assertEqual(len(analyzer_prompts), 1, FakeLlmHandler.prompts)
                self.assertIn("样例值", analyzer_prompts[0])
                self.assertEqual(len(generator_prompts), 1)
                self.assertIn("教育成绩领域的数据构造器", generator_prompts[0])
                self.assertIn("程序硬约束", generator_prompts[0])
                self.assertIn("f_c + f_d", generator_prompts[0])
                self.assertEqual(len(reviewer_prompts), 1)
                self.assertIn("教育成绩", reviewer_prompts[0])
                self.assertEqual(len(FakeLlmHandler.prompts), 3)

                # Second run reuses domain_profile.json and records.json without any LLM call.
                proc2 = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8",
                                       errors="replace", timeout=120, env=env)
                self.assertEqual(proc2.returncode, 0, proc2.stdout + "\n" + proc2.stderr)
                self.assertEqual(len(FakeLlmHandler.prompts), 3)
                first_hash = (out_dir / "output" / "学生成绩表-3行.xlsx").read_bytes()
                proc3 = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8",
                                       errors="replace", timeout=120, env=env)
                self.assertEqual(proc3.returncode, 0, proc3.stdout + "\n" + proc3.stderr)
                self.assertEqual((out_dir / "output" / "学生成绩表-3行.xlsx").read_bytes(), first_hash)
        finally:
            server.shutdown()
            server.server_close()


if __name__ == "__main__":
    unittest.main()
