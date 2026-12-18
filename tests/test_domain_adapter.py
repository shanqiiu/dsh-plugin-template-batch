# -*- coding: utf-8 -*-
import json
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

PY_DIR = Path(__file__).resolve().parents[1] / "py"
sys.path.insert(0, str(PY_DIR))
import domain_adapter  # noqa: E402
import llm_client  # noqa: E402


PROFILE = {
    "domain": "教育成绩",
    "purpose": "生成学生成绩记录",
    "review_focus": "分数、总分与等级关系一致",
    "field_hints": {
        "f_a": "学号，S 开头 4 位数字",
        "f_b": "学生姓名",
        "f_c": "语文分数 0~100",
        "f_d": "数学分数 0~100",
        "f_e": "总分，等于语文+数学",
    },
    "scenario": "生成 3 条成绩记录：2 条正常，1 条数学不及格",
    "rules": "- 总分等于语文加数学\n- 学号不重复",
    "constraints": [
        {"type": "unique", "fields": ["f_a"]},
        {"type": "range", "field": "f_c", "min": 0, "max": 100},
        {"type": "formula", "target": "f_e", "expr": "f_c + f_d", "tolerance": 0.01},
    ],
}


class DomainAdapterTests(unittest.TestCase):
    def test_analyze_cache_and_merge(self):
        class FakeResult:
            def __init__(self, text):
                self.text = text
                self.finish_reason = "stop"
                self.usage = {"total_tokens": 10}

        spec = {"slug": "成绩表", "title": "学生成绩表", "record_count": 3,
                "data_rules": {"field_hints": {"f_a": "学号"}}}
        fields = ["f_a", "f_b", "f_c", "f_d", "f_e"]
        labels = {"f_a": "学号", "f_b": "姓名", "f_c": "语文", "f_d": "数学", "f_e": "总分"}
        ctx = {"kind": "table", "file_name": "成绩表.xlsx",
               "structure": ["sheet=Sheet1", "header_row=1"],
               "samples": [{"f_a": "S0001", "f_b": "甲", "f_c": 80, "f_d": 90, "f_e": 170}]}
        calls = []

        def fake_chat(prompt, cfg=None, **kwargs):
            calls.append(prompt)
            return FakeResult("```json\n" + json.dumps(PROFILE, ensure_ascii=False) + "\n```")

        with tempfile.TemporaryDirectory() as tmp, mock.patch.object(llm_client, "chat", side_effect=fake_chat):
            out = Path(tmp)
            cfg = {"llm": {"configured": True, "base_url": "https://example.test/v1",
                           "api_key": "", "model": "fake-model", "max_tokens": 100}}
            profile = domain_adapter.analyze_template(
                spec, fields, labels, out, refresh=False, template_context=ctx, cfg=cfg)
            self.assertEqual(profile["domain"], "教育成绩")
            self.assertEqual(profile["attempts"], 1)
            self.assertIn("模板领域分析器", calls[0])
            self.assertIn("样例值", calls[0])
            self.assertIn("不要预设模板一定属于医疗、办公", calls[0])
            self.assertIn("教育成绩", profile["domain"])
            cached_file = out / "domain_profile.json"
            self.assertTrue(cached_file.exists())

            # Cache hit: no additional LLM call.
            before = len(calls)
            again = domain_adapter.analyze_template(
                spec, fields, labels, out, refresh=False, template_context=ctx, cfg=cfg)
            self.assertEqual(len(calls), before)
            self.assertTrue(again.get("cache_used"))
            self.assertEqual(again["domain"], "教育成绩")

            # merge_profile updates spec in place.
            domain_adapter.merge_profile(spec, profile)
            self.assertEqual(spec["domain"], "教育成绩")
            self.assertEqual(spec["data_rules"]["rules"], PROFILE["rules"])
            self.assertEqual(len(spec["constraints"]), 3)
            self.assertEqual(spec["_domain_profile"]["domain"], "教育成绩")

    def test_invalid_profile_retries_then_fails(self):
        class FakeResult:
            def __init__(self, text):
                self.text = text
                self.finish_reason = "stop"
                self.usage = {}

        bad = dict(PROFILE)
        bad["field_hints"] = {"f_a": "学号"}  # missing other fields
        bad["constraints"] = [{"type": "formula", "target": "f_e", "expr": "unknown + 1"}]
        spec = {"slug": "成绩表", "title": "学生成绩表", "record_count": 3}
        fields = ["f_a", "f_b"]
        labels = {"f_a": "学号", "f_b": "姓名"}
        cfg = {"llm": {"configured": True, "base_url": "x", "api_key": "", "model": "m"}}
        prompts = []

        def fake_chat(prompt, cfg=None, **kwargs):
            prompts.append(prompt)
            return FakeResult(json.dumps(bad, ensure_ascii=False))

        with tempfile.TemporaryDirectory() as tmp, mock.patch.object(llm_client, "chat", side_effect=fake_chat):
            with self.assertRaises(RuntimeError) as ctx:
                domain_adapter.analyze_template(
                    spec, fields, labels, Path(tmp), cfg=cfg)
            self.assertIn("领域分析", str(ctx.exception))
            self.assertEqual(len(prompts), 3)
            self.assertIn("上一次输出", prompts[1])


if __name__ == "__main__":
    unittest.main()
