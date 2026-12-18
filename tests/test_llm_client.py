# -*- coding: utf-8 -*-
import json
import os
import sys
import tempfile
import unittest
from pathlib import Path

PY_DIR = Path(__file__).resolve().parents[1] / "py"
sys.path.insert(0, str(PY_DIR))
import llm_client  # noqa: E402


class LlmClientTests(unittest.TestCase):
    def test_robust_json_parse_fenced(self):
        raw = '说明如下：\n```json\n{"records": [{"a": 1}], "ok": true}\n```\n结束'
        parsed = llm_client.robust_json_parse(raw)
        self.assertEqual(parsed, {"records": [{"a": 1}], "ok": True})

    def test_robust_json_parse_prose_with_braces_in_string(self):
        raw = '前缀 {"verdict": "pass", "issues": [], "note": "a } b"} 后缀'
        parsed = llm_client.robust_json_parse(raw)
        self.assertEqual(parsed["verdict"], "pass")

    def test_robust_json_parse_invalid(self):
        self.assertIsNone(llm_client.robust_json_parse("not json"))

    def test_load_config_from_environment(self):
        keys = [
            "ATF_LLM_BASE_URL", "ATF_LLM_API_KEY", "ATF_LLM_MODEL",
            "OPENAI_BASE_URL", "OPENAI_API_KEY", "OPENAI_MODEL",
            "DEEPSEEK_API_KEY", "ATF_LLM_CONFIG",
        ]
        old = {key: os.environ.get(key) for key in keys}
        try:
            for key in keys:
                os.environ.pop(key, None)
            os.environ["ATF_LLM_BASE_URL"] = "https://example.test/v1/"
            os.environ["ATF_LLM_MODEL"] = "test-model"
            os.environ["ATF_LLM_API_KEY"] = "test-key"
            cfg = llm_client.load_config()
            self.assertTrue(cfg["llm"]["configured"])
            self.assertEqual(cfg["llm"]["base_url"], "https://example.test/v1")
            self.assertEqual(cfg["llm"]["model"], "test-model")
            self.assertEqual(cfg["llm"]["api_key"], "test-key")
        finally:
            for key, value in old.items():
                if value is None:
                    os.environ.pop(key, None)
                else:
                    os.environ[key] = value

    def test_load_config_from_json_file(self):
        old = os.environ.get("ATF_LLM_CONFIG")
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "llm.json"
            path.write_text(json.dumps({
                "base_url": "https://example.test/v1",
                "model": "m1",
                "api_key": "k1",
            }), encoding="utf-8")
            try:
                os.environ["ATF_LLM_CONFIG"] = str(path)
                for key in ("ATF_LLM_BASE_URL", "ATF_LLM_API_KEY", "ATF_LLM_MODEL",
                            "OPENAI_BASE_URL", "OPENAI_API_KEY", "OPENAI_MODEL",
                            "DEEPSEEK_API_KEY"):
                    os.environ.pop(key, None)
                cfg = llm_client.load_config()
                self.assertTrue(cfg["llm"]["configured"])
                self.assertEqual(cfg["llm"]["model"], "m1")
            finally:
                if old is None:
                    os.environ.pop("ATF_LLM_CONFIG", None)
                else:
                    os.environ["ATF_LLM_CONFIG"] = old


if __name__ == "__main__":
    unittest.main()
