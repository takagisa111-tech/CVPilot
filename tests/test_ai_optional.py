"""AI is a bonus: everything else must work without it.

Covers: no 'requests' package, no network, no API key, broken AI answers.
In every case the rule pipeline (data -> screening -> Excel -> letters -> report)
must finish, and AI mode must give exactly the rule result.
"""

import json
import os
import socket
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from core import ai_engine, jd_match  # noqa: E402
from core.data_gen import generate_test_data  # noqa: E402
from core.engine import run_engine  # noqa: E402

COMPARE = ["file_name", "name", "email", "phone", "education_level", "years_experience",
           "matched_skills", "total_score", "status", "rank"]


class AIOptionalTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tmp = Path(tempfile.mkdtemp())
        ai_engine.CACHE_PATH = cls.tmp / "cache.json"
        ai_engine._cache = None
        cls.info = generate_test_data(cls.tmp / "data", n=20, seed=3)
        cls.rule_df, _ = run_engine(cls.info["resume_dir"], cls.info["config"])

    def assert_same_as_rules(self, df):
        self.assertEqual(df[COMPARE].astype(str).values.tolist(), self.rule_df[COMPARE].astype(str).values.tolist())
        self.assertEqual(set(df["parse_mode"]), {"rule (AI fallback)"})

    def test_full_pipeline_without_requests_package(self):
        """Simulate a laptop where 'requests' is not installed."""
        script = f"""
import sys
sys.modules["requests"] = None          # any 'import requests' now fails
sys.path.insert(0, {str(ROOT)!r})
from core.data_gen import generate_test_data
from core.engine import run_engine
from core.excel_out import write_excel
from core.letters import make_letters
from core.report import make_report
from core.settings import load_settings
info = generate_test_data({str(self.tmp / 'noreq')!r}, n=10)
df, failed = run_engine(info["resume_dir"], info["config"])
x = write_excel(df, {str(self.tmp / 'noreq' / 'c.xlsx')!r})
make_letters(x, {str(self.tmp / 'noreq' / 'letters')!r})
make_report(x, {str(self.tmp / 'noreq' / 'r.pptx')!r})
df2, _ = run_engine(info["resume_dir"], info["config"], use_ai=True, ai_settings={{"api_key": "sk"}})
assert set(df2["parse_mode"]) == {{"rule (AI fallback)"}}, df2["parse_mode"].unique()
assert df2["total_score"].tolist() == df["total_score"].tolist()
print("OK", len(df))
"""
        env = dict(os.environ, HOME=str(self.tmp))
        out = subprocess.run([sys.executable, "-c", script], capture_output=True, text=True, env=env, timeout=120)
        self.assertEqual(out.returncode, 0, out.stderr[-1500:])
        self.assertIn("OK 10", out.stdout)

    def test_no_network(self):
        def refuse(*a, **k):
            raise OSError("network is off")
        with mock.patch.object(socket.socket, "connect", side_effect=refuse):
            df, _ = run_engine(self.info["resume_dir"], self.info["config"], use_ai=True,
                               ai_settings={"api_key": "sk-test", "retries": 1, "cache": False, "workers": 2})
        self.assert_same_as_rules(df)
        self.assertTrue(ai_engine.stats["paused"])          # stopped trying after a few failures

    def test_no_api_key(self):
        with mock.patch.dict(os.environ, {"DEEPSEEK_API_KEY": ""}):
            df, _ = run_engine(self.info["resume_dir"], self.info["config"], use_ai=True,
                               ai_settings={"api_key": "", "cache": False})
        self.assert_same_as_rules(df)
        self.assertEqual(ai_engine.stats["errors"], 1)      # one attempt, then paused

    def test_garbage_ai_answers(self):
        """Non-JSON, wrong types and impossible values must never break the table."""
        answers = iter(["not json at all", json.dumps(["a", "list"]),
                        json.dumps({"years_experience": 999, "education_level": "Wizard",
                                    "skills": "SQL; Cooking", "email": "nope", "phone": "12"})] * 50)

        def post(*a, **k):
            r = mock.Mock(status_code=200)
            r.json.return_value = {"choices": [{"message": {"content": next(answers)}}]}
            return r
        with mock.patch.object(ai_engine.requests, "post", side_effect=post):
            df, _ = run_engine(self.info["resume_dir"], self.info["config"], use_ai=True,
                               ai_settings={"api_key": "sk-test", "retries": 0, "cache": False, "workers": 1})
        self.assertEqual(len(df), len(self.rule_df))
        self.assertTrue(df["total_score"].between(0, 100).all())
        self.assertFalse(df["years_experience"].astype(float).gt(60).any())
        self.assertFalse(df["email"].eq("nope").any())

    def test_jd_match_without_ai_exits_cleanly(self):
        with mock.patch.dict(os.environ, {"DEEPSEEK_API_KEY": "", "HOME": str(self.tmp)}), \
                mock.patch("core.settings.load_settings", return_value={"ai": {"api_key": ""}}):
            with self.assertRaises(SystemExit) as ctx:
                jd_match.main(["--cvs", self.info["resume_dir"], "--jd", str(Path(self.info["config"]).parent
                                                                            / "job_description.docx")])
        self.assertIn("Rule-based screening is not affected", str(ctx.exception))

    def test_default_settings_have_ai_off(self):
        from core.settings import DEFAULTS
        self.assertFalse(DEFAULTS["use_ai"])


if __name__ == "__main__":
    unittest.main()
