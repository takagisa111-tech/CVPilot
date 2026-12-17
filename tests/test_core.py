"""Core tests - no GUI, no network.  Run:  python -m unittest discover tests"""

import json
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from core import ai_engine  # noqa: E402
from core.config import load_job_config  # noqa: E402
from core.data_gen import evaluate, generate_test_data  # noqa: E402
from core.engine import merge_results, run_engine  # noqa: E402
from core.excel_out import read_candidates, write_excel  # noqa: E402
from core.letters import make_letters  # noqa: E402
from core.parser import extract_fields  # noqa: E402
from core.report import make_report  # noqa: E402
from core.schema import CANDIDATE_COLUMNS, OPTIONAL_COLUMNS  # noqa: E402


class CoreTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tmp = Path(tempfile.mkdtemp())
        ai_engine.CACHE_PATH = cls.tmp / "ai_cache.json"  # never touch the real cache
        ai_engine._cache = None
        cls.info = generate_test_data(cls.tmp / "data", n=40, seed=7)
        cls.cfg = load_job_config(cls.info["config"])
        cls.df, cls.failed = run_engine(cls.info["resume_dir"], cls.cfg)

    def test_schema_and_failures(self):
        self.assertEqual(list(self.df.columns), CANDIDATE_COLUMNS + OPTIONAL_COLUMNS)
        self.assertEqual(len(self.df), 40)
        self.assertEqual({f["file"] for f in self.failed}, {"CV_broken_scan.pdf", "CV_corrupt.docx"})
        self.assertEqual(list(self.df["rank"]), list(range(1, 41)))

    def test_accuracy_on_generated_data(self):
        acc = evaluate(self.df, self.info["truth"])
        for field in ("name", "email", "education_level", "years_experience", "skills_exact"):
            self.assertGreaterEqual(acc[field], 90, field)

    def test_parser_edge_cases(self):
        f = extract_fields("JOHN TAN\nEmail: john@x.com | Tel: 9123 4567\nWork Experience\n"
                           "Analyst, DBS (Jan 2020 - Jan 2023)\nEducation\nBSc, NUS (2015 - 2019)")
        self.assertEqual(f["name"], "John Tan")
        self.assertEqual(f["years_experience"], 3.0)  # education years are not counted
        self.assertEqual(f["education_level"], "Bachelor")

    def test_outputs(self):
        xlsx = write_excel(self.df, self.tmp / "out" / "c.xlsx", job_title="Data Analyst")
        back = read_candidates(xlsx)
        self.assertEqual(list(back.columns), CANDIDATE_COLUMNS)
        res = make_letters(xlsx, self.tmp / "out" / "letters", "Data Analyst")
        self.assertEqual(res["invitations"], int((self.df["status"] == "Shortlist").sum()))
        self.assertTrue(Path(make_report(xlsx, self.tmp / "out" / "r.pptx", "Data Analyst")).exists())

    def test_merge_results(self):
        old, new = self.df.iloc[:30].copy(), self.df.iloc[25:].copy()
        merged = merge_results(old, new)
        self.assertEqual(len(merged), 40)
        self.assertTrue(merged["candidate_id"].is_unique)

    def test_ai_mode_with_mocked_deepseek(self):
        reply = {"name": "Mock Person", "email": "mock@x.com", "phone": "+65 9000 0000",
                 "education": "MSc Analytics", "education_level": "master", "years_experience": 4,
                 "skills": ["Python", "power bi", "Cooking"], "comment": "Strong analyst."}
        resp = mock.Mock(status_code=200)
        resp.json.return_value = {"choices": [{"message": {"content": json.dumps(reply)}}]}
        with mock.patch.object(ai_engine.requests, "post", return_value=resp) as post:
            df, _ = run_engine(self.info["resume_dir"], self.cfg, use_ai=True,
                               ai_settings={"api_key": "sk-test", "workers": 2, "cache": False})
        self.assertTrue(post.called)
        self.assertEqual(post.call_args.kwargs["json"]["response_format"], {"type": "json_object"})
        row = df.iloc[0]
        self.assertEqual(row["parse_mode"], "ai")
        self.assertEqual(row["education_level"], "Master")
        self.assertNotEqual(row["email"], "mock@x.com")       # regex email beats AI email
        self.assertIn("Power BI", row["matched_skills"])     # case-insensitive mapping
        self.assertNotIn("Cooking", row["matched_skills"])   # unknown skills dropped
        self.assertEqual(list(df.columns), CANDIDATE_COLUMNS + OPTIONAL_COLUMNS)

    def test_ai_failure_falls_back_to_rules(self):
        with mock.patch.object(ai_engine.requests, "post", side_effect=ai_engine.requests.ConnectionError()):
            df, _ = run_engine(self.info["resume_dir"], self.cfg, use_ai=True,
                               ai_settings={"api_key": "sk-test", "retries": 0, "cache": False, "workers": 1})
        self.assertEqual(set(df["parse_mode"]), {"rule (AI fallback)"})
        self.assertTrue(ai_engine.stats["paused"])             # circuit breaker opened
        self.assertEqual(ai_engine.stats["errors"], ai_engine.BREAKER_LIMIT)
        self.assertEqual(list(df["total_score"]), list(self.df["total_score"]))


    def test_ai_cache(self):
        reply = {"name": "X Y", "education_level": "Bachelor", "skills": ["SQL"], "comment": "ok"}
        resp = mock.Mock(status_code=200)
        resp.json.return_value = {"choices": [{"message": {"content": json.dumps(reply)}}],
                                  "usage": {"total_tokens": 100}}
        settings = {"api_key": "sk-test", "workers": 1}
        with mock.patch.object(ai_engine.requests, "post", return_value=resp) as post:
            run_engine(self.info["resume_dir"], self.cfg, use_ai=True, ai_settings=settings)
            first = post.call_count
            run_engine(self.info["resume_dir"], self.cfg, use_ai=True, ai_settings=settings)
        self.assertEqual(first, 40)
        self.assertEqual(post.call_count, 40)                  # second run fully cached
        self.assertEqual(ai_engine.stats["cache_hits"], 40)

    def test_rejected_key_pauses_immediately(self):
        resp = mock.Mock(status_code=401, text="bad key")
        with mock.patch.object(ai_engine.requests, "post", return_value=resp) as post:
            run_engine(self.info["resume_dir"], self.cfg, use_ai=True,
                       ai_settings={"api_key": "sk-bad", "workers": 1, "cache": False})
        self.assertEqual(post.call_count, 1)

    def test_parser_formats(self):
        f = extract_fields("张伟\n手机：138 1234 5678 邮箱 zw@qq.com\n工作经历\n分析师 2020年3月 至今\n"
                           "教育背景\n本科 2016-2020")
        self.assertEqual((f["name"], f["education_level"], f["phone"]), ("张伟", "Bachelor", "138 1234 5678"))
        f = extract_fields("Ann Lee\nExperience\nA 03/2019 - 05/2021\nB 2021.06 – 2023.06\nEducation\nMSc 2015 - 2017")
        self.assertEqual(f["years_experience"], 4.2)  # 2.2 + 2.0 years
        f = extract_fields("Kim Ong\nSkills: MS Excel\nEducation\nDiploma in IT")
        self.assertEqual(f["education_level"], "Diploma")      # "MS Excel" is not a master's degree

    def test_duplicates_flagged(self):
        from core.engine import flag_duplicates
        dup = self.df.iloc[:2].copy()
        dup.loc[dup.index[1], "email"] = dup.iloc[0]["email"].upper()
        flagged = flag_duplicates(dup)
        self.assertTrue(flagged["flags"].str.contains("Possible duplicate").all())

    def test_config_errors(self):
        import pandas as pd
        from core.config import ConfigError
        bad = self.tmp / "bad.xlsx"
        pd.DataFrame({"key": ["min_years"], "value": ["-1"]}).to_excel(bad, sheet_name="job", index=False)
        with self.assertRaises(ConfigError):
            load_job_config(bad)


if __name__ == "__main__":
    unittest.main()
