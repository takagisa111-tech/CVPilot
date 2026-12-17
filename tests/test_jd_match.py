"""Tests for core/jd_match.py with a mocked DeepSeek (no network)."""

import json
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from core import ai_engine, jd_match  # noqa: E402

DEMO = Path(__file__).resolve().parent.parent / "samples" / "jd_match_demo"

JD_REPLY = {"title": "Data Analyst", "requirements": [
    {"type": "must", "text": "1+ year SQL on business data"},
    {"type": "must", "text": "Python (pandas) for analysis"},
    {"type": "must", "text": "Dashboards in Tableau or Power BI"},
    {"type": "nice", "text": "A/B testing experience"},
    {"type": "duty", "text": "Present findings to stakeholders"},
    {"type": "bogus", "text": "ignored: unknown type"},
]}


def cv_reply(verdicts, exps):
    return {"experiences": exps,
            "requirements": [{"id": f"R{i}", "verdict": v, "evidence": "e"} for i, v in enumerate(verdicts, 1)],
            "strengths": ["s1"], "gaps": ["g1"], "summary": "ok"}


REPLIES = {  # keyed by a word that appears only in that CV
    "Shopee": cv_reply(["met", "met", "met", "met", "met"], [
        {"type": "job", "title": "Data Analyst", "start": "2025-07", "end": "present", "relevance": "high",
         "matched": ["R1", "r3", "R9"]},
        {"type": "internship", "title": "Intern", "start": "2024-05", "end": "2024-08", "relevance": "high"},
        {"type": "project", "title": "Churn", "start": "2024", "end": "2024", "relevance": "medium"}]),
    "Uniqlo": cv_reply(["partial", "partial", "not_met", "not_met", "not_met"], [
        {"type": "job", "title": "Sales Associate", "start": "2022-01", "end": "2024-12", "relevance": "low"},
        {"type": "weird", "title": "Bar chart", "relevance": "unknown"}]),
    "Grab": cv_reply(["partial", "partial", "met", "met", "met"], []),
    "陈思远": cv_reply(["met", "met", "met", "met", "met"], []),
}


def fake_post(url, headers=None, json=None, timeout=None):
    content = json["messages"][-1]["content"]
    if "Split this job description" in content:
        data = JD_REPLY
    else:
        data = next(v for k, v in REPLIES.items() if k in content)
    resp = mock.Mock(status_code=200)
    resp.json.return_value = {"choices": [{"message": {"content": _dumps(data)}}], "usage": {"total_tokens": 50}}
    return resp


def _dumps(x):
    return json.dumps(x, ensure_ascii=False)


class JDMatchTests(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp())
        ai_engine.CACHE_PATH = self.tmp / "cache.json"
        ai_engine._cache = None
        self.settings = {"api_key": "sk-test", "workers": 2}
        self.jd = jd_match.load_jd(DEMO / "job_description.txt")

    def run_match(self):
        with mock.patch.object(ai_engine.requests, "post", side_effect=fake_post) as post:
            result = jd_match.match_folder(DEMO / "cvs", self.jd, self.settings)
        return result, post

    def test_ranking_and_scores(self):
        (summary, reqs, exps, failed), _ = self.run_match()
        self.assertEqual(failed, [])
        self.assertEqual(len(summary), 4)
        self.assertEqual(summary.iloc[-1]["name"], "Marcus Lim")      # keyword stuffer ranks last
        rachel = summary[summary["name"] == "Rachel Tan"].iloc[0]
        self.assertEqual(rachel["jd_fit_score"], 100.0)
        self.assertEqual(rachel["fit_level"], "Strong")
        self.assertEqual(rachel["must_have_met"], "3/3")
        self.assertEqual((rachel["jobs"], rachel["internships"], rachel["projects"]), (1, 1, 1))
        marcus = summary[summary["name"] == "Marcus Lim"].iloc[0]
        # weights must 3, nice 1, duty 1: (1.5 + 1.5 + 0 + 0 + 0) / 11
        self.assertAlmostEqual(marcus["jd_fit_score"], round(100 * 3 / 11, 1))
        self.assertEqual(marcus["fit_level"], "Weak")
        self.assertEqual(marcus["relevant_months"], 0)                # low relevance job counts 0
        priya = summary[summary["name"] == "Priya Nair"].iloc[0]
        self.assertEqual(priya["fit_level"], "Moderate")              # 8/11 = 72.7

    def test_validation(self):
        (summary, reqs, exps, _), _ = self.run_match()
        self.assertEqual(sorted(reqs["req_id"].unique()), ["R1", "R2", "R3", "R4", "R5"])  # bogus type dropped
        rachel_job = exps[(exps["name"] == "Rachel Tan") & (exps["type"] == "job")].iloc[0]
        self.assertEqual(rachel_job["matched_requirements"], "R1, R3")  # case fixed, unknown R9 dropped
        self.assertEqual(exps[exps["name"] == "Rachel Tan"]["months"].iloc[1], 3)
        weird = exps[exps["title"] == "Bar chart"].iloc[0]
        self.assertEqual((weird["type"], weird["relevance"]), ("other", "low"))

    def test_cache_second_run_is_free(self):
        _, post1 = self.run_match()
        self.assertEqual(post1.call_count, 5)                         # 1 JD + 4 CVs
        _, post2 = self.run_match()
        self.assertEqual(post2.call_count, 0)

    def test_cv_failure_does_not_stop_batch(self):
        def flaky(url, headers=None, json=None, timeout=None):
            if "Uniqlo" in json["messages"][-1]["content"]:
                return mock.Mock(status_code=400, text="bad request")
            return fake_post(url, headers, json, timeout)
        self.settings["retries"] = 0
        with mock.patch.object(ai_engine.requests, "post", side_effect=flaky):
            summary, *_ = jd_match.match_folder(DEMO / "cvs", self.jd, self.settings)
        marcus = summary[summary["name"] == "Marcus Lim"].iloc[0]
        self.assertEqual(marcus["analysis_mode"], "unavailable")
        self.assertEqual((summary["analysis_mode"] == "ai").sum(), 3)

    def test_excel_and_attach(self):
        (summary, reqs, exps, _), _ = self.run_match()
        out = jd_match.write_jd_report(summary, reqs, exps, self.tmp / "jd.xlsx")
        self.assertTrue(Path(out).exists())
        import pandas as pd
        cands = pd.DataFrame({"file_name": summary["file_name"], "total_score": 1})
        merged = jd_match.attach_jd_fit(cands, summary)
        self.assertIn("jd_fit_score", merged.columns)

    def test_durations_and_relevant_months(self):
        text = jd_match.annotate_durations("Analyst (Mar 2021 - Feb 2024)\n分析师 2022年7月 - 2023年7月")
        self.assertIn("[= 35 months]", text)
        self.assertIn("[= 12 months]", text)
        reqs = [{"id": "R1", "type": "must", "text": "x"}]
        analysis = jd_match._clean_analysis({"experiences": [
            {"type": "job", "start": "2021-01", "end": "2022-01", "relevance": "high"},
            {"type": "other", "title": "BSc", "start": "2016", "end": "2020", "relevance": "high"},
            {"type": "project", "start": "2023-01", "end": "2023-07", "relevance": "high"}],
            "requirements": [{"id": "R1", "verdict": "met"}]}, reqs)
        self.assertEqual(jd_match.score_analysis(analysis, reqs)["relevant_months"], 12)  # job only

    def test_months_parsing(self):
        self.assertEqual(jd_match._months("2022-01", "2024-12"), 35)
        self.assertEqual(jd_match._months("2024/5", "2024/8"), 3)
        self.assertIsNone(jd_match._months("", "2024"))
        self.assertIsNone(jd_match._months("2025", "2020"))


if __name__ == "__main__":
    unittest.main()
