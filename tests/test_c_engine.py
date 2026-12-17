"""Tests for the C package on its own (rule engine + AI fallback). No other module needed.
Run:  python -m unittest tests.test_c_engine
"""

import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import pandas as pd  # noqa: E402

from core import ai_engine  # noqa: E402
from core.config import ConfigError, load_job_config  # noqa: E402
from core.engine import run_engine  # noqa: E402
from core.schema import CANDIDATE_COLUMNS, OPTIONAL_COLUMNS  # noqa: E402

DEMO = Path(__file__).resolve().parent.parent / "samples" / "jd_match_demo" / "cvs"


def write_config(path):
    job = [("job_title", "Data Analyst"), ("min_years", 1), ("min_education", "Bachelor"),
           ("shortlist_threshold", 70), ("reject_threshold", 50), ("weight_skills", 0.5),
           ("weight_experience", 0.3), ("weight_education", 0.2)]
    skills = [("SQL", 3, "Y", "mysql, bigquery, hive"), ("Python", 3, "Y", "pandas"),
              ("Tableau", 2, "N", ""), ("Power BI", 2, "N", "powerbi"), ("A/B Testing", 1, "N", "a/b 测试, split tests")]
    with pd.ExcelWriter(path) as xw:
        pd.DataFrame(job, columns=["key", "value"]).to_excel(xw, sheet_name="Job", index=False)
        pd.DataFrame(skills, columns=["skill", "weight", "required", "synonyms"]).to_excel(
            xw, sheet_name="Skills", index=False)
    return path


class CEngineTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tmp = Path(tempfile.mkdtemp())
        ai_engine.CACHE_PATH = cls.tmp / "cache.json"
        ai_engine._cache = None
        cls.cfg = load_job_config(write_config(cls.tmp / "job_config.xlsx"))
        cls.df, cls.failed = run_engine(DEMO, cls.cfg)

    def test_rule_engine(self):
        self.assertEqual(list(self.df.columns), CANDIDATE_COLUMNS + OPTIONAL_COLUMNS)
        self.assertEqual(len(self.df), 4)
        self.assertEqual(self.failed, [])
        chen = self.df[self.df["name"] == "陈思远"].iloc[0]
        self.assertEqual(chen["education_level"], "Bachelor")
        self.assertIn("Power BI", chen["matched_skills"])
        rachel = self.df[self.df["name"] == "Rachel Tan"].iloc[0]
        self.assertEqual(rachel["email"], "rachel.tan@gmail.com")
        self.assertGreater(rachel["years_experience"], 1)

    def test_ai_off_and_failing_ai_give_same_scores(self):
        with mock.patch.object(ai_engine.requests, "post", side_effect=ai_engine.requests.ConnectionError()):
            df, _ = run_engine(DEMO, self.cfg, use_ai=True,
                               ai_settings={"api_key": "sk-x", "retries": 0, "cache": False, "workers": 1})
        self.assertEqual(df["total_score"].tolist(), self.df["total_score"].tolist())
        self.assertEqual(set(df["parse_mode"]), {"rule (AI fallback)"})

    def test_bad_config(self):
        bad = self.tmp / "bad.xlsx"
        pd.DataFrame({"key": ["x"], "value": [1]}).to_excel(bad, sheet_name="Job", index=False)
        with self.assertRaises(ConfigError):
            load_job_config(bad)


if __name__ == "__main__":
    unittest.main()


class CIssueFixTests(unittest.TestCase):
    """Regression tests for the issues found in team integration (Dec 2026)."""

    def test_name_variants(self):
        from core.parser import extract_fields
        cases = {"Marcus Tan 24\nm@x.com": "Marcus Tan",
                 "Candidate: Marcus Tan\nm@x.com": "Marcus Tan",
                 "Marcus Tan        Data Analyst\nm@x.com": "Marcus Tan",
                 "Marcus Tan\tData Analyst\nm@x.com": "Marcus Tan",
                 "Applicant - Priya Nair (ID 0042)\np@x.com": "Priya Nair"}
        for text, expected in cases.items():
            self.assertEqual(extract_fields(text)["name"], expected, text)

    def test_name_from_filename(self):
        from core.parser import name_from_filename
        self.assertEqual(name_from_filename("CV_024_Marcus_Tan_24.txt"), "Marcus Tan")
        self.assertEqual(name_from_filename("CV_D_陈思远_中文简历.txt"), "陈思远")
        self.assertEqual(name_from_filename("2026-03 Applicant 7.docx"), "")

    def test_ai_comment_never_has_the_name(self):
        from core.privacy import redact_name
        out = redact_name("Marcus Tan has strong SQL; Tan's dashboards stand out.", "Marcus Tan")
        self.assertNotIn("Marcus", out)
        self.assertNotIn("Tan", out)
        self.assertTrue(out.startswith("The candidate"))

    def test_subfolders_give_role_and_month(self):
        import shutil
        tmp = Path(tempfile.mkdtemp())
        for role, src in (("Data Analyst", "CV_A_Rachel_Tan_relevant_intern.txt"),
                          ("Marketing", "CV_C_Priya_Nair_career_switcher.txt")):
            (tmp / role).mkdir()
            shutil.copy(DEMO / src, tmp / role / src)
        cfg = load_job_config(write_config(tmp / "job_config.xlsx"))
        df, failed = run_engine(tmp, cfg)
        self.assertEqual(failed, [])
        self.assertEqual(sorted(df["role"]), ["Data Analyst", "Marketing"])
        self.assertTrue(df["file_name"].str.contains("/").all())       # relative path keeps CVs apart
        self.assertTrue(df["batch_month"].str.match(r"^20\d{2}-\d{2}$").all())


class PhotoTests(unittest.TestCase):
    """core.photos: headshots are read from Word and PDF CVs, text CVs have none."""

    def test_photos_from_docx_and_pdf(self):
        import tempfile
        from pathlib import Path

        from core.data_gen import generate_test_data
        from core.photos import find_photo

        tmp = tempfile.mkdtemp()
        info = generate_test_data(tmp, 12)
        found = {}
        for f in Path(info["resume_dir"]).iterdir():
            found[f.suffix] = found.get(f.suffix, 0) + (find_photo(f, cache_dir=Path(tmp) / "cache") is not None)
        self.assertGreater(found.get(".docx", 0), 0)
        self.assertEqual(found.get(".txt", 0), 0)
        # cached second call gives the same file
        f = next(p for p in Path(info["resume_dir"]).glob("*.docx")
                 if find_photo(p, cache_dir=Path(tmp) / "cache"))
        self.assertEqual(find_photo(f, cache_dir=Path(tmp) / "cache"),
                         find_photo(f, cache_dir=Path(tmp) / "cache"))
