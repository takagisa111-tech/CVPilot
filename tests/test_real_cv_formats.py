"""Formats seen in real CVs that the generated test set does not cover."""
import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from core.parser import extract_fields, name_from_filename  # noqa: E402

CV = """Jiahui, Lin
Mobile Phone: (+65) 9123 4567 / Email: someone@example.com
SUMMARY
MSc Business Analytics student. Skilled in Python, SQL, Machine Learning.
WORK EXPERIENCE
Example Advertising Co., Ltd, China Jul 2025 - Dec 2025
Data Analyst Intern
Example Technology Co., Ltd, China Jul 2024 - Jan 2025
User Operations Intern
EXTRA-CURRICULARS
Mathematical Contest in Modelling, Team leader Jan 2025 - Feb 2025
EDUCATION
Nanyang Technological University Jul 2026 - Present
MSc in Business Analytics
"""


class RealCvFormats(unittest.TestCase):
    def test_comma_name(self):
        self.assertEqual(extract_fields(CV)["name"], "Jiahui Lin")

    def test_extracurriculars_are_not_work(self):
        # 0.5 + 0.4 years of jobs; the Jan–Feb contest must not be added
        self.assertAlmostEqual(extract_fields(CV)["years_experience"], 0.9, places=1)

    def test_master_found(self):
        self.assertEqual(extract_fields(CV)["education_level"], "Master")

    def test_language_word_in_file_name(self):
        self.assertEqual(name_from_filename("Lin_Jiahui_English.pdf"), "Lin Jiahui")


if __name__ == "__main__":
    unittest.main()
