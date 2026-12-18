# Output examples

Real output of CVPilot, produced from the sample data in [`../test_data`](../test_data)
(60 generated CVs + 2 broken files, job: *Data Analyst*) with the rule engine and no edits.

| Input (before) | Output (after) |
|---|---|
| `test_data/resumes/` – 62 CVs as Word, PDF and text | [`candidates_example.xlsx`](candidates_example.xlsx) – every candidate scored, ranked and flagged (*Candidates* + *Summary* sheets) |
| `test_data/job_config.xlsx` – skills, weights, thresholds | [`letters/invitations/`](letters/invitations) – 22 interview invitations (Word) |
| `templates/*.docx` – letter templates | [`letters/rejections/`](letters/rejections) – 20 rejection letters (Word) |
| | [`recruitment_report_example.pptx`](recruitment_report_example.pptx) – 7-slide monthly report with native charts ([preview](report_preview.jpg)) |

Result of this run: **60 CVs screened in under a second** – 22 Shortlist, 18 Review, 20 Reject;
2 unreadable files reported. The 18 *Review* candidates get no letter until HR fills in
*HR Decision* (Invite / Reject / Hold) in the Excel.

To reproduce: run the app on the sample data (it opens on it by default), or from Python:

```python
from core.config import load_job_config
from core.engine import run_engine
from core.excel_out import write_excel
from core.letters import make_letters
from core.report import make_report

cfg = load_job_config("test_data/job_config.xlsx")
df, failed = run_engine("test_data/resumes", cfg)   # failed = unreadable files
xlsx = write_excel(df, "out/candidates.xlsx", job_title=cfg.job_title)
make_letters(xlsx, "out/letters", job_title=cfg.job_title, company="Demo Company", contact="HR Team")
make_report(xlsx, "out/report.pptx", job_title=cfg.job_title, resume_dir="test_data/resumes")
```

![Report preview](report_preview.jpg)
