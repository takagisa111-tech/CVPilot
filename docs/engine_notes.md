
## Update 15 Dec 2026 (classmate review fixes)
- `core/parser.py`: names with a trailing number (`Marcus Tan 24`), a `Candidate:` / `Applicant -` label,
  or a two-column layout are now read correctly; `name_from_filename()` is the fallback
  (flag: "Name from file name").
- `core/privacy.py` (new): `redact_name()` removes the name from AI text. The AI prompts also forbid names,
  so blind mode never leaks identity through `ai_comment` or JD-match summaries.
- `core/engine.py`: sub-folders are read (one folder per role). Three optional columns are added after the
  frozen 20: `role` (sub-folder name, else the job title), `batch_month` (YYYY-MM) and `file_date`.
