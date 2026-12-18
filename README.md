# CVPilot – CV screening for HR

CVPilot is a desktop app that screens a folder of CVs against a job, ranks the candidates
with a transparent score, and writes the follow-up work for HR: an Excel candidate table,
Word invitation and rejection letters, and a PowerPoint monthly report.

It runs completely offline with a rule engine. An AI mode (DeepSeek) is optional: it helps
read unusual CVs, and the app falls back to the rules whenever the AI is not available.

![Results page](docs/screenshots/03_results.png)

*Group project for AN6821 Python Programming for Business Automation (MSc Business
Analytics, Nanyang Technological University).*

---

## Contents

1. [What it does](#what-it-does)
2. [Quick start](#quick-start)
3. [Using the app](#using-the-app)
4. [How the score is calculated](#how-the-score-is-calculated)
5. [AI mode (optional)](#ai-mode-optional)
6. [Blind mode, photos and privacy](#blind-mode-photos-and-privacy)
7. [Outputs](#outputs)
8. [The job configuration file](#the-job-configuration-file)
9. [Test data](#test-data)
10. [Project structure](#project-structure)
11. [Tests](#tests)
12. [Limitations](#limitations)

---

## What it does

| Step | Page | What happens |
| --- | --- | --- |
| 1 | **Job** | Load `job_config.xlsx`: skills, weights, required skills, minimum experience and education, thresholds. The page shows exactly how candidates will be scored. |
| 2 | **Screening** | Pick the CV folder (Word, PDF, text; one sub-folder per role is fine) and run. Every CV is read, scored and ranked in about a second. The Excel table is saved automatically. |
| 3 | **Results** | Ranked table with photos, filters, search and sorting. Click a candidate to see the score breakdown, matched and missing skills, and anything that needs a check. |
| 4 | **Letters & Report** | HR reviews the Excel and fills *HR Decision*. One click writes every Word letter; one more click builds the monthly PowerPoint report. |

## Quick start

**Download:** get the latest ZIP from the [Releases page](https://github.com/takagisa111-tech/CVPilot/releases/latest)
(no Git needed), unzip it and follow the steps below from `cd CVPilot`.

Requirements: **Python 3.10 or newer** with tkinter (included in the python.org installers;
with Homebrew on macOS: `brew install python-tk`).

```bash
git clone https://github.com/takagisa111-tech/CVPilot.git
cd CVPilot
python3 -m venv .venv
source .venv/bin/activate          # Windows: .venv\Scripts\activate
pip install -r requirements.txt
python app.py
```

Or double-click `Start CVPilot.command` (macOS) or `Start CVPilot (Windows).bat`: the first
start creates `.venv` and installs the packages, later starts open straight away.

On the first start the app opens the sample job and the 60 sample CVs in
[`test_data/`](test_data), so you can press **Run screening** right away.

## Using the app

### 1 · Job

![Job page](docs/screenshots/01_job.png)

Choose the job configuration (`job_config.xlsx`). The left card shows the job and its skills
(● = weight, ✓ = required). The right card draws the scoring rules from the same file: the
three score weights, the decision thresholds and the required skills. *New template…*
writes an empty configuration to start from; *Open in Excel* edits the current one.

### 2 · Screening

![Screening page](docs/screenshots/02_screening.png)

- **CV folder** – Word (`.docx`), PDF and text files. CVs may sit in sub-folders, one per role
  (up to two levels deep); the folder name becomes the candidate's *role*. Unreadable files
  are listed, never skipped silently.
- **Mode** – *Rule engine* (offline, explainable) or *AI enhanced* (see below). Both use the
  same scoring rules.
- **Watch this folder** – new CVs dropped into the folder are screened automatically and
  merged into the results.
- After the run: counts per status, unreadable files, run time, and – for the sample data –
  the accuracy against the known answers.

Shortcuts: ⌘R / Ctrl+R runs the screening, ⌘1–5 / Ctrl+1–5 switch pages.

### 3 · Results

- **Filter** by status (All / Shortlist / Review / Reject), *Flagged only*, or search by name,
  skill or ID (⌘F / Ctrl+F; Esc clears).
- **Sort by** – best match (score), name A→Z or Z→A, most experience, highest education,
  most skills matched, needs a check first, or role. Clicking a column heading sorts by that
  column; clicking again reverses it.
- **Photo** – read from the CV itself (see [photos](#blind-mode-photos-and-privacy)); the ring
  colour is the status.
- **Detail panel** – score ring, the three part scores and the formula with this candidate's
  numbers, matched and missing skills, contact details, flags and the AI comment.
- **Yellow rows** – information is missing (name, email, phone, experience or education).
- **Right-click** a row to open the original CV or copy the name, email or phone.
- **Export Excel…** saves the table again (for example after switching blind mode).

### 4 · Letters & Report

![Letters and report](docs/screenshots/05_letters_report.png)

HR opens the Excel file, checks the yellow cells and fills **HR Decision** (Invite / Reject /
Hold). The page reads that file live and shows how many letters will be written; it warns if
no decision is filled in yet or if the file was exported in blind mode.

- **Generate letters** – one Word file per candidate from `templates/invite_template.docx`
  and `templates/reject_template.docx`. *Hold* gets no letter.
- **Generate report** – the monthly PowerPoint report (see [outputs](#outputs)).

---

## How the score is calculated

Every CV goes through the same five steps. The rule engine and the AI mode share steps 3–5,
so a score never depends on the mode.

### 1. Reading the CV

| Format | How |
| --- | --- |
| `.docx` | python-docx: paragraphs and table cells, in reading order |
| `.pdf` | pdfplumber: text layer of every page (a scan without text is reported as unreadable) |
| `.txt` | UTF-8, with a GBK/Latin-1 fallback for Chinese and older files |

The text is normalised: full-width characters, ligatures and odd spaces are unified, and wide
gaps between columns are kept as a column break, so a two-column header such as
`Marcus Tan        Data Analyst` is not read as one name.

### 2. Extracting the fields

| Field | Rule |
| --- | --- |
| Name | A labelled line (`Name:`, `Candidate:`, `姓名：`) or the first name-like line in the first 8 lines (2–5 words of letters, or a 2–4 character Chinese name; words like *Resume* or *Profile* are skipped). Trailing numbers and IDs, and a second column such as a job title, are removed. If nothing is found, the name is taken from the file name and flagged. |
| Email | Regular expression for `name@domain.tld`. |
| Phone | A labelled number (`Phone:`, `Mobile:`, `电话：`) first, then Singapore, China and international formats (`+65 9123 4567`, `138 1234 5678`, …). |
| Education level | The highest of PhD › Master › Bachelor › Diploma found anywhere in the CV (English and Chinese terms, e.g. `M.Sc`, `MBA`, `硕士`). |
| Years of experience | Date ranges in the experience section (`Jan 2020 – Present`, `03/2019 – 05/2021`, `2021.06 – 2023.06`, `2020年3月 至今`). Overlapping jobs are counted once. If there are no ranges, an explicit statement such as `5 years of experience` is used. |

### 3. Matching the skills

A skill counts as found when its name **or any of its synonyms** from the configuration
appears in the CV – case-insensitive, as a whole word (`SQL` does not match inside
`PostgreSQL` unless `postgresql` is listed as a synonym). Chinese terms match as plain text.

### 4. The three part scores (each 0–100)

**Skills** – the weighted share of the job's skills that were found:

```
skill_score = 100 × (sum of the weights of the skills found) / (sum of the weights of all skills)
```

**Experience** – years compared with the minimum the job asks for, capped at 100:

```
experience_score = min(years / min_years, 1) × 100
```

If no experience can be found the score is 0 and the CV is flagged. If `min_years` is 0,
everyone gets 100.

**Education** – compared with the minimum level:

| Candidate's level | Score |
| --- | --- |
| at or above the minimum | 100 |
| one level below (e.g. Diploma when Bachelor is required) | 50 |
| lower, or not found | 0 (not found is flagged) |

### 5. Total, status and ranking

The three weights in the configuration are normalised so they add up to 1, then:

```
total = skill_score × w_skills + experience_score × w_experience + education_score × w_education
```

| Status | Rule |
| --- | --- |
| **Shortlist** | total ≥ `shortlist_threshold` **and** no required skill is missing |
| **Reject** | total < `reject_threshold` |
| **Review** | everything else (including high scores with a required skill missing) |

Candidates are ranked by total score, then skill score, then file name, so the order is the
same on every run.

**Flags** (shown in yellow, never used to change the score): missing name, email or phone;
experience or education not found; a required skill missing; a possible duplicate
application (same email, or same name and phone); name taken from the file name. A CV where
the AI fell back to the rules shows `rule (AI fallback)` as its parse mode.

### Worked example

Sample job: Data Analyst, weights skills 50 % · experience 30 % · education 20 %, minimum
2 years and a Bachelor, shortlist ≥ 70, reject < 50. Skill weights: Python 3, SQL 3,
Excel 2, Tableau 2, Power BI 2, Statistics 2, Machine Learning 1, A/B Testing 1,
Communication 1 (total 17). Python and SQL are required.

A CV with Python, SQL, Excel and Tableau, 1.5 years of experience and a Master's degree:

| Part | Calculation | Score |
| --- | --- | --- |
| Skills | 100 × (3 + 3 + 2 + 2) / 17 | 58.8 |
| Experience | min(1.5 / 2, 1) × 100 | 75.0 |
| Education | Master ≥ Bachelor | 100.0 |
| **Total** | 58.8 × 0.5 + 75 × 0.3 + 100 × 0.2 | **71.9** |

71.9 ≥ 70 and both required skills are present → **Shortlist**. The same CV without SQL
scores 100 × 7/17 = 41.2 on skills and 63.1 in total → **Review**, flagged
*Missing required: SQL*.

The Results page shows this calculation for every candidate.

---

## AI mode (optional)

Switch it on in **Settings** (paste a DeepSeek API key and press *Test connection*), or set
the environment variable `DEEPSEEK_API_KEY`. The key is stored in
`~/.cvpilot/settings.json`, outside the project, so it is never committed.

What the AI does: it reads the CV text and returns the **same fields** as the rule parser
(name, email, phone, education, years, skills) plus a one-line comment. The score is still
calculated by the rules above.

- **Rule-first merge** – email, phone and years from date ranges always come from the exact
  rules; the AI fills gaps. Name and education come from the AI, with the rules as fallback.
- **Cache** – results are cached per CV text and job, so re-running after changing weights or
  thresholds is instant and free.
- **Retry and circuit breaker** – timeouts, rate limits and server errors are retried. After
  3 failures in a row, or a rejected key, the AI is paused and the remaining CVs use the rules.
- **Fallback** – any AI error for a CV → the rule result is used (parse mode
  `rule (AI fallback)`). A run never stops because of the AI.
- **No names in comments** – the prompt forbids names and contact details, and the comment is
  cleaned again before it is shown.

**JD matching (command line, AI only).** `core/jd_match.py` compares the jobs, internships
and projects in each CV with the requirements in a job description (met / partial / not
met, with evidence). Must-have requirements count 3, others 1; partial earns half.

```bash
python -m core.jd_match --cvs samples/jd_match_demo/cvs --jd samples/jd_match_demo/job_description.txt
```

## Blind mode, photos and privacy

- **Photos** – if a Word or PDF CV contains a headshot, the app finds it (the most photo-like
  embedded picture: roughly square or portrait, not tiny) and shows it in the table, the
  detail panel and the report. CVs without a photo show the candidate's initials; in the table
  the ring around the photo or initials has the status colour (green / amber / red).
- **Blind mode** (Results page or Settings) hides names, photos, email, phone and file names
  on screen, in the exported Excel and in the report. AI comments are rewritten to say
  "the candidate". Use it to reduce bias in the first screening round.

  ![Blind mode](docs/screenshots/04_blind.png)
- **Local first** – in rule mode nothing leaves the computer. In AI mode the CV text is sent
  to the DeepSeek API.

---

## Outputs

All files go to the output folder (Settings; default `~/CVPilot_output`).
Real examples made from the sample data are in [`examples/`](examples): the candidates Excel,
42 Word letters and the 7-slide report.

**Excel – `candidates_YYYYMMDD_HHMMSS.xlsx`**

- *Candidates* sheet: one row per candidate with ID, name, contact details, education,
  years, matched and missing skills, the three part scores, total, rank, status, flags, AI
  comment, parse mode and the **HR Decision** drop-down (Invite / Reject / Hold). Rows are
  coloured by status; missing information is yellow.
- *Summary* sheet: formula-driven KPIs (candidates per status, score averages) with a
  breakdown by role and month when the batch has several.

**Word letters – `letters_YYYYMMDD_HHMM/`**

One `.docx` per candidate. The decision is HR's choice when filled in, otherwise the system
status (Shortlist → invitation, Reject → rejection, Review → no letter). Templates use
placeholders HR can restyle in Word: `{{name}}`, `{{job_title}}`, `{{company}}`,
`{{contact}}`, `{{date}}`, `{{slot_start}}`, `{{slot_end}}`.

**PowerPoint report – `recruitment_report_YYYY_MM.pptx`** (7 slides, native editable charts)

| Slide | Content |
| --- | --- |
| 1 | Cover: month, roles, CVs screened, shortlisted, interviews to arrange |
| 2 | At a glance: KPI cards, hiring funnel (or month-over-month trend), status split |
| 3 | Scores: distribution by 10-point band coloured by outcome; comparison by role |
| 4 | Skills: share of candidates with each skill, strongest supply and biggest gap |
| 5 | Top candidates: cards with photo, score, key skills and decision |
| 6 | Interview list: HR decision first, then score |
| 7 | Data quality checks and next steps |

![Report – top candidates](docs/screenshots/06_report_top_candidates.png)

<details><summary>All seven slides</summary>

![All report slides](docs/screenshots/07_report_all_slides.jpg)

</details>

---

## The job configuration file

`job_config.xlsx` has two sheets. HR changes the job by editing this file – no code changes.

**Sheet `Job`** – columns `key | value | note`

| key | Meaning | Sample |
| --- | --- | --- |
| `job_title` | Shown in the app, letters and report | Data Analyst |
| `min_years` | Years of experience for a full experience score | 2 |
| `min_education` | `Diploma`, `Bachelor`, `Master` or `PhD` | Bachelor |
| `shortlist_threshold` | Minimum total for Shortlist (0–100) | 70 |
| `reject_threshold` | Totals below this are rejected | 50 |
| `weight_skills` | Weight of the skills score | 0.5 |
| `weight_experience` | Weight of the experience score | 0.3 |
| `weight_education` | Weight of the education score | 0.2 |

The three weights are normalised, so `5 / 3 / 2` works the same as `0.5 / 0.3 / 0.2`.
`reject_threshold` must be below `shortlist_threshold`.

**Sheet `Skills`** – columns `skill | weight | required | synonyms`

| skill | weight | required | synonyms |
| --- | --- | --- | --- |
| Python | 3 | yes | python3, pandas, numpy |
| SQL | 3 | yes | mysql, postgresql, t-sql, sql server |
| Excel | 2 | | spreadsheets, vlookup, pivot table |

`required` accepts `yes`, `y`, `true`, `1` or `required`. Synonyms are comma-separated.

## Test data

[`test_data/`](test_data) holds the sample used on the first start and in the tests:

- `resumes/` – 60 CVs (Word, PDF and text, varied layouts, English and Chinese) plus 2 broken
  files that show the error handling
- `job_config.xlsx` – the sample Data Analyst job
- `job_description.docx` – the matching job description
- `ground_truth.xlsx` – the correct answer for every CV; when it sits next to the CV folder,
  the Screening page shows the accuracy (name, email, phone, education, experience, skills)

The CVs are fictional. The three headshots in `assets/test_photos/` are AI-generated. To
create a new set:

```bash
python tools/generate_test_data.py                 # 60 CVs into test_data/
python tools/generate_test_data.py --n 120 --out my_test --seed 7
```

## Project structure

| Path | Purpose |
| --- | --- |
| `app.py` | Starts the app |
| `core/schema.py` | The candidate columns – the shared data contract |
| `core/config.py` | Reads and validates `job_config.xlsx` |
| `core/parser.py` | Text extraction and field extraction (rule engine) |
| `core/scorer.py` | Part scores, total, status, ranking |
| `core/engine.py` | Runs a folder: parse → (AI) → score → rank, duplicates, roles |
| `core/ai_engine.py` | Optional DeepSeek layer: cache, retry, circuit breaker, fallback |
| `core/privacy.py` | Removes names from AI text for blind mode |
| `core/photos.py` | Finds the headshot inside Word and PDF CVs |
| `core/jd_match.py` | Optional AI experience-to-JD matching (command line) |
| `core/excel_out.py` | Excel candidate table and summary |
| `core/letters.py` | Word letters from `templates/` |
| `core/report.py` | PowerPoint monthly report |
| `core/watcher.py` | Folder watching |
| `core/settings.py` | Settings in `~/.cvpilot/settings.json` |
| `core/data_gen.py` | Test data and the configuration template |
| `gui/base.py`, `gui/theme.py`, `gui/widgets.py`, `gui/fonts.py` | App shell, design system, components, bundled font |
| `gui/panel_*.py` | One file per page |
| `tools/generate_test_data.py` | Builds `test_data/` |
| `test_data/` | Sample input: 60 CVs + 2 broken files, job config, job description, ground truth |
| `examples/` | Sample output made from `test_data/`: Excel, letters, report |
| `tests/` | Unit tests and a GUI smoke test |
| `docs/` | Developer notes and screenshots |

`core/` holds no interface code and `gui/` holds no business logic, so every core function
can be tested without the window. Each page can be opened on its own, e.g.
`python -m gui.panel_results`.

## Tests

```bash
python -m pytest -q tests                                   # 33 tests
CVPILOT_GUI_TEST=1 python -m pytest tests/test_gui_smoke.py # opens the window, runs the whole workflow
```

The tests cover parsing edge cases (names with numbers, labels and two-column layouts; date
formats; Chinese CVs), scoring, ranking, AI fallback without a key or network, blind-mode
redaction, sub-folders and roles, photos, Excel, letters and the report.

## Limitations

- Scanned PDFs without a text layer cannot be read (no OCR); they are listed as unreadable.
- Skill matching is keyword-based: a CV that only *lists* a skill gets the same credit as one
  that shows real use. The optional JD matching looks at the experience itself.
- Experience is counted from date ranges; part-time and full-time work count the same.
- Photos are found from embedded pictures only; a photo inside a drawing or a background is
  not detected.

---

The interface uses the [Nunito](https://fonts.google.com/specimen/Nunito) font (SIL Open
Font License, see `fonts/OFL.txt`), loaded by the app itself – nothing to install.
