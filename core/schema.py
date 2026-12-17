"""Shared data contract for CVPilot.

Owner: C. Every module reads candidate data through these column names.
Do NOT rename or remove a column without telling the whole team:
the Excel writer (D), the letter generator (B) and the GUI all depend on it.
The rule engine and the AI engine must produce exactly these columns.
"""

import pandas as pd

CANDIDATE_COLUMNS = [
    "candidate_id",      # C001, C002 ...
    "file_name",         # original CV file name
    "name",
    "email",
    "phone",
    "education",         # education line found in the CV
    "education_level",   # one of EDU_LEVELS keys
    "years_experience",  # float, years
    "matched_skills",    # "Python; SQL; Tableau"
    "missing_skills",    # required/listed skills not found
    "skill_score",       # 0-100
    "experience_score",  # 0-100
    "education_score",   # 0-100
    "total_score",       # 0-100, weighted
    "rank",              # 1 = best
    "status",            # Shortlist / Review / Reject (system suggestion)
    "flags",             # "Missing email; Missing phone" -> highlighted yellow
    "ai_comment",        # filled only in AI mode
    "parse_mode",        # "rule", "ai", or "rule (AI fallback)"
    "hr_decision",       # filled by HR in Excel: Invite / Reject / Hold
]

# Optional columns the engine adds after the 20 contract columns. Modules that only
# know the contract simply ignore them (D's Excel/report read them for grouping).
OPTIONAL_COLUMNS = [
    "role",          # job the CV was sent for: its sub-folder name, else the job title in job_config
    "batch_month",   # YYYY-MM, from the file's modified date (groups CVs by intake month)
    "file_date",     # YYYY-MM-DD, same source
]

STATUS_SHORTLIST = "Shortlist"
STATUS_REVIEW = "Review"
STATUS_REJECT = "Reject"
STATUSES = [STATUS_SHORTLIST, STATUS_REVIEW, STATUS_REJECT]

HR_DECISIONS = ["Invite", "Reject", "Hold"]

# Ordered education levels; the number is used for comparison.
EDU_LEVELS = {"Unknown": -1, "None": 0, "Diploma": 1, "Bachelor": 2, "Master": 3, "PhD": 4}

# flags that mean "information missing from the CV" (vs. "Missing required: skill")
DATA_FLAG_PATTERN = r"Missing (?:name|email|phone)|not found"

SUPPORTED_EXTENSIONS = (".docx", ".pdf", ".txt")


def empty_candidates() -> pd.DataFrame:
    return pd.DataFrame(columns=CANDIDATE_COLUMNS)


def conform(df: pd.DataFrame) -> pd.DataFrame:
    """Return df with the contract columns in order, plus any optional columns present."""
    for col in CANDIDATE_COLUMNS:
        if col not in df.columns:
            df[col] = ""
    return df[CANDIDATE_COLUMNS + [c for c in OPTIONAL_COLUMNS if c in df.columns]]
