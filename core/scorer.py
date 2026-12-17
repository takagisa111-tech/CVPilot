"""Weighted scoring and ranking. Same rules for rule mode and AI mode.

Owner: C.
total = skills * w_skills + experience * w_exp + education * w_edu  (0-100)
Status:  >= shortlist_threshold and no required skill missing -> Shortlist
         <  reject_threshold                                   -> Reject
         otherwise                                             -> Review
"""

import pandas as pd

from .parser import edu_rank
from .schema import STATUS_REJECT, STATUS_REVIEW, STATUS_SHORTLIST, conform


def score_candidate(fields: dict, matched: list, cfg) -> dict:
    matched_set = set(matched)
    total_w = sum(s.weight for s in cfg.skills) or 1
    skill_score = 100 * sum(s.weight for s in cfg.skills if s.name in matched_set) / total_w
    missing = [s.name for s in cfg.skills if s.name not in matched_set]
    missing_required = [s.name for s in cfg.skills if s.required and s.name not in matched_set]

    flags = []
    years = fields.get("years_experience")
    if years is None or years == "":
        exp_score, years = 0.0, None
        flags.append("Experience not found")
    elif cfg.min_years <= 0:
        exp_score = 100.0
    else:
        exp_score = min(float(years) / cfg.min_years, 1.0) * 100

    level = fields.get("education_level") or "Unknown"
    need, have = edu_rank(cfg.min_education), edu_rank(level)
    if have < 0:
        edu_score = 0.0
        flags.append("Education not found")
    elif have >= need:
        edu_score = 100.0
    elif have == need - 1:
        edu_score = 50.0
    else:
        edu_score = 0.0

    for key, label in (("name", "Missing name"), ("email", "Missing email"), ("phone", "Missing phone")):
        if not fields.get(key):
            flags.append(label)
    if missing_required:
        flags.append("Missing required: " + ", ".join(missing_required))

    total = (
        skill_score * cfg.weight_skills
        + exp_score * cfg.weight_experience
        + edu_score * cfg.weight_education
    )
    if total < cfg.reject_threshold:
        status = STATUS_REJECT
    elif total >= cfg.shortlist_threshold and not missing_required:
        status = STATUS_SHORTLIST
    else:
        status = STATUS_REVIEW

    return {
        "years_experience": years,
        "education_level": level,
        "matched_skills": "; ".join(s for s in cfg.skill_names if s in matched_set),
        "missing_skills": "; ".join(missing),
        "skill_score": round(skill_score, 1),
        "experience_score": round(exp_score, 1),
        "education_score": round(edu_score, 1),
        "total_score": round(total, 1),
        "status": status,
        "flags": "; ".join(flags),
    }


def rank_candidates(df: pd.DataFrame) -> pd.DataFrame:
    """Sort by score, assign rank and candidate_id. Returns contract columns."""
    if df.empty:
        return conform(df)
    # file name breaks ties, so the ranking is the same whatever order the CVs were processed in
    keys = ["total_score", "skill_score"] + (["file_name"] if "file_name" in df.columns else [])
    df = df.sort_values(keys, ascending=[False, False, True][:len(keys)], kind="stable").reset_index(drop=True)
    df["rank"] = range(1, len(df) + 1)
    if "candidate_id" not in df.columns or df["candidate_id"].isna().any() or (df["candidate_id"] == "").any():
        df["candidate_id"] = [f"C{i:03d}" for i in range(1, len(df) + 1)]
    return conform(df)
