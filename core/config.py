"""Job configuration loader.

Owner: C (reader). The template itself is created by A (core/data_gen.py).

job_config.xlsx has two sheets:
  Job    : key | value | note
  Skills : skill | weight | required | synonyms
HR changes the job by editing this file - no code change needed.
"""

from dataclasses import dataclass, field
from pathlib import Path

import pandas as pd

from .schema import EDU_LEVELS


class ConfigError(Exception):
    """Raised when job_config.xlsx is missing or invalid."""


@dataclass
class Skill:
    name: str
    weight: float = 1.0
    required: bool = False
    synonyms: list = field(default_factory=list)

    @property
    def terms(self):
        """All strings that count as this skill."""
        return [self.name] + [s for s in self.synonyms if s]


@dataclass
class JobConfig:
    job_title: str = "Data Analyst"
    min_years: float = 2.0
    min_education: str = "Bachelor"
    shortlist_threshold: float = 70.0
    reject_threshold: float = 50.0
    weight_skills: float = 0.5
    weight_experience: float = 0.3
    weight_education: float = 0.2
    skills: list = field(default_factory=list)
    source_path: str = ""

    @property
    def skill_names(self):
        return [s.name for s in self.skills]


JOB_KEYS = {
    "job_title": str,
    "min_years": float,
    "min_education": str,
    "shortlist_threshold": float,
    "reject_threshold": float,
    "weight_skills": float,
    "weight_experience": float,
    "weight_education": float,
}


def _to_bool(value) -> bool:
    return str(value).strip().lower() in {"y", "yes", "true", "1", "required"}


def load_job_config(path) -> JobConfig:
    path = Path(path)
    if not path.exists():
        raise ConfigError(f"Config file not found: {path}")
    try:
        sheets = pd.read_excel(path, sheet_name=None, dtype=str)
    except PermissionError as exc:
        raise ConfigError("The config file is locked – close it in Excel and try again.") from exc
    except Exception as exc:
        raise ConfigError(f"Cannot read {path.name}: {exc}") from exc
    by_name = {str(k).strip().lower(): v for k, v in sheets.items()}  # sheet names are case-insensitive
    if "job" not in by_name or "skills" not in by_name:
        raise ConfigError("job_config.xlsx needs two sheets named 'Job' and 'Skills'.")
    job_df, skills_df = by_name["job"], by_name["skills"]

    cfg = JobConfig(source_path=str(path))
    job_df.columns = [str(c).strip().lower() for c in job_df.columns]
    if not {"key", "value"} <= set(job_df.columns):
        raise ConfigError("Sheet 'Job' needs columns 'key' and 'value'.")
    for _, row in job_df.iterrows():
        key = str(row["key"]).strip()
        if key in JOB_KEYS and pd.notna(row["value"]) and str(row["value"]).strip():
            try:
                setattr(cfg, key, JOB_KEYS[key](str(row["value"]).strip()))
            except ValueError as exc:
                raise ConfigError(f"Invalid value for '{key}': {row['value']}") from exc

    if cfg.min_education not in EDU_LEVELS:
        raise ConfigError(
            f"min_education must be one of {', '.join(k for k in EDU_LEVELS if k != 'Unknown')}"
        )
    if not (0 <= cfg.reject_threshold <= 100 and 0 <= cfg.shortlist_threshold <= 100):
        raise ConfigError("Thresholds must be between 0 and 100.")
    if cfg.min_years < 0:
        raise ConfigError("min_years cannot be negative.")
    if cfg.reject_threshold > cfg.shortlist_threshold:
        raise ConfigError("reject_threshold must be lower than shortlist_threshold.")

    total_w = cfg.weight_skills + cfg.weight_experience + cfg.weight_education
    if min(cfg.weight_skills, cfg.weight_experience, cfg.weight_education) < 0 or total_w <= 0:
        raise ConfigError("Score weights must add up to more than 0.")
    # normalise so weights always sum to 1
    cfg.weight_skills /= total_w
    cfg.weight_experience /= total_w
    cfg.weight_education /= total_w

    skills_df.columns = [str(c).strip().lower() for c in skills_df.columns]
    if "skill" not in skills_df.columns:
        raise ConfigError("Sheet 'Skills' needs a 'skill' column.")
    for _, row in skills_df.iterrows():
        name = str(row.get("skill", "") or "").strip()
        if not name or name.lower() == "nan":
            continue
        weight = row.get("weight", 1)
        try:
            weight = float(weight) if pd.notna(weight) and str(weight).strip() else 1.0
        except ValueError as exc:
            raise ConfigError(f"Invalid weight for skill '{name}'") from exc
        syn_raw = row.get("synonyms", "")
        synonyms = [] if pd.isna(syn_raw) else [s.strip() for s in str(syn_raw).split(",") if s.strip()]
        if weight < 0:
            raise ConfigError(f"Weight for skill '{name}' cannot be negative.")
        if name.lower() in {s.name.lower() for s in cfg.skills}:
            continue  # duplicate row: keep the first
        cfg.skills.append(Skill(name, weight, _to_bool(row.get("required", "")), synonyms))

    if not cfg.skills:
        raise ConfigError("Sheet 'Skills' has no skills.")
    return cfg
