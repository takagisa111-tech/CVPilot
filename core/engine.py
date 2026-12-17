"""Screening engine - the single entry point the GUI calls.

Owner: C.
    df, failed = run_engine(folder, config, use_ai=False, on_progress=None)

df     : pandas DataFrame with exactly schema.CANDIDATE_COLUMNS, ranked
failed : list of {"file": name, "error": reason} for files that could not be read

use_ai=True adds the DeepSeek layer; any AI error falls back to the rule result
for that file (parse_mode = "rule (AI fallback)"), so the output is always complete.
"""

import os
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime
from pathlib import Path

import pandas as pd

from . import ai_engine
from .config import JobConfig, load_job_config
from .parser import ParseError, extract_fields, extract_text, match_skills, name_from_filename
from .privacy import redact_name
from .schema import SUPPORTED_EXTENSIONS, conform, empty_candidates
from .scorer import rank_candidates, score_candidate


def list_cv_files(folder, max_depth=2) -> list:
    """CV files in folder and its sub-folders (one sub-folder per job, up to max_depth levels).
    Hidden folders and Office lock files (~$...) are skipped."""
    folder = Path(folder)
    if not folder.is_dir():
        return []
    found = []
    for root, dirs, files in os.walk(folder):
        depth = len(Path(root).relative_to(folder).parts)
        dirs[:] = sorted(d for d in dirs if not d.startswith((".", "_", "~")) and depth < max_depth)
        for f in files:
            p = Path(root) / f
            if p.suffix.lower() in SUPPORTED_EXTENSIONS and not f.startswith(("~$", ".")):
                found.append(p)
    return sorted(found, key=lambda p: p.relative_to(folder).as_posix().lower())


def _relative_name(path: Path, root) -> str:
    """File name as shown in the table: 'CV.docx', or 'Data Analyst/CV.docx' for sub-folders."""
    try:
        return path.relative_to(root).as_posix() if root else path.name
    except ValueError:
        return path.name


def file_context(path: Path, root, cfg) -> dict:
    """Role (sub-folder name, else the configured job title) and intake month from the file date."""
    rel = Path(_relative_name(path, root))
    stamp = datetime.fromtimestamp(path.stat().st_mtime)
    return {
        "role": rel.parts[0] if len(rel.parts) > 1 else cfg.job_title,
        "batch_month": stamp.strftime("%Y-%m"),
        "file_date": stamp.strftime("%Y-%m-%d"),
    }


def _merge_fields(rule: dict, ai: dict) -> dict:
    """Combine rule and AI results field by field.

    Pattern fields (email, phone, years from date ranges) are exact with regex,
    so the rule value wins and AI only fills gaps.
    Meaning fields (name, education) are where AI reads better, so AI wins
    and the rule value is the fallback.
    """
    merged = dict(rule)
    for key in ("name", "education"):
        if ai.get(key):
            merged[key] = ai[key]
    if ai.get("education_level") and ai["education_level"] != "Unknown":
        merged["education_level"] = ai["education_level"]
    for key in ("email", "phone"):
        if not merged.get(key) and ai.get(key):
            merged[key] = ai[key]
    if merged.get("years_experience") is None and ai.get("years_experience") is not None:
        merged["years_experience"] = ai["years_experience"]
    return merged


def flag_duplicates(df: pd.DataFrame) -> pd.DataFrame:
    """Flag candidates who applied more than once (same email, or same name + phone)."""
    if df.empty:
        return df
    df = df.copy()
    email = df["email"].fillna("").str.strip().str.lower()
    name_phone = (df["name"].fillna("").str.strip().str.lower() + "|"
                  + df["phone"].fillna("").str.replace(r"\D", "", regex=True).str[-8:])
    keys = pd.Series([e if e else (nphone if not nphone.startswith("|") and not nphone.endswith("|") else "")
                      for e, nphone in zip(email, name_phone)], index=df.index)
    for key, idx in df.groupby(keys).groups.items():
        if not key or len(idx) < 2:
            continue
        for i in idx:
            others = ", ".join(sorted(df.loc[j, "candidate_id"] for j in idx if j != i))
            note = f"Possible duplicate of {others}"
            df.loc[i, "flags"] = "; ".join(x for x in (df.loc[i, "flags"], note) if x)
    return df


def process_file(path: Path, cfg: JobConfig, use_ai=False, ai_settings=None, root=None) -> dict:
    """Parse and score one CV. Raises ParseError if the file is unreadable."""
    text = extract_text(path)
    fields = extract_fields(text)
    skills = match_skills(text, cfg)
    mode, comment = "rule", ""

    if use_ai:
        try:
            ai = ai_engine.ai_extract(text, cfg, ai_settings)
            fields = _merge_fields(fields, ai)
            skills = sorted(set(skills) | set(ai["skills"]))
            comment, mode = ai["comment"], "ai"
        except ai_engine.AIError:
            mode = "rule (AI fallback)"  # reason is in ai_engine.stats / the activity log

    notes = []
    if not fields["name"]:
        guess = name_from_filename(path.name)
        if guess:
            fields["name"] = guess
            notes.append("Name from file name")
    if comment:  # AI text never carries the real name (blind review)
        comment = redact_name(comment, fields["name"])

    row = {
        "file_name": _relative_name(path, root),
        "name": fields["name"],
        "email": fields["email"],
        "phone": fields["phone"],
        "education": fields["education"],
        "ai_comment": comment,
        "parse_mode": mode,
        "hr_decision": "",
    }
    row.update(score_candidate(fields, skills, cfg))
    if notes:
        row["flags"] = "; ".join(x for x in [row["flags"]] + notes if x)
    row.update(file_context(path, root, cfg))
    return row


def run_engine(folder, config, use_ai=False, on_progress=None, ai_settings=None,
               files=None, should_stop=None):
    """Screen every CV in folder (or only `files`). See module docstring.

    on_progress(done, total, file_name) is called after each file
    (from a worker thread - the GUI must hand it to the UI thread).
    should_stop() -> True cancels the run; finished files are still returned.
    """
    cfg = config if isinstance(config, JobConfig) else load_job_config(config)
    paths = [Path(p) for p in files] if files is not None else list_cv_files(folder)
    if use_ai:
        ai_engine.reset_run_state()
    total = len(paths)
    rows, failed = [], []
    root = Path(folder) if folder else None
    ids = {_relative_name(p, root): f"C{i:03d}"
           for i, p in enumerate(sorted(paths, key=lambda p: _relative_name(p, root).lower()), start=1)}

    def handle(path):
        try:
            row = process_file(path, cfg, use_ai, ai_settings, root=root)
            row["candidate_id"] = ids[_relative_name(path, root)]
            return row, None
        except ParseError as exc:
            return None, {"file": _relative_name(path, root), "error": str(exc)}
        except Exception as exc:  # never let one CV stop the batch
            return None, {"file": _relative_name(path, root), "error": f"{type(exc).__name__}: {exc}"}

    done = 0
    workers = int((ai_settings or {}).get("workers", 4)) if use_ai else 1
    if workers > 1:
        with ThreadPoolExecutor(max_workers=workers) as pool:
            futures = {pool.submit(handle, p): p for p in paths}
            for fut in as_completed(futures):
                row, err = fut.result()
                rows.append(row) if row else failed.append(err)
                done += 1
                if on_progress:
                    on_progress(done, total, futures[fut].name)
                if should_stop and should_stop():
                    for f in futures:
                        f.cancel()
                    break
    else:
        for path in paths:
            if should_stop and should_stop():
                break
            row, err = handle(path)
            rows.append(row) if row else failed.append(err)
            done += 1
            if on_progress:
                on_progress(done, total, path.name)

    if use_ai:
        ai_engine.save_cache()
    df = pd.DataFrame(rows) if rows else empty_candidates()
    if files is None:  # incremental runs are checked after merging (merge_results)
        df = flag_duplicates(df)
    return rank_candidates(df), failed


def merge_results(old: pd.DataFrame, new: pd.DataFrame) -> pd.DataFrame:
    """Add newly screened CVs to an existing result (used by the folder watcher).
    A re-screened file replaces its old row; new files get new candidate IDs."""
    if old is None or old.empty:
        return new
    if new.empty:
        return old
    new = new.copy()
    keep_old = old[~old["file_name"].isin(new["file_name"])]
    old_ids = dict(zip(old["file_name"], old["candidate_id"]))
    next_id = 1 + max((int(str(c)[1:]) for c in old["candidate_id"] if str(c)[1:].isdigit()), default=0)
    new_ids = []
    for fname in new["file_name"]:
        if fname in old_ids:
            new_ids.append(old_ids[fname])
        else:
            new_ids.append(f"C{next_id:03d}")
            next_id += 1
    new["candidate_id"] = new_ids
    merged = pd.concat([keep_old, new], ignore_index=True)
    merged["flags"] = merged["flags"].fillna("").str.replace(r";?\s*Possible duplicate of [C0-9, ]+", "", regex=True)
    merged["flags"] = merged["flags"].str.strip("; ")
    return rank_candidates(conform(flag_duplicates(merged)))
