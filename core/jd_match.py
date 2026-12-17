"""AI experience-to-JD matching (optional, AI only).

Owner: C.

What the rule engine cannot do: tell "used SQL in a class project" from "two years building
SQL pipelines", or judge whether an internship or a project is relevant to this job.
This module asks the AI to read the experience sections; the score itself is computed
in code from the AI's evidence, so it is stable and explainable.

Steps
  1. parse_jd(jd_text)            JD -> numbered requirements (must-have / nice-to-have / duty)
                                   (one AI call per JD, cached)
  2. analyze_cv(cv_text, reqs)    CV -> every job / internship / project with dates, relevance
                                   and the requirements it evidences, plus a verdict per
                                   requirement: met / partial / not_met with evidence
  3. score_analysis(...)          code computes the fit score:
                                   sum(weight x credit) / sum(weight) x 100
                                   weight: must-have 3, nice-to-have 1, duty 1
                                   credit: met 1, partial 0.5, not_met 0
                                   (ties broken by relevant months of work)

Dates: code computes every duration and writes "[= N months]" into the text sent to
the AI, because LLMs are unreliable at date arithmetic.

Python use
    from core.jd_match import load_jd, match_folder, write_jd_report
    summary, reqs, exps, failed = match_folder(cv_folder, load_jd(jd_path), ai_settings)
    write_jd_report(summary, reqs, exps, "jd_match.xlsx")

Command line
    python -m core.jd_match --cvs <cv folder> --jd <job description file> [--out jd_match.xlsx]
    (API key from Settings or DEEPSEEK_API_KEY)

The candidate schema (schema.py) is NOT changed. attach_jd_fit() adds the score to a
candidates table as extra columns when someone wants it.
"""

import re
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import date
from pathlib import Path

import pandas as pd

from . import ai_engine
from .engine import list_cv_files
from .parser import RANGE_RE, ParseError, _month, extract_fields, extract_text, name_from_filename
from .privacy import redact_name

MAX_REQUIREMENTS = 14
WEIGHTS = {"must": 3.0, "nice": 1.0, "duty": 1.0}
CREDIT = {"met": 1.0, "partial": 0.5, "not_met": 0.0}
RELEVANCE_SHARE = {"high": 1.0, "medium": 0.5, "low": 0.0}
EXPERIENCE_TYPES = {"job", "internship", "project", "research", "other"}

SUMMARY_COLUMNS = ["file_name", "name", "jd_fit_score", "fit_level", "must_have_met", "requirements_met",
                   "relevant_months", "jobs", "internships", "projects", "strengths", "gaps", "summary",
                   "analysis_mode"]
REQ_COLUMNS = ["file_name", "name", "req_id", "req_type", "requirement", "verdict", "evidence"]
EXP_COLUMNS = ["file_name", "name", "type", "title", "organization", "start", "end", "months",
               "relevance", "matched_requirements", "evidence"]


# ---------------------------------------------------------------- JD
def load_jd(path) -> str:
    """Read a job description from .docx / .pdf / .txt."""
    return extract_text(path)


def parse_jd(jd_text: str, ai_settings) -> list:
    """Return [{"id": "R1", "type": "must"|"nice"|"duty", "text": "..."}]. Raises AIError."""
    messages = [
        {"role": "system", "content": "You turn job descriptions into short, checkable requirements. "
                                      "Answer with one JSON object."},
        {"role": "user", "content": f"""Split this job description into at most {MAX_REQUIREMENTS} requirements.
Each requirement must be one short, checkable phrase (max 12 words) about the candidate.
type is "must" (stated as required), "nice" (preferred / a plus) or "duty" (a main task of the role;
the candidate should have done something similar). Merge duplicates. Keep the original meaning.

Return: {{"title": "job title", "requirements": [{{"type": "must", "text": "..."}}]}}

Job description:
\"\"\"
{jd_text[:8000]}
\"\"\""""},
    ]
    data = ai_engine.call_json(messages, ai_settings, cache_parts=["jd", jd_text[:8000]], max_tokens=900)
    reqs = []
    for item in data.get("requirements") or []:
        if not isinstance(item, dict):
            continue
        text = str(item.get("text") or "").strip()
        rtype = str(item.get("type") or "").strip().lower()
        if text and rtype in WEIGHTS:
            reqs.append({"id": f"R{len(reqs) + 1}", "type": rtype, "text": text[:120]})
        if len(reqs) >= MAX_REQUIREMENTS:
            break
    if not reqs:
        raise ai_engine.AIError("Could not read any requirements from the job description.")
    return reqs


# ---------------------------------------------------------------- CV
def annotate_durations(cv_text: str) -> str:
    """Append '[= N months]' after every date range, computed by code.
    LLMs are unreliable at date arithmetic; the AI is told to use these numbers."""
    today = date.today()
    now = today.year * 12 + today.month - 1
    out = []
    for line in cv_text.splitlines():
        notes = []
        for m in RANGE_RE.finditer(line):
            start = int(m.group("yr1")) * 12 + _month(m, 1) - 1
            end = now if m.group("present") else int(m.group("yr2")) * 12 + _month(m, 2) - 1
            if 0 < end - start < 600:
                notes.append(f"[= {end - start} months]")
        out.append(line + ("  " + " ".join(notes) if notes else ""))
    return "\n".join(out)


def _cv_messages(cv_text: str, reqs: list) -> list:
    req_lines = "\n".join(f"{r['id']} [{r['type']}] {r['text']}" for r in reqs)
    today = date.today().strftime("%Y-%m")
    return [
        {"role": "system", "content": (
            "You are a careful recruiter. You read CVs (English or Chinese) and match them to job "
            "requirements. Only use evidence written in the CV. Write all output text in English. "
            "Refer to the person only as 'the candidate'; never write their name or contact details. "
            "Answer with one JSON object.")},
        {"role": "user", "content": f"""Today is {today}.

Requirements:
{req_lines}

Tasks:
1. List every job, internship, project and research item in the CV.
   Do NOT list degrees or courses as experiences. Put certificates, self-study and course
   projects under "project".
2. For each requirement, decide "met", "partial" or "not_met":
   met     = clear evidence of doing it in a job, internship or substantial project
             (for degree requirements: the stated degree satisfies it)
   partial = some real evidence, but weaker: coursework, self-study, a small project,
             or shorter than a required duration
   not_met = no evidence. A skill that is ONLY listed (skills section, summary) without
             any described use is not_met.
3. Durations: date ranges are followed by "[= N months]", computed by the system.
   Use these numbers; never compute durations yourself.

Return JSON:
{{
 "experiences": [{{
    "type": "job" | "internship" | "project" | "research" | "other",
    "title": "role or project name",
    "organization": "company / school / client, or \\"\\"",
    "start": "YYYY-MM" or "",
    "end": "YYYY-MM", "present" or "",
    "relevance": "high" | "medium" | "low",   (relevance of this item to the requirements)
    "matched": ["R1", "R3"],
    "evidence": "what the candidate did, max 25 words"
 }}],
 "requirements": [{{"id": "R1", "verdict": "met" | "partial" | "not_met", "evidence": "max 20 words, or \\"\\""}}],
 "strengths": ["max 3 short phrases"],
 "gaps": ["max 3 short phrases"],
 "summary": "one sentence on fit, max 30 words"
}}

CV:
\"\"\"
{cv_text[:ai_engine.MAX_CV_CHARS]}
\"\"\""""},
    ]


def analyze_cv(cv_text: str, reqs: list, ai_settings) -> dict:
    """Raw AI analysis of one CV, validated. Raises AIError."""
    cv_text = annotate_durations(cv_text)
    parts = ["cv-jd-v3", [(r["id"], r["type"], r["text"]) for r in reqs], cv_text[:ai_engine.MAX_CV_CHARS],
             date.today().strftime("%Y-%m")]
    data = ai_engine.call_json(_cv_messages(cv_text, reqs), ai_settings, cache_parts=parts, max_tokens=1800)
    return _clean_analysis(data, reqs)


def _ym(value):
    """'2021-06' / '2021/6' / '2021' / 'present' -> (year, month) or None."""
    v = str(value or "").strip().lower()
    if v in {"present", "now", "current", "至今"}:
        t = date.today()
        return t.year, t.month
    m = re.match(r"^((?:19|20)\d{2})(?:\D+(\d{1,2}))?", v)
    if not m:
        return None
    month = int(m.group(2)) if m.group(2) and 1 <= int(m.group(2)) <= 12 else 1
    return int(m.group(1)), month


def _months(start, end):
    s, e = _ym(start), _ym(end)
    if not s or not e:
        return None
    n = (e[0] - s[0]) * 12 + (e[1] - s[1])
    return n if 0 < n < 600 else None


def _clean_analysis(data, reqs) -> dict:
    """Validate the AI answer so a bad reply can never break the tables."""
    ids = {r["id"] for r in reqs}

    def short(x, n):
        return str(x or "").strip()[:n]

    exps = []
    for item in data.get("experiences") or []:
        if not isinstance(item, dict):
            continue
        etype = short(item.get("type"), 20).lower()
        rel = short(item.get("relevance"), 10).lower()
        matched = [str(m).strip().upper() for m in item.get("matched") or [] if str(m).strip().upper() in ids]
        exps.append({
            "type": etype if etype in EXPERIENCE_TYPES else "other",
            "title": short(item.get("title"), 80),
            "organization": short(item.get("organization"), 80),
            "start": short(item.get("start"), 10),
            "end": short(item.get("end"), 10),
            "months": _months(item.get("start"), item.get("end")),
            "relevance": rel if rel in RELEVANCE_SHARE else "low",
            "matched_requirements": ", ".join(sorted(set(matched), key=lambda r: int(r[1:]))),
            "evidence": short(item.get("evidence"), 200),
        })

    verdicts = {}
    for item in data.get("requirements") or []:
        if isinstance(item, dict) and str(item.get("id", "")).strip().upper() in ids:
            v = short(item.get("verdict"), 10).lower().replace(" ", "_")
            verdicts[str(item["id"]).strip().upper()] = {
                "verdict": v if v in CREDIT else "not_met",
                "evidence": short(item.get("evidence"), 160),
            }
    for r in reqs:  # anything the AI skipped counts as not met
        verdicts.setdefault(r["id"], {"verdict": "not_met", "evidence": ""})

    def phrases(key):
        raw = data.get(key) or []
        if isinstance(raw, str):
            raw = [raw]
        return [short(x, 80) for x in raw if str(x).strip()][:3]

    return {"experiences": exps, "verdicts": verdicts, "strengths": phrases("strengths"),
            "gaps": phrases("gaps"), "summary": short(data.get("summary"), 240)}


# ---------------------------------------------------------------- scoring (no AI)
def score_analysis(analysis: dict, reqs: list) -> dict:
    total_w = sum(WEIGHTS[r["type"]] for r in reqs) or 1
    got = sum(WEIGHTS[r["type"]] * CREDIT[analysis["verdicts"][r["id"]]["verdict"]] for r in reqs)
    score = round(100 * got / total_w, 1)
    musts = [r for r in reqs if r["type"] == "must"]
    must_met = sum(1 for r in musts if analysis["verdicts"][r["id"]]["verdict"] == "met")
    all_met = sum(1 for r in reqs if analysis["verdicts"][r["id"]]["verdict"] == "met")
    any_must_missing = any(analysis["verdicts"][r["id"]]["verdict"] == "not_met" for r in musts)

    if score >= 75 and not any_must_missing:
        level = "Strong"
    elif score >= 50:
        level = "Moderate"
    else:
        level = "Weak"

    exps = analysis["experiences"]
    relevant = sum((e["months"] or 0) * RELEVANCE_SHARE[e["relevance"]] for e in exps
                   if e["type"] in ("job", "internship"))  # degrees, courses and projects are not work time
    count = lambda t: sum(1 for e in exps if e["type"] == t)  # noqa: E731
    return {
        "jd_fit_score": score,
        "fit_level": level,
        "must_have_met": f"{must_met}/{len(musts)}",
        "requirements_met": f"{all_met}/{len(reqs)}",
        "relevant_months": int(round(relevant)),
        "jobs": count("job"),
        "internships": count("internship"),
        "projects": count("project") + count("research"),
    }


# ---------------------------------------------------------------- batch
def match_folder(cv_folder, jd_text, ai_settings, files=None, on_progress=None, should_stop=None):
    """Analyse every CV in cv_folder against the JD.

    Returns (summary_df, requirements_df, experiences_df, failed).
    Raises AIError only if the JD itself cannot be analysed (e.g. no key / no network);
    a failing CV gets analysis_mode "unavailable" and the batch continues.
    """
    ai_engine.reset_run_state()
    reqs = parse_jd(jd_text, ai_settings)
    paths = [Path(p) for p in files] if files is not None else list_cv_files(cv_folder)
    summaries, req_rows, exp_rows, failed = [], [], [], []

    def handle(path):
        text = extract_text(path)
        name = extract_fields(text)["name"]
        try:
            analysis = analyze_cv(text, reqs, ai_settings)
        except ai_engine.AIError as exc:
            return path, name, None, str(exc)
        if not name:
            name = name_from_filename(path.name)
        # AI text never carries the real name (blind review)
        analysis["summary"] = redact_name(analysis["summary"], name)
        analysis["strengths"] = [redact_name(x, name) for x in analysis["strengths"]]
        analysis["gaps"] = [redact_name(x, name) for x in analysis["gaps"]]
        for v in analysis["verdicts"].values():
            v["evidence"] = redact_name(v["evidence"], name)
        for e in analysis["experiences"]:
            e["evidence"] = redact_name(e["evidence"], name)
        return path, name, analysis, None

    workers = max(1, int((ai_settings or {}).get("workers", 4)))
    done = 0
    with ThreadPoolExecutor(max_workers=workers) as pool:
        futures = {pool.submit(handle, p): p for p in paths}
        for fut in as_completed(futures):
            path = futures[fut]
            done += 1
            try:
                _, name, analysis, error = fut.result()
            except ParseError as exc:
                failed.append({"file": path.name, "error": str(exc)})
                analysis, error = None, None
                name = None
            except Exception as exc:
                failed.append({"file": path.name, "error": f"{type(exc).__name__}: {exc}"})
                analysis, error, name = None, None, None
            if name is not None:
                if analysis is None:
                    summaries.append({"file_name": path.name, "name": name, "analysis_mode": "unavailable",
                                      "summary": f"AI unavailable: {error}"[:200]})
                else:
                    summaries.append({"file_name": path.name, "name": name, "analysis_mode": "ai",
                                      **score_analysis(analysis, reqs),
                                      "strengths": "; ".join(analysis["strengths"]),
                                      "gaps": "; ".join(analysis["gaps"]), "summary": analysis["summary"]})
                    for r in reqs:
                        v = analysis["verdicts"][r["id"]]
                        req_rows.append({"file_name": path.name, "name": name, "req_id": r["id"],
                                         "req_type": r["type"], "requirement": r["text"], **v})
                    for e in analysis["experiences"]:
                        exp_rows.append({"file_name": path.name, "name": name, **e})
            if on_progress:
                on_progress(done, len(paths), path.name)
            if should_stop and should_stop():
                for f in futures:
                    f.cancel()
                break
    ai_engine.save_cache()

    summary = pd.DataFrame(summaries).reindex(columns=SUMMARY_COLUMNS)
    if not summary.empty:
        summary = summary.sort_values(["jd_fit_score", "relevant_months"], ascending=False,
                                      na_position="last").reset_index(drop=True)
    req_df = pd.DataFrame(req_rows).reindex(columns=REQ_COLUMNS)
    exp_df = pd.DataFrame(exp_rows).reindex(columns=EXP_COLUMNS)
    return summary, req_df, exp_df, failed


def attach_jd_fit(candidates: pd.DataFrame, summary: pd.DataFrame) -> pd.DataFrame:
    """Return a copy of the candidates table with jd_fit_score, fit_level, relevant_months
    and jd_summary appended (extra columns, the frozen schema is untouched)."""
    extra = summary[["file_name", "jd_fit_score", "fit_level", "relevant_months", "summary"]].rename(
        columns={"summary": "jd_summary"})
    return candidates.merge(extra, on="file_name", how="left")


# ---------------------------------------------------------------- Excel output (for C's own checks)
def write_jd_report(summary, req_df, exp_df, path, requirements=None) -> str:
    from openpyxl.styles import Alignment, Font, PatternFill

    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    verdict_fill = {"met": "D7EBD9", "partial": "FCEBC7", "not_met": "F6D5CC"}
    level_fill = {"Strong": "D7EBD9", "Moderate": "FCEBC7", "Weak": "F6D5CC"}
    with pd.ExcelWriter(path, engine="openpyxl") as xw:
        summary.to_excel(xw, sheet_name="JD Fit", index=False)
        if requirements:
            pd.DataFrame(requirements).rename(columns={"id": "req_id", "type": "req_type", "text": "requirement"}
                                              ).to_excel(xw, sheet_name="JD Requirements", index=False)
        req_df.to_excel(xw, sheet_name="Evidence", index=False)
        exp_df.to_excel(xw, sheet_name="Experiences", index=False)
        for ws in xw.book.worksheets:
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            for cell in ws[1]:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", fgColor="2B2A28")
            for col in ws.columns:
                header = str(col[0].value)
                wide = header in {"strengths", "gaps", "summary", "evidence", "requirement", "title"}
                ws.column_dimensions[col[0].column_letter].width = 46 if wide else 15
                for cell in col[1:]:
                    cell.alignment = Alignment(vertical="top", wrap_text=wide)
                    value = str(cell.value or "")
                    if header == "verdict" and value in verdict_fill:
                        cell.fill = PatternFill("solid", fgColor=verdict_fill[value])
                    if header == "fit_level" and value in level_fill:
                        cell.fill = PatternFill("solid", fgColor=level_fill[value])
    return str(path)


# ---------------------------------------------------------------- command line
def main(argv=None):
    import argparse
    import time

    ap = argparse.ArgumentParser(description="AI experience-to-JD matching (CVPilot, part C)")
    ap.add_argument("--cvs", required=True, help="folder with CVs")
    ap.add_argument("--jd", required=True, help="job description (.docx / .pdf / .txt)")
    ap.add_argument("--out", default="jd_match.xlsx", help="Excel output path")
    ap.add_argument("--limit", type=int, default=0, help="only the first N CVs (to save tokens)")
    args = ap.parse_args(argv)

    unavailable = ("JD matching is an optional AI feature and is not available right now:\n  {}\n"
                   "Rule-based screening is not affected: run `python app.py` as usual.")
    try:  # key saved in the app's Settings page (core/settings.py, module E)
        from .settings import load_settings
        ai_settings = load_settings()["ai"]
    except ImportError:  # C package on its own: DEEPSEEK_API_KEY only
        ai_settings = {}
    if not ai_engine.is_configured(ai_settings):
        raise SystemExit(unavailable.format("no DeepSeek API key (Settings page or DEEPSEEK_API_KEY)"))
    files = list_cv_files(args.cvs)
    if args.limit:
        files = files[:args.limit]
    try:
        jd_text = load_jd(args.jd)
    except ParseError as exc:
        raise SystemExit(f"Cannot read the job description: {exc}")
    started = time.time()

    try:
        reqs = parse_jd(jd_text, ai_settings)
    except ai_engine.AIError as exc:
        raise SystemExit(unavailable.format(exc))
    print(f"\nJD requirements ({len(reqs)}):")
    for r in reqs:
        print(f"  {r['id']:>3} [{r['type']:<4}] {r['text']}")
    print(f"\nAnalysing {len(files)} CVs ...")

    summary, req_df, exp_df, failed = match_folder(
        args.cvs, jd_text, ai_settings, files=files,
        on_progress=lambda d, t, n: print(f"  {d}/{t}  {n}", flush=True))
    out = write_jd_report(summary, req_df, exp_df, args.out, requirements=reqs)

    print(f"\nTop candidates by JD fit ({time.time() - started:.0f}s, {ai_engine.run_summary()}):")
    cols = ["name", "jd_fit_score", "fit_level", "must_have_met", "relevant_months", "internships", "projects"]
    print(summary[cols].head(10).to_string(index=False))
    for f in failed:
        print(f"  could not read {f['file']}: {f['error']}")
    print(f"\nSaved: {out}")


if __name__ == "__main__":
    main()
