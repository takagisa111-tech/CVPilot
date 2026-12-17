"""Interview invitations and rejection letters (Word).

Owner: B.
    make_letters(xlsx, out_dir, job_title="", company="", contact="")  -> result dict

Reads the reviewed Excel (after HR fills "HR Decision").
Decision used per candidate:
    HR Decision = Invite / Reject   -> that letter
    HR Decision = Hold              -> no letter
    HR Decision empty               -> follow system status (Shortlist -> Invite, Reject -> Reject, Review -> none)
Templates live in templates/*.docx with placeholders like {{name}}; HR can restyle them in Word.
"""

from datetime import date, timedelta
from pathlib import Path

import docx

from .excel_out import read_candidates

TEMPLATE_DIR = Path(__file__).resolve().parent.parent / "templates"
INVITE_TEMPLATE = TEMPLATE_DIR / "invite_template.docx"
REJECT_TEMPLATE = TEMPLATE_DIR / "reject_template.docx"

INVITE_BODY = [
    "{{date}}",
    "",
    "Dear {{name}},",
    "",
    "Thank you for applying for the {{job_title}} position at {{company}}. "
    "We were impressed by your background and would like to invite you to an interview.",
    "Please reply to this email with your availability between {{slot_start}} and {{slot_end}}. "
    "The interview will take about 45 minutes.",
    "",
    "We look forward to speaking with you.",
    "",
    "Best regards,",
    "{{contact}}",
    "{{company}} Talent Acquisition",
]
REJECT_BODY = [
    "{{date}}",
    "",
    "Dear {{name}},",
    "",
    "Thank you for your interest in the {{job_title}} position at {{company}} and for the time "
    "you invested in your application.",
    "After careful review, we have decided to move forward with other candidates whose profiles "
    "more closely match the current requirements.",
    "We will keep your CV on file and may contact you about future openings.",
    "",
    "Best regards,",
    "{{contact}}",
    "{{company}} Talent Acquisition",
]


def ensure_templates():
    """Create default templates if they do not exist."""
    TEMPLATE_DIR.mkdir(exist_ok=True)
    for path, title, body in ((INVITE_TEMPLATE, "Interview Invitation", INVITE_BODY),
                              (REJECT_TEMPLATE, "Application Update", REJECT_BODY)):
        if not path.exists():
            d = docx.Document()
            d.add_heading(title, level=1)
            for line in body:
                d.add_paragraph(line)
            d.save(path)


def _fill(template: Path, values: dict, out_path: Path):
    d = docx.Document(str(template))
    for para in d.paragraphs:
        if "{{" not in para.text:
            continue
        text = para.text
        for k, v in values.items():
            text = text.replace("{{" + k + "}}", str(v))
        # keep the first run's formatting, put the new text there
        for i, run in enumerate(para.runs):
            run.text = text if i == 0 else ""
    d.save(out_path)


def _decision(row) -> str:
    hr = str(row.get("hr_decision", "")).strip().title()
    if hr in {"Invite", "Reject", "Hold"}:
        return hr
    return {"Shortlist": "Invite", "Reject": "Reject"}.get(str(row.get("status", "")), "Hold")


def make_letters(xlsx, out_dir, job_title="", company="", contact="", on_progress=None) -> dict:
    ensure_templates()
    df = read_candidates(xlsx)
    out_dir = Path(out_dir)
    (out_dir / "invitations").mkdir(parents=True, exist_ok=True)
    (out_dir / "rejections").mkdir(parents=True, exist_ok=True)

    today = date.today()
    base = {
        "date": today.strftime("%d %B %Y"),
        "job_title": job_title or "the advertised",
        "company": company or "our company",
        "contact": contact or "HR Team",
        "slot_start": (today + timedelta(days=3)).strftime("%d %b"),
        "slot_end": (today + timedelta(days=10)).strftime("%d %b"),
    }
    result = {"invitations": 0, "rejections": 0, "skipped": 0, "files": []}
    total = len(df)
    for i, (_, row) in enumerate(df.iterrows(), start=1):
        decision = _decision(row)
        name = row["name"] if row["name"] and row["name"] != "(hidden)" else "Candidate"
        if decision == "Hold":
            result["skipped"] += 1
        else:
            folder, template, key = (
                ("invitations", INVITE_TEMPLATE, "invitations") if decision == "Invite"
                else ("rejections", REJECT_TEMPLATE, "rejections")
            )
            safe = "".join(ch for ch in name if ch.isalnum() or ch in " _-").strip().replace(" ", "_")
            out_path = out_dir / folder / f"{row['candidate_id']}_{safe}.docx"
            _fill(template, {**base, "name": name}, out_path)
            result[key] += 1
            result["files"].append(str(out_path))
        if on_progress:
            on_progress(i, total, name)
    return result
