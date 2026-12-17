"""Test data generator + job config template.

Owner: A.
    generate_test_data(out_dir, n=60)  -> creates
        out_dir/resumes/          n mock CVs (.docx / .pdf / .txt) + 2 broken files
        out_dir/job_config.xlsx   job configuration template (HR edits this)
        out_dir/job_description.docx
        out_dir/ground_truth.xlsx the true values, to measure parser accuracy
    evaluate(df, truth_path)        -> accuracy of the engine vs ground truth

No external data needed; everything is random but reproducible (seed).
"""

import random
from datetime import date
from pathlib import Path

import pandas as pd

# ------------------------------------------------------------------ config template
DEFAULT_JOB = [
    ("job_title", "Data Analyst", "Shown in letters and reports"),
    ("min_years", 2, "Years of experience for full experience score"),
    ("min_education", "Bachelor", "None / Diploma / Bachelor / Master / PhD"),
    ("shortlist_threshold", 70, "Score >= this and no required skill missing -> Shortlist"),
    ("reject_threshold", 50, "Score below this -> Reject"),
    ("weight_skills", 0.5, "Weights are normalised to sum to 1"),
    ("weight_experience", 0.3, ""),
    ("weight_education", 0.2, ""),
]
DEFAULT_SKILLS = [
    ("Python", 3, "Y", "python3, pandas, numpy"),
    ("SQL", 3, "Y", "mysql, postgresql, t-sql, sql server"),
    ("Excel", 2, "N", "spreadsheets, vlookup, pivot table"),
    ("Tableau", 2, "N", ""),
    ("Power BI", 2, "N", "powerbi, pbi"),
    ("Statistics", 2, "N", "statistical analysis, regression, hypothesis testing"),
    ("Machine Learning", 1, "N", "scikit-learn, sklearn, predictive modelling"),
    ("A/B Testing", 1, "N", "ab testing, experiment design"),
    ("Communication", 1, "N", "presentation, stakeholder management"),
]


def make_config_template(path) -> Path:
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(path, engine="openpyxl") as xw:
        pd.DataFrame(DEFAULT_JOB, columns=["key", "value", "note"]).to_excel(xw, sheet_name="Job", index=False)
        pd.DataFrame(DEFAULT_SKILLS, columns=["skill", "weight", "required", "synonyms"]).to_excel(
            xw, sheet_name="Skills", index=False
        )
        for ws in xw.book.worksheets:
            for col, width in zip("ABCD", (22, 16, 12, 55)):
                ws.column_dimensions[col].width = width
    return path


# ------------------------------------------------------------------ word lists
FIRST = ["Wei Ming", "Jia Hui", "Priya", "Ahmad", "Rachel", "Daniel", "Mei Ling", "Arjun", "Siti",
         "Kevin", "Hui Min", "Marcus", "Nurul", "Jason", "Ying Xuan", "Ravi", "Chloe", "Faiz",
         "Shu Fen", "Ethan", "Aisha", "Benjamin", "Li Na", "Vikram", "Grace", "Hafiz", "Zhi Hao"]
LAST = ["Tan", "Lim", "Nair", "Rahman", "Ng", "Wong", "Lee", "Kumar", "Ismail", "Chua", "Goh",
        "Teo", "Ong", "Menon", "Koh", "Chen", "Pillai", "Yeo", "Ho", "Sim"]
COMPANIES = ["Grab", "DBS Bank", "Shopee", "Singtel", "OCBC", "Lazada", "PSA International",
             "Changi Airport Group", "Sea Group", "ST Engineering", "NTUC FairPrice", "Carousell"]
ROLES = ["Data Analyst", "Business Analyst", "Junior Data Analyst", "Operations Analyst",
         "Marketing Analyst", "BI Analyst", "Research Assistant", "Data Intern"]
SCHOOLS = {
    "Diploma": ["Ngee Ann Polytechnic", "Temasek Polytechnic", "Singapore Polytechnic"],
    "Bachelor": ["Nanyang Technological University", "National University of Singapore",
                 "Singapore Management University"],
    "Master": ["Nanyang Technological University", "National University of Singapore"],
    "PhD": ["National University of Singapore"],
}
DEGREE_TEXT = {
    "Diploma": ["Diploma in Business Information Technology", "Diploma in Data Science"],
    "Bachelor": ["Bachelor of Business (Business Analytics)", "BSc in Mathematics", "Bachelor of Engineering"],
    "Master": ["Master of Science in Business Analytics", "MSc in Data Science", "MBA"],
    "PhD": ["PhD in Applied Mathematics"],
}
SYNONYM_SPELLING = {  # how a CV may phrase a skill (tests the synonym dictionary)
    "Python": ["Python", "Python3", "pandas and NumPy"],
    "SQL": ["SQL", "MySQL", "PostgreSQL"],
    "Excel": ["Excel", "pivot table", "VLOOKUP"],
    "Tableau": ["Tableau"],
    "Power BI": ["Power BI", "PowerBI"],
    "Statistics": ["Statistics", "regression", "hypothesis testing"],
    "Machine Learning": ["Machine Learning", "scikit-learn"],
    "A/B Testing": ["A/B Testing", "experiment design"],
    "Communication": ["stakeholder management", "presentation"],
}
OTHER_SKILLS = ["Java", "Photoshop", "SAP", "Canva", "C++", "Figma", "Salesforce"]
MONTHS = "Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec".split()


# ------------------------------------------------------------------ one profile
def _profile(rng: random.Random, idx: int) -> dict:
    tier = rng.choices(["strong", "medium", "weak"], weights=[3, 4, 3])[0]
    name = f"{rng.choice(FIRST)} {rng.choice(LAST)}"
    level = {
        "strong": rng.choice(["Bachelor", "Master", "Master", "PhD"]),
        "medium": rng.choice(["Bachelor", "Bachelor", "Master", "Diploma"]),
        "weak": rng.choice(["Diploma", "Bachelor", "Diploma"]),
    }[tier]
    n_skills = {"strong": (6, 9), "medium": (3, 6), "weak": (1, 3)}[tier]
    core = [s for s, *_ in DEFAULT_SKILLS]
    skills = rng.sample(core, rng.randint(*n_skills))
    if tier == "strong":
        skills = list(dict.fromkeys(["Python", "SQL"] + skills))
    years_total = {"strong": rng.uniform(3, 8), "medium": rng.uniform(1, 4), "weak": rng.uniform(0, 1.5)}[tier]

    # build consecutive jobs ending now (or recently)
    today = date.today()
    end_m = today.year * 12 + today.month - 1
    jobs, remaining = [], int(round(years_total * 12))
    present = True
    while remaining >= 3 and len(jobs) < 3:
        length = remaining if len(jobs) == 2 else max(3, rng.randint(remaining // 3, remaining))
        start_m = end_m - length
        jobs.append((start_m, end_m, present))
        remaining -= length
        present = False
        end_m = start_m - rng.randint(0, 3)  # small gap between jobs
    years_true = round(sum(e - s for s, e, _ in jobs) / 12, 1)

    first = name.split()[0].lower()
    email = f"{first}.{name.split()[-1].lower()}{idx}@{rng.choice(['gmail.com', 'outlook.com', 'yahoo.com.sg'])}"
    phone = f"+65 {rng.choice('89')}{rng.randint(100, 999)} {rng.randint(1000, 9999)}"
    has_email = rng.random() > 0.06
    has_phone = rng.random() > 0.10
    return {
        "name": name, "tier": tier, "level": level,
        "degree": rng.choice(DEGREE_TEXT[level]), "school": rng.choice(SCHOOLS[level]),
        "skills": skills, "other_skills": rng.sample(OTHER_SKILLS, rng.randint(0, 2)),
        "jobs": [(s, e, p, rng.choice(ROLES), rng.choice(COMPANIES)) for s, e, p in jobs],
        "years": years_true if jobs else 0.0,
        "email": email if has_email else "", "phone": phone if has_phone else "",
        "upper_name": rng.random() < 0.3, "label_name": rng.random() < 0.15,
    }


def _fmt_month(m: int) -> str:
    return f"{MONTHS[m % 12]} {m // 12}"


def _lines(p: dict, rng: random.Random) -> list:
    """CV content as (style, text) lines; style in {title, contact, h, text, bullet}."""
    title = p["name"].upper() if p["upper_name"] else p["name"]
    out = [("contact", f"Name: {p['name']}")] if p["label_name"] else [("title", title)]
    contact = " | ".join(x for x in [
        f"Email: {p['email']}" if p["email"] else "",
        f"Mobile: {p['phone']}" if p["phone"] else "",
        "Singapore",
    ] if x)
    out.append(("contact", contact))
    out += [("h", "Summary"), ("text", rng.choice([
        "Analytical professional who turns data into clear business recommendations.",
        "Detail-oriented analyst interested in data-driven decision making.",
        "Graduate seeking an entry-level analytics role.",
    ]))]
    if p["jobs"]:
        out.append(("h", "Work Experience"))
        for s, e, present, role, company in p["jobs"]:
            end = "Present" if present else _fmt_month(e)
            out.append(("text", f"{role}, {company} ({_fmt_month(s)} - {end})"))
            used = rng.sample(p["skills"], min(2, len(p["skills"]))) if p["skills"] else []
            for sk in used:
                out.append(("bullet", f"Used {rng.choice(SYNONYM_SPELLING[sk])} to analyse weekly business data."))
    out.append(("h", "Education"))
    grad = date.today().year - int(p["years"]) - 1
    out.append(("text", f"{p['degree']}, {p['school']} ({grad - 3} - {grad})"))
    out.append(("h", "Skills"))
    spelled = [rng.choice(SYNONYM_SPELLING[s]) for s in p["skills"]] + p["other_skills"]
    rng.shuffle(spelled)
    out.append(("text", ", ".join(spelled)))
    return out


# ------------------------------------------------------------------ photos
SKIN = ["#F6D3B8", "#EDC3A0", "#D9A27C", "#C68863", "#A86B4A", "#8A5638", "#6B4028"]
HAIR = ["#1F1A17", "#2E2420", "#4A3426", "#6B4A2E", "#8C6239", "#B08A5A", "#3A3A3A", "#7A2E1E"]
SHIRT = ["#3D6A86", "#5B7A2E", "#C2603D", "#2B2925", "#6E5A8A", "#B57A1E", "#4F6D7A", "#8A3E24"]
BACKDROP = ["#DCE6EE", "#E9E4F2", "#F3E6DA", "#E2EDDF", "#F2E9D8", "#E6E6E6", "#F6DFD8"]


def _avatar(seed: int) -> bytes:
    """Illustrated headshot (PNG) for test CVs. Fictional people, so no real photos are used;
    real CVs with a photo work the same way (core.photos reads embedded pictures)."""
    import io

    from PIL import Image, ImageDraw

    r = random.Random(seed)
    S = 600
    img = Image.new("RGB", (S, int(S * 1.2)), r.choice(BACKDROP))
    d = ImageDraw.Draw(img)
    skin, hair, shirt = r.choice(SKIN), r.choice(HAIR), r.choice(SHIRT)
    cx, head_w, head_h = S // 2, r.randint(190, 215), r.randint(235, 260)
    top = 165
    style = r.choice(["short", "long", "bun", "side", "curly"])
    if style == "long":  # hair behind the head and shoulders
        d.rounded_rectangle((cx - head_w // 2 - 38, top + 20, cx + head_w // 2 + 38, top + head_h + 170), 90,
                            fill=hair)
    # shoulders + neck
    d.ellipse((cx - 250, top + head_h + 60, cx + 250, top + head_h + 520), fill=shirt)
    d.rectangle((cx - 48, top + head_h - 40, cx + 48, top + head_h + 95), fill=skin)
    d.polygon([(cx - 70, top + head_h + 70), (cx, top + head_h + 150), (cx + 70, top + head_h + 70)], fill=skin)
    # head + ears
    d.ellipse((cx - head_w // 2 - 18, top + head_h // 2 - 20, cx - head_w // 2 + 22, top + head_h // 2 + 40), fill=skin)
    d.ellipse((cx + head_w // 2 - 22, top + head_h // 2 - 20, cx + head_w // 2 + 18, top + head_h // 2 + 40), fill=skin)
    d.ellipse((cx - head_w // 2, top, cx + head_w // 2, top + head_h), fill=skin)
    # hair on top
    if style == "curly":
        for i in range(9):
            a = cx - head_w // 2 - 10 + i * (head_w + 20) // 8
            d.ellipse((a - 42, top - 40 + (i % 2) * 18, a + 42, top + 50 + (i % 2) * 18), fill=hair)
    else:
        d.chord((cx - head_w // 2 - 12, top - 28, cx + head_w // 2 + 12, top + head_h * 0.72), 180, 360, fill=hair)
        if style == "side":
            d.polygon([(cx - head_w // 2 - 6, top + 70), (cx + 30, top + 20), (cx + head_w // 2, top + 95),
                       (cx + head_w // 2 + 8, top + 50)], fill=hair)
        if style == "bun":
            d.ellipse((cx - 55, top - 95, cx + 55, top + 15), fill=hair)
    # face
    ey = top + int(head_h * 0.55)
    for dx in (-48, 48):
        d.ellipse((cx + dx - 11, ey - 11, cx + dx + 11, ey + 11), fill="#2A211C")
        d.arc((cx + dx - 26, ey - 40, cx + dx + 26, ey - 14), 200, 340, fill=hair, width=7)
    d.arc((cx - 46, ey + 30, cx + 46, ey + 92), 20, 160, fill="#7A3B2E", width=8)
    for dx in (-78, 78):
        d.ellipse((cx + dx - 22, ey + 30, cx + dx + 22, ey + 52), fill="#F2A99A")
    if r.random() < 0.3:  # glasses
        for dx in (-48, 48):
            d.ellipse((cx + dx - 34, ey - 30, cx + dx + 34, ey + 30), outline="#2A211C", width=6)
        d.line((cx - 14, ey, cx + 14, ey), fill="#2A211C", width=6)
    out = io.BytesIO()
    img.resize((300, 360), Image.LANCZOS).save(out, "PNG")
    return out.getvalue()


# ------------------------------------------------------------------ writers
def _write_docx(lines, path, photo=None):
    import io

    import docx
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Inches, Pt

    doc = docx.Document()
    if photo:  # photo at the top right, as on many CVs
        doc.add_picture(io.BytesIO(photo), width=Inches(1.0))
        doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.RIGHT
    for style, text in lines:
        if style == "title":
            doc.add_heading(text, level=0)
        elif style == "h":
            doc.add_heading(text, level=2)
        elif style == "bullet":
            doc.add_paragraph(text, style="List Bullet")
        else:
            para = doc.add_paragraph(text)
            if style == "contact":
                para.runs[0].font.size = Pt(9)
    doc.save(path)


def _write_pdf(lines, path, photo=None):
    import io

    from reportlab.lib.pagesizes import A4
    from reportlab.lib.utils import ImageReader
    from reportlab.pdfgen import canvas

    c = canvas.Canvas(str(path), pagesize=A4)
    if photo:
        c.drawImage(ImageReader(io.BytesIO(photo)), A4[0] - 60 - 80, A4[1] - 50 - 96, width=80, height=96)
    y = A4[1] - 60
    for style, text in lines:
        font, size = {"title": ("Helvetica-Bold", 18), "h": ("Helvetica-Bold", 12)}.get(style, ("Helvetica", 10))
        if style == "h":
            y -= 8
        c.setFont(font, size)
        c.drawString(60 if style != "bullet" else 72, y, ("- " if style == "bullet" else "") + text)
        y -= size + 6
    c.save()


def _write_txt(lines, path, photo=None):
    Path(path).write_text(
        "\n".join(("- " + t if s == "bullet" else t.upper() if s == "h" else t) for s, t in lines),
        encoding="utf-8",
    )


def _write_jd(path, title="Data Analyst"):
    import docx

    doc = docx.Document()
    doc.add_heading(f"Job Description - {title}", level=0)
    doc.add_paragraph("We are looking for an analyst to turn business data into decisions.")
    doc.add_heading("Requirements", level=2)
    for line in ["Bachelor's degree or above", "2+ years of experience in an analytics role",
                 "Must have: Python, SQL", "Nice to have: Tableau or Power BI, statistics, A/B testing"]:
        doc.add_paragraph(line, style="List Bullet")
    doc.save(path)


# ------------------------------------------------------------------ main API
PHOTO_DIR = Path(__file__).resolve().parent.parent / "assets" / "test_photos"


def _photo_people():
    """Headshots in assets/test_photos (AI-generated, fictional): file name = candidate name."""
    if not PHOTO_DIR.is_dir():
        return []
    return [(f.stem.replace("_", " ").title(), f.read_bytes())
            for f in sorted(PHOTO_DIR.iterdir()) if f.suffix.lower() in (".jpg", ".jpeg", ".png")]


def _make_photo_candidate(p, name, rng):
    """Turn a strong profile into a complete, well-matched CV for one of the photo people."""
    first, last = name.split()[0].lower(), name.split()[-1].lower()
    p = dict(p, name=name, upper_name=False, label_name=False, level="Master",
             degree=rng.choice(DEGREE_TEXT["Master"]), school=rng.choice(SCHOOLS["Master"]),
             skills=[s for s, *_ in DEFAULT_SKILLS])
    domain = p["email"].split("@")[-1] if p["email"] else "gmail.com"
    p["email"] = f"{first}.{last}@{domain}"
    p["phone"] = p["phone"] or f"+65 9{rng.randint(100, 999)} {rng.randint(1000, 9999)}"
    return p


def generate_test_data(out_dir, n=60, seed=42, on_progress=None, illustrated_photos=False) -> dict:
    """Write n mock CVs (+2 broken files), a job config, a JD and the ground truth.

    Photos: the people in assets/test_photos get strong, complete CVs with their headshot
    (Word/PDF). illustrated_photos=True also adds drawn avatars to most other Word/PDF CVs."""
    out_dir = Path(out_dir)
    cv_dir = out_dir / "resumes"
    cv_dir.mkdir(parents=True, exist_ok=True)
    rng = random.Random(seed)
    people = _photo_people()
    truth = []
    for i in range(1, n + 1):
        p = _profile(rng, i)
        ext = rng.choices([".docx", ".pdf", ".txt"], weights=[6, 3, 1])[0]
        lines = _lines(p, rng)
        # separate random streams: photos never change the rest of the test data
        prng = random.Random(seed * 7919 + i)
        photo = None
        if people and p["tier"] == "strong" and ext != ".txt":
            name, photo = people.pop(0)
            p = _make_photo_candidate(p, name, prng)
            lines = _lines(p, prng)
        elif illustrated_photos and ext != ".txt" and prng.random() < 0.75:
            photo = _avatar(seed * 104729 + i)
        fname = f"CV_{i:03d}_{p['name'].replace(' ', '_')}{ext}"
        {".docx": _write_docx, ".pdf": _write_pdf, ".txt": _write_txt}[ext](lines, cv_dir / fname, photo=photo)
        truth.append({
            "file_name": fname, "name": p["name"], "email": p["email"], "phone": p["phone"],
            "education_level": p["level"], "years_experience": p["years"],
            "skills": "; ".join(s for s, *_ in DEFAULT_SKILLS if s in p["skills"]), "tier": p["tier"],
        })
        if on_progress:
            on_progress(i, n, fname)

    # two broken files, to show error handling in the demo
    (cv_dir / "CV_broken_scan.pdf").write_bytes(b"%PDF-1.4\n%%EOF\n")
    (cv_dir / "CV_corrupt.docx").write_bytes(b"not really a word file")

    cfg_path = make_config_template(out_dir / "job_config.xlsx")
    _write_jd(out_dir / "job_description.docx")
    truth_path = out_dir / "ground_truth.xlsx"
    pd.DataFrame(truth).to_excel(truth_path, index=False)
    return {"resume_dir": str(cv_dir), "config": str(cfg_path), "truth": str(truth_path), "count": n}


def evaluate(df: pd.DataFrame, truth_path) -> dict:
    """Field accuracy (%) of engine output vs ground truth. Years: within 0.5."""
    truth = pd.read_excel(truth_path, dtype=str).fillna("")
    pred = df.astype(str).copy()
    # CVs may sit in role sub-folders ("Data Analyst/CV_001.docx"): match on the file name only
    pred["file_name"] = pred["file_name"].map(lambda p: p.replace("\\", "/").rsplit("/", 1)[-1])
    merged = truth.merge(pred, on="file_name", suffixes=("_true", "_pred"))
    if merged.empty:
        return {}

    def pct(mask):
        return float(round(100 * mask.mean(), 1))

    def years_ok(row):
        t = pd.to_numeric(row["years_experience_true"], errors="coerce")
        p = pd.to_numeric(row["years_experience_pred"], errors="coerce")
        if pd.isna(p):
            return pd.isna(t) or t == 0  # no work history in the CV
        return not pd.isna(t) and abs(t - p) <= 0.5

    def skills_ok(row):
        return set(filter(None, row["skills"].split("; "))) == set(filter(None, row["matched_skills"].split("; ")))

    return {
        "files": len(merged),
        "name": pct(merged["name_true"].str.lower() == merged["name_pred"].str.lower()),
        "email": pct(merged["email_true"] == merged["email_pred"].replace("nan", "")),
        "phone": pct(merged["phone_true"].str.replace(r"\D", "", regex=True)
                     == merged["phone_pred"].str.replace(r"\D", "", regex=True)),
        "education_level": pct(merged["education_level_true"] == merged["education_level_pred"]),
        "years_experience": pct(merged.apply(years_ok, axis=1)),
        "skills_exact": pct(merged.apply(skills_ok, axis=1)),
    }
