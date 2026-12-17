"""Monthly recruitment report (PowerPoint) built from the reviewed candidates Excel.

Owner: D. Visual redesign: C (same look as the CVPilot app – warm sand, charcoal, terracotta, Nunito).

    make_report(excel_path, out_path, job_title="", batch_month="") -> str

Seven 16:9 slides, every chart is a native, editable PowerPoint chart:
    1 Cover            month, roles and the three numbers that matter
    2 At a glance      KPI cards, hiring funnel (or month-over-month trend), status split
    3 Scores           score distribution coloured by outcome, role comparison / score parts
    4 Skills           how many candidates have each JD skill, strongest supply and biggest gap
    5 Top candidates   cards with the candidates' photos (read from the CVs), score and key skills
    6 Interview list   priority roster (HR decision first, then score), small photos
    7 Data quality     checks HR should do before sending letters, next steps

Reads D's Excel layout (title rows above the header, display headers such as "Candidate Name").
Role = the CV's sub-folder ("Data Analyst/CV_001.docx"), so several roles in one batch work.
The deck uses Nunito; PowerPoint falls back to a narrower system font if it is missing, so
nothing overflows.
"""

import re
from datetime import datetime
from pathlib import Path

import pandas as pd
from lxml import etree
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION, XL_TICK_LABEL_POSITION
from pptx.enum.chart import XL_TICK_MARK
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

try:
    from core.photos import find_photo
except Exception:  # running report.py on its own
    def find_photo(_path):
        return None

try:
    from core.excel_out import infer_candidate_name
except Exception:  # running report.py on its own
    def infer_candidate_name(row: dict) -> tuple:
        raw = str(row.get("name", "") or "").strip()
        if raw and raw.lower() not in {"unknown", "none", "nan", "n/a", "-"}:
            return raw, False
        stem = Path(str(row.get("file_name", "") or "")).stem
        toks = [t for t in re.split(r"[_\-\s.]+", stem) if t and t.lower() not in {"cv", "resume"} and not t.isdigit()]
        return (" ".join(w.capitalize() for w in toks), True) if toks else ("", False)

HEADER_TO_KEY = {
    "ID": "candidate_id", "CV File": "file_name", "Candidate Name": "name", "Email": "email", "Phone": "phone",
    "Education Detail": "education", "Education Level": "education_level", "Years Exp.": "years_experience",
    "Matched Skills": "matched_skills", "Missing Skills": "missing_skills", "Skill Score": "skill_score",
    "Exp. Score": "experience_score", "Edu. Score": "education_score", "Total Score": "total_score",
    "Rank": "rank", "System Status": "status", "Flags": "flags", "AI Comment": "ai_comment",
    "Parse Mode": "parse_mode", "HR Decision": "hr_decision", "Role": "role", "Batch Month": "batch_month",
}

# ---------------------------------------------------------------- design tokens (same as gui/theme.py)
FONT = "Nunito"
BG, SURFACE, ALT = "F5F1EA", "FFFFFF", "FAF7F2"
BORDER, BORDER2 = "ECE5DA", "DCD3C4"
INK, TEXT2, MUTED = "1C1B18", "4A4640", "8A8378"
DARK, DARK2, DARK_TEXT, DARK_MUTED = "1E1C19", "2B2925", "EFEAE3", "9A9389"
ACCENT, ACCENT_SOFT, ACCENT_LIGHT = "C2603D", "F6E4DB", "E9A486"
GREEN, GREEN_BG = "5B7A2E", "EAF0DC"
AMBER, AMBER_BG = "B57A1E", "FBF0D9"
RED, RED_BG = "B4472F", "F8E2DA"
BLUE = "3D6A86"
STATUS = {"Shortlist": (GREEN, GREEN_BG), "Review": (AMBER, AMBER_BG), "Reject": (RED, RED_BG),
          "Invite": (GREEN, GREEN_BG), "Hold": (AMBER, AMBER_BG)}
W, H = 13.333, 7.5
MARGIN = 0.6


def rgb(hex_):
    return RGBColor.from_string(hex_)


# ---------------------------------------------------------------- reading the Excel
def _read_candidates(excel_path) -> pd.DataFrame:
    raw = pd.read_excel(excel_path, sheet_name="Candidates", header=None)
    header_idx = 0
    for idx in range(min(6, len(raw))):
        values = {str(v).strip() for v in raw.iloc[idx].tolist()}
        if "ID" in values or "candidate_id" in values:
            header_idx = idx
            break
    df = pd.read_excel(excel_path, sheet_name="Candidates", header=header_idx).fillna("")
    df = df.rename(columns={c: HEADER_TO_KEY.get(str(c).strip(), str(c).strip()) for c in df.columns})
    for col in set(HEADER_TO_KEY.values()):
        if col not in df.columns:
            df[col] = ""
    df = df[df["candidate_id"].astype(str).str.strip() != ""].copy()
    for col in ("total_score", "skill_score", "experience_score", "education_score", "years_experience"):
        df[col] = pd.to_numeric(df[col], errors="coerce")
    for col in ("status", "hr_decision", "flags", "name", "file_name", "matched_skills", "missing_skills"):
        df[col] = df[col].astype(str).str.strip()
    return df.reset_index(drop=True)


def _periods(df, excel_path, batch_month):
    """Per-row month (YYYY-MM) and a display label such as 'December 2026'."""
    fallback = batch_month.strip() or datetime.now().strftime("%Y-%m")
    m = re.search(r"(20\d{2})[-_]?(0[1-9]|1[0-2])", Path(excel_path).name)
    if m and not batch_month.strip():
        fallback = f"{m.group(1)}-{m.group(2)}"
    months = pd.Series(fallback, index=df.index)
    for col in ("batch_month", "month", "application_date", "date"):
        if col in df.columns:
            ext = df[col].astype(str).str.extract(r"(20\d{2})[-_/]?(0[1-9]|1[0-2])")
            ok = ext[0].notna()
            if ok.any():
                months.loc[ok] = ext.loc[ok, 0] + "-" + ext.loc[ok, 1]
                break
    if batch_month.strip():
        months[:] = batch_month.strip()
    uniq = sorted(months.unique())
    return months, uniq


def _month_name(ym):
    try:
        return datetime.strptime(ym, "%Y-%m").strftime("%B %Y")
    except ValueError:
        return ym


def _split(value):
    return [x.strip() for x in str(value or "").split(";") if x.strip()]


# ---------------------------------------------------------------- drawing helpers
def _bg(slide, color):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = rgb(color)


def _box(slide, x, y, w, h, fill=SURFACE, line=None, radius=0.08, shape=MSO_SHAPE.ROUNDED_RECTANGLE, name=None):
    s = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    if shape == MSO_SHAPE.ROUNDED_RECTANGLE:
        s.adjustments[0] = min(0.5, radius / max(min(w, h), 0.01))
    if fill:
        s.fill.solid()
        s.fill.fore_color.rgb = rgb(fill)
    else:
        s.fill.background()
    if line:
        s.line.color.rgb = rgb(line)
        s.line.width = Pt(0.75)
    else:
        s.line.fill.background()
    s.shadow.inherit = False
    if name:
        s.name = name
    tf = s.text_frame
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    return s


def _text(slide, x, y, w, h, text, size=12, bold=False, color=INK, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP,
          spacing=1.1, font=FONT, name=None):
    """Text box. `text` is a string (\\n = new paragraph) or a list of paragraphs, each a list of
    (text, {size, bold, color}) runs."""
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    if name:
        tb.name = name
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = anchor
    paras = text if isinstance(text, list) else [[(line, {})] for line in str(text).split("\n")]
    for i, runs in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = spacing
        for txt, opt in runs:
            r = p.add_run()
            r.text = txt
            r.font.name = font
            r.font.size = Pt(opt.get("size", size))
            r.font.bold = opt.get("bold", bold)
            r.font.color.rgb = rgb(opt.get("color", color))
    return tb


def _logo(slide, x, y, s=0.42, dark=False):
    m = _box(slide, x, y, s, s, fill=ACCENT, radius=0.1, name="CVPilot mark")
    tf = m.text_frame
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = "CV"
    r.font.name, r.font.size, r.font.bold = FONT, Pt(s * 26), True
    r.font.color.rgb = rgb("FFFFFF")
    return m


def _chrome(slide, kicker, title, subtitle, period, page, total):
    """Shared frame for content slides: brand line, action title, footer."""
    _bg(slide, BG)
    _logo(slide, MARGIN, 0.42, 0.3)
    _text(slide, MARGIN + 0.42, 0.44, 7, 0.26, [[("CVPilot", {"bold": True, "color": INK}),
                                                   (f"   ·   {kicker.upper()}", {"color": ACCENT, "bold": True})]],
          size=10)
    _text(slide, W - MARGIN - 4, 0.44, 4, 0.26, period, size=10, color=MUTED, align=PP_ALIGN.RIGHT)
    _text(slide, MARGIN, 0.92, W - 2 * MARGIN, 0.6, title, size=26, bold=True, color=INK, name="Title")
    if subtitle:
        _text(slide, MARGIN, 1.5, W - 2 * MARGIN, 0.32, subtitle, size=13, color=MUTED)
    _box(slide, MARGIN, H - 0.48, W - 2 * MARGIN, 0.012, fill=BORDER2, shape=MSO_SHAPE.RECTANGLE)
    _text(slide, MARGIN, H - 0.4, 8, 0.25, "Monthly recruitment report  ·  generated by CVPilot", size=9, color=MUTED)
    _text(slide, W - MARGIN - 2, H - 0.4, 2, 0.25, f"{page} / {total}", size=9, bold=True, color=MUTED,
          align=PP_ALIGN.RIGHT)


def _card(slide, x, y, w, h, title=None, note=None, fill=SURFACE):
    _box(slide, x, y, w, h, fill=fill, line=BORDER, radius=0.12)
    if title:
        _text(slide, x + 0.28, y + 0.22, w - 0.56, 0.3, title, size=14, bold=True, color=INK)
    if note:
        _text(slide, x + 0.28, y + 0.52, w - 0.56, 0.26, note, size=10.5, color=MUTED)


def _kpi(slide, x, y, w, h, label, value, note, color):
    _card(slide, x, y, w, h)
    _box(slide, x + 0.28, y + 0.3, 0.12, 0.12, fill=color, shape=MSO_SHAPE.OVAL)
    _text(slide, x + 0.5, y + 0.25, w - 0.7, 0.24, label.upper(), size=10, bold=True, color=MUTED)
    _text(slide, x + 0.28, y + 0.55, w - 0.5, 0.62, value, size=30, bold=True, color=INK)
    _text(slide, x + 0.28, y + h - 0.45, w - 0.5, 0.28, note, size=10.5, color=TEXT2)


def _style_axes(chart, size=10, value_axis=True):
    chart.has_title = False
    chart.font.name = FONT
    chart.font.size = Pt(size)
    chart.font.color.rgb = rgb(TEXT2)
    ca = chart.category_axis
    ca.major_tick_mark = XL_TICK_MARK.NONE
    ca.format.line.color.rgb = rgb(BORDER2)
    ca.tick_labels.font.size = Pt(size)
    ca.tick_labels.font.color.rgb = rgb(TEXT2)
    va = chart.value_axis
    va.major_tick_mark = XL_TICK_MARK.NONE
    va.has_major_gridlines = value_axis
    if value_axis:
        va.major_gridlines.format.line.color.rgb = rgb(BORDER)
        va.major_gridlines.format.line.width = Pt(0.75)
        va.tick_labels.font.size = Pt(size - 1)
        va.tick_labels.font.color.rgb = rgb(MUTED)
    else:
        va.tick_label_position = XL_TICK_LABEL_POSITION.NONE
    va.format.line.fill.background()


def _labels(series, color=INK, size=10, position=XL_LABEL_POSITION.OUTSIDE_END, fmt=None):
    series.has_data_labels = True  # noqa
    dl = series.data_labels
    dl.font.name = FONT
    dl.font.size = Pt(size)
    dl.font.bold = True
    dl.font.color.rgb = rgb(color)
    dl.position = position
    if fmt:
        dl.number_format = fmt
        dl.number_format_is_linked = False
    dl.show_value = True


def _gap(chart, gap=60):
    gw = chart.plots[0]._element.find(qn("c:gapWidth"))
    if gw is None:
        gw = etree.SubElement(chart.plots[0]._element, qn("c:gapWidth"))
    gw.set("val", str(gap))


def _avatar_shape(slide, x, y, d, name, photo, ring=ACCENT, blind=False, small=False):
    """Round CV photo with a status ring, or a circle with initials when there is no photo."""
    if photo:
        import io

        from core.photos import round_photo

        img = round_photo(photo, 360, ring="#" + ring, ring_width=6 if small else 8)
        buf = io.BytesIO()
        img.save(buf, "PNG")
        buf.seek(0)
        pic = slide.shapes.add_picture(buf, Inches(x), Inches(y), Inches(d), Inches(d))
        pic.name = "Candidate photo"
        return pic
    circle = _box(slide, x, y, d, d, fill=ACCENT_SOFT, shape=MSO_SHAPE.OVAL, name="Candidate initials")
    if not small:
        circle.line.color.rgb = rgb(ring)
        circle.line.width = Pt(3)
    parts = [p for p in re.sub(r"[*]", "", str(name or "")).split() if p]
    initials = "?" if blind or not parts else "".join(p[0] for p in parts[:2]).upper()
    if blind:
        initials = "?"
    tf = circle.text_frame
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = initials
    r.font.name, r.font.size, r.font.bold = FONT, Pt(max(8, d * 26)), True
    r.font.color.rgb = rgb(ACCENT)
    return circle


# ---------------------------------------------------------------- report
def make_report(excel_path, out_path, job_title: str = "", batch_month: str = "", resume_dir: str = "") -> str:
    """Read the reviewed Excel workbook and build the monthly recruitment report.

    resume_dir (optional): the CV folder. When given, candidates' photos are read from their CVs
    (core.photos) and shown on the top-candidates slide and in the interview list."""
    df = _read_candidates(excel_path)
    df["_month"], months = _periods(df, excel_path, batch_month)
    multi_month = len(months) >= 2
    period = _month_name(months[0]) if not multi_month else f"{_month_name(months[0])} – {_month_name(months[-1])}"

    # role = sub-folder of the CV (core.engine keeps it in file_name), else the job title
    def role_of(r):
        if str(r.get("role", "")).strip():
            return str(r["role"]).strip()
        f = str(r.get("file_name", "")).replace("\\", "/")
        return f.split("/")[0] if "/" in f else (job_title or "Open role")
    df["_role"] = df.apply(role_of, axis=1)
    roles = sorted(df["_role"].unique())
    multi_role = len(roles) >= 2

    # names: blind exports stay anonymous; blanks come from the file name (marked *)
    blind = bool(len(df)) and df["name"].str.match(r"^Candidate C\d+$").all()
    inferred = 0
    for i, r in df.iterrows():
        if blind or (r["name"] and not r["name"].lower() in {"nan", "unknown"}):
            continue
        guess, was = infer_candidate_name(r.to_dict())
        if guess:
            df.at[i, "name"] = f"{guess}*" if was else guess
            inferred += int(was)
    inferred += int(df["flags"].str.contains("Name from file name|name inferred", case=False).sum())

    # numbers
    total = len(df)
    n_short = int((df["status"] == "Shortlist").sum())
    n_review = int((df["status"] == "Review").sum())
    n_reject = int((df["status"] == "Reject").sum())
    hr = df["hr_decision"].str.title()
    hr_set = hr.isin(["Invite", "Reject", "Hold"])
    df["_decision"] = hr.where(hr_set, df["status"].map({"Shortlist": "Invite", "Reject": "Reject"}).fillna("Hold"))
    n_invite = int((df["_decision"] == "Invite").sum())
    n_hr = int(hr_set.sum())
    dups = int(df["flags"].str.contains("duplicate", case=False).sum())
    unique = total - dups
    avg = float(df["total_score"].mean()) if total else 0.0
    short_avg = float(df.loc[df["status"] == "Shortlist", "total_score"].mean()) if n_short else 0.0
    pct = lambda n: (100.0 * n / total) if total else 0.0  # noqa: E731
    n_top = int((df["total_score"] >= 90).sum())

    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(W), Inches(H)
    prs.core_properties.title = f"Monthly recruitment report – {period}"
    prs.core_properties.author = "CVPilot"
    blank = prs.slide_layouts[6]
    TOTAL = 7

    # ============================================================ 1 cover
    s = prs.slides.add_slide(blank)
    _bg(s, DARK)
    _box(s, 8.35, 0, W - 8.35, H, fill=DARK2, shape=MSO_SHAPE.RECTANGLE)
    _logo(s, MARGIN + 0.1, 0.75, 0.56)
    _text(s, MARGIN + 0.82, 0.84, 5, 0.4, "CVPilot", size=20, bold=True, color="FFFFFF")
    _text(s, MARGIN + 0.1, 2.05, 7.4, 0.3, "MONTHLY RECRUITMENT REPORT", size=13, bold=True, color=ACCENT_LIGHT)
    _text(s, MARGIN + 0.1, 2.45, 7.5, 1.9, period, size=54 if not multi_month else 36, bold=True,
          color="FFFFFF", spacing=0.95, name="Title")
    role_line = " · ".join(roles) if len(roles) <= 3 else f"{len(roles)} roles"
    _text(s, MARGIN + 0.1, 4.25, 7.4, 0.45, role_line, size=20, color=DARK_TEXT)
    _box(s, MARGIN + 0.1, 5.05, 0.9, 0.05, fill=ACCENT, shape=MSO_SHAPE.RECTANGLE)
    _text(s, MARGIN + 0.1, 5.3, 7.4, 0.6,
          f"{total} CVs screened against the job requirements.\n"
          f"Generated {datetime.now():%d %B %Y} from the reviewed candidates Excel.",
          size=12, color=DARK_MUTED, spacing=1.25)
    for i, (value, label, color) in enumerate((
            (f"{total}", "CVs screened", "FFFFFF"),
            (f"{n_short}", f"shortlisted  ·  {pct(n_short):.0f}% of the pool", "A9C47A"),
            (f"{n_invite}", "interviews to arrange", ACCENT_LIGHT))):
        y = 1.15 + i * 1.85
        _text(s, 9.0, y, 3.8, 0.95, value, size=54, bold=True, color=color)
        _text(s, 9.03, y + 0.95, 3.8, 0.3, label, size=13, color=DARK_TEXT)
        if i < 2:
            _box(s, 9.03, y + 1.5, 3.4, 0.012, fill="3A3732", shape=MSO_SHAPE.RECTANGLE)

    # ============================================================ 2 at a glance
    s = prs.slides.add_slide(blank)
    _chrome(s, "At a glance", f"{pct(n_short):.0f}% of applicants cleared the shortlist bar",
            f"{total} CVs screened · {n_short} shortlisted · {n_review} to review · {n_reject} rejected",
            period, 2, TOTAL)
    kw, ky, kh = (W - 2 * MARGIN - 3 * 0.25) / 4, 2.05, 1.6
    kpis = [
        ("CVs screened", f"{total}", f"{unique} unique · {dups} possible duplicates", INK),
        ("Shortlisted", f"{n_short}", f"{pct(n_short):.0f}% of the pool", GREEN),
        ("Average score", f"{avg:.0f}", f"shortlist average {short_avg:.0f} / 100", ACCENT),
        ("Interviews", f"{n_invite}", f"HR decided {n_hr} of {total}" if n_hr else "recommended by the system",
         BLUE),
    ]
    for i, k in enumerate(kpis):
        _kpi(s, MARGIN + i * (kw + 0.25), ky, kw, kh, *k)

    by, bh = 3.9, 2.95
    lw = 7.55
    if multi_month:
        _card(s, MARGIN, by, lw, bh, "Month over month", "CVs screened and shortlisted per month")
        grp = df.groupby("_month").agg(total=("candidate_id", "count"),
                                       short=("status", lambda x: (x == "Shortlist").sum())).sort_index()
        cd = CategoryChartData()
        cd.categories = [_month_name(m)[:3] + " " + m[:4] for m in grp.index]
        cd.add_series("Screened", [int(v) for v in grp["total"]])
        cd.add_series("Shortlisted", [int(v) for v in grp["short"]])
        ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(MARGIN + 0.2), Inches(by + 0.85),
                                Inches(lw - 0.4), Inches(bh - 1.0), cd).chart
        _style_axes(ch)
        ch.has_legend = True
        ch.legend.position = XL_LEGEND_POSITION.TOP
        ch.legend.include_in_layout = False
        for ser, col in zip(ch.series, (BORDER2, GREEN)):
            ser.format.fill.solid()
            ser.format.fill.fore_color.rgb = rgb(col)
            _labels(ser, size=10)
        _gap(ch, 80)
    else:
        _card(s, MARGIN, by, lw, bh, "Hiring funnel", "How many candidates are left after each step")
        stages = [("CVs screened", total, "E4DCCD", INK), ("Above the reject bar", n_short + n_review, AMBER_BG, AMBER),
                  ("Shortlisted", n_short, GREEN_BG, GREEN)]
        label_w, bar_x = 2.35, MARGIN + 0.28 + 2.35
        bar_max = lw - 0.56 - label_w - 1.15
        for i, (label, n, fill, fg) in enumerate(stages):
            yy = by + 0.95 + i * 0.5
            _text(s, MARGIN + 0.28, yy + 0.05, label_w - 0.1, 0.3, label, size=11.5, color=TEXT2)
            bw = max(0.08, bar_max * (n / total if total else 0))
            _box(s, bar_x, yy, bw, 0.38, fill=fill, radius=0.06)
            _text(s, bar_x + bw + 0.12, yy + 0.03, 1.1, 0.32,
                  [[(f"{n}", {"bold": True, "color": fg, "size": 13}),
                    (f"  {pct(n):.0f}%" if i else "", {"color": MUTED, "size": 10})]], size=13)
        added = int(((df["_decision"] == "Invite") & (df["status"] != "Shortlist")).sum())
        dropped = int(((df["_decision"] != "Invite") & (df["status"] == "Shortlist")).sum())
        yy = by + 2.42
        _box(s, MARGIN + 0.28, yy, lw - 0.56, 0.4, fill=ACCENT_SOFT, radius=0.08)
        hr_note = []
        if added:
            hr_note.append(f"+{added} from review")
        if dropped:
            hr_note.append(f"−{dropped} on hold / rejected")
        _text(s, MARGIN + 0.45, yy + 0.07, lw - 0.9, 0.3,
              [[("After HR review  →  ", {"color": TEXT2}), (f"{n_invite} interviews to arrange", {"bold": True,
                "color": ACCENT}), (f"   ({', '.join(hr_note)})" if hr_note else "", {"color": MUTED, "size": 10})]],
              size=11.5)

    # status split doughnut
    dx = MARGIN + lw + 0.25
    dw = W - MARGIN - dx
    _card(s, dx, by, dw, bh, "Status split", "System recommendation for every CV")
    cd = CategoryChartData()
    cd.categories = ["Shortlist", "Review", "Reject"]
    cd.add_series("Candidates", [n_short, n_review, n_reject])
    gf = s.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, Inches(dx + 0.15), Inches(by + 0.8), Inches(2.3),
                            Inches(2.05), cd)
    ch = gf.chart
    ch.has_title = False
    ch.has_legend = False
    ch.font.name = FONT
    plot = ch.plots[0]
    plot.vary_by_categories = True
    for pt, col in zip(plot.series[0].points, (GREEN, AMBER, RED)):
        pt.format.fill.solid()
        pt.format.fill.fore_color.rgb = rgb(col)
        pt.format.line.color.rgb = rgb(SURFACE)
        pt.format.line.width = Pt(1.5)
    hole = plot._element.find(qn("c:holeSize"))
    if hole is None:
        hole = etree.SubElement(plot._element, qn("c:holeSize"))
    hole.set("val", "62")
    _text(s, dx + 0.15, by + 1.5, 2.3, 0.6, [[(f"{total}", {"size": 22, "bold": True})], [("CVs", {"size": 10,
                                            "color": MUTED})]], align=PP_ALIGN.CENTER, spacing=0.95)
    for i, (lab, n, col) in enumerate((("Shortlist", n_short, GREEN), ("Review", n_review, AMBER),
                                       ("Reject", n_reject, RED))):
        yy = by + 1.0 + i * 0.55
        _box(s, dx + 2.6, yy + 0.08, 0.14, 0.14, fill=col, shape=MSO_SHAPE.OVAL)
        _text(s, dx + 2.85, yy, dw - 3.0, 0.5, [[(f"{n}", {"bold": True, "size": 15}),
                                                 (f"  {lab}", {"color": TEXT2, "size": 11})],
                                                [(f"{pct(n):.0f}%", {"color": MUTED, "size": 9.5})]],
              spacing=0.95)

    # ============================================================ 3 scores
    s = prs.slides.add_slide(blank)
    _chrome(s, "Scores", f"Average score {avg:.0f} / 100 · {n_top} candidates scored 90 or more",
            "Score = skills × weight + experience × weight + education × weight, the same rules in rule and AI mode",
            period, 3, TOTAL)
    cy, chh = 2.05, 4.75
    lw = 7.9
    _card(s, MARGIN, cy, lw, chh, "Score distribution", "Number of candidates per 10-point band, coloured by outcome")
    bins = list(range(0, 100, 10))
    band = (df["total_score"].fillna(0).clip(0, 99.999) // 10 * 10).astype(int)
    counts = [int((band == b).sum()) for b in bins]
    majority = []
    for b in bins:
        st = df.loc[band == b, "status"].value_counts()
        majority.append(st.idxmax() if len(st) else "")
    cd = CategoryChartData()
    cd.categories = [f"{b}–{b + 9}" if b < 90 else "90–100" for b in bins]
    cd.add_series("Candidates", counts)
    ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(MARGIN + 0.2), Inches(cy + 0.9),
                            Inches(lw - 0.4), Inches(chh - 1.45), cd).chart
    _style_axes(ch, value_axis=False)
    ch.has_legend = False
    ser = ch.series[0]
    for pt, st in zip(ser.points, majority):
        pt.format.fill.solid()
        pt.format.fill.fore_color.rgb = rgb(STATUS.get(st, (BORDER2, ""))[0])
    _labels(ser, size=11)
    _gap(ch, 35)
    for i, (lab, col) in enumerate((("Mostly shortlisted", GREEN), ("Mostly review", AMBER), ("Mostly rejected", RED))):
        xx = MARGIN + 0.28 + i * 2.2
        _box(s, xx, cy + chh - 0.4, 0.13, 0.13, fill=col, shape=MSO_SHAPE.OVAL)
        _text(s, xx + 0.22, cy + chh - 0.45, 1.9, 0.25, lab, size=10, color=TEXT2)

    rx = MARGIN + lw + 0.25
    rw = W - MARGIN - rx
    parts = (("Skills", "skill_score", ACCENT), ("Experience", "experience_score", BLUE),
             ("Education", "education_score", GREEN))
    if multi_role:
        _card(s, rx, cy, rw, chh, "By role", "Shortlist rate and average score")
        grp = df.groupby("_role").agg(n=("candidate_id", "count"), short=("status", lambda x: (x == "Shortlist").sum()),
                                      avg=("total_score", "mean")).sort_values("n", ascending=False).head(3)
        for i, (role, r) in enumerate(grp.iterrows()):
            yy = cy + 0.95 + i * 0.72
            rate = r["short"] / r["n"] if r["n"] else 0
            _text(s, rx + 0.28, yy, rw - 1.5, 0.3, str(role), size=12, bold=True)
            _text(s, rx + rw - 1.3, yy, 1.02, 0.3, f"avg {r['avg']:.0f}", size=10.5, color=MUTED, align=PP_ALIGN.RIGHT)
            _box(s, rx + 0.28, yy + 0.33, rw - 0.56, 0.11, fill=BORDER, radius=0.055)
            _box(s, rx + 0.28, yy + 0.33, max(0.06, (rw - 0.56) * rate), 0.11, fill=GREEN, radius=0.055)
            _text(s, rx + 0.28, yy + 0.46, rw - 0.56, 0.22, f"{int(r['n'])} CVs · {int(r['short'])} shortlisted "
                  f"({rate:.0%})", size=9.5, color=TEXT2)
        top = cy + 0.95 + len(grp) * 0.72 + 0.1
        _box(s, rx + 0.28, top, rw - 0.56, 0.012, fill=BORDER, shape=MSO_SHAPE.RECTANGLE)
        _text(s, rx + 0.28, top + 0.15, rw - 0.56, 0.24, "AVERAGE OF EACH SCORE PART", size=9.5, bold=True,
              color=MUTED)
        step, y0 = 0.5, top + 0.5
    else:
        _card(s, rx, cy, rw, chh, "What drives the score", "Average of each part, 0–100")
        step, y0 = 0.95, cy + 1.05
    for i, (lab, col, color) in enumerate(parts):
        yy = y0 + i * step
        v = float(df[col].mean()) if total else 0
        _text(s, rx + 0.28, yy, 2.5, 0.28, lab, size=11.5 if multi_role else 12.5, bold=True)
        _text(s, rx + rw - 1.3, yy - 0.04, 1.02, 0.34, f"{v:.0f}", size=13 if multi_role else 18, bold=True,
              color=color, align=PP_ALIGN.RIGHT)
        bar_y = yy + (0.3 if multi_role else 0.42)
        _box(s, rx + 0.28, bar_y, rw - 0.56, 0.1, fill=BORDER, radius=0.05)
        _box(s, rx + 0.28, bar_y, max(0.06, (rw - 0.56) * v / 100), 0.1, fill=color, radius=0.05)

    # ============================================================ 4 skills
    s = prs.slides.add_slide(blank)
    have, miss = {}, {}
    for v in df["matched_skills"]:
        for sk in _split(v):
            have[sk] = have.get(sk, 0) + 1
    for v in df["missing_skills"]:
        for sk in _split(v):
            miss[sk] = miss.get(sk, 0) + 1
    skills = sorted(set(have) | set(miss), key=lambda k: have.get(k, 0), reverse=True)[:10]
    share = {k: have.get(k, 0) / total if total else 0 for k in skills}
    top_supply = skills[0] if skills else "–"
    top_gap = min(skills, key=lambda k: share[k]) if skills else "–"
    _chrome(s, "Skills", f"{top_supply} is the most common skill; {top_gap} is the biggest gap",
            "Share of candidates whose CV shows each skill in the job requirements", period, 4, TOTAL)
    lw = 8.3
    _card(s, MARGIN, cy, lw, chh, "Skill coverage", "% of all candidates · green 50%+, amber 25–49%, red below 25%")
    if skills:
        order = skills[::-1]
        cd = CategoryChartData()
        cd.categories = order
        cd.add_series("Share of candidates", [round(share[k], 3) for k in order])
        ch = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, Inches(MARGIN + 0.2), Inches(cy + 0.85),
                                Inches(lw - 0.4), Inches(chh - 1.0), cd).chart
        _style_axes(ch, size=11, value_axis=False)
        ch.has_legend = False
        ch.value_axis.maximum_scale = 1.12
        ch.value_axis.minimum_scale = 0
        ser = ch.series[0]
        for pt, k in zip(ser.points, order):
            v = share[k]
            pt.format.fill.solid()
            pt.format.fill.fore_color.rgb = rgb(GREEN if v >= 0.5 else AMBER if v >= 0.25 else RED)
        _labels(ser, size=10.5, fmt="0%")
        _gap(ch, 45)

    rx = MARGIN + lw + 0.25
    rw = W - MARGIN - rx
    for i, (head, skill, val, color, fill, note) in enumerate((
            ("STRONGEST SUPPLY", top_supply, share.get(top_supply, 0), GREEN, GREEN_BG,
             "of candidates already have it – a safe must-have."),
            ("BIGGEST GAP", top_gap, share.get(top_gap, 0), RED, RED_BG,
             "of candidates have it – train it on the job or widen sourcing."))):
        yy = cy + i * 1.75
        _box(s, rx, yy, rw, 1.55, fill=fill, radius=0.12)
        _text(s, rx + 0.28, yy + 0.2, rw - 0.5, 0.24, head, size=10, bold=True, color=color)
        _text(s, rx + 0.28, yy + 0.45, rw - 0.5, 0.36, skill, size=16, bold=True, color=INK)
        _text(s, rx + 0.28, yy + 0.85, rw - 0.5, 0.6, [[(f"{val:.0%} ", {"bold": True, "size": 14, "color": color}),
                                                         (note, {"size": 10.5, "color": TEXT2})]], spacing=1.05)
    _card(s, rx, cy + 3.5, rw, chh - 3.5)
    full = int((df["missing_skills"] == "").sum())
    _text(s, rx + 0.28, cy + 3.72, rw - 0.5, 1.0,
          [[(f"{full}", {"bold": True, "size": 20, "color": ACCENT})],
           [("candidates match every listed skill", {"size": 10.5, "color": TEXT2})]], spacing=1.0)

    rank = {"Invite": 0, "Hold": 1, "Reject": 2}
    pool = df.assign(_p=df["_decision"].map(rank).fillna(3)).sort_values(["_p", "total_score"], ascending=[True, False])
    pool = pool[pool["_decision"] != "Reject"]
    roster = pool.head(10)

    def photo_of(row):
        if blind or not resume_dir:
            return None
        return find_photo(Path(resume_dir) / str(row["file_name"]))

    # ============================================================ 5 top candidates (faces, not just numbers)
    s = prs.slides.add_slide(blank)
    top4 = roster.head(4)
    _chrome(s, "Top candidates", "Meet the strongest candidates this month",
            "Ranked by HR decision, then score · photos are read from the CVs and hidden in blind mode",
            period, 5, TOTAL)
    n_cards = max(1, len(top4))
    gap_x = 0.28
    cw = (W - 2 * MARGIN - gap_x * 3) / 4
    x0 = MARGIN + (W - 2 * MARGIN - (cw * n_cards + gap_x * (n_cards - 1))) / 2
    for i, (_, row) in enumerate(top4.iterrows()):
        x = x0 + i * (cw + gap_x)
        _card(s, x, cy, cw, chh)
        dec = row["_decision"]
        fg, bg_ = STATUS.get(dec, (MUTED, ALT))
        d = 1.55
        px_ = x + (cw - d) / 2
        _avatar_shape(s, px_, cy + 0.38, d, row["name"], photo_of(row), ring=fg, blind=blind)
        _text(s, x + 0.2, cy + 2.1, cw - 0.4, 0.36, row["name"] or "Unnamed candidate", size=16, bold=True,
              align=PP_ALIGN.CENTER)
        years = row["years_experience"]
        meta = " · ".join(v for v in (row["_role"] if multi_role else "", str(row["education_level"]),
                                      "" if pd.isna(years) else f"{float(years):.1f} yrs") if v)
        _text(s, x + 0.2, cy + 2.48, cw - 0.4, 0.28, meta, size=10.5, color=MUTED, align=PP_ALIGN.CENTER)
        _text(s, x + 0.2, cy + 2.85, cw - 0.4, 0.55,
              [[(f"{float(row['total_score']):.0f}", {"size": 30, "bold": True, "color": ACCENT}),
                (" / 100", {"size": 11, "color": MUTED})]], align=PP_ALIGN.CENTER)
        hit = _split(row["matched_skills"])
        skills = " · ".join(hit[:3]) + (f"  +{len(hit) - 3}" if len(hit) > 3 else "")
        _text(s, x + 0.2, cy + 3.42, cw - 0.4, 0.28, skills or "No listed skills found", size=10.5, color=TEXT2,
              align=PP_ALIGN.CENTER)
        miss = _split(row["missing_skills"])
        _text(s, x + 0.2, cy + 3.72, cw - 0.4, 0.28,
              ("Missing: " + ", ".join(miss[:2]) + (f" +{len(miss) - 2}" if len(miss) > 2 else "")) if miss
              else "Has every listed skill", size=9.5, color=RED if miss else GREEN, align=PP_ALIGN.CENTER)
        pill_w = 1.5
        pill = _box(s, x + (cw - pill_w) / 2, cy + chh - 0.68, pill_w, 0.38, fill=bg_, radius=0.19)
        tf = pill.text_frame
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p_ = tf.paragraphs[0]
        p_.alignment = PP_ALIGN.CENTER
        r_ = p_.add_run()
        r_.text = dec + (" · HR" if hr_set.loc[row.name] else "")
        r_.font.name, r_.font.size, r_.font.bold = FONT, Pt(11), True
        r_.font.color.rgb = rgb(fg)

    # ============================================================ 6 interview list
    s = prs.slides.add_slide(blank)
    _chrome(s, "Interview list", f"{n_invite} candidates to invite · top {len(roster)} shown",
            "HR decision first (Invite, then Hold), then by score · names marked * come from the file name",
            period, 6, TOTAL)
    cols = ["#", "Candidate", "Role" if multi_role else "Education", "Exp.", "Skills", "Score", "Decision"]
    widths = [0.55, 3.35, 2.1 if multi_role else 1.55, 0.95, 2.35, 1.15, 1.6]
    scale = (W - 2 * MARGIN) / sum(widths)
    widths = [w_ * scale for w_ in widths]
    rows = len(roster) + 1
    row_h = 0.42
    tbl = s.shapes.add_table(rows, len(cols), Inches(MARGIN), Inches(cy), Inches(W - 2 * MARGIN),
                             Inches(row_h * rows)).table
    tbl.first_row = True
    tbl.horz_banding = False
    tbl_pr = tbl._tbl.tblPr
    style = tbl_pr.find(qn("a:tableStyleId"))
    if style is not None:  # no built-in style: we colour every cell ourselves
        style.text = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"
    for i, w_ in enumerate(widths):
        tbl.columns[i].width = Emu(int(Inches(w_)))
    for r in range(rows):
        tbl.rows[r].height = Inches(row_h)

    def cell(r, c, txt, color=INK, bold=False, size=11, fill=SURFACE, align=PP_ALIGN.LEFT):
        ce = tbl.cell(r, c)
        ce.fill.solid()
        ce.fill.fore_color.rgb = rgb(fill)
        ce.vertical_anchor = MSO_ANCHOR.MIDDLE
        ce.margin_left = ce.margin_right = Inches(0.12)
        ce.margin_top = ce.margin_bottom = Inches(0.03)
        tf = ce.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.alignment = align
        p.text = ""
        run = p.add_run()
        run.text = txt
        run.font.name, run.font.size, run.font.bold = FONT, Pt(size), bold
        run.font.color.rgb = rgb(color)

    centre = {0, 3, 4, 5, 6}
    for c, h in enumerate(cols):
        cell(0, c, h.upper(), color=MUTED, bold=True, size=9.5, fill=ALT,
             align=PP_ALIGN.CENTER if c in centre else PP_ALIGN.LEFT)
    for r, (_, row) in enumerate(roster.iterrows(), start=1):
        fill = SURFACE if r % 2 else ALT
        hit, gap = len(_split(row["matched_skills"])), len(_split(row["missing_skills"]))
        years = row["years_experience"]
        dec = row["_decision"]
        fg, bg_ = STATUS.get(dec, (MUTED, ALT))
        flagged = any(k in row["flags"] for k in ("Missing email", "Missing phone", "duplicate"))
        name = row["name"] or "Unnamed candidate"
        vals = [str(r), name + ("  ⚠" if flagged else ""),
                row["_role"] if multi_role else str(row["education_level"]),
                "–" if pd.isna(years) else f"{float(years):.1f} y", f"{hit} / {hit + gap}",
                f"{float(row['total_score']):.1f}", dec + (" · HR" if hr_set.loc[row.name] else "")]
        for c, v in enumerate(vals):
            cell(r, c, v, fill=bg_ if c == 6 else fill, bold=c in (1, 5, 6),
                 color=fg if c == 6 else (ACCENT if c == 5 else (MUTED if c == 0 else INK)),
                 align=PP_ALIGN.CENTER if c in centre else PP_ALIGN.LEFT, size=11)
        tbl.cell(r, 1).margin_left = Inches(0.56)  # room for the small photo
        d = 0.32
        _avatar_shape(s, MARGIN + widths[0] + 0.12, cy + r * row_h + (row_h - d) / 2, d, row["name"],
                      photo_of(row), ring=fg, blind=blind, small=True)
    note = "⚠ = missing email or phone, or a possible duplicate – check before sending the invitation."
    if inferred:
        note += f"   * {inferred} name(s) taken from the CV file name."
    _text(s, MARGIN, min(cy + row_h * rows + 0.18, H - 0.85), W - 2 * MARGIN, 0.3, note, size=10, color=MUTED)

    # ============================================================ 7 data quality & next steps
    s = prs.slides.add_slide(blank)
    miss_email = int((df["email"].astype(str).str.strip().isin(["", "nan"])).sum())
    miss_phone = int((df["phone"].astype(str).str.strip().isin(["", "nan"])).sum())
    ai_n = int(df["parse_mode"].astype(str).str.lower().str.startswith("ai").sum())
    fallback = int(df["parse_mode"].astype(str).str.contains("fallback", case=False).sum())
    issues = miss_email + miss_phone + dups
    _chrome(s, "Data quality & next steps",
            "Ready to send" if issues == 0 else f"{issues} details to check before the letters go out",
            "CVPilot flags missing information instead of guessing it", period, 7, TOTAL)
    lw = 6.6
    _card(s, MARGIN, cy, lw, chh, "Checks")
    checks = [
        ("Email found", miss_email, f"{miss_email} CVs without an email address"),
        ("Phone found", miss_phone, f"{miss_phone} CVs without a phone number"),
        ("No duplicate applications", dups, f"{dups} possible duplicates"),
        ("Names read from the CV", inferred, f"{inferred} names taken from the file name"),
        ("AI used where needed", fallback, f"{ai_n} CVs read by AI" + (f", {fallback} fell back to rules"
                                                                         if fallback else "")
         if ai_n or fallback else "Rule engine only – AI was off"),
    ]
    for i, (head, bad, detail) in enumerate(checks):
        yy = cy + 0.75 + i * 0.78
        ok = bad == 0
        col, fill = (GREEN, GREEN_BG) if ok else (AMBER, AMBER_BG)
        dot = _box(s, MARGIN + 0.3, yy, 0.42, 0.42, fill=fill, shape=MSO_SHAPE.OVAL)
        tf = dot.text_frame
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r_ = p.add_run()
        r_.text = "✓" if ok else "!"
        r_.font.name, r_.font.size, r_.font.bold = FONT, Pt(13), True
        r_.font.color.rgb = rgb(col)
        _text(s, MARGIN + 0.9, yy - 0.02, lw - 1.2, 0.26, head, size=12.5, bold=True)
        _text(s, MARGIN + 0.9, yy + 0.24, lw - 1.2, 0.24, detail if not ok or i == 4 else "All good",
              size=10.5, color=TEXT2 if not ok else MUTED)

    rx = MARGIN + lw + 0.25
    rw = W - MARGIN - rx
    _box(s, rx, cy, rw, chh, fill=DARK, radius=0.12)
    _text(s, rx + 0.35, cy + 0.3, rw - 0.7, 0.3, "NEXT STEPS", size=11, bold=True, color=ACCENT_LIGHT)
    steps = [
        (f"Send {n_invite} interview invitations", "Word letters are generated from the same Excel."),
        (f"Decide on {n_review} candidates in review", "Fill HR Decision (Invite / Reject / Hold) in the Excel."),
        (f"Fix {issues} missing details" if issues else "Archive this month's batch",
         "Check the yellow cells before anything is sent." if issues else "Keep the Excel for the audit trail."),
    ]
    for i, (head, sub) in enumerate(steps):
        yy = cy + 0.85 + i * 1.22
        num = _box(s, rx + 0.35, yy, 0.46, 0.46, fill=ACCENT, shape=MSO_SHAPE.OVAL)
        tf = num.text_frame
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r_ = p.add_run()
        r_.text = str(i + 1)
        r_.font.name, r_.font.size, r_.font.bold = FONT, Pt(13), True
        r_.font.color.rgb = rgb("FFFFFF")
        _text(s, rx + 1.0, yy - 0.02, rw - 1.3, 0.34, head, size=15, bold=True, color="FFFFFF")
        _text(s, rx + 1.0, yy + 0.36, rw - 1.3, 0.5, sub, size=11, color=DARK_MUTED)

    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    prs.save(out)
    return str(out)


if __name__ == "__main__":
    import sys

    print(make_report(sys.argv[1], sys.argv[2] if len(sys.argv) > 2 else "recruitment_report.pptx"))
