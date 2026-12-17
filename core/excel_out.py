"""Master Excel table builder for CVPilot (Owner: D).

Features:
- Schema-locked 20-column Candidates master sheet + dynamic Summary dashboard sheet
- Intelligent candidate name fallback from CV filename / email while preserving yellow
  audit highlighting & provenance flags (no silent data fabrication)
- Blind Review Mode PII redaction (masks name, email, phone, and filename)
- Excel Data Validation dropdown + dynamic Conditional Formatting on HR Decision
- Multi-role, multi-month cohort, and duplicate submission awareness in Summary sheet
"""

from datetime import datetime
from pathlib import Path
import re
import pandas as pd
from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

COLUMNS_SPEC = [
    ("candidate_id", "ID", 10),
    ("file_name", "CV File", 26),
    ("name", "Candidate Name", 20),
    ("email", "Email", 26),
    ("phone", "Phone", 18),
    ("education", "Education Detail", 34),
    ("education_level", "Education Level", 16),
    ("years_experience", "Years Exp.", 12),
    ("matched_skills", "Matched Skills", 28),
    ("missing_skills", "Missing Skills", 26),
    ("skill_score", "Skill Score", 12),
    ("experience_score", "Exp. Score", 12),
    ("education_score", "Edu. Score", 12),
    ("total_score", "Total Score", 13),
    ("rank", "Rank", 8),
    ("status", "System Status", 15),
    ("flags", "Flags", 32),
    ("ai_comment", "AI Comment", 34),
    ("parse_mode", "Parse Mode", 16),
    ("hr_decision", "HR Decision", 15),
]

STATUS_FILLS = {
    "Shortlist": PatternFill("solid", fgColor="D8DCC7"),  # Sage green
    "Review": PatternFill("solid", fgColor="F5E6C8"),     # Warm amber
    "Reject": PatternFill("solid", fgColor="F2D5CE"),     # Soft terracotta
}
YELLOW_FLAG_FILL = PatternFill("solid", fgColor="FFF3B0")
HEADER_FILL = PatternFill("solid", fgColor="8A3E24")      # Terracotta brand
SUBHEADER_FILL = PatternFill("solid", fgColor="F4EEE2")   # Warm sand
ZEBRA_FILL = PatternFill("solid", fgColor="FBF8F1")       # Cream card

THIN_SIDE = Side(style="thin", color="D6CFC2")
CELL_BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)

_NOISE_TOKENS = {
    "cv", "resume", "curriculum", "vitae", "profile", "final", "updated",
    "new", "v1", "v2", "v3", "en", "cn", "zh", "draft", "copy", "doc",
    "简历", "个人简历", "求职简历", "未命名", "未命名简历", "最终版", "最新版", "修改版", "新建文档", "应聘",
}


def infer_candidate_name(row: dict) -> tuple[str, bool]:
    """Return (resolved_name, was_inferred).

    If C's parser extracted a valid name, keep it untouched.
    Otherwise infer a readable name from `file_name` (e.g., CV_024_Marcus_Tan_24.txt -> Marcus Tan)
    or `email` username so HR sheets and monthly reports never show blank rows.
    """
    raw_name = str(row.get("name", "") or "").strip()
    if raw_name and raw_name.lower() not in {"unknown", "none", "nan", "n/a", "-"}:
        return raw_name, False

    fname = str(row.get("file_name", "") or "").strip()
    if fname:
        stem = Path(fname).stem
        # Strip leading/trailing IDs and noise words (e.g., CV_024_Marcus_Tan_24 -> Marcus Tan)
        tokens = re.split(r"[_\-\s\.]+", stem)
        cleaned = []
        for tok in tokens:
            if not tok:
                continue
            if tok.lower() in _NOISE_TOKENS:
                continue
            if re.fullmatch(r"\d+", tok):
                continue
            if re.fullmatch(r"c\d{2,4}", tok.lower()):
                continue
            cleaned.append(tok)
        if cleaned:
            candidate = " ".join(cleaned)
            # Preserve Chinese characters cleanly or title-case Latin names
            if re.search(r"[\u4e00-\u9fff]", candidate):
                candidate = re.sub(r"\s+", "", candidate)
                for nw in ("个人简历", "求职简历", "未命名简历", "未命名", "最终版", "最新版", "修改版", "新建文档", "简历", "应聘"):
                    candidate = candidate.replace(nw, "")
            else:
                candidate = " ".join(w.capitalize() for w in candidate.split())
            if len(candidate) >= 2:
                return candidate, True

    email = str(row.get("email", "") or "").strip()
    if "@" in email:
        local = email.split("@", 1)[0]
        parts = [p for p in re.split(r"[._\-]+", local) if p and not p.isdigit()]
        if parts and not re.fullmatch(r"cand\d*", parts[0].lower()):
            return " ".join(p.capitalize() for p in parts[:3]), True

    return "", False


def _detect_batch_month(df: pd.DataFrame, fallback_path=None) -> str:
    """Detect YYYY-MM reporting period from data columns, filenames, or output path."""
    for col in ("month", "batch_month", "application_date", "screened_date", "date"):
        if col in df.columns:
            vals = df[col].dropna().astype(str).str.strip()
            for v in vals:
                m = re.search(r"(20\d{2})[-_/]?(0[1-9]|1[0-2])", v)
                if m:
                    return f"{m.group(1)}-{m.group(2)}"
    if "file_name" in df.columns:
        for v in df["file_name"].dropna().astype(str):
            m = re.search(r"(20\d{2})[-_](0[1-9]|1[0-2])", v)
            if m:
                return f"{m.group(1)}-{m.group(2)}"
    if fallback_path:
        m = re.search(r"(20\d{2})[-_]?(0[1-9]|1[0-2])", Path(fallback_path).name)
        if m:
            return f"{m.group(1)}-{m.group(2)}"
    return datetime.now().strftime("%Y-%m")


def _apply_blind_mask(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    for idx, row in out.iterrows():
        cid = str(row.get("candidate_id", f"C{idx+1:03d}"))
        orig_name = str(row.get("name", "") or "").strip()
        orig_email = str(row.get("email", "") or "").strip()
        orig_phone = str(row.get("phone", "") or "").strip()
        orig_file = str(row.get("file_name", "") or "").strip()

        out.at[idx, "name"] = f"Candidate {cid}"
        if "email" in out.columns:
            out.at[idx, "email"] = "[REDACTED]" if orig_email else ""
        if "phone" in out.columns:
            out.at[idx, "phone"] = "[REDACTED]" if orig_phone else ""
        if "file_name" in out.columns:
            ext = Path(orig_file).suffix or ".cv"
            out.at[idx, "file_name"] = f"{cid}_masked{ext}"

        # Also scrub any accidental PII (name/email/phone/filename) inside AI comments
        if "ai_comment" in out.columns:
            comment = str(out.at[idx, "ai_comment"] or "")
            if comment:
                if orig_email:
                    comment = comment.replace(orig_email, "[REDACTED]")
                if orig_phone:
                    comment = comment.replace(orig_phone, "[REDACTED]")
                if orig_file:
                    comment = comment.replace(orig_file, f"{cid}_masked")
                    stem = Path(orig_file).stem
                    if len(stem) >= 4:
                        comment = re.sub(re.escape(stem), f"Candidate {cid}", comment, flags=re.I)
                if orig_name and not re.match(r"^Candidate\s+C\d+$", orig_name, re.I):
                    comment = re.sub(re.escape(orig_name), f"Candidate {cid}", comment, flags=re.I)
                    for part in re.split(r"[\s_\-]+", orig_name):
                        if len(part) >= 3 and part.lower() not in {"the", "and", "for", "with", "from"}:
                            comment = re.sub(r"\b" + re.escape(part) + r"\b", f"Candidate {cid}", comment, flags=re.I)
                out.at[idx, "ai_comment"] = comment
    return out


def write_excel(
    df: pd.DataFrame,
    path,
    blind: bool = False,
    job_title: str = "",
    batch_month: str = "",
) -> str:
    """Export ranked candidates DataFrame to a formatted 2-sheet Excel workbook."""
    out_path = Path(path)
    out_path.parent.mkdir(parents=True, exist_ok=True)

    raw_df = df.copy() if df is not None else pd.DataFrame()
    period_label = batch_month.strip() or _detect_batch_month(raw_df, out_path)

    # Preserve optional multi-role / multi-month columns for Summary analytics before locking 20 cols
    role_series = None
    for rcol in ("job_title", "role", "position"):
        if rcol in raw_df.columns and raw_df[rcol].astype(str).str.strip().ne("").any():
            role_series = raw_df[rcol].fillna("").astype(str).str.strip()
            break

    month_series = None
    for mcol in ("month", "batch_month", "application_date", "screened_date"):
        if mcol in raw_df.columns and raw_df[mcol].astype(str).str.strip().ne("").any():
            month_series = (
                raw_df[mcol]
                .fillna("")
                .astype(str)
                .str.extract(r"(20\d{2}[-_/]?(?:0[1-9]|1[0-2]))")[0]
                .fillna("")
                .str.replace(r"^(20\d{2})[_/]?(0[1-9]|1[0-2])$", r"\1-\2", regex=True)
            )
            break

    work = raw_df.copy()
    for key, _, _ in COLUMNS_SPEC:
        if key not in work.columns:
            work[key] = ""
    work = work[[k for k, _, _ in COLUMNS_SPEC]].fillna("")

    # Resolve missing names intelligently before blind masking, while recording audit flag
    inferred_rows = set()
    for idx, row in work.iterrows():
        resolved_name, was_inferred = infer_candidate_name(row.to_dict())
        if resolved_name:
            work.at[idx, "name"] = resolved_name
        if was_inferred:
            inferred_rows.add(idx)
            parts = [p.strip() for p in str(work.at[idx, "flags"]).split(";") if p.strip()]
            parts = [p for p in parts if p.lower() != "missing name"]
            if not any("name inferred" in p.lower() for p in parts):
                parts.append("Name inferred from file")
            work.at[idx, "flags"] = "; ".join(parts)

    if blind and not work.empty:
        work = _apply_blind_mask(work)

    wb = Workbook()
    ws = wb.active
    ws.title = "Candidates"
    ws.views.sheetView[0].showGridLines = True

    # Title banner (Row 1)
    title_text = f"CVPilot Candidate Screening Master Table — {job_title or 'Open Role'} ({period_label})"
    if blind:
        title_text += " [BLIND REVIEW MODE]"
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(COLUMNS_SPEC))
    tcell = ws.cell(1, 1, title_text)
    tcell.font = Font(name="Calibri", size=14, bold=True, color="1C1B18")
    tcell.fill = SUBHEADER_FILL
    tcell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 30

    # Subtitle metadata (Row 2)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(COLUMNS_SPEC))
    scell = ws.cell(
        2,
        1,
        f"Period: {period_label}  |  Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')}  |  "
        f"Total CVs: {len(work)}  |  Yellow = missing information requiring HR check; use Column T dropdown to override HR Decision.",
    )
    scell.font = Font(name="Calibri", size=10, italic=True, color="5A554C")
    scell.fill = SUBHEADER_FILL
    scell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 20

    # Column headers (Row 3)
    header_row = 3
    ws.row_dimensions[header_row].height = 32
    for col_idx, (_, header_label, width) in enumerate(COLUMNS_SPEC, start=1):
        cell = ws.cell(header_row, col_idx, header_label)
        cell.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = CELL_BORDER
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    # Helpful HR guidance comment on HR Decision header (T3)
    hr_hdr = ws.cell(header_row, 20)
    hr_hdr.comment = Comment(
        "HR Override Workflow:\n"
        "• Select Invite / Reject / Hold from dropdown.\n"
        "• Leave blank to follow System Status automatically\n"
        "  (Shortlist -> Invite, Reject -> Reject, Review -> Hold).",
        "CVPilot",
    )

    # Data rows (Row 4+)
    start_data_row = 4
    num_cols = {"years_experience", "skill_score", "experience_score", "education_score", "total_score", "rank"}
    center_cols = {
        "candidate_id", "education_level", "years_experience", "skill_score",
        "experience_score", "education_score", "total_score", "rank",
        "status", "parse_mode", "hr_decision",
    }

    for r_offset, (orig_idx, row) in enumerate(work.iterrows()):
        r_num = start_data_row + r_offset
        long_txt = max(len(str(row.get("flags", ""))), len(str(row.get("ai_comment", ""))), len(str(row.get("matched_skills", ""))))
        ws.row_dimensions[r_num].height = 38 if long_txt > 42 else 32
        flags_str = str(row.get("flags", "")).strip()
        row_fill = ZEBRA_FILL if r_offset % 2 == 1 else PatternFill("solid", fgColor="FFFFFF")

        for col_idx, (key, _, _) in enumerate(COLUMNS_SPEC, start=1):
            val = row[key]
            if key in num_cols and val != "":
                try:
                    val = int(float(val)) if key == "rank" else round(float(val), 1)
                except (ValueError, TypeError):
                    pass

            cell = ws.cell(r_num, col_idx, val)
            cell.font = Font(name="Calibri", size=10, color="1C1B18")
            cell.fill = row_fill
            cell.border = CELL_BORDER
            cell.alignment = Alignment(
                horizontal="center" if key in center_cols else "left",
                vertical="center",
                wrap_text=(key in {"matched_skills", "missing_skills", "flags", "ai_comment", "education"}),
            )

            # Highlight genuinely missing critical info in yellow (resolved/inferred names stay clean)
            flag_tokens = [p.strip() for p in flags_str.split(";") if p.strip()]
            has_risk_flag = any(p.lower() != "name inferred from file" for p in flag_tokens)
            if key == "name" and str(val).strip() in ("", "Unknown", "(name not found)"):
                cell.fill = YELLOW_FLAG_FILL
            elif key in {"email", "phone", "education_level"} and (
                str(val).strip() in ("", "Unknown") or f"Missing {key}" in flags_str
            ):
                cell.fill = YELLOW_FLAG_FILL
            elif key == "flags" and flags_str:
                if has_risk_flag:
                    cell.fill = YELLOW_FLAG_FILL
                    cell.font = Font(name="Calibri", size=10, bold=True, color="7A4F01")
                else:
                    cell.font = Font(name="Calibri", size=9.5, italic=True, color="5A554C")
            elif key == "status" and str(val) in STATUS_FILLS:
                cell.fill = STATUS_FILLS[str(val)]
                cell.font = Font(name="Calibri", size=10, bold=True, color="1C1B18")
            elif key == "total_score":
                cell.font = Font(name="Calibri", size=10, bold=True, color="8A3E24")

    end_data_row = max(start_data_row, start_data_row + len(work) - 1)
    ws.freeze_panes = f"D{start_data_row}"
    ws.auto_filter.ref = f"A{header_row}:{get_column_letter(len(COLUMNS_SPEC))}{end_data_row}"

    # Dropdown validation + dynamic conditional formatting on HR Decision (Column T = 20)
    t_range = f"T{start_data_row}:T{max(end_data_row + 20, 50)}"
    dv = DataValidation(type="list", formula1='"Invite,Reject,Hold"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(t_range)

    ws.conditional_formatting.add(
        t_range,
        CellIsRule(operator="equal", formula=['"Invite"'], fill=STATUS_FILLS["Shortlist"],
                   font=Font(name="Calibri", size=10, bold=True, color="2E3B10")),
    )
    ws.conditional_formatting.add(
        t_range,
        CellIsRule(operator="equal", formula=['"Reject"'], fill=STATUS_FILLS["Reject"],
                   font=Font(name="Calibri", size=10, bold=True, color="7A1F14")),
    )
    ws.conditional_formatting.add(
        t_range,
        CellIsRule(operator="equal", formula=['"Hold"'], fill=STATUS_FILLS["Review"],
                   font=Font(name="Calibri", size=10, bold=True, color="7A4F01")),
    )

    # ==========================================================================
    # Sheet 2: Summary (Formula-driven KPIs + Multi-Role / Multi-Month Breakdown)
    # ==========================================================================
    ws_sum = wb.create_sheet(title="Summary")
    ws_sum.views.sheetView[0].showGridLines = True
    ws_sum.column_dimensions["A"].width = 32
    ws_sum.column_dimensions["B"].width = 20
    ws_sum.column_dimensions["C"].width = 38

    ws_sum.merge_cells("A1:C1")
    st = ws_sum.cell(1, 1, f"Recruitment Funnel & Score Summary — {job_title or 'Open Role'} ({period_label})")
    st.font = Font(name="Calibri", size=14, bold=True, color="1C1B18")
    st.fill = SUBHEADER_FILL
    st.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_sum.row_dimensions[1].height = 30

    headers_sum = ["Metric", "Value", "Notes / Formula Source"]
    ws_sum.row_dimensions[3].height = 24
    for idx, h in enumerate(headers_sum, start=1):
        c = ws_sum.cell(3, idx, h)
        c.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        c.fill = HEADER_FILL
        c.alignment = Alignment(horizontal="center" if idx == 2 else "left", vertical="center")
        c.border = CELL_BORDER

    last_r = start_data_row + len(work) - 1
    if len(work) > 0:
        metrics = [
            ("Total Screened Submissions", f"=COUNTA(Candidates!A{start_data_row}:A{last_r})", "All parsed CV submissions"),
            ("Duplicate Re-applications", f'=COUNTIF(Candidates!Q{start_data_row}:Q{last_r},"*duplicate*")', "Flagged multi-round/repeat entries"),
            ("Unique Candidates (Est.)", "=B4-B5", "Total submissions minus flagged duplicates"),
            ("Shortlist Count", f'=COUNTIF(Candidates!P{start_data_row}:P{last_r},"Shortlist")', "System Status = Shortlist"),
            ("Review Count", f'=COUNTIF(Candidates!P{start_data_row}:P{last_r},"Review")', "System Status = Review"),
            ("Reject Count", f'=COUNTIF(Candidates!P{start_data_row}:P{last_r},"Reject")', "System Status = Reject"),
            ("Shortlist Conversion Rate", "=IF(B4>0,B7/B4,0)", "Shortlist / Total Screened"),
            ("Average Total Score", f"=AVERAGE(Candidates!N{start_data_row}:N{last_r})", "Mean weighted score (0-100)"),
            ("Highest Total Score", f"=MAX(Candidates!N{start_data_row}:N{last_r})", "Top candidate score"),
            ("Flagged CVs Count", f'=COUNTIF(Candidates!Q{start_data_row}:Q{last_r},"?*")', "Missing contact, inferred name, or duplicate"),
            ("HR Invited", f'=COUNTIF(Candidates!T{start_data_row}:T{last_r},"Invite")', "Approved for interview"),
            ("HR Rejected", f'=COUNTIF(Candidates!T{start_data_row}:T{last_r},"Reject")', "Rejected after HR review"),
            ("HR On Hold", f'=COUNTIF(Candidates!T{start_data_row}:T{last_r},"Hold")', "Held for next round / backup"),
        ]
    else:
        metrics = [("Total Screened Submissions", 0, "No candidates available")]

    cur_row = 4
    for offset, (m_label, formula_val, note) in enumerate(metrics):
        r = cur_row + offset
        ws_sum.row_dimensions[r].height = 26
        c1 = ws_sum.cell(r, 1, m_label)
        c2 = ws_sum.cell(r, 2, formula_val)
        c3 = ws_sum.cell(r, 3, note)
        c1.font = Font(name="Calibri", size=10, bold=True, color="1C1B18")
        c2.font = Font(name="Calibri", size=11, bold=True, color="8A3E24")
        c3.font = Font(name="Calibri", size=10, color="5A554C")
        c2.alignment = Alignment(horizontal="center", vertical="center")
        if "Rate" in m_label:
            c2.number_format = "0.0%"
        elif "Score" in m_label:
            c2.number_format = "0.0"
        for c in (c1, c2, c3):
            c.border = CELL_BORDER
            if offset % 2 == 1:
                c.fill = ZEBRA_FILL

    cur_row += len(metrics) + 2

    # Optional Multi-Role Breakdown block if multiple roles exist
    if role_series is not None and role_series[role_series != ""].nunique() >= 2:
        ws_sum.cell(cur_row, 1, "Multi-Role Breakdown").font = Font(name="Calibri", size=12, bold=True, color="1C1B18")
        cur_row += 1
        for idx, h in enumerate(["Role / Position", "Screened CVs", "Shortlist Rate & Avg Score"], start=1):
            c = ws_sum.cell(cur_row, idx, h)
            c.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
            c.fill = HEADER_FILL
            c.border = CELL_BORDER
        cur_row += 1
        tmp_r = work.copy()
        tmp_r["_role"] = role_series.values
        tmp_r["_score"] = pd.to_numeric(tmp_r["total_score"], errors="coerce").fillna(0)
        for role_name, grp in tmp_r[tmp_r["_role"] != ""].groupby("_role"):
            sl_rate = (grp["status"] == "Shortlist").mean() * 100
            avg_s = grp["_score"].mean()
            ws_sum.cell(cur_row, 1, role_name).border = CELL_BORDER
            ws_sum.cell(cur_row, 2, len(grp)).border = CELL_BORDER
            ws_sum.cell(cur_row, 3, f"Shortlist: {sl_rate:.1f}%  |  Avg Score: {avg_s:.1f}").border = CELL_BORDER
            cur_row += 1
        cur_row += 1

    # Optional Multi-Month Cohort Breakdown block if multiple months exist
    if month_series is not None and month_series[month_series != ""].nunique() >= 2:
        ws_sum.cell(cur_row, 1, "Monthly Cohort Trend").font = Font(name="Calibri", size=12, bold=True, color="1C1B18")
        cur_row += 1
        for idx, h in enumerate(["Application Month", "Screened CVs", "Shortlist Rate & Avg Score"], start=1):
            c = ws_sum.cell(cur_row, idx, h)
            c.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
            c.fill = HEADER_FILL
            c.border = CELL_BORDER
        cur_row += 1
        tmp_m = work.copy()
        tmp_m["_month"] = month_series.values
        tmp_m["_score"] = pd.to_numeric(tmp_m["total_score"], errors="coerce").fillna(0)
        for m_label, grp in sorted(tmp_m[tmp_m["_month"] != ""].groupby("_month")):
            sl_rate = (grp["status"] == "Shortlist").mean() * 100
            avg_s = grp["_score"].mean()
            ws_sum.cell(cur_row, 1, m_label).border = CELL_BORDER
            ws_sum.cell(cur_row, 2, len(grp)).border = CELL_BORDER
            ws_sum.cell(cur_row, 3, f"Shortlist: {sl_rate:.1f}%  |  Avg Score: {avg_s:.1f}").border = CELL_BORDER
            cur_row += 1

    wb.save(out_path)
    return str(out_path)


def read_candidates(path) -> pd.DataFrame:
    """Read the Candidates sheet back (after HR edits) with the contract column names.

    Needed by letters.py (B) and any module that reads the reviewed workbook.
    Skips the title row above the header, maps display headers back to field keys.
    """
    raw = pd.read_excel(path, sheet_name="Candidates", header=None, dtype=str)
    header_idx = 0
    for idx in range(min(6, len(raw))):
        values = {str(v).strip() for v in raw.iloc[idx].tolist()}
        if "ID" in values or "candidate_id" in values:
            header_idx = idx
            break
    df = pd.read_excel(path, sheet_name="Candidates", header=header_idx, dtype=str).fillna("")
    label_to_key = {label: key for key, label, _ in COLUMNS_SPEC}
    df = df.rename(columns={c: label_to_key.get(str(c).strip(), str(c).strip()) for c in df.columns})
    for key, _, _ in COLUMNS_SPEC:
        if key not in df.columns:
            df[key] = ""
    df = df[df["candidate_id"].astype(str).str.strip() != ""]
    for col in ("total_score", "skill_score", "experience_score", "education_score", "rank"):
        df[col] = pd.to_numeric(df[col], errors="coerce")
    return df[[k for k, _, _ in COLUMNS_SPEC]].reset_index(drop=True)
