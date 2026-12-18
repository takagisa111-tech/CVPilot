"""Rule-based CV parsing (no AI needed).

Owner: C.
extract_text(path)        -> plain text from .docx / .pdf / .txt
extract_fields(text)      -> name, email, phone, education, years ...
match_skills(text, cfg)   -> skills found, using the synonym dictionary

Handles English and Chinese CVs and common date styles:
  "Jan 2020 - Present", "2019 – 2021", "03/2020 - 05/2023", "2020.03 - 2023.05", "2020年3月 至今"
"""

import re
import unicodedata
from datetime import date
from pathlib import Path

from .schema import EDU_LEVELS


class ParseError(Exception):
    """Raised when a file cannot be read."""


# ---------------------------------------------------------------- text
def extract_text(path) -> str:
    path = Path(path)
    ext = path.suffix.lower()
    try:
        if ext == ".docx":
            import docx

            doc = docx.Document(str(path))
            parts = [p.text for p in doc.paragraphs]
            for table in doc.tables:  # many CV templates put everything in tables
                for row in table.rows:
                    seen = []
                    for cell in row.cells:  # merged cells repeat; keep each once
                        if cell.text not in seen:
                            seen.append(cell.text)
                    parts.append(" | ".join(seen))
            for section in doc.sections:  # name/contact often sit in the header
                parts = [p.text for p in section.header.paragraphs] + parts
            text = "\n".join(parts)
        elif ext == ".pdf":
            import pdfplumber

            with pdfplumber.open(str(path)) as pdf:
                # x_tolerance 1.5 (default 3): tightly kerned PDFs otherwise glue words
                # together ("MScBusiness", "WORKEXPERIENCE") and fields go missing
                text = "\n".join((page.extract_text(x_tolerance=1.5) or "") for page in pdf.pages)
        elif ext == ".txt":
            raw = path.read_bytes()
            for enc in ("utf-8", "gbk", "latin-1"):  # gbk: Chinese Windows files
                try:
                    text = raw.decode(enc)
                    break
                except UnicodeDecodeError:
                    continue
        else:
            raise ParseError(f"Unsupported file type: {ext}")
    except ParseError:
        raise
    except Exception as exc:  # corrupt, encrypted or locked file
        raise ParseError(f"Cannot open file ({type(exc).__name__})") from exc

    text = normalize_text(text)
    if len(text.strip()) < 20:
        raise ParseError("No readable text (scanned PDF or empty file?)")
    return text


def normalize_text(text: str) -> str:
    """Unify full-width characters, ligatures (ﬁ), odd spaces and line endings."""
    text = unicodedata.normalize("NFKC", text)
    text = text.replace("\r\n", "\n").replace("\r", "\n").replace("​", "")
    text = re.sub(r"[ ]*\t[ \t]*| {3,}", " | ", text)  # two-column layouts: keep the column boundary
    return re.sub(r"[ ]+", " ", text)


# ---------------------------------------------------------------- patterns
EMAIL_RE = re.compile(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}")
PHONE_LABEL_RE = re.compile(
    r"(?:phone|mobile|tel|contact|hp|cell|电话|手机)\s*(?:no\.?|number)?\s*[:.：]?\s*(\(?\+?\d[\d\s\-()]{6,18}\d)", re.I)
PHONE_SG_RE = re.compile(r"(?<!\d)(?:\+65[\s-]?)?[689]\d{3}[\s-]?\d{4}(?!\d)")
PHONE_CN_RE = re.compile(r"(?<!\d)(?:\+86[\s-]?)?1[3-9]\d[\s-]?\d{4}[\s-]?\d{4}(?!\d)")
PHONE_INTL_RE = re.compile(r"\+\d{1,3}[\s-]?\d[\d\s-]{6,14}\d")
NAME_LABEL_RE = re.compile(
    r"^\s*(?:full\s+name|candidate(?:\s+name)?|applicant(?:\s+name)?|name|姓名|候选人)\s*[:：\-–]\s*(.+)$",
    re.I | re.M)
TRAILING_ID_RE = re.compile(r"(?:\s+[#(\[]?(?:id|no\.?|ref)?\s*[A-Za-z]{0,3}\d[\w\-/]*[)\]]?)+\s*$", re.I)
CJK_NAME_RE = re.compile(r"^[一-鿿]{2,4}$")

EDU_PATTERNS = [  # highest first; CJK terms need no word boundary
    ("PhD", re.compile(r"\b(ph\.?\s?d|doctor of philosophy|doctorate|d\.phil)\b|博士", re.I)),
    ("Master", re.compile(
        r"\b(master'?s?|m\.?sc|mba|m\.eng|meng|m\.?phil|ms in|ma in)\b|m\.s\.(?!\w)|硕士|研究生", re.I)),
    ("Bachelor", re.compile(
        r"\b(bachelor'?s?|b\.?sc|b\.eng|beng|bba|b\.?com|honours degree|bs in|ba in|undergraduate degree)\b"
        r"|b\.s\.(?!\w)|b\.a\.(?!\w)|本科|学士", re.I)),
    ("Diploma", re.compile(r"\b(diploma|polytechnic|associate degree)\b|大专|专科", re.I)),
]

MONTHS = "jan feb mar apr may jun jul aug sep oct nov dec".split()
_MONTH = r"jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec"
PRESENT_WORDS = r"present|now|current|currently|today|ongoing|date|至今|现在|今"


def _date_token(i: int) -> str:
    """One date: 'Mar 2020', '03/2020', '2020.03', '2020-03', '2020年3月' or '2020'."""
    return (
        rf"(?:(?P<mon{i}>{_MONTH})[a-z]*\.?\s*|(?P<mm{i}>\d{{1,2}})\s*[/.]\s*)?"
        rf"(?P<yr{i}>(?:19|20)\d{{2}})(?:\s*[./年-]\s*(?P<mmb{i}>\d{{1,2}})(?!\d)\s*月?)?"
    )


RANGE_RE = re.compile(
    _date_token(1) + r"\s*(?:-|–|—|~|to|until|至)\s*(?:" + _date_token(2) + rf"|(?P<present>{PRESENT_WORDS}))",
    re.I,
)
EXPLICIT_YEARS_RE = [
    re.compile(r"(\d{1,2}(?:\.\d)?)\s*\+?\s*(?:years?|yrs?)(?:\s+of)?(?:\s+\w+){0,3}?\s+experience", re.I),
    re.compile(r"experience\s*[:：]?\s*(\d{1,2}(?:\.\d)?)\s*\+?\s*(?:years?|yrs?)", re.I),
    re.compile(r"(\d{1,2}(?:\.\d)?)\s*年(?:以上)?(?:工作|相关)?经验"),
]

HEADING_EXP = re.compile(
    r"^(?:(?:work|professional|employment|career|relevant|industry)\s+)?"
    r"(?:experience|history|employment|internships?)\b|^(?:工作|实习|职业)(?:经历|经验)", re.I)
HEADING_EDU = re.compile(r"^(?:education|academic|qualifications?)\b|^教育(?:背景|经历)", re.I)
HEADING_OTHER = re.compile(
    r"^(?:skills?|technical skills|projects?|certifications?|languages?|summary|profile|objective|interests"
    r"|awards|achievements|activities|leadership|references|publications"
    r"|extra[\s-]?curriculars?|co[\s-]?curriculars?|volunteer(?:ing)?|competitions?)\b|^(?:项目|技能|证书|自我评价|获奖|课外活动)", re.I)
NAME_STOPWORDS = {
    "resume", "curriculum", "vitae", "cv", "profile", "summary", "contact", "page", "personal", "details",
    "information", "objective", "experience", "education", "skills", "address",
}


# ---------------------------------------------------------------- fields
def _clean_name_candidate(line: str) -> str:
    """'Marcus Tan 24' -> 'Marcus Tan'; 'Applicant - Priya Nair (ID 0042)' -> 'Priya Nair';
    'MARCUS TAN | Data Analyst' -> 'MARCUS TAN' (first column only)."""
    m = NAME_LABEL_RE.match(line)
    if m:
        line = m.group(1)
    line = line.split("|")[0].strip()
    line = TRAILING_ID_RE.sub("", line).strip(" ,;:-–")
    # 'Wei, Chen' / 'Tan, Marcus' -> drop the comma, keep the order as written
    if re.fullmatch(r"[A-Za-z][A-Za-z'.\-]*\s*,\s*[A-Za-z][A-Za-z'.\- ]*", line):
        line = re.sub(r"\s*,\s*", " ", line)
    return line


def _looks_like_name(line: str) -> bool:
    if CJK_NAME_RE.match(line.replace(" ", "")):
        return True
    if any(ch.isdigit() for ch in line) or "@" in line or "http" in line.lower():
        return False
    words = line.split()
    if not 2 <= len(words) <= 5 or len(line) > 45:
        return False
    if any(w.lower().strip(".:,") in NAME_STOPWORDS for w in words):
        return False
    return all(re.match(r"^[A-Za-z][A-Za-z'.\-]*$", w) for w in words)


def _format_name(line: str) -> str:
    if CJK_NAME_RE.match(line.replace(" ", "")):
        return line.replace(" ", "")
    return line.title() if line.isupper() else line


def _find_name(text: str) -> str:
    for m in NAME_LABEL_RE.finditer(text):
        cand = _clean_name_candidate(m.group(0))
        if cand and _looks_like_name(cand):
            return _format_name(cand)[:60]
    for raw in [ln.strip() for ln in text.splitlines() if ln.strip()][:8]:
        cand = _clean_name_candidate(raw)
        if cand and _looks_like_name(cand):
            return _format_name(cand)
    return ""


FILE_NOISE_RE = re.compile(r"(?i)(?<![a-z])(cv|resume|curriculum|vitae|final|updated|copy|draft|english|chinese|v\d+)(?![a-z])"
                           r"|个人简历|求职简历|简历|履历|中文|英文|最终版|最新版")


def name_from_filename(file_name: str) -> str:
    """Best guess of a person's name from a CV file name, or "".
    'CV_012_Marcus_Tan.docx' -> 'Marcus Tan'; 'marcus_tan_resume.pdf' -> 'Marcus Tan';
    'CV_D_陈思远_中文简历.txt' -> '陈思远'."""
    stem = FILE_NOISE_RE.sub(" ", Path(file_name).stem)
    parts = [p for p in re.split(r"[_\-\s.()\[\]]+", stem) if p and not any(ch.isdigit() for ch in p)]
    for p in parts:
        if CJK_NAME_RE.match(p):
            return p
    words = [p for p in parts if re.fullmatch(r"[A-Za-z][A-Za-z']+", p)]
    capitalised = [w for w in words if w[0].isupper()]
    for group in (capitalised, words):
        if 2 <= len(group) <= 4 and not any(w.lower() in NAME_STOPWORDS for w in group):
            return " ".join(w if (w[0].isupper() and not w.isupper()) else w.capitalize() for w in group)
    return ""


def _find_phone(text: str) -> str:
    for regex in (PHONE_LABEL_RE, PHONE_SG_RE, PHONE_CN_RE, PHONE_INTL_RE):
        for m in regex.finditer(text):
            value = (m.group(1) if regex is PHONE_LABEL_RE else m.group(0)).strip()
            digits = re.sub(r"\D", "", value)
            if 8 <= len(digits) <= 15 and not RANGE_RE.fullmatch(value):
                return value
    return ""


def _find_education(text: str):
    lines = text.splitlines()
    for level, regex in EDU_PATTERNS:
        for line in lines:
            if regex.search(line):
                return level, line.strip()[:120]
    return "Unknown", ""


def _month(m, i):
    if m.group(f"mon{i}"):
        return MONTHS.index(m.group(f"mon{i}")[:3].lower()) + 1
    for key in (f"mm{i}", f"mmb{i}"):
        if m.group(key) and 1 <= int(m.group(key)) <= 12:
            return int(m.group(key))
    return 1


def _ranges_in(lines):
    spans = []
    today = date.today()
    now = today.year + (today.month - 1) / 12
    for line in lines:
        for m in RANGE_RE.finditer(line):
            start = int(m.group("yr1")) + (_month(m, 1) - 1) / 12
            if m.group("present"):
                end = now
            else:
                end = int(m.group("yr2")) + (_month(m, 2) - 1) / 12
            if start < end <= now + 0.1 and end - start < 50:
                spans.append((start, end))
    return spans


def _merge_years(spans) -> float:
    """Total years covered, counting overlapping jobs once."""
    total, cur_s, cur_e = 0.0, None, None
    for s, e in sorted(spans):
        if cur_e is None or s > cur_e:
            if cur_e is not None:
                total += cur_e - cur_s
            cur_s, cur_e = s, e
        else:
            cur_e = max(cur_e, e)
    if cur_e is not None:
        total += cur_e - cur_s
    return round(total, 1)


def _find_years(text: str):
    """Years of work experience: date ranges in the experience section first,
    then an explicit 'X years of experience' statement. None if unknown."""
    section, exp_lines, loose_lines = None, [], []
    for raw in text.splitlines():
        line = raw.strip()
        if not line:
            continue
        if len(line) <= 40:
            if HEADING_EXP.match(line):
                section = "exp"
                continue
            if HEADING_EDU.match(line):
                section = "edu"
                continue
            if HEADING_OTHER.match(line):
                section = "other"
                continue
        if section == "exp":
            exp_lines.append(line)
        elif section is None and not any(p.search(line) for _, p in EDU_PATTERNS):
            loose_lines.append(line)

    spans = _ranges_in(exp_lines) or _ranges_in(loose_lines)
    if spans:
        return _merge_years(spans)
    for regex in EXPLICIT_YEARS_RE:
        m = regex.search(text)
        if m:
            return float(m.group(1))
    return None


def extract_fields(text: str) -> dict:
    text = normalize_text(text)
    email = EMAIL_RE.search(text)
    level, edu_line = _find_education(text)
    return {
        "name": _find_name(text),
        "email": email.group(0) if email else "",
        "phone": _find_phone(text),
        "education": edu_line,
        "education_level": level,
        "years_experience": _find_years(text),
    }


# ---------------------------------------------------------------- skills
_TERM_CACHE = {}


def _term_regex(term: str):
    if term not in _TERM_CACHE:
        t = re.escape(term.lower())
        if re.search(r"[一-鿿]", term):  # Chinese terms: plain substring
            _TERM_CACHE[term] = re.compile(t)
        else:
            _TERM_CACHE[term] = re.compile(r"(?<![a-z0-9])" + t + r"(?![a-z0-9])")
    return _TERM_CACHE[term]


def match_skills(text: str, cfg) -> list:
    """Return configured skill names found in text (name or any synonym)."""
    low = normalize_text(text).lower()
    return [s.name for s in cfg.skills if any(_term_regex(t).search(low) for t in s.terms)]


def edu_rank(level: str) -> int:
    return EDU_LEVELS.get(level, -1)
