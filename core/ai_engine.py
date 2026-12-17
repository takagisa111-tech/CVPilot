"""Optional AI layer (DeepSeek). The product works fully without it.

Owner: C.
The AI reads the CV text and returns the SAME fields the rule parser returns,
plus a short comment. Scoring stays in scorer.py, so both modes are scored by
identical, transparent rules.

Reliability features
--------------------
* Cache    : results are cached per CV text + job skills (~/.cvpilot/ai_cache.json),
             so re-running after changing weights or thresholds is instant and free.
* Retry    : timeouts, rate limits (429) and server errors (5xx) are retried.
* Breaker  : after 3 failures in a row (or a rejected key) the AI is paused for
             the rest of the run, and every remaining CV uses the rule engine at once.
* Fallback : any AIError -> engine.py uses the rule result for that CV.

DeepSeek uses an OpenAI-compatible API:
  POST {base_url}/chat/completions   (base_url default https://api.deepseek.com)
API key: Settings page, or environment variable DEEPSEEK_API_KEY.
"""

import hashlib
import json
import os
import re
import threading
import time
from pathlib import Path

try:  # only the AI layer needs it; the rule engine must run without it
    import requests
except ImportError:  # pragma: no cover
    requests = None

from .parser import EMAIL_RE
from .schema import EDU_LEVELS

DEFAULT_AI_SETTINGS = {
    "api_key": "",
    "base_url": "https://api.deepseek.com",
    "model": "deepseek-flash",  # current DeepSeek name; deepseek-chat was retired in 2026
    "timeout": 60,
    "workers": 4,
    "retries": 2,
    "cache": True,
}
MAX_CV_CHARS = 12000
PROMPT_VERSION = "v3"   # bump when the prompt changes, so old cache entries are not reused
BREAKER_LIMIT = 3
CACHE_PATH = Path.home() / ".cvpilot" / "ai_cache.json"

_lock = threading.Lock()
_cache = None
_cache_dirty = False
stats = {}


class AIError(Exception):
    """Any failure in the AI layer. fatal=True means retrying is pointless (bad key)."""

    def __init__(self, msg, fatal=False):
        super().__init__(msg)
        self.fatal = fatal


# ---------------------------------------------------------------- settings & state
def _settings(ai_settings):
    s = dict(DEFAULT_AI_SETTINGS)
    s.update({k: v for k, v in (ai_settings or {}).items() if v not in (None, "")})
    if not s["api_key"]:
        s["api_key"] = os.environ.get("DEEPSEEK_API_KEY", "")
    return s


def is_configured(ai_settings) -> bool:
    return bool(_settings(ai_settings)["api_key"])


def reset_run_state():
    """Called by the engine at the start of every AI run."""
    with _lock:
        stats.clear()
        stats.update(calls=0, cache_hits=0, errors=0, tokens=0, consecutive=0, paused=False, pause_reason="")


reset_run_state()


def run_summary() -> str:
    s = stats
    parts = [f"{s['calls']} AI calls", f"{s['cache_hits']} from cache"]
    if s["tokens"]:
        parts.append(f"{s['tokens']:,} tokens")
    if s["errors"]:
        parts.append(f"{s['errors']} errors")
    if s["paused"]:
        parts.append("paused after errors – " + s["pause_reason"])
    return " · ".join(parts)


# ---------------------------------------------------------------- cache
def _load_cache():
    global _cache
    if _cache is None:
        try:
            _cache = json.loads(CACHE_PATH.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            _cache = {}
    return _cache


def save_cache():
    global _cache_dirty
    with _lock:
        if not _cache_dirty or _cache is None:
            return
        try:
            CACHE_PATH.parent.mkdir(parents=True, exist_ok=True)
            CACHE_PATH.write_text(json.dumps(_cache), encoding="utf-8")
            _cache_dirty = False
        except OSError:
            pass


def clear_cache():
    global _cache, _cache_dirty
    with _lock:
        _cache, _cache_dirty = {}, False
        try:
            CACHE_PATH.unlink()
        except OSError:
            pass


# ---------------------------------------------------------------- HTTP
def _chat(messages, s, max_tokens=800):
    """One chat completion with retries. Returns (parsed_json, tokens_used)."""
    if requests is None:
        raise AIError("The 'requests' package is not installed (pip install requests).", fatal=True)
    if not s["api_key"]:
        raise AIError("No DeepSeek API key (Settings page or DEEPSEEK_API_KEY).", fatal=True)
    url = s["base_url"].rstrip("/") + "/chat/completions"
    body = {
        "model": s["model"],
        "messages": messages,
        "temperature": 0,
        "max_tokens": max_tokens,
        "response_format": {"type": "json_object"},
        # thinking is on by default for deepseek-flash; extraction does not need it
        # (faster, cheaper, and avoids malformed JSON)
        "thinking": {"type": "disabled"},
    }
    headers = {"Authorization": f"Bearer {s['api_key']}", "Content-Type": "application/json"}
    attempts = 1 + max(0, int(s.get("retries", 2)))
    last = None
    for attempt in range(attempts):
        if attempt:
            time.sleep(min(8.0, 1.5 * 2 ** (attempt - 1)))
        try:
            resp = requests.post(url, headers=headers, json=body, timeout=float(s["timeout"]))
        except requests.Timeout:
            last = AIError(f"Timed out after {s['timeout']}s")
            continue
        except requests.RequestException as exc:
            last = AIError(f"Cannot reach {s['base_url']} ({type(exc).__name__})")
            continue
        if resp.status_code in (401, 403):
            raise AIError("API key rejected – check it in Settings.", fatal=True)
        if resp.status_code == 402:
            raise AIError("DeepSeek account has no balance left.", fatal=True)
        if resp.status_code == 429 or resp.status_code >= 500:
            last = AIError(f"DeepSeek busy (HTTP {resp.status_code})")
            continue
        if resp.status_code != 200:
            raise AIError(f"API error {resp.status_code}: {resp.text[:160]}")
        try:
            payload = resp.json()
            content = payload["choices"][0]["message"]["content"] or ""
            content = re.sub(r"^```(?:json)?|```$", "", content.strip(), flags=re.M).strip()
            tokens = int((payload.get("usage") or {}).get("total_tokens", 0))
            return json.loads(content), tokens
        except (KeyError, IndexError, ValueError, TypeError) as exc:
            last = AIError(f"Unexpected AI response ({type(exc).__name__})")
            continue
    raise last or AIError("AI call failed")


def test_connection(ai_settings):
    """Return (ok, message). Used by the Settings page."""
    s = _settings(ai_settings)
    s["retries"] = 0
    try:
        _chat([{"role": "user", "content": 'Reply with the JSON object {"ok": true}.'}], s, max_tokens=20)
        return True, f"Connected · model {s['model']}"
    except AIError as exc:
        return False, str(exc)


# ---------------------------------------------------------------- extraction
def _prompt(text: str, cfg) -> list:
    skills = "\n".join(
        f"- {s.name}" + (f" (also: {', '.join(s.synonyms)})" if s.synonyms else "") for s in cfg.skills
    )
    levels = " | ".join(k for k in EDU_LEVELS)
    system = (
        "You are an HR assistant that extracts facts from CVs written in English or Chinese. "
        "Only use information present in the CV; never guess. Answer with one JSON object, no prose."
    )
    user = f"""Job: {cfg.job_title}
Minimum experience: {cfg.min_years:g} years · Minimum education: {cfg.min_education}
Skills to check (use these exact names):
{skills}

Return JSON with keys:
"name": candidate full name or "",
"email": email or "",
"phone": phone number or "",
"education": the line describing the highest qualification, or "",
"education_level": one of {levels},
"years_experience": total years of paid work experience (count overlapping jobs once,
                    exclude study periods) as a number, or null if unclear,
"skills": list of skill names from the list above that the CV clearly demonstrates,
          including equivalent wording (e.g. "built dashboards in Power BI" -> "Power BI"),
"comment": one factual English sentence (max 35 words) on fit for this job: main strength and main gap.
           Refer to the person only as "the candidate": never write their name, email or phone in the comment.

CV:
\"\"\"
{text[:MAX_CV_CHARS]}
\"\"\""""
    return [{"role": "system", "content": system}, {"role": "user", "content": user}]


def _clean(data, cfg) -> dict:
    """Validate AI output so a bad answer can never break the schema."""
    if not isinstance(data, dict):
        raise AIError("AI did not return a JSON object.")
    names = {s.name.lower(): s.name for s in cfg.skills}
    raw_skills = data.get("skills") or []
    if isinstance(raw_skills, str):
        raw_skills = re.split(r"[;,]", raw_skills)
    skills = sorted({names[str(x).strip().lower()] for x in raw_skills if str(x).strip().lower() in names})

    level = str(data.get("education_level") or "Unknown").strip().title()
    level = {"Phd": "PhD", "Masters": "Master", "Bachelors": "Bachelor"}.get(level, level)
    if level not in EDU_LEVELS:
        level = "Unknown"

    years = data.get("years_experience")
    try:
        years = round(float(years), 1) if years not in (None, "") else None
        if years is not None and not 0 <= years <= 60:
            years = None
    except (TypeError, ValueError):
        years = None

    email = str(data.get("email") or "").strip()
    if email and not EMAIL_RE.fullmatch(email):
        email = ""
    phone = str(data.get("phone") or "").strip()[:30]
    if phone and len(re.sub(r"\D", "", phone)) < 8:
        phone = ""

    return {
        "name": str(data.get("name") or "").strip()[:60],
        "email": email,
        "phone": phone,
        "education": str(data.get("education") or "").strip()[:120],
        "education_level": level,
        "years_experience": years,
        "skills": skills,
        "comment": str(data.get("comment") or "").strip()[:300],
    }


def call_json(messages, ai_settings, cache_parts=None, max_tokens=800):
    """Shared AI call with cache, retries, stats and circuit breaker. Returns parsed JSON.

    cache_parts: anything JSON-serialisable that identifies the request (None = no cache).
    Used by ai_extract below and by jd_match.py.
    """
    global _cache_dirty
    s = _settings(ai_settings)
    key = None
    if cache_parts is not None and s.get("cache", True):
        spec = [PROMPT_VERSION, s["model"], cache_parts]
        key = hashlib.sha256(json.dumps(spec, ensure_ascii=False, sort_keys=True).encode("utf-8")).hexdigest()
        with _lock:
            hit = _load_cache().get(key)
            if hit is not None:
                stats["cache_hits"] += 1
        if hit is not None:
            return hit

    with _lock:
        if stats["paused"]:
            raise AIError(stats["pause_reason"])
    try:
        data, tokens = _chat(messages, s, max_tokens=max_tokens)
        if not isinstance(data, dict):
            raise AIError("AI did not return a JSON object.")
    except AIError as exc:
        with _lock:
            stats["errors"] += 1
            stats["consecutive"] += 1
            if exc.fatal or stats["consecutive"] >= BREAKER_LIMIT:
                stats["paused"], stats["pause_reason"] = True, str(exc)
        raise

    with _lock:
        stats["calls"] += 1
        stats["consecutive"] = 0
        stats["tokens"] += tokens
        if key:
            _load_cache()[key] = data
            _cache_dirty = True
    return data


def ai_extract(text: str, cfg, ai_settings) -> dict:
    """Return dict with the rule-parser keys + 'skills' + 'comment'. Raises AIError."""
    parts = ["extract", cfg.job_title, [(s.name, s.synonyms) for s in cfg.skills],
             cfg.min_years, cfg.min_education, text[:MAX_CV_CHARS]]
    data = call_json(_prompt(text, cfg), ai_settings, cache_parts=parts)
    return _clean(data, cfg)
