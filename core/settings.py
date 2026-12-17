"""User settings stored in ~/.cvpilot/settings.json (never inside the project,
so the API key is not committed to GitHub).

Owner: E.
"""

import json
from pathlib import Path

from .ai_engine import DEFAULT_AI_SETTINGS

SETTINGS_PATH = Path.home() / ".cvpilot" / "settings.json"

DEFAULTS = {
    "use_ai": False,
    "blind_mode": False,
    "company": "Demo Company",
    "hr_contact": "HR Team",
    "output_dir": str(Path.home() / "CVPilot_output"),
    "config_path": "",
    "resume_dir": "",
    "watch_debounce": 3.0,
    "ai": dict(DEFAULT_AI_SETTINGS),
}


# sample data shipped with the project (tools/generate_test_data.py writes it)
SAMPLE_DIR = Path(__file__).resolve().parent.parent / "test_data"


def load_settings() -> dict:
    data = json.loads(json.dumps(DEFAULTS))  # deep copy
    try:
        saved = json.loads(SETTINGS_PATH.read_text(encoding="utf-8"))
        ai = saved.pop("ai", {})
        data.update(saved)
        data["ai"].update(ai)
    except (OSError, ValueError):
        pass
    # first start (or a moved folder): open on the sample job and CVs so the app works at once
    if not data.get("config_path") or not Path(data["config_path"]).exists():
        sample = SAMPLE_DIR / "job_config.xlsx"
        data["config_path"] = str(sample) if sample.exists() else ""
    if not data.get("resume_dir") or not Path(data["resume_dir"]).is_dir():
        sample = SAMPLE_DIR / "resumes"
        data["resume_dir"] = str(sample) if sample.is_dir() else ""
    return data


def save_settings(data: dict):
    SETTINGS_PATH.parent.mkdir(parents=True, exist_ok=True)
    SETTINGS_PATH.write_text(json.dumps(data, indent=2), encoding="utf-8")
