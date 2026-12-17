"""Remove a candidate's name from free text (AI comments, JD-match summaries).

Owner: C.
Used by the engine (AI text never carries the real name) and by the GUI in blind mode.
"""

import re

GENERIC = "the candidate"
GENERIC_ZH = "该候选人"


def redact_name(text: str, name: str, replacement: str = GENERIC) -> str:
    """Replace the full name, each name part and possessives ("Tan's") with a neutral phrase."""
    text = str(text or "")
    name = str(name or "").strip()
    if not text or not name:
        return text
    if replacement == GENERIC and re.search(r"[一-鿿]", text.replace(name, "")):
        replacement = GENERIC_ZH  # Chinese sentence -> Chinese wording
    parts = [name] + [p for p in re.split(r"[\s,.\-]+", name) if len(p) >= 2]
    for part in sorted(set(parts), key=len, reverse=True):
        if re.search(r"[一-鿿]", part):
            text = text.replace(part, replacement)
        else:
            text = re.sub(r"(?<![A-Za-z])" + re.escape(part) + r"(['’]s)?(?![A-Za-z])",
                          lambda m: replacement + ("'s" if m.group(1) else ""), text, flags=re.I)
    # "the candidate the candidate" -> "the candidate"; capitalise at sentence starts
    text = re.sub(rf"({re.escape(replacement)}\s+)+{re.escape(replacement)}", replacement, text, flags=re.I)
    text = re.sub(rf"(^|[.!?]\s+){re.escape(replacement)}",
                  lambda m: m.group(1) + replacement[0].upper() + replacement[1:], text)
    return text
