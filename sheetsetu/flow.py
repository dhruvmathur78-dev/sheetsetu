"""Phone-first step-flow logic (Update 7).

Pure helpers, no Streamlit import, so the navigation rules are unit
testable: when to auto-advance after data loads, and which step is
next/previous. The Streamlit layer (app.py) owns session state; these
functions only decide.
"""
from __future__ import annotations

STEPS = [
    "1 · Upload",
    "2 · Clean",
    "3 · Formula Builder",
    "4 · Connect Sheets",
    "5 · Pivot & Charts",
    "6 · Insights & Templates",
    "7 · Export",
]

# Short Hinglish names for the big main-area next/previous buttons.
STEP_SHORT = {
    "1 · Upload": "Upload",
    "2 · Clean": "Clean",
    "3 · Formula Builder": "Formula Builder",
    "4 · Connect Sheets": "Connect Sheets",
    "5 · Pivot & Charts": "Pivot & Charts",
    "6 · Insights & Templates": "Insights",
    "7 · Export": "Export",
}

CLEAN_STEP = STEPS[1]


def next_step(step: str) -> str | None:
    """Step after `step`, or None on the last step / unknown step."""
    try:
        idx = STEPS.index(step)
    except ValueError:
        return None
    return STEPS[idx + 1] if idx + 1 < len(STEPS) else None


def prev_step(step: str) -> str | None:
    """Step before `step`, or None on the first step / unknown step."""
    try:
        idx = STEPS.index(step)
    except ValueError:
        return None
    return STEPS[idx - 1] if idx > 0 else None


def should_auto_advance(loaded_id: str | None, advanced_for: str | None) -> bool:
    """True exactly once per newly loaded data source.

    `loaded_id` identifies what was just loaded (e.g. "sample" or
    "upload:<name>:<size>"); `advanced_for` remembers the id we already
    auto-advanced for. Returning to Step 1 with the same file still in
    the uploader must NOT yank the user forward again, while loading a
    different file (or the sample again after a file) must advance.
    """
    if not loaded_id:
        return False
    return loaded_id != advanced_for
