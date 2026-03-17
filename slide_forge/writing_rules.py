"""
Writing rules enforcement for slide-forge.

Validates and cleans text to ensure it meets editorial standards before
any text reaches a slide. Both the AI analyst and AI designer run their
output through these checks before returning.
"""
from __future__ import annotations

import re

# ---------------------------------------------------------------------------
# Rule definitions
# ---------------------------------------------------------------------------

BANNED_WORDS: list[str] = [
    "delve",
    "dive into",
    "deep dive",
    "landscape",
    "ecosystem",
    "leverage",
    "utilise",
    "utilize",
    "facilitate",
    "holistic",
    "robust",
    "cutting-edge",
    "game-changing",
    "groundbreaking",
    "it's worth noting",
    "it is worth noting",
    "it's important to note",
    "it is important to note",
    "interestingly",
    "notably",
    "significantly",
    "in terms of",
    "with respect to",
    "in the context of",
    "moving forward",
    "going forward",
    "key takeaway",
    "actionable insights",
    "actionable insight",
    "synergy",
    "paradigm",
    "best-in-class",
    "empower",
    "unlock",
    "harness",
    "let's take a look",
    "let us take a look",
    "let's explore",
    "let us explore",
    "as we can see",
    "innovative",
    "streamline",
]

# Each entry: (regex_pattern, human-readable message)
BANNED_PATTERNS: list[tuple[str, str]] = [
    (
        r"\bThis (demonstrates|suggests|highlights|indicates|shows|reveals|underscores)\b",
        "Avoid starting sentences with 'This [verb]'",
    ),
    (r"—", "Em dash not allowed; use a comma, colon or full stop instead"),
    (r"–", "En dash not allowed; use a comma, colon or full stop instead"),
    (r"\.\.\.", "Ellipsis not allowed"),
    (r"\butilize\b", "Use 'use' instead of 'utilize'"),
]


# ---------------------------------------------------------------------------
# Public API
# ---------------------------------------------------------------------------


def check_text(text: str) -> list[str]:
    """Return a list of violation messages found in *text*.

    An empty list means the text is clean.
    """
    if not text:
        return []

    violations: list[str] = []
    lower = text.lower()

    for word in BANNED_WORDS:
        if word.lower() in lower:
            violations.append(f"Banned word/phrase: '{word}'")

    for pattern, message in BANNED_PATTERNS:
        if re.search(pattern, text, re.IGNORECASE):
            violations.append(message)

    return violations


def clean_text(text: str) -> str:
    """Replace em/en dashes and ellipses with acceptable alternatives.

    Other violations (banned words, sentence patterns) are not automatically
    fixable and are left for re-generation. Returns the cleaned text.
    """
    if not text:
        return text
    # Em dash: replace surrounding spaces too, then normalise to ", "
    text = re.sub(r"\s*—\s*", ", ", text)
    # En dash
    text = re.sub(r"\s*–\s*", ", ", text)
    # Ellipsis
    text = re.sub(r"\.\.\.", ".", text)
    return text


def validate_presentation_plan(plan: object) -> list[str]:
    """Check all text fields in a PresentationPlan. Returns all violations found."""
    return _check_dataclass(plan)


def validate_slide_design(spec: object) -> list[str]:
    """Check all text fields in a SlideDesignSpec. Returns all violations found."""
    return _check_dataclass(spec)


# ---------------------------------------------------------------------------
# Internal helpers
# ---------------------------------------------------------------------------


def _collect_strings(obj: object) -> list[str]:
    """Recursively collect every string value inside a dataclass tree."""
    texts: list[str] = []
    if not hasattr(obj, "__dataclass_fields__"):
        return texts
    for field_name in obj.__dataclass_fields__:  # type: ignore[attr-defined]
        value = getattr(obj, field_name, None)
        if isinstance(value, str):
            texts.append(value)
        elif isinstance(value, list):
            for item in value:
                if isinstance(item, str):
                    texts.append(item)
                elif hasattr(item, "__dataclass_fields__"):
                    texts.extend(_collect_strings(item))
        elif hasattr(value, "__dataclass_fields__"):
            texts.extend(_collect_strings(value))
    return texts


def _check_dataclass(obj: object) -> list[str]:
    violations: list[str] = []
    for text in _collect_strings(obj):
        violations.extend(check_text(text))
    return violations
