"""
Tests for slide_forge.writing_rules.
"""
from __future__ import annotations

import pytest

from slide_forge.models import Insight, PresentationPlan, SlideDesignSpec, SlideSpec
from slide_forge.writing_rules import (
    check_text,
    clean_text,
    validate_presentation_plan,
    validate_slide_design,
)


# ---------------------------------------------------------------------------
# check_text — banned words
# ---------------------------------------------------------------------------


@pytest.mark.parametrize("word", [
    "delve",
    "leverage",
    "utilise",
    "utilize",
    "holistic",
    "robust",
    "cutting-edge",
    "game-changing",
    "groundbreaking",
    "innovative",
    "synergy",
    "paradigm",
    "best-in-class",
    "empower",
    "unlock",
    "harness",
    "moving forward",
    "going forward",
    "key takeaway",
    "actionable insights",
    "interestingly",
    "notably",
    "significantly",
    "in terms of",
    "with respect to",
    "in the context of",
    "landscape",
    "ecosystem",
    "it's worth noting",
    "it is worth noting",
])
def test_check_text_catches_banned_word(word: str) -> None:
    violations = check_text(f"We need to {word} the data.")
    assert violations, f"Expected a violation for banned word: '{word}'"


def test_check_text_catches_banned_word_case_insensitive() -> None:
    violations = check_text("We must LEVERAGE all available tools.")
    assert any("leverage" in v.lower() for v in violations)


# ---------------------------------------------------------------------------
# check_text — banned patterns
# ---------------------------------------------------------------------------


def test_check_text_catches_em_dash() -> None:
    violations = check_text("Revenue grew — and costs fell.")
    assert any("em dash" in v.lower() or "—" in v for v in violations)


def test_check_text_catches_en_dash() -> None:
    violations = check_text("Revenue grew – and costs fell.")
    assert any("en dash" in v.lower() or "–" in v for v in violations)


def test_check_text_catches_ellipsis() -> None:
    violations = check_text("More details to follow...")
    assert violations


def test_check_text_catches_this_demonstrates() -> None:
    violations = check_text("This demonstrates that London is growing.")
    assert violations


def test_check_text_catches_this_suggests() -> None:
    violations = check_text("This suggests a strong correlation.")
    assert violations


def test_check_text_catches_this_highlights() -> None:
    violations = check_text("This highlights the gap in performance.")
    assert violations


def test_check_text_catches_this_indicates() -> None:
    violations = check_text("This indicates a problem with the data.")
    assert violations


# ---------------------------------------------------------------------------
# check_text — clean text passes
# ---------------------------------------------------------------------------


def test_clean_text_passes_no_violations() -> None:
    clean = "London drove 40% of total revenue in Q4."
    violations = check_text(clean)
    assert not violations, f"Unexpected violations in clean text: {violations}"


def test_empty_string_returns_no_violations() -> None:
    assert check_text("") == []


def test_none_like_inputs() -> None:
    # Should not raise
    assert check_text("") == []


# ---------------------------------------------------------------------------
# clean_text
# ---------------------------------------------------------------------------


def test_clean_text_replaces_em_dash() -> None:
    result = clean_text("Revenue grew — costs fell.")
    assert "—" not in result
    assert "," in result or "." in result


def test_clean_text_replaces_en_dash() -> None:
    result = clean_text("Revenue grew – costs fell.")
    assert "–" not in result


def test_clean_text_replaces_ellipsis() -> None:
    result = clean_text("More to come...")
    assert "..." not in result


def test_clean_text_leaves_clean_text_unchanged() -> None:
    original = "London drove revenue in Q4."
    assert clean_text(original) == original


def test_clean_text_empty_string() -> None:
    assert clean_text("") == ""


def test_clean_text_handles_multiple_dashes() -> None:
    result = clean_text("A — B — C")
    assert "—" not in result


# ---------------------------------------------------------------------------
# validate_presentation_plan
# ---------------------------------------------------------------------------


def _make_clean_plan() -> PresentationPlan:
    return PresentationPlan(
        narrative_arc="London drives revenue growth.",
        executive_summary="Q4 revenue grew 28%, led by London and electronics.",
        insights=[
            Insight(
                headline="London is the growth engine",
                body="London accounts for 40% of total revenue.",
                so_what="Invest more in London marketing.",
                chart_type="bar",
                chart_data_spec={"y_column": "revenue"},
                visual_emphasis="high",
            )
        ],
        closing_statement="Focus investment on what's working.",
    )


def test_validate_presentation_plan_clean_returns_no_violations() -> None:
    plan = _make_clean_plan()
    violations = validate_presentation_plan(plan)
    assert not violations, f"Unexpected violations: {violations}"


def test_validate_presentation_plan_catches_banned_word_in_insight() -> None:
    plan = _make_clean_plan()
    plan.insights[0].body = "We need to leverage the data."
    violations = validate_presentation_plan(plan)
    assert violations


def test_validate_presentation_plan_catches_em_dash_in_summary() -> None:
    plan = _make_clean_plan()
    plan.executive_summary = "Revenue grew — costs fell."
    violations = validate_presentation_plan(plan)
    assert violations


def test_validate_presentation_plan_catches_violation_in_closing() -> None:
    plan = _make_clean_plan()
    plan.closing_statement = "Going forward, we should focus on growth."
    violations = validate_presentation_plan(plan)
    assert violations


# ---------------------------------------------------------------------------
# validate_slide_design
# ---------------------------------------------------------------------------


def _make_clean_spec() -> SlideDesignSpec:
    return SlideDesignSpec(slides=[
        SlideSpec(
            slide_type="insight",
            headline="London drives revenue",
            body="London accounts for 40% of revenue.",
            so_what="Invest more in London.",
        )
    ])


def test_validate_slide_design_clean_returns_no_violations() -> None:
    spec = _make_clean_spec()
    violations = validate_slide_design(spec)
    assert not violations, f"Unexpected violations: {violations}"


def test_validate_slide_design_catches_banned_word_in_headline() -> None:
    spec = _make_clean_spec()
    spec.slides[0].headline = "Leverage data to drive growth"
    violations = validate_slide_design(spec)
    assert violations


def test_validate_slide_design_catches_em_dash_in_body() -> None:
    spec = _make_clean_spec()
    spec.slides[0].body = "Revenue grew — costs fell."
    violations = validate_slide_design(spec)
    assert violations


def test_validate_slide_design_catches_violation_in_so_what() -> None:
    spec = _make_clean_spec()
    spec.slides[0].so_what = "Going forward, focus on London."
    violations = validate_slide_design(spec)
    assert violations
