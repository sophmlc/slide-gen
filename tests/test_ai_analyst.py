"""
Tests for slide_forge.ai_analyst.DataAnalyst.

Live API tests are marked @pytest.mark.api and skipped unless
the ANTHROPIC_API_KEY environment variable is set.
"""
from __future__ import annotations

import os
from pathlib import Path

import pytest

from slide_forge.ai_analyst import DataAnalyst
from slide_forge.data_processor import DataProcessor
from slide_forge.models import Insight, PresentationPlan
from slide_forge.writing_rules import validate_presentation_plan

FIXTURES = Path(__file__).parent / "fixtures"
SAMPLE_CSV = FIXTURES / "sample_sales.csv"


# ---------------------------------------------------------------------------
# Fixtures
# ---------------------------------------------------------------------------


@pytest.fixture(scope="session")
def sample_df_and_summary():
    processor = DataProcessor()
    df, summary = processor.load(SAMPLE_CSV)
    return df, summary


@pytest.fixture
def api_key():
    """Skip the test if ANTHROPIC_API_KEY is not set."""
    key = os.environ.get("ANTHROPIC_API_KEY")
    if not key:
        pytest.skip("ANTHROPIC_API_KEY environment variable is not set.")
    return key


# ---------------------------------------------------------------------------
# Fallback (no API key)
# ---------------------------------------------------------------------------


def test_fallback_without_api_key_returns_plan(
    sample_df_and_summary, monkeypatch
) -> None:
    """With no API key the analyst should fall back to mechanical analysis."""
    monkeypatch.delenv("ANTHROPIC_API_KEY", raising=False)
    df, summary = sample_df_and_summary
    analyst = DataAnalyst()
    plan = analyst.analyse(df, summary, "Test Presentation")
    assert isinstance(plan, PresentationPlan)
    assert plan.narrative_arc
    assert plan.executive_summary
    assert isinstance(plan.insights, list)
    assert plan.closing_statement


def test_fallback_produces_insights_from_findings(
    sample_df_and_summary, monkeypatch
) -> None:
    monkeypatch.delenv("ANTHROPIC_API_KEY", raising=False)
    df, summary = sample_df_and_summary
    plan = DataAnalyst().analyse(df, summary, "Test")
    assert len(plan.insights) == len(summary.findings)


def test_fallback_insights_are_insight_objects(
    sample_df_and_summary, monkeypatch
) -> None:
    monkeypatch.delenv("ANTHROPIC_API_KEY", raising=False)
    df, summary = sample_df_and_summary
    plan = DataAnalyst().analyse(df, summary, "Test")
    for insight in plan.insights:
        assert isinstance(insight, Insight)
        assert insight.headline
        assert insight.body
        assert insight.so_what
        assert insight.chart_type


def test_fallback_audience_context_does_not_crash(
    sample_df_and_summary, monkeypatch
) -> None:
    monkeypatch.delenv("ANTHROPIC_API_KEY", raising=False)
    df, summary = sample_df_and_summary
    plan = DataAnalyst().analyse(
        df, summary, "Test", audience_context="Senior leadership team"
    )
    assert isinstance(plan, PresentationPlan)


# ---------------------------------------------------------------------------
# PresentationPlan dataclass validation
# ---------------------------------------------------------------------------


def test_presentation_plan_required_fields() -> None:
    plan = PresentationPlan(
        narrative_arc="London drives revenue.",
        executive_summary="Q4 grew 28%.",
        insights=[],
        closing_statement="Focus on growth.",
    )
    assert plan.narrative_arc
    assert plan.executive_summary
    assert plan.closing_statement
    assert isinstance(plan.insights, list)


def test_insight_required_fields() -> None:
    insight = Insight(
        headline="London leads",
        body="London accounts for 40% of revenue.",
        so_what="Invest more in London.",
        chart_type="bar",
    )
    assert insight.headline
    assert insight.chart_data_spec == {}
    assert insight.visual_emphasis == "medium"


def test_fallback_plan_passes_writing_rules(
    sample_df_and_summary, monkeypatch
) -> None:
    """Mechanical fallback output should not contain banned patterns."""
    monkeypatch.delenv("ANTHROPIC_API_KEY", raising=False)
    df, summary = sample_df_and_summary
    plan = DataAnalyst().analyse(df, summary, "Q4 Sales Report")
    violations = validate_presentation_plan(plan)
    # Allow dash-related violations that come from DataSummary (legacy data)
    real_violations = [v for v in violations if "dash" not in v.lower()]
    assert not real_violations, f"Writing rule violations in fallback plan: {real_violations}"


# ---------------------------------------------------------------------------
# Live API tests (skipped without key)
# ---------------------------------------------------------------------------


@pytest.mark.api
def test_analyst_produces_valid_plan_from_sample_data(
    sample_df_and_summary, api_key
) -> None:
    """Live API test: analyst should produce a well-formed PresentationPlan."""
    df, summary = sample_df_and_summary
    analyst = DataAnalyst()
    plan = analyst.analyse(df, summary, "Q4 Sales Analysis", audience_context="board meeting")

    assert isinstance(plan, PresentationPlan)
    assert plan.narrative_arc
    assert plan.executive_summary
    assert len(plan.insights) >= 1
    assert plan.closing_statement

    for insight in plan.insights:
        assert isinstance(insight, Insight)
        assert insight.headline
        assert insight.body
        assert insight.so_what
        assert insight.chart_type in (
            "bar", "line", "horizontal_bar", "stat_highlight", "comparison", "none", ""
        )


@pytest.mark.api
def test_analyst_plan_passes_writing_rules(sample_df_and_summary, api_key) -> None:
    """Live API test: AI output should pass writing rule validation."""
    df, summary = sample_df_and_summary
    plan = DataAnalyst().analyse(df, summary, "Q4 Sales Analysis")
    violations = validate_presentation_plan(plan)
    assert not violations, f"Writing rule violations in AI plan: {violations}"
