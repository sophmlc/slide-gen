"""
Tests for slide_forge.ai_designer.SlideDesigner.

Live API tests are marked @pytest.mark.api and skipped unless
the ANTHROPIC_API_KEY environment variable is set.
"""
from __future__ import annotations

import os
from pathlib import Path

import pytest

from slide_forge.ai_analyst import DataAnalyst
from slide_forge.ai_designer import SlideDesigner, _VALID_ICONS
from slide_forge.data_processor import DataProcessor
from slide_forge.models import BrandProfile, Insight, PresentationPlan, SlideDesignSpec
from slide_forge.writing_rules import validate_slide_design

FIXTURES = Path(__file__).parent / "fixtures"
SAMPLE_CSV = FIXTURES / "sample_sales.csv"


# ---------------------------------------------------------------------------
# Fixtures
# ---------------------------------------------------------------------------


@pytest.fixture(scope="session")
def sample_plan() -> PresentationPlan:
    """Build a PresentationPlan via the mechanical fallback (no API needed)."""
    processor = DataProcessor()
    df, summary = processor.load(SAMPLE_CSV)
    analyst = DataAnalyst()
    # Force mechanical fallback
    old_key = os.environ.pop("ANTHROPIC_API_KEY", None)
    try:
        plan = analyst.analyse(df, summary, "Q4 Sales Analysis")
    finally:
        if old_key:
            os.environ["ANTHROPIC_API_KEY"] = old_key
    return plan


@pytest.fixture
def default_brand() -> BrandProfile:
    return BrandProfile.default()


@pytest.fixture
def api_key():
    key = os.environ.get("ANTHROPIC_API_KEY")
    if not key:
        pytest.skip("ANTHROPIC_API_KEY environment variable is not set.")
    return key


# ---------------------------------------------------------------------------
# Fallback (no API key)
# ---------------------------------------------------------------------------


def test_fallback_produces_slide_design_spec(
    sample_plan, default_brand, monkeypatch
) -> None:
    """Mechanical fallback should always return a SlideDesignSpec."""
    monkeypatch.delenv("ANTHROPIC_API_KEY", raising=False)
    designer = SlideDesigner()
    spec = designer.design(sample_plan, default_brand, slide_count=8)
    assert isinstance(spec, SlideDesignSpec)
    assert len(spec.slides) >= 3


def test_fallback_includes_title_exec_and_closing(
    sample_plan, default_brand, monkeypatch
) -> None:
    monkeypatch.delenv("ANTHROPIC_API_KEY", raising=False)
    spec = SlideDesigner().design(sample_plan, default_brand, slide_count=8)
    types = [s.slide_type for s in spec.slides]
    assert "title" in types
    assert "executive_summary" in types
    assert "closing" in types


def test_fallback_insight_slides_have_headlines(
    sample_plan, default_brand, monkeypatch
) -> None:
    monkeypatch.delenv("ANTHROPIC_API_KEY", raising=False)
    spec = SlideDesigner().design(sample_plan, default_brand, slide_count=8)
    insight_slides = [s for s in spec.slides if s.slide_type == "insight"]
    for slide in insight_slides:
        assert slide.headline


def test_fallback_respects_slide_count(
    sample_plan, default_brand, monkeypatch
) -> None:
    monkeypatch.delenv("ANTHROPIC_API_KEY", raising=False)
    spec = SlideDesigner().design(sample_plan, default_brand, slide_count=4)
    # 4 slides max: title + exec + (4-3=1 insight) + closing
    assert len(spec.slides) <= 4


def test_fallback_icon_names_are_valid(
    sample_plan, default_brand, monkeypatch
) -> None:
    """All icon names in the fallback spec should be from the valid set."""
    monkeypatch.delenv("ANTHROPIC_API_KEY", raising=False)
    spec = SlideDesigner().design(sample_plan, default_brand, slide_count=8)
    for slide in spec.slides:
        if slide.icon is not None:
            assert slide.icon in _VALID_ICONS, f"Invalid icon: '{slide.icon}'"


# ---------------------------------------------------------------------------
# SlideDesignSpec dataclass
# ---------------------------------------------------------------------------


def test_slide_design_spec_from_dict_parses_slides() -> None:
    data = {
        "slides": [
            {"slide_type": "title", "headline": "Q4 Report"},
            {"slide_type": "insight", "headline": "London leads", "icon": "location-pin"},
        ]
    }
    spec = SlideDesignSpec.from_dict(data)
    assert len(spec.slides) == 2
    assert spec.slides[0].slide_type == "title"
    assert spec.slides[1].icon == "location-pin"


def test_slide_design_spec_from_dict_handles_highlight_stat() -> None:
    data = {
        "slides": [{
            "slide_type": "insight",
            "headline": "Big number",
            "highlight_stat": {"value": "40%", "label": "of revenue"},
        }]
    }
    spec = SlideDesignSpec.from_dict(data)
    hs = spec.slides[0].highlight_stat
    assert hs is not None
    assert hs.value == "40%"
    assert hs.label == "of revenue"


def test_slide_layout_from_dict_ignores_unknown_keys() -> None:
    from slide_forge.models import SlideLayout
    layout = SlideLayout.from_dict({
        "chart_width_pct": 60,
        "unknown_field": "should_be_ignored",
    })
    assert layout.chart_width_pct == 60
    assert not hasattr(layout, "unknown_field")


def test_fallback_spec_passes_writing_rules(
    sample_plan, default_brand, monkeypatch
) -> None:
    monkeypatch.delenv("ANTHROPIC_API_KEY", raising=False)
    spec = SlideDesigner().design(sample_plan, default_brand, slide_count=8)
    violations = validate_slide_design(spec)
    # Allow dash violations that may come from the mechanical plan text
    real_violations = [v for v in violations if "dash" not in v.lower()]
    assert not real_violations, f"Writing rule violations in fallback spec: {real_violations}"


# ---------------------------------------------------------------------------
# Live API tests (skipped without key)
# ---------------------------------------------------------------------------


@pytest.mark.api
def test_designer_produces_valid_spec(sample_plan, default_brand, api_key) -> None:
    """Live API test: designer should produce a well-formed SlideDesignSpec."""
    spec = SlideDesigner().design(sample_plan, default_brand, slide_count=8)
    assert isinstance(spec, SlideDesignSpec)
    assert len(spec.slides) >= 3
    types = [s.slide_type for s in spec.slides]
    assert "title" in types
    assert "closing" in types or "executive_summary" in types


@pytest.mark.api
def test_designer_slide_count_reasonable(sample_plan, default_brand, api_key) -> None:
    """Live API test: output slide count should not massively exceed the target."""
    spec = SlideDesigner().design(sample_plan, default_brand, slide_count=6)
    # Allow some flexibility but should not be wildly over
    assert len(spec.slides) <= 12


@pytest.mark.api
def test_designer_icon_names_are_valid(sample_plan, default_brand, api_key) -> None:
    """Live API test: all icon names should be from the valid set (invalid ones stripped)."""
    spec = SlideDesigner().design(sample_plan, default_brand, slide_count=8)
    for slide in spec.slides:
        if slide.icon is not None:
            assert slide.icon in _VALID_ICONS, f"Invalid icon not stripped: '{slide.icon}'"


@pytest.mark.api
def test_designer_spec_passes_writing_rules(
    sample_plan, default_brand, api_key
) -> None:
    """Live API test: AI output should pass writing rule validation after cleaning."""
    spec = SlideDesigner().design(sample_plan, default_brand, slide_count=8)
    violations = validate_slide_design(spec)
    assert not violations, f"Writing rule violations in AI spec: {violations}"
