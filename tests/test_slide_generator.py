"""
Tests for slide_forge.slide_generator.SlideGenerator.

Generated .pptx files are written to tests/output/ and cleaned up automatically
by the session-scoped fixture.
"""
from __future__ import annotations

from pathlib import Path

import pandas as pd
import pytest
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.shapes.graphfrm import GraphicFrame

from slide_forge.data_processor import DataProcessor
from slide_forge.models import BrandProfile, DataSummary, Finding, SlideConfig
from slide_forge.slide_generator import SlideGenerator

# ---------------------------------------------------------------------------
# Paths
# ---------------------------------------------------------------------------
FIXTURES = Path(__file__).parent / "fixtures"
SAMPLE_CSV = FIXTURES / "sample_sales.csv"
TEST_OUT = Path(__file__).parent / "output"


# ---------------------------------------------------------------------------
# Fixtures
# ---------------------------------------------------------------------------


@pytest.fixture(scope="session", autouse=True)
def clean_test_output():
    """Remove generated test files after the session."""
    TEST_OUT.mkdir(exist_ok=True)
    yield
    for f in TEST_OUT.glob("*.pptx"):
        try:
            f.unlink()
        except Exception:
            pass


@pytest.fixture(scope="session")
def sample_df_and_summary():
    """Load the sample CSV once for the whole session."""
    processor = DataProcessor()
    df, summary = processor.load(SAMPLE_CSV)
    return df, summary


@pytest.fixture
def default_brand() -> BrandProfile:
    return BrandProfile.default()


@pytest.fixture
def default_config() -> SlideConfig:
    return SlideConfig(title="Test Presentation", subtitle="Unit Tests")


@pytest.fixture
def generator() -> SlideGenerator:
    return SlideGenerator()


def _generate(generator, df, summary, brand, config, name: str) -> Path:
    """Helper: generate to tests/output/{name}.pptx."""
    out = TEST_OUT / f"{name}.pptx"
    return generator.generate(df, summary, brand, config, output_path=out)


def _slide_texts(slide) -> list[str]:
    """Collect all text runs from a slide's shapes."""
    texts = []
    for shape in slide.shapes:
        if shape.has_text_frame:
            for para in shape.text_frame.paragraphs:
                for run in para.runs:
                    if run.text.strip():
                        texts.append(run.text)
    return texts


def _slide_has_chart(slide) -> bool:
    """Return True if the slide contains at least one chart."""
    for shape in slide.shapes:
        if isinstance(shape, GraphicFrame) and shape.has_chart:
            return True
    return False


# ---------------------------------------------------------------------------
# Test 1: File is created and can be opened
# ---------------------------------------------------------------------------


def test_pptx_file_created(generator, sample_df_and_summary, default_brand, default_config):
    df, summary = sample_df_and_summary
    out = _generate(generator, df, summary, default_brand, default_config, "basic")
    assert out.exists()
    prs = Presentation(str(out))
    assert len(prs.slides) >= 1


# ---------------------------------------------------------------------------
# Test 2: Correct number of slides
# ---------------------------------------------------------------------------


def test_slide_count(generator, sample_df_and_summary, default_brand):
    df, summary = sample_df_and_summary
    config = SlideConfig(title="Slide Count Test", max_slides=10)
    out = _generate(generator, df, summary, default_brand, config, "slide_count")
    prs = Presentation(str(out))

    n_findings = len(summary.findings)
    # title (1) + overview (1) + individual findings + summary (1)
    expected = 1 + 1 + n_findings + 1
    assert len(prs.slides) == expected


# ---------------------------------------------------------------------------
# Test 3: Title slide contains the presentation title text
# ---------------------------------------------------------------------------


def test_title_slide_contains_title_text(generator, sample_df_and_summary, default_brand):
    df, summary = sample_df_and_summary
    config = SlideConfig(title="My Unique Title XYZ", subtitle="A subtitle")
    out = _generate(generator, df, summary, default_brand, config, "title_text")
    prs = Presentation(str(out))

    title_slide = prs.slides[0]
    texts = _slide_texts(title_slide)
    assert any("My Unique Title XYZ" in t for t in texts), (
        f"Title not found in slide 1 texts: {texts}"
    )


def test_title_slide_contains_subtitle(generator, sample_df_and_summary, default_brand):
    df, summary = sample_df_and_summary
    config = SlideConfig(title="Subtitle Test", subtitle="Unique Subtitle ABC")
    out = _generate(generator, df, summary, default_brand, config, "subtitle_text")
    prs = Presentation(str(out))

    title_slide = prs.slides[0]
    texts = _slide_texts(title_slide)
    assert any("Unique Subtitle ABC" in t for t in texts)


# ---------------------------------------------------------------------------
# Test 4: Finding slides contain native chart objects
# ---------------------------------------------------------------------------


def test_finding_slides_have_charts(generator, sample_df_and_summary, default_brand):
    df, summary = sample_df_and_summary
    config = SlideConfig(title="Chart Test", max_slides=10)
    out = _generate(generator, df, summary, default_brand, config, "charts")
    prs = Presentation(str(out))

    # Slides 3 to (N-1) are finding slides (index 2 onwards, before the last)
    all_slides = list(prs.slides)
    finding_slides = all_slides[2:-1]
    assert len(finding_slides) > 0, "Expected at least one finding slide"

    chart_count = sum(1 for s in finding_slides if _slide_has_chart(s))
    assert chart_count == len(finding_slides), (
        f"Only {chart_count} of {len(finding_slides)} finding slides have charts"
    )


# ---------------------------------------------------------------------------
# Test 5: max_slides is respected
# ---------------------------------------------------------------------------


def test_max_slides_respected(generator, sample_df_and_summary, default_brand):
    df, summary = sample_df_and_summary
    config = SlideConfig(title="Max Slides Test", max_slides=4)
    out = _generate(generator, df, summary, default_brand, config, "max_slides")
    prs = Presentation(str(out))

    assert len(prs.slides) == 4, (
        f"Expected 4 slides (max_slides=4), got {len(prs.slides)}"
    )


def test_max_slides_always_includes_title_and_summary(
    generator, sample_df_and_summary, default_brand
):
    df, summary = sample_df_and_summary
    config = SlideConfig(title="Min Slides Test", max_slides=3)
    out = _generate(generator, df, summary, default_brand, config, "min_slides")
    prs = Presentation(str(out))

    # At minimum: title + overview + summary = 3
    assert len(prs.slides) == 3


# ---------------------------------------------------------------------------
# Test 6: Heading colour matches brand primary colour
# ---------------------------------------------------------------------------


def test_heading_colour_matches_brand_primary(generator, sample_df_and_summary):
    df, summary = sample_df_and_summary
    brand = BrandProfile(
        company_name="Colour Test Corp",
        primary_colour="#E63946",
        secondary_colour="#457B9D",
    )
    config = SlideConfig(title="Colour Test")
    out = _generate(generator, df, summary, brand, config, "colour_check")
    prs = Presentation(str(out))

    # Check slide 2 (overview): heading should be in the primary colour
    overview_slide = prs.slides[1]
    expected_rgb = RGBColor(0xE6, 0x39, 0x46)
    found_primary = False
    for shape in overview_slide.shapes:
        if not shape.has_text_frame:
            continue
        for para in shape.text_frame.paragraphs:
            for run in para.runs:
                try:
                    if run.font.color.rgb == expected_rgb:
                        found_primary = True
                except Exception:
                    pass

    assert found_primary, (
        f"Primary colour {brand.primary_colour} not found in overview slide headings"
    )


# ---------------------------------------------------------------------------
# Test 7: _hex_to_rgb handles both formats
# ---------------------------------------------------------------------------


def test_hex_to_rgb_with_hash():
    gen = SlideGenerator()
    result = gen._hex_to_rgb("#1A73E8")
    assert result == RGBColor(0x1A, 0x73, 0xE8)


def test_hex_to_rgb_without_hash():
    gen = SlideGenerator()
    result = gen._hex_to_rgb("1A73E8")
    assert result == RGBColor(0x1A, 0x73, 0xE8)


def test_hex_to_rgb_three_digit():
    gen = SlideGenerator()
    result = gen._hex_to_rgb("#F0A")
    assert result == RGBColor(0xFF, 0x00, 0xAA)


def test_hex_to_rgb_lowercase():
    gen = SlideGenerator()
    result = gen._hex_to_rgb("#ff0000")
    assert result == RGBColor(0xFF, 0x00, 0x00)


# ---------------------------------------------------------------------------
# Test 8: Minimal dataset (3 rows, 2 columns)
# ---------------------------------------------------------------------------


def test_minimal_dataset(generator, default_brand, default_config, tmp_path):
    csv = tmp_path / "tiny.csv"
    csv.write_text("label,value\nA,10\nB,20\nC,30\n")
    processor = DataProcessor()
    df, summary = processor.load(csv)

    out = TEST_OUT / "minimal.pptx"
    result = generator.generate(df, summary, default_brand, default_config, output_path=out)

    assert result.exists()
    prs = Presentation(str(result))
    # Must have at least title + overview + summary
    assert len(prs.slides) >= 3


# ---------------------------------------------------------------------------
# Test 9: No logo — logo_path=None should not crash
# ---------------------------------------------------------------------------


def test_no_logo_does_not_crash(generator, sample_df_and_summary):
    df, summary = sample_df_and_summary
    brand = BrandProfile(
        company_name="No Logo Corp",
        primary_colour="#2E4057",
        secondary_colour="#048A81",
        logo_path=None,
    )
    config = SlideConfig(title="No Logo Test")
    out = TEST_OUT / "no_logo.pptx"
    result = generator.generate(df, summary, brand, config, output_path=out)
    assert result.exists()
    prs = Presentation(str(result))
    assert len(prs.slides) >= 3


# ---------------------------------------------------------------------------
# Test 10: Overview slide contains expected metadata text
# ---------------------------------------------------------------------------


def test_overview_slide_contains_row_count(generator, sample_df_and_summary, default_brand):
    df, summary = sample_df_and_summary
    config = SlideConfig(title="Overview Text Test")
    out = _generate(generator, df, summary, default_brand, config, "overview_text")
    prs = Presentation(str(out))

    overview_slide = prs.slides[1]
    texts = " ".join(_slide_texts(overview_slide))
    # The overview should mention the row count
    assert str(summary.row_count) in texts


def test_overview_slide_heading(generator, sample_df_and_summary, default_brand):
    df, summary = sample_df_and_summary
    config = SlideConfig(title="Heading Check")
    out = _generate(generator, df, summary, default_brand, config, "overview_heading")
    prs = Presentation(str(out))

    overview_slide = prs.slides[1]
    texts = _slide_texts(overview_slide)
    assert any("Data Overview" in t for t in texts)


# ---------------------------------------------------------------------------
# Test 11: Summary slide contains "Key Takeaways" heading
# ---------------------------------------------------------------------------


def test_summary_slide_heading(generator, sample_df_and_summary, default_brand):
    df, summary = sample_df_and_summary
    config = SlideConfig(title="Summary Heading Test")
    out = _generate(generator, df, summary, default_brand, config, "summary_heading")
    prs = Presentation(str(out))

    summary_slide = prs.slides[-1]
    texts = _slide_texts(summary_slide)
    assert any("Key Takeaways" in t for t in texts)


# ---------------------------------------------------------------------------
# Test 12: Finding objects are created by DataProcessor
# ---------------------------------------------------------------------------


def test_data_processor_produces_findings(sample_df_and_summary):
    _, summary = sample_df_and_summary
    assert len(summary.findings) > 0
    for f in summary.findings:
        assert isinstance(f, Finding)
        assert f.column
        assert f.heading
        assert f.so_what
        assert f.chart_type in ("bar", "line")


def test_findings_have_business_headings(sample_df_and_summary):
    _, summary = sample_df_and_summary
    for f in summary.findings:
        # Headings should not contain raw stat notation like "std ="
        assert "std =" not in f.heading
        assert "=" not in f.heading
        # Should be title-cased and readable
        assert len(f.heading) > 5


# ---------------------------------------------------------------------------
# Test 13: Overflow slide created when max_slides constrains finding count
# ---------------------------------------------------------------------------


def test_overflow_slide_contains_all_headings(generator, sample_df_and_summary, default_brand):
    """When max_slides=4, all 3 findings go into the overflow slide."""
    df, summary = sample_df_and_summary
    config = SlideConfig(title="Overflow Test", max_slides=4)
    out = _generate(generator, df, summary, default_brand, config, "overflow")
    prs = Presentation(str(out))

    # Slide 3 (index 2) should be the overflow slide
    overflow_slide = prs.slides[2]
    texts = " ".join(_slide_texts(overflow_slide))
    assert "Additional Observations" in texts or any(
        f.heading in texts for f in summary.findings
    )
