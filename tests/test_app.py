"""
Tests for slide_forge.app pipeline orchestration.

These tests exercise the run_pipeline() function and the --ui CLI flag
without starting a Streamlit server.
"""
from __future__ import annotations

from pathlib import Path

import pytest
from pptx import Presentation
from pptx.dml.color import RGBColor

from slide_forge.app import run_pipeline
from slide_forge.models import BrandProfile, SlideConfig
from slide_forge.slide_generator import SlideGenerator

FIXTURES = Path(__file__).parent / "fixtures"
SAMPLE_CSV = FIXTURES / "sample_sales.csv"
TEST_OUT = Path(__file__).parent / "output"


@pytest.fixture(autouse=True)
def ensure_output_dir():
    TEST_OUT.mkdir(exist_ok=True)


# ---------------------------------------------------------------------------
# run_pipeline — end-to-end
# ---------------------------------------------------------------------------


def test_run_pipeline_produces_pptx_file():
    """run_pipeline should create a valid .pptx and return its path."""
    out = TEST_OUT / "pipeline_basic.pptx"
    result = run_pipeline(
        data_path=SAMPLE_CSV,
        company_url="https://unreachable-pipeline-test-xyz.example",
        title="Pipeline Basic Test",
        subtitle=None,
        max_slides=5,
        output_path=out,
    )
    assert result.exists(), "Expected .pptx file to be created"
    assert result.suffix == ".pptx"

    # Verify it's a readable presentation
    prs = Presentation(str(result))
    assert len(prs.slides) >= 3


def test_run_pipeline_returns_path_object():
    """Return value must be a Path."""
    out = TEST_OUT / "pipeline_path_type.pptx"
    result = run_pipeline(
        data_path=SAMPLE_CSV,
        company_url="https://unreachable-path-type.example",
        title="Path Type Test",
        subtitle=None,
        max_slides=3,
        output_path=out,
    )
    assert isinstance(result, Path)


def test_run_pipeline_subtitle_optional():
    """subtitle=None should not crash."""
    out = TEST_OUT / "pipeline_no_subtitle.pptx"
    result = run_pipeline(
        data_path=SAMPLE_CSV,
        company_url="https://unreachable-no-subtitle.example",
        title="No Subtitle Test",
        subtitle=None,
        max_slides=4,
        output_path=out,
    )
    assert result.exists()


def test_run_pipeline_with_subtitle():
    """Subtitle string should appear in the title slide."""
    out = TEST_OUT / "pipeline_subtitle.pptx"
    result = run_pipeline(
        data_path=SAMPLE_CSV,
        company_url="https://unreachable-subtitle.example",
        title="Subtitle Pipeline Test",
        subtitle="A Distinct Subtitle String",
        max_slides=4,
        output_path=out,
    )
    prs = Presentation(str(result))
    title_slide = prs.slides[0]
    all_text = " ".join(
        run.text
        for shape in title_slide.shapes
        if shape.has_text_frame
        for para in shape.text_frame.paragraphs
        for run in para.runs
    )
    assert "A Distinct Subtitle String" in all_text


# ---------------------------------------------------------------------------
# run_pipeline — brand overrides
# ---------------------------------------------------------------------------


def test_brand_overrides_primary_colour_used_in_presentation():
    """brand_overrides should replace the primary colour in the output."""
    out = TEST_OUT / "pipeline_override_colour.pptx"
    result = run_pipeline(
        data_path=SAMPLE_CSV,
        company_url="https://unreachable-override-colour.example",
        title="Override Colour Test",
        subtitle=None,
        max_slides=4,
        brand_overrides={"primary_colour": "#FF0000"},
        output_path=out,
    )
    prs = Presentation(str(result))
    expected = RGBColor(0xFF, 0x00, 0x00)

    found = False
    for slide in prs.slides:
        for shape in slide.shapes:
            if not shape.has_text_frame:
                continue
            for para in shape.text_frame.paragraphs:
                for run in para.runs:
                    try:
                        if run.font.color.rgb == expected:
                            found = True
                    except Exception:
                        pass
        if found:
            break

    assert found, "Override primary colour #FF0000 not found in any slide text"


def test_brand_overrides_company_name():
    """brand_overrides for company_name should appear in slide footers."""
    out = TEST_OUT / "pipeline_override_name.pptx"
    result = run_pipeline(
        data_path=SAMPLE_CSV,
        company_url="https://unreachable-override-name.example",
        title="Override Name Test",
        subtitle=None,
        max_slides=4,
        brand_overrides={"company_name": "Acme Override Corp"},
        output_path=out,
    )
    prs = Presentation(str(result))
    # Footer text (company name) appears on every non-title slide
    all_text = " ".join(
        run.text
        for slide in list(prs.slides)[1:]  # skip title slide
        for shape in slide.shapes
        if shape.has_text_frame
        for para in shape.text_frame.paragraphs
        for run in para.runs
    )
    assert "Acme Override Corp" in all_text


def test_brand_overrides_none_values_ignored():
    """None values in brand_overrides should not crash or overwrite."""
    out = TEST_OUT / "pipeline_none_override.pptx"
    result = run_pipeline(
        data_path=SAMPLE_CSV,
        company_url="https://unreachable-none-override.example",
        title="None Override Test",
        subtitle=None,
        max_slides=3,
        brand_overrides={"primary_colour": None, "font_name": None},
        output_path=out,
    )
    assert result.exists()


# ---------------------------------------------------------------------------
# run_pipeline — max_slides
# ---------------------------------------------------------------------------


def test_run_pipeline_max_slides_respected():
    """max_slides should cap the output slide count."""
    out = TEST_OUT / "pipeline_max_slides.pptx"
    result = run_pipeline(
        data_path=SAMPLE_CSV,
        company_url="https://unreachable-max-slides.example",
        title="Max Slides Test",
        subtitle=None,
        max_slides=3,
        output_path=out,
    )
    prs = Presentation(str(result))
    assert len(prs.slides) == 3


# ---------------------------------------------------------------------------
# run_pipeline — BrandProfile editing via overrides
# ---------------------------------------------------------------------------


def test_brand_profile_modify_then_generate():
    """Modifying BrandProfile fields manually and passing them as overrides."""
    # Simulate what the UI does: user picks new colours, those are passed as overrides
    custom_brand = BrandProfile(
        company_name="Custom Corp",
        primary_colour="#00AA55",
        secondary_colour="#AA0055",
        font_name="Georgia",
    )
    out = TEST_OUT / "pipeline_custom_brand.pptx"

    # Build overrides dict from the custom brand (as the UI would)
    overrides = {
        "primary_colour": custom_brand.primary_colour,
        "secondary_colour": custom_brand.secondary_colour,
        "company_name": custom_brand.company_name,
        "font_name": custom_brand.font_name,
    }

    result = run_pipeline(
        data_path=SAMPLE_CSV,
        company_url="https://unreachable-custom-brand.example",
        title="Custom Brand Test",
        subtitle=None,
        max_slides=4,
        brand_overrides=overrides,
        output_path=out,
    )
    prs = Presentation(str(result))
    expected_primary = RGBColor(0x00, 0xAA, 0x55)

    found = any(
        run.font.color.type and run.font.color.rgb == expected_primary
        for slide in prs.slides
        for shape in slide.shapes
        if shape.has_text_frame
        for para in shape.text_frame.paragraphs
        for run in para.runs
        if run.font.color.type
    )
    assert found, "Custom primary colour not found in output"


# ---------------------------------------------------------------------------
# --ui flag: argparse accepts it without requiring other args
# ---------------------------------------------------------------------------


def test_ui_flag_accepted_by_argparse():
    """--ui flag should parse successfully with no other arguments."""
    from slide_forge.main import build_parser

    parser = build_parser()
    args = parser.parse_args(["--ui"])
    assert args.ui is True


def test_ui_flag_does_not_require_data_or_company():
    """When --ui is passed, --data, --company, --title are not required."""
    from slide_forge.main import build_parser

    parser = build_parser()
    # Should not raise SystemExit
    args = parser.parse_args(["--ui"])
    assert args.ui is True
    assert args.data is None
    assert args.company is None
    assert args.title is None


def test_cli_without_ui_flag_requires_data(capsys):
    """CLI mode without --ui should exit with code 1 if --data is missing."""
    from slide_forge.main import main

    exit_code = main(["--company", "https://example.com", "--title", "Test"])
    assert exit_code == 1
    captured = capsys.readouterr()
    assert "--data" in captured.err


def test_cli_without_ui_flag_requires_title(capsys):
    """CLI mode without --ui should exit with code 1 if --title is missing."""
    from slide_forge.main import main

    exit_code = main(["--data", str(SAMPLE_CSV), "--company", "https://example.com"])
    assert exit_code == 1
    captured = capsys.readouterr()
    assert "--title" in captured.err
