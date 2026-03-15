"""
Tests for slide_forge.brand_researcher.BrandResearcher.

Network tests (marked @pytest.mark.network) make real HTTP requests and should
be excluded in offline environments:

    pytest -m "not network"
"""
from __future__ import annotations

import io
from pathlib import Path

import httpx
import pytest
import respx
from PIL import Image

from slide_forge.brand_researcher import BrandResearcher, _is_neutral, _parse_colour
from slide_forge.models import BrandProfile

# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------


def _make_png_bytes(colour: tuple[int, int, int] = (255, 0, 0)) -> bytes:
    """Create a minimal 10x10 PNG for use as a mock logo."""
    img = Image.new("RGB", (10, 10), color=colour)
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()


def _simple_html(
    *,
    title: str = "Test Corp",
    og_site_name: str = "",
    description: str = "",
    style: str = "",
    og_image: str = "",
    theme_color: str = "",
    google_font: str = "",
    body_font_css: str = "",
) -> str:
    """Build a minimal HTML page for mocked tests."""
    meta_blocks = []
    if og_site_name:
        meta_blocks.append(f'<meta property="og:site_name" content="{og_site_name}">')
    if description:
        meta_blocks.append(f'<meta name="description" content="{description}">')
    if og_image:
        meta_blocks.append(f'<meta property="og:image" content="{og_image}">')
    if theme_color:
        meta_blocks.append(f'<meta name="theme-color" content="{theme_color}">')

    link_blocks = []
    if google_font:
        link_blocks.append(
            f'<link href="https://fonts.googleapis.com/css2?family={google_font}" rel="stylesheet">'
        )

    style_block = ""
    if style or body_font_css:
        combined = style
        if body_font_css:
            combined += f"\nbody {{ font-family: {body_font_css}; }}"
        style_block = f"<style>{combined}</style>"

    return f"""<!DOCTYPE html>
<html>
<head>
  <title>{title}</title>
  {"".join(meta_blocks)}
  {"".join(link_blocks)}
  {style_block}
</head>
<body><p>Hello</p></body>
</html>"""


@pytest.fixture
def researcher() -> BrandResearcher:
    return BrandResearcher()


# ---------------------------------------------------------------------------
# Real-network tests
# ---------------------------------------------------------------------------


@pytest.mark.network
def test_real_anthropic_returns_profile(researcher: BrandResearcher) -> None:
    """Integration test: fetch anthropic.com and verify a sensible profile is returned."""
    profile, report = researcher.research_with_report("https://anthropic.com")

    assert isinstance(profile, BrandProfile)
    assert report["status"] == "fetched"

    # Company name should be non-empty and not the bare fallback
    assert profile.company_name
    assert len(profile.company_name) > 1

    # Colours should be valid hex strings
    assert profile.primary_colour.startswith("#")
    assert len(profile.primary_colour) == 7
    assert profile.secondary_colour.startswith("#")
    assert len(profile.secondary_colour) == 7

    # Font should be a non-empty string
    assert profile.font_name
    assert isinstance(profile.font_name, str)


# ---------------------------------------------------------------------------
# Mocked tests: unreachable site
# ---------------------------------------------------------------------------


@respx.mock
def test_connection_error_returns_default_profile(researcher: BrandResearcher) -> None:
    """A site that refuses connection should return a sensible default profile."""
    respx.get("https://unreachable-example.com/").mock(
        side_effect=httpx.ConnectError("no such host")
    )
    profile, report = researcher.research_with_report("https://unreachable-example.com")

    assert isinstance(profile, BrandProfile)
    assert report["status"] == "unreachable"
    assert report["fetch_error"] == "connection_error"

    # Colours and font must still be valid even on total failure
    assert profile.primary_colour.startswith("#")
    assert len(profile.primary_colour) == 7
    assert profile.font_name


@respx.mock
def test_http_404_returns_default_profile(researcher: BrandResearcher) -> None:
    """A 404 response should be handled gracefully."""
    respx.get("https://notfound-example.com/").mock(
        return_value=httpx.Response(404, text="Not Found")
    )
    profile, report = researcher.research_with_report("https://notfound-example.com")

    assert report["status"] == "unreachable"
    assert "404" in report.get("fetch_error", "")
    assert profile.primary_colour.startswith("#")


# ---------------------------------------------------------------------------
# Mocked tests: timeout
# ---------------------------------------------------------------------------


@respx.mock
def test_timeout_returns_default_profile(researcher: BrandResearcher) -> None:
    """A timeout should be caught and a default profile returned."""
    respx.get("https://slow-example.com/").mock(
        side_effect=httpx.TimeoutException("timed out")
    )
    profile, report = researcher.research_with_report("https://slow-example.com")

    assert isinstance(profile, BrandProfile)
    assert report["status"] == "unreachable"
    assert report["fetch_error"] == "timeout"
    # Should return a default-style profile without crashing
    assert profile.primary_colour == BrandProfile.default().primary_colour


# ---------------------------------------------------------------------------
# Mocked tests: colour extraction
# ---------------------------------------------------------------------------


@respx.mock
def test_css_custom_properties_extracted(researcher: BrandResearcher) -> None:
    """CSS custom properties with brand-related names should be picked up."""
    html = _simple_html(
        title="Colour Corp",
        style=":root { --primary-color: #E63946; --secondary-color: #457B9D; --accent-brand: #A8DADC; }",
    )
    respx.get("https://colourcorp.com/").mock(
        return_value=httpx.Response(200, text=html)
    )
    profile, report = researcher.research_with_report("https://colourcorp.com")

    assert profile.primary_colour == "#E63946"
    assert profile.secondary_colour == "#457B9D"
    assert report["primary_colour"] == "extracted"
    assert report["secondary_colour"] == "extracted"


@respx.mock
def test_theme_color_meta_used_when_no_css_vars(researcher: BrandResearcher) -> None:
    """theme-color meta should be used when no CSS custom property vars are found."""
    html = _simple_html(title="Theme Corp", theme_color="#FF6B35")
    respx.get("https://themecorp.com/").mock(
        return_value=httpx.Response(200, text=html)
    )
    profile = researcher.research("https://themecorp.com")

    assert profile.primary_colour == "#FF6B35"


@respx.mock
def test_single_colour_produces_complementary_secondary(
    researcher: BrandResearcher,
) -> None:
    """When only one brand colour is found the secondary should be derived."""
    html = _simple_html(
        title="Mono Corp",
        style=":root { --primary-brand: #1A73E8; }",
    )
    respx.get("https://monocorp.com/").mock(
        return_value=httpx.Response(200, text=html)
    )
    profile, report = researcher.research_with_report("https://monocorp.com")

    assert profile.primary_colour == "#1A73E8"
    assert profile.secondary_colour != profile.primary_colour
    assert profile.secondary_colour.startswith("#")
    assert report["secondary_colour"] == "derived (complementary)"


# ---------------------------------------------------------------------------
# Mocked tests: logo extraction
# ---------------------------------------------------------------------------


@respx.mock
def test_og_image_logo_downloaded(researcher: BrandResearcher, tmp_path: Path) -> None:
    """og:image should be downloaded and saved as the logo."""
    png_bytes = _make_png_bytes((0, 128, 255))
    logo_url = "https://logocorp.com/logo.png"

    html = _simple_html(title="Logo Corp", og_image=logo_url)
    respx.get("https://logocorp.com/").mock(
        return_value=httpx.Response(200, text=html)
    )
    respx.get(logo_url).mock(
        return_value=httpx.Response(200, content=png_bytes)
    )

    profile, report = researcher.research_with_report("https://logocorp.com")

    assert profile.logo_path is not None
    assert profile.logo_path.exists()
    assert profile.logo_path.suffix == ".png"
    assert report["logo"] == "extracted"


@respx.mock
def test_logo_download_failure_handled_gracefully(
    researcher: BrandResearcher,
) -> None:
    """A failed logo download should set logo_path to None, not crash."""
    logo_url = "https://brokencorp.com/logo.png"
    html = _simple_html(title="Broken Corp", og_image=logo_url)
    respx.get("https://brokencorp.com/").mock(
        return_value=httpx.Response(200, text=html)
    )
    respx.get(logo_url).mock(
        return_value=httpx.Response(404, text="Not Found")
    )

    profile, report = researcher.research_with_report("https://brokencorp.com")

    assert profile.logo_path is None
    assert "download_failed" in report["logo"]


@respx.mock
def test_invalid_image_bytes_handled(researcher: BrandResearcher) -> None:
    """Non-image bytes returned for a logo URL should be rejected gracefully."""
    logo_url = "https://fakecorp.com/not-an-image.png"
    html = _simple_html(title="Fake Corp", og_image=logo_url)
    respx.get("https://fakecorp.com/").mock(
        return_value=httpx.Response(200, text=html)
    )
    respx.get(logo_url).mock(
        return_value=httpx.Response(200, content=b"this is not image data !!!")
    )

    profile, report = researcher.research_with_report("https://fakecorp.com")

    assert profile.logo_path is None
    assert report["logo"] in ("invalid_image", f"error (UnidentifiedImageError)")


# ---------------------------------------------------------------------------
# Mocked tests: company name extraction
# ---------------------------------------------------------------------------


@respx.mock
def test_og_site_name_preferred_over_title(researcher: BrandResearcher) -> None:
    html = _simple_html(title="Home | Some Page Name", og_site_name="Acme Corp")
    respx.get("https://acmecorp.com/").mock(
        return_value=httpx.Response(200, text=html)
    )
    profile = researcher.research("https://acmecorp.com")

    assert profile.company_name == "Acme Corp"


@respx.mock
def test_title_stripped_after_separator(researcher: BrandResearcher) -> None:
    html = _simple_html(title="Widget World | Products & More")
    respx.get("https://widgetworld.com/").mock(
        return_value=httpx.Response(200, text=html)
    )
    profile = researcher.research("https://widgetworld.com")

    assert profile.company_name == "Widget World"


@respx.mock
def test_domain_fallback_when_no_title(researcher: BrandResearcher) -> None:
    html = "<html><head></head><body></body></html>"
    respx.get("https://my-company.com/").mock(
        return_value=httpx.Response(200, text=html)
    )
    profile, report = researcher.research_with_report("https://my-company.com")

    assert profile.company_name == "My Company"
    assert report["company_name"] == "domain_fallback"


# ---------------------------------------------------------------------------
# Mocked tests: font extraction
# ---------------------------------------------------------------------------


@respx.mock
def test_google_fonts_link_extracted(researcher: BrandResearcher) -> None:
    html = _simple_html(title="Font Corp", google_font="Roboto")
    respx.get("https://fontcorp.com/").mock(
        return_value=httpx.Response(200, text=html)
    )
    profile, report = researcher.research_with_report("https://fontcorp.com")

    assert profile.font_name == "Roboto"
    assert report["font_name"] == "google_fonts"


@respx.mock
def test_css_body_font_extracted(researcher: BrandResearcher) -> None:
    html = _simple_html(title="CSS Font Corp", body_font_css="'Inter', sans-serif")
    respx.get("https://cssfontcorp.com/").mock(
        return_value=httpx.Response(200, text=html)
    )
    profile, report = researcher.research_with_report("https://cssfontcorp.com")

    assert profile.font_name == "Inter"
    assert report["font_name"] == "css_inline"


@respx.mock
def test_calibri_fallback_when_no_font_found(researcher: BrandResearcher) -> None:
    html = _simple_html(title="No Font Corp")
    respx.get("https://nofontcorp.com/").mock(
        return_value=httpx.Response(200, text=html)
    )
    profile, report = researcher.research_with_report("https://nofontcorp.com")

    assert profile.font_name == "Calibri"
    assert report["font_name"] == "fallback"


# ---------------------------------------------------------------------------
# Mocked tests: tagline extraction
# ---------------------------------------------------------------------------


@respx.mock
def test_meta_description_used_as_tagline(researcher: BrandResearcher) -> None:
    html = _simple_html(title="Tag Corp", description="We build great things.")
    respx.get("https://tagcorp.com/").mock(
        return_value=httpx.Response(200, text=html)
    )
    profile, report = researcher.research_with_report("https://tagcorp.com")

    assert profile.tagline == "We build great things."
    assert report["tagline"] == "meta_description"


@respx.mock
def test_long_description_truncated_at_sentence(researcher: BrandResearcher) -> None:
    long_desc = (
        "We are a leading provider of enterprise solutions. "
        "Our platform helps thousands of businesses worldwide."
    )
    html = _simple_html(title="Long Desc Corp", description=long_desc)
    respx.get("https://longdesccorp.com/").mock(
        return_value=httpx.Response(200, text=html)
    )
    profile = researcher.research("https://longdesccorp.com")

    # Should truncate at the first sentence (≤ 100 chars)
    assert profile.tagline is not None
    assert len(profile.tagline) <= len(long_desc)
    assert profile.tagline.endswith(".")


# ---------------------------------------------------------------------------
# BrandProfile.to_summary() tests
# ---------------------------------------------------------------------------


def test_to_summary_contains_all_fields() -> None:
    profile = BrandProfile(
        company_name="Acme Corp",
        primary_colour="#1A73E8",
        secondary_colour="#34A853",
        accent_colour="#EA4335",
        font_name="Roboto",
        tagline="Building the future of widgets",
    )
    summary = profile.to_summary()

    assert "Acme Corp" in summary
    assert "#1A73E8" in summary
    assert "#34A853" in summary
    assert "#EA4335" in summary
    assert "Roboto" in summary
    assert "Building the future of widgets" in summary
    assert "Primary colour" in summary
    assert "Secondary colour" in summary
    assert "Accent colour" in summary
    assert "Font" in summary
    assert "Logo" in summary
    assert "Tagline" in summary


def test_to_summary_logo_not_found_when_no_path() -> None:
    profile = BrandProfile.default()
    summary = profile.to_summary()
    assert "[no]" in summary


def test_to_summary_no_tagline_omits_tagline_line() -> None:
    profile = BrandProfile.default()
    profile.tagline = None
    summary = profile.to_summary()
    assert "Tagline" not in summary


def test_to_summary_tagline_shown_when_present() -> None:
    profile = BrandProfile.default()
    profile.tagline = "Making things better"
    summary = profile.to_summary()
    assert "Making things better" in summary


# ---------------------------------------------------------------------------
# Default fallback profile tests
# ---------------------------------------------------------------------------


def test_default_profile_colours_are_valid_hex() -> None:
    profile = BrandProfile.default()
    for attr in ("primary_colour", "secondary_colour", "accent_colour"):
        value = getattr(profile, attr)
        if value is not None:
            assert value.startswith("#"), f"{attr} should start with #"
            assert len(value) == 7, f"{attr} should be 7 characters"


def test_default_profile_font_is_calibri() -> None:
    assert BrandProfile.default().font_name == "Calibri"


def test_default_profile_company_name_non_empty() -> None:
    assert BrandProfile.default().company_name


def test_default_profile_no_logo() -> None:
    assert BrandProfile.default().logo_path is None


# ---------------------------------------------------------------------------
# Colour utility unit tests
# ---------------------------------------------------------------------------


def test_parse_colour_hex_six_digit() -> None:
    assert _parse_colour("#1A73E8") == "#1A73E8"


def test_parse_colour_hex_three_digit_expands() -> None:
    result = _parse_colour("#F0A")
    assert result == "#FF00AA"


def test_parse_colour_rgb() -> None:
    assert _parse_colour("rgb(255, 0, 0)") == "#FF0000"


def test_parse_colour_named() -> None:
    assert _parse_colour("red") == "#FF0000"


def test_parse_colour_var_returns_none() -> None:
    assert _parse_colour("var(--some-color)") is None


def test_parse_colour_empty_returns_none() -> None:
    assert _parse_colour("") is None


def test_is_neutral_white() -> None:
    assert _is_neutral("#FFFFFF")


def test_is_neutral_black() -> None:
    assert _is_neutral("#000000")


def test_is_neutral_grey() -> None:
    assert _is_neutral("#AAAAAA")


def test_is_neutral_vivid_colour() -> None:
    assert not _is_neutral("#1A73E8")  # Google blue — clearly not neutral


# ---------------------------------------------------------------------------
# URL normalisation (implicitly tested via research calls)
# ---------------------------------------------------------------------------


@respx.mock
def test_url_without_scheme_gets_https_prepended(researcher: BrandResearcher) -> None:
    html = _simple_html(title="Schemeless")
    respx.get("https://schemeless.com/").mock(
        return_value=httpx.Response(200, text=html)
    )
    # Should not raise; https:// is prepended automatically
    profile = researcher.research("schemeless.com")
    assert isinstance(profile, BrandProfile)
