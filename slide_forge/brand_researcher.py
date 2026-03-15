"""
Brand research module — extracts visual identity from a company website.

Fetches the homepage, parses HTML/CSS, and returns a populated BrandProfile.
Every extraction step is wrapped defensively so the class never raises;
failures are recorded in an extraction report instead.
"""
from __future__ import annotations

import colorsys
import hashlib
import io
import re
from collections import Counter
from pathlib import Path
from urllib.parse import urljoin, urlparse

import httpx
from bs4 import BeautifulSoup
from PIL import Image, ImageColor

from slide_forge.models import BrandProfile

# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------

# Directory where downloaded logos are saved (project root / temp)
TEMP_DIR = Path(__file__).parent.parent / "temp"

HTTP_TIMEOUT = 10.0
HTTP_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (compatible; SlideForge/1.0; brand-researcher)"
    )
}

# Maximum bytes of CSS to parse per file (avoid huge frameworks)
MAX_CSS_BYTES = 50_000
# Maximum external CSS files to fetch
MAX_CSS_FILES = 3
# Stop collecting colour candidates once we have this many
MAX_COLOUR_CANDIDATES = 10

# CSS custom property names that are likely to represent brand colours
_CSS_BRAND_VAR_RE = re.compile(
    r"--([\w-]*(?:primary|secondary|brand|accent|main|theme|highlight)[\w-]*)"
    r"\s*:\s*([^;}\n]+)",
    re.IGNORECASE,
)

# Plain hex colour pattern  (#RGB or #RRGGBB)
_HEX_RE = re.compile(r"#([0-9a-fA-F]{6}|[0-9a-fA-F]{3})\b")

# CSS font-family declaration
_FONT_FAMILY_RE = re.compile(r"font-family\s*:\s*([^;]+)", re.IGNORECASE)

# CSS selector block containing body / h1 / :root
_SELECTOR_BLOCK_RE = re.compile(
    r"(?:body|h1|:root)\s*\{([^}]+)\}", re.IGNORECASE | re.DOTALL
)


# ---------------------------------------------------------------------------
# Colour utilities
# ---------------------------------------------------------------------------


def _parse_colour(value: str) -> str | None:
    """Parse a CSS colour value and return a normalised #RRGGBB hex string.

    Handles hex, rgb(), rgba(), hsl(), hsla(), and CSS named colours via Pillow.
    Returns None if the value cannot be interpreted as a colour.
    """
    value = value.strip()
    if not value or value.startswith("var(") or value.startswith("url("):
        return None

    # Pillow's ImageColor handles the full range of CSS colour syntaxes.
    try:
        rgb = ImageColor.getrgb(value)
        r, g, b = rgb[0], rgb[1], rgb[2]
        return f"#{r:02X}{g:02X}{b:02X}"
    except (ValueError, AttributeError):
        pass

    # Fall back: extract the first hex token embedded in the string.
    m = _HEX_RE.search(value)
    if m:
        h = m.group(1)
        if len(h) == 3:
            h = h[0] * 2 + h[1] * 2 + h[2] * 2
        try:
            rgb = ImageColor.getrgb(f"#{h}")
            return f"#{rgb[0]:02X}{rgb[1]:02X}{rgb[2]:02X}"
        except (ValueError, AttributeError):
            pass

    return None


def _is_neutral(hex_colour: str) -> bool:
    """Return True if the colour is white, black, or a low-saturation grey."""
    try:
        r = int(hex_colour[1:3], 16) / 255
        g = int(hex_colour[3:5], 16) / 255
        b = int(hex_colour[5:7], 16) / 255
        _h, s, v = colorsys.rgb_to_hsv(r, g, b)
        if s < 0.12:           # very low saturation → grey
            return True
        if v < 0.05:           # near-black
            return True
        if v > 0.97 and s < 0.25:  # near-white
            return True
        return False
    except Exception:
        return True


def _complementary(hex_colour: str) -> str:
    """Return a complementary colour (hue rotated 180 degrees)."""
    try:
        r = int(hex_colour[1:3], 16) / 255
        g = int(hex_colour[3:5], 16) / 255
        b = int(hex_colour[5:7], 16) / 255
        h, s, v = colorsys.rgb_to_hsv(r, g, b)
        h = (h + 0.5) % 1.0
        v = max(0.3, min(0.85, v))
        r2, g2, b2 = colorsys.hsv_to_rgb(h, s, v)
        return f"#{int(r2 * 255):02X}{int(g2 * 255):02X}{int(b2 * 255):02X}"
    except Exception:
        return "#666666"


def _normalise_url(url: str) -> str:
    """Prepend https:// if the URL has no scheme."""
    url = url.strip()
    if not url.startswith(("http://", "https://")):
        url = "https://" + url
    return url


# ---------------------------------------------------------------------------
# BrandResearcher
# ---------------------------------------------------------------------------


class BrandResearcher:
    """Researches a company's brand identity from its public website.

    Usage::

        researcher = BrandResearcher()
        profile = researcher.research("https://example.com")

        # Or with a full extraction report:
        profile, report = researcher.research_with_report("https://example.com")
    """

    def research(self, url: str) -> BrandProfile:
        """Return a BrandProfile extracted from the company website.

        If the site is unreachable or extraction fails at every step, a
        sensible default profile is returned rather than raising.

        Args:
            url: The company's public website URL.

        Returns:
            A populated BrandProfile.
        """
        profile, _ = self.research_with_report(url)
        return profile

    def research_with_report(self, url: str) -> tuple[BrandProfile, dict]:
        """Return a BrandProfile together with a report of what was extracted.

        The report is a dict mapping each field name to a string status such as
        ``"extracted"``, ``"fallback"``, ``"derived"``, or an error description.

        Args:
            url: The company's public website URL.

        Returns:
            A tuple of (BrandProfile, extraction_report).
        """
        url = _normalise_url(url)
        report: dict[str, str] = {}

        # Step 1 — Fetch HTML -----------------------------------------------
        html, base_url = self._fetch_html(url, report)
        if html is None:
            profile = BrandProfile.default()
            profile.company_name = self._company_name_from_url(url)
            report["status"] = "unreachable"
            return profile, report

        report["status"] = "fetched"
        soup = BeautifulSoup(html, "html.parser")

        # Step 2 — Company name ---------------------------------------------
        company_name = self._extract_company_name(soup, url, report)

        # Step 3 — Colours --------------------------------------------------
        colours = self._extract_colours(soup, base_url, report)
        primary = colours[0] if colours else BrandProfile.default().primary_colour
        secondary = colours[1] if len(colours) > 1 else _complementary(primary)
        accent = colours[2] if len(colours) > 2 else None

        if not colours:
            report["primary_colour"] = "fallback"
            report["secondary_colour"] = "fallback"
        elif len(colours) == 1:
            report["primary_colour"] = "extracted"
            report["secondary_colour"] = "derived (complementary)"
        else:
            report["primary_colour"] = "extracted"
            report["secondary_colour"] = "extracted"
        report["accent_colour"] = "extracted" if accent else "fallback"

        # Step 4 — Logo -----------------------------------------------------
        logo_path = self._extract_logo(soup, base_url, report)

        # Step 5 — Font -----------------------------------------------------
        font_name = self._extract_font(soup, base_url, report)

        # Step 6 — Tagline --------------------------------------------------
        tagline = self._extract_tagline(soup, report)

        profile = BrandProfile(
            company_name=company_name,
            primary_colour=primary,
            secondary_colour=secondary,
            accent_colour=accent,
            logo_path=logo_path,
            font_name=font_name,
            tagline=tagline,
        )
        return profile, report

    # ------------------------------------------------------------------
    # Step 1: Fetch HTML
    # ------------------------------------------------------------------

    def _fetch_html(self, url: str, report: dict) -> tuple[str | None, str]:
        """GET the homepage. Returns (html_text, final_url) or (None, url)."""
        try:
            response = httpx.get(
                url,
                follow_redirects=True,
                timeout=HTTP_TIMEOUT,
                headers=HTTP_HEADERS,
            )
            if response.status_code >= 400:
                report["fetch_error"] = f"HTTP {response.status_code}"
                return None, url
            return response.text, str(response.url)
        except httpx.TimeoutException:
            report["fetch_error"] = "timeout"
            return None, url
        except httpx.ConnectError:
            report["fetch_error"] = "connection_error"
            return None, url
        except Exception as exc:
            report["fetch_error"] = f"unexpected ({type(exc).__name__})"
            return None, url

    # ------------------------------------------------------------------
    # Step 2: Company name
    # ------------------------------------------------------------------

    def _extract_company_name(
        self, soup: BeautifulSoup, url: str, report: dict
    ) -> str:
        """Extract the company name from meta tags, <title>, or the domain."""
        # og:site_name
        try:
            tag = soup.find("meta", property="og:site_name")
            if tag and tag.get("content", "").strip():
                report["company_name"] = "og:site_name"
                return tag["content"].strip()
        except Exception:
            pass

        # <title> — strip the part after | or -
        try:
            title_tag = soup.find("title")
            if title_tag and title_tag.string:
                title = title_tag.string.strip()
                for sep in (" | ", " - ", " — ", "|"):
                    if sep in title:
                        title = title.split(sep)[0].strip()
                if title:
                    report["company_name"] = "title_tag"
                    return title
        except Exception:
            pass

        name = self._company_name_from_url(url)
        report["company_name"] = "domain_fallback"
        return name

    def _company_name_from_url(self, url: str) -> str:
        """Derive a display name from the URL's domain."""
        try:
            domain = urlparse(url).netloc.removeprefix("www.")
            stem = domain.split(".")[0]
            return stem.replace("-", " ").replace("_", " ").title()
        except Exception:
            return "Company"

    # ------------------------------------------------------------------
    # Step 3: Colours
    # ------------------------------------------------------------------

    def _extract_colours(
        self, soup: BeautifulSoup, base_url: str, report: dict
    ) -> list[str]:
        """Return up to 3 distinct, non-neutral hex colour strings."""
        candidates: list[str] = []

        # Source A: CSS custom properties in inline <style> blocks
        try:
            css_inline = "\n".join(tag.string or "" for tag in soup.find_all("style"))
            candidates.extend(self._colours_from_css_vars(css_inline))
        except Exception:
            pass

        # Source B: Linked external stylesheets
        if len(candidates) < MAX_COLOUR_CANDIDATES:
            try:
                candidates.extend(self._colours_from_stylesheets(soup, base_url))
            except Exception:
                pass

        # Source C: <meta name="theme-color">
        if len(candidates) < MAX_COLOUR_CANDIDATES:
            try:
                tag = soup.find("meta", attrs={"name": "theme-color"})
                if tag and tag.get("content"):
                    colour = _parse_colour(tag["content"])
                    if colour and not _is_neutral(colour):
                        candidates.append(colour)
            except Exception:
                pass

        # Source D: Frequency analysis of all hex colours in inline CSS
        if len(candidates) < MAX_COLOUR_CANDIDATES:
            try:
                all_inline = "\n".join(
                    tag.string or "" for tag in soup.find_all("style")
                )
                inline_attrs = " ".join(
                    t.get("style", "") for t in soup.find_all(style=True)
                )
                for colour in self._frequent_colours(all_inline + "\n" + inline_attrs):
                    if colour not in candidates:
                        candidates.append(colour)
            except Exception:
                pass

        # De-duplicate, strip neutrals, return top 3
        seen: set[str] = set()
        result: list[str] = []
        for colour in candidates:
            if colour not in seen and not _is_neutral(colour):
                seen.add(colour)
                result.append(colour)
            if len(result) >= 3:
                break
        return result

    def _colours_from_css_vars(self, css_text: str) -> list[str]:
        """Extract colours from brand-named CSS custom properties."""
        colours: list[str] = []
        for m in _CSS_BRAND_VAR_RE.finditer(css_text[:MAX_CSS_BYTES]):
            colour = _parse_colour(m.group(2).strip())
            if colour and not _is_neutral(colour):
                colours.append(colour)
            if len(colours) >= MAX_COLOUR_CANDIDATES:
                break
        return colours

    def _colours_from_stylesheets(
        self, soup: BeautifulSoup, base_url: str
    ) -> list[str]:
        """Fetch up to MAX_CSS_FILES external stylesheets and extract colours."""
        colours: list[str] = []
        fetched = 0
        for link in soup.find_all("link", rel="stylesheet"):
            if fetched >= MAX_CSS_FILES or len(colours) >= MAX_COLOUR_CANDIDATES:
                break
            href = link.get("href", "")
            if not href:
                continue
            css_url = urljoin(base_url, href)
            try:
                resp = httpx.get(
                    css_url,
                    timeout=HTTP_TIMEOUT,
                    headers=HTTP_HEADERS,
                    follow_redirects=True,
                )
                if resp.status_code == 200:
                    colours.extend(self._colours_from_css_vars(resp.text))
                    fetched += 1
            except Exception:
                pass
        return colours

    def _frequent_colours(self, css_text: str) -> list[str]:
        """Return the most-frequent non-neutral hex colours in CSS text."""
        counter: Counter = Counter()
        for m in _HEX_RE.finditer(css_text[:MAX_CSS_BYTES]):
            raw = m.group(1)
            if len(raw) == 3:
                raw = raw[0] * 2 + raw[1] * 2 + raw[2] * 2
            colour = _parse_colour(f"#{raw}") or f"#{raw.upper()}"
            if not _is_neutral(colour):
                counter[colour] += 1
        return [c for c, _ in counter.most_common(MAX_COLOUR_CANDIDATES)]

    # ------------------------------------------------------------------
    # Step 4: Logo
    # ------------------------------------------------------------------

    def _extract_logo(
        self, soup: BeautifulSoup, base_url: str, report: dict
    ) -> Path | None:
        """Download a logo image and return the local path, or None."""
        logo_url = self._find_logo_url(soup, base_url)
        if not logo_url:
            report["logo"] = "not_found"
            return None

        try:
            TEMP_DIR.mkdir(parents=True, exist_ok=True)
            resp = httpx.get(
                logo_url,
                timeout=HTTP_TIMEOUT,
                headers=HTTP_HEADERS,
                follow_redirects=True,
            )
            if resp.status_code != 200:
                report["logo"] = f"download_failed (HTTP {resp.status_code})"
                return None

            img_bytes = resp.content

            # Verify the bytes are a valid image
            try:
                img = Image.open(io.BytesIO(img_bytes))
                _ = img.size  # force header decode
            except Exception:
                report["logo"] = "invalid_image"
                return None

            suffix = Path(urlparse(logo_url).path).suffix or ".png"
            # Sanitise the suffix to something Pillow can handle
            if suffix.lower() not in {".png", ".jpg", ".jpeg", ".gif", ".webp", ".bmp"}:
                suffix = ".png"
            filename = hashlib.md5(logo_url.encode()).hexdigest()[:12] + suffix
            logo_path = TEMP_DIR / filename
            logo_path.write_bytes(img_bytes)
            report["logo"] = "extracted"
            return logo_path

        except Exception as exc:
            report["logo"] = f"error ({type(exc).__name__})"
            return None

    def _find_logo_url(self, soup: BeautifulSoup, base_url: str) -> str | None:
        """Scan the page for the best logo URL candidate."""
        # 1. <link> icon tags — prefer apple-touch-icon and PNG, larger sizes
        best_score = -1
        best_href = ""
        for link in soup.find_all("link"):
            rel = " ".join(link.get("rel", [])).lower()
            if "apple-touch-icon" not in rel and "icon" not in rel:
                continue
            href = link.get("href", "")
            if not href or href.lower().endswith(".ico"):
                continue
            sizes = link.get("sizes", "0x0")
            try:
                width = int(sizes.split("x")[0])
            except Exception:
                width = 0
            score = width
            if "apple-touch-icon" in rel:
                score += 1000
            if href.lower().endswith(".png"):
                score += 500
            if score > best_score:
                best_score = score
                best_href = href

        if best_href:
            return urljoin(base_url, best_href)

        # 2. <meta property="og:image">
        try:
            tag = soup.find("meta", property="og:image")
            if tag and tag.get("content"):
                return urljoin(base_url, tag["content"])
        except Exception:
            pass

        # 3. <img> with "logo" in src or alt
        for img in soup.find_all("img"):
            src = img.get("src", "")
            alt = img.get("alt", "")
            if "logo" in src.lower() or "logo" in alt.lower():
                if src:
                    return urljoin(base_url, src)

        return None

    # ------------------------------------------------------------------
    # Step 5: Font
    # ------------------------------------------------------------------

    def _extract_font(
        self, soup: BeautifulSoup, base_url: str, report: dict
    ) -> str:
        """Return the primary font family name, or 'Calibri' as fallback."""
        # 1. Google Fonts <link> tags
        try:
            for link in soup.find_all("link", href=True):
                href = link["href"]
                if "fonts.googleapis.com" in href or "fonts.gstatic.com" in href:
                    m = re.search(r"family=([^&:+|;,\s]+)", href)
                    if m:
                        font = m.group(1).replace("+", " ").strip()
                        if font:
                            report["font_name"] = "google_fonts"
                            return font
        except Exception:
            pass

        # 2. CSS font-family on body, h1, or :root in inline <style> blocks
        try:
            css_text = "\n".join(tag.string or "" for tag in soup.find_all("style"))
            font = self._font_from_css(css_text)
            if font:
                report["font_name"] = "css_inline"
                return font
        except Exception:
            pass

        report["font_name"] = "fallback"
        return "Calibri"

    def _font_from_css(self, css_text: str) -> str | None:
        """Extract the first font-family from body / h1 / :root rules."""
        for block_m in _SELECTOR_BLOCK_RE.finditer(css_text[:MAX_CSS_BYTES]):
            font_m = _FONT_FAMILY_RE.search(block_m.group(1))
            if font_m:
                raw = font_m.group(1).strip()
                first = raw.split(",")[0].strip().strip("'\"")
                if first and first.lower() not in ("inherit", "initial", "unset", "revert"):
                    return first
        return None

    # ------------------------------------------------------------------
    # Step 6: Tagline
    # ------------------------------------------------------------------

    def _extract_tagline(self, soup: BeautifulSoup, report: dict) -> str | None:
        """Extract a short tagline from meta description or og:description."""

        def _truncate(text: str) -> str:
            if len(text) <= 100:
                return text
            m = re.search(r"[.!?]", text)
            if m:
                return text[: m.start() + 1]
            return text[:100] + "..."

        # 1. <meta name="description">
        try:
            tag = soup.find("meta", attrs={"name": "description"})
            if tag and tag.get("content", "").strip():
                report["tagline"] = "meta_description"
                return _truncate(tag["content"].strip())
        except Exception:
            pass

        # 2. <meta property="og:description">
        try:
            tag = soup.find("meta", property="og:description")
            if tag and tag.get("content", "").strip():
                report["tagline"] = "og_description"
                return _truncate(tag["content"].strip())
        except Exception:
            pass

        report["tagline"] = "not_found"
        return None
