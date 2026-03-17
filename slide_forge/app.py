"""
Streamlit web interface for slide-forge.

Run with:
    python -m streamlit run slide_forge/app.py

The public ``run_pipeline`` function at the top of this module can be imported
and called independently of Streamlit — it is used by the UI and by tests.
"""
from __future__ import annotations

from dotenv import load_dotenv
load_dotenv(dotenv_path=".env.local")

import io
import os
import tempfile
from pathlib import Path

import pandas as pd
import streamlit as st

from slide_forge.ai_analyst import DataAnalyst
from slide_forge.ai_designer import SlideDesigner
from slide_forge.brand_researcher import BrandResearcher
from slide_forge.data_processor import DataProcessor
from slide_forge.models import BrandProfile, SlideConfig
from slide_forge.slide_generator import SlideGenerator

# ---------------------------------------------------------------------------
# Public pipeline function (used by both the UI and tests)
# ---------------------------------------------------------------------------


def run_pipeline(
    data_path: Path,
    company_url: str,
    title: str,
    subtitle: str | None,
    max_slides: int,
    brand_overrides: dict | None = None,
    output_path: Path | None = None,
    audience_context: str | None = None,
) -> Path:
    """Run the full slide-forge pipeline and return the path to the .pptx file.

    This function is self-contained and has no dependency on Streamlit, making
    it easy to call from tests, scripts, or the CLI.

    Args:
        data_path: Path to the input data file (CSV, Excel, or JSON).
        company_url: Company website URL for brand research.
        title: Presentation title.
        subtitle: Optional subtitle.
        max_slides: Maximum number of slides to generate.
        brand_overrides: Optional dict of BrandProfile field overrides.
        output_path: Where to write the .pptx. Defaults to output/<slug>.pptx.
        audience_context: Optional description of the intended audience.

    Returns:
        Path to the generated .pptx file.
    """
    processor = DataProcessor()
    df, summary = processor.load(data_path)

    analyst = DataAnalyst()
    plan = analyst.analyse(df, summary, title, audience_context=audience_context)

    researcher = BrandResearcher()
    brand, _ = researcher.research_with_report(company_url)

    if brand_overrides:
        for field_name, value in brand_overrides.items():
            if value is not None and hasattr(brand, field_name):
                setattr(brand, field_name, value)

    config = SlideConfig(
        title=title,
        subtitle=subtitle or None,
        max_slides=max_slides,
    )

    designer = SlideDesigner()
    design_spec = designer.design(plan, brand, slide_count=max_slides)

    generator = SlideGenerator()
    return generator.generate(
        df, summary, brand, config,
        output_path=output_path,
        plan=plan,
        design_spec=design_spec,
    )


# ---------------------------------------------------------------------------
# Streamlit helpers
# ---------------------------------------------------------------------------


@st.cache_data(show_spinner=False)
def _cached_load(file_bytes: bytes, file_name: str):
    """Load and cache a data file. Re-runs only when the file content changes."""
    suffix = Path(file_name).suffix
    with tempfile.NamedTemporaryFile(suffix=suffix, delete=False) as tmp:
        tmp.write(file_bytes)
        tmp_path = Path(tmp.name)
    try:
        return DataProcessor().load(tmp_path)
    finally:
        try:
            tmp_path.unlink(missing_ok=True)
        except Exception:
            pass


def _colour_swatch(hex_colour: str, label: str) -> None:
    """Render a coloured square next to a hex label using inline CSS."""
    st.markdown(
        f'<div style="display:flex;align-items:center;gap:10px;margin:5px 0;">'
        f'<div style="width:22px;height:22px;background:{hex_colour};'
        f'border:1px solid #ccc;border-radius:4px;flex-shrink:0;"></div>'
        f'<span><strong>{label}:</strong> <code>{hex_colour}</code></span>'
        f'</div>',
        unsafe_allow_html=True,
    )


def _status_badge(status: str) -> str:
    """Return a colour-coded HTML badge for an extraction report status value."""
    sl = status.lower()
    positive = {
        "extracted", "fetched", "google_fonts", "css_inline",
        "meta_description", "og_description", "og:site_name", "title_tag",
    }
    neutral = {"fallback", "domain_fallback", "not_found", "derived"}
    if sl in positive or sl.startswith("derived"):
        bg, icon = "#28a745", "✓"
    elif sl in neutral or "fallback" in sl:
        bg, icon = "#fd7e14", "~"
    else:
        bg, icon = "#dc3545", "✗"
    return (
        f'<span style="background:{bg};color:white;padding:2px 9px;'
        f'border-radius:10px;font-size:0.78em;font-weight:600;">'
        f'{icon} {status}</span>'
    )


def _slide_titles_from_bytes(pptx_bytes: bytes) -> tuple[int, list[str]]:
    """Open a .pptx from bytes and return (n_slides, list of slide titles)."""
    from pptx import Presentation as PRS

    prs = PRS(io.BytesIO(pptx_bytes))
    titles: list[str] = []
    for slide in prs.slides:
        first_text = ""
        for shape in slide.shapes:
            if shape.has_text_frame:
                text = shape.text_frame.text.strip()
                if text:
                    first_text = text[:70]
                    break
        titles.append(first_text or "(untitled)")
    return len(prs.slides), titles


def _api_key_warning() -> None:
    """Show a warning if ANTHROPIC_API_KEY is not set."""
    if not os.environ.get("ANTHROPIC_API_KEY"):
        st.warning(
            "**ANTHROPIC_API_KEY not set.** "
            "AI-powered analysis and design will fall back to mechanical mode. "
            "Set the environment variable to enable AI features."
        )


# ---------------------------------------------------------------------------
# Streamlit page sections
# ---------------------------------------------------------------------------


def _section_upload() -> None:
    """Render Step 1: file upload and presentation configuration inputs."""
    st.subheader("Step 1 — Upload your data and configure the presentation")

    col_file, col_cfg = st.columns(2)

    with col_file:
        st.file_uploader(
            "Data file",
            type=["csv", "xlsx", "xls", "json"],
            key="uploaded_file",
            help="CSV, Excel (.xlsx / .xls), or JSON.",
        )
        st.text_area(
            "Who is this presentation for? (optional)",
            placeholder="e.g. Senior leadership, board meeting, team review",
            key="audience_context",
            height=80,
            help="This context is passed to the AI analyst to tailor insights.",
        )

    with col_cfg:
        st.text_input(
            "Company website URL",
            placeholder="https://example.com",
            key="company_url",
            help="We will extract brand colours, fonts, and a logo from this URL.",
        )
        st.text_input(
            "Presentation title",
            placeholder="e.g. Q4 Sales Analysis",
            key="pres_title",
        )
        st.text_input(
            "Subtitle (optional)",
            placeholder="e.g. Regional Performance Review",
            key="pres_subtitle",
        )
        st.number_input(
            "Maximum slides",
            min_value=3,
            max_value=30,
            value=10,
            key="max_slides",
        )


def _section_data_preview() -> bool:
    """Render Step 2 after a file is uploaded. Returns True if data loaded OK."""
    uploaded = st.session_state.get("uploaded_file")
    if uploaded is None:
        return False

    st.divider()
    st.subheader("Step 2 — Data preview")

    try:
        df, summary = _cached_load(uploaded.getvalue(), uploaded.name)
        st.session_state["df"] = df
        st.session_state["summary"] = summary
        st.session_state["data_ok"] = True
    except (FileNotFoundError, ValueError) as exc:
        st.session_state["data_ok"] = False
        st.error(
            "We couldn't read this file. Please check it's a valid CSV, Excel, "
            f"or JSON file.\n\nDetail: {exc}"
        )
        return False

    df: pd.DataFrame = st.session_state["df"]
    summary = st.session_state["summary"]

    if not summary.numeric_columns:
        st.warning(
            "No numeric columns found — charts won't be generated. "
            "The presentation will contain text summaries only."
        )

    st.caption(f"Showing first {min(10, len(df)):,} of {len(df):,} rows")
    st.dataframe(df.head(10), use_container_width=True)

    with st.expander("Detailed statistics", expanded=False):
        st.markdown(
            f"**{summary.row_count:,} rows** | "
            f"**{len(summary.column_names)} columns** | "
            f"Source: `{Path(summary.source_file).name}`"
        )
        ca, cb = st.columns(2)
        with ca:
            if summary.numeric_columns:
                st.markdown("**Numeric columns**")
                for col in summary.numeric_columns:
                    s = summary.key_stats.get(col, {})
                    st.markdown(
                        f"- **{col}** &mdash; "
                        f"min {s.get('min', 0):.3g}, "
                        f"max {s.get('max', 0):.3g}, "
                        f"mean {s.get('mean', 0):.3g}",
                        unsafe_allow_html=True,
                    )
        with cb:
            if summary.categorical_columns:
                st.markdown("**Categorical columns**")
                for col in summary.categorical_columns:
                    n = df[col].nunique()
                    st.markdown(f"- **{col}** ({n} unique values)")

        if summary.interesting_findings:
            st.markdown("**Interesting findings**")
            for f in summary.interesting_findings:
                st.markdown(f"- {f}")

    return True


def _do_ai_analysis() -> None:
    """Run DataAnalyst and persist the PresentationPlan in session state."""
    df = st.session_state.get("df")
    summary = st.session_state.get("summary")
    title = st.session_state.get("pres_title", "").strip() or "Presentation"
    audience = st.session_state.get("audience_context", "").strip() or None

    if df is None or summary is None:
        return

    with st.spinner("Analysing your data..."):
        try:
            analyst = DataAnalyst()
            plan = analyst.analyse(df, summary, title, audience_context=audience)
            st.session_state["plan"] = plan
        except Exception as exc:
            st.error(f"Analysis failed: {exc}")
            st.session_state.pop("plan", None)


def _section_ai_analysis() -> bool:
    """Render Step 3: AI analysis results with option to re-analyse.

    Returns True if a PresentationPlan is available in session state.
    """
    st.divider()
    st.subheader("Step 3 — AI analysis")

    _api_key_warning()

    # Auto-run on first visit (no plan yet)
    if st.session_state.get("plan") is None:
        _do_ai_analysis()

    plan = st.session_state.get("plan")

    if plan is None:
        st.error("Analysis could not complete. Please try again.")
        return False

    # Show results
    st.markdown(f"**Narrative arc:** {plan.narrative_arc}")

    with st.expander("Executive summary", expanded=True):
        st.markdown(plan.executive_summary)

    st.markdown(f"**{len(plan.insights)} insight(s) identified:**")
    for i, insight in enumerate(plan.insights, 1):
        with st.expander(f"{i}. {insight.headline}", expanded=False):
            st.markdown(insight.body)
            if insight.so_what:
                st.markdown(f"**So what:** {insight.so_what}")

    # Re-analyse button
    st.caption("Not happy with the analysis? Add guidance below and re-analyse.")
    guidance = st.text_area(
        "Additional guidance (optional)",
        placeholder="e.g. Focus on regional trends, ignore the cost column",
        key="reanalyse_guidance",
        height=60,
    )
    if st.button("Re-analyse", key="btn_reanalyse"):
        # Apply any guidance by appending to audience context
        base_audience = st.session_state.get("audience_context", "").strip()
        if guidance.strip():
            combined = f"{base_audience}. Additional focus: {guidance.strip()}" if base_audience else guidance.strip()
            st.session_state["audience_context"] = combined
        st.session_state.pop("plan", None)
        _do_ai_analysis()
        st.rerun()

    return True


def _section_brand_research() -> None:
    """Render the 'Research Brand' button and trigger research when clicked."""
    st.divider()
    st.subheader("Step 4 — Extract brand identity")

    url = st.session_state.get("company_url", "")
    if not url:
        st.info(
            "Enter a company website URL in Step 1 to extract branding automatically. "
            "You can also skip this and enter brand details manually."
        )

    if st.button("Research Brand", type="primary", key="btn_research"):
        _do_brand_research(url)


def _do_brand_research(url: str) -> None:
    """Run BrandResearcher and persist results in session state."""
    for k in ("edit_primary", "edit_secondary", "edit_accent", "edit_font", "edit_tagline"):
        st.session_state.pop(k, None)
    st.session_state.pop("pptx_bytes", None)

    with st.spinner("Researching brand identity — this may take a few seconds..."):
        if not url:
            brand = BrandProfile.default()
            report: dict = {"status": "no_url", "note": "No URL provided — using defaults."}
        else:
            try:
                brand, report = BrandResearcher().research_with_report(url)
            except Exception as exc:
                brand = BrandProfile.default()
                report = {"status": "error", "detail": str(exc)}

    if report.get("status") == "unreachable":
        st.warning(
            "We couldn't extract branding from this website. "
            "You can enter your brand details manually below."
        )
    elif report.get("status") == "fetched":
        st.success("Brand identity extracted successfully.")
    elif report.get("status") == "no_url":
        st.info("No URL provided — default brand profile applied. Fill in your details below.")

    st.session_state["brand"] = brand
    st.session_state["brand_report"] = report


def _section_brand_review_and_edit() -> None:
    """Render Steps 4 & 5 side by side: brand preview (left) and editing (right)."""
    brand: BrandProfile = st.session_state["brand"]
    report: dict = st.session_state.get("brand_report", {})

    col_preview, col_edit = st.columns(2)

    with col_preview:
        st.markdown("#### Brand profile")

        skip_keys = {"status", "fetch_error"}
        badge_rows = [
            (k, v)
            for k, v in report.items()
            if k not in skip_keys and str(v).strip()
        ]
        if badge_rows:
            lines = []
            for k, v in badge_rows:
                label = k.replace("_", " ").title()
                lines.append(
                    f'<div style="margin:3px 0;">'
                    f'<span style="color:#555;min-width:140px;display:inline-block;">'
                    f'{label}</span> {_status_badge(str(v))}</div>'
                )
            st.markdown(
                '<div style="margin-bottom:14px;">' + "".join(lines) + "</div>",
                unsafe_allow_html=True,
            )

        _colour_swatch(brand.primary_colour, "Primary colour")
        _colour_swatch(brand.secondary_colour, "Secondary colour")
        if brand.accent_colour:
            _colour_swatch(brand.accent_colour, "Accent colour")

        st.markdown(f"**Font:** {brand.font_name}")
        if brand.tagline:
            st.markdown(f"**Tagline:** *{brand.tagline}*")

        if brand.logo_path and Path(brand.logo_path).exists():
            st.markdown("**Logo:**")
            try:
                st.image(str(brand.logo_path), width=120)
            except Exception:
                st.markdown("*Logo file could not be displayed.*")
        else:
            st.markdown("**Logo:** *Not found*")

    with col_edit:
        st.markdown("#### Step 5 — Adjust brand details")
        st.caption("Any changes here override the extracted values when generating slides.")

        primary = st.color_picker(
            "Primary colour",
            value=brand.primary_colour,
            key="edit_primary",
        )
        secondary = st.color_picker(
            "Secondary colour",
            value=brand.secondary_colour,
            key="edit_secondary",
        )
        accent_default = brand.accent_colour or "#54C6EB"
        accent = st.color_picker(
            "Accent colour",
            value=accent_default,
            key="edit_accent",
        )
        font_name = st.text_input(
            "Font name",
            value=brand.font_name,
            key="edit_font",
        )
        tagline = st.text_input(
            "Tagline",
            value=brand.tagline or "",
            key="edit_tagline",
        )
        replacement_logo = st.file_uploader(
            "Replace logo (optional)",
            type=["png", "jpg", "jpeg", "webp"],
            key="edit_logo",
        )

        brand.primary_colour = primary
        brand.secondary_colour = secondary
        brand.accent_colour = accent or None
        brand.font_name = font_name.strip() or "Calibri"
        brand.tagline = tagline.strip() or None

        if replacement_logo is not None:
            logo_dir = Path("temp")
            logo_dir.mkdir(exist_ok=True)
            logo_path = logo_dir / replacement_logo.name
            logo_path.write_bytes(replacement_logo.getvalue())
            brand.logo_path = logo_path


def _section_generate() -> None:
    """Render Step 6: the generate button and download area."""
    st.divider()
    st.subheader("Step 6 — Generate and download")

    title: str = st.session_state.get("pres_title", "").strip()
    subtitle: str = st.session_state.get("pres_subtitle", "").strip()
    max_slides: int = int(st.session_state.get("max_slides", 10))

    if not title:
        st.warning("Please enter a presentation title in Step 1 before generating.")
        return

    if st.button("Generate Presentation", type="primary", key="btn_generate"):
        brand: BrandProfile = st.session_state["brand"]
        df: pd.DataFrame = st.session_state["df"]
        summary = st.session_state["summary"]
        plan = st.session_state.get("plan")

        config = SlideConfig(
            title=title,
            subtitle=subtitle or None,
            max_slides=max_slides,
        )

        with st.spinner("Designing your slides..."):
            try:
                # Run AI designer (or fallback if no API key)
                designer = SlideDesigner()
                design_spec = designer.design(plan, brand, slide_count=max_slides) if plan else None
            except Exception:
                design_spec = None

        with st.spinner("Building your slides..."):
            try:
                out_dir = Path("output")
                out_dir.mkdir(exist_ok=True)
                path = SlideGenerator().generate(
                    df, summary, brand, config,
                    plan=plan,
                    design_spec=design_spec,
                )
                pptx_bytes = path.read_bytes()
                st.session_state["pptx_bytes"] = pptx_bytes
                st.session_state["pptx_filename"] = path.name
            except Exception as exc:
                st.error(
                    "Something went wrong generating your slides. "
                    "Please try again or reduce the number of slides.\n\n"
                    f"Detail: {exc}"
                )
                return

        try:
            n, titles = _slide_titles_from_bytes(st.session_state["pptx_bytes"])
            st.session_state["n_slides"] = n
            st.session_state["slide_titles"] = titles
        except Exception:
            st.session_state["n_slides"] = None
            st.session_state["slide_titles"] = []

    if st.session_state.get("pptx_bytes"):
        n = st.session_state.get("n_slides")
        filename = st.session_state.get("pptx_filename", "presentation.pptx")
        titles = st.session_state.get("slide_titles", [])

        if n:
            st.success(f"{n} slides generated successfully.")

        st.download_button(
            label="Download Presentation (.pptx)",
            data=st.session_state["pptx_bytes"],
            file_name=filename,
            mime=(
                "application/vnd.openxmlformats-officedocument"
                ".presentationml.presentation"
            ),
            type="primary",
        )

        if titles:
            st.markdown("**Presentation contents:**")
            for i, t in enumerate(titles, 1):
                st.markdown(f"{i}. {t}")


# ---------------------------------------------------------------------------
# Main entry point
# ---------------------------------------------------------------------------


def main() -> None:
    """Run the Streamlit application."""
    st.set_page_config(
        page_title="Slide Forge",
        page_icon="📊",
        layout="wide",
    )

    st.title("Slide Forge")
    st.markdown("*Turn your data into branded presentations — in minutes.*")
    st.divider()

    _section_upload()

    data_ok = _section_data_preview()

    if data_ok:
        analysis_ok = _section_ai_analysis()
    else:
        analysis_ok = False

    if analysis_ok:
        _section_brand_research()

    if st.session_state.get("brand") is not None:
        _section_brand_review_and_edit()

    if (
        st.session_state.get("brand") is not None
        and st.session_state.get("df") is not None
    ):
        _section_generate()


if __name__ == "__main__":
    main()
