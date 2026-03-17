"""
Slide generation module — creates branded PowerPoint presentations.

Two rendering paths:
  1. AI-driven path: uses a SlideDesignSpec produced by SlideDesigner to render
     each slide according to Claude's design instructions.
  2. Fallback path: uses DataSummary.findings for mechanical, heuristic slides.
     This path is preserved for backward compatibility.

All charts are native pptx objects and remain fully editable in PowerPoint.
"""
from __future__ import annotations

import datetime
import re
from pathlib import Path

import pandas as pd
from pptx import Presentation
from pptx.chart.data import ChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Cm, Inches, Pt

from slide_forge.models import (
    BrandProfile,
    DataSummary,
    Finding,
    HighlightStat,
    SlideConfig,
    SlideDesignSpec,
    SlideLayout,
    SlideSpec,
)

# ---------------------------------------------------------------------------
# Layout constants (shared between both rendering paths)
# ---------------------------------------------------------------------------
SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)

# Legacy margins (fallback path)
MARGIN_L = Cm(1.5)
MARGIN_R = Cm(1.5)
MARGIN_T = Cm(1.0)
MARGIN_B = Cm(1.0)

# AI-path margins (slightly wider for breathing room)
AI_MARGIN_L = Cm(2.0)
AI_MARGIN_R = Cm(2.0)
AI_MARGIN_T = Cm(1.5)
AI_MARGIN_B = Cm(1.5)

CONTENT_W = SLIDE_W - MARGIN_L - MARGIN_R
AI_CONTENT_W = SLIDE_W - AI_MARGIN_L - AI_MARGIN_R

HEADING_H = Cm(1.6)
FOOTER_H = Cm(0.7)
FOOTER_TOP = SLIDE_H - MARGIN_B - FOOTER_H

CONTENT_TOP = MARGIN_T + HEADING_H + Cm(0.3)
CONTENT_H = FOOTER_TOP - CONTENT_TOP - Cm(0.2)

# AI-path content area
AI_HEADING_TOP = AI_MARGIN_T
AI_HEADING_H = Cm(1.8)
AI_CONTENT_TOP = AI_HEADING_TOP + AI_HEADING_H + Cm(0.3)
AI_FOOTER_TOP = SLIDE_H - AI_MARGIN_B - FOOTER_H
AI_CONTENT_H = AI_FOOTER_TOP - AI_CONTENT_TOP - Cm(0.2)

DARK_GREY = "#333333"
LIGHT_GREY = "#888888"
WHITE = "#FFFFFF"

# ---------------------------------------------------------------------------
# Auto-shape type integers (MSO_AUTO_SHAPE_TYPE enumeration)
# ---------------------------------------------------------------------------
_RECT = 1
_ROUNDED_RECT = 5
_ISOSCELES_TRIANGLE = 7
_OVAL = 9
_PENTAGON = 56
_STAR_5_POINT = 92
_UP_ARROW = 131
_DOWN_ARROW = 133

# Icon name → auto-shape-type integer
_SIMPLE_ICON_SHAPES: dict[str, int] = {
    "trend-up": _UP_ARROW,
    "trend-down": _DOWN_ARROW,
    "warning": _ISOSCELES_TRIANGLE,
    "star": _STAR_5_POINT,
    "trophy": _PENTAGON,
}

# Icons rendered as text glyphs
_GLYPH_ICONS: dict[str, str] = {
    "pound-sign": "£",
}


# ---------------------------------------------------------------------------
# SlideGenerator
# ---------------------------------------------------------------------------


class SlideGenerator:
    """Generates a branded .pptx presentation from a dataset and brand profile."""

    def generate(
        self,
        df: pd.DataFrame,
        summary: DataSummary,
        brand: BrandProfile,
        config: SlideConfig,
        output_path: Path | None = None,
        *,
        plan=None,  # PresentationPlan | None — not imported to keep fallback clean
        design_spec: SlideDesignSpec | None = None,
    ) -> Path:
        """Generate a PowerPoint file and return its path.

        When *design_spec* is provided the AI-driven rendering path is used.
        Otherwise the fallback path uses Summary.findings.

        Args:
            df: Cleaned DataFrame to visualise.
            summary: Pre-computed DataSummary (used in fallback path and for
                     chart data lookup in AI path).
            brand: Company brand profile (colours, font, logo).
            config: Presentation configuration (title, max slides, etc.).
            output_path: Where to save the file. Defaults to output/<slug>.pptx.
            plan: Optional PresentationPlan (informational; not currently used
                  directly by the generator).
            design_spec: Optional SlideDesignSpec from SlideDesigner.

        Returns:
            Path to the generated .pptx file.
        """
        if output_path is None:
            out_dir = Path("output")
            out_dir.mkdir(exist_ok=True)
            output_path = out_dir / f"{self._slugify(config.title)}.pptx"

        prs = Presentation()
        prs.slide_width = SLIDE_W
        prs.slide_height = SLIDE_H
        blank = self._blank_layout(prs)

        if design_spec is not None:
            self._render_from_spec(prs, blank, df, summary, brand, config, design_spec)
        else:
            self._render_fallback(prs, blank, df, summary, brand, config)

        output_path.parent.mkdir(parents=True, exist_ok=True)
        prs.save(str(output_path))
        return output_path

    # ==================================================================
    # AI-driven rendering path
    # ==================================================================

    def _render_from_spec(
        self,
        prs: Presentation,
        blank,
        df: pd.DataFrame,
        summary: DataSummary,
        brand: BrandProfile,
        config: SlideConfig,
        spec: SlideDesignSpec,
    ) -> None:
        """Render all slides from the AI design spec."""
        for slide_spec in spec.slides:
            slide = prs.slides.add_slide(blank)
            slide_num = len(prs.slides)
            stype = slide_spec.slide_type

            if stype == "title":
                self._render_title_slide(slide, slide_spec, brand, config)
            elif stype == "executive_summary":
                self._render_exec_summary_slide(slide, slide_spec, brand)
                self._add_footer(slide, brand, slide_num)
            elif stype == "insight":
                self._render_insight_slide(slide, slide_spec, df, summary, brand)
                self._add_footer(slide, brand, slide_num)
            elif stype == "closing":
                self._render_closing_slide(slide, slide_spec, brand)
                self._add_footer(slide, brand, slide_num)
            else:
                # Unknown type — render as a generic content slide
                self._render_generic_slide(slide, slide_spec, brand)
                self._add_footer(slide, brand, slide_num)

    # ------------------------------------------------------------------
    # AI slide builders
    # ------------------------------------------------------------------

    def _render_title_slide(
        self,
        slide,
        spec: SlideSpec,
        brand: BrandProfile,
        config: SlideConfig,
    ) -> None:
        """Render an AI-designed title slide."""
        layout = spec.layout

        # Logo — top-left
        self._add_logo(slide, brand.logo_path, max_height_cm=2.0, left=AI_MARGIN_L, top=AI_MARGIN_T)

        # Headline (use config title as authoritative)
        title_text = config.title or spec.headline
        title_top = Inches(2.5)
        self._add_text(
            slide,
            title_text,
            left=AI_MARGIN_L,
            top=title_top,
            width=AI_CONTENT_W,
            height=Pt(layout.title_size_pt) * 1.8,
            font_size=layout.title_size_pt,
            bold=True,
            colour=brand.primary_colour,
            font_name=brand.font_name,
            align=PP_ALIGN.CENTER,
        )

        # Subtitle
        subtitle = config.subtitle or spec.subtitle
        if subtitle:
            self._add_text(
                slide,
                subtitle,
                left=AI_MARGIN_L,
                top=title_top + Inches(1.4),
                width=AI_CONTENT_W,
                height=Inches(0.7),
                font_size=layout.subtitle_size_pt,
                bold=False,
                colour=brand.secondary_colour,
                font_name=brand.font_name,
                align=PP_ALIGN.CENTER,
            )

        # Date — bottom right
        today = datetime.date.today()
        date_str = f"{today.day} {today.strftime('%B %Y')}"
        self._add_text(
            slide,
            date_str,
            left=SLIDE_W - AI_MARGIN_R - Inches(2.5),
            top=SLIDE_H - AI_MARGIN_B - Cm(0.8),
            width=Inches(2.5),
            height=Cm(0.8),
            font_size=9,
            bold=False,
            colour=LIGHT_GREY,
            font_name=brand.font_name,
            align=PP_ALIGN.RIGHT,
        )

    def _render_exec_summary_slide(
        self,
        slide,
        spec: SlideSpec,
        brand: BrandProfile,
    ) -> None:
        """Render an AI-designed executive summary slide."""
        layout = spec.layout

        # Accent bar on the left (if requested)
        if layout.accent_bar:
            bar_colour = (
                brand.primary_colour
                if layout.accent_bar_colour == "primary"
                else brand.secondary_colour
            )
            self._add_vertical_bar(slide, bar_colour, AI_MARGIN_L, AI_CONTENT_TOP, AI_CONTENT_H)

        # Headline
        self._add_ai_heading(slide, spec.headline, brand)

        # Icon — top right
        if spec.icon and layout.icon_position == "top_right":
            icon_left = SLIDE_W - AI_MARGIN_R - Cm(2.0)
            self._add_icon(slide, spec.icon, brand, icon_left, AI_HEADING_TOP, size_cm=1.5)

        # Body text
        body = spec.body or ""
        text_left = AI_MARGIN_L + (Cm(0.7) if layout.accent_bar else Cm(0))
        text_width = AI_CONTENT_W - (Cm(0.7) if layout.accent_bar else Cm(0)) - Cm(2.5)

        txBox = slide.shapes.add_textbox(text_left, AI_CONTENT_TOP, text_width, AI_CONTENT_H)
        tf = txBox.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        run = p.add_run()
        run.text = body
        run.font.size = Pt(16)
        run.font.name = brand.font_name
        run.font.color.rgb = self._hex_to_rgb(DARK_GREY)

    def _render_insight_slide(
        self,
        slide,
        spec: SlideSpec,
        df: pd.DataFrame,
        summary: DataSummary,
        brand: BrandProfile,
    ) -> None:
        """Render an AI-designed insight slide with text left, chart right."""
        layout = spec.layout

        # Heading — full width
        self._add_ai_heading(slide, spec.headline, brand)

        # Compute column widths from chart_width_pct
        chart_pct = layout.chart_width_pct / 100
        gap_pct = 0.05
        text_pct = 1.0 - chart_pct - gap_pct

        total_w = float(AI_CONTENT_W)
        text_w = int(total_w * text_pct)
        chart_w = int(total_w * chart_pct)
        gap_w = int(total_w * gap_pct)

        if layout.text_position == "left":
            text_left = AI_MARGIN_L
            chart_left = AI_MARGIN_L + text_w + gap_w
        else:
            chart_left = AI_MARGIN_L
            text_left = AI_MARGIN_L + chart_w + gap_w

        content_top = AI_CONTENT_TOP
        content_h = int(float(AI_CONTENT_H))

        # ---- Text column ----
        # Icon in text column header (if specified)
        icon_reserved = Cm(0)
        if spec.icon:
            icon_size = Cm(1.2)
            self._add_icon(slide, spec.icon, brand, text_left, content_top, size_cm=1.2)
            icon_reserved = icon_size + Cm(0.2)

        # Body text
        body_top = content_top + int(float(icon_reserved))
        body_h = int(content_h * 0.55)
        if spec.body:
            txBox = slide.shapes.add_textbox(text_left, body_top, text_w, body_h)
            tf = txBox.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            run = p.add_run()
            run.text = spec.body
            run.font.size = Pt(14)
            run.font.name = brand.font_name
            run.font.color.rgb = self._hex_to_rgb(DARK_GREY)

        # So What? callout box
        if spec.so_what and layout.so_what_style == "accent_box":
            so_what_top = content_top + int(content_h * 0.60)
            so_what_h = int(content_h * 0.38)
            self._add_so_what_box(
                slide, spec.so_what, brand,
                text_left, so_what_top, text_w, so_what_h,
            )
        elif spec.so_what:
            so_what_top = content_top + int(content_h * 0.62)
            self._add_text(
                slide,
                f"So what:  {spec.so_what}",
                left=text_left,
                top=so_what_top,
                width=text_w,
                height=int(content_h * 0.36),
                font_size=12,
                bold=False,
                colour=DARK_GREY,
                font_name=brand.font_name,
            )

        # ---- Chart column ----
        chart_top = content_top
        chart_h = content_h

        # Stat highlight above chart
        if spec.highlight_stat:
            stat_h, label_h = self._add_stat_highlight(
                slide, spec.highlight_stat, brand,
                chart_left, chart_top, chart_w,
            )
            chart_top = chart_top + int(float(stat_h)) + int(float(label_h)) + int(float(Cm(0.3)))
            chart_h = content_h - int(float(stat_h)) - int(float(label_h)) - int(float(Cm(0.3)))

        # Chart
        if spec.chart_type and spec.chart_type not in ("none", "stat_highlight", ""):
            try:
                chart_data = self._prepare_ai_chart_data(df, summary, spec)
                pptx_type = self._pptx_chart_type(spec.chart_type)
                frame = slide.shapes.add_chart(
                    pptx_type, chart_left, chart_top, chart_w, chart_h, chart_data
                )
                self._style_ai_chart(frame.chart, brand, spec.chart_type)
            except Exception:  # noqa: BLE001
                pass  # Chart failures are non-fatal

    def _render_closing_slide(
        self,
        slide,
        spec: SlideSpec,
        brand: BrandProfile,
    ) -> None:
        """Render an AI-designed closing/takeaways slide."""
        self._add_ai_heading(slide, spec.headline, brand)

        layout = spec.layout
        items = spec.items or []
        content_top = AI_CONTENT_TOP
        content_h = int(float(AI_CONTENT_H))

        # Icon — top right
        if spec.icon:
            icon_left = SLIDE_W - AI_MARGIN_R - Cm(2.0)
            self._add_icon(slide, spec.icon, brand, icon_left, AI_HEADING_TOP, size_cm=1.5)

        # Items — bullet list or simple 3-col grid
        if items:
            items_h = int(content_h * 0.65)
            if layout.items_layout == "grid_3col" and len(items) >= 3:
                col_w = int(float(AI_CONTENT_W) / 3) - int(float(Cm(0.5)))
                for i, item in enumerate(items[:3]):
                    col_left = AI_MARGIN_L + i * (col_w + int(float(Cm(0.5))))
                    # Accent block
                    block = slide.shapes.add_shape(
                        _ROUNDED_RECT, col_left, content_top, col_w, int(items_h * 0.7)
                    )
                    block.fill.solid()
                    block.fill.fore_color.rgb = self._hex_to_rgb(
                        self._lighten_colour(brand.secondary_colour, 0.88)
                    )
                    block.line.fill.background()
                    # Item text inside block
                    self._add_text(
                        slide, item,
                        left=col_left + int(float(Cm(0.3))),
                        top=content_top + int(float(Cm(0.3))),
                        width=col_w - int(float(Cm(0.6))),
                        height=int(items_h * 0.7) - int(float(Cm(0.6))),
                        font_size=14, bold=False,
                        colour=DARK_GREY, font_name=brand.font_name,
                    )
            else:
                txBox = slide.shapes.add_textbox(
                    AI_MARGIN_L, content_top, AI_CONTENT_W - Cm(3), items_h
                )
                tf = txBox.text_frame
                tf.word_wrap = True
                for i, item in enumerate(items[:4]):
                    p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
                    p.space_before = Pt(8)
                    run = p.add_run()
                    run.text = f"\u2022  {item}"
                    run.font.size = Pt(16)
                    run.font.name = brand.font_name
                    run.font.color.rgb = self._hex_to_rgb(DARK_GREY)

        # Closing statement — bottom
        if spec.closing_statement:
            stmt_top = content_top + int(content_h * 0.72)
            self._add_text(
                slide,
                spec.closing_statement,
                left=AI_MARGIN_L,
                top=stmt_top,
                width=AI_CONTENT_W,
                height=int(content_h * 0.25),
                font_size=13,
                bold=True,
                colour=brand.primary_colour,
                font_name=brand.font_name,
                align=PP_ALIGN.CENTER,
            )

    def _render_generic_slide(
        self,
        slide,
        spec: SlideSpec,
        brand: BrandProfile,
    ) -> None:
        """Render an unknown slide type as a simple heading + body."""
        self._add_ai_heading(slide, spec.headline, brand)
        if spec.body:
            txBox = slide.shapes.add_textbox(
                AI_MARGIN_L, AI_CONTENT_TOP, AI_CONTENT_W, AI_CONTENT_H
            )
            tf = txBox.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            run = p.add_run()
            run.text = spec.body
            run.font.size = Pt(14)
            run.font.name = brand.font_name
            run.font.color.rgb = self._hex_to_rgb(DARK_GREY)

    # ------------------------------------------------------------------
    # AI shared helpers
    # ------------------------------------------------------------------

    def _add_ai_heading(self, slide, text: str, brand: BrandProfile) -> None:
        """Add a heading using the AI-path margins."""
        self._add_text(
            slide,
            text,
            left=AI_MARGIN_L,
            top=AI_HEADING_TOP,
            width=AI_CONTENT_W,
            height=AI_HEADING_H,
            font_size=28,
            bold=True,
            colour=brand.primary_colour,
            font_name=brand.font_name,
            align=PP_ALIGN.LEFT,
        )

    def _add_vertical_bar(
        self, slide, colour: str, left, top, height, width=None
    ) -> None:
        """Add a thin vertical accent bar."""
        bar_w = width or Cm(0.3)
        bar = slide.shapes.add_shape(_RECT, left, top, bar_w, height)
        bar.fill.solid()
        bar.fill.fore_color.rgb = self._hex_to_rgb(colour)
        bar.line.fill.background()

    def _add_stat_highlight(
        self,
        slide,
        stat: HighlightStat,
        brand: BrandProfile,
        left,
        top,
        width,
    ) -> tuple:
        """Render a large-number stat highlight. Returns (value_height, label_height)."""
        stat_h = Cm(3.5)
        label_h = Cm(1.2)

        self._add_text(
            slide,
            stat.value,
            left=left,
            top=top,
            width=width,
            height=stat_h,
            font_size=64,
            bold=True,
            colour=brand.primary_colour,
            font_name=brand.font_name,
            align=PP_ALIGN.CENTER,
        )
        self._add_text(
            slide,
            stat.label,
            left=left,
            top=top + stat_h,
            width=width,
            height=label_h,
            font_size=12,
            bold=False,
            colour=LIGHT_GREY,
            font_name=brand.font_name,
            align=PP_ALIGN.CENTER,
        )
        return stat_h, label_h

    def _add_so_what_box(
        self,
        slide,
        text: str,
        brand: BrandProfile,
        left,
        top,
        width,
        height,
    ) -> None:
        """Render a So What? callout box: light background + left border bar + italic text."""
        light_bg = self._lighten_colour(brand.secondary_colour, 0.88)
        # Background rounded rectangle
        bg = slide.shapes.add_shape(_ROUNDED_RECT, left, top, width, height)
        bg.fill.solid()
        bg.fill.fore_color.rgb = self._hex_to_rgb(light_bg)
        bg.line.fill.background()

        # Left border bar
        border = slide.shapes.add_shape(_RECT, left, top, Cm(0.25), height)
        border.fill.solid()
        border.fill.fore_color.rgb = self._hex_to_rgb(brand.primary_colour)
        border.line.fill.background()

        # Text (offset from border)
        txt_left = left + Cm(0.5)
        txt_width = width - Cm(0.7)
        txBox = slide.shapes.add_textbox(
            txt_left, top + Cm(0.15), txt_width, height - Cm(0.3)
        )
        tf = txBox.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]

        label_run = p.add_run()
        label_run.text = "So what:  "
        label_run.font.bold = True
        label_run.font.size = Pt(12)
        label_run.font.color.rgb = self._hex_to_rgb(brand.primary_colour)
        label_run.font.name = brand.font_name

        body_run = p.add_run()
        body_run.text = text
        body_run.font.size = Pt(12)
        body_run.font.italic = True
        body_run.font.color.rgb = self._hex_to_rgb(DARK_GREY)
        body_run.font.name = brand.font_name

    def _add_icon(
        self,
        slide,
        icon_name: str | None,
        brand: BrandProfile,
        left,
        top,
        size_cm: float = 1.2,
    ) -> None:
        """Render a small icon shape in the brand accent (or secondary) colour."""
        if not icon_name:
            return
        size = Cm(size_cm)
        icon_colour = brand.accent_colour or brand.secondary_colour
        try:
            if icon_name in _SIMPLE_ICON_SHAPES:
                shape = slide.shapes.add_shape(
                    _SIMPLE_ICON_SHAPES[icon_name], left, top, size, size
                )
                shape.fill.solid()
                shape.fill.fore_color.rgb = self._hex_to_rgb(icon_colour)
                shape.line.fill.background()
            elif icon_name in _GLYPH_ICONS:
                txBox = slide.shapes.add_textbox(left, top, size, size)
                tf = txBox.text_frame
                p = tf.paragraphs[0]
                p.alignment = PP_ALIGN.CENTER
                run = p.add_run()
                run.text = _GLYPH_ICONS[icon_name]
                run.font.size = Pt(int(size_cm * 22))
                run.font.bold = True
                run.font.color.rgb = self._hex_to_rgb(icon_colour)
                run.font.name = brand.font_name
            elif icon_name in ("target",):
                # Two concentric ovals
                outer = slide.shapes.add_shape(_OVAL, left, top, size, size)
                outer.fill.solid()
                outer.fill.fore_color.rgb = self._hex_to_rgb(icon_colour)
                outer.line.fill.background()
                offset = size // 4
                inner_size = size // 2
                inner = slide.shapes.add_shape(
                    _OVAL, left + offset, top + offset, inner_size, inner_size
                )
                inner.fill.solid()
                inner.fill.fore_color.rgb = self._hex_to_rgb(WHITE)
                inner.line.fill.background()
            elif icon_name == "users":
                # Two overlapping ovals
                oval_w = int(size * 0.65)
                o1 = slide.shapes.add_shape(_OVAL, left, top + size // 4, oval_w, size // 2)
                o1.fill.solid()
                o1.fill.fore_color.rgb = self._hex_to_rgb(icon_colour)
                o1.line.fill.background()
                o2 = slide.shapes.add_shape(
                    _OVAL, left + size // 3, top + size // 4, oval_w, size // 2
                )
                o2.fill.solid()
                o2.fill.fore_color.rgb = self._hex_to_rgb(
                    self._lighten_colour(icon_colour, 0.3)
                )
                o2.line.fill.background()
            elif icon_name == "chart-bar":
                # Three rectangles of different heights
                bar_w = size // 4
                heights = [int(size * 0.5), int(size * 1.0), int(size * 0.7)]
                for i, bar_h in enumerate(heights):
                    bar_top = top + size - bar_h
                    bar_left = left + i * (bar_w + int(float(Cm(0.05))))
                    bar = slide.shapes.add_shape(_RECT, bar_left, bar_top, bar_w, bar_h)
                    bar.fill.solid()
                    bar.fill.fore_color.rgb = self._hex_to_rgb(icon_colour)
                    bar.line.fill.background()
            elif icon_name in ("lightbulb", "calendar", "location-pin"):
                shape = slide.shapes.add_shape(_ROUNDED_RECT, left, top, size, size)
                shape.fill.solid()
                shape.fill.fore_color.rgb = self._hex_to_rgb(icon_colour)
                shape.line.fill.background()
            else:
                # Fallback: coloured square
                shape = slide.shapes.add_shape(_RECT, left, top, size, size)
                shape.fill.solid()
                shape.fill.fore_color.rgb = self._hex_to_rgb(icon_colour)
                shape.line.fill.background()
        except Exception:  # noqa: BLE001
            pass  # Icons are decorative; never fail the generation

    # ------------------------------------------------------------------
    # AI chart helpers
    # ------------------------------------------------------------------

    def _prepare_ai_chart_data(
        self,
        df: pd.DataFrame,
        summary: DataSummary,
        spec: SlideSpec,
    ) -> ChartData:
        """Build ChartData from a SlideSpec's chart_data_spec."""
        cds = spec.chart_data_spec or {}
        x_col = cds.get("x_column")
        y_col = cds.get("y_column")
        aggregation = cds.get("aggregation", "sum")
        sort_order = cds.get("sort", "descending")
        ascending = sort_order == "ascending"

        cats: list
        vals: list

        if spec.chart_type == "line" and x_col and x_col in df.columns and y_col and y_col in df.columns:
            try:
                tmp = df[[x_col, y_col]].copy()
                tmp[x_col] = pd.to_datetime(tmp[x_col])
                tmp = tmp.dropna().sort_values(x_col)
                cats = [d.strftime("%d %b %Y") for d in tmp[x_col]]
                vals = [round(float(v), 2) for v in tmp[y_col]]
            except Exception:  # noqa: BLE001
                cats, vals = self._index_series(df[y_col]) if y_col in df.columns else ([], [])
        elif x_col and x_col in df.columns and y_col and y_col in df.columns:
            try:
                agg_fn = {"sum": "sum", "mean": "mean", "count": "count"}.get(
                    aggregation, "sum"
                )
                grouped = df.groupby(x_col)[y_col].agg(agg_fn).sort_values(ascending=ascending)
                cats = [str(c) for c in grouped.index.tolist()[:12]]
                vals = [round(float(v), 2) for v in grouped.values[:12]]
            except Exception:  # noqa: BLE001
                cats, vals = self._index_series(df[y_col])
        elif y_col and y_col in df.columns:
            cats, vals = self._index_series(df[y_col])
        else:
            # Try to find a numeric column from summary as last resort
            if summary.numeric_columns:
                col = summary.numeric_columns[0]
                cats, vals = self._index_series(df[col])
                y_col = col
            else:
                cats, vals = [], []

        chart_data = ChartData()
        chart_data.categories = cats
        series_name = (y_col or "Value").replace("_", " ").title()
        chart_data.add_series(series_name, tuple(vals))
        return chart_data

    def _pptx_chart_type(self, chart_type: str):
        """Map a chart type string to the pptx XL_CHART_TYPE constant."""
        mapping = {
            "line": XL_CHART_TYPE.LINE,
            "bar": XL_CHART_TYPE.COLUMN_CLUSTERED,
            "horizontal_bar": XL_CHART_TYPE.BAR_CLUSTERED,
        }
        return mapping.get(chart_type, XL_CHART_TYPE.COLUMN_CLUSTERED)

    def _style_ai_chart(self, chart, brand: BrandProfile, chart_type: str) -> None:
        """Apply brand styling to an AI-path chart."""
        try:
            series = chart.series[0]
            series.format.fill.solid()
            series.format.fill.fore_color.rgb = self._hex_to_rgb(brand.primary_colour)
        except Exception:
            pass
        for attr in ("value_axis", "category_axis"):
            try:
                axis = getattr(chart, attr)
                axis.has_major_gridlines = False
                axis.tick_labels.font.size = Pt(10)
                axis.tick_labels.font.name = brand.font_name
            except Exception:
                pass
        try:
            chart.chart_area.format.line.fill.background()
        except Exception:
            pass
        try:
            chart.plot_area.format.line.fill.background()
        except Exception:
            pass
        try:
            chart.has_title = False
        except Exception:
            pass

    # ==================================================================
    # Fallback rendering path (Phase 3 behaviour — unchanged)
    # ==================================================================

    def _render_fallback(
        self,
        prs: Presentation,
        blank,
        df: pd.DataFrame,
        summary: DataSummary,
        brand: BrandProfile,
        config: SlideConfig,
    ) -> None:
        """Render slides using the original heuristic approach."""
        self._add_title_slide(prs, blank, brand, config)
        self._add_overview_slide(prs, blank, df, summary, brand)

        findings = summary.findings
        finding_budget = max(0, config.max_slides - 3)

        if finding_budget > 0 and findings:
            if finding_budget >= len(findings):
                for f in findings:
                    self._add_finding_slide(prs, blank, df, summary, brand, f)
            else:
                individual_n = max(0, finding_budget - 1)
                for f in findings[:individual_n]:
                    self._add_finding_slide(prs, blank, df, summary, brand, f)
                self._add_overflow_slide(prs, blank, brand, findings[individual_n:])

        self._add_summary_slide(prs, blank, summary, brand)

    # ------------------------------------------------------------------
    # Fallback slide builders (unchanged from Phase 3)
    # ------------------------------------------------------------------

    def _blank_layout(self, prs: Presentation):
        for layout in prs.slide_layouts:
            if len(layout.placeholders) == 0:
                return layout
        return prs.slide_layouts[-1]

    def _add_title_slide(
        self, prs: Presentation, layout, brand: BrandProfile, config: SlideConfig
    ) -> None:
        slide = prs.slides.add_slide(layout)
        centre_x = MARGIN_L
        centre_w = CONTENT_W

        self._add_logo(slide, brand.logo_path, max_height_cm=2.0, left=MARGIN_L, top=MARGIN_T)

        title_top = Inches(2.5)
        self._add_text(
            slide, config.title,
            left=centre_x, top=title_top,
            width=centre_w, height=Inches(1.2),
            font_size=40, bold=True,
            colour=brand.primary_colour, font_name=brand.font_name,
            align=PP_ALIGN.CENTER,
        )
        if config.subtitle:
            self._add_text(
                slide, config.subtitle,
                left=centre_x, top=title_top + Inches(1.3),
                width=centre_w, height=Inches(0.7),
                font_size=22, bold=False,
                colour=brand.secondary_colour, font_name=brand.font_name,
                align=PP_ALIGN.CENTER,
            )

        today = datetime.date.today()
        date_str = f"{today.day} {today.strftime('%B %Y')}"
        self._add_text(
            slide, date_str,
            left=SLIDE_W - MARGIN_R - Inches(2.5),
            top=SLIDE_H - MARGIN_B - Cm(0.8),
            width=Inches(2.5), height=Cm(0.8),
            font_size=9, bold=False,
            colour=LIGHT_GREY, font_name=brand.font_name,
            align=PP_ALIGN.RIGHT,
        )

    def _add_overview_slide(
        self, prs, layout, df, summary: DataSummary, brand: BrandProfile
    ) -> None:
        slide = prs.slides.add_slide(layout)
        slide_num = len(prs.slides)
        self._add_heading(slide, "Data Overview", brand)
        self._add_footer(slide, brand, slide_num)

        bar = slide.shapes.add_shape(_RECT, MARGIN_L, CONTENT_TOP, Cm(0.3), CONTENT_H)
        bar.fill.solid()
        bar.fill.fore_color.rgb = self._hex_to_rgb(brand.secondary_colour)
        bar.line.fill.background()

        source_name = Path(summary.source_file).name
        date_col = self._find_date_column(df)
        lines: list[tuple[str, bool]] = [
            (f"Source:  {source_name}", False),
            (f"Rows:  {summary.row_count:,}   |   Columns:  {len(summary.column_names)}", False),
            ("", False),
            ("Numeric columns:", False),
        ]
        for col in summary.numeric_columns:
            lines.append((f"\u2022  {col.replace('_', ' ').title()}", True))
        lines.append(("", False))
        lines.append(("Categorical columns:", False))
        for col in summary.categorical_columns:
            lines.append((f"\u2022  {col.replace('_', ' ').title()}", True))
        if date_col:
            try:
                dates = pd.to_datetime(df[date_col]).dropna()
                date_range = (
                    f"{dates.min().strftime('%d %b %Y')} \u2014 "
                    f"{dates.max().strftime('%d %b %Y')}"
                )
                lines.append(("", False))
                lines.append((f"Date range:  {date_range}", False))
            except Exception:
                pass

        text_left = MARGIN_L + Cm(0.7)
        text_width = CONTENT_W - Cm(0.7)
        txBox = slide.shapes.add_textbox(text_left, CONTENT_TOP, text_width, CONTENT_H)
        tf = txBox.text_frame
        tf.word_wrap = True
        for i, (text, is_bullet) in enumerate(lines):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.space_before = Pt(1)
            run = p.add_run()
            run.text = text
            run.font.name = brand.font_name
            if is_bullet:
                run.font.size = Pt(13)
                run.font.color.rgb = self._hex_to_rgb(DARK_GREY)
            elif text == "":
                run.font.size = Pt(6)
            elif text.endswith(":"):
                run.font.size = Pt(13)
                run.font.bold = True
                run.font.color.rgb = self._hex_to_rgb(brand.secondary_colour)
            else:
                run.font.size = Pt(14)
                run.font.color.rgb = self._hex_to_rgb(DARK_GREY)

    def _add_finding_slide(
        self, prs, layout, df, summary: DataSummary, brand: BrandProfile, finding: Finding
    ) -> None:
        slide = prs.slides.add_slide(layout)
        slide_num = len(prs.slides)
        self._add_heading(slide, finding.heading, brand)
        self._add_footer(slide, brand, slide_num)

        so_what_h = Cm(2.0)
        gap = Cm(0.3)
        chart_h = CONTENT_H - so_what_h - gap
        chart_top = CONTENT_TOP
        so_what_top = chart_top + chart_h + gap

        self._add_chart(slide, df, summary, finding, brand,
                        left=MARGIN_L, top=chart_top, width=CONTENT_W, height=chart_h)

        so_what_label = slide.shapes.add_textbox(MARGIN_L, so_what_top, CONTENT_W, so_what_h)
        tf = so_what_label.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        label_run = p.add_run()
        label_run.text = "So What?  "
        label_run.font.bold = True
        label_run.font.size = Pt(12)
        label_run.font.color.rgb = self._hex_to_rgb(brand.primary_colour)
        label_run.font.name = brand.font_name
        body_run = p.add_run()
        body_run.text = finding.so_what
        body_run.font.size = Pt(12)
        body_run.font.italic = True
        body_run.font.color.rgb = self._hex_to_rgb(DARK_GREY)
        body_run.font.name = brand.font_name

    def _add_overflow_slide(self, prs, layout, brand: BrandProfile, findings: list) -> None:
        slide = prs.slides.add_slide(layout)
        slide_num = len(prs.slides)
        self._add_heading(slide, "Additional Observations", brand)
        self._add_footer(slide, brand, slide_num)

        txBox = slide.shapes.add_textbox(MARGIN_L, CONTENT_TOP, CONTENT_W, CONTENT_H)
        tf = txBox.text_frame
        tf.word_wrap = True
        for i, f in enumerate(findings):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.space_before = Pt(4)
            run = p.add_run()
            run.text = f"\u2022  {f.heading}"
            run.font.size = Pt(14)
            run.font.name = brand.font_name
            run.font.color.rgb = self._hex_to_rgb(DARK_GREY)
            p2 = tf.add_paragraph()
            p2.space_before = Pt(2)
            r2 = p2.add_run()
            r2.text = f"   {f.so_what}"
            r2.font.size = Pt(11)
            r2.font.italic = True
            r2.font.name = brand.font_name
            r2.font.color.rgb = self._hex_to_rgb(LIGHT_GREY)
            if i < len(findings) - 1:
                tf.add_paragraph()

    def _add_summary_slide(self, prs, layout, summary: DataSummary, brand: BrandProfile) -> None:
        slide = prs.slides.add_slide(layout)
        slide_num = len(prs.slides)
        self._add_heading(slide, "Key Takeaways", brand)
        self._add_footer(slide, brand, slide_num)

        findings_to_show = summary.findings[:5] if summary.findings else []
        fallback_texts = summary.interesting_findings[:5]

        txBox = slide.shapes.add_textbox(MARGIN_L, CONTENT_TOP, CONTENT_W - Inches(2), CONTENT_H)
        tf = txBox.text_frame
        tf.word_wrap = True
        items = [f.heading for f in findings_to_show] if findings_to_show else fallback_texts
        for i, text in enumerate(items):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.space_before = Pt(8)
            run = p.add_run()
            run.text = f"\u2022  {text}"
            run.font.size = Pt(16)
            run.font.name = brand.font_name
            run.font.color.rgb = self._hex_to_rgb(DARK_GREY)

        logo_left = SLIDE_W - MARGIN_R - Cm(4)
        logo_top = SLIDE_H - MARGIN_B - Cm(1.5)
        self._add_logo(slide, brand.logo_path, max_height_cm=1.2, left=logo_left, top=logo_top)

    # ------------------------------------------------------------------
    # Shared element helpers (both paths)
    # ------------------------------------------------------------------

    def _add_heading(self, slide, text: str, brand: BrandProfile) -> None:
        self._add_text(
            slide, text,
            left=MARGIN_L, top=MARGIN_T,
            width=CONTENT_W, height=HEADING_H,
            font_size=28, bold=True,
            colour=brand.primary_colour, font_name=brand.font_name,
            align=PP_ALIGN.LEFT,
        )

    def _add_footer(self, slide, brand: BrandProfile, slide_number: int) -> None:
        self._add_text(
            slide, brand.company_name,
            left=MARGIN_L, top=FOOTER_TOP,
            width=Inches(5), height=FOOTER_H,
            font_size=8, bold=False,
            colour=LIGHT_GREY, font_name=brand.font_name,
            align=PP_ALIGN.LEFT,
        )
        self._add_text(
            slide, str(slide_number),
            left=SLIDE_W - MARGIN_R - Inches(1), top=FOOTER_TOP,
            width=Inches(1), height=FOOTER_H,
            font_size=8, bold=False,
            colour=LIGHT_GREY, font_name=brand.font_name,
            align=PP_ALIGN.RIGHT,
        )

    def _add_text(
        self, slide, text: str, *,
        left, top, width, height,
        font_size: int, bold: bool,
        colour: str, font_name: str,
        align=PP_ALIGN.LEFT,
    ):
        txBox = slide.shapes.add_textbox(left, top, width, height)
        tf = txBox.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.alignment = align
        run = p.add_run()
        run.text = text
        run.font.size = Pt(font_size)
        run.font.bold = bold
        run.font.name = font_name
        run.font.color.rgb = self._hex_to_rgb(colour)
        return txBox

    def _add_logo(self, slide, logo_path, max_height_cm: float, left, top) -> None:
        if logo_path is None or not Path(logo_path).exists():
            return
        try:
            from PIL import Image as PILImage
            img = PILImage.open(logo_path)
            w_px, h_px = img.size
            emu_h = Cm(max_height_cm)
            emu_w = int(emu_h * w_px / h_px)
            slide.shapes.add_picture(str(logo_path), left, top, emu_w, emu_h)
        except Exception:
            pass

    # ------------------------------------------------------------------
    # Fallback chart helpers
    # ------------------------------------------------------------------

    def _add_chart(self, slide, df, summary, finding: Finding, brand, left, top, width, height):
        chart_data = self._prepare_chart_data(df, summary, finding)
        chart_type = self._choose_chart_type(finding.column, df)
        pptx_type = XL_CHART_TYPE.LINE if chart_type == "line" else XL_CHART_TYPE.BAR_CLUSTERED
        frame = slide.shapes.add_chart(pptx_type, left, top, width, height, chart_data)
        self._style_chart(frame.chart, brand, finding)

    def _prepare_chart_data(self, df, summary, finding: Finding) -> ChartData:
        col = finding.column
        chart_type = self._choose_chart_type(col, df)
        chart_data = ChartData()

        if chart_type == "line":
            date_col = self._find_date_column(df)
            if date_col:
                try:
                    tmp = df[[date_col, col]].copy()
                    tmp[date_col] = pd.to_datetime(tmp[date_col])
                    tmp = tmp.dropna().sort_values(date_col)
                    cats = [d.strftime("%d %b %Y") for d in tmp[date_col]]
                    vals = [round(float(v), 2) for v in tmp[col]]
                except Exception:
                    cats, vals = self._index_series(df[col])
            else:
                cats, vals = self._index_series(df[col])
        else:
            date_kw = ("date", "time", "year", "month", "week", "day")
            group_cols = [
                c for c in summary.categorical_columns
                if not any(kw in c.lower() for kw in date_kw)
            ]
            if group_cols:
                group_col = group_cols[0]
                try:
                    grouped = (
                        df.groupby(group_col)[col].mean().sort_values(ascending=False)
                    )
                    cats = [str(c) for c in grouped.index.tolist()[:12]]
                    vals = [round(float(v), 2) for v in grouped.values[:12]]
                except Exception:
                    cats, vals = self._index_series(df[col])
            else:
                cats, vals = self._index_series(df[col])

        chart_data.categories = cats
        chart_data.add_series(col.replace("_", " ").title(), tuple(vals))
        return chart_data

    def _index_series(self, series: pd.Series) -> tuple[list, list]:
        clean = series.dropna().iloc[:15]
        cats = [str(i + 1) for i in range(len(clean))]
        vals = [round(float(v), 2) for v in clean]
        return cats, vals

    def _choose_chart_type(self, column_name: str, df: pd.DataFrame) -> str:
        return "line" if self._find_date_column(df) else "bar"

    def _find_date_column(self, df: pd.DataFrame) -> str | None:
        for col in df.columns:
            if pd.api.types.is_datetime64_any_dtype(df[col]):
                return col
        date_kw = ("date", "time", "year", "month", "week", "day")
        for col in df.columns:
            if any(kw in col.lower() for kw in date_kw):
                try:
                    pd.to_datetime(df[col])
                    return col
                except Exception:
                    pass
        return None

    def _style_chart(self, chart, brand: BrandProfile, finding: Finding) -> None:
        try:
            series = chart.series[0]
            series.format.fill.solid()
            series.format.fill.fore_color.rgb = self._hex_to_rgb(brand.primary_colour)
        except Exception:
            pass
        try:
            chart.value_axis.has_major_gridlines = False
        except Exception:
            pass
        try:
            chart.value_axis.has_minor_gridlines = False
        except Exception:
            pass
        try:
            chart.chart_area.format.line.fill.background()
        except Exception:
            pass
        try:
            chart.plot_area.format.line.fill.background()
        except Exception:
            pass
        try:
            chart.value_axis.tick_labels.font.size = Pt(10)
            chart.value_axis.tick_labels.font.name = brand.font_name
        except Exception:
            pass
        try:
            chart.category_axis.tick_labels.font.size = Pt(10)
            chart.category_axis.tick_labels.font.name = brand.font_name
        except Exception:
            pass
        try:
            chart.has_title = True
            tf = chart.chart_title.text_frame
            tf.text = finding.column.replace("_", " ").title()
            tf.paragraphs[0].font.size = Pt(14)
            tf.paragraphs[0].font.name = brand.font_name
            tf.paragraphs[0].font.color.rgb = self._hex_to_rgb(DARK_GREY)
        except Exception:
            pass
        try:
            plot = chart.plots[0]
            n_points = len(chart.series[0].values)
            is_line = finding.chart_type == "line"
            plot.has_data_labels = (not is_line) or (n_points <= 5)
            if plot.has_data_labels:
                plot.data_labels.font.size = Pt(9)
                plot.data_labels.font.name = brand.font_name
        except Exception:
            pass

    # ------------------------------------------------------------------
    # Colour utilities
    # ------------------------------------------------------------------

    @staticmethod
    def _hex_to_rgb(hex_colour: str) -> RGBColor:
        """Convert a hex colour string to RGBColor. Accepts '#1A73E8' and '1A73E8'."""
        h = hex_colour.lstrip("#")
        if len(h) == 3:
            h = h[0] * 2 + h[1] * 2 + h[2] * 2
        try:
            r = int(h[0:2], 16)
            g = int(h[2:4], 16)
            b = int(h[4:6], 16)
            return RGBColor(r, g, b)
        except Exception:
            return RGBColor(0x33, 0x33, 0x33)

    @staticmethod
    def _lighten_colour(hex_colour: str, factor: float = 0.85) -> str:
        """Return a lightened hex colour by blending toward white."""
        h = hex_colour.lstrip("#")
        if len(h) != 6:
            return hex_colour
        try:
            r = int(h[0:2], 16)
            g = int(h[2:4], 16)
            b = int(h[4:6], 16)
            r = int(r + (255 - r) * factor)
            g = int(g + (255 - g) * factor)
            b = int(b + (255 - b) * factor)
            return f"#{r:02X}{g:02X}{b:02X}"
        except Exception:
            return hex_colour

    # ------------------------------------------------------------------
    # Misc helpers
    # ------------------------------------------------------------------

    @staticmethod
    def _slugify(text: str) -> str:
        text = text.lower().strip()
        text = re.sub(r"[^\w\s-]", "", text)
        text = re.sub(r"[\s_-]+", "-", text)
        return re.sub(r"^-+|-+$", "", text)
