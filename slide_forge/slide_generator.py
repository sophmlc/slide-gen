"""
Slide generation module — creates branded PowerPoint presentations.

Uses python-pptx exclusively; no matplotlib or image-based charts.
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

from slide_forge.models import BrandProfile, DataSummary, Finding, SlideConfig

# ---------------------------------------------------------------------------
# Layout constants
# ---------------------------------------------------------------------------
SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)

MARGIN_L = Cm(1.5)
MARGIN_R = Cm(1.5)
MARGIN_T = Cm(1.0)
MARGIN_B = Cm(1.0)

CONTENT_W = SLIDE_W - MARGIN_L - MARGIN_R

HEADING_H = Cm(1.6)
FOOTER_H = Cm(0.7)
FOOTER_TOP = SLIDE_H - MARGIN_B - FOOTER_H

CONTENT_TOP = MARGIN_T + HEADING_H + Cm(0.3)
CONTENT_H = FOOTER_TOP - CONTENT_TOP - Cm(0.2)

DARK_GREY = "#333333"
LIGHT_GREY = "#888888"
WHITE = "#FFFFFF"

# Rectangle MSO auto-shape type constant
_RECT = 1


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
    ) -> Path:
        """Generate a PowerPoint file and return its path.

        Args:
            df: Cleaned DataFrame to visualise.
            summary: Pre-computed data summary with rich Finding objects.
            brand: Company brand profile (colours, font, logo).
            config: Presentation configuration (title, max slides, etc.).
            output_path: Where to save the file. Defaults to output/<slug>.pptx.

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

        # ---- Slide 1: Title ----
        self._add_title_slide(prs, blank, brand, config)

        # ---- Slide 2: Data overview ----
        self._add_overview_slide(prs, blank, df, summary, brand)

        # ---- Finding slides (respecting max_slides) ----
        findings = summary.findings  # rich Finding objects
        # Budget: max_slides minus the 3 fixed slides (title, overview, summary)
        finding_budget = max(0, config.max_slides - 3)

        if finding_budget > 0 and findings:
            if finding_budget >= len(findings):
                for f in findings:
                    self._add_finding_slide(prs, blank, df, summary, brand, f)
            else:
                # Show the most significant findings individually,
                # combine the rest onto one overflow slide
                individual_n = max(0, finding_budget - 1)
                for f in findings[:individual_n]:
                    self._add_finding_slide(prs, blank, df, summary, brand, f)
                self._add_overflow_slide(prs, blank, brand, findings[individual_n:])

        # ---- Final slide: Summary ----
        self._add_summary_slide(prs, blank, summary, brand)

        output_path.parent.mkdir(parents=True, exist_ok=True)
        prs.save(str(output_path))
        return output_path

    # ------------------------------------------------------------------
    # Layout helper
    # ------------------------------------------------------------------

    def _blank_layout(self, prs: Presentation):
        """Return the blank slide layout (no placeholders)."""
        for layout in prs.slide_layouts:
            if len(layout.placeholders) == 0:
                return layout
        return prs.slide_layouts[-1]

    # ------------------------------------------------------------------
    # Slide builders
    # ------------------------------------------------------------------

    def _add_title_slide(
        self, prs: Presentation, layout, brand: BrandProfile, config: SlideConfig
    ) -> None:
        """Add Slide 1: title, subtitle, date, and optional logo."""
        slide = prs.slides.add_slide(layout)

        centre_x = MARGIN_L
        centre_w = CONTENT_W

        # Logo — top-left, max 2 cm height
        self._add_logo(slide, brand.logo_path, max_height_cm=2.0, left=MARGIN_L, top=MARGIN_T)

        # Title — centred vertically in the upper half
        title_top = Inches(2.5)
        self._add_text(
            slide,
            config.title,
            left=centre_x,
            top=title_top,
            width=centre_w,
            height=Inches(1.2),
            font_size=40,
            bold=True,
            colour=brand.primary_colour,
            font_name=brand.font_name,
            align=PP_ALIGN.CENTER,
        )

        # Subtitle
        if config.subtitle:
            self._add_text(
                slide,
                config.subtitle,
                left=centre_x,
                top=title_top + Inches(1.3),
                width=centre_w,
                height=Inches(0.7),
                font_size=22,
                bold=False,
                colour=brand.secondary_colour,
                font_name=brand.font_name,
                align=PP_ALIGN.CENTER,
            )

        # Date — bottom-right (Windows-safe: strip leading zero manually)
        today = datetime.date.today()
        date_str = f"{today.day} {today.strftime('%B %Y')}"

        self._add_text(
            slide,
            date_str,
            left=SLIDE_W - MARGIN_R - Inches(2.5),
            top=SLIDE_H - MARGIN_B - Cm(0.8),
            width=Inches(2.5),
            height=Cm(0.8),
            font_size=9,
            bold=False,
            colour=LIGHT_GREY,
            font_name=brand.font_name,
            align=PP_ALIGN.RIGHT,
        )

    def _add_overview_slide(
        self,
        prs: Presentation,
        layout,
        df: pd.DataFrame,
        summary: DataSummary,
        brand: BrandProfile,
    ) -> None:
        """Add Slide 2: data overview with source, column lists, and key stats."""
        slide = prs.slides.add_slide(layout)
        slide_num = len(prs.slides)

        self._add_heading(slide, "Data Overview", brand)
        self._add_footer(slide, brand, slide_num)

        # Accent bar — left edge, secondary colour
        bar = slide.shapes.add_shape(
            _RECT,
            MARGIN_L,
            CONTENT_TOP,
            Cm(0.3),
            CONTENT_H,
        )
        bar.fill.solid()
        bar.fill.fore_color.rgb = self._hex_to_rgb(brand.secondary_colour)
        bar.line.fill.background()

        # Build overview text
        source_name = Path(summary.source_file).name
        date_col = self._find_date_column(df)

        lines: list[tuple[str, bool]] = []  # (text, is_bullet)
        lines.append((f"Source:  {source_name}", False))
        lines.append((
            f"Rows:  {summary.row_count:,}   |   Columns:  {len(summary.column_names)}",
            False,
        ))
        lines.append(("", False))
        lines.append(("Numeric columns:", False))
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

        # Text box — inset from accent bar
        text_left = MARGIN_L + Cm(0.7)
        text_width = CONTENT_W - Cm(0.7)

        txBox = slide.shapes.add_textbox(text_left, CONTENT_TOP, text_width, CONTENT_H)
        tf = txBox.text_frame
        tf.word_wrap = True

        for i, (text, is_bullet) in enumerate(lines):
            if i == 0:
                p = tf.paragraphs[0]
            else:
                p = tf.add_paragraph()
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
        self,
        prs: Presentation,
        layout,
        df: pd.DataFrame,
        summary: DataSummary,
        brand: BrandProfile,
        finding: Finding,
    ) -> None:
        """Add a slide for a single Finding: heading, chart, and So What annotation."""
        slide = prs.slides.add_slide(layout)
        slide_num = len(prs.slides)

        self._add_heading(slide, finding.heading, brand)
        self._add_footer(slide, brand, slide_num)

        # Partition the content area between chart and annotation
        so_what_h = Cm(2.0)
        gap = Cm(0.3)
        chart_h = CONTENT_H - so_what_h - gap
        chart_top = CONTENT_TOP
        so_what_top = chart_top + chart_h + gap

        # Chart
        self._add_chart(
            slide, df, summary, finding, brand,
            left=MARGIN_L,
            top=chart_top,
            width=CONTENT_W,
            height=chart_h,
        )

        # "So What?" annotation
        so_what_label = slide.shapes.add_textbox(
            MARGIN_L, so_what_top, CONTENT_W, so_what_h
        )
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

    def _add_overflow_slide(
        self,
        prs: Presentation,
        layout,
        brand: BrandProfile,
        findings: list[Finding],
    ) -> None:
        """Add a combined 'Additional Observations' slide for overflow findings."""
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

            # So what on next line, indented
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

    def _add_summary_slide(
        self,
        prs: Presentation,
        layout,
        summary: DataSummary,
        brand: BrandProfile,
    ) -> None:
        """Add the final Key Takeaways slide."""
        slide = prs.slides.add_slide(layout)
        slide_num = len(prs.slides)

        self._add_heading(slide, "Key Takeaways", brand)
        self._add_footer(slide, brand, slide_num)

        # Bullet list — top 3–5 findings
        findings_to_show = summary.findings[:5] if summary.findings else []
        fallback_texts = summary.interesting_findings[:5]

        txBox = slide.shapes.add_textbox(MARGIN_L, CONTENT_TOP, CONTENT_W - Inches(2), CONTENT_H)
        tf = txBox.text_frame
        tf.word_wrap = True

        items = (
            [f.heading for f in findings_to_show]
            if findings_to_show
            else fallback_texts
        )

        for i, text in enumerate(items):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.space_before = Pt(8)
            run = p.add_run()
            run.text = f"\u2022  {text}"
            run.font.size = Pt(16)
            run.font.name = brand.font_name
            run.font.color.rgb = self._hex_to_rgb(DARK_GREY)

        # Logo — bottom-right, small (1.2cm height)
        logo_left = SLIDE_W - MARGIN_R - Cm(4)
        logo_top = SLIDE_H - MARGIN_B - Cm(1.5)
        self._add_logo(slide, brand.logo_path, max_height_cm=1.2, left=logo_left, top=logo_top)

    # ------------------------------------------------------------------
    # Shared slide element helpers
    # ------------------------------------------------------------------

    def _add_heading(self, slide, text: str, brand: BrandProfile) -> None:
        """Add a consistently styled heading at the top of the content area."""
        self._add_text(
            slide,
            text,
            left=MARGIN_L,
            top=MARGIN_T,
            width=CONTENT_W,
            height=HEADING_H,
            font_size=28,
            bold=True,
            colour=brand.primary_colour,
            font_name=brand.font_name,
            align=PP_ALIGN.LEFT,
        )

    def _add_footer(self, slide, brand: BrandProfile, slide_number: int) -> None:
        """Add company name (left) and slide number (right) at the bottom."""
        self._add_text(
            slide,
            brand.company_name,
            left=MARGIN_L,
            top=FOOTER_TOP,
            width=Inches(5),
            height=FOOTER_H,
            font_size=8,
            bold=False,
            colour=LIGHT_GREY,
            font_name=brand.font_name,
            align=PP_ALIGN.LEFT,
        )
        self._add_text(
            slide,
            str(slide_number),
            left=SLIDE_W - MARGIN_R - Inches(1),
            top=FOOTER_TOP,
            width=Inches(1),
            height=FOOTER_H,
            font_size=8,
            bold=False,
            colour=LIGHT_GREY,
            font_name=brand.font_name,
            align=PP_ALIGN.RIGHT,
        )

    def _add_text(
        self,
        slide,
        text: str,
        *,
        left,
        top,
        width,
        height,
        font_size: int,
        bold: bool,
        colour: str,
        font_name: str,
        align=PP_ALIGN.LEFT,
    ):
        """Add a text box with consistent formatting."""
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

    def _add_logo(
        self,
        slide,
        logo_path: Path | None,
        max_height_cm: float,
        left,
        top,
    ) -> None:
        """Add a logo image scaled to max_height_cm, preserving aspect ratio."""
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
    # Chart helpers
    # ------------------------------------------------------------------

    def _add_chart(
        self,
        slide,
        df: pd.DataFrame,
        summary: DataSummary,
        finding: Finding,
        brand: BrandProfile,
        left,
        top,
        width,
        height,
    ) -> None:
        """Insert a native pptx chart for the given finding."""
        chart_data = self._prepare_chart_data(df, summary, finding)
        chart_type = self._choose_chart_type(finding.column, df)

        pptx_chart_type = (
            XL_CHART_TYPE.LINE if chart_type == "line" else XL_CHART_TYPE.BAR_CLUSTERED
        )

        chart_frame = slide.shapes.add_chart(
            pptx_chart_type, left, top, width, height, chart_data
        )
        chart = chart_frame.chart

        self._style_chart(chart, brand, finding)

    def _prepare_chart_data(
        self, df: pd.DataFrame, summary: DataSummary, finding: Finding
    ) -> ChartData:
        """Build ChartData from a Finding's column and the dataset."""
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
            # Bar: group by first categorical column if available
            cat_cols = summary.categorical_columns
            # Skip date-like categoricals for grouping
            date_kw = ("date", "time", "year", "month", "week", "day")
            group_cols = [
                c for c in cat_cols
                if not any(kw in c.lower() for kw in date_kw)
            ]
            if group_cols:
                group_col = group_cols[0]
                try:
                    grouped = (
                        df.groupby(group_col)[col]
                        .mean()
                        .sort_values(ascending=False)
                    )
                    cats = [str(c) for c in grouped.index.tolist()[:12]]
                    vals = [round(float(v), 2) for v in grouped.values[:12]]
                except Exception:
                    cats, vals = self._index_series(df[col])
            else:
                cats, vals = self._index_series(df[col])

        chart_data.categories = cats
        series_name = col.replace("_", " ").title()
        chart_data.add_series(series_name, tuple(vals))
        return chart_data

    def _index_series(self, series: pd.Series) -> tuple[list, list]:
        """Fallback: use row index as categories, limit to 15 rows."""
        clean = series.dropna().iloc[:15]
        cats = [str(i + 1) for i in range(len(clean))]
        vals = [round(float(v), 2) for v in clean]
        return cats, vals

    def _choose_chart_type(self, column_name: str, df: pd.DataFrame) -> str:
        """Return 'line' if a date column exists, else 'bar'."""
        if self._find_date_column(df):
            return "line"
        return "bar"

    def _find_date_column(self, df: pd.DataFrame) -> str | None:
        """Return the first date-like column name, or None."""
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
        """Apply brand colours, remove borders/gridlines, set font sizes."""
        # Series colour
        try:
            series = chart.series[0]
            series.format.fill.solid()
            series.format.fill.fore_color.rgb = self._hex_to_rgb(brand.primary_colour)
        except Exception:
            pass

        # Remove gridlines
        try:
            chart.value_axis.has_major_gridlines = False
        except Exception:
            pass
        try:
            chart.value_axis.has_minor_gridlines = False
        except Exception:
            pass

        # Remove chart and plot area borders
        try:
            chart.chart_area.format.line.fill.background()
        except Exception:
            pass
        try:
            chart.plot_area.format.line.fill.background()
        except Exception:
            pass

        # Axis tick label font sizes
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

        # Chart title
        try:
            chart.has_title = True
            tf = chart.chart_title.text_frame
            tf.text = finding.column.replace("_", " ").title()
            tf.paragraphs[0].font.size = Pt(14)
            tf.paragraphs[0].font.name = brand.font_name
            tf.paragraphs[0].font.color.rgb = self._hex_to_rgb(DARK_GREY)
        except Exception:
            pass

        # Data labels — on for bar charts, off for line unless ≤ 5 points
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
        """Convert a hex colour string to a python-pptx RGBColor.

        Accepts both '#1A73E8' and '1A73E8' formats.
        """
        h = hex_colour.lstrip("#")
        if len(h) == 3:
            h = h[0] * 2 + h[1] * 2 + h[2] * 2
        try:
            r = int(h[0:2], 16)
            g = int(h[2:4], 16)
            b = int(h[4:6], 16)
            return RGBColor(r, g, b)
        except Exception:
            return RGBColor(0x33, 0x33, 0x33)  # safe fallback

    # ------------------------------------------------------------------
    # Misc helpers
    # ------------------------------------------------------------------

    @staticmethod
    def _slugify(text: str) -> str:
        """Convert a string to a filesystem-safe slug."""
        text = text.lower().strip()
        text = re.sub(r"[^\w\s-]", "", text)
        text = re.sub(r"[\s_-]+", "-", text)
        return re.sub(r"^-+|-+$", "", text)
