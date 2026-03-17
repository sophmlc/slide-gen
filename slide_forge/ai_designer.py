"""
AI-powered slide design for slide-forge.

SlideDesigner calls the Anthropic API to produce a SlideDesignSpec:
detailed layout and content instructions for every slide. When no API
key is available, or when the API call fails, it falls back to a
clean mechanical design derived from the PresentationPlan.
"""
from __future__ import annotations

import json
import logging
import os
import re

from slide_forge.models import (
    BrandProfile,
    HighlightStat,
    PresentationPlan,
    SlideDesignSpec,
    SlideLayout,
    SlideSpec,
)
from slide_forge.writing_rules import clean_text, validate_slide_design

log = logging.getLogger(__name__)

_MODEL = "claude-sonnet-4-20250514"

_VALID_ICONS = {
    "trend-up", "trend-down", "warning", "star", "target",
    "lightbulb", "chart-bar", "users", "pound-sign", "calendar",
    "location-pin", "trophy",
}

_SYSTEM_PROMPT = """\
You are a senior presentation designer at a branding agency. \
You create slides that are clean, modern and visually compelling. \
You never produce ugly, cluttered or generic-looking slides.

Design principles:
- WHITE SPACE IS YOUR FRIEND. Never fill every inch of a slide. Give content room to breathe.
- One idea per slide. If a slide has too much on it, split it.
- Headlines should be punchy and left-aligned, max 8 words. They are the first thing \
the eye hits.
- Body text sits below the headline, max 2-3 short sentences. Not paragraphs.
- Charts take up at most 60% of the slide width. The other 40% is for the insight text \
and breathing room.
- Use the brand's primary colour for headlines and chart emphasis. \
Secondary colour for supporting elements. Keep most of the slide white or very light.
- Icons add visual interest and help scanning. Suggest one icon per insight slide from \
this set: trend-up, trend-down, warning, star, target, lightbulb, chart-bar, users, \
pound-sign, calendar, location-pin, trophy.
- "So What?" callouts should be visually distinct: use a coloured accent bar or \
background tint to set them apart.
- Stat highlights (big numbers) should be LARGE (60-80pt), in the primary brand colour, \
with a short label underneath in grey.
- Never use bullet points with more than 4 items. Use a grid or split across slides instead.
- The title slide should feel premium: logo, title, subtitle, plenty of space.
- The summary slide should feel like a confident ending, not an afterthought.

Writing style rules (mandatory — apply to ALL text you produce):
- British English spelling throughout (analyse, colour, organisation, centre, \
prioritise, recognise)
- No Oxford comma. Write "red, blue and green" not "red, blue, and green"
- No em dashes or en dashes. Use commas, full stops or colons instead
- Contractions are encouraged (don't, isn't, won't)
- Short sentences only. No sentence over 20 words
- NEVER use: delve, dive into, landscape, ecosystem, leverage, utilise, facilitate, \
holistic, robust, cutting-edge, game-changing, groundbreaking, innovative, synergy, \
paradigm, empower, unlock, harness, actionable insights, key takeaway, moving forward, \
going forward
- NEVER start a sentence with "This demonstrates/suggests/highlights"
- NEVER use "it's worth noting", "interestingly", "notably" as openers
- No rhetorical questions
- Write like a sharp analyst, not a chatbot. Direct and specific.

Respond with ONLY a JSON object — no markdown fences, no prose before or after.
"""


class SlideDesigner:
    """Takes a PresentationPlan and BrandProfile and produces a SlideDesignSpec.

    Uses the Anthropic API when an API key is available; otherwise falls back
    to a clean mechanical design built from the plan.
    """

    def __init__(self) -> None:
        self._api_key = os.environ.get("ANTHROPIC_API_KEY")

    def design(
        self,
        plan: PresentationPlan,
        brand: BrandProfile,
        slide_count: int,
    ) -> SlideDesignSpec:
        """Produce a SlideDesignSpec for the presentation.

        Args:
            plan: The PresentationPlan from DataAnalyst.
            brand: Company brand profile.
            slide_count: Target number of slides (respects max_slides).

        Returns:
            A SlideDesignSpec with one SlideSpec per slide.
        """
        if not self._api_key:
            log.info("No ANTHROPIC_API_KEY set; using mechanical design fallback.")
            return self._mechanical_design(plan, slide_count)

        try:
            return self._ai_design(plan, brand, slide_count)
        except Exception as exc:  # noqa: BLE001
            log.warning("AI design failed (%s); falling back to mechanical design.", exc)
            return self._mechanical_design(plan, slide_count)

    # ------------------------------------------------------------------
    # Private helpers
    # ------------------------------------------------------------------

    def _ai_design(
        self,
        plan: PresentationPlan,
        brand: BrandProfile,
        slide_count: int,
    ) -> SlideDesignSpec:
        from anthropic import Anthropic  # deferred import

        client = Anthropic(api_key=self._api_key)
        user_message = self._build_user_message(plan, brand, slide_count)

        response = client.messages.create(
            model=_MODEL,
            max_tokens=8192,
            system=_SYSTEM_PROMPT,
            messages=[{"role": "user", "content": user_message}],
            timeout=60.0,
        )
        raw = response.content[0].text

        try:
            spec = self._parse_spec(raw)
        except (json.JSONDecodeError, KeyError, TypeError):
            log.warning("AI designer returned invalid JSON; retrying with fix request.")
            retry_response = client.messages.create(
                model=_MODEL,
                max_tokens=8192,
                messages=[
                    {"role": "user", "content": user_message},
                    {"role": "assistant", "content": raw},
                    {
                        "role": "user",
                        "content": (
                            "The JSON you returned is not valid. "
                            "Return only the corrected JSON object with no markdown "
                            "fences and no other text."
                        ),
                    },
                ],
                timeout=60.0,
            )
            spec = self._parse_spec(retry_response.content[0].text)

        # Validate and auto-clean
        violations = validate_slide_design(spec)
        if violations:
            log.warning(
                "Writing rule violations in AI designer output (%d found): %s",
                len(violations),
                violations[:5],
            )
            spec = self._clean_spec(spec)

        return spec

    def _build_user_message(
        self,
        plan: PresentationPlan,
        brand: BrandProfile,
        slide_count: int,
    ) -> str:
        lines: list[str] = [
            f"Target slide count: {slide_count}",
            f"Brand primary colour: {brand.primary_colour}",
            f"Brand secondary colour: {brand.secondary_colour}",
            f"Brand accent colour: {brand.accent_colour or 'none'}",
            f"Brand font: {brand.font_name}",
            f"Company name: {brand.company_name}",
            "",
            "Presentation plan:",
            f"  Narrative arc: {plan.narrative_arc}",
            f"  Executive summary: {plan.executive_summary}",
            "",
            f"  Insights ({len(plan.insights)} total):",
        ]
        for i, insight in enumerate(plan.insights, 1):
            lines.append(f"  {i}. Headline: {insight.headline}")
            lines.append(f"     Body: {insight.body}")
            lines.append(f"     So what: {insight.so_what}")
            lines.append(f"     Chart type: {insight.chart_type}")
            lines.append(f"     Chart data spec: {json.dumps(insight.chart_data_spec)}")
            lines.append(f"     Visual emphasis: {insight.visual_emphasis}")
        lines.append("")
        lines.append(f"  Closing statement: {plan.closing_statement}")
        lines.append("")
        lines.append(
            "Design the full presentation as a JSON object with this structure:\n"
            '{"slides": [<slide_spec>, ...]}\n\n'
            "Each slide_spec has this shape:\n"
            "{\n"
            '  "slide_type": "title|executive_summary|insight|closing",\n'
            '  "headline": "...",\n'
            '  "subtitle": "...",\n'
            '  "body": "...",\n'
            '  "so_what": "...",\n'
            '  "chart_type": "bar|line|horizontal_bar|stat_highlight|none",\n'
            '  "chart_data_spec": {"x_column": "...", "y_column": "...", '
            '"aggregation": "sum|mean|count", "sort": "descending|ascending"},\n'
            '  "icon": "trend-up|trend-down|warning|star|target|lightbulb|'
            'chart-bar|users|pound-sign|calendar|location-pin|trophy",\n'
            '  "highlight_stat": {"value": "40%", "label": "of total revenue"},\n'
            '  "layout": {\n'
            '    "chart_width_pct": 55,\n'
            '    "chart_position": "right",\n'
            '    "text_position": "left",\n'
            '    "so_what_style": "accent_box",\n'
            '    "accent_bar": false\n'
            "  },\n"
            '  "design_notes": "optional note",\n'
            '  "items": ["item1", "item2"],\n'
            '  "closing_statement": "..."\n'
            "}\n\n"
            "Required slide sequence: one title slide, one executive_summary slide, "
            f"insight slides for each insight (up to {slide_count - 3} insights), "
            "one closing slide."
        )
        return "\n".join(lines)

    def _parse_spec(self, raw: str) -> SlideDesignSpec:
        text = re.sub(r"^```(?:json)?\s*\n?", "", raw.strip(), flags=re.MULTILINE)
        text = re.sub(r"\n?```\s*$", "", text.strip(), flags=re.MULTILINE)

        try:
            data = json.loads(text)
        except json.JSONDecodeError:
            fixed = re.sub(r",\s*([}\]])", r"\1", text)
            data = json.loads(fixed)

        spec = SlideDesignSpec.from_dict(data)

        # Validate icon names — replace unknown icons with None
        for slide in spec.slides:
            if slide.icon and slide.icon not in _VALID_ICONS:
                log.warning("Unknown icon '%s'; removing.", slide.icon)
                slide.icon = None

        return spec

    def _clean_spec(self, spec: SlideDesignSpec) -> SlideDesignSpec:
        """Apply clean_text to every string field in the design spec."""
        cleaned_slides = []
        for slide in spec.slides:
            cleaned_slides.append(SlideSpec(
                slide_type=slide.slide_type,
                headline=clean_text(slide.headline),
                subtitle=clean_text(slide.subtitle) if slide.subtitle else None,
                body=clean_text(slide.body) if slide.body else None,
                so_what=clean_text(slide.so_what) if slide.so_what else None,
                chart_type=slide.chart_type,
                chart_data_spec=slide.chart_data_spec,
                icon=slide.icon,
                highlight_stat=slide.highlight_stat,
                layout=slide.layout,
                design_notes=slide.design_notes,
                items=[clean_text(item) for item in slide.items],
                closing_statement=(
                    clean_text(slide.closing_statement)
                    if slide.closing_statement else None
                ),
            ))
        return SlideDesignSpec(slides=cleaned_slides)

    def _mechanical_design(
        self,
        plan: PresentationPlan,
        slide_count: int,
    ) -> SlideDesignSpec:
        """Build a clean, simple SlideDesignSpec without calling the API."""
        slides: list[SlideSpec] = []

        # Title slide
        slides.append(SlideSpec(
            slide_type="title",
            headline=plan.narrative_arc[:60] if plan.narrative_arc else "Presentation",
            layout=SlideLayout(
                logo_position="top_left",
                title_position="centre",
                title_size_pt=44,
                subtitle_size_pt=22,
                vertical_alignment="centre",
            ),
        ))

        # Executive summary
        slides.append(SlideSpec(
            slide_type="executive_summary",
            headline="The Big Picture",
            body=plan.executive_summary,
            icon="chart-bar",
            layout=SlideLayout(
                accent_bar=True,
                accent_bar_colour="primary",
                icon_position="top_right",
            ),
        ))

        # Insight slides (budget: slide_count minus title + exec_summary + closing)
        budget = max(0, slide_count - 3)
        icon_cycle = [
            "chart-bar", "trend-up", "target", "star", "location-pin",
            "users", "pound-sign", "trend-down", "warning", "lightbulb",
        ]
        for idx, insight in enumerate(plan.insights[:budget]):
            has_chart = insight.chart_type not in ("none", "stat_highlight", "")
            highlight: HighlightStat | None = None
            if insight.chart_type == "stat_highlight":
                y_col = insight.chart_data_spec.get("y_column", "")
                highlight = HighlightStat(value="—", label=y_col)
            slides.append(SlideSpec(
                slide_type="insight",
                headline=insight.headline,
                body=insight.body,
                so_what=insight.so_what,
                chart_type=insight.chart_type if has_chart else None,
                chart_data_spec=insight.chart_data_spec,
                icon=icon_cycle[idx % len(icon_cycle)],
                highlight_stat=highlight,
                layout=SlideLayout(
                    chart_width_pct=55,
                    chart_position="right",
                    text_position="left",
                    so_what_style="accent_box" if insight.so_what else None,
                ),
            ))

        # Closing slide
        takeaway_items = [i.headline for i in plan.insights[:4]]
        slides.append(SlideSpec(
            slide_type="closing",
            headline="Takeaways",
            items=takeaway_items,
            closing_statement=plan.closing_statement,
            icon="target",
            layout=SlideLayout(closing_position="bottom_centre"),
        ))

        return SlideDesignSpec(slides=slides)
