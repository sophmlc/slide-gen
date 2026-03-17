"""
AI-powered data analysis for slide-forge.

DataAnalyst calls the Anthropic API to produce a PresentationPlan with
narrative insights and business context. When no API key is available, or
when the API call fails, it falls back to the mechanical findings from
DataSummary.
"""
from __future__ import annotations

import json
import logging
import os
import re

import pandas as pd

from slide_forge.models import DataSummary, Insight, PresentationPlan
from slide_forge.writing_rules import clean_text, validate_presentation_plan

log = logging.getLogger(__name__)

_MODEL = "claude-sonnet-4-20250514"

_SYSTEM_PROMPT = """\
You are a senior data analyst preparing a presentation for a business audience. \
Your job is to find the story in the data — not just describe what the numbers are, \
but explain what they mean, why they matter, and what the audience should do about it.

Analysis rules:
- Lead with the insight, not the metric. "London drives 40% of all revenue" not \
"Revenue by region shows London at 40%"
- Every finding needs a "So What?" — what should the audience care about or do differently?
- Group related findings into a narrative arc: set the scene, reveal the key insights, \
end with implications
- Suggest what type of visualisation would best tell each story (bar chart, line trend, \
comparison, highlight stat)
- Limit to 5-7 key insights — quality over quantity
- If you spot something surprising or counterintuitive in the data, lead with that

Writing style rules (mandatory — apply to ALL text you produce):
- British English spelling throughout (analyse, colour, organisation, centre, \
prioritise, recognise)
- No Oxford comma. Write "red, blue and green" not "red, blue, and green"
- No em dashes or en dashes. Use commas, full stops or colons instead
- No semicolons — split into two sentences
- Contractions are encouraged (don't, isn't, won't)
- Short sentences only. No sentence over 20 words
- Use digits for numbers above ten. Use £ and %
- NEVER use these words: delve, dive into, landscape, ecosystem, leverage, utilise, \
facilitate, holistic, robust, cutting-edge, game-changing, groundbreaking, innovative, \
synergy, paradigm, empower, unlock, harness, actionable insights, key takeaway, \
moving forward, going forward
- NEVER start a sentence with "This demonstrates", "This suggests", "This highlights" \
or similar
- NEVER use "it's worth noting", "interestingly", "notably", "significantly" as openers
- NEVER use "as we can see", "let's take a look", "let's explore"
- No rhetorical questions
- Write like a sharp analyst briefing a busy executive. Be direct. Lead with the point.
- Prefer active voice. "London drove revenue" not "Revenue was driven by London"
- Use concrete numbers, not vague qualifiers. "Grew 28%" not "grew significantly"

Respond with ONLY a JSON object — no markdown fences, no prose before or after.
"""


class DataAnalyst:
    """Analyses a DataFrame and produces a PresentationPlan.

    Uses the Anthropic API when an API key is available; otherwise falls back
    to the mechanical findings already computed by DataProcessor.
    """

    def __init__(self) -> None:
        self._api_key = os.environ.get("ANTHROPIC_API_KEY")

    def analyse(
        self,
        df: pd.DataFrame,
        summary: DataSummary,
        title: str,
        audience_context: str | None = None,
    ) -> PresentationPlan:
        """Produce a PresentationPlan from the data.

        Args:
            df: Cleaned DataFrame.
            summary: Pre-computed DataSummary (used as fallback).
            title: Presentation title, provided as context.
            audience_context: Optional description of the intended audience.

        Returns:
            A PresentationPlan with narrative arc, insights and closing statement.
        """
        if not self._api_key:
            log.info("No ANTHROPIC_API_KEY set; using mechanical analysis fallback.")
            return self._mechanical_fallback(summary, title)

        try:
            return self._ai_analyse(df, summary, title, audience_context)
        except Exception as exc:  # noqa: BLE001
            log.warning("AI analysis failed (%s); falling back to mechanical analysis.", exc)
            return self._mechanical_fallback(summary, title)

    # ------------------------------------------------------------------
    # Private helpers
    # ------------------------------------------------------------------

    def _ai_analyse(
        self,
        df: pd.DataFrame,
        summary: DataSummary,
        title: str,
        audience_context: str | None,
    ) -> PresentationPlan:
        from anthropic import Anthropic  # deferred import — optional dependency

        client = Anthropic(api_key=self._api_key)
        user_message = self._build_user_message(df, summary, title, audience_context)

        response = client.messages.create(
            model=_MODEL,
            max_tokens=4096,
            system=_SYSTEM_PROMPT,
            messages=[{"role": "user", "content": user_message}],
            timeout=60.0,
        )
        raw = response.content[0].text

        try:
            plan = self._parse_plan(raw)
        except (json.JSONDecodeError, KeyError, TypeError):
            # Retry once, asking Claude to fix the JSON
            log.warning("AI analyst returned invalid JSON; retrying with fix request.")
            retry_response = client.messages.create(
                model=_MODEL,
                max_tokens=4096,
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
            plan = self._parse_plan(retry_response.content[0].text)

        # Validate and auto-clean what we can
        violations = validate_presentation_plan(plan)
        if violations:
            log.warning(
                "Writing rule violations in AI analyst output (%d found): %s",
                len(violations),
                violations[:5],
            )
            plan = self._clean_plan(plan)

        return plan

    def _build_user_message(
        self,
        df: pd.DataFrame,
        summary: DataSummary,
        title: str,
        audience_context: str | None,
    ) -> str:
        lines: list[str] = [f"Presentation title: {title}"]
        if audience_context:
            lines.append(f"Audience: {audience_context}")
        lines.append("")
        lines.append("Column names and types:")
        for col in df.columns:
            dtype = str(df[col].dtype)
            lines.append(f"  {col}: {dtype}")
        lines.append("")
        lines.append("Descriptive statistics:")
        lines.append(df.describe(include="all").to_string())
        lines.append("")
        lines.append("First 20 rows:")
        lines.append(df.head(20).to_string())
        lines.append("")
        lines.append("Value counts for categorical columns (top 10 each):")
        for col in summary.categorical_columns:
            counts = df[col].value_counts().head(10)
            lines.append(f"  {col}:")
            for val, cnt in counts.items():
                lines.append(f"    {val}: {cnt}")
        lines.append("")
        lines.append(
            "Respond with a JSON object matching this exact structure:\n"
            "{\n"
            '  "narrative_arc": "One sentence describing the overall story",\n'
            '  "executive_summary": "2-3 sentence summary",\n'
            '  "insights": [\n'
            "    {\n"
            '      "headline": "Short, punchy headline",\n'
            '      "body": "2-3 sentences of evidence",\n'
            '      "so_what": "What the audience should do or think differently",\n'
            '      "chart_type": "bar|line|horizontal_bar|stat_highlight|none",\n'
            '      "chart_data_spec": {\n'
            '        "x_column": "column_name",\n'
            '        "y_column": "column_name",\n'
            '        "aggregation": "sum|mean|count",\n'
            '        "sort": "descending|ascending"\n'
            "      },\n"
            '      "visual_emphasis": "high|medium|low"\n'
            "    }\n"
            "  ],\n"
            '  "closing_statement": "A final thought or call to action"\n'
            "}"
        )
        return "\n".join(lines)

    def _parse_plan(self, raw: str) -> PresentationPlan:
        # Strip markdown fences if present
        text = re.sub(r"^```(?:json)?\s*\n?", "", raw.strip(), flags=re.MULTILINE)
        text = re.sub(r"\n?```\s*$", "", text.strip(), flags=re.MULTILINE)

        try:
            data = json.loads(text)
        except json.JSONDecodeError:
            # Strip trailing commas and retry
            fixed = re.sub(r",\s*([}\]])", r"\1", text)
            data = json.loads(fixed)

        insights = [
            Insight(
                headline=i.get("headline", ""),
                body=i.get("body", ""),
                so_what=i.get("so_what", ""),
                chart_type=i.get("chart_type", "bar"),
                chart_data_spec=i.get("chart_data_spec") or {},
                visual_emphasis=i.get("visual_emphasis", "medium"),
            )
            for i in data.get("insights") or []
        ]

        return PresentationPlan(
            narrative_arc=data.get("narrative_arc", ""),
            executive_summary=data.get("executive_summary", ""),
            insights=insights,
            closing_statement=data.get("closing_statement", ""),
        )

    def _clean_plan(self, plan: PresentationPlan) -> PresentationPlan:
        """Apply clean_text to all string fields in the plan."""
        cleaned_insights = [
            Insight(
                headline=clean_text(i.headline),
                body=clean_text(i.body),
                so_what=clean_text(i.so_what),
                chart_type=i.chart_type,
                chart_data_spec=i.chart_data_spec,
                visual_emphasis=i.visual_emphasis,
            )
            for i in plan.insights
        ]
        return PresentationPlan(
            narrative_arc=clean_text(plan.narrative_arc),
            executive_summary=clean_text(plan.executive_summary),
            insights=cleaned_insights,
            closing_statement=clean_text(plan.closing_statement),
        )

    def _mechanical_fallback(self, summary: DataSummary, title: str) -> PresentationPlan:
        """Build a PresentationPlan from the mechanical findings in DataSummary."""
        insights = [
            Insight(
                headline=f.heading,
                body=f.so_what,
                so_what=f.so_what,
                chart_type=f.chart_type,
                chart_data_spec={"y_column": f.column},
                visual_emphasis="medium",
            )
            for f in summary.findings
        ]

        num_cols = ", ".join(summary.numeric_columns[:3])
        executive_summary = (
            f"{title} covers {summary.row_count:,} records across "
            f"{len(summary.column_names)} columns. "
            f"Key metrics include: {num_cols}."
            if num_cols
            else f"{title} covers {summary.row_count:,} records across "
                 f"{len(summary.column_names)} columns."
        )

        return PresentationPlan(
            narrative_arc=f"Data analysis of {title}",
            executive_summary=executive_summary,
            insights=insights,
            closing_statement=(
                "Review the findings and identify areas for further investigation."
            ),
        )
