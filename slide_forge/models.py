"""
Dataclasses for slide-forge domain models.
"""
from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path


@dataclass
class Finding:
    """A single notable finding from the dataset, enriched with business context."""

    column: str          # Raw column name (e.g. "revenue")
    heading: str         # Business-framed slide heading (e.g. "Revenue Shows High Variability")
    so_what: str         # Plain-English "So What?" annotation for the slide
    chart_type: str      # "bar" or "line"
    stat_score: float = 0.0  # Higher = more statistically notable; used for ordering


@dataclass
class BrandProfile:
    """Represents a company's visual brand identity."""

    company_name: str
    primary_colour: str  # hex string, e.g. "#1A2B3C"
    secondary_colour: str  # hex string
    accent_colour: str | None = None  # hex string, optional
    logo_path: Path | None = None
    font_name: str = "Calibri"
    tagline: str | None = None

    @classmethod
    def default(cls) -> "BrandProfile":
        """Return a sensible neutral brand profile for use when no branding is available."""
        return cls(
            company_name="Company",
            primary_colour="#2E4057",
            secondary_colour="#048A81",
            accent_colour="#54C6EB",
            font_name="Calibri",
        )

    def to_summary(self) -> str:
        """Return a human-readable summary of this brand profile.

        Suitable for printing to the console so the user can review brand
        information before committing to slide generation.
        """
        if self.logo_path and self.logo_path.exists():
            logo_status = "[yes] Downloaded"
        else:
            logo_status = "[no]  Not found"

        lines = [
            f"Brand Profile: {self.company_name}",
            f"  Primary colour:   {self.primary_colour}",
            f"  Secondary colour: {self.secondary_colour}",
            f"  Accent colour:    {self.accent_colour or 'None'}",
            f"  Font:             {self.font_name}",
            f"  Logo:             {logo_status}",
        ]
        if self.tagline:
            lines.append(f"  Tagline:          {self.tagline}")
        return "\n".join(lines)


@dataclass
class DataSummary:
    """Summary of a loaded dataset, including descriptive statistics."""

    source_file: str
    row_count: int
    column_names: list[str]
    numeric_columns: list[str]
    categorical_columns: list[str]
    key_stats: dict  # {column_name: {"min": ..., "max": ..., "mean": ..., "median": ...}}
    interesting_findings: list[str] = field(default_factory=list)
    findings: list[Finding] = field(default_factory=list)  # Rich finding objects for slides


@dataclass
class SlideConfig:
    """Configuration for the generated presentation."""

    title: str
    subtitle: str | None = None
    include_charts: bool = True
    chart_types: list[str] = field(default_factory=lambda: ["bar", "line"])
    max_slides: int = 10


# ---------------------------------------------------------------------------
# AI-powered models
# ---------------------------------------------------------------------------


@dataclass
class Insight:
    """A single AI-derived insight, with narrative framing and chart guidance."""

    headline: str
    body: str
    so_what: str
    chart_type: str  # "bar", "line", "horizontal_bar", "stat_highlight", "comparison", "none"
    chart_data_spec: dict = field(default_factory=dict)
    visual_emphasis: str = "medium"  # "high", "medium", "low"


@dataclass
class PresentationPlan:
    """AI-generated presentation plan with narrative arc and insights."""

    narrative_arc: str
    executive_summary: str
    insights: list[Insight]
    closing_statement: str


@dataclass
class HighlightStat:
    """A large-number stat callout to feature on a slide."""

    value: str
    label: str


@dataclass
class SlideLayout:
    """Flexible layout specification for a single slide.

    Fields are used selectively depending on slide_type. Unknown keys from
    the AI response are silently discarded via ``from_dict()``.
    """

    # Title slide
    logo_position: str = "top_left"
    title_position: str = "centre"
    title_size_pt: int = 44
    subtitle_size_pt: int = 22
    vertical_alignment: str = "centre"
    # Content slides
    headline_position: str = "top_left"
    body_position: str = "centre_left"
    icon_position: str | None = None
    accent_bar: bool = False
    accent_bar_colour: str = "primary"
    # Insight slides
    chart_width_pct: int = 55
    chart_position: str = "right"
    text_position: str = "left"
    so_what_style: str | None = None
    so_what_background: str = "secondary_light"
    # Closing slides
    items_layout: str = "vertical"
    closing_position: str = "bottom_centre"

    @classmethod
    def from_dict(cls, data: dict) -> "SlideLayout":
        """Build a SlideLayout from a dict, discarding unknown keys."""
        known = set(cls.__dataclass_fields__)  # type: ignore[attr-defined]
        return cls(**{k: v for k, v in data.items() if k in known})


@dataclass
class SlideSpec:
    """Design specification for a single slide, as produced by the AI designer."""

    slide_type: str  # "title", "executive_summary", "insight", "closing"
    headline: str
    subtitle: str | None = None
    body: str | None = None
    so_what: str | None = None
    chart_type: str | None = None
    chart_data_spec: dict = field(default_factory=dict)
    icon: str | None = None
    highlight_stat: HighlightStat | None = None
    layout: SlideLayout = field(default_factory=SlideLayout)
    design_notes: str | None = None
    items: list[str] = field(default_factory=list)
    closing_statement: str | None = None

    @classmethod
    def from_dict(cls, data: dict) -> "SlideSpec":
        """Build a SlideSpec from a JSON-parsed dict."""
        layout = SlideLayout.from_dict(data.get("layout") or {})
        highlight_data = data.get("highlight_stat")
        highlight_stat = (
            HighlightStat(
                value=str(highlight_data.get("value", "")),
                label=str(highlight_data.get("label", "")),
            )
            if highlight_data
            else None
        )
        return cls(
            slide_type=data.get("slide_type", "insight"),
            headline=data.get("headline", ""),
            subtitle=data.get("subtitle"),
            body=data.get("body"),
            so_what=data.get("so_what"),
            chart_type=data.get("chart_type"),
            chart_data_spec=data.get("chart_data_spec") or {},
            icon=data.get("icon"),
            highlight_stat=highlight_stat,
            layout=layout,
            design_notes=data.get("design_notes"),
            items=list(data.get("items") or []),
            closing_statement=data.get("closing_statement"),
        )


@dataclass
class SlideDesignSpec:
    """Full AI-generated design specification for the presentation."""

    slides: list[SlideSpec]

    @classmethod
    def from_dict(cls, data: dict) -> "SlideDesignSpec":
        """Build a SlideDesignSpec from a JSON-parsed dict."""
        return cls(slides=[SlideSpec.from_dict(s) for s in data.get("slides") or []])
