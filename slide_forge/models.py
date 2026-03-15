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
