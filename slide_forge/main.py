"""
CLI entry point for slide-forge.
"""
from __future__ import annotations

import argparse

from dotenv import load_dotenv
load_dotenv(dotenv_path=".env.local")
import re
import subprocess
import sys
from pathlib import Path

from slide_forge.ai_analyst import DataAnalyst
from slide_forge.ai_designer import SlideDesigner
from slide_forge.brand_researcher import BrandResearcher
from slide_forge.data_processor import DataProcessor
from slide_forge.models import DataSummary, SlideConfig
from slide_forge.slide_generator import SlideGenerator


def slugify(text: str) -> str:
    """Convert a string to a filesystem-safe slug."""
    text = text.lower().strip()
    text = re.sub(r"[^\w\s-]", "", text)
    text = re.sub(r"[\s_-]+", "-", text)
    text = re.sub(r"^-+|-+$", "", text)
    return text


def print_summary(summary: DataSummary) -> None:
    """Print a DataSummary to stdout in a human-readable format."""
    print("\n" + "=" * 60)
    print("DATA SUMMARY")
    print("=" * 60)
    print(f"  Source file : {summary.source_file}")
    print(f"  Rows        : {summary.row_count:,}")
    print(f"  Columns     : {len(summary.column_names)}")
    print()

    print("  Columns")
    print("  -------")
    for col in summary.column_names:
        kind = "numeric" if col in summary.numeric_columns else "categorical"
        print(f"    {col}  [{kind}]")
    print()

    if summary.key_stats:
        print("  Key Statistics")
        print("  --------------")
        for col, stats in summary.key_stats.items():
            print(f"    {col}:")
            print(f"      Min    : {stats['min']:.4g}")
            print(f"      Max    : {stats['max']:.4g}")
            print(f"      Mean   : {stats['mean']:.4g}")
            print(f"      Median : {stats['median']:.4g}")
        print()

    if summary.interesting_findings:
        print("  Interesting Findings")
        print("  --------------------")
        for i, finding in enumerate(summary.interesting_findings, start=1):
            print(f"    {i}. {finding}")
        print()

    print("=" * 60)


def build_parser() -> argparse.ArgumentParser:
    """Build and return the argument parser for the CLI."""
    parser = argparse.ArgumentParser(
        prog="slide-forge",
        description=(
            "Generate a branded PowerPoint presentation from a data file "
            "and a company website URL. Pass --ui to launch the web interface."
        ),
    )
    parser.add_argument(
        "--ui",
        action="store_true",
        default=False,
        help="Launch the Streamlit web interface (ignores all other arguments).",
    )
    parser.add_argument(
        "--data",
        default=None,
        metavar="PATH",
        help="Path to the data file (CSV, Excel, or JSON). Required without --ui.",
    )
    parser.add_argument(
        "--company",
        default=None,
        metavar="URL",
        help="Company website URL used for brand research. Required without --ui.",
    )
    parser.add_argument(
        "--title",
        default=None,
        metavar="TEXT",
        help="Presentation title. Required without --ui.",
    )
    parser.add_argument(
        "--subtitle",
        default=None,
        metavar="TEXT",
        help="Optional presentation subtitle.",
    )
    parser.add_argument(
        "--output",
        default=None,
        metavar="PATH",
        help=(
            "Output path for the .pptx file. "
            "Defaults to output/<title-slug>.pptx."
        ),
    )
    parser.add_argument(
        "--max-slides",
        type=int,
        default=10,
        metavar="N",
        help="Maximum number of slides to generate (default: 10).",
    )
    parser.add_argument(
        "--audience",
        default=None,
        metavar="TEXT",
        help=(
            "Optional context about the intended audience "
            "(e.g. 'senior leadership team', 'quarterly board meeting'). "
            "Passed to the AI analyst to tailor insights."
        ),
    )
    return parser


def resolve_output_path(title: str, output: str | None) -> Path:
    """Determine the output .pptx path from the title or an explicit argument."""
    if output:
        return Path(output)
    output_dir = Path("output")
    output_dir.mkdir(exist_ok=True)
    return output_dir / f"{slugify(title)}.pptx"


def main(argv: list[str] | None = None) -> int:
    """Run the slide-forge CLI.

    Returns:
        An exit code (0 for success, non-zero for failure).
    """
    parser = build_parser()
    args = parser.parse_args(argv)

    # --ui: launch the Streamlit web interface
    if args.ui:
        app_path = Path(__file__).parent / "app.py"
        subprocess.run(["streamlit", "run", str(app_path)], check=False)
        return 0

    # CLI mode: validate required arguments
    missing = [
        flag
        for flag, val in (
            ("--data", args.data),
            ("--company", args.company),
            ("--title", args.title),
        )
        if not val
    ]
    if missing:
        print(
            f"Error: the following arguments are required in CLI mode: {', '.join(missing)}\n"
            "Tip: pass --ui to launch the web interface instead.",
            file=sys.stderr,
        )
        return 1

    # 1. Load and validate data
    print(f"\nLoading data from '{args.data}'...")
    processor = DataProcessor()
    try:
        df, summary = processor.load(args.data)
    except (FileNotFoundError, ValueError) as exc:
        print(f"\nError: {exc}", file=sys.stderr)
        return 1

    print_summary(summary)

    # 2. AI analysis
    print("\nAnalysing data with AI...")
    analyst = DataAnalyst()
    plan = analyst.analyse(df, summary, args.title, audience_context=args.audience)
    print(f"  Narrative arc: {plan.narrative_arc}")
    print(f"  {len(plan.insights)} insight(s) identified.")

    # 3. Brand research
    output_path = resolve_output_path(args.title, args.output)
    config = SlideConfig(
        title=args.title,
        subtitle=args.subtitle,
        max_slides=args.max_slides,
    )

    print(f"\nResearching brand from {args.company}...")
    researcher = BrandResearcher()
    brand, brand_report = researcher.research_with_report(args.company)

    print("\n" + "=" * 60)
    print("BRAND PROFILE")
    print("=" * 60)
    print(brand.to_summary())
    print()
    print("  Extraction report")
    print("  -----------------")
    for key, value in brand_report.items():
        print(f"    {key:<20}: {value}")
    print("=" * 60)

    # 4. AI slide design
    print("\nDesigning slides with AI...")
    designer = SlideDesigner()
    design_spec = designer.design(plan, brand, slide_count=config.max_slides)
    print(f"  {len(design_spec.slides)} slide(s) specified.")

    # 5. Slide generation
    print("\nGenerating slides...")
    generator = SlideGenerator()
    generated_path = generator.generate(
        df, summary, brand, config,
        output_path=output_path,
        plan=plan,
        design_spec=design_spec,
    )
    n_slides = len(__import__("pptx").Presentation(str(generated_path)).slides)
    print(f"\n{n_slides} slides generated at {generated_path}")

    return 0


if __name__ == "__main__":
    sys.exit(main())
