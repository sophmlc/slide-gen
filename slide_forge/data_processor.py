"""
Data ingestion, validation, and summarisation for slide-forge.
"""
from __future__ import annotations

from pathlib import Path

import pandas as pd

from slide_forge.models import DataSummary, Finding

SUPPORTED_EXTENSIONS = {".csv", ".xlsx", ".xls", ".json"}


class DataProcessor:
    """Loads, validates, and summarises tabular data from CSV, Excel, or JSON files."""

    def load(self, file_path: str | Path) -> tuple[pd.DataFrame, DataSummary]:
        """Load a data file and return a cleaned DataFrame together with a DataSummary.

        Args:
            file_path: Path to the data file. Supported formats: CSV, Excel, JSON.

        Returns:
            A tuple of (DataFrame, DataSummary).

        Raises:
            FileNotFoundError: If the file does not exist.
            ValueError: If the format is unsupported, the dataset is empty,
                        or no numeric columns are found.
        """
        path = Path(file_path)
        self._validate_path(path)
        df = self._read_file(path)
        self._validate_data(df, path)
        df = self._clean(df)
        summary = self._summarise(df, path)
        return df, summary

    # ------------------------------------------------------------------
    # Private helpers
    # ------------------------------------------------------------------

    def _validate_path(self, path: Path) -> None:
        """Raise clear errors for missing or unsupported files."""
        if not path.exists():
            raise FileNotFoundError(
                f"Data file not found: '{path}'. "
                "Please check the path and try again."
            )
        if path.suffix.lower() not in SUPPORTED_EXTENSIONS:
            raise ValueError(
                f"Unsupported file format '{path.suffix}'. "
                f"Supported formats are: {', '.join(sorted(SUPPORTED_EXTENSIONS))}."
            )

    def _read_file(self, path: Path) -> pd.DataFrame:
        """Read the file into a DataFrame based on its extension."""
        suffix = path.suffix.lower()
        if suffix == ".csv":
            return pd.read_csv(path)
        if suffix in {".xlsx", ".xls"}:
            return pd.read_excel(path)
        if suffix == ".json":
            return pd.read_json(path)
        # Should be unreachable after _validate_path, but kept for safety.
        raise ValueError(f"Unsupported file format: '{suffix}'.")

    def _validate_data(self, df: pd.DataFrame, path: Path) -> None:
        """Raise errors for empty datasets or datasets with no numeric columns."""
        if df.empty:
            raise ValueError(
                f"The dataset '{path.name}' contains no rows. "
                "Please provide a file with at least one row of data."
            )
        numeric_cols = df.select_dtypes(include="number").columns.tolist()
        if not numeric_cols:
            raise ValueError(
                f"The dataset '{path.name}' contains no numeric columns. "
                "At least one numeric column is required to generate meaningful slides."
            )

    def _clean(self, df: pd.DataFrame) -> pd.DataFrame:
        """Apply basic cleaning: strip whitespace from string columns."""
        str_cols = df.select_dtypes(exclude="number").columns
        for col in str_cols:
            df[col] = df[col].str.strip()
        return df

    def _summarise(self, df: pd.DataFrame, path: Path) -> DataSummary:
        """Build a DataSummary from the loaded DataFrame."""
        numeric_cols = df.select_dtypes(include="number").columns.tolist()
        categorical_cols = df.select_dtypes(exclude="number").columns.tolist()

        key_stats: dict = {}
        for col in numeric_cols:
            series = df[col].dropna()
            key_stats[col] = {
                "min": float(series.min()),
                "max": float(series.max()),
                "mean": float(series.mean()),
                "median": float(series.median()),
            }

        interesting_findings, rich_findings = self._build_findings(df, numeric_cols)

        return DataSummary(
            source_file=str(path),
            row_count=len(df),
            column_names=df.columns.tolist(),
            numeric_columns=numeric_cols,
            categorical_columns=categorical_cols,
            key_stats=key_stats,
            interesting_findings=interesting_findings,
            findings=rich_findings,
        )

    def _build_findings(
        self, df: pd.DataFrame, numeric_cols: list[str]
    ) -> tuple[list[str], list[Finding]]:
        """Identify up to 5 interesting findings and return both plain strings and rich objects.

        Heuristics applied (in priority order):
        1. Columns with potential outliers (values beyond +/-2 standard deviations).
        2. Largest variance.
        3. Largest range (max - min).

        Returns:
            A tuple of (interesting_findings: list[str], findings: list[Finding]).
        """
        if not numeric_cols:
            return [], []

        # Detect whether a date column exists (for choosing chart type)
        date_keywords = ("date", "time", "year", "month", "week", "day")
        has_date_col = any(
            any(kw in col.lower() for kw in date_keywords)
            for col in df.columns
        )

        candidates: list[tuple[float, str]] = []
        for col in numeric_cols:
            series = df[col].dropna()
            if len(series) < 2:
                continue
            col_range = float(series.max() - series.min())
            variance = float(series.var())
            std = float(series.std())
            mean = float(series.mean())
            outlier_count = int(((series - mean).abs() > 2 * std).sum())
            score = col_range + variance + outlier_count * 10
            candidates.append((score, col))

        candidates.sort(reverse=True)
        top_columns = [col for _, col in candidates[:5]]
        top_scores = {col: score for score, col in candidates[:5]}

        plain_findings: list[str] = []
        rich_findings: list[Finding] = []

        for col in top_columns:
            series = df[col].dropna()
            std = float(series.std())
            mean = float(series.mean())
            outlier_count = int(((series - mean).abs() > 2 * std).sum())
            col_range = float(series.max() - series.min())
            col_display = col.replace("_", " ").title()
            chart_type = "line" if has_date_col else "bar"

            if outlier_count > 0:
                plain_findings.append(
                    f"'{col}' has {outlier_count} potential outlier(s) "
                    f"(beyond +/-2 standard deviations from the mean of {mean:.2f})."
                )
                heading = f"{col_display} Contains Exceptional Values"
                so_what = (
                    f"With {outlier_count} value(s) beyond expected ranges, "
                    f"{col_display.lower()} may reflect unusual events, seasonal spikes, "
                    "or data quality issues that warrant further investigation."
                )
            else:
                plain_findings.append(
                    f"'{col}' shows a wide range of {col_range:.2f} "
                    f"(min {series.min():.2f} → max {series.max():.2f})."
                )
                heading = f"{col_display} Shows Significant Variability"
                so_what = (
                    f"The gap between the minimum ({series.min():.2f}) and maximum "
                    f"({series.max():.2f}) values in {col_display.lower()} suggests "
                    "distinct performance tiers or market segments worth exploring."
                )

            rich_findings.append(
                Finding(
                    column=col,
                    heading=heading,
                    so_what=so_what,
                    chart_type=chart_type,
                    stat_score=top_scores.get(col, 0.0),
                )
            )

        return plain_findings, rich_findings
