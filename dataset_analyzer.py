"""
Universal Dataset Analyzer
==========================

A beginner-friendly dataset analysis application supporting:
    - CSV, Excel (.xlsx/.xls), and JSON files
    - A Tkinter GUI with Browse and Drag & Drop
    - A command-line interface (CLI)
    - Basic and advanced exploratory data analysis (EDA)
    - Column profiling, semantic type detection, and data validation checks
    - Optional, non-destructive data cleaning and CSV/Excel export
    - Histograms and a correlation heatmap
    - A self-contained HTML report

Examples
--------
Launch the graphical interface:
    python dataset_analyzer.py

Analyze a CSV file from the terminal:
    python dataset_analyzer.py data.csv

Choose an output path:
    python dataset_analyzer.py data.csv --output reports/report.html

Choose an Excel worksheet:
    python dataset_analyzer.py data.xlsx --sheet Sheet1

Dependencies
------------
    pip install pandas numpy matplotlib

Optional dependencies:
    pip install openpyxl       # .xlsx files and Excel export
    pip install xlrd           # .xls files
    pip install tkinterdnd2    # drag-and-drop in the GUI

Tkinter is included with many Python installations. On some Linux systems,
install the OS package for Tkinter separately.
"""

from __future__ import annotations

import argparse
import base64
import html
import io
import json
import os
import sys
import threading
import warnings
import webbrowser
from pathlib import Path
from typing import Any

import matplotlib

# Use a non-interactive backend so charts can be generated in a worker thread
# and saved without opening separate Matplotlib windows.
matplotlib.use("Agg")

import matplotlib.pyplot as plt
import numpy as np
import pandas as pd


SUPPORTED_EXTENSIONS = {".csv", ".xlsx", ".xls", ".json"}
MAX_NUMERIC_CHARTS = 6
MAX_CORRELATION_COLUMNS = 20
MAX_CATEGORIES_PER_COLUMN = 10
MAX_CATEGORY_COLUMNS = 10
DATASET_PREVIEW_ROWS = 10


# ---------------------------------------------------------------------------
# 1. DATA LOADING
# ---------------------------------------------------------------------------

def load_dataset(file_path: str | Path, sheet: str | int | None = None) -> pd.DataFrame:
    """
    Load a CSV, Excel, or JSON file into a pandas DataFrame.

    JSON handling:
        - A JSON array of objects becomes a table.
        - A JSON object containing a list of records is normalized.
        - Other valid JSON structures are passed to pandas where possible.

    Args:
        file_path: Path to the dataset.
        sheet: Optional Excel worksheet name or zero-based worksheet index.

    Returns:
        A pandas DataFrame.

    Raises:
        FileNotFoundError: If the file does not exist.
        ValueError: If the extension or JSON structure is unsupported.
        ImportError: If an optional Excel engine is not installed.
    """
    path = Path(file_path).expanduser()

    if not path.is_file():
        raise FileNotFoundError(f"Dataset file was not found: {path}")

    extension = path.suffix.lower()

    if extension not in SUPPORTED_EXTENSIONS:
        allowed = ", ".join(sorted(SUPPORTED_EXTENSIONS))
        raise ValueError(
            f"Unsupported file type '{extension}'. Supported formats: {allowed}"
        )

    if extension == ".csv":
        return pd.read_csv(path)

    if extension in {".xlsx", ".xls"}:
        try:
            return pd.read_excel(path, sheet_name=sheet if sheet is not None else 0)
        except ImportError as exc:
            engine_hint = "openpyxl" if extension == ".xlsx" else "xlrd"
            raise ImportError(
                f"Reading {extension} files requires an Excel engine. "
                f"Install it with: pip install {engine_hint}"
            ) from exc

    # JSON files can contain records, nested objects, or column-oriented data.
    with path.open("r", encoding="utf-8") as json_file:
        data = json.load(json_file)

    if isinstance(data, list):
        if not data:
            return pd.DataFrame()
        if all(isinstance(item, dict) for item in data):
            return pd.json_normalize(data)
        return pd.DataFrame(data)

    if isinstance(data, dict):
        # Common format: {"records": [...]} or {"students": [...]}
        list_values = [value for value in data.values() if isinstance(value, list)]
        if len(data) == 1 and len(list_values) == 1:
            records = list_values[0]
            if all(isinstance(item, dict) for item in records):
                return pd.json_normalize(records)

        try:
            return pd.read_json(io.StringIO(json.dumps(data)))
        except ValueError:
            return pd.json_normalize(data)

    raise ValueError(
        "The JSON root must be an object or an array. "
        "This JSON structure cannot be converted into a table automatically."
    )


# ---------------------------------------------------------------------------
# 2. DATA CLEANING HELPERS AND STATISTICS
# ---------------------------------------------------------------------------

def _is_nested_value(value: Any) -> bool:
    """Return True when a cell contains a list, dictionary, or set."""
    return isinstance(value, (list, dict, set))


def count_duplicate_rows(dataframe: pd.DataFrame) -> int:
    """
    Count duplicate rows, including rows containing list/dict values.

    Nested values are converted to stable JSON/string representations only
    for duplicate checking. The original DataFrame is not modified.
    """
    comparable = dataframe.copy()

    for column in comparable.columns:
        if comparable[column].map(_is_nested_value).any():
            comparable[column] = comparable[column].map(
                lambda value: json.dumps(value, sort_keys=True, default=str)
                if _is_nested_value(value)
                else value
            )

    return int(comparable.duplicated().sum())


def _safe_numeric_dataframe(dataframe: pd.DataFrame) -> pd.DataFrame:
    """Return numeric columns with positive/negative infinity treated as NaN."""
    numeric = dataframe.select_dtypes(include=np.number).copy()
    return numeric.replace([np.inf, -np.inf], np.nan)


def analyze_dataset(dataframe: pd.DataFrame) -> dict[str, Any]:
    """
    Calculate descriptive statistics and common data-quality indicators.

    This function does not change the input DataFrame.
    """
    if dataframe.empty:
        raise ValueError("The dataset is empty.")

    row_count, column_count = dataframe.shape

    numeric_columns = dataframe.select_dtypes(
        include=np.number
    ).columns.tolist()

    categorical_columns = dataframe.select_dtypes(
        include=["object", "category", "bool", "string"]
    ).columns.tolist()

    missing_by_column = dataframe.isna().sum()
    total_missing = int(missing_by_column.sum())
    total_cells = row_count * column_count

    missing_percentage = (
        (total_missing / total_cells) * 100 if total_cells else 0.0
    )

    numeric_data = _safe_numeric_dataframe(dataframe)
    numeric_summary = numeric_data.describe().T

    if categorical_columns:
        categorical_summary = dataframe[categorical_columns].describe().T
    else:
        categorical_summary = pd.DataFrame()

    missing_report = pd.DataFrame(
        {
            "Column": missing_by_column.index.astype(str),
            "Missing Values": missing_by_column.values,
            "Missing Percentage": (
                missing_by_column.values / row_count * 100
                if row_count
                else 0
            ),
        }
    )
    missing_report = (
        missing_report[missing_report["Missing Values"] > 0]
        .sort_values("Missing Values", ascending=False)
        .reset_index(drop=True)
    )

    # IQR outlier detection. This identifies potential outliers; it does not
    # decide whether a value is erroneous or should be removed.
    outlier_rows: list[dict[str, Any]] = []

    for column in numeric_columns:
        values = numeric_data[column].dropna()

        if len(values) < 4:
            continue

        q1 = values.quantile(0.25)
        q3 = values.quantile(0.75)
        iqr = q3 - q1

        if not np.isfinite(iqr) or iqr == 0:
            continue

        lower_bound = q1 - 1.5 * iqr
        upper_bound = q3 + 1.5 * iqr
        outlier_count = int(
            ((values < lower_bound) | (values > upper_bound)).sum()
        )

        outlier_rows.append(
            {
                "Column": str(column),
                "Outliers": outlier_count,
                "Outlier Percentage": round(
                    outlier_count / len(values) * 100, 2
                ),
                "Lower Bound": round(float(lower_bound), 3),
                "Upper Bound": round(float(upper_bound), 3),
            }
        )

    outlier_report = pd.DataFrame(
        outlier_rows,
        columns=[
            "Column",
            "Outliers",
            "Outlier Percentage",
            "Lower Bound",
            "Upper Bound",
        ],
    )

    # Frequency tables for a limited number of categorical columns.
    category_results: dict[str, pd.Series] = {}

    for column in categorical_columns[:MAX_CATEGORY_COLUMNS]:
        frequencies = (
            dataframe[column]
            .fillna("(Missing)")
            .astype(str)
            .value_counts()
            .head(MAX_CATEGORIES_PER_COLUMN)
        )
        category_results[str(column)] = frequencies

    correlation = numeric_data.corr()
    high_correlation_rows: list[dict[str, Any]] = []

    for first_index in range(len(numeric_columns)):
        for second_index in range(first_index + 1, len(numeric_columns)):
            correlation_value = correlation.iloc[first_index, second_index]

            if pd.notna(correlation_value) and abs(correlation_value) >= 0.8:
                high_correlation_rows.append(
                    {
                        "Column 1": str(numeric_columns[first_index]),
                        "Column 2": str(numeric_columns[second_index]),
                        "Correlation": round(float(correlation_value), 3),
                    }
                )

    high_correlations = pd.DataFrame(
        high_correlation_rows,
        columns=["Column 1", "Column 2", "Correlation"],
    )

    return {
        "rows": row_count,
        "columns": column_count,
        "numeric_columns": numeric_columns,
        "categorical_columns": categorical_columns,
        "missing_report": missing_report,
        "missing_percentage": missing_percentage,
        "duplicate_count": count_duplicate_rows(dataframe),
        "numeric_summary": numeric_summary,
        "categorical_summary": categorical_summary,
        "outlier_report": outlier_report,
        "category_results": category_results,
        "high_correlations": high_correlations,
        "memory_mb": dataframe.memory_usage(deep=True).sum() / (1024**2),
    }


# ---------------------------------------------------------------------------
# 3. RECOMMENDATIONS
# ---------------------------------------------------------------------------

def generate_recommendations(report: dict[str, Any]) -> list[str]:
    """Create simple, rule-based suggestions from the analysis results."""
    recommendations: list[str] = []

    if report["missing_percentage"] > 0:
        recommendations.append(
            "Investigate missing values. Choose an imputation or removal "
            "strategy based on the meaning of each column."
        )
    else:
        recommendations.append("No missing values were detected.")

    if report["duplicate_count"] > 0:
        recommendations.append(
            f"Found {report['duplicate_count']} duplicate rows. "
            "Review them before analysis or model training."
        )
    else:
        recommendations.append("No duplicate rows were detected.")

    if not report["outlier_report"].empty:
        recommendations.append(
            "Potential outliers were detected using the IQR rule. "
            "Investigate them before deciding whether to retain or transform them."
        )

    if not report["high_correlations"].empty:
        recommendations.append(
            "Strong numerical correlations were detected. "
            "Investigate possible multicollinearity and relationships between features."
        )

    if not report["numeric_columns"]:
        recommendations.append(
            "No numerical columns were identified. Check whether numeric "
            "values were imported as text."
        )

    if not report["categorical_columns"]:
        recommendations.append("No categorical columns were identified.")

    recommendations.append(
        "The basic data-quality indicator is a simple heuristic based on "
        "missing and duplicate rows; it is not a statistical quality guarantee."
    )

    return recommendations


# ---------------------------------------------------------------------------
# 4. CHART GENERATION
# ---------------------------------------------------------------------------

def chart_to_base64(figure: plt.Figure) -> str:
    """Convert a Matplotlib figure into a base64 PNG data URL."""
    image_buffer = io.BytesIO()

    figure.savefig(
        image_buffer,
        format="png",
        bbox_inches="tight",
        dpi=110,
    )
    plt.close(figure)
    image_buffer.seek(0)

    encoded_image = base64.b64encode(image_buffer.read()).decode("utf-8")
    return f"data:image/png;base64,{encoded_image}"


def generate_numeric_charts(dataframe: pd.DataFrame) -> list[dict[str, str]]:
    """Generate histograms for up to six numerical columns."""
    charts: list[dict[str, str]] = []
    numeric_columns = dataframe.select_dtypes(include=np.number).columns[
        :MAX_NUMERIC_CHARTS
    ]

    for column in numeric_columns:
        values = (
            dataframe[column]
            .replace([np.inf, -np.inf], np.nan)
            .dropna()
        )

        if values.empty:
            continue

        figure, axis = plt.subplots(figsize=(7, 4))
        axis.hist(values, bins=30, edgecolor="black")
        axis.set_title(f"Distribution: {column}")
        axis.set_xlabel(str(column))
        axis.set_ylabel("Frequency")
        figure.tight_layout()

        charts.append(
            {
                "title": f"Distribution of {column}",
                "image": chart_to_base64(figure),
            }
        )

    return charts


def generate_correlation_chart(dataframe: pd.DataFrame) -> str | None:
    """Generate a correlation heatmap when at least two numeric columns exist."""
    numeric_data = _safe_numeric_dataframe(dataframe)

    if numeric_data.shape[1] < 2:
        return None

    numeric_data = numeric_data.iloc[:, :MAX_CORRELATION_COLUMNS]
    correlation = numeric_data.corr()

    figure, axis = plt.subplots(figsize=(9, 7))
    image = axis.imshow(
        correlation,
        cmap="coolwarm",
        vmin=-1,
        vmax=1,
        aspect="auto",
    )

    positions = range(len(correlation.columns))
    axis.set_xticks(list(positions))
    axis.set_yticks(list(positions))
    axis.set_xticklabels(
        correlation.columns,
        rotation=90,
        fontsize=8,
    )
    axis.set_yticklabels(correlation.columns, fontsize=8)
    axis.set_title("Numerical Correlation Heatmap")
    figure.colorbar(image, ax=axis, label="Correlation")
    figure.tight_layout()

    return chart_to_base64(figure)



# ---------------------------------------------------------------------------
# 4B. ADVANCED DATA PROFILING AND OPTIONAL CLEANING
# ---------------------------------------------------------------------------

def build_column_profile(dataframe: pd.DataFrame) -> pd.DataFrame:
    """Build detailed statistics and inferred semantic types for each column."""
    rows = []
    for column in dataframe.columns:
        series = dataframe[column]
        non_null = series.dropna()
        date_candidate = False
        if series.dtype == "object" and len(non_null):
            sample = non_null.astype(str).head(200)
            date_candidate = pd.to_datetime(sample, errors="coerce").notna().mean() >= 0.85
        if pd.api.types.is_datetime64_any_dtype(series) or date_candidate:
            detected = "Date/Time"
        elif pd.api.types.is_numeric_dtype(series):
            detected = "Numeric"
        elif pd.api.types.is_bool_dtype(series):
            detected = "Boolean"
        elif series.nunique(dropna=True) <= min(20, max(2, int(len(series) * 0.05))):
            detected = "Categorical"
        else:
            detected = "Text / High cardinality"
        row = {
            "Column": str(column), "Data Type": str(series.dtype),
            "Detected Type": detected, "Non-Null": int(series.notna().sum()),
            "Missing": int(series.isna().sum()),
            "Missing %": round(float(series.isna().mean() * 100), 2),
            "Unique": int(series.nunique(dropna=True)),
            "Unique %": round(float(series.nunique(dropna=True) / max(len(series), 1) * 100), 2),
            "Sample Values": ", ".join(map(str, non_null.head(3).tolist())),
        }
        if pd.api.types.is_numeric_dtype(series):
            values = pd.to_numeric(series, errors="coerce").replace([np.inf, -np.inf], np.nan)
            row.update({"Mean": values.mean(), "Median": values.median(),
                        "Std Dev": values.std(), "Min": values.min(), "Max": values.max(),
                        "Skewness": values.skew(), "Kurtosis": values.kurt()})
        rows.append(row)
    return pd.DataFrame(rows)


def build_data_validation_report(dataframe: pd.DataFrame) -> pd.DataFrame:
    """Flag common structural risks without modifying source data."""
    issues = []
    for name in dataframe.columns[dataframe.columns.duplicated()].tolist():
        issues.append({"Severity": "High", "Issue": "Duplicate column name", "Details": str(name)})
    for column in dataframe.columns:
        series = dataframe[column]
        missing_pct = float(series.isna().mean() * 100)
        if missing_pct >= 30:
            issues.append({"Severity": "Medium", "Issue": "High missingness", "Details": f"{column}: {missing_pct:.1f}% missing"})
        if len(series) > 1 and series.nunique(dropna=True) <= 1:
            issues.append({"Severity": "Low", "Issue": "Constant column", "Details": str(column)})
        if series.dtype == "object" and (series.dropna().astype(str).str.strip() == "").any():
            issues.append({"Severity": "Low", "Issue": "Whitespace-only values", "Details": str(column)})
    return pd.DataFrame(issues, columns=["Severity", "Issue", "Details"])


def clean_dataset(dataframe: pd.DataFrame, drop_duplicates: bool = False,
                  fill_numeric_median: bool = False, fill_categorical_mode: bool = False,
                  convert_dates: bool = False) -> pd.DataFrame:
    """Return an opt-in cleaned copy; never overwrite the source dataset."""
    cleaned = dataframe.copy()
    if convert_dates:
        for column in cleaned.select_dtypes(include=["object", "string"]).columns:
            sample = cleaned[column].dropna().astype(str).head(200)
            if len(sample) and pd.to_datetime(sample, errors="coerce").notna().mean() >= 0.85:
                cleaned[column] = pd.to_datetime(cleaned[column], errors="coerce")
    if drop_duplicates:
        cleaned = cleaned.drop_duplicates().copy()
    if fill_numeric_median:
        for column in cleaned.select_dtypes(include=np.number).columns:
            median = cleaned[column].replace([np.inf, -np.inf], np.nan).median()
            if pd.notna(median):
                cleaned[column] = cleaned[column].fillna(median)
    if fill_categorical_mode:
        for column in cleaned.select_dtypes(include=["object", "category", "string", "bool"]).columns:
            modes = cleaned[column].mode(dropna=True)
            if not modes.empty:
                cleaned[column] = cleaned[column].fillna(modes.iloc[0])
    return cleaned


def export_cleaned_dataset(dataframe: pd.DataFrame, output_path: str | Path) -> Path:
    """Export cleaned data to CSV or XLSX."""
    path = Path(output_path).expanduser()
    path.parent.mkdir(parents=True, exist_ok=True)
    if path.suffix.lower() == ".csv":
        dataframe.to_csv(path, index=False)
    elif path.suffix.lower() == ".xlsx":
        dataframe.to_excel(path, index=False)
    else:
        raise ValueError("Cleaned data export supports .csv and .xlsx files.")
    return path.resolve()


# ---------------------------------------------------------------------------
# 5. HTML REPORT
# ---------------------------------------------------------------------------

def dataframe_to_html(
    dataframe: pd.DataFrame,
    empty_message: str = "No issues found.",
) -> str:
    """Convert a DataFrame to a safe HTML table."""
    if dataframe.empty:
        return f"<p>{html.escape(empty_message)}</p>"

    return dataframe.to_html(
        index=False,
        border=0,
        classes="data-table",
        float_format=lambda value: f"{value:.3f}",
        escape=True,
    )


def calculate_quality_indicator(report: dict[str, Any]) -> float:
    """
    Calculate a basic heuristic indicator.

    It only penalizes missing-value percentage and duplicate-row percentage.
    It must not be interpreted as a comprehensive or validated quality score.
    """
    score = 100.0
    rows = report["rows"]

    if rows and report["columns"]:
        score -= min(report["missing_percentage"], 40)
        duplicate_percentage = report["duplicate_count"] / rows * 100
        score -= min(duplicate_percentage, 30)

    return max(0.0, round(score, 1))


def generate_html_report(
    dataframe: pd.DataFrame,
    report: dict[str, Any],
    input_path: str | Path,
    output_path: str | Path,
) -> Path:
    """Build and save a self-contained HTML analysis report."""
    output_file = Path(output_path).expanduser()
    output_file.parent.mkdir(parents=True, exist_ok=True)

    recommendations = generate_recommendations(report)
    numeric_charts = generate_numeric_charts(dataframe)
    correlation_image = generate_correlation_chart(dataframe)

    file_name = html.escape(Path(input_path).name)
    generated_time = pd.Timestamp.now().strftime("%Y-%m-%d %H:%M:%S")
    quality_score = calculate_quality_indicator(report)
    column_profile_html = dataframe_to_html(build_column_profile(dataframe))
    validation_html = dataframe_to_html(build_data_validation_report(dataframe), "No common structural risks detected.")

    dtype_report = pd.DataFrame(
        {
            "Column": dataframe.dtypes.index.astype(str),
            "Data Type": dataframe.dtypes.astype(str).values,
            "Non-Null Values": dataframe.notna().sum().values,
        }
    )

    category_html_parts: list[str] = []
    for column, frequencies in report["category_results"].items():
        frequency_frame = (
            frequencies.rename("Frequency")
            .rename_axis("Category")
            .reset_index()
        )
        category_html_parts.append(
            f"<h3>{html.escape(column)}</h3>"
            + dataframe_to_html(frequency_frame)
        )
    category_html = "\n".join(category_html_parts)

    chart_html_parts: list[str] = []
    for chart in numeric_charts:
        chart_html_parts.append(
            f"""
            <div class="chart">
                <h3>{html.escape(chart['title'])}</h3>
                <img src="{chart['image']}" alt="Numerical distribution chart">
            </div>
            """
        )

    if correlation_image:
        chart_html_parts.append(
            f"""
            <div class="chart">
                <h3>Correlation Heatmap</h3>
                <img src="{correlation_image}" alt="Correlation heatmap">
            </div>
            """
        )
    charts_html = "\n".join(chart_html_parts)

    recommendation_html = "\n".join(
        f"<li>{html.escape(item)}</li>" for item in recommendations
    )

    preview_html = dataframe.head(DATASET_PREVIEW_ROWS).to_html(
        index=False,
        border=0,
        classes="data-table",
        escape=True,
    )

    numeric_summary_html = dataframe_to_html(
        report["numeric_summary"].reset_index().rename(
            columns={"index": "Column"}
        )
    )

    categorical_summary_html = dataframe_to_html(
        report["categorical_summary"].reset_index().rename(
            columns={"index": "Column"}
        ),
        "No categorical columns available.",
    )

    missing_html = dataframe_to_html(
        report["missing_report"],
        "No missing values detected.",
    )

    outlier_html = dataframe_to_html(
        report["outlier_report"],
        "No potential outliers detected.",
    )

    correlation_html = dataframe_to_html(
        report["high_correlations"],
        "No correlations with absolute value >= 0.8 detected.",
    )

    html_content = f"""<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Dataset Analysis Report</title>
    <style>
        body {{
            font-family: Arial, sans-serif;
            background: #f4f6f9;
            color: #222;
            margin: 0;
            padding: 25px;
        }}
        .container {{ max-width: 1200px; margin: auto; }}
        h1, h2 {{ color: #17365d; }}
        .card-container {{
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(180px, 1fr));
            gap: 15px;
            margin: 25px 0;
        }}
        .card {{
            background: white;
            padding: 20px;
            border-radius: 10px;
            box-shadow: 0 2px 8px #00000012;
        }}
        .card h3 {{ color: #555; font-size: 14px; }}
        .card p {{
            font-size: 25px;
            font-weight: bold;
            color: #1769aa;
        }}
        section {{
            background: white;
            padding: 22px;
            border-radius: 10px;
            margin: 20px 0;
            overflow-x: auto;
        }}
        .data-table {{
            width: 100%;
            border-collapse: collapse;
            margin: 15px 0;
            font-size: 13px;
        }}
        .data-table th, .data-table td {{
            padding: 10px;
            border: 1px solid #ddd;
            text-align: left;
        }}
        .data-table th {{ background: #17365d; color: white; }}
        .data-table tr:nth-child(even) {{ background: #f1f5f9; }}
        .chart {{ margin: 25px 0; }}
        .chart img {{ max-width: 100%; height: auto; }}
        li {{ margin: 10px 0; }}
        footer {{ text-align: center; color: #777; padding: 20px; }}
        .note {{ color: #555; font-size: 13px; }}
        @media(max-width: 600px) {{
            body {{ padding: 10px; }}
            section {{ padding: 12px; }}
        }}
    </style>
</head>
<body>
<div class="container">
    <h1>Universal Dataset Analyzer</h1>
    <p><b>Dataset:</b> {file_name}</p>
    <p><b>Generated:</b> {html.escape(generated_time)}</p>

    <div class="card-container">
        <div class="card"><h3>Total Rows</h3><p>{report['rows']:,}</p></div>
        <div class="card"><h3>Total Columns</h3><p>{report['columns']:,}</p></div>
        <div class="card"><h3>Missing Values</h3><p>{report['missing_percentage']:.2f}%</p></div>
        <div class="card"><h3>Duplicate Rows</h3><p>{report['duplicate_count']:,}</p></div>
        <div class="card"><h3>Memory Usage</h3><p>{report['memory_mb']:.2f} MB</p></div>
        <div class="card"><h3>Basic Quality Indicator</h3><p>{quality_score}/100</p></div>
    </div>

    <section>
        <h2>1. Dataset Preview</h2>
        {preview_html}
    </section>

    <section>
        <h2>2. Column Information</h2>
        {dataframe_to_html(dtype_report)}
        <p>Numerical columns: {len(report['numeric_columns'])}</p>
        <p>Categorical columns: {len(report['categorical_columns'])}</p>
    </section>

    <section><h2>3. Missing Value Analysis</h2>{missing_html}</section>
    <section><h2>4. Duplicate Analysis</h2><p>Duplicate rows: {report['duplicate_count']}</p></section>
    <section><h2>5. Numerical Statistical Summary</h2>{numeric_summary_html}</section>
    <section><h2>6. Categorical Statistical Summary</h2>{categorical_summary_html}</section>
    <section><h2>7. Outlier Analysis (IQR Method)</h2>{outlier_html}</section>
    <section><h2>8. Correlation Analysis</h2>{correlation_html}</section>
    <section>
        <h2>9. Categorical Frequencies</h2>
        {category_html if category_html else '<p>No categorical columns available.</p>'}
    </section>
    <section>
        <h2>10. Visualizations</h2>
        {charts_html if charts_html else '<p>No charts could be generated.</p>'}
    </section>
    <section><h2>11. Automated Recommendations</h2><ul>{recommendation_html}</ul></section>
    <section><h2>12. Advanced Column Profiling</h2>{column_profile_html}</section>
    <section><h2>13. Data Validation Checks</h2>{validation_html}</section>

    <p class="note">
        The basic quality indicator is a simple heuristic based on missing
        values and duplicate rows. It is not a comprehensive data-quality score.
    </p>
    <footer>Generated using Universal Dataset Analyzer | Python</footer>
</div>
</body>
</html>
"""

    output_file.write_text(html_content, encoding="utf-8")
    return output_file.resolve()


# ---------------------------------------------------------------------------
# 6. COMMAND-LINE INTERFACE
# ---------------------------------------------------------------------------

def run_cli(args: argparse.Namespace) -> int:
    """Run the dataset analysis workflow from the command line."""
    try:
        print("\n" + "=" * 55)
        print("       UNIVERSAL DATASET ANALYZER")
        print("=" * 55)

        print("\n[1/4] Loading dataset...")
        dataframe = load_dataset(args.file, args.sheet)

        if dataframe.empty:
            raise ValueError("The dataset is empty.")

        print("[2/4] Analyzing dataset...")
        report = analyze_dataset(dataframe)

        cleaning_requested = any((args.drop_duplicates, args.fill_numeric_median,
                                  args.fill_categorical_mode, args.convert_dates))
        cleaned_path = None
        if cleaning_requested:
            cleaned = clean_dataset(
                dataframe, drop_duplicates=args.drop_duplicates,
                fill_numeric_median=args.fill_numeric_median,
                fill_categorical_mode=args.fill_categorical_mode,
                convert_dates=args.convert_dates,
            )
            if args.clean_output:
                cleaned_path = export_cleaned_dataset(cleaned, args.clean_output)

        print("[3/4] Generating visualizations and report...")
        report_path = generate_html_report(dataframe, report, args.file, args.output)

        print("[4/4] Analysis completed successfully!")
        print("\n" + "=" * 55)
        print("             ANALYSIS SUMMARY")
        print("=" * 55)
        print(f"Dataset Rows        : {report['rows']:,}")
        print(f"Dataset Columns     : {report['columns']:,}")
        print(f"Numerical Columns   : {len(report['numeric_columns'])}")
        print(f"Categorical Columns : {len(report['categorical_columns'])}")
        print(f"Missing Percentage : {report['missing_percentage']:.2f}%")
        print(f"Duplicate Rows      : {report['duplicate_count']:,}")
        print(f"Memory Usage        : {report['memory_mb']:.2f} MB")
        print(f"\nReport saved at:\n{report_path}")
        if cleaned_path:
            print(f"Cleaned dataset saved at:\n{cleaned_path}")
        elif cleaning_requested:
            print("Cleaning was applied in memory. Use --clean-output to export the cleaned copy.")
        print("\nOpen the HTML file in a browser to view the report.")

        if args.open_report:
            webbrowser.open(report_path.as_uri())

        return 0

    except Exception as error:
        print(f"\nERROR: {error}", file=sys.stderr)
        return 1


def build_argument_parser() -> argparse.ArgumentParser:
    """Create and configure the command-line argument parser."""
    parser = argparse.ArgumentParser(
        description="Universal Dataset Analyzer - Automated EDA Tool"
    )
    parser.add_argument(
        "file",
        nargs="?",
        help="Path to a CSV, Excel, or JSON dataset. Omit to launch the GUI.",
    )
    parser.add_argument(
        "--output",
        default="dataset_analysis_report.html",
        help="Output HTML report path (default: dataset_analysis_report.html).",
    )
    parser.add_argument(
        "--sheet",
        default=None,
        help="Excel worksheet name (optional).",
    )
    parser.add_argument(
        "--open-report",
        action="store_true",
        help="Open the generated HTML report in the default browser.",
    )
    parser.add_argument("--clean-output", default=None, help="Optional cleaned-data export path (.csv or .xlsx).")
    parser.add_argument("--drop-duplicates", action="store_true", help="Remove duplicate rows in the cleaned copy.")
    parser.add_argument("--fill-numeric-median", action="store_true", help="Fill numeric missing values with column medians.")
    parser.add_argument("--fill-categorical-mode", action="store_true", help="Fill categorical missing values with column modes.")
    parser.add_argument("--convert-dates", action="store_true", help="Convert columns that strongly resemble dates.")
    return parser


# ---------------------------------------------------------------------------
# 7. GRAPHICAL USER INTERFACE
# ---------------------------------------------------------------------------

def launch_gui() -> None:
    """Create and launch the Tkinter application."""
    try:
        import tkinter as tk
        from tkinter import filedialog, messagebox
    except ImportError as exc:
        raise RuntimeError(
            "Tkinter is not available in this Python installation."
        ) from exc

    # Drag-and-drop is optional. The GUI still works without tkinterdnd2.
    try:
        from tkinterdnd2 import DND_FILES, TkinterDnD
        root = TkinterDnD.Tk()
        drag_and_drop_available = True
    except ImportError:
        root = tk.Tk()
        drag_and_drop_available = False

    class DatasetAnalyzerGUI:
        """Tkinter front end for selecting, analyzing, and reporting datasets."""

        def __init__(self, window: tk.Tk) -> None:
            self.root = window
            self.root.title("Universal Dataset Analyzer")
            self.root.geometry("850x650")
            self.root.minsize(700, 550)
            self.root.configure(bg="#f3f6fa")

            self.file_path: str | None = None
            self.output_path: str | None = None
            self.analysis_running = False

            self._build_interface()
            self.root.protocol("WM_DELETE_WINDOW", self._on_close)

        def _build_interface(self) -> None:
            """Create all widgets and arrange them in the main window."""
            header = tk.Frame(self.root, bg="#17365d", height=100)
            header.pack(fill="x")

            tk.Label(
                header,
                text="UNIVERSAL DATASET ANALYZER",
                font=("Arial", 22, "bold"),
                bg="#17365d",
                fg="white",
            ).pack(pady=(20, 5))

            tk.Label(
                header,
                text="Automated Exploratory Data Analysis Tool",
                font=("Arial", 10),
                bg="#17365d",
                fg="#dce8f5",
            ).pack()

            main = tk.Frame(
                self.root,
                bg="#f3f6fa",
                padx=35,
                pady=25,
            )
            main.pack(fill="both", expand=True)

            tk.Label(
                main,
                text="Upload Your Dataset",
                font=("Arial", 17, "bold"),
                bg="#f3f6fa",
                fg="#17365d",
            ).pack(anchor="w", pady=(0, 15))

            self.drop_area = tk.Frame(
                main,
                bg="white",
                highlightbackground="#3985d6",
                highlightthickness=2,
                height=180,
            )
            self.drop_area.pack(fill="x", pady=5)
            self.drop_area.pack_propagate(False)

            tk.Label(
                self.drop_area,
                text="⬆",
                font=("Arial", 35),
                bg="white",
                fg="#3985d6",
            ).pack(pady=(15, 0))

            tk.Label(
                self.drop_area,
                text="Drag & Drop Your Dataset Here",
                font=("Arial", 15, "bold"),
                bg="white",
                fg="#17365d",
            ).pack(pady=5)

            drag_text = (
                "Supported: CSV | XLSX | XLS | JSON"
                if drag_and_drop_available
                else "Supported: CSV | XLSX | XLS | JSON (Browse to select)"
            )
            tk.Label(
                self.drop_area,
                text=drag_text,
                font=("Arial", 10),
                bg="white",
                fg="gray",
            ).pack()

            if drag_and_drop_available:
                self.drop_area.drop_target_register(DND_FILES)
                self.drop_area.dnd_bind("<<Drop>>", self._handle_drop)
                self.drop_area.dnd_bind(
                    "<<DragEnter>>",
                    lambda event: self.drop_area.configure(
                        highlightbackground="#198754"
                    ),
                )
                self.drop_area.dnd_bind(
                    "<<DragLeave>>",
                    lambda event: self.drop_area.configure(
                        highlightbackground="#3985d6"
                    ),
                )

            self.browse_button = tk.Button(
                main,
                text="Browse Dataset",
                font=("Arial", 11, "bold"),
                bg="#3985d6",
                fg="white",
                activebackground="#245c99",
                activeforeground="white",
                relief="flat",
                cursor="hand2",
                padx=20,
                pady=10,
                command=self._browse_file,
            )
            self.browse_button.pack(pady=15)

            info = tk.LabelFrame(
                main,
                text="Selected Dataset",
                font=("Arial", 11, "bold"),
                bg="#f3f6fa",
                fg="#17365d",
                padx=12,
                pady=12,
            )
            info.pack(fill="x", pady=5)

            self.file_label = tk.Label(
                info,
                text="No dataset selected",
                font=("Arial", 10),
                bg="#f3f6fa",
                fg="gray",
                anchor="w",
                justify="left",
            )
            self.file_label.pack(fill="x")

            output_frame = tk.Frame(main, bg="#f3f6fa")
            output_frame.pack(fill="x", pady=12)

            tk.Label(
                output_frame,
                text="Report Location:",
                font=("Arial", 10, "bold"),
                bg="#f3f6fa",
            ).pack(side="left")

            self.output_label = tk.Label(
                output_frame,
                text="Default: dataset_analysis_report.html",
                font=("Arial", 9),
                bg="#f3f6fa",
                fg="gray",
            )
            self.output_label.pack(side="left", padx=10)

            self.output_button = tk.Button(
                output_frame,
                text="Choose Location",
                command=self._choose_output,
                cursor="hand2",
            )
            self.output_button.pack(side="right")

            self.analyze_button = tk.Button(
                main,
                text="ANALYZE DATASET",
                font=("Arial", 13, "bold"),
                bg="#198754",
                fg="white",
                activebackground="#146c43",
                activeforeground="white",
                relief="flat",
                cursor="hand2",
                pady=14,
                command=self._start_analysis,
            )
            self.analyze_button.pack(fill="x", pady=15)

            self.status_label = tk.Label(
                main,
                text="Ready to analyze your dataset.",
                font=("Arial", 10),
                bg="#f3f6fa",
                fg="#17365d",
            )
            self.status_label.pack(pady=5)

            self.progress_label = tk.Label(
                main,
                text="",
                font=("Arial", 9),
                bg="#f3f6fa",
                fg="#3985d6",
            )
            self.progress_label.pack()

            tk.Label(
                self.root,
                text="Universal Dataset Analyzer | Python",
                bg="#17365d",
                fg="white",
                font=("Arial", 9),
                pady=10,
            ).pack(fill="x")

        # -------------------------- File selection -------------------------

        def _validate_file(self, path: str) -> bool:
            """Validate that a selected path is an existing supported file."""
            file_path = Path(path)

            if file_path.suffix.lower() not in SUPPORTED_EXTENSIONS:
                messagebox.showerror(
                    "Invalid File",
                    "Please select a CSV, Excel, or JSON file.",
                )
                return False

            if not file_path.is_file():
                messagebox.showerror(
                    "File Not Found",
                    "The selected file does not exist.",
                )
                return False

            return True

        def _browse_file(self) -> None:
            """Open the native file picker."""
            path = filedialog.askopenfilename(
                title="Choose Dataset",
                filetypes=[
                    ("Supported Datasets", "*.csv *.xlsx *.xls *.json"),
                    ("CSV Files", "*.csv"),
                    ("Excel Files", "*.xlsx *.xls"),
                    ("JSON Files", "*.json"),
                    ("All Files", "*.*"),
                ],
            )

            if path:
                self._select_file(path)

        def _handle_drop(self, event: Any) -> None:
            """Handle a file dropped into the drop area."""
            try:
                paths = self.root.tk.splitlist(event.data)

                if len(paths) != 1:
                    messagebox.showwarning(
                        "Select One File",
                        "Please drag and drop one dataset at a time.",
                    )
                    return

                self._select_file(paths[0])

            except Exception as error:
                messagebox.showerror("Drop Error", str(error))

        def _select_file(self, path: str) -> None:
            """Store a valid file path and update the selected-file display."""
            if self.analysis_running or not self._validate_file(path):
                return

            self.file_path = path
            selected_file = Path(path)
            size_mb = selected_file.stat().st_size / (1024 * 1024)

            self.file_label.configure(
                text=(
                    f"File: {selected_file.name}\n"
                    f"Format: {selected_file.suffix.upper()}\n"
                    f"Size: {size_mb:.2f} MB\n"
                    f"Location: {selected_file.resolve()}"
                ),
                fg="#198754",
            )

            if not self.output_path:
                self.output_path = str(
                    selected_file.parent / "dataset_analysis_report.html"
                )
                self.output_label.configure(
                    text=Path(self.output_path).name
                )

            self.status_label.configure(
                text="Dataset selected successfully.",
                fg="#198754",
            )

        def _choose_output(self) -> None:
            """Ask the user where the HTML report should be saved."""
            if self.analysis_running:
                return

            path = filedialog.asksaveasfilename(
                title="Save Analysis Report",
                defaultextension=".html",
                filetypes=[("HTML Report", "*.html")],
                initialfile="dataset_analysis_report.html",
            )

            if path:
                self.output_path = path
                self.output_label.configure(text=Path(path).name)

        # -------------------------- Analysis -------------------------------

        def _start_analysis(self) -> None:
            """Validate inputs and start analysis in a background thread."""
            if self.analysis_running:
                return

            if not self.file_path:
                messagebox.showwarning(
                    "No Dataset",
                    "Please browse or drag and drop a dataset first.",
                )
                return

            if not self.output_path:
                self._choose_output()
                if not self.output_path:
                    return

            # Capture immutable local values before the worker starts.
            # This prevents later GUI changes from altering the worker's paths.
            input_path = self.file_path
            output_path = self.output_path

            self.analysis_running = True
            self._set_controls_enabled(False)
            self.analyze_button.configure(
                state="disabled",
                text="ANALYZING...",
            )
            self.status_label.configure(
                text="Analyzing dataset. Please wait...",
                fg="#3985d6",
            )
            self.progress_label.configure(text="Processing dataset...")

            worker = threading.Thread(
                target=self._analysis_worker,
                args=(input_path, output_path),
                daemon=False,
            )
            worker.start()

        def _analysis_worker(
            self,
            input_path: str,
            output_path: str,
        ) -> None:
            """
            Run file loading and analysis outside the GUI thread.

            Tkinter widgets are only updated through root.after(), which
            schedules callbacks on the main GUI event loop.
            """
            try:
                dataframe = load_dataset(input_path)

                if dataframe.empty:
                    raise ValueError("The dataset is empty.")

                report = analyze_dataset(dataframe)
                report_path = generate_html_report(
                    dataframe,
                    report,
                    input_path,
                    output_path,
                )

                self.root.after(
                    0,
                    lambda saved_path=str(report_path): self._analysis_success(
                        saved_path
                    ),
                )

            except Exception as error:
                error_message = str(error)
                self.root.after(
                    0,
                    lambda message=error_message: self._analysis_error(message),
                )

        def _analysis_success(self, report_path: str) -> None:
            """Update the GUI after successful report generation."""
            self.analysis_running = False
            self._set_controls_enabled(True)
            self.analyze_button.configure(
                state="normal",
                text="ANALYZE DATASET",
            )
            self.status_label.configure(
                text="Analysis completed successfully!",
                fg="#198754",
            )
            self.progress_label.configure(
                text="Your HTML report is ready."
            )

            messagebox.showinfo(
                "Analysis Completed",
                f"Report generated successfully!\n\nLocation:\n{report_path}",
            )
            webbrowser.open(Path(report_path).as_uri())

        def _analysis_error(self, error_message: str) -> None:
            """Update the GUI and show an error after failed analysis."""
            self.analysis_running = False
            self._set_controls_enabled(True)
            self.analyze_button.configure(
                state="normal",
                text="ANALYZE DATASET",
            )
            self.status_label.configure(
                text="Analysis failed.",
                fg="red",
            )
            self.progress_label.configure(text="")
            messagebox.showerror("Analysis Error", error_message)

        def _set_controls_enabled(self, enabled: bool) -> None:
            """Enable or disable controls that can change analysis inputs."""
            state = "normal" if enabled else "disabled"
            self.browse_button.configure(state=state)
            self.output_button.configure(state=state)

        def _on_close(self) -> None:
            """Prevent closing the GUI while the analysis worker is running."""
            if self.analysis_running:
                messagebox.showwarning(
                    "Analysis In Progress",
                    "Please wait until the current analysis has finished "
                    "before closing the application.",
                )
                return

            self.root.destroy()

    DatasetAnalyzerGUI(root)
    root.mainloop()


# ---------------------------------------------------------------------------
# 8. APPLICATION ENTRY POINT
# ---------------------------------------------------------------------------

def main() -> int:
    """
    Application entry point.

    No dataset argument -> launch GUI.
    Dataset argument    -> run CLI analysis.
    """
    parser = build_argument_parser()
    args = parser.parse_args()

    if args.file:
        return run_cli(args)

    try:
        launch_gui()
        return 0
    except Exception as error:
        print(f"Could not start the graphical interface: {error}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    warnings.filterwarnings("ignore", category=FutureWarning)
    raise SystemExit(main())
