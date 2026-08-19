"""
graph_survey.py
================
Reads an NCC-style survey workbook and produces a single grouped PDF report
of graphs, one per analyzable question, organized by the "Grouping" column
from the "Question Dictionary" tab.

How it works
------------
1. "Sheet1"               -> the raw response data (one column per question).
2. "Question Dictionary"  -> maps each Sheet1 column (in order) to a
                              Question Type and a Grouping.
3. "Analysis Directions"  -> maps each Question Type to the graphing method
                              that should be used for it.

The script matches Sheet1 columns to the Question Dictionary rows by
POSITION (both have one row/column per question, in the same order), then
looks up the graphing method for each Question Type, and finally renders
the graphs into a single PDF, grouped into sections that match the
"Grouping" column.

Every blank/empty cell is treated as "N/A". For each graph, the number of
N/A (non-) responses is printed on the chart, and a full N/A summary table
is included as the second page of the PDF.

Usage
-----
    python graph_survey.py [input.xlsx] [output.pdf]

Both arguments are optional; they default to the filenames below.
"""

# --------------------------------------------------------------------------
# Dependencies
# --------------------------------------------------------------------------

import sys
import textwrap
from pathlib import Path

import numpy as np
import pandas as pd
import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.backends.backend_pdf import PdfPages

# --------------------------------------------------------------------------
# Configuration
# --------------------------------------------------------------------------

#Set working directory?

INPUT_FILE = Path(sys.argv[1]) if len(sys.argv) > 1 else Path("NCC_Pastoral_Search_Survey__Example_.xlsx")
OUTPUT_FILE = Path(sys.argv[2]) if len(sys.argv) > 2 else Path("NCC_Survey_Report.pdf")

DATA_SHEET = "Sheet1"
DICTIONARY_SHEET = "Question Dictionary"
DIRECTIONS_SHEET = "Analysis Directions"

# Strings in the raw data that should be treated as blank/N-A, in addition
# to actual empty cells / NaN.
BLANK_TOKENS = {"", "n/a", "na", "none", "null", "-"}

BAR_COLOR = "#4C72B0"
NA_COLOR = "#C44E52"
PAGE_SIZE = (8.5, 11)  # US Letter, portrait
CHARTS_PER_PAGE = 4    # 2x2 grid

# Question types that should never be plotted, regardless of what the
# Analysis Directions sheet says (they are administrative/free-text/helper
# columns, not chartable data).
NON_PLOTTED_TYPES = {"ID", "Timestamp", "Open-Ended", "Ignore", "Name", "Email", "Reach Out"}


# --------------------------------------------------------------------------
# Loading & cleaning
# --------------------------------------------------------------------------

def load_workbook_data(path: Path):
    """Load the three tabs needed from the workbook."""
    df = pd.read_excel(path, sheet_name=DATA_SHEET)
    question_dict = pd.read_excel(path, sheet_name=DICTIONARY_SHEET)
    directions = pd.read_excel(path, sheet_name=DIRECTIONS_SHEET)

    if len(df.columns) != len(question_dict):
        raise ValueError(
            f"'{DATA_SHEET}' has {len(df.columns)} columns but "
            f"'{DICTIONARY_SHEET}' has {len(question_dict)} rows. "
            "They must line up 1-to-1 (same order) for this script to work."
        )

    question_dict = question_dict.reset_index(drop=True)
    analysis_map = dict(zip(directions["Question Type"], directions["Analysis"]))
    return df, question_dict, analysis_map


def is_blank(value) -> bool:
    """True for NaN, empty strings, whitespace, and common N/A spellings."""
    if pd.isna(value):
        return True
    if isinstance(value, str) and value.strip().lower() in BLANK_TOKENS:
        return True
    return False


def clean_series(series: pd.Series) -> pd.Series:
    """Return a copy of the series with all blank-like values set to NaN."""
    return series.apply(lambda v: np.nan if is_blank(v) else v)


def wrap_title(text: str, width: int = 42) -> str:
    return "\n".join(textwrap.wrap(str(text), width=width))


# --------------------------------------------------------------------------
# Build the list of questions to analyze
# --------------------------------------------------------------------------

def build_question_plan(df: pd.DataFrame, question_dict: pd.DataFrame):
    """
    Walk Sheet1's columns (in order) alongside the Question Dictionary rows
    and build a list of dicts describing what -- if anything -- to plot for
    each column.
    """
    questions = []
    for i, col_name in enumerate(df.columns):
        questions.append(
            {
                "position": i,
                "column": col_name,
                "qtype": question_dict.loc[i, "Question Type"],
                "grouping": question_dict.loc[i, "Grouping"],
            }
        )

    # "Top 5 (Other)" columns hold free-text replacements for an "Other"
    # entry chosen inside the preceding "Top 5" ranked-choice column. Link
    # each "Top 5" question to its paired "Other" column (assumed to be the
    # very next column, which matches this workbook's layout).
    for i, q in enumerate(questions):
        if q["qtype"] == "Top 5":
            nxt = questions[i + 1] if i + 1 < len(questions) else None
            q["other_column"] = nxt["column"] if nxt and nxt["qtype"] == "Top 5 (Other)" else None

    return questions


def should_plot(qtype: str, analysis_map: dict) -> bool:
    if qtype in NON_PLOTTED_TYPES:
        return False
    if qtype == "Top 5 (Other)":
        return False  # only used as a helper for the paired "Top 5" column
    analysis = str(analysis_map.get(qtype, ""))
    if analysis.strip().lower().startswith("don't analyze"):
        return False
    if analysis.strip().lower() == "ignore":
        return False
    return True


# --------------------------------------------------------------------------
# Per-question-type plotting functions
# Each returns (na_count, total_count) so it can be logged in the summary.
# --------------------------------------------------------------------------

def plot_scale(ax, df, question):
    """1-5 Likert-style rating -> histogram over ranks 1-5."""
    series = clean_series(df[question["column"]])
    valid = pd.to_numeric(series, errors="coerce").dropna()
    counts = valid.value_counts().reindex([1, 2, 3, 4, 5], fill_value=0).sort_index()

    ax.bar(counts.index.astype(str), counts.values, color=BAR_COLOR)
    ax.set_xlabel("Rating (1-5)")
    ax.set_ylabel("Responses")
    _finish_axis(ax, question, na_count=series.isna().sum(), total=len(series))
    return series.isna().sum(), len(series)


def plot_boolean_or_categorical(ax, df, question, category_order=None):
    """Single-choice categorical answer (e.g., Multiple Choice, Boolean)."""
    series = clean_series(df[question["column"]])
    valid = series.dropna().astype(str)
    counts = valid.value_counts()
    if category_order:
        counts = counts.reindex([c for c in category_order if c in counts.index],
                                 fill_value=0).combine_first(counts).fillna(0)
        counts = counts.reindex(category_order, fill_value=0)
    else:
        counts = counts.sort_values(ascending=True)

    labels = [wrap_title(c, width=22) for c in counts.index]
    ax.barh(labels, counts.values, color=BAR_COLOR)
    ax.set_xlabel("Responses")
    _finish_axis(ax, question, na_count=series.isna().sum(), total=len(series), rotate=False)
    return series.isna().sum(), len(series)


def plot_multi_select_frequency(ax, df, question, sep=","):
    """Comma-separated multi-select answers (Choose 10 / Choose 3) -> item frequency."""
    series = clean_series(df[question["column"]])
    exploded = (
        series.dropna()
        .astype(str)
        .str.split(sep)
        .explode()
        .str.strip()
    )
    exploded = exploded[exploded != ""]
    counts = exploded.value_counts().sort_values(ascending=True)

    labels = [wrap_title(c, width=26) for c in counts.index]
    ax.barh(labels, counts.values, color=BAR_COLOR)
    ax.set_xlabel("Times selected")
    _finish_axis(ax, question, na_count=series.isna().sum(), total=len(series), rotate=False)
    return series.isna().sum(), len(series)


def plot_top5(ax, df, question, sep=","):
    """
    Ranked-choice column: take each respondent's first 5 (highest-priority)
    items, swapping in free-text "Other" answers where provided, and chart
    how often each item lands in a respondent's top 5.
    """
    series = clean_series(df[question["column"]])
    other_col = question.get("other_column")
    other_series = clean_series(df[other_col]) if other_col else None

    all_top5 = []
    for idx, value in series.items():
        if pd.isna(value):
            continue
        items = [x.strip() for x in str(value).split(sep) if x.strip()]
        top5 = items[:5]
        if other_series is not None and not pd.isna(other_series.get(idx, np.nan)):
            other_text = str(other_series[idx]).strip()
            top5 = [other_text if "other" in x.lower() else x for x in top5]
        all_top5.extend(top5)

    counts = pd.Series(all_top5).value_counts().sort_values(ascending=True)
    labels = [wrap_title(c, width=26) for c in counts.index]
    ax.barh(labels, counts.values, color=BAR_COLOR)
    ax.set_xlabel("Times ranked in top 5")
    _finish_axis(ax, question, na_count=series.isna().sum(), total=len(series), rotate=False)
    return series.isna().sum(), len(series)


def plot_integer(ax, df, question):
    """Whole-number answer -> histogram of counts per value."""
    series = clean_series(df[question["column"]])
    valid = pd.to_numeric(series, errors="coerce").dropna()
    counts = valid.value_counts().sort_index()
    ax.bar([str(int(v)) for v in counts.index], counts.values, color=BAR_COLOR)
    ax.set_xlabel("Value")
    ax.set_ylabel("Responses")
    _finish_axis(ax, question, na_count=series.isna().sum(), total=len(series))
    return series.isna().sum(), len(series)


def plot_zip_code(ax, df, question):
    """
    Analysis Directions calls for a "Greater Boston Map with Frequency
    Shading". A true choropleth map needs external geographic shapefiles
    that aren't available in this environment, so this substitutes a
    frequency bar chart of zip codes -- functionally similar information
    (which areas respondents come from and how many), just not plotted on
    a literal map. Swap this function out for a mapping library (e.g.
    geopandas + a MA zip-code shapefile) if a real map is required.
    """
    series = clean_series(df[question["column"]])
    valid = series.dropna().apply(lambda v: str(int(v)) if isinstance(v, float) else str(v))
    counts = valid.value_counts().sort_values(ascending=True)
    ax.barh(counts.index, counts.values, color=BAR_COLOR)
    ax.set_xlabel("Respondents")
    ax.set_ylabel("Zip code")
    _finish_axis(ax, question, na_count=series.isna().sum(), total=len(series), rotate=False,
                 note="(bar chart substitute -- no geographic map data available)")
    return series.isna().sum(), len(series)


def _finish_axis(ax, question, na_count, total, rotate=True, note=None):
    title = wrap_title(question["column"], width=46)
    ax.set_title(title, fontsize=8.5)
    if rotate:
        ax.tick_params(axis="x", labelsize=7)
    ax.tick_params(axis="y", labelsize=7)
    subtitle = f"N/A: {na_count} of {total} respondents"
    if note:
        subtitle += f"\n{note}"
    ax.text(
        0.5, -0.30, subtitle, transform=ax.transAxes,
        ha="center", va="top", fontsize=7, color=NA_COLOR,
    )


PLOTTERS = {
    "Scale": plot_scale,
    "Multiple Choice": plot_boolean_or_categorical,
    "Boolean": lambda ax, df, q: plot_boolean_or_categorical(ax, df, q, category_order=["Yes", "No"]),
    "Choose 10": plot_multi_select_frequency,
    "Choose 3": plot_multi_select_frequency,
    "Top 5": plot_top5,
    "Integer": plot_integer,
    "Zip Code": plot_zip_code,
}


# --------------------------------------------------------------------------
# PDF assembly
# --------------------------------------------------------------------------

def add_title_page(pdf, title, subtitle=None):
    fig = plt.figure(figsize=PAGE_SIZE)
    fig.text(0.5, 0.55, title, ha="center", va="center", fontsize=22, weight="bold")
    if subtitle:
        fig.text(0.5, 0.47, subtitle, ha="center", va="center", fontsize=12, color="#555555")
    pdf.savefig(fig)
    plt.close(fig)


def add_section_divider(pdf, group_name):
    fig = plt.figure(figsize=PAGE_SIZE)
    fig.text(0.5, 0.5, group_name, ha="center", va="center", fontsize=20, weight="bold",
              wrap=True)
    pdf.savefig(fig)
    plt.close(fig)


def add_na_summary_page(pdf, summary_rows):
    """summary_rows: list of (grouping, column, qtype, na_count, total)."""
    rows_per_page = 30
    for start in range(0, len(summary_rows), rows_per_page):
        chunk = summary_rows[start:start + rows_per_page]
        fig, ax = plt.subplots(figsize=PAGE_SIZE)
        ax.axis("off")
        ax.set_title("N/A (Blank Response) Summary", fontsize=14, weight="bold", pad=20)

        table_data = [
            [g, wrap_title(c, 55), t, f"{n} of {tot}"] for g, c, t, n, tot in chunk
        ]
        table = ax.table(
            cellText=table_data,
            colLabels=["Grouping", "Question", "Type", "N/A"],
            loc="center",
            cellLoc="left",
            colWidths=[0.18, 0.5, 0.14, 0.12],
        )
        table.auto_set_font_size(False)
        table.set_fontsize(6.5)
        table.scale(1, 1.4)
        pdf.savefig(fig)
        plt.close(fig)


def render_report(df, questions, analysis_map, output_path: Path):
    na_summary = []

    # Preserve the order groupings first appear in the Question Dictionary.
    ordered_groups = []
    for q in questions:
        g = q["grouping"]
        if pd.notna(g) and g not in ordered_groups:
            ordered_groups.append(g)

    with PdfPages(output_path) as pdf:
        add_title_page(
            pdf,
            "NCC Pastoral Search Survey",
            f"Response Analysis  \N{BULLET} {len(df)} respondents",
        )

        # Build the full N/A summary first (also plots later, so this pass
        # only computes counts -- cheap, since it's just isna checks).
        for q in questions:
            if not should_plot(q["qtype"], analysis_map):
                continue
            series = clean_series(df[q["column"]])
            na_summary.append((q["grouping"], q["column"], q["qtype"], series.isna().sum(), len(series)))

        add_na_summary_page(pdf, na_summary)

        for group in ordered_groups:
            group_questions = [
                q for q in questions
                if q["grouping"] == group and should_plot(q["qtype"], analysis_map)
            ]
            if not group_questions:
                continue

            add_section_divider(pdf, group)

            for start in range(0, len(group_questions), CHARTS_PER_PAGE):
                chunk = group_questions[start:start + CHARTS_PER_PAGE]
                fig, axes = plt.subplots(2, 2, figsize=PAGE_SIZE)
                axes = axes.flatten()

                for ax, q in zip(axes, chunk):
                    plotter = PLOTTERS.get(q["qtype"])
                    if plotter is None:
                        ax.axis("off")
                        ax.text(0.5, 0.5, f"(No plotting rule for type '{q['qtype']}')",
                                 ha="center", va="center", fontsize=8)
                        continue
                    plotter(ax, df, q)

                # Hide any unused subplot slots on the last, partially-filled page.
                for ax in axes[len(chunk):]:
                    ax.axis("off")

                fig.suptitle(group, fontsize=11, weight="bold")
                fig.tight_layout(rect=[0, 0.02, 1, 0.95])
                pdf.savefig(fig)
                plt.close(fig)

    return na_summary


# --------------------------------------------------------------------------
# Main
# --------------------------------------------------------------------------

def main():
    df, question_dict, analysis_map = load_workbook_data(INPUT_FILE)
    questions = build_question_plan(df, question_dict)
    na_summary = render_report(df, questions, analysis_map, OUTPUT_FILE)

    total_na = sum(row[3] for row in na_summary)
    print(f"Wrote {OUTPUT_FILE} with {len(na_summary)} charted questions "
          f"across {len(df)} respondents ({total_na} total N/A cells found).")


if __name__ == "__main__":
    main()
