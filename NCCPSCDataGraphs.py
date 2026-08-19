"""
NCCPSCDataGraphs.py
=====================

Reads an EXCEL survey response form and produces a single PDF report
displaying graphs and text summaries of each question indicated for analysis, organized by the "Grouping" column
from the "Question Dictionary" tab.
----------------------------------------------------------------------------------------------------------------

Input File Format
-----------------
The EXCEL file requires the following:
1. "Sheet1"               -> The raw response data (one column per question, first row is question header).
2. "Question Dictionary"  -> Maps each Sheet1 Column (in order) to a Question Type, Grouping, and Scale Label (if applicable).
                             Must be defined for each column in order for analysis to be performed.

                            Column	Question Type	Grouping	Scale Label
                            A	    ID	            None	    N/A
                            B	    ID	            None	    N/A
                            C	    Timestamp	    None	    N/A
                            D	    Scale	        Who We Are	1-Strongly Disagree | 3-Neutral | 5-Strongly Agree
                            E	    Scale	        Who We Are	1-Strongly Disagree | 3-Neutral | 5-Strongly Agree
                            F	    Scale	        Who We Are	1-Strongly Disagree | 3-Neutral | 5-Strongly Agree
                            ...

3. "Analysis Directions"  -> Maps each Question Type to the graphing method that should be used.
                             This dictionary must be included as below - script doesn't support additional analysis types.

                            Question Type	Analysis
                            ID	            Don't analyze
                            Timestamp	    Don't analyze
                            Scale	        Histogram of 1-5 Ranks
                            Open-Ended	    Don't analyze
                            Multiple        Choice	Response Frequency Histogram
                            Top 5	        Response Frequency Histogram of Top 5 in List
                            Top 5 (Other)	If Other Selected in Top 5, replace Other Text with this.
                            Choose 10	    Response Frequency Histogram
                            Ignore	        Ignore
                            Choose 3	    Response Frequency Histogram
                            Boolean	        Histogram
                            Zip Code	    Greater Boston Map with Frequency Shading
                            Integer	        Histogram
                            Name	        Don't analyze
                            Email	        Don't analyze
                            Reach Out	    Don't analyze

API Key Requirement
-------------------
User must generate a free-tier API key from Google Gemini (https://aistudio.google.com/api-keys) and copy 
the key in a .env file.

1) To create an API key, a Project must first be created in AI Studio, and then an API key can be generated within that project.
2) A file simply called ".env" and containing the following text should then be created in the same directory as this script:
   "GOOGLE_API_KEY=your_api_key_here"
3) Replace "your_api_key_here" with the actual key.

Summary
-------
The script matches Sheet1 columns to the Question Dictionary rows by
position (both have one column/row per question, in the precise order), then
looks up the graphing method for each Question Type, and finally renders
the graphs into a single PDF, grouped into sections that match the
"Grouping" column. Question Types that are marked "Don't analyze" are not plotted.

Every blank/empty cell is treated as "N/A". For each graph, the number of
N/A (non-) responses is printed next to the question text.

Chart pages are landscape, with up to 7 questions per page: the question
text sits in a column on the left, and a small, wide chart sits to its
right. Multi-category charts (multi-select, Top 5, zip code) have a modifiable 
plotting cap of response options so each row stays compact -- this is noted 
on the chart's axis label when it happens.

Usage
-----
    NCCPSCDataGraphs.py [input.xlsx] [output.pdf]

Both arguments are optional. If you omit either one (or both), an
interactive file-picker window will pop up so you can browse for the input
workbook and/or choose where to save the output PDF -- no need to type
paths on the command line. (Requires a desktop environment; if no display
is available, the script falls back to a plain text prompt.)
"""

# --------------------------------------------------------------------------
# Library Import
# --------------------------------------------------------------------------

#Install Requirements
import subprocess
import sys

from cycler import V

def install_requirements():
    try:
        print("Checking and installing project dependencies...")
        subprocess.check_call([sys.executable, "-m", "pip", "install", "-r", "requirements.txt"])
        print("🎉 All dependencies successfully verified!")
    except subprocess.CalledProcessError as e:
        print(f"❌ Installation failed with error: {e}")
        sys.exit(1)

#Import Packages
import os
import re
import textwrap
from collections import Counter
from pathlib import Path
from typing import Optional
from dotenv import load_dotenv
load_dotenv()  #Imports API key for Google Gemini

import numpy as np
import pandas as pd
import matplotlib
import circlify
import time
import random
import geopandas as gpd
from shapely.geometry import box

try:
    from google import genai  #Optional -- only needed for the AI Open-Ended summaries
except ImportError:
    genai = None

matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.backends.backend_pdf import PdfPages

# --------------------------------------------------------------------------
# Configuration
# --------------------------------------------------------------------------

#Input and Output Files
DEFAULT_INPUT_NAME = "NCC_Pastoral_Search_Survey__Example_.xlsx"
DEFAULT_OUTPUT_NAME = "NCC_Survey_Report.pdf"

#Input File Sheet Names
DATA_SHEET = "Sheet1"
DICTIONARY_SHEET = "Question Dictionary"
DIRECTIONS_SHEET = "Analysis Directions"

#Data Reading Parameters
BLANK_TOKENS = {"", "n/a", "na", "none", "null", "-"}  #Strings in the raw data that should be treated as blank/N-A, in addition to actual empty cells / NaN.
NON_PLOTTED_TYPES = {"ID", "Timestamp", "Ignore", "Name", "Email", "Reach Out"}  #Question types that should never be plotted.

#Plotting Parameters
BAR_COLOR = 'skyblue'
NA_COLOR = "#C44E52"
PAGE_SIZE = (8.5, 11)           #US Letter, portrait (Title/Divider/Summary pages)
CHART_PAGE_SIZE = (11, 8.5)     #US Letter, landscape (Chart pages)
QUESTIONS_PER_PAGE = 7
TEXT_COL_WIDTH = 0.6            #Fraction of page width given to the question text column
MAX_CATEGORIES_COMPACT = 30     #Cap on bars shown for multi-category charts

#Pie Chart Parameters
PIE_CHART_GROUPING = "You and Your Involvement in Our Church" #Overrules plotting dictionary to force usage of pie chart for all questions in this grouping.
PIE_MAX_SLICES = 12

#Word Cloud Parameters and Excluded Words
WORD_CLOUD_TOP_N = 20

_ARTICLES = {"a", "an", "the","th"}
_PREPOSITIONS = {
    "about", "at", "by", "during", "except", "for", "from", "in",
    "into", "like", "of", "off", "on", "onto", "out",
    "regarding", "through", "to",
    "until", "unto","with","without","like","as",
}
_CONJUNCTIONS = {"and", "but", "for", "nor", "or", "so", "yet"}
_PRONOUNS = {
    "i", "me", "my", "mine", "myself","i'm",
    "you", "your", "yours", "yourself","you're", "you've", "you'll", "you'd",
    "he", "him", "his", "himself",
    "she", "her", "hers", "herself",
    "it", "its", "itself",
    "we", "us", "our", "ours", "ourselves","we're","we've","we'll","we'd",
    "they", "them", "their", "theirs", "themselves",
    "who","whom","whose","which","that","this",
    "what","where","there","any"
}
_AUXILIARYVERBS = {
    "am", "is", "isn't", "are", "aren't",
    "was", "wasn't", "were", "weren't", "be", 
    "has", "hasn't", "have", "haven't", "had", "hadn't",
    "do", "don't", "does", "doesn't", "did", "didn't", "done", 
 }
_ADVERBS = {"also", "really", "very", "when"}
STOPWORDS = _ARTICLES | _PREPOSITIONS | _CONJUNCTIONS | _PRONOUNS | _AUXILIARYVERBS | _ADVERBS

#Google Gemini AI Summary Settings
#Free-tier model - see https://ai.google.dev/gemini-api/docs/models for current options.
AI_SUMMARIES_ENABLED = True
_gemini_client = None
_summary_cache = {}                          #Potentially change usage here to allow persistent storage of summaries across runs.***
AI_SUMMARY_MODEL = "gemini-3.5-flash-lite"  #Run lite model for testing or if 3.6-flash is out of requests.
#AI_SUMMARY_MODEL = "gemini-3.6-flash"       #Run 3.6-flash once per day as official model for report.
AI_SUMMARY_MAX_RESPONSES = 200
if AI_SUMMARY_MODEL == "gemini-3.6-flash":   
    MAX_RETRIES=5                            #Max number of re-requests of individual prompt to Gemini API.
    MAX_CALL_ATTEMPTS=20                         #Max number of total Gemini API calls per script run.
else:
    MAX_RETRIES=10 
    MAX_CALL_ATTEMPTS=500

#Zip Code Map Settings
#Census TIGER/Line ZCTA5 national boundary shapefile (read directly as a zipped shapefile over HTTP via GDAL's /vsizip+curl support).
MA_ZCTA_SHAPEFILE_URL = "https://www2.census.gov/geo/tiger/TIGER2023/ZCTA520/tl_2023_us_zcta520.zip"
EASTERN_MA_BBOX = (-72, 41.8, -70.5, 42.9)  #(Greater Boston, North Shore, South Shore, MetroWest): (min_lon, min_lat, max_lon, max_lat)
_zcta_geo_cache = None

#Individual Responses Appendix Parameters
RESPONSE_COLUMNS = 3                #Columns of responses per page.
RESPONSE_WRAP_WIDTH = 55            #Characters per line within a column.
RESPONSE_FONT_SIZE = 8
RESPONSE_LINE_HEIGHT_IN = 0.115     #Approx rendered line height at RESPONSE_FONT_SIZE (linespacing 1.25).
RESPONSE_GAP_IN = 0.70              #Vertical gap after each response.
RESPONSE_HEADER_FRAC = 0.08         #Fraction of page height reserved for the question header.
RESPONSE_BOTTOM_MARGIN_FRAC = 0.2   #Fraction of page bottom reserved for whitespace.
RESPONSE_SIDE_MARGIN_FRAC = 0.02    #Fraction of page edge reserved for whitespace.
RESPONSE_COLUMN_GUTTER_FRAC = 0

# --------------------------------------------------------------------------
# Loading & Cleaning
# --------------------------------------------------------------------------

def load_workbook_data(path: Path):
    """Load the three tabs needed from the workbook."""
    df = pd.read_excel(path, sheet_name=DATA_SHEET, dtype={'4) In what zip code do you reside?': str}) #Force Zip Code entry to string - defaults to integer otherwise.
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


# --------------------------------------------------------------------------
# Build List of Questions to Analyze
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
                "scale_label": question_dict.loc[i, "Scale Label"],
            }
        )

    #"Top 5 (Other)" columns hold free-text replacements for an "Other"
    #entry chosen inside the preceding "Top 5" ranked-choice column. Link
    #each "Top 5" question to its paired "Other" column (assumed to be the
    #very next column, which matches this workbook's layout).
    for i, q in enumerate(questions):
        if q["qtype"] == "Top 5":
            nxt = questions[i + 1] if i + 1 < len(questions) else None
            q["other_column"] = nxt["column"] if nxt and nxt["qtype"] == "Top 5 (Other)" else None

    return questions


def should_plot(qtype: str, analysis_map: dict) -> bool:
    if qtype == "Open-Ended":
        return True
    if qtype in NON_PLOTTED_TYPES:
        return False
    if qtype == "Top 5 (Other)":
        return False
    analysis = str(analysis_map.get(qtype, ""))
    if analysis.strip().lower().startswith("don't analyze"):
        return False
    if analysis.strip().lower() == "ignore":
        return False
    return True


# --------------------------------------------------------------------------
# Question-specific Plotting Functions
# --------------------------------------------------------------------------

#Graph Formatting & Helper Functions
#-----------------------------------

def _cap_categories(counts: pd.Series, max_categories: int):
    """
    Retain the top entries by count for plot compression (limit defined by `max_categories`);
    return (counts, truncated?).
    """
    if len(counts) <= max_categories:
        return counts, False
    top = counts.sort_values(ascending=False).head(max_categories)
    return top.sort_values(ascending=True), True


def wrap_title(text: str, width: int = 80) -> str:
    return "\n".join(textwrap.wrap(str(text), width=width))


def _style_compact_axis(ax, rotate=True):
    """Shared small-font tick styling for the compact, row-sized charts."""
    if rotate:
        ax.tick_params(axis="x", labelsize=5.5)
    ax.tick_params(axis="y", labelsize=5.5)
    for spine in ("top", "right"):
        ax.spines[spine].set_visible(False)


def _load_eastern_ma_zctas():
    """
    Download (once per run) the national ZCTA5 shapefile, keep only
    Massachusetts zip codes (prefixes 01x/02x), then clip to
    EASTERN_MA_BBOX. Cached after the first call.
    """
    global _zcta_geo_cache
    if _zcta_geo_cache is not None:
        return _zcta_geo_cache

    zctas = gpd.read_file(f"zip+{MA_ZCTA_SHAPEFILE_URL}")
    zcta_col = "ZCTA5CE20" if "ZCTA5CE20" in zctas.columns else "ZCTA5CE10"
    zctas = zctas.rename(columns={zcta_col: "zip"})[["zip", "geometry"]]
    zctas["zip"] = zctas["zip"].astype(str)
    zctas = zctas[zctas["zip"].str.startswith(("01", "02"))]
    zctas = zctas.clip(gpd.GeoSeries([box(*EASTERN_MA_BBOX)], crs=zctas.crs))

    _zcta_geo_cache = zctas
    return zctas


def _tokenize(text: str):
    """Lowercase word tokens (letters and apostrophes only)."""
    return re.findall(r"[a-z']+", text.lower())


def _get_gemini_client():
    """
    Lazily construct (and cache) the Gemini client. Returns None if the
    SDK isn't installed, or if construction fails for any reason (e.g. no
    API key set -- unlike some SDKs, genai.Client() raises immediately in
    that case rather than waiting until the first request).
    """
    global _gemini_client
    if genai is None:
        return None
    if _gemini_client is None:
        try:
            _gemini_client = genai.Client()
        except Exception:
            return None
    return _gemini_client


#Plotting Functions
#------------------

def plot_scale(ax, df, question, **_):
    """Plots histogram for 1-5 ranked responses. (Scale)"""
    #Prep Data
    series = clean_series(df[question["column"]])
    valid = pd.to_numeric(series, errors="coerce").dropna()
    avg = np.mean(valid)

    #Format Axis & Plot
    ax.hist(valid, bins=[1,2,3,4,5,6], align='left', color=BAR_COLOR, edgecolor='black')
    ax.set_xlabel(f"{question['scale_label']}", fontsize=5.5)
    ax.set_ylabel("Responses", fontsize=5.5)
    ax.axvline(x=avg, color='red', linestyle='--', linewidth=1)

    transform = ax.get_xaxis_transform()

    ax.text(x=avg, 
        y=1.2,
        s=f'Avg: {avg:.1f}',
        transform=transform,
        fontsize=7,
        color='red',
        va='top',
        ha='center')

    _style_compact_axis(ax)


def plot_boolean_or_categorical(ax, df, question, category_order=None, max_categories=MAX_CATEGORIES_COMPACT):
    """Plot horizontal bar chart for boolean or categorical responses. (Multiple Choice, Boolean)"""
    #Prep Data
    series = clean_series(df[question["column"]])
    valid = series.dropna().astype(str)
    counts = valid.value_counts()
    if category_order:
        counts = counts.reindex(category_order, fill_value=0)
        truncated = False
    else:
        counts, truncated = _cap_categories(counts, max_categories)

    #Format Axis & Plot
    labels = [wrap_title(c, width=20) for c in counts.index]
    ax.barh(labels, counts.values, color=BAR_COLOR, edgecolor='black')
    xlabel = "Responses" if not truncated else f"Responses (top {max_categories} shown)"
    ax.set_xlabel(xlabel, fontsize=6.5)
    _style_compact_axis(ax, rotate=False)


def plot_multi_select_frequency(ax, df, question, sep=",", max_categories=MAX_CATEGORIES_COMPACT):
    """Plot horizontal bar chart for multi-select responses. (Choose 10, Choose 3)"""
    #Prep Data
    series = clean_series(df[question["column"]])
    exploded = (
        series.dropna()
        .astype(str)
        .str.split(sep)
        .explode()
        .str.strip()
    )
    exploded = exploded[exploded != ""]
    counts = exploded.value_counts()
    counts, truncated = _cap_categories(counts, max_categories)

    #Format Axis & Plot
    labels = [wrap_title(c, width=30) for c in counts.index]
    ax.barh(labels, counts.values, color=BAR_COLOR, edgecolor='black')
    xlabel = "Times selected" if not truncated else f"Times selected (top {max_categories} shown)"
    ax.set_xlabel(xlabel, fontsize=6.5)
    _style_compact_axis(ax, rotate=False)


def plot_top5(ax, df, question, sep=",", max_categories=MAX_CATEGORIES_COMPACT):
    """
    Plot horizontal bar chart for ranked-choice responses. (Top 5)
    
    (Takes each respondent's top 5 ranking items,
    swapping in free-text "Other" responses,
    and charts how often each item lands in a respondent's top 5.)
    """
    #Prep Data
    series = clean_series(df[question["column"]])
    other_col = question.get("other_column")
    other_series = clean_series(df[other_col]) if other_col else None

    all_top5 = []
    for idx, value in series.items():
        if pd.isna(value):
            continue
        items = [x.strip() for x in str(value).split(sep) if x.strip()]
        top5 = items[:5] #Hardcoded top 5 selector to ignore items beyond top 5 in list.
        if other_series is not None and not pd.isna(other_series.get(idx, np.nan)):
            other_text = str(other_series[idx]).strip()
            top5 = [other_text if "other" in x.lower() else x for x in top5]
        all_top5.extend(top5)

    counts = pd.Series(all_top5).value_counts()
    counts, truncated = _cap_categories(counts, max_categories)

    #Format Axis & Plot
    labels = [wrap_title(c, width=30) for c in counts.index]
    ax.barh(labels, counts.values, color=BAR_COLOR, edgecolor='black')
    xlabel = "Times ranked in top 5" if not truncated else f"Times ranked in top 5 (top {max_categories} shown)"
    ax.set_xlabel(xlabel, fontsize=6.5)
    _style_compact_axis(ax, rotate=False)


def plot_integer(ax, df, question, **_):
    """Plots horizontal bar chart to indicate frequency of integer value. (Integer)"""
    #Prep Data
    series = clean_series(df[question["column"]])
    valid = pd.to_numeric(series, errors="coerce").dropna()
    counts = valid.value_counts().sort_index()

    #Format Axis & Plot
    ax.bar([str(int(v)) for v in counts.index], counts.values, color=BAR_COLOR, edgecolor='black')
    ax.set_xlabel("Value", fontsize=6.5)
    ax.set_ylabel("Responses", fontsize=6.5)
    _style_compact_axis(ax)


def plot_zip_code(ax, df, question, **_):
    """
    Plots choropleth map of respondent zip codes across Eastern Massachusetts. (Zip Code)

    (Built with GeoPandas + Census TIGER/Line ZCTA5 boundaries. Zip codes on
    the map with zero respondents are drawn white with a black outline;
    zip codes with at least one respondent are shaded by frequency and outlined yellow.)
    """
    #Prep Data
    series = clean_series(df[question["column"]])
    valid = series.dropna().apply(lambda v: str(int(v)) if isinstance(v, float) else str(v))
    counts = valid.value_counts()

    #Call Map
    try:
        zctas = _load_eastern_ma_zctas()
    except Exception as exc:
        ax.axis("off")
        ax.text(0.5, 0.5, f"(Map unavailable: {exc})", ha="center", va="center",
                 fontsize=6, wrap=True, transform=ax.transAxes)
        return

    #Define NCC Location for Map Marker
    NCC_loc = {'Location': "NCC", 'lat': 42.35455436035916, 'lon': -71.18159539413475}
    NCC_loc_df = pd.DataFrame([NCC_loc])
    NCC_loc_gdf = gpd.GeoDataFrame(NCC_loc_df, geometry=gpd.points_from_xy(NCC_loc_df.lon, NCC_loc_df.lat), crs="EPSG:4326")
    NCC_loc_gdf = NCC_loc_gdf.to_crs(zctas.crs)

    #Join Data on Map GDF
    merged = zctas.merge(counts.rename("count"), how="left", left_on="zip", right_index=True)
    merged["count"] = merged["count"].fillna(0)

    unrepresented = merged[merged["count"] == 0]
    represented = merged[merged["count"] > 0]

    #Format Axis & Plot
    unrepresented.plot(ax=ax, color="white", edgecolor="black", linewidth=0.5)
    if not represented.empty:
        represented.plot(ax=ax, column="count", legend=True, cmap="Blues", edgecolor="yellow",
                          linewidth=0.4, vmin=0, vmax=max(represented["count"].max(), 1),
                          legend_kwds={'label': 'Count', 'orientation': 'vertical'})

    NCC_loc_gdf.plot(ax=ax, color='red', marker='*', markersize=10)

    ax.set_xticks([])
    ax.set_yticks([])
    for spine in ax.spines.values():
        spine.set_visible(False)
    ax.set_aspect("equal")


def plot_pie(ax, df, question, category_order=None, max_categories=PIE_MAX_SLICES):
    """
    Plot data as categorical counts in a pie chart. 
    
    (Not defined in PLOTTING dictionary and overrules dictionary.
    Called for every question in the PIE_CHART_GROUPING grouping, 
    regardless of its underlying Question Type).
    """
    #Prep Data
    series = clean_series(df[question["column"]])
    valid = series.dropna().apply(
        lambda v: str(int(v)) if isinstance(v, float) and float(v).is_integer() else str(v)
    )
    counts = valid.value_counts()

    if category_order:
        counts = counts.reindex(category_order, fill_value=0)
        truncated = False
    else:
        counts, truncated = _cap_categories(counts, max_categories)
        counts = counts.sort_values(ascending=False)

    if counts.sum() == 0:
        ax.axis("off")
        ax.text(0.5, 0.5, "No responses", ha="center", va="center", fontsize=7,
                 transform=ax.transAxes)
        return

    #Format Axis & Plot
    labels = [wrap_title(c, width=18) for c in counts.index]
    colors = plt.cm.Pastel1(np.linspace(0, 1, max(len(counts), 3)))
    _, _, autotexts = ax.pie(
        counts.values,
        labels=labels,
        autopct=lambda pct: f"{pct:.0f}%" if pct > 0 else "",
        colors=colors,
        textprops={"fontsize": 6},
        wedgeprops={"edgecolor": "white", "linewidth": 0.5},
    )
    for t in autotexts:
        t.set_fontsize(5.5)
    if truncated:
        ax.set_xlabel(f"(top {max_categories} shown)", fontsize=6)
    ax.set_aspect("equal")


def plot_open_ended_wordcloud(ax, df, question, top_n=WORD_CLOUD_TOP_N):
    """
    Plots circle-packing chart via `circlify` to represent usage frequency of words 
    in Open-Ended questions; stopwords are excluded. (Open-Ended)
    """
    #Prep Data
    series = clean_series(df[question["column"]])
    all_text = " ".join(series.dropna().astype(str))
    words = [
        w for w in _tokenize(all_text)
        if w not in STOPWORDS and len(w) > 1
    ]

    if not words:
        ax.text(0.5, 0.5, "No responses", ha="center", va="center", fontsize=7,
                 transform=ax.transAxes)
        return

    top_words = Counter(words).most_common(top_n)  # most frequent first
    circle_data = [{"id": word, "datum": count} for word, count in top_words]

    #Format Axis & Plot
    ax.axis("off")
    ax.set_aspect("equal")
    ax.set_xlim(-1.05, 1.05)
    ax.set_ylim(-1.05, 1.05)

    circles = circlify.circlify(
        circle_data, show_enclosure=False,
        target_enclosure=circlify.Circle(x=0, y=0, r=1),
    )

    colors = plt.cm.Wistia(np.linspace(0, 1, max(len(circles), 3)))
    for circle, color in zip(circles, colors):
        label = circle.ex["id"]
        x, y, r = circle.x, circle.y, circle.r
        ax.add_patch(plt.Circle((x, y), r, color=color, ec="white", linewidth=0.5))
        fontsize = max(4, min(7, r * 45))
        ax.text(x, y, label, ha="center", va="center", fontsize=fontsize)


def summarize_open_ended(question_text: str, responses: list, max_retries=MAX_RETRIES) -> str:
    """Returns Gemini AI summary of the responses to an Open-Ended question. (Open-Ended)"""
    #Global Variables
    global MAX_RETRIES
    global MAX_CALL_ATTEMPTS
    
    #Function Logical Gates
    if not AI_SUMMARIES_ENABLED:
        return "(AI summaries are turned off -- set AI_SUMMARIES_ENABLED = True to enable.)"
    if not responses:
        return "No responses to summarize."
    if MAX_CALL_ATTEMPTS <= 0:
        summary = f"(Maximum number of API calls reached. Switch APIs or try calling again tomorrow.)"
        return summary
    if question_text in _summary_cache:
        return _summary_cache[question_text]

    #Gate Response Rate to Avoid Exceeding Free-tier Limits
    if AI_SUMMARY_MODEL == "gemini-3.6-flash":
        time.sleep(15)
    else:
        time.sleep(4.5)

    #Check for Gemini API Key and SDK
    if genai is None:
        return "(AI summary unavailable -- run `pip install -U google-genai` to enable this feature.)"
    if not (os.environ.get("GEMINI_API_KEY") or os.environ.get("GOOGLE_API_KEY")):
        return "(AI summary unavailable -- set the GEMINI_API_KEY environment variable. Get a free key at https://aistudio.google.com)"
    
    client = _get_gemini_client()
    if client is None:
        return "(AI summary unavailable -- could not initialize the Gemini client. Check your GEMINI_API_KEY.)"
    
    #Prompt
    sample = responses[:AI_SUMMARY_MAX_RESPONSES]
    bulleted = "\n".join(f"- {r}" for r in sample)
    prompt = (
        f'Survey question: "{question_text}"\n\n'
        f"Responses ({len(sample)} of {len(responses)} total shown):\n{bulleted}\n\n"
        "Write ONE paragraph (about 5 sentences) summarizing these open-ended "
        "survey responses for a church pastoral search committee. Cover: "
        "(1) the most frequent themes or responses, (2) the general "
        "sentiment expressed, and (3) any notable outlier responses that "
        "stand apart from the rest. Plain prose only -- no headers, no "
        "bullet points, no preamble."
    )

    #Generate Gemini Summary
    for attempt in range(max_retries):
        try:
            MAX_CALL_ATTEMPTS -= 1
            response = client.models.generate_content(
                model=AI_SUMMARY_MODEL,
                contents=prompt,
            )
            summary = (response.text or "").strip()
            if not summary:
                summary = "(AI summary came back empty.)"
        except genai.errors.ServerError:
            if attempt == max_retries -1:
                summary = f"(Maximum number of API calls reached. Switch APIs or try calling again tomorrow.)"
                break
            MAX_RETRIES -= 1
            wait = (2 ** attempt) + random.uniform(0, 1)
            time.sleep(wait)
        except Exception as exc:
            summary = f"(AI summary failed: {exc})"
            break

    _summary_cache[question_text] = summary
    return summary


#Plotter Dictionary
#------------------

PLOTTERS = {
    "Scale": plot_scale,
    "Multiple Choice": plot_boolean_or_categorical,
    "Boolean": lambda ax, df, q: plot_boolean_or_categorical(ax, df, q, category_order=["Yes", "No"]),
    "Choose 10": plot_multi_select_frequency,
    "Choose 3": plot_multi_select_frequency,
    "Top 5": plot_top5,
    "Integer": plot_integer,
    "Zip Code": plot_zip_code,
    "Open-Ended": plot_open_ended_wordcloud,
}

#NOTE: Open-Ended is actually dispatched from a dedicated branch in
#draw_question_row() (it needs a second axis for the AI summary text).
#This entry is just a documented fallback in case that branch changes.


# --------------------------------------------------------------------------
# PDF Assembly
# --------------------------------------------------------------------------

#PDF Assembly Helper Function
#----------------------------
def question_row_span(question) -> int:
    if question["qtype"] in ["Choose 10", "Top 5"]:
        return 7
    elif question["qtype"] == "Open-Ended":
        return 4  # chart + AI summary paragraph both need room
    elif question["qtype"] in ["Zip Code","Choose 3"]:
        return 3
    elif question["qtype"] == "Multiple Choice":
        return 2
    elif question.get("grouping") == PIE_CHART_GROUPING and question.get("qtype") != "Zip Code":
        return 2
    else:
        return 1


def _paginate_by_span(items, n_rows, get_span=question_row_span):
    """
    Split `items` into pages so each page's total span (as returned by
    get_span(item)) never exceeds n_rows (QUESTIONS_PER_PAGE), preventing overflow.
    """
    pages = []
    page, page_rows = [], 0
    for item in items:
        span = min(get_span(item), n_rows)
        if page and page_rows + span > n_rows:
            pages.append(page)
            page, page_rows = [], 0
        page.append(item)
        page_rows += span
    if page:
        pages.append(page)
    return pages


#PDF Assembly Functions
#----------------------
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


def draw_question_row(text_ax, chart_ax, df, question, summary_ax=None):
    """Render one question's text (left) and chart (right) into the given axes."""
    text_ax.axis("off")

    series = clean_series(df[question["column"]])
    na_count, total = series.isna().sum(), len(series)

    question_text = wrap_title(question["column"], width=80)
    text_ax.text(
        0.0, 0.8, question_text, transform=text_ax.transAxes,
        ha="left", va="center", fontsize=8.5, linespacing=1.2,
    )

    na_note = f"N/A: {na_count} of {total} respondents"
    text_ax.text(
        0.0, 0.0, na_note, transform=text_ax.transAxes,
        ha="left", va="center", fontsize=6.3, color=NA_COLOR,
    )

    if question["qtype"] == "Open-Ended":
        plot_open_ended_wordcloud(chart_ax, df, question)
        if summary_ax is not None:
            summary_ax.axis("off")
            responses = series.dropna().astype(str).tolist()
            summary_text = summarize_open_ended(question["column"], responses)
            wrapped_summary = "\n".join(textwrap.wrap(summary_text, width=75))
            summary_ax.text(
                0.1, 1.0, wrapped_summary, transform=summary_ax.transAxes,
                ha="left", va="top", fontsize=6.2, linespacing=1.35, style="italic",
                wrap=True,
            )
        return

    if question.get("grouping") == PIE_CHART_GROUPING and question.get("qtype") != "Zip Code":
        if question["qtype"] == "Boolean":
            plot_pie(chart_ax, df, question, category_order=["Yes", "No"])
        else:
            plot_pie(chart_ax, df, question)
        return

    plotter = PLOTTERS.get(question["qtype"])
    if plotter is None:
        chart_ax.axis("off")
        chart_ax.text(0.5, 0.5, f"(No plotting rule for type '{question['qtype']}')",
                       ha="center", va="center", fontsize=7, transform=chart_ax.transAxes)
        return
    plotter(chart_ax, df, question)


def add_chart_page(pdf, df, chunk, group_name):
    """
    Adds chart page with row count up to QUESTIONS_PER_PAGE limit, each with the question
    text in a left-hand column and chart in the right-hand column.
    """
    n_rows = QUESTIONS_PER_PAGE
    fig = plt.figure(figsize=CHART_PAGE_SIZE)
    gs = fig.add_gridspec(
        nrows=n_rows, ncols=2,
        width_ratios=[TEXT_COL_WIDTH, 1 - TEXT_COL_WIDTH],
        left=0.05, right=0.95, top=0.92, bottom=0.10,
        hspace=0.9, wspace=0.18,
    )

    row_cursor = 0
    for q in chunk:
        span = question_row_span(q)
        text_ax = fig.add_subplot(gs[row_cursor:row_cursor + span, 0])

        #Split chart cell for Open-Ended circle-packing chart and AI summary.
        if q["qtype"] == "Open-Ended":
            chart_gs = gs[row_cursor:row_cursor + span, 1].subgridspec(
                2, 1, height_ratios=[3, 2], hspace=0.15,
            )
            chart_ax = fig.add_subplot(chart_gs[0])
            summary_ax = fig.add_subplot(chart_gs[1])
            draw_question_row(text_ax, chart_ax, df, q, summary_ax=summary_ax)
        else:
            chart_ax = fig.add_subplot(gs[row_cursor:row_cursor + span, 1])
            draw_question_row(text_ax, chart_ax, df, q)

        row_cursor += span

    for row in range(row_cursor, n_rows):
        for col in (0, 1):
            ax = fig.add_subplot(gs[row, col])
            ax.axis("off")

    fig.suptitle(group_name, fontsize=12, weight="bold")
    pdf.savefig(fig)
    plt.close(fig)


def render_report(df, questions, analysis_map, output_path: Path):
    na_summary = []

    #Preserve the grouping order in the Question Dictionary.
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

        # Tally N/A counts for the console summary.
        for q in questions:
            if not should_plot(q["qtype"], analysis_map):
                continue
            series = clean_series(df[q["column"]])
            na_summary.append((q["grouping"], q["column"], q["qtype"], series.isna().sum(), len(series)))

        for group in ordered_groups:
            group_questions = [
                q for q in questions
                if q["grouping"] == group and should_plot(q["qtype"], analysis_map)
            ]
            if not group_questions:
                continue

            #Draw Open-Ended charts last within each grouping.
            group_questions.sort(key=lambda q: q["qtype"] == "Open-Ended")

            add_section_divider(pdf, group)

            for chunk in _paginate_by_span(group_questions, QUESTIONS_PER_PAGE):
                add_chart_page(pdf, df, chunk, group)

        add_open_ended_responses_section(pdf, df, questions, analysis_map)

    return na_summary


# --------------------------------------------------------------------------
# Open-Ended Response Appendix
# --------------------------------------------------------------------------

#Open-Ended Response Helper Functions
#------------------------------------
def _balance_into_columns(page_entries, columns):
    """
    Split one page's entries into contiguous groups with roughly equal total height,
    so all columns get used instead of only the first one.
    """
    total_h = sum(e[2] for e in page_entries)
    target = total_h / columns if columns else total_h
    cols = [[] for _ in range(columns)]
    col_idx, col_h = 0, 0.0
    for entry in page_entries:
        if col_idx < columns - 1 and col_h > 0 and col_h + entry[2] > target:
            col_idx += 1
            col_h = 0.0
        cols[col_idx].append(entry)
        col_h += entry[2]
    return cols


def _paginate_responses_into_columns(sized_entries, columns, column_height_in):
    """
    Pack entries onto pages, then balance each page's entries evenly 
    across columns by height -- so a page with only enough content for one
    column doesn't end up two-thirds blank.
    """
    page_capacity_in = columns * column_height_in

    pages_flat = []
    page, page_h = [], 0.0
    for entry in sized_entries:
        h = min(entry[2], page_capacity_in)
        if page and page_h + h > page_capacity_in:
            pages_flat.append(page)
            page, page_h = [], 0.0
        page.append(entry)
        page_h += h
    if page:
        pages_flat.append(page)

    return [_balance_into_columns(p, columns) for p in pages_flat]


#Open-Ended Response Functions
#-----------------------------
def add_open_ended_response_pages(pdf, question, responses):
    question_text = wrap_title(question["column"], width=100)

    if responses:
        raw_entries = [f"{i}. {resp}" for i, resp in enumerate(responses, start=1)]
    else:
        raw_entries = ["No responses."]


    sized_entries = []
    for entry in raw_entries:
        lines = textwrap.wrap(entry, width=RESPONSE_WRAP_WIDTH) or [entry]
        height_in = len(lines) * RESPONSE_LINE_HEIGHT_IN + RESPONSE_GAP_IN
        sized_entries.append((entry, lines, height_in))

    page_h_in = CHART_PAGE_SIZE[1]
    column_height_in = page_h_in * (1 - RESPONSE_HEADER_FRAC - RESPONSE_BOTTOM_MARGIN_FRAC)
    pages = _paginate_responses_into_columns(sized_entries, RESPONSE_COLUMNS, column_height_in)

    col_width_frac = (1 - 2 * RESPONSE_SIDE_MARGIN_FRAC
                       - (RESPONSE_COLUMNS - 1) * RESPONSE_COLUMN_GUTTER_FRAC) / RESPONSE_COLUMNS
    col_bottom_frac = RESPONSE_BOTTOM_MARGIN_FRAC
    col_height_frac = 1 - RESPONSE_HEADER_FRAC - RESPONSE_BOTTOM_MARGIN_FRAC

    for page_num, columns in enumerate(pages, start=1):
        fig = plt.figure(figsize=CHART_PAGE_SIZE)

        header_ax = fig.add_axes([RESPONSE_SIDE_MARGIN_FRAC, 1 - RESPONSE_HEADER_FRAC,
                                   1 - 2 * RESPONSE_SIDE_MARGIN_FRAC, RESPONSE_HEADER_FRAC * 0.92])
        header_ax.axis("off")
        label = question_text if page_num == 1 else question_text + "  (continued)"
        header_ax.text(0.01, 0.8, label, transform=header_ax.transAxes,
                        ha="left", va="top", fontsize=10.5, weight="bold", linespacing=1.2)
        header_ax.text(0.01, 0.08, f"{len(responses)} response(s) shown individually",
                        transform=header_ax.transAxes,
                        ha="left", va="bottom", fontsize=6.5, color=NA_COLOR)

        for col_i, col_entries in enumerate(columns):
            left = RESPONSE_SIDE_MARGIN_FRAC + col_i * (col_width_frac + RESPONSE_COLUMN_GUTTER_FRAC)
            ax = fig.add_axes([left, col_bottom_frac, col_width_frac, col_height_frac])
            ax.axis("off")
            ax.set_xlim(0, 1)
            ax.set_ylim(0.1, 0.95)

            y_frac = 1.0
            for entry, lines, height_in in col_entries:
                ax.text(0.0, y_frac, "\n".join(lines), transform=ax.transAxes,
                         ha="left", va="top", fontsize=RESPONSE_FONT_SIZE, linespacing=1.25)
                y_frac -= height_in / column_height_in

        pdf.savefig(fig)
        plt.close(fig)


def add_open_ended_responses_section(pdf, df, questions, analysis_map):
    open_ended_questions = [
        q for q in questions
        if q["qtype"] == "Open-Ended" and should_plot(q["qtype"], analysis_map)
    ]
    if not open_ended_questions:
        return

    add_section_divider(pdf, "Open-Ended Responses (Individual Answers)")

    for question in open_ended_questions:
        responses = clean_series(df[question["column"]]).dropna().astype(str).tolist()
        add_open_ended_response_pages(pdf, question, responses)


# --------------------------------------------------------------------------
# Interactive File Selection
# --------------------------------------------------------------------------

#File Selection Helper Function
#------------------------------
def _pick_file_with_dialog(mode: str):
    try:
        import tkinter as tk
        from tkinter import filedialog
    except Exception:
        return None

    try:
        root = tk.Tk()
        root.withdraw()
        root.attributes("-topmost", True)

        if mode == "open":
            selected = filedialog.askopenfilename(
                title="Select the survey workbook",
                filetypes=[("Excel Workbook", "*.xlsx"), ("All files", "*.*")],
            )
        else:
            selected = filedialog.asksaveasfilename(
                title="Choose where to save the PDF report",
                defaultextension=".pdf",
                initialfile=DEFAULT_OUTPUT_NAME,
                filetypes=[("PDF file", "*.pdf"), ("All files", "*.*")],
            )
        root.destroy()
    except Exception:
        return None

    return Path(selected) if selected else None


#File Selection Functions
#------------------------
def resolve_input_path(cli_arg: Optional[str]) -> Path:
    if cli_arg:
        return Path(cli_arg)

    picked = _pick_file_with_dialog("open")
    if picked:
        return picked

    typed = input(f"Path to survey workbook [{DEFAULT_INPUT_NAME}]: ").strip()
    return Path(typed) if typed else Path(DEFAULT_INPUT_NAME)


def resolve_output_path(cli_arg: Optional[str]) -> Path:
    if cli_arg:
        return Path(cli_arg)

    picked = _pick_file_with_dialog("save")
    if picked:
        return picked

    typed = input(f"Path for output PDF [{DEFAULT_OUTPUT_NAME}]: ").strip()
    return Path(typed) if typed else Path(DEFAULT_OUTPUT_NAME)


# --------------------------------------------------------------------------
# Main
# --------------------------------------------------------------------------

def main():
    input_file = resolve_input_path(sys.argv[1] if len(sys.argv) > 1 else None)
    output_file = resolve_output_path(sys.argv[2] if len(sys.argv) > 2 else None)

    df, question_dict, analysis_map = load_workbook_data(input_file)
    questions = build_question_plan(df, question_dict)
    na_summary = render_report(df, questions, analysis_map, output_file)
    total_na = sum(row[3] for row in na_summary)
    print(f"Wrote {output_file} with {len(na_summary)} charted questions "
          f"across {len(df)} respondents ({total_na} total N/A cells found).")


if __name__ == "__main__":
    install_requirements()
    main()