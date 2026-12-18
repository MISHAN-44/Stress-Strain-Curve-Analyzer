"""
Stress-Strain-Curve-Analyzer - Streamlit app
(Single File mode + Batch Compare mode)

Run it with:   python -m streamlit run app.py

Single File mode
  Upload one tensile-test CSV file, choose the columns and their units, enter the
  specimen size, and get engineering stress and strain, the maximum stress, a graph,
  and (from an elastic strain range that YOU choose) Young's modulus and the
  0.2% offset yield strength. Data-quality checks are warnings for you to review.

Batch Compare mode
  Upload 2 or more CSV files, choose shared columns and units, enter each
  specimen's size, and compare the curves on one graph. Every specimen also gets
  its own graph, its own optional elastic range, and its own estimates.

Downloads
  PNG graphs (you choose 100, 200 or 300 DPI), CSV tables, and a PDF report and
  an editable Word report. Reports are created in memory (nothing is saved on your
  computer except the files you download). They are based on the uploaded data and
  the settings you entered. They are NOT certified test reports.

Look and feel
  The dashboard look comes from two places: the Streamlit theme in
  .streamlit/config.toml (colors) and the style sheet styles.css (cards, spacing,
  hero banner, small animations). styles.css must be in the same folder as this
  file. If it is missing, the app still works, only with the plain theme.

Colors
  The palette is charcoal, teal and warm amber. It is defined once in the PALETTE
  constants below, and the Streamlit theme in .streamlit/config.toml matches it.

Units are never guessed from column names. You must select them.
The raw force and extension values are never changed (no zeroing, no shifting, no
deleting, no reordering, no sorting). Converted values are stored in separate
columns. The sample CSV is synthetic practice data, not real material data.
"""

import hashlib
import io
import itertools
import math
import re
import struct
import textwrap
from datetime import datetime
from html import escape as html_escape
from pathlib import Path

import pandas as pd
import streamlit as st
from matplotlib.backends.backend_agg import FigureCanvasAgg
from matplotlib.backends.backend_pdf import PdfPages
from matplotlib.figure import Figure
from matplotlib.font_manager import FontProperties
from matplotlib.image import imread
from matplotlib.lines import Line2D
from matplotlib.patches import Rectangle

# python-docx is only needed for the Word report. If it is not installed, the
# rest of the app still works and the page explains how to install it.
try:
    from docx import Document
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Inches, Mm, Pt, RGBColor

    DOCX_AVAILABLE = True
except ImportError:
    DOCX_AVAILABLE = False

DEFAULT_FORCE_COLUMN = "Force_N"
DEFAULT_EXTENSION_COLUMN = "Extension_mm"

# Strain (%) is calculated, so a value like 0.4 may be stored as
# 0.40000000000000002. This tiny allowance makes the range edges truly inclusive.
STRAIN_TOLERANCE_PERCENT = 1e-9

# Conversion factors to the units used in the calculation.
FORCE_TO_N = {"N": 1.0, "kN": 1000.0, "lbf": 4.4482216152605}
LENGTH_TO_MM = {"mm": 1.0, "cm": 10.0, "in": 25.4}
AREA_TO_MM2 = {"mm²": 1.0, "cm²": 100.0, "in²": 645.16}

# The 0.2 % offset used for the yield strength, written as a strain FRACTION
# (0.2 % = 0.2 / 100 = 0.002).
OFFSET_STRAIN_FRACTION = 0.002

# Long lists of row numbers are shortened on the page (the data is not changed).
MAX_ITEMS_SHOWN = 30

# The two modes of the app.
MODE_SINGLE = "Single File"
MODE_BATCH = "Batch Compare"

# Text shown when a specimen has no elastic range in Batch Compare mode.
NOT_ESTIMATED_NO_RANGE = "Not estimated — no range entered."

# Column names of the Batch Compare summary table (and its CSV download).
SUMMARY_FILE = "File"
SUMMARY_MAX_STRESS = "Maximum engineering stress (MPa)"
SUMMARY_STRAIN_AT_MAX = "Strain at maximum stress (%)"
SUMMARY_RANGE_MIN = "Elastic range minimum used (%)"
SUMMARY_RANGE_MAX = "Elastic range maximum used (%)"
SUMMARY_POINTS = "Data points used for modulus"
SUMMARY_MODULUS = "Estimated Young's modulus (GPa)"
SUMMARY_MODULUS_STATUS = "Young's modulus status"
SUMMARY_YIELD_STRESS = "Estimated 0.2% offset yield strength (MPa)"
SUMMARY_YIELD_STRAIN = "Strain at 0.2% offset yield (%)"
SUMMARY_YIELD_STATUS = "Yield strength status"

# PNG download resolutions (dots per inch). The text is what the user sees.
PNG_RESOLUTIONS = {
    "Low — 100 DPI": 100,
    "Standard — 200 DPI": 200,
    "High — 300 DPI": 300,
}
DEFAULT_PNG_RESOLUTION = "Standard — 200 DPI"

# ---------------------------------------------------------------------------
# Page design settings (hero banner and style sheet)
# ---------------------------------------------------------------------------

# styles.css sits next to this file. The path is built from this file's own
# location, so it works no matter which folder the terminal is in.
STYLES_PATH = Path(__file__).resolve().parent / "styles.css"

# Counts the metric cards on the page, so every card gets its own CSS key. The
# whole script runs again on every interaction, so the counter restarts each time.
_METRIC_IDS = itertools.count(1)

HERO_EYEBROW = "Materials testing · Tensile data analysis"
HERO_TITLE = "Stress-Strain Curve Analyzer"
HERO_LEAD = (
    "Turn tensile-test CSV data into engineering stress-strain curves, "
    "maximum-stress results, Young's modulus and 0.2% offset yield estimates, "
    "data-quality checks, and downloadable graphs, tables and reports."
)
HERO_NOTE = (
    "Runs locally on your computer. You choose every unit and every elastic "
    "range, and the app never guesses. Estimates are not verified material "
    "properties. The sample CSV is synthetic practice data."
)
HERO_CHIPS = [
    "Engineering stress-strain",
    "Young's modulus",
    "0.2% offset yield",
    "Data-quality checks",
    "PNG · CSV · PDF · Word",
]

# A small decorative drawing of a stress-strain curve (static, no data in it):
# a teal curve, a dashed amber offset line, an amber diamond (yield point) and a
# crimson circle (maximum stress), like the markers used on the real graphs.
HERO_ART_SVG = (
    '<svg class="app-hero__svg" viewBox="0 0 240 150" '
    'xmlns="http://www.w3.org/2000/svg" aria-hidden="true" focusable="false">'
    '<path d="M20 100 H228 M20 70 H228 M20 40 H228 M60 10 V130 M100 10 V130 '
    'M140 10 V130 M180 10 V130" fill="none" stroke="rgba(255,255,255,0.10)" '
    'stroke-width="1"/>'
    '<path d="M20 10 V130 H228" fill="none" stroke="rgba(255,255,255,0.55)" '
    'stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"/>'
    '<line x1="34" y1="130" x2="86" y2="33" stroke="#FFB000" stroke-width="2" '
    'stroke-dasharray="5 4" stroke-linecap="round"/>'
    '<path class="app-hero__curve" d="M20 130 L60 56 C72 36 96 28 130 26 '
    'C160 25 178 30 192 46 L200 74" fill="none" stroke="#5FD0C8" '
    'stroke-width="3" stroke-linecap="round" stroke-linejoin="round"/>'
    '<path d="M85 29 L91 35 L85 41 L79 35 Z" fill="#FFB000" stroke="#FFFFFF" '
    'stroke-width="1.2"/>'
    '<circle cx="136" cy="25.5" r="5" fill="#E0486E" stroke="#FFFFFF" '
    'stroke-width="1.2"/>'
    '</svg>'
)

# ---------------------------------------------------------------------------
# Color palette: charcoal, teal and warm amber
# ---------------------------------------------------------------------------
# Teal is the brand and interactive color. Amber belongs to the 0.2% offset
# yield line and point. Crimson marks the maximum-stress point, so the two
# markers never look alike (and they also differ in shape: circle and diamond).

PALETTE_CHARCOAL = "#1F2933"        # main text
PALETTE_TEAL = "#0B7A75"            # brand color, first curve
PALETTE_TEAL_DARK = "#0A5C58"       # headings and titles
PALETTE_AMBER = "#FFB000"           # yield marker fill
PALETTE_AMBER_DARK = "#D17A00"      # yield line and yield box edge
PALETTE_CRIMSON = "#B3123F"         # maximum-stress marker

# ---------------------------------------------------------------------------
# Graph style (shared by every graph so both modes look the same)
# ---------------------------------------------------------------------------

FIGURE_WIDTH = 8.0            # inches
FIGURE_BASE_HEIGHT = 5.0      # inches, before adding room for the legend and title
LEGEND_LINE_HEIGHT = 0.25     # extra inches per legend line (legend sits below the graph)
TITLE_LINE_HEIGHT = 0.25      # extra inches for each title line after the first

TITLE_SIZE = 13
LABEL_SIZE = 11
TICK_SIZE = 10
LEGEND_SIZE = 10

TITLE_PAD = 14                # points of empty space between the title and the plot area
TITLE_WRAP_WIDTH = 60         # long file names are wrapped so they stay readable
LEGEND_WRAP_WIDTH = 70

# The maximum-stress point is drawn at this fraction of the plot height (0.70 =
# 70 %). The empty band above it holds the annotation box, so the box never
# covers the curve or the title.
MAX_POINT_HEIGHT_FRACTION = 0.70
ANNOTATION_MARGIN = 0.03      # distance of the annotation box from the plot edge (axes fraction)

# The yield-point annotation box sits in the LOWER part of the plot (below the
# curve), so it stays away from the title, the legend and the maximum-stress box.
YIELD_BOX_TOP = 0.25          # top edge of the yield box (fraction of the plot height)
YIELD_BOX_LEFT_MIN = 0.25     # the box starts at least this far from the left edge
YIELD_BOX_LEFT_MAX = 0.58     # ... and at most this far, so it stays inside the plot

# Colors of graph text, grid and axes (graphs always have a white background, so
# the PNG files and the reports look the same as the page).
GRAPH_TEXT_COLOR = PALETTE_CHARCOAL
GRAPH_TITLE_COLOR = PALETTE_TEAL_DARK
GRAPH_GRID_COLOR = "#C5CED3"
GRAPH_AXIS_COLOR = "#5B6770"
GRAPH_MARKER_EDGE_COLOR = PALETTE_CHARCOAL

# Curve colors for the specimens. The set is chosen to stay distinguishable for
# most color-vision types, and it deliberately avoids red, orange and yellow
# (those colors are reserved for the maximum-stress marker and the yield marks).
# The first color (teal) is used for Single File mode.
CURVE_COLORS = [
    "#0B7A75",   # teal
    "#2A9BD6",   # sky blue
    "#3A444D",   # charcoal
    "#7A3E9D",   # purple
    "#6B8F3A",   # olive green
    "#8A949C",   # steel gray
    "#243B8E",   # navy
    "#B35C93",   # orchid
]
# With more specimens than colors, the colors repeat but the line style changes,
# so two curves are never drawn in exactly the same way.
CURVE_LINESTYLES = ["-", "--", "-.", ":"]

# Maximum-stress marker: a crimson circle.
MAXIMUM_MARKER_COLOR = PALETTE_CRIMSON
MAXIMUM_BOX_FACE_COLOR = "white"
MAXIMUM_MARKER_NAME = "crimson"      # used in captions, so the text matches the graph

# 0.2% offset yield: a dashed amber line and an amber diamond.
OFFSET_LINE_COLOR = PALETTE_AMBER_DARK
YIELD_MARKER_COLOR = PALETTE_AMBER
YIELD_BOX_FACE_COLOR = "#FFF6E0"
YIELD_COLOR_NAME = "amber"           # used in captions, so the text matches the graph

# ---------------------------------------------------------------------------
# Report settings (PDF and Word)
# ---------------------------------------------------------------------------
# PDF sizes are in inches (page and margins) or points (font sizes).

REPORT_GRAPH_DPI = 200        # sharpness of the graphs inside the reports

PAGE_WIDTH = 8.27             # A4 portrait
PAGE_HEIGHT = 11.69
MARGIN_LEFT = 0.8
MARGIN_RIGHT = 0.8
MARGIN_TOP = 1.0              # content starts below the page header
MARGIN_BOTTOM = 1.15          # content ends above the page footer
CONTENT_WIDTH = PAGE_WIDTH - MARGIN_LEFT - MARGIN_RIGHT
CONTENT_BOTTOM = PAGE_HEIGHT - MARGIN_BOTTOM
HEADER_TEXT_Y = 0.5
HEADER_RULE_Y = 0.78
FOOTER_RULE_Y = PAGE_HEIGHT - 0.95

FONT_TITLE = 19
FONT_HEADING = 13
FONT_SUBHEADING = 10.5
FONT_BODY = 9
FONT_TABLE = 7.5
FONT_SMALL = 7.5

LINE_SPACING = 1.35           # line height = font size x this number
CELL_PADDING = 0.05           # inches of space inside each table cell
WRAP_SAFETY = 0.96            # wrap a little early so text never touches the edge
MIN_IMAGE_SHARE = 0.80        # a graph may shrink to 80 % to fit on the page; else new page

# Report colors (the same colors are used in the PDF and in the Word report).
COLOR_TEXT = PALETTE_CHARCOAL
COLOR_ACCENT = PALETTE_TEAL_DARK     # titles and headings
COLOR_GRAY = "#59646E"               # small, secondary text
COLOR_WARNING = "#8A4B00"            # warnings (dark amber-brown)
COLOR_OK = "#0B6B5C"                 # "none found" messages (teal-green)
COLOR_RULE = "#8FA7A9"               # lines under headings and in the page header/footer
FILL_HEADER = "#D9ECEA"              # table header background (light teal)
FILL_NOTE = "#EEF4F3"                # note box background (very light teal-gray)
EDGE_NOTE = "#7F9C9F"                # table and note borders
FILL_SYNTHETIC = "#FFF4DC"           # synthetic-data notice background (light amber)
EDGE_SYNTHETIC = "#D98B00"           # synthetic-data notice border (amber)

# (font size, color) of each kind of paragraph in the PDF report.
PDF_TONES = {
    "normal": (FONT_BODY, COLOR_TEXT),
    "muted": (FONT_SMALL + 0.5, COLOR_GRAY),
    "ok": (FONT_BODY, COLOR_OK),
    "warning": (FONT_BODY, COLOR_WARNING),
}
# (fill, edge) of each kind of note box in the PDF report.
PDF_NOTE_COLORS = {
    "info": (FILL_NOTE, EDGE_NOTE),
    "synthetic": (FILL_SYNTHETIC, EDGE_SYNTHETIC),
}

# Word report settings. Word wants colors without the leading '#'.
DOCX_CONTENT_WIDTH_IN = 6.4       # A4 page (8.27 in) minus two 0.9 in margins
DOCX_MAX_IMAGE_HEIGHT_IN = 7.4    # a graph never grows taller than this
DOCX_TEXT = COLOR_TEXT.lstrip("#")
DOCX_ACCENT = COLOR_ACCENT.lstrip("#")
DOCX_GRAY = COLOR_GRAY.lstrip("#")
DOCX_BORDER = EDGE_NOTE.lstrip("#")
DOCX_HEADER_FILL = FILL_HEADER.lstrip("#")
DOCX_LABEL_FILL = FILL_NOTE.lstrip("#")
DOCX_NOTE_FILLS = {"info": FILL_NOTE.lstrip("#"), "synthetic": FILL_SYNTHETIC.lstrip("#")}
DOCX_TONES = {                    # (font size in points, color or None)
    "normal": (10, None),
    "muted": (8.5, COLOR_GRAY.lstrip("#")),
    "ok": (10, COLOR_OK.lstrip("#")),
    "warning": (10, COLOR_WARNING.lstrip("#")),
}

REPORT_FOOTER_TEXT = (
    "Based on uploaded data. Not a certified test report or a verified "
    "material-property certificate."
)

SAMPLE_FILE_PREFIX = "sample_tensile_test"   # the sample CSV supplied with the app

SYNTHETIC_GENERAL_NOTE = (
    "The sample CSV supplied with this app (sample_tensile_test.csv) is synthetic "
    "practice data, not real test data. Results calculated from it are for "
    "learning only and are not real material properties."
)


class InputError(Exception):
    """A problem with the user's input or file that we can explain simply."""


# ---------------------------------------------------------------------------
# Reading and validating the data
# ---------------------------------------------------------------------------

def text_to_float(text):
    """Turn text into a float. Return None if it is not a plain number."""
    cleaned = str(text).strip()
    # Python accepts "1_000" as a number; we treat it as invalid to be safe.
    if cleaned == "" or "_" in cleaned:
        return None
    try:
        return float(cleaned)
    except ValueError:
        return None


def read_uploaded_csv(uploaded_file):
    """Read the uploaded CSV as text so we can check every value ourselves."""
    try:
        # dtype=str keeps every value exactly as written in the file.
        # skip_blank_lines=False keeps blank lines as rows, so row numbers
        # in error messages match the real lines in the file.
        return pd.read_csv(
            io.BytesIO(uploaded_file.getvalue()),
            dtype=str,
            keep_default_na=False,
            skip_blank_lines=False,
            encoding="utf-8-sig",
        )
    except pd.errors.EmptyDataError:
        raise InputError("The CSV file is empty.")
    except pd.errors.ParserError as error:
        raise InputError(f"The CSV file could not be parsed (check the commas): {error}")
    except UnicodeDecodeError:
        raise InputError("The file is not plain text (UTF-8). Save it as a CSV file and try again.")


def convert_cell_to_number(raw_value, column_name, position):
    """Convert one CSV value to a number, or stop with a clear error."""
    # position 0 is the first data row; line 1 of the file is the header.
    where = f"data row {position + 1} (line {position + 2} of the CSV file)"

    if pd.isna(raw_value) or str(raw_value).strip() == "":
        raise InputError(f"Column '{column_name}' is blank in {where}.")

    number = text_to_float(raw_value)
    if number is None:
        raise InputError(
            f"Column '{column_name}' has a non-numeric value ('{raw_value}') in {where}."
        )
    if not math.isfinite(number):
        raise InputError(
            f"Column '{column_name}' has a NaN or infinite value ('{raw_value}') in {where}."
        )
    return number


def get_numeric_data(table, force_column, extension_column):
    """Return two lists of numbers (force, extension). Stop at the first bad row."""
    if force_column not in table.columns or extension_column not in table.columns:
        raise InputError("The chosen column was not found in the CSV file.")
    if force_column == extension_column:
        raise InputError(
            "The force column and the extension column must be different columns."
        )
    if len(table) < 2:
        raise InputError(f"The CSV file needs at least 2 data rows, but it has {len(table)}.")

    force_values = []
    extension_values = []
    for position, (raw_force, raw_extension) in enumerate(
        zip(table[force_column], table[extension_column])
    ):
        force_values.append(convert_cell_to_number(raw_force, force_column, position))
        extension_values.append(convert_cell_to_number(raw_extension, extension_column, position))
    return force_values, extension_values


def read_positive_number(text, label):
    """Check that the text is a positive, finite number and return it."""
    number = text_to_float(text)
    if number is None:
        raise InputError(f"{label} must be a number, for example 20 or 12.5.")
    if not math.isfinite(number) or number <= 0:
        raise InputError(f"{label} must be a positive, finite number (greater than 0).")
    return number


def read_finite_number(text, label):
    """Check that the text is a finite number (it may be zero or negative)."""
    number = text_to_float(text)
    if number is None:
        raise InputError(f"{label} must be a number, for example 0.1 or 0.5.")
    if not math.isfinite(number):
        raise InputError(f"{label} must be a finite number (not NaN or infinity).")
    return number


# ---------------------------------------------------------------------------
# Unit conversion
# ---------------------------------------------------------------------------

def convert_values(values, factor, column_name, unit, canonical_unit):
    """Multiply every value by the conversion factor (original values are not changed)."""
    converted = []
    for position, value in enumerate(values):
        result = value * factor
        if not math.isfinite(result):
            raise InputError(
                f"Column '{column_name}': the value {value} {unit} in data row "
                f"{position + 1} is too large to convert to {canonical_unit}."
            )
        converted.append(result)
    return converted


def convert_dimension(value, factor, label, unit, canonical_unit):
    """Convert one specimen dimension and check that the result is positive and finite."""
    converted = value * factor
    if not math.isfinite(converted) or converted <= 0:
        raise InputError(
            f"{label} ({value:g} {unit}) cannot be converted to a positive, "
            f"finite value in {canonical_unit}."
        )
    return converted


# ---------------------------------------------------------------------------
# Calculations
# ---------------------------------------------------------------------------

def calculate_stress_strain(
    force_original, extension_original, force_unit, extension_unit,
    force_n, extension_mm, area_mm2, gauge_length_mm,
):
    """
    Engineering stress (MPa)      = Force (N) / original area (mm^2)
    Engineering strain (no unit)  = Extension (mm) / original gauge length (mm)
    Engineering strain (%)        = strain * 100

    The first two columns are the original values from your CSV (units in the
    header). "Force (N)" and "Extension (mm)" are the converted values used here.
    """
    results = pd.DataFrame({
        f"Original force ({force_unit})": force_original,
        f"Original extension ({extension_unit})": extension_original,
        "Force (N)": force_n,
        "Extension (mm)": extension_mm,
    })
    results["Engineering stress (MPa)"] = results["Force (N)"] / area_mm2
    results["Engineering strain (dimensionless)"] = results["Extension (mm)"] / gauge_length_mm
    results["Engineering strain (%)"] = results["Engineering strain (dimensionless)"] * 100
    return results


def find_maximum_row(results):
    """Return (row label, max stress, strain % at that row). The first match wins."""
    # idxmax() returns the FIRST row that has the highest value.
    max_row = results["Engineering stress (MPa)"].idxmax()
    max_stress = results.loc[max_row, "Engineering stress (MPa)"]
    strain_at_max = results.loc[max_row, "Engineering strain (%)"]
    return max_row, max_stress, strain_at_max


# ---------------------------------------------------------------------------
# Young's modulus estimate
# ---------------------------------------------------------------------------

def select_points_in_range(results, min_percent, max_percent):
    """
    Return the rows whose Engineering strain (%) is inside the range
    (both ends included). Raise InputError if the range cannot be used.
    """
    if min_percent >= max_percent:
        raise InputError("The minimum strain must be less than the maximum strain.")

    strain_percent = results["Engineering strain (%)"]
    is_inside = (
        (strain_percent >= min_percent - STRAIN_TOLERANCE_PERCENT)
        & (strain_percent <= max_percent + STRAIN_TOLERANCE_PERCENT)
    )
    selected = results[is_inside]

    if len(selected) < 2:
        raise InputError(
            f"Only {len(selected)} data point(s) fall inside this range. "
            "At least 2 are needed. "
            f"Strain in your data goes from {strain_percent.min():.4g} % "
            f"to {strain_percent.max():.4g} %."
        )

    # A straight line cannot be fitted if every selected point has the same strain.
    if selected["Engineering strain (dimensionless)"].nunique() < 2:
        raise InputError(
            "The points inside this range all have the same strain value. "
            "At least 2 different strain values are needed."
        )

    return selected


def calculate_slope(x_values, y_values):
    """
    Slope of the least-squares straight line y = slope * x + intercept.

        slope = sum((x - mean_x) * (y - mean_y)) / sum((x - mean_x)^2)
    """
    count = len(x_values)
    mean_x = sum(x_values) / count
    mean_y = sum(y_values) / count

    top = sum((x - mean_x) * (y - mean_y) for x, y in zip(x_values, y_values))
    bottom = sum((x - mean_x) ** 2 for x in x_values)
    return top / bottom


# ---------------------------------------------------------------------------
# 0.2 % offset yield strength estimate
# ---------------------------------------------------------------------------

def percent_to_fraction(percent):
    """Turn a strain in percent into a fraction (for example 0.2 % -> 0.002)."""
    return percent / 100.0


def estimate_offset_yield(results, selected, modulus_mpa):
    """
    Estimate the 0.2 % offset yield strength from the measured data.

    The offset line is   stress = modulus * (strain - 0.002)
    with stress in MPa, the modulus in MPa and strain as a FRACTION.

    Steps:
      1. Convert every strain from percent to a fraction.
      2. For every data row, work out how far the measured stress is ABOVE the
         offset line. Positive = above the line, zero or negative = on or below it.
      3. Starting after the last data row inside the selected elastic range, and
         going through the rows in the order they appear in the file, find the
         FIRST row that is on or below the line.
      4. Interpolate in a straight line between that row and the row just before
         it. The result always lies between those two measured rows, so nothing
         is extrapolated beyond the data.

    Nothing is sorted, deleted, smoothed or changed. If no reliable estimate is
    possible, an InputError with a plain-English reason is raised.
    """
    if not math.isfinite(modulus_mpa) or modulus_mpa <= 0:
        raise InputError(
            "The estimated Young's modulus is zero or negative, so an offset line "
            "cannot be drawn. Choose an elastic strain range in section 5 that "
            "covers the straight, rising part of the curve."
        )

    # Step 1: strain from percent to a fraction (row order is kept as it is).
    strain_fraction = [
        percent_to_fraction(percent)
        for percent in results["Engineering strain (%)"].tolist()
    ]
    stress_mpa = results["Engineering stress (MPa)"].tolist()
    row_count = len(results)

    # "After the elastic range" = after the last data row inside the selected
    # strain range. The table has a plain 0, 1, 2 ... row index, so the index
    # label of a row is also its position.
    last_fit_position = int(selected.index.max())
    if last_fit_position >= row_count - 1:
        raise InputError(
            "The selected elastic range reaches the last data row, so there are no "
            "measured points after it. Choose an elastic range that ends earlier."
        )

    # Step 2: how far is each measured point above the offset line (MPa)?
    height_above_line = [
        stress - modulus_mpa * (strain - OFFSET_STRAIN_FRACTION)
        for stress, strain in zip(stress_mpa, strain_fraction)
    ]

    # The curve must start above the line. If it is already on or below the line
    # at the end of the elastic range, the crossing is inside or before that range.
    if height_above_line[last_fit_position] <= 0:
        raise InputError(
            f"At the last data row of your elastic range (data row "
            f"{last_fit_position + 1}), the measured curve is already on or below the "
            "0.2% offset line, so the crossing would lie inside or before the range. "
            "Check that the range covers only the straight part of the curve."
        )

    # Step 3: the first row after the elastic range that is on or below the line.
    crossing_position = None
    for position in range(last_fit_position + 1, row_count):
        if height_above_line[position] <= 0:
            crossing_position = position
            break
    if crossing_position is None:
        raise InputError(
            "After the selected elastic range, the measured curve never falls to the "
            "0.2% offset line. This can happen if the test stopped before yielding, "
            "if the specimen broke before 0.2% plastic strain, or if the elastic "
            "range gave a low modulus. No value is shown, because the app does not "
            "extrapolate beyond the measured data."
        )

    before = crossing_position - 1   # the measured row just before the crossing
    after = crossing_position        # the first measured row on or below the line

    # The strain must go up between the two rows, otherwise the crossing cannot
    # be interpolated reliably (for example when the data shows unloading).
    if strain_fraction[after] <= strain_fraction[before]:
        raise InputError(
            f"The strain does not increase between data row {before + 1} and data row "
            f"{after + 1}, which are the rows around the crossing. The crossing cannot "
            "be interpolated reliably. Please check the data (see the data quality "
            "checks) and your elastic range."
        )

    # Step 4: straight-line interpolation. 'share' is between 0 and 1: how far
    # along the way from the 'before' row to the 'after' row the line is crossed.
    gap_before = height_above_line[before]   # above the line (more than 0)
    gap_after = height_above_line[after]     # on or below the line (0 or less)
    share = gap_before / (gap_before - gap_after)

    yield_strain_fraction = strain_fraction[before] + share * (
        strain_fraction[after] - strain_fraction[before]
    )
    yield_stress_mpa = stress_mpa[before] + share * (
        stress_mpa[after] - stress_mpa[before]
    )

    if yield_stress_mpa <= 0:
        raise InputError(
            "The crossing point has zero or negative stress, so the estimate is not "
            "reliable. Please check the data (for example negative force values) and "
            "your elastic range."
        )

    return {
        "stress_mpa": yield_stress_mpa,
        "strain_percent": yield_strain_fraction * 100,
        "modulus_mpa": modulus_mpa,
        "before_row": before + 1,   # 1-based data row numbers
        "after_row": after + 1,
    }


# ---------------------------------------------------------------------------
# Per-specimen estimates
# ---------------------------------------------------------------------------
# These functions combine the helpers above (read_finite_number,
# select_points_in_range, calculate_slope and estimate_offset_yield) for ONE
# specimen. They only READ the data. They never change, sort or delete it.
# Batch Compare mode uses them for every specimen, and the Single File report
# uses them for the report text.

def first_sentence(text):
    """Return the first sentence of a message (used as a short reason in the table)."""
    end = text.find(". ")
    return text if end == -1 else text[: end + 1]


def analyze_specimen_range(results, min_text, max_text):
    """
    Estimate Young's modulus and the 0.2 % offset yield strength for ONE specimen
    from the elastic range typed for it. Expected input problems never raise an
    error here, so one bad specimen cannot stop the others.

    Returns a dictionary:
      range_state   "none" (both boxes blank), "one_value", "invalid" or "ok"
      range_problem the message for "one_value" and "invalid"
      modulus       details of the estimate when range_state is "ok", else None
      yield_result  the yield estimate if one could be made, else None
      yield_problem the reason when range_state is "ok" but no yield was found
    """
    analysis = {
        "range_state": "none",
        "range_problem": None,
        "modulus": None,
        "yield_result": None,
        "yield_problem": None,
    }

    min_blank = not min_text.strip()
    max_blank = not max_text.strip()

    # Both boxes blank: nothing is estimated, and the user did nothing wrong.
    if min_blank and max_blank:
        return analysis

    # Only one box filled in.
    if min_blank or max_blank:
        entered = "minimum" if max_blank else "maximum"
        analysis["range_state"] = "one_value"
        analysis["range_problem"] = (
            f"Only the {entered} strain was entered. Enter both the minimum and "
            "the maximum strain, or clear both boxes."
        )
        return analysis

    # Same validation as Single File mode: numeric and finite, minimum below
    # maximum, at least 2 points inside the range, at least 2 distinct strains.
    try:
        min_percent = read_finite_number(min_text, "Minimum engineering strain (%)")
        max_percent = read_finite_number(max_text, "Maximum engineering strain (%)")
        selected = select_points_in_range(results, min_percent, max_percent)
    except InputError as error:
        analysis["range_state"] = "invalid"
        analysis["range_problem"] = str(error)
        return analysis

    # Same least-squares slope as Single File mode.
    # Stress (MPa) divided by strain (dimensionless) gives MPa. 1 GPa = 1000 MPa.
    slope_mpa = calculate_slope(
        selected["Engineering strain (dimensionless)"].tolist(),
        selected["Engineering stress (MPa)"].tolist(),
    )
    analysis["range_state"] = "ok"
    analysis["modulus"] = {
        "selected": selected,
        "modulus_mpa": slope_mpa,
        "modulus_gpa": slope_mpa / 1000,
        "min_percent": min_percent,
        "max_percent": max_percent,
    }

    # Same yield calculation and checks as Single File mode (this specimen's own
    # modulus and elastic range).
    try:
        analysis["yield_result"] = estimate_offset_yield(results, selected, slope_mpa)
    except InputError as error:
        analysis["yield_problem"] = str(error)

    return analysis


def modulus_status_text(analysis):
    """A short status for the summary table: 'Estimated' or why it was not estimated."""
    state = analysis["range_state"]
    if state == "none":
        return NOT_ESTIMATED_NO_RANGE
    if state == "one_value":
        return "Not estimated — only one range value entered."
    if state == "invalid":
        return f"Not estimated — invalid range. {first_sentence(analysis['range_problem'])}"
    if analysis["modulus"]["modulus_gpa"] <= 0:
        return "Estimated, but the fitted slope is zero or negative. Check the range."
    return "Estimated"


def yield_status_text(analysis):
    """A short status for the summary table: 'Estimated' or why it was not estimated."""
    state = analysis["range_state"]
    if state == "none":
        return NOT_ESTIMATED_NO_RANGE
    if state in ("one_value", "invalid"):
        return "Not estimated — no valid elastic range."
    if analysis["yield_result"] is None:
        return f"Not estimated — {first_sentence(analysis['yield_problem'])}"
    return "Estimated"


def modulus_summary_text(analysis):
    """The Young's modulus as one short line for a report table (value or reason)."""
    if analysis["range_state"] == "ok":
        modulus = analysis["modulus"]
        text = (
            f"{modulus['modulus_gpa']:.2f} GPa "
            f"({len(modulus['selected'])} data points)"
        )
        if modulus["modulus_gpa"] <= 0:
            text += ". Warning: the fitted slope is zero or negative."
        return text
    return modulus_status_text(analysis)


def yield_summary_text(analysis):
    """The yield strength as one short line for a report table (value or reason)."""
    yield_result = analysis["yield_result"]
    if yield_result is not None:
        return (
            f"{yield_result['stress_mpa']:.2f} MPa at "
            f"{yield_result['strain_percent']:.2f} %"
        )
    return yield_status_text(analysis)


def build_batch_summary(specimens, analyses):
    """
    Build the Batch Compare summary table: one row per file, in upload order.
    Numbers that were not estimated are left empty (NaN) and the two status
    columns say why. The values are not rounded here (the page rounds only
    what it shows, and the CSV keeps the full values).
    """
    rows = []
    for specimen, analysis in zip(specimens, analyses):
        modulus = analysis["modulus"]
        yield_result = analysis["yield_result"]
        rows.append({
            SUMMARY_FILE: specimen["name"],
            SUMMARY_MAX_STRESS: specimen["max_stress"],
            SUMMARY_STRAIN_AT_MAX: specimen["strain_at_max"],
            SUMMARY_RANGE_MIN: modulus["min_percent"] if modulus is not None else math.nan,
            SUMMARY_RANGE_MAX: modulus["max_percent"] if modulus is not None else math.nan,
            SUMMARY_POINTS: len(modulus["selected"]) if modulus is not None else math.nan,
            SUMMARY_MODULUS: modulus["modulus_gpa"] if modulus is not None else math.nan,
            SUMMARY_MODULUS_STATUS: modulus_status_text(analysis),
            SUMMARY_YIELD_STRESS: (
                yield_result["stress_mpa"] if yield_result is not None else math.nan
            ),
            SUMMARY_YIELD_STRAIN: (
                yield_result["strain_percent"] if yield_result is not None else math.nan
            ),
            SUMMARY_YIELD_STATUS: yield_status_text(analysis),
        })

    summary = pd.DataFrame(rows)
    # Whole numbers with empty cells where nothing was estimated.
    summary[SUMMARY_POINTS] = summary[SUMMARY_POINTS].astype("Int64")
    return summary


# ---------------------------------------------------------------------------
# Data quality checks
# ---------------------------------------------------------------------------
# These functions only READ the converted values. They never change the data.
# Row numbers are 1-based data rows: data row 1 is the first row under the CSV header.

def find_repeated_groups(values):
    """
    Return a list of groups. Each group is the list of data row numbers (1-based)
    that share exactly the same value (or the same pair of values).
    Only groups with 2 or more rows are returned, in order of first appearance.
    """
    rows_by_value = {}
    for position, value in enumerate(values):
        rows_by_value.setdefault(value, []).append(position + 1)
    return [rows for rows in rows_by_value.values() if len(rows) > 1]


def find_extension_decreases(extension_mm):
    """
    Return the data row numbers (1-based) where the extension is lower than
    in the row just before it.
    """
    rows = []
    for position in range(1, len(extension_mm)):
        if extension_mm[position] < extension_mm[position - 1]:
            rows.append(position + 1)
    return rows


def format_row_list(rows):
    """Write row numbers like '3, 4, 10' (long lists are shortened for display)."""
    text = ", ".join(str(row) for row in rows[:MAX_ITEMS_SHOWN])
    if len(rows) > MAX_ITEMS_SHOWN:
        text += f", ... and {len(rows) - MAX_ITEMS_SHOWN} more"
    return text


def format_row_groups(groups):
    """Write groups like '(3, 4), (10, 11, 12)' (long lists are shortened for display)."""
    text = ", ".join(
        "(" + ", ".join(str(row) for row in group) + ")"
        for group in groups[:MAX_ITEMS_SHOWN]
    )
    if len(groups) > MAX_ITEMS_SHOWN:
        text += f", ... and {len(groups) - MAX_ITEMS_SHOWN} more group(s)"
    return text


def check_data_quality(results):
    """Run the three checks on the converted values. Returns the findings (data is not changed)."""
    force_n = results["Force (N)"].tolist()
    extension_mm = results["Extension (mm)"].tolist()
    return {
        "duplicate_groups": find_repeated_groups(list(zip(force_n, extension_mm))),
        "repeated_groups": find_repeated_groups(extension_mm),
        "decrease_rows": find_extension_decreases(extension_mm),
    }


def quality_check_messages(findings):
    """
    Turn the findings into three messages: (title, has_warning, message).
    The page and both reports use these, so they always say the same thing.
    """
    messages = []

    # ---- Check 1: exact duplicate force-extension pairs ----
    title = "Check 1: exact duplicate force-extension pairs"
    duplicate_groups = findings["duplicate_groups"]
    if not duplicate_groups:
        messages.append((
            title, False,
            "None found. No two rows have exactly the same force and extension.",
        ))
    else:
        affected_rows = sorted(row for group in duplicate_groups for row in group)
        messages.append((
            title, True,
            f"{len(affected_rows)} rows affected, in {len(duplicate_groups)} group(s) "
            f"of identical force-extension pairs.\n\n"
            f"Data rows: {format_row_list(affected_rows)}\n\n"
            f"Rows that are identical to each other: {format_row_groups(duplicate_groups)}",
        ))

    # ---- Check 2: repeated extension values ----
    title = "Check 2: repeated extension values"
    repeated_groups = findings["repeated_groups"]
    if not repeated_groups:
        messages.append((
            title, False,
            "None found. Every row has a different extension value.",
        ))
    else:
        affected_rows = sorted(row for group in repeated_groups for row in group)
        messages.append((
            title, True,
            f"{len(affected_rows)} rows affected, sharing {len(repeated_groups)} "
            f"repeated extension value(s). The rows do not have to be next to each "
            f"other. A duplicate pair from check 1 also appears here.\n\n"
            f"Data rows: {format_row_list(affected_rows)}\n\n"
            f"Rows with the same extension: {format_row_groups(repeated_groups)}",
        ))

    # ---- Check 3: extension decreases from one row to the next ----
    title = "Check 3: extension decreases from one row to the next"
    decrease_rows = findings["decrease_rows"]
    if not decrease_rows:
        messages.append((
            title, False,
            "None found. The extension never goes down from one row to the next.",
        ))
    else:
        messages.append((
            title, True,
            f"{len(decrease_rows)} row(s) affected. In each of these rows the "
            f"extension is lower than in the row just before it.\n\n"
            f"Data rows: {format_row_list(decrease_rows)}",
        ))

    return messages


def show_quality_check_items(findings):
    """Show the three check results. Warnings only."""
    for title, has_warning, message in quality_check_messages(findings):
        st.markdown(f"**{title}**")
        if has_warning:
            st.warning(message)
        else:
            st.success(message)


# ---------------------------------------------------------------------------
# Graphs
# ---------------------------------------------------------------------------
# Every graph on the page is made by one of the two functions below
# (make_figure or make_batch_figure). The same figure is shown on the page AND
# turned into the PNG download AND placed in the reports, so the downloaded
# image and the report graph match the display.

def color_for(position):
    """Pick a curve color for specimen number 'position' (0 = first specimen)."""
    return CURVE_COLORS[position % len(CURVE_COLORS)]


def linestyle_for(position):
    """
    Pick a line style for specimen number 'position'. The first round of colors
    is solid. If the colors have to repeat (more specimens than colors), the
    line style changes, so two curves never look exactly the same.
    """
    round_number = position // len(CURVE_COLORS)
    return CURVE_LINESTYLES[round_number % len(CURVE_LINESTYLES)]


def graph_text(text, width):
    """Wrap long text for a graph. A '$' would be read as math text, so it is escaped."""
    return textwrap.fill(text, width).replace("$", r"\$")


def figure_size(legend_lines, title_lines=1):
    """
    Make the figure a little taller when the legend (below the graph) or the
    title has more lines, so the plot area keeps a readable size.
    """
    extra_title_lines = max(title_lines - 1, 0)
    height = (
        FIGURE_BASE_HEIGHT
        + LEGEND_LINE_HEIGHT * legend_lines
        + TITLE_LINE_HEIGHT * extra_title_lines
    )
    return (FIGURE_WIDTH, height)


def style_axis(axis, title):
    """Apply the same labels, fonts, colors and grid to every graph."""
    axis.set_xlabel("Engineering strain (%)", fontsize=LABEL_SIZE, color=GRAPH_TEXT_COLOR)
    axis.set_ylabel("Engineering stress (MPa)", fontsize=LABEL_SIZE, color=GRAPH_TEXT_COLOR)
    # pad keeps a clear gap between the title and the plotting area.
    axis.set_title(title, fontsize=TITLE_SIZE, pad=TITLE_PAD, color=GRAPH_TITLE_COLOR)
    axis.tick_params(labelsize=TICK_SIZE, colors=GRAPH_TEXT_COLOR)
    axis.grid(True, color=GRAPH_GRID_COLOR, linewidth=0.8, alpha=0.9)
    for spine in axis.spines.values():
        spine.set_color(GRAPH_AXIS_COLOR)


def place_legend_below(axis):
    """Put the legend under the graph so it never covers the curve."""
    axis.legend(
        loc="upper center",
        bbox_to_anchor=(0.5, -0.20),
        frameon=False,
        fontsize=LEGEND_SIZE,
        labelcolor=GRAPH_TEXT_COLOR,
    )


def add_maximum_annotation(axis, results, max_stress, strain_at_max):
    """
    Add the white annotation box with the maximum stress and strain.

    The box is placed INSIDE the plot area, in the empty band above the curve,
    in the upper-left or upper-right corner. An arrow connects it to the point.
      - Maximum in the right half of the graph -> box in the upper-left corner.
      - Maximum in the left half of the graph  -> box in the upper-right corner.
    """
    # Make room above the curve: the maximum point sits at MAX_POINT_HEIGHT_FRACTION
    # of the plot height, so the band above it is empty. Only the axis limits
    # change here, never the data.
    bottom, top = axis.get_ylim()
    needed_top = bottom + (max_stress - bottom) / MAX_POINT_HEIGHT_FRACTION
    axis.set_ylim(bottom, max(top, needed_top))

    strain_values = results["Engineering strain (%)"]
    middle = (strain_values.min() + strain_values.max()) / 2
    if strain_at_max > middle:
        box_position = (ANNOTATION_MARGIN, 1 - ANNOTATION_MARGIN)      # upper-left corner
        alignment = "left"
    else:
        box_position = (1 - ANNOTATION_MARGIN, 1 - ANNOTATION_MARGIN)  # upper-right corner
        alignment = "right"

    axis.annotate(
        f"Max stress: {max_stress:.2f} MPa\nStrain: {strain_at_max:.2f} %",
        xy=(strain_at_max, max_stress),   # the arrow points at the data point
        xycoords="data",
        xytext=box_position,              # the box position is a fraction of the plot area
        textcoords="axes fraction",
        ha=alignment,
        va="top",
        fontsize=LEGEND_SIZE,
        color=GRAPH_TEXT_COLOR,
        zorder=4,
        bbox={
            "boxstyle": "round",
            "facecolor": MAXIMUM_BOX_FACE_COLOR,
            "edgecolor": MAXIMUM_MARKER_COLOR,
        },
        # shrinkB stops the arrowhead just before the marker, so the marker stays visible.
        arrowprops={
            "arrowstyle": "->",
            "color": MAXIMUM_MARKER_COLOR,
            "shrinkA": 0,
            "shrinkB": 7,
        },
    )


def draw_offset_line_and_yield_point(axis, yield_result):
    """
    Draw the 0.2 % offset line (dashed, amber) and the estimated yield point
    (amber diamond) on the graph.
    The offset line starts on the strain axis at 0.2 % (stress = 0 MPa) and ends
    at the yield point, where it meets the measured curve. It never goes above
    the yield point, so it cannot stretch the stress axis.
    """
    strain_percent = yield_result["strain_percent"]
    stress_mpa = yield_result["stress_mpa"]
    modulus_gpa = yield_result["modulus_mpa"] / 1000

    axis.plot(
        [OFFSET_STRAIN_FRACTION * 100, strain_percent],
        [0, stress_mpa],
        linestyle="--",
        linewidth=2.0,
        color=OFFSET_LINE_COLOR,
        label=f"0.2% offset line (E = {modulus_gpa:.2f} GPa)",
    )
    axis.plot(
        strain_percent,
        stress_mpa,
        marker="D",
        markersize=8.5,
        markerfacecolor=YIELD_MARKER_COLOR,
        markeredgecolor=GRAPH_MARKER_EDGE_COLOR,
        markeredgewidth=0.9,
        linestyle="none",
        zorder=3,
        label="Estimated 0.2% offset yield point",
    )


def add_yield_annotation(axis, yield_result):
    """
    Add the annotation box for the estimated yield point.

    The box sits INSIDE the plot, in the lower part (below the curve), so it
    cannot cover the title, the legend (which is below the graph) or the
    maximum-stress box (which is in an upper corner). An arrow connects it to
    the yield point. Call this AFTER the axis limits are final.
    """
    left, right = axis.get_xlim()
    point_fraction = (yield_result["strain_percent"] - left) / (right - left)
    box_left = min(max(point_fraction + 0.08, YIELD_BOX_LEFT_MIN), YIELD_BOX_LEFT_MAX)

    axis.annotate(
        f"0.2% offset yield: {yield_result['stress_mpa']:.2f} MPa\n"
        f"Strain: {yield_result['strain_percent']:.2f} %",
        xy=(yield_result["strain_percent"], yield_result["stress_mpa"]),
        xycoords="data",
        xytext=(box_left, YIELD_BOX_TOP),
        textcoords="axes fraction",
        ha="left",
        va="top",
        fontsize=LEGEND_SIZE,
        color=GRAPH_TEXT_COLOR,
        zorder=4,
        bbox={
            "boxstyle": "round",
            "facecolor": YIELD_BOX_FACE_COLOR,
            "edgecolor": OFFSET_LINE_COLOR,
        },
        arrowprops={
            "arrowstyle": "->",
            "color": OFFSET_LINE_COLOR,
            "shrinkA": 0,
            "shrinkB": 7,
        },
    )


def make_figure(results, display_name, curve_color, yield_result=None):
    """
    Draw ONE specimen's stress-strain curve with its maximum-stress point marked
    (crimson circle). Used for the Single File graph and for each individual
    Batch Compare graph. The maximum is the FIRST row with the highest
    engineering stress.

    If 'yield_result' is given, the 0.2 % offset line and the estimated yield
    point are drawn too (amber), with their own legend entries.
    """
    _, max_stress, strain_at_max = find_maximum_row(results)

    # Two-line title (or more): the graph name, then the specimen's file name.
    title = "Engineering Stress-Strain Curve\n" + graph_text(display_name, TITLE_WRAP_WIDTH)
    title_lines = title.count("\n") + 1

    # Legend lines: curve + maximum point (+ offset line + yield point).
    legend_lines = 2 if yield_result is None else 4

    figure = Figure(figsize=figure_size(legend_lines=legend_lines, title_lines=title_lines))
    axis = figure.subplots()

    axis.plot(
        results["Engineering strain (%)"],
        results["Engineering stress (MPa)"],
        linewidth=2,
        color=curve_color,
        label="Stress-strain curve",
    )

    # Large crimson circle with a dark edge on the highest point
    # (zorder=3 draws it on top of the line).
    axis.plot(
        strain_at_max,
        max_stress,
        marker="o",
        color=MAXIMUM_MARKER_COLOR,
        markersize=9,
        markeredgecolor=GRAPH_MARKER_EDGE_COLOR,
        markeredgewidth=0.9,
        linestyle="none",
        zorder=3,
        label="Maximum stress point",
    )

    # Draw the offset line and the yield point BEFORE the axis limits are set below.
    if yield_result is not None:
        draw_offset_line_and_yield_point(axis, yield_result)

    add_maximum_annotation(axis, results, max_stress, strain_at_max)

    # The yield box is placed after the limits are final (it uses them).
    if yield_result is not None:
        add_yield_annotation(axis, yield_result)

    style_axis(axis, title)
    place_legend_below(axis)
    figure.tight_layout()
    return figure


def make_batch_figure(specimens):
    """
    Draw every specimen's stress-strain curve on one graph, with a legend.
    The maximum-stress point of each curve (the FIRST row with the highest stress)
    is marked with a dot in the same color as its curve. Each legend label shows
    that maximum, so it can be matched to the summary table.
    """
    entries = []
    for position, specimen in enumerate(specimens):
        _, max_stress, strain_at_max = find_maximum_row(specimen["results"])
        label = graph_text(
            f"Specimen {position + 1}: {specimen['name']} "
            f"(max {max_stress:.2f} MPa at {strain_at_max:.2f} %)",
            LEGEND_WRAP_WIDTH,
        )
        entries.append((
            specimen["results"], max_stress, strain_at_max, label,
            color_for(position), linestyle_for(position),
        ))

    # The legend sits below the graph, so make the figure taller for long legends.
    legend_lines = sum(label.count("\n") + 1 for _, _, _, label, _, _ in entries)
    figure = Figure(figsize=figure_size(legend_lines))
    axis = figure.subplots()

    for results, max_stress, strain_at_max, label, color, linestyle in entries:
        # The curve carries the one legend entry for this file.
        axis.plot(
            results["Engineering strain (%)"],
            results["Engineering stress (MPa)"],
            linewidth=2,
            color=color,
            linestyle=linestyle,
            label=label,
        )
        # Dot on the maximum point, in the curve's own color (with a dark edge so
        # it stands out from the line). It has no label, so it does not add a
        # second legend entry.
        axis.plot(
            strain_at_max,
            max_stress,
            marker="o",
            markersize=8,
            linestyle="none",
            color=color,
            markeredgecolor=GRAPH_MARKER_EDGE_COLOR,
            markeredgewidth=0.9,
            zorder=3,
        )

    style_axis(axis, "Engineering Stress-Strain Curves (All Specimens)")
    place_legend_below(axis)
    figure.tight_layout()
    return figure


def figure_to_png_bytes(figure, dpi):
    """
    Turn the SAME figure that is shown on the page into PNG image data.
    'dpi' is the resolution (dots per inch). It changes the sharpness and file
    size of the image, not what the graph shows.
    """
    buffer = io.BytesIO()
    figure.savefig(buffer, format="png", dpi=int(dpi), bbox_inches="tight")
    return buffer.getvalue()


def png_size(png_bytes):
    """Width and height in pixels of PNG image data (stored at bytes 16 to 24)."""
    return struct.unpack(">II", png_bytes[16:24])


# ---------------------------------------------------------------------------
# Report content (written ONCE, used by both the PDF and the Word report)
# ---------------------------------------------------------------------------

class ReportContent:
    """
    The content of a report as a simple list of blocks (title, heading, table,
    graph and so on). The PDF and Word renderers below both read the same
    blocks, so the two reports always contain the same information.
    """

    def __init__(self, kind):
        self.kind = kind          # for example "Single File report"
        self.blocks = []

    def _add(self, block_type, **details):
        self.blocks.append({"type": block_type, **details})

    def title(self, text):
        self._add("title", text=text)

    def subtitle(self, text):
        self._add("subtitle", text=text)

    def heading(self, text):
        self._add("heading", text=text)

    def subheading(self, text):
        self._add("subheading", text=text)

    def paragraph(self, text, tone="normal"):
        """tone: 'normal', 'muted', 'ok' or 'warning'."""
        self._add("paragraph", text=text, tone=tone)

    def key_values(self, rows):
        self._add("key_values", rows=[(str(label), str(value)) for label, value in rows])

    def bullet(self, text):
        self._add("bullet", text=text)

    def note(self, text, kind="info"):
        """kind: 'info' or 'synthetic' (the synthetic-data notice)."""
        self._add("note", text=text, kind=kind)

    def table(self, headers, rows, widths):
        self._add(
            "table",
            headers=[str(header) for header in headers],
            rows=[[str(cell) for cell in row] for row in rows],
            widths=list(widths),
        )

    def graph(self, title, png_bytes, caption, level=1):
        """A heading, a graph (PNG data) and its caption, kept together."""
        self._add("graph", title=title, png=png_bytes, caption=caption, level=level)

    def page_break(self):
        self._add("page_break")


def report_timestamp():
    return datetime.now().strftime("%Y-%m-%d %H:%M")


def is_sample_file_name(file_name):
    """True if the file name matches the synthetic sample CSV supplied with the app."""
    return Path(file_name).name.lower().startswith(SAMPLE_FILE_PREFIX)


def for_report(text):
    """Make a message from the app read well on paper (a report has no app 'sections')."""
    return text.replace("in section 5", "in the app")


def graph_caption(yield_result):
    """One sentence that explains the markers on a graph (shape and color)."""
    caption = f"{MAXIMUM_MARKER_NAME.capitalize()} circle: maximum-stress point."
    if yield_result is None:
        return (
            caption + " The 0.2% offset line and the estimated yield point are drawn "
            "only when a valid yield estimate exists."
        )
    return (
        caption + f" Dashed {YIELD_COLOR_NAME} line: 0.2% offset line. "
        f"{YIELD_COLOR_NAME.capitalize()} diamond: estimated 0.2% offset yield point."
    )


def estimate_report_rows(analysis):
    """
    The Young's modulus and yield results of ONE specimen as (label, text) rows.
    If something could not be estimated, the row says why.
    """
    state = analysis["range_state"]

    if state == "none":
        return [
            ("Elastic strain range", "None entered."),
            ("Young's modulus", NOT_ESTIMATED_NO_RANGE),
            ("0.2% offset yield strength", NOT_ESTIMATED_NO_RANGE),
        ]

    if state in ("one_value", "invalid"):
        return [
            ("Elastic strain range", f"Not usable. {analysis['range_problem']}"),
            ("Young's modulus", "Not estimated — the elastic strain range needs to be fixed."),
            ("0.2% offset yield strength", "Not estimated — there is no valid elastic strain range."),
        ]

    modulus = analysis["modulus"]
    rows = [
        (
            "Elastic strain range (selected by the user)",
            f"{modulus['min_percent']:g} to {modulus['max_percent']:g} %",
        ),
        ("Data points used for the fit", str(len(modulus["selected"]))),
        ("Estimated Young's modulus", f"{modulus['modulus_gpa']:.2f} GPa"),
    ]
    if modulus["modulus_gpa"] <= 0:
        rows.append((
            "Warning",
            "The fitted slope is zero or negative. Check the elastic strain range.",
        ))

    yield_result = analysis["yield_result"]
    if yield_result is None:
        rows.append((
            "Estimated 0.2% offset yield strength",
            f"Not estimated. {for_report(analysis['yield_problem'])}",
        ))
    else:
        rows.append((
            "Estimated 0.2% offset yield strength",
            f"{yield_result['stress_mpa']:.2f} MPa",
        ))
        rows.append((
            "Strain at the estimated yield point",
            f"{yield_result['strain_percent']:.2f} %",
        ))
        rows.append((
            "Yield point found between",
            f"data row {yield_result['before_row']} and data row "
            f"{yield_result['after_row']} (linear interpolation, no extrapolation)",
        ))
    return rows


def add_quality_findings(report, findings):
    """Add the three data-quality check results to the report."""
    report.paragraph(
        "These checks look at the converted values (N and mm). They are warnings "
        "to review, not proof that the data is wrong or invalid. The app never "
        "deletes, reorders, zero-corrects or smooths the data. Row numbers are "
        "data rows: data row 1 is the first row under the CSV header (line 2 of "
        "the file).",
        tone="muted",
    )
    for title, has_warning, message in quality_check_messages(findings):
        report.subheading(title)
        text = message.replace("\n\n", "\n")
        if has_warning:
            report.paragraph(f"Warning: {text}", tone="warning")
        else:
            report.paragraph(text, tone="ok")


def add_notes_and_limitations(report, batch=False):
    """Add the closing section that explains what the report is, and is not."""
    report.heading("Notes and limitations")
    report.note(
        "This report is based only on the uploaded data and on the units, "
        "dimensions and elastic strain ranges entered by the user. It is not a "
        "certified test report and not a verified material-property certificate."
    )
    notes = [
        "Young's modulus and the 0.2% offset yield strength are estimates from "
        "the elastic strain range selected by the user. The app does not choose "
        "the elastic range automatically, and a different range can give a "
        "different result.",
        "Maximum engineering stress is only the highest calculated value in a "
        "file. If it appears more than once, the first matching row is used.",
        "Stress and strain are engineering values: stress (MPa) = force (N) / "
        "original area (mm²), and strain = extension (mm) / original gauge "
        "length (mm).",
        "The uploaded data is never modified, sorted, deleted, smoothed or "
        "zero-corrected. Units are never guessed; they were selected by the user.",
        SYNTHETIC_GENERAL_NOTE,
    ]
    if batch:
        notes.insert(
            0,
            "A comparison is most useful when the specimens and the test "
            "conditions (material, specimen shape and size, test speed, "
            "temperature) are comparable.",
        )
    for note in notes:
        report.bullet(note)


def build_single_report_content(
    file_name, force_column, extension_column, unit_rows, results, figure, analysis,
):
    """The content of the Single File report."""
    max_row, max_stress, strain_at_max = find_maximum_row(results)
    report = ReportContent("Single File report")

    report.title("Stress-Strain Analysis Report")
    report.subtitle("Single File report")
    report.key_values([
        ("Uploaded CSV file", file_name),
        ("Report created", report_timestamp()),
        ("Data rows analyzed", str(len(results))),
        ("Force column", force_column),
        ("Extension column", extension_column),
    ])
    if is_sample_file_name(file_name):
        report.note(
            "Synthetic practice data: the name of this file matches the sample "
            "CSV supplied with this app. " + SYNTHETIC_GENERAL_NOTE,
            "synthetic",
        )
    report.note(
        "This report is based on the uploaded data and on the units, dimensions "
        "and elastic strain range entered by the user. It is not a certified "
        "test report and not a verified material-property certificate."
    )

    report.heading("Summary of results")
    report.table(
        ["Result", "Value"],
        [
            [
                "Maximum engineering stress",
                f"{max_stress:.2f} MPa at {strain_at_max:.2f} % strain",
            ],
            ["Young's modulus (estimate)", modulus_summary_text(analysis)],
            ["0.2% offset yield strength (estimate)", yield_summary_text(analysis)],
        ],
        [0.34, 0.66],
    )

    report.heading("1. Input units and specimen dimensions")
    report.table(
        list(unit_rows[0].keys()),
        [list(row.values()) for row in unit_rows],
        [0.22, 0.17, 0.26, 0.35],
    )
    report.paragraph(
        "All calculations use N, mm and mm². Stress is in MPa. Strain is "
        "dimensionless and in percent.",
        tone="muted",
    )

    report.heading("2. Maximum engineering stress")
    report.key_values([
        ("Maximum engineering stress", f"{max_stress:.2f} MPa"),
        ("Engineering strain at that point", f"{strain_at_max:.2f} %"),
        (
            "Found at",
            f"data row {max_row + 1} (the first matching row is used if the maximum repeats)",
        ),
    ])

    report.heading("3. Young's modulus and 0.2% offset yield strength")
    report.paragraph(
        "The elastic strain range was selected by the user. The app does not "
        "choose it automatically. These values are estimates, not verified "
        "material properties.",
        tone="muted",
    )
    report.key_values(estimate_report_rows(analysis))

    report.graph(
        "4. Stress-strain graph",
        figure_to_png_bytes(figure, REPORT_GRAPH_DPI),
        graph_caption(analysis["yield_result"]),
        level=1,
    )

    report.heading("5. Data quality checks")
    add_quality_findings(report, check_data_quality(results))

    add_notes_and_limitations(report)
    return report


def batch_report_table_rows(specimens, analyses):
    """The rows of the comparison table on the summary page of the Batch report."""
    rows = []
    for position, (specimen, analysis) in enumerate(zip(specimens, analyses), start=1):
        state = analysis["range_state"]
        modulus = analysis["modulus"]

        if state == "none":
            range_text = "None entered"
        elif state == "one_value":
            range_text = "Incomplete (only one value entered)"
        elif state == "invalid":
            range_text = "Invalid range"
        else:
            range_text = f"{modulus['min_percent']:g} to {modulus['max_percent']:g}"

        rows.append([
            f"{position}. {specimen['name']}",
            f"{specimen['max_stress']:.2f}",
            f"{specimen['strain_at_max']:.2f}",
            range_text,
            modulus_summary_text(analysis),
            yield_summary_text(analysis),
        ])
    return rows


def build_batch_report_content(
    specimens, analyses, specimen_figures, combined_figure,
    force_column, extension_column, force_unit, extension_unit,
):
    """The content of the Batch Compare report."""
    report = ReportContent("Batch Compare report")
    total = len(specimens)

    # ---- Summary page ----
    report.title("Stress-Strain Analysis Report")
    report.subtitle("Batch Compare report")
    report.key_values([
        ("Specimens compared", str(total)),
        ("Report created", report_timestamp()),
        (
            "Force column",
            f"{force_column} (values in {force_unit}; 1 {force_unit} = "
            f"{format_number(FORCE_TO_N[force_unit])} N)",
        ),
        (
            "Extension column",
            f"{extension_column} (values in {extension_unit}; 1 {extension_unit} = "
            f"{format_number(LENGTH_TO_MM[extension_unit])} mm)",
        ),
        (
            "Area and gauge length",
            "Entered separately for each specimen, in mm² and mm (see each specimen section).",
        ),
    ])

    sample_names = [
        specimen["name"] for specimen in specimens if is_sample_file_name(specimen["name"])
    ]
    if sample_names:
        report.note(
            "Synthetic practice data: these files have names that match the sample "
            f"CSV supplied with this app: {', '.join(sample_names)}. "
            + SYNTHETIC_GENERAL_NOTE,
            "synthetic",
        )
    report.note(
        "A comparison is most useful when the specimens and the test conditions "
        "are comparable (for example the same material, specimen shape and size, "
        "test speed and temperature). This report is based on the uploaded data "
        "and the elastic strain ranges entered by the user. It is not a certified "
        "test report or a verified material-property certificate."
    )

    report.heading("Comparison summary")
    report.table(
        [
            "Specimen (file)", "Max stress (MPa)", "Strain at max (%)",
            "Elastic range (%)", "Young's modulus", "0.2% offset yield strength",
        ],
        batch_report_table_rows(specimens, analyses),
        [0.22, 0.10, 0.10, 0.12, 0.23, 0.23],
    )
    report.paragraph(
        "Reasons in this table are shortened. Each specimen section gives the full "
        "reason when an estimate is not available.",
        tone="muted",
    )

    report.graph(
        "Combined graph",
        figure_to_png_bytes(combined_figure, REPORT_GRAPH_DPI),
        "Each dot marks the maximum-stress point of its curve, in the color of the "
        "curve. The legend gives each specimen's maximum stress and strain.",
        level=1,
    )

    # ---- One section (starting on a new page) for every specimen ----
    for position, (specimen, analysis, figure) in enumerate(
        zip(specimens, analyses, specimen_figures), start=1
    ):
        results = specimen["results"]
        max_row, max_stress, strain_at_max = find_maximum_row(results)

        report.page_break()
        report.heading(f"Specimen {position} of {total}: {specimen['name']}")
        if is_sample_file_name(specimen["name"]):
            report.note(
                "Synthetic practice data: the name of this file matches the sample "
                "CSV supplied with this app. " + SYNTHETIC_GENERAL_NOTE,
                "synthetic",
            )

        report.subheading("Specimen dimensions and units")
        report.key_values([
            ("File name", specimen["name"]),
            ("Data rows analyzed", str(len(results))),
            ("Original cross-sectional area", f"{format_number(specimen['area_mm2'])} mm²"),
            ("Original gauge length", f"{format_number(specimen['gauge_length_mm'])} mm"),
            (
                "Input units",
                f"Force in {force_unit}; extension in {extension_unit} "
                "(converted to N and mm for the calculations).",
            ),
        ])

        report.subheading("Maximum engineering stress")
        report.key_values([
            ("Maximum engineering stress", f"{max_stress:.2f} MPa"),
            ("Engineering strain at that point", f"{strain_at_max:.2f} %"),
            (
                "Found at",
                f"data row {max_row + 1} (the first matching row is used if the maximum repeats)",
            ),
        ])

        report.subheading("Elastic range, Young's modulus and 0.2% offset yield strength")
        report.key_values(estimate_report_rows(analysis))

        report.graph(
            "Stress-strain graph",
            figure_to_png_bytes(figure, REPORT_GRAPH_DPI),
            graph_caption(analysis["yield_result"]),
            level=2,
        )

        report.subheading("Data quality checks")
        add_quality_findings(report, check_data_quality(results))

    add_notes_and_limitations(report, batch=True)
    return report


# ---------------------------------------------------------------------------
# PDF renderer (Matplotlib only, created in memory)
# ---------------------------------------------------------------------------

class PdfReportBuilder:
    """
    Draws a multi-page A4 PDF report in memory, using only Matplotlib.

    How it works:
      - Every page is an empty Matplotlib figure the size of an A4 page.
      - Text, tables and boxes are drawn from top to bottom. 'self.y' is the
        current position, in inches from the top of the page.
      - Every block is measured BEFORE it is drawn. If it does not fit, a new
        page is started. Headings stay with the block that follows them, and a
        graph stays together with its heading and caption.
      - Text is measured and wrapped, so long file names and long messages stay
        inside the page and inside their table cells.
      - Graphs are the SAME figures the app shows (as PNG data). They are placed
        when the report is finished.
      - At the end, footers with page numbers are added and the PDF is written
        into an io.BytesIO buffer. Nothing is saved to disk.
    """

    def __init__(self, header_text):
        self.header_text = header_text
        self.pages = []          # one Matplotlib figure per page
        self.image_jobs = []     # graphs to place: (page index, PNG data, left, top, width, height)
        self.figure = None       # the page that is being written
        self.y = MARGIN_TOP      # inches from the top of the current page

        # A tiny hidden figure that is only used to measure how wide text is.
        self._measure_figure = Figure(dpi=72)
        self._renderer = FigureCanvasAgg(self._measure_figure).get_renderer()

        self.new_page()

    # ---- measuring and wrapping text ----

    def text_width(self, text, size, bold=False):
        """Width of a piece of text in points (1 point = 1/72 inch)."""
        if not text:
            return 0.0
        properties = FontProperties(size=size, weight="bold" if bold else "normal")
        width, _height, _descent = self._renderer.get_text_width_height_descent(
            text, properties, False
        )
        return width

    def line_height(self, size):
        """Height of one line of text, in inches."""
        return size * LINE_SPACING / 72

    def _split_long_word(self, word, limit, size, bold):
        """Cut a word that is wider than the limit (for example a long file name)."""
        if self.text_width(word, size, bold) <= limit:
            return [word]
        pieces = []
        current = ""
        for character in word:
            if current and self.text_width(current + character, size, bold) > limit:
                pieces.append(current)
                current = character
            else:
                current += character
        pieces.append(current)
        return pieces

    def wrap_text(self, text, width_points, size, bold=False):
        """Split text into lines that are not wider than width_points."""
        limit = width_points * WRAP_SAFETY
        lines = []
        for paragraph in str(text).split("\n"):
            current = ""
            for word in paragraph.split():
                for piece in self._split_long_word(word, limit, size, bold):
                    candidate = f"{current} {piece}" if current else piece
                    if self.text_width(candidate, size, bold) <= limit:
                        current = candidate
                    else:
                        if current:
                            lines.append(current)
                        current = piece
            lines.append(current)   # an empty paragraph gives an empty line
        return lines

    # ---- drawing on the page ----

    def _text(self, x, y, text, size, bold=False, color=COLOR_TEXT, ha="left", figure=None):
        """Draw one line of text. x and y are in inches from the top-left corner."""
        target = figure if figure is not None else self.figure
        target.text(
            x / PAGE_WIDTH,
            1 - y / PAGE_HEIGHT,
            text.replace("$", r"\$"),   # a '$' would be read as math text
            fontsize=size,
            fontweight="bold" if bold else "normal",
            color=color,
            ha=ha,
            va="top",
        )

    def _rectangle(self, x, y, width, height, fill, edge, linewidth=0.6):
        """Draw a rectangle. x and y are the top-left corner, in inches."""
        self.figure.add_artist(Rectangle(
            (x / PAGE_WIDTH, 1 - (y + height) / PAGE_HEIGHT),
            width / PAGE_WIDTH,
            height / PAGE_HEIGHT,
            transform=self.figure.transFigure,
            facecolor=fill if fill else "none",
            edgecolor=edge,
            linewidth=linewidth,
        ))

    def _rule(self, y, figure=None, color=COLOR_RULE, linewidth=0.8):
        """Draw a thin horizontal line across the content area."""
        target = figure if figure is not None else self.figure
        target.add_artist(Line2D(
            [MARGIN_LEFT / PAGE_WIDTH, (PAGE_WIDTH - MARGIN_RIGHT) / PAGE_WIDTH],
            [1 - y / PAGE_HEIGHT, 1 - y / PAGE_HEIGHT],
            transform=target.transFigure,
            color=color,
            linewidth=linewidth,
        ))

    # ---- pages ----

    def new_page(self):
        """Start a new page with a small header."""
        self.figure = Figure(figsize=(PAGE_WIDTH, PAGE_HEIGHT))
        self.pages.append(self.figure)
        self._text(MARGIN_LEFT, HEADER_TEXT_Y, self.header_text, FONT_SMALL, color=COLOR_GRAY)
        self._rule(HEADER_RULE_Y)
        self.y = MARGIN_TOP

    def _at_top_of_page(self):
        return self.y <= MARGIN_TOP + 0.001

    def page_break(self):
        """Start a new page, unless the current page is still empty."""
        if not self._at_top_of_page():
            self.new_page()

    def ensure_space(self, height):
        """Start a new page if the next block (height in inches) does not fit."""
        # On an empty page a new page would not help, so none is started.
        if self.y + height > CONTENT_BOTTOM and not self._at_top_of_page():
            self.new_page()

    # ---- content blocks ----

    def paragraph(self, text, size=FONT_BODY, bold=False, color=COLOR_TEXT,
                  indent=0.0, gap_after=0.08):
        """Wrapped text. It can continue on the next page."""
        lines = self.wrap_text(text, (CONTENT_WIDTH - indent) * 72, size, bold)
        pitch = self.line_height(size)
        for line in lines:
            self.ensure_space(pitch)
            self._text(MARGIN_LEFT + indent, self.y, line, size, bold, color)
            self.y += pitch
        self.y += gap_after

    def title(self, text):
        self.paragraph(text, size=FONT_TITLE, bold=True, color=COLOR_ACCENT, gap_after=0.04)

    def heading(self, text, keep_with_next=0.9):
        """
        A section heading with a line under it. 'keep_with_next' is the space (in
        inches) that must fit below the heading, so a heading is never left alone
        at the bottom of a page.
        """
        gap_before = 0.16
        lines = self.wrap_text(text, CONTENT_WIDTH * 72, FONT_HEADING, True)
        pitch = self.line_height(FONT_HEADING)
        extra_gap = 0.0 if self._at_top_of_page() else gap_before
        self.ensure_space(extra_gap + len(lines) * pitch + 0.12 + keep_with_next)
        if not self._at_top_of_page():
            self.y += gap_before
        for line in lines:
            self._text(MARGIN_LEFT, self.y, line, FONT_HEADING, True, COLOR_ACCENT)
            self.y += pitch
        self._rule(self.y + 0.02)
        self.y += 0.1

    def subheading(self, text, keep_with_next=0.5):
        lines = self.wrap_text(text, CONTENT_WIDTH * 72, FONT_SUBHEADING, True)
        pitch = self.line_height(FONT_SUBHEADING)
        self.ensure_space(len(lines) * pitch + 0.06 + keep_with_next)
        self.y += 0.04
        for line in lines:
            self._text(MARGIN_LEFT, self.y, line, FONT_SUBHEADING, True, COLOR_ACCENT)
            self.y += pitch
        self.y += 0.02

    def key_value_rows(self, rows, label_width=2.2):
        """Rows of 'label: value'. Long labels and values wrap. A row is never split."""
        label_points = (label_width - 0.1) * 72
        value_points = (CONTENT_WIDTH - label_width) * 72
        pitch = self.line_height(FONT_BODY)
        for label, value in rows:
            label_lines = self.wrap_text(label, label_points, FONT_BODY, True)
            value_lines = self.wrap_text(str(value), value_points, FONT_BODY)
            count = max(len(label_lines), len(value_lines))
            self.ensure_space(count * pitch)
            for index in range(count):
                line_y = self.y + index * pitch
                if index < len(label_lines):
                    self._text(MARGIN_LEFT, line_y, label_lines[index], FONT_BODY, True)
                if index < len(value_lines):
                    self._text(MARGIN_LEFT + label_width, line_y, value_lines[index], FONT_BODY)
            self.y += count * pitch + 0.03
        self.y += 0.06

    def bullet(self, text, size=FONT_BODY):
        """A bullet point. Wrapped lines are indented."""
        indent = 0.2
        lines = self.wrap_text(text, (CONTENT_WIDTH - indent) * 72, size)
        pitch = self.line_height(size)
        for index, line in enumerate(lines):
            self.ensure_space(pitch)
            if index == 0:
                self._text(MARGIN_LEFT + 0.05, self.y, "•", size)
            self._text(MARGIN_LEFT + indent, self.y, line, size)
            self.y += pitch
        self.y += 0.05

    def note_box(self, text, fill=FILL_NOTE, edge=EDGE_NOTE, size=FONT_BODY):
        """Text inside a shaded box (used for notes and warnings). A box is never split."""
        inner = 0.09
        lines = self.wrap_text(text, (CONTENT_WIDTH - 2 * inner) * 72, size)
        pitch = self.line_height(size)
        height = len(lines) * pitch + 2 * inner
        self.ensure_space(height)
        self._rectangle(MARGIN_LEFT, self.y, CONTENT_WIDTH, height, fill, edge, 0.8)
        for index, line in enumerate(lines):
            self._text(MARGIN_LEFT + inner, self.y + inner + index * pitch, line, size)
        self.y += height + 0.12

    def _wrap_cells(self, cells, widths, size, bold):
        """Wrap the text of every cell in a table row to the width of its column."""
        return [
            self.wrap_text(str(cell), (width - 2 * CELL_PADDING) * 72, size, bold)
            for cell, width in zip(cells, widths)
        ]

    def _row_height(self, cell_lines, size):
        most_lines = max(len(lines) for lines in cell_lines)
        return most_lines * self.line_height(size) + 2 * CELL_PADDING

    def _draw_row(self, cell_lines, height, widths, size, bold, fill):
        x = MARGIN_LEFT
        pitch = self.line_height(size)
        for lines, width in zip(cell_lines, widths):
            self._rectangle(x, self.y, width, height, fill, EDGE_NOTE)
            for index, line in enumerate(lines):
                self._text(
                    x + CELL_PADDING, self.y + CELL_PADDING + index * pitch,
                    line, size, bold,
                )
            x += width
        self.y += height

    def table(self, headers, rows, width_fractions, size=FONT_TABLE):
        """
        A table that stays inside the page. Text is wrapped inside each cell and
        a row is never split. If the table does not fit on the page, it continues
        on a new page and the header row is repeated.
        """
        widths = [fraction * CONTENT_WIDTH for fraction in width_fractions]
        header_cells = self._wrap_cells(headers, widths, size, True)
        header_height = self._row_height(header_cells, size)
        body = [self._wrap_cells(row, widths, size, False) for row in rows]

        first_height = self._row_height(body[0], size) if body else 0.0
        self.ensure_space(header_height + first_height)
        self._draw_row(header_cells, header_height, widths, size, True, FILL_HEADER)
        for cells in body:
            height = self._row_height(cells, size)
            if self.y + height > CONTENT_BOTTOM:
                self.new_page()
                self._draw_row(header_cells, header_height, widths, size, True, FILL_HEADER)
            self._draw_row(cells, height, widths, size, False, None)
        self.y += 0.12

    def graph(self, title, png_bytes, caption, level=1):
        """
        A heading, a graph and its caption, kept together on one page.
        If they do not fit below the current text, they move to a new page. A graph
        may shrink a little (never below 80 % of full width) to stay on the
        current page; it is only shrunk further if it is taller than a whole page.
        """
        heading_size = FONT_HEADING if level == 1 else FONT_SUBHEADING
        caption_size = FONT_SMALL + 0.5

        width_px, height_px = png_size(png_bytes)
        full_height = CONTENT_WIDTH * height_px / width_px

        title_lines = self.wrap_text(title, CONTENT_WIDTH * 72, heading_size, True)
        title_height = (
            len(title_lines) * self.line_height(heading_size) + (0.28 if level == 1 else 0.14)
        )
        caption_lines = self.wrap_text(caption, CONTENT_WIDTH * 72, caption_size)
        caption_height = len(caption_lines) * self.line_height(caption_size) + 0.1

        room = CONTENT_BOTTOM - self.y - title_height - caption_height
        if not self._at_top_of_page() and room < MIN_IMAGE_SHARE * full_height:
            self.new_page()

        # The space was reserved above, so the heading needs nothing more.
        if level == 1:
            self.heading(title, keep_with_next=0)
        else:
            self.subheading(title, keep_with_next=0)

        available = CONTENT_BOTTOM - self.y - caption_height - 0.05
        width, height = CONTENT_WIDTH, full_height
        if height > available:
            factor = max(available, 1.0) / height
            width *= factor
            height *= factor

        left = MARGIN_LEFT + (CONTENT_WIDTH - width) / 2
        self.image_jobs.append((len(self.pages) - 1, png_bytes, left, self.y, width, height))
        self.y += height + 0.05
        self.paragraph(caption, size=caption_size, color=COLOR_GRAY)

    # ---- finishing ----

    def _add_footer(self, page, number, total):
        """A rule, the disclaimer (wrapped, never under the page number) and 'Page X of Y'."""
        page_label = f"Page {number} of {total}"
        label_width_in = self.text_width(page_label, FONT_SMALL) / 72
        disclaimer_points = (CONTENT_WIDTH - label_width_in - 0.25) * 72
        lines = self.wrap_text(REPORT_FOOTER_TEXT, disclaimer_points, FONT_SMALL)

        self._rule(FOOTER_RULE_Y, figure=page)
        y = FOOTER_RULE_Y + 0.08
        for line in lines:
            self._text(MARGIN_LEFT, y, line, FONT_SMALL, color=COLOR_GRAY, figure=page)
            y += self.line_height(FONT_SMALL)
        self._text(
            PAGE_WIDTH - MARGIN_RIGHT, FOOTER_RULE_Y + 0.08, page_label,
            FONT_SMALL, color=COLOR_GRAY, ha="right", figure=page,
        )

    def finish(self):
        """Write every page into a PDF and return the PDF as bytes."""
        total = len(self.pages)
        buffer = io.BytesIO()
        metadata = {
            "Title": "Stress-Strain Analysis Report",
            "Creator": "Stress-Strain Curve Analyzer",
        }
        with PdfPages(buffer, metadata=metadata) as pdf:
            for index, page in enumerate(self.pages):
                self._add_footer(page, index + 1, total)

                added_axes = []
                for job_page, png_bytes, left, top, width, height in self.image_jobs:
                    if job_page != index:
                        continue
                    image = imread(io.BytesIO(png_bytes), format="png")[:, :, :3]
                    axis = page.add_axes([
                        left / PAGE_WIDTH,
                        1 - (top + height) / PAGE_HEIGHT,
                        width / PAGE_WIDTH,
                        height / PAGE_HEIGHT,
                    ])
                    axis.imshow(image, interpolation="none", aspect="auto")
                    axis.axis("off")
                    added_axes.append(axis)

                pdf.savefig(page)
                for axis in added_axes:   # free the decoded image before the next page
                    axis.remove()
        return buffer.getvalue()


def render_pdf_report(content):
    """Turn the report content into PDF bytes (created in memory)."""
    builder = PdfReportBuilder(f"Stress-Strain Curve Analyzer — {content.kind}")
    for block in content.blocks:
        kind = block["type"]
        if kind == "title":
            builder.title(block["text"])
        elif kind == "subtitle":
            builder.paragraph(
                block["text"], size=FONT_SUBHEADING, color=COLOR_GRAY, gap_after=0.14
            )
        elif kind == "heading":
            builder.heading(block["text"])
        elif kind == "subheading":
            builder.subheading(block["text"])
        elif kind == "paragraph":
            size, color = PDF_TONES[block["tone"]]
            builder.paragraph(block["text"], size=size, color=color)
        elif kind == "key_values":
            builder.key_value_rows(block["rows"])
        elif kind == "bullet":
            builder.bullet(block["text"])
        elif kind == "note":
            fill, edge = PDF_NOTE_COLORS[block["kind"]]
            builder.note_box(block["text"], fill, edge)
        elif kind == "table":
            builder.table(block["headers"], block["rows"], block["widths"])
        elif kind == "graph":
            builder.graph(block["title"], block["png"], block["caption"], block["level"])
        elif kind == "page_break":
            builder.page_break()
    return builder.finish()


# ---------------------------------------------------------------------------
# Word (.docx) renderer (python-docx, created in memory)
# ---------------------------------------------------------------------------

def docx_color(hex_text):
    return RGBColor.from_string(hex_text)


def docx_shade(cell, fill_hex):
    """Give a table cell a background color."""
    properties = cell._tc.get_or_add_tcPr()
    shading = OxmlElement("w:shd")
    shading.set(qn("w:val"), "clear")
    shading.set(qn("w:color"), "auto")
    shading.set(qn("w:fill"), fill_hex)
    properties.append(shading)


def docx_cell_text(cell, text, bold=False, size=8.5):
    """Write text into a table cell with small, even spacing."""
    paragraph = cell.paragraphs[0]
    paragraph.paragraph_format.space_before = Pt(1.5)
    paragraph.paragraph_format.space_after = Pt(1.5)
    run = paragraph.add_run(str(text))
    run.bold = bold
    run.font.size = Pt(size)


def docx_set_widths(table, widths):
    """Fixed column widths, so tables stay inside the page."""
    table.autofit = False
    for row in table.rows:
        for cell, width in zip(row.cells, widths):
            cell.width = width
    for column, width in zip(table.columns, widths):
        column.width = width


def docx_set_borders(table, color_hex):
    """Thin table borders in the report's border color (instead of plain black)."""
    properties = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        line = OxmlElement(f"w:{edge}")
        line.set(qn("w:val"), "single")
        line.set(qn("w:sz"), "4")
        line.set(qn("w:space"), "0")
        line.set(qn("w:color"), color_hex)
        borders.append(line)
    try:
        # Insert in the position Word expects inside the table properties.
        properties.insert_element_before(
            borders, "w:shd", "w:tblLayout", "w:tblCellMar", "w:tblLook",
            "w:tblCaption", "w:tblDescription", "w:tblPrChange",
        )
    except AttributeError:
        pass   # the table keeps the default look of its style


def docx_row_options(row, repeat_as_header=False):
    """Keep a table row on one page, and optionally repeat it at the top of each page."""
    properties = row._tr.get_or_add_trPr()
    properties.append(OxmlElement("w:cantSplit"))
    if repeat_as_header:
        marker = OxmlElement("w:tblHeader")
        marker.set(qn("w:val"), "true")
        properties.append(marker)


def docx_add_field(paragraph, instruction, size_pt, color_hex):
    """Add a Word field (such as PAGE or NUMPAGES) that Word fills in by itself."""
    def add_part(element=None, text=None):
        run = paragraph.add_run(text) if text is not None else paragraph.add_run()
        run.font.size = Pt(size_pt)
        run.font.color.rgb = docx_color(color_hex)
        if element is not None:
            run._r.append(element)

    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    add_part(begin)

    code = OxmlElement("w:instrText")
    code.set(qn("xml:space"), "preserve")
    code.text = f" {instruction} "
    add_part(code)

    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    add_part(separate)

    add_part(text="1")   # shown until Word updates the field

    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    add_part(end)


def docx_recolor_style_border(style, color_hex):
    """The default Title style has a blue line under it. Give it the report color."""
    properties = style.element.pPr
    if properties is None:
        return
    borders = properties.find(qn("w:pBdr"))
    if borders is None:
        return
    for edge in borders:
        edge.set(qn("w:color"), color_hex)
        for theme_attribute in ("w:themeColor", "w:themeShade", "w:themeTint"):
            edge.attrib.pop(qn(theme_attribute), None)


def docx_prepare_document(kind):
    """A new A4 document with styles, a header and a footer with page numbers."""
    document = Document()

    section = document.sections[0]
    section.page_width = Mm(210)
    section.page_height = Mm(297)
    section.left_margin = Inches(0.9)
    section.right_margin = Inches(0.9)
    section.top_margin = Inches(0.9)
    section.bottom_margin = Inches(0.9)

    normal = document.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(10)
    normal.font.color.rgb = docx_color(DOCX_TEXT)
    normal.paragraph_format.space_after = Pt(4)

    for style_name, size in (("Title", 22), ("Heading 1", 14), ("Heading 2", 11.5)):
        style = document.styles[style_name]
        style.font.size = Pt(size)
        style.font.bold = True
        style.font.color.rgb = docx_color(DOCX_ACCENT)
    docx_recolor_style_border(document.styles["Title"], DOCX_ACCENT)
    document.styles["Heading 1"].paragraph_format.space_before = Pt(14)
    document.styles["Heading 1"].paragraph_format.space_after = Pt(4)
    document.styles["Heading 2"].paragraph_format.space_before = Pt(10)
    document.styles["Heading 2"].paragraph_format.space_after = Pt(3)

    properties = document.core_properties
    properties.title = "Stress-Strain Analysis Report"
    properties.subject = kind
    properties.author = "Stress-Strain Curve Analyzer"
    properties.comments = "Based on uploaded data. Not a certified test report."

    header_run = section.header.paragraphs[0].add_run(
        f"Stress-Strain Curve Analyzer — {kind}"
    )
    header_run.font.size = Pt(8)
    header_run.font.color.rgb = docx_color(DOCX_GRAY)

    footer = section.footer
    note_run = footer.paragraphs[0].add_run(REPORT_FOOTER_TEXT)
    note_run.font.size = Pt(8)
    note_run.font.color.rgb = docx_color(DOCX_GRAY)
    page_paragraph = footer.add_paragraph()
    page_paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    for part in ("Page ", None, " of ", None):
        if part is not None:
            run = page_paragraph.add_run(part)
            run.font.size = Pt(8)
            run.font.color.rgb = docx_color(DOCX_GRAY)
        else:
            docx_add_field(
                page_paragraph, "PAGE" if page_paragraph.text.endswith("Page ") else "NUMPAGES",
                8, DOCX_GRAY,
            )
    return document


def docx_add_spacer(document):
    spacer = document.add_paragraph()
    spacer.paragraph_format.space_after = Pt(2)


def docx_key_values(document, rows):
    table = document.add_table(rows=0, cols=2)
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    for label, value in rows:
        cells = table.add_row().cells
        docx_cell_text(cells[0], label, bold=True, size=9)
        docx_shade(cells[0], DOCX_LABEL_FILL)
        docx_cell_text(cells[1], value, size=9)
    docx_set_widths(table, [Inches(2.1), Inches(DOCX_CONTENT_WIDTH_IN - 2.1)])
    docx_set_borders(table, DOCX_BORDER)
    for row in table.rows:
        docx_row_options(row)
    docx_add_spacer(document)


def docx_note(document, text, kind):
    table = document.add_table(rows=1, cols=1)
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = table.rows[0].cells[0]
    docx_cell_text(cell, text, size=9.5)
    docx_shade(cell, DOCX_NOTE_FILLS[kind])
    docx_set_widths(table, [Inches(DOCX_CONTENT_WIDTH_IN)])
    docx_set_borders(table, DOCX_BORDER)
    docx_row_options(table.rows[0])
    docx_add_spacer(document)


def docx_table(document, headers, rows, width_fractions):
    widths = [Inches(DOCX_CONTENT_WIDTH_IN * fraction) for fraction in width_fractions]
    table = document.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    for cell, text in zip(table.rows[0].cells, headers):
        docx_cell_text(cell, text, bold=True)
        docx_shade(cell, DOCX_HEADER_FILL)
    for row_values in rows:
        cells = table.add_row().cells
        for cell, value in zip(cells, row_values):
            docx_cell_text(cell, value)
    docx_set_widths(table, widths)
    docx_set_borders(table, DOCX_BORDER)
    for index, row in enumerate(table.rows):
        docx_row_options(row, repeat_as_header=(index == 0))
    docx_add_spacer(document)


def docx_graph(document, block):
    """A heading, the graph (centered, never taller than a page) and a caption."""
    document.add_heading(block["title"], level=1 if block["level"] == 1 else 2)

    width_px, height_px = png_size(block["png"])
    width_in = DOCX_CONTENT_WIDTH_IN
    height_in = width_in * height_px / width_px
    if height_in > DOCX_MAX_IMAGE_HEIGHT_IN:
        factor = DOCX_MAX_IMAGE_HEIGHT_IN / height_in
        width_in *= factor
        height_in *= factor

    document.add_picture(
        io.BytesIO(block["png"]), width=Inches(width_in), height=Inches(height_in)
    )
    picture_paragraph = document.paragraphs[-1]
    picture_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    picture_paragraph.paragraph_format.keep_with_next = True   # keep it with its caption

    caption = document.add_paragraph(style="Caption")
    run = caption.add_run(block["caption"])
    run.font.size = Pt(8.5)
    run.font.bold = False
    run.font.italic = True
    run.font.color.rgb = docx_color(DOCX_GRAY)


def render_docx_report(content):
    """Turn the report content into editable Word (.docx) bytes (created in memory)."""
    document = docx_prepare_document(content.kind)
    pending_page_break = False

    for block in content.blocks:
        kind = block["type"]

        if kind == "page_break":
            pending_page_break = True
            continue
        # A page break is applied to the next heading. For any other block,
        # a real page break is inserted instead.
        if pending_page_break and kind != "heading":
            document.add_page_break()
            pending_page_break = False

        if kind == "title":
            document.add_heading(block["text"], level=0)
        elif kind == "subtitle":
            paragraph = document.add_paragraph()
            run = paragraph.add_run(block["text"])
            run.font.size = Pt(12)
            run.font.color.rgb = docx_color(DOCX_GRAY)
        elif kind == "heading":
            paragraph = document.add_heading(block["text"], level=1)
            if pending_page_break:
                paragraph.paragraph_format.page_break_before = True
                pending_page_break = False
        elif kind == "subheading":
            document.add_heading(block["text"], level=2)
        elif kind == "paragraph":
            size, color = DOCX_TONES[block["tone"]]
            paragraph = document.add_paragraph()
            run = paragraph.add_run(block["text"])
            run.font.size = Pt(size)
            if color:
                run.font.color.rgb = docx_color(color)
        elif kind == "key_values":
            docx_key_values(document, block["rows"])
        elif kind == "bullet":
            document.add_paragraph(block["text"], style="List Bullet")
        elif kind == "note":
            docx_note(document, block["text"], block["kind"])
        elif kind == "table":
            docx_table(document, block["headers"], block["rows"], block["widths"])
        elif kind == "graph":
            docx_graph(document, block)

    buffer = io.BytesIO()
    document.save(buffer)
    return buffer.getvalue()


# ---------------------------------------------------------------------------
# Creating the reports on demand
# ---------------------------------------------------------------------------

def make_signature(*parts):
    """A short fingerprint of everything a report depends on (detects outdated reports)."""
    return hashlib.sha256(repr(parts).encode("utf-8")).hexdigest()


def file_fingerprint(uploaded_file):
    """A fingerprint of the uploaded file's content."""
    return hashlib.sha256(uploaded_file.getvalue()).hexdigest()


def create_reports(signature, build_content):
    """
    Build the report content once, then render the PDF and the Word file from it.
    A problem with one file does not stop the other one.
    """
    reports = {
        "signature": signature,
        "pdf": None, "docx": None,
        "pdf_error": None, "docx_error": None,
    }
    try:
        content = build_content()
    except Exception as error:   # a safety net around the reports only
        message = f"The report content could not be prepared. Details: {error}"
        reports["pdf_error"] = message
        reports["docx_error"] = message
        return reports

    try:
        reports["pdf"] = render_pdf_report(content)
    except Exception as error:
        reports["pdf_error"] = str(error)

    if DOCX_AVAILABLE:
        try:
            reports["docx"] = render_docx_report(content)
        except Exception as error:
            reports["docx_error"] = str(error)
    else:
        reports["docx_error"] = (
            "The python-docx package is not installed. Run "
            "'python -m pip install -r requirements.txt' in the project folder, "
            "then restart the app."
        )
    return reports


def show_report_downloads(signature, build_content, key_prefix, pdf_file_name, docx_file_name):
    """
    Show the 'Create reports' button and, once the reports exist (and still match
    the current inputs), the two download buttons.
    """
    state_key = f"{key_prefix}_reports"

    if st.button(
        "Create PDF and Word reports",
        key=f"{key_prefix}_create_reports",
        type="primary",
        help=(
            "Builds the PDF report and the Word report from the results on this "
            "page. Nothing is saved on your computer until you download a file."
        ),
    ):
        with st.spinner("Creating the reports..."):
            st.session_state[state_key] = create_reports(signature, build_content)

    reports = st.session_state.get(state_key)
    if reports is None:
        st.info("Click the button above to create the reports from the current results.")
        return
    if reports["signature"] != signature:
        st.warning(
            "Your inputs changed after these reports were created, so the old "
            "reports are hidden. Click \"Create PDF and Word reports\" again to "
            "update them."
        )
        return

    st.caption("The reports below match the current results.")
    pdf_column, docx_column = st.columns(2)
    with pdf_column:
        if reports["pdf"] is not None:
            st.download_button(
                label="Download PDF report",
                data=reports["pdf"],
                file_name=pdf_file_name,
                mime="application/pdf",
                key=f"{key_prefix}_pdf_download",
                help="Downloads the PDF report.",
            )
        else:
            st.error(f"The PDF report could not be created. Details: {reports['pdf_error']}")
    with docx_column:
        if reports["docx"] is not None:
            st.download_button(
                label="Download Word report (.docx)",
                data=reports["docx"],
                file_name=docx_file_name,
                mime=(
                    "application/vnd.openxmlformats-officedocument."
                    "wordprocessingml.document"
                ),
                key=f"{key_prefix}_docx_download",
                help="Downloads an editable Word report.",
            )
        else:
            st.error(f"The Word report could not be created. Details: {reports['docx_error']}")


# ---------------------------------------------------------------------------
# Page design helpers (style sheet, hero banner, cards)
# ---------------------------------------------------------------------------

def keyed_container(key, border=False):
    """
    A container with a CSS name. Streamlit adds the class 'st-key-<key>' to a
    container that has a key, and styles.css uses that class to draw the cards.
    (The keys use hyphens only, so the class name is the same in every version.)
    On a Streamlit version without container keys, a plain container is used and
    everything still works, only without the card look.
    """
    try:
        return st.container(border=border, key=key)
    except TypeError:
        return st.container(border=border)


def show_html(html_text):
    """Show static HTML. st.html is used when this Streamlit version has it."""
    if hasattr(st, "html"):
        st.html(html_text)
    else:
        st.markdown(html_text, unsafe_allow_html=True)


def load_styles():
    """
    Load styles.css (it must be in the same folder as app.py) and apply it.
    The file is read here and handed to st.html inside a style block. It works
    on any Streamlit version that has st.html. If the file is missing, the app
    still works with the plain theme.
    """
    try:
        css_text = STYLES_PATH.read_text(encoding="utf-8")
    except OSError:
        st.info(
            "The style file styles.css was not found next to app.py, so the app "
            "uses the plain theme. All features still work."
        )
        return
    show_html(f"<style>\n{css_text}\n</style>")


def build_hero_html():
    """The header banner: static text and a small decorative drawing, no user data."""
    chips = "".join(f"<li>{html_escape(chip)}</li>" for chip in HERO_CHIPS)
    return (
        '<div class="app-hero">'
        '<div class="app-hero__inner">'
        '<div class="app-hero__text">'
        f'<p class="app-hero__eyebrow">{html_escape(HERO_EYEBROW)}</p>'
        f'<h1 class="app-hero__title">{html_escape(HERO_TITLE)}</h1>'
        f'<p class="app-hero__lead">{html_escape(HERO_LEAD)}</p>'
        f'<ul class="app-hero__chips">{chips}</ul>'
        f'<p class="app-hero__note">{html_escape(HERO_NOTE)}</p>'
        '</div>'
        f'<div class="app-hero__art">{HERO_ART_SVG}</div>'
        '</div>'
        '</div>'
    )


def show_hero():
    show_html(build_hero_html())


# ---------------------------------------------------------------------------
# Small page helpers
# ---------------------------------------------------------------------------

def escape_markdown(text):
    """Show a file name literally inside Streamlit text (no bold, italics or math)."""
    return re.sub(r"([!-/:-@\[-`{-~])", r"\\\1", text)


def specimen_png_name(position, file_name):
    """A clear, safe download name such as specimen_1_my_test_stress_strain_curve.png."""
    stem = re.sub(r"[^A-Za-z0-9._-]+", "_", Path(file_name).stem).strip("_") or "specimen"
    return f"specimen_{position + 1}_{stem}_stress_strain_curve.png"


def format_number(value):
    """Show a number without extra zeros (and without floating-point noise)."""
    return format(value, ".14g")


def show_metric_cards(items, accent="teal", stacked=False):
    """
    Show (label, value) pairs as metric cards.
      accent   'teal' (default), 'amber' (yield results) or 'crimson' (maximum
               stress). It only changes the color of the card's edge.
      stacked  False: the cards sit side by side. True: one above the other
               (used in narrow columns).
    """
    if stacked:
        for label, value in items:
            with keyed_container(f"ui-metric-{accent}-{next(_METRIC_IDS)}"):
                st.metric(label, value)
        return

    columns = st.columns(len(items))
    for column, (label, value) in zip(columns, items):
        with column:
            with keyed_container(f"ui-metric-{accent}-{next(_METRIC_IDS)}"):
                st.metric(label, value)


def show_quality_status(has_warnings, warning_text, ok_text):
    """A one-line data-quality status (the details are in the Data quality tab)."""
    if has_warnings:
        st.warning(warning_text)
    else:
        st.success(ok_text)


def choose_png_resolution(key, applies_to_text):
    """
    Let the user choose the PNG download resolution. Returns the DPI as a number.
    Call this BEFORE the graphs, so the choice is known when the download
    buttons are created.
    """
    options = list(PNG_RESOLUTIONS)
    choice = st.radio(
        "PNG download resolution",
        options,
        index=options.index(DEFAULT_PNG_RESOLUTION),
        horizontal=True,
        key=key,
        help=(
            "Higher resolution gives a sharper image and a larger file. "
            "It does not change the graph or any calculation."
        ),
    )
    st.caption(applies_to_text)
    return PNG_RESOLUTIONS[choice]


def show_graph(figure, download_label, download_file_name, download_key, dpi):
    """Show a graph and, right below it, the button that downloads that same graph."""
    st.pyplot(figure)
    st.download_button(
        label=download_label,
        data=figure_to_png_bytes(figure, dpi),
        file_name=download_file_name,
        mime="image/png",
        key=download_key,
        help=(
            "Downloads the graph shown above as a PNG image, "
            "at the resolution you selected."
        ),
    )


def column_choice(label, help_text, columns, preferred_name):
    """A dropdown of column names. Pre-select the preferred name if it exists."""
    default_index = columns.index(preferred_name) if preferred_name in columns else None
    return st.selectbox(
        label,
        columns,
        index=default_index,
        placeholder="Choose a column",
        help=help_text,
    )


def unit_choice(label, help_text, options, key):
    """A unit dropdown with NOTHING pre-selected, so the user must choose."""
    return st.selectbox(
        label,
        list(options),
        index=None,
        placeholder="Choose a unit",
        help=help_text,
        key=key,
    )


def build_unit_summary_rows(
    force_unit, extension_unit, area_value, area_unit, area_mm2,
    gauge_value, gauge_unit, gauge_length_mm,
):
    """
    The selected units and the converted values, as a list of rows.
    The page table and both reports use these rows.
    """
    return [
        {
            "Quantity": "Force column",
            "You selected": force_unit,
            "Conversion": f"1 {force_unit} = {format_number(FORCE_TO_N[force_unit])} N",
            "Used in calculation": "Every force value converted to N (column 'Force (N)')",
        },
        {
            "Quantity": "Extension column",
            "You selected": extension_unit,
            "Conversion": f"1 {extension_unit} = {format_number(LENGTH_TO_MM[extension_unit])} mm",
            "Used in calculation": "Every extension value converted to mm (column 'Extension (mm)')",
        },
        {
            "Quantity": "Original cross-sectional area",
            "You selected": f"{format_number(area_value)} {area_unit}",
            "Conversion": f"1 {area_unit} = {format_number(AREA_TO_MM2[area_unit])} mm²",
            "Used in calculation": f"{format_number(area_mm2)} mm²",
        },
        {
            "Quantity": "Original gauge length",
            "You selected": f"{format_number(gauge_value)} {gauge_unit}",
            "Conversion": f"1 {gauge_unit} = {format_number(LENGTH_TO_MM[gauge_unit])} mm",
            "Used in calculation": f"{format_number(gauge_length_mm)} mm",
        },
    ]


def conversion_summary_line(
    force_unit, extension_unit, area_value, area_unit, area_mm2,
    gauge_value, gauge_unit, gauge_length_mm,
):
    """One line that shows the selected units and the converted values."""
    return (
        f"Force {force_unit} → N (× {format_number(FORCE_TO_N[force_unit])}); "
        f"extension {extension_unit} → mm (× {format_number(LENGTH_TO_MM[extension_unit])}); "
        f"area {format_number(area_value)} {area_unit} = {format_number(area_mm2)} mm²; "
        f"gauge length {format_number(gauge_value)} {gauge_unit} = "
        f"{format_number(gauge_length_mm)} mm."
    )


def show_unit_summary(
    force_unit, extension_unit, area_value, area_unit, area_mm2,
    gauge_value, gauge_unit, gauge_length_mm,
):
    """Show the units you selected and the converted values used in the calculation."""
    summary = pd.DataFrame(build_unit_summary_rows(
        force_unit, extension_unit, area_value, area_unit, area_mm2,
        gauge_value, gauge_unit, gauge_length_mm,
    )).set_index("Quantity")

    st.table(summary)
    st.caption(
        "All calculations use N, mm and mm². Stress is in MPa. Strain is "
        "dimensionless and in percent."
    )


def graph_marker_caption(with_yield):
    """Explain the markers of a graph in words (shape and color, never color alone)."""
    maximum_text = f"The {MAXIMUM_MARKER_NAME} circle is the maximum stress point."
    if not with_yield:
        return maximum_text
    return (
        f"The dashed {YIELD_COLOR_NAME} line is the 0.2% offset line. The "
        f"{YIELD_COLOR_NAME} diamond is the estimated 0.2% offset yield point. "
        + maximum_text
    )


def show_youngs_modulus_section(results):
    """
    Ask for a strain range and show the estimated Young's modulus.

    Returns (estimate, problem):
      - estimate: a dictionary with the selected rows and the modulus when the
        estimate worked, otherwise None.
      - problem: a short sentence saying what needs fixing when estimate is None.
    """
    with keyed_container("ui-card-modulus"):
        st.header("5. Young's modulus estimate")
        st.write(
            "Look at the graph above and choose the strain range (%) of the straight "
            "(linear) part of the curve. The app does **not** choose it for you."
        )

        left, right = st.columns(2)
        with left:
            min_text = st.text_input(
                "Minimum engineering strain (%)",
                placeholder="e.g. 0",
                key="modulus_min_strain",
                help="Strain (in percent) where the linear part starts.",
            )
        with right:
            max_text = st.text_input(
                "Maximum engineering strain (%)",
                placeholder="e.g. 0.4",
                key="modulus_max_strain",
                help="Strain (in percent) where the linear part ends.",
            )

        if not min_text.strip() or not max_text.strip():
            st.info("Enter both strain values to see the estimate.")
            return None, "Enter both elastic-range strain values in section 5."

        try:
            min_percent = read_finite_number(min_text, "Minimum engineering strain (%)")
            max_percent = read_finite_number(max_text, "Maximum engineering strain (%)")
            selected = select_points_in_range(results, min_percent, max_percent)
        except InputError as error:
            st.error(f"Invalid strain range: {error} Please change the range.")
            return None, (
                "The elastic strain range in section 5 is not valid. "
                "Fix it there first (see the message in section 5)."
            )

        # Stress (MPa) divided by strain (dimensionless) gives MPa. 1 GPa = 1000 MPa.
        slope_mpa = calculate_slope(
            selected["Engineering strain (dimensionless)"].tolist(),
            selected["Engineering stress (MPa)"].tolist(),
        )
        modulus_gpa = slope_mpa / 1000

        show_metric_cards([
            ("Estimated Young's modulus", f"{modulus_gpa:.2f} GPa"),
            ("Strain range used", f"{min_percent:g} to {max_percent:g} %"),
            ("Data points used", f"{len(selected)}"),
        ])

        if modulus_gpa <= 0:
            st.warning("The fitted slope is zero or negative. Check your strain range.")

        st.caption(
            "This is only an estimate from the strain range you chose. It is not a "
            "verified material property, and a different range can give a different "
            "result. The sample CSV is synthetic practice data."
        )

        estimate = {
            "selected": selected,
            "modulus_mpa": slope_mpa,
            "modulus_gpa": modulus_gpa,
            "min_percent": min_percent,
            "max_percent": max_percent,
        }
        return estimate, None


def show_yield_strength_section(results, modulus_estimate, modulus_problem):
    """
    Estimate and show the 0.2 % offset yield strength.
    It reuses the elastic range and the Young's modulus from section 5.
    Returns the result dictionary, or None if no value could be calculated.
    """
    with keyed_container("ui-card-yield"):
        st.header("6. Estimated 0.2% offset yield strength")
        st.write(
            "The offset method draws a line with the same slope as the elastic part of "
            "the curve (your estimated Young's modulus), shifted to the right by 0.2 % "
            "strain. Where that line meets the measured curve gives the estimated "
            "yield strength. It uses the elastic range you chose in section 5. The app "
            "does **not** choose that range for you."
        )
        st.caption(
            "This is only an estimate based on the elastic range you selected and on "
            "the uploaded data. It is not a verified material property, and a different "
            "elastic range can give a different result. The sample CSV is synthetic "
            "practice data, not real test data."
        )
        with st.expander("How this estimate works"):
            st.markdown(
                "1. Strain is converted from percent to a fraction (divided by 100).\n"
                "2. The offset line is: stress = E × (strain − 0.002), where E is the "
                "Young's modulus from section 5 and 0.002 is the 0.2% offset.\n"
                "3. The app goes through the data rows after your elastic range, in the "
                "order they appear in the file, and finds the first row where the "
                "measured curve is on or below the offset line.\n"
                "4. The yield point is interpolated in a straight line between that row "
                "and the row just before it. The app never extrapolates beyond the "
                "measured data, and it never sorts, deletes, smooths or changes your rows."
            )

        if modulus_estimate is None:
            st.info(
                "The yield strength is not calculated yet, because the Young's modulus "
                f"has not been estimated. What to fix: {modulus_problem}"
            )
            return None

        try:
            yield_result = estimate_offset_yield(
                results, modulus_estimate["selected"], modulus_estimate["modulus_mpa"]
            )
        except InputError as error:
            st.warning(f"The 0.2% offset yield strength could not be estimated. {error}")
            return None

        show_metric_cards(
            [
                (
                    "Estimated 0.2% offset yield strength",
                    f"{yield_result['stress_mpa']:.2f} MPa",
                ),
                (
                    "Strain at the estimated yield point",
                    f"{yield_result['strain_percent']:.2f} %",
                ),
            ],
            accent="amber",
        )
        st.caption(
            "Offset strain: 0.2 % (0.002 as a fraction). "
            f"Young's modulus used: {modulus_estimate['modulus_gpa']:.2f} GPa, estimated "
            f"from your elastic range {modulus_estimate['min_percent']:g} to "
            f"{modulus_estimate['max_percent']:g} % "
            f"({len(modulus_estimate['selected'])} data points). The yield point was "
            f"found by linear interpolation between data row {yield_result['before_row']} "
            f"and data row {yield_result['after_row']} (data row 1 is the first row under "
            "the CSV header). Widely spaced data points make the interpolated value less "
            "precise. The offset line and the yield point are drawn on the graph in "
            "section 4."
        )
        return yield_result


def show_data_quality_checks(findings):
    """Show three simple checks on the unit-converted data. Warnings only."""
    checks_with_warnings = sum(1 for found in findings.values() if found)

    with keyed_container("ui-card-quality"):
        st.header("7. Data quality checks")
        if checks_with_warnings == 0:
            st.success("None of the 3 checks found anything to review.")
        else:
            st.warning(
                f"{checks_with_warnings} of 3 checks have warnings to review. "
                "Open the details below."
            )
        st.caption(
            "These checks look at the converted values (N and mm). They are warnings "
            "for you to review, not proof that the data is wrong. The app never "
            "deletes, reorders, zero-corrects or smooths your data."
        )

        with st.expander("Show check details", expanded=checks_with_warnings > 0):
            st.caption(
                "Row numbers are data rows: data row 1 is the first row under the CSV "
                "header (line 2 of the file)."
            )
            show_quality_check_items(findings)
            st.caption(
                "Repeated or decreasing values can have many causes, for example a "
                "pause in the test, unloading, a slow data-logging rate, or a recording "
                "problem. Please review them against your test notes. The app does not "
                "decide for you."
            )


def show_specimen_estimates(analysis):
    """
    Show the Young's modulus and 0.2 % offset yield results for ONE specimen in
    Batch Compare mode, or a clear English message saying why they are missing.
    The cards are stacked, because they sit in a narrow column.
    """
    state = analysis["range_state"]

    # Both boxes blank.
    if state == "none":
        st.info(
            f"**Young's modulus:** {NOT_ESTIMATED_NO_RANGE}\n\n"
            f"**0.2% offset yield strength:** {NOT_ESTIMATED_NO_RANGE}"
        )
        return

    # Only one value entered, or the range is not valid.
    if state in ("one_value", "invalid"):
        if state == "invalid":
            st.warning(
                f"Invalid strain range: {analysis['range_problem']} Please change the range."
            )
        else:
            st.warning(analysis["range_problem"])
        st.info(
            "**Young's modulus:** Not estimated for this specimen until the range is "
            "fixed.\n\n"
            "**0.2% offset yield strength:** Not estimated for this specimen until the "
            "range is fixed.\n\n"
            "The other specimens are not affected."
        )
        return

    # A valid elastic range: show the Young's modulus estimate.
    modulus = analysis["modulus"]
    show_metric_cards(
        [
            ("Estimated Young's modulus", f"{modulus['modulus_gpa']:.2f} GPa"),
            (
                "Strain range used",
                f"{modulus['min_percent']:g} to {modulus['max_percent']:g} %",
            ),
            ("Data points used", f"{len(modulus['selected'])}"),
        ],
        stacked=True,
    )
    if modulus["modulus_gpa"] <= 0:
        st.warning("The fitted slope is zero or negative. Check your strain range.")

    # Then the yield strength estimate, or the reason there is none.
    yield_result = analysis["yield_result"]
    if yield_result is None:
        st.warning(
            f"**0.2% offset yield strength:** Not estimated. {analysis['yield_problem']}"
        )
        return

    show_metric_cards(
        [
            (
                "Estimated 0.2% offset yield strength",
                f"{yield_result['stress_mpa']:.2f} MPa",
            ),
            (
                "Strain at the estimated yield point",
                f"{yield_result['strain_percent']:.2f} %",
            ),
        ],
        accent="amber",
        stacked=True,
    )
    st.caption(
        "Offset strain: 0.2 % (0.002 as a fraction). The yield point was found by "
        f"linear interpolation between data row {yield_result['before_row']} and data "
        f"row {yield_result['after_row']} (data row 1 is the first row under the CSV "
        "header), using this specimen's own Young's modulus and elastic range."
    )


# ---------------------------------------------------------------------------
# Single File mode
# ---------------------------------------------------------------------------

def run_single_file_mode():
    st.write(
        "Upload one tensile-test CSV file, choose its units, enter the specimen "
        "size, and get engineering stress and strain, the maximum stress and a "
        "graph. You can then estimate Young's modulus and the 0.2% offset yield "
        "strength from an elastic strain range that you choose."
    )
    st.caption(
        "The app converts everything to N, mm and mm² before calculating, and it "
        "never guesses units from column names. The sample CSV is synthetic "
        "practice data, not real material data."
    )

    # ---- Step 1: upload ----
    with keyed_container("ui-card-upload"):
        st.header("1. Upload CSV file")
        uploaded_file = st.file_uploader(
            "CSV file",
            type=["csv"],
            help="Upload a CSV file that contains a force column and an extension column.",
        )
        if uploaded_file is None:
            st.info("Upload a CSV file to begin.")
            return

        try:
            table = read_uploaded_csv(uploaded_file)
        except InputError as error:
            st.error(f"Could not read the file. {error}")
            return

        columns = list(table.columns)
        st.success(f"File loaded: {len(table)} data rows, {len(columns)} columns.")

    # ---- Steps 2 and 3: two setup cards side by side ----
    columns_slot, dimensions_slot = st.columns(2)

    with columns_slot:
        with keyed_container("ui-card-columns"):
            st.header("2. Choose columns and units")
            force_left, force_right = st.columns([2, 1])
            with force_left:
                force_column = column_choice(
                    "Force column",
                    "The column that contains the force values.",
                    columns,
                    DEFAULT_FORCE_COLUMN,
                )
            with force_right:
                force_unit = unit_choice(
                    "Force unit",
                    "The unit of the values in the force column: N, kN or lbf.",
                    FORCE_TO_N,
                    "force_unit",
                )

            extension_left, extension_right = st.columns([2, 1])
            with extension_left:
                extension_column = column_choice(
                    "Extension column",
                    "The column that contains the extension values.",
                    columns,
                    DEFAULT_EXTENSION_COLUMN,
                )
            with extension_right:
                extension_unit = unit_choice(
                    "Extension unit",
                    "The unit of the values in the extension column: mm, cm or in.",
                    LENGTH_TO_MM,
                    "extension_unit",
                )

    with dimensions_slot:
        with keyed_container("ui-card-dimensions"):
            st.header("3. Specimen dimensions")
            area_left, area_right = st.columns([2, 1])
            with area_left:
                area_text = st.text_input(
                    "Original cross-sectional area",
                    placeholder="e.g. 20",
                    help="The cross-sectional area of the specimen before the test.",
                )
            with area_right:
                area_unit = unit_choice(
                    "Area unit",
                    "The unit of the area: mm², cm² or in².",
                    AREA_TO_MM2,
                    "area_unit",
                )

            gauge_left, gauge_right = st.columns([2, 1])
            with gauge_left:
                gauge_text = st.text_input(
                    "Original gauge length",
                    placeholder="e.g. 50",
                    help="The gauge length of the specimen before the test.",
                )
            with gauge_right:
                gauge_unit = unit_choice(
                    "Gauge length unit",
                    "The unit of the gauge length: mm, cm or in.",
                    LENGTH_TO_MM,
                    "gauge_unit",
                )

    # Wait until everything has been chosen or entered.
    if force_column is None or extension_column is None:
        st.info("Choose both the force column and the extension column.")
        return
    if None in (force_unit, extension_unit, area_unit, gauge_unit):
        st.info("Choose all four units. The app does not guess them.")
        return
    if not area_text.strip() or not gauge_text.strip():
        st.info("Enter the original cross-sectional area and the original gauge length.")
        return

    # ---- Validate, convert and calculate ----
    try:
        area_value = read_positive_number(area_text, "Original cross-sectional area")
        gauge_value = read_positive_number(gauge_text, "Original gauge length")
        area_mm2 = convert_dimension(
            area_value, AREA_TO_MM2[area_unit],
            "Original cross-sectional area", area_unit, "mm²",
        )
        gauge_length_mm = convert_dimension(
            gauge_value, LENGTH_TO_MM[gauge_unit],
            "Original gauge length", gauge_unit, "mm",
        )

        force_original, extension_original = get_numeric_data(
            table, force_column, extension_column
        )
        force_n = convert_values(
            force_original, FORCE_TO_N[force_unit], force_column, force_unit, "N"
        )
        extension_mm = convert_values(
            extension_original, LENGTH_TO_MM[extension_unit],
            extension_column, extension_unit, "mm",
        )

        results = calculate_stress_strain(
            force_original, extension_original, force_unit, extension_unit,
            force_n, extension_mm, area_mm2, gauge_length_mm,
        )
    except InputError as error:
        st.error(f"Please fix this: {error}")
        return

    findings = check_data_quality(results)
    checks_with_warnings = sum(1 for found in findings.values() if found)

    # ---- The results are grouped into three tabs ----
    tab_analysis, tab_quality, tab_downloads = st.tabs(
        ["Analysis", "Data quality", "Downloads and reports"]
    )

    # ---- Tab 1: sections 4, 5 and 6 ----
    with tab_analysis:
        with keyed_container("ui-card-results"):
            st.header("4. Results")

            # The selected units and the converted values, before the results.
            st.caption(
                "Selected units and converted values: "
                + conversion_summary_line(
                    force_unit, extension_unit, area_value, area_unit, area_mm2,
                    gauge_value, gauge_unit, gauge_length_mm,
                )
            )
            with st.expander("Show units and conversion factors"):
                show_unit_summary(
                    force_unit, extension_unit, area_value, area_unit, area_mm2,
                    gauge_value, gauge_unit, gauge_length_mm,
                )

            graph_column, side_column = st.columns([3, 2])

            with side_column:
                st.subheader("Maximum stress")
                max_row, max_stress, strain_at_max = find_maximum_row(results)
                show_metric_cards(
                    [
                        ("Maximum engineering stress", f"{max_stress:.2f} MPa"),
                        ("Engineering strain at maximum stress", f"{strain_at_max:.2f} %"),
                    ],
                    accent="crimson",
                    stacked=True,
                )
                st.caption(
                    f"Found at data row {max_row + 1} of the CSV file. If the maximum "
                    "appears more than once, the first matching row is used. This is "
                    "only the highest calculated value in your file."
                )
                show_quality_status(
                    checks_with_warnings > 0,
                    f"Data quality: {checks_with_warnings} of 3 checks have warnings. "
                    "Open the Data quality tab to review them.",
                    "Data quality: none of the 3 checks found anything to review.",
                )
                st.subheader("Graph download resolution")
                png_dpi = choose_png_resolution(
                    "single_png_resolution",
                    "This resolution is used for the graph download button under the graph.",
                )

            with graph_column:
                st.subheader("Stress-strain graph")
                # The graph is drawn into this container LATER in the script. It
                # needs the elastic range from section 5 (to draw the offset line),
                # but it should still appear here, above section 5.
                graph_area = st.container()

        # ---- Steps 5 and 6: Young's modulus, then the 0.2% offset yield strength ----
        modulus_estimate, modulus_problem = show_youngs_modulus_section(results)
        yield_result = show_yield_strength_section(
            results, modulus_estimate, modulus_problem
        )

        # ---- Draw the graph (with the offset line and yield point if they were found) ----
        with graph_area:
            figure = make_figure(results, uploaded_file.name, color_for(0), yield_result)
            show_graph(
                figure,
                "Download graph (PNG)",
                "stress_strain_curve.png",
                "single_graph_download",
                png_dpi,
            )
            if yield_result is None:
                st.caption(
                    "The 0.2% offset line and the estimated yield point appear on this "
                    "graph after you enter a valid elastic strain range in section 5 and "
                    "a yield point can be estimated (see section 6). "
                    + graph_marker_caption(with_yield=False)
                )
            else:
                st.caption(graph_marker_caption(with_yield=True))

    # ---- Tab 2: section 7 ----
    with tab_quality:
        show_data_quality_checks(findings)

    # ---- Tab 3: section 8 ----
    with tab_downloads:
        with keyed_container("ui-card-downloads"):
            st.header("8. Downloads and reports")
            st.caption(
                "The graph PNG download button is under the graph in the Analysis tab."
            )

            st.subheader("Calculated table")
            st.caption(
                "The first two columns are your original values, with their units in the "
                "header. 'Force (N)' and 'Extension (mm)' are the converted values used in "
                "the calculations."
            )
            with st.expander("Show calculated table"):
                st.dataframe(results)
            st.download_button(
                label="Download calculated table (CSV)",
                data=results.to_csv(index=False).encode("utf-8"),
                file_name="calculated_stress_strain.csv",
                mime="text/csv",
                key="single_table_download",
                help="Downloads the calculated table as a CSV file.",
            )

        with keyed_container("ui-card-reports"):
            st.subheader("PDF and Word reports")
            st.caption(
                "Both reports contain the units and dimensions, the maximum stress, the "
                "Young's modulus and yield estimates (or the reason they are not "
                "available), the graph, and the data quality findings. They are created in "
                "memory, are based on the uploaded data and the elastic range you "
                "selected, and are not certified test reports or verified "
                "material-property certificates. The sample CSV is synthetic practice data."
            )

            # The report uses the same helper as Batch Compare mode, with the strain
            # range typed in section 5.
            modulus_min_text = st.session_state.get("modulus_min_strain", "")
            modulus_max_text = st.session_state.get("modulus_max_strain", "")
            unit_rows = build_unit_summary_rows(
                force_unit, extension_unit, area_value, area_unit, area_mm2,
                gauge_value, gauge_unit, gauge_length_mm,
            )
            signature = make_signature(
                "single", uploaded_file.name, file_fingerprint(uploaded_file),
                force_column, extension_column,
                force_unit, extension_unit, area_unit, gauge_unit,
                area_text.strip(), gauge_text.strip(),
                modulus_min_text.strip(), modulus_max_text.strip(),
            )

            def build_content():
                report_analysis = analyze_specimen_range(
                    results, modulus_min_text, modulus_max_text
                )
                return build_single_report_content(
                    uploaded_file.name, force_column, extension_column,
                    unit_rows, results, figure, report_analysis,
                )

            show_report_downloads(
                signature, build_content, "single",
                "stress_strain_report.pdf", "stress_strain_report.docx",
            )


# ---------------------------------------------------------------------------
# Batch Compare mode
# ---------------------------------------------------------------------------

def load_specimen_data(
    uploaded_file, force_column, extension_column, force_unit, extension_unit,
):
    """
    Read and validate ONE uploaded file, then convert its force to N and its
    extension to mm. Raises InputError with a clear message if anything is wrong.
    The original values are returned unchanged next to the converted ones.
    """
    table = read_uploaded_csv(uploaded_file)

    available = list(table.columns)
    for column_name in (force_column, extension_column):
        if column_name not in available:
            raise InputError(
                f"Column '{column_name}' was not found in this file. "
                f"Columns in this file: {', '.join(available)}. "
                "Column names must match exactly (including capital letters)."
            )

    force_original, extension_original = get_numeric_data(
        table, force_column, extension_column
    )
    force_n = convert_values(
        force_original, FORCE_TO_N[force_unit], force_column, force_unit, "N"
    )
    extension_mm = convert_values(
        extension_original, LENGTH_TO_MM[extension_unit],
        extension_column, extension_unit, "mm",
    )
    return force_original, extension_original, force_n, extension_mm


def run_batch_mode():
    st.write(
        "Upload 2 or more tensile-test CSV files and compare their stress-strain "
        "curves on one graph. Each specimen also gets its own graph, and you can "
        "optionally estimate Young's modulus and the 0.2% offset yield strength "
        "for each specimen from an elastic strain range that you choose."
    )
    st.caption(
        "All files share the same column names and the same force and extension "
        "units. Each specimen has its own area and gauge length. The app never "
        "guesses units, and it never changes, skips or corrects your data. The "
        "sample CSV is synthetic practice data, not real material data."
    )

    # ---- Step 1: upload ----
    with keyed_container("ui-card-upload"):
        st.header("1. Upload CSV files")
        uploaded_files = st.file_uploader(
            "CSV files (2 or more)",
            type=["csv"],
            accept_multiple_files=True,
            key="batch_files",
            help="Upload 2 or more CSV files. Each file name is used as the specimen label.",
        )
        if not uploaded_files:
            st.info("Upload 2 or more CSV files to begin.")
            return
        if len(uploaded_files) < 2:
            st.info(
                f"You have uploaded {len(uploaded_files)} file. Batch Compare needs 2 or "
                "more. To analyze a single file, use Single File mode."
            )
            return

        # The file name is the specimen label, so the names must be different.
        names = [uploaded_file.name for uploaded_file in uploaded_files]
        duplicate_names = sorted({name for name in names if names.count(name) > 1})
        if duplicate_names:
            shown_names = ", ".join(escape_markdown(name) for name in duplicate_names)
            st.error(
                f"Some uploaded files have the same name: {shown_names}. The file name "
                "is used as the specimen label, so please remove one of them or rename "
                "the file and upload it again."
            )
            return

        st.success(f"{len(uploaded_files)} files uploaded.")

    # ---- Step 2: shared columns and units ----
    with keyed_container("ui-card-shared"):
        st.header("2. Shared columns and units")
        st.write(
            "Every file must contain these two columns, and their values must be in "
            "these units."
        )
        force_left, force_right = st.columns([2, 1])
        with force_left:
            force_column = st.text_input(
                "Force column name",
                value=DEFAULT_FORCE_COLUMN,
                key="batch_force_column",
                help="The force column name used in every file. It must match exactly.",
            ).strip()
        with force_right:
            force_unit = unit_choice(
                "Force unit",
                "The unit of the values in the force column: N, kN or lbf.",
                FORCE_TO_N,
                "batch_force_unit",
            )

        extension_left, extension_right = st.columns([2, 1])
        with extension_left:
            extension_column = st.text_input(
                "Extension column name",
                value=DEFAULT_EXTENSION_COLUMN,
                key="batch_extension_column",
                help="The extension column name used in every file. It must match exactly.",
            ).strip()
        with extension_right:
            extension_unit = unit_choice(
                "Extension unit",
                "The unit of the values in the extension column: mm, cm or in.",
                LENGTH_TO_MM,
                "batch_extension_unit",
            )

    # ---- Step 3: each specimen's dimensions ----
    area_texts = []
    gauge_texts = []
    with keyed_container("ui-card-dimensions"):
        st.header("3. Specimen dimensions")
        st.write(
            "Enter the original cross-sectional area (mm²) and the original gauge "
            "length (mm) of each specimen. The file name is the specimen label."
        )
        for index, uploaded_file in enumerate(uploaded_files):
            # The widget keys contain the file name, so if you remove a file the boxes
            # of the other files are cleared instead of moving to the wrong specimen.
            with st.container(border=True):
                st.markdown(f"**Specimen {index + 1}:** {escape_markdown(uploaded_file.name)}")
                area_column, gauge_column = st.columns(2)
                with area_column:
                    area_texts.append(st.text_input(
                        "Original cross-sectional area (mm²)",
                        placeholder="e.g. 20",
                        key=f"batch_area_{index}_{uploaded_file.name}",
                        help="The cross-sectional area before the test, in mm².",
                    ))
                with gauge_column:
                    gauge_texts.append(st.text_input(
                        "Original gauge length (mm)",
                        placeholder="e.g. 50",
                        key=f"batch_gauge_{index}_{uploaded_file.name}",
                        help="The gauge length before the test, in mm.",
                    ))

    # Wait until the shared settings are chosen.
    if not force_column or not extension_column:
        st.info("Enter both column names.")
        return
    if force_column == extension_column:
        st.error("The force column and the extension column must be different columns.")
        return
    if force_unit is None or extension_unit is None:
        st.info("Choose the force unit and the extension unit. The app does not guess them.")
        return

    # ---- Check every file, one by one. Nothing is skipped silently. ----
    errors = []      # (file name, message)
    waiting = []     # file names that still need an area and a gauge length
    specimens = []   # fully checked specimens
    for index, uploaded_file in enumerate(uploaded_files):
        name = uploaded_file.name
        try:
            (force_original, extension_original,
             force_n, extension_mm) = load_specimen_data(
                uploaded_file, force_column, extension_column,
                force_unit, extension_unit,
            )

            if not area_texts[index].strip() or not gauge_texts[index].strip():
                waiting.append(name)
                continue

            area_mm2 = read_positive_number(
                area_texts[index], "Original cross-sectional area (mm²)"
            )
            gauge_length_mm = read_positive_number(
                gauge_texts[index], "Original gauge length (mm)"
            )
        except InputError as error:
            errors.append((name, str(error)))
            continue

        results = calculate_stress_strain(
            force_original, extension_original, force_unit, extension_unit,
            force_n, extension_mm, area_mm2, gauge_length_mm,
        )
        _, max_stress, strain_at_max = find_maximum_row(results)
        specimens.append({
            "name": name,
            "results": results,
            "max_stress": max_stress,
            "strain_at_max": strain_at_max,
            "area_mm2": area_mm2,                 # used in the reports
            "gauge_length_mm": gauge_length_mm,   # used in the reports
        })

    for name, message in errors:
        st.error(f'File "{escape_markdown(name)}" has a problem: {message}')
    if waiting:
        shown_names = ", ".join(escape_markdown(name) for name in waiting)
        st.info(f"Enter the area and gauge length for: {shown_names}.")
    if errors or waiting:
        if errors:
            st.info(
                "Fix the problem(s) above, or remove those files from the upload "
                "list, to see the comparison. The app does not skip or change "
                "files by itself."
            )
        return

    # The data-quality findings of every specimen (used in two tabs below).
    all_findings = [check_data_quality(specimen["results"]) for specimen in specimens]
    specimens_with_warnings = sum(
        1 for findings in all_findings if any(findings.values())
    )

    # ---- The results are grouped into four tabs ----
    tab_comparison, tab_specimens, tab_quality, tab_reports = st.tabs([
        "Comparison", "Specimens and estimates", "Data quality", "Reports",
    ])

    # ---- Tab 1: section 4 ----
    with tab_comparison:
        with keyed_container("ui-card-results"):
            st.header("4. Comparison results")

            graph_column, notes_column = st.columns([3, 2])

            with notes_column:
                st.info(
                    "A comparison is most useful when the specimens and the test "
                    "conditions are comparable (for example the same material, specimen "
                    "shape and size, test speed and temperature). All values are "
                    "estimates based on the uploaded data, not verified material "
                    "properties."
                )
                st.caption(
                    f"Units used: force {force_unit} → N (1 {force_unit} = "
                    f"{format_number(FORCE_TO_N[force_unit])} N); extension "
                    f"{extension_unit} → mm (1 {extension_unit} = "
                    f"{format_number(LENGTH_TO_MM[extension_unit])} mm). "
                    "Area and gauge length are entered directly in mm² and mm. "
                    "Stress is in MPa, strain in percent."
                )
                with st.expander("How to read the results"):
                    st.markdown(
                        "- Each dot on the combined graph marks the maximum-stress "
                        "point of its curve, in the color of that curve. The maximum is "
                        "only the highest calculated value in each file (the first "
                        "matching row is used if it repeats).\n"
                        "- If there are more specimens than curve colors, the colors "
                        "repeat and the line style changes (dashed, dash-dot, dotted).\n"
                        "- Young's modulus and yield strength are estimated only for "
                        "specimens where you enter an elastic strain range (section 5).\n"
                        "- An empty number cell in the summary table means \"not "
                        "estimated\". The two status columns give the reason."
                    )
                show_quality_status(
                    specimens_with_warnings > 0,
                    f"Data quality: {specimens_with_warnings} of {len(specimens)} "
                    "specimens have at least one warning. Open the Data quality tab "
                    "to review them.",
                    "Data quality: none of the 3 checks found anything to review in "
                    "any specimen.",
                )

                # One resolution choice applies to every graph download in this mode.
                st.subheader("Graph download resolution")
                png_dpi = choose_png_resolution(
                    "batch_png_resolution",
                    "This resolution is used for every graph download button in this "
                    "mode (the combined graph and each specimen graph).",
                )

            with graph_column:
                st.subheader("Combined graph")
                combined_figure = make_batch_figure(specimens)
                show_graph(
                    combined_figure,
                    "Download combined graph (PNG)",
                    "batch_combined_stress_strain_curves.png",
                    "batch_combined_graph_download",
                    png_dpi,
                )

        # The summary table needs the elastic ranges entered in section 5 (in the
        # next tab), so it is filled in LATER in the script, but it still appears here.
        with keyed_container("ui-card-summary"):
            st.subheader("Summary table")
            summary_area = st.container()

    # ---- Tab 2: section 5 ----
    analyses = []           # one analysis per specimen, in upload order
    specimen_figures = []   # the graph of each specimen, in upload order (used in the reports)
    range_texts = []        # (minimum, maximum) typed for each specimen
    with tab_specimens:
        with keyed_container("ui-card-specimens-intro"):
            st.header("5. Individual specimen graphs and estimates")
            st.write(
                "Each specimen has its own graph. Look at the graph, then optionally "
                "enter the elastic strain range (%) of the straight (linear) part of "
                "that specimen's curve in the two boxes below it. The range applies to "
                "that specimen only, and the app does **not** choose it for you. If "
                "both boxes are blank, the specimen is still compared by its maximum "
                "stress."
            )
            st.caption(
                f"The {MAXIMUM_MARKER_NAME} circle marks each specimen's maximum-stress "
                "point, and the curve color matches the combined graph. The dashed "
                f"{YIELD_COLOR_NAME} offset line and the {YIELD_COLOR_NAME} diamond (the "
                "yield point) are drawn only when a valid yield estimate exists for that "
                "specimen. These estimates are based on the elastic range you select and "
                "on the uploaded data. They are not verified material properties. The "
                "sample CSV is synthetic practice data, not real test data."
            )

        for position, specimen in enumerate(specimens):
            with keyed_container(f"ui-specimen-{position}"):
                st.subheader(f"Specimen {position + 1}: {escape_markdown(specimen['name'])}")

                graph_column, side_column = st.columns([3, 2])

                with graph_column:
                    # The graph is drawn into this container after the elastic range
                    # for THIS specimen is known, but it still appears above the
                    # range boxes.
                    graph_area = st.container()

                    st.markdown("**Elastic strain range for this specimen (optional)**")
                    range_left, range_right = st.columns(2)
                    with range_left:
                        min_text = st.text_input(
                            "Minimum engineering strain (%)",
                            placeholder="e.g. 0",
                            key=f"batch_min_strain_{position}_{specimen['name']}",
                            help=(
                                "Strain (in percent) where the linear part of this "
                                "specimen's curve starts. Leave both boxes blank to skip."
                            ),
                        )
                    with range_right:
                        max_text = st.text_input(
                            "Maximum engineering strain (%)",
                            placeholder="e.g. 0.4",
                            key=f"batch_max_strain_{position}_{specimen['name']}",
                            help=(
                                "Strain (in percent) where the linear part of this "
                                "specimen's curve ends. Leave both boxes blank to skip."
                            ),
                        )
                range_texts.append((min_text, max_text))

                analysis = analyze_specimen_range(specimen["results"], min_text, max_text)
                analyses.append(analysis)

                with side_column:
                    show_metric_cards(
                        [
                            (
                                "Maximum engineering stress",
                                f"{specimen['max_stress']:.2f} MPa",
                            ),
                            (
                                "Strain at maximum stress",
                                f"{specimen['strain_at_max']:.2f} %",
                            ),
                        ],
                        accent="crimson",
                        stacked=True,
                    )
                    show_specimen_estimates(analysis)

                with graph_area:
                    specimen_figure = make_figure(
                        specimen["results"],
                        f"Specimen {position + 1}: {specimen['name']}",
                        color_for(position),
                        analysis["yield_result"],
                    )
                    specimen_figures.append(specimen_figure)
                    show_graph(
                        specimen_figure,
                        "Download this graph (PNG)",
                        specimen_png_name(position, specimen["name"]),
                        f"specimen_graph_download_{position}",
                        png_dpi,
                    )
                    if analysis["yield_result"] is None:
                        st.caption(
                            "The 0.2% offset line and the estimated yield point are "
                            "drawn only when a valid yield estimate exists for this "
                            "specimen. " + graph_marker_caption(with_yield=False)
                        )
                    else:
                        st.caption(graph_marker_caption(with_yield=True))

    # ---- Fill in the summary table (now that every elastic range is known) ----
    with summary_area:
        summary = build_batch_summary(specimens, analyses)
        st.dataframe(
            summary,
            hide_index=True,
            column_config={
                SUMMARY_MAX_STRESS: st.column_config.NumberColumn(format="%.2f"),
                SUMMARY_STRAIN_AT_MAX: st.column_config.NumberColumn(format="%.2f"),
                SUMMARY_RANGE_MIN: st.column_config.NumberColumn(format="%g"),
                SUMMARY_RANGE_MAX: st.column_config.NumberColumn(format="%g"),
                SUMMARY_POINTS: st.column_config.NumberColumn(format="%d"),
                SUMMARY_MODULUS: st.column_config.NumberColumn(format="%.2f"),
                SUMMARY_MODULUS_STATUS: st.column_config.TextColumn(width="large"),
                SUMMARY_YIELD_STRESS: st.column_config.NumberColumn(format="%.2f"),
                SUMMARY_YIELD_STRAIN: st.column_config.NumberColumn(format="%.2f"),
                SUMMARY_YIELD_STATUS: st.column_config.TextColumn(width="large"),
            },
        )
        st.caption(
            "The table shows 2 decimal places. The downloaded CSV keeps the full "
            "calculated values. The full reason for a missing estimate is shown in "
            "section 5. These estimates are based on your selected ranges and the "
            "uploaded data. They are not verified material properties."
        )

        st.download_button(
            label="Download summary table (CSV)",
            data=summary.to_csv(index=False).encode("utf-8"),
            file_name="batch_summary.csv",
            mime="text/csv",
            key="batch_summary_download",
            help="Downloads the summary table as a CSV file.",
        )

    # ---- Tab 3: section 6 (warnings only) ----
    with tab_quality:
        with keyed_container("ui-card-quality"):
            st.header("6. Data quality checks")
            st.write(
                "These checks look at the converted values (N and mm) of each file. They "
                "are **warnings for you to review, not proof that the data is invalid**. "
                "The app never deletes, reorders, zero-corrects or smooths your data, and "
                "every row is used in the graphs and summary."
            )
            st.caption(
                "Row numbers are data rows: data row 1 is the first row under the CSV "
                "header (line 2 of the file)."
            )
            for specimen, findings in zip(specimens, all_findings):
                checks_with_warnings = sum(1 for found in findings.values() if found)
                with st.expander(
                    f"{escape_markdown(specimen['name'])}: "
                    f"{checks_with_warnings} of 3 checks have warnings"
                ):
                    show_quality_check_items(findings)

    # ---- Tab 4: section 7 ----
    with tab_reports:
        with keyed_container("ui-card-reports"):
            st.header("7. PDF and Word reports")
            st.write(
                "Create a PDF report or an editable Word report with a summary page "
                "(comparison table and combined graph) and one section for every "
                "specimen. Each specimen section has its dimensions, maximum stress, "
                "elastic range, Young's modulus and yield results (or the reason they "
                "are not available), its graph, and its data quality findings."
            )
            st.caption(
                "The reports are created in memory from the results shown on this page, "
                "and nothing is saved on your computer except the files you download. "
                "They are based on the uploaded data and the elastic strain ranges you "
                "entered. They are not certified test reports or verified "
                "material-property certificates. The sample CSV is synthetic practice data."
            )

            signature = make_signature(
                "batch",
                [
                    (uploaded_file.name, file_fingerprint(uploaded_file))
                    for uploaded_file in uploaded_files
                ],
                force_column, extension_column, force_unit, extension_unit,
                [(area.strip(), gauge.strip()) for area, gauge in zip(area_texts, gauge_texts)],
                [(low.strip(), high.strip()) for low, high in range_texts],
            )

            def build_content():
                return build_batch_report_content(
                    specimens, analyses, specimen_figures, combined_figure,
                    force_column, extension_column, force_unit, extension_unit,
                )

            show_report_downloads(
                signature, build_content, "batch",
                "batch_stress_strain_report.pdf", "batch_stress_strain_report.docx",
            )


# ---------------------------------------------------------------------------
# The page
# ---------------------------------------------------------------------------

def main():
    st.set_page_config(
        page_title="Stress-Strain Curve Analyzer",
        page_icon="📈",
        layout="wide",
    )
    load_styles()

    # Everything sits inside one keyed container, so styles.css can keep the
    # content at a comfortable width on very wide screens.
    with keyed_container("ui-shell"):
        show_hero()

        with keyed_container("ui-mode-bar"):
            mode = st.radio(
                "Mode",
                [MODE_SINGLE, MODE_BATCH],
                horizontal=True,
                key="app_mode",
                help=(
                    "Single File analyzes one test. Batch Compare overlays several "
                    "tests on one graph."
                ),
            )

        with st.expander("Quick guide and formulas"):
            st.markdown(
                "**How to use this app**\n\n"
                "1. Choose **Single File** (one test) or **Batch Compare** (several tests).\n"
                "2. Upload your CSV file(s), then choose the columns and the unit of every value.\n"
                "3. Enter the original cross-sectional area and gauge length of each specimen.\n"
                "4. Use the tabs under the setup cards. Review the maximum stress and the "
                "graph, and optionally enter an elastic strain range to estimate Young's "
                "modulus and the 0.2% offset yield strength.\n"
                "5. Check the data-quality warnings, then download PNG graphs, CSV tables, "
                "and PDF or Word reports.\n\n"
                "**Formulas**\n\n"
                "- Engineering stress (MPa) = force (N) ÷ original cross-sectional area (mm²)\n"
                "- Engineering strain = extension (mm) ÷ original gauge length (mm); "
                "shown as a fraction and in percent (× 100)\n"
                "- Young's modulus = slope of a least-squares line through stress versus "
                "strain in the elastic range you choose (slope in MPa ÷ 1000 = GPa)\n"
                "- 0.2% offset yield strength = stress where a line with that slope, "
                "shifted by 0.002 strain, meets the measured curve (interpolated between "
                "two measured points, never extrapolated)\n\n"
                "**Graph markers**\n\n"
                f"- {MAXIMUM_MARKER_NAME.capitalize()} circle: maximum-stress point\n"
                f"- Dashed {YIELD_COLOR_NAME} line and {YIELD_COLOR_NAME} diamond: "
                "0.2% offset line and estimated yield point"
            )

        if mode == MODE_SINGLE:
            run_single_file_mode()
        else:
            run_batch_mode()


main()