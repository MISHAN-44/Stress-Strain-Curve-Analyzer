"""
Stress-Strain-Curve-Analyzer - Streamlit app (materials data analysis dashboard)

Run it with:   python -m streamlit run app.py

Single File mode - choose a graph mode after uploading a CSV file:
  1. Engineering stress-strain analysis from force and extension (or, only after
     you confirm it, from a position/crosshead column).
  2. Stress vs strain from MEASURED stress and strain columns (units are converted).
  3. Force vs extension   4. Force vs position   5. Force vs time
  6. Custom X-Y plot (any two numeric columns).
  Modes 1 and 2 offer Young's modulus and 0.2% offset yield estimates from an
  elastic range that YOU choose. Modes 3 to 6 only plot the chosen columns.
Batch Compare mode - several force/extension files on one graph.

Units: a unit is only SUGGESTED when a column header states it (for example
Force_N or Extension (mm)). You can always change it; if no unit is stated you
must choose one. Raw values are never changed, sorted, smoothed or invented.
Only completely empty rows at the very END of a CSV are removed (with a notice).
The sample CSV is synthetic practice data, not real material data.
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
STRAIN_TOLERANCE_PERCENT = 1e-9   # makes strain-range edges truly inclusive

# ---------------------------------------------------------------------------
# Units: how many base units ONE of the unit equals
# (force N, length mm, time s, stress MPa, strain fraction)
# ---------------------------------------------------------------------------
FORCE_TO_N = {"N": 1.0, "kN": 1000.0, "lbf": 4.4482216152605}
LENGTH_TO_MM = {"mm": 1.0, "cm": 10.0, "in": 25.4}
AREA_TO_MM2 = {"mm²": 1.0, "cm²": 100.0, "in²": 645.16}
TIME_TO_S = {"s": 1.0, "ms": 0.001, "min": 60.0, "h": 3600.0}
STRESS_TO_MPA = {"MPa": 1.0, "Pa": 1e-6, "GPa": 1000.0}
STRAIN_TO_FRACTION = {"fraction": 1.0, "percent (%)": 0.01}
STRAIN_TO_PERCENT = {"fraction": 100.0, "percent (%)": 1.0}
UNIT_TABLES = {
    "force": FORCE_TO_N, "length": LENGTH_TO_MM, "time": TIME_TO_S,
    "stress": STRESS_TO_MPA, "strain": STRAIN_TO_FRACTION,
}
ALL_UNITS = [unit for table in UNIT_TABLES.values() for unit in table]
OTHER_UNIT = "Other (no conversion)"
ROLE_UNIT_OPTIONS = {
    "force": list(FORCE_TO_N), "extension": list(LENGTH_TO_MM),
    "position": list(LENGTH_TO_MM), "time": list(TIME_TO_S),
    "stress": list(STRESS_TO_MPA), "strain": list(STRAIN_TO_FRACTION),
    "custom": ALL_UNITS + [OTHER_UNIT],
}
ROLE_NAMES = {
    "force": "Force", "extension": "Extension", "position": "Position",
    "time": "Time", "stress": "Stress", "strain": "Strain",
}
UNIT_SYMBOLS = {"percent (%)": "%", OTHER_UNIT: ""}

# Words that name a unit in a header (lower case). Only explicit units are suggested.
UNIT_ALIASES = {
    "N": ("n", "newton", "newtons"),
    "kN": ("kn", "kilonewton", "kilonewtons"),
    "lbf": ("lbf", "poundforce", "pound-force"),
    "mm": ("mm", "millimeter", "millimeters", "millimetre", "millimetres"),
    "cm": ("cm", "centimeter", "centimeters", "centimetre", "centimetres"),
    "in": ("in", "inch", "inches"),
    "s": ("s", "sec", "secs", "second", "seconds"),
    "ms": ("ms", "msec", "millisecond", "milliseconds"),
    "min": ("min", "mins", "minute", "minutes"),
    "h": ("h", "hr", "hrs", "hour", "hours"),
    "MPa": ("mpa", "megapascal", "megapascals"),
    "Pa": ("pa", "pascal", "pascals"),
    "GPa": ("gpa", "gigapascal", "gigapascals"),
    "percent (%)": ("%", "percent", "pct", "perc"),
    "fraction": ("fraction", "mm/mm", "m/m", "in/in", "ratio", "dimensionless", "unitless"),
}
ALIAS_TO_UNIT = {a: u for u, aliases in UNIT_ALIASES.items() for a in aliases}

# Words in a header that suggest what a column measures. ("Displacement" is left
# out on purpose: it can mean position or extension.)
ROLE_KEYWORDS = {
    "force": ("force", "load"),
    "extension": ("extension", "elongation", "extensometer"),
    "position": ("position", "crosshead", "stroke"),
    "time": ("time", "elapsed"),
    "stress": ("stress",),
    "strain": ("strain",),
}

OFFSET_STRAIN_FRACTION = 0.002   # the 0.2 % offset as a strain FRACTION
MAX_ITEMS_SHOWN = 30
MODE_SINGLE = "Single File"
MODE_BATCH = "Batch Compare"

GRAPH_ANALYSIS = "Engineering stress-strain analysis (from force and extension)"
GRAPH_DIRECT = "Stress vs strain (from measured stress and strain columns)"
GRAPH_FORCE_EXTENSION = "Force vs extension"
GRAPH_FORCE_POSITION = "Force vs position"
GRAPH_FORCE_TIME = "Force vs time"
GRAPH_CUSTOM = "Custom X-Y plot"
GRAPH_MODES = [
    GRAPH_ANALYSIS, GRAPH_DIRECT, GRAPH_FORCE_EXTENSION,
    GRAPH_FORCE_POSITION, GRAPH_FORCE_TIME, GRAPH_CUSTOM,
]
GRAPH_MODE_HELP = {
    GRAPH_ANALYSIS: (
        "Calculates engineering stress and strain from force and extension, using the "
        "specimen's original area and gauge length. A position (crosshead) column can "
        "be used instead, but only after you confirm it is appropriate. Young's "
        "modulus and the 0.2% offset yield strength can be estimated."
    ),
    GRAPH_DIRECT: (
        "Use this when your file already contains engineering stress and engineering "
        "strain. The app only converts their units. It does not recalculate them from "
        "force and extension, and no specimen dimensions are needed. Young's modulus "
        "and the 0.2% offset yield strength can be estimated."
    ),
    GRAPH_FORCE_EXTENSION: (
        "Plots force against extension exactly as stored in the file. No stress or "
        "strain is calculated, so modulus and yield estimates are not available."
    ),
    GRAPH_FORCE_POSITION: (
        "Plots force against position (for example crosshead position). Position is "
        "not extension, so it is plotted as position. No stress or strain is "
        "calculated, and modulus and yield estimates are not available."
    ),
    GRAPH_FORCE_TIME: (
        "Plots force against time. No stress or strain is calculated, and modulus and "
        "yield estimates are not available."
    ),
    GRAPH_CUSTOM: (
        "Plots any two numeric columns against each other. The axes are labeled with "
        "the names and units you choose, never as stress or strain. Modulus and yield "
        "estimates are not available."
    ),
}
PLOT_MODE_SETTINGS = {
    GRAPH_FORCE_EXTENSION: {"x_role": "extension", "y_role": "force", "stem": "force_vs_extension"},
    GRAPH_FORCE_POSITION: {"x_role": "position", "y_role": "force", "stem": "force_vs_position"},
    GRAPH_FORCE_TIME: {"x_role": "time", "y_role": "force", "stem": "force_vs_time"},
    GRAPH_CUSTOM: {"x_role": "custom", "y_role": "custom", "stem": None},
}
PLOT_STYLES = {"Line": ("-", ""), "Points only": ("none", "o"), "Line with points": ("-", "o")}

SOURCE_EXTENSION = "Extension column (recommended)"
SOURCE_POSITION = "Position column, converted to extension"
POSITION_INCREASES = "Position increases during the test"
POSITION_DECREASES = "Position decreases during the test"
REFERENCE_FIRST = "Position in the first data row"
REFERENCE_MIN = "Smallest position in the file"
REFERENCE_MAX = "Largest position in the file"
REFERENCE_CUSTOM = "A value that I enter"

POSITION_WARNING = (
    "Crosshead position is not specimen extension. It also contains machine, grip and "
    "fixture movement, so strain calculated from it is only an apparent value, and a "
    "Young's modulus estimated from it is usually much too low."
)
POSITION_LIMITATIONS = [
    "Crosshead position (stroke) is how far the machine's moving crosshead has "
    "travelled. It is not the stretch of the specimen's gauge length.",
    "It also contains the deformation of the load frame, load cell, grips and fixtures, "
    "any slipping in the grips, and the parts of the specimen outside the gauge length.",
    "Because of this, strain calculated from position is usually larger than the real "
    "specimen strain, and a Young's modulus estimated from it is usually much lower "
    "than the real modulus (an apparent modulus). Yield estimates are affected too.",
    "Use a direct extension measurement (extensometer, video extensometer or strain "
    "gauge) whenever possible.",
    "Use this conversion only if you know that the position measurement is appropriate "
    "for your purpose. The app cannot check this for you.",
]

NOT_ESTIMATED_NO_RANGE = "Not estimated — no range entered."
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

PNG_RESOLUTIONS = {"Low — 100 DPI": 100, "Standard — 200 DPI": 200, "High — 300 DPI": 300}
DEFAULT_PNG_RESOLUTION = "Standard — 200 DPI"

# ---------------------------------------------------------------------------
# Page design (styles.css sits next to this file)
# ---------------------------------------------------------------------------
STYLES_PATH = Path(__file__).resolve().parent / "styles.css"
_METRIC_IDS = itertools.count(1)

HERO_EYEBROW = "Materials testing · Tensile data analysis"
HERO_TITLE = "Stress-Strain Curve Analyzer"
HERO_LEAD = (
    "Turn tensile-test CSV data into engineering stress-strain curves, maximum-stress "
    "results, Young's modulus and 0.2% offset yield estimates, data-quality checks, "
    "flexible X-Y graphs, and downloadable graphs, tables and reports."
)
HERO_NOTE = (
    "Runs locally on your computer. You choose every elastic range and confirm every "
    "unit: a unit is only suggested when a column header states it. Estimates are not "
    "verified material properties. The sample CSV is synthetic practice data."
)
HERO_CHIPS = [
    "Engineering stress-strain", "Young's modulus", "0.2% offset yield",
    "Custom X-Y plots", "Data-quality checks", "PNG · CSV · PDF · Word",
]
HERO_ART_SVG = (
    '<svg class="app-hero__svg" viewBox="0 0 240 150" xmlns="http://www.w3.org/2000/svg" '
    'aria-hidden="true" focusable="false">'
    '<path d="M20 100 H228 M20 70 H228 M20 40 H228 M60 10 V130 M100 10 V130 M140 10 V130 '
    'M180 10 V130" fill="none" stroke="rgba(255,255,255,0.10)" stroke-width="1"/>'
    '<path d="M20 10 V130 H228" fill="none" stroke="rgba(255,255,255,0.55)" '
    'stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"/>'
    '<line x1="34" y1="130" x2="86" y2="33" stroke="#FFB000" stroke-width="2" '
    'stroke-dasharray="5 4" stroke-linecap="round"/>'
    '<path class="app-hero__curve" d="M20 130 L60 56 C72 36 96 28 130 26 C160 25 178 30 '
    '192 46 L200 74" fill="none" stroke="#5FD0C8" stroke-width="3" stroke-linecap="round" '
    'stroke-linejoin="round"/>'
    '<path d="M85 29 L91 35 L85 41 L79 35 Z" fill="#FFB000" stroke="#FFFFFF" stroke-width="1.2"/>'
    '<circle cx="136" cy="25.5" r="5" fill="#E0486E" stroke="#FFFFFF" stroke-width="1.2"/>'
    '</svg>'
)

# ---------------------------------------------------------------------------
# Colors and graph style (charcoal, teal, warm amber; crimson = maximum point)
# ---------------------------------------------------------------------------
PALETTE_CHARCOAL = "#1F2933"
PALETTE_TEAL_DARK = "#0A5C58"
PALETTE_AMBER = "#FFB000"
PALETTE_AMBER_DARK = "#D17A00"
PALETTE_CRIMSON = "#B3123F"

FIGURE_WIDTH = 8.0
FIGURE_BASE_HEIGHT = 5.0
LEGEND_LINE_HEIGHT = 0.25
TITLE_LINE_HEIGHT = 0.25
TITLE_SIZE, LABEL_SIZE, TICK_SIZE, LEGEND_SIZE = 13, 11, 10, 10
TITLE_PAD = 14
TITLE_WRAP_WIDTH = 60
LEGEND_WRAP_WIDTH = 70
MAX_POINT_HEIGHT_FRACTION = 0.70
ANNOTATION_MARGIN = 0.03
YIELD_BOX_TOP = 0.25
YIELD_BOX_LEFT_MIN, YIELD_BOX_LEFT_MAX = 0.25, 0.58

GRAPH_TEXT_COLOR = PALETTE_CHARCOAL
GRAPH_TITLE_COLOR = PALETTE_TEAL_DARK
GRAPH_GRID_COLOR = "#C5CED3"
GRAPH_AXIS_COLOR = "#5B6770"
GRAPH_MARKER_EDGE_COLOR = PALETTE_CHARCOAL
CURVE_COLORS = [
    "#0B7A75", "#2A9BD6", "#3A444D", "#7A3E9D",
    "#6B8F3A", "#8A949C", "#243B8E", "#B35C93",
]
CURVE_LINESTYLES = ["-", "--", "-.", ":"]
MAXIMUM_MARKER_COLOR = PALETTE_CRIMSON
MAXIMUM_BOX_FACE_COLOR = "white"
MAXIMUM_MARKER_NAME = "crimson"
OFFSET_LINE_COLOR = PALETTE_AMBER_DARK
YIELD_MARKER_COLOR = PALETTE_AMBER
YIELD_BOX_FACE_COLOR = "#FFF6E0"
YIELD_COLOR_NAME = "amber"

# ---------------------------------------------------------------------------
# Report settings (PDF: inches and points; Word: colors without '#')
# ---------------------------------------------------------------------------
REPORT_GRAPH_DPI = 200
PAGE_WIDTH, PAGE_HEIGHT = 8.27, 11.69
MARGIN_LEFT = MARGIN_RIGHT = 0.8
MARGIN_TOP, MARGIN_BOTTOM = 1.0, 1.15
CONTENT_WIDTH = PAGE_WIDTH - MARGIN_LEFT - MARGIN_RIGHT
CONTENT_BOTTOM = PAGE_HEIGHT - MARGIN_BOTTOM
HEADER_TEXT_Y, HEADER_RULE_Y = 0.5, 0.78
FOOTER_RULE_Y = PAGE_HEIGHT - 0.95
FONT_TITLE, FONT_HEADING, FONT_SUBHEADING = 19, 13, 10.5
FONT_BODY, FONT_TABLE, FONT_SMALL = 9, 7.5, 7.5
LINE_SPACING = 1.35
CELL_PADDING = 0.05
WRAP_SAFETY = 0.96
MIN_IMAGE_SHARE = 0.80

COLOR_TEXT = PALETTE_CHARCOAL
COLOR_ACCENT = PALETTE_TEAL_DARK
COLOR_GRAY = "#59646E"
COLOR_WARNING = "#8A4B00"
COLOR_OK = "#0B6B5C"
COLOR_RULE = "#8FA7A9"
FILL_HEADER = "#D9ECEA"
FILL_NOTE = "#EEF4F3"
EDGE_NOTE = "#7F9C9F"
FILL_SYNTHETIC = "#FFF4DC"
EDGE_SYNTHETIC = "#D98B00"
PDF_TONES = {
    "normal": (FONT_BODY, COLOR_TEXT), "muted": (FONT_SMALL + 0.5, COLOR_GRAY),
    "ok": (FONT_BODY, COLOR_OK), "warning": (FONT_BODY, COLOR_WARNING),
}
PDF_NOTE_COLORS = {"info": (FILL_NOTE, EDGE_NOTE), "synthetic": (FILL_SYNTHETIC, EDGE_SYNTHETIC)}

DOCX_CONTENT_WIDTH_IN = 6.4
DOCX_MAX_IMAGE_HEIGHT_IN = 7.4
DOCX_TEXT = COLOR_TEXT.lstrip("#")
DOCX_ACCENT = COLOR_ACCENT.lstrip("#")
DOCX_GRAY = COLOR_GRAY.lstrip("#")
DOCX_BORDER = EDGE_NOTE.lstrip("#")
DOCX_HEADER_FILL = FILL_HEADER.lstrip("#")
DOCX_LABEL_FILL = FILL_NOTE.lstrip("#")
DOCX_NOTE_FILLS = {"info": FILL_NOTE.lstrip("#"), "synthetic": FILL_SYNTHETIC.lstrip("#")}
DOCX_TONES = {
    "normal": (10, None), "muted": (8.5, DOCX_GRAY),
    "ok": (10, COLOR_OK.lstrip("#")), "warning": (10, COLOR_WARNING.lstrip("#")),
}

REPORT_FOOTER_TEXT = (
    "Based on uploaded data. Not a certified test report or a verified "
    "material-property certificate."
)
SAMPLE_FILE_PREFIX = "sample_tensile_test"
SYNTHETIC_GENERAL_NOTE = (
    "The sample CSV supplied with this app (sample_tensile_test.csv) is synthetic "
    "practice data, not real test data. Results calculated from it are for learning "
    "only and are not real material properties."
)
UNITS_NOTE = (
    "Units were selected or confirmed by the user. The app only suggests a unit when "
    "a column header states it explicitly."
)


class InputError(Exception):
    """A problem with the user's input or file that we can explain simply."""


# ---------------------------------------------------------------------------
# Reading and validating the data
# ---------------------------------------------------------------------------

def text_to_float(text):
    """Turn text into a float. Return None if it is not a plain number."""
    cleaned = str(text).strip()
    if cleaned == "" or "_" in cleaned:   # Python accepts "1_000"; we do not
        return None
    try:
        return float(cleaned)
    except ValueError:
        return None


def remove_empty_trailing_rows(table):
    """Remove rows at the very END where every cell is empty. Returns (table, removed)."""
    row_is_empty = table.apply(lambda column: column.str.strip() == "").all(axis=1)
    keep = len(table)
    while keep > 0 and row_is_empty.iloc[keep - 1]:
        keep -= 1
    removed = len(table) - keep
    if removed:
        table = table.iloc[:keep].reset_index(drop=True)
    return table, removed


def read_uploaded_csv(uploaded_file):
    """Read the CSV as text (every value exactly as written). Returns (table, removed_rows)."""
    try:
        table = pd.read_csv(
            io.BytesIO(uploaded_file.getvalue()), dtype=str, keep_default_na=False,
            skip_blank_lines=False, encoding="utf-8-sig",
        )
    except pd.errors.EmptyDataError:
        raise InputError("The CSV file is empty.")
    except pd.errors.ParserError as error:
        raise InputError(f"The CSV file could not be parsed (check the commas): {error}")
    except UnicodeDecodeError:
        raise InputError("The file is not plain text (UTF-8). Save it as a CSV file and try again.")
    return remove_empty_trailing_rows(table)


def empty_rows_notice(removed_rows, file_name=None):
    """The visible notice for removed, completely empty trailing rows."""
    where = "at the end of the file" if file_name is None else (
        f'at the end of the file "{escape_markdown(file_name)}"'
    )
    return (
        f"Removed {removed_rows} completely empty row(s) {where}. Only empty rows at "
        "the very end are removed. Blank or invalid rows inside the data are never "
        "removed; they are reported as errors."
    )


def convert_cell_to_number(raw_value, column_name, position):
    where = f"data row {position + 1} (line {position + 2} of the CSV file)"
    if pd.isna(raw_value) or str(raw_value).strip() == "":
        raise InputError(f"Column '{column_name}' is blank in {where}.")
    number = text_to_float(raw_value)
    if number is None:
        raise InputError(f"Column '{column_name}' has a non-numeric value ('{raw_value}') in {where}.")
    if not math.isfinite(number):
        raise InputError(f"Column '{column_name}' has a NaN or infinite value ('{raw_value}') in {where}.")
    return number


def read_numeric_column(table, column_name):
    """All values of ONE column as numbers; stops at the first bad row with a clear error."""
    if column_name not in table.columns:
        raise InputError("The chosen column was not found in the CSV file.")
    if len(table) < 2:
        raise InputError(f"The CSV file needs at least 2 data rows, but it has {len(table)}.")
    return [
        convert_cell_to_number(raw, column_name, position)
        for position, raw in enumerate(table[column_name])
    ]


def get_numeric_data(table, first_column, second_column, first_label="force",
                     second_label="extension"):
    """Two columns as lists of numbers."""
    if first_column not in table.columns or second_column not in table.columns:
        raise InputError("The chosen column was not found in the CSV file.")
    if first_column == second_column:
        raise InputError(
            f"The {first_label} column and the {second_label} column must be different columns."
        )
    return read_numeric_column(table, first_column), read_numeric_column(table, second_column)


def find_numeric_columns(table):
    """Split the columns into fully numeric ones and the others (with the reason)."""
    numeric, skipped = [], []
    for column_name in table.columns:
        try:
            read_numeric_column(table, column_name)
            numeric.append(column_name)
        except InputError as error:
            skipped.append((column_name, str(error)))
    return numeric, skipped


def read_positive_number(text, label):
    number = text_to_float(text)
    if number is None:
        raise InputError(f"{label} must be a number, for example 20 or 12.5.")
    if not math.isfinite(number) or number <= 0:
        raise InputError(f"{label} must be a positive, finite number (greater than 0).")
    return number


def read_finite_number(text, label):
    number = text_to_float(text)
    if number is None:
        raise InputError(f"{label} must be a number, for example 0.1 or 0.5.")
    if not math.isfinite(number):
        raise InputError(f"{label} must be a finite number (not NaN or infinity).")
    return number


# ---------------------------------------------------------------------------
# Column headers: suggested units and recommended columns
# ---------------------------------------------------------------------------

def clean_name(text):
    return re.sub(r"\s+", " ", text.replace("_", " ")).strip(" -:")


def split_header(header):
    """Split a header into (name, unit_text): 'Force (N)' or 'Force_N'. unit_text may be None."""
    text = str(header).strip()
    bracket = re.search(r"[\(\[\{]\s*([^\)\]\}]*?)\s*[\)\]\}]\s*$", text)
    if bracket:
        return clean_name(text[: bracket.start()]), bracket.group(1).strip()
    tokens = [token for token in re.split(r"[\s_]+", text) if token]
    if len(tokens) >= 2:
        return clean_name(" ".join(tokens[:-1])), tokens[-1]
    return clean_name(text), None


def unit_from_header(header, allowed_units):
    """The unit the header states explicitly (and that is allowed here), or None."""
    _name, unit_text = split_header(header)
    if not unit_text:
        return None
    unit = ALIAS_TO_UNIT.get(unit_text.lower())
    return unit if unit in allowed_units else None


def header_base_name(header):
    name, unit_text = split_header(header)
    if name and unit_text and unit_text.lower() in ALIAS_TO_UNIT:
        return name
    return clean_name(str(header))


def role_from_header(header):
    """What a column probably measures, or None if the header is unclear or mixed."""
    words = set(re.findall(r"[a-z]+", header_base_name(header).lower()))
    if "true" in words:   # true stress/strain is not engineering stress/strain
        return None
    matches = [role for role, keywords in ROLE_KEYWORDS.items() if words & set(keywords)]
    return matches[0] if len(matches) == 1 else None


def recommend_column(columns, role):
    for column in columns:
        if role_from_header(column) == role:
            return column
    return None


def recommend_custom_axes(columns):
    x_column = next((recommend_column(columns, role) for role in
                     ("time", "extension", "position", "strain")
                     if recommend_column(columns, role)), None)
    y_column = next((recommend_column(columns, role) for role in ("force", "stress")
                     if recommend_column(columns, role)
                     and recommend_column(columns, role) != x_column), None)
    return x_column, y_column


def displacement_hint(columns):
    if any("displacement" in str(column).lower() for column in columns):
        return (
            "A column named 'Displacement' is not recommended automatically, because it "
            "can mean position or extension. Choose it yourself if it is the right measurement."
        )
    return None


def unit_symbol(unit):
    return UNIT_SYMBOLS.get(unit, unit)


def unit_table_for(unit):
    for table in UNIT_TABLES.values():
        if unit in table:
            return table
    return None


def make_key(*parts):
    return "-".join(re.sub(r"[^A-Za-z0-9]+", "-", str(part)).strip("-") for part in parts)


def slugify(text):
    return re.sub(r"[^a-z0-9]+", "_", str(text).lower()).strip("_") or "plot"


# ---------------------------------------------------------------------------
# Unit conversion and calculations
# ---------------------------------------------------------------------------

def convert_values(values, factor, column_name, unit, canonical_unit):
    """Multiply every value by the factor (the original list is not changed)."""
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
    converted = value * factor
    if not math.isfinite(converted) or converted <= 0:
        raise InputError(
            f"{label} ({value:g} {unit}) cannot be converted to a positive, finite "
            f"value in {canonical_unit}."
        )
    return converted


def convert_axis_values(values, data_unit, plot_unit, column_name):
    """Convert plot-axis values from the file's unit to the graph's unit. Returns (values, factor)."""
    table = unit_table_for(data_unit)
    if data_unit == plot_unit or table is None or plot_unit not in table:
        return list(values), 1.0
    factor = table[data_unit] / table[plot_unit]
    return convert_values(values, factor, column_name, data_unit, plot_unit), factor


def calculate_stress_strain(
    force_original, extension_original, force_unit, extension_unit,
    force_n, extension_mm, area_mm2, gauge_length_mm,
    displacement_label="extension", position_mm=None, reference_position_mm=None,
):
    """
    Engineering stress (MPa) = Force (N) / original area (mm^2)
    Engineering strain       = Extension (mm) / original gauge length (mm)
    Engineering strain (%)   = strain * 100
    With a position column, the table also shows the converted position and the
    reference position; "Extension (mm)" is then the extension calculated from them.
    """
    table_columns = {
        f"Original force ({force_unit})": force_original,
        f"Original {displacement_label} ({extension_unit})": extension_original,
        "Force (N)": force_n,
    }
    if position_mm is not None:
        table_columns["Position (mm)"] = position_mm
        table_columns["Reference position (mm)"] = [reference_position_mm] * len(position_mm)
    table_columns["Extension (mm)"] = extension_mm
    results = pd.DataFrame(table_columns)
    results["Engineering stress (MPa)"] = results["Force (N)"] / area_mm2
    results["Engineering strain (dimensionless)"] = results["Extension (mm)"] / gauge_length_mm
    results["Engineering strain (%)"] = results["Engineering strain (dimensionless)"] * 100
    return results


def convert_measured_stress_strain(
    stress_original, strain_original, stress_unit, strain_unit, stress_column, strain_column,
):
    """Results table from MEASURED stress and strain. Only the units are converted."""
    return pd.DataFrame({
        f"Measured stress ({stress_unit})": stress_original,
        f"Measured strain ({strain_unit})": strain_original,
        "Engineering stress (MPa)": convert_values(
            stress_original, STRESS_TO_MPA[stress_unit], stress_column, stress_unit, "MPa"),
        "Engineering strain (dimensionless)": convert_values(
            strain_original, STRAIN_TO_FRACTION[strain_unit], strain_column, strain_unit,
            "a fraction"),
        "Engineering strain (%)": convert_values(
            strain_original, STRAIN_TO_PERCENT[strain_unit], strain_column, strain_unit,
            "percent"),
    })


def find_maximum_row(results):
    """(row label, max stress, strain % there). The FIRST highest row wins."""
    max_row = results["Engineering stress (MPa)"].idxmax()
    return (max_row, results.loc[max_row, "Engineering stress (MPa)"],
            results.loc[max_row, "Engineering strain (%)"])


def reference_position_mm(position_mm, choice, custom_text, position_unit):
    if choice == REFERENCE_FIRST:
        return position_mm[0]
    if choice == REFERENCE_MIN:
        return min(position_mm)
    if choice == REFERENCE_MAX:
        return max(position_mm)
    value = read_finite_number(custom_text, "The reference position")
    reference = value * LENGTH_TO_MM[position_unit]
    if not math.isfinite(reference):
        raise InputError("The reference position is too large to convert to mm.")
    return reference


def position_formula_text(sign):
    if sign > 0:
        return "Extension (mm) = position (mm) − reference position (mm)"
    return "Extension (mm) = reference position (mm) − position (mm)"


# ---------------------------------------------------------------------------
# Young's modulus and 0.2 % offset yield strength
# ---------------------------------------------------------------------------

def select_points_in_range(results, min_percent, max_percent):
    """Rows whose strain (%) is inside the range (both ends included)."""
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
            f"Only {len(selected)} data point(s) fall inside this range. At least 2 are "
            f"needed. Strain in your data goes from {strain_percent.min():.4g} % to "
            f"{strain_percent.max():.4g} %."
        )
    if selected["Engineering strain (dimensionless)"].nunique() < 2:
        raise InputError(
            "The points inside this range all have the same strain value. "
            "At least 2 different strain values are needed."
        )
    return selected


def calculate_slope(x_values, y_values):
    """Slope of the least-squares line: sum((x-mx)(y-my)) / sum((x-mx)^2)."""
    count = len(x_values)
    mean_x = sum(x_values) / count
    mean_y = sum(y_values) / count
    top = sum((x - mean_x) * (y - mean_y) for x, y in zip(x_values, y_values))
    bottom = sum((x - mean_x) ** 2 for x in x_values)
    return top / bottom


def percent_to_fraction(percent):
    return percent / 100.0


def estimate_offset_yield(results, selected, modulus_mpa):
    """
    0.2 % offset yield strength. Offset line: stress = E * (strain - 0.002), with
    stress and E in MPa and strain as a FRACTION. Starting after the elastic range
    (in file order), find the first row on or below the line and interpolate in a
    straight line between it and the row before it. Nothing is extrapolated,
    sorted, smoothed or changed. Raises InputError with the reason if impossible.
    """
    if not math.isfinite(modulus_mpa) or modulus_mpa <= 0:
        raise InputError(
            "The estimated Young's modulus is zero or negative, so an offset line cannot "
            "be drawn. Choose an elastic strain range in section 5 that covers the "
            "straight, rising part of the curve."
        )
    strain_fraction = [percent_to_fraction(p) for p in results["Engineering strain (%)"].tolist()]
    stress_mpa = results["Engineering stress (MPa)"].tolist()
    row_count = len(results)

    last_fit_position = int(selected.index.max())
    if last_fit_position >= row_count - 1:
        raise InputError(
            "The selected elastic range reaches the last data row, so there are no "
            "measured points after it. Choose an elastic range that ends earlier."
        )
    height_above_line = [
        stress - modulus_mpa * (strain - OFFSET_STRAIN_FRACTION)
        for stress, strain in zip(stress_mpa, strain_fraction)
    ]
    if height_above_line[last_fit_position] <= 0:
        raise InputError(
            f"At the last data row of your elastic range (data row {last_fit_position + 1}), "
            "the measured curve is already on or below the 0.2% offset line, so the "
            "crossing would lie inside or before the range. Check that the range covers "
            "only the straight part of the curve."
        )
    crossing_position = None
    for position in range(last_fit_position + 1, row_count):
        if height_above_line[position] <= 0:
            crossing_position = position
            break
    if crossing_position is None:
        raise InputError(
            "After the selected elastic range, the measured curve never falls to the 0.2% "
            "offset line. This can happen if the test stopped before yielding, if the "
            "specimen broke before 0.2% plastic strain, or if the elastic range gave a "
            "low modulus. No value is shown, because the app does not extrapolate "
            "beyond the measured data."
        )
    before, after = crossing_position - 1, crossing_position
    if strain_fraction[after] <= strain_fraction[before]:
        raise InputError(
            f"The strain does not increase between data row {before + 1} and data row "
            f"{after + 1}, which are the rows around the crossing. The crossing cannot be "
            "interpolated reliably. Please check the data (see the data quality checks) "
            "and your elastic range."
        )
    gap_before = height_above_line[before]
    gap_after = height_above_line[after]
    share = gap_before / (gap_before - gap_after)
    yield_strain_fraction = strain_fraction[before] + share * (
        strain_fraction[after] - strain_fraction[before])
    yield_stress_mpa = stress_mpa[before] + share * (stress_mpa[after] - stress_mpa[before])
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
        "before_row": before + 1,
        "after_row": after + 1,
    }


def first_sentence(text):
    end = text.find(". ")
    return text if end == -1 else text[: end + 1]


def analyze_specimen_range(results, min_text, max_text):
    """
    Modulus and yield for ONE specimen from the typed elastic range. Expected input
    problems never raise. Returns a dict with range_state ("none", "one_value",
    "invalid" or "ok"), range_problem, modulus, yield_result and yield_problem.
    """
    analysis = {
        "range_state": "none", "range_problem": None, "modulus": None,
        "yield_result": None, "yield_problem": None,
    }
    min_blank, max_blank = not min_text.strip(), not max_text.strip()
    if min_blank and max_blank:
        return analysis
    if min_blank or max_blank:
        entered = "minimum" if max_blank else "maximum"
        analysis["range_state"] = "one_value"
        analysis["range_problem"] = (
            f"Only the {entered} strain was entered. Enter both the minimum and the "
            "maximum strain, or clear both boxes."
        )
        return analysis
    try:
        min_percent = read_finite_number(min_text, "Minimum engineering strain (%)")
        max_percent = read_finite_number(max_text, "Maximum engineering strain (%)")
        selected = select_points_in_range(results, min_percent, max_percent)
    except InputError as error:
        analysis["range_state"] = "invalid"
        analysis["range_problem"] = str(error)
        return analysis
    slope_mpa = calculate_slope(
        selected["Engineering strain (dimensionless)"].tolist(),
        selected["Engineering stress (MPa)"].tolist(),
    )
    analysis["range_state"] = "ok"
    analysis["modulus"] = {
        "selected": selected, "modulus_mpa": slope_mpa, "modulus_gpa": slope_mpa / 1000,
        "min_percent": min_percent, "max_percent": max_percent,
    }
    try:
        analysis["yield_result"] = estimate_offset_yield(results, selected, slope_mpa)
    except InputError as error:
        analysis["yield_problem"] = str(error)
    return analysis


def modulus_status_text(analysis):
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
    state = analysis["range_state"]
    if state == "none":
        return NOT_ESTIMATED_NO_RANGE
    if state in ("one_value", "invalid"):
        return "Not estimated — no valid elastic range."
    if analysis["yield_result"] is None:
        return f"Not estimated — {first_sentence(analysis['yield_problem'])}"
    return "Estimated"


def modulus_summary_text(analysis):
    if analysis["range_state"] == "ok":
        modulus = analysis["modulus"]
        text = f"{modulus['modulus_gpa']:.2f} GPa ({len(modulus['selected'])} data points)"
        if modulus["modulus_gpa"] <= 0:
            text += ". Warning: the fitted slope is zero or negative."
        return text
    return modulus_status_text(analysis)


def yield_summary_text(analysis):
    yield_result = analysis["yield_result"]
    if yield_result is not None:
        return f"{yield_result['stress_mpa']:.2f} MPa at {yield_result['strain_percent']:.2f} %"
    return yield_status_text(analysis)


def build_batch_summary(specimens, analyses):
    """Batch summary table, one row per file in upload order (full precision)."""
    rows = []
    for specimen, analysis in zip(specimens, analyses):
        modulus = analysis["modulus"]
        yield_result = analysis["yield_result"]
        rows.append({
            SUMMARY_FILE: specimen["name"],
            SUMMARY_MAX_STRESS: specimen["max_stress"],
            SUMMARY_STRAIN_AT_MAX: specimen["strain_at_max"],
            SUMMARY_RANGE_MIN: modulus["min_percent"] if modulus else math.nan,
            SUMMARY_RANGE_MAX: modulus["max_percent"] if modulus else math.nan,
            SUMMARY_POINTS: len(modulus["selected"]) if modulus else math.nan,
            SUMMARY_MODULUS: modulus["modulus_gpa"] if modulus else math.nan,
            SUMMARY_MODULUS_STATUS: modulus_status_text(analysis),
            SUMMARY_YIELD_STRESS: yield_result["stress_mpa"] if yield_result else math.nan,
            SUMMARY_YIELD_STRAIN: yield_result["strain_percent"] if yield_result else math.nan,
            SUMMARY_YIELD_STATUS: yield_status_text(analysis),
        })
    summary = pd.DataFrame(rows)
    summary[SUMMARY_POINTS] = summary[SUMMARY_POINTS].astype("Int64")
    return summary


# ---------------------------------------------------------------------------
# Data quality checks (they only READ the values; row numbers are 1-based data rows)
# ---------------------------------------------------------------------------
CHECK_KEYS = ("duplicate_groups", "repeated_groups", "decrease_rows")


def find_repeated_groups(values):
    rows_by_value = {}
    for position, value in enumerate(values):
        rows_by_value.setdefault(value, []).append(position + 1)
    return [rows for rows in rows_by_value.values() if len(rows) > 1]


def find_decreases(values):
    return [p + 1 for p in range(1, len(values)) if values[p] < values[p - 1]]


def format_row_list(rows):
    text = ", ".join(str(row) for row in rows[:MAX_ITEMS_SHOWN])
    if len(rows) > MAX_ITEMS_SHOWN:
        text += f", ... and {len(rows) - MAX_ITEMS_SHOWN} more"
    return text


def format_row_groups(groups):
    text = ", ".join(
        "(" + ", ".join(str(row) for row in group) + ")" for group in groups[:MAX_ITEMS_SHOWN]
    )
    if len(groups) > MAX_ITEMS_SHOWN:
        text += f", ... and {len(groups) - MAX_ITEMS_SHOWN} more group(s)"
    return text


def check_data_quality_values(first_values, second_values, first_text, second_text, scope_text):
    """The three checks for a pair of columns ('second' is expected to go up)."""
    return {
        "duplicate_groups": find_repeated_groups(list(zip(first_values, second_values))),
        "repeated_groups": find_repeated_groups(second_values),
        "decrease_rows": find_decreases(second_values),
        "first_text": first_text, "second_text": second_text, "scope_text": scope_text,
    }


def check_data_quality(results):
    return check_data_quality_values(
        results["Force (N)"].tolist(), results["Extension (mm)"].tolist(),
        "force", "extension", "the converted values (N and mm)",
    )


def count_check_warnings(findings):
    return sum(1 for key in CHECK_KEYS if findings[key])


def quality_check_messages(findings):
    """Three messages: (title, has_warning, message). Pages and reports share them."""
    first = findings.get("first_text", "force")
    second = findings.get("second_text", "extension")
    messages = []

    title = f"Check 1: exact duplicate {first}-{second} pairs"
    groups = findings["duplicate_groups"]
    if not groups:
        messages.append((title, False,
                         f"None found. No two rows have exactly the same {first} and {second}."))
    else:
        rows = sorted(row for group in groups for row in group)
        messages.append((title, True,
            f"{len(rows)} rows affected, in {len(groups)} group(s) of identical "
            f"{first}-{second} pairs.\n\nData rows: {format_row_list(rows)}\n\n"
            f"Rows that are identical to each other: {format_row_groups(groups)}"))

    title = f"Check 2: repeated {second} values"
    groups = findings["repeated_groups"]
    if not groups:
        messages.append((title, False, f"None found. Every row has a different {second} value."))
    else:
        rows = sorted(row for group in groups for row in group)
        messages.append((title, True,
            f"{len(rows)} rows affected, sharing {len(groups)} repeated {second} value(s). "
            "The rows do not have to be next to each other. A duplicate pair from check 1 "
            f"also appears here.\n\nData rows: {format_row_list(rows)}\n\n"
            f"Rows with the same {second}: {format_row_groups(groups)}"))

    title = f"Check 3: {second} decreases from one row to the next"
    rows = findings["decrease_rows"]
    if not rows:
        messages.append((title, False,
                         f"None found. The {second} never goes down from one row to the next."))
    else:
        messages.append((title, True,
            f"{len(rows)} row(s) affected. In each of these rows the {second} is lower than "
            f"in the row just before it.\n\nData rows: {format_row_list(rows)}"))
    return messages


def show_quality_check_items(findings):
    for title, has_warning, message in quality_check_messages(findings):
        st.markdown(f"**{title}**")
        (st.warning if has_warning else st.success)(message)


# ---------------------------------------------------------------------------
# Graphs (the same figure is shown, downloaded as PNG and placed in the reports)
# ---------------------------------------------------------------------------

def color_for(position):
    return CURVE_COLORS[position % len(CURVE_COLORS)]


def linestyle_for(position):
    return CURVE_LINESTYLES[(position // len(CURVE_COLORS)) % len(CURVE_LINESTYLES)]


def graph_text(text, width):
    return textwrap.fill(text, width).replace("$", r"\$")


def safe_label(text):
    return str(text).replace("$", r"\$")


def figure_size(legend_lines, title_lines=1):
    height = (FIGURE_BASE_HEIGHT + LEGEND_LINE_HEIGHT * legend_lines
              + TITLE_LINE_HEIGHT * max(title_lines - 1, 0))
    return (FIGURE_WIDTH, height)


def style_axis(axis, title, x_label="Engineering strain (%)", y_label="Engineering stress (MPa)"):
    axis.set_xlabel(x_label, fontsize=LABEL_SIZE, color=GRAPH_TEXT_COLOR)
    axis.set_ylabel(y_label, fontsize=LABEL_SIZE, color=GRAPH_TEXT_COLOR)
    axis.set_title(title, fontsize=TITLE_SIZE, pad=TITLE_PAD, color=GRAPH_TITLE_COLOR)
    axis.tick_params(labelsize=TICK_SIZE, colors=GRAPH_TEXT_COLOR)
    axis.grid(True, color=GRAPH_GRID_COLOR, linewidth=0.8, alpha=0.9)
    for spine in axis.spines.values():
        spine.set_color(GRAPH_AXIS_COLOR)


def place_legend_below(axis):
    axis.legend(loc="upper center", bbox_to_anchor=(0.5, -0.20), frameon=False,
                fontsize=LEGEND_SIZE, labelcolor=GRAPH_TEXT_COLOR)


def add_highest_annotation(axis, x_values, x_at_max, y_max, text):
    """White box in the empty band above the curve (upper-left or upper-right), with an arrow."""
    bottom, top = axis.get_ylim()
    axis.set_ylim(bottom, max(top, bottom + (y_max - bottom) / MAX_POINT_HEIGHT_FRACTION))
    middle = (min(x_values) + max(x_values)) / 2
    if x_at_max > middle:
        box_position, alignment = (ANNOTATION_MARGIN, 1 - ANNOTATION_MARGIN), "left"
    else:
        box_position, alignment = (1 - ANNOTATION_MARGIN, 1 - ANNOTATION_MARGIN), "right"
    axis.annotate(
        text, xy=(x_at_max, y_max), xycoords="data", xytext=box_position,
        textcoords="axes fraction", ha=alignment, va="top", fontsize=LEGEND_SIZE,
        color=GRAPH_TEXT_COLOR, zorder=4,
        bbox={"boxstyle": "round", "facecolor": MAXIMUM_BOX_FACE_COLOR,
              "edgecolor": MAXIMUM_MARKER_COLOR},
        arrowprops={"arrowstyle": "->", "color": MAXIMUM_MARKER_COLOR,
                    "shrinkA": 0, "shrinkB": 7},
    )


def draw_offset_line_and_yield_point(axis, yield_result):
    strain_percent = yield_result["strain_percent"]
    stress_mpa = yield_result["stress_mpa"]
    modulus_gpa = yield_result["modulus_mpa"] / 1000
    axis.plot([OFFSET_STRAIN_FRACTION * 100, strain_percent], [0, stress_mpa],
              linestyle="--", linewidth=2.0, color=OFFSET_LINE_COLOR,
              label=f"0.2% offset line (E = {modulus_gpa:.2f} GPa)")
    axis.plot(strain_percent, stress_mpa, marker="D", markersize=8.5,
              markerfacecolor=YIELD_MARKER_COLOR, markeredgecolor=GRAPH_MARKER_EDGE_COLOR,
              markeredgewidth=0.9, linestyle="none", zorder=3,
              label="Estimated 0.2% offset yield point")


def add_yield_annotation(axis, yield_result):
    left, right = axis.get_xlim()
    point_fraction = (yield_result["strain_percent"] - left) / (right - left)
    box_left = min(max(point_fraction + 0.08, YIELD_BOX_LEFT_MIN), YIELD_BOX_LEFT_MAX)
    axis.annotate(
        f"0.2% offset yield: {yield_result['stress_mpa']:.2f} MPa\n"
        f"Strain: {yield_result['strain_percent']:.2f} %",
        xy=(yield_result["strain_percent"], yield_result["stress_mpa"]), xycoords="data",
        xytext=(box_left, YIELD_BOX_TOP), textcoords="axes fraction", ha="left", va="top",
        fontsize=LEGEND_SIZE, color=GRAPH_TEXT_COLOR, zorder=4,
        bbox={"boxstyle": "round", "facecolor": YIELD_BOX_FACE_COLOR,
              "edgecolor": OFFSET_LINE_COLOR},
        arrowprops={"arrowstyle": "->", "color": OFFSET_LINE_COLOR, "shrinkA": 0, "shrinkB": 7},
    )


def make_figure(results, display_name, curve_color, yield_result=None, subtitle=None):
    """One specimen's stress-strain curve with its maximum (crimson circle) and, if
    given, the 0.2 % offset line and yield point (amber). 'subtitle' is an extra
    title line (for example 'Strain from crosshead position')."""
    _, max_stress, strain_at_max = find_maximum_row(results)
    title = "Engineering Stress-Strain Curve\n"
    if subtitle:
        title += graph_text(subtitle, TITLE_WRAP_WIDTH) + "\n"
    title += graph_text(display_name, TITLE_WRAP_WIDTH)
    figure = Figure(figsize=figure_size(2 if yield_result is None else 4,
                                        title.count("\n") + 1))
    axis = figure.subplots()
    axis.plot(results["Engineering strain (%)"], results["Engineering stress (MPa)"],
              linewidth=2, color=curve_color, label="Stress-strain curve")
    axis.plot(strain_at_max, max_stress, marker="o", color=MAXIMUM_MARKER_COLOR,
              markersize=9, markeredgecolor=GRAPH_MARKER_EDGE_COLOR, markeredgewidth=0.9,
              linestyle="none", zorder=3, label="Maximum stress point")
    if yield_result is not None:
        draw_offset_line_and_yield_point(axis, yield_result)
    add_highest_annotation(
        axis, results["Engineering strain (%)"].tolist(), strain_at_max, max_stress,
        f"Max stress: {max_stress:.2f} MPa\nStrain: {strain_at_max:.2f} %",
    )
    if yield_result is not None:
        add_yield_annotation(axis, yield_result)
    style_axis(axis, title)
    place_legend_below(axis)
    figure.tight_layout()
    return figure


def make_plot_figure(plot):
    """A flexible X-Y plot with the user's labels and title. Nothing is called stress or
    strain, and the points are drawn in file order (never sorted)."""
    x_axis, y_axis = plot["x"], plot["y"]
    x_values, y_values = x_axis["plot_values"], y_axis["plot_values"]
    title = graph_text(plot["title"], TITLE_WRAP_WIDTH) + "\n" + graph_text(
        plot["file_name"], TITLE_WRAP_WIDTH)
    figure = Figure(figsize=figure_size(2 if plot["mark_highest"] else 1,
                                        title.count("\n") + 1))
    axis = figure.subplots()
    linestyle, marker = PLOT_STYLES[plot["style"]]
    axis.plot(x_values, y_values, linestyle=linestyle, marker=marker or "None",
              markersize=4.5, linewidth=2, color=CURVE_COLORS[0],
              label=safe_label(f"{y_axis['name']} vs {x_axis['name']}"))
    if plot["mark_highest"]:
        index = plot["highest_index"]
        x_at_max, y_max = x_values[index], y_values[index]
        axis.plot(x_at_max, y_max, marker="o", color=MAXIMUM_MARKER_COLOR, markersize=9,
                  markeredgecolor=GRAPH_MARKER_EDGE_COLOR, markeredgewidth=0.9,
                  linestyle="none", zorder=3, label=safe_label(f"Highest {y_axis['name']} value"))
        y_text = f"{format_value(y_max)} {y_axis['unit_text']}".strip()
        x_text = f"{format_value(x_at_max)} {x_axis['unit_text']}".strip()
        add_highest_annotation(
            axis, x_values, x_at_max, y_max,
            safe_label(f"Highest {y_axis['name']}: {y_text}\nAt {x_axis['name']}: {x_text}"),
        )
    style_axis(axis, title, safe_label(x_axis["label"]), safe_label(y_axis["label"]))
    place_legend_below(axis)
    figure.tight_layout()
    return figure


def make_batch_figure(specimens):
    """All specimens on one graph; each curve's maximum is a dot in the curve's color."""
    entries = []
    for position, specimen in enumerate(specimens):
        _, max_stress, strain_at_max = find_maximum_row(specimen["results"])
        label = graph_text(
            f"Specimen {position + 1}: {specimen['name']} "
            f"(max {max_stress:.2f} MPa at {strain_at_max:.2f} %)", LEGEND_WRAP_WIDTH)
        entries.append((specimen["results"], max_stress, strain_at_max, label,
                        color_for(position), linestyle_for(position)))
    legend_lines = sum(entry[3].count("\n") + 1 for entry in entries)
    figure = Figure(figsize=figure_size(legend_lines))
    axis = figure.subplots()
    for results, max_stress, strain_at_max, label, color, linestyle in entries:
        axis.plot(results["Engineering strain (%)"], results["Engineering stress (MPa)"],
                  linewidth=2, color=color, linestyle=linestyle, label=label)
        axis.plot(strain_at_max, max_stress, marker="o", markersize=8, linestyle="none",
                  color=color, markeredgecolor=GRAPH_MARKER_EDGE_COLOR,
                  markeredgewidth=0.9, zorder=3)
    style_axis(axis, "Engineering Stress-Strain Curves (All Specimens)")
    place_legend_below(axis)
    figure.tight_layout()
    return figure


def figure_to_png_bytes(figure, dpi):
    buffer = io.BytesIO()
    figure.savefig(buffer, format="png", dpi=int(dpi), bbox_inches="tight")
    return buffer.getvalue()


def png_size(png_bytes):
    return struct.unpack(">II", png_bytes[16:24])


# ---------------------------------------------------------------------------
# Report content (written ONCE; the PDF and the Word report both read it)
# ---------------------------------------------------------------------------

class ReportContent:
    def __init__(self, kind):
        self.kind = kind
        self.blocks = []

    def _add(self, block_type, **details):
        self.blocks.append({"type": block_type, **details})

    def title(self, text): self._add("title", text=text)
    def subtitle(self, text): self._add("subtitle", text=text)
    def heading(self, text): self._add("heading", text=text)
    def subheading(self, text): self._add("subheading", text=text)
    def paragraph(self, text, tone="normal"): self._add("paragraph", text=text, tone=tone)
    def bullet(self, text): self._add("bullet", text=text)
    def note(self, text, kind="info"): self._add("note", text=text, kind=kind)
    def page_break(self): self._add("page_break")

    def key_values(self, rows):
        self._add("key_values", rows=[(str(a), str(b)) for a, b in rows])

    def table(self, headers, rows, widths):
        self._add("table", headers=[str(h) for h in headers],
                  rows=[[str(c) for c in row] for row in rows], widths=list(widths))

    def graph(self, title, png_bytes, caption, level=1):
        self._add("graph", title=title, png=png_bytes, caption=caption, level=level)


def report_timestamp():
    return datetime.now().strftime("%Y-%m-%d %H:%M")


def is_sample_file_name(file_name):
    return Path(file_name).name.lower().startswith(SAMPLE_FILE_PREFIX)


def for_report(text):
    return text.replace("in section 5", "in the app")


def sample_note(report, names):
    names = [name for name in names if is_sample_file_name(name)]
    if names:
        report.note(
            "Synthetic practice data: the name of " +
            ("this file matches" if len(names) == 1 else "these files match") +
            f" the sample CSV supplied with this app ({', '.join(names)}). "
            + SYNTHETIC_GENERAL_NOTE, "synthetic")


def graph_caption(yield_result):
    caption = f"{MAXIMUM_MARKER_NAME.capitalize()} circle: maximum-stress point."
    if yield_result is None:
        return (caption + " The 0.2% offset line and the estimated yield point are drawn "
                "only when a valid yield estimate exists.")
    return (caption + f" Dashed {YIELD_COLOR_NAME} line: 0.2% offset line. "
            f"{YIELD_COLOR_NAME.capitalize()} diamond: estimated 0.2% offset yield point.")


def estimate_report_rows(analysis):
    state = analysis["range_state"]
    if state == "none":
        return [("Elastic strain range", "None entered."),
                ("Young's modulus", NOT_ESTIMATED_NO_RANGE),
                ("0.2% offset yield strength", NOT_ESTIMATED_NO_RANGE)]
    if state in ("one_value", "invalid"):
        return [("Elastic strain range", f"Not usable. {analysis['range_problem']}"),
                ("Young's modulus", "Not estimated — the elastic strain range needs to be fixed."),
                ("0.2% offset yield strength",
                 "Not estimated — there is no valid elastic strain range.")]
    modulus = analysis["modulus"]
    rows = [
        ("Elastic strain range (selected by the user)",
         f"{modulus['min_percent']:g} to {modulus['max_percent']:g} %"),
        ("Data points used for the fit", str(len(modulus["selected"]))),
        ("Estimated Young's modulus", f"{modulus['modulus_gpa']:.2f} GPa"),
    ]
    if modulus["modulus_gpa"] <= 0:
        rows.append(("Warning", "The fitted slope is zero or negative. Check the elastic strain range."))
    yield_result = analysis["yield_result"]
    if yield_result is None:
        rows.append(("Estimated 0.2% offset yield strength",
                     f"Not estimated. {for_report(analysis['yield_problem'])}"))
    else:
        rows.append(("Estimated 0.2% offset yield strength", f"{yield_result['stress_mpa']:.2f} MPa"))
        rows.append(("Strain at the estimated yield point", f"{yield_result['strain_percent']:.2f} %"))
        rows.append(("Yield point found between",
                     f"data row {yield_result['before_row']} and data row "
                     f"{yield_result['after_row']} (linear interpolation, no extrapolation)"))
    return rows


def add_quality_findings(report, findings):
    scope = findings.get("scope_text", "the converted values (N and mm)")
    report.paragraph(
        f"These checks look at {scope}. They are warnings to review, not proof that the "
        "data is wrong or invalid. The app never deletes, reorders, zero-corrects or "
        "smooths the data. Row numbers are data rows: data row 1 is the first row under "
        "the CSV header (line 2 of the file).", tone="muted")
    for title, has_warning, message in quality_check_messages(findings):
        report.subheading(title)
        text = message.replace("\n\n", "\n")
        report.paragraph(f"Warning: {text}" if has_warning else text,
                         tone="warning" if has_warning else "ok")


def add_notes_and_limitations(report, batch=False, source="force_extension", extra_notes=None):
    report.heading("Notes and limitations")
    report.note(
        "This report is based only on the uploaded data and on the units, dimensions and "
        "elastic strain ranges entered by the user. It is not a certified test report "
        "and not a verified material-property certificate.")
    if source == "measured":
        stress_strain_note = (
            "Stress and strain were taken from the measured columns of the uploaded file. "
            "The app converted only their units and did not calculate them from force "
            "and extension.")
    else:
        stress_strain_note = (
            "Stress and strain are engineering values: stress (MPa) = force (N) / original "
            "area (mm²), and strain = extension (mm) / original gauge length (mm).")
    notes = [
        "Young's modulus and the 0.2% offset yield strength are estimates from the elastic "
        "strain range selected by the user. The app does not choose the elastic range "
        "automatically, and a different range can give a different result.",
        "Maximum engineering stress is only the highest calculated value in a file. If it "
        "appears more than once, the first matching row is used.",
        stress_strain_note,
    ]
    notes.extend(extra_notes or [])
    notes.extend([
        "The uploaded data is never modified, sorted, deleted inside the data, smoothed or "
        "zero-corrected. Only completely empty rows at the very end of a file are removed, "
        "and the app reports it when that happens. " + UNITS_NOTE,
        SYNTHETIC_GENERAL_NOTE,
    ])
    if batch:
        notes.insert(0, "A comparison is most useful when the specimens and the test conditions "
                     "(material, specimen shape and size, test speed, temperature) are comparable.")
    for note in notes:
        report.bullet(note)


def build_single_report_content(file_name, prepared, figure, analysis):
    """Report for the two stress-strain graph modes."""
    results = prepared["results"]
    max_row, max_stress, strain_at_max = find_maximum_row(results)
    report = ReportContent("Single File report")
    report.title("Stress-Strain Analysis Report")
    report.subtitle("Single File report")
    key_rows = [("Uploaded CSV file", file_name), ("Report created", report_timestamp()),
                ("Graph mode", prepared["mode_name"]), ("Data rows analyzed", str(len(results)))]
    if prepared["removed_rows"]:
        key_rows.append(("Empty trailing rows removed", str(prepared["removed_rows"])))
    report.key_values(key_rows + prepared["column_rows"])
    sample_note(report, [file_name])
    for text in prepared["source_notes"]:
        report.note(text)
    report.note(
        "This report is based on the uploaded data and on the units, dimensions and elastic "
        "strain range entered by the user. It is not a certified test report and not a "
        "verified material-property certificate.")

    report.heading("Summary of results")
    report.table(["Result", "Value"], [
        ["Maximum engineering stress", f"{max_stress:.2f} MPa at {strain_at_max:.2f} % strain"],
        ["Young's modulus (estimate)", modulus_summary_text(analysis)],
        ["0.2% offset yield strength (estimate)", yield_summary_text(analysis)],
    ], [0.34, 0.66])

    report.heading(prepared["unit_heading"])
    unit_rows = prepared["unit_rows"]
    report.table(list(unit_rows[0].keys()), [list(r.values()) for r in unit_rows],
                 [0.22, 0.17, 0.26, 0.35])
    report.paragraph(prepared["unit_table_note"], tone="muted")

    report.heading("2. Maximum engineering stress")
    report.key_values([
        ("Maximum engineering stress", f"{max_stress:.2f} MPa"),
        ("Engineering strain at that point", f"{strain_at_max:.2f} %"),
        ("Found at", f"data row {max_row + 1} (the first matching row is used if the maximum repeats)"),
    ])
    report.heading("3. Young's modulus and 0.2% offset yield strength")
    report.paragraph(
        "The elastic strain range was selected by the user. The app does not choose it "
        "automatically. These values are estimates, not verified material properties.",
        tone="muted")
    report.key_values(estimate_report_rows(analysis))
    report.graph("4. Stress-strain graph", figure_to_png_bytes(figure, REPORT_GRAPH_DPI),
                 graph_caption(analysis["yield_result"]), level=1)
    report.heading("5. Data quality checks")
    add_quality_findings(report, prepared["findings"])
    add_notes_and_limitations(report, source=prepared["source"],
                              extra_notes=prepared["limitation_notes"])
    return report


def build_plot_report_content(plot, figure):
    """Report for a flexible X-Y plot (no stress, strain, modulus or yield results)."""
    report = ReportContent("Plot report")
    report.title("Data Plot Report")
    report.subtitle(f"{plot['graph_name']} (Single File report)")
    key_rows = [("Uploaded CSV file", plot["file_name"]), ("Report created", report_timestamp()),
                ("Graph mode", plot["mode_name"]), ("Data rows plotted", str(plot["row_count"]))]
    if plot["removed_rows"]:
        key_rows.append(("Empty trailing rows removed", str(plot["removed_rows"])))
    key_rows.extend([("X-axis column", plot["x"]["column"]), ("Y-axis column", plot["y"]["column"])])
    report.key_values(key_rows)
    sample_note(report, [plot["file_name"]])
    report.note(
        "This report is based on the uploaded data and on the columns, units and labels "
        "chosen by the user. It is not a certified test report and not a verified "
        "material-property certificate. The values are plotted as stored in the file; no "
        "stress, strain, modulus or yield strength is calculated.")
    report.heading("1. Columns, units and conversions")
    report.table(list(plot["setup_rows"][0].keys()), [list(r.values()) for r in plot["setup_rows"]],
                 [0.12, 0.22, 0.16, 0.16, 0.34])
    report.paragraph(
        "A unit is only suggested by the app when a column header states it; the units "
        "above were selected or confirmed by the user. Original values are kept in the "
        "plotted-data table.", tone="muted")
    report.heading("2. Plot summary")
    report.key_values(plot["summary_rows"])
    report.graph("3. Graph", figure_to_png_bytes(figure, REPORT_GRAPH_DPI),
                 plot["graph_caption"], level=1)
    report.heading("4. Data quality checks")
    add_quality_findings(report, plot["findings"])
    report.heading("Notes and limitations")
    report.note(
        "This report is based only on the uploaded data and on the settings chosen by the "
        "user. It is not a certified test report and not a verified material-property "
        "certificate.")
    for note in [
        "The points are drawn in the order of the file. Nothing is sorted, smoothed, "
        "zero-corrected or deleted inside the data. Only completely empty rows at the very "
        "end of a file are removed, and the app reports it when that happens.",
        "The axes show the names and units chosen by the user. The data is not treated as "
        "stress or strain, so no Young's modulus or yield strength is estimated.",
        "If the highest Y value appears more than once, the first matching row is used.",
        UNITS_NOTE, SYNTHETIC_GENERAL_NOTE,
    ]:
        report.bullet(note)
    return report


def batch_report_table_rows(specimens, analyses):
    rows = []
    for position, (specimen, analysis) in enumerate(zip(specimens, analyses), start=1):
        state, modulus = analysis["range_state"], analysis["modulus"]
        if state == "none":
            range_text = "None entered"
        elif state == "one_value":
            range_text = "Incomplete (only one value entered)"
        elif state == "invalid":
            range_text = "Invalid range"
        else:
            range_text = f"{modulus['min_percent']:g} to {modulus['max_percent']:g}"
        rows.append([f"{position}. {specimen['name']}", f"{specimen['max_stress']:.2f}",
                     f"{specimen['strain_at_max']:.2f}", range_text,
                     modulus_summary_text(analysis), yield_summary_text(analysis)])
    return rows


def build_batch_report_content(specimens, analyses, specimen_figures, combined_figure,
                               force_column, extension_column, force_unit, extension_unit):
    report = ReportContent("Batch Compare report")
    total = len(specimens)
    report.title("Stress-Strain Analysis Report")
    report.subtitle("Batch Compare report")
    report.key_values([
        ("Specimens compared", str(total)), ("Report created", report_timestamp()),
        ("Force column", f"{force_column} (values in {force_unit}; 1 {force_unit} = "
                         f"{format_number(FORCE_TO_N[force_unit])} N)"),
        ("Extension column", f"{extension_column} (values in {extension_unit}; 1 {extension_unit} = "
                             f"{format_number(LENGTH_TO_MM[extension_unit])} mm)"),
        ("Area and gauge length",
         "Entered separately for each specimen, in mm² and mm (see each specimen section)."),
    ])
    sample_note(report, [s["name"] for s in specimens])
    report.note(
        "A comparison is most useful when the specimens and the test conditions are "
        "comparable (for example the same material, specimen shape and size, test speed "
        "and temperature). This report is based on the uploaded data and the elastic "
        "strain ranges entered by the user. It is not a certified test report or a "
        "verified material-property certificate.")
    report.heading("Comparison summary")
    report.table(
        ["Specimen (file)", "Max stress (MPa)", "Strain at max (%)", "Elastic range (%)",
         "Young's modulus", "0.2% offset yield strength"],
        batch_report_table_rows(specimens, analyses), [0.22, 0.10, 0.10, 0.12, 0.23, 0.23])
    report.paragraph("Reasons in this table are shortened. Each specimen section gives the "
                     "full reason when an estimate is not available.", tone="muted")
    report.graph("Combined graph", figure_to_png_bytes(combined_figure, REPORT_GRAPH_DPI),
                 "Each dot marks the maximum-stress point of its curve, in the color of the "
                 "curve. The legend gives each specimen's maximum stress and strain.", level=1)

    for position, (specimen, analysis, figure) in enumerate(
            zip(specimens, analyses, specimen_figures), start=1):
        results = specimen["results"]
        max_row, max_stress, strain_at_max = find_maximum_row(results)
        report.page_break()
        report.heading(f"Specimen {position} of {total}: {specimen['name']}")
        sample_note(report, [specimen["name"]])
        report.subheading("Specimen dimensions and units")
        rows = [("File name", specimen["name"]), ("Data rows analyzed", str(len(results)))]
        if specimen.get("removed_rows"):
            rows.append(("Empty trailing rows removed", str(specimen["removed_rows"])))
        rows.extend([
            ("Original cross-sectional area", f"{format_number(specimen['area_mm2'])} mm²"),
            ("Original gauge length", f"{format_number(specimen['gauge_length_mm'])} mm"),
            ("Input units", f"Force in {force_unit}; extension in {extension_unit} "
                            "(converted to N and mm for the calculations)."),
        ])
        report.key_values(rows)
        report.subheading("Maximum engineering stress")
        report.key_values([
            ("Maximum engineering stress", f"{max_stress:.2f} MPa"),
            ("Engineering strain at that point", f"{strain_at_max:.2f} %"),
            ("Found at", f"data row {max_row + 1} (the first matching row is used if the maximum repeats)"),
        ])
        report.subheading("Elastic range, Young's modulus and 0.2% offset yield strength")
        report.key_values(estimate_report_rows(analysis))
        report.graph("Stress-strain graph", figure_to_png_bytes(figure, REPORT_GRAPH_DPI),
                     graph_caption(analysis["yield_result"]), level=2)
        report.subheading("Data quality checks")
        add_quality_findings(report, check_data_quality(results))
    add_notes_and_limitations(report, batch=True)
    return report


# ---------------------------------------------------------------------------
# PDF renderer (Matplotlib only, in memory)
# ---------------------------------------------------------------------------

class PdfReportBuilder:
    """A4 pages drawn from top to bottom ('self.y' = inches from the top). Every block is
    measured first; if it does not fit, a new page starts. Text is wrapped, graphs keep
    their heading and caption, and nothing is saved to disk."""

    def __init__(self, header_text):
        self.header_text = header_text
        self.pages, self.image_jobs = [], []
        self.figure, self.y = None, MARGIN_TOP
        self._measure_figure = Figure(dpi=72)
        self._renderer = FigureCanvasAgg(self._measure_figure).get_renderer()
        self.new_page()

    def text_width(self, text, size, bold=False):
        if not text:
            return 0.0
        properties = FontProperties(size=size, weight="bold" if bold else "normal")
        width, _h, _d = self._renderer.get_text_width_height_descent(text, properties, False)
        return width

    def line_height(self, size):
        return size * LINE_SPACING / 72

    def _split_long_word(self, word, limit, size, bold):
        if self.text_width(word, size, bold) <= limit:
            return [word]
        pieces, current = [], ""
        for character in word:
            if current and self.text_width(current + character, size, bold) > limit:
                pieces.append(current)
                current = character
            else:
                current += character
        pieces.append(current)
        return pieces

    def wrap_text(self, text, width_points, size, bold=False):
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
            lines.append(current)
        return lines

    def _text(self, x, y, text, size, bold=False, color=COLOR_TEXT, ha="left", figure=None):
        (figure if figure is not None else self.figure).text(
            x / PAGE_WIDTH, 1 - y / PAGE_HEIGHT, text.replace("$", r"\$"), fontsize=size,
            fontweight="bold" if bold else "normal", color=color, ha=ha, va="top")

    def _rectangle(self, x, y, width, height, fill, edge, linewidth=0.6):
        self.figure.add_artist(Rectangle(
            (x / PAGE_WIDTH, 1 - (y + height) / PAGE_HEIGHT), width / PAGE_WIDTH,
            height / PAGE_HEIGHT, transform=self.figure.transFigure,
            facecolor=fill if fill else "none", edgecolor=edge, linewidth=linewidth))

    def _rule(self, y, figure=None, color=COLOR_RULE, linewidth=0.8):
        target = figure if figure is not None else self.figure
        target.add_artist(Line2D(
            [MARGIN_LEFT / PAGE_WIDTH, (PAGE_WIDTH - MARGIN_RIGHT) / PAGE_WIDTH],
            [1 - y / PAGE_HEIGHT] * 2, transform=target.transFigure,
            color=color, linewidth=linewidth))

    def new_page(self):
        self.figure = Figure(figsize=(PAGE_WIDTH, PAGE_HEIGHT))
        self.pages.append(self.figure)
        self._text(MARGIN_LEFT, HEADER_TEXT_Y, self.header_text, FONT_SMALL, color=COLOR_GRAY)
        self._rule(HEADER_RULE_Y)
        self.y = MARGIN_TOP

    def _at_top_of_page(self):
        return self.y <= MARGIN_TOP + 0.001

    def page_break(self):
        if not self._at_top_of_page():
            self.new_page()

    def ensure_space(self, height):
        if self.y + height > CONTENT_BOTTOM and not self._at_top_of_page():
            self.new_page()

    def paragraph(self, text, size=FONT_BODY, bold=False, color=COLOR_TEXT, indent=0.0,
                  gap_after=0.08):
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
        return [self.wrap_text(str(c), (w - 2 * CELL_PADDING) * 72, size, bold)
                for c, w in zip(cells, widths)]

    def _row_height(self, cell_lines, size):
        return max(len(lines) for lines in cell_lines) * self.line_height(size) + 2 * CELL_PADDING

    def _draw_row(self, cell_lines, height, widths, size, bold, fill):
        x, pitch = MARGIN_LEFT, self.line_height(size)
        for lines, width in zip(cell_lines, widths):
            self._rectangle(x, self.y, width, height, fill, EDGE_NOTE)
            for index, line in enumerate(lines):
                self._text(x + CELL_PADDING, self.y + CELL_PADDING + index * pitch,
                           line, size, bold)
            x += width
        self.y += height

    def table(self, headers, rows, width_fractions, size=FONT_TABLE):
        widths = [f * CONTENT_WIDTH for f in width_fractions]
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
        heading_size = FONT_HEADING if level == 1 else FONT_SUBHEADING
        caption_size = FONT_SMALL + 0.5
        width_px, height_px = png_size(png_bytes)
        full_height = CONTENT_WIDTH * height_px / width_px
        title_lines = self.wrap_text(title, CONTENT_WIDTH * 72, heading_size, True)
        title_height = len(title_lines) * self.line_height(heading_size) + (0.28 if level == 1 else 0.14)
        caption_lines = self.wrap_text(caption, CONTENT_WIDTH * 72, caption_size)
        caption_height = len(caption_lines) * self.line_height(caption_size) + 0.1
        room = CONTENT_BOTTOM - self.y - title_height - caption_height
        if not self._at_top_of_page() and room < MIN_IMAGE_SHARE * full_height:
            self.new_page()
        if level == 1:
            self.heading(title, keep_with_next=0)
        else:
            self.subheading(title, keep_with_next=0)
        available = CONTENT_BOTTOM - self.y - caption_height - 0.05
        width, height = CONTENT_WIDTH, full_height
        if height > available:
            factor = max(available, 1.0) / height
            width, height = width * factor, height * factor
        left = MARGIN_LEFT + (CONTENT_WIDTH - width) / 2
        self.image_jobs.append((len(self.pages) - 1, png_bytes, left, self.y, width, height))
        self.y += height + 0.05
        self.paragraph(caption, size=caption_size, color=COLOR_GRAY)

    def _add_footer(self, page, number, total):
        label = f"Page {number} of {total}"
        label_width_in = self.text_width(label, FONT_SMALL) / 72
        lines = self.wrap_text(REPORT_FOOTER_TEXT, (CONTENT_WIDTH - label_width_in - 0.25) * 72,
                               FONT_SMALL)
        self._rule(FOOTER_RULE_Y, figure=page)
        y = FOOTER_RULE_Y + 0.08
        for line in lines:
            self._text(MARGIN_LEFT, y, line, FONT_SMALL, color=COLOR_GRAY, figure=page)
            y += self.line_height(FONT_SMALL)
        self._text(PAGE_WIDTH - MARGIN_RIGHT, FOOTER_RULE_Y + 0.08, label, FONT_SMALL,
                   color=COLOR_GRAY, ha="right", figure=page)

    def finish(self):
        total = len(self.pages)
        buffer = io.BytesIO()
        metadata = {"Title": "Stress-Strain Analysis Report", "Creator": "Stress-Strain Curve Analyzer"}
        with PdfPages(buffer, metadata=metadata) as pdf:
            for index, page in enumerate(self.pages):
                self._add_footer(page, index + 1, total)
                added_axes = []
                for job_page, png_bytes, left, top, width, height in self.image_jobs:
                    if job_page != index:
                        continue
                    image = imread(io.BytesIO(png_bytes), format="png")[:, :, :3]
                    axis = page.add_axes([left / PAGE_WIDTH, 1 - (top + height) / PAGE_HEIGHT,
                                          width / PAGE_WIDTH, height / PAGE_HEIGHT])
                    axis.imshow(image, interpolation="none", aspect="auto")
                    axis.axis("off")
                    added_axes.append(axis)
                pdf.savefig(page)
                for axis in added_axes:
                    axis.remove()
        return buffer.getvalue()


def render_pdf_report(content):
    builder = PdfReportBuilder(f"Stress-Strain Curve Analyzer — {content.kind}")
    for block in content.blocks:
        kind = block["type"]
        if kind == "title":
            builder.title(block["text"])
        elif kind == "subtitle":
            builder.paragraph(block["text"], size=FONT_SUBHEADING, color=COLOR_GRAY, gap_after=0.14)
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
# Word (.docx) renderer (python-docx, in memory)
# ---------------------------------------------------------------------------

def docx_color(hex_text):
    return RGBColor.from_string(hex_text)


def docx_shade(cell, fill_hex):
    shading = OxmlElement("w:shd")
    shading.set(qn("w:val"), "clear")
    shading.set(qn("w:color"), "auto")
    shading.set(qn("w:fill"), fill_hex)
    cell._tc.get_or_add_tcPr().append(shading)


def docx_cell_text(cell, text, bold=False, size=8.5):
    paragraph = cell.paragraphs[0]
    paragraph.paragraph_format.space_before = Pt(1.5)
    paragraph.paragraph_format.space_after = Pt(1.5)
    run = paragraph.add_run(str(text))
    run.bold = bold
    run.font.size = Pt(size)


def docx_set_widths(table, widths):
    table.autofit = False
    for row in table.rows:
        for cell, width in zip(row.cells, widths):
            cell.width = width
    for column, width in zip(table.columns, widths):
        column.width = width


def docx_set_borders(table, color_hex):
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        line = OxmlElement(f"w:{edge}")
        line.set(qn("w:val"), "single")
        line.set(qn("w:sz"), "4")
        line.set(qn("w:space"), "0")
        line.set(qn("w:color"), color_hex)
        borders.append(line)
    try:
        table._tbl.tblPr.insert_element_before(
            borders, "w:shd", "w:tblLayout", "w:tblCellMar", "w:tblLook",
            "w:tblCaption", "w:tblDescription", "w:tblPrChange")
    except AttributeError:
        pass


def docx_row_options(row, repeat_as_header=False):
    properties = row._tr.get_or_add_trPr()
    properties.append(OxmlElement("w:cantSplit"))
    if repeat_as_header:
        marker = OxmlElement("w:tblHeader")
        marker.set(qn("w:val"), "true")
        properties.append(marker)


def docx_add_field(paragraph, instruction, size_pt, color_hex):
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
    add_part(text="1")
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    add_part(end)


def docx_recolor_style_border(style, color_hex):
    properties = style.element.pPr
    borders = properties.find(qn("w:pBdr")) if properties is not None else None
    if borders is None:
        return
    for edge in borders:
        edge.set(qn("w:color"), color_hex)
        for attribute in ("w:themeColor", "w:themeShade", "w:themeTint"):
            edge.attrib.pop(qn(attribute), None)


def docx_prepare_document(kind):
    document = Document()
    section = document.sections[0]
    section.page_width, section.page_height = Mm(210), Mm(297)
    section.left_margin = section.right_margin = Inches(0.9)
    section.top_margin = section.bottom_margin = Inches(0.9)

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

    header_run = section.header.paragraphs[0].add_run(f"Stress-Strain Curve Analyzer — {kind}")
    header_run.font.size = Pt(8)
    header_run.font.color.rgb = docx_color(DOCX_GRAY)
    footer = section.footer
    note_run = footer.paragraphs[0].add_run(REPORT_FOOTER_TEXT)
    note_run.font.size = Pt(8)
    note_run.font.color.rgb = docx_color(DOCX_GRAY)
    page_paragraph = footer.add_paragraph()
    page_paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    for text, field in (("Page ", "PAGE"), (" of ", "NUMPAGES")):
        run = page_paragraph.add_run(text)
        run.font.size = Pt(8)
        run.font.color.rgb = docx_color(DOCX_GRAY)
        docx_add_field(page_paragraph, field, 8, DOCX_GRAY)
    return document


def docx_add_spacer(document):
    document.add_paragraph().paragraph_format.space_after = Pt(2)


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
    widths = [Inches(DOCX_CONTENT_WIDTH_IN * f) for f in width_fractions]
    table = document.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    for cell, text in zip(table.rows[0].cells, headers):
        docx_cell_text(cell, text, bold=True)
        docx_shade(cell, DOCX_HEADER_FILL)
    for row_values in rows:
        for cell, value in zip(table.add_row().cells, row_values):
            docx_cell_text(cell, value)
    docx_set_widths(table, widths)
    docx_set_borders(table, DOCX_BORDER)
    for index, row in enumerate(table.rows):
        docx_row_options(row, repeat_as_header=(index == 0))
    docx_add_spacer(document)


def docx_graph(document, block):
    document.add_heading(block["title"], level=1 if block["level"] == 1 else 2)
    width_px, height_px = png_size(block["png"])
    width_in = DOCX_CONTENT_WIDTH_IN
    height_in = width_in * height_px / width_px
    if height_in > DOCX_MAX_IMAGE_HEIGHT_IN:
        factor = DOCX_MAX_IMAGE_HEIGHT_IN / height_in
        width_in, height_in = width_in * factor, height_in * factor
    document.add_picture(io.BytesIO(block["png"]), width=Inches(width_in), height=Inches(height_in))
    picture_paragraph = document.paragraphs[-1]
    picture_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    picture_paragraph.paragraph_format.keep_with_next = True
    run = document.add_paragraph(style="Caption").add_run(block["caption"])
    run.font.size = Pt(8.5)
    run.font.bold = False
    run.font.italic = True
    run.font.color.rgb = docx_color(DOCX_GRAY)


def render_docx_report(content):
    document = docx_prepare_document(content.kind)
    pending_page_break = False
    for block in content.blocks:
        kind = block["type"]
        if kind == "page_break":
            pending_page_break = True
            continue
        if pending_page_break and kind != "heading":
            document.add_page_break()
            pending_page_break = False
        if kind == "title":
            document.add_heading(block["text"], level=0)
        elif kind == "subtitle":
            run = document.add_paragraph().add_run(block["text"])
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
            run = document.add_paragraph().add_run(block["text"])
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
    return hashlib.sha256(repr(parts).encode("utf-8")).hexdigest()


def file_fingerprint(uploaded_file):
    return hashlib.sha256(uploaded_file.getvalue()).hexdigest()


def create_reports(signature, build_content):
    """Build the content once, then render the PDF and Word files (one failing does not stop the other)."""
    reports = {"signature": signature, "pdf": None, "docx": None,
               "pdf_error": None, "docx_error": None}
    try:
        content = build_content()
    except Exception as error:
        message = f"The report content could not be prepared. Details: {error}"
        reports["pdf_error"] = reports["docx_error"] = message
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
            "The python-docx package is not installed. Run 'python -m pip install -r "
            "requirements.txt' in the project folder, then restart the app.")
    return reports


def show_report_downloads(signature, build_content, key_prefix, pdf_file_name, docx_file_name):
    """The 'Create reports' button and, once the reports match the inputs, the downloads."""
    state_key = f"{key_prefix}_reports"
    if st.button("Create PDF and Word reports", key=f"{key_prefix}_create_reports",
                 type="primary",
                 help="Builds the PDF report and the Word report from the results on this page. "
                      "Nothing is saved on your computer until you download a file."):
        with st.spinner("Creating the reports..."):
            st.session_state[state_key] = create_reports(signature, build_content)
    reports = st.session_state.get(state_key)
    if reports is None:
        st.info("Click the button above to create the reports from the current results.")
        return
    if reports["signature"] != signature:
        st.warning(
            "Your inputs changed after these reports were created, so the old reports are "
            "hidden. Click \"Create PDF and Word reports\" again to update them.")
        return
    st.caption("The reports below match the current results.")
    pdf_column, docx_column = st.columns(2)
    with pdf_column:
        if reports["pdf"] is not None:
            st.download_button("Download PDF report", data=reports["pdf"],
                               file_name=pdf_file_name, mime="application/pdf",
                               key=f"{key_prefix}_pdf_download", help="Downloads the PDF report.")
        else:
            st.error(f"The PDF report could not be created. Details: {reports['pdf_error']}")
    with docx_column:
        if reports["docx"] is not None:
            st.download_button(
                "Download Word report (.docx)", data=reports["docx"], file_name=docx_file_name,
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                key=f"{key_prefix}_docx_download", help="Downloads an editable Word report.")
        else:
            st.error(f"The Word report could not be created. Details: {reports['docx_error']}")


# ---------------------------------------------------------------------------
# Page design helpers
# ---------------------------------------------------------------------------

def keyed_container(key, border=False):
    """A container whose CSS class is 'st-key-<key>' (styles.css draws the cards with it)."""
    try:
        return st.container(border=border, key=key)
    except TypeError:
        return st.container(border=border)


def show_html(html_text):
    if hasattr(st, "html"):
        st.html(html_text)
    else:
        st.markdown(html_text, unsafe_allow_html=True)


def load_styles():
    """Apply styles.css (same folder as app.py). The app works without it."""
    try:
        css_text = STYLES_PATH.read_text(encoding="utf-8")
    except OSError:
        st.info("The style file styles.css was not found next to app.py, so the app uses "
                "the plain theme. All features still work.")
        return
    show_html(f"<style>\n{css_text}\n</style>")


def build_hero_html():
    chips = "".join(f"<li>{html_escape(chip)}</li>" for chip in HERO_CHIPS)
    return (
        '<div class="app-hero"><div class="app-hero__inner"><div class="app-hero__text">'
        f'<p class="app-hero__eyebrow">{html_escape(HERO_EYEBROW)}</p>'
        f'<h1 class="app-hero__title">{html_escape(HERO_TITLE)}</h1>'
        f'<p class="app-hero__lead">{html_escape(HERO_LEAD)}</p>'
        f'<ul class="app-hero__chips">{chips}</ul>'
        f'<p class="app-hero__note">{html_escape(HERO_NOTE)}</p></div>'
        f'<div class="app-hero__art">{HERO_ART_SVG}</div></div></div>'
    )


# ---------------------------------------------------------------------------
# Small page helpers
# ---------------------------------------------------------------------------

def escape_markdown(text):
    return re.sub(r"([!-/:-@\[-`{-~])", r"\\\1", str(text))


def specimen_png_name(position, file_name):
    stem = re.sub(r"[^A-Za-z0-9._-]+", "_", Path(file_name).stem).strip("_") or "specimen"
    return f"specimen_{position + 1}_{stem}_stress_strain_curve.png"


def format_number(value):
    return format(value, ".14g")


def format_value(value):
    return format(value, ".6g")


def show_metric_cards(items, accent="teal", stacked=False):
    """(label, value) metric cards. accent: 'teal', 'amber' (yield) or 'crimson' (maximum)."""
    if stacked:
        for label, value in items:
            with keyed_container(f"ui-metric-{accent}-{next(_METRIC_IDS)}"):
                st.metric(label, value)
        return
    for column, (label, value) in zip(st.columns(len(items)), items):
        with column:
            with keyed_container(f"ui-metric-{accent}-{next(_METRIC_IDS)}"):
                st.metric(label, value)


def show_quality_status(has_warnings, warning_text, ok_text):
    (st.warning if has_warnings else st.success)(warning_text if has_warnings else ok_text)


def choose_png_resolution(key, applies_to_text):
    options = list(PNG_RESOLUTIONS)
    choice = st.radio(
        "PNG download resolution", options, index=options.index(DEFAULT_PNG_RESOLUTION),
        horizontal=True, key=key,
        help="Higher resolution gives a sharper image and a larger file. It does not change "
             "the graph or any calculation.")
    st.caption(applies_to_text)
    return PNG_RESOLUTIONS[choice]


def show_graph(figure, download_label, download_file_name, download_key, dpi):
    """Show a graph and the button that downloads that same figure as a PNG."""
    st.pyplot(figure)
    st.download_button(
        label=download_label, data=figure_to_png_bytes(figure, dpi),
        file_name=download_file_name, mime="image/png", key=download_key,
        help="Downloads the graph shown above as a PNG image, at the resolution you selected.")


def column_choice(label, help_text, columns, preferred_name, key=None):
    default_index = columns.index(preferred_name) if preferred_name in columns else None
    return st.selectbox(label, columns, index=default_index, placeholder="Choose a column",
                        help=help_text, key=key)


def unit_choice(label, help_text, options, key):
    """A unit dropdown with NOTHING pre-selected (the user must choose)."""
    return st.selectbox(label, list(options), index=None, placeholder="Choose a unit",
                        help=help_text, key=key)


def unit_select(label, role, column, scope, help_text):
    """
    Unit dropdown for a column. A unit the header states explicitly is pre-selected as a
    SUGGESTION; otherwise nothing is selected. Always editable. Returns (unit, suggestion).
    """
    options = ROLE_UNIT_OPTIONS[role]
    suggestion = unit_from_header(column, options) if column else None
    selected = st.selectbox(
        label, options, index=options.index(suggestion) if suggestion else None,
        placeholder="Choose a unit", help=help_text,
        key=make_key("unit", scope, role, column or "none"))
    return selected, suggestion


def show_unit_hint(column, suggestion, selected):
    """Say where the selected unit comes from: the header's suggestion or the user."""
    if not column:
        return
    name = escape_markdown(column)
    if selected is None:
        if suggestion:
            st.caption(f"The header {name} suggests {unit_symbol(suggestion)}. Please select a unit.")
        else:
            st.caption(f"The header {name} does not state a unit. Please choose the unit yourself.")
    elif suggestion is None:
        st.caption(f"Unit chosen by you (the header {name} does not state a unit).")
    elif selected == suggestion:
        st.caption(f"Suggested from the header {name}: {unit_symbol(suggestion)}. "
                   "You can change it if the header is wrong.")
    else:
        st.caption(f"You chose {unit_symbol(selected)}. The header {name} suggested "
                   f"{unit_symbol(suggestion)}.")


def build_unit_summary_rows(force_unit, extension_unit, area_value, area_unit, area_mm2,
                            gauge_value, gauge_unit, gauge_length_mm, position_info=None):
    """The selected units and converted values (used by the page and both reports)."""
    length_conversion = f"1 {extension_unit} = {format_number(LENGTH_TO_MM[extension_unit])} mm"
    if position_info is None:
        displacement_row = {
            "Quantity": "Extension column", "You selected": extension_unit,
            "Conversion": length_conversion,
            "Used in calculation": "Every extension value converted to mm (column 'Extension (mm)')",
        }
    else:
        displacement_row = {
            "Quantity": "Position column (not extension)", "You selected": extension_unit,
            "Conversion": length_conversion,
            "Used in calculation": "Every position value converted to mm (column "
                                   f"'Position (mm)'). {position_info['formula']}",
        }
    rows = [
        {"Quantity": "Force column", "You selected": force_unit,
         "Conversion": f"1 {force_unit} = {format_number(FORCE_TO_N[force_unit])} N",
         "Used in calculation": "Every force value converted to N (column 'Force (N)')"},
        displacement_row,
    ]
    if position_info is not None:
        rows.append({"Quantity": "Reference position",
                     "You selected": position_info["reference_choice"],
                     "Conversion": position_info["direction"],
                     "Used in calculation": f"{format_number(position_info['reference_mm'])} mm"})
    rows.extend([
        {"Quantity": "Original cross-sectional area",
         "You selected": f"{format_number(area_value)} {area_unit}",
         "Conversion": f"1 {area_unit} = {format_number(AREA_TO_MM2[area_unit])} mm²",
         "Used in calculation": f"{format_number(area_mm2)} mm²"},
        {"Quantity": "Original gauge length",
         "You selected": f"{format_number(gauge_value)} {gauge_unit}",
         "Conversion": f"1 {gauge_unit} = {format_number(LENGTH_TO_MM[gauge_unit])} mm",
         "Used in calculation": f"{format_number(gauge_length_mm)} mm"},
    ])
    return rows


def conversion_summary_line(force_unit, extension_unit, area_value, area_unit, area_mm2,
                            gauge_value, gauge_unit, gauge_length_mm, position_info=None):
    factor = format_number(LENGTH_TO_MM[extension_unit])
    if position_info is None:
        displacement_text = f"extension {extension_unit} → mm (× {factor})"
    else:
        displacement_text = (
            f"position {extension_unit} → mm (× {factor}), then "
            f"{position_info['formula'].lower()} with a reference position of "
            f"{format_number(position_info['reference_mm'])} mm")
    return (
        f"Force {force_unit} → N (× {format_number(FORCE_TO_N[force_unit])}); {displacement_text}; "
        f"area {format_number(area_value)} {area_unit} = {format_number(area_mm2)} mm²; "
        f"gauge length {format_number(gauge_value)} {gauge_unit} = "
        f"{format_number(gauge_length_mm)} mm.")


def show_unit_summary(unit_rows, note):
    st.table(pd.DataFrame(unit_rows).set_index(list(unit_rows[0].keys())[0]))
    st.caption(note)


def graph_marker_caption(with_yield):
    maximum_text = f"The {MAXIMUM_MARKER_NAME} circle is the maximum stress point."
    if not with_yield:
        return maximum_text
    return (f"The dashed {YIELD_COLOR_NAME} line is the 0.2% offset line. The "
            f"{YIELD_COLOR_NAME} diamond is the estimated 0.2% offset yield point. "
            + maximum_text)


def show_youngs_modulus_section(results, warning_text=None):
    """
    Ask for a strain range and show the estimated Young's modulus.
    Returns (estimate, problem). 'warning_text' is an extra caution (for example when
    the strain comes from crosshead position).
    """
    with keyed_container("ui-card-modulus"):
        st.header("5. Young's modulus estimate")
        st.write("Look at the graph above and choose the strain range (%) of the straight "
                 "(linear) part of the curve. The app does **not** choose it for you.")
        if warning_text:
            st.warning(warning_text)
        left, right = st.columns(2)
        with left:
            min_text = st.text_input("Minimum engineering strain (%)", placeholder="e.g. 0",
                                     key="modulus_min_strain",
                                     help="Strain (in percent) where the linear part starts.")
        with right:
            max_text = st.text_input("Maximum engineering strain (%)", placeholder="e.g. 0.4",
                                     key="modulus_max_strain",
                                     help="Strain (in percent) where the linear part ends.")
        if not min_text.strip() or not max_text.strip():
            st.info("Enter both strain values to see the estimate.")
            return None, "Enter both elastic-range strain values in section 5."
        try:
            min_percent = read_finite_number(min_text, "Minimum engineering strain (%)")
            max_percent = read_finite_number(max_text, "Maximum engineering strain (%)")
            selected = select_points_in_range(results, min_percent, max_percent)
        except InputError as error:
            st.error(f"Invalid strain range: {error} Please change the range.")
            return None, ("The elastic strain range in section 5 is not valid. "
                          "Fix it there first (see the message in section 5).")
        slope_mpa = calculate_slope(
            selected["Engineering strain (dimensionless)"].tolist(),
            selected["Engineering stress (MPa)"].tolist())
        modulus_gpa = slope_mpa / 1000     # slope in MPa / 1000 = GPa
        show_metric_cards([
            ("Estimated Young's modulus", f"{modulus_gpa:.2f} GPa"),
            ("Strain range used", f"{min_percent:g} to {max_percent:g} %"),
            ("Data points used", f"{len(selected)}"),
        ])
        if modulus_gpa <= 0:
            st.warning("The fitted slope is zero or negative. Check your strain range.")
        st.caption("This is only an estimate from the strain range you chose. It is not a "
                   "verified material property, and a different range can give a different "
                   "result. The sample CSV is synthetic practice data.")
        return {"selected": selected, "modulus_mpa": slope_mpa, "modulus_gpa": modulus_gpa,
                "min_percent": min_percent, "max_percent": max_percent}, None


def show_yield_strength_section(results, modulus_estimate, modulus_problem):
    """Estimate and show the 0.2 % offset yield strength (or why it is unavailable)."""
    with keyed_container("ui-card-yield"):
        st.header("6. Estimated 0.2% offset yield strength")
        st.write(
            "The offset method draws a line with the same slope as the elastic part of the "
            "curve (your estimated Young's modulus), shifted to the right by 0.2 % strain. "
            "Where that line meets the measured curve gives the estimated yield strength. "
            "It uses the elastic range you chose in section 5. The app does **not** choose "
            "that range for you.")
        st.caption("This is only an estimate based on the elastic range you selected and on "
                   "the uploaded data. It is not a verified material property, and a "
                   "different elastic range can give a different result. The sample CSV is "
                   "synthetic practice data, not real test data.")
        with st.expander("How this estimate works"):
            st.markdown(
                "1. Strain is converted from percent to a fraction (divided by 100).\n"
                "2. The offset line is: stress = E × (strain − 0.002), where E is the "
                "Young's modulus from section 5 and 0.002 is the 0.2% offset.\n"
                "3. The app goes through the data rows after your elastic range, in the "
                "order they appear in the file, and finds the first row where the measured "
                "curve is on or below the offset line.\n"
                "4. The yield point is interpolated in a straight line between that row and "
                "the row just before it. The app never extrapolates beyond the measured "
                "data, and it never sorts, deletes, smooths or changes your rows.")
        if modulus_estimate is None:
            st.info("The yield strength is not calculated yet, because the Young's modulus "
                    f"has not been estimated. What to fix: {modulus_problem}")
            return None
        try:
            yield_result = estimate_offset_yield(
                results, modulus_estimate["selected"], modulus_estimate["modulus_mpa"])
        except InputError as error:
            st.warning(f"The 0.2% offset yield strength could not be estimated. {error}")
            return None
        show_metric_cards([
            ("Estimated 0.2% offset yield strength", f"{yield_result['stress_mpa']:.2f} MPa"),
            ("Strain at the estimated yield point", f"{yield_result['strain_percent']:.2f} %"),
        ], accent="amber")
        st.caption(
            "Offset strain: 0.2 % (0.002 as a fraction). "
            f"Young's modulus used: {modulus_estimate['modulus_gpa']:.2f} GPa, estimated from "
            f"your elastic range {modulus_estimate['min_percent']:g} to "
            f"{modulus_estimate['max_percent']:g} % ({len(modulus_estimate['selected'])} data "
            f"points). The yield point was found by linear interpolation between data row "
            f"{yield_result['before_row']} and data row {yield_result['after_row']} (data row 1 "
            "is the first row under the CSV header). Widely spaced data points make the "
            "interpolated value less precise. The offset line and the yield point are drawn "
            "on the graph in section 4.")
        return yield_result


def show_data_quality_checks(findings, section_number=7):
    """Three simple checks. Warnings only."""
    checks_with_warnings = count_check_warnings(findings)
    scope = findings.get("scope_text", "the converted values (N and mm)")
    with keyed_container("ui-card-quality"):
        st.header(f"{section_number}. Data quality checks")
        if checks_with_warnings == 0:
            st.success("None of the 3 checks found anything to review.")
        else:
            st.warning(f"{checks_with_warnings} of 3 checks have warnings to review. "
                       "Open the details below.")
        st.caption(f"These checks look at {scope}. They are warnings for you to review, not "
                   "proof that the data is wrong. The app never deletes, reorders, "
                   "zero-corrects or smooths your data.")
        with st.expander("Show check details", expanded=checks_with_warnings > 0):
            st.caption("Row numbers are data rows: data row 1 is the first row under the CSV "
                       "header (line 2 of the file).")
            show_quality_check_items(findings)
            st.caption("Repeated or decreasing values can have many causes, for example a "
                       "pause in the test, unloading, a slow data-logging rate, or a recording "
                       "problem. Please review them against your test notes. The app does not "
                       "decide for you.")


def show_specimen_estimates(analysis):
    """Modulus and yield results of ONE specimen (Batch Compare), or why they are missing."""
    state = analysis["range_state"]
    if state == "none":
        st.info(f"**Young's modulus:** {NOT_ESTIMATED_NO_RANGE}\n\n"
                f"**0.2% offset yield strength:** {NOT_ESTIMATED_NO_RANGE}")
        return
    if state in ("one_value", "invalid"):
        if state == "invalid":
            st.warning(f"Invalid strain range: {analysis['range_problem']} Please change the range.")
        else:
            st.warning(analysis["range_problem"])
        st.info("**Young's modulus:** Not estimated for this specimen until the range is fixed.\n\n"
                "**0.2% offset yield strength:** Not estimated for this specimen until the "
                "range is fixed.\n\nThe other specimens are not affected.")
        return
    modulus = analysis["modulus"]
    show_metric_cards([
        ("Estimated Young's modulus", f"{modulus['modulus_gpa']:.2f} GPa"),
        ("Strain range used", f"{modulus['min_percent']:g} to {modulus['max_percent']:g} %"),
        ("Data points used", f"{len(modulus['selected'])}"),
    ], stacked=True)
    if modulus["modulus_gpa"] <= 0:
        st.warning("The fitted slope is zero or negative. Check your strain range.")
    yield_result = analysis["yield_result"]
    if yield_result is None:
        st.warning(f"**0.2% offset yield strength:** Not estimated. {analysis['yield_problem']}")
        return
    show_metric_cards([
        ("Estimated 0.2% offset yield strength", f"{yield_result['stress_mpa']:.2f} MPa"),
        ("Strain at the estimated yield point", f"{yield_result['strain_percent']:.2f} %"),
    ], accent="amber", stacked=True)
    st.caption(
        "Offset strain: 0.2 % (0.002 as a fraction). The yield point was found by linear "
        f"interpolation between data row {yield_result['before_row']} and data row "
        f"{yield_result['after_row']} (data row 1 is the first row under the CSV header), "
        "using this specimen's own Young's modulus and elastic range.")


# ---------------------------------------------------------------------------
# Single File mode: setup for each graph mode
# (each prepare_... function returns the prepared data, or None while the user
# still has to choose or enter something; a message then says what is missing)
# ---------------------------------------------------------------------------

def show_position_conversion_card(position_mm, position_unit):
    """Optional position-to-extension conversion, used only after the user confirms it."""
    with keyed_container("ui-card-position"):
        st.header("Position to extension conversion")
        st.warning(POSITION_WARNING)
        with st.expander("Crosshead displacement limitations (please read)"):
            st.markdown("\n".join(f"- {line}" for line in POSITION_LIMITATIONS))
        confirmed = st.checkbox(
            "I confirm that this position measurement is appropriate to use as extension "
            "for this specimen.", key="position_confirmed",
            help="Position and extension are different measurements. Confirm only if you "
                 "know the position is suitable.")
        left, right = st.columns(2)
        with left:
            direction = st.radio(
                "Direction of the position during the test",
                [POSITION_INCREASES, POSITION_DECREASES], key="position_direction",
                help="Choose how the position values change while the specimen is stretched.")
        with right:
            reference_choice = st.radio(
                "Reference position (zero extension)",
                [REFERENCE_FIRST, REFERENCE_MIN, REFERENCE_MAX, REFERENCE_CUSTOM],
                key="position_reference", help="The position that counts as zero extension.")
            custom_text = ""
            if reference_choice == REFERENCE_CUSTOM:
                custom_text = st.text_input(
                    f"Reference position (in {position_unit})", placeholder="e.g. 0",
                    key="position_reference_value",
                    help="A position value in the same unit as the position column.")
        if not confirmed:
            st.info("Tick the confirmation box to use the position as extension. Until then, "
                    "no stress or strain is calculated.")
            return None
        if reference_choice == REFERENCE_CUSTOM and not custom_text.strip():
            st.info("Enter the reference position.")
            return None
        try:
            reference_mm = reference_position_mm(position_mm, reference_choice, custom_text,
                                                 position_unit)
        except InputError as error:
            st.error(f"Please fix this: {error}")
            return None
        sign = 1 if direction == POSITION_INCREASES else -1
        extension_mm = [(value - reference_mm) * sign for value in position_mm]
        if not all(math.isfinite(value) for value in extension_mm):
            st.error("Please fix this: some extension values are too large to calculate.")
            return None
        formula = position_formula_text(sign)
        st.markdown(f"**Formula:** {formula}")
        st.caption(f"Reference position used: {format_number(reference_mm)} mm "
                   f"({reference_choice.lower()}). The original position values are kept "
                   "unchanged in the results table.")
        if min(extension_mm) < 0:
            st.warning("Some extension values are negative with this reference position and "
                       "direction. They are kept unchanged. Check the direction and the "
                       "reference position.")
        return {"direction": direction, "reference_choice": reference_choice,
                "custom_text": custom_text.strip(), "reference_mm": reference_mm,
                "extension_mm": extension_mm, "position_mm": list(position_mm),
                "formula": formula, "sign": sign}


def prepare_force_extension_analysis(table, columns, removed_rows):
    """Setup for the engineering stress-strain analysis from force and displacement."""
    columns_slot, dimensions_slot = st.columns(2)
    with columns_slot:
        with keyed_container("ui-card-columns"):
            st.header("2. Choose columns and units")
            source = st.radio(
                "Displacement source", [SOURCE_EXTENSION, SOURCE_POSITION],
                key="displacement_source",
                help="Extension is the stretch of the specimen. Position is the movement of "
                     "the machine's crosshead, which is a different measurement.")
            use_position = source == SOURCE_POSITION
            role = "position" if use_position else "extension"

            force_left, force_right = st.columns([2, 1])
            with force_left:
                force_column = column_choice(
                    "Force column", "The column that contains the force values.", columns,
                    recommend_column(columns, "force") or DEFAULT_FORCE_COLUMN,
                    key=make_key("analysis", "force", "column"))
            with force_right:
                force_unit, force_suggestion = unit_select(
                    "Force unit", "force", force_column, "analysis",
                    "The unit of the values in the force column: N, kN or lbf.")
            show_unit_hint(force_column, force_suggestion, force_unit)

            disp_left, disp_right = st.columns([2, 1])
            with disp_left:
                displacement_column = column_choice(
                    f"{role.capitalize()} column",
                    f"The column that contains the {role} values.", columns,
                    recommend_column(columns, role)
                    or (None if use_position else DEFAULT_EXTENSION_COLUMN),
                    key=make_key("analysis", role, "column"))
            with disp_right:
                displacement_unit, displacement_suggestion = unit_select(
                    f"{role.capitalize()} unit", role, displacement_column, "analysis",
                    f"The unit of the values in the {role} column: mm, cm or in.")
            show_unit_hint(displacement_column, displacement_suggestion, displacement_unit)
            hint = displacement_hint(columns)
            if hint:
                st.caption(hint)

    with dimensions_slot:
        with keyed_container("ui-card-dimensions"):
            st.header("3. Specimen dimensions")
            area_left, area_right = st.columns([2, 1])
            with area_left:
                area_text = st.text_input(
                    "Original cross-sectional area", placeholder="e.g. 20",
                    help="The cross-sectional area of the specimen before the test.")
            with area_right:
                area_unit = unit_choice("Area unit", "The unit of the area: mm², cm² or in².",
                                        AREA_TO_MM2, "area_unit")
            gauge_left, gauge_right = st.columns([2, 1])
            with gauge_left:
                gauge_text = st.text_input(
                    "Original gauge length", placeholder="e.g. 50",
                    help="The gauge length of the specimen before the test.")
            with gauge_right:
                gauge_unit = unit_choice("Gauge length unit",
                                         "The unit of the gauge length: mm, cm or in.",
                                         LENGTH_TO_MM, "gauge_unit")
            st.caption("Area and gauge length have no column header, so choose their units yourself.")

    if force_column is None or displacement_column is None:
        st.info(f"Choose both the force column and the {role} column.")
        return None
    if force_unit is None or displacement_unit is None:
        st.info(f"Choose the force unit and the {role} unit. A unit is suggested only when "
                "the column header states it.")
        return None

    position_info = None
    if use_position:
        try:
            position_original = read_numeric_column(table, displacement_column)
            position_mm = convert_values(position_original, LENGTH_TO_MM[displacement_unit],
                                         displacement_column, displacement_unit, "mm")
        except InputError as error:
            st.error(f"Please fix this: {error}")
            return None
        position_info = show_position_conversion_card(position_mm, displacement_unit)
        if position_info is None:
            return None

    if area_unit is None or gauge_unit is None:
        st.info("Choose the area unit and the gauge length unit. The app does not guess them.")
        return None
    if not area_text.strip() or not gauge_text.strip():
        st.info("Enter the original cross-sectional area and the original gauge length.")
        return None

    try:
        area_value = read_positive_number(area_text, "Original cross-sectional area")
        gauge_value = read_positive_number(gauge_text, "Original gauge length")
        area_mm2 = convert_dimension(area_value, AREA_TO_MM2[area_unit],
                                     "Original cross-sectional area", area_unit, "mm²")
        gauge_length_mm = convert_dimension(gauge_value, LENGTH_TO_MM[gauge_unit],
                                            "Original gauge length", gauge_unit, "mm")
        force_original, displacement_original = get_numeric_data(
            table, force_column, displacement_column, "force", role)
        force_n = convert_values(force_original, FORCE_TO_N[force_unit], force_column,
                                 force_unit, "N")
        if use_position:
            results = calculate_stress_strain(
                force_original, displacement_original, force_unit, displacement_unit,
                force_n, position_info["extension_mm"], area_mm2, gauge_length_mm,
                displacement_label="position", position_mm=position_info["position_mm"],
                reference_position_mm=position_info["reference_mm"])
        else:
            extension_mm = convert_values(displacement_original, LENGTH_TO_MM[displacement_unit],
                                          displacement_column, displacement_unit, "mm")
            results = calculate_stress_strain(
                force_original, displacement_original, force_unit, displacement_unit,
                force_n, extension_mm, area_mm2, gauge_length_mm)
    except InputError as error:
        st.error(f"Please fix this: {error}")
        return None

    unit_args = (force_unit, displacement_unit, area_value, area_unit, area_mm2,
                 gauge_value, gauge_unit, gauge_length_mm, position_info)
    findings = check_data_quality(results)
    source_notes, limitation_notes = [], []
    if use_position:
        source_notes.append(
            "The displacement in this analysis is a POSITION (crosshead) column converted "
            "to extension after the user confirmed it was appropriate. " + POSITION_WARNING)
        limitation_notes = POSITION_LIMITATIONS + [
            f"Formula used: {position_info['formula']}. Reference position: "
            f"{format_number(position_info['reference_mm'])} mm ({position_info['reference_choice']})."]
        findings = check_data_quality_values(
            results["Force (N)"].tolist(), results["Position (mm)"].tolist(),
            "force", "position", "the converted values (N and mm)")
    column_rows = [
        ("Force column", f"{force_column} (values in {force_unit})"),
        ("Position column (not extension)" if use_position else "Extension column",
         f"{displacement_column} (values in {displacement_unit})"),
    ]
    if use_position:
        column_rows.append(("Position to extension",
                            f"{position_info['formula']}; reference {format_number(position_info['reference_mm'])} mm"))
    return {
        "mode_name": GRAPH_ANALYSIS, "results": results, "source": "force_extension",
        "column_rows": column_rows, "source_notes": source_notes,
        "limitation_notes": limitation_notes,
        "unit_heading": "1. Input units and specimen dimensions",
        "unit_rows": build_unit_summary_rows(*unit_args),
        "unit_table_note": "All calculations use N, mm and mm². Stress is in MPa. Strain is "
                           "dimensionless and in percent.",
        "summary_line": conversion_summary_line(*unit_args),
        "findings": findings, "removed_rows": removed_rows,
        "graph_subtitle": "Strain from crosshead position (apparent strain)" if use_position else None,
        "modulus_warning": POSITION_WARNING if use_position else None,
        "csv_name": "calculated_stress_strain.csv",
        "table_note": "The first columns are your original values, with their units in the "
                      "header. 'Force (N)' and 'Extension (mm)' are the converted values used "
                      "in the calculations.",
        "signature_parts": (
            "analysis", force_column, displacement_column, force_unit, displacement_unit,
            area_unit, gauge_unit, area_text.strip(), gauge_text.strip(), use_position,
            None if position_info is None else (
                position_info["direction"], position_info["reference_choice"],
                position_info["custom_text"])),
    }


def prepare_direct_stress_strain(table, columns, removed_rows):
    """Setup for files that already contain engineering stress and strain (units converted only)."""
    with keyed_container("ui-card-columns"):
        st.header("2. Choose the measured columns and their units")
        st.info("These columns are MEASURED values from your file. The app only converts "
                "their units. It does not calculate stress or strain from force and "
                "extension, and no specimen dimensions are needed.")
        stress_left, stress_right = st.columns([2, 1])
        with stress_left:
            stress_column = column_choice(
                "Stress column", "The column that contains engineering stress.", columns,
                recommend_column(columns, "stress"), key=make_key("direct", "stress", "column"))
        with stress_right:
            stress_unit, stress_suggestion = unit_select(
                "Stress unit", "stress", stress_column, "direct",
                "The unit of the stress values: MPa, Pa or GPa.")
        show_unit_hint(stress_column, stress_suggestion, stress_unit)
        strain_left, strain_right = st.columns([2, 1])
        with strain_left:
            strain_column = column_choice(
                "Strain column", "The column that contains engineering strain.", columns,
                recommend_column(columns, "strain"), key=make_key("direct", "strain", "column"))
        with strain_right:
            strain_unit, strain_suggestion = unit_select(
                "Strain unit", "strain", strain_column, "direct",
                "The unit of the strain values: a fraction (for example 0.002) or percent (%).")
        show_unit_hint(strain_column, strain_suggestion, strain_unit)
        st.caption("A header such as 'Strain' without a unit is ambiguous (0.5 could mean "
                   "0.5 or 0.5 %), so you must choose the unit. Engineering stress and "
                   "strain are expected here, not true stress or true strain.")
    if stress_column is None or strain_column is None:
        st.info("Choose both the stress column and the strain column.")
        return None
    if stress_unit is None or strain_unit is None:
        st.info("Choose the stress unit and the strain unit. A unit is suggested only when "
                "the column header states it.")
        return None
    try:
        stress_original, strain_original = get_numeric_data(
            table, stress_column, strain_column, "stress", "strain")
        results = convert_measured_stress_strain(
            stress_original, strain_original, stress_unit, strain_unit,
            stress_column, strain_column)
    except InputError as error:
        st.error(f"Please fix this: {error}")
        return None
    unit_rows = [
        {"Quantity": "Stress column (measured)", "You selected": stress_unit,
         "Conversion": f"1 {stress_unit} = {format_number(STRESS_TO_MPA[stress_unit])} MPa",
         "Used in calculation": "Converted to MPa (column 'Engineering stress (MPa)')"},
        {"Quantity": "Strain column (measured)", "You selected": strain_unit,
         "Conversion": f"1 {strain_unit} = {format_number(STRAIN_TO_FRACTION[strain_unit])} "
                       f"(fraction) = {format_number(STRAIN_TO_PERCENT[strain_unit])} %",
         "Used in calculation": "Converted to a fraction and to percent"},
    ]
    summary_line = (
        f"Measured stress {stress_unit} → MPa (× {format_number(STRESS_TO_MPA[stress_unit])}); "
        f"measured strain {strain_unit} → fraction (× {format_number(STRAIN_TO_FRACTION[strain_unit])}) "
        f"and percent (× {format_number(STRAIN_TO_PERCENT[strain_unit])}). Nothing was "
        "calculated from force and extension.")
    return {
        "mode_name": GRAPH_DIRECT, "results": results, "source": "measured",
        "column_rows": [("Stress column (measured)", f"{stress_column} (values in {stress_unit})"),
                        ("Strain column (measured)", f"{strain_column} (values in {strain_unit})")],
        "source_notes": [
            "Stress and strain in this report are MEASURED columns of the uploaded file. "
            "The app converted only their units (stress to MPa, strain to a fraction and "
            "to percent). They were not calculated from force and extension."],
        "limitation_notes": [], "unit_heading": "1. Measured columns and units",
        "unit_rows": unit_rows,
        "unit_table_note": "Stress and strain are measured values from your file. Only their "
                           "units were converted.",
        "summary_line": summary_line,
        "findings": check_data_quality_values(
            results["Engineering stress (MPa)"].tolist(),
            results["Engineering strain (dimensionless)"].tolist(),
            "stress", "strain", "the converted stress (MPa) and strain values"),
        "removed_rows": removed_rows, "graph_subtitle": "Measured stress and strain columns",
        "modulus_warning": None, "csv_name": "stress_strain_measured_converted.csv",
        "table_note": "The first two columns are your measured values with their units in the "
                      "header. The other columns are the same values converted to MPa, to a "
                      "fraction and to percent.",
        "signature_parts": ("direct", stress_column, strain_column, stress_unit, strain_unit),
    }


def axis_controls(axis_label, role, scope, numeric_columns, preferred):
    """Column, units, name and label for ONE axis of a plot. Returns a dict or None."""
    prefix = make_key(scope, axis_label)
    column = column_choice(f"{axis_label}-axis column", f"The numeric column for the {axis_label} axis.",
                           numeric_columns, preferred, key=make_key(prefix, "column"))
    if column is None:
        return None
    data_unit, suggestion = unit_select("Unit in the file", role, column, prefix,
                                        "The unit of the values in this column.")
    show_unit_hint(column, suggestion, data_unit)
    if data_unit is None:
        return None
    default_name = header_base_name(column) or ROLE_NAMES.get(role, "Value")
    name = st.text_input(f"{axis_label}-axis name", value=default_name,
                         key=make_key(prefix, "name", column),
                         help="The name shown on the graph and in the legend.").strip() or default_name
    table_units = unit_table_for(data_unit)
    if data_unit == OTHER_UNIT:
        unit_text = st.text_input("Unit text for the label (optional)",
                                  key=make_key(prefix, "unittext", column),
                                  help="Shown in the axis label. No conversion is done.").strip()
        plot_unit = OTHER_UNIT
    else:
        options = list(table_units)
        plot_unit = st.selectbox("Unit shown on the graph", options,
                                 index=options.index(data_unit),
                                 key=make_key(prefix, "plotunit", column, data_unit),
                                 help="The values are converted to this unit for the graph.")
        unit_text = unit_symbol(plot_unit)
    auto_label = f"{name} ({unit_text})" if unit_text else name
    custom_label = st.text_input("Custom axis label (optional)",
                                 key=make_key(prefix, "label", column),
                                 help=f"Leave blank to use: {auto_label}").strip()
    return {"column": column, "data_unit": data_unit, "plot_unit": plot_unit,
            "unit_text": unit_text, "name": name, "label": custom_label or auto_label}


def prepare_plot(table, numeric_columns, skipped, mode, file_name, removed_rows):
    """Setup for the plot-only graph modes (force vs extension / position / time, custom)."""
    settings = PLOT_MODE_SETTINGS[mode]
    scope = make_key("plot", mode)
    if len(numeric_columns) < 2:
        st.info("This file needs at least 2 columns that contain only numbers (and at least "
                "2 data rows) for an X-Y plot.")
        return None
    if mode == GRAPH_CUSTOM:
        x_preferred, y_preferred = recommend_custom_axes(numeric_columns)
    else:
        x_preferred = recommend_column(numeric_columns, settings["x_role"])
        y_preferred = recommend_column(numeric_columns, settings["y_role"])
    x_slot, y_slot = st.columns(2)
    with x_slot:
        with keyed_container("ui-card-columns"):
            st.header("2. X axis")
            x_axis = axis_controls("X", settings["x_role"], scope, numeric_columns, x_preferred)
    with y_slot:
        with keyed_container("ui-card-dimensions"):
            st.header("3. Y axis")
            y_axis = axis_controls("Y", settings["y_role"], scope, numeric_columns, y_preferred)
    if skipped:
        with st.expander("Columns that are not offered (they are not fully numeric)"):
            for column, reason in skipped:
                st.markdown(f"- **{escape_markdown(column)}**: {escape_markdown(reason)}")
    hint = displacement_hint(numeric_columns)
    if hint:
        st.caption(hint)
    if x_axis is None or y_axis is None:
        st.info("Choose a column and a unit for both axes. A unit is suggested only when the "
                "column header states it.")
        return None
    if x_axis["column"] == y_axis["column"]:
        st.error("Please fix this: the X-axis column and the Y-axis column must be different columns.")
        return None
    try:
        for axis in (x_axis, y_axis):
            axis["values"] = read_numeric_column(table, axis["column"])
            axis["plot_values"], axis["factor"] = convert_axis_values(
                axis["values"], axis["data_unit"], axis["plot_unit"], axis["column"])
    except InputError as error:
        st.error(f"Please fix this: {error}")
        return None

    with keyed_container("ui-card-plot-options"):
        st.header("Graph options")
        default_title = f"{y_axis['name']} vs {x_axis['name']}"
        title_left, title_right = st.columns([2, 1])
        with title_left:
            title = st.text_input("Graph title", value=default_title,
                                  key=make_key(scope, "title", x_axis["name"], y_axis["name"]),
                                  help="Shown above the graph and used in the report.").strip() or default_title
        with title_right:
            style = st.radio("Plot style", list(PLOT_STYLES), key=make_key(scope, "style"),
                             help="How the points are drawn. They are never sorted or smoothed.")
        mark_highest = st.checkbox(f"Mark the highest {y_axis['name']} value",
                                   value=True, key=make_key(scope, "mark", y_axis["name"]))

    y_values = y_axis["plot_values"]
    highest_index = y_values.index(max(y_values))
    stem = settings["stem"] or slugify(f"{y_axis['name']}_vs_{x_axis['name']}")

    def axis_range(axis):
        low, high = min(axis["plot_values"]), max(axis["plot_values"])
        return f"{format_value(low)} to {format_value(high)} {axis['unit_text']}".strip()

    plotted = pd.DataFrame({
        f"X original: {x_axis['column']} ({x_axis['data_unit']})": x_axis["values"],
        f"Y original: {y_axis['column']} ({y_axis['data_unit']})": y_axis["values"],
        f"X plotted: {x_axis['label']}": x_axis["plot_values"],
        f"Y plotted: {y_axis['label']}": y_axis["plot_values"],
    })
    setup_rows = [{
        "Axis": name, "Column": axis["column"], "Unit in the file": unit_symbol(axis["data_unit"]) or "none",
        "Unit on the graph": axis["unit_text"] or "none",
        "Conversion": ("none (values unchanged)" if axis["factor"] == 1.0 else
                       f"1 {axis['data_unit']} = {format_number(axis['factor'])} {axis['plot_unit']}"),
    } for name, axis in (("X", x_axis), ("Y", y_axis))]
    summary_rows = [
        ("Graph title", title), ("Rows plotted", str(len(y_values))),
        ("X range", axis_range(x_axis)), ("Y range", axis_range(y_axis)),
        (f"Highest {y_axis['name']} value",
         f"{format_value(y_values[highest_index])} {y_axis['unit_text']} at "
         f"{x_axis['name']} = {format_value(x_axis['plot_values'][highest_index])} "
         f"{x_axis['unit_text']} (data row {highest_index + 1}; the first row is used if it repeats)"),
    ]
    caption = "The points are drawn in the order of the file. " + (
        f"The {MAXIMUM_MARKER_NAME} circle marks the highest Y value." if mark_highest
        else "No point is marked.")
    return {
        "mode_name": mode, "graph_name": mode, "file_name": file_name, "title": title,
        "x": x_axis, "y": y_axis, "style": style, "mark_highest": mark_highest,
        "highest_index": highest_index, "stem": stem, "row_count": len(y_values),
        "removed_rows": removed_rows, "table": plotted, "setup_rows": setup_rows,
        "summary_rows": summary_rows, "graph_caption": caption,
        "findings": check_data_quality_values(
            y_axis["values"], x_axis["values"], y_axis["name"], x_axis["name"],
            "the plotted values (in the units of the file)"),
        "signature_parts": ("plot", mode, x_axis["column"], y_axis["column"],
                            x_axis["data_unit"], y_axis["data_unit"], x_axis["plot_unit"],
                            y_axis["plot_unit"], x_axis["label"], y_axis["label"], title,
                            style, mark_highest),
    }


# ---------------------------------------------------------------------------
# Single File mode: the dashboards
# ---------------------------------------------------------------------------

def show_stress_strain_dashboard(prepared, uploaded_file):
    """Results for both stress-strain graph modes (analysis and measured columns)."""
    results = prepared["results"]
    findings = prepared["findings"]
    checks_with_warnings = count_check_warnings(findings)
    tab_analysis, tab_quality, tab_downloads = st.tabs(
        ["Analysis", "Data quality", "Downloads and reports"])

    with tab_analysis:
        with keyed_container("ui-card-results"):
            st.header("4. Results")
            st.caption("Selected units and converted values: " + prepared["summary_line"])
            with st.expander("Show units and conversion factors"):
                show_unit_summary(prepared["unit_rows"], prepared["unit_table_note"])
            graph_column, side_column = st.columns([3, 2])
            with side_column:
                st.subheader("Maximum stress")
                max_row, max_stress, strain_at_max = find_maximum_row(results)
                show_metric_cards([
                    ("Maximum engineering stress", f"{max_stress:.2f} MPa"),
                    ("Engineering strain at maximum stress", f"{strain_at_max:.2f} %"),
                ], accent="crimson", stacked=True)
                st.caption(f"Found at data row {max_row + 1} of the CSV file. If the maximum "
                           "appears more than once, the first matching row is used. This is "
                           "only the highest calculated value in your file.")
                show_quality_status(
                    checks_with_warnings > 0,
                    f"Data quality: {checks_with_warnings} of 3 checks have warnings. Open the "
                    "Data quality tab to review them.",
                    "Data quality: none of the 3 checks found anything to review.")
                st.subheader("Graph download resolution")
                png_dpi = choose_png_resolution(
                    "single_png_resolution",
                    "This resolution is used for the graph download button under the graph.")
            with graph_column:
                st.subheader("Stress-strain graph")
                graph_area = st.container()   # filled below, after the elastic range is known

        modulus_estimate, modulus_problem = show_youngs_modulus_section(
            results, prepared["modulus_warning"])
        yield_result = show_yield_strength_section(results, modulus_estimate, modulus_problem)

        with graph_area:
            figure = make_figure(results, uploaded_file.name, color_for(0), yield_result,
                                 subtitle=prepared["graph_subtitle"])
            show_graph(figure, "Download graph (PNG)", "stress_strain_curve.png",
                       "single_graph_download", png_dpi)
            if yield_result is None:
                st.caption("The 0.2% offset line and the estimated yield point appear on this "
                           "graph after you enter a valid elastic strain range in section 5 "
                           "and a yield point can be estimated (see section 6). "
                           + graph_marker_caption(with_yield=False))
            else:
                st.caption(graph_marker_caption(with_yield=True))

    with tab_quality:
        show_data_quality_checks(findings)

    with tab_downloads:
        with keyed_container("ui-card-downloads"):
            st.header("8. Downloads and reports")
            st.caption("The graph PNG download button is under the graph in the Analysis tab.")
            st.subheader("Calculated table")
            st.caption(prepared["table_note"])
            with st.expander("Show calculated table"):
                st.dataframe(results)
            st.download_button(
                "Download calculated table (CSV)", data=results.to_csv(index=False).encode("utf-8"),
                file_name=prepared["csv_name"], mime="text/csv", key="single_table_download",
                help="Downloads the calculated table as a CSV file.")
        with keyed_container("ui-card-reports"):
            st.subheader("PDF and Word reports")
            st.caption("Both reports contain the units and settings, the maximum stress, the "
                       "Young's modulus and yield estimates (or the reason they are not "
                       "available), the graph, and the data quality findings. They are created "
                       "in memory, are based on the uploaded data and the elastic range you "
                       "selected, and are not certified test reports or verified "
                       "material-property certificates. The sample CSV is synthetic practice data.")
            min_text = st.session_state.get("modulus_min_strain", "")
            max_text = st.session_state.get("modulus_max_strain", "")
            signature = make_signature(
                "single", uploaded_file.name, file_fingerprint(uploaded_file),
                prepared["signature_parts"], min_text.strip(), max_text.strip())

            def build_content():
                analysis = analyze_specimen_range(results, min_text, max_text)
                return build_single_report_content(uploaded_file.name, prepared, figure, analysis)

            show_report_downloads(signature, build_content, "single",
                                  "stress_strain_report.pdf", "stress_strain_report.docx")


def show_plot_dashboard(plot, uploaded_file):
    """Results for the plot-only graph modes."""
    findings = plot["findings"]
    checks_with_warnings = count_check_warnings(findings)
    x_axis, y_axis = plot["x"], plot["y"]
    tab_plot, tab_quality, tab_downloads = st.tabs(["Plot", "Data quality", "Downloads and reports"])

    with tab_plot:
        with keyed_container("ui-card-results"):
            st.header("4. Plot")
            graph_column, side_column = st.columns([3, 2])
            with side_column:
                st.subheader("Plot summary")
                if plot["mark_highest"]:
                    index = plot["highest_index"]
                    show_metric_cards([
                        (f"Highest {y_axis['name']} value",
                         f"{format_value(y_axis['plot_values'][index])} {y_axis['unit_text']}".strip()),
                        (f"{x_axis['name']} at that point",
                         f"{format_value(x_axis['plot_values'][index])} {x_axis['unit_text']}".strip()),
                    ], accent="crimson", stacked=True)
                st.caption(f"{plot['row_count']} rows plotted. This graph shows your columns "
                           "as they are. No stress, strain, Young's modulus or yield strength "
                           "is calculated in this graph mode. To estimate them, use one of the "
                           "stress-strain graph modes.")
                show_quality_status(
                    checks_with_warnings > 0,
                    f"Data quality: {checks_with_warnings} of 3 checks have warnings. Open the "
                    "Data quality tab to review them.",
                    "Data quality: none of the 3 checks found anything to review.")
                st.subheader("Graph download resolution")
                png_dpi = choose_png_resolution(
                    "single_png_resolution",
                    "This resolution is used for the graph download button under the graph.")
                with st.expander("Show units and conversions"):
                    show_unit_summary(plot["setup_rows"],
                                      "Original values stay unchanged in the plotted-data table.")
            with graph_column:
                st.subheader(plot["graph_name"])
                figure = make_plot_figure(plot)
                show_graph(figure, f"Download {plot['graph_name'].lower()} graph (PNG)",
                           f"{plot['stem']}.png", "single_graph_download", png_dpi)
                st.caption(plot["graph_caption"])

    with tab_quality:
        show_data_quality_checks(findings, section_number=5)

    with tab_downloads:
        with keyed_container("ui-card-downloads"):
            st.header("6. Downloads and reports")
            st.caption("The graph PNG download button is under the graph in the Plot tab.")
            st.subheader("Plotted data")
            st.caption("Original values are kept next to the values plotted on the graph "
                       "(converted to the graph's units).")
            with st.expander("Show plotted data"):
                st.dataframe(plot["table"])
            st.download_button(
                f"Download {plot['graph_name'].lower()} data (CSV)",
                data=plot["table"].to_csv(index=False).encode("utf-8"),
                file_name=f"{plot['stem']}_data.csv", mime="text/csv", key="single_table_download",
                help="Downloads the plotted data as a CSV file.")
        with keyed_container("ui-card-reports"):
            st.subheader("PDF and Word reports")
            st.caption("Both reports contain the columns and units, the graph and the data "
                       "quality findings. They are created in memory, are based on the "
                       "uploaded data and your settings, and are not certified test reports "
                       "or verified material-property certificates. The sample CSV is "
                       "synthetic practice data.")
            signature = make_signature("single", uploaded_file.name,
                                       file_fingerprint(uploaded_file), plot["signature_parts"])
            show_report_downloads(
                signature, lambda: build_plot_report_content(plot, figure), "single",
                f"{plot['stem']}_report.pdf", f"{plot['stem']}_report.docx")


def run_single_file_mode():
    st.write("Upload one CSV file, choose a graph mode, and confirm the columns and units. "
             "You can calculate engineering stress and strain, use stress and strain that "
             "are already in the file, or plot any two numeric columns. Young's modulus and "
             "the 0.2% offset yield strength can be estimated from stress-strain data and an "
             "elastic range that you choose.")
    st.caption("A unit is only suggested when a column header states it, and you can always "
               "change it. The sample CSV is synthetic practice data, not real material data.")

    with keyed_container("ui-card-upload"):
        st.header("1. Upload CSV file")
        uploaded_file = st.file_uploader("CSV file", type=["csv"],
                                         help="Upload a CSV file with numeric measurement columns.")
        if uploaded_file is None:
            st.info("Upload a CSV file to begin.")
            return
        try:
            table, removed_rows = read_uploaded_csv(uploaded_file)
        except InputError as error:
            st.error(f"Could not read the file. {error}")
            return
        columns = list(table.columns)
        st.success(f"File loaded: {len(table)} data rows, {len(columns)} columns.")
        if removed_rows:
            st.info(empty_rows_notice(removed_rows))
        numeric_columns, skipped = find_numeric_columns(table)

    with keyed_container("ui-card-mode"):
        mode = st.radio("Graph mode", GRAPH_MODES, key="graph_mode",
                        help="Choose what the graph shows. Only the two stress-strain modes "
                             "can estimate Young's modulus and the 0.2% offset yield strength.")
        st.caption(GRAPH_MODE_HELP[mode])

    if mode == GRAPH_ANALYSIS:
        prepared = prepare_force_extension_analysis(table, columns, removed_rows)
    elif mode == GRAPH_DIRECT:
        prepared = prepare_direct_stress_strain(table, columns, removed_rows)
    else:
        plot = prepare_plot(table, numeric_columns, skipped, mode, uploaded_file.name, removed_rows)
        if plot is not None:
            show_plot_dashboard(plot, uploaded_file)
        return
    if prepared is not None:
        show_stress_strain_dashboard(prepared, uploaded_file)


# ---------------------------------------------------------------------------
# Batch Compare mode (force and extension files)
# ---------------------------------------------------------------------------

def load_specimen_data(uploaded_file, force_column, extension_column, force_unit, extension_unit):
    """Read, validate and convert ONE file. Returns the originals and the converted values."""
    table, removed_rows = read_uploaded_csv(uploaded_file)
    for column_name in (force_column, extension_column):
        if column_name not in table.columns:
            raise InputError(
                f"Column '{column_name}' was not found in this file. Columns in this file: "
                f"{', '.join(table.columns)}. Column names must match exactly (including "
                "capital letters).")
    force_original, extension_original = get_numeric_data(table, force_column, extension_column)
    force_n = convert_values(force_original, FORCE_TO_N[force_unit], force_column, force_unit, "N")
    extension_mm = convert_values(extension_original, LENGTH_TO_MM[extension_unit],
                                  extension_column, extension_unit, "mm")
    return force_original, extension_original, force_n, extension_mm, removed_rows


def run_batch_mode():
    st.write("Upload 2 or more tensile-test CSV files and compare their stress-strain curves "
             "on one graph. Each specimen also gets its own graph, and you can optionally "
             "estimate Young's modulus and the 0.2% offset yield strength for each specimen "
             "from an elastic strain range that you choose.")
    st.caption("All files share the same column names and the same force and extension units. "
               "Each specimen has its own area and gauge length. The app never changes, skips "
               "or corrects your data. The sample CSV is synthetic practice data, not real "
               "material data.")

    with keyed_container("ui-card-upload"):
        st.header("1. Upload CSV files")
        uploaded_files = st.file_uploader(
            "CSV files (2 or more)", type=["csv"], accept_multiple_files=True, key="batch_files",
            help="Upload 2 or more CSV files. Each file name is used as the specimen label.")
        if not uploaded_files:
            st.info("Upload 2 or more CSV files to begin.")
            return
        if len(uploaded_files) < 2:
            st.info(f"You have uploaded {len(uploaded_files)} file. Batch Compare needs 2 or "
                    "more. To analyze a single file, use Single File mode.")
            return
        names = [f.name for f in uploaded_files]
        duplicate_names = sorted({name for name in names if names.count(name) > 1})
        if duplicate_names:
            shown = ", ".join(escape_markdown(name) for name in duplicate_names)
            st.error(f"Some uploaded files have the same name: {shown}. The file name is used "
                     "as the specimen label, so please remove one of them or rename the file "
                     "and upload it again.")
            return
        st.success(f"{len(uploaded_files)} files uploaded.")

    with keyed_container("ui-card-shared"):
        st.header("2. Shared columns and units")
        st.write("Every file must contain these two columns, and their values must be in "
                 "these units. A unit is only suggested when the column name states it.")
        force_left, force_right = st.columns([2, 1])
        with force_left:
            force_column = st.text_input(
                "Force column name", value=DEFAULT_FORCE_COLUMN, key="batch_force_column",
                help="The force column name used in every file. It must match exactly.").strip()
        with force_right:
            force_unit, force_suggestion = unit_select(
                "Force unit", "force", force_column, "batch",
                "The unit of the values in the force column: N, kN or lbf.")
        show_unit_hint(force_column, force_suggestion, force_unit)
        extension_left, extension_right = st.columns([2, 1])
        with extension_left:
            extension_column = st.text_input(
                "Extension column name", value=DEFAULT_EXTENSION_COLUMN,
                key="batch_extension_column",
                help="The extension column name used in every file. It must match exactly.").strip()
        with extension_right:
            extension_unit, extension_suggestion = unit_select(
                "Extension unit", "extension", extension_column, "batch",
                "The unit of the values in the extension column: mm, cm or in.")
        show_unit_hint(extension_column, extension_suggestion, extension_unit)

    area_texts, gauge_texts = [], []
    with keyed_container("ui-card-dimensions"):
        st.header("3. Specimen dimensions")
        st.write("Enter the original cross-sectional area (mm²) and the original gauge length "
                 "(mm) of each specimen. The file name is the specimen label.")
        for index, uploaded_file in enumerate(uploaded_files):
            with st.container(border=True):
                st.markdown(f"**Specimen {index + 1}:** {escape_markdown(uploaded_file.name)}")
                area_column, gauge_column = st.columns(2)
                with area_column:
                    area_texts.append(st.text_input(
                        "Original cross-sectional area (mm²)", placeholder="e.g. 20",
                        key=f"batch_area_{index}_{uploaded_file.name}",
                        help="The cross-sectional area before the test, in mm²."))
                with gauge_column:
                    gauge_texts.append(st.text_input(
                        "Original gauge length (mm)", placeholder="e.g. 50",
                        key=f"batch_gauge_{index}_{uploaded_file.name}",
                        help="The gauge length before the test, in mm."))

    if not force_column or not extension_column:
        st.info("Enter both column names.")
        return
    if force_column == extension_column:
        st.error("The force column and the extension column must be different columns.")
        return
    if force_unit is None or extension_unit is None:
        st.info("Choose the force unit and the extension unit. A unit is suggested only when "
                "the column name states it.")
        return

    errors, waiting, notices, specimens = [], [], [], []
    for index, uploaded_file in enumerate(uploaded_files):
        name = uploaded_file.name
        try:
            (force_original, extension_original, force_n, extension_mm,
             removed_rows) = load_specimen_data(
                uploaded_file, force_column, extension_column, force_unit, extension_unit)
            if removed_rows:
                notices.append(empty_rows_notice(removed_rows, name))
            if not area_texts[index].strip() or not gauge_texts[index].strip():
                waiting.append(name)
                continue
            area_mm2 = read_positive_number(area_texts[index], "Original cross-sectional area (mm²)")
            gauge_length_mm = read_positive_number(gauge_texts[index], "Original gauge length (mm)")
        except InputError as error:
            errors.append((name, str(error)))
            continue
        results = calculate_stress_strain(
            force_original, extension_original, force_unit, extension_unit,
            force_n, extension_mm, area_mm2, gauge_length_mm)
        _, max_stress, strain_at_max = find_maximum_row(results)
        specimens.append({
            "name": name, "results": results, "max_stress": max_stress,
            "strain_at_max": strain_at_max, "area_mm2": area_mm2,
            "gauge_length_mm": gauge_length_mm, "removed_rows": removed_rows,
        })

    for notice in notices:
        st.info(notice)
    for name, message in errors:
        st.error(f'File "{escape_markdown(name)}" has a problem: {message}')
    if waiting:
        st.info("Enter the area and gauge length for: "
                f"{', '.join(escape_markdown(name) for name in waiting)}.")
    if errors or waiting:
        if errors:
            st.info("Fix the problem(s) above, or remove those files from the upload list, to "
                    "see the comparison. The app does not skip or change files by itself.")
        return

    all_findings = [check_data_quality(s["results"]) for s in specimens]
    specimens_with_warnings = sum(1 for f in all_findings if count_check_warnings(f))
    tab_comparison, tab_specimens, tab_quality, tab_reports = st.tabs(
        ["Comparison", "Specimens and estimates", "Data quality", "Reports"])

    with tab_comparison:
        with keyed_container("ui-card-results"):
            st.header("4. Comparison results")
            graph_column, notes_column = st.columns([3, 2])
            with notes_column:
                st.info("A comparison is most useful when the specimens and the test conditions "
                        "are comparable (for example the same material, specimen shape and "
                        "size, test speed and temperature). All values are estimates based on "
                        "the uploaded data, not verified material properties.")
                st.caption(
                    f"Units used: force {force_unit} → N (1 {force_unit} = "
                    f"{format_number(FORCE_TO_N[force_unit])} N); extension {extension_unit} → "
                    f"mm (1 {extension_unit} = {format_number(LENGTH_TO_MM[extension_unit])} mm). "
                    "Area and gauge length are entered directly in mm² and mm. Stress is in "
                    "MPa, strain in percent.")
                with st.expander("How to read the results"):
                    st.markdown(
                        "- Each dot on the combined graph marks the maximum-stress point of its "
                        "curve, in the color of that curve. The maximum is only the highest "
                        "calculated value in each file (the first matching row is used if it "
                        "repeats).\n"
                        "- If there are more specimens than curve colors, the colors repeat and "
                        "the line style changes (dashed, dash-dot, dotted).\n"
                        "- Young's modulus and yield strength are estimated only for specimens "
                        "where you enter an elastic strain range (section 5).\n"
                        "- An empty number cell in the summary table means \"not estimated\". "
                        "The two status columns give the reason.")
                show_quality_status(
                    specimens_with_warnings > 0,
                    f"Data quality: {specimens_with_warnings} of {len(specimens)} specimens have "
                    "at least one warning. Open the Data quality tab to review them.",
                    "Data quality: none of the 3 checks found anything to review in any specimen.")
                st.subheader("Graph download resolution")
                png_dpi = choose_png_resolution(
                    "batch_png_resolution",
                    "This resolution is used for every graph download button in this mode "
                    "(the combined graph and each specimen graph).")
            with graph_column:
                st.subheader("Combined graph")
                combined_figure = make_batch_figure(specimens)
                show_graph(combined_figure, "Download combined graph (PNG)",
                           "batch_combined_stress_strain_curves.png",
                           "batch_combined_graph_download", png_dpi)
        with keyed_container("ui-card-summary"):
            st.subheader("Summary table")
            summary_area = st.container()   # filled below, after the elastic ranges are known

    analyses, specimen_figures, range_texts = [], [], []
    with tab_specimens:
        with keyed_container("ui-card-specimens-intro"):
            st.header("5. Individual specimen graphs and estimates")
            st.write("Each specimen has its own graph. Look at the graph, then optionally enter "
                     "the elastic strain range (%) of the straight (linear) part of that "
                     "specimen's curve in the two boxes below it. The range applies to that "
                     "specimen only, and the app does **not** choose it for you. If both boxes "
                     "are blank, the specimen is still compared by its maximum stress.")
            st.caption(
                f"The {MAXIMUM_MARKER_NAME} circle marks each specimen's maximum-stress point, "
                f"and the curve color matches the combined graph. The dashed {YIELD_COLOR_NAME} "
                f"offset line and the {YIELD_COLOR_NAME} diamond (the yield point) are drawn only "
                "when a valid yield estimate exists for that specimen. These estimates are based "
                "on the elastic range you select and on the uploaded data. They are not verified "
                "material properties. The sample CSV is synthetic practice data, not real test data.")
        for position, specimen in enumerate(specimens):
            with keyed_container(f"ui-specimen-{position}"):
                st.subheader(f"Specimen {position + 1}: {escape_markdown(specimen['name'])}")
                graph_column, side_column = st.columns([3, 2])
                with graph_column:
                    graph_area = st.container()
                    st.markdown("**Elastic strain range for this specimen (optional)**")
                    range_left, range_right = st.columns(2)
                    with range_left:
                        min_text = st.text_input(
                            "Minimum engineering strain (%)", placeholder="e.g. 0",
                            key=f"batch_min_strain_{position}_{specimen['name']}",
                            help="Strain (in percent) where the linear part of this specimen's "
                                 "curve starts. Leave both boxes blank to skip.")
                    with range_right:
                        max_text = st.text_input(
                            "Maximum engineering strain (%)", placeholder="e.g. 0.4",
                            key=f"batch_max_strain_{position}_{specimen['name']}",
                            help="Strain (in percent) where the linear part of this specimen's "
                                 "curve ends. Leave both boxes blank to skip.")
                range_texts.append((min_text, max_text))
                analysis = analyze_specimen_range(specimen["results"], min_text, max_text)
                analyses.append(analysis)
                with side_column:
                    show_metric_cards([
                        ("Maximum engineering stress", f"{specimen['max_stress']:.2f} MPa"),
                        ("Strain at maximum stress", f"{specimen['strain_at_max']:.2f} %"),
                    ], accent="crimson", stacked=True)
                    show_specimen_estimates(analysis)
                with graph_area:
                    specimen_figure = make_figure(
                        specimen["results"], f"Specimen {position + 1}: {specimen['name']}",
                        color_for(position), analysis["yield_result"])
                    specimen_figures.append(specimen_figure)
                    show_graph(specimen_figure, "Download this graph (PNG)",
                               specimen_png_name(position, specimen["name"]),
                               f"specimen_graph_download_{position}", png_dpi)
                    if analysis["yield_result"] is None:
                        st.caption("The 0.2% offset line and the estimated yield point are drawn "
                                   "only when a valid yield estimate exists for this specimen. "
                                   + graph_marker_caption(with_yield=False))
                    else:
                        st.caption(graph_marker_caption(with_yield=True))

    with summary_area:
        summary = build_batch_summary(specimens, analyses)
        st.dataframe(summary, hide_index=True, column_config={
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
        })
        st.caption("The table shows 2 decimal places. The downloaded CSV keeps the full "
                   "calculated values. The full reason for a missing estimate is shown in "
                   "section 5. These estimates are based on your selected ranges and the "
                   "uploaded data. They are not verified material properties.")
        st.download_button(
            "Download summary table (CSV)", data=summary.to_csv(index=False).encode("utf-8"),
            file_name="batch_summary.csv", mime="text/csv", key="batch_summary_download",
            help="Downloads the summary table as a CSV file.")

    with tab_quality:
        with keyed_container("ui-card-quality"):
            st.header("6. Data quality checks")
            st.write("These checks look at the converted values (N and mm) of each file. They "
                     "are **warnings for you to review, not proof that the data is invalid**. "
                     "The app never deletes, reorders, zero-corrects or smooths your data, and "
                     "every row is used in the graphs and summary.")
            st.caption("Row numbers are data rows: data row 1 is the first row under the CSV "
                       "header (line 2 of the file).")
            for specimen, findings in zip(specimens, all_findings):
                with st.expander(f"{escape_markdown(specimen['name'])}: "
                                 f"{count_check_warnings(findings)} of 3 checks have warnings"):
                    show_quality_check_items(findings)

    with tab_reports:
        with keyed_container("ui-card-reports"):
            st.header("7. PDF and Word reports")
            st.write("Create a PDF report or an editable Word report with a summary page "
                     "(comparison table and combined graph) and one section for every "
                     "specimen. Each specimen section has its dimensions, maximum stress, "
                     "elastic range, Young's modulus and yield results (or the reason they are "
                     "not available), its graph, and its data quality findings.")
            st.caption("The reports are created in memory from the results shown on this page, "
                       "and nothing is saved on your computer except the files you download. "
                       "They are based on the uploaded data and the elastic strain ranges you "
                       "entered. They are not certified test reports or verified "
                       "material-property certificates. The sample CSV is synthetic practice data.")
            signature = make_signature(
                "batch", [(f.name, file_fingerprint(f)) for f in uploaded_files],
                force_column, extension_column, force_unit, extension_unit,
                [(a.strip(), g.strip()) for a, g in zip(area_texts, gauge_texts)],
                [(low.strip(), high.strip()) for low, high in range_texts])

            def build_content():
                return build_batch_report_content(
                    specimens, analyses, specimen_figures, combined_figure,
                    force_column, extension_column, force_unit, extension_unit)

            show_report_downloads(signature, build_content, "batch",
                                  "batch_stress_strain_report.pdf",
                                  "batch_stress_strain_report.docx")


# ---------------------------------------------------------------------------
# The page
# ---------------------------------------------------------------------------

def main():
    st.set_page_config(page_title="Stress-Strain Curve Analyzer", page_icon="📈", layout="wide")
    load_styles()
    with keyed_container("ui-shell"):
        show_html(build_hero_html())
        with keyed_container("ui-mode-bar"):
            mode = st.radio(
                "Mode", [MODE_SINGLE, MODE_BATCH], horizontal=True, key="app_mode",
                help="Single File analyzes or plots one file. Batch Compare overlays several "
                     "force-extension tests on one graph.")
        with st.expander("Quick guide and formulas"):
            st.markdown(
                "**How to use this app**\n\n"
                "1. Choose **Single File** (one file) or **Batch Compare** (several tests).\n"
                "2. Upload your CSV file(s). In Single File mode, choose a **graph mode**.\n"
                "3. Choose the columns and confirm the unit of every one. A unit is only "
                "suggested when the column header states it; you can always change it.\n"
                "4. For stress-strain analysis, enter the original cross-sectional area and "
                "gauge length. For measured stress and strain, no dimensions are needed.\n"
                "5. Use the tabs: review the graph, optionally enter an elastic strain range "
                "for Young's modulus and the 0.2% offset yield strength, check the "
                "data-quality warnings, then download graphs, tables and reports.\n\n"
                "**Formulas**\n\n"
                "- Engineering stress (MPa) = force (N) ÷ original cross-sectional area (mm²)\n"
                "- Engineering strain = extension (mm) ÷ original gauge length (mm); shown as a "
                "fraction and in percent (× 100)\n"
                "- Extension from position (only if you confirm it): extension = ± (position − "
                "reference position). Crosshead position is not specimen extension.\n"
                "- Young's modulus = slope of a least-squares line through stress versus strain "
                "in the elastic range you choose (slope in MPa ÷ 1000 = GPa)\n"
                "- 0.2% offset yield strength = stress where a line with that slope, shifted by "
                "0.002 strain, meets the measured curve (interpolated, never extrapolated)\n\n"
                "**Graph markers**\n\n"
                f"- {MAXIMUM_MARKER_NAME.capitalize()} circle: maximum-stress point (or the "
                "highest Y value in a plot)\n"
                f"- Dashed {YIELD_COLOR_NAME} line and {YIELD_COLOR_NAME} diamond: 0.2% offset "
                "line and estimated yield point")
        if mode == MODE_SINGLE:
            run_single_file_mode()
        else:
            run_batch_mode()


main()
