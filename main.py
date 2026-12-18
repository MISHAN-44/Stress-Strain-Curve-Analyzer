"""
Stress-Strain-Curve-Analyzer - command-line version (with unit selection)

What this program does:
  1. Asks you for a CSV file, column names, area and gauge length,
     AND the unit of each (you choose from simple menus).
  2. Loads and validates the tensile-test data.
  3. Converts everything to N, mm and mm^2.
  4. Calculates engineering stress (MPa) and engineering strain.
  5. Prints the maximum engineering stress in the data and the strain (%) at that row.
  6. Saves the calculated table to output/calculated_stress_strain.csv.
  7. Plots the curve (with the maximum-stress point marked in red),
     saves it to output/stress_strain_curve.png, and shows it.
  8. Asks for a strain range (%) that YOU choose and estimates Young's modulus
     from a straight-line fit of stress vs strain in that range.

Units are never guessed from column names. You must choose them.
The raw force and extension values are never changed (no zeroing, no shifting);
the converted values are stored in separate columns.
The sample data is synthetic and is only for learning how the software works.
"""

import math
import sys
from pathlib import Path

import matplotlib.pyplot as plt
import pandas as pd

# ---------------------------------------------------------------------------
# Settings
# ---------------------------------------------------------------------------

# The folder that contains this main.py file. Relative paths are based on it.
PROJECT_FOLDER = Path(__file__).resolve().parent

DEFAULT_CSV_PATH = "data/sample_tensile_test.csv"
DEFAULT_FORCE_COLUMN = "Force_N"
DEFAULT_EXTENSION_COLUMN = "Extension_mm"

OUTPUT_FOLDER = PROJECT_FOLDER / "output"
OUTPUT_PLOT_PATH = OUTPUT_FOLDER / "stress_strain_curve.png"
OUTPUT_TABLE_PATH = OUTPUT_FOLDER / "calculated_stress_strain.csv"

# Strain (%) is calculated, so a value like 0.4 may be stored as
# 0.40000000000000002. This tiny allowance makes the range edges truly inclusive.
STRAIN_TOLERANCE_PERCENT = 1e-9

# NEW: Conversion factors to the units used in the calculation (N, mm, mm^2).
FORCE_TO_N = {"N": 1.0, "kN": 1000.0, "lbf": 4.4482216152605}
LENGTH_TO_MM = {"mm": 1.0, "cm": 10.0, "in": 25.4}
AREA_TO_MM2 = {"mm²": 1.0, "cm²": 100.0, "in²": 645.16}


class InputError(Exception):
    """A problem with the user's input or file that we can explain simply."""


# ---------------------------------------------------------------------------
# Asking the user for input
# ---------------------------------------------------------------------------

def ask_text(question, default):
    """Ask a question. If the user just presses Enter, use the default."""
    answer = input(f"{question} [{default}]: ").strip()
    return answer if answer else default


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


def ask_positive_number(question):
    """Keep asking until the user enters a positive, finite number."""
    while True:
        number = text_to_float(input(f"{question}: "))
        if number is None:
            print("  Please enter a number, for example 20 or 12.5.")
        elif not math.isfinite(number) or number <= 0:
            print("  The value must be a positive, finite number (greater than 0).")
        else:
            return number


def ask_finite_number(question):
    """Keep asking until the user enters a finite number (it may be zero)."""
    while True:
        number = text_to_float(input(f"{question}: "))
        if number is None:
            print("  Please enter a number, for example 0.1 or 0.5.")
        elif not math.isfinite(number):
            print("  The value must be a finite number (not NaN or infinity).")
        else:
            return number


def ask_unit(question, unit_options):  # NEW
    """
    Show a numbered menu and keep asking until the user types a valid number.
    There is NO default: the user must choose, so units are never guessed.
    """
    names = list(unit_options)
    choices = {str(number): name for number, name in enumerate(names, start=1)}

    while True:
        print(f"\n{question}")
        for number, name in choices.items():
            print(f"  {number}. {name}")
        answer = input(f"Enter a number from 1 to {len(names)}: ").strip()
        if answer in choices:
            return choices[answer]
        print(f"  '{answer}' is not a valid choice. Please type 1 to {len(names)}.")


# ---------------------------------------------------------------------------
# Loading and validating the CSV
# ---------------------------------------------------------------------------

def resolve_csv_path(path_text):
    """Relative paths are treated as relative to the folder containing main.py."""
    # Remove quotes that Windows adds when you use "Copy as path".
    path_text = path_text.strip('"').strip("'")
    path = Path(path_text).expanduser()
    if not path.is_absolute():
        path = PROJECT_FOLDER / path
    return path


def load_csv(path):
    """Read the CSV file as text so we can check every value ourselves."""
    if not path.exists():
        raise InputError(f"CSV file not found: {path}")
    if not path.is_file():
        raise InputError(f"This path is a folder, not a file: {path}")

    try:
        # dtype=str keeps every value exactly as written in the file.
        # skip_blank_lines=False keeps blank lines as rows, so row numbers
        # in error messages match the real lines in the file.
        return pd.read_csv(
            path,
            dtype=str,
            keep_default_na=False,
            skip_blank_lines=False,
            encoding="utf-8-sig",
        )
    except pd.errors.EmptyDataError:
        raise InputError(f"The CSV file is empty: {path}")
    except pd.errors.ParserError as error:
        raise InputError(f"The CSV file could not be parsed (check the commas): {error}")
    except UnicodeDecodeError:
        raise InputError("The CSV file is not plain text (UTF-8). Save it as CSV and try again.")
    except OSError as error:
        raise InputError(f"The CSV file could not be read: {error}")


def check_columns(table, force_column, extension_column):
    """Make sure the chosen column names exist in the file."""
    available = list(table.columns)
    for name in (force_column, extension_column):
        if name not in available:
            raise InputError(
                f"Column '{name}' was not found in the CSV file.\n"
                f"  Columns in the file: {', '.join(available)}\n"
                "  Column names must match exactly (including capital letters)."
            )
    if force_column == extension_column:
        raise InputError("The force column and the extension column must be different columns.")


def describe_row(position):
    """Describe a row. 'position' starts at 0 for the first data row."""
    data_row = position + 1
    file_line = position + 2  # line 1 of the file is the header
    return f"data row {data_row} (line {file_line} of the CSV file)"


def convert_cell_to_number(raw_value, column_name, position):
    """Convert one CSV value to a number, or stop with a clear error."""
    where = describe_row(position)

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
    if len(table) < 2:
        raise InputError(
            f"The CSV file needs at least 2 data rows, but it has {len(table)}."
        )

    force_values = []
    extension_values = []
    raw_pairs = zip(table[force_column], table[extension_column])
    for position, (raw_force, raw_extension) in enumerate(raw_pairs):
        force_values.append(convert_cell_to_number(raw_force, force_column, position))
        extension_values.append(convert_cell_to_number(raw_extension, extension_column, position))

    return force_values, extension_values


# ---------------------------------------------------------------------------
# Unit conversion  (NEW)
# ---------------------------------------------------------------------------

def convert_values(values, factor, column_name, unit, canonical_unit):  # NEW
    """Multiply every value by the conversion factor (the original list is not changed)."""
    converted = []
    for position, value in enumerate(values):
        result = value * factor
        if not math.isfinite(result):
            raise InputError(
                f"Column '{column_name}': the value {value} {unit} in "
                f"{describe_row(position)} is too large to convert to {canonical_unit}."
            )
        converted.append(result)
    return converted


def convert_dimension(value, factor, label, unit, canonical_unit):  # NEW
    """Convert one specimen dimension and check that the result is positive and finite."""
    converted = value * factor
    if not math.isfinite(converted) or converted <= 0:
        raise InputError(
            f"{label} ({value:g} {unit}) cannot be converted to a positive, "
            f"finite value in {canonical_unit}."
        )
    return converted


def format_number(value):  # NEW
    """Show a number without extra zeros (and without floating-point noise)."""
    return format(value, ".14g")


def print_unit_summary(  # NEW
    force_unit, extension_unit, area_value, area_unit, area_mm2,
    gauge_value, gauge_unit, gauge_length_mm,
):
    """Show the units you selected and the converted values used in the calculation."""
    print("\nUnits you selected and the values used in the calculation:")
    print(f"  Force column:      {force_unit}  "
          f"(1 {force_unit} = {format_number(FORCE_TO_N[force_unit])} N)")
    print(f"  Extension column:  {extension_unit}  "
          f"(1 {extension_unit} = {format_number(LENGTH_TO_MM[extension_unit])} mm)")
    print(f"  Cross-sectional area: {format_number(area_value)} {area_unit} "
          f"= {format_number(area_mm2)} mm²")
    print(f"  Gauge length:         {format_number(gauge_value)} {gauge_unit} "
          f"= {format_number(gauge_length_mm)} mm")
    print("  All calculations use N, mm and mm². Stress is in MPa.")


# ---------------------------------------------------------------------------
# Calculations
# ---------------------------------------------------------------------------

def calculate_stress_strain(  # NEW: now also keeps the original values and their units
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


# ---------------------------------------------------------------------------
# Maximum stress
# ---------------------------------------------------------------------------

def print_maximum_stress(results):
    """Print the highest engineering stress in the loaded data and the strain at that row."""
    # idxmax() returns the label of the FIRST row that has the highest value,
    # so if the maximum appears more than once, the first match is used.
    max_row = results["Engineering stress (MPa)"].idxmax()

    max_stress = results.loc[max_row, "Engineering stress (MPa)"]
    strain_at_max = results.loc[max_row, "Engineering strain (%)"]

    print("\nMaximum engineering stress in the loaded data:")
    print(f"  Maximum engineering stress: {max_stress:.2f} MPa")
    print(f"  Engineering strain at that row: {strain_at_max:.2f} %")
    print(f"  (found at data row {max_row + 1} of the CSV file)")


# ---------------------------------------------------------------------------
# Saving the calculated table
# ---------------------------------------------------------------------------

def save_calculated_table(results):
    """Save the calculated table as a CSV file (without the pandas row index)."""
    try:
        OUTPUT_FOLDER.mkdir(parents=True, exist_ok=True)  # create 'output' if missing
        results.to_csv(OUTPUT_TABLE_PATH, index=False)
    except OSError as error:
        raise InputError(
            f"The calculated table could not be saved to {OUTPUT_TABLE_PATH}: {error}\n"
            "  If this file is open in Excel or another program, close it and try again."
        )

    print(f"Calculated table saved to: {OUTPUT_TABLE_PATH}")


# ---------------------------------------------------------------------------
# Plotting
# ---------------------------------------------------------------------------

def mark_maximum_point(axis, results):
    """Put a red marker and a short label on the highest-stress point."""
    # Same rule as the printed summary: idxmax() picks the FIRST highest row.
    max_row = results["Engineering stress (MPa)"].idxmax()
    max_stress = results.loc[max_row, "Engineering stress (MPa)"]
    strain_at_max = results.loc[max_row, "Engineering strain (%)"]

    # Red dot on the curve (zorder=3 draws it on top of the line).
    axis.plot(strain_at_max, max_stress, marker="o", color="red",
              markersize=8, linestyle="none", zorder=3)

    # Add some empty space above the curve so the label fits inside the graph.
    bottom, top = axis.get_ylim()
    axis.set_ylim(bottom, top + 0.15 * (top - bottom))

    # Put the label on the left of the point if the point is in the right half
    # of the graph, otherwise on the right, so the label stays inside the graph.
    strain_values = results["Engineering strain (%)"]
    middle = (strain_values.min() + strain_values.max()) / 2
    if strain_at_max > middle:
        offset, alignment = (-15, 30), "right"
    else:
        offset, alignment = (15, 30), "left"

    axis.annotate(
        f"Max stress: {max_stress:.2f} MPa\nStrain: {strain_at_max:.2f} %",
        xy=(strain_at_max, max_stress),
        xytext=offset,
        textcoords="offset points",
        ha=alignment,
        bbox={"boxstyle": "round", "facecolor": "white", "edgecolor": "red"},
        arrowprops={"arrowstyle": "->", "color": "red"},
    )


def plot_and_save(results):
    """Draw the stress-strain curve, save it as a PNG, then show it."""
    figure, axis = plt.subplots(figsize=(8, 5))
    axis.plot(
        results["Engineering strain (%)"],
        results["Engineering stress (MPa)"],
        linewidth=2,
    )
    mark_maximum_point(axis, results)
    axis.set_xlabel("Engineering strain (%)")
    axis.set_ylabel("Engineering stress (MPa)")
    axis.set_title("Engineering Stress-Strain Curve")
    axis.grid(True, alpha=0.3)
    figure.tight_layout()

    try:
        OUTPUT_FOLDER.mkdir(exist_ok=True)  # create 'output' if it is missing
        figure.savefig(OUTPUT_PLOT_PATH, dpi=150)
    except OSError as error:
        raise InputError(f"The plot could not be saved to {OUTPUT_PLOT_PATH}: {error}")

    print(f"Plot saved to: {OUTPUT_PLOT_PATH}")
    print("Showing the plot. Close the plot window to continue.")
    plt.show()
    plt.close(figure)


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
            "At least 2 are needed.\n"
            f"  Strain in your data goes from {strain_percent.min():.4g} % "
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


def ask_strain_range(results):
    """Ask for a strain range until it is valid. Return the selected rows and the range."""
    print("\n--- Young's modulus estimate ---")
    print("Choose the strain range (%) that you think is the straight (linear) part")
    print("of the curve. The program does NOT decide this range for you.")
    print("(Press Ctrl+C to cancel.)")

    while True:
        min_percent = ask_finite_number("Minimum engineering strain (%)")
        max_percent = ask_finite_number("Maximum engineering strain (%)")
        try:
            selected = select_points_in_range(results, min_percent, max_percent)
            return selected, min_percent, max_percent
        except InputError as error:
            print(f"\n  Invalid range: {error}")
            print("  Please enter the range again.\n")


def estimate_youngs_modulus(results):
    """Fit stress vs strain in the user's range and report the slope in GPa."""
    selected, min_percent, max_percent = ask_strain_range(results)

    # Stress (MPa) divided by strain (dimensionless) gives MPa. 1 GPa = 1000 MPa.
    slope_mpa = calculate_slope(
        selected["Engineering strain (dimensionless)"].tolist(),
        selected["Engineering stress (MPa)"].tolist(),
    )
    modulus_gpa = slope_mpa / 1000

    print("\nEstimated Young's modulus from your selected strain range:")
    print(f"  Strain range used: {min_percent} % to {max_percent} %")
    print(f"  Data points used: {len(selected)}")
    print(f"  Estimated Young's modulus: {modulus_gpa:.2f} GPa")
    if modulus_gpa <= 0:
        print("  Warning: the fitted slope is zero or negative. Check your strain range.")
    print("  This is only an estimate from the range you chose.")
    print("  It is not a verified material property.")


# ---------------------------------------------------------------------------
# Main program
# ---------------------------------------------------------------------------

def main():
    print("=== Stress-Strain Curve Analyzer ===")
    print("Press Enter to accept the value shown in [brackets].")
    print("Relative file paths start from the folder that contains main.py.")
    print("You must choose the unit of every value. Units are never guessed.\n")

    try:
        # 1. Ask for inputs (NEW: each value is followed by a unit menu)
        path_text = ask_text("CSV file path", DEFAULT_CSV_PATH)
        force_column = ask_text("Force column name", DEFAULT_FORCE_COLUMN).strip()
        force_unit = ask_unit("Unit of the FORCE column:", FORCE_TO_N)
        extension_column = ask_text("Extension column name", DEFAULT_EXTENSION_COLUMN).strip()
        extension_unit = ask_unit("Unit of the EXTENSION column:", LENGTH_TO_MM)
        area_value = ask_positive_number("\nOriginal cross-sectional area (number only)")
        area_unit = ask_unit("Unit of the cross-sectional AREA:", AREA_TO_MM2)
        gauge_value = ask_positive_number("\nOriginal gauge length (number only)")
        gauge_unit = ask_unit("Unit of the GAUGE LENGTH:", LENGTH_TO_MM)

        # 2. NEW: convert the specimen dimensions to mm^2 and mm
        area_mm2 = convert_dimension(
            area_value, AREA_TO_MM2[area_unit],
            "Original cross-sectional area", area_unit, "mm²",
        )
        gauge_length_mm = convert_dimension(
            gauge_value, LENGTH_TO_MM[gauge_unit],
            "Original gauge length", gauge_unit, "mm",
        )

        # 3. Load and validate the data
        csv_path = resolve_csv_path(path_text)
        table = load_csv(csv_path)
        check_columns(table, force_column, extension_column)
        force_original, extension_original = get_numeric_data(
            table, force_column, extension_column
        )
        print(f"\nLoaded {len(force_original)} valid data rows from: {csv_path}")

        # 4. NEW: convert force to N and extension to mm (original values are kept)
        force_n = convert_values(
            force_original, FORCE_TO_N[force_unit], force_column, force_unit, "N"
        )
        extension_mm = convert_values(
            extension_original, LENGTH_TO_MM[extension_unit],
            extension_column, extension_unit, "mm",
        )
        print_unit_summary(
            force_unit, extension_unit, area_value, area_unit, area_mm2,
            gauge_value, gauge_unit, gauge_length_mm,
        )

        # 5. Calculate (using the converted N, mm and mm^2 values)
        results = calculate_stress_strain(
            force_original, extension_original, force_unit, extension_unit,
            force_n, extension_mm, area_mm2, gauge_length_mm,
        )

        # 6. Print the maximum stress and the strain at that row
        print_maximum_stress(results)

        # 7. Save the calculated table
        save_calculated_table(results)

        # 8. Plot (the maximum point is marked in red)
        plot_and_save(results)

        # 9. Estimate Young's modulus from a strain range chosen by the user.
        estimate_youngs_modulus(results)

    except InputError as error:
        print(f"\nError: {error}")
        sys.exit(1)
    except (KeyboardInterrupt, EOFError):
        print("\nCancelled.")
        sys.exit(1)


if __name__ == "__main__":
    main()