# Stress-Strain Curve Analyzer

## Live Demo

[Launch Stress-Strain Curve Analyzer](https://stress-strain-analyzer-2427013.streamlit.app)



A beginner-friendly Python project that turns tensile-test CSV data into engineering stress-strain curves. It runs locally in your browser (Streamlit), and a simple command-line version is also included.

> **Important:** `data/sample_tensile_test.csv` is **synthetic practice data**. It was invented to show how the app works. It is not real experimental data, and results calculated from it are not real material properties.

## Features

### Single File mode (browser app)

- Upload one CSV file and choose its force and extension columns.
- Choose the unit of every value yourself. The app never guesses units from column names.
- Calculate engineering stress (MPa) and engineering strain (dimensionless and %).
- Show the maximum engineering stress and the strain at that point, marked on the graph.
- Estimate Young's modulus (GPa) from an elastic strain range that **you** choose.
- Estimate the 0.2% offset yield strength from that same range. The offset line and yield point are drawn on the graph.
- Show data-quality warnings (duplicate force-extension pairs, repeated extension values, extension decreases).
- Download the graph as a PNG (100, 200 or 300 DPI), the calculated table as a CSV, and a PDF or editable Word (.docx) report.

### Batch Compare mode (browser app)

- Upload 2 or more CSV files that share the same column names and the same force and extension units.
- Enter each specimen's area (mm²) and gauge length (mm) separately.
- See all curves on one combined graph with the maximum-stress points marked, plus a separate graph for each specimen.
- Optionally enter an elastic strain range for each specimen to estimate its own Young's modulus and 0.2% offset yield strength.
- Download a summary table (`batch_summary.csv`), PNG graphs at the resolution you select, and a PDF or Word report with a summary and one section per specimen.
- Invalid files are reported by name. The app never skips or changes a file silently.

### Command-line version (`main.py`)

- Asks for a CSV path, column names, and menus for each unit (force, extension, area, gauge length).
- Validates the data, converts units, and prints the maximum engineering stress.
- Saves `output/calculated_stress_strain.csv` and `output/stress_strain_curve.png`, and shows the graph.
- Estimates Young's modulus from a strain range that you enter.
- It does not include the yield-strength estimate, data-quality checks, Batch Compare, or PDF/Word reports. Those are in the browser app.

## How the calculations work

```
Engineering stress (MPa)           = force (N) / original cross-sectional area (mm²)
Engineering strain (dimensionless) = extension (mm) / original gauge length (mm)
Engineering strain (%)             = engineering strain (dimensionless) × 100
```

- **Units:** everything is converted to N, mm and mm² before calculating. Supported units: force in N, kN or lbf; length in mm, cm or in; area in mm², cm² or in².
- **Young's modulus:** the slope of a least-squares line through stress versus strain, using the points inside the strain range you enter. Slope in MPa ÷ 1000 gives GPa.
- **0.2% offset yield strength:** the stress where a line with that slope, shifted by 0.002 strain, meets the measured curve. The result is interpolated between two measured points and is never extrapolated.
- **Your data stays as it is:** raw values are never zeroed, shifted, sorted, deleted or smoothed.

## Limitations

- Results depend entirely on the uploaded data, the units you select, and the dimensions and elastic ranges you enter.
- The app does **not** detect the elastic range automatically. A different range can give a different modulus and yield strength.
- Young's modulus and yield strength are **estimates**. They are not certified test results or verified material properties.
- The PDF and Word reports are based on uploaded data. They are not certified test reports.
- Only engineering stress and strain (based on the original area and gauge length) are calculated.
- The data-quality checks are warnings to review, not proof that data is wrong.
- Do not use this project for certification, design or safety decisions.

## Installation

You need a recent version of Python 3. Open a terminal in the project folder (the folder that contains `requirements.txt`) and run:

```
python -m pip install -r requirements.txt
```

On Windows, if `python` is not recognized, try `py -m pip install -r requirements.txt`.

## Run the app

```
python -m streamlit run app.py
```

The app opens in your browser. If it does not, open `http://localhost:8501`. It runs locally on your computer and is not published online. Press `Ctrl + C` in the terminal to stop it.

### Try it with the sample file

1. Choose **Single File** mode and upload `data/sample_tensile_test.csv`.
2. Select `Force_N` with unit **N**, and `Extension_mm` with unit **mm**.
3. Enter an area of `20` **mm²** and a gauge length of `50` **mm**. The sample data was invented for these demo values.
4. Look at the graph, then enter an elastic strain range such as `0` and `0.4` (%) to see the modulus and yield estimates.
5. Remember that these results come from synthetic data and are not real material properties.

## Run the command-line version

```
python main.py
```

Press Enter to accept the defaults shown in `[brackets]`, then choose each unit from the menus. Results are saved in the `output/` folder, which is created automatically.

## CSV format

- The first row must be a header row, followed by at least 2 data rows.
- The force and extension columns must contain only finite numbers. Blank, non-numeric, `NaN` and infinite values are reported with their row number.
- The sample file uses these column names. You can use other names, but they must match your file exactly, including capital letters.

| Column | Meaning | Unit used in the sample |
|---|---|---|
| `Force_N` | Force | N |
| `Extension_mm` | Extension | mm |

Example:

```
Force_N,Extension_mm
0,0.00
560,0.02
1120,0.04
```

## Project structure

```
Stress-Strain-Curve-Analyzer/
├── app.py                  # Streamlit browser app (Single File and Batch Compare)
├── main.py                 # Command-line version
├── requirements.txt        # Python packages
├── README.md
├── .gitignore
├── .streamlit/
│   └── config.toml         # Light and dark theme settings
├── data/
│   └── sample_tensile_test.csv   # Synthetic practice data
└── output/                 # Created by main.py (not tracked by Git)
```

## Troubleshooting

- **`python` is not recognized (Windows):** use `py` instead, for example `py -m pip install -r requirements.txt`.
- **`ModuleNotFoundError`:** install the packages with `python -m pip install -r requirements.txt` in the same terminal and Python that you use to run the app.
- **`streamlit` is not recognized:** run it as `python -m streamlit run app.py`.
- **Port 8501 is already in use:** stop the other app with `Ctrl + C`, or run `python -m streamlit run app.py --server.port 8502`.
- **Theme warnings in the terminal:** your Streamlit version may be old. Upgrade with `python -m pip install --upgrade -r requirements.txt`.
- **Word report does not work:** install `python-docx` (not a package named `docx`) with `python -m pip install -r requirements.txt`, then restart the app.
- **PDF/Word download buttons disappeared:** you changed an input after creating the reports. Click **Create PDF and Word reports** again.
- **"Column not found" or "non-numeric value" errors:** check the exact column names, and make sure the file has a header row and numeric values only.
- **The command-line version cannot save a file:** close the CSV or PNG if it is open in Excel or an image viewer, then run it again.
- **The command-line version waits after showing the graph:** close the graph window to continue.

## Screenshots

No screenshots are included yet. To add some:

1. Create a folder named `docs/screenshots/` in the project.
2. Save your screenshots there, for example `single-file-mode.png`.
3. Add them to this section with Markdown such as `![Single File mode](docs/screenshots/single-file-mode.png)`. Add the line only after the image file exists, so the link is not broken.

If a screenshot uses the sample CSV, mention in the caption that the data is synthetic.

## Technology and acknowledgements

- [Python](https://www.python.org/) for the programming language.
- [Streamlit](https://streamlit.io/) for the browser interface.
- [pandas](https://pandas.pydata.org/) for reading and processing CSV data.
- [Matplotlib](https://matplotlib.org/) for the graphs and PDF reports.
- [python-docx](https://python-docx.readthedocs.io/) for the Word reports.

## License

No license file is included yet. Add one before sharing the project if you want others to reuse it.
