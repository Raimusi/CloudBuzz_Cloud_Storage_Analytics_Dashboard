import os
import re
import warnings
import subprocess
import tempfile
import shutil
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from datetime import datetime

import numpy as np
import pandas as pd

# Optional image support for the soft liquid-gradient workspace background.
try:
    from PIL import Image, ImageDraw, ImageFilter, ImageTk
    PIL_AVAILABLE = True
except ImportError:
    PIL_AVAILABLE = False


# ============================================================
# cloudbuzz - SINGLE FILE ANALYTICS DASHBOARD
# Charts are drawn with Tkinter Canvas. No Matplotlib needed.
# ============================================================

APP_TITLE = "CLOUDBUZZ | Electric Cloud Intelligence"

# Aurora Fusion palette: blue + violet + mint + coral.
BG = "#F7F8FF"
NAVY = "#151A35"
BLUE = "#5271FF"
PURPLE = "#9B6BFF"
GREEN = "#19B99A"
ORANGE = "#FF9B62"
RED = "#F16B91"
CYAN = "#35C8E8"
TEXT = "#252B48"
MUTED = "#8991AA"
WHITE = "#FFFFFF"
BORDER = "#E2E5F2"
DARK_PANEL = "#191F40"

# Background-art colours.
ART_BLUE = "#829BFF"
ART_VIOLET = "#C0A0FF"
ART_MINT = "#8BE2D6"
ART_CORAL = "#FFC0CF"

AGGREGATE_RE = (
    r"European Union|Euro area|EU[- ]?\d+|EA\d+|"
    r"European Free Trade Association|EFTA"
)

DATA = pd.DataFrame()
QUALITY = {}
SOURCE_NAME = ""
LAST_RESULTS = {}
MODEL_VALIDATION = pd.DataFrame()
MODEL_METRICS = {}
BCD_RECOMMENDATIONS = []
CURRENT_KEY = None
WORKSHEETS = []
WORKSHEET_LOOKUP = {}
TABLE_WINDOW = None
TABLE_NOTEBOOK = None
TABLE_TREES = {}
TABLE_FRAMES = {}


# ============================================================
# 1. DATA IMPORT AND CLEANING
# ============================================================

def is_blank(value):
    return (
        pd.isna(value)
        or str(value).strip().lower() in ("", "nan", "none")
    )


def parse_sheet(frame, sheet_name, source_file):
    """Read Eurostat metadata, GEO labels and year columns."""

    if frame is None or frame.empty:
        return pd.DataFrame(), {"sheet": sheet_name, "skipped": 0}

    meta = {
        "sheet": sheet_name,
        "source_file": source_file,
        "individual_type": "",
        "unit": "",
        "indicator": "",
        "skipped": 0
    }

    # Read metadata from the top of the worksheet.
    for _, row in frame.head(20).iterrows():
        label = str(row.iloc[0]).strip().lower()

        value = next(
            (
                str(x).strip()
                for x in row.iloc[1:]
                if not is_blank(x)
            ),
            ""
        )

        if label == "individual type":
            meta["individual_type"] = value

        elif label == "unit of measure":
            meta["unit"] = value

        elif label == "information society indicator":
            meta["indicator"] = value

    # Locate GEO or GEO (Labels).
    geo_row = None
    geo_col = None

    for i in range(min(len(frame), 120)):
        for j, value in enumerate(frame.iloc[i].tolist()):
            text = str(value).strip().lower()

            if (
                text.startswith("geo")
                or text in (
                    "geopolitical entity (reporting)",
                    "country/geo"
                )
            ):
                geo_row = i
                geo_col = j
                break

        if geo_row is not None:
            break

    if geo_row is None:
        return pd.DataFrame(), meta

    # Years can be on the GEO row or above it.
    year_cols = {}

    for i in range(max(0, geo_row - 8), geo_row + 1):
        found = {}

        for j, value in enumerate(frame.iloc[i].tolist()):
            match = re.fullmatch(
                r"\s*(20\d{2})\s*",
                str(value)
            )

            if match:
                year = int(match.group(1))

                if 1990 <= year <= 2100:
                    found[j] = year

        if len(found) >= 2:
            year_cols = found

    if not year_cols:
        return pd.DataFrame(), meta

    records = []

    for i in range(geo_row + 1, len(frame)):
        country_value = frame.iat[i, geo_col]

        if is_blank(country_value):
            continue

        country = str(country_value).strip()

        if not country:
            continue

        if country.lower().startswith(
            ("source:", "note:", "flags:", "eurostat")
        ):
            continue

        for col, year in year_cols.items():
            if col >= frame.shape[1]:
                continue

            raw = frame.iat[i, col]

            if is_blank(raw) or str(raw).strip() in (":", "-"):
                meta["skipped"] += 1
                continue

            value_text = str(raw).strip().replace(",", ".")

            # Accept numeric values with optional Eurostat status flags.
            match = re.fullmatch(
                r"(-?\d+(?:\.\d+)?)(?:\s*[a-zA-Z])?",
                value_text
            )

            if not match:
                meta["skipped"] += 1
                continue

            records.append({
                "source_file": source_file,
                "sheet": sheet_name,
                "individual_type": meta["individual_type"],
                "unit": meta["unit"],
                "indicator": meta["indicator"],
                "country": country,
                "year": year,
                "value": float(match.group(1))
            })

    return pd.DataFrame(records), meta


def load_one_file(path):
    filename = os.path.basename(path)
    extension = os.path.splitext(path)[1].lower()

    frames = []
    total_skipped = 0
    worksheet_count = 0

    if extension == ".csv":
        raw = pd.read_csv(path, header=None, dtype=object)

        parsed, meta = parse_sheet(
            raw, filename, filename
        )

        worksheet_count = 1
        total_skipped += meta.get("skipped", 0)

        if not parsed.empty:
            frames.append(parsed)

    elif extension in (".xlsx", ".xlsm", ".xls"):
        with warnings.catch_warnings():
            warnings.filterwarnings(
                "ignore",
                message=r"Workbook contains no default style.*",
                category=UserWarning,
                module=r"openpyxl\.styles\.stylesheet"
            )
            excel = pd.ExcelFile(path)
        worksheet_count = len(excel.sheet_names)

        for sheet in excel.sheet_names:

            # These are descriptive sheets, not data sheets.
            if sheet.strip().lower() in ("summary", "structure"):
                continue

            with warnings.catch_warnings():
                warnings.filterwarnings(
                    "ignore",
                    message=r"Workbook contains no default style.*",
                    category=UserWarning,
                    module=r"openpyxl\.styles\.stylesheet"
                )
                raw = pd.read_excel(
                    path,
                    sheet_name=sheet,
                    header=None,
                    dtype=object
                )

            parsed, meta = parse_sheet(
                raw, sheet, filename
            )

            total_skipped += meta.get("skipped", 0)

            if not parsed.empty:
                frames.append(parsed)

    else:
        raise ValueError(
            "Please select an Excel workbook or CSV file."
        )

    if not frames:
        raise ValueError(
            "No usable data found. Please select the Eurostat "
            "workbook containing GEO and year headings."
        )

    combined = pd.concat(frames, ignore_index=True)

    combined["year"] = pd.to_numeric(
        combined["year"], errors="coerce"
    )

    combined["value"] = pd.to_numeric(
        combined["value"], errors="coerce"
    )

    combined = combined.dropna(
        subset=["country", "year", "value"]
    )

    combined["year"] = combined["year"].astype(int)

    key_columns = [
        "source_file", "sheet", "individual_type",
        "unit", "indicator", "country", "year"
    ]

    before = len(combined)

    combined = combined.drop_duplicates(
        subset=key_columns,
        keep="last"
    )

    return combined, {
        "worksheets_found": worksheet_count,
        "skipped": total_skipped,
        "duplicates_removed": before - len(combined)
    }


def load_files(paths):
    all_frames = []
    filenames = []
    total_sheets = 0
    total_skipped = 0
    total_duplicates = 0

    for path in paths:
        frame, info = load_one_file(path)

        all_frames.append(frame)
        filenames.append(os.path.basename(path))

        total_sheets += info["worksheets_found"]
        total_skipped += info["skipped"]
        total_duplicates += info["duplicates_removed"]

    combined = pd.concat(all_frames, ignore_index=True)

    keys = [
        "source_file", "sheet", "individual_type",
        "unit", "indicator", "country", "year"
    ]

    before = len(combined)

    combined = combined.drop_duplicates(
        subset=keys,
        keep="last"
    )

    total_duplicates += before - len(combined)

    if combined.empty:
        raise ValueError("No valid numeric observations found.")

    quality = {
        "worksheets_found": total_sheets,
        "data_sheets_loaded": combined["sheet"].nunique(),
        "observations": len(combined),
        "countries": combined["country"].nunique(),
        "year_min": int(combined["year"].min()),
        "year_max": int(combined["year"].max()),
        "duplicates_removed": total_duplicates,
        "missing_or_flagged_skipped": total_skipped,
        "files_loaded": len(filenames)
    }

    return combined, quality, ", ".join(filenames)


# ============================================================
# 2. DATA FILTERS
# ============================================================

def cloud_data():
    if DATA.empty:
        raise ValueError("Please upload the dataset first.")

    # Exclude the separate "Did not use..." indicator.
    mask = DATA["indicator"].str.contains(
        r"^\s*Used internet storage space to save"
        r"|^\s*Used online storage"
        r"|^\s*Used cloud storage",
        case=False,
        na=False,
        regex=True
    )

    result = DATA[mask].copy()

    if result.empty:
        labels = sorted(
            x for x in DATA["indicator"].dropna().astype(str).unique()
            if x.strip()
        )

        raise ValueError(
            "Cloud-storage indicator was not found.\n\n"
            "Available indicators:\n"
            + "\n".join(labels[:10])
        )

    return result


def no_aggregates(frame):
    return frame[
        ~frame["country"].str.contains(
            AGGREGATE_RE,
            case=False,
            regex=True,
            na=False
        )
    ].copy()


def all_individuals(frame):
    type_mask = frame["individual_type"].str.fullmatch(
        r"\s*All Individuals\s*",
        case=False,
        na=False
    )

    # Important: don't mix in the separate "internet users" unit.
    unit_mask = frame["unit"].str.fullmatch(
        r"\s*Percentage of individuals\s*",
        case=False,
        na=False
    )

    result = no_aggregates(
        frame[type_mask & unit_mask]
    )

    if result.empty:
        raise ValueError(
            "All Individuals data with unit "
            "'Percentage of individuals' was not found."
        )

    return result


def age_series(frame):
    age_pattern = (
        r"\b(?:16\s*to\s*24|25\s*to\s*34|35\s*to\s*44|"
        r"45\s*to\s*54|55\s*to\s*64)\b"
    )

    type_mask = frame["individual_type"].str.contains(
        age_pattern,
        case=False,
        regex=True,
        na=False
    )

    unit_mask = frame["unit"].str.fullmatch(
        r"\s*Percentage of individuals\s*",
        case=False,
        na=False
    )

    result = no_aggregates(
        frame[type_mask & unit_mask]
    )

    if result.empty:
        raise ValueError("No matching age-group observations found.")

    return result


# ============================================================
# 3. SIX RESEARCH QUESTIONS
# ============================================================

def q1_growth():
    """Largest country increase between 2014 and 2020."""

    frame = all_individuals(cloud_data())

    wide = frame.pivot_table(
        index="country",
        columns="year",
        values="value",
        aggfunc="mean"
    )

    if 2014 not in wide.columns or 2020 not in wide.columns:
        raise ValueError("Q1 requires data for both 2014 and 2020.")

    result = wide[[2014, 2020]].dropna().reset_index()

    result["change_pp"] = result[2020] - result[2014]

    result["relative_change_pct"] = np.where(
        result[2014] != 0,
        result["change_pp"] / result[2014] * 100,
        np.nan
    )

    return result.sort_values(
        "change_pp",
        ascending=False
    ).reset_index(drop=True)


def q2_age_increase():
    """Age group with biggest mean increase from 2019 to 2020."""

    frame = age_series(cloud_data())

    wide = frame.pivot_table(
        index=["individual_type", "country"],
        columns="year",
        values="value",
        aggfunc="mean"
    )

    if 2019 not in wide.columns or 2020 not in wide.columns:
        raise ValueError("Q2 requires data for 2019 and 2020.")

    wide = wide[[2019, 2020]].dropna().reset_index()

    wide["change_pp"] = wide[2020] - wide[2019]

    wide["relative_change_pct"] = np.where(
        wide[2019] != 0,
        wide["change_pp"] / wide[2019] * 100,
        np.nan
    )

    result = wide.groupby("individual_type").agg(
        countries_compared=("country", "nunique"),
        mean_2019=(2019, "mean"),
        mean_2020=(2020, "mean"),
        mean_change_pp=("change_pp", "mean"),
        median_change_pp=("change_pp", "median")
    ).reset_index()

    return result.sort_values(
        "mean_change_pp",
        ascending=False
    ).reset_index(drop=True)



def linear_fit_predict(train_years, train_values, predict_years):
    """Fit a simple least-squares line and predict requested years."""
    x = np.asarray(train_years, dtype=float)
    y = np.asarray(train_values, dtype=float)
    xp = np.asarray(predict_years, dtype=float)
    if len(x) < 2 or len(x) != len(y):
        raise ValueError("At least two paired training observations are required.")
    slope, intercept = np.polyfit(x, y, 1)
    return slope * xp + intercept, float(slope), float(intercept)


def regression_metric_summary(actual, predicted):
    """Calculate regression metrics from out-of-sample predictions."""
    y = np.asarray(actual, dtype=float)
    yhat = np.asarray(predicted, dtype=float)
    valid = np.isfinite(y) & np.isfinite(yhat)
    y, yhat = y[valid], yhat[valid]
    n = len(y)
    if n == 0:
        raise ValueError("No valid test predictions are available.")

    residuals = y - yhat
    sse = float(np.sum(residuals ** 2))
    mse = float(np.mean(residuals ** 2))
    rmse = float(np.sqrt(mse))
    mae = float(np.mean(np.abs(residuals)))
    mean_y = float(np.mean(y))
    sst = float(np.sum((y - mean_y) ** 2))
    r_squared = float(1 - sse / sst) if sst > 0 else np.nan
    # Residual standard error (RSE), using residual degrees of freedom.
    rse = float(np.sqrt(sse / (n - 2))) if n > 2 else np.nan
    return {
        "test_points": n, "r_squared": r_squared, "mse": mse,
        "rmse": rmse, "mae": mae, "rse": rse,
        "sse": sse, "sst": sst
    }


def validate_linear_regression(frame):
    """
    Chronological holdout validation, performed independently per country.
    The latest 1-2 observations are held out; no future year enters training.
    Metrics are pooled across all held-out country-year observations.
    """
    actual_all, predicted_all = [], []
    detail_rows = []
    for country, row in frame.pivot_table(
        index="country", columns="year", values="value", aggfunc="mean"
    ).iterrows():
        series = row.dropna().sort_index()
        if len(series) < 4:
            continue
        test_count = 2 if len(series) >= 5 else 1
        train = series.iloc[:-test_count]
        test = series.iloc[-test_count:]
        if len(train) < 3:
            continue
        try:
            pred, slope, intercept = linear_fit_predict(
                train.index.to_numpy(dtype=float),
                train.to_numpy(dtype=float),
                test.index.to_numpy(dtype=float)
            )
        except Exception:
            continue
        pred = np.clip(pred, 0, 100)
        for year, actual, estimate in zip(test.index, test.to_numpy(), pred):
            actual_all.append(float(actual))
            predicted_all.append(float(estimate))
            detail_rows.append({
                "country": country, "test_year": int(year),
                "actual": float(actual), "predicted": float(estimate),
                "error": float(actual - estimate),
                "absolute_error": float(abs(actual - estimate)),
                "squared_error": float((actual - estimate) ** 2),
                "training_observations": int(len(train)),
                "training_start": int(train.index.min()),
                "training_end": int(train.index.max())
            })

    if not actual_all:
        raise ValueError(
            "Not enough historical data for chronological model validation. "
            "Each country needs at least four usable years."
        )
    metrics = regression_metric_summary(actual_all, predicted_all)
    detail = pd.DataFrame(detail_rows)
    return metrics, detail


def build_bcd_recommendations(forecast=None):
    """Create evidence-linked operational suggestions for BCD."""
    tips = []
    if not DATA.empty:
        years = sorted(DATA["year"].dropna().unique())
        if years:
            tips.append(
                f"Refresh the Eurostat source when newer years become available; "
                f"the current dataset covers {int(min(years))}–{int(max(years))}."
            )
    if MODEL_METRICS:
        r2 = MODEL_METRICS.get("r_squared", np.nan)
        rmse = MODEL_METRICS.get("rmse", np.nan)
        if np.isfinite(r2):
            if r2 >= 0.75:
                tips.append(
                    f"Historical linear trend fit is relatively strong (holdout R²={r2:.3f}); "
                    "use it for directional planning, while retaining scenario ranges."
                )
            elif r2 >= 0.40:
                tips.append(
                    f"Holdout R²={r2:.3f} indicates moderate explanatory fit; "
                    "compare linear regression with a naive last-value baseline before operational use."
                )
            else:
                tips.append(
                    f"Holdout R²={r2:.3f} is weak or negative; do not rely on this linear forecast alone. "
                    "Investigate country-level volatility and compare alternative models."
                )
        if np.isfinite(rmse):
            tips.append(
                f"Typical holdout error is about {rmse:.2f} percentage points RMSE. "
                "Use this as a practical error scale when communicating forecast uncertainty."
            )
    tips.extend([
        "Prioritise countries with high predicted adoption and sustained positive historical slopes "
        "for capacity planning and cloud-service readiness reviews.",
        "Segment campaigns by age group only where the sample size and year coverage are adequate; "
        "avoid assuming that one country-wide trend applies to every demographic.",
        "Track countries with falling or flat adoption separately and investigate connectivity, "
        "digital-skills, affordability and regulatory barriers before changing investment.",
        "Create quarterly refresh and model-monitoring checks: compare forecasts with newly observed "
        "values, record error metrics, and retrain when performance deteriorates.",
        "Before making commercial decisions, combine adoption forecasts with BCD's own customer, "
        "storage-consumption, churn, cost and infrastructure-capacity data."
    ])
    return tips


def q3_forecast():
    """Validate all-individual cloud-storage trends, then forecast 2023."""
    global MODEL_VALIDATION, MODEL_METRICS, BCD_RECOMMENDATIONS

    # Keep the forecast aligned with the assignment's cloud-storage indicator.
    # Do not substitute mobile internet use for cloud-storage adoption.
    frame = all_individuals(cloud_data())
    if frame.empty:
        raise ValueError("All-individual cloud-storage series was not found.")

    # Evaluate genuine out-of-sample performance before refitting on all years.
    MODEL_METRICS, MODEL_VALIDATION = validate_linear_regression(frame)

    wide = frame.pivot_table(
        index="country", columns="year", values="value", aggfunc="mean"
    )
    records = []
    for country, row in wide.iterrows():
        series = row.dropna().sort_index()
        if len(series) < 3:
            continue
        years = series.index.to_numpy(dtype=float)
        values = series.to_numpy(dtype=float)
        prediction, slope, intercept = linear_fit_predict(years, values, [2023])
        records.append({
            "country": country,
            "observations_used": len(series),
            "first_year": int(series.index.min()),
            "last_year": int(series.index.max()),
            "predicted_2023": float(np.clip(prediction[0], 0, 100)),
            "slope_per_year": slope,
            "model": "Ordinary Least Squares Linear Regression"
        })
    if not records:
        raise ValueError("Not enough historical observations to forecast.")

    BCD_RECOMMENDATIONS = build_bcd_recommendations()
    return pd.DataFrame(records).sort_values(
        "predicted_2023", ascending=False
    ).reset_index(drop=True)


def q4_highest_2020():
    """Country with highest overall usage in 2020."""

    frame = all_individuals(cloud_data())
    frame = frame[frame["year"] == 2020]

    result = frame.groupby(
        "country",
        as_index=False
    )["value"].mean()

    if result.empty:
        raise ValueError("No overall usage values found for 2020.")

    result = result.rename(
        columns={"value": "usage_2020"}
    )

    return result.sort_values(
        "usage_2020",
        ascending=False
    ).reset_index(drop=True)


def q5_biggest_decrease():
    """Country with largest decrease from 2019 to 2020."""

    frame = all_individuals(cloud_data())

    wide = frame.pivot_table(
        index="country",
        columns="year",
        values="value",
        aggfunc="mean"
    )

    if 2019 not in wide.columns or 2020 not in wide.columns:
        raise ValueError("Q5 requires data for 2019 and 2020.")

    result = wide[[2019, 2020]].dropna().reset_index()

    result["change_pp"] = result[2020] - result[2019]

    result["status"] = np.where(
        result["change_pp"] < 0,
        "Decrease",
        "No decrease"
    )

    return result.sort_values(
        "change_pp",
        ascending=True
    ).reset_index(drop=True)


def q6_top_age_2020():
    """Age group with highest mean usage in 2020."""

    frame = age_series(cloud_data())
    frame = frame[frame["year"] == 2020]

    result = frame.groupby("individual_type").agg(
        mean_usage_2020=("value", "mean"),
        countries_compared=("country", "nunique")
    ).reset_index()

    if result.empty:
        raise ValueError("No age-group observations found for 2020.")

    return result.sort_values(
        "mean_usage_2020",
        ascending=False
    ).reset_index(drop=True)


# ============================================================
# SOFT LIQUID-GRADIENT BACKGROUND ART
# ============================================================

def install_background_art(parent):
    """Install four softly mixed colour drops behind the dashboard."""
    if PIL_AVAILABLE:
        width, height = 1800, 2600
        base = Image.new("RGBA", (width, height), (247, 248, 255, 255))
        art = Image.new("RGBA", (width, height), (0, 0, 0, 0))
        draw = ImageDraw.Draw(art)
        draw.ellipse((-420, -300, 620, 760), fill=(82, 113, 255, 100))
        draw.ellipse((1080, -360, 2080, 650), fill=(155, 107, 255, 92))
        draw.ellipse((-420, 1450, 650, 2600), fill=(53, 200, 232, 76))
        draw.ellipse((1120, 1450, 2150, 2700), fill=(241, 107, 145, 78))
        draw.ellipse((500, 500, 1320, 1320), fill=(139, 226, 214, 42))
        draw.ellipse((650, 1050, 1450, 1900), fill=(192, 160, 255, 34))
        art = art.filter(ImageFilter.GaussianBlur(150))
        photo = ImageTk.PhotoImage(Image.alpha_composite(base, art).convert("RGB"))
        background = tk.Label(parent, image=photo, bd=0, highlightthickness=0)
        background.image = photo
        background.place(x=0, y=0, relwidth=1, relheight=1)
        background.lower()
        return background

    # Pillow-free fallback: layered stippled drops drawn by Tkinter.
    canvas = tk.Canvas(parent, bg=BG, bd=0, highlightthickness=0)
    canvas.place(x=0, y=0, relwidth=1, relheight=1)
    canvas.lower()
    def draw_fallback(_event=None):
        canvas.delete("art")
        w, h = max(canvas.winfo_width(), 1100), max(canvas.winfo_height(), 1500)
        blobs = [(-170, -120, 440, 500, ART_BLUE),
                 (w-430, -130, w+170, 460, ART_VIOLET),
                 (-180, h-650, 460, h+120, ART_MINT),
                 (w-430, h-620, w+180, h+160, ART_CORAL)]
        for x1, y1, x2, y2, colour in blobs:
            for scale in (1.0, 0.82, 0.64):
                cx, cy = (x1+x2)/2, (y1+y2)/2
                rw, rh = (x2-x1)*scale/2, (y2-y1)*scale/2
                canvas.create_oval(cx-rw, cy-rh, cx+rw, cy+rh,
                                   fill=colour, outline="", stipple="gray50", tags="art")
    canvas.bind("<Configure>", draw_fallback)
    parent.after_idle(draw_fallback)
    return canvas


# ============================================================
# 4. MODERN TKINTER INTERFACE
# ============================================================

root = tk.Tk()
root.title(APP_TITLE)
root.geometry("1280x900")
root.minsize(1050, 700)
root.configure(bg=BG)

style = ttk.Style(root)
style.theme_use("clam")

style.configure(
    "Treeview",
    background=WHITE,
    foreground=TEXT,
    fieldbackground=WHITE,
    rowheight=29,
    font=("Segoe UI", 10),
    borderwidth=0
)

style.configure(
    "Treeview.Heading",
    background="#E8EDFA",
    foreground=NAVY,
    font=("Segoe UI", 10, "bold"),
    padding=9
)

style.map(
    "Treeview",
    background=[("selected", "#D9F7FF")],
    foreground=[("selected", NAVY)]
)


def make_button(parent, text, command, color=BLUE):
    """Professional outlined action button with subtle hover/pressed states."""
    shell = tk.Frame(
        parent, bg=color, highlightbackground=color,
        highlightcolor=color, highlightthickness=1, bd=0
    )
    button = tk.Button(
        shell, text=text, command=command,
        bg=color, fg=WHITE, activebackground=NAVY,
        activeforeground=WHITE, font=("Segoe UI", 9, "bold"),
        relief="flat", bd=0, cursor="hand2", padx=14, pady=9,
        highlightthickness=0
    )
    button.pack(padx=1, pady=1, fill="both", expand=True)

    def on_enter(_event):
        shell.configure(bg=CYAN, highlightbackground=CYAN, highlightthickness=2)
        button.configure(bg=NAVY, fg="#8CEAF2")
    def on_leave(_event):
        shell.configure(bg=color, highlightbackground=color, highlightthickness=1)
        button.configure(bg=color, fg=WHITE, relief="flat")
    def on_press(_event):
        button.configure(bg="#263653", fg=WHITE, relief="sunken")
    def on_release(_event):
        if shell.winfo_containing(shell.winfo_pointerx(), shell.winfo_pointery()) is not None:
            button.configure(bg=NAVY, fg="#8CEAF2", relief="flat")
    button.bind("<Enter>", on_enter)
    button.bind("<Leave>", on_leave)
    button.bind("<ButtonPress-1>", on_press)
    button.bind("<ButtonRelease-1>", on_release)
    return shell


def make_question_button(parent, text, command, accent):
    """Compact decision tile: white surface, coloured rail and clear hover."""
    shell = tk.Frame(
        parent, bg=WHITE, highlightbackground=BORDER,
        highlightcolor=accent, highlightthickness=1, bd=0
    )
    rail = tk.Frame(shell, bg=accent, width=5)
    rail.pack(side="left", fill="y")
    button = tk.Button(
        shell, text=text, command=command, anchor="w",
        bg=WHITE, fg=NAVY, activebackground="#F1F5FC",
        activeforeground=NAVY, font=("Segoe UI", 9, "bold"),
        relief="flat", bd=0, cursor="hand2", padx=13, pady=13,
        highlightthickness=0, justify="left"
    )
    button.pack(side="left", fill="both", expand=True)
    def enter(_event):
        shell.configure(bg="#EAFBFD", highlightbackground=accent, highlightthickness=2)
        button.configure(bg="#F3FBFD")
    def leave(_event):
        shell.configure(bg=WHITE, highlightbackground=BORDER, highlightthickness=1)
        button.configure(bg=WHITE)
    button.bind("<Enter>", enter)
    button.bind("<Leave>", leave)
    return shell


def make_card(parent, title, value, note):
    box = tk.Frame(
        parent,
        bg=WHITE,
        highlightbackground=BORDER,
        highlightthickness=1
    )

    tk.Label(
        box,
        text=title.upper(),
        bg=WHITE,
        fg=MUTED,
        font=("Segoe UI", 8, "bold")
    ).pack(anchor="w", padx=14, pady=(13, 3))

    value_label = tk.Label(
        box,
        text=value,
        bg=WHITE,
        fg=NAVY,
        font=("Segoe UI", 21, "bold")
    )
    value_label.pack(anchor="w", padx=14)

    tk.Label(
        box,
        text=note,
        bg=WHITE,
        fg=MUTED,
        font=("Segoe UI", 8)
    ).pack(anchor="w", padx=14, pady=(3, 13))

    return box, value_label


# ============================================================
# PROFESSIONAL APP SHELL — workspace + navigation + content
# Main application layout and navigation.
# ============================================================

# Header is deliberately restrained: brand, context and primary actions.
header = tk.Frame(root, bg=NAVY, height=76)
header.pack(fill="x")
header.pack_propagate(False)

brand = tk.Frame(header, bg=NAVY)
brand.pack(side="left", padx=25, pady=11)

tk.Label(
    brand, text="◈  CLOUDBUZZ", bg=NAVY, fg=WHITE,
    font=("Segoe UI", 19, "bold")
).pack(anchor="w")
tk.Label(
    brand, text="CLOUD STORAGE DATA ANALYSIS", bg=NAVY,
    fg="#A9B8D6", font=("Segoe UI", 8, "bold")
).pack(anchor="w", pady=(1, 0))

header_right = tk.Frame(header, bg=NAVY)
header_right.pack(side="right", padx=22, pady=15)

tk.Label(
    header_right, text="●  LOCAL WORKSPACE", bg=NAVY, fg="#69D6BD",
    font=("Segoe UI", 8, "bold")
).pack(side="right", padx=(16, 0), pady=8)

# Dataset upload status indicator.
status_wrap = tk.Frame(header, bg=NAVY)
status_wrap.pack(side="right", padx=10, pady=10)
status_canvas = tk.Canvas(status_wrap, width=34, height=48, bg=NAVY,
                          highlightthickness=0, bd=0)
status_canvas.pack(side="left")
status_canvas.create_rectangle(7, 3, 27, 43, fill="#263451", outline="#7183A5", width=1)
status_lights = {
    "red": status_canvas.create_oval(12, 7, 22, 17, fill="#4A2633", outline=""),
    "amber": status_canvas.create_oval(12, 18, 22, 28, fill="#51452B", outline=""),
    "green": status_canvas.create_oval(12, 29, 22, 39, fill="#24463E", outline="")
}
upload_status_label = tk.Label(status_wrap, text="DATA: WAITING", bg=NAVY,
                               fg="#AAB6CC", font=("Segoe UI", 8, "bold"))
upload_status_label.pack(side="left", padx=(4, 12))

def set_upload_status(state, message=None):
    """Traffic-light status: green success, red failure, amber processing."""
    colours = {
        "red": ("#FF526F", "#4A2633"),
        "amber": ("#FFC45C", "#51452B"),
        "green": ("#39E6AE", "#24463E")
    }
    for key, item in status_lights.items():
        bright, dim = colours[key]
        status_canvas.itemconfigure(item, fill=bright if key == state else dim)
    upload_status_label.configure(
        text=message or {
            "green": "DATA: ONLINE",
            "red": "DATA: ERROR",
            "amber": "DATA: LOADING"
        }.get(state, "DATA: WAITING"),
        fg=colours[state][0]
    )



set_upload_status("amber", "DATA: WAITING")

# Main application split: fixed navigation rail + scrollable workspace.
workspace = tk.Frame(root, bg=BG)
workspace.pack(fill="both", expand=True)
workspace.grid_rowconfigure(0, weight=1)
workspace.grid_columnconfigure(1, weight=1)

sidebar = tk.Frame(workspace, bg="#111A31", width=210)
sidebar.grid(row=0, column=0, sticky="ns")
sidebar.grid_propagate(False)

side_brand = tk.Frame(sidebar, bg="#111A31")
side_brand.pack(fill="x", padx=18, pady=(22, 18))
tk.Label(side_brand, text="WORKSPACE", bg="#111A31", fg="#7787A8",
         font=("Segoe UI", 8, "bold")).pack(anchor="w")
tk.Label(side_brand, text="Research & Analytics", bg="#111A31", fg=WHITE,
         font=("Segoe UI", 12, "bold")).pack(anchor="w", pady=(5, 0))

tk.Frame(sidebar, bg="#293653", height=1).pack(fill="x", padx=16, pady=(0, 15))

NAV_TARGETS = {}
NAV_BUTTONS = {}

def navigate_to(section):
    target = NAV_TARGETS.get(section)
    if target is None:
        return
    root.update_idletasks()
    total = max(body.winfo_height(), 1)
    y = max(0, target.winfo_y() - 12)
    main_canvas.yview_moveto(min(1, y / total))
    active_nav[0] = section
    for key, button in NAV_BUTTONS.items():
        active = key == section
        button.configure(
            bg="#253453" if active else "#111A31",
            fg="#73E2E9" if active else "#C4CDE0"
        )

def add_nav_item(key, label, symbol):
    row = tk.Frame(sidebar, bg="#111A31")
    row.pack(fill="x", padx=10, pady=2)
    button = tk.Button(
        row, text=f"{symbol}   {label}", anchor="w",
        command=lambda k=key: navigate_to(k),
        bg="#111A31", fg="#C4CDE0", activebackground="#253453",
        activeforeground="#73E2E9", relief="flat", bd=0,
        font=("Segoe UI", 9, "bold"), padx=13, pady=11,
        cursor="hand2", highlightthickness=0
    )
    button.pack(fill="x")
    button.bind("<Enter>", lambda e, b=button: b.configure(bg="#1B2946"))
    button.bind("<Leave>", lambda e, b=button, k=key: b.configure(
        bg="#253453" if NAV_BUTTONS.get(k) is b and k == active_nav[0] else "#111A31"
    ))
    NAV_BUTTONS[key] = button
    return button

active_nav = ["overview"]
add_nav_item("overview", "Overview", "⌂")
add_nav_item("dataset", "Data workspace", "▤")
add_nav_item("questions", "Research questions", "◉")
add_nav_item("results", "Key findings", "✧")
add_nav_item("visuals", "Visual analytics", "▥")
add_nav_item("tables", "Result tables", "▦")
add_nav_item("quality", "Data quality", "✓")

side_footer = tk.Frame(sidebar, bg="#111A31")
side_footer.pack(side="bottom", fill="x", padx=18, pady=18)
tk.Frame(side_footer, bg="#293653", height=1).pack(fill="x", pady=(0, 12))
tk.Label(side_footer, text="CLOUDBUZZ  /  DESKTOP", bg="#111A31", fg="#71809D",
         font=("Segoe UI", 8, "bold")).pack(anchor="w")
tk.Label(side_footer, text="Python data analysis", bg="#111A31", fg="#AAB6CC",
         font=("Segoe UI", 8)).pack(anchor="w", pady=(4, 0))

content_area = tk.Frame(workspace, bg=BG)
content_area.grid(row=0, column=1, sticky="nsew")
content_area.grid_rowconfigure(0, weight=1)
content_area.grid_columnconfigure(0, weight=1)

outer = tk.Frame(content_area, bg=BG)
outer.grid(row=0, column=0, sticky="nsew")
outer.grid_rowconfigure(0, weight=1)
outer.grid_columnconfigure(0, weight=1)

main_canvas = tk.Canvas(outer, bg=BG, highlightthickness=0, bd=0)
scrollbar = ttk.Scrollbar(outer, orient="vertical", command=main_canvas.yview)
main_canvas.configure(yscrollcommand=scrollbar.set)
main_canvas.grid(row=0, column=0, sticky="nsew")
scrollbar.grid(row=0, column=1, sticky="ns")

body = tk.Frame(main_canvas, bg=BG)
# Decorative artwork sits behind all dashboard panels.
background_art = install_background_art(body)
window_id = main_canvas.create_window((0, 0), window=body, anchor="nw")
body.bind("<Configure>", lambda event: main_canvas.configure(scrollregion=main_canvas.bbox("all")))
main_canvas.bind("<Configure>", lambda event: main_canvas.itemconfigure(window_id, width=event.width))
main_canvas.bind_all("<MouseWheel>", lambda event: main_canvas.yview_scroll(int(-event.delta / 120), "units"))

# Welcome section
intro = tk.Frame(body, bg=BG)
intro.pack(fill="x", padx=30, pady=(26, 18))

tk.Label(
    intro,
    text="Dashboard overview",
    bg=BG,
    fg=NAVY,
    font=("Segoe UI", 22, "bold")
).pack(anchor="w")

tk.Label(
    intro,
    text=(
        "Bring your Eurostat data into one workspace. Explore trends, compare countries, validate forecasts and turn analysis into clear findings."
    ),
    bg=BG,
    fg=MUTED,
    font=("Segoe UI", 10)
).pack(anchor="w", pady=(4, 0))


# Summary cards
metrics = tk.Frame(body, bg=BG)
metrics.pack(fill="x", padx=18, pady=3)

metric_labels = []

cards = [
    ("Observations", "—", "Valid numeric values"),
    ("Countries", "—", "Locations found"),
    ("Year range", "—", "Historical coverage"),
    ("Data sheets", "—", "Worksheets parsed")
]

for i, item in enumerate(cards):
    box, value_label = make_card(metrics, *item)

    box.grid(
        row=0,
        column=i,
        sticky="nsew",
        padx=6,
        pady=5
    )

    metrics.grid_columnconfigure(
        i,
        weight=1,
        uniform="metric"
    )

    metric_labels.append(value_label)

# Regression performance is shown on the main dashboard and is populated
# after the cloud-storage forecast has been run.
regression_box = tk.Frame(body, bg=WHITE, highlightbackground=BORDER, highlightthickness=1)
regression_box.pack(fill="x", padx=24, pady=(10, 8))

tk.Label(
    regression_box, text="REGRESSION PERFORMANCE", bg=WHITE, fg=BLUE,
    font=("Segoe UI", 9, "bold")
).pack(anchor="w", padx=16, pady=(13, 2))

tk.Label(
    regression_box, text="Model validation results", bg=WHITE, fg=TEXT,
    font=("Segoe UI", 14, "bold")
).pack(anchor="w", padx=16, pady=(0, 3))

tk.Label(
    regression_box,
    text="Calculated from chronological holdout predictions. Run Q3 to populate these values.",
    bg=WHITE, fg=MUTED, font=("Segoe UI", 9)
).pack(anchor="w", padx=16, pady=(0, 8))

regression_cards_frame = tk.Frame(regression_box, bg=WHITE)
regression_cards_frame.pack(fill="x", padx=10, pady=(0, 8))
regression_value_labels = {}
regression_cards = [
    ("R-squared (R²)", "—", "Model fit"),
    ("RMSE", "—", "Root mean squared error (pp)"),
    ("MAE", "—", "Mean absolute error (pp)"),
    ("MSE", "—", "Mean squared error"),
    ("RSE", "—", "Residual standard error (pp)"),
    ("Test observations", "—", "Held-out predictions")
]
for i, (name, value, note) in enumerate(regression_cards):
    card, value_label = make_card(regression_cards_frame, name, value, note)
    card.grid(row=i // 3, column=i % 3, sticky="nsew", padx=5, pady=5)
    regression_cards_frame.grid_columnconfigure(i % 3, weight=1, uniform="regression")
    regression_value_labels[name] = value_label

method_note = tk.Label(
    regression_box,
    text="Validation method: earlier years are used for training and the latest 1–2 available years are held out for testing. Error values are measured in percentage points where indicated.",
    bg=WHITE, fg=MUTED, font=("Segoe UI", 8), justify="left", wraplength=1100
)
method_note.pack(anchor="w", padx=16, pady=(0, 13))


def update_regression_dashboard(metrics):
    """Refresh the visible validation metrics after Q3 completes."""
    values = {
        "R-squared (R²)": f"{metrics.get('r_squared', float('nan')):.3f}",
        "RMSE": f"{metrics.get('rmse', float('nan')):.3f}",
        "MAE": f"{metrics.get('mae', float('nan')):.3f}",
        "MSE": f"{metrics.get('mse', float('nan')):.3f}",
        "RSE": f"{metrics.get('rse', float('nan')):.3f}",
        "Test observations": f"{int(metrics.get('test_points', 0)):,}"
    }
    for name, value in values.items():
        regression_value_labels[name].configure(text=value)


# Worksheet explorer: all workbook sheets, including Summary and Structure.
sheet_box = tk.Frame(
    body,
    bg=WHITE,
    highlightbackground=BORDER,
    highlightthickness=1
)
sheet_box.pack(fill="x", padx=30, pady=13)

tk.Label(
    sheet_box,
    text="WORKSHEET EXPLORER",
    bg=WHITE,
    fg=BLUE,
    font=("Segoe UI", 9, "bold")
).pack(anchor="w", padx=17, pady=(14, 3))

tk.Label(
    sheet_box,
    text="Select and inspect any individual sheet",
    bg=WHITE,
    fg=TEXT,
    font=("Segoe UI", 14, "bold")
).pack(anchor="w", padx=17, pady=(0, 8))

sheet_controls = tk.Frame(sheet_box, bg=WHITE)
sheet_controls.pack(fill="x", padx=14, pady=(0, 8))

sheet_selector = ttk.Combobox(
    sheet_controls,
    state="readonly",
    values=[],
    width=55
)
sheet_selector.pack(side="left", fill="x", expand=True, padx=(0, 8))

make_button(
    sheet_controls,
    "VIEW SHEET",
    lambda: view_selected_sheet(),
    BLUE
).pack(side="left", padx=4)

make_button(
    sheet_controls,
    "ANALYZE SHEET",
    lambda: analyze_selected_sheet(),
    PURPLE
).pack(side="left", padx=4)

sheet_status = tk.Label(
    sheet_box,
    text="Upload a workbook to list all worksheets, including Summary and Structure.",
    bg=WHITE,
    fg=MUTED,
    font=("Segoe UI", 9),
    anchor="w",
    justify="left",
    wraplength=1100
)
sheet_status.pack(fill="x", padx=17, pady=(0, 13))


# Six question buttons
qframe = tk.Frame(
    body,
    bg=WHITE,
    highlightbackground=BORDER,
    highlightthickness=1
)

qframe.pack(fill="x", padx=30, pady=14)

tk.Label(
    qframe,
    text="SIX ANALYSES",
    bg=WHITE,
    fg=BLUE,
    font=("Segoe UI", 9, "bold")
).pack(anchor="w", padx=17, pady=(15, 3))

tk.Label(
    qframe,
    text="Choose a research question",
    bg=WHITE,
    fg=TEXT,
    font=("Segoe UI", 15, "bold")
).pack(anchor="w", padx=17)

question_buttons = tk.Frame(qframe, bg=WHITE)
question_buttons.pack(fill="x", padx=10, pady=13)

questions = [
    ("Q1  Country growth\n2014–2020", "q1", BLUE),
    ("Q2  Age-group growth\n2019–2020", "q2", PURPLE),
    ("Q3  Cloud-storage forecast\n2023", "q3", GREEN),
    ("Q4  Highest country use\n2020", "q4", ORANGE),
    ("Q5  Largest decline\n2019–2020", "q5", RED),
    ("Q6  Highest age-group use\n2020", "q6", "#2876A8")
]


# Forward reference is safe because callbacks run after startup.
def run_analysis(key):
    if DATA.empty:
        messagebox.showwarning(
            "Dataset required",
            "Please upload your Excel workbook first."
        )
        return

    try:
        if key == "q1":
            result = q1_growth()
            top = result.iloc[0]

            title = "Q1 — Country with largest increase, 2014–2020"

            summary = (
                f"{top['country']} showed the largest increase: "
                f"{top['change_pp']:.2f} percentage points "
                f"({top[2014]:.2f}% in 2014 to "
                f"{top[2020]:.2f}% in 2020). "
                "Ranking uses absolute percentage-point change."
            )

            set_chart(
                result, "country", "change_pp",
                "Largest country increases: 2014–2020", BLUE
            )

        elif key == "q2":
            result = q2_age_increase()
            top = result.iloc[0]

            title = "Q2 — Biggest age-group increase, 2019–2020"

            summary = (
                f"{top['individual_type']} had the largest mean "
                f"increase: {top['mean_change_pp']:.2f} percentage "
                f"points across {int(top['countries_compared'])} "
                "comparable countries."
            )

            set_chart(
                result, "individual_type", "mean_change_pp",
                "Mean age-group change: 2019–2020", PURPLE
            )

        elif key == "q3":
            result = q3_forecast()
            update_regression_dashboard(MODEL_METRICS)
            top = result.iloc[0]

            title = "Q3 — Highest predicted cloud-storage usage in 2023"

            summary = (
                f"{top['country']} ranks highest at "
                f"{top['predicted_2023']:.2f}% predicted cloud-storage usage. "
                f"The linear trend used {int(top['observations_used'])} "
                f"observations from {int(top['first_year'])} to "
                f"{int(top['last_year'])}. This is an estimate, "
                "not a guaranteed future value.\n\n"
                "The model performance figures are shown in the Regression Performance section below."
            )
            show_table(
                pd.DataFrame([MODEL_METRICS]),
                "model_metrics",
                open_window=True
            )
            show_table(
                MODEL_VALIDATION,
                "model_validation"
            )
            BCD_RECOMMENDATIONS = build_bcd_recommendations(result)
            show_table(
                pd.DataFrame({"BCD recommendation": BCD_RECOMMENDATIONS}),
                "bcd_recommendations"
            )

            set_chart(
                result, "country", "predicted_2023",
                "Top cloud-storage forecasts for 2023", GREEN
            )

        elif key == "q4":
            result = q4_highest_2020()
            top = result.iloc[0]

            title = "Q4 — Highest overall usage in 2020"

            summary = (
                f"{top['country']} had the highest reported usage "
                f"in 2020 at {top['usage_2020']:.2f}%."
            )

            set_chart(
                result, "country", "usage_2020",
                "Highest overall cloud-storage use: 2020", ORANGE
            )

        elif key == "q5":
            result = q5_biggest_decrease()

            decreases = result[result["change_pp"] < 0]

            if not decreases.empty:
                top = decreases.iloc[0]

                summary = (
                    f"{top['country']} had the largest decrease: "
                    f"{top['change_pp']:.2f} percentage points "
                    f"({top[2019]:.2f}% in 2019 to "
                    f"{top[2020]:.2f}% in 2020)."
                )
            else:
                top = result.iloc[0]

                summary = (
                    "No country showed a decrease in the comparable "
                    f"data. The smallest change was {top['country']}: "
                    f"{top['change_pp']:.2f} percentage points."
                )

            title = "Q5 — Largest country decrease, 2019–2020"

            set_chart(
                result, "country", "change_pp",
                "Country changes: 2019–2020", RED
            )

        elif key == "q6":
            result = q6_top_age_2020()
            top = result.iloc[0]

            title = "Q6 — Highest age-group usage in 2020"

            summary = (
                f"{top['individual_type']} had the highest mean "
                f"2020 usage at {top['mean_usage_2020']:.2f}%, "
                f"averaged across {int(top['countries_compared'])} "
                "countries."
            )

            set_chart(
                result, "individual_type", "mean_usage_2020",
                "Highest mean age-group usage: 2020", "#2876A8"
            )

        else:
            return

        global CURRENT_KEY
        CURRENT_KEY = key
        LAST_RESULTS[key] = result.copy()

        result_title.configure(text=title)
        result_summary.configure(text="Analysis complete.\n" + summary)

        show_table(result, key)

    except Exception as error:
        messagebox.showerror(
            "Analysis error",
            "The analysis could not be completed. Check the selected dataset and try again.\n\n"
            f"Technical details: {error}"
        )


for i, (label, key, color) in enumerate(questions):
    make_question_button(
        question_buttons,
        label,
        lambda k=key: run_analysis(k),
        color
    ).grid(
        row=i // 3,
        column=i % 3,
        sticky="nsew",
        padx=5,
        pady=5
    )

for i in range(3):
    question_buttons.grid_columnconfigure(
        i,
        weight=1,
        uniform="question"
    )


# Result summary panel
result_box = tk.Frame(
    body,
    bg=WHITE,
    highlightbackground=BORDER,
    highlightthickness=1
)

result_box.pack(fill="x", padx=24, pady=5)

tk.Label(
    result_box,
    text="KEY FINDING",
    bg=WHITE,
    fg=BLUE,
    font=("Segoe UI", 9, "bold")
).pack(anchor="w", padx=17, pady=(13, 3))

result_title = tk.Label(
    result_box,
    text="Upload a dataset to begin",
    bg=WHITE,
    fg=TEXT,
    font=("Segoe UI", 15, "bold"),
    wraplength=1150,
    justify="left"
)

result_title.pack(anchor="w", padx=17, pady=3)

result_summary = tk.Label(
    result_box,
    text=(
        "Select a question above. The answer, chart and "
        "result table will appear here."
    ),
    bg=WHITE,
    fg=MUTED,
    font=("Segoe UI", 10),
    wraplength=1150,
    justify="left"
)

result_summary.pack(anchor="w", padx=17, pady=(2, 14))


# Visual analytics panel
graph_box = tk.Frame(
    body,
    bg=WHITE,
    highlightbackground=BORDER,
    highlightthickness=1
)

graph_box.pack(fill="x", padx=30, pady=11)

tk.Label(
    graph_box,
    text="VISUAL ANALYTICS",
    bg=WHITE,
    fg=BLUE,
    font=("Segoe UI", 9, "bold")
).pack(anchor="w", padx=17, pady=(13, 0))

chart = tk.Canvas(
    graph_box,
    bg=WHITE,
    height=360,
    highlightbackground="#B9C8FF",
    highlightthickness=1
)

chart.pack(fill="x", padx=12, pady=8)

chart_state = {
    "frame": None,
    "label": None,
    "value": None,
    "title": "Upload a dataset to see a chart",
    "color": BLUE
}


# Results tables live in a separate window with one tab per research question.
table_box = tk.Frame(body, bg=WHITE, highlightbackground=BORDER, highlightthickness=1)
table_box.pack(fill="x", padx=30, pady=8)
table_head = tk.Frame(table_box, bg=WHITE)
table_head.pack(fill="x", padx=14, pady=12)
tk.Label(table_head, text="QUESTION TABLES", bg=WHITE, fg=TEXT,
         font=("Segoe UI", 13, "bold")).pack(side="left")
tk.Label(
    table_box,
    text="Detailed result tables are kept in separate question-wise tabs, away from the main dashboard.",
    bg=WHITE, fg=MUTED, font=("Segoe UI", 10), anchor="w", wraplength=1100
).pack(fill="x", padx=16, pady=(0, 12))


def export_results():
    if CURRENT_KEY not in LAST_RESULTS:
        messagebox.showwarning("No results", "Please run an analysis first.")
        return
    path = filedialog.asksaveasfilename(
        title="Save analysis results", defaultextension=".csv",
        initialfile=f"cloudbuzz_{CURRENT_KEY}_results.csv",
        filetypes=[("CSV files", "*.csv")]
    )
    if not path:
        return
    try:
        LAST_RESULTS[CURRENT_KEY].to_csv(path, index=False, encoding="utf-8-sig")
        messagebox.showinfo("Export complete", f"Results saved:\\n{path}")
    except Exception as error:
        messagebox.showerror("Export error", str(error))


def export_clean():
    if DATA.empty:
        messagebox.showwarning("No data", "Please upload a dataset first.")
        return
    path = filedialog.asksaveasfilename(
        title="Save cleaned data", defaultextension=".csv",
        initialfile="cloudbuzz_cleaned_data.csv", filetypes=[("CSV files", "*.csv")]
    )
    if not path:
        return
    try:
        DATA.to_csv(path, index=False, encoding="utf-8-sig")
        messagebox.showinfo("Export complete", f"Cleaned data saved:\\n{path}")
    except Exception as error:
        messagebox.showerror("Export error", str(error))


def ensure_tables_window():
    global TABLE_WINDOW, TABLE_NOTEBOOK, TABLE_TREES, TABLE_FRAMES
    if TABLE_WINDOW is not None and TABLE_WINDOW.winfo_exists():
        TABLE_WINDOW.deiconify()
        TABLE_WINDOW.lift()
        return

    TABLE_WINDOW = tk.Toplevel(root)
    TABLE_WINDOW.title("CloudBuzz | Question Tables")
    TABLE_WINDOW.geometry("1120x650")
    TABLE_WINDOW.minsize(800, 450)
    TABLE_WINDOW.configure(bg=BG)

    top = tk.Frame(TABLE_WINDOW, bg=NAVY)
    top.pack(fill="x")
    tk.Label(top, text="QUESTION-WISE RESULT TABLES", bg=NAVY, fg=WHITE,
             font=("Segoe UI", 15, "bold")).pack(side="left", padx=18, pady=16)
    make_button(top, "EXPORT CURRENT RESULTS", export_results, GREEN).pack(side="right", padx=12, pady=10)
    make_button(top, "EXPORT CLEAN DATA", export_clean, BLUE).pack(side="right", padx=4, pady=10)

    TABLE_NOTEBOOK = ttk.Notebook(TABLE_WINDOW)
    TABLE_NOTEBOOK.pack(fill="both", expand=True, padx=12, pady=12)
    tab_specs = [
        ("q1", "Q1 • Country Growth"), ("q2", "Q2 • Age Increase"),
        ("q3", "Q3 • 2023 Forecast"), ("q4", "Q4 • Highest Usage"),
        ("q5", "Q5 • Largest Decrease"), ("q6", "Q6 • Top Age Group"),
        ("worksheet", "Worksheet Viewer"), ("sheet_analysis", "Sheet Analysis"),
        ("r_stats", "R Statistical Summary"),
        ("model_metrics", "Regression Metrics"),
        ("model_validation", "Regression Test Detail"),
        ("bcd_recommendations", "BCD Recommendations")
    ]
    TABLE_TREES, TABLE_FRAMES = {}, {}
    for key, title in tab_specs:
        tab = tk.Frame(TABLE_NOTEBOOK, bg=WHITE)
        TABLE_NOTEBOOK.add(tab, text=title)
        holder = tk.Frame(tab, bg=WHITE)
        holder.pack(fill="both", expand=True, padx=8, pady=8)
        table = ttk.Treeview(holder, show="headings")
        ybar = ttk.Scrollbar(holder, orient="vertical", command=table.yview)
        xbar = ttk.Scrollbar(holder, orient="horizontal", command=table.xview)
        table.configure(yscrollcommand=ybar.set, xscrollcommand=xbar.set)
        table.grid(row=0, column=0, sticky="nsew")
        ybar.grid(row=0, column=1, sticky="ns")
        xbar.grid(row=1, column=0, sticky="ew")
        holder.grid_rowconfigure(0, weight=1)
        holder.grid_columnconfigure(0, weight=1)
        TABLE_TREES[key] = table
        TABLE_FRAMES[key] = tab

    def on_close():
        global TABLE_WINDOW, TABLE_NOTEBOOK, TABLE_TREES, TABLE_FRAMES
        TABLE_WINDOW.destroy()
        TABLE_WINDOW = None
        TABLE_NOTEBOOK = None
        TABLE_TREES = {}
        TABLE_FRAMES = {}
    TABLE_WINDOW.protocol("WM_DELETE_WINDOW", on_close)


def show_table(frame, tab_key="q1", open_window=False):
    ensure_tables_window()
    table = TABLE_TREES.get(tab_key)
    if table is None:
        tab_key, table = "worksheet", TABLE_TREES.get("worksheet")
    if table is None:
        return
    for item in table.get_children():
        table.delete(item)
    if frame is None or frame.empty:
        table["columns"] = ()
        return
    columns = [str(column) for column in frame.columns]
    table["columns"] = columns
    for column in columns:
        table.heading(column, text=column.replace("_", " ").title())
        table.column(column, width=max(120, min(230, len(column) * 10 + 35)),
                     minwidth=95, anchor="center")
    for _, row in frame.head(1000).iterrows():
        values = []
        for value in row.tolist():
            if pd.isna(value):
                values.append("")
            elif isinstance(value, (float, np.floating)):
                # Display whole-number floats (including 2014.00) as integers.
                # Keep decimal measurements to two places.
                if np.isfinite(value) and float(value).is_integer():
                    values.append(str(int(value)))
                else:
                    values.append(f"{value:.2f}")
            elif isinstance(value, (int, np.integer)):
                values.append(str(int(value)))
            else:
                values.append(str(value))
        table.insert("", "end", values=values)
    if TABLE_NOTEBOOK is not None and tab_key in TABLE_FRAMES:
        TABLE_NOTEBOOK.select(TABLE_FRAMES[tab_key])
    if open_window and TABLE_WINDOW is not None:
        TABLE_WINDOW.deiconify()
        TABLE_WINDOW.lift()


make_button(table_head, "OPEN QUESTION TABLE TABS", ensure_tables_window, PURPLE).pack(side="right", padx=4)
make_button(table_head, "EXPORT RESULTS CSV", export_results, GREEN).pack(side="right", padx=4)
make_button(table_head, "EXPORT CLEAN DATA", export_clean, BLUE).pack(side="right", padx=4)


# Data quality panel
quality_box = tk.Frame(
    body,
    bg=WHITE,
    highlightbackground=BORDER,
    highlightthickness=1
)

quality_box.pack(fill="x", padx=30, pady=10)

tk.Label(
    quality_box,
    text="DATA QUALITY & CLEANING",
    bg=WHITE,
    fg=BLUE,
    font=("Segoe UI", 9, "bold")
).pack(anchor="w", padx=17, pady=(13, 4))

quality_text = tk.Text(
    quality_box,
    height=7,
    wrap="word",
    bg="#F8FAFE",
    fg=TEXT,
    font=("Consolas", 9),
    relief="flat",
    padx=12,
    pady=10
)

quality_text.pack(fill="x", padx=14, pady=(0, 13))

quality_text.insert(
    "1.0",
    "No dataset loaded. Upload your workbook to view "
    "import and cleaning statistics."
)

quality_text.configure(state="disabled")

# Connect the persistent navigation rail to the corresponding workspace panels.
NAV_TARGETS.update({
    "overview": intro,
    "dataset": sheet_box,
    "questions": qframe,
    "results": result_box,
    "visuals": graph_box,
    "tables": table_box,
    "quality": quality_box,
})


def set_quality(text):
    quality_text.configure(state="normal")
    quality_text.delete("1.0", "end")
    quality_text.insert("1.0", text)
    quality_text.configure(state="disabled")


# ============================================================
# 5. VISUAL CHARTS - BUILT-IN TKINTER CANVAS
# ============================================================

def set_chart(frame, label_col, value_col, title, color=BLUE):
    chart_state.update({
        "frame": frame.copy(),
        "label": label_col,
        "value": value_col,
        "title": title,
        "color": color
    })

    redraw_chart()


def redraw_chart():
    chart.delete("all")

    width = max(chart.winfo_width(), 600)
    height = max(chart.winfo_height(), 320)

    chart.create_text(
        20, 18,
        text=chart_state["title"],
        anchor="w",
        fill=NAVY,
        font=("Segoe UI", 12, "bold")
    )

    frame = chart_state["frame"]

    if frame is None or frame.empty:
        chart.create_text(
            width / 2,
            height / 2,
            text="Upload data and run an analysis to display charts",
            fill=MUTED,
            font=("Segoe UI", 11)
        )
        return

    label_col = chart_state["label"]
    value_col = chart_state["value"]

    if label_col not in frame.columns or value_col not in frame.columns:
        return

    view = frame[[label_col, value_col]].copy().dropna()

    view[value_col] = pd.to_numeric(
        view[value_col],
        errors="coerce"
    )

    view = view.dropna().head(12)

    if view.empty:
        return

    view = view.sort_values(value_col, ascending=True)

    left = 205
    right = width - 28
    top = 54
    bottom = height - 28

    plot_width = max(100, right - left)
    plot_height = max(100, bottom - top)

    max_value = max(
        float(view[value_col].abs().max()),
        1
    )

    # Grid lines and axis labels.
    chart.create_line(
        left, top, left, bottom,
        fill="#C9D2E2"
    )

    for tick in range(5):
        x = left + plot_width * tick / 4

        chart.create_line(
            x, top, x, bottom,
            fill="#EDF1F7"
        )

        chart.create_text(
            x, bottom + 10,
            text=f"{max_value * tick / 4:.1f}",
            anchor="n",
            fill=MUTED,
            font=("Segoe UI", 8)
        )

    gap = 5
    row_height = max(
        14,
        (plot_height - gap * (len(view) - 1)) / len(view)
    )

    for i, (_, row) in enumerate(view.iterrows()):
        y1 = top + i * (row_height + gap)
        y2 = y1 + row_height

        label = str(row[label_col])

        if len(label) > 27:
            label = label[:24] + "..."

        value = float(row[value_col])

        chart.create_text(
            left - 10,
            (y1 + y2) / 2,
            text=label,
            anchor="e",
            fill=TEXT,
            font=("Segoe UI", 8)
        )

        bar_end = left + plot_width * abs(value) / max_value

        bar_color = RED if value < 0 else chart_state["color"]

        chart.create_rectangle(
            left, y1,
            max(left + 1, bar_end), y2,
            fill=bar_color,
            outline=""
        )

        chart.create_text(
            min(bar_end + 5, right - 2),
            (y1 + y2) / 2,
            text=f"{value:.2f}",
            anchor="w",
            fill=TEXT,
            font=("Segoe UI", 8)
        )

    chart.create_text(
        (left + right) / 2,
        height - 3,
        text=f"{value_col.replace('_', ' ').title()}  •  Showing {len(view)} rows",
        fill=MUTED,
        font=("Segoe UI", 8)
    )


chart.bind(
    "<Configure>",
    lambda event: redraw_chart()
)


def refresh_worksheet_list(paths):
    """Populate the selector with every sheet, including descriptive sheets."""
    global WORKSHEETS, WORKSHEET_LOOKUP
    WORKSHEETS = []
    WORKSHEET_LOOKUP = {}

    for path in paths:
        filename = os.path.basename(path)
        extension = os.path.splitext(path)[1].lower()

        if extension == ".csv":
            label = f"{filename}  |  CSV data"
            item = {
                "label": label,
                "path": path,
                "source_file": filename,
                "sheet": None,
                "display_name": "CSV data"
            }
            WORKSHEETS.append(item)
            WORKSHEET_LOOKUP[label] = item
            continue

        with warnings.catch_warnings():
            warnings.filterwarnings(
                "ignore",
                message=r"Workbook contains no default style.*",
                category=UserWarning,
                module=r"openpyxl\.styles\.stylesheet"
            )
            excel = pd.ExcelFile(path)

        for sheet_name in excel.sheet_names:
            label = f"{filename}  |  {sheet_name}"
            item = {
                "label": label,
                "path": path,
                "source_file": filename,
                "sheet": sheet_name,
                "display_name": sheet_name
            }
            WORKSHEETS.append(item)
            WORKSHEET_LOOKUP[label] = item

    labels = [item["label"] for item in WORKSHEETS]
    sheet_selector.configure(values=labels)

    if labels:
        sheet_selector.current(0)
        sheet_status.configure(
            text=(
                f"{len(labels)} worksheet(s) available. "
                "Summary and Structure are included; choose a sheet and use View or Analyze."
            )
        )
    else:
        sheet_selector.set("")
        sheet_status.configure(text="No worksheets were found in the selected file(s).")


def selected_worksheet():
    label = sheet_selector.get().strip()
    if not label or label not in WORKSHEET_LOOKUP:
        messagebox.showwarning(
            "Select worksheet",
            "Upload a workbook and select a worksheet first."
        )
        return None
    return WORKSHEET_LOOKUP[label]


def read_raw_worksheet(item):
    path = item["path"]
    sheet_name = item["sheet"]
    extension = os.path.splitext(path)[1].lower()

    with warnings.catch_warnings():
        warnings.filterwarnings(
            "ignore",
            message=r"Workbook contains no default style.*",
            category=UserWarning,
            module=r"openpyxl\.styles\.stylesheet"
        )
        if extension == ".csv" or sheet_name is None:
            return pd.read_csv(path, header=None, dtype=object)
        return pd.read_excel(
            path,
            sheet_name=sheet_name,
            header=None,
            dtype=object
        )


def view_selected_sheet():
    item = selected_worksheet()
    if item is None:
        return

    try:
        raw = read_raw_worksheet(item)
        show_table(raw, "worksheet", open_window=True)
        result_title.configure(text=f"Worksheet view — {item['display_name']}")
        result_summary.configure(
            text=(
                f"Showing the original worksheet '{item['display_name']}' "
                f"from {item['source_file']}: {len(raw):,} rows × "
                f"{len(raw.columns):,} columns. The first 1,000 rows are displayed."
            )
        )
        set_chart(
            pd.DataFrame(), "", "",
            f"Raw worksheet view — {item['display_name']}", BLUE
        )
        sheet_status.configure(
            text=f"Loaded {item['display_name']}: {len(raw):,} rows × {len(raw.columns):,} columns."
        )
    except Exception as error:
        messagebox.showerror("Worksheet view error", str(error))


def analyze_selected_sheet():
    item = selected_worksheet()
    if item is None:
        return

    # Summary/Structure remain selectable and viewable, but aren't mixed into
    # the numerical observation dataset by the Eurostat parser.
    mask = (
        DATA["source_file"].astype(str).eq(item["source_file"])
        & DATA["sheet"].astype(str).eq(str(item["sheet"]))
    ) if not DATA.empty and item["sheet"] is not None else pd.Series(dtype=bool)

    selected = DATA[mask].copy() if not DATA.empty and item["sheet"] is not None else pd.DataFrame()

    if selected.empty:
        view_selected_sheet()
        sheet_status.configure(
            text=(
                f"'{item['display_name']}' is selectable and its original contents are shown. "
                "No parsed numeric observations were found for this sheet (typical for Summary/Structure)."
            )
        )
        return

    try:
        show_table(selected, "sheet_analysis", open_window=True)
        result_title.configure(text=f"Individual sheet analysis — {item['display_name']}")
        result_summary.configure(
            text=(
                f"{len(selected):,} parsed numeric observations from "
                f"{item['display_name']}. The table shows this sheet only; "
                "the chart shows its mean value by year."
            )
        )
        annual = selected.groupby("year", as_index=False)["value"].mean()
        annual = annual.rename(columns={"value": "mean_value"})
        set_chart(
            annual,
            "year",
            "mean_value",
            f"Mean value by year — {item['display_name']}",
            PURPLE
        )
        sheet_status.configure(
            text=f"Analyzed '{item['display_name']}': {len(selected):,} numeric observations."
        )
    except Exception as error:
        messagebox.showerror("Worksheet analysis error", str(error))


def show_overview():
    try:
        frame = cloud_data()

        annual = frame.groupby(
            "year",
            as_index=False
        )["value"].mean()

        annual = annual.rename(
            columns={"value": "mean_value"}
        )

        set_chart(
            annual,
            "year",
            "mean_value",
            "Average cloud-storage indicator across loaded records",
            BLUE
        )

    except Exception:
        set_chart(
            pd.DataFrame(),
            "",
            "",
            "Dataset overview"
        )


# ============================================================
# 6. UPLOAD WORKBOOK
# ============================================================

def upload():
    global DATA, QUALITY, SOURCE_NAME, LAST_RESULTS

    paths = filedialog.askopenfilenames(
        title="Select Eurostat Excel or CSV",
        filetypes=[
            ("Excel / CSV", "*.xlsx *.xlsm *.xls *.csv"),
            ("All files", "*.*")
        ]
    )

    if not paths:
        return

    try:
        set_upload_status("amber", "DATA: LOADING")
        root.configure(cursor="watch")
        root.update_idletasks()

        DATA, QUALITY, SOURCE_NAME = load_files(list(paths))
        LAST_RESULTS = {}
        refresh_worksheet_list(list(paths))

        metric_labels[0].configure(
            text=f"{QUALITY['observations']:,}"
        )

        metric_labels[1].configure(
            text=str(QUALITY["countries"])
        )

        metric_labels[2].configure(
            text=f"{QUALITY['year_min']}–{QUALITY['year_max']}"
        )

        metric_labels[3].configure(
            text=str(QUALITY["data_sheets_loaded"])
        )

        set_quality(
            f"Source: {SOURCE_NAME}\n"
            f"Worksheets found: {QUALITY['worksheets_found']}\n"
            f"Data sheets loaded: {QUALITY['data_sheets_loaded']}\n"
            f"Valid observations: {QUALITY['observations']:,}\n"
            f"Countries/locations: {QUALITY['countries']}\n"
            f"Year range: {QUALITY['year_min']}–{QUALITY['year_max']}\n"
            f"Duplicates removed: {QUALITY['duplicates_removed']}\n"
            f"Blank/flagged/nonnumeric values skipped: "
            f"{QUALITY['missing_or_flagged_skipped']}\n\n"
            "Cleaning policy:\n"
            "- Missing values are not replaced with zero.\n"
            "- Numeric values with readable status flags are retained.\n"
            "- Country, year, indicator, population type and sheet are retained.\n"
            "- Forecasts are estimates, not guaranteed future values."
        )

        result_title.configure(
            text="Dataset loaded successfully"
        )

        result_summary.configure(
            text=(
                f"{len(paths)} file(s) loaded. "
                f"{QUALITY['observations']:,} valid observations "
                "are ready. Select one of the six analyses."
            )
        )

        show_overview()
        set_upload_status("green", "DATA: ONLINE")

        messagebox.showinfo(
            "Upload complete",
            "Dataset loaded and cleaned successfully."
        )

    except Exception as error:
        set_upload_status("red", "DATA: FAILED")
        messagebox.showerror(
            "Upload error",
            str(error)
        )

    finally:
        root.configure(cursor="")



def remove_dataset():
    """Clear the currently loaded dataset and reset the dashboard."""
    global DATA, QUALITY, SOURCE_NAME, LAST_RESULTS, CURRENT_KEY
    global WORKSHEETS, WORKSHEET_LOOKUP, MODEL_VALIDATION, MODEL_METRICS, BCD_RECOMMENDATIONS

    if DATA.empty:
        messagebox.showinfo("No dataset", "There is no dataset currently loaded.")
        return

    confirmed = messagebox.askyesno(
        "Remove dataset",
        "Remove the currently loaded dataset and clear all dashboard results?\n\n"
        "This does not delete or modify the original file on your computer."
    )
    if not confirmed:
        return

    DATA = pd.DataFrame()
    QUALITY = {}
    SOURCE_NAME = ""
    LAST_RESULTS = {}
    MODEL_VALIDATION = pd.DataFrame()
    MODEL_METRICS = {}
    BCD_RECOMMENDATIONS = []
    set_upload_status("amber", "DATA: WAITING")
    CURRENT_KEY = None
    WORKSHEETS = []
    WORKSHEET_LOOKUP = {}

    # Reset summary and regression cards.
    for label in metric_labels:
        label.configure(text="—")
    for label in regression_value_labels.values():
        label.configure(text="—")

    # Clear worksheet selector and status.
    sheet_selector.configure(values=[])
    sheet_selector.set("")
    sheet_status.configure(
        text="Dataset removed. Upload a workbook to list its worksheets."
    )

    # Clear every question-wise table without closing the table window.
    for table in TABLE_TREES.values():
        for row_id in table.get_children():
            table.delete(row_id)
        table["columns"] = ()

    # Reset chart and result summary.
    set_chart(
        pd.DataFrame(), "", "",
        "Upload a dataset to see a chart", BLUE
    )
    result_title.configure(text="Upload a dataset to begin")
    result_summary.configure(
        text="Dataset removed. Upload a workbook and run an analysis."
    )

    # Reset data quality panel.
    set_quality(
        "No dataset loaded. Upload your workbook to view "
        "import and cleaning statistics."
    )

    messagebox.showinfo(
        "Dataset removed",
        "The dataset and its dashboard results have been cleared."
    )


# ============================================================
# 7. PYTHON + R LANGUAGE INTEGRATION
# ============================================================

def run_r_analysis():
    """Run R statistical analysis from the Python dashboard."""

    if DATA.empty:
        messagebox.showwarning(
            "No dataset",
            "Please click UPLOAD DATASET and load your Excel workbook first."
        )
        return

    # First search Windows PATH, then use the known R installation path.
    rscript = shutil.which("Rscript") or shutil.which("Rscript.exe")

    if not rscript:
        possible_paths = [
            r"C:\Program Files\R\R-4.6.1\bin\x64\Rscript.exe",
            r"C:\Program Files\R\R-4.6.1\bin\Rscript.exe",
        ]

        for candidate in possible_paths:
            if os.path.isfile(candidate):
                rscript = candidate
                break

    if not rscript:
        messagebox.showerror(
            "Rscript not found",
            "Could not find Rscript.exe.\n\n"
            "Please check this folder:\n"
            r"C:\Program Files\R\R-4.6.1\bin\x64"
        )
        return

    try:
        with tempfile.TemporaryDirectory(
            prefix="cloudbuzz_r_"
        ) as temp_dir:

            input_csv = os.path.join(
                temp_dir, "cloudbuzz_data.csv"
            )
            output_csv = os.path.join(
                temp_dir, "r_year_summary.csv"
            )
            script_path = os.path.join(
                temp_dir, "cloudbuzz_analysis.R"
            )

            # Send the existing cleaned dataset from Python to R.
            DATA.to_csv(
                input_csv,
                index=False,
                encoding="utf-8"
            )

            r_code = r'''
args <- commandArgs(trailingOnly = TRUE)

if (length(args) < 2) {
    stop("Input and output file paths are required.")
}

data <- read.csv(
    args[1],
    stringsAsFactors = FALSE
)

if (!all(c("year", "value") %in% names(data))) {
    stop("The dataset must contain year and value columns.")
}

data$year <- suppressWarnings(as.integer(data$year))
data$value <- suppressWarnings(as.numeric(data$value))

years <- sort(unique(data$year[!is.na(data$year)]))

if (length(years) == 0) {
    stop("No valid year values were found.")
}

summary_rows <- lapply(years, function(y) {
    x <- data$value[data$year == y]
    x <- x[!is.na(x) & is.finite(x)]
    n <- length(x)

    data.frame(
        year = y,
        observations = n,
        mean_value = if (n > 0) mean(x) else NA_real_,
        median_value = if (n > 0) median(x) else NA_real_,
        standard_deviation =
            if (n > 1) sd(x) else NA_real_,
        minimum = if (n > 0) min(x) else NA_real_,
        maximum = if (n > 0) max(x) else NA_real_
    )
})

result <- do.call(rbind, summary_rows)

write.csv(
    result,
    args[2],
    row.names = FALSE,
    na = ""
)
'''

            with open(
                script_path, "w", encoding="utf-8"
            ) as script_file:
                script_file.write(r_code)

            # Execute the R script from Python.
            process = subprocess.run(
                [
                    rscript,
                    script_path,
                    input_csv,
                    output_csv
                ],
                capture_output=True,
                text=True,
                timeout=60,
                check=False
            )

            if process.returncode != 0:
                error_text = (
                    process.stderr
                    or process.stdout
                    or "R returned an unknown error."
                )
                raise RuntimeError(error_text.strip())

            if not os.path.isfile(output_csv):
                raise RuntimeError(
                    "R ran, but its results file was not created."
                )

            # Return the results from R to the Python dashboard.
            r_result = pd.read_csv(output_csv)

            if r_result.empty:
                raise RuntimeError(
                    "R completed, but the summary contains no results."
                )

            show_table(
                r_result,
                "r_stats",
                open_window=True
            )

            messagebox.showinfo(
                "R analysis successful",
                "Python successfully ran the R statistical script.\n\n"
                "R calculated annual:\n"
                "- Observation count\n"
                "- Mean\n"
                "- Median\n"
                "- Standard deviation\n"
                "- Minimum and maximum\n\n"
                "Open the R Statistical Summary table to view results."
            )

    except subprocess.TimeoutExpired:
        messagebox.showerror(
            "R analysis timeout",
            "R took longer than 60 seconds to finish."
        )

    except Exception as error:
        messagebox.showerror(
            "R analysis error",
            str(error)
        )


# ============================================================
# 8. REPORT EXPORT
# ============================================================

def export_report():
    if DATA.empty:
        messagebox.showwarning(
            "No data",
            "Please upload a dataset first."
        )
        return

    path = filedialog.asksaveasfilename(
        title="Save analysis report",
        defaultextension=".txt",
        initialfile="cloudbuzz_analysis_report.txt",
        filetypes=[("Text report", "*.txt")]
    )

    if not path:
        return

    try:
        report_lines = [
            "cloudbuzz - CLOUD STORAGE ANALYTICS REPORT",
            "=" * 55,
            f"Generated: {datetime.now().strftime('%d %B %Y %H:%M')}",
            f"Source: {SOURCE_NAME}",
            "",
            "DATA QUALITY",
            str(QUALITY),
            "",
            "ANALYSIS RESULTS"
        ]

        analyses = [
            ("Q1 - Country growth 2014-2020", q1_growth),
            ("Q2 - Age-group growth 2019-2020", q2_age_increase),
            ("Q3 - Cloud-storage forecast 2023", q3_forecast),
            ("Q4 - Highest country usage 2020", q4_highest_2020),
            ("Q5 - Largest decrease 2019-2020", q5_biggest_decrease),
            ("Q6 - Highest age-group usage 2020", q6_top_age_2020)
        ]

        for title, function in analyses:
            report_lines.extend([
                "",
                title,
                "-" * len(title)
            ])

            try:
                result = function()
                report_lines.append(
                    result.head(15).to_string(index=False)
                )

            except Exception as error:
                report_lines.append(
                    "Could not calculate: " + str(error)
                )

        if MODEL_METRICS:
            report_lines.extend([
                "",
                "LINEAR REGRESSION OUT-OF-SAMPLE VALIDATION",
                str(MODEL_METRICS),
                "",
                "COUNTRY-YEAR HOLDOUT DETAILS",
                MODEL_VALIDATION.to_string(index=False) if not MODEL_VALIDATION.empty else "No validation details."
            ])
        if BCD_RECOMMENDATIONS:
            report_lines.extend(["", "BCD BUSINESS RECOMMENDATIONS"])
            report_lines.extend([f"- {tip}" for tip in BCD_RECOMMENDATIONS])

        report_lines.extend([
            "",
            "METHOD NOTES",
            "Growth is measured in percentage points.",
            "Age-group change is averaged across comparable countries.",
            "Q3 uses per-country ordinary least-squares linear regression.",
            "Validation uses chronological holdout observations, not random shuffling.",
            "R-squared can be negative on test data; this indicates performance worse than predicting the test mean.",
            "RSE is residual standard error; RMSE is root mean squared prediction error.",
            "Missing values are not converted to zero."
        ])

        with open(path, "w", encoding="utf-8") as file:
            file.write("\n".join(report_lines))

        messagebox.showinfo(
            "Report saved",
            f"Report generated successfully:\n{path}"
        )

    except Exception as error:
        messagebox.showerror(
            "Report error",
            str(error)
        )


make_button(
    header,
    "ANALYSIS",
    run_r_analysis,
    PURPLE
).pack(side="right", padx=4, pady=23)

make_button(
    header,
    "OPEN TABLE TABS",
    ensure_tables_window,
    ORANGE
).pack(side="right", padx=4, pady=23)

make_button(
    header,
    "EXPORT REPORT",
    export_report,
    GREEN
).pack(side="right", padx=4, pady=23)

make_button(
    header,
    "REMOVE DATASET",
    remove_dataset,
    RED
).pack(side="right", padx=4, pady=23)

make_button(
    header,
    "UPLOAD DATASET",
    upload,
    BLUE
).pack(side="right", padx=4, pady=23)


# ============================================================
# 8. START APP
# ============================================================

if __name__ == "__main__":
    root.mainloop()
