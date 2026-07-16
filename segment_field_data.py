#!/usr/bin/env python3
"""
segment_field_data.py
=====================================================================
Split the cleaned EAT field-data export into the three per-sheet
deliverables used last year (2025):

    - Community  : one row per species observation
    - Understory : one row per plot (ground treatment + cover %)
    - Daikons    : one row per plot (daikon count + blank weight fields)

Input  : field_data_cleaned_<date>.csv  (long format, one row per
         species observation, plot-level attributes repeated across rows)
Output : three CSVs matching the 2025 EATData templates.

Column mapping (2026 cleaned export -> 2025 template)
---------------------------------------------------------------------
    date               -> Date / Date:      (reformatted M/D/YYYY)
    observer           -> Observer
    land_use           -> LandUse           ('c'/'p'  -> 'C'/'P')
    ground_treatment   -> Ground            ('nfix'/'non' -> 'Nfix'/'Non')
    x, y               -> x, y  (+ derived Subplot "x,y" and ID "Cx,y")
    common_name        -> Species           (Community)
    stem_count         -> Stems             (Community)
    max_height         -> Max Height (cm)   (Community)
    pct_perennial_cover-> CropCover         (Understory) *see note*
    pct_annual_cover   -> AnnualCover       (Understory)
    stem_count of      -> # Daikons         (Daikons; summed per plot,
      Raphanus sativus                       0 where no daikon recorded)

Notes / assumptions (flagged for review):
  * CropCover <- pct_perennial_cover is a POSITIONAL + distributional
    match, not a name match. Confirmed against 2025: both are the
    median-0, ~50%-zeros, max~90 column. The 2025 "Crop" header is
    treated as legacy naming for the perennial-cover measurement.
  * Daikons weight columns (wet/dry, above/below) and weight-observer
    fields are left blank -- not present in the field export.
  * # Daikons is set to 0 for plots with no Raphanus sativus row,
    matching the 2025 convention (absence == 0 daikons observed).
  * For the 2 plots surveyed across >1 date/observer, the per-plot
    Date/Observer in Understory & Daikons is the modal (most common)
    value for that plot. Community keeps each row's own date/observer.
=====================================================================
"""

from __future__ import annotations

import argparse
from pathlib import Path

import pandas as pd

DAIKON_BINOMIAL = "Raphanus sativus"

COMMUNITY_COLS = [
    "Date", "Observer", "LandUse", "Subplot", "ID", "x", "y",
    "Species", "Stems", "Max Height (cm)",
]
UNDERSTORY_COLS = [
    "Date:", "Observer", "LandUse", "Subplot", "ID", "x", "y",
    "Ground", "CropCover", "AnnualCover",
]
DAIKON_COLS = [
    "Date:", "Observer", "LandUse", "Subplot", "ID", "x", "y", "Ground",
    "# Daikons", "Wet Weight Observer",
    "Aboveground weight (g)", "Belowground weight (g)",
    "Dry Weight Observer",
    "Aboveground Dry Weight (g)", "Belowground Dry Weight (g)",
]


def fmt_date(iso: str) -> str:
    """'2026-06-29' -> '6/29/2026' (no leading zeros), matching 2025 style."""
    if pd.isna(iso):
        return ""
    ts = pd.to_datetime(iso)
    return f"{ts.month}/{ts.day}/{ts.year}"


def fmt_num(v) -> str:
    """Blank for NaN; drop trailing '.0' on whole numbers; keep real fractions."""
    if pd.isna(v):
        return ""
    f = float(v)
    return str(int(f)) if f.is_integer() else str(f)


def land_use_code(lu: str) -> str:
    return str(lu).strip().upper()


def ground_label(g) -> str:
    """'nfix' -> 'Nfix', 'non' -> 'Non'."""
    if pd.isna(g):
        return ""
    return str(g).strip().capitalize()


def subplot(x, y) -> str:
    return f"{int(x)},{int(y)}"


def plot_id(lu: str, x, y) -> str:
    return f"{land_use_code(lu)}{int(x)},{int(y)}"


def modal(series: pd.Series):
    """Most common value in a group; first-seen on ties. Handles NaN."""
    m = series.mode(dropna=True)
    return m.iloc[0] if len(m) else series.iloc[0]


def build_community(fd: pd.DataFrame) -> pd.DataFrame:
    """One row per species observation, preserving field entry order per plot."""
    out = pd.DataFrame({
        "Date": fd["date"].map(fmt_date),
        "Observer": fd["observer"],
        "LandUse": fd["land_use"].map(land_use_code),
        "Subplot": [subplot(x, y) for x, y in zip(fd["x"], fd["y"])],
        "ID": [plot_id(lu, x, y) for lu, x, y in zip(fd["land_use"], fd["x"], fd["y"])],
        "x": fd["x"].astype(int),
        "y": fd["y"].astype(int),
        "Species": fd["common_name"],
        "Stems": fd["stem_count"].map(fmt_num),
        "Max Height (cm)": fd["max_height"].map(fmt_num),
    })
    return out[COMMUNITY_COLS]


def _plot_frame(fd: pd.DataFrame) -> pd.DataFrame:
    """Collapse the long export to one row per (land_use, x, y) plot."""
    agg = (
        fd.groupby(["land_use", "x", "y"], as_index=False)
        .agg(
            date=("date", modal),
            observer=("observer", modal),
            ground_treatment=("ground_treatment", modal),
            pct_perennial_cover=("pct_perennial_cover", "first"),
            pct_annual_cover=("pct_annual_cover", "first"),
        )
        .sort_values(["land_use", "x", "y"])
        .reset_index(drop=True)
    )
    return agg


def _plot_common_cols(plots: pd.DataFrame) -> dict:
    """Shared first-seven columns for Understory / Daikons."""
    return {
        "Observer": plots["observer"],
        "LandUse": plots["land_use"].map(land_use_code),
        "Subplot": [subplot(x, y) for x, y in zip(plots["x"], plots["y"])],
        "ID": [plot_id(lu, x, y) for lu, x, y in zip(plots["land_use"], plots["x"], plots["y"])],
        "x": plots["x"].astype(int),
        "y": plots["y"].astype(int),
        "Ground": plots["ground_treatment"].map(ground_label),
    }


def build_understory(fd: pd.DataFrame) -> pd.DataFrame:
    plots = _plot_frame(fd)
    out = pd.DataFrame({
        "Date:": plots["date"].map(fmt_date),
        **_plot_common_cols(plots),
        "CropCover": plots["pct_perennial_cover"].map(fmt_num),
        "AnnualCover": plots["pct_annual_cover"].map(fmt_num),
    })
    return out[UNDERSTORY_COLS]


def build_daikons(fd: pd.DataFrame) -> pd.DataFrame:
    plots = _plot_frame(fd)

    dk = fd[fd["binomial"] == DAIKON_BINOMIAL]

    counts = (
        dk.groupby(["land_use", "x", "y"])["stem_count"].sum(min_count=1)
        .rename("n_daikons")
    )
    plots_with_daikon = set(map(tuple, dk[["land_use", "x", "y"]].drop_duplicates().values))
    plots = plots.merge(counts, on=["land_use", "x", "y"], how="left")
    no_daikon = ~plots.apply(lambda r: (r["land_use"], r["x"], r["y"]) in plots_with_daikon, axis=1)
    plots.loc[no_daikon, "n_daikons"] = 0  # observed-absent -> 0; missing count stays NaN -> blank

    out = pd.DataFrame({
        "Date:": plots["date"].map(fmt_date),
        **_plot_common_cols(plots),
        "# Daikons": plots["n_daikons"].map(fmt_num),
        "Wet Weight Observer": "",
        "Aboveground weight (g)": "",
        "Belowground weight (g)": "",
        "Dry Weight Observer": "",
        "Aboveground Dry Weight (g)": "",
        "Belowground Dry Weight (g)": "",
    })
    return out[DAIKON_COLS]


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("input", nargs="?",
                    default="field_data_cleaned.csv",
                    help="cleaned long-format field-data CSV")
    ap.add_argument("-o", "--outdir", default=".", help="output directory")
    ap.add_argument("--prefix", default="EATData2026",
                    help="output filename prefix (default: EATData2026)")
    args = ap.parse_args()

    outdir = Path(args.outdir)
    outdir.mkdir(parents=True, exist_ok=True)

    fd = pd.read_csv(args.input)
    # stable ordering: LandUse (C,P), then x, then y, preserving intra-plot order
    fd = fd.sort_values(
        ["land_use", "x", "y"], kind="stable"
    ).reset_index(drop=True)

    builders = {
        "Community": build_community,
        "Understory": build_understory,
        "Daikons": build_daikons,
    }
    for name, fn in builders.items():
        df = fn(fd)
        path = outdir / f"{args.prefix}_{name}.csv"
        df.to_csv(path, index=False)
        print(f"  {name:11s} -> {path}  ({len(df)} rows)")


if __name__ == "__main__":
    main()
