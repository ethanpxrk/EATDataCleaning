"""Clean raw EAT 2026 vegetation-survey field data into an analysis-ready table.

Field data sheets generally need much cleaning. Problems include: inconsistent
species names, mistyped codes, wrong dates, stray punctuation, and data written
once per block and left blank below. This script normalizes all of that against
a controlled species-code reference, then returns a tidy dataset plus a QA report
of every oddity it couldn't neatly handle.

Usage
-----
    python clean_field_data.py --field FieldDataSheet.csv \\
                               --codes SpeciesCodes.xlsx \\
                               --outdir out/

Defaults = (FieldDataSheet.csv, SpeciesCodes.xlsx, and current dir),
so `python clean_field_data.py` works when the files sit alongside the script.

Inputs
------
1. Field CSV (--field), read as raw strings. Columns are matched by keyword rather
   than exact label, so header-wording differences are tolerated. All the following
   must be present or the run aborts with a ValueError naming what's missing:
       date, observer, land use, x, y, ground treatment,
       perennial (cover), annual (cover), species, code, stem (count), max height
   Any extra columns are ignored.

2. Species Codes (--codes), an .xlsx with these sheets:
       SpeciesCodes    (required)  Code, CommonName, Binomial, Genus, Species
       NameLookup      (required)  LookupName, Code   -- free-text name -> code
       FieldStringMap  (optional)  FieldName, ResolvedCode
                                   -- dataset-specific last-resort fallback

What it does
------------
- Renames matched columns to canonical names and drops fully-empty rows.
- Forward-fills plot metadata (date, observer, land_use, x, y, ground_treatment,
  perennial/annual cover) down each block, matching the "enter once, leave blank
  below" convention.
- Parses M/D or M/D/Y dates to ISO (YYYY-MM-DD). The year is always forced to
  ASSUMED_YEAR to handle common year typos. Set this before running.
- Lowercases land_use, normalizes observer spacing ("EP+ DH" -> "EP + DH"), and
  maps ground-treatment spellings to {nfix, non}. Spellings resolved by assumption
  (fix / nifix / nifx / nfx -> nfix) are flagged; unrecognized ones are left as-is
  and flagged.
- Coerces numeric fields (x, y, cover %, stem_count, max_height), stripping stray
  characters where it can and blanking truly non-numeric values.
- Strips trailing punctuation and case-folds the species/code text before lookup,
  so "Blunt Broom Sedge," matches "blunt broom sedge".

Species resolution
------------------
Each row's species is resolved through this fallback chain; code_source records
which step won:
    name-is-code   the species text is itself a valid code
    name-lookup    the species name matches NameLookup
    entered-code   the entered code is valid as-is
    typo-fixed     the entered code matches a known typo (see CODE_TYPO_FIX)
    fieldmap       matched via the optional FieldStringMap sheet
    unresolved     nothing matched -- left blank and flagged
When a name resolves but the recorder's own code disagrees, the name wins and the
conflict is noted in QA.

Outputs (written to --outdir)
-----------------------------
    field_data_cleaned.xlsx   sheet "Cleaned" + sheet "QA_Flags"
    field_data_cleaned.csv    the Cleaned sheet only
A run summary (row counts, resolution tallies, flag count, duplicate count) prints
to the console.

Notes
-----
- Exact-duplicate rows (identical across every column) are flagged in QA but NOT
  removed, since a species can legitimately recur within a plot.
- Nothing is dropped except fully-empty rows; questionable values are preserved
  and surfaced in QA_Flags for manual review rather than silently discarded.
- Adjust ASSUMED_YEAR at the top of the file when reusing this for a new season.
"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import pandas as pd


ASSUMED_YEAR = 2025

FFILL_FIELDS = [
    "date", "observer", "land_use", "x", "y",
    "ground_treatment", "pct_perennial_cover", "pct_annual_cover",
]

NUMERIC_FIELDS = [
    "x", "y", "pct_perennial_cover", "pct_annual_cover",
    "stem_count", "max_height",
]

TREATMENT_MAP = {
    "nfix": "nfix", "n-fix": "nfix", "n fix": "nfix", "fix": "nfix",
    "nifix": "nfix", "nifx": "nfix", "nfx": "nfix",
    "non": "non", "nonfix": "non", "non-fix": "non", "non fix": "non",
}

TREATMENT_ASSUMPTIONS = {"fix": "nfix", "nifix": "nfix", "nifx": "nfix", "nfx": "nfix"}

CODE_TYPO_FIX = {
    "civr": "vicr", "oprvu": "orvu", "rorvu": "orvu", "ruactt": "ruac",
    "sre": "osre", "tugi": "tugl", "ky": "sogi", "jual": "juef",
}


def norm_text(value) -> str:
    """Trim and collapse internal whitespace; NaN -> ''. Lowercase not applied."""
    if pd.isna(value):
        return ""
    return re.sub(r"\s+", " ", str(value).strip())


def norm_key(value) -> str:
    """Normalized lookup key. (trimmed, single-spaced, lowercased.)"""
    return norm_text(value).lower()


def to_number(value):
    """Extract the first numeric value from a cell, else None."""
    if pd.isna(value):
        return None, False
    raw = str(value).strip()
    if raw == "":
        return None, False
    # A clean number?
    try:
        n = float(raw)
        return (int(n) if n.is_integer() else n), False
    except ValueError:
        pass
    m = re.search(r"-?\d+(?:\.\d+)?", raw)
    if m:
        n = float(m.group())
        return (int(n) if n.is_integer() else n), True  # dirty: had extra chars
    return None, True  # unparseable


def strip_trailing_punct(value: str) -> str:
    """Remove trailing punctuation/whitespace"""
    return re.sub(r"[\s.,;:/\\|\-\u2013\u2014]+$", "", norm_text(value))


def normalize_observer(value: str) -> str:
    """Single names untouched. Normalizes joint (e.g. 'EP+ DH' -> 'EP + DH')"""
    v = norm_text(value)
    if v == "":
        return ""
    parts = [p.strip().upper() for p in v.split("+") if p.strip()]
    return " + ".join(parts)


def load_reference(codes_path: Path):
    """Return (name->code dict, code->row dict, fieldmap name->code dict)."""
    xls = pd.ExcelFile(codes_path)

    species = pd.read_excel(xls, "SpeciesCodes").fillna("")
    code_info = {
        str(r["Code"]).strip().lower(): {
            "common_name": r["CommonName"],
            "binomial": r["Binomial"],
            "genus": r["Genus"],
            "species": r["Species"],
        }
        for _, r in species.iterrows()
        if str(r["Code"]).strip()
    }
    valid_codes = set(code_info)

    lookup = pd.read_excel(xls, "NameLookup").fillna("")
    name_to_code = {}
    for _, r in lookup.iterrows():
        key = norm_key(r["LookupName"])
        code = str(r["Code"]).strip().lower()
        if key and code in valid_codes:
            name_to_code.setdefault(key, code)

    # Optional dataset-specific fallback.
    fieldmap = {}
    if "FieldStringMap" in xls.sheet_names:
        fm = pd.read_excel(xls, "FieldStringMap").fillna("")
        for _, r in fm.iterrows():
            key = norm_key(r["FieldName"])
            code = str(r["ResolvedCode"]).strip().lower()
            if key and code in valid_codes:
                fieldmap.setdefault(key, code)

    return name_to_code, code_info, valid_codes, fieldmap


def resolve_species(species_raw, code_entered, name_to_code, valid_codes, fieldmap):
    """Return (final_code, source, note). final_code is '' if unresolved."""
    key = norm_key(species_raw)
    entered = norm_key(code_entered)

    # (a) Species text itself is a valid code (e.g. someone typed 'favi').
    if key in valid_codes:
        return key, "name-is-code", ""

    # (b) Name matches the lookup table.
    if key in name_to_code:
        code = name_to_code[key]
        # Note when the recorder's own code disagreed with the name.
        if entered and entered != code:
            fixed = CODE_TYPO_FIX.get(entered, entered)
            if fixed != code:
                return code, "name-lookup", f"entered code '{entered}' != name '{code}'"
        return code, "name-lookup", ""

    # (c) Entered code is valid on its own.
    if entered in valid_codes:
        return entered, "entered-code", ""

    # (d) Entered code is a known typo.
    if entered in CODE_TYPO_FIX:
        return CODE_TYPO_FIX[entered], "typo-fixed", f"code '{entered}' -> '{CODE_TYPO_FIX[entered]}'"

    # (e) Dataset-specific fallback.
    if key in fieldmap:
        return fieldmap[key], "fieldmap", ""

    return "", "unresolved", "no code and name not recognized"


def match_columns(df: pd.DataFrame) -> dict:
    """Map canonical field names to the raw sheet's actual column labels."""
    lower = {c: norm_key(c) for c in df.columns}

    def find(*needles):
        for col, lc in lower.items():
            if all(n in lc for n in needles):
                return col
        return None

    mapping = {
        "date": find("date"),
        "observer": find("observer"),
        "land_use": find("land", "use"),
        "x": next((c for c, lc in lower.items() if lc == "x"), None),
        "y": next((c for c, lc in lower.items() if lc == "y"), None),
        "ground_treatment": find("ground", "treatment"),
        "pct_perennial_cover": find("perennial"),
        "pct_annual_cover": find("annual"),
        "species": next((c for c, lc in lower.items() if lc == "species"), None),
        "code": next((c for c, lc in lower.items() if lc == "code"), None),
        "stem_count": find("stem"),
        "max_height": find("max", "height"),
    }
    missing = [k for k, v in mapping.items() if v is None]
    if missing:
        raise ValueError(
            f"Could not find these columns in the field sheet: {missing}\n"
            f"Columns present: {list(df.columns)}"
        )
    return mapping


def parse_date(value, assumed_year=ASSUMED_YEAR):
    """Parse a M/D or M/D/Y date, forcing the year to `assumed_year`."""
    v = norm_text(value)
    if not v:
        return None, "empty"
    parts = [p for p in re.split(r"[/\-.]", v) if p != ""]
    try:
        if len(parts) == 2:
            month, day = int(parts[0]), int(parts[1])
            status = "year_assumed"
        elif len(parts) == 3:
            month, day = int(parts[0]), int(parts[1])
            given = int(parts[2])
            if given < 100:
                given += 2000
            status = "ok" if given == assumed_year else "year_forced"
        else:
            return None, "unparseable"
        return pd.Timestamp(year=assumed_year, month=month, day=day), status
    except (ValueError, TypeError):
        return None, "unparseable"


def clean(field_path: Path, codes_path: Path, outdir: Path):
    name_to_code, code_info, valid_codes, fieldmap = load_reference(codes_path)

    raw = pd.read_csv(field_path, dtype=str)
    colmap = match_columns(raw)

    # Rename to canonical names and keep only the columns we understand
    df = raw[[colmap[k] for k in colmap]].copy()
    df.columns = list(colmap.keys())

    # Trim text; treat pure-empty rows as droppable
    for c in df.columns:
        df[c] = df[c].map(norm_text)
    df = df[~(df == "").all(axis=1)].reset_index(drop=True)

    flags = []  # (row, field, issue) tuples for the QA report

    # Forward-fill plot metadata down each block
    for c in FFILL_FIELDS:
        df[c] = df[c].replace("", pd.NA).ffill()
    df = df.fillna("")

    # Date -> ISO
    iso_dates = []
    for i, orig in enumerate(df["date"]):
        ts, status = parse_date(orig)
        if status == "unparseable" and orig:
            flags.append((i, "date", f"unparseable date '{orig}'"))
        elif status == "year_forced":
            flags.append((i, "date",
                          f"year in '{orig}' overwritten to {ASSUMED_YEAR}"))
        iso_dates.append(ts.strftime("%Y-%m-%d") if ts is not None else "")
    df["date"] = iso_dates

    # Land use -> lowercase token
    df["land_use"] = df["land_use"].str.lower()

    # Observer spacing
    df["observer"] = df["observer"].map(normalize_observer)

    # Ground treatment
    def fix_treatment(i, v):
        key = norm_key(v)
        if key == "":
            return ""
        if key in TREATMENT_MAP:
            out = TREATMENT_MAP[key]
            if key in TREATMENT_ASSUMPTIONS:
                flags.append((i, "ground_treatment",
                              f"'{v}' normalized to '{out}' (assumption)"))
            return out
        flags.append((i, "ground_treatment", f"unrecognized treatment '{v}'"))
        return v  # leave as-is for review
    df["ground_treatment"] = [fix_treatment(i, v) for i, v in enumerate(df["ground_treatment"])]

    # Numeric coercion
    for c in NUMERIC_FIELDS:
        cleaned_vals = []
        for i, v in enumerate(df[c]):
            n, dirty = to_number(v)
            if v and n is None:
                flags.append((i, c, f"non-numeric value '{v}' -> blank"))
            elif dirty and n is not None:
                flags.append((i, c, f"stripped junk from '{v}' -> {n}"))
            cleaned_vals.append(n)
        df[c] = cleaned_vals

    # Raw string columns: strip trailing punctuation, then case-fold in place.
    # (e.g. 'Blunt Broom Sedge,' -> 'blunt broom sedge').
    for col in ("species", "code"):
        for i, v in enumerate(df[col]):
            stripped = strip_trailing_punct(v)
            if v and stripped != v:
                flags.append((i, col, f"stripped trailing punctuation: '{v}' -> '{stripped}'"))
            df.at[i, col] = stripped.lower()

    # Species resolution
    final_code, common, binom, genus, epithet, source = [], [], [], [], [], []
    for i, r in df.iterrows():
        code, src, note = resolve_species(
            r["species"], r["code"], name_to_code, valid_codes, fieldmap
        )
        final_code.append(code)
        source.append(src)
        info = code_info.get(code, {})
        common.append(info.get("common_name", ""))
        binom.append(info.get("binomial", ""))
        genus.append(info.get("genus", ""))
        epithet.append(info.get("species", ""))
        if src == "unresolved" and (r["species"] or r["code"]):
            flags.append((i, "species", f"unresolved: species='{r['species']}' code='{r['code']}'"))
        elif note:
            flags.append((i, "species", note))

    df["code_entered"] = df["code"]
    df["code_final"] = final_code
    df["code_source"] = source
    df["common_name"] = common
    df["binomial"] = binom
    df["genus"] = genus
    df["species_epithet"] = epithet

    # Final column order
    ordered = [
        "date", "observer", "land_use", "x", "y", "ground_treatment",
        "pct_perennial_cover", "pct_annual_cover",
        "species", "code_entered", "code_final", "common_name", "binomial",
        "genus", "species_epithet", "code_source",
        "stem_count", "max_height",
    ]
    cleaned = df[ordered].rename(columns={"species": "species_raw"})

    # Flag exact-duplicate rows. Flagged in QA
    from collections import defaultdict as _dd
    row_key = cleaned.fillna("\x00").astype(str).agg("\x1f".join, axis=1)
    groups = _dd(list)
    for pos, key in zip(cleaned.index, row_key):
        groups[key].append(pos)
    n_dup_rows = 0
    for members in groups.values():
        if len(members) > 1:
            for pos in members:
                n_dup_rows += 1
                flags.append((pos, "(whole row)",
                              f"exact duplicate: identical to row(s) "
                              f"{[m for m in members if m != pos]}"))

    # Build QA frame
    qa = pd.DataFrame(flags, columns=["row_index", "field", "issue"])
    if not qa.empty:
        # attach context to each flagged row
        qa["date"] = qa["row_index"].map(cleaned["date"])
        qa["plot_xy"] = qa["row_index"].map(
            lambda i: f"{cleaned.at[i, 'x']},{cleaned.at[i, 'y']}"
        )
        qa["species_raw"] = qa["row_index"].map(cleaned["species_raw"])
        qa = qa[["row_index", "date", "plot_xy", "species_raw", "field", "issue"]]

    # Write outputs
    outdir.mkdir(parents=True, exist_ok=True)
    xlsx_out = outdir / "field_data_cleaned.xlsx"
    csv_out = outdir / "field_data_cleaned.csv"
    with pd.ExcelWriter(xlsx_out, engine="openpyxl") as writer:
        cleaned.to_excel(writer, sheet_name="Cleaned", index=False)
        (qa if not qa.empty else pd.DataFrame(
            columns=["row_index", "date", "plot_xy", "species_raw", "field", "issue"])
         ).to_excel(writer, sheet_name="QA_Flags", index=False)
    cleaned.to_csv(csv_out, index=False)

    # Console summary
    print(f"Rows in  : {len(raw)}")
    print(f"Rows out : {len(cleaned)}  (empty rows dropped)")
    print(f"Resolved species : {(cleaned['code_final'] != '').sum()} / {len(cleaned)}")
    print(f"Unresolved       : {(cleaned['code_final'] == '').sum()}")
    print("Resolution sources:")
    for src, n in cleaned["code_source"].value_counts().items():
        print(f"    {src:14s} {n}")
    print(f"QA flags raised  : {len(qa)}")
    print(f"Exact-duplicate rows flagged : {n_dup_rows}")
    print(f"\nWrote:\n  {xlsx_out}\n  {csv_out}")
    return cleaned, qa


def main(argv=None):
    p = argparse.ArgumentParser(description=__doc__,
                                formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("--field", default="FieldDataSheet.csv",
                   help="raw field data CSV")
    p.add_argument("--codes", default="SpeciesCodes.xlsx",
                   help="enhanced species-code workbook")
    p.add_argument("--outdir", default=".", help="output directory")
    args = p.parse_args(argv)

    field_path, codes_path, outdir = Path(args.field), Path(args.codes), Path(args.outdir)
    for path, what in [(field_path, "field CSV"), (codes_path, "codes workbook")]:
        if not path.exists():
            sys.exit(f"ERROR: {what} not found: {path}")

    clean(field_path, codes_path, outdir)


if __name__ == "__main__":
    main()