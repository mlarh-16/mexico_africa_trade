"""
datamexico_scraper.py

Fetches Mexican state-level trade data from the Data México OLAP cube
`economy_foreign_trade_ent` and produces seven CSV outputs plus one combined
Excel workbook, focused on trade between Mexican states and African countries
from 2020 onward.

Outputs (also written as separate sheets in mexico_africa_trade.xlsx):
    1. Africa Total             — State × Year × Flow → aggregated Africa total
    2. All Countries            — State × Year × Flow × African Country → value
    3. Priority Countries       — same as #2, filtered to 10 priority countries
    4. All by Category          — State × Year × Flow × Country × Chapter → value
    5. Priority by Category     — same as #4, filtered to 10 priority countries
    6. Partner Count All        — State × Year × Flow → distinct African partners
    7. Partner Count Priority   — State × Year × Flow → distinct priority partners

Data source:
    Data México — cube `economy_foreign_trade_ent` (Secretaría de Economía)
    API:  https://www.economia.gob.mx/datamexico/api/data.jsonrecords
    UI:   https://www.economia.gob.mx/datamexico/en/vizbuilder

NOTE: Values in the Data México cube are already in USD — no conversion needed.
      "Chapter" refers to Data México's 21-group product taxonomy, not HS2.
"""

import argparse

import pandas as pd
import requests

from config import Paths
from logger import logger

# ── Instantiate shared helpers ────────────────────────────────────────────────
paths   = Paths()
session = requests.Session()


# ─────────────────────────────────────────────────────────────────────────────
# 1.  CONFIGURATION
# ─────────────────────────────────────────────────────────────────────────────

# Data México Tesseract OLAP data endpoint.
# Returns JSON (jsonrecords format) with a "data" array of rows.
DATAMEXICO_URL = "https://www.economia.gob.mx/datamexico/api/data.jsonrecords"

# Cube and query parameters.
# NOTE: the Data México UI URL uses dotted names like "Geography.State" and
# "Product.Chapter", but the API only accepts bare LEVEL names. Use `State`,
# `Chapter`, `Date Year`, `Flow`, `Country` — not the dimension-prefixed form.
CUBE            = "economy_foreign_trade_ent"
MEASURES        = "Trade Value"
CONTINENT_CUT   = "af"  # Africa ISO continent code used by Data México

# Fetch A (no product drilldown) — powers outputs 1-3 and 6-7.
DRILLDOWNS_FULL = "Flow,Country,State,Date Year"

# Fetch B — category data.  Data México classifies trade records at three
# product depths (HS2 / HS4 / HS6), and each depth maps to a DIFFERENT
# Chapter hierarchy in the cube.  A single Chapter drilldown only captures
# one depth (~28%).  We query all three hierarchies and merge them to reach
# ~96% category coverage.  The remaining ~4% are added as "Unclassified".
#
#   Product Level 2 → captured by "Chapter 2 Digit"  (~38% of trade)
#   Product Level 4 → captured by "Chapter 4 Digit"  (~31% of trade)
#   Product Level 6 → captured by "Chapter"           (~27% of trade)
#
# All three hierarchies share the same ~21 category labels (Animal Products,
# Machines, Metals, etc.) so they concatenate cleanly.
CATEGORY_DRILLDOWNS = [
    ("Chapter 2 Digit", "HS2-depth records"),
    ("Chapter 4 Digit", "HS4-depth records"),
    ("Chapter",         "HS6-depth records"),
]

# Only include years from START_YEAR onward (project scope: 2020 → present).
# Data México currently publishes through the previous calendar year.
START_YEAR = 2020

# ── Priority African countries ────────────────────────────────────────────────
# These 10 countries receive special focus in outputs 3, 5, and 7.
# Names below match *exactly* how Data México spells them in the cube.
# Verified by probing /api/data.jsonrecords with drilldowns=Country, Continent=af.
# After each run the script prints all African countries found — re-check these
# values if Data México renames a country.
PRIORITY_COUNTRIES = [
    "Algeria",
    "Cape Verde",                         # Data México spelling (not Cabo Verde)
    "Democratic Republic of the Congo",   # Data México spelling (not DR Congo / Congo, Dem. Rep.)
    "Egypt",
    "Ghana",
    "Cote d'Ivoire",                      # Data México spelling (plain ASCII, not Côte d'Ivoire)
    "Morocco",
    "Senegal",
    "South Africa",
    "Tunisia",
]

# ── Country name alias map ────────────────────────────────────────────────────
# Maps common alternative spellings of African countries to the canonical name
# used by Data México. Applied after the fetch so downstream filters work even
# if the cube adds a new spelling variant or the project brief uses a different
# one. Keys = any variant that might appear; Values = canonical Data México name.
COUNTRY_ALIASES: dict[str, str] = {
    # Cape Verde variants
    "Cabo Verde":                       "Cape Verde",
    "Cape Verde":                       "Cape Verde",

    # DR Congo variants
    "Congo, Dem. Rep.":                 "Democratic Republic of the Congo",
    "Democratic Republic of the Congo": "Democratic Republic of the Congo",
    "Dem. Rep. Congo":                  "Democratic Republic of the Congo",
    "DRC":                              "Democratic Republic of the Congo",
    "DR Congo":                         "Democratic Republic of the Congo",
    "Congo (Kinshasa)":                 "Democratic Republic of the Congo",

    # Republic of Congo (different country)
    "Republic of the Congo":            "Republic of the Congo",
    "Congo (Brazzaville)":              "Republic of the Congo",
    "Congo, Rep.":                      "Republic of the Congo",

    # Ivory Coast variants
    "Côte d'Ivoire":                    "Cote d'Ivoire",
    "Cote d'Ivoire":                    "Cote d'Ivoire",
    "Ivory Coast":                      "Cote d'Ivoire",

    # Eswatini (formerly Swaziland)
    "Swaziland":                        "Eswatini",

    # Tanzania variants
    "United Republic of Tanzania":      "Tanzania",

    # Gambia variants
    "The Gambia":                       "Gambia",

    # Sao Tome variants
    "São Tomé and Príncipe":            "Sao Tome and Principe",
    "Sao Tomé and Príncipe":            "Sao Tome and Principe",
}

# Output filenames
OUTPUT_EXCEL_FILENAME    = "mexico_africa_trade.xlsx"
MASTER_LONG_FILENAME     = "mexico_africa_trade_long.csv"
MASTER_CATEGORY_FILENAME = "mexico_africa_trade_by_category.csv"


# ─────────────────────────────────────────────────────────────────────────────
# 2.  FETCH FROM DATA MÉXICO API
# ─────────────────────────────────────────────────────────────────────────────

def _fetch(drilldowns: str, label: str) -> pd.DataFrame:
    """
    Generic helper: hit the Data México API with the given drilldowns.

    Always cuts to Continent=af (Africa).  Returns the raw DataFrame
    exactly as the API sends it.
    """
    params = {
        "cube":       CUBE,
        "drilldowns": drilldowns,
        "measures":   MEASURES,
        "Continent":  CONTINENT_CUT,
    }

    logger.info(f"Fetching {label}...")
    logger.info(f"  endpoint: {DATAMEXICO_URL}")
    logger.info(f"  drilldowns: {drilldowns}")

    response = session.get(DATAMEXICO_URL, params=params, timeout=120)
    response.raise_for_status()

    rows = response.json().get("data", [])
    if not rows:
        raise RuntimeError(
            f"Data México returned no rows for {label}. Check that the cube "
            "and drilldown names still match the live API schema."
        )

    df = pd.DataFrame(rows)
    logger.info(f"  Loaded {len(df):,} rows × {len(df.columns)} columns.")
    return df


def fetch_full() -> pd.DataFrame:
    """Fetch A — full data (no product drilldown, all trade included)."""
    return _fetch(DRILLDOWNS_FULL, "full data (no product breakdown)")


def fetch_categories_merged() -> pd.DataFrame:
    """
    Fetch B — query all three Chapter hierarchies and merge into one DataFrame.

    Each hierarchy captures a different product-depth slice of the data:
      Chapter 2 Digit → HS2-depth records
      Chapter 4 Digit → HS4-depth records
      Chapter         → HS6-depth records

    Because the category labels are the same across hierarchies, the three
    results are concatenated into a single DataFrame with a unified "category"
    column.  Combined coverage is ~96% of total trade.
    """
    frames = []
    for chapter_level, label in CATEGORY_DRILLDOWNS:
        drilldowns = f"Flow,Country,State,Date Year,{chapter_level}"
        raw = _fetch(drilldowns, f"category data — {label} ({chapter_level})")

        # Normalise the chapter column name to "Chapter" so all frames align.
        if chapter_level != "Chapter":
            raw = raw.rename(columns={chapter_level: "Chapter"})
            # Drop the hierarchy-specific ID column if present
            id_col = f"{chapter_level} ID"
            if id_col in raw.columns:
                raw = raw.drop(columns=[id_col])

        frames.append(raw)

    merged = pd.concat(frames, ignore_index=True)
    logger.info(
        f"Merged {len(CATEGORY_DRILLDOWNS)} category fetches: "
        f"{len(merged):,} rows total."
    )
    return merged


# ─────────────────────────────────────────────────────────────────────────────
# 3.  CLEAN AND STANDARDISE
# ─────────────────────────────────────────────────────────────────────────────

def clean_data(df: pd.DataFrame) -> pd.DataFrame:
    """
    Rename columns to short labels and normalise values.

    Data México returns human-readable columns (Flow, Country, State, etc.)
    plus numeric ID columns (Flow ID, Country ID, ...). We keep the names and
    drop the IDs, then rename to lowercase for the internal pipeline.

    Args:
        df: Raw DataFrame from fetch_full() or fetch_by_category().

    Returns:
        DataFrame with columns (category only present in Fetch B):
            year, state, country, flow, [category,] value_usd
    """
    logger.info("Raw column names from Data México:")
    for col in df.columns:
        logger.info(f"  {col}")

    # ── Rename to short internal labels ───────────────────────────────────────
    rename_map = {
        "Date Year":   "year",
        "State":       "state",
        "Country":     "country",
        "Flow":        "flow",
        "Chapter":     "category",
        "Trade Value": "value_usd",
    }
    df = df.rename(columns=rename_map)

    # ── Keep only the columns we need ─────────────────────────────────────────
    # "category" will only exist in the Fetch B DataFrame.
    needed = ["year", "state", "country", "flow", "category", "value_usd"]
    df = df[[c for c in needed if c in df.columns]].copy()

    # ── Fix data types ────────────────────────────────────────────────────────
    df["year"]      = pd.to_numeric(df["year"], errors="coerce").astype("Int64")
    df["value_usd"] = pd.to_numeric(df["value_usd"], errors="coerce")

    # ── Normalise country names ───────────────────────────────────────────────
    # Data México's names are already canonical (we verified them), but we run
    # the alias map defensively in case the cube starts returning a variant.
    df["country"] = df["country"].astype(str).str.strip().replace(COUNTRY_ALIASES)

    # ── Normalise category labels ─────────────────────────────────────────────
    # "Chapter 2 Digit" includes a "Non Clasified" bucket (Data México typo).
    # Rename it to "Unclassified" to match our computed residual label.
    if "category" in df.columns:
        df["category"] = df["category"].replace({"Non Clasified": "Unclassified"})

    # ── Drop rows where year or value are missing ─────────────────────────────
    df = df.dropna(subset=["year", "value_usd"])

    logger.info(f"After cleaning: {len(df):,} rows remain.")
    return df


# ─────────────────────────────────────────────────────────────────────────────
# 4.  FILTER
# ─────────────────────────────────────────────────────────────────────────────

def filter_data(df: pd.DataFrame) -> pd.DataFrame:
    """
    Narrow the dataset to rows we actually need:
      - Year >= START_YEAR (2020+)
      - Drop "year 0" placeholder rows that Data México uses for undated data

    Also prints a diagnostic list of African countries and Mexican states found
    so you can verify PRIORITY_COUNTRIES spellings and spot any missing data.

    Args:
        df: Cleaned DataFrame from clean_data().

    Returns:
        Filtered DataFrame.
    """
    # ── Drop Data México's "year 0" placeholder ───────────────────────────────
    # The cube includes a row with Date Year=0 whose meaning is unclear
    # (possibly aggregated unknowns). Drop it before the year filter so it
    # never contaminates downstream outputs.
    df = df[df["year"] > 0].copy()

    # ── Year filter ───────────────────────────────────────────────────────────
    df = df[df["year"] >= START_YEAR].copy()
    logger.info(f"After year filter (>= {START_YEAR}): {len(df):,} rows.")

    # ── Diagnostic: African countries found ───────────────────────────────────
    found_countries = sorted(df["country"].unique())
    logger.info(f"African countries found in data ({len(found_countries)}):")
    for c in found_countries:
        logger.info(f"  {c}")

    missing_priority = [c for c in PRIORITY_COUNTRIES if c not in found_countries]
    if missing_priority:
        logger.warning(
            f"These priority countries were NOT found in the data — check spelling: "
            f"{missing_priority}"
        )

    # ── Diagnostic: Mexican states found ──────────────────────────────────────
    found_states = sorted(df["state"].unique())
    logger.info(f"Mexican states found in data ({len(found_states)}):")
    for s in found_states:
        logger.info(f"  {s}")

    # ── Diagnostic: years and categories found ────────────────────────────────
    logger.info(f"Years found: {sorted(df['year'].unique().tolist())}")
    if "category" in df.columns:
        logger.info(
            f"Categories found ({df['category'].nunique()}): "
            f"{sorted(df['category'].unique())}"
        )
    logger.info(f"Flow values found: {sorted(df['flow'].unique())}")

    return df


# ─────────────────────────────────────────────────────────────────────────────
# 5.  BUILD THE SEVEN OUTPUTS
# ─────────────────────────────────────────────────────────────────────────────

def build_output_1(df: pd.DataFrame) -> pd.DataFrame:
    """
    Output 1 — Africa continent total.

    Aggregates all African country rows into a single Africa total for each
    State × Year × Flow combination.

    Columns: State | Year | Flow | Value (USD)
    """
    return (
        df
        .groupby(["state", "year", "flow"], as_index=False)["value_usd"]
        .sum()
        .rename(columns={
            "state":     "State",
            "year":      "Year",
            "flow":      "Flow",
            "value_usd": "Value (USD)",
        })
        .sort_values(["State", "Year", "Flow"])
        .reset_index(drop=True)
    )


def build_output_2(df: pd.DataFrame) -> pd.DataFrame:
    """
    Output 2 — All African countries.

    Trade broken down by individual African trading partner.

    Columns: State | Year | Flow | African Country | Value (USD)
    """
    return (
        df
        .groupby(["state", "year", "flow", "country"], as_index=False)["value_usd"]
        .sum()
        .rename(columns={
            "state":     "State",
            "year":      "Year",
            "flow":      "Flow",
            "country":   "African Country",
            "value_usd": "Value (USD)",
        })
        .sort_values(["State", "Year", "Flow", "African Country"])
        .reset_index(drop=True)
    )


def build_output_3(df: pd.DataFrame) -> pd.DataFrame:
    """
    Output 3 — Priority countries only.

    Same shape as Output 2, filtered to PRIORITY_COUNTRIES.

    Columns: State | Year | Flow | African Country | Value (USD)
    """
    priority_df = df[df["country"].isin(PRIORITY_COUNTRIES)].copy()
    return (
        priority_df
        .groupby(["state", "year", "flow", "country"], as_index=False)["value_usd"]
        .sum()
        .rename(columns={
            "state":     "State",
            "year":      "Year",
            "flow":      "Flow",
            "country":   "African Country",
            "value_usd": "Value (USD)",
        })
        .sort_values(["State", "Year", "Flow", "African Country"])
        .reset_index(drop=True)
    )


def build_output_4(df: pd.DataFrame) -> pd.DataFrame:
    """
    Output 4 — All African countries by product category.

    Adds the Data México product category (Chapter) breakdown.

    Columns: State | Year | Flow | African Country | Category | Value (USD)
    """
    return (
        df
        .groupby(
            ["state", "year", "flow", "country", "category"],
            as_index=False,
        )["value_usd"]
        .sum()
        .rename(columns={
            "state":     "State",
            "year":      "Year",
            "flow":      "Flow",
            "country":   "African Country",
            "category":  "Category",
            "value_usd": "Value (USD)",
        })
        .sort_values(["State", "Year", "Flow", "African Country", "Category"])
        .reset_index(drop=True)
    )


def build_output_5(df: pd.DataFrame) -> pd.DataFrame:
    """
    Output 5 — Priority countries by product category.

    Same shape as Output 4, filtered to PRIORITY_COUNTRIES.

    Columns: State | Year | Flow | African Country | Category | Value (USD)
    """
    priority_df = df[df["country"].isin(PRIORITY_COUNTRIES)].copy()
    return (
        priority_df
        .groupby(
            ["state", "year", "flow", "country", "category"],
            as_index=False,
        )["value_usd"]
        .sum()
        .rename(columns={
            "state":     "State",
            "year":      "Year",
            "flow":      "Flow",
            "country":   "African Country",
            "category":  "Category",
            "value_usd": "Value (USD)",
        })
        .sort_values(["State", "Year", "Flow", "African Country", "Category"])
        .reset_index(drop=True)
    )


def build_output_6(df: pd.DataFrame) -> pd.DataFrame:
    """
    Output 6 — African partner count, all countries, split by flow.

    For each State × Year × Flow, counts how many distinct African countries
    had actual trade (value > 0). A country is counted once per state/year/flow.

    Columns: State | Year | Flow | African Partners Count
    """
    return (
        df
        .loc[df["value_usd"] > 0]
        .drop_duplicates(subset=["state", "year", "flow", "country"])
        .groupby(["state", "year", "flow"], as_index=False)["country"]
        .nunique()
        .rename(columns={
            "state":   "State",
            "year":    "Year",
            "flow":    "Flow",
            "country": "African Partners Count",
        })
        .sort_values(["State", "Year", "Flow"])
        .reset_index(drop=True)
    )


def build_output_7(df: pd.DataFrame) -> pd.DataFrame:
    """
    Output 7 — African partner count, priority countries only, split by flow.

    Same as Output 6 but restricted to PRIORITY_COUNTRIES.

    Columns: State | Year | Flow | Priority Partners Count
    """
    priority_df = df[df["country"].isin(PRIORITY_COUNTRIES)].copy()
    return (
        priority_df
        .loc[priority_df["value_usd"] > 0]
        .drop_duplicates(subset=["state", "year", "flow", "country"])
        .groupby(["state", "year", "flow"], as_index=False)["country"]
        .nunique()
        .rename(columns={
            "state":   "State",
            "year":    "Year",
            "flow":    "Flow",
            "country": "Priority Partners Count",
        })
        .sort_values(["State", "Year", "Flow"])
        .reset_index(drop=True)
    )


# ─────────────────────────────────────────────────────────────────────────────
# 6.  WRITE TO CSV + EXCEL
# ─────────────────────────────────────────────────────────────────────────────

def _save_csv(df: pd.DataFrame, filepath, columns: list[str], label: str) -> None:
    """Rename internal column names to output labels and save to CSV."""
    rename = {
        "state": "State", "year": "Year", "flow": "Flow",
        "country": "African Country", "category": "Category",
        "value_usd": "Value (USD)",
    }
    out = df.rename(columns=rename)
    out = out[[rename.get(c, c) for c in columns if rename.get(c, c) in out.columns]]
    out = out.sort_values(list(out.columns)).reset_index(drop=True)
    out.to_csv(filepath, index=False)
    logger.info(f"{label} saved: {filepath} ({len(out):,} rows)")


def write_excel(outputs: dict, filepath) -> None:
    """
    Write all seven output DataFrames to a single Excel workbook, one per sheet.

    Sheet names are kept ≤ 31 chars to satisfy Excel's limit.
    Requires the openpyxl package.
    """
    paths.output.mkdir(parents=True, exist_ok=True)

    logger.info(f"Writing Excel file: {filepath}")
    with pd.ExcelWriter(filepath, engine="openpyxl") as writer:
        for sheet_name, df in outputs.items():
            df.to_excel(writer, sheet_name=sheet_name, index=False)
            logger.info(f"  Sheet '{sheet_name}': {len(df):,} rows")

    logger.info(f"Done. File saved to: {filepath}")


# ─────────────────────────────────────────────────────────────────────────────
# 7.  MAIN
# ─────────────────────────────────────────────────────────────────────────────

def _add_unclassified(df_full: pd.DataFrame, df_cat: pd.DataFrame) -> pd.DataFrame:
    """
    Compute the gap between full trade totals and classified totals, then
    append "Unclassified" rows for the difference.

    For each State × Year × Flow × Country combination, if the full total
    exceeds the classified total, a new row with category="Unclassified" is
    added.  This brings category outputs 4-5 to 100% of the total trade value.
    """
    # Full-data totals per State × Year × Flow × Country
    full_totals = (
        df_full
        .groupby(["state", "year", "flow", "country"], as_index=False)["value_usd"]
        .sum()
        .rename(columns={"value_usd": "full_value"})
    )

    # Classified totals (sum of all three Chapter hierarchy fetches)
    cat_totals = (
        df_cat
        .groupby(["state", "year", "flow", "country"], as_index=False)["value_usd"]
        .sum()
        .rename(columns={"value_usd": "cat_value"})
    )

    # Left-join: every full-data combination, with classified sum where available
    merged = full_totals.merge(cat_totals, on=["state", "year", "flow", "country"], how="left")
    merged["cat_value"] = merged["cat_value"].fillna(0)
    merged["gap"] = merged["full_value"] - merged["cat_value"]

    # Only create Unclassified rows where the gap is meaningful (> $1)
    gaps = merged[merged["gap"] > 1].copy()
    if gaps.empty:
        logger.info("No unclassified gap — all trade is covered by categories.")
        return df_cat

    unclassified = gaps[["state", "year", "flow", "country"]].copy()
    unclassified["category"] = "Unclassified"
    unclassified["value_usd"] = gaps["gap"].values

    combined = pd.concat([df_cat, unclassified], ignore_index=True)

    gap_total = gaps["gap"].sum()
    full_total = full_totals["full_value"].sum()
    logger.info(
        f"Added {len(gaps):,} 'Unclassified' rows totalling ${gap_total/1e6:,.1f}M "
        f"({gap_total/full_total*100:.1f}% of full data)."
    )

    return combined


def main() -> None:
    """
    End-to-end pipeline:
      1a. Fetch A — full data (no product breakdown, all trade included)
      1b. Fetch B — category data via three Chapter hierarchy queries, merged
      2.  Clean and filter both DataFrames
      3.  Compute "Unclassified" residuals so category totals match full totals
      4.  Save master tables to raw_data/
      5.  Build the seven output tables
      6.  Write individual CSVs + one combined Excel workbook

    Four API calls are made:
      - 1 × full data (no product drilldown) — all trade, ~100%
      - 3 × category data (Chapter 2 Digit, Chapter 4 Digit, Chapter) — each
        captures a different product-depth slice; merged they cover ~96% of trade.
    The remaining ~4% is added as "Unclassified" rows so outputs 4-5 have
    complete totals matching outputs 1-3.
    """
    # Step 1a — Fetch full data (no product breakdown)
    raw_full = fetch_full()
    clean_full = clean_data(raw_full)
    df_full = filter_data(clean_full)

    if df_full.empty:
        logger.error(
            "No rows remain after filtering. Check PRIORITY_COUNTRIES spellings "
            "against the country names printed in the log above, and verify "
            f"START_YEAR={START_YEAR} is not past the latest available year."
        )
        return

    # Step 1b — Fetch and merge the three category hierarchy queries
    raw_cat = fetch_categories_merged()
    clean_cat = clean_data(raw_cat)
    df_cat = filter_data(clean_cat)

    # Log raw category coverage before adding Unclassified
    full_total = df_full["value_usd"].sum()
    cat_total  = df_cat["value_usd"].sum()
    coverage   = cat_total / full_total * 100 if full_total else 0
    logger.info(
        f"Category coverage (3-hierarchy merge): ${cat_total/1e6:,.0f}M of "
        f"${full_total/1e6:,.0f}M ({coverage:.1f}%)."
    )

    # Step 2 — Fill the gap with "Unclassified" rows
    df_cat = _add_unclassified(df_full, df_cat)

    # Verify totals now match
    cat_total_final = df_cat["value_usd"].sum()
    logger.info(
        f"Category total after Unclassified: ${cat_total_final/1e6:,.0f}M "
        f"(full data: ${full_total/1e6:,.0f}M, "
        f"match: {abs(cat_total_final - full_total) < 1})"
    )

    # Step 3 — Save master long tables
    paths.raw_data.mkdir(parents=True, exist_ok=True)
    _save_csv(
        df_full, paths.raw_data / MASTER_LONG_FILENAME,
        ["state", "year", "flow", "country", "value_usd"],
        "Master long table (full data)",
    )
    _save_csv(
        df_cat, paths.raw_data / MASTER_CATEGORY_FILENAME,
        ["state", "year", "flow", "country", "category", "value_usd"],
        "Master category table (3-hierarchy merge + Unclassified)",
    )

    # Step 4 — Build outputs
    # Outputs 1-3 and 6-7 use df_full (complete trade values)
    # Outputs 4-5 use df_cat (merged categories + Unclassified = 100%)
    outputs = {
        "1 - Africa Total":             build_output_1(df_full),
        "2 - All Countries":            build_output_2(df_full),
        "3 - Priority Countries":       build_output_3(df_full),
        "4 - All by Category":          build_output_4(df_cat),
        "5 - Priority by Category":     build_output_5(df_cat),
        "6 - Partner Count All":        build_output_6(df_full),
        "7 - Partner Count Priority":   build_output_7(df_full),
    }

    for name, odf in outputs.items():
        logger.info(f"Output '{name}': {len(odf):,} rows")

    # Step 5a — Write individual CSV files
    paths.output.mkdir(parents=True, exist_ok=True)
    csv_names = {
        "1 - Africa Total":             "01_africa_total.csv",
        "2 - All Countries":            "02_all_countries.csv",
        "3 - Priority Countries":       "03_priority_countries.csv",
        "4 - All by Category":          "04_all_by_category.csv",
        "5 - Priority by Category":     "05_priority_by_category.csv",
        "6 - Partner Count All":        "06_partner_count_all.csv",
        "7 - Partner Count Priority":   "07_partner_count_priority.csv",
    }
    for sheet_name, filename in csv_names.items():
        csv_path = paths.output / filename
        outputs[sheet_name].to_csv(csv_path, index=False)
        logger.info(f"  CSV saved: {filename}")

    # Step 5b — Write all sheets into one Excel workbook
    output_path = paths.output / OUTPUT_EXCEL_FILENAME
    write_excel(outputs, output_path)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(
        description="Fetch Data México Africa trade and export CSV + Excel outputs."
    )
    parser.add_argument(
        "--start-year",
        type=int,
        default=START_YEAR,
        help=f"First year to include (default: {START_YEAR})",
    )
    args = parser.parse_args()

    START_YEAR = args.start_year

    try:
        main()
    finally:
        session.close()
        logger.info("Session closed.")
