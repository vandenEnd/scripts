"""Scatter charts and binary-outcome panel regressions for GDP growth surprises.

MODELS ESTIMATED (only these two model families):
  LPM: Linear probability model J=1(realized GDP growth - forecast > 0),
       estimated by least squares with country and year fixed effects.
  CRE: Mundlak correlated random-effects probit for the same binary outcome,
       with a country random intercept, year fixed effects, and within-country
       deviations and country means of time-varying regressors.

For each focal explanatory variable, both models use three specifications:
  (1)/(4) Standardized previous-year X.
  (2)/(5) X plus its interaction with the outcome-year shock dummy.
  (3)/(6) Standardized above-median magnitude (X when above its median,
          otherwise zero) plus its interaction with the shock dummy.
All use country-clustered standard errors and the enabled controls below.
By default, (2)/(3)/(5)/(6) also interact every enabled economic control
and forecast-type indicator with the outcome-year shock dummy. Their
main effects remain included. The standalone shock dummy is absorbed by
year fixed effects; (1)/(4) retain the original non-interacted controls.
In CRE, economic-control products enter as within deviations and
country means of the products; forecast-type products enter directly.
The workbook also retains descriptive scatter charts, correlations, and
country-clustered binary share comparisons; these are not additional
panel model specifications.

FOCAL EXPOSURES: ICT investment / GDP uses ai_data.xlsx ict_inv!J
(ict_share_gdp), and selected HS exports / GDP uses hs_export!M
(share_gdp, renamed hs_export_share_gdp internally). All descriptive
analyses and all six model specifications use these existing ratios
directly, lagged one year as before. No extra GDP division, percentage
conversion, or fallback to the old non-GDP ratios is applied. Missing
or non-finite GDP ratios are excluded. The denominator in the updated
data collector is the annual sum of quarterly real GDP from sheet gdp.

2026 EXTENSION: the outcome year 2026 is required in full-sample and
since-2020 analyses and in all six model specifications. Its realization
is the provisional Jan-Sep year-on-year GDP growth from the updated EC
forecast collector. Shock years are defined by target year (including
2026), not forecast vintage. Shock-only descriptive charts retain their
current-year Spring/Autumn forecast samples; regressions use both horizons.
Focal explanatory variables still use t-1. The extended-support control
is (D3PAY + D92PAY + D99PAY) in year t divided by nominal GDP in year
t-1, calculated from columns C and D of the extended-support sheet.
If the 2026 control is missing, carry forward the revised 2025 control:
2025 support divided by 2024 nominal GDP. An available 2026 control
(2026 support / 2025 nominal GDP) takes precedence. Both numerator
and GDP source years are recorded in the regression audit. Other
missing inputs are not imputed. Coverage checks prevent silent omission
of the entire required year.
"""

from pathlib import Path

import pandas as pd
import numpy as np
import openpyxl
from openpyxl.chart import ScatterChart, BarChart, LineChart, Series, Reference
from openpyxl.chart.marker import Marker
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.styles import Font, Alignment, PatternFill


# ----------------------------------------------------------------------
# USER OPTION: Data folder / file paths
# ----------------------------------------------------------------------
# By default, read the input workbooks from the folder containing this
# script, regardless of VS Code's / PowerShell's current working directory.
# If your workbooks reside elsewhere, set DATA_DIR to that folder, e.g.:
# DATA_DIR = Path(r"C:\Users\endbu\Downloads")
DATA_DIR = Path(__file__).resolve().parent
FORECAST_FILE = DATA_DIR / "ec_forecast_vs_realized.xlsx"
AI_DATA_FILE = DATA_DIR / "ai_data.xlsx"
OUTPUT_FILE = DATA_DIR / "ict_growth_surprise_scatter.xlsx"


# ----------------------------------------------------------------------
# USER OPTION: Country panel
# ----------------------------------------------------------------------
# Edit this list to change the countries used throughout the script.
# Use uppercase ISO-2 country codes. The selection is applied to the
# forecast data and every country-level ai_data.xlsx source before any
# merges, charts, bivariate tests, or regressions are constructed.
PANEL_COUNTRIES = [
    "AT", "BE", "CY", "DE", "EE", "ES", "FI", "FR", "GR", "HR",
    "IE", "IT", "LT", "LU", "LV", "MT", "NL", "PT", "SI", "SK",
]


# ----------------------------------------------------------------------
# USER OPTION: Shock years
# ----------------------------------------------------------------------
# Edit this one line to change the years used for the shock-year charts,
# bivariate comparisons, and interaction terms in all regressions.
SHOCK_YEARS = [2020, 2022, 2025, 2026]

# Required year in the full-sample, since-2020, shock-year and regression
# samples (the through-2019 subsample is intentionally unchanged).
REQUIRED_ANALYSIS_YEAR = 2026
# Only a missing extended-support control in this outcome year may use
# the prior year's entire revised control (support(t-1)/GDP(t-2)).
EXTENDED_SUPPORT_FALLBACK_YEAR = 2026


# ----------------------------------------------------------------------
# USER OPTIONS: Regression controls
# ----------------------------------------------------------------------
# False: omit extended government support (default retains the prior controls).
# True: use column C (D3PAY + D92PAY + D99PAY) in outcome year t
#       divided by column D (nominal GDP) in year t-1, from support_ext
#       (or support ext) in ai_data.xlsx. Both are in million euros.
#       Do NOT use column E, which has contemporaneous GDP as denominator.
#       If the 2026 control is missing, carry forward the revised 2025
#       control, i.e. 2025 support / 2024 GDP. Use 2026 support / 2025 GDP
#       whenever available. Standardize in each LPM/CRE estimation sample.
INCLUDE_EXTENDED_SUPPORT_CONTROL = True

# False: omit the State Aid control.
# True: add standardized [State aid expenditure in year t / nominal GDP
#       in year t-1] to every LPM and CRE-probit regression.
INCLUDE_STATE_AID_CONTROL = False
# False: omit trade openness. True: add previous-year trade openness
# (t-1 for an outcome in year t) to every LPM and CRE-probit regression.
INCLUDE_TRADE_OPENNESS_CONTROL = True

# False: omit forecast-type fixed effects.
# True: add a saturated four-category forecast-type control to every LPM
# and CRE-probit regression. It is represented by the three terms
# Autumn, horizon t+1, and Autumn x horizon t+1; Spring forecasts for year t
# are the omitted reference category. These terms control for systematic
# differences between Spring/Autumn forecasts and between t/t+1 horizons,
# without allowing the focal ICT/AI coefficient itself to vary by type.
INCLUDE_FORECAST_TYPE_FIXED_EFFECTS = True

# True: in models (2), (3), (5), (6), add shock dummy x each enabled
# economic control and shock dummy x each enabled forecast-type term,
# in addition to their main effects. False: interact only the focal X.
# Models (1), (4) are unaffected. Year FE absorb the standalone shock dummy.
INTERACT_CONTROLS_WITH_SHOCK = True

EXTENDED_SUPPORT_CONTROL_RAW = "extended_support_share"
EXTENDED_SUPPORT_CONTROL_STD = "extended_support_share_std"
STATE_AID_CONTROL_RAW = "state_aid_over_lagged_gdp"
STATE_AID_CONTROL_STD = "state_aid_over_lagged_gdp_std"
TRADE_OPENNESS_CONTROL_RAW = "trade_openness"
TRADE_OPENNESS_CONTROL_STD = "trade_openness_std"
FORECAST_TYPE_CONTROL_COLS = (
    ["autumn", "horizon_t1", "autumn_x_horizon_t1"]
    if INCLUDE_FORECAST_TYPE_FIXED_EFFECTS else []
)


def checked_sheet_name(name, context=""):
    """
    Return `name` unchanged, but FAIL LOUDLY if it exceeds Excel's
    31-character sheet-name limit.

    openpyxl SILENTLY TRUNCATES an over-long sheet name -- it only
    emits a UserWarning that is trivial to miss in a long run, and the
    workbook then contains a sheet whose real name is one or more
    characters shorter than the name this code thinks it created. Any
    later lookup or cross-reference by that name then fails, or worse,
    two distinct names collapse onto the same truncated name and one
    sheet silently overwrites the other. Raising here turns that
    silent corruption into an immediate, explicit error naming the
    offending key, so renaming a variable key can never quietly break
    sheet naming.
    """
    if len(name) > 31:
        raise SystemExit(
            f"\nSheet name '{name}' is {len(name)} characters, over Excel's "
            f"31-character limit, and would be SILENTLY TRUNCATED by "
            f"openpyxl{(' (' + context + ')') if context else ''}. Shorten "
            f"the key used to build it."
        )
    return name


def restrict_to_country_panel(df, source_name):
    """Keep only PANEL_COUNTRIES and report unavailable requested codes."""
    if "country" not in df.columns:
        raise ValueError(
            f"{source_name}: expected a 'country' column for panel filtering; "
            f"actual columns are {list(df.columns)}")

    filtered = df[df["country"].isin(PANEL_COUNTRIES)].copy()
    available = set(filtered["country"].dropna().astype(str).unique())
    missing = [country for country in PANEL_COUNTRIES if country not in available]
    if missing:
        print(f"  [!] {source_name}: no observations for requested "
              f"country code(s) {missing}.")
    if filtered.empty:
        raise ValueError(
            f"{source_name}: none of PANEL_COUNTRIES={PANEL_COUNTRIES} "
            "is present in this source.")
    return filtered


if not PANEL_COUNTRIES:
    raise ValueError("PANEL_COUNTRIES must contain at least one ISO-2 country code.")
if len(PANEL_COUNTRIES) != len(set(PANEL_COUNTRIES)):
    raise ValueError(f"PANEL_COUNTRIES contains duplicates: {PANEL_COUNTRIES}")
invalid_panel_codes = [
    country for country in PANEL_COUNTRIES
    if not isinstance(country, str) or len(country) != 2 or country != country.upper()
]
if invalid_panel_codes:
    raise ValueError(
        "PANEL_COUNTRIES must use unique uppercase ISO-2 codes; invalid "
        f"entries: {invalid_panel_codes}")

if not SHOCK_YEARS:
    raise ValueError("SHOCK_YEARS must contain at least one year.")
if len(SHOCK_YEARS) != len(set(SHOCK_YEARS)):
    raise ValueError(f"SHOCK_YEARS contains duplicates: {SHOCK_YEARS}")
invalid_shock_years = [
    year for year in SHOCK_YEARS
    if not isinstance(year, int) or isinstance(year, bool)
]
if invalid_shock_years:
    raise ValueError(
        "SHOCK_YEARS must contain unique integer years; invalid "
        f"entries: {invalid_shock_years}")
SHOCK_YEARS_LABEL = "/".join(str(year) for year in SHOCK_YEARS)
SHOCK_YEARS_LIST_TEXT = ", ".join(str(year) for year in SHOCK_YEARS)


# --- Load source data ---
# Check both input paths before doing any data processing. Do not silently
# search other folders or substitute an older workbook with the same name.
missing_workbooks = [p for p in (FORECAST_FILE, AI_DATA_FILE) if not p.is_file()]
if missing_workbooks:
    missing_text = "\n".join(f"  - {p}" for p in missing_workbooks)
    raise SystemExit(
        f"Input workbook(s) not found:\n{missing_text}\n\n"
        "Place both workbooks in the folder containing this script, or edit "
        "DATA_DIR at the top to point to their actual folder."
    )
print(f"Data folder: {DATA_DIR}")
print(f"Forecast workbook: {FORECAST_FILE}")
print(f"AI data workbook: {AI_DATA_FILE}")
forecast = restrict_to_country_panel(
    pd.read_excel(FORECAST_FILE),
    "ec_forecast_vs_realized.xlsx",
)

# Check the refreshed forecast workbook contains valid 2026 realizations,
# rather than merely older forecasts targeting 2026 with blank outcomes.
required_cols = {"country", "vintage", "vintage_round", "target_year", "horizon",
                 "forecast_growth_annual_pct", "realized_growth_annual_pct"}
missing_cols = required_cols - set(forecast.columns)
if missing_cols:
    raise ValueError(f"{FORECAST_FILE}: missing columns {sorted(missing_cols)}.")
years = pd.to_numeric(forecast["target_year"], errors="coerce")
if years.isna().any() or (years % 1 != 0).any():
    raise ValueError(f"{FORECAST_FILE}: invalid target_year values.")
forecast["target_year"] = years.astype(int)
forecast["horizon"] = pd.to_numeric(forecast["horizon"], errors="coerce")
if not forecast["horizon"].isin([0, 1]).all():
    raise ValueError(f"{FORECAST_FILE}: horizon must be 0 or 1.")
forecast["vintage_round"] = forecast["vintage_round"].astype("string").str.strip().str.title()
# Missing/nonfinite realizations cannot define growth surprises; exclude
# them before descriptive median splits as well as regression estimation.
for col in ("forecast_growth_annual_pct", "realized_growth_annual_pct"):
    forecast[col] = pd.to_numeric(forecast[col], errors="coerce")
valid = (np.isfinite(forecast["forecast_growth_annual_pct"])
         & np.isfinite(forecast["realized_growth_annual_pct"]))
if not valid.all():
    print(f"  [!] Excluded {int((~valid).sum())} forecast rows without a valid realization/forecast.")
forecast = forecast.loc[valid].copy()
forecast["shock_year_dummy"] = forecast["target_year"].isin(SHOCK_YEARS).astype(float)
required_forecasts = forecast[forecast["target_year"] == REQUIRED_ANALYSIS_YEAR]
current_year = required_forecasts[
    (required_forecasts["horizon"] == 0)
    & required_forecasts["vintage_round"].isin(["Spring", "Autumn"])]
if required_forecasts.empty or current_year.empty:
    raise ValueError(
        f"{FORECAST_FILE}: no valid current-year Spring/Autumn forecast "
        f"and realization for {REQUIRED_ANALYSIS_YEAR}. "
        "Run the updated EC forecast collector first.")
print(f"{REQUIRED_ANALYSIS_YEAR} forecast coverage: {len(required_forecasts)} rows, "
      f"{required_forecasts['country'].nunique()} countries; "
      f"{len(current_year)} current-year forecasts.")
missing_countries = sorted(set(PANEL_COUNTRIES) - set(required_forecasts["country"]))
if missing_countries:
    print(f"  [!] {REQUIRED_ANALYSIS_YEAR} forecast/realization missing for {missing_countries}.")

# A four-category forecast-type fixed effect is equivalent to the three
# regressors below, with Spring/t as the omitted reference category:
#   Autumn + horizon(t+1) + Autumn x horizon(t+1).
# Construct the terms once on the forecast panel so every subsequent merge and
# every regression specification uses exactly the same definitions.
if INCLUDE_FORECAST_TYPE_FIXED_EFFECTS:
    required_forecast_type_cols = {"vintage_round", "horizon"}
    missing_forecast_type_cols = sorted(
        required_forecast_type_cols.difference(forecast.columns))
    if missing_forecast_type_cols:
        raise ValueError(
            "Forecast-type fixed effects require column(s) "
            f"{missing_forecast_type_cols} in ec_forecast_vs_realized.xlsx."
        )

    round_normalized = forecast["vintage_round"].astype("string").str.strip().str.lower()
    invalid_rounds = sorted(
        round_normalized.dropna()[~round_normalized.dropna().isin(["spring", "autumn"])]
        .unique().tolist()
    )
    if round_normalized.isna().any() or invalid_rounds:
        raise ValueError(
            "Forecast-type fixed effects require non-missing vintage_round values "
            "equal to Spring or Autumn; invalid values: "
            f"{invalid_rounds}."
        )

    horizon_numeric = pd.to_numeric(forecast["horizon"], errors="coerce")
    invalid_horizons = sorted(
        horizon_numeric.dropna()[~horizon_numeric.dropna().isin([0, 1])]
        .unique().tolist()
    )
    if horizon_numeric.isna().any() or invalid_horizons:
        raise ValueError(
            "Forecast-type fixed effects require non-missing horizon values 0 (t) "
            f"or 1 (t+1); invalid values: {invalid_horizons}."
        )

    forecast["autumn"] = (round_normalized == "autumn").astype(float)
    forecast["horizon_t1"] = (horizon_numeric == 1).astype(float)
    forecast["autumn_x_horizon_t1"] = (
        forecast["autumn"] * forecast["horizon_t1"])

def load_gdp_ratio(workbook_path, sheet_name, column_letter, source_header, analysis_col):
    """Read the exact GDP-ratio column, never the older non-GDP share."""
    source = f"{workbook_path}: {sheet_name}!{column_letter}"
    expected_columns = ["country", "year", source_header]
    try:
        raw = pd.read_excel(
            workbook_path, sheet_name=sheet_name, usecols=f"A:B,{column_letter}")
    except ValueError as exc:
        raise ValueError(
            f"{source}: required GDP ratio '{source_header}' is missing or "
            "cannot be read. Run the updated data collection script to "
            "regenerate ai_data.xlsx before running this analysis."
        ) from exc
    if list(raw.columns) != expected_columns:
        raise ValueError(
            f"{source}: expected headers {expected_columns}, got "
            f"{list(raw.columns)}. Run the updated data collection script; "
            "the old non-GDP share will not be substituted.")
    raw = restrict_to_country_panel(raw, source)
    year = pd.to_numeric(raw["year"], errors="coerce")
    if year.isna().any() or (year % 1 != 0).any():
        raise ValueError(f"{source}: invalid country-year observations.")
    raw["year"] = year.astype(int)
    if raw.duplicated(["country", "year"]).any():
        raise ValueError(f"{source}: duplicate country-year observations.")
    ratio = pd.to_numeric(raw[source_header], errors="coerce")
    valid = np.isfinite(ratio)
    # The collector leaves incomplete GDP years blank. Exclude these rows
    # consistently from scatter charts, correlations, median splits,
    # shock-year comparisons and every regression, rather than treating
    # a missing GDP ratio as zero or borrowing another year's value.
    if not valid.any():
        raise ValueError(
            f"{source}: no numeric GDP ratios were found. Regenerate the "
            "workbook or recalculate/save the Excel formulas first.")
    raw[source_header] = ratio
    raw = raw.loc[valid].copy()
    print(f"GDP-ratio source: {sheet_name}!{column_letter} ({source_header}); "
          f"{len(raw)} valid country-year ratios, "
          f"{int((~valid).sum())} missing/non-finite rows excluded.")
    return raw.rename(columns={"year": "target_year", source_header: analysis_col})


ict = load_gdp_ratio(AI_DATA_FILE, "ict_inv", "J", "ict_share_gdp", "ict_share_gdp")
hs_export = load_gdp_ratio(AI_DATA_FILE, "hs_export", "M", "share_gdp", "hs_export_share_gdp")

ai_inv = pd.read_excel(AI_DATA_FILE, sheet_name="ai_inv")[["country", "year", "share"]]
ai_inv = restrict_to_country_panel(ai_inv, "ai_data.xlsx: ai_inv")
ai_inv = ai_inv.rename(columns={"year": "target_year", "share": "ai_inv_share"})

def load_extended_support_control(workbook_path):
    """Build support(t)/nominal GDP(t-1) from columns C and D.

    Both source series are expressed in million EUR. The 2026-only fallback
    copies the entire revised 2025 control (2025 support / 2024 GDP), not
    the old contemporaneous-GDP ratio in column E. Audit both source years.
    """
    with pd.ExcelFile(workbook_path) as book:
        sheet = next((name for name in ("support_ext", "support ext")
                      if name in book.sheet_names), None)
        if sheet is None:
            raise ValueError(
                f"{workbook_path}: extended support is enabled, but neither "
                "'support_ext' nor 'support ext' exists. Disable the option "
                "or run the updated data collector first.")
        raw = pd.read_excel(book, sheet_name=sheet, usecols="A:D")
    if list(raw.columns[:2]) != ["country", "year"] or raw.shape[1] != 4:
        raise ValueError(
            f"{workbook_path}: {sheet} must contain country in A, year in B, "
            "extended support expenditure (million EUR) in C and nominal "
            "GDP (million EUR) in D.")
    raw.columns = ["country", "year", "extended_support_m_eur",
                   "extended_support_gdp_m_eur"]
    raw = restrict_to_country_panel(raw, f"{workbook_path}: {sheet}")
    year = pd.to_numeric(raw["year"], errors="coerce")
    if year.isna().any() or (year % 1 != 0).any():
        raise ValueError(f"{workbook_path}: {sheet} contains invalid years.")
    raw["year"] = year.astype(int)
    if raw.duplicated(["country", "year"]).any():
        raise ValueError(f"{workbook_path}: {sheet} contains duplicate country-year rows.")
    support = pd.to_numeric(raw["extended_support_m_eur"], errors="coerce")
    raw["extended_support_m_eur"] = support.where(np.isfinite(support))
    gdp = pd.to_numeric(raw["extended_support_gdp_m_eur"], errors="coerce")
    raw["extended_support_gdp_m_eur"] = gdp.where(np.isfinite(gdp) & (gdp > 0))

    # Join to the actual preceding calendar year, not just the preceding
    # row (which could refer to a different year if observations are missing).
    support_t = raw[["country", "year", "extended_support_m_eur"]].rename(
        columns={"year": "target_year"})
    support_t["extended_support_source_year"] = support_t["target_year"]
    gdp_lag = raw[["country", "year", "extended_support_gdp_m_eur"]].rename(
        columns={"year": "extended_support_gdp_source_year",
                 "extended_support_gdp_m_eur": "extended_support_gdp_m_eur_lag1"})
    gdp_lag["target_year"] = gdp_lag["extended_support_gdp_source_year"] + 1
    control = support_t.merge(gdp_lag, on=["country", "target_year"], how="left",
                              validate="one_to_one")
    ratio = control["extended_support_m_eur"] / control["extended_support_gdp_m_eur_lag1"]
    control[EXTENDED_SUPPORT_CONTROL_RAW] = ratio.where(np.isfinite(ratio))
    if not control[EXTENDED_SUPPORT_CONTROL_RAW].notna().any():
        raise ValueError(
            f"{workbook_path}: {sheet} columns C and D contain no usable "
            "support(t)/GDP(t-1) ratios. Check the nominal GDP data.")

    # Use the actual 2026 numerator / 2025 GDP whenever the control exists.
    # Otherwise carry forward the revised 2025 control in its entirety,
    # including the true 2025 expenditure and 2024 GDP source-year fields.
    fallback_year = EXTENDED_SUPPORT_FALLBACK_YEAR
    has_current = set(control.loc[
        (control["target_year"] == fallback_year)
        & control[EXTENDED_SUPPORT_CONTROL_RAW].notna(), "country"])
    fallback = control.loc[
        (control["target_year"] == fallback_year - 1)
        & control[EXTENDED_SUPPORT_CONTROL_RAW].notna()
        & ~control["country"].isin(has_current)].copy()
    if not fallback.empty:
        fallback["target_year"] = fallback_year
        fallback_countries = set(fallback["country"])
        control = control.loc[~((control["target_year"] == fallback_year)
                                & control["country"].isin(fallback_countries))].copy()
        control = pd.concat([control, fallback], ignore_index=True)
        print(f"  [!] Missing {fallback_year} extended support controls: using "
              f"{fallback_year - 1} support / {fallback_year - 2} nominal GDP "
              f"for {sorted(fallback_countries)}.")
    control = control.sort_values(["country", "target_year"]).reset_index(drop=True)
    print(f"Extended support source: {sheet}!C,D; support(t)/nominal GDP(t-1); "
          f"{control[EXTENDED_SUPPORT_CONTROL_RAW].notna().sum()} non-missing ratios "
          f"(including {len(fallback)} explicitly carried-forward controls).")
    return control

extended_support_control = (
    load_extended_support_control(AI_DATA_FILE)
    if INCLUDE_EXTENDED_SUPPORT_CONTROL else None
)


# Build the optional control only when requested. Column C of sheet "support"
# supplies State aid expenditure at t; column D supplies nominal GDP, shifted
# one year forward so outcome/control year t uses GDP from t-1. This removes
# the contemporaneous-GDP denominator effect without lagging the aid numerator.
if INCLUDE_STATE_AID_CONTROL:
    support_raw = pd.read_excel(AI_DATA_FILE, sheet_name="support")[[
        "country", "year", "state_aid_m_eur", "gdp_m_eur"
    ]]
    support_raw = restrict_to_country_panel(
        support_raw, "ai_data.xlsx: support")
    aid_t = support_raw[["country", "year", "state_aid_m_eur"]].rename(
        columns={"year": "target_year"})
    aid_t["state_aid_source_year"] = aid_t["target_year"]
    gdp_lag = support_raw[["country", "year", "gdp_m_eur"]].copy()
    gdp_lag["gdp_source_year"] = gdp_lag["year"]
    gdp_lag["target_year"] = gdp_lag["year"] + 1
    gdp_lag = gdp_lag.drop(columns="year").rename(
        columns={"gdp_m_eur": "gdp_m_eur_lag1"})
    support_control = aid_t.merge(
        gdp_lag, on=["country", "target_year"], how="left",
        validate="one_to_one")
    support_control[STATE_AID_CONTROL_RAW] = (
        support_control["state_aid_m_eur"]
        / support_control["gdp_m_eur_lag1"])
    support_control = support_control.drop_duplicates(
        ["country", "target_year"], keep="first")
else:
    support_control = None

if INCLUDE_TRADE_OPENNESS_CONTROL:
    trade_openness_control = pd.read_excel(
        AI_DATA_FILE, sheet_name="trade_openness"
    )[["country", "year", TRADE_OPENNESS_CONTROL_RAW]]
    trade_openness_control = restrict_to_country_panel(
        trade_openness_control, "ai_data.xlsx: trade_openness")
    trade_openness_control = trade_openness_control.rename(
        columns={"year": "trade_openness_source_year"})
    trade_openness_control["target_year"] = (
        trade_openness_control["trade_openness_source_year"] + 1)
    trade_openness_control = trade_openness_control.drop_duplicates(
        ["country", "target_year"], keep="first")
else:
    trade_openness_control = None

# National-vs-semiconductor index correlation: rolling 8-QUARTER
# correlation between each country's national index log-return and the
# global semiconductor index (^SOX) log-return, THEN annualized by
# averaging the (up to 4) quarterly rolling-correlation values that
# fall within each calendar year -- mathematically verified separately
# (rolling-window correlation matched a manual same-window
# calculation exactly; the annual average matched a manual mean of
# that year's quarterly values exactly).
index_nat = pd.read_excel(AI_DATA_FILE, sheet_name="index_nat")[["country", "quarter", "log_ret"]]
index_nat = restrict_to_country_panel(index_nat, "ai_data.xlsx: index_nat")
index_sox = pd.read_excel(AI_DATA_FILE, sheet_name="index_sox")[["quarter", "log_ret"]]
index_sox = index_sox.rename(columns={"log_ret": "sox_log_ret"})
idx_merged = index_nat.merge(index_sox, on="quarter", how="inner")
idx_merged["quarter"] = pd.PeriodIndex(idx_merged["quarter"], freq="Q")
idx_merged = idx_merged.sort_values(["country", "quarter"])
idx_merged["roll_corr_8q"] = idx_merged.groupby("country").apply(
    lambda g: g["log_ret"].rolling(8).corr(g["sox_log_ret"])
).reset_index(level=0, drop=True)
idx_merged["target_year"] = idx_merged["quarter"].dt.year
stock_corr_annual = (idx_merged.dropna(subset=["roll_corr_8q"])
                      .groupby(["country", "target_year"])["roll_corr_8q"]
                      .mean().reset_index()
                      .rename(columns={"roll_corr_8q": "stock_semis_corr_annual"}))

def align_previous_year_explanatory(df):
    """Re-index explanatory year s to outcome year t=s+1.

    After this transformation, merging on (country, target_year) makes every
    outcome in year t use that country's observed explanatory value in t-1.
    The source year is retained for transparent workbook diagnostics.
    """
    lagged = df.copy()
    lagged["explanatory_source_year"] = lagged["target_year"]
    lagged["target_year"] = lagged["target_year"] + 1
    return lagged


ict_lagged = align_previous_year_explanatory(ict)
hs_export_lagged = align_previous_year_explanatory(hs_export)
stock_corr_annual_lagged = align_previous_year_explanatory(stock_corr_annual)
ai_inv_lagged = align_previous_year_explanatory(ai_inv)

merged_ict = forecast.merge(ict_lagged, on=["country", "target_year"], how="inner")
merged_hs = forecast.merge(hs_export_lagged, on=["country", "target_year"], how="inner")
merged_corr = forecast.merge(
    stock_corr_annual_lagged, on=["country", "target_year"], how="inner"
)
merged_ai_inv = forecast.merge(ai_inv_lagged, on=["country", "target_year"], how="inner")


def add_regression_controls(df):
    """Attach the optional controls without changing the focal X variables."""
    controlled = df
    if INCLUDE_EXTENDED_SUPPORT_CONTROL:
        controlled = controlled.merge(
            extended_support_control,
            on=["country", "target_year"],
            how="left", validate="many_to_one",
        )
    if INCLUDE_STATE_AID_CONTROL:
        controlled = controlled.merge(
            support_control,
            on=["country", "target_year"],
            how="left",
            validate="many_to_one",
        )
    if INCLUDE_TRADE_OPENNESS_CONTROL:
        controlled = controlled.merge(
            trade_openness_control,
            on=["country", "target_year"],
            how="left",
            validate="many_to_one",
        )
    return controlled


merged_ict = add_regression_controls(merged_ict)
merged_hs = add_regression_controls(merged_hs)
merged_corr = add_regression_controls(merged_corr)
merged_ai_inv = add_regression_controls(merged_ai_inv)

def check_required_year_coverage(merged, focal_col, label):
    """Report latest-year descriptive and complete-case model coverage."""
    control_cols = []
    if INCLUDE_EXTENDED_SUPPORT_CONTROL:
        control_cols.append(EXTENDED_SUPPORT_CONTROL_RAW)
    if INCLUDE_STATE_AID_CONTROL:
        control_cols.append(STATE_AID_CONTROL_RAW)
    if INCLUDE_TRADE_OPENNESS_CONTROL:
        control_cols.append(TRADE_OPENNESS_CONTROL_RAW)
    for col in [focal_col] + control_cols:
        numeric = pd.to_numeric(merged[col], errors="coerce")
        merged[col] = numeric.where(np.isfinite(numeric))
    year_rows = merged[merged["target_year"] == REQUIRED_ANALYSIS_YEAR]
    descriptive = year_rows.dropna(subset=[focal_col])
    if descriptive.empty:
        raise ValueError(
            f"{label}: no usable {REQUIRED_ANALYSIS_YEAR} observations. "
            f"Check {REQUIRED_ANALYSIS_YEAR - 1} focal data in {AI_DATA_FILE.name}.")
    current_year = descriptive[
        (descriptive["horizon"] == 0)
        & descriptive["vintage_round"].isin(["Spring", "Autumn"])]
    if REQUIRED_ANALYSIS_YEAR in SHOCK_YEARS and current_year.empty:
        raise ValueError(
            f"{label}: no usable current-year shock observations for "
            f"{REQUIRED_ANALYSIS_YEAR}; check both input workbooks.")
    regression = descriptive.dropna(subset=control_cols)
    if regression.empty:
        missing = {c: int(descriptive[c].isna().sum()) for c in control_cols}
        raise ValueError(
            f"{label}: no complete-case {REQUIRED_ANALYSIS_YEAR} regression rows "
            f"with the enabled controls. Missing counts: {missing}. "
            "Refresh ai_data.xlsx or review the user control options; "
            "no additional missing controls are imputed.")
    missing_countries = sorted(set(PANEL_COUNTRIES) - set(regression["country"]))
    print(f"  [coverage {REQUIRED_ANALYSIS_YEAR}] {label}: "
          f"{len(descriptive)} descriptive rows ({descriptive['country'].nunique()} countries), "
          f"{len(current_year)} current-year forecasts, "
          f"{len(regression)} complete-case regression rows "
          f"({regression['country'].nunique()} countries).")
    if missing_countries:
        print(f"  [!] {label}: {REQUIRED_ANALYSIS_YEAR} regression data missing for "
              f"{missing_countries}.")


for _panel, _col, _label in [
    (merged_ict, "ict_share_gdp", "ICT investment/GDP"),
    (merged_hs, "hs_export_share_gdp", "HS exports/GDP"),
    (merged_corr, "stock_semis_corr_annual", "National-semiconductor correlation"),
    (merged_ai_inv, "ai_inv_share", "AI incoming investment"),
]:
    check_required_year_coverage(_panel, _col, _label)

print(f"Country panel ({len(PANEL_COUNTRIES)}): {', '.join(PANEL_COUNTRIES)}")
print(f"Shock years ({len(SHOCK_YEARS)}): {SHOCK_YEARS_LIST_TEXT}")
print("Extended support regression control: "
      + (f"ON -- standardized support(t)/nominal GDP(t-1), columns C,D; "
         f"carry forward {EXTENDED_SUPPORT_FALLBACK_YEAR - 1} support / "
         f"{EXTENDED_SUPPORT_FALLBACK_YEAR - 2} GDP only if "
         f"{EXTENDED_SUPPORT_FALLBACK_YEAR} control is missing"
         if INCLUDE_EXTENDED_SUPPORT_CONTROL else "OFF"))
print("State Aid regression control: "
      + ("ON -- standardized Aid(t)/GDP(t-1)"
         if INCLUDE_STATE_AID_CONTROL else "OFF"))
print("Trade-openness regression control: "
      + ("ON -- standardized previous-year trade_openness(t-1)"
         if INCLUDE_TRADE_OPENNESS_CONTROL else "OFF"))
print("Forecast-type fixed effects: "
      + ("ON -- Autumn + horizon(t+1) + Autumn x horizon(t+1); "
         "Spring/t is the reference category"
         if INCLUDE_FORECAST_TYPE_FIXED_EFFECTS else "OFF"))
print("Shock interactions with enabled controls (models 2, 3, 5, 6): "
      + ("ON" if INTERACT_CONTROLS_WITH_SHOCK else "OFF"))
print(f"previous-year ict_share_gdp merge: {len(merged_ict)} rows "
      f"(from {len(forecast)} forecast rows)")
print(f"previous-year hs_export_share_gdp merge: {len(merged_hs)} rows "
      f"(from {len(forecast)} forecast rows)")
print(f"previous-year stock/semis correlation merge: {len(merged_corr)} rows "
      f"(from {len(forecast)} forecast rows)")
print(f"previous-year ai_inv share merge: {len(merged_ai_inv)} rows "
      f"(from {len(forecast)} forecast rows)")

wb = openpyxl.Workbook()
wb.remove(wb.active)  # remove the default empty sheet; we add our own below

bold = Font(bold=True)


def write_data_sheet(wb, sheet_name, df, explanatory_col, explanatory_header):
    """
    Writes one data sheet: country, vintage, vintage_round, target_year,
    forecast_growth_annual_pct, realized_growth_annual_pct,
    growth_surprise_pct (LIVE FORMULA = realized - forecast),
    <explanatory_header>, explanatory_source_year. Returns
    (worksheet, last_data_row).
    """
    ws = wb.create_sheet(sheet_name)
    headers = ["country", "vintage", "vintage_round", "target_year",
               "forecast_growth_annual_pct", "realized_growth_annual_pct",
               "growth_surprise_pct", explanatory_header,
               "explanatory_source_year"]
    for col_idx, h in enumerate(headers, start=1):
        c = ws.cell(row=1, column=col_idx, value=h)
        c.font = bold

    df_sorted = df.sort_values(["country", "target_year", "vintage_round"]).reset_index(drop=True)
    for row_idx, row in enumerate(df_sorted.itertuples(index=False), start=2):
        ws.cell(row=row_idx, column=1, value=row.country)
        ws.cell(row=row_idx, column=2, value=row.vintage)
        ws.cell(row=row_idx, column=3, value=row.vintage_round)
        ws.cell(row=row_idx, column=4, value=int(row.target_year))
        ws.cell(row=row_idx, column=5, value=row.forecast_growth_annual_pct)
        ws.cell(row=row_idx, column=6, value=row.realized_growth_annual_pct)
        ws.cell(row=row_idx, column=7,
                value=f'=IF(OR(F{row_idx}="",E{row_idx}=""),"",F{row_idx}-E{row_idx})')
        ws.cell(row=row_idx, column=8, value=getattr(row, explanatory_col))
        ws.cell(row=row_idx, column=9,
                value=int(row.explanatory_source_year))

    for col_idx in range(1, 10):
        ws.column_dimensions[chr(64 + col_idx)].width = 18

    last_row = len(df_sorted) + 1
    return ws, last_row


def write_chart_sheet(wb, sheet_name, data_ws, last_row, title, x_title, marker_color,
                       show_legend=False,
                       x_min=None, x_max=None, x_major=None,
                       y_min=None, y_max=None, y_major=None):
    """Native, editable Excel scatter chart: X=explanatory column (H),
    Y=growth_surprise_pct (G), points only (no connecting line).
    show_legend: defaults to False -- with only ONE series on this
    chart, a legend showing just "Country-year observations" adds
    nothing (and was the setting in place when the "list of individual
    point values" rendering bug was reported); set True only if you
    genuinely want that single-entry legend shown.

    x_min/x_max/x_major, y_min/y_max/y_major: OPTIONAL explicit axis
    bounds/step -- left at None (auto-scale) by default, since this
    function is REUSED for several very different explanatory
    variables (ICT investment/GDP, HS exports/GDP, stock_corr
    ~-1 to 1, target_year ~2011-2026) that cannot share one hardcoded
    scale. Pass explicit values only for a SPECIFIC call site where
    you want to force a fixed scale (e.g. to exactly match another
    chart's axes for visual comparison) -- every other call site stays
    auto-scaled unaffected.
    """
    chart = ScatterChart()
    # EXPLICIT scatterStyle: openpyxl leaves this unset (None) by
    # default, which means the raw saved XML has NO <scatterStyle>
    # element at all -- confirmed by inspecting a genuinely
    # unrecalculated save. Without this hint, Excel's own native
    # rendering (as opposed to LibreOffice's recalc pass, which adds
    # a scatterStyle of its own while rewriting the file) can
    # misinterpret the chart, which is the likely cause of a "list of
    # individual point values" rendering artifact instead of a clean
    # continuous X/Y scatter with a normal single-entry legend.
    chart.scatterStyle = "marker"
    chart.title = title
    chart.style = 13
    chart.x_axis.title = x_title
    chart.y_axis.title = "Growth surprise (realized - forecast, pp)"
    # EXPLICIT axis positions: openpyxl's ScatterChart does not reliably
    # default x_axis to the bottom and y_axis to the left on its own --
    # confirmed from a real saved file's chart XML, where BOTH axes had
    # axPos="l" (left), an invalid/ambiguous configuration that made
    # Excel unable to render tick labels on either axis correctly (it
    # fell back to listing every point in the legend instead). Setting
    # this explicitly on every chart built below fixes that.
    chart.x_axis.axPos = "b"
    chart.y_axis.axPos = "l"
    # Also make sure axis tick labels and lines are switched on (not
    # left at whatever ambiguous default resulted from the axPos bug) --
    # belt-and-braces alongside the axPos fix above.
    chart.x_axis.delete = False
    chart.y_axis.delete = False
    if x_min is not None:
        chart.x_axis.scaling.min = x_min
    if x_max is not None:
        chart.x_axis.scaling.max = x_max
    if x_major is not None:
        chart.x_axis.majorUnit = x_major
    if y_min is not None:
        chart.y_axis.scaling.min = y_min
    if y_max is not None:
        chart.y_axis.scaling.max = y_max
    if y_major is not None:
        chart.y_axis.majorUnit = y_major
    chart.height = 12
    chart.width = 22

    x_values = Reference(data_ws, min_col=8, min_row=2, max_row=last_row)
    y_values = Reference(data_ws, min_col=7, min_row=2, max_row=last_row)
    series = Series(y_values, x_values, title="Country-year observations")
    series.marker = Marker(symbol="circle", size=6)
    series.marker.graphicalProperties = GraphicalProperties(solidFill=marker_color)
    series.marker.graphicalProperties.line.solidFill = marker_color
    series.graphicalProperties = GraphicalProperties()
    series.graphicalProperties.line.noFill = True
    chart.series.append(series)

    if not show_legend:
        # With only ONE series, a legend showing just its single name
        # ("Country-year observations") adds nothing -- and was present
        # when the "list of individual point values" rendering bug was
        # reported. Removing it entirely, rather than trying to keep it
        # in a fixed/correct state, is the most direct guarantee that
        # nothing unexpected can render in that area.
        chart.legend = None

    ws_chart = wb.create_sheet(sheet_name)
    ws_chart.add_chart(chart, "B2")

    return ws_chart


# --- Summary sheet, created FIRST (before everything else) so it is
# the workbook's leftmost tab; every section below writes into it as
# the script progresses (correlation table at the top, then the
# below/above-median blocks further down), rather than each having its
# own separate sheet.
ws_summary = wb.create_sheet("summary", 0)
title_cell = ws_summary.cell(row=1, column=2, value="Correlation ICT/AI & growth surprises")
title_cell.font = Font(bold=True, size=14)
ws_summary.cell(row=2, column=1, value=(
    "ICT investment/GDP: ict_inv!J (ict_share_gdp); "
    "HS exports/GDP: hs_export!M (share_gdp). "
    "Both use the previous year's ratio to real GDP as supplied; "
    "missing ratios are excluded. 2026 uses provisional Jan-Sep realized growth. "
    f"Shock years: {SHOCK_YEARS_LIST_TEXT}."
)).font = Font(italic=True, size=9)

# --- Data/chart sheet pairs: four explanatory variables x three periods ---
# Preserve the legacy tab keys (ict_share, hs_export_share) for existing
# workbook references; the separate data-column arguments now use GDP ratios.
specs = [
    ("ict_share", merged_ict, "ict_share_gdp", "Previous-year ICT investment / GDP", "1F77B4",
     "vs. Previous-year ICT investment / GDP"),
    ("hs_export_share", merged_hs, "hs_export_share_gdp", "Previous-year AI/ICT-related HS exports / GDP", "D62728",
     "vs. Previous-year AI/ICT-related HS exports / GDP"),
    ("stock_corr", merged_corr, "stock_semis_corr_annual",
     "Previous-year national vs. semiconductor index correlation (8Q rolling, annualized)", "2CA02C",
     "vs. previous-year national-semiconductor index correlation"),
    ("ai_inv_share", merged_ai_inv, "ai_inv_share",
     "Previous-year AI incoming investment share (per latest available quarterly GDP)", "E377C2",
     "vs. Previous-year AI incoming investment share"),
]
periods = [
    ("full", None, None, "full sample"),
    ("since2020", 2020, None, "since 2020"),
    ("till2019", None, 2019, "through 2019"),
]

sheet_registry = {}  # var_label -> {period_label: (data_sheet_name, last_row)}
period_labels_ordered = [p[3] for p in periods]  # preserves the periods list's order

for var_key, df, col, header, color, title_suffix in specs:
    sheet_registry.setdefault(header, {})
    for period_key, min_year, max_year, period_label in periods:
        df_period = df
        if min_year is not None:
            df_period = df_period[df_period["target_year"] >= min_year]
        if max_year is not None:
            df_period = df_period[df_period["target_year"] <= max_year]
        data_sheet_name = checked_sheet_name(
            f"data_{var_key}_{period_key}", f"period sheets, var_key={var_key!r}")
        chart_sheet_name = checked_sheet_name(
            f"chart_{var_key}_{period_key}", f"period sheets, var_key={var_key!r}")
        ws_data, last_row = write_data_sheet(wb, data_sheet_name, df_period, col, header)
        chart_title = f"Growth surprise {title_suffix} -- {period_label}"
        # The previous fixed ICT x-axis was calibrated to investment/GFCF,
        # not investment/GDP. Auto-scale x so GDP-ratio points are visible
        # without clipping or unnecessary empty space; retain the reviewed
        # full-sample ICT chart's y-axis settings.
        axis_kwargs = {}
        if var_key == "ict_share" and period_key == "full":
            axis_kwargs = dict(y_min=-20, y_max=25, y_major=5)
        write_chart_sheet(wb, chart_sheet_name, ws_data, last_row, chart_title, header, color,
                           **axis_kwargs)
        sheet_registry[header][period_label] = (data_sheet_name, last_row)
        print(f"  {data_sheet_name}: {last_row - 1} rows -> {chart_sheet_name}")

# --- Correlation table, written into the TOP of the shared "summary"
# sheet (rows 3-6: header + one row per explanatory variable) -- one
# column per period, each cell a LIVE =CORREL(...) formula referencing
# that variable/period's own data sheet (growth_surprise_pct in col G,
# the explanatory variable in col H) -- recalculates automatically if
# the underlying data changes, rather than a Python-computed snapshot.
# This used to be its own separate "correlation_summary" sheet; it now
# lives at the top of "summary" instead, per the reviewed reference
# layout this function reproduces.
corr_header_row = 3
c = ws_summary.cell(row=corr_header_row, column=1, value="explanatory_variable")
c.font = bold
for col_idx, period_label in enumerate(period_labels_ordered, start=2):
    c = ws_summary.cell(row=corr_header_row, column=col_idx, value=period_label)
    c.font = bold

for row_offset, (var_label, period_dict) in enumerate(sheet_registry.items()):
    row_idx = corr_header_row + 1 + row_offset
    c = ws_summary.cell(row=row_idx, column=1, value=var_label)
    c.font = bold
    for col_idx, period_label in enumerate(period_labels_ordered, start=2):
        data_sheet, last_row = period_dict[period_label]
        g_range = f"'{data_sheet}'!$G$2:$G${last_row}"
        h_range = f"'{data_sheet}'!$H$2:$H${last_row}"
        cell = ws_summary.cell(row=row_idx, column=col_idx,
                                value=f"=CORREL({g_range},{h_range})")
        cell.number_format = "0.000"

ws_summary.column_dimensions["A"].width = 45
for col_idx in range(2, 2 + len(period_labels_ordered)):
    ws_summary.column_dimensions[chr(64 + col_idx)].width = 16


def _marker_from_p_value(p_value, symbol="*"):
    """Map a valid two-sided p-value to the workbook's marker convention."""
    if p_value is None or not np.isfinite(p_value):
        return ""
    if p_value < 0.01:
        return symbol * 3
    if p_value < 0.05:
        return symbol * 2
    if p_value < 0.10:
        return symbol
    return ""


def country_clustered_share_test(sample1, sample2, symbol="*"):
    """Test a difference between two shares with clustering by country.

    Each sample must contain ``country`` and binary ``success`` columns.
    The samples are stacked and the difference is estimated as the slope
    in a linear-probability model with a sample indicator. Country-level
    score sums form the sandwich meat. The covariance uses the same CR1
    finite-sample correction as the regressions in this script, and the
    two-sided test uses G-1 country-cluster degrees of freedom.

    Stacking deliberately permits an observation to occur in both samples.
    That matters for the shock-years versus all-years comparisons, because
    shock years are part of the all-years sample. Clustering the duplicated
    observations under the same country retains their dependence instead of
    incorrectly treating the two percentages as independent.
    """
    from scipy import stats as _stats

    required = {"country", "success"}
    if not required.issubset(sample1.columns) or not required.issubset(sample2.columns):
        raise ValueError("Share-test samples must contain country and success columns.")

    s1 = sample1.loc[:, ["country", "success"]].dropna().copy()
    s2 = sample2.loc[:, ["country", "success"]].dropna().copy()
    if s1.empty or s2.empty:
        return {"difference": np.nan, "se": np.nan, "t_stat": np.nan,
                "p_value": np.nan, "n_clusters": 0, "marker": ""}

    s1["comparison_group"] = 1.0
    s2["comparison_group"] = 0.0
    stacked = pd.concat([s1, s2], ignore_index=True)
    stacked["success"] = stacked["success"].astype(float)

    y = stacked["success"].to_numpy()
    group = stacked["comparison_group"].to_numpy()
    X = np.column_stack([np.ones(len(stacked)), group])
    if np.linalg.matrix_rank(X) < X.shape[1]:
        return {"difference": np.nan, "se": np.nan, "t_stat": np.nan,
                "p_value": np.nan, "n_clusters": 0, "marker": ""}

    bread = np.linalg.inv(X.T @ X)
    beta = bread @ X.T @ y
    residual = y - X @ beta
    score_obs = X * residual[:, None]
    cluster_labels = stacked["country"].astype(str).to_numpy()
    clusters = pd.unique(cluster_labels)
    n_clusters = len(clusters)
    n_obs, n_params = X.shape
    if n_clusters < 2 or n_obs <= n_params:
        return {"difference": float(beta[1]), "se": np.nan, "t_stat": np.nan,
                "p_value": np.nan, "n_clusters": n_clusters, "marker": ""}

    cluster_scores = np.vstack([
        score_obs[cluster_labels == cluster].sum(axis=0)
        for cluster in clusters
    ])
    meat = cluster_scores.T @ cluster_scores
    correction = ((n_clusters / (n_clusters - 1))
                  * ((n_obs - 1) / (n_obs - n_params)))
    covariance = correction * (bread @ meat @ bread)
    se = float(np.sqrt(max(covariance[1, 1], 0.0)))
    difference = float(beta[1])
    if se == 0:
        p_value = 1.0 if difference == 0 else 0.0
        t_stat = 0.0 if difference == 0 else np.sign(difference) * np.inf
    else:
        t_stat = difference / se
        p_value = float(2 * _stats.t.sf(abs(t_stat), df=n_clusters - 1))

    return {
        "difference": difference,
        "se": se,
        "t_stat": float(t_stat),
        "p_value": p_value,
        "n_clusters": n_clusters,
        "marker": _marker_from_p_value(p_value, symbol=symbol),
    }


def _share_observations(df):
    """Return country-level identifiers and a positive-surprise indicator."""
    d = df.loc[df["growth_surprise"].notna(), ["country", "growth_surprise"]].copy()
    d["success"] = (d["growth_surprise"] > 0).astype(float)
    return d[["country", "success"]]


def write_summary_block(ws_summary, next_row, source_sheet_name, data_sheet_title,
                         below_start, below_end, above_start, above_end, col_offset=0):
    """
    Writes ONE "full sample / below / above / share positive surprises"
    block into the SHARED summary sheet (ws_summary), starting at
    next_row -- preceded by a label row naming which data sheet this
    block belongs to (data_sheet_title), so multiple blocks stacked in
    one sheet stay traceable to their source. LIVE formulas reference
    the ORIGINAL data sheet (data_sheet_title) directly via a
    cross-sheet reference -- the underlying numbers are never copied,
    so editing the source data sheet still updates this summary
    automatically.

    col_offset: 0 for the LEFT block (label/values start at column B),
    4 for the RIGHT block (label/values start at column F, i.e. one
    blank column E of separation from the left block) -- lets two
    related blocks (e.g. a variable's "cluster" and "yrs" sheets) sit
    SIDE BY SIDE on the same rows instead of stacked vertically. The
    "share positive surprises" row LABEL (column A) is only written
    for the LEFT block (col_offset=0) -- the right block reuses that
    same row without repeating the label, since both blocks already
    share the same row.

    Returns the NEXT available row in ws_summary (after this block
    plus one blank separator row), so the caller can thread multiple
    calls together without recomputing row math itself.
    """
    label_row = next_row
    header_row = label_row + 1
    data_row = header_row + 1
    label_col = 2 + col_offset
    value_cols = [label_col, label_col + 1, label_col + 2]

    label_cell = ws_summary.cell(row=label_row, column=label_col, value=source_sheet_name)
    label_cell.font = Font(bold=True, underline="single")

    for col_idx, text in zip(value_cols, ("full sample", "below", "above")):
        ws_summary.cell(row=header_row, column=col_idx, value=text).font = bold
    if col_offset == 0:
        ws_summary.cell(row=data_row, column=1, value="share positive surprises").font = bold

    full_range = f"'{data_sheet_title}'!$G${below_start}:$G${above_end}"
    below_range = f"'{data_sheet_title}'!$G${below_start}:$G${below_end}"
    above_range = f"'{data_sheet_title}'!$G${above_start}:$G${above_end}"
    cell_full = ws_summary.cell(row=data_row, column=value_cols[0],
                                 value=f'=COUNTIF({full_range},">0")/COUNT({full_range})')
    cell_below = ws_summary.cell(row=data_row, column=value_cols[1],
                                  value=f'=COUNTIF({below_range},">0")/COUNT({below_range})')
    cell_above = ws_summary.cell(row=data_row, column=value_cols[2],
                                  value=f'=COUNTIF({above_range},">0")/COUNT({above_range})')
    for c in (cell_full, cell_below, cell_above):
        c.number_format = "0%"

    # NL-only row, directly below the all-countries row -- same
    # "share positive surprises" statistic, but COUNTIFS-restricted to
    # country=="NL" (column A of the data sheet) as well as the value/
    # cluster-range condition, so it reuses the SAME row ranges
    # (below_start:below_end, above_start:above_end) without needing a
    # separate NL-specific data sheet.
    nl_row = data_row + 1
    if col_offset == 0:
        ws_summary.cell(row=nl_row, column=1, value="share positive surprises (NL)").font = bold

    country_full = f"'{data_sheet_title}'!$A${below_start}:$A${above_end}"
    country_below = f"'{data_sheet_title}'!$A${below_start}:$A${below_end}"
    country_above = f"'{data_sheet_title}'!$A${above_start}:$A${above_end}"
    # IFERROR-wrapped: if NL happens to have ZERO rows in a given
    # range (e.g. NL's own value never fell below the median for this
    # particular variable/period), COUNTIFS(country_range,"NL") is 0,
    # and dividing by it would raise a genuine #DIV/0! -- confirmed
    # from an earlier run (ICT and HS exports' "below" columns both
    # hit this for NL). "n/a" makes that explicit rather than leaving
    # a raw Excel error in the cell.
    nl_cell_full = ws_summary.cell(
        row=nl_row, column=value_cols[0],
        value=(f'=IFERROR(COUNTIFS({country_full},"NL",{full_range},">0")'
               f'/COUNTIFS({country_full},"NL"),"n/a")'))
    nl_cell_below = ws_summary.cell(
        row=nl_row, column=value_cols[1],
        value=(f'=IFERROR(COUNTIFS({country_below},"NL",{below_range},">0")'
               f'/COUNTIFS({country_below},"NL"),"n/a")'))
    nl_cell_above = ws_summary.cell(
        row=nl_row, column=value_cols[2],
        value=(f'=IFERROR(COUNTIFS({country_above},"NL",{above_range},">0")'
               f'/COUNTIFS({country_above},"NL"),"n/a")'))
    for c in (nl_cell_full, nl_cell_below, nl_cell_above):
        c.number_format = "0%"

    return nl_row + 1  # the NL row itself replaces the old blank separator --
    # this keeps each block's total height at 4 rows (label/header/
    # data/NL), exactly matching the original spacing before this NL
    # row was added, rather than growing every block by one extra row.


def write_clustered_time_chart(wb, cluster_key, merged_df, cluster_col, cluster_header,
                                color_below, color_above, ws_summary, summary_next_row,
                                col_offset=0):
    """
    Splits merged_df into two clusters by cluster_col's MEDIAN (rows
    with cluster_col <= median = "Below median", the rest = "Above
    median"), then plots growth_surprise_pct (Y, live formula, same
    blank-safe =IF(OR(...)) guard as write_data_sheet) against
    target_year (X) as TWO differently-colored series on one chart --
    so the two groups' patterns over time can be compared directly on
    the same axes, rather than as two separate charts.

    Rows are sorted so each cluster occupies a CONTIGUOUS row range
    (below-median rows first, then above-median rows) -- the same
    technique used earlier for the "excluding 2020" comparison chart --
    which lets two plain, contiguous Reference() ranges feed the two
    series without needing per-row filtering logic in the chart itself.
    """
    df = merged_df.dropna(subset=[cluster_col]).copy()
    median_val = df[cluster_col].median()
    df["cluster"] = df[cluster_col].apply(
        lambda v: "Below median" if v <= median_val else "Above median")
    df_sorted = pd.concat([
        df[df["cluster"] == "Below median"].sort_values(["target_year", "country"]),
        df[df["cluster"] == "Above median"].sort_values(["target_year", "country"]),
    ]).reset_index(drop=True)

    data_sheet_name = checked_sheet_name(
        f"data_cluster_{cluster_key}", f"cluster sheet, cluster_key={cluster_key!r}")
    ws = wb.create_sheet(data_sheet_name)
    headers = ["country", "vintage", "vintage_round", "target_year",
               "forecast_growth_annual_pct", "realized_growth_annual_pct",
               "growth_surprise_pct", cluster_header, "cluster",
               "explanatory_source_year"]
    for col_idx, h in enumerate(headers, start=1):
        c = ws.cell(row=1, column=col_idx, value=h)
        c.font = bold

    for row_idx, row in enumerate(df_sorted.itertuples(index=False), start=2):
        ws.cell(row=row_idx, column=1, value=row.country)
        ws.cell(row=row_idx, column=2, value=row.vintage)
        ws.cell(row=row_idx, column=3, value=row.vintage_round)
        ws.cell(row=row_idx, column=4, value=int(row.target_year))
        ws.cell(row=row_idx, column=5, value=row.forecast_growth_annual_pct)
        ws.cell(row=row_idx, column=6, value=row.realized_growth_annual_pct)
        ws.cell(row=row_idx, column=7,
                value=f'=IF(OR(F{row_idx}="",E{row_idx}=""),"",F{row_idx}-E{row_idx})')
        ws.cell(row=row_idx, column=8, value=getattr(row, cluster_col))
        ws.cell(row=row_idx, column=9, value=row.cluster)
        ws.cell(row=row_idx, column=10,
                value=int(row.explanatory_source_year))

    for col_idx in range(1, 11):
        ws.column_dimensions[chr(64 + col_idx)].width = 18

    n_below = int((df_sorted["cluster"] == "Below median").sum())
    n_total = len(df_sorted)
    below_start, below_end = 2, 1 + n_below
    above_start, above_end = 2 + n_below, 1 + n_total

    # Growth surprise and "positive surprise" success counts, computed
    # directly in Python from the source data (not read back from the
    # live Excel formula, which has no cached value at this point in
    # the script) -- returned alongside summary_next_row so the caller
    # can run significance tests between this block's proportions and
    # another (paired) block's proportions.
    df_sorted["growth_surprise"] = (df_sorted["realized_growth_annual_pct"]
                                     - df_sorted["forecast_growth_annual_pct"])
    below_gs = df_sorted.iloc[:n_below]["growth_surprise"].dropna()
    above_gs = df_sorted.iloc[n_below:]["growth_surprise"].dropna()
    full_gs = df_sorted["growth_surprise"].dropna()
    proportions = {
        "n_full": len(full_gs), "x_full": int((full_gs > 0).sum()),
        "n_below": len(below_gs), "x_below": int((below_gs > 0).sum()),
        "n_above": len(above_gs), "x_above": int((above_gs > 0).sum()),
        "obs_full": _share_observations(df_sorted),
        "obs_below": _share_observations(df_sorted.iloc[:n_below]),
        "obs_above": _share_observations(df_sorted.iloc[n_below:]),
    }

    # Summary block now written into the SHARED "summary" sheet (not
    # below this sheet's own data anymore) -- see write_summary_block().
    summary_next_row = write_summary_block(
        ws_summary, summary_next_row, data_sheet_name, data_sheet_name,
        below_start, below_end, above_start, above_end, col_offset=col_offset,
    )

    chart = ScatterChart()
    chart.scatterStyle = "marker"
    chart.title = f"Growth surprise over time -- clustered by {cluster_header} (median split)"
    chart.style = 13
    chart.x_axis.title = "Target year (time)"
    chart.y_axis.title = "Growth surprise (realized - forecast, pp)"
    chart.x_axis.axPos = "b"
    chart.y_axis.axPos = "l"
    chart.x_axis.delete = False
    chart.y_axis.delete = False
    chart.height = 12
    chart.width = 22

    def add_series(min_row, max_row, label, color):
        if max_row < min_row:
            return
        x_vals = Reference(ws, min_col=4, min_row=min_row, max_row=max_row)
        y_vals = Reference(ws, min_col=7, min_row=min_row, max_row=max_row)
        s = Series(y_vals, x_vals, title=label)
        s.marker = Marker(symbol="circle", size=6)
        s.marker.graphicalProperties = GraphicalProperties(solidFill=color)
        s.marker.graphicalProperties.line.solidFill = color
        s.graphicalProperties = GraphicalProperties()
        s.graphicalProperties.line.noFill = True
        chart.series.append(s)

    add_series(below_start, below_end, f"Below median ({cluster_header} <= {median_val:.4f})",
               color_below)
    add_series(above_start, above_end, f"Above median ({cluster_header} > {median_val:.4f})",
               color_above)

    chart_sheet_name = f"chart_cluster_{cluster_key}"
    ws_chart = wb.create_sheet(chart_sheet_name)
    ws_chart.add_chart(chart, "B2")
    print(f"  {data_sheet_name}: {n_total} rows ({n_below} below / {n_total - n_below} above "
          f"median={median_val:.4f}) -> {chart_sheet_name}")
    return summary_next_row, proportions


# --- Alternative chart, ONE PER main explanatory variable, next to
# each variable's regular charts: growth surprise restricted to ONLY
# the SPRING-forecast-based surprise (realized[year] -
# Spring[year]_forecast -- the Autumn round for these years is
# deliberately excluded) for the user-selected SHOCK_YEARS
# specifically, all countries pooled -- a fixed, hand-picked year
# slice rather than a continuous period range like "since2020"/
# "till2019", so it needed its own dedicated filter rather than fitting
# the existing `periods` list.
# Both forecast rounds now included (was Spring-only before) -- for a
# given target_year, horizon==0 correctly picks out THAT year's own
# Spring AND Autumn forecast alike (each round's own "current-year"
# forecast), so each country now contributes up to 2 rows per target
# year instead of 1.
SHOCK_YEARS_ROUNDS = ["Spring", "Autumn"]


def write_special_years_chart(wb, var_key, raw_forecast, raw_explanatory, col, header, color,
                               ws_summary, summary_next_row, col_offset=0):
    """
    For every shock-year outcome t, use the explanatory observation from
    exactly t-1. There is no same-year lookup and no fallback to another
    year: if country i has no value in t-1, that outcome observation is
    excluded. The output's explanatory_year_used column makes the lag
    explicit for every retained row.
    """

    # horizon==0 is essential here, not just vintage_round=="Spring":
    # without it, an EARLIER round's horizon=1 forecast (e.g.
    # Spring2019 forecasting 2020 one year ahead) would ALSO match
    # "target_year=2020", duplicating each country -- confirmed from a
    # real run producing more rows than expected when this was Spring-only.
    # horizon==0
    # restricts this to specifically the CURRENT-year forecast made in
    # that same year's own round (i.e. vintage=="Spring{target_year}"
    # or "Autumn{target_year}"), matching "that year's own forecast,
    # both rounds" as (up to) two rows per country per target year.
    df = raw_forecast[(raw_forecast["vintage_round"].isin(SHOCK_YEARS_ROUNDS))
                       & (raw_forecast["horizon"] == 0)
                       & (raw_forecast["shock_year_dummy"] == 1)].copy()

    # Build a (country, source_year) -> explanatory value lookup for the
    # required t-1 years only.
    lookup_years_needed = {year - 1 for year in SHOCK_YEARS}
    explanatory_lookup = raw_explanatory[
        raw_explanatory["target_year"].isin(lookup_years_needed)
        & raw_explanatory[col].notna()
    ].set_index(["country", "target_year"])[col]

    explanatory_values, explanatory_years_used = [], []
    keep_mask = []
    for _, row in df.iterrows():
        ty = row["target_year"]
        chosen_year = ty - 1
        key = (row["country"], chosen_year)
        chosen_value = explanatory_lookup.loc[key] if key in explanatory_lookup.index else None

        if chosen_value is not None and not pd.isna(chosen_value):
            explanatory_values.append(chosen_value)
            explanatory_years_used.append(chosen_year)
            keep_mask.append(True)
        else:
            explanatory_values.append(None)
            explanatory_years_used.append(None)
            keep_mask.append(False)
    df[col] = explanatory_values
    df["explanatory_year_used"] = explanatory_years_used
    df = df[keep_mask].copy()

    # Below/above-median classification, computed WITHIN this specific
    # years-restricted shock subset -- NOT the
    # same median as the full-sample cluster sheets, since this is a
    # much smaller, differently-composed sample. Same technique as
    # write_clustered_time_chart(): rows sorted so each cluster is a
    # CONTIGUOUS block, letting simple COUNTIF row-ranges (no COUNTIFS
    # needed) drive the summary formulas below.
    df = df.dropna(subset=[col])
    median_val = df[col].median()
    df["cluster"] = df[col].apply(
        lambda v: "Below median" if v <= median_val else "Above median")
    df_sorted = pd.concat([
        df[df["cluster"] == "Below median"].sort_values(["target_year", "country"]),
        df[df["cluster"] == "Above median"].sort_values(["target_year", "country"]),
    ]).reset_index(drop=True)

    data_sheet_name = checked_sheet_name(
        f"data_{var_key}_yrs", f"special-years sheet, var_key={var_key!r}")
    chart_sheet_name = checked_sheet_name(
        f"chart_{var_key}_yrs", f"special-years sheet, var_key={var_key!r}")
    ws_data = wb.create_sheet(data_sheet_name)
    headers = ["country", "vintage", "vintage_round", "target_year",
               "forecast_growth_annual_pct", "realized_growth_annual_pct",
               "growth_surprise_pct", header, "cluster", "explanatory_year_used"]
    for col_idx, h in enumerate(headers, start=1):
        c = ws_data.cell(row=1, column=col_idx, value=h)
        c.font = bold

    for row_idx, row in enumerate(df_sorted.itertuples(index=False), start=2):
        ws_data.cell(row=row_idx, column=1, value=row.country)
        ws_data.cell(row=row_idx, column=2, value=row.vintage)
        ws_data.cell(row=row_idx, column=3, value=row.vintage_round)
        ws_data.cell(row=row_idx, column=4, value=int(row.target_year))
        ws_data.cell(row=row_idx, column=5, value=row.forecast_growth_annual_pct)
        ws_data.cell(row=row_idx, column=6, value=row.realized_growth_annual_pct)
        ws_data.cell(row=row_idx, column=7,
                      value=f'=IF(OR(F{row_idx}="",E{row_idx}=""),"",F{row_idx}-E{row_idx})')
        ws_data.cell(row=row_idx, column=8, value=getattr(row, col))
        ws_data.cell(row=row_idx, column=9, value=row.cluster)
        ws_data.cell(row=row_idx, column=10, value=int(row.explanatory_year_used))
    for col_idx in range(1, 11):
        ws_data.column_dimensions[chr(64 + col_idx)].width = 20

    n_below = int((df_sorted["cluster"] == "Below median").sum())
    n_total = len(df_sorted)
    last_row = n_total + 1
    below_start, below_end = 2, 1 + n_below
    above_start, above_end = 2 + n_below, 1 + n_total

    df_sorted["growth_surprise"] = (df_sorted["realized_growth_annual_pct"]
                                     - df_sorted["forecast_growth_annual_pct"])
    below_gs = df_sorted.iloc[:n_below]["growth_surprise"].dropna()
    above_gs = df_sorted.iloc[n_below:]["growth_surprise"].dropna()
    full_gs = df_sorted["growth_surprise"].dropna()
    proportions = {
        "n_full": len(full_gs), "x_full": int((full_gs > 0).sum()),
        "n_below": len(below_gs), "x_below": int((below_gs > 0).sum()),
        "n_above": len(above_gs), "x_above": int((above_gs > 0).sum()),
        "obs_full": _share_observations(df_sorted),
        "obs_below": _share_observations(df_sorted.iloc[:n_below]),
        "obs_above": _share_observations(df_sorted.iloc[n_below:]),
    }

    # Summary block now written into the SHARED "summary" sheet (not
    # below this sheet's own data anymore) -- see write_summary_block().
    summary_next_row = write_summary_block(
        ws_summary, summary_next_row, data_sheet_name, data_sheet_name,
        below_start, below_end, above_start, above_end, col_offset=col_offset,
    )

    years_str = SHOCK_YEARS_LABEL
    if REQUIRED_ANALYSIS_YEAR in SHOCK_YEARS:
        n_required_shock = int((df_sorted["target_year"] == REQUIRED_ANALYSIS_YEAR).sum())
        if not n_required_shock:
            raise ValueError(f"{header}: required shock year {REQUIRED_ANALYSIS_YEAR} "
                             "has no observations in the shock-only chart.")
        print(f"  [coverage {REQUIRED_ANALYSIS_YEAR}] {header}, shock-only chart: "
              f"{n_required_shock} observations.")
    rounds_str = " & ".join(SHOCK_YEARS_ROUNDS)
    chart_title = (f"Growth surprise ({rounds_str} forecast) vs. {header} "
                    f"-- {years_str}")
    write_chart_sheet(wb, chart_sheet_name, ws_data, last_row, chart_title, header, color)
    print(f"  {data_sheet_name}: {last_row - 1} rows ({years_str}, "
          f"{rounds_str}) -> {chart_sheet_name}")
    return summary_next_row, proportions, df_sorted


last_corr_row = corr_header_row + len(sheet_registry)  # last variable's correlation row
summary_row = last_corr_row + 1  # one blank separator row before the group headers below

# --- "All years" (cluster sheets, full sample) vs "Shock years" (the
# 3 special-years sheets) group headers, written ONCE, directly above
# the first pair of blocks below.
group_header_row = summary_row + 1
ws_summary.cell(row=group_header_row, column=2, value="All years").font = Font(bold=True, size=12)
ws_summary.cell(row=group_header_row, column=6, value="Shock years").font = Font(bold=True, size=12)
summary_row = group_header_row + 2


# --- Each variable's "cluster" (full-sample, below/above median) block
# and "yrs" (user-selected shock-years) block are written SIDE BY SIDE
# on the SAME rows (col_offset=0 for cluster on the left, col_offset=4
# for yrs on the right) -- not stacked vertically like before -- so the
# two views of the same variable are directly comparable at a glance.
# Only the LEFT (col_offset=0) call's returned row is used to advance
# summary_row for the next pair; the RIGHT call's return is identical
# (both blocks occupy the same rows) and is intentionally discarded.
def add_significance_stars(ws_summary, header_row, cluster_props, yrs_props):
    """
    Two DIFFERENT kinds of comparison, using two different symbols so
    they stay visually distinct when a cell needs both:

    WITHIN-period comparisons (symbol="*", unchanged from before):
      - D{header_row}: cluster "above" vs. cluster "below" (all years)
      - H{header_row}: yrs "above" vs. yrs "below" (shock years)

    ACROSS-period comparisons (symbol="+", NEW): comparing the SAME
    column (full/below/above) between the two blocks -- i.e. F13:H26
    against B13:D26, row by row:
      - F{header_row}: yrs "full" vs. cluster "full"
      - G{header_row}: yrs "below" vs. cluster "below"
      - H{header_row}: yrs "above" vs. cluster "above"

    H therefore can receive stars from BOTH tests -- if both are
    significant, they are combined on that one cell, e.g.
    "above +++ **" (the "+++" from the across-period test, "**" from
    the within-period test), rather than overwriting one with the
    other.
    """
    tests = {
        # Within-period (below vs above), symbol="*"
        "D_within": country_clustered_share_test(
            cluster_props["obs_above"], cluster_props["obs_below"], symbol="*"),
        "H_within": country_clustered_share_test(
            yrs_props["obs_above"], yrs_props["obs_below"], symbol="*"),
        # Across-period (shock years vs all years), symbol="+"
        "F_across": country_clustered_share_test(
            yrs_props["obs_full"], cluster_props["obs_full"], symbol="+"),
        "G_across": country_clustered_share_test(
            yrs_props["obs_below"], cluster_props["obs_below"], symbol="+"),
        "H_across": country_clustered_share_test(
            yrs_props["obs_above"], cluster_props["obs_above"], symbol="+"),
    }

    combined = {
        "D": [tests["D_within"]["marker"]],
        "F": [tests["F_across"]["marker"]],
        "G": [tests["G_across"]["marker"]],
        "H": [tests["H_across"]["marker"], tests["H_within"]["marker"]],
    }
    for col_letter, markers in combined.items():
        markers = [m for m in markers if m]
        if not markers:
            continue
        cell = ws_summary[f"{col_letter}{header_row}"]
        cell.value = f"{cell.value} {' '.join(markers)}"
    return tests


all_props = {}  # var_label -> (cluster_props, yrs_props), used later for the
                 # staging table -- written as PLAIN VALUES, not formulas, so
                 # the charts don't depend on a multi-layer uncached-formula
                 # chain (see the chat discussion this fix came from).
block_header_rows = {}  # var_label -> its summary block's header row (12/16/20/24),
                         # used later to build live-formula references from the
                         # staging table (rows 61-67) back to these blocks.
all_share_tests = {}  # var_label -> country-clustered comparison results

header_row = summary_row + 1
summary_row, cluster_props = write_clustered_time_chart(
    wb, "ict_share", merged_ict, "ict_share_gdp", "Previous-year ICT investment / GDP", "AEC7E8", "1F77B4",
    ws_summary, summary_row, col_offset=0)
_, yrs_props, yrs_df_ict = write_special_years_chart(
    wb, "ict_share", forecast, ict, "ict_share_gdp", "Previous-year ICT investment / GDP", "FF7F0E",
    ws_summary, header_row - 1, col_offset=4)
all_share_tests["Previous-year ICT investment / GDP"] = add_significance_stars(
    ws_summary, header_row, cluster_props, yrs_props)
block_header_rows["Previous-year ICT investment / GDP"] = header_row
all_props["Previous-year ICT investment / GDP"] = (cluster_props, yrs_props)

header_row = summary_row + 1
summary_row, cluster_props = write_clustered_time_chart(
    wb, "hs_export", merged_hs, "hs_export_share_gdp", "Previous-year AI/ICT-related HS exports / GDP",
    "FFBB78", "D62728", ws_summary, summary_row, col_offset=0)
_, yrs_props, yrs_df_hs = write_special_years_chart(
    wb, "hs_export_share", forecast, hs_export, "hs_export_share_gdp",
    "Previous-year AI/ICT-related HS exports / GDP", "9467BD",
    ws_summary, header_row - 1, col_offset=4)
all_share_tests["Previous-year AI/ICT-related HS exports / GDP"] = add_significance_stars(
    ws_summary, header_row, cluster_props, yrs_props)
all_props["Previous-year AI/ICT-related HS exports / GDP"] = (cluster_props, yrs_props)
block_header_rows["Previous-year AI/ICT-related HS exports / GDP"] = header_row

header_row = summary_row + 1
summary_row, cluster_props = write_clustered_time_chart(
    wb, "stock_corr", merged_corr, "stock_semis_corr_annual",
    "Previous-year national vs. semiconductor index correlation", "98DF8A", "2CA02C",
    ws_summary, summary_row, col_offset=0)
_, yrs_props, yrs_df_corr = write_special_years_chart(
    wb, "stock_corr", forecast, stock_corr_annual, "stock_semis_corr_annual",
    "Previous-year national vs. semiconductor index correlation", "8C564B",
    ws_summary, header_row - 1, col_offset=4)
all_share_tests["Previous-year national vs. semiconductor index correlation"] = (
    add_significance_stars(ws_summary, header_row, cluster_props, yrs_props))
all_props["Previous-year national vs. semiconductor index correlation"] = (cluster_props, yrs_props)
block_header_rows["Previous-year national vs. semiconductor index correlation"] = header_row

header_row = summary_row + 1
summary_row, cluster_props = write_clustered_time_chart(
    wb, "ai_inv_share", merged_ai_inv, "ai_inv_share",
    "Previous-year AI incoming investment share (per latest available quarterly GDP)", "F7B6D2", "E377C2",
    ws_summary, summary_row, col_offset=0)
# The special-year comparison also aligns every exposure to t-1.
_, yrs_props, _ = write_special_years_chart(
    wb, "ai_inv_share", forecast, ai_inv, "ai_inv_share",
    "Previous-year AI incoming investment share (per latest available quarterly GDP)", "17BECF",
    ws_summary, header_row - 1, col_offset=4)
all_share_tests["Previous-year AI incoming investment share"] = add_significance_stars(
    ws_summary, header_row, cluster_props, yrs_props)
all_props["Previous-year AI incoming investment share"] = (cluster_props, yrs_props)
block_header_rows["Previous-year AI incoming investment share"] = header_row

# --- Explanation of the significance markers used throughout the
# blocks above, at the EXPLICITLY requested row 28.
ws_summary.cell(
    row=28, column=1,
    value="Significance legend: */**/*** = below vs. above median differs at "
          "10%/5%/1% (country-clustered difference-in-shares test, within the "
          "SAME period -- compare D and H columns to C and G). +/++/+++ = shock "
          "years differs from all years at 10%/5%/1% (country-clustered test of "
          "the SAME column ACROSS periods -- compare F, G, and H columns to B, "
          "C, D). All tests use the CR1 finite-sample correction and t-tests "
          "with country-cluster degrees of freedom. A cell can show both kinds "
          "combined, e.g. \"above +++ **\", if both tests are significant."
).font = Font(italic=True, size=9)

# --- J12:J27: audit display of the country-clustered p-values and
# markers used in D/F/G/H. These are Python-computed plain values because
# native Excel formulas do not provide the required country-clustered
# sandwich covariance estimator. Four rows per variable block:
#   row+0 (header row):  D-type -- above vs below, all years
#   row+1 (data row):    F-type -- full vs full, shock vs all years
#   row+2 (NL row):      G-type -- below vs below, shock vs all years
#   row+3 (blank row):   both H-type tests -- across periods and within shocks
j_col_specs = [
    "Previous-year ICT investment / GDP",
    "Previous-year AI/ICT-related HS exports / GDP",
    "Previous-year national vs. semiconductor index correlation",
    "Previous-year AI incoming investment share",
]

ws_summary.cell(row=11, column=10,
                 value="J: country-clustered tests for D/F/G/H (see row 28)").font = Font(
    bold=True, italic=True, size=9)

def _format_share_test(label, result):
    p_value = result["p_value"]
    if not np.isfinite(p_value):
        return f"{label}: n/a"
    marker = result["marker"] or "ns"
    return f"{label}: p={p_value:.4f} ({marker})"


for var_label in j_col_specs:
    header_row_j = block_header_rows[var_label]
    tests = all_share_tests[var_label]
    ws_summary.cell(row=header_row_j, column=10,
                    value=_format_share_test("D within", tests["D_within"]))
    ws_summary.cell(row=header_row_j + 1, column=10,
                    value=_format_share_test("F across", tests["F_across"]))
    ws_summary.cell(row=header_row_j + 2, column=10,
                    value=_format_share_test("G across", tests["G_across"]))
    h_across = _format_share_test("H across", tests["H_across"])
    h_within = _format_share_test("H within", tests["H_within"])
    ws_summary.cell(row=header_row_j + 3, column=10,
                    value=f"{h_across}; {h_within}")

ws_summary.column_dimensions["J"].width = 48

ws_summary.column_dimensions["A"].width = 30
for col_letter in ("B", "C", "D", "F", "G", "H"):
    ws_summary.column_dimensions[col_letter].width = 18

# --- Binary-outcome panel models: LPM and Mundlak CRE probit.
# Both use country-clustered sandwich inference.
from scipy import stats as _stats


def _country_clustered_cov(bread, score_obs, cluster_labels, estimator_name):
    """
    Country-clustered sandwich covariance for the linear probability model.
    `bread` is the inverse information matrix appropriate to the estimator;
    `score_obs` contains one score vector per observation. Scores are summed
    within country before forming the sandwich meat. The finite-sample factor
    matches the standard Stata-style clustered covariance correction.
    """
    cluster_labels = np.asarray(cluster_labels)
    clusters = pd.unique(cluster_labels)
    n, k = score_obs.shape
    n_clusters = len(clusters)
    if n_clusters < 2:
        raise ValueError(
            f"Country-clustered {estimator_name} SEs require at least two countries."
        )
    if n <= k:
        raise ValueError(
            f"Country-clustered {estimator_name} SEs require N greater than model rank."
        )
    cluster_scores = np.vstack([
        score_obs[cluster_labels == cluster].sum(axis=0)
        for cluster in clusters
    ])
    meat = cluster_scores.T @ cluster_scores
    correction = (n_clusters / (n_clusters - 1)) * ((n - 1) / (n - k))
    cov = correction * (bread @ meat @ bread)
    return cov, n_clusters


def panel_lpm_two_way_fe(df, y_col, x_col, entity_col="country",
                         time_col="target_year", extra_cols=None, design_control_cols=None):
    """Two-way fixed-effects LPM, estimated by least squares on a binary outcome.

    Outcome is 1 if y_col > 0, otherwise 0; missing values are excluded.
    Country and year dummies, country-clustered covariance and cluster-t
    inference are identical to the original LPM implementation.
    """
    extra_cols = extra_cols or []
    design_control_cols = (FORECAST_TYPE_CONTROL_COLS if design_control_cols is None
                           else design_control_cols)
    # Main forecast-type terms already enter directly; also report any
    # newly added forecast-type/shock products in the detailed results.
    reported_extra_cols = extra_cols + [
        col for col in design_control_cols if col not in FORECAST_TYPE_CONTROL_COLS
    ]
    needed_cols = (
        [y_col, x_col, entity_col, time_col]
        + extra_cols + design_control_cols
    )
    d = df[needed_cols].dropna().copy()
    n_obs = len(d)
    entities = sorted(d[entity_col].unique())
    periods = sorted(d[time_col].unique())
    entity_dummies = pd.get_dummies(d[entity_col], prefix="ent", drop_first=True, dtype=float)
    time_dummies = pd.get_dummies(d[time_col], prefix="t", drop_first=True, dtype=float)
    X = pd.concat([
        pd.Series(1.0, index=d.index, name="const"),
        d[[x_col] + extra_cols + design_control_cols].astype(float),
        entity_dummies,
        time_dummies,
    ], axis=1)
    y = (d[y_col] > 0).astype(float).to_numpy()
    X_mat = X.values

    beta_hat, _, _, _ = np.linalg.lstsq(X_mat, y, rcond=None)
    y_hat = X_mat @ beta_hat
    resid = y - y_hat
    n, k = X_mat.shape

    bread = np.linalg.pinv(X_mat.T @ X_mat)
    score_obs = X_mat * resid[:, None]
    cov, n_clusters = _country_clustered_cov(
        bread, score_obs, d[entity_col].to_numpy(), "LPM"
    )
    se_all = np.sqrt(np.abs(np.diag(cov)))
    cluster_dof = n_clusters - 1

    def _coef_stats(col_name):
        idx = list(X.columns).index(col_name)
        b, s = beta_hat[idx], se_all[idx]
        t = b / s
        p = 2 * (1 - _stats.t.cdf(abs(t), cluster_dof))
        return {"beta": b, "se": s, "t_stat": t, "p_value": p}

    main = _coef_stats(x_col)
    extra = {col: _coef_stats(col) for col in reported_extra_cols}
    const_idx = list(X.columns).index("const")
    const_hat = beta_hat[const_idx]

    ss_res = resid @ resid
    ss_tot = ((y - y.mean()) ** 2).sum()
    r_squared = 1 - ss_res / ss_tot

    return {
        **main, "extra": extra,
        "const": const_hat, "r_squared": r_squared, "n_obs": n_obs,
        "n_entities": len(entities), "n_periods": len(periods),
        "n_clusters": n_clusters,
    }


def panel_cre_probit(df, y_col, x_col, entity_col="country",
                     time_col="target_year", extra_cols=None,
                     quadrature_points=20, design_control_cols=None):
    """Mundlak correlated-random-effects probit with a country intercept.

    Every substantive time-varying regressor in ``[x_col] + extra_cols`` is
    decomposed into its within-country deviation and country mean. The
    coefficient returned as ``beta`` is therefore beta_w. Coefficients in
    ``extra`` are likewise within coefficients, including gamma_w for an
    interaction term. ``between`` contains beta_B/gamma_B and the between
    coefficients of the controls. Forecast-type indicators and time fixed
    effects enter directly; they are design/time controls rather than the
    country-level exposures whose correlation with the random intercept is
    handled by the Mundlak means. Economic-control/shock products are
    formed before the decomposition. Forecast-type/shock products enter
    directly, like the forecast-type main effects; their coefficients
    are also returned in ``extra``.

    The country random intercept is integrated out by Gauss-Hermite
    quadrature. Standard errors use a country-clustered sandwich based on the
    integrated country likelihood scores, with the same finite-sample factor
    as the other estimators in this script. This robust covariance affects
    inference only; the Mundlak terms are what relax the conventional random-
    effects independence assumption.
    """
    from numpy.polynomial.hermite import hermgauss
    from scipy.optimize import minimize
    from scipy.special import logsumexp

    extra_cols = extra_cols or []
    design_control_cols = (FORECAST_TYPE_CONTROL_COLS if design_control_cols is None
                           else design_control_cols)
    # Main forecast-type terms already enter directly; also report any
    # newly added forecast-type/shock products in the detailed results.
    reported_extra_cols = extra_cols + [
        col for col in design_control_cols if col not in FORECAST_TYPE_CONTROL_COLS
    ]
    varying_cols = list(dict.fromkeys([x_col] + extra_cols))
    needed_cols = list(dict.fromkeys(
        [y_col, entity_col, time_col]
        + varying_cols + design_control_cols))
    d = df[needed_cols].dropna().copy().reset_index(drop=True)
    n_obs = len(d)
    entities = sorted(d[entity_col].unique())
    periods = sorted(d[time_col].unique())
    n_clusters = len(entities)
    if n_clusters < 2:
        raise ValueError(
            "Correlated-random-effects probit requires at least two countries.")

    y_arr = (d[y_col] > 0).astype(float).to_numpy()
    if np.unique(y_arr).size < 2:
        raise ValueError(
            "Correlated-random-effects probit requires both positive and "
            "non-positive growth-surprise observations.")

    # Explicit within-between (Mundlak) decomposition. Keeping the original
    # variable name for the deviation makes all existing result-writing code
    # read beta_w/gamma_w from the same keys it used previously.
    design_parts = [pd.Series(1.0, index=d.index, name="const")]
    between_names = {}
    for col in varying_cols:
        country_mean = d.groupby(entity_col)[col].transform("mean")
        within = (d[col] - country_mean).rename(col)
        if float(within.std(ddof=0)) < 1e-12:
            raise ValueError(
                f"CRE probit: '{col}' has no within-country variation in "
                "the complete-case estimation sample.")
        design_parts.append(within.astype(float))

        between_name = f"{col}__between"
        # A constant country mean is collinear with the intercept. This can
        # occur for design variables in a perfectly balanced panel; omit it
        # explicitly instead of relying on a pseudo-inverse silently.
        if float(country_mean.std(ddof=0)) >= 1e-12:
            design_parts.append(country_mean.rename(between_name).astype(float))
            between_names[col] = between_name
        else:
            between_names[col] = None

    if design_control_cols:
        design_parts.append(d[design_control_cols].astype(float))
    time_dummies = pd.get_dummies(
        d[time_col], prefix="t", drop_first=True, dtype=float)
    design_parts.append(time_dummies)
    X = pd.concat(design_parts, axis=1)
    X_mat = X.to_numpy(dtype=float)
    n_fixed = X_mat.shape[1]
    n_parameters = n_fixed + 1  # fixed coefficients plus log(sigma_country)
    if n_obs <= n_parameters:
        raise ValueError(
            "CRE probit requires more observations than estimated parameters.")

    rank = np.linalg.matrix_rank(X_mat)
    if rank < n_fixed:
        print(f"    [!] WARNING (CRE probit): design rank is {rank} but "
              f"contains {n_fixed} columns; coefficients may be weakly "
              "identified because of collinearity.")

    cluster_positions = [
        np.flatnonzero(d[entity_col].to_numpy() == entity)
        for entity in entities
    ]
    gh_nodes, gh_weights = hermgauss(quadrature_points)
    log_gh_weights = np.log(gh_weights) - 0.5 * np.log(np.pi)
    sqrt_two = np.sqrt(2.0)
    eps = 1e-12

    def _loglike_gradient(theta, return_cluster_scores=False):
        beta = theta[:n_fixed]
        sigma_country = np.exp(theta[-1])
        total_loglike = 0.0
        cluster_scores = []

        for positions in cluster_positions:
            Xi = X_mat[positions]
            yi = y_arr[positions]
            eta = (
                Xi @ beta
            )[:, None] + sqrt_two * sigma_country * gh_nodes[None, :]
            cdf = np.clip(_stats.norm.cdf(eta), eps, 1.0 - eps)
            pdf = _stats.norm.pdf(eta)
            conditional_ll = (
                yi[:, None] * np.log(cdf)
                + (1.0 - yi[:, None]) * np.log(1.0 - cdf)
            ).sum(axis=0)
            log_terms = log_gh_weights + conditional_ll
            country_ll = logsumexp(log_terms)
            posterior_weights = np.exp(log_terms - country_ll)

            score_eta = pdf * (
                yi[:, None] / cdf
                - (1.0 - yi[:, None]) / (1.0 - cdf))
            score_beta_by_node = Xi.T @ score_eta
            score_log_sigma_by_node = (
                score_eta
                * (sqrt_two * sigma_country * gh_nodes[None, :])
            ).sum(axis=0)
            score_by_node = np.vstack([
                score_beta_by_node, score_log_sigma_by_node[None, :]
            ])
            country_score = score_by_node @ posterior_weights
            total_loglike += country_ll
            cluster_scores.append(country_score)

        cluster_scores = np.vstack(cluster_scores)
        total_score = cluster_scores.sum(axis=0)
        if return_cluster_scores:
            return total_loglike, total_score, cluster_scores
        return total_loglike, total_score

    # Starting probability sets the intercept; a moderate initial country SD
    # avoids beginning exactly on the zero-variance boundary.
    theta0 = np.zeros(n_parameters)
    theta0[0] = _stats.norm.ppf(np.clip(y_arr.mean(), 0.02, 0.98))
    theta0[-1] = np.log(0.5)

    def _objective(theta):
        ll, score = _loglike_gradient(theta)
        return -ll, -score

    bounds = [(None, None)] * n_fixed + [(np.log(1e-4), np.log(20.0))]
    opt_result = minimize(
        _objective, theta0, jac=True, method="L-BFGS-B", bounds=bounds,
        options={"maxiter": 2000, "ftol": 1e-11, "gtol": 1e-7})
    if not opt_result.success:
        print(f"    [!] WARNING (CRE probit): optimizer did not report "
              f"success ({opt_result.message}); results may be unstable.")

    theta_hat = opt_result.x
    ll_full, _, cluster_scores = _loglike_gradient(
        theta_hat, return_cluster_scores=True)

    # Numerical observed-information matrix from the analytic score. This is
    # more reliable for the sandwich bread than the limited-memory optimizer's
    # internal Hessian approximation.
    observed_info = np.empty((n_parameters, n_parameters))
    for j in range(n_parameters):
        step = 1e-5 * (1.0 + abs(theta_hat[j]))
        plus = theta_hat.copy()
        minus = theta_hat.copy()
        plus[j] += step
        minus[j] -= step
        _, grad_plus = _objective(plus)
        _, grad_minus = _objective(minus)
        observed_info[:, j] = (grad_plus - grad_minus) / (2.0 * step)
    observed_info = 0.5 * (observed_info + observed_info.T)
    bread = np.linalg.pinv(observed_info)
    meat = cluster_scores.T @ cluster_scores
    correction = (
        (n_clusters / (n_clusters - 1))
        * ((n_obs - 1) / (n_obs - n_parameters)))
    covariance = correction * (bread @ meat @ bread)
    se_all = np.sqrt(np.abs(np.diag(covariance)))

    def _average_marginal_effect_stats(col_name):
        """Population-averaged marginal effect with delta-method inference.

        Integrating a normal country random intercept out of a probit gives
        Phi(X*b / sqrt(1 + sigma_country**2)). The derivative with respect to
        design column j is therefore

            phi(X*b / scale) * b_j / scale,

        averaged over the model's complete-case estimation sample. For an
        interaction column this is the average partial effect with respect to
        that reported interaction regressor. Its clustered standard error is
        obtained by applying the numerical delta method to the same robust
        covariance matrix used for the CRE-probit coefficients.
        """
        idx = list(X.columns).index(col_name)

        def _ame_at(theta):
            beta = theta[:n_fixed]
            sigma = np.exp(theta[-1])
            scale = np.sqrt(1.0 + sigma ** 2)
            marginal_index = (X_mat @ beta) / scale
            return float(
                np.mean(_stats.norm.pdf(marginal_index))
                * beta[idx] / scale)

        ame = _ame_at(theta_hat)
        gradient = np.empty(n_parameters)
        for j in range(n_parameters):
            step = 1e-5 * (1.0 + abs(theta_hat[j]))
            plus = theta_hat.copy()
            minus = theta_hat.copy()
            plus[j] += step
            minus[j] -= step
            gradient[j] = (_ame_at(plus) - _ame_at(minus)) / (2.0 * step)
        variance = float(gradient @ covariance @ gradient)
        standard_error = np.sqrt(max(variance, 0.0))
        z_stat = ame / standard_error if standard_error > 0 else np.nan
        p_value = (
            2.0 * (1.0 - _stats.norm.cdf(abs(z_stat)))
            if np.isfinite(z_stat) else np.nan)
        return {
            "effect": ame, "se": standard_error,
            "z_stat": z_stat, "p_value": p_value,
        }

    def _coef_stats(col_name):
        idx = list(X.columns).index(col_name)
        coefficient = theta_hat[idx]
        standard_error = se_all[idx]
        z_stat = (
            coefficient / standard_error if standard_error > 0 else np.nan)
        p_value = (
            2.0 * (1.0 - _stats.norm.cdf(abs(z_stat)))
            if np.isfinite(z_stat) else np.nan)
        return {
            "beta": coefficient, "se": standard_error,
            "z_stat": z_stat, "p_value": p_value,
            "ame": _average_marginal_effect_stats(col_name),
        }

    main = _coef_stats(x_col)
    extra = {col: _coef_stats(col) for col in reported_extra_cols}
    between = {
        col: (_coef_stats(name) if name is not None else {
            "beta": np.nan, "se": np.nan,
            "z_stat": np.nan, "p_value": np.nan,
        })
        for col, name in between_names.items()
    }

    p_bar = np.clip(y_arr.mean(), eps, 1.0 - eps)
    ll_null = (
        y_arr * np.log(p_bar) + (1.0 - y_arr) * np.log(1.0 - p_bar)
    ).sum()
    pseudo_r2 = 1.0 - ll_full / ll_null if ll_null != 0 else np.nan
    sigma_country = float(np.exp(theta_hat[-1]))

    return {
        **main,
        "extra": extra,
        "between": between,
        "random_effect_sd": sigma_country,
        "pseudo_r2": pseudo_r2,
        "log_likelihood": ll_full,
        "n_obs": n_obs,
        "n_entities": n_clusters,
        "n_periods": len(periods),
        "n_clusters": n_clusters,
        "quadrature_points": quadrature_points,
        "converged": bool(opt_result.success),
    }


def _standardize(series):
    """
    Z-score standardization (x - mean) / sd, per explicit instruction
    to include X and AboveMedian as standardized variables. Every enabled
    continuous control is standardized too. Dummy and interaction terms
    remain in their original 0/1 or product scale.
    """
    return (series - series.mean()) / series.std()


def _active_control_specs():
    """Return (raw column, standardized column) for enabled controls."""
    specs = []
    if INCLUDE_EXTENDED_SUPPORT_CONTROL:
        specs.append((EXTENDED_SUPPORT_CONTROL_RAW, EXTENDED_SUPPORT_CONTROL_STD))
    if INCLUDE_STATE_AID_CONTROL:
        specs.append((STATE_AID_CONTROL_RAW, STATE_AID_CONTROL_STD))
    if INCLUDE_TRADE_OPENNESS_CONTROL:
        specs.append((TRADE_OPENNESS_CONTROL_RAW, TRADE_OPENNESS_CONTROL_STD))
    return specs


def _prepare_regression_controls(df, required_model_cols):
    """Standardize enabled controls over the exact complete-case model sample."""
    specs = _active_control_specs()
    if not specs:
        return []

    raw_cols = [raw_col for raw_col, _ in specs]
    sample_cols = list(dict.fromkeys(required_model_cols + raw_cols + FORECAST_TYPE_CONTROL_COLS))
    complete_case = df[sample_cols].notna().all(axis=1)
    for raw_col, std_col in specs:
        df[std_col] = np.nan
        df.loc[complete_case, std_col] = _standardize(
            df.loc[complete_case, raw_col])
    return [std_col for _, std_col in specs]


def _prepare_model_control_terms(df, required_model_cols, interact_with_shock=False):
    """Return economic (Mundlak) and direct forecast-type model controls.

    Form products of the sample-standardized economic controls and the
    original forecast-type dummies with the outcome-year shock dummy.
    Do not standardize the products again. Only interaction models use
    the products, and only for controls that the user has enabled.
    """
    economic_cols = _prepare_regression_controls(df, required_model_cols)
    design_cols = list(FORECAST_TYPE_CONTROL_COLS)
    if interact_with_shock and INTERACT_CONTROLS_WITH_SHOCK:
        for cols in (economic_cols, design_cols):
            products = []
            for col in cols:
                product = f"{col}_x_shock"
                df[product] = df[col] * df["shock_year_dummy"]
                products.append(product)
            cols.extend(products)
    return economic_cols, design_cols


def _control_diagnostic_cols():
    """Raw inputs, timing fields, and standardized controls shown in data_regr."""
    cols = []
    if INCLUDE_EXTENDED_SUPPORT_CONTROL:
        cols.extend([
            "extended_support_m_eur", "extended_support_source_year",
            "extended_support_gdp_m_eur_lag1", "extended_support_gdp_source_year",
            EXTENDED_SUPPORT_CONTROL_RAW, EXTENDED_SUPPORT_CONTROL_STD,
        ])
    if INCLUDE_STATE_AID_CONTROL:
        cols.extend([
            "state_aid_m_eur", "state_aid_source_year",
            "gdp_m_eur_lag1", "gdp_source_year",
            STATE_AID_CONTROL_RAW, STATE_AID_CONTROL_STD,
        ])
    if INCLUDE_TRADE_OPENNESS_CONTROL:
        cols.extend([
            "trade_openness_source_year",
            TRADE_OPENNESS_CONTROL_RAW, TRADE_OPENNESS_CONTROL_STD,
        ])
    return cols


CONTROL_OUTPUT_SPECS = []
if INCLUDE_EXTENDED_SUPPORT_CONTROL:
    CONTROL_OUTPUT_SPECS.append((
        EXTENDED_SUPPORT_CONTROL_STD,
        ["psi (std Extended support(t)/GDP(t-1))", "SE(psi)", "p(psi)"],
    ))
if INCLUDE_STATE_AID_CONTROL:
    CONTROL_OUTPUT_SPECS.append((
        STATE_AID_CONTROL_STD,
        ["phi (std Aid(t)/GDP(t-1))", "SE(phi)", "p(phi)"],
    ))
if INCLUDE_TRADE_OPENNESS_CONTROL:
    CONTROL_OUTPUT_SPECS.append((
        TRADE_OPENNESS_CONTROL_STD,
        ["theta (std Trade openness(t-1))", "SE(theta)", "p(theta)"],
    ))

def _control_output_specs(interact_with_shock=False):
    specs = list(CONTROL_OUTPUT_SPECS)
    if interact_with_shock and INTERACT_CONTROLS_WITH_SHOCK:
        for col, headers in CONTROL_OUTPUT_SPECS:
            symbol = headers[0].split(" ", 1)[0] + "_shock"
            specs.append((f"{col}_x_shock", [
                f"{headers[0]} x shock", f"SE({symbol})", f"p({symbol})"
            ]))
        for col in FORECAST_TYPE_CONTROL_COLS:
            label = f"{col} x shock"
            specs.append((f"{col}_x_shock", [
                label, f"SE({label})", f"p({label})"
            ]))
    return specs


def _control_headers(interact_with_shock=False):
    return [header for _, headers in _control_output_specs(interact_with_shock)
            for header in headers]


def _write_control_results(ws, row_idx, next_col, result, interact_with_shock=False):
    """Write coefficients, clustered SEs and p-values, including shock products."""
    for std_col, _ in _control_output_specs(interact_with_shock):
        stats = result["extra"][std_col]
        ws.cell(row=row_idx, column=next_col, value=round(stats["beta"], 4))
        ws.cell(row=row_idx, column=next_col + 1, value=round(stats["se"], 4))
        ws.cell(row=row_idx, column=next_col + 2, value=round(stats["p_value"], 4))
        next_col += 3
    return next_col


control_equation_terms = []
if INCLUDE_EXTENDED_SUPPORT_CONTROL:
    control_equation_terms.append("psi*std[Extended support(t)/GDP(t-1)]")
if INCLUDE_STATE_AID_CONTROL:
    control_equation_terms.append("phi*std[Aid(t)/GDP(t-1)]")
if INCLUDE_TRADE_OPENNESS_CONTROL:
    control_equation_terms.append("theta*std[Trade openness(t-1)]")
CONTROL_EQUATION_TERM = (
    " + " + " + ".join(control_equation_terms)
    if control_equation_terms else ""
)

control_setting_parts = []
if INCLUDE_EXTENDED_SUPPORT_CONTROL:
    control_setting_parts.append(
        f"standardized extended support(t)/nominal GDP(t-1), columns C,D "
        f"(carry forward {EXTENDED_SUPPORT_FALLBACK_YEAR - 1} support / "
        f"{EXTENDED_SUPPORT_FALLBACK_YEAR - 2} GDP only when "
        f"{EXTENDED_SUPPORT_FALLBACK_YEAR} control is missing)")
if INCLUDE_STATE_AID_CONTROL:
    control_setting_parts.append("standardized Aid(t)/GDP(t-1)")
if INCLUDE_TRADE_OPENNESS_CONTROL:
    control_setting_parts.append("standardized trade openness(t-1)")
CONTROL_SETTING_NOTE = (
    "Enabled controls: " + " and ".join(control_setting_parts)
    + "; observations missing any enabled control are excluded."
    if control_setting_parts
    else "Controls OFF: no extended support, State Aid, or trade openness."
)

FORECAST_TYPE_EQUATION_TERM = (
    " + forecast-type FE[Autumn, horizon(t+1), Autumn*horizon(t+1)]"
    if INCLUDE_FORECAST_TYPE_FIXED_EFFECTS else ""
)
FORECAST_TYPE_SETTING_NOTE = (
    " Forecast-type fixed effects are ON: Autumn, horizon(t+1), and their "
    "interaction are included, with Spring/t as the reference category."
    if INCLUDE_FORECAST_TYPE_FIXED_EFFECTS
    else " Forecast-type fixed effects are OFF."
)


SHOCK_CONTROL_SETTING_NOTE = (
    " Models (2), (3), (5), (6) also include each enabled economic and "
    "forecast-type control multiplied by the shock-year dummy."
    if INTERACT_CONTROLS_WITH_SHOCK else
    " Models (2), (3), (5), (6) interact only the focal exposure with the shock dummy."
)


def _clean_var_label(label):
    """Strips both the "(data_..._full)" sheet-reference suffix and
    the ", ABOVE MEDIAN value" suffix from a regression spec's label,
    so all six models' results key into summary_table_results under
    the SAME 4 clean variable names, regardless of which of the three
    specifications (plain/interaction/above-median) produced the
    label."""
    return label.split(" (")[0].split(", ABOVE MEDIAN")[0]


def _academic_stars(p_value):
    """Standard academic significance stars from a coefficient's own
    p-value -- ***/**/* for p<0.01/0.05/0.10, "" otherwise. A DIFFERENT
    convention from the country-clustered share comparisons above (which
    use +/* for differences between displayed percentages, not a single
    coefficient's own p-value). The conventions remain separate because
    they answer different questions."""
    if p_value is None or (isinstance(p_value, float) and np.isnan(p_value)):
        return ""
    if p_value < 0.01:
        return "***"
    if p_value < 0.05:
        return "**"
    if p_value < 0.10:
        return "*"
    return ""


# var_label -> {model_number: (value, p_value)} -- filled in as each of
# the six regression tables below is built, then read out to construct
# the coefficient and average-marginal-effect panels of the compact table.
summary_table_results = {}
summary_table_ame_results = {}


regression_specs = [
    ("Previous-year ICT investment / GDP (data_ict_share_full)", merged_ict, "ict_share_gdp"),
    ("Previous-year AI/ICT-related HS exports / GDP (data_hs_export_share_full)", merged_hs, "hs_export_share_gdp"),
    ("Previous-year national vs. semiconductor index correlation (data_stock_corr_full)",
     merged_corr, "stock_semis_corr_annual"),
    ("Previous-year AI incoming investment share (data_ai_inv_share_full)",
     merged_ai_inv, "ai_inv_share"),
]

ws_data_regr = wb.create_sheet("data_regr")
data_regr_row = [1]  # mutable cursor (list so the helper can mutate it in place)


def write_regression_data_block(regression_number, label, df_src, x_col,
                                model_extras=None, diagnostic_cols=None,
                                design_control_cols=None):
    """Write the complete-case model sample and unstandardized diagnostic inputs.

    Both LPM and CRE use the binary outcome shown here. CRE constructs the
    country means/within deviations on this same sample inside its estimator.
    """
    model_extras = model_extras or []
    diagnostic_cols = diagnostic_cols or []
    design_control_cols = (FORECAST_TYPE_CONTROL_COLS if design_control_cols is None
                           else design_control_cols)
    required = list(dict.fromkeys(["country", "target_year", "growth_surprise", x_col]
                                  + model_extras + design_control_cols))
    cols = ["country", "target_year"]
    if INCLUDE_FORECAST_TYPE_FIXED_EFFECTS:
        cols += ["vintage_round", "horizon"] + design_control_cols
    if "explanatory_source_year" in df_src.columns:
        cols.append("explanatory_source_year")
    # Audit the common shock designation even in plain-X specifications
    # (a standalone shock main effect is absorbed by outcome-year FE).
    cols += ["growth_surprise", "positive_growth_surprise", x_col] + model_extras
    cols += ["shock_year_dummy"] + diagnostic_cols
    cols = list(dict.fromkeys(cols))
    d = df_src.dropna(subset=required).copy()
    required_rows = d[d["target_year"] == REQUIRED_ANALYSIS_YEAR]
    if required_rows.empty:
        raise ValueError(
            f"Regression {regression_number}: {label} has no complete-case "
            f"{REQUIRED_ANALYSIS_YEAR} observations; review the data/controls.")
    print(f"  [coverage {REQUIRED_ANALYSIS_YEAR}] Regression {regression_number}, "
          f"{label}: {len(required_rows)} observations, "
          f"{required_rows['country'].nunique()} countries; "
          f"{int(required_rows['shock_year_dummy'].sum())} shock observations.")
    d["positive_growth_surprise"] = (d["growth_surprise"] > 0).astype(int)
    d = d[cols]

    title_row = data_regr_row[0]
    ws_data_regr.cell(row=title_row, column=1,
                       value=f"Regression {regression_number}: {label}").font = Font(
        bold=True, size=12)
    header_row_d = title_row + 1
    for col_idx, col_name in enumerate(cols, start=1):
        ws_data_regr.cell(row=header_row_d, column=col_idx, value=col_name).font = bold

    for row_offset, row in enumerate(d.itertuples(index=False), start=1):
        r = header_row_d + row_offset
        for col_idx, val in enumerate(row, start=1):
            ws_data_regr.cell(row=r, column=col_idx, value=val)

    data_regr_row[0] = header_row_d + len(d) + 2  # +1 header consumed, +2 blank separator
    return len(d)


ws_data_regr.column_dimensions["A"].width = 45
from openpyxl.utils import get_column_letter
for col_idx in range(2, 32):
    ws_data_regr.column_dimensions[get_column_letter(col_idx)].width = 19
chart_data_row = 30  # fixed early start row -- charts now come FIRST

# --- Bar charts + interaction (line) plots, reproducing the HORIZONTAL
# staging layout the user built by hand in Excel on top of an earlier
# version of this script's output (confirmed by inspecting that
# file's actual chart XML: categories/series run ACROSS a row, e.g.
# summary!$E$31:$F$31 for categories, not down a column like this
# script originally used) -- this version matches that layout exactly,
# plus adds the Previous-year AI incoming investment share block (not present in
# that manually-built example) for consistency with every other
# section of this sheet, and adds the interaction (line) plots below,
# which were not built by hand.
#
# All staging values are PLAIN PYTHON NUMBERS (not formulas) -- a
# prior version used live formulas here, which chained through OTHER
# uncached formula cells (the "share positive surprises" cells
# themselves) and left charts blank in the raw, un-recalculated file
# every user actually gets (confirmed from a live run: 0 of the
# intended charts survived when built on that formula chain). Reading
# straight from the already-computed cluster_props/yrs_props
# dictionaries sidesteps that entirely.
def _safe_share(x, n):
    """x successes out of n -- None (a genuinely blank cell) if n=0,
    matching this project's existing "n/a" handling elsewhere."""
    return (x / n) if n else None


ict_cluster_props, ict_yrs_props = all_props["Previous-year ICT investment / GDP"]

variable_chart_specs = [
    ("Previous-year ICT investment / GDP", "ICT/AI invest / GDP", "ICT/AI invest / GDP"),
    ("Previous-year AI/ICT-related HS exports / GDP", "ICT/AI exports / GDP", "ICT/AI exports / GDP"),
    ("Previous-year national vs. semiconductor index correlation", "SOX correl", "SOX correl"),
    ("Previous-year AI incoming investment share", "AI equity inv", "AI equity inv"),
]
ws_summary.cell(row=chart_data_row, column=1,
                 value="Chart data (LIVE formulas referencing the summary blocks below "
                       "-- see the comment above row 28)").font = Font(bold=True, italic=True)

# --- Chart 1 data: "full sample" comparison, all years vs. shock
# years -- columns A-C, ONE row, using the ICT/GDP sample as before.
# Available country-years may differ across explanatory variables.
full_row = chart_data_row + 2
ws_summary.cell(row=full_row, column=1, value="Full sample (ICT/GDP)")
ws_summary.cell(row=full_row, column=2, value="All years - full")
ws_summary.cell(row=full_row, column=3, value="Shock years - full")
full_data_row = full_row + 1
ws_summary.cell(row=full_data_row, column=1, value="Share positive surprises")
# LIVE FORMULAS throughout this whole staging table, per explicit
# instruction -- referencing each variable's own "share positive
# surprises" cells (B/C/D/F/G/H at that variable's own header_row+1).
# HONESTY NOTE, kept from an earlier version of this comment: a
# formula referencing ANOTHER formula cell (e.g. B13 is itself
# "=COUNTIF(...)/COUNT(...)") has no cached value in the raw,
# un-recalculated file every user actually gets until Excel fully
# recalculates once -- confirmed earlier in this project to leave
# charts appearing blank until that first recalculation. This is now
# accepted deliberately across the whole table (not just rows 61-67
# as an earlier, narrower version of this script did), per explicit
# instruction; open and save the file once in Excel (or run the
# mandatory recalc step) before relying on the charts looking right.
ict_header_row = block_header_rows["Previous-year ICT investment / GDP"]
ict_data_row = ict_header_row + 1
ws_summary.cell(row=full_data_row, column=2, value=f"=B{ict_data_row}")
ws_summary.cell(row=full_data_row, column=3, value=f"=F{ict_data_row}")
for c in (2, 3):
    ws_summary.cell(row=full_data_row, column=c).number_format = "0%"

# --- Charts 2-5 data: one 4-column block per variable (label col +
# All-years col + Shock-years col + 1 blank separator col), starting
# at column D, H, L, P -- matching the 4-column spacing the manually-
# built example used (D-F used, G blank; H-J used, K blank; etc.).
lowhigh_block_starts = [4, 8, 12, 16]  # D, H, L, P (1-indexed column numbers)
lowhigh_row_map = {}  # var_label -> (header_col, row_all, row_shock)
header_row_for_blocks = chart_data_row + 5
for var_idx, ((var_label, low_label, high_label), block_start_col) in enumerate(
        zip(variable_chart_specs, lowhigh_block_starts)):
    cp, yp = all_props[var_label]
    label_col = block_start_col
    all_col = block_start_col + 1
    shock_col = block_start_col + 2

    ws_summary.cell(row=header_row_for_blocks, column=all_col, value="All years").font = bold
    ws_summary.cell(row=header_row_for_blocks, column=shock_col, value="Shock years").font = bold

    low_row = header_row_for_blocks + 1
    ws_summary.cell(row=low_row, column=label_col, value=f"Low {low_label}")
    high_row = header_row_for_blocks + 2
    ws_summary.cell(row=high_row, column=label_col, value=f"High {high_label}")

    # LIVE FORMULAS for every variable now (not just ICT), per
    # explicit instruction -- see the comment above full_data_row.
    var_data_row = block_header_rows[var_label] + 1
    ws_summary.cell(row=low_row, column=all_col, value=f"=C{var_data_row}")
    ws_summary.cell(row=low_row, column=shock_col, value=f"=G{var_data_row}")
    ws_summary.cell(row=high_row, column=all_col, value=f"=D{var_data_row}")
    ws_summary.cell(row=high_row, column=shock_col, value=f"=H{var_data_row}")

    for r in (low_row, high_row):
        for c in (all_col, shock_col):
            ws_summary.cell(row=r, column=c).number_format = "0%"

    lowhigh_row_map[var_label] = (header_row_for_blocks, low_row, high_row,
                                   label_col, all_col, shock_col)


def build_bar_chart_horizontal(title, cats_ref, series_specs, y_title, x_title):
    """series_specs: list of (values_ref, series_name, color_hex) --
    series_name may be a plain string (literal series label) OR an
    openpyxl Reference (a LIVE cell reference for the series legend
    text, e.g. pointing at D36) -- a Reference is rendered as a
    strRef so the legend updates automatically if that cell's text
    ever changes, instead of being baked in as a fixed string."""
    chart = BarChart()
    chart.type = "col"
    chart.title = title
    chart.style = 10
    # NOTE: axis titles intentionally NOT set here, per explicit
    # instruction to remove all axis titles from these charts.
    # Explicit axis position/visibility -- confirmed necessary from the
    # earlier scatter-chart investigation in this project: openpyxl
    # does not reliably default the category axis to "b" (bottom) on
    # its own, and a chart with an ambiguous/undeclared axis position
    # can render with missing tick labels.
    chart.x_axis.axPos = "b"
    chart.y_axis.axPos = "l"
    chart.x_axis.delete = False
    chart.y_axis.delete = False
    chart.y_axis.scaling.min = 0
    chart.y_axis.scaling.max = 1
    chart.height = 7
    chart.width = 11
    for values_ref, name, color in series_specs:
        chart.add_data(values_ref, titles_from_data=False, from_rows=True)
        s = chart.series[-1]
        if isinstance(name, str):
            s.tx = openpyxl.chart.series.SeriesLabel(v=name)
        else:
            s.tx = openpyxl.chart.series.SeriesLabel(
                strRef=openpyxl.chart.data_source.StrRef(f=str(name)))
        s.graphicalProperties.solidFill = color
    chart.set_categories(cats_ref)
    return chart


def build_line_chart_horizontal(title, cats_ref, series_specs, y_title, x_title,
                                 point_stars=None):
    """
    series_specs: list of (values_ref, series_name, color_hex).
    point_stars: optional list of significance-star strings ("***"/
    "**"/"*"/""), one per category point (same length/order as
    cats_ref).

    HONESTY NOTE: an earlier version tried to show these as per-point
    CUSTOM DATA LABEL TEXT (DataLabel.tx) -- confirmed, by inspecting
    openpyxl's own DataLabel class directly, that this attribute does
    not exist in this openpyxl version's schema at all (only txPr,
    text FORMATTING, is supported; there is no tx, text CONTENT,
    override) -- so it was silently dropped and never appeared in the
    saved file's XML, verified directly. This version instead appends
    the stars to the CATEGORY axis label text itself (e.g. "Shock
    years ***"), which IS reliably rendered, since it uses the
    already-working category-reference mechanism rather than a
    per-point label override.
    """
    chart = LineChart()
    # NOTE: no chart.title assigned here, per explicit instruction --
    # the interaction plots are deliberately untitled (matching the
    # reviewed reference workbook's own chart6-9.xml, each confirmed
    # to have <c:autoTitleDeleted val="1"/> and no <c:title> element).
    # "title" is still accepted as a parameter (for the call sites'
    # own bookkeeping/potential future use) but intentionally unused
    # here. The bar charts built by build_bar_chart_horizontal() above
    # are a SEPARATE function and keep their own titles unchanged.
    chart.style = 12
    # NOTE: axis titles intentionally NOT set here either, per
    # explicit instruction to remove all axis titles from these
    # charts (matching the bar-chart change above).
    chart.x_axis.axPos = "b"
    chart.y_axis.axPos = "l"
    chart.x_axis.delete = False
    chart.y_axis.delete = False
    chart.y_axis.scaling.min = 0
    chart.y_axis.scaling.max = 1
    chart.height = 7
    chart.width = 11
    for values_ref, name, color in series_specs:
        chart.add_data(values_ref, titles_from_data=False, from_rows=True)
        s = chart.series[-1]
        if isinstance(name, str):
            s.tx = openpyxl.chart.series.SeriesLabel(v=name)
        else:
            s.tx = openpyxl.chart.series.SeriesLabel(
                strRef=openpyxl.chart.data_source.StrRef(f=str(name)))
        s.graphicalProperties.line.solidFill = color
        s.graphicalProperties.line.width = 25000
        s.marker = Marker(symbol="circle", size=7)
        s.marker.graphicalProperties = GraphicalProperties(solidFill=color)
        s.smooth = False
    chart.set_categories(cats_ref)
    return chart


chart_anchor_row = header_row_for_blocks + 5

# Chart 1: full-sample comparison (one series, two categories in a row)
full_cats = Reference(ws_summary, min_col=2, max_col=3, min_row=full_row, max_row=full_row)
full_vals = Reference(ws_summary, min_col=2, max_col=3, min_row=full_data_row, max_row=full_data_row)
chart1 = build_bar_chart_horizontal(
    "Share positive surprises: all years vs. shock years (ICT/GDP sample)",
    full_cats, [(full_vals, "ICT/GDP sample", "4472C4")],
    "Share of positive surprises", "Period")
ws_summary.add_chart(chart1, f"A{chart_anchor_row}")

# Charts 2-5: one per variable, two series (Low/High) each spanning a
# row of 2 values (All years, Shock years).
bar_chart_anchor_cols = ["D", "I", "P", "Y"]
for i, (var_label, low_label, high_label) in enumerate(variable_chart_specs):
    header_row_b, low_row, high_row, label_col, all_col, shock_col = lowhigh_row_map[var_label]
    cats = Reference(ws_summary, min_col=all_col, max_col=shock_col,
                      min_row=header_row_b, max_row=header_row_b)
    low_vals = Reference(ws_summary, min_col=all_col, max_col=shock_col,
                          min_row=low_row, max_row=low_row)
    high_vals = Reference(ws_summary, min_col=all_col, max_col=shock_col,
                           min_row=high_row, max_row=high_row)
    # Legend text now refers LIVE to the label cells themselves (e.g.
    # D36/D37), per explicit instruction -- NOT a plain string copy of
    # their text, so the legend stays in sync if that cell is ever
    # edited directly in Excel afterward.
    low_label_ref = Reference(ws_summary, min_col=label_col, max_col=label_col,
                               min_row=low_row, max_row=low_row)
    high_label_ref = Reference(ws_summary, min_col=label_col, max_col=label_col,
                                min_row=high_row, max_row=high_row)
    chart = build_bar_chart_horizontal(
        f"Share positive surprises: {var_label}", cats,
        [(low_vals, low_label_ref, "BDD7EE"), (high_vals, high_label_ref, "4472C4")],
        "Share of positive surprises", "Period")
    ws_summary.add_chart(chart, f"{bar_chart_anchor_cols[i]}{chart_anchor_row}")

# --- Interaction (line) plots, directly below the bar charts -- same
# staging data, plotted as two lines (Low/High) across the two
# periods. CONVERGING lines = the X effect shrinks in shock years;
# DIVERGING lines = it strengthens (the visual test discussed in chat
# for whether "high X" amplifies positive surprises specifically
# during shocks). Each point is annotated with significance stars at
# the 1%/5%/10% level. The annotations reuse the country-clustered
# tests already computed for the D/H header cells.
line_anchor_row = chart_anchor_row + 16
for i, (var_label, low_label, high_label) in enumerate(variable_chart_specs):
    header_row_b, low_row, high_row, label_col, all_col, shock_col = lowhigh_row_map[var_label]

    tests = all_share_tests[var_label]
    # Same-time (within-period) above-vs-below comparison, symbol="*"
    # -- an overall "is there a Low/High gap at all, at this point"
    # indicator, shown once per point (shared by both lines, since
    # both are annotated on the shared x-axis category text).
    all_years_stars = tests["D_within"]["marker"]
    shock_years_stars = tests["H_within"]["marker"]
    # HORIZONTAL (same-colour-dot) comparison, symbol="+": does the
    # Low line's shock-years point differ significantly from its OWN
    # all-years point, and likewise for the High line -- this is the
    # exact same country-clustered tests already computed for the G/H
    # header-cell "+" markers above, reused here per-line.
    low_horizontal_plus = tests["G_across"]["marker"]
    high_horizontal_plus = tests["H_across"]["marker"]

    # Dedicated category row for the INTERACTION PLOT specifically
    # (its own row, not shared with the bar chart's categories above),
    # with significance stars appended directly to the category text
    # itself -- e.g. "Shock years *** (Low+++ High++)". This is
    # deliberately NOT implemented via per-point DataLabel text
    # overrides: confirmed, by inspecting openpyxl's own DataLabel
    # class directly, that this openpyxl version's DataLabel schema
    # has NO "tx" (text content) attribute at all (only "txPr", text
    # formatting) -- any such override is silently dropped and never
    # appears in the saved file's XML (verified directly against a
    # real saved file). The category-label approach below uses the
    # already-reliable category-reference mechanism instead. Since
    # Low and High SHARE one x-axis category point per period, their
    # separate "+" markers are combined into one label, tagged by
    # series so they stay distinguishable.
    interaction_cat_row = header_row_b + 3
    ws_summary.cell(row=interaction_cat_row, column=all_col,
                     value=f"All years {all_years_stars}".strip())
    shock_label_parts = ["Shock years"]
    if shock_years_stars:
        shock_label_parts.append(shock_years_stars)
    horiz_bits = []
    if low_horizontal_plus:
        horiz_bits.append(f"Low{low_horizontal_plus}")
    if high_horizontal_plus:
        horiz_bits.append(f"High{high_horizontal_plus}")
    if horiz_bits:
        shock_label_parts.append(f"({' '.join(horiz_bits)})")
    ws_summary.cell(row=interaction_cat_row, column=shock_col,
                     value=" ".join(shock_label_parts))
    interaction_cats = Reference(ws_summary, min_col=all_col, max_col=shock_col,
                                  min_row=interaction_cat_row, max_row=interaction_cat_row)

    low_vals = Reference(ws_summary, min_col=all_col, max_col=shock_col,
                          min_row=low_row, max_row=low_row)
    high_vals = Reference(ws_summary, min_col=all_col, max_col=shock_col,
                           min_row=high_row, max_row=high_row)
    # Legend text refers LIVE to the same D36/D37-style label cells,
    # per explicit instruction -- same mechanism as the bar charts
    # above.
    low_label_ref = Reference(ws_summary, min_col=label_col, max_col=label_col,
                               min_row=low_row, max_row=low_row)
    high_label_ref = Reference(ws_summary, min_col=label_col, max_col=label_col,
                                min_row=high_row, max_row=high_row)

    chart = build_line_chart_horizontal(
        f"Interaction plot: {var_label}", interaction_cats,
        [(low_vals, low_label_ref, "BDD7EE"), (high_vals, high_label_ref, "4472C4")],
        "Share of positive surprises", "Period")
    anchor_col = bar_chart_anchor_cols[i]
    ws_summary.add_chart(chart, f"{anchor_col}{line_anchor_row}")

# --- Explanatory notes below the interaction charts, explaining what
# they show and how to read them.
notes_row = line_anchor_row + 16
notes = [
    "How to read the interaction plots above:",
    "Each plot shows two lines -- \"Low\" (below-median) and \"High\" "
    "(above-median) countries for that explanatory variable -- with "
    "their share of positive growth surprises plotted at two points: "
    f"\"All years\" (the full sample) and \"Shock years\" ({SHOCK_YEARS_LABEL}).",
    "PARALLEL lines mean the Low/High gap is roughly the same size in "
    "both periods -- i.e. the explanatory variable's effect does NOT "
    "change during shocks.",
    "DIVERGING lines (further apart at \"Shock years\" than at \"All "
    "years\") mean the High group's advantage over Low STRENGTHENS "
    "specifically during shocks.",
    "CONVERGING lines (closer together, or crossing, at \"Shock years\") "
    "mean the advantage SHRINKS or reverses during shocks.",
    "Significance markers: * on the shared axis label test whether Low "
    "and High differ at that SAME point (see the legend at row 28); "
    "+ markers next to \"Low\"/\"High\" in the \"Shock years\" label test "
    "whether THAT line's own shock-years point differs from its own "
    "all-years point (the horizontal, same-colour-line comparison).",
]
for offset, line in enumerate(notes):
    cell = ws_summary.cell(row=notes_row + offset, column=1, value=line)
    cell.font = Font(bold=True, size=10) if offset == 0 else Font(italic=True, size=9)
charts_end_row = notes_row + len(notes)

# --- Binary outcome model specifications, shared by LPM and CRE.
reg_start_row = charts_end_row + 3
ws_summary.cell(row=reg_start_row, column=1,
    value="Two binary-outcome panel models: LPM and Mundlak CRE probit. "
          "Outcome is 1(growth_surprise > 0); each focal X is observed in t-1. "
          "2026 realized growth is the provisional Jan-Sep 2026 vs Jan-Sep 2025 rate. "
          f"Shock years: {SHOCK_YEARS_LIST_TEXT}. "
          + CONTROL_SETTING_NOTE + FORECAST_TYPE_SETTING_NOTE + SHOCK_CONTROL_SETTING_NOTE
).font = Font(italic=True, size=9, color="800000")
for col_letter in "BCDEFGHIJKLMNO":
    ws_summary.column_dimensions[col_letter].width = 18
SHOCK_YEARS_SET = set(SHOCK_YEARS)
interaction_specs = list(regression_specs)
above_median_specs = [
    ("Previous-year ICT investment / GDP, ABOVE MEDIAN value (data_ict_share_full)", merged_ict, "ict_share_gdp"),
    ("Previous-year AI/ICT-related HS exports / GDP, ABOVE MEDIAN value (data_hs_export_share_full)",
     merged_hs, "hs_export_share_gdp"),
    ("Previous-year national vs. semiconductor index correlation, ABOVE MEDIAN value "
     "(data_stock_corr_full)", merged_corr, "stock_semis_corr_annual"),
    ("Previous-year AI incoming investment share, ABOVE MEDIAN value (data_ai_inv_share_full)",
     merged_ai_inv, "ai_inv_share"),
]


# --- Correlated-random-effects (Mundlak) PROBIT versions of all three
# specifications. Country means absorb correlation between persistent
# country heterogeneity and the time-varying exposures/controls; a country
# random intercept is integrated out by Gauss-Hermite quadrature. The
# coefficients of interest are beta_w and, where present, gamma_w.
probit_primary_start_row = reg_start_row + 2
ws_summary.cell(
    row=probit_primary_start_row, column=1,
    value="CORRELATED RANDOM-EFFECTS PROBIT (Mundlak): "
          "P(growth_surprise > 0), with country random intercept, time FE, "
          "within-country X and interaction terms, and their country means"
).font = Font(bold=True, size=12)
ws_summary.cell(
    row=probit_primary_start_row + 1, column=1,
    value="(beta_w is the within-country exposure coefficient; gamma_w is the "
          "additional within-country slope in shock years. Country means of X, "
          "interactions, and enabled controls implement the Mundlak correction, "
          "relaxing the conventional random-effects assumption that the country "
          "effect is uncorrelated with those regressors.)"
).font = Font(italic=True, size=9)

probit_primary_spec_groups = [
    ("Plain X", regression_specs, None),
    ("X + shock-year interaction", interaction_specs, "interaction"),
    ("Above-median value + interaction", above_median_specs, "above_x_shock"),
]

probit_primary_current_row = probit_primary_start_row + 3
for group_label, specs, interaction_col_name in probit_primary_spec_groups:
    ws_summary.cell(row=probit_primary_current_row, column=1, value=group_label).font = Font(
        bold=True, size=10, italic=True)
    probit_primary_header_row = probit_primary_current_row + 1
    if interaction_col_name is None:
        probit_primary_headers = (
            ["Explanatory variable", "beta_w (within X)", "SE(beta_w)",
             "z(beta_w)", "p(beta_w)", "beta_B (country mean X)",
             "SE(beta_B)", "p(beta_B)"]
            + _control_headers(interaction_col_name is not None)
            + ["Pseudo R-sq", "N (obs)", "SD(country random effect)"])
    else:
        probit_primary_headers = (
            ["Explanatory variable", "beta_w (within X)", "SE(beta_w)",
             "p(beta_w)", f"gamma_w ({interaction_col_name})",
             "SE(gamma_w)", "p(gamma_w)", "beta_B (country mean X)",
             "SE(beta_B)", "p(beta_B)",
             f"gamma_B (country mean {interaction_col_name})",
             "SE(gamma_B)", "p(gamma_B)"]
            + _control_headers(interaction_col_name is not None)
            + ["Pseudo R-sq", "N (obs)", "SD(country random effect)"])
    for col_idx, h in enumerate(probit_primary_headers, start=1):
        ws_summary.cell(row=probit_primary_header_row, column=col_idx, value=h).font = bold
        if col_idx > 13:
            ws_summary.column_dimensions[get_column_letter(col_idx)].width = 20

    for offset, (label, df_src, x_col) in enumerate(specs):
        df_src = df_src.copy()
        df_src["growth_surprise"] = (df_src["realized_growth_annual_pct"]
                                      - df_src["forecast_growth_annual_pct"])
        row_idx = probit_primary_header_row + 1 + offset

        if interaction_col_name is None:
            x_col_std = x_col + "_std"
            df_src[x_col_std] = _standardize(df_src[x_col])
            control_cols, design_cols = _prepare_model_control_terms(
                df_src, ["growth_surprise", x_col_std])
            result = panel_cre_probit(
                df_src, "growth_surprise", x_col_std,
                extra_cols=control_cols, design_control_cols=design_cols)
            n_audit = write_regression_data_block(
                4, label, df_src, x_col_std, model_extras=control_cols,
                design_control_cols=design_cols, diagnostic_cols=[x_col] + _control_diagnostic_cols())
            assert n_audit == result["n_obs"]
            ws_summary.cell(row=row_idx, column=1, value=label)
            ws_summary.cell(row=row_idx, column=2, value=round(result["beta"], 4))
            ws_summary.cell(row=row_idx, column=3, value=round(result["se"], 4))
            ws_summary.cell(row=row_idx, column=4, value=round(result["z_stat"], 3))
            ws_summary.cell(row=row_idx, column=5, value=round(result["p_value"], 4))
            beta_between = result["between"][x_col_std]
            ws_summary.cell(row=row_idx, column=6,
                            value=round(beta_between["beta"], 4))
            ws_summary.cell(row=row_idx, column=7,
                            value=round(beta_between["se"], 4))
            ws_summary.cell(row=row_idx, column=8,
                            value=round(beta_between["p_value"], 4))
            next_col = _write_control_results(ws_summary, row_idx, 9, result)
            ws_summary.cell(row=row_idx, column=next_col, value=round(result["pseudo_r2"], 4))
            ws_summary.cell(row=row_idx, column=next_col + 1, value=result["n_obs"])
            ws_summary.cell(row=row_idx, column=next_col + 2,
                            value=round(result["random_effect_sd"], 4))
            print(f"  CRE probit ({group_label}, {label}): beta_w={result['beta']:.4f} "
                  f"(p={result['p_value']:.4f}), N={result['n_obs']}")
            summary_table_results.setdefault(_clean_var_label(label), {})[4] = (
                result["beta"], result["p_value"])
            summary_table_ame_results.setdefault(
                _clean_var_label(label), {})[4] = (
                    result["ame"]["effect"], result["ame"]["p_value"])
        elif interaction_col_name == "interaction":
            x_col_std = x_col + "_std"
            df_src[x_col_std] = _standardize(df_src[x_col])
            df_src["interaction"] = df_src[x_col_std] * df_src["shock_year_dummy"]
            control_cols, design_cols = _prepare_model_control_terms(
                df_src, ["growth_surprise", x_col_std, "interaction"],
                interact_with_shock=True)
            result = panel_cre_probit(
                df_src, "growth_surprise", x_col_std,
                extra_cols=["interaction"] + control_cols, design_control_cols=design_cols)
            n_audit = write_regression_data_block(
                5, label, df_src, x_col_std, model_extras=["interaction"] + control_cols,
                design_control_cols=design_cols, diagnostic_cols=[x_col, "shock_year_dummy"] + _control_diagnostic_cols())
            assert n_audit == result["n_obs"]
            gamma = result["extra"]["interaction"]
            ws_summary.cell(row=row_idx, column=1, value=label)
            ws_summary.cell(row=row_idx, column=2, value=round(result["beta"], 4))
            ws_summary.cell(row=row_idx, column=3, value=round(result["se"], 4))
            ws_summary.cell(row=row_idx, column=4, value=round(result["p_value"], 4))
            ws_summary.cell(row=row_idx, column=5, value=round(gamma["beta"], 4))
            ws_summary.cell(row=row_idx, column=6, value=round(gamma["se"], 4))
            ws_summary.cell(row=row_idx, column=7, value=round(gamma["p_value"], 4))
            beta_between = result["between"][x_col_std]
            gamma_between = result["between"]["interaction"]
            ws_summary.cell(row=row_idx, column=8,
                            value=round(beta_between["beta"], 4))
            ws_summary.cell(row=row_idx, column=9,
                            value=round(beta_between["se"], 4))
            ws_summary.cell(row=row_idx, column=10,
                            value=round(beta_between["p_value"], 4))
            ws_summary.cell(row=row_idx, column=11,
                            value=round(gamma_between["beta"], 4))
            ws_summary.cell(row=row_idx, column=12,
                            value=round(gamma_between["se"], 4))
            ws_summary.cell(row=row_idx, column=13,
                            value=round(gamma_between["p_value"], 4))
            next_col = _write_control_results(ws_summary, row_idx, 14, result, interact_with_shock=True)
            ws_summary.cell(row=row_idx, column=next_col, value=round(result["pseudo_r2"], 4))
            ws_summary.cell(row=row_idx, column=next_col + 1, value=result["n_obs"])
            ws_summary.cell(row=row_idx, column=next_col + 2,
                            value=round(result["random_effect_sd"], 4))
            print(f"  CRE probit ({group_label}, {label}): beta_w={result['beta']:.4f} "
                  f"(p={result['p_value']:.4f}), gamma_w={gamma['beta']:.4f} "
                  f"(p={gamma['p_value']:.4f}), N={result['n_obs']}")
            summary_table_results.setdefault(_clean_var_label(label), {})[5] = (
                gamma["beta"], gamma["p_value"])
            summary_table_ame_results.setdefault(
                _clean_var_label(label), {})[5] = (
                    gamma["ame"]["effect"], gamma["ame"]["p_value"])
        else:  # above_x_shock
            median_val = df_src[x_col].dropna().median()
            # Above-median magnitude, matching LPM model (3): X's own
            # value above the median, zero otherwise, standardized after construction.
            df_src["above_median_raw"] = np.where(
                df_src[x_col].isna(), np.nan,
                np.where(df_src[x_col] > median_val, df_src[x_col], 0.0))
            df_src["above_median"] = _standardize(df_src["above_median_raw"])
            df_src["above_x_shock"] = df_src["above_median"] * df_src["shock_year_dummy"]
            control_cols, design_cols = _prepare_model_control_terms(
                df_src, ["growth_surprise", "above_median", "above_x_shock"],
                interact_with_shock=True)
            result = panel_cre_probit(
                df_src, "growth_surprise", "above_median",
                extra_cols=["above_x_shock"] + control_cols, design_control_cols=design_cols)
            n_audit = write_regression_data_block(
                6, label, df_src, "above_median", model_extras=["above_x_shock"] + control_cols,
                design_control_cols=design_cols, diagnostic_cols=[x_col, "above_median_raw", "shock_year_dummy"] + _control_diagnostic_cols())
            assert n_audit == result["n_obs"]
            gamma = result["extra"]["above_x_shock"]
            ws_summary.cell(row=row_idx, column=1, value=label)
            ws_summary.cell(row=row_idx, column=2, value=round(result["beta"], 4))
            ws_summary.cell(row=row_idx, column=3, value=round(result["se"], 4))
            ws_summary.cell(row=row_idx, column=4, value=round(result["p_value"], 4))
            ws_summary.cell(row=row_idx, column=5, value=round(gamma["beta"], 4))
            ws_summary.cell(row=row_idx, column=6, value=round(gamma["se"], 4))
            ws_summary.cell(row=row_idx, column=7, value=round(gamma["p_value"], 4))
            beta_between = result["between"]["above_median"]
            gamma_between = result["between"]["above_x_shock"]
            ws_summary.cell(row=row_idx, column=8,
                            value=round(beta_between["beta"], 4))
            ws_summary.cell(row=row_idx, column=9,
                            value=round(beta_between["se"], 4))
            ws_summary.cell(row=row_idx, column=10,
                            value=round(beta_between["p_value"], 4))
            ws_summary.cell(row=row_idx, column=11,
                            value=round(gamma_between["beta"], 4))
            ws_summary.cell(row=row_idx, column=12,
                            value=round(gamma_between["se"], 4))
            ws_summary.cell(row=row_idx, column=13,
                            value=round(gamma_between["p_value"], 4))
            next_col = _write_control_results(ws_summary, row_idx, 14, result, interact_with_shock=True)
            ws_summary.cell(row=row_idx, column=next_col, value=round(result["pseudo_r2"], 4))
            ws_summary.cell(row=row_idx, column=next_col + 1, value=result["n_obs"])
            ws_summary.cell(row=row_idx, column=next_col + 2,
                            value=round(result["random_effect_sd"], 4))
            print(f"  CRE probit ({group_label}, {label}): beta_w={result['beta']:.4f} "
                  f"(p={result['p_value']:.4f}), gamma_w={gamma['beta']:.4f} "
                  f"(p={gamma['p_value']:.4f}), N={result['n_obs']}, median={median_val:.4f}")
            summary_table_results.setdefault(_clean_var_label(label), {})[6] = (
                gamma["beta"], gamma["p_value"])
            summary_table_ame_results.setdefault(
                _clean_var_label(label), {})[6] = (
                    gamma["ame"]["effect"], gamma["ame"]["p_value"])

    probit_primary_current_row = probit_primary_header_row + len(specs) + 3

# Estimate the LPM specifications once here so their coefficients are
# available to the compact table below. The cached results are written as
# detailed tables below the compact summary.
lpm_spec_groups = [
    ("Plain X", regression_specs, None),
    ("X + shock-year interaction", interaction_specs, "interaction"),
    ("Above-median value + interaction", above_median_specs, "above_x_shock"),
]
lpm_cached_results = []

for group_label, specs, interaction_col_name in lpm_spec_groups:
    for label, df_src, x_col in specs:
        df_model = df_src.copy()
        df_model["growth_surprise"] = (
            df_model["realized_growth_annual_pct"]
            - df_model["forecast_growth_annual_pct"])
        median_val = None

        if interaction_col_name is None:
            focal_col = x_col + "_std"
            df_model[focal_col] = _standardize(df_model[x_col])
            control_cols, design_cols = _prepare_model_control_terms(
                df_model, ["growth_surprise", focal_col])
            extra_model_cols = control_cols
            summary_model_number = 1
            summary_stat_col = focal_col
        elif interaction_col_name == "interaction":
            focal_col = x_col + "_std"
            df_model[focal_col] = _standardize(df_model[x_col])
            df_model["interaction"] = (
                df_model[focal_col] * df_model["shock_year_dummy"])
            control_cols, design_cols = _prepare_model_control_terms(
                df_model, ["growth_surprise", focal_col, "interaction"],
                interact_with_shock=True)
            extra_model_cols = ["interaction"] + control_cols
            summary_model_number = 2
            summary_stat_col = "interaction"
        else:
            median_val = df_model[x_col].dropna().median()
            df_model["above_median_raw"] = np.where(
                df_model[x_col].isna(), np.nan,
                np.where(df_model[x_col] > median_val,
                         df_model[x_col], 0.0))
            df_model["above_median"] = _standardize(
                df_model["above_median_raw"])
            df_model["above_x_shock"] = (
                df_model["above_median"] * df_model["shock_year_dummy"])
            focal_col = "above_median"
            control_cols, design_cols = _prepare_model_control_terms(
                df_model, ["growth_surprise", "above_median", "above_x_shock"],
                interact_with_shock=True)
            extra_model_cols = ["above_x_shock"] + control_cols
            summary_model_number = 3
            summary_stat_col = "above_x_shock"

        result = panel_lpm_two_way_fe(
            df_model, "growth_surprise", focal_col,
            extra_cols=extra_model_cols, design_control_cols=design_cols)
        audit_diagnostics = [x_col] + _control_diagnostic_cols()
        if interaction_col_name is not None:
            audit_diagnostics.append("shock_year_dummy")
        if interaction_col_name == "above_x_shock":
            audit_diagnostics.append("above_median_raw")
        n_audit = write_regression_data_block(
            summary_model_number, label, df_model, focal_col,
            model_extras=extra_model_cols, diagnostic_cols=audit_diagnostics,
            design_control_cols=design_cols)
        assert n_audit == result["n_obs"]
        selected_stats = (
            result if summary_stat_col == focal_col
            else result["extra"][summary_stat_col])
        summary_table_results.setdefault(
            _clean_var_label(label), {})[summary_model_number] = (
                selected_stats["beta"], selected_stats["p_value"])
        # In a linear probability model, the average marginal effect of a
        # regressor is exactly its estimated coefficient.
        summary_table_ame_results.setdefault(
            _clean_var_label(label), {})[summary_model_number] = (
                selected_stats["beta"], selected_stats["p_value"])
        lpm_cached_results.append({
            "group_label": group_label,
            "interaction_col_name": interaction_col_name,
            "label": label,
            "result": result,
            "median_val": median_val,
        })

# --- Academic-style summary table, below the CRE output:
# rows = the 4 explanatory variables. Columns B:G show the six requested
# coefficients and columns H:M show the corresponding average marginal
# effects. Models (1)-(3) are LPM; models (4)-(6) are CRE probit.
# Layout matches the reviewed reference workbook exactly: model-number
# row centred, a second "beta"/"gamma" sub-header row (italic, centred)
# identifying which coefficient each column shows, one blank row before
# the data rows, and centred coefficient cells.
model_labels = {
    1: "(1)", 2: "(2)", 3: "(3)", 4: "(4)", 5: "(5)", 6: "(6)",
}
model_estimator = {
    1: "LPM", 2: "LPM", 3: "LPM",
    4: "CRE Probit", 5: "CRE Probit", 6: "CRE Probit",
}
model_coef_kind = {
    1: "beta", 2: "gamma", 3: "gamma",
    4: "beta_w", 5: "gamma_w", 6: "gamma_w",
}
model_ame_kind = {
    1: "AME(beta)", 2: "AME(gamma)", 3: "AME(gamma)",
    4: "AME(beta_w)", 5: "AME(gamma_w)", 6: "AME(gamma_w)",
}
center_align = Alignment(horizontal="center")
from openpyxl.styles import Side, Border
bottom_border = Border(bottom=Side(style="thin"))

summary_table_start_row = probit_primary_current_row + 2
white_fill = PatternFill(start_color="FFFFFFFF", end_color="FFFFFFFF", fill_type="solid")

ws_summary.cell(row=summary_table_start_row, column=1,
                 value="Regression results").font = Font(
    bold=True, size=12)

panel_title_row = summary_table_start_row + 1
ws_summary.merge_cells(
    start_row=panel_title_row, start_column=2,
    end_row=panel_title_row, end_column=7)
coef_panel_title = ws_summary.cell(
    row=panel_title_row, column=2, value="Estimated coefficients")
coef_panel_title.font = bold
coef_panel_title.alignment = center_align
ws_summary.merge_cells(
    start_row=panel_title_row, start_column=8,
    end_row=panel_title_row, end_column=13)
ame_panel_title = ws_summary.cell(
    row=panel_title_row, column=8, value="Average marginal effects")
ame_panel_title.font = bold
ame_panel_title.alignment = center_align

table_header_row = summary_table_start_row + 2
ws_summary.cell(row=table_header_row, column=1, value="").font = bold
for model_num in range(1, 7):
    cell = ws_summary.cell(row=table_header_row, column=1 + model_num,
                            value=model_labels[model_num])
    cell.font = bold
    cell.alignment = center_align
    ame_cell = ws_summary.cell(
        row=table_header_row, column=7 + model_num,
        value=model_labels[model_num])
    ame_cell.font = bold
    ame_cell.alignment = center_align

# Row identifying each column's estimator (LPM vs. CRE probit), between
# the model-number row and the beta/gamma row.
estimator_row = table_header_row + 1
for model_num in range(1, 7):
    cell = ws_summary.cell(row=estimator_row, column=1 + model_num,
                            value=model_estimator[model_num])
    cell.font = bold
    cell.alignment = center_align
    ame_cell = ws_summary.cell(
        row=estimator_row, column=7 + model_num,
        value=model_estimator[model_num])
    ame_cell.font = bold
    ame_cell.alignment = center_align

subheader_row = estimator_row + 2
for model_num in range(1, 7):
    cell = ws_summary.cell(row=subheader_row, column=1 + model_num,
                            value=model_coef_kind[model_num])
    cell.font = Font(italic=True, size=11)
    cell.alignment = center_align
    cell.border = bottom_border
    ame_cell = ws_summary.cell(
        row=subheader_row, column=7 + model_num,
        value=model_ame_kind[model_num])
    ame_cell.font = Font(italic=True, size=11)
    ame_cell.alignment = center_align
    ame_cell.border = bottom_border
ws_summary.cell(row=subheader_row, column=1).border = bottom_border

# Row order and display names, per explicit instruction, matching the
# reviewed reference workbook exactly -- NOT the order regression_specs
# itself lists these four variables in (that order stays ICT/Export/
# stock_corr/ai_inv, unchanged, everywhere else in this script; only
# THIS table's display order/names differ).
table_display_names = [
    ("Previous-year ICT investment / GDP", "ICT/AI-related investment / GDP"),
    ("Previous-year AI incoming investment share", "Equity investments in AI"),
    ("Previous-year AI/ICT-related HS exports / GDP", "ICT/AI-related exports / GDP"),
    ("Previous-year national vs. semiconductor index correlation", "Correlation semiconductor index"),
]
data_first_row = subheader_row + 2
for row_offset, (internal_label, display_label) in enumerate(table_display_names):
    row_idx = data_first_row + row_offset
    is_last_row = (row_offset == len(table_display_names) - 1)
    label_cell = ws_summary.cell(row=row_idx, column=1, value=display_label)
    if is_last_row:
        label_cell.border = bottom_border
    coefs_for_var = summary_table_results.get(internal_label, {})
    ames_for_var = summary_table_ame_results.get(internal_label, {})
    for model_num in range(1, 7):
        coef_p = coefs_for_var.get(model_num)
        cell = ws_summary.cell(row=row_idx, column=1 + model_num)
        cell.alignment = center_align
        if is_last_row:
            cell.border = bottom_border
        if coef_p is None:
            cell.value = "n/a"
        else:
            coef_val, p_val = coef_p
            stars = _academic_stars(p_val)
            # 2 decimals (was 4), per explicit instruction, matching the
            # reviewed reference workbook.
            cell.value = f"{coef_val:.2f}{stars}"

        ame_p = ames_for_var.get(model_num)
        ame_cell = ws_summary.cell(
            row=row_idx, column=7 + model_num)
        ame_cell.alignment = center_align
        if is_last_row:
            ame_cell.border = bottom_border
        if ame_p is None:
            ame_cell.value = "n/a"
        else:
            ame_val, ame_p_value = ame_p
            ame_stars = _academic_stars(ame_p_value)
            ame_cell.value = f"{ame_val:.2f}{ame_stars}"

table_note_row = data_first_row + len(table_display_names) + 1
note_lines = [
    "Note: Models (1)-(3) are LPM and models (4)-(6) are CRE probit. Columns B-G "
    "report coefficients; columns H-M report the corresponding average marginal "
    "effects (AMEs). Significance: * p<0.10, ** p<0.05, *** p<0.01.",
    "(1) LPM, plain X: 1(growth_surprise > 0) = const + country FE + time FE + beta*X"
    + CONTROL_EQUATION_TERM + FORECAST_TYPE_EQUATION_TERM + ".",
    "(2) LPM, X + shock-year interaction: adds gamma*(X*shock_year_dummy) to (1); "
    "gamma is the ADDITIONAL effect of X specifically during shock years.",
    ("     All enabled controls also enter multiplied by shock_year_dummy."
     if INTERACT_CONTROLS_WITH_SHOCK else
     "     Enabled controls retain their non-interacted main effects only."),
    "     The standalone shock dummy is collinear with the year fixed effects.",
    # Split across two lines, same reasoning/layout as (1) below: this
    # note is noticeably longer than the others (266 characters as one
    # line) and was wrapping/overflowing awkwardly as a single line.
    "(3) LPM, above-median value + interaction: same as (2), but X is replaced "
    "by a variable equal to X's own value where X is above its overall median, "
    "and 0 otherwise (NOT a binary indicator);",
    "     gamma is that above-median magnitude's additional effect during shock years.",
    # Split across two lines (matching the reviewed reference workbook's
    # own rows 154-155) -- this one note is noticeably longer than the
    # others and was wrapping/overflowing awkwardly as a single line.
    "(4) CRE PROBIT, plain X: same binary outcome and substantive regressors as LPM "
    "model (1), but with a normal-CDF link, a country random intercept, time fixed "
    "effects, and Mundlak country means of all time-varying regressors.",
    "(5) CRE PROBIT, X + shock-year interaction: CRE-probit counterpart of (2).",
    "(6) CRE PROBIT, above-median value + interaction: CRE-probit counterpart of (3).",
    "     Models (4)-(6) report beta_w for the plain-X model and gamma_w for the "
    "interaction models: these are the WITHIN-country coefficients. Corresponding "
    "between-country coefficients are shown only in the detailed CRE-probit output.",
    "AME inference: an LPM AME equals its coefficient. CRE-probit AMEs integrate over "
    "the estimated country random-effect distribution and average the resulting partial "
    "effects over the complete-case estimation sample.",
    "     CRE-probit AME standard errors and p-values use the delta method with the same "
    "country-clustered covariance matrix. For interaction models, the displayed AME is "
    "the average partial effect of the reported within interaction regressor.",
    "Standard errors in every LPM and CRE-probit regression are COUNTRY-CLUSTERED "
    "sandwich standard errors, equivalent to Stata's vce(cluster country_id).",
    "     This allows arbitrary heteroskedasticity and dependence among observations "
    "within the same country; inference assumes independence across countries. The "
    "same finite-sample cluster correction is used for both model families.",
    "     LPM p-values use a t distribution with number-of-countries minus one degrees "
    "of freedom; CRE probit reports cluster-robust z tests.",
    "Timing: each focal explanatory variable X is the country's observed value in t-1 "
    "for an outcome in year t; missing t-1 values are excluded from the relevant "
    "chart, test, and regression.",
    "     AboveMedian_raw is constructed from that same t-1 explanatory value, and "
    "shock interactions multiply the lagged exposure by the outcome-year shock dummy. "
    + CONTROL_SETTING_NOTE + FORECAST_TYPE_SETTING_NOTE + SHOCK_CONTROL_SETTING_NOTE
    + " Control coefficients psi, phi and theta are not included in the compact "
      "Regression results table.",
    # Explanatory note on standardization, per explicit instruction --
    # split across several lines, same wrapping reasoning as the notes
    # above.
    "Explanatory variables are STANDARDIZED (z-score), the dependent variable is NOT: "
    "both LPM and CRE probit use the unstandardized binary indicator 1(growth_surprise > 0); "
    "X and AboveMedian are each",
    "     standardized before entering the regression (mean 0, SD 1) -- but "
    "shock_year_dummy and the interaction terms themselves (X*shock_year_dummy, "
    "AboveMedian*shock_year_dummy) are NOT separately standardized, since they are",
    "     dummy/product terms, not the continuous explanatory variables the "
    "standardization was requested for. Each enabled control is standardized over "
    "the exact complete-case sample used by that regression.",
    "     The detailed tables report psi, SE(psi), and p(psi) for extended support, "
    "phi for State Aid and theta for previous-year trade openness when enabled.",
    ("     In the interaction models the detailed tables also report control-shock "
     "coefficients, clustered SEs and p-values."
     if INTERACT_CONTROLS_WITH_SHOCK else
     "     No control-shock terms are estimated when the option is OFF."),
    ("     CRE decomposes economic-control shock products into within deviations "
     "and country means; forecast-type terms and their shock products enter directly."
     if INTERACT_CONTROLS_WITH_SHOCK else
     "     CRE decomposes enabled economic controls into within deviations "
     "and country means; forecast-type terms enter directly."),
    "For LPM (models 1-3): beta, or gamma for an interaction term, is the change in "
    "the probability of a positive surprise associated with a one-unit increase in its "
    "reported regressor; multiply the coefficient by 100 for percentage points.",
    "For CRE PROBIT (models 4-6): beta_w and gamma_w describe WITHIN-country changes "
    "on the underlying latent index, but NOT directly changes in the predicted "
    "PROBABILITY of a positive surprise -- because of the normal (Gaussian) link function,",
    "     you cannot get the change in probability simply by reading off beta: a "
    "one-standard-deviation increase in X is associated with an increase in the "
    "predicted probability of a positive surprise of some number of percentage",
    "     points, but that number is NOT beta itself, and it is NOT constant -- it "
    "depends on the STARTING VALUES of all the covariates (the marginal effect of X "
    "on probability varies along the normal CDF curve, largest near p=0.5 and",
    "     smaller near p=0 or p=1). The AME panel supplies the sample-average probability "
    "effect after integrating over the country random effect; multiply an AME by 100 "
    "to express it in percentage points.",
]
for offset, line in enumerate(note_lines):
    cell = ws_summary.cell(row=table_note_row + offset, column=1, value=line)
    cell.font = Font(italic=True, size=9)

# White background across the ENTIRE table (title row through the last
# note line, columns A-M), matching the reviewed reference workbook --
# applied as a final pass over the whole range rather than per-cell
# above, so no cell in this section is accidentally missed.
table_last_row = table_note_row + len(note_lines) - 1
for r in range(summary_table_start_row, table_last_row + 1):
    for c in range(1, 14):
        ws_summary.cell(row=r, column=c).fill = white_fill

# --- Detailed LPM versions of all three binary-outcome specifications,
# written below the compact table. Least squares with country/year fixed effects.
# Coefficients are changes in probability units; e.g. 0.05 equals 5 percentage
# points. Inference uses country-clustered t tests with G-1 degrees of freedom.
lpm_start_row = table_last_row + 3
ws_summary.cell(
    row=lpm_start_row, column=1,
    value="LINEAR PROBABILITY MODEL (LPM): analogous binary-outcome specifications "
          "estimated by OLS with country and time fixed effects"
).font = Font(bold=True, size=12)
ws_summary.cell(
    row=lpm_start_row + 1, column=1,
    value="(dependent variable = 1 if growth_surprise > 0, otherwise 0; "
          "coefficients are probability changes, so 0.05 equals 5 percentage points; "
          "country-clustered standard errors and cluster-t p-values)"
).font = Font(italic=True, size=9)

lpm_current_row = lpm_start_row + 3
for group_label, _, interaction_col_name in lpm_spec_groups:
    ws_summary.cell(row=lpm_current_row, column=1, value=group_label).font = Font(
        bold=True, size=10, italic=True)
    lpm_header_row = lpm_current_row + 1
    if interaction_col_name is None:
        lpm_headers = (
            ["Explanatory variable", "beta (X)", "SE(beta)", "t(beta)", "p(beta)"]
            + _control_headers(interaction_col_name is not None) + ["R-squared", "N (obs)"])
    else:
        lpm_headers = (
            ["Explanatory variable", "beta (X)", "SE(beta)", "p(beta)",
             f"gamma ({interaction_col_name})", "SE(gamma)", "p(gamma)"]
            + _control_headers(interaction_col_name is not None) + ["R-squared", "N (obs)"])
    for col_idx, header in enumerate(lpm_headers, start=1):
        ws_summary.cell(
            row=lpm_header_row, column=col_idx, value=header).font = bold

    group_results = [
        cached for cached in lpm_cached_results
        if cached["group_label"] == group_label
    ]
    for offset, cached in enumerate(group_results):
        row_idx = lpm_header_row + 1 + offset
        label = cached["label"]
        result = cached["result"]
        ws_summary.cell(row=row_idx, column=1, value=label)

        if interaction_col_name is None:
            ws_summary.cell(row=row_idx, column=2, value=round(result["beta"], 4))
            ws_summary.cell(row=row_idx, column=3, value=round(result["se"], 4))
            ws_summary.cell(row=row_idx, column=4, value=round(result["t_stat"], 3))
            ws_summary.cell(row=row_idx, column=5, value=round(result["p_value"], 4))
            next_col = _write_control_results(ws_summary, row_idx, 6, result)
            detail = ""
        else:
            gamma_col = (
                "interaction" if interaction_col_name == "interaction"
                else "above_x_shock")
            gamma = result["extra"][gamma_col]
            ws_summary.cell(row=row_idx, column=2, value=round(result["beta"], 4))
            ws_summary.cell(row=row_idx, column=3, value=round(result["se"], 4))
            ws_summary.cell(row=row_idx, column=4, value=round(result["p_value"], 4))
            ws_summary.cell(row=row_idx, column=5, value=round(gamma["beta"], 4))
            ws_summary.cell(row=row_idx, column=6, value=round(gamma["se"], 4))
            ws_summary.cell(row=row_idx, column=7, value=round(gamma["p_value"], 4))
            next_col = _write_control_results(ws_summary, row_idx, 8, result, interact_with_shock=True)
            detail = (f", gamma={gamma['beta']:.4f} "
                      f"(p={gamma['p_value']:.4f})")

        ws_summary.cell(
            row=row_idx, column=next_col,
            value=round(result["r_squared"], 4))
        ws_summary.cell(
            row=row_idx, column=next_col + 1, value=result["n_obs"])
        median_detail = (
            f", median={cached['median_val']:.4f}"
            if cached["median_val"] is not None else "")
        print(f"  LPM ({group_label}, {label}): beta={result['beta']:.4f} "
              f"(p={result['p_value']:.4f}){detail}, N={result['n_obs']}"
              f"{median_detail}")

    lpm_current_row = lpm_header_row + len(group_results) + 3

# --- Move "data_regr" to right after "summary" in the sheet tab order,
# per explicit instruction -- it's currently created mid-script (after
# all the per-variable data/chart sheets already exist), so its natural
# creation-order position is much later; this repositions it without
# touching any of those other sheets' own order relative to each other.
summary_idx = wb.sheetnames.index("summary")
data_regr_idx = wb.sheetnames.index("data_regr")
wb.move_sheet("data_regr", offset=(summary_idx + 1) - data_regr_idx)

wb.save(OUTPUT_FILE)
print(f"Saved {OUTPUT_FILE}")


# --- MANDATORY recalculation step ---
# openpyxl writes formulas (growth_surprise_pct, and every CORREL/COUNT
# in correlation_summary) WITHOUT a cached result, and each chart's OWN
# embedded copy of its plotted points (numCache) is built from whatever
# was in those cells at save time -- i.e. empty. This is why a chart
# can still look wrong even after Excel recalculates the plain cell
# values on open: the chart's own cached points need refreshing too.
#
# This step below (Claude's sandbox-only LibreOffice helper) does that
# automatically WHEN THIS SCRIPT RUNS INSIDE CLAUDE -- but that helper
# does not exist on a normal machine, so on your own computer this
# block will harmlessly do nothing (caught below), and you instead
# need the ONE manual step described in the printed message.
import subprocess
recalc_script = "/mnt/skills/public/xlsx/scripts/recalc.py"
try:
    result = subprocess.run(
        ["python3", recalc_script, str(OUTPUT_FILE)],
        capture_output=True, text=True, timeout=60,
    )
    print(result.stdout)
    if result.returncode != 0:
        raise RuntimeError(result.stderr)
except (FileNotFoundError, RuntimeError, subprocess.TimeoutExpired):
    print("\n" + "=" * 70)
    print("IMPORTANT -- one manual step still needed (this recalculation")
    print("helper only exists inside Claude's own sandbox, not here):")
    print(f"  1. Open {OUTPUT_FILE} in Excel.")
    print("  2. Press Ctrl+S once (or just make any edit and undo it) --")
    print("     this forces Excel to recompute every formula AND rebuild")
    print("     every chart's own cached data points.")
    print("Without this step, growth_surprise_pct and every correlation")
    print("cell read back as blank, and every chart plots nothing/garbage")
    print("until you do it -- this is the most likely cause of 'weird'")
    print("chart output.")
    print("=" * 70)
