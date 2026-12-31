"""Descriptive analysis and binary-outcome panel regressions for GDP growth surprises.

OUTPUT: summary_20, summary_10, data_regr, source_data, robust_high_low,
robust_beta, robust_gamma1, robust_gamma2, shocks_beta, shocks_gamma1, shocks_gamma2,
summary_20_wild, summary_10_wild.
The two summary sheets use identical analysis and layout: the main
20-country panel and the separately specified 10-country panel.
All descriptive tests, medians, standardization, LPM/CRE estimations,
and AMEs are computed independently for each sample. Each summary has
nine charts, LPM at row 77, CRE at row 149 and the compact results table.
The 10-country source and regression observations are appended to
separate labelled sections of source_data and data_regr, respectively;
each summary's live formulas refer to its own source observations.
The six leave-one-out robustness sheets continue to use only the main
(20-country) sample. A seventh robustness sheet, robust_high_low, reports
the joint high-/low-exposure LPM and formal gamma_H - gamma_L and
beta_H - beta_L tests for each of the four exposures in both country panels.
The country-omission robust_* sheets contain four leave-one-country-out
charts and their data, omitting every country in the main panel once, in
alphabetical ISO-2 order (20 deletion estimates plus the full sample).
robust_beta reports beta in model (1), robust_gamma1 reports the
shock-interaction gamma in model (2), and robust_gamma2 reports the
above-median/shock-interaction gamma in model (3). All use country-clustered
95% t confidence intervals and the corresponding model's controls, fixed
effects and standardization. Model (3) recalculates its median cutoff
after each country is removed. The three shocks_* sheets repeat these
tests leaving out one configured shock outcome year at a time (all countries
and forecast vintages/horizons for that outcome year). The coefficients are
beta for model (1) and the shock-interaction gamma for models (2)/(3).
All remaining shock years retain their original shock designation. The
2026 full-sample coverage requirement does not prevent omitting 2026 in
its dedicated robustness test. Every robustness chart also includes a
leftmost Full sample point, showing the corresponding unrestricted LPM
coefficient and its own country-clustered 95% t confidence interval. The
dashed horizontal line continues to indicate that same coefficient.

JOINT HIGH-/LOW-EXPOSURE ROBUSTNESS (robust_high_low):
  X_H = X(t-1) / sd(X) if X(t-1) > its median, otherwise 0.
  X_L = X(t-1) / sd(X) if X(t-1) <= its median, otherwise 0.
  The same pooled median and original-X standard deviation are computed
  separately for each exposure and country panel, before control exclusions
  as in the main LPM's exposure preparation. Both components use the SAME
  scale, so their slopes are directly comparable. Repeated forecast rows
  retain the same weights as in the main models.
  LPM: S = country FE + year FE + beta_H*X_H + beta_L*X_L
           + gamma_H*X_H*D + gamma_L*X_L*D + enabled controls + error.
  Control/shock products follow INTERACT_CONTROLS_WITH_SHOCK as in model (2).
  Test H0: gamma_H - gamma_L = 0 and H0: beta_H - beta_L = 0 separately,
  using the full country-clustered covariance (including each pair's
  covariance) and t(G-1) inference. Both contrasts are reported together
  in the beta table (rows 8-16) and gamma table (rows 18-26). A non-estimable
  difference is explicitly flagged, never imputed.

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
All original output uses country-clustered standard errors and the enabled
controls below. The two rightmost summary_*_wild sheets use the exact same
fitted coefficients, samples, controls and descriptive tests, but report
wild-cluster-bootstrap standard errors (SD of bootstrap draws) and
two-sided studentized empirical bootstrap p-values/stars for all six models.
LPM: unrestricted wild residual bootstrap (exact OLS resample estimates).
CRE probit: one-step wild score bootstrap based on the integrated country
likelihood scores and fixed observed information, following the score
bootstrap principle of Kline and Santos (2012)
(working paper: https://www.nber.org/papers/w16127, doi:10.3386/w16127). CRE AMEs use their
linearized gradients with the same score draws. This is not a full nonlinear
refit or a null-imposed restricted bootstrap. With only 10 or 20 clusters,
bootstrap inference is still approximate. The ordinary summaries and
existing robustness tests stay unchanged.
By default, (2)/(3)/(5)/(6) also interact every enabled economic control
and forecast-type indicator with the outcome-year shock dummy. Their
main effects remain included. The standalone shock dummy is absorbed by
year fixed effects; (1)/(4) retain the original non-interacted controls.
In CRE, economic-control products enter as within deviations and
country means of the products; forecast-type products enter directly.
The workbook retains summary bar/interaction charts and
country-clustered binary share comparisons; these are not additional
panel model specifications.

FOCAL EXPOSURES: AI/ICT investment uses ai_data.xlsx ict_inv!J
(ict_share_gdp, investment / GDP), and AI/ICT exports uses hs_export!M
(share_gdp, renamed hs_export_share_gdp internally). All descriptive
analyses and all six model specifications use these existing ratios
directly, lagged one year as before. No extra GDP division, percentage
conversion, or fallback to the old non-GDP ratios is applied. Missing
or non-finite GDP ratios are excluded. The denominator in the updated
data collector is the annual sum of quarterly real GDP from sheet gdp.

2026 EXTENSION: the outcome year 2026 is required in full-sample
analyses and in all six model specifications. Its realization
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
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.marker import Marker
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.chart.data_source import (
    AxDataSource, StrRef, StrData, StrVal, NumDataSource, NumRef, NumData, NumVal,
)
from openpyxl.chart.error_bar import ErrorBars
from openpyxl.chart.layout import Layout, ManualLayout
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
OUTPUT_FILE = DATA_DIR / "outcomes.xlsx"


# ----------------------------------------------------------------------
# USER OPTION: Country panel
# ----------------------------------------------------------------------
# Main panel (summary_20 and all robustness sheets).
# Use uppercase ISO-2 country codes. The separate summary_10 sample
# is defined below; source data are loaded for the union of both panels,
# then restricted to each panel before its analyses.
PANEL_COUNTRIES = [
    "AT", "BE", "CY", "DE", "EE", "ES", "FI", "FR", "GR", "HR",
    "IE", "IT", "LT", "LU", "LV", "MT", "NL", "PT", "SI", "SK",
]


# ----------------------------------------------------------------------
# USER OPTION: Separate 10-country comparison panel (summary_10)
# ----------------------------------------------------------------------
SUMMARY_10_COUNTRIES = ["AT", "BE", "DE", "ES", "FI", "FR", "IE", "IT", "NL", "PT"]

# Load the union; neither summary's analyses use the other panel's rows.
LOAD_COUNTRIES = list(dict.fromkeys(PANEL_COUNTRIES + SUMMARY_10_COUNTRIES))


# ----------------------------------------------------------------------
# Countries omitted one at a time in the LPM robustness test
# ----------------------------------------------------------------------
# Always omit every country in the main panel once, in alphabetical
# ISO-2 order. Automatically follows any user changes to PANEL_COUNTRIES.
ROBUSTNESS_OMIT_COUNTRIES = sorted(PANEL_COUNTRIES)


# ----------------------------------------------------------------------
# USER OPTION: Shock years
# ----------------------------------------------------------------------
# Edit this one line to change the years used for the shock-year charts,
# bivariate comparisons, interaction terms in all regressions, and the
# leave-one-shock-year-out robustness tests.
SHOCK_YEARS = [2020, 2022, 2025, 2026]

# Required year in the full-sample, shock-year and regression samples.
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

# ----------------------------------------------------------------------
# USER OPTIONS: Wild-cluster-bootstrap summary sheets
# ----------------------------------------------------------------------
# A reproducible unrestricted bootstrap with one independent multiplier per
# country, shared across every observation of that country. Webb six-point
# symmetric weights are used for both panels, including the 10-country one.
WILD_BOOTSTRAP_REPS = 9999
WILD_BOOTSTRAP_SEED = 20261230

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


def restrict_to_country_panel(df, source_name):
    """Load only the union of the two summary panels."""
    if "country" not in df.columns:
        raise ValueError(
            f"{source_name}: expected a 'country' column for panel filtering; "
            f"actual columns are {list(df.columns)}")

    filtered = df[df["country"].isin(LOAD_COUNTRIES)].copy()
    available = set(filtered["country"].dropna().astype(str).unique())
    missing = [country for country in LOAD_COUNTRIES if country not in available]
    if missing:
        print(f"  [!] {source_name}: no observations for requested "
              f"country code(s) {missing}.")
    if filtered.empty:
        raise ValueError(
            f"{source_name}: none of LOAD_COUNTRIES={LOAD_COUNTRIES} "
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

if (len(SUMMARY_10_COUNTRIES) != 10 or len(set(SUMMARY_10_COUNTRIES)) != 10
        or any(not isinstance(c, str) or len(c) != 2 or c != c.upper()
               for c in SUMMARY_10_COUNTRIES)):
    raise ValueError("SUMMARY_10_COUNTRIES must contain ten distinct uppercase ISO-2 codes.")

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
    # consistently from median splits,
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

def check_required_year_coverage(merged, focal_col, label, panel_countries):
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
    missing_countries = sorted(set(panel_countries) - set(regression["country"]))
    print(f"  [coverage {REQUIRED_ANALYSIS_YEAR}] {label}: "
          f"{len(descriptive)} descriptive rows ({descriptive['country'].nunique()} countries), "
          f"{len(current_year)} current-year forecasts, "
          f"{len(regression)} complete-case regression rows "
          f"({regression['country'].nunique()} countries).")
    if missing_countries:
        print(f"  [!] {label}: {REQUIRED_ANALYSIS_YEAR} regression data missing for "
              f"{missing_countries}.")


# Shared display labels for every workbook sheet and chart. The underlying
# input columns and regression variables retain their original identifiers.
EXPOSURE_LABELS = {
    "ict_share_gdp": "AI/ICT investment",
    "ai_inv_share": "AI capital investment",
    "hs_export_share_gdp": "AI/ICT exports",
    "stock_semis_corr_annual": "Semiconductor stock correlation",
}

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

# Shared model/worksheet formatting imports and styles.
from openpyxl.utils import get_column_letter

bold = Font(bold=True)

# --- Binary-outcome panel models: LPM and Mundlak CRE probit.
# Both use country-clustered sandwich inference.
from scipy import stats as _stats


def _country_clustered_cov(bread, score_obs, cluster_labels, estimator_name,
                           model_rank=None):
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
    if model_rank is not None:
        k = model_rank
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


def _webb_wild_weights(n_clusters, reps=None, seed=None):
    """Webb's symmetric six-point distribution, E(w)=0 and E(w^2)=1."""
    reps = WILD_BOOTSTRAP_REPS if reps is None else int(reps)
    seed = WILD_BOOTSTRAP_SEED if seed is None else int(seed)
    if n_clusters < 2 or reps < 2:
        raise ValueError("Wild bootstrap requires at least two clusters and draws.")
    support = np.array([-np.sqrt(1.5), -1.0, -np.sqrt(0.5),
                        np.sqrt(0.5), 1.0, np.sqrt(1.5)])
    return np.random.default_rng(seed).choice(support, size=(reps, n_clusters))


def _wild_draws(bread, cluster_scores):
    """One weight per cluster per draw; fixed-Hessian parameter increments.

    In a linear model these equal exactly the OLS coefficient increments
    from y* = X beta_hat + w_g residual (no re-binarizing y*).
    In a nonlinear model they implement the one-step wild score bootstrap.
    """
    influence = np.asarray(cluster_scores) @ bread.T
    weights = _webb_wild_weights(len(influence))
    return weights, influence, weights @ influence


def _wild_statistics(point, deviations, resample_se, observed_se):
    """SD of bootstrap increments and a centered unrestricted bootstrap-t p.

    Use the original clustered SE to studentize the observed coefficient;
    each draw is studentized with its own wild-bootstrap clustered SE.
    The finite Monte Carlo +1 convention avoids a zero reported p-value.
    """
    deviations = np.asarray(deviations, dtype=float)
    resample_se = np.asarray(resample_se, dtype=float)
    valid = np.isfinite(deviations) & np.isfinite(resample_se) & (resample_se > 0)
    se = float(np.std(deviations, ddof=1)) if np.isfinite(deviations).all() else np.nan
    if not np.isfinite(point) or not np.isfinite(observed_se) or observed_se <= 0 or not valid.any():
        return {"se": se, "p_value": np.nan, "valid_draws": int(valid.sum())}
    observed_t = abs(point / observed_se)
    draws_t = np.abs(deviations[valid] / resample_se[valid])
    p = (1 + np.count_nonzero(draws_t >= observed_t)) / (1 + len(draws_t))
    return {"se": se, "p_value": float(p), "valid_draws": int(valid.sum())}


def _wild_score_statistics(point, gradient, wild, correction, observed_se):
    """Studentized fixed-information score bootstrap for a smooth estimand.

    At the fitted parameter, the wild score contributions are w_g s_g.
    Apply the gradient (unit vector for a coefficient; AME gradient for
    an average partial effect) to each country's influence and studentize
    with the weighted cluster-score sandwich for that draw.
    """
    weights, influence, increments = wild
    projected = influence @ gradient
    deviations = increments @ gradient
    draw_se = np.sqrt(np.maximum(correction * ((weights ** 2) @ (projected ** 2)), 0.0))
    return _wild_statistics(point, deviations, draw_se, observed_se)


def panel_lpm_two_way_fe(df, y_col, x_col, entity_col="country",
                         time_col="target_year", extra_cols=None, design_control_cols=None,
                         linear_contrasts=None, require_identified_cols=(), wild_bootstrap=False):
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

    beta_hat, _, model_rank, _ = np.linalg.lstsq(X_mat, y, rcond=None)
    # The joint robustness test needs the covariance of both shock slopes.
    # Check that the focal coefficients and requested contrasts are actually
    # identified, even if a nuisance control is redundant. The original LPM
    # calls do not request contrasts and retain their original computation.
    contrasts = {}
    if linear_contrasts:
        names = list(X.columns)
        for name, weights in linear_contrasts.items():
            c = np.zeros(len(names))
            for col, weight in weights.items():
                c[names.index(col)] = weight
            contrasts[name] = c
        if model_rank < len(names):
            _, _, vt = np.linalg.svd(X_mat, full_matrices=False)
            row_basis = vt[:model_rank]
            restrictions = dict(contrasts)
            for col in require_identified_cols:
                c = np.zeros(len(names))
                c[names.index(col)] = 1.0
                restrictions[col] = c
            for name, c in restrictions.items():
                if np.linalg.norm(c - row_basis.T @ (row_basis @ c)) > 1e-8 * np.linalg.norm(c):
                    raise ValueError(f"{name} is not identified (collinear design)")

    y_hat = X_mat @ beta_hat
    resid = y - y_hat
    n, k = X_mat.shape

    if contrasts:
        # Computing the bread from the design pseudoinverse is stable even
        # when only redundant nuisance columns are present.
        design_pinv = np.linalg.pinv(
            X_mat, rcond=np.finfo(float).eps * max(X_mat.shape))
        bread = design_pinv @ design_pinv.T
    else:
        bread = np.linalg.pinv(X_mat.T @ X_mat)
    score_obs = X_mat * resid[:, None]
    cov, n_clusters = _country_clustered_cov(
        bread, score_obs, d[entity_col].to_numpy(), "LPM",
        model_rank=model_rank if contrasts else None,
    )
    se_all = np.sqrt(np.abs(np.diag(cov)))
    cluster_dof = n_clusters - 1

    wild_by_col = {}
    if wild_bootstrap:
        # Exact unrestricted wild-residual bootstrap: weighted residuals
        # are NOT thresholded into binary outcomes. Compute bootstrap OLS
        # coefficient increments from cluster scores, and re-compute the
        # residual-cluster sandwich in each draw using y* - X beta*.
        cluster_labels = d[entity_col].to_numpy()
        blocks = [np.flatnonzero(cluster_labels == entity) for entity in entities]
        clustered_scores = np.vstack([score_obs[ix].sum(axis=0) for ix in blocks])
        weights, influence, increments = _wild_draws(bread, clustered_scores)
        names = [x_col] + reported_extra_cols
        inds = [list(X.columns).index(col) for col in names]
        target_bread = bread.T[:, inds]
        draw_var = np.zeros((len(weights), len(inds)))
        for g, ix in enumerate(blocks):
            Xg = X_mat[ix]
            corrected = (weights[:, g, None] * influence[g, inds][None, :]
                         - increments @ (Xg.T @ Xg @ target_bread))
            draw_var += corrected ** 2
        correction = (n_clusters / (n_clusters - 1)) * ((n - 1) / (n - k))
        draw_se = np.sqrt(np.maximum(correction * draw_var, 0.0))
        for j, (name, idx) in enumerate(zip(names, inds)):
            wild_by_col[name] = _wild_statistics(
                beta_hat[idx], increments[:, idx], draw_se[:, j], se_all[idx])

    def _coef_stats(col_name):
        idx = list(X.columns).index(col_name)
        b, s = beta_hat[idx], se_all[idx]
        t = b / s
        p = 2 * (1 - _stats.t.cdf(abs(t), cluster_dof))
        stats = {"beta": b, "se": s, "t_stat": t, "p_value": p}
        if wild_bootstrap:
            stats["wild"] = wild_by_col[col_name]
        return stats

    main = _coef_stats(x_col)
    extra = {col: _coef_stats(col) for col in reported_extra_cols}
    contrast_stats = {}
    for name, c in contrasts.items():
        estimate = float(c @ beta_hat)
        variance = float(c @ cov @ c)
        if not np.isfinite(variance) or variance <= 0:
            raise ValueError(f"{name}: clustered contrast variance is not positive")
        se = np.sqrt(variance)
        t = estimate / se
        contrast_stats[name] = {
            "beta": estimate, "se": se, "t_stat": t,
            "p_value": 2 * _stats.t.sf(abs(t), cluster_dof),
        }
    const_idx = list(X.columns).index("const")
    const_hat = beta_hat[const_idx]

    ss_res = resid @ resid
    ss_tot = ((y - y.mean()) ** 2).sum()
    r_squared = 1 - ss_res / ss_tot

    return {
        **main, "extra": extra, "contrasts": contrast_stats,
        "const": const_hat, "r_squared": r_squared, "n_obs": n_obs,
        "n_entities": len(entities), "n_periods": len(periods),
        "n_clusters": n_clusters,
    }


def panel_cre_probit(df, y_col, x_col, entity_col="country",
                     time_col="target_year", extra_cols=None,
                     quadrature_points=20, design_control_cols=None, wild_bootstrap=False):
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
    # CRE resampling perturbs the INTEGRATED likelihood scores for whole
    # countries, not binary responses or the Gauss-Hermite quadrature nodes.
    wild = _wild_draws(bread, cluster_scores) if wild_bootstrap else None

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
        stats = {
            "effect": ame, "se": standard_error,
            "z_stat": z_stat, "p_value": p_value,
        }
        if wild_bootstrap:
            stats["wild"] = _wild_score_statistics(
                ame, gradient, wild, correction, standard_error)
        return stats

    def _coef_stats(col_name):
        idx = list(X.columns).index(col_name)
        coefficient = theta_hat[idx]
        standard_error = se_all[idx]
        z_stat = (
            coefficient / standard_error if standard_error > 0 else np.nan)
        p_value = (
            2.0 * (1.0 - _stats.norm.cdf(abs(z_stat)))
            if np.isfinite(z_stat) else np.nan)
        stats = {
            "beta": coefficient, "se": standard_error,
            "z_stat": z_stat, "p_value": p_value,
            "ame": _average_marginal_effect_stats(col_name),
        }
        if wild_bootstrap:
            gradient = np.zeros(n_parameters)
            gradient[idx] = 1.0
            stats["wild"] = _wild_score_statistics(
                coefficient, gradient, wild, correction, standard_error)
        return stats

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


def _prepare_plain_lpm_terms(df_model, x_col):
    """Prepare standardized X and controls exactly as in plain-X model (1)."""
    focal_col = x_col + "_std"
    df_model[focal_col] = _standardize(df_model[x_col])
    control_cols, design_cols = _prepare_model_control_terms(
        df_model, ["growth_surprise", focal_col])
    return focal_col, control_cols, design_cols


def _prepare_lpm_model_terms(df_model, x_col, interaction_col_name):
    """Prepare any of the three LPM specifications, on the given sample.

    Reused by the main LPM estimations and all leave-one-out
    tests, so their regressors, sample-specific standardization,
    shock interactions and above-median construction stay identical.
    """
    median_val = None
    if interaction_col_name is None:
        focal_col, control_cols, design_cols = _prepare_plain_lpm_terms(
            df_model, x_col)
        extra_model_cols = control_cols
        model_number = 1
        stat_col = focal_col
    elif interaction_col_name == "interaction":
        focal_col = x_col + "_std"
        df_model[focal_col] = _standardize(df_model[x_col])
        df_model["interaction"] = (
            df_model[focal_col] * df_model["shock_year_dummy"])
        control_cols, design_cols = _prepare_model_control_terms(
            df_model, ["growth_surprise", focal_col, "interaction"],
            interact_with_shock=True)
        extra_model_cols = ["interaction"] + control_cols
        model_number = 2
        stat_col = "interaction"
    elif interaction_col_name == "above_x_shock":
        median_val = df_model[x_col].dropna().median()
        df_model["above_median_raw"] = np.where(
            df_model[x_col].isna(), np.nan,
            np.where(df_model[x_col] > median_val, df_model[x_col], 0.0))
        df_model["above_median"] = _standardize(df_model["above_median_raw"])
        df_model["above_x_shock"] = (
            df_model["above_median"] * df_model["shock_year_dummy"])
        focal_col = "above_median"
        control_cols, design_cols = _prepare_model_control_terms(
            df_model, ["growth_surprise", "above_median", "above_x_shock"],
            interact_with_shock=True)
        extra_model_cols = ["above_x_shock"] + control_cols
        model_number = 3
        stat_col = "above_x_shock"
    else:
        raise ValueError(f"Unknown LPM specification: {interaction_col_name}")
    return focal_col, extra_model_cols, design_cols, model_number, stat_col, median_val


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
    """Strips the timing suffix "(t-1)" and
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



def build_summary(wb, sheet_name, panel_countries, sheet_index):
    """Run all the same summary analyses on one independently selected panel.

    Append the corresponding audit data to the existing output sheets
    and return the exact fitted LPMs and raw regression panels.
    """
    ws_summary = wb.create_sheet(sheet_name, index=sheet_index)
    print(f"\n=== {sheet_name}: {len(panel_countries)} countries: {', '.join(panel_countries)} ===")
    forecast_panel = forecast.loc[forecast["country"].isin(panel_countries)].copy()
    if forecast_panel.empty:
        raise ValueError(f"{sheet_name}: no usable forecast observations.")

    ws_summary.cell(row=1, column=1,
                    value="Outcomes bivariate unconditional tests").font = Font(bold=True, size=14)

    # One definition per exposure. Each has a full-sample block and a
    # current-year shock sample that uses its own median.
    descriptive_specs = [
        (merged_ict, ict, "ict_share_gdp",
         "t-1; ratio to GDP"),
        (merged_hs, hs_export, "hs_export_share_gdp",
         "t-1; ratio to GDP"),
        (merged_corr, stock_corr_annual, "stock_semis_corr_annual",
         "t-1; 8Q rolling, annualized"),
        (merged_ai_inv, ai_inv, "ai_inv_share",
         "t-1; ratio using latest available quarterly GDP"),
    ]
    descriptive_specs = [
        (merged.loc[merged["country"].isin(panel_countries)].copy(),
         raw.loc[raw["country"].isin(panel_countries)].copy(), focal, definition)
        for merged, raw, focal, definition in descriptive_specs
    ]
    for merged, _, focal, _ in descriptive_specs:
        check_required_year_coverage(merged, focal, EXPOSURE_LABELS[focal], panel_countries)

    # Identify the selected comparison panel without changing the existing row layout.
    if sheet_name == "summary_10":
        ws_summary.cell(row=3, column=1, value=(
            f"10-country sample: {', '.join(panel_countries)}"
        )).font = Font(italic=True, size=9)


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


    def prepare_median_sample(df, focal_col):
        """Use the original sample-specific median split, with ties below."""
        d = df.dropna(subset=[focal_col]).copy()
        median = d[focal_col].median()
        d["cluster"] = np.where(d[focal_col] <= median, "Below median", "Above median")
        # Keep the original grouping/order for the country-clustered share tests.
        d = pd.concat([
            d[d["cluster"] == "Below median"].sort_values(["target_year", "country"]),
            d[d["cluster"] == "Above median"].sort_values(["target_year", "country"]),
        ]).reset_index(drop=True)
        d["growth_surprise"] = d["realized_growth_annual_pct"] - d["forecast_growth_annual_pct"]
        props = {
            "obs_full": _share_observations(d),
            "obs_below": _share_observations(d[d["cluster"] == "Below median"]),
            "obs_above": _share_observations(d[d["cluster"] == "Above median"]),
        }
        return d, props


    def prepare_shock_sample(raw_explanatory, focal_col, header):
        """Retain the original current-year Spring/Autumn shock sample and t-1 lookup."""
        d = forecast_panel[(forecast_panel["vintage_round"].isin(["Spring", "Autumn"]))
                           & (forecast_panel["horizon"] == 0)
                           & (forecast_panel["shock_year_dummy"] == 1)].copy()
        lookup = raw_explanatory[
            raw_explanatory["target_year"].isin({year - 1 for year in SHOCK_YEARS})
            & raw_explanatory[focal_col].notna()
        ].set_index(["country", "target_year"])[focal_col]
        d["explanatory_source_year"] = d["target_year"] - 1
        d[focal_col] = [
            lookup.loc[(country, year)] if (country, year) in lookup.index else np.nan
            for country, year in zip(d["country"], d["explanatory_source_year"])
        ]
        d, props = prepare_median_sample(d, focal_col)
        if REQUIRED_ANALYSIS_YEAR in SHOCK_YEARS:
            n = int((d["target_year"] == REQUIRED_ANALYSIS_YEAR).sum())
            if not n:
                raise ValueError(f"{header}: required shock year {REQUIRED_ANALYSIS_YEAR} "
                                 "has no observations in the shock-only sample.")
            print(f"  [coverage {REQUIRED_ANALYSIS_YEAR}] {header}, shock-only sample: "
                  f"{n} observations.")
        return d, props


    def write_share_block_labels(row, label, col_offset=0):
        """Keep the original four-row layout, labels and formatting."""
        label_col = 2 + col_offset
        ws_summary.cell(row=row, column=label_col, value=label).font = Font(
            bold=True, underline="single")
        for col, heading in enumerate(("full sample", "below", "above"), start=label_col):
            ws_summary.cell(row=row + 1, column=col, value=heading).font = bold
        if col_offset == 0:
            ws_summary.cell(row=row + 2, column=1, value="share positive surprises").font = bold
            ws_summary.cell(row=row + 3, column=1, value="share positive surprises (NL)").font = bold


    def write_descriptive_inputs(ws_source_data, row, title, df, focal_col, header):
        """Write one labeled input block in source_data.

        Preserve the existing observation order and explicit median groups
        so summary shares can use the same live growth-surprise inputs.
        """
        ws_source_data.cell(row=row, column=1, value=f"{title}: {header}").font = Font(bold=True, size=12)
        columns = ["country", "vintage", "vintage_round", "target_year",
                   "forecast_growth_annual_pct", "realized_growth_annual_pct",
                   "growth_surprise_pct", focal_col, "cluster", "explanatory_source_year"]
        headings = ["Country", "Forecast vintage", "Forecast round", "Outcome year",
                    "Forecast growth (%)", "Realized growth (%)", "Growth surprise (pp)",
                    "Exposure (t-1)", "Median group", "Exposure source year"]
        for col, heading in enumerate(headings, start=1):
            cell = ws_source_data.cell(row=row + 1, column=col, value=heading)
            cell.font = bold
            cell.alignment = Alignment(wrap_text=True, vertical="center")
        ws_source_data.row_dimensions[row + 1].height = 30

        d = df.sort_values(["target_year", "country", "vintage_round"]).reset_index(drop=True)
        first = row + 2
        for r, values in enumerate(
                d[[c for c in columns if c != "growth_surprise_pct"]].itertuples(index=False, name=None),
                start=first):
            for col, value in zip((1, 2, 3, 4, 5, 6, 8, 9, 10), values):
                if pd.notna(value):
                    ws_source_data.cell(row=r, column=col, value=value)
            ws_source_data.cell(row=r, column=7,
                            value=f'=IF(OR(F{r}="",E{r}=""),"",F{r}-E{r})')
        # A blank reserved row makes an empty sample's range valid.
        last = first + max(1, len(d)) - 1
        return first, last


    def write_share_formulas(header_row, first, last, col_offset=0):
        """Use the input block's live surprises and original median groups.

        The all-country denominator counts only numeric surprises, as before;
        the NL denominator counts NL observations (the original convention).
        """
        surprises = f"'source_data'!$G${first}:$G${last}"
        countries = f"'source_data'!$A${first}:$A${last}"
        groups = f"'source_data'!$I${first}:$I${last}"
        for col, group in enumerate((None, "Below median", "Above median"), start=2 + col_offset):
            if group is None:
                overall = f'COUNTIF({surprises},">0")/COUNT({surprises})'
                nl_criteria = f'{countries},"NL"'
            else:
                group_criteria = f'{groups},"{group}"'
                overall = (f'COUNTIFS({group_criteria},{surprises},">0")/'
                           f'SUMPRODUCT(--({groups}="{group}"),--ISNUMBER({surprises}))')
                nl_criteria = f'{countries},"NL",{group_criteria}'
            nl = f'COUNTIFS({nl_criteria},{surprises},">0")/COUNTIFS({nl_criteria})'
            ws_summary.cell(row=header_row + 1, column=col,
                            value=f"={overall}").number_format = "0%"
            ws_summary.cell(row=header_row + 2, column=col,
                            value=f'=IFERROR({nl},"n/a")').number_format = "0%"


    # The former rows 1–8 are removed and the replacement title is row 1.
    group_header_row = 2
    ws_summary.cell(row=group_header_row, column=2, value="All years").font = Font(bold=True, size=12)
    ws_summary.cell(row=group_header_row, column=6, value="Shock years").font = Font(bold=True, size=12)
    summary_row = group_header_row + 2


    def add_significance_stars(ws_summary, header_row, cluster_props, yrs_props):
        """
        Two DIFFERENT kinds of comparison, using two different symbols so
        they stay visually distinct when a cell needs both:

        WITHIN-period comparisons (symbol="*", unchanged from before):
          - D{header_row}: cluster "above" vs. cluster "below" (all years)
          - H{header_row}: yrs "above" vs. yrs "below" (shock years)

        ACROSS-period comparisons (symbol="+", NEW): comparing the SAME
        column (full/below/above) between the two blocks -- i.e. F6:H19
        against B6:D19, row by row:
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


    block_header_rows = {}
    all_share_tests = {}
    descriptive_inputs = []
    for merged, raw, focal, definition in descriptive_specs:
        label = EXPOSURE_LABELS[focal]
        header = f"{label} ({definition})"
        full, full_props = prepare_median_sample(merged, focal)
        shock, shock_props = prepare_shock_sample(raw, focal, header)
        full_label = f"{label} (all years)"
        shock_label = f"{label} (shock years)"
        header_row = summary_row + 1
        write_share_block_labels(summary_row, full_label)
        write_share_block_labels(summary_row, shock_label, col_offset=4)
        block_header_rows[label] = header_row
        all_share_tests[label] = add_significance_stars(
            ws_summary, header_row, full_props, shock_props)
        descriptive_inputs.append((header_row,
                                   "All years", "Shock years",
                                   full, shock, focal, header))
        print(f"  {header}: {len(full)} full-sample and {len(shock)} shock-sample observations.")
        summary_row += 4


    # --- Explanation of the significance markers used throughout the
    # blocks above, in the new row 21.
    ws_summary.cell(
        row=21, column=1,
        value="Significance legend: */**/*** = below vs. above median differs at "
              "10%/5%/1% (country-clustered difference-in-shares test, within the "
              "SAME period -- compare D and H columns to C and G). +/++/+++ = shock "
              "years differs from all years at 10%/5%/1% (country-clustered test of "
              "the SAME column ACROSS periods -- compare F, G, and H columns to B, "
              "C, D). All tests use the CR1 finite-sample correction and t-tests "
              "with country-cluster degrees of freedom. A cell can show both kinds "
              "combined, e.g. \"above +++ **\", if both tests are significant."
    ).font = Font(italic=True, size=9)

    # --- J5:J20: audit display of the country-clustered p-values and
    # markers used in D/F/G/H. These are Python-computed plain values because
    # native Excel formulas do not provide the required country-clustered
    # sandwich covariance estimator. Four rows per variable block:
    #   row+0 (header row):  D-type -- above vs below, all years
    #   row+1 (data row):    F-type -- full vs full, shock vs all years
    #   row+2 (NL row):      G-type -- below vs below, shock vs all years
    #   row+3 (blank row):   both H-type tests -- across periods and within shocks
    j_col_specs = [EXPOSURE_LABELS[focal] for _, _, focal, _ in descriptive_specs]

    ws_summary.cell(row=4, column=10,
                     value="J: country-clustered tests for D/F/G/H (see row 21)").font = Font(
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

    # var_label -> {model_number: (value, p_value)} -- filled in as each of
    # the six regression tables below is built, then read out to construct
    # the coefficient and average-marginal-effect panels of the compact table.
    summary_table_results = {}
    summary_table_ame_results = {}
    wild_records = []


    regression_specs = [
        (f"{EXPOSURE_LABELS[focal]} (t-1)", merged, focal)
        for merged, _, focal, _ in descriptive_specs
    ]

    if "data_regr" in wb.sheetnames:
        ws_data_regr = wb["data_regr"]
        divider_row = ws_data_regr.max_row + 3
        ws_data_regr.cell(row=divider_row, column=1, value=(
            f"{sheet_name}: regression samples — {', '.join(panel_countries)}"
        )).font = Font(bold=True, size=14)
        data_regr_row = [divider_row + 2]
    else:
        ws_data_regr = wb.create_sheet("data_regr")
        data_regr_row = [1]  # mutable cursor for the helper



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
    for col_idx in range(2, 32):
        ws_data_regr.column_dimensions[get_column_letter(col_idx)].width = 19
    chart_data_row = 23  # old row 30, shifted up by seven rows

    # --- Bar charts and interaction plots on summary, driven by live formulas.
    variable_chart_specs = [(label, label, label) for label in j_col_specs]
    ws_summary.cell(row=chart_data_row, column=1,
                     value="Chart data (LIVE formulas referencing the summary blocks above "
                           "-- see the legend at row 21)").font = Font(bold=True, italic=True)

    # --- Chart 1 data: "full sample" comparison, all years vs. shock
    # years -- columns A-C, ONE row, using the ICT/GDP sample as before.
    # Available country-years may differ across explanatory variables.
    full_row = chart_data_row + 2
    ws_summary.cell(row=full_row, column=1, value=f"Full sample ({EXPOSURE_LABELS['ict_share_gdp']})")
    ws_summary.cell(row=full_row, column=2, value="All years - full")
    ws_summary.cell(row=full_row, column=3, value="Shock years - full")
    full_data_row = full_row + 1
    ws_summary.cell(row=full_data_row, column=1, value="Share positive surprises")
    # Chart data link to the live share formulas in rows 6-19.
    ict_header_row = block_header_rows[EXPOSURE_LABELS["ict_share_gdp"]]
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


    def layout_summary_chart(chart, has_title):
        """Position tick labels and Low/High legends below the plotting area.

        The native Excel legend remains linked to its live source cells.
        Reserve a bottom band for category tick labels and a non-overlapping
        legend (including two-line legends for long exposure names).
        """
        chart.x_axis.tickLblPos = "low"
        chart.y_axis.tickLblPos = "low"
        chart.legend.position = "b"
        chart.legend.overlay = False
        top = 0.29 if has_title else 0.06
        chart.layout = Layout(manualLayout=ManualLayout(
            layoutTarget="inner", xMode="edge", yMode="edge",
            x=0.14, y=top, w=0.81, h=0.69 - top))
        chart.legend.layout = Layout(manualLayout=ManualLayout(
            xMode="edge", yMode="edge", x=0.04, y=0.79, w=0.92, h=0.19))


    def build_bar_chart_horizontal(title, cats_ref, series_specs, y_title, x_title):
        """series_specs: list of (values_ref, series_name, color_hex) --
        series_name may be a plain string (literal series label) OR an
        openpyxl Reference (a LIVE cell reference for the series legend
        text, e.g. pointing at D29) -- a Reference is rendered as a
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
        layout_summary_chart(chart, has_title=True)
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
        layout_summary_chart(chart, has_title=False)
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
        f"Share positive surprises: all years vs. shock years ({EXPOSURE_LABELS['ict_share_gdp']} sample)",
        full_cats, [(full_vals, f"{EXPOSURE_LABELS['ict_share_gdp']} sample", "4472C4")],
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
        # D29/D30), per explicit instruction -- NOT a plain string copy of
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
        # Legend text refers LIVE to the same D29/D30-style label cells,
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
        "and High differ at that SAME point (see the legend at row 21); "
        "+ markers next to \"Low\"/\"High\" in the \"Shock years\" label test "
        "whether THAT line's own shock-years point differs from its own "
        "all-years point (the horizontal, same-colour-line comparison).",
    ]
    for offset, line in enumerate(notes):
        cell = ws_summary.cell(row=notes_row + offset, column=1, value=line)
        cell.font = Font(bold=True, size=10) if offset == 0 else Font(italic=True, size=9)
    charts_end_row = notes_row + len(notes)

    # --- Binary outcome model specifications, shared by LPM and CRE.
    # Header at row 73; the previous regression section is shifted up six rows.
    reg_section_header_row = 73
    assert charts_end_row <= reg_section_header_row
    ws_summary.cell(row=reg_section_header_row, column=1,
                    value="Results panel regression models").font = Font(bold=True, size=14)
    reg_start_row = 75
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
        (f"{EXPOSURE_LABELS[focal]}, ABOVE MEDIAN value (t-1)", merged, focal)
        for merged, _, focal, _ in descriptive_specs
    ]


    # --- Correlated-random-effects (Mundlak) PROBIT versions of all three
    # specifications. Country means absorb correlation between persistent
    # country heterogeneity and the time-varying exposures/controls; a country
    # random intercept is integrated out by Gauss-Hermite quadrature. The
    # coefficients of interest are beta_w and, where present, gamma_w.
    probit_primary_start_row = 149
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
                    extra_cols=control_cols, design_control_cols=design_cols, wild_bootstrap=True)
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
                    extra_cols=["interaction"] + control_cols, design_control_cols=design_cols, wild_bootstrap=True)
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
                    extra_cols=["above_x_shock"] + control_cols, design_control_cols=design_cols, wild_bootstrap=True)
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

            # Keep original estimates plus bootstrap inference and exact report row.
            wild_records.append({
                "row": row_idx, "label": label, "result": result,
                "model": 4 if interaction_col_name is None else (5 if interaction_col_name == "interaction" else 6),
                "focal_col": "above_median" if interaction_col_name == "above_x_shock" else x_col_std,
                "interaction": interaction_col_name,
            })

        probit_primary_current_row = probit_primary_header_row + len(specs) + 3

    # Estimate LPM once here so its coefficients are available to the compact
    # table. Its cached detailed results are written at row 77. The estimation
    # order is unchanged to preserve data_regr's existing block order.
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
            (focal_col, extra_model_cols, design_cols, summary_model_number,
             summary_stat_col, median_val) = _prepare_lpm_model_terms(
                df_model, x_col, interaction_col_name)

            result = panel_lpm_two_way_fe(
                df_model, "growth_surprise", focal_col,
                extra_cols=extra_model_cols, design_control_cols=design_cols, wild_bootstrap=True)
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
                "x_col": x_col,
                "result": result,
                "median_val": median_val,
            })

    # --- Academic-style summary table, between the LPM and CRE output:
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

    summary_table_start_row = 106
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

    # Retain the compact table's original row order, using the shared labels.
    table_display_names = [
        (EXPOSURE_LABELS[focal], EXPOSURE_LABELS[focal])
        for focal in ("ict_share_gdp", "ai_inv_share", "hs_export_share_gdp", "stock_semis_corr_annual")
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
    # written above the compact table. Least squares with country/year fixed effects.
    # Coefficients are changes in probability units; e.g. 0.05 equals 5 percentage
    # points. Inference uses country-clustered t tests with G-1 degrees of freedom.
    lpm_start_row = 77
    assert table_last_row < probit_primary_start_row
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
            wild_records.append({
                "row": row_idx, "label": label, "result": result,
                "model": 1 if interaction_col_name is None else (2 if interaction_col_name == "interaction" else 3),
                "interaction": interaction_col_name,
            })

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

    # Move all former source-observation blocks into their own worksheet.
    # The summary formula cells and chart staging formulas remain live.
    if "source_data" in wb.sheetnames:
        ws_source_data = wb["source_data"]
        divider_row = ws_source_data.max_row + 3
        ws_source_data.cell(row=divider_row, column=1, value=(
            f"{sheet_name}: source observations — {', '.join(panel_countries)}"
        )).font = Font(bold=True, size=14)
        input_row = divider_row + 2
    else:
        ws_source_data = wb.create_sheet("source_data")
        ws_source_data.cell(row=1, column=1,
                            value="Source observations for the live summary formulas").font = Font(bold=True, size=14)
        for col_idx in range(1, 11):
            ws_source_data.column_dimensions[get_column_letter(col_idx)].width = 20
        ws_source_data.column_dimensions["A"].width = 24
        input_row = 3
    for header_row, full_title, shock_title, full, shock, focal, header in descriptive_inputs:
        first, last = write_descriptive_inputs(ws_source_data, input_row, full_title, full, focal, header)
        write_share_formulas(header_row, first, last)
        first, last = write_descriptive_inputs(ws_source_data, last + 3, shock_title, shock, focal, header)
        write_share_formulas(header_row, first, last, col_offset=4)
        input_row = last + 3

    assert lpm_current_row <= summary_table_start_row
    return regression_specs, lpm_cached_results, wild_records


wb = openpyxl.Workbook()
wb.remove(wb.active)
# First build the main sample, keeping its original audit ranges. Then build
# the 10-country sheet and append its independent audit blocks.
regression_specs, lpm_cached_results, wild_records_20 = build_summary(wb, "summary_20", PANEL_COUNTRIES, 0)
regression_specs_10, _, wild_records_10 = build_summary(wb, "summary_10", SUMMARY_10_COUNTRIES, 1)


# --- Leave-one-country-out and leave-one-shock-year-out LPM robustness.
def leave_one_out_lpm(df_src, x_col, omitted_value, full_result, interaction_col_name,
                      omit_column="country"):
    """Re-estimate the same LPM excluding one country or one outcome year.

    Filter the raw merged panel before rebuilding all model terms, so the
    reduced sample determines standardization, controls and model (3)'s
    median cutoff. Omit every vintage/horizon for a deleted target year.
    """
    d = df_src.loc[df_src[omit_column] != omitted_value].copy()
    if omit_column == "target_year":
        # All other configured shock years still have shock dummy = 1.
        d["shock_year_dummy"] = d["target_year"].isin(SHOCK_YEARS).astype(float)
    d["growth_surprise"] = (d["realized_growth_annual_pct"]
                            - d["forecast_growth_annual_pct"])
    focal_col, extra_cols, design_cols, model_number, stat_col, median_val = (
        _prepare_lpm_model_terms(d, x_col, interaction_col_name))
    # For models (2) and (3), the coefficient of interest is gamma on
    # the corresponding shock-interaction term, not the main-effect beta.
    baseline_coef = (full_result["beta"] if interaction_col_name is None
                     else full_result["extra"][interaction_col_name]["beta"])
    # Match the estimator's exact complete-case rules.
    required = ["growth_surprise", focal_col, "country", "target_year"] + extra_cols + design_cols
    sample = d.dropna(subset=required)
    n_obs = len(sample)
    n_clusters = sample["country"].nunique()
    n_removed = full_result["n_obs"] - n_obs
    try:
        if n_clusters < 2:
            raise ValueError("fewer than two usable country clusters")
        if not np.isfinite(sample[focal_col]).all() or sample[focal_col].nunique() < 2:
            raise ValueError("no usable variation in the focal variable")
        if not np.isfinite(sample[stat_col]).all() or sample[stat_col].nunique() < 2:
            raise ValueError("no usable variation in the coefficient-of-interest regressor")
        if (omit_column == "target_year" and interaction_col_name is not None
                and sample["shock_year_dummy"].nunique() < 2):
            raise ValueError("shock-interaction coefficient requires both shock and non-shock observations")
        result = panel_lpm_two_way_fe(
            d, "growth_surprise", focal_col,
            extra_cols=extra_cols, design_control_cols=design_cols)
        assert result["n_obs"] == n_obs and result["n_clusters"] == n_clusters
        assert omitted_value not in set(sample[omit_column])
        selected = result if stat_col == focal_col else result["extra"][stat_col]
        coef, se = float(selected["beta"]), float(selected["se"])
        if not np.isfinite(coef) or not np.isfinite(se):
            raise ValueError("nonfinite coefficient or standard error")
        # Same country-cluster t inference as the main LPM (G-1 df).
        half_width = float(_stats.t.ppf(0.975, n_clusters - 1) * se)
        status = []
        if n_removed == 0:
            status.append("No complete-case observations omitted")
        if (REQUIRED_ANALYSIS_YEAR not in set(sample["target_year"])
                and not (omit_column == "target_year" and omitted_value == REQUIRED_ANALYSIS_YEAR)):
            status.append(f"No {REQUIRED_ANALYSIS_YEAR} observations")
        return (omitted_value, coef, se, coef - half_width, coef + half_width,
                half_width, n_obs, n_clusters, n_removed, baseline_coef,
                "; ".join(status) or None, median_val)
    except (ValueError, np.linalg.LinAlgError) as exc:
        # Keep the other results and mark an unestimable reduced sample.
        print(f"  [!] Robustness LPM ({model_number}), {x_col}, omit {omitted_value}: {exc}")
        return (omitted_value, None, None, None, None, None, n_obs, n_clusters,
                n_removed, baseline_coef, f"Not estimable: {exc}", median_val)


def robustness_num_ref(ws, col, first_row, last_row):
    """A live numeric chart reference with a numeric cache for Excel."""
    ref = Reference(ws, min_col=col, min_row=first_row, max_row=last_row)
    points = []
    for idx, row in enumerate(range(first_row, last_row + 1)):
        value = ws.cell(row=row, column=col).value
        if value is not None and np.isfinite(value):
            points.append(NumVal(idx=idx, v=float(value)))
    return NumRef(f=str(ref), numCache=NumData(
        formatCode="0.0000", ptCount=last_row - first_row + 1, pt=points))


def build_robustness_chart(ws, title, first_row, last_row, coefficient_name,
                           omission_label="Country omitted"):
    """Native Excel coefficient plot with custom, observation-specific 95% CIs."""
    chart = LineChart()
    chart.title = title
    chart.style = 13
    # Give the 20-country plots more horizontal space for 21 tick labels
    # (including Full sample). The shock-year plots keep their old size.
    country_chart = omission_label == "Country omitted"
    wide_country_chart = country_chart and (last_row - first_row > 10)
    chart.width = 31.0 if wide_country_chart else 18.5
    chart.height = 8.5
    chart.legend.position = "b"
    chart.y_axis.title = f"Coefficient {coefficient_name}"
    chart.y_axis.numFmt = "0.000"
    chart.y_axis.axPos = "l"
    chart.x_axis.title = omission_label
    chart.x_axis.axPos = "b"
    chart.x_axis.tickLblPos = "low"
    chart.y_axis.tickLblPos = "low"
    # Reserve margins around the plotting rectangle. Position the editable
    # native axis titles outside the plot: y title in the left margin, and
    # x title below the omission labels, automatically centered on the axis.
    chart.layout = Layout(manualLayout=ManualLayout(
        layoutTarget="inner", xMode="edge", yMode="edge",
        x=0.18, y=0.17, w=0.78, h=0.53))
    chart.y_axis.title.overlay = False
    chart.y_axis.title.layout = Layout(manualLayout=ManualLayout(
        xMode="edge", yMode="edge", x=0.015, y=0.31))
    chart.x_axis.title.overlay = False
    # Let Excel center the title relative to the axis rather than forcing
    # a manual left-edge position. Space for it is reserved below the plot.
    chart.x_axis.title.layout = None
    chart.x_axis.tickLblSkip = 1
    chart.x_axis.delete = False
    chart.y_axis.delete = False
    chart.display_blanks = "gap"

    # Explicit string categories, starting with Full sample and followed
    # by the omitted countries or outcome years.
    category_ref = Reference(ws, min_col=1, min_row=first_row, max_row=last_row)
    omitted_labels = [str(ws.cell(row=r, column=1).value)
                      for r in range(first_row, last_row + 1)]
    def categories():
        return AxDataSource(strRef=StrRef(
            f=str(category_ref),
            strCache=StrData(ptCount=len(omitted_labels),
                             pt=[StrVal(idx=i, v=code) for i, code in enumerate(omitted_labels)])))

    # Full-sample coefficient is a dashed horizontal benchmark.
    chart.add_data(Reference(ws, min_col=10, min_row=first_row, max_row=last_row))
    benchmark = chart.series[-1]
    benchmark.tx = openpyxl.chart.series.SeriesLabel(v=f"Full-sample {coefficient_name}")
    benchmark.cat = categories()
    benchmark.val.numRef = robustness_num_ref(ws, 10, first_row, last_row)
    benchmark.graphicalProperties.line.solidFill = "808080"
    benchmark.graphicalProperties.line.prstDash = "dash"
    benchmark.graphicalProperties.line.width = 18000
    benchmark.marker = Marker(symbol="none")

    # Point estimates and vertical confidence-interval bars, not a connected
    # trend. The first category includes the full-sample estimate and CI.
    chart.add_data(Reference(ws, min_col=2, min_row=first_row, max_row=last_row))
    estimate = chart.series[-1]
    estimate.tx = openpyxl.chart.series.SeriesLabel(v=f"{coefficient_name.capitalize()} (95% CI)")
    estimate.cat = categories()
    estimate.val.numRef = robustness_num_ref(ws, 2, first_row, last_row)
    estimate.graphicalProperties.line.noFill = True
    estimate.marker = Marker(symbol="circle", size=6)
    estimate.marker.graphicalProperties = GraphicalProperties(solidFill="1F4E79")
    estimate.marker.graphicalProperties.line.solidFill = "1F4E79"
    whisker_style = GraphicalProperties()
    whisker_style.line.solidFill = "1F4E79"
    whisker_style.line.width = 16000
    estimate.errBars = ErrorBars(
        errDir="y", errBarType="both", errValType="cust", noEndCap=False,
        plus=NumDataSource(numRef=robustness_num_ref(ws, 6, first_row, last_row)),
        minus=NumDataSource(numRef=robustness_num_ref(ws, 6, first_row, last_row)),
        spPr=whisker_style)

    # Cover all confidence bounds, the benchmark and zero; retain padding.
    # This avoids Excel auto-scaling clipping a confidence interval.
    bounds = [0.0]
    for r in range(first_row, last_row + 1):
        for col in (4, 5, 10):
            v = ws.cell(row=r, column=col).value
            if v is not None and np.isfinite(v):
                bounds.append(float(v))
    lo, hi = min(bounds), max(bounds)
    pad = max((hi - lo) * 0.08, 0.001)
    chart.y_axis.scaling.min = lo - pad
    chart.y_axis.scaling.max = hi + pad
    return chart


# Source panels and full-sample results are the exact inputs to the main
# LPMs. Each sheet uses the corresponding cached full-sample coefficient.
robustness_spec_by_x = {x_col: df_src for _, df_src, x_col in regression_specs}
full_lpm_by_spec = {(r["interaction_col_name"], r["x_col"]): r
                    for r in lpm_cached_results}
robustness_specs = [
    (EXPOSURE_LABELS["ict_share_gdp"], "ict_share_gdp", "A6"),
    (EXPOSURE_LABELS["ai_inv_share"], "ai_inv_share", "J6"),
    (EXPOSURE_LABELS["hs_export_share_gdp"], "hs_export_share_gdp", "A24"),
    (EXPOSURE_LABELS["stock_semis_corr_annual"], "stock_semis_corr_annual", "J24"),
]


def full_sample_robustness_row(cached, interaction_col_name):
    """Use the exact original LPM estimate and its country-clustered SE.

    Report beta for model (1), and the corresponding gamma for (2)/(3),
    with the same cluster-t interval convention as the deletion tests.
    No extra model fit or rounding of estimates is needed.
    """
    full_result = cached["result"]
    selected = (full_result if interaction_col_name is None
                else full_result["extra"][interaction_col_name])
    coef, se = float(selected["beta"]), float(selected["se"])
    n_obs, n_clusters = full_result["n_obs"], full_result["n_clusters"]
    half_width = float(_stats.t.ppf(0.975, n_clusters - 1) * se)
    return ("Full sample", coef, se, coef - half_width, coef + half_width,
            half_width, n_obs, n_clusters, 0, coef, "No observations omitted",
            cached["median_val"])


def write_robustness_data_row(ws, row, values, n_columns, is_full_sample=False):
    """Write an audit row, retaining original numeric precision."""
    for col, value in enumerate(values[:n_columns], 1):
        if value is not None and pd.notna(value):
            cell = ws.cell(row=row, column=col, value=value)
            if col in (2, 3, 4, 5, 6, 10, 12):
                cell.number_format = "0.0000" if col != 12 else "0.000000"
            if is_full_sample:
                cell.font = bold
                cell.fill = PatternFill(fill_type="solid", fgColor="E7E6E6")


def write_robustness_sheet(sheet_name, model_number, interaction_col_name, coefficient_name,
                           omit_column="country"):
    """Write four leave-one-out coefficient plots and their estimates."""
    year_test = omit_column == "target_year"
    omitted_values = sorted(SHOCK_YEARS) if year_test else ROBUSTNESS_OMIT_COUNTRIES
    wide_country_charts = not year_test and len(omitted_values) > 10
    omission_label = "Shock year omitted" if year_test else "Country omitted"
    unit = "shock year" if year_test else "country"
    omitted_description = ("outcome year (all countries and forecast vintages/horizons)"
                           if year_test else "country")
    ws = wb.create_sheet(sheet_name)
    ws.cell(row=1, column=1, value=(
        f"Robustness: leave one {unit} out (LPM model {model_number})"
    )).font = Font(bold=True, size=14)
    ws.cell(row=2, column=1, value=(
        f"Each point re-estimates model ({model_number}) excluding the indicated {omitted_description}; "
        "bars are pointwise 95% confidence intervals (country-clustered t, G-1 degrees of freedom). "
        "The leftmost point is the unrestricted full-sample estimate and CI."
    )).font = Font(italic=True, size=10)
    if interaction_col_name is None:
        # Retain exactly the original beta-sheet explanatory text.
        method_note = (
            "Same model (1) controls and fixed effects; X and controls are re-standardized using its "
            "original conventions on each reduced sample. The dashed line is the full-sample beta."
        )
        coef_note = (
            "Beta is in probability units per standard deviation of X. A missing point means the "
            "reduced sample was not estimable; see the data below."
        )
    else:
        method_note = (
            f"Same model ({model_number}) controls, fixed effects and enabled shock interactions; "
            f"standardization{' and the median cutoff' if model_number == 3 else ''} recalculated on each reduced sample. "
            "The dashed line is the full-sample gamma."
        )
        exposure = "standardized above-median magnitude" if model_number == 3 else "standardized X"
        coef_note = (
            f"Gamma is the additional shock-year slope on {exposure} (not beta + gamma). "
            "A missing point means the reduced sample was not estimable."
        )
    if year_test:
        method_note += " Other shock years retain their shock status."
        coef_note += f" Omitting {REQUIRED_ANALYSIS_YEAR} intentionally removes that outcome year."
    else:
        method_note += f" All {len(omitted_values)} main-panel countries are omitted once, individually."
    ws.cell(row=3, column=1, value=method_note).font = Font(italic=True, size=10)
    ws.cell(row=4, column=1, value=coef_note).font = Font(italic=True, size=10)

    # Keep the same two-by-two layout while widening the country charts.
    # The right-hand plots are anchored at N, leaving a gap after the left.
    for col_idx in range(1, 28 if wide_country_charts else 18):
        ws.column_dimensions[get_column_letter(col_idx)].width = 13
    ws.column_dimensions["A"].width = 16
    ws.column_dimensions["J"].width = 17
    ws.column_dimensions["K"].width = 30
    headers = [
        omission_label, coefficient_name.capitalize(), "Clustered SE", "95% CI lower", "95% CI upper",
        "95% CI half-width", "N observations", "Country clusters", "N removed",
        f"Full-sample {coefficient_name}", "Status",
    ]
    if model_number == 3:
        headers.append("Median X (t-1)")
        ws.column_dimensions["L"].width = 16

    robustness_row = 43
    ws.cell(row=robustness_row - 2, column=1,
            value="Estimates and confidence intervals underlying the charts").font = Font(bold=True, size=12)
    for title, x_col, anchor in robustness_specs:
        df_src = robustness_spec_by_x[x_col]
        cached = full_lpm_by_spec[(interaction_col_name, x_col)]
        full_result = cached["result"]
        ws.cell(row=robustness_row, column=1, value=title).font = Font(bold=True, size=12)
        header_row = robustness_row + 1
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=header_row, column=col, value=header)
            cell.font = bold
            cell.alignment = Alignment(wrap_text=True, vertical="center")
        ws.row_dimensions[header_row].height = 30
        first_row = header_row + 1
        # The full-sample estimate occupies the first row and therefore
        # the leftmost chart category; all deletion estimates follow it.
        full_values = full_sample_robustness_row(cached, interaction_col_name)
        write_robustness_data_row(ws, first_row, full_values, len(headers), is_full_sample=True)
        for r, omitted_value in enumerate(omitted_values, first_row + 1):
            values = leave_one_out_lpm(
                df_src, x_col, omitted_value, full_result, interaction_col_name,
                omit_column=omit_column)
            write_robustness_data_row(ws, r, values, len(headers))
            coef = values[1]
            print(f"  Robustness LPM ({model_number}, {x_col}, omit {omitted_value}): "
                  + (f"{coefficient_name}={coef:.4f}, 95% CI=[{values[3]:.4f}, {values[4]:.4f}], "
                     f"N={values[6]}, clusters={values[7]}"
                     if coef is not None else str(values[10])))
        last_row = first_row + len(omitted_values)
        print(f"  Robustness LPM ({model_number}, {x_col}, full sample): "
              f"{coefficient_name}={full_values[1]:.4f}, "
              f"95% CI=[{full_values[3]:.4f}, {full_values[4]:.4f}], "
              f"N={full_values[6]}, clusters={full_values[7]}")
        chart = build_robustness_chart(ws, title, first_row, last_row, coefficient_name,
                                       omission_label=omission_label)
        chart_anchor = anchor.replace("J", "N", 1) if wide_country_charts else anchor
        ws.add_chart(chart, chart_anchor)
        robustness_row = last_row + 2


write_robustness_sheet("robust_beta", 1, None, "beta")
write_robustness_sheet("robust_gamma1", 2, "interaction", "gamma")
write_robustness_sheet("robust_gamma2", 3, "above_x_shock", "gamma")
write_robustness_sheet("shocks_beta", 1, None, "beta", omit_column="target_year")
write_robustness_sheet("shocks_gamma1", 2, "interaction", "gamma", omit_column="target_year")
write_robustness_sheet("shocks_gamma2", 3, "above_x_shock", "gamma", omit_column="target_year")


# --- Joint high-/low-exposure LPM and direct tests of beta and gamma slopes.
def joint_high_low_lpm(df_src, x_col):
    """Fit the attached joint specification; use one common X scale.

    The high/low split is observation-specific, using lagged X and the
    same pooled median convention as main model (3). Neither component
    is standardized separately: doing so would make equal gamma slopes
    refer to different changes in the original variable.
    """
    d = df_src.copy()
    d["growth_surprise"] = (d["realized_growth_annual_pct"]
                            - d["forecast_growth_annual_pct"])
    x = pd.to_numeric(d[x_col], errors="coerce")
    x = x.where(np.isfinite(x))
    median, scale = x.median(), x.std()
    diagnostics = {"median": median, "scale": scale, "n_obs": 0,
                   "n_clusters": 0, "n_years": 0, "n_latest": 0,
                   "high_shock": 0, "low_shock": 0, "high_other": 0,
                   "low_other": 0, "status": ""}
    try:
        if not np.isfinite(median) or not np.isfinite(scale) or scale <= 0:
            raise ValueError("no usable variation in lagged exposure")
        high = x > median
        d["x_high"] = (x.where(high, 0.0) / scale).where(x.notna())
        d["x_low"] = (x.where(~high, 0.0) / scale).where(x.notna())
        d["x_high_shock"] = d["x_high"] * d["shock_year_dummy"]
        d["x_low_shock"] = d["x_low"] * d["shock_year_dummy"]
        focal_cols = ["x_high", "x_low", "x_high_shock", "x_low_shock"]
        economic_cols, design_cols = _prepare_model_control_terms(
            d, ["growth_surprise"] + focal_cols, interact_with_shock=True)
        extra_cols = focal_cols[1:] + economic_cols
        required = (["growth_surprise", "country", "target_year"] + focal_cols
                    + economic_cols + design_cols)
        sample = d.dropna(subset=required).copy()
        # The source merge already screens nonfinite observations. Check
        # all numeric design columns as well for a defensible fit.
        numeric = ["growth_surprise"] + focal_cols + economic_cols + design_cols
        sample = sample.loc[np.isfinite(sample[numeric]).all(axis=1)]
        group_high = sample[x_col] > median
        shock = sample["shock_year_dummy"] == 1
        diagnostics.update(
            n_obs=len(sample), n_clusters=sample["country"].nunique(),
            n_years=sample["target_year"].nunique(),
            n_latest=int((sample["target_year"] == REQUIRED_ANALYSIS_YEAR).sum()),
            high_shock=int((group_high & shock).sum()),
            low_shock=int((~group_high & shock).sum()),
            high_other=int((group_high & ~shock).sum()),
            low_other=int((~group_high & ~shock).sum()),
        )
        if diagnostics["n_clusters"] < 2:
            raise ValueError("fewer than two usable country clusters")
        if min(diagnostics[k] for k in
               ("high_shock", "low_shock", "high_other", "low_other")) == 0:
            raise ValueError("one or more exposure-by-shock groups have no observations")
        if sample["growth_surprise"].gt(0).nunique() < 2:
            raise ValueError("binary outcome has no variation")
        if any(sample[col].nunique() < 2 for col in focal_cols):
            raise ValueError("one or more exposure regressors have no variation")
        if diagnostics["n_latest"] == 0:
            raise ValueError(f"no complete-case {REQUIRED_ANALYSIS_YEAR} observations")

        result = panel_lpm_two_way_fe(
            sample, "growth_surprise", "x_high", extra_cols=extra_cols,
            design_control_cols=design_cols,
            linear_contrasts={
                "gamma_H - gamma_L": {"x_high_shock": 1.0, "x_low_shock": -1.0},
                "beta_H - beta_L": {"x_high": 1.0, "x_low": -1.0},
            },
            require_identified_cols=focal_cols,
        )
        assert result["n_obs"] == diagnostics["n_obs"]
        assert result["n_clusters"] == diagnostics["n_clusters"]
        terms = [
            ("beta_H", result),
            ("beta_L", result["extra"]["x_low"]),
            ("gamma_H", result["extra"]["x_high_shock"]),
            ("gamma_L", result["extra"]["x_low_shock"]),
            ("gamma_H - gamma_L", result["contrasts"]["gamma_H - gamma_L"]),
            ("beta_H - beta_L", result["contrasts"]["beta_H - beta_L"]),
        ]
        estimates = {}
        critical = _stats.t.ppf(0.975, diagnostics["n_clusters"] - 1)
        for label, stats in terms:
            coef, se = float(stats["beta"]), float(stats["se"])
            if not np.isfinite(coef) or not np.isfinite(se):
                raise ValueError(f"{label}: nonfinite coefficient or standard error")
            estimates[label] = {
                "coef": coef, "se": se,
                "t": float(stats["t_stat"]), "p": float(stats["p_value"]),
                "lower": coef - critical * se, "upper": coef + critical * se,
            }
        diagnostics["r_squared"] = result["r_squared"]
        for contrast, status_key in (
            ("gamma_H - gamma_L", "status"), ("beta_H - beta_L", "beta_status")
        ):
            difference = estimates[contrast]
            if difference["p"] < 0.05 and difference["coef"] > 0:
                diagnostics[status_key] = "High > low (significant)"
            elif difference["p"] < 0.05 and difference["coef"] < 0:
                diagnostics[status_key] = "High < low (significant)"
            else:
                diagnostics[status_key] = "Difference not significant"
        return estimates, diagnostics
    except (ValueError, np.linalg.LinAlgError) as exc:
        diagnostics["status"] = diagnostics["beta_status"] = f"Not estimable: {exc}"
        return {}, diagnostics


def write_joint_high_low_sheet(wb, panels):
    """Report both formal two-sided tests together, with no lower detail tables."""
    ws = wb.create_sheet("robust_high_low", index=wb.sheetnames.index("source_data") + 1)
    ws.sheet_view.showGridLines = False
    widths = [19, 34, 20, 17, 18, 17, 17, 17, 15, 15, 16, 49]
    for col, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(col)].width = width

    def note(row, message, height, title=False):
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=12)
        cell = ws.cell(row=row, column=1, value=message)
        cell.font = Font(bold=title, italic=not title, size=14 if title else 10)
        cell.alignment = Alignment(wrap_text=True, vertical="center")
        ws.row_dimensions[row].height = height

    def headers(row, labels):
        for col, label in enumerate(labels, 1):
            cell = ws.cell(row=row, column=col, value=label)
            cell.font = bold
            cell.alignment = Alignment(wrap_text=True, vertical="center")
        ws.row_dimensions[row].height = 30

    def values(row, vals, numeric_cols=(), fmt="0.0000", highlight_cols=()):
        for col, value in enumerate(vals, 1):
            if value is None or pd.isna(value):
                continue
            if isinstance(value, (float, np.floating)) and not np.isfinite(value):
                continue
            if isinstance(value, np.generic):
                value = value.item()
            cell = ws.cell(row=row, column=col, value=value)
            if col in numeric_cols:
                cell.number_format = fmt
            if col in highlight_cols:
                cell.font = bold
                cell.fill = PatternFill(fill_type="solid", fgColor="E7EDF3")
            if isinstance(value, str):
                cell.alignment = Alignment(wrap_text=True, vertical="center")
        ws.row_dimensions[row].height = 30

    note(1, "Robustness: joint high- and low-exposure slopes (two-way FE LPM)", 25, title=True)
    note(2, "S = 1(positive GDP growth surprise); country and outcome-year FE; "
         "beta_H X_H + beta_L X_L + gamma_H X_H D + gamma_L X_L D + enabled controls. "
         f"Shock years: {SHOCK_YEARS_LIST_TEXT}. The standalone D is absorbed by year FE.", 30)
    note(3, "For each exposure and panel, X_H = X(t-1)/SD(X) above the pooled median and 0 otherwise; "
         "X_L = X(t-1)/SD(X) at or below it and 0 otherwise. Median and common SD use available "
         "merged exposure observations before control exclusions, as in the main models. "
         "Each coefficient is a probability-unit slope per common SD of X.", 32)
    note(4, CONTROL_SETTING_NOTE + FORECAST_TYPE_SETTING_NOTE +
         (" All enabled controls also interact with D." if INTERACT_CONTROLS_WITH_SHOCK
          else " Only exposures interact with D."), 32)
    note(5, "Direct tests: H0: gamma_H - gamma_L = 0 and H0: beta_H - beta_L = 0. "
         "For each pair the difference variance is Var(high) + Var(low) - 2 Cov(high, low). "
         "Inference uses country clustering, G-1 t degrees of freedom, pointwise 95% CIs and two-sided p-values.", 30)
    note(6, "A significantly positive gamma difference supports a stronger additional shock-year slope; "
         "a significantly positive beta difference supports a stronger non-shock slope. "
         "Neither is a test of the total shock-year slope (beta + gamma). Non-rejection is not proof of equality.", 30)

    # Same eight regressions, with beta first and gamma below it.
    def slope_headers(row, label):
        headers(row, ["Panel", "Exposure", f"{label} high", f"{label} low",
                      "High − low", "Clustered SE (diff.)", "95% CI lower",
                      "95% CI upper", "p (two-sided)", "N obs", "Clusters",
                      f"{label} test at 5% / status"])
    slope_headers(8, "Beta")
    slope_headers(18, "Gamma")
    order = ["ict_share_gdp", "ai_inv_share", "hs_export_share_gdp", "stock_semis_corr_annual"]
    row = 9
    for panel, specs in panels:
        by_x = {x_col: df for _, df, x_col in specs}
        for x_col in order:
            estimates, diag = joint_high_low_lpm(by_x[x_col], x_col)
            for report_row, term, status in (
                (row, "beta", "beta_status"), (row + 10, "gamma", "status")
            ):
                diff = estimates.get(f"{term}_H - {term}_L", {})
                values(report_row, [panel, EXPOSURE_LABELS[x_col],
                    estimates.get(f"{term}_H", {}).get("coef"),
                    estimates.get(f"{term}_L", {}).get("coef"),
                    diff.get("coef"), diff.get("se"), diff.get("lower"),
                    diff.get("upper"), diff.get("p"), diag["n_obs"],
                    diag["n_clusters"], diag[status]],
                    numeric_cols=range(3, 10), highlight_cols=(5, 9))
                if diff:
                    print(f"  Joint high/low LPM ({panel}, {x_col}): "
                          f"{term}_H - {term}_L={diff['coef']:.4f}, p={diff['p']:.4f}, "
                          f"N={diag['n_obs']}, clusters={diag['n_clusters']}")
                else:
                    print(f"  [!] Joint high/low LPM ({panel}, {x_col}): {diag[status]}")
            row += 1



write_joint_high_low_sheet(wb, [
    ("Main panel", regression_specs),
    ("10-country panel", regression_specs_10),
])


def write_wild_summary(wb, source_name, target_name, records):
    """Clone the original descriptive output and replace regression inference.

    Coefficients, sample statistics and source/audit references are unchanged.
    Every displayed regression SE and p-value (including enabled controls and
    CRE between effects) is replaced. Compact stars use empirical bootstrap
    p-values. Marginal-effect bootstrap SEs and p-values are also listed below
    the existing report; no regression/audit data or model fits are duplicated.
    """
    from copy import deepcopy
    source = wb[source_name]
    ws = wb.copy_worksheet(source)
    ws.title = target_name
    # openpyxl.copy_worksheet does not copy charts. Copy every chart and
    # redirect its local worksheet references to the new sheet.
    old_prefix, new_prefix = f"'{source_name}'!", f"'{target_name}'!"
    for chart in source._charts:
        cloned = deepcopy(chart)
        for series in cloned.series:
            for field in ("cat", "val", "tx", "xVal", "yVal", "bubbleSize"):
                data = getattr(series, field, None)
                if data is not None:
                    for ref_kind in ("numRef", "strRef", "multiLvlStrRef"):
                        ref = getattr(data, ref_kind, None)
                        if ref is not None and getattr(ref, "f", None):
                            ref.f = ref.f.replace(old_prefix, new_prefix)
        ws.add_chart(cloned)
    for row in ws.iter_rows():
        for cell in row:
            if cell.data_type == "f":
                cell.value = cell.value.replace(old_prefix, new_prefix)

    # Inference stats use the fitted estimate as before; only the SE and p
    # change. Absent (unidentified) between effects remain blank.
    def write_inference(row, se_column, p_column, stats):
        wild = stats.get("wild", {})
        for col, field in ((se_column, "se"), (p_column, "p_value")):
            value = wild.get(field, np.nan)
            ws.cell(row=row, column=col).value = (
                round(float(value), 4) if np.isfinite(value) else None)
        if wild and wild.get("valid_draws", 0) < WILD_BOOTSTRAP_REPS:
            print(f"  [!] {target_name}, row {row}: {wild['valid_draws']}/"
                  f"{WILD_BOOTSTRAP_REPS} valid studentized draws.")

    def selected_stats(record):
        result, interaction = record["result"], record["interaction"]
        return result if interaction is None else result["extra"][interaction]

    model_rows = {}
    assert len(records) == 24
    for record in records:
        row, model, result = record["row"], record["model"], record["result"]
        interaction = record["interaction"]
        if interaction is None:
            write_inference(row, 3, 5, result)
            if model == 4:
                write_inference(row, 7, 8, result["between"][record["focal_col"]])
                control_start = 9
            else:
                control_start = 6
        else:
            write_inference(row, 3, 4, result)
            write_inference(row, 6, 7, result["extra"][interaction])
            if model >= 4:
                write_inference(row, 9, 10, result["between"][record["focal_col"]])
                write_inference(row, 12, 13, result["between"][interaction])
                control_start = 14
            else:
                control_start = 8
        for offset, (control, _) in enumerate(_control_output_specs(interaction is not None)):
            se_col = control_start + 3 * offset + 1
            write_inference(row, se_col, se_col + 1, result["extra"][control])
        model_rows[(_clean_var_label(record["label"]), model)] = record

    # Compact coefficient/AME table: recompute significance stars using
    # unrounded bootstrap p-values, leaving point estimates unchanged.
    compact_rows = {}
    for row in range(106, 149):
        label = ws.cell(row=row, column=1).value
        if label in EXPOSURE_LABELS.values():
            compact_rows[label] = row
    assert len(compact_rows) == 4 and len(model_rows) == 24
    for (label, model), record in model_rows.items():
        row = compact_rows[label]
        stats = selected_stats(record)
        bw = stats["wild"]
        ame = stats if model <= 3 else stats["ame"]
        aw = ame["wild"]
        ws.cell(row=row, column=1 + model).value = (
            f"{stats['beta']:.2f}{_academic_stars(bw['p_value'])}")
        ame_point = ame["beta"] if model <= 3 else ame["effect"]
        ws.cell(row=row, column=7 + model).value = (
            f"{ame_point:.2f}{_academic_stars(aw['p_value'])}")

    # Distinguish the reported wild-bootstrap SEs from the original clustered
    # SE used to studentize the observed test statistic. Retain descriptive
    # bivariate tests and their method notes verbatim.
    for record in records:
        # Locate the preceding model header (the only header immediately
        # above each consecutive four-row group).
        row = record["row"]
        while row > 73 and ws.cell(row=row, column=1).value != "Explanatory variable":
            row -= 1
        assert row > 73
        for cell in ws[row]:
            value = cell.value
            if isinstance(value, str):
                if value.startswith("SE("):
                    cell.value = "WSE(" + value[3:]
                elif value.startswith("p("):
                    cell.value = "Wp(" + value[2:]
                elif value in ("t(beta)", "z(beta_w)"):
                    cell.value = "t (cluster SE)"
    ws["A73"] = "Results panel regression models — wild-cluster bootstrap"
    ws["A78"] = (
        "(dependent variable = 1 if growth_surprise > 0, otherwise 0; "
        "coefficients are probability changes; wild-bootstrap SEs and p-values)"
    )
    ws["A106"] = "Regression results — wild-cluster bootstrap"
    for row in range(117, 149):
        cell = ws.cell(row=row, column=1)
        value = cell.value
        if not isinstance(value, str):
            continue
        if value.startswith("Note: Models (1)-(3)"):
            cell.value = (
                "Note: Models (1)-(3) are LPM, (4)-(6) CRE probit; B-G coefficients, "
                "H-M AMEs. Stars use wild-bootstrap p-values: * p<0.10, ** p<0.05, *** p<0.01."
            )
        elif "CRE-probit AME standard errors and p-values use the delta method" in value:
            cell.value = (
                "     CRE AME inference uses the linearized AME gradient and the same wild country-score draws. "
                "For interaction models the AME is the average partial effect of the reported regressor."
            )
        elif value.startswith("Standard errors in every LPM"):
            cell.value = (
                f"Wild-cluster bootstrap: {WILD_BOOTSTRAP_REPS:,} Webb six-point draws, "
                f"seed {WILD_BOOTSTRAP_SEED}; one independent weight per country. WSE = SD of bootstrap estimates."
            )
        elif value.startswith("     This allows arbitrary heteroskedasticity"):
            cell.value = (
                "     LPM: exact unrestricted residual bootstrap. CRE: one-step unrestricted integrated-likelihood "
                "score bootstrap (fixed information); no nonlinear refits or null-imposed bootstrap."
            )
        elif value.startswith("     LPM p-values use a t distribution"):
            cell.value = (
                "     Wp = two-sided centered bootstrap-t p-value. Reported t uses the original clustered SE; "
                "each bootstrap draw uses its own cluster sandwich studentizer. Small-cluster inference is approximate."
            )
        elif "coefficients, clustered SEs and p-values." in value:
            cell.value = value.replace("clustered SEs and p-values", "wild-bootstrap SEs and p-values")

    # The original compact AME table shows effects and stars, not SEs. Add
    # just their bootstrap SEs and p-values below the existing CRE results.
    row = ws.max_row + 3
    ws.cell(row=row, column=1, value="Wild-bootstrap inference for the compact AMEs").font = Font(bold=True, size=12)
    header = row + 1
    ws.cell(row=header, column=1, value="Exposure").font = bold
    for model in range(1, 7):
        ws.cell(row=header, column=2 * model, value=f"({model}) WSE").font = bold
        ws.cell(row=header, column=2 * model + 1, value=f"({model}) Wp").font = bold
    for i, label in enumerate(compact_rows, header + 1):
        ws.cell(row=i, column=1, value=label)
        for model in range(1, 7):
            stats = selected_stats(model_rows[(label, model)])
            ame = stats if model <= 3 else stats["ame"]
            write_inference(i, 2 * model, 2 * model + 1, ame)
    print(f"  Created {target_name}: 24 model estimates with wild-bootstrap inference.")


write_wild_summary(wb, "summary_20", "summary_20_wild", wild_records_20)
write_wild_summary(wb, "summary_10", "summary_10_wild", wild_records_10)

assert wb.sheetnames == ["summary_20", "summary_10", "data_regr", "source_data",
                         "robust_high_low", "robust_beta", "robust_gamma1", "robust_gamma2",
                         "shocks_beta", "shocks_gamma1", "shocks_gamma2",
                         "summary_20_wild", "summary_10_wild"], wb.sheetnames
wb.calculation.fullCalcOnLoad = True
wb.calculation.forceFullCalc = True

wb.save(OUTPUT_FILE)
print(f"Saved {OUTPUT_FILE}")


# Excel recalculates all live formulas on opening the workbook. Saving
# in Excel also refreshes the chart caches (openpyxl does not calculate).
print("Open the output workbook in Excel and save it once to refresh formulas and chart caches.")
