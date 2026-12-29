"""
Consolidated DATA COLLECTION script for the GPR/WUI/EPU/TPU/GSCPI AI-
mitigation panel project. Collects EVERY raw data series this project
uses -- GDP, ICT investment, AI investment, national,
semiconductor, MSCI World, and STOXX Europe 600 equity indices, all
five global shock series (WUI, GPR, EPU, TPU, GSCPI), and the AI/ICT-
related HS export data -- and writes them all into a single local
workbook, ai_data.xlsx, with exactly the sheet structure the rest of
this project's scripts (the local-data modeling scripts) expect: gdp,
ict_inv, ai_inv, index_nat, index_sox, index_msci,
index_stoxx600, hs_export, eur_export, wui, gpr, epu, tpu, gscpi, com,
trade_openness, population_growth, productivity_growth, gdp_per_capita,
infl, support, support ext.

THIS SCRIPT DOES NOT MODEL ANYTHING: no panel construction, no local
projections, no IRFs, no regressions, no charts. It is purely a data-
collection/refresh step -- run this whenever the underlying source data
needs updating, then run one of the modeling scripts (which read
ai_data.xlsx as their single local data source) separately.

FUTURE-PROOFING, stated honestly (what is and isn't automatic here):
  - SAMPLE_END is now DYNAMIC (today + a 32-day forward buffer), not a
    hardcoded date -- Eurostat/World Bank/Yahoo Finance sources below
    will pick up newly published data automatically on every run,
    with no manual date bump ever needed again.
  - WUI's dated release URL is discovered from the official WUI data
    page on every run. A WordPress-media lookup and the last known
    working URL are retained as fallbacks, and a staleness warning
    still fires if the selected release itself is unexpectedly old.
  - Both Comext export fetchers request through the current calendar
    year and retain whatever annual observations Eurostat has actually
    published. No manual end-year change is required.
  - State Aid's end year is inferred from the live Scoreboard export.
    The latest year is included once all configured countries are
    present; an incomplete newest release is reported and temporarily
    excluded. Earlier unavailable observations are reported as gaps.
  - Extended government support uses Eurostat annual general-government
    expenditure (D3PAY + D92PAY + D99PAY) and nominal GDP. It requests
    all years from 2000 through the current calendar year and includes
    the latest available annual observations, without extrapolating
    incomplete annual data. It uses D9PAY, the officially reported
    equivalent of D92PAY + D99PAY, when component detail is unavailable.
  - AI incoming investment counts are downloaded automatically from
    ETO's Country Activity Tracker Investment / All AI fields /
    Changes over time view on every run. The script first retrieves
    the public website data that powers that graph, dynamically
    discovering the current versioned assets; if that layout changes,
    it falls back to the tracker's own CSV download button via a
    headless Playwright browser. NOT disclosed/estimated USD values.
    No prepared CSV is required. Playwright and, if necessary,
    Chromium are installed only if the browser fallback is needed.
    ETO's source-year coverage is retained as published and reported;
    the latest year may be incomplete. AI investment shares use Q4 GDP
    where available, otherwise the latest valid quarter in the same year
    and country; direct Excel references are refreshed on every run.
  - ict_inv column J (ict_share_gdp) and hs_export column M (share_gdp)
    are live Excel formulas dividing the existing ICT investment and
    selected HS export numerators by the sum of Q1-Q4 GDP from the
    gdp sheet for the same country and year. Incomplete GDP years are
    left blank until all four quarters are available. GDP is real GDP
    (chain-linked volumes, million EUR); ICT investment is in current-
    price million EUR and HS exports in EUR (converted consistently
    in the denominator). Thus these are ratios to the existing real
    GDP series, not conventional nominal-GDP shares.
  - Six additional national indices use publicly available actual
    index histories rather than unverified Yahoo symbols or ETFs;
    optional index_<ISO2>.csv files override a source when necessary.
    SAX uses the official Bratislava exchange CSV first; a stale
    secondary or local series triggers a warning.
  - Estonia, Latvia and Lithuania each query Nasdaq's official daily
    gross total-return index history through FRED *and* Yahoo Finance.
    Use the source with the most usable consecutive-quarter returns,
    then the most observed quarters and good freshness; prefer FRED
    on a coverage/freshness tie. A recent but truncated Yahoo series
    must never take precedence over a longer usable history. FRED's
    confirmed public histories start in 2008Q4, rather than 2000.
    Direct Nasdaq extended-history downloads require login, so FRED
    is the automatic official-data route. Individual source histories
    are not spliced, rebased, interpolated or silently backfilled.
    Optional index_<ISO2>.csv exchange exports still take precedence.
  - AMECO EC-forecast vintages are handled by the SEPARATE
    collect_ec_forecast_data.py script, not this one -- see that
    script's own docstring for its (also only partially automatable)
    situation.

CONSOLIDATES (fetch logic extracted essentially verbatim, not
rewritten, from each source script -- see each function's docstring
for its original provenance):
    ai_model_WUI_pat_inv.py    -> WUI, GDP, AI investment,
                                   national + semiconductor indices
    ai_model_GPR_pat_inv.py    -> GPR
    ..._TPU_pure_cum.py        -> TPU, ICT investment share
    ..._EPU_pure_cum.py        -> EPU
    ..._GSCPI_pure_cum.py      -> GSCPI
    hs_export.py               -> AI/ICT-related HS2022 export data (Comext)

No pre-supplied ETO CSV files are needed. Optional index_<ISO2>.csv
files remain supported for national equity indices.
"""

import sys
import subprocess
import io
import os
import itertools
import time
import datetime
import json
import uuid
import html
import re
from http.cookies import SimpleCookie
from pathlib import Path
from urllib.parse import urljoin, urlparse, quote, urlencode
from urllib.request import urlopen


def install_if_needed(package, import_name=None):
    import_name = import_name or package
    try:
        __import__(import_name)
    except ImportError:
        print(f"Installing {package} ...")
        subprocess.check_call([sys.executable, "-m", "pip", "install", package])


install_if_needed("requests")
install_if_needed("pandas")
install_if_needed("numpy")
install_if_needed("openpyxl")
install_if_needed("xlsxwriter")
install_if_needed("yfinance")
install_if_needed("websocket-client", "websocket")

import numpy as np
import pandas as pd
import requests
import websocket

# ----------------------------------------------------------------------
# 0. CONFIG -- 20 countries; output order matches the reference workbook
#    (alphabetical by ISO2 country code, not by English country name).
# ----------------------------------------------------------------------

COUNTRY_NAME_MAP = {
    "AT": "Austria", "BE": "Belgium", "CY": "Cyprus", "DE": "Germany",
    "EE": "Estonia", "ES": "Spain", "FI": "Finland", "FR": "France",
    "GR": "Greece", "HR": "Croatia", "IE": "Ireland", "IT": "Italy",
    "LT": "Lithuania", "LU": "Luxembourg", "LV": "Latvia", "MT": "Malta",
    "NL": "Netherlands", "PT": "Portugal", "SI": "Slovenia", "SK": "Slovakia",
}
COUNTRIES = sorted(COUNTRY_NAME_MAP)
# Ordinary Eurostat dissemination datasets use EL for Greece; Comext
# reporter codes and the workbook use GR (both verified in live API probes).
EUROSTAT_GEOS = ["EL" if code == "GR" else code for code in COUNTRIES]
EUROSTAT_TO_ISO2 = {"EL": "GR"}

SAMPLE_START = "2000-01-01"
# SAMPLE_END is now DYNAMIC (today + a small forward buffer), not a
# hardcoded date -- confirmed both usages of SAMPLE_END below (Yahoo
# Finance equity prices, World Bank indicators) are purely HISTORICAL
# data sources with no forward-looking/forecast component, so setting
# this to "today" carries no risk of silently excluding data. The
# +32-day buffer absorbs timezone differences between this machine and
# the data providers, and lets a same-day run still pick up whatever
# has already been published for "today" in a provider's own timezone,
# without needing this constant to be manually bumped ever again.
SAMPLE_END = (datetime.date.today() + datetime.timedelta(days=32)).isoformat()
EUROSTAT_BASE = "https://ec.europa.eu/eurostat/api/dissemination/statistics/1.0/data"

SCRIPT_DIR = Path(__file__).resolve().parent
OUTPUT_FILE = SCRIPT_DIR / "ai_data.xlsx"

# Open the public CAT investment time-series view directly. The tracker
# may additionally preselect a country group; filter its export to exactly
# the configured country names before constructing the workbook sheet.
ETO_COUNTRY_QUERY = quote(",".join(COUNTRY_NAME_MAP[c] for c in COUNTRIES))
ETO_INVESTMENT_URL = (
    f"https://cat.eto.tech/?countries={ETO_COUNTRY_QUERY}"
    "&dataset=Investment&expanded=Changes-over-time"
)
ETO_TIMEOUT_MS = 120_000

NATIONAL_INDEX_TICKERS = {
    "AT": "^ATX",        # ATX, Vienna
    "BE": "^BFX",        # BEL 20, Brussels
    "DE": "^GDAXI",      # DAX, Frankfurt
    "EE": "^OMXT",       # OMX Tallinn Gross Index
    "ES": "^IBEX",       # IBEX 35, Madrid
    "FI": "^OMXH25",     # OMX Helsinki 25
    "FR": "^FCHI",       # CAC 40, Paris
    "GR": "GD.AT",       # Athens Composite Index
    "IE": "^ISEQ",       # ISEQ All Share, Dublin
    "IT": "FTSEMIB.MI",  # FTSE MIB, Milan
    "LT": "^OMXVGI",     # OMX Vilnius Gross Index
    "LV": "^OMXRGI",     # OMX Riga Gross Index
    "NL": "^AEX",        # AEX, Amsterdam
    "PT": "PSI20.LS",    # PSI, Lisbon (not the discontinued ^PSI20)
}

# Actual headline indices, NOT ETF proxies. No Yahoo Finance index
# ticker was verified for the six exchanges below. Use the public
# historical index chart on CountryEconomy, with the Bratislava Stock
# Exchange's own CSV used in preference for SAX. An exchange-supplied
# local CSV can override any source. The second tuple element is the name saved in the ticker
# column of index_nat, so there is no change to the workbook schema.
COUNTRYECONOMY_INDICES = {
    "CY": ("cyprus", "CSE", "https://www.cse.com.cy/"),
    "HR": ("croatia", "CROBEX", "https://zse.hr/en/indeks-366/365?isin=HRZB00ICBEX6&tab=stock_news"),
    "LU": ("luxembourg", "LUXX", "https://www.luxse.com/market-overview/luxse-index/45"),
    "MT": ("malta", "MSE", "https://www.borzamalta.com.mt/publications-and-statistics?category=11"),
    "SI": ("slovenia", "SBITOP", "https://ljse.si/si/indeks/365?isin=SI0026109882&tab=index_history"),
    "SK": ("slovakia", "SAX", "https://www.bsse.sk/bcpb/en/indices/sax-index/"),
}
# Same official Nasdaq benchmarks published on FRED. Always compare their
# historical coverage with Yahoo (not merely the latest date). Public FRED
# daily histories for all three benchmarks begin in November 2008.
# Sources: https://fred.stlouisfed.org/series/NASDAQOMXTGI (OMX Tallinn GI),
#          https://fred.stlouisfed.org/series/NASDAQOMXRGI (OMX Riga GI),
#          https://fred.stlouisfed.org/series/NASDAQOMXVGI (OMX Vilnius GI).
FRED_NATIONAL_INDICES = {
    "EE": "NASDAQOMXTGI", "LV": "NASDAQOMXRGI", "LT": "NASDAQOMXVGI",
}
GREECE_INDEX_FALLBACK = "greece"  # ASE General Index (same as GD.AT)
# If index_<ISO2>.csv is present next to the script, it takes precedence
# for that country. It must contain Date (YYYY-MM-DD) and Close columns
# holding the SAME index's actual daily or quarter-end closing levels.
# Export the full history from the relevant stock exchange, not an ETF.
# For SK, use the Bratislava Stock Exchange CSV first; the CountryEconomy
# SAX fallback ended on 2025-03-31 when checked in December 2026.

HS_CODES = [
    "847150", "847180", "847330",  # computer processing units, other
                                    # automatic data-processing units,
                                    # parts/accessories of heading 8471
    "848610", "848620", "848630", "848640", "848690",  # HS 8486: machines
                                    # and apparatus for the manufacture of
                                    # semiconductor boules/wafers,
                                    # semiconductor devices, electronic
                                    # integrated circuits, or flat panel
                                    # displays (and their parts/accessories)
]
ISO3_TO_ISO2 = {
    "AUT": "AT", "BEL": "BE", "CYP": "CY", "DEU": "DE",
    "EST": "EE", "ESP": "ES", "FIN": "FI", "FRA": "FR",
    "GRC": "GR", "HRV": "HR", "IRL": "IE", "ITA": "IT",
    "LTU": "LT", "LUX": "LU", "LVA": "LV", "MLT": "MT",
    "NLD": "NL", "PRT": "PT", "SVN": "SI", "SVK": "SK",
}
COUNTRIES_ISO3 = [iso3 for iso3, iso2 in ISO3_TO_ISO2.items()]
assert set(ISO3_TO_ISO2.values()) == set(COUNTRIES)
assert set(NATIONAL_INDEX_TICKERS) | set(COUNTRYECONOMY_INDICES) == set(COUNTRIES)

# European Commission State Aid Scoreboard (Qlik public dashboard).
STATE_AID_START_YEAR = 2000
STATE_AID_HOST = "dashboard.tech.ec.europa.eu"
STATE_AID_PREFIX = "/qs_digit_dashboard_mt/public/"
STATE_AID_APP_ID = "8d6e06f5-8793-4d78-88c5-1ab928742900"
STATE_AID_EXPORT_OBJECT_ID = "pxcFPu"


# ----------------------------------------------------------------------
# Shared helpers
# ----------------------------------------------------------------------

def _requests_get_with_retry(url, params=None, timeout=60, max_retries=3, backoff=2.0):
    """
    Thin wrapper around requests.get() that retries on TRANSIENT network
    errors (connection reset, connection aborted, timeout) with
    exponential backoff, instead of letting the whole run crash on the
    first hiccup. From ai_model_WUI_pat_inv.py -- motivated there by
    Eurostat's API intermittently resetting the connection mid-response
    on an otherwise valid request. Does NOT retry on HTTP error status
    codes beyond transient-connection-level.
    """
    last_exc = None
    for attempt in range(1, max_retries + 1):
        try:
            r = requests.get(url, params=params, timeout=timeout)
            r.raise_for_status()
            return r
        except (requests.exceptions.ConnectionError, requests.exceptions.Timeout) as e:
            last_exc = e
            if attempt < max_retries:
                wait = backoff ** attempt
                print(f"  [!] Network error on attempt {attempt}/{max_retries} "
                      f"({e.__class__.__name__}: {e}) -- retrying in {wait:.0f}s...")
                time.sleep(wait)
            else:
                print(f"  [!] Network error on final attempt {attempt}/{max_retries} "
                      f"({e.__class__.__name__}) -- giving up. This is usually "
                      f"transient server-side flakiness -- simply re-running the "
                      f"script often succeeds.")
    raise last_exc


def eurostat_json_to_df(dataset, params, base_url=None):
    """Fetch and flatten a Eurostat JSON-stat response into a long DataFrame.
    base_url: override for the standard Eurostat dissemination endpoint --
    used for DS-prefixed Comext/Prodcom datasets, which are served from a
    DIFFERENT API base (.../api/comext/dissemination/... instead of
    .../api/dissemination/...); see fetch_eur_export_data() below."""
    url = f"{base_url or EUROSTAT_BASE}/{dataset}"
    r = requests.get(url, params=params, timeout=60)
    r.raise_for_status()
    js = r.json()

    required_keys = {"dimension", "id", "size", "value"}
    missing = required_keys - js.keys()
    if missing:
        raise ValueError(
            f"Eurostat response for dataset '{dataset}' is missing "
            f"{missing} -- this dataset/param combination likely matched "
            f"zero observations, or the dataset code is wrong.\n"
            f"Requested URL: {r.url}\n"
            f"Raw response keys: {list(js.keys())}\n"
            f"Raw response (first 1000 chars): {str(js)[:1000]}"
        )

    dims = js["dimension"]
    dim_ids = js["id"]
    values = js["value"]

    idx_lists = []
    for d in dim_ids:
        cat = dims[d]["category"]
        order = sorted(cat["index"].items(), key=lambda kv: kv[1])
        idx_lists.append([k for k, _ in order])

    if isinstance(values, list):
        values = {str(i): v for i, v in enumerate(values) if v is not None}

    rows = []
    for flat_i, combo in enumerate(itertools.product(*idx_lists)):
        v = values.get(str(flat_i))
        if v is None:
            continue
        rows.append(dict(zip(dim_ids, combo), value=v))

    if not rows:
        available = {d: list(dims[d]["category"]["index"].keys()) for d in dim_ids}
        raise ValueError(
            f"Eurostat returned zero non-null observations for dataset "
            f"'{dataset}' with params={params}.\n"
            f"Requested URL: {r.url}\n"
            f"Valid categories per dimension in this dataset (check your "
            f"filter values against these): {available}"
        )

    df = pd.DataFrame(rows)
    if "geo" in df.columns:
        df["geo"] = df["geo"].replace(EUROSTAT_TO_ISO2)
    return df


def _comext_dimension_categories(dataset, params, base_url):
    """
    Runs a Comext/Eurostat query and returns {dimension_id: {code: label}}
    for EVERY dimension in the response, regardless of whether any actual
    observations matched -- used as a DISCOVERY step (see
    _discover_cpa_codes() below) to find the real, valid codes
    for a dimension in a dataset whose exact code notation isn't known
    in advance, rather than guessing at a code and hoping it's right.
    Unlike eurostat_json_to_df(), this does NOT raise when zero rows
    match; a dimension's code list is still present and usable in that
    case (which is exactly the situation this function is FOR).
    """
    url = f"{base_url}/{dataset}"
    r = requests.get(url, params=params, timeout=60)
    r.raise_for_status()
    js = r.json()
    if "dimension" not in js or "id" not in js:
        raise ValueError(
            f"_comext_dimension_categories: response for '{dataset}' has no "
            f"'dimension'/'id' keys at all (not even a structure-only "
            f"response) -- params={params}. Raw response (first 1000 chars): "
            f"{str(js)[:1000]}"
        )
    dims = js["dimension"]
    result = {}
    for d in js["id"]:
        cat = dims[d]["category"]
        labels = cat.get("label", {})
        codes = list(cat["index"].keys())
        result[d] = {c: labels.get(c, c) for c in codes}
    return result


def _discover_cpa_codes(reporter_probe, dataset, base_url, probe_year, all_reporters):
    """
    Discovers the REAL product codes for CPA groups 26.1, 26.2, 28.99,
    "total", and the REAL intra-EU partner code, in this specific Comext
    dataset -- by running one query with NO product/partner filter (a
    single reporter/flow/year, so the request stays small), then VALIDATING
    each candidate product code with its own small query that actually
    includes it as a filter value (rather than trusting the structure
    listing alone). ALSO probes whether "+"-joining multiple values into
    one request actually works for the reporter and product dimensions in
    this dataset, so the caller can use far fewer, larger requests when it
    does, instead of always falling back to one request per value.

    Live-run problems that drove this design:
    1. This project's original guesses at the product code notation
       (e.g. "CPA22_26.1") were confirmed WRONG. A later attempt found
       candidate codes ("261" etc.) via the STRUCTURE listing (the set
       of categories Eurostat declares for the product dimension), but
       those candidates STILL matched zero observations when actually
       submitted as filter values -- meaning appearing in the structure
       listing does not guarantee a code works as a filter value here.
       This function now VALIDATES each candidate with its own query.
    2. The assumed intra-EU partner code "EU27_2020" was NEVER
       recognized in any live run, while "EXT_EU27_2020" (extra-EU) was
       -- following that same "EXT_"-prefix pattern, this function also
       discovers the intra-EU code by label-matching ("intra" in the
       partner label) rather than assuming "EU27_2020".
    3. "+"-joining multiple reporter OR product values into one request
       was separately confirmed, in a live run, to silently match zero
       observations for BOTH dimensions -- forcing one request per
       individual value, which is safe but multiplies the request count
       by (countries x products) and made a full 2000-2025 fetch far too
       slow. This function now tests each dimension's joinability
       directly, so the fetch only pays that cost where it's genuinely
       required.

    Returns (product_code_map, intra_partner_code, reporter_can_join,
    product_can_join):
      product_code_map: {"26.1": code_or_None, "26.2": ..., "28.99": ...,
                          "total": ...} -- a None value means no VALIDATED
                          code was found for that target.
      intra_partner_code: the discovered code, or None if not found.
      reporter_can_join / product_can_join: True if "+"-joining multiple
        values for that dimension returned data for more than one of
        them in a live probe -- False if not (or if the probe itself
        failed), meaning the caller should request one value at a time.
    """
    structure_params = {
        "format": "JSON", "freq": "A", "reporter": reporter_probe,
        "flow": "2", "indicators": "VALUE_EUR", "time": str(probe_year),
    }
    cats = _comext_dimension_categories(dataset, structure_params, base_url)
    product_cats = cats.get("product", {})
    partner_cats = cats.get("partner", {})
    if not product_cats or not partner_cats:
        print(f"  [!] WARNING: structure-discovery query returned no "
              f"product and/or partner categories at all -- the reporter "
              f"code ('{reporter_probe}') or another fixed parameter may "
              f"ALSO be wrong. Raw categories returned: {cats}")
        return {}, None, False, False

    # Discover the intra-EU partner code by label match (we already know
    # "EXT_EU27_2020" -> extra-EU from a prior live run; find its
    # sibling here rather than assuming "EU27_2020").
    intra_partner = None
    for code, label in partner_cats.items():
        if "intra" in str(label).lower() or "intra" in str(code).lower():
            intra_partner = code
            break
    if intra_partner is None:
        print(f"  [!] WARNING: could not find an intra-EU partner code "
              f"among {len(partner_cats)} partner categories: {partner_cats}")

    # Candidate product codes by label/code pattern match.
    targets = {"26.1": ["26.1", "26_1", "261"], "26.2": ["26.2", "26_2", "262"],
               "28.99": ["28.99", "28_99", "2899"], "total": ["total"]}
    candidates = {}
    for target, patterns in targets.items():
        for code, label in product_cats.items():
            code_l, label_l = str(code).lower(), str(label).lower()
            if any(p in code_l or p in label_l for p in patterns):
                candidates[target] = code
                break
    print(f"  [diagnostic] CPA product-code candidates from structure "
          f"listing: {candidates} (validating each against a real query "
          f"next -- appearing in the structure listing does not guarantee "
          f"a code resolves data)")

    # VALIDATE each candidate with its own small query (single reporter,
    # single product, the discovered extra-EU partner as a known-good
    # partner value) -- confirms the code actually returns data, not just
    # that Eurostat's dimension listing mentions it.
    resolved = {}
    for target, code in candidates.items():
        probe_params = {
            "format": "JSON", "freq": "A", "reporter": reporter_probe,
            "partner": "EXT_EU27_2020", "product": code, "flow": "2",
            "indicators": "VALUE_EUR", "time": str(probe_year),
        }
        try:
            eurostat_json_to_df(dataset, probe_params, base_url=base_url)
            resolved[target] = code
        except ValueError:
            print(f"  [!] WARNING: candidate product code '{code}' for "
                  f"'{target}' appeared in the structure listing but "
                  f"returned zero observations when actually queried -- "
                  f"treating it as unresolved.")
            resolved[target] = None
        except requests.exceptions.HTTPError as e:
            print(f"  [!] WARNING: validating candidate product code "
                  f"'{code}' for '{target}' failed with an HTTP error "
                  f"({e}) rather than a clean zero-match -- treating it "
                  f"as unresolved.")
            resolved[target] = None
    for target in targets:
        resolved.setdefault(target, None)

    print(f"  [diagnostic] CPA product-code discovery result (validated): "
          f"{resolved}; intra-EU partner code: {intra_partner!r}")

    if intra_partner is None or any(v is None for v in resolved.values()):
        # Can't usefully probe joinability without a full, valid set of
        # codes to test with -- the caller will raise on the unresolved
        # codes anyway, so just report no-join-support conservatively.
        return resolved, intra_partner, False, False

    # PROBE JOINABILITY: does "+"-joining multiple reporters, or multiple
    # products, into one request actually return data for more than one
    # of them? Tested against the already-known-good EXT_EU27_2020
    # partner and the validated product codes, at the same probe_year.
    all_product_codes = "+".join(resolved.values())
    product_can_join = _probe_multi_value_support(
        dataset, base_url, "product", all_product_codes,
        {"format": "JSON", "freq": "A", "reporter": reporter_probe,
         "partner": "EXT_EU27_2020", "flow": "2", "indicators": "VALUE_EUR",
         "time": str(probe_year)},
        expected_count=2)

    joined_reporters = "+".join(all_reporters)
    reporter_can_join = len(all_reporters) < 2 or _probe_multi_value_support(
        dataset, base_url, "reporter", joined_reporters,
        {"format": "JSON", "freq": "A", "partner": "EXT_EU27_2020",
         "product": resolved["total"], "flow": "2", "indicators": "VALUE_EUR",
         "time": str(probe_year)},
        expected_count=2)

    print(f"  [diagnostic] Multi-value join support: reporter="
          f"{reporter_can_join}, product={product_can_join} -- requests "
          f"will be batched accordingly to minimise their number.")
    return resolved, intra_partner, reporter_can_join, product_can_join


def _probe_multi_value_support(dataset, base_url, dimension, joined_value,
                                other_params, expected_count):
    """
    Tests whether "+"-joining several values into ONE request for a given
    dimension actually works in this dataset, by running a single probe
    query and checking it returns data for MORE THAN ONE distinct value
    of that dimension (not just that the query succeeds at all, since a
    query can return non-zero rows for only the first/one value even when
    the "+"-join itself is silently ignored or partially honoured).

    This exists because live testing repeatedly showed that "+"-joining
    multiple reporter or product values into one Comext DS-059366 request
    silently matched zero observations, forcing this project to fall back
    to one request per individual value -- which is safe but drastically
    increases the number of HTTP requests (and therefore run time) for a
    26-year x 10-country x 4-product x 2-partner fetch. Rather than
    assuming multi-value joins never work and always paying that cost,
    this function checks ONCE whether they happen to work for THIS
    dimension in THIS dataset (they might, depending on the specific
    combination of other filters) and lets the caller use the cheaper
    joined-request approach when they do.

    Returns True only if the probe response actually contains more than
    one distinct value for `dimension` -- not just a non-empty response.
    """
    params = dict(other_params)
    params[dimension] = joined_value
    try:
        df = eurostat_json_to_df(dataset, params, base_url=base_url)
    except (ValueError, requests.exceptions.HTTPError):
        return False
    col = next((c for c in df.columns if c.lower() == dimension), None)
    if col is None:
        return False
    return df[col].nunique() >= expected_count


def _yf_close_series(ticker):
    """
    yfinance (recent versions) returns a MultiIndex-column DataFrame even
    for a single ticker unless told otherwise, so
    yf.download(ticker, ...)["Close"] can come back as a one-column
    DataFrame rather than a Series, which silently breaks a later
    .rename("some_name") call. Force a genuine Series here.
    """
    import yfinance as yf
    px = yf.download(ticker, start=SAMPLE_START, end=SAMPLE_END, progress=False)["Close"]
    if isinstance(px, pd.DataFrame):
        px = px.squeeze("columns")
    return px


# ----------------------------------------------------------------------
# 1. Global shock series -- WUI, GPR, EPU, TPU, GSCPI
# ----------------------------------------------------------------------

WUI_DATA_PAGE = "https://worlduncertaintyindex.com/data/"
WUI_MEDIA_API = "https://worlduncertaintyindex.com/wp-json/wp/v2/media"
WUI_LAST_KNOWN_URL = (
    "https://worlduncertaintyindex.com/wp-content/uploads/2026/07/"
    "WUI_Data.xlsx"
)


def _wui_download_candidates():
    """Return current WUI workbook URLs, newest/most authoritative first."""
    candidates = []

    # Primary route: the official data page always links the current
    # quarterly workbook even though its dated wp-content URL changes.
    try:
        page = _requests_get_with_retry(WUI_DATA_PAGE, timeout=60)
        for href in re.findall(r"href\s*=\s*['\"]([^'\"]+)['\"]", page.text,
                               flags=re.IGNORECASE):
            url = urljoin(WUI_DATA_PAGE, html.unescape(href))
            if Path(urlparse(url).path).name.lower() == "wui_data.xlsx":
                candidates.append(url)
    except (requests.exceptions.RequestException, ValueError) as exc:
        print(f"  [!] WUI data-page discovery failed ({exc}); trying the "
              "WordPress media catalogue.")

    # Secondary route: the site's media catalogue often exposes the newest
    # upload even if the HTML layout of the data page changes.
    try:
        media = _requests_get_with_retry(
            WUI_MEDIA_API,
            params={"search": "WUI_Data", "per_page": 100,
                    "orderby": "date", "order": "desc"},
            timeout=60,
        ).json()
        if isinstance(media, list):
            for item in media:
                url = item.get("source_url", "") if isinstance(item, dict) else ""
                if Path(urlparse(url).path).name.lower() == "wui_data.xlsx":
                    candidates.append(url)
    except (requests.exceptions.RequestException, ValueError) as exc:
        print(f"  [!] WUI media-catalogue discovery failed ({exc}); using "
              "the remaining candidate URL(s).")

    # This keeps a temporary website or API-layout failure from blocking an
    # otherwise reproducible run. Staleness is checked after parsing.
    candidates.append(WUI_LAST_KNOWN_URL)
    return list(dict.fromkeys(candidates))


def fetch_wui_global():
    """
    Quarterly Global World Uncertainty Index (WUI), GDP-weighted average
    across countries. The current release URL is discovered automatically
    from the official data page/WordPress catalogue on every run.
    """
    errors = []
    df = None
    selected_url = None

    for url in _wui_download_candidates():
        try:
            response = _requests_get_with_retry(url, timeout=60)
            candidate = pd.read_excel(
                io.BytesIO(response.content), sheet_name="F1", header=2)
            cols_upper = [str(c).strip().upper() for c in candidate.columns]
            date_col = next(
                (c for c, cu in zip(candidate.columns, cols_upper)
                 if cu == "YEAR"), None)
            value_col = next(
                (c for c, cu in zip(candidate.columns, cols_upper)
                 if cu == "WUI"), None)
            if date_col is None or value_col is None:
                raise ValueError(
                    "expected YEAR/WUI columns in sheet F1 at header row 2; "
                    f"found {list(candidate.columns)}")

            parsed = candidate[[date_col, value_col]].rename(
                columns={date_col: "quarter_raw", value_col: "wui_global"})
            parsed["wui_global"] = pd.to_numeric(
                parsed["wui_global"], errors="coerce")

            def _parse_quarter(value):
                if pd.isna(value):
                    return pd.NaT
                if isinstance(value, pd.Timestamp):
                    return value.to_period("Q")
                text = str(value).strip().upper().replace(" ", "")
                try:
                    return pd.Period(text, freq="Q")
                except Exception:
                    try:
                        return pd.Timestamp(value).to_period("Q")
                    except Exception:
                        return pd.NaT

            parsed["quarter"] = parsed["quarter_raw"].apply(_parse_quarter)
            parsed = parsed.dropna(
                subset=["quarter", "wui_global"]).sort_values("quarter")
            if parsed.empty:
                raise ValueError("zero valid quarter/value rows after parsing")
            df = parsed
            selected_url = url
            break
        except (requests.exceptions.RequestException, ValueError, KeyError,
                OSError, ImportError) as exc:
            errors.append(f"{url}: {exc}")

    if df is None:
        raise RuntimeError(
            "fetch_wui_global: no discovered WUI workbook could be read. "
            "Attempts:\n  - " + "\n  - ".join(errors))

    print(f"  [diagnostic] WUI source selected automatically: {selected_url}")
    print(f"  [diagnostic] WUI: {len(df)} quarters, "
          f"{df['quarter'].min()}-{df['quarter'].max()}.")

    # WUI normally updates quarterly. Discovery can still return an old file
    # during a website publishing error, so retain an explicit freshness check.
    latest_quarter_end = df["quarter"].max().end_time.date()
    staleness_days = (datetime.date.today() - latest_quarter_end).days
    if staleness_days > 270:
        print(f"  [!] WARNING: the automatically discovered WUI release ends "
              f"in {df['quarter'].max()}, {staleness_days} days behind today. "
              f"Check {WUI_DATA_PAGE} for a publication problem or changed "
              "workbook format.")
    return df[["quarter", "wui_global"]]


def fetch_gpr_global():
    """
    Monthly global GPR index, Caldara & Iacoviello, resampled to
    quarterly (mean). Source: matteoiacoviello.com/gpr_files/data_gpr_export.xls
    From ai_model_GPR_pat_inv.py.
    """
    url = "https://www.matteoiacoviello.com/gpr_files/data_gpr_export.xls"
    r = requests.get(url, timeout=60)
    r.raise_for_status()
    df = pd.read_excel(io.BytesIO(r.content))
    df["month"] = pd.to_datetime(df["month"])
    df = df[["month", "GPR"]].rename(columns={"GPR": "gpr_global"})
    df = df.set_index("month")
    q = df.resample("QE").mean()
    q.index = q.index.to_period("Q")
    q = q.reset_index().rename(columns={"month": "quarter"})
    print(f"  [diagnostic] GPR: {len(q)} quarters, "
          f"{q['quarter'].min()}-{q['quarter'].max()}.")
    return q[["quarter", "gpr_global"]]


def fetch_epu_global():
    """
    Monthly Global Economic Policy Uncertainty (GEPU_current) index,
    Baker, Bloom & Davis, resampled to quarterly (mean).
    Source: policyuncertainty.com/media/Global_Policy_Uncertainty_Data.xlsx
    From ..._EPU_pure_cum.py.
    """
    url = "https://www.policyuncertainty.com/media/Global_Policy_Uncertainty_Data.xlsx"
    r = requests.get(url, timeout=60)
    r.raise_for_status()

    df = None
    for header_guess in (0, 1, 2, 3):
        try:
            candidate = pd.read_excel(io.BytesIO(r.content), header=header_guess)
        except Exception:
            continue
        cols = list(candidate.columns)
        value_col = next((c for c in cols if str(c).strip() == "GEPU_current"), None)
        if value_col is None:
            continue

        cols_upper = [str(c).strip().upper() for c in cols]
        year_col = next((c for c, cu in zip(cols, cols_upper) if cu == "YEAR"), None)
        month_col = next((c for c, cu in zip(cols, cols_upper) if cu == "MONTH"), None)
        date_col = next((c for c, cu in zip(cols, cols_upper) if cu == "DATE"), None)

        if year_col is not None and month_col is not None:
            yr = pd.to_numeric(candidate[year_col], errors="coerce")
            mo = pd.to_numeric(candidate[month_col], errors="coerce")
            valid = yr.notna() & mo.notna()
            if valid.sum() == 0:
                continue
            quarter = pd.PeriodIndex(
                pd.to_datetime(dict(year=yr[valid].astype(int), month=mo[valid].astype(int), day=1)),
                freq="M",
            ).asfreq("Q")
            df = pd.DataFrame({
                "quarter": quarter,
                "epu_global": candidate.loc[valid, value_col].values,
            })
            break
        elif date_col is not None:
            parsed_date = pd.to_datetime(candidate[date_col], errors="coerce")
            valid = parsed_date.notna()
            if valid.sum() == 0:
                continue
            quarter = parsed_date[valid].dt.to_period("Q")
            df = pd.DataFrame({
                "quarter": quarter.values,
                "epu_global": candidate.loc[valid, value_col].values,
            })
            break

    if df is None:
        sheets = pd.read_excel(io.BytesIO(r.content), sheet_name=None, header=None, nrows=5)
        raise ValueError(
            "fetch_epu_global: could not locate 'GEPU_current' alongside a "
            "usable date column across header rows 0-3. First 5 raw rows "
            f"of every sheet: { {name: d.values.tolist() for name, d in sheets.items()} }."
        )

    df["epu_global"] = pd.to_numeric(df["epu_global"], errors="coerce")
    df = df.dropna(subset=["quarter", "epu_global"]).sort_values("quarter")

    if df.empty:
        raise ValueError("fetch_epu_global: zero valid (quarter, value) rows after parsing.")

    q = df.groupby("quarter")["epu_global"].mean().reset_index()
    print(f"  [diagnostic] EPU: {len(q)} quarters, "
          f"{q['quarter'].min()}-{q['quarter'].max()}.")
    return q[["quarter", "epu_global"]]


def fetch_tpu_global():
    """
    Quarterly Trade Policy Uncertainty (TPU) index, Caldara, Iacoviello,
    Molligo, Prestipino & Raffo (JME 2020). Already quarterly at source.
    Source: matteoiacoviello.com/tpu_files/tpu_web_latest.xlsx,
    sheet "TPU_QUARTERLY", column "TPUQ". From ..._TPU_pure_cum.py.
    """
    url = "https://www.matteoiacoviello.com/tpu_files/tpu_web_latest.xlsx"
    r = requests.get(url, timeout=60)
    r.raise_for_status()

    df = None
    for header_guess in (0, 1, 2, 3):
        try:
            candidate = pd.read_excel(io.BytesIO(r.content), sheet_name="TPU_QUARTERLY",
                                       header=header_guess)
        except Exception:
            continue
        cols = list(candidate.columns)
        cols_upper = [str(c).strip().upper() for c in cols]
        value_col = next((c for c, cu in zip(cols, cols_upper) if cu == "TPUQ"), None)
        if value_col is None or len(cols) < 2:
            continue
        date_col = cols[0] if cols[0] != value_col else cols[1]

        def _parse_quarter(v):
            if pd.isna(v):
                return pd.NaT
            if isinstance(v, pd.Timestamp):
                return v.to_period("Q")
            s = str(v).strip().upper().replace(" ", "")
            try:
                return pd.Period(s, freq="Q")
            except Exception:
                try:
                    return pd.Timestamp(v).to_period("Q")
                except Exception:
                    return pd.NaT

        parsed_quarter = candidate[date_col].apply(_parse_quarter)
        value_numeric = pd.to_numeric(candidate[value_col], errors="coerce")
        valid = parsed_quarter.notna() & value_numeric.notna()
        if valid.sum() == 0:
            continue

        df = pd.DataFrame({
            "quarter": parsed_quarter[valid].values,
            "tpu_global": value_numeric[valid].values,
        })
        break

    if df is None:
        sheets = pd.read_excel(io.BytesIO(r.content), sheet_name=None, header=None, nrows=5)
        raise ValueError(
            "fetch_tpu_global: could not locate a 'TPUQ' column with a "
            "parseable date column in sheet 'TPU_QUARTERLY' across header "
            f"rows 0-3. First 5 raw rows: { {name: d.values.tolist() for name, d in sheets.items()} }."
        )

    df = df.dropna(subset=["quarter", "tpu_global"]).sort_values("quarter")
    if df.empty:
        raise ValueError("fetch_tpu_global: zero valid (quarter, value) rows after parsing.")

    print(f"  [diagnostic] TPU: {len(df)} quarters, "
          f"{df['quarter'].min()}-{df['quarter'].max()}.")
    return df[["quarter", "tpu_global"]]


def fetch_gscpi_global():
    """
    Monthly Global Supply Chain Pressure Index (GSCPI), NY Fed (Benigno,
    di Giovanni, Groen & Noble, 2022), resampled to quarterly (mean).
    Source: newyorkfed.org/medialibrary/research/interactives/gscpi/downloads/gscpi_data.xlsx
    From ..._GSCPI_pure_cum.py.
    """
    url = ("https://www.newyorkfed.org/medialibrary/research/interactives/"
           "gscpi/downloads/gscpi_data.xlsx")
    r = requests.get(url, timeout=60)
    r.raise_for_status()

    sheets = pd.read_excel(io.BytesIO(r.content), sheet_name=None)

    df = None
    for sheet_name, raw in sheets.items():
        for header_guess in (0, 1, 2, 3, 4):
            try:
                candidate = pd.read_excel(io.BytesIO(r.content), sheet_name=sheet_name,
                                           header=header_guess)
            except Exception:
                continue
            cols_upper = [str(c).strip().upper() for c in candidate.columns]
            date_col = next((c for c, cu in zip(candidate.columns, cols_upper)
                              if cu in ("DATE", "MONTH") or "DATE" in cu), None)
            value_col = next((c for c, cu in zip(candidate.columns, cols_upper)
                               if cu == "GSCPI" or "GSCPI" in cu), None)
            if date_col is not None and value_col is not None:
                df = candidate[[date_col, value_col]].rename(
                    columns={date_col: "month", value_col: "gscpi_global"}
                )
                break
        if df is not None:
            break

    if df is None:
        raise ValueError(
            "fetch_gscpi_global: could not locate a Date/GSCPI-style column "
            "pair. Sheets and columns found: "
            f"{ {name: list(d.columns) for name, d in sheets.items()} }."
        )

    df["month"] = pd.to_datetime(df["month"], errors="coerce")
    df["gscpi_global"] = pd.to_numeric(df["gscpi_global"], errors="coerce")
    df = df.dropna(subset=["month", "gscpi_global"]).sort_values("month")
    if df.empty:
        raise ValueError("fetch_gscpi_global: zero valid (date, value) rows after parsing.")

    df = df.set_index("month")
    q = df.resample("QE").mean()
    q.index = q.index.to_period("Q")
    q = q.reset_index().rename(columns={"month": "quarter"})
    print(f"  [diagnostic] GSCPI: {len(q)} quarters, "
          f"{q['quarter'].min()}-{q['quarter'].max()}.")
    return q[["quarter", "gscpi_global"]]


def fetch_commodity_price_index():
    """
    Global Price Index of All Commodities (IMF, series PALLFNFINDEXQ) --
    already quarterly at source, index points, not seasonally adjusted.
    Covers the full commodity basket INCLUDING oil and natural gas
    (alongside metals, food, agricultural raw materials, etc.), unlike
    e.g. WWOPI (oil-only) or WWFPI (food-only) -- this is the broad,
    all-commodities headline index specifically.
    Source: https://fred.stlouisfed.org/series/PALLFNFINDEXQ

    Downloaded via FRED's public CSV export endpoint
    (fredgraph.csv?id=<series>) -- no API key required, a well-
    established, widely-used FRED access pattern (confirmed via
    multiple independent public examples using this exact URL format).
    FRED marks missing observations with "." in this export, which
    pandas' default read_csv would keep as the literal string "." --
    coerced to NaN explicitly below.
    """
    url = "https://fred.stlouisfed.org/graph/fredgraph.csv"
    params = {"id": "PALLFNFINDEXQ"}

    max_attempts = 4
    r = None
    for attempt in range(1, max_attempts + 1):
        try:
            r = requests.get(url, params=params, timeout=60)
            r.raise_for_status()
            break
        except requests.exceptions.RequestException as e:
            if attempt == max_attempts:
                raise SystemExit(
                    f"\nfetch_commodity_price_index: network request failed "
                    f"after {max_attempts} attempts: {e.__class__.__name__}: {e}"
                )
            wait_s = 5 * (3 ** (attempt - 1))  # 5s, 15s, 45s
            print(f"  [!] Attempt {attempt}/{max_attempts} failed "
                  f"({e.__class__.__name__}: {e}) -- retrying in {wait_s}s...")
            time.sleep(wait_s)

    df = pd.read_csv(io.StringIO(r.text))
    cols_upper = {str(c).strip().upper(): c for c in df.columns}
    value_col = cols_upper.get("PALLFNFINDEXQ")
    date_col = cols_upper.get("DATE") or cols_upper.get("OBSERVATION_DATE")
    if date_col is None and value_col is not None and len(df.columns) == 2:
        date_col = [c for c in df.columns if c != value_col][0]
    if date_col is None or value_col is None:
        raise ValueError(
            f"fetch_commodity_price_index: could not identify the date "
            f"and/or 'PALLFNFINDEXQ' value column. Actual columns: "
            f"{list(df.columns)}."
        )

    df = df[[date_col, value_col]].rename(
        columns={date_col: "date", value_col: "commodity_price_index"}
    )
    df["date"] = pd.to_datetime(df["date"], errors="coerce")
    df["commodity_price_index"] = pd.to_numeric(df["commodity_price_index"], errors="coerce")
    df = df.dropna(subset=["date", "commodity_price_index"])
    if df.empty:
        raise ValueError(
            "fetch_commodity_price_index: zero valid rows after parsing "
            "the FRED CSV export."
        )

    df["quarter"] = df["date"].dt.to_period("Q")
    df = df.sort_values("quarter")
    print(f"  [diagnostic] Global commodity price index (PALLFNFINDEXQ): "
          f"{len(df)} quarters, {df['quarter'].min()}-{df['quarter'].max()}.")
    return df[["quarter", "commodity_price_index"]]


# ----------------------------------------------------------------------
# 2. GDP (raw level only -- growth-rate derivation is modeling logic,
#    out of scope for this data-collection-only script)
# ----------------------------------------------------------------------

def fetch_gdp_level():
    """
    Quarterly real GDP, chain-linked volumes, seasonally & calendar
    adjusted. Eurostat dataset namq_10_gdp. From
    ai_model_WUI_pat_inv.py's fetch_gdp_growth_yoy() -- growth-rate
    (dgdp) computation removed here since that's a modeling-time
    transformation, not raw data; only gdp_level is collected.
    """
    params = {
        "format": "JSON",
        "na_item": "B1GQ",
        "unit": "CLV10_MEUR",
        "s_adj": "SCA",
        "geo": EUROSTAT_GEOS,
        "sinceTimePeriod": "2000-Q1",
    }
    df = eurostat_json_to_df("namq_10_gdp", params)
    df = df.rename(columns={"geo": "country", "time": "quarter"})
    df["quarter"] = pd.PeriodIndex(df["quarter"], freq="Q")
    df["gdp_level"] = pd.to_numeric(df["value"], errors="coerce")
    df = df[["country", "quarter", "gdp_level"]].dropna().sort_values(["country", "quarter"])
    # CRITICAL: reset_index(drop=True) after sort_values() -- without
    # this, the DataFrame's index keeps its PRE-SORT values, which no
    # longer match each row's actual POSITION after sorting. Any code
    # elsewhere in this script that computes an Excel row number from
    # gdp_df.index[mask] (e.g. the ai_inv "share" formula-writing logic
    # in main(), which looks up a specific country's Q4 row) would then
    # silently point at the WRONG row -- confirmed live: cell D2 in
    # ai_inv pointed at gdp!C807 (Italy's 2015Q4 row) instead of the
    # correct gdp!C65 (Austria's own 2015Q4 row), because match
    # position 63 (AT's own pre-sort index) no longer corresponded to
    # Excel row 65 once the DataFrame had been re-sorted. Fixed here at
    # the source, since gdp_df is reused by multiple downstream
    # functions, not just patched at each individual call site.
    df = df.reset_index(drop=True)
    print(f"  [diagnostic] GDP level: {len(df)} country-quarter rows across "
          f"{df['country'].nunique()} countries.")
    return df


# ----------------------------------------------------------------------
# 3. ICT investment share of GFCF
# ----------------------------------------------------------------------

def fetch_ict_investment_share():
    """
    (ICT equipment + computer software/databases) GFCF as % of total
    GFCF, annual, per country. Eurostat dataset nama_10_a64_p5, filtered
    to nace_r2="TOTAL". From ..._TPU_pure_cum.py.

    ALSO fetches three additional asset-type breakdowns, reported
    alongside (NOT folded into the ict_share numerator/denominator --
    that computation is unchanged): N112G_secJ, "Other buildings and
    structures" gross fixed capital formation WITHIN NACE Rev.2 Section
    J (Information and communication) specifically; N117G_secJ,
    "Intellectual property products" gross fixed capital formation,
    same Section J restriction; and N1173G_secJ, "Computer software and
    databases" gross fixed capital formation, same Section J
    restriction (the Section-J-specific counterpart to the economy-wide
    N1173G already used in the ict_share numerator above -- a DIFFERENT
    number from N1173G, not a duplicate of it).

    SECTOR FILTER, stated clearly (a correction from an earlier
    version): these three series use nace_r2="J" (NOT "TOTAL" like the
    ICT-share numerator/denominator above) -- i.e. investment in these
    asset types made BY THE INFORMATION-AND-COMMUNICATION SECTOR
    ITSELF specifically (e.g. data centres, broadcasting studios,
    telecom network infrastructure, and software/IP developed within
    that sector), not economy-wide investment in these asset types.
    This needs its OWN separate Eurostat call (params_sector_j below),
    since it uses a different nace_r2 filter than the params_num/
    params_den calls that feed ict_share.

    CODE CORRECTION: the codes "N112" and "N117" (without the "G"
    suffix) were tried first and came back completely empty -- Eurostat's
    asset10 vocabulary (confirmed directly against
    https://dd.eionet.europa.eu/vocabulary/eurostat/asset10/) uses a
    G(ross)/N(et) suffix on EVERY code in this classification, matching
    the convention already used by N1132G/N1173G/N11G elsewhere in this
    same function -- "N112"/"N117" simply aren't valid codes in this
    vocabulary at all, which is why Eurostat silently returned nothing
    for them rather than erroring. N112G and N117G (confirmed via
    Eurostat's own vocabulary listing AND independently via published
    academic usage, e.g. the EU KLEMS/InteVoi methodology and a
    ScienceDirect infrastructure-investment paper both using
    "N112G Other buildings and structures" by that exact name) are the
    correct codes.
    """
    params_num = {
        "format": "JSON", "unit": "CP_MEUR", "nace_r2": "TOTAL",
        "asset10": ["N1132G", "N1173G"], "geo": EUROSTAT_GEOS, "sinceTimePeriod": "2000",
    }
    params_den = {
        "format": "JSON", "unit": "CP_MEUR", "nace_r2": "TOTAL",
        "asset10": "N11G", "geo": EUROSTAT_GEOS, "sinceTimePeriod": "2000",
    }
    params_sector_j = {
        "format": "JSON", "unit": "CP_MEUR", "nace_r2": "J",
        "asset10": ["N112G", "N117G", "N1173G"], "geo": EUROSTAT_GEOS, "sinceTimePeriod": "2000",
    }
    raw_num = eurostat_json_to_df("nama_10_a64_p5", params_num)
    raw_den = eurostat_json_to_df("nama_10_a64_p5", params_den)
    raw_sector_j = eurostat_json_to_df("nama_10_a64_p5", params_sector_j)

    for name, d in (("N1132G+N1173G", raw_num), ("N11G", raw_den),
                     ("N112G+N117G+N1173G, nace_r2=J", raw_sector_j)):
        d.rename(columns={"geo": "country", "time": "year"}, inplace=True)
        missing = {"country", "year"} - set(d.columns)
        if missing:
            raise ValueError(
                f"fetch_ict_investment_share ({name} call): expected columns "
                f"{missing} not found. Actual columns: {list(d.columns)}."
            )
        d["value"] = pd.to_numeric(d["value"], errors="coerce")
        d["year"] = d["year"].astype(int)

    num_wide = raw_num.pivot_table(
        index=["country", "year"], columns="asset10", values="value"
    ).reset_index()
    num_wide.columns.name = None
    for col in ("N1132G", "N1173G"):
        if col not in num_wide.columns:
            num_wide[col] = np.nan

    n1173g_coverage = num_wide["N1173G"].notna().sum()
    if n1173g_coverage == 0:
        print("  [!] N1173G has ZERO non-null values for this country/period "
              "set -- known Eurostat coverage gap. Treating it as 0 in the "
              "numerator throughout.")
    else:
        n_total = len(num_wide)
        print(f"  [diagnostic] N1173G coverage: {n1173g_coverage}/{n_total} "
              f"country-year rows have a non-null value.")

    sector_j_wide = raw_sector_j.pivot_table(
        index=["country", "year"], columns="asset10", values="value"
    ).reset_index()
    sector_j_wide.columns.name = None
    for col in ("N112G", "N117G", "N1173G"):
        if col not in sector_j_wide.columns:
            sector_j_wide[col] = np.nan
    sector_j_wide = sector_j_wide.rename(
        columns={"N112G": "N112G_secJ", "N117G": "N117G_secJ",
                 "N1173G": "N1173G_secJ"})

    for col, label in (("N112G_secJ", "Other buildings and structures, Section J"),
                        ("N117G_secJ", "Intellectual property products, Section J"),
                        ("N1173G_secJ", "Computer software and databases, Section J")):
        coverage = sector_j_wide[col].notna().sum()
        print(f"  [diagnostic] {col} ({label}) coverage: {coverage}/{len(sector_j_wide)} "
              f"country-year rows have a non-null value.")

    den_agg = raw_den.groupby(["country", "year"])["value"].sum().rename("N11G").reset_index()

    wide = num_wide.merge(den_agg, on=["country", "year"], how="inner")
    wide = wide.merge(sector_j_wide, on=["country", "year"], how="left")
    # ict_share formula, per explicit instruction, matching the
    # reference workbook's own ict_inv!I2 cell exactly:
    # "=(C2+D2+E2+F2-G2)/H2" -- i.e.
    # (N1132G + N1173G + N112G_secJ + N117G_secJ - N1173G_secJ) / N11G.
    # This now DOES fold the three Section-J asset breakdowns into the
    # numerator (N112G_secJ and N117G_secJ added, N1173G_secJ
    # subtracted) -- a genuine change from an earlier version of this
    # function, which reported those three columns alongside ict_share
    # without including them in its calculation. Missing Section-J
    # values are treated as 0 (fillna), matching how N1173G's own
    # occasional gaps are already handled below, so a missing
    # Section-J observation doesn't turn the whole row's ict_share NaN.
    wide["ict_numerator"] = (wide["N1132G"] + wide["N1173G"].fillna(0)
                              + wide["N112G_secJ"].fillna(0) + wide["N117G_secJ"].fillna(0)
                              - wide["N1173G_secJ"].fillna(0))
    wide["ict_share"] = wide["ict_numerator"] / wide["N11G"]
    wide = wide.dropna(subset=["N1132G", "N11G", "ict_share"])

    if wide.empty:
        raise ValueError("fetch_ict_investment_share: zero rows remain after computing ict_share.")

    return wide[["country", "year", "N1132G", "N1173G", "N112G_secJ", "N117G_secJ",
                  "N1173G_secJ", "N11G", "ict_share"]]


# ----------------------------------------------------------------------
# 4. ETO/CSET AI investment -- automatic download from the public tracker
# ----------------------------------------------------------------------

def _eto_js_object(text, start):
    """Extract one balanced object literal from a PUBLIC static JS data
    bundle. Account for quoted strings/escapes; never execute website JS."""
    if start >= len(text) or text[start] != "{":
        raise ValueError("ETO object opening brace not found")
    depth = 0
    quote_char = None
    escaped = False
    for i in range(start, len(text)):
        c = text[i]
        if quote_char is not None:
            if escaped:
                escaped = False
            elif c == "\\":
                escaped = True
            elif c == quote_char:
                quote_char = None
        elif c in ('"', "'"):
            quote_char = c
        elif c == "{":
            depth += 1
        elif c == "}":
            depth -= 1
            if depth == 0:
                return text[start:i+1]
    raise ValueError("ETO data object is incomplete")


def _eto_object_property(text, key):
    """Find a named object property in the serialized graph data."""
    key_pattern = r'(?:"' + re.escape(key) + r'"|\b' + re.escape(key) + r'\b)'
    matches = list(re.finditer(r'(?:^|[,{])\s*' + key_pattern + r'\s*:\s*\{', text))
    if len(matches) != 1:
        raise ValueError(f"ETO expected a unique {key!r} data object, found {len(matches)}")
    return _eto_js_object(text, matches[0].end()-1)


def _parse_eto_public_graph_bundle(text):
    """Read only Investment -> All -> country -> Incoming investment counts.

    ETO's static graph data uses x (years) and y (counts) arrays. Return
    the same wide Country/Metric/year table shape as the official CSV,
    but only for the precise count metric and the configured countries.
    """
    investment = _eto_object_property(text, "Investment")
    all_ai = _eto_object_property(investment, "All")
    rows = []
    for country in COUNTRIES:
        name = COUNTRY_NAME_MAP[country]
        country_data = _eto_object_property(all_ai, name)
        counts = _eto_object_property(country_data, "Incoming investment counts")
        years_match = re.search(r'(?:^|[,{])\s*"?x"?\s*:\s*(\[[^\]]*\])', counts)
        values_match = re.search(r'(?:^|[,{])\s*"?y"?\s*:\s*(\[[^\]]*\])', counts)
        if not years_match or not values_match:
            raise ValueError(f"ETO graph data for {name} has no x/y arrays")
        years = json.loads(years_match.group(1))
        values = json.loads(values_match.group(1))
        if (not years or len(years) != len(values)
                or len(years) != len(set(years))
                or any(not isinstance(year, int) or not 1900 <= year <= 2100
                       for year in years)):
            raise ValueError(f"Invalid ETO year/count arrays for {name}")
        row = {"Country": name, "Metric": "Incoming investment counts"}
        row.update({str(year): value for year, value in zip(years, values)})
        rows.append(row)
    result = pd.DataFrame(rows)
    years = sorted((col for col in result.columns if col.isdigit()), key=int)
    return result[["Country", "Metric"] + years]


def _fetch_eto_public_graph_data():
    """Fetch the tracker graph's current PUBLIC, versioned web assets.

    The ETO website currently uses Gatsby/Webpack. Find its current runtime
    and index component (their hashed filenames change on each release),
    resolve the lazy chunk filenames from the runtime mapping, and look for
    the one containing the graph data. This is not a documented stable API,
    so the caller falls back to the actual CSV export UI if the asset layout
    changes. No pinned historical data or hardcoded release hash is used.
    """
    def get_public_asset(path):
        url = urljoin(ETO_INVESTMENT_URL, path)
        if urlparse(url).hostname != "cat.eto.tech":
            raise ValueError(f"Unexpected ETO asset host: {url}")
        return _requests_get_with_retry(url, timeout=60, max_retries=2).text

    page = get_public_asset(ETO_INVESTMENT_URL)
    runtime_match = re.search(r'(/webpack-runtime-[a-zA-Z0-9]+\.js)', page)
    component_match = re.search(r'(/component---src-pages-index-js-[a-zA-Z0-9]+\.js)', page)
    if not runtime_match or not component_match:
        raise ValueError("ETO's public site asset names have changed")
    runtime = get_public_asset(runtime_match.group(1))
    component = get_public_asset(component_match.group(1))

    # Webpack currently maps lazy chunk IDs to an optional name plus a
    # content hash, e.g. <name>-<hash>.js. Read both maps from the live
    # runtime instead of hardcoding any version or asset filename.
    mapping = re.search(
        r'\.u\s*=\s*function\([^)]*\)\s*\{\s*return\s*'
        r'\(\{([^{}]*)\}\[[^\]]+\]\|\|[^)]+\)\s*\+\s*"-"\s*\+\s*'
        r'\{([^{}]*)\}\[[^\]]+\]\s*\+\s*"\.js"', runtime)
    if not mapping:
        raise ValueError("ETO's public chunk-filename mapping has changed")
    names = dict(re.findall(r'(\d+)\s*:\s*"([\w-]+)"', mapping.group(1)))
    hashes = dict(re.findall(r'(\d+)\s*:\s*"([a-fA-F0-9]+)"', mapping.group(2)))
    chunk_ids = list(dict.fromkeys(re.findall(r'\.e\(\s*(\d+)\s*\)', component)))
    if not chunk_ids:
        raise ValueError("ETO's chart data chunks could not be located")
    # Prefer the currently used chart chunk if still present, but do not
    # rely on the numeric ID or filename remaining unchanged.
    chunk_ids.sort(key=lambda c: c != "515")
    failures = []
    for chunk_id in chunk_ids:
        if chunk_id not in hashes:
            continue
        chunk_path = f"/{names.get(chunk_id, chunk_id)}-{hashes[chunk_id]}.js"
        chunk = get_public_asset(chunk_path)
        if '"Incoming investment counts"' not in chunk:
            continue
        try:
            result = _parse_eto_public_graph_bundle(chunk)
            print(f"  [diagnostic] ETO live graph data from {chunk_path}: "
                  f"{len(result)} countries, {len(result.columns)-2} year columns.")
            return result
        except (ValueError, KeyError, TypeError) as exc:
            failures.append(str(exc))
    raise ValueError("ETO live count graph was not found in the public assets: "
                     + "; ".join(failures))


def _download_eto_investment_export():
    """Prefer a direct data fetch; use the live public CSV UI if needed."""
    print(f"  Fetching ETO investment counts from {ETO_INVESTMENT_URL}")
    try:
        return _fetch_eto_public_graph_data()
    except requests.exceptions.HTTPError as exc:
        # Do not try another access method if the site denies access.
        if exc.response is not None and exc.response.status_code in (401, 403, 429):
            raise
        print(f"  [!] ETO direct data download unavailable ({exc}); using the CSV export.")
    except (requests.exceptions.RequestException, ValueError, KeyError, TypeError) as exc:
        print(f"  [!] ETO direct data layout unavailable ({exc}); using the CSV export.")
    return _download_eto_investment_via_browser()


def _launch_eto_browser(playwright):
    """Use a managed Chromium or an installed Chrome/Edge; install Chromium
    once if no supported browser is already available."""
    from playwright.sync_api import Error as PlaywrightError

    failures = []
    for channel in (None, "chrome", "msedge"):
        try:
            options = {"headless": True}
            if channel is not None:
                options["channel"] = channel
            return playwright.chromium.launch(**options)
        except PlaywrightError as exc:
            failures.append(f"{channel or 'Chromium'}: {exc}")

    print("  Installing Playwright's Chromium browser (first use)...")
    try:
        subprocess.check_call([sys.executable, "-m", "playwright",
                               "install", "chromium"])
        return playwright.chromium.launch(headless=True)
    except (subprocess.CalledProcessError, PlaywrightError) as exc:
        raise RuntimeError(
            "ETO investment download could not start a browser. "
            "Check your Internet connection and browser installation. "
            "Playwright's browser can also be installed using "
            f'"{sys.executable}" -m playwright install chromium. '
            f"Browser launch errors: {'; '.join(failures)}"
        ) from exc


def _download_eto_investment_via_browser():
    """Download the same CSV available via CAT's public Changes over time
    Download button, reading it before the temporary browser session closes.
    No fixed local filename, manually prepared file, or private API is used.

    The Investment dataset, requested country list and expanded view are
    selected by URL. Verify the default All AI fields setting, then wait
    for the export control to load. The download includes every graph
    metric, so fetch_ai_investment selects only Incoming investment counts.
    """
    install_if_needed("playwright")
    from playwright.sync_api import sync_playwright, Error as PlaywrightError

    print(f"  Downloading ETO investment time-series export from {ETO_INVESTMENT_URL}")
    try:
        with sync_playwright() as playwright:
            browser = _launch_eto_browser(playwright)
            try:
                context = browser.new_context(accept_downloads=True)
                page = context.new_page()
                page.set_default_timeout(ETO_TIMEOUT_MS)
                response = page.goto(ETO_INVESTMENT_URL,
                                     wait_until="domcontentloaded",
                                     timeout=ETO_TIMEOUT_MS)
                if response is not None and response.status >= 400:
                    raise RuntimeError(f"ETO tracker returned HTTP {response.status}")

                page.get_by_role(
                    "combobox", name=re.compile(r"Dataset\s+Investment", re.I)
                ).wait_for(state="visible")
                page.get_by_role(
                    "combobox", name=re.compile(r"Application field\s+All AI fields", re.I)
                ).wait_for(state="visible")

                region = page.get_by_role("region", name="Changes over time", exact=True)
                # The URL normally expands this section. If a future version
                # no longer honors 'expanded', use the visible section toggle.
                if not region.is_visible():
                    toggle = page.get_by_role("button", name="Changes over time", exact=True)
                    toggle.wait_for(state="visible")
                    if toggle.get_attribute("aria-expanded") != "true":
                        toggle.click()
                region.wait_for(state="visible")
                # The current UI has a role=button wrapper around a native
                # Download button. Target the actual innermost control.
                button = region.get_by_role("button", name="Download", exact=True).last
                button.wait_for(state="visible")
                with page.expect_download(timeout=ETO_TIMEOUT_MS) as download_info:
                    button.click()
                download = download_info.value
                failure = download.failure()
                if failure:
                    raise RuntimeError(f"ETO CSV download failed: {failure}")
                # Playwright owns the download file and deletes it when the
                # context closes. Read it now; nothing is left in SCRIPT_DIR.
                df = pd.read_csv(download.path(), encoding="utf-8-sig")
                print(f"  [diagnostic] ETO live export: {len(df)} raw rows, "
                      f"{len(df.columns)} columns.")
                return df
            finally:
                browser.close()
    except (PlaywrightError, OSError, pd.errors.ParserError,
            pd.errors.EmptyDataError, UnicodeError) as exc:
        raise RuntimeError(
            "Could not download/read the live ETO investment export. "
            "The existing workbook has not been overwritten. Check your "
            "connection or whether the CAT export interface has changed: "
            f"{ETO_INVESTMENT_URL}"
        ) from exc


def _ai_inv_gdp_lookup(gdp_df):
    """Select the latest valid GDP quarter in each country-year.

    Return the selected GDP level and the matching one-based Excel row
    number (including the header). Q4 is preferred whenever available;
    otherwise use the latest available quarter of THAT SAME year, never
    a different country or year. The positions describe the actual GDP
    DataFrame order supplied by the caller, independent of its index.
    """
    lookup = gdp_df[["country", "quarter", "gdp_level"]].copy().reset_index(drop=True)
    lookup["gdp_excel_row"] = lookup.index + 2
    lookup["gdp_quarter"] = pd.PeriodIndex(lookup["quarter"], freq="Q")
    lookup["year"] = lookup["gdp_quarter"].dt.year
    lookup["gdp_level"] = pd.to_numeric(lookup["gdp_level"], errors="coerce")
    lookup = lookup[lookup["gdp_quarter"].notna()
                    & np.isfinite(lookup["gdp_level"])
                    & (lookup["gdp_level"] > 0)].copy()
    if lookup.duplicated(["country", "gdp_quarter"]).any():
        raise ValueError("ai_inv: duplicate country-quarter GDP observations.")
    lookup = (lookup.sort_values(["country", "gdp_quarter"], kind="stable")
              .drop_duplicates(["country", "year"], keep="last"))
    return lookup[["country", "year", "gdp_quarter", "gdp_level", "gdp_excel_row"]]


def _write_ai_investment_formulas(worksheet, ai_df, gdp_df):
    """Write editable, cross-sheet GDP references and correct cached values."""
    col_d = list(ai_df.columns).index("share")
    gdp_lookup = _ai_inv_gdp_lookup(gdp_df).set_index(["country", "year"])
    for i, row in enumerate(ai_df.itertuples(index=False)):
        excel_row = i + 2
        key = (row.country, int(row.year))
        if key not in gdp_lookup.index:
            # No valid GDP within this country-year: keep D blank, not zero.
            continue
        gdp = gdp_lookup.loc[key]
        gdp_row = int(gdp["gdp_excel_row"])
        formula = f"=(C{excel_row}/gdp!C{gdp_row})*1000"
        # Compute the cache from exactly the referenced GDP observation.
        cached_share = float(row.ai_investment / gdp["gdp_level"] * 1000)
        worksheet.write_formula(i + 1, col_d, formula, value=cached_share)


def fetch_ai_investment(gdp_df):
    """
    Annual AI-related INCOMING INVESTMENT COUNTS per country. Source:
    ETO/CSET Country Activity Tracker (cat.eto.tech, dataset=Investment),
    downloaded automatically from its Changes over time graph (all AI
    fields), using its CSV export as a fallback. The original count-based
    metric is unchanged.

    ALSO computes a "share" column: ai_investment divided by the latest
    available quarterly GDP level in the same country and calendar year,
    times 1000. Q4 is used when available, preserving the historical
    reference-workbook formulas such as "=(C2/gdp!C65)*1000". In an
    incomplete year (e.g. 2026), Q3, Q2 or Q1 is used instead, depending
    on the actual GDP coverage of the specific country. No annual
    average or GDP from another year is used. The same selection rule
    supplies the live cross-sheet formula and its cached numeric result.
    gdp_df must have columns country, quarter (e.g. "2015Q1"),
    gdp_level -- exactly fetch_gdp_level()'s own return shape.
    """
    df = _download_eto_investment_export()

    cols_upper = {str(c).strip().upper(): c for c in df.columns}
    country_col = cols_upper.get("COUNTRY")
    metric_col = cols_upper.get("METRIC")
    if country_col is None or metric_col is None:
        raise ValueError(
            "fetch_ai_investment: expected columns 'Country' and 'Metric' "
            f"not found. Actual columns: {list(df.columns)}."
        )

    year_cols = [c for c in df.columns
                 if c not in (country_col, metric_col) and str(c).strip().isdigit()]
    if not year_cols:
        raise ValueError(
            "fetch_ai_investment: no year-like columns found. "
            f"Actual columns: {list(df.columns)}."
        )

    metric_values = set(df[metric_col].astype(str).str.strip())
    target_metric = next(
        (m for m in metric_values if m.strip().lower() == "incoming investment counts"), None
    )
    if target_metric is None:
        raise ValueError(
            "fetch_ai_investment: 'Incoming investment counts' not found "
            f"in the '{metric_col}' column. Actual values present: {sorted(metric_values)}."
        )

    df_inv = df[df[metric_col].astype(str).str.strip() == target_metric].copy()
    df_inv[country_col] = df_inv[country_col].astype(str).str.strip()

    long = df_inv.melt(id_vars=[country_col], value_vars=year_cols,
                        var_name="year", value_name="ai_investment")
    long = long.rename(columns={country_col: "entity_name"})
    long["ai_investment"] = pd.to_numeric(long["ai_investment"], errors="coerce")
    long["year"] = pd.to_numeric(long["year"], errors="coerce").astype("Int64")

    inv_map = {v: k for k, v in COUNTRY_NAME_MAP.items()}
    raw_entity_names = set(long["entity_name"].unique())
    long_filtered = long[long["entity_name"].isin(inv_map.keys())].copy()
    long_filtered["country"] = long_filtered["entity_name"].map(inv_map)

    found = set(long_filtered["country"].unique())
    missing = set(COUNTRIES) - found
    if missing:
        raise ValueError(
            f"fetch_ai_investment: no rows found for {missing} (ISO2 codes) -- "
            f"expected entity names {[COUNTRY_NAME_MAP[m] for m in missing]} "
            f"were not present. Actual entity names in the file: {sorted(raw_entity_names)}."
        )

    long_filtered = long_filtered.dropna(subset=["ai_investment", "year"]).sort_values(
        ["country", "year"]
    )
    if long_filtered.empty:
        raise ValueError("fetch_ai_investment: zero valid rows remain after filtering.")
    missing_valid = set(COUNTRIES) - set(long_filtered["country"])
    if missing_valid:
        raise ValueError(
            f"fetch_ai_investment: no numeric investment counts for {sorted(missing_valid)} "
            "in the live ETO export."
        )
    if long_filtered.duplicated(["country", "year"]).any():
        raise ValueError("fetch_ai_investment: duplicate country/year rows in ETO export.")
    if ((long_filtered["ai_investment"] < 0)
            | (long_filtered["ai_investment"] % 1 != 0)).any():
        raise ValueError("fetch_ai_investment: investment counts must be nonnegative integers.")

    by_year_total = long_filtered.groupby("year")["ai_investment"].sum()
    near_zero_years = by_year_total[by_year_total <= 300].index.tolist()
    if near_zero_years:
        print(f"  [!] fetch_ai_investment: years {near_zero_years} have "
              f"near-zero total incoming investment counts -- check whether "
              f"this reflects genuine activity or an incomplete/lagged year.")

    print(f"  [diagnostic] AI incoming investment counts: {len(long_filtered)} "
          f"country-year rows across {long_filtered['country'].nunique()} "
          f"countries, years {int(long_filtered['year'].min())}-"
          f"{int(long_filtered['year'].max())}.")

    gdp_lookup = _ai_inv_gdp_lookup(gdp_df)
    long_filtered = long_filtered.merge(
        gdp_lookup, on=["country", "year"], how="left", validate="one_to_one")
    missing_gdp = long_filtered["gdp_level"].isna().sum()
    if missing_gdp:
        print(f"  [!] fetch_ai_investment: {missing_gdp} country-year rows have no "
              "valid GDP observation within the same year; shares remain blank.")
    fallback = long_filtered[long_filtered["gdp_quarter"].notna()
                             & ~long_filtered["gdp_quarter"].astype(str).str.endswith("Q4")]
    if not fallback.empty:
        used = ", ".join(f"{row.country} {row.gdp_quarter}"
                         for row in fallback.itertuples(index=False))
        print(f"  [diagnostic] AI investment: latest available non-Q4 GDP used "
              f"for {len(fallback)} country-years ({used}).")
    long_filtered["share"] = (long_filtered["ai_investment"]
                               / long_filtered["gdp_level"]) * 1000

    # Report the live source's coverage, not the age of a local file.
    latest_year = int(long_filtered["year"].max())
    current_year = datetime.date.today().year
    if current_year - latest_year > 2:
        print(f"  [!] WARNING: ETO's latest available year ({latest_year}) is "
              f"more than 2 years behind the current year ({current_year}).")
    if latest_year >= current_year:
        print(f"  [!] ETO's latest year ({latest_year}) may be incomplete; "
              "the published counts are retained as provided.")

    return long_filtered[["country", "year", "ai_investment", "share"]]


# ----------------------------------------------------------------------
# 5. National and semiconductor equity indices (Yahoo Finance / FRED / exchanges)
# ----------------------------------------------------------------------

def _clean_index_levels(dates, values, label):
    """Validate daily/quarter-end index levels, without filling source gaps."""
    d = pd.DataFrame({"date": pd.to_datetime(dates, errors="coerce"),
                      "close": pd.to_numeric(values, errors="coerce")})
    d = d.dropna(subset=["date", "close"])
    d = d[np.isfinite(d["close"]) & (d["close"] > 0)].copy()
    # Use local trading dates; do not shift closes into a different day.
    if getattr(d["date"].dt, "tz", None) is not None:
        d["date"] = d["date"].dt.tz_localize(None)
    d["date"] = d["date"].dt.normalize()
    d = d[d["date"].between(pd.Timestamp(SAMPLE_START),
                             pd.Timestamp(datetime.date.today()))]
    d = d.sort_values("date").drop_duplicates("date", keep="last")
    if d.empty:
        raise ValueError(f"{label}: no valid positive index levels")
    return d.set_index("date")["close"]


def _fetch_countryeconomy_index(slug, ticker):
    """Read the actual national index's public daily chart data.

    CountryEconomy exposes the chart rows as Google Charts Date/Level
    data (month numbers are zero-based). The entire available history
    is in the page, not just the short recent prices table.
    """
    url = f"https://countryeconomy.com/stock-exchange/{slug}"
    with urlopen(url, timeout=60) as response:
        page = response.read().decode("utf-8", errors="replace")
    matches = re.findall(
        r"\{c:\[\{v:new Date\((\d{4}),(\d+),(\d+)\)\},"
        r"\{v:([\d.]+)\},?\]\}", page)
    if not matches:
        raise ValueError(f"No historical Date/Level chart rows found at {url}")
    dates = [datetime.date(int(y), int(m) + 1, int(d))
             for y, m, d, _ in matches]
    raw = _clean_index_levels(dates, [v for _, _, _, v in matches], ticker)
    return raw


def _fetch_fred_national_index(series_id):
    """Daily official Nasdaq index levels via FRED's CSV endpoint."""
    response = _requests_get_with_retry(
        "https://fred.stlouisfed.org/graph/fredgraph.csv",
        params={"id": series_id, "cosd": SAMPLE_START}, timeout=60)
    data = pd.read_csv(io.StringIO(response.text))
    date_col = next((c for c in data if str(c).lower() in
                     {"date", "observation_date"}), None)
    if date_col is None or series_id not in data:
        raise ValueError(f"FRED did not return the expected {series_id} CSV")
    return _clean_index_levels(data[date_col], data[series_id], series_id)


def _quarterly_index_levels(levels):
    """Last observed close in each quarter; explicitly preserve internal gaps."""
    q = levels.groupby(levels.index.to_period("Q")).last()
    return q.reindex(pd.period_range(q.index.min(), q.index.max(), freq="Q"))


def _index_history_coverage(levels):
    """Measure actual quarterly history, not merely the last observation.

    The downstream analysis needs consecutive-quarter log returns and at
    least eight consecutive returns for its rolling SOX correlation.
    Count observed quarters and usable adjacent returns without interpolation.
    """
    q = _quarterly_index_levels(levels)
    valid = q.notna()
    adjacent = valid & valid.shift(1, fill_value=False)
    return {
        "first": levels.index.min(),
        "last": levels.index.max(),
        "quarters": int(valid.sum()),
        "returns": int(adjacent.sum()),
        "rolling_8q_windows": int((adjacent.rolling(8, min_periods=8).sum() == 8).sum()),
        "missing_quarters": int((~valid).sum()),
        "fresh": (pd.Timestamp(datetime.date.today()) - levels.index.max()).days <= 35,
    }


def _fetch_baltic_national_index(country, yahoo_ticker):
    """Compare two independent downloads of the SAME official benchmark.

    FRED supplies Nasdaq's history without a Nasdaq login. Query Yahoo as
    well because its coverage may extend further back on future runs.
    Choose a single consistent history: prioritize usable historical
    returns, then observed quarters, freshness, and the official source.
    Do not let a fresh single-quarter quote displace years of data, and
    never splice observations from different providers or invent prices.
    """
    fred_id = FRED_NATIONAL_INDICES[country]
    candidates = []
    errors = []

    for label, fetch, official in (
        (f"FRED {fred_id} (Nasdaq)", lambda: _fetch_fred_national_index(fred_id), True),
        ("Yahoo Finance", lambda: _fetch_yahoo_national_index(yahoo_ticker), False),
    ):
        try:
            levels = fetch()
            coverage = _index_history_coverage(levels)
            print(f"  [diagnostic] {country} candidate {label}: "
                  f"{coverage['first'].date()} to {coverage['last'].date()}, "
                  f"{coverage['quarters']} observed quarters, "
                  f"{coverage['returns']} consecutive-quarter returns, "
                  f"{coverage['missing_quarters']} internal missing quarters; "
                  f"{'fresh' if coverage['fresh'] else 'stale'}")
            # Full history first. A stale but much longer history is kept
            # with a warning instead of replacing it by a recent fragment.
            # When coverage and freshness are comparable, prefer the
            # official Nasdaq feed distributed by FRED.
            score = (coverage["returns"], coverage["quarters"],
                     coverage["fresh"], official, coverage["last"])
            candidates.append((score, levels, label, coverage))
        except Exception as exc:
            errors.append(f"{label}: {exc}")
            print(f"  [!] {country}: {label} index download failed ({exc}).")

    if not candidates:
        raise ValueError(f"{country}: neither FRED nor Yahoo returned usable data: "
                         + "; ".join(errors))

    _, levels, source, coverage = max(candidates, key=lambda x: x[0])
    if not coverage["fresh"] and any(c[3]["fresh"] for c in candidates):
        print(f"  [!] {country}: retaining the longer {source} history, "
              "although an alternative is newer but has less usable history. "
              "An updated full exchange export can override this selection.")
    print(f"  [diagnostic] {country}: selected {source} based on quarterly history "
          f"({coverage['quarters']} quarters; {coverage['returns']} usable returns).")
    # Keep existing ticker in the workbook, even when FRED supplies it.
    return levels, yahoo_ticker, source


def _fetch_yahoo_national_index(yahoo_ticker):
    """Validate a Yahoo index history using the same rules as FRED."""
    raw = _yf_close_series(yahoo_ticker)
    return _clean_index_levels(raw.index, raw.to_numpy(), yahoo_ticker)


def _fetch_official_sax_index():
    """Fetch the Bratislava Stock Exchange's public CSV export in 5-year chunks.

    The official source exposes a date-range CSV through the SAX Index
    page's Export button. The response is semicolon-delimited, with
    Time (dd.mm.yyyy) and Index value columns. A December 2026 probe
    confirmed fresh official SAX closes, unlike the stale secondary
    chart. Chunking keeps each request well below a 2,000-row limit.
    """
    base = COUNTRYECONOMY_INDICES["SK"][2]
    first = pd.Timestamp(SAMPLE_START).date()
    today = datetime.date.today()
    frames = []
    for year in range(first.year, today.year + 1, 5):
        start = max(first, datetime.date(year, 1, 1))
        end = min(today, datetime.date(year + 4, 12, 31))
        query = urlencode({"choice": "S", "from": start.isoformat(),
                           "to": end.isoformat(), "submit": "Export"})
        try:
            with urlopen(f"{base}?{query}", timeout=60) as response:
                raw = response.read()
            frame = pd.read_csv(io.BytesIO(raw), sep=";", encoding="utf-8-sig")
            if not {"Time", "Index value"}.issubset(frame.columns):
                raise ValueError("SAX export did not include Time and Index value")
            dates = pd.to_datetime(frame["Time"], format="%d.%m.%Y", errors="coerce")
            in_range = dates.between(pd.Timestamp(start), pd.Timestamp(end))
            if frame.empty or not in_range.any():
                raise ValueError("SAX export has no valid dates in the requested range")
            frames.append(_clean_index_levels(dates[in_range],
                                               frame.loc[in_range, "Index value"], "SAX"))
        except (OSError, ValueError, pd.errors.ParserError) as exc:
            print(f"  [!] SAX official export {start}--{end}: {exc}")
    if not frames:
        raise ValueError("Bratislava Stock Exchange returned no usable SAX data")
    levels = pd.concat(frames).sort_index()
    return levels[~levels.index.duplicated(keep="last")]


def _national_index_source(country):
    """Return one country's actual headline index, ticker and provenance."""
    yahoo_ticker = NATIONAL_INDEX_TICKERS.get(country)
    alternative = COUNTRYECONOMY_INDICES.get(country)
    ticker = yahoo_ticker or alternative[1]
    local_path = SCRIPT_DIR / f"index_{country}.csv"
    if local_path.is_file():
        data = pd.read_csv(local_path, encoding="utf-8-sig")
        cols = {str(c).strip().lower(): c for c in data.columns}
        if not {"date", "close"}.issubset(cols):
            raise ValueError(f"{local_path.name} must contain Date and Close columns")
        return _clean_index_levels(data[cols["date"]], data[cols["close"]],
                                   ticker), ticker, str(local_path)

    # For the Baltics, a successful/current Yahoo download alone is no
    # longer sufficient. Compare it with the official FRED history.
    if country in FRED_NATIONAL_INDICES:
        return _fetch_baltic_national_index(country, yahoo_ticker)

    if yahoo_ticker:
        try:
            levels = _fetch_yahoo_national_index(yahoo_ticker)
            if country != "GR" or (
                pd.Timestamp(datetime.date.today()) - levels.index.max()
            ).days <= 35:
                return levels, ticker, "Yahoo Finance"
            print(f"  [!] {country}: Yahoo data appear stale; trying secondary source.")
        except Exception as exc:
            if country != "GR":
                raise
            print(f"  [!] {country}: Yahoo Finance failed ({exc}); trying secondary source.")
        return (_fetch_countryeconomy_index(GREECE_INDEX_FALLBACK, ticker),
                ticker, "CountryEconomy (Athens General Index)")

    slug, ticker, official_url = alternative
    if country == "SK":
        try:
            levels = _fetch_official_sax_index()
            if (pd.Timestamp(datetime.date.today()) - levels.index.max()).days <= 35:
                return levels, ticker, "Bratislava Stock Exchange (official SAX CSV)"
            # Official history exists but the final chunk may have failed.
            # Do not silently substitute the older secondary chart.
            print("  [!] The official SAX series is stale; retaining the official "
                  "observations, not substituting a potentially older history.")
            return levels, ticker, "Bratislava Stock Exchange (official SAX CSV)"
        except Exception as exc:
            print(f"  [!] Official SAX download failed ({exc}); trying CountryEconomy.")
    levels = _fetch_countryeconomy_index(slug, ticker)
    return levels, ticker, f"CountryEconomy (official exchange: {official_url})"


def fetch_national_indices_raw(countries=COUNTRIES):
    """Last observed closing index level per quarter and consecutive-quarter
    log return, from the national headline equity benchmark for each country.
    Uses Yahoo symbols, compares FRED's official Nasdaq history with Yahoo
    for the Baltics, and uses actual index history for the smaller exchanges.
    Never substitutes ETFs
    or fills missing price data with invented observations.
    """
    out = []
    for c in countries:
        if c not in NATIONAL_INDEX_TICKERS and c not in COUNTRYECONOMY_INDICES:
            print(f"  [!] WARNING: no national equity index configured for {c}.")
            continue
        try:
            levels, ticker, source = _national_index_source(c)
        except Exception as exc:
            print(f"  [!] WARNING: no usable national index data for {c}: {exc}. "
                  f"Provide the same index as index_{c}.csv (Date, Close) "
                  "next to this script, then rerun.")
            continue

        latest = levels.index.max()
        print(f"  [diagnostic] {c} {ticker}: {len(levels)} daily/quarter-end "
              f"levels, {levels.index.min().date()} to {latest.date()}, source: {source}")
        if (pd.Timestamp(datetime.date.today()) - latest).days > 35:
            print(f"  [!] WARNING: {c} {ticker} appears stale (last: {latest.date()}). "
                  f"For a fully refreshed series, supply index_{c}.csv "
                  "with the same benchmark's updated full history.")

        # Use the last close in each quarter; full-quarter gaps remain NaN,
        # so a return cannot jump from one observed quarter over an absent one.
        q = _quarterly_index_levels(levels)
        ret = np.log(q / q.shift(1))
        coverage = _index_history_coverage(levels)
        if q.index.min() > pd.Period(SAMPLE_START, freq="Q"):
            print(f"  [!] {c} {ticker}: history starts in {q.index.min()}, "
                  f"later than requested {pd.Period(SAMPLE_START, freq='Q')}.")
        if coverage["missing_quarters"]:
            print(f"  [!] {c} {ticker}: {coverage['missing_quarters']} internal "
                  "missing quarters; corresponding levels and affected returns remain missing.")
        if not coverage["rolling_8q_windows"]:
            print(f"  [!] WARNING: {c} {ticker} has no eight consecutive quarterly "
                  "log returns; the downstream 8-quarter SOX correlation cannot be calculated. "
                  "Check the source diagnostics or supply a full same-index export.")
        df = pd.DataFrame({"close": q, "log_ret": ret})
        df.index.name = "quarter"
        df = df.reset_index()
        df["country"] = c
        df["ticker"] = ticker
        out.append(df)

    if not out:
        raise ValueError("No national index source returned any usable observations.")
    result = pd.concat(out, ignore_index=True)
    result = result[["country", "ticker", "quarter", "close", "log_ret"]].dropna(subset=["close"])
    result = result.sort_values(["country", "quarter"]).reset_index(drop=True)
    print(f"  [diagnostic] National indices: {len(result)} rows across "
          f"{result['country'].nunique()} countries.")
    missing_countries = set(countries) - set(result["country"].unique())
    if missing_countries:
        print(f"  [!] WARNING: no index observations for {sorted(missing_countries)}. "
              "See per-country messages above; no substitute series were used.")
    return result


def fetch_semiconductor_raw():
    """
    Raw quarterly close price + log return for the global semiconductor
    index (^SOX). From ai_model_WUI_pat_inv.py.
    """
    px = _yf_close_series("^SOX")
    q = px.resample("QE").last()
    ret = np.log(q / q.shift(1))
    df = pd.DataFrame({"close": q, "log_ret": ret})
    df.index = df.index.to_period("Q")
    df = df.reset_index().rename(columns={"index": "quarter"})
    if "quarter" not in df.columns:
        df = df.rename(columns={df.columns[0]: "quarter"})
    df["ticker"] = "^SOX"
    result = df[["ticker", "quarter", "close", "log_ret"]].dropna(subset=["close"])
    print(f"  [diagnostic] Semiconductor index (^SOX): {len(result)} rows.")
    return result


def _fetch_quarterly_index(ticker, index_label, min_start_quarter="2000Q2"):
    """
    Shared logic for a single-ticker global/regional equity index,
    fetched via Yahoo Finance since SAMPLE_START (2000): quarterly
    close price + log return, with loud diagnostics if the ticker
    returns nothing or doesn't reach back far enough. Used by
    fetch_msci_world_raw() and fetch_stoxx600_raw() (and originally
    matches fetch_semiconductor_raw()'s own inline pattern).
    """
    px = _yf_close_series(ticker)
    if px.empty:
        print(f"  [!] WARNING: yfinance returned ZERO rows for {index_label} "
              f"(ticker '{ticker}'). This ticker was identified via web "
              f"research, not verified against a live call -- if this "
              f"warning fires, the symbol may have changed on Yahoo "
              f"Finance. Try searching \"{index_label}\" on "
              f"https://finance.yahoo.com directly and update this "
              f"ticker to whatever it currently resolves to.")
        return pd.DataFrame(columns=["ticker", "quarter", "close", "log_ret"])
    q = px.resample("QE").last()
    ret = np.log(q / q.shift(1))
    df = pd.DataFrame({"close": q, "log_ret": ret})
    df.index = df.index.to_period("Q")
    df = df.reset_index().rename(columns={"index": "quarter"})
    if "quarter" not in df.columns:
        df = df.rename(columns={df.columns[0]: "quarter"})
    df["ticker"] = ticker
    result = df[["ticker", "quarter", "close", "log_ret"]].dropna(subset=["close"])
    earliest = result["quarter"].min() if not result.empty else None
    print(f"  [diagnostic] {index_label} ({ticker}): {len(result)} rows, "
          f"earliest quarter: {earliest}.")
    if earliest is not None and str(earliest) > min_start_quarter:
        print(f"  [!] WARNING: earliest available quarter is {earliest}, "
              f"later than the requested 2000 start -- yfinance/Yahoo "
              f"Finance may not have full history for this ticker back to "
              f"2000. Check https://finance.yahoo.com/quote/{ticker.replace('^', '%5E')}"
              f"/history/ directly to confirm how far back data actually goes.")
    return result


def fetch_msci_world_raw():
    """
    Raw quarterly close price + log return for the MSCI World Index
    (global developed-market equities), since SAMPLE_START (2000).

    Ticker: "^990100-USD-STRD" -- the actual MSCI World Index itself
    (USD, gross/price return), NOT an ETF proxy. This distinction
    matters for the "since 2000" requirement specifically: the most
    obvious alternative, the iShares MSCI World ETF (URTH), only
    launched in 2012 and would have NO data at all for 2000-2011,
    silently truncating the requested history. The direct index
    ticker does not have that limitation, since the underlying MSCI
    World Index itself predates 2000 by decades.

    HONESTY NOTE: this ticker was identified via web research (Yahoo
    Finance's own listing for "MSCI WORLD (^990100-USD-STRD)"), not
    independently verified against a live yfinance call in this
    sandbox (no network access here). The diagnostic warning inside
    _fetch_quarterly_index() fires loudly and specifically if this
    assumption turns out wrong on a real run, so a stale/incorrect
    ticker cannot fail silently.
    """
    return _fetch_quarterly_index("^990100-USD-STRD", "MSCI World")


def fetch_stoxx600_raw():
    """
    Raw quarterly close price + log return for the STOXX Europe 600
    Index (pan-European large/mid/small-cap equities), since
    SAMPLE_START (2000) -- SPLICED from two sources, since neither
    alone covers the full requested period:

    - 2004(Q2)-onward: the STOXX Europe 600 index itself, ticker
      "^STOXX" (Yahoo Finance displays it as "STXE 600 I").
    - 2000-2004(Q1): PROXIED with the German DAX index, ticker
      "^GDAXI" -- confirmed via a live run of this script's own
      earlier version that Yahoo's own "^STOXX" data series does NOT
      go back before 2004, despite the underlying STOXX Europe 600
      index itself having existed (with backfilled history) since the
      late 1990s. The FIRST proxy attempted was EURO STOXX 50
      (^STOXX50E) -- also confirmed, via a second live run, to have
      the SAME ~2004 Yahoo Finance data-availability limit (evidently
      a limitation shared across Yahoo's whole STOXX-family index
      feed, not specific to ^STOXX alone) -- so DAX was chosen
      specifically because it is NOT part of that family and is one
      of the longest-running European index series on Yahoo Finance
      (data available back into the early 1990s).

    HONESTY NOTE on the proxy itself: DAX (30-40 German blue-chip
    large caps only) is compositionally much NARROWER than STOXX
    Europe 600 (pan-European, all caps, ~17 countries) -- it is a
    reasonable, commonly-used directional proxy for broad European
    equity movements (Germany is STOXX 600's largest single-country
    weight), but NOT a precise substitute. Every proxied row is
    explicitly flagged via the "source" column ("STOXX600" vs
    "DAX_proxy") so this substitution is never silently
    indistinguishable from genuine STOXX 600 data -- check that
    column before treating the whole series as uniform.

    The proxy period's price LEVEL is reconstructed by chaining DAX's
    own quarterly log returns backward from the first genuine STOXX
    600 close -- this keeps the "close" column a single continuous,
    usable price index across the full sample, rather than leaving
    2000-2004Q1 as a gap in "close" while only "log_ret" is populated.
    """
    stoxx600 = _fetch_quarterly_index("^STOXX", "STOXX Europe 600")
    if stoxx600.empty:
        print("  [!] WARNING: no STOXX 600 data at all -- cannot splice in the "
              "DAX proxy either (nothing to chain it to). Returning "
              "empty.")
        return stoxx600

    first_real_quarter = stoxx600["quarter"].min()
    first_start_quarter = pd.Period(SAMPLE_START, freq="Q")
    if first_real_quarter <= first_start_quarter:
        # STOXX 600 itself already covers the full requested range --
        # no proxy needed at all.
        stoxx600["source"] = "STOXX600"
        return stoxx600[["ticker", "quarter", "close", "log_ret", "source"]]

    proxy = _fetch_quarterly_index("^GDAXI", "DAX (STOXX 600 proxy)")
    gap = proxy[proxy["quarter"] < first_real_quarter].copy()
    if gap.empty:
        print("  [!] WARNING: DAX proxy has no data before "
              f"{first_real_quarter} either -- the 2000-{first_real_quarter} "
              "gap in STOXX 600 could not be filled. Returning STOXX 600 "
              "alone, still starting at its own real first quarter.")
        stoxx600["source"] = "STOXX600"
        return stoxx600[["ticker", "quarter", "close", "log_ret", "source"]]

    gap = gap.sort_values("quarter")
    first_real_close = stoxx600.loc[stoxx600["quarter"] == first_real_quarter, "close"].iloc[0]
    # Chain BACKWARD from the first genuine STOXX 600 close. To get
    # quarter q's synthetic price, we need the return for "q -> q+1"
    # (NOT q's own log_ret, which is "q-1 -> q") -- that return lives
    # on the NEXT quarter's row in the FULL proxy series (which
    # includes first_real_quarter itself, one quarter past the gap,
    # specifically to supply this). Confirmed via a dedicated
    # mathematical-continuity test that an earlier version of this
    # function got this off-by-one wrong (it used q's own log_ret
    # instead of q+1's), producing a synthetic series that did NOT
    # connect smoothly to the real STOXX 600 series at the splice
    # point -- fixed here.
    proxy_indexed = proxy.set_index("quarter")["log_ret"]
    gap_quarters_desc = sorted(gap["quarter"].tolist(), reverse=True)
    synthetic_closes = {}
    running_close = first_real_close
    for q in gap_quarters_desc:
        next_q = q + 1
        next_log_ret = proxy_indexed.get(next_q, np.nan)
        if pd.isna(next_log_ret) or pd.isna(running_close):
            synthetic_closes[q] = np.nan
            running_close = np.nan
            continue
        running_close = running_close / np.exp(next_log_ret)
        synthetic_closes[q] = running_close
    gap["close"] = gap["quarter"].map(synthetic_closes)
    gap["ticker"] = "^STOXX (proxied via ^GDAXI)"
    gap["source"] = "DAX_proxy"

    stoxx600["source"] = "STOXX600"
    result = pd.concat(
        [gap[["ticker", "quarter", "close", "log_ret", "source"]],
         stoxx600[["ticker", "quarter", "close", "log_ret", "source"]]],
        ignore_index=True,
    ).sort_values("quarter").reset_index(drop=True)
    print(f"  [diagnostic] STOXX 600 (spliced): {len(result)} total rows -- "
          f"{len(gap)} proxied via DAX ({gap['quarter'].min()}-"
          f"{gap['quarter'].max()}), {len(stoxx600)} genuine STOXX 600 "
          f"({first_real_quarter} onward).")
    return result



# ----------------------------------------------------------------------
# 6. AI/ICT-related HS export data (Eurostat Comext, HS2022)
# ----------------------------------------------------------------------

HS_EXPORT_DATASET = "DS-059341"

def fetch_hs_export_data():
    """
    HS2022 847150+847180+847330+848610+848620+848630+848640+848690
    exports and total merchandise exports to the World for the target
    countries and all available years through the current calendar year.

    Source: Eurostat Comext DS-059341, "International trade of EU and
    non-EU countries since 2002 by HS2-4-6". The previous OECD BIMTS
    HS2017 dataflow ended at 2024; Comext supplies the requested detailed
    products from 2025 onward. Comext expects bare six-digit product codes (not
    the OECD-specific ``HS17_``/``HS22_`` prefixes) and ``TOTAL`` for all
    merchandise. Each reporter/product is requested separately because
    this API returns zero observations for "+"-joined filters; all years
    are requested together to keep the total number of calls manageable.
    """
    start_year = max(2002, int(SAMPLE_START[:4]))
    # Request through the current year. If Eurostat has not published any
    # observations for it yet, the response simply ends in the latest year
    # available; no source-code end-year bump is needed in future runs.
    end_year = datetime.date.today().year
    product_codes = HS_CODES + ["TOTAL"]
    all_rows = []
    failed_requests = []
    total_requests = len(COUNTRIES) * len(product_codes)
    request_num = 0

    print(f"  [diagnostic] Fetching HS2022 exports from {HS_EXPORT_DATASET}: "
          f"{total_requests} reporter/product requests covering "
          f"{start_year}-{end_year}.")

    for country in COUNTRIES:
        for product_code in product_codes:
            request_num += 1
            params = {
                "format": "JSON",
                "freq": "A",
                "reporter": country,
                "partner": "WORLD",
                "product": product_code,
                "flow": "2",  # export
                "indicators": "VALUE_EUR",
                "sinceTimePeriod": str(start_year),
                "untilTimePeriod": str(end_year),
            }
            try:
                part = eurostat_json_to_df(
                    HS_EXPORT_DATASET, params, base_url=COMEXT_BASE
                )
            except (ValueError, requests.exceptions.RequestException) as e:
                print(f"  [!] WARNING: {HS_EXPORT_DATASET} request for "
                      f"{country}/{product_code} failed: {e}")
                failed_requests.append((country, product_code))
                continue
            all_rows.append(part)
            time.sleep(0.05)
        print(f"  [diagnostic] ...{country} done "
              f"({request_num}/{total_requests} requests).")

    if not all_rows:
        raise SystemExit(
            f"\nfetch_hs_export_data: every {HS_EXPORT_DATASET} request failed."
        )
    if failed_requests:
        print(f"  [!] WARNING: {len(failed_requests)} reporter/product "
              f"request(s) returned no data: {failed_requests}")

    filtered = pd.concat(all_rows, ignore_index=True)
    required = {"reporter", "product", "time", "value"}
    missing = required - set(filtered.columns)
    if missing:
        raise SystemExit(
            f"\nfetch_hs_export_data: {HS_EXPORT_DATASET} response is missing "
            f"required columns {sorted(missing)}. Actual columns: "
            f"{list(filtered.columns)}"
        )
    filtered["country"] = filtered["reporter"].astype(str).str.strip().str.upper()
    filtered["hs_code_raw"] = filtered["product"].astype(str).str.strip().str.upper()
    filtered["year"] = pd.to_numeric(filtered["time"], errors="coerce").astype("Int64")
    filtered["value_eur"] = pd.to_numeric(filtered["value"], errors="coerce")
    filtered = filtered.dropna(
        subset=["country", "hs_code_raw", "year", "value_eur"]
    )

    latest_year = int(filtered["year"].max())
    if latest_year < end_year:
        print(f"  [diagnostic] {HS_EXPORT_DATASET} currently ends in "
              f"{latest_year}; no observations for {end_year} have been "
              "published yet.")
    elif latest_year == end_year:
        print(f"  [!] NOTE: {end_year} is the current calendar year; annual "
              "Comext values may represent year-to-date trade until Eurostat "
              "publishes the completed year.")

    wide = filtered.pivot_table(
        index=["country", "year"], columns="hs_code_raw",
        values="value_eur", aggfunc="first"
    ).reset_index()
    wide.columns.name = None

    rename_map = {code: f"HS_{code}" for code in HS_CODES}
    rename_map["TOTAL"] = "total_export"
    wide = wide.rename(columns=rename_map)

    hs_cols = [f"HS_{c}" for c in HS_CODES]
    expected_cols = ["country", "year"] + hs_cols + ["total_export"]
    for col in expected_cols:
        if col not in wide.columns:
            print(f"  [!] WARNING: expected column '{col}' not present -- "
                  f"added as all-missing.")
            wide[col] = pd.NA

    wide = wide[expected_cols].sort_values(["country", "year"]).reset_index(drop=True)
    wide["year"] = wide["year"].astype(int)

    # share: combined HS export value as a share of total merchandise exports
    wide["share"] = wide[hs_cols].sum(axis=1) / wide["total_export"]

    print(f"  [diagnostic] HS2022 export data: {wide.shape[0]} country-year "
          f"rows ({wide['year'].min()}-{wide['year'].max()}).")
    return wide


# ----------------------------------------------------------------------
# 6b. CPA 2.2-classified EU trade data (Comext DS-059366) -- a SEPARATE
#     source from fetch_hs_export_data() above (which uses HS/CN codes
#     via Comext DS-059341). This section fetches export values classified by
#     CPA (Statistical Classification of Products by Activity) instead,
#     for three specific CPA 2.2 product groups plus the total export
#     value, split by intra-EU vs. extra-EU trade flow.
# ----------------------------------------------------------------------

COMEXT_BASE = "https://ec.europa.eu/eurostat/api/comext/dissemination/statistics/1.0/data"
CPA_EUR_EXPORT_DATASET = "DS-059366"


def fetch_eur_export_data():
    """
    Export values (EUR) for CPA 2.2 product groups 26.1, 26.2, and 28.99,
    plus the total export value, BOTH intra-EU and extra-EU, for all 20
    configured euro area countries, 2002 through the current year -- from Comext dataset
    DS-059366 ("International trade of EU and non-EU countries since
    2002 by CPA 2.2"), per explicit instruction.

    FULL CODE DISCOVERY, not hardcoded guesses -- multiple rounds of live
    testing showed that guessing at this dataset's code notation (product
    codes like "CPA22_26.1", the measure code "VALUE_IN_EUR", the intra-EU
    partner code "EU27_2020") repeatedly matched zero observations, and
    that even codes found via the dataset's own STRUCTURE listing (the
    declared category list for a dimension) were not guaranteed to work
    as actual filter values. This function now:
    1. Runs _discover_cpa_codes() to read the real product-code candidates
       AND the real intra-EU partner code from the dataset's structure,
       then VALIDATES each candidate product code with its own live query
       before trusting it (see that function's docstring for why the
       structure listing alone was not sufficient).
    2. Requests EVERY dimension that has more than one target value
       (reporter, product) as a SEPARATE request per value, not "+"-joined
       -- confirmed via a live run that "+"-joining 10 reporters into one
       string matched zero observations even after every other parameter
       was corrected, while single-reporter requests worked; product is
       treated the same way on the (unconfirmed but consistent) assumption
       that the same limitation applies, since "+"-joined products also
       matched zero observations throughout testing.
    3. Uses "VALUE_EUR" (not "VALUE_IN_EUR") as the measure code --
       confirmed correct both by inspecting the user's own manually
       downloaded export from this exact dataset (its "INDICATORS" filter
       row reads "VALUE_EUR") and by it being recognized as a valid
       category in live error responses after the fix.

    Note also (separate from the above): CPA Version 2.2 itself only
    became the OFFICIAL classification for European statistics from
    2025 onward (Commission Delegated Regulation (EU) 2024/3103) -- this
    dataset's own title ("since 2002 by CPA 2.2") indicates Eurostat has
    back-cast the full historical series onto CPA 2.2, so requesting
    the historical period here is consistent with how the dataset is meant to be
    used, not a mismatch with when CPA 2.2 itself was adopted.

    Historically batched by ONE (year, partner, country, product)
    combination per request -- confirmed across several live runs that this dataset
    rejects "+"-joined multi-value requests for at least the reporter
    dimension (and, per testing, apparently product too) with silent
    zero-match responses rather than a clear "not supported" error, and
    separately that combining too many dimension values in one call can
    also trigger HTTP 413 (request too large). This means substantially
    more, smaller HTTP requests than earlier versions of this function
    (roughly years x 2 partners x 10 countries x 4 products), which is
    slower. For the expanded panel, repeated query parameters and
    multi-year ranges were tested and returned the expected dimensions:
    one annual-range batch per country is now attempted first, falling
    back to individual queries where dimension coverage is incomplete.
    """
    # NOTE: this dataset's own title says "since 2002" -- confirmed in a
    # live run that requesting years before that (2000, 2001) matches
    # zero observations for the TIME dimension specifically, with every
    # other dimension (reporter, partner, product, flow, indicators) all
    # resolving correctly. This is genuinely missing data, not a code
    # error, so those years are skipped here rather than requested and
    # guaranteed to fail.
    start_year = max(2002, int(SAMPLE_START[:4]))
    end_year = datetime.date.today().year

    # DISCOVERY STEP: find the dataset's REAL, VALIDATED product codes
    # for CPA 26.1, 26.2, 28.99, and "total", the REAL intra-EU partner
    # code, and whether "+"-joining multiple reporter/product values
    # into one request actually works -- see _discover_cpa_codes()'s
    # docstring for why each of these needed live validation rather than
    # being assumed. Probed on the most recent year in range (more
    # likely to have complete, non-camouflaged data than the earliest
    # years) and the FIRST country in COUNTRIES (arbitrary -- product/
    # partner codes don't vary by reporter).
    # The current year may not yet contain observations. Discover codes using
    # the newest year that validates successfully, while still requesting all
    # years through the current year below.
    discovery_result = None
    discovery_errors = []
    for probe_year in range(end_year, max(start_year, end_year - 5) - 1, -1):
        try:
            candidate_result = _discover_cpa_codes(
                reporter_probe=COUNTRIES[0], dataset=CPA_EUR_EXPORT_DATASET,
                base_url=COMEXT_BASE, probe_year=probe_year,
                all_reporters=COUNTRIES)
        except (ValueError, requests.exceptions.RequestException) as exc:
            discovery_errors.append(f"{probe_year}: {exc}")
            continue
        candidate_codes, candidate_intra, _, _ = candidate_result
        if (candidate_intra is not None
                and all(candidate_codes.get(key) is not None
                        for key in ("26.1", "26.2", "28.99", "total"))):
            discovery_result = candidate_result
            print(f"  [diagnostic] CPA code discovery used latest valid "
                  f"year {probe_year}.")
            break

    if discovery_result is None:
        detail = "\n  - ".join(discovery_errors) or "no year validated"
        raise SystemExit(
            "\nfetch_eur_export_data: CPA code discovery failed for the "
            f"current year and five preceding years. Attempts:\n  - {detail}")

    (discovered, intra_partner_code,
     reporter_can_join, product_can_join) = discovery_result
    code_map = {  # target label -> real dataset code (or None if unresolved)
        "CPA_261": discovered.get("26.1"),
        "CPA_262": discovered.get("26.2"),
        "CPA_2899": discovered.get("28.99"),
        "total_export": discovered.get("total"),
    }
    unresolved = [label for label, code in code_map.items() if code is None]
    if unresolved or intra_partner_code is None:
        problems = []
        if unresolved:
            problems.append(f"product code(s) for {unresolved}")
        if intra_partner_code is None:
            problems.append("the intra-EU partner code")
        raise SystemExit(
            f"\nfetch_eur_export_data: could not discover/validate "
            f"{' and '.join(problems)} -- see the [!] WARNING/[diagnostic] "
            f"lines above for what the discovery query actually returned, "
            f"and either widen the pattern-matching in "
            f"_discover_cpa_codes() or hardcode the correct code(s) "
            f"directly if you can identify them from that output."
        )
    partner_codes = {intra_partner_code: "intra", "EXT_EU27_2020": "extra"}

    # Repeated query parameters (product=261&product=262, NOT
    # product=261+262) plus a since/until year range were validated on
    # DS-059366. Fetch one small batch per country, preserving exactly
    # the discovered products, partner definitions and annual values.
    # Fall back to the original single-combination requests if the
    # batch response is incomplete at the dimension level.
    all_rows = []
    failed_requests = []
    fallback_reporters = []
    for country in COUNTRIES:
        params = {
            "format": "JSON", "freq": "A", "reporter": country,
            "partner": list(partner_codes),
            "product": list(code_map.values()),
            "flow": "2", "indicators": "VALUE_EUR",
            "sinceTimePeriod": str(start_year),
            "untilTimePeriod": str(end_year),
        }
        try:
            part = eurostat_json_to_df(
                CPA_EUR_EXPORT_DATASET, params, base_url=COMEXT_BASE)
            expected_pairs = set(itertools.product(partner_codes, code_map.values()))
            found_pairs = set(part[["partner", "product"]].itertuples(
                index=False, name=None))
            if (set(part["reporter"]) != {country}
                    or not expected_pairs.issubset(found_pairs)):
                raise ValueError("batched query did not return every requested "
                                 "partner/product combination")
            part["year"] = pd.to_numeric(part["time"], errors="raise").astype(int)
            if not part["year"].between(start_year, end_year).all():
                raise ValueError("batched query returned data outside the requested years")
            all_rows.append(part)
            print(f"  [diagnostic] {country}: {len(part)} CPA observations "
                  "(batched annual request).")
        except (ValueError, KeyError, requests.exceptions.RequestException) as exc:
            print(f"  [!] CPA batch for {country} failed ({exc}); "
                  "using the original individual-year requests.")
            fallback_reporters.append(country)
        time.sleep(0.05)

    reporter_batches = fallback_reporters
    product_batches = dict(code_map)
    total_requests = len(range(start_year, end_year + 1)) * len(partner_codes) * \
        len(reporter_batches) * len(product_batches)
    if fallback_reporters:
        print(f"  [diagnostic] DS-059366 fallback: {total_requests} request(s) "
              f"for {fallback_reporters}.")
    request_num = 0
    for year in (range(start_year, end_year + 1) if reporter_batches else []):
        for partner_code in partner_codes:
            for reporter_batch in reporter_batches:
                for target_label, product_code in product_batches.items():
                    request_num += 1
                    params = {
                        "format": "JSON",
                        "freq": "A",  # REQUIRED -- confirmed via a live run
                                       # that omitting this made the API
                                       # return an entirely empty result,
                                       # since without it the API cannot
                                       # resolve time="2000" as an ANNUAL
                                       # period.
                        "reporter": reporter_batch,
                        "partner": partner_code,
                        "product": product_code,
                        "flow": "2",  # export (Comext convention: 1=import, 2=export)
                        "indicators": "VALUE_EUR",
                        "time": str(year),
                    }
                    try:
                        df = eurostat_json_to_df(CPA_EUR_EXPORT_DATASET, params, base_url=COMEXT_BASE)
                    except ValueError as e:
                        # eurostat_json_to_df() already prints the full set of valid
                        # categories per dimension in its own error message when a
                        # query matches zero observations -- surface that here
                        # rather than aborting the whole collection run, since a
                        # single bad combination shouldn't necessarily block every
                        # other one from being collected.
                        print(f"  [!] WARNING: DS-059366 request for "
                              f"{year}/{partner_code}/{reporter_batch}/{target_label} failed: {e}")
                        failed_requests.append((year, partner_code, reporter_batch, target_label))
                        continue
                    except requests.exceptions.RequestException as e:
                        print(f"  [!] WARNING: DS-059366 request for "
                              f"{year}/{partner_code}/{reporter_batch}/{target_label} failed: {e}")
                        failed_requests.append((year, partner_code, reporter_batch, target_label))
                        continue
                    df["year"] = year
                    all_rows.append(df)
                    time.sleep(0.05)  # be polite to the API between requests
        # Progress marker after each YEAR (not each request) -- with
        # potentially hundreds of requests total, printing only once per
        # year keeps output readable while still making clear the fetch
        # is actively progressing rather than hanging.
        print(f"  [diagnostic] ...year {year} done "
              f"({request_num}/{total_requests} requests so far).")

    if not all_rows:
        raise SystemExit(
            "\nfetch_eur_export_data: EVERY request failed -- see the [!] "
            "WARNING lines above for Eurostat's own reported valid "
            "categories, and re-check the discovered product/partner "
            "codes or the flow code in fetch_eur_export_data() accordingly."
        )
    if failed_requests:
        print(f"  [!] WARNING: {len(failed_requests)} combination(s) "
              f"returned no data and were skipped "
              f"(showing up to 20): {failed_requests[:20]}")

    raw = pd.concat(all_rows, ignore_index=True)

    col_reporter = next((c for c in raw.columns if c.lower() == "reporter"), None)
    col_partner = next((c for c in raw.columns if c.lower() == "partner"), None)
    col_product = next((c for c in raw.columns if c.lower() == "product"), None)
    col_value = next((c for c in raw.columns if c.lower() == "value"), None)
    missing = [n for n, c in [("reporter", col_reporter), ("partner", col_partner),
                               ("product", col_product), ("value", col_value)] if c is None]
    if missing:
        raise SystemExit(
            f"\nfetch_eur_export_data: expected column(s) {missing} not found "
            f"in the flattened response. Actual columns: {list(raw.columns)}"
        )

    raw["country"] = raw[col_reporter].astype(str).str.strip().str.upper()
    raw["value_eur"] = pd.to_numeric(raw[col_value], errors="coerce")
    raw = raw.dropna(subset=["value_eur"])

    partner_label = dict(partner_codes)
    raw["flow_label"] = raw[col_partner].map(partner_label)
    unmapped = raw.loc[raw["flow_label"].isna(), col_partner].unique()
    if len(unmapped):
        print(f"  [!] WARNING: unrecognised partner code(s) in the response, "
              f"dropped: {list(unmapped)} -- if this is intra-/extra-EU under "
              f"a different code, update the partner_label mapping above.")
        raw = raw.dropna(subset=["flow_label"])

    product_label = {code: label for label, code in code_map.items()}
    raw["product_label"] = raw[col_product].map(product_label)
    unmapped_p = raw.loc[raw["product_label"].isna(), col_product].unique()
    if len(unmapped_p):
        print(f"  [!] WARNING: unrecognised product code(s) in the response, "
              f"dropped: {list(unmapped_p)}.")
        raw = raw.dropna(subset=["product_label"])

    raw["col_name"] = raw["product_label"] + "_" + raw["flow_label"]

    wide = raw.pivot_table(
        index=["country", "year"], columns="col_name", values="value_eur", aggfunc="first"
    ).reset_index()
    wide.columns.name = None

    expected_cols = ["country", "year"]
    for base in ["CPA_261", "CPA_262", "CPA_2899"]:
        expected_cols += [f"{base}_intra", f"{base}_extra"]
    expected_cols += ["total_export_intra", "total_export_extra"]
    for col in expected_cols:
        if col not in wide.columns:
            print(f"  [!] WARNING: expected column '{col}' not present in the "
                  f"result -- added as all-missing.")
            wide[col] = pd.NA

    wide = wide[expected_cols].sort_values(["country", "year"]).reset_index(drop=True)
    wide["year"] = wide["year"].astype(int)

    # "share": combined CPA export value (all groups, intra+extra) as a
    # share of total intra+extra exports -- computed here as a plain
    # pandas column (matching fetch_hs_export_data()'s own "share"
    # column) so this function's return value is self-consistent even
    # when used outside the Excel-writing path (e.g. in tests). The
    # Excel output itself REPLACES this column's cell values with a live
    # formula in the write loop below ("eur_export" branch), matching
    # the reference workbook's own eur_export!K2 formula -- this
    # pandas-computed value becomes that formula's cached result, so
    # the two are guaranteed to agree rather than silently drifting
    # apart.
    cpa_cols = [c for c in expected_cols if c.startswith("CPA_")]
    cpa_sum = wide[cpa_cols].sum(axis=1, skipna=True)
    total_all = wide["total_export_intra"].fillna(0) + wide["total_export_extra"].fillna(0)
    wide["share"] = np.where(total_all == 0, 0.0, cpa_sum / total_all)

    latest_year = int(wide["year"].max())
    if latest_year < end_year:
        print(f"  [diagnostic] {CPA_EUR_EXPORT_DATASET} currently ends in "
              f"{latest_year}; no observations for {end_year} have been "
              "published yet.")
    elif latest_year == end_year:
        print(f"  [!] NOTE: {end_year} is the current calendar year; annual "
              "Comext values may represent year-to-date trade until Eurostat "
              "publishes the completed year.")

    print(f"  [diagnostic] CPA 2.2 EU export data (DS-059366): {wide.shape[0]} "
          f"country-year rows, {wide['country'].nunique()} countries, years "
          f"{wide['year'].min()}-{wide['year'].max()}.")
    return wide


# ----------------------------------------------------------------------
# 7. Growth-literature control variables (added for a referee-requested
#    robustness check: trade openness, labor productivity level, GDP
#    per capita, population growth -- time-varying controls not
#    captured by entity fixed effects alone).
# ----------------------------------------------------------------------

WORLD_BANK_BASE = "https://api.worldbank.org/v2/country"


def _fetch_world_bank_indicator(indicator_code, value_col_name, countries=COUNTRIES_ISO3):
    """
    Shared logic for a single World Bank Open Data indicator, annual,
    for this project's countries. World Bank's v2 Indicators API
    (well-documented, stable, long-standing -- see
    datahelpdesk.worldbank.org) returns JSON as a 2-element array:
    [metadata_dict, list_of_observations]. Each observation has
    countryiso3code, date (year, as a string), and value (float or
    null for that country-year).

    HONESTY NOTE: this exact query was not independently live-tested
    against the World Bank API before delivery (unlike this project's
    Eurostat Comext queries, which went through extensive live trial-and-
    error earlier) -- the request/response format below follows the
    World Bank's own official API documentation closely and should
    work, but if it doesn't on first run, paste the printed diagnostic
    output (HTTP status, first part of the response) back to Claude.
    """
    country_codes = ";".join(c.lower() for c in countries)
    url = f"{WORLD_BANK_BASE}/{country_codes}/indicator/{indicator_code}"
    params = {"format": "json", "per_page": "20000",
              "date": f"{SAMPLE_START[:4]}:{SAMPLE_END[:4]}"}

    print(f"  Requesting World Bank indicator {indicator_code}:")
    print(f"    {url}")

    try:
        r = requests.get(url, params=params, timeout=60)
        r.raise_for_status()
    except requests.exceptions.RequestException as e:
        raise SystemExit(
            f"\n_fetch_world_bank_indicator({indicator_code}): network "
            f"request failed: {e.__class__.__name__}: {e}"
        )

    try:
        payload = r.json()
    except ValueError:
        raise SystemExit(
            f"\n_fetch_world_bank_indicator({indicator_code}): response "
            f"was not valid JSON. First 1000 chars:\n{r.text[:1000]}"
        )

    if not isinstance(payload, list) or len(payload) < 2 or payload[1] is None:
        raise SystemExit(
            f"\n_fetch_world_bank_indicator({indicator_code}): unexpected "
            f"response shape (expected a 2-element [metadata, observations] "
            f"list). Raw response (first 1500 chars):\n{str(payload)[:1500]}"
        )

    observations = payload[1]
    if not observations:
        raise SystemExit(
            f"\n_fetch_world_bank_indicator({indicator_code}): zero "
            f"observations returned. Metadata: {payload[0]}"
        )

    df = pd.DataFrame(observations)
    missing = {"countryiso3code", "date", "value"} - set(df.columns)
    if missing:
        raise SystemExit(
            f"\n_fetch_world_bank_indicator({indicator_code}): expected "
            f"columns {missing} not found. Actual columns: {list(df.columns)}."
        )

    df["country"] = df["countryiso3code"].map(ISO3_TO_ISO2)
    df["year"] = pd.to_numeric(df["date"], errors="coerce").astype("Int64")
    df[value_col_name] = pd.to_numeric(df["value"], errors="coerce")
    df = df.dropna(subset=["country", "year", value_col_name])

    found = set(df["country"].unique())
    missing_countries = set(COUNTRIES) - found
    if missing_countries:
        print(f"  [!] WARNING: no data returned for {missing_countries} -- "
              f"check these countries' ISO3 codes are valid World Bank "
              f"country codes.")

    df = df.sort_values(["country", "year"]).reset_index(drop=True)
    print(f"  [diagnostic] {indicator_code}: {len(df)} country-year rows "
          f"across {df['country'].nunique()} countries, years "
          f"{int(df['year'].min())}-{int(df['year'].max())}.")
    return df[["country", "year", value_col_name]]


def fetch_trade_openness():
    """
    Trade (% of GDP) -- exports plus imports of goods and services,
    as a share of GDP. World Bank indicator NE.TRD.GNFS.ZS.
    https://data.worldbank.org/indicator/NE.TRD.GNFS.ZS
    """
    return _fetch_world_bank_indicator("NE.TRD.GNFS.ZS", "trade_openness")


def fetch_population_growth():
    """
    Population growth (annual %). World Bank indicator SP.POP.GROW.
    https://data.worldbank.org/indicator/SP.POP.GROW
    """
    return _fetch_world_bank_indicator("SP.POP.GROW", "population_growth")


def fetch_productivity_growth():
    """
    Real labour productivity per hour worked, YEAR-ON-YEAR growth
    (log-difference x100), computed from the underlying index
    (2015=100). Eurostat dataset nama_10_lp_ulc, na_item=RLPR_HW.
    https://ec.europa.eu/eurostat/databrowser/view/tipsna70

    SWITCHED FROM OECD PDB (MEASURE=GDPHRS) to Eurostat after the OECD
    PDB query consistently failed with HTTP 500 ("Object reference not
    set to an instance of an object") for this project's specific
    10-country combination -- even after the query was corrected to
    exactly match an independently confirmed-working reference
    template. The likely cause was never fully isolated (a data gap
    for one specific country was suspected but not confirmed), and
    Eurostat is both already proven reliable elsewhere in this script
    (fetch_gdp_level(), fetch_ict_investment_share()) and the more
    natural source for a euro-area-only panel like this one.

    DELIBERATE EXCEPTION to this script's usual "collect levels only,
    compute growth at modeling time" convention (see fetch_gdp_level()'s
    docstring for that general rule): this series is explicitly wanted
    as a GROWTH rate (it is a referee-requested growth-literature
    control variable -- see the original request this whole batch of
    four new series was added for), so the transformation is done here
    rather than left to the modeling scripts. Growth is computed as
    100*(ln(index_t) - ln(index_{t-1})), matching this project's
    existing log-difference growth convention used elsewhere (e.g.
    dgdp in the modeling scripts) rather than a simple percentage-
    change formula, for consistency. Annual data, so period-over-period
    here is already year-on-year (no separate multi-period lag needed,
    unlike GDP's quarterly YoY, which needs a 4-quarter shift).
    """
    params = {
        "format": "JSON",
        "na_item": "RLPR_HW",
        "unit": "I15",
        "geo": EUROSTAT_GEOS,
        "sinceTimePeriod": "2000",
    }
    df = eurostat_json_to_df("nama_10_lp_ulc", params)
    df = df.rename(columns={"geo": "country", "time": "year"})
    df["year"] = pd.to_numeric(df["year"], errors="coerce").astype("Int64")
    df["index_value"] = pd.to_numeric(df["value"], errors="coerce")
    df = df[["country", "year", "index_value"]].dropna().sort_values(["country", "year"])

    df["productivity_growth"] = df.groupby("country")["index_value"].transform(
        lambda s: 100 * (np.log(s) - np.log(s.shift(1)))
    )
    df = df.dropna(subset=["productivity_growth"])

    print(f"  [diagnostic] Real labour productivity growth (YoY, log-diff): "
          f"{len(df)} country-year rows across {df['country'].nunique()} "
          f"countries.")
    return df[["country", "year", "productivity_growth"]]


def fetch_gdp_per_capita():
    """
    GDP per capita, chain-linked volumes (2010), euro per capita.
    Eurostat dataset nama_10_pc, na_item=B1GQ (the same GDP code
    fetch_gdp_level() already uses, just per-capita instead of
    aggregate), unit=CLV10_EUR_HAB.
    https://ec.europa.eu/eurostat/web/products-datasets/-/nama_10_pc

    SWITCHED FROM OECD PDB (MEASURE=GDPPOP) to Eurostat for the same
    reason as fetch_productivity_growth() above: the OECD PDB query
    consistently failed with HTTP 500 for this project's specific
    10-country combination, even using an independently confirmed-
    valid unit/price-base combination for this exact measure -- see
    fetch_productivity_growth()'s docstring for the fuller explanation.
    """
    params = {
        "format": "JSON",
        "na_item": "B1GQ",
        "unit": "CLV10_EUR_HAB",
        "geo": EUROSTAT_GEOS,
        "sinceTimePeriod": "2000",
    }
    df = eurostat_json_to_df("nama_10_pc", params)
    df = df.rename(columns={"geo": "country", "time": "year"})
    df["year"] = pd.to_numeric(df["year"], errors="coerce").astype("Int64")
    df["gdp_per_capita"] = pd.to_numeric(df["value"], errors="coerce")
    df = df[["country", "year", "gdp_per_capita"]].dropna().sort_values(["country", "year"])
    print(f"  [diagnostic] GDP per capita: {len(df)} country-year rows "
          f"across {df['country'].nunique()} countries.")
    return df


def fetch_hicp_index():
    """
    HICP (Harmonised Index of Consumer Prices), INDEX LEVEL (2015=100),
    per country -- NOT a year-on-year rate. Eurostat dataset
    prc_hicp_midx ("HICP - monthly data, index"), unit=I15 (index,
    2015=100), coicop=CP00 (All-items HICP -- the headline measure, not
    a COICOP sub-category).
    https://ec.europa.eu/eurostat/databrowser/view/prc_hicp_midx

    Confirmed dataset/parameter combination (unit=I15, coicop=CP00) via
    multiple independent, published query examples for this exact
    dataset.

    Monthly at source (unlike this project's other Eurostat control
    series, which are all annual) -- resampled to quarterly (mean), the
    same convention this project already uses for other monthly
    sources (e.g. fetch_gpr_global()'s monthly-to-quarterly resample).
    This is a plain INDEX LEVEL -- any growth-rate transformation
    (YoY, QoQ, etc.) is left to the modeling scripts, matching this
    project's usual "collect levels only" convention (see
    fetch_gdp_level()'s docstring) -- unlike fetch_productivity_growth(),
    which is a deliberate, referee-requested exception to that
    convention.
    """
    params = {
        "format": "JSON",
        "unit": "I15",
        "coicop": "CP00",
        "geo": EUROSTAT_GEOS,
        "sinceTimePeriod": "2000-01",
    }
    df = eurostat_json_to_df("prc_hicp_midx", params)
    df = df.rename(columns={"geo": "country", "time": "month"})
    df["month"] = pd.to_datetime(df["month"], format="%Y-%m", errors="coerce")
    df["hicp_index"] = pd.to_numeric(df["value"], errors="coerce")
    df = df[["country", "month", "hicp_index"]].dropna().sort_values(["country", "month"])
    if df.empty:
        raise ValueError(
            "fetch_hicp_index: zero valid (country, month, value) rows "
            "after parsing the Eurostat response -- check unit/coicop codes "
            "are still current."
        )

    out = []
    for country, g in df.groupby("country"):
        g = g.set_index("month")
        q = g["hicp_index"].resample("QE").mean()
        q.index = q.index.to_period("Q")
        q = q.reset_index().rename(columns={"month": "quarter"})
        q["country"] = country
        out.append(q)
    result = pd.concat(out, ignore_index=True)
    result = result[["country", "quarter", "hicp_index"]].dropna()

    print(f"  [diagnostic] HICP index (2015=100): {len(result)} country-quarter "
          f"rows across {result['country'].nunique()} countries.")
    return result


# ----------------------------------------------------------------------
# EU State Aid Scoreboard support share
# ----------------------------------------------------------------------

def _state_aid_get_with_retry(client, url, *, attempts=4, backoff=2.0,
                              **kwargs):
    """GET with retries for transient connection failures and throttling."""
    last_error = None
    for attempt in range(1, attempts + 1):
        try:
            response = client.get(url, **kwargs)
            if response.status_code in {429, 500, 502, 503, 504}:
                response.raise_for_status()
            return response
        except (requests.ConnectionError, requests.Timeout,
                requests.exceptions.ChunkedEncodingError,
                requests.HTTPError) as exc:
            last_error = exc
            if attempt == attempts:
                break
            wait = backoff ** (attempt - 1)
            print(f"  [!] State Aid download error ({exc}); "
                  f"retrying in {wait:.0f}s...")
            time.sleep(wait)
    raise last_error


def _qlik_rpc(ws, request_id, handle, method, params):
    """Send one QIX JSON-RPC request, ignoring async notifications."""
    ws.send(json.dumps({
        "jsonrpc": "2.0", "id": request_id, "handle": handle,
        "method": method, "params": params,
    }))
    while True:
        message = json.loads(ws.recv())
        if message.get("id") != request_id:
            continue
        if "error" in message:
            raise RuntimeError(
                f"Qlik {method} failed: "
                f"{message['error'].get('message', message['error'])}")
        return message["result"]


def _read_state_aid_export(content):
    """Read the official OOXML export and locate its header row."""
    workbook = pd.ExcelFile(io.BytesIO(content))
    for sheet_name in workbook.sheet_names:
        preview = pd.read_excel(
            workbook, sheet_name=sheet_name, header=None, nrows=15)
        for header_row, row in preview.iterrows():
            labels = {str(value).strip().lower() for value in row.dropna()}
            if (any("member state" in label for label in labels)
                    and any("expenditure year" in label for label in labels)):
                return pd.read_excel(
                    workbook, sheet_name=sheet_name, header=header_row)
    raise ValueError(
        "The State Aid Scoreboard export no longer contains the expected "
        "Member State and Expenditure Year columns. Its schema may have changed.")


def _find_state_aid_column(columns, required_terms, forbidden_terms=()):
    for column in columns:
        label = " ".join(str(column).lower().replace("_", " ").split())
        if (all(term in label for term in required_terms)
                and not any(term in label for term in forbidden_terms)):
            return column
    return None


def _resolve_qlik_export_url(export_url):
    """Route a temporary export through the dashboard virtual proxy."""
    parsed = requests.utils.urlparse(export_url)
    path = parsed.path
    if path.startswith("/tempcontent/"):
        path = STATE_AID_PREFIX.rstrip("/") + path
    elif not path.startswith(STATE_AID_PREFIX):
        path = STATE_AID_PREFIX.rstrip("/") + "/" + path.lstrip("/")
    return requests.utils.urlunparse((
        "https", STATE_AID_HOST, path, parsed.params,
        parsed.query, parsed.fragment,
    ))


def _fetch_state_aid_scoreboard_export():
    """Download the Commission dashboard's disaggregated statistics."""
    base_url = f"https://{STATE_AID_HOST}{STATE_AID_PREFIX}"
    mashup_url = (
        base_url + "extensions/COMP_Scoreboard_MT/COMP_Scoreboard_MT.html")
    session = requests.Session()
    session.headers.update({
        "User-Agent": "Mozilla/5.0 EU-State-Aid-data-collector",
    })
    landing = _state_aid_get_with_retry(session, mashup_url, timeout=60)
    landing.raise_for_status()

    csrf_token = landing.headers.get("qlik-csrf-token")
    if not csrf_token:
        try:
            token_response = _state_aid_get_with_retry(
                session, base_url + "qps/csrftoken", timeout=30,
                headers={"Origin": f"https://{STATE_AID_HOST}"})
            if token_response.ok:
                csrf_token = token_response.headers.get("qlik-csrf-token")
        except requests.RequestException:
            pass

    identity = str(uuid.uuid4())
    ws_url = (f"wss://{STATE_AID_HOST}{STATE_AID_PREFIX}app/"
              f"{STATE_AID_APP_ID}/identity/{identity}")
    if csrf_token:
        ws_url += f"?qlik-csrf-token={csrf_token}"

    cookie = "; ".join(
        f"{name}={value}" for name, value in session.cookies.items())
    extra_headers = [f"User-Agent: {session.headers['User-Agent']}"]
    if csrf_token:
        extra_headers.append(f"qlik-csrf-token: {csrf_token}")

    ws = websocket.create_connection(
        ws_url, timeout=90, origin=f"https://{STATE_AID_HOST}",
        cookie=cookie or None, header=extra_headers)
    try:
        opened = _qlik_rpc(
            ws, 1, -1, "OpenDoc", [STATE_AID_APP_ID, "", "", "", False])
        app_handle = opened["qReturn"]["qHandle"]
        export_object = _qlik_rpc(
            ws, 2, app_handle, "GetObject", [STATE_AID_EXPORT_OBJECT_ID])
        object_handle = export_object["qReturn"]["qHandle"]
        exported = _qlik_rpc(
            ws, 3, object_handle, "ExportData", ["OOXML", "", "", "A"])

        # The URL is short-lived and tied to this live engine session.
        # Propagate cookies from the WebSocket upgrade and download through
        # the same virtual-proxy prefix; root /tempcontent returns HTTP 403.
        handshake_headers = ws.getheaders() or {}
        set_cookie_headers = []
        for header_name, header_value in handshake_headers.items():
            if header_name.lower() == "set-cookie":
                if isinstance(header_value, (list, tuple)):
                    set_cookie_headers.extend(header_value)
                else:
                    set_cookie_headers.append(header_value)
        for set_cookie in set_cookie_headers:
            parsed_cookie = SimpleCookie()
            parsed_cookie.load(set_cookie)
            for name, morsel in parsed_cookie.items():
                session.cookies.set(
                    name, morsel.value, domain=STATE_AID_HOST,
                    path=morsel["path"] or "/")

        download_url = _resolve_qlik_export_url(exported["qUrl"])
        response = _state_aid_get_with_retry(
            session, download_url, timeout=180,
            headers={
                "Referer": mashup_url,
                "Origin": f"https://{STATE_AID_HOST}",
                "Accept": ("application/vnd.openxmlformats-officedocument."
                           "spreadsheetml.sheet,application/octet-stream,*/*"),
            })
        if response.status_code == 403:
            raise requests.HTTPError(
                "The State Aid export was rejected with HTTP 403 even through "
                "the Qlik virtual proxy. The dashboard's public-access setup "
                "may have changed. Attempted URL: " + download_url,
                response=response)
        response.raise_for_status()
        content = response.content
    finally:
        ws.close()
    return _read_state_aid_export(content)


def fetch_government_support_share():
    """Return State aid expenditure/GDP through the latest complete year."""
    raw = _fetch_state_aid_scoreboard_export()
    country_col = _find_state_aid_column(raw.columns, ("member", "state"))
    year_col = _find_state_aid_column(raw.columns, ("expenditure", "year"))
    aid_col = _find_state_aid_column(
        raw.columns, ("aid", "current"),
        ("constant", "%", "gdp", "nominal"))
    if aid_col is None:
        aid_col = _find_state_aid_column(
            raw.columns, ("aid", "element"),
            ("constant", "%", "gdp", "nominal"))
    if country_col is None or year_col is None or aid_col is None:
        raise ValueError(
            "Could not identify the country, year and current-price aid "
            f"columns in the Scoreboard export. Columns: {list(raw.columns)}")

    state_aid = raw[[country_col, year_col, aid_col]].copy()
    state_aid.columns = ["country_name", "year", "state_aid_m_eur"]
    name_to_iso2 = {name.casefold(): code for code, name in COUNTRY_NAME_MAP.items()}
    name_to_iso2.update({"slovak republic": "SK", "hellas": "GR"})
    state_aid["country"] = (
        state_aid["country_name"].astype(str).str.strip().str.casefold()
        .map(name_to_iso2))
    state_aid["year"] = pd.to_numeric(state_aid["year"], errors="coerce")
    state_aid["state_aid_m_eur"] = pd.to_numeric(
        state_aid["state_aid_m_eur"].astype(str)
        .str.replace("\u00a0", "", regex=False)
        .str.replace(",", "", regex=False), errors="coerce")
    state_aid = state_aid[
        state_aid["country"].isin(COUNTRIES)
        & state_aid["year"].between(
            STATE_AID_START_YEAR, datetime.date.today().year)
    ].dropna(subset=["state_aid_m_eur"])
    state_aid = (state_aid.groupby(["country", "year"], as_index=False)
                 ["state_aid_m_eur"].sum())
    state_aid["year"] = state_aid["year"].astype(int)

    if state_aid.empty:
        raise ValueError(
            "The live State Aid export contains no usable observations for "
            f"the configured countries from {STATE_AID_START_YEAR} onward.")

    # A new Scoreboard vintage can briefly expose an incomplete newest year.
    # Extend the output only through the newest year containing every country.
    # Earlier years may genuinely lack data for countries that joined the EU
    # later; report gaps instead of aborting or inventing observations.
    countries_per_year = state_aid.groupby("year")["country"].nunique()
    complete_years = countries_per_year[
        countries_per_year == len(COUNTRIES)].index.tolist()
    latest_source_year = int(state_aid["year"].max())
    if not complete_years:
        print("  [!] The live State Aid export has no year containing all "
              "20 countries. Retaining available observations through the "
              f"latest source year ({latest_source_year}); missing data "
              "will be reported, not invented.")
        latest_complete_year = latest_source_year
    else:
        latest_complete_year = int(max(complete_years))
    if latest_source_year > latest_complete_year:
        missing_latest = sorted(
            set(COUNTRIES) - set(state_aid.loc[
                state_aid["year"] == latest_source_year, "country"]))
        print(f"  [!] State Aid year {latest_source_year} is present but "
              f"incomplete for this panel (missing {missing_latest}); it is "
              f"temporarily excluded. Latest complete year: "
              f"{latest_complete_year}.")
    state_aid = state_aid[
        state_aid["year"] <= latest_complete_year].copy()

    gdp_raw = eurostat_json_to_df("nama_10_gdp", {
        "freq": "A", "unit": "CP_MEUR", "na_item": "B1GQ",
        "geo": EUROSTAT_GEOS,
        "sinceTimePeriod": str(STATE_AID_START_YEAR),
        "untilTimePeriod": str(latest_complete_year),
    })
    gdp = gdp_raw.rename(columns={"geo": "country", "time": "year"})
    gdp["year"] = pd.to_numeric(gdp["year"], errors="coerce")
    gdp["gdp_m_eur"] = pd.to_numeric(gdp["value"], errors="coerce")
    gdp = gdp[["country", "year", "gdp_m_eur"]].dropna()
    gdp["year"] = gdp["year"].astype(int)

    output = state_aid.merge(gdp, on=["country", "year"], how="left")
    output["support_share"] = (
        output["state_aid_m_eur"] / output["gdp_m_eur"])
    output = output[[
        "country", "year", "state_aid_m_eur", "gdp_m_eur",
        "support_share",
    ]].sort_values(["country", "year"]).reset_index(drop=True)

    expected = {
        (country, year) for country in COUNTRIES
        for year in range(STATE_AID_START_YEAR, latest_complete_year + 1)
    }
    actual = set(output[["country", "year"]].itertuples(
        index=False, name=None))
    missing = sorted(expected - actual)
    unexpected = sorted(actual - expected)
    if unexpected:
        raise ValueError(f"Unexpected State Aid country/year rows: {unexpected[:15]}")
    if missing:
        print(f"  [!] State Aid: {len(missing)} historical country-year pairs "
              f"are absent (examples: {missing[:15]}). Newer EU Member States "
              "may have shorter histories. These observations are not imputed.")
    missing_gdp = output["gdp_m_eur"].isna().sum()
    if missing_gdp:
        print(f"  [!] State Aid: nominal GDP is missing for {missing_gdp} "
              "observations; corresponding support shares will remain blank.")

    print(f"  [diagnostic] Government support: {len(output)} observations, "
          f"{output['country'].nunique()} countries, "
          f"{output['year'].min()}-{output['year'].max()}.")
    return output


# ----------------------------------------------------------------------
# Extended government support -- annual Eurostat ESA 2010 aggregates
# ----------------------------------------------------------------------

def _fetch_support_ext_eurostat(dataset, params):
    """Retry transient HTTP failures for the two extended-support sources."""
    for attempt in range(1, 4):
        try:
            return eurostat_json_to_df(dataset, params)
        except (requests.ConnectionError, requests.Timeout,
                requests.exceptions.ChunkedEncodingError,
                requests.HTTPError) as exc:
            status = (exc.response.status_code
                      if isinstance(exc, requests.HTTPError)
                      and exc.response is not None else None)
            if attempt == 3 or (status is not None
                                 and status not in {429, 500, 502, 503, 504}):
                raise
            wait = 2 ** (attempt - 1)
            print(f"  [!] Extended support: {dataset} download failed "
                  f"({exc}); retrying in {wait}s...")
            time.sleep(wait)


def fetch_government_support_ext():
    """Return D3PAY + D92PAY + D99PAY in million EUR and its share of GDP.

    Source: Eurostat gov_10a_main, annual general government (S13),
    current-price million euro (MIO_EUR). D9PAY (capital transfers
    payable) is the published aggregate of D92PAY (investment grants)
    and D99PAY (other capital transfers) in general-government
    expenditure. Use that equivalent aggregate when detail is missing;
    otherwise sum the three individually reported components.

    https://ec.europa.eu/eurostat/databrowser/view/gov_10a_main/default/table
    ESA government-expenditure definition:
    https://ec.europa.eu/eurostat/esa2010/chapter/view/20/

    The sheet has the same five-column layout as support: country,
    year, extended support in column C, GDP in column D, and support
    share in column E (fraction, not multiplied by 100). This is a
    measure of broad subsidies and capital transfers, not exclusively
    crisis-related spending.
    """
    items = ["D3PAY", "D92PAY", "D99PAY", "D9PAY"]
    start_year = STATE_AID_START_YEAR  # same start as the support sheet
    end_year = datetime.date.today().year
    raw = _fetch_support_ext_eurostat("gov_10a_main", {
        "freq": "A", "unit": "MIO_EUR", "sector": "S13",
        "na_item": items, "geo": EUROSTAT_GEOS,
        "sinceTimePeriod": str(start_year),
        "untilTimePeriod": str(end_year),
    }).rename(columns={"geo": "country", "time": "year"})
    raw["country"] = raw["country"].replace(EUROSTAT_TO_ISO2)
    raw["year"] = pd.to_numeric(raw["year"], errors="coerce")
    raw["value"] = pd.to_numeric(raw["value"], errors="coerce")
    raw = raw[raw["country"].isin(COUNTRIES)
              & raw["year"].between(start_year, end_year)
              & raw["na_item"].isin(items)].dropna(subset=["value"])
    if raw.empty:
        raise ValueError("Eurostat returned no extended support observations.")
    raw["year"] = raw["year"].astype(int)
    # pivot (not pivot_table with sum) deliberately rejects duplicate
    # source observations instead of double-counting them.
    wide = raw.pivot(index=["country", "year"], columns="na_item",
                     values="value").reindex(columns=items)
    individual_capital = wide[["D92PAY", "D99PAY"]].sum(axis=1, min_count=2)
    # A missing separate D99PAY cell is NOT necessarily zero. Eurostat's
    # D9PAY is an equivalent total, available e.g. for Austria in 2025.
    # Use it only as a substitute for the two capital-transfer components;
    # never add it to D92PAY or D99PAY (which would double-count them).
    aggregate_used = (individual_capital.isna() & wide["D9PAY"].notna()
                      & wide["D3PAY"].notna())
    # Verify the accounting identity wherever all details are available.
    # The source reports in million EUR to one decimal place, so allow
    # rounding discrepancies up to 0.1 million EUR.
    inconsistent = (individual_capital - wide["D9PAY"]).abs().gt(0.100001)
    if inconsistent.any():
        print(f"  [!] Extended support: {int(inconsistent.sum())} observations "
              "have a published D9PAY that differs from D92PAY + D99PAY "
              "beyond rounding; the individual components take priority.")
    capital = individual_capital.combine_first(wide["D9PAY"])
    total = wide["D3PAY"] + capital  # NaN if either required value missing
    total.name = "support_ext_m_eur"
    latest_year = int(raw["year"].max())
    # Keep a complete country-year grid even if the latest release is
    # partial. Do not silently drop published newest-year observations,
    # or fill a missing total with zero. No future-year placeholder rows.
    expected = pd.MultiIndex.from_product(
        [COUNTRIES, range(start_year, latest_year + 1)],
        names=["country", "year"])
    output = total.reindex(expected).reset_index()

    gdp_raw = _fetch_support_ext_eurostat("nama_10_gdp", {
        "freq": "A", "unit": "CP_MEUR", "na_item": "B1GQ",
        "geo": EUROSTAT_GEOS,
        "sinceTimePeriod": str(start_year),
        "untilTimePeriod": str(latest_year),
    }).rename(columns={"geo": "country", "time": "year"})
    gdp_raw["country"] = gdp_raw["country"].replace(EUROSTAT_TO_ISO2)
    gdp_raw["year"] = pd.to_numeric(gdp_raw["year"], errors="coerce")
    gdp_raw["gdp_m_eur"] = pd.to_numeric(gdp_raw["value"], errors="coerce")
    gdp = gdp_raw[gdp_raw["country"].isin(COUNTRIES)
                  & gdp_raw["year"].between(start_year, latest_year)][
                      ["country", "year", "gdp_m_eur"]].copy()
    gdp["year"] = gdp["year"].astype(int)
    output = output.merge(gdp, on=["country", "year"], how="left",
                          validate="one_to_one")
    output["support_share"] = (output["support_ext_m_eur"] /
                               output["gdp_m_eur"].where(output["gdp_m_eur"] > 0))
    output = output[["country", "year", "support_ext_m_eur", "gdp_m_eur",
                     "support_share"]].sort_values(
                         ["country", "year"]).reset_index(drop=True)
    complete = output["support_ext_m_eur"].notna()
    if not complete.any():
        raise ValueError("Eurostat returned no complete extended support totals.")
    print(f"  [diagnostic] Extended support: {int(complete.sum())}/{len(output)} "
          f"country-year totals; {start_year}-{latest_year}. "
          f"D9PAY used as equivalent capital-transfer total in "
          f"{int(aggregate_used.sum())} observations.")
    if (~complete).any():
        print(f"  [!] Extended support: {int((~complete).sum())} incomplete totals "
              "are left blank, not set to zero.")
    latest_complete = output.loc[complete & (output["year"] == latest_year),
                                 "country"].nunique()
    print(f"  [coverage] Extended support {latest_year}: "
          f"{latest_complete}/{len(COUNTRIES)} complete country totals.")
    if latest_year < end_year:
        print(f"  [!] Extended support: no annual observations yet for "
              f"{end_year}; latest published year is {latest_year}.")
    missing_share = complete & output["support_share"].isna()
    if missing_share.any():
        print(f"  [!] Extended support: GDP unavailable or nonpositive for "
              f"{int(missing_share.sum())} totals; shares left blank.")
    return output


def prepare_sheets_for_excel(sheets):
    """Sort every country sheet by ISO2 and period, with formula-safe indices."""
    # Convert any Period-typed "quarter" columns to plain strings
    # (e.g. "2000Q1") for Excel -- matches the existing ai_data.xlsx
    # convention exactly; Excel/openpyxl cannot write pandas Period
    # objects directly.
    for name, df in sheets.items():
        if "country" in df.columns:
            df["country"] = df["country"].replace(EUROSTAT_TO_ISO2)
            unexpected = set(df["country"].dropna().unique()) - set(COUNTRIES)
            if unexpected:
                raise ValueError(f"{name}: unexpected country codes: {sorted(unexpected)}")
            period_col = next((c for c in ("year", "quarter", "month")
                               if c in df.columns), None)
            keys = ["country"] + ([period_col] if period_col else [])
            df = df.sort_values(keys, kind="stable").reset_index(drop=True)
            if df.duplicated(keys).any():
                raise ValueError(f"{name}: duplicate country/period keys in output")
            missing = set(COUNTRIES) - set(df["country"].unique())
            if missing:
                print(f"  [!] {name}: no source observations for {sorted(missing)}.")
            print(f"  [coverage] {name}: {df['country'].nunique()}/{len(COUNTRIES)} "
                  "country codes present.")
        else:
            df = df.reset_index(drop=True)
        if "quarter" in df.columns:
            df["quarter"] = df["quarter"].astype(str)
        sheets[name] = df

    return sheets


def _annual_gdp_share_lookup(gdp_df):
    """Match complete country-years to live references in the final GDP sheet.

    GDP column C contains quarterly real GDP in million EUR. Its annual
    level is the sum of all four quarters; a missing/invalid quarter
    must not turn a partial sum into an annual GDP denominator.
    """
    gdp = gdp_df[["country", "quarter", "gdp_level"]].copy().reset_index(drop=True)
    gdp["excel_row"] = gdp.index + 2
    gdp["period"] = pd.PeriodIndex(gdp["quarter"], freq="Q")
    gdp["year"] = gdp["period"].dt.year
    gdp["quarter_number"] = gdp["period"].dt.quarter
    gdp["gdp_level"] = pd.to_numeric(gdp["gdp_level"], errors="coerce")
    if gdp.duplicated(["country", "period"]).any():
        raise ValueError("GDP shares: duplicate country-quarter observations.")

    lookup = {}
    for (country, year), group in gdp.groupby(["country", "year"]):
        group = group.sort_values("period")
        if (len(group) != 4
                or set(group["quarter_number"]) != {1, 2, 3, 4}
                or not np.isfinite(group["gdp_level"]).all()
                or not (group["gdp_level"] > 0).all()):
            continue

        rows = group["excel_row"].astype(int).tolist()
        # The final output is sorted by country and quarter; use a
        # contiguous range when possible, and explicit cells otherwise.
        if rows == list(range(rows[0], rows[0] + 4)):
            ref = f"SUM(gdp!C{rows[0]}:C{rows[-1]})"
        else:
            ref = "SUM(" + ",".join(f"gdp!C{r}" for r in rows) + ")"
        lookup[(country, int(year))] = (ref, float(group["gdp_level"].sum()))
    return lookup


def _write_annual_gdp_share_formulas(worksheet, df, sheet_name, gdp_lookup):
    """Write the additional live GDP-share column and its numeric caches."""
    if sheet_name == "ict_inv":
        name = "ict_share_gdp"
        expected = ["N1132G", "N1173G", "N112G_secJ", "N117G_secJ", "N1173G_secJ"]
        if list(df.columns[2:7]) != expected or list(df.columns[9:]) != [name]:
            raise ValueError("ict_inv: unexpected columns for GDP-share formula.")
        col = 9  # J (zero-based column index)
        euro_multiplier = 1.0  # ICT investment and GDP are both in million EUR.
    elif sheet_name == "hs_export":
        name = "share_gdp"
        expected = [f"HS_{code}" for code in HS_CODES]
        if list(df.columns[2:10]) != expected or list(df.columns[12:]) != [name]:
            raise ValueError("hs_export: unexpected columns for GDP-share formula.")
        col = 12  # M (zero-based column index)
        euro_multiplier = 1_000_000.0  # Comext exports are in EUR, GDP in million EUR.
    else:
        raise ValueError(f"Unknown GDP-share sheet: {sheet_name}")

    worksheet.write_comment(0, col, (
        "Denominator: sum of quarterly real GDP (Q1-Q4) for the same "
        "country and year, referenced live from the gdp sheet. "
        "Source: Eurostat namq_10_gdp, CLV10_MEUR, SCA. "
        "Incomplete GDP years remain blank. Numerator is at current prices; "
        "this is a ratio to real GDP, not nominal GDP."
    ), {"author": "Source and definition", "width": 370, "height": 125})

    cached_values = []
    missing_gdp = 0
    for i, row in enumerate(df.itertuples(index=False)):
        key = (row.country, int(row.year))
        if key not in gdp_lookup:
            cached_values.append(np.nan)
            missing_gdp += 1
            continue
        gdp_ref, annual_gdp = gdp_lookup[key]
        excel_row = i + 2
        # Excel arithmetic and SUM treat blank input cells as zero.
        terms = [0.0 if pd.isna(getattr(row, c)) else float(getattr(row, c))
                 for c in expected]
        if sheet_name == "ict_inv":
            numerator = sum(terms[:4]) - terms[4]
            formula = (f"=(C{excel_row}+D{excel_row}+E{excel_row}"
                       f"+F{excel_row}-G{excel_row})/{gdp_ref}")
        else:
            numerator = sum(terms)
            formula = f"=SUM(C{excel_row}:J{excel_row})/({gdp_ref}*1000000)"
        cached_value = numerator / (annual_gdp * euro_multiplier)
        if not np.isfinite(cached_value):
            cached_values.append(np.nan)
            continue
        worksheet.write_formula(i + 1, col, formula, value=cached_value)
        cached_values.append(cached_value)

    # Keep the in-memory sheet summary consistent with the final workbook.
    df[name] = cached_values
    if missing_gdp:
        print(f"  [!] {sheet_name}: {missing_gdp} {name} rows left blank "
              "because complete annual GDP is unavailable.")


if __name__ == "__main__":
    print("=" * 70)
    print("DATA COLLECTION -- fetching every raw series this project uses")
    print("=" * 70)
    print(f"Configured countries ({len(COUNTRIES)}): {', '.join(COUNTRIES)}")
    sheets = {}

    print("\n[1/22] GDP level (Eurostat)...")
    sheets["gdp"] = fetch_gdp_level()

    print("\n[2/22] ICT investment share (Eurostat)...")
    sheets["ict_inv"] = fetch_ict_investment_share()

    print("\n[3/22] AI incoming investment counts (ETO/CSET, automatic live export)...")
    sheets["ai_inv"] = fetch_ai_investment(sheets["gdp"])

    print("\n[4/22] National equity indices (Yahoo Finance / FRED / public exchange-index histories)...")
    sheets["index_nat"] = fetch_national_indices_raw()

    print("\n[5/22] Semiconductor index ^SOX (Yahoo Finance)...")
    sheets["index_sox"] = fetch_semiconductor_raw()

    print("\n[6/22] MSCI World index (Yahoo Finance)...")
    sheets["index_msci"] = fetch_msci_world_raw()

    print("\n[7/22] STOXX Europe 600 index (Yahoo Finance)...")
    sheets["index_stoxx600"] = fetch_stoxx600_raw()

    print("\n[8/22] AI/ICT-related HS2022 export data (Comext DS-059341)...")
    sheets["hs_export"] = fetch_hs_export_data()

    print("\n[9/22] CPA 2.2 EU export data, intra-/extra-EU (Comext DS-059366)...")
    sheets["eur_export"] = fetch_eur_export_data()

    print("\n[10/22] World Uncertainty Index (WUI)...")
    sheets["wui"] = fetch_wui_global()

    print("\n[11/22] Geopolitical Risk Index (GPR)...")
    sheets["gpr"] = fetch_gpr_global()

    print("\n[12/22] Economic Policy Uncertainty Index (EPU)...")
    sheets["epu"] = fetch_epu_global()

    print("\n[13/22] Trade Policy Uncertainty Index (TPU)...")
    sheets["tpu"] = fetch_tpu_global()

    print("\n[14/22] Global Supply Chain Pressure Index (GSCPI)...")
    sheets["gscpi"] = fetch_gscpi_global()

    print("\n[15/22] Global commodity price index, incl. oil and gas (FRED)...")
    sheets["com"] = fetch_commodity_price_index()

    print("\n[16/22] Trade openness (World Bank)...")
    sheets["trade_openness"] = fetch_trade_openness()

    print("\n[17/22] Population growth (World Bank)...")
    sheets["population_growth"] = fetch_population_growth()

    print("\n[18/22] Labor productivity growth: real productivity per hour worked, YoY (Eurostat)...")
    sheets["productivity_growth"] = fetch_productivity_growth()

    print("\n[19/22] GDP per capita (Eurostat)...")
    sheets["gdp_per_capita"] = fetch_gdp_per_capita()

    print("\n[20/22] HICP index level, 2015=100 (Eurostat)...")
    sheets["infl"] = fetch_hicp_index()

    print("\n[21/22] EU State Aid Scoreboard support share...")
    sheets["support"] = fetch_government_support_share()

    print("\n[22/22] Extended government support (Eurostat D3PAY + D92PAY + D99PAY)...")
    sheets["support ext"] = fetch_government_support_ext()

    sheets = prepare_sheets_for_excel(sheets)
    annual_gdp_lookup = _annual_gdp_share_lookup(sheets["gdp"])

    print(f"\n{'=' * 70}")
    print(f"Writing {len(sheets)} sheets to {OUTPUT_FILE}...")
    print(f"{'=' * 70}")

    # ------------------------------------------------------------------
    # FORMULA PRESERVATION: ict_inv columns I (ict_share) and J
    # (ict_share_gdp), and hs_export columns L (share) and M (share_gdp)
    # are written as GENUINE, LIVE EXCEL FORMULAS
    # (visible/editable in Excel's formula bar), matching exactly what
    # the attached reference ai_data.xlsx has in those two columns --
    # not pre-computed static values, per the explicit request.
    #
    # xlsxwriter (not openpyxl) is used for the final write specifically
    # because it supports write_formula(row, col, formula, value=...):
    # a formula string PLUS a manually-supplied cached result in the
    # same call. This matters because openpyxl-written formulas have NO
    # cached value at all until the file is opened and saved by real
    # Excel (or LibreOffice, etc.) at least once -- confirmed by testing
    # that pandas.read_excel() sees NaN for an openpyxl-only formula
    # cell. Since the rest of this project's modeling scripts read
    # ai_data.xlsx via plain pandas.read_excel() and expect a NUMERIC
    # ict_share/share value, an openpyxl-only formula write would
    # silently break them until someone manually opens+resaves the
    # file. xlsxwriter's cached-value parameter avoids that entirely:
    # the formula is genuinely live in Excel, AND pandas immediately
    # sees the correct number, with no manual Excel round-trip needed.
    #
    # HISTORY NOTE on hs_export's formula (now resolved): an earlier
    # version of this script's reference file used
    # "=SUM(F{row}:J{row})/K{row}" -- summing ONLY the 5 newer
    # HS_8486xx columns (F:J), excluding the original 3 HS_8471xx
    # columns (C:E) -- while fetch_hs_export_data() itself always
    # computed "share" as the sum of ALL 8 HS columns. At the time,
    # the instruction was to match that narrower reference formula
    # exactly rather than "fix" what looked like an oversight. This
    # has since been explicitly superseded: the formula below now sums
    # all 8 columns (C:J), matching both the reference workbook's
    # current cell and fetch_hs_export_data()'s own calculation.
    # ------------------------------------------------------------------

    temporary_output = OUTPUT_FILE.with_name(f".{OUTPUT_FILE.stem}.tmp.xlsx")
    with pd.ExcelWriter(temporary_output, engine="xlsxwriter") as writer:
        for sheet_name, df in sheets.items():
            # Add the headers before to_excel so the new columns receive
            # the same Excel header formatting as the existing columns.
            if sheet_name == "ict_inv":
                df["ict_share_gdp"] = np.nan
            elif sheet_name == "hs_export":
                df["share_gdp"] = np.nan
            df.to_excel(writer, sheet_name=sheet_name, index=False)
            worksheet = writer.sheets[sheet_name]

            if sheet_name == "ict_inv":
                # columns: A=country B=year C=N1132G D=N1173G E=N112G_secJ
                #          F=N117G_secJ G=N1173G_secJ H=N11G I=ict_share
                col_f = list(df.columns).index("ict_share")
                # Every source column's letter is derived dynamically (not
                # hardcoded) from its actual position in df.columns, so the
                # formula stays correct even if the column order ever
                # changes -- matching the reference workbook's own
                # ict_inv!I2 cell exactly: "=(C2+D2+E2+F2-G2)/H2", i.e.
                # (N1132G + N1173G + N112G_secJ + N117G_secJ - N1173G_secJ)
                # / N11G.
                def _col_letter(name):
                    return chr(ord("A") + list(df.columns).index(name))
                l_n1132g = _col_letter("N1132G")
                l_n1173g = _col_letter("N1173G")
                l_n112g_j = _col_letter("N112G_secJ")
                l_n117g_j = _col_letter("N117G_secJ")
                l_n1173g_j = _col_letter("N1173G_secJ")
                l_n11g = _col_letter("N11G")
                for i, row in df.iterrows():
                    excel_row = i + 2  # 1-based, +1 for header row
                    formula = (f"=({l_n1132g}{excel_row}+{l_n1173g}{excel_row}"
                               f"+{l_n112g_j}{excel_row}+{l_n117g_j}{excel_row}"
                               f"-{l_n1173g_j}{excel_row})/{l_n11g}{excel_row}")
                    # Defensive fallback (fetch_ict_investment_share() already
                    # guarantees a non-NaN ict_share for every row it returns,
                    # so this branch shouldn't normally trigger -- kept as a
                    # safety net matching the hs_export fix below, since a
                    # NaN passed to write_formula(value=...) corrupts the
                    # cached result in a way that crashes pandas.read_excel()
                    # later (see the hs_export comment for the full story).
                    ict_share_val = row["ict_share"]
                    cached_ict_share = 0.0 if pd.isna(ict_share_val) else ict_share_val
                    worksheet.write_formula(i + 1, col_f, formula, value=cached_ict_share)
                _write_annual_gdp_share_formulas(
                    worksheet, df, sheet_name, annual_gdp_lookup)

            elif sheet_name == "hs_export":
                # columns: A=country B=year C..J=8 HS codes K=total_export L=share
                col_l = list(df.columns).index("share")
                for i, row in df.iterrows():
                    excel_row = i + 2
                    # Formula now sums ALL 8 HS columns (C:J), per explicit
                    # instruction, matching the reference workbook's own
                    # hs_export!L2 cell exactly: "=SUM(C2:J2)/K2". An
                    # EARLIER version of this script deliberately kept a
                    # narrower "=SUM(F{row}:J{row})/K{row})" (only the 5
                    # newer HS_8486xx columns, excluding the original 3
                    # HS_8471xx columns) because that mismatch was found in
                    # a then-current reference file and the instruction at
                    # the time was to match it exactly rather than "fix"
                    # what looked like an oversight -- this has now been
                    # superseded by an explicit request for the full-sum
                    # version, so that is what this script produces.
                    formula = f"=SUM(C{excel_row}:J{excel_row})/K{excel_row}"
                    # BUGFIX, unchanged from before: a plain Python "+"
                    # between the HS_84xxxx values propagates NaN if ANY
                    # single one is missing (e.g. a source country-year has
                    # no recorded value for one selected HS product) -- unlike
                    # Excel's own SUM() function (which treats a blank cell
                    # as 0), and unlike pandas' .sum() (skipna=True by
                    # default, used when "share" was first computed in
                    # fetch_hs_export_data()). That mismatch is exactly what
                    # produced a NaN cached_value here in an earlier version,
                    # which xlsxwriter's write_formula(value=...) then
                    # stored as literal text "nan" in the cell's cached-
                    # result XML -- invisible under a normal openpyxl read,
                    # but fatal for pandas.read_excel()'s default (read_only
                    # + data_only) reading path, which tries int("nan") and
                    # crashes. Fixed by skipping NaN terms explicitly
                    # (matching both Excel's own SUM() semantics and the
                    # original "share" column's pandas .sum()) -- now
                    # applied across ALL 8 HS columns, matching the widened
                    # formula above.
                    hs_cols_l = [c for c in df.columns if c.startswith("HS_")]
                    hs_sum = sum(0.0 if pd.isna(row[c]) else row[c] for c in hs_cols_l)
                    total_val = row["total_export"]
                    if pd.isna(total_val) or total_val == 0:
                        cached_value = 0.0
                    else:
                        cached_value = hs_sum / total_val
                    worksheet.write_formula(i + 1, col_l, formula, value=cached_value)
                _write_annual_gdp_share_formulas(
                    worksheet, df, sheet_name, annual_gdp_lookup)

            elif sheet_name == "eur_export":
                # columns: A=country B=year C..H=6 CPA intra/extra value
                # columns I=total_export_intra J=total_export_extra K=share.
                # Formula matches the reference workbook's own eur_export!K2
                # cell exactly: "=SUM(C2:H2)/(I2+J2)" -- sum of every CPA
                # value column (both intra- and extra-EU, across all CPA
                # groups present) divided by total intra-EU plus total
                # extra-EU exports. Column letters are derived dynamically
                # from df.columns rather than hardcoded, so this stays
                # correct if a CPA group is ever added, removed, or
                # reordered (e.g. the CPA_2899 -> CPA_289920/CPA_289951
                # split some earlier sessions of this project explored).
                col_k = list(df.columns).index("share")
                cpa_cols_l = [c for c in df.columns if c.startswith("CPA_")]

                def _col_letter_eur(name):
                    return chr(ord("A") + list(df.columns).index(name))
                l_first_cpa = _col_letter_eur(cpa_cols_l[0])
                l_last_cpa = _col_letter_eur(cpa_cols_l[-1])
                l_total_intra = _col_letter_eur("total_export_intra")
                l_total_extra = _col_letter_eur("total_export_extra")

                for i, row in df.iterrows():
                    excel_row = i + 2
                    formula = (f"=SUM({l_first_cpa}{excel_row}:{l_last_cpa}{excel_row})"
                               f"/({l_total_intra}{excel_row}+{l_total_extra}{excel_row})")
                    # Same NaN-safety reasoning as hs_export above: sum the
                    # CPA columns skipping any missing value (matching
                    # Excel's own SUM(), which treats a blank cell as 0),
                    # rather than a plain Python "+" that would propagate a
                    # single NaN into the whole cached result.
                    cpa_sum = sum(0.0 if pd.isna(row[c]) else row[c] for c in cpa_cols_l)
                    total_intra_val = row["total_export_intra"]
                    total_extra_val = row["total_export_extra"]
                    denom = (0.0 if pd.isna(total_intra_val) else total_intra_val) + \
                            (0.0 if pd.isna(total_extra_val) else total_extra_val)
                    cached_value = 0.0 if denom == 0 else cpa_sum / denom
                    worksheet.write_formula(i + 1, col_k, formula, value=cached_value)

            elif sheet_name == "support ext":
                # Add a normal Excel note (legacy comment), not a new data
                # row or a change to the A1 country header.
                worksheet.write_comment("A1", (
                    "Definition: Extended government support expenditure = "
                    "D3PAY (subsidies) + D92PAY (investment grants) + "
                    "D99PAY (other capital transfers). Annual general "
                    "government (ESA 2010 sector S13), at current prices, "
                    "in million euros. Where the capital-transfer detail "
                    "is missing, D9PAY (capital transfers, equal to D92PAY "
                    "+ D99PAY) is used instead, without double-counting.\n\n"
                    "Source: Eurostat, Government revenue, expenditure and "
                    "main aggregates (gov_10a_main), annual, MIO_EUR, S13.\n"
                    "https://ec.europa.eu/eurostat/databrowser/view/"
                    "gov_10a_main/default/table\n\n"
                    "GDP denominator: Eurostat nama_10_gdp, B1GQ, CP_MEUR. "
                    "Column E is expenditure divided by nominal GDP "
                    "(a fraction). This broad measure includes ordinary "
                    "subsidies and capital transfers; it is not restricted "
                    "to crisis-related measures."
                ), {"author": "Source and definition", "width": 450,
                    "height": 290})
                # Same layout as support: C=extended support (million EUR),
                # D=nominal GDP (million EUR), E=share. Keep the ratio live
                # in Excel and cache the numerical result for pandas readers.
                for i, row in df.iterrows():
                    if pd.isna(row["support_share"]):
                        continue  # preserve missing support/GDP as blank
                    excel_row = i + 2
                    worksheet.write_formula(
                        i + 1, 4, f"=C{excel_row}/D{excel_row}",
                        value=float(row["support_share"]))

            elif sheet_name == "ai_inv":
                # Find the GDP row using the FINAL, sorted DataFrame, so
                # the live C-cell reference matches the actual workbook.
                _write_ai_investment_formulas(worksheet, df, sheets["gdp"])

    # Keeping the existing workbook intact if collection/writing fails is
    # particularly useful because the expanded data retrieval may take time.
    os.replace(temporary_output, OUTPUT_FILE)
    print(f"\nDONE. Sheets written: {list(sheets.keys())}")
    for name, df in sheets.items():
        print(f"  {name}: {df.shape[0]} rows, columns={list(df.columns)}")
    print(f"\n{OUTPUT_FILE.name} is ready -- run one of the modeling scripts "
          "locally, which read this file as their single local data source. "
          "Review any coverage or staleness warnings above before modelling.")
