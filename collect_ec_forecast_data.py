"""
STANDALONE data collection: European Commission GDP growth FORECASTS
(from AMECO's archived Spring/Autumn vintages, 2011-2025, and Spring
2026) matched against realized GDP growth (Eurostat) for the same
20 project countries (AT, BE, CY, DE, EE, ES, FI, FR, GR, HR, IE, IT,
LT, LU, LV, MT, NL, PT, SI, SK).

FORECASTS: archive-specific real GDP levels (OVGD) are converted to
annual percentage growth, 100 * (GDP[t] / GDP[t-1] - 1). Earlier
vintages retain horizons 0 and 1. Spring 2026, from the official AMECO
archive dated 3 June 2026, adds horizon 0 for target year 2026 only.

REALIZATIONS: Eurostat quarterly real GDP volumes (namq_10_gdp,
B1GQ, CLV10_MEUR, SCA).
  - Through 2025, the existing annual construction is retained:
    100 * ln(sum of four quarters in year t / sum in year t-1).
  - For 2026 only, the requested provisional year-on-year growth is:
    100 * ((GDP_2026Q1 + GDP_2026Q2 + GDP_2026Q3) /
           (GDP_2025Q1 + GDP_2025Q2 + GDP_2025Q3) - 1).
    All three quarters must be available in both years for the same
    country. Q4 is deliberately excluded even if published later.
    This is Jan-Sep year-on-year growth, not full-year growth or
    an annualized quarterly growth estimate. It is matched to every
    existing forecast targeting 2026 as well as Spring 2026.

Vintage source:
https://economy-finance.ec.europa.eu/economic-research-and-databases/economic-databases/ameco-database/ameco-archive_en
The Spring 2026 ZIP and its semicolon-separated OVGD level rows have
been checked against the actual archived file. Earlier archive URLs
and parser (including nested ZIP handling) are retained.

OUTPUT: ec_forecast_vs_realized.xlsx, sheet "forecast_vs_realized".
Unchanged columns: country, vintage, vintage_round, vintage_year,
target_year, horizon, forecast_growth_annual_pct,
realized_growth_annual_pct. The final column retains its original name
for compatibility; its 2026 values are the provisional Q1-Q3 proxy.
"""

import sys
import subprocess
import io
import re
import zipfile
from pathlib import Path


def install_if_needed(package, import_name=None):
    import_name = import_name or package
    try:
        __import__(import_name)
    except ImportError:
        print(f"Installing {package} ...")
        subprocess.check_call([sys.executable, "-m", "pip", "install", package])


install_if_needed("requests")
install_if_needed("pandas")
install_if_needed("openpyxl")

import numpy as np
import pandas as pd
import requests

OUTPUT_FILE = Path(__file__).resolve().parent / "ec_forecast_vs_realized.xlsx"

COUNTRIES_ISO2 = [
    "AT", "BE", "CY", "DE", "EE", "ES", "FI", "FR", "GR", "HR",
    "IE", "IT", "LT", "LU", "LV", "MT", "NL", "PT", "SI", "SK",
]
# AMECO country codes (AMECO Online User Manual v1.03, p. 13).
ISO2_TO_AMECO = {
    "AT": "AUT", "BE": "BEL", "CY": "CYP", "DE": "DEU", "EE": "EST",
    "ES": "ESP", "FI": "FIN", "FR": "FRA", "GR": "GRC", "HR": "HRV",
    "IE": "IRL", "IT": "ITA", "LT": "LTU", "LU": "LUX", "LV": "LVA",
    "MT": "MLT", "NL": "NLD", "PT": "PRT", "SI": "SVN", "SK": "SVK",
}
AMECO_TO_ISO2 = {v: k for k, v in ISO2_TO_AMECO.items()}

# Eurostat uses EL (not GR) for Greece. Convert only at the API boundary
# so the output and merge keys consistently use this project's GR code.
ISO2_TO_EUROSTAT = {c: ("EL" if c == "GR" else c) for c in COUNTRIES_ISO2}
EUROSTAT_TO_ISO2 = {v: k for k, v in ISO2_TO_EUROSTAT.items()}

AMECO_GDP_VARIABLE = "OVGD"  # Gross domestic product at constant (reference-year) prices, level

# REAL, verified download URLs -- fetched directly from the EC's current
# AMECO Archive page (economy-finance.ec.europa.eu/.../ameco-archive_en)
# on the date this script was written. These are permanent per-document
# GUIDs, not a predictable/guessable pattern -- if the EC reorganizes
# the archive again, these will need re-fetching from that page.
AMECO_VINTAGE_URLS = {
    "Spring2011": "https://economy-finance.ec.europa.eu/document/download/e8b9a0ee-8f28-4c86-999d-c8dd1a166e60_en?filename=ameco_spring2011.zip",
    "Autumn2011": "https://economy-finance.ec.europa.eu/document/download/af1d61bb-6a83-4bc2-ad9a-b00b4f551b8e_en?filename=ameco_autumn2011.zip",
    "Spring2012": "https://economy-finance.ec.europa.eu/document/download/6b88702e-dbea-41da-af92-3beda9cc5e43_en?filename=ameco_spring2012.zip",
    "Autumn2012": "https://economy-finance.ec.europa.eu/document/download/6a98c5a3-5b99-4fd2-ac1b-d7255293a38a_en?filename=ameco_autumn2012.zip",
    "Spring2013": "https://economy-finance.ec.europa.eu/document/download/af0377ee-ab3e-4fdf-b147-b81183728402_en?filename=ameco_spring2013.zip",
    "Autumn2013": "https://economy-finance.ec.europa.eu/document/download/3b4daf03-9de1-41e6-b260-89a10de26f0a_en?filename=ameco_autumn2013.zip",
    "Spring2014": "https://economy-finance.ec.europa.eu/document/download/e5dfa67a-695a-4535-9615-e594cf88fd85_en?filename=ameco_spring2014.zip",
    "Autumn2014": "https://economy-finance.ec.europa.eu/document/download/e18a0d7f-bb2f-41fa-92ad-34b6d55dd80a_en?filename=ameco_autumn2014.zip",
    "Spring2015": "https://economy-finance.ec.europa.eu/document/download/af291ff7-1b5d-4343-805f-061c8362ae60_en?filename=ameco_spring2015.zip",
    "Autumn2015": "https://economy-finance.ec.europa.eu/document/download/8ff15496-dc11-45e8-8711-820eae40f27e_en?filename=ameco_autumn2015.zip",
    "Spring2016": "https://economy-finance.ec.europa.eu/document/download/ac6e8f81-3ae8-4cdf-9776-e1fd34449cb3_en?filename=ameco_spring2016.zip",
    "Autumn2016": "https://economy-finance.ec.europa.eu/document/download/2bad1334-5866-404f-9f60-ffe2f8ee951c_en?filename=ameco_autumn20161.zip",
    "Spring2017": "https://economy-finance.ec.europa.eu/document/download/ada26fc5-3ce0-412c-af3c-6937376ae6af_en?filename=ameco_spring20171.zip",
    "Autumn2017": "https://economy-finance.ec.europa.eu/document/download/b7b692aa-44e3-4a75-9501-7379dfaafa50_en?filename=ameco_autumn20171.zip",
    "Spring2018": "https://economy-finance.ec.europa.eu/document/download/66a10fb5-0c73-4fcf-831a-e58d25ca79bf_en?filename=ameco_spring20181.zip",
    "Autumn2018": "https://economy-finance.ec.europa.eu/document/download/5cfc8121-138b-4c42-9411-90df559b21db_en?filename=ameco_autumn20181.zip",
    "Spring2019": "https://economy-finance.ec.europa.eu/document/download/2dbfb168-f2f9-43b8-bfb7-c6efa0e4da88_en?filename=ameco_spring2019.zip",
    "Autumn2019": "https://economy-finance.ec.europa.eu/document/download/d7f7871e-fa02-46f2-b9b8-4fed822bd72d_en?filename=ameco_autumn2019.zip",
    "Spring2020": "https://economy-finance.ec.europa.eu/document/download/e6e8f547-0d9b-40f6-b9d8-98d11b502696_en?filename=ameco_spring2020.zip",
    "Autumn2020": "https://economy-finance.ec.europa.eu/document/download/e058b7c7-a9c6-4340-abe1-a6669c469592_en?filename=ameco_autumn2020.zip",
    "Spring2021": "https://economy-finance.ec.europa.eu/document/download/17372dca-211c-42b6-9a1d-89559b985d23_en?filename=ameco_spring2021.zip",
    "Autumn2021": "https://economy-finance.ec.europa.eu/document/download/a522fc1a-c386-4c3e-80dd-50de123fb773_en?filename=ameco_autumn2021.zip",
    "Spring2022": "https://economy-finance.ec.europa.eu/document/download/c5be576e-fbea-45f3-98a5-3cf59d16d70a_en?filename=ameco_spring2022.zip",
    "Autumn2022": "https://economy-finance.ec.europa.eu/document/download/b16e473a-04ef-4ec8-b2f8-1e0c30a39d3c_en?filename=ameco_autumn2022.zip",
    "Spring2023": "https://economy-finance.ec.europa.eu/document/download/adbcba6f-8169-4d6d-80e7-7a365ff6e87d_en?filename=ameco_spring2023.zip",
    "Autumn2023": "https://economy-finance.ec.europa.eu/document/download/6a48b097-bd09-496b-908f-404d0e85cff8_en?filename=AMECO_2023_Autumn_Revised.zip",
    "Spring2024": "https://economy-finance.ec.europa.eu/document/download/ad8d7bd0-c4d9-4860-b597-bb613408d6bd_en?filename=AMECO_2024_Spring_final.zip",
    "Autumn2024": "https://economy-finance.ec.europa.eu/document/download/9c2630c3-6c25-456d-b484-6b05c202e8ce_en?filename=ameco0.zip",
    "Spring2025": "https://economy-finance.ec.europa.eu/document/download/b4b375e7-80a6-4581-b8fd-9c207790cd01_en?filename=ameco0.zip",
    "Autumn2025": "https://economy-finance.ec.europa.eu/document/download/92bd1d5e-35e8-4a94-a8b1-8d919ced4cdb_en?filename=ameco-autumn2025.zip",
    # Official Spring 2026 archive (3 June 2026), not a mutable live database.
    "Spring2026": "https://economy-finance.ec.europa.eu/document/download/d3ed1fcf-b29e-4d89-ae92-c7956592d355_en?filename=ameco-spring-2026.zip",
}
PARTIAL_REALIZATION_YEAR = 2026
PARTIAL_REALIZATION_QUARTERS = (1, 2, 3)


def _download_and_extract_zip(url, max_attempts=4):
    """
    Downloads an AMECO vintage ZIP with retry-with-backoff (same pattern
    as this project's other network fetches, e.g.
    fetch_commodity_price_index() in collect_ai_data.py), and returns a
    zipfile.ZipFile object opened from the in-memory bytes (never
    written to disk).
    """
    r = None
    for attempt in range(1, max_attempts + 1):
        try:
            r = requests.get(url, timeout=120)
            r.raise_for_status()
            break
        except requests.exceptions.RequestException as e:
            if attempt == max_attempts:
                raise SystemExit(
                    f"\n_download_and_extract_zip({url}): network request "
                    f"failed after {max_attempts} attempts: "
                    f"{e.__class__.__name__}: {e}"
                )
            wait_s = 5 * (3 ** (attempt - 1))
            print(f"  [!] Attempt {attempt}/{max_attempts} failed "
                  f"({e.__class__.__name__}: {e}) -- retrying in {wait_s}s...")
            import time
            time.sleep(wait_s)

    try:
        return zipfile.ZipFile(io.BytesIO(r.content))
    except zipfile.BadZipFile as e:
        raise ValueError(
            f"_download_and_extract_zip({url}): downloaded content is not "
            f"a valid ZIP file ({e}) -- the URL may have changed; re-fetch "
            f"the current link from the AMECO Archive page."
        )


def _parse_ameco_gdp_level(zf, ameco_codes, variable_code=AMECO_GDP_VARIABLE):
    """
    Searches EVERY text file inside the given AMECO vintage ZIP for rows
    matching the requested country codes and variable code, and returns
    a long DataFrame (ameco_country, year, gdp_level).

    HONESTY NOTE: AMECO's documented text-file convention is semicolon-
    separated, with a series-code column formatted as
    "{COUNTRY}.{one or more numeric sub-codes}.{VARIABLE}" (e.g.
    "NLD.1.0.0.0.OVGD"), followed by one column per year. This function
    searches ALL text-like files in the archive (rather than assuming a
    specific chapter-file name/number) specifically because that exact
    naming was not independently confirmed -- if the real files use a
    different exact structure, the diagnostic prints below (file list,
    first lines of each candidate) will show what needs adjusting.

    NESTED-ZIP HANDLING (found from a real run's diagnostic output):
    three specific vintages -- Autumn 2020, Autumn 2021, Spring 2022 --
    package each chapter as its OWN nested .zip file (ameco0.zip,
    ameco1.zip, ... ameco18.zip) INSIDE the outer vintage zip, instead
    of plain .txt files directly at the top level like every other
    vintage. This also explains why those three vintages' outer zip is
    roughly DOUBLE the file size of their neighbours (extra zip-within-
    zip compression overhead) -- a red herring that earlier looked
    like it might be a different series-code format, but was actually
    one level of nesting the parser never looked inside. One level of
    .zip nesting is unwrapped below before the normal text-file search
    runs, covering both the plain (majority of vintages) and nested
    (these three vintages) packaging.
    """
    def _collect_text_candidates(zip_file, prefix=""):
        """Returns [(display_name, raw_bytes), ...] for every
        .txt/.csv/.dat file directly in zip_file, PLUS (one level
        only) every .txt/.csv/.dat file inside any .zip member of
        zip_file."""
        found = []
        for name in zip_file.namelist():
            display = f"{prefix}{name}"
            lower = name.lower()
            if lower.endswith((".txt", ".csv", ".dat")):
                try:
                    found.append((display, zip_file.read(name)))
                except Exception as e:
                    print(f"  [!] Could not read {display} from archive: {e}")
            elif lower.endswith(".zip"):
                try:
                    nested_bytes = zip_file.read(name)
                    nested_zf = zipfile.ZipFile(io.BytesIO(nested_bytes))
                except Exception as e:
                    print(f"  [!] Could not open nested zip {display}: {e}")
                    continue
                for inner_name in nested_zf.namelist():
                    if inner_name.lower().endswith((".txt", ".csv", ".dat")):
                        try:
                            found.append((f"{display}/{inner_name}",
                                          nested_zf.read(inner_name)))
                        except Exception as e:
                            print(f"  [!] Could not read {display}/{inner_name}: {e}")
        return found

    candidates = _collect_text_candidates(zf)
    if not candidates:
        print(f"  [!] No .txt/.csv/.dat files found (directly or inside nested .zip "
              f"members) in the archive. Actual top-level contents: {zf.namelist()}")
        return pd.DataFrame(columns=["ameco_country", "year", "gdp_level"])

    rows = []
    code_pattern = re.compile(
        r"^(" + "|".join(ameco_codes) + r")(\.\d+)+\." + variable_code + r"$"
    )

    for name, raw in candidates:
        text = None
        for encoding in ("utf-8", "latin-1", "cp1252"):
            try:
                text = raw.decode(encoding)
                break
            except UnicodeDecodeError:
                continue
        if text is None:
            print(f"  [!] Could not decode {name} with any tried encoding -- skipping.")
            continue

        lines = text.splitlines()
        if not lines:
            continue
        header = lines[0]
        delimiter = ";" if header.count(";") >= header.count(",") else ","
        header_cols = header.split(delimiter)

        year_col_idx = {}
        for i, col in enumerate(header_cols):
            col_clean = col.strip().strip('"')
            if re.fullmatch(r"(19|20)\d{2}", col_clean):
                year_col_idx[int(col_clean)] = i

        if not year_col_idx:
            continue  # this file has no year columns -- not a data chapter file

        matched_any = False
        sample_codes = []
        for line in lines[1:]:
            if not line.strip():
                continue
            fields = line.split(delimiter)
            if not fields:
                continue
            series_code = fields[0].strip().strip('"')
            if len(sample_codes) < 5:
                sample_codes.append(series_code)
            m = code_pattern.match(series_code)
            if not m:
                continue
            matched_any = True
            ameco_country = m.group(1)
            for year, idx in year_col_idx.items():
                if idx >= len(fields):
                    continue
                raw_val = fields[idx].strip().strip('"').replace(",", ".")
                if raw_val in ("", "-", "n/a", "N/A"):
                    continue
                try:
                    val = float(raw_val)
                except ValueError:
                    continue
                rows.append({"ameco_country": ameco_country, "year": year, "gdp_level": val})

        if matched_any:
            print(f"  [diagnostic] Found {variable_code} rows in '{name}'.")
        elif sample_codes:
            # This file DID look like a real data chapter (it has year
            # columns), but NOTHING matched our country+variable pattern
            # -- print actual series codes seen here so a genuinely
            # different naming convention (not just a different sub-code
            # count, which the relaxed pattern above already covers) is
            # immediately visible rather than silently producing zero
            # rows for the whole vintage.
            print(f"  [diagnostic] '{name}' has year columns but matched zero rows -- "
                  f"sample series codes actually present: {sample_codes}")

    if not rows:
        candidate_display_names = [n for n, _ in candidates]
        print(f"  [!] No rows matched variable '{variable_code}' for the requested "
              f"countries in any file. Files inspected: {candidate_display_names}")
        print(f"  [!] First 3 lines of first candidate file, for manual inspection:")
        if candidates:
            sample = candidates[0][1].decode("latin-1", errors="replace")
            for line in sample.splitlines()[:3]:
                print(f"      {line[:200]}")

    return pd.DataFrame(rows, columns=["ameco_country", "year", "gdp_level"]).drop_duplicates(subset=["ameco_country", "year"])


def fetch_ec_gdp_forecasts(countries=COUNTRIES_ISO2):
    """
    For every Spring/Autumn AMECO vintage in AMECO_VINTAGE_URLS,
    downloads the archive, extracts real GDP level (OVGD) for the requested
    project countries, and computes THAT VINTAGE's own implied annual
    growth forecast for its target year(s) -- current year (horizon=0)
    and next year (horizon=1) -- from the levels AS REPORTED in that
    specific vintage (not a later, revised figure).

    Returns a long DataFrame: country, vintage, vintage_round,
    vintage_year, target_year, horizon, forecast_growth_annual_pct.
    """
    ameco_codes = [ISO2_TO_AMECO[c] for c in countries]
    all_forecasts = []

    for vintage_name, url in AMECO_VINTAGE_URLS.items():
        m = re.match(r"(Spring|Autumn)(\d{4})", vintage_name)
        round_name, vintage_year = m.group(1), int(m.group(2))

        print(f"\n  Fetching {vintage_name}...")
        try:
            zf = _download_and_extract_zip(url)
        except SystemExit:
            if vintage_name == "Spring2026":
                raise RuntimeError(
                    "The required Spring 2026 AMECO archive could not be downloaded. "
                    "The existing workbook has not been overwritten.")
            print(f"  [!] Skipping {vintage_name} -- download failed after retries.")
            continue

        with zf:
            levels = _parse_ameco_gdp_level(zf, ameco_codes)
        if levels.empty:
            if vintage_name == "Spring2026":
                raise RuntimeError("No OVGD data extracted from the required Spring 2026 archive.")
            print(f"  [!] No GDP level data extracted for {vintage_name} -- skipping.")
            continue

        missing_codes = set(ameco_codes) - set(levels["ameco_country"])
        if missing_codes:
            print(f"  [!] Missing GDP level series in {vintage_name}: "
                  f"{', '.join(sorted(AMECO_TO_ISO2[c] for c in missing_codes))}")

        # A Spring vintage forecasts vintage_year (horizon 0) and
        # vintage_year+1 (horizon 1); Autumn additionally often covers
        # vintage_year+2, but this script only uses horizons 0 and 1 for
        # consistency across both rounds.
        # The requested extension ends at target year 2026. Do not add
        # Spring 2026's 2027 forecast without a 2027 realization.
        target_years = ([vintage_year] if vintage_year == PARTIAL_REALIZATION_YEAR
                        else [vintage_year, vintage_year + 1])
        for horizon, target_year in enumerate(target_years):
            prior_year = target_year - 1
            for ameco_c in ameco_codes:
                lvl_t = levels[(levels["ameco_country"] == ameco_c)
                               & (levels["year"] == target_year)]["gdp_level"]
                lvl_t1 = levels[(levels["ameco_country"] == ameco_c)
                                & (levels["year"] == prior_year)]["gdp_level"]
                if (lvl_t.empty or lvl_t1.empty
                        or not np.isfinite(lvl_t.iloc[0])
                        or not np.isfinite(lvl_t1.iloc[0])
                        or lvl_t.iloc[0] <= 0 or lvl_t1.iloc[0] <= 0):
                    continue
                growth_pct = 100 * (lvl_t.iloc[0] / lvl_t1.iloc[0] - 1)
                all_forecasts.append({
                    "country": AMECO_TO_ISO2[ameco_c],
                    "vintage": vintage_name,
                    "vintage_round": round_name,
                    "vintage_year": vintage_year,
                    "target_year": target_year,
                    "horizon": horizon,
                    "forecast_growth_annual_pct": growth_pct,
                })

    result = pd.DataFrame(all_forecasts)
    # Never silently produce a workbook without the newly requested vintage.
    spring2026 = (result[(result["vintage"] == "Spring2026")
                         & (result["target_year"] == PARTIAL_REALIZATION_YEAR)]
                  if not result.empty else result)
    missing_2026 = set(countries) - set(spring2026.get("country", []))
    if missing_2026:
        raise RuntimeError(
            "Missing Spring 2026 GDP growth forecasts for: "
            + ", ".join(sorted(missing_2026))
            + ". Check the archive/OVGD extraction; workbook not overwritten.")
    print(f"  [diagnostic] Spring 2026: {len(spring2026)} current-year forecasts.")
    print(f"\n  [diagnostic] EC GDP growth forecasts: {len(result)} "
          f"(country x vintage x horizon) rows across "
          f"{result['vintage'].nunique() if not result.empty else 0} vintages.")
    return result


def fetch_realized_annual_growth(countries=COUNTRIES_ISO2):
    """Fetch Eurostat GDP volumes and compute historical and 2026 growth.

    The same real-GDP level series as before is used. Historical years
    retain the full-year log growth formula; 2026 uses the simple
    Q1-Q3 year-on-year percentage change required by the user.
    """
    EUROSTAT_BASE = "https://ec.europa.eu/eurostat/api/dissemination/statistics/1.0/data"
    params = {
        "format": "JSON",
        "na_item": "B1GQ",
        "unit": "CLV10_MEUR",
        "s_adj": "SCA",
        "geo": [ISO2_TO_EUROSTAT[c] for c in countries],
        "sinceTimePeriod": "2010-Q1",
        "untilTimePeriod": f"{PARTIAL_REALIZATION_YEAR}-Q3",
    }
    r = requests.get(f"{EUROSTAT_BASE}/namq_10_gdp", params=params, timeout=60)
    r.raise_for_status()
    js = r.json()

    import itertools as _itertools
    dims = js["dimension"]
    dim_ids = js["id"]
    values = js.get("value", {})
    if isinstance(values, list):
        values = {str(i): v for i, v in enumerate(values) if v is not None}

    idx_lists = []
    for d in dim_ids:
        cat = dims[d]["category"]
        index = cat["index"]
        if isinstance(index, list):
            idx_lists.append(index)
        else:
            order = sorted(index.items(), key=lambda kv: kv[1])
            idx_lists.append([k for k, _ in order])

    rows = []
    for flat_i, combo in enumerate(_itertools.product(*idx_lists)):
        v = values.get(str(flat_i))
        if v is None:
            continue
        rows.append(dict(zip(dim_ids, combo), value=v))

    if not rows:
        raise RuntimeError("Eurostat returned no GDP volume observations.")
    df = pd.DataFrame(rows)
    df = df.rename(columns={"geo": "country", "time": "quarter"})
    df["country"] = df["country"].replace(EUROSTAT_TO_ISO2)
    return _calculate_realized_growth(df, countries)


def _calculate_realized_growth(quarterly_gdp, countries=COUNTRIES_ISO2):
    """Match the same quarters of consecutive years, never partial totals.

    The input is the decoded Eurostat GDP dataset with country, quarter,
    and value columns. The returned schema is unchanged.
    """
    df = quarterly_gdp[["country", "quarter", "value"]].copy()
    df = df[df["country"].isin(countries)]
    df["quarter"] = pd.PeriodIndex(df["quarter"], freq="Q")
    df["gdp_level"] = pd.to_numeric(df["value"], errors="coerce")
    df = df[df["quarter"].notna()
            & np.isfinite(df["gdp_level"]) & (df["gdp_level"] > 0)].copy()
    if df.duplicated(["country", "quarter"]).any():
        raise ValueError("Eurostat GDP contains duplicate country-quarter observations.")
    df["target_year"] = df["quarter"].dt.year
    df["quarter_number"] = df["quarter"].dt.quarter

    def complete_totals(quarters):
        """One total per country and year only when every required quarter exists."""
        subset = df[df["quarter_number"].isin(quarters)]
        totals = (subset.groupby(["country", "target_year"], as_index=False)
                  .agg(gdp_level=("gdp_level", "sum"),
                       n_quarters=("quarter_number", "nunique")))
        return totals.loc[totals["n_quarters"] == len(quarters),
                          ["country", "target_year", "gdp_level"]]

    # Keep the original 2011-2025 annual log-growth convention intact.
    # Join to exactly t-1 rather than shift blindly across possible gaps.
    annual = complete_totals((1, 2, 3, 4))
    annual = annual[annual["target_year"] < PARTIAL_REALIZATION_YEAR]
    prior = annual.rename(columns={"gdp_level": "gdp_prior"}).copy()
    prior["target_year"] += 1
    historical = annual.merge(prior, on=["country", "target_year"],
                              how="inner", validate="one_to_one")
    historical["realized_growth_annual_pct"] = (
        100 * np.log(historical["gdp_level"] / historical["gdp_prior"]))

    # 2026 proxy: Q1-Q3 total divided by 2025 Q1-Q3 total,
    # expressed as percentage growth (not a ratio or a log difference).
    partial = complete_totals(PARTIAL_REALIZATION_QUARTERS)
    current = partial.loc[partial["target_year"] == PARTIAL_REALIZATION_YEAR,
                          ["country", "target_year", "gdp_level"]]
    prior_partial = partial.loc[
        partial["target_year"] == PARTIAL_REALIZATION_YEAR - 1,
        ["country", "gdp_level"]].rename(columns={"gdp_level": "gdp_prior"})
    provisional = current.merge(prior_partial, on="country", how="inner",
                                validate="one_to_one")
    provisional["realized_growth_annual_pct"] = (
        100 * (provisional["gdp_level"] / provisional["gdp_prior"] - 1))

    columns = ["country", "target_year", "realized_growth_annual_pct"]
    result = pd.concat([historical[columns], provisional[columns]],
                       ignore_index=True).sort_values(["country", "target_year"])
    print(f"  [diagnostic] Historical full-year realized GDP growth: "
          f"{len(historical)} country-year rows.")
    print(f"  [diagnostic] 2026 Q1-Q3 year-on-year realized growth: "
          f"{len(provisional)}/{len(countries)} countries.")
    missing_2026 = set(countries) - set(provisional["country"])
    if missing_2026:
        print("  [!] Incomplete 2025/2026 Q1-Q3 GDP volumes (2026 realization "
              "will be blank): " + ", ".join(sorted(missing_2026)))
    return result.reset_index(drop=True)


def build_forecast_vs_realized(countries=COUNTRIES_ISO2):
    """Pair every forecast with the realization for its country/target year.

    All 2026 target-year forecasts, including Spring and Autumn 2025's
    horizon-1 forecasts, use the same provisional Jan-Sep growth value.
    Forecasts are full-year EC forecasts; 2026 realization is a proxy.
    """
    forecasts = fetch_ec_gdp_forecasts(countries)
    realized = fetch_realized_annual_growth(countries)
    if forecasts.empty:
        raise RuntimeError(
            "build_forecast_vs_realized: zero forecast rows were extracted -- "
            "see the [!] diagnostic messages above for why (likely the ZIP "
            "internal format did not match what this parser expected)."
        )

    if realized[realized["target_year"] == PARTIAL_REALIZATION_YEAR].empty:
        raise RuntimeError(
            "No 2026 Q1-Q3 realizations available from Eurostat. "
            "The existing workbook has not been overwritten.")
    merged = forecasts.merge(realized, on=["country", "target_year"], how="left",
                             validate="many_to_one")
    merged = merged.sort_values(["country", "vintage_year", "vintage_round", "horizon"])

    print(f"\n  [diagnostic] Combined forecast-vs-realized table: {len(merged)} rows.")
    return merged[["country", "vintage", "vintage_round", "vintage_year", "target_year",
                    "horizon", "forecast_growth_annual_pct", "realized_growth_annual_pct"]]


if __name__ == "__main__":
    print("=" * 70)
    print("Collecting EC Spring/Autumn GDP growth forecasts (AMECO archive,")
    print("2011-2025 + Spring 2026) vs. realized GDP growth (Eurostat)")
    print("2026 realization: Jan-Sep 2026 versus Jan-Sep 2025 (provisional)")
    print("=" * 70)

    print(f"Configured countries ({len(COUNTRIES_ISO2)}): {', '.join(COUNTRIES_ISO2)}")
    result = build_forecast_vs_realized()
    print(f"Countries in forecast output ({result['country'].nunique()}): "
          f"{', '.join(sorted(result['country'].unique()))}")
    missing_countries = set(COUNTRIES_ISO2) - set(result["country"])
    if missing_countries:
        print(f"[!] No forecast rows available for: {', '.join(sorted(missing_countries))}")
    result_out = result.copy()

    with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
        result_out.to_excel(writer, sheet_name="forecast_vs_realized", index=False)
        # Keep the workbook's columns and sheet name compatible with
        # existing regression scripts, but document the 2026 exception.
        from openpyxl.comments import Comment
        note = Comment(
            "Through 2025: 100 * ln(sum of Q1-Q4 GDP(t) / sum of Q1-Q4 GDP(t-1)). "
            "2026 only: 100 * (sum of Q1-Q3 GDP(2026) / sum of Q1-Q3 GDP(2025) - 1). "
            "2026 is a provisional Jan-Sep year-on-year proxy, not realized "
            "full-year growth; the EC forecast remains full-year. "
            "Source: Eurostat namq_10_gdp, B1GQ, CLV10_MEUR, SCA.",
            "Definition and source")
        note.width, note.height = 420, 160
        writer.sheets["forecast_vs_realized"]["H1"].comment = note

    print(f"\n{OUTPUT_FILE.name} written -- {len(result_out)} rows, "
          f"sheet 'forecast_vs_realized'.")
    print("Covers Spring/Autumn 2011-2025 and Spring 2026.")
    print("2026 realizations use Q1-Q3 only; see the note in cell H1.")
    print("Upload this file back to Claude, or open it directly.")
