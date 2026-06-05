# -*- coding: utf-8 -*-
"""
Tracking Difference Automation.

Experimental no-Sigma Tracking Difference Automation.

This copy is intentionally local to U:/Tracking Difference excel. It uses the
old production script as the workflow shell, but builds attribution data from
daily raw files plus approved Snowflake reference/index tables instead of
reading the old Sigma-created attribution views.

Designed for Task Scheduler invocation as part of the morning sprint workflow.
Runs in both Python 3.12+ (uv) and Python 3.8 (conda) environments.

@author: jwallick
"""
from __future__ import annotations

import argparse
import logging
import re
import shutil
import sys
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass, field
from datetime import date, datetime, timezone
from pathlib import Path
from typing import Dict, List, Optional

import pandas as pd
import snowflake.connector
import xlwings as xw
from cryptography.hazmat.backends import default_backend
from cryptography.hazmat.primitives import serialization
from pandas.tseries.holiday import USFederalHolidayCalendar
from pandas.tseries.offsets import CustomBusinessDay

# Add the folder containing utilsCREDs.py
sys.path.append(r"X:\PM & Operations\Projects\py\utils")
import utilsCREDs as cred  # noqa: E402

US_BD = CustomBusinessDay(calendar=USFederalHolidayCalendar())

# ===========================================================================
# SNOWFLAKE CONNECTION
# ===========================================================================
KEY_PATH = r"X:\PM & Operations\Private Key\OPS_TEAM_private_key.p8"
USER = "OPS_TEAM"
ACCOUNT = "uib64437.us-east-1"
WAREHOUSE = "COMPUTE_WH"
DATABASE = "PROD"
SCHEMA = "OPERATIONS"
ROLE = ""


def load_pk(path, passphrase=None):
    """Load PEM private key and return DER-encoded bytes for Snowflake auth."""
    with open(path, "rb") as f:
        key_data = f.read()
    pk = serialization.load_pem_private_key(
        key_data,
        password=passphrase,
        backend=default_backend(),
    )
    return pk.private_bytes(
        encoding=serialization.Encoding.DER,
        format=serialization.PrivateFormat.PKCS8,
        encryption_algorithm=serialization.NoEncryption(),
    )


def connect_snowflake(key_path):
    # type: (str) -> snowflake.connector.SnowflakeConnection
    """Establish Snowflake connection using private key auth (PEM -> DER)."""
    pkb = load_pk(key_path)
    return snowflake.connector.connect(
        user=USER,
        account=ACCOUNT,
        private_key=pkb,
        warehouse=WAREHOUSE,
        database=DATABASE,
        schema=SCHEMA,
        role=ROLE,
        ocsp_fail_open=True,
    )


def previous_business_day(d):
    # type: (date) -> date
    """Return the most recent US business day before *d*."""
    return (pd.Timestamp(d) - US_BD).date()


def _read_csv_with_retry(path, attempts=4, delay=1.0, **kwargs):
    """Read a CSV from a network path, retrying transient Egnyte/drive opens."""
    last_exc = None
    for attempt in range(attempts):
        try:
            return pd.read_csv(path, **kwargs)
        except Exception as exc:
            last_exc = exc
            if attempt == attempts - 1:
                break
            time.sleep(delay * (attempt + 1))
    raise last_exc


def _read_excel_with_retry(path, attempts=4, delay=1.0, **kwargs):
    """Read an Excel file from a network path, retrying transient opens."""
    last_exc = None
    for attempt in range(attempts):
        try:
            return pd.read_excel(path, **kwargs)
        except Exception as exc:
            last_exc = exc
            if attempt == attempts - 1:
                break
            time.sleep(delay * (attempt + 1))
    raise last_exc

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)-8s  %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
)
log = logging.getLogger(__name__)


# ===========================================================================
# CONSTANTS / CONFIG
# ===========================================================================
LOCAL_DIR = Path(__file__).parent
TEMPLATE = LOCAL_DIR / "Daily_Tracking_Difference_Master_Template.xlsx"
OUTPUT_DIR = Path(
    r"X:\PM & Operations\Portfolio Management\Portfolio Review"
    r"\Automated Reports\Automated TD MK"
)
ARCHIVE_DIR = LOCAL_DIR / "Archive"
CSV_PATH = LOCAL_DIR / "my_runs_no_sigma.csv"
INDEX_MAP_PATH = LOCAL_DIR / "tracking_difference_index_map.csv"
RAW_DATA_ROOT = Path(
    r"X:\PM & Operations\Portfolio Management\Daily Files\000 Raw Data"
    r"\Basket & Position Files"
)
ACCRUED_INCOME_ROOT = Path(
    r"X:\PM & Operations\Portfolio Management\Daily Files\Fund Accrued Income"
)
SEI_TRANSACTIONS_ROOT = Path(
    r"X:\PM & Operations\Portfolio Management\Daily Files\SEI Transactions"
)
NVDR_ROOT = Path(
    r"X:\PM & Operations\Portfolio Management\Daily Files\NVDR"
)
MAP_FUND_PATH = Path(
    r"X:\PM & Operations\Projects\py\data_fields\custom\mapFUND.csv"
)

TICKER_COL_IDX = 0
FLAG_COL_IDX = 14
COMMENT_HEADER = "Comment"
COMMENT_DATE_RE = re.compile(r"^\s*(\d{1,2})/(\d{1,2})\b")
COMMENT_EXPIRY_BD = 6
DATA_START_CELL = "A2"
MY_RUNS_COLUMNS = ["run_id", "fund", "asof_date", "index_date", "pro_forma_date", "source_report"]
ATTRIBUTION_SHEET_NAME = "Attribution"
ATTRIBUTION_START_CELL = "A1"
OFFICIAL_OUTPUT_DIR = Path(
    r"X:\PM & Operations\Portfolio Management\Daily Tracking Difference Report"
)
ATTRIBUTION_FACTOR_COLUMNS = [
    "DATE", "TICKER", "ASSETS", "NAV", "CASH_DRAG", "SECURITIES_LENDING",
    "RECLAIMS", "DIV_ADJ", "REALIZED_GAIN_LOSS", "TRANSACTION_COSTS",
    "PX_FV", "ACTIVE_WEIGHT", "WH_DISCREPANCY", "FEES", "FUTURES",
    "INDIA_TAX", "EXPLAINED_TD", "REALIZED_TD", "UNEXPLAINED_TD",
    "Explanation",
]
TRACKING_REPORT_COLUMNS = [
    "FUND", "ATTRIBUTE", "T_1", "T_2", "T_3", "T_4", "T_5", "ONE_WEEK",
]
INDEX_RETURN_SYMBOL_OVERRIDES = {}
# Active/no-benchmark funds are intentionally omitted from the report output.
EXCLUDED_REPORT_TICKERS = {
    "BCCC", "BITS", "COMD", "EDGQ", "EDGX", "IRVH", "TLTX",
}
STATIC_ATTRIBUTE_BY_TICKER = {
    "AGNG": "Thematic",
    "AIQ": "Thematic",
    "ALTY": "Income",
    "AQWA": "Thematic",
    "ARGT": "International",
    "ASEA": "International",
    "AUAU": "Commodities",
    "AUSF": "Income",
    "BKCH": "Thematic",
    "BOTZ": "Thematic",
    "BTRN": "Fixed Income",
    "BUG": "Thematic",
    "CATH": "Thematic",
    "CEFA": "Thematic",
    "CHIQ": "International",
    "CHPX": "Thematic",
    "CHRI": "Thematic",
    "CLIP": "Fixed Income",
    "CLOU": "Thematic",
    "COLO": "International",
    "COPX": "Commodities",
    "CTEC": "Thematic",
    "DAX": "International",
    "DIV": "Income",
    "DJIA": "Options",
    "DRIV": "Thematic",
    "DTCR": "Thematic",
    "DYLG": "Options",
    "EART": "Commodities",
    "EBIZ": "Thematic",
    "EFAS": "Income",
    "EGLE": "Thematic",
    "FINX": "Thematic",
    "FLAG": "Thematic",
    "FLOW": "Income",
    "GNOM": "Thematic",
    "GOEX": "Commodities",
    "GREK": "International",
    "GURU": "Thematic",
    "GXDW": "Thematic",
    "GXLC": "Thematic",
    "GXPC": "Fixed Income",
    "GXPD": "Fixed Income",
    "GXPE": "Fixed Income",
    "GXPS": "Fixed Income",
    "GXPT": "Fixed Income",
    "HCOLSEL CB": "International",
    "HEAL": "Thematic",
    "HERO": "Thematic",
    "HYDR": "Thematic",
    "IPAV": "Thematic",
    "KRMA": "Thematic",
    "KROP": "Thematic",
    "LIT": "Commodities",
    "LLDR": "Fixed Income",
    "LNGX": "Commodities",
    "MILN": "Thematic",
    "MLDR": "Fixed Income",
    "MLPA": "Income",
    "MLPD": "Options",
    "MLPX": "Income",
    "NORW": "International",
    "NYSX": "Thematic",
    "ONOF": "Fixed Income",
    "ORBX": "Thematic",
    "PAVE": "Thematic",
    "PFFD": "Income",
    "PFFV": "Income",
    "QCLR": "Options",
    "QDIV": "Income",
    "QRMI": "Options",
    "QTR": "Options",
    "QYLD": "Options",
    "QYLG": "Options",
    "RNRG": "Thematic",
    "RSSL": "Thematic",
    "RYLD": "Options",
    "RYLG": "Options",
    "SDEM": "Income",
    "SDIV": "Income",
    "SHLD": "Thematic",
    "SIL": "Commodities",
    "SLDR": "Fixed Income",
    "SNSR": "Thematic",
    "SOCL": "Thematic",
    "SPFF": "Income",
    "SRET": "Income",
    "TYLG": "Options",
    "URA": "Commodities",
    "VNAM": "International",
    "XCLR": "Options",
    "XRMI": "Options",
    "XTR": "Options",
    "XYLD": "Options",
    "XYLG": "Options",
    "ZAP": "Thematic",
    "ZCBA": "Fixed Income",
    "ZCBB": "Fixed Income",
    "ZCBC": "Fixed Income",
    "ZCBE": "Fixed Income",
    "ZCBF": "Fixed Income",
    "ZCBG": "Fixed Income",
}

SIGMA_REPORT_ATTRIBUTE_BY_TICKER = {
    "AGNG": "Thematic",
    "AIQ": "Thematic",
    "AQWA": "Thematic",
    "BKCH": "Thematic",
    "BOTZ": "Thematic",
    "BUG": "Thematic",
    "CATH": "Thematic",
    "CEFA": "Thematic",
    "CHPX": "Thematic",
    "CHRI": "Thematic",
    "CLOU": "Thematic",
    "CTEC": "Thematic",
    "DRIV": "Thematic",
    "DTCR": "Thematic",
    "EBIZ": "Thematic",
    "EGLE": "Thematic",
    "FINX": "Thematic",
    "FLAG": "Thematic",
    "GNOM": "Thematic",
    "GURU": "Thematic",
    "GXDW": "Thematic",
    "GXLC": "Thematic",
    "GXPC": "Thematic",
    "GXPD": "Thematic",
    "GXPE": "Thematic",
    "GXPS": "Thematic",
    "GXPT": "Thematic",
    "HEAL": "Thematic",
    "HERO": "Thematic",
    "HYDR": "Thematic",
    "IPAV": "Thematic",
    "KRMA": "Thematic",
    "KROP": "Thematic",
    "MILN": "Thematic",
    "PAVE": "Thematic",
    "RNRG": "Thematic",
    "RSSL": "Thematic",
    "SHLD": "Thematic",
    "SNSR": "Thematic",
    "SOCL": "Thematic",
    "ZAP": "Thematic",
    "BCCC": "Sandy",
    "BTRN": "Sandy",
    "CLIP": "Sandy",
    "LLDR": "Sandy",
    "MLDR": "Sandy",
    "ONOF": "Sandy",
    "SLDR": "Sandy",
    "EDGQ": "Options",
    "EDGX": "Options",
    "ARGT": "International",
    "ASEA": "International",
    "CHIQ": "International",
    "COLO": "International",
    "DAX": "International",
    "GREK": "International",
    "NORW": "International",
    "VNAM": "International",
    "ALTY": "Income",
    "AUSF": "Income",
    "DIV": "Income",
    "EFAS": "Income",
    "FLOW": "Income",
    "MLPA": "Income",
    "MLPX": "Income",
    "PFFD": "Income",
    "PFFV": "Income",
    "QDIV": "Income",
    "SDEM": "Income",
    "SDIV": "Income",
    "SPFF": "Income",
    "SRET": "Income",
    "AUAU": "Commodities",
    "COPX": "Commodities",
    "EART": "Commodities",
    "GOEX": "Commodities",
    "LIT": "Commodities",
    "LNGX": "Commodities",
    "SIL": "Commodities",
    "URA": "Commodities",
}


# ===========================================================================
# DATA MODELS
# ===========================================================================
@dataclass
class RunInfo:
    """Execution metadata written to the Run Info sheet."""
    run_date: date = date.today()
    total_funds: int = 0
    flagged_funds: List[str] = field(default_factory=list)
    rows_written: int = 0
    errors: List[str] = field(default_factory=list)
    elapsed_sec: float = 0.0
    template_path: str = ""
    output_path: str = ""
    archive_path: Optional[str] = None
    csv_path: str = ""


# ===========================================================================
# SNOWFLAKE DATA FETCHER
# ===========================================================================
def _business_dates_ending(asof_date, periods=5):
    # type: (date, int) -> List[date]
    """Return *periods* US business dates ending with *asof_date*."""
    dates = [asof_date]
    while len(dates) < periods:
        dates.append(previous_business_day(dates[-1]))
    return dates


def _return_calendar_dates(start_date, end_date):
    # type: (date, date) -> List[pd.Timestamp]
    """Return ascending dates needed to compute US-business-day returns."""
    start_ts = pd.Timestamp(start_date).normalize()
    end_ts = pd.Timestamp(end_date).normalize()
    current = end_ts.date()
    needed = set()
    while pd.Timestamp(current).normalize() >= start_ts:
        needed.add(pd.Timestamp(current).normalize())
        current = previous_business_day(current)
    needed.add(pd.Timestamp(previous_business_day(start_ts.date())).normalize())
    return sorted(needed)


def _find_blackbar_file(asof_date, run_date=None):
    # type: (date, Optional[date]) -> Path
    """Locate the SEI blackbar CSV. SEI folders contain previous-BD files."""
    ymd = asof_date.strftime("%Y%m%d")
    filename = "{}_ETF_blackbar.csv".format(ymd)

    if run_date is None:
        run_date = (pd.Timestamp(asof_date) + US_BD).date()

    candidates = [
        RAW_DATA_ROOT / "SEI {}".format(run_date.strftime("%Y-%m-%d")) / filename,
        RAW_DATA_ROOT / "SEI {}".format(asof_date.strftime("%Y-%m-%d")) / filename,
    ]
    for path in candidates:
        if path.exists():
            return path
    raise FileNotFoundError("Could not find {}".format(filename))


def _read_blackbar(asof_date):
    # type: (date) -> pd.DataFrame
    """Read the SEI blackbar CSV for a single as-of date."""
    path = _find_blackbar_file(asof_date)
    df = _read_csv_with_retry(path)
    df["__ASOF_DATE"] = pd.Timestamp(asof_date).normalize()
    return df


def _date_token(d):
    # type: (date) -> str
    """Return MMDDYYYY for SEI filenames."""
    return d.strftime("%m%d%Y")


def _safe_numeric(series):
    # type: (pd.Series) -> pd.Series
    """Convert an amount-like series to float, treating blanks as zero."""
    return pd.to_numeric(series, errors="coerce").fillna(0.0)


def _safe_bps(amount, assets):
    # type: (pd.Series, pd.Series) -> pd.Series
    """Convert dollar amount to bps of assets."""
    denom = pd.to_numeric(assets, errors="coerce")
    numer = pd.to_numeric(amount, errors="coerce").fillna(0.0)
    out = numer / denom.replace({0: pd.NA}) * 10000.0
    return out.fillna(0.0)


def _format_explanation_bps(value):
    # type: (object) -> str
    """Format bps like Excel CONCAT(ROUND(value, 2))."""
    try:
        val = float(value)
    except (TypeError, ValueError):
        val = 0.0
    if abs(val) < 0.005:
        val = 0.0
    text = "{:.2f}".format(round(val, 2)).rstrip("0").rstrip(".")
    return "0" if text == "-0" else text


def _build_explanation(row):
    # type: (pd.Series) -> str
    """Build the Attribution tab explanation text used by the Sigma report."""
    parts = [
        ("CASH_DRAG", "Cash Drag"),
        ("SECURITIES_LENDING", "Securities Lending"),
        ("RECLAIMS", "Reclaims"),
        ("TRANSACTION_COSTS", "Transaction Costs"),
        ("PX_FV", "Fair Value Pricing"),
        ("ACTIVE_WEIGHT", "Active Weight Disc"),
        ("WH_DISCREPANCY", "Tax Withholding Discrepancy"),
        ("INDIA_TAX", "India Cap Gains Tax"),
    ]
    return "".join(
        "{} bps due to {}, ".format(_format_explanation_bps(row.get(col, 0.0)), label)
        for col, label in parts
    )


def _clean_key(series):
    # type: (pd.Series) -> pd.Series
    """Normalize security identifier keys for joins."""
    return (
        series.fillna("")
        .astype(str)
        .str.strip()
        .str.upper()
        .replace({"NAN": "", "NONE": "", "NULL": ""})
    )


def _ticker_from_sei_file(path, marker):
    # type: (Path, str) -> str
    """Extract the leading fund ticker from a per-fund SEI filename."""
    name = Path(path).name
    if marker in name:
        name = name.split(marker, 1)[0]
    return name.strip().upper()


def _load_fund_mapping():
    # type: () -> pd.DataFrame
    """Load the shared fund mapping used to translate SEI ids/names."""
    df = pd.read_csv(MAP_FUND_PATH, encoding="latin1")
    df = df[df["FUND"].notna()].copy()
    df["FUND"] = df["FUND"].astype(str).str.strip().str.upper()
    return df


def _map_holdings_fund_ticker(df, fund_mapping):
    # type: (pd.DataFrame, pd.DataFrame) -> pd.Series
    """Map tradedate holdings portfolio id/name to fund ticker."""
    valid = fund_mapping[fund_mapping["FUND_NUMBER"].notna()].copy()
    id_to_ticker = dict(zip(
        valid["FUND_NUMBER"].astype(float).astype(int),
        valid["FUND"],
    ))
    mapped = pd.to_numeric(df.get("portfolio_id"), errors="coerce").map(id_to_ticker)

    name_to_ticker = {}
    for col in ["FUND_NAME_HOLDINGS", "FUND_NAME", "FUND_NAME_TAXLOTS"]:
        if col in fund_mapping.columns:
            names = fund_mapping[fund_mapping[col].notna()].copy()
            name_to_ticker.update(dict(zip(
                names[col].astype(str).str.strip().str.upper(),
                names["FUND"],
            )))
    if "sei_fund_nm" in df.columns:
        missing = mapped.isna()
        mapped.loc[missing] = (
            df.loc[missing, "sei_fund_nm"]
            .astype(str)
            .str.strip()
            .str.upper()
            .map(name_to_ticker)
        )
    return mapped


def _find_holdings_file(asof_date):
    # type: (date) -> Path
    """Locate tradedate holdings for a data date in the next SEI folder."""
    folder_date = (pd.Timestamp(asof_date) + US_BD).date()
    filename = "SEI_GLX_Tradedate_Holdings_{}.csv".format(asof_date.strftime("%Y%m%d"))
    candidates = [
        RAW_DATA_ROOT / "SEI {}".format(folder_date.strftime("%Y-%m-%d")) / filename,
        RAW_DATA_ROOT / "SEI {}".format(asof_date.strftime("%Y-%m-%d")) / filename,
    ]
    for path in candidates:
        if path.exists():
            return path
    raise FileNotFoundError("Could not find {}".format(filename))


def _find_positions_file(asof_date):
    # type: (date) -> Path
    """Locate GlobalX positions for a data date in the next SEI folder."""
    folder_date = (pd.Timestamp(asof_date) + US_BD).date()
    filename = "GlobalX_Positions_{}.xlsx".format(_date_token(asof_date))
    candidates = [
        RAW_DATA_ROOT / "SEI {}".format(folder_date.strftime("%Y-%m-%d")) / filename,
        RAW_DATA_ROOT / "SEI {}".format(asof_date.strftime("%Y-%m-%d")) / filename,
    ]
    for path in candidates:
        if path.exists():
            return path
    raise FileNotFoundError("Could not find {}".format(filename))


def _map_positions_fund_ticker(df, fund_mapping):
    # type: (pd.DataFrame, pd.DataFrame) -> pd.Series
    """Map positions account number/name to fund ticker."""
    valid = fund_mapping[fund_mapping["FUND_NUMBER"].notna()].copy()
    id_to_ticker = dict(zip(
        valid["FUND_NUMBER"].astype(float).astype(int),
        valid["FUND"],
    ))
    account_num = pd.to_numeric(df.get("Account Number"), errors="coerce")
    mapped = account_num.map(id_to_ticker)

    missing = mapped.isna() & account_num.notna()
    if missing.any():
        acct_prefix = account_num.loc[missing].astype(int).astype(str).str[:4].astype(int)
        mapped.loc[missing] = acct_prefix.map(id_to_ticker)

    name_to_ticker = {}
    for col in ["FUND_NAME_HOLDINGS", "FUND_NAME", "FUND_NAME_TAXLOTS"]:
        if col in fund_mapping.columns:
            names = fund_mapping[fund_mapping[col].notna()].copy()
            name_to_ticker.update(dict(zip(
                names[col].astype(str).str.strip().str.upper(),
                names["FUND"],
            )))
    if "Account Name" in df.columns:
        missing = mapped.isna()
        mapped.loc[missing] = (
            df.loc[missing, "Account Name"]
            .astype(str)
            .str.strip()
            .str.upper()
            .map(name_to_ticker)
        )
    return mapped


def _load_positions(dates):
    # type: (List[date]) -> pd.DataFrame
    """Load GlobalX position files for requested dates."""
    frames = []
    usecols = [
        "Account Number", "Account Name", "Position Date", "Asset Group",
        "ISIN", "SEDOL", "CUSIP (Pricing Number)", "TICKER",
        "Trading Currency", "Security Description (Short)", "Shares/Par",
        "Market Value (Base)", "Market Value (Local)",
        "Percent of Net Assets",
    ]
    for d in dates:
        try:
            path = _find_positions_file(d)
        except FileNotFoundError as exc:
            log.warning("%s", exc)
            continue
        try:
            part = _read_excel_with_retry(path, engine="openpyxl", usecols=lambda c: c in usecols)
        except Exception as exc:
            log.warning("Failed to read positions file %s: %s", path.name, exc)
            continue
        if part.empty:
            continue
        part["DATE"] = pd.Timestamp(d).normalize()
        frames.append(part)
    if not frames:
        return pd.DataFrame()

    out = pd.concat(frames, ignore_index=True)
    fund_mapping = _load_fund_mapping()
    out["TICKER_FUND"] = _map_positions_fund_ticker(out, fund_mapping)
    out = out[out["TICKER_FUND"].notna()].copy()
    out["TICKER"] = out["TICKER_FUND"].astype(str).str.strip().str.upper()
    return out


def _load_holdings(dates):
    # type: (List[date]) -> pd.DataFrame
    """Load tradedate holdings for the requested data dates."""
    frames = []
    usecols = [
        "portfolio_id", "sei_fund_nm", "date", "security_type",
        "security_number", "security_sedol", "security_isin",
        "security_ticker", "market_value", "percent_of_net_assets",
        "price_per_unit_USD", "exposure_percent",
    ]
    for d in dates:
        try:
            path = _find_holdings_file(d)
        except FileNotFoundError as exc:
            log.warning("%s", exc)
            continue
        try:
            part = _read_csv_with_retry(path, usecols=lambda c: c in usecols)
        except Exception as exc:
            log.warning("Failed to read holdings file %s: %s", path.name, exc)
            continue
        if part.empty:
            continue
        part["DATE"] = pd.Timestamp(d).normalize()
        frames.append(part)
    if not frames:
        return pd.DataFrame()

    out = pd.concat(frames, ignore_index=True)
    fund_mapping = _load_fund_mapping()
    out["TICKER"] = _map_holdings_fund_ticker(out, fund_mapping)
    out = out[out["TICKER"].notna()].copy()
    out["TICKER"] = out["TICKER"].astype(str).str.strip().str.upper()
    return out


def _load_accrued_income_amounts(dates):
    # type: (List[date]) -> pd.DataFrame
    """Load accrued-income raw files and return fund/date bucket dollars.

    The Sigma fields used by the workbook were already categorized. These
    raw files have the source rows, so this function recreates the buckets
    from the visible SEI descriptions and amount columns.
    """
    keep_tickers = set(_load_attribute_map())
    frames = []
    usecols = [
        "FUND",
        "Security Description (Short)",
        "Asset Group",
        "Accrued Income Basis",
        "Earned Income (Base)",
        "Withholding (Base)",
        "Reclaim Amount (Base)",
        "Ex-Date",
        "Position Date",
    ]

    tasks = []
    for d in dates:
        folder = ACCRUED_INCOME_ROOT / d.strftime("%Y-%m-%d")
        if not folder.exists():
            log.warning("Accrued income folder not found: %s", folder)
            continue
        pattern = "*_SEI_GlobalX_Accrued_Income_{}.xlsx".format(_date_token(d))
        for path in folder.glob(pattern):
            ticker = _ticker_from_sei_file(path, "_SEI_GlobalX_Accrued_Income_")
            if ticker not in keep_tickers:
                continue
            tasks.append((path, ticker, d))

    def _read_one(task):
        path, ticker, d = task
        try:
            part = _read_excel_with_retry(
                path, attempts=2, engine="openpyxl", usecols=lambda c: c in usecols
            )
        except Exception as exc:
            log.warning("Failed to read accrued income file %s: %s", path.name, exc)
            return None
        if part.empty:
            return None
        part["TICKER"] = ticker
        part["DATE"] = pd.Timestamp(d).normalize()
        return part

    if tasks:
        workers = min(4, max(1, len(tasks)))
        with ThreadPoolExecutor(max_workers=workers) as executor:
            future_map = {executor.submit(_read_one, task): task for task in tasks}
            for future in as_completed(future_map):
                part = future.result()
                if part is not None:
                    frames.append(part)

    if not frames:
        return pd.DataFrame(columns=[
            "TICKER", "DATE", "SL_AMOUNT", "FEE_AMOUNT", "WH_AMOUNT",
            "RECLAIM_AMOUNT_REAL", "DIV_ADJ_AMOUNT",
        ])

    df = pd.concat(frames, ignore_index=True)
    desc = df.get("Security Description (Short)", "").fillna("").astype(str).str.upper()
    asset_group = df.get("Asset Group", "").fillna("").astype(str).str.upper()
    accrued_basis = _safe_numeric(df.get("Accrued Income Basis", 0.0))
    earned_base = _safe_numeric(df.get("Earned Income (Base)", 0.0))
    withholding_base = _safe_numeric(df.get("Withholding (Base)", 0.0))
    reclaim_base = _safe_numeric(df.get("Reclaim Amount (Base)", 0.0))

    seclend_mask = desc.str.contains("SECURITY LENDING", na=False)
    fee_mask = (
        asset_group.isin(["FE", "ME"])
        | desc.str.contains("FEE|EXPENSE|WAIVER", regex=True, na=False)
    )
    ex_date = pd.to_datetime(df.get("Ex-Date"), errors="coerce").dt.normalize()
    position_date = pd.to_datetime(df.get("Position Date"), errors="coerce").dt.normalize()
    div_adj_mask = ex_date.notna() & position_date.notna() & ex_date.ne(position_date)

    df["SL_AMOUNT"] = earned_base.where(seclend_mask, 0.0)
    df["FEE_AMOUNT"] = earned_base.where(fee_mask, 0.0)
    df["WH_AMOUNT"] = withholding_base
    df["RECLAIM_AMOUNT_REAL"] = reclaim_base
    df["DIV_ADJ_AMOUNT"] = earned_base.where(div_adj_mask, 0.0)

    # Sigma's WH discrepancy lookup keys off Ex-Date, while the other accrued
    # income buckets key off Position Date. Keep those date grains separate
    # before merging them back into the shared attribution factor table.
    df["POSITION_DATE_KEY"] = position_date.fillna(df["DATE"])
    df["EX_DATE_KEY"] = ex_date

    position_grouped = df.groupby(["TICKER", "POSITION_DATE_KEY"], as_index=False)[[
        "SL_AMOUNT", "FEE_AMOUNT", "RECLAIM_AMOUNT_REAL", "DIV_ADJ_AMOUNT",
    ]].sum()
    position_grouped = position_grouped.rename(columns={"POSITION_DATE_KEY": "DATE"})

    wh_grouped = (
        df[df["EX_DATE_KEY"].notna()]
        .groupby(["TICKER", "EX_DATE_KEY"], as_index=False)[["WH_AMOUNT"]]
        .sum()
        .rename(columns={"EX_DATE_KEY": "DATE"})
    )

    grouped = position_grouped.merge(wh_grouped, on=["TICKER", "DATE"], how="outer")
    for col in [
        "SL_AMOUNT", "FEE_AMOUNT", "WH_AMOUNT",
        "RECLAIM_AMOUNT_REAL", "DIV_ADJ_AMOUNT",
    ]:
        if col not in grouped.columns:
            grouped[col] = 0.0
        grouped[col] = pd.to_numeric(grouped[col], errors="coerce").fillna(0.0)
    return grouped


def _load_mlpa_tax_amounts(dates):
    # type: (List[date]) -> pd.DataFrame
    """Return MLPA deferred-tax liability amounts by date for NAV adjustment."""
    rows = []
    usecols = [
        "Security Description (Short)",
        "Accrued Income Basis",
    ]
    for d in dates:
        folder = ACCRUED_INCOME_ROOT / d.strftime("%Y-%m-%d")
        path = folder / "MLPA_SEI_GlobalX_Accrued_Income_{}.xlsx".format(_date_token(d))
        if not path.exists():
            continue
        try:
            part = _read_excel_with_retry(
                path, attempts=2, engine="openpyxl", usecols=lambda c: c in usecols
            )
        except Exception as exc:
            log.warning("Failed to read MLPA tax file %s: %s", path.name, exc)
            continue
        desc = part.get("Security Description (Short)", "").fillna("").astype(str).str.upper()
        tax_rows = part[desc.str.contains("DEFERRED TAX", na=False)].copy()
        amount = pd.to_numeric(
            tax_rows.get("Accrued Income Basis", 0.0), errors="coerce"
        ).fillna(0.0).sum()
        rows.append({
            "TICKER": "MLPA",
            "DATE": pd.Timestamp(d).normalize(),
            "MLPA_TAX_AMOUNT": amount,
        })
    if not rows:
        return pd.DataFrame(columns=["TICKER", "DATE", "MLPA_TAX_AMOUNT"])
    return pd.DataFrame(rows)


def _load_transaction_amounts(dates):
    # type: (List[date]) -> pd.DataFrame
    """Load consolidated SEI transaction CSVs and return bucket dollars."""
    frames = []
    for d in dates:
        path = SEI_TRANSACTIONS_ROOT / "SEI_GLX_Transactions_{}.csv".format(_date_token(d))
        if not path.exists():
            log.warning("SEI transaction file not found: %s", path.name)
            continue
        try:
            part = _read_csv_with_retry(path)
        except Exception as exc:
            log.warning("Failed to read transaction file %s: %s", path.name, exc)
            continue
        if part.empty:
            continue
        part["DATE"] = pd.Timestamp(d).normalize()
        frames.append(part)

    if not frames:
        return pd.DataFrame(columns=[
            "TICKER", "DATE", "RECLAIM_AMOUNT", "ROC_ADJ_AMOUNT",
            "DIV_ADJ_AMOUNT_TXN", "REALIZED_AMOUNT", "TRADE_AMOUNT",
            "FUTURES_AMOUNT", "INR_TAX_AMOUNT",
        ])

    df = pd.concat(frames, ignore_index=True)
    df["TICKER"] = df["Fund Ticker"].astype(str).str.strip().str.upper()
    code = df["Tran Code"].fillna("").astype(str).str.strip().str.upper()
    desc = df["Transaction Code Description"].fillna("").astype(str).str.upper()
    issue_ccy = df.get("Issue Currency", "").fillna("").astype(str).str.upper()
    trading_ccy = df.get("Trading Currency", "").fillna("").astype(str).str.upper()

    principal = _safe_numeric(df.get("Principal (Base)", 0.0))
    income = _safe_numeric(df.get("Income (Base)", 0.0))
    trade_expense = _safe_numeric(df.get("Trade Expense (Base)", 0.0))
    commission = _safe_numeric(df.get("Commission (Base)", 0.0))

    reclaim_mask = code.isin(["RECL", "RECL-", "RRECL"]) | desc.str.contains("RECLAIM", na=False)
    roc_mask = code.eq("ROCA") | desc.str.contains("RETURN ON CAPITAL", na=False)
    div_adj_mask = code.ne("DIVD") & desc.str.contains("DIVIDEND ADJUSTMENT", na=False)
    realized_mask = code.eq("RGAIN") | desc.str.contains("REALIZED GAIN", na=False)
    futures_mask = code.str.startswith("MTM")
    india_tax_mask = code.str.startswith("WEXP") & (
        issue_ccy.eq("INR") | trading_ccy.eq("INR")
    )

    df["RECLAIM_AMOUNT"] = income.where(reclaim_mask, 0.0)
    df["ROC_ADJ_AMOUNT"] = principal.where(roc_mask, 0.0)
    df["DIV_ADJ_AMOUNT_TXN"] = income.where(div_adj_mask, 0.0)
    df["REALIZED_AMOUNT"] = principal.where(realized_mask, 0.0)
    df["TRADE_AMOUNT"] = trade_expense + commission
    df["FUTURES_AMOUNT"] = principal.where(futures_mask, 0.0)
    df["INR_TAX_AMOUNT"] = income.where(india_tax_mask, 0.0)

    grouped = df.groupby(["TICKER", "DATE"], as_index=False)[[
        "RECLAIM_AMOUNT", "ROC_ADJ_AMOUNT", "DIV_ADJ_AMOUNT_TXN",
        "REALIZED_AMOUNT", "TRADE_AMOUNT", "FUTURES_AMOUNT",
        "INR_TAX_AMOUNT",
    ]].sum()
    return grouped


def _load_futures_impacts(dates, index_returns_by_fund):
    # type: (List[date], pd.DataFrame) -> pd.DataFrame
    """Compute futures impact from tradedate holdings.

    FUTURES_IMPACT = (1D futures return - fund index return) * PNA.
    Returned FUTURES is already expressed in bps for the attribution sheet.
    """
    if not dates:
        return pd.DataFrame(columns=["TICKER", "DATE", "FUTURES"])

    extended_dates = sorted(
        set(dates + [previous_business_day(min(dates))])
    )
    holdings = _load_holdings(extended_dates)
    if holdings.empty:
        return pd.DataFrame(columns=["TICKER", "DATE", "FUTURES"])

    futures = holdings[
        holdings["security_type"].fillna("").astype(str).eq("Future (New)")
    ].copy()
    if futures.empty:
        return pd.DataFrame(columns=["TICKER", "DATE", "FUTURES"])

    futures["PRICE_PER_UNIT_USD"] = _safe_numeric(futures["price_per_unit_USD"])
    futures["PNA"] = _safe_numeric(futures["percent_of_net_assets"]) / 100.0
    futures["SECURITY_NUMBER_KEY"] = (
        futures["security_number"].fillna("").astype(str).str.strip().str.upper()
    )
    futures = futures.sort_values(["TICKER", "SECURITY_NUMBER_KEY", "DATE"])
    futures["PREV_PRICE_PER_UNIT_USD"] = futures.groupby(
        ["TICKER", "SECURITY_NUMBER_KEY"]
    )["PRICE_PER_UNIT_USD"].shift(1)
    futures["1D_FUTURES_RETURN"] = (
        futures["PRICE_PER_UNIT_USD"]
        / futures["PREV_PRICE_PER_UNIT_USD"].replace({0: pd.NA})
        - 1.0
    ).fillna(0.0)

    idx = index_returns_by_fund[["TICKER", "DATE", "INDEX_RETURN"]].copy()
    idx["DATE"] = pd.to_datetime(idx["DATE"]).dt.normalize()
    futures = futures.merge(idx, on=["TICKER", "DATE"], how="left")
    futures["INDEX_RETURN"] = pd.to_numeric(
        futures["INDEX_RETURN"], errors="coerce"
    ).fillna(0.0)
    futures["FUTURES_IMPACT"] = (
        futures["1D_FUTURES_RETURN"] - futures["INDEX_RETURN"]
    ) * futures["PNA"]

    requested_dates = {
        pd.Timestamp(d).normalize()
        for d in dates
    }
    futures = futures[futures["DATE"].isin(requested_dates)].copy()
    grouped = futures.groupby(["TICKER", "DATE"], as_index=False)["FUTURES_IMPACT"].sum()
    grouped["FUTURES"] = grouped["FUTURES_IMPACT"] * 10000.0
    return grouped[["TICKER", "DATE", "FUTURES"]]


def _load_nvdr_map(dates):
    # type: (List[date]) -> pd.DataFrame
    """Load NVDR security sedol -> underlying sedol mapping by data date."""
    frames = []
    for d in dates:
        file_dates = [d, (pd.Timestamp(d) + US_BD).date()]
        for file_date in file_dates:
            path = NVDR_ROOT / "{}_NVDR_lines.csv".format(file_date.strftime("%Y-%m-%d"))
            if not path.exists():
                continue
            try:
                part = _read_csv_with_retry(path)
            except Exception as exc:
                log.warning("Failed to read NVDR file %s: %s", path.name, exc)
                continue
            if part.empty:
                continue
            part["DATE"] = pd.to_datetime(part["date"], errors="coerce").dt.normalize()
            frames.append(part)
            break
    if not frames:
        return pd.DataFrame(columns=["DATE", "SECURITY_SEDOL_KEY", "NVDR_ID_KEY"])

    out = pd.concat(frames, ignore_index=True)
    out["SECURITY_SEDOL_KEY"] = _clean_key(out["security_sedol"])
    out["NVDR_ID_KEY"] = _clean_key(out["id_sedol1"])
    out = out[out["SECURITY_SEDOL_KEY"].ne("") & out["NVDR_ID_KEY"].ne("")].copy()
    return out[["DATE", "SECURITY_SEDOL_KEY", "NVDR_ID_KEY"]].drop_duplicates()


def _fetch_index_close(conn, symbols, start_date, end_date):
    # type: (snowflake.connector.SnowflakeConnection, List[str], date, date) -> pd.DataFrame
    """Fetch consolidated index close constituents from Sigma's close table."""
    clean_symbols = sorted({str(s).strip() for s in symbols if s and str(s).strip()})
    if conn is None or not clean_symbols:
        return pd.DataFrame(columns=[
            "INDEX_SYMBOL", "DATE", "ISIN", "SECURITY_SEDOL",
            "CLOSING_PRICE", "INDEX_WEIGHTING",
        ])

    placeholders = ",".join(["%s"] * len(clean_symbols))
    cur = conn.cursor()
    try:
        cur.execute(
            """
            SELECT
                "INDEX" AS INDEX_SYMBOL,
                DATA_DATE::DATE AS DATE,
                ISIN,
                SECURITY_SEDOL,
                CLOSING_PRICE,
                INDEX_WEIGHTING
            FROM PROD.SIGMA.PM_CONSOLIDATED_INDEX_CLOSE
            WHERE DATA_DATE::DATE >= %s
              AND DATA_DATE::DATE <= %s
              AND "INDEX" IN ({})
            """.format(placeholders),
            tuple([start_date, end_date] + clean_symbols),
        )
        idx = cur.fetch_pandas_all()
    finally:
        cur.close()

    if idx.empty:
        return idx

    idx["DATE"] = pd.to_datetime(idx["DATE"]).dt.normalize()
    idx["INDEX_SYMBOL"] = idx["INDEX_SYMBOL"].astype(str).str.strip()
    idx["SECURITY_SEDOL_KEY"] = _clean_key(idx["SECURITY_SEDOL"])
    idx["ISIN_KEY"] = _clean_key(idx["ISIN"])
    idx["CLOSING_PRICE"] = pd.to_numeric(idx["CLOSING_PRICE"], errors="coerce")
    idx["INDEX_WEIGHTING"] = pd.to_numeric(idx["INDEX_WEIGHTING"], errors="coerce").fillna(0.0)

    for _, group_idx in idx.groupby(["INDEX_SYMBOL", "DATE"]).groups.items():
        weights = idx.loc[group_idx, "INDEX_WEIGHTING"].dropna().abs()
        if not weights.empty and (weights.max() > 1.0 or weights.sum() > 2.0):
            idx.loc[group_idx, "INDEX_WEIGHTING"] = idx.loc[group_idx, "INDEX_WEIGHTING"] / 100.0
    return idx


def _load_cash_drag_impacts(dates, index_returns_by_fund):
    # type: (List[date], pd.DataFrame) -> pd.DataFrame
    """Compute cash drag from positions using lookthrough PNA adjustment."""
    positions = _load_positions(dates)
    if positions.empty:
        return pd.DataFrame(columns=["TICKER", "DATE", "CASH_DRAG"])

    positions["MARKET_VALUE_BASE"] = _safe_numeric(positions["Market Value (Base)"])
    positions["PERCENT_OF_NET_ASSETS"] = (
        _safe_numeric(positions["Percent of Net Assets"]) / 100.0
    )
    asset_group = positions["Asset Group"].fillna("").astype(str).str.strip().str.upper()
    non_cash_mask = ~asset_group.isin(["CASH", "CURRENCY"])
    non_cash = positions.loc[non_cash_mask].copy()
    if non_cash.empty:
        return pd.DataFrame(columns=["TICKER", "DATE", "CASH_DRAG"])

    non_cash_amount = non_cash.groupby(["TICKER", "DATE"])["MARKET_VALUE_BASE"].transform("sum")
    non_cash["LOOKTHROUGH_PCT_NET_ASSETS"] = (
        non_cash["MARKET_VALUE_BASE"] / non_cash_amount.replace({0: pd.NA})
    ).fillna(non_cash["PERCENT_OF_NET_ASSETS"])

    idx = index_returns_by_fund[["TICKER", "DATE", "INDEX_RETURN"]].copy()
    idx["DATE"] = pd.to_datetime(idx["DATE"]).dt.normalize()
    non_cash = non_cash.merge(idx, on=["TICKER", "DATE"], how="left")
    non_cash["INDEX_RETURN"] = pd.to_numeric(
        non_cash["INDEX_RETURN"], errors="coerce"
    ).fillna(0.0)
    non_cash["CASH_DRAG_IMPACT"] = (
        non_cash["LOOKTHROUGH_PCT_NET_ASSETS"]
        - non_cash["PERCENT_OF_NET_ASSETS"]
    ) * -non_cash["INDEX_RETURN"]

    grouped = non_cash.groupby(["TICKER", "DATE"], as_index=False)["CASH_DRAG_IMPACT"].sum()
    grouped["CASH_DRAG"] = grouped["CASH_DRAG_IMPACT"] * 10000.0
    return grouped[["TICKER", "DATE", "CASH_DRAG"]]


def _load_position_index_impacts(dates, factors_for_lookup, index_close):
    # type: (List[date], pd.DataFrame, pd.DataFrame) -> pd.DataFrame
    """Compute PX/FV and active-weight impacts from positions and index close."""
    if index_close is None or index_close.empty:
        return pd.DataFrame(columns=["TICKER", "DATE", "PX_FV", "ACTIVE_WEIGHT"])

    extended_dates = sorted(set(dates + [previous_business_day(min(dates))]))
    positions = _load_positions(extended_dates)
    if positions.empty:
        return pd.DataFrame(columns=["TICKER", "DATE", "PX_FV", "ACTIVE_WEIGHT"])

    positions["DATE"] = pd.to_datetime(positions["DATE"]).dt.normalize()
    positions["MARKET_VALUE_BASE"] = _safe_numeric(positions["Market Value (Base)"])
    positions["MARKET_VALUE_LOCAL"] = _safe_numeric(positions["Market Value (Local)"])
    positions["SHARES_PAR"] = _safe_numeric(positions["Shares/Par"])
    positions["PERCENT_OF_NET_ASSETS"] = (
        _safe_numeric(positions["Percent of Net Assets"]) / 100.0
    )
    positions["SEDOL_KEY"] = _clean_key(positions["SEDOL"])
    positions["ISIN_KEY"] = _clean_key(positions["ISIN"])

    asset_group = positions["Asset Group"].fillna("").astype(str).str.strip().str.upper()
    non_cash = positions.loc[~asset_group.isin(["CASH", "CURRENCY"])].copy()
    non_cash = non_cash[non_cash["SEDOL_KEY"].ne("") | non_cash["ISIN_KEY"].ne("")].copy()
    if non_cash.empty:
        return pd.DataFrame(columns=["TICKER", "DATE", "PX_FV", "ACTIVE_WEIGHT"])

    agg = non_cash.groupby(["TICKER", "DATE", "SEDOL_KEY", "ISIN_KEY"], as_index=False).agg({
        "MARKET_VALUE_BASE": "sum",
        "MARKET_VALUE_LOCAL": "sum",
        "SHARES_PAR": "sum",
        "PERCENT_OF_NET_ASSETS": "sum",
    })
    non_cash_amount = agg.groupby(["TICKER", "DATE"])["MARKET_VALUE_BASE"].transform("sum")
    agg["LOOKTHROUGH_PCT_NET_ASSETS"] = (
        agg["MARKET_VALUE_BASE"] / non_cash_amount.replace({0: pd.NA})
    ).fillna(agg["PERCENT_OF_NET_ASSETS"])
    agg["SEI_CLOSING_PRICE"] = (
        agg["MARKET_VALUE_LOCAL"] / agg["SHARES_PAR"].replace({0: pd.NA})
    )

    agg = agg.sort_values(["TICKER", "SEDOL_KEY", "DATE"])
    agg["PREV_SEI_CLOSING_PRICE"] = agg.groupby(
        ["TICKER", "SEDOL_KEY"]
    )["SEI_CLOSING_PRICE"].shift(1)
    agg["1D_SEI_RETURN"] = (
        agg["SEI_CLOSING_PRICE"]
        / agg["PREV_SEI_CLOSING_PRICE"].replace({0: pd.NA})
        - 1.0
    ).fillna(0.0)

    lookup = factors_for_lookup[[
        "TICKER", "DATE", "INDEX_SYMBOL", "INDEX_RETURN", "ASSETS",
    ]].copy()
    lookup["DATE"] = pd.to_datetime(lookup["DATE"]).dt.normalize()
    agg = agg.merge(lookup, on=["TICKER", "DATE"], how="left")

    idx_cols = [
        "INDEX_SYMBOL", "DATE", "SECURITY_SEDOL_KEY", "ISIN_KEY",
        "CLOSING_PRICE", "INDEX_WEIGHTING",
    ]
    idx = index_close[idx_cols].copy()

    sedol_match = agg.merge(
        idx[["INDEX_SYMBOL", "DATE", "SECURITY_SEDOL_KEY", "CLOSING_PRICE", "INDEX_WEIGHTING"]],
        left_on=["INDEX_SYMBOL", "DATE", "SEDOL_KEY"],
        right_on=["INDEX_SYMBOL", "DATE", "SECURITY_SEDOL_KEY"],
        how="left",
    ).rename(columns={
        "CLOSING_PRICE": "INDEX_PRICE_SEDOL",
        "INDEX_WEIGHTING": "INDEX_WEIGHT_SEDOL",
    })
    sedol_match = sedol_match.drop(columns=["SECURITY_SEDOL_KEY"], errors="ignore")

    isin_match = sedol_match.merge(
        idx[["INDEX_SYMBOL", "DATE", "ISIN_KEY", "CLOSING_PRICE", "INDEX_WEIGHTING"]],
        on=["INDEX_SYMBOL", "DATE", "ISIN_KEY"],
        how="left",
    ).rename(columns={
        "CLOSING_PRICE": "INDEX_PRICE_ISIN",
        "INDEX_WEIGHTING": "INDEX_WEIGHT_ISIN",
    })

    nvdr = _load_nvdr_map(dates)
    if not nvdr.empty:
        isin_match = isin_match.merge(
            nvdr,
            left_on=["DATE", "SEDOL_KEY"],
            right_on=["DATE", "SECURITY_SEDOL_KEY"],
            how="left",
        )
        isin_match = isin_match.drop(columns=["SECURITY_SEDOL_KEY"], errors="ignore")
    else:
        isin_match["NVDR_ID_KEY"] = ""

    nvdr_match = isin_match.merge(
        idx[["INDEX_SYMBOL", "DATE", "SECURITY_SEDOL_KEY", "CLOSING_PRICE", "INDEX_WEIGHTING"]],
        left_on=["INDEX_SYMBOL", "DATE", "NVDR_ID_KEY"],
        right_on=["INDEX_SYMBOL", "DATE", "SECURITY_SEDOL_KEY"],
        how="left",
    ).rename(columns={
        "CLOSING_PRICE": "INDEX_PRICE_NVDR",
        "INDEX_WEIGHTING": "INDEX_WEIGHT_NVDR",
    })
    nvdr_match = nvdr_match.drop(columns=["SECURITY_SEDOL_KEY"], errors="ignore")

    matched = nvdr_match
    matched["INDEX_WEIGHTING_MATCHED"] = (
        matched["INDEX_WEIGHT_SEDOL"]
        .combine_first(matched["INDEX_WEIGHT_ISIN"])
        .combine_first(matched["INDEX_WEIGHT_NVDR"])
        .fillna(0.0)
    )
    matched["INDEX_CLOSING_PRICE_MATCHED"] = (
        matched["INDEX_PRICE_SEDOL"]
        .combine_first(matched["INDEX_PRICE_ISIN"])
        .combine_first(matched["INDEX_PRICE_NVDR"])
    )
    matched["INDEX_RETURN"] = pd.to_numeric(
        matched["INDEX_RETURN"], errors="coerce"
    ).fillna(0.0)
    matched["ASSETS"] = pd.to_numeric(matched["ASSETS"], errors="coerce")
    fx = matched["MARKET_VALUE_BASE"] / matched["MARKET_VALUE_LOCAL"].replace({0: pd.NA})

    matched["ACTIVE_WEIGHT_IMPACT"] = (
        (matched["LOOKTHROUGH_PCT_NET_ASSETS"] - matched["INDEX_WEIGHTING_MATCHED"])
        * matched["1D_SEI_RETURN"]
    )
    matched["CLOSING_PRICE_IMPACT"] = (
        (matched["1D_SEI_RETURN"] - matched["INDEX_RETURN"])
        * matched["SHARES_PAR"]
        * fx
        * matched["INDEX_CLOSING_PRICE_MATCHED"]
    ).fillna(0.0)

    requested_dates = {pd.Timestamp(d).normalize() for d in dates}
    matched = matched[matched["DATE"].isin(requested_dates)].copy()
    grouped = matched.groupby(["TICKER", "DATE"], as_index=False).agg({
        "ACTIVE_WEIGHT_IMPACT": "sum",
        "CLOSING_PRICE_IMPACT": "sum",
        "ASSETS": "first",
    })
    grouped["ACTIVE_WEIGHT"] = grouped["ACTIVE_WEIGHT_IMPACT"] * 10000.0
    grouped["PX_FV"] = _safe_bps(grouped["CLOSING_PRICE_IMPACT"], grouped["ASSETS"])
    return grouped[["TICKER", "DATE", "PX_FV", "ACTIVE_WEIGHT"]]


def _fetch_fund_index_map(conn):
    # type: (snowflake.connector.SnowflakeConnection) -> pd.DataFrame
    """Return fund ticker to benchmark/index symbol mapping."""
    local = _load_local_index_map()
    if not local.empty:
        return local
    if conn is None:
        return pd.DataFrame(columns=["TICKER", "INDEX_SYMBOL", "INDEX_PROVIDER"])

    cur = conn.cursor()
    try:
        cur.execute(
            """
            SELECT
                FUND AS TICKER,
                COALESCE(PERF_IDX_CODE, IDX_CODE) AS INDEX_SYMBOL,
                COALESCE(PERF_IDX_PROVIDER, IDX_PROVIDER) AS INDEX_PROVIDER
            FROM PROD.GLOBALX.GX_FUND_MAP_CSV
            WHERE FUND IS NOT NULL
            QUALIFY ROW_NUMBER() OVER (
                PARTITION BY FUND
                ORDER BY FILE_MODIFICATION_TIME DESC
            ) = 1
            """
        )
        return cur.fetch_pandas_all()
    finally:
        cur.close()


def _load_local_index_map():
    # type: () -> pd.DataFrame
    """Load the frozen fund -> Bloomberg benchmark map copied from the legacy workbook."""
    try:
        exists = INDEX_MAP_PATH.exists()
    except OSError as exc:
        log.warning("Could not access local index map %s: %s", INDEX_MAP_PATH, exc)
        return pd.DataFrame(columns=["TICKER", "INDEX_SYMBOL", "INDEX_PROVIDER"])
    if not exists:
        return pd.DataFrame(columns=["TICKER", "INDEX_SYMBOL", "INDEX_PROVIDER"])
    try:
        df = pd.read_csv(INDEX_MAP_PATH, dtype=str).fillna("")
    except Exception as exc:
        log.warning("Failed to read local index map %s: %s", INDEX_MAP_PATH, exc)
        return pd.DataFrame(columns=["TICKER", "INDEX_SYMBOL", "INDEX_PROVIDER"])
    if "TICKER" not in df.columns or "INDEX_BBG" not in df.columns:
        return pd.DataFrame(columns=["TICKER", "INDEX_SYMBOL", "INDEX_PROVIDER"])
    out = pd.DataFrame({
        "TICKER": df["TICKER"].astype(str).str.strip().str.upper(),
        "INDEX_SYMBOL": df["INDEX_BBG"].astype(str).str.strip(),
        "INDEX_PROVIDER": "Bloomberg",
    })
    out = out[
        out["TICKER"].ne("")
        & out["INDEX_SYMBOL"].ne("")
        & ~out["INDEX_SYMBOL"].str.lower().isin({"none", "nan", "null", "--", "0"})
        & ~out["TICKER"].isin(EXCLUDED_REPORT_TICKERS)
    ].copy()
    return out.drop_duplicates(subset=["TICKER"], keep="first")


def _bbg_index_ticker(symbol):
    # type: (str) -> str
    """Return a Bloomberg index ticker, preserving symbols already ending in Index."""
    s = str(symbol).strip()
    return s if s.upper().endswith(" INDEX") else "{} Index".format(s)


def _strip_index_suffix(symbol):
    # type: (str) -> str
    """Return a benchmark code without Bloomberg's trailing Index suffix."""
    s = str(symbol).strip()
    return re.sub(r"\s+Index$", "", s, flags=re.IGNORECASE).strip()


def _index_symbol_aliases(symbol):
    # type: (str) -> List[str]
    """Return common Snowflake/Bloomberg spellings for one benchmark symbol."""
    s = str(symbol).strip()
    base = _strip_index_suffix(s)
    aliases = [s, base, _bbg_index_ticker(base)]
    return [a for a in dict.fromkeys(aliases) if a]


def _normalized_identifier(value):
    # type: (object) -> str
    """Normalize a column name or symbol for resilient matching."""
    return re.sub(r"[^A-Z0-9]", "", str(value).upper())


def _to_naive_normalized_date(values):
    # type: (object) -> pd.Series
    """Convert date-like values to timezone-naive normalized pandas dates."""
    parsed = pd.to_datetime(values, errors="coerce")
    try:
        if getattr(parsed.dt, "tz", None) is not None:
            parsed = parsed.dt.tz_convert(None)
    except (AttributeError, TypeError):
        parsed = parsed.apply(
            lambda x: pd.Timestamp(x).tz_convert(None) if hasattr(x, "tzinfo") and x.tzinfo is not None else x
        )
    return parsed.dt.normalize()


def _pick_column(columns, candidates):
    # type: (List[str], List[str]) -> Optional[str]
    """Pick a column by exact-ish normalized name from candidate labels."""
    normalized = {_normalized_identifier(col): col for col in columns}
    for candidate in candidates:
        col = normalized.get(_normalized_identifier(candidate))
        if col is not None:
            return col
    return None


def _quote_snowflake_identifier(identifier):
    # type: (str) -> str
    """Double-quote a Snowflake identifier preserving case/special chars."""
    return '"{}"'.format(str(identifier).replace('"', '""'))


def _fetch_snowflake_index_returns(conn, symbols, start_date, end_date, start_with_cushion):
    # type: (snowflake.connector.SnowflakeConnection, List[str], date, date, date) -> pd.DataFrame
    """Fetch index returns from PROD.SIGMA.PM_CONSOLIDATED_INDEX_VALUES_US."""
    if conn is None:
        return pd.DataFrame(columns=["DATE", "INDEX_SYMBOL", "INDEX_RETURN"])

    clean_symbols = sorted({
        str(s).strip()
        for s in symbols
        if s and str(s).strip() and str(s).strip().lower() not in {"none", "nan", "null", "--", "0"}
    })
    if not clean_symbols:
        return pd.DataFrame(columns=["DATE", "INDEX_SYMBOL", "INDEX_RETURN"])

    table = "PROD.SIGMA.PM_CONSOLIDATED_INDEX_VALUES_US"
    cur = conn.cursor()
    try:
        cur.execute("SELECT * FROM {} LIMIT 0".format(table))
        columns = [desc[0] for desc in cur.description]
        date_col = _pick_column(columns, ["DATE", "DATA_DATE", "VALUE_DATE"])
        symbol_col = _pick_column(columns, [
            "Fund (Index Codes)", "FUND_INDEX_CODES", "FUND_INDEX_CODE",
            "INDEX_SYMBOL", "INDEX_TICKER", "INDEX", "FUND",
        ])
        return_col = _pick_column(columns, [
            "1D_INDEX_RETURN", "ONE_DAY_INDEX_RETURN", "INDEX_RETURN",
            "ONE_DAY_RETURN", "1D_RETURN",
        ])
        level_col = _pick_column(columns, [
            "INDEX_CLOSE", "INDEX_LEVEL", "INDEX_VALUE", "CLOSING_PRICE", "PX_LAST",
            "VALUATION", "VALUE", "TRR_INDEX_VAL_LOC",
        ])
        if date_col is None or symbol_col is None or (return_col is None and level_col is None):
            log.warning(
                "Snowflake index values schema not recognized: date=%s symbol=%s return=%s level=%s",
                date_col, symbol_col, return_col, level_col,
            )
            return pd.DataFrame(columns=["DATE", "INDEX_SYMBOL", "INDEX_RETURN"])

        select_cols = [date_col, symbol_col]
        if return_col is not None:
            select_cols.append(return_col)
        if level_col is not None and level_col not in select_cols:
            select_cols.append(level_col)
        sql = "SELECT {} FROM {} WHERE {} >= %s AND {} <= %s".format(
            ", ".join(_quote_snowflake_identifier(c) for c in select_cols),
            table,
            _quote_snowflake_identifier(date_col),
            _quote_snowflake_identifier(date_col),
        )
        cur.execute(sql, (start_with_cushion, end_date))
        df = cur.fetch_pandas_all()
    except Exception as exc:
        log.warning("Snowflake index-return fetch failed: %s", exc)
        return pd.DataFrame(columns=["DATE", "INDEX_SYMBOL", "INDEX_RETURN"])
    finally:
        cur.close()

    if df.empty:
        return pd.DataFrame(columns=["DATE", "INDEX_SYMBOL", "INDEX_RETURN"])

    df = df.rename(columns={
        date_col: "DATE",
        symbol_col: "INDEX_SYMBOL_RAW",
    })
    if return_col is not None:
        df = df.rename(columns={return_col: "INDEX_RETURN"})
    if level_col is not None:
        df = df.rename(columns={level_col: "INDEX_LEVEL"})

    alias_lookup = {}
    for requested_symbol in clean_symbols:
        for alias in _index_symbol_aliases(requested_symbol):
            alias_lookup[_normalized_identifier(alias)] = requested_symbol

    df["DATE"] = _to_naive_normalized_date(df["DATE"])
    df["INDEX_SYMBOL"] = (
        df["INDEX_SYMBOL_RAW"]
        .astype(str)
        .map(lambda value: alias_lookup.get(_normalized_identifier(value)))
    )
    df = df[df["INDEX_SYMBOL"].notna() & df["DATE"].notna()].copy()
    if df.empty:
        return pd.DataFrame(columns=["DATE", "INDEX_SYMBOL", "INDEX_RETURN"])

    if "INDEX_RETURN" in df.columns:
        df["INDEX_RETURN"] = pd.to_numeric(df["INDEX_RETURN"], errors="coerce")
    else:
        df["INDEX_RETURN"] = pd.NA

    if "INDEX_LEVEL" in df.columns:
        return_calendar = set(_return_calendar_dates(start_date, end_date))
        levels = df[["DATE", "INDEX_SYMBOL", "INDEX_LEVEL"]].copy()
        levels["INDEX_LEVEL"] = pd.to_numeric(levels["INDEX_LEVEL"], errors="coerce")
        levels = levels[levels["DATE"].isin(return_calendar)].copy()
        levels = levels.dropna(subset=["INDEX_LEVEL"]).drop_duplicates(
            subset=["DATE", "INDEX_SYMBOL"], keep="first"
        )
        level_returns = levels.sort_values(["INDEX_SYMBOL", "DATE"]).copy()
        level_returns["LEVEL_RETURN"] = (
            level_returns.groupby("INDEX_SYMBOL")["INDEX_LEVEL"].pct_change(fill_method=None)
        )
        df = df.merge(
            level_returns[["DATE", "INDEX_SYMBOL", "LEVEL_RETURN"]],
            on=["DATE", "INDEX_SYMBOL"],
            how="left",
        )
        df["INDEX_RETURN"] = df["LEVEL_RETURN"].combine_first(df["INDEX_RETURN"])

    start_ts = pd.Timestamp(start_date).normalize()
    end_ts = pd.Timestamp(end_date).normalize()
    out = df[df["DATE"].between(start_ts, end_ts)].dropna(subset=["INDEX_RETURN"]).copy()
    out = out.drop_duplicates(subset=["DATE", "INDEX_SYMBOL"], keep="first")
    if not out.empty:
        log.info(
            "Snowflake filled %d index-return row(s) for %d symbol(s)",
            len(out),
            out["INDEX_SYMBOL"].nunique(),
        )
    return out[["DATE", "INDEX_SYMBOL", "INDEX_RETURN"]]


def _fetch_bloomberg_index_returns(symbols, start_date, end_date, start_with_cushion):
    # type: (List[str], date, date, date) -> pd.DataFrame
    """Fetch benchmark returns from Bloomberg."""
    clean_symbols = sorted({
        str(s).strip()
        for s in symbols
        if s and str(s).strip() and str(s).strip().lower() not in {"none", "nan", "null", "--", "0"}
    })
    if not clean_symbols:
        return pd.DataFrame(columns=["DATE", "INDEX_SYMBOL", "INDEX_RETURN"])

    try:
        from xbbg import blp
    except Exception as exc:
        log.warning("Bloomberg unavailable: %s", exc)
        return pd.DataFrame(columns=["DATE", "INDEX_SYMBOL", "INDEX_RETURN"])

    symbol_lookup = {
        symbol: INDEX_RETURN_SYMBOL_OVERRIDES.get(symbol, symbol)
        for symbol in clean_symbols
    }
    query_symbols = sorted(set(symbol_lookup.values()))
    bbg_tickers = [_bbg_index_ticker(s) for s in query_symbols]
    ticker_to_symbol = dict(zip(bbg_tickers, query_symbols))
    try:
        raw = blp.bdh(
            tickers=bbg_tickers,
            flds=["PX_LAST"],
            start_date=pd.Timestamp(start_with_cushion).strftime("%Y%m%d"),
            end_date=pd.Timestamp(end_date).strftime("%Y%m%d"),
            Per="D",
            backend="pandas",
            format="wide",
        )
    except Exception as exc:
        log.warning("Bloomberg index-return fetch failed for %d symbol(s): %s", len(clean_symbols), exc)
        return pd.DataFrame(columns=["DATE", "INDEX_SYMBOL", "INDEX_RETURN"])

    if raw is None or raw.empty:
        return pd.DataFrame(columns=["DATE", "INDEX_SYMBOL", "INDEX_RETURN"])

    if isinstance(raw.columns, pd.MultiIndex):
        fields = raw.columns.get_level_values(raw.columns.nlevels - 1).astype(str).str.lower()
        px = raw.loc[:, fields == "px_last"].copy()
        px.columns = px.columns.get_level_values(0)
    else:
        px = raw.copy()

    if px.empty:
        return pd.DataFrame(columns=["DATE", "INDEX_SYMBOL", "INDEX_RETURN"])

    px = px.rename(columns=ticker_to_symbol)
    px = px[[c for c in px.columns if c in query_symbols]].apply(pd.to_numeric, errors="coerce")
    px.index = pd.to_datetime(px.index).normalize()
    px = px[~px.index.duplicated(keep="last")]
    px = px.reindex(pd.DatetimeIndex(_return_calendar_dates(start_date, end_date)))
    returns = px.sort_index().pct_change(fill_method=None)
    long = (
        returns.stack(dropna=False)
        .rename("INDEX_RETURN")
        .reset_index()
    )
    long.columns = ["DATE", "INDEX_SYMBOL", "INDEX_RETURN"]
    mask = long["DATE"].between(
        pd.Timestamp(start_date).normalize(),
        pd.Timestamp(end_date).normalize(),
    )
    out = long.loc[mask].dropna(subset=["INDEX_RETURN"]).copy()
    expanded = []
    for requested_symbol, source_symbol in symbol_lookup.items():
        part = out[out["INDEX_SYMBOL"].eq(source_symbol)].copy()
        if part.empty:
            continue
        part["INDEX_SYMBOL"] = requested_symbol
        expanded.append(part)
    out = (
        pd.concat(expanded, ignore_index=True)
        if expanded
        else pd.DataFrame(columns=["DATE", "INDEX_SYMBOL", "INDEX_RETURN"])
    )
    if not out.empty:
        log.info(
            "Bloomberg filled %d index-return row(s) for %d symbol(s)",
            len(out),
            out["INDEX_SYMBOL"].nunique(),
        )
    return out[["DATE", "INDEX_SYMBOL", "INDEX_RETURN"]]


def _fetch_bloomberg_dividends(tickers):
    # type: (List[str]) -> pd.DataFrame
    """Fetch latest ETF dividend ex-date and per-share amount from Bloomberg."""
    clean_tickers = sorted({
        str(t).strip().upper()
        for t in tickers
        if t and str(t).strip() and str(t).strip().lower() not in {"none", "nan", "null"}
    })
    if not clean_tickers:
        return pd.DataFrame(columns=["TICKER", "DIV_EX_DATE", "DIV_AMOUNT"])

    try:
        from xbbg import blp
    except Exception as exc:
        log.warning("Bloomberg dividend lookup unavailable: %s", exc)
        return pd.DataFrame(columns=["TICKER", "DIV_EX_DATE", "DIV_AMOUNT"])

    def _bdp_with_retry(query_tickers):
        last_exc = None
        for attempt in range(3):
            try:
                return blp.bdp(tickers=query_tickers, flds=["DVD_EX_DT", "DVD_SH_LAST"])
            except Exception as exc:
                last_exc = exc
                time.sleep(1.0 + attempt)
        log.warning("Bloomberg dividend lookup failed for %d ticker(s): %s", len(query_tickers), last_exc)
        return pd.DataFrame()

    frames = []
    for i in range(0, len(clean_tickers), 25):
        chunk = clean_tickers[i:i + 25]
        bbg_tickers = ["{} US Equity".format(t) for t in chunk]
        part = _bdp_with_retry(bbg_tickers)
        if part is None or part.empty:
            continue
        frames.append(part)

    if not frames:
        return pd.DataFrame(columns=["TICKER", "DIV_EX_DATE", "DIV_AMOUNT"])

    raw = pd.concat([
        part.to_frame().T if isinstance(part, pd.Series) else part
        for part in frames
    ])
    if isinstance(raw, pd.Series):
        raw = raw.to_frame().T
    raw = raw.copy()
    raw.index = raw.index.astype(str)
    ticker_lookup = {
        "{} US Equity".format(t): t
        for t in clean_tickers
    }
    raw["TICKER"] = raw.index.map(ticker_lookup)
    col_lookup = {
        str(c).strip().lower().replace(" ", "_"): c
        for c in raw.columns
    }
    ex_col = col_lookup.get("dvd_ex_dt")
    amt_col = col_lookup.get("dvd_sh_last")
    if ex_col is None or amt_col is None:
        return pd.DataFrame(columns=["TICKER", "DIV_EX_DATE", "DIV_AMOUNT"])

    def _parse_bbg_date(value):
        if value is None or pd.isna(value):
            return pd.NaT
        if isinstance(value, (int, float)) and value > 30000:
            return pd.Timestamp("1899-12-30") + pd.to_timedelta(value, unit="D")
        return pd.to_datetime(value, errors="coerce")

    out = raw[["TICKER", ex_col, amt_col]].copy()
    out = out[out["TICKER"].notna()].copy()
    out["DIV_EX_DATE"] = out[ex_col].apply(_parse_bbg_date)
    out["DIV_EX_DATE"] = pd.to_datetime(out["DIV_EX_DATE"], errors="coerce").dt.normalize()
    out["DIV_AMOUNT"] = pd.to_numeric(out[amt_col], errors="coerce").fillna(0.0)
    out = out[out["DIV_EX_DATE"].notna() & out["DIV_AMOUNT"].ne(0.0)].copy()
    return out[["TICKER", "DIV_EX_DATE", "DIV_AMOUNT"]]


def _fetch_index_returns(conn, symbols, start_date, end_date):
    # type: (snowflake.connector.SnowflakeConnection, List[str], date, date) -> pd.DataFrame
    """Fetch index returns from Snowflake first, with Bloomberg fallback."""
    clean_symbols = sorted({
        str(s).strip()
        for s in symbols
        if s and str(s).strip() and str(s).strip().lower() not in {"none", "nan", "null", "--", "0"}
    })
    if not clean_symbols:
        return pd.DataFrame(columns=["DATE", "INDEX_SYMBOL", "INDEX_RETURN"])

    start_with_cushion = (pd.Timestamp(start_date) - 10 * US_BD).date()
    snowflake_returns = _fetch_snowflake_index_returns(
        conn, clean_symbols, start_date, end_date, start_with_cushion
    )
    if snowflake_returns.empty:
        missing_symbols = clean_symbols
    else:
        present_symbols = set(snowflake_returns["INDEX_SYMBOL"].astype(str))
        missing_symbols = [
            symbol for symbol in clean_symbols
            if symbol not in present_symbols
        ]

    bloomberg_returns = _fetch_bloomberg_index_returns(
        missing_symbols, start_date, end_date, start_with_cushion
    ) if missing_symbols else pd.DataFrame(columns=["DATE", "INDEX_SYMBOL", "INDEX_RETURN"])

    combined = pd.concat([snowflake_returns, bloomberg_returns], ignore_index=True)
    if combined.empty:
        return pd.DataFrame(columns=["DATE", "INDEX_SYMBOL", "INDEX_RETURN"])
    combined["DATE"] = pd.to_datetime(combined["DATE"]).dt.normalize()
    combined = combined.dropna(subset=["INDEX_RETURN"])
    combined = combined.drop_duplicates(
        subset=["DATE", "INDEX_SYMBOL"],
        keep="first",
    )
    return combined[["DATE", "INDEX_SYMBOL", "INDEX_RETURN"]]


def _load_attribute_map():
    # type: () -> Dict[str, str]
    """Return the Sigma report ticker universe and group labels."""
    return {
        ticker: attribute
        for ticker, attribute in SIGMA_REPORT_ATTRIBUTE_BY_TICKER.items()
        if ticker not in EXCLUDED_REPORT_TICKERS
    }


def fetch_attribution_factors(conn, asof_date=None):
    # type: (snowflake.connector.SnowflakeConnection, Optional[date]) -> pd.DataFrame
    """Build attribution factors without reading Sigma attribution views."""
    if asof_date is None:
        asof_date = previous_business_day(date.today())
    if isinstance(asof_date, str):
        asof_date = datetime.strptime(asof_date, "%Y-%m-%d").date()

    dates = _business_dates_ending(asof_date, periods=5)
    nav_dates = _business_dates_ending(asof_date, periods=6)
    raw_all = pd.concat([_read_blackbar(d) for d in nav_dates], ignore_index=True)
    raw_all = raw_all[raw_all["ticker"].notna()].copy()
    raw_all["TICKER"] = raw_all["ticker"].astype(str).str.strip().str.upper()
    report_tickers = set(_load_attribute_map())
    raw_all = raw_all[
        raw_all["TICKER"].isin(report_tickers)
        & ~raw_all["TICKER"].isin(EXCLUDED_REPORT_TICKERS)
    ].copy()
    raw_all["DATE"] = pd.to_datetime(raw_all["__ASOF_DATE"]).dt.normalize()
    raw_all["ASSETS"] = pd.to_numeric(raw_all["Assets"], errors="coerce")
    raw_all["SHARES_OUTSTANDING"] = pd.to_numeric(
        raw_all.get("Shares_Outstanding", pd.NA), errors="coerce"
    )
    if "NAV" in raw_all.columns:
        raw_all["NAV"] = pd.to_numeric(raw_all["NAV"], errors="coerce")
    elif "Shares_Outstanding" in raw_all.columns:
        raw_all["NAV"] = raw_all["ASSETS"] / raw_all["SHARES_OUTSTANDING"].replace(0, pd.NA)
    else:
        raw_all["NAV"] = pd.to_numeric(raw_all["Latest_Price_NAV"], errors="coerce")

    return_dates = {pd.Timestamp(d).normalize() for d in dates}
    previous_date_by_date = {
        pd.Timestamp(d).normalize(): pd.Timestamp(previous_business_day(d)).normalize()
        for d in dates
    }
    raw = raw_all[raw_all["DATE"].isin(return_dates)].copy()
    raw["PREV_DATE"] = raw["DATE"].map(previous_date_by_date)
    prev_nav = raw_all[["TICKER", "DATE", "NAV"]].rename(
        columns={"DATE": "PREV_DATE", "NAV": "PREV_NAV"}
    )
    raw = raw.merge(prev_nav, on=["TICKER", "PREV_DATE"], how="left")

    if "One_Day_Return" in raw.columns:
        raw["BLACKBAR_FUND_RETURN"] = pd.to_numeric(raw["One_Day_Return"], errors="coerce")
    else:
        raw["BLACKBAR_FUND_RETURN"] = pd.Series(pd.NA, index=raw.index, dtype="float64")

    dividends = _fetch_bloomberg_dividends(raw["TICKER"].dropna().unique().tolist())
    if not dividends.empty:
        raw = raw.merge(dividends, on="TICKER", how="left")
    else:
        raw["DIV_EX_DATE"] = pd.NaT
        raw["DIV_AMOUNT"] = 0.0
    raw["DIV_AMOUNT_USED"] = 0.0
    div_date = pd.to_datetime(raw["DIV_EX_DATE"], errors="coerce").dt.normalize()
    raw.loc[div_date.eq(raw["DATE"]), "DIV_AMOUNT_USED"] = pd.to_numeric(
        raw.loc[div_date.eq(raw["DATE"]), "DIV_AMOUNT"], errors="coerce"
    ).fillna(0.0)
    raw["FUND_RETURN"] = (
        (pd.to_numeric(raw["NAV"], errors="coerce") + raw["DIV_AMOUNT_USED"])
        / pd.to_numeric(raw["PREV_NAV"], errors="coerce")
        - 1.0
    )
    missing_dividend_fallback = (
        raw["DIV_AMOUNT_USED"].fillna(0.0).eq(0.0)
        & raw["BLACKBAR_FUND_RETURN"].notna()
        & (raw["FUND_RETURN"] - raw["BLACKBAR_FUND_RETURN"]).abs().gt(0.0025)
    )
    if missing_dividend_fallback.any():
        log.info(
            "Using blackbar one-day return fallback for %d likely missing dividend row(s)",
            int(missing_dividend_fallback.sum()),
        )
        raw.loc[missing_dividend_fallback, "FUND_RETURN"] = raw.loc[
            missing_dividend_fallback, "BLACKBAR_FUND_RETURN"
        ]
    mlpa_tax = _load_mlpa_tax_amounts(nav_dates)
    if not mlpa_tax.empty:
        mlpa_nav = raw_all[raw_all["TICKER"].eq("MLPA")][[
            "TICKER", "DATE", "ASSETS", "SHARES_OUTSTANDING", "NAV",
        ]].merge(mlpa_tax, on=["TICKER", "DATE"], how="left")
        mlpa_nav["MLPA_TAX_AMOUNT"] = pd.to_numeric(
            mlpa_nav["MLPA_TAX_AMOUNT"], errors="coerce"
        ).fillna(0.0)
        mlpa_nav["MLPA_ADJ_NAV"] = (
            mlpa_nav["ASSETS"] - mlpa_nav["MLPA_TAX_AMOUNT"]
        ) / mlpa_nav["SHARES_OUTSTANDING"].replace(0, pd.NA)
        mlpa_prev = mlpa_nav[["TICKER", "DATE", "MLPA_ADJ_NAV"]].rename(
            columns={"DATE": "PREV_DATE", "MLPA_ADJ_NAV": "PREV_MLPA_ADJ_NAV"}
        )
        mlpa_returns = raw[raw["TICKER"].eq("MLPA")][["TICKER", "DATE", "PREV_DATE"]].merge(
            mlpa_nav[["TICKER", "DATE", "MLPA_ADJ_NAV", "NAV"]],
            on=["TICKER", "DATE"],
            how="left",
        ).merge(mlpa_prev, on=["TICKER", "PREV_DATE"], how="left")
        mlpa_returns["MLPA_FUND_RETURN"] = (
            mlpa_returns["MLPA_ADJ_NAV"] / mlpa_returns["PREV_MLPA_ADJ_NAV"] - 1.0
        )
        raw = raw.merge(
            mlpa_returns[["TICKER", "DATE", "MLPA_FUND_RETURN"]],
            on=["TICKER", "DATE"],
            how="left",
        )
        raw["FUND_RETURN"] = raw["MLPA_FUND_RETURN"].combine_first(raw["FUND_RETURN"])
        raw.drop(columns=["MLPA_FUND_RETURN"], inplace=True)

    fund_map = _fetch_fund_index_map(conn)
    if not fund_map.empty:
        fund_map["TICKER"] = fund_map["TICKER"].astype(str).str.strip()
        fund_map["INDEX_SYMBOL"] = fund_map["INDEX_SYMBOL"].astype(str).str.strip()
    raw = raw.merge(fund_map, on="TICKER", how="left")

    index_returns = _fetch_index_returns(
        conn,
        raw["INDEX_SYMBOL"].dropna().astype(str).tolist(),
        min(dates),
        max(dates),
    )
    factors = raw.merge(index_returns, on=["DATE", "INDEX_SYMBOL"], how="left")
    factors["REALIZED_TD"] = (
        factors["FUND_RETURN"] - factors["INDEX_RETURN"]
    ) * 10000.0
    index_close = _fetch_index_close(
        conn,
        raw["INDEX_SYMBOL"].dropna().astype(str).tolist(),
        min(dates),
        max(dates),
    )

    accrued = _load_accrued_income_amounts(dates)
    transactions = _load_transaction_amounts(dates)
    if not accrued.empty:
        factors = factors.merge(accrued, on=["TICKER", "DATE"], how="left")
    if not transactions.empty:
        factors = factors.merge(transactions, on=["TICKER", "DATE"], how="left")

    futures_impacts = _load_futures_impacts(
        dates,
        factors[["TICKER", "DATE", "INDEX_RETURN"]],
    )
    if not futures_impacts.empty:
        factors = factors.merge(
            futures_impacts,
            on=["TICKER", "DATE"],
            how="left",
            suffixes=("", "_HOLDINGS"),
        )
    cash_drag_impacts = _load_cash_drag_impacts(
        dates,
        factors[["TICKER", "DATE", "INDEX_RETURN"]],
    )
    if not cash_drag_impacts.empty:
        factors = factors.merge(
            cash_drag_impacts,
            on=["TICKER", "DATE"],
            how="left",
            suffixes=("", "_POSITIONS"),
        )
    position_index_impacts = _load_position_index_impacts(
        dates,
        factors[["TICKER", "DATE", "INDEX_SYMBOL", "INDEX_RETURN", "ASSETS"]],
        index_close,
    )
    if not position_index_impacts.empty:
        factors = factors.merge(
            position_index_impacts,
            on=["TICKER", "DATE"],
            how="left",
            suffixes=("", "_POSITION_INDEX"),
        )

    dollar_cols = [
        "SL_AMOUNT", "FEE_AMOUNT", "WH_AMOUNT", "RECLAIM_AMOUNT_REAL",
        "DIV_ADJ_AMOUNT", "RECLAIM_AMOUNT", "ROC_ADJ_AMOUNT",
        "DIV_ADJ_AMOUNT_TXN", "REALIZED_AMOUNT", "TRADE_AMOUNT",
        "FUTURES_AMOUNT", "INR_TAX_AMOUNT",
    ]
    for col in dollar_cols:
        if col not in factors.columns:
            factors[col] = 0.0
        factors[col] = pd.to_numeric(factors[col], errors="coerce").fillna(0.0)

    # These require security-level index weights/prices. The current local SEI
    # files provide identifiers, weights, prices, and returns, but not the
    # already matched index weight/price lookup fields.
    if "CASH_DRAG" in factors.columns:
        factors["CASH_DRAG"] = pd.to_numeric(
            factors["CASH_DRAG"], errors="coerce"
        ).fillna(0.0)
    else:
        factors["CASH_DRAG"] = 0.0
    if "PX_FV" in factors.columns:
        factors["PX_FV"] = pd.to_numeric(factors["PX_FV"], errors="coerce").fillna(0.0)
    else:
        factors["PX_FV"] = 0.0
    if "ACTIVE_WEIGHT" in factors.columns:
        factors["ACTIVE_WEIGHT"] = pd.to_numeric(
            factors["ACTIVE_WEIGHT"], errors="coerce"
        ).fillna(0.0)
    else:
        factors["ACTIVE_WEIGHT"] = 0.0
    factors["SECURITIES_LENDING"] = _safe_bps(factors["SL_AMOUNT"], factors["ASSETS"])
    factors["RECLAIMS"] = _safe_bps(
        factors["RECLAIM_AMOUNT"]
        + factors["ROC_ADJ_AMOUNT"]
        + factors["RECLAIM_AMOUNT_REAL"],
        factors["ASSETS"],
    )
    factors["DIV_ADJ"] = _safe_bps(
        factors["DIV_ADJ_AMOUNT_TXN"]
        + factors["ROC_ADJ_AMOUNT"]
        + factors["DIV_ADJ_AMOUNT"],
        factors["ASSETS"],
    )
    factors["REALIZED_GAIN_LOSS"] = _safe_bps(
        factors["REALIZED_AMOUNT"], factors["ASSETS"]
    )
    factors["TRANSACTION_COSTS"] = -_safe_bps(
        factors["TRADE_AMOUNT"], factors["ASSETS"]
    )
    factors["WH_DISCREPANCY"] = _safe_bps(factors["WH_AMOUNT"], factors["ASSETS"])
    factors["FEES"] = _safe_bps(factors["FEE_AMOUNT"], factors["ASSETS"])
    futures_from_txn = _safe_bps(factors["FUTURES_AMOUNT"], factors["ASSETS"])
    if "FUTURES" in factors.columns:
        factors["FUTURES"] = pd.to_numeric(
            factors["FUTURES"], errors="coerce"
        ).fillna(futures_from_txn)
    else:
        factors["FUTURES"] = futures_from_txn
    factors["INDIA_TAX"] = _safe_bps(factors["INR_TAX_AMOUNT"], factors["ASSETS"])

    explained_cols = [
        "SECURITIES_LENDING", "RECLAIMS", "REALIZED_GAIN_LOSS",
        "CASH_DRAG", "TRANSACTION_COSTS", "DIV_ADJ", "PX_FV",
        "FEES", "WH_DISCREPANCY", "FUTURES", "ACTIVE_WEIGHT",
        "INDIA_TAX",
    ]
    factors["EXPLAINED_TD"] = factors[explained_cols].sum(axis=1)
    factors["UNEXPLAINED_TD"] = factors["REALIZED_TD"] - factors["EXPLAINED_TD"]
    factors["Explanation"] = factors.apply(_build_explanation, axis=1)

    one_week_rows = []
    expected_dates = {pd.Timestamp(d).normalize() for d in dates}
    for ticker, group in factors.groupby("TICKER"):
        week = group[group["DATE"].isin(expected_dates)].drop_duplicates(
            subset=["DATE"], keep="first"
        )
        week = week.dropna(subset=["REALIZED_TD"])
        if len(week) == len(expected_dates):
            one_week = pd.to_numeric(week["REALIZED_TD"], errors="coerce").sum()
        else:
            one_week = pd.NA
        one_week_rows.append({"TICKER": ticker, "ONE_WEEK_TD": one_week})
    one_week_df = pd.DataFrame(one_week_rows)
    if not one_week_df.empty:
        factors = factors.merge(one_week_df, on="TICKER", how="left")

    for col in ATTRIBUTION_FACTOR_COLUMNS:
        if col not in factors.columns:
            factors[col] = "" if col == "Explanation" else 0.0

    return factors[ATTRIBUTION_FACTOR_COLUMNS].sort_values(
        ["DATE", "TICKER"], ascending=[False, True]
    ).reset_index(drop=True)


def build_tracking_difference_report(attribution_df):
    # type: (pd.DataFrame) -> pd.DataFrame
    """Pivot calculated factors into the report shape expected by the template."""
    if attribution_df.empty:
        return pd.DataFrame(columns=TRACKING_REPORT_COLUMNS)

    attribute_map = _load_attribute_map()
    factors = attribution_df.copy()
    if attribute_map:
        factors = factors[factors["TICKER"].isin(attribute_map.keys())].copy()
    factors = factors[~factors["TICKER"].isin(EXCLUDED_REPORT_TICKERS)].copy()
    factors["DATE"] = pd.to_datetime(factors["DATE"]).dt.normalize()
    dates = sorted(factors["DATE"].dropna().unique(), reverse=True)[:5]

    tracked = sorted(factors["TICKER"].dropna().unique())
    wide = pd.DataFrame({"FUND": tracked})
    for i, dt in enumerate(dates, start=1):
        day = factors[factors["DATE"].eq(dt)][["TICKER", "REALIZED_TD"]].drop_duplicates(
            subset=["TICKER"], keep="first"
        )
        day = day.rename(columns={"TICKER": "FUND", "REALIZED_TD": "T_{}".format(i)})
        wide = wide.merge(day, on="FUND", how="left")
    for col in ["T_1", "T_2", "T_3", "T_4", "T_5"]:
        if col not in wide:
            wide[col] = pd.NA
    td_cols = ["T_1", "T_2", "T_3", "T_4", "T_5"]
    wide["ONE_WEEK"] = wide[td_cols].sum(axis=1, min_count=5)
    wide["ATTRIBUTE"] = wide["FUND"].map(attribute_map).fillna("Other")
    return wide[TRACKING_REPORT_COLUMNS].sort_values(
        ["ATTRIBUTE", "FUND"], ascending=[False, True], na_position="last"
    ).reset_index(drop=True)


def fetch_tracking_difference(conn, asof_date=None):
    # type: (snowflake.connector.SnowflakeConnection, Optional[date]) -> pd.DataFrame
    """Build tracking-difference report without reading Sigma attribution views."""
    attribution_df = fetch_attribution_factors(conn, asof_date=asof_date)
    return build_tracking_difference_report(attribution_df)


# ===========================================================================
# FLAG DETECTION
# ===========================================================================
def detect_flagged_funds(df):
    # type: (pd.DataFrame) -> List[str]
    """Return unique non-null tickers flagged by the Sigma report rule.

    When the workbook/template flag column is available, this mirrors the
    production script and reads column O. For dry-run/fallback DataFrames that
    have not been written into the template yet, it applies the visible Sigma
    formula: latest daily abs(TD) > 3 bps or one-week abs(TD) >= 5 bps.
    """
    if df.empty:
        return []

    ticker_col = df.columns[TICKER_COL_IDX]

    if len(df.columns) >= FLAG_COL_IDX + 1:
        flag_col = df.columns[FLAG_COL_IDX]
        mask = df[flag_col].astype(str).str.strip().str.lower().eq("flag")
        return sorted(df.loc[mask, ticker_col].dropna().astype(str).str.strip().unique().tolist())

    latest_col = "T_1" if "T_1" in df.columns else df.columns[2] if len(df.columns) > 2 else None
    one_week_col = (
        "ONE_WEEK"
        if "ONE_WEEK" in df.columns
        else df.columns[7] if len(df.columns) > 7 else None
    )
    if latest_col is None or one_week_col is None:
        return []

    latest = pd.to_numeric(df[latest_col], errors="coerce")
    one_week = pd.to_numeric(df[one_week_col], errors="coerce")
    has_value = latest.notna() | one_week.notna()
    mask = has_value & (
        latest.abs().gt(3).fillna(False)
        | one_week.abs().ge(5).fillna(False)
    )
    return sorted(df.loc[mask, ticker_col].dropna().astype(str).str.strip().unique().tolist())

def _read_flags_from_workbook(output_path, data_row_count):
    # type: (Path, int) -> List[str]
    """Open the saved workbook via xlwings, let Excel recalculate, then read
    column O (FLAG_COL_IDX) to detect 'Flag' values.  Returns unique tickers
    from column A where column O == 'Flag'.

    This must run *after* the Snowflake data has been written so that any
    formulas in the template that depend on the fresh data have recalculated.
    """
    app = None
    wb = None
    try:
        app = xw.App(visible=False, add_book=False)
        app.display_alerts = False
        app.screen_updating = False

        wb = app.books.open(
            str(output_path), update_links=False, read_only=False
        )
        sheet = wb.sheets["Daily Tracking Difference"]

        # Force a full recalculation so formulas reflect the new data
        wb.api.Application.CalculateFull()
        time.sleep(1)

        last_row = min(2 + data_row_count - 1, sheet.used_range.last_cell.row)
        if last_row < 2:
            wb.close()
            app.quit()
            return []

        # Column A = tickers, Column O = flag column (index 14 -> column 15)
        flag_col_letter = chr(ord("A") + FLAG_COL_IDX)  # 'O'
        tickers = sheet.range("A2:A{}".format(last_row)).value
        flags = sheet.range("{}2:{}{}".format(flag_col_letter, flag_col_letter, last_row)).value

        wb.close()
        wb = None
        app.quit()
        app = None
        time.sleep(1)

        if tickers is None or flags is None:
            return []
        if not isinstance(tickers, list):
            tickers = [tickers]
        if not isinstance(flags, list):
            flags = [flags]

        flagged = []
        for ticker, flag_val in zip(tickers, flags):
            if (flag_val is not None
                    and str(flag_val).strip().lower() == "flag"
                    and ticker is not None):
                flagged.append(str(ticker).strip())
        return sorted(set(flagged))
    except Exception:
        try:
            if wb is not None:
                wb.close()
        except Exception:
            pass
        try:
            if app is not None:
                app.quit()
        except Exception:
            pass
        raise


def _update_run_info_flags(output_path, flagged):
    # type: (Path, List[str]) -> None
    """Reopen the workbook and update the Run Info sheet with the actual
    flagged fund list (which was unknown at initial write time)."""
    app = None
    wb = None
    try:
        app = xw.App(visible=False, add_book=False)
        app.display_alerts = False
        app.screen_updating = False

        wb = app.books.open(
            str(output_path), update_links=False, read_only=False
        )
        sheet_names = [s.name for s in wb.sheets]
        if "Run Info" in sheet_names:
            run_sheet = wb.sheets["Run Info"]
            run_sheet.range("B3").value = ", ".join(flagged)

        wb.save()
        wb.close()
        wb = None
        app.quit()
        app = None
        time.sleep(1)
    except Exception:
        try:
            if wb is not None:
                wb.close()
        except Exception:
            pass
        try:
            if app is not None:
                app.quit()
        except Exception:
            pass
        raise


def _report_business_dates(run_date, count=5):
    # type: (date, int) -> List[datetime]
    """Return the report's displayed business dates, newest first."""
    current = previous_business_day(run_date)
    dates = []
    for _ in range(count):
        dates.append(pd.Timestamp(current).to_pydatetime())
        current = previous_business_day(current)
    return dates


def _apply_tracking_difference_headers(sheet, run_date):
    # type: (xw.Sheet, date) -> None
    """Anchor report date headers to the requested run date, not Excel TODAY()."""
    dates = _report_business_dates(run_date)
    sheet.range("C1:G1").value = dates
    sheet.range("H1").value = "ONE_WEEK"
    sheet.range("I1:M1").value = dates
    sheet.range("N1").value = "ONE_WEEK"


def _apply_tracking_difference_formulas(sheet, rows_written):
    # type: (xw.Sheet, int) -> None
    """Apply display and flag formulas by ticker instead of template row."""
    if rows_written <= 0:
        return

    first_row = 2
    last_row = rows_written + 1
    tickers = _range_values_as_list(sheet.range("A{}:A{}".format(first_row, last_row)).value)
    source_cols = ["C", "D", "E", "F", "G", "H"]
    display_formulas = []
    flag_formulas = []
    rssl_rows = []

    for offset, ticker in enumerate(tickers):
        row = first_row + offset
        decimals = 4 if str(ticker).strip().upper() == "RSSL" else 0
        if decimals == 4:
            rssl_rows.append(row)
        display_formulas.append([
            '=IF({source}{row}="","",ROUND({source}{row},{decimals}))'.format(
                source=source_col,
                row=row,
                decimals=decimals,
            )
            for source_col in source_cols
        ])
        flag_formulas.append([(
            '=IF(AND(C{row}="",H{row}=""),"",'
            'IF(OR(ABS(C{row})>3,ABS(H{row})>=5),"Flag",""))'
        ).format(row=row)])

    display_range = sheet.range("I{}:N{}".format(first_row, last_row))
    display_range.formula = display_formulas
    display_range.number_format = '0 "bps";[Red]-0 "bps";0 "bps"'
    for row in rssl_rows:
        sheet.range("I{}:N{}".format(row, row)).number_format = (
            '0.0000 "bps";[Red]-0.0000 "bps";0.0000 "bps"'
        )

    sheet.range("O{}:O{}".format(first_row, last_row)).formula = flag_formulas



# ===========================================================================
# CSV APPENDER (NON-DESTRUCTIVE)
# ===========================================================================
def append_to_runs_csv(csv_path, flagged_tickers, asof_date):
    # type: (Path, List[str], date) -> Path
    """Append flagged ticker rows to my_runs.csv, preserving existing content.

    Creates the file with headers if it does not exist.  Returns early
    without writing if *flagged_tickers* is empty.
    """
    if not flagged_tickers:
        return csv_path

    date_str = "{}/{}/{}".format(asof_date.month, asof_date.day, asof_date.year)
    new_rows = [{"run_id": "", "fund": t, "asof_date": date_str,
                 "index_date": "", "pro_forma_date": "",
                 "source_report": "Tracking Diff Report"} for t in flagged_tickers]
    new_df = pd.DataFrame(new_rows, columns=MY_RUNS_COLUMNS)

    if csv_path.exists():
        existing = pd.read_csv(csv_path, dtype=str).fillna("")
        combined = pd.concat([existing, new_df], ignore_index=True)
    else:
        combined = new_df

    combined.drop_duplicates(subset=["fund", "asof_date"], keep="first", inplace=True)
    combined.to_csv(csv_path, index=False)
    return csv_path


# ===========================================================================
# COMMENT CARRY-FORWARD
# ===========================================================================
def find_comment_column(sheet):
    # type: (xw.Sheet) -> Optional[str]
    """Scan row 1 of *sheet* for a header containing 'Comment' (case-insensitive).

    Returns the Excel column letter (e.g. 'P') or None if not found.

    Uses the sheet's used_range to determine the true extent of headers,
    rather than end("right") which stops at the first gap in row 1 and
    can miss columns like 'Comment' that sit beyond the contiguous data.
    """
    try:
        last_col = sheet.used_range.last_cell.column
    except Exception:
        last_col = sheet.range("A1").end("right").column
    headers = sheet.range((1, 1), (1, last_col)).value
    if not isinstance(headers, list):
        headers = [headers]
    for idx, h in enumerate(headers):
        if h is not None and "comment" in str(h).strip().lower():
            from xlwings.utils import col_name
            return col_name(idx + 1)
    return None



def _range_values_as_list(values):
    # type: (object) -> List[object]
    """Normalize xlwings range values to a flat list."""
    if values is None:
        return []
    if not isinstance(values, list):
        return [values]
    return values


def _find_comment_column_openpyxl(sheet):
    # type: (object) -> int
    """Return the 1-based Comment column index in an openpyxl worksheet."""
    for cell in sheet[1]:
        if cell.value is not None and "comment" in str(cell.value).strip().lower():
            return cell.column
    return 16


def _infer_report_date_from_path(path):
    # type: (Path) -> Optional[date]
    """Infer the YYYYMMDD report date from a workbook filename."""
    match = re.search(r"Daily_Tracking_Difference_(\d{8})", Path(path).name)
    if not match:
        return None
    try:
        return datetime.strptime(match.group(1), "%Y%m%d").date()
    except ValueError:
        return None


def _parse_comment_date(comment, report_date):
    # type: (object, date) -> Optional[date]
    """Extract a leading m/d date from a comment in the report year."""
    if comment is None or report_date is None:
        return None
    match = COMMENT_DATE_RE.match(str(comment).strip())
    if not match:
        return None
    try:
        parsed = date(report_date.year, int(match.group(1)), int(match.group(2)))
    except ValueError:
        return None
    if parsed > report_date:
        try:
            parsed = date(report_date.year - 1, parsed.month, parsed.day)
        except ValueError:
            return None
    return parsed


def _business_day_age(start_date, end_date):
    # type: (date, date) -> int
    """Count US business days from start_date up to, but not including, end_date."""
    if start_date is None or end_date is None or start_date >= end_date:
        return 0
    end_inclusive = pd.Timestamp(end_date) - pd.Timedelta(days=1)
    if pd.Timestamp(start_date) > end_inclusive:
        return 0
    return len(pd.date_range(start=start_date, end=end_inclusive, freq=US_BD))


def _should_carry_comment(comment, report_date):
    # type: (object, Optional[date]) -> bool
    """Return False for dated comments older than the configured expiry."""
    comment_date = _parse_comment_date(comment, report_date)
    if comment_date is None:
        return True
    return _business_day_age(comment_date, report_date) <= COMMENT_EXPIRY_BD


def _load_current_comments_from_report(prev_report_path, report_date=None):
    # type: (Optional[Path], Optional[date]) -> Dict[str, object]
    """Return current, non-stale comments keyed by FUND ticker."""
    import openpyxl

    if prev_report_path is None:
        return {}

    prev_report_path = Path(prev_report_path)
    if not prev_report_path.exists():
        log.info("No previous report for comment carry-forward: %s", prev_report_path.name)
        return {}

    prev_wb = None
    try:
        prev_wb = openpyxl.load_workbook(str(prev_report_path), data_only=True, read_only=True)
        prev_sheet = (
            prev_wb["Daily Tracking Difference"]
            if "Daily Tracking Difference" in prev_wb.sheetnames
            else prev_wb.worksheets[0]
        )
        prev_comment_col = _find_comment_column_openpyxl(prev_sheet)

        comment_by_ticker = {}
        stale_count = 0
        for row in prev_sheet.iter_rows(min_row=2, max_row=prev_sheet.max_row):
            ticker = row[0].value if row else None
            comment = row[prev_comment_col - 1].value if len(row) >= prev_comment_col else None
            if ticker is None or comment is None:
                continue
            ticker_key = str(ticker).strip().upper()
            comment_text = str(comment).strip()
            if not ticker_key or not comment_text:
                continue
            if _should_carry_comment(comment_text, report_date):
                comment_by_ticker[ticker_key] = comment
            else:
                stale_count += 1

        if stale_count:
            log.info("Skipped %d stale dated comment(s) from %s", stale_count, prev_report_path.name)
        if not comment_by_ticker:
            log.info("No current comments to carry forward from %s", prev_report_path.name)
        return comment_by_ticker
    finally:
        if prev_wb is not None:
            prev_wb.close()


def _carry_forward_comments_openpyxl(prev_report_path, output_path, report_date=None):
    # type: (Path, Path, Optional[date]) -> int
    """Fallback comment carry-forward when Excel COM cannot open a workbook."""
    import openpyxl

    if report_date is None:
        report_date = _infer_report_date_from_path(output_path)

    comment_by_ticker = _load_current_comments_from_report(prev_report_path, report_date)
    if not comment_by_ticker:
        return 0

    today_wb = None
    try:
        today_wb = openpyxl.load_workbook(str(output_path))
        today_sheet = (
            today_wb["Daily Tracking Difference"]
            if "Daily Tracking Difference" in today_wb.sheetnames
            else today_wb.worksheets[0]
        )
        today_comment_col = _find_comment_column_openpyxl(today_sheet)

        carried = 0
        for row in range(2, today_sheet.max_row + 1):
            ticker = today_sheet.cell(row=row, column=1).value
            ticker_key = "" if ticker is None else str(ticker).strip().upper()
            comment = comment_by_ticker.get(ticker_key)
            if comment is not None:
                today_sheet.cell(row=row, column=today_comment_col).value = comment
                carried += 1

        if carried:
            today_wb.save(str(output_path))
        return carried
    finally:
        if today_wb is not None:
            today_wb.close()


def carry_forward_comments(prev_report_path, output_path, comment_col="P", report_date=None):
    # type: (Path, Path, str, Optional[date]) -> int
    """Carry comments from the previous report into today's report by ticker.

    Uses xlwings (Excel COM) to preserve workbook formatting.  The legacy
    script pasted the comment column row-for-row; this version keys comments by
    FUND so exclusions or row-order changes cannot shift comments to the wrong
    ticker.

    Returns the number of non-empty comment cells copied, or 0 on any failure.
    """
    if prev_report_path is None:
        log.info("No previous report for comment carry-forward")
        return 0
    prev_report_path = Path(prev_report_path)
    output_path = Path(output_path)
    if report_date is None:
        report_date = _infer_report_date_from_path(output_path)
    if not prev_report_path.exists():
        log.info("No previous report for comment carry-forward: %s", prev_report_path.name)
        return 0
    if not output_path.exists():
        log.warning("Today's report not found for comment carry-forward: %s", output_path.name)
        return 0

    app = None
    prev_wb = None
    today_wb = None
    try:
        app = xw.App(visible=False, add_book=False)
        app.display_alerts = False
        app.screen_updating = False

        # Read comments from previous report
        prev_wb = app.books.open(
            str(prev_report_path), update_links=False, read_only=True
        )
        prev_sheet = prev_wb.sheets["Daily Tracking Difference"]
        prev_comment_col = find_comment_column(prev_sheet) or comment_col
        prev_last_row = max(2, prev_sheet.used_range.last_cell.row)

        prev_tickers = _range_values_as_list(
            prev_sheet.range("A2:A{}".format(prev_last_row)).value
        )
        prev_comments = _range_values_as_list(
            prev_sheet.range(
                "{}2:{}{}".format(prev_comment_col, prev_comment_col, prev_last_row)
            ).value
        )
        prev_wb.close()
        prev_wb = None

        comment_by_ticker = {}
        stale_count = 0
        for ticker, comment in zip(prev_tickers, prev_comments):
            if ticker is None or comment is None:
                continue
            ticker_key = str(ticker).strip().upper()
            if not ticker_key:
                continue
            comment_text = str(comment).strip()
            if comment_text:
                if _should_carry_comment(comment_text, report_date):
                    comment_by_ticker[ticker_key] = comment
                else:
                    stale_count += 1

        if stale_count:
            log.info("Skipped %d stale dated comment(s) from %s", stale_count, prev_report_path.name)
        if not comment_by_ticker:
            log.info("No current comments to carry forward from %s", prev_report_path.name)
            return 0

        # Write comments into today's report
        today_wb = app.books.open(
            str(output_path), update_links=False, read_only=False
        )
        today_sheet = today_wb.sheets["Daily Tracking Difference"]
        today_comment_col = find_comment_column(today_sheet) or comment_col
        today_last_row = max(2, today_sheet.used_range.last_cell.row)
        today_tickers = _range_values_as_list(
            today_sheet.range("A2:A{}".format(today_last_row)).value
        )

        aligned_comments = []
        for ticker in today_tickers:
            ticker_key = "" if ticker is None else str(ticker).strip().upper()
            aligned_comments.append(comment_by_ticker.get(ticker_key))

        while aligned_comments and aligned_comments[-1] is None:
            aligned_comments.pop()

        if not aligned_comments:
            log.info("No matching comments to carry forward from %s", prev_report_path.name)
            today_wb.close()
            today_wb = None
            app.quit()
            app = None
            return 0

        today_sheet.range(
            "{}2".format(today_comment_col)
        ).options(transpose=True).value = aligned_comments

        today_wb.save()
        today_wb.close()
        today_wb = None
        app.quit()
        app = None
        # Allow COM cleanup
        time.sleep(1)

        carried = sum(1 for c in aligned_comments if c is not None)
        log.info("Carried forward %d comment(s) from %s (column %s)",
                 carried, prev_report_path.name, today_comment_col)
        return carried
    except Exception as exc:
        log.warning("xlwings comment carry-forward failed; trying openpyxl fallback: %s", exc)
        try:
            carried = _carry_forward_comments_openpyxl(prev_report_path, output_path, report_date)
            if carried:
                log.info("Carried forward %d comment(s) from %s with openpyxl fallback",
                         carried, prev_report_path.name)
            return carried
        except Exception as fallback_exc:
            log.warning("Comment carry-forward failed: %s", fallback_exc)
            return 0
    finally:
        try:
            if prev_wb is not None:
                prev_wb.close()
        except Exception:
            pass
        try:
            if today_wb is not None:
                today_wb.close()
        except Exception:
            pass
        try:
            if app is not None:
                app.quit()
        except Exception:
            pass



# ===========================================================================
# EXCEL WRITER
# ===========================================================================
def write_tracking_difference_workbook(
    template_path,
    output_path,
    df,
    run_info,
    attribution_df=None,
    comments_by_ticker=None,
    run_date=None,
):
    # type: (Path, Path, pd.DataFrame, dict, Optional[pd.DataFrame], Optional[Dict[str, object]], Optional[date]) -> dict
    """Open template, write data at A2 (no headers), write attribution data
    to Attribution sheet at A1 (with headers), write Run Info sheet,
    SaveAs to output_path.

    Returns dict with 'rows_written' count.  Ensures Excel is closed in
    all code-paths to prevent orphan processes.
    """
    output_path.parent.mkdir(parents=True, exist_ok=True)
    app = None
    wb = None
    try:
        app = xw.App(visible=True, add_book=False)
        app.display_alerts = False
        app.screen_updating = False
        try:
            app.api.WindowState = -4140  # xlMinimized
        except Exception:
            pass

        wb = app.books.open(
            str(template_path), update_links=False, read_only=False
        )

        # Write data to the Daily Tracking Difference sheet (by name, never index)
        data_sheet = wb.sheets["Daily Tracking Difference"]
        if run_date is not None:
            _apply_tracking_difference_headers(data_sheet, run_date)

        # Write DataFrame at A2 WITHOUT headers (data only, no index)
        data_sheet.range(DATA_START_CELL).options(index=False, header=False).value = df
        rows_written = len(df)
        _apply_tracking_difference_formulas(data_sheet, rows_written)

        if comments_by_ticker:
            comment_col = find_comment_column(data_sheet) or "P"
            comments = []
            for ticker in df.iloc[:, TICKER_COL_IDX].tolist():
                ticker_key = "" if ticker is None else str(ticker).strip().upper()
                comments.append(comments_by_ticker.get(ticker_key))
            data_sheet.range("{}2".format(comment_col)).options(transpose=True).value = comments

        # Write attribution data to Attribution sheet (A1, with headers)
        if attribution_df is not None:
            attr_sheet = wb.sheets[ATTRIBUTION_SHEET_NAME]
            attr_sheet.range(ATTRIBUTION_START_CELL).options(index=False, header=True).value = attribution_df

            # Format columns D:S to 2 decimal places (row 2 to last data row)
            attr_last_row = len(attribution_df) + 1  # +1 for header row
            attr_sheet.range("D2:S{}".format(attr_last_row)).number_format = (
                "0.00;[Red]-0.00;0.00"
            )

        # Write Run Info sheet
        sheet_names = [s.name for s in wb.sheets]
        if "Run Info" in sheet_names:
            run_sheet = wb.sheets["Run Info"]
        else:
            run_sheet = wb.sheets.add("Run Info")
        run_sheet.range("A1").value = "run_date"
        run_sheet.range("B1").value = run_info.get("run_date", "")
        run_sheet.range("A2").value = "total_funds"
        run_sheet.range("B2").value = run_info.get("total_funds", 0)
        run_sheet.range("A3").value = "flagged_funds"
        run_sheet.range("B3").value = ", ".join(run_info.get("flagged_funds", []))
        run_sheet.range("A4").value = "rows_written"
        run_sheet.range("B4").value = rows_written
        run_sheet.range("A5").value = "errors"
        run_sheet.range("B5").value = "; ".join(run_info.get("errors", []))
        run_sheet.range("A6").value = "generated_utc"
        run_sheet.range("B6").value = datetime.now(timezone.utc).strftime(
            "%Y-%m-%d %H:%M:%S"
        )

        # SaveAs to dated output path (.xlsx = FileFormat 51)
        wb.api.SaveAs(
            str(output_path), FileFormat=51, CreateBackup=False
        )
        time.sleep(0.5)
        wb.close()
        wb = None
        app.quit()
        app = None
        # Allow Windows COM cleanup to release file locks before archive step
        time.sleep(3)

        return {"rows_written": rows_written}
    except Exception:
        try:
            if wb is not None:
                wb.close()
        except Exception:
            pass
        try:
            if app is not None:
                app.quit()
        except Exception:
            pass
        raise

# ---------------------------------------------------------------------------
# Previous report locator (for comment carry-forward)
# ---------------------------------------------------------------------------

def _tracking_report_date(path):
    # type: (Path) -> Optional[str]
    """Return YYYYMMDD from a Daily Tracking Difference workbook name."""
    match = re.search(r"Daily_Tracking_Difference_(\d{8})", Path(path).name)
    return match.group(1) if match else None


def _find_prev_report_for_comments(output_dir, archive_dir, today):
    # type: (Path, Path, date) -> Optional[Path]
    """Locate the best previous report to pull comments from.

    1. Check local, archive, and official output folders for previous BD.
    2. If not found, use the most recent older dated file from those folders.

    Returns a Path or None if no candidate exists.
    """
    prev_bd = previous_business_day(today)
    prev_filename = "Daily_Tracking_Difference_{}.xlsx".format(prev_bd.strftime("%Y%m%d"))

    search_dirs = [Path(output_dir), Path(archive_dir), OFFICIAL_OUTPUT_DIR]
    for folder in search_dirs:
        try:
            prev_path = folder / prev_filename
            if prev_path.exists():
                return prev_path
        except OSError:
            continue

    today_key = today.strftime("%Y%m%d")
    candidates = []
    for folder in search_dirs:
        try:
            if not folder.exists():
                continue
            for path in folder.glob("Daily_Tracking_Difference_*.xlsx"):
                key = _tracking_report_date(path)
                if key and key < today_key:
                    candidates.append(path)
        except OSError:
            continue

    if candidates:
        candidates.sort(
            key=lambda p: (
                _tracking_report_date(p) or "",
                1 if "sigma" in p.name.lower() else 0,
                p.stat().st_mtime,
            ),
            reverse=True,
        )
        log.info("Previous BD file not found; using most recent prior report: %s", candidates[0].name)
        return candidates[0]

    return None


# ---------------------------------------------------------------------------
# File archival
# ---------------------------------------------------------------------------

def archive_previous_bd_file(output_dir, archive_dir, today):
    # type: (Path, Path, date) -> Optional[Path]
    """Find previous BD's Daily_Tracking_Difference_YYYYMMDD.xlsx and move to archive.

    Returns the destination Path if the file was archived, or None if no
    previous business-day file was found.  Retries up to 3 times with a
    short delay to handle Windows file-lock release after Excel COM cleanup.
    """
    prev_bd = previous_business_day(today)
    prev_filename = "Daily_Tracking_Difference_{}.xlsx".format(prev_bd.strftime("%Y%m%d"))
    prev_path = output_dir / prev_filename

    if not prev_path.exists():
        log.info("No previous BD file found: %s. Skipping archive.", prev_filename)
        return None

    archive_dir.mkdir(parents=True, exist_ok=True)
    dest = archive_dir / prev_filename

    for attempt in range(3):
        try:
            shutil.move(str(prev_path), str(dest))
            log.info("Archived previous BD file: %s", prev_filename)
            return dest
        except PermissionError:
            if attempt < 2:
                log.info("File locked, retrying archive in 3s (attempt %d/3)...", attempt + 1)
                time.sleep(3)
            else:
                raise

# ---------------------------------------------------------------------------
# Run orchestrator / CLI
# ---------------------------------------------------------------------------

def main(run_date=None, dry_run=False, output_path=None):
    # type: (Optional[str], bool, Optional[str]) -> int
    """Orchestrate: fetch -> write Excel -> detect flags (post-recalc) -> append CSV -> archive.
    Returns exit code (0 = success, 1 = critical failure).

    Parameters can be passed directly when called from a master script,
    or parsed from CLI args when run standalone.
    """
    if run_date is None and dry_run is False and __name__ == "__main__":
        parser = argparse.ArgumentParser(
            description="Tracking Difference Automation - daily report generation"
        )
        parser.add_argument(
            "--date",
            type=str,
            default=None,
            help="Override run date in YYYY-MM-DD format (default: today)",
        )
        parser.add_argument(
            "--dry-run",
            action="store_true",
            default=False,
            help="Fetch and detect flags only; skip CSV, Excel, and archive steps",
        )
        parser.add_argument(
            "--output",
            type=str,
            default=None,
            help="Optional output workbook path (default: dated workbook in this folder)",
        )
        args = parser.parse_args()
        run_date = args.date
        dry_run = args.dry_run
        output_path = args.output

    t0 = time.perf_counter()
    errors = []  # type: List[str]

    if run_date:
        try:
            today = datetime.strptime(run_date, "%Y-%m-%d").date()
        except ValueError:
            print("[FAIL] Invalid --date format. Expected YYYY-MM-DD, got: {}".format(run_date))
            return 1
    else:
        today = date.today()

    asof_date = previous_business_day(today)
    OUTPUT_PATH = (
        Path(output_path)
        if output_path
        else OUTPUT_DIR / "Daily_Tracking_Difference_{}.xlsx".format(today.strftime("%Y%m%d"))
    )

    # --- Step 1: Build data from raw files and Snowflake/Bloomberg references ---
    conn = None
    try:
        try:
            conn = connect_snowflake(KEY_PATH)
            print("[OK] Snowflake connected for index values")
        except Exception as e:
            print("[WARN] Snowflake unavailable for index values; using Bloomberg fallback: {}".format(e))
            conn = None

        attribution_df = fetch_attribution_factors(conn, asof_date=asof_date)
        print("[OK] Built {} attribution factor rows for {}".format(
            len(attribution_df), asof_date
        ))
        df = build_tracking_difference_report(attribution_df)
        print("[OK] Built {} tracking-difference report rows".format(len(df)))
    except Exception as e:
        errors.append("No-Sigma attribution build failed: {}".format(e))
        print("[FAIL] {}".format(errors[-1]))
        return 1
    finally:
        if conn:
            conn.close()

    # If dry-run, skip CSV, Excel, and archive steps
    if dry_run:
        # Detect flags from raw DataFrame for dry-run summary only
        flagged = detect_flagged_funds(df)
        elapsed = time.perf_counter() - t0
        print("")
        print("=" * 50)
        print("Tracking Difference Automation Complete (dry-run)")
        print("  Date: {}".format(today))
        print("  Rows: {}".format(len(df)))
        print("  Flagged: {}".format(len(flagged)))
        print("  Elapsed: {:.1f}s".format(elapsed))
        print("=" * 50)
        return 0

    # --- Step 2: Write Excel report ---
    prev_report = _find_prev_report_for_comments(OUTPUT_DIR, ARCHIVE_DIR, today)

    # Compute total_funds from column 0 (ticker column)
    if len(df.columns) > TICKER_COL_IDX:
        ticker_col = df.columns[TICKER_COL_IDX]
        total_funds = len(df[ticker_col].dropna().unique())
    else:
        total_funds = 0

    flagged = detect_flagged_funds(df)
    comment_by_ticker = (
        _load_current_comments_from_report(prev_report, today)
        if prev_report is not None
        else {}
    )
    carried_comments = 0
    if comment_by_ticker and len(df.columns) > TICKER_COL_IDX:
        carried_comments = sum(
            1
            for ticker in df.iloc[:, TICKER_COL_IDX].tolist()
            if str(ticker).strip().upper() in comment_by_ticker
        )

    # Write workbook with comments and Run Info in one Excel pass.
    run_info = {
        "run_date": today.strftime("%Y-%m-%d"),
        "total_funds": total_funds,
        "flagged_funds": flagged,
        "errors": errors,
    }
    try:
        counts = write_tracking_difference_workbook(
            TEMPLATE,
            OUTPUT_PATH,
            df,
            run_info,
            attribution_df=attribution_df,
            comments_by_ticker=comment_by_ticker,
            run_date=today,
        )
        print("[OK] Wrote {} rows -> {}".format(counts["rows_written"], OUTPUT_PATH.name))
    except Exception as e:
        errors.append("Excel write failed: {}".format(e))
        print("[FAIL] {}".format(errors[-1]))
        return 1

    if carried_comments:
        print("[OK] Carried forward {} comment(s) from {}".format(carried_comments, prev_report.name))
    else:
        print("[INFO] No comments to carry forward")
    print("[INFO] Flagged funds: {}".format(flagged if flagged else "None"))

    # --- Step 4: Append to my_runs.csv ---
    try:
        if flagged:
            append_to_runs_csv(CSV_PATH, flagged, today)
            print("[OK] my_runs.csv appended with {} flagged ticker(s)".format(len(flagged)))
        else:
            print("[INFO] No flagged tickers to append to my_runs.csv")
    except Exception as e:
        errors.append("CSV append failed: {}".format(e))
        print("[WARN] {}".format(errors[-1]))

    # --- Step 5: Archive previous BD file ---
    try:
        archived = archive_previous_bd_file(OUTPUT_DIR, ARCHIVE_DIR, today)
        if archived:
            print("[OK] Archived previous BD file -> {}".format(archived.name))
        else:
            print("[INFO] No previous BD file to archive")
    except Exception as e:
        errors.append("Archive failed: {}".format(e))
        print("[WARN] {}".format(errors[-1]))

    # --- Summary ---
    elapsed = time.perf_counter() - t0
    print("")
    print("=" * 50)
    print("Tracking Difference Automation Complete")
    print("  Date: {}".format(today))
    print("  Rows: {}".format(len(df)))
    print("  Flagged: {}".format(len(flagged)))
    print("  Errors: {}".format(len(errors)))
    print("  Elapsed: {:.1f}s".format(elapsed))
    print("=" * 50)

    return 1 if errors else 0


if __name__ == "__main__":
    sys.exit(main())
