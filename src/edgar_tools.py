from __future__ import annotations

import os
from datetime import datetime
from typing import List, Optional

import logging
import pandas as pd
from edgar import Company, set_identity

from desired_columns import DESIRED_COLUMNS
from custom_logs import log_calls


@log_calls(level=logging.DEBUG, message="Ensuring safe columns", include_args=True, include_result=True, timeit=True)
def _safe_columns(existing_columns: List[str], candidates: Optional[List[str]] = None) -> List[str]:
    """Return only the columns that actually exist in the dataframe.

    This makes the script resilient to changes in the EDGAR schema or
    variations across different Form 4 filings.
    """
    cols = candidates if candidates is not None else DESIRED_COLUMNS
    return [c for c in cols if c in existing_columns]


@log_calls(level=logging.DEBUG, message="Mapping side from code", include_args=True, include_result=True, timeit=True)
def _map_side_from_code(code: Optional[str]) -> Optional[str]:
    """Map Form 4 transaction code to a human-friendly side/description.

    Common codes:
      - P: Purchase (buy)
      - S: Sale
      - M: Option exercise/conversion
      - A: Grant, award, or other acquisition
      - D: Disposition (other than sale)
      - F: Payment of exercise price or tax liability by delivering or withholding securities
      - G: Gift
      - C: Conversion of derivative security
      - X: Exercise of derivative security
    """
    if code is None:
        return None
    mapping = {
        "P": "Purchase",
        "S": "Sale",
        "M": "Option Exercise/Conversion",
        "A": "Grant/Acquisition",
        "D": "Disposition",
        "F": "Tax/Exercise Payment",
        "G": "Gift",
        "C": "Conversion",
        "X": "Derivative Exercise",
    }
    return mapping.get(str(code).strip().upper(), code)

@log_calls(level=logging.DEBUG, message="Setting EDGAR identity: %s", include_args=True, include_result=True, timeit=True)
def _set_identity(identity_email: Optional[str] = "carlos-jimenezmtz@hotmail.com"):
    if identity_email:
        set_identity(identity_email)

@log_calls(level=logging.DEBUG, message="Ensuring output path", include_args=True, include_result=True, timeit=True)
def _ensure_output_path(output_path: Optional[str] = None):
    if output_path is None:
        pr = os.path.dirname(os.path.dirname(__file__))
        dd = os.path.join(pr, "docs")
        os.makedirs(dd, exist_ok=True)
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        output_path = os.path.normpath(
            os.path.join(dd, f"nvda_insider_trades_{timestamp}.xlsx"))
    return output_path

@log_calls(level=logging.DEBUG, message="Ensuring debug dump CSV path", include_args=True, include_result=True, timeit=True)
def _ensure_debug_dump_csv(debug_dump_csv: Optional[str] = None):
    if debug_dump_csv is None:
        pr = os.path.dirname(os.path.dirname(__file__))
        dd = os.path.join(pr, "docs")
        os.makedirs(dd, exist_ok=True)
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        debug_dump_csv = os.path.normpath(os.path.join(dd, f"nvda_insider_trades_raw_{timestamp}.csv"))
    return debug_dump_csv

@log_calls(level=logging.DEBUG, message="Fetching company data for %s", include_args=True, include_result=True, timeit=True)
def _get_company(company_ticker: str):
    company = Company(company_ticker)
    return company

@log_calls(level=logging.DEBUG, message="Fetching up to %d Form 4 filings for %s", include_args=True, include_result=True, timeit=True)
def _get_filings(company: Company, max_filings: int):
    filings = company.get_filings(form="4").head(max_filings)
    return filings

@log_calls(level=logging.DEBUG, message="Parsing filing %s", include_args=True, include_result=True, timeit=True)
def _parse_filing(filing: pd.DataFrame):
    obj = filing.obj()
    return obj.to_dataframe()

@log_calls(level=logging.DEBUG, message="Computing 'estimatedTransactionValue' where possible", include_args=True, include_result=True, timeit=True)
def estimated_transaction_value(selected_df: pd.DataFrame):
    shares_col = "transactionAmounts.shares"
    price_col = "transactionAmounts.pricePerShare"
    value_col = "transactionAmounts.transactionValue"
    if shares_col in selected_df.columns and price_col in selected_df.columns:
        with pd.option_context("mode.use_inf_as_na", True):
            shares = pd.to_numeric(selected_df[shares_col], errors="coerce")
            price = pd.to_numeric(selected_df[price_col], errors="coerce")
            calculated_value = shares * price
            if value_col in selected_df.columns:
                selected_df["estimatedTransactionValue"] = selected_df[value_col].where(
                    pd.to_numeric(selected_df[value_col], errors="coerce").notna(),
                    calculated_value,
                )
            else:
                selected_df["estimatedTransactionValue"] = calculated_value
    return selected_df

@log_calls(level=logging.DEBUG, message="Sorting by transaction date", include_args=True, include_result=True, timeit=True)
def sort_by_transaction_date(selected_df: pd.DataFrame):
    candidates = ['transactionDate', 'transactionDate.value', 'TransactionDate', 'date']
    present = _safe_columns(list(selected_df.columns), candidates)
    if not present:
        return selected_df

    date_col = present[0]
    tx = pd.to_datetime(selected_df[date_col], errors='coerce')
    if tx.notna().any():
        return (
            selected_df
            .assign(_tx=tx)
            .sort_values('_tx', ascending=False)
            .drop(columns=['_tx'])
        )
    return selected_df

@log_calls(level=logging.DEBUG, message="Summary by owner", include_args=True, include_result=True, timeit=True)
def summary_by_owner(selected_df: pd.DataFrame):
    # Determine grouping fields safely
    group_fields: List[str] = []
    if "reportingOwner.name" in selected_df.columns:
        group_fields.append("reportingOwner.name")
    if "side" in selected_df.columns:
        group_fields.append("side")

    # Determine shares column safely
    shares_candidates = [
        "transactionAmounts.shares",
        "transactionAmounts.shares.value",
        "shares",
    ]
    shares_present = _safe_columns(list(selected_df.columns), shares_candidates)
    shares_col = shares_present[0] if shares_present else None

    if not group_fields or not shares_col:
        return pd.DataFrame()

    summary_df = (
        selected_df.groupby(group_fields)[shares_col]
        .sum()
        .reset_index(name="totalShares")
        .sort_values("totalShares", ascending=False)
    )
    return summary_df

@log_calls(level=logging.DEBUG, message="Writing Excel file to: %s using engine: %s", include_args=True, include_result=True, timeit=True)
def write_excel(selected_df: pd.DataFrame, summary_df: pd.DataFrame, output_path: str):
    # If the requested path is a CSV, write CSV directly and return
    ext = os.path.splitext(output_path)[1].lower()
    if ext == ".csv":
        selected_df.to_csv(output_path, index=False)
        return output_path

    wrote_excel = False
    for engine in ("openpyxl", "xlsxwriter", None):
        try:
            with pd.ExcelWriter(output_path, engine=engine) as writer:
                selected_df.to_excel(writer, sheet_name="insider_trades", index=False)
                if not summary_df.empty:
                    summary_df.to_excel(writer, sheet_name="summary_by_owner", index=False)
            wrote_excel = True
            break
        except (ModuleNotFoundError, ImportError, OSError, PermissionError, ValueError) as e:
            raise Exception(f"Failed to write Excel file to {output_path} using engine {engine or 'auto'}: {e}")
    if not wrote_excel:
        fallback_csv = os.path.splitext(output_path)[0] + ".csv"
        selected_df.to_csv(fallback_csv, index=False)
        output_path = fallback_csv
    return output_path

def get_insider_trades(
    company_ticker: str = "NVDA",
    output_path: Optional[str] = None,
    max_filings: int = 100,
    debug_dump_csv: Optional[str] = None,
    identity_email: Optional[str] = "carlos-jimenezmtz@hotmail.com",
) -> str:
    """Fetch recent NVIDIA (NVDA) Form 4 insider trades and export to Excel.

    - Collects up to max_filings recent Form 4 filings.
    - Normalizes and selects the most relevant insider trading fields.
    - Adds helpful derived fields such as a human-readable transaction side
      and an estimated transaction value when price and shares are present.
    - Writes the results to an Excel workbook.

    Returns the path to the written Excel file.
    """

    # Ensure we have an output path; default into docs/ with a timestamped filename.
    output_path = _ensure_output_path(output_path)

    # Fetch recent Form 4 filings for NVDA using the edgar library.
    # We use head(max_filings) to keep runtime and file size reasonable.
    # Respect optional identity override for EDGAR requests.
    _set_identity(identity_email)

    company = _get_company(company_ticker)
    filings = _get_filings(company, max_filings)

    # Convert every filing to a normalized dataframe and concatenate.
    # Some filings may fail to parse into a dataframe; we handle that gracefully.
    filing_frames = [_parse_filing(f) for f in filings]
    all_filings_df = pd.concat(filing_frames, ignore_index=True)

    selected_columns = _safe_columns(list(all_filings_df.columns))
    selected_df = all_filings_df[selected_columns].copy()
    missing_cols = [c for c in DESIRED_COLUMNS if c not in selected_columns]
    
    # If our desired selection yields no columns, fall back to all available columns
    if selected_df.shape[1] == 0 and not all_filings_df.empty:
        selected_df = all_filings_df.copy()

    # Derived, human-friendly fields
    if "transactionCoding.code" in selected_df.columns:
        selected_df["side"] = selected_df["transactionCoding.code"].apply(_map_side_from_code)

    # Estimated transaction value when possible
    # We avoid raising on conversion errors and prefer NaN for robustness.
    selected_df = estimated_transaction_value(selected_df)
    selected_df = sort_by_transaction_date(selected_df)

    # Build a simple summary for quick insight: total shares by reporting owner and side
    summary_df = summary_by_owner(selected_df)

    # Optional: dump the full selected dataframe to CSV for debugging
    _ensure_debug_dump_csv(debug_dump_csv)
    selected_df.to_csv(debug_dump_csv, index=False)

    # Write to Excel with engine fallback. If all engines fail, write a CSV fallback.
    output_path = write_excel(selected_df, summary_df, output_path)

    return output_path


if __name__ == "__main__":
    # Configure console + file logging for step-by-step visibility when running as a script.
    project_root = os.path.dirname(os.path.dirname(__file__))
    logs_dir = os.path.join(project_root, "logs")
    os.makedirs(logs_dir, exist_ok=True)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    log_file_path = os.path.join(logs_dir, f"nvda_form4_{ts}.log")

    root_logger = logging.getLogger()
    root_logger.handlers.clear()
    root_logger.setLevel(logging.DEBUG)
    formatter = logging.Formatter("%(asctime)s | %(levelname)s | %(message)s")

    console_handler = logging.StreamHandler()
    console_handler.setLevel(logging.INFO)
    console_handler.setFormatter(formatter)
    root_logger.addHandler(console_handler)

    file_handler = logging.FileHandler(log_file_path, encoding="utf-8")
    file_handler.setLevel(logging.DEBUG)
    file_handler.setFormatter(formatter)
    root_logger.addHandler(file_handler)

    # Prepare a debug CSV path for raw inspection alongside the Excel output.
    docs_dir = os.path.join(project_root, "docs")
    os.makedirs(docs_dir, exist_ok=True)
    debug_csv_path = os.path.join(docs_dir, f"nvda_insider_trades_raw_{ts}.csv")

    # When executed directly, generate an Excel (or CSV fallback) in docs/ with recent insider trades.
    path = get_insider_trades(
        company_ticker="NVDA",
        output_path=os.path.join(docs_dir, f"nvda_insider_trades_{ts}.xlsx"),
        debug_dump_csv=debug_csv_path,
        identity_email="carlos-jimenezmtz@hotmail.com",
    )
    print(f"Insider trades exported to: {path}\nLogs written to: {log_file_path}")
