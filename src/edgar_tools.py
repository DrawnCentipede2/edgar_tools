from __future__ import annotations

import os
from datetime import datetime
from typing import List, Optional

import logging
import pandas as pd
from edgar import Company, set_identity


def _safe_columns(existing_columns: List[str], desired_columns: List[str]) -> List[str]:
    """Return only the columns that actually exist in the dataframe.

    This makes the script resilient to changes in the EDGAR schema or
    variations across different Form 4 filings.
    """
    return [c for c in desired_columns if c in existing_columns]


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


def export_nvidia_insider_trades_to_excel(
    output_path: Optional[str] = None,
    max_filings: int = 100,
    verbose: bool = True,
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
    logger = logging.getLogger(__name__)
    if verbose:
        logger.info("Starting export of NVDA Form 4 insider trades")

    # Ensure we have an output path; default into docs/ with a timestamped filename.
    if output_path is None:
        pr = os.path.dirname(os.path.dirname(__file__))
        dd = os.path.join(pr, "docs")
        os.makedirs(dd, exist_ok=True)
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        output_path = os.path.normpath(
            os.path.join(
                dd,
                f"nvda_insider_trades_{timestamp}.xlsx",
            )
        )
    if verbose:
        logger.info("Output will be written to: %s", output_path)

    # Fetch recent Form 4 filings for NVDA using the edgar library.
    # We use head(max_filings) to keep runtime and file size reasonable.
    # Respect optional identity override for EDGAR requests.
    if identity_email:
        if verbose:
            logger.info("Setting EDGAR identity: %s", identity_email)
        set_identity(identity_email)
    else:
        # Keep user's current identity setting if present in the codebase
        try:
            set_identity("carlos-jimenezmtz@hotmail.com")
            if verbose:
                logger.info("Using default EDGAR identity from script")
        except (RuntimeError, ValueError):
            if verbose:
                logger.warning("Failed to set EDGAR identity; proceeding without")
            
    # Identity is recommended by edgar library but not mandatory for basic usage
    company = Company("NVDA")
    if verbose:
        logger.info("Fetching up to %d Form 4 filings for NVDA", max_filings)
    filings = company.get_filings(form="4").head(max_filings)
    if verbose:
        try:
            logger.info("Retrieved filings count: %d", len(filings))
        except (TypeError, AttributeError):
            logger.info("Retrieved filings object without len(); proceeding")

    # Convert every filing to a normalized dataframe and concatenate.
    # Some filings may fail to parse into a dataframe; we handle that gracefully.
    filing_frames: List[pd.DataFrame] = []
    for idx, f in enumerate(filings):
        if verbose:
            acc_num = getattr(f, "accession_number", None)
            form = getattr(f, "form", None)
            logger.info("Parsing filing %s | index=%s | form=%s", acc_num or "<unknown>", idx, form or "<unknown>")
        try:
            obj = f.obj()
            if verbose:
                logger.info("Created filing obj: %s", type(obj).__name__)
            filing_df = obj.to_dataframe()
            if isinstance(filing_df, pd.DataFrame) and not filing_df.empty:
                filing_frames.append(filing_df)
                if verbose:
                    logger.info("Filing dataframe shape: %s", tuple(filing_df.shape))
            else:
                if verbose:
                    logger.info("Filing dataframe empty or not a DataFrame; skipping")
        except (AttributeError, KeyError, TypeError, ValueError):
            # Skip any filing that cannot be represented as a DataFrame due to
            # missing fields, unexpected types, or parse errors.
            if verbose:
                logger.warning("Failed to parse filing at index %s; skipping", idx)
            continue
    if not filing_frames:
        # If nothing parsed, create an empty Excel file with a helpful note.
        if verbose:
            logger.warning("No filings produced dataframes; writing an empty sheet")
        empty_df = pd.DataFrame({"message": ["No Form 4 data available or parseable at this time."]})
        empty_df.to_excel(output_path, index=False)
        return output_path

    all_filings_df = pd.concat(filing_frames, ignore_index=True)
    if verbose:
        logger.info("Concatenated dataframe shape: %s", tuple(all_filings_df.shape))
        logger.info("Concatenated columns: %s", list(all_filings_df.columns)[:20])
        try:
            logger.info("Sample rows:\n%s", all_filings_df.head(3).to_string(index=False))
        except (RuntimeError, ValueError):
            # Sampling/logging is non-critical
            pass

    # Columns that are typically most relevant to insider trading analysis.
    desired_columns = [
        # Who reported and their relationship to the issuer
    "reportingOwner.name",
        "reportingOwner.relationship.isDirector",
    "reportingOwner.relationship.isOfficer",
        "reportingOwner.relationship.officerTitle",
        "reportingOwner.relationship.isTenPercentOwner",

        # What security and when
        "securityTitle",
    "transactionDate",
    "transactionCoding.code",
        "transactionCoding.transactionFormType",

        # How many shares and at what price
    "transactionAmounts.shares",
    "transactionAmounts.pricePerShare",
        "transactionAmounts.transactionValue",

        # Holdings after the transaction
    "postTransactionAmounts.sharesOwnedFollowingTransaction",

        # Ownership nature
        "ownershipNature.directOrIndirectOwnership",

        # Free-form context
        "footnotes.text",
    ]

    selected_columns = _safe_columns(list(all_filings_df.columns), desired_columns)
    selected_df = all_filings_df[selected_columns].copy()
    if verbose:
        missing_cols = [c for c in desired_columns if c not in selected_columns]
        logger.info("Selected %d/%d desired columns", len(selected_columns), len(desired_columns))
        if missing_cols:
            logger.info("Missing desired columns (first 10): %s", missing_cols[:10])
        logger.info("Selected dataframe shape: %s", tuple(selected_df.shape))

    # If our desired selection yields no columns, fall back to all available columns
    if selected_df.shape[1] == 0 and not all_filings_df.empty:
        if verbose:
            logger.warning("Desired columns unavailable; falling back to all columns from filings dataframe")
        selected_df = all_filings_df.copy()

    # Derived, human-friendly fields
    if "transactionCoding.code" in selected_df.columns:
        selected_df["side"] = selected_df["transactionCoding.code"].apply(_map_side_from_code)
        if verbose:
            logger.info("Added 'side' column from transaction code")

    # Estimated transaction value when possible
    # We avoid raising on conversion errors and prefer NaN for robustness.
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
        if verbose:
            logger.info("Computed 'estimatedTransactionValue' where possible")

    # Sort newest first when transactionDate is present
    if "transactionDate" in selected_df.columns:
        selected_df["transactionDate"] = pd.to_datetime(selected_df["transactionDate"], errors="coerce")
        selected_df = selected_df.sort_values("transactionDate", ascending=False)
        if verbose:
            logger.info("Sorted by transactionDate descending")

    # Build a simple summary for quick insight: total shares by reporting owner and side
    summary_df = pd.DataFrame()
    if "reportingOwner.name" in selected_df.columns and shares_col in selected_df.columns:
        group_fields = ["reportingOwner.name"]
        if "side" in selected_df.columns:
            group_fields.append("side")
        try:
            summary_df = (
                selected_df.groupby(group_fields)[shares_col]
                .sum()
                .reset_index(name="totalShares")
                .sort_values("totalShares", ascending=False)
            )
        except (KeyError, TypeError, ValueError):
            summary_df = pd.DataFrame()
        if verbose:
            logger.info("Summary_by_owner rows: %d", 0 if summary_df is None else len(summary_df))

    # Optional: dump the full selected dataframe to CSV for debugging
    if debug_dump_csv:
        try:
            selected_df.to_csv(debug_dump_csv, index=False)
            if verbose:
                logger.info("Wrote debug CSV: %s", debug_dump_csv)
        except (OSError, PermissionError, ValueError):
            if verbose:
                logger.warning("Failed to write debug CSV: %s", debug_dump_csv)

    # Write to Excel with engine fallback. If all engines fail, write a CSV fallback.
    wrote_excel = False
    # no need to keep the last error object; we log per-attempt failures
    for engine in ("openpyxl", "xlsxwriter", None):
        try:
            if verbose:
                logger.info(
                    "Writing Excel file to: %s using engine: %s",
                    output_path,
                    engine or "auto",
                )
            if engine is None:
                with pd.ExcelWriter(output_path) as writer:
                    selected_df.to_excel(writer, sheet_name="insider_trades", index=False)
                    if not summary_df.empty:
                        summary_df.to_excel(writer, sheet_name="summary_by_owner", index=False)
            else:
                with pd.ExcelWriter(output_path, engine=engine) as writer:
                    selected_df.to_excel(writer, sheet_name="insider_trades", index=False)
                    if not summary_df.empty:
                        summary_df.to_excel(writer, sheet_name="summary_by_owner", index=False)
            wrote_excel = True
            break
        except (ModuleNotFoundError, ImportError, OSError, PermissionError, ValueError) as e:
            if verbose:
                logger.warning("Excel write attempt failed with engine %s: %s", engine or "auto", str(e))

    if not wrote_excel:
        # As a fallback (e.g., no Excel engines available), write CSV next to the intended Excel file
        fallback_csv = os.path.splitext(output_path)[0] + ".csv"
        selected_df.to_csv(fallback_csv, index=False)
        output_path = fallback_csv
        if verbose:
            logger.warning("Excel write failed after all attempts; wrote CSV fallback: %s", output_path)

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
    root_logger.setLevel(logging.INFO)
    formatter = logging.Formatter("%(asctime)s | %(levelname)s | %(message)s")

    console_handler = logging.StreamHandler()
    console_handler.setLevel(logging.INFO)
    console_handler.setFormatter(formatter)
    root_logger.addHandler(console_handler)

    file_handler = logging.FileHandler(log_file_path, encoding="utf-8")
    file_handler.setLevel(logging.INFO)
    file_handler.setFormatter(formatter)
    root_logger.addHandler(file_handler)

    # Prepare a debug CSV path for raw inspection alongside the Excel output.
    docs_dir = os.path.join(project_root, "docs")
    os.makedirs(docs_dir, exist_ok=True)
    debug_csv_path = os.path.join(docs_dir, f"nvda_insider_trades_raw_{ts}.csv")

    # When executed directly, generate an Excel (or CSV fallback) in docs/ with recent insider trades.
    path = export_nvidia_insider_trades_to_excel(
        verbose=True,
        debug_dump_csv=debug_csv_path,
        # identity_email="your-email@example.com",  # leave default or set explicitly
    )
    print(f"Insider trades exported to: {path}\nLogs written to: {log_file_path}")
