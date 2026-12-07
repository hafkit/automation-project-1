"""
Excel & tabular data loading module with automatic worksheet/column detection
and SHA-256 input-file fingerprinting.
"""

from __future__ import annotations

import hashlib
import logging
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import pandas as pd

import config

logger = logging.getLogger(__name__)


class DataLoadError(Exception):
    """Raised when an input workbook, worksheet, or required column cannot be loaded."""


@dataclass
class LoadedDataset:
    """Container for a loaded spreadsheet along with metadata and column mapping."""

    df: pd.DataFrame
    file_path: Path
    sheet_name: str
    header_row_idx: int
    col_map: Dict[str, str]          # canonical_name -> original_column_name
    original_columns: List[str]      # preserves exact original column order
    file_sha256: str


def compute_file_fingerprint(file_path: Path) -> str:
    """Compute a deterministic SHA-256 hex digest of a file's raw bytes."""
    sha256 = hashlib.sha256()
    with open(file_path, "rb") as fh:
        for chunk in iter(lambda: fh.read(65536), b""):
            sha256.update(chunk)
    return sha256.hexdigest()


def build_transaction_id(catalogue_sha: str, farmer_sha: str) -> str:
    """Build a deterministic Transaction ID from both input file fingerprints."""
    combined = f"{catalogue_sha}|{farmer_sha}".encode("utf-8")
    return hashlib.sha256(combined).hexdigest()[:16].upper()


def _normalize_header(val: object) -> str:
    """Normalize a header cell value for synonym matching."""
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    return " ".join(str(val).strip().lower().replace("_", " ").split())


def _match_columns(
    headers: List[str],
    synonyms: Dict[str, List[str]],
) -> Dict[str, str]:
    """Map canonical field names to actual header names using configured synonyms."""
    col_map: Dict[str, str] = {}
    used_headers = set()

    # Build normalized lookup: normalized_header -> original_header
    norm_to_orig: Dict[str, str] = {}
    for orig in headers:
        norm = _normalize_header(orig)
        if norm and norm not in norm_to_orig:
            norm_to_orig[norm] = orig

    for canonical, alias_list in synonyms.items():
        norm_aliases = [_normalize_header(a) for a in alias_list]
        for alias in norm_aliases:
            if alias in norm_to_orig and norm_to_orig[alias] not in used_headers:
                orig_name = norm_to_orig[alias]
                col_map[canonical] = orig_name
                used_headers.add(orig_name)
                break

    return col_map


def _detect_engine(file_path: Path) -> Optional[str]:
    """Determine pandas Excel engine based on file signature and extension."""
    with open(file_path, "rb") as fh:
        magic = fh.read(16)

    if magic.startswith(b"\xd0\xcf\x11\xe0"):
        return "xlrd"
    if magic.startswith(b"PK\x03\x04"):
        return "openpyxl"
    if file_path.suffix.lower() == ".xlsx":
        return "openpyxl"
    if file_path.suffix.lower() == ".xls":
        return "xlrd"
    return None


def _read_all_sheets_raw(file_path: Path) -> Dict[str, pd.DataFrame]:
    """
    Read all sheets from an Excel file as headerless raw DataFrames, with fallback
    for CSV/HTML-disguised .xls exports.
    """
    engine = _detect_engine(file_path)
    if engine is not None:
        try:
            excel_file = pd.ExcelFile(file_path, engine=engine)
            sheets: Dict[str, pd.DataFrame] = {}
            for name in excel_file.sheet_names:
                df_raw = excel_file.parse(name, header=None, dtype=object)
                if not df_raw.empty:
                    sheets[name] = df_raw
            if sheets:
                return sheets
        except Exception as exc:
            logger.warning("Excel parse with engine=%s failed for %s: %s", engine, file_path.name, exc)

    # Fallback: try reading as CSV/TSV (common with web-exported .xls files)
    for encoding in ("utf-8", "utf-8-sig", "cp1252", "latin1"):
        try:
            df_csv = pd.read_csv(file_path, header=None, dtype=object, encoding=encoding)
            if not df_csv.empty and df_csv.shape[1] > 1:
                logger.info("Loaded %s via CSV fallback (encoding=%s).", file_path.name, encoding)
                return {"Sheet1": df_csv}
        except Exception:
            continue

    # Fallback: HTML tables inside .xls
    try:
        tables = pd.read_html(file_path)
        if tables:
            return {f"Table_{i+1}": t for i, t in enumerate(tables) if not t.empty}
    except Exception:
        pass

    raise DataLoadError(f"Unable to read workbook '{file_path}'. Unsupported or corrupted format.")


def _find_best_sheet_and_header(
    sheets: Dict[str, pd.DataFrame],
    synonyms: Dict[str, List[str]],
    required_columns: List[str],
    max_scan_rows: int = 5,
) -> Tuple[str, int, Dict[str, str], List[str]]:
    """
    Inspect all sheets and top rows to automatically locate the worksheet and
    header row that best match the expected schema.
    """
    best_candidate: Optional[Tuple[int, int, str, int, Dict[str, str], List[str]]] = None

    for sheet_name, raw_df in sheets.items():
        scan_limit = min(max_scan_rows, len(raw_df))
        for row_idx in range(scan_limit):
            row_vals = raw_df.iloc[row_idx].tolist()
            headers = [
                str(v).strip() if v is not None and not (isinstance(v, float) and pd.isna(v)) else f"Unnamed_{i}"
                for i, v in enumerate(row_vals)
            ]
            col_map = _match_columns(headers, synonyms)
            req_hits = sum(1 for req in required_columns if req in col_map)
            total_hits = len(col_map)
            score_tuple = (req_hits, total_hits, sheet_name, row_idx, col_map, headers)
            if best_candidate is None or (req_hits, total_hits) > (best_candidate[0], best_candidate[1]):
                best_candidate = score_tuple

    if best_candidate is None:
        raise DataLoadError("No non-empty worksheets found in workbook.")

    req_hits, total_hits, sheet_name, header_idx, col_map, headers = best_candidate
    missing_req = [req for req in required_columns if req not in col_map]
    if missing_req:
        raise DataLoadError(
            f"Could not locate required columns {missing_req} in any worksheet. "
            f"Best sheet '{sheet_name}' matched only {list(col_map.keys())}."
        )

    return sheet_name, header_idx, col_map, headers


def load_spreadsheet(
    file_path: Path,
    synonyms: Dict[str, List[str]],
    required_columns: List[str],
    dataset_label: str,
) -> LoadedDataset:
    """
    Load an Excel file, automatically identifying the target worksheet and column
    mapping regardless of sheet name or column order.
    """
    if not file_path.exists():
        raise DataLoadError(f"{dataset_label} file not found: {file_path}")

    file_sha = compute_file_fingerprint(file_path)
    sheets = _read_all_sheets_raw(file_path)
    sheet_name, header_idx, col_map, headers = _find_best_sheet_and_header(
        sheets, synonyms, required_columns
    )

    raw_df = sheets[sheet_name]
    data_df = raw_df.iloc[header_idx + 1:].copy().reset_index(drop=True)

    # Deduplicate any unnamed or duplicate header names safely while keeping original names intact
    seen_counts: Dict[str, int] = {}
    clean_headers: List[str] = []
    for h in headers:
        if h in seen_counts:
            seen_counts[h] += 1
            clean_headers.append(f"{h}__{seen_counts[h]}")
        else:
            seen_counts[h] = 0
            clean_headers.append(h)

    data_df.columns = clean_headers
    # Drop completely empty trailing rows
    data_df = data_df.dropna(how="all").reset_index(drop=True)

    logger.info(
        "Loaded %s (%s): sheet='%s', header_row=%d, rows=%d, cols=%d, sha256=%s...",
        dataset_label,
        file_path.name,
        sheet_name,
        header_idx,
        len(data_df),
        len(clean_headers),
        file_sha[:12],
    )
    logger.debug("%s column mapping: %s", dataset_label, col_map)

    return LoadedDataset(
        df=data_df,
        file_path=file_path,
        sheet_name=sheet_name,
        header_row_idx=header_idx,
        col_map=col_map,
        original_columns=clean_headers,
        file_sha256=file_sha,
    )


def load_inputs(
    catalogue_path: Optional[Path] = None,
    farmer_path: Optional[Path] = None,
) -> Tuple[LoadedDataset, LoadedDataset, str]:
    """Load both the Product Catalogue and Farmer Extract workbooks."""
    cat_path = catalogue_path or (config.INPUT_DIR / config.DEFAULT_CATALOGUE_FILE)
    farm_path = farmer_path or (config.INPUT_DIR / config.DEFAULT_FARMER_FILE)

    catalogue = load_spreadsheet(
        cat_path,
        config.CATALOGUE_COLUMN_SYNONYMS,
        config.REQUIRED_CATALOGUE_COLUMNS,
        dataset_label="Product Catalogue",
    )
    farmer = load_spreadsheet(
        farm_path,
        config.FARMER_COLUMN_SYNONYMS,
        config.REQUIRED_FARMER_COLUMNS,
        dataset_label="Farmer Extract",
    )
    transaction_id = build_transaction_id(catalogue.file_sha256, farmer.file_sha256)
    return catalogue, farmer, transaction_id
