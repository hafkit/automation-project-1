"""
Data validation, quality issue detection, and transaction rerun protection.
"""

from __future__ import annotations

import json
import logging
import re
from dataclasses import dataclass, field
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple

import pandas as pd

import config
from src.data_loader import LoadedDataset

logger = logging.getLogger(__name__)


@dataclass
class DataQualityIssue:
    """Represents a single data quality or integrity issue found in input data."""

    source_file: str
    row_number: int          # 1-based Excel data row (or Excel sheet row)
    record_id: str
    product_name: str
    issue_type: str
    severity: str            # "ERROR" | "WARNING" | "INFO"
    description: str
    recommended_action: str


@dataclass
class ValidationResult:
    """Aggregated validation state for both Catalogue and Farmer Extract datasets."""

    issues: List[DataQualityIssue] = field(default_factory=list)
    unsafe_catalogue_rows: Set[int] = field(default_factory=set)
    unsafe_farmer_rows: Set[int] = field(default_factory=set)
    conflicting_farmer_rows: Set[int] = field(default_factory=set)
    parsed_catalogue: Dict[int, Dict[str, Optional[float]]] = field(default_factory=dict)
    parsed_farmer: Dict[int, Dict[str, Optional[float]]] = field(default_factory=dict)


def parse_numeric(val: Any) -> Tuple[Optional[float], Optional[str]]:
    """
    Safely parse a numeric cell value without silently coercing missing/invalid
    values to zero.

    Returns:
        (parsed_float, error_reason)
        - If blank/NaN: (None, "Blank/missing value")
        - If non-numeric string: (None, f"Invalid numeric value '{val}'")
        - If valid number: (float_value, None)
    """
    if val is None:
        return None, "Blank/missing value"
    if isinstance(val, float) and pd.isna(val):
        return None, "Blank/missing value"
    if isinstance(val, bool):
        return None, f"Invalid numeric boolean '{val}'"
    if isinstance(val, (int, float)):
        return float(val), None

    s = str(val).strip()
    if not s or s.lower() in {"nan", "none", "null", "na", "n/a", "-"}:
        return None, "Blank/missing value"

    # Strip common currency/formatting characters cleanly
    cleaned = re.sub(r"[₹$,\s]", "", s)
    try:
        return float(cleaned), None
    except ValueError:
        return None, f"Invalid numeric value '{s}'"


def _is_blank(val: Any) -> bool:
    if val is None:
        return True
    if isinstance(val, float) and pd.isna(val):
        return True
    return str(val).strip() == ""


def _simple_name_key(name: Any) -> str:
    if _is_blank(name):
        return ""
    return re.sub(r"[^a-z0-9]+", " ", str(name).lower()).strip()


def validate_catalogue(dataset: LoadedDataset, result: ValidationResult) -> None:
    """Validate Product Details Catalogue records and log data quality issues."""
    df = dataset.df
    cmap = dataset.col_map
    source_name = dataset.file_path.name
    header_offset = dataset.header_row_idx + 2  # Excel 1-based row number

    seen_product_ids: Dict[str, List[int]] = {}
    seen_item_codes: Dict[str, List[int]] = {}
    seen_signatures: Dict[Tuple[str, str, str, str], List[int]] = {}

    for idx, row in df.iterrows():
        excel_row = idx + header_offset
        prod_id = "" if "product_id" not in cmap or _is_blank(row[cmap["product_id"]]) else str(row[cmap["product_id"]]).strip()
        item_code = "" if "item_code" not in cmap or _is_blank(row[cmap["item_code"]]) else str(row[cmap["item_code"]]).strip()
        name_val = row[cmap["parent_product_name"]]
        prod_name = "" if _is_blank(name_val) else str(name_val).strip()
        child_name = "" if "child_product_name" not in cmap or _is_blank(row[cmap["child_product_name"]]) else str(row[cmap["child_product_name"]]).strip()

        if not prod_name:
            result.unsafe_catalogue_rows.add(idx)
            result.issues.append(DataQualityIssue(
                source_file=source_name,
                row_number=excel_row,
                record_id=prod_id or item_code or f"Row-{excel_row}",
                product_name="<MISSING>",
                issue_type="Missing Product Name",
                severity="ERROR",
                description="Catalogue row is missing a parent product name.",
                recommended_action="Populate product name before allowing automated updates.",
            ))

        # Validate price, mrp_price, stock
        price_val, price_err = parse_numeric(row[cmap["price"]])
        mrp_val, mrp_err = parse_numeric(row[cmap["mrp_price"]])
        stock_val, stock_err = parse_numeric(row[cmap["stock"]])

        result.parsed_catalogue[idx] = {
            "price": price_val,
            "mrp_price": mrp_val,
            "stock": stock_val,
        }

        if price_err:
            result.unsafe_catalogue_rows.add(idx)
            result.issues.append(DataQualityIssue(
                source_file=source_name,
                row_number=excel_row,
                record_id=prod_id or item_code or f"Row-{excel_row}",
                product_name=prod_name or "<MISSING>",
                issue_type="Invalid/Missing Catalogue Sale Price",
                severity="ERROR",
                description=f"Catalogue Sale Price issue: {price_err}.",
                recommended_action="Verify and repair Sale Price in catalogue.",
            ))
        elif price_val is not None and price_val < 0:
            result.unsafe_catalogue_rows.add(idx)
            result.issues.append(DataQualityIssue(
                source_file=source_name,
                row_number=excel_row,
                record_id=prod_id or item_code,
                product_name=prod_name,
                issue_type="Negative Catalogue Sale Price",
                severity="ERROR",
                description=f"Catalogue Sale Price is negative ({price_val}).",
                recommended_action="Correct negative Sale Price.",
            ))

        if mrp_err:
            result.unsafe_catalogue_rows.add(idx)
            result.issues.append(DataQualityIssue(
                source_file=source_name,
                row_number=excel_row,
                record_id=prod_id or item_code or f"Row-{excel_row}",
                product_name=prod_name or "<MISSING>",
                issue_type="Invalid/Missing Catalogue MRP",
                severity="ERROR",
                description=f"Catalogue MRP issue: {mrp_err}.",
                recommended_action="Verify and repair MRP in catalogue.",
            ))
        elif mrp_val is not None and mrp_val < 0:
            result.unsafe_catalogue_rows.add(idx)
            result.issues.append(DataQualityIssue(
                source_file=source_name,
                row_number=excel_row,
                record_id=prod_id or item_code,
                product_name=prod_name,
                issue_type="Negative Catalogue MRP",
                severity="ERROR",
                description=f"Catalogue MRP is negative ({mrp_val}).",
                recommended_action="Correct negative MRP.",
            ))

        if stock_err:
            result.unsafe_catalogue_rows.add(idx)
            result.issues.append(DataQualityIssue(
                source_file=source_name,
                row_number=excel_row,
                record_id=prod_id or item_code or f"Row-{excel_row}",
                product_name=prod_name or "<MISSING>",
                issue_type="Invalid/Missing Stock Quantity",
                severity="ERROR",
                description=f"Catalogue Stock Quantity issue: {stock_err}. Cannot safely add delivered stock.",
                recommended_action="Populate valid numeric stock quantity before running stock increment.",
            ))
        elif stock_val is not None and stock_val < 0:
            result.unsafe_catalogue_rows.add(idx)
            result.issues.append(DataQualityIssue(
                source_file=source_name,
                row_number=excel_row,
                record_id=prod_id or item_code,
                product_name=prod_name,
                issue_type="Negative Stock Quantity",
                severity="ERROR",
                description=f"Existing catalogue stock is negative ({stock_val}).",
                recommended_action="Audit and correct negative stock before automated increment.",
            ))

        if price_val is not None and mrp_val is not None and price_val > mrp_val:
            result.issues.append(DataQualityIssue(
                source_file=source_name,
                row_number=excel_row,
                record_id=prod_id or item_code,
                product_name=prod_name,
                issue_type="Catalogue Price Exceeds MRP",
                severity="WARNING",
                description=f"Existing Sale Price ({price_val}) is greater than MRP ({mrp_val}).",
                recommended_action="Review pricing configuration for this SKU.",
            ))

        if "brand" in cmap and _is_blank(row[cmap["brand"]]):
            result.issues.append(DataQualityIssue(
                source_file=source_name,
                row_number=excel_row,
                record_id=prod_id or item_code,
                product_name=prod_name,
                issue_type="Missing Brand",
                severity="INFO",
                description="Brand field is blank in catalogue.",
                recommended_action="Populate Brand metadata if applicable.",
            ))

        if prod_id:
            seen_product_ids.setdefault(prod_id, []).append(excel_row)
        if item_code:
            seen_item_codes.setdefault(item_code, []).append(excel_row)

        qty_str = "" if "quantity" not in cmap or _is_blank(row[cmap["quantity"]]) else str(row[cmap["quantity"]]).strip()
        unit_str = "" if "unit" not in cmap or _is_blank(row[cmap["unit"]]) else str(row[cmap["unit"]]).strip().lower()
        sig = (_simple_name_key(prod_name), _simple_name_key(child_name), qty_str, unit_str)
        if sig[0]:
            seen_signatures.setdefault(sig, []).append(excel_row)

    # Report duplicate product_id / item_code / product signatures
    for pid, rows in seen_product_ids.items():
        if len(rows) > 1:
            result.issues.append(DataQualityIssue(
                source_file=source_name,
                row_number=rows[0],
                record_id=pid,
                product_name=f"Multiple ({len(rows)} rows)",
                issue_type="Duplicate Product ID",
                severity="WARNING",
                description=f"product_id '{pid}' appears multiple times in catalogue at rows {rows}.",
                recommended_action="Assign unique product_id values per SKU to prevent identifier collisions.",
            ))

    for code, rows in seen_item_codes.items():
        if len(rows) > 1:
            result.issues.append(DataQualityIssue(
                source_file=source_name,
                row_number=rows[0],
                record_id=code,
                product_name=f"Multiple ({len(rows)} rows)",
                issue_type="Duplicate Item Code",
                severity="WARNING",
                description=f"item_code '{code}' is duplicated across catalogue rows {rows}.",
                recommended_action="Deduplicate or assign distinct item codes.",
            ))

    for sig, rows in seen_signatures.items():
        if len(rows) > 1:
            result.issues.append(DataQualityIssue(
                source_file=source_name,
                row_number=rows[0],
                record_id=f"Rows {rows}",
                product_name=sig[0],
                issue_type="Duplicate Catalogue Variant Signature",
                severity="WARNING",
                description=f"Identical normalized product & pack ({sig}) appears at catalogue rows {rows}.",
                recommended_action="Consolidate duplicate catalogue records or differentiate variants.",
            ))


def validate_farmer_extract(dataset: LoadedDataset, result: ValidationResult) -> None:
    """Validate Farmer Extract records, detect conflicts, and block unsafe updates."""
    df = dataset.df
    cmap = dataset.col_map
    source_name = dataset.file_path.name
    header_offset = dataset.header_row_idx + 2

    seen_farmer_keys: Dict[Tuple[str, str, str], List[int]] = {}

    for idx, row in df.iterrows():
        excel_row = idx + header_offset
        name_val = row[cmap["product_name"]]
        prod_name = "" if _is_blank(name_val) else str(name_val).strip()

        if not prod_name:
            result.unsafe_farmer_rows.add(idx)
            result.issues.append(DataQualityIssue(
                source_file=source_name,
                row_number=excel_row,
                record_id=f"Farmer-Row-{excel_row}",
                product_name="<MISSING>",
                issue_type="Missing Farmer Product Name",
                severity="ERROR",
                description="Farmer Extract row is missing Product name.",
                recommended_action="Provide product name; record flagged and excluded from auto-update.",
            ))

        deliv_val, deliv_err = parse_numeric(row[cmap["delivered_qty"]])
        sale_val, sale_err = parse_numeric(row[cmap["sale_price"]])
        mrp_val, mrp_err = parse_numeric(row[cmap["mrp"]])

        pack_val: Optional[float] = None
        if "pack_size" in cmap:
            pack_val, pack_err = parse_numeric(row[cmap["pack_size"]])
            if pack_err and not _is_blank(row[cmap["pack_size"]]):
                result.issues.append(DataQualityIssue(
                    source_file=source_name,
                    row_number=excel_row,
                    record_id=f"Farmer-Row-{excel_row}",
                    product_name=prod_name or "<MISSING>",
                    issue_type="Invalid Pack Size",
                    severity="WARNING",
                    description=f"Pack Size issue: {pack_err}.",
                    recommended_action="Verify Pack Size numeric value.",
                ))

        result.parsed_farmer[idx] = {
            "delivered_qty": deliv_val,
            "sale_price": sale_val,
            "mrp": mrp_val,
            "pack_size": pack_val,
        }

        if deliv_err:
            result.unsafe_farmer_rows.add(idx)
            result.issues.append(DataQualityIssue(
                source_file=source_name,
                row_number=excel_row,
                record_id=f"Farmer-Row-{excel_row}",
                product_name=prod_name or "<MISSING>",
                issue_type="Missing/Invalid Delivered Quantity",
                severity="ERROR",
                description=f"Delivered Quantity issue: {deliv_err}. Never silently defaulted to 0.",
                recommended_action="Provide valid Delivered Quantity and review manually.",
            ))
        elif deliv_val is not None and deliv_val < 0:
            result.unsafe_farmer_rows.add(idx)
            result.issues.append(DataQualityIssue(
                source_file=source_name,
                row_number=excel_row,
                record_id=f"Farmer-Row-{excel_row}",
                product_name=prod_name,
                issue_type="Negative Delivered Quantity",
                severity="ERROR",
                description=f"Delivered Quantity is negative ({deliv_val}).",
                recommended_action="Correct negative delivery quantity; update blocked.",
            ))

        if sale_err:
            result.unsafe_farmer_rows.add(idx)
            result.issues.append(DataQualityIssue(
                source_file=source_name,
                row_number=excel_row,
                record_id=f"Farmer-Row-{excel_row}",
                product_name=prod_name or "<MISSING>",
                issue_type="Missing/Invalid Farmer Sale Price",
                severity="ERROR",
                description=f"Farmer Sale Price issue: {sale_err}. Never silently replaced with 0.",
                recommended_action="Supply valid Sale Price; flagged for manual review.",
            ))
        elif sale_val is not None and sale_val <= 0:
            result.unsafe_farmer_rows.add(idx)
            result.issues.append(DataQualityIssue(
                source_file=source_name,
                row_number=excel_row,
                record_id=f"Farmer-Row-{excel_row}",
                product_name=prod_name,
                issue_type="Non-Positive Farmer Sale Price",
                severity="ERROR",
                description=f"Farmer Sale Price ({sale_val}) is <= 0; unsafe to overwrite catalogue price.",
                recommended_action="Verify Sale Price before updating.",
            ))

        if mrp_err:
            result.unsafe_farmer_rows.add(idx)
            result.issues.append(DataQualityIssue(
                source_file=source_name,
                row_number=excel_row,
                record_id=f"Farmer-Row-{excel_row}",
                product_name=prod_name or "<MISSING>",
                issue_type="Missing/Invalid Farmer MRP",
                severity="ERROR",
                description=f"Farmer MRP issue: {mrp_err}. Never silently replaced with 0.",
                recommended_action="Supply valid MRP; flagged for manual review.",
            ))
        elif mrp_val is not None and mrp_val <= 0:
            result.unsafe_farmer_rows.add(idx)
            result.issues.append(DataQualityIssue(
                source_file=source_name,
                row_number=excel_row,
                record_id=f"Farmer-Row-{excel_row}",
                product_name=prod_name,
                issue_type="Non-Positive Farmer MRP",
                severity="ERROR",
                description=f"Farmer MRP ({mrp_val}) is <= 0; unsafe to overwrite catalogue MRP.",
                recommended_action="Verify MRP before updating.",
            ))

        if sale_val is not None and mrp_val is not None and sale_val > mrp_val:
            result.unsafe_farmer_rows.add(idx)
            result.issues.append(DataQualityIssue(
                source_file=source_name,
                row_number=excel_row,
                record_id=f"Farmer-Row-{excel_row}",
                product_name=prod_name,
                issue_type="Farmer Sale Price Exceeds MRP",
                severity="ERROR",
                description=f"Farmer Sale Price ({sale_val}) exceeds MRP ({mrp_val}).",
                recommended_action="Verify pricing; flagged for manual review.",
            ))

        unit_str = "" if "unit" not in cmap or _is_blank(row[cmap["unit"]]) else str(row[cmap["unit"]]).strip().lower()
        pack_key = "" if pack_val is None else f"{pack_val:g}"
        key = (_simple_name_key(prod_name), pack_key, unit_str)
        if key[0]:
            seen_farmer_keys.setdefault(key, []).append(idx)

    # Detect duplicate or conflicting Farmer Extract entries
    for key, row_indices in seen_farmer_keys.items():
        if len(row_indices) > 1:
            excel_rows = [i + header_offset for i in row_indices]
            prices = {
                (result.parsed_farmer[i]["sale_price"], result.parsed_farmer[i]["mrp"])
                for i in row_indices
            }
            conflict_kind = "Conflicting Duplicate Farmer Entries" if len(prices) > 1 else "Duplicate Farmer Entries"
            for r_idx in row_indices:
                result.conflicting_farmer_rows.add(r_idx)
                result.unsafe_farmer_rows.add(r_idx)
            result.issues.append(DataQualityIssue(
                source_file=source_name,
                row_number=excel_rows[0],
                record_id=f"Farmer-Rows-{excel_rows}",
                product_name=str(df.loc[row_indices[0], cmap["product_name"]]),
                issue_type=conflict_kind,
                severity="ERROR",
                description=(
                    f"Product '{key[0]}' (pack={key[1]} {key[2]}) appears {len(row_indices)} times "
                    f"at Farmer Extract rows {excel_rows} (price combinations={prices})."
                ),
                recommended_action="Consolidate or resolve duplicate Farmer Extract rows before auto-update.",
            ))


def validate_inputs(
    catalogue: LoadedDataset,
    farmer: LoadedDataset,
) -> ValidationResult:
    """Run full validation across both input workbooks."""
    result = ValidationResult()
    validate_catalogue(catalogue, result)
    validate_farmer_extract(farmer, result)
    logger.info(
        "Validation complete: %d quality issues found (%d unsafe catalogue rows, %d unsafe farmer rows).",
        len(result.issues),
        len(result.unsafe_catalogue_rows),
        len(result.unsafe_farmer_rows),
    )
    return result


class TransactionGuard:
    """
    Idempotency & duplicate-stock-addition guard using SHA-256 input-file fingerprints.

    Prevents re-applying stock additions when:
    1. The exact same (Catalogue + Farmer Extract) pair is processed again, OR
    2. The same Farmer Extract file was already applied in a previous run (even if
       the updated catalogue was fed back into input/).
    """

    def __init__(self, ledger_path: Path = config.TRANSACTION_LEDGER_FILE):
        self.ledger_path = ledger_path

    def _load_ledger(self) -> Dict[str, Any]:
        if not self.ledger_path.exists():
            return {"transactions": []}
        try:
            with open(self.ledger_path, "r", encoding="utf-8") as fh:
                data = json.load(fh)
            if isinstance(data, dict) and isinstance(data.get("transactions"), list):
                return data
        except Exception as exc:
            logger.warning("Could not read transaction ledger %s: %s", self.ledger_path, exc)
        return {"transactions": []}

    def check_already_processed(
        self,
        transaction_id: str,
        farmer_sha256: str,
        expected_output_path: Optional[Path] = None,
    ) -> Optional[Dict[str, Any]]:
        """Return matching prior transaction record if this batch was already processed."""
        if expected_output_path is not None and not expected_output_path.exists():
            return None
        ledger = self._load_ledger()
        for entry in ledger["transactions"]:
            if entry.get("transaction_id") == transaction_id:
                return {**entry, "match_reason": "identical_input_pair"}
        for entry in ledger["transactions"]:
            if entry.get("farmer_sha256") == farmer_sha256:
                return {**entry, "match_reason": "farmer_extract_already_applied"}
        return None

    def record_transaction(
        self,
        transaction_id: str,
        catalogue_sha256: str,
        farmer_sha256: str,
        updated_count: int,
        total_stock_added: float,
    ) -> None:
        """Persist a completed transaction fingerprint to the ledger."""
        self.ledger_path.parent.mkdir(parents=True, exist_ok=True)
        ledger = self._load_ledger()
        ledger["transactions"].append({
            "transaction_id": transaction_id,
            "catalogue_sha256": catalogue_sha256,
            "farmer_sha256": farmer_sha256,
            "processed_at_utc": datetime.now(timezone.utc).isoformat(),
            "updated_products": updated_count,
            "total_stock_added": total_stock_added,
        })
        with open(self.ledger_path, "w", encoding="utf-8") as fh:
            json.dump(ledger, fh, indent=2)
        logger.info("Recorded transaction %s in idempotency ledger.", transaction_id)
