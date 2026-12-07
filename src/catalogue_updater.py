"""
Catalogue update engine that applies only approved high-confidence matches,
preserves all non-target fields and original row/column order, and exports
the formatted Updated_Product_Catalogue.xlsx deliverable.
"""

from __future__ import annotations

import logging
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Dict, List

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd

import config
from src.data_loader import LoadedDataset
from src.data_validator import ValidationResult
from src.product_matcher import MatchDecision

logger = logging.getLogger(__name__)


@dataclass
class UpdateRecord:
    """Audit trail for a single approved catalogue row update."""

    cat_row_idx: int
    cat_product_id: str
    original_product_name: str
    child_product_name: str
    farmer_product_name: str
    matching_score: float
    match_method: str
    old_sale_price: float
    new_sale_price: float
    old_mrp: float
    new_mrp: float
    old_stock: float
    delivered_quantity: float
    updated_stock: float
    notes: str


def _clean_number(val: float) -> Any:
    """Return int when float has zero fractional part (e.g. 55.0 -> 55), else rounded float."""
    if float(val).is_integer():
        return int(round(val))
    return round(float(val), 4)


def apply_catalogue_updates(
    catalogue: LoadedDataset,
    decisions: List[MatchDecision],
    validation: ValidationResult,
) -> tuple[pd.DataFrame, List[UpdateRecord]]:
    """
    Apply approved AUTO_MATCH updates to a copy of the catalogue DataFrame.

    Business rules enforced:
    - Sale Price: Replaced with Farmer Extract Sale Price.
    - MRP: Replaced with Farmer Extract MRP.
    - Stock Quantity: Existing Stock Quantity + Farmer Extract Delivered Quantity.
    - Non-target fields, column order, and row order are strictly preserved.
    - Unmatched and manual-review records are never updated.
    """
    updated_df = catalogue.df.copy(deep=True)
    cmap = catalogue.col_map
    price_col = cmap["price"]
    mrp_col = cmap["mrp_price"]
    stock_col = cmap["stock"]

    update_records: List[UpdateRecord] = []

    for dec in decisions:
        if dec.status != "AUTO_MATCH" or dec.best_candidate is None:
            continue

        cat_idx = dec.best_candidate.cat_row_idx
        if cat_idx in validation.unsafe_catalogue_rows:
            logger.warning("Skipping unsafe catalogue row %d during update phase.", cat_idx)
            continue

        if (
            dec.farmer_sale_price is None
            or dec.farmer_mrp is None
            or dec.farmer_delivered_qty is None
        ):
            logger.warning("Skipping farmer row %d due to missing numeric values.", dec.farmer_row_idx)
            continue

        cat_parsed = validation.parsed_catalogue.get(cat_idx, {})
        old_price = cat_parsed.get("price")
        old_mrp = cat_parsed.get("mrp_price")
        old_stock = cat_parsed.get("stock")

        if old_price is None or old_mrp is None or old_stock is None:
            logger.warning("Skipping catalogue row %d due to unparsed target fields.", cat_idx)
            continue

        new_price = dec.farmer_sale_price
        new_mrp = dec.farmer_mrp
        delivered_qty = dec.farmer_delivered_qty
        new_stock = old_stock + delivered_qty

        updated_df.at[cat_idx, price_col] = _clean_number(new_price)
        updated_df.at[cat_idx, mrp_col] = _clean_number(new_mrp)
        updated_df.at[cat_idx, stock_col] = _clean_number(new_stock)

        update_records.append(UpdateRecord(
            cat_row_idx=cat_idx,
            cat_product_id=dec.best_candidate.cat_product_id,
            original_product_name=dec.best_candidate.cat_parent_name,
            child_product_name=dec.best_candidate.cat_child_name,
            farmer_product_name=dec.farmer_product_name,
            matching_score=dec.best_candidate.final_score,
            match_method=dec.best_candidate.match_method,
            old_sale_price=_clean_number(old_price),
            new_sale_price=_clean_number(new_price),
            old_mrp=_clean_number(old_mrp),
            new_mrp=_clean_number(new_mrp),
            old_stock=_clean_number(old_stock),
            delivered_quantity=_clean_number(delivered_qty),
            updated_stock=_clean_number(new_stock),
            notes=dec.best_candidate.attribute_note,
        ))

    logger.info("Applied %d approved catalogue updates.", len(update_records))
    return updated_df, update_records


def write_updated_catalogue(
    updated_df: pd.DataFrame,
    update_records: List[UpdateRecord],
    output_path: Path,
    sheet_name: str = "Product Details",
) -> Path:
    """
    Write Updated_Product_Catalogue.xlsx using openpyxl with clean styling while
    preserving exact columns, row order, and untouched cell values.
    """
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet_name[:31]

    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    updated_fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
    body_font = Font(name="Calibri", size=10)
    thin_side = Side(style="thin", color="D9D9D9")
    border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    updated_row_indices = {rec.cat_row_idx for rec in update_records}
    headers = list(updated_df.columns)

    # Write header row
    for col_idx, col_name in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col_idx, value=col_name)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border

    # Write data rows preserving exact row order
    col_max_len: Dict[int, int] = {i + 1: len(str(h)) for i, h in enumerate(headers)}
    for df_idx, row in updated_df.iterrows():
        excel_row = df_idx + 2
        is_updated = df_idx in updated_row_indices
        for col_idx, col_name in enumerate(headers, start=1):
            val = row[col_name]
            if isinstance(val, float) and pd.isna(val):
                val = ""
            elif hasattr(val, "item"):
                val = val.item()
            cell = ws.cell(row=excel_row, column=col_idx, value=val)
            cell.font = body_font
            cell.border = border
            if is_updated:
                cell.fill = updated_fill
            val_len = len(str(val))
            if val_len > col_max_len[col_idx]:
                col_max_len[col_idx] = val_len

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{len(updated_df) + 1}"

    for col_idx, max_len in col_max_len.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max(max_len + 4, 10), 48)

    wb.save(output_path)
    logger.info("Saved updated catalogue workbook to %s (%d rows).", output_path, len(updated_df))
    return output_path
