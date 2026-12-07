"""
Excel reporting module generating Matching_Report.xlsx with 7 formatted worksheets:
1. All_Results
2. Successfully Matched
3. Manual_Review
4. Unmatched_Products
5. Data_Quality_Issues
6. Catalogue_Status
7. Summary
"""

from __future__ import annotations

import logging
from datetime import datetime
from pathlib import Path
from typing import Any, List, Optional

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

import config
from src.catalogue_updater import UpdateRecord
from src.data_loader import LoadedDataset
from src.data_validator import ValidationResult
from src.product_matcher import MatchDecision

logger = logging.getLogger(__name__)

# Color palette for clean executive styling
HEADER_FILL = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
HEADER_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
SUBHEADER_FILL = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
SUBHEADER_FONT = Font(name="Calibri", size=11, bold=True, color="1F4E78")
BODY_FONT = Font(name="Calibri", size=10)
BOLD_FONT = Font(name="Calibri", size=10, bold=True)
ZEBRA_FILL = PatternFill(start_color="F9FAFC", end_color="F9FAFC", fill_type="solid")
ERROR_FILL = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
WARN_FILL = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
OK_FILL = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")

THIN_SIDE = Side(style="thin", color="D9D9D9")
CELL_BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)


def _fmt_num(val: Optional[float]) -> Any:
    if val is None:
        return ""
    return int(round(val)) if float(val).is_integer() else round(float(val), 4)


def _cell_text(row: Any, cmap: dict, canonical: str) -> str:
    """Safely read a mapped DataFrame cell as a stripped string."""
    if canonical not in cmap:
        return ""
    val = row[cmap[canonical]]
    if val is None:
        return ""
    text = str(val).strip()
    return "" if text.lower() == "nan" else text


def _style_table_sheet(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    headers: List[str],
    rows: List[List[Any]],
    severity_col_idx: Optional[int] = None,
    status_col_idx: Optional[int] = None,
) -> None:
    """Populate and style a tabular worksheet with frozen headers and auto-fit widths."""
    for col_idx, h in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col_idx, value=h)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = CELL_BORDER
    ws.row_dimensions[1].height = 24

    col_widths = {i + 1: len(str(h)) for i, h in enumerate(headers)}

    if not rows:
        ws.cell(row=2, column=1, value="No records in this category.").font = Font(
            name="Calibri", size=10, italic=True, color="666666"
        )
    else:
        for r_offset, row_vals in enumerate(rows, start=2):
            sev_val = str(row_vals[severity_col_idx - 1]) if severity_col_idx else ""
            status_val = str(row_vals[status_col_idx - 1]) if status_col_idx else ""
            for c_idx, val in enumerate(row_vals, start=1):
                cell = ws.cell(row=r_offset, column=c_idx, value=val)
                cell.font = BODY_FONT
                cell.border = CELL_BORDER
                cell.alignment = Alignment(vertical="center", wrap_text=True)
                if severity_col_idx and c_idx == severity_col_idx:
                    if sev_val == "ERROR":
                        cell.fill = ERROR_FILL
                        cell.font = BOLD_FONT
                    elif sev_val == "WARNING":
                        cell.fill = WARN_FILL
                elif status_col_idx and c_idx == status_col_idx:
                    if status_val in {"AUTO_MATCH", "UPDATED"}:
                        cell.fill = OK_FILL
                        cell.font = BOLD_FONT
                    elif status_val == "MANUAL_REVIEW":
                        cell.fill = WARN_FILL
                        cell.font = BOLD_FONT
                    elif status_val == "UNMATCHED":
                        cell.fill = ERROR_FILL
                        cell.font = BOLD_FONT
                    elif r_offset % 2 == 1:
                        cell.fill = ZEBRA_FILL
                elif r_offset % 2 == 1:
                    cell.fill = ZEBRA_FILL

                val_len = max((len(line) for line in str(val).splitlines()), default=0)
                if val_len > col_widths[c_idx]:
                    col_widths[c_idx] = val_len

    ws.freeze_panes = "A2"
    last_row = max(len(rows) + 1, 2)
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{last_row}"

    for c_idx, width in col_widths.items():
        ws.column_dimensions[get_column_letter(c_idx)].width = min(max(width + 4, 12), 52)


def generate_matching_report(
    output_path: Path,
    catalogue: LoadedDataset,
    farmer: LoadedDataset,
    validation: ValidationResult,
    decisions: List[MatchDecision],
    update_records: List[UpdateRecord],
    transaction_id: str,
    high_threshold: float = config.HIGH_CONFIDENCE_THRESHOLD,
    medium_threshold: float = config.MEDIUM_CONFIDENCE_THRESHOLD,
) -> Path:
    """Create Matching_Report.xlsx containing All_Results plus the 5 core worksheets."""
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.Workbook()

    # Lookup applied updates by catalogue row index so All_Results shows before/after values
    update_by_cat_idx = {rec.cat_row_idx: rec for rec in update_records}
    farmer_header_offset = farmer.header_row_idx + 2

    # ------------------------------------------------------------------
    # 0. All_Results (consolidated view of every Farmer Extract row)
    # ------------------------------------------------------------------
    ws_all = wb.active
    ws_all.title = "All_Results"
    all_headers = [
        "Farmer Excel Row",
        "Status",
        "Farmer Product Name",
        "Product Category",
        "Farmer Pack",
        "Delivered Qty",
        "Farmer Sale Price",
        "Farmer MRP",
        "Matched / Best Catalogue Product",
        "Catalogue Pack",
        "Confidence Score",
        "Match Method",
        "Sale Price Change",
        "MRP Change",
        "Stock Change",
        "Details / Reason",
    ]
    all_rows = []
    for d in decisions:
        rec = (
            update_by_cat_idx.get(d.best_candidate.cat_row_idx)
            if d.status == "AUTO_MATCH" and d.best_candidate is not None
            else None
        )
        all_rows.append([
            d.farmer_row_idx + farmer_header_offset,
            d.status,
            d.farmer_product_name,
            d.farmer_category,
            d.farmer_pack.display,
            _fmt_num(d.farmer_delivered_qty),
            _fmt_num(d.farmer_sale_price),
            _fmt_num(d.farmer_mrp),
            d.best_candidate.cat_display_name if d.best_candidate else "None",
            d.best_candidate.cat_pack.display if d.best_candidate else "",
            d.best_candidate.final_score if d.best_candidate else 0.0,
            d.best_candidate.match_method if d.best_candidate else "",
            f"{rec.old_sale_price} -> {rec.new_sale_price}" if rec else "No change",
            f"{rec.old_mrp} -> {rec.new_mrp}" if rec else "No change",
            f"{rec.old_stock} + {rec.delivered_quantity} -> {rec.updated_stock}" if rec else "No change",
            d.reason,
        ])
    _style_table_sheet(ws_all, all_headers, all_rows, status_col_idx=2)

    # ------------------------------------------------------------------
    # 1. Successfully Matched
    # ------------------------------------------------------------------
    ws_matched = wb.create_sheet("Successfully Matched")
    matched_headers = [
        "Catalogue Product ID",
        "Original Product Name",
        "Variant / Child Name",
        "Farmer Product Name",
        "Matching Score",
        "Match Method",
        "Old Sale Price",
        "New Sale Price",
        "Old MRP",
        "New MRP",
        "Old Stock",
        "Delivered Quantity",
        "Updated Stock",
        "Notes",
    ]
    matched_rows = [
        [
            rec.cat_product_id,
            rec.original_product_name,
            rec.child_product_name,
            rec.farmer_product_name,
            rec.matching_score,
            rec.match_method,
            rec.old_sale_price,
            rec.new_sale_price,
            rec.old_mrp,
            rec.new_mrp,
            rec.old_stock,
            rec.delivered_quantity,
            rec.updated_stock,
            rec.notes,
        ]
        for rec in update_records
    ]
    _style_table_sheet(ws_matched, matched_headers, matched_rows)

    # ------------------------------------------------------------------
    # 2. Manual_Review
    # ------------------------------------------------------------------
    ws_review = wb.create_sheet("Manual_Review")
    review_headers = [
        "Farmer Product Name",
        "Farmer Pack Size & Unit",
        "Farmer Sale Price",
        "Farmer MRP",
        "Farmer Delivered Qty",
        "Best Candidate",
        "Best Candidate Pack",
        "Best Score",
        "Second-Best Candidate",
        "Second-Best Score",
        "Reason for Ambiguity",
    ]
    review_decisions = [d for d in decisions if d.status == "MANUAL_REVIEW"]
    review_rows = [
        [
            d.farmer_product_name,
            d.farmer_pack.display,
            _fmt_num(d.farmer_sale_price),
            _fmt_num(d.farmer_mrp),
            _fmt_num(d.farmer_delivered_qty),
            d.best_candidate.cat_display_name if d.best_candidate else "None",
            d.best_candidate.cat_pack.display if d.best_candidate else "",
            d.best_candidate.final_score if d.best_candidate else 0.0,
            d.second_best_candidate.cat_display_name if d.second_best_candidate else "None",
            d.second_best_candidate.final_score if d.second_best_candidate else 0.0,
            d.reason,
        ]
        for d in review_decisions
    ]
    _style_table_sheet(ws_review, review_headers, review_rows)

    # ------------------------------------------------------------------
    # 3. Unmatched_Products
    # ------------------------------------------------------------------
    ws_unmatched = wb.create_sheet("Unmatched_Products")
    unmatched_headers = [
        "Farmer Product Name",
        "Product Category",
        "Pack Size & Unit",
        "Sale Price",
        "MRP",
        "Delivered Quantity",
        "Best Matching Product",
        "Match Confidence Score",
        "Reason for Being Unmatched",
    ]
    unmatched_decisions = [d for d in decisions if d.status == "UNMATCHED"]
    unmatched_rows = [
        [
            d.farmer_product_name,
            d.farmer_category,
            d.farmer_pack.display,
            _fmt_num(d.farmer_sale_price),
            _fmt_num(d.farmer_mrp),
            _fmt_num(d.farmer_delivered_qty),
            d.best_candidate.cat_display_name if d.best_candidate else "None",
            d.best_candidate.final_score if d.best_candidate else 0.0,
            d.reason,
        ]
        for d in unmatched_decisions
    ]
    _style_table_sheet(ws_unmatched, unmatched_headers, unmatched_rows)

    # ------------------------------------------------------------------
    # 4. Data_Quality_Issues
    # ------------------------------------------------------------------
    ws_dq = wb.create_sheet("Data_Quality_Issues")
    dq_headers = [
        "Source File",
        "Row Number",
        "Product / Record ID",
        "Product Name",
        "Issue Type",
        "Severity",
        "Description",
        "Recommended Action",
    ]
    dq_rows = [
        [
            issue.source_file,
            issue.row_number,
            issue.record_id,
            issue.product_name,
            issue.issue_type,
            issue.severity,
            issue.description,
            issue.recommended_action,
        ]
        for issue in validation.issues
    ]
    _style_table_sheet(ws_dq, dq_headers, dq_rows, severity_col_idx=6)

    # ------------------------------------------------------------------
    # 5. Catalogue_Status (all catalogue SKUs: Milk, Groceries, Produce, etc.)
    # ------------------------------------------------------------------
    ws_cat_status = wb.create_sheet("Catalogue_Status")
    cat_status_headers = [
        "Catalogue Excel Row",
        "Product ID",
        "Parent Product Name",
        "Variant / Child Name",
        "Category",
        "Sub-category",
        "Pack",
        "Catalogue Status",
        "Update Status",
        "Matched Farmer Product",
        "Sale Price",
        "MRP",
        "Stock",
    ]
    cmap = catalogue.col_map
    cat_header_offset = catalogue.header_row_idx + 2
    cat_status_rows = []
    for c_idx, c_row in catalogue.df.iterrows():
        rec = update_by_cat_idx.get(c_idx)
        parsed_c = validation.parsed_catalogue.get(c_idx, {})
        pid = _cell_text(c_row, cmap, "product_id")
        p_name = _cell_text(c_row, cmap, "parent_product_name")
        c_name = _cell_text(c_row, cmap, "child_product_name")
        cat_val = _cell_text(c_row, cmap, "category")
        subcat_val = _cell_text(c_row, cmap, "sub_category")
        qty_val = _cell_text(c_row, cmap, "quantity")
        unit_val = _cell_text(c_row, cmap, "unit")
        pack_str = f"{qty_val} {unit_val}".strip()
        item_status = _cell_text(c_row, cmap, "status")

        if rec is not None:
            upd_status = "UPDATED"
            matched_farmer = rec.farmer_product_name
            price_str = f"{rec.old_sale_price} -> {rec.new_sale_price}"
            mrp_str = f"{rec.old_mrp} -> {rec.new_mrp}"
            stock_str = f"{rec.old_stock} + {rec.delivered_quantity} -> {rec.updated_stock}"
        else:
            upd_status = "UNCHANGED (Not in Farmer Extract)"
            matched_farmer = "-"
            price_str = _fmt_num(parsed_c.get("price"))
            mrp_str = _fmt_num(parsed_c.get("mrp_price"))
            stock_str = _fmt_num(parsed_c.get("stock"))

        cat_status_rows.append([
            c_idx + cat_header_offset,
            pid,
            p_name,
            c_name,
            cat_val,
            subcat_val,
            pack_str,
            item_status,
            upd_status,
            matched_farmer,
            price_str,
            mrp_str,
            stock_str,
        ])
    _style_table_sheet(ws_cat_status, cat_status_headers, cat_status_rows, status_col_idx=9)

    # ------------------------------------------------------------------
    # 6. Summary
    # ------------------------------------------------------------------
    ws_summary = wb.create_sheet("Summary")
    ws_summary.cell(row=1, column=1, value="Product Catalogue Update — Execution & Reconciliation Summary").font = Font(
        name="Calibri", size=14, bold=True, color="1F4E78"
    )
    ws_summary.merge_cells("A1:C1")

    total_catalogue = len(catalogue.df)
    total_farmer = len(farmer.df)
    auto_matched_count = sum(1 for d in decisions if d.status == "AUTO_MATCH")
    manual_review_count = len(review_decisions)
    unmatched_count = len(unmatched_decisions)
    updated_count = len(update_records)
    total_stock_added = _fmt_num(sum(rec.delivered_quantity for rec in update_records))
    error_issue_count = sum(1 for i in validation.issues if i.severity == "ERROR")
    total_issue_count = len(validation.issues)

    summary_rows = [
        ("Metric / Attribute", "Value", "Notes"),
        ("Execution Timestamp", datetime.now().strftime("%Y-%m-%d %H:%M:%S"), "Local execution time"),
        ("Transaction ID", transaction_id, "SHA-256 fingerprint of both input files"),
        ("Catalogue File", catalogue.file_path.name, f"Sheet: {catalogue.sheet_name} | SHA256: {catalogue.file_sha256[:16]}..."),
        ("Farmer Extract File", farmer.file_path.name, f"Sheet: {farmer.sheet_name} | SHA256: {farmer.file_sha256[:16]}..."),
        ("High Confidence Threshold", f">= {high_threshold:.0f}", "Automatic match & update"),
        ("Manual Review Band", f"{medium_threshold:.0f} - {high_threshold - 0.01:.2f}", "Flagged for manual verification"),
        ("", "", ""),
        ("Total Products in Catalogue", total_catalogue, "Original catalogue row count preserved"),
        ("Total Farmer Extract Records", total_farmer, "Total input records evaluated"),
        ("Automatically Matched Products", auto_matched_count, "High confidence, unambiguous, validated"),
        ("Products Requiring Manual Review", manual_review_count, "Medium confidence, ambiguous, pack mismatch, or data issue"),
        ("Unmatched Products", unmatched_count, "Missing from catalogue or below threshold"),
        ("Updated Products", updated_count, "Rows modified in Updated_Product_Catalogue.xlsx"),
        ("Total Stock Units Added", total_stock_added, "Sum of Delivered Quantity for approved updates"),
        ("Records with Data Errors (Severity=ERROR)", error_issue_count, f"Total quality findings (incl. warnings/info): {total_issue_count}"),
        (
            "Reconciliation Check",
            "PASS" if (auto_matched_count + manual_review_count + unmatched_count == total_farmer) else "MISMATCH",
            f"{auto_matched_count} + {manual_review_count} + {unmatched_count} == {total_farmer}",
        ),
    ]

    for r_idx, (metric, val, note) in enumerate(summary_rows, start=3):
        c1 = ws_summary.cell(row=r_idx, column=1, value=metric)
        c2 = ws_summary.cell(row=r_idx, column=2, value=val)
        c3 = ws_summary.cell(row=r_idx, column=3, value=note)
        if r_idx == 3:
            for c in (c1, c2, c3):
                c.fill = HEADER_FILL
                c.font = HEADER_FONT
                c.border = CELL_BORDER
        elif metric == "":
            continue
        else:
            for c in (c1, c2, c3):
                c.font = BOLD_FONT if "Reconciliation" in metric or "Updated" in metric else BODY_FONT
                c.border = CELL_BORDER
            if val == "PASS":
                c2.fill = OK_FILL

    ws_summary.column_dimensions["A"].width = 40
    ws_summary.column_dimensions["B"].width = 24
    ws_summary.column_dimensions["C"].width = 62

    wb.save(output_path)
    logger.info("Saved matching report workbook to %s.", output_path)
    return output_path
