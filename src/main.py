"""
Main entry point for the Automated Product Catalogue Updater.

Usage:
    python src/main.py
    python src/main.py --force
    python src/main.py --catalogue path/to/cat.xls --farmer path/to/farmer.xls
"""

from __future__ import annotations

import argparse
import logging
import sys
from pathlib import Path
from typing import Any, Dict, Optional

# Ensure project root is importable regardless of current working directory
PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

import config
from src.catalogue_updater import apply_catalogue_updates, write_updated_catalogue
from src.data_loader import DataLoadError, load_inputs
from src.data_validator import TransactionGuard, validate_inputs
from src.product_matcher import match_products
from src.report_generator import generate_matching_report


def setup_logging(log_file: Path = config.LOG_FILE) -> None:
    """Configure root logger to write to both execution.log and stdout."""
    log_file.parent.mkdir(parents=True, exist_ok=True)
    root_logger = logging.getLogger()
    root_logger.setLevel(logging.INFO)

    # Avoid duplicate handlers when invoked repeatedly in tests
    if root_logger.handlers:
        root_logger.handlers.clear()

    fmt = logging.Formatter("%(asctime)s | %(levelname)-8s | %(name)s | %(message)s")

    file_handler = logging.FileHandler(log_file, mode="a", encoding="utf-8")
    file_handler.setFormatter(fmt)
    file_handler.setLevel(logging.INFO)

    stream_handler = logging.StreamHandler(sys.stdout)
    stream_handler.setFormatter(fmt)
    stream_handler.setLevel(logging.INFO)

    root_logger.addHandler(file_handler)
    root_logger.addHandler(stream_handler)


def run_pipeline(
    catalogue_path: Optional[Path] = None,
    farmer_path: Optional[Path] = None,
    output_dir: Optional[Path] = None,
    ledger_path: Optional[Path] = None,
    high_threshold: float = config.HIGH_CONFIDENCE_THRESHOLD,
    medium_threshold: float = config.MEDIUM_CONFIDENCE_THRESHOLD,
    ambiguity_margin: float = config.AMBIGUITY_MARGIN,
    force: bool = False,
) -> Dict[str, Any]:
    """Execute the full end-to-end catalogue update & reporting pipeline."""
    logger = logging.getLogger("catalogue_pipeline")
    out_dir = output_dir or config.OUTPUT_DIR
    ledger = ledger_path or (out_dir / config.TRANSACTION_LEDGER_FILE.name)

    logger.info("=== Starting Product Catalogue Automation Pipeline ===")

    # Step 1: Load both Excel files with automatic worksheet & column detection
    catalogue, farmer, transaction_id = load_inputs(catalogue_path, farmer_path)

    # Step 2: Duplicate-run / idempotency check
    guard = TransactionGuard(ledger_path=ledger)
    updated_cat_path = out_dir / config.UPDATED_CATALOGUE_FILE
    report_path = out_dir / config.MATCHING_REPORT_FILE
    expected_output = report_path if not report_path.exists() else updated_cat_path
    if config.ENABLE_RERUN_PROTECTION and not force:
        prior = guard.check_already_processed(
            transaction_id,
            farmer.file_sha256,
            expected_output_path=expected_output,
        )
        if prior is not None:
            msg = (
                f"Rerun protection triggered ({prior['match_reason']}): "
                f"Transaction '{prior['transaction_id']}' was already processed at {prior['processed_at_utc']}. "
                f"Skipping stock addition to prevent duplicate inventory inflation. "
                f"Use --force if you intentionally want to reprocess."
            )
            logger.warning(msg)
            return {
                "status": "SKIPPED_DUPLICATE_RUN",
                "transaction_id": transaction_id,
                "prior_transaction": prior,
                "message": msg,
            }

    # Step 3: Validate input data
    validation = validate_inputs(catalogue, farmer)

    # Step 4 & 5: Normalize names, match products, identify ambiguous/unmatched records
    decisions = match_products(
        catalogue=catalogue,
        farmer=farmer,
        validation=validation,
        high_threshold=high_threshold,
        medium_threshold=medium_threshold,
        ambiguity_margin=ambiguity_margin,
    )

    # Step 6: Update approved product records
    updated_df, update_records = apply_catalogue_updates(catalogue, decisions, validation)

    # Step 7: Write Updated_Product_Catalogue.xlsx
    updated_cat_path = out_dir / config.UPDATED_CATALOGUE_FILE
    write_updated_catalogue(
        updated_df=updated_df,
        update_records=update_records,
        output_path=updated_cat_path,
        sheet_name=catalogue.sheet_name,
    )

    # Step 8: Write Matching_Report.xlsx
    report_path = out_dir / config.MATCHING_REPORT_FILE
    generate_matching_report(
        output_path=report_path,
        catalogue=catalogue,
        farmer=farmer,
        validation=validation,
        decisions=decisions,
        update_records=update_records,
        transaction_id=transaction_id,
        high_threshold=high_threshold,
        medium_threshold=medium_threshold,
    )

    # Record transaction fingerprint in ledger
    total_stock_added = sum(r.delivered_quantity for r in update_records)
    if config.ENABLE_RERUN_PROTECTION:
        guard.record_transaction(
            transaction_id=transaction_id,
            catalogue_sha256=catalogue.file_sha256,
            farmer_sha256=farmer.file_sha256,
            updated_count=len(update_records),
            total_stock_added=total_stock_added,
        )

    auto_count = sum(1 for d in decisions if d.status == "AUTO_MATCH")
    review_count = sum(1 for d in decisions if d.status == "MANUAL_REVIEW")
    unmatched_count = sum(1 for d in decisions if d.status == "UNMATCHED")
    error_count = sum(1 for i in validation.issues if i.severity == "ERROR")

    summary = {
        "status": "SUCCESS",
        "transaction_id": transaction_id,
        "total_catalogue_products": len(catalogue.df),
        "total_farmer_records": len(farmer.df),
        "auto_matched": auto_count,
        "manual_review": review_count,
        "unmatched": unmatched_count,
        "updated_products": len(update_records),
        "skipped_farmer_records": len(farmer.df) - len(update_records),
        "total_stock_added": total_stock_added,
        "data_error_issues": error_count,
        "total_quality_issues": len(validation.issues),
        "updated_catalogue_path": str(updated_cat_path),
        "matching_report_path": str(report_path),
        "decisions": decisions,
        "update_records": update_records,
    }
    logger.info("=== Pipeline Finished Successfully (Transaction ID: %s) ===", transaction_id)
    return summary


def _print_summary(result: Dict[str, Any]) -> None:
    """Display a clean execution summary on the console."""
    print("\n" + "=" * 72)
    print("  AUTOMATED PRODUCT CATALOGUE UPDATER — EXECUTION SUMMARY")
    print("=" * 72)
    if result["status"] == "SKIPPED_DUPLICATE_RUN":
        print(f"  Status             : SKIPPED (Duplicate Run Protection)")
        print(f"  Transaction ID     : {result['transaction_id']}")
        print(f"  Details            : {result['message']}")
        print("=" * 72 + "\n")
        return

    print(f"  Status             : {result['status']}")
    print(f"  Transaction ID     : {result['transaction_id']}")
    print(f"  Catalogue Records  : {result['total_catalogue_products']}")
    print(f"  Farmer Records     : {result['total_farmer_records']}")
    print("-" * 72)
    print(f"  Auto Matched       : {result['auto_matched']}")
    print(f"  Manual Review      : {result['manual_review']}")
    print(f"  Unmatched          : {result['unmatched']}")
    print(f"  Updated Products   : {result['updated_products']}")
    print(f"  Skipped Records    : {result['skipped_farmer_records']}")
    print(f"  Total Stock Added  : {result['total_stock_added']}")
    print(f"  Quality Issues     : {result['total_quality_issues']} (Errors: {result['data_error_issues']})")
    print("-" * 72)
    print(f"  Updated Catalogue  : {result['updated_catalogue_path']}")
    print(f"  Matching Report    : {result['matching_report_path']}")

    decisions = result.get("decisions", [])
    update_by_cat_idx = {r.cat_row_idx: r for r in result.get("update_records", [])}
    if decisions:
        print("-" * 72)
        print(f"  ALL PROCESSED FARMER ITEMS ({len(decisions)})")
        print("-" * 72)
        for idx, dec in enumerate(decisions, start=1):
            cand_name = dec.best_candidate.cat_display_name if dec.best_candidate else "None"
            score = f"{dec.best_candidate.final_score:.1f}" if dec.best_candidate else "0.0"
            print(f"  {idx:>2}. [{dec.status:<13}] {dec.farmer_product_name} ({dec.farmer_pack.display})")
            print(f"      -> Match: {cand_name} | Score: {score}")
            if dec.status == "AUTO_MATCH" and dec.best_candidate is not None:
                rec = update_by_cat_idx.get(dec.best_candidate.cat_row_idx)
                if rec is not None:
                    print(
                        f"      -> Updated: Price {rec.old_sale_price}->{rec.new_sale_price}, "
                        f"MRP {rec.old_mrp}->{rec.new_mrp}, "
                        f"Stock {rec.old_stock}+{rec.delivered_quantity}->{rec.updated_stock}"
                    )
            else:
                print(f"      -> Reason: {dec.reason}")

    print("=" * 72 + "\n")


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Automated Product Catalogue Updater")
    parser.add_argument("--catalogue", type=Path, default=None, help="Path to Product Details Excel file")
    parser.add_argument("--farmer", type=Path, default=None, help="Path to Farmer Extract Excel file")
    parser.add_argument("--output-dir", type=Path, default=None, help="Directory for output Excel files")
    parser.add_argument("--high-threshold", type=float, default=config.HIGH_CONFIDENCE_THRESHOLD)
    parser.add_argument("--medium-threshold", type=float, default=config.MEDIUM_CONFIDENCE_THRESHOLD)
    parser.add_argument("--force", action="store_true", help="Bypass duplicate-run protection and reprocess")
    return parser.parse_args()


def main() -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    if hasattr(sys.stderr, "reconfigure"):
        sys.stderr.reconfigure(errors="replace")
    setup_logging()
    args = parse_args()
    try:
        result = run_pipeline(
            catalogue_path=args.catalogue,
            farmer_path=args.farmer,
            output_dir=args.output_dir,
            high_threshold=args.high_threshold,
            medium_threshold=args.medium_threshold,
            force=args.force,
        )
        _print_summary(result)
        return 0
    except PermissionError as exc:
        logging.getLogger("catalogue_pipeline").error("File access error: %s", exc)
        print(
            f"\n[ERROR] Cannot write output file ({exc}). "
            "If the Excel workbook is open, please close it and run again.\n",
            file=sys.stderr,
        )
        return 3
    except DataLoadError as exc:
        logging.getLogger("catalogue_pipeline").error("Input data error: %s", exc)
        print(f"\n[ERROR] Input data error: {exc}\n", file=sys.stderr)
        return 2
    except Exception as exc:
        logging.getLogger("catalogue_pipeline").exception("Unexpected pipeline failure: %s", exc)
        print(f"\n[ERROR] Pipeline failed: {exc}\n", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
