# Sudh Desi — Automated Product Catalogue Updater

An automated Python & Excel pipeline for updating the **Sudh Desi** e-commerce product catalogue from incoming farmer delivery spreadsheets—safely matching bilingual product names and pack sizes, updating prices and stock quantities, and generating a full reconciliation report.

---

## Key Deliverables

Running the pipeline produces two formatted Excel workbooks in `output/` (alongside the project documentation in `Project_Report.pdf`):

| Deliverable | Location | Purpose |
| :--- | :--- | :--- |
| **Updated Product Catalogue** | `output/Updated_Product_Catalogue.xlsx` | Complete master catalogue (`814` rows) with approved price, MRP, and stock updates highlighted in green and all other columns/rows preserved unchanged. |
| **Matching & Audit Report** | `output/Matching_Report.xlsx` | 7-tab audit workbook covering all farmer items, approved updates, manual-review items, unmatched items, data quality checks, full catalogue status (including Milk & groceries), and reconciliation totals. |
| **Project Report (PDF)** | `Project_Report.pdf` | Formatted documentation covering project overview, input files, tools, matching/update logic, error handling, output reports, and execution steps. |

---

## Business Rules Implemented

For every **validated, unambiguous high-confidence match (`Score >= 95`)**:
- **Sale Price (`price`)**: Replaced with Farmer Extract `Sale Price`.
- **MRP (`mrp_price`)**: Replaced with Farmer Extract `MRP`.
- **Stock (`stock`)**: Incremented using `Updated Stock = Existing Stock + Delivered Qnty`.
- **Catalogue Integrity**: All other fields (`product_id`, `parent_product_name`, `child_product_name`, `item_code`, `quantity`, `unit`, `type`, `Category`, `Sub-category`, `Brand`, `Status`), original column order, and original row order are strictly preserved.
- **No Risky Auto-Edits**: Unmatched, pack-mismatched, ambiguous, or validation-failed items are never auto-updated and never auto-inserted into the catalogue.

---

## Matching & Safety Highlights

- **Schema-Agnostic Excel Loading**: Automatically detects `.xls`, `.xlsx`, and CSV/HTML-exported `.xls` files, scans worksheet headers using synonym mappings (`config.py`), and works regardless of sheet name or column order.
- **Bilingual Name & Pack-Size Matching**:
  - Cleans promotional/delivery noise (`Natural`, `Organic`, `Fresh`, `Tue-Fri`, `(For Curry)`) and normalizes spelling/plural variants (`daal -> dal`, `veggies -> vegetable`) plus slash aliases (`Palak / Spinach`).
  - Parses English weight ranges (`950 - 1050 gm` -> `1000 gm`) and Hindi pack labels (`आधा किलो` -> `500 gm`, `ढाई सौ ग्राम` -> `250 gm`, `एक` -> `1`) into canonical units (`gm`, `ml`, `piece`, `bundle`, etc.).
- **Multi-Metric RapidFuzz + Domain Guards**:
  - Combines `token_sort_ratio`, `token_set_ratio`, and `WRatio` with a **distinguishing token guard** (prevents `Mint Leaves` from matching `Mango Leaves`, or `Beetroot Ooty` from matching `Snack Cucumber (From Ooty)`), a **processed-form guard** (prevents raw produce from matching drinks/pickles/powders), and **pack-size validation** (`±12%` tolerance).
  - Routes close runner-ups (`< 4.0` score gap), pack mismatches, and SKU collisions to `Manual_Review`.
- **Data Quality & Duplicate-Run Protection**:
  - Missing or non-numeric prices/quantities are flagged—never silently defaulted to `0`.
  - Negative quantities, `Sale Price > MRP`, and duplicate/conflicting farmer entries are blocked from updating.
  - Uses SHA-256 input fingerprinting (`output/.processed_transactions.json`) so running the same batch twice does not double-add stock unless `--force` is specified.

---

## Results Summary (Current Input Files)

Running on `input/Product Details XL.xls` (`814` SKUs) and `input/Farmer Extract XL.xls` (`9` items):

| Category | Count | Items / Details |
| :--- | :---: | :--- |
| **Auto-Matched & Updated** | **4** | `Palak`, `Yellow Capsicum` (`0.25 kg` -> `250 gm`), `Raw Banana`, `Papaya` (`1 kg` -> `950 - 1050 gm`) — **`+56` stock units added** |
| **Manual Review** | **1** | `Rose Apple` (`0.25 kg` vs `500 gm` / `1 kg` in catalogue — held to avoid applying a 250g price to a 500g SKU) |
| **Unmatched** | **4** | `Cauliflower, 1 pc`, `Lettuce Green`, `Mint Leaves`, `Beetroot Ooty` (not present in the 814-row master catalogue) |
| **Reconciliation Check** | **PASS** | `4 + 1 + 4 == 9` |

### `Matching_Report.xlsx` Worksheets
1. **`All_Results`** — All 9 Farmer Extract items in one view (`AUTO_MATCH`, `MANUAL_REVIEW`, `UNMATCHED`) with scores, price/stock changes, and reasons.
2. **`Successfully Matched`** — Before/after Sale Price, MRP, Old Stock, Delivered Quantity, and Updated Stock for approved updates.
3. **`Manual_Review`** — Top two candidate matches, scores, and reason for hold.
4. **`Unmatched_Products`** — Farmer items with no catalogue match.
5. **`Data_Quality_Issues`** — Audit findings across both input files (`0` error-level issues in the current files; warnings/info notes preserved for review).
6. **`Catalogue_Status`** — All `814` catalogue SKUs (including `Desi Cow Fresh A2 Milk`, dairy, and groceries) showing `UPDATED` vs `UNCHANGED (Not in Farmer Extract)`.
7. **`Summary`** — Run metadata, Transaction ID, thresholds, totals, and reconciliation check.

---

## Quick Start

### 1. Install Dependencies
```bash
pip install -r requirements.txt
```

### 2. Place Input Files
Ensure the spreadsheets are in `input/`:
- `input/Product Details XL.xls`
- `input/Farmer Extract XL.xls`

### 3. Run the Automation
```bash
python src/main.py
```

#### Optional CLI Flags
```bash
# Override duplicate-run protection and reprocess the same inputs
python src/main.py --force

# Specify custom input/output paths
python src/main.py --catalogue path/to/catalogue.xls --farmer path/to/farmer.xls --output-dir path/to/output

# Adjust matching confidence thresholds
python src/main.py --high-threshold 95 --medium-threshold 85
```

> **Tip:** Close `output/Updated_Product_Catalogue.xlsx` and `output/Matching_Report.xlsx` in Excel before running the script so the files can be saved cleanly.

---

## Automated Tests

Run the test suite to verify stock math, price replacement, column/row preservation, ambiguity/pack-mismatch handling, invalid data checks, rerun protection, and generated workbooks:

```bash
python -m pytest -v tests/test_pipeline.py
```

---

## Project Structure

```text
product_catalogue_automation/
├── input/
│   ├── Product Details XL.xls
│   └── Farmer Extract XL.xls
├── output/
│   ├── Updated_Product_Catalogue.xlsx
│   └── Matching_Report.xlsx
├── src/
│   ├── __init__.py
│   ├── main.py                  # CLI & pipeline orchestrator
│   ├── data_loader.py           # Schema-agnostic workbook loader & SHA-256 hashing
│   ├── data_validator.py        # Input validation & duplicate-run protection
│   ├── product_matcher.py       # Normalization, Hindi/English pack parsing & RapidFuzz matching
│   ├── catalogue_updater.py     # Safe catalogue updates & Excel formatting
│   └── report_generator.py      # 7-sheet Matching_Report.xlsx generator
├── tests/
│   └── test_pipeline.py         # End-to-end pytest suite (6 tests)
├── config.py                    # Thresholds, weights, column synonyms & dictionaries
├── requirements.txt
├── Project_Report.pdf           # Customer-ready 9-section PDF documentation
├── CUSTOMER_README.md           # Customer-facing GitHub README
└── README.md                    # Original technical README
```
