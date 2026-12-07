# E-Commerce Product Catalogue Automation

Automated Python data-processing pipeline that updates an existing e-commerce product catalogue Excel workbook using pricing and delivered-quantity data from a farmer extract workbook.

## 1. Project Overview & Approach

The tool performs deterministic, rule-governed Excel automation without modifying original input files:

1. **Format Detection & Input Loading (`src/excel_handler.py`)**: Detects true binary file signatures (`PK\x03\x04` OOXML vs. OLE2 `.xls`) rather than trusting file extensions alone—handling `.xlsx` workbooks disguised with `.xls` extensions as well as legacy `.xls` files via `xlrd`. Automatically locates worksheets and header rows and validates all required columns.
2. **Data Cleaning & Normalization (`src/data_cleaner.py`)**: Trims whitespace, normalizes Unicode, strips marketing/availability noise words (`Natural`, `Organic`, `Fresh`, `Weekly`, `Tue-Fri`, etc.), splits slash-separated synonyms (e.g., `Palak / Spinach`), normalizes singular/plural forms and common spelling variants, and canonicalizes measurement units (`gm`/`kg`, `ml`/`ltr`, `Piece`, `Bundle`, `Punnet`).
3. **Validation (`src/validator.py`)**: Validates `Sale Price`, `MRP`, `Delivered Qnty`, `Pack Size`, and `Unit`. Rejects missing/non-numeric/negative delivery quantities and missing prices without silently replacing missing values with zero. Checks unit-dimension compatibility and pack-size alignment before any stock addition.
4. **Intelligent Fuzzy Matching (`src/product_matcher.py`)**:
   - Prefers exact `product_id` or `item_code` matches when available.
   - Uses RapidFuzz (`token_sort_ratio`, `token_set_ratio`, and `ratio`) against both `parent_product_name` and `child_product_name`.
   - Applies generic-word protection so unrelated items sharing a generic token (e.g., `Leaves`, `Green`) do not auto-match.
   - Applies secondary product-form clash detection (e.g., `Beetroot Ooty` vs. `Kanji Traditional Drink (Beetroot)`) and category signals.
   - Enforces configurable confidence bands:
     - **90–100**: Eligible for automatic matching (if uniquely best beyond `AMBIGUITY_MARGIN` or uniquely resolved by pack size and compatible unit).
     - **75–89**: Flagged for manual review.
     - **Below 75**: Treated as unmatched.
5. **Cell-Level Catalogue Update (`src/catalogue_updater.py`)**: Uses OpenPyXL to modify **only** `price`, `mrp_price`, and `stock` cells in-place on a copy of the original workbook, preserving `product_id`, names, `item_code`, `quantity`, `unit`, categories, brand, status, worksheet names, column widths, and cell styles.
   - `price` <- Farmer `Sale Price` (never `Cost Price`)
   - `mrp_price` <- Farmer `MRP`
   - `stock` <- `Existing Stock + Delivered Stock Units` (converted cleanly into catalogue SKU pack units when pack sizes match, e.g., `2 kg` delivered in `0.25 kg` packs adds `8` units to a `250 gm` SKU; incompatible units such as `kg` vs. `Piece` are flagged for manual review).
6. **Reporting & Logging (`src/report_generator.py`, `src/main.py`)**: Generates `updated_product_catalogue.xlsx`, `unmatched_products.xlsx`, `ambiguous_matches.xlsx`, `processing_log.xlsx`, and `logs/automation.log`, and prints an execution summary.

## 2. Project Structure

```text
product-catalogue-automation/
├── input/
│   ├── Product Details XL.xls
│   └── Farmer Extract XL.xls
├── output/
│   ├── updated_product_catalogue.xlsx
│   ├── unmatched_products.xlsx
│   ├── ambiguous_matches.xlsx
│   └── processing_log.xlsx
├── src/
│   ├── main.py
│   ├── excel_handler.py
│   ├── data_cleaner.py
│   ├── product_matcher.py
│   ├── catalogue_updater.py
│   ├── report_generator.py
│   └── validator.py
├── tests/
│   ├── test_matching.py
│   ├── test_updates.py
│   └── test_validation.py
├── logs/
│   └── automation.log
├── config.py
├── requirements.txt
└── README.md
```

## 3. Installation & Execution

### Prerequisites
- Python 3.11+

### Setup
```bash
pip install -r requirements.txt
```

### Run Automation
Place your input Excel files in `input/` (configured in `config.py`) and run:
```bash
python src/main.py
```

Optional CLI overrides without editing code:
```bash
python src/main.py --catalogue "input/Product Details XL.xls" --farmer "input/Farmer Extract XL.xls" --output-dir "output"
```

### Run Automated Tests
```bash
pytest -v
```

## 4. Safety & Reusability Guarantees
- Original files in `input/` are never modified or overwritten.
- Running the script repeatedly against the same `input/` files is idempotent and produces identical `output/` files without double-counting stock.
- Ambiguous matches, unit mismatches, and duplicate farmer entries are quarantined in `ambiguous_matches.xlsx` without altering the catalogue.
