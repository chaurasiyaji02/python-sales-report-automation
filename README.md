# Automated Sales Report Builder (Python)

**Author:** Kavya Chaurasia | **Repository:** [https://github.com/chaurasiyaji02/python-sales-report-automation](https://github.com/chaurasiyaji02/python-sales-report-automation)

A lightweight Python desktop application that enables non-technical business users to load raw CSV or Excel spreadsheets, automatically detect text, date, and numeric columns, clean inconsistent labels, run grouped aggregations, and export summary tables and charts without writing code. The application runs completely offline using Tkinter, Pandas, and Matplotlib with zero external LLM or cloud API dependencies.

---

## Sample Visualizations

Generated directly from `Raw File/raw_sales_data.xlsx` using the v2 deduplication and text-cleaning pipeline (`N = 25` unique orders, `35` total units sold):

![Units Sold by Product Category](docs/charts/quantity_by_product_category.png)
*Electronics accounts for **24 of 35 units sold (68.6%)** across 25 deduplicated orders, compared to **11 units (31.4%)** for Accessories.*

![Units Sold by City After Text Cleaning](docs/charts/quantity_by_city.png)
*Consolidating **16** inconsistent city spellings into **7** standardized cities shows **Pune (11 units, 31.4%)** and **Mumbai (7 units, 20.0%)** leading regional volume.*

---

## Dataset Overview

- **Source File:** `Raw File/raw_sales_data.xlsx` (single worksheet: `raw_sales_data`, `12,443` bytes, no Excel formulas)
- **Row & Column Counts:** `26` raw rows × `12` columns → **`25` unique orders** after removing `1` exact duplicate row
- **Date Range:** `Order_Date` spans `2024-01-01` through `2024-01-25` (`datetime64`)
- **Columns (`12`):**
  - **Text / Categorical (`8`):** `Order_ID`, `Customer_Name`, `City`, `State`, `Product_Category`, `Product_Name`, `Payment_Mode`, `Sales_Channel`
  - **Date (`1`):** `Order_Date`
  - **Numeric (`3`):** `Quantity`, `Unit_Price`, `Discount`
- **Data-Quality Issues Identified (Pre- vs. Post-Cleaning):**
  - **Exact Duplicate:** `26` raw rows contain `25` unique `Order_ID`s (`1` exact duplicate row inflates raw unit volume from `35` to `36` unless removed).
  - **Missing Values:** `0` nulls in the sample file (null-safe handling added in v2 for general spreadsheets).
  - **Inconsistent Spacing & Casing (among `N = 25` unique orders):**
    - `City`: `16` messy raw labels consolidate into **`7`** standardized cities
    - `Customer_Name`: `17` raw variants consolidate into **`13`** unique customers
    - `State`: `4` raw labels consolidate into **`3`** standardized states
    - `Payment_Mode`: `3` modes standardized with uppercase **`UPI`** preserved (fixing v1 `.title()` turning `UPI` into `Upi`)

---

## Tech Stack & Workflow

### Libraries Used
- **Python Standard Library:** `os`, `re`, `sys`, `tkinter` (`tk`, `filedialog`, `messagebox`, `ttk`)
- **Third-Party Runtime Dependencies (`requirements.txt`):** `pandas`, `matplotlib`, `openpyxl`

### Application Pipeline (`report_builder.py`)
1. **File Ingestion (`browse_file` → `read_file`):** Resets prior UI outputs, reads `.csv`, `.xlsx`, or `.xls` via Pandas, and displays row/column metadata.
2. **Dynamic Column Detection (`detect_columns`):** Classifies numeric columns (plus comma-formatted string columns passing a `60%` numeric-conversion heuristic), date/date-like columns (`Order_Date`), and text columns without raising Pandas dtype deprecation warnings.
3. **Deduplication & Cleaning (`build_grouped_report`):** Copies the loaded DataFrame (`df.copy()`), optionally drops exact duplicate rows (enabled by default, reporting removed count in the status bar), formats date columns (`YYYY-MM-DD` or `YYYY-MM`), normalizes text columns safely without turning `NaN` into `"Nan"`, and restores uppercase business acronyms (`UPI`, `COD`, `ID`, `EMI`, `GST`, `USA`, `UK`, `IT`, `HR`).
4. **Grouped Aggregation & Preview (`preview_report` → `_render_table`):** Aggregates (`Sum`, `Mean`, `Average`, `Max`, `Min`, `Count`, `Median`), sorts descending by `Value`, clears stale charts, and renders results in `ttk.Treeview`.
5. **Chart Validation & Embedding (`prepare_chart_data` → `render_chart_figure`):** Guards Pie charts against negative/all-zero totals, groups categories beyond top 6 into `"Other"` so Pie percentages sum to `100%`, caps Bar/Column/Line at top 10 with a clear subtitle, orders date-based Line charts chronologically, and embeds the `Figure` in Tkinter.
6. **Safe Export (`export_report` & `export_chart`):** Writes `report_output.xlsx`/`.csv` (`index=False`) and `chart_output.png` (`200` DPI) into an automatically created `outputs/` subfolder next to the input file.

---

## Key Insights (Verified Post-Deduplication)

All metrics below are computed directly by running the v2 pipeline on `Raw File/raw_sales_data.xlsx` with duplicate removal **ON (`N = 25` unique orders, `1` exact duplicate removed)**:

- **Numeric Totals (`N = 25`):**
  - `Quantity`: **`35` total units** (`mean = 1.40`, `median = 1.0`, range `1–4`)
  - `Unit_Price`: `mean = 29,540.00`, `median = 22,000.0`, range `1,500–60,000`
  - `Discount`: **`28,000` total**, `mean = 1,120.00`, `median = 1,000.0`, range `0–2,500`
- **By `Product_Category` (`Quantity` Sum):** `Electronics` drives **`24` units (`68.6%`)** vs. `Accessories` at **`11` units (`31.4%`)**.
- **By `Product_Name` (`Quantity` Sum):** `Laptop` leads with **`12` units (`34.3%`)**, followed by `Mobile Phone` (**`8`**, `22.9%`), `Tablet` (**`7`**, `20.0%`), `Earphones` (**`5`**, `14.3%`), and `Smart Watch` (**`3`**, `8.6%`).
- **By `Sales_Channel` (`Quantity` Sum):** `Online` accounts for **`25` units (`71.4%`)** vs. `Offline` at **`10` units (`28.6%`)**.
- **By `Payment_Mode` (`Quantity` Sum):** **`UPI`** leads with **`21` units (`60.0%`)**, ahead of `Credit Card` (**`8`**, `22.9%`) and `Debit Card` (**`6`**, `17.1%`).
- **By `State` (`Quantity` Sum):** `Maharashtra` leads with **`21` units (`60.0%`)**, followed by `Delhi` (**`8`**, `22.9%`) and `Tamil Nadu` (**`6`**, `17.1%`).
- **By `City` (`Quantity` Sum):** `Pune` (**`11`**, `31.4%`) and `Mumbai` (**`7`**, `20.0%`) generate over half of total unit volume (`51.4%`).

---

## Key Improvements Implemented (v1 → v2)

- **Duplicate-Row Toggle & Counter:** Added a default-ON `"Remove exact duplicate rows"` checkbox (`drop_duplicates()`) and live status counter (e.g., `"Removed 1 duplicate row"`).
- **Null-Safe & Acronym-Preserving Text Normalization:** Checks `isna()` before string conversion (mapping nulls explicitly to `"Missing"` instead of `"Nan"`), collapses repeated spaces, and preserves business acronyms (`UPI`, `COD`, `ID`, `EMI`, `GST`, `USA`, `UK`, `IT`, `HR`) via word-boundary regex.
- **Date-Column Grouping Support:** Detects datetime and date-like columns (`Order_Date`) and formats a working copy as `YYYY-MM-DD` or `YYYY-MM` without modifying source data, sorting Line charts chronologically.
- **Modern Pandas Compatibility:** Replaced `select_dtypes(include=["object"])` with `pd.api.types` checks, eliminating `Pandas4Warning` deprecation warnings.
- **Pie Chart Guard & `"Other"` Aggregation:** Blocks negative or all-zero totals with a clear warning dialog, rolls tail slices beyond top 6 into `"Other"` so percentages sum to `100%`, and adds subtitles whenever charts are sliced.
- **Full UI Reset on Reload:** Clears stale `Treeview` rows, Matplotlib canvas, dropdowns, and status labels on file reload or read failure.
- **Isolated Export Directory:** Writes exports into an auto-created `outputs/` subfolder next to the source file rather than cluttering raw data folders.

---

## How This Project Was Built

The initial Tkinter GUI prototype was generated using AI-assisted prompt engineering. Afterward, the entire codebase and sample dataset were audited, debugged, refactored to v2, verified against edge cases, and documented locally by **Kavya Chaurasia**. The final desktop application operates **100% offline** with no external LLM or API calls.

---

## Repository Structure

```text
python-sales-report-automation/
├── report_builder.py                          # Main offline Tkinter + Pandas + Matplotlib desktop app
├── requirements.txt                           # Non-stdlib dependencies (pandas, matplotlib, openpyxl)
├── README.md                                  # Portfolio documentation and verified findings
├── .gitignore                                 # Ignores caches, virtualenvs, secrets, builds, outputs/
├── Raw File/
│   └── raw_sales_data.xlsx                    # Sample sales dataset (26 raw rows / 25 unique x 12 cols)
└── docs/
    └── charts/
        ├── quantity_by_product_category.png   # Sample 200-DPI column chart (deduplicated N=25)
        └── quantity_by_city.png               # Sample 200-DPI bar chart after text cleaning (N=25)
```

---

## How to Run Locally

```bash
git clone https://github.com/chaurasiyaji02/python-sales-report-automation.git
cd python-sales-report-automation
python -m venv .venv
# Windows PowerShell: .venv\Scripts\Activate.ps1
# macOS/Linux: source .venv/bin/activate
pip install -r requirements.txt
python report_builder.py
```

*Optional standalone Windows executable (requires `pip install pyinstaller`):*
```bash
pyinstaller --onefile --windowed report_builder.py
```

---

## Limitations & Future Improvements

- **Large-File Scaling:** File loading and type detection run in memory on the Tkinter main thread; multi-million-row CSVs would benefit from background threading and chunked/DuckDB reads.
- **Extended Numeric Parsing:** `safe_numeric_convert()` strips commas (`,`) only; currency symbols (`₹`, `$`) or `%` signs still coerce to `NaN` unless stripped via regex.
- **Derived KPI Formulas:** Reports currently aggregate single existing numeric columns (`Quantity`, `Unit_Price`, `Discount`) rather than computing custom expressions such as `(Quantity * Unit_Price) - Discount`.
- **Automated Test Suite:** Core helpers were verified via headless checks; adding a committed `tests/` suite with `pytest` and CI checks is a natural next step.

---

## Author

**Kavya Chaurasia**
- GitHub Profile: [https://github.com/chaurasiyaji02](https://github.com/chaurasiyaji02)
- Project Repository: [https://github.com/chaurasiyaji02/python-sales-report-automation](https://github.com/chaurasiyaji02/python-sales-report-automation)
