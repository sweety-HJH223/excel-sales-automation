#  Automated Sales Analysis & Multi-Sheet Reporter

This Python-based automation tool transforms raw, messy Excel transaction logs into a clean, formatted, and "executive-ready" business report. It eliminates manual data entry by automating cleaning, normalization, and financial aggregation.

## Key Features
* **Automated Data Cleaning:** Automatically detects and removes incomplete transactions (rows with missing values).
* **Text Normalization:** Standardizes category names (e.g., converting 'clothing' to 'Clothing') to ensure 100% accuracy in grouping.
* **Multi-Sheet Excel Generation:**
    * **Sheet 1: Clean Data** – An audit-ready version of the processed dataset.
    * **Sheet 2: Category Summary** – Aggregated sales totals for every product category.
    * **Sheet 3: Overall Summary** – High-level KPIs including Total Revenue and Average Transaction Value.
* **Professional UI/UX:** Uses `xlsxwriter` to auto-adjust column widths so the report is readable the moment it’s opened.

## Tech Stack
* **Language:** Python 
* **Libraries:** Pandas (Data Logic), XlsxWriter (Excel Formatting), Openpyxl (Engine)

## Project Structure
* `exclefile.py`: The main Python automation script.
* `sales_data.xlsx`: The raw input file (sample data included).
* `sales_report.xlsx`: The final generated output report.

## Results
The script takes a raw list of 24+ transactions and instantly collapses them into a 4-row category summary, saving hours of manual Excel work.
