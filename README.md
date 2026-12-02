# Tupperware: The Rise, Growth & Decline — Data Analytics Project

An end-to-end academic Data Analytics project examining Tupperware's business journey, product listings, observed prices across five brands, and selected global/India financial indicators.

## Project objective

Use data cleaning, validation, exploratory analysis, SQL, Python visualisation and Power BI to investigate:
- How Tupperware's parent-company revenue changed over the available historical period.
- How the India subsidiary's reported sales and profit/loss differ between FY15 and FY23.
- How observed listed prices and product-category coverage compare across Tupperware, Signoraware, Milton, Cello and Borosil.

## Dashboard preview

Power BI screenshots are available in [`powerbi/dashboard_screenshots/`](powerbi/dashboard_screenshots/). The editable `.pbix` file should be added there before publishing this repository (instructions below).

## Tools and technologies

- Python: Pandas, NumPy, Matplotlib
- SQL: MySQL-compatible queries and analytical aggregations
- Power BI: Power Query, data model, DAX measures, slicers and report visuals
- Excel: data review and audit workbook

## Repository structure

- `Raw_Data_Immutable.csv` — original product-listing extract used as the source input.
- `Cleaned_Validated_Data.csv` — cleaned and validated product dataset.
- `rebuild_project.py` / `analysis.py` — rebuild and analysis scripts.
- `validate_project.py` — automated validation checks.
- `analysis_output/` — reconciliations, data-quality tables and analysis outputs.
- `visualizations_corrected/` — corrected Python-generated charts.
- `sql/` — corrected SQL analysis queries.
- `powerbi/` — Power BI dataset, DAX guidance, build notes and dashboard screenshots.
- `Tupperware_Corrected_Project_Report.docx` — project report.
- `Tupperware_Corrected_Stakeholder_Deck.pptx` — presentation.
- `Tupperware_Data_Audit_and_Corrected_Workbook.xlsx` — audit and analysis workbook.

## Reproduce the Python analysis

```bash
pip install -r requirements.txt
# Tupperware: The Rise, Growth & Decline
### End-to-End Data Analytics Project

An academic Data Analytics project exploring Tupperware's business journey, product pricing, competitor positioning and selected financial indicators.

## Project Objectives
- Analyse the historical revenue trend of Tupperware's global parent company.
- Compare India subsidiary sales and profit/loss for FY15 and FY23.
- Examine product listings and observed prices across five brands.
- Identify data-quality issues and derive evidence-based business insights.

## Tools & Technologies
- Python: Pandas, NumPy, Matplotlib
- Power BI: Data modelling, DAX and visualisation
- Excel: Data auditing and reconciliation
- SQL: Analytical queries

## Dataset Overview
- 242 product records
- 5 brands: Tupperware, Signoraware, Milton, Cello and Borosil
- 7 product categories
- 213 records eligible for observed listed-price comparison
- 203 records eligible for discount calculation

## Key Analysis
1. Global parent-company revenue trend.
2. India subsidiary sales and profit/loss comparison.
3. Brand-wise product listings.
4. Observed listed-price comparison.
5. Product-category coverage and pricing.
6. Data quality and limitations.

## Repository Files
- `Raw_Data_Immutable.csv` – Original product dataset.
- `Cleaned_Validated_Data.csv` – Cleaned and validated dataset.
- `analysis.py` – Main analysis entry point.
- `rebuild_project.py` – Data cleaning and analysis pipeline.
- `make_charts.py` – Python chart generation.
- `export_powerbi.py` – Power BI dataset export.
- `CORRECTION_LOG.md` – Documented corrections.
- `DATA_QUALITY_AND_LIMITATIONS.md` – Data limitations.
- `BUSINESS_QUESTIONS_AND_ANSWERS_CORRECTED.md` – Business findings.
- `Tupperware_Corrected_Project_Report.docx` – Project report.
- `Tupperware_Corrected_Stakeholder_Deck.pptx` – Presentation.
- `Tupperware_Data_Audit_and_Corrected_Workbook.xlsx` – Audit workbook.
- `Tupperware_Full_Data_Audit_Report.docx` – Detailed audit report.
- Power BI dashboard: `TupperwareAnalysis.pbix` (currently uploaded filename should be corrected).

## Run the Python Project

Install dependencies:

```bash
pip install pandas numpy matplotlib python-docx python-pptx openpyxl
```

Run from the project folder:

```bash
python analysis.py
python make_charts.py
python export_powerbi.py
```

## Important Data Limitations
- Product prices represent one collection snapshot, not verified checkout prices.
- Brand-level price comparisons are descriptive, not matched-SKU comparisons.
- Missing product specifications mean unknown, not absent.
- India financial data contains two endpoints, FY15 and FY23.
- Global parent and India subsidiary financials have different reporting scopes.
- The dataset does not establish actual sales, market share, price elasticity or causal reasons for Tupperware's decline.

## Conclusion
The project demonstrates data cleaning, validation, exploratory analysis, visualisation and business interpretation using Python, SQL, Excel and Power BI.

The findings are interpreted within the limits of the available data.

python rebuild_project.py
python validate_project.py
```

Run commands from the repository root. Review `requirements.txt` before installing packages. The rebuild uses `Raw_Data_Immutable.csv` as its source input.

## Add the final Power BI dashboard

The final dashboard was manually adjusted in Power BI Desktop after the project ZIP was prepared. To avoid including an outdated PBIX, add your latest saved file yourself:

1. Open the final saved dashboard in Power BI Desktop.
2. Press `Ctrl + S` and close Power BI.
3. Copy the `.pbix` file into `powerbi/` and name it `TupperwareAnalysis.pbix`.
4. Confirm that the file opens again in Power BI Desktop.
5. Then upload/commit the repository.

The screenshots are previews only; they are not an interactive substitute for the PBIX file.

## Important data limitations

- Product-price analysis is a one-date snapshot of observed listed prices, not verified checkout prices or transaction data.
- Brand-level price summaries are descriptive and portfolio-mix biased; the products are not fully matched SKUs.
- 28 MRP-only fallback rows are excluded from observed listed-price comparisons; 213 records are price-eligible and 203 support discount calculation.
- Missing product features/specifications mean undocumented/unknown, not that the feature is absent.
- India subsidiary financial data compares two endpoints (FY15 and FY23), not a complete annual series.
- Global parent-company and India subsidiary financials have different reporting scopes and must not be combined as one series.
- These datasets do not establish market share, actual sales, price elasticity, or the causal reasons for Tupperware's decline.

## Author's note

This is an academic portfolio project. Interpret results within the stated data coverage and limitations; do not present descriptive listing-price comparisons as proof of market-wide competitive advantage or consumer value.
