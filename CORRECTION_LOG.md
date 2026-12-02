# Correction log — reconciled rebuild

## Fixed in this rebuild
- Rebuilt the cleaned dataset from the immutable raw CSV using deterministic price-observation rules.
- Removed double-discount calculation everywhere in the current analysis.
- Excluded 28 MRP-only fallback rows from listed-price comparison; kept 10 selling-price-only/no-MRP Milton records eligible for price comparison but excluded them from discount calculations.
- Discount values are blank where not observable; they are not coerced to zero.
- Fixed stale category gap outputs and report-table counts. Cello Lunch Box comparison uses n=3 eligible rows, not 26 total source rows.
- Rebuilt report, full audit report, presentation deck, workbook, charts, analysis tables, SQL and DAX guidance from a single eligibility definition.
- Replaced stale average/median category gap figures with calculations from the eligible category table.
- Added a report reconciliation CSV and validation script.
- Moved old chart pack under `legacy_outputs_do_not_use/`.

## Still requires manual evidence
- Product-specific source verification and missing specifications.
- Capacity scope and exact SKU matching.
- Rating platform/date, repeated price snapshots and transaction outcomes.
- Power BI `.pbix` dashboard creation and visual QA by the student.
