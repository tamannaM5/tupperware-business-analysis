# Data quality, corrections and limitations

## Corrections implemented and reconciled
- Rebuilt from `Raw_Data_Immutable.csv`; the raw extract remains unchanged.
- Removed double-discount logic. `analysis_price_inr` is the observed displayed selling price and is never discounted again.
- Reclassified 28 MRP-only fallback records and excluded them from listed-price comparisons.
- Of 242 source rows, 213 are eligible for listed-price comparisons; one row has no price. Ten Milton records have a selling price but no MRP, so they remain eligible for listed-price comparison but have no measurable discount.
- Discount is calculable for 203 rows with MRP and a separately displayed selling price. Fallback and missing-MRP rows have blank discount values, not zero.
- Rebuilt all category tables and report counts from the same 213 eligible records. In particular, Cello Lunch Box has 3 eligible records (not 26); the other 23 Cello Lunch Box records are MRP-only fallbacks.
- Rebuilt report, presentation, charts, SQL, DAX guidance and Excel audit workbook from the reconciled dataset.
- Replaced misleading confidence labels with descriptive-only evidence labels. No inferential tests are reported.
- Preserved missing specifications/features as unknown; separated ratings from review counts.

## Current sample profile
- 242 product records, 5 brands, 7 categories and 27 unique source URLs.
- 6 records have URLs matching a `/products/` URL pattern; this pattern check is not external verification.
- One collection snapshot: 26 September 2026.
- Capacity: 114/242 (47.1%); material: 77/242 (31.8%).
- Numeric ratings: 10/242 (all Milton); review counts: 14/242.
- Feature documentation coverage: airtight 21.9%, leakproof 23.6%, stackable 2.9%, microwave-safe 4.5%, dishwasher-safe 3.7%.

## Not fixable from supplied data alone
1. Product-specific source URLs and external verification for most rows.
2. Missing capacity, material, features and capacity scope (per unit vs per pack).
3. Exact SKU matching across brands by subcategory, function, capacity, material and pieces.
4. Rating platform/date and review provenance.
5. Actual checkout/transaction prices and historical snapshots.
6. Sales, revenue, demand, elasticity, durability and causal product-quality outcomes.

## Interpretation rules
- Brand-level averages are descriptive context because brand portfolios differ.
- Storage and Lunch Box are broad-category comparisons, not SKU-matched comparisons.
- Null feature fields mean undocumented/unknown, not FALSE.
- Price-per-piece is pack price per piece, not quality-adjusted value. Price per 100ml remains provisional until capacity scope is verified.
- Source URL pattern classification is a screening flag, not proof that page content was independently checked.
- Future source hierarchy: official product page/spec sheet, official catalogue, authorized retailer, reputable marketplace. Record exact URL, platform, seller, capture date, price type and evidence note.
