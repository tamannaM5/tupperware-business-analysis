from pathlib import Path
import pandas as pd, numpy as np, shutil, textwrap, os
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from pptx import Presentation
from pptx.util import Inches as PInches, Pt as PPt
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE

BASE=Path(__file__).resolve().parent
OUT=BASE/'analysis_output'; OUT.mkdir(exist_ok=True)
VIZ=BASE/'visualizations_corrected'; VIZ.mkdir(exist_ok=True)
RAW=BASE/'Raw_Data_Immutable.csv'
df=pd.read_csv(RAW)

# ---------- Deterministic, documented transformations from immutable source ----------
notes=df['data_quality_note'].fillna('').str.lower()
mrp=df['mrp_inr']; sp=df['selling_price_inr']
no_sale_note=notes.str.contains('no sale price shown|only mrp is displayed|only mrp displayed', regex=True)
conditions=[
    sp.isna(),
    sp.notna() & mrp.notna() & np.isclose(sp.fillna(-999),mrp.fillna(-888)) & no_sale_note,
    sp.notna() & mrp.isna(),
    sp.notna() & mrp.notna() & (sp < mrp),
]
choices=['price_missing','mrp_only_fallback','selling_price_displayed_mrp_missing','displayed_discounted_selling_price']
df['price_observation_type']=np.select(conditions,choices,default='price_observation_needs_review')
# Only a separately displayed selling price can enter listed-price comparisons.
df['price_comparison_eligible']=sp.notna() & (df.price_observation_type!='mrp_only_fallback')
df['analysis_price_inr']=sp.where(df.price_comparison_eligible)
df['observed_listed_selling_price_inr']=df['analysis_price_inr']
df['verified_displayed_selling_price_inr']=df['analysis_price_inr']
df['checkout_price_verified']=False
# Discount is only measurable when both MRP and displayed selling price are observed.
df['discount_pct_recalculated']=np.where(
    (df.price_observation_type=='displayed_discounted_selling_price') & mrp.notna() & (mrp>0),
    (mrp-sp)/mrp*100, np.nan)
orig_disc=df['discount_percent']
df['discount_formula_matches']=np.where(
    df.discount_pct_recalculated.notna() & orig_disc.notna(),
    np.isclose(df.discount_pct_recalculated.fillna(0),orig_disc.fillna(0),atol=.02), np.nan)
df['discount_observable']=df.discount_pct_recalculated.notna()
df['pack_price_per_piece_inr']=np.where(df['pieces'].notna() & (df['pieces']>0) & df.analysis_price_inr.notna(),df.analysis_price_inr/df.pieces,np.nan)
df['provisional_price_per_100ml_inr']=np.where(df.capacity_ml.notna() & (df.capacity_ml>0) & df.analysis_price_inr.notna(),df.analysis_price_inr/df.capacity_ml*100,np.nan)
feature_cols=['airtight','leakproof','stackable','microwave_safe','dishwasher_safe']
df['feature_fields_documented']=df[feature_cols].notna().sum(axis=1)
df['documented_feature_count_corrected']=df[feature_cols].fillna(False).astype(bool).sum(axis=1)
df['feature_information_coverage_pct']=df.feature_fields_documented/len(feature_cols)*100
df['verified_feature_score']=np.where(df.feature_fields_documented.eq(len(feature_cols)),df.documented_feature_count_corrected,np.nan)
df['rating_available']=df.rating.notna()
df['rating_platform']='not_recorded'; df['rating_capture_date']=np.nan
df['source_url_is_product_specific']=df.source_url.fillna('').str.lower().str.contains('/products/')
df['source_traceability_status']=np.where(df.source_url_is_product_specific,'product_specific_url_pattern','category_or_collection_url_or_unclassified')
df['common_category_scope']=df.category.isin(['Storage','Lunch Box'])
df['comparison_basis']=np.where(df.common_category_scope,'broad_category_not_SKU_matched','portfolio_context_only')
df['analysis_scope']=np.where(df.common_category_scope,'common_category','portfolio_context')
df['price_band']=pd.cut(df.analysis_price_inr,[-np.inf,299,599,999,1499,np.inf],labels=['Below ₹300','₹300–₹599','₹600–₹999','₹1,000–₹1,499','₹1,500+']).astype('object')
# keep source values and add transparent audit columns
clean_path=BASE/'Cleaned_Validated_Data.csv'; df.to_csv(clean_path,index=False)
enriched_path=BASE/'tupperware_corrected_enriched_dataset.csv'; df.to_csv(enriched_path,index=False)
pbi=df.copy(); pbi['is_tupperware']=pbi.brand.eq('Tupperware'); pbi.to_csv(BASE/'powerbi'/'tupperware_powerbi_dataset_corrected.csv',index=False)

# ---------- Rebuild every analytical output from same eligible population ----------
price=df[df.price_comparison_eligible & df.analysis_price_inr.notna()].copy()
discount=df[df.discount_observable].copy()
brand=(price.groupby('brand').agg(records_in_source=('product_id','size'),price_eligible_n=('product_id','count'),mean_observed_price=('analysis_price_inr','mean'),median_observed_price=('analysis_price_inr','median'),capacity_n=('capacity_ml','count'),material_n=('material','count'),rating_n=('rating','count'),review_count_n=('review_count','count')).reset_index())
disc_brand=discount.groupby('brand').discount_pct_recalculated.agg(['count','mean','median']).reset_index().rename(columns={'count':'discount_observed_n','mean':'mean_discount_pct','median':'median_discount_pct'})
brand=brand.merge(disc_brand,on='brand',how='left').round(2)
brand.to_csv(OUT/'brand_descriptive_benchmark.csv',index=False)

cat=(price[price.common_category_scope].groupby(['category','brand']).analysis_price_inr.agg(n='count',mean_price='mean',median_price='median',q1=lambda s:s.quantile(.25),q3=lambda s:s.quantile(.75)).reset_index().round(2))
cat.to_csv(OUT/'common_category_brand_comparison.csv',index=False)
# Category price gaps derived ONLY from same eligible comparison table
rows=[]
for category in ['Storage','Lunch Box']:
    sub=cat[cat.category.eq(category)].set_index('brand')
    if 'Tupperware' not in sub.index: continue
    tw=sub.loc['Tupperware']
    for comp in [b for b in sub.index if b!='Tupperware']:
        c=sub.loc[comp]
        rows.append({'category':category,'competitor':comp,'tupperware_n':int(tw.n),'competitor_n':int(c.n),'tupperware_mean_price':tw.mean_price,'competitor_mean_price':c.mean_price,'mean_price_gap_pct':(tw.mean_price/c.mean_price-1)*100 if c.mean_price else np.nan,'tupperware_median_price':tw.median_price,'competitor_median_price':c.median_price,'median_price_gap_pct':(tw.median_price/c.median_price-1)*100 if c.median_price else np.nan,'evidence_label':'descriptive_only_not_SKU_matched','limitation':'Broad category mix differs; exact product type, capacity, material and pack size are not matched'})
pd.DataFrame(rows).round(2).to_csv(OUT/'common_category_price_gaps.csv',index=False)

coverage=(df.groupby(['category','brand']).agg(total_records=('product_id','size'),price_eligible_n=('price_comparison_eligible','sum')).reset_index())
coverage.to_csv(OUT/'category_brand_coverage.csv',index=False)
obs=(df.groupby(['brand','price_observation_type']).size().rename('records').reset_index())
obs.to_csv(OUT/'price_observation_audit.csv',index=False)
miss=[]
for c in ['capacity_ml','material','rating','review_count']+feature_cols:
    for b,g in df.groupby('brand'):
        miss.append({'brand':b,'field':c,'n_total':len(g),'n_populated':int(g[c].notna().sum()),'coverage_pct':g[c].notna().mean()*100})
pd.DataFrame(miss).round(2).to_csv(OUT/'field_missingness.csv',index=False)
source=(df.groupby('brand').agg(total_records=('product_id','size'),product_specific_url_n=('source_url_is_product_specific','sum'),unique_source_urls=('source_url','nunique')).reset_index())
source['product_specific_url_coverage_pct']=(source.product_specific_url_n/source.total_records*100).round(2)
source.to_csv(OUT/'source_traceability_audit.csv',index=False)
rating=(df.groupby('brand').agg(total_records=('product_id','size'),numeric_rating_n=('rating','count'),review_count_n=('review_count','count')).reset_index())
rating.to_csv(OUT/'rating_coverage.csv',index=False)
feature=(df.groupby('brand').agg(total_records=('product_id','size'),**{f'{c}_documented_n':(c,'count') for c in feature_cols},complete_feature_profile_n=('verified_feature_score','count')).reset_index())
feature.to_csv(OUT/'feature_documentation_coverage.csv',index=False)
# compact headline and reconciliation file
lines=[]
lines += [f'Source rows: {len(df)}',f'Brands: {df.brand.nunique()}',f'Categories: {df.category.nunique()}',f'Unique source URLs: {df.source_url.nunique()}',f'Product-specific URL-pattern rows: {int(df.source_url_is_product_specific.sum())}',f'Price-eligible rows: {len(price)}',f'MRP-only fallback rows excluded from price comparison: {int((df.price_observation_type=="mrp_only_fallback").sum())}',f'Rows with selling price but no MRP: {int((df.price_observation_type=="selling_price_displayed_mrp_missing").sum())}',f'Discount-observable rows: {len(discount)}',f'Capacity populated: {int(df.capacity_ml.notna().sum())}/{len(df)}',f'Material populated: {int(df.material.notna().sum())}/{len(df)}',f'Numeric ratings: {int(df.rating.notna().sum())}',f'Review-count records: {int(df.review_count.notna().sum())}',f'Common categories: Storage, Lunch Box', 'Interpretation: listed-price snapshot only; category groups are not SKU matched; no inferential or causal claims.']
for _,r in brand.iterrows(): lines.append(f"{r['brand']}: n={int(r['price_eligible_n'])}, mean=₹{r['mean_observed_price']:.2f}, median=₹{r['median_observed_price']:.2f}, discount_n={int(r['discount_observed_n']) if pd.notna(r['discount_observed_n']) else 0}")
(OUT/'corrected_headline_numbers_and_limitations.txt').write_text('\n'.join(lines),encoding='utf-8')

# ---------- Charts ----------
# brand median observed price
fig,ax=plt.subplots(figsize=(9,5)); b=brand.sort_values('median_observed_price'); ax.barh(b.brand,b.median_observed_price); ax.set_xlabel('Median observed listed selling price (INR)'); ax.set_title('Observed listed price by brand — portfolio mix differs'); ax.grid(axis='x',alpha=.25); fig.tight_layout(); fig.savefig(VIZ/'01_brand_median_observed_price.png',dpi=180); plt.close(fig)
# category boxplots only eligible
for category in ['Storage','Lunch Box']:
    p=price[price.category.eq(category)]
    order=[x for x in ['Tupperware','Cello','Milton','Borosil','Signoraware'] if (p.brand==x).any()]
    fig,ax=plt.subplots(figsize=(9,5)); vals=[p.loc[p.brand.eq(x),'analysis_price_inr'].dropna().values for x in order]
    ax.boxplot(vals,tick_labels=order,showfliers=False); ax.set_title(f'{category}: observed listed-price distribution (not SKU matched)'); ax.set_ylabel('INR'); ax.grid(axis='y',alpha=.25); fig.tight_layout(); fig.savefig(VIZ/f'02_{category.lower().replace(" ","_")}_price_distribution.png',dpi=180); plt.close(fig)
# data quality chart
cov=df.groupby('brand').agg(total=('product_id','size'),capacity=('capacity_ml','count'),material=('material','count'),url=('source_url_is_product_specific','sum')).reset_index()
fig,ax=plt.subplots(figsize=(9,5)); x=np.arange(len(cov)); w=.25
for j,col in enumerate(['capacity','material','url']): ax.bar(x+(j-1)*w,cov[col]/cov.total*100,width=w,label=col.replace('_',' ').title())
ax.set_xticks(x,cov.brand,rotation=15); ax.set_ylim(0,100); ax.set_ylabel('Coverage (%)'); ax.set_title('Specification and source coverage by brand'); ax.legend(); ax.grid(axis='y',alpha=.25); fig.tight_layout(); fig.savefig(VIZ/'03_data_coverage_by_brand.png',dpi=180); plt.close(fig)
# feature missingness
feat_cov=df[feature_cols].notna().mean().mul(100)
fig,ax=plt.subplots(figsize=(9,4.5)); ax.bar(feat_cov.index,feat_cov.values); ax.set_ylabel('Records with documented value (%)'); ax.set_title('Feature documentation coverage — blank means unknown'); ax.tick_params(axis='x',rotation=15); ax.grid(axis='y',alpha=.25); fig.tight_layout(); fig.savefig(VIZ/'04_feature_documentation_coverage.png',dpi=180); plt.close(fig)

# ---------- Corrected SQL and DAX ----------
sql='''-- MySQL 8+ | Corrected pricing intelligence analysis\n-- Import Cleaned_Validated_Data.csv as product_data.\n-- Never apply discount a second time. `analysis_price_inr` is already the observed displayed selling price.\n\nCREATE OR REPLACE VIEW v_products_corrected AS\nSELECT p.*,\n       CASE WHEN price_comparison_eligible = 1 THEN analysis_price_inr ELSE NULL END AS observed_listed_price_inr,\n       CASE WHEN price_observation_type = 'displayed_discounted_selling_price' AND mrp_inr > 0\n            THEN ROUND((mrp_inr - selling_price_inr) / mrp_inr * 100, 2) ELSE NULL END AS valid_discount_pct\nFROM product_data p;\n\n-- 1. Brand-level listed-price context; sample/portfolio mix differs.\nSELECT brand, COUNT(*) AS eligible_n, ROUND(AVG(observed_listed_price_inr),2) AS mean_price,\n       ROUND(MIN(observed_listed_price_inr),2) AS min_price, ROUND(MAX(observed_listed_price_inr),2) AS max_price,\n       SUM(capacity_ml IS NOT NULL) AS capacity_n, SUM(material IS NOT NULL) AS material_n,\n       SUM(rating IS NOT NULL) AS rating_n\nFROM v_products_corrected WHERE price_comparison_eligible = 1\nGROUP BY brand ORDER BY mean_price DESC;\n\n-- 2. Median by brand using MySQL 8 window functions.\nWITH ranked AS (\n SELECT brand, observed_listed_price_inr, ROW_NUMBER() OVER (PARTITION BY brand ORDER BY observed_listed_price_inr) AS rn,\n        COUNT(*) OVER (PARTITION BY brand) AS cnt\n FROM v_products_corrected WHERE price_comparison_eligible = 1\n), med AS (\n SELECT brand, AVG(observed_listed_price_inr) AS median_price\n FROM ranked WHERE rn IN (FLOOR((cnt+1)/2), FLOOR((cnt+2)/2)) GROUP BY brand\n) SELECT * FROM med ORDER BY median_price DESC;\n\n-- 3. Common broad categories; not SKU-matched.\nSELECT category, brand, COUNT(*) AS eligible_n, ROUND(AVG(observed_listed_price_inr),2) AS mean_price\nFROM v_products_corrected WHERE common_category_scope = 1 AND price_comparison_eligible = 1\nGROUP BY category, brand ORDER BY category, mean_price DESC;\n\n-- 4. Discount only where both displayed MRP and displayed selling price exist.\nSELECT brand, COUNT(valid_discount_pct) AS discount_observed_n, ROUND(AVG(valid_discount_pct),2) AS mean_discount_pct\nFROM v_products_corrected GROUP BY brand;\n\n-- 5. Price observation quality and source coverage.\nSELECT brand, price_observation_type, COUNT(*) AS records\nFROM v_products_corrected GROUP BY brand, price_observation_type ORDER BY brand, records DESC;\nSELECT brand, COUNT(*) AS total_n, SUM(source_url_is_product_specific = 1) AS product_specific_url_n,\n       SUM(capacity_ml IS NOT NULL) AS capacity_n, SUM(material IS NOT NULL) AS material_n,\n       SUM(rating IS NOT NULL) AS numeric_rating_n, SUM(review_count IS NOT NULL) AS review_count_n\nFROM v_products_corrected GROUP BY brand;\n\n-- 6. NULL feature values mean unknown/not documented, not FALSE.\nSELECT brand, COUNT(*) AS total_n, SUM(airtight IS NOT NULL) AS airtight_documented_n,\n       SUM(leakproof IS NOT NULL) AS leakproof_documented_n, SUM(stackable IS NOT NULL) AS stackable_documented_n,\n       SUM(microwave_safe IS NOT NULL) AS microwave_documented_n, SUM(dishwasher_safe IS NOT NULL) AS dishwasher_documented_n\nFROM v_products_corrected GROUP BY brand;\n'''
(BASE/'sql'/'premium_value_analysis_corrected.sql').write_text(sql,encoding='utf-8')

dax='''Power BI DAX measures — table: tupperware_powerbi_dataset_corrected\n\nProduct Records = COUNTROWS(tupperware_powerbi_dataset_corrected)\n\nPrice Eligible Records = CALCULATE(COUNTROWS(tupperware_powerbi_dataset_corrected), tupperware_powerbi_dataset_corrected[price_comparison_eligible] = TRUE())\n\nAverage Observed Listed Price = CALCULATE(AVERAGE(tupperware_powerbi_dataset_corrected[analysis_price_inr]), tupperware_powerbi_dataset_corrected[price_comparison_eligible] = TRUE())\n\nMedian Observed Listed Price = CALCULATE(MEDIAN(tupperware_powerbi_dataset_corrected[analysis_price_inr]), tupperware_powerbi_dataset_corrected[price_comparison_eligible] = TRUE())\n\nDiscount-Observed Records = CALCULATE(COUNTROWS(tupperware_powerbi_dataset_corrected), NOT(ISBLANK(tupperware_powerbi_dataset_corrected[discount_pct_recalculated])))\n\nAverage Observed Discount % = CALCULATE(AVERAGE(tupperware_powerbi_dataset_corrected[discount_pct_recalculated]), NOT(ISBLANK(tupperware_powerbi_dataset_corrected[discount_pct_recalculated])))\n\nMRP-Only Fallback Records = CALCULATE(COUNTROWS(tupperware_powerbi_dataset_corrected), tupperware_powerbi_dataset_corrected[price_observation_type] = "mrp_only_fallback")\n\nCapacity Coverage % = DIVIDE(CALCULATE(COUNTROWS(tupperware_powerbi_dataset_corrected), NOT(ISBLANK(tupperware_powerbi_dataset_corrected[capacity_ml]))), [Product Records])\n\nMaterial Coverage % = DIVIDE(CALCULATE(COUNTROWS(tupperware_powerbi_dataset_corrected), NOT(ISBLANK(tupperware_powerbi_dataset_corrected[material]))), [Product Records])\n\nRating Coverage % = DIVIDE(CALCULATE(COUNTROWS(tupperware_powerbi_dataset_corrected), NOT(ISBLANK(tupperware_powerbi_dataset_corrected[rating]))), [Product Records])\n\nProduct-Specific URL Coverage % = DIVIDE(CALCULATE(COUNTROWS(tupperware_powerbi_dataset_corrected), tupperware_powerbi_dataset_corrected[source_url_is_product_specific] = TRUE()), [Product Records])\n\nIMPORTANT: `analysis_price_inr` is the observed displayed selling price. Never multiply it by (1-discount%). Do not label it checkout or transaction price. Discount averages exclude fallback rows because the recalculated discount is blank for those records.\n'''
(BASE/'powerbi'/'corrected_DAX_measures.txt').write_text(dax,encoding='utf-8')

# ---------- Corrected project report ----------
def add_table(doc, headers, rows):
    t=doc.add_table(rows=1, cols=len(headers)); t.style='Light Shading Accent 1'; t.alignment=WD_TABLE_ALIGNMENT.CENTER
    for i,h in enumerate(headers): t.rows[0].cells[i].text=str(h)
    for row in rows:
        cells=t.add_row().cells
        for i,v in enumerate(row): cells[i].text=str(v)
    return t

doc=Document(); sec=doc.sections[0]; sec.top_margin=Inches(.65); sec.bottom_margin=Inches(.65)
styles=doc.styles; styles['Normal'].font.name='Aptos'; styles['Normal'].font.size=Pt(9)
doc.add_heading('Competitive Pricing Intelligence',0)
p=doc.add_paragraph('Corrected Data Quality Audit and Observed Listed-Price Benchmarking'); p.alignment=WD_ALIGN_PARAGRAPH.CENTER
p=doc.add_paragraph('Brands: Tupperware, Cello, Milton, Borosil and Signoraware | Snapshot: 26 September 2026'); p.alignment=WD_ALIGN_PARAGRAPH.CENTER

doc.add_heading('1. Executive summary',1)
doc.add_paragraph(f"The source contains {len(df)} product records across {df.brand.nunique()} brands and {df.category.nunique()} categories. The original analysis double-applied discount to an already reduced selling price. This rebuild uses the observed selling-price field once, excludes {int((df.price_observation_type=='mrp_only_fallback').sum())} MRP-only fallback rows from listed-price comparisons, and calculates discount only when both MRP and a separately displayed selling price are available. The dataset remains a single-date exploratory snapshot; it does not support an exact product-value verdict.")

doc.add_heading('2. Data and price eligibility',1)
add_table(doc,['Metric','Result'],[
('Source product records',len(df)),('Brands',df.brand.nunique()),('Categories',df.category.nunique()),('Unique source URLs',df.source_url.nunique()),('Product-specific URL pattern rows',int(df.source_url_is_product_specific.sum())),('Eligible listed-price records',len(price)),('MRP-only fallback rows excluded',int((df.price_observation_type=='mrp_only_fallback').sum())),('Selling price present, MRP missing',int((df.price_observation_type=='selling_price_displayed_mrp_missing').sum())),('Discount-observable records',len(discount)),('Collection snapshots',df.collection_date.nunique())])
doc.add_paragraph('Price eligibility means a selling price was separately available or recorded with MRP missing. It does not mean the final checkout price was independently verified. MRP-only fallback rows are excluded because their recorded “selling price” is simply MRP.')

doc.add_heading('3. Corrected brand-level descriptive benchmark',1)
rows=[]
for _,r in brand.sort_values('brand').iterrows(): rows.append([r.brand,int(r.price_eligible_n),f"₹{r.mean_observed_price:,.0f}",f"₹{r.median_observed_price:,.0f}",int(r.discount_observed_n) if pd.notna(r.discount_observed_n) else 0, f"{r.mean_discount_pct:.1f}%" if pd.notna(r.mean_discount_pct) else 'Not available'])
add_table(doc,['Brand','Eligible n','Mean price','Median price','Discount n','Mean discount'],rows)
doc.add_paragraph('These are product-record averages, not sales-weighted prices. Brand portfolios and source coverage differ, so the table is descriptive context only. It must not be interpreted as a like-for-like premium ranking.')
doc.add_picture(str(VIZ/'01_brand_median_observed_price.png'),width=Inches(6.2))

doc.add_heading('4. Common-category comparison',1)
rows=[]
for _,r in cat.sort_values(['category','brand']).iterrows(): rows.append([r.category,r.brand,int(r.n),f"₹{r.mean_price:,.0f}",f"₹{r.median_price:,.0f}"])
add_table(doc,['Category','Brand','Eligible n','Mean','Median'],rows)
doc.add_paragraph('Storage and Lunch Box are the only broad categories represented across all five brands. The groups are not SKU matched. Differences in subcategory, capacity, material, pack size and product function may explain observed price gaps. No causal or inferential claim is made.')
for f in ['02_storage_price_distribution.png','02_lunch_box_price_distribution.png']:
    doc.add_picture(str(VIZ/f),width=Inches(6.2))

doc.add_heading('5. Data quality and coverage',1)
add_table(doc,['Field','Populated records','Coverage'],[
('Capacity',f"{int(df.capacity_ml.notna().sum())}/{len(df)}",f"{df.capacity_ml.notna().mean()*100:.1f}%"),('Material',f"{int(df.material.notna().sum())}/{len(df)}",f"{df.material.notna().mean()*100:.1f}%"),('Numeric rating',f"{int(df.rating.notna().sum())}/{len(df)}",f"{df.rating.notna().mean()*100:.1f}%"),('Review count',f"{int(df.review_count.notna().sum())}/{len(df)}",f"{df.review_count.notna().mean()*100:.1f}%"),('Product-specific URL pattern',f"{int(df.source_url_is_product_specific.sum())}/{len(df)}",f"{df.source_url_is_product_specific.mean()*100:.1f}%")])
doc.add_picture(str(VIZ/'03_data_coverage_by_brand.png'),width=Inches(6.2))
doc.add_picture(str(VIZ/'04_feature_documentation_coverage.png'),width=Inches(6.2))
doc.add_paragraph('Feature blanks mean unknown/not documented, not that the feature is absent. Numeric ratings and review counts are separate measures. Rating platform and capture date are not recorded, so customer-satisfaction comparisons are not defensible.')

doc.add_heading('6. Corrected methodology and technical controls',1)
for s in [
'Raw_Data_Immutable.csv is preserved as the unchanged source extract.',
'Cleaned_Validated_Data.csv is regenerated from the immutable raw file using explicit price-observation rules.',
'Observed listed selling price is selling_price_inr only when price_comparison_eligible is true; no second discount is applied.',
'Discount is recalculated only for rows with a separately displayed selling price and MRP; fallback rows and rows with missing MRP have blank discount.',
'Price-per-piece is labelled pack price per piece and is not treated as a quality-adjusted value metric.',
'Price per 100 ml remains provisional because the dataset does not consistently establish whether capacity is per unit or per pack.',
'Python outputs, SQL queries, Power BI import data and DAX measures use the same eligibility and discount rules.',
'No inferential tests are presented because the sample is not a random market sample and the products are not matched.'
]: doc.add_paragraph(s,style='List Bullet')

doc.add_heading('7. Limitations that require manual evidence collection',1)
for s in [
'Most product rows do not have product-specific URLs. The existing collection URLs cannot verify every product attribute or price.',
'Capacity, material, product features, pack details and rating provenance are incomplete and uneven by brand.',
'No exact SKU-matched competitor cohorts have been established.',
'Only one collection snapshot is available; no historical price trend can be calculated.',
'Actual checkout price, transaction data, sales, revenue, demand, elasticity, durability and customer satisfaction are not in the dataset.',
'Capacity scope (per unit versus total pack) needs source verification before normalized price comparisons.'
]: doc.add_paragraph(s,style='List Bullet')

doc.add_heading('8. Conclusion',1)
doc.add_paragraph('The corrected project can defensibly describe observed listed prices and data-quality gaps in this collected sample. It cannot yet conclude which brand offers better value or quantify a true Tupperware premium. The next analytical upgrade is not more charting: it is product-level source verification and comparable SKU matching.')
doc.add_heading('Appendix: reproducibility',1)
doc.add_paragraph('Run: python rebuild_project.py. This regenerates the cleaned dataset, analysis outputs, charts, SQL/DAX text and report/deck. Power BI dashboard construction and source-page evidence collection remain manual tasks.')
report=BASE/'Tupperware_Corrected_Project_Report.docx'; doc.save(report)

# ---------- Presentation deck with charts ----------
prs=Presentation(); prs.slide_width=PInches(13.333); prs.slide_height=PInches(7.5)

def slide_title(slide,title,subtitle=None):
    box=slide.shapes.add_textbox(PInches(.55),PInches(.25),PInches(12.2),PInches(.65)); tf=box.text_frame; tf.text=title; tf.paragraphs[0].font.size=PPt(26); tf.paragraphs[0].font.bold=True
    if subtitle:
        b=slide.shapes.add_textbox(PInches(.6),PInches(.95),PInches(12),PInches(.45)); b.text_frame.text=subtitle; b.text_frame.paragraphs[0].font.size=PPt(12)
def add_bullets(slide,items,x=.8,y=1.5,w=11.8,h=5.4,fontsize=20):
    tb=slide.shapes.add_textbox(PInches(x),PInches(y),PInches(w),PInches(h)); tf=tb.text_frame; tf.clear();
    for i,item in enumerate(items):
        p=tf.paragraphs[0] if i==0 else tf.add_paragraph(); p.text=item; p.level=0; p.font.size=PPt(fontsize); p.space_after=PPt(14)
def add_img_slide(title,subtitle,img):
    s=prs.slides.add_slide(prs.slide_layouts[6]); slide_title(s,title,subtitle); s.shapes.add_picture(str(img),PInches(1.0),PInches(1.55),width=PInches(11.3)); return s
s=prs.slides.add_slide(prs.slide_layouts[6]); slide_title(s,'Competitive Pricing Intelligence','Corrected data-quality audit and observed listed-price benchmarking'); add_bullets(s,['Tupperware vs Cello, Milton, Borosil and Signoraware','242 product records | 5 brands | 7 categories','Snapshot collected: 26 September 2026','Purpose: understand observed prices and assess whether the evidence supports a fair comparison'],y=1.8,fontsize=22)
s=prs.slides.add_slide(prs.slide_layouts[6]); slide_title(s,'The most important correction','A pricing logic error materially changed the original conclusions'); add_bullets(s,['Original logic discounted selling_price_inr a second time.','Correct logic uses the displayed selling price once.','MRP-only fallback rows are excluded from price comparisons.','Discount is calculated only when both MRP and a separately displayed selling price exist.','Displayed price is not verified checkout or transaction price.'],fontsize=20)
s=prs.slides.add_slide(prs.slide_layouts[6]); slide_title(s,'What is actually in the dataset','The price sample is smaller than the raw row count'); add_bullets(s,[f'{len(df)} total product records; {len(price)} eligible listed-price records.',f"{int((df.price_observation_type=='mrp_only_fallback').sum())} MRP-only fallback records excluded.",f'{len(discount)} records have enough information to calculate a discount.',f'{int(df.source_url_is_product_specific.sum())} rows have a URL matching a product-page URL pattern.',f'{df.source_url.nunique()} unique URLs; one collection snapshot.'],fontsize=20)
add_img_slide('Observed listed prices by brand','Descriptive only: brand portfolios and sample composition differ.',VIZ/'01_brand_median_observed_price.png')
add_img_slide('Common category distributions','Storage and Lunch Box are broad-category comparisons, not matched SKUs.',VIZ/'02_storage_price_distribution.png')
add_img_slide('Lunch Box price distributions','Cello has only 3 eligible listed-price records in this category after fallback exclusion.',VIZ/'02_lunch_box_price_distribution.png')
add_img_slide('Specification and source coverage','Uneven coverage limits normalized value and feature comparisons.',VIZ/'03_data_coverage_by_brand.png')
s=prs.slides.add_slide(prs.slide_layouts[6]); slide_title(s,'What cannot be concluded yet'); add_bullets(s,['No defensible like-for-like brand premium: no matched SKU cohorts.','No quality or feature superiority: feature documentation is sparse.','No customer satisfaction ranking: only 10 numeric ratings, all Milton; rating provenance is missing.','No historical trend, sales, revenue, demand or elasticity: one snapshot and no transaction data.','Next step: verify product pages, standardize specifications and match comparable products.'],fontsize=19)
s=prs.slides.add_slide(prs.slide_layouts[6]); slide_title(s,'Conclusion and decision'); add_bullets(s,['The dataset supports exploratory observed listed-price benchmarking.','It does not yet support a final “best value” verdict.','The strongest current finding is a data-quality and comparability gap.','A verified, time-stamped, SKU-matched dataset is required for a stronger competitive conclusion.'],fontsize=22)
deck=BASE/'Tupperware_Corrected_Stakeholder_Deck.pptx'; prs.save(deck)

# ---------- Reproducibility and manual task guide ----------
readme='''# Corrected project — execution guide\n\n## Run the complete non-Power-BI pipeline\n\n```bash\npip install -r requirements.txt\npython rebuild_project.py\n```\n\nThe rebuild starts from `Raw_Data_Immutable.csv` and regenerates the cleaned dataset, analysis outputs, charts, SQL/DAX guidance, report and presentation. `analysis.py`, `export_powerbi.py` and `make_charts.py` are retained as component scripts, but `rebuild_project.py` is the single source-of-truth rebuild.\n\n## Metric definitions\n- `analysis_price_inr`: displayed selling price for eligible records; never discount it again.\n- `price_comparison_eligible`: selling price exists and is not an MRP-only fallback.\n- `discount_pct_recalculated`: populated only when both MRP and a separately displayed selling price exist.\n- `checkout_price_verified`: always FALSE; checkout price was not captured.\n- Blank specifications/features mean unknown/not documented, not FALSE.\n- Storage and Lunch Box are broad categories, not SKU-matched cohorts.\n\n## Manual work remaining\nSee `MANUAL_TASK_CHECKLIST.md`. Power BI dashboard creation is intentionally left to the student. Product-level source verification and missing specification collection also require manual evidence; do not fabricate values.\n\n## Do not use\n`legacy_outputs_do_not_use/` and `documentation/archive_list_price_charts/` contain old outputs and are not part of the corrected analysis.\n'''
(BASE/'README_CORRECTED.md').write_text(readme,encoding='utf-8')
manual='''# Manual task checklist (student actions)\n\n## A. Power BI dashboard — student builds this\n1. Import `powerbi/tupperware_powerbi_dataset_corrected.csv`.\n2. Confirm `analysis_price_inr` is numeric/currency, `price_comparison_eligible` is Boolean, and blank discount values remain blank.\n3. Create measures from `powerbi/corrected_DAX_measures.txt`.\n4. Build 3 pages: (i) Overview, (ii) Common Categories, (iii) Data Quality & Coverage.\n5. Add a visible note: “Observed listed price; not checkout price. Category comparisons are not SKU matched.”\n6. On category visuals, filter to Storage and Lunch Box and use `price_comparison_eligible = TRUE`.\n7. Show eligible n in visuals/tooltips. Do not rank brands by “value” or quality.\n8. Save the actual `.pbix` and export a PDF/screenshots for submission. Test slicers and verify totals against `analysis_output/`.\n\n## B. Source verification — manual evidence required\n1. Work from `NEXT_DATA_COLLECTION_TEMPLATE.csv`.\n2. For every product, find the exact product page or official specification sheet. Prefer official brand source; otherwise label authorized retailer/marketplace.\n3. Record exact URL, seller/platform, date captured, displayed MRP, displayed selling price, and evidence note.\n4. Mark `price_observation_type` accurately: displayed sale price, MRP-only fallback, selling price with MRP missing, or price missing.\n5. Capture capacity scope (per unit vs total pack), pieces, material, dimensions, insulation and verified features only when the source explicitly states them.\n6. Keep unknown fields blank. Never infer from product name, image, or competitor assumptions.\n7. For ratings, record platform and capture date separately from review count.\n\n## C. Fair product matching — manual analytical work\n1. Create a `matched_cohort_id` only when product function/subcategory, material, capacity scope, piece count and key design are comparable.\n2. If no true comparable competitor exists, mark “no comparable SKU found”; do not force a match.\n3. Re-run price comparisons only on matched cohorts after verification.\n\n## D. Final submission QA\n- Run `python rebuild_project.py` from a clean folder and confirm it completes.\n- Check report, presentation, CSV and SQL use the same eligible sample counts.\n- Do not include legacy charts or old double-discount outputs.\n- Include actual Power BI `.pbix` only after you build and test it.\n- In viva, call results descriptive snapshot findings, not market-wide conclusions.\n'''
(BASE/'MANUAL_TASK_CHECKLIST.md').write_text(manual,encoding='utf-8')

# Add an audit reconciliation file to expose the exact sample used in each report table
recon=[]
for _,r in cat.iterrows(): recon.append({'output':'common_category_brand_comparison','category':r.category,'brand':r.brand,'eligible_n':int(r.n),'mean_price':r.mean_price,'median_price':r.median_price})
pd.DataFrame(recon).to_csv(OUT/'report_table_reconciliation.csv',index=False)

print('REBUILD COMPLETE')
print('price eligible',len(price),'discount observable',len(discount),'fallback',int((df.price_observation_type=='mrp_only_fallback').sum()))
print(brand[['brand','price_eligible_n','mean_observed_price','median_observed_price','discount_observed_n','mean_discount_pct']].to_string(index=False))
print('\ncategory comparison\n',cat.to_string(index=False))

# Rebuild the corrected Excel audit workbook from the same source-of-truth outputs.
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
workbook_tables={
    'Raw_Data_Immutable':pd.read_csv(BASE/'Raw_Data_Immutable.csv'),
    'Cleaned_Validated':pd.read_csv(BASE/'Cleaned_Validated_Data.csv'),
    'Brand_Benchmark':pd.read_csv(OUT/'brand_descriptive_benchmark.csv'),
    'Common_Category':pd.read_csv(OUT/'common_category_brand_comparison.csv'),
    'Category_Price_Gaps':pd.read_csv(OUT/'common_category_price_gaps.csv'),
    'Category_Coverage':pd.read_csv(OUT/'category_brand_coverage.csv'),
    'Price_Observation_Audit':pd.read_csv(OUT/'price_observation_audit.csv'),
    'Field_Missingness':pd.read_csv(OUT/'field_missingness.csv'),
    'Source_Traceability':pd.read_csv(OUT/'source_traceability_audit.csv'),
    'Rating_Coverage':pd.read_csv(OUT/'rating_coverage.csv'),
    'Feature_Coverage':pd.read_csv(OUT/'feature_documentation_coverage.csv'),
    'Report_Reconciliation':pd.read_csv(OUT/'report_table_reconciliation.csv'),
}
with pd.ExcelWriter(BASE/'Tupperware_Data_Audit_and_Corrected_Workbook.xlsx',engine='openpyxl') as writer:
    for sheet_name,table in workbook_tables.items(): table.to_excel(writer,sheet_name=sheet_name,index=False)
wb=load_workbook(BASE/'Tupperware_Data_Audit_and_Corrected_Workbook.xlsx')
for ws in wb.worksheets:
    ws.freeze_panes='A2'; ws.auto_filter.ref=ws.dimensions
    for cell in ws[1]:
        cell.font=Font(bold=True,color='FFFFFF'); cell.fill=PatternFill('solid',fgColor='23415C'); cell.alignment=Alignment(wrap_text=True,vertical='center')
    ws.row_dimensions[1].height=30
    for col in ws.columns:
        letter=get_column_letter(col[0].column)
        maxlen=max((len(str(c.value)) if c.value is not None else 0) for c in col[:150])
        ws.column_dimensions[letter].width=min(max(maxlen+2,12),42)
wb.save(BASE/'Tupperware_Data_Audit_and_Corrected_Workbook.xlsx')

# Keep the detailed audit report synchronized with the final corrected report.
from docx import Document as _Document
full_audit=_Document(BASE/'Tupperware_Corrected_Project_Report.docx')
if full_audit.paragraphs:
    full_audit.paragraphs[0].text='Tupperware Full Data Audit — Corrected and Reconciled'
    full_audit.paragraphs[0].style='Title'
full_audit.save(BASE/'Tupperware_Full_Data_Audit_Report.docx')
print('Excel audit workbook and full audit report regenerated.')
