# Rebuilds the corrected chart pack from analysis.py outputs.
from pathlib import Path
import pandas as pd, matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
HERE=Path(__file__).resolve().parent; OUT=HERE/'visualizations_corrected'; OUT.mkdir(exist_ok=True)
df=pd.read_csv(HERE/'Cleaned_Validated_Data.csv'); df=df[df.price_comparison_eligible]
b=df.groupby('brand').analysis_price_inr.median().sort_values()
fig,ax=plt.subplots(figsize=(9,5)); ax.barh(b.index,b.values); ax.set_xlabel('Observed listed selling price (INR)'); ax.set_title('Median observed listed price by brand (descriptive only)'); fig.tight_layout(); fig.savefig(OUT/'01_brand_median_observed_price.png',dpi=160); plt.close(fig)
for cat in ['Storage','Lunch Box']:
 p=df[df.category.eq(cat)]; brands=list(p.brand.dropna().unique())
 if not len(p): continue
 vals=[p.loc[p.brand.eq(x),'analysis_price_inr'].dropna().values for x in brands]
 fig,ax=plt.subplots(figsize=(9,5)); ax.boxplot(vals,tick_labels=brands,showfliers=False); ax.set_title(cat+' price distribution — not SKU matched'); ax.set_ylabel('Observed listed selling price (INR)'); fig.tight_layout(); fig.savefig(OUT/f'02_{cat.lower().replace(" ","_")}_price_distribution.png',dpi=160); plt.close(fig)
print('Corrected charts written to',OUT)
