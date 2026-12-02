from pathlib import Path
import pandas as pd
HERE=Path(__file__).resolve().parent
df=pd.read_csv(HERE/'Cleaned_Validated_Data.csv')
df['is_tupperware']=df.brand.eq('Tupperware')
out=HERE/'powerbi'/'tupperware_powerbi_dataset_corrected.csv'; out.parent.mkdir(exist_ok=True)
df.to_csv(out,index=False)
print(f'Wrote {out} ({len(df)} rows). No second discount calculation.')
