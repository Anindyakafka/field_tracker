"""Regenerate form metadata, historical records and export column lists."""
from pathlib import Path
import json
import openpyxl
import pandas as pd

ROOT=Path(__file__).resolve().parents[1]

def write(path,value):
    path.parent.mkdir(parents=True,exist_ok=True)
    path.write_text(json.dumps(value,ensure_ascii=False,indent=2,default=str)+'\n',encoding='utf-8')

def main():
    form=openpyxl.load_workbook(ROOT/'forms/BR_Odisha_pilot_asset_audit.xlsx',read_only=True)
    schema={}
    for name in ['survey','choices','settings']:
        rows=iter(form[name].values);headers=next(rows)
        schema[name]=[{str(k):v for k,v in zip(headers,row) if k and v is not None}
                      for row in rows if any(v is not None for v in row)]
    write(ROOT/'config/form_schema.json',schema)
    reader=pd.io.stata.StataReader(ROOT/'data/raw/bihar/br_asset_audit_bihar_v1.dta')
    data=reader.read(convert_categoricals=False)
    labels=reader.variable_labels()
    write(ROOT/'data/processed/bihar_audit_records.json',{'columns':labels,'rows':json.loads(data.to_json(orient='records',date_format='iso'))})
    write(ROOT/'config/raw_headers.json',list(labels)+['asset_gps','surveyor_name'])
    numeric={r.get('name','').lower() for r in schema['survey']
             if r.get('type','').startswith('select_one') or r.get('type') in ['integer','decimal']}
    numeric.update(c for c in labels if c.startswith(('asset_gps','duration','stamp_')) or c.rsplit('_',1)[-1].lstrip('-').isdigit())
    write(ROOT/'config/numeric_fields.json',sorted(numeric))
    print(f'Extracted {len(data)} historical records and form metadata.')

if __name__=='__main__':main()
