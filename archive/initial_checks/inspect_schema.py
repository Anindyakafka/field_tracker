import sys,json,openpyxl,pandas as pd
sys.stdout.reconfigure(encoding='utf-8')
w=openpyxl.load_workbook('BR_Odisha_pilot_asset_audit.xlsx',data_only=False)
for s in w:
 print('SHEET',s.title,s.max_row,s.max_column)
 if s.title in ['survey','choices','settings']:
  rows=list(s.values); print('HEAD',rows[0]);
  for i,row in enumerate(rows[1:],2):
   if s.title=='survey':
    print(i,json.dumps({str(rows[0][j]):v for j,v in enumerate(row) if v is not None and (j<6 or str(rows[0][j]) in ['calculation','relevant'])},ensure_ascii=False))
   elif s.title=='choices': print(i,json.dumps(row[:5],ensure_ascii=False))
r=pd.io.stata.StataReader('br_asset_audit_bihar_v1.dta');d=r.read(convert_categoricals=False)
print('DATA',d.shape); print('VARS',json.dumps(r.variable_labels(),ensure_ascii=False));print('LABELS',r.value_labels());print('SAMPLE',d.head(2).to_json(orient='records'))
