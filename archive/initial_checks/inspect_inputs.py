import openpyxl, pandas as pd, json
for f in ['ww_main_survey_tracker.xlsx','BR_Odisha_pilot_asset_audit.xlsx']:
 w=openpyxl.load_workbook(f)
 print('\nFILE',f,'SHEETS',w.sheetnames)
 for s in w:
  print('\nSHEET',s.title,s.max_row,s.max_column,'merged',str(s.merged_cells)[:1000])
  for row in s:
   vals=['%s:%s'%(c.column_letter,str(c.value)[:180]) for c in row if c.value is not None]
   if vals: print(row[0].row,' | '.join(vals)[:4000])
   if row[0].row>= min(s.max_row,18): break
r=pd.io.stata.StataReader('br_asset_audit_bihar_v1.dta'); d=r.read(convert_categoricals=False)
print('\nDATA',d.shape); print(json.dumps(r.variable_labels(),indent=2)); print('LABELS',r.value_labels()); print('SAMPLE',d.head(2).to_json(orient='records'))
