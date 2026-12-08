import openpyxl,json,sys,importlib.util
sys.stdout.reconfigure(encoding='utf-8')
w=openpyxl.load_workbook('BR_Odisha_pilot_asset_audit.xlsx')
out={}
for n in ['survey','choices','settings']:
 rows=list(w[n].values); headers=rows[0]; out[n]=[{str(k):v for k,v in zip(headers,r) if k and v is not None} for r in rows[1:] if any(v is not None for v in r)]
open('form_schema.json','w',encoding='utf-8').write(json.dumps(out,ensure_ascii=False,indent=2))
for r in out['survey']:
 print(r.get('name'),r.get('type'),str(r.get('relevance','')),str(r.get('calculation',''))[:180])
print('CHOICES')
for r in out['choices']: print(r)
print('PYREADSTAT',importlib.util.find_spec('pyreadstat'))
