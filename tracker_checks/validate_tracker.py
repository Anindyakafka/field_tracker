import openpyxl,json,collections,math
from pathlib import Path
root=Path(__file__).resolve().parents[1]
checks=[]
for name in ['Odisha_Asset_Audit_Tracker.xlsx','Bihar_Asset_Audit_Example.xlsx','validation_fixture.xlsx']:
 w=openpyxl.load_workbook(root/('tracker_checks' if name=='validation_fixture.xlsx' else 'output')/name,data_only=True,read_only=True)
 errors=[(s.title,c.coordinate,c.value) for s in w for row in s for c in row if c.data_type=='e']
 assert not errors,(name,errors[:5])
 checks.append(name+': no cached formula errors')
 if name.startswith('Odisha'):
  assert w['Audit Progress by Type']['G7'].value==0
  assert w['Audit Progress by Type']['G8'].value is None
 elif name.startswith('Bihar'):
  d=json.load(open(root/'tracker_checks'/'data_schema.json'))['rows'];s=w['Audit Progress by Type']
  assert s['G6'].value==s['G7'].value==len(d)==53
  expected={10:('asset_exists',1),11:('asset_exists',2),12:('asset_exists',-998),16:('asset_completed',1),17:('asset_completed',2),18:('asset_completed',3),19:('asset_functional',1),20:('asset_functional',2),21:('asset_functional',3)}
  for r,(field,code) in expected.items():assert s.cell(r,7).value==sum(x.get(field)==code for x in d)
  gp_rows=list(w['Audit Progress by GP'].iter_rows(min_row=34,max_row=233,max_col=26,values_only=True))
  assert sum(r[3] or 0 for r in gp_rows)==53
  assert len([r for r in gp_rows if r[1]])==len({(r['curr_block'],r['curr_gp']) for r in d})
  prod=w['Surveyor Productivity'];assert {prod.cell(r,2).value for r in range(4,104) if prod.cell(r,2).value}=={x['deviceid'] for x in d}
 else:
  s=w['Audit Progress by Type']
  assert s['G6'].value==4
  assert s['G7'].value==2
  assert s['G8'].value==3
  assert math.isclose(s['G9'].value,2/3)
  assert s['G10'].value==1 and s['G11'].value==1
  assert s['G23'].value==1 and s['G24'].value==1
  assert w['SurveyCTO_lookup_sheet']['N30'].value==1
  assert w['SurveyCTO_lookup_sheet']['N33'].value==1
  gps=[r[1] for r in w['Audit Progress by GP'].iter_rows(min_row=34,max_row=233,max_col=2,values_only=True)]
  assert 'NEW GP' in gps
  checks.append('Edge cases: duplicate KEY, later revisit, timestamp tie, missing asset ID / KEY, missing GPS, unvisited GP and 2/3 coverage passed')
 checks.append(name+': data checks passed')
for name in ['Odisha_Asset_Audit_Tracker.xlsx','Bihar_Asset_Audit_Example.xlsx']:
 w=openpyxl.load_workbook(root/'output'/name,read_only=False)
 assert len(w.sheetnames)==9 and w.sheetnames[0]=='data'
 assert not w._external_links
 for s in w:
  for row in s:
   for c in row:
    if c.data_type=='f': assert not any(x in c.value for x in ['DUMMYFUNCTION','_xlfn.','#REF!','COUNTUNIQUEIFS'])
checks.append('Nine sheets; data first; no external links, dummy formulas, unsupported wrappers or broken references')
(root/'output'/'Validation.txt').write_text('\n'.join(checks)+'\n',encoding='utf-8')
print('\n'.join(checks))
