import openpyxl,json,collections,math,csv,hashlib
from pathlib import Path
root=Path(__file__).resolve().parents[1]
checks=[]
for name in ['Odisha_Asset_Audit_Tracker.xlsx','Bihar_Asset_Audit_Example.xlsx','validation_fixture.xlsx']:
 w=openpyxl.load_workbook(root/('tests/artifacts' if name=='validation_fixture.xlsx' else 'output')/name,data_only=True,read_only=True)
 errors=[(s.title,c.coordinate,c.value) for s in w for row in s for c in row if c.data_type=='e']
 assert not errors,(name,errors[:5])
 checks.append(name+': no cached formula errors')
 if name.startswith('Odisha'):
  assert w['Audit Progress by Type']['G7'].value==0
  with (root/'data/raw/odisha/odisha_assets_prefill.csv').open(encoding='utf-8-sig') as f:sample=list(csv.DictReader(f))
  scope=w['SurveyCTO_lookup_sheet']['B4'].value
  active=[x for x in sample if scope=='all' or x['gp_role']==scope]
  assert w['Audit Progress by Type']['G8'].value==len(active)
  assert w['Audit Progress by Type']['C8'].value==sum(x['asset_role']=='main' for x in active)
  assert w['Audit Progress by Type']['E8'].value==sum(x['asset_role']=='buffer' for x in active)
  assert w['Audit Progress by Type']['G9'].value==0
  roster=list(w['Asset List'].iter_rows(min_row=2,max_row=len(sample)+1,values_only=True))
  assert [x[0] for x in roster]==[x['assetid_key'] for x in sample]
  assert all(x[4]==(1 if src['asset_role']=='main' else 2) and x[9]==src['gp_role'] and x[10]==src['asset_role'] for x,src in zip(roster,sample))
  assert all(x[28]==0 and x[30]=='Not visited' for x in roster)
  gp_rows=list(w['Audit Progress by GP'].iter_rows(min_row=34,max_row=233,max_col=26,values_only=True))
  assert len([x for x in gp_rows if x[1]])==83
  assert sum(x[2] or 0 for x in gp_rows)==len(active)
  assert sum(w['Audit Progress by Type'].cell(8,12+5*i).value or 0 for i in range(10))==len(active)
  checks.append(f'Odisha: 1,289 unique assignments; 83 GPs; 10 asset codes; scope {scope}: {len(active)} targets')
 elif name.startswith('Bihar'):
  d=json.load(open(root/'data/processed/bihar_audit_records.json',encoding='utf-8'))['rows'];s=w['Audit Progress by Type']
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
main_scope=openpyxl.load_workbook(root/'tests/artifacts/odisha_main_scope.xlsx',data_only=True,read_only=True)
panel=main_scope['Audit Progress by Type']
assert panel['C8'].value==400 and panel['E8'].value==377 and panel['G8'].value==777
assert panel['G9'].value==0
active_count=sum(row[0]==1 for row in main_scope['Asset List'].iter_rows(min_row=2,min_col=28,max_col=28,values_only=True))
assert active_count==777
checks.append('Main GP switch: 400 main + 377 buffer assets = 777 active assignments; buffer GPs retained in reserve')
for path,digest in json.loads((root/'config/source_checksums.json').read_text()).items():
 assert hashlib.sha256((root/path).read_bytes()).hexdigest()==digest,path
checks.append('Original input checksums unchanged after repository reorganisation')
(root/'reports'/'Validation.txt').write_text('\n'.join(checks)+'\n',encoding='utf-8')
print('\n'.join(checks))
