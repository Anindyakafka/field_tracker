from pathlib import Path
import openpyxl,json
ROOT=Path(__file__).resolve().parents[1]
p=ROOT/'output/Odisha_Asset_Audit_Tracker.xlsx'
w=openpyxl.load_workbook(p)
s=w['data']; headers={c.value:c.column for c in s[1]}
w['SurveyCTO_lookup_sheet']['B4']='all'
roster=w['Asset List']
for row in roster.iter_rows(min_row=2,max_row=roster.max_row,max_col=27):
 for cell in row:cell.value=None
base={'deviceid':'test-device','survey_date_scto':'2026-12-07','submissiondate':'2026-12-07T12:00:00','curr_block':'BLOCK','curr_gp':'GP','asset_type':'water_conservation_harvesting','asset_status':1,'asset_exists':1,'enumerator_confidence':1,'asset_photo':'photo.jpg','asset_gpslatitude':20,'asset_gpslongitude':85}
rows=[]
for key,asset,day,exists in [('k1','A','2026-12-06',1),('k2','A','2026-12-07',2),('k2','A','2026-12-07',2),('k3','B','2026-12-07',1),('k4','','2026-12-07',2),('','C','2026-12-07',1)]:
 d=dict(base,key=key,asset_id=asset,submissiondate=day+'T12:00:00',survey_date_scto=day,asset_exists=exists)
 if asset=='B':d.update(asset_status=2,asset_gpslatitude='',asset_gpslongitude='')
 rows.append(d)
for r,row in enumerate(rows,2):
 for n,v in row.items():s.cell(r,headers[n],v)
for r,(asset,gp,status) in enumerate([('A','GP',1),('B','GP',2),('D','NEW GP',1)],2):
 for c,v in enumerate([asset,'BLOCK',gp,'water_conservation_harvesting',status],1):w['Asset List'].cell(r,c,v)
(ROOT/'tests/artifacts').mkdir(exist_ok=True)
w.save(ROOT/'tests/artifacts/validation_fixture.xlsx')
print('fixture saved')
