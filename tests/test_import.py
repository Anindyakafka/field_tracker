import csv,subprocess,sys,openpyxl
from pathlib import Path
ROOT=Path(__file__).resolve().parents[1]
p=ROOT/'tests/artifacts/import_probe.csv'
p.parent.mkdir(parents=True,exist_ok=True)
dest=p.with_suffix('.xlsx')
dest.unlink(missing_ok=True)
with p.open('w',newline='') as f:
 w=csv.writer(f);w.writerow(['KEY','asset_id','asset_status','asset_exists','asset_present_MIS','survey_date_scto']);w.writerow(['uuid:test','000123','1','2','1','2026-12-08'])
subprocess.run([sys.executable,str(ROOT/'scripts/prepare_audit_data.py'),str(p),'--out',str(dest)],check=True)
w=openpyxl.load_workbook(dest);s=w.active;h={c.value:c.column for c in s[1]}
assert s.cell(2,h['asset_id']).value=='000123'
assert s.cell(2,h['asset_status']).value==1
assert s.cell(2,h['asset_exists']).value==2
assert s.cell(2,h['asset_present_mis']).value==1
assert s.cell(2,h['key']).value=='uuid:test'
print('Import alignment: text IDs, numeric codes and mixed-case headers passed')
