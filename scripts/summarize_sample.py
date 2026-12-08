"""Summarize and validate the Odisha assignment source without changing it."""
from pathlib import Path
from collections import Counter
import csv
import hashlib
import json

ROOT=Path(__file__).resolve().parents[1]
source=ROOT/'data/raw/odisha/odisha_assets_prefill.csv'
with source.open(encoding='utf-8-sig',newline='') as f:rows=list(csv.DictReader(f))
keys=[r['assetid_key'] for r in rows]
if len(set(keys))!=len(keys) or any(not k for k in keys):raise ValueError('Missing or duplicate sample IDs')
gps={(r['block'],r['gram_panchayat']) for r in rows}
summary={
    'source':'data/raw/odisha/odisha_assets_prefill.csv',
    'sha256':hashlib.sha256(source.read_bytes()).hexdigest(),
    'assets':len(rows),'unique_asset_ids':len(set(keys)),
    'districts':len({r['district'] for r in rows}),
    'blocks':len({r['block'] for r in rows}),'gps':len(gps),
    'gp_counts_by_role':{role:len({(r['block'],r['gram_panchayat']) for r in rows if r['gp_role']==role}) for role in ['main','buffer']},
    'assets_by_gp_role':dict(Counter(r['gp_role'] for r in rows)),
    'assets_by_asset_role':dict(Counter(r['asset_role'] for r in rows)),
    'assets_by_class':dict(Counter(r['asset_class4'] for r in rows)),
    'assets_by_code':dict(Counter(r['asset_code'] for r in rows)),
    'assets_by_period':dict(Counter(r['period'] for r in rows)),
    'role_cross_tab':[{ 'gp_role':gp,'asset_role':asset,'assets':sum(r['gp_role']==gp and r['asset_role']==asset for r in rows)} for gp in ['main','buffer'] for asset in ['main','buffer']],
}
(ROOT/'reports').mkdir(exist_ok=True)
(ROOT/'reports/Odisha_Sample_Summary.json').write_text(json.dumps(summary,indent=2)+'\n')
with (ROOT/'reports/Odisha_GP_Targets.csv').open('w',newline='',encoding='utf-8') as f:
    writer=csv.writer(f);writer.writerow(['district','block','gram_panchayat','gp_role','main_assets','buffer_assets','total_assets'])
    for block,gp in sorted(gps):
        group=[r for r in rows if r['block']==block and r['gram_panchayat']==gp]
        if len({r['gp_role'] for r in group})!=1:raise ValueError(f'Inconsistent GP role: {block}, {gp}')
        writer.writerow([group[0]['district'],block,gp,group[0]['gp_role'],sum(r['asset_role']=='main' for r in group),sum(r['asset_role']=='buffer' for r in group),len(group)])
print(json.dumps({k:summary[k] for k in ['assets','gps','blocks','gp_counts_by_role','assets_by_asset_role']}))
