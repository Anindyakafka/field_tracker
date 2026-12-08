"""Align a SurveyCTO export to the tracker's raw data columns.

Usage: python prepare_audit_data.py export.csv
       python prepare_audit_data.py export.dta --out aligned.xlsx
XLSX output needs openpyxl. DTA input needs pandas. --out aligned.csv writes CSV.
"""
import argparse
import csv
from pathlib import Path


def main():
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument('source',type=Path)
    p.add_argument('--out',type=Path)
    args=p.parse_args()
    # Sidecar allows CSV alignment without spreadsheet libraries.
    import json
    config=Path(__file__).resolve().parent
    if not (config/'raw_headers.json').exists():config=config.parent/'config'
    headers=json.loads((config/'raw_headers.json').read_text())
    suffix=args.source.suffix.lower()
    if suffix=='.csv':
        with args.source.open(encoding='utf-8-sig',newline='') as f:rows=list(csv.DictReader(f))
    elif suffix=='.xlsx':
        import openpyxl
        ws=openpyxl.load_workbook(args.source,read_only=True,data_only=True).worksheets[0]
        it=ws.values;names=next(it);rows=[dict(zip(names,row)) for row in it if any(v is not None for v in row)]
    elif suffix=='.dta':
        import pandas
        df=pandas.read_stata(args.source,convert_categoricals=False)
        rows=json.loads(df.to_json(orient='records',date_format='iso'))
    else:p.error('Use CSV, XLSX, or DTA.')
    normalized=[];extras=set()
    for row in rows:
        row={str(k).strip().lower():v for k,v in row.items() if k is not None}
        extras.update(set(row)-set(headers))
        normalized.append({h:('' if row.get(h) is None else row.get(h,'')) for h in headers})
    if len(rows)>5000:p.error('This tracker has a 5,000-row capacity. Extend it before loading this export.')
    if not rows:p.error('No records found.')
    if not any(str(r.get('key','')).strip() for r in normalized):
        p.error('No KEY values found. Export submission IDs from SurveyCTO before loading the tracker.')
    dest=args.out or args.source.with_name(args.source.stem+'_tracker_aligned.xlsx')
    if dest.resolve()==args.source.resolve():p.error('Output must differ from source.')
    if dest.exists():p.error(f'Output already exists: {dest}. Choose another --out path.')
    dest.parent.mkdir(parents=True,exist_ok=True)
    if dest.suffix.lower()=='.csv':
        with dest.open('w',encoding='utf-8-sig',newline='') as f:
            writer=csv.DictWriter(f,fieldnames=headers);writer.writeheader();writer.writerows(normalized)
    elif dest.suffix.lower()=='.xlsx':
        import openpyxl
        from datetime import datetime
        wb=openpyxl.Workbook();ws=wb.active;ws.title='aligned_data';ws.append(headers)
        numeric=set(json.loads((config/'numeric_fields.json').read_text()))
        for row in normalized:
            vals=[]
            for h in headers:
                v=row[h]
                if v!='' and v is not None:
                    if h in ['asset_id','asset_id2','key','deviceid']:
                        v=str(int(v)) if isinstance(v,float) and v.is_integer() else str(v)
                    elif h in numeric:
                        try:v=float(v);v=int(v) if v.is_integer() else v
                        except (ValueError,TypeError):pass
                    elif h in ['survey_date_scto','submissiondate','starttime','endtime'] and isinstance(v,str):
                        try:v=datetime.fromisoformat(v.replace('Z','')).replace(tzinfo=None)
                        except ValueError:pass
                vals.append(v)
            ws.append(vals)
        wb.save(dest)
    else:p.error('Output must be .xlsx or .csv.')
    print(f'Wrote {len(rows)} rows to {dest}.')
    print('Paste values under the matching headers in data; preserve text IDs and hidden formula columns.')
    if extras:print('Export-only columns omitted:',', '.join(sorted(extras)))


if __name__=='__main__':main()
