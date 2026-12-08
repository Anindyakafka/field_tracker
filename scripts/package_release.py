"""Bundle field workbooks, instructions and the standalone import helper."""
from pathlib import Path
from zipfile import ZipFile,ZIP_DEFLATED

ROOT=Path(__file__).resolve().parents[1]
files={
 'output/Odisha_Asset_Audit_Tracker.xlsx':'Odisha_Asset_Audit_Tracker.xlsx',
 'output/Bihar_Asset_Audit_Example.xlsx':'Bihar_Asset_Audit_Example.xlsx',
 'data/processed/Bihar_aligned_data.xlsx':'Bihar_aligned_data.xlsx',
 'scripts/prepare_audit_data.py':'prepare_audit_data.py',
 'config/raw_headers.json':'raw_headers.json',
 'config/numeric_fields.json':'numeric_fields.json',
 'docs/Tracker_Guide.txt':'Tracker_Guide.txt',
 'reports/Validation.txt':'Validation.txt',
 'reports/Odisha_Sample_Summary.json':'Odisha_Sample_Summary.json',
}
dest=ROOT/'output/Asset_Audit_Tracker_Package.zip'
with ZipFile(dest,'w',ZIP_DEFLATED) as package:
    for source,name in files.items():package.write(ROOT/source,name)
print(dest)
