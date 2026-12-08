ASSET AUDIT TRACKER

Odisha_Asset_Audit_Tracker.xlsx is the blank field workbook.
Bihar_Asset_Audit_Example.xlsx contains the 53 historical asset-audit submissions.
Both keep nine sheets, the template's grouped dashboard layout, and pastel coding.

GOOGLE SHEETS
Upload the XLSX to Google Drive, open it in Google Sheets, and select
File > Save as Google Sheets. No macros or Excel-only plugins are needed.
https://support.google.com/docs/answer/9331167

DATA UPDATES
The first sheet is data. Raw column headers follow the cleaned historical export,
with asset_gps and optional surveyor_name added. The Odisha form's asset_present_MIS
and export KEY are normalized to asset_present_mis and key.

To align an export:
  python prepare_audit_data.py your_export.csv
The script produces a typed XLSX so IDs remain text and response codes are numeric.
Open that aligned workbook, copy its data rows, then clear previous RAW data values
only in the tracker, and paste the aligned values from A2.
Preserve the header row and hidden formula columns. Do not replace the entire tab.
There is room for 5,000 data rows. Codes must remain numeric; asset IDs and KEYs
must remain text. Use the aligned XLSX to avoid CSV conversion changing ID types.

Use the XLSX import option in prepare_audit_data.py to retain dates as entered.
SurveyCTO numeric codes should be exported as codes, not value labels.

ASSIGNMENTS AND SURVEYORS
No Odisha assignment preload was supplied. Enter its unique asset IDs in Asset List,
with block, gram_panchayat, asset_type and asset_status (1 main; 2 buffer).
Coverage stays blank without an assigned denominator. Duplicate roster IDs are pink.
The assignment list must contain one row per asset; remove duplicates before using targets.

The form has no surveyor identity field. Enter device-to-surveyor names in lookup
columns J:K, or supply optional row-level surveyor_name. Otherwise device ID is used.
A device shared by surveyors cannot distinguish their work without row-level names.

DEFINITIONS
Submitted records deduplicate KEY (last row kept). Repeat visits with new KEYs count
as additional submissions. Asset dashboards use the latest submissiondate per asset;
ties use the last row. Missing asset IDs are shown in lookup QA checks.
asset_completed measures physical construction; the form has no audit-complete flag.
Percentages are shares of submitted assets within each panel, not completion rates.
Coverage counts submitted IDs that occur in the assignment roster.
QA evidence checks presence only; they do not certify photo or GPS authenticity.
In the Bihar source, 24 historical records have no asset_exists response. Those are
reported as missing responses; their other findings remain visible as recorded.

The reference date in lookup B3 starts at the latest survey date. Replace it with
=TODAY() for monitoring the current calendar week. Blank Odisha starts at TODAY().
Seven type detail panels are editable in lookup G2:G8; Overall always counts all types.
GP tables support 200 block/GP combinations; productivity supports 100 surveyors/devices.
The lookup sheet has full definitions, settings and data quality checks.

FORM ISSUES OBSERVED
The supplied form defines well_usable but has no corresponding well_usable choice list.
Usable-well code 3 comes from the historical export and should be confirmed before
Odisha deployment. No tracker result should be read as proof that the form validates.
asset_not_found_reason requires asset_exists=2 AND asset_present_MIS=2, while
asset_present_MIS is only shown for asset_exists=1. That relevance is contradictory;
the tracker does not depend on the reason field for its headline counts.
