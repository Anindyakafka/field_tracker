# Asset audit field tracker

Workbooks for monitoring asset-audit submissions, coverage, findings, and surveyor productivity. The Odisha tracker uses the supplied SurveyCTO form and asset sample; the Bihar workbook provides a worked example with 53 historical submissions.

The workbooks retain nine sheets, the template's grouped count/percentage layout, and light pastel colours. Odisha has panels for all ten sample asset codes. Formulas use standard Excel and Google Sheets functions, without macros or external workbook links.

## Start here

- [Odisha field tracker](output/Odisha_Asset_Audit_Tracker.xlsx): sampled assignments are loaded; the first sheet is ready for audit submissions.
- [Bihar worked example](output/Bihar_Asset_Audit_Example.xlsx): 53 historical submissions.
- [Complete field package](output/Asset_Audit_Tracker_Package.zip): workbooks, import helper, sidecars, guide, and validation report.
- [Field guide](docs/Tracker_Guide.txt), [validation results](reports/Validation.txt), and [GP targets](reports/Odisha_GP_Targets.csv).

## Odisha sample and reserve roles

The source contains **1,289 unique assets across 83 GPs, 10 blocks, and 3 districts**. It has four asset classes and ten asset codes: `AV`, `DP`, `IC`, `IF`, `LD`, `OP`, `RC`, `RS`, `WC`, and `WH`.

GP role and asset role are separate sampling dimensions:

| GP role | GPs | Main assets | Buffer assets | Total listed assets |
| --- | ---: | ---: | ---: | ---: |
| Main | 50 | 400 | 377 | 777 |
| Buffer | 33 | 264 | 248 | 512 |
| All | 83 | 664 | 625 | 1,289 |

The tracker initially includes **all GPs**. Change `SurveyCTO_lookup_sheet!B4` to `main`, `buffer`, or `all` to change targets. Every sampled asset remains in **Asset List**; its `active` column shows whether its GP is in scope.

Main/buffer dashboard columns refer to **asset role**, mapped to `asset_status` codes `1`/`2`. They do not refer to GP role or audit completion. For the primary sample of main assets in main GPs, select `main` GP scope and read the **Main sample** target: **400**. The **All assets** target also includes the 377 reserve assets in those GPs.

With no Odisha submissions loaded, submitted assets are zero and coverage is 0%. GP scope affects targets and assigned-asset coverage; findings still show every received submission, including out-of-scope GPs. Sample/preload rows alone never count as audits.

## Directory map

```text
field_tracker/
├── README.md
├── LICENSE
├── requirements.txt
├── .gitignore
├── data/
│   ├── raw/                           # Original inputs, unchanged
│   │   ├── bihar/
│   │   │   └── br_asset_audit_bihar_v1.dta
│   │   └── odisha/
│   │       └── odisha_assets_prefill.csv
│   └── processed/                     # Derived data and paste-ready example
│       ├── bihar_audit_records.json
│       └── Bihar_aligned_data.xlsx
├── forms/
│   └── BR_Odisha_pilot_asset_audit.xlsx
├── templates/
│   └── ww_main_survey_tracker.xlsx
├── config/
│   ├── tracker_settings.json           # Default GP scope for a rebuild
│   ├── form_schema.json                # Extracted XLSForm metadata
│   ├── raw_headers.json                # Ordered raw tracker columns
│   ├── numeric_fields.json             # Numeric response-code fields
│   └── source_checksums.json           # Original-input SHA-256 checksums
├── scripts/
│   ├── extract_sources.py              # Refresh schemas and historical snapshot
│   ├── summarize_sample.py             # Check sample IDs and summarize GP targets
│   ├── build_tracker.py                # Generate both workbooks
│   ├── prepare_audit_data.py            # Align new CTO exports for pasting
│   ├── recalculate.ps1                 # Calculate in desktop Excel on Windows
│   └── package_release.py              # Bundle the field release
├── tests/
│   ├── make_fixture.py                 # Revisit, duplicate and missing-data fixture
│   ├── test_import.py                  # Text IDs, numeric codes, header mapping
│   ├── validate_tracker.py             # Check calculated results against sources
│   └── artifacts/                      # Generated local tests; ignored by Git
├── docs/
│   └── Tracker_Guide.txt
├── reports/
│   ├── Odisha_Sample_Summary.json
│   ├── Odisha_GP_Targets.csv
│   └── Validation.txt
├── output/                             # Field deliverables only
│   ├── Odisha_Asset_Audit_Tracker.xlsx
│   ├── Bihar_Asset_Audit_Example.xlsx
│   └── Asset_Audit_Tracker_Package.zip
└── archive/
    └── initial_checks/                 # Earlier exploration; outside the build
```

Original source files were moved without changing their contents. Validation checks their SHA-256 hashes. Derived snapshots in `data/processed` and `config` let the workbook builder run without rereading Stata data each time. Archived diagnostic scripts are historical records and are not maintained build commands.

## Workbook sheets

| Sheet | Purpose |
| --- | --- |
| `data` | First sheet; incoming audit-export values |
| `Audit Progress by Type` | Submissions, active targets, coverage and findings by asset code |
| `Audit Progress by GP` | Summary plus block/GP targets and coverage, including unvisited GPs |
| `Surveyor Productivity` | Daily counts and seven-calendar-day averages |
| `Asset Findings by Type` | Construction, access, water, wells, plantations and confidence |
| `Asset Findings by GP` | Findings summary and GP detail |
| `Surveyor QA` | Missing-photo and review-flag counts by day |
| `Asset List` | Assignment metadata, separate GP/asset roles, active scope and visit status |
| `SurveyCTO_lookup_sheet` | Reporting date, GP scope, type panels, optional device roster and QA checks |

## Sample-to-tracker mapping

| Source field | Assignment field / use |
| --- | --- |
| `assetid_key` | `asset_id`, stored as text; matches incoming audit `asset_id` |
| `block`, `gram_panchayat` | Block/GP grouping; matches audit `curr_block`, `curr_gp` |
| `asset_code` | `asset_type`; Odisha's form pulls this code into audit `asset_type` |
| `asset_class4` | `asset_class` |
| `asset_role` | Preserved as `asset_role`; main maps to status 1, buffer to status 2 |
| `gp_role` | Preserved separately; lookup B4 controls whether the GP is active |
| `district`, `period`, `workcode`, `assetname` | Assignment context |
| Visit-order fields, coordinates, category, FY and photo fields | Retained in assignment metadata |

The original CSV remains the complete source. Its blank `found` fields are not treated as audit results. The tracker imports assignments from this CSV; it does not deploy or modify the SurveyCTO form.

## Google Sheets and routine data updates

Upload the XLSX to Drive, open it with Google Sheets, then choose **File → Save as Google Sheets**. See [Google's import instructions](https://support.google.com/docs/answer/9331167). Workbooks have been recalculated in Excel; a live import into a connected Google account has not been tested.

Install dependencies in your chosen Python environment. Python 3.13 was used for source extraction in this environment. Run commands from the repository root:

```powershell
python -m pip install -r requirements.txt
python scripts/prepare_audit_data.py path/to/cto_export.csv --out data/processed/latest_audit_aligned.xlsx
```

The helper accepts CSV, XLSX or DTA. It normalizes header case, preserves text IDs, converts numeric response codes, and writes columns in tracker order. `KEY` becomes `key`; `asset_present_MIS` becomes `asset_present_mis`. Export response **codes**, not value labels. The helper refuses to overwrite an existing output file; choose a new name for each download.

Open the aligned workbook and copy its data rows. Clear previous **raw data values only** in the tracker's `data` sheet, then paste **values only** from `A2`. Clear trailing old rows when replacing a longer download with a shorter one. Preserve headers and hidden formula columns; do not replace the entire tab.

Productivity uses **device ID** by default, as requested. Optional row-level `surveyor_name` or a device-to-name roster in lookup `J:K` can be supplied later. Lookup `B3` defaults to the latest survey date; use `=TODAY()` for the current field week.

## Rebuild and validate

New builds use `config/tracker_settings.json` for the default GP scope. Rebuilding replaces generated workbooks and any manual edits in them. Keep ongoing field data separately before rebuilding.

```powershell
# Optional: refresh derived metadata after source changes
python scripts/extract_sources.py

python scripts/summarize_sample.py
python scripts/build_tracker.py
python tests/test_import.py
python tests/make_fixture.py

# Make the main-GP scope test workbook
python -c "import openpyxl; w=openpyxl.load_workbook('output/Odisha_Asset_Audit_Tracker.xlsx'); w['SurveyCTO_lookup_sheet']['B4']='main'; w.save('tests/artifacts/odisha_main_scope.xlsx')"

# Requires Windows and installed desktop Excel
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/recalculate.ps1 -IncludeTests
python tests/validate_tracker.py
python scripts/package_release.py
```

Python writes formulas but does not calculate their results. Recalculate before running the cached-results validator or packaging a release. Excel or Google Sheets also calculates formulas when a workbook opens.

Checks cover sample IDs and role mappings, targets across ten codes and 83 GPs, the main-GP scope switch, historical totals, duplicate KEYs, repeat visits, timestamp ties, missing IDs/GPS, unvisited GPs, coverage arithmetic, formula errors, external links and original-input checksums.

## Definitions and limits

- **Submissions:** distinct nonempty KEYs; duplicate KEYs keep the last row. Repeat visits with new KEYs count as extra submissions.
- **Submitted assets/findings:** latest `submissiondate` per asset ID; ties keep the last row.
- **Coverage:** latest submitted assets whose IDs belong to the active assignment scope, divided by active assignments. A missing denominator gives a blank percentage.
- **Construction:** `asset_completed` describes physical construction; the form has no separate audit-complete flag.
- **Review flags:** missing identification/grouping/date/existence fields, invalid sample code, low enumerator confidence, or missing photo/GPS for an existing asset. Evidence checks assess presence, not authenticity.
- **Capacity:** 5,000 submission rows, 5,000 assignment rows, 200 block/GP combinations and 100 surveyors/devices. Extend related formulas and ranges together if these limits are exceeded.

The Bihar source has 24 records without an existence response; these remain missing. The supplied form has a missing `well_usable` choice list and contradictory relevance for `asset_not_found_reason`; details are in the field guide. The original form is retained unchanged.
