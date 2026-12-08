# field_tracker

Asset-audit trackers adapted from the survey tracker template, with nine sheets,
pastel dashboard panels, and standard formulas supported by Excel and Google Sheets.

- `output/Odisha_Asset_Audit_Tracker.xlsx`: blank Odisha field tracker.
- `output/Bihar_Asset_Audit_Example.xlsx`: example populated with 53 historical submissions.
- `output/Tracker_Readme.txt`: import instructions, metric definitions, and form observations.
- `output/prepare_audit_data.py`: aligns future SurveyCTO exports, retaining text IDs and numeric response codes.
- `output/Validation.txt`: checks performed in Excel and against the source data.

The first sheet holds raw data. Six dashboard sheets track progress, findings,
surveyor productivity and QA. The last two sheets hold assignments and settings.
Targets await the Odisha assignment preload; device ID identifies surveyors by default.

Build and validation scripts are in `tracker_checks`. Run them from this directory.
`python tracker_checks/build_tracker.py` rebuilds the two workbooks using openpyxl.
The saved deliverables have also been recalculated in Microsoft Excel.
Original source files are retained unchanged.
