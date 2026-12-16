# TeamWork V1.0
An Excel Desktop + VBA starter application for daily team work entries and lead-level workload visibility.

## Included
- `Excel/TeamWork_V1_Starter.xlsx`: preformatted workbook with input sheet, master tables, daily log, dashboard, reports and configuration.
- `VBA/`: importable VBA modules.
- `Documentation/`: installation, data model and operating notes.
- `Sample_Data/`: fictional CSV master records for testing.

## Setup
1. Open the starter workbook in Windows Excel Desktop.
2. Save As `TeamWork_V1.xlsm` (Excel Macro-Enabled Workbook).
3. Press Alt+F11.
4. In the VBA editor, use File > Import File and import every `.bas` file in `VBA`.
5. Run `SetupTeamWork` from the Macros dialog. It checks the workbook structure.
6. Populate Employee_Master, SOW_Master and Task_Master using fictional test data first.
7. In Employee_Input, enter date, employee ID, task ID, planned/actual/remaining hours and status.
8. Run `SubmitDailyWork`.
9. Use `RefreshTeamWork` to refresh the dashboard.

## Important
This is a local single-workbook prototype. It is not a secure or concurrent multi-user database. A shared `.xlsm` file is not recommended for simultaneous team submissions. Select an organisation-approved backend before deployment. Do not upload company confidential data or employee records to a personal/public GitHub repository.
