# Installation guide

## Requirements
- Windows desktop Microsoft Excel with VBA support.
- Permission to run VBA macros under your organisation's IT policy.

## Import modules
1. Open `TeamWork_V1_Starter.xlsx`.
2. Save a copy as `TeamWork_V1.xlsm`.
3. Press Alt+F11.
4. In the VBA editor, choose File > Import File.
5. Import all `.bas` files from the `VBA` folder.
6. Close the VBA editor and press Alt+F8.
7. Run `SetupTeamWork`.

## First test
1. Add fictional employee rows to Employee_Master. Active must be `Yes`.
2. Add fictional SOW rows to SOW_Master.
3. Add a task to Task_Master. The Employee_ID must match an active employee.
4. Fill Employee_Input cells B3:B10.
5. Run `SubmitDailyWork`.
6. Confirm the new row appears in Daily_Work_Log and Audit_Log.

## Macros
- `SetupTeamWork`: checks required workbook sheets.
- `SubmitDailyWork`: validates and appends a daily work record.
- `AddTaskFromInput`: adds a task using prompts.
- `RefreshTeamWork`: recalculates and refreshes the workbook.
- `ExportDailyLogCSV`: exports the log to CSV.
- `OpenDailyLog` and `OpenTaskRegister`: navigate to lead data sheets.
