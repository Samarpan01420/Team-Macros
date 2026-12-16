# Data model

## Employee_Master / tblEmployees
Employee_ID, Employee_Name, Role, Active

## SOW_Master / tblSOW
SOW_ID, SOW_Name, Active

## Task_Master / tblTasks
Task_ID, Employee_ID, SOW_ID, Task_Description, Original_Estimate_Hours, Created_Date, Task_Status

## Daily_Work_Log / tblDailyWorkLog
Entry_ID, Submitted_At, Work_Date, Employee_ID, Task_ID, Planned_Hours, Actual_Hours, Remaining_Hours, Status, Comments

One row represents one employee's daily update for one task. Actual_Hours means hours charged on that Work_Date. Each submission appends a new row.

## Audit_Log / tblAuditLog
Audit_ID, Event_Timestamp, User_Name, Action, Record_ID, Details

## Metrics
- Daily charging variance = actual hours - planned hours.
- Forecast at completion for a task = sum of actual hours for that task + latest remaining estimate for that task.
- Forecast variance = forecast at completion - original estimate.
- Do not sum Remaining_Hours across all historical daily entries. Use the latest remaining estimate per Task_ID.
- Do not treat hours variance as an employee performance score.
