Attribute VB_Name = "modTaskManager"
Option Explicit

Public Sub AddTaskFromInput()
    Dim taskID As String, emp As String, sow As String, descr As String
    Dim estimate As Variant, lo As ListObject, lr As ListRow
    taskID = Trim$(InputBox("Enter a unique Task ID:"))
    If taskID = "" Then Exit Sub
    emp = Trim$(InputBox("Enter assigned Employee ID:"))
    sow = Trim$(InputBox("Enter SOW ID:"))
    descr = Trim$(InputBox("Enter task description:"))
    estimate = InputBox("Enter original estimated hours:")
    If emp = "" Or sow = "" Or descr = "" Or Not IsNumeric(estimate) Or CDbl(estimate) < 0 Then
        MsgBox "Task details are incomplete or estimate is invalid.", vbExclamation
        Exit Sub
    End If
    Set lo = ThisWorkbook.Worksheets("Task_Master").ListObjects("tblTasks")
    If Not lo.ListColumns("Task_ID").DataBodyRange Is Nothing Then
        If Application.WorksheetFunction.CountIf(lo.ListColumns("Task_ID").DataBodyRange, taskID) > 0 Then
            MsgBox "Task ID already exists. Use a unique ID.", vbExclamation
            Exit Sub
        End If
    End If
    Set lr = lo.ListRows.Add
    With lr.Range
        .Cells(1, 1).Value = taskID
        .Cells(1, 2).Value = emp
        .Cells(1, 3).Value = sow
        .Cells(1, 4).Value = descr
        .Cells(1, 5).Value = CDbl(estimate)
        .Cells(1, 6).Value = Date
        .Cells(1, 7).Value = "Not Started"
    End With
    WriteAudit "TASK_CREATE", taskID, "Task allocated to " & emp
    MsgBox "Task added. Confirm Employee ID and SOW ID against master tables.", vbInformation
End Sub
