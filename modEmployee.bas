Attribute VB_Name = "modEmployee"
Option Explicit

Public Sub SubmitDailyWork()
    Dim ws As Worksheet, lo As ListObject, lr As ListRow
    Dim workDate As Variant, emp As String, task As String, stat As String
    Dim planned As Double, actual As Double, remaining As Double, entryID As String

    Set ws = ThisWorkbook.Worksheets("Employee_Input")
    Set lo = ThisWorkbook.Worksheets("Daily_Work_Log").ListObjects("tblDailyWorkLog")

    workDate = ws.Range("B3").Value
    emp = Trim$(CStr(ws.Range("B4").Value))
    task = Trim$(CStr(ws.Range("B5").Value))
    stat = Trim$(CStr(ws.Range("B9").Value))

    If Not IsDate(workDate) Or emp = "" Or task = "" Or stat = "" Then
        MsgBox "Enter a valid work date, Employee ID, Task ID and Status.", vbExclamation
        Exit Sub
    End If
    If Not IsNumeric(ws.Range("B6").Value) Or Not IsNumeric(ws.Range("B7").Value) Or Not IsNumeric(ws.Range("B8").Value) Then
        MsgBox "Planned, Actual and Remaining hours must be numeric.", vbExclamation
        Exit Sub
    End If

    planned = CDbl(ws.Range("B6").Value)
    actual = CDbl(ws.Range("B7").Value)
    remaining = CDbl(ws.Range("B8").Value)

    If planned < 0 Or actual < 0 Or remaining < 0 Or actual > 24 Then
        MsgBox "Hours must be non-negative. Actual hours for one task entry cannot exceed 24.", vbExclamation
        Exit Sub
    End If
    If Not IsValidEmployee(emp) Then
        MsgBox "Employee ID is not present as Active=Yes in Employee_Master.", vbExclamation
        Exit Sub
    End If
    If Not IsValidTask(task, emp) Then
        MsgBox "Task ID is not assigned to this employee in Task_Master.", vbExclamation
        Exit Sub
    End If
    If Not IsValidStatus(stat) Then
        MsgBox "Status must be Not Started, In Progress, Completed or On Hold.", vbExclamation
        Exit Sub
    End If

    entryID = "ENT-" & Format(Now, "yyyymmdd-hhnnss") & "-" & Format(lo.ListRows.Count + 1, "000")
    Set lr = lo.ListRows.Add
    With lr.Range
        .Cells(1, 1).Value = entryID
        .Cells(1, 2).Value = Now
        .Cells(1, 3).Value = CDate(workDate)
        .Cells(1, 4).Value = emp
        .Cells(1, 5).Value = task
        .Cells(1, 6).Value = planned
        .Cells(1, 7).Value = actual
        .Cells(1, 8).Value = remaining
        .Cells(1, 9).Value = stat
        .Cells(1, 10).Value = CStr(ws.Range("B10").Value)
    End With
    WriteAudit "SUBMIT", entryID, "Employee " & emp & " submitted task " & task
    ws.Range("B5:B10").ClearContents
    MsgBox "Submission saved. Entry reference: " & entryID, vbInformation
End Sub

Private Function IsValidEmployee(ByVal emp As String) As Boolean
    Dim lo As ListObject, c As Range
    Set lo = ThisWorkbook.Worksheets("Employee_Master").ListObjects("tblEmployees")
    If lo.DataBodyRange Is Nothing Then Exit Function
    For Each c In lo.ListColumns("Employee_ID").DataBodyRange.Cells
        If StrComp(Trim$(CStr(c.Value)), emp, vbTextCompare) = 0 Then
            IsValidEmployee = (LCase$(Trim$(CStr(c.Offset(0, 3).Value))) = "yes")
            Exit Function
        End If
    Next c
End Function

Private Function IsValidTask(ByVal taskID As String, ByVal emp As String) As Boolean
    Dim lo As ListObject, c As Range
    Set lo = ThisWorkbook.Worksheets("Task_Master").ListObjects("tblTasks")
    If lo.DataBodyRange Is Nothing Then Exit Function
    For Each c In lo.ListColumns("Task_ID").DataBodyRange.Cells
        If StrComp(Trim$(CStr(c.Value)), taskID, vbTextCompare) = 0 Then
            IsValidTask = (StrComp(Trim$(CStr(c.Offset(0, 1).Value)), emp, vbTextCompare) = 0)
            Exit Function
        End If
    Next c
End Function

Private Function IsValidStatus(ByVal value As String) As Boolean
    Select Case LCase$(Trim$(value))
        Case "not started", "in progress", "completed", "on hold"
            IsValidStatus = True
    End Select
End Function
