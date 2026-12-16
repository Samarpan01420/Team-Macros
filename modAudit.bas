Attribute VB_Name = "modAudit"
Option Explicit

Public Sub WriteAudit(ByVal actionName As String, ByVal recordID As String, ByVal details As String)
    Dim lo As ListObject, lr As ListRow
    Set lo = ThisWorkbook.Worksheets("Audit_Log").ListObjects("tblAuditLog")
    Set lr = lo.ListRows.Add
    With lr.Range
        .Cells(1, 1).Value = "AUD-" & Format(Now, "yyyymmdd-hhnnss") & "-" & Format(lo.ListRows.Count, "000")
        .Cells(1, 2).Value = Now
        .Cells(1, 3).Value = Environ$("Username")
        .Cells(1, 4).Value = actionName
        .Cells(1, 5).Value = recordID
        .Cells(1, 6).Value = details
    End With
End Sub
