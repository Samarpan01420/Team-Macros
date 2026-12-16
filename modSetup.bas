Attribute VB_Name = "modSetup"
Option Explicit

Public Sub SetupTeamWork()
    'The supplied starter workbook already contains the required sheets and tables.
    'This routine verifies their presence and prepares the workbook for use.
    Dim required As Variant, i As Long
    required = Array("Employee_Master", "SOW_Master", "Task_Master", _
                     "Daily_Work_Log", "Audit_Log", "Employee_Input", "Lead_Dashboard")
    For i = LBound(required) To UBound(required)
        If Not SheetExists(CStr(required(i))) Then
            MsgBox "Required sheet missing: " & required(i), vbCritical
            Exit Sub
        End If
    Next i
    ApplyInputFormatting
    MsgBox "TeamWork setup check passed. Add employee, SOW and task master records before submitting entries.", vbInformation
End Sub

Private Function SheetExists(ByVal sheetName As String) As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(sheetName)
    SheetExists = Not ws Is Nothing
    On Error GoTo 0
End Function

Private Sub ApplyInputFormatting()
    With ThisWorkbook.Worksheets("Employee_Input")
        .Range("B3").NumberFormat = "dd-mmm-yyyy"
        .Range("B6:B8").NumberFormat = "0.0"
    End With
End Sub
