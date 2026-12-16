Attribute VB_Name = "modLead"
Option Explicit

Public Sub RefreshTeamWork()
    Application.ScreenUpdating = False
    Application.CalculateFull
    ThisWorkbook.RefreshAll
    ThisWorkbook.Worksheets("Lead_Dashboard").Activate
    Application.ScreenUpdating = True
    MsgBox "Dashboard formulas and workbook connections refreshed.", vbInformation
End Sub

Public Sub OpenDailyLog()
    ThisWorkbook.Worksheets("Daily_Work_Log").Activate
    If ActiveSheet.AutoFilterMode Then ActiveSheet.AutoFilterMode = False
    ThisWorkbook.Worksheets("Daily_Work_Log").Range("A1").Select
End Sub

Public Sub OpenTaskRegister()
    ThisWorkbook.Worksheets("Task_Master").Activate
    ThisWorkbook.Worksheets("Task_Master").Range("A1").Select
End Sub
