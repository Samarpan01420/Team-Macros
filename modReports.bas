Attribute VB_Name = "modReports"
Option Explicit

Public Sub ExportDailyLogCSV()
    Dim lo As ListObject, target As Variant, tempWB As Workbook
    Set lo = ThisWorkbook.Worksheets("Daily_Work_Log").ListObjects("tblDailyWorkLog")
    If lo.DataBodyRange Is Nothing Then
        MsgBox "No submissions exist to export.", vbInformation
        Exit Sub
    End If
    target = Application.GetSaveAsFilename("TeamWork_Log_Export.csv", "CSV Files (*.csv), *.csv")
    If target = False Then Exit Sub
    Set tempWB = Workbooks.Add(xlWBATWorksheet)
    lo.Range.Copy
    tempWB.Worksheets(1).Range("A1").PasteSpecial xlPasteValues
    Application.DisplayAlerts = False
    tempWB.SaveAs Filename:=CStr(target), FileFormat:=xlCSVUTF8
    tempWB.Close SaveChanges:=False
    Application.DisplayAlerts = True
    MsgBox "CSV export completed.", vbInformation
End Sub
