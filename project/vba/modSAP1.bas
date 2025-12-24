Attribute VB_Name = "modSAP1"
Option Explicit

' Loads mock SAP export from Config!B1 and stages it.
Public Sub LoadSapExport()
On Error GoTo ErrHandler
    Dim p As String
    p = ThisWorkbook.Sheets("Config").Range("B1").Value
    ImportCsvToSheet p, "Raw_SAP"
    TransformSapData
    LogEvent "LoadSapExport", "OK", "SAP mock loaded"
    Exit Sub
ErrHandler:
    HandleError "LoadSapExport"
End Sub

' Basic transformation: copy Raw_SAP to Staging and add derived columns.
Public Sub TransformSapData()
On Error GoTo ErrHandler
    Dim wsSrc As Worksheet, wsDst As Worksheet
    Set wsSrc = ThisWorkbook.Sheets("Raw_SAP")
    Set wsDst = ThisWorkbook.Sheets("Staging")
    
    wsDst.Cells.Clear
    wsSrc.UsedRange.Copy Destination:=wsDst.Range("A1")
    
    Dim lastRow As Long
    lastRow = wsDst.Cells(wsDst.Rows.Count, 1).End(xlUp).Row
    
    wsDst.Range("I1").Value = "Year"
    wsDst.Range("J1").Value = "Month"
    wsDst.Range("K1").Value = "ValueEUR"
    
    wsDst.Range("I2:I" & lastRow).Formula = "=YEAR(H2)"
    wsDst.Range("J2:J" & lastRow).Formula = "=TEXT(H2,""yyyy-mm"")"
    wsDst.Range("K2:K" & lastRow).Formula = "=IF(E2=""EUR"",F2,IF(E2=""USD"",F2*0.9,F2))"
    
    wsDst.Range("A1:K" & lastRow).Value = wsDst.Range("A1:K" & lastRow).Value
    
    LogEvent "TransformSapData", "OK", "Staged data"
    Exit Sub
ErrHandler:
    HandleError "TransformSapData"
End Sub

' Refreshes dashboard pivot/chart objects.
Public Sub RefreshDashboard()
On Error GoTo ErrHandler
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Sheets
        Dim pt As PivotTable
        For Each pt In ws.PivotTables
            pt.RefreshTable
        Next pt
    Next ws
    LogEvent "RefreshDashboard", "OK", "Dashboard refreshed"
    Exit Sub
ErrHandler:
    HandleError "RefreshDashboard"
End Sub
