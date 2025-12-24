Attribute VB_Name = "modMain1"
Option Explicit

' Entry point: load SAP export and refresh dashboard.
Public Sub RunAll()
On Error GoTo ErrHandler
    LoadSapExport
    RefreshDashboard
    PruneLog
    LogEvent "RunAll", "OK", "Completed full refresh"
    Exit Sub
ErrHandler:
    HandleError "RunAll"
End Sub

' Import a user-selected CSV to Raw_SAP.
Public Sub ImportCsvInteractive()
On Error GoTo ErrHandler
    Dim p As Variant
    p = Application.GetOpenFilename("CSV Files (*.csv),*.csv", , "Select SAP Export CSV")
    If p = False Then Exit Sub
    ThisWorkbook.Sheets("Config").Range("B1").Value = CStr(p)
    LoadSapExport
    Exit Sub
ErrHandler:
    HandleError "ImportCsvInteractive"
End Sub

' Import JSON customer master.
Public Sub ImportJsonCustomers()
On Error GoTo ErrHandler
    Dim p As Variant
    p = Application.GetOpenFilename("JSON Files (*.json),*.json", , "Select Customer JSON")
    If p = False Then Exit Sub
    ImportJsonToSheet CStr(p), "Customers"
    LogEvent "ImportJsonCustomers", "OK", CStr(p)
    Exit Sub
ErrHandler:
    HandleError "ImportJsonCustomers"
End Sub
