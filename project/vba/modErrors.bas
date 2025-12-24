Attribute VB_Name = "modErrors"
Option Explicit

' Centralized error handler for public entry points.
Public Sub HandleError(ByVal procName As String)
    Dim msg As String
    msg = "Error in " & procName & ": " & Err.Number & " - " & Err.Description
    
    On Error Resume Next
    LogEvent procName, "FAIL", Err.Number & " - " & Err.Description
    MsgBox msg, vbCritical, "Automation Error"
End Sub
