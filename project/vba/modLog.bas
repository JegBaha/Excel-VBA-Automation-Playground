Attribute VB_Name = "modLog"
Option Explicit

' Writes a log entry to the Log sheet. Sheet columns:
' A: Timestamp, B: User, C: Action, D: Status, E: Message
Public Sub LogEvent(ByVal action As String, ByVal status As String, ByVal msg As String)
    Dim ws As Worksheet
    Dim r As Long
    
    On Error GoTo ErrHandler
    
    Set ws = ThisWorkbook.Sheets("Log")
    r = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    
    ws.Cells(r, 1).Value = Now
    ws.Cells(r, 2).Value = Environ$("Username")
    ws.Cells(r, 3).Value = action
    ws.Cells(r, 4).Value = status
    ws.Cells(r, 5).Value = msg
    
    Exit Sub
    
ErrHandler:
    ' Avoid recursive logging on failure; show a basic message.
    MsgBox "Logging failed: " & Err.Description, vbExclamation
End Sub

' Keeps only recent log rows based on Config!B2 (LogRetentionDays).
Public Sub PruneLog()
    Dim wsLog As Worksheet
    Dim wsCfg As Worksheet
    Dim retention As Long
    Dim lastRow As Long
    Dim cutoff As Date
    Dim r As Long
    
    On Error GoTo ErrHandler
    
    Set wsLog = ThisWorkbook.Sheets("Log")
    Set wsCfg = ThisWorkbook.Sheets("Config")
    
    retention = CLng(wsCfg.Range("B2").Value)
    If retention <= 0 Then retention = 30
    
    cutoff = DateAdd("d", -retention, Date)
    lastRow = wsLog.Cells(wsLog.Rows.Count, 1).End(xlUp).Row
    
    For r = lastRow To 2 Step -1
        If wsLog.Cells(r, 1).Value < cutoff Then
            wsLog.Rows(r).Delete
        End If
    Next r
    
    Exit Sub
    
ErrHandler:
    MsgBox "PruneLog failed: " & Err.Description, vbExclamation
End Sub
