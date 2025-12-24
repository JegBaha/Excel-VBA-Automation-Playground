Attribute VB_Name = "modIO"
Option Explicit

' Imports a CSV file into a target worksheet.
Public Sub ImportCsvToSheet(ByVal filePath As String, ByVal targetSheet As String)
On Error GoTo ErrHandler
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets(targetSheet)
    
    ws.Cells.Clear
    With ws.QueryTables.Add(Connection:="TEXT;" & filePath, Destination:=ws.Range("A1"))
        .TextFileParseType = xlDelimited
        .TextFileCommaDelimiter = True
        .TextFileTrailingMinusNumbers = True
        .Refresh BackgroundQuery:=False
        .Delete
    End With
    
    LogEvent "ImportCsvToSheet", "OK", filePath
    Exit Sub
ErrHandler:
    HandleError "ImportCsvToSheet"
End Sub

' Importssss a JSON file containing an array of objects into a sheet.
Public Sub ImportJsonToSheet(ByVal filePath As String, ByVal targetSheet As String)
On Error GoTo ErrHandler
    Dim jsonText As String
    Dim ws As Worksheet
    Dim f As Integer
    
    Set ws = ThisWorkbook.Sheets(targetSheet)
    ws.Cells.Clear
    
    f = FreeFile
    Open filePath For Input As #f
    jsonText = Input$(LOF(f), f)
    Close #f
    
    ' Basic parsing via ScriptControl (late-bound) to keep dependencies light.
    Dim sc As Object, items As Object, item As Object
    Set sc = CreateObject("MSScriptControl.ScriptControl")
    sc.Language = "JScript"
    sc.AddCode "function parse(json){return eval('(' + json + ')');}"
    Set items = sc.Run("parse", jsonText)
    
    Dim c As Integer, r As Long
    r = 1
    For Each item In items
        c = 1
        Dim key As Variant
        For Each key In item
            If r = 1 Then ws.Cells(1, c).Value = key
            ws.Cells(r + 1, c).Value = item(key)
            c = c + 1
        Next key
        r = r + 1
    Next item
    
    LogEvent "ImportJsonToSheet", "OK", filePath
    Exit Sub
ErrHandler:
    HandleError "ImportJsonToSheet"
End Sub

' Utility to clear and copy data from one sheet to another.
Public Sub CopySheet(ByVal sourceSheet As String, ByVal targetSheet As String)
On Error GoTo ErrHandler
    Dim wsSrc As Worksheet, wsDst As Worksheet
    Set wsSrc = ThisWorkbook.Sheets(sourceSheet)
    Set wsDst = ThisWorkbook.Sheets(targetSheet)
    
    wsDst.Cells.Clear
    wsSrc.UsedRange.Copy Destination:=wsDst.Range("A1")
    
    LogEvent "CopySheet", "OK", sourceSheet & " -> " & targetSheet
    Exit Sub
ErrHandler:
    HandleError "CopySheet"
End Sub
