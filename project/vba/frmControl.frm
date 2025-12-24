VERSION 5.00
Begin VB.UserForm frmControl 
   Caption         =   "Control Panel"
   ClientHeight    =   5160
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7560
   LinkTopic       =   "UserForm1"
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnLoadSap 
      Caption         =   "Load SAP CSV"
      Height          =   360
      Left            =   180
      TabIndex        =   0
      Top             =   180
      Width           =   1800
   End
   Begin VB.CommandButton btnRefresh 
      Caption         =   "Refresh Dashboard"
      Height          =   360
      Left            =   180
      TabIndex        =   1
      Top             =   630
      Width           =   1800
   End
   Begin VB.CommandButton btnImportJson 
      Caption         =   "Import Customers JSON"
      Height          =   360
      Left            =   180
      TabIndex        =   2
      Top             =   1080
      Width           =   1800
   End
   Begin VB.ComboBox cboLang 
      Height          =   315
      Left            =   5580
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   180
      Width           =   1680
   End
   Begin VB.Label lblLang 
      Caption         =   "Language"
      Height          =   240
      Left            =   4560
      TabIndex        =   4
      Top             =   210
      Width           =   900
   End
End
Attribute VB_Name = "frmControl"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub btnImportJson_Click()
    ImportJsonCustomers
End Sub

Private Sub btnLoadSap_Click()
    ImportCsvInteractive
End Sub

Private Sub btnRefresh_Click()
    RunAll
End Sub

Private Sub UserForm_Initialize()
    cboLang.Clear
    cboLang.AddItem "EN"
    cboLang.AddItem "TR"
    cboLang.ListIndex = 0
    ApplyLanguage "EN"
End Sub

Private Sub cboLang_Change()
    ApplyLanguage cboLang.Value
End Sub

' Simple multi-language toggle using Config sheet key-value pairs.
Private Sub ApplyLanguage(ByVal lang As String)
    Dim ws As Worksheet
    Dim lastRow As Long, r As Long
    Dim key As String, target As String, textVal As String
    
    On Error GoTo ErrHandler
    
    Set ws = ThisWorkbook.Sheets("Config")
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    
    For r = 5 To lastRow
        key = CStr(ws.Cells(r, 1).Value)
        textVal = CStr(ws.Cells(r, IIf(lang = "TR", 3, 2)).Value)
        If Len(key) = 0 Then GoTo NextKey
        
        Select Case key
            Case "BTN_LOAD_SAP": btnLoadSap.Caption = textVal
            Case "BTN_REFRESH": btnRefresh.Caption = textVal
            Case "BTN_IMPORT_JSON": btnImportJson.Caption = textVal
            Case "LBL_LANG": lblLang.Caption = textVal
        End Select
NextKey:
    Next r
    Exit Sub
ErrHandler:
    HandleError "ApplyLanguage"
End Sub
