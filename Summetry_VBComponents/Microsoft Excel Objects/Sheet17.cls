VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Sheet17"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Option Explicit

Private Sub Worksheet_Activate()
    ' Refresh the report whenever the sheet is activated.
    ' Always shows current data; no separate refresh button.
    modReports.BuildTaxTransReport
End Sub

Private Sub Worksheet_Change(ByVal target As Range)
    Dim errNum As Long
    Dim errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean

    On Error GoTo ChangeError
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents

    ' Only fire when the Year named range is the changed cell
    If Intersect(target, ThisWorkbook.names("TX_Year").RefersToRange) Is Nothing Then Exit Sub

    Application.EnableEvents = False
    modReports.BuildTaxTransReport
    Application.EnableEvents = entryEvents
    Exit Sub

ChangeError:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "Tax report year change", errNum, errDesc, entryDepth, entryEvents, Me
End Sub
