VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Sheet23"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Option Explicit
Private Sub Worksheet_Change(ByVal target As Range)
    Dim errNum As Long, errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean

    On Error GoTo ChangeFail
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents
    Dim tbl As ListObject
    Dim rngInclude As Range

    On Error Resume Next
    Set tbl = Me.ListObjects("tbl_Accounts")
    On Error GoTo ChangeFail

    If tbl Is Nothing Then Exit Sub
    If tbl.DataBodyRange Is Nothing Then Exit Sub

    ' Check if IncludeInDebtPlan column was changed
    On Error Resume Next
    Set rngInclude = tbl.ListColumns("IncludeInDebtPlan").DataBodyRange
    On Error GoTo ChangeFail

    If Not rngInclude Is Nothing Then
        If Not Intersect(target, rngInclude) Is Nothing Then
            Application.EnableEvents = False
            modDebtPlan.RefreshDebtPlan
            Application.EnableEvents = True
        End If
    End If
    Exit Sub

ChangeFail:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "Accounts table change", errNum, errDesc, entryDepth, entryEvents
End Sub
