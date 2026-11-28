VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Sheet27"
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

    On Error Resume Next
    Set tbl = Me.ListObjects("tbl_Transactions")
    On Error GoTo ChangeFail

    If tbl Is Nothing Then Exit Sub
    If tbl.DataBodyRange Is Nothing Then Exit Sub
    If Intersect(target, tbl.DataBodyRange) Is Nothing Then Exit Sub

    ' Check if AccountID, Amount, or TransDate was changed
    If Not Intersect(target, tbl.ListColumns("AccountID").DataBodyRange) Is Nothing Then
        modCashFlow.RefreshCashFlowForecast
    ElseIf Not Intersect(target, tbl.ListColumns("Amount").DataBodyRange) Is Nothing Then
        modCashFlow.RefreshCashFlowForecast
    ElseIf Not Intersect(target, tbl.ListColumns("TransDate").DataBodyRange) Is Nothing Then
        modCashFlow.RefreshCashFlowForecast
    End If
    Exit Sub

ChangeFail:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "Transactions table change", errNum, errDesc, entryDepth, entryEvents
End Sub
