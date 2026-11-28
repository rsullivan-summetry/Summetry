VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Sheet28"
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
    Set tbl = Me.ListObjects("tbl_ScheduledTrans")
    On Error GoTo ChangeFail

    If tbl Is Nothing Then Exit Sub
    If Intersect(target, tbl.DataBodyRange) Is Nothing Then Exit Sub

    ' Check if IsActive, AccountID, or DestinationAccountID was changed
    If Not Intersect(target, tbl.ListColumns("IsActive").DataBodyRange) Is Nothing Then
        modCashFlow.RefreshCashFlowForecast
    ElseIf Not Intersect(target, tbl.ListColumns("AccountID").DataBodyRange) Is Nothing Then
        modCashFlow.RefreshCashFlowForecast
    ElseIf Not Intersect(target, tbl.ListColumns("DestinationAccountID").DataBodyRange) Is Nothing Then
        modCashFlow.RefreshCashFlowForecast
    ElseIf Not Intersect(target, tbl.ListColumns("EffectiveAmount").DataBodyRange) Is Nothing Then
        modCashFlow.RefreshCashFlowForecast
    ElseIf Not Intersect(target, tbl.ListColumns("NextDueDate").DataBodyRange) Is Nothing Then
        modCashFlow.RefreshCashFlowForecast
    ElseIf Not Intersect(target, tbl.ListColumns("Frequency").DataBodyRange) Is Nothing Then
        modCashFlow.RefreshCashFlowForecast
    End If
    Exit Sub

ChangeFail:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "Scheduled table change", errNum, errDesc, entryDepth, entryEvents
End Sub
