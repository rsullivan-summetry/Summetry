VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Sheet8"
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
    Dim rngStrategy As Range

    ' --- An Include in Plan check box: the account joins or leaves the
    ' plan, which is worked out again (once, however many boxes changed).
    ' A box on a row with no account is emptied again; a Delete or paste
    ' over the boxes is undone. ---
    Dim boxCells As Range, boxCell As Range
    Dim boxAccountID As String
    Dim anyAccount As Boolean
    Set boxCells = Intersect(target, modDebtPlan.IncludeBoxRange())
    If Not boxCells Is Nothing Then
        Application.EnableEvents = False
        If modFinance.BoxEditUndone(boxCells) Then
            Application.EnableEvents = entryEvents
            Exit Sub
        End If
        anyAccount = False
        For Each boxCell In boxCells.Cells
            boxAccountID = modDebtPlan.IncludeBoxAccountID(boxCell.row)
            If boxAccountID = "" Then
                boxCell.ClearContents
            Else
                modDebtPlan.SetAccountInPlan boxAccountID, modFinance.IsYesOrTrue(boxCell.Value), False
                anyAccount = True
            End If
        Next boxCell
        ' The plan is worked out again and the grid drawn from it
        If anyAccount Then modDebtPlan.RefreshDebtPlan
        Application.EnableEvents = entryEvents
        Exit Sub
    End If

    On Error Resume Next
    Set rngStrategy = ThisWorkbook.names("Config_Strategy").RefersToRange
    On Error GoTo ChangeFail

    If Not rngStrategy Is Nothing Then
        If Not Intersect(target, rngStrategy) Is Nothing Then
            Application.EnableEvents = False
            modDebtPlan.RefreshDebtPlan
            Application.EnableEvents = True
        End If
    End If
    Exit Sub

ChangeFail:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "Debt Reduction change", errNum, errDesc, entryDepth, entryEvents, Me
End Sub

' Showing the sheet - its tab or a navigation button - works the debt plan
' out again, as Refresh Plan does, so the grid lists every loan and card as
' they stand now.
Private Sub Worksheet_Activate()
    Dim errNum As Long, errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean

    On Error GoTo ActivateFail
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents
    modDebtPlan.RefreshDebtPlan
    Exit Sub

ActivateFail:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "Debt Reduction activate", errNum, errDesc, entryDepth, entryEvents, Me
End Sub
