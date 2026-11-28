VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Sheet4"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
' ============================================================
' Schedule & Pay Bills
' No hardcoded row or column numbers.
' Grid boundaries derived from TS_GridHeader named range.
' ============================================================

Option Explicit

' ============================================================
' Worksheet_Activate   Refresh grid on sheet activation
' ============================================================

Private Sub Worksheet_Activate()
    Dim errNum As Long, errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean

    On Error GoTo ActivateError
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents
    ' A scheduled transaction changed on another sheet since it was loaded
    ' here is cleared from the form, with a line saying so
    modScheduler.ClearFormIfScheduleChanged
    modScheduler.RefreshSchedulerGrid
    Exit Sub

ActivateError:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "Schedule & Pay Bills activate", errNum, errDesc, entryDepth, entryEvents, Me
End Sub

' ============================================================
' Worksheet_Change   Input field change handlers
' ============================================================

Private Sub Worksheet_Change(ByVal target As Range)
    Dim ws As Worksheet
    Dim errNum As Long
    Dim errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean

    On Error GoTo SafeExit
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents
    Set ws = Me

    If target.Cells.count > 1 Then Exit Sub

    ' Revert spacer-row category selections. A failure is passed on to the
    ' handler below, which reports it.
    modFinance.RevertCategorySpacerSelection ws, target

    ' ---- Source Type changed -> toggle sections ----
    If Not Intersect(target, ws.Range("TS_SourceType")) Is Nothing Then
        Application.EnableEvents = False
        modScheduler.ToggleSchedulerSourceType
        Application.EnableEvents = True
        Exit Sub
    End If

    ' ---- Payee changed -> payee memory fills an empty Category ----
    If Not Intersect(target, ws.Range("TS_Payee")) Is Nothing Then
        Application.EnableEvents = False
        modScheduler.OnPayeeChanged
        Application.EnableEvents = True
        Exit Sub
    End If

    ' ---- CC Account changed ----
    If Not Intersect(target, ws.Range("TS_CCAccount")) Is Nothing Then
        Application.EnableEvents = False
        modScheduler.OnCCAccountChanged
        Application.EnableEvents = True
        Exit Sub
    End If

    ' ---- CC Amount Option changed ----
    If Not Intersect(target, ws.Range("TS_CCAmountOption")) Is Nothing Then
        Application.EnableEvents = False
        modScheduler.OnCCAmountOptionChanged
        Application.EnableEvents = True
        Exit Sub
    End If

    ' ---- Loan Account changed ----
    If Not Intersect(target, ws.Range("TS_LoanAccount")) Is Nothing Then
        Application.EnableEvents = False
        modScheduler.OnLoanAccountChanged
        Application.EnableEvents = True
        Exit Sub
    End If

    ' ---- HELOC Payment Option changed ----
    If Not Intersect(target, ws.Range("TS_HELOCAmountOption")) Is Nothing Then
        Application.EnableEvents = False
        modScheduler.OnHELOCAmountOptionChanged
        Application.EnableEvents = True
        Exit Sub
    End If

    ' ---- Frequency changed -> a HELOC payment's interest follows it ----
    If Not Intersect(target, ws.Range("TS_Frequency")) Is Nothing Then
        Application.EnableEvents = False
        modScheduler.OnFrequencyChanged
        Application.EnableEvents = True
        Exit Sub
    End If

    ' ---- Amount typed -> a card or HELOC payment's option becomes Custom ----
    If Not Intersect(target, ws.Range("TS_Amount")) Is Nothing Then
        Application.EnableEvents = False
        modScheduler.OnAmountChanged
        Application.EnableEvents = True
        Exit Sub
    End If

' No watch on the TS_SplitLine*Amt cells.
    ' TS_SplitTotal and TS_SplitDiff are now formula-driven and self-recalc.

    Exit Sub

SafeExit:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "Schedule & Pay Bills change", errNum, errDesc, entryDepth, entryEvents, ws
End Sub

' ============================================================
' Worksheet_BeforeDoubleClick   Grid row click toggles checkbox
' ============================================================

Private Sub Worksheet_BeforeDoubleClick(ByVal target As Range, Cancel As Boolean)
    Dim errNum As Long, errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean

    On Error GoTo DoubleClickFail
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents
    Dim gridHeader As Range
    On Error Resume Next
    Set gridHeader = Me.Range("TS_GridHeader")
    On Error GoTo DoubleClickFail
    If gridHeader Is Nothing Then Exit Sub

    Dim gridFirstRow As Long, gridFirstCol As Long, gridLastCol As Long
    gridFirstRow = gridHeader.row + 1
    gridFirstCol = gridHeader.Column
    gridLastCol = gridFirstCol + 11  ' Through ScheduleID column (offset 11)

    ' Only handle clicks within the grid data area
    If target.row < gridFirstRow Then Exit Sub
    If target.row > gridFirstRow + 99 Then Exit Sub
    If target.Column < gridFirstCol Then Exit Sub
    If target.Column > gridLastCol Then Exit Sub

    ' Check if row has data (ScheduleID populated at offset 11)
    Dim schedID As String
    schedID = modFinance.CellKey(Me.Cells(target.row, gridFirstCol + 11).Value)
    If schedID = "" Then Exit Sub

    Cancel = True

    modScheduler.HandleSchedulerDoubleClick target.row
    Exit Sub

DoubleClickFail:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "Schedule & Pay Bills double-click", errNum, errDesc, entryDepth, entryEvents, Me
End Sub
