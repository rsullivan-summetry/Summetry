VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Sheet3"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
' ============================================================
' Account Register
' No hardcoded row or column numbers.
' Grid boundaries derived from AR_GridHeader named range.
' ============================================================

Option Explicit

' ============================================================
' Worksheet_Change   Filter dropdowns + section toggles
'  - triggers grid refresh on filter changes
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

    ' Changes covering several cells are ignored, except in the merged
    ' Payee/Payer, Transaction Type and search boxes, whose handlers accept
    ' a change reported for the whole box.
    If target.Cells.count > 1 Then
        If Intersect(target, ws.Range("EntryPayee")) Is Nothing Then
            If Intersect(target, ws.Range("EntryType")) Is Nothing Then
                If Intersect(target, ws.Range("EntrySearch")) Is Nothing Then Exit Sub
            End If
        End If
    End If

    ' Revert spacer-row category selections. A failure is passed on to the
    ' handler below, which reports it.
    modFinance.RevertCategorySpacerSelection ws, target

    ' ---- Account dropdown changed -> clear search, clear form, refresh grid ----
    If Not Intersect(target, ws.Range("AcctRegAccount")) Is Nothing Then
        Application.EnableEvents = False
        modAccountRegister.ResetSearchBox
        modAccountRegister.ClearEntryForm
        modAccountRegister.ResetGridRowLimit
        modAccountRegister.RefreshAccountRegisterGrid
        Application.EnableEvents = True
        Exit Sub
    End If

    ' ---- Date Range filter changed -> refresh grid (an emptied box gets
    ' back the choice the list then shows) ----
    If Not Intersect(target, ws.Range("EntryDateRange")) Is Nothing Then
        Application.EnableEvents = False
        If Trim$(modFinance.CellKey(ws.Range("EntryDateRange").Value)) = "" Then
            ws.Range("EntryDateRange").Value = "All Dates"
        End If
        modAccountRegister.RefreshAccountRegisterGrid
        Application.EnableEvents = True
        Exit Sub
    End If

    ' ---- Status filter changed -> refresh grid (an emptied box gets back
    ' the choice the list then shows) ----
    If Not Intersect(target, ws.Range("EntryStatusRange")) Is Nothing Then
        Application.EnableEvents = False
        If Trim$(modFinance.CellKey(ws.Range("EntryStatusRange").Value)) = "" Then
            ws.Range("EntryStatusRange").Value = "All Transactions"
        End If
        modAccountRegister.RefreshAccountRegisterGrid
        Application.EnableEvents = True
        Exit Sub
    End If

    ' ---- Payee changed -> payee memory fills an empty Category ----
    If Not Intersect(target, ws.Range("EntryPayee")) Is Nothing Then
        Application.EnableEvents = False
        modAccountRegister.OnPayeeChanged
        Application.EnableEvents = True
        Exit Sub
    End If

    ' ---- EntryType changed -> toggle transfer section ----
    If Not Intersect(target, ws.Range("EntryType")) Is Nothing Then
        Application.EnableEvents = False
        modAccountRegister.ToggleTransferSection
        Application.EnableEvents = True
        Exit Sub
    End If

     ' ---- CC Account changed ----
     If Not Intersect(target, ws.Range("AR_CCAccount")) Is Nothing Then
         Application.EnableEvents = False
         modAccountRegister.OnCCAccountChanged
         Application.EnableEvents = True
         Exit Sub
     End If

     ' ---- CC Amount Option changed ----
     If Not Intersect(target, ws.Range("AR_CCAmountOption")) Is Nothing Then
         Application.EnableEvents = False
         modAccountRegister.OnCCAmountOptionChanged
         Application.EnableEvents = True
         Exit Sub
     End If

    ' ---- An amount typed in a credit card payment's Amount box: Payment
    ' Option turns to Custom and the read-only Payment Amount shows it ----
    If Not Intersect(target, ws.Range("EntryAmount")) Is Nothing Then
        Application.EnableEvents = False
        modAccountRegister.OnCardAmountTyped
        Application.EnableEvents = True
        Exit Sub
    End If

    ' ---- Make Recurring toggle ----
    If Not Intersect(target, ws.Range("EntryMakeRecurring")) Is Nothing Then
        Application.EnableEvents = False
        modAccountRegister.ToggleMakeRecurring
        Application.EnableEvents = True
        Exit Sub
    End If

    ' ---- Search field: text entered or emptied. The list searches for
    ' whatever the box holds each time it is drawn ----
    If Not Intersect(target, ws.Range("EntrySearch")) Is Nothing Then
        Application.EnableEvents = False
        modAccountRegister.RefreshAccountRegisterGrid
        Application.EnableEvents = True
        Exit Sub
    End If


    Exit Sub

SafeExit:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "Account Register change", errNum, errDesc, entryDepth, entryEvents, ws
End Sub

' ============================================================
' Worksheet_BeforeDoubleClick   Grid row -> populate entry form
' Grid boundaries derived from AR_GridHeader named range.
' ============================================================

Private Sub Worksheet_BeforeDoubleClick(ByVal target As Range, Cancel As Boolean)
    Dim errNum As Long, errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean

    On Error GoTo DoubleClickFail
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents
    Dim gridHeader As Range
    On Error Resume Next
    Set gridHeader = Me.Range("AR_GridHeader")
    On Error GoTo DoubleClickFail
    If gridHeader Is Nothing Then Exit Sub

    Dim gridFirstRow As Long
    Dim gridFirstCol As Long
    Dim gridLastCol As Long

    gridFirstRow = gridHeader.row + 1
    gridFirstCol = gridHeader.Column
    gridLastCol = gridHeader.Column + 8

    ' Clickable depth is the SAME constant the populate routine uses,
    ' so every populated grid row is editable (a stale literal here
    ' once left the lower half of the grid unclickable).
    If target.row < gridFirstRow Or _
       target.row > gridFirstRow + modAccountRegister.DEFAULT_GRID_ROWS - 1 Then Exit Sub
    If target.Column < gridFirstCol Or target.Column > gridLastCol Then Exit Sub

    Dim transID As String
    transID = modFinance.CellKey(Me.Cells(target.row, gridHeader.Column + 10).Value)  ' AR_GC_TRANSID offset

    If transID = "" Then Exit Sub

    Cancel = True

    modAccountRegister.PopulateEntryForm transID
    Exit Sub

DoubleClickFail:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "Account Register double-click", errNum, errDesc, entryDepth, entryEvents, Me
End Sub

' ============================================================
' Worksheet_Activate   Refresh grid on activation
' ============================================================

Private Sub Worksheet_Activate()
    Dim errNum As Long, errDesc As String
    On Error GoTo ActivateError

    ' If no account selected, prompt
    Dim acctName As String
    acctName = modFinance.CellKey(Me.Range("AcctRegAccount").Value)
    If acctName = "" Or acctName = "Select Account..." Then
        Me.Range("AcctRegAccount").Select
        Exit Sub
    End If

    modAccountRegister.RefreshAccountRegisterGrid
    Exit Sub

ActivateError:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "Account Register activate error: " & errNum & " - " & errDesc
    On Error Resume Next
    modFinance.EndBatch True
    Application.EnableEvents = True
    On Error GoTo 0
End Sub

