VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Sheet6"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
'===============================================================================
' Sheet Module: Bank Reconciliation
' Purpose: Worksheet event handlers for the Bank Reconciliation worksheet
'===============================================================================
' The reconciliation list's position comes from its own module.
' No hardcoded row/column constants.
'===============================================================================

Option Explicit

Private Sub Worksheet_Change(ByVal target As Range)
    ' Handles the list's Clr check boxes, and the account dropdown, which
    ' draws the reconciliation again
    Dim errNum As Long, errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean

    On Error GoTo ChangeFail
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents

    ' --- The list's Clr check boxes: each one clicked marks its entry
    ' cleared or not; a Delete or paste over them is undone ---
    Dim boxCells As Range, boxCell As Range
    Set boxCells = Intersect(target, modBankReconciliation.ClearedBoxRange())
    If Not boxCells Is Nothing Then
        Application.EnableEvents = False
        If modFinance.BoxEditUndone(boxCells) Then
            Application.EnableEvents = entryEvents
            Exit Sub
        End If
        For Each boxCell In boxCells.Cells
            modBankReconciliation.ClearedBoxChanged boxCell.row
        Next boxCell
        Application.EnableEvents = entryEvents
        Exit Sub
    End If

    If target.Cells.count > 1 Then Exit Sub

    ' Revert spacer-row category selections (Fees / Interest / Credits). A
    ' failure is passed on to the handler below, which reports it.
    modFinance.RevertCategorySpacerSelection Me, target

    If Not Intersect(target, Me.Range("ReconcilAccount")) Is Nothing Then
        Application.EnableEvents = False
        modBankReconciliation.RefreshReconciliation
        Application.EnableEvents = True
    End If

    ' The cleared summary and the difference are native formulas;
    ' statement-field edits recalculate them without VBA.
    Exit Sub

ChangeFail:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "Bank Reconciliation change", errNum, errDesc, entryDepth, entryEvents, Me
End Sub
