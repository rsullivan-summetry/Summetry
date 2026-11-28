VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Sheet5"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Option Explicit

Private Sub Worksheet_Activate()
    ' Refresh grid on sheet entry; reset to neutral if no action selected
    Dim errNum As Long, errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean

    On Error GoTo ActivateFail
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents
    Application.EnableEvents = False

    Dim modeVal As String
    On Error Resume Next
    modeVal = Trim(CStr(Me.Range("AM_Action").Value))
    On Error GoTo ActivateFail

    ' If action is empty or "Select Action...", reset to neutral
    If Len(modeVal) = 0 Or modeVal = "Select Action..." Then
        modAccountMgmt.AM_Clear
    Else
        ' An account changed on another sheet since it was loaded here is
        ' cleared from the form, with a line saying so
        modAccountMgmt.ClearFormIfRecordChanged
    End If

    modAccountMgmt.AM_RefreshGrid
    On Error Resume Next
    Me.Shapes("btnSetupLoanPayment").visible = False
    On Error GoTo ActivateFail

    Application.EnableEvents = True
    Exit Sub

ActivateFail:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "Account Manager activate", errNum, errDesc, entryDepth, entryEvents, Me
End Sub

Private Sub Worksheet_Change(ByVal target As Range)
    ' Monitor AM_Action dropdown and AM_AccountType dropdown
    Dim errNum As Long, errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean

    On Error GoTo ChangeFail
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents

    If target.Cells.count > 1 Then Exit Sub

    ' Revert spacer-row category selections (escrow grid dropdowns). A
    ' failure is passed on to the handler below, which reports it.
    modFinance.RevertCategorySpacerSelection Me, target

    Dim actionRng As Range
    Dim typeRng As Range

    On Error Resume Next
    Set actionRng = Me.Range("AM_Action")
    Set typeRng = Me.Range("AM_AccountType")
    On Error GoTo ChangeFail

    ' Check if changed cell is the Action dropdown
    If Not actionRng Is Nothing Then
        If Not Intersect(target, actionRng) Is Nothing Then
            Application.EnableEvents = False
            modAccountMgmt.AM_OnActionChange
            Application.EnableEvents = True
            Exit Sub
        End If
    End If

    ' Check if changed cell is the Show Closed dropdown
    Dim closedRng As Range
    On Error Resume Next
    Set closedRng = Me.Range("AM_ShowClosed")
    On Error GoTo ChangeFail
    If Not closedRng Is Nothing Then
        If Not Intersect(target, closedRng) Is Nothing Then
            Application.EnableEvents = False
            modAccountMgmt.AM_RefreshGrid
            Application.EnableEvents = True
            Exit Sub
        End If
    End If

    ' Check if changed cell is the Account Type dropdown
    If Not typeRng Is Nothing Then
        If Not Intersect(target, typeRng) Is Nothing Then
            Application.EnableEvents = False
            modAccountMgmt.AM_OnTypeChange
            Application.EnableEvents = True
            Exit Sub
        End If
    End If

    ' Check if changed cell is the Loan Type dropdown (HELOC fields, and a
    ' new loan's terms and Loan Wizard checkbox)
    Dim loanTypeRng As Range
    On Error Resume Next
    Set loanTypeRng = Me.Range("AM_LN_LoanType")
    On Error GoTo ChangeFail
    If Not loanTypeRng Is Nothing Then
        If Not Intersect(target, loanTypeRng) Is Nothing Then
            Application.EnableEvents = False
            modAccountMgmt.AM_OnLoanTypeChange
            Application.EnableEvents = True
            Exit Sub
        End If
    End If
    Exit Sub

ChangeFail:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "Account Manager change", errNum, errDesc, entryDepth, entryEvents, Me
End Sub

Private Sub Worksheet_BeforeDoubleClick(ByVal target As Range, Cancel As Boolean)
    ' Double-click grid row -> load account for editing (or delete).
    ' AccountID lives in a hidden column at offset +11 from the grid anchor column.
    Dim errNum As Long, errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean

    On Error GoTo DoubleClickFail
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents

    Dim gridHeader As Range
    Dim gridStartRow As Long
    Dim startCol As Long
    Dim acctIDCol As Long
    Dim accountID As String

    On Error Resume Next
    Set gridHeader = Me.Range("AM_GridHeader")
    On Error GoTo DoubleClickFail
    If gridHeader Is Nothing Then Exit Sub

    gridStartRow = gridHeader.row + 1
    startCol = gridHeader.Column
    acctIDCol = gridHeader.Column + 11  ' Hidden AccountID column

    ' Click in the grid data area (the seven visible columns, offset 0..6)
    ' within the 120-row grid window.
    If target.row >= gridStartRow And target.row <= gridStartRow + 119 Then
        If target.Column >= startCol And target.Column <= startCol + 6 Then
            accountID = Trim(CStr(modFinance.Nz(Me.Cells(target.row, acctIDCol).Value, "")))

            If Len(accountID) > 0 Then
                Cancel = True
                Application.EnableEvents = False
                modAccountMgmt.AM_LoadFromGrid accountID
                Application.EnableEvents = True
            End If
        End If
    End If
    Exit Sub

DoubleClickFail:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "Account Manager double-click", errNum, errDesc, entryDepth, entryEvents, Me
End Sub
