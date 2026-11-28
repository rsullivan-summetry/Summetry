Attribute VB_Name = "modAccountMgmt"
' ============================================================
' modAccountMgmt ' Account Manager Worksheet UI
' ============================================================
' All cell references use Named Ranges exclusively.
' No hardcoded cell addresses.
'
' Worksheet Named Ranges:
'   AM_Action ' Action dropdown (Select Action.../New Account/Edit Account/Delete Account)
'   AM_AccountType, AM_AccountName, AM_Institution, etc. ' input fields
'   AM_CCSection, AM_LoanSection, AM_AssetSection ' row hide/show ranges
'   AM_EscrowGridAnchor ' first escrow data row
'   AM_Status ' status message area
'   AM_GridHeader ' grid column header anchor
' ============================================================

Option Explicit

' ============================================================
' CONSTANTS
' ============================================================

Private Const MODE_NEW As String = "New Account"
Private Const MODE_EDIT As String = "Edit Account"
Private Const MODE_DELETE As String = "Delete Account"
Private Const MODE_SELECT As String = "Select Action..."

' Account type strings (must match Account_Types named range on data_lists sheet)
Private Const AT_CHECKING As String = "Checking"
Private Const AT_SAVINGS As String = "Savings"
Private Const AT_CREDIT_CARD As String = "Credit Card"
Private Const AT_LOAN As String = "Loan"
Private Const AT_ASSET As String = "Asset"
Private Const AT_CASH As String = "Cash or Payment Service"
Private Const AT_INVESTMENT As String = "Investment"
Private Const DEFAULT_GRID_ROWS As Long = 120
Private Const AM_GC_ACCT_ID_HIDDEN As Long = 11  ' offset +11 from grid start
Private Const AM_GC_ROW_CODE       As Long = 12  ' hidden row-code column (marker rows only)

' Module-level state
Private mEditAccountID As String

' Whether the account loaded for editing was already closed (captured by
' AM_LoadFromGrid so AM_Save can tell a closing edit from any other edit)
Private mLoadedIsClosed As Boolean
Private mCurrentMode As String
' True once the action has been set in this session (chosen, loaded, reset
' or read back); False after a reset of the macros, which is when
' RecoverFormState reads the form back.
Private mFormStateKnown As Boolean
Private mEscrowIDs As Object  ' Dictionary: row index (0-2) -> EscrowItemID

' ============================================================
' PUBLIC ENTRY POINTS
' ============================================================

' ------------------------------------------------------------
' AM_OnActionChange: Responds to AM_Action dropdown selection
' Called by Worksheet_Change when AM_Action changes
' ------------------------------------------------------------
Public Sub AM_OnActionChange()
    Dim ws As Worksheet
    Dim action As String
    Dim errNum As Long, errDesc As String

    On Error GoTo ErrorHandler

    Set ws = ThisWorkbook.Worksheets(modFinance.SH_ACCT_MGMT)
    action = Trim(CStr(modFinance.Nz(ws.Range("AM_Action").Value, "")))

    modFinance.UnprotectSheet ws

    Select Case action
        Case MODE_NEW
            ' Clear fields and enable for new entry
            ClearAllFields ws
            mEditAccountID = ""
            SetEditAccountIDCell ws, ""
            mCurrentMode = MODE_NEW
            mFormStateKnown = True
            SetCommonFieldStates ws, True
            AM_OnTypeChange
            ShowStatusInfo ws, "Enter all new account details in the form, then click Save."

        Case MODE_EDIT
            ' Prompt user to select from grid
            ClearAllFields ws
            mEditAccountID = ""
            SetEditAccountIDCell ws, ""
            mCurrentMode = MODE_EDIT
            mFormStateKnown = True
            SetCommonFieldStates ws, False
            AM_OnTypeChange
            ShowStatusInfo ws, "Double-click an account in the display list below to edit in the form, then click Save."

        Case MODE_DELETE
            ' Prompt user to select from grid
            ClearAllFields ws
            mEditAccountID = ""
            SetEditAccountIDCell ws, ""
            mCurrentMode = MODE_DELETE
            mFormStateKnown = True
            SetCommonFieldStates ws, False
            AM_OnTypeChange
            ShowStatusInfo ws, "Double-click an account in the display list below to delete."

        Case Else  ' "Select Action..." or blank
            ClearAllFields ws
            mEditAccountID = ""
            SetEditAccountIDCell ws, ""
            mCurrentMode = ""
            mFormStateKnown = True
            SetCommonFieldStates ws, False
            AM_OnTypeChange
            ShowStatusInfo ws, ""
    End Select

    modFinance.ReprotectSheet ws
    Exit Sub
ErrorHandler:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "AM_OnActionChange error: " & errNum & " - " & errDesc
    modFinance.ReprotectSheet ws
End Sub

' ------------------------------------------------------------
' AM_Save: Validate and write account to tables
' Called by [Save] button on Account Manager sheet
' ------------------------------------------------------------
Public Sub AM_Save()
    Dim ws As Worksheet
    Dim accountType As String
    Dim accountName As String
    Dim isNew As Boolean
    Dim errNum As Long, errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean

    On Error GoTo ErrorHandler
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents

    Set ws = ThisWorkbook.Worksheets(modFinance.SH_ACCT_MGMT)
    RecoverFormState ws

    ' Only allow save in New or Edit modes
    If mCurrentMode <> MODE_NEW And mCurrentMode <> MODE_EDIT Then
        ShowStatus ws, "Select 'New Account' or 'Edit Account' from the action dropdown first.", True
        Exit Sub
    End If

    ' In Edit mode, must have a loaded account
    If mCurrentMode = MODE_EDIT And mEditAccountID = "" Then
        ShowStatus ws, "Double-click an account in the display list below to load it for editing.", True
        Exit Sub
    End If

    ' An account changed on another sheet since it was loaded is not saved
    ' over: the form is cleared and says so.
    If mCurrentMode = MODE_EDIT Then
        If ClearFormIfRecordChanged() Then Exit Sub
    End If

    accountType = Trim(CStr(modFinance.Nz(ws.Range("AM_AccountType").Value, "")))
    accountName = Trim(CStr(modFinance.Nz(ws.Range("AM_AccountName").Value, "")))
    isNew = (mCurrentMode = MODE_NEW)

    ' --- Validation ---
    If accountType = "" Then
        ShowStatus ws, "Please select an Account Type.", True
        Exit Sub
    End If
    If accountName = "" Then
        ShowStatus ws, "Account Name is required.", True
        Exit Sub
    End If
    If Not ValidateOpeningBalance(ws) Then Exit Sub
    If Not ValidateOpeningDate(ws) Then Exit Sub
    If Not ValidateDuplicateName(ws, accountName, isNew) Then Exit Sub
    If NumberBoxesRefused(ws, accountType) Then Exit Sub
    If Not ValidateEscrowGrid(ws) Then Exit Sub

    If modFinance.IsYesOrTrue(ws.Range("AM_IsClosed").Value) Then
        Dim closedDateVal As String
        closedDateVal = CStr(modFinance.Nz(ws.Range("AM_ClosedDate").Value, ""))
        If closedDateVal = "" Or Not IsDate(closedDateVal) Then
            ShowStatus ws, "Closed Date is required when Account Closed is checked.", True
            Exit Sub
        End If
    End If

    ' Closing an account that still has a balance, or that scheduled
    ' transactions use, is asked about first; Yes stops those schedules
    ' (they would otherwise keep posting to it), No saves nothing.
    Dim closingNow As Boolean
    Dim closeRows As Collection
    Set closeRows = New Collection
    closingNow = (Not isNew) And modFinance.IsYesOrTrue(ws.Range("AM_IsClosed").Value) And (Not mLoadedIsClosed)
    If closingNow Then
        Dim closeBal As Double
        ' A waiting one-time change that pays from the account does not
        ' stop its series: that one post is refused and named in the
        ' posting summary, and the series goes on from its own account.
        Set closeRows = SchedulesUsingAccount(mEditAccountID, False, False)
        closeBal = modFinance.AsMoney(modFinance.GetAccountBalance(mEditAccountID))
        If closeRows.count > 0 Or closeBal <> 0 Then
            If MsgBox(CloseQuestionText(accountName, mEditAccountID, closeBal, closeRows.count), _
                      vbYesNo + vbExclamation + vbDefaultButton2, "Close Account") <> vbYes Then
                ShowStatusInfo ws, "Nothing was saved; " & accountName & " is still open."
                Exit Sub
            End If
        End If
    End If

    ' A HELOC is configured in place from Account Manager (no Wizard
    ' hand-off). Its setup - the terms written to the loan record and the
    ' interest-only payment scheduled - runs for a NEW HELOC, and for a
    ' draw-period HELOC whose credit limit, draw end date or repayment term
    ' changed; for a closed HELOC it saves the terms and schedules nothing.
    ' A draw-period rate change alone is recorded below: the interest-only
    ' payment is worked out from the rate each time it posts. Any other
    ' save of a HELOC (a rename, a note, a new Pay From account, Account
    ' Closed) is an ordinary save: the setup would reset the phase, the
    ' payment figures and the schedule's AutoPay, and its date rule would
    ' refuse a HELOC whose draw period has ended. In the repayment period
    ' the terms are fixed; only the rate can change, and a change
    ' recalculates the remaining payments.
    Dim isHeloc As Boolean
    Dim helocPhaseNow As String
    Dim helocSetupNeeded As Boolean
    Dim helocDrawEndChanged As Boolean
    Dim helocRateChanged As Boolean
    Dim helocNewRate As Double
    isHeloc = (accountType = AT_LOAN) And _
        (UCase(Trim(CStr(modFinance.Nz(ws.Range("AM_LN_LoanType").Value, "")))) = "HELOC")
    helocPhaseNow = ""
    helocSetupNeeded = False
    helocDrawEndChanged = False
    helocRateChanged = False
    If isHeloc Then
        If isNew Then
            helocSetupNeeded = True
            helocDrawEndChanged = True
        Else
            helocPhaseNow = AM_GetHELOCPhase(mEditAccountID)
            If helocPhaseNow = "Repayment" Then
                helocSetupNeeded = False
            Else
                Dim helocTermsDiffer As Boolean
                helocTermsDiffer = HELOCTermsChanged(ws, mEditAccountID, helocDrawEndChanged)
                ' A HELOC with no phase recorded yet is set up (as a draw-period
                ' HELOC); a loan only now becoming a HELOC has no draw end date
                ' stored, so its date is new.
                helocSetupNeeded = helocTermsDiffer Or (helocPhaseNow = "")
                If UCase(Trim(CStr(modFinance.Nz(LoanDetailValue(mEditAccountID, "LoanType"), "")))) <> "HELOC" Then
                    helocDrawEndChanged = True
                End If
            End If
            Dim rateText As String
            rateText = Trim(CStr(modFinance.Nz(ws.Range("AM_LN_InterestRate").Value, "")))
            If rateText = "" Then
                ShowStatus ws, "Interest Rate is required.", True
                Exit Sub
            End If
            If Not IsNumeric(rateText) Then
                ShowStatus ws, "Interest Rate must be a number.", True
                Exit Sub
            End If
            helocNewRate = CDbl(ws.Range("AM_LN_InterestRate").Value)
            Dim storedRateV As Variant
            storedRateV = LoanDetailValue(mEditAccountID, "InterestRate")
            helocRateChanged = True
            If IsNumeric(storedRateV) Then
                If Trim(CStr(modFinance.Nz(storedRateV, ""))) <> "" Then
                    helocRateChanged = (Abs(helocNewRate - CDbl(storedRateV)) >= 0.0000005)
                End If
            End If
        End If
    End If

    ' Type-specific validation
    Select Case accountType
        Case AT_CREDIT_CARD
            If Not ValidateCCFields(ws) Then Exit Sub
        Case AT_LOAN
            If Not ValidateLoanFields(ws) Then Exit Sub
            ' HELOC terms must be valid BEFORE anything is saved -- otherwise an
            ' invalid HELOC persists and the form clears. Same gate as the other
            ' validators on this sheet. The draw end date must lie ahead only
            ' when it is new or was changed.
            If isHeloc And helocSetupNeeded Then
                Dim helocValMsg As String
                If Not ValidateHELOCFields(ws, helocValMsg, helocDrawEndChanged, _
                                           Not modFinance.IsYesOrTrue(ws.Range("AM_IsClosed").Value)) Then
                    ShowStatus ws, helocValMsg, True
                    Exit Sub
                End If
            ElseIf isHeloc And helocRateChanged Then
                If helocNewRate < 0 Then
                    ShowStatus ws, "Interest Rate cannot be negative.", True
                    Exit Sub
                End If
            End If
        Case AT_ASSET
            ' Asset fields are all optional
    End Select

    ' A rate of 100% or more is refused; one above 40% is asked about
    If RatesRefused(ws, accountType, isNew) Then Exit Sub

    ' A reconciled account's Starting Balance or Tracking Start Date is
    ' changed only after a question; No saves nothing.
    If Not isNew Then
        If ReconciledChangeRefused(ws, accountType, accountName) Then Exit Sub
    End If

    modFinance.BeginBatch

    If isNew Then
        SaveNewAccount ws, accountType
    Else
        SaveEditedAccount ws, accountType
    End If
    Dim stoppedCount As Long
    stoppedCount = 0
    If closingNow Then
        stoppedCount = closeRows.count
        StopSchedules closeRows
    End If

    modFinance.EndBatch
    If stoppedCount > 0 Then modCashFlow.RefreshCashFlowForecast

    ' Capture handoff flags BEFORE ResetToNeutral clears them
    Dim wantLoanSetup As Boolean
    Dim wantCCPayment As Boolean
    Dim helocOk As Boolean
    Dim helocMsg As String
    Dim helocRateNote As String
    Dim savedAccountID As String
    Dim savedAccountName As String
    Dim savedPayFromName As String

    On Error Resume Next
    wantLoanSetup = modFinance.IsYesOrTrue(ws.Range("AM_SetupLoanPayment").Value)
    wantCCPayment = modFinance.IsYesOrTrue(ws.Range("AM_CreateCCPayment").Value)
    On Error GoTo ErrorHandler

    ' A HELOC never launches the Wizard, regardless of any stale checkbox state.
    If isHeloc Then wantLoanSetup = False
    ' A closed card takes no new payment schedule: the checkbox still shows
    ' the schedule that closing it has just stopped.
    If modFinance.IsYesOrTrue(ws.Range("AM_IsClosed").Value) Then wantCCPayment = False

    ' Facts read from the form before the save clears it
    Dim closedNow As Boolean
    closedNow = modFinance.IsYesOrTrue(ws.Range("AM_IsClosed").Value)
    Dim justClosed As Boolean
    justClosed = closedNow And (Not isNew) And (Not mLoadedIsClosed)
    ' A new account saved closed takes no payment setup: the Loan Wizard is
    ' not opened for it.
    If isNew And closedNow Then wantLoanSetup = False

    ' A credit card that already has a monthly payment schedule: the
    ' checkbox is informational, and unchecking it changes nothing here
    Dim ccScheduleExists As Boolean
    ccScheduleExists = False
    If accountType = AT_CREDIT_CARD Then
        ccScheduleExists = (GetCCScheduleID(accountName) <> "")
    End If
    Dim ccScheduleNote As Boolean
    ccScheduleNote = ccScheduleExists And (Not wantCCPayment)

    ' Save values needed for handoff before grid refresh clears them
    If wantLoanSetup Or isHeloc Then
        savedAccountID = mEditAccountID
        If savedAccountID = "" Then
            savedAccountID = GetLastCreatedAccountID(ws, accountType)
        End If
    End If

    Dim savedNextDueDate As Variant
    savedNextDueDate = Empty

    If wantCCPayment Then
        savedAccountName = Trim(CStr(modFinance.Nz(ws.Range("AM_AccountName").Value, "")))
        savedPayFromName = Trim(CStr(modFinance.Nz(ws.Range("AM_CC_PayFrom").Value, "")))
        If savedAccountName = "" Then savedAccountName = accountName

        Dim rawNextDue As String
        rawNextDue = CStr(modFinance.Nz(ws.Range("AM_CC_NextDueDate").Value, ""))
        If IsDate(rawNextDue) Then savedNextDueDate = CDate(rawNextDue)
    End If

    ' HELOC setup runs here -- before ResetToNeutral clears the AM_LN_ inputs it
    ' reads. The base account + loan row already exist (saved above), so
    ' LW_SaveHELOC just adds the HELOC terms + schedule and reports back.
    helocOk = False
    helocMsg = ""
    helocRateNote = ""
    If isHeloc And savedAccountID <> "" Then
        If helocSetupNeeded Then
            helocOk = modLoanWizard.LW_SaveHELOC(savedAccountID, helocMsg, Not closedNow)
        ElseIf helocRateChanged Then
            ' A repayment-period HELOC's rate: the remaining payments are
            ' recalculated; a draw-period HELOC's rate (with no other term
            ' changed) is simply recorded.
            modFinance.BeginBatch
            helocRateNote = modAmortization.ReamortizeHELOCAtRate(savedAccountID, helocNewRate)
            modFinance.EndBatch
        End If
    End If

    AM_RefreshGrid
    ResetToNeutral ws

    ' Show success status AFTER ResetToNeutral so it persists. Closing the
    ' account is the news of a save that also changed a HELOC's terms.
    If isHeloc And helocSetupNeeded And Not helocOk Then
        ShowStatus ws, helocMsg, True
    ElseIf isNew And closedNow Then
        ShowStatus ws, "Account created and closed.  Check Show Closed Accounts below to see it " & _
                       "in the list.", False
    ElseIf justClosed And stoppedCount = 1 Then
        ShowStatus ws, "Account closed, and its 1 scheduled transaction was stopped.  " & _
                       "Check Show Closed Accounts below to see it in the list.", False
    ElseIf justClosed And stoppedCount > 1 Then
        ShowStatus ws, "Account closed, and its " & stoppedCount & " scheduled transactions were " & _
                       "stopped.  Check Show Closed Accounts below to see it in the list.", False
    ElseIf justClosed Then
        ShowStatus ws, "Account closed.  Check Show Closed Accounts below to see it in the list.", False
    ElseIf isHeloc And helocSetupNeeded Then
        ShowStatus ws, helocMsg, False
    ElseIf helocRateNote <> "" Then
        ShowStatus ws, "Account updated.  " & helocRateNote, False
    ElseIf ccScheduleNote Then
        ShowStatusInfo ws, "Account updated.  Its monthly payment schedule is unchanged:  " & _
                           "edit, skip or delete it in Schedule & Pay Bills."
    Else
        ShowStatus ws, IIf(isNew, "Account created successfully.", "Account updated successfully."), False
    End If

    ' Execute handoff navigation
    If wantLoanSetup And savedAccountID <> "" Then
        modLoanWizard.LW_Open savedAccountID, "AccountManagement"
        Exit Sub
    End If

    ' Hand off to the scheduler only to CREATE a schedule. An existing
    ' schedule is never opened from here (the scheduler would show it with
    ' no mode chosen and nothing to click); it is managed in Schedule &
    ' Pay Bills.
    If wantCCPayment And savedAccountName <> "" And Not ccScheduleExists Then
        ThisWorkbook.Worksheets(modFinance.SH_TRANSACTION_SCHEDULER).Activate
        ' Create a new CC payment schedule -- forward NextDueDate
        ' captured from Account Manager if the user supplied one.
        If IsDate(savedNextDueDate) Then
            modScheduler.PrepopulateCCPayment savedAccountName, _
                savedPayFromName, CDate(savedNextDueDate)
        Else
            modScheduler.PrepopulateCCPayment savedAccountName, _
                savedPayFromName
        End If
        Exit Sub
    End If


    Exit Sub
ErrorHandler:
    errNum = Err.Number
    errDesc = Err.description
    ' Every batch opened below this save is closed, a HELOC set-up's own
    ' included, and events and calculation are put back.
    modFinance.RecoverFromError "AM_Save", errNum, errDesc, entryDepth, entryEvents, ws
    ShowStatus ws, "Saving the account didn't complete because of an unexpected error (" & _
                   modFinance.ErrorDetail(errNum, errDesc) & ").", True
End Sub

' ------------------------------------------------------------
' ReconciledChangeRefused - when the account being edited has completed
' reconciliations and its Starting Balance or Tracking Start Date was
' changed on the form, asks first (Yes/No, No selected). No shows
' "Nothing was saved; <name> is unchanged." and returns True; the save
' then stops before anything is written. A loan's Starting Balance is the
' Loan Wizard's and is not saved here, so for a loan only the date asks.
' ------------------------------------------------------------
Private Function ReconciledChangeRefused(ws As Worksheet, ByVal accountType As String, _
                                         ByVal accountName As String) As Boolean
    Dim tbl As ListObject
    Dim ids As Variant, dates As Variant, done As Variant
    Dim r As Long, reconCount As Long
    Dim balChanged As Boolean, dateChanged As Boolean
    Dim formDate As Variant, storedDate As Variant
    Dim balLabel As String, q As String

    ReconciledChangeRefused = False
    If Len(mEditAccountID) = 0 Then Exit Function

    ' What changed
    balChanged = False
    If accountType <> AT_LOAN Then
        balChanged = (Abs(modFinance.AsMoney(ws.Range("AM_OpeningBalance").Value) - _
                          modFinance.AsMoney(modFinance.GetAccountOpeningBalance(mEditAccountID))) >= 0.005)
    End If
    dateChanged = False
    storedDate = Empty
    Set tbl = modFinance.GetTable(modFinance.TBL_ACCOUNTS)
    If Not tbl Is Nothing Then
        ids = modFinance.ReadTableColumn(tbl, "AccountID")
        dates = modFinance.ReadTableColumn(tbl, "OpeningDate")
        If IsArray(ids) And IsArray(dates) Then
            For r = 1 To UBound(ids, 1)
                If modFinance.CellKey(ids(r, 1)) = mEditAccountID Then
                    storedDate = dates(r, 1)
                    Exit For
                End If
            Next r
        End If
    End If
    formDate = ws.Range("AM_OpeningDate").Value
    If IsDate(formDate) And IsDate(storedDate) Then
        dateChanged = (DateDiff("d", CDate(storedDate), CDate(formDate)) <> 0)
    End If
    If Not balChanged And Not dateChanged Then Exit Function

    ' Its completed reconciliations
    reconCount = 0
    Set tbl = modFinance.GetTable(modFinance.TBL_BANK_RECONCIL)
    If tbl Is Nothing Then
        Debug.Print "ReconciledChangeRefused: the reconciliation table was not found; nothing asked."
        Exit Function
    End If
    ids = modFinance.ReadTableColumn(tbl, "AccountID")
    done = modFinance.ReadTableColumn(tbl, "IsCompleted")
    If Not IsArray(ids) Then Exit Function
    If Not IsArray(done) Then Exit Function
    For r = 1 To UBound(ids, 1)
        If modFinance.CellKey(ids(r, 1)) = mEditAccountID Then
            If modFinance.IsYesOrTrue(done(r, 1)) Then reconCount = reconCount + 1
        End If
    Next r
    If reconCount = 0 Then Exit Function

    ' The box's own label: a card's is Starting Balance Owed
    balLabel = "Starting Balance"
    If accountType = AT_CREDIT_CARD Then balLabel = "Starting Balance Owed"
    q = accountName & " has " & modFinance.CountText(reconCount, "completed reconciliation", _
                                                     "completed reconciliations") & "."
    If balChanged Then
        q = q & vbCrLf & vbCrLf & "Changing its " & balLabel & " means the balances you reconciled " & _
            "to your statements will no longer match this account's balance on those dates."
    End If
    If dateChanged Then
        q = q & vbCrLf & vbCrLf & "Changing its Tracking Start Date moves where its month-end " & _
            "balance history and reconciliation reminders begin."
    End If
    q = q & vbCrLf & vbCrLf & "Save the change anyway?"
    If MsgBox(q, vbYesNo + vbExclamation + vbDefaultButton2, "Reconciled Account") <> vbYes Then
        ShowStatusInfo ws, "Nothing was saved; " & accountName & " is unchanged."
        ReconciledChangeRefused = True
    End If
End Function

' ------------------------------------------------------------
' NumberBoxesRefused - the number boxes the save reads for this account
' type must hold numbers; a blank box is left to the checks after it.
' Shows "<box> must be a number." on the status line for the first box
' that holds anything else (e.g. letters typed in it) and returns True; the
' save then stops before anything is written. Starting Balance, a card's
' Credit Limit, Interest Rate and Intro Rate, and a loan's Original Loan
' Amount, Original Term and Principal + Interest are checked by the
' validators of their own, with their own messages.
' ------------------------------------------------------------
Private Function NumberBoxesRefused(ws As Worksheet, ByVal accountType As String) As Boolean
    Dim boxNames As Variant, boxLabels As Variant
    Dim k As Long

    NumberBoxesRefused = False
    boxNames = Array()
    boxLabels = Array()
    Select Case accountType
        Case AT_CREDIT_CARD
            boxNames = Array("AM_CC_MinFixed", "AM_CC_MinPercent", "AM_CC_AnnualFee")
            boxLabels = Array("Min Payment Due", "Min Payment (% of Balance) Due", "Annual Fee")
        Case AT_LOAN
            If UCase(Trim(CStr(modFinance.Nz(ws.Range("AM_LN_LoanType").Value, "")))) = "HELOC" Then
                boxNames = Array("AM_LN_InterestRate", "AM_LN_CreditLimit", "AM_LN_RepaymentTerm")
                boxLabels = Array("Interest Rate", "Credit Limit", "Repayment Term (months)")
            Else
                boxNames = Array("AM_LN_InterestRate")
                boxLabels = Array("Interest Rate")
            End If
        Case AT_ASSET
            boxNames = Array("AM_AS_PurchasePrice")
            boxLabels = Array("Purchase Price")
    End Select

    For k = LBound(boxNames) To UBound(boxNames)
        If modFinance.NotANumber(ws.Range(CStr(boxNames(k))).Value) Then
            ShowStatus ws, boxLabels(k) & " must be a number.", True
            NumberBoxesRefused = True
            Exit Function
        End If
    Next k

    ' The escrow lines' amounts (the grid is empty when it is not shown)
    Dim escrowAnchor As Range
    Set escrowAnchor = modFinance.NamedRangeOrNothing("AM_EscrowGridAnchor")
    If escrowAnchor Is Nothing Then
        Debug.Print "NumberBoxesRefused: AM_EscrowGridAnchor not found; escrow amounts not checked."
        Exit Function
    End If
    For k = 0 To 3                     ' rows 0,2,4,6 (matches the save loop)
        If modFinance.NotANumber(ws.Cells(escrowAnchor.row + (k * 2), _
                                          escrowAnchor.Column + 8).Value) Then
            ShowStatus ws, "Escrow line " & (k + 1) & " Amount must be a number.", True
            NumberBoxesRefused = True
            Exit Function
        End If
    Next k
End Function

' ------------------------------------------------------------
' AM_Delete: Delete account after validation
' Called by [Delete] button on Account Manager sheet
' ------------------------------------------------------------
Public Sub AM_Delete()
    Dim ws As Worksheet
    Dim accountName As String
    Dim tblAcct As ListObject
    Dim tblTrans As ListObject
    Dim i As Long
    Dim transCount As Long
    Dim schedCount As Long
    Dim wasForecastAccount As Boolean
    Dim errNum As Long, errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean

    On Error GoTo ErrorHandler
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents

    Set ws = ThisWorkbook.Worksheets(modFinance.SH_ACCT_MGMT)
    RecoverFormState ws
    If mEditAccountID = "" Then
        ShowStatus ws, "No account loaded.  Double-click an account in the display list below first.", True
        Exit Sub
    End If

    accountName = Trim(CStr(modFinance.Nz(ws.Range("AM_AccountName").Value, "")))

    ' Check for existing transactions
    Set tblTrans = modFinance.GetTable(modFinance.TBL_TRANSACTIONS)
    If Not tblTrans Is Nothing Then
        ' The account column is read in one block
        transCount = modFinance.FindTableRowsWhere(tblTrans, "AccountID", mEditAccountID).count

        If transCount > 0 Then
            ShowStatus ws, accountName & " has " & _
                modFinance.CountText(transCount, "transaction", "transactions") & _
                ", so it can't be deleted.  To stop using it, check Account Closed and click Save.", True
            Exit Sub
        End If
    End If

    ' Nor while an active scheduled transaction uses it - pays from it, pays
    ' into it, pays it off, or has a one-time change waiting to pay from it.
    ' Left behind, AutoPay would keep posting to an account that no longer
    ' exists. A loan's own payments are not counted: deleting the loan
    ' deletes them with it (modLoanPayment.DeleteLoanRelatedData).
    schedCount = SchedulesUsingAccount(mEditAccountID, _
                     (modFinance.GetAccountType(mEditAccountID) = AT_LOAN), True).count
    If schedCount > 0 Then
        If schedCount = 1 Then
            ShowStatus ws, accountName & " can't be deleted while 1 scheduled transaction uses it.  " & _
                           "Change that transaction's account or delete it on Schedule & Pay Bills first.", True
        Else
            ShowStatus ws, accountName & " can't be deleted while " & schedCount & " scheduled " & _
                           "transactions use it.  Change their account or delete them on Schedule & Pay Bills first.", True
        End If
        Exit Sub
    End If

    ' The stopped scheduled transactions that use it go with it (a loan's
    ' own payments go with the loan, below), named by their IDs
    Dim stoppedRows As Collection, stoppedIDs As Object
    Dim tblSched As ListObject, cSchedID As Long, stoppedRow As Variant
    Set stoppedRows = SchedulesUsingAccount(mEditAccountID, _
                          (modFinance.GetAccountType(mEditAccountID) = AT_LOAN), True, True)
    Set stoppedIDs = CreateObject("Scripting.Dictionary")
    If stoppedRows.count > 0 Then
        Set tblSched = modFinance.GetTable(modFinance.TBL_SCHEDULED)
        cSchedID = modFinance.TableColumnNumber(tblSched, "ScheduleID")
        If cSchedID > 0 Then
            For Each stoppedRow In stoppedRows
                stoppedIDs(modFinance.CellKey(tblSched.DataBodyRange.Cells(stoppedRow, cSchedID).Value)) = True
            Next stoppedRow
        End If
    End If

    ' Confirm deletion, naming a balance that is not zero and the stopped
    ' scheduled transactions that go too
    Dim delQ As String, delBal As Double
    delQ = "Permanently delete account """ & accountName & """?"
    delBal = modFinance.AsMoney(modFinance.GetAccountBalance(mEditAccountID))
    If delBal <> 0 Then
        If modFinance.GetAccountClass(mEditAccountID) = "Liability" And delBal > 0 Then
            delQ = delQ & vbCrLf & vbCrLf & "It still shows " & modFinance.FormatMoney(delBal) & _
                   " owed, which will be discarded."
        Else
            delQ = delQ & vbCrLf & vbCrLf & "Its starting balance of " & modFinance.FormatMoney(delBal) & _
                   " will be discarded."
        End If
    End If
    If stoppedIDs.count = 1 Then
        delQ = delQ & vbCrLf & vbCrLf & "1 stopped scheduled transaction that uses it will also be deleted."
    ElseIf stoppedIDs.count > 1 Then
        delQ = delQ & vbCrLf & vbCrLf & stoppedIDs.count & " stopped scheduled transactions that use " & _
               "it will also be deleted."
    End If
    If MsgBox(delQ & vbCrLf & vbCrLf & "This cannot be undone.", _
              vbYesNo + vbExclamation, "Confirm Delete") <> vbYes Then
        Exit Sub
    End If

    modFinance.BeginBatch

    ' Delete from type-specific detail table first
    Dim accountType As String
    accountType = modFinance.GetAccountType(mEditAccountID)

    Select Case accountType
        Case AT_CREDIT_CARD
            DeleteDetailRow modFinance.TBL_CC, mEditAccountID
        Case AT_LOAN
            ' The loan's schedule, escrow and payment rows first and its own
            ' record last, so a clean-up that fails leaves the loan whole
            modLoanPayment.DeleteLoanRelatedData mEditAccountID
            DeleteDetailRow modFinance.TBL_LOAN, mEditAccountID
        Case AT_ASSET
            DeleteDetailRow modFinance.TBL_ASSET, mEditAccountID
    End Select

    ' Delete from tbl_Accounts
    Set tblAcct = modFinance.GetTable(modFinance.TBL_ACCOUNTS)
    If Not tblAcct Is Nothing Then
        For i = tblAcct.ListRows.count To 1 Step -1
            If CStr(modFinance.Nz(tblAcct.ListRows(i).Range.Cells(1, _
                tblAcct.ListColumns("AccountID").Index).Value, "")) = mEditAccountID Then
                tblAcct.ListRows(i).Delete
                Exit For
            End If
        Next i
    End If

    ' What pointed to it lets go of it. Last, so a clean-up that fails
    ' leaves the other accounts' links as they were.
    ForgetDeletedAccount mEditAccountID, stoppedIDs

    ' The Dashboard's forecast account, when it was this one, is emptied:
    ' the Dashboard then shows the forecast as a new workbook does until
    ' another account is chosen.
    wasForecastAccount = ForgetForecastAccount(accountName)

    modFinance.EndBatch

    If wasForecastAccount Then modCashFlow.RefreshCashFlowForecast
    AM_RefreshGrid
    ResetToNeutral ws

    ' Show success AFTER ResetToNeutral so it persists
    ShowStatus ws, "Account """ & accountName & """ deleted.", False


    Exit Sub
ErrorHandler:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "AM_Delete", errNum, errDesc, entryDepth, entryEvents, ws
    ShowStatus ws, "Deleting the account didn't complete because of an unexpected error (" & _
                   modFinance.ErrorDetail(errNum, errDesc) & ").", True
End Sub

' ------------------------------------------------------------
' SchedulesUsingAccount - the row numbers (in tbl_ScheduledTrans) of the
' scheduled transactions that use the account: pay from it, pay into it,
' pay it off, or (with includeOneTime True) have a one-time change waiting
' that pays from it. Only the active ones (those Schedule & Pay Bills
' lists) are counted. With
' skipLoanPayments True, a schedule that pays the account off (its loan
' payments, which a loan's delete removes) is not counted. Each column is
' read in one block.
' ------------------------------------------------------------
Private Function SchedulesUsingAccount(ByVal accountID As String, ByVal skipLoanPayments As Boolean, _
                                       ByVal includeOneTime As Boolean, _
                                       Optional ByVal stoppedOnes As Boolean = False) As Collection
    ' With stoppedOnes True, only the stopped ones are counted instead.
    Dim result As Collection
    Dim tbl As ListObject
    Dim colAcct As Variant, colDest As Variant, colLinked As Variant
    Dim colOnceAcct As Variant, colOnceOn As Variant, colActive As Variant
    Dim r As Long
    Dim uses As Boolean, paysItOff As Boolean

    Set result = New Collection
    Set SchedulesUsingAccount = result
    If Len(Trim(accountID)) = 0 Then
        Debug.Print "SchedulesUsingAccount: no account ID; none counted."
        Exit Function
    End If
    Set tbl = modFinance.GetTable(modFinance.TBL_SCHEDULED)
    If tbl Is Nothing Then
        Debug.Print "SchedulesUsingAccount: the scheduled transactions table was not found; none counted."
        Exit Function
    End If

    colAcct = modFinance.ReadTableColumn(tbl, "AccountID")
    If Not IsArray(colAcct) Then Exit Function
    colDest = modFinance.ReadTableColumn(tbl, "DestinationAccountID")
    colLinked = modFinance.ReadTableColumn(tbl, "LinkedDebtAccountID")
    colOnceAcct = modFinance.ReadTableColumn(tbl, "NextOnceAccount")
    colOnceOn = modFinance.ReadTableColumn(tbl, "NextOnceActive")
    colActive = modFinance.ReadTableColumn(tbl, "IsActive")

    For r = 1 To UBound(colAcct, 1)
        paysItOff = False
        If IsArray(colLinked) Then paysItOff = (modFinance.CellKey(colLinked(r, 1)) = accountID)
        uses = (modFinance.CellKey(colAcct(r, 1)) = accountID)
        If Not uses And IsArray(colDest) Then uses = (modFinance.CellKey(colDest(r, 1)) = accountID)
        If Not uses Then uses = paysItOff
        If Not uses And includeOneTime And IsArray(colOnceAcct) And IsArray(colOnceOn) Then
            If modFinance.IsYesOrTrue(colOnceOn(r, 1)) Then
                uses = (modFinance.CellKey(colOnceAcct(r, 1)) = accountID)
            End If
        End If
        If paysItOff And skipLoanPayments Then uses = False
        If uses And IsArray(colActive) Then
            If stoppedOnes Then
                If Not modFinance.IsYesOrTrue(colActive(r, 1)) Then result.Add r
            ElseIf modFinance.IsYesOrTrue(colActive(r, 1)) Then
                result.Add r
            End If
        End If
    Next r
End Function

' ------------------------------------------------------------
' ForgetDeletedAccount - once an account is deleted, the rows that pointed
' to it let go of it: other accounts' links to it (a card's or a loan's Pay
' From, an asset's Associated Loan or HELOC) are blanked; the stopped
' scheduled transactions that used it (goneIDs: their ScheduleIDs) are
' deleted with their split lines; the waiting one-time split lines of any
' scheduled transaction that no longer exists (these, and a deleted loan's
' own) are deleted; a split line of another scheduled transaction that
' transferred to it is left with no account; and its import mappings are
' deleted. Month-end and reconciliation rows stay.
' ------------------------------------------------------------
Private Sub ForgetDeletedAccount(ByVal accountID As String, goneIDs As Object)
    Dim tbl As ListObject
    Dim tblNames As Variant, linkCols As Variant
    Dim liveIDs As Object, haveLive As Boolean
    Dim i As Long, k As Long, c As Long, cID As Long
    Dim schedID As String

    If Len(accountID) = 0 Then Exit Sub

    ' Other accounts' links to it
    tblNames = Array(modFinance.TBL_CC, modFinance.TBL_LOAN, modFinance.TBL_ASSET, modFinance.TBL_ASSET)
    linkCols = Array("PayFromAccountID", "PayFromAccountID", "AssociatedLoanID", "AssociatedHELOCID")
    For k = LBound(tblNames) To UBound(tblNames)
        Set tbl = modFinance.GetTable(CStr(tblNames(k)))
        If tbl Is Nothing Then
            Debug.Print "ForgetDeletedAccount: " & tblNames(k) & " was not found; its links were left."
        Else
            c = modFinance.TableColumnNumber(tbl, CStr(linkCols(k)))
            If c > 0 Then
                For i = 1 To tbl.ListRows.count
                    If modFinance.CellKey(tbl.ListRows(i).Range.Cells(1, c).Value) = accountID Then
                        tbl.ListRows(i).Range.Cells(1, c).Value = ""
                    End If
                Next i
            End If
        End If
    Next k

    ' The stopped scheduled transactions that used it; the IDs of those left
    Set liveIDs = CreateObject("Scripting.Dictionary")
    haveLive = False
    Set tbl = modFinance.GetTable(modFinance.TBL_SCHEDULED)
    If Not tbl Is Nothing Then
        cID = modFinance.TableColumnNumber(tbl, "ScheduleID")
        If cID > 0 Then
            haveLive = True
            For i = tbl.ListRows.count To 1 Step -1
                schedID = modFinance.CellKey(tbl.ListRows(i).Range.Cells(1, cID).Value)
                If goneIDs.Exists(schedID) Then
                    tbl.ListRows(i).Delete
                    Debug.Print "ForgetDeletedAccount: stopped schedule " & schedID & " deleted with " & accountID & "."
                ElseIf Len(schedID) > 0 Then
                    liveIDs(schedID) = True
                End If
            Next i
        End If
    End If

    ' Their split lines; another schedule's split line that transfers to it
    Set tbl = modFinance.GetTable(modFinance.TBL_SPLIT_TEMPLATES)
    If Not tbl Is Nothing Then
        cID = modFinance.TableColumnNumber(tbl, "ScheduleID")
        c = modFinance.TableColumnNumber(tbl, "TargetAccountID")
        If cID > 0 Then
            For i = tbl.ListRows.count To 1 Step -1
                If goneIDs.Exists(modFinance.CellKey(tbl.ListRows(i).Range.Cells(1, cID).Value)) Then
                    tbl.ListRows(i).Delete
                ElseIf c > 0 Then
                    If modFinance.CellKey(tbl.ListRows(i).Range.Cells(1, c).Value) = accountID Then
                        tbl.ListRows(i).Range.Cells(1, c).Value = ""
                        Debug.Print "ForgetDeletedAccount: a split line of " & _
                                    modFinance.CellKey(tbl.ListRows(i).Range.Cells(1, cID).Value) & _
                                    " transferred to " & accountID & "; its account was emptied."
                    End If
                End If
            Next i
        End If
    End If
    If haveLive Then
        Set tbl = modFinance.GetTable("tbl_NextOnceSplits")
        If Not tbl Is Nothing Then
            cID = modFinance.TableColumnNumber(tbl, "ScheduleID")
            If cID > 0 Then
                For i = tbl.ListRows.count To 1 Step -1
                    schedID = modFinance.CellKey(tbl.ListRows(i).Range.Cells(1, cID).Value)
                    If Len(schedID) > 0 Then
                        If Not liveIDs.Exists(schedID) Then tbl.ListRows(i).Delete
                    End If
                Next i
            End If
        End If
    End If

    ' Its import mappings
    Set tbl = modFinance.GetTable("tbl_ImportProfiles")
    If tbl Is Nothing Then
        Debug.Print "ForgetDeletedAccount: tbl_ImportProfiles was not found; its mappings were left."
    Else
        c = modFinance.TableColumnNumber(tbl, "AccountID")
        If c > 0 Then
            For i = tbl.ListRows.count To 1 Step -1
                If modFinance.CellKey(tbl.ListRows(i).Range.Cells(1, c).Value) = accountID Then
                    tbl.ListRows(i).Delete
                End If
            Next i
        End If
    End If
End Sub

' ------------------------------------------------------------
' StopSchedules - turns off (IsActive False) the scheduled transactions at
' the given row numbers of tbl_ScheduledTrans: they leave Schedule & Pay
' Bills and the forecast and never post again.
' ------------------------------------------------------------
Private Sub StopSchedules(rowNums As Collection)
    Dim tbl As ListObject
    Dim c As Long
    Dim rowNum As Variant
    If rowNums.count = 0 Then Exit Sub
    Set tbl = modFinance.GetTable(modFinance.TBL_SCHEDULED)
    If tbl Is Nothing Then
        Debug.Print "StopSchedules: the scheduled transactions table was not found; nothing stopped."
        Exit Sub
    End If
    c = modFinance.TableColumnNumber(tbl, "IsActive")
    If c = 0 Then
        Debug.Print "StopSchedules: tbl_ScheduledTrans has no IsActive column; nothing stopped."
        Exit Sub
    End If
    For Each rowNum In rowNums
        tbl.DataBodyRange.Cells(rowNum, c).Value = False
        Debug.Print "StopSchedules: " & modFinance.CellKey(tbl.DataBodyRange.Cells(rowNum, 1).Value) & _
                    " stopped (its account was closed)."
    Next rowNum
End Sub

' ------------------------------------------------------------
' ForgetForecastAccount - when the Dashboard's forecast account
' (Config_TargetAccount, which holds the account's name) is the named
' account, empties it and returns True.
' ------------------------------------------------------------
Private Function ForgetForecastAccount(ByVal accountName As String) As Boolean
    Dim rng As Range
    ForgetForecastAccount = False
    Set rng = modFinance.NamedRangeOrNothing("Config_TargetAccount")
    If rng Is Nothing Then
        Debug.Print "ForgetForecastAccount: Config_TargetAccount is missing; nothing changed."
        Exit Function
    End If
    If Len(accountName) = 0 Then Exit Function
    If StrComp(Trim(modFinance.CellKey(rng.Cells(1, 1).Value)), accountName, vbTextCompare) <> 0 Then Exit Function
    rng.Cells(1, 1).Value = ""
    Debug.Print "ForgetForecastAccount: " & accountName & " was the forecast account; the setting was emptied."
    ForgetForecastAccount = True
End Function

' ------------------------------------------------------------
' CloseQuestionText - the question Save asks before it closes an account
' that still has a balance or that scheduled transactions use.
' ------------------------------------------------------------
Private Function CloseQuestionText(ByVal accountName As String, ByVal accountID As String, _
                                   ByVal closeBalance As Double, ByVal schedCount As Long) As String
    Dim q As String
    q = ""
    If closeBalance <> 0 Then
        If modFinance.GetAccountClass(accountID) = "Liability" Then
            If closeBalance > 0 Then
                q = accountName & " still owes " & modFinance.FormatMoney(closeBalance) & "."
            Else
                q = accountName & " has a credit of " & modFinance.FormatMoney(-closeBalance) & "."
            End If
        Else
            q = accountName & "'s balance is " & modFinance.FormatMoney(closeBalance) & ", not 0.00."
        End If
    End If
    If schedCount > 0 Then
        If q <> "" Then q = q & vbCrLf & vbCrLf
        If schedCount = 1 Then
            q = q & "1 scheduled transaction uses " & accountName & ". Closing the account stops it."
        Else
            q = q & schedCount & " scheduled transactions use " & accountName & _
                ". Closing the account stops them."
        End If
    End If
    q = q & vbCrLf & vbCrLf & "Close " & accountName
    If schedCount = 1 Then
        q = q & " and stop it?"
    ElseIf schedCount > 1 Then
        q = q & " and stop them?"
    Else
        q = q & " anyway?"
    End If
    CloseQuestionText = q
End Function

' ------------------------------------------------------------
' AM_Clear: Clear all input fields without saving
' Called by [Clear] button on Account Manager sheet
' ------------------------------------------------------------
Public Sub AM_Clear()
    Dim ws As Worksheet
    Dim errNum As Long
    Dim errDesc As String

    On Error GoTo ErrorHandler

    Set ws = ThisWorkbook.Worksheets(modFinance.SH_ACCT_MGMT)
    ResetToNeutral ws
    ShowStatus ws, "", False

    ' The cursor goes to Select Action, the box to use next. The box it was
    ' in may now be locked, and a locked box would still show its list
    ' arrow. Only while this sheet is the one showing: a build runs this
    ' too, with another sheet active.
    If ActiveSheet Is ws Then ws.Range("AM_Action").Select

    Exit Sub
ErrorHandler:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "AM_Clear error: " & errNum & " - " & errDesc
    On Error Resume Next
    modFinance.ReprotectSheet ws
End Sub

Public Function AM_GetEditAccountID() As String
    AM_GetEditAccountID = mEditAccountID
End Function

' ------------------------------------------------------------
' AM_LoadFromGrid: Populate input fields from an account record
' Called by Worksheet_BeforeDoubleClick on grid row
' ------------------------------------------------------------
Public Sub AM_LoadFromGrid(accountID As String)
    Dim ws As Worksheet
    Dim tblAcct As ListObject
    Dim i As Long
    Dim j As Long
    Dim accountType As String
    Dim errNum As Long
    Dim errDesc As String

    On Error GoTo ErrorHandler

    If Len(Trim(accountID)) = 0 Then Exit Sub

    Set ws = ThisWorkbook.Worksheets(modFinance.SH_ACCT_MGMT)
    RecoverFormState ws
    mLoadedIsClosed = False

    ' If in Delete mode, go straight to delete
    If mCurrentMode = MODE_DELETE Then
        mEditAccountID = accountID
        ' Delete mode: AM_EditAccountID deliberately NOT mirrored - no edit
        ' session is starting, so the instruction banner must not appear
        ' behind the delete confirmation dialog.
        Set tblAcct = modFinance.GetTable(modFinance.TBL_ACCOUNTS)
        If Not tblAcct Is Nothing Then
            For j = 1 To tblAcct.ListRows.count
                If CStr(modFinance.Nz(tblAcct.ListRows(j).Range.Cells(1, _
                    tblAcct.ListColumns("AccountID").Index).Value, "")) = accountID Then
                    ws.Range("AM_AccountName").Value = modFinance.Nz(tblAcct.ListRows(j).Range.Cells(1, _
                        tblAcct.ListColumns("AccountName").Index).Value, "")
                    Exit For
                End If
            Next j
        End If
        AM_Delete
        Exit Sub
    End If

    Set tblAcct = modFinance.GetTable(modFinance.TBL_ACCOUNTS)
    If tblAcct Is Nothing Then Exit Sub

    ' Suppress events to prevent Worksheet_Change from firing during population
    Application.EnableEvents = False
    modFinance.UnprotectSheet ws

    ' Clear existing fields (no events = no premature AM_OnTypeChange)
    ClearAllFields ws

    ' Sheet may have been re-protected by ClearAllFields - unprotect again
    modFinance.UnprotectSheet ws

    ' Find the account row
    For i = 1 To tblAcct.ListRows.count
        If CStr(modFinance.Nz(tblAcct.ListRows(i).Range.Cells(1, _
            tblAcct.ListColumns("AccountID").Index).Value, "")) = accountID Then

            With tblAcct.ListRows(i).Range
                ' Set module state
                mEditAccountID = accountID
                mCurrentMode = MODE_EDIT
                mFormStateKnown = True
                SetEditAccountIDCell ws, accountID

                accountType = CStr(modFinance.Nz(.Cells(1, tblAcct.ListColumns("AccountType").Index).Value, ""))

                ' Populate common fields
                ws.Range("AM_Action").Value = MODE_EDIT
                ws.Range("AM_AccountType").Value = accountType
                ws.Range("AM_AccountName").Value = modFinance.Nz(.Cells(1, tblAcct.ListColumns("AccountName").Index).Value, "")
                ws.Range("AM_Institution").Value = modFinance.Nz(.Cells(1, tblAcct.ListColumns("Institution").Index).Value, "")
                ws.Range("AM_AccountNumber").Value = modFinance.Nz(.Cells(1, tblAcct.ListColumns("AccountNumber").Index).Value, "")
                ws.Range("AM_OpeningBalance").Value = modFinance.Nz(.Cells(1, tblAcct.ListColumns("OpeningBalance").Index).Value, "")
                ws.Range("AM_OpeningDate").Value = modFinance.Nz(.Cells(1, tblAcct.ListColumns("OpeningDate").Index).Value, "")
                ws.Range("AM_Notes").Value = modFinance.Nz(.Cells(1, tblAcct.ListColumns("Notes").Index).Value, "")
                ws.Range("AM_IsClosed").Value = modFinance.IsYesOrTrue(.Cells(1, tblAcct.ListColumns("IsClosed").Index).Value)
                ws.Range("AM_ClosedDate").Value = modFinance.Nz(.Cells(1, tblAcct.ListColumns("ClosedDate").Index).Value, "")
                mLoadedIsClosed = modFinance.IsYesOrTrue(.Cells(1, tblAcct.ListColumns("IsClosed").Index).Value)
            End With

            Exit For
        End If
    Next i

    ' Load type-specific fields
    Select Case accountType
        Case AT_CREDIT_CARD
            LoadCCFields ws, accountID
        Case AT_LOAN
            LoadLoanFields ws, accountID
            LoadEscrowGrid ws, accountID
        Case AT_ASSET
            LoadAssetFields ws, accountID
    End Select

    ' Re-enable events before calling AM_OnTypeChange
    Application.EnableEvents = True

    ' Enable fields for editing
    SetCommonFieldStates ws, True
    AM_OnTypeChange

    ' Disable account type change in edit mode
    SetFieldEnabled ws, ws.Range("AM_AccountType"), False

    ' Status
    Dim displayName As String
    displayName = CStr(modFinance.Nz(ws.Range("AM_AccountName").Value, ""))

    ' A credit card that already has a monthly payment schedule shows the
    ' Schedule Monthly Payments checkbox checked, so the user can see that
    ' the schedule exists. The schedule itself is edited, skipped or
    ' deleted in Schedule & Pay Bills, never from here.
    If accountType = AT_CREDIT_CARD Then
        ws.Range("AM_CreateCCPayment").Value = (GetCCScheduleID(displayName) <> "")
    End If

    ShowStatusInfo ws, "Editing:  " & displayName

    modFinance.ReprotectSheet ws
    ' A form that scrolls with its list (a window too short to keep it
    ' frozen) is brought into view with the account it now shows.
    modView.ShowLoadedForm ws
    Exit Sub
ErrorHandler:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "AM_LoadFromGrid error: " & errNum & " - " & errDesc
    Application.EnableEvents = True
    modFinance.ReprotectSheet ws
End Sub

' ------------------------------------------------------------
' AM_OnTypeChange: Show/hide type-specific sections
' Called by Worksheet_Change when AM_AccountType changes
' ------------------------------------------------------------
Public Sub AM_OnTypeChange()
    Dim ws As Worksheet
    Dim accountType As String
    Dim errNum As Long
    Dim errDesc As String

    On Error GoTo ErrorHandler

    Set ws = ThisWorkbook.Worksheets(modFinance.SH_ACCT_MGMT)
    RecoverFormState ws
    accountType = Trim(CStr(modFinance.Nz(ws.Range("AM_AccountType").Value, "")))

    modFinance.UnprotectSheet ws

    ' Hide all type-specific sections first
    HideTypeSection ws, "AM_CCSection"
    HideTypeSection ws, "AM_LoanSection"
    HideTypeSection ws, "AM_AssetSection"
    ' Hide the HELOC "Begin Repayment" button by default; the AT_LOAN branch
    ' re-shows it for a HELOC via AM_ApplyLoanTypeVisibility. (Restore the Sub's
    ' own error handler afterward, not GoTo 0.)
    On Error Resume Next
    ws.Shapes("btnBeginRepayment").visible = False
    On Error GoTo ErrorHandler

    ' Show the relevant section and set field states
    Dim fieldsEnabled As Boolean
    fieldsEnabled = (mCurrentMode = MODE_NEW Or (mCurrentMode = MODE_EDIT And mEditAccountID <> ""))

    Select Case accountType
        Case AT_CREDIT_CARD
            ShowTypeSection ws, "AM_CCSection"
            SetCCFieldStates ws, fieldsEnabled
            SetFieldEnabled ws, ws.Range("AM_OpeningBalance"), fieldsEnabled

        Case AT_LOAN
            ShowTypeSection ws, "AM_LoanSection"
            SetLoanFieldStates ws, fieldsEnabled
            ' Hide fixed-loan-only fields when the loan is a HELOC
            AM_ApplyLoanTypeVisibility ws
            ' Lock AM_OpeningBalance for loans (Loan Wizard sets it)
            SetFieldEnabled ws, ws.Range("AM_OpeningBalance"), False
            ' New accounts: show the wizard placeholder (any typed
            ' value is replaced - the Loan Wizard owns this field).
            ' Edit mode: the loaded value is preserved.
            If mCurrentMode = MODE_NEW Then
                ws.Range("AM_OpeningBalance").Value = "(set by Loan Wizard)"
            End If

        Case AT_ASSET
            ShowTypeSection ws, "AM_AssetSection"
            SetAssetFieldStates ws, fieldsEnabled
            SetFieldEnabled ws, ws.Range("AM_OpeningBalance"), fieldsEnabled

        Case AT_CHECKING, AT_SAVINGS, AT_CASH, AT_INVESTMENT
            ' No type-specific section - common fields only
            SetFieldEnabled ws, ws.Range("AM_OpeningBalance"), fieldsEnabled

        Case Else
            ' Unknown or blank - hide all
            SetFieldEnabled ws, ws.Range("AM_OpeningBalance"), fieldsEnabled
    End Select

    ' Leaving Loan type: remove the wizard placeholder so it cannot
    ' linger into other account types (exact-match clear; a
    ' user-entered value is never touched).
    If accountType <> AT_LOAN Then
        If CStr(modFinance.Nz(ws.Range("AM_OpeningBalance").Value, "")) = "(set by Loan Wizard)" Then
            ws.Range("AM_OpeningBalance").Value = ""
        End If
    End If

    ' Clear handoff checkboxes (they are visible only in their sections).
    ' A new loan (not a HELOC) is set up in the Loan Wizard, so its
    ' checkbox starts checked: the wizard opens after Save unless the user
    ' clears it.
    On Error Resume Next
    ws.Range("AM_SetupLoanPayment").Value = NewLoanTermsHidden(ws)
    ws.Range("AM_CreateCCPayment").Value = False
    On Error GoTo ErrorHandler
    ShowNewAccountStatus ws

    modFinance.ReprotectSheet ws
    ' The form's rows changed: whether it stays frozen above the list is
    ' decided again for the window.
    modView.FitFreezeToWindow ws
    Exit Sub
ErrorHandler:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "AM_OnTypeChange error: " & errNum & " - " & errDesc
    modFinance.ReprotectSheet ws
    ' Rows may have changed before the error: the freeze is decided again
    modView.FitFreezeToWindow ws
End Sub

Private Function AM_GetHELOCPhase(ByVal accountID As String) As String
    ' Returns a saved HELOC's phase ("Draw" / "Repayment"). Empty string for a
    ' non-HELOC, an unknown account, or an unsaved (new) account.
    AM_GetHELOCPhase = ""
    If accountID = "" Then Exit Function
    Dim tbl As ListObject
    Set tbl = modFinance.GetTable(modFinance.TBL_LOAN)
    If tbl Is Nothing Then Exit Function
    Dim cAcct As Long, cType As Long, cPhase As Long, i As Long
    cAcct = tbl.ListColumns("AccountID").Index
    cType = tbl.ListColumns("LoanType").Index
    cPhase = tbl.ListColumns("HELOCPhase").Index
    For i = 1 To tbl.ListRows.count
        If modFinance.Nz(tbl.ListRows(i).Range.Cells(1, cAcct).Value, "") = accountID Then
            If UCase(Trim(CStr(modFinance.Nz(tbl.ListRows(i).Range.Cells(1, cType).Value, "")))) = "HELOC" Then
                AM_GetHELOCPhase = CStr(modFinance.Nz(tbl.ListRows(i).Range.Cells(1, cPhase).Value, ""))
            End If
            Exit Function
        End If
    Next i
End Function

Public Sub AM_ApplyLoanTypeVisibility(ws As Worksheet)
    ' For a HELOC, hides the amortizing-only fields + escrow (AM_LN_AmortOnly,
    ' which also contains the Setup-Payment checkbox) and shows the HELOC band
    ' (AM_LN_HelocOnly); the reverse for any other loan type. A new loan that
    ' is not a HELOC also hides its terms and escrow lines (the first area of
    ' AM_LN_AmortOnly, and its second down to the checkbox's row): they are
    ' entered in the Loan Wizard after Save. Assumes the sheet is already
    ' unprotected -- the caller manages protection.
    Dim lt As String
    lt = UCase(Trim(CStr(modFinance.Nz(ws.Range("AM_LN_LoanType").Value, ""))))
    On Error Resume Next
    ws.Range("AM_LN_AmortOnly").EntireRow.Hidden = (lt = "HELOC")
    ws.Range("AM_LN_HelocOnly").EntireRow.Hidden = (lt <> "HELOC")
    If NewLoanTermsHidden(ws) Then
        Dim amortRows As Range, boxRow As Long
        Set amortRows = ws.Range("AM_LN_AmortOnly")
        boxRow = ws.Range("AM_SetupLoanPayment").row
        amortRows.Areas(1).EntireRow.Hidden = True
        If amortRows.Areas.count > 1 Then
            If boxRow > amortRows.Areas(2).row Then
                ws.Range(ws.Rows(amortRows.Areas(2).row), ws.Rows(boxRow - 1)).Hidden = True
            End If
        End If
    End If
    ' key the phase indicator + Begin Repayment button on HELOCPhase.
    If lt = "HELOC" Then
        Dim amAcctID As String, amPhase As String
        amAcctID = AM_GetSelectedAccountID(ws)
        amPhase = AM_GetHELOCPhase(amAcctID)          ' "" for a new/unsaved HELOC
        If amPhase = "Repayment" Then
            ws.Range("AM_LN_HELOCPhase").Value = "Repayment Period"
        Else
            ws.Range("AM_LN_HELOCPhase").Value = "Draw Period"
        End If
        ' Button only for a SAVED, Draw-phase HELOC (hidden in repayment + Add mode).
        ws.Shapes("btnBeginRepayment").visible = (amAcctID <> "" And amPhase = "Draw")
    Else
        ws.Range("AM_LN_HELOCPhase").Value = ""
        ws.Shapes("btnBeginRepayment").visible = False
    End If
    ' A new loan of any type shows no frequency: a HELOC's payments are set
    ' up by its own setup, any other loan's in the Loan Wizard. A saved
    ' HELOC's interest is billed monthly; the Frequency field stays
    ' read-only here (change it later in Schedule & Pay Bills if a
    ' different cadence is needed).
    If AM_GetSelectedAccountID(ws) = "" Then
        ws.Range("AM_LN_Frequency").Value = ""
    ElseIf lt = "HELOC" Then
        ws.Range("AM_LN_Frequency").Value = "Monthly"
    End If
    On Error GoTo 0
End Sub

' ------------------------------------------------------------
' AM_OnLoanTypeChange: called by Worksheet_Change when AM_LN_LoanType
' changes. Shows the HELOC or the regular-loan fields, sets which fields
' can be typed in, and, for a new loan, checks the Loan Wizard checkbox
' (cleared for a HELOC, which is set up on this sheet).
' ------------------------------------------------------------
Public Sub AM_OnLoanTypeChange()
    Dim ws As Worksheet
    Dim boxWasHidden As Boolean
    Set ws = ThisWorkbook.Worksheets(modFinance.SH_ACCT_MGMT)
    RecoverFormState ws
    modFinance.UnprotectSheet ws
    boxWasHidden = ws.Range("AM_SetupLoanPayment").EntireRow.Hidden
    AM_ApplyLoanTypeVisibility ws
    SetLoanFieldStates ws, (mCurrentMode = MODE_NEW Or (mCurrentMode = MODE_EDIT And mEditAccountID <> ""))
    If mCurrentMode = MODE_NEW Then
        If Not NewLoanTermsHidden(ws) Then
            ' A HELOC is set up on this sheet: no Loan Wizard
            ws.Range("AM_SetupLoanPayment").Value = False
        Else
            ' Back from a HELOC: the terms typed for it are hidden now, so
            ' they are emptied (a hidden rate would be saved and checked
            ' unseen), and the checkbox is checked again. A box the user
            ' cleared stays clear when one regular loan type replaces another.
            ws.Range("AM_LN_InterestRate").Value = ""
            ws.Range("AM_LN_FirstPaymentDate").Value = ""
            If boxWasHidden Then ws.Range("AM_SetupLoanPayment").Value = True
        End If
        ShowNewAccountStatus ws
    End If
    modFinance.ReprotectSheet ws
    ' The form's rows changed: its freeze is decided again for the window
    modView.FitFreezeToWindow ws
End Sub

' ------------------------------------------------------------
' NewLoanTermsHidden: True for a new loan that is not a HELOC. Its terms
' (rate, dates, amounts, payment, interest type) and escrow lines are
' entered in the Loan Wizard after Save, so this sheet neither shows nor
' asks for them.
' ------------------------------------------------------------
Private Function NewLoanTermsHidden(ws As Worksheet) As Boolean
    NewLoanTermsHidden = False
    If mCurrentMode <> MODE_NEW Then Exit Function
    If Trim(CStr(modFinance.Nz(ws.Range("AM_AccountType").Value, ""))) <> AT_LOAN Then Exit Function
    If UCase(Trim(CStr(modFinance.Nz(ws.Range("AM_LN_LoanType").Value, "")))) = "HELOC" Then Exit Function
    NewLoanTermsHidden = True
End Function

' ------------------------------------------------------------
' ShowNewAccountStatus: New Account's status line after the account type
' or the loan type changes. A new loan (not a HELOC) is told its terms
' are entered in the Loan Wizard after Save.
' ------------------------------------------------------------
Private Sub ShowNewAccountStatus(ws As Worksheet)
    If mCurrentMode <> MODE_NEW Then Exit Sub
    If NewLoanTermsHidden(ws) Then
        ShowStatusInfo ws, "Fill in the loan's details below, then click Save.  With 'Setup Loan Payments " & _
                           "after Save' checked, the Loan Wizard opens next for its terms (rate, payment and dates)."
    Else
        ShowStatusInfo ws, "Enter all new account details in the form, then click Save."
    End If
End Sub

' ------------------------------------------------------------
' AM_RefreshGrid: Rebuild account listing grid
' Called after save/delete and on Worksheet_Activate
' ------------------------------------------------------------
Public Sub AM_RefreshGrid()
    ' Canonical grid pattern: VBA writes only Values + section header
    ' Font.Size (data-dependent presentation); bold on marker rows is
    ' native CF keyed on the hidden row-code column.
    ' Native cell formatting + CF rules on the sheet handle stripes,
    ' borders, alignment, number formats, and color signaling.

    Dim ws As Worksheet
    Dim tblAcct As ListObject
    Dim gridHeader As Range
    Dim startRow As Long
    Dim startCol As Long
    Dim gridLastRow As Long
    Dim r As Long
    Dim i As Long
    Dim accountType As String
    Dim typeOrder As Variant
    Dim t As Long
    Dim errNum As Long
    Dim errDesc As String

    On Error GoTo ErrorHandler

    Set ws = ThisWorkbook.Worksheets(modFinance.SH_ACCT_MGMT)
    Set tblAcct = modFinance.GetTable(modFinance.TBL_ACCOUNTS)

    Set gridHeader = ws.Range("AM_GridHeader")
    startRow = gridHeader.row + 1
    startCol = gridHeader.Column
    gridLastRow = startRow + DEFAULT_GRID_ROWS - 1

    modFinance.BeginBatch
    modFinance.UnprotectSheet ws

    ' Canonical clear: visible columns (offsets 0..7)
    modTheme.ResetGridCells ws, startRow, gridLastRow, _
                             startCol, startCol + 7

    ' Clear hidden helper columns (AccountID, row code) separately, values only
    ws.Range(ws.Cells(startRow, startCol + AM_GC_ACCT_ID_HIDDEN), _
             ws.Cells(gridLastRow, startCol + AM_GC_ROW_CODE)).ClearContents

    ' Hide all grid rows -- populate re-shows as it writes
    modTheme.HideGridTail ws, startRow, gridLastRow, startRow - 1

    ' Count accounts (rows with non-empty AccountID; skips template row).
    Dim realAccountCount As Long
    realAccountCount = 0
    If Not tblAcct Is Nothing Then
        Dim acctIDColIdx As Long
        acctIDColIdx = tblAcct.ListColumns("AccountID").Index
        Dim ar As Long
        For ar = 1 To tblAcct.ListRows.count
            If Len(Trim(CStr(modFinance.Nz( _
                tblAcct.ListRows(ar).Range.Cells(1, acctIDColIdx).Value, "")))) > 0 Then
                realAccountCount = realAccountCount + 1
            End If
        Next ar
    End If

    If tblAcct Is Nothing Or realAccountCount = 0 Then
        ws.Rows(startRow).Hidden = False
        ws.Cells(startRow, startCol).Value = _
            ChrW(8505) & " No accounts yet.  Add one above."
        GoTo CleanExit
    End If

    ' Build reconciliation date lookup dictionary
    Dim reconDict As Object
    Set reconDict = BuildReconDateDict()

    ' Build sorted account list by type grouping
    typeOrder = Array(AT_CHECKING, AT_SAVINGS, AT_CREDIT_CARD, AT_LOAN, _
                      AT_ASSET, AT_CASH, AT_INVESTMENT)

    Dim todayDate As Date
    todayDate = CDate(ThisWorkbook.names("Config_TodayNonVol").RefersToRange.Value)

    r = startRow
    Dim sectionBalanceTotal As Double
    Dim sectionHadRows As Boolean
    sectionHadRows = False
    sectionBalanceTotal = 0

    For t = LBound(typeOrder) To UBound(typeOrder)
        Dim currentType As String
        currentType = CStr(typeOrder(t))

        ' Collect this type's account rows (apply the Show Closed filter),
        ' then sort them alphabetically by AccountName before writing.
        Dim nameColIdx As Long, typeColIdx As Long, closedColIdx As Long
        nameColIdx = tblAcct.ListColumns("AccountName").Index
        typeColIdx = tblAcct.ListColumns("AccountType").Index
        closedColIdx = tblAcct.ListColumns("IsClosed").Index

        Dim idxArr() As Long
        Dim idxCount As Long
        idxCount = 0
        ReDim idxArr(1 To tblAcct.ListRows.count)

        For i = 1 To tblAcct.ListRows.count
            accountType = CStr(modFinance.Nz(tblAcct.ListRows(i).Range.Cells(1, _
                typeColIdx).Value, ""))
            If accountType = currentType Then
                ' Skip closed accounts unless Show Closed = Yes
                If Not modFinance.IsYesOrTrue(ws.Range("AM_ShowClosed").Value) Then
                    If modFinance.IsYesOrTrue(tblAcct.ListRows(i).Range.Cells(1, _
                        closedColIdx).Value) Then GoTo NextScan
                End If
                idxCount = idxCount + 1
                idxArr(idxCount) = i
            End If
NextScan:
        Next i

        If idxCount > 0 Then
            ' Insertion sort idxArr(1..idxCount) by AccountName (case-insensitive)
            Dim sortA As Long, sortB As Long, keyIdx As Long, keyName As String
            For sortA = 2 To idxCount
                keyIdx = idxArr(sortA)
                keyName = CStr(modFinance.Nz(tblAcct.ListRows(keyIdx).Range.Cells(1, _
                    nameColIdx).Value, ""))
                sortB = sortA - 1
                Do While sortB >= 1
                    If StrComp(CStr(modFinance.Nz(tblAcct.ListRows(idxArr(sortB)).Range.Cells(1, _
                        nameColIdx).Value, "")), keyName, vbTextCompare) <= 0 Then Exit Do
                    idxArr(sortB + 1) = idxArr(sortB)
                    sortB = sortB - 1
                Loop
                idxArr(sortB + 1) = keyIdx
            Next sortA

            ' First (visible) account of this type -- write prior section's
            ' subtotal (if any) and this section's header.
            If sectionHadRows Then
                WriteSubtotalRow ws, r, startCol, sectionBalanceTotal
                r = r + 1
                sectionBalanceTotal = 0
            End If

            ' Section header row: type name at the section font size;
            ' the row code lets native CF own its bold.
            ws.Rows(r).Hidden = False
            ws.Cells(r, startCol).Value = currentType
            ws.Cells(r, startCol).Font.Size = modTheme.FONT_SIZE_SECTION
            ws.Cells(r, startCol + AM_GC_ROW_CODE).Value = modTheme.MARKER_SECTION
            r = r + 1

            ' Write account rows in sorted (A-Z) order (also unhides)
            Dim sortedPos As Long
            Dim rowBalance As Double
            For sortedPos = 1 To idxCount
                i = idxArr(sortedPos)
                rowBalance = WriteGridRow(ws, tblAcct, i, r, startCol, _
                                          reconDict, todayDate)
                sectionBalanceTotal = sectionBalanceTotal + rowBalance
                sectionHadRows = True
                r = r + 1

                ' Cap at grid capacity
                If r > gridLastRow Then GoTo PostPopulate
            Next sortedPos
        End If
    Next t

    ' Write subtotal for the final section
    If sectionHadRows And r <= gridLastRow Then
        WriteSubtotalRow ws, r, startCol, sectionBalanceTotal
        r = r + 1
    End If

PostPopulate:
    ' (rows above r are already shown by the writes; rows >= r stay hidden)

CleanExit:
    modFinance.ReprotectSheet ws
    modFinance.EndBatch
    On Error Resume Next
    modFinance.ScrollTo ws.Range("AM_ScrollTarget")
    On Error GoTo 0
    Exit Sub
ErrorHandler:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "AM_RefreshGrid error: " & errNum & " - " & errDesc
    modFinance.ReprotectSheet ws
    modFinance.EndBatch
End Sub

Public Sub AM_SetupLoanPayment()
    ' Navigates to Loan Wizard for the currently loaded loan account.
    ' Can be called from a button OR triggered by the AM_SetupLoanPayment checkbox at save time.
    Dim ws As Worksheet
    Dim accountID As String
    Set ws = ThisWorkbook.Worksheets(modFinance.SH_ACCT_MGMT)

    accountID = AM_GetSelectedAccountID(ws)
    If accountID = "" Then
        ShowStatus ws, "Select Edit Account above, then double-click an existing account below to set up the loan payment.", True
        Exit Sub
    End If

    If modFinance.GetAccountType(accountID) <> "Loan" Then
        ShowStatus ws, "Setup Payment is only available for Loan accounts.", True
        Exit Sub
    End If

    modLoanWizard.LW_Open accountID, "AccountManagement"
End Sub

' ============================================================
' AM_BeginHELOCRepayment
' Manually starts a HELOC's repayment period from Account Manager
' (the btnBeginRepayment shape). Same transition as the date-driven
' open-time sweep, on demand. Reads the loaded account, confirms,
' calls modLoanWizard.LW_BeginHELOCRepayment, and reports the result.
' ============================================================
Public Sub AM_BeginHELOCRepayment()
    Dim ws As Worksheet
    Dim accountID As String
    Dim errNum As Long, errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean

    On Error GoTo RepayFail
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents
    Set ws = ThisWorkbook.Worksheets(modFinance.SH_ACCT_MGMT)

    accountID = AM_GetSelectedAccountID(ws)
    If accountID = "" Then
        ShowStatus ws, "Load a HELOC first - double-click it in the Account Listing below.", True
        Exit Sub
    End If

    ' Read LoanType + phase for specific, friendly messages.
    Dim isHeloc As Boolean, phase As String
    Dim tbl As ListObject, i As Long
    Set tbl = modFinance.GetTable(modFinance.TBL_LOAN)
    If Not tbl Is Nothing Then
        For i = 1 To tbl.ListRows.count
            With tbl.ListRows(i).Range
                If CStr(modFinance.Nz(.Cells(1, tbl.ListColumns("AccountID").Index).Value, "")) = accountID Then
                    isHeloc = (UCase(Trim(CStr(modFinance.Nz(.Cells(1, _
                        tbl.ListColumns("LoanType").Index).Value, "")))) = "HELOC")
                    phase = CStr(modFinance.Nz(.Cells(1, _
                        tbl.ListColumns("HELOCPhase").Index).Value, ""))
                    Exit For
                End If
            End With
        Next i
    End If

    If Not isHeloc Then
        ShowStatus ws, "Begin Repayment is only available for a HELOC account.", True
        Exit Sub
    End If
    If phase = "Repayment" Then
        ShowStatus ws, "This HELOC is already in its repayment period.", True
        Exit Sub
    End If

    ' Confirm -- generates the repayment schedule and stops further draws.
    ' The balance shown is what the HELOC owes; a HELOC at 0.00 or in credit
    ' owes nothing and gets no schedule, and the question says so (with the
    ' credit, when it shows one).
    Dim balNow As Double
    balNow = modFinance.AsMoney(modFinance.GetAccountBalance(accountID))
    ' A draw-period payment still due is posted or skipped first, before
    ' anything is asked.
    If balNow > 0 And modLoanWizard.HELOCDrawPaymentDue(accountID) Then
        ShowStatus ws, "Post or skip " & modFinance.GetAccountName(accountID) & _
                       "'s past-due payment on Schedule & Pay Bills first.", True
        Exit Sub
    End If
    Dim cMsg As String
    cMsg = "Begin the repayment period for " & modFinance.GetAccountName(accountID) & _
           " now?" & vbCrLf & vbCrLf
    If balNow < 0 Then
        cMsg = cMsg & "This HELOC owes nothing (a credit of " & modFinance.FormatMoney(-balNow) & _
               "), so no payments will be scheduled, and it blocks any further draws. " & _
               "This can't be undone from here."
    ElseIf balNow = 0 Then
        cMsg = cMsg & "This HELOC owes nothing, so no payments will be scheduled, and it " & _
               "blocks any further draws. This can't be undone from here."
    Else
        cMsg = cMsg & "This generates a repayment schedule on the current balance of " & _
               modFinance.FormatMoney(balNow) & " and blocks any further draws. " & _
               "This can't be undone from here."
    End If
    If MsgBox(cMsg, vbYesNo + vbQuestion + vbDefaultButton2, "Begin Repayment Period") <> vbYes Then Exit Sub

    Dim ok As Boolean, msg As String
    ok = modLoanWizard.LW_BeginHELOCRepayment(accountID, msg)

    ' Reload first so the panel + button reflect the new phase, then show the
    ' result so the status message is what the user sees last.
    If ok Then AM_LoadFromGrid accountID
    ShowStatus ws, msg, Not ok
    Exit Sub

RepayFail:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "AM_BeginHELOCRepayment", errNum, errDesc, entryDepth, entryEvents, ws
    MsgBox "Begin Repayment Period didn't complete because of an unexpected error (" & _
           modFinance.ErrorDetail(errNum, errDesc) & "). Check the HELOC in " & _
           "Account Manager and Schedule & Pay Bills before trying again.", vbCritical, "Begin Repayment Period"
End Sub

' ============================================================
' AM_GoToReconciliation
' Navigates to Bank Reconciliation pre-loaded with the
' currently selected account on Account Manager.
' Called by the "Balance Account" shape on the AM sheet.
'
' No-account state:  shows AM status message and returns.
' Asset:             shows AM status message and returns
'                    (the grid does not nag Assets to reconcile;
'                    manual reconciliation stays available via the
'                    Register shortcut or the sheet itself).
' All other types (Checking, Savings, Credit Card, Loan,
'   Investment, Cash or Payment Service) are passed through.
' ============================================================
Public Sub AM_GoToReconciliation()
    Dim ws As Worksheet
    Dim accountID As String
    Dim accountName As String
    Dim accountType As String
    Dim errNum As Long, errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean

    On Error GoTo GoFail
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents
    Set ws = ThisWorkbook.Worksheets(modFinance.SH_ACCT_MGMT)

    ' Guard 1: an account must be loaded
    accountID = AM_GetSelectedAccountID(ws)
    If accountID = "" Then
        ShowStatus ws, "Select an account first - double-click an account in the display list below.", True
        Exit Sub
    End If

    accountName = modFinance.GetAccountName(accountID)
    If accountName = "" Then
        ShowStatus ws, "Could not resolve the selected account.  Please reload it.", True
        Exit Sub
    End If

    ' Guard 2: type must be reconcilable
    accountType = modFinance.GetAccountType(accountID)
    Select Case accountType
        Case "Asset"
            ShowStatus ws, "Reconciliation isn't applicable for " & accountType & " accounts.", True
            Exit Sub
    End Select

    ' Bank Reconciliation opens with the account loaded, shown once
    modFinance.ShowBankReconciliationFor accountName
    Exit Sub

GoFail:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "AM_GoToReconciliation", errNum, errDesc, entryDepth, entryEvents, ws
    MsgBox "Bank Reconciliation couldn't be opened for this account because of an unexpected error (" & _
           modFinance.ErrorDetail(errNum, errDesc) & "). " & _
           "Please try again.", vbCritical, "Balance Account"
End Sub

' ============================================================
' PRIVATE: RESET HELPER
' ============================================================

Private Sub ResetToNeutral(ws As Worksheet)
    ' Resets the entire input area to neutral state
    modFinance.UnprotectSheet ws

    mEditAccountID = ""
    mCurrentMode = ""
    mFormStateKnown = True
    SetEditAccountIDCell ws, ""

    ClearAllFields ws

    ws.Range("AM_Action").Value = MODE_SELECT
    SetCommonFieldStates ws, False
    AM_OnTypeChange

    On Error Resume Next
    ws.Range("AM_SetupLoanPayment").Value = False
    ws.Range("AM_CreateCCPayment").Value = False
    On Error GoTo 0

    modFinance.ReprotectSheet ws
End Sub

Private Sub ClearAllFields(ws As Worksheet)
    ' Clears all input field values without changing protection/state
    On Error Resume Next

    modFinance.UnprotectSheet ws

    ' Common fields
    ws.Range("AM_AccountType").Value = ""
    ws.Range("AM_AccountName").Value = ""
    ws.Range("AM_Institution").Value = ""
    ws.Range("AM_AccountNumber").Value = ""
    ws.Range("AM_OpeningBalance").Value = ""
    ws.Range("AM_OpeningDate").Value = ""
    ws.Range("AM_Notes").Value = ""
    ws.Range("AM_IsClosed").Value = False
    ws.Range("AM_ClosedDate").Value = ""

    ' CC fields
    ClearCCFields ws

    ' Loan fields
    ClearLoanFields ws

    On Error Resume Next
    ws.Range("AM_SetupLoanPayment").Value = False
    ws.Range("AM_CreateCCPayment").Value = False
    On Error GoTo 0

    ' Asset fields
    ClearAssetFields ws

    ' Escrow
    ClearEscrowGrid ws

    ' NOTE: AM_Status is intentionally NOT cleared here.
    ' Status messages persist until next AM_Action selection.

    modFinance.ReprotectSheet ws
    On Error GoTo 0
End Sub

Private Sub SetEditAccountIDCell(ws As Worksheet, ByVal accountID As String)
    ' Mirrors the module-level mEditAccountID into the hidden
    ' AM_EditAccountID cell so native formulas (the action label, the
    ' loan-setup checkbox label, the grid row pointer
    ' and the AM_EditHelpText banner) can key off the live edit state, and
    ' shows/hides the instruction banner rows in lockstep.
    ' Keep every mEditAccountID assignment paired with a call to this helper
    ' (exception: AM_LoadFromGrid's DELETE branch, deliberately unmirrored).
    ' Callers already hold the sheet unprotected; this helper deliberately
    ' does NOT touch protection - a mid-flow reprotect breaks field
    ' population (see the ClearAllFields note inside AM_LoadFromGrid).
    ' On Error guard: resilient if the edit-state named ranges have not been
    ' created yet.
    Dim prevEE As Boolean
    prevEE = Application.EnableEvents
    Application.EnableEvents = False
    On Error Resume Next
    ws.Range("AM_EditAccountID").Value = accountID
    ws.Range("AM_EditHelpSection").EntireRow.Hidden = (accountID = "")
    On Error GoTo 0
    ' The stored record's code as it was loaded, to tell later whether the
    ' account was changed on another sheet meanwhile
    RecordLoadedCode ws, accountID
    Application.EnableEvents = prevEE
End Sub

Private Sub RecordLoadedCode(ws As Worksheet, ByVal accountID As String)
    ' Keeps the loaded account's code (modFinance.RecordFingerprint) in the
    ' hidden AM_LoadedSnapshot cell, or empties it when nothing is loaded.
    ' A failure leaves the cell empty, so nothing is compared with an old
    ' code.
    Dim rng As Range
    Dim errNum As Long, errDesc As String
    Set rng = modFinance.NamedRangeOrNothing("AM_LoadedSnapshot")
    If rng Is Nothing Then
        Debug.Print "RecordLoadedCode: the name AM_LoadedSnapshot is missing; changes made elsewhere will not be noticed."
        Exit Sub
    End If
    On Error GoTo RecordFail
    If accountID = "" Then
        rng.Cells(1, 1).Value = ""
    Else
        rng.Cells(1, 1).Value = LoadedAccountCode(accountID)
    End If
    Exit Sub

RecordFail:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "RecordLoadedCode error: " & errNum & " - " & errDesc & " (" & accountID & ")"
    On Error Resume Next
    rng.Cells(1, 1).Value = ""
End Sub

Private Function LoadedAccountCode(ByVal accountID As String) As String
    ' Everything Account Manager loads for an account and can save back:
    ' the account, its card, loan or asset details and its escrow items.
    LoadedAccountCode = modFinance.RecordFingerprint(accountID, _
        Array(modFinance.TBL_ACCOUNTS, modFinance.TBL_CC, modFinance.TBL_LOAN, _
              modFinance.TBL_ASSET, modFinance.TBL_ESCROW), _
        Array("AccountID", "AccountID", "AccountID", "AccountID", "AccountID"))
End Function

' ------------------------------------------------------------
' ClearFormIfRecordChanged - the account open for editing was changed on
' another sheet after it was loaded here (a statement finished on Bank
' Reconciliation, a rollover, a payment that moved its next due date, the
' Loan Wizard): the form is cleared, so Save cannot write its older
' figures back, and the status line says so. Run when the sheet is shown
' and at Save. True when the form was cleared.
' ------------------------------------------------------------
Public Function ClearFormIfRecordChanged() As Boolean
    Dim ws As Worksheet
    Dim rng As Range
    Dim editID As String, keptCode As String, acctName As String

    ClearFormIfRecordChanged = False
    Set ws = ThisWorkbook.Worksheets(modFinance.SH_ACCT_MGMT)
    editID = Trim$(modFinance.CellKey(ws.Range("AM_EditAccountID").Value))
    If editID = "" Then Exit Function
    Set rng = modFinance.NamedRangeOrNothing("AM_LoadedSnapshot")
    If rng Is Nothing Then Exit Function
    keptCode = modFinance.CellKey(rng.Cells(1, 1).Value)
    If keptCode = "" Then Exit Function
    If LoadedAccountCode(editID) = keptCode Then Exit Function

    acctName = modFinance.GetAccountName(editID)
    If acctName = "" Then acctName = "The account"
    Debug.Print "ClearFormIfRecordChanged: " & editID & " changed since it was loaded; the form is cleared."
    ResetToNeutral ws
    ShowStatus ws, acctName & " was changed elsewhere after it was loaded here, so the form was cleared.  " & _
                   "Double-click it in the list below to load it again.", True
    ClearFormIfRecordChanged = True
End Function

' ------------------------------------------------------------
' ResetFormOnOpen - the workbook opens with Account Manager empty, as the
' other forms are: no action chosen and no account loaded. A failure is
' named in the message the open ends with.
' ------------------------------------------------------------
Public Sub ResetFormOnOpen()
    Dim ws As Worksheet
    Dim errNum As Long, errDesc As String

    On Error GoTo ResetFail
    Set ws = ThisWorkbook.Worksheets(modFinance.SH_ACCT_MGMT)
    ResetToNeutral ws
    ShowStatus ws, "", False
    Exit Sub

ResetFail:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "ResetFormOnOpen error: " & errNum & " - " & errDesc
    On Error Resume Next
    modFinance.ReprotectSheet ws
    modFinance.OpenStepReport "note", "preparing the sheets", modFinance.ErrorDetail(errNum, errDesc)
End Sub

' ------------------------------------------------------------
' RecoverFormState - after a reset of the macros (End clicked on Excel's
' own run-time error message, or the code edited) the chosen action and the
' account open for editing are gone from memory while the form still shows
' them. They are read back from the Action box and the hidden
' AM_EditAccountID cell, which mirrors the account open for editing (never
' in Delete Account, where a double-click deletes); whether that account
' was already closed is read back from its stored record. Nothing is read
' once the action is known this session (mFormStateKnown). The workbook
' opens with the form empty (ResetFormOnOpen).
' ------------------------------------------------------------
Private Sub RecoverFormState(ws As Worksheet)
    Dim action As String
    Dim editID As String
    Dim tblAcct As ListObject
    Dim r As Long

    If mFormStateKnown Then Exit Sub
    mFormStateKnown = True
    action = Trim$(modFinance.CellKey(ws.Range("AM_Action").Value))
    If action <> MODE_NEW And action <> MODE_EDIT And action <> MODE_DELETE Then Exit Sub

    mCurrentMode = action
    If action = MODE_EDIT Then
        editID = Trim$(modFinance.CellKey(ws.Range("AM_EditAccountID").Value))
        If editID <> "" Then
            mEditAccountID = editID
            mLoadedIsClosed = False
            Set tblAcct = modFinance.GetTable(modFinance.TBL_ACCOUNTS)
            If Not tblAcct Is Nothing Then
                r = modFinance.FindTableRow(tblAcct, "AccountID", editID)
                If r > 0 Then
                    mLoadedIsClosed = modFinance.IsYesOrTrue( _
                        tblAcct.DataBodyRange.Cells(r, tblAcct.ListColumns("IsClosed").Index).Value)
                End If
            End If
        End If
    End If
    Debug.Print "RecoverFormState: the macros held no form state (a reset of the macros); " & _
                "the action " & action & IIf(mEditAccountID <> "", " and account " & mEditAccountID, "") & _
                " were read back from the form."
End Sub

Private Function GetCCScheduleID(ByVal ccAccountName As String) As String
    ' Returns the ScheduleID of the first active CC payment schedule for
    ' this card, or "" if none exists.  Respects IsActive so soft-deleted
    ' schedules don't block new setup.
    Dim tbl As ListObject
    Dim i As Long
    Dim ccAccountID As String

    GetCCScheduleID = ""
    ccAccountID = modFinance.GetAccountIDByName(ccAccountName)
    If ccAccountID = "" Then Exit Function

    Set tbl = modFinance.GetTable(modFinance.TBL_SCHEDULED)
    If tbl Is Nothing Then Exit Function

    Dim cSchedID As Long, cLinkedDebt As Long, cDebtType As Long, cActive As Long
    cSchedID = tbl.ListColumns("ScheduleID").Index
    cLinkedDebt = tbl.ListColumns("LinkedDebtAccountID").Index
    cDebtType = tbl.ListColumns("DebtPaymentType").Index
    cActive = tbl.ListColumns("IsActive").Index

    For i = 1 To tbl.ListRows.count
        If CStr(modFinance.Nz(tbl.ListRows(i).Range.Cells(1, cLinkedDebt).Value, "")) = ccAccountID Then
            If CStr(modFinance.Nz(tbl.ListRows(i).Range.Cells(1, cDebtType).Value, "")) = "Credit Card" Then
                If modFinance.IsYesOrTrue(tbl.ListRows(i).Range.Cells(1, cActive).Value) Then
                    GetCCScheduleID = CStr(modFinance.Nz(tbl.ListRows(i).Range.Cells(1, cSchedID).Value, ""))
                    Exit Function
                End If
            End If
        End If
    Next i
End Function

Private Function GetLastCreatedAccountID(ws As Worksheet, accountType As String) As String
    ' After SaveNewAccount, find the account by name to get its ID
    Dim accountName As String
    Dim tbl As ListObject

    GetLastCreatedAccountID = ""
    accountName = Trim(CStr(modFinance.Nz(ws.Range("AM_AccountName").Value, "")))
    If accountName = "" Then Exit Function

    GetLastCreatedAccountID = modFinance.GetAccountIDByName(accountName)
End Function

' ============================================================
' PRIVATE: Write one account data row
' Returns the balance value for subtotal accumulation
' ============================================================

Private Function WriteGridRow(ws As Worksheet, tblAcct As ListObject, _
                         rowIdx As Long, destRow As Long, startCol As Long, _
                         reconDict As Object, todayDate As Date) As Double
    ' Writes ONLY values + row visibility.  Native cell formatting and CF
    ' rules on the sheet handle alignment, number formats, fills, borders,
    ' font color (closed status, negative balance, overdue/never reconciled).
    '
    ' Grid columns (offsets from the AM_GridHeader anchor column):
    '   +0=Name, +1=AcctNumber, +2=Institution, +3=Balance,
    '   +4=Rate/Limit, +5=Status, +6=LastReconciled,
    '   +11=AccountID (hidden)

    Dim accountID As String
    Dim accountType As String
    Dim isClosed As Boolean
    Dim balance As Double

    ' Make row visible
    ws.Rows(destRow).Hidden = False

    With tblAcct.ListRows(rowIdx).Range
        accountID = CStr(modFinance.Nz(.Cells(1, tblAcct.ListColumns("AccountID").Index).Value, ""))
        accountType = CStr(modFinance.Nz(.Cells(1, tblAcct.ListColumns("AccountType").Index).Value, ""))
        isClosed = modFinance.IsYesOrTrue(.Cells(1, tblAcct.ListColumns("IsClosed").Index).Value)
        balance = CDbl(modFinance.Nz(.Cells(1, tblAcct.ListColumns("CurrentBalance").Index).Value, 0))

        ws.Cells(destRow, startCol).Value = modFinance.Nz( _
            .Cells(1, tblAcct.ListColumns("AccountName").Index).Value, "")
        ws.Cells(destRow, startCol + 1).Value = modFinance.Nz( _
            .Cells(1, tblAcct.ListColumns("AccountNumber").Index).Value, "")
        ws.Cells(destRow, startCol + 2).Value = modFinance.Nz( _
            .Cells(1, tblAcct.ListColumns("Institution").Index).Value, "")
        ws.Cells(destRow, startCol + 3).Value = balance
        ws.Cells(destRow, startCol + 4).Value = GetRateOrLimit(accountID, accountType)
        ws.Cells(destRow, startCol + 5).Value = IIf(isClosed, "Closed", "Open")
    End With

    ' Last Reconciled (col +6). Asset and Cash or Payment Service accounts
    ' are never reconciled - leave the cell blank instead of a misleading
    ' "Never Reconciled" nag. Explicit "" write, not a skip: grid rows are
    ' reused across refreshes, so the cell must be overwritten every pass.
    If accountType = AT_ASSET Or accountType = AT_CASH Then
        ws.Cells(destRow, startCol + 6).Value = ""
    ElseIf reconDict.Exists(accountID) Then
        ws.Cells(destRow, startCol + 6).Value = CDate(reconDict(accountID))
    Else
        ws.Cells(destRow, startCol + 6).Value = "Never Reconciled"
    End If

    ' AccountID -> hidden helper column (offset +11)
    ws.Cells(destRow, startCol + AM_GC_ACCT_ID_HIDDEN).Value = accountID

    WriteGridRow = balance
End Function

' ============================================================
' PRIVATE: Write section subtotal row
' ============================================================

Private Sub WriteSubtotalRow(ws As Worksheet, destRow As Long, _
                              startCol As Long, totalBalance As Double)
    ' Subtotal row: balance value in the Balance column plus the row
    ' code; native CF keyed on the code owns the bold, and the
    ' negative-value color and base formatting are native as well.

    ws.Rows(destRow).Hidden = False
    ws.Cells(destRow, startCol + 3).Value = totalBalance
    ws.Cells(destRow, startCol + AM_GC_ROW_CODE).Value = modTheme.MARKER_TOTAL
End Sub

' ============================================================
' PRIVATE: Build reconciliation date dictionary
' Returns Dictionary: AccountID -> max CompletedDate
' ============================================================

Private Function BuildReconDateDict() As Object
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")

    Dim tbl As ListObject
    On Error Resume Next
    Set tbl = ThisWorkbook.Worksheets("data_bankrecs") _
              .ListObjects("tbl_BankReconcil")
    On Error GoTo 0

    If tbl Is Nothing Then
        Set BuildReconDateDict = dict
        Exit Function
    End If

    If tbl.ListRows.count = 0 Then
        Set BuildReconDateDict = dict
        Exit Function
    End If

    Dim cAcctID As Long, cCompleted As Long, cIsCompleted As Long
    cAcctID = tbl.ListColumns("AccountID").Index
    cCompleted = tbl.ListColumns("CompletedDate").Index
    cIsCompleted = tbl.ListColumns("IsCompleted").Index

    ' The records are read in one block
    Dim body As Variant
    body = modFinance.ReadTableBody(tbl)
    If Not IsArray(body) Then
        Set BuildReconDateDict = dict
        Exit Function
    End If

    Dim i As Long
    For i = 1 To UBound(body, 1)
        ' Only include completed reconciliations
        If modFinance.IsYesOrTrue(body(i, cIsCompleted)) Then
            Dim acctID As String
            acctID = CStr(modFinance.Nz(body(i, cAcctID), ""))
            If acctID <> "" Then
                Dim completedDate As Variant
                completedDate = body(i, cCompleted)
                If IsDate(completedDate) Then
                    If dict.Exists(acctID) Then
                        If CDate(completedDate) > CDate(dict(acctID)) Then
                            dict(acctID) = completedDate
                        End If
                    Else
                        dict(acctID) = completedDate
                    End If
                End If
            End If
        End If
    Next i

    Set BuildReconDateDict = dict
End Function

Private Function GetRateOrLimit(accountID As String, accountType As String) As Variant
    Dim tbl As ListObject
    Dim i As Long

    Select Case accountType
        Case AT_CREDIT_CARD
            Set tbl = modFinance.GetTable(modFinance.TBL_CC)
            If Not tbl Is Nothing Then
                For i = 1 To tbl.ListRows.count
                    If CStr(modFinance.Nz(tbl.ListRows(i).Range.Cells(1, _
                        tbl.ListColumns("AccountID").Index).Value, "")) = accountID Then
                        ' EffectiveRate carries an intro rate while one is
                        ' running; a file without that column falls back to
                        ' the ordinary rate. The column is checked by asking
                        ' the table - trapping an error here would fall back
                        ' whenever Err still carried a number from earlier,
                        ' and a card on an intro rate would show its
                        ' ordinary rate instead.
                        If modFinance.TableHasColumn(tbl, "EffectiveRate") Then
                            GetRateOrLimit = modFinance.Nz(tbl.ListRows(i).Range.Cells(1, _
                                tbl.ListColumns("EffectiveRate").Index).Value, 0)
                        Else
                            GetRateOrLimit = modFinance.Nz(tbl.ListRows(i).Range.Cells(1, _
                                tbl.ListColumns("InterestRate").Index).Value, 0)
                        End If
                        Exit Function
                    End If
                Next i
            End If

        Case AT_LOAN
            Set tbl = modFinance.GetTable(modFinance.TBL_LOAN)
            If Not tbl Is Nothing Then
                For i = 1 To tbl.ListRows.count
                    If CStr(modFinance.Nz(tbl.ListRows(i).Range.Cells(1, _
                        tbl.ListColumns("AccountID").Index).Value, "")) = accountID Then
                        GetRateOrLimit = modFinance.Nz(tbl.ListRows(i).Range.Cells(1, _
                            tbl.ListColumns("InterestRate").Index).Value, 0)
                        Exit Function
                    End If
                Next i
            End If

        Case AT_ASSET
            GetRateOrLimit = ""
            Exit Function
    End Select

    GetRateOrLimit = ""
End Function

Private Function GetScheduledNextDueDate(ByVal accountID As String) As Variant
    Dim tbl As ListObject
    Dim i As Long
    Dim bestDate As Variant

    GetScheduledNextDueDate = Empty
    bestDate = Empty

    On Error Resume Next
    Set tbl = modFinance.GetTable(modFinance.TBL_SCHEDULED)
    On Error GoTo 0
    If tbl Is Nothing Then Exit Function

    Dim cAcct As Long, cLinked As Long, cActive As Long, cDue As Long
    cAcct = tbl.ListColumns("AccountID").Index
    cLinked = tbl.ListColumns("LinkedDebtAccountID").Index
    cActive = tbl.ListColumns("IsActive").Index
    cDue = tbl.ListColumns("NextDueDate").Index

    For i = 1 To tbl.ListRows.count
        With tbl.ListRows(i).Range
            ' Match by LinkedDebtAccountID (CC payment targets the CC account)
            If CStr(modFinance.Nz(.Cells(1, cLinked).Value, "")) = accountID Then
                If modFinance.IsYesOrTrue(.Cells(1, cActive).Value) Then
                    Dim dueVal As Variant
                    dueVal = .Cells(1, cDue).Value
                    If IsDate(dueVal) Then
                        If IsEmpty(bestDate) Then
                            bestDate = CDate(dueVal)
                        ElseIf CDate(dueVal) < bestDate Then
                            bestDate = CDate(dueVal)
                        End If
                    End If
                End If
            End If
        End With
    Next i

    GetScheduledNextDueDate = bestDate
End Function

Private Function GetLastStatementDate(ByVal accountID As String) As Variant
    Dim tbl As ListObject
    Dim i As Long
    Dim bestDate As Variant

    GetLastStatementDate = Empty
    bestDate = Empty

    On Error Resume Next
    Set tbl = modFinance.GetTable(modFinance.TBL_BANK_RECONCIL)
    On Error GoTo 0
    If tbl Is Nothing Then Exit Function

    Dim cAcct As Long, cStmtDate As Long
    cAcct = tbl.ListColumns("AccountID").Index
    cStmtDate = tbl.ListColumns("StatementDate").Index

    ' The records are read in one block
    Dim body As Variant
    body = modFinance.ReadTableBody(tbl)
    If Not IsArray(body) Then Exit Function

    For i = 1 To UBound(body, 1)
        If CStr(modFinance.Nz(body(i, cAcct), "")) = accountID Then
            Dim stmtDate As Variant
            stmtDate = body(i, cStmtDate)
            If IsDate(stmtDate) Then
                If IsEmpty(bestDate) Then
                    bestDate = CDate(stmtDate)
                ElseIf CDate(stmtDate) > bestDate Then
                    bestDate = CDate(stmtDate)
                End If
            End If
        End If
    Next i

    GetLastStatementDate = bestDate
End Function

' ============================================================
' PRIVATE: SAVE OPERATIONS
' ============================================================

Private Sub SaveNewAccount(ws As Worksheet, accountType As String)
    Dim tblAcct As ListObject
    Dim newRow As ListRow
    Dim newID As String

    Set tblAcct = modFinance.GetTable(modFinance.TBL_ACCOUNTS)
    If tblAcct Is Nothing Then
        ShowStatus ws, "The data table, tbl_Accounts, was not found.", True
        Exit Sub
    End If

    newID = modFinance.GetNextAccountID()

    Set newRow = tblAcct.ListRows.Add
    With newRow.Range
        .Cells(1, tblAcct.ListColumns("AccountID").Index).Value = newID
        .Cells(1, tblAcct.ListColumns("AccountName").Index).Value = Trim(ws.Range("AM_AccountName").Value)
        .Cells(1, tblAcct.ListColumns("AccountType").Index).Value = accountType
        .Cells(1, tblAcct.ListColumns("AccountNumber").Index).Value = Trim(CStr(modFinance.Nz(ws.Range("AM_AccountNumber").Value, "")))
        .Cells(1, tblAcct.ListColumns("Institution").Index).Value = Trim(CStr(modFinance.Nz(ws.Range("AM_Institution").Value, "")))
        ' Loan OpeningBalance is set by Loan Wizard, not by AM_Save.
        ' Exception: a HELOC has no Wizard step, so seed its opening balance to 0
        ' here on create (draws are recorded later in the Account Register).
        If accountType <> AT_LOAN Then
            .Cells(1, tblAcct.ListColumns("OpeningBalance").Index).Value = modFinance.AsMoney(ws.Range("AM_OpeningBalance").Value)
        ElseIf UCase(Trim(CStr(modFinance.Nz(ws.Range("AM_LN_LoanType").Value, "")))) = "HELOC" Then
            .Cells(1, tblAcct.ListColumns("OpeningBalance").Index).Value = 0
        End If
        .Cells(1, tblAcct.ListColumns("OpeningDate").Index).Value = CDate(ws.Range("AM_OpeningDate").Value)
        ' A new account saved closed is stored closed, with its Closed
        ' Date, as an edit stores it
        .Cells(1, tblAcct.ListColumns("IsClosed").Index).Value = _
             modFinance.IsYesOrTrue(ws.Range("AM_IsClosed").Value)
        If modFinance.IsYesOrTrue(ws.Range("AM_IsClosed").Value) Then
            If IsDate(CStr(modFinance.Nz(ws.Range("AM_ClosedDate").Value, ""))) Then
                .Cells(1, tblAcct.ListColumns("ClosedDate").Index).Value = _
                     CDate(CStr(modFinance.Nz(ws.Range("AM_ClosedDate").Value, "")))
            End If
        End If
        .Cells(1, tblAcct.ListColumns("IncludeInDebtPlan").Index).Value = False
        .Cells(1, tblAcct.ListColumns("Notes").Index).Value = CStr(modFinance.Nz(ws.Range("AM_Notes").Value, ""))
    End With

    Select Case accountType
        Case AT_CREDIT_CARD
            SaveCCDetail ws, newID, True
        Case AT_LOAN
            SaveLoanDetail ws, newID, True
            SaveEscrowFromGrid ws, newID
        Case AT_ASSET
            SaveAssetDetail ws, newID, True
    End Select
End Sub

Private Sub SaveEditedAccount(ws As Worksheet, accountType As String)
    Dim tblAcct As ListObject
    Dim i As Long

    Set tblAcct = modFinance.GetTable(modFinance.TBL_ACCOUNTS)
    If tblAcct Is Nothing Then Exit Sub

    For i = 1 To tblAcct.ListRows.count
        If CStr(modFinance.Nz(tblAcct.ListRows(i).Range.Cells(1, _
            tblAcct.ListColumns("AccountID").Index).Value, "")) = mEditAccountID Then

            ' A renamed account stays the Dashboard's forecast account: that
            ' setting holds the account's name. Its scheduled payments' payee
            ' and the other sheets' account boxes follow it too.
            Dim oldName As String
            oldName = CStr(modFinance.Nz(tblAcct.ListRows(i).Range.Cells(1, _
                tblAcct.ListColumns("AccountName").Index).Value, ""))
            FollowRenameInSettings oldName, Trim(CStr(ws.Range("AM_AccountName").Value))
            FollowRenameElsewhere mEditAccountID, oldName, Trim(CStr(ws.Range("AM_AccountName").Value))
            With tblAcct.ListRows(i).Range
                .Cells(1, tblAcct.ListColumns("AccountName").Index).Value = Trim(ws.Range("AM_AccountName").Value)
                .Cells(1, tblAcct.ListColumns("AccountNumber").Index).Value = Trim(CStr(modFinance.Nz(ws.Range("AM_AccountNumber").Value, "")))
                .Cells(1, tblAcct.ListColumns("Institution").Index).Value = Trim(CStr(modFinance.Nz(ws.Range("AM_Institution").Value, "")))
                ' Loan OpeningBalance is set by Loan Wizard, not by AM_Save
                If Trim(CStr(modFinance.Nz(ws.Range("AM_AccountType").Value, ""))) <> AT_LOAN Then
                    .Cells(1, tblAcct.ListColumns("OpeningBalance").Index).Value = modFinance.AsMoney(ws.Range("AM_OpeningBalance").Value)
                End If
                .Cells(1, tblAcct.ListColumns("OpeningDate").Index).Value = CDate(ws.Range("AM_OpeningDate").Value)
                .Cells(1, tblAcct.ListColumns("IsClosed").Index).Value = _
                     modFinance.IsYesOrTrue(ws.Range("AM_IsClosed").Value)

                Dim closedVal As String
                closedVal = CStr(modFinance.Nz(ws.Range("AM_ClosedDate").Value, ""))
                If IsDate(closedVal) Then
                    .Cells(1, tblAcct.ListColumns("ClosedDate").Index).Value = CDate(closedVal)
                Else
                    .Cells(1, tblAcct.ListColumns("ClosedDate").Index).Value = ""
                End If

                .Cells(1, tblAcct.ListColumns("Notes").Index).Value = CStr(modFinance.Nz(ws.Range("AM_Notes").Value, ""))
            End With

            Exit For
        End If
    Next i

    Select Case accountType
        Case AT_CREDIT_CARD
            SaveCCDetail ws, mEditAccountID, False
        Case AT_LOAN
            SaveLoanDetail ws, mEditAccountID, False
            SaveEscrowFromGrid ws, mEditAccountID
        Case AT_ASSET
            SaveAssetDetail ws, mEditAccountID, False
    End Select
End Sub

' ------------------------------------------------------------
' FollowRenameElsewhere - a renamed account's old name, where it was copied
' as text, takes the new one: the payee name (and a waiting one-time
' change's payee) of the scheduled transactions that pay the account off
' or pay into it, where that name is exactly the old one (a payee typed on
' purpose stays); and the account boxes on the other sheets that hold the
' old name. Posted transactions keep the payee they were posted with.
' ------------------------------------------------------------
Private Sub FollowRenameElsewhere(ByVal accountID As String, ByVal oldName As String, _
                                  ByVal newName As String)
    Dim tbl As ListObject
    Dim r As Long, k As Long
    Dim cLinked As Long, cDest As Long, cPayee As Long, cOncePayee As Long
    Dim linked As Boolean
    Dim boxNames As Variant
    Dim rng As Range

    If Len(accountID) = 0 Or Len(oldName) = 0 Or Len(newName) = 0 Then Exit Sub
    If StrComp(oldName, newName, vbBinaryCompare) = 0 Then Exit Sub

    ' Scheduled transactions linked to the account
    Set tbl = modFinance.GetTable(modFinance.TBL_SCHEDULED)
    If tbl Is Nothing Then
        Debug.Print "FollowRenameElsewhere: the scheduled transactions table was not found; payees left."
    Else
        cLinked = modFinance.TableColumnNumber(tbl, "LinkedDebtAccountID")
        cDest = modFinance.TableColumnNumber(tbl, "DestinationAccountID")
        cPayee = modFinance.TableColumnNumber(tbl, "PayeeName")
        cOncePayee = modFinance.TableColumnNumber(tbl, "NextOncePayee")
        For r = 1 To tbl.ListRows.count
            linked = False
            If cLinked > 0 Then
                linked = (modFinance.CellKey(tbl.ListRows(r).Range.Cells(1, cLinked).Value) = accountID)
            End If
            If Not linked And cDest > 0 Then
                linked = (modFinance.CellKey(tbl.ListRows(r).Range.Cells(1, cDest).Value) = accountID)
            End If
            If linked Then
                If cPayee > 0 Then
                    If StrComp(Trim(CStr(modFinance.Nz(tbl.ListRows(r).Range.Cells(1, cPayee).Value, ""))), _
                               oldName, vbBinaryCompare) = 0 Then
                        tbl.ListRows(r).Range.Cells(1, cPayee).Value = newName
                    End If
                End If
                If cOncePayee > 0 Then
                    If StrComp(Trim(CStr(modFinance.Nz(tbl.ListRows(r).Range.Cells(1, cOncePayee).Value, ""))), _
                               oldName, vbBinaryCompare) = 0 Then
                        tbl.ListRows(r).Range.Cells(1, cOncePayee).Value = newName
                    End If
                End If
            End If
        Next r
    End If

    ' The account boxes on the other sheets (the Dashboard's forecast
    ' account is FollowRenameInSettings')
    boxNames = Array("AcctRegAccount", "EntryDestAccount", "AR_CCAccount", "AR_LoanAccount", _
                     "TS_Account", "TS_DestAccount", "TS_CCAccount", "TS_LoanAccount", "TS_HELOCAccount", _
                     "ReconcilAccount", "Import_Account", "IPE_DestAccount", "IPE_CCAccount", _
                     "IPE_LoanAccount", "TR_Account", "AT_LoanAccount")
    For k = LBound(boxNames) To UBound(boxNames)
        Set rng = modFinance.NamedRangeOrNothing(CStr(boxNames(k)))
        If rng Is Nothing Then
            Debug.Print "FollowRenameElsewhere: " & boxNames(k) & " is missing; skipped."
        ElseIf StrComp(Trim(modFinance.CellKey(rng.Cells(1, 1).Value)), oldName, vbTextCompare) = 0 Then
            rng.Cells(1, 1).Value = newName
        End If
    Next k
End Sub

' ------------------------------------------------------------
' FollowRenameInSettings - the Dashboard's forecast account
' (Config_TargetAccount) holds an account's name; when that account is
' renamed, the setting takes the new name, so the forecast keeps following
' it.
' ------------------------------------------------------------
Private Sub FollowRenameInSettings(ByVal oldName As String, ByVal newName As String)
    Dim rng As Range
    If Len(oldName) = 0 Or Len(newName) = 0 Then Exit Sub
    If StrComp(oldName, newName, vbBinaryCompare) = 0 Then Exit Sub
    Set rng = modFinance.NamedRangeOrNothing("Config_TargetAccount")
    If rng Is Nothing Then
        Debug.Print "FollowRenameInSettings: Config_TargetAccount is missing; nothing changed."
        Exit Sub
    End If
    If StrComp(Trim(modFinance.CellKey(rng.Cells(1, 1).Value)), oldName, vbTextCompare) = 0 Then
        rng.Cells(1, 1).Value = newName
        Debug.Print "FollowRenameInSettings: the forecast account follows " & oldName & " -> " & newName & "."
    End If
End Sub

' ============================================================
' PRIVATE: CREDIT CARD DETAIL
' ============================================================

Private Sub SaveCCDetail(ws As Worksheet, accountID As String, isNew As Boolean)
    Dim tbl As ListObject
    Dim targetRow As ListRow
    Dim i As Long

    Set tbl = modFinance.GetTable(modFinance.TBL_CC)
    If tbl Is Nothing Then Exit Sub

    If isNew Then
        Set targetRow = tbl.ListRows.Add
    Else
        For i = 1 To tbl.ListRows.count
            If CStr(modFinance.Nz(tbl.ListRows(i).Range.Cells(1, _
                tbl.ListColumns("AccountID").Index).Value, "")) = accountID Then
                Set targetRow = tbl.ListRows(i)
                Exit For
            End If
        Next i
        If targetRow Is Nothing Then Set targetRow = tbl.ListRows.Add
    End If

    With targetRow.Range
        .Cells(1, tbl.ListColumns("AccountID").Index).Value = accountID
        .Cells(1, tbl.ListColumns("CreditLimit").Index).Value = modFinance.AsMoney(CDbl(modFinance.Nz(ws.Range("AM_CC_CreditLimit").Value, 0)))
        .Cells(1, tbl.ListColumns("InterestRate").Index).Value = CDbl(modFinance.Nz(ws.Range("AM_CC_InterestRate").Value, 0))
        ' The intro rate is stored as a number, like the card's rate; a
        ' blank one stays blank
        If Trim(CStr(modFinance.Nz(ws.Range("AM_CC_IntroRate").Value, ""))) = "" Then
            .Cells(1, tbl.ListColumns("IntroRate").Index).Value = ""
        Else
            .Cells(1, tbl.ListColumns("IntroRate").Index).Value = CDbl(ws.Range("AM_CC_IntroRate").Value)
        End If

        Dim introExpVal As String
        introExpVal = CStr(modFinance.Nz(ws.Range("AM_CC_IntroExpDate").Value, ""))
        If IsDate(introExpVal) Then
            .Cells(1, tbl.ListColumns("IntroExpirationDate").Index).Value = CDate(introExpVal)
        Else
            .Cells(1, tbl.ListColumns("IntroExpirationDate").Index).Value = ""
        End If

        ' Write "" (not 0) when input is empty so the EffectiveMin* fallback
        ' formulas IF(ISBLANK(...), Config_FixedMinimum, ...) resolve to the
        ' Settings defaults.  Writing 0 makes ISBLANK return FALSE and removes
        ' the card from the debt plan.  Pattern matches the date-field
        ' handling above (IntroExpirationDate, NextDueDate, etc.).
        Dim minFixedVal As Variant: minFixedVal = ws.Range("AM_CC_MinFixed").Value
        If IsEmpty(minFixedVal) Or modFinance.Nz(minFixedVal, "") = "" Then
            .Cells(1, tbl.ListColumns("MinPaymentFixed").Index).Value = ""
        Else
            .Cells(1, tbl.ListColumns("MinPaymentFixed").Index).Value = modFinance.AsMoney(CDbl(minFixedVal))
        End If

        Dim minPercentVal As Variant: minPercentVal = ws.Range("AM_CC_MinPercent").Value
        If IsEmpty(minPercentVal) Or modFinance.Nz(minPercentVal, "") = "" Then
            .Cells(1, tbl.ListColumns("MinPaymentPercent").Index).Value = ""
        Else
            .Cells(1, tbl.ListColumns("MinPaymentPercent").Index).Value = CDbl(minPercentVal)
        End If

        Dim nextDueVal As String
        nextDueVal = CStr(modFinance.Nz(ws.Range("AM_CC_NextDueDate").Value, ""))
        If IsDate(nextDueVal) Then
            .Cells(1, tbl.ListColumns("NextDueDate").Index).Value = CDate(nextDueVal)
        Else
            .Cells(1, tbl.ListColumns("NextDueDate").Index).Value = ""
        End If

        Dim stmtCloseVal As String
        stmtCloseVal = CStr(modFinance.Nz(ws.Range("AM_CC_NextStmtCloseDate").Value, ""))
        If IsDate(stmtCloseVal) Then
            .Cells(1, tbl.ListColumns("NextStatementCloseDate").Index).Value = CDate(stmtCloseVal)
        Else
            .Cells(1, tbl.ListColumns("NextStatementCloseDate").Index).Value = ""
        End If

        .Cells(1, tbl.ListColumns("AnnualFee").Index).Value = modFinance.AsMoney(CDbl(modFinance.Nz(ws.Range("AM_CC_AnnualFee").Value, 0)))
        Dim ccExpVal As String
        ccExpVal = CStr(modFinance.Nz(ws.Range("AM_CC_ExpirationDate").Value, ""))
        If IsDate(ccExpVal) Then
            .Cells(1, tbl.ListColumns("ExpirationDate").Index).Value = CDate(ccExpVal)
        Else
            .Cells(1, tbl.ListColumns("ExpirationDate").Index).Value = ""
        End If

        .Cells(1, tbl.ListColumns("PayFromAccountID").Index).Value = ResolvePayFromAccountID(ws.Range("AM_CC_PayFrom").Value)
    End With
End Sub

Private Sub LoadCCFields(ws As Worksheet, accountID As String)
    Dim tbl As ListObject
    Dim i As Long

    Set tbl = modFinance.GetTable(modFinance.TBL_CC)
    If tbl Is Nothing Then Exit Sub

    For i = 1 To tbl.ListRows.count
        If CStr(modFinance.Nz(tbl.ListRows(i).Range.Cells(1, _
            tbl.ListColumns("AccountID").Index).Value, "")) = accountID Then

            With tbl.ListRows(i).Range
                ws.Range("AM_CC_CreditLimit").Value = modFinance.Nz(.Cells(1, tbl.ListColumns("CreditLimit").Index).Value, "")
                ws.Range("AM_CC_InterestRate").Value = modFinance.Nz(.Cells(1, tbl.ListColumns("InterestRate").Index).Value, "")
                ws.Range("AM_CC_IntroRate").Value = modFinance.Nz(.Cells(1, tbl.ListColumns("IntroRate").Index).Value, "")
                ws.Range("AM_CC_IntroExpDate").Value = modFinance.Nz(.Cells(1, tbl.ListColumns("IntroExpirationDate").Index).Value, "")
                ws.Range("AM_CC_MinFixed").Value = modFinance.Nz(.Cells(1, tbl.ListColumns("MinPaymentFixed").Index).Value, "")
                ws.Range("AM_CC_MinPercent").Value = modFinance.Nz(.Cells(1, tbl.ListColumns("MinPaymentPercent").Index).Value, "")
                ws.Range("AM_CC_NextDueDate").Value = modFinance.Nz(.Cells(1, tbl.ListColumns("NextDueDate").Index).Value, "")
                ws.Range("AM_CC_NextStmtCloseDate").Value = modFinance.Nz(.Cells(1, tbl.ListColumns("NextStatementCloseDate").Index).Value, "")

                ' Override NextDueDate with dynamic value from scheduled CC payment
                   Dim dynDue As Variant
                   dynDue = GetScheduledNextDueDate(mEditAccountID)
                   If IsDate(dynDue) Then
                       ws.Range("AM_CC_NextDueDate").Value = CDate(dynDue)
                   End If

                ' No saved Next Statement Close Date: the last reconciled
                ' statement date + 1 month fills it; a saved date is shown
                ' as saved
                Dim lastStmt As Variant
                If Not IsDate(ws.Range("AM_CC_NextStmtCloseDate").Value) Then
                    lastStmt = GetLastStatementDate(mEditAccountID)
                    If IsDate(lastStmt) Then
                        ws.Range("AM_CC_NextStmtCloseDate").Value = DateAdd("m", 1, CDate(lastStmt))
                    End If
                End If

                ws.Range("AM_CC_AnnualFee").Value = modFinance.Nz(.Cells(1, tbl.ListColumns("AnnualFee").Index).Value, "")
                ws.Range("AM_CC_ExpirationDate").Value = modFinance.Nz(.Cells(1, tbl.ListColumns("ExpirationDate").Index).Value, "")

                Dim payFromID As String
                payFromID = CStr(modFinance.Nz(.Cells(1, tbl.ListColumns("PayFromAccountID").Index).Value, ""))
                ws.Range("AM_CC_PayFrom").Value = modFinance.GetAccountName(payFromID)
            End With
            Exit For
        End If
    Next i
End Sub

Private Sub ClearCCFields(ws As Worksheet)
    On Error Resume Next
    ws.Range("AM_CC_CreditLimit").Value = ""
    ws.Range("AM_CC_InterestRate").Value = ""
    ws.Range("AM_CC_IntroRate").Value = ""
    ws.Range("AM_CC_IntroExpDate").Value = ""
    ws.Range("AM_CC_MinFixed").Value = ""
    ws.Range("AM_CC_MinPercent").Value = ""
    ws.Range("AM_CC_NextDueDate").Value = ""
    ws.Range("AM_CC_NextStmtCloseDate").Value = ""
    ws.Range("AM_CC_AnnualFee").Value = ""
    ws.Range("AM_CC_ExpirationDate").Value = ""
    ws.Range("AM_CC_PayFrom").Value = ""
    On Error GoTo 0
End Sub

Private Sub SetCCFieldStates(ws As Worksheet, enabled As Boolean)
    On Error Resume Next
    SetFieldEnabled ws, ws.Range("AM_CC_CreditLimit"), enabled
    SetFieldEnabled ws, ws.Range("AM_CC_InterestRate"), enabled
    SetFieldEnabled ws, ws.Range("AM_CC_IntroRate"), enabled
    SetFieldEnabled ws, ws.Range("AM_CC_IntroExpDate"), enabled
    SetFieldEnabled ws, ws.Range("AM_CC_MinFixed"), enabled
    SetFieldEnabled ws, ws.Range("AM_CC_MinPercent"), enabled
    SetFieldEnabled ws, ws.Range("AM_CC_NextDueDate"), enabled
    SetFieldEnabled ws, ws.Range("AM_CC_NextStmtCloseDate"), enabled
    SetFieldEnabled ws, ws.Range("AM_CC_AnnualFee"), enabled
    SetFieldEnabled ws, ws.Range("AM_CC_ExpirationDate"), enabled
    SetFieldEnabled ws, ws.Range("AM_CC_PayFrom"), enabled
    SetFieldEnabled ws, ws.Range("AM_CreateCCPayment"), enabled

    On Error GoTo 0
End Sub

' ============================================================
' PRIVATE: LOAN DETAIL
' ============================================================

Private Sub SaveLoanDetail(ws As Worksheet, accountID As String, isNew As Boolean)
    Dim tbl As ListObject
    Dim targetRow As ListRow
    Dim i As Long

    Set tbl = modFinance.GetTable(modFinance.TBL_LOAN)
    If tbl Is Nothing Then Exit Sub

    If isNew Then
        Set targetRow = tbl.ListRows.Add
    Else
        For i = 1 To tbl.ListRows.count
            If CStr(modFinance.Nz(tbl.ListRows(i).Range.Cells(1, _
                tbl.ListColumns("AccountID").Index).Value, "")) = accountID Then
                Set targetRow = tbl.ListRows(i)
                Exit For
            End If
        Next i
        If targetRow Is Nothing Then Set targetRow = tbl.ListRows.Add
    End If

    ' The Loan Wizard owns these five figures once it has built a
    ' schedule from them (their cells are read-only on this sheet then).
    ' Writing them here anyway would let a stale on-screen value overwrite
    ' the wizard's, so the save skips them and leaves the loan record as
    ' the wizard left it.
    Dim wizardOwns As Boolean
    wizardOwns = LoanHasSchedule(accountID)

    With targetRow.Range
        .Cells(1, tbl.ListColumns("AccountID").Index).Value = accountID
        If Not wizardOwns Then
            .Cells(1, tbl.ListColumns("OriginalAmount").Index).Value = modFinance.AsMoney(CDbl(modFinance.Nz(ws.Range("AM_LN_OrigAmount").Value, 0)))
            .Cells(1, tbl.ListColumns("InterestRate").Index).Value = CDbl(modFinance.Nz(ws.Range("AM_LN_InterestRate").Value, 0))
            .Cells(1, tbl.ListColumns("TermMonths").Index).Value = CLng(modFinance.Nz(ws.Range("AM_LN_TermMonths").Value, 0))
            .Cells(1, tbl.ListColumns("MonthlyPayment").Index).Value = modFinance.AsMoney(CDbl(modFinance.Nz(ws.Range("AM_LN_MonthlyPayment").Value, 0)))
        End If

        Dim firstPayVal As String
        firstPayVal = CStr(modFinance.Nz(ws.Range("AM_LN_FirstPaymentDate").Value, ""))
        If IsDate(firstPayVal) And Not wizardOwns Then
            .Cells(1, tbl.ListColumns("FirstPaymentDate").Index).Value = CDate(firstPayVal)
        End If

        Dim nextDueVal As String
        nextDueVal = CStr(modFinance.Nz(ws.Range("AM_LN_NextDueDate").Value, ""))
        If IsDate(nextDueVal) Then
            .Cells(1, tbl.ListColumns("NextDueDate").Index).Value = CDate(nextDueVal)
        Else
            .Cells(1, tbl.ListColumns("NextDueDate").Index).Value = ""
        End If

        If Not wizardOwns Then
            .Cells(1, tbl.ListColumns("LoanType").Index).Value = CStr(modFinance.Nz(ws.Range("AM_LN_LoanType").Value, ""))
        End If

        ' Pay Loan Bill From is not a term of the loan and stays editable.
        ' The scheduled payment series carries the payer, so it is
        ' repointed too - otherwise the payment keeps coming out of the
        ' old account with nothing saying so.
        Dim newPayFromID As String
        newPayFromID = ResolvePayFromAccountID(ws.Range("AM_LN_PayFrom").Value)
        .Cells(1, tbl.ListColumns("PayFromAccountID").Index).Value = newPayFromID
        RepointLoanSchedulePayer accountID, newPayFromID
        ' HELOC has no fixed rate type -- store blank, not the "Fixed" default
        If UCase(Trim(CStr(modFinance.Nz(ws.Range("AM_LN_LoanType").Value, "")))) = "HELOC" Then
            .Cells(1, tbl.ListColumns("InterestType").Index).Value = ""
        Else
            .Cells(1, tbl.ListColumns("InterestType").Index).Value = _
                CStr(modFinance.Nz(ws.Range("AM_LN_InterestType").Value, "Fixed"))
        End If
    End With
End Sub

Private Sub LoadLoanFields(ws As Worksheet, accountID As String)
    Dim tbl As ListObject
    Dim i As Long

    Set tbl = modFinance.GetTable(modFinance.TBL_LOAN)
    If tbl Is Nothing Then Exit Sub

    For i = 1 To tbl.ListRows.count
        If CStr(modFinance.Nz(tbl.ListRows(i).Range.Cells(1, _
            tbl.ListColumns("AccountID").Index).Value, "")) = accountID Then

            With tbl.ListRows(i).Range
                ws.Range("AM_LN_OrigAmount").Value = modFinance.Nz(.Cells(1, tbl.ListColumns("OriginalAmount").Index).Value, "")
                ws.Range("AM_LN_InterestRate").Value = modFinance.Nz(.Cells(1, tbl.ListColumns("InterestRate").Index).Value, "")
                ws.Range("AM_LN_TermMonths").Value = modFinance.Nz(.Cells(1, tbl.ListColumns("TermMonths").Index).Value, "")
                ws.Range("AM_LN_MonthlyPayment").Value = modFinance.Nz(.Cells(1, tbl.ListColumns("MonthlyPayment").Index).Value, "")
                ws.Range("AM_LN_FirstPaymentDate").Value = modFinance.Nz(.Cells(1, tbl.ListColumns("FirstPaymentDate").Index).Value, "")
                ws.Range("AM_LN_LoanType").Value = modFinance.Nz(.Cells(1, tbl.ListColumns("LoanType").Index).Value, "")
                ws.Range("AM_LN_InterestType").Value = modFinance.Nz(.Cells(1, tbl.ListColumns("InterestType").Index).Value, "")
                ws.Range("AM_LN_Frequency").Value = modFinance.Nz(.Cells(1, tbl.ListColumns("Frequency").Index).Value, "")

                Dim payFromID As String
                payFromID = CStr(modFinance.Nz(.Cells(1, tbl.ListColumns("PayFromAccountID").Index).Value, ""))
                ws.Range("AM_LN_PayFrom").Value = modFinance.GetAccountName(payFromID)

                ' HELOC-specific terms (blank for non-HELOC loans; their band is
                ' hidden for those anyway)
                ws.Range("AM_LN_CreditLimit").Value = modFinance.Nz(.Cells(1, tbl.ListColumns("CreditLimit").Index).Value, "")
                ws.Range("AM_LN_DrawPeriodEnd").Value = modFinance.Nz(.Cells(1, tbl.ListColumns("DrawPeriodEndDate").Index).Value, "")
                ws.Range("AM_LN_RepaymentTerm").Value = modFinance.Nz(.Cells(1, tbl.ListColumns("RepaymentTermMonths").Index).Value, "")
            End With
            Exit For
        End If
    Next i

    ' NextDueDate from live tbl_ScheduledTrans (not stale tbl_AcctLoan)
    ws.Range("AM_LN_NextDueDate").Value = GetLiveNextDueDate(accountID)
End Sub

Private Function GetLiveNextDueDate(ByVal accountID As String) As Variant
    Dim tbl As ListObject
    Dim i As Long

    GetLiveNextDueDate = Empty

    Set tbl = modFinance.GetTable(modFinance.TBL_SCHEDULED)
    If tbl Is Nothing Then Exit Function

    Dim cLinkedDebt As Long, cDebtType As Long, cNextDue As Long
    Dim cOnceActive As Long, cOnceDue As Long, cIsActive As Long
    cLinkedDebt = tbl.ListColumns("LinkedDebtAccountID").Index
    cDebtType = tbl.ListColumns("DebtPaymentType").Index
    cNextDue = tbl.ListColumns("NextDueDate").Index
    cOnceActive = tbl.ListColumns("NextOnceActive").Index
    cOnceDue = tbl.ListColumns("NextOnceDueDate").Index
    cIsActive = tbl.ListColumns("IsActive").Index

    For i = 1 To tbl.ListRows.count
        With tbl.ListRows(i).Range
            If modFinance.Nz(.Cells(1, cLinkedDebt).Value, "") = accountID And _
               (modFinance.Nz(.Cells(1, cDebtType).Value, "") = "Amortization Schedule" Or _
                modFinance.Nz(.Cells(1, cDebtType).Value, "") = "HELOC") And _
               modFinance.IsYesOrTrue(.Cells(1, cIsActive).Value) Then

                If modFinance.IsYesOrTrue(.Cells(1, cOnceActive).Value) Then
                    Dim onceDue As Variant
                    onceDue = .Cells(1, cOnceDue).Value
                    If IsDate(onceDue) And Not IsEmpty(onceDue) Then
                        GetLiveNextDueDate = CDate(onceDue)
                        Exit Function
                    End If
                End If

                Dim nextDue As Variant
                nextDue = .Cells(1, cNextDue).Value
                If IsDate(nextDue) And Not IsEmpty(nextDue) Then
                    GetLiveNextDueDate = CDate(nextDue)
                End If
                Exit Function
            End If
        End With
    Next i
End Function

Private Sub ClearLoanFields(ws As Worksheet)
    On Error Resume Next
    ws.Range("AM_LN_OrigAmount").Value = ""
    ws.Range("AM_LN_InterestRate").Value = ""
    ws.Range("AM_LN_TermMonths").Value = ""
    ws.Range("AM_LN_MonthlyPayment").Value = ""
    ws.Range("AM_LN_FirstPaymentDate").Value = ""
    ws.Range("AM_LN_NextDueDate").Value = ""
    ws.Range("AM_LN_LoanType").Value = ""
    ws.Range("AM_LN_PayFrom").Value = ""
    ws.Range("AM_LN_InterestType").Value = ""
    ws.Range("AM_LN_Frequency").Value = ""
    ws.Range("AM_LN_CreditLimit").Value = ""
    ws.Range("AM_LN_DrawPeriodEnd").Value = ""
    ws.Range("AM_LN_RepaymentTerm").Value = ""
    On Error GoTo 0
End Sub

Private Function LoanHasSchedule(ByVal accountID As String) As Boolean
    ' True once the Loan Wizard has built an amortization for this loan.
    ' From that moment the wizard owns the loan's figures: the schedule,
    ' the scheduled payment and the projections were all built from them,
    ' and editing them here would leave those three disagreeing with the
    ' loan record in silence.
    ' HasAmortizationSchedule guards its own table fetch and returns False
    ' when the table is missing, so there is nothing here to trap - and a
    ' trap would be wrong: Err can still hold a number from something that
    ' ran earlier, which would report a real schedule as absent and leave
    ' the loan's figures editable on this sheet.
    LoanHasSchedule = False
    If Trim(accountID) = "" Then Exit Function
    LoanHasSchedule = modAmortization.HasAmortizationSchedule(accountID)
End Function

Private Sub RepointLoanSchedulePayer(ByVal loanAccountID As String, ByVal payFromID As String)
    ' Points this loan's scheduled payment series at a new paying account.
    ' Pay Loan Bill From stays editable here because changing who pays a
    ' bill is not a change to the loan's terms and must not require a trip
    ' through the Loan Wizard. The series carries the payer, so the loan
    ' record alone is not enough: without this the payment would keep
    ' coming out of the old account. A HELOC's payment series is repointed
    ' the same way.
    If Trim(loanAccountID) = "" Or Trim(payFromID) = "" Then Exit Sub

    Dim tbl As ListObject
    On Error Resume Next
    Set tbl = modFinance.GetTable(modFinance.TBL_SCHEDULED)
    On Error GoTo 0
    If tbl Is Nothing Then
        Debug.Print "RepointLoanSchedulePayer: scheduled table not found; payer not changed on the series."
        Exit Sub
    End If

    Dim cAcct As Long, cLinked As Long, cSource As Long, cActive As Long
    cAcct = tbl.ListColumns("AccountID").Index
    cLinked = tbl.ListColumns("LinkedDebtAccountID").Index
    cSource = tbl.ListColumns("SourceType").Index
    cActive = tbl.ListColumns("IsActive").Index

    Dim i As Long, changed As Long
    Dim srcType As String
    For i = 1 To tbl.ListRows.count
        With tbl.ListRows(i).Range
            srcType = CStr(modFinance.Nz(.Cells(1, cSource).Value, ""))
            If modFinance.Nz(.Cells(1, cLinked).Value, "") = loanAccountID And _
               (srcType = "Amortization Schedule" Or srcType = "HELOC") And _
               modFinance.IsYesOrTrue(.Cells(1, cActive).Value) Then
                If modFinance.Nz(.Cells(1, cAcct).Value, "") <> payFromID Then
                    .Cells(1, cAcct).Value = payFromID
                    changed = changed + 1
                End If
            End If
        End With
    Next i

    If changed = 0 Then
        Debug.Print "RepointLoanSchedulePayer: no active loan series found for " & loanAccountID & "; nothing repointed."
    End If
End Sub

Private Sub SetLoanFieldStates(ws As Worksheet, enabled As Boolean)
    ' Once the Loan Wizard has built an amortization, the figures it was
    ' built from become read-only here. They are still editable, in the
    ' Loan Wizard, where changing one re-amortizes the schedule and
    ' rewrites the scheduled payment. Editing them on this sheet changed
    ' the loan record only, leaving the schedule, the series and the
    ' projections disagreeing with it and nothing saying so.
    ' A HELOC is the exception for the rate: it bypasses the wizard, and a
    ' rate change here is recorded (draw period) or recalculates the
    ' remaining payments (repayment period). Its three term cells are
    ' fixed once it is in repayment.
    ' The Tracking Start Date of a loan with a schedule is fixed too: the
    ' Loan Wizard built the schedule and the starting balance from it. It
    ' stays open for a HELOC, whose schedule does not depend on it, and
    ' while it holds no date, so a missing one can still be entered. The
    ' common fields set it first; every loaded loan comes through here.
    Dim wizardOwns As Boolean
    wizardOwns = LoanHasSchedule(mEditAccountID)

    Dim isHeloc As Boolean, helocPhase As String
    isHeloc = (UCase(Trim(CStr(modFinance.Nz(ws.Range("AM_LN_LoanType").Value, "")))) = "HELOC")
    helocPhase = AM_GetHELOCPhase(mEditAccountID)

    ' A new loan that is not a HELOC takes its terms and escrow lines in
    ' the Loan Wizard after Save: they are closed (and hidden) here.
    Dim termsHidden As Boolean
    termsHidden = NewLoanTermsHidden(ws)

    On Error Resume Next
    SetFieldEnabled ws, ws.Range("AM_LN_OrigAmount"), (enabled And Not wizardOwns And Not termsHidden)
    SetFieldEnabled ws, ws.Range("AM_LN_InterestRate"), (enabled And (Not wizardOwns Or isHeloc) And Not termsHidden)
    SetFieldEnabled ws, ws.Range("AM_LN_TermMonths"), (enabled And Not wizardOwns And Not termsHidden)
    SetFieldEnabled ws, ws.Range("AM_LN_MonthlyPayment"), (enabled And Not wizardOwns And Not termsHidden)
    SetFieldEnabled ws, ws.Range("AM_LN_FirstPaymentDate"), (enabled And Not wizardOwns And Not termsHidden)
    ' Loan Type picks the whole shape of the account, and a HELOC bypasses
    ' the Loan Wizard entirely, so it is fixed once a schedule exists, and
    ' once a saved HELOC has a phase (its interest-only schedule would be
    ' left behind). A new or not-yet-amortized loan still sets it freely.
    SetFieldEnabled ws, ws.Range("AM_LN_LoanType"), (enabled And Not wizardOwns And helocPhase = "")
    SetFieldEnabled ws, ws.Range("AM_OpeningDate"), _
        (enabled And Not (wizardOwns And Not isHeloc And IsDate(ws.Range("AM_OpeningDate").Value)))
    ' Next Due Date is display-only: it mirrors the loan's schedule
    SetFieldEnabled ws, ws.Range("AM_LN_NextDueDate"), False
    ' Pay Loan Bill From stays editable: it is not a term of the loan, and
    ' a change here is carried to the scheduled payment series by
    ' RepointLoanSchedulePayer at save time. Interest Type stays editable
    ' too: it drives the adjustable-rate reminder, not the schedule.
    SetFieldEnabled ws, ws.Range("AM_LN_PayFrom"), enabled
    SetFieldEnabled ws, ws.Range("AM_LN_InterestType"), (enabled And Not termsHidden)
    ' AM_LN_Frequency is always read-only (set by Loan Wizard)
    SetFieldEnabled ws, ws.Range("AM_LN_Frequency"), False
    SetFieldEnabled ws, ws.Range("AM_SetupLoanPayment"), enabled
    ' The HELOC terms: open until the repayment period begins.
    SetFieldEnabled ws, ws.Range("AM_LN_CreditLimit"), (enabled And helocPhase <> "Repayment")
    SetFieldEnabled ws, ws.Range("AM_LN_DrawPeriodEnd"), (enabled And helocPhase <> "Repayment")
    SetFieldEnabled ws, ws.Range("AM_LN_RepaymentTerm"), (enabled And helocPhase <> "Repayment")

    ' The escrow lines belong to the payment the wizard built, so they are
    ' edited there once a schedule exists. The section header says so.
    Dim escrowAnchor As Range, r As Long
    Set escrowAnchor = ws.Range("AM_EscrowGridAnchor")
    If Not escrowAnchor Is Nothing Then
        For r = 0 To 6 Step 2
            SetFieldEnabled ws, ws.Cells(escrowAnchor.row + r, escrowAnchor.Column), _
                (enabled And Not wizardOwns And Not termsHidden)
            SetFieldEnabled ws, ws.Cells(escrowAnchor.row + r, escrowAnchor.Column + 4), _
                (enabled And Not wizardOwns And Not termsHidden)
            SetFieldEnabled ws, ws.Cells(escrowAnchor.row + r, escrowAnchor.Column + 8), _
                (enabled And Not wizardOwns And Not termsHidden)
        Next r
    End If
    On Error GoTo 0
End Sub

' ============================================================
' Returns the AccountID currently selected in the AM grid/form.
' Reads AM_SelectedAccountID if it exists; falls back to the
' hidden helper column of the highlighted grid row.
' ============================================================
Private Function AM_GetSelectedAccountID(ws As Worksheet) As String
    AM_GetSelectedAccountID = ""
    On Error Resume Next
    Dim v As Variant
    v = ws.Range("AM_SelectedAccountID").Value
    If Err.Number = 0 And CStr(v) <> "" Then
        AM_GetSelectedAccountID = CStr(v)
        Exit Function
    End If
    Err.Clear
    ' Fallback: check module-level mEditAccountID via a Public wrapper if available
    ' (modAccountMgmt exposes AM_GetEditAccountID for cross-sub access), read
    ' back from the form first when the macros were reset
    RecoverFormState ws
    AM_GetSelectedAccountID = AM_GetEditAccountID()
    On Error GoTo 0
End Function

' ============================================================
' PRIVATE: ASSET DETAIL
' ============================================================

Private Sub SaveAssetDetail(ws As Worksheet, accountID As String, isNew As Boolean)
    Dim tbl As ListObject
    Dim targetRow As ListRow
    Dim i As Long

    Set tbl = modFinance.GetTable(modFinance.TBL_ASSET)
    If tbl Is Nothing Then Exit Sub

    If isNew Then
        Set targetRow = tbl.ListRows.Add
    Else
        For i = 1 To tbl.ListRows.count
            If CStr(modFinance.Nz(tbl.ListRows(i).Range.Cells(1, _
                tbl.ListColumns("AccountID").Index).Value, "")) = accountID Then
                Set targetRow = tbl.ListRows(i)
                Exit For
            End If
        Next i
        If targetRow Is Nothing Then Set targetRow = tbl.ListRows.Add
    End If

    With targetRow.Range
        .Cells(1, tbl.ListColumns("AccountID").Index).Value = accountID
        .Cells(1, tbl.ListColumns("PurchasePrice").Index).Value = modFinance.AsMoney(CDbl(modFinance.Nz(ws.Range("AM_AS_PurchasePrice").Value, 0)))

        Dim purchDateVal As String
        purchDateVal = CStr(modFinance.Nz(ws.Range("AM_AS_PurchaseDate").Value, ""))
        If IsDate(purchDateVal) Then
            .Cells(1, tbl.ListColumns("PurchaseDate").Index).Value = CDate(purchDateVal)
        End If

        .Cells(1, tbl.ListColumns("AssetType").Index).Value = CStr(modFinance.Nz(ws.Range("AM_AS_AssetType").Value, ""))
        .Cells(1, tbl.ListColumns("AssociatedLoanID").Index).Value = ResolveLoanAccountID(ws.Range("AM_AS_AssociatedLoan").Value)
        ' A HELOC link applies only to real estate; never persist it for other
        ' asset types (the field is hidden for them, so its cell may still hold a
        ' stale pick after an AssetType change).
        If UCase(Trim(CStr(modFinance.Nz(ws.Range("AM_AS_AssetType").Value, "")))) = "REAL ESTATE" Then
            .Cells(1, tbl.ListColumns("AssociatedHELOCID").Index).Value = ResolveLoanAccountID(ws.Range("AM_AS_AssociatedHELOC").Value)
        Else
            .Cells(1, tbl.ListColumns("AssociatedHELOCID").Index).Value = ""
        End If
        .Cells(1, tbl.ListColumns("AssetDescription").Index).Value = CStr(modFinance.Nz(ws.Range("AM_AS_Description").Value, ""))
    End With
End Sub

Private Sub LoadAssetFields(ws As Worksheet, accountID As String)
    Dim tbl As ListObject
    Dim i As Long

    Set tbl = modFinance.GetTable(modFinance.TBL_ASSET)
    If tbl Is Nothing Then Exit Sub

    For i = 1 To tbl.ListRows.count
        If CStr(modFinance.Nz(tbl.ListRows(i).Range.Cells(1, _
            tbl.ListColumns("AccountID").Index).Value, "")) = accountID Then

            With tbl.ListRows(i).Range
                ws.Range("AM_AS_PurchasePrice").Value = modFinance.Nz(.Cells(1, tbl.ListColumns("PurchasePrice").Index).Value, "")
                ws.Range("AM_AS_PurchaseDate").Value = modFinance.Nz(.Cells(1, tbl.ListColumns("PurchaseDate").Index).Value, "")
                ws.Range("AM_AS_AssetType").Value = modFinance.Nz(.Cells(1, tbl.ListColumns("AssetType").Index).Value, "")

                Dim loanID As String
                loanID = CStr(modFinance.Nz(.Cells(1, tbl.ListColumns("AssociatedLoanID").Index).Value, ""))
                ws.Range("AM_AS_AssociatedLoan").Value = modFinance.GetAccountName(loanID)
                loanID = CStr(modFinance.Nz(.Cells(1, tbl.ListColumns("AssociatedHELOCID").Index).Value, ""))
                ws.Range("AM_AS_AssociatedHELOC").Value = modFinance.GetAccountName(loanID)

                ws.Range("AM_AS_Description").Value = modFinance.Nz(.Cells(1, tbl.ListColumns("AssetDescription").Index).Value, "")
            End With
            Exit For
        End If
    Next i
End Sub

Private Sub ClearAssetFields(ws As Worksheet)
    On Error Resume Next
    ws.Range("AM_AS_PurchasePrice").Value = ""
    ws.Range("AM_AS_PurchaseDate").Value = ""
    ws.Range("AM_AS_AssetType").Value = ""
    ws.Range("AM_AS_AssociatedLoan").Value = ""
    ws.Range("AM_AS_AssociatedHELOC").Value = ""
    ws.Range("AM_AS_Description").Value = ""

End Sub

Private Sub SetAssetFieldStates(ws As Worksheet, enabled As Boolean)
    On Error Resume Next
    SetFieldEnabled ws, ws.Range("AM_AS_PurchasePrice"), enabled
    SetFieldEnabled ws, ws.Range("AM_AS_PurchaseDate"), enabled
    SetFieldEnabled ws, ws.Range("AM_AS_AssetType"), enabled
    SetFieldEnabled ws, ws.Range("AM_AS_AssociatedLoan"), enabled
    SetFieldEnabled ws, ws.Range("AM_AS_AssociatedHELOC"), enabled
    SetFieldEnabled ws, ws.Range("AM_AS_Description"), enabled
    On Error GoTo 0
End Sub

' ============================================================
' PRIVATE: ESCROW MINI-GRID
' ============================================================

Private Sub LoadEscrowGrid(ws As Worksheet, accountID As String)
    Dim items As Collection
    Dim item As Object
    Dim escrowAnchor As Range
    Dim r As Long
    Dim idx As Long

    Set escrowAnchor = ws.Range("AM_EscrowGridAnchor")

    ClearEscrowGrid ws

    Set mEscrowIDs = CreateObject("Scripting.Dictionary")

    ' The items the loan pays from now on (one a change of escrow ended in
    ' the Loan Wizard is left out)
    Set items = modEscrow.LatestEscrowItems(accountID)

    idx = 0
    For Each item In items
        If idx >= 4 Then Exit For

        r = escrowAnchor.row + (idx * 2)
        ws.Cells(r, escrowAnchor.Column).Value = item("Description")         ' merged 3 cols
        ws.Cells(r, escrowAnchor.Column + 4).Value = modFinance.GetCategoryName(CStr(item("CategoryID")))  ' merged 3 cols
        ws.Cells(r, escrowAnchor.Column + 8).Value = item("MonthlyAmount")

        mEscrowIDs(idx) = CStr(item("EscrowItemID"))

        idx = idx + 1
    Next item
End Sub

' ------------------------------------------------------------
' RecoverEscrowIDs - the escrow grid's rows map to the stored escrow items
' in the order LoadEscrowGrid wrote them. After a reset of the macros the
' map is gone; it is rebuilt from the stored items in that same order, so a
' save updates the items the rows were loaded from instead of adding copies.
' ------------------------------------------------------------
Private Sub RecoverEscrowIDs(ByVal accountID As String)
    Dim items As Collection
    Dim item As Object
    Dim idx As Long

    Set mEscrowIDs = CreateObject("Scripting.Dictionary")
    Set items = modEscrow.LatestEscrowItems(accountID)
    idx = 0
    For Each item In items
        If idx >= 4 Then Exit For
        mEscrowIDs(idx) = CStr(item("EscrowItemID"))
        idx = idx + 1
    Next item
    Debug.Print "RecoverEscrowIDs: the escrow rows of " & accountID & " were matched again to " & _
                idx & " stored item(s)."
End Sub

Private Sub ClearEscrowGrid(ws As Worksheet)
    Dim escrowAnchor As Range

    On Error Resume Next
    Set escrowAnchor = ws.Range("AM_EscrowGridAnchor")
    On Error GoTo 0
    If escrowAnchor Is Nothing Then Exit Sub

    Dim clearRng As Range
    Set clearRng = ws.Range(ws.Cells(escrowAnchor.row, escrowAnchor.Column), _
                            ws.Cells(escrowAnchor.row + 6, escrowAnchor.Column + 8))
    clearRng.ClearContents

    Set mEscrowIDs = CreateObject("Scripting.Dictionary")
End Sub

Private Sub SaveEscrowFromGrid(ws As Worksheet, accountID As String)
    Dim escrowAnchor As Range
    Dim r As Long
    Dim desc As String
    Dim catName As String
    Dim monthlyAmt As Double
    Dim existingID As String
    Dim catID As String
    Dim processedIDs As Object
    Dim idx As Long

    On Error Resume Next
    Set escrowAnchor = ws.Range("AM_EscrowGridAnchor")
    On Error GoTo 0
    If escrowAnchor Is Nothing Then Exit Sub

    ' Escrow changes the scheduled payment amount, which the Loan Wizard's
    ' Step 2 writes. Once a schedule exists the wizard's escrow grid is the
    ' only place escrow is edited, and the grid here is read-only, so this
    ' save would only ever write back what it loaded.
    If LoanHasSchedule(accountID) Then
        Debug.Print "SaveEscrowFromGrid: " & accountID & " has a schedule; escrow is edited in the Loan Wizard."
        Exit Sub
    End If

    If mEscrowIDs Is Nothing Then RecoverEscrowIDs accountID
    Set processedIDs = CreateObject("Scripting.Dictionary")

    idx = 0
    For r = 0 To 6 Step 2
        desc = Trim(CStr(modFinance.Nz(ws.Cells(escrowAnchor.row + r, escrowAnchor.Column).Value, "")))
        catName = CStr(modFinance.Nz(ws.Cells(escrowAnchor.row + r, escrowAnchor.Column + 4).Value, ""))
        catID = modFinance.GetCategoryIDByName(catName)
        monthlyAmt = CDbl(modFinance.Nz(ws.Cells(escrowAnchor.row + r, escrowAnchor.Column + 8).Value, 0))

        If catID <> "" And monthlyAmt <> 0 Then

            existingID = ""
            If mEscrowIDs.Exists(idx) Then existingID = CStr(mEscrowIDs(idx))

            If existingID <> "" Then
                modEscrow.UpdateEscrowItem existingID, desc, catID, monthlyAmt, monthlyAmt * 12
                processedIDs(existingID) = True
            Else
                Dim newID As String
                newID = modEscrow.AddEscrowItem(accountID, desc, catID, monthlyAmt, monthlyAmt * 12)
                If newID <> "" Then processedIDs(newID) = True
            End If
        End If
        idx = idx + 1
    Next r

    DeleteOrphanedEscrowItems accountID, processedIDs
End Sub

Private Sub DeleteOrphanedEscrowItems(accountID As String, processedIDs As Object)
    Dim tbl As ListObject
    Dim i As Long
    Dim itemID As String
    Dim itemAcctID As String

    Set tbl = modFinance.GetTable(modFinance.TBL_ESCROW)
    If tbl Is Nothing Then Exit Sub

    For i = tbl.ListRows.count To 1 Step -1
        itemAcctID = CStr(modFinance.Nz(tbl.ListRows(i).Range.Cells(1, _
            tbl.ListColumns("AccountID").Index).Value, ""))
        itemID = CStr(modFinance.Nz(tbl.ListRows(i).Range.Cells(1, _
            tbl.ListColumns("EscrowItemID").Index).Value, ""))

        If itemAcctID = accountID And Not processedIDs.Exists(itemID) Then
            tbl.ListRows(i).Delete
        End If
    Next i
End Sub

' ============================================================
' PRIVATE: VALIDATION
' ============================================================

Private Function ValidateEscrowGrid(ws As Worksheet) As Boolean
    ' Each in-use escrow line (any cell populated) must have BOTH
    ' a resolving category and a nonzero amount; description is
    ' optional; amount may be + or -. Blocks on first bad line.
    Dim escrowAnchor As Range
    Dim idx As Long, r As Long
    Dim descS As String, cats As String, catID As String
    Dim amt As Double

    ValidateEscrowGrid = True          ' default pass (and if no grid)

    On Error Resume Next
    Set escrowAnchor = ws.Range("AM_EscrowGridAnchor")
    On Error GoTo 0
    If escrowAnchor Is Nothing Then Exit Function

    For idx = 0 To 3                   ' rows 0,2,4,6 (matches save loop)
        r = escrowAnchor.row + (idx * 2)
        descS = Trim(CStr(modFinance.Nz(ws.Cells(r, escrowAnchor.Column).Value, "")))
        cats = Trim(CStr(modFinance.Nz(ws.Cells(r, escrowAnchor.Column + 4).Value, "")))
        amt = CDbl(modFinance.Nz(ws.Cells(r, escrowAnchor.Column + 8).Value, 0))
        catID = ""
        If cats <> "" Then catID = modFinance.GetCategoryIDByName(cats)

        If (descS <> "") Or (cats <> "") Or (amt <> 0) Then   ' in use
            If catID = "" Or amt = 0 Then
                ShowStatus ws, "Escrow line " & (idx + 1) & ":  A category and a " & _
                    "monthly amount are both required (or clear the line entirely).", True
                ValidateEscrowGrid = False
                Exit Function
            End If
        End If
    Next idx
End Function

Private Function ValidateOpeningBalance(ws As Worksheet) As Boolean
    ' Loans: OpeningBalance is set by Loan Wizard, skip validation
    If Trim(CStr(modFinance.Nz(ws.Range("AM_AccountType").Value, ""))) = AT_LOAN Then
        ValidateOpeningBalance = True
        Exit Function
    End If

    Dim fieldText As String
    fieldText = CStr(modFinance.Nz(ws.Range("AM_OpeningBalance").Value, ""))
    If fieldText = "" Then
        ShowStatus ws, "Starting Balance is required.", True
        ValidateOpeningBalance = False
    ElseIf Not IsNumeric(fieldText) Then
        ShowStatus ws, "Starting Balance must be a number.", True
        ValidateOpeningBalance = False
    Else
        ValidateOpeningBalance = True
    End If
End Function

Private Function ValidateOpeningDate(ws As Worksheet) As Boolean
    ValidateOpeningDate = True
    Dim fieldText As String
    fieldText = CStr(modFinance.Nz(ws.Range("AM_OpeningDate").Value, ""))
    If fieldText = "" Then
        ShowStatus ws, "Tracking Start Date is required.", True
        ValidateOpeningDate = False
    ElseIf Not IsDate(fieldText) Then
        ShowStatus ws, "Tracking Start Date must be a valid date.", True
        ValidateOpeningDate = False
    End If
End Function

Private Function ValidateDuplicateName(ws As Worksheet, accountName As String, isNew As Boolean) As Boolean
    Dim tbl As ListObject
    Dim i As Long
    Dim existingName As String
    Dim existingID As String

    ' The account lists' own entries are not account names: an account
    ' called one of them would read as "none chosen" or an empty list.
    Dim reserved As Variant, r As Long
    reserved = Array("Select Account...", "Select Loan Account...", "All Accounts", "All Open Accounts", _
                     "No accounts have been created", "No bill payment accounts exist", _
                     "No Amortized Loan Accounts")
    For r = LBound(reserved) To UBound(reserved)
        If StrComp(Trim(accountName), CStr(reserved(r)), vbTextCompare) = 0 Then
            ShowStatus ws, "The name """ & Trim(accountName) & """ is used by the account lists.  " & _
                           "Choose another account name.", True
            ValidateDuplicateName = False
            Exit Function
        End If
    Next r

    Set tbl = modFinance.GetTable(modFinance.TBL_ACCOUNTS)
    If tbl Is Nothing Then ValidateDuplicateName = True: Exit Function

    For i = 1 To tbl.ListRows.count
        existingName = CStr(modFinance.Nz(tbl.ListRows(i).Range.Cells(1, _
            tbl.ListColumns("AccountName").Index).Value, ""))
        existingID = CStr(modFinance.Nz(tbl.ListRows(i).Range.Cells(1, _
            tbl.ListColumns("AccountID").Index).Value, ""))

        If LCase(existingName) = LCase(accountName) Then
            If Not isNew And existingID = mEditAccountID Then GoTo NextRow
            ShowStatus ws, "An account named """ & accountName & """ already exists.  Choose another name.", True
            ValidateDuplicateName = False
            Exit Function
        End If
NextRow:
    Next i

    ValidateDuplicateName = True
End Function

Private Function ValidateCCFields(ws As Worksheet) As Boolean
    ' Credit Limit: blank or 0 both mean no limit (the table stores 0);
    ' a negative value is refused
    Dim fieldText As String
    fieldText = CStr(modFinance.Nz(ws.Range("AM_CC_CreditLimit").Value, ""))
    If fieldText <> "" And Not IsNumeric(fieldText) Then
        ShowStatus ws, "Credit Limit must be a number.", True
        ValidateCCFields = False: Exit Function
    End If
    If fieldText <> "" Then
        If CDbl(fieldText) < 0 Then
            ShowStatus ws, "Credit Limit cannot be negative.  Leave it blank or 0 for no limit.", True
            ValidateCCFields = False: Exit Function
        End If
    End If
    fieldText = CStr(modFinance.Nz(ws.Range("AM_CC_InterestRate").Value, ""))
    If fieldText <> "" And Not IsNumeric(fieldText) Then
        ShowStatus ws, "Interest Rate must be a number.", True
        ValidateCCFields = False: Exit Function
    End If
    If fieldText <> "" Then
        If CDbl(fieldText) < 0 Then
            ShowStatus ws, "Interest Rate cannot be negative.", True
            ValidateCCFields = False: Exit Function
        End If
    End If
    fieldText = CStr(modFinance.Nz(ws.Range("AM_CC_IntroRate").Value, ""))
    If fieldText <> "" And Not IsNumeric(fieldText) Then
        ShowStatus ws, "Intro Rate must be a number.", True
        ValidateCCFields = False: Exit Function
    End If
    If fieldText <> "" Then
        If CDbl(fieldText) < 0 Then
            ShowStatus ws, "Intro Rate cannot be negative.", True
            ValidateCCFields = False: Exit Function
        End If
        ' An introductory rate ends on a date; without one the debt plan
        ' would keep the intro rate for good while the list shows the
        ' regular rate.
        If Not IsDate(modFinance.Nz(ws.Range("AM_CC_IntroExpDate").Value, "")) Then
            ShowStatus ws, "Enter the date the introductory rate ends.", True
            ValidateCCFields = False: Exit Function
        End If
    End If
    ValidateCCFields = True
End Function

' ------------------------------------------------------------
' RatesRefused - the form's interest rate boxes for the account type (a
' card's Interest Rate and Intro Rate, a loan's or HELOC's Interest Rate)
' through modFinance.InterestRateRefused, each against the rate saved
' before (none for a new account). True when one is refused or not
' confirmed; the refusal is on the status line and that box is selected.
' ------------------------------------------------------------
Private Function RatesRefused(ws As Worksheet, ByVal accountType As String, ByVal isNew As Boolean) As Boolean
    Dim boxNames As Variant, boxLabels As Variant, colNames As Variant
    Dim tblName As String
    Dim k As Long
    Dim storedV As Variant
    Dim refusal As String

    RatesRefused = False
    Select Case accountType
        Case AT_CREDIT_CARD
            boxNames = Array("AM_CC_InterestRate", "AM_CC_IntroRate")
            boxLabels = Array("Interest Rate", "Intro Rate")
            colNames = Array("InterestRate", "IntroRate")
            tblName = modFinance.TBL_CC
        Case AT_LOAN
            boxNames = Array("AM_LN_InterestRate")
            boxLabels = Array("Interest Rate")
            colNames = Array("InterestRate")
            tblName = modFinance.TBL_LOAN
        Case Else
            Exit Function
    End Select

    For k = LBound(boxNames) To UBound(boxNames)
        storedV = Empty
        If Not isNew Then storedV = StoredDetailValue(tblName, mEditAccountID, CStr(colNames(k)))
        If modFinance.InterestRateRefused(ws.Range(CStr(boxNames(k))).Value, CStr(boxLabels(k)), _
                                          storedV, refusal) Then
            ' The refusal, or a blank line when the rate was not confirmed
            ShowStatus ws, refusal, (refusal <> "")
            ws.Range(CStr(boxNames(k))).Select
            RatesRefused = True
            Exit Function
        End If
    Next k
End Function

' ------------------------------------------------------------
' StoredDetailValue - one column of an account's row in a detail table
' (tbl_AcctCreditCard, tbl_AcctLoan), or Empty.
' ------------------------------------------------------------
Private Function StoredDetailValue(ByVal tblName As String, ByVal accountID As String, _
                                   ByVal columnName As String) As Variant
    Dim tbl As ListObject
    Dim r As Long
    StoredDetailValue = Empty
    If accountID = "" Then Exit Function
    Set tbl = modFinance.GetTable(tblName)
    If tbl Is Nothing Then Exit Function
    If Not modFinance.TableHasColumn(tbl, columnName) Then Exit Function
    r = modFinance.FindTableRow(tbl, "AccountID", accountID)
    If r = 0 Then Exit Function
    StoredDetailValue = tbl.DataBodyRange.Cells(r, tbl.ListColumns(columnName).Index).Value
End Function

Private Function ValidateLoanFields(ws As Worksheet) As Boolean
    Dim fieldText As String

    ' LoanType is required
    fieldText = CStr(modFinance.Nz(ws.Range("AM_LN_LoanType").Value, ""))
    If fieldText = "" Then
        ShowStatus ws, "Loan Type is required.", True
        ValidateLoanFields = False: Exit Function
    End If

    ' InterestType is required -- except for a HELOC, which has no fixed rate
    ' type (the field is hidden for HELOCs), and for a new loan, whose Type
    ' of Interest is chosen in the Loan Wizard (the field is hidden here)
    If UCase(Trim(CStr(modFinance.Nz(ws.Range("AM_LN_LoanType").Value, "")))) <> "HELOC" And _
       Not NewLoanTermsHidden(ws) Then
        fieldText = CStr(modFinance.Nz(ws.Range("AM_LN_InterestType").Value, ""))
        If fieldText = "" Then
            ShowStatus ws, "Interest Type (Fixed or Adjustable) is required.", True
            ValidateLoanFields = False: Exit Function
        End If
    End If

    fieldText = CStr(modFinance.Nz(ws.Range("AM_LN_OrigAmount").Value, ""))
    If fieldText <> "" And Not IsNumeric(fieldText) Then
        ShowStatus ws, "Original Amount must be a number.", True
        ValidateLoanFields = False: Exit Function
    End If
    fieldText = CStr(modFinance.Nz(ws.Range("AM_LN_TermMonths").Value, ""))
    If fieldText <> "" And Not IsNumeric(fieldText) Then
        ShowStatus ws, "Term Months must be a number.", True
        ValidateLoanFields = False: Exit Function
    End If
    fieldText = CStr(modFinance.Nz(ws.Range("AM_LN_MonthlyPayment").Value, ""))
    If fieldText <> "" And Not IsNumeric(fieldText) Then
        ShowStatus ws, "Monthly Payment must be a number.", True
        ValidateLoanFields = False: Exit Function
    End If
    ValidateLoanFields = True
End Function

Public Function ValidateHELOCFields(ws As Worksheet, ByRef outMsg As String, _
                                    Optional ByVal requireFutureDrawEnd As Boolean = True, _
                                    Optional ByVal scheduleNeeded As Boolean = True) As Boolean
    ' Validates the HELOC-specific terms entered on Account Manager. Returns True
    ' when all pass; otherwise False with outMsg set to the reason. Called pre-save
    ' by AM_Save (to block the save) and defensively by LW_SaveHELOC. The draw end
    ' date must lie ahead only when it is new or was changed (requireFutureDrawEnd):
    ' an existing HELOC keeps the date it has, past or not. The account it
    ' is paid from and the first payment's date are needed only when a
    ' payment is scheduled (scheduleNeeded): a closed HELOC schedules none.
    ValidateHELOCFields = False
    outMsg = ""

    Dim creditLimit As Double, annualRate As Double
    Dim repayTerm As Long, drawEnd As Variant
    creditLimit = CDbl(modFinance.Nz(ws.Range("AM_LN_CreditLimit").Value, 0))
    annualRate = CDbl(modFinance.Nz(ws.Range("AM_LN_InterestRate").Value, 0))
    repayTerm = CLng(modFinance.Nz(ws.Range("AM_LN_RepaymentTerm").Value, 0))
    drawEnd = ws.Range("AM_LN_DrawPeriodEnd").Value

    If creditLimit <= 0 Then
        outMsg = "Credit Limit must be greater than zero.": Exit Function
    End If
    If annualRate < 0 Then
        outMsg = "Interest Rate cannot be negative.": Exit Function
    End If
    If Not IsDate(drawEnd) Or IsEmpty(drawEnd) Then
        outMsg = "Draw Period End Date is required.": Exit Function
    End If
    If requireFutureDrawEnd Then
        If CDate(drawEnd) <= Date Then
            outMsg = "Draw Period End Date should be in the future.": Exit Function
        End If
    End If
    If repayTerm <= 0 Then
        outMsg = "Repayment Term (months) must be greater than zero.": Exit Function
    End If
    If scheduleNeeded Then
        If modFinance.GetAccountIDByName(Trim(CStr(modFinance.Nz(ws.Range("AM_LN_PayFrom").Value, "")))) = "" Then
            outMsg = "Select the account that the HELOC interest payment will be paid from.": Exit Function
        End If
        If Not IsDate(ws.Range("AM_LN_NextDueDate").Value) And _
           Not IsDate(ws.Range("AM_LN_FirstPaymentDate").Value) Then
            outMsg = "First Payment Date is required.": Exit Function
        End If
    End If

    ValidateHELOCFields = True
End Function

' ------------------------------------------------------------
' HELOCTermsChanged - True when the HELOC terms on the form (credit limit,
' rate, draw end date, repayment term) differ from the loan record's.
' drawEndChanged reports the date on its own, for the future-date rule.
' ------------------------------------------------------------
Private Function HELOCTermsChanged(ws As Worksheet, ByVal accountID As String, _
                                   ByRef drawEndChanged As Boolean) As Boolean
    ' The credit limit, draw end date or repayment term changed. The rate
    ' is not one of them: a rate change alone is recorded by AM_Save.
    HELOCTermsChanged = False
    drawEndChanged = False
    If accountID = "" Then Exit Function

    Dim formLimit As Double, formTerm As Long
    Dim formDrawEnd As Variant
    formLimit = CDbl(modFinance.Nz(ws.Range("AM_LN_CreditLimit").Value, 0))
    formTerm = CLng(modFinance.Nz(ws.Range("AM_LN_RepaymentTerm").Value, 0))
    formDrawEnd = ws.Range("AM_LN_DrawPeriodEnd").Value

    Dim storedLimit As Double, storedTerm As Long
    Dim storedDrawEnd As Variant
    storedLimit = CDbl(modFinance.Nz(LoanDetailValue(accountID, "CreditLimit"), 0))
    storedTerm = CLng(modFinance.Nz(LoanDetailValue(accountID, "RepaymentTermMonths"), 0))
    storedDrawEnd = LoanDetailValue(accountID, "DrawPeriodEndDate")

    If IsDate(formDrawEnd) And IsDate(storedDrawEnd) Then
        drawEndChanged = (DateDiff("d", CDate(storedDrawEnd), CDate(formDrawEnd)) <> 0)
    ElseIf IsDate(formDrawEnd) Or IsDate(storedDrawEnd) Then
        drawEndChanged = True
    End If

    If Abs(modFinance.AsMoney(formLimit) - modFinance.AsMoney(storedLimit)) >= 0.005 Then HELOCTermsChanged = True
    If formTerm <> storedTerm Then HELOCTermsChanged = True
    If drawEndChanged Then HELOCTermsChanged = True
End Function

' ------------------------------------------------------------
' LoanDetailValue - one cell of the account's loan record, or Empty when
' the account has no loan record or the table lacks the column.
' ------------------------------------------------------------
Private Function LoanDetailValue(ByVal accountID As String, ByVal columnName As String) As Variant
    LoanDetailValue = Empty
    If accountID = "" Then Exit Function
    Dim tbl As ListObject, i As Long
    Set tbl = modFinance.GetTable(modFinance.TBL_LOAN)
    If tbl Is Nothing Then Exit Function
    If Not modFinance.TableHasColumn(tbl, columnName) Then Exit Function
    For i = 1 To tbl.ListRows.count
        If CStr(modFinance.Nz(tbl.ListRows(i).Range.Cells(1, tbl.ListColumns("AccountID").Index).Value, "")) = accountID Then
            LoanDetailValue = tbl.ListRows(i).Range.Cells(1, tbl.ListColumns(columnName).Index).Value
            Exit Function
        End If
    Next i
End Function

' ============================================================
' PRIVATE: UI HELPERS
' ============================================================

Private Sub SetFieldEnabled(ws As Worksheet, rng As Range, enabled As Boolean)
    ' Enables or disables one form field: locked state plus the
    ' locked/active appearance, through the style registry.  The
    ' field's card is resolved from its defined name; toggle cells
    ' (Normal style) receive the locked state only.
    If rng Is Nothing Then Exit Sub
    modTheme.ApplyInputStateToRange rng, enabled, modTheme.CardForRange(rng)
End Sub

Private Sub SetCommonFieldStates(ws As Worksheet, enabled As Boolean)
    On Error Resume Next
    SetFieldEnabled ws, ws.Range("AM_AccountType"), enabled
    SetFieldEnabled ws, ws.Range("AM_AccountName"), enabled
    SetFieldEnabled ws, ws.Range("AM_Institution"), enabled
    SetFieldEnabled ws, ws.Range("AM_AccountNumber"), enabled
    SetFieldEnabled ws, ws.Range("AM_OpeningBalance"), enabled
    SetFieldEnabled ws, ws.Range("AM_OpeningDate"), enabled
    SetFieldEnabled ws, ws.Range("AM_Notes"), enabled
    SetFieldEnabled ws, ws.Range("AM_IsClosed"), enabled
    SetFieldEnabled ws, ws.Range("AM_ClosedDate"), enabled
    On Error GoTo 0
End Sub

Private Sub ShowStatus(ws As Worksheet, msg As String, isErrorMsg As Boolean)
    ' Account Manager's status line (modFinance.WriteStatusLine writes the
    ' message and its severity; native formatting owns the colors).
    ' Severity: 0 = blank, 1 = error, 2 = success.
    Dim sev As Long
    If Len(Trim(msg)) = 0 Then
        sev = modFinance.SEV_INFO
    ElseIf isErrorMsg Then
        sev = modFinance.SEV_ERROR
    Else
        sev = modFinance.SEV_SUCCESS
    End If
    modFinance.WriteStatusLine ws, "AM_Status", msg, sev
End Sub

Private Sub ShowStatusInfo(ws As Worksheet, msg As String)
    ' An informational message (severity 0) on Account Manager's status
    ' line; see ShowStatus.
    modFinance.WriteStatusLine ws, "AM_Status", msg, modFinance.SEV_INFO
End Sub

Private Sub HideTypeSection(ws As Worksheet, sectionName As String)
    Dim rng As Range
    On Error Resume Next
    Set rng = ws.Range(sectionName)
    On Error GoTo 0
    If Not rng Is Nothing Then rng.EntireRow.Hidden = True
End Sub

Private Sub ShowTypeSection(ws As Worksheet, sectionName As String)
    Dim rng As Range
    On Error Resume Next
    Set rng = ws.Range(sectionName)
    On Error GoTo 0
    If Not rng Is Nothing Then rng.EntireRow.Hidden = False
End Sub

Private Sub DeleteDetailRow(tableName As String, accountID As String)
    Dim tbl As ListObject
    Dim i As Long
    Set tbl = modFinance.GetTable(tableName)
    If tbl Is Nothing Then Exit Sub
    For i = tbl.ListRows.count To 1 Step -1
        If CStr(modFinance.Nz(tbl.ListRows(i).Range.Cells(1, _
            tbl.ListColumns("AccountID").Index).Value, "")) = accountID Then
            tbl.ListRows(i).Delete
            Exit For
        End If
    Next i
End Sub

Private Function ResolvePayFromAccountID(accountName As Variant) As String
    Dim Name As String
    Name = Trim(CStr(modFinance.Nz(accountName, "")))
    If Name = "" Then
        ResolvePayFromAccountID = ""
    Else
        ResolvePayFromAccountID = modFinance.GetAccountIDByName(Name)
    End If
End Function

Private Function ResolveLoanAccountID(accountName As Variant) As String
    Dim Name As String
    Name = Trim(CStr(modFinance.Nz(accountName, "")))
    If Name = "" Then
        ResolveLoanAccountID = ""
    Else
        ResolveLoanAccountID = modFinance.GetAccountIDByName(Name)
    End If
End Function

' Returns INDIVIDUAL alerts for open Asset-type accounts whose most recent
' tbl_Transactions row (= last valuation update) is older than
' Config_AlertStaleAssetMonths months. Falls back to OpeningDate when an
' asset has no transactions. Pre-builds a single-pass AccountID -> latest
' TransDate dictionary for efficiency.
Public Function CollectStaleAssetAlerts() As Collection
    Dim result As Collection
    Set result = New Collection
    Set CollectStaleAssetAlerts = result

    Dim tblAccts As ListObject
    Set tblAccts = modFinance.GetTable("tbl_Accounts")
    If tblAccts Is Nothing Then Exit Function
    If tblAccts.ListRows.count = 0 Then Exit Function

    Dim tblTrans As ListObject
    Set tblTrans = modFinance.GetTable("tbl_Transactions")

    Dim todayDate As Date
    todayDate = CDate(ThisWorkbook.names("Config_TodayNonVol").RefersToRange.Value)

    ' Read threshold in months; default 3
    Dim thresholdMonths As Long
    On Error Resume Next
    thresholdMonths = CLng(ThisWorkbook.names("Config_AlertStaleAssetMonths").RefersToRange.Value)
    On Error GoTo 0
    If thresholdMonths <= 0 Then thresholdMonths = 3

    Dim cutoffDate As Date
    cutoffDate = DateAdd("m", -thresholdMonths, todayDate)

    ' Build AccountID -> latest TransDate dict in one pass
    Dim latestTransByAcct As Object
    Set latestTransByAcct = CreateObject("Scripting.Dictionary")

    If Not tblTrans Is Nothing Then

        Dim tplTrans As Long: tplTrans = modFinance.DetectTemplateRow(tblTrans)

        Dim j As Long
        Dim tA As String
        Dim dv As Variant
        Dim td As Date
        Dim transAccts As Variant, transDates As Variant
        ' The account and date columns are read in one block each
        transAccts = modFinance.ReadTableColumn(tblTrans, "AccountID")
        transDates = modFinance.ReadTableColumn(tblTrans, "TransDate")
        If IsArray(transAccts) Then
            If IsArray(transDates) Then
                For j = 1 To UBound(transAccts, 1)
                    If j <> tplTrans Then
                        tA = CStr(modFinance.Nz(transAccts(j, 1), ""))
                        If tA <> "" Then
                            dv = transDates(j, 1)
                            If IsDate(dv) Then
                                td = CDate(dv)
                                If latestTransByAcct.Exists(tA) Then
                                    If td > latestTransByAcct(tA) Then
                                        latestTransByAcct(tA) = td
                                    End If
                                Else
                                    latestTransByAcct(tA) = td
                                End If
                            End If
                        End If
                    End If
                Next j
            End If
        End If
    End If

    Dim colAcctID As Long, colAcctName As Long, colAcctType As Long
    Dim colIsClosed As Long, colOpeningDate As Long
    colAcctID = tblAccts.ListColumns("AccountID").Index
    colAcctName = tblAccts.ListColumns("AccountName").Index
    colAcctType = tblAccts.ListColumns("AccountType").Index
    colIsClosed = tblAccts.ListColumns("IsClosed").Index
    colOpeningDate = tblAccts.ListColumns("OpeningDate").Index

    Dim tplAccts As Long: tplAccts = modFinance.DetectTemplateRow(tblAccts)

    Dim i As Long
    Dim acctID As String, acctName As String, acctType As String
    Dim isClosed As Boolean
    Dim lastUpdate As Date, hasLast As Boolean
    Dim openingDate As Variant

    For i = 1 To tblAccts.ListRows.count
        If i <> tplAccts Then
            acctType = CStr(modFinance.Nz(tblAccts.ListRows(i).Range.Cells(1, colAcctType).Value, ""))

            If acctType = "Asset" Then
                isClosed = modFinance.IsYesOrTrue(tblAccts.ListRows(i).Range.Cells(1, colIsClosed).Value)

                If Not isClosed Then
                    acctID = CStr(modFinance.Nz(tblAccts.ListRows(i).Range.Cells(1, colAcctID).Value, ""))
                    acctName = CStr(modFinance.Nz(tblAccts.ListRows(i).Range.Cells(1, colAcctName).Value, acctID))

                    lastUpdate = 0
                    hasLast = False

                    If latestTransByAcct.Exists(acctID) Then
                        lastUpdate = latestTransByAcct(acctID)
                        hasLast = True
                    Else
                        openingDate = tblAccts.ListRows(i).Range.Cells(1, colOpeningDate).Value
                        If IsDate(openingDate) Then
                            lastUpdate = CDate(openingDate)
                            hasLast = True
                        End If
                    End If

                    If hasLast Then
                        If lastUpdate < cutoffDate Then
                            Dim msg As String, alertID As String
                            msg = acctName & " estimated value has not been updated since " & _
                                  modFinance.FormatDateShort(lastUpdate) & "."
                            ' One ID while the asset's value stays old, so a
                            ' dismissal lasts until its value is updated
                            alertID = "STALE-ASSET-" & acctID
                            result.Add modAlerts.NewAlertRecord( _
                                modAlerts.ALERT_PRIORITY_INFO, "Asset", msg, alertID)
                        End If
                    End If
                End If
            End If
        End If
    Next i
End Function
