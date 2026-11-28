Attribute VB_Name = "modAccountRegister"
' ============================================================
' modAccountRegister - (CC Payment + Loan Payment)
' ============================================================
' All cell references use Named Ranges exclusively.
' No hardcoded cell addresses or row numbers.
' Split Line Entries use consolidated named ranges with spacer-row indexing.
' Split Line Entries: all lines use fixed amounts.
'
' Named Range Dependencies (worksheet):
'   AcctRegAccount, EntrySearch, EntryDate, EntryPayee, EntryAmount,
'   EntryType, EntryCategory, EntryCheckNum, EntryMemo, EntryReconciled,
'   EntryDestAccount, EntryMakeRecurring, EntryFrequency, EntryNextDueDate,
'   EntryMode, SelectedTransID, AR_GridHeader, AR_SearchResults, AR_Overflow,
'   AcctRegScrollTarget, SplitRunningTotal, SplitDiff,
'   SplitLine1Cat_SplitLine8Cat, SplitLine1Amt_SplitLine8Amt,
'   AR_CCAccount, AR_CCAmountOption, AR_CCPaymentAmount,
'   AR_LoanAccount
'
' Section Row Ranges (named ranges for row hide/show):
'   AR_TransferSection, AR_RecurSection, AR_SplitSection,
'   AR_CCPaymentSection, AR_LoanPaymentSection
' ============================================================

Option Explicit

' ---- Named Range Constants ----
Private Const NR_ACCT           As String = "AcctRegAccount"
Private Const NR_SEARCH         As String = "EntrySearch"
Private Const NR_SEARCH_RESULTS As String = "AR_SearchResults"
Private Const NR_OVERFLOW       As String = "AR_Overflow"
Private Const NR_SELECTED_ID    As String = "SelectedTransID"
Private Const NR_ENTRY_MODE     As String = "EntryMode"
Private Const NR_ENTRY_MODE_SEV As String = "EntryModeSev"   ' paired severity cell (0/1/2)
Private Const NR_ENTRY_DATE     As String = "EntryDate"
Private Const NR_ENTRY_PAYEE    As String = "EntryPayee"
Private Const NR_ENTRY_AMOUNT   As String = "EntryAmount"
Private Const NR_ENTRY_TYPE     As String = "EntryType"
Private Const NR_ENTRY_CATEGORY As String = "EntryCategory"
Private Const NR_ENTRY_CHECKNUM As String = "EntryCheckNum"
Private Const NR_ENTRY_MEMO     As String = "EntryMemo"
Private Const NR_ENTRY_RECON    As String = "EntryReconciled"
Private Const NR_ENTRY_DEST     As String = "EntryDestAccount"
Private Const NR_ENTRY_RECUR    As String = "EntryMakeRecurring"
Private Const NR_ENTRY_FREQ     As String = "EntryFrequency"
Private Const NR_ENTRY_NEXTDUE  As String = "EntryNextDueDate"
Private Const NR_GRID_HEADER    As String = "AR_GridHeader"
Private Const NR_SCROLL_TARGET  As String = "AcctRegScrollTarget"
Private Const NR_SPLIT_TOTAL    As String = "SplitRunningTotal"
Private Const NR_SPLIT_DIFF     As String = "SplitDiff"
Private Const NR_STATUS_RANGE   As String = "EntryStatusRange"

' ---- Split Line Entries Named Ranges (consolidated) ----
Private Const NR_SPLIT_CATS     As String = "SplitLine1Cat_SplitLine8Cat"
Private Const NR_SPLIT_AMTS     As String = "SplitLine1Amt_SplitLine8Amt"
Private Const NR_SPLIT_DESCS    As String = "SplitLine1Desc_SplitLine8Desc"

' ---- Section Named Ranges (for row hide/show) ----
Private Const NR_TRANSFER_SECTION   As String = "AR_TransferSection"
Private Const NR_RECUR_SECTION      As String = "AR_RecurSection"
Private Const NR_SPLIT_SECTION      As String = "AR_SplitSection"
Private Const NR_CCPAY_SECTION      As String = "AR_CCPaymentSection"
Private Const NR_LOANPAY_SECTION    As String = "AR_LoanPaymentSection"

' ---- CC Payment Named Ranges ----
Private Const NR_CC_ACCOUNT         As String = "AR_CCAccount"
Private Const NR_CC_AMOUNT_OPTION   As String = "AR_CCAmountOption"
Private Const NR_CC_PAYMENT_AMOUNT  As String = "AR_CCPaymentAmount"

' ---- Loan Payment Named Range ----
Private Const NR_LOAN_ACCOUNT       As String = "AR_LoanAccount"

' ---- Split Constants ----
Private Const MAX_SPLIT_LINES   As Long = 8
Private Const SPLIT_ROW_STRIDE  As Long = 2  ' every other row in the range (spacers)

' ---- Grid Constants ----
Public Const DEFAULT_GRID_ROWS As Long = 500
Private mLoadedEntryType As String   ' kind-lock baseline (reconciled-edit policy)
Private mShownEntryType As String    ' the Transaction Type the form shows; a refused change is put back to it
Private mGridRowLimit           As Long
Private Const AR_GC_CHECKNUM    As Long = 0   ' Check number
Private Const AR_GC_DATE        As Long = 1   ' Date
Private Const AR_GC_PAYEE       As Long = 2   ' Payee/Payer
Private Const AR_GC_CHARGE      As Long = 3   ' Charge
Private Const AR_GC_CREDIT      As Long = 4   ' Credit
Private Const AR_GC_SPLIT       As Long = 5   ' Split indicator
Private Const AR_GC_CATEGORY    As Long = 6   ' Category
Private Const AR_GC_BALANCE     As Long = 7   ' Balance
Private Const AR_GC_RECONCILED  As Long = 8   ' Rec
Private Const AR_GC_TRANSID     As Long = 10  ' TransID (hidden)

' ---- Module State ----
Private mSplitChildIDs(1 To 8)  As String
Private mSplitMode              As Boolean
Private mCurrentAccountID       As String
Private mCurrentAccountClass    As String
Private mLoanPaymentMode        As Boolean   ' True when EntryType = Loan Payment
Private mLoanAccountID          As String    ' The loan account receiving principal
Private mDeferDebtRefresh       As Boolean
Private mDeferDebtAccountID     As String
Private mFormLoading            As Boolean   ' True while a list entry is being loaded into the form
' ---- Undo-last-delete buffer (one operation, session-scoped) ----
Private mUndoColNames() As String     ' column headers at snapshot time
Private mUndoColCount   As Long
Private mUndoRows       As Collection ' each item: 1-based Variant array of cell values
Private mUndoLabel      As String     ' human summary for the confirm dialog
Private mUndoAccountID  As String     ' for the forecast refresh after restore
' A deleted loan payment also returned its amortization row to unpaid and
' moved its scheduled payment back; Undo Delete puts both back as they were.
Private mUndoAmortID        As String   ' "" when the delete touched no amortization row
Private mUndoAmortTransID   As String   ' the payment's parent TransID at delete time
Private mUndoAmortPaidDate  As Date
Private mUndoAmortPaidAmt   As Double
Private mUndoAmortExtra     As Double
Private mUndoLoanAcctID     As String
Private mUndoPayerAcctID    As String   ' the paying account of a deleted loan payment
Private mUndoSchedID        As String   ' "" when no scheduled payment was moved
Private mUndoSchedDebtType  As String
Private mUndoSchedNextDue   As Variant
Private mUndoSchedLastDate  As Variant
Private mUndoSchedLastPayee As Variant
Private mUndoSchedLastAmt   As Variant

' ============================================================
' HELPERS
' ============================================================

Private Function SplitRangeRow(ByVal lineNum As Long) As Long
    SplitRangeRow = (lineNum - 1) * SPLIT_ROW_STRIDE + 1
End Function

Private Function GetCurrentAccountID(ws As Worksheet) As String
    Dim acctName As String
    acctName = Trim(Nz(ws.Range(NR_ACCT).Value, ""))
    If acctName = "" Or acctName = "Select Account..." Then
        GetCurrentAccountID = ""
    Else
        GetCurrentAccountID = GetAccountIDByName(acctName)
    End If
End Function

Private Function BuildCategoryCache() As Object
    Dim dict As Object
    Dim tbl As ListObject
    Dim i As Long
    Set dict = CreateObject("Scripting.Dictionary")
    Set BuildCategoryCache = dict

    On Error Resume Next
    Set tbl = ThisWorkbook.Worksheets(modFinance.SH_CATEGORIES) _
              .ListObjects(modFinance.TBL_CATEGORIES)
    On Error GoTo 0
    If tbl Is Nothing Then Exit Function

    Dim colID As Long, colName As Long
    colID = tbl.ListColumns("CategoryID").Index
    colName = tbl.ListColumns("Category").Index

    For i = 1 To tbl.ListRows.count
        Dim cID As String
        cID = Nz(tbl.ListRows(i).Range.Cells(1, colID).Value, "")
        If cID <> "" And Not dict.Exists(cID) Then
            dict(cID) = Nz(tbl.ListRows(i).Range.Cells(1, colName).Value, "")
        End If
    Next i
End Function

Private Function GetLinkedAccountID(tbl As ListObject, linkedTransID As String) As String
    Dim i As Long
    GetLinkedAccountID = ""
    If linkedTransID = "" Then Exit Function

    Dim colAcct As Long
    colAcct = tbl.ListColumns("AccountID").Index

    ' The ID column is read in one block
    i = modFinance.FindTableRow(tbl, "TransID", linkedTransID)
    If i > 0 Then
        GetLinkedAccountID = Nz(tbl.ListRows(i).Range.Cells(1, colAcct).Value, "")
    End If
End Function

' ============================================================
' SECTION VISIBILITY TOGGLES (all use named ranges, no row numbers)
' ============================================================
' ============================================================
' ENTRY MODE MESSAGE WRITER (settled message design)
' VBA writes the message VALUE plus a numeric severity to the paired
' severity cell; native CF keyed on the severity owns ALL coloring.
' Severity vocabulary: modFinance.SEV_INFO (0), SEV_ERROR (1),
' SEV_SUCCESS (2).  A blank message always records severity 0.
' ============================================================

Private Sub ShowEntryMode(ws As Worksheet, ByVal msg As String, _
                          Optional ByVal sev As Long = 0)   ' 0 = SEV_INFO
    ws.Range(NR_ENTRY_MODE).Value = msg
    If Len(Trim(msg)) = 0 Then sev = modFinance.SEV_INFO
    On Error Resume Next
    Err.Clear
    ws.Range(NR_ENTRY_MODE_SEV).Value = sev
    If Err.Number <> 0 Then
        Debug.Print "modAccountRegister.ShowEntryMode: severity cell '" & _
                    NR_ENTRY_MODE_SEV & "' not defined; severity not recorded."
        Err.Clear
    End If
    On Error GoTo 0
End Sub

Private Function ReadEntryModeSev(ws As Worksheet) As Long
    ' Current severity of the banner, for callers that save and
    ' restore the message across a form clear.
    On Error Resume Next
    Err.Clear
    ReadEntryModeSev = CLng(Nz(ws.Range(NR_ENTRY_MODE_SEV).Value, 0))
    If Err.Number <> 0 Then ReadEntryModeSev = modFinance.SEV_INFO
    On Error GoTo 0
End Function

Public Sub ToggleEntryType()
    Dim ws As Worksheet
    Dim entryType As String
    Dim refusal As String

    Set ws = ThisWorkbook.Worksheets(modFinance.SH_ACCOUNT_REGISTER)
    entryType = Nz(ws.Range(NR_ENTRY_TYPE).Value, "Charge")

    ' A saved transaction whose loaded type the macros no longer know (they
    ' were reset) is not changed at all: nothing is put back, and the user
    ' loads it again.
    refusal = MemoryLostRefusal(ws)
    If refusal <> "" Then
        MsgBox refusal, vbExclamation, "Transaction Type"
        Exit Sub
    End If
    SyncSplitModeToRows ws

    ' A Transaction Type that Save would refuse is put back at once, before
    ' anything on the form changes, and the reason is shown.
    refusal = TypeChangeRefusal(ws, entryType)
    If refusal <> "" Then
        PutBackEntryType ws
        MsgBox refusal, vbExclamation, "Transaction Type"
        Exit Sub
    End If

    ' A loan payment is only ever shown as loaded from its schedule; choosing
    ' its own type again changes nothing.
    If entryType = "Loan Payment" Then Exit Sub

    modFinance.UnprotectSheet ws

    ' Clear previous status message when type changes
    ShowEntryMode ws, ""

    ' Hide all optional sections first
    ws.Range(NR_TRANSFER_SECTION).EntireRow.Hidden = True
    ws.Range(NR_CCPAY_SECTION).EntireRow.Hidden = True
    ws.Range(NR_LOANPAY_SECTION).EntireRow.Hidden = True

    ' Reset CC/Loan state
    mLoanPaymentMode = False
    mLoanAccountID = ""

    Select Case entryType
        Case "Transfer"
            ws.Range(NR_TRANSFER_SECTION).EntireRow.Hidden = False
            ws.Range(NR_RECUR_SECTION).EntireRow.Hidden = False
            ws.Range(NR_ENTRY_CATEGORY).Value = ""
            ' Payee auto-generated at save (destAccountName); clear the
            ' visible value. The lock style shows the field is read-only.
            ws.Range(NR_ENTRY_PAYEE).Value = ""
            If mSplitMode Then
                HideSplitEditor ws
            End If

        Case "Credit Card Payment"
            ws.Range(NR_CCPAY_SECTION).EntireRow.Hidden = False
            ws.Range(NR_RECUR_SECTION).EntireRow.Hidden = True
            ' Hidden, the box must not stay checked: card payments are
            ' scheduled from Account Manager or Schedule & Pay Bills.
            ws.Range(NR_ENTRY_RECUR).Value = False
            ws.Range(NR_ENTRY_CATEGORY).Value = ""
            If mSplitMode Then
                HideSplitEditor ws
            End If
            If Nz(ws.Range(NR_CC_AMOUNT_OPTION).Value, "") = "" Then
                ws.Range(NR_CC_AMOUNT_OPTION).Value = "Minimum"
            End If
            ComputeCCPaymentAmount ws
            ' Payee mirrors the card (it is what the save writes); Category
            ' stays blank.  The recurring row is hidden because card payments
            ' are scheduled from Account Manager, so say so (Info, not Error).
            ws.Range(NR_ENTRY_PAYEE).Value = Trim(Nz(ws.Range(NR_CC_ACCOUNT).Value, ""))
            ShowEntryMode ws, "Recurring credit card payments are scheduled from Account Manager:  " & _
                "open the card, check 'Schedule Monthly Payments', and click Save.", modFinance.SEV_INFO

        Case Else  ' Charge, Credit
            ws.Range(NR_RECUR_SECTION).EntireRow.Hidden = False
    End Select

    ApplyPayeeCategoryLocks ws, entryType
    modFinance.ReprotectSheet ws
    mShownEntryType = entryType
    ' The form's rows changed: whether it stays frozen above the list is
    ' decided again for the window.
    modView.FitFreezeToWindow ws
End Sub

' ------------------------------------------------------------
' MemoryLostRefusal - after a reset of the macros (End clicked on Excel's
' own run-time error message, or the code edited) the form can still show
' a saved transaction while this module no longer knows the type it was
' loaded as, its split lines or its loan account. A Transaction Type
' change and Save then stop before anything is written, with this text;
' "" when no saved transaction is shown, or the one shown is known. A reset
' is told by the shown type being unknown as well: the form's own clear
' sets it, so a load or save that failed partway is not taken for one.
' ------------------------------------------------------------
Private Function MemoryLostRefusal(ws As Worksheet) As String
    Dim transID As String

    MemoryLostRefusal = ""
    transID = Nz(ws.Range(NR_SELECTED_ID).Value, "")
    If transID = "" Then Exit Function
    If mLoadedEntryType <> "" Then Exit Function
    If mShownEntryType <> "" Then Exit Function

    Debug.Print "MemoryLostRefusal: " & transID & " is shown, but the type it was loaded as is not known; nothing is written."
    MemoryLostRefusal = "Macros were reset (for example, End was clicked on a Microsoft Visual Basic " & _
                        "error message), which cleared their memory of the fields populated in this " & _
                        "form. Nothing was changed. Double-click the saved transaction in the register " & _
                        "list to load it again for editing."
End Function

' ------------------------------------------------------------
' TypeChangeRefusal - the reason Save would refuse the Transaction Type now
' chosen, or "" when the change can stand. A new entry cannot be a loan
' payment; a saved entry keeps the type it was loaded as, except that an
' unreconciled Charge and Credit may be swapped. These are SaveEntryForm's
' rules, whose refusals stay as the backstop. ToggleEntryType checks
' MemoryLostRefusal first.
' ------------------------------------------------------------
Private Function TypeChangeRefusal(ws As Worksheet, ByVal entryType As String) As String
    Dim transID As String

    TypeChangeRefusal = ""
    transID = Nz(ws.Range(NR_SELECTED_ID).Value, "")

    If transID = "" Then
        If entryType = "Loan Payment" Then
            TypeChangeRefusal = "Loan payments are posted from the scheduled series the Loan Wizard creates. " & _
                                "Open Schedule & Pay Bills and post the loan payment there."
        End If
        Exit Function
    End If

    If mLoadedEntryType = "" Then
        Debug.Print "TypeChangeRefusal: no loaded type is known for " & transID & "; the change is not checked."
        Exit Function
    End If
    If entryType = mLoadedEntryType Then Exit Function

    If entryType = "Loan Payment" Then
        TypeChangeRefusal = "Loan payments are posted from the scheduled series the Loan Wizard creates. " & _
                            "Open Schedule & Pay Bills and post the loan payment there."
    ElseIf mLoadedEntryType = "Loan Payment" Then
        TypeChangeRefusal = "This is a loan payment posted from its schedule; its Transaction Type " & _
                            "can't be changed. You can edit its date, payee, memo and Extra Principal " & _
                            "Payment line, or delete the whole payment."
    ElseIf IsTransactionReconciled(transID) Then
        TypeChangeRefusal = "This entry is reconciled, so its Transaction Type can't be changed."
    ElseIf (mLoadedEntryType = "Charge" Or mLoadedEntryType = "Credit") And _
           (entryType = "Charge" Or entryType = "Credit") Then
        ' An unreconciled Charge and Credit may be swapped.
    ElseIf mLoadedEntryType = "Transfer" Or mLoadedEntryType = "Credit Card Payment" Then
        TypeChangeRefusal = "This entry is a " & mLoadedEntryType & "; its Transaction Type can't be " & _
                            "changed. To record it as another kind of entry, delete it and enter the new one."
    Else
        TypeChangeRefusal = "This entry is a " & mLoadedEntryType & "; it can't become a " & entryType & _
                            ". To record it as one, delete it and enter the new one."
    End If
End Function

' ------------------------------------------------------------
' PutBackEntryType - restores the Transaction Type the form showed before
' a refused change (Charge when none is known), with events off so the
' restore is not taken for another change.
' ------------------------------------------------------------
Private Sub PutBackEntryType(ws As Worksheet)
    Dim backTo As String
    Dim eventsWereOn As Boolean

    backTo = mShownEntryType
    If backTo = "" Then backTo = mLoadedEntryType
    If backTo = "" Then backTo = "Charge"

    eventsWereOn = Application.EnableEvents
    Application.EnableEvents = False
    modFinance.UnprotectSheet ws
    ws.Range(NR_ENTRY_TYPE).Value = backTo
    modFinance.ReprotectSheet ws
    Application.EnableEvents = eventsWereOn
End Sub

' Payee and Category are generated at save for Transfer and Credit Card
' Payment (destination account name / card name; no category), so those
' two fields are locked while either type is selected and unlocked for
' every other type. The lock goes through the style registry, so each
' field takes the lock style while locked and the active input style
' otherwise (merged fields are addressed through their merge area there).
' Called by ToggleEntryType, ClearEntryForm and PopulateEntryForm;
' callers hold the sheet unprotected.
Private Sub ApplyPayeeCategoryLocks(ws As Worksheet, ByVal entryType As String)
    Dim lockThem As Boolean
    lockThem = (entryType = "Transfer" Or entryType = "Credit Card Payment")
    modFinance.SetRangeLocked ws, NR_ENTRY_PAYEE, lockThem
    modFinance.SetRangeLocked ws, NR_ENTRY_CATEGORY, lockThem
End Sub

' Keep legacy name as a wrapper for backward compatibility
Public Sub ToggleTransferSection()
    ToggleEntryType
End Sub

' ------------------------------------------------------------
' AR_GoToReconciliation - the Account Register's Balance Account button.
' Opens Bank Reconciliation with the register's account (every account
' type passes; with no account chosen it only shows the sheet). Bank
' Reconciliation keeps a reconciliation in progress on the same account and
' asks before replacing one in progress on a different account.
' ------------------------------------------------------------
Public Sub AR_GoToReconciliation()
    Dim acctName As String
    Dim errNum As Long, errDesc As String

    On Error GoTo GoFail
    acctName = modFinance.CellKey(ThisWorkbook.Worksheets(modFinance.SH_ACCOUNT_REGISTER) _
                                  .Range(NR_ACCT).Value)
    modFinance.ShowBankReconciliationFor acctName
    Exit Sub

GoFail:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "AR_GoToReconciliation error: " & errNum & " - " & errDesc
    MsgBox "Bank Reconciliation couldn't be opened for this account because of an unexpected error (" & _
           modFinance.ErrorDetail(errNum, errDesc) & "). " & _
           "Please try again.", vbCritical, "Balance Account"
End Sub

Public Sub ToggleMakeRecurring()
    Dim ws As Worksheet
    Dim showRecur As Boolean

    Set ws = ThisWorkbook.Worksheets(modFinance.SH_ACCOUNT_REGISTER)
    showRecur = modFinance.IsYesOrTrue(ws.Range(NR_ENTRY_RECUR).Value)

    ' The row keeps showing either way (it holds the box itself): checking
    ' the box fills in a Frequency and a Next Due Date, unchecking it
    ' empties them.
    modFinance.UnprotectSheet ws

    If showRecur Then
        If Nz(ws.Range(NR_ENTRY_FREQ).Value, "") = "" Then
            ws.Range(NR_ENTRY_FREQ).Value = "Monthly"
        End If
        If Not IsDate(ws.Range(NR_ENTRY_NEXTDUE).Value) Then
            If IsDate(ws.Range(NR_ENTRY_DATE).Value) Then
                ' One period after the transaction, on the transaction's day
                ' of the month (or a shorter month's last day).
                ws.Range(NR_ENTRY_NEXTDUE).Value = _
                    modFinance.CalculateNextDueDate( _
                        CDate(ws.Range(NR_ENTRY_DATE).Value), _
                        Nz(ws.Range(NR_ENTRY_FREQ).Value, "Monthly"), _
                        Day(CDate(ws.Range(NR_ENTRY_DATE).Value)))
            End If
        End If
    Else
        ws.Range(NR_ENTRY_FREQ).Value = ""
        ws.Range(NR_ENTRY_NEXTDUE).Value = ""
    End If
    modFinance.ReprotectSheet ws
End Sub

Public Sub ToggleSplitEditor()
    Dim ws As Worksheet
    Dim errNum As Long, errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean

    On Error GoTo SplitFail
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents

    Set ws = ThisWorkbook.Worksheets(modFinance.SH_ACCOUNT_REGISTER)
    SyncSplitModeToRows ws
    ' A transfer moves its whole amount to the other account, so it has no
    ' split lines. (Lines already showing can still be turned off.)
    If Not mSplitMode Then
        If Nz(ws.Range(NR_ENTRY_TYPE).Value, "Charge") = "Transfer" Then
            MsgBox "A transfer moves its whole amount to the Transfer To account, so it doesn't use " & _
                   "split lines. For a payment or deposit split among categories, choose Charge " & _
                   "or Credit.", vbInformation, "Transfer"
            Exit Sub
        End If
    End If
    mSplitMode = Not mSplitMode

    modFinance.UnprotectSheet ws
    ws.Range(NR_SPLIT_SECTION).EntireRow.Hidden = Not mSplitMode

    If mSplitMode And Nz(ws.Range(NR_SELECTED_ID).Value, "") = "" Then
        ClearSplitEditor ws
    End If

    ' Re-assert Make Recurring section visibility based on entry type.
    ' Hidden for CC Payment and Loan Payment (managed elsewhere); visible
    ' otherwise (new and edit flows both allow making transactions recurring).
    Dim entryType As String
    entryType = Nz(ws.Range(NR_ENTRY_TYPE).Value, "Charge")

    Select Case entryType
        Case "Credit Card Payment", "Loan Payment"
            ws.Range(NR_RECUR_SECTION).EntireRow.Hidden = True
        Case Else
            ws.Range(NR_RECUR_SECTION).EntireRow.Hidden = False
    End Select

    modFinance.ReprotectSheet ws
    ' The form's rows changed: its freeze is decided again for the window
    modView.FitFreezeToWindow ws
    Exit Sub

SplitFail:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "modAccountRegister.ToggleSplitEditor", errNum, errDesc, _
                                entryDepth, entryEvents, ws
    MsgBox "The split lines couldn't be shown or hidden because of an unexpected error (" & _
           modFinance.ErrorDetail(errNum, errDesc) & "). Please try again.", _
           vbCritical, "Split"
End Sub

' ------------------------------------------------------------
' SyncSplitModeToRows - the split mode is whether Split Line Entries shows;
' ShowSplitEditor and HideSplitEditor keep the two together. After a reset
' of the macros the remembered mode is lost while the lines still show, so
' a routine that acts on the mode takes it from the form first.
' ------------------------------------------------------------
Private Sub SyncSplitModeToRows(ws As Worksheet)
    Dim shown As Boolean
    shown = Not ws.Range(NR_SPLIT_SECTION).Rows(1).EntireRow.Hidden
    If shown <> mSplitMode Then
        Debug.Print "SyncSplitModeToRows: the split mode was " & mSplitMode & " while Split Line Entries " & _
                    IIf(shown, "shows", "is hidden") & "; it now follows the form."
        mSplitMode = shown
    End If
End Sub

Private Sub ShowSplitEditor(ws As Worksheet)
    mSplitMode = True
    ws.Range(NR_SPLIT_SECTION).EntireRow.Hidden = False
End Sub

Private Sub HideSplitEditor(ws As Worksheet)
    mSplitMode = False
    ws.Range(NR_SPLIT_SECTION).EntireRow.Hidden = True
End Sub

Private Sub HideAllOptionalSections(ws As Worksheet)
    ws.Range(NR_TRANSFER_SECTION).EntireRow.Hidden = True
    ws.Range(NR_CCPAY_SECTION).EntireRow.Hidden = True
    ws.Range(NR_LOANPAY_SECTION).EntireRow.Hidden = True
    HideSplitEditor ws
    mLoanPaymentMode = False
    mLoanAccountID = ""
End Sub

' ============================================================
' CC PAYMENT: Compute Amount
' ============================================================

Public Sub ComputeCCPaymentAmount(Optional ws As Worksheet = Nothing)
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets(modFinance.SH_ACCOUNT_REGISTER)
    End If

    Dim ccName As String
    ccName = Trim(Nz(ws.Range(NR_CC_ACCOUNT).Value, ""))
    If ccName = "" Then
        ws.Range(NR_CC_PAYMENT_AMOUNT).Value = 0
        ws.Range(NR_ENTRY_AMOUNT).Value = ""
        Exit Sub
    End If

    Dim ccAccountID As String
    ccAccountID = GetAccountIDByName(ccName)
    If ccAccountID = "" Then
        ws.Range(NR_CC_PAYMENT_AMOUNT).Value = 0
        ws.Range(NR_ENTRY_AMOUNT).Value = ""
        Exit Sub
    End If

    Dim amtOption As String
    amtOption = Nz(ws.Range(NR_CC_AMOUNT_OPTION).Value, "Minimum")

    ' Custom keeps the amount the user typed; every other option is worked
    ' out by the one rule both card payment forms use.
    If amtOption = "Custom" Then Exit Sub

    Dim payAmount As Double
    payAmount = modCreditCard.CardPaymentForOption(ccAccountID, amtOption)

    ws.Range(NR_CC_PAYMENT_AMOUNT).Value = modFinance.AsMoney(payAmount)
    ws.Range(NR_ENTRY_AMOUNT).Value = modFinance.AsMoney(payAmount)
End Sub

Public Sub OnCCAccountChanged()
    ' Called when AR_CCAccount dropdown changes.
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(modFinance.SH_ACCOUNT_REGISTER)

    modFinance.UnprotectSheet ws
    ComputeCCPaymentAmount ws
    ' In Credit Card Payment mode the form shows what the save will write:
    ' Payee = the card, no Category.
    If Nz(ws.Range(NR_ENTRY_TYPE).Value, "") = "Credit Card Payment" Then
        ws.Range(NR_ENTRY_PAYEE).Value = Trim(Nz(ws.Range(NR_CC_ACCOUNT).Value, ""))
        ws.Range(NR_ENTRY_CATEGORY).Value = ""
    End If
    modFinance.ReprotectSheet ws
End Sub

Public Sub OnCCAmountOptionChanged()
    ' Called when AR_CCAmountOption dropdown changes.
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(modFinance.SH_ACCOUNT_REGISTER)

    modFinance.UnprotectSheet ws
    ComputeCCPaymentAmount ws
    modFinance.ReprotectSheet ws
End Sub

Public Sub OnCardAmountTyped()
    ' A credit card payment shows its figure twice: in the form's Amount,
    ' where the user types it, and in the card's read-only Payment Amount,
    ' which the Payment Option fills. A figure typed in Amount turns the
    ' Payment Option to Custom and is shown in Payment Amount too, so the
    ' two always agree and Save posts what was typed. Other transaction
    ' types use the Amount box alone. Called by the sheet's change handler
    ' with events off.
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(modFinance.SH_ACCOUNT_REGISTER)

    If Trim$(CStr(Nz(ws.Range(NR_ENTRY_TYPE).Value, ""))) <> "Credit Card Payment" Then Exit Sub

    modFinance.UnprotectSheet ws
    If CStr(Nz(ws.Range(NR_CC_AMOUNT_OPTION).Value, "")) <> "Custom" Then
        ws.Range(NR_CC_AMOUNT_OPTION).Value = "Custom"
    End If
    ws.Range(NR_CC_PAYMENT_AMOUNT).Value = ws.Range(NR_ENTRY_AMOUNT).Value
    modFinance.ReprotectSheet ws
End Sub

' ============================================================
' SEARCH - Child-inclusive via VBA -> AR_SearchResults
' The list is searched whenever the search box holds text: the routine
' that draws the list finds the matches again each time it draws, so an
' entry saved or deleted while a search shows is counted at once.
' ============================================================

Public Sub ClearSearch()
    ' Clear Search Box. The code's own call (the account box's change
    ' handler) uses ResetSearchBox, whose errors reach its handler. Both
    ' builds run this routine inside their batch; a failure there is passed
    ' on, so the build report records it.
    Dim errNum As Long, errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean

    On Error GoTo ClearFail
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents
    ResetSearchBox
    Exit Sub

ClearFail:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "ClearSearch", errNum, errDesc, entryDepth, entryEvents, _
                                ThisWorkbook.Worksheets(modFinance.SH_ACCOUNT_REGISTER)
    If entryDepth > 0 Then Err.Raise errNum, "modAccountRegister.ClearSearch", errDesc
    MsgBox "The search box couldn't be cleared because of an unexpected error (" & _
           modFinance.ErrorDetail(errNum, errDesc) & "). Please try again.", _
           vbCritical, "Clear Search Box"
End Sub

' ------------------------------------------------------------
' ResetSearchBox - empties the search box and its results and redraws the
' list. Errors pass to the caller.
' ------------------------------------------------------------
Public Sub ResetSearchBox()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(modFinance.SH_ACCOUNT_REGISTER)

    modFinance.UnprotectSheet ws
    ws.Range(NR_SEARCH).Value = ""
    ws.Range(NR_SEARCH_RESULTS).ClearContents
    modFinance.ReprotectSheet ws
    RefreshAccountRegisterGrid
End Sub

Private Sub BuildSearchResults(ws As Worksheet, searchText As String)
    Dim tbl As ListObject
    Dim accountID As String
    Dim i As Long
    Dim matchedIDs As Object

    Dim resultRange As Range

    Set matchedIDs = CreateObject("Scripting.Dictionary")

    ' The results of an earlier search go first, so a search that finds
    ' nothing leaves nothing behind. The caller holds the sheet unprotected.
    Set resultRange = ws.Range(NR_SEARCH_RESULTS)
    resultRange.ClearContents

    accountID = GetCurrentAccountID(ws)
    If accountID = "" Then Exit Sub

    On Error Resume Next
    Set tbl = ThisWorkbook.Worksheets(modFinance.SH_TRANSACTIONS) _
              .ListObjects(modFinance.TBL_TRANSACTIONS)
    On Error GoTo 0
    If tbl Is Nothing Then Exit Sub
    If tbl.ListRows.count = 0 Then Exit Sub

    Dim cTID As Long, cParent As Long, cAcct As Long
    Dim cPayee As Long, cCatID As Long, cMemo As Long
    cTID = tbl.ListColumns("TransID").Index
    cParent = tbl.ListColumns("ParentTransID").Index
    cAcct = tbl.ListColumns("AccountID").Index
    cPayee = tbl.ListColumns("PayeeName").Index
    cCatID = tbl.ListColumns("CategoryID").Index
    cMemo = tbl.ListColumns("Memo").Index

    Dim catCache As Object
    Set catCache = BuildCategoryCache()

    ' The entries are read in one block and searched in memory
    Dim body As Variant
    body = modFinance.ReadTableBody(tbl)
    If Not IsArray(body) Then Exit Sub

    For i = 1 To UBound(body, 1)
        Dim rowAcct As String, rowTID As String, rowParent As String
        Dim rowPayee As String, rowCatID As String, rowMemo As String
        Dim catName As String

        rowAcct = Nz(body(i, cAcct), "")
        If rowAcct <> accountID Then GoTo NextSRow

        rowTID = Nz(body(i, cTID), "")
        rowParent = Nz(body(i, cParent), "")
        rowPayee = LCase(Nz(body(i, cPayee), ""))
        rowCatID = Nz(body(i, cCatID), "")
        rowMemo = LCase(Nz(body(i, cMemo), ""))

        catName = ""
        If rowCatID <> "" And catCache.Exists(rowCatID) Then
            catName = LCase(catCache(rowCatID))
        End If

        If InStr(1, rowPayee, searchText) > 0 Or _
           InStr(1, catName, searchText) > 0 Or _
           InStr(1, rowMemo, searchText) > 0 Then

            If rowParent = "" Then
                If Not matchedIDs.Exists(rowTID) Then matchedIDs(rowTID) = True
            Else
                If Not matchedIDs.Exists(rowParent) Then matchedIDs(rowParent) = True
            End If
        End If
NextSRow:
    Next i

    ' The matches in one block, as many as the list holds
    If matchedIDs.count > 0 Then
        Dim keys As Variant, idx As Long, nOut As Long
        Dim outVals() As Variant
        keys = matchedIDs.keys
        nOut = matchedIDs.count
        If nOut > resultRange.Rows.count Then
            Debug.Print "BuildSearchResults: " & nOut & " matching transactions; the first " & _
                        resultRange.Rows.count & " are kept."
            nOut = resultRange.Rows.count
        End If
        ReDim outVals(1 To nOut, 1 To 1)
        For idx = 1 To nOut
            outVals(idx, 1) = keys(idx - 1)
        Next idx
        resultRange.Cells(1, 1).Resize(nOut, 1).Value = outVals
    End If
End Sub

' ============================================================
' SPLIT LINE ENTRIES: Populate / Read / Clear / Recalculate
' ============================================================

Private Sub PopulateSplitEditor(ws As Worksheet, parentTransID As String, Optional parentTransType As String = "Charge")
    Dim tbl As ListObject
    Dim i As Long, lineNum As Long

    On Error Resume Next
    Set tbl = ThisWorkbook.Worksheets(modFinance.SH_TRANSACTIONS) _
              .ListObjects(modFinance.TBL_TRANSACTIONS)
    On Error GoTo 0
    If tbl Is Nothing Then Exit Sub

    ClearSplitEditor ws

    Dim catCache As Object
    Set catCache = BuildCategoryCache()

    Dim cTID As Long, cCatID As Long, cAmt As Long, cMemo As Long
    cTID = tbl.ListColumns("TransID").Index
    cCatID = tbl.ListColumns("CategoryID").Index
    cAmt = tbl.ListColumns("Amount").Index
    cMemo = tbl.ListColumns("Memo").Index
    Dim cType As Long
    cType = tbl.ListColumns("TransType").Index

    Dim rngCats As Range, rngAmts As Range, rngDescs As Range
    Set rngCats = ws.Range(NR_SPLIT_CATS)
    Set rngAmts = ws.Range(NR_SPLIT_AMTS)
    Set rngDescs = ws.Range(NR_SPLIT_DESCS)

    lineNum = 1
    ' The parent's lines, found from the parent column read in one block
    Dim childRows As Collection
    Dim childRow As Variant
    Set childRows = modFinance.FindTableRowsWhere(tbl, "ParentTransID", parentTransID)
    For Each childRow In childRows
        If lineNum > MAX_SPLIT_LINES Then Exit For
        i = childRow

        Dim childID As String, childCatID As String
        Dim childAmt As Double, childMemo As String
        Dim rr As Long

        childID = Nz(tbl.ListRows(i).Range.Cells(1, cTID).Value, "")
        childCatID = Nz(tbl.ListRows(i).Range.Cells(1, cCatID).Value, "")
        childAmt = Nz(tbl.ListRows(i).Range.Cells(1, cAmt).Value, 0)
        childMemo = Nz(tbl.ListRows(i).Range.Cells(1, cMemo).Value, "")

        mSplitChildIDs(lineNum) = childID
        rr = SplitRangeRow(lineNum)

        If childCatID <> "" And catCache.Exists(childCatID) Then
            rngCats.Cells(rr, 1).Value = catCache(childCatID)
        End If
        ' Sign-adjust: if child TransType differs from parent, negate
        Dim childType As String
        childType = Nz(tbl.ListRows(i).Range.Cells(1, cType).Value, "Charge")
        If childType = parentTransType Then
            rngAmts.Cells(rr, 1).Value = Abs(childAmt)
        Else
            rngAmts.Cells(rr, 1).Value = -Abs(childAmt)
        End If
        rngDescs.Cells(rr, 1).Value = childMemo

        lineNum = lineNum + 1
    Next childRow
End Sub

Private Function ReadSplitEditorLines(ws As Worksheet) As Collection
    Dim result As Collection
    Set result = New Collection

    Dim catCache As Object
    Set catCache = BuildCategoryCache()

    Dim nameToID As Object
    Set nameToID = CreateObject("Scripting.Dictionary")
    Dim k As Variant
    For Each k In catCache.keys
        Dim nm As String
        nm = catCache(k)
        If Not nameToID.Exists(nm) Then nameToID(nm) = k
    Next k

    Dim rngCats As Range, rngAmts As Range, rngDescs As Range
    Set rngCats = ws.Range(NR_SPLIT_CATS)
    Set rngAmts = ws.Range(NR_SPLIT_AMTS)
    Set rngDescs = ws.Range(NR_SPLIT_DESCS)


    Dim i As Long
    For i = 1 To MAX_SPLIT_LINES
        Dim catVal As String, descVal As String
        Dim amtVal As Variant
        Dim rr As Long

        rr = SplitRangeRow(i)
        catVal = Trim(Nz(rngCats.Cells(rr, 1).Value, ""))
        amtVal = rngAmts.Cells(rr, 1).Value
        descVal = Trim(Nz(rngDescs.Cells(rr, 1).Value, ""))

        If catVal = "" Then GoTo NextReadLine
        ' A new line with a category and no amount (or 0.00) is not a line:
        ' it would be saved as a 0.00 entry. A line already saved keeps its
        ' row (e.g. an interest-only loan payment's 0.00 principal), so an
        ' edit does not delete it.
        If modFinance.AsMoney(CDbl(Nz(amtVal, 0))) = 0 And Len(mSplitChildIDs(i)) = 0 Then GoTo NextReadLine

        Dim item As Object
        Set item = CreateObject("Scripting.Dictionary")
        item("CategoryName") = catVal
        item("CategoryID") = ""
        If nameToID.Exists(catVal) Then item("CategoryID") = nameToID(catVal)
        item("Description") = descVal
        item("ChildTransID") = mSplitChildIDs(i)

        item("Amount") = CDbl(Nz(amtVal, 0))

        result.Add item
NextReadLine:
    Next i


    Set ReadSplitEditorLines = result
End Function

Private Sub ClearSplitEditor(ws As Worksheet)
    Dim rngCats As Range, rngAmts As Range, rngDescs As Range
    Set rngCats = ws.Range(NR_SPLIT_CATS)
    Set rngAmts = ws.Range(NR_SPLIT_AMTS)
    Set rngDescs = ws.Range(NR_SPLIT_DESCS)

    Dim i As Long, rr As Long
    For i = 1 To MAX_SPLIT_LINES
        rr = SplitRangeRow(i)
        rngCats.Cells(rr, 1).Value = ""
        rngAmts.Cells(rr, 1).Value = ""
        rngDescs.Cells(rr, 1).Value = ""
        mSplitChildIDs(i) = ""
    Next i
    ' Lines a loaded loan payment locked are open again
    SetSplitLineLocks ws, False
End Sub

' ------------------------------------------------------------
' SetSplitLineLocks - with loanLinesFixed True (a loan payment loaded), the
' payment's first line in the loan principal category (its scheduled
' principal) and every filled line in another category (its interest and
' escrow) have their Category and Amount locked, so what the loan's
' schedule recorded stays as posted; every later line in the principal
' category (extra principal, whatever its description), the descriptions
' and the empty lines stay open. Lines are recognized by category, never
' by description. With False every line is open again. Locks and their
' look go through the style registry, the sheet unprotected for it and
' protected again as it was found.
' ------------------------------------------------------------
Private Sub SetSplitLineLocks(ws As Worksheet, ByVal loanLinesFixed As Boolean)
    Dim rngCats As Range, rngAmts As Range
    Dim i As Long, rr As Long
    Dim lockIt As Boolean, isFilled As Boolean, isPrincipal As Boolean
    Dim principalName As String, principalSeen As Boolean
    Dim catText As String
    Dim wasProtected As Boolean
    Dim errNum As Long, errDesc As String

    On Error GoTo LockFail
    Set rngCats = ws.Range(NR_SPLIT_CATS)
    Set rngAmts = ws.Range(NR_SPLIT_AMTS)

    ' Nothing to open when no line is locked (the usual case)
    If Not loanLinesFixed Then
        Dim anyLocked As Boolean
        anyLocked = False
        For i = 1 To MAX_SPLIT_LINES
            rr = SplitRangeRow(i)
            If rngCats.Cells(rr, 1).MergeArea.Cells(1, 1).Locked Or rngAmts.Cells(rr, 1).Locked Then
                anyLocked = True
                Exit For
            End If
        Next i
        If Not anyLocked Then Exit Sub
    End If

    ' The principal category by its current name, as the lines show it
    principalName = Trim$(modFinance.GetCategoryName(modFinance.CAT_LOAN_PRINCIPAL))
    principalSeen = False

    wasProtected = ws.ProtectContents
    If wasProtected Then modFinance.UnprotectSheet ws
    For i = 1 To MAX_SPLIT_LINES
        rr = SplitRangeRow(i)
        catText = Trim$(CStr(Nz(rngCats.Cells(rr, 1).Value, "")))
        isFilled = (catText <> "")
        isPrincipal = False
        If isFilled And principalName <> "" Then
            isPrincipal = (StrComp(catText, principalName, vbTextCompare) = 0)
        End If
        lockIt = False
        If loanLinesFixed And isFilled Then
            If isPrincipal Then
                ' the first principal line is the scheduled principal
                lockIt = Not principalSeen
                principalSeen = True
            Else
                lockIt = True
            End If
        End If
        modTheme.ApplyInputStateToRange rngCats.Cells(rr, 1), Not lockIt, _
                                        modTheme.CardForField(NR_SPLIT_CATS)
        modTheme.ApplyInputStateToRange rngAmts.Cells(rr, 1), Not lockIt, _
                                        modTheme.CardForField(NR_SPLIT_AMTS)
    Next i
    If wasProtected Then modFinance.ReprotectSheet ws
    Exit Sub

LockFail:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "SetSplitLineLocks error: " & errNum & " - " & errDesc & "; the split lines' locks may be out of step."
    On Error Resume Next
    If wasProtected Then modFinance.ReprotectSheet ws
End Sub

' ============================================================
' CLEAR ENTRY FORM
' ============================================================

Public Sub ClearEntryForm()
    Dim ws As Worksheet
    Dim eventsWereOn As Boolean
    Dim errNum As Long, errDesc As String

    ' Every step is tried: a step that fails is reported in the Immediate
    ' window and the clear goes on with the next one.
    On Error GoTo ClearStepFail
    eventsWereOn = Application.EnableEvents
    Set ws = ThisWorkbook.Worksheets(modFinance.SH_ACCOUNT_REGISTER)

    ' The writes below run with events off: this routine sets the
    ' sections, the locks and the message itself, so the sheet's change
    ' handler has nothing to add. Events go back as they were found.
    Application.EnableEvents = False

    modFinance.UnprotectSheet ws

    mLoadedEntryType = ""   ' kind-lock baseline cleared with the form
    mShownEntryType = "Charge"

    With ws
        .Range(NR_SELECTED_ID).Value = ""
        .Range(NR_ENTRY_DATE).Value = Date
        .Range(NR_ENTRY_PAYEE).Value = ""
        .Range(NR_ENTRY_TYPE).Value = "Charge"
        .Range(NR_ENTRY_CATEGORY).Value = ""
        .Range(NR_ENTRY_AMOUNT).Value = ""
        .Range(NR_ENTRY_CHECKNUM).Value = ""
        .Range(NR_ENTRY_MEMO).Value = ""
        .Range(NR_ENTRY_RECON).Value = ""
        ShowEntryMode ws, ""
        .Range(NR_ENTRY_DEST).Value = ""
        .Range(NR_ENTRY_RECUR).Value = False
        .Range(NR_ENTRY_FREQ).Value = ""
        .Range(NR_ENTRY_NEXTDUE).Value = ""
        ' Clear CC Payment fields
        .Range(NR_CC_ACCOUNT).Value = ""
        .Range(NR_CC_AMOUNT_OPTION).Value = ""
        .Range(NR_CC_PAYMENT_AMOUNT).Value = 0
        ' Clear Loan Payment field
        .Range(NR_LOAN_ACCOUNT).Value = ""
    End With

    ' Reset module state
    mLoanPaymentMode = False
    mLoanAccountID = ""
    ' The cleared Category holds no payee-memory suggestion.
    modFinance.PayeeMemoryApply ws, NR_ENTRY_CATEGORY, "Forget"

    ClearSplitEditor ws
    HideAllOptionalSections ws
    ws.Range(NR_RECUR_SECTION).EntireRow.Hidden = False

    ApplyPayeeCategoryLocks ws, "Charge"
    modFinance.ReprotectSheet ws
    ' The form is back to its plain rows: its freeze is decided again for
    ' the window (a load decides it once, after it has set the rows).
    If Not mFormLoading Then modView.FitFreezeToWindow ws
    Application.EnableEvents = eventsWereOn
    Exit Sub

ClearStepFail:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "ClearEntryForm error: " & errNum & " - " & errDesc & _
                "; that step was skipped and the clear went on."
    Resume Next
End Sub

' ------------------------------------------------------------
' OnPayeeChanged - Account Register change handler for the Payee field.
' For a Charge or Credit that is not split, a Category that is empty, or
' still holds the last suggestion, is filled with the category the payee
' was last used with (payee memory); a chosen category is kept. Transfer,
' card and loan entries fill their own payee and keep the category locked.
' ------------------------------------------------------------
Public Sub OnPayeeChanged()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(modFinance.SH_ACCOUNT_REGISTER)

    Dim entryType As String
    entryType = Trim(Nz(ws.Range(NR_ENTRY_TYPE).Value, ""))
    If entryType <> "Charge" And entryType <> "Credit" Then Exit Sub
    SyncSplitModeToRows ws
    If mSplitMode Then Exit Sub

    Dim payee As String, suggestion As String
    payee = Trim(Nz(ws.Range(NR_ENTRY_PAYEE).MergeArea.Cells(1, 1).Value, ""))
    suggestion = ""
    If payee <> "" Then suggestion = modFinance.PayeeMemoryCategory(payee)
    modFinance.PayeeMemoryApply ws, NR_ENTRY_CATEGORY, "Fill", suggestion
End Sub

Public Sub ClearRegisterDisplayPublic()
    Dim ws As Worksheet

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(modFinance.SH_ACCOUNT_REGISTER)

    modFinance.UnprotectSheet ws
    ws.Range(NR_ACCT).Value = "Select Account..."
    ws.Range(NR_SEARCH).Value = ""
    ws.Range(NR_SEARCH_RESULTS).ClearContents
    modFinance.ReprotectSheet ws
    On Error GoTo 0

    ClearEntryForm
    ' Default to Unreconciled Only for performance, over All Dates
    ws.Range("EntryStatusRange").Value = "Unreconciled Only"
    ws.Range("EntryDateRange").Value = "All Dates"
    RefreshAccountRegisterGrid

End Sub

' ============================================================
' POPULATE ENTRY FORM FROM GRID ROW (double-click)
' ============================================================
' Events are suspended for the duration: this Sub performs all
' of its own section/field setup, so the Worksheet_Change work
' (ToggleEntryType, ComputeCCPaymentAmount) that its writes used
' to trigger mid-populate was redundant - and it cleared the
' EntryMode message and overwrote amounts against half-populated
' fields. Events are restored on every exit path.

Public Sub PopulateEntryForm(transID As String)
    Dim ws As Worksheet
    Dim tbl As ListObject
    Dim transRow As Range
    Dim i As Long
    Dim transType As String
    Dim isSplitParent As Boolean
    Dim linkedTransID As String
    Dim amount As Double
    Dim errNum As Long
    Dim errDesc As String
    Dim eventsWereOn As Boolean
    Dim formLoaded As Boolean

    On Error GoTo ErrorHandler
    eventsWereOn = Application.EnableEvents
    formLoaded = False

    Set ws = ThisWorkbook.Worksheets(modFinance.SH_ACCOUNT_REGISTER)
    Application.EnableEvents = False

    ' Loading a transaction must never inherit the previous one's
    ' form state (the Split Line Entries especially): reset first.
    ' (The form's freeze is decided once, at the end, for the rows the
    ' load leaves showing.)
    mFormLoading = True
    ClearEntryForm
    mFormLoading = False

    On Error Resume Next
    Set tbl = ThisWorkbook.Worksheets(modFinance.SH_TRANSACTIONS) _
              .ListObjects(modFinance.TBL_TRANSACTIONS)
    On Error GoTo ErrorHandler
    If tbl Is Nothing Then
        Debug.Print "PopulateEntryForm: the transactions table was not found; nothing was loaded."
        GoTo CleanExit
    End If

    modFinance.UnprotectSheet ws
    ShowEntryMode ws, ""
    ws.Range(NR_SELECTED_ID).Value = transID

    ' Reset CC/Loan state
    mLoanPaymentMode = False
    mLoanAccountID = ""

    ' ---- Find transaction row ----
    Set transRow = Nothing
    i = FindTransactionRow(tbl, transID)
    If i > 0 Then Set transRow = tbl.ListRows(i).Range

    If transRow Is Nothing Then
        ' Nothing is loaded, so nothing is selected: a Save after this
        ' would otherwise run as an edit of the missing row.
        ws.Range(NR_SELECTED_ID).Value = ""
        ShowEntryMode ws, "Transaction not found.", modFinance.SEV_ERROR
        modFinance.ReprotectSheet ws
        ' (the form is brought into view so that this line is seen)
        formLoaded = True
        GoTo CleanExit
    End If

    ' ---- Read transaction fields ----
    transType = Nz(transRow.Cells(1, tbl.ListColumns("TransType").Index).Value, "Charge")
    isSplitParent = modFinance.IsYesOrTrue(transRow.Cells(1, tbl.ListColumns("IsSplitParent").Index).Value)
    linkedTransID = Nz(transRow.Cells(1, tbl.ListColumns("LinkedTransID").Index).Value, "")

    ' ---- Populate base fields ----
    ws.Range(NR_ENTRY_DATE).Value = transRow.Cells(1, tbl.ListColumns("TransDate").Index).Value
    ws.Range(NR_ENTRY_PAYEE).Value = Nz(transRow.Cells(1, tbl.ListColumns("PayeeName").Index).Value, "")
    ws.Range(NR_ENTRY_CHECKNUM).Value = Nz(transRow.Cells(1, tbl.ListColumns("CheckNumber").Index).Value, "")
    ws.Range(NR_ENTRY_MEMO).Value = Nz(transRow.Cells(1, tbl.ListColumns("Memo").Index).Value, "")

    ' ---- Hide all optional sections first ----
    HideAllOptionalSections ws

    ' ---- Detect CC Payment: TransferOut with "(Credit Card Payment)" in memo ----
    Dim memoText As String
    memoText = Nz(transRow.Cells(1, tbl.ListColumns("Memo").Index).Value, "")

    If (transType = "TransferOut" Or transType = "TransferIn") And _
       InStr(1, memoText, "(Credit Card Payment)") > 0 Then
        ' This is a CC Payment - show CC Payment section
        ws.Range(NR_ENTRY_TYPE).Value = "Credit Card Payment"
        ws.Range(NR_CCPAY_SECTION).EntireRow.Hidden = False

        ' The card: the receiving account. From the paying account's
        ' register that is the linked row's account; from the card's own
        ' register it is this row's account, and the linked row names
        ' the paying account.
        Dim ccAcctID As String, ccPayerID As String
        ccAcctID = ""
        ccPayerID = ""
        If transType = "TransferIn" Then
            ccAcctID = Nz(transRow.Cells(1, tbl.ListColumns("AccountID").Index).Value, "")
            If linkedTransID <> "" Then ccPayerID = GetLinkedAccountID(tbl, linkedTransID)
        ElseIf linkedTransID <> "" Then
            ccAcctID = GetLinkedAccountID(tbl, linkedTransID)
        End If
        If ccAcctID <> "" Then
            ws.Range(NR_CC_ACCOUNT).Value = modFinance.GetAccountName(ccAcctID)
        End If
        ws.Range(NR_CC_AMOUNT_OPTION).Value = "Custom"

        amount = Nz(transRow.Cells(1, tbl.ListColumns("Amount").Index).Value, 0)
        ws.Range(NR_ENTRY_AMOUNT).Value = Abs(amount)
        ws.Range(NR_CC_PAYMENT_AMOUNT).Value = Abs(amount)

        ws.Range(NR_ENTRY_CATEGORY).Value = ""

        ' Edit-mode message (written LAST in this branch; the GoTo
        ' below skips the shared message block further down)
        Dim ccDisplay As String
        ccDisplay = Trim(Nz(ws.Range(NR_CC_ACCOUNT).Value, ""))
        If transType = "TransferIn" Then
            If ccPayerID <> "" Then
                ShowEntryMode ws, "This is the card's side of a credit card payment.  Edit it from " & _
                    modFinance.GetAccountName(ccPayerID) & "'s register.", modFinance.SEV_ERROR
            Else
                ShowEntryMode ws, "This is the card's side of a credit card payment.  Edit it from the paying account's register.", modFinance.SEV_ERROR
            End If
        ElseIf ccDisplay <> "" Then
            ShowEntryMode ws, "Editing CC payment:  " & ccDisplay
        Else
            ShowEntryMode ws, "Editing CC payment."
        End If
        GoTo SetReconStatus
    End If

    ' ---- Detect Loan Payment: split parent with linked TransferIn to loan account ----
    If isSplitParent Then
        Dim hasLoanTransfer As Boolean
        Dim loanTransAcctID As String
        hasLoanTransfer = False

        i = FindLoanSideRow(tbl, transID)
        If i > 0 Then
            loanTransAcctID = Nz(tbl.ListRows(i).Range.Cells(1, tbl.ListColumns("AccountID").Index).Value, "")
            hasLoanTransfer = True
        End If

        If hasLoanTransfer And loanTransAcctID <> "" Then
            ' This is a Loan Payment
            ws.Range(NR_ENTRY_TYPE).Value = "Loan Payment"
            ws.Range(NR_LOANPAY_SECTION).EntireRow.Hidden = False
            ws.Range(NR_LOAN_ACCOUNT).Value = modFinance.GetAccountName(loanTransAcctID)
            ' The payment stays on its own loan whatever the field says, so
            ' the field is read only while a loan payment is shown (the
            ' only time its section shows).
            modFinance.SetRangeLocked ws, NR_LOAN_ACCOUNT, True
            mLoanPaymentMode = True
            mLoanAccountID = loanTransAcctID

            ' Set amount and populate the Split Line Entries
            amount = Nz(transRow.Cells(1, tbl.ListColumns("SplitTotal").Index).Value, 0)
            ws.Range(NR_ENTRY_AMOUNT).Value = Abs(amount)

            ws.Range(NR_ENTRY_CATEGORY).Value = "(Split)"

            PopulateSplitEditor ws, transID, "Charge"
            ShowSplitEditor ws
            SetSplitLineLocks ws, True
            ShowEntryMode ws, _
                "Loan payment posted from its schedule.  You can edit its date, payee, memo " & _
                "and Extra Principal Payment line, or delete the whole payment; its " & _
                "Transaction Type is fixed.", modFinance.SEV_INFO
            GoTo SetReconStatus
        End If
    End If

    ' ---- Standard type detection ----
    Select Case transType
        Case "TransferIn", "TransferOut"
            ws.Range(NR_ENTRY_TYPE).Value = "Transfer"
        Case "Credit", "Deposit"
            ws.Range(NR_ENTRY_TYPE).Value = "Credit"
        Case Else
            ws.Range(NR_ENTRY_TYPE).Value = "Charge"
    End Select

    ' ---- Amount ----
    If isSplitParent Then
        amount = Nz(transRow.Cells(1, tbl.ListColumns("SplitTotal").Index).Value, 0)
    Else
        amount = Nz(transRow.Cells(1, tbl.ListColumns("Amount").Index).Value, 0)
    End If
    ws.Range(NR_ENTRY_AMOUNT).Value = Abs(amount)

    ' ---- Category ----
    If isSplitParent Then
        ws.Range(NR_ENTRY_CATEGORY).Value = "(Split)"
    ElseIf transType = "TransferOut" Or transType = "TransferIn" Then
        ws.Range(NR_ENTRY_CATEGORY).Value = ""
        ' Payee is auto-generated; blank the visible value.
        ' CF rule handles disabled appearance.
        ws.Range(NR_ENTRY_PAYEE).Value = ""
    Else
        Dim catCache As Object
        Set catCache = BuildCategoryCache()
        Dim catID As String
        catID = Nz(transRow.Cells(1, tbl.ListColumns("CategoryID").Index).Value, "")
        If catID <> "" And catCache.Exists(catID) Then
            ws.Range(NR_ENTRY_CATEGORY).Value = catCache(catID)
        Else
            ws.Range(NR_ENTRY_CATEGORY).Value = ""
        End If
    End If

    ' ---- Transfer: show section + populate destination ----
    If transType = "TransferOut" And linkedTransID <> "" Then
        Dim destAcctID As String
        destAcctID = GetLinkedAccountID(tbl, linkedTransID)
        If destAcctID <> "" Then
            ws.Range(NR_ENTRY_DEST).Value = modFinance.GetAccountName(destAcctID)
        End If
        ws.Range(NR_TRANSFER_SECTION).EntireRow.Hidden = False

    ElseIf transType = "TransferIn" And linkedTransID <> "" Then
        Dim srcAcctID As String
        srcAcctID = GetLinkedAccountID(tbl, linkedTransID)
        If srcAcctID <> "" Then
            ws.Range(NR_ENTRY_DEST).Value = modFinance.GetAccountName(srcAcctID)
        End If
        ws.Range(NR_TRANSFER_SECTION).EntireRow.Hidden = False
        ' The principal entry of a loan or HELOC payment is the payment's
        ' own row on the loan's register: it is edited from the paying
        ' account, and deleting it deletes the whole payment.
        If srcAcctID <> "" And _
           Nz(transRow.Cells(1, tbl.ListColumns("CategoryID").Index).Value, "") = CAT_LOAN_PRINCIPAL Then
            ShowEntryMode ws, "This is the principal part of a payment from " & _
                modFinance.GetAccountName(srcAcctID) & ".  Edit it from " & _
                modFinance.GetAccountName(srcAcctID) & "'s register; Delete removes the whole payment.", _
                modFinance.SEV_ERROR
        Else
            ShowEntryMode ws, "This is the receiving side of a transfer.  Edit from the sending account.", modFinance.SEV_ERROR
        End If
    End If

    ' ---- Split: populate editor and show (non-loan splits) ----
    If isSplitParent Then
        PopulateSplitEditor ws, transID, transType
        ShowSplitEditor ws
    End If

     ' ---- Edit mode message ----
     If Nz(ws.Range(NR_ENTRY_MODE).Value, "") = "" Then
         Dim editPayee As String
         editPayee = Nz(ws.Range(NR_ENTRY_PAYEE).Value, "")
         If editPayee <> "" Then
             ShowEntryMode ws, "Editing:  " & editPayee
         Else
             ShowEntryMode ws, "Editing transaction."
         End If
     End If

SetReconStatus:
    ' ---- Reconciled status ----
    If modFinance.IsYesOrTrue(transRow.Cells(1, tbl.ListColumns("IsReconciled").Index).Value) Then
        ws.Range(NR_ENTRY_RECON).Value = "Reconciled"
    Else
        ws.Range(NR_ENTRY_RECON).Value = "Unreconciled"
    End If

     ' ---- Recurring section: box defaults unchecked.  Section is visible
     '      for Charge/Credit/Transfer-out edits where "make this recurring"
     '      is a reasonable user intent.  Hidden for CC Payment, Loan
     '      Payment, and TransferIn (receiving side of a transfer) where
     '      recurring schedules are managed elsewhere.
     ws.Range(NR_ENTRY_RECUR).Value = False

     Dim entryTypeForRecur As String
     entryTypeForRecur = Nz(ws.Range(NR_ENTRY_TYPE).Value, "")
    ' Kind-lock baseline for the reconciled-edit policy: the type this
    ' transaction was loaded as.
    mLoadedEntryType = Nz(ws.Range(NR_ENTRY_TYPE).Value, "Charge")
    mShownEntryType = mLoadedEntryType

     Dim hideRecurForEdit As Boolean
     hideRecurForEdit = (entryTypeForRecur = "Credit Card Payment") Or _
                        (entryTypeForRecur = "Loan Payment") Or _
                        (transType = "TransferIn")
     ws.Range(NR_RECUR_SECTION).EntireRow.Hidden = hideRecurForEdit

    ApplyPayeeCategoryLocks ws, entryTypeForRecur
    modFinance.ReprotectSheet ws
    formLoaded = True

CleanExit:
    ' The form's rows are set: whether it stays frozen above the list is
    ' decided for the window, and a loaded form that scrolls with the list
    ' is brought into view.
    mFormLoading = False
    modView.FitFreezeToWindow ws
    If formLoaded Then modView.ShowLoadedForm ws
    Application.EnableEvents = eventsWereOn
    Exit Sub

ErrorHandler:
    errNum = Err.Number
    errDesc = Err.description
    On Error Resume Next
    mFormLoading = False
    modFinance.ReprotectSheet ws
    ' Nothing stays half loaded: the form is emptied, so a Save after this
    ' is a new entry and never an edit of the entry that did not load.
    ClearEntryForm
    Application.EnableEvents = eventsWereOn
    Debug.Print "PopulateEntryForm error: " & errNum & " - " & errDesc
    MsgBox "This transaction couldn't be loaded because of an unexpected error (" & _
           modFinance.ErrorDetail(errNum, errDesc) & "). Please try again.", vbCritical, "Account Register"
End Sub

' ============================================================
' SAVE ENTRY FORM - Main Router
' ============================================================

Public Sub SaveEntryForm()
    Dim ws As Worksheet
    Dim entryType As String
    Dim transID As String
    Dim isNew As Boolean
    Dim success As Boolean
    Dim errNum As Long
    Dim errDesc As String
    Dim refusal As String
    Dim entryDepth As Long, entryEvents As Boolean
    Dim entrySaved As Boolean
    Dim writeBegun As Boolean

    On Error GoTo ErrorHandler
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents
    entrySaved = False
    writeBegun = False

    Set ws = ThisWorkbook.Worksheets(modFinance.SH_ACCOUNT_REGISTER)
    ShowEntryMode ws, ""

    ' Validate account
    mCurrentAccountID = GetCurrentAccountID(ws)
    If mCurrentAccountID = "" Then
        MsgBox "Please select an account first.", vbExclamation, "Save"
        Exit Sub
    End If
    mCurrentAccountClass = GetAccountClass(mCurrentAccountID)

    ' Basic validation
    If Not IsDate(ws.Range(NR_ENTRY_DATE).Value) Then
        MsgBox "Please enter a valid date.", vbExclamation, "Save"
        Exit Sub
    End If

    entryType = Nz(ws.Range(NR_ENTRY_TYPE).Value, "Charge")
    transID = Nz(ws.Range(NR_SELECTED_ID).Value, "")
    isNew = (transID = "")

    ' A saved transaction whose loaded type, split lines and loan account
    ' the macros no longer know (they were reset) is not saved.
    refusal = MemoryLostRefusal(ws)
    If refusal <> "" Then
        MsgBox refusal, vbExclamation, "Save"
        Exit Sub
    End If
    SyncSplitModeToRows ws

    ' Loan payments are posted only from the scheduled series the Loan
    ' Wizard creates; this form shows an existing loan payment for
    ' viewing and deletion. A new Loan Payment entry, or a change of an
    ' existing transaction's kind to Loan Payment, is refused before
    ' anything is written. The loaded kind is the baseline the loader
    ' placed, the same one the reconciled kind lock reads.
    If entryType = "Loan Payment" Then
        If isNew Or mLoadedEntryType <> "Loan Payment" Then
            MsgBox "Loan payments are posted from the scheduled series the Loan Wizard creates. " & _
                   "Open Schedule & Pay Bills and post the loan payment there.", _
                   vbExclamation, "Save"
            Exit Sub
        End If
    End If

    ' Transaction Type is fixed once an entry is saved, except that a
    ' Charge and a Credit may be swapped. Each type is written in its own
    ' shape (a transfer's two sides, a card payment's memo tag, a loan
    ' payment's lines and principal entry), and re-saving an entry under
    ' another type's writer would leave the old shape half-converted:
    ' a receiving side with no sender, a payee with no partner row, a
    ' principal entry rewritten or stranded. Refused before anything is
    ' written. The baseline is the type the loader placed when the entry
    ' was opened.
    If Not isNew And mLoadedEntryType <> "" And entryType <> mLoadedEntryType Then
        Dim typeSwapOK As Boolean
        typeSwapOK = (mLoadedEntryType = "Charge" Or mLoadedEntryType = "Credit") And _
                     (entryType = "Charge" Or entryType = "Credit")
        If Not typeSwapOK Then
            ' A reconciled entry cannot be deleted either, so it is not offered.
            Dim typeLockTail As String
            If IsTransactionReconciled(transID) Then
                typeLockTail = "Click Cancel."
            Else
                typeLockTail = "Click Cancel, or delete it and enter the new one."
            End If
            Select Case mLoadedEntryType
                Case "Loan Payment"
                    MsgBox "This is a loan payment posted from its schedule; its Transaction Type " & _
                           "can't be changed. You can edit its date, payee, memo and Extra Principal " & _
                           "Payment line, or delete the whole payment.", vbExclamation, "Save"
                Case "Transfer", "Credit Card Payment"
                    MsgBox "This entry is a " & mLoadedEntryType & "; its Transaction Type can't be " & _
                           "changed. " & typeLockTail, vbExclamation, "Save"
                Case Else
                    MsgBox "This entry is a " & mLoadedEntryType & "; it can't become a " & entryType & _
                           ". " & typeLockTail, vbExclamation, "Save"
            End Select
            Exit Sub
        End If
    End If

    ' Payee required for everything except Transfer.
    ' Transfers auto-generate PayeeName from destination account at save.
    If entryType <> "Transfer" Then
        If Trim(Nz(ws.Range(NR_ENTRY_PAYEE).Value, "")) = "" Then
            MsgBox "Please enter a payee.", vbExclamation, "Save"
            Exit Sub
        End If
    End If

    ' Every number box must hold a number before anything is read from it
    If EntryAmountsNotNumbers(ws, entryType) Then Exit Sub

    ' Amount validation - not required for split parents in edit mode
    If Not mSplitMode And entryType <> "Credit Card Payment" Then
        If CDbl(Nz(ws.Range(NR_ENTRY_AMOUNT).Value, 0)) = 0 Then
            MsgBox "Please enter a valid amount.", vbExclamation, "Save"
            Exit Sub
        End If
    End If

    ' Make Recurring: what would stop the schedule from being made is
    ' refused here, before the entry is saved and before any question.
    If MakeRecurringRefused(ws, entryType) Then Exit Sub

    ' HELOC draw guard: a NEW Charge to a HELOC, Transfer out of it or card
    ' payment made from it increases what is owed. In the repayment phase this
    ' is hard-blocked (no new draws); in the draw phase it soft-warns over the
    ' credit limit. Edits are skipped (the balance already reflects the
    ' existing amount). NR_ENTRY_AMOUNT holds the total for split charges too;
    ' a card payment's amount is its Payment Amount, or the form's Amount when
    ' that is empty, as its save takes it.
    If isNew And (entryType = "Charge" Or entryType = "Transfer" Or entryType = "Credit Card Payment") Then
        Dim drawAmt As Double
        drawAmt = 0
        If entryType = "Credit Card Payment" Then
            If IsNumeric(ws.Range(NR_CC_PAYMENT_AMOUNT).Value) Then
                drawAmt = CDbl(Nz(ws.Range(NR_CC_PAYMENT_AMOUNT).Value, 0))
            End If
            If drawAmt <= 0 Then
                If IsNumeric(ws.Range(NR_ENTRY_AMOUNT).Value) Then
                    drawAmt = CDbl(Nz(ws.Range(NR_ENTRY_AMOUNT).Value, 0))
                End If
            End If
        ElseIf IsNumeric(ws.Range(NR_ENTRY_AMOUNT).Value) Then
            drawAmt = CDbl(ws.Range(NR_ENTRY_AMOUNT).Value)
        End If
        If Not ConfirmHELOCDraw(mCurrentAccountID, drawAmt) Then Exit Sub
    End If

    ' Reconciled kind lock (choke point). While a transaction is
    ' reconciled its KIND may not change: re-routing an edit to a
    ' different writer (for example Charge to Credit Card Payment)
    ' would rebuild the record under that writer's conventions and
    ' corrupt the reconciled ledger. The baseline is the entry type
    ' the loader placed when the transaction was opened for edit;
    ' each writer separately locks the amount while reconciled.
    If Not isNew Then
        If IsTransactionReconciled(transID) Then
            If entryType <> mLoadedEntryType Then
                MsgBox "This transaction is reconciled: its type is locked" & vbCrLf & _
                       "(" & mLoadedEntryType & "). Click Cancel and double-click the" & vbCrLf & _
                       "entry again to edit its other fields.", vbExclamation, "Save"
                Exit Sub
            End If
        End If
    End If

    ' A loan payment's principal entry on the loan account must be there
    ' for the save to keep the loan's register in step with the payment.
    ' Without it the lines would be rewritten and the loan side silently
    ' left as it was; refused before anything is written.
    If Not isNew And mLoadedEntryType = "Loan Payment" Then
        Dim tblCheck As ListObject
        Set tblCheck = modFinance.GetTable(modFinance.TBL_TRANSACTIONS)
        If Not tblCheck Is Nothing Then
            If FindLoanSideRow(tblCheck, transID) = 0 Then
                Debug.Print "SaveEntryForm: loan-side principal row for " & transID & " not found; save refused."
                MsgBox "This loan payment's principal entry on " & _
                       Trim(Nz(ws.Range(NR_LOAN_ACCOUNT).Value, "the loan")) & _
                       " could not be found, so the payment can't be edited; nothing was changed. " & _
                       "Delete the payment and post it again from Schedule & Pay Bills.", _
                       vbExclamation, "Save"
                Exit Sub
            End If
        End If
    End If

    ' Reconciled loan-side principal (choke point). A loan payment writes
    ' its principal to a row on the loan account; once the loan's own
    ' statement has reconciled that row, its amount may not change. Every
    ' save path that could rewrite it passes here: the split writer
    ' re-derives it from the principal lines, and a change of type away
    ' from Loan Payment would rewrite or strand it. Only a transaction
    ' loaded as a loan payment has such a row.
    If Not isNew And mLoadedEntryType = "Loan Payment" Then
        Dim reconLoanName As String
        If LoanSidePrincipalLocked(ws, transID, (entryType <> "Loan Payment"), _
                                   reconLoanName) Then
            MsgBox "This payment's principal is reconciled on the " & reconLoanName & _
                   " statement, so the principal lines can't change. You can still " & _
                   "change the other lines, the memo and the payee.", vbExclamation, "Save"
            Exit Sub
        End If
    End If

    ' The closed-account, archived-date and payday questions are asked by
    ' each saver once its own refusals have passed (SaveQuestionsAnswered),
    ' so a save refused for a missing field never asks them first.

    ' The other account a transfer or a card payment reaches, noted for the
    ' forecast check after the save (the form is cleared by then).
    Dim otherAcctID As String
    otherAcctID = ""
    Select Case entryType
        Case "Transfer"
            otherAcctID = GetAccountIDByName(Trim(Nz(ws.Range(NR_ENTRY_DEST).Value, "")))
        Case "Credit Card Payment"
            otherAcctID = GetAccountIDByName(Trim(Nz(ws.Range(NR_CC_ACCOUNT).Value, "")))
    End Select

    modFinance.BeginBatch

    ' Route to handler
    ' writeBegun: the saver has started writing what it cannot take back
    ' (an edit, or a new single entry), so a failure from then on leaves
    ' the entry partly saved
    Select Case entryType
        Case "Credit Card Payment"
            success = SaveCCPaymentTransaction(ws, transID, isNew, writeBegun)
        Case "Loan Payment"
            success = SaveLoanPaymentTransaction(ws, transID, isNew, entrySaved, writeBegun)
        Case "Transfer"
            success = SaveTransferTransaction(ws, transID, isNew, writeBegun)
        Case Else
            If mSplitMode Then
                success = SaveSplitTransaction(ws, transID, isNew, entrySaved, writeBegun)
            Else
                success = SaveRegularTransaction(ws, transID, isNew, writeBegun)
            End If
    End Select

    ' The entry is in the register from here on
    entrySaved = success
    If success Then
        ' Make Recurring (never for a card or loan payment: those are
        ' scheduled from Account Manager and Schedule & Pay Bills)
        If modFinance.IsYesOrTrue(ws.Range(NR_ENTRY_RECUR).Value) Then
            Select Case Nz(ws.Range(NR_ENTRY_TYPE).Value, "Charge")
                Case "Credit Card Payment", "Loan Payment"
                    Debug.Print "SaveEntryForm: Make Recurring ignored for a " & _
                                Nz(ws.Range(NR_ENTRY_TYPE).Value, "") & "."
                Case Else
                    CreateScheduledFromTransaction ws
            End Select
        End If

        ' Capture mode message (and its severity) before clear wipes it
        Dim successMsg As String, successSev As Long
        successMsg = Nz(ws.Range(NR_ENTRY_MODE).Value, "")
        successSev = ReadEntryModeSev(ws)

        ' The form clears, the register is drawn again and the success
        ' message comes back; a failure there leaves the save as made.
        ShowRegisterAfterChange ws, successMsg, successSev
    End If

    modFinance.EndBatch

    ' Cash flow refresh (outside batch so formulas recalculate), when the
    ' forecast account is either side of the entry
    If success Then
        If modCashFlow.ShouldRefreshForecast(mCurrentAccountID, otherAcctID) Then
            modCashFlow.RefreshCashFlowForecast
        End If
    End If

    ' Deferred debt plan refresh
    If mDeferDebtRefresh Then
        mDeferDebtRefresh = False
        If modDebtPlan.IsAccountInDebtPlan(mDeferDebtAccountID) Then
            modDebtPlan.RefreshDebtPlan
        End If
        mDeferDebtAccountID = ""
        ' Ensure we're back on Account Register
        ThisWorkbook.Worksheets(modFinance.SH_ACCOUNT_REGISTER).Activate
    End If

    Exit Sub

ErrorHandler:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "SaveEntryForm", errNum, errDesc, entryDepth, entryEvents, _
                                ThisWorkbook.Worksheets(modFinance.SH_ACCOUNT_REGISTER)
    If entrySaved Then
        MsgBox "This transaction was saved, but an unexpected error (" & _
               modFinance.ErrorDetail(errNum, errDesc) & ") stopped what follows the save. " & _
               "Check the register before saving it again.", vbExclamation, "Save"
    ElseIf writeBegun Then
        MsgBox "This transaction was only partly saved because of an unexpected error (" & _
               modFinance.ErrorDetail(errNum, errDesc) & "). " & _
               "Check it in the register before saving it again.", vbExclamation, "Save"
    Else
        MsgBox "This transaction couldn't be saved because of an unexpected error (" & _
               modFinance.ErrorDetail(errNum, errDesc) & "). Please try again.", vbCritical, "Save"
    End If

End Sub

' ------------------------------------------------------------
' SaveQuestionsAnswered - the questions a save asks once every refusal
' has passed, in this order: a new entry in a closed account; a date in
' the period the last Periodic Rollover archived (a new entry, or an edit
' that moves the date there); and, for Make Recurring on a frequency that
' has paydays, a Next Due Date that is not one of them. Each saver calls
' it after its last refusal and its own questions about the entry's shape,
' before its first write; an edit's reconciled question
' (ReconciledChangeConfirmed) still comes last. False when the first or
' second is answered No; the payday question only changes the form's
' Next Due Date.
' ------------------------------------------------------------
Private Function SaveQuestionsAnswered(ws As Worksheet, ByVal transID As String, _
                                       ByVal isNew As Boolean) As Boolean
    Dim formDate As Date
    Dim storedDate As Variant

    SaveQuestionsAnswered = False

    If isNew Then
        If modFinance.AccountOpenState(mCurrentAccountID) = "CLOSED" Then
            If MsgBox(modFinance.GetAccountName(mCurrentAccountID) & " is closed. Record this " & _
                      "entry in it anyway?", vbYesNo + vbExclamation + vbDefaultButton2, _
                      "Save") = vbNo Then Exit Function
        End If
    End If

    formDate = CDate(ws.Range(NR_ENTRY_DATE).Value)
    storedDate = Empty
    If Not isNew Then storedDate = StoredTransDate(transID)
    If IsEmpty(storedDate) Then
        If Not modRollover.ArchivedDateConfirmed(formDate, "Save") Then Exit Function
    ElseIf Int(CDate(storedDate)) <> Int(formDate) Then
        If Not modRollover.ArchivedDateConfirmed(formDate, "Save") Then Exit Function
    End If

    OfferRecurringPayday ws, Nz(ws.Range(NR_ENTRY_TYPE).Value, "Charge")
    SaveQuestionsAnswered = True
End Function

' StoredTransDate - the date a saved transaction holds in the register,
' or Empty when it is not found or holds no date.
Private Function StoredTransDate(ByVal transID As String) As Variant
    Dim tbl As ListObject
    Dim r As Long, c As Long
    Dim v As Variant
    StoredTransDate = Empty
    If Len(transID) = 0 Then Exit Function
    Set tbl = modFinance.GetTable(modFinance.TBL_TRANSACTIONS)
    If tbl Is Nothing Then Exit Function
    r = modFinance.FindTableRow(tbl, "TransID", transID)
    If r = 0 Then Exit Function
    c = modFinance.TableColumnNumber(tbl, "TransDate")
    If c = 0 Then Exit Function
    v = tbl.DataBodyRange.Cells(r, c).Value
    If IsDate(v) Then StoredTransDate = CDate(v)
End Function

' ------------------------------------------------------------
' EntryAmountsNotNumbers - the form's number boxes must hold numbers: the
' Amount, a card payment's Payment Amount, and the split line amounts while
' the form shows split lines. A blank box is left to the save, which says
' what a blank means for it. Tells the user about the first box that holds
' anything else (e.g. letters typed in it) and returns True; the save is
' then abandoned before anything is written.
' ------------------------------------------------------------
Private Function EntryAmountsNotNumbers(ws As Worksheet, ByVal entryType As String) As Boolean
    EntryAmountsNotNumbers = False
    If modFinance.NotANumber(ws.Range(NR_ENTRY_AMOUNT).Value) Then
        MsgBox "Amount must be a number.", vbExclamation, "Save"
        EntryAmountsNotNumbers = True
        Exit Function
    End If
    If entryType = "Credit Card Payment" Then
        If modFinance.NotANumber(ws.Range(NR_CC_PAYMENT_AMOUNT).Value) Then
            MsgBox "Payment Amount must be a number.", vbExclamation, "Save"
            EntryAmountsNotNumbers = True
            Exit Function
        End If
    End If
    If Not mSplitMode Then Exit Function

    Dim rngAmt As Range, i As Long
    Set rngAmt = ws.Range(NR_SPLIT_AMTS)
    For i = 1 To MAX_SPLIT_LINES
        If modFinance.NotANumber(rngAmt.Cells(SplitRangeRow(i), 1).Value) Then
            MsgBox "Split line " & i & " Amount must be a number.", vbExclamation, "Save"
            EntryAmountsNotNumbers = True
            Exit Function
        End If
    Next i
End Function

Private Function ConfirmHELOCDraw(ByVal accountID As String, ByVal drawAmt As Double) As Boolean
    ' HELOC draw guard. Returns True to proceed, False to block/cancel.
    '  - Repayment phase: HARD block -- no new draws once repayment has begun.
    '    (Payments are unaffected: this guard only runs for a Charge, a Transfer
    '    out or a card payment made from the HELOC, never for a Credit or an
    '    incoming transfer.)
    '  - Draw phase: soft credit-limit warning -- proceed unless the user cancels
    '    an over-limit draw. HELOCs with no limit / non-positive draws pass through.
    '  - Non-HELOC accounts always pass through.
    ConfirmHELOCDraw = True

    Dim tbl As ListObject, i As Long
    Dim isHeloc As Boolean, creditLimit As Double, phase As String
    Set tbl = modFinance.GetTable(modFinance.TBL_LOAN)
    If tbl Is Nothing Then Exit Function
    For i = 1 To tbl.ListRows.count
        With tbl.ListRows(i).Range
            If CStr(modFinance.Nz(.Cells(1, tbl.ListColumns("AccountID").Index).Value, "")) = accountID Then
                isHeloc = (UCase(Trim(CStr(modFinance.Nz(.Cells(1, _
                    tbl.ListColumns("LoanType").Index).Value, "")))) = "HELOC")
                creditLimit = CDbl(modFinance.Nz(.Cells(1, _
                    tbl.ListColumns("CreditLimit").Index).Value, 0))
                phase = CStr(modFinance.Nz(.Cells(1, _
                    tbl.ListColumns("HELOCPhase").Index).Value, ""))
                Exit For
            End If
        End With
    Next i
    If Not isHeloc Then Exit Function

    ' Hard block once the HELOC has entered repayment.
    If phase = "Repayment" Then
        MsgBox "This HELOC is in its repayment period, so no new draws can be " & _
               "recorded against it. You can still record payments toward the " & _
               "balance (use a Credit, or a transfer from another account).", _
               vbExclamation, "HELOC Repayment Period"
        ConfirmHELOCDraw = False
        Exit Function
    End If

    ' Draw period: soft credit-limit warning.
    If drawAmt <= 0 Then Exit Function
    If creditLimit <= 0 Then Exit Function

    Dim currentOwed As Double, projected As Double
    currentOwed = modFinance.GetAccountBalance(accountID)   ' liability: positive = owed
    projected = currentOwed + drawAmt
    If projected <= creditLimit Then Exit Function           ' within the limit

    Dim msg As String
    msg = "This draw of " & modFinance.FormatMoney(drawAmt) & " would bring the " & _
          "balance to " & modFinance.FormatMoney(projected) & ", over the credit " & _
          "limit of " & modFinance.FormatMoney(creditLimit) & " (" & _
          modFinance.FormatMoney(projected - creditLimit) & " over)." & vbCrLf & vbCrLf & _
          "Record it anyway?"
    ConfirmHELOCDraw = (MsgBox(msg, vbExclamation + vbYesNo + vbDefaultButton2, _
                              "HELOC Credit Limit") = vbYes)
End Function

' ============================================================
' SAVE: Regular Charge/Credit
' ============================================================

Private Function SaveRegularTransaction(ws As Worksheet, _
                                         transID As String, _
                                         isNew As Boolean, _
                                         ByRef writeBegun As Boolean) As Boolean
    Dim tbl As ListObject
    Dim transType As String
    Dim categoryID As String
    Dim catName As String
    Dim amount As Double
    Dim i As Long

    SaveRegularTransaction = False

    On Error Resume Next
    Set tbl = ThisWorkbook.Worksheets(modFinance.SH_TRANSACTIONS) _
              .ListObjects(modFinance.TBL_TRANSACTIONS)
    On Error GoTo 0
    If tbl Is Nothing Then Exit Function

    catName = Trim(Nz(ws.Range(NR_ENTRY_CATEGORY).Value, ""))
    If catName = "" Or catName = "(Split)" Then
        MsgBox "Please select a category.", vbExclamation, "Save"
        Exit Function
    End If
    categoryID = GetCategoryIDByName(catName)
    If categoryID = "" Then
        MsgBox "Please select a valid category.", vbExclamation, "Save"
        Exit Function
    End If

    amount = CDbl(ws.Range(NR_ENTRY_AMOUNT).Value)

    If Nz(ws.Range(NR_ENTRY_TYPE).Value, "Charge") = "Credit" Then
        transType = "Credit"
    Else
        transType = "Charge"
    End If

    If isNew Then
        ' The save's questions (closed account, archived date, payday),
        ' asked once every refusal has passed.
        If Not SaveQuestionsAnswered(ws, transID, True) Then Exit Function

        transID = modFinance.GetNextTransactionID()

        Dim newRow As ListRow
        Set newRow = tbl.ListRows.Add
        writeBegun = True
        With newRow.Range
            .Cells(1, tbl.ListColumns("TransID").Index).Value = transID
            .Cells(1, tbl.ListColumns("ParentTransID").Index).Value = ""
            .Cells(1, tbl.ListColumns("TransDate").Index).Value = CDate(ws.Range(NR_ENTRY_DATE).Value)
            .Cells(1, tbl.ListColumns("AccountID").Index).Value = mCurrentAccountID
            .Cells(1, tbl.ListColumns("PayeeName").Index).Value = FormPayee(ws)
            .Cells(1, tbl.ListColumns("Amount").Index).Value = modFinance.AsMoney(amount)
            .Cells(1, tbl.ListColumns("TransType").Index).Value = transType
            .Cells(1, tbl.ListColumns("CategoryID").Index).Value = categoryID
            .Cells(1, tbl.ListColumns("LinkedTransID").Index).Value = ""
            .Cells(1, tbl.ListColumns("CheckNumber").Index).Value = Nz(ws.Range(NR_ENTRY_CHECKNUM).Value, "")
            .Cells(1, tbl.ListColumns("Memo").Index).Value = FormMemo(ws)
            .Cells(1, tbl.ListColumns("IsReconciled").Index).Value = False
            .Cells(1, tbl.ListColumns("ReconciledDate").Index).Value = ""
            .Cells(1, tbl.ListColumns("IsSplitParent").Index).Value = False
            .Cells(1, tbl.ListColumns("SplitTotal").Index).Value = ""
        End With

        modFinance.UnprotectSheet ws
        ShowEntryMode ws, "Transaction saved.", modFinance.SEV_SUCCESS
        modFinance.ReprotectSheet ws
    Else

        ' The row must still be there: a missing row would otherwise be
        ' reported as updated.
        i = FindTransactionRow(tbl, transID)
        If i = 0 Then
            Debug.Print "SaveRegularTransaction: no row for TransID " & transID
            MsgBox "This transaction could not be located in the register data. " & _
                   "Nothing was changed. Refresh the grid and try again.", _
                   vbExclamation, "Save"
            Exit Function
        End If

        If i > 0 Then
            If modFinance.IsYesOrTrue(tbl.ListRows(i).Range.Cells(1, _
                   tbl.ListColumns("IsSplitParent").Index).Value) Then
                modFinance.UnprotectSheet ws
                ShowEntryMode ws, _
                    "This is a split transaction.  Click the Split button to show " & _
                    "its split lines, then Save.", modFinance.SEV_ERROR
                modFinance.ReprotectSheet ws
                Exit Function
            End If

            ' Reconciled field lock: cleared totals key on the signed
            ' amount, so Amount and TransType are locked while the
            ' transaction is reconciled. Every other field (date,
            ' payee, category, check number, memo) remains editable.
            If modFinance.IsYesOrTrue(tbl.ListRows(i).Range.Cells(1, _
                   tbl.ListColumns("IsReconciled").Index).Value) Then
                Dim storedAmt As Double, storedType As String
                storedAmt = modFinance.AsMoney(Nz(tbl.ListRows(i).Range.Cells(1, _
                    tbl.ListColumns("Amount").Index).Value, 0))
                storedType = Nz(tbl.ListRows(i).Range.Cells(1, _
                    tbl.ListColumns("TransType").Index).Value, "")
                If modFinance.AsMoney(amount) <> storedAmt Or transType <> storedType Then
                    MsgBox "This transaction is reconciled: its amount and type" & vbCrLf & _
                           "are locked at " & Format(storedAmt, "#,##0.00") & " (" & storedType & ")." & vbCrLf & _
                           "Other fields may still be edited. Restore the amount" & vbCrLf & _
                           "and type to save your changes.", vbExclamation, "Save"
                    Exit Function
                End If
            End If

            ' The save's questions (closed account, archived date, payday),
            ' asked once every refusal has passed.
            If Not SaveQuestionsAnswered(ws, transID, False) Then Exit Function

            ' Asked last, after every refusal: a reconciled entry whose
            ' date, payee or category is changing.
            Dim ownRecon As Boolean, ownChanged As Boolean
            ownRecon = modFinance.IsYesOrTrue(tbl.ListRows(i).Range.Cells(1, _
                tbl.ListColumns("IsReconciled").Index).Value)
            ownChanged = StoredDateDiffers(tbl.ListRows(i).Range.Cells(1, _
                tbl.ListColumns("TransDate").Index).Value, CDate(ws.Range(NR_ENTRY_DATE).Value))
            If StoredTextDiffers(tbl.ListRows(i).Range.Cells(1, _
                tbl.ListColumns("PayeeName").Index).Value, FormPayee(ws)) Then ownChanged = True
            If StoredTextDiffers(tbl.ListRows(i).Range.Cells(1, _
                tbl.ListColumns("CategoryID").Index).Value, categoryID) Then ownChanged = True
            If Not ReconciledChangeConfirmed(ownRecon, ownChanged, False, False, "") Then Exit Function

            writeBegun = True
            With tbl.ListRows(i).Range
                .Cells(1, tbl.ListColumns("TransDate").Index).Value = CDate(ws.Range(NR_ENTRY_DATE).Value)
                .Cells(1, tbl.ListColumns("PayeeName").Index).Value = FormPayee(ws)
                .Cells(1, tbl.ListColumns("Amount").Index).Value = modFinance.AsMoney(amount)
                .Cells(1, tbl.ListColumns("TransType").Index).Value = transType
                .Cells(1, tbl.ListColumns("CategoryID").Index).Value = categoryID
                .Cells(1, tbl.ListColumns("CheckNumber").Index).Value = Nz(ws.Range(NR_ENTRY_CHECKNUM).Value, "")
                .Cells(1, tbl.ListColumns("Memo").Index).Value = FormMemo(ws)
            End With
        End If

        modFinance.UnprotectSheet ws
        ShowEntryMode ws, "Transaction updated.", modFinance.SEV_SUCCESS
        modFinance.ReprotectSheet ws
    End If

    SaveRegularTransaction = True
End Function

' ============================================================
' SAVE: Transfer (TransferOut + TransferIn pair)
' ============================================================
' Edit-branch hardening: a primary-row lookup miss now aborts
' with a visible error and returns False (previously it no-oped
' both update loops and still reported "Transfer updated.").
' If the stored LinkedTransID does not resolve, the partner is
' located by reciprocal link (LinkedTransID = this TransID,
' TransType = "TransferIn"); if it still cannot be found, the
' user is warned that only the sending side changed.

Private Function SaveTransferTransaction(ws As Worksheet, _
                                          transID As String, _
                                          isNew As Boolean, _
                                          ByRef writeBegun As Boolean) As Boolean
    Dim tbl As ListObject
    Dim amount As Double
    Dim destAccountName As String
    Dim destAccountID As String
    Dim sourceAccountName As String
    Dim i As Long

    SaveTransferTransaction = False

    On Error Resume Next
    Set tbl = ThisWorkbook.Worksheets(modFinance.SH_TRANSACTIONS) _
              .ListObjects(modFinance.TBL_TRANSACTIONS)
    On Error GoTo 0
    If tbl Is Nothing Then Exit Function

    destAccountName = Trim(Nz(ws.Range(NR_ENTRY_DEST).Value, ""))
    If destAccountName = "" Then
        MsgBox "Please select a destination account.", vbExclamation, "Save"
        Exit Function
    End If
    destAccountID = GetAccountIDByName(destAccountName)
    If destAccountID = "" Then
        MsgBox "That destination account could not be found.", vbExclamation, "Save"
        Exit Function
    End If
    If destAccountID = mCurrentAccountID Then
        MsgBox "Cannot transfer to the same account.", vbExclamation, "Save"
        Exit Function
    End If

    amount = CDbl(ws.Range(NR_ENTRY_AMOUNT).Value)
    sourceAccountName = Nz(ws.Range(NR_ACCT).Value, "")

    If isNew Then
        ' The save's questions (closed account, archived date, payday),
        ' asked once every refusal has passed.
        If Not SaveQuestionsAnswered(ws, transID, True) Then Exit Function

        Dim srcTransID As String, dstTransID As String
        srcTransID = modFinance.GetNextTransactionID()
        Dim idNum As Long
        idNum = CLng(Replace(srcTransID, "TXN-", "")) + 1
        dstTransID = "TXN-" & Format(idNum, "000000")
        modFinance.NoteIDIssued "TXN-", idNum

        ' From here a failure takes out both rows this save added
        Dim pairIDs As Collection
        Set pairIDs = New Collection
        On Error GoTo NewPairFail
        Dim srcRow As ListRow
        Set srcRow = tbl.ListRows.Add
        With srcRow.Range
            .Cells(1, tbl.ListColumns("TransID").Index).Value = srcTransID
            pairIDs.Add srcTransID
            .Cells(1, tbl.ListColumns("ParentTransID").Index).Value = ""
            .Cells(1, tbl.ListColumns("TransDate").Index).Value = CDate(ws.Range(NR_ENTRY_DATE).Value)
            .Cells(1, tbl.ListColumns("AccountID").Index).Value = mCurrentAccountID
            .Cells(1, tbl.ListColumns("PayeeName").Index).Value = destAccountName
            .Cells(1, tbl.ListColumns("Amount").Index).Value = modFinance.AsMoney(amount)
            .Cells(1, tbl.ListColumns("TransType").Index).Value = "TransferOut"
            .Cells(1, tbl.ListColumns("CategoryID").Index).Value = ""
            .Cells(1, tbl.ListColumns("LinkedTransID").Index).Value = dstTransID
            .Cells(1, tbl.ListColumns("CheckNumber").Index).Value = Nz(ws.Range(NR_ENTRY_CHECKNUM).Value, "")
            .Cells(1, tbl.ListColumns("Memo").Index).Value = FormMemo(ws)
            .Cells(1, tbl.ListColumns("IsReconciled").Index).Value = False
            .Cells(1, tbl.ListColumns("ReconciledDate").Index).Value = ""
            .Cells(1, tbl.ListColumns("IsSplitParent").Index).Value = False
            .Cells(1, tbl.ListColumns("SplitTotal").Index).Value = ""
        End With

        Dim dstRow As ListRow
        Set dstRow = tbl.ListRows.Add
        With dstRow.Range
            .Cells(1, tbl.ListColumns("TransID").Index).Value = dstTransID
            pairIDs.Add dstTransID
            .Cells(1, tbl.ListColumns("ParentTransID").Index).Value = ""
            .Cells(1, tbl.ListColumns("TransDate").Index).Value = CDate(ws.Range(NR_ENTRY_DATE).Value)
            .Cells(1, tbl.ListColumns("AccountID").Index).Value = destAccountID
            .Cells(1, tbl.ListColumns("PayeeName").Index).Value = "<Transfer From: " & sourceAccountName & ">"
            .Cells(1, tbl.ListColumns("Amount").Index).Value = modFinance.AsMoney(amount)
            .Cells(1, tbl.ListColumns("TransType").Index).Value = "TransferIn"
            .Cells(1, tbl.ListColumns("CategoryID").Index).Value = ""
            .Cells(1, tbl.ListColumns("LinkedTransID").Index).Value = srcTransID
            .Cells(1, tbl.ListColumns("CheckNumber").Index).Value = ""
            .Cells(1, tbl.ListColumns("Memo").Index).Value = FormMemo(ws)
            .Cells(1, tbl.ListColumns("IsReconciled").Index).Value = False
            .Cells(1, tbl.ListColumns("ReconciledDate").Index).Value = ""
            .Cells(1, tbl.ListColumns("IsSplitParent").Index).Value = False
            .Cells(1, tbl.ListColumns("SplitTotal").Index).Value = ""
        End With

        On Error GoTo 0
        modFinance.UnprotectSheet ws
        ShowEntryMode ws, "Transfer saved.", modFinance.SEV_SUCCESS
        modFinance.ReprotectSheet ws
    Else
        ' ---- Locate the primary (sending) row ----
        Dim existingType As String
        Dim primaryIdx As Long
        Dim primaryFound As Boolean

        primaryFound = False
        i = FindTransactionRow(tbl, transID)
        If i > 0 Then
            existingType = Nz(tbl.ListRows(i).Range.Cells(1, _
                tbl.ListColumns("TransType").Index).Value, "")
            primaryIdx = i
            primaryFound = True
        End If

        If Not primaryFound Then
            Debug.Print "SaveTransferTransaction: no row for TransID " & transID
            MsgBox "This transaction could not be located in the register data. " & _
                   "Nothing was changed. Refresh the grid and try again.", _
                   vbExclamation, "Save"
            Exit Function
        End If

        If existingType = "TransferIn" Then
            ' A loan or HELOC payment's principal entry is named as part of
            ' its payment, with the account that paid it.
            Dim payerLinkID As String, payerAcctID As String
            payerAcctID = ""
            If Nz(tbl.ListRows(primaryIdx).Range.Cells(1, _
                   tbl.ListColumns("CategoryID").Index).Value, "") = CAT_LOAN_PRINCIPAL Then
                payerLinkID = Nz(tbl.ListRows(primaryIdx).Range.Cells(1, _
                    tbl.ListColumns("LinkedTransID").Index).Value, "")
                payerAcctID = GetLinkedAccountID(tbl, payerLinkID)
            End If
            modFinance.UnprotectSheet ws
            If payerAcctID <> "" Then
                ShowEntryMode ws, "Edit this payment from " & modFinance.GetAccountName(payerAcctID) & _
                    "'s register.", modFinance.SEV_ERROR
            Else
                ShowEntryMode ws, "Edit this transfer from the sending account's register.", modFinance.SEV_ERROR
            End If
            modFinance.ReprotectSheet ws
            Exit Function
        End If

        Dim linkedID As String
        linkedID = Nz(tbl.ListRows(primaryIdx).Range.Cells(1, _
            tbl.ListColumns("LinkedTransID").Index).Value, "")

        ' ---- Locate the partner (receiving) row BEFORE any write, so the
        ' reconciled checks on both sides can refuse the whole edit ----
        Dim partnerIdx As Long
        Dim partnerFound As Boolean
        partnerFound = False

        If linkedID <> "" Then
            i = FindTransactionRow(tbl, linkedID)
            If i > 0 Then
                partnerIdx = i
                partnerFound = True
            End If
        End If

        If Not partnerFound Then
            ' Fallback: reciprocal link (rows whose LinkedTransID points
            ' back at this transaction)
            i = FindLoanSideRow(tbl, transID)
            If i > 0 Then
                partnerIdx = i
                partnerFound = True
                Debug.Print "SaveTransferTransaction: partner for " & transID & _
                            " found via reciprocal link (stored LinkedTransID was '" & _
                            linkedID & "')"
            End If
        End If

        ' Reconciled amount lock (policy): a reconciled transfer's
        ' signed total is protected. Other fields stay editable, and
        ' the pair keeps its reconciliation state through the edit.
        If modFinance.IsYesOrTrue(tbl.ListRows(primaryIdx).Range.Cells(1, _
               tbl.ListColumns("IsReconciled").Index).Value) Then
            Dim storedXferAmt As Double
            storedXferAmt = modFinance.AsMoney(Nz(tbl.ListRows(primaryIdx).Range.Cells(1, _
                tbl.ListColumns("Amount").Index).Value, 0))
            If modFinance.AsMoney(amount) <> storedXferAmt Then
                MsgBox "This transfer is reconciled: its amount is locked at " & _
                       Format(storedXferAmt, "#,##0.00") & "." & vbCrLf & _
                       "Other fields may be edited. Restore the amount to save.", _
                       vbExclamation, "Save"
                Exit Function
            End If
        End If

        ' The receiving side has its own statement: while it is reconciled
        ' its amount stays, and it stays in the account whose statement
        ' cleared it. The date remains editable, as for every reconciled
        ' entry.
        If partnerFound Then
            If modFinance.IsYesOrTrue(tbl.ListRows(partnerIdx).Range.Cells(1, _
                   tbl.ListColumns("IsReconciled").Index).Value) Then
                Dim partnerAmt As Double, partnerAcctID As String
                partnerAmt = modFinance.AsMoney(Nz(tbl.ListRows(partnerIdx).Range.Cells(1, _
                    tbl.ListColumns("Amount").Index).Value, 0))
                partnerAcctID = Nz(tbl.ListRows(partnerIdx).Range.Cells(1, _
                    tbl.ListColumns("AccountID").Index).Value, "")
                If modFinance.AsMoney(amount) <> partnerAmt Or destAccountID <> partnerAcctID Then
                    MsgBox "The receiving side of this transfer is reconciled in " & _
                           modFinance.GetAccountName(partnerAcctID) & ", so its amount (" & _
                           Format(partnerAmt, "#,##0.00") & ") and destination account are locked. " & _
                           "The date, check number and memo may still be edited. Restore the " & _
                           "amount and destination to save.", vbExclamation, "Save"
                    Exit Function
                End If
            End If
        End If

        ' The save's questions (closed account, archived date, payday),
        ' asked once every refusal has passed.
        If Not SaveQuestionsAnswered(ws, transID, False) Then Exit Function

        ' Asked last, after every refusal: a reconciled sending side whose
        ' date or destination is changing, or a change of date that reaches
        ' a reconciled receiving side.
        Dim xferDateChanged As Boolean, xferDestChanged As Boolean
        Dim otherSideRecon As Boolean, otherSideAcct As String
        xferDateChanged = StoredDateDiffers(tbl.ListRows(primaryIdx).Range.Cells(1, _
            tbl.ListColumns("TransDate").Index).Value, CDate(ws.Range(NR_ENTRY_DATE).Value))
        otherSideRecon = False
        otherSideAcct = ""
        If partnerFound Then
            otherSideAcct = Nz(tbl.ListRows(partnerIdx).Range.Cells(1, _
                tbl.ListColumns("AccountID").Index).Value, "")
            otherSideRecon = modFinance.IsYesOrTrue(tbl.ListRows(partnerIdx).Range.Cells(1, _
                tbl.ListColumns("IsReconciled").Index).Value)
            xferDestChanged = (otherSideAcct <> destAccountID)
        Else
            xferDestChanged = StoredTextDiffers(tbl.ListRows(primaryIdx).Range.Cells(1, _
                tbl.ListColumns("PayeeName").Index).Value, destAccountName)
        End If
        If Not ReconciledChangeConfirmed( _
                modFinance.IsYesOrTrue(tbl.ListRows(primaryIdx).Range.Cells(1, _
                    tbl.ListColumns("IsReconciled").Index).Value), _
                (xferDateChanged Or xferDestChanged), otherSideRecon, xferDateChanged, _
                otherSideAcct) Then Exit Function

        ' ---- Update the primary row ----
        writeBegun = True
        With tbl.ListRows(primaryIdx).Range
            .Cells(1, tbl.ListColumns("TransDate").Index).Value = CDate(ws.Range(NR_ENTRY_DATE).Value)
            .Cells(1, tbl.ListColumns("PayeeName").Index).Value = destAccountName
            .Cells(1, tbl.ListColumns("Amount").Index).Value = modFinance.AsMoney(amount)
            .Cells(1, tbl.ListColumns("CheckNumber").Index).Value = Nz(ws.Range(NR_ENTRY_CHECKNUM).Value, "")
            .Cells(1, tbl.ListColumns("Memo").Index).Value = FormMemo(ws)
            ' Reconciliation state deliberately untouched (policy):
            ' editing free fields must not strip the reconciled flag.
        End With

        If partnerFound Then
            With tbl.ListRows(partnerIdx).Range
                .Cells(1, tbl.ListColumns("TransDate").Index).Value = CDate(ws.Range(NR_ENTRY_DATE).Value)
                .Cells(1, tbl.ListColumns("AccountID").Index).Value = destAccountID
                .Cells(1, tbl.ListColumns("PayeeName").Index).Value = "<Transfer From: " & sourceAccountName & ">"
                .Cells(1, tbl.ListColumns("Amount").Index).Value = modFinance.AsMoney(amount)
                .Cells(1, tbl.ListColumns("Memo").Index).Value = FormMemo(ws)
                ' Reconciliation state deliberately untouched (policy).
            End With
        End If

        modFinance.UnprotectSheet ws
        If partnerFound Then
            ShowEntryMode ws, "Transfer updated.", modFinance.SEV_SUCCESS
        Else
            ShowEntryMode ws, "Transfer updated.  WARNING:  the receiving side could not be found; only this side changed.", modFinance.SEV_ERROR
            Debug.Print "SaveTransferTransaction: NO partner row for " & transID
        End If
        modFinance.ReprotectSheet ws

        If Not partnerFound Then
            MsgBox "The receiving side of this transfer could not be found, so only " & _
                   "the sending side was updated. Check the destination account's " & _
                   "register for an orphaned entry.", vbExclamation, "Save"
        End If
    End If

    SaveTransferTransaction = True
    Exit Function

NewPairFail:
    Dim pairErrNum As Long, pairErrDesc As String
    pairErrNum = Err.Number
    pairErrDesc = Err.description
    RemoveWrittenRows tbl, pairIDs
    Debug.Print "SaveTransferTransaction: the new entry stopped at error " & pairErrNum & " - " & pairErrDesc & _
                "; the rows it added were taken out."
    Err.Raise pairErrNum, "SaveTransferTransaction", pairErrDesc
End Function

' ============================================================
' SAVE: Credit Card Payment (TransferOut + TransferIn pair)
' ============================================================
' In CC mode the form shows the amount twice: the main Amount field,
' where it is typed, and the CC section's read-only Payment Amount,
' which the Payment Option fills. A figure typed in Amount is shown in
' Payment Amount too (OnCardAmountTyped), so they agree. The effective
' amount is still resolved from whichever field differs from the stored
' row's amount (if both do, the CC section field wins), as a figure
' written with events off is not copied; both fields are re-synced to
' the value that gets saved.

Private Function SaveCCPaymentTransaction(ws As Worksheet, _
                                           transID As String, _
                                           isNew As Boolean, _
                                           ByRef writeBegun As Boolean) As Boolean
    Dim tbl As ListObject
    Dim ccName As String
    Dim ccAccountID As String
    Dim payAmount As Double

    SaveCCPaymentTransaction = False

    On Error Resume Next
    Set tbl = ThisWorkbook.Worksheets(modFinance.SH_TRANSACTIONS) _
              .ListObjects(modFinance.TBL_TRANSACTIONS)
    On Error GoTo 0
    If tbl Is Nothing Then Exit Function

    ccName = Trim(Nz(ws.Range(NR_CC_ACCOUNT).Value, ""))
    If ccName = "" Then
        MsgBox "Please select a credit card.", vbExclamation, "Save"
        Exit Function
    End If
    ccAccountID = GetAccountIDByName(ccName)
    If ccAccountID = "" Then
        MsgBox "That credit card account could not be found.", vbExclamation, "Save"
        Exit Function
    End If
    ' A new payment from the card's own register to the same card
    If isNew And ccAccountID = mCurrentAccountID Then
        MsgBox "The From and To accounts must be different.", vbExclamation, "Save"
        Exit Function
    End If

    ' ---- Resolve the effective payment amount from the two inputs ----
    Dim ccFieldAmt As Double, mainFieldAmt As Double
    ccFieldAmt = 0
    mainFieldAmt = 0
    If IsNumeric(ws.Range(NR_CC_PAYMENT_AMOUNT).Value) Then
        ccFieldAmt = CDbl(Nz(ws.Range(NR_CC_PAYMENT_AMOUNT).Value, 0))
    End If
    If IsNumeric(ws.Range(NR_ENTRY_AMOUNT).Value) Then
        mainFieldAmt = CDbl(Nz(ws.Range(NR_ENTRY_AMOUNT).Value, 0))
    End If

    If isNew Then
        ' New payment: CC section field is primary; fall back to the
        ' main Amount field if the CC field is empty/zero.
        If ccFieldAmt > 0 Then
            payAmount = ccFieldAmt
        Else
            payAmount = mainFieldAmt
        End If
    Else
        ' Edit: honor whichever field differs from the stored amount.
        ' If both differ, the CC section field wins.
        Dim origAmount As Double
        Dim origFound As Boolean
        Dim i As Long
        origAmount = 0
        origFound = False
        i = FindTransactionRow(tbl, transID)
        If i > 0 Then
            origAmount = CDbl(Nz(tbl.ListRows(i).Range.Cells(1, _
                tbl.ListColumns("Amount").Index).Value, 0))
            origFound = True
        End If

        If Not origFound Then
            ' Row missing: let SaveTransferTransaction's guard report it,
            ' using the CC field (then main) as the staged amount.
            Debug.Print "SaveCCPaymentTransaction: original row not found for " & transID
            If ccFieldAmt > 0 Then
                payAmount = ccFieldAmt
            Else
                payAmount = mainFieldAmt
            End If
        ElseIf ccFieldAmt > 0 And modFinance.AsMoney(ccFieldAmt) <> modFinance.AsMoney(origAmount) Then
            payAmount = ccFieldAmt
        ElseIf mainFieldAmt > 0 And modFinance.AsMoney(mainFieldAmt) <> modFinance.AsMoney(origAmount) Then
            payAmount = mainFieldAmt
        Else
            payAmount = origAmount
        End If
    End If

    If payAmount <= 0 Then
        MsgBox "Payment amount must be greater than zero.", vbExclamation, "Save"
        Exit Function
    End If

    ' Re-sync both inputs to the value being saved
    ws.Range(NR_ENTRY_AMOUNT).Value = payAmount
    ws.Range(NR_CC_PAYMENT_AMOUNT).Value = payAmount

    Dim memo As String
    memo = "(Credit Card Payment)"
    Dim userMemo As String
    userMemo = Trim(Nz(ws.Range(NR_ENTRY_MEMO).Value, ""))
    If userMemo <> "" And InStr(1, userMemo, "(Credit Card Payment)") = 0 Then
        memo = memo & " " & userMemo
    ElseIf userMemo <> "" Then
        memo = userMemo
    End If

    Dim sourceAccountName As String
    sourceAccountName = Nz(ws.Range(NR_ACCT).Value, "")
    Dim postDate As Date
    postDate = CDate(ws.Range(NR_ENTRY_DATE).Value)

    If isNew Then
        ' The save's questions (closed account, archived date, payday),
        ' asked once every refusal has passed.
        If Not SaveQuestionsAnswered(ws, transID, True) Then Exit Function

        Dim srcTransID As String, dstTransID As String
        srcTransID = modFinance.GetNextTransactionID()
        Dim idNum As Long
        idNum = CLng(Replace(srcTransID, "TXN-", "")) + 1
        dstTransID = "TXN-" & Format(idNum, "000000")
        modFinance.NoteIDIssued "TXN-", idNum

        ' From here a failure takes out both rows this save added
        Dim pairIDs As Collection
        Set pairIDs = New Collection
        On Error GoTo NewPairFail
        Dim srcRow As ListRow
        Set srcRow = tbl.ListRows.Add
        With srcRow.Range
            .Cells(1, tbl.ListColumns("TransID").Index).Value = srcTransID
            pairIDs.Add srcTransID
            .Cells(1, tbl.ListColumns("ParentTransID").Index).Value = ""
            .Cells(1, tbl.ListColumns("TransDate").Index).Value = postDate
            .Cells(1, tbl.ListColumns("AccountID").Index).Value = mCurrentAccountID
            .Cells(1, tbl.ListColumns("PayeeName").Index).Value = ccName
            .Cells(1, tbl.ListColumns("Amount").Index).Value = modFinance.AsMoney(payAmount)
            .Cells(1, tbl.ListColumns("TransType").Index).Value = "TransferOut"
            .Cells(1, tbl.ListColumns("CategoryID").Index).Value = ""
            .Cells(1, tbl.ListColumns("LinkedTransID").Index).Value = dstTransID
            .Cells(1, tbl.ListColumns("CheckNumber").Index).Value = Nz(ws.Range(NR_ENTRY_CHECKNUM).Value, "")
            .Cells(1, tbl.ListColumns("Memo").Index).Value = memo
            .Cells(1, tbl.ListColumns("IsReconciled").Index).Value = False
            .Cells(1, tbl.ListColumns("ReconciledDate").Index).Value = ""
            .Cells(1, tbl.ListColumns("IsSplitParent").Index).Value = False
            .Cells(1, tbl.ListColumns("SplitTotal").Index).Value = ""
        End With

        Dim dstRow As ListRow
        Set dstRow = tbl.ListRows.Add
        With dstRow.Range
            .Cells(1, tbl.ListColumns("TransID").Index).Value = dstTransID
            pairIDs.Add dstTransID
            .Cells(1, tbl.ListColumns("ParentTransID").Index).Value = ""
            .Cells(1, tbl.ListColumns("TransDate").Index).Value = postDate
            .Cells(1, tbl.ListColumns("AccountID").Index).Value = ccAccountID
            .Cells(1, tbl.ListColumns("PayeeName").Index).Value = "<Transfer From: " & sourceAccountName & ">"
            .Cells(1, tbl.ListColumns("Amount").Index).Value = modFinance.AsMoney(payAmount)
            .Cells(1, tbl.ListColumns("TransType").Index).Value = "TransferIn"
            .Cells(1, tbl.ListColumns("CategoryID").Index).Value = ""
            .Cells(1, tbl.ListColumns("LinkedTransID").Index).Value = srcTransID
            .Cells(1, tbl.ListColumns("CheckNumber").Index).Value = ""
            .Cells(1, tbl.ListColumns("Memo").Index).Value = memo
            .Cells(1, tbl.ListColumns("IsReconciled").Index).Value = False
            .Cells(1, tbl.ListColumns("ReconciledDate").Index).Value = ""
            .Cells(1, tbl.ListColumns("IsSplitParent").Index).Value = False
            .Cells(1, tbl.ListColumns("SplitTotal").Index).Value = ""
        End With

        On Error GoTo 0
        modFinance.UnprotectSheet ws
        ShowEntryMode ws, "CC Payment saved.", modFinance.SEV_SUCCESS
        modFinance.ReprotectSheet ws

        ' Debt plan refresh deferred to after grid refresh
        ' (RefreshDebtPlan snaps to wrong sheet mid-save)
        mDeferDebtRefresh = True
        mDeferDebtAccountID = ccAccountID
    Else
        ' Opened from the card's own register, the card field names this
        ' account: the payment is edited from the paying account's side.
        If ccAccountID = mCurrentAccountID Then
            modFinance.UnprotectSheet ws
            ShowEntryMode ws, "This is the card's side of a credit card payment.  Edit it from the " & _
                "paying account's register.", modFinance.SEV_ERROR
            modFinance.ReprotectSheet ws
            Exit Function
        End If
        ' Edit existing CC payment via transfer edit path
        ws.Range(NR_ENTRY_DEST).Value = ccName
        ws.Range(NR_ENTRY_MEMO).Value = memo
        SaveCCPaymentTransaction = SaveTransferTransaction(ws, transID, False, writeBegun)
        Exit Function
    End If

    SaveCCPaymentTransaction = True
    Exit Function

NewPairFail:
    Dim pairErrNum As Long, pairErrDesc As String
    pairErrNum = Err.Number
    pairErrDesc = Err.description
    RemoveWrittenRows tbl, pairIDs
    Debug.Print "SaveCCPaymentTransaction: the new entry stopped at error " & pairErrNum & " - " & pairErrDesc & _
                "; the rows it added were taken out."
    Err.Raise pairErrNum, "SaveCCPaymentTransaction", pairErrDesc
End Function

' ============================================================
' SAVE: Loan Payment - wraps SaveSplitTransaction + amortization
' ============================================================

Private Function SaveLoanPaymentTransaction(ws As Worksheet, _
                                             transID As String, _
                                             isNew As Boolean, _
                                             ByRef entryWritten As Boolean, _
                                             ByRef writeBegun As Boolean) As Boolean
    ' The register edits a loan payment posted from its schedule; it never
    ' creates one (SaveEntryForm refuses a new loan payment first), so the
    ' amortization row was marked paid when the payment was posted.
    SaveLoanPaymentTransaction = False

    If mLoanAccountID = "" Then
        Dim loanName As String
        loanName = Trim(Nz(ws.Range(NR_LOAN_ACCOUNT).Value, ""))
        If loanName = "" Then
            MsgBox "Please select a loan account.", vbExclamation, "Save"
            Exit Function
        End If
        mLoanAccountID = GetAccountIDByName(loanName)
        If mLoanAccountID = "" Then
            MsgBox "That loan account could not be found.", vbExclamation, "Save"
            Exit Function
        End If
    End If

    mSplitMode = True
    SaveLoanPaymentTransaction = SaveSplitTransaction(ws, transID, isNew, entryWritten, writeBegun)
End Function

' ------------------------------------------------------------
' LoanSidePrincipalLocked - True when this transaction is a loan payment
' whose loan-side principal row is reconciled, and the save would change
' that row: the principal lines now in Split Line Entries no longer add up
' to its amount, or the type is leaving Loan Payment. The loan-side row is
' the TransferIn linked to this transaction and carrying the principal
' category (a transfer's or card payment's receiving side never does).
' Returns the loan account's name for the refusal message.
' ------------------------------------------------------------
Private Function LoanSidePrincipalLocked(ws As Worksheet, _
                                         ByVal parentTransID As String, _
                                         ByVal leavingLoanType As Boolean, _
                                         ByRef loanAcctName As String) As Boolean
    LoanSidePrincipalLocked = False
    loanAcctName = ""
    If parentTransID = "" Then Exit Function

    Dim tbl As ListObject
    On Error Resume Next
    Set tbl = ThisWorkbook.Worksheets(modFinance.SH_TRANSACTIONS) _
              .ListObjects(modFinance.TBL_TRANSACTIONS)
    On Error GoTo 0
    If tbl Is Nothing Then
        Debug.Print "LoanSidePrincipalLocked: transactions table not found; not checked."
        Exit Function
    End If

    Dim cAmt As Long, cRecon As Long, cAcct As Long
    cAmt = tbl.ListColumns("Amount").Index
    cRecon = tbl.ListColumns("IsReconciled").Index
    cAcct = tbl.ListColumns("AccountID").Index

    Dim i As Long, found As Boolean
    Dim loanAmt As Double, loanAcctID As String, loanRecon As Boolean
    ' The linked, type and category columns are read in one block
    i = modFinance.FindTableRowWhere(tbl, "LinkedTransID", parentTransID, _
                                     "TransType", "TransferIn", "CategoryID", CAT_LOAN_PRINCIPAL)
    If i > 0 Then
        loanAmt = CDbl(Nz(tbl.ListRows(i).Range.Cells(1, cAmt).Value, 0))
        loanAcctID = CStr(Nz(tbl.ListRows(i).Range.Cells(1, cAcct).Value, ""))
        loanRecon = modFinance.IsYesOrTrue(tbl.ListRows(i).Range.Cells(1, cRecon).Value)
        found = True
    End If
    If Not found Or Not loanRecon Then Exit Function

    If leavingLoanType Then
        loanAcctName = modFinance.GetAccountName(loanAcctID)
        LoanSidePrincipalLocked = True
        Exit Function
    End If

    Dim items As Collection
    Set items = ReadSplitEditorLines(ws)
    Dim k As Long, newPrincipal As Double
    For k = 1 To items.count
        If CStr(items(k)("CategoryID")) = CAT_LOAN_PRINCIPAL Then
            newPrincipal = newPrincipal + CDbl(items(k)("Amount"))
        End If
    Next k

    If Abs(modFinance.AsMoney(newPrincipal) - modFinance.AsMoney(loanAmt)) >= 0.005 Then
        loanAcctName = modFinance.GetAccountName(loanAcctID)
        LoanSidePrincipalLocked = True
    End If
End Function

' ============================================================
' SAVE: Split Transaction (parent + children, loan sync)
' Update existing children in place
' Never Dim As New inside loops
' ============================================================

' A split line's sign is relative to its parent: positive is the parent's
' own direction, negative the opposite.  The Split Line Entries show
' existing children the same way, so what the user sees is what is saved.
Private Function ChildTypeFor(ByVal parentTransType As String, ByVal lineAmount As Double) As String
    If lineAmount < 0 Then
        If parentTransType = "Credit" Then ChildTypeFor = "Charge" Else ChildTypeFor = "Credit"
    Else
        ChildTypeFor = parentTransType
    End If
End Function

Private Function SaveSplitTransaction(ws As Worksheet, _
                                       transID As String, _
                                       isNew As Boolean, _
                                       ByRef entryWritten As Boolean, _
                                       ByRef writeBegun As Boolean) As Boolean
    Dim tbl As ListObject
    Dim splitItems As Collection
    Dim totalAmount As Double
    Dim transType As String
    Dim payeeName As String
    Dim parentTransID As String
    Dim i As Long, j As Long
    Dim writtenIDs As Collection
    Dim errNum As Long, errDesc As String

    SaveSplitTransaction = False
    Set writtenIDs = New Collection

    On Error Resume Next
    Set tbl = ThisWorkbook.Worksheets(modFinance.SH_TRANSACTIONS) _
              .ListObjects(modFinance.TBL_TRANSACTIONS)
    On Error GoTo 0
    If tbl Is Nothing Then Exit Function

    If Not isNew Then
        If modFinance.FindTableRowsWhere(tbl, "ParentTransID", transID).count > MAX_SPLIT_LINES Then
            Debug.Print "SaveSplitTransaction: " & transID & " has more than " & MAX_SPLIT_LINES & _
                        " lines; not saved from the form."
            MsgBox "This transaction has more than " & MAX_SPLIT_LINES & " split lines, more than this " & _
                   "form can show, so it can't be changed here. Delete it and enter it again if it needs " & _
                   "changing.", vbExclamation, "Save"
            Exit Function
        End If
    End If

    ' Walk RAW editor cells before ReadSplitEditorLines: any line with a
    ' non-zero amount must have a valid CategoryID.  This catches lines
    ' whose category was cleared (e.g., by spacer-revert helper) but whose
    ' amount is still entered.  ReadSplitEditorLines filters such lines
    ' out (cat=""=skip), so a Collection walk would miss them and the save
    ' would silently proceed with only the surviving lines.
    Dim vRngCats As Range, vRngAmts As Range
    Set vRngCats = ws.Range(NR_SPLIT_CATS)
    Set vRngAmts = ws.Range(NR_SPLIT_AMTS)
    Dim vIdx As Long, vRow As Long, vAmt As Double, vCat As String
    For vIdx = 1 To MAX_SPLIT_LINES
        vRow = SplitRangeRow(vIdx)
        vAmt = CDbl(Nz(vRngAmts.Cells(vRow, 1).Value, 0))
        vCat = Trim(Nz(vRngCats.Cells(vRow, 1).Value, ""))
        If vAmt <> 0 Then
            If vCat = "" Then
                MsgBox "Please select a valid category.", vbExclamation, "Save"
                Exit Function
            End If
            If GetCategoryIDByName(vCat) = "" Then
                MsgBox "Please select a valid category.", vbExclamation, "Save"
                Exit Function
            End If
        End If
    Next vIdx

    Set splitItems = ReadSplitEditorLines(ws)

    If splitItems.count = 0 Then
        ' Edit mode with every split line cleared is either an UN-SPLIT
        ' request (a real category is selected in the entry field) or an
        ' incomplete split. TryUnsplitConversion decides, performs the
        ' conversion, and owns all prompting for this case.
        If Not isNew Then
            SaveSplitTransaction = TryUnsplitConversion(ws, tbl, transID, writeBegun)
            Exit Function
        End If
        MsgBox "Please add at least one split line with a category and amount.", vbExclamation, "Save"
        Exit Function
    End If

    ' A saved loan payment's principal lines may come to less than the
    ' schedule's principal, never to less than zero
    If Not isNew And mLoadedEntryType = "Loan Payment" Then
        Dim prinTotal As Double, prinK As Long
        prinTotal = 0
        For prinK = 1 To splitItems.count
            If CStr(splitItems(prinK)("CategoryID")) = CAT_LOAN_PRINCIPAL Then
                prinTotal = prinTotal + CDbl(splitItems(prinK)("Amount"))
            End If
        Next prinK
        If modFinance.AsMoney(prinTotal) < 0 Then
            MsgBox "The principal lines add up to less than zero. Change them so they add up " & _
                   "to 0.00 or more.", vbExclamation, "Save"
            Exit Function
        End If
    End If

    totalAmount = 0
    For i = 1 To splitItems.count
        totalAmount = totalAmount + splitItems(i)("Amount")
    Next i

    ' Lines that add up below zero run the other way from the Transaction
    ' Type: the entry would be saved one way and counted the other.
    If modFinance.AsMoney(totalAmount) < 0 Then
        MsgBox "The split lines add up to a negative amount. Change the Transaction Type instead.", _
               vbExclamation, "Save"
        Exit Function
    End If

    ' Compared in whole cents: a raw difference of two cent amounts can fall
    ' a hair under one cent, and a one-cent difference is still a difference.
    Dim entryAmt As Double
    entryAmt = CDbl(Nz(ws.Range(NR_ENTRY_AMOUNT).Value, 0))
    If entryAmt > 0 And modFinance.AsMoney(totalAmount - entryAmt) <> 0 Then
    If MsgBox("Split total (" & Format(totalAmount, "#,##0.00") & ") differs from entry amount (" & Format(entryAmt, "#,##0.00") & ")." & vbCrLf & vbCrLf & "Use split total as the transaction amount?", vbYesNo + vbQuestion, "Confirm Amount") = vbNo Then
            Exit Function
        End If
    End If

    payeeName = Trim(Nz(ws.Range(NR_ENTRY_PAYEE).Value, ""))
    Dim entryType As String
    entryType = Nz(ws.Range(NR_ENTRY_TYPE).Value, "Charge")
    If entryType = "Credit" Then
        transType = "Credit"
    Else
        transType = "Charge"
    End If

    Dim cTID As Long, cParent As Long, cAcct As Long, cTDate As Long
    Dim cPayee As Long, cAmt As Long, cType As Long, cCatID As Long
    Dim cLinked As Long, cChk As Long, cMemo As Long
    Dim cRecon As Long, cReconDate As Long, cIsSplit As Long, cSplitTotal As Long
    cTID = tbl.ListColumns("TransID").Index
    cParent = tbl.ListColumns("ParentTransID").Index
    cTDate = tbl.ListColumns("TransDate").Index
    cAcct = tbl.ListColumns("AccountID").Index
    cPayee = tbl.ListColumns("PayeeName").Index
    cAmt = tbl.ListColumns("Amount").Index
    cType = tbl.ListColumns("TransType").Index
    cCatID = tbl.ListColumns("CategoryID").Index
    cLinked = tbl.ListColumns("LinkedTransID").Index
    cChk = tbl.ListColumns("CheckNumber").Index
    cMemo = tbl.ListColumns("Memo").Index
    cRecon = tbl.ListColumns("IsReconciled").Index
    cReconDate = tbl.ListColumns("ReconciledDate").Index
    cIsSplit = tbl.ListColumns("IsSplitParent").Index
    cSplitTotal = tbl.ListColumns("SplitTotal").Index

    Dim editDate As Date
    editDate = CDate(ws.Range(NR_ENTRY_DATE).Value)

    If isNew Then
        ' The save's questions (closed account, archived date, payday),
        ' asked once every refusal has passed.
        If Not SaveQuestionsAnswered(ws, transID, True) Then Exit Function

        parentTransID = modFinance.GetNextTransactionID()

        ' From here a failure takes out every row this save added
        On Error GoTo NewSplitFail
        Dim parentRow As ListRow
        Set parentRow = tbl.ListRows.Add
        With parentRow.Range
            .Cells(1, cTID).Value = parentTransID
            writtenIDs.Add parentTransID
            .Cells(1, cParent).Value = ""
            .Cells(1, cTDate).Value = editDate
            .Cells(1, cAcct).Value = mCurrentAccountID
            .Cells(1, cPayee).Value = payeeName
            .Cells(1, cAmt).Value = 0
            .Cells(1, cType).Value = transType
            .Cells(1, cCatID).Value = ""
            .Cells(1, cLinked).Value = ""
            .Cells(1, cChk).Value = Nz(ws.Range(NR_ENTRY_CHECKNUM).Value, "")
            .Cells(1, cMemo).Value = FormMemo(ws)
            .Cells(1, cRecon).Value = False
            .Cells(1, cReconDate).Value = ""
            .Cells(1, cIsSplit).Value = True
            .Cells(1, cSplitTotal).Value = modFinance.AsMoney(Abs(totalAmount))
        End With

        For i = 1 To splitItems.count
            Dim newChildID As String
            newChildID = modFinance.GetNextTransactionID()
            Dim childRow As ListRow
            Set childRow = tbl.ListRows.Add
            With childRow.Range
                .Cells(1, cTID).Value = newChildID
                writtenIDs.Add newChildID
                .Cells(1, cParent).Value = parentTransID
                .Cells(1, cTDate).Value = editDate
                .Cells(1, cAcct).Value = mCurrentAccountID
                .Cells(1, cPayee).Value = payeeName
                ' Child TransType from the line's sign relative to the parent
                Dim newChildAmt As Double
                newChildAmt = CDbl(splitItems(i)("Amount"))
                .Cells(1, cAmt).Value = modFinance.AsMoney(Abs(newChildAmt))
                .Cells(1, cType).Value = ChildTypeFor(transType, newChildAmt)
                .Cells(1, cCatID).Value = splitItems(i)("CategoryID")
                .Cells(1, cLinked).Value = ""
                .Cells(1, cChk).Value = ""
                .Cells(1, cMemo).Value = splitItems(i)("Description")
                .Cells(1, cRecon).Value = False
                .Cells(1, cReconDate).Value = ""
                .Cells(1, cIsSplit).Value = False
                .Cells(1, cSplitTotal).Value = ""
            End With
        Next i

        ' A new entry is never a loan payment: Save refuses a new Loan
        ' Payment before any writer runs, so no principal entry is written
        ' here.
        On Error GoTo 0
        modFinance.UnprotectSheet ws
        ws.Range(NR_SELECTED_ID).Value = parentTransID
        ShowEntryMode ws, "Split transaction saved.", modFinance.SEV_SUCCESS
        modFinance.ReprotectSheet ws

    Else
        ' EDIT SPLIT - Update in place
        parentTransID = transID

        ' Locate the parent row and read its reconciliation and split
        ' state BEFORE any write, so the reconciled-edit policy can gate
        ' the whole operation.
        Dim pIdx As Long, wasParent As Boolean, isRecon As Boolean
        Dim vReconDate As Variant, oldType As String, oldLockedTotal As Double
        pIdx = FindTransactionRow(tbl, parentTransID)
        If pIdx = 0 Then
            Debug.Print "SaveSplitTransaction: no row for TransID " & parentTransID
            MsgBox "This transaction could not be located in the register data. " & _
                   "Nothing was changed. Refresh the grid and try again.", _
                   vbExclamation, "Save"
            Exit Function
        End If

        With tbl.ListRows(pIdx).Range
            wasParent = modFinance.IsYesOrTrue(.Cells(1, cIsSplit).Value)
            isRecon = modFinance.IsYesOrTrue(.Cells(1, cRecon).Value)
            vReconDate = .Cells(1, cReconDate).Value
            oldType = Nz(.Cells(1, cType).Value, "")
            If wasParent Then
                oldLockedTotal = modFinance.AsMoney(Nz(.Cells(1, cSplitTotal).Value, 0))
            Else
                oldLockedTotal = modFinance.AsMoney(Nz(.Cells(1, cAmt).Value, 0))
            End If
        End With

        ' A loan payment's principal lines: a change in extra principal
        ' recomputes the rows after this one, which only reads right when
        ' this is the loan's most recent payment and the loan is still open;
        ' and the extra may retire the loan but never take it below zero
        ' (the same limit the posting paths apply).
        If mLoadedEntryType = "Loan Payment" Then
            Dim extraNow As Double, extraLimit As Double, extraStored As Double
            Dim extraLoanID As String, extraLoanName As String, extraIsHeloc As Boolean
            Dim tblAmortE As ListObject, amortIdxE As Long
            Set tblAmortE = modFinance.GetTable(modFinance.TBL_AMORTIZATION)
            amortIdxE = FindAmortizationRowByTransID(tblAmortE, parentTransID)
            If amortIdxE > 0 Then
                extraLoanID = CStr(Nz(tblAmortE.ListRows(amortIdxE).Range.Cells(1, _
                    tblAmortE.ListColumns("AccountID").Index).Value, ""))
                extraLoanName = modFinance.GetAccountName(extraLoanID)
                extraStored = modFinance.AsMoney(CDbl(Nz(tblAmortE.ListRows(amortIdxE).Range.Cells(1, _
                    tblAmortE.ListColumns("ExtraPrincipal").Index).Value, 0)))
                LoanEditExtraExceedsBalance parentTransID, splitItems, extraNow, extraLimit
                If Abs(extraNow - extraStored) >= 0.005 Then
                    If LoanIsPaidOff(extraLoanID, tblAmortE, extraIsHeloc) Then
                        MsgBox "This payment paid off " & extraLoanName & ", so its principal lines " & _
                               "can't change. You can still edit the date, payee and memo.", _
                               vbExclamation, "Save"
                        Exit Function
                    End If
                    If LaterPaidRowExists(tblAmortE, extraLoanID, amortIdxE) Then
                        MsgBox "Only the most recent payment of " & extraLoanName & " can have its " & _
                               "principal lines changed. Leave them as they are, or delete the later " & _
                               "payment(s) first.", vbExclamation, "Save"
                        Exit Function
                    End If
                    If extraNow > extraLimit + 0.005 Then
                        MsgBox modAmortization.ExtraPrincipalRefusalText(extraNow, extraLimit), _
                               vbExclamation, "Save"
                        Exit Function
                    End If
                End If
            End If
        End If

        ' Reconciled-edit policy: the statement line's signed total is
        ' the protected quantity. While reconciled, the transaction type
        ' and the family total are locked; categories, line slicing,
        ' payee, memo, and dates remain free.
        If isRecon Then
            If transType <> oldType Then
                MsgBox "This transaction is reconciled: its type is locked" & vbCrLf & _
                       "(" & oldType & "). Restore the type to save.", _
                       vbExclamation, "Save"
                Exit Function
            End If
            If modFinance.AsMoney(Abs(totalAmount)) <> oldLockedTotal Then
                MsgBox "This transaction is reconciled: the split lines must" & vbCrLf & _
                       "total exactly " & Format(oldLockedTotal, "#,##0.00") & ". Adjust the" & vbCrLf & _
                       "line amounts and save again.", vbExclamation, "Save"
                Exit Function
            End If
            If Not wasParent Then
                If MsgBox("This reconciled transaction will be converted to a" & vbCrLf & _
                          "split. Its amount moves into split lines that are" & vbCrLf & _
                          "created already reconciled with the same statement" & vbCrLf & _
                          "date, so cleared totals do not change. Continue?", _
                          vbYesNo + vbQuestion, "Convert Reconciled Transaction") = vbNo Then
                    Exit Function
                End If
            End If
        End If

        ' The save's questions (closed account, archived date, payday),
        ' asked once every refusal has passed.
        If Not SaveQuestionsAnswered(ws, transID, False) Then Exit Function

        ' Asked last, after every refusal: a reconciled entry whose date,
        ' payee or split lines are changing (turning a reconciled entry into
        ' a split was asked about just above), or a change of date that
        ' reaches a loan payment's reconciled principal entry on the loan's
        ' register.
        Dim splitDateChanged As Boolean, splitOwnChanged As Boolean
        Dim loanSideIdx As Long, loanSideRecon As Boolean, loanSideAcct As String
        splitDateChanged = StoredDateDiffers(tbl.ListRows(pIdx).Range.Cells(1, cTDate).Value, editDate)
        ' (An entry being turned into a split was asked about its lines
        ' just above; a change of its date or payee in the same save is
        ' still asked about here.)
        splitOwnChanged = splitDateChanged
        If StoredTextDiffers(tbl.ListRows(pIdx).Range.Cells(1, cPayee).Value, payeeName) Then splitOwnChanged = True
        If wasParent Then
            If SplitLinesChanged(tbl, parentTransID, oldType, splitItems) Then splitOwnChanged = True
        End If
        loanSideRecon = False
        loanSideAcct = ""
        If mLoadedEntryType = "Loan Payment" Then
            loanSideIdx = FindLoanSideRow(tbl, parentTransID)
            If loanSideIdx > 0 Then
                loanSideRecon = modFinance.IsYesOrTrue(tbl.ListRows(loanSideIdx).Range.Cells(1, cRecon).Value)
                loanSideAcct = Nz(tbl.ListRows(loanSideIdx).Range.Cells(1, cAcct).Value, "")
            End If
        End If
        If Not ReconciledChangeConfirmed(isRecon, splitOwnChanged, loanSideRecon, _
                                         splitDateChanged, loanSideAcct) Then Exit Function

        writeBegun = True
        With tbl.ListRows(pIdx).Range
            .Cells(1, cTDate).Value = editDate
            .Cells(1, cPayee).Value = payeeName
            .Cells(1, cType).Value = transType
            .Cells(1, cChk).Value = Nz(ws.Range(NR_ENTRY_CHECKNUM).Value, "")
            .Cells(1, cMemo).Value = FormMemo(ws)
            .Cells(1, cSplitTotal).Value = modFinance.AsMoney(Abs(totalAmount))
            ' Normalize the parent columns UNCONDITIONALLY. When an
            ' existing REGULAR transaction is converted to a split
            ' through this edit path, the row still carries its regular
            ' Amount, CategoryID, and a False split flag; leaving them
            ' counts the parent AND its children in SignedAmount. For a
            ' row that is already a split parent these are no-ops. The
            ' reconciliation flag and date are deliberately untouched.
            .Cells(1, cAmt).Value = 0
            .Cells(1, cCatID).Value = ""
            .Cells(1, cIsSplit).Value = True
        End With

        Dim usedChildIDs As Object
        Set usedChildIDs = CreateObject("Scripting.Dictionary")

        For i = 1 To splitItems.count
            Dim item As Object
            Set item = splitItems(i)
            Dim hasExisting As Boolean
            Dim existingID As String
            hasExisting = False
            existingID = ""
            If item.Exists("ChildTransID") Then
                existingID = CStr(item("ChildTransID"))
                If existingID <> "" Then hasExisting = True
            End If

            ' A line whose entry is no longer in the register is written as a
            ' new line, so the family's lines still add up to its total.
            If hasExisting Then
                j = FindTransactionRow(tbl, existingID)
                If j = 0 Then
                    Debug.Print "SaveSplitTransaction: line entry " & existingID & " of " & parentTransID & _
                                " was not found; the line is saved as a new one."
                    hasExisting = False
                End If
            End If

            If hasExisting Then
                usedChildIDs(existingID) = True
                If j > 0 Then
                    With tbl.ListRows(j).Range
                        .Cells(1, cTDate).Value = editDate
                        .Cells(1, cPayee).Value = payeeName
                        Dim editChildAmt As Double
                        editChildAmt = CDbl(item("Amount"))
                        .Cells(1, cAmt).Value = modFinance.AsMoney(Abs(editChildAmt))
                        .Cells(1, cType).Value = ChildTypeFor(transType, editChildAmt)
                        .Cells(1, cCatID).Value = item("CategoryID")
                        .Cells(1, cMemo).Value = item("Description")
                        ' Children carry the family's reconciliation
                        ' state so cleared totals survive re-slicing.
                        .Cells(1, cRecon).Value = isRecon
                        .Cells(1, cReconDate).Value = IIf(isRecon, vReconDate, "")
                    End With
                End If
            Else
                Dim addChildID As String
                addChildID = modFinance.GetNextTransactionID()
                usedChildIDs(addChildID) = True
                Dim addChild As ListRow
                Set addChild = tbl.ListRows.Add
                With addChild.Range
                    .Cells(1, cTID).Value = addChildID
                    .Cells(1, cParent).Value = parentTransID
                    .Cells(1, cTDate).Value = editDate
                    .Cells(1, cAcct).Value = mCurrentAccountID
                    .Cells(1, cPayee).Value = payeeName
                    Dim addChildAmt As Double
                    addChildAmt = CDbl(item("Amount"))
                    .Cells(1, cAmt).Value = modFinance.AsMoney(Abs(addChildAmt))
                    .Cells(1, cType).Value = ChildTypeFor(transType, addChildAmt)
                    .Cells(1, cCatID).Value = item("CategoryID")
                    .Cells(1, cLinked).Value = ""
                    .Cells(1, cChk).Value = ""
                    .Cells(1, cMemo).Value = item("Description")
                    ' New lines in a reconciled family are born
                    ' reconciled with the family's statement date.
                    .Cells(1, cRecon).Value = isRecon
                    .Cells(1, cReconDate).Value = IIf(isRecon, vReconDate, "")
                    .Cells(1, cIsSplit).Value = False
                    .Cells(1, cSplitTotal).Value = ""
                End With
            End If
        Next i

        ' The family's lines, found in one block, removed from the bottom
        ' up so the rows above keep their numbers
        Dim oldLineRows As Collection
        Dim oldLine As Long
        Dim checkID As String
        Set oldLineRows = modFinance.FindTableRowsWhere(tbl, "ParentTransID", parentTransID)
        For oldLine = oldLineRows.count To 1 Step -1
            i = oldLineRows(oldLine)
            checkID = Nz(tbl.ListRows(i).Range.Cells(1, cTID).Value, "")
            If Not usedChildIDs.Exists(checkID) Then
                tbl.ListRows(i).Delete
            End If
        Next oldLine

        ' The entry and its lines are saved: an error from here on is
        ' reported to the caller as one that came after the save.
        entryWritten = True
        SyncLoanTransferOnEdit parentTransID, splitItems, editDate

        modFinance.UnprotectSheet ws
        ShowEntryMode ws, "Split transaction updated.", modFinance.SEV_SUCCESS
        modFinance.ReprotectSheet ws
    End If

    SaveSplitTransaction = True
    Exit Function

NewSplitFail:
    errNum = Err.Number
    errDesc = Err.description
    RemoveWrittenRows tbl, writtenIDs
    Debug.Print "SaveSplitTransaction: the new split stopped at error " & errNum & " - " & errDesc & _
                "; the rows it added were taken out."
    Err.Raise errNum, "SaveSplitTransaction", errDesc
End Function

' ============================================================
' SYNC LOAN TRANSFER ON EDIT
' ============================================================

Private Sub SyncLoanTransferOnEdit(ByVal parentTransID As String, _
                                    ByRef splitItems As Collection, _
                                    ByVal editedDate As Date)
    Dim tbl As ListObject
    Dim i As Long
    Dim transferRowIndex As Long
    Dim found As Boolean
    Dim newPrincipal As Double
    Dim newInterest As Double
    Dim item As Object
    Dim catID As String
    Dim errNum As Long, errDesc As String
    Dim amortRowIdx As Long
    Dim keptPaidAmount As Variant, keptPaidDate As Variant, keptExtra As Variant

    On Error GoTo SyncError
    amortRowIdx = 0

    On Error Resume Next
    Set tbl = ThisWorkbook.Worksheets(modFinance.SH_TRANSACTIONS) _
              .ListObjects(modFinance.TBL_TRANSACTIONS)
    On Error GoTo SyncError
    If tbl Is Nothing Then Exit Sub
    If tbl.ListRows.count = 0 Then Exit Sub

    Dim cAmt As Long, cTransDate As Long
    cAmt = tbl.ListColumns("Amount").Index
    cTransDate = tbl.ListColumns("TransDate").Index

    found = False
    i = FindLoanSideRow(tbl, parentTransID)
    If i > 0 Then
        transferRowIndex = i
        found = True
    End If

    If Not found Then
        Debug.Print "SyncLoanTransferOnEdit: " & parentTransID & " has no loan-side principal row; nothing synced."
        Exit Sub
    End If

    newPrincipal = 0
    newInterest = 0

    ' Every principal line counts: a payment that carried extra principal
    ' has a base line and an extra line in the same category.
    For i = 1 To splitItems.count
        Set item = splitItems(i)
        catID = CStr(item("CategoryID"))
        If catID = CAT_LOAN_PRINCIPAL Then
            newPrincipal = newPrincipal + CDbl(item("Amount"))
        ElseIf modFinance.IsLoanInterestCategoryID(catID) Then
            newInterest = newInterest + CDbl(item("Amount"))
        End If
    Next i

    ' The loan-side transfer follows the payment's principal and its date.
    tbl.ListRows(transferRowIndex).Range.Cells(1, cAmt).Value = modFinance.AsMoney(newPrincipal)
    tbl.ListRows(transferRowIndex).Range.Cells(1, cTransDate).Value = editedDate

    Dim tblAmort As ListObject
    On Error Resume Next
    Set tblAmort = ThisWorkbook.Worksheets(modFinance.SH_AMORTIZATION) _
                   .ListObjects(modFinance.TBL_AMORTIZATION)
    On Error GoTo SyncError
    If tblAmort Is Nothing Then Exit Sub

    Dim cAmortTID As Long, cPrincipal As Long
    Dim cExtraPrincipal As Long, cPaidAmount As Long, cPaidDate As Long
    cAmortTID = tblAmort.ListColumns("TransID").Index
    cPrincipal = tblAmort.ListColumns("Principal").Index
    cExtraPrincipal = tblAmort.ListColumns("ExtraPrincipal").Index
    cPaidAmount = tblAmort.ListColumns("PaidAmount").Index
    cPaidDate = tblAmort.ListColumns("PaidDate").Index

    ' The amortization row follows too. Extra principal is whatever the
    ' principal lines pay over the row's scheduled principal; a change in
    ' it moves this row's ending balance and the unpaid rows after it, the
    ' same recomputation posting runs.
    For i = 1 To tblAmort.ListRows.count
        If Nz(tblAmort.ListRows(i).Range.Cells(1, cAmortTID).Value, "") = parentTransID Then
            Dim origPrincipal As Double, oldExtra As Double, newExtra As Double, extraDelta As Double
            Dim amortAcctID As String, amortID As String
            origPrincipal = CDbl(Nz(tblAmort.ListRows(i).Range.Cells(1, cPrincipal).Value, 0))
            oldExtra = modFinance.AsMoney(CDbl(Nz(tblAmort.ListRows(i).Range.Cells(1, cExtraPrincipal).Value, 0)))
            newExtra = modFinance.AsMoney(newPrincipal - origPrincipal)
            amortAcctID = CStr(Nz(tblAmort.ListRows(i).Range.Cells(1, _
                tblAmort.ListColumns("AccountID").Index).Value, ""))
            amortID = CStr(Nz(tblAmort.ListRows(i).Range.Cells(1, _
                tblAmort.ListColumns("AmortizationID").Index).Value, ""))
            ' What the row holds now, so a failed recalculation can put it back
            keptExtra = tblAmort.ListRows(i).Range.Cells(1, cExtraPrincipal).Value
            keptPaidAmount = tblAmort.ListRows(i).Range.Cells(1, cPaidAmount).Value
            keptPaidDate = tblAmort.ListRows(i).Range.Cells(1, cPaidDate).Value
            amortRowIdx = i
            tblAmort.ListRows(i).Range.Cells(1, cExtraPrincipal).Value = newExtra
            tblAmort.ListRows(i).Range.Cells(1, cPaidAmount).Value = modFinance.AsMoney(newPrincipal + newInterest)
            tblAmort.ListRows(i).Range.Cells(1, cPaidDate).Value = editedDate
            extraDelta = modFinance.AsMoney(newExtra - oldExtra)
            If Abs(extraDelta) >= 0.005 And amortAcctID <> "" And amortID <> "" Then
                ' A failure goes to the save's own message, after the save;
                ' the row is put back first (below), so saving again works
                ' the later rows out again
                modAmortization.RecalculateAmortizationFromPayment amortAcctID, amortID, extraDelta, True
            End If
            amortRowIdx = 0
            Exit For
        End If
    Next i

    Exit Sub

SyncError:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "SyncLoanTransferOnEdit error: " & errNum & " - " & errDesc & _
                "; the loan side of " & parentTransID & " may not follow the payment."
    ' The payment's schedule row goes back as it was: the later rows were
    ' not worked out again, and saving again then finds the change to make
    If amortRowIdx > 0 Then
        On Error Resume Next
        tblAmort.ListRows(amortRowIdx).Range.Cells(1, cExtraPrincipal).Value = keptExtra
        tblAmort.ListRows(amortRowIdx).Range.Cells(1, cPaidAmount).Value = keptPaidAmount
        tblAmort.ListRows(amortRowIdx).Range.Cells(1, cPaidDate).Value = keptPaidDate
        If Err.Number <> 0 Then
            Debug.Print "SyncLoanTransferOnEdit: the schedule row of " & parentTransID & _
                        " could not be put back: " & Err.Number & " - " & Err.description
        End If
        On Error GoTo 0
    End If
    Err.Raise errNum, "SyncLoanTransferOnEdit", errDesc
End Sub

' ------------------------------------------------------------
' LoanEditExtraExceedsBalance - True when the principal lines now in Split
' Line Entries carry more extra principal than the loan has left after this
' payment's scheduled principal. Mirrors the posting paths: the extra is
' what the principal lines pay over the amortization row's scheduled
' principal, and the limit is that row's ending balance before any extra.
' Returns the two figures for the refusal message. False when the payment
' has no amortization row.
' ------------------------------------------------------------
Private Function LoanEditExtraExceedsBalance(ByVal parentTransID As String, _
                                             ByRef splitItems As Collection, _
                                             ByRef extraOut As Double, _
                                             ByRef limitOut As Double) As Boolean
    LoanEditExtraExceedsBalance = False
    extraOut = 0
    limitOut = 0

    Dim tblAmort As ListObject
    Set tblAmort = modFinance.GetTable(modFinance.TBL_AMORTIZATION)
    If tblAmort Is Nothing Then Exit Function

    Dim idx As Long
    idx = FindAmortizationRowByTransID(tblAmort, parentTransID)
    If idx = 0 Then Exit Function

    Dim newPrincipal As Double, k As Long
    For k = 1 To splitItems.count
        If CStr(splitItems(k)("CategoryID")) = CAT_LOAN_PRINCIPAL Then
            newPrincipal = newPrincipal + CDbl(splitItems(k)("Amount"))
        End If
    Next k

    With tblAmort.ListRows(idx).Range
        extraOut = modFinance.AsMoney(newPrincipal - _
            CDbl(Nz(.Cells(1, tblAmort.ListColumns("Principal").Index).Value, 0)))
        limitOut = modFinance.AsMoney( _
            CDbl(Nz(.Cells(1, tblAmort.ListColumns("EndingBalance").Index).Value, 0)) + _
            CDbl(Nz(.Cells(1, tblAmort.ListColumns("ExtraPrincipal").Index).Value, 0)))
    End With
    If extraOut > limitOut + 0.005 Then LoanEditExtraExceedsBalance = True
End Function

' ------------------------------------------------------------
' FindTransactionRow - the table row index of a transaction, or 0.
' ------------------------------------------------------------
Private Function FindTransactionRow(tbl As ListObject, ByVal transID As String) As Long
    FindTransactionRow = 0
    If tbl Is Nothing Or transID = "" Then Exit Function
    ' The ID column is read in one block
    FindTransactionRow = modFinance.FindTableRow(tbl, "TransID", transID)
End Function

' ------------------------------------------------------------
' RemoveWrittenRows - takes out the rows of tbl_Transactions with the given
' TransIDs (a new entry that failed part way), so that saving it again
' cannot leave a second copy. Each row is found by its ID.
' ------------------------------------------------------------
Private Sub RemoveWrittenRows(tbl As ListObject, ids As Collection)
    Dim k As Long, r As Long
    Dim errNum As Long, errDesc As String
    If tbl Is Nothing Or ids Is Nothing Then Exit Sub
    On Error GoTo RemoveFail
    For k = ids.count To 1 Step -1
        r = FindTransactionRow(tbl, CStr(ids(k)))
        If r > 0 Then tbl.ListRows(r).Delete
    Next k
    Exit Sub

RemoveFail:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "RemoveWrittenRows error: " & errNum & " - " & errDesc & _
                "; check the register for a partly saved entry."
End Sub

' ------------------------------------------------------------
' ShowRegisterAfterChange - after a delete or an undo has made its change:
' clears the form, draws the register again and shows the message. A
' failure here leaves the change as made and prints one Immediate line.
' ------------------------------------------------------------
Private Sub ShowRegisterAfterChange(ws As Worksheet, ByVal msg As String, ByVal sev As Long)
    Dim errNum As Long, errDesc As String
    On Error GoTo ShowFail
    ClearEntryForm
    RefreshAccountRegisterGrid
    modFinance.UnprotectSheet ws
    ShowEntryMode ws, msg, sev
    modFinance.ReprotectSheet ws
    Exit Sub

ShowFail:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "ShowRegisterAfterChange error: " & errNum & " - " & errDesc & _
                "; the change was made, the register was not fully drawn again."
    On Error Resume Next
    modFinance.ReprotectSheet ws
End Sub

' ------------------------------------------------------------
' FindLoanSideRow - the row index of the TransferIn entry linked to an
' entry: a loan payment's principal entry on the loan's own register
' (linked to the payment's parent), or a transfer's receiving side
' (linked to the transfer's out side). 0 when there is none.
' ------------------------------------------------------------
Private Function FindLoanSideRow(tbl As ListObject, ByVal parentTransID As String) As Long
    FindLoanSideRow = 0
    If tbl Is Nothing Or parentTransID = "" Then Exit Function
    ' The linked and type columns are read in one block
    FindLoanSideRow = modFinance.FindTableRowWhere(tbl, "LinkedTransID", parentTransID, _
                                                   "TransType", "TransferIn")
End Function

' ------------------------------------------------------------
' FindAmortizationRowByTransID - the amortization row a posted loan payment
' marked paid (its TransID is the payment's parent), or 0.
' ------------------------------------------------------------
Private Function FindAmortizationRowByTransID(tblAmort As ListObject, ByVal transID As String) As Long
    FindAmortizationRowByTransID = 0
    If tblAmort Is Nothing Or transID = "" Then Exit Function
    Dim cAmortTID As Long, i As Long
    cAmortTID = tblAmort.ListColumns("TransID").Index
    For i = 1 To tblAmort.ListRows.count
        If Nz(tblAmort.ListRows(i).Range.Cells(1, cAmortTID).Value, "") = transID Then
            FindAmortizationRowByTransID = i
            Exit Function
        End If
    Next i
End Function

' ============================================================
' DELETE SELECTED TRANSACTION
' ============================================================
' Deletes what was entered together: a transfer's two sides, a split
' and its lines, a loan payment's parent, lines and principal entry
' (from either register). Nothing is deleted while any part of it is
' reconciled. A loan payment's delete is the reverse of its post: the
' amortization row returns to unpaid and the scheduled payment is due
' again on that row's date. Snapshots everything into the module-level
' undo buffer (see UndoLastTransactionDelete), then deletes.

Public Sub DeleteSelectedTransaction()
    Dim ws As Worksheet
    Dim tbl As ListObject
    Dim transID As String
    Dim i As Long
    Dim isSplitParent As Boolean
    Dim transType As String
    Dim linkedTransID As String
    Dim accountID As String
    Dim errNum As Long
    Dim errDesc As String

    On Error GoTo ErrorHandler

    Set ws = ThisWorkbook.Worksheets(modFinance.SH_ACCOUNT_REGISTER)

    transID = Nz(ws.Range(NR_SELECTED_ID).Value, "")
    If transID = "" Then
        MsgBox "Please select a transaction to delete.", vbExclamation, "Delete"
        Exit Sub
    End If

    Set tbl = modFinance.GetTable(modFinance.TBL_TRANSACTIONS)
    If tbl Is Nothing Then Exit Sub

    Dim cType As Long
    Dim cLinked As Long, cIsSplit As Long, cAcct As Long
    cType = tbl.ListColumns("TransType").Index
    cLinked = tbl.ListColumns("LinkedTransID").Index
    cIsSplit = tbl.ListColumns("IsSplitParent").Index
    cAcct = tbl.ListColumns("AccountID").Index

    Dim foundRow As Long
    foundRow = FindTransactionRow(tbl, transID)
    If foundRow = 0 Then
        MsgBox "That transaction could not be found.", vbExclamation, "Delete"
        Exit Sub
    End If
    With tbl.ListRows(foundRow).Range
        transType = Nz(.Cells(1, cType).Value, "")
        isSplitParent = modFinance.IsYesOrTrue(.Cells(1, cIsSplit).Value)
        linkedTransID = Nz(.Cells(1, cLinked).Value, "")
        accountID = Nz(.Cells(1, cAcct).Value, "")
    End With

    ' ---- The family: the split parent this entry belongs to (the row
    ' itself, or the payment a loan-side principal entry links to), its
    ' lines, and its principal entry on the loan's register. A transfer's
    ' receiving side links to a plain sending entry, never a split parent,
    ' so it is told apart here. ----
    Dim parentIdx As Long, parentID As String, loanSideIdx As Long
    parentIdx = 0
    parentID = ""
    loanSideIdx = 0
    If isSplitParent Then
        parentIdx = foundRow
        parentID = transID
        loanSideIdx = FindLoanSideRow(tbl, transID)
    ElseIf transType = "TransferIn" And linkedTransID <> "" Then
        Dim linkIdx As Long
        linkIdx = FindTransactionRow(tbl, linkedTransID)
        If linkIdx > 0 Then
            If modFinance.IsYesOrTrue(tbl.ListRows(linkIdx).Range.Cells(1, cIsSplit).Value) Then
                parentIdx = linkIdx
                parentID = linkedTransID
                loanSideIdx = foundRow
            End If
        End If
    End If
    Dim isLoanFamily As Boolean
    isLoanFamily = (parentIdx > 0 And loanSideIdx > 0)

    ' ---- Collect the rows that go together ----
    Dim targetIdx As Collection
    Set targetIdx = New Collection
    Dim lineCount As Long
    lineCount = 0

    If parentIdx > 0 Then
        ' The parent and the principal entry first, then the lines: the
        ' reconciled check names the first reconciled row it meets.
        targetIdx.Add parentIdx
        If loanSideIdx > 0 Then targetIdx.Add loanSideIdx
        Dim lineRow As Variant
        For Each lineRow In modFinance.FindTableRowsWhere(tbl, "ParentTransID", parentID)
            targetIdx.Add CLng(lineRow)
            lineCount = lineCount + 1
        Next lineRow
    ElseIf (transType = "TransferOut" Or transType = "TransferIn") And linkedTransID <> "" Then
        Dim rowTID As String
        Dim ids As Variant
        ids = modFinance.ReadTableColumn(tbl, "TransID")
        If IsArray(ids) Then
            For i = 1 To UBound(ids, 1)
                rowTID = Nz(ids(i, 1), "")
                If rowTID = transID Or rowTID = linkedTransID Then
                    targetIdx.Add i
                End If
            Next i
        End If
    Else
        targetIdx.Add foundRow
    End If

    ' ---- Nothing is deleted while any part of it is reconciled ----
    Dim reconWhy As String
    reconWhy = ReconciledPartOf(tbl, targetIdx, foundRow, parentIdx, parentID, loanSideIdx)
    If reconWhy <> "" Then
        MsgBox "This can't be deleted: " & reconWhy & "." & vbCrLf & vbCrLf & _
               "Undo Last Reconciliation on the Bank Reconciliation sheet returns a " & _
               "statement's entries to unreconciled.", vbExclamation, "Delete"
        Exit Sub
    End If

    ' ---- A loan payment: its amortization row and scheduled payment ----
    Dim loanAcctID As String, loanName As String, payerAcctID As String
    Dim tblAmort As ListObject
    Dim amortIdx As Long, amortID As String
    Dim amortSchedDate As Variant
    Dim schedIdx As Long
    Dim tblSched As ListObject
    Dim batchStarted As Boolean
    loanAcctID = ""
    loanName = ""
    payerAcctID = ""
    amortIdx = 0
    amortID = ""
    amortSchedDate = Empty
    schedIdx = 0
    batchStarted = False

    If isLoanFamily Then
        loanAcctID = Nz(tbl.ListRows(loanSideIdx).Range.Cells(1, cAcct).Value, "")
        loanName = modFinance.GetAccountName(loanAcctID)
        payerAcctID = Nz(tbl.ListRows(parentIdx).Range.Cells(1, cAcct).Value, "")
        Set tblAmort = modFinance.GetTable(modFinance.TBL_AMORTIZATION)
        amortIdx = FindAmortizationRowByTransID(tblAmort, parentID)
        If amortIdx > 0 Then
            amortID = Nz(tblAmort.ListRows(amortIdx).Range.Cells(1, _
                tblAmort.ListColumns("AmortizationID").Index).Value, "")
            amortSchedDate = tblAmort.ListRows(amortIdx).Range.Cells(1, _
                tblAmort.ListColumns("ScheduledDate").Index).Value

            ' A payment that paid the loan off ended its scheduled payment
            ' and removed the rows after it; half of that cannot be undone.
            Dim loanIsHeloc As Boolean
            If LoanIsPaidOff(loanAcctID, tblAmort, loanIsHeloc) Then
                If loanIsHeloc Then
                    MsgBox "This payment paid off " & loanName & " and ended its scheduled payment, " & _
                           "so it can't be deleted here.", vbExclamation, "Delete"
                Else
                    MsgBox "This payment paid off " & loanName & " and ended its scheduled payment, " & _
                           "so it can't be deleted here. To reverse it, rebuild the schedule in the " & _
                           "Loan Wizard.", vbExclamation, "Delete"
                End If
                Exit Sub
            End If

            ' Only the most recent payment: each delete moves the schedule
            ' back one payment, so older ones are reached in order.
            If LaterPaidRowExists(tblAmort, loanAcctID, amortIdx) Then
                MsgBox "Only the most recent payment of " & loanName & " can be deleted. " & _
                       "Delete the later payment(s) first.", vbExclamation, "Delete"
                Exit Sub
            End If

            Set tblSched = modFinance.GetTable(modFinance.TBL_SCHEDULED)
            schedIdx = FindLoanScheduleRow(tblSched, loanAcctID)
        End If
    End If

    ' ---- Confirm, in the words of what will happen ----
    Dim confirmMsg As String
    If isLoanFamily Then
        confirmMsg = "Delete this loan payment (" & lineCount & " line(s) and its principal entry on " & _
                     loanName & ")?"
        If amortIdx > 0 Then
            confirmMsg = confirmMsg & vbCrLf & vbCrLf & "Its amortization row returns to unpaid"
            If schedIdx > 0 And IsDate(amortSchedDate) Then
                confirmMsg = confirmMsg & " and the payment is due again on " & _
                             modFinance.FormatDateShort(CDate(amortSchedDate)) & "."
            Else
                confirmMsg = confirmMsg & "."
            End If
        Else
            confirmMsg = confirmMsg & vbCrLf & vbCrLf & loanName & "'s scheduled payment is not changed."
        End If
    ElseIf parentIdx > 0 Then
        confirmMsg = "Delete this split transaction and its " & lineCount & " line(s)?"
    ElseIf (transType = "TransferOut" Or transType = "TransferIn") And linkedTransID <> "" Then
        confirmMsg = "Delete this transfer? Both sides (out and in) will be removed."
    Else
        confirmMsg = "Delete this transaction?"
    End If

    If MsgBox(confirmMsg, vbYesNo + vbQuestion, "Confirm Delete") = vbNo Then
        Exit Sub
    End If

    ' ---- Snapshot for Undo (values only; formula columns rebuild themselves) ----
    Dim undoWhen As String
    undoWhen = ""
    On Error Resume Next
    undoWhen = modFinance.FormatDateShort(CDate(tbl.ListRows(foundRow).Range.Cells(1, _
               tbl.ListColumns("TransDate").Index).Value))
    On Error GoTo ErrorHandler
    SnapshotRowsForUndo tbl, targetIdx, _
        Nz(tbl.ListRows(foundRow).Range.Cells(1, _
           tbl.ListColumns("PayeeName").Index).Value, "(no payee)") & _
        IIf(undoWhen = "", "", " on " & undoWhen), _
        accountID

    ClearUndoLoanState
    mUndoPayerAcctID = payerAcctID
    If amortIdx > 0 Then
        With tblAmort.ListRows(amortIdx).Range
            mUndoAmortID = amortID
            mUndoAmortTransID = parentID
            mUndoLoanAcctID = loanAcctID
            If IsDate(.Cells(1, tblAmort.ListColumns("PaidDate").Index).Value) Then
                mUndoAmortPaidDate = CDate(.Cells(1, tblAmort.ListColumns("PaidDate").Index).Value)
            Else
                mUndoAmortPaidDate = Date
            End If
            mUndoAmortPaidAmt = modFinance.AsMoney(CDbl(Nz(.Cells(1, tblAmort.ListColumns("PaidAmount").Index).Value, 0)))
            mUndoAmortExtra = modFinance.AsMoney(CDbl(Nz(.Cells(1, tblAmort.ListColumns("ExtraPrincipal").Index).Value, 0)))
        End With
        If schedIdx > 0 Then
            With tblSched.ListRows(schedIdx).Range
                mUndoSchedID = Nz(.Cells(1, tblSched.ListColumns("ScheduleID").Index).Value, "")
                mUndoSchedDebtType = Nz(.Cells(1, tblSched.ListColumns("DebtPaymentType").Index).Value, "")
                mUndoSchedNextDue = .Cells(1, tblSched.ListColumns("NextDueDate").Index).Value
                mUndoSchedLastDate = .Cells(1, tblSched.ListColumns("LastPostedDate").Index).Value
                mUndoSchedLastPayee = .Cells(1, tblSched.ListColumns("LastPostedPayee").Index).Value
                mUndoSchedLastAmt = .Cells(1, tblSched.ListColumns("LastPostedAmount").Index).Value
            End With
        End If
    End If

    modFinance.BeginBatch
    batchStarted = True

    ' ---- Delete the rows, highest index first ----
    Dim delArr() As Long
    ReDim delArr(1 To targetIdx.count)
    For i = 1 To targetIdx.count
        delArr(i) = targetIdx(i)
    Next i
    Dim j As Long, tmpIdx As Long
    For i = 1 To UBound(delArr) - 1
        For j = i + 1 To UBound(delArr)
            If delArr(j) > delArr(i) Then
                tmpIdx = delArr(i): delArr(i) = delArr(j): delArr(j) = tmpIdx
            End If
        Next j
    Next i
    Dim lastDeleted As Long
    lastDeleted = 0
    For i = 1 To UBound(delArr)
        If delArr(i) <> lastDeleted Then      ' guard duplicate indices
            tbl.ListRows(delArr(i)).Delete
            lastDeleted = delArr(i)
        End If
    Next i

    ' ---- The reverse of the post: row unpaid again, schedule due again ----
    Dim schedNote As String
    schedNote = ""
    If amortIdx > 0 Then
        If modAmortization.ReturnAmortizationToUnpaid(amortID) Then
            If schedIdx > 0 And IsDate(amortSchedDate) Then
                StepLoanScheduleBack tblSched, schedIdx, loanAcctID, CDate(amortSchedDate), _
                    LatestPaidDateFor(tblAmort, loanAcctID)
                schedNote = "  " & loanName & "'s payment is due again on " & _
                            modFinance.FormatDateShort(CDate(amortSchedDate)) & "."
            End If
        Else
            Debug.Print "DeleteSelectedTransaction: amortization row " & amortID & " was not returned to unpaid."
            mUndoAmortID = ""
            mUndoSchedID = ""
        End If
    End If

    modFinance.EndBatch
    batchStarted = False

    ' The delete is made; what follows only shows it
    If isLoanFamily Then
        ShowRegisterAfterChange ws, "Loan payment deleted." & schedNote & _
                                "  Undo Delete can restore it (only the most recent delete).", modFinance.SEV_SUCCESS
    Else
        ShowRegisterAfterChange ws, "Transaction deleted.  Undo Delete can restore it (only the most recent delete).", _
                                modFinance.SEV_SUCCESS
    End If

    ' The forecast of every account the family touched: this register's,
    ' and for a loan payment the loan's and the paying account's.
    If ForecastWanted(accountID, loanAcctID, payerAcctID) Then
        modCashFlow.RefreshCashFlowForecast
    End If

    Exit Sub

ErrorHandler:
    errNum = Err.Number
    errDesc = Err.description
    On Error Resume Next
    If batchStarted Then modFinance.EndBatch
    Debug.Print "DeleteSelectedTransaction error: " & errNum & " - " & errDesc
    MsgBox "This transaction couldn't be deleted because of an unexpected error (" & _
           modFinance.ErrorDetail(errNum, errDesc) & "). Please try again.", vbCritical, "Delete"
End Sub

' ------------------------------------------------------------
' ForecastWanted - True when the cash flow forecast follows any of the
' given accounts (blanks are skipped).
' ------------------------------------------------------------
Private Function ForecastWanted(ByVal acct1 As String, ByVal acct2 As String, ByVal acct3 As String) As Boolean
    ForecastWanted = False
    If acct1 <> "" Then
        If modCashFlow.ShouldRefreshForecast(acct1) Then ForecastWanted = True: Exit Function
    End If
    If acct2 <> "" Then
        If modCashFlow.ShouldRefreshForecast(acct2) Then ForecastWanted = True: Exit Function
    End If
    If acct3 <> "" Then
        If modCashFlow.ShouldRefreshForecast(acct3) Then ForecastWanted = True: Exit Function
    End If
End Function

' ------------------------------------------------------------
' ReconciledPartOf - names the first reconciled row among the rows a
' delete would remove, in the user's terms ("the receiving side in ZZ
' Savings is reconciled"), or "" when none is. The selected row, the
' payment's parent, its lines, its principal entry and a transfer's other
' side are each described from where the user is looking.
' ------------------------------------------------------------
Private Function ReconciledPartOf(tbl As ListObject, rowIdxColl As Collection, _
                                  ByVal foundRow As Long, ByVal parentIdx As Long, _
                                  ByVal parentID As String, ByVal loanSideIdx As Long) As String
    ReconciledPartOf = ""
    Dim cRecon As Long, cParent As Long, cType As Long, cAcct As Long
    cRecon = tbl.ListColumns("IsReconciled").Index
    cParent = tbl.ListColumns("ParentTransID").Index
    cType = tbl.ListColumns("TransType").Index
    cAcct = tbl.ListColumns("AccountID").Index

    ' The selected row itself comes first, wherever it sits in the list.
    If modFinance.IsYesOrTrue(tbl.ListRows(foundRow).Range.Cells(1, cRecon).Value) Then
        ReconciledPartOf = "this entry is reconciled"
        Exit Function
    End If

    Dim k As Long, idx As Long
    Dim acctName As String
    For k = 1 To rowIdxColl.count
        idx = rowIdxColl(k)
        If modFinance.IsYesOrTrue(tbl.ListRows(idx).Range.Cells(1, cRecon).Value) Then
            acctName = modFinance.GetAccountName(Nz(tbl.ListRows(idx).Range.Cells(1, cAcct).Value, ""))
            If idx = foundRow Then
                ReconciledPartOf = "this entry is reconciled"
            ElseIf idx = loanSideIdx Then
                ReconciledPartOf = "its principal entry in " & acctName & " is reconciled"
            ElseIf idx = parentIdx Then
                ReconciledPartOf = "the payment in " & acctName & " is reconciled"
            ElseIf parentID <> "" And Nz(tbl.ListRows(idx).Range.Cells(1, cParent).Value, "") = parentID Then
                If foundRow = parentIdx Then
                    ReconciledPartOf = "one of its split lines is reconciled"
                Else
                    ReconciledPartOf = "a line of the payment in " & acctName & " is reconciled"
                End If
            ElseIf Nz(tbl.ListRows(idx).Range.Cells(1, cType).Value, "") = "TransferIn" Then
                ReconciledPartOf = "the receiving side in " & acctName & " is reconciled"
            Else
                ReconciledPartOf = "the sending side in " & acctName & " is reconciled"
            End If
            Exit Function
        End If
    Next k
End Function

' ------------------------------------------------------------
' LoanIsPaidOff - True when the loan's payoff date is recorded, or when no
' unpaid amortization row is left for it (a payoff removes the rows after
' the final payment and ends the scheduled payment).
' ------------------------------------------------------------
Private Function LoanIsPaidOff(ByVal loanAcctID As String, tblAmort As ListObject, _
                               ByRef isHeloc As Boolean) As Boolean
    LoanIsPaidOff = False
    isHeloc = False
    If loanAcctID = "" Then Exit Function

    Dim tblLoan As ListObject, i As Long
    Set tblLoan = modFinance.GetTable(modFinance.TBL_LOAN)
    If Not tblLoan Is Nothing Then
        For i = 1 To tblLoan.ListRows.count
            If CStr(Nz(tblLoan.ListRows(i).Range.Cells(1, tblLoan.ListColumns("AccountID").Index).Value, "")) = loanAcctID Then
                isHeloc = (UCase(Trim(CStr(Nz(tblLoan.ListRows(i).Range.Cells(1, _
                    tblLoan.ListColumns("LoanType").Index).Value, "")))) = "HELOC")
                If IsDate(tblLoan.ListRows(i).Range.Cells(1, tblLoan.ListColumns("ActualPayoffDate").Index).Value) Then
                    LoanIsPaidOff = True
                    Exit Function
                End If
                Exit For
            End If
        Next i
    End If

    If tblAmort Is Nothing Then Exit Function
    Dim cAcct As Long, cPaid As Long, cProj As Long
    cAcct = tblAmort.ListColumns("AccountID").Index
    cPaid = tblAmort.ListColumns("IsPaid").Index
    cProj = tblAmort.ListColumns("IsProjection").Index
    For i = 1 To tblAmort.ListRows.count
        With tblAmort.ListRows(i).Range
            If CStr(Nz(.Cells(1, cAcct).Value, "")) = loanAcctID Then
                If Not modFinance.IsYesOrTrue(.Cells(1, cProj).Value) Then
                    If Not modFinance.IsYesOrTrue(.Cells(1, cPaid).Value) Then Exit Function
                End If
            End If
        End With
    Next i
    LoanIsPaidOff = True
End Function

' ------------------------------------------------------------
' LaterPaidRowExists - True when the loan has a paid amortization row with
' a higher payment number than the given row.
' ------------------------------------------------------------
Private Function LaterPaidRowExists(tblAmort As ListObject, ByVal loanAcctID As String, _
                                    ByVal amortIdx As Long) As Boolean
    LaterPaidRowExists = False
    If tblAmort Is Nothing Or amortIdx = 0 Then Exit Function
    Dim cAcct As Long, cPaid As Long, cProj As Long, cPayNo As Long
    cAcct = tblAmort.ListColumns("AccountID").Index
    cPaid = tblAmort.ListColumns("IsPaid").Index
    cProj = tblAmort.ListColumns("IsProjection").Index
    cPayNo = tblAmort.ListColumns("PaymentNumber").Index

    Dim thisNo As Long, i As Long
    thisNo = CLng(Nz(tblAmort.ListRows(amortIdx).Range.Cells(1, cPayNo).Value, 0))
    For i = 1 To tblAmort.ListRows.count
        If i <> amortIdx Then
            With tblAmort.ListRows(i).Range
                If CStr(Nz(.Cells(1, cAcct).Value, "")) = loanAcctID Then
                    If Not modFinance.IsYesOrTrue(.Cells(1, cProj).Value) Then
                        If modFinance.IsYesOrTrue(.Cells(1, cPaid).Value) Then
                            If CLng(Nz(.Cells(1, cPayNo).Value, 0)) > thisNo Then
                                LaterPaidRowExists = True
                                Exit Function
                            End If
                        End If
                    End If
                End If
            End With
        End If
    Next i
End Function

' ------------------------------------------------------------
' LatestPaidDateFor - the latest PaidDate among the loan's paid
' amortization rows, or Empty when none is paid.
' ------------------------------------------------------------
Private Function LatestPaidDateFor(tblAmort As ListObject, ByVal loanAcctID As String) As Variant
    LatestPaidDateFor = Empty
    If tblAmort Is Nothing Then Exit Function
    Dim cAcct As Long, cPaid As Long, cPaidDate As Long, i As Long
    Dim v As Variant
    cAcct = tblAmort.ListColumns("AccountID").Index
    cPaid = tblAmort.ListColumns("IsPaid").Index
    cPaidDate = tblAmort.ListColumns("PaidDate").Index
    For i = 1 To tblAmort.ListRows.count
        With tblAmort.ListRows(i).Range
            If CStr(Nz(.Cells(1, cAcct).Value, "")) = loanAcctID Then
                If modFinance.IsYesOrTrue(.Cells(1, cPaid).Value) Then
                    v = .Cells(1, cPaidDate).Value
                    If IsDate(v) Then
                        If IsEmpty(LatestPaidDateFor) Then
                            LatestPaidDateFor = CDate(v)
                        ElseIf CDate(v) > LatestPaidDateFor Then
                            LatestPaidDateFor = CDate(v)
                        End If
                    End If
                End If
            End If
        End With
    Next i
End Function

' ------------------------------------------------------------
' FindLoanScheduleRow - the row index of the loan's active scheduled
' payment (a loan's amortization series or a HELOC's payment), or 0.
' ------------------------------------------------------------
Private Function FindLoanScheduleRow(tblSched As ListObject, ByVal loanAcctID As String) As Long
    FindLoanScheduleRow = 0
    If tblSched Is Nothing Or loanAcctID = "" Then Exit Function
    Dim cLinked As Long, cDebtType As Long, cActive As Long, i As Long
    Dim debtType As String
    cLinked = tblSched.ListColumns("LinkedDebtAccountID").Index
    cDebtType = tblSched.ListColumns("DebtPaymentType").Index
    cActive = tblSched.ListColumns("IsActive").Index
    For i = 1 To tblSched.ListRows.count
        With tblSched.ListRows(i).Range
            debtType = Nz(.Cells(1, cDebtType).Value, "")
            If Nz(.Cells(1, cLinked).Value, "") = loanAcctID And _
               (debtType = "Amortization Schedule" Or debtType = "HELOC") And _
               modFinance.IsYesOrTrue(.Cells(1, cActive).Value) Then
                FindLoanScheduleRow = i
                Exit Function
            End If
        End With
    Next i
End Function

' ------------------------------------------------------------
' StepLoanScheduleBack - the reverse of what posting did to the scheduled
' payment: Next Due Date returns to the deleted payment's scheduled date
' (keeping the series' anchor day), the last-posted fields fall back to
' the payment before it, and the loan record's Next Due Date follows.
' Leaves the date alone when it is already on or before that date.
' ------------------------------------------------------------
Private Sub StepLoanScheduleBack(tblSched As ListObject, ByVal schedIdx As Long, _
                                 ByVal loanAcctID As String, ByVal dueAgain As Date, _
                                 ByVal prevPaidDate As Variant)
    If tblSched Is Nothing Or schedIdx = 0 Then Exit Sub
    Dim rowRng As Range
    Set rowRng = tblSched.ListRows(schedIdx).Range

    Dim curDue As Variant, freq As String, anchorDay As Long
    curDue = rowRng.Cells(1, tblSched.ListColumns("NextDueDate").Index).Value
    freq = CStr(Nz(rowRng.Cells(1, tblSched.ListColumns("Frequency").Index).Value, "Monthly"))
    If freq = "" Then freq = "Monthly"

    Dim moveIt As Boolean
    moveIt = True
    If IsDate(curDue) Then
        If CDate(curDue) <= dueAgain Then moveIt = False
    End If
    If moveIt Then
        anchorDay = modFinance.FillScheduleAnchor(rowRng, tblSched)
        modFinance.SetScheduleDates rowRng, tblSched, dueAgain, freq, anchorDay
        modFinance.SyncAccountNextDueDate loanAcctID, _
            CStr(Nz(rowRng.Cells(1, tblSched.ListColumns("DebtPaymentType").Index).Value, "")), dueAgain
    Else
        Debug.Print "StepLoanScheduleBack: " & loanAcctID & " is already due on or before " & _
            modFinance.FormatDateShort(dueAgain) & "; date left as it is."
    End If

    If IsDate(prevPaidDate) Then
        rowRng.Cells(1, tblSched.ListColumns("LastPostedDate").Index).Value = CDate(prevPaidDate)
    Else
        rowRng.Cells(1, tblSched.ListColumns("LastPostedDate").Index).Value = ""
    End If
    rowRng.Cells(1, tblSched.ListColumns("LastPostedPayee").Index).Value = ""
    rowRng.Cells(1, tblSched.ListColumns("LastPostedAmount").Index).Value = ""
End Sub

' ------------------------------------------------------------
' ClearUndoLoanState - empties the loan part of the undo buffer.
' ------------------------------------------------------------
Private Sub ClearUndoLoanState()
    mUndoAmortID = ""
    mUndoAmortTransID = ""
    mUndoAmortPaidDate = Date
    mUndoAmortPaidAmt = 0
    mUndoAmortExtra = 0
    mUndoLoanAcctID = ""
    mUndoPayerAcctID = ""
    mUndoSchedID = ""
    mUndoSchedDebtType = ""
    mUndoSchedNextDue = Empty
    mUndoSchedLastDate = Empty
    mUndoSchedLastPayee = Empty
    mUndoSchedLastAmt = Empty
End Sub

' ------------------------------------------------------------
' IsAmortizationRowPaid - True when the amortization row is marked paid.
' ------------------------------------------------------------
Private Function IsAmortizationRowPaid(ByVal amortizationID As String) As Boolean
    IsAmortizationRowPaid = False
    If amortizationID = "" Then Exit Function
    Dim tblAmort As ListObject, i As Long
    Set tblAmort = modFinance.GetTable(modFinance.TBL_AMORTIZATION)
    If tblAmort Is Nothing Then Exit Function
    For i = 1 To tblAmort.ListRows.count
        If Nz(tblAmort.ListRows(i).Range.Cells(1, tblAmort.ListColumns("AmortizationID").Index).Value, "") = amortizationID Then
            IsAmortizationRowPaid = modFinance.IsYesOrTrue( _
                tblAmort.ListRows(i).Range.Cells(1, tblAmort.ListColumns("IsPaid").Index).Value)
            Exit Function
        End If
    Next i
End Function

' ------------------------------------------------------------
' SnapshotRowsForUndo - copies the given table rows (values)
' into the module-level undo buffer. Called by
' DeleteSelectedTransaction just before it deletes.
' ------------------------------------------------------------
Private Sub SnapshotRowsForUndo(tbl As ListObject, _
                                rowIdxColl As Collection, _
                                ByVal labelText As String, _
                                ByVal accountID As String)
    Dim c As Long, k As Long

    mUndoColCount = tbl.ListColumns.count
    ReDim mUndoColNames(1 To mUndoColCount)
    For c = 1 To mUndoColCount
        mUndoColNames(c) = tbl.ListColumns(c).Name
    Next c

    Set mUndoRows = New Collection
    Dim seen As Object
    Set seen = CreateObject("Scripting.Dictionary")

    For k = 1 To rowIdxColl.count
        Dim rIdx As Long
        rIdx = rowIdxColl(k)
        If Not seen.Exists(CStr(rIdx)) Then
            seen(CStr(rIdx)) = True
            Dim vals() As Variant
            ReDim vals(1 To mUndoColCount)
            For c = 1 To mUndoColCount
                vals(c) = tbl.ListRows(rIdx).Range.Cells(1, c).Value
            Next c
            mUndoRows.Add vals
        End If
    Next k

    mUndoLabel = labelText
    mUndoAccountID = accountID
End Sub

' ------------------------------------------------------------
' UndoLastTransactionDelete - restores the rows removed by the
' most recent DeleteSelectedTransaction in this session.
' Assigned to btnARUndoDelete in 'Account Register'
'
' - Columns are matched by NAME, so it survives schema tweaks.
' - Cells whose target is a table formula column (MonthStart,
'   SignedAmount) are skipped; the calculated column refills.
' - If any snapshotted TransID now exists again (only possible
'   when the deleted row held the highest ID and a new one was
'   created since), the restored set is consistently re-ID'd:
'   TransID / ParentTransID / LinkedTransID inside the set are
'   remapped together.
' - A deleted loan payment comes back whole: its amortization row
'   is marked paid again (with its extra principal) and its
'   scheduled payment returns to where the post had left it.
' ------------------------------------------------------------
Public Sub UndoLastTransactionDelete()
    Dim ws As Worksheet
    Dim tbl As ListObject
    Dim i As Long, c As Long
    Dim batchStarted As Boolean
    Dim errNum As Long
    Dim errDesc As String

    On Error GoTo ErrorHandler

    If mUndoRows Is Nothing Then
        MsgBox "There is no deleted transaction to restore.", vbInformation, "Undo Delete"
        Exit Sub
    End If
    If mUndoRows.count = 0 Then
        MsgBox "There is no deleted transaction to restore.", vbInformation, "Undo Delete"
        Exit Sub
    End If

    ' The payment's amortization row must still be free: posted again
    ' after the delete, it belongs to the newer payment.
    If mUndoAmortID <> "" Then
        If IsAmortizationRowPaid(mUndoAmortID) Then
            MsgBox "That loan payment was posted again after it was deleted, so the deleted " & _
                   "copy can't be restored. Delete the newer payment first if you want this one back.", _
                   vbExclamation, "Undo Delete"
            Exit Sub
        End If
    End If

    If MsgBox("Restore the last deleted transaction?" & vbCrLf & vbCrLf & _
              mUndoLabel & vbCrLf & _
              "(" & mUndoRows.count & " row(s) will be re-added)", _
              vbYesNo + vbQuestion, "Undo Delete") = vbNo Then Exit Sub

    Set ws = ThisWorkbook.Worksheets(modFinance.SH_ACCOUNT_REGISTER)

    Set tbl = modFinance.GetTable(modFinance.TBL_TRANSACTIONS)
    If tbl Is Nothing Then Exit Sub

    ' ---- Map snapshot columns to CURRENT table columns by name ----
    Dim colMap() As Long
    ReDim colMap(1 To mUndoColCount)
    For c = 1 To mUndoColCount
        colMap(c) = 0
        On Error Resume Next
        colMap(c) = tbl.ListColumns(mUndoColNames(c)).Index
        On Error GoTo ErrorHandler
        If colMap(c) = 0 Then
            Debug.Print "UndoLastTransactionDelete: column not found, skipped: " & mUndoColNames(c)
        End If
    Next c

    ' Locate the ID columns within the SNAPSHOT layout
    Dim sTID As Long, sParent As Long, sLinked As Long
    sTID = 0: sParent = 0: sLinked = 0
    For c = 1 To mUndoColCount
        If mUndoColNames(c) = "TransID" Then sTID = c
        If mUndoColNames(c) = "ParentTransID" Then sParent = c
        If mUndoColNames(c) = "LinkedTransID" Then sLinked = c
    Next c

    modFinance.BeginBatch
    batchStarted = True

    ' ---- Build existing-ID set + current max TXN number (one read) ----
    Dim existingIDs As Object
    Set existingIDs = CreateObject("Scripting.Dictionary")
    existingIDs.CompareMode = vbTextCompare
    Dim maxNum As Long
    maxNum = 0

    If tbl.ListRows.count > 0 And sTID > 0 Then
        Dim idArr As Variant
        idArr = tbl.ListColumns("TransID").DataBodyRange.Value
        Dim r As Long
        If IsArray(idArr) Then
            For r = 1 To UBound(idArr, 1)
                Dim oneID As String
                oneID = Nz(idArr(r, 1), "")
                If oneID <> "" Then
                    existingIDs(oneID) = True
                    If Left$(oneID, 4) = "TXN-" And IsNumeric(Mid$(oneID, 5)) Then
                        If CLng(Mid$(oneID, 5)) > maxNum Then maxNum = CLng(Mid$(oneID, 5))
                    End If
                End If
            Next r
        Else
            oneID = Nz(idArr, "")
            If oneID <> "" Then
                existingIDs(oneID) = True
                If Left$(oneID, 4) = "TXN-" And IsNumeric(Mid$(oneID, 5)) Then
                    maxNum = CLng(Mid$(oneID, 5))
                End If
            End If
        End If
    End If

    ' A number issued before, even one a delete freed, is never issued again
    If modFinance.LastIDIssued("TXN-") > maxNum Then maxNum = modFinance.LastIDIssued("TXN-")

    ' ---- Detect collisions and build a consistent remap ----
    Dim remap As Object
    Set remap = CreateObject("Scripting.Dictionary")
    remap.CompareMode = vbTextCompare

    Dim rowVals As Variant
    If sTID > 0 Then
        For i = 1 To mUndoRows.count
            rowVals = mUndoRows(i)
            Dim oldID As String
            oldID = Nz(rowVals(sTID), "")
            If oldID <> "" Then
                If existingIDs.Exists(oldID) Then
                    maxNum = maxNum + 1
                    remap(oldID) = "TXN-" & Format(maxNum, "000000")
                    modFinance.NoteIDIssued "TXN-", maxNum
                    Debug.Print "UndoLastTransactionDelete: TransID " & oldID & _
                                " reused meanwhile; restoring as " & remap(oldID)
                End If
            End If
        Next i
    End If

    ' ---- Re-add each row ----
    For i = 1 To mUndoRows.count
        rowVals = mUndoRows(i)

        ' Apply remap to intra-set ID references
        If remap.count > 0 Then
            If sTID > 0 Then
                If remap.Exists(Nz(rowVals(sTID), "")) Then rowVals(sTID) = remap(Nz(rowVals(sTID), ""))
            End If
            If sParent > 0 Then
                If remap.Exists(Nz(rowVals(sParent), "")) Then rowVals(sParent) = remap(Nz(rowVals(sParent), ""))
            End If
            If sLinked > 0 Then
                If remap.Exists(Nz(rowVals(sLinked), "")) Then rowVals(sLinked) = remap(Nz(rowVals(sLinked), ""))
            End If
        End If

        Dim newRow As ListRow
        Set newRow = tbl.ListRows.Add
        For c = 1 To mUndoColCount
            If colMap(c) > 0 Then
                If Not newRow.Range.Cells(1, colMap(c)).HasFormula Then
                    newRow.Range.Cells(1, colMap(c)).Value = rowVals(c)
                End If
            End If
        Next c
    Next i

    ' ---- A loan payment: mark its row paid again, schedule forward again ----
    Dim restoredNote As String
    restoredNote = ""
    If mUndoAmortID <> "" Then
        Dim parentNow As String
        parentNow = mUndoAmortTransID
        If remap.Exists(parentNow) Then parentNow = remap(parentNow)
        If modAmortization.MarkAmortizationPaid(mUndoAmortID, mUndoAmortPaidDate, _
                mUndoAmortPaidAmt, parentNow, mUndoAmortExtra) Then
            restoredNote = "  Its amortization row is paid again"
        Else
            Debug.Print "UndoLastTransactionDelete: amortization row " & mUndoAmortID & " could not be marked paid."
        End If

        If mUndoSchedID <> "" Then
            Dim tblSched As ListObject, k As Long
            Set tblSched = modFinance.GetTable(modFinance.TBL_SCHEDULED)
            If Not tblSched Is Nothing Then
                For k = 1 To tblSched.ListRows.count
                    If Nz(tblSched.ListRows(k).Range.Cells(1, tblSched.ListColumns("ScheduleID").Index).Value, "") = mUndoSchedID Then
                        With tblSched.ListRows(k).Range
                            If IsDate(mUndoSchedNextDue) Then
                                Dim freqU As String
                                freqU = CStr(Nz(.Cells(1, tblSched.ListColumns("Frequency").Index).Value, "Monthly"))
                                If freqU = "" Then freqU = "Monthly"
                                modFinance.SetScheduleDates tblSched.ListRows(k).Range, tblSched, _
                                    CDate(mUndoSchedNextDue), freqU, modFinance.FillScheduleAnchor(tblSched.ListRows(k).Range, tblSched)
                                modFinance.SyncAccountNextDueDate mUndoLoanAcctID, mUndoSchedDebtType, CDate(mUndoSchedNextDue)
                                restoredNote = restoredNote & " and its scheduled payment is back on " & _
                                    modFinance.FormatDateShort(CDate(mUndoSchedNextDue))
                            End If
                            .Cells(1, tblSched.ListColumns("LastPostedDate").Index).Value = mUndoSchedLastDate
                            .Cells(1, tblSched.ListColumns("LastPostedPayee").Index).Value = mUndoSchedLastPayee
                            .Cells(1, tblSched.ListColumns("LastPostedAmount").Index).Value = mUndoSchedLastAmt
                        End With
                        Exit For
                    End If
                Next k
            End If
        End If
        If restoredNote <> "" Then restoredNote = restoredNote & "."
    End If

    modFinance.EndBatch
    batchStarted = False

    ' The rows are back: the buffer is used up before anything else runs,
    ' so nothing can restore them a second time.
    Dim undoAcct As String, undoLoan As String, undoPayer As String
    undoAcct = mUndoAccountID
    undoLoan = mUndoLoanAcctID
    undoPayer = mUndoPayerAcctID
    Set mUndoRows = Nothing
    mUndoLabel = ""
    mUndoAccountID = ""
    ClearUndoLoanState

    ShowRegisterAfterChange ws, "Transaction restored." & restoredNote, modFinance.SEV_SUCCESS

    If ForecastWanted(undoAcct, undoLoan, undoPayer) Then
        modCashFlow.RefreshCashFlowForecast
    End If

    Exit Sub

ErrorHandler:
    errNum = Err.Number
    errDesc = Err.description
    On Error Resume Next
    If batchStarted Then modFinance.EndBatch
    Debug.Print "UndoLastTransactionDelete error: " & errNum & " - " & errDesc
    MsgBox "The transaction couldn't be restored because of an unexpected error (" & _
           modFinance.ErrorDetail(errNum, errDesc) & ")." & vbCrLf & _
           "The undo buffer was kept; you can try again.", vbCritical, "Undo Delete"
End Sub

' ============================================================
' MAKE RECURRING - Create Scheduled Transaction
' ============================================================

Private Sub CreateScheduledFromTransaction(ws As Worksheet)
    Dim tbl As ListObject
    Dim newRow As ListRow
    Dim scheduleID As String
    Dim sourceType As String
    Dim frequency As String
    Dim nextDueDate As Date
    Dim entryType As String
    Dim amount As Double
    Dim anchorN As Long
    Dim entryDateVal As Variant
    Dim errNum As Long, errDesc As String

    On Error Resume Next
    Set tbl = ThisWorkbook.Worksheets(modFinance.SH_SCHEDULED) _
              .ListObjects(modFinance.TBL_SCHEDULED)
    On Error GoTo 0

    If tbl Is Nothing Then
        MsgBox "This transaction couldn't be made recurring. Please try again.", vbExclamation, "Make Recurring"
        Exit Sub
    End If

    entryType = Nz(ws.Range(NR_ENTRY_TYPE).Value, "Charge")
    If entryType = "Credit Card Payment" Or entryType = "Loan Payment" Then
        Debug.Print "CreateScheduledFromTransaction: a " & entryType & " is not made recurring here."
        Exit Sub
    End If

    ' From here a failure takes out whatever of the schedule was written,
    ' so no half-made schedule is left behind, and is passed to the caller.
    On Error GoTo ScheduleFail
    scheduleID = modFinance.GetNextScheduleID()
    amount = CDbl(Nz(ws.Range(NR_ENTRY_AMOUNT).Value, 0))
    ' A split is saved at its lines' total, which the Amount may not show
    ' (it can be left blank); the schedule takes the same total.
    If mSplitMode Then
        Dim lineTotal As Double, lineItem As Variant
        lineTotal = 0
        For Each lineItem In ReadSplitEditorLines(ws)
            lineTotal = lineTotal + CDbl(lineItem("Amount"))
        Next lineItem
        amount = lineTotal
    End If

    Select Case entryType
        Case "Credit"
            sourceType = "Income"
        Case "Transfer"
            sourceType = "Transfer"
        Case Else
            sourceType = "Bill"
    End Select

    frequency = Nz(ws.Range(NR_ENTRY_FREQ).Value, "Monthly")

    ' The anchor day - the day of the month the schedule falls on - is the
    ' day of the Next Due Date typed. A Next Due Date that is the one Make
    ' Recurring filled in from the transaction keeps the transaction's day,
    ' so a transaction on the 31st recurs on the 31st (a shorter month's
    ' last day) even when the date shown falls in a shorter month.
    entryDateVal = ws.Range(NR_ENTRY_DATE).Value
    If IsDate(ws.Range(NR_ENTRY_NEXTDUE).Value) Then
        nextDueDate = CDate(ws.Range(NR_ENTRY_NEXTDUE).Value)
        anchorN = Day(nextDueDate)
        If IsDate(entryDateVal) Then
            If DateDiff("d", modFinance.CalculateNextDueDate(CDate(entryDateVal), frequency, _
                              Day(CDate(entryDateVal))), nextDueDate) = 0 Then
                anchorN = Day(CDate(entryDateVal))
            End If
        End If
    Else
        anchorN = Day(CDate(entryDateVal))
        nextDueDate = modFinance.CalculateNextDueDate(CDate(entryDateVal), frequency, anchorN)
    End If

    ' Split parents have no single category -- leave empty so the posting
    ' layer routes to the split template.
    Dim catID As String
    If mSplitMode Then
        catID = ""
    Else
        catID = GetCategoryIDByName(Nz(ws.Range(NR_ENTRY_CATEGORY).Value, ""))
    End If

    ' The schedule tables keep the absolute direction: an income series is
    ' stored negative, and a split line is negative when it credits.  The
    ' entry form's amount and lines are relative to the entry type, so a
    ' Credit flips on the way in.
    Dim lineSign As Double
    If sourceType = "Income" Then lineSign = -1 Else lineSign = 1

    Set newRow = tbl.ListRows.Add
    With newRow.Range
        .Cells(1, tbl.ListColumns("ScheduleID").Index).Value = scheduleID
        .Cells(1, tbl.ListColumns("SourceType").Index).Value = sourceType
        .Cells(1, tbl.ListColumns("AccountID").Index).Value = mCurrentAccountID
        .Cells(1, tbl.ListColumns("PayeeName").Index).Value = FormPayee(ws)
        .Cells(1, tbl.ListColumns("Amount").Index).Value = modFinance.AsMoney(Abs(amount) * lineSign)
        .Cells(1, tbl.ListColumns("AmountType").Index).Value = "Fixed"
        .Cells(1, tbl.ListColumns("CategoryID").Index).Value = catID
        .Cells(1, tbl.ListColumns("Memo").Index).Value = FormMemo(ws)
        .Cells(1, tbl.ListColumns("IsActive").Index).Value = True
        .Cells(1, tbl.ListColumns("CreatedDate").Index).Value = Date
    End With
    modFinance.SetScheduleDates newRow.Range, tbl, nextDueDate, frequency, anchorN

    If entryType = "Transfer" Then
        Dim destID As String
        destID = GetAccountIDByName(Nz(ws.Range(NR_ENTRY_DEST).Value, ""))
        If destID <> "" Then
            On Error Resume Next
            newRow.Range.Cells(1, tbl.ListColumns("DestinationAccountID").Index).Value = destID
            On Error GoTo ScheduleFail
        End If
    End If

    ' If this was a split transaction, persist the Split Line Entries to
    ' tbl_SplitTemplates so future scheduled postings produce split children.
    Dim splitLinesWritten As Long
    splitLinesWritten = 0

    If mSplitMode Then
        Dim tblSplit As ListObject
        On Error Resume Next
        Set tblSplit = ThisWorkbook.Worksheets(modFinance.SH_SPLIT_TEMPLATES) _
                       .ListObjects(modFinance.TBL_SPLIT_TEMPLATES)
        On Error GoTo ScheduleFail

        If Not tblSplit Is Nothing Then
            Dim splitItems As Collection
            Set splitItems = ReadSplitEditorLines(ws)

            Dim i As Long
            For i = 1 To splitItems.count
                Dim item As Object
                Set item = splitItems(i)

                Dim templateLineID As String
                templateLineID = modFinance.GetNextTemplateLineID()

                Dim splitRow As ListRow
                Set splitRow = tblSplit.ListRows.Add
                With splitRow.Range
                    .Cells(1, tblSplit.ListColumns("TemplateLineID").Index).Value = templateLineID
                    .Cells(1, tblSplit.ListColumns("ScheduleID").Index).Value = scheduleID
                    .Cells(1, tblSplit.ListColumns("CategoryID").Index).Value = item("CategoryID")
                    .Cells(1, tblSplit.ListColumns("Description").Index).Value = Nz(item("Description"), "")
                    .Cells(1, tblSplit.ListColumns("AmountType").Index).Value = "Fixed"
                    .Cells(1, tblSplit.ListColumns("FixedAmount").Index).Value = modFinance.AsMoney(CDbl(item("Amount")) * lineSign)
                    .Cells(1, tblSplit.ListColumns("SortOrder").Index).Value = i
                    .Cells(1, tblSplit.ListColumns("IsActive").Index).Value = True
                End With
                splitLinesWritten = splitLinesWritten + 1
            Next i
        End If
    End If

    ' The schedule is made; what follows only tells the user so.
    On Error GoTo 0
    Dim confirmBody As String
    confirmBody = "Scheduled transaction created." & vbCrLf & vbCrLf & _
                  "Frequency: " & frequency & vbCrLf & _
                  "Next Due: " & modFinance.FormatDateShort(nextDueDate)
    If splitLinesWritten > 0 Then
        confirmBody = confirmBody & vbCrLf & _
                      "Split lines saved: " & splitLinesWritten
    End If
    ' Twice Monthly falls on the Settings paydays; with none set it uses
    ' the 1st and the 15th, and the user is told so.
    If modFinance.FrequencyStepKind(frequency) = "TwiceMonthly" Then
        Dim tmDay1 As Long, tmDay2 As Long
        If modFinance.TwiceMonthlyDays(tmDay1, tmDay2) = 0 Then
            confirmBody = confirmBody & vbCrLf & vbCrLf & modScheduler.TwiceMonthlyDefaultsText()
        End If
    End If
    MsgBox confirmBody, vbInformation, "Make Recurring"
    Exit Sub

ScheduleFail:
    errNum = Err.Number
    errDesc = Err.description
    RemoveStartedSchedule scheduleID
    Debug.Print "CreateScheduledFromTransaction: the schedule stopped at error " & errNum & " - " & errDesc & _
                "; what it had written was taken out."
    Err.Raise errNum, "CreateScheduledFromTransaction", errDesc
End Sub

' ------------------------------------------------------------
' RemoveStartedSchedule - takes out a schedule Make Recurring began and
' could not finish: any split lines saved for it and its row in the
' schedule table, each found by the schedule's ID.
' ------------------------------------------------------------
Private Sub RemoveStartedSchedule(ByVal scheduleID As String)
    Dim tbl As ListObject
    Dim lineRows As Collection
    Dim k As Long, r As Long
    Dim errNum As Long, errDesc As String

    If scheduleID = "" Then Exit Sub
    On Error GoTo RemoveFail
    Set tbl = modFinance.GetTable(modFinance.TBL_SPLIT_TEMPLATES)
    If Not tbl Is Nothing Then
        Set lineRows = modFinance.FindTableRowsWhere(tbl, "ScheduleID", scheduleID)
        For k = lineRows.count To 1 Step -1
            tbl.ListRows(lineRows(k)).Delete
        Next k
    End If
    Set tbl = modFinance.GetTable(modFinance.TBL_SCHEDULED)
    If Not tbl Is Nothing Then
        r = modFinance.FindTableRow(tbl, "ScheduleID", scheduleID)
        If r > 0 Then tbl.ListRows(r).Delete
    End If
    Exit Sub

RemoveFail:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "RemoveStartedSchedule error: " & errNum & " - " & errDesc & _
                "; check Schedule & Pay Bills for a partly saved scheduled transaction."
End Sub

' ------------------------------------------------------------
' RecurringWanted - True when Save is to make the entry recurring: the
' Make Recurring box is checked and the entry is not a card or loan
' payment (those are scheduled from Account Manager and Schedule & Pay
' Bills).
' ------------------------------------------------------------
Private Function RecurringWanted(ws As Worksheet, ByVal entryType As String) As Boolean
    RecurringWanted = False
    If entryType = "Credit Card Payment" Or entryType = "Loan Payment" Then Exit Function
    RecurringWanted = modFinance.IsYesOrTrue(ws.Range(NR_ENTRY_RECUR).Value)
End Function

' ------------------------------------------------------------
' MakeRecurringRefused - what would stop Make Recurring is checked before
' the entry itself is saved, so an entry is never saved without the
' schedule asked for with it: Social Security Monthly needs the Date of
' Birth that sets its payday, and a Next Due Date typed on the form must
' fall after the transaction's own date (an empty one is worked out from
' that date, one period on). Tells the user and returns True when the
' save is to stop.
' ------------------------------------------------------------
Private Function MakeRecurringRefused(ws As Worksheet, ByVal entryType As String) As Boolean
    Dim frequency As String
    Dim entryDate As Date, nextDue As Date

    MakeRecurringRefused = False
    If Not RecurringWanted(ws, entryType) Then Exit Function

    frequency = Trim$(modFinance.CellKey(ws.Range(NR_ENTRY_FREQ).Value))
    If frequency = "" Then frequency = "Monthly"
    If modFinance.FrequencyStepKind(frequency) = "SocialSecurity" Then
        If Not IsDate(modFinance.GetConfigValueWithDefault("Config_DateOfBirth", "")) Then
            MsgBox "Social Security Monthly needs a Date of Birth on Settings, which sets your " & _
                   "payday. Enter it there first, or choose Monthly.", vbExclamation, "Make Recurring"
            MakeRecurringRefused = True
            Exit Function
        End If
    End If

    If Not IsDate(ws.Range(NR_ENTRY_NEXTDUE).Value) Then Exit Function
    entryDate = CDate(ws.Range(NR_ENTRY_DATE).Value)
    nextDue = CDate(ws.Range(NR_ENTRY_NEXTDUE).Value)
    If Int(nextDue) <= Int(entryDate) Then
        MsgBox "The Next Due Date must be after this transaction's date, " & _
               modFinance.FormatDateShort(entryDate) & ".", vbExclamation, "Make Recurring"
        MakeRecurringRefused = True
    End If
End Function

' ------------------------------------------------------------
' OfferRecurringPayday - Make Recurring on Twice Monthly or Social
' Security Monthly with a Next Due Date that is not one of the paydays:
' the user is asked, as on Schedule & Pay Bills, whether the schedule
' starts on the next payday instead. On Yes the form's Next Due Date takes
' the payday, which the schedule is then made from.
' ------------------------------------------------------------
Private Sub OfferRecurringPayday(ws As Worksheet, ByVal entryType As String)
    Dim frequency As String
    Dim nextDue As Date, startOn As Date
    Dim eventsWereOn As Boolean

    If Not RecurringWanted(ws, entryType) Then Exit Sub
    If Not IsDate(ws.Range(NR_ENTRY_NEXTDUE).Value) Then Exit Sub
    frequency = Trim$(modFinance.CellKey(ws.Range(NR_ENTRY_FREQ).Value))
    If frequency = "" Then frequency = "Monthly"
    nextDue = CDate(ws.Range(NR_ENTRY_NEXTDUE).Value)
    startOn = modScheduler.PaydayStartDate(nextDue, frequency)
    If Int(startOn) = Int(nextDue) Then Exit Sub

    eventsWereOn = Application.EnableEvents
    Application.EnableEvents = False
    modFinance.UnprotectSheet ws
    ws.Range(NR_ENTRY_NEXTDUE).Value = startOn
    modFinance.ReprotectSheet ws
    Application.EnableEvents = eventsWereOn
End Sub

' ------------------------------------------------------------
' FormPayee, FormMemo - the form's Payee/Payer and Memo as a save stores
' them: without spaces before or after, so "Grocer " and "Grocer" are one
' payee in the Payee list and in payee memory.
' ------------------------------------------------------------
Private Function FormPayee(ws As Worksheet) As String
    FormPayee = Trim$(modFinance.CellKey(ws.Range(NR_ENTRY_PAYEE).Value))
End Function

Private Function FormMemo(ws As Worksheet) As String
    FormMemo = Trim$(modFinance.CellKey(ws.Range(NR_ENTRY_MEMO).Value))
End Function

' ------------------------------------------------------------
' StoredDateDiffers, StoredTextDiffers - whether a value the form is
' about to save differs from the one the register holds: dates by the
' day, text without regard to spaces before or after.
' ------------------------------------------------------------
Private Function StoredDateDiffers(ByVal storedValue As Variant, ByVal formDate As Date) As Boolean
    StoredDateDiffers = True
    If Not IsDate(storedValue) Then Exit Function
    StoredDateDiffers = (Int(CDate(storedValue)) <> Int(formDate))
End Function

Private Function StoredTextDiffers(ByVal storedValue As Variant, ByVal formText As String) As Boolean
    StoredTextDiffers = (Trim$(modFinance.CellKey(storedValue)) <> Trim$(formText))
End Function

' ------------------------------------------------------------
' SplitLinesChanged - True when the split lines on the form are not the
' lines the register holds for this entry: a line added or removed, or a
' line whose category or amount differs (a line's description is its
' memo and does not count). A stored line's amount is read relative to
' the parent's type, as the form shows it.
' ------------------------------------------------------------
Private Function SplitLinesChanged(tbl As ListObject, ByVal parentTransID As String, _
                                   ByVal parentType As String, splitItems As Collection) As Boolean
    Dim storedRows As Collection
    Dim k As Long, r As Long
    Dim cAmt As Long, cType As Long, cCatID As Long
    Dim childID As String
    Dim storedAmt As Double

    SplitLinesChanged = True
    Set storedRows = modFinance.FindTableRowsWhere(tbl, "ParentTransID", parentTransID)
    If storedRows.count <> splitItems.count Then Exit Function

    cAmt = tbl.ListColumns("Amount").Index
    cType = tbl.ListColumns("TransType").Index
    cCatID = tbl.ListColumns("CategoryID").Index
    For k = 1 To splitItems.count
        childID = CStr(splitItems(k)("ChildTransID"))
        If childID = "" Then Exit Function
        r = FindTransactionRow(tbl, childID)
        If r = 0 Then Exit Function
        storedAmt = modFinance.AsMoney(CDbl(Nz(tbl.ListRows(r).Range.Cells(1, cAmt).Value, 0)))
        If Nz(tbl.ListRows(r).Range.Cells(1, cType).Value, "") <> parentType Then storedAmt = -storedAmt
        If storedAmt <> modFinance.AsMoney(CDbl(splitItems(k)("Amount"))) Then Exit Function
        If Nz(tbl.ListRows(r).Range.Cells(1, cCatID).Value, "") <> CStr(splitItems(k)("CategoryID")) Then Exit Function
    Next k
    SplitLinesChanged = False
End Function

' ------------------------------------------------------------
' ReconciledChangeConfirmed - an edit that changes the date, the payee,
' the category or a split line of a reconciled entry is asked about
' first, No selected; so is a change that reaches the entry's other side
' (a transfer's or card payment's receiving side, a loan payment's
' principal entry) when only that side is reconciled. A change of memo or
' check number alone is not asked about. True when nothing of the kind is
' changing, or the answer is Yes. Each saver calls it after its last
' refusal and before its first write.
' ------------------------------------------------------------
Private Function ReconciledChangeConfirmed(ByVal ownReconciled As Boolean, ByVal ownChanged As Boolean, _
                                           ByVal otherReconciled As Boolean, ByVal otherChanged As Boolean, _
                                           ByVal otherAcctID As String) As Boolean
    Dim askText As String

    ReconciledChangeConfirmed = True
    askText = ""
    If ownReconciled Then
        If ownChanged Then askText = "This entry is reconciled. Change it anyway?"
    End If
    If askText = "" Then
        If otherReconciled Then
            If otherChanged Then
                askText = "This entry's other side, in " & modFinance.GetAccountName(otherAcctID) & _
                          ", is reconciled. Change it anyway?"
            End If
        End If
    End If
    If askText = "" Then Exit Function
    If MsgBox(askText, vbYesNo + vbExclamation + vbDefaultButton2, "Save") = vbNo Then
        ReconciledChangeConfirmed = False
    End If
End Function

' ============================================================
' REFRESH ACCOUNT REGISTER GRID
' ============================================================

Public Sub RefreshAccountRegisterGrid()
    Dim ws As Worksheet
    Dim tbl As ListObject
    Dim gridHeader As Range
    Dim gridFirstRow As Long, gridFirstCol As Long
    Dim acctID As String, acctClass As String
    Dim openBal As Double
    Dim dateRange As String, statusFilter As String
    Dim startDate As Date, endDate As Date, todayDate As Date
    Dim hasSearch As Boolean
    Dim searchText As String
    Dim errNum As Long
    Dim errDesc As String
    Dim batchStarted As Boolean
    Dim gridVals() As Variant, idVals() As Variant

    If mGridRowLimit = 0 Then mGridRowLimit = DEFAULT_GRID_ROWS

    On Error GoTo ErrorHandler

    Set ws = ThisWorkbook.Worksheets(modFinance.SH_ACCOUNT_REGISTER)

    Set gridHeader = ws.Range(NR_GRID_HEADER)
    gridFirstRow = gridHeader.row + 1
    gridFirstCol = gridHeader.Column

    ' Reset scroll position to grid header area (made once the sheet
    ' shows when a navigation button is showing it)
    On Error Resume Next
    modFinance.ScrollWindow gridHeader.row, 1
    On Error GoTo ErrorHandler

    ' Read filter values
    Dim acctName As String
    acctName = Nz(ws.Range(NR_ACCT).Value, "")
    If acctName = "" Or acctName = "Select Account..." Then
        modFinance.BeginBatch
        batchStarted = True
        modFinance.UnprotectSheet ws
        modTheme.ResetGridCells ws, gridFirstRow, _
                                 gridFirstRow + DEFAULT_GRID_ROWS - 1, _
                                 gridFirstCol, _
                                 gridFirstCol + AR_GC_RECONCILED
        ws.Range(ws.Cells(gridFirstRow, gridFirstCol + AR_GC_TRANSID), _
                 ws.Cells(gridFirstRow + DEFAULT_GRID_ROWS - 1, _
                          gridFirstCol + AR_GC_TRANSID)).ClearContents
        modTheme.HideGridTail ws, gridFirstRow, _
                               gridFirstRow + DEFAULT_GRID_ROWS - 1, _
                               gridFirstRow - 1
        modFinance.ReprotectSheet ws
        modFinance.EndBatch
        batchStarted = False
        Exit Sub
    End If

    acctID = GetCurrentAccountID(ws)
    If acctID = "" Then
        modFinance.BeginBatch
        batchStarted = True
        modFinance.UnprotectSheet ws
        modTheme.ResetGridCells ws, gridFirstRow, _
                                 gridFirstRow + DEFAULT_GRID_ROWS - 1, _
                                 gridFirstCol, _
                                 gridFirstCol + AR_GC_RECONCILED
        ws.Range(ws.Cells(gridFirstRow, gridFirstCol + AR_GC_TRANSID), _
                 ws.Cells(gridFirstRow + DEFAULT_GRID_ROWS - 1, _
                          gridFirstCol + AR_GC_TRANSID)).ClearContents
        modTheme.HideGridTail ws, gridFirstRow, _
                               gridFirstRow + DEFAULT_GRID_ROWS - 1, _
                               gridFirstRow - 1
        modFinance.ReprotectSheet ws
        modFinance.EndBatch
        batchStarted = False
        Exit Sub
    End If

    acctClass = GetAccountClass(acctID)

    ' Get opening balance
    Dim tblAcct As ListObject
    On Error Resume Next
    Set tblAcct = ThisWorkbook.Worksheets(modFinance.SH_ACCOUNTS) _
                  .ListObjects(modFinance.TBL_ACCOUNTS)
    On Error GoTo ErrorHandler

    openBal = 0
    If Not tblAcct Is Nothing Then
        Dim cAID As Long, cOB As Long
        cAID = tblAcct.ListColumns("AccountID").Index
        cOB = tblAcct.ListColumns("OpeningBalance").Index
        Dim ai As Long
        For ai = 1 To tblAcct.ListRows.count
            If Nz(tblAcct.ListRows(ai).Range.Cells(1, cAID).Value, "") = acctID Then
                openBal = CDbl(Nz(tblAcct.ListRows(ai).Range.Cells(1, cOB).Value, 0))
                Exit For
            End If
        Next ai
    End If

    ' Get transaction table
    On Error Resume Next
    Set tbl = ThisWorkbook.Worksheets(modFinance.SH_TRANSACTIONS) _
              .ListObjects(modFinance.TBL_TRANSACTIONS)
    On Error GoTo ErrorHandler
    If tbl Is Nothing Then
        modFinance.BeginBatch
        batchStarted = True
        modFinance.UnprotectSheet ws
        modTheme.ResetGridCells ws, gridFirstRow, _
                                 gridFirstRow + DEFAULT_GRID_ROWS - 1, _
                                 gridFirstCol, _
                                 gridFirstCol + AR_GC_RECONCILED
        ws.Range(ws.Cells(gridFirstRow, gridFirstCol + AR_GC_TRANSID), _
                 ws.Cells(gridFirstRow + DEFAULT_GRID_ROWS - 1, _
                          gridFirstCol + AR_GC_TRANSID)).ClearContents
        modTheme.HideGridTail ws, gridFirstRow, _
                               gridFirstRow + DEFAULT_GRID_ROWS - 1, _
                               gridFirstRow - 1
        modFinance.ReprotectSheet ws
        modFinance.EndBatch
        batchStarted = False
        Exit Sub
    End If

    modFinance.BeginBatch
    batchStarted = True
    modFinance.UnprotectSheet ws

    ' Clear grid area (canonical helper)
    modTheme.ResetGridCells ws, gridFirstRow, _
                             gridFirstRow + DEFAULT_GRID_ROWS - 1, _
                             gridFirstCol, _
                             gridFirstCol + AR_GC_RECONCILED
    ws.Range(ws.Cells(gridFirstRow, gridFirstCol + AR_GC_TRANSID), _
             ws.Cells(gridFirstRow + DEFAULT_GRID_ROWS - 1, _
                      gridFirstCol + AR_GC_TRANSID)).ClearContents

    ' Read filters (an empty box reads as its widest choice)
    todayDate = CDate(ThisWorkbook.names("Config_TodayNonVol").RefersToRange.Value)
    dateRange = Nz(ws.Range("EntryDateRange").Value, "All Dates")
    statusFilter = Nz(ws.Range("EntryStatusRange").Value, "All Transactions")

    ' The first and last day listed. Current Month and Current Year end
    ' with the month or the year; the other choices have no last day.
    endDate = DateSerial(9999, 12, 31)
    Select Case dateRange
        Case "Current Month"
            startDate = DateSerial(Year(todayDate), Month(todayDate), 1)
            endDate = DateSerial(Year(todayDate), Month(todayDate) + 1, 0)
        Case "Current Year"
            startDate = DateSerial(Year(todayDate), 1, 1)
            endDate = DateSerial(Year(todayDate), 12, 31)
        Case "Last 3 Months"
            startDate = DateAdd("m", -3, todayDate)
        Case "Last 12 Months"
            startDate = DateAdd("m", -12, todayDate)
        Case Else  ' "All Dates"
            startDate = DateSerial(1900, 1, 1)
    End Select

    ' A search is active whenever the search box holds text, and its
    ' matches are found again at every redraw.
    Dim searchResults As Range
    Set searchResults = ws.Range(NR_SEARCH_RESULTS)
    searchText = Trim$(modFinance.CellKey(ws.Range(NR_SEARCH).Value))
    hasSearch = (searchText <> "")
    If hasSearch Then
        BuildSearchResults ws, LCase$(searchText)
    ElseIf Application.WorksheetFunction.CountA(searchResults) > 0 Then
        searchResults.ClearContents
    End If

    ' Build search ID lookup if active (the list read in one block)
    Dim searchDict As Object
    If hasSearch Then
        Set searchDict = CreateObject("Scripting.Dictionary")
        Dim sr As Long
        Dim sVals As Variant
        Dim sVal As String
        sVals = searchResults.Value
        For sr = 1 To UBound(sVals, 1)
            sVal = Nz(sVals(sr, 1), "")
            If sVal <> "" Then searchDict(sVal) = True
        Next sr
    End If

    ' Build category cache
    Dim catCache As Object
    Set catCache = BuildCategoryCache()

    ' Column indices
    Dim cTID As Long, cParent As Long, cTransDate As Long, cAcct As Long
    Dim cPayee As Long, cAmt As Long, cType As Long, cCatID As Long
    Dim cChk As Long, cRec As Long, cSplit As Long, cSplitTotal As Long

    cTID = tbl.ListColumns("TransID").Index
    cParent = tbl.ListColumns("ParentTransID").Index
    cTransDate = tbl.ListColumns("TransDate").Index
    cAcct = tbl.ListColumns("AccountID").Index
    cPayee = tbl.ListColumns("PayeeName").Index
    cAmt = tbl.ListColumns("Amount").Index
    cType = tbl.ListColumns("TransType").Index
    cCatID = tbl.ListColumns("CategoryID").Index
    cChk = tbl.ListColumns("CheckNumber").Index
    cRec = tbl.ListColumns("IsReconciled").Index
    cSplit = tbl.ListColumns("IsSplitParent").Index
    cSplitTotal = tbl.ListColumns("SplitTotal").Index

    ' ---- PASS 1: Collect matching rows into array ----
    Dim rowCount As Long
    rowCount = tbl.ListRows.count
    If rowCount = 0 Then GoTo FinishGrid

    ' Pre-read all data into memory for speed
    Dim dataArr As Variant
    dataArr = tbl.DataBodyRange.Value

    ' Collect qualifying row indices
    Dim matchCount As Long
    matchCount = 0
    ReDim matchIdx(1 To rowCount) As Long

    Dim ri As Long
    For ri = 1 To rowCount
        ' Must match account
        If Nz(dataArr(ri, cAcct), "") <> acctID Then GoTo NextRow
        ' Must be parent-level (not split child)
        If Nz(dataArr(ri, cParent), "") <> "" Then GoTo NextRow
        ' Must be in date range
        Dim txDate As Variant
        txDate = dataArr(ri, cTransDate)
        If Not IsDate(txDate) Then GoTo NextRow
        If CDate(txDate) < startDate Then GoTo NextRow
        If Int(CDate(txDate)) > endDate Then GoTo NextRow
        ' Status filter
        If statusFilter = "Unreconciled Only" Then
            If modFinance.IsYesOrTrue(dataArr(ri, cRec)) Then GoTo NextRow
        End If
        ' Search filter
        If hasSearch Then
            Dim tid As String
            tid = Nz(dataArr(ri, cTID), "")
            If Not searchDict.Exists(tid) Then GoTo NextRow
        End If

        matchCount = matchCount + 1
        matchIdx(matchCount) = ri
NextRow:
    Next ri

    If matchCount = 0 Then GoTo FinishGrid

    ' ---- PASS 2: Sort by Date asc, then TransID asc ----
    ' Entries with the same date and TransID keep their table order.
    Dim ii As Long
    SortRegisterRows matchIdx, matchCount, dataArr, cTransDate, cTID

    ' ---- PASS 3: Calculate adjusted opening balance ----
    ' Add the balance impact of transactions excluded from the
    ' visible grid (by date filter and/or by status filter) so
    ' the running balance starts at the correct point for what
    ' IS visible in the grid.
    Dim adjBal As Double
    adjBal = openBal

    For ri = 1 To rowCount
        ' Same account-and-parent gates as Pass 1
        If Nz(dataArr(ri, cAcct), "") <> acctID Then GoTo NextAdjRow
        If Nz(dataArr(ri, cParent), "") <> "" Then GoTo NextAdjRow

        Dim rDate As Variant
        rDate = dataArr(ri, cTransDate)
        If Not IsDate(rDate) Then GoTo NextAdjRow
        ' An entry dated after the last day listed is left out of the list
        ' and of the balance the list starts from: the balances shown are
        ' those of the period.
        If Int(CDate(rDate)) > endDate Then GoTo NextAdjRow

        ' Determine whether this row will be VISIBLE in the grid.
        ' If yes, skip (its impact is computed in Pass 4).
        ' If no, add its impact to adjBal so the running balance
        ' starts correctly for the visible rows.
        Dim isVisible As Boolean
        isVisible = True

        ' Date filter: rows before startDate are excluded
        If CDate(rDate) < startDate Then isVisible = False

        ' Status filter: reconciled rows are excluded when
        ' "Unreconciled Only" is active
        If isVisible And statusFilter = "Unreconciled Only" Then
            If modFinance.IsYesOrTrue(dataArr(ri, cRec)) Then isVisible = False
        End If

        ' (Search filter is intentionally not adjusted for. A
        ' running balance against a search-narrowed view is not
        ' meaningful; the running balance reflects the date and
        ' status filters only.)

        If isVisible Then GoTo NextAdjRow

        ' This row is excluded - add its impact to adjBal
        adjBal = adjBal + RegisterSignedAmount(dataArr, ri, cSplit, cSplitTotal, cAmt, cType, acctClass)
NextAdjRow:
    Next ri

    ' ---- PASS 4: Write grid rows with running balance ----
    Dim gridRow As Long, runBal As Double
    gridRow = 0
    runBal = modFinance.AsMoney(adjBal)   ' Money boundary: running balances are cents

    ' When more entries match than the list holds, the newest are listed,
    ' one row fewer than the list holds: its last row says so. The earlier
    ' matches count toward the balance the list starts from, as the
    ' entries the filters leave out do.
    Dim writeCount As Long, skipCount As Long
    writeCount = matchCount
    If matchCount > mGridRowLimit Then writeCount = mGridRowLimit - 1
    skipCount = matchCount - writeCount
    For ii = 1 To skipCount
        runBal = modFinance.AsMoney(runBal + RegisterSignedAmount(dataArr, matchIdx(ii), cSplit, _
                                                                  cSplitTotal, cAmt, cType, acctClass))
    Next ii

    ' The rows are built in memory, by column offset from the first grid
    ' column, and written in two blocks: the shown columns, and the hidden
    ' TransID column. The column between them is not written.
    ReDim gridVals(1 To writeCount, 1 To AR_GC_RECONCILED + 1)
    ReDim idVals(1 To writeCount, 1 To 1)

    For ii = skipCount + 1 To matchCount
        gridRow = gridRow + 1
        ri = matchIdx(ii)

        Dim txTID As String, txPayee As String, txType As String
        Dim txCatID As String, txChk As String
        Dim txAmt As Double, txIsSplit As Boolean, txIsRec As Boolean
        Dim dispAmt As Double

        txTID = Nz(dataArr(ri, cTID), "")
        txPayee = Nz(dataArr(ri, cPayee), "")
        txType = Nz(dataArr(ri, cType), "Charge")
        txCatID = Nz(dataArr(ri, cCatID), "")
        txChk = Nz(dataArr(ri, cChk), "")
        txIsSplit = modFinance.IsYesOrTrue(dataArr(ri, cSplit))
        txIsRec = modFinance.IsYesOrTrue(dataArr(ri, cRec))
        txAmt = CDbl(Nz(dataArr(ri, cAmt), 0))

        If txIsSplit Then
            dispAmt = CDbl(Nz(dataArr(ri, cSplitTotal), 0))
        Else
            dispAmt = txAmt
        End If

        ' Determine credit vs charge
        Dim isCredit As Boolean
        isCredit = (txType = "Credit" Or txType = "Deposit" Or txType = "TransferIn")

        ' Running balance
        runBal = modFinance.AsMoney(runBal + RegisterSignedAmount(dataArr, ri, cSplit, cSplitTotal, _
                                                                  cAmt, cType, acctClass))   ' Money boundary

        ' Grid cells
        ' Split indicator
        gridVals(gridRow, AR_GC_SPLIT + 1) = IIf(txIsSplit, ChrW(9654), "")  ' right arrow

        ' Check number
        gridVals(gridRow, AR_GC_CHECKNUM + 1) = txChk

        ' Date
        gridVals(gridRow, AR_GC_DATE + 1) = CDate(dataArr(ri, cTransDate))

        ' Payee
        gridVals(gridRow, AR_GC_PAYEE + 1) = txPayee

        ' Charge / Credit columns
        If isCredit Then
            gridVals(gridRow, AR_GC_CHARGE + 1) = ""
            gridVals(gridRow, AR_GC_CREDIT + 1) = dispAmt
        Else
            gridVals(gridRow, AR_GC_CHARGE + 1) = dispAmt
            gridVals(gridRow, AR_GC_CREDIT + 1) = ""
        End If

        ' Category
        Dim catDisplay As String
        If txIsSplit Then
            catDisplay = "(Split)"
        ElseIf txCatID = "" Then
            If txType = "TransferOut" Or txType = "TransferIn" Then
                catDisplay = "<Transfer>"
            Else
                catDisplay = ""
            End If
        ElseIf catCache.Exists(txCatID) Then
            catDisplay = catCache(txCatID)
        Else
            catDisplay = ""
        End If
        gridVals(gridRow, AR_GC_CATEGORY + 1) = catDisplay

        ' Balance
        gridVals(gridRow, AR_GC_BALANCE + 1) = runBal

        ' Reconciled indicator
        gridVals(gridRow, AR_GC_RECONCILED + 1) = IIf(txIsRec, ChrW(&H2714), "")  ' check mark or blank

        ' TransID (hidden column)
        idVals(gridRow, 1) = txTID
    Next ii

    ws.Range(ws.Cells(gridFirstRow, gridFirstCol + AR_GC_CHECKNUM), _
             ws.Cells(gridFirstRow + writeCount - 1, gridFirstCol + AR_GC_RECONCILED)).Value = gridVals
    ws.Range(ws.Cells(gridFirstRow, gridFirstCol + AR_GC_TRANSID), _
             ws.Cells(gridFirstRow + writeCount - 1, gridFirstCol + AR_GC_TRANSID)).Value = idVals

FinishGrid:
    ' Hide unused grid rows using canonical helper
    Dim lastUsedRow As Long
    If gridRow > 0 Then
        lastUsedRow = gridFirstRow + gridRow - 1
    Else
        lastUsedRow = gridFirstRow - 1
    End If

    ' A search that matches nothing says so in the first list row, naming
    ' the filters it ran within (the row holds no entry to open).
    If hasSearch And matchCount = 0 Then
        ws.Cells(gridFirstRow, gridFirstCol + AR_GC_PAYEE).Value = _
            NoMatchText(searchText, statusFilter, dateRange)
        lastUsedRow = gridFirstRow
    End If

    modTheme.HideGridTail ws, gridFirstRow, _
                           gridFirstRow + mGridRowLimit - 1, lastUsedRow

    ' Set overflow indicator and write status message in the final row
    Dim hasOverflow As Boolean
    hasOverflow = (matchCount > mGridRowLimit)
    ws.Range(NR_OVERFLOW).Value = hasOverflow

    If hasOverflow And gridRow > 0 Then
        Dim statusRow As Long
        statusRow = gridFirstRow + mGridRowLimit - 1
        ' The final row holds no entry (its values and hidden TransID were
        ' cleared with the list), so double-clicking the line opens nothing.
        ws.Cells(statusRow, gridFirstCol + AR_GC_PAYEE).Value = _
            "Showing the newest " & (mGridRowLimit - 1) & " of " & Format(matchCount, "#,##0") & _
            " matching transactions.  Use the filters above to see earlier ones."
        ' Make sure this row stays visible
        ws.Rows(statusRow).Hidden = False
    End If

    modFinance.ReprotectSheet ws
    modFinance.EndBatch
    batchStarted = False
    Exit Sub

ErrorHandler:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "RefreshAccountRegisterGrid error: " & errNum & " - " & errDesc
    On Error Resume Next
    modFinance.ReprotectSheet ws
    ' A batch is closed only when this routine opened it: an error before
    ' that leaves the caller's batch open.
    If batchStarted Then modFinance.EndBatch
    On Error GoTo 0
End Sub

' ------------------------------------------------------------
' SortRegisterRows - puts the register's matching table rows (matchIdx,
' its first matchCount items) in the order the grid lists them: by date,
' then by TransID, both ascending, TransIDs compared as text. Entries with
' the same date and TransID keep their table order (a stable merge sort).
' Each entry's date and TransID are worked out once.
' ------------------------------------------------------------
Private Sub SortRegisterRows(ByRef matchIdx() As Long, ByVal matchCount As Long, _
                             ByRef dataArr As Variant, ByVal cTransDate As Long, _
                             ByVal cTID As Long)
    Dim keyDate() As Date, keyTID() As String
    Dim src() As Long, dst() As Long, swapArr() As Long, origIdx() As Long
    Dim k As Long, runLen As Long, lo As Long, midPos As Long, hi As Long
    Dim leftAt As Long, rightAt As Long
    Dim takeRight As Boolean

    If matchCount < 2 Then Exit Sub

    ReDim keyDate(1 To matchCount)
    ReDim keyTID(1 To matchCount)
    ReDim src(1 To matchCount)
    ReDim dst(1 To matchCount)
    For k = 1 To matchCount
        keyDate(k) = CDate(dataArr(matchIdx(k), cTransDate))
        keyTID(k) = CStr(Nz(dataArr(matchIdx(k), cTID), ""))
        src(k) = k
    Next k

    ' Runs of 1, 2, 4 ... positions are merged pairwise; a tie takes the
    ' left run's entry first, so equal entries keep their order.
    runLen = 1
    Do While runLen < matchCount
        lo = 1
        Do While lo <= matchCount
            midPos = lo + runLen - 1
            If midPos >= matchCount Then
                ' A last run with no partner is copied as it is
                For k = lo To matchCount
                    dst(k) = src(k)
                Next k
            Else
                hi = midPos + runLen
                If hi > matchCount Then hi = matchCount
                leftAt = lo
                rightAt = midPos + 1
                For k = lo To hi
                    If leftAt > midPos Then
                        takeRight = True
                    ElseIf rightAt > hi Then
                        takeRight = False
                    ElseIf keyDate(src(leftAt)) > keyDate(src(rightAt)) Then
                        takeRight = True
                    ElseIf keyDate(src(leftAt)) = keyDate(src(rightAt)) Then
                        takeRight = (keyTID(src(leftAt)) > keyTID(src(rightAt)))
                    Else
                        takeRight = False
                    End If
                    If takeRight Then
                        dst(k) = src(rightAt)
                        rightAt = rightAt + 1
                    Else
                        dst(k) = src(leftAt)
                        leftAt = leftAt + 1
                    End If
                Next k
            End If
            lo = lo + 2 * runLen
        Loop
        swapArr = src
        src = dst
        dst = swapArr
        runLen = runLen * 2
    Loop

    ' The table rows in their sorted order
    ReDim origIdx(1 To matchCount)
    For k = 1 To matchCount
        origIdx(k) = matchIdx(k)
    Next k
    For k = 1 To matchCount
        matchIdx(k) = origIdx(src(k))
    Next k
End Sub

Public Sub ResetGridRowLimit()
    mGridRowLimit = DEFAULT_GRID_ROWS
End Sub

' ------------------------------------------------------------
' RegisterSignedAmount - what one register entry (a row of the table body
' read into dataArr) adds to its account's balance: a split parent counts
' its split total, any other entry its amount; a credit, deposit or
' transfer in raises an asset's balance and lowers a liability's, and
' every other type does the opposite.
' ------------------------------------------------------------
Private Function RegisterSignedAmount(ByRef dataArr As Variant, ByVal ri As Long, _
                                      ByVal cSplit As Long, ByVal cSplitTotal As Long, _
                                      ByVal cAmt As Long, ByVal cType As Long, _
                                      ByVal acctClass As String) As Double
    Dim rowAmt As Double
    Dim rowType As String
    Dim rowIsCredit As Boolean

    If modFinance.IsYesOrTrue(dataArr(ri, cSplit)) Then
        rowAmt = CDbl(Nz(dataArr(ri, cSplitTotal), 0))
    Else
        rowAmt = CDbl(Nz(dataArr(ri, cAmt), 0))
    End If
    rowType = Nz(dataArr(ri, cType), "")
    rowIsCredit = (rowType = "Credit" Or rowType = "Deposit" Or rowType = "TransferIn")

    If acctClass = "Liability" Then
        RegisterSignedAmount = IIf(rowIsCredit, -rowAmt, rowAmt)
    Else
        RegisterSignedAmount = IIf(rowIsCredit, rowAmt, -rowAmt)
    End If
End Function

' ------------------------------------------------------------
' NoMatchText - the line the list shows when the search box's text is
' found in no entry the filters allow. With both filters at their widest
' the account itself holds no match; otherwise the filters are named,
' since an entry they leave out may hold the text.
' ------------------------------------------------------------
Private Function NoMatchText(ByVal searchText As String, ByVal statusFilter As String, _
                             ByVal dateRange As String) As String
    If statusFilter = "All Transactions" And dateRange = "All Dates" Then
        NoMatchText = "No transactions in this account match """ & searchText & """."
    Else
        NoMatchText = "No transactions match """ & searchText & """ in " & statusFilter & " for " & _
                      dateRange & ".  Change the filters above to search more entries."
    End If
End Function

Private Function TryUnsplitConversion(ws As Worksheet, _
                                       tbl As ListObject, _
                                       ByVal parentTransID As String, _
                                       ByRef writeBegun As Boolean) As Boolean
    ' UN-SPLIT: an edit saved with every split line cleared converts a
    ' split family back to a single regular transaction, provided a
    ' real category is selected in the entry category field - the pair
    ' of gestures a user naturally reads as "make this one line again".
    ' The children rows are deleted (their reconciliation flags leave
    ' with the rows) and the parent absorbs the amount and category,
    ' keeping its own reconciliation state, so a reconciled family's
    ' cleared total is unchanged. Per the reconciled-edit policy, the
    ' amount and type stay locked to the reconciled total while the
    ' transaction is reconciled. Called on a row that is NOT a split
    ' parent (Split Line Entries shown but empty on a regular edit), this
    ' performs a plain regular save of the form fields - the graceful
    ' reading of the same gesture.
    TryUnsplitConversion = False

    If mLoanPaymentMode Then
        MsgBox "Loan payments are structured transactions and cannot be" & vbCrLf & _
               "converted to a single line here.", vbExclamation, "Save"
        Exit Function
    End If

    Dim catName As String, categoryID As String
    catName = Trim(Nz(ws.Range(NR_ENTRY_CATEGORY).Value, ""))
    If catName = "" Or catName = "(Split)" Then
        MsgBox "Add at least one split line, or select a category to" & vbCrLf & _
               "convert this back to a single regular transaction.", _
               vbExclamation, "Save"
        Exit Function
    End If
    categoryID = GetCategoryIDByName(catName)
    If categoryID = "" Then
        MsgBox "Please select a valid category.", vbExclamation, "Save"
        Exit Function
    End If

    Dim cTDate As Long, cPayee As Long
    Dim cAmt As Long, cType As Long, cCatID As Long, cChk As Long
    Dim cMemo As Long, cRecon As Long, cIsSplit As Long, cSplitTotal As Long
    cTDate = tbl.ListColumns("TransDate").Index
    cPayee = tbl.ListColumns("PayeeName").Index
    cAmt = tbl.ListColumns("Amount").Index
    cType = tbl.ListColumns("TransType").Index
    cCatID = tbl.ListColumns("CategoryID").Index
    cChk = tbl.ListColumns("CheckNumber").Index
    cMemo = tbl.ListColumns("Memo").Index
    cRecon = tbl.ListColumns("IsReconciled").Index
    cIsSplit = tbl.ListColumns("IsSplitParent").Index
    cSplitTotal = tbl.ListColumns("SplitTotal").Index

    Dim pIdx As Long
    pIdx = FindTransactionRow(tbl, parentTransID)
    If pIdx = 0 Then
        Debug.Print "TryUnsplitConversion: no row for TransID " & parentTransID
        MsgBox "This transaction could not be located in the register data. " & _
               "Nothing was changed. Refresh the grid and try again.", _
               vbExclamation, "Save"
        Exit Function
    End If

    Dim wasParent As Boolean, isRecon As Boolean
    Dim oldType As String, oldLockedTotal As Double
    With tbl.ListRows(pIdx).Range
        wasParent = modFinance.IsYesOrTrue(.Cells(1, cIsSplit).Value)
        isRecon = modFinance.IsYesOrTrue(.Cells(1, cRecon).Value)
        oldType = Nz(.Cells(1, cType).Value, "")
        If wasParent Then
            oldLockedTotal = modFinance.AsMoney(Nz(.Cells(1, cSplitTotal).Value, 0))
        Else
            oldLockedTotal = modFinance.AsMoney(Nz(.Cells(1, cAmt).Value, 0))
        End If
    End With

    Dim entryAmt As Double
    entryAmt = modFinance.AsMoney(Nz(ws.Range(NR_ENTRY_AMOUNT).Value, 0))
    ' The single line takes the Amount: it must hold one
    If entryAmt = 0 Then
        MsgBox "Please enter a valid amount.", vbExclamation, "Save"
        Exit Function
    End If

    Dim transType As String
    If Nz(ws.Range(NR_ENTRY_TYPE).Value, "Charge") = "Credit" Then
        transType = "Credit"
    Else
        transType = "Charge"
    End If

    ' Reconciled-edit policy: signed total locked while reconciled
    If isRecon Then
        If transType <> oldType Then
            MsgBox "This transaction is reconciled: its type is locked" & vbCrLf & _
                   "(" & oldType & "). Restore the type to save.", _
                   vbExclamation, "Save"
            Exit Function
        End If
        If entryAmt <> oldLockedTotal Then
            MsgBox "This transaction is reconciled: its amount is locked" & vbCrLf & _
                   "at " & Format(oldLockedTotal, "#,##0.00") & ". Restore the amount to save.", _
                   vbExclamation, "Save"
            Exit Function
        End If
    End If

    ' Structural change: confirm before deleting split lines
    If wasParent Then
        If MsgBox("This will remove the split lines and save the" & vbCrLf & _
                  "transaction as a single line in the selected category." & _
                  IIf(isRecon, vbCrLf & "It stays reconciled and cleared totals do not change.", "") & _
                  vbCrLf & vbCrLf & "Continue?", _
                  vbYesNo + vbQuestion, "Remove Split") = vbNo Then
            Exit Function
        End If
    End If

    ' The save's questions (closed account, archived date, payday),
    ' asked once every refusal has passed.
    If Not SaveQuestionsAnswered(ws, parentTransID, False) Then Exit Function

    ' Asked last, after every refusal: a reconciled entry whose date or
    ' payee is changing, and a single-line entry whose category is. (For a
    ' split going back to one line, the removal of its lines and the
    ' category that replaces them were asked about just above.)
    Dim plainChanged As Boolean
    plainChanged = StoredDateDiffers(tbl.ListRows(pIdx).Range.Cells(1, cTDate).Value, _
                                     CDate(ws.Range(NR_ENTRY_DATE).Value))
    If StoredTextDiffers(tbl.ListRows(pIdx).Range.Cells(1, cPayee).Value, FormPayee(ws)) Then plainChanged = True
    If Not wasParent Then
        If StoredTextDiffers(tbl.ListRows(pIdx).Range.Cells(1, cCatID).Value, categoryID) Then plainChanged = True
    End If
    If Not ReconciledChangeConfirmed(isRecon, plainChanged, False, False, "") Then Exit Function

    writeBegun = True
    With tbl.ListRows(pIdx).Range
        .Cells(1, cTDate).Value = CDate(ws.Range(NR_ENTRY_DATE).Value)
        .Cells(1, cPayee).Value = FormPayee(ws)
        .Cells(1, cAmt).Value = entryAmt
        .Cells(1, cType).Value = transType
        .Cells(1, cCatID).Value = categoryID
        .Cells(1, cChk).Value = Nz(ws.Range(NR_ENTRY_CHECKNUM).Value, "")
        .Cells(1, cMemo).Value = FormMemo(ws)
        .Cells(1, cIsSplit).Value = False
        .Cells(1, cSplitTotal).Value = ""
        ' Reconciliation flag and date deliberately untouched.
    End With

    ' The family's lines, found in one block, removed from the bottom up
    Dim oldLineRows As Collection
    Dim oldLine As Long
    Set oldLineRows = modFinance.FindTableRowsWhere(tbl, "ParentTransID", parentTransID)
    For oldLine = oldLineRows.count To 1 Step -1
        tbl.ListRows(oldLineRows(oldLine)).Delete
    Next oldLine

    ClearSplitEditor ws

    modFinance.UnprotectSheet ws
    If wasParent Then
        ShowEntryMode ws, "Converted to a regular transaction.", modFinance.SEV_SUCCESS
    Else
        ShowEntryMode ws, "Transaction updated.", modFinance.SEV_SUCCESS
    End If
    modFinance.ReprotectSheet ws

    TryUnsplitConversion = True
End Function

Private Function IsTransactionReconciled(ByVal transID As String) As Boolean
    ' True when the stored transaction row's reconciled flag is set.
    ' Used by the save dispatcher's reconciled kind lock.
    IsTransactionReconciled = False
    If transID = "" Then Exit Function
    Dim tbl As ListObject
    On Error Resume Next
    Set tbl = ThisWorkbook.Worksheets(modFinance.SH_TRANSACTIONS) _
              .ListObjects(modFinance.TBL_TRANSACTIONS)
    On Error GoTo 0
    If tbl Is Nothing Then Exit Function
    Dim cRecon As Long, i As Long
    cRecon = tbl.ListColumns("IsReconciled").Index
    i = modFinance.FindTableRow(tbl, "TransID", transID)
    If i > 0 Then
        IsTransactionReconciled = modFinance.IsYesOrTrue( _
            tbl.ListRows(i).Range.Cells(1, cRecon).Value)
    End If
End Function
