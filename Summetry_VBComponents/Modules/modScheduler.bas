Attribute VB_Name = "modScheduler"
' ============================================================
' modScheduler - Schedule & Pay Bills
' ============================================================

Option Explicit

' --- Named Range Constants ---
Private Const NR_GRID_HEADER       As String = "TS_GridHeader"
Private Const NR_GRID_DATA         As String = "TS_GridData"
Private Const NR_ENTRY_MODE        As String = "TS_EntryMode"
Private Const NR_ENTRY_MODE_SEV    As String = "TS_EntryModeSev"   ' paired severity cell (0/1/2)
Private Const NR_EDIT_MODE         As String = "TS_EditMode"      ' hidden mode token the sheet CF keys on:
                                                                    ' "" (nothing loaded), Post, EditNext, EditSeries,
                                                                    ' SkipNext, DeleteScheduled, NewSchedule, LoanLocked
Private Const NR_SELECTED_ID       As String = "TS_SelectedScheduleID"
Private Const NR_PAYEE             As String = "TS_Payee"
Private Const NR_ACCOUNT           As String = "TS_Account"
Private Const NR_AMOUNT            As String = "TS_Amount"
Private Const NR_NEXT_DUE          As String = "TS_NextDueDate"
Private Const NR_SOURCE_TYPE       As String = "TS_SourceType"
Private Const NR_FREQUENCY         As String = "TS_Frequency"
Private Const NR_CATEGORY          As String = "TS_Category"
Private Const NR_IS_AUTOPAY        As String = "TS_IsAutoPay"
Private Const NR_MEMO              As String = "TS_Memo"
Private Const NR_DEST_ACCOUNT      As String = "TS_DestAccount"
Private Const NR_CC_ACCOUNT        As String = "TS_CCAccount"
Private Const NR_CC_AMOUNT_OPTION  As String = "TS_CCAmountOption"
Private Const NR_DEBT_PLAN_AMT     As String = "TS_DebtPlanAmount"
Private Const NR_LOAN_ACCOUNT      As String = "TS_LoanAccount"
Private Const NR_LOAN_PAY_INFO     As String = "TS_LoanPaymentInfo"
Private Const NR_SPLIT_TOTAL       As String = "TS_SplitTotal"
Private Const NR_SPLIT_DIFF        As String = "TS_SplitDiff"

' --- Section Named Ranges (row hide/show) ---
Private Const NR_DEST_SECTION      As String = "TS_DestAccountSection"
Private Const NR_CC_SECTION        As String = "TS_CCPaymentSection"
Private Const NR_LOAN_SECTION      As String = "TS_LoanPaymentSection"
Private Const NR_SPLIT_SECTION     As String = "TS_SplitSection"
Private Const NR_HELOC_SECTION     As String = "TS_HELOCPaymentSection"
Private Const NR_FORM_BASE         As String = "TS_EntryFormBase"    ' shared form rows, hidden while the editor is closed
Private Const NR_HELOC_ACCOUNT     As String = "TS_HELOCAccount"
Private Const NR_HELOC_INFO        As String = "TS_HELOCPaymentInfo"
Private Const NR_HELOC_AMOUNT_OPTION As String = "TS_HELOCAmountOption"
Private Const NR_HELOC_PRINCIPAL   As String = "TS_HELOCPrincipal"   ' hidden: the principal the shown
                                                                    ' payment pays (the balance line reads it)

' --- Payment Option of a HELOC payment in its draw period ---
' The form's names. tbl_ScheduledTrans (AmountType, NextOnceAmountType)
' keeps Interest Only as "HELOC Interest" and the others as shown.
Private Const HELOC_OPT_INTEREST   As String = "Interest Only"
Private Const HELOC_OPT_BALANCE    As String = "Current Balance"
Private Const HELOC_OPT_PLAN       As String = "Debt Plan"
Private Const HELOC_OPT_CUSTOM     As String = "Custom"
Private Const HELOC_STORED_INTEREST As String = "HELOC Interest"

' --- Split Consolidated Ranges ---
Private Const NR_SPLIT_DESC        As String = "TS_SplitLine1Desc_SplitLine8Desc"
Private Const NR_SPLIT_CAT         As String = "TS_SplitLine1Cat_SplitLine8Cat"
Private Const NR_SPLIT_AMT         As String = "TS_SplitLine1Amt_SplitLine8Amt"
Private Const SH_NEXTONCE_SPLITS   As String = "data_splits_nextonce"
Private Const TBL_NEXTONCE_SPLITS  As String = "tbl_NextOnceSplits"

' --- Grid Column Offsets (0-based from TS_GridHeader) ---
Private Const GC_DUEDATE   As Long = 1   ' Next Due Date
Private Const GC_PAYEE     As Long = 2   ' Payee/Payer
Private Const GC_AMOUNT    As Long = 3   ' Amount
Private Const GC_FREQ      As Long = 4   ' Frequency
Private Const GC_TYPE      As Long = 5   ' Transaction Type
Private Const GC_ACCOUNT   As Long = 6   ' Account (merged 2 cols)
Private Const GC_CATEGORY  As Long = 8   ' Category
Private Const GC_MEMO      As Long = 9   ' Memo
Private Const GC_LASTPAID  As Long = 10  ' Last Paid
Private Const GC_SCHEDID   As Long = 11  ' ScheduleID (hidden)

' --- Category Constants ---
Private Const CAT_CC_PAYMENT         As String = "CAT-000003"

Private Const MAX_GRID_ROWS As Long = 100
Private Const MAX_SPLIT_LINES As Long = 8

' --- Module State ---
Private mSplitMode As Boolean
Private mEditMode As String            ' "New", "EditNext", "EditSeries"
Private mLoanAccountID As String
Private mFormIgnoresOverride As Boolean   ' True while the form shows the series values with a
                                           ' pending one-time override left out (Edit Series)
Private mHELOCViewCapped As Boolean       ' True while a HELOC payment's Custom amount is shown
                                           ' reduced to what a post pays today (Post)
Private mPayoffNote As String             ' set by PostSingleScheduled when a loan payment retired
                                           ' its loan; read once through TakePayoffNote

' ============================================================
' HELPERS
' ============================================================

Private Function GetWS() As Worksheet
    Set GetWS = ThisWorkbook.Worksheets(modFinance.SH_TRANSACTION_SCHEDULER)
End Function

Private Function SplitRangeRow(ByVal lineNum As Long) As Long
    SplitRangeRow = (lineNum - 1) * 2 + 1
End Function

' Sign that converts between the form's amounts and the stored amounts.
' The form shows every amount relative to its transaction type: positive
' is the type's normal direction, negative is the opposite direction (a
' one-time credit against an expense category, or a debit against an
' income category).  Storage keeps the absolute direction: income, and
' any credit line, is negative.  Multiplying by this sign converts in
' either direction; only a Credit flips.
Private Function TypeSign(ByVal formType As String) As Double
    If Trim(formType) = "Credit" Then
        TypeSign = -1
    Else
        TypeSign = 1
    End If
End Function

' Types that carry no direction of their own must be entered as positive
' numbers.  Tells the user and returns True when the form's amount is
' negative for such a type; the caller then abandons the save.
Private Function RefuseNegativeAmount(ws As Worksheet, ByVal formType As String) As Boolean
    RefuseNegativeAmount = False
    Select Case Trim(formType)
        Case "Transfer", "Credit Card Payment", "Loan Payment", "HELOC Payment"
            If CDbl(Nz(ws.Range(NR_AMOUNT).Value, 0)) < 0 Then
                MsgBox "The amount must be a positive number for a " & Trim(formType) & ".", _
                       vbExclamation, "Save"
                RefuseNegativeAmount = True
            End If
    End Select
End Function

' The form's number boxes must hold numbers: the Amount, and the split line
' amounts while the form shows split lines. A blank box is left to each
' save, which says what a blank means for it. Tells the user about the
' first box that holds anything else (e.g. letters typed in it) and returns
' True; the caller then abandons the save. msgTitle is the message's title.
Private Function FormAmountsNotNumbers(ws As Worksheet, ByVal msgTitle As String) As Boolean
    FormAmountsNotNumbers = False
    If modFinance.NotANumber(ws.Range(NR_AMOUNT).Value) Then
        MsgBox "Please enter a transaction amount.", vbExclamation, msgTitle
        FormAmountsNotNumbers = True
        Exit Function
    End If
    If Not mSplitMode Then Exit Function

    Dim rngAmt As Range, i As Long
    Set rngAmt = ws.Range(NR_SPLIT_AMT)
    For i = 1 To MAX_SPLIT_LINES
        If modFinance.NotANumber(rngAmt.Cells(SplitRangeRow(i), 1).Value) Then
            MsgBox "Split line " & i & " Amount must be a number.", vbExclamation, msgTitle
            FormAmountsNotNumbers = True
            Exit Function
        End If
    Next i
End Function

' True when the schedule row carries a saved one-time override of its
' top-level fields (NextOnceActive).  HasNextOnceSplits covers the
' split-line part of an override.
Private Function HasNextOnceOverride(ByVal scheduleID As String) As Boolean
    HasNextOnceOverride = False
    If scheduleID = "" Then Exit Function
    Dim tbl As ListObject
    Set tbl = modFinance.GetTable(modFinance.TBL_SCHEDULED)
    If tbl Is Nothing Then Exit Function
    If tbl.ListRows.count = 0 Then Exit Function
    Dim cSID As Long, cActive As Long, i As Long
    cSID = tbl.ListColumns("ScheduleID").Index
    cActive = tbl.ListColumns("NextOnceActive").Index
    For i = 1 To tbl.ListRows.count
        If Nz(tbl.ListRows(i).Range.Cells(1, cSID).Value, "") = scheduleID Then
            HasNextOnceOverride = modFinance.IsYesOrTrue(tbl.ListRows(i).Range.Cells(1, cActive).Value)
            Exit Function
        End If
    Next i
End Function

' Either part of a pending one-time override: top-level fields or split lines.
Private Function HasPendingOverride(ByVal scheduleID As String) As Boolean
    HasPendingOverride = HasNextOnceOverride(scheduleID) Or HasNextOnceSplits(scheduleID)
End Function

Private Function BuildTypeLabel(ByVal sourceType As String, _
                                 ByVal debtPaymentType As String) As String
    Select Case debtPaymentType
        Case "Credit Card"
            BuildTypeLabel = "CC Payment"
        Case "Amortization Schedule"
            BuildTypeLabel = "Loan Payment"
        Case "HELOC"
            BuildTypeLabel = "HELOC Payment"
        Case Else
            Select Case sourceType
                Case "Bill": BuildTypeLabel = "Charge"
                Case "Income": BuildTypeLabel = "Credit"
                Case "Transfer": BuildTypeLabel = "Transfer"
                Case Else: BuildTypeLabel = sourceType
            End Select
    End Select
End Function

' ============================================================
' EDITOR BANNER WRITER (settled message design)
' VBA writes the banner VALUE plus a numeric severity to the paired
' severity cell; native CF keyed on the severity owns coloring.
' The mode presets on this sheet read the edit-mode cell, not the
' banner text.
' Severity vocabulary: modFinance.SEV_INFO (0), SEV_ERROR (1),
' SEV_SUCCESS (2).  A blank banner always records 0.
' ============================================================

Private Sub ShowSchedulerMode(ws As Worksheet, ByVal msg As String, _
                              Optional ByVal sev As Long = 0)   ' 0 = SEV_INFO
    ws.Range(NR_ENTRY_MODE).Value = msg
    If Len(Trim(msg)) = 0 Then sev = modFinance.SEV_INFO
    On Error Resume Next
    Err.Clear
    ws.Range(NR_ENTRY_MODE_SEV).Value = sev
    If Err.Number <> 0 Then
        Debug.Print "modScheduler.ShowSchedulerMode: severity cell '" & _
                    NR_ENTRY_MODE_SEV & "' not defined; severity not recorded."
        Err.Clear
    End If
    On Error GoTo 0
End Sub

' WriteEditMode - records the active editor mode as a plain token in the
' hidden TS_EditMode cell so native CF and formulas key on the MODE, not on
' the banner's wording.  Written wherever the mode changes: ReRenderEditor
' (every mode render), ClearSchedulerForm and ResetSchedulerOnOpen (blank).
Private Sub WriteEditMode(ws As Worksheet, ByVal token As String)
    On Error Resume Next
    Err.Clear
    ws.Range(NR_EDIT_MODE).Value = token
    If Err.Number <> 0 Then
        Debug.Print "modScheduler.WriteEditMode: mode cell '" & _
                    NR_EDIT_MODE & "' not defined; mode not recorded."
        Err.Clear
    End If
    On Error GoTo 0
End Sub

' ------------------------------------------------------------
' SetEventsTo - turns the sheets' events on or off for one of this form's
' routines (procName). If Excel refuses the change, one line naming the
' routine, with the error number and wording, goes to the Immediate window
' and the routine goes on.
' ------------------------------------------------------------
Private Sub SetEventsTo(ByVal procName As String, ByVal eventsOn As Boolean)
    Dim errNum As Long, errDesc As String
    On Error GoTo SetFail
    Application.EnableEvents = eventsOn
    Exit Sub

SetFail:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print procName & ": events could not be turned " & IIf(eventsOn, "on", "off") & _
                " - error " & errNum & " - " & errDesc
End Sub

' ============================================================
' GRID: Refresh
' ============================================================

Public Sub RefreshSchedulerGrid()
    Dim ws As Worksheet
    Dim tbl As ListObject
    Dim i As Long, gridRow As Long
    Dim headerRow As Long, gridFirstRow As Long, gridFirstCol As Long
    Dim acctDict As Object, catDict As Object
    Dim errNum As Long
    Dim errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean
    Dim tblAcct As ListObject, tblCat As ListObject
    Dim acctBody As Variant, catBody As Variant, schedBody As Variant
    Dim cAID As Long, cAName As Long, aid As String
    Dim cCatID As Long, cCatName As Long, catID As String
    Dim gridRange As Range, gridDataNoSpacer As Range
    Dim cSID As Long, cSrcType As Long, cPayee As Long, cAmt As Long
    Dim cNextDue As Long, cFreq As Long, cAcctID As Long, cCategoryID As Long
    Dim cMemo As Long, cLastPost As Long, cIsActive As Long
    Dim cDebtType As Long, cLinkedDebt As Long, cEffAmt As Long
    Dim cOnceActive As Long, cOnceAmt As Long, cOncePayee As Long
    Dim cOnceMemo As Long, cOnceDue As Long, cOnceAcct As Long, cOnceCat As Long
    Dim rowCount As Long
    Dim sortArr() As Variant
    Dim activeCount As Long
    Dim isActive As Boolean
    Dim sortDateVal As Variant
    Dim onceActiveVal As Boolean
    Dim j As Long, tmpDate As Variant, tmpIdx As Variant
    Dim helocBalancesFresh As Boolean
    Dim tblRowIdx As Long
    Dim schedID As String, srcType As String, payee As String
    Dim dueDate As Variant, freq As String, acctID_val As String
    Dim catID_val As String, memoVal As String, lastPaid As Variant
    Dim dbtType As String, dispAmt As Double
    Dim linkedDebtID As String
    Dim onceAmt As Variant, oncePayee As String, onceDue As Variant
    Dim onceMemoStr As String, onceAcct As String, onceCat As String
    Dim loanOnceAmt As Double, loanNextTotal As Double
    Dim helocOnceAmt As Double
    Dim writeRow As Long
    Dim lastUsedGridRow As Long, gridLastRow As Long

    Set ws = GetWS()

    On Error Resume Next
    Set tbl = ThisWorkbook.Worksheets(modFinance.SH_SCHEDULED) _
              .ListObjects(modFinance.TBL_SCHEDULED)
    On Error GoTo 0
    If tbl Is Nothing Then Exit Sub

    ' The refresh often runs inside another action's batch (the open, a
    ' post, a save); on an error it closes only the batch it opened itself.
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents
    modFinance.BeginBatch
    On Error GoTo CleanFail
    modFinance.UnprotectSheet ws

    ' Account names by AccountID, from one read of the accounts table (an
    ' ID that appears twice takes the name of its last row)
    Set acctDict = CreateObject("Scripting.Dictionary")
    Set tblAcct = ThisWorkbook.Worksheets(modFinance.SH_ACCOUNTS) _
                  .ListObjects(modFinance.TBL_ACCOUNTS)
    If Not tblAcct Is Nothing Then
        cAID = tblAcct.ListColumns("AccountID").Index
        cAName = tblAcct.ListColumns("AccountName").Index
        acctBody = modFinance.ReadTableBody(tblAcct)
        If IsArray(acctBody) Then
            For i = 1 To UBound(acctBody, 1)
                aid = Nz(acctBody(i, cAID), "")
                If aid <> "" Then
                    acctDict(aid) = Nz(acctBody(i, cAName), "")
                End If
            Next i
        End If
    End If

    ' Category names by CategoryID, from one read of the categories table
    ' (the last row of a repeated ID wins)
    Set catDict = CreateObject("Scripting.Dictionary")
    Set tblCat = ThisWorkbook.Worksheets("data_cats") _
                 .ListObjects("tbl_Categories")
    If Not tblCat Is Nothing Then
        cCatID = tblCat.ListColumns("CategoryID").Index
        cCatName = tblCat.ListColumns("Category").Index
        catBody = modFinance.ReadTableBody(tblCat)
        If IsArray(catBody) Then
            For i = 1 To UBound(catBody, 1)
                catID = Nz(catBody(i, cCatID), "")
                If catID <> "" Then
                    catDict(catID) = Nz(catBody(i, cCatName), "")
                End If
            Next i
        End If
    End If

    ' Grid position from named range
    headerRow = ws.Range(NR_GRID_HEADER).row
    gridFirstRow = headerRow + 1
    gridFirstCol = ws.Range(NR_GRID_HEADER).Column

    ' Clear grid data area - data columns only.  The leading 3pt
    ' visual spacer column has manual native formatting
    ' (white fill, no borders) that must survive every refresh.
    Set gridRange = ws.Range(NR_GRID_DATA)
    Set gridDataNoSpacer = gridRange.Offset(0, 1).Resize( _
        gridRange.Rows.count, gridRange.Columns.count - 1)
    gridDataNoSpacer.ClearContents
    ' TS_GridAlert (the empty-grid notice) is a native formula over
    ' the grid window; nothing here writes or clears it.

    ' Column indices from tbl_ScheduledTrans
    cSID = tbl.ListColumns("ScheduleID").Index
    cSrcType = tbl.ListColumns("SourceType").Index
    cPayee = tbl.ListColumns("PayeeName").Index
    cAmt = tbl.ListColumns("Amount").Index
    cNextDue = tbl.ListColumns("NextDueDate").Index
    cFreq = tbl.ListColumns("Frequency").Index
    cAcctID = tbl.ListColumns("AccountID").Index
    cCategoryID = tbl.ListColumns("CategoryID").Index
    cMemo = tbl.ListColumns("Memo").Index
    cLastPost = tbl.ListColumns("LastPostedDate").Index
    cIsActive = tbl.ListColumns("IsActive").Index
    cDebtType = tbl.ListColumns("DebtPaymentType").Index
    cLinkedDebt = tbl.ListColumns("LinkedDebtAccountID").Index
    cEffAmt = tbl.ListColumns("EffectiveAmount").Index
    cOnceActive = tbl.ListColumns("NextOnceActive").Index
    cOnceAmt = tbl.ListColumns("NextOnceAmount").Index
    cOncePayee = tbl.ListColumns("NextOncePayee").Index
    cOnceMemo = tbl.ListColumns("NextOnceMemo").Index
    cOnceDue = tbl.ListColumns("NextOnceDueDate").Index
    cOnceAcct = tbl.ListColumns("NextOnceAccount").Index
    cOnceCat = tbl.ListColumns("NextOnceCategory").Index

    ' Collect active rows
    rowCount = tbl.ListRows.count
    If rowCount = 0 Then GoTo FinishGrid
    ' Inside another action's batch calculation is manual, so the balances
    ' and the card figures the list shows are worked out first: an entry
    ' posted earlier in the same batch may have changed them.
    helocBalancesFresh = False
    If entryDepth > 0 Then
        modFinance.CalculateCardPaymentFigures
        helocBalancesFresh = True
    End If
    ' The schedules in one read; nothing below writes to them
    schedBody = modFinance.ReadTableBody(tbl)

    ' Build sortable array: (NextDueDate, table row index)
    activeCount = 0

    ReDim sortArr(1 To rowCount, 1 To 2)
    For i = 1 To rowCount
        ' A blank IsActive is not active, as every other reader of the
        ' schedules takes it
        isActive = modFinance.IsYesOrTrue(schedBody(i, cIsActive))
        ' Skip template rows (empty ScheduleID)
        If isActive And Nz(schedBody(i, cSID), "") <> "" Then
            activeCount = activeCount + 1
            ' Use NextOnceDueDate for sort when override is active
            onceActiveVal = modFinance.IsYesOrTrue(schedBody(i, cOnceActive))
            If onceActiveVal Then
                sortDateVal = schedBody(i, cOnceDue)
                If IsEmpty(sortDateVal) Or IsNull(sortDateVal) Or Not IsDate(sortDateVal) Then
                    sortDateVal = Nz(schedBody(i, cNextDue), 0)
                End If
            Else
                sortDateVal = Nz(schedBody(i, cNextDue), 0)
            End If
            sortArr(activeCount, 1) = sortDateVal
            sortArr(activeCount, 2) = i
        End If
    Next i

    If activeCount = 0 Then
        gridRow = 0
        GoTo WriteAlertAndFinish
    End If

    ' Bubble sort by NextDueDate ascending
    For i = 1 To activeCount - 1
        For j = i + 1 To activeCount
            If sortArr(j, 1) < sortArr(i, 1) Then
                tmpDate = sortArr(i, 1): sortArr(i, 1) = sortArr(j, 1): sortArr(j, 1) = tmpDate
                tmpIdx = sortArr(i, 2): sortArr(i, 2) = sortArr(j, 2): sortArr(j, 2) = tmpIdx
            End If
        Next j
    Next i

    ' Write to grid
    gridRow = 0
    For i = 1 To activeCount
        If gridRow >= MAX_GRID_ROWS Then Exit For
        gridRow = gridRow + 1

        tblRowIdx = CLng(sortArr(i, 2))

        schedID = Nz(schedBody(tblRowIdx, cSID), "")
        srcType = Nz(schedBody(tblRowIdx, cSrcType), "")
        payee = Nz(schedBody(tblRowIdx, cPayee), "")
        dueDate = schedBody(tblRowIdx, cNextDue)
        freq = Nz(schedBody(tblRowIdx, cFreq), "")
        acctID_val = Nz(schedBody(tblRowIdx, cAcctID), "")
        catID_val = Nz(schedBody(tblRowIdx, cCategoryID), "")
        memoVal = Nz(schedBody(tblRowIdx, cMemo), "")
        lastPaid = schedBody(tblRowIdx, cLastPost)
        dbtType = Nz(schedBody(tblRowIdx, cDebtType), "")
        linkedDebtID = Nz(schedBody(tblRowIdx, cLinkedDebt), "")

        ' The effective amount whenever the column holds a number - zero
        ' included (a card with nothing owed) - else the series amount.
        dispAmt = EffectiveOrSeriesAmount(schedBody(tblRowIdx, cEffAmt), schedBody(tblRowIdx, cAmt))

        ' Overlay NextOnce values for display when a one-time override is pending
        If modFinance.IsYesOrTrue(schedBody(tblRowIdx, cOnceActive)) Then
            onceAmt = schedBody(tblRowIdx, cOnceAmt)
            If OverrideAmountGiven(onceAmt) Then dispAmt = CDbl(onceAmt)
            oncePayee = Nz(schedBody(tblRowIdx, cOncePayee), "")
            If oncePayee <> "" Then payee = oncePayee
            onceDue = schedBody(tblRowIdx, cOnceDue)
            If IsDate(onceDue) Then dueDate = onceDue
            onceMemoStr = Nz(schedBody(tblRowIdx, cOnceMemo), "")
            If onceMemoStr <> "" Then memoVal = onceMemoStr
            ' Account / Category override overlays
            onceAcct = Nz(schedBody(tblRowIdx, cOnceAcct), "")
            If onceAcct <> "" Then acctID_val = onceAcct
            onceCat = Nz(schedBody(tblRowIdx, cOnceCat), "")
            If onceCat <> "" Then catID_val = onceCat
        End If

        ' Loan: the next unpaid amortization row's principal and interest plus
        ' the loan's active escrow, plus the debt plan's extra for the loan -
        ' the amount a double-click shows and a post pays - unless a one-time
        ' amount is pending.  After the NextOnce overlay, which the pending
        ' amount keeps.
        If dbtType = "Amortization Schedule" Then
            loanOnceAmt = 0
            loanNextTotal = 0
            If modFinance.IsYesOrTrue(schedBody(tblRowIdx, cOnceActive)) Then
                If IsNumeric(schedBody(tblRowIdx, cOnceAmt)) Then
                    loanOnceAmt = CDbl(Nz(schedBody(tblRowIdx, cOnceAmt), 0))
                End If
            End If
            If loanOnceAmt = 0 Then
                If LoanNextPaymentTotal(linkedDebtID, loanNextTotal) Then
                    dispAmt = modFinance.AsMoney(loanNextTotal + modDebtPlan.PlanExtraForLoan(linkedDebtID))
                End If
            End If
        End If

        ' HELOC: in its draw period, what its Payment Option pays today (a
        ' one-time choice, else the series'), never more than it owes with
        ' interest.  After the NextOnce overlay so the grid total reflects what
        ' the post will actually pay (DrawHELOCPaymentDue, the rule the form
        ' and the cash-flow forecast use too).
        If dbtType = "HELOC" Then
            If GetHELOCPhase(linkedDebtID) = "Repayment" Then
                ' A pending one-time amount (it may carry extra principal) is
                ' what posts, as for a loan; otherwise the next amortization
                ' row's principal and interest plus the debt plan's extra.
                helocOnceAmt = 0
                If modFinance.IsYesOrTrue(schedBody(tblRowIdx, cOnceActive)) Then
                    If IsNumeric(schedBody(tblRowIdx, cOnceAmt)) Then
                        helocOnceAmt = CDbl(Nz(schedBody(tblRowIdx, cOnceAmt), 0))
                    End If
                End If
                If helocOnceAmt <> 0 Then
                    dispAmt = helocOnceAmt
                Else
                    dispAmt = modFinance.AsMoney(GetHELOCRepaymentTotal(linkedDebtID) + _
                                                 modDebtPlan.PlanExtraForLoan(linkedDebtID))
                End If
            Else
                ' The balances are calculated once per drawing: a post earlier in
                ' the same batch may have changed them while calculation is manual.
                If Not helocBalancesFresh Then
                    modFinance.CalculateAccountBalances
                    helocBalancesFresh = True
                End If
                DrawHELOCPaymentDue CStr(Nz(schedBody(tblRowIdx, cSID), "")), linkedDebtID, freq, dispAmt
            End If
        End If

        writeRow = gridFirstRow + gridRow - 1

        ws.Cells(writeRow, gridFirstCol + GC_DUEDATE).Value = dueDate
        ws.Cells(writeRow, gridFirstCol + GC_PAYEE).Value = payee
        ws.Cells(writeRow, gridFirstCol + GC_AMOUNT).Value = dispAmt
        ws.Cells(writeRow, gridFirstCol + GC_FREQ).Value = freq
        ws.Cells(writeRow, gridFirstCol + GC_TYPE).Value = BuildTypeLabel(srcType, dbtType)

        ' Resolve account name
        If acctDict.Exists(acctID_val) Then
            ws.Cells(writeRow, gridFirstCol + GC_ACCOUNT).Value = acctDict(acctID_val)
        End If

        ' Resolve category name
        If catDict.Exists(catID_val) Then
            ws.Cells(writeRow, gridFirstCol + GC_CATEGORY).Value = catDict(catID_val)
        End If

        ws.Cells(writeRow, gridFirstCol + GC_MEMO).Value = memoVal

        If IsDate(lastPaid) Then
            ws.Cells(writeRow, gridFirstCol + GC_LASTPAID).Value = lastPaid
        End If

        ws.Cells(writeRow, gridFirstCol + GC_SCHEDID).Value = schedID

    Next i

    ' Negative-amount coloring: handled by native CF rule
    ' (cellIs less than 0).  No VBA action needed.
WriteAlertAndFinish:
    ' The empty-grid notice (TS_GridAlert) is a native formula keyed
    ' on the grid window's contents; it updates itself.

FinishGrid:
    ' The rows the list fills are shown and the rest of the grid window is
    ' hidden, one range each
    lastUsedGridRow = gridFirstRow + gridRow - 1
    gridLastRow = gridFirstRow + MAX_GRID_ROWS - 1
    If lastUsedGridRow >= gridFirstRow Then
        ws.Rows(gridFirstRow & ":" & lastUsedGridRow).Hidden = False
    End If
    If lastUsedGridRow < gridLastRow Then
        ws.Rows((lastUsedGridRow + 1) & ":" & gridLastRow).Hidden = True
    End If

    ' Re-hide grid rows below the active editor row, if any.
    ' Preserves row-hide state across worksheet activation cycles.
    RestoreEditorViewState ws

    modFinance.ReprotectSheet ws
    modFinance.EndBatch
    Exit Sub

CleanFail:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "RefreshSchedulerGrid", errNum, errDesc, entryDepth, entryEvents, ws
    modFinance.OpenStepReport "note", "the Schedule & Pay Bills list", modFinance.ErrorDetail(errNum, errDesc)
End Sub

' ------------------------------------------------------------
' LoanNextPaymentTotal - a loan's next payment as the Schedule & Pay Bills
' form shows it and a post pays it: the next unpaid amortization row's
' principal and interest plus the loan's active escrow items (the lines
' PopulateLoanEscrowLines puts on the form).  Returns False, leaving
' totalOut at 0, when the loan has no unpaid row left.
' ------------------------------------------------------------
Public Function LoanNextPaymentTotal(ByVal loanAcctID As String, _
                                     ByRef totalOut As Double) As Boolean
    LoanNextPaymentTotal = False
    totalOut = 0
    If loanAcctID = "" Then Exit Function

    Dim payInfo As Object
    Set payInfo = modAmortization.GetNextAmortizationPayment(loanAcctID)
    If payInfo Is Nothing Then
        Debug.Print "LoanNextPaymentTotal: " & loanAcctID & _
            " has no unpaid amortization row; the grid shows the series amount."
        Exit Function
    End If

    Dim total As Double
    total = CDbl(Nz(payInfo("Principal"), 0)) + CDbl(Nz(payInfo("Interest"), 0))

    ' The escrow items that apply on the row's due date, the figures the
    ' form shows and a post pays (PopulateLoanEscrowLines,
    ' BuildSplitItemsFromTemplate).
    Dim escItem As Object
    For Each escItem In modEscrow.GetEscrowItemsForAccount(loanAcctID, True, payInfo("ScheduledDate"))
        total = total + modFinance.AsMoney(escItem("EffectiveMonthly"))
    Next escItem

    totalOut = modFinance.AsMoney(total)
    LoanNextPaymentTotal = True
End Function

' ============================================================
' SECTION VISIBILITY: Source Type toggle
' ============================================================

Public Sub ToggleSchedulerSourceType()
    Dim ws As Worksheet
    Dim sourceType As String

    Set ws = GetWS()
    sourceType = Nz(ws.Range(NR_SOURCE_TYPE).Value, "")

    modFinance.UnprotectSheet ws

    ' Hide all optional sections first
    ws.Range(NR_DEST_SECTION).EntireRow.Hidden = True
    ws.Range(NR_CC_SECTION).EntireRow.Hidden = True
    ws.Range(NR_LOAN_SECTION).EntireRow.Hidden = True
    ws.Range(NR_HELOC_SECTION).EntireRow.Hidden = True

    ' Reset state
    mLoanAccountID = ""

    Select Case sourceType
        Case "Transfer"
            ws.Range(NR_DEST_SECTION).EntireRow.Hidden = False
            ws.Range(NR_CATEGORY).Value = ""
            ' Payee auto-generated at save (destAccountName); clear value.
            ' CF rule handles the disabled-field appearance.
            ws.Range(NR_PAYEE).Value = ""
            ' A transfer moves its whole amount to the Destination Account,
            ' so it has no split lines: any showing are emptied and hidden.
            If mSplitMode Then
                mSplitMode = False
                ws.Range(NR_SPLIT_SECTION).EntireRow.Hidden = True
                ClearSplitEditor ws
            End If

        Case "Credit Card Payment"
            ws.Range(NR_CC_SECTION).EntireRow.Hidden = False
            ws.Range(NR_CATEGORY).Value = ""
            ' Hide split for CC payments
            If mSplitMode Then
                mSplitMode = False
                ws.Range(NR_SPLIT_SECTION).EntireRow.Hidden = True
            End If

        Case "Loan Payment"
            ws.Range(NR_LOAN_SECTION).EntireRow.Hidden = False
            ws.Range(NR_CATEGORY).Value = ""
            ' Force split on for loan payments
            If Not mSplitMode Then
                mSplitMode = True
                ws.Range(NR_SPLIT_SECTION).EntireRow.Hidden = False
            End If
            ' Populate from amortization if loan already selected
            If Nz(ws.Range(NR_LOAN_ACCOUNT).Value, "") <> "" Then
                PopulateLoanDefaults ws
            End If

        Case "Charge", "Credit"
            ' Standard - category enabled, no extra sections

        Case Else
            ' Unknown - do nothing extra
    End Select

    modFinance.ReprotectSheet ws

    ' Re-render banner + locks + button visibility for the new srcType.
    ' Required so srcType="Loan Payment" inside NewSchedule mode locks the
    ' editor immediately (banner: "Loan Payments Are Edited via Account
    ' Manager -> Setup Loan Payments") rather than at Save time.
    ' Only re-render if an editor is active - avoids stray re-renders if
    ' the dropdown changes outside of an editor session.
    If mEditMode <> "" Then ReRenderEditor
End Sub

' ============================================================
' SPLIT TOGGLE (called from SplitToggle shape button)
' ============================================================

Public Sub ToggleSplitEditor()
    Dim ws As Worksheet
    Dim sourceType As String
    Dim errNum As Long, errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean

    On Error GoTo SplitFail
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents
    Set ws = GetWS()
    sourceType = Nz(ws.Range(NR_SOURCE_TYPE).Value, "")

    ' Don't allow toggle for CC Payment
    If sourceType = "Credit Card Payment" Then
        MsgBox "Credit card payments don't use split lines.", vbInformation, "Credit Card Payment"
        Exit Sub
    End If
    ' Nor for a HELOC in its draw period: it is paid by its Payment Option
    If sourceType = "HELOC Payment" And Not IsRepaymentHELOCForm(ws) Then
        MsgBox "A HELOC payment in its draw period doesn't use split lines. Choose its Payment " & _
               "Option, or choose Custom and type the amount: the interest is paid first and " & _
               "the rest goes to principal.", vbInformation, "HELOC Payment"
        Exit Sub
    End If
    ' Nor for a transfer: its whole amount goes to the Destination Account.
    ' (Lines already showing can still be turned off.)
    If sourceType = "Transfer" And Not mSplitMode Then
        MsgBox "A transfer moves its whole amount to the Destination Account, so it doesn't use split " & _
               "lines. For a payment or deposit split among categories, choose Charge or Credit.", _
               vbInformation, "Transfer"
        Exit Sub
    End If
    ' Nor are a repayment-period HELOC's lines turned off in Edit Series: its
    ' series is saved with the lines its repayment schedule works out.
    If sourceType = "HELOC Payment" And mEditMode = "EditSeries" Then
        MsgBox "This HELOC is in its repayment period, so each payment comes from its " & _
               "repayment schedule.", vbInformation, "HELOC Payment"
        Exit Sub
    End If

    modFinance.UnprotectSheet ws

    mSplitMode = Not mSplitMode
    ws.Range(NR_SPLIT_SECTION).EntireRow.Hidden = Not mSplitMode

    If mSplitMode Then
        ws.Range(NR_CATEGORY).Value = "(Split)"

        ' HELOC in its repayment period (one in its draw period was refused
        ' above): it amortizes like a loan -- seed live P&I from the amortization
        ' row (reuses PopulateLoanDefaults). The loan-style "P&I locked,
        ' extra-principal-only" lock is applied here and by the lock pass for
        ' srcType="HELOC Payment" + split mode.
        If Nz(ws.Range(NR_SOURCE_TYPE).Value, "") = "HELOC Payment" Then
            Dim prevEEt As Boolean
            prevEEt = Application.EnableEvents
            Application.EnableEvents = False
            mLoanAccountID = GetAccountIDByName(CStr(Nz(ws.Range(NR_HELOC_ACCOUNT).Value, "")))
            PopulateLoanDefaults ws
            ApplySplitLineLocks ws, "LoanExtraPrincipalOnly"
            AddExtraPrincipalLine ws, (mEditMode = "EditNext")
            Application.EnableEvents = prevEEt
        End If
    Else
        If ws.Range(NR_CATEGORY).Value = "(Split)" Then
            ws.Range(NR_CATEGORY).Value = ""
        End If
        ' Clear split lines
        ClearSplitEditor ws
    End If

    ' A HELOC payment's banner explains how extra principal is paid while its
    ' split lines show, and a transfer's Category is locked while it has none,
    ' so the editor is drawn again for the new state.
    If (sourceType = "HELOC Payment" Or sourceType = "Transfer") And mEditMode <> "" Then ReRenderEditor

    modFinance.ReprotectSheet ws
    Exit Sub

SplitFail:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "modScheduler.ToggleSplitEditor", errNum, errDesc, entryDepth, entryEvents, ws
    MsgBox "The split lines couldn't be shown or hidden because of an unexpected error (" & _
           modFinance.ErrorDetail(errNum, errDesc) & "). Please try again.", _
           vbCritical, "Split"
End Sub

' ============================================================
' CC ACCOUNT / AMOUNT OPTION CHANGED
' ============================================================

Public Sub OnCCAccountChanged()
    Dim ws As Worksheet
    Set ws = GetWS()
    ComputeCCPaymentAmount ws
    ' The card decides whether Edit Entire Series keeps the debt plan's
    ' option (a card in the plan) or leaves it free, so the form's locks and
    ' the line under the title are drawn again for the card chosen.
    If mEditMode <> "" Then ReRenderEditor
End Sub

Public Sub OnCCAmountOptionChanged()
    Dim ws As Worksheet
    Set ws = GetWS()
    ComputeCCPaymentAmount ws
End Sub

' ------------------------------------------------------------
' OnHELOCAmountOptionChanged - Schedule & Pay Bills change handler for a
' HELOC payment's Payment Option: every option but Custom works out the
' Amount, and Custom keeps the Amount as it is; the line under HELOC
' Account and the balance line follow (ShowDrawHELOCPayment).
' ------------------------------------------------------------
Public Sub OnHELOCAmountOptionChanged()
    Dim ws As Worksheet
    Set ws = GetWS()
    If mEditMode = "" Then Exit Sub
    If Not IsDrawHELOCForm(ws) Then Exit Sub
    modFinance.UnprotectSheet ws
    ShowDrawHELOCPayment ws
    modFinance.ReprotectSheet ws
End Sub

' ------------------------------------------------------------
' OnFrequencyChanged - Schedule & Pay Bills change handler for Frequency. A
' HELOC payment's interest is worked out per payment, so a HELOC payment in
' its draw period has its Amount and its lines worked out again for the new
' frequency. Other types are left alone.
' ------------------------------------------------------------
Public Sub OnFrequencyChanged()
    OnHELOCAmountOptionChanged
End Sub

' ------------------------------------------------------------
' OnAmountChanged - Schedule & Pay Bills change handler for the Amount. An
' amount typed for a credit card payment, or for a HELOC payment in its
' draw period, is a Custom amount: the Payment Option turns to Custom, so
' the amount is the one saved and posted (and a HELOC's line under HELOC
' Account and its balance line show what it pays). Amounts the code
' writes do not reach here (events are off), and other types are left
' alone.
' ------------------------------------------------------------
Public Sub OnAmountChanged()
    Dim ws As Worksheet
    Dim srcType As String
    Set ws = GetWS()
    If mEditMode = "" Then Exit Sub
    srcType = Trim(Nz(ws.Range(NR_SOURCE_TYPE).Value, ""))
    If srcType = "Credit Card Payment" Then
        If Trim(Nz(ws.Range(NR_CC_AMOUNT_OPTION).Value, "")) <> "Custom" Then
            modFinance.UnprotectSheet ws
            ws.Range(NR_CC_AMOUNT_OPTION).Value = "Custom"
            modFinance.ReprotectSheet ws
        End If
    ElseIf srcType = "HELOC Payment" Then
        If Not IsDrawHELOCForm(ws) Then Exit Sub
        modFinance.UnprotectSheet ws
        ws.Range(NR_HELOC_AMOUNT_OPTION).Value = HELOC_OPT_CUSTOM
        ShowDrawHELOCPayment ws
        modFinance.ReprotectSheet ws
    End If
End Sub

Private Sub ComputeCCPaymentAmount(ws As Worksheet)
    Dim ccName As String
    Dim ccAccountID As String
    Dim amountOption As String
    Dim payAmount As Double
    Dim errNum As Long, errDesc As String

    ccName = Trim(Nz(ws.Range(NR_CC_ACCOUNT).Value, ""))
    If ccName = "" Then Exit Sub

    ccAccountID = GetAccountIDByName(ccName)
    If ccAccountID = "" Then Exit Sub

    amountOption = Nz(ws.Range(NR_CC_AMOUNT_OPTION).Value, "Minimum")

    ' Save and restore EnableEvents to prevent recursive Worksheet_Change
    ' firing when TS_Amount is written below.
    Dim prevEE As Boolean
    prevEE = Application.EnableEvents
    Application.EnableEvents = False
    On Error GoTo CleanFail
    modFinance.UnprotectSheet ws

    ' Custom keeps the amount the user typed; every other option is worked
    ' out by the one rule both card payment forms use. TS_DebtPlanAmount
    ' is filled by PopulateSchedulerForm from the schedule's
    ' DebtPaymentAmount; this routine does not touch it.
    If amountOption <> "Custom" Then
        payAmount = modCreditCard.CardPaymentForOption(ccAccountID, amountOption)
        ws.Range(NR_AMOUNT).Value = modFinance.AsMoney(payAmount)
    End If

    modFinance.ReprotectSheet ws
    Application.EnableEvents = prevEE
    Exit Sub

CleanFail:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "ComputeCCPaymentAmount error: " & errNum & " - " & errDesc
    modFinance.ReprotectSheet ws
    SetEventsTo "ComputeCCPaymentAmount", prevEE
End Sub

' ============================================================
' LOAN ACCOUNT CHANGED
' ============================================================

Public Sub OnLoanAccountChanged()
    Dim ws As Worksheet
    Set ws = GetWS()

    Dim loanName As String
    loanName = Trim(Nz(ws.Range(NR_LOAN_ACCOUNT).Value, ""))
    If loanName = "" Then Exit Sub

    mLoanAccountID = GetAccountIDByName(loanName)
    If mLoanAccountID = "" Then Exit Sub

    PopulateLoanDefaults ws
End Sub

' ============================================================
' PAYEE CHANGED (payee memory)
' ============================================================

' ------------------------------------------------------------
' OnPayeeChanged - Schedule & Pay Bills change handler for the Payee
' field. For a Charge or Credit that is not split, a Category that is
' empty, or still holds the last suggestion, is filled with the category
' the payee was last used with (payee memory); a chosen category is kept.
' ------------------------------------------------------------
Public Sub OnPayeeChanged()
    Dim ws As Worksheet
    Set ws = GetWS()

    Dim srcType As String
    srcType = Trim(Nz(ws.Range(NR_SOURCE_TYPE).Value, ""))
    If srcType <> "Charge" And srcType <> "Credit" Then Exit Sub
    If mSplitMode Then Exit Sub

    Dim payee As String, suggestion As String
    payee = Trim(Nz(ws.Range(NR_PAYEE).Value, ""))
    suggestion = ""
    If payee <> "" Then suggestion = modFinance.PayeeMemoryCategory(payee)
    modFinance.PayeeMemoryApply ws, NR_CATEGORY, "Fill", suggestion
End Sub

' ------------------------------------------------------------
' EffectiveOrSeriesAmount - a schedule's amount for the grid, the form
' and a post: the effective amount whenever its cell holds a number,
' zero included (a card with nothing owed is due for nothing), else the
' series amount.
' ------------------------------------------------------------
Private Function EffectiveOrSeriesAmount(ByVal effectiveValue As Variant, _
                                         ByVal seriesValue As Variant) As Double
    EffectiveOrSeriesAmount = CDbl(Nz(seriesValue, 0))
    If IsEmpty(effectiveValue) Then Exit Function
    If IsNull(effectiveValue) Then Exit Function
    If isError(effectiveValue) Then
        Debug.Print "EffectiveOrSeriesAmount: the effective amount is an error value; the series amount is used."
        Exit Function
    End If
    If VarType(effectiveValue) = vbString Then
        Debug.Print "EffectiveOrSeriesAmount: the effective amount is text; the series amount is used."
        Exit Function
    End If
    If IsNumeric(effectiveValue) Then EffectiveOrSeriesAmount = CDbl(effectiveValue)
End Function

' ------------------------------------------------------------
' FormLinkedAccountBalance - the balance of the card or line named on the
' form, in cents: above 0.00 while it owes, below 0.00 in credit. The
' Credit Card field names it for a card payment, the HELOC Account field
' for a HELOC payment.
' ------------------------------------------------------------
Private Function FormLinkedAccountBalance(ws As Worksheet, ByVal srcType As String) As Double
    Dim linkedName As String, linkedID As String, owed As Double
    FormLinkedAccountBalance = 0
    If srcType = "Credit Card Payment" Then
        linkedName = Trim(Nz(ws.Range(NR_CC_ACCOUNT).Value, ""))
    ElseIf srcType = "HELOC Payment" Then
        linkedName = Trim(Nz(ws.Range(NR_HELOC_ACCOUNT).Value, ""))
    End If
    If linkedName = "" Then Exit Function
    linkedID = GetAccountIDByName(linkedName)
    If linkedID = "" Then
        Debug.Print "FormLinkedAccountBalance: no account named '" & linkedName & "'; balance 0."
        Exit Function
    End If
    owed = modFinance.GetAccountBalance(linkedID)
    FormLinkedAccountBalance = modFinance.AsMoney(owed)
End Function

' ------------------------------------------------------------
' OverrideAmountGiven - True when a one-time amount was saved for the
' next occurrence (any number, zero included); a blank means the override
' left the amount alone.
' ------------------------------------------------------------
Private Function OverrideAmountGiven(ByVal overrideValue As Variant) As Boolean
    OverrideAmountGiven = False
    If IsEmpty(overrideValue) Then Exit Function
    If IsNull(overrideValue) Then Exit Function
    If isError(overrideValue) Then Exit Function
    If VarType(overrideValue) = vbString Then Exit Function
    OverrideAmountGiven = IsNumeric(overrideValue)
End Function

Private Sub PopulateLoanDefaults(ws As Worksheet)
    Dim payInfo As Object ' Dictionary

    If mLoanAccountID = "" Then Exit Sub

    Set payInfo = modAmortization.GetNextAmortizationPayment(mLoanAccountID)
    If payInfo Is Nothing Then
        modFinance.UnprotectSheet ws
        ws.Range(NR_LOAN_PAY_INFO).Value = "No Upcoming Payment Found"
        modFinance.ReprotectSheet ws
        Exit Sub
    End If

    Dim principal As Double, interest As Double, total As Double
    principal = CDbl(payInfo("Principal"))
    interest = CDbl(payInfo("Interest"))
    total = principal + interest

    modFinance.UnprotectSheet ws

    ws.Range(NR_LOAN_PAY_INFO).Value = "P:  " & Format(principal, "#,##0.00") & _
        "  I:  " & Format(interest, "#,##0.00") & _
        "  Total (Principal + Interest only):  " & Format(total, "#,##0.00")

    ' Populate the Split Line Entries
    ClearSplitEditor ws

    Dim rngDesc As Range, rngCat As Range, rngAmt As Range
    Set rngDesc = ws.Range(NR_SPLIT_DESC)
    Set rngCat = ws.Range(NR_SPLIT_CAT)
    Set rngAmt = ws.Range(NR_SPLIT_AMT)

    ' Determine interest category from the loan's LoanType
    Dim interestCatID As String, interestCatName As String
    interestCatID = modFinance.GetLoanInterestCategoryID(mLoanAccountID)
    interestCatName = GetCategoryName(interestCatID)

    ' Line 1: Principal
    Dim sr As Long
    sr = SplitRangeRow(1)
    rngDesc.Cells(sr, 1).Value = "Loan Principal Reduction"
    rngCat.Cells(sr, 1).Value = GetCategoryName(CAT_LOAN_PRINCIPAL)
    rngAmt.Cells(sr, 1).Value = principal

    ' Line 2: Interest
    sr = SplitRangeRow(2)
    rngDesc.Cells(sr, 1).Value = "Loan Interest"
    rngCat.Cells(sr, 1).Value = interestCatName
    rngAmt.Cells(sr, 1).Value = interest

    ' Set total amount
    Dim escrowTotal As Double
    escrowTotal = PopulateLoanEscrowLines(ws, 3, payInfo("ScheduledDate"))

    ws.Range(NR_AMOUNT).Value = total + escrowTotal
    ' TS_SplitTotal + TS_SplitDiff are formula-driven; they recalc
    ' automatically from the TS_SplitLine*Amt cells + TS_Amount.

    ' Force split mode on
    mSplitMode = True
    ws.Range(NR_SPLIT_SECTION).EntireRow.Hidden = False
    ws.Range(NR_CATEGORY).Value = "(Split)"

    modFinance.ReprotectSheet ws
End Sub

Private Function PopulateLoanEscrowLines(ws As Worksheet, _
                                          ByVal startLine As Long, _
                                          ByVal escrowDate As Variant) As Double
    ' The loan's escrow items that apply on escrowDate (the next payment's
    ' due date; today when it is not a date), in their order (the lines a
    ' post pays: BuildSplitItemsFromTemplate reads the same items), one
    ' split line each from startLine. Returns their total.
    Dim lineNum As Long
    Dim escrowTotal As Double
    Dim escItem As Object

    PopulateLoanEscrowLines = 0
    If mLoanAccountID = "" Then Exit Function

    Dim rngDesc As Range, rngCat As Range, rngAmt As Range
    Set rngDesc = ws.Range(NR_SPLIT_DESC)
    Set rngCat = ws.Range(NR_SPLIT_CAT)
    Set rngAmt = ws.Range(NR_SPLIT_AMT)

    lineNum = startLine
    escrowTotal = 0

    For Each escItem In modEscrow.GetEscrowItemsForAccount(mLoanAccountID, True, escrowDate)
        If lineNum > MAX_SPLIT_LINES Then Exit For
        Dim sr As Long
        sr = SplitRangeRow(lineNum)
        rngDesc.Cells(sr, 1).Value = IIf(CStr(escItem("Description")) = "", "Escrow", escItem("Description"))
        rngCat.Cells(sr, 1).Value = GetCategoryName(CStr(escItem("CategoryID")))
        Dim escAmt As Double
        escAmt = modFinance.AsMoney(escItem("EffectiveMonthly"))
        rngAmt.Cells(sr, 1).Value = escAmt
        escrowTotal = escrowTotal + escAmt
        lineNum = lineNum + 1
    Next escItem

    PopulateLoanEscrowLines = escrowTotal
End Function

' ============================================================
' CLEAR FORM / CLEAR SPLIT LINE ENTRIES
' ============================================================

Public Sub ClearSchedulerForm()
    ' Cancel: closes the editor and shows the whole grid again
    ' (ResetSchedulerForm, which the code runs itself). Both builds run it
    ' as well, inside their batch; a failure there is passed on, so the
    ' build report records it.
    Dim errNum As Long, errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean

    On Error GoTo ClearFail
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents
    ResetSchedulerForm
    Exit Sub

ClearFail:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "ClearSchedulerForm", errNum, errDesc, entryDepth, entryEvents, GetWS()
    If entryDepth > 0 Then Err.Raise errNum, "modScheduler.ClearSchedulerForm", errDesc
    MsgBox "The form couldn't be cleared because of an unexpected error (" & _
           modFinance.ErrorDetail(errNum, errDesc) & "). Please try again.", _
           vbCritical, "Cancel"
End Sub

' ------------------------------------------------------------
' ResetSchedulerForm - empties the editor, hides its sections and shows the
' whole grid. Errors pass to the caller: Cancel's ClearSchedulerForm, Create
' New, the card payment set up from Account Manager, or a save dispatcher.
' ------------------------------------------------------------
Private Sub ResetSchedulerForm()
    Dim ws As Worksheet
    Dim eventsWereOn As Boolean
    Set ws = GetWS()

    modFinance.UnprotectSheet ws

    ' Suppress events to prevent Worksheet_Change handlers from
    ' firing (and re-protecting the sheet) during field clears; they go
    ' back as they were found (off inside a save's batch or a build).
    eventsWereOn = Application.EnableEvents
    Application.EnableEvents = False

    ws.Range(NR_PAYEE).Value = ""
    ws.Range(NR_ACCOUNT).Value = ""
    ws.Range(NR_AMOUNT).Value = ""
    ws.Range(NR_NEXT_DUE).Value = ""
    ws.Range(NR_SOURCE_TYPE).Value = ""
    ws.Range(NR_FREQUENCY).Value = ""
    ws.Range(NR_CATEGORY).Value = ""
    ws.Range(NR_IS_AUTOPAY).Value = False
    ws.Range(NR_MEMO).Value = ""
    ws.Range(NR_DEST_ACCOUNT).Value = ""
    ws.Range(NR_CC_ACCOUNT).Value = ""
    ws.Range(NR_CC_AMOUNT_OPTION).Value = ""
    ws.Range(NR_DEBT_PLAN_AMT).Value = ""
    ws.Range(NR_LOAN_ACCOUNT).Value = ""
    ws.Range(NR_LOAN_PAY_INFO).Value = ""
    ws.Range(NR_HELOC_ACCOUNT).Value = ""
    ws.Range(NR_HELOC_INFO).Value = ""
    ws.Range(NR_HELOC_AMOUNT_OPTION).Value = ""
    ws.Range(NR_HELOC_PRINCIPAL).Value = ""
    ws.Range(NR_SELECTED_ID).Value = ""
    RecordLoadedScheduleCode ws, ""
    ShowSchedulerMode ws, ""
    WriteEditMode ws, ""
    modFinance.PayeeMemoryApply ws, NR_CATEGORY, "Forget"

    Application.EnableEvents = eventsWereOn

    ' Hide all optional sections
    ws.Range(NR_DEST_SECTION).EntireRow.Hidden = True
    ws.Range(NR_CC_SECTION).EntireRow.Hidden = True
    ws.Range(NR_LOAN_SECTION).EntireRow.Hidden = True
    ws.Range(NR_SPLIT_SECTION).EntireRow.Hidden = True
    ws.Range(NR_HELOC_SECTION).EntireRow.Hidden = True

    ' Reset state
    mSplitMode = False
    mEditMode = ""
    mLoanAccountID = ""
    mFormIgnoresOverride = False
    mHELOCViewCapped = False

    ClearSplitEditor ws

    ' Unlock every editor field that mode-aware rendering may have locked
    UnlockAllEditorFields ws

    ' Restore grid + button visibility
    ShowAllSchedulerGridRows
    ApplyModeButtonVisibility ws, ""

    modFinance.ReprotectSheet ws

    ' Reset active cell to TS_ScrollTarget (cleaner UX after grid restore -
    ' avoids leaving the cursor in a now-hidden row or off-screen).
    ' The scroll runs AFTER any BeginBatch unwind, and waits for the sheet to
    ' show while a navigation button holds the screen.
    On Error Resume Next
    modFinance.ScrollTo ws.Range("TS_ScrollTarget")
    On Error GoTo 0
End Sub

Private Sub RecordLoadedScheduleCode(ws As Worksheet, ByVal scheduleID As String)
    ' Keeps the loaded scheduled transaction's code (modFinance's
    ' RecordFingerprint) in the hidden TS_LoadedSnapshot cell, or empties it
    ' when nothing is loaded.
    ' A failure leaves the cell empty, so nothing is compared with an old
    ' code.
    Dim rng As Range
    Dim errNum As Long, errDesc As String
    Set rng = modFinance.NamedRangeOrNothing("TS_LoadedSnapshot")
    If rng Is Nothing Then
        Debug.Print "RecordLoadedScheduleCode: the name TS_LoadedSnapshot is missing; changes made elsewhere will not be noticed."
        Exit Sub
    End If
    On Error GoTo RecordFail
    If scheduleID = "" Then
        rng.Cells(1, 1).Value = ""
    Else
        rng.Cells(1, 1).Value = LoadedScheduleCode(scheduleID)
    End If
    Exit Sub

RecordFail:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "RecordLoadedScheduleCode error: " & errNum & " - " & errDesc & " (" & scheduleID & ")"
    On Error Resume Next
    rng.Cells(1, 1).Value = ""
End Sub

Private Function LoadedScheduleCode(ByVal scheduleID As String) As String
    ' Everything stored for a scheduled transaction that the form loads:
    ' the series, its split lines and a waiting one-time change.
    LoadedScheduleCode = modFinance.RecordFingerprint(scheduleID, _
        Array(modFinance.TBL_SCHEDULED, modFinance.TBL_SPLIT_TEMPLATES, TBL_NEXTONCE_SPLITS), _
        Array("ScheduleID", "ScheduleID", "ScheduleID"))
End Function

' ------------------------------------------------------------
' ClearFormIfScheduleChanged - the scheduled transaction open in the form
' was changed on another sheet after it was loaded here (Account Manager,
' the Loan Wizard, an imported or deleted loan payment): the form is
' cleared, so Save cannot write its older figures back, and the line at
' the top of the sheet says so. Run when the sheet is shown and at Save.
' True when the form was cleared.
' ------------------------------------------------------------
Public Function ClearFormIfScheduleChanged() As Boolean
    Dim ws As Worksheet
    Dim rng As Range
    Dim schedID As String, keptCode As String, payee As String
    Dim tbl As ListObject
    Dim r As Long

    ClearFormIfScheduleChanged = False
    Set ws = GetWS()
    schedID = Trim$(modFinance.CellKey(ws.Range(NR_SELECTED_ID).Value))
    If schedID = "" Then Exit Function
    Set rng = modFinance.NamedRangeOrNothing("TS_LoadedSnapshot")
    If rng Is Nothing Then Exit Function
    keptCode = modFinance.CellKey(rng.Cells(1, 1).Value)
    If keptCode = "" Then Exit Function
    If LoadedScheduleCode(schedID) = keptCode Then Exit Function

    ' The payee as stored; one removed meanwhile (a loan's schedule built
    ' again) is named as the form showed it, and cannot be loaded again.
    payee = ""
    r = 0
    Set tbl = modFinance.GetTable(modFinance.TBL_SCHEDULED)
    If Not tbl Is Nothing Then
        r = modFinance.FindTableRow(tbl, "ScheduleID", schedID)
        If r > 0 Then payee = modFinance.CellKey(tbl.DataBodyRange.Cells(r, tbl.ListColumns("PayeeName").Index).Value)
    End If
    If payee = "" Then payee = Trim$(modFinance.CellKey(ws.Range(NR_PAYEE).Value))
    If payee = "" Then payee = "This scheduled transaction"
    Debug.Print "ClearFormIfScheduleChanged: " & schedID & " changed since it was loaded; the form is cleared."
    ResetSchedulerForm
    If r > 0 Then
        ShowSchedulerMode ws, payee & " was changed elsewhere after it was loaded here, so the form was cleared.  " & _
                              "Double-click it in the grid to load it again.", modFinance.SEV_ERROR
    Else
        ShowSchedulerMode ws, payee & " was changed elsewhere after it was loaded here, so the form was cleared.", _
                          modFinance.SEV_ERROR
    End If
    ClearFormIfScheduleChanged = True
End Function

Private Sub ClearSplitEditor(ws As Worksheet)
    Dim rngDesc As Range, rngCat As Range, rngAmt As Range
    Set rngDesc = ws.Range(NR_SPLIT_DESC)
    Set rngCat = ws.Range(NR_SPLIT_CAT)
    Set rngAmt = ws.Range(NR_SPLIT_AMT)

    Dim i As Long, sr As Long
    For i = 1 To MAX_SPLIT_LINES
        sr = SplitRangeRow(i)
        rngDesc.Cells(sr, 1).Value = ""
        rngCat.Cells(sr, 1).Value = ""
        rngAmt.Cells(sr, 1).Value = ""
    Next i

    ' TS_SplitTotal + TS_SplitDiff are formula-driven; they self-clear
    ' to 0 when the split line cells + TS_Amount are blank.
End Sub

' ============================================================
' POPULATE FORM: Double-click grid row or Edit action
' ============================================================

Public Sub PopulateSchedulerForm(ByVal scheduleID As String, _
                                 Optional ByVal ignoreOverride As Boolean = False)
    ' ignoreOverride = True loads the SERIES values and leaves a pending
    ' one-time override out (Edit Series, which discards the override on
    ' Save).  The default shows the override, which is the next occurrence.
    ' The sheets' events are off while the form is filled (nothing here
    ' relies on the sheet's change handler) and go back as they were found.
    Dim ws As Worksheet
    Dim tbl As ListObject
    Dim i As Long
    Dim found As Boolean
    Dim entryEvents As Boolean

    entryEvents = Application.EnableEvents
    Set ws = GetWS()

    On Error Resume Next
    Set tbl = ThisWorkbook.Worksheets(modFinance.SH_SCHEDULED) _
              .ListObjects(modFinance.TBL_SCHEDULED)
    On Error GoTo 0
    If tbl Is Nothing Then Exit Sub

    Dim cSID As Long
    cSID = tbl.ListColumns("ScheduleID").Index
    found = False

    For i = 1 To tbl.ListRows.count
        If Nz(tbl.ListRows(i).Range.Cells(1, cSID).Value, "") = scheduleID Then
            found = True
            Exit For
        End If
    Next i

    If Not found Then
        MsgBox "That scheduled transaction could not be found.", vbExclamation
        Exit Sub
    End If

    Dim r As Range
    Set r = tbl.ListRows(i).Range

    ' Read all fields
    Dim srcType As String, payee As String, acctID As String
    Dim destAcctID As String, catID As String, memo As String
    Dim freq As String, debtType As String, linkedDebtID As String
    Dim amount As Double, isAutoPay As Boolean
    Dim nextDue As Variant, amountType As String
    Dim useDebtPlan As Boolean

    srcType = Nz(r.Cells(1, tbl.ListColumns("SourceType").Index).Value, "")
    payee = Nz(r.Cells(1, tbl.ListColumns("PayeeName").Index).Value, "")
    acctID = Nz(r.Cells(1, tbl.ListColumns("AccountID").Index).Value, "")
    destAcctID = Nz(r.Cells(1, tbl.ListColumns("DestinationAccountID").Index).Value, "")
    catID = Nz(r.Cells(1, tbl.ListColumns("CategoryID").Index).Value, "")
    memo = Nz(r.Cells(1, tbl.ListColumns("Memo").Index).Value, "")
    freq = Nz(r.Cells(1, tbl.ListColumns("Frequency").Index).Value, "")
    amountType = Nz(r.Cells(1, tbl.ListColumns("AmountType").Index).Value, "Fixed")
    useDebtPlan = modFinance.IsYesOrTrue(r.Cells(1, tbl.ListColumns("UseDebtPlanAmount").Index).Value)
    isAutoPay = modFinance.IsYesOrTrue(r.Cells(1, tbl.ListColumns("IsAutoPay").Index).Value)
    nextDue = r.Cells(1, tbl.ListColumns("NextDueDate").Index).Value
    debtType = Nz(r.Cells(1, tbl.ListColumns("DebtPaymentType").Index).Value, "")
    linkedDebtID = Nz(r.Cells(1, tbl.ListColumns("LinkedDebtAccountID").Index).Value, "")

    ' Amount: the effective amount whenever the column holds a number - zero
    ' included (a card with nothing owed) - else the series amount.
    amount = EffectiveOrSeriesAmount(r.Cells(1, tbl.ListColumns("EffectiveAmount").Index).Value, _
                                     r.Cells(1, tbl.ListColumns("Amount").Index).Value)

    ' Apply one-time override if active (a one-time amount of zero counts)
    Dim hasOverride As Boolean, ovAmtGiven As Boolean
    hasOverride = modFinance.IsYesOrTrue(r.Cells(1, tbl.ListColumns("NextOnceActive").Index).Value) _
                  And Not ignoreOverride
    ovAmtGiven = False
    If hasOverride Then
        Dim ovAmt As Variant
        ovAmt = r.Cells(1, tbl.ListColumns("NextOnceAmount").Index).Value
        If OverrideAmountGiven(ovAmt) Then
            amount = CDbl(ovAmt)
            ovAmtGiven = True
        End If
        Dim ovPayeePop As String
        ovPayeePop = Nz(r.Cells(1, tbl.ListColumns("NextOncePayee").Index).Value, "")
        If ovPayeePop <> "" Then payee = ovPayeePop
        Dim ovMemoPop As String
        ovMemoPop = Nz(r.Cells(1, tbl.ListColumns("NextOnceMemo").Index).Value, "")
        If ovMemoPop <> "" Then memo = ovMemoPop
        Dim ovDuePop As Variant
        ovDuePop = r.Cells(1, tbl.ListColumns("NextOnceDueDate").Index).Value
        If IsDate(ovDuePop) Then nextDue = CDate(ovDuePop)
        ' Account / Category override reads
        Dim ovAcctPop As String
        ovAcctPop = Nz(r.Cells(1, tbl.ListColumns("NextOnceAccount").Index).Value, "")
        If ovAcctPop <> "" Then acctID = ovAcctPop
        Dim ovCatPop As String
        ovCatPop = Nz(r.Cells(1, tbl.ListColumns("NextOnceCategory").Index).Value, "")
        If ovCatPop <> "" Then catID = ovCatPop
    End If

    ' Map SourceType + DebtPaymentType to display label
    Dim displayType As String
    Select Case debtType
        Case "Credit Card":        displayType = "Credit Card Payment"
        Case "Amortization Schedule": displayType = "Loan Payment"
        Case "HELOC":              displayType = "HELOC Payment"
        Case Else
            Select Case srcType
                Case "Bill":     displayType = "Charge"
                Case "Income":   displayType = "Credit"
                Case "Transfer": displayType = "Transfer"
                Case Else:       displayType = "Charge"
            End Select
    End Select

    ' Map AmountType to CC amount option label (matches TS_CCAmountOption dropdown)
    Dim ccOption As String
    If useDebtPlan Then
        ccOption = "Debt Plan"
    Else
        Select Case amountType
            Case "Minimum":         ccOption = "Minimum"
            Case "Statement":       ccOption = "Statement"
            Case "Current Balance": ccOption = "Current Balance"
            Case "Debt Plan":       ccOption = "Debt Plan"
            Case Else:              ccOption = "Custom"
        End Select
    End If
    ' A card payment whose next occurrence has a one-time amount saved shows
    ' that amount, as a Custom amount.
    If displayType = "Credit Card Payment" And ovAmtGiven Then ccOption = "Custom"

    modFinance.UnprotectSheet ws
    Application.EnableEvents = False

    ws.Range(NR_SELECTED_ID).Value = scheduleID
    RecordLoadedScheduleCode ws, scheduleID
    ' The cells of the transfer, card, loan and HELOC sections start empty,
    ' as the form's reset leaves them, and each is filled below for its own
    ' type only: a card or account left from an earlier load would otherwise
    ' decide what this one shows or locks.
    ws.Range(NR_DEST_ACCOUNT).Value = ""
    ws.Range(NR_CC_ACCOUNT).Value = ""
    ws.Range(NR_CC_AMOUNT_OPTION).Value = ""
    ws.Range(NR_DEBT_PLAN_AMT).Value = ""
    ws.Range(NR_LOAN_ACCOUNT).Value = ""
    ws.Range(NR_LOAN_PAY_INFO).Value = ""
    ws.Range(NR_HELOC_ACCOUNT).Value = ""
    ws.Range(NR_HELOC_INFO).Value = ""
    ws.Range(NR_HELOC_AMOUNT_OPTION).Value = ""
    ws.Range(NR_HELOC_PRINCIPAL).Value = ""
    ws.Range(NR_SOURCE_TYPE).Value = displayType
    ws.Range(NR_PAYEE).Value = payee
    ws.Range(NR_FREQUENCY).Value = freq
    ws.Range(NR_IS_AUTOPAY).Value = isAutoPay
    ws.Range(NR_MEMO).Value = memo

    If IsDate(nextDue) Then
        ws.Range(NR_NEXT_DUE).Value = CDate(nextDue)
    End If

    ' Amount: for CC payments in EditNext mode or with an override, always show
    ' the resolved amount so the user can review/edit it.
    ' In EditSeries mode with a live amount type, suppress (amount driven by CC section).
    ' The form shows the amount relative to its type (an income is positive
    ' here although it is stored negative); TypeSign does the translation.
    If displayType = "Credit Card Payment" And Not hasOverride _
       And (mEditMode = "EditSeries" Or mEditMode = "NewSchedule") Then
        If ccOption <> "Custom" Then
            ws.Range(NR_AMOUNT).Value = ""
        Else
            ws.Range(NR_AMOUNT).Value = Abs(amount)
        End If
    Else
        ws.Range(NR_AMOUNT).Value = amount * TypeSign(displayType)
    End If

    If acctID <> "" Then
        ws.Range(NR_ACCOUNT).Value = modFinance.GetAccountName(acctID)
    End If

    If catID <> "" Then
        ws.Range(NR_CATEGORY).Value = GetCategoryName(catID)
    End If
    ' A loaded category is the series' own, never a payee-memory suggestion.
    modFinance.PayeeMemoryApply ws, NR_CATEGORY, "Forget"

    ' Show/hide sections
    ws.Range(NR_DEST_SECTION).EntireRow.Hidden = True
    ws.Range(NR_CC_SECTION).EntireRow.Hidden = True
    ws.Range(NR_LOAN_SECTION).EntireRow.Hidden = True
    ws.Range(NR_SPLIT_SECTION).EntireRow.Hidden = True
    ws.Range(NR_HELOC_SECTION).EntireRow.Hidden = True
    mSplitMode = False
    mLoanAccountID = ""
    mHELOCViewCapped = False
    ' The split lines of whatever was loaded before are emptied: every type
    ' that has lines loads its own below, and the hidden lines of another
    ' schedule would otherwise count in the balance lines.
    ClearSplitEditor ws
    ' Set when a HELOC payment in its draw period is shown: its Amount, the
    ' line under HELOC Account and the balance line are worked out below.
    Dim drawHELOCShown As Boolean
    drawHELOCShown = False

    Select Case displayType
        Case "Transfer"
            ws.Range(NR_DEST_SECTION).EntireRow.Hidden = False
            Dim destNamePop As String
            destNamePop = ""
            If destAcctID <> "" Then
                destNamePop = modFinance.GetAccountName(destAcctID)
                ws.Range(NR_DEST_ACCOUNT).Value = destNamePop
            End If
            ' Show derived payee = destination account name; field is locked
            ' via ReRenderEditor. A transfer has no category of its own (split
            ' lines, when it has them, carry theirs): the Category shows blank
            ' and is locked while it has none.
            ws.Range(NR_PAYEE).Value = destNamePop
            ws.Range(NR_CATEGORY).Value = ""

        Case "Credit Card Payment"
            ws.Range(NR_CC_SECTION).EntireRow.Hidden = False
            If linkedDebtID <> "" Then
                ws.Range(NR_CC_ACCOUNT).Value = modFinance.GetAccountName(linkedDebtID)
                ws.Range(NR_CC_AMOUNT_OPTION).Value = ccOption
                ' Populate TS_DebtPlanAmount from tbl_ScheduledTrans[DebtPaymentAmount]
                ' when the schedule uses the debt plan amount.
                If useDebtPlan Then
                    Dim dpAmtPop As Variant
                    dpAmtPop = r.Cells(1, tbl.ListColumns("DebtPaymentAmount").Index).Value
                    If IsNumeric(dpAmtPop) Then
                        If CDbl(Nz(dpAmtPop, 0)) > 0 Then
                            ws.Range(NR_DEBT_PLAN_AMT).Value = CDbl(dpAmtPop)
                        Else
                            ws.Range(NR_DEBT_PLAN_AMT).Value = "N/A"
                        End If
                    Else
                        ws.Range(NR_DEBT_PLAN_AMT).Value = "N/A"
                    End If
                Else
                    ws.Range(NR_DEBT_PLAN_AMT).Value = ""
                End If
                ' Only recompute CC amount when no one-time override is
                ' pending: ComputeCCPaymentAmount has no override
                ' awareness and would overwrite the override amount that
                ' was just written to TS_Amount. (EditNext is likewise
                ' already resolved from NextOnceAmount.)
                If mEditMode <> "EditNext" And Not hasOverride Then
                    ComputeCCPaymentAmount ws
                End If
            End If

        Case "Loan Payment"
            ws.Range(NR_LOAN_SECTION).EntireRow.Hidden = False
            If linkedDebtID <> "" Then
                mLoanAccountID = linkedDebtID
                ws.Range(NR_LOAN_ACCOUNT).Value = modFinance.GetAccountName(linkedDebtID)
            End If
            ' The loan's figures are worked out once, by PopulateLoanDefaults,
            ' from the next amortization row: the line under Loan Account,
            ' the split lines (principal, interest, escrow) and the Amount.
            ' The series' principal and interest lines are saved to be worked
            ' out at each payment, so LoadSplitTemplate would show them at 0.
            PopulateLoanDefaults ws

            ' PopulateLoanDefaults writes the Amount as the row's principal and
            ' interest plus escrow. A pending one-time amount above that is
            ' extra principal: its line and the amount are put back after it
            ' (a loan keeps its one-time amount in NextOnceAmount).
            If hasOverride And amount > 0 Then
                ApplyLoanOverrideAmount ws, amount
            Else
                ' Base P&I+escrow stays the contractual payment; the debt
                ' plan's extra for the loan fills an extra-principal split
                ' line so TS_Amount matches the grid and what posts. Reuses
                ' the override path's routine. Edit Series shows the series
                ' itself, without the extra.
                Dim loanPlanExtra As Double
                loanPlanExtra = modDebtPlan.PlanExtraForLoan(linkedDebtID)
                If loanPlanExtra > 0 And Not ignoreOverride Then
                    ApplyLoanOverrideAmount ws, modFinance.AsMoney(CDbl(Nz(ws.Range(NR_AMOUNT).Value, 0)) + loanPlanExtra)
                End If
            End If

            ' Mode-specific banner and extra-principal slot now handled by
            ' ReRenderEditor (called after PopulateSchedulerForm).

        Case "HELOC Payment"
            ws.Range(NR_HELOC_SECTION).EntireRow.Hidden = False
            If linkedDebtID <> "" And GetHELOCPhase(linkedDebtID) = "Repayment" Then
                ' Repayment phase: amortizes like a loan. Seed live P&I from the
                ' amortization row (reuses PopulateLoanDefaults) and show a P&I
                ' info line. The generic split-template load further below is
                ' skipped for this case.
                Dim rpTotal As Double
                rpTotal = GetHELOCRepaymentTotal(linkedDebtID)
                ws.Range(NR_HELOC_ACCOUNT).Value = modFinance.GetAccountName(linkedDebtID)
                ws.Range(NR_HELOC_INFO).Value = "Repayment period:  principal + interest = " & _
                    modFinance.FormatMoney(rpTotal) & " (from the amortization schedule)."
                mLoanAccountID = linkedDebtID
                PopulateLoanDefaults ws
                ws.Range(NR_AMOUNT).Value = rpTotal
                ' A pending one-time amount above the payment is extra
                ' principal, as for a loan: restore its line and the amount;
                ' otherwise the debt plan's extra for the HELOC, as for a loan
                ' (not in Edit Series, which shows the series itself).
                If hasOverride And amount > 0 Then
                    ApplyLoanOverrideAmount ws, amount
                ElseIf Not ignoreOverride Then
                    Dim helocPlanExtra As Double
                    helocPlanExtra = modDebtPlan.PlanExtraForLoan(linkedDebtID)
                    If helocPlanExtra > 0 Then
                        ApplyLoanOverrideAmount ws, modFinance.AsMoney(rpTotal + helocPlanExtra)
                    End If
                End If
            ElseIf linkedDebtID <> "" Then
                ' Draw period: paid by its Payment Option, as a card is. The
                ' option, and a Custom amount, is the one saved for the next
                ' payment (a one-time choice, else the series'), or the
                ' series' own in Edit Entire Series. ShowDrawHELOCPayment,
                ' below, works out the Amount of every other option. Post
                ' shows a Custom amount larger than the HELOC owes with
                ' interest as what a post pays today, the list's figure; the
                ' other modes show it as saved.
                Dim helocOpt As String, helocCustom As Double
                Dim helocCapPay As Double, helocCapInt As Double, helocCapPrin As Double
                DrawHELOCRowChoice tbl, r, ignoreOverride, helocOpt, helocCustom
                drawHELOCShown = True
                ws.Range(NR_HELOC_ACCOUNT).Value = modFinance.GetAccountName(linkedDebtID)
                ws.Range(NR_HELOC_AMOUNT_OPTION).Value = helocOpt
                If helocOpt = HELOC_OPT_CUSTOM Then
                    helocCapPay = DrawHELOCPayment(linkedDebtID, freq, helocOpt, helocCustom, _
                                                   helocCapInt, helocCapPrin)
                    If mEditMode = "Post" And Not ignoreOverride And _
                       helocCapPay <> modFinance.AsMoney(helocCustom) Then
                        ws.Range(NR_AMOUNT).Value = helocCapPay
                        mHELOCViewCapped = True
                    Else
                        ws.Range(NR_AMOUNT).Value = modFinance.AsMoney(helocCustom)
                    End If
                End If
            End If
    End Select

    ' Split lines on non-loan/non-CC/non-HELOC types (a HELOC's lines in its
    ' repayment period come from PopulateLoanDefaults above; one in its draw
    ' period has none).
    ' If a one-time override is pending (saved via EditNext), load THAT into
    ' the editor so the user sees/edits what will post next; otherwise load
    ' the series template.
    If displayType <> "Loan Payment" And displayType <> "Credit Card Payment" _
       And displayType <> "HELOC Payment" Then
        If HasNextOnceSplits(scheduleID) And Not ignoreOverride Then
            mSplitMode = True
            ws.Range(NR_SPLIT_SECTION).EntireRow.Hidden = False
            ws.Range(NR_CATEGORY).Value = "(Split)"
            LoadNextOnceSplits ws, scheduleID
        ElseIf HasSplitTemplate(scheduleID) Then
            mSplitMode = True
            ws.Range(NR_SPLIT_SECTION).EntireRow.Hidden = False
            ws.Range(NR_CATEGORY).Value = "(Split)"
            LoadSplitTemplate ws, scheduleID
        End If
    End If

    ' A HELOC in its draw period: its Amount, the line under HELOC Account
    ' and the principal the balance line reads.
    If drawHELOCShown Then ShowDrawHELOCPayment ws

    mFormIgnoresOverride = ignoreOverride

    modFinance.ReprotectSheet ws
    Application.EnableEvents = entryEvents
End Sub

' ============================================================
' LOAD SPLIT TEMPLATE from tbl_SplitTemplates
' ============================================================

Private Sub LoadSplitTemplate(ws As Worksheet, ByVal scheduleID As String)
    Dim tbl As ListObject
    Dim i As Long, lineNum As Long
    Dim splitTotal As Double

    On Error Resume Next
    Set tbl = ThisWorkbook.Worksheets(modFinance.SH_SPLIT_TEMPLATES) _
              .ListObjects(modFinance.TBL_SPLIT_TEMPLATES)
    On Error GoTo 0
    If tbl Is Nothing Then Exit Sub

    ClearSplitEditor ws

    Dim cSched As Long, cCatID As Long, cDesc As Long
    Dim cFixed As Long
    Dim cSort As Long, cActive As Long
    cSched = tbl.ListColumns("ScheduleID").Index
    cCatID = tbl.ListColumns("CategoryID").Index
    cDesc = tbl.ListColumns("Description").Index
    cFixed = tbl.ListColumns("FixedAmount").Index
    cSort = tbl.ListColumns("SortOrder").Index
    cActive = tbl.ListColumns("IsActive").Index

    Dim rngDesc As Range, rngCat As Range, rngAmt As Range
    Set rngDesc = ws.Range(NR_SPLIT_DESC)
    Set rngCat = ws.Range(NR_SPLIT_CAT)
    Set rngAmt = ws.Range(NR_SPLIT_AMT)

    ' Stored lines carry the absolute direction; the form shows them
    ' relative to the transaction type already written to the form.
    Dim dirSign As Double
    dirSign = TypeSign(Nz(ws.Range(NR_SOURCE_TYPE).Value, ""))

    lineNum = 0
    splitTotal = 0

    ' Collect matching template lines sorted by SortOrder
    Dim templateLines As Object
    Set templateLines = CreateObject("Scripting.Dictionary")

    For i = 1 To tbl.ListRows.count
        If Nz(tbl.ListRows(i).Range.Cells(1, cSched).Value, "") = scheduleID And _
           modFinance.IsYesOrTrue(Nz(tbl.ListRows(i).Range.Cells(1, cActive).Value, True)) Then
            Dim sortKey As String
            sortKey = Format(Nz(tbl.ListRows(i).Range.Cells(1, cSort).Value, 99), "000") & _
                      "-" & Format(i, "000")
            templateLines(sortKey) = i
        End If
    Next i

    If templateLines.count = 0 Then Exit Sub

    Dim keys As Variant
    keys = templateLines.keys

    ' Simple sort
    Dim k As Long, tmpKey As Variant
    For i = LBound(keys) To UBound(keys) - 1
        For k = i + 1 To UBound(keys)
            If keys(k) < keys(i) Then
                tmpKey = keys(i): keys(i) = keys(k): keys(k) = tmpKey
            End If
        Next k
    Next i

    For i = LBound(keys) To UBound(keys)
        lineNum = lineNum + 1
        If lineNum > MAX_SPLIT_LINES Then Exit For

        Dim tblRow As Long
        tblRow = templateLines(keys(i))

        Dim sr As Long
        sr = SplitRangeRow(lineNum)

        Dim tmplCatID As String, tmplFixed As Double
        tmplCatID = Nz(tbl.ListRows(tblRow).Range.Cells(1, cCatID).Value, "")
        tmplFixed = CDbl(Nz(tbl.ListRows(tblRow).Range.Cells(1, cFixed).Value, 0))

        rngDesc.Cells(sr, 1).Value = Nz(tbl.ListRows(tblRow).Range.Cells(1, cDesc).Value, "")

        If tmplCatID <> "" Then
            rngCat.Cells(sr, 1).Value = GetCategoryName(tmplCatID)
        End If

        ' Only "Fixed" and "Calculated" amount types remain.
        ' Loan P&I lines (AmountType="Calculated") get live values from
        ' PopulateLoanDefaults -- here we just show the stored FixedAmount
        ' (usually 0 for Calculated loan rows, real number for Fixed rows).
        rngAmt.Cells(sr, 1).Value = tmplFixed * dirSign
        splitTotal = splitTotal + tmplFixed * dirSign
    Next i

    ' TS_SplitTotal + TS_SplitDiff are formula-driven; they recalc
    ' automatically as TS_SplitLine*Amt cells populate.
End Sub

' ============================================================
' READ SPLIT LINE ENTRIES (returns Collection of Dictionaries)
' ============================================================

Private Function ReadSplitEditorLines(ws As Worksheet) As Collection
    ' Returns the Split Line Entries in the STORED convention (absolute
    ' direction: a credit line is negative).  The form shows lines
    ' relative to the transaction type, so every amount is translated
    ' here, at the read boundary; the template, override and post writers
    ' all consume this collection unchanged.
    Dim result As Collection
    Set result = New Collection

    Dim rngDesc As Range, rngCat As Range, rngAmt As Range
    Set rngDesc = ws.Range(NR_SPLIT_DESC)
    Set rngCat = ws.Range(NR_SPLIT_CAT)
    Set rngAmt = ws.Range(NR_SPLIT_AMT)

    Dim dirSign As Double
    dirSign = TypeSign(Nz(ws.Range(NR_SOURCE_TYPE).Value, ""))

    Dim i As Long, sr As Long
    For i = 1 To MAX_SPLIT_LINES
        sr = SplitRangeRow(i)

        Dim catName As String, amt As Double
        catName = Trim(Nz(rngCat.Cells(sr, 1).Value, ""))
        amt = CDbl(Nz(rngAmt.Cells(sr, 1).Value, 0))

        If catName <> "" And amt <> 0 Then
            Dim item As Object
            Set item = CreateObject("Scripting.Dictionary")
            item("Description") = Nz(rngDesc.Cells(sr, 1).Value, "")
            item("CategoryID") = GetCategoryIDByName(catName)
            item("CategoryName") = catName
            item("Amount") = amt * dirSign
            item("Allocation") = "Fixed"
            result.Add item
        End If
    Next i

    Set ReadSplitEditorLines = result
End Function

' ============================================================
' RECALCULATE SPLIT ALLOCATIONS
' ============================================================

' ============================================================
' ADD EXTRA PRINCIPAL LINE for EditNext loan payments
' ============================================================

Private Sub AddExtraPrincipalLine(ws As Worksheet, Optional ByVal selectAmount As Boolean = True)
    ' Adds a pre-populated but blank-amount split line for extra principal.
    ' Called when a loan payment renders in Post or Edit Next mode (and by
    ' the HELOC populate path).  selectAmount moves the cursor to the new
    ' line's amount cell; Post mode passes False so a grid double-click does
    ' not jump the selection into the Split Line Entries.

    Dim rngDesc As Range, rngCat As Range, rngAmt As Range
    Set rngDesc = ws.Range(NR_SPLIT_DESC)
    Set rngCat = ws.Range(NR_SPLIT_CAT)
    Set rngAmt = ws.Range(NR_SPLIT_AMT)

    Dim lineNum As Long
    Dim sr As Long

    ' Idempotency: if an "Extra Principal Payment" line already exists,
    ' re-select its amount cell (when asked) and exit.  Prevents
    ' compounding when the user toggles ModePost <-> ModeEditNext.
    For lineNum = 1 To MAX_SPLIT_LINES
        sr = SplitRangeRow(lineNum)
        If Trim(Nz(rngDesc.Cells(sr, 1).Value, "")) = "Extra Principal Payment" Then
            If selectAmount Then
                On Error Resume Next
                rngAmt.Cells(sr, 1).Select
                On Error GoTo 0
            End If
            Exit Sub
        End If
    Next lineNum

    ' No existing extra-principal line - find next empty split line
    ' (after P&I and escrow lines).
    For lineNum = 1 To MAX_SPLIT_LINES
        sr = SplitRangeRow(lineNum)
        If Trim(Nz(rngCat.Cells(sr, 1).Value, "")) = "" Then
            Exit For
        End If
    Next lineNum

    If lineNum > MAX_SPLIT_LINES Then Exit Sub

    sr = SplitRangeRow(lineNum)

    ' Pre-populate description and category; the amount stays blank for the
    ' user (a blank amount never posts - the poster skips zero-amount lines).
    rngDesc.Cells(sr, 1).Value = "Extra Principal Payment"
    rngCat.Cells(sr, 1).Value = modFinance.GetCategoryName(CAT_LOAN_PRINCIPAL)
    rngAmt.Cells(sr, 1).Value = ""

    If selectAmount Then
        On Error Resume Next
        rngAmt.Cells(sr, 1).Select
        On Error GoTo 0
    End If
End Sub

' ------------------------------------------------------------
' ApplyLoanOverrideAmount - called on reopen of a loan payment that has a
' pending one-time amount override.  PopulateLoanDefaults has just reset
' TS_Amount to the live base P&I(+escrow) total and populated those split
' lines.  If the override exceeds the base, the difference is extra principal:
' restore the extra-principal line + the override amount so the editor
' balances (TS_SplitDiff = 0) and shows exactly what will post.  Loans keep
' their extra-principal override in NextOnceAmount (NOT tbl_NextOnceSplits);
' this rebuilds the editor view from that single stored amount.
' ------------------------------------------------------------
Private Sub ApplyLoanOverrideAmount(ws As Worksheet, ByVal overrideAmount As Double)
    Dim entryEvents As Boolean
    entryEvents = Application.EnableEvents
    Dim baseTotal As Double
    baseTotal = CDbl(Nz(ws.Range(NR_AMOUNT).Value, 0))

    Dim extra As Double
    extra = overrideAmount - baseTotal
    If extra <= 0.005 Then Exit Sub   ' no extra principal to restore

    Dim rngDesc As Range, rngCat As Range, rngAmt As Range
    Set rngDesc = ws.Range(NR_SPLIT_DESC)
    Set rngCat = ws.Range(NR_SPLIT_CAT)
    Set rngAmt = ws.Range(NR_SPLIT_AMT)

    ' Find the next empty split line after the P&I / escrow lines
    Dim lineNum As Long, sr As Long
    For lineNum = 1 To MAX_SPLIT_LINES
        sr = SplitRangeRow(lineNum)
        If Trim(Nz(rngCat.Cells(sr, 1).Value, "")) = "" Then Exit For
    Next lineNum
    If lineNum > MAX_SPLIT_LINES Then Exit Sub   ' no room; leave the base total

    sr = SplitRangeRow(lineNum)

    modFinance.UnprotectSheet ws
    Application.EnableEvents = False
    rngDesc.Cells(sr, 1).Value = "Extra Principal Payment"
    rngCat.Cells(sr, 1).Value = modFinance.GetCategoryName(CAT_LOAN_PRINCIPAL)
    rngAmt.Cells(sr, 1).Value = extra
    ws.Range(NR_AMOUNT).Value = overrideAmount
    Application.EnableEvents = entryEvents
    modFinance.ReprotectSheet ws
End Sub

' ============================================================
' ACTION BUTTONS: New, Edit Next, Edit Series, Skip, Delete
' ============================================================

Public Sub NewSchedulerEntry()
    Dim ws As Worksheet
    Dim errNum As Long, errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean

    On Error GoTo NewFail
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents
    Set ws = GetWS()

    ResetSchedulerForm
    mEditMode = "NewSchedule"

    ' Hide all grid rows, so the new-entry editor shows alone
    HideSchedulerGridBelow ws.Range("TS_GridHeader").row

    ' Apply mode-aware editor rendering (banner + field locks + button visibility)
    ReRenderEditor

    modFinance.UnprotectSheet ws
    ws.Range(NR_SOURCE_TYPE).Select
    modFinance.ReprotectSheet ws
    Exit Sub

NewFail:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "NewSchedulerEntry", errNum, errDesc, entryDepth, entryEvents, ws
    MsgBox "The form couldn't be set up for a new scheduled transaction because of an unexpected error (" & _
           modFinance.ErrorDetail(errNum, errDesc) & "). " & _
           "Please try again.", vbCritical, "Create New"
End Sub

Public Sub PrepopulateCCPayment(ByVal ccAccountName As String, _
                                 ByVal payFromAccountName As String, _
                                 Optional ByVal ccNextDueDate As Variant)
    ' Called by modAccountMgmt after navigating to Schedule & Pay Bills.
    ' Sets up the form for a new CC payment schedule.
    '
    ' ccNextDueDate is optional; when present and a valid date, it is
    ' written to TS_NextDueDate so a brand-new CC account can seed the
    ' scheduler without requiring re-entry.

    Dim ws As Worksheet
    Dim entryEvents As Boolean
    entryEvents = Application.EnableEvents
    Set ws = GetWS()

    ' Start fresh
    ResetSchedulerForm
    mEditMode = "NewSchedule"

    modFinance.UnprotectSheet ws
    Application.EnableEvents = False

    ' Pre-populate fields
    ws.Range(NR_SOURCE_TYPE).Value = "Credit Card Payment"
    ws.Range(NR_FREQUENCY).Value = "Monthly"
    ws.Range(NR_MEMO).Value = "(Credit Card Payment)"
    ShowSchedulerMode ws, "New CC payment schedule"

    ' The card and its option (the amount is worked out below)
    ws.Range(NR_CC_ACCOUNT).Value = ccAccountName
    ws.Range(NR_CC_AMOUNT_OPTION).Value = "Minimum"

    ' Show the system-derived Payee and Category (locked below) so the user sees
    ' the CC-payment conventions and does not enter values in these fields.
    ws.Range(NR_PAYEE).Value = ccAccountName
    ws.Range(NR_CATEGORY).Value = modFinance.GetCategoryName(CAT_CC_PAYMENT)
    
    ' Set pay-from account if provided
    If payFromAccountName <> "" Then
        ws.Range(NR_ACCOUNT).Value = payFromAccountName
    End If

    ' Forward NextDueDate from Account Manager when supplied
    If Not IsMissing(ccNextDueDate) Then
        If IsDate(ccNextDueDate) Then
            ws.Range(NR_NEXT_DUE).Value = CDate(ccNextDueDate)
        End If
    End If

    ' Show CC section, hide others
    ws.Range(NR_DEST_SECTION).EntireRow.Hidden = True
    ws.Range(NR_CC_SECTION).EntireRow.Hidden = False
    ws.Range(NR_LOAN_SECTION).EntireRow.Hidden = True
    ws.Range(NR_HELOC_SECTION).EntireRow.Hidden = True

    Application.EnableEvents = entryEvents

    ' The payment's amount for the Minimum option
    ComputeCCPaymentAmount ws

    modFinance.ReprotectSheet ws

    ' Render the editor in NewSchedule mode (shows Save/Clear, banner, field locks)
    ReRenderEditor

    ' Position cursor on a useful field
    On Error Resume Next
    ws.Range(NR_CC_AMOUNT_OPTION).Select
    On Error GoTo 0
End Sub

' ============================================================
' SAVE: New or Edit Series
' ============================================================

Public Sub SaveSchedulerForm()
    Dim ws As Worksheet
    Dim errNum As Long, errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean

    On Error GoTo SaveFail
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents
    Set ws = GetWS()

    If mEditMode = "" Then
        If MemoryLostShown(ws, "Save") Then Exit Sub
        MsgBox "No transaction is loaded. Double-click a grid row, or click '+Create New'.", _
               vbExclamation, "Save"
        Exit Sub
    End If

    ' Loan Payment guard - KIND LOCK (protected-quantity pattern, same
    ' as the register's reconciled-edit lock): the schedule's STORED
    ' SourceType governs the loan rules, never the editable field, so
    ' an edited field cannot smuggle a loan series into the generic
    ' save path or convert its type.
    Dim srcType As String
    srcType = Trim(Nz(ws.Range(NR_SOURCE_TYPE).Value, ""))
    Dim storedType As String
    storedType = GetStoredSourceType(Nz(ws.Range(NR_SELECTED_ID).Value, ""))

    If (storedType = "Loan Payment" Or srcType = "Loan Payment") And _
       (mEditMode = "EditSeries" Or mEditMode = "NewSchedule") Then
        MsgBox "Loan payment schedules are set up in the Loan Wizard. Open the loan in Account Manager, " & _
               "check its Loan Wizard checkbox ('Setup Loan Payments after Save' or 'Update Remaining Amortization and Payments'), then click Save.", vbExclamation, "Set Up Loan Payments"
        Exit Sub
    End If

    If storedType = "Loan Payment" And srcType <> "Loan Payment" Then
        MsgBox "This is a loan payment schedule; its transaction type cannot be changed here. Loan " & _
               "schedules are managed in the Loan Wizard, from the loan in Account Manager.", vbExclamation, "Save"
        Exit Sub
    End If

    ' A scheduled transaction changed on another sheet since it was loaded
    ' here is not saved over: the form is cleared and says so.
    If mEditMode <> "NewSchedule" Then
        If ClearFormIfScheduleChanged() Then Exit Sub
    End If

    ' A transfer or a card payment moves money between two accounts
    If mEditMode <> "SkipNext" And mEditMode <> "DeleteScheduled" Then
        If SameAccountBothSides(ws, srcType) Then
            If srcType = "Credit Card Payment" Then
                MsgBox "The Account and the Credit Card must be different.", vbExclamation, "Save"
            Else
                MsgBox "The Account and the Destination Account must be different.", vbExclamation, "Save"
            End If
            Exit Sub
        End If
    End If

    Select Case mEditMode
        Case "Post":            SaveDispatch_Post ws
        Case "EditNext":        SaveDispatch_EditNext ws
        Case "EditSeries":      SaveDispatch_SeriesOrNew ws, False
        Case "SkipNext":        SaveDispatch_SkipNext ws
        Case "DeleteScheduled": SaveDispatch_Delete ws
        Case "NewSchedule":     SaveDispatch_SeriesOrNew ws, True
        Case Else
            MsgBox "Something went wrong with this action. Please try again.", vbExclamation, "Save"
    End Select

    ' A save that was refused after the form wrote to the loaded schedule
    ' (a one-time change it took back) leaves the form loaded: what is
    ' stored now is what later checks compare with.
    Dim keptID As String
    keptID = Trim$(modFinance.CellKey(ws.Range(NR_SELECTED_ID).Value))
    If keptID <> "" Then RecordLoadedScheduleCode ws, keptID
    Exit Sub

SaveFail:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "SaveSchedulerForm", errNum, errDesc, entryDepth, entryEvents, ws
    MsgBox "Saving didn't complete because of an unexpected error (" & _
           modFinance.ErrorDetail(errNum, errDesc) & "). Check the grid for what was saved, " & _
           "then try again.", vbCritical, "Save"
End Sub

Private Function SameAccountBothSides(ws As Worksheet, ByVal srcType As String) As Boolean
    ' True when the form's Account is also the account the money goes to:
    ' a transfer's Destination Account, or the Credit Card a card payment
    ' pays. The names are compared as the lists show them.
    Dim fromName As String, toName As String
    SameAccountBothSides = False
    Select Case srcType
        Case "Transfer"
            toName = Trim$(CStr(Nz(ws.Range(NR_DEST_ACCOUNT).Value, "")))
        Case "Credit Card Payment"
            toName = Trim$(CStr(Nz(ws.Range(NR_CC_ACCOUNT).Value, "")))
        Case Else
            Exit Function
    End Select
    fromName = Trim$(CStr(Nz(ws.Range(NR_ACCOUNT).Value, "")))
    If fromName = "" Or toName = "" Then Exit Function
    If StrComp(fromName, toName, vbTextCompare) = 0 Then
        Debug.Print "SameAccountBothSides: " & srcType & " from and to " & fromName & "; refused."
        SameAccountBothSides = True
    End If
End Function

' ------------------------------------------------------------
' MemoryLostShown - after a reset of the macros (End clicked on Excel's own
' run-time error message, or the code edited) the form can still show a
' loaded scheduled transaction, or a new one being entered (the sheet keeps
' the mode in TS_EditMode), while the macros no longer know the mode it was
' loaded in. Save and the five mode buttons then change nothing: the user
' is told so, under msgTitle, and True is returned. False when the macros
' know the mode or nothing is loaded.
' ------------------------------------------------------------
Private Function MemoryLostShown(ws As Worksheet, ByVal msgTitle As String) As Boolean
    Dim shownMode As String

    MemoryLostShown = False
    If mEditMode <> "" Then Exit Function
    shownMode = modFinance.CellKey(ws.Range(NR_EDIT_MODE).Value)
    If shownMode = "" Then Exit Function

    Debug.Print "MemoryLostShown: the form shows mode " & shownMode & _
                ", but the loaded mode is not known; nothing is changed."
    MsgBox "Macros were reset (for example, End was clicked on a Microsoft Visual Basic error message), " & _
           "which cleared their memory of the fields populated in this form. Nothing was changed. " & _
           "Double-click the scheduled transaction in the grid to load it again for editing, " & _
           "or click Create New.", vbExclamation, msgTitle
    MemoryLostShown = True
End Function

Private Function GetStoredSourceType(ByVal scheduleID As String) As String
    ' Returns the schedule row's SourceType TRANSLATED to the form's
    ' transaction-type vocabulary, or an empty string when nothing is
    ' stored (new schedules, blank id).  Storage speaks source
    ' domains, forms speak transaction types: the
    ' Loan Wizard stores "Amortization Schedule" for loan payment
    ' series and "HELOC" for HELOC series; the form displays
    ' "Loan Payment" and "HELOC Payment".  The translation happens
    ' HERE, at the boundary, so guard comparisons against form
    ' literals are valid.  All other stored values pass through
    ' unchanged (the loan kind lock only compares the loan literal).
    GetStoredSourceType = ""
    If scheduleID = "" Then Exit Function

    Dim tbl As ListObject
    Set tbl = modFinance.GetTable(modFinance.TBL_SCHEDULED)
    If tbl Is Nothing Then Exit Function
    If tbl.ListRows.count = 0 Then Exit Function

    Dim colID As Long, colType As Long
    colID = tbl.ListColumns("ScheduleID").Index
    colType = tbl.ListColumns("SourceType").Index

    Dim stored As String
    Dim i As Long
    For i = 1 To tbl.ListRows.count
        If Nz(tbl.ListRows(i).Range.Cells(1, colID).Value, "") = scheduleID Then
            stored = Trim(CStr(Nz(tbl.ListRows(i).Range.Cells(1, colType).Value, "")))
            Select Case stored
                Case "Amortization Schedule": GetStoredSourceType = "Loan Payment"
                Case "HELOC":                 GetStoredSourceType = "HELOC Payment"
                Case Else:                    GetStoredSourceType = stored
            End Select
            Exit Function
        End If
    Next i
End Function

' ============================================================
' SAVE / DELETE SPLIT TEMPLATE
' ============================================================

Private Sub SaveSplitTemplate(ByVal scheduleID As String, _
                              Optional ByVal preReadItems As Collection = Nothing)
    ' preReadItems: optional Collection supplied by caller's pre-BeginBatch
    ' validation - lets us skip a redundant editor scan inside BeginBatch.
    ' When omitted, falls back to reading the editor fresh.

    Dim tbl As ListObject
    On Error Resume Next
    Set tbl = ThisWorkbook.Worksheets(modFinance.SH_SPLIT_TEMPLATES) _
              .ListObjects(modFinance.TBL_SPLIT_TEMPLATES)
    On Error GoTo 0
    If tbl Is Nothing Then Exit Sub

    ' Delete existing template lines for this schedule
    DeleteSplitTemplate scheduleID

    ' Use caller's pre-read items if supplied; otherwise read fresh
    Dim ws As Worksheet
    Set ws = GetWS()
    Dim splitItems As Collection
    If preReadItems Is Nothing Then
        Set splitItems = ReadSplitEditorLines(ws)
    Else
        Set splitItems = preReadItems
    End If

    If splitItems.count = 0 Then Exit Sub

    Dim sourceType As String
    sourceType = Nz(ws.Range(NR_SOURCE_TYPE).Value, "")

    ' A loan payment, and a HELOC payment in its repayment period, take
    ' their principal and interest from the next amortization row at each
    ' payment: those two lines are saved to be worked out then, not as the
    ' figures shown today. Extra principal is for one payment only, so an
    ' Extra Principal Payment line is never part of the series.
    Dim fromSchedule As Boolean, scheduleAcctID As String
    fromSchedule = False
    scheduleAcctID = ""
    If sourceType = "Loan Payment" Then
        fromSchedule = True
        scheduleAcctID = mLoanAccountID
    ElseIf IsRepaymentHELOCForm(ws) Then
        fromSchedule = True
        scheduleAcctID = GetAccountIDByName(Trim(Nz(ws.Range(NR_HELOC_ACCOUNT).Value, "")))
    End If

    Dim i As Long, keepLine As Boolean, hasInterest As Boolean
    For i = 1 To splitItems.count
        Dim item As Object
        Set item = splitItems(i)

        keepLine = True
        If fromSchedule Then
            If Trim(CStr(Nz(item("Description"), ""))) = "Extra Principal Payment" Then
                keepLine = False
                Debug.Print "SaveSplitTemplate: the Extra Principal Payment line of " & scheduleID & _
                            " is for one payment; it is not saved with the series."
            End If
        End If

        If keepLine Then
            Dim templateLineID As String
            templateLineID = modFinance.GetNextTemplateLineID()

            Dim newRow As ListRow
            Set newRow = tbl.ListRows.Add
            With newRow.Range
                .Cells(1, tbl.ListColumns("TemplateLineID").Index).Value = templateLineID
                .Cells(1, tbl.ListColumns("ScheduleID").Index).Value = scheduleID
                .Cells(1, tbl.ListColumns("CategoryID").Index).Value = item("CategoryID")
                .Cells(1, tbl.ListColumns("Description").Index).Value = item("Description")
                .Cells(1, tbl.ListColumns("SortOrder").Index).Value = i
                .Cells(1, tbl.ListColumns("IsActive").Index).Value = True

                ' Editor only produces Fixed lines now.  Loan payments override
                ' AmountType to "Calculated" on Principal/Interest rows below.
                .Cells(1, tbl.ListColumns("AmountType").Index).Value = "Fixed"
                .Cells(1, tbl.ListColumns("FixedAmount").Index).Value = modFinance.AsMoney(item("Amount"))

                ' Principal, interest and escrow lines of a payment worked out
                ' from its amortization rows
                If fromSchedule Then
                    Dim lineCatID As String
                    lineCatID = CStr(item("CategoryID"))
                    If lineCatID = CAT_LOAN_PRINCIPAL Then
                        .Cells(1, tbl.ListColumns("LineType").Index).Value = "Principal"
                        .Cells(1, tbl.ListColumns("TargetAccountID").Index).Value = scheduleAcctID
                        .Cells(1, tbl.ListColumns("AmountType").Index).Value = "Calculated"
                        .Cells(1, tbl.ListColumns("SourceField").Index).Value = "Amortization"
                    ElseIf modFinance.IsLoanInterestCategoryID(lineCatID) Then
                        hasInterest = True
                        .Cells(1, tbl.ListColumns("LineType").Index).Value = "Interest"
                        .Cells(1, tbl.ListColumns("AmountType").Index).Value = "Calculated"
                        .Cells(1, tbl.ListColumns("SourceField").Index).Value = "Amortization"
                    Else
                        ' Escrow or other
                        .Cells(1, tbl.ListColumns("LineType").Index).Value = "Escrow"
                        .Cells(1, tbl.ListColumns("SourceField").Index).Value = "Escrow"
                    End If
                End If
            End With
        End If
    Next i

    ' A HELOC in its repayment period always keeps an interest line, as the
    ' switch to that period writes it: a line the form showed at 0.00 (a
    ' HELOC at 0%) is not among the lines read, so it is added here and is
    ' worked out from the amortization row at each payment like the others.
    If fromSchedule And Not hasInterest Then
        If IsRepaymentHELOCForm(ws) Then
            Dim intRow As ListRow
            Set intRow = tbl.ListRows.Add
            With intRow.Range
                .Cells(1, tbl.ListColumns("TemplateLineID").Index).Value = modFinance.GetNextTemplateLineID()
                .Cells(1, tbl.ListColumns("ScheduleID").Index).Value = scheduleID
                .Cells(1, tbl.ListColumns("CategoryID").Index).Value = modFinance.CAT_INTEREST_HELOC
                .Cells(1, tbl.ListColumns("Description").Index).Value = "Loan Interest"
                .Cells(1, tbl.ListColumns("SortOrder").Index).Value = splitItems.count + 1
                .Cells(1, tbl.ListColumns("IsActive").Index).Value = True
                .Cells(1, tbl.ListColumns("AmountType").Index).Value = "Calculated"
                .Cells(1, tbl.ListColumns("LineType").Index).Value = "Interest"
                .Cells(1, tbl.ListColumns("SourceField").Index).Value = "Amortization"
            End With
            Debug.Print "SaveSplitTemplate: " & scheduleID & " showed no interest line (0.00 today); " & _
                        "an interest line is saved to be worked out at each payment."
        End If
    End If
End Sub

Private Sub DeleteSplitTemplate(ByVal scheduleID As String)
    Dim tbl As ListObject
    On Error Resume Next
    Set tbl = ThisWorkbook.Worksheets(modFinance.SH_SPLIT_TEMPLATES) _
              .ListObjects(modFinance.TBL_SPLIT_TEMPLATES)
    On Error GoTo 0
    If tbl Is Nothing Then Exit Sub

    Dim cSched As Long, i As Long
    cSched = tbl.ListColumns("ScheduleID").Index
    For i = tbl.ListRows.count To 1 Step -1
        If Nz(tbl.ListRows(i).Range.Cells(1, cSched).Value, "") = scheduleID Then
            tbl.ListRows(i).Delete
        End If
    Next i
End Sub

' ============================================================
' CORE POSTING ROUTER
' ============================================================

Public Function PostSingleScheduled(ByVal scheduleID As String, _
                                      ByVal mode As String, _
                                      Optional ByVal overridePostDate As Variant) As String
    ' Returns:
    '   "SUCCESS"     posted, and the schedule moved on
    '   "ZERO_AMOUNT" nothing to post; the schedule is not moved on
    '   "NO_ROW"      a loan, or a HELOC in its repayment period, has no
    '                 payment left on its schedule while it still owes
    '                 something; nothing posted (LoanNoRowText says what to do)
    '   "ENDED"       the same with nothing owed: the scheduled payment was
    '                 ended (TakePayoffNote has the note)
    '   "ERROR"       not posted; nothing was written to the register
    '   "PARTIAL"     an unexpected error stopped the post after entries
    '                 were written to the register; the schedule may not
    '                 have moved on
    '   "CLOSED"      one of its accounts is closed or no longer exists;
    '                 nothing posted (ScheduleAccountProblem says which)

    Dim tbl As ListObject, tblTrans As ListObject
    Dim i As Long
    Dim errNum As Long, errDesc As String
    Dim rowsAtEntry As Long

    PostSingleScheduled = "ERROR"
    mPayoffNote = ""
    PostErrorDetail "set", ""

    On Error Resume Next
    Set tbl = ThisWorkbook.Worksheets(modFinance.SH_SCHEDULED) _
              .ListObjects(modFinance.TBL_SCHEDULED)
    Set tblTrans = ThisWorkbook.Worksheets(modFinance.SH_TRANSACTIONS) _
                   .ListObjects(modFinance.TBL_TRANSACTIONS)
    On Error GoTo 0
    If tbl Is Nothing Or tblTrans Is Nothing Then Exit Function
    ' Rows in the register before anything posts: an error after this
    ' point is told apart by whether any were added.
    rowsAtEntry = tblTrans.ListRows.count

    ' Find scheduled row
    Dim cSID As Long
    cSID = tbl.ListColumns("ScheduleID").Index
    Dim schedRow As Range
    Dim found As Boolean: found = False

    For i = 1 To tbl.ListRows.count
        If Nz(tbl.ListRows(i).Range.Cells(1, cSID).Value, "") = scheduleID Then
            Set schedRow = tbl.ListRows(i).Range
            found = True
            Exit For
        End If
    Next i

    If Not found Then Exit Function

    ' Read scheduled data
    Dim srcType As String, acctID As String, destAcctID As String
    Dim payee As String, catID As String, memo As String
    Dim freq As String, debtType As String, linkedDebtID As String
    Dim amount As Double, postDate As Date, nextDue As Date

    srcType = Nz(schedRow.Cells(1, tbl.ListColumns("SourceType").Index).Value, "")
    acctID = Nz(schedRow.Cells(1, tbl.ListColumns("AccountID").Index).Value, "")
    destAcctID = Nz(schedRow.Cells(1, tbl.ListColumns("DestinationAccountID").Index).Value, "")
    payee = Nz(schedRow.Cells(1, tbl.ListColumns("PayeeName").Index).Value, "")
    catID = Nz(schedRow.Cells(1, tbl.ListColumns("CategoryID").Index).Value, "")
    memo = Nz(schedRow.Cells(1, tbl.ListColumns("Memo").Index).Value, "")
    freq = Nz(schedRow.Cells(1, tbl.ListColumns("Frequency").Index).Value, "")
    debtType = Nz(schedRow.Cells(1, tbl.ListColumns("DebtPaymentType").Index).Value, "")
    linkedDebtID = Nz(schedRow.Cells(1, tbl.ListColumns("LinkedDebtAccountID").Index).Value, "")
    nextDue = CDate(schedRow.Cells(1, tbl.ListColumns("NextDueDate").Index).Value)
    Dim seriesNextDue As Date
    seriesNextDue = nextDue  ' Preserved - NextDueDate advance always uses this
    ' The effective amount whenever the column holds a number - zero included
    ' (a card with nothing owed) - else the series amount.
    amount = EffectiveOrSeriesAmount(schedRow.Cells(1, tbl.ListColumns("EffectiveAmount").Index).Value, _
                                     schedRow.Cells(1, tbl.ListColumns("Amount").Index).Value)
    ' Post date: caller-supplied (today) takes priority, else NextDueDate
    If Not IsMissing(overridePostDate) And IsDate(overridePostDate) Then
        postDate = CDate(overridePostDate)
    Else
        postDate = nextDue
    End If
    ' Apply one-time override if saved - overrides amount/payee/memo/account/category
    ' NextDueDate advance always uses seriesNextDue regardless of override
    Dim hasOverride As Boolean
    hasOverride = modFinance.IsYesOrTrue(schedRow.Cells(1, tbl.ListColumns("NextOnceActive").Index).Value)
    If hasOverride Then
        ' A one-time amount counts whenever one was saved, zero included.
        Dim ovAmt As Variant
        ovAmt = schedRow.Cells(1, tbl.ListColumns("NextOnceAmount").Index).Value
        If OverrideAmountGiven(ovAmt) Then amount = CDbl(ovAmt)
        Dim ovPay As String
        ovPay = Nz(schedRow.Cells(1, tbl.ListColumns("NextOncePayee").Index).Value, "")
        If ovPay <> "" Then payee = ovPay
        Dim ovMem As String
        ovMem = Nz(schedRow.Cells(1, tbl.ListColumns("NextOnceMemo").Index).Value, "")
        If ovMem <> "" Then memo = ovMem
        ' Account / Category override reads
        Dim ovAcct As String
        ovAcct = Nz(schedRow.Cells(1, tbl.ListColumns("NextOnceAccount").Index).Value, "")
        If ovAcct <> "" Then acctID = ovAcct
        Dim ovCat As String
        ovCat = Nz(schedRow.Cells(1, tbl.ListColumns("NextOnceCategory").Index).Value, "")
        If ovCat <> "" Then catID = ovCat
    End If
    ' A closed account, or one that no longer exists, takes no post: the
    ' schedule stays due until its account is changed or it is deleted.
    Dim acctProblem As String
    acctProblem = AccountProblemText(acctID, destAcctID, linkedDebtID)
    If acctProblem <> "" Then
        Debug.Print "PostSingleScheduled: " & scheduleID & " not posted - " & acctProblem & "."
        PostSingleScheduled = "CLOSED"
        Exit Function
    End If
    ' A card payment sized from the card's balance (its minimum, its statement
    ' or current balance, the debt plan's payment) is worked out again first:
    ' an entry posted earlier in the same run may have changed the balance
    ' while calculation is manual. A one-time amount is a typed figure and is
    ' kept, as is the amount the form posts.
    If debtType = "Credit Card" And mode <> "EDIT_NEXT" Then
        Dim onceAmountKept As Boolean
        onceAmountKept = False
        modFinance.CalculateCardPaymentFigures
        If hasOverride Then
            onceAmountKept = OverrideAmountGiven(schedRow.Cells(1, tbl.ListColumns("NextOnceAmount").Index).Value)
        End If
        If Not onceAmountKept Then
            amount = EffectiveOrSeriesAmount(schedRow.Cells(1, tbl.ListColumns("EffectiveAmount").Index).Value, _
                                             schedRow.Cells(1, tbl.ListColumns("Amount").Index).Value)
        End If
    End If
    ' A HELOC's amount is worked out now. In its draw period it is the payment
    ' its Payment Option makes today - the one-time choice saved with Edit
    ' Next Occurrence or Post, else the series' - interest first, never more
    ' than it owes with interest (DrawHELOCPayment); nothing owed -> 0, caught
    ' by the zero-amount guard below. In its repayment period it is the
    ' amortization row's payment, unless a one-time amount was saved (the
    ' loan poster pays any amount above the row as extra principal).
    Dim drawHELOC As Boolean
    Dim drawOption As String, drawCustom As Double
    Dim drawInterest As Double, drawPrincipal As Double
    drawHELOC = False
    If debtType = "HELOC" Then
        If GetHELOCPhase(linkedDebtID) = "Repayment" Then
            If Not hasOverride Then amount = GetHELOCRepaymentTotal(linkedDebtID)
        Else
            drawHELOC = True
            ' The balances are calculated first: a post earlier in the same run
            ' may have changed them while calculation is manual.
            modFinance.CalculateAccountBalances
            DrawHELOCRowChoice tbl, schedRow, False, drawOption, drawCustom
            amount = DrawHELOCPayment(linkedDebtID, freq, drawOption, drawCustom, _
                                      drawInterest, drawPrincipal)
        End If
    End If

    ' Zero-amount guard: nothing posts and the schedule is not advanced - the
    ' occurrence stays due until the user posts a typed amount or skips it.
    ' A loan payment, or a HELOC in its repayment period, is posted from its
    ' amortization row whatever the amount here (a zero one-time amount is
    ' ignored by the loan poster, as the grid and the form ignore it).
    Dim fromAmortization As Boolean
    fromAmortization = (debtType = "Amortization Schedule")
    If debtType = "HELOC" Then
        If GetHELOCPhase(linkedDebtID) = "Repayment" Then fromAmortization = True
    End If
    If Abs(amount) = 0 And Not fromAmortization Then
        PostSingleScheduled = "ZERO_AMOUNT"
        Exit Function
    End If

    ' Route based on type
    Dim transID As String
    transID = ""

    On Error GoTo PostError

    ' A loan with no payment left on its schedule cannot post from it.
    ' Nothing owed: its scheduled payment ends now, by the check the open
    ' makes; otherwise nothing posts and the caller says how to pay the rest.
    If fromAmortization Then
        If modAmortization.GetNextAmortizationPayment(linkedDebtID) Is Nothing Then
            mPayoffNote = EndPaidOffSchedule(linkedDebtID, (debtType = "HELOC"))
            If mPayoffNote <> "" Then
                PostSingleScheduled = "ENDED"
            ElseIf LoanStillOwes(linkedDebtID) Then
                Debug.Print "PostSingleScheduled: " & scheduleID & " - " & linkedDebtID & _
                            " has no unpaid amortization row and still owes; nothing posted."
                PostSingleScheduled = "NO_ROW"
            Else
                Debug.Print "PostSingleScheduled: " & scheduleID & " - " & linkedDebtID & _
                            " has no unpaid amortization row and owes nothing, but its scheduled " & _
                            "payment did not end; nothing posted."
                PostSingleScheduled = "ERROR"
            End If
            Exit Function
        End If
    End If

    ' When a NextOnce override is active for a CC payment, amount has already
    ' been resolved to NextOnceAmount. Pass "EDIT_NEXT" so PostCCPaymentFromSchedule
    ' uses it directly without re-reading UseDebtPlanAmount/GetDebtPlanPayment.
    Dim effectiveMode As String
    effectiveMode = mode
    If hasOverride And debtType = "Credit Card" Then effectiveMode = "EDIT_NEXT"

    ' Determine the split route + source for this post.
    '   Manual post (mode "EDIT_NEXT"): the EDITOR is authoritative - mSplitMode
    '     decides split vs. simple.  Toggling split off on a split series posts
    '     a single simple occurrence (series template untouched).
    '   Deferred / AutoPost: a pending one-time override wins, else the series
    '     template decides.
    Dim useSplitRoute As Boolean
    Dim splitPostMode As String
    ' (A HELOC in its draw period has no split lines: it posts the payment
    ' worked out above, below.)
    If mode = "EDIT_NEXT" Then
        If mSplitMode Then
            useSplitRoute = True
            splitPostMode = "EDIT_NEXT"        ' editor is authoritative
        Else
            useSplitRoute = False
            splitPostMode = "EDIT_NEXT"        ' consulted only when useSplitRoute
        End If
    ElseIf HasNextOnceSplits(scheduleID) Then
        useSplitRoute = True
        splitPostMode = "OVERRIDE_SPLITS"
    ElseIf HasSplitTemplate(scheduleID) Then
        useSplitRoute = True
        splitPostMode = mode
    Else
        useSplitRoute = False
        splitPostMode = mode
    End If

    Select Case debtType
        Case "Credit Card"
            transID = PostCCPaymentFromSchedule(tblTrans, postDate, acctID, _
                          linkedDebtID, amount, memo, scheduleID, effectiveMode)

        Case "Amortization Schedule"
            Dim loanMode As String
            loanMode = mode
            If hasOverride Then loanMode = "OVERRIDE"
            transID = PostLoanPaymentFromSchedule(tblTrans, postDate, acctID, _
                        linkedDebtID, payee, memo, scheduleID, loanMode, amount)

        Case Else
            If debtType = "HELOC" And GetHELOCPhase(linkedDebtID) = "Repayment" Then
                ' Repayment phase: post P&I from the amortization schedule and
                ' mark the row paid (reuses the loan poster). SourceType stays
                ' "HELOC"; the interest category resolves to CAT-000067.
                Dim helocLoanMode As String
                helocLoanMode = mode
                If hasOverride Then helocLoanMode = "OVERRIDE"
                transID = PostLoanPaymentFromSchedule(tblTrans, postDate, acctID, _
                              linkedDebtID, payee, memo, scheduleID, helocLoanMode, amount)
            ElseIf drawHELOC Then
                ' Draw period: the interest, and the principal as a payment to
                ' the HELOC when there is any (a HELOC that owes nothing paid
                ' 0.00 above and stays due).
                transID = PostDrawHELOCPayment(tblTrans, postDate, acctID, _
                              linkedDebtID, payee, memo, drawInterest, drawPrincipal)
            ElseIf srcType = "Transfer" Then
                ' A transfer moves its whole amount to the other account: it
                ' has no split lines, and any found for it are not used.
                If useSplitRoute Then
                    Debug.Print "PostSingleScheduled: " & scheduleID & _
                                " is a transfer; its split lines are not used."
                End If
                transID = modFinance.PostTransferFromSchedule(tblTrans, postDate, _
                              acctID, destAcctID, Abs(amount), memo, False)
            ElseIf useSplitRoute Then
                transID = PostSplitFromSchedule(tblTrans, postDate, acctID, _
                              payee, memo, scheduleID, splitPostMode)
            Else
                transID = PostSimpleFromSchedule(tblTrans, postDate, acctID, _
                              payee, amount, catID, memo)
            End If
    End Select

    If transID = "" Then
        If TransactionRowCount(tblTrans) > rowsAtEntry Then
            Debug.Print "PostSingleScheduled: " & scheduleID & _
                        " - the post wrote entries to the register and then stopped."
            PostSingleScheduled = "PARTIAL"
        Else
            PostSingleScheduled = "ERROR"
        End If
        Exit Function
    End If

    ' Update schedule: LastPostedDate + advance NextDueDate
    schedRow.Cells(1, tbl.ListColumns("LastPostedDate").Index).Value = postDate

    ' The payee and amount that posted (a one-time override is already
    ' applied to them above) are kept on the schedule, so the AutoPay
    ' reminder names what posted, not the series values the clearing of the
    ' override below leaves.
    schedRow.Cells(1, tbl.ListColumns("LastPostedPayee").Index).Value = payee
    ' The amount is what the post wrote (a split family's total, a loan's
    ' amortization row, a card payment sized at post time), not the series
    ' amount.
    schedRow.Cells(1, tbl.ListColumns("LastPostedAmount").Index).Value = _
        modFinance.AsMoney(PostedTransactionAmount(tblTrans, transID, Abs(amount)))

    ' Clear one-time override now that it has been consumed
    If hasOverride Then
        schedRow.Cells(1, tbl.ListColumns("NextOnceActive").Index).Value = False
        schedRow.Cells(1, tbl.ListColumns("NextOnceAmount").Index).Value = ""
        schedRow.Cells(1, tbl.ListColumns("NextOncePayee").Index).Value = ""
        schedRow.Cells(1, tbl.ListColumns("NextOnceMemo").Index).Value = ""
        schedRow.Cells(1, tbl.ListColumns("NextOnceDueDate").Index).Value = ""
        schedRow.Cells(1, tbl.ListColumns("NextOnceAccount").Index).Value = ""
        schedRow.Cells(1, tbl.ListColumns("NextOnceCategory").Index).Value = ""
        schedRow.Cells(1, tbl.ListColumns("NextOnceAmountType").Index).Value = ""
    End If
    ' clear any one-time split override (no-op if none)
    ClearNextOnceSplits scheduleID

    Dim advancedDue As Variant
    advancedDue = Empty
    Dim anchorN As Long

    If modFinance.FrequencyStepKind(freq) = "Once" Then
        schedRow.Cells(1, tbl.ListColumns("IsActive").Index).Value = False
    Else
        ' Always advance from original series NextDueDate - never from
        ' override. A month-stepped series keeps its anchor day.
        anchorN = modFinance.FillScheduleAnchor(schedRow, tbl)
        advancedDue = modFinance.CalculateNextDueDate(seriesNextDue, freq, anchorN)
        schedRow.Cells(1, tbl.ListColumns("NextDueDate").Index).Value = advancedDue
    End If

    ' Mirror the new date to the CC or Loan detail table so AM and formulas
    ' reading those tables stay current.
    ' debtType and linkedDebtID were already read at the top of this function.
    If linkedDebtID <> "" And debtType <> "" Then
        modFinance.SyncAccountNextDueDate linkedDebtID, debtType, advancedDue
    End If

    ' A loan payment that retired its loan, or a payment that left a HELOC in
    ' its repayment period owing nothing, ends the scheduled payment; the
    ' note is handed to whoever reports this post (TakePayoffNote).
    If linkedDebtID <> "" Then
        If debtType = "Amortization Schedule" Or (debtType = "HELOC" And fromAmortization) Then
            mPayoffNote = EndLoanOrHELOCIfPaidOff(linkedDebtID)
        End If
    End If

    PostSingleScheduled = "SUCCESS"
    Exit Function

PostError:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "PostSingleScheduled error: " & errNum & " - " & errDesc
    PostErrorDetail "set", modFinance.ErrorDetail(errNum, errDesc)
    If TransactionRowCount(tblTrans) > rowsAtEntry Then
        Debug.Print "PostSingleScheduled: " & scheduleID & _
                    " - entries were written to the register before the error."
        PostSingleScheduled = "PARTIAL"
    Else
        PostSingleScheduled = "ERROR"
    End If
End Function

' ------------------------------------------------------------
' PostErrorDetail - the error that stopped the last PostSingleScheduled,
' as modFinance.ErrorDetail gives it, for whoever reports that post's
' ERROR or PARTIAL result: "set" records it (PostSingleScheduled empties
' it as it starts), "take" returns it and empties it. "" when the post
' ended without an unexpected error (a refusal).
' ------------------------------------------------------------
Public Function PostErrorDetail(ByVal action As String, Optional ByVal detail As String = "") As String
    Static held As String
    PostErrorDetail = ""
    Select Case action
        Case "set"
            held = detail
        Case "take"
            PostErrorDetail = held
            held = ""
    End Select
End Function

' ------------------------------------------------------------
' AccountProblemText - why a post may not use these accounts: "<name> is
' closed" or "one of its accounts has been deleted"; "" when every account
' given exists and is open (a blank ID is not checked).
' ------------------------------------------------------------
Private Function AccountProblemText(ByVal acctID As String, ByVal destAcctID As String, _
                                    ByVal linkedDebtID As String) As String
    Dim ids As Variant
    Dim k As Long
    AccountProblemText = ""
    ids = Array(acctID, destAcctID, linkedDebtID)
    For k = LBound(ids) To UBound(ids)
        If Len(Trim(CStr(ids(k)))) > 0 Then
            Select Case modFinance.AccountOpenState(CStr(ids(k)))
                Case "CLOSED"
                    AccountProblemText = modFinance.GetAccountName(CStr(ids(k))) & " is closed"
                    Exit Function
                Case "MISSING"
                    AccountProblemText = "one of its accounts has been deleted"
                    Exit Function
            End Select
        End If
    Next k
End Function

' ------------------------------------------------------------
' ScheduleAccountProblem - AccountProblemText for a scheduled transaction's
' accounts as its next post would use them (a waiting one-time account in
' place of the series' own).
' ------------------------------------------------------------
Public Function ScheduleAccountProblem(ByVal scheduleID As String) As String
    Dim tbl As ListObject
    Dim r As Long
    Dim acctID As String, ovAcct As String
    ScheduleAccountProblem = ""
    Set tbl = modFinance.GetTable(modFinance.TBL_SCHEDULED)
    If tbl Is Nothing Then
        Debug.Print "ScheduleAccountProblem: the scheduled transactions table was not found."
        Exit Function
    End If
    r = modFinance.FindTableRow(tbl, "ScheduleID", scheduleID)
    If r = 0 Then
        Debug.Print "ScheduleAccountProblem: " & scheduleID & " not found."
        Exit Function
    End If
    With tbl.DataBodyRange
        acctID = modFinance.CellKey(.Cells(r, tbl.ListColumns("AccountID").Index).Value)
        If modFinance.IsYesOrTrue(.Cells(r, tbl.ListColumns("NextOnceActive").Index).Value) Then
            ovAcct = modFinance.CellKey(.Cells(r, tbl.ListColumns("NextOnceAccount").Index).Value)
            If ovAcct <> "" Then acctID = ovAcct
        End If
        ScheduleAccountProblem = AccountProblemText(acctID, _
            modFinance.CellKey(.Cells(r, tbl.ListColumns("DestinationAccountID").Index).Value), _
            modFinance.CellKey(.Cells(r, tbl.ListColumns("LinkedDebtAccountID").Index).Value))
    End With
End Function

' ------------------------------------------------------------
' EndLoanOrHELOCIfPaidOff - after a payment posts: a HELOC in its repayment
' period that owes nothing (a zero balance or a credit) has its scheduled
' payment ended by the open's HELOC check, and a loan by the paid-off loan
' check (no payment left on its schedule and nothing owed). Returns the
' note for the user, "" when nothing ended. Schedule & Pay Bills' posts
' and Import Bank Records' Post Row call it.
' ------------------------------------------------------------
Public Function EndLoanOrHELOCIfPaidOff(ByVal loanAcctID As String) As String
    EndLoanOrHELOCIfPaidOff = ""
    If Trim(loanAcctID) = "" Then Exit Function
    If GetHELOCPhase(loanAcctID) = "Repayment" Then
        EndLoanOrHELOCIfPaidOff = RepaidHELOCNote(loanAcctID)
    Else
        EndLoanOrHELOCIfPaidOff = modAmortization.EndLoanIfRetired(loanAcctID)
    End If
End Function

' ------------------------------------------------------------
' MoveLoanScheduleOnForPaidRow - a loan payment entered outside Schedule &
' Pay Bills (Import Bank Records' Post Row) has paid the loan's next row.
' The loan's active scheduled payment (a loan's, or a HELOC's in its
' repayment period) moves on one period, as a post from Schedule & Pay
' Bills moves it, when it is due before the row now next to pay: it still
' stands for the payment just made. A schedule already at or past that row
' (e.g. moved on by Skip) is left as it is, and so is one whose loan has no
' row left to pay (the paid-off check follows). A waiting one-time change
' belonged to the occurrence just paid and is cleared with it.
' ------------------------------------------------------------
Public Sub MoveLoanScheduleOnForPaidRow(ByVal loanAcctID As String)
    Dim tbl As ListObject
    Dim cLinked As Long, cDebtType As Long, cActive As Long
    Dim cNextDue As Long, cFreq As Long, cSID As Long
    Dim r As Long
    Dim debtType As String, schedID As String, freq As String
    Dim nextDue As Variant, movedTo As Date
    Dim anchorN As Long
    Dim unpaidRow As Object, rowDate As Date
    Dim errNum As Long, errDesc As String

    On Error GoTo MoveFail
    If Len(Trim(loanAcctID)) = 0 Then Exit Sub
    Set unpaidRow = modAmortization.GetNextAmortizationPayment(loanAcctID)
    If unpaidRow Is Nothing Then
        Debug.Print "MoveLoanScheduleOnForPaidRow: " & loanAcctID & " has no row left to pay; " & _
                    "its scheduled payment is left to the paid-off check."
        Exit Sub
    End If
    rowDate = CDate(unpaidRow("ScheduledDate"))
    Set tbl = modFinance.GetTable(modFinance.TBL_SCHEDULED)
    If tbl Is Nothing Then
        Debug.Print "MoveLoanScheduleOnForPaidRow: the scheduled transactions table was not found."
        Exit Sub
    End If
    cLinked = tbl.ListColumns("LinkedDebtAccountID").Index
    cDebtType = tbl.ListColumns("DebtPaymentType").Index
    cActive = tbl.ListColumns("IsActive").Index
    cNextDue = tbl.ListColumns("NextDueDate").Index
    cFreq = tbl.ListColumns("Frequency").Index
    cSID = tbl.ListColumns("ScheduleID").Index

    For r = 1 To tbl.ListRows.count
        With tbl.ListRows(r).Range
            If modFinance.CellKey(.Cells(1, cLinked).Value) = loanAcctID And _
               modFinance.IsYesOrTrue(.Cells(1, cActive).Value) Then
                debtType = modFinance.CellKey(.Cells(1, cDebtType).Value)
                If debtType = "Amortization Schedule" Or debtType = "HELOC" Then
                    schedID = modFinance.CellKey(.Cells(1, cSID).Value)
                    nextDue = .Cells(1, cNextDue).Value
                    If Not IsDate(nextDue) Then
                        Debug.Print "MoveLoanScheduleOnForPaidRow: " & schedID & " has no due date; left as it is."
                        Exit Sub
                    End If
                    If DateValue(CDate(nextDue)) >= DateValue(rowDate) Then
                        Debug.Print "MoveLoanScheduleOnForPaidRow: " & schedID & " is already due on or after " & _
                                    "the next row (" & modFinance.FormatDateShort(rowDate) & "); left as it is."
                        Exit Sub
                    End If
                    freq = modFinance.CellKey(.Cells(1, cFreq).Value)
                    If freq = "" Then freq = "Monthly"
                    anchorN = modFinance.FillScheduleAnchor(tbl.ListRows(r).Range, tbl)
                    movedTo = modFinance.CalculateNextDueDate(CDate(nextDue), freq, anchorN)
                    .Cells(1, cNextDue).Value = movedTo
                    modFinance.SyncAccountNextDueDate loanAcctID, debtType, movedTo
                    ClearNextOnceOverride schedID
                    ClearNextOnceSplits schedID
                    Debug.Print "MoveLoanScheduleOnForPaidRow: " & schedID & " moved on to " & _
                                modFinance.FormatDateShort(movedTo) & "."
                    Exit Sub
                End If
            End If
        End With
    Next r
    Debug.Print "MoveLoanScheduleOnForPaidRow: " & loanAcctID & " has no active scheduled payment; nothing moved."
    Exit Sub

MoveFail:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "MoveLoanScheduleOnForPaidRow error: " & errNum & " - " & errDesc & _
                "; the loan's scheduled payment was not moved on."
End Sub

' ------------------------------------------------------------
' TransactionRowCount - the register's row count, or -1 when it cannot be
' read (an error handler asks it, so a failure here never reaches one).
' ------------------------------------------------------------
Private Function TransactionRowCount(tblTrans As ListObject) As Long
    TransactionRowCount = -1
    On Error Resume Next
    TransactionRowCount = tblTrans.ListRows.count
    If Err.Number <> 0 Then
        Debug.Print "TransactionRowCount: the register's rows could not be counted: " & _
                    Err.Number & " - " & Err.description
        TransactionRowCount = -1
    End If
    On Error GoTo 0
End Function

' ------------------------------------------------------------
' EndPaidOffSchedule - a loan, or a HELOC in its repayment period, with no
' payment left on its schedule: when nothing is owed its scheduled payment
' ends now, by the same check the open makes (the paid-off loan check, or
' the HELOC check). Returns the paid-off note, or "" when it did not end.
' The balances are calculated first: a post earlier in the same run may
' have changed them while calculation is manual.
' ------------------------------------------------------------
Private Function EndPaidOffSchedule(ByVal loanAcctID As String, ByVal isHeloc As Boolean) As String
    EndPaidOffSchedule = ""
    If Trim(loanAcctID) = "" Then Exit Function
    If isHeloc Then
        EndPaidOffSchedule = RepaidHELOCNote(loanAcctID)
    Else
        EndPaidOffSchedule = modAmortization.EndLoanIfRetired(loanAcctID)
    End If
End Function

' ------------------------------------------------------------
' RepaidHELOCNote - a HELOC in its repayment period that owes nothing (a
' zero balance or a credit) has its scheduled payment turned off now, by
' the open's HELOC check. Returns the note for the user, in the paid-off
' loan check's own words, or "" when nothing ended. The balances are
' calculated first: a post earlier in the same run may have changed them
' while calculation is manual. It has no error handler of its own: an
' error here reaches the poster's, which reports the payment as entered
' but not completed.
' ------------------------------------------------------------
Private Function RepaidHELOCNote(ByVal helocAcctID As String) As String
    RepaidHELOCNote = ""
    modFinance.CalculateAccountBalances
    If modLoanWizard.EndRepaidHELOCSchedule(helocAcctID) Then
        RepaidHELOCNote = "Loan paid off.  Its scheduled payment has ended."
    End If
End Function

' ------------------------------------------------------------
' LoanNoRowText - what to do about a loan, or a HELOC in its repayment
' period, whose schedule has no payment left while it still owes something
' (e.g. a fee added to the loan): the rest is paid as a transfer, and the
' open's paid-off check then ends its scheduled payment.
' ------------------------------------------------------------
Public Function LoanNoRowText(ByVal loanAcctID As String) As String
    Dim loanName As String
    Dim owed As Double
    loanName = modFinance.GetAccountName(loanAcctID)
    If loanName = "" Then loanName = loanAcctID
    modFinance.CalculateAccountBalances
    owed = modFinance.AsMoney(modFinance.GetAccountBalance(loanAcctID))
    LoanNoRowText = loanName & " has no payments left on its schedule but still shows a balance of " & _
        modFinance.FormatMoney(owed) & ". Record the rest as a transfer to " & loanName & _
        " in the Account Register; its scheduled payment then ends the next time the workbook opens."
End Function

' ------------------------------------------------------------
' LoanStillOwes - True when the loan (or HELOC) owes something today, to
' the cent; the balance is calculated first (posting runs with calculation
' on manual).
' ------------------------------------------------------------
Private Function LoanStillOwes(ByVal loanAcctID As String) As Boolean
    modFinance.CalculateAccountBalances
    LoanStillOwes = (modFinance.AsMoney(modFinance.GetAccountBalance(loanAcctID)) > 0)
End Function

' ------------------------------------------------------------
' PostedTransactionAmount - the amount a post actually wrote: a split
' family's total (on its parent), otherwise the transaction's own amount.
' The search runs from the bottom, where a post has just added its rows.
' Returns fallbackAmount when the transaction is not found.
' ------------------------------------------------------------
Private Function PostedTransactionAmount(tblTrans As ListObject, _
                                         ByVal transID As String, _
                                         ByVal fallbackAmount As Double) As Double
    PostedTransactionAmount = fallbackAmount
    If tblTrans Is Nothing Or transID = "" Then Exit Function

    Dim cID As Long, cAmt As Long, cIsSplit As Long, cSplitTotal As Long, k As Long
    cID = tblTrans.ListColumns("TransID").Index
    cAmt = tblTrans.ListColumns("Amount").Index
    cIsSplit = tblTrans.ListColumns("IsSplitParent").Index
    cSplitTotal = tblTrans.ListColumns("SplitTotal").Index

    For k = tblTrans.ListRows.count To 1 Step -1
        With tblTrans.ListRows(k).Range
            If CStr(Nz(.Cells(1, cID).Value, "")) = transID Then
                If modFinance.IsYesOrTrue(.Cells(1, cIsSplit).Value) Then
                    PostedTransactionAmount = Abs(CDbl(Nz(.Cells(1, cSplitTotal).Value, 0)))
                Else
                    PostedTransactionAmount = Abs(CDbl(Nz(.Cells(1, cAmt).Value, 0)))
                End If
                Exit Function
            End If
        End With
    Next k
    Debug.Print "PostedTransactionAmount: " & transID & _
        " not found; the schedule's amount was recorded as the posted amount."
End Function

' ============================================================
' POST: Simple charge/credit
' ============================================================

Private Function PostSimpleFromSchedule(tblTrans As ListObject, _
        postDate As Date, acctID As String, payee As String, _
        amount As Double, catID As String, memo As String) As String

    ' amount carries the stored direction: negative is money in.  The
    ' transaction type follows that sign, the same rule the split children
    ' use, so a one-time negative amount on a bill posts as a credit
    ' against its category and a positive amount on an income schedule
    ' posts as a charge against its category.
    Dim transID As String
    transID = modFinance.GetNextTransactionID()

    Dim transType As String
    If amount < 0 Then
        transType = "Credit"
    Else
        transType = "Charge"
    End If

    Dim newRow As ListRow
    Set newRow = tblTrans.ListRows.Add
    With newRow.Range
        .Cells(1, tblTrans.ListColumns("TransID").Index).Value = transID
        .Cells(1, tblTrans.ListColumns("ParentTransID").Index).Value = ""
        .Cells(1, tblTrans.ListColumns("TransDate").Index).Value = postDate
        .Cells(1, tblTrans.ListColumns("AccountID").Index).Value = acctID
        .Cells(1, tblTrans.ListColumns("PayeeName").Index).Value = payee
        .Cells(1, tblTrans.ListColumns("Amount").Index).Value = modFinance.AsMoney(Abs(amount))
        .Cells(1, tblTrans.ListColumns("TransType").Index).Value = transType
        .Cells(1, tblTrans.ListColumns("CategoryID").Index).Value = catID
        .Cells(1, tblTrans.ListColumns("LinkedTransID").Index).Value = ""
        .Cells(1, tblTrans.ListColumns("CheckNumber").Index).Value = ""
        .Cells(1, tblTrans.ListColumns("Memo").Index).Value = memo
        .Cells(1, tblTrans.ListColumns("IsReconciled").Index).Value = False
        .Cells(1, tblTrans.ListColumns("ReconciledDate").Index).Value = ""
        .Cells(1, tblTrans.ListColumns("IsSplitParent").Index).Value = False
        .Cells(1, tblTrans.ListColumns("SplitTotal").Index).Value = ""
    End With

    PostSimpleFromSchedule = transID
End Function

' ============================================================
' POST: CC Payment (transfer pair)
' ============================================================

Private Function PostCCPaymentFromSchedule(tblTrans As ListObject, _
        postDate As Date, payerAcctID As String, ccAcctID As String, _
        amount As Double, memo As String, scheduleID As String, _
        mode As String) As String

    ' Compute actual payment amount
    Dim payAmount As Double

    If mode = "EDIT_NEXT" Then
        ' Use form amount directly
        payAmount = amount
    Else
        ' Check if debt plan amount should be used
        Dim tbl As ListObject
        Set tbl = ThisWorkbook.Worksheets(modFinance.SH_SCHEDULED) _
                  .ListObjects(modFinance.TBL_SCHEDULED)
        Dim useDebtPlan As Boolean
        useDebtPlan = False

        Dim cSID As Long, k As Long
        cSID = tbl.ListColumns("ScheduleID").Index
        For k = 1 To tbl.ListRows.count
            If Nz(tbl.ListRows(k).Range.Cells(1, cSID).Value, "") = scheduleID Then
                useDebtPlan = modFinance.IsYesOrTrue(tbl.ListRows(k).Range.Cells(1, _
                    tbl.ListColumns("UseDebtPlanAmount").Index).Value)
                Exit For
            End If
        Next k

        ' The plan's payment, never more than the card owes (the one rule
        ' for a card's Debt Plan amount).
        If useDebtPlan And modDebtPlan.IsAccountInDebtPlan(ccAcctID) Then
            payAmount = modCreditCard.CardPaymentForOption(ccAcctID, "Debt Plan")
        Else
            payAmount = amount
        End If

        If payAmount <= 0 Then
            payAmount = modCreditCard.GetMinimumPayment(ccAcctID)
        End If
    End If

    If payAmount <= 0 Then
        PostCCPaymentFromSchedule = ""
        Exit Function
    End If

    Dim ccMemo As String
    ccMemo = "(Credit Card Payment)"
    If memo <> "" And InStr(1, memo, "(Credit Card Payment)") = 0 Then
        ccMemo = ccMemo & " " & memo
    ElseIf memo <> "" Then
        ccMemo = memo
    End If

    ' Use existing transfer posting helper
    PostCCPaymentFromSchedule = modFinance.PostTransferFromSchedule( _
        tblTrans, postDate, payerAcctID, ccAcctID, payAmount, ccMemo, False)

End Function

' ============================================================
' POST: Loan Payment (split parent + children + TransferIn)
' ============================================================

Private Function PostLoanPaymentFromSchedule(tblTrans As ListObject, _
        postDate As Date, payerAcctID As String, loanAcctID As String, _
        payee As String, memo As String, scheduleID As String, _
        mode As String, Optional overrideAmount As Double = 0) As String
    ' mode is "OVERRIDE" when the post carries a one-time change (the form's
    ' Post always does: it saves the form as one first), else "" (the
    ' posting run at open and Post All Due).

    ' Get amortization data
    Dim payInfo As Object
    Set payInfo = modAmortization.GetNextAmortizationPayment(loanAcctID)

    Dim principal As Double, interest As Double

    ' The principal and interest of the next unpaid amortization row
    If payInfo Is Nothing Then
        Debug.Print "PostLoanPaymentFromSchedule: " & loanAcctID & _
                    " has no unpaid amortization row; nothing posted."
        PostLoanPaymentFromSchedule = ""
        Exit Function
    End If
    principal = CDbl(payInfo("Principal"))
    interest = CDbl(payInfo("Interest"))

    ' The payment's lines: the series' saved lines, with the row's
    ' principal and interest and the loan's escrow items that apply on the
    ' row's due date
    Dim splitItems As Collection
    Set splitItems = BuildSplitItemsFromTemplate(scheduleID, principal, interest, loanAcctID, _
                                                 payInfo("ScheduledDate"))

    If splitItems.count = 0 Then
        Debug.Print "PostLoanPaymentFromSchedule: " & loanAcctID & _
                    " has no payment lines to post (schedule " & scheduleID & "); nothing posted."
        PostLoanPaymentFromSchedule = ""
        Exit Function
    End If

    ' Calculate standard totals from split items
    Dim totalAmount As Double, piTotal As Double
    totalAmount = 0: piTotal = 0
    Dim si As Long
    Dim siCatID As String
    For si = 1 To splitItems.count
        totalAmount = totalAmount + CDbl(splitItems(si)("Amount"))
        siCatID = CStr(splitItems(si)("CategoryID"))
        If siCatID = CAT_LOAN_PRINCIPAL Or modFinance.IsLoanInterestCategoryID(siCatID) Then
            piTotal = piTotal + CDbl(splitItems(si)("Amount"))
        End If
    Next si

    ' Handle override amount (extra principal from NextOnceAmount)
    Dim extraPrincipalFromOverride As Double
    extraPrincipalFromOverride = 0

    If mode = "OVERRIDE" And overrideAmount > 0 Then
        If overrideAmount > totalAmount Then
            extraPrincipalFromOverride = overrideAmount - totalAmount
            ' Extra principal may retire the loan but never take it below
            ' zero. The Post and Edit Next saves refuse it first, so this
            ' only stops an override saved before that check existed.
            If Not payInfo Is Nothing Then
                If modFinance.AsMoney(extraPrincipalFromOverride) > _
                   modFinance.AsMoney(CDbl(payInfo("EndingBalance"))) + 0.005 Then
                    Debug.Print "PostLoanPaymentFromSchedule: extra principal " & _
                        Format(extraPrincipalFromOverride, "0.00") & _
                        " exceeds the balance after this payment (" & _
                        Format(CDbl(payInfo("EndingBalance")), "0.00") & "); not posted."
                    PostLoanPaymentFromSchedule = ""
                    Exit Function
                End If
            End If
            ' Add extra principal as additional split item
            Dim extraItem As Object
            Set extraItem = CreateObject("Scripting.Dictionary")
            extraItem("CategoryID") = CAT_LOAN_PRINCIPAL
            extraItem("Description") = "Extra Principal Payment"
            extraItem("Amount") = extraPrincipalFromOverride
            splitItems.Add extraItem

            ' Update totals
            principal = principal + extraPrincipalFromOverride
            totalAmount = totalAmount + extraPrincipalFromOverride
            piTotal = piTotal + extraPrincipalFromOverride
        End If
    End If

    ' The debt plan's extra for this loan is paid as extra principal when
    ' the post carries no one-time change (the open-time posting and Post
    ' All Due). A one-time change - the form's Post, or one saved with Edit
    ' Next Occurrence - pays its own amount, so the extra is not added to
    ' it. Capped at the balance left after this row, as a one-time extra is.
    If mode <> "OVERRIDE" Then
        Dim planExtra As Double
        planExtra = modDebtPlan.PlanExtraForLoan(loanAcctID)
        If planExtra > 0 Then
            If Not payInfo Is Nothing Then
                If modFinance.AsMoney(planExtra) > _
                   modFinance.AsMoney(CDbl(payInfo("EndingBalance"))) + 0.005 Then
                    Debug.Print "PostLoanPaymentFromSchedule: plan extra " & _
                        Format(planExtra, "0.00") & " exceeds the balance after this payment (" & _
                        Format(CDbl(payInfo("EndingBalance")), "0.00") & "); capped there."
                    planExtra = modFinance.AsMoney(CDbl(payInfo("EndingBalance")))
                End If
            End If
        End If
        If planExtra > 0 Then
            Dim planExtraItem As Object
            Set planExtraItem = CreateObject("Scripting.Dictionary")
            planExtraItem("CategoryID") = CAT_LOAN_PRINCIPAL
            planExtraItem("Description") = "Extra Principal Payment"
            planExtraItem("Amount") = planExtra
            splitItems.Add planExtraItem
            extraPrincipalFromOverride = planExtra
            principal = principal + planExtra
            totalAmount = totalAmount + planExtra
            piTotal = piTotal + planExtra
        End If
    End If

    ' Create split parent
    Dim parentTransID As String
    parentTransID = modFinance.GetNextTransactionID()

    Dim parentRow As ListRow
    Set parentRow = tblTrans.ListRows.Add
    With parentRow.Range
        .Cells(1, tblTrans.ListColumns("TransID").Index).Value = parentTransID
        .Cells(1, tblTrans.ListColumns("ParentTransID").Index).Value = ""
        .Cells(1, tblTrans.ListColumns("TransDate").Index).Value = postDate
        .Cells(1, tblTrans.ListColumns("AccountID").Index).Value = payerAcctID
        .Cells(1, tblTrans.ListColumns("PayeeName").Index).Value = payee
        .Cells(1, tblTrans.ListColumns("Amount").Index).Value = 0
        .Cells(1, tblTrans.ListColumns("TransType").Index).Value = "Charge"
        .Cells(1, tblTrans.ListColumns("CategoryID").Index).Value = ""
        .Cells(1, tblTrans.ListColumns("LinkedTransID").Index).Value = ""
        .Cells(1, tblTrans.ListColumns("CheckNumber").Index).Value = ""
        .Cells(1, tblTrans.ListColumns("Memo").Index).Value = memo
        .Cells(1, tblTrans.ListColumns("IsReconciled").Index).Value = False
        .Cells(1, tblTrans.ListColumns("ReconciledDate").Index).Value = ""
        .Cells(1, tblTrans.ListColumns("IsSplitParent").Index).Value = True
        .Cells(1, tblTrans.ListColumns("SplitTotal").Index).Value = modFinance.AsMoney(totalAmount)
    End With

    ' Create split children
    For si = 1 To splitItems.count
        ' A zero-amount line is never posted (an interest line at 0.00 on
        ' a loan at 0%, an escrow item at 0.00).
        If modFinance.AsMoney(Abs(CDbl(splitItems(si)("Amount")))) < 0.005 Then GoTo NextSplitChild
        Dim childID As String
        childID = modFinance.GetNextTransactionID()
        Dim childRow As ListRow
        Set childRow = tblTrans.ListRows.Add
        With childRow.Range
            .Cells(1, tblTrans.ListColumns("TransID").Index).Value = childID
            .Cells(1, tblTrans.ListColumns("ParentTransID").Index).Value = parentTransID
            .Cells(1, tblTrans.ListColumns("TransDate").Index).Value = postDate
            .Cells(1, tblTrans.ListColumns("AccountID").Index).Value = payerAcctID
            .Cells(1, tblTrans.ListColumns("PayeeName").Index).Value = payee
            .Cells(1, tblTrans.ListColumns("Amount").Index).Value = modFinance.AsMoney(Abs(CDbl(splitItems(si)("Amount"))))
            .Cells(1, tblTrans.ListColumns("TransType").Index).Value = _
                IIf(CDbl(splitItems(si)("Amount")) < 0, "Credit", "Charge")
            .Cells(1, tblTrans.ListColumns("CategoryID").Index).Value = splitItems(si)("CategoryID")
            .Cells(1, tblTrans.ListColumns("LinkedTransID").Index).Value = ""
            .Cells(1, tblTrans.ListColumns("CheckNumber").Index).Value = ""
            .Cells(1, tblTrans.ListColumns("Memo").Index).Value = Nz(splitItems(si)("Description"), "")
            .Cells(1, tblTrans.ListColumns("IsReconciled").Index).Value = False
            .Cells(1, tblTrans.ListColumns("ReconciledDate").Index).Value = ""
            .Cells(1, tblTrans.ListColumns("IsSplitParent").Index).Value = False
            .Cells(1, tblTrans.ListColumns("SplitTotal").Index).Value = ""
        End With
NextSplitChild:
    Next si

    ' Create standalone TransferIn on loan account (total principal)
    Dim loanTransID As String
    loanTransID = modFinance.GetNextTransactionID()
    Dim loanRow As ListRow
    Set loanRow = tblTrans.ListRows.Add
    With loanRow.Range
        .Cells(1, tblTrans.ListColumns("TransID").Index).Value = loanTransID
        .Cells(1, tblTrans.ListColumns("ParentTransID").Index).Value = ""
        .Cells(1, tblTrans.ListColumns("TransDate").Index).Value = postDate
        .Cells(1, tblTrans.ListColumns("AccountID").Index).Value = loanAcctID
        .Cells(1, tblTrans.ListColumns("PayeeName").Index).Value = payee
        .Cells(1, tblTrans.ListColumns("Amount").Index).Value = modFinance.AsMoney(principal)
        .Cells(1, tblTrans.ListColumns("TransType").Index).Value = "TransferIn"
        .Cells(1, tblTrans.ListColumns("CategoryID").Index).Value = CAT_LOAN_PRINCIPAL
        .Cells(1, tblTrans.ListColumns("LinkedTransID").Index).Value = parentTransID
        .Cells(1, tblTrans.ListColumns("CheckNumber").Index).Value = ""
        .Cells(1, tblTrans.ListColumns("Memo").Index).Value = "Loan Payment - Principal"
        .Cells(1, tblTrans.ListColumns("IsReconciled").Index).Value = False
        .Cells(1, tblTrans.ListColumns("ReconciledDate").Index).Value = ""
        .Cells(1, tblTrans.ListColumns("IsSplitParent").Index).Value = False
        .Cells(1, tblTrans.ListColumns("SplitTotal").Index).Value = ""
    End With

    ' Mark amortization as paid
    If Not payInfo Is Nothing Then
        ' Extra principal: the one-time or plan figure, else what the
        ' split lines carried above the row's own principal
        Dim extraPrincipal As Double
        If extraPrincipalFromOverride > 0 Then
            extraPrincipal = extraPrincipalFromOverride
        Else
            extraPrincipal = principal - CDbl(payInfo("Principal"))
            If extraPrincipal < 0 Then extraPrincipal = 0
        End If

        If Not modAmortization.MarkAmortizationPaid(CStr(payInfo("AmortizationID")), _
                postDate, piTotal, parentTransID, extraPrincipal) Then
            Debug.Print "PostLoanPaymentFromSchedule: " & parentTransID & " was entered, but amortization row " & _
                        CStr(payInfo("AmortizationID")) & " was not marked paid."
        End If
    End If

    PostLoanPaymentFromSchedule = parentTransID
End Function

' ============================================================
' BUILD SPLIT ITEMS FROM TEMPLATE (a loan payment's lines)
' ============================================================

Private Function BuildSplitItemsFromTemplate(ByVal scheduleID As String, _
        ByVal principal As Double, ByVal interest As Double, _
        ByVal loanAcctID As String, ByVal escrowDate As Variant) As Collection

    Dim result As Collection
    Set result = New Collection

    Dim tbl As ListObject
    On Error Resume Next
    Set tbl = ThisWorkbook.Worksheets(modFinance.SH_SPLIT_TEMPLATES) _
              .ListObjects(modFinance.TBL_SPLIT_TEMPLATES)
    On Error GoTo 0
    If tbl Is Nothing Then
        Set BuildSplitItemsFromTemplate = result
        Exit Function
    End If

    Dim cSched As Long, cCatID As Long, cDesc As Long
    Dim cFixed As Long, cLineType As Long, cActive As Long
    cSched = tbl.ListColumns("ScheduleID").Index
    cCatID = tbl.ListColumns("CategoryID").Index
    cDesc = tbl.ListColumns("Description").Index
    cFixed = tbl.ListColumns("FixedAmount").Index
    cLineType = tbl.ListColumns("LineType").Index
    cActive = tbl.ListColumns("IsActive").Index

    ' A loan's escrow lines are its escrow items that apply on escrowDate,
    ' the due date of the row being paid (the Loan Wizard saves them with
    ' the amortization and copies them into these lines when it creates the
    ' scheduled payment), so a change saved with the amortization alone is
    ' paid as entered, never as extra principal, and a change made from a
    ' later date leaves the payments before it as they were. They take the
    ' place of the first escrow line.
    Dim escrowNow As Collection
    Dim escrowDone As Boolean
    escrowDone = False
    Set escrowNow = Nothing
    If Len(loanAcctID) > 0 Then Set escrowNow = modEscrow.GetEscrowItemsForAccount(loanAcctID, True, escrowDate)

    Dim i As Long
    For i = 1 To tbl.ListRows.count
        If Nz(tbl.ListRows(i).Range.Cells(1, cSched).Value, "") = scheduleID And _
           modFinance.IsYesOrTrue(Nz(tbl.ListRows(i).Range.Cells(1, cActive).Value, True)) Then
            If Not escrowNow Is Nothing And _
               CStr(Nz(tbl.ListRows(i).Range.Cells(1, cLineType).Value, "")) = "Escrow" Then
                If Not escrowDone Then
                    Dim escItem As Object, escLine As Object
                    For Each escItem In escrowNow
                        Set escLine = CreateObject("Scripting.Dictionary")
                        escLine("CategoryID") = escItem("CategoryID")
                        escLine("Description") = escItem("Description")
                        escLine("Amount") = modFinance.AsMoney(escItem("EffectiveMonthly"))
                        result.Add escLine
                    Next escItem
                    escrowDone = True
                End If
                GoTo NextTemplateLine
            End If

            Dim item As Object
            Set item = CreateObject("Scripting.Dictionary")

            Dim lineType As String
            lineType = Nz(tbl.ListRows(i).Range.Cells(1, cLineType).Value, "")

            item("CategoryID") = Nz(tbl.ListRows(i).Range.Cells(1, cCatID).Value, "")
            item("Description") = Nz(tbl.ListRows(i).Range.Cells(1, cDesc).Value, "")

            Select Case lineType
                Case "Principal"
                    item("Amount") = principal
                Case "Interest"
                    item("Amount") = interest
                Case Else
                    ' Escrow or fixed
                    item("Amount") = CDbl(Nz(tbl.ListRows(i).Range.Cells(1, cFixed).Value, 0))
            End Select

            result.Add item
        End If
NextTemplateLine:
    Next i

    ' Escrow items saved since the payment's lines were last made (a loan
    ' that had none then) are paid too, as the form shows them.
    If Not escrowNow Is Nothing And Not escrowDone And result.count > 0 Then
        Dim lateItem As Object, lateLine As Object
        For Each lateItem In escrowNow
            Set lateLine = CreateObject("Scripting.Dictionary")
            lateLine("CategoryID") = lateItem("CategoryID")
            lateLine("Description") = lateItem("Description")
            lateLine("Amount") = modFinance.AsMoney(lateItem("EffectiveMonthly"))
            result.Add lateLine
        Next lateItem
    End If

    Set BuildSplitItemsFromTemplate = result
End Function

' ------------------------------------------------------------
' LoanExtraExceedsBalance - True when a loan payment of payAmount would carry
' more extra principal than the balance left after the next scheduled
' payment. Mirrors the loan poster: the extra is the amount over the
' template's lines (principal and interest from the next amortization row,
' escrow as fixed), and the limit is that row's ending balance. Returns the
' two figures for the refusal message. False when there is no next row.
' ------------------------------------------------------------
Private Function LoanExtraExceedsBalance(ByVal schedID As String, _
        ByVal payAmount As Double, ByRef extraOut As Double, _
        ByRef limitOut As Double) As Boolean

    LoanExtraExceedsBalance = False
    extraOut = 0: limitOut = 0

    Dim loanID As String
    loanID = GetScheduleLinkedDebtID(schedID)
    If loanID = "" Then
        Debug.Print "LoanExtraExceedsBalance: no loan linked to " & schedID & "; not checked."
        Exit Function
    End If

    Dim payInfo As Object
    Set payInfo = modAmortization.GetNextAmortizationPayment(loanID)
    If payInfo Is Nothing Then
        Debug.Print "LoanExtraExceedsBalance: no unpaid amortization row for " & loanID & "; not checked."
        Exit Function
    End If

    Dim items As Collection
    Set items = BuildSplitItemsFromTemplate(schedID, CDbl(payInfo("Principal")), _
                                            CDbl(payInfo("Interest")), loanID, payInfo("ScheduledDate"))
    Dim total As Double, k As Long
    For k = 1 To items.count
        total = total + CDbl(items(k)("Amount"))
    Next k

    extraOut = modFinance.AsMoney(payAmount - total)
    limitOut = modFinance.AsMoney(CDbl(payInfo("EndingBalance")))
    If extraOut > limitOut + 0.005 Then LoanExtraExceedsBalance = True
End Function

' ------------------------------------------------------------
' TakePayoffNote - the loan payoff message from the last PostSingleScheduled
' ("" when that post did not retire a loan). Reading it clears it.
' ------------------------------------------------------------
Public Function TakePayoffNote() As String
    TakePayoffNote = mPayoffNote
    mPayoffNote = ""
End Function

' ============================================================
' POST: Regular Split (non-loan) from template
' ============================================================

Private Function PostSplitFromSchedule(tblTrans As ListObject, _
        postDate As Date, acctID As String, payee As String, _
        memo As String, scheduleID As String, _
        mode As String) As String

    Dim ws As Worksheet
    Set ws = GetWS()

    Dim splitItems As Collection

    If mode = "EDIT_NEXT" And mSplitMode Then
        ' Manual post / edit from the open editor - editor is the source.
        Set splitItems = ReadSplitEditorLines(ws)
    ElseIf mode = "OVERRIDE_SPLITS" Then
        ' Deferred one-time override (e.g. AutoPost of an EditNext-saved row).
        Set splitItems = ReadNextOnceSplits(scheduleID)
    Else
        ' Build from the series template -- only "Fixed" amount type remains.
        Set splitItems = New Collection
        Dim tbl As ListObject
        On Error Resume Next
        Set tbl = ThisWorkbook.Worksheets(modFinance.SH_SPLIT_TEMPLATES) _
                  .ListObjects(modFinance.TBL_SPLIT_TEMPLATES)
        On Error GoTo 0
        If tbl Is Nothing Then
            PostSplitFromSchedule = ""
            Exit Function
        End If

        Dim cSched As Long, cCatID As Long, cDesc As Long
        Dim cFixed As Long, cActive As Long
        cSched = tbl.ListColumns("ScheduleID").Index
        cCatID = tbl.ListColumns("CategoryID").Index
        cDesc = tbl.ListColumns("Description").Index
        cFixed = tbl.ListColumns("FixedAmount").Index
        cActive = tbl.ListColumns("IsActive").Index

        Dim j As Long
        For j = 1 To tbl.ListRows.count
            If Nz(tbl.ListRows(j).Range.Cells(1, cSched).Value, "") = scheduleID And _
               modFinance.IsYesOrTrue(Nz(tbl.ListRows(j).Range.Cells(1, cActive).Value, True)) Then

                Dim sItem As Object
                Set sItem = CreateObject("Scripting.Dictionary")
                sItem("CategoryID") = Nz(tbl.ListRows(j).Range.Cells(1, cCatID).Value, "")
                sItem("Description") = Nz(tbl.ListRows(j).Range.Cells(1, cDesc).Value, "")
                sItem("Amount") = CDbl(Nz(tbl.ListRows(j).Range.Cells(1, cFixed).Value, 0))

                splitItems.Add sItem
            End If
        Next j
    End If

    If splitItems.count = 0 Then
        PostSplitFromSchedule = ""
        Exit Function
    End If

    ' Calculate total
    Dim totalAmount As Double: totalAmount = 0
    Dim si As Long
    For si = 1 To splitItems.count
        totalAmount = totalAmount + CDbl(splitItems(si)("Amount"))
    Next si

    ' The parent's type follows the net direction of its lines (stored
    ' convention: negative is money in), the same rule the simple poster
    ' applies to its amount.  A one-time occurrence whose lines all run the
    ' opposite way from the series therefore posts as the opposite type.
    Dim transType As String
    If totalAmount < 0 Then transType = "Credit" Else transType = "Charge"

    ' Create parent
    Dim parentTransID As String
    parentTransID = modFinance.GetNextTransactionID()

    Dim parentRow As ListRow
    Set parentRow = tblTrans.ListRows.Add
    With parentRow.Range
        .Cells(1, tblTrans.ListColumns("TransID").Index).Value = parentTransID
        .Cells(1, tblTrans.ListColumns("ParentTransID").Index).Value = ""
        .Cells(1, tblTrans.ListColumns("TransDate").Index).Value = postDate
        .Cells(1, tblTrans.ListColumns("AccountID").Index).Value = acctID
        .Cells(1, tblTrans.ListColumns("PayeeName").Index).Value = payee
        .Cells(1, tblTrans.ListColumns("Amount").Index).Value = 0
        .Cells(1, tblTrans.ListColumns("TransType").Index).Value = transType
        .Cells(1, tblTrans.ListColumns("CategoryID").Index).Value = ""
        .Cells(1, tblTrans.ListColumns("LinkedTransID").Index).Value = ""
        .Cells(1, tblTrans.ListColumns("CheckNumber").Index).Value = ""
        .Cells(1, tblTrans.ListColumns("Memo").Index).Value = memo
        .Cells(1, tblTrans.ListColumns("IsReconciled").Index).Value = False
        .Cells(1, tblTrans.ListColumns("ReconciledDate").Index).Value = ""
        .Cells(1, tblTrans.ListColumns("IsSplitParent").Index).Value = True
        .Cells(1, tblTrans.ListColumns("SplitTotal").Index).Value = modFinance.AsMoney(Abs(totalAmount))
    End With

    ' Create children -- per-child TransType derived from amount sign
    Dim childAmt As Double
    For si = 1 To splitItems.count
        Dim childID As String
        childID = modFinance.GetNextTransactionID()

        Dim childRow As ListRow
        Set childRow = tblTrans.ListRows.Add

        childAmt = CDbl(splitItems(si)("Amount"))

        Dim childType As String
        If childAmt < 0 Then childType = "Credit" Else childType = "Charge"

        With childRow.Range
            .Cells(1, tblTrans.ListColumns("TransID").Index).Value = childID
            .Cells(1, tblTrans.ListColumns("ParentTransID").Index).Value = parentTransID
            .Cells(1, tblTrans.ListColumns("TransDate").Index).Value = postDate
            .Cells(1, tblTrans.ListColumns("AccountID").Index).Value = acctID
            .Cells(1, tblTrans.ListColumns("PayeeName").Index).Value = payee
            .Cells(1, tblTrans.ListColumns("Amount").Index).Value = modFinance.AsMoney(Abs(childAmt))
            .Cells(1, tblTrans.ListColumns("TransType").Index).Value = childType
            .Cells(1, tblTrans.ListColumns("CategoryID").Index).Value = splitItems(si)("CategoryID")
            .Cells(1, tblTrans.ListColumns("LinkedTransID").Index).Value = ""
            .Cells(1, tblTrans.ListColumns("CheckNumber").Index).Value = ""
            .Cells(1, tblTrans.ListColumns("Memo").Index).Value = splitItems(si)("Description")
            .Cells(1, tblTrans.ListColumns("IsReconciled").Index).Value = False
            .Cells(1, tblTrans.ListColumns("ReconciledDate").Index).Value = ""
            .Cells(1, tblTrans.ListColumns("IsSplitParent").Index).Value = False
            .Cells(1, tblTrans.ListColumns("SplitTotal").Index).Value = ""
        End With
    Next si

    PostSplitFromSchedule = parentTransID
End Function

' ============================================================
' POST: HELOC payment in its draw period (interest + TransferIn)
' ============================================================

Private Function PostDrawHELOCPayment(tblTrans As ListObject, _
        postDate As Date, payerAcctID As String, helocAcctID As String, _
        payee As String, memo As String, _
        ByVal interest As Double, ByVal principal As Double) As String
    ' A HELOC payment in its draw period, as DrawHELOCPayment worked it out.
    ' With principal: through modTransactionWriters.WriteLoanPayment with
    ' amortizationID:="", the split on the pay-from account (interest in
    ' CAT_INTEREST_HELOC, principal in CAT_LOAN_PRINCIPAL) and a TransferIn on
    ' the HELOC for the principal, with no amortization marking (a line at
    ' 0.00 is not written). Without principal: a plain interest charge
    ' (WriteLoanPayment requires a principal line). "" when there is nothing
    ' to post.
    PostDrawHELOCPayment = ""

    If principal <= 0 Then
        If interest <= 0 Then Exit Function
        PostDrawHELOCPayment = PostSimpleFromSchedule(tblTrans, postDate, _
            payerAcctID, payee, interest, modFinance.CAT_INTEREST_HELOC, memo)
        Exit Function
    End If

    Dim items As Collection
    Set items = New Collection
    Dim itInt As Object, itPrin As Object
    Set itInt = CreateObject("Scripting.Dictionary")
    itInt("CategoryID") = modFinance.CAT_INTEREST_HELOC
    itInt("Description") = "HELOC Interest"
    itInt("Amount") = interest
    items.Add itInt
    Set itPrin = CreateObject("Scripting.Dictionary")
    itPrin("CategoryID") = modFinance.CAT_LOAN_PRINCIPAL
    itPrin("Description") = "HELOC Principal"
    itPrin("Amount") = principal
    items.Add itPrin

    PostDrawHELOCPayment = modTransactionWriters.WriteLoanPayment( _
        payerAcctID, helocAcctID, postDate, payee, items, "", memo, False, "", "")
End Function

' ------------------------------------------------------------
' HELOCPrincipalOwed - the principal a draw-period HELOC payment pays: the
' amount asked, never below nothing and never above what the HELOC owes
' (nothing at a zero balance or in credit). DrawHELOCPayment uses it, so
' the poster, the grid, the form and the cash-flow forecast each show what
' a post pays.
' ------------------------------------------------------------
Private Function HELOCPrincipalOwed(ByVal helocAcctID As String, ByVal principal As Double) As Double
    Dim owed As Double
    owed = modFinance.AsMoney(modFinance.GetAccountBalance(helocAcctID))
    If owed < 0 Then owed = 0
    If principal < 0 Then principal = 0
    If principal > owed Then principal = owed
    HELOCPrincipalOwed = principal
End Function

' ------------------------------------------------------------
' DrawHELOCPaymentDue - what the next payment of a HELOC in its draw period
' pays if it posts today: what its Payment Option makes (the one-time
' choice waiting for it, else the series'), worked out by DrawHELOCPayment.
' The Schedule & Pay Bills grid and the cash-flow forecast both use it.
' False, with 0, for a HELOC in its repayment period, which pays its
' amortization row.
' ------------------------------------------------------------
Public Function DrawHELOCPaymentDue(ByVal scheduleID As String, ByVal helocAcctID As String, _
                                    ByVal frequency As String, ByRef amountDue As Double) As Boolean
    Dim tbl As ListObject, rowRange As Range
    Dim payOption As String, customAmt As Double
    Dim interestD As Double, principalD As Double
    amountDue = 0
    DrawHELOCPaymentDue = False
    If helocAcctID = "" Then Exit Function
    If GetHELOCPhase(helocAcctID) = "Repayment" Then Exit Function
    Set tbl = modFinance.GetTable(modFinance.TBL_SCHEDULED)
    Set rowRange = ScheduleRowByID(tbl, scheduleID)
    If rowRange Is Nothing Then
        Debug.Print "DrawHELOCPaymentDue: schedule " & scheduleID & " not found; its interest is used."
        payOption = HELOC_OPT_INTEREST
        customAmt = 0
    Else
        DrawHELOCRowChoice tbl, rowRange, False, payOption, customAmt
    End If
    amountDue = DrawHELOCPayment(helocAcctID, frequency, payOption, customAmt, interestD, principalD)
    DrawHELOCPaymentDue = True
End Function

' ------------------------------------------------------------
' DrawHELOCPayment - what a payment of a HELOC in its draw period pays today
' under a Payment Option (the form's names): the interest on today's
' balance first, then principal - none for Interest Only, the debt plan's
' principal for Debt Plan, the whole balance for Current Balance, and for
' Custom what the amount leaves after the interest (a Custom amount below
' the interest is all interest). The principal is never more than the
' HELOC owes, so no payment pays more than it owes with interest, and
' nothing is paid while it owes nothing. Returns the payment, with its
' interest and principal. The list, the form, the post and the cash-flow
' forecast all use it, so each shows what a post pays.
' ------------------------------------------------------------
Private Function DrawHELOCPayment(ByVal helocAcctID As String, ByVal frequency As String, _
                                  ByVal payOption As String, ByVal customAmount As Double, _
                                  ByRef interestOut As Double, ByRef principalOut As Double) As Double
    Dim custom As Double
    interestOut = modFinance.AsMoney(modFinance.GetHELOCInterestPayment(helocAcctID, frequency))
    principalOut = 0
    Select Case Trim(payOption)
        Case HELOC_OPT_PLAN
            principalOut = HELOCPrincipalOwed(helocAcctID, _
                               modFinance.AsMoney(GetHELOCPlanPrincipal(helocAcctID, frequency)))
        Case HELOC_OPT_BALANCE
            principalOut = HELOCPrincipalOwed(helocAcctID, modFinance.GetAccountBalance(helocAcctID))
        Case HELOC_OPT_CUSTOM
            custom = modFinance.AsMoney(customAmount)
            If custom < 0 Then custom = 0
            If custom < interestOut Then
                interestOut = custom
            Else
                principalOut = HELOCPrincipalOwed(helocAcctID, modFinance.AsMoney(custom - interestOut))
            End If
        Case Else
            ' Interest Only (a blank option is Interest Only): the interest alone
    End Select
    principalOut = modFinance.AsMoney(principalOut)
    DrawHELOCPayment = modFinance.AsMoney(interestOut + principalOut)
End Function

' ------------------------------------------------------------
' HELOCOptionFromStored / HELOCStoredFromOption - a HELOC payment's Payment
' Option between the form's names and tbl_ScheduledTrans (AmountType and
' NextOnceAmountType), which keeps Interest Only as "HELOC Interest".
' Anything else stored (blank, or an older "Fixed") is Interest Only.
' ------------------------------------------------------------
Private Function HELOCOptionFromStored(ByVal stored As String) As String
    Select Case Trim(stored)
        Case HELOC_OPT_BALANCE, HELOC_OPT_PLAN, HELOC_OPT_CUSTOM
            HELOCOptionFromStored = Trim(stored)
        Case Else
            HELOCOptionFromStored = HELOC_OPT_INTEREST
    End Select
End Function

Private Function HELOCStoredFromOption(ByVal payOption As String) As String
    Select Case Trim(payOption)
        Case HELOC_OPT_BALANCE, HELOC_OPT_PLAN, HELOC_OPT_CUSTOM
            HELOCStoredFromOption = Trim(payOption)
        Case Else
            HELOCStoredFromOption = HELOC_STORED_INTEREST
    End Select
End Function

' ------------------------------------------------------------
' DrawHELOCRowChoice - the Payment Option of a HELOC schedule's next
' payment, with its amount when the option is Custom (0 otherwise): the
' one-time choice saved with Edit Next Occurrence (or Post) while one is
' waiting and ignoreOverride is False, otherwise the series' own - Debt
' Plan while the series follows the debt plan, else its AmountType. A
' one-time change saved without a Payment Option leaves the series'
' option in force.
' ------------------------------------------------------------
Private Sub DrawHELOCRowChoice(tbl As ListObject, rowRange As Range, ByVal ignoreOverride As Boolean, _
                               ByRef optionOut As String, ByRef customOut As Double)
    Dim onceType As String
    Dim amtVal As Variant
    optionOut = HELOC_OPT_INTEREST
    customOut = 0
    If Not ignoreOverride Then
        If modFinance.IsYesOrTrue(rowRange.Cells(1, tbl.ListColumns("NextOnceActive").Index).Value) Then
            onceType = Trim(CStr(Nz(rowRange.Cells(1, tbl.ListColumns("NextOnceAmountType").Index).Value, "")))
            If onceType <> "" Then
                optionOut = HELOCOptionFromStored(onceType)
                If optionOut = HELOC_OPT_CUSTOM Then
                    amtVal = rowRange.Cells(1, tbl.ListColumns("NextOnceAmount").Index).Value
                    If OverrideAmountGiven(amtVal) Then customOut = CDbl(amtVal)
                End If
                Exit Sub
            End If
        End If
    End If
    If modFinance.IsYesOrTrue(rowRange.Cells(1, tbl.ListColumns("UseDebtPlanAmount").Index).Value) Then
        optionOut = HELOC_OPT_PLAN
        Exit Sub
    End If
    optionOut = HELOCOptionFromStored(CStr(Nz(rowRange.Cells(1, tbl.ListColumns("AmountType").Index).Value, "")))
    If optionOut = HELOC_OPT_CUSTOM Then
        amtVal = rowRange.Cells(1, tbl.ListColumns("Amount").Index).Value
        If OverrideAmountGiven(amtVal) Then customOut = CDbl(amtVal)
    End If
End Sub

' ------------------------------------------------------------
' DrawHELOCSeriesPayment - what the cash-flow forecast counts for each
' payment after the next one of a HELOC in its draw period, by the series'
' Payment Option: Interest Only, today's interest; Debt Plan, the plan's
' payment (the schedule's effective amount); Current Balance, nothing (the
' next payment pays the balance off); Custom, its amount. False, with 0,
' for a HELOC in its repayment period or a schedule that is not found.
' ------------------------------------------------------------
Public Function DrawHELOCSeriesPayment(ByVal scheduleID As String, ByVal helocAcctID As String, _
                                       ByVal frequency As String, ByRef amountOut As Double) As Boolean
    Dim tbl As ListObject, rowRange As Range
    Dim payOption As String, customAmt As Double
    amountOut = 0
    DrawHELOCSeriesPayment = False
    If helocAcctID = "" Then Exit Function
    If GetHELOCPhase(helocAcctID) = "Repayment" Then Exit Function
    Set tbl = modFinance.GetTable(modFinance.TBL_SCHEDULED)
    Set rowRange = ScheduleRowByID(tbl, scheduleID)
    If rowRange Is Nothing Then
        Debug.Print "DrawHELOCSeriesPayment: schedule " & scheduleID & " not found; the series amount is used."
        Exit Function
    End If
    DrawHELOCRowChoice tbl, rowRange, True, payOption, customAmt
    Select Case payOption
        Case HELOC_OPT_PLAN
            amountOut = EffectiveOrSeriesAmount(rowRange.Cells(1, tbl.ListColumns("EffectiveAmount").Index).Value, _
                                                rowRange.Cells(1, tbl.ListColumns("Amount").Index).Value)
        Case HELOC_OPT_BALANCE
            amountOut = 0
        Case HELOC_OPT_CUSTOM
            amountOut = customAmt
        Case Else
            amountOut = modFinance.GetHELOCInterestPayment(helocAcctID, frequency)
    End Select
    amountOut = modFinance.AsMoney(amountOut)
    DrawHELOCSeriesPayment = True
End Function

' ------------------------------------------------------------
' DrawHELOCCustomLimited - True when a HELOC schedule's next payment, in
' its draw period, is a Custom amount larger than what a post pays today
' (more than the HELOC owes with interest): Post then shows the smaller
' figure, and the other modes the amount as saved.
' ------------------------------------------------------------
Private Function DrawHELOCCustomLimited(ByVal scheduleID As String) As Boolean
    Dim tbl As ListObject, rowRange As Range
    Dim helocID As String, freqL As String, payOption As String
    Dim customAmt As Double, interestL As Double, principalL As Double
    DrawHELOCCustomLimited = False
    Set tbl = modFinance.GetTable(modFinance.TBL_SCHEDULED)
    Set rowRange = ScheduleRowByID(tbl, scheduleID)
    If rowRange Is Nothing Then Exit Function
    helocID = CStr(Nz(rowRange.Cells(1, tbl.ListColumns("LinkedDebtAccountID").Index).Value, ""))
    If helocID = "" Then Exit Function
    If GetHELOCPhase(helocID) = "Repayment" Then Exit Function
    DrawHELOCRowChoice tbl, rowRange, False, payOption, customAmt
    If payOption <> HELOC_OPT_CUSTOM Then Exit Function
    freqL = CStr(Nz(rowRange.Cells(1, tbl.ListColumns("Frequency").Index).Value, "Monthly"))
    DrawHELOCCustomLimited = (DrawHELOCPayment(helocID, freqL, payOption, customAmt, _
                                               interestL, principalL) <> modFinance.AsMoney(customAmt))
End Function

' The tbl_ScheduledTrans row of a ScheduleID, or Nothing.
Private Function ScheduleRowByID(tbl As ListObject, ByVal scheduleID As String) As Range
    Dim cSID As Long, i As Long
    Set ScheduleRowByID = Nothing
    If tbl Is Nothing Then Exit Function
    If scheduleID = "" Then Exit Function
    cSID = tbl.ListColumns("ScheduleID").Index
    For i = 1 To tbl.ListRows.count
        If CStr(Nz(tbl.ListRows(i).Range.Cells(1, cSID).Value, "")) = scheduleID Then
            Set ScheduleRowByID = tbl.ListRows(i).Range
            Exit Function
        End If
    Next i
End Function

' True when the form holds a HELOC payment in its draw period: a HELOC
' account named that is not in its repayment period.
Private Function IsDrawHELOCForm(ws As Worksheet) As Boolean
    Dim helocID As String
    IsDrawHELOCForm = False
    If Trim(Nz(ws.Range(NR_SOURCE_TYPE).Value, "")) <> "HELOC Payment" Then Exit Function
    helocID = GetAccountIDByName(Trim(Nz(ws.Range(NR_HELOC_ACCOUNT).Value, "")))
    If helocID = "" Then Exit Function
    IsDrawHELOCForm = (GetHELOCPhase(helocID) <> "Repayment")
End Function

' ------------------------------------------------------------
' ShowDrawHELOCPayment - the form's figures for a HELOC payment in its draw
' period, from its Payment Option and Amount: every option but Custom works
' out the Amount; the line under HELOC Account says what the payment is
' made of (or why it pays nothing, or that a Custom amount is more than
' the HELOC owes with interest); and the hidden principal cell the balance
' line reads gets the principal it pays. A blank option is shown as
' Interest Only. Callers hold the sheet unprotected.
' ------------------------------------------------------------
Private Sub ShowDrawHELOCPayment(ws As Worksheet)
    Dim helocID As String, freqS As String, payOption As String
    Dim typed As Double, interestFull As Double, interestS As Double
    Dim principalS As Double, paymentS As Double, balS As Double
    Dim prevEvents As Boolean

    helocID = GetAccountIDByName(Trim(Nz(ws.Range(NR_HELOC_ACCOUNT).Value, "")))
    If helocID = "" Then
        Debug.Print "ShowDrawHELOCPayment: no HELOC account on the form; nothing shown."
        Exit Sub
    End If
    If GetHELOCPhase(helocID) = "Repayment" Then Exit Sub
    freqS = Trim(Nz(ws.Range(NR_FREQUENCY).Value, ""))
    If freqS = "" Then freqS = "Monthly"
    payOption = Trim(Nz(ws.Range(NR_HELOC_AMOUNT_OPTION).Value, ""))
    If payOption = "" Then payOption = HELOC_OPT_INTEREST
    typed = 0
    If IsNumeric(ws.Range(NR_AMOUNT).Value) Then typed = modFinance.AsMoney(CDbl(Nz(ws.Range(NR_AMOUNT).Value, 0)))
    interestFull = modFinance.AsMoney(modFinance.GetHELOCInterestPayment(helocID, freqS))
    paymentS = DrawHELOCPayment(helocID, freqS, payOption, typed, interestS, principalS)
    balS = modFinance.AsMoney(modFinance.GetAccountBalance(helocID))

    prevEvents = Application.EnableEvents
    Application.EnableEvents = False
    If Trim(Nz(ws.Range(NR_HELOC_AMOUNT_OPTION).Value, "")) = "" Then
        ws.Range(NR_HELOC_AMOUNT_OPTION).Value = payOption
    End If
    If payOption <> HELOC_OPT_CUSTOM Then ws.Range(NR_AMOUNT).Value = paymentS
    ws.Range(NR_HELOC_INFO).Value = DrawHELOCLineText(helocID, freqS, payOption, typed, _
                                        interestFull, interestS, principalS, paymentS, balS)
    ws.Range(NR_HELOC_PRINCIPAL).Value = principalS
    Application.EnableEvents = prevEvents
End Sub

' ------------------------------------------------------------
' DrawHELOCLineText - the line under HELOC Account for a HELOC payment in
' its draw period. bal is the HELOC's balance in cents (below 0.00 in
' credit), interestFull today's interest, and interest / principal /
' payment what the payment pays. A Custom amount over what the HELOC owes
' with interest is called too much in Post (Post refuses it); the other
' modes say no payment pays more than it owes (the post pays that much).
' ------------------------------------------------------------
Private Function DrawHELOCLineText(ByVal helocID As String, ByVal frequency As String, _
        ByVal payOption As String, ByVal typed As Double, ByVal interestFull As Double, _
        ByVal interest As Double, ByVal principal As Double, ByVal payment As Double, _
        ByVal bal As Double) As String
    Dim sums As String, owedWithInterest As Double
    If bal < 0 Then
        DrawHELOCLineText = "Nothing to pay:  the balance is a credit of " & modFinance.FormatMoney(-bal) & "."
        Exit Function
    End If
    If bal = 0 Then
        DrawHELOCLineText = "Nothing to pay:  the balance is 0.00."
        Exit Function
    End If
    owedWithInterest = modFinance.AsMoney(interestFull + bal)
    If payOption = HELOC_OPT_CUSTOM And typed > owedWithInterest Then
        If mEditMode = "Post" Then
            DrawHELOCLineText = "The Amount is more than the " & modFinance.FormatMoney(owedWithInterest) & _
                                " this HELOC owes with interest."
        Else
            DrawHELOCLineText = "The Amount is more than the " & modFinance.FormatMoney(owedWithInterest) & _
                                " it owes with interest today; no payment pays more than it owes."
        End If
        Exit Function
    End If
    sums = "Interest " & modFinance.FormatMoney(interest) & " + Principal " & _
           modFinance.FormatMoney(principal) & " = " & modFinance.FormatMoney(payment)
    If payOption = HELOC_OPT_CUSTOM And typed < interestFull Then
        DrawHELOCLineText = sums & "  (less than the " & modFinance.FormatMoney(interestFull) & " interest due)"
    ElseIf principal > 0 And principal >= bal Then
        DrawHELOCLineText = sums & "  (pays off the balance)"
    Else
        DrawHELOCLineText = sums & "  (interest = balance " & modFinance.FormatMoney(bal) & " x " & _
            Format(modFinance.LoanAnnualRate(helocID), "0.000%") & " / " & _
            modFinance.PeriodsPerYear(frequency) & " periods)"
    End If
End Function

' Sums the principal (CAT_LOAN_PRINCIPAL) lines in a split-items collection.
' Edit Entire Series uses it for a HELOC's split lines.
Private Function SumPrincipal(items As Collection) As Double
    SumPrincipal = 0
    If items Is Nothing Then Exit Function
    Dim k As Long
    For k = 1 To items.count
        If CStr(items(k)("CategoryID")) = modFinance.CAT_LOAN_PRINCIPAL Then
            SumPrincipal = SumPrincipal + CDbl(items(k)("Amount"))
        End If
    Next k
End Function

' Plan-allocated principal paydown for a draw-phase HELOC enrolled in the
' debt plan: the plan payment less the live interest-only portion, floored
' at zero. DrawHELOCPayment's Debt Plan option, so the grid, the form, the
' post and the forecast agree. Returns 0 when the HELOC is not in the plan
' (Debt Plan then pays the interest alone).
Private Function GetHELOCPlanPrincipal(ByVal helocAcctID As String, ByVal frequency As String) As Double
    GetHELOCPlanPrincipal = 0
    If helocAcctID = "" Then Exit Function
    If Not modDebtPlan.IsAccountInDebtPlan(helocAcctID) Then Exit Function
    Dim planPmt As Double, interestPortion As Double, prin As Double
    planPmt = modDebtPlan.GetDebtPlanPayment(helocAcctID)
    interestPortion = modFinance.GetHELOCInterestPayment(helocAcctID, frequency)
    prin = planPmt - interestPortion
    If prin < 0 Then prin = 0
    GetHELOCPlanPrincipal = prin
End Function

' Reads a schedule's LinkedDebtAccountID by ScheduleID (0-length if absent).
Private Function GetScheduleLinkedDebtID(ByVal scheduleID As String) As String
    GetScheduleLinkedDebtID = ""
    Dim tbl As ListObject, i As Long
    Set tbl = modFinance.GetTable(modFinance.TBL_SCHEDULED)
    If tbl Is Nothing Then Exit Function
    For i = 1 To tbl.ListRows.count
        If CStr(Nz(tbl.ListRows(i).Range.Cells(1, tbl.ListColumns("ScheduleID").Index).Value, "")) = scheduleID Then
            GetScheduleLinkedDebtID = CStr(Nz(tbl.ListRows(i).Range.Cells(1, tbl.ListColumns("LinkedDebtAccountID").Index).Value, ""))
            Exit Function
        End If
    Next i
End Function

' Returns a HELOC's lifecycle phase ("Draw" / "Repayment") from tbl_AcctLoan.
' Empty string for a non-HELOC or unknown account.
Private Function GetHELOCPhase(ByVal accountID As String) As String
    GetHELOCPhase = ""
    If accountID = "" Then Exit Function
    Dim tbl As ListObject
    Set tbl = modFinance.GetTable(modFinance.TBL_LOAN)
    If tbl Is Nothing Then Exit Function
    Dim cAcct As Long, cPhase As Long, i As Long
    cAcct = tbl.ListColumns("AccountID").Index
    cPhase = tbl.ListColumns("HELOCPhase").Index
    For i = 1 To tbl.ListRows.count
        If Nz(tbl.ListRows(i).Range.Cells(1, cAcct).Value, "") = accountID Then
            GetHELOCPhase = CStr(Nz(tbl.ListRows(i).Range.Cells(1, cPhase).Value, ""))
            Exit Function
        End If
    Next i
End Function

' Repayment-phase HELOC scheduled payment = principal + interest of the next
' unpaid amortization row (0 if none / paid off).
Private Function GetHELOCRepaymentTotal(ByVal accountID As String) As Double
    GetHELOCRepaymentTotal = 0
    If accountID = "" Then Exit Function
    Dim payInfo As Object
    Set payInfo = modAmortization.GetNextAmortizationPayment(accountID)
    If payInfo Is Nothing Then Exit Function
    GetHELOCRepaymentTotal = CDbl(payInfo("Principal")) + CDbl(payInfo("Interest"))
End Function

' True when the form holds a HELOC payment in its repayment period. That
' payment posts through the loan poster, so the form follows the loan
' payment's rules: an extra-principal line, split lines balanced to the
' Amount, and extra principal limited to the balance.
Private Function IsRepaymentHELOCForm(ws As Worksheet) As Boolean
    IsRepaymentHELOCForm = False
    If Trim(Nz(ws.Range(NR_SOURCE_TYPE).Value, "")) <> "HELOC Payment" Then Exit Function
    IsRepaymentHELOCForm = (GetHELOCPhase(GetAccountIDByName( _
        Nz(ws.Range(NR_HELOC_ACCOUNT).Value, ""))) = "Repayment")
End Function

' Returns a single SUMMARY alert when one or more active scheduled
' transactions have NextDueDate strictly before today.
Public Function CollectSchedOverdueSummary() As Collection
    Dim result As Collection
    Set result = New Collection
    Set CollectSchedOverdueSummary = result

    Dim tbl As ListObject
    Set tbl = modFinance.GetTable("tbl_ScheduledTrans")
    If tbl Is Nothing Then Exit Function
    If tbl.ListRows.count = 0 Then Exit Function

    Dim todayDate As Date
    todayDate = CDate(ThisWorkbook.names("Config_TodayNonVol").RefersToRange.Value)

    Dim colIsActive As Long
    colIsActive = tbl.ListColumns("IsActive").Index

    Dim templateRowIndex As Long
    templateRowIndex = modFinance.DetectTemplateRow(tbl)

    Dim overdueCount As Long: overdueCount = 0
    Dim newestOverdue As Date: newestOverdue = 0
    Dim i As Long
    Dim dueDate As Variant, isActive As Variant

    For i = 1 To tbl.ListRows.count
        If i <> templateRowIndex Then
            isActive = tbl.ListRows(i).Range.Cells(1, colIsActive).Value
            If modFinance.IsYesOrTrue(isActive) Then
                dueDate = EffectiveSchedDueDate(tbl.ListRows(i).Range, tbl)
                If IsDate(dueDate) Then
                    If CDate(dueDate) < todayDate Then
                        overdueCount = overdueCount + 1
                        If CDate(dueDate) > newestOverdue Then newestOverdue = CDate(dueDate)
                    End If
                End If
            End If
        End If
    Next i

    If overdueCount > 0 Then
        Dim msg As String
        msg = ChrW(9888) & " " & overdueCount & " Scheduled Transaction(s) Overdue"
        ' One ID while the same payments are overdue (their count and the
        ' newest overdue date), so a dismissal lasts until that changes
        Dim alertID As String
        alertID = "SCHED-OVERDUE-" & overdueCount & "-" & Format(newestOverdue, "yyyymmdd")
        result.Add modAlerts.NewAlertRecord( _
            modAlerts.ALERT_PRIORITY_HIGH, "Sched", msg, alertID)
    End If
End Function

' Returns a single SUMMARY alert when one or more active scheduled
' transactions have NextDueDate equal to today.
Public Function CollectSchedDueTodaySummary() As Collection
    Dim result As Collection
    Set result = New Collection
    Set CollectSchedDueTodaySummary = result

    Dim tbl As ListObject
    Set tbl = modFinance.GetTable("tbl_ScheduledTrans")
    If tbl Is Nothing Then Exit Function
    If tbl.ListRows.count = 0 Then Exit Function

    Dim todayDate As Date
    todayDate = CDate(ThisWorkbook.names("Config_TodayNonVol").RefersToRange.Value)

    Dim colDueDate As Long, colIsActive As Long
    colDueDate = tbl.ListColumns("NextDueDate").Index
    colIsActive = tbl.ListColumns("IsActive").Index

    Dim templateRowIndex As Long
    templateRowIndex = modFinance.DetectTemplateRow(tbl)

    Dim dueTodayCount As Long: dueTodayCount = 0
    Dim i As Long
    Dim dueDate As Variant, isActive As Variant

    For i = 1 To tbl.ListRows.count
        If i <> templateRowIndex Then
            isActive = tbl.ListRows(i).Range.Cells(1, colIsActive).Value
            If modFinance.IsYesOrTrue(isActive) Then
                dueDate = EffectiveSchedDueDate(tbl.ListRows(i).Range, tbl)
                If IsDate(dueDate) Then
                    If CDate(dueDate) = todayDate Then
                        dueTodayCount = dueTodayCount + 1
                    End If
                End If
            End If
        End If
    Next i

    If dueTodayCount > 0 Then
        Dim msg As String
        msg = dueTodayCount & " Scheduled Transaction(s) Due Today"
        Dim alertID As String
        alertID = "SCHED-DUE-TODAY-" & Format(todayDate, "yyyymmdd")
        result.Add modAlerts.NewAlertRecord( _
            modAlerts.ALERT_PRIORITY_LOW, "Sched", msg, alertID)
    End If
End Function

' Returns INDIVIDUAL alerts for active scheduled transactions whose Frequency
' is infrequent (Only Once, Quarterly, Twice Yearly, Yearly) and whose
' NextDueDate falls within the user-configured window read from
' Config_AlertInfreqUpcomingDays.
'   "Next 30 Days"    -> today <= NextDueDate <= today + 30
'   "Next 7 Days"     -> today <= NextDueDate <= today + 7
'   "Today/Overdue"   -> NextDueDate <= today (no advance notice)
Public Function CollectInfreqUpcomingAlerts() As Collection
    Dim result As Collection
    Set result = New Collection
    Set CollectInfreqUpcomingAlerts = result

    Dim tbl As ListObject
    Set tbl = modFinance.GetTable("tbl_ScheduledTrans")
    If tbl Is Nothing Then Exit Function
    If tbl.ListRows.count = 0 Then Exit Function

    Dim todayDate As Date
    todayDate = CDate(ThisWorkbook.names("Config_TodayNonVol").RefersToRange.Value)

    ' Read window setting; default "Next 30 Days" if missing/blank
    Dim windowSetting As String
    On Error Resume Next
    windowSetting = CStr(ThisWorkbook.names("Config_AlertInfreqUpcomingDays").RefersToRange.Value)
    On Error GoTo 0
    If windowSetting = "" Then windowSetting = "Next 30 Days"

    Dim colIsActive As Long, colFreq As Long
    Dim colPayee As Long, colAmount As Long, colSchedID As Long
    colIsActive = tbl.ListColumns("IsActive").Index
    colFreq = tbl.ListColumns("Frequency").Index
    colPayee = tbl.ListColumns("PayeeName").Index
    colAmount = tbl.ListColumns("Amount").Index
    colSchedID = tbl.ListColumns("ScheduleID").Index

    Dim templateRowIndex As Long
    templateRowIndex = modFinance.DetectTemplateRow(tbl)

    Dim i As Long
    Dim dueDate As Variant, isActive As Variant, freq As String
    Dim payee As String, amt As Double, schedID As String
    Dim include As Boolean
    Dim stepKind As String, stepCount As Long, perYear As Double

    For i = 1 To tbl.ListRows.count
        If i <> templateRowIndex Then
            isActive = tbl.ListRows(i).Range.Cells(1, colIsActive).Value
            If modFinance.IsYesOrTrue(isActive) Then
                freq = CStr(modFinance.Nz(tbl.ListRows(i).Range.Cells(1, colFreq).Value, ""))

                ' Infrequent: a one-time payment, or one that recurs
                ' three months apart or more (modFinance.FrequencyRule).
                modFinance.FrequencyRule freq, stepKind, stepCount, perYear
                If stepKind = "Once" Or (stepKind = "Months" And stepCount >= 3) Then

                    dueDate = EffectiveSchedDueDate(tbl.ListRows(i).Range, tbl)
                    If IsDate(dueDate) Then
                        include = False
                        Select Case windowSetting
                            Case "Next 30 Days"
                                If CDate(dueDate) <= todayDate + 30 Then
                                    include = True
                                End If
                            Case "Next 7 Days"
                                If CDate(dueDate) <= todayDate + 7 Then
                                    include = True
                                End If
                            Case "Today/Overdue"
                                If CDate(dueDate) <= todayDate Then
                                    include = True
                                End If
                        End Select

                        If include Then
                            payee = CStr(modFinance.Nz(tbl.ListRows(i).Range.Cells(1, colPayee).Value, "(unknown)"))
                            amt = CDbl(modFinance.Nz(tbl.ListRows(i).Range.Cells(1, colAmount).Value, 0))
                            schedID = CStr(modFinance.Nz(tbl.ListRows(i).Range.Cells(1, colSchedID).Value, ""))

                            Dim msg As String
                            Dim msgPrefix As String
                            If CDate(dueDate) > todayDate Then
                                msgPrefix = "Upcoming Infrequent Transaction Due on " & _
                                            modFinance.FormatDateShort(CDate(dueDate))
                            ElseIf CDate(dueDate) = todayDate Then
                                msgPrefix = "Infrequent Transaction Due Today"
                            Else
                                msgPrefix = "Infrequent Transaction Was Due on " & _
                                            modFinance.FormatDateShort(CDate(dueDate))
                            End If

                            msg = msgPrefix & ":  " & payee & " for " & _
                                  Format(Abs(amt), "#,##0.00")

                            Dim alertID As String
                            alertID = "SCHED-INFREQ-" & schedID & "-" & _
                                      Format(CDate(dueDate), "yyyymmdd")

                            result.Add modAlerts.NewAlertRecord( _
                                modAlerts.ALERT_PRIORITY_INFO, "Sched", msg, alertID)
                        End If
                    End If
                End If
            End If
        End If
    Next i
End Function

'--------------------------------------------------------------------------------
' Returns the effective next-occurrence due date for a scheduled-transaction row:
' the one-time override (NextOnceDueDate) when NextOnceActive is TRUE and that
' value is a valid date; otherwise the base NextDueDate. Returns the base value
' (which may be blank/non-date) when no override applies, so callers' IsDate()
' guards continue to work. Mirrors the override-aware reads already used by the
' grid sort and the posting path.
Private Function EffectiveSchedDueDate(rowRange As Range, tbl As ListObject) As Variant
    Dim baseDue As Variant
    baseDue = rowRange.Cells(1, tbl.ListColumns("NextDueDate").Index).Value

    Dim onceActive As Boolean
    onceActive = modFinance.IsYesOrTrue(rowRange.Cells(1, tbl.ListColumns("NextOnceActive").Index).Value)

    If onceActive Then
        Dim ovDue As Variant
        ovDue = rowRange.Cells(1, tbl.ListColumns("NextOnceDueDate").Index).Value
        If IsDate(ovDue) Then
            EffectiveSchedDueDate = ovDue
            Exit Function
        End If
    End If

    EffectiveSchedDueDate = baseDue
End Function

' Returns INDIVIDUAL confirmation alerts for scheduled transactions whose
' LastPostedDate equals today AND IsAutoPay is true. Alerts naturally clear
' tomorrow when LastPostedDate no longer matches today. Always runs (no
' Settings toggle).
Public Function CollectAutoPayConfirmAlerts() As Collection
    Dim result As Collection
    Set result = New Collection
    Set CollectAutoPayConfirmAlerts = result

    Dim tbl As ListObject
    Set tbl = modFinance.GetTable("tbl_ScheduledTrans")
    If tbl Is Nothing Then Exit Function
    If tbl.ListRows.count = 0 Then Exit Function

    Dim todayDate As Date
    todayDate = CDate(ThisWorkbook.names("Config_TodayNonVol").RefersToRange.Value)

    Dim colIsActive As Long, colIsAutoPay As Long, colLastPosted As Long
    Dim colPayee As Long, colAmount As Long, colSchedID As Long
    Dim colLastPostedPayee As Long, colLastPostedAmount As Long
    colIsActive = tbl.ListColumns("IsActive").Index
    colIsAutoPay = tbl.ListColumns("IsAutoPay").Index
    colLastPosted = tbl.ListColumns("LastPostedDate").Index
    colPayee = tbl.ListColumns("PayeeName").Index
    colAmount = tbl.ListColumns("Amount").Index
    colSchedID = tbl.ListColumns("ScheduleID").Index
    colLastPostedPayee = tbl.ListColumns("LastPostedPayee").Index
    colLastPostedAmount = tbl.ListColumns("LastPostedAmount").Index

    Dim templateRowIndex As Long
    templateRowIndex = modFinance.DetectTemplateRow(tbl)

    Dim i As Long
    Dim isActive As Variant, isAutoPay As Variant, lastPosted As Variant
    Dim payee As String, amt As Double, schedID As String
    Dim lpPayee As String, lpAmt As Variant

    For i = 1 To tbl.ListRows.count
        If i <> templateRowIndex Then
            isActive = tbl.ListRows(i).Range.Cells(1, colIsActive).Value
            isAutoPay = tbl.ListRows(i).Range.Cells(1, colIsAutoPay).Value

            If modFinance.IsYesOrTrue(isActive) And modFinance.IsYesOrTrue(isAutoPay) Then
                lastPosted = tbl.ListRows(i).Range.Cells(1, colLastPosted).Value
                If IsDate(lastPosted) Then
                    If CDate(lastPosted) = todayDate Then
                        ' Prefer the post-time snapshot (reflects one-time
                        ' overrides); fall back to base series values.
                        lpPayee = CStr(modFinance.Nz(tbl.ListRows(i).Range.Cells(1, colLastPostedPayee).Value, ""))
                        If lpPayee = "" Then
                            payee = CStr(modFinance.Nz(tbl.ListRows(i).Range.Cells(1, colPayee).Value, "(unknown)"))
                        Else
                            payee = lpPayee
                        End If

                        lpAmt = tbl.ListRows(i).Range.Cells(1, colLastPostedAmount).Value
                        If IsNumeric(lpAmt) Then
                            If CDbl(modFinance.Nz(lpAmt, 0)) <> 0 Then
                                amt = CDbl(lpAmt)
                            Else
                                amt = CDbl(modFinance.Nz(tbl.ListRows(i).Range.Cells(1, colAmount).Value, 0))
                            End If
                        Else
                            amt = CDbl(modFinance.Nz(tbl.ListRows(i).Range.Cells(1, colAmount).Value, 0))
                        End If

                        schedID = CStr(modFinance.Nz(tbl.ListRows(i).Range.Cells(1, colSchedID).Value, ""))

                        Dim msg As String
                        msg = "An AutoPay Scheduled Transaction was entered today:  " & payee & " for " & _
                              Format(Abs(amt), "#,##0.00")

                        Dim alertID As String
                        alertID = "AUTOPAY-" & schedID & "-" & Format(todayDate, "yyyymmdd")

                        result.Add modAlerts.NewAlertRecord( _
                            modAlerts.ALERT_PRIORITY_INFO, "Sched", msg, alertID)
                    End If
                End If
            End If
        End If
    Next i
End Function

' ------------------------------------------------------------
' HandleSchedulerDoubleClick - called from Schedule & Pay Bills Worksheet_BeforeDoubleClick
' (caller has already validated grid bounds + ScheduleID populated).  Loads
' the row into the editor, defaults mode to "Post", auto-hides grid below.
' ------------------------------------------------------------
Public Sub HandleSchedulerDoubleClick(ByVal clickedRow As Long)
    Dim ws As Worksheet
    Dim entryEvents As Boolean
    Set ws = GetWS()

    Dim gridHeader As Range
    Set gridHeader = ws.Range("TS_GridHeader")
    Dim gridFirstCol As Long
    gridFirstCol = gridHeader.Column

    Dim schedID As String
    schedID = Nz(ws.Cells(clickedRow, gridFirstCol + GC_SCHEDID).Value, "")
    If schedID = "" Then Exit Sub

    ' If a different row is currently loaded, confirm before discarding
    Dim currentID As String
    currentID = Nz(ws.Range(NR_SELECTED_ID).Value, "")
    If currentID <> "" And currentID <> schedID Then
        If MsgBox("Discard the loaded transaction and load the new one?", _
                  vbYesNo + vbQuestion, "Discard Current Edit?") <> vbYes Then Exit Sub
    End If

    entryEvents = Application.EnableEvents
    Application.EnableEvents = False

    ' A double-click loads the row in Post mode
    mEditMode = "Post"

    PopulateSchedulerForm schedID
    HideSchedulerGridBelow clickedRow
    ReRenderEditor

    Application.EnableEvents = entryEvents
End Sub

' ------------------------------------------------------------
' Mode-selector button handlers (assigned to btnTSMode*)
' Each sets mEditMode + re-renders editor for the mode.  Re-clicking
' the active mode RE-RENDERS deliberately (self-healing lock state);
' ReRenderEditor is idempotent, including AddExtraPrincipalLine's
' existing-slot re-selection, so repeated clicks are safe.
' ------------------------------------------------------------
Public Sub ModePost()
    Dim errNum As Long, errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean

    On Error GoTo ModeFail
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents
    If mEditMode = "" Then
        ' Nothing loaded: a stray click is ignored, unless the macros were
        ' reset while a transaction was loaded.
        If Not MemoryLostShown(GetWS(), "Schedule & Pay Bills") Then
            Debug.Print "ModePost: no scheduled transaction is loaded; the click is ignored."
        End If
        Exit Sub
    End If
    mEditMode = "Post"
    RefreshFormForMode
    ReRenderEditor
    Exit Sub

ModeFail:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "ModePost", errNum, errDesc, entryDepth, entryEvents, GetWS()
    MsgBox "The form couldn't be set up for Post Transaction because of an unexpected error (" & _
           modFinance.ErrorDetail(errNum, errDesc) & "). Please try again.", _
           vbCritical, "Schedule & Pay Bills"
End Sub

Public Sub ModeEditNext()
    Dim errNum As Long, errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean

    On Error GoTo ModeFail
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents
    If mEditMode = "" Then
        ' Nothing loaded: a stray click is ignored, unless the macros were
        ' reset while a transaction was loaded.
        If Not MemoryLostShown(GetWS(), "Schedule & Pay Bills") Then
            Debug.Print "ModeEditNext: no scheduled transaction is loaded; the click is ignored."
        End If
        Exit Sub
    End If
    mEditMode = "EditNext"
    RefreshFormForMode
    ReRenderEditor
    Exit Sub

ModeFail:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "ModeEditNext", errNum, errDesc, entryDepth, entryEvents, GetWS()
    MsgBox "The form couldn't be set up for Edit Next Occurrence because of an unexpected error (" & _
           modFinance.ErrorDetail(errNum, errDesc) & "). Please try again.", _
           vbCritical, "Schedule & Pay Bills"
End Sub

Public Sub ModeEditSeries()
    Dim errNum As Long, errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean

    On Error GoTo ModeFail
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents
    If mEditMode = "" Then
        ' Nothing loaded: a stray click is ignored, unless the macros were
        ' reset while a transaction was loaded.
        If Not MemoryLostShown(GetWS(), "Schedule & Pay Bills") Then
            Debug.Print "ModeEditSeries: no scheduled transaction is loaded; the click is ignored."
        End If
        Exit Sub
    End If
    mEditMode = "EditSeries"
    RefreshFormForMode
    ReRenderEditor
    Exit Sub

ModeFail:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "ModeEditSeries", errNum, errDesc, entryDepth, entryEvents, GetWS()
    MsgBox "The form couldn't be set up for Edit Entire Series because of an unexpected error (" & _
           modFinance.ErrorDetail(errNum, errDesc) & "). Please try again.", _
           vbCritical, "Schedule & Pay Bills"
End Sub

' ------------------------------------------------------------
' RefreshFormForMode - reload the loaded schedule into the form when the
' chosen mode changes what the form must show.  Post and Edit Next show
' the next occurrence - a pending one-time override (it IS the next
' occurrence) - while Edit Series shows the series values, because Save in
' that mode discards the override and applies the new values to every
' occurrence.  A HELOC payment in its draw period whose next payment is a
' Custom amount larger than it owes with interest shows, in Post, what a
' post pays today, and in the other modes the amount as saved.  A HELOC
' payment in its repayment period shows, in Post and Edit Next, the debt
' plan's extra principal or a line typed for one payment, and in Edit
' Series its payment from the repayment schedule alone.  Reloading
' replaces anything typed since the row was loaded - only when the view
' changes and the two views differ.
' ------------------------------------------------------------
Private Sub RefreshFormForMode()
    Dim ws As Worksheet
    Dim errNum As Long
    Dim errDesc As String
    Dim entryEvents As Boolean
    entryEvents = Application.EnableEvents
    Set ws = GetWS()

    Dim schedID As String
    schedID = Nz(ws.Range(NR_SELECTED_ID).Value, "")
    If schedID = "" Then Exit Sub

    Dim wantSeriesValues As Boolean, needReload As Boolean
    wantSeriesValues = (mEditMode = "EditSeries")
    needReload = False
    If HasPendingOverride(schedID) Then
        If wantSeriesValues <> mFormIgnoresOverride Then needReload = True
    End If
    If IsDrawHELOCForm(ws) Then
        Dim wantCapped As Boolean
        wantCapped = False
        If mEditMode = "Post" Then wantCapped = DrawHELOCCustomLimited(schedID)
        If wantCapped <> mHELOCViewCapped Then needReload = True
    End If
    If IsRepaymentHELOCForm(ws) Then
        If wantSeriesValues <> mFormIgnoresOverride Then needReload = True
    End If
    If Not needReload Then Exit Sub

    Debug.Print "RefreshFormForMode: reloading " & schedID & " for mode " & mEditMode & _
                " (series values = " & wantSeriesValues & ")"

    On Error GoTo ReloadFail
    Application.EnableEvents = False
    PopulateSchedulerForm schedID, wantSeriesValues

ReloadDone:
    On Error GoTo 0
    SetEventsTo "RefreshFormForMode", entryEvents
    Exit Sub

ReloadFail:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "RefreshFormForMode error: " & errNum & " - " & errDesc
    Resume ReloadDone
End Sub

Public Sub ModeSkipNext()
    Dim errNum As Long, errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean

    On Error GoTo ModeFail
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents
    If mEditMode = "" Then
        ' Nothing loaded: a stray click is ignored, unless the macros were
        ' reset while a transaction was loaded.
        If Not MemoryLostShown(GetWS(), "Schedule & Pay Bills") Then
            Debug.Print "ModeSkipNext: no scheduled transaction is loaded; the click is ignored."
        End If
        Exit Sub
    End If
    mEditMode = "SkipNext"
    ReRenderEditor
    Exit Sub

ModeFail:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "ModeSkipNext", errNum, errDesc, entryDepth, entryEvents, GetWS()
    MsgBox "The form couldn't be set up for Skip This Occurrence because of an unexpected error (" & _
           modFinance.ErrorDetail(errNum, errDesc) & "). Please try again.", _
           vbCritical, "Schedule & Pay Bills"
End Sub

Public Sub ModeDelete()
    Dim errNum As Long, errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean

    On Error GoTo ModeFail
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents
    If mEditMode = "" Then
        ' Nothing loaded: a stray click is ignored, unless the macros were
        ' reset while a transaction was loaded.
        If Not MemoryLostShown(GetWS(), "Schedule & Pay Bills") Then
            Debug.Print "ModeDelete: no scheduled transaction is loaded; the click is ignored."
        End If
        Exit Sub
    End If
    mEditMode = "DeleteScheduled"
    ReRenderEditor
    Exit Sub

ModeFail:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "ModeDelete", errNum, errDesc, entryDepth, entryEvents, GetWS()
    MsgBox "The form couldn't be set up for Delete All Occurrences because of an unexpected error (" & _
           modFinance.ErrorDetail(errNum, errDesc) & "). Please try again.", _
           vbCritical, "Schedule & Pay Bills"
End Sub

' ------------------------------------------------------------
' PostAllDue - manual on-demand wrapper for AutoPost.  Same logic as the
' Workbook_Open AutoPost.  Assigned to btnTSPostAllDue above the grid.
' ------------------------------------------------------------
Public Sub PostAllDue()
    Dim errNum As Long, errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean

    On Error GoTo PostAllFail
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents
    If MsgBox("Post all scheduled transactions that are due today or earlier?" & vbCrLf & vbCrLf & "(Select No to edit any transactions individually first.)", vbYesNo + vbQuestion, "Post All Due") <> vbYes Then Exit Sub
    ' An error before the posting starts reaches the message below; once
    ' it has started, the posting run's own summary says that it stopped.
    modFinance.AutoPostDueScheduledTransactions True
    RefreshSchedulerGrid
    modCashFlow.RefreshCashFlowForecast
    Exit Sub

PostAllFail:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "PostAllDue", errNum, errDesc, entryDepth, entryEvents, GetWS()
    ' The grid is drawn again first, so that it shows what is still due
    RedrawAfterPostAllDueError
    MsgBox "Post All Due didn't complete because of an unexpected error (" & _
           modFinance.ErrorDetail(errNum, errDesc) & "). Any payment it posted is in " & _
           "the Account Register; the Schedule & Pay Bills grid shows what is still due. Please try again.", _
           vbCritical, "Post All Due"
End Sub

' ------------------------------------------------------------
' RedrawAfterPostAllDueError - the grid and the cash flow forecast drawn
' again after Post All Due stopped on an error, so that they show what
' its posts left due. A failure here prints a line and changes nothing.
' ------------------------------------------------------------
Private Sub RedrawAfterPostAllDueError()
    Dim errNum As Long, errDesc As String
    On Error GoTo RedrawFail
    RefreshSchedulerGrid
    modCashFlow.RefreshCashFlowForecast
    Exit Sub

RedrawFail:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "RedrawAfterPostAllDueError: " & errNum & " - " & errDesc & _
                "; the grid may not show the posts just made."
End Sub

' ------------------------------------------------------------
' Grid row hide / show (mirrors modImport.HideGridBelow / ShowAllGridRows)
' ------------------------------------------------------------
Private Sub HideSchedulerGridBelow(ByVal activeRow As Long)
    Dim ws As Worksheet
    Set ws = GetWS()

    Dim gridHeader As Range
    Set gridHeader = ws.Range("TS_GridHeader")
    Dim gridFirstRow As Long, gridLastRow As Long
    gridFirstRow = gridHeader.row + 1
    gridLastRow = gridFirstRow + MAX_GRID_ROWS - 1

    ' Save-and-restore Application state.  If called from inside an outer
    ' BeginBatch envelope, prev values will be False and we restore to
    ' False (no flicker).  If called standalone, prev values will be True
    ' and we restore to True at exit.
    Dim prevScreenUpdating As Boolean
    Dim prevEnableEvents As Boolean
    prevScreenUpdating = Application.ScreenUpdating
    prevEnableEvents = Application.EnableEvents
    Application.ScreenUpdating = False
    Application.EnableEvents = False

    Dim i As Long
    For i = activeRow + 1 To gridLastRow
        ws.Rows(i).Hidden = True
    Next i

    Application.EnableEvents = prevEnableEvents
    Application.ScreenUpdating = prevScreenUpdating
End Sub

Public Sub ShowAllSchedulerGridRows()
    ' Public because RefreshSchedulerGrid handles per-row hiding itself based
    ' on populated state, so this Sub just delegates to RefreshSchedulerGrid
    ' which does the right thing.
    RefreshSchedulerGrid
End Sub

' ------------------------------------------------------------
' RestoreEditorViewState - re-hide grid rows below the active editor row.
' Called at the tail of RefreshSchedulerGrid so that switching away to
' another worksheet and back preserves the row-hide state.
'   mEditMode = ""           -> no editor active, exit (full grid stays visible)
'   mEditMode = "NewSchedule"-> hide all grid data rows
'   else                     -> find row matching TS_SelectedScheduleID,
'                               hide rows below it
' Defensive: silently exits on any unexpected state.
' ------------------------------------------------------------
Private Sub RestoreEditorViewState(ws As Worksheet)
    If mEditMode = "" Then Exit Sub

    Dim gridHeader As Range
    On Error Resume Next
    Set gridHeader = ws.Range("TS_GridHeader")
    On Error GoTo 0
    If gridHeader Is Nothing Then Exit Sub

    If mEditMode = "NewSchedule" Then
        HideSchedulerGridBelow gridHeader.row
        Exit Sub
    End If

    Dim selID As String
    selID = Trim(Nz(ws.Range(NR_SELECTED_ID).Value, ""))
    If selID = "" Then Exit Sub

    Dim gridFirstRow As Long, gridFirstCol As Long, gridLastRow As Long
    gridFirstRow = gridHeader.row + 1
    gridFirstCol = gridHeader.Column
    gridLastRow = gridFirstRow + MAX_GRID_ROWS - 1

    Dim i As Long
    For i = gridFirstRow To gridLastRow
        If Nz(ws.Cells(i, gridFirstCol + GC_SCHEDID).Value, "") = selID Then
            HideSchedulerGridBelow i
            Exit Sub
        End If
    Next i
End Sub

' ------------------------------------------------------------
' ReRenderEditor - canonical mode-aware editor render.
' Applies per-mode banner, field locks, and button visibility.
' Called whenever mEditMode changes (after PopulateSchedulerForm, after
' each Mode* setter, or after NewSchedulerEntry's reset).
' ------------------------------------------------------------
Private Sub ReRenderEditor()
    Dim ws As Worksheet
    Dim errNum As Long
    Dim errDesc As String
    Dim entryEvents As Boolean
    entryEvents = Application.EnableEvents
    Set ws = GetWS()

    Dim mode As String, srcType As String
    mode = mEditMode
    srcType = Trim(Nz(ws.Range(NR_SOURCE_TYPE).Value, ""))

    ' Events are off while the editor is drawn and go back as they were
    ' found. A refused change of the setting is printed, and the drawing
    ' goes on.
    SetEventsTo "ReRenderEditor", False
    On Error GoTo RenderFail
    modFinance.UnprotectSheet ws

    ' A HELOC in its repayment period posts like a loan payment and gets the
    ' loan payment's extra-principal line and banner sentence.
    Dim helocRepay As Boolean
    helocRepay = mSplitMode And IsRepaymentHELOCForm(ws)
    ' A HELOC in its draw period is paid by its Payment Option, as a card is.
    Dim helocDraw As Boolean
    helocDraw = IsDrawHELOCForm(ws)
    ' Edit Series of a HELOC in its repayment period: each payment comes
    ' from its repayment schedule, so the Amount and the lines are kept as
    ' worked out.
    Dim helocRepaySeries As Boolean
    helocRepaySeries = False
    If mode = "EditSeries" Then helocRepaySeries = IsRepaymentHELOCForm(ws)
    ' Edit Entire Series of a card, or of a HELOC in its draw period, that is
    ' in the debt plan: its payments follow the plan, so its Payment Option
    ' stays at Debt Plan with the plan's amount (Post and Edit Next
    ' Occurrence may still choose any option for one payment).
    Dim planLocked As Boolean, planNoun As String
    planLocked = False
    planNoun = ""
    If mode = "EditSeries" Then
        If srcType = "Credit Card Payment" Then
            planLocked = modDebtPlan.IsAccountInDebtPlan( _
                GetAccountIDByName(Trim(Nz(ws.Range(NR_CC_ACCOUNT).Value, ""))))
            planNoun = "credit card"
        ElseIf helocDraw Then
            planLocked = modDebtPlan.IsAccountInDebtPlan( _
                GetAccountIDByName(Trim(Nz(ws.Range(NR_HELOC_ACCOUNT).Value, ""))))
            planNoun = "HELOC"
        End If
    End If

    ' ---- 1. Banner message ----
    Dim banner As String
    Dim bannerSev As Long   ' 0 unless a banner is a blocking notice
    Dim loanLockedOverride As Boolean
    loanLockedOverride = (srcType = "Loan Payment") And _
                         (mode = "EditSeries" Or mode = "NewSchedule")

    If loanLockedOverride Then
        banner = "Loan payments are managed in the Loan Wizard:  open the loan in Account Manager, " & _
                 "check its Loan Wizard checkbox ('Setup Loan Payments after Save' or 'Update " & _
                 "Remaining Amortization and Payments'), then click Save."
        bannerSev = modFinance.SEV_ERROR
    Else
        Select Case mode
            Case "Post":            banner = "Post This Transaction (Edits Enabled Before Post)"
            Case "EditNext"
                ' The fields this mode can change, by type
                Select Case srcType
                    Case "Loan Payment"
                        banner = "Editing the Single Next Occurrence Only - Amount, Account, Memo"
                    Case "HELOC Payment"
                        If helocDraw Then
                            banner = "Editing the Single Next Occurrence Only - Payment Option, Amount, Account, Payee, Memo, Due Date"
                        Else
                            banner = "Editing the Single Next Occurrence Only - Amount, Account, Payee, Memo, Due Date"
                        End If
                    Case "Credit Card Payment"
                        banner = "Editing the Single Next Occurrence Only - Payment Option, Amount, Account, Memo, Due Date"
                    Case "Transfer"
                        banner = "Editing the Single Next Occurrence Only - Amount, Account, Memo, Due Date"
                    Case Else
                        banner = "Editing the Single Next Occurrence Only - Amount, Account, Payee, Memo, Due Date, Category"
                End Select
            Case "EditSeries"
                banner = "Editing All Future Occurrences"
                If HasPendingOverride(Nz(ws.Range(NR_SELECTED_ID).Value, "")) Then
                    banner = banner & " - the saved one-time override for the next occurrence will be discarded on Save"
                End If
                If planLocked Then
                    banner = banner & ".  This " & planNoun & " is in the debt plan, so its payments " & _
                             "follow the plan; to set your own, clear Include in Plan on Debt Reduction."
                End If
                If helocRepaySeries Then
                    banner = banner & ".  This HELOC is in its repayment period, so each payment " & _
                             "comes from its repayment schedule."
                End If
            Case "SkipNext":        banner = "Skip the Single Next Occurrence Only"
            Case "DeleteScheduled": banner = "Delete All Occurrences from Schedule"
            Case "NewSchedule":     banner = "Create a New Scheduled Transaction Series"
            Case Else:              banner = ""
        End Select
        ' Loan payments, and a HELOC's split lines in its repayment period:
        ' the banner also explains the extra-principal flow.
        ' The opening words of every banner are UI-structural (the mode
        ' presets keyed on the mode cell replaced text keys, but the
        ' banner's first words are still what users recognize) - append only.
        If (srcType = "Loan Payment" Or helocRepay) And _
           (mode = "Post" Or mode = "EditNext") Then
            banner = banner & ".  To pay extra principal, enter it on the Extra Principal Payment amount line in the Split Line Entries area and increase the total transaction amount by the same figure."
        End If
    End If
    ShowSchedulerMode ws, banner, bannerSev
    WriteEditMode ws, IIf(loanLockedOverride, "LoanLocked", mode)

    ' ---- 1b. Payment figures that follow the mode ----
    ' A series in the debt plan takes the plan's option and amount.
    If planLocked Then
        If srcType = "Credit Card Payment" Then
            If Trim(Nz(ws.Range(NR_CC_AMOUNT_OPTION).Value, "")) <> "Debt Plan" Then
                ws.Range(NR_CC_AMOUNT_OPTION).Value = "Debt Plan"
            End If
            ComputeCCPaymentAmount ws
            modFinance.UnprotectSheet ws    ' ComputeCCPaymentAmount protects the sheet again
        Else
            ws.Range(NR_HELOC_AMOUNT_OPTION).Value = HELOC_OPT_PLAN
        End If
    End If
    ' A HELOC in its draw period: its Amount (every option but Custom), the
    ' line under HELOC Account (its wording follows the mode) and the
    ' principal the balance line reads.
    If helocDraw Then ShowDrawHELOCPayment ws
    ' A loan payment's Next Due Date is open in Post only, where it dates
    ' the entry. In every other mode the field shows the date the schedule
    ' holds, whatever was typed while Post was chosen.
    If srcType = "Loan Payment" And mode <> "Post" And mode <> "NewSchedule" Then
        Dim loanDue As Variant
        loanDue = ScheduledOccurrenceDate(Nz(ws.Range(NR_SELECTED_ID).Value, ""))
        If IsDate(loanDue) Then ws.Range(NR_NEXT_DUE).Value = CDate(loanDue)
    End If

    ' ---- 2. Determine fields to lock ----
    UnlockAllEditorFields ws

    Dim lockList As Variant
    Dim splitLockMode As String
    lockList = Array()
    splitLockMode = "AllLocked"  ' default safe lockdown

    If loanLockedOverride Or mode = "SkipNext" Or mode = "DeleteScheduled" Then
        ' Lock every editor field for context-only display.
        ' NR_DEBT_PLAN_AMT excluded - it's locked natively, no cycling needed.
        lockList = Array(NR_SOURCE_TYPE, NR_ACCOUNT, NR_FREQUENCY, NR_NEXT_DUE, _
                         NR_PAYEE, NR_AMOUNT, NR_MEMO, NR_CATEGORY, NR_IS_AUTOPAY, _
                         NR_DEST_ACCOUNT, NR_CC_ACCOUNT, NR_CC_AMOUNT_OPTION, _
                         NR_LOAN_ACCOUNT, NR_HELOC_AMOUNT_OPTION)
        splitLockMode = "AllLocked"
    ElseIf srcType = "Loan Payment" And (mode = "Post" Or mode = "EditNext") Then
        ' Loan Payment Post/EditNext: lock everything EXCEPT Account,
        ' Amount, and Memo (memo stays editable so the user can record
        ' transaction details such as a bank confirmation number; it
        ' flows into the posted transaction's Memo). In Post the Next Due
        ' Date stays open as well: it is the date the entry is given.
        ' Split lines: populated P/I/Escrow locked; the FIRST unpopulated
        ' line stays unlocked as the extra-principal slot (AddExtraPrincipalLine
        ' will select it); all subsequent unpopulated lines are locked.
        If mode = "Post" Then
            lockList = Array(NR_SOURCE_TYPE, NR_FREQUENCY, _
                             NR_PAYEE, NR_CATEGORY, NR_IS_AUTOPAY, _
                             NR_LOAN_ACCOUNT)
        Else
            lockList = Array(NR_SOURCE_TYPE, NR_FREQUENCY, NR_NEXT_DUE, _
                             NR_PAYEE, NR_CATEGORY, NR_IS_AUTOPAY, _
                             NR_LOAN_ACCOUNT)
        End If
        splitLockMode = "LoanExtraPrincipalOnly"
    ElseIf helocRepaySeries Then
        ' HELOC in its repayment period, Edit Series: the top-level locks of a
        ' plain payment, plus the Amount and every line (the payment comes
        ' from the repayment schedule; extra principal is for one payment, in
        ' Post or Edit Next).
        lockList = Array(NR_SOURCE_TYPE, NR_FREQUENCY, NR_IS_AUTOPAY, NR_AMOUNT)
        splitLockMode = "AllLocked"
    ElseIf srcType = "HELOC Payment" And mSplitMode And _
           (mode = "Post" Or mode = "EditNext") Then
        ' HELOC + split (its repayment period): the top-level locks of a plain
        ' payment, plus the amortization lines stay locked and only the extra
        ' principal slot edits.
        lockList = Array(NR_SOURCE_TYPE, NR_FREQUENCY, NR_IS_AUTOPAY)
        splitLockMode = "LoanExtraPrincipalOnly"
    ElseIf mode = "Post" Or mode = "EditNext" Then
        ' Non-loan Post/EditNext: lock SourceType, Frequency, IsAutoPay.
        ' Split lines stay editable (matches EditSeries behavior) - user
        ' may need to revise split entries when posting or editing the
        ' next occurrence of a Charge / Credit / Transfer / CC Payment.
        lockList = Array(NR_SOURCE_TYPE, NR_FREQUENCY, NR_IS_AUTOPAY)
        splitLockMode = "AllUnlocked"
    Else
        ' EditSeries and NewSchedule (non-loan): all fields editable
        splitLockMode = "AllUnlocked"
    End If

    ' Branch breadcrumb (diagnostic; prints to the Immediate window)
    Debug.Print "ReRenderEditor: mode=" & mode & " srcType=" & srcType & _
                " splitLockMode=" & splitLockMode & " locks=" & (UBound(lockList) - LBound(lockList) + 1)

    Dim itm As Variant
    For Each itm In lockList
        LockSingleField ws, CStr(itm)
    Next itm

    ' Transfer source type: Payee always locked (auto-derives from DestAccount);
    ' the Category too while it has no split lines (a transfer carries none
    ' of its own); and in Post and Edit Next its Destination Account, which
    ' only Edit Series changes (a post takes it from the series).
    If srcType = "Transfer" Then
        LockSingleField ws, NR_PAYEE
        If Not mSplitMode Then LockSingleField ws, NR_CATEGORY
        If mode = "Post" Or mode = "EditNext" Then LockSingleField ws, NR_DEST_ACCOUNT
    End If

    ' Credit Card Payment: Payee and Category are system-derived from the card;
    ' the card changes only in Edit Series (a post takes it from the series);
    ' and a card in the debt plan keeps the plan's option and amount there.
    If srcType = "Credit Card Payment" Then
        LockSingleField ws, NR_PAYEE
        LockSingleField ws, NR_CATEGORY
        If mode = "Post" Or mode = "EditNext" Then LockSingleField ws, NR_CC_ACCOUNT
        If planLocked Then
            LockSingleField ws, NR_CC_AMOUNT_OPTION
            LockSingleField ws, NR_AMOUNT
        End If
    End If

    ' HELOC payments: source type is system-managed, and the category is never
    ' user-editable (the HELOC's interest in the draw period; in the repayment
    ' period the lines carry the categories). The Payment Option serves the
    ' draw period only, and a HELOC in the debt plan keeps the plan's option
    ' and amount in Edit Series.
    If srcType = "HELOC Payment" Then
        LockSingleField ws, NR_SOURCE_TYPE
        LockSingleField ws, NR_CATEGORY
        If Not helocDraw Then LockSingleField ws, NR_HELOC_AMOUNT_OPTION
        If planLocked Then
            LockSingleField ws, NR_HELOC_AMOUNT_OPTION
            LockSingleField ws, NR_AMOUNT
        End If
    End If

    ' ---- 3. Apply split-line locks per mode ----
    ApplySplitLineLocks ws, splitLockMode

    ' Loan Payment Post / EditNext: pre-populate the extra-principal slot.
    ' The Split Line Entries carry LineType=Calculated for P/I and =Fixed for Escrow,
    ' so an additional line is the natural way to enter extra principal.  The
    ' user enters the amount and raises the transaction total to match
    ' (validated at post time); the amount that posts is the total, so a
    ' blank slot changes nothing.  Only Edit Next moves the cursor to the
    ' slot; a grid double-click (Post) leaves the selection where it is.
    ' Idempotent: an existing slot is reused, never duplicated.  A HELOC in
    ' its repayment period gets the same slot (the banner names it).
    If (srcType = "Loan Payment" Or helocRepay) And _
       (mode = "Post" Or mode = "EditNext") Then
        AddExtraPrincipalLine ws, (mode = "EditNext")
    End If

    ' ---- 4. Button visibility for the mode ----
    ApplyModeButtonVisibility ws, mode

Cleanup:
    On Error GoTo 0
    modFinance.ReprotectSheet ws
    SetEventsTo "ReRenderEditor", entryEvents
    Exit Sub

RenderFail:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "ReRenderEditor error: " & errNum & " - " & errDesc
    Resume Cleanup
End Sub

' ------------------------------------------------------------
' ScheduledOccurrenceDate - the date a schedule's next occurrence is due:
' a saved one-time date, else the series' Next Due Date. Empty when the
' schedule is not found.
' ------------------------------------------------------------
Private Function ScheduledOccurrenceDate(ByVal schedID As String) As Variant
    Dim tbl As ListObject
    Dim r As Long

    ScheduledOccurrenceDate = Empty
    If Len(schedID) = 0 Then Exit Function
    Set tbl = modFinance.GetTable(modFinance.TBL_SCHEDULED)
    If tbl Is Nothing Then Exit Function
    r = modFinance.FindTableRow(tbl, "ScheduleID", schedID)
    If r = 0 Then Exit Function
    ScheduledOccurrenceDate = EffectiveSchedDueDate(tbl.ListRows(r).Range, tbl)
End Function

' ------------------------------------------------------------
' UnlockAllEditorFields - unlocks all editor fields (lock state and
' active style, via SetRangeLocked).
' Used by ReRenderEditor (before per-mode locks apply) and ClearSchedulerForm.
' ------------------------------------------------------------
Private Sub UnlockAllEditorFields(ws As Worksheet)
    ' Unlocks every editor field for input.  SetRangeLocked applies
    ' the field's active style and unlocked state together (toggle
    ' cells such as IsAutoPay receive the unlocked state only).
    ' NR_DEBT_PLAN_AMT is reference-only display, intentionally
    ' excluded from the flds array (always locked, never touched).
    Dim flds As Variant
    flds = Array(NR_SOURCE_TYPE, NR_ACCOUNT, NR_FREQUENCY, NR_NEXT_DUE, _
                 NR_PAYEE, NR_AMOUNT, NR_MEMO, NR_CATEGORY, NR_IS_AUTOPAY, _
                 NR_DEST_ACCOUNT, NR_CC_ACCOUNT, NR_CC_AMOUNT_OPTION, _
                 NR_LOAN_ACCOUNT, NR_HELOC_AMOUNT_OPTION)
    Dim i As Long
    For i = LBound(flds) To UBound(flds)
        modFinance.SetRangeLocked ws, CStr(flds(i)), False
    Next i
End Sub

' ------------------------------------------------------------
' ApplySplitLineLocks - lock/unlock the Split Line Entries per mode.
' Sets lock state and locked/active appearance per data row through
' the style registry (stride-aware - spacer rows between data rows
' are never touched).
'
' mode values:
'   "AllLocked"              all 8 lines fully locked
'   "AllUnlocked"            all 8 lines fully unlocked
'   "LoanExtraPrincipalOnly" populated P/I/Escrow lines locked;
'                            the FIRST line that is either empty OR carries
'                            Desc="Extra Principal Payment" is the
'                            extra-principal slot: its Amount stays unlocked,
'                            its Description and Category locked (the code
'                            fills them, and the extra always posts as loan
'                            principal); all subsequent unpopulated lines
'                            locked. The Desc="Extra Principal Payment" check
'                            ensures an existing slot from a prior ModeEditNext
'                            session stays editable across mode toggles (the
'                            slot persists; the user can edit its amount).
'
' The three split columns (Desc, Cat, Amt) get matching lock + style state,
' except the extra-principal slot's Amount.
' Defensive: each cell write is wrapped against transient runtime error 50290.
' ------------------------------------------------------------
Private Sub ApplySplitLineLocks(ws As Worksheet, ByVal mode As String)
    Dim rngDesc As Range, rngCat As Range, rngAmt As Range
    On Error Resume Next
    Set rngDesc = ws.Range(NR_SPLIT_DESC)
    Set rngCat = ws.Range(NR_SPLIT_CAT)
    Set rngAmt = ws.Range(NR_SPLIT_AMT)
    On Error GoTo 0
    If rngDesc Is Nothing Or rngCat Is Nothing Or rngAmt Is Nothing Then Exit Sub

    Dim i As Long, sr As Long, shouldLock As Boolean, isPopulated As Boolean
    Dim isExtraPrincipal As Boolean, isSlot As Boolean
    Dim extraPrincipalSlotAssigned As Boolean
    extraPrincipalSlotAssigned = False

    For i = 1 To MAX_SPLIT_LINES
        sr = SplitRangeRow(i)
        isPopulated = (Trim(Nz(rngCat.Cells(sr, 1).Value, "")) <> "")
        isExtraPrincipal = (Trim(Nz(rngDesc.Cells(sr, 1).Value, "")) = "Extra Principal Payment")
        isSlot = False

        Select Case mode
            Case "AllLocked"
                shouldLock = True
            Case "AllUnlocked"
                shouldLock = False
            Case "LoanExtraPrincipalOnly"
                If isExtraPrincipal Then
                    ' Existing extra-principal slot - its amount stays
                    ' editable across mode toggles regardless of category.
                    shouldLock = False
                    isSlot = True
                    extraPrincipalSlotAssigned = True
                ElseIf isPopulated Then
                    ' P/I/Escrow populated line - locked.
                    shouldLock = True
                ElseIf Not extraPrincipalSlotAssigned Then
                    ' First empty slot becomes the extra-principal slot.
                    shouldLock = False
                    isSlot = True
                    extraPrincipalSlotAssigned = True
                Else
                    ' Subsequent empty slot - locked.
                    shouldLock = True
                End If
            Case Else
                shouldLock = True
        End Select

        ' Lock state and locked/active appearance in one call per
        ' line cell, through the style registry.  Desc and Cat line
        ' cells are MERGED pairs; the registry call routes merged
        ' cells through MergeArea (a partial-merge write raised 1004
        ' and caused the Edit Series lock gap).  The guard below is
        ' retained against transient error 50290 only.
        ' The extra-principal slot: only its Amount is typed.
        On Error Resume Next
        modTheme.ApplyInputStateToRange rngDesc.Cells(sr, 1), Not (shouldLock Or isSlot), _
                                        modTheme.CardForField(NR_SPLIT_DESC)
        modTheme.ApplyInputStateToRange rngCat.Cells(sr, 1), Not (shouldLock Or isSlot), _
                                        modTheme.CardForField(NR_SPLIT_CAT)
        modTheme.ApplyInputStateToRange rngAmt.Cells(sr, 1), Not shouldLock, _
                                        modTheme.CardForField(NR_SPLIT_AMT)
        On Error GoTo 0
    Next i
End Sub

' ------------------------------------------------------------
' LockSingleField - locks one named editor field (lock state and
' card-matched lock style, via SetRangeLocked).
' ------------------------------------------------------------
Private Sub LockSingleField(ws As Worksheet, ByVal fieldName As String)
    ' Locks one editor field.  SetRangeLocked applies the card's lock
    ' style and locked state together.
    modFinance.SetRangeLocked ws, fieldName, True
End Sub

' ------------------------------------------------------------
' ApplyModeButtonVisibility - shows the buttons the mode uses and hides the
' rest: Create New and Post All Due while the editor is closed, the five
' mode buttons while a loaded transaction is open, Save and Cancel whenever
' the editor is open.
' ------------------------------------------------------------
Private Sub ApplyModeButtonVisibility(ws As Worksheet, ByVal mode As String)
    Dim editorClosed As Boolean
    editorClosed = (mode = "")
    Dim newScheduleMode As Boolean
    newScheduleMode = (mode = "NewSchedule")

    ' Above-grid buttons: visible only when editor is closed
    SetShapeVisible ws, "btnTSNewScheduled", editorClosed
    SetShapeVisible ws, "btnTSPostAllDue", editorClosed

    ' Five mode-selector buttons: visible only when editor open AND not in NewSchedule mode.
    ' A mode's button may have a tab-shaped twin, named as the button with "On"
    ' added and carrying no macro: while that mode is in use its tab shows in
    ' place of its button, so the mode reads as part of the form below it. A
    ' mode with no twin keeps its button.
    Dim modeButtonsVisible As Boolean
    modeButtonsVisible = (Not editorClosed) And (Not newScheduleMode)
    Dim modeNames As Variant, buttonNames As Variant
    Dim k As Long
    Dim inUse As Boolean, hasTab As Boolean
    modeNames = Array("Post", "EditNext", "EditSeries", "SkipNext", "DeleteScheduled")
    buttonNames = Array("btnTSModePost", "btnTSModeEditNext", "btnTSModeEditSeries", _
                        "btnTSModeSkipNext", "btnTSModeDelete")
    For k = 0 To 4
        inUse = modeButtonsVisible And (mode = modeNames(k))
        hasTab = ShapeExists(ws, buttonNames(k) & "On")
        If hasTab Then SetShapeVisible ws, buttonNames(k) & "On", inUse
        SetShapeVisible ws, CStr(buttonNames(k)), modeButtonsVisible And Not (inUse And hasTab)
    Next k

    ' Save / Cancel: visible whenever editor open
    SetShapeVisible ws, "btnTSSave", Not editorClosed
    SetShapeVisible ws, "btnTSClear", Not editorClosed

    ' btnTSSplitToggle visibility is per source type, managed by
    ' ToggleSchedulerSourceType - not touched here.

    ' The entry form's shared rows are hidden while the editor is closed,
    ' so an idle sheet shows the grid alone; the type-specific sections
    ' stay governed by the source-type toggle. Every caller holds the
    ' sheet unprotected at this point.
    SetEntryFormVisible ws, Not editorClosed
End Sub

' True when the sheet has a shape of that name (the shapes are asked; no
' error is trapped).
Private Function ShapeExists(ws As Worksheet, ByVal shapeName As String) As Boolean
    Dim shp As Shape
    For Each shp In ws.Shapes
        If StrComp(shp.Name, shapeName, vbTextCompare) = 0 Then
            ShapeExists = True
            Exit Function
        End If
    Next shp
End Function

' ------------------------------------------------------------
' SetEntryFormVisible - shows or hides the entry form's shared rows
' (the fields every source type uses, plus the Save and Clear row).
' The range name is a union of two row blocks; each area is handled
' on its own. A missing name raises, as every range-name miss does.
' ------------------------------------------------------------
Private Sub SetEntryFormVisible(ws As Worksheet, ByVal visible As Boolean)
    Dim formRows As Range
    Set formRows = ws.Range(NR_FORM_BASE)
    Dim area As Range
    For Each area In formRows.Areas
        area.EntireRow.Hidden = Not visible
    Next area
End Sub

Private Sub SetShapeVisible(ws As Worksheet, ByVal shapeName As String, ByVal visible As Boolean)
    On Error Resume Next
    ws.Shapes(shapeName).visible = visible
    On Error GoTo 0
End Sub

' ------------------------------------------------------------
' ValidateSchedulerForPost - validate the editor for a single-occurrence
' save (Post or EditNext), non-loan source types.  Read-only; shows an
' explanatory MsgBox and returns False when the save must be blocked.
'   - Split schedule: every populated line needs a valid category; lines
'     must balance the amount; at least one line required.
'   - Non-split schedule: a valid single category is required.
'   - Conversion guard (series is split but editor toggled to non-split):
'       PostMode  -> ALLOWED (posts one simple occurrence; series unchanged);
'                    falls through to the non-split branch (category required).
'       EditNext  -> BLOCKED (no per-occurrence non-split storage); the user
'                    is pointed to Post mode or Edit Series.
' ------------------------------------------------------------
Private Function ValidateSchedulerForPost(ws As Worksheet, ByVal srcType As String, _
                                          ByVal schedID As String, _
                                          ByVal isPostMode As Boolean) As Boolean
    ValidateSchedulerForPost = False   ' default blocked

    ' Transfer / CC Payment don't use the category-or-split surface here.
    ' HELOC Payment is exempt too: its split is system-shaped (a locked interest
    ' line + a principal slot), and Post and Edit Next check its lines against
    ' the Amount and the balance themselves.
    If srcType = "Transfer" Or srcType = "Credit Card Payment" _
       Or srcType = "HELOC Payment" Then
        ValidateSchedulerForPost = True
        Exit Function
    End If
    ' Conversion guard: series is split but editor toggled to non-split.
    If Not mSplitMode And HasSplitTemplate(schedID) Then
        If Not isPostMode Then
            MsgBox "This is a split scheduled transaction. Edit Next Occurrence can only " & _
                   "adjust the split lines for one occurrence." & vbCrLf & vbCrLf & _
                   "To post a single non-split occurrence now, click Post Transaction." & vbCrLf & _
                   "To change all future occurrences, click Edit Entire Series.", _
                   vbExclamation, "Use Post Transaction or Edit Entire Series"
            Exit Function
        End If
        ' PostMode: allowed - fall through to the non-split branch below,
        ' which still requires a valid category.
    End If

    If mSplitMode Then
        Dim rngCat As Range, rngAmt As Range
        Set rngCat = ws.Range(NR_SPLIT_CAT)
        Set rngAmt = ws.Range(NR_SPLIT_AMT)

        Dim i As Long, sr As Long, anyPopulated As Boolean
        Dim svAmt As Double, svCat As String
        anyPopulated = False
        For i = 1 To MAX_SPLIT_LINES
            sr = SplitRangeRow(i)
            svAmt = CDbl(Nz(rngAmt.Cells(sr, 1).Value, 0))
            svCat = Trim(Nz(rngCat.Cells(sr, 1).Value, ""))
            If svAmt <> 0 Or svCat <> "" Then
                anyPopulated = True
                If svAmt <> 0 Then
                    If svCat = "" Or GetCategoryIDByName(svCat) = "" Then
                        MsgBox "Please select a valid category for every split line that has an amount.", _
                               vbExclamation, "Invalid Split Line"
                        Exit Function
                    End If
                End If
            End If
        Next i

        If Not anyPopulated Then
            MsgBox "This is a split transaction but no split lines are entered." & vbCrLf & vbCrLf & _
                   "Enter at least one split line, or click Edit Entire Series to convert this to a " & _
                   "single-category (non-split) transaction.", _
                   vbExclamation, "No Split Lines"
            Exit Function
        End If

        Dim splitDiff As Double
        ' Compared in whole cents: a raw difference of two cent amounts
        ' can fall a hair under one cent.
        splitDiff = modFinance.AsMoney(CDbl(Nz(ws.Range(NR_SPLIT_DIFF).Value, 0)))
        If splitDiff <> 0 Then
            MsgBox "Split lines must balance to the transaction amount." & vbCrLf & _
                   "Difference: " & Format(splitDiff, "#,##0.00") & vbCrLf & _
                   "Adjust split line amounts or the transaction Amount.", _
                   vbExclamation, "Splits Out of Balance"
            Exit Function
        End If

        ValidateSchedulerForPost = True
    Else
        Dim catName As String
        catName = Trim(Nz(ws.Range(NR_CATEGORY).Value, ""))
        If catName = "" Or catName = "(Split)" Or GetCategoryIDByName(catName) = "" Then
            MsgBox "Please select a valid category.", vbExclamation, "Category Required"
            Exit Function
        End If
        ValidateSchedulerForPost = True
    End If
End Function

' ------------------------------------------------------------
' tbl_NextOnceSplits CRUD - per-occurrence split override storage.
' Presence of rows for a ScheduleID = "split override active".  Rows are
' written by EditNext, read at the deferred post (AutoPost), and cleared
' after any successful post (and on Delete).
' ------------------------------------------------------------
Private Function GetNextOnceSplitsTable() As ListObject
    On Error Resume Next
    Set GetNextOnceSplitsTable = ThisWorkbook.Worksheets(SH_NEXTONCE_SPLITS) _
                                  .ListObjects(TBL_NEXTONCE_SPLITS)
    On Error GoTo 0
End Function

Private Function HasNextOnceSplits(ByVal scheduleID As String) As Boolean
    HasNextOnceSplits = False
    Dim tbl As ListObject
    Set tbl = GetNextOnceSplitsTable()
    If tbl Is Nothing Then Exit Function
    Dim cSched As Long, i As Long
    cSched = tbl.ListColumns("ScheduleID").Index
    For i = 1 To tbl.ListRows.count
        If Nz(tbl.ListRows(i).Range.Cells(1, cSched).Value, "") = scheduleID Then
            HasNextOnceSplits = True
            Exit Function
        End If
    Next i
End Function

Private Sub ClearNextOnceSplits(ByVal scheduleID As String)
    Dim tbl As ListObject
    Set tbl = GetNextOnceSplitsTable()
    If tbl Is Nothing Then Exit Sub
    Dim cSched As Long, i As Long
    cSched = tbl.ListColumns("ScheduleID").Index
    For i = tbl.ListRows.count To 1 Step -1
        If Nz(tbl.ListRows(i).Range.Cells(1, cSched).Value, "") = scheduleID Then
            tbl.ListRows(i).Delete
        End If
    Next i
End Sub

Private Sub WriteNextOnceSplits(ByVal scheduleID As String, splitItems As Collection)
    ClearNextOnceSplits scheduleID
    If splitItems Is Nothing Then Exit Sub
    If splitItems.count = 0 Then Exit Sub

    Dim tbl As ListObject
    Set tbl = GetNextOnceSplitsTable()
    If tbl Is Nothing Then Exit Sub

    Dim i As Long
    For i = 1 To splitItems.count
        Dim item As Object
        Set item = splitItems(i)
        Dim r As ListRow
        Set r = tbl.ListRows.Add
        r.Range.Cells(1, tbl.ListColumns("ScheduleID").Index).Value = scheduleID
        r.Range.Cells(1, tbl.ListColumns("CategoryID").Index).Value = item("CategoryID")
        r.Range.Cells(1, tbl.ListColumns("Description").Index).Value = item("Description")
        r.Range.Cells(1, tbl.ListColumns("FixedAmount").Index).Value = modFinance.AsMoney(CDbl(item("Amount")))
        r.Range.Cells(1, tbl.ListColumns("SortOrder").Index).Value = i
    Next i
End Sub

' Returns a Collection of Dictionaries (CategoryID / Description / Amount),
' the same shape ReadSplitEditorLines + PostSplitFromSchedule expect.
Private Function ReadNextOnceSplits(ByVal scheduleID As String) As Collection
    Dim result As Collection
    Set result = New Collection

    Dim tbl As ListObject
    Set tbl = GetNextOnceSplitsTable()
    If tbl Is Nothing Then
        Set ReadNextOnceSplits = result
        Exit Function
    End If

    Dim cSched As Long, cCat As Long, cDesc As Long, cAmt As Long, cSort As Long, i As Long
    cSched = tbl.ListColumns("ScheduleID").Index
    cCat = tbl.ListColumns("CategoryID").Index
    cDesc = tbl.ListColumns("Description").Index
    cAmt = tbl.ListColumns("FixedAmount").Index
    cSort = tbl.ListColumns("SortOrder").Index

    ' Collect matching rows keyed by SortOrder for a stable order
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    For i = 1 To tbl.ListRows.count
        If Nz(tbl.ListRows(i).Range.Cells(1, cSched).Value, "") = scheduleID Then
            Dim key As String
            key = Format(Nz(tbl.ListRows(i).Range.Cells(1, cSort).Value, 99), "000") & _
                  "-" & Format(i, "000")
            dict(key) = i
        End If
    Next i
    If dict.count = 0 Then
        Set ReadNextOnceSplits = result
        Exit Function
    End If

    Dim keys As Variant
    keys = dict.keys
    Dim a As Long, b As Long, tmp As Variant
    For a = LBound(keys) To UBound(keys) - 1
        For b = a + 1 To UBound(keys)
            If keys(b) < keys(a) Then
                tmp = keys(a): keys(a) = keys(b): keys(b) = tmp
            End If
        Next b
    Next a

    For a = LBound(keys) To UBound(keys)
        Dim tblRow As Long
        tblRow = dict(keys(a))
        Dim item As Object
        Set item = CreateObject("Scripting.Dictionary")
        item("CategoryID") = Nz(tbl.ListRows(tblRow).Range.Cells(1, cCat).Value, "")
        item("Description") = Nz(tbl.ListRows(tblRow).Range.Cells(1, cDesc).Value, "")
        item("Amount") = CDbl(Nz(tbl.ListRows(tblRow).Range.Cells(1, cAmt).Value, 0))
        result.Add item
    Next a

    Set ReadNextOnceSplits = result
End Function

' Load a pending override into the editor cells (parallels LoadSplitTemplate).
Private Sub LoadNextOnceSplits(ws As Worksheet, ByVal scheduleID As String)
    ClearSplitEditor ws
    Dim items As Collection
    Set items = ReadNextOnceSplits(scheduleID)
    If items.count = 0 Then Exit Sub

    Dim rngDesc As Range, rngCat As Range, rngAmt As Range
    Set rngDesc = ws.Range(NR_SPLIT_DESC)
    Set rngCat = ws.Range(NR_SPLIT_CAT)
    Set rngAmt = ws.Range(NR_SPLIT_AMT)

    ' Stored lines carry the absolute direction; the form shows them
    ' relative to the transaction type already written to the form.
    Dim dirSign As Double
    dirSign = TypeSign(Nz(ws.Range(NR_SOURCE_TYPE).Value, ""))

    Dim i As Long, sr As Long, cID As String
    For i = 1 To items.count
        If i > MAX_SPLIT_LINES Then Exit For
        sr = SplitRangeRow(i)
        rngDesc.Cells(sr, 1).Value = items(i)("Description")
        cID = items(i)("CategoryID")
        If cID <> "" Then rngCat.Cells(sr, 1).Value = GetCategoryName(cID)
        rngAmt.Cells(sr, 1).Value = CDbl(items(i)("Amount")) * dirSign
    Next i
End Sub

' ============================================================
' SAVE DISPATCH - per-mode Save handlers
' ============================================================

' ------------------------------------------------------------
' SaveDispatch_Post - Apply editor edits as one-time override, then post.
' Reuses existing NextOnce* mechanism: write editor values to NextOnce*
' columns, set NextOnceActive=TRUE, call PostSingleScheduled.
' PostSingleScheduled consumes the override and clears NextOnce* on success.
' ------------------------------------------------------------
Private Sub SaveDispatch_Post(ws As Worksheet)
    Dim schedID As String
    schedID = Nz(ws.Range(NR_SELECTED_ID).Value, "")
    If schedID = "" Then
        MsgBox "No transaction is loaded. Double-click a grid row, or click '+Create New'.", vbExclamation, "Save": Exit Sub
    End If

    Dim srcType As String
    srcType = Trim(Nz(ws.Range(NR_SOURCE_TYPE).Value, ""))
    If FormAmountsNotNumbers(ws, "Post") Then Exit Sub
    If RefuseNegativeAmount(ws, srcType) Then Exit Sub
    ' An emptied Account would post from the series' account unseen
    If Trim$(CStr(Nz(ws.Range(NR_ACCOUNT).Value, ""))) = "" Then
        MsgBox "Please select an account.", vbExclamation, "Post": Exit Sub
    End If

    Dim payee As String, amt As Variant
    payee = Trim(Nz(ws.Range(NR_PAYEE).Value, ""))
    amt = ws.Range(NR_AMOUNT).Value

    ' A HELOC in its repayment period posts like a loan payment: the Amount
    ' posts, the split lines must balance to it, and extra principal is
    ' limited to the balance.
    Dim helocRepay As Boolean
    helocRepay = IsRepaymentHELOCForm(ws)
    ' A HELOC in its draw period posts what its Payment Option pays.
    Dim helocDraw As Boolean, drawHelocID As String
    helocDraw = IsDrawHELOCForm(ws)
    drawHelocID = ""

    ' A loan, or a HELOC in its repayment period, with no payment left on
    ' its schedule: handled before the form's checks, which assume a row.
    If srcType = "Loan Payment" Or helocRepay Then
        If PostFromEmptySchedule(ws, schedID, payee, helocRepay) Then Exit Sub
    End If

    ' A HELOC in its draw period: its figures are worked out again on today's
    ' balance (an entry in the register may have changed it since the form
    ' was loaded), and one that owes nothing (0.00 or a credit) takes no
    ' payment, whatever the Amount.
    If helocDraw Then
        drawHelocID = GetAccountIDByName(Trim(Nz(ws.Range(NR_HELOC_ACCOUNT).Value, "")))
        modFinance.UnprotectSheet ws
        ShowDrawHELOCPayment ws
        modFinance.ReprotectSheet ws
        If Not LoanStillOwes(drawHelocID) Then
            MsgBox DrawHELOCNothingToPayText(drawHelocID), vbExclamation, "Post"
            Exit Sub
        End If
        amt = ws.Range(NR_AMOUNT).Value
    End If

    ' Nothing posts for a blank or zero amount: a zero one-time amount is
    ' shown in the grid and the form but is never posted. A card payment, or
    ' a HELOC payment in its draw period, with nothing to pay is never
    ' advanced either: the occurrence stays due until the user posts a typed
    ' amount or skips it.
    If Not IsNumeric(amt) Then
        MsgBox "Please enter a transaction amount.", vbExclamation, "Post"
        Exit Sub
    End If
    If CDbl(amt) = 0 Then
        Dim balanceDriven As Boolean, owedNow As Double
        balanceDriven = (srcType = "Credit Card Payment") Or helocDraw
        If balanceDriven Then
            ' (A HELOC that owes nothing was answered above.)
            owedNow = FormLinkedAccountBalance(ws, srcType)
            If owedNow < 0 Then
                MsgBox "Nothing to pay: the balance is a credit of " & modFinance.FormatMoney(-owedNow) & _
                       ". Type the amount if a payment is due, or click Skip This Occurrence and then Save.", _
                       vbExclamation, "Post"
            ElseIf owedNow = 0 Then
                MsgBox "Nothing to pay: the balance is 0.00. Type the amount if a payment " & _
                       "is due, or click Skip This Occurrence and then Save.", vbExclamation, "Post"
            Else
                MsgBox "Nothing to pay: the amount is 0.00 while the balance is " & _
                       modFinance.FormatMoney(owedNow) & ". Type the amount if a payment " & _
                       "is due, or click Skip This Occurrence and then Save.", vbExclamation, "Post"
            End If
        Else
            MsgBox ZeroAmountText(srcType), vbExclamation, "Post"
        End If
        Exit Sub
    End If

    ' The entry is dated with the form's Next Due Date: the occurrence's due
    ' date unless the user changed it.
    If Not IsDate(ws.Range(NR_NEXT_DUE).Value) Then
        MsgBox "Please enter a valid next due date.", vbExclamation, "Post"
        Exit Sub
    End If
    Dim postOn As Date
    postOn = CDate(ws.Range(NR_NEXT_DUE).Value)

    ' A HELOC in its draw period pays no more than it owes with interest:
    ' Post refuses a larger Custom amount (Edit Next Occurrence and Edit Entire
    ' Series keep one, and the post then pays what it owes).
    If helocDraw Then
        If DrawHELOCAmountRefused(ws, drawHelocID) Then Exit Sub
    End If

    ' --- Validate (read-only - no writes) ---
    If srcType = "Loan Payment" Or helocRepay Then
        If mSplitMode Then
            ' Compared in whole cents: a raw difference of two cent amounts
            ' can fall a hair under one cent.
            Dim sdLoan As Double
            sdLoan = modFinance.AsMoney(CDbl(Nz(ws.Range(NR_SPLIT_DIFF).Value, 0)))
            If sdLoan <> 0 Then
                MsgBox "Split lines must balance to the transaction amount before posting." & vbCrLf & _
                       "Difference: " & Format(sdLoan, "#,##0.00"), _
                       vbExclamation, "Splits Out of Balance"
                Exit Sub
            End If
        End If
        ' Extra principal may pay a loan off but never past zero. The Amount
        ' is what posts (it becomes the one-time override), so it is the
        ' figure checked, for a HELOC as for a loan.
        If IsNumeric(ws.Range(NR_AMOUNT).Value) Then
            Dim postExtra As Double, postLimit As Double
            If LoanExtraExceedsBalance(schedID, CDbl(ws.Range(NR_AMOUNT).Value), _
                                       postExtra, postLimit) Then
                MsgBox modAmortization.ExtraPrincipalRefusalText(postExtra, postLimit), _
                       vbExclamation, "Post"
                Exit Sub
            ElseIf postExtra < 0 Then
                ' An Amount below the payment would post the full payment
                ' anyway; a negative extra line is how it gets there.
                MsgBox "Extra Principal Payment can't be negative.", vbExclamation, "Post"
                Exit Sub
            End If
        End If
    Else
        ' isPostMode = True: a split series toggled to non-split is allowed here
        ' (posts one simple occurrence; series template untouched).
        If Not ValidateSchedulerForPost(ws, srcType, schedID, True) Then Exit Sub
    End If

    ' A date moved into the period the last Periodic Rollover archived is
    ' asked about.
    If SchedDateChanged(schedID, False, True, postOn) Then
        If Not modRollover.ArchivedDateConfirmed(postOn, "Post") Then Exit Sub
    End If

    ' --- Confirm ---
    Dim confMsg As String
    confMsg = "Post '" & payee & "' for " & Format(CDbl(Nz(amt, 0)), "#,##0.00") & _
              ", dated " & modFinance.FormatDateShort(postOn) & "?" & vbCrLf & _
              "To use another date, click No and change the Next Due Date on the form first."
    If MsgBox(confMsg, vbYesNo + vbQuestion, "Confirm Post") = vbNo Then Exit Sub

    ' --- Post the EDITOR's current state for this single occurrence ---
    ' Top-level fields ride the NextOnce* override; split lines are read live
    ' from the editor by PostSplitFromSchedule (when mSplitMode).  If the user
    ' toggled split off, PostSingleScheduled routes to a simple post using the
    ' editor's category + amount.  tbl_SplitTemplates is NEVER modified here.
    ' Recalculation is paused while the post writes, as in every other save;
    ' the poster works out the balances it reads itself.
    Dim result As String
    modFinance.BeginBatch
    ApplyEditorAsNextOnce ws, schedID
    On Error Resume Next
    result = PostSingleScheduled(schedID, "EDIT_NEXT", postOn)
    On Error GoTo 0
    modFinance.EndBatch

    ' A HELOC payment refused for a zero amount gets the nothing-to-pay
    ' message only when the HELOC owes nothing; otherwise it gets the post
    ' error message below.
    Dim helocOwedNothing As Boolean
    helocOwedNothing = False
    If result = "ZERO_AMOUNT" And srcType = "HELOC Payment" Then
        helocOwedNothing = Not LoanStillOwes(GetScheduleLinkedDebtID(schedID))
    End If

    ' A post made here is not an AutoPay post: today's AutoPay reminder for
    ' this schedule, which the post would otherwise raise, is dismissed
    If result = "SUCCESS" Or result = "ENDED" Then DismissOwnPostAutoPayReminder schedID

    If result = "SUCCESS" Then
        Dim payoffNote As String
        payoffNote = TakePayoffNote()
        ResetSchedulerForm
        modCashFlow.RefreshCashFlowForecast
        modFinance.UnprotectSheet ws
        If payoffNote <> "" Then
            ShowSchedulerMode ws, "Posted:  " & payee & ".  " & payoffNote, modFinance.SEV_SUCCESS
        Else
            ShowSchedulerMode ws, "Posted:  " & payee, modFinance.SEV_SUCCESS
        End If
        modFinance.ReprotectSheet ws
    ElseIf result = "ENDED" Then
        ShowPaidOffSchedule ws, payee, TakePayoffNote()
    ElseIf helocOwedNothing Then
        ' A draw-period HELOC found owing nothing as it posted
        ClearNextOnceOverride schedID
        ClearNextOnceSplits schedID
        MsgBox DrawHELOCNothingToPayText(GetScheduleLinkedDebtID(schedID)), vbExclamation, "Post"
    ElseIf result = "NO_ROW" Then
        ClearNextOnceOverride schedID
        ClearNextOnceSplits schedID
        MsgBox LoanNoRowText(GetScheduleLinkedDebtID(schedID)), vbExclamation, "Post"
    ElseIf result = "CLOSED" Then
        ' The accounts this post would have used are named before the
        ' one-time change written for it is taken back
        Dim closedProblem As String
        closedProblem = ScheduleAccountProblem(schedID)
        ClearNextOnceOverride schedID
        ClearNextOnceSplits schedID
        If closedProblem = "" Then closedProblem = "one of its accounts is closed"
        MsgBox "This can't be posted because " & closedProblem & ". Change its account with " & _
               "Edit Entire Series, or remove it with Delete All Occurrences.", vbExclamation, "Post"
    ElseIf result = "PARTIAL" Then
        ' Entries are in the register. The warning comes first; then the
        ' form closes and the grid is redrawn, so that it shows whether the
        ' occurrence is still due.
        Dim postDetail As String
        postDetail = PostErrorDetail("take")
        If postDetail <> "" Then postDetail = " (" & postDetail & ")"
        ClearNextOnceOverride schedID
        ClearNextOnceSplits schedID
        Debug.Print "PostSingleScheduled returned: " & result
        MsgBox "This payment was entered in the register, but an unexpected error" & postDetail & _
               " stopped the rest of the post. Check the register before posting it again; if the grid " & _
               "still shows it due, use Skip This Occurrence (then Save) instead.", vbCritical, "Post Error"
        ResetSchedulerForm
        modCashFlow.RefreshCashFlowForecast
    Else
        postDetail = PostErrorDetail("take")
        ClearNextOnceOverride schedID
        ClearNextOnceSplits schedID
        Debug.Print "PostSingleScheduled returned: " & result
        If postDetail <> "" Then
            MsgBox "This scheduled transaction couldn't be posted because of an unexpected error (" & _
                   postDetail & "). Please try again.", vbCritical, "Post Error"
        Else
            MsgBox "This scheduled transaction couldn't be posted. Please verify the fields and try again.", vbCritical, "Post Error"
        End If
    End If
End Sub

' ------------------------------------------------------------
' ZeroAmountText - what Post and Edit Next Occurrence say to an Amount of
' 0.00 (or none) that is typed, not worked out from a balance. A charge,
' credit or transfer is pointed to Skip This Occurrence, which is how an
' occurrence is left out; the skip takes effect at Save.
' ------------------------------------------------------------
Private Function ZeroAmountText(ByVal srcType As String) As String
    ZeroAmountText = "Please enter a transaction amount."
    Select Case srcType
        Case "Charge", "Credit", "Transfer"
            ZeroAmountText = ZeroAmountText & " To leave this occurrence out instead, click " & _
                             "Skip This Occurrence and then Save."
    End Select
End Function

' ------------------------------------------------------------
' DismissOwnPostAutoPayReminder - after Post on the form: an AutoPay
' schedule's Dashboard reminder "An AutoPay Scheduled Transaction was entered
' today" keys on the schedule's last posted date, which the form's post sets
' as well; that day's reminder for the schedule is dismissed, so it is not
' shown for a payment the user posted. A schedule without AutoPay has no
' such reminder and nothing is recorded.
' ------------------------------------------------------------
Private Sub DismissOwnPostAutoPayReminder(ByVal schedID As String)
    Dim tbl As ListObject
    Dim rowIdx As Long
    Dim todayDate As Date
    Dim errNum As Long, errDesc As String

    On Error GoTo DismissFail
    Set tbl = modFinance.GetTable(modFinance.TBL_SCHEDULED)
    If tbl Is Nothing Then Exit Sub
    rowIdx = modFinance.FindTableRow(tbl, "ScheduleID", schedID)
    If rowIdx = 0 Then Exit Sub
    If Not modFinance.IsYesOrTrue(tbl.DataBodyRange.Cells(rowIdx, _
            tbl.ListColumns("IsAutoPay").Index).Value) Then Exit Sub
    todayDate = CDate(ThisWorkbook.names("Config_TodayNonVol").RefersToRange.Value)
    modAlerts.RegisterDismiss "AUTOPAY-" & schedID & "-" & Format(todayDate, "yyyymmdd")
    Exit Sub

DismissFail:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "DismissOwnPostAutoPayReminder error: " & errNum & " - " & errDesc & _
                "; today's AutoPay reminder for " & schedID & " may still show."
End Sub

' ------------------------------------------------------------
' DrawHELOCNothingToPayText - Post's answer for a HELOC in its draw period
' that owes nothing (a zero balance or a credit): it takes no payment.
' ------------------------------------------------------------
Private Function DrawHELOCNothingToPayText(ByVal helocAcctID As String) As String
    Dim bal As Double
    bal = modFinance.AsMoney(modFinance.GetAccountBalance(helocAcctID))
    If bal < 0 Then
        DrawHELOCNothingToPayText = "Nothing to pay: the balance is a credit of " & _
            modFinance.FormatMoney(-bal) & ". Click Skip This Occurrence and then Save."
    Else
        DrawHELOCNothingToPayText = "Nothing to pay: the balance is 0.00. Click Skip This " & _
            "Occurrence and then Save."
    End If
End Function

' ------------------------------------------------------------
' DrawHELOCAmountRefused - Post of a HELOC payment in its draw period: True,
' after its message, when a Custom Amount is more than the HELOC owes with
' interest today (the other options never are). helocID is the HELOC,
' which owes something.
' ------------------------------------------------------------
Private Function DrawHELOCAmountRefused(ws As Worksheet, ByVal helocID As String) As Boolean
    Dim freqR As String
    Dim typedR As Double, owedWithInterest As Double
    DrawHELOCAmountRefused = False
    If Trim(Nz(ws.Range(NR_HELOC_AMOUNT_OPTION).Value, "")) <> HELOC_OPT_CUSTOM Then Exit Function
    If Not IsNumeric(ws.Range(NR_AMOUNT).Value) Then Exit Function
    typedR = modFinance.AsMoney(CDbl(Nz(ws.Range(NR_AMOUNT).Value, 0)))
    freqR = Trim(Nz(ws.Range(NR_FREQUENCY).Value, ""))
    If freqR = "" Then freqR = "Monthly"
    owedWithInterest = modFinance.AsMoney(modFinance.GetHELOCInterestPayment(helocID, freqR) + _
                                         modFinance.AsMoney(modFinance.GetAccountBalance(helocID)))
    If typedR <= owedWithInterest Then Exit Function
    MsgBox "The Amount (" & modFinance.FormatMoney(typedR) & ") is more than this HELOC owes with " & _
           "interest (" & modFinance.FormatMoney(owedWithInterest) & "). Reduce it to " & _
           modFinance.FormatMoney(owedWithInterest) & " or less, or choose Current Balance.", _
           vbExclamation, "Post"
    DrawHELOCAmountRefused = True
End Function

' ------------------------------------------------------------
' PostFromEmptySchedule - the form's Post for a loan, or a HELOC in its
' repayment period, whose schedule has no payment left. Returns False when
' the schedule has one (the ordinary post goes on). Otherwise: nothing owed
' ends the scheduled payment now, as the posting run does; anything owed
' gets the sentence that says how to pay it.
' ------------------------------------------------------------
Private Function PostFromEmptySchedule(ws As Worksheet, ByVal schedID As String, _
                                       ByVal payee As String, ByVal isHeloc As Boolean) As Boolean
    Dim loanID As String
    Dim note As String
    PostFromEmptySchedule = False
    loanID = GetScheduleLinkedDebtID(schedID)
    If loanID = "" Then Exit Function
    If Not modAmortization.GetNextAmortizationPayment(loanID) Is Nothing Then Exit Function

    PostFromEmptySchedule = True
    note = EndPaidOffSchedule(loanID, isHeloc)
    If note <> "" Then
        ShowPaidOffSchedule ws, payee, note
    ElseIf LoanStillOwes(loanID) Then
        Debug.Print "PostFromEmptySchedule: " & schedID & " - " & loanID & _
                    " has no unpaid amortization row and still owes; nothing posted."
        MsgBox LoanNoRowText(loanID), vbExclamation, "Post"
    Else
        Debug.Print "PostFromEmptySchedule: " & schedID & " - " & loanID & _
                    " has no unpaid amortization row and owes nothing, but its scheduled " & _
                    "payment did not end; nothing posted."
        MsgBox "This scheduled transaction couldn't be posted. Please verify the fields and try again.", _
               vbCritical, "Post Error"
    End If
End Function

' ------------------------------------------------------------
' ShowPaidOffSchedule - after the form's Post ended a paid-off loan's
' scheduled payment: the form closes, the grid and forecast are redrawn,
' and the banner carries the paid-off note.
' ------------------------------------------------------------
Private Sub ShowPaidOffSchedule(ws As Worksheet, ByVal payee As String, ByVal note As String)
    ResetSchedulerForm
    modCashFlow.RefreshCashFlowForecast
    modFinance.UnprotectSheet ws
    ShowSchedulerMode ws, payee & ":  " & note, modFinance.SEV_SUCCESS
    modFinance.ReprotectSheet ws
End Sub

' ------------------------------------------------------------
' SaveDispatch_EditNext - Write NextOnce override columns without posting.
' A transfer needs no payee: its NextOncePayee is the destination
' account's name.
' ------------------------------------------------------------
Private Sub SaveDispatch_EditNext(ws As Worksheet)
    Dim schedID As String
    schedID = Nz(ws.Range(NR_SELECTED_ID).Value, "")
    If schedID = "" Then
        MsgBox "No transaction is loaded. Double-click a grid row, or click '+Create New'.", vbExclamation, "Save": Exit Sub
    End If

    Dim srcType As String
    srcType = Trim(Nz(ws.Range(NR_SOURCE_TYPE).Value, ""))
    If FormAmountsNotNumbers(ws, "Save") Then Exit Sub
    If RefuseNegativeAmount(ws, srcType) Then Exit Sub
    ' An emptied Account would be saved as no change, the series' account
    ' posting unseen
    If Trim$(CStr(Nz(ws.Range(NR_ACCOUNT).Value, ""))) = "" Then
        MsgBox "Please select an account.", vbExclamation, "Save": Exit Sub
    End If

    If srcType <> "Transfer" Then
        If Trim(Nz(ws.Range(NR_PAYEE).Value, "")) = "" Then
            MsgBox "Please enter a payee.", vbExclamation, "Save": Exit Sub
        End If
    End If
    If Not IsDate(ws.Range(NR_NEXT_DUE).Value) Then
        MsgBox "Please enter a valid next due date.", vbExclamation, "Save": Exit Sub
    End If
    ' A typed amount is never zero: a 0.00 one-time amount would never post
    ' and would stay due at every open. (A card or HELOC payment follows its
    ' own rules, and a loan payment comes from its schedule.)
    Select Case srcType
        Case "Charge", "Credit", "Transfer"
            If CDbl(Nz(ws.Range(NR_AMOUNT).Value, 0)) = 0 Then
                MsgBox ZeroAmountText(srcType), vbExclamation, "Save": Exit Sub
            End If
    End Select

    ' --- Validate (read-only) ---
    ' A HELOC in its repayment period posts like a loan payment and is held
    ' to the same rules.
    Dim helocRepay As Boolean
    helocRepay = IsRepaymentHELOCForm(ws)
    If srcType = "Loan Payment" Or helocRepay Then
        If mSplitMode Then
            ' Compared in whole cents: a raw difference of two cent amounts
            ' can fall a hair under one cent.
            Dim sdLoan As Double
            sdLoan = modFinance.AsMoney(CDbl(Nz(ws.Range(NR_SPLIT_DIFF).Value, 0)))
            If sdLoan <> 0 Then
                MsgBox "Split lines must balance to the transaction amount before saving the override." & vbCrLf & _
                       "Difference: " & Format(sdLoan, "#,##0.00"), _
                       vbExclamation, "Splits Out of Balance"
                Exit Sub
            End If
        End If
        ' Extra principal may pay a loan off but never past zero.
        If IsNumeric(ws.Range(NR_AMOUNT).Value) Then
            Dim nextExtra As Double, nextLimit As Double
            If LoanExtraExceedsBalance(schedID, CDbl(ws.Range(NR_AMOUNT).Value), nextExtra, nextLimit) Then
                MsgBox modAmortization.ExtraPrincipalRefusalText(nextExtra, nextLimit), _
                       vbExclamation, "Save"
                Exit Sub
            ElseIf nextExtra < 0 Then
                MsgBox "Extra Principal Payment can't be negative.", vbExclamation, "Save"
                Exit Sub
            End If
        End If
    Else
        ' isPostMode = False: a split series toggled to non-split is blocked
        ' here (no per-occurrence non-split storage); the guard points the
        ' user to Post mode or Edit Series.
        If Not ValidateSchedulerForPost(ws, srcType, schedID, False) Then Exit Sub
    End If

    ' A HELOC in its draw period saves its Payment Option, worked out when the
    ' payment posts; a Custom one keeps its amount, any amount (one larger
    ' than the HELOC owes with interest pays what it owes, one below the
    ' interest is all interest), but it must be a number.
    If srcType = "HELOC Payment" And Not helocRepay Then
        If Trim(Nz(ws.Range(NR_HELOC_AMOUNT_OPTION).Value, "")) = HELOC_OPT_CUSTOM Then
            If Not IsNumeric(ws.Range(NR_AMOUNT).Value) Then
                MsgBox "Please enter a transaction amount.", vbExclamation, "Save": Exit Sub
            End If
        End If
    End If

    ' A date in the period the last Periodic Rollover archived is asked
    ' about when the next occurrence is moved to it.
    If SchedDateChanged(schedID, False, True, CDate(ws.Range(NR_NEXT_DUE).Value)) Then
        If Not modRollover.ArchivedDateConfirmed(CDate(ws.Range(NR_NEXT_DUE).Value), "Save") Then Exit Sub
    End If

    ' --- Write the per-occurrence override ---
    ' Top-level fields -> NextOnce* columns (ApplyEditorAsNextOnce).
    ' Split lines -> tbl_NextOnceSplits (consumed + cleared at the next post).
    ' tbl_SplitTemplates (the series) is NEVER modified.  A loan payment, and
    ' a HELOC in its repayment period, keep their extra-principal override in
    ' NextOnceAmount; the amortization row supplies the rest of the lines.
    If helocRepay Then
        ClearNextOnceSplits schedID
    ElseIf srcType <> "Loan Payment" Then
        ' (A transfer has no split lines.)
        If mSplitMode And srcType <> "Transfer" Then
            Dim splitItems As Collection
            Set splitItems = ReadSplitEditorLines(ws)
            WriteNextOnceSplits schedID, splitItems
        Else
            ClearNextOnceSplits schedID   ' no split override for a non-split next occurrence
        End If
    End If

    ApplyEditorAsNextOnce ws, schedID

    ResetSchedulerForm
    RefreshSchedulerGrid
    modCashFlow.RefreshCashFlowForecast

    modFinance.UnprotectSheet ws
    ShowSchedulerMode ws, "Next occurrence override saved.  Series unchanged.", modFinance.SEV_SUCCESS
    modFinance.ReprotectSheet ws
End Sub

' ------------------------------------------------------------
' SchedDateChanged - True when the Next Due Date on the form is new to the
' schedule: always for a new schedule; otherwise when it differs from the
' date stored (with nextOnly, the date the next occurrence posts on;
' otherwise the series' Next Due Date), or when that date cannot be read.
' ------------------------------------------------------------
Private Function SchedDateChanged(ByVal schedID As String, ByVal isNew As Boolean, _
                                  ByVal nextOnly As Boolean, ByVal formDate As Date) As Boolean
    Dim tbl As ListObject
    Dim r As Long
    Dim storedDue As Variant
    SchedDateChanged = True
    If isNew Or Len(schedID) = 0 Then Exit Function
    Set tbl = modFinance.GetTable(modFinance.TBL_SCHEDULED)
    If tbl Is Nothing Then Exit Function
    r = modFinance.FindTableRow(tbl, "ScheduleID", schedID)
    If r = 0 Then Exit Function
    If nextOnly Then
        storedDue = EffectiveSchedDueDate(tbl.ListRows(r).Range, tbl)
    Else
        storedDue = tbl.ListRows(r).Range.Cells(1, tbl.ListColumns("NextDueDate").Index).Value
    End If
    If IsDate(storedDue) Then SchedDateChanged = (Int(CDate(storedDue)) <> Int(formDate))
End Function

' ------------------------------------------------------------
' SaveDispatch_SkipNext - Advance NextDueDate by one Frequency period
' without posting (single-row).
' ------------------------------------------------------------
Private Sub SaveDispatch_SkipNext(ws As Worksheet)
    Dim schedID As String
    schedID = Nz(ws.Range(NR_SELECTED_ID).Value, "")
    If schedID = "" Then
        MsgBox "No transaction is loaded. Double-click a grid row, or click '+Create New'.", vbExclamation, "Save": Exit Sub
    End If

    Dim tbl As ListObject
    On Error Resume Next
    Set tbl = ThisWorkbook.Worksheets(modFinance.SH_SCHEDULED) _
              .ListObjects(modFinance.TBL_SCHEDULED)
    On Error GoTo 0
    If tbl Is Nothing Then Exit Sub

    Dim cSID As Long, cNextDue As Long, cFreq As Long, i As Long
    Dim cActive As Long, cLinked As Long, cDebtType As Long
    Dim rowIdx As Long
    cSID = tbl.ListColumns("ScheduleID").Index
    cNextDue = tbl.ListColumns("NextDueDate").Index
    cFreq = tbl.ListColumns("Frequency").Index
    cActive = tbl.ListColumns("IsActive").Index
    cLinked = tbl.ListColumns("LinkedDebtAccountID").Index
    cDebtType = tbl.ListColumns("DebtPaymentType").Index

    rowIdx = 0
    For i = 1 To tbl.ListRows.count
        If Nz(tbl.ListRows(i).Range.Cells(1, cSID).Value, "") = schedID Then
            rowIdx = i
            Exit For
        End If
    Next i
    If rowIdx = 0 Then
        Debug.Print "SaveDispatch_SkipNext: " & schedID & " not found; nothing skipped."
        Exit Sub
    End If

    Dim freq As String, isOnce As Boolean
    freq = Nz(tbl.ListRows(rowIdx).Range.Cells(1, cFreq).Value, "Monthly")
    ' An Only Once transaction has no next occurrence: skipping it ends it.
    isOnce = (modFinance.FrequencyStepKind(freq) = "Once")

    Dim skipMsg As String
    If isOnce Then
        skipMsg = "Skip this only-once transaction? It will be removed from the list."
    Else
        skipMsg = "Skip the next occurrence? This advances the due date without posting."
        skipMsg = skipMsg & " Any saved one-time override for this occurrence will be discarded."
        If Trim(Nz(ws.Range(NR_SOURCE_TYPE).Value, "")) = "Loan Payment" Then
            skipMsg = skipMsg & vbCrLf & vbCrLf & "After skipping, rebuild the loan's schedule to match " & _
                "the new payment date: open the loan in Account Manager, check its Loan Wizard checkbox ('Setup Loan Payments after Save' or 'Update Remaining Amortization and Payments'), click Save, then answer " & _
                "'Recalculate the loan from a new starting point' in the Loan Wizard."
        End If
    End If
    If MsgBox(skipMsg, vbYesNo + vbQuestion, "Confirm Skip") = vbNo Then Exit Sub

    modFinance.BeginBatch

    Dim nextDue As Date, anchorN As Long, movedTo As Date
    With tbl.ListRows(rowIdx).Range
        If isOnce Then
            .Cells(1, cActive).Value = False
        Else
            nextDue = CDate(.Cells(1, cNextDue).Value)
            ' A month-stepped series keeps its anchor day.
            anchorN = modFinance.FillScheduleAnchor(tbl.ListRows(rowIdx).Range, tbl)
            movedTo = modFinance.CalculateNextDueDate(nextDue, freq, anchorN)
            .Cells(1, cNextDue).Value = movedTo
            ' A card's or loan's own next due date follows its schedule, as
            ' after a post: the Loan Wizard and Account Manager read it.
            If modFinance.CellKey(.Cells(1, cLinked).Value) <> "" And _
               modFinance.CellKey(.Cells(1, cDebtType).Value) <> "" Then
                modFinance.SyncAccountNextDueDate modFinance.CellKey(.Cells(1, cLinked).Value), _
                    modFinance.CellKey(.Cells(1, cDebtType).Value), movedTo
            End If
        End If
    End With

    modFinance.EndBatch

    ' A skipped occurrence discards its per-occurrence override by
    ' definition - clear BOTH the top-level NextOnce fields and any split
    ' override, restoring symmetry with the Post path (which clears on
    ' consumption). Both helpers self-batch and no-op when nothing is set.
    ClearNextOnceOverride schedID
    ClearNextOnceSplits schedID

    ResetSchedulerForm
    RefreshSchedulerGrid
    modCashFlow.RefreshCashFlowForecast

    modFinance.UnprotectSheet ws
    If isOnce Then
        ShowSchedulerMode ws, "Skipped and removed from the list.", modFinance.SEV_SUCCESS
    Else
        ShowSchedulerMode ws, "Next occurrence skipped.", modFinance.SEV_SUCCESS
    End If
    modFinance.ReprotectSheet ws
End Sub

' ------------------------------------------------------------
' SaveDispatch_Delete - Delete the scheduled transaction + cascade delete
' tbl_SplitTemplates rows.
' ------------------------------------------------------------
Private Sub SaveDispatch_Delete(ws As Worksheet)
    Dim schedID As String
    schedID = Nz(ws.Range(NR_SELECTED_ID).Value, "")
    If schedID = "" Then
        MsgBox "No transaction is loaded. Double-click a grid row, or click '+Create New'.", vbExclamation, "Save": Exit Sub
    End If

    Dim delMsg As String
    delMsg = "Permanently delete all occurrences of this scheduled transaction? " & _
             "This cannot be undone."
    If Trim(Nz(ws.Range(NR_SOURCE_TYPE).Value, "")) = "Loan Payment" Then
        delMsg = delMsg & vbCrLf & vbCrLf & "To keep tracking this loan after deleting, open it in " & _
            "Account Manager, check its Loan Wizard checkbox ('Setup Loan Payments after Save' or 'Update Remaining Amortization and Payments'), click Save, then answer 'Recalculate the loan from a new starting point' in the " & _
            "Loan Wizard."
    End If
    If MsgBox(delMsg, vbYesNo + vbQuestion + vbDefaultButton2, "Confirm Delete") = vbNo Then Exit Sub

    Dim tbl As ListObject
    On Error Resume Next
    Set tbl = ThisWorkbook.Worksheets(modFinance.SH_SCHEDULED) _
              .ListObjects(modFinance.TBL_SCHEDULED)
    On Error GoTo 0
    If tbl Is Nothing Then Exit Sub

    modFinance.BeginBatch

    ' Cascade delete from tbl_SplitTemplates
    Dim tblSplit As ListObject
    On Error Resume Next
    Set tblSplit = ThisWorkbook.Worksheets(modFinance.SH_SPLIT_TEMPLATES) _
                   .ListObjects(modFinance.TBL_SPLIT_TEMPLATES)
    On Error GoTo 0

    If Not tblSplit Is Nothing Then
        Dim cSplitSched As Long, j As Long
        cSplitSched = tblSplit.ListColumns("ScheduleID").Index
        For j = tblSplit.ListRows.count To 1 Step -1
            If Nz(tblSplit.ListRows(j).Range.Cells(1, cSplitSched).Value, "") = schedID Then
                tblSplit.ListRows(j).Delete
            End If
        Next j
    End If

    ' Cascade delete any pending one-time split override
    ClearNextOnceSplits schedID

    ' Delete the schedule row, keeping the card or loan it paid
    Dim cSID As Long, i As Long
    Dim cLinkedD As Long, cDebtTypeD As Long, cActiveD As Long, cNextDueD As Long
    Dim delLinked As String, delDebtType As String
    Dim keptDue As Variant
    cSID = tbl.ListColumns("ScheduleID").Index
    cLinkedD = tbl.ListColumns("LinkedDebtAccountID").Index
    cDebtTypeD = tbl.ListColumns("DebtPaymentType").Index
    cActiveD = tbl.ListColumns("IsActive").Index
    cNextDueD = tbl.ListColumns("NextDueDate").Index
    delLinked = ""
    delDebtType = ""
    For i = tbl.ListRows.count To 1 Step -1
        If Nz(tbl.ListRows(i).Range.Cells(1, cSID).Value, "") = schedID Then
            delLinked = modFinance.CellKey(tbl.ListRows(i).Range.Cells(1, cLinkedD).Value)
            delDebtType = modFinance.CellKey(tbl.ListRows(i).Range.Cells(1, cDebtTypeD).Value)
            tbl.ListRows(i).Delete
            Exit For
        End If
    Next i

    ' A card's or loan's own next due date follows its schedule: with the
    ' schedule gone it is emptied (Account Manager and the Loan Wizard read
    ' it), or it takes another active schedule's date for the same account.
    If delLinked <> "" And delDebtType <> "" Then
        keptDue = Empty
        For i = 1 To tbl.ListRows.count
            With tbl.ListRows(i).Range
                If modFinance.CellKey(.Cells(1, cLinkedD).Value) = delLinked Then
                    If modFinance.CellKey(.Cells(1, cDebtTypeD).Value) = delDebtType Then
                        If modFinance.IsYesOrTrue(.Cells(1, cActiveD).Value) Then
                            If IsDate(.Cells(1, cNextDueD).Value) Then keptDue = .Cells(1, cNextDueD).Value
                        End If
                    End If
                End If
            End With
            If Not IsEmpty(keptDue) Then Exit For
        Next i
        modFinance.SyncAccountNextDueDate delLinked, delDebtType, keptDue
    End If

    modFinance.EndBatch

    ResetSchedulerForm
    RefreshSchedulerGrid
    modCashFlow.RefreshCashFlowForecast

    modFinance.UnprotectSheet ws
    ShowSchedulerMode ws, "Scheduled transaction deleted.", modFinance.SEV_SUCCESS
    modFinance.ReprotectSheet ws
End Sub

' ------------------------------------------------------------
' SaveDispatch_SeriesOrNew - Update existing series OR insert new schedule.
' Carries the bulk of the existing SaveSchedulerForm validation + write
' logic.  Distinguished by isNew flag.
' ------------------------------------------------------------
Private Sub SaveDispatch_SeriesOrNew(ws As Worksheet, ByVal isNew As Boolean)
    ' Validate required fields
    Dim sourceType As String, payee As String, acctName As String
    Dim freq As String, amount As Double

    sourceType = Trim(Nz(ws.Range(NR_SOURCE_TYPE).Value, ""))
    payee = Trim(Nz(ws.Range(NR_PAYEE).Value, ""))
    acctName = Trim(Nz(ws.Range(NR_ACCOUNT).Value, ""))
    freq = Trim(Nz(ws.Range(NR_FREQUENCY).Value, ""))

    If sourceType = "" Then MsgBox "Please select a transaction type.", vbExclamation, "Save": Exit Sub
    If FormAmountsNotNumbers(ws, "Save") Then Exit Sub
    amount = CDbl(Nz(ws.Range(NR_AMOUNT).Value, 0))

    ' The form's amount is relative to the type; storage keeps the absolute
    ' direction (an income is negative).  Types with no direction of their
    ' own must be positive.
    If RefuseNegativeAmount(ws, sourceType) Then Exit Sub
    amount = amount * TypeSign(sourceType)
    If sourceType <> "Transfer" And sourceType <> "Credit Card Payment" Then
        If payee = "" Then MsgBox "Please enter a payee.", vbExclamation, "Save": Exit Sub
    End If
    If acctName = "" Then MsgBox "Please select an account.", vbExclamation, "Save": Exit Sub
    If freq = "" Then MsgBox "Please select a frequency.", vbExclamation, "Save": Exit Sub
    ' Social Security paydays are set by the Date of Birth on Settings
    If modFinance.FrequencyStepKind(freq) = "SocialSecurity" Then
        If Not IsDate(modFinance.GetConfigValueWithDefault("Config_DateOfBirth", "")) Then
            MsgBox "Social Security Monthly needs a Date of Birth on Settings, which sets your " & _
                   "payday. Enter it there first, or choose Monthly.", vbExclamation, "Save"
            Exit Sub
        End If
    End If
    ' A card payment, or a HELOC payment in its draw period, on any option but
    ' Custom takes its amount from the balance owed, and a HELOC payment in its
    ' repayment period takes each payment from its amortization rows (its
    ' Amount is locked), so such a series saves with nothing to pay today. A
    ' typed amount is never zero.
    If amount = 0 Then
        If Not SeriesAmountFromBalance(ws, sourceType) Then
            MsgBox "Please enter a transaction amount.", vbExclamation, "Save": Exit Sub
        End If
    End If
    If Not IsDate(ws.Range(NR_NEXT_DUE).Value) Then
        MsgBox "Please enter a valid next due date.", vbExclamation, "Save": Exit Sub
    End If

    Dim acctID As String
    acctID = GetAccountIDByName(acctName)
    If acctID = "" Then MsgBox "That account could not be found.", vbExclamation, "Save": Exit Sub

    ' A HELOC in its repayment period: its lines come from its amortization
    ' rows and the series keeps no category of its own.
    Dim repayHELOC As Boolean
    repayHELOC = IsRepaymentHELOCForm(ws)

    ' Map display source type to table SourceType + DebtPaymentType
    Dim tblSourceType As String, debtPaymentType As String
    Dim linkedDebtID As String, destAcctID As String, catID As String

    debtPaymentType = ""
    linkedDebtID = ""
    destAcctID = ""
    catID = ""

    Select Case sourceType
        Case "Charge"
            tblSourceType = "Bill"
        Case "Credit"
            tblSourceType = "Income"
        Case "Transfer"
            tblSourceType = "Transfer"
            Dim destName As String
            destName = Trim(Nz(ws.Range(NR_DEST_ACCOUNT).Value, ""))
            If destName = "" Then
                MsgBox "Please select a destination account.", vbExclamation, "Save": Exit Sub
            End If
            destAcctID = GetAccountIDByName(destName)
            If destAcctID = "" Then
                MsgBox "That destination account could not be found.", vbExclamation, "Save": Exit Sub
            End If
            ' Auto-generate payee from destination account
            payee = destName
        Case "Credit Card Payment"
            tblSourceType = "Transfer"
            debtPaymentType = "Credit Card"
            Dim ccName As String
            ccName = Trim(Nz(ws.Range(NR_CC_ACCOUNT).Value, ""))
            If ccName = "" Then
                MsgBox "Please select a credit card.", vbExclamation, "Save": Exit Sub
            End If
            linkedDebtID = GetAccountIDByName(ccName)
            ' One payment schedule per card: a second would post beside the
            ' first.
            Dim otherDue As Variant, dupMsg As String
            If CardHasOtherSchedule(linkedDebtID, Nz(ws.Range(NR_SELECTED_ID).Value, ""), isNew, otherDue) Then
                dupMsg = ccName & " already has a scheduled payment"
                If IsDate(otherDue) Then
                    dupMsg = dupMsg & ", next due " & modFinance.FormatDateShort(CDate(otherDue))
                End If
                MsgBox dupMsg & ". To change it, double-click it in the grid.", vbExclamation, "Save"
                Exit Sub
            End If
            destAcctID = linkedDebtID
            payee = ccName
            catID = CAT_CC_PAYMENT
        Case "Loan Payment"
            ' Reachable only in NewSchedule mode (EditSeries blocked upstream)
            ' but the Loan Wizard guard in SaveSchedulerForm catches NewSchedule too.
            ' If somehow reached, exit gracefully.
            MsgBox "Loan payment schedules are set up in the Loan Wizard. Open the loan in Account " & _
                   "Manager, check its Loan Wizard checkbox ('Setup Loan Payments after Save' or 'Update Remaining Amortization and Payments'), then click Save.", vbExclamation, "Set Up Loan Payments"
            Exit Sub
        Case "HELOC Payment"
            ' Preserve the HELOC identity on a series edit.  Without this case it
            ' would fall into Case Else and be rewritten as a plain "Bill",
            ' losing DebtPaymentType / LinkedDebtAccountID.
            tblSourceType = "HELOC"
            debtPaymentType = "HELOC"
            linkedDebtID = GetAccountIDByName(Trim(Nz(ws.Range(NR_HELOC_ACCOUNT).Value, "")))
            ' In its draw period the payment is the HELOC's interest; in its
            ' repayment period the principal and interest categories are on
            ' its lines and the series has none of its own, as a loan's.
            If repayHELOC Then
                catID = ""
            Else
                catID = modFinance.CAT_INTEREST_HELOC
            End If
        Case Else
            tblSourceType = "Bill"
    End Select

    ' Resolve category for non-split, non-CC, non-loan. A transfer, and a HELOC
    ' in its repayment period, have none of their own (Category locked blank).
    If catID = "" And Not mSplitMode And sourceType <> "Transfer" And Not repayHELOC Then
        Dim catName As String
        catName = Trim(Nz(ws.Range(NR_CATEGORY).Value, ""))
        If catName <> "" And catName <> "(Split)" Then
            catID = GetCategoryIDByName(catName)
        End If
    End If

    ' Validate category / splits
    Dim splitItems As Collection
    If Not mSplitMode Then
        Select Case sourceType
            Case "Charge", "Credit"
                If catID = "" Then
                    MsgBox "Please select a valid category.", vbExclamation, "Save"
                    Exit Sub
                End If
        End Select
    Else
        ' Raw split cell validation BEFORE ReadSplitEditorLines
        Dim svRngCat As Range, svRngAmt As Range
        Set svRngCat = ws.Range(NR_SPLIT_CAT)
        Set svRngAmt = ws.Range(NR_SPLIT_AMT)
        Dim svIdx As Long, svRow As Long, svAmt As Double, svCat As String
        For svIdx = 1 To MAX_SPLIT_LINES
            svRow = SplitRangeRow(svIdx)
            svAmt = CDbl(Nz(svRngAmt.Cells(svRow, 1).Value, 0))
            svCat = Trim(Nz(svRngCat.Cells(svRow, 1).Value, ""))
            If svAmt <> 0 Then
                If svCat = "" Then
                    MsgBox "Please select a valid category.", vbExclamation, "Save": Exit Sub
                End If
                If GetCategoryIDByName(svCat) = "" Then
                    MsgBox "Please select a valid category.", vbExclamation, "Save": Exit Sub
                End If
            End If
        Next svIdx
        ' The lines must balance to the amount: the poster posts the split
        ' total while the forecast reads the stored amount, so an
        ' unbalanced series would forecast one figure and post another. A
        ' HELOC has split lines in its repayment period only, and they are not
        ' checked here, being shaped by its amortization rows. The difference
        ' is compared in whole cents: a raw difference of two cent amounts can
        ' fall a hair under one cent.
        If sourceType <> "HELOC Payment" Then
            Dim svDiff As Double
            svDiff = modFinance.AsMoney(CDbl(Nz(ws.Range(NR_SPLIT_DIFF).Value, 0)))
            If svDiff <> 0 Then
                MsgBox "Split lines must balance to the transaction amount." & vbCrLf & _
                       "Difference: " & Format(svDiff, "#,##0.00") & vbCrLf & _
                       "Adjust split line amounts or the transaction Amount.", _
                       vbExclamation, "Splits Out of Balance"
                Exit Sub
            End If
        End If
        Set splitItems = ReadSplitEditorLines(ws)
    End If

    Dim tbl As ListObject
    On Error Resume Next
    Set tbl = ThisWorkbook.Worksheets(modFinance.SH_SCHEDULED) _
              .ListObjects(modFinance.TBL_SCHEDULED)
    On Error GoTo 0
    If tbl Is Nothing Then Exit Sub

    ' The Next Due Date as it will be saved, and whether it is new to the
    ' schedule (always, for a new one).
    Dim loadedID As String, dueDate As Date
    Dim dateIsNew As Boolean
    loadedID = ""
    If Not isNew Then loadedID = Nz(ws.Range(NR_SELECTED_ID).Value, "")
    dueDate = CDate(ws.Range(NR_NEXT_DUE).Value)
    dateIsNew = SchedDateChanged(loadedID, isNew, False, dueDate)

    ' A Twice Monthly or Social Security Monthly schedule whose first date is
    ' not one of its paydays: the next payday is offered, when the date or
    ' the frequency is new to the schedule.
    Dim freqIsNew As Boolean
    freqIsNew = isNew
    If Not freqIsNew Then
        freqIsNew = (Trim$(modFinance.CellKey(StoredScheduleValue(loadedID, "Frequency"))) <> freq)
    End If
    If dateIsNew Or freqIsNew Then
        Dim startOn As Date
        startOn = PaydayStartDate(dueDate, freq)
        If Int(startOn) <> Int(dueDate) Then
            dueDate = startOn
            dateIsNew = SchedDateChanged(loadedID, isNew, False, dueDate)
        End If
    End If

    ' A Next Due Date in the period the last Periodic Rollover archived is
    ' asked about, for a new schedule or an edit that changes the date.
    Dim archivedAsked As Boolean
    archivedAsked = False
    If dateIsNew Then
        Dim lastCutoff As Date
        lastCutoff = modRollover.LastRolloverCutoff(False)
        If lastCutoff <> 0 Then archivedAsked = (Int(dueDate) <= lastCutoff)
        If Not modRollover.ArchivedDateConfirmed(dueDate, "Save") Then Exit Sub
    End If

    ' AutoPay enters every occurrence already due, each on its own date, the
    ' next time the workbook opens: a Next Due Date before today is asked
    ' about when the schedule is new, its date changed, or AutoPay was just
    ' checked (not when the rollover question above was just answered).
    If modFinance.IsYesOrTrue(ws.Range(NR_IS_AUTOPAY).Value) And Not archivedAsked Then
        If Int(dueDate) < Int(Date) Then
            Dim autoPayIsNew As Boolean
            autoPayIsNew = isNew
            If Not autoPayIsNew Then
                autoPayIsNew = Not modFinance.IsYesOrTrue(StoredScheduleValue(loadedID, "IsAutoPay"))
            End If
            If dateIsNew Or autoPayIsNew Then
                If MsgBox(PastDueAutoPayText(dueDate, freq), _
                          vbYesNo + vbExclamation + vbDefaultButton2, "Save") = vbNo Then Exit Sub
            End If
        End If
    End If

    ' A card payment on Statement with AutoPay When Due checked pays the
    ' balance of the card's last finished statement on every due date, so
    ' until a newer statement is finished the same balance is paid again
    ' (owner ruling 2026-11-23). The save says so when AutoPay or Statement
    ' is new to the series; Cancel leaves the form as it is, unsaved.
    If sourceType = "Credit Card Payment" And modFinance.IsYesOrTrue(ws.Range(NR_IS_AUTOPAY).Value) Then
        If Trim(Nz(ws.Range(NR_CC_AMOUNT_OPTION).Value, "")) = "Statement" Then
            Dim stmtAutoPayIsNew As Boolean
            stmtAutoPayIsNew = isNew
            If Not stmtAutoPayIsNew Then
                stmtAutoPayIsNew = Not modFinance.IsYesOrTrue(StoredScheduleValue(loadedID, "IsAutoPay"))
            End If
            If Not stmtAutoPayIsNew Then
                stmtAutoPayIsNew = (Trim$(modFinance.CellKey(StoredScheduleValue(loadedID, "AmountType"))) <> "Statement")
            End If
            If Not stmtAutoPayIsNew Then
                stmtAutoPayIsNew = modFinance.IsYesOrTrue(StoredScheduleValue(loadedID, "UseDebtPlanAmount"))
            End If
            If stmtAutoPayIsNew Then
                If MsgBox(StatementAutoPayText(), vbOKCancel + vbInformation, "Save") = vbCancel Then Exit Sub
            End If
        End If
    End If

    ' The card the series paid before this save (an edit only)
    Dim oldDebtType As String, oldLinkedID As String
    oldDebtType = ""
    oldLinkedID = ""
    If Not isNew Then
        oldDebtType = Trim$(modFinance.CellKey(StoredScheduleValue(loadedID, "DebtPaymentType")))
        oldLinkedID = Trim$(modFinance.CellKey(StoredScheduleValue(loadedID, "LinkedDebtAccountID")))
    End If

    modFinance.BeginBatch

    Dim schedID As String
    If isNew Then
        schedID = modFinance.GetNextScheduleID()
    Else
        schedID = Nz(ws.Range(NR_SELECTED_ID).Value, "")
        If schedID = "" Then
            modFinance.EndBatch
            MsgBox "No transaction is loaded. Double-click a grid row, or click '+Create New'.", vbExclamation, "Save": Exit Sub
        End If
    End If

    If isNew Then
        Dim newRow As ListRow
        Set newRow = tbl.ListRows.Add
        With newRow.Range
            .Cells(1, tbl.ListColumns("ScheduleID").Index).Value = schedID
            .Cells(1, tbl.ListColumns("SourceType").Index).Value = tblSourceType
            .Cells(1, tbl.ListColumns("PayeeName").Index).Value = payee
            .Cells(1, tbl.ListColumns("Amount").Index).Value = modFinance.AsMoney(amount)
            .Cells(1, tbl.ListColumns("AccountID").Index).Value = acctID
            .Cells(1, tbl.ListColumns("DestinationAccountID").Index).Value = destAcctID
            .Cells(1, tbl.ListColumns("CategoryID").Index).Value = catID
            .Cells(1, tbl.ListColumns("Memo").Index).Value = Nz(ws.Range(NR_MEMO).Value, "")
            .Cells(1, tbl.ListColumns("IsActive").Index).Value = True
            .Cells(1, tbl.ListColumns("IsAutoPay").Index).Value = _
                 modFinance.IsYesOrTrue(ws.Range(NR_IS_AUTOPAY).Value)
            .Cells(1, tbl.ListColumns("DebtPaymentType").Index).Value = debtPaymentType
            .Cells(1, tbl.ListColumns("LinkedDebtAccountID").Index).Value = linkedDebtID
            .Cells(1, tbl.ListColumns("CreatedDate").Index).Value = Date
            .Cells(1, tbl.ListColumns("AmountType").Index).Value = "Fixed"
            If debtPaymentType = "Credit Card" Then
                Dim ccAmtType As String
                ccAmtType = Trim(Nz(ws.Range(NR_CC_AMOUNT_OPTION).Value, "Minimum"))
                .Cells(1, tbl.ListColumns("AmountType").Index).Value = ccAmtType
            ElseIf debtPaymentType = "HELOC" Then
                ' The Payment Option (blank in the repayment period: Interest Only)
                .Cells(1, tbl.ListColumns("AmountType").Index).Value = _
                    HELOCStoredFromOption(Trim(Nz(ws.Range(NR_HELOC_AMOUNT_OPTION).Value, "")))
            End If
        End With
        ' Next Due Date, Frequency, and the anchor day: the day typed.
        modFinance.SetScheduleDates newRow.Range, tbl, dueDate, freq, 0
    Else
        Dim cSID As Long, i As Long
        cSID = tbl.ListColumns("ScheduleID").Index
        For i = 1 To tbl.ListRows.count
            If Nz(tbl.ListRows(i).Range.Cells(1, cSID).Value, "") = schedID Then
                With tbl.ListRows(i).Range
                    .Cells(1, tbl.ListColumns("SourceType").Index).Value = tblSourceType
                    .Cells(1, tbl.ListColumns("PayeeName").Index).Value = payee
                    .Cells(1, tbl.ListColumns("Amount").Index).Value = modFinance.AsMoney(amount)
                    .Cells(1, tbl.ListColumns("AccountID").Index).Value = acctID
                    .Cells(1, tbl.ListColumns("DestinationAccountID").Index).Value = destAcctID
                    .Cells(1, tbl.ListColumns("CategoryID").Index).Value = catID
                    .Cells(1, tbl.ListColumns("Memo").Index).Value = Nz(ws.Range(NR_MEMO).Value, "")
                    .Cells(1, tbl.ListColumns("IsAutoPay").Index).Value = _
                         modFinance.IsYesOrTrue(ws.Range(NR_IS_AUTOPAY).Value)
                    .Cells(1, tbl.ListColumns("DebtPaymentType").Index).Value = debtPaymentType
                    .Cells(1, tbl.ListColumns("LinkedDebtAccountID").Index).Value = linkedDebtID
                    .Cells(1, tbl.ListColumns("AmountType").Index).Value = "Fixed"
                    If debtPaymentType = "Credit Card" Then
                        Dim ccAmtTypeUpd As String
                        ccAmtTypeUpd = Trim(Nz(ws.Range(NR_CC_AMOUNT_OPTION).Value, "Minimum"))
                        .Cells(1, tbl.ListColumns("AmountType").Index).Value = ccAmtTypeUpd
                    ElseIf debtPaymentType = "HELOC" Then
                        ' The Payment Option (blank in the repayment period: Interest Only)
                        .Cells(1, tbl.ListColumns("AmountType").Index).Value = _
                            HELOCStoredFromOption(Trim(Nz(ws.Range(NR_HELOC_AMOUNT_OPTION).Value, "")))
                    End If
                End With
                ' Next Due Date and Frequency; the anchor day changes only
                ' when one of them changed (the day typed).
                modFinance.SetScheduleDates tbl.ListRows(i).Range, tbl, _
                    dueDate, freq, 0
                Exit For
            End If
        Next i
    End If

    ' The series pays another card now, or is no longer (or only now) a card
    ' payment: the debt-plan amount and the next due date kept for the old
    ' card no longer belong to it, and a new card in the debt plan takes its
    ' plan payment at once.
    If Not isNew Then
        If oldDebtType = "Credit Card" Or debtPaymentType = "Credit Card" Then
            If oldDebtType <> debtPaymentType Or oldLinkedID <> linkedDebtID Then
                Dim linkRow As Long
                linkRow = modFinance.FindTableRow(tbl, "ScheduleID", schedID)
                If linkRow > 0 Then
                    ' (The plan's own refresh writes the same three cells:
                    ' modDebtPlan.UpdateScheduledTransactions.)
                    With tbl.DataBodyRange
                        .Cells(linkRow, tbl.ListColumns("UseDebtPlanAmount").Index).Value = False
                        .Cells(linkRow, tbl.ListColumns("DebtPaymentAmount").Index).Value = ""
                        If debtPaymentType = "Credit Card" Then
                            If modDebtPlan.IsAccountInDebtPlan(linkedDebtID) Then
                                .Cells(linkRow, tbl.ListColumns("UseDebtPlanAmount").Index).Value = True
                                .Cells(linkRow, tbl.ListColumns("DebtPaymentAmount").Index).Value = _
                                    modFinance.AsMoney(modDebtPlan.GetDebtPlanPayment(linkedDebtID))
                                .Cells(linkRow, tbl.ListColumns("AmountType").Index).Value = "Debt Plan"
                            ElseIf modFinance.CellKey(.Cells(linkRow, tbl.ListColumns("AmountType").Index).Value) = "Debt Plan" Then
                                ' Not in the plan: the plan's option falls back
                                ' to the card's minimum, as it does when a
                                ' card leaves the plan.
                                .Cells(linkRow, tbl.ListColumns("AmountType").Index).Value = "Minimum"
                            End If
                        End If
                    End With
                End If
                If oldDebtType = "Credit Card" And oldLinkedID <> "" Then
                    modFinance.SyncAccountNextDueDate oldLinkedID, "Credit Card", Empty
                End If
                Debug.Print "SaveDispatch_SeriesOrNew: " & schedID & " changed what it pays (card before: " & _
                            IIf(oldLinkedID = "", "none", oldLinkedID) & "; card now: " & _
                            IIf(linkedDebtID = "", "none", linkedDebtID) & _
                            "); its debt-plan amount was set again."
            End If
        End If
    End If

    ' Save / clear split template.  A HELOC has split lines in its repayment
    ' period only; with no principal line among them there is nothing to
    ' keep, so the template is deleted.  A HELOC in its draw period has none:
    ' any template saved for it before is deleted here.  A transfer has none
    ' either.
    If mSplitMode And sourceType = "Transfer" Then
        Debug.Print "SaveDispatch_SeriesOrNew: " & schedID & " is a transfer; its split lines are not saved."
        DeleteSplitTemplate schedID
    ElseIf mSplitMode And (debtPaymentType <> "HELOC" Or SumPrincipal(splitItems) > 0) Then
        SaveSplitTemplate schedID, splitItems
    ElseIf repayHELOC Then
        ' With no payment left on its schedule the form shows no lines; the
        ' lines the switch to the repayment period wrote are kept.
        Debug.Print "SaveDispatch_SeriesOrNew: " & schedID & " has no payment left on its " & _
                    "schedule; its split template is kept."
    Else
        DeleteSplitTemplate schedID
    End If

    ' Editing the series applies the new values to every occurrence,
    ' including the next one: a saved one-time override (top-level
    ' fields and split lines) is discarded here.  Post consumes an
    ' override, Skip Next and Delete discard it; this is the last door.
    If Not isNew Then
        If HasPendingOverride(schedID) Then
            Debug.Print "SaveDispatch_SeriesOrNew: discarding the pending one-time override for " & schedID
            ClearNextOnceOverride schedID
            ClearNextOnceSplits schedID
        End If
    End If

    ' Mirror NextDueDate to CC / Loan detail tables
    If linkedDebtID <> "" And debtPaymentType <> "" Then
        modFinance.SyncAccountNextDueDate linkedDebtID, debtPaymentType, dueDate
    End If

    modFinance.EndBatch

    RefreshSchedulerGrid

    Dim successMsg As String
    If isNew Then
        successMsg = "New Scheduled " & sourceType & " Created:  " & payee
    Else
        successMsg = "Scheduled " & sourceType & " updated:  " & payee
    End If

    ResetSchedulerForm
    modCashFlow.RefreshCashFlowForecast

    modFinance.UnprotectSheet ws
    ShowSchedulerMode ws, successMsg, modFinance.SEV_SUCCESS
    modFinance.ReprotectSheet ws

    ' Twice Monthly falls on the Settings paydays; with none set it uses
    ' the 1st and the 15th, and the user is told so.
    If modFinance.FrequencyStepKind(freq) = "TwiceMonthly" Then
        Dim tmDay1 As Long, tmDay2 As Long
        If modFinance.TwiceMonthlyDays(tmDay1, tmDay2) = 0 Then
            MsgBox TwiceMonthlyDefaultsText(), vbInformation, "Twice Monthly"
        End If
    End If
End Sub

' ------------------------------------------------------------
' StoredScheduleValue - one stored value of a schedule, by column heading;
' Empty when the schedule is not found.
' ------------------------------------------------------------
Private Function StoredScheduleValue(ByVal schedID As String, ByVal columnName As String) As Variant
    Dim tbl As ListObject
    Dim r As Long

    StoredScheduleValue = Empty
    If Len(schedID) = 0 Then Exit Function
    Set tbl = modFinance.GetTable(modFinance.TBL_SCHEDULED)
    If tbl Is Nothing Then Exit Function
    r = modFinance.FindTableRow(tbl, "ScheduleID", schedID)
    If r = 0 Then Exit Function
    StoredScheduleValue = tbl.DataBodyRange.Cells(r, tbl.ListColumns(columnName).Index).Value
End Function

' ------------------------------------------------------------
' PaydayStartDate - a Twice Monthly or Social Security Monthly schedule is
' about to be saved with a first date that is not one of its paydays: the
' user is asked whether to start on the next payday instead. Returns the
' date to save: the payday when the answer is Yes; otherwise typedDate
' (also when it is a payday, or the frequency has no paydays).
' ------------------------------------------------------------
Public Function PaydayStartDate(ByVal typedDate As Date, ByVal freq As String) As Date
    Dim stepKind As String
    Dim nextPayday As Date
    Dim typedText As String, askText As String, boxTitle As String

    PaydayStartDate = typedDate
    stepKind = modFinance.FrequencyStepKind(freq)
    If stepKind <> "TwiceMonthly" And stepKind <> "SocialSecurity" Then Exit Function
    ' The first payday on or after the date typed
    nextPayday = modFinance.CalculateNextDueDate(typedDate - 1, freq, 0)
    If Int(nextPayday) = Int(typedDate) Then Exit Function

    typedText = modFinance.FormatDateShort(typedDate)
    If stepKind = "TwiceMonthly" Then
        askText = typedText & " isn't one of your Twice Monthly paydays (set on Settings)."
        boxTitle = "Twice Monthly"
    Else
        askText = typedText & " isn't a Social Security payday for the Date of Birth and " & _
                  "Benefits Deposit Day on Settings."
        boxTitle = "Social Security Monthly"
    End If
    askText = askText & " Start this schedule on the next payday, " & _
              modFinance.FormatDateShort(nextPayday) & ", instead? No keeps " & typedText & _
              " as the first date; the dates after it fall on the paydays."
    If MsgBox(askText, vbYesNo + vbQuestion, boxTitle) = vbYes Then PaydayStartDate = nextPayday
End Function

' ------------------------------------------------------------
' PastDueAutoPayText - the question Save asks before an AutoPay schedule
' is saved with a Next Due Date before today: how many occurrences are
' already due (the first date and every later one up to today), which
' AutoPay enters at the next open.
' ------------------------------------------------------------
Private Function PastDueAutoPayText(ByVal firstDue As Date, ByVal freq As String) As String
    Dim dueCount As Long
    Dim onDate As Date, laterDate As Date
    Dim anchorN As Long

    dueCount = 0
    onDate = firstDue
    anchorN = Day(firstDue)
    Do While Int(onDate) <= Int(Date)
        dueCount = dueCount + 1
        If dueCount >= 1000 Then Exit Do
        laterDate = modFinance.CalculateNextDueDate(onDate, freq, anchorN)
        ' Only Once does not move on
        If laterDate <= onDate Then Exit Do
        onDate = laterDate
    Loop
    PastDueAutoPayText = "The Next Due Date, " & modFinance.FormatDateShort(firstDue) & _
        ", is before today, so " & modFinance.CountText(dueCount, "occurrence is", "occurrences are") & _
        " already due. With AutoPay When Due checked, "
    If dueCount = 1 Then
        PastDueAutoPayText = PastDueAutoPayText & "it is entered in the register on its due date " & _
            "the next time the workbook opens."
    Else
        PastDueAutoPayText = PastDueAutoPayText & "they are entered in the register on their own " & _
            "due dates, starting the next time the workbook opens."
    End If
    PastDueAutoPayText = PastDueAutoPayText & " Save anyway?"
End Function

' ------------------------------------------------------------
' StatementAutoPayText - what the save says when a card payment is saved
' with AutoPay When Due checked and Payment Option Statement.
' ------------------------------------------------------------
Private Function StatementAutoPayText() As String
    StatementAutoPayText = "AutoPay When Due is checked and the Payment Option is Statement." & vbCrLf & vbCrLf & _
        "When each payment is due, AutoPay posts it for the balance of the last statement you finished " & _
        "in Bank Reconciliation, but never more than the card owes. Until you finish a first statement, " & _
        "it posts the minimum due." & vbCrLf & vbCrLf & _
        "Finish each new statement in Bank Reconciliation before its payment is due. If you don't, " & _
        "the last statement's balance is paid again, up to what the card owes." & vbCrLf & vbCrLf & _
        "You can change a posted payment in the Account Register." & vbCrLf & vbCrLf & _
        "Click OK to save, or Cancel to go back to the form."
End Function

' ------------------------------------------------------------
' CardHasOtherSchedule - True when a card already has an active payment
' schedule other than the one being saved (ownSchedID; none when the
' schedule is new). dueOut is the date that schedule's next payment is due.
' ------------------------------------------------------------
Private Function CardHasOtherSchedule(ByVal cardAcctID As String, ByVal ownSchedID As String, _
                                      ByVal ownIsNew As Boolean, ByRef dueOut As Variant) As Boolean
    Dim tbl As ListObject
    Dim body As Variant
    Dim r As Long
    Dim cSID As Long, cActive As Long, cDebt As Long, cLinked As Long

    CardHasOtherSchedule = False
    dueOut = Empty
    If Len(cardAcctID) = 0 Then Exit Function
    If ownIsNew Then ownSchedID = ""
    Set tbl = modFinance.GetTable(modFinance.TBL_SCHEDULED)
    If tbl Is Nothing Then Exit Function
    body = modFinance.ReadTableBody(tbl)
    If Not IsArray(body) Then Exit Function
    cSID = tbl.ListColumns("ScheduleID").Index
    cActive = tbl.ListColumns("IsActive").Index
    cDebt = tbl.ListColumns("DebtPaymentType").Index
    cLinked = tbl.ListColumns("LinkedDebtAccountID").Index
    For r = 1 To UBound(body, 1)
        If modFinance.IsYesOrTrue(body(r, cActive)) Then
            If modFinance.CellKey(body(r, cDebt)) = "Credit Card" Then
                If modFinance.CellKey(body(r, cLinked)) = cardAcctID Then
                    If modFinance.CellKey(body(r, cSID)) <> ownSchedID Then
                        CardHasOtherSchedule = True
                        dueOut = EffectiveSchedDueDate(tbl.ListRows(r).Range, tbl)
                        Exit Function
                    End If
                End If
            End If
        End If
    Next r
End Function

' ------------------------------------------------------------
' SeriesAmountFromBalance - True when a series' amount is not the Amount
' typed: a credit card payment, or a HELOC payment in its draw period, on
' any Payment Option but Custom (it follows the balance owed, so such a
' series is saved even when nothing is owed today; its amount reads 0.00
' until a balance appears), and a HELOC payment in its repayment period
' (each payment comes from its repayment schedule; 0.00 when no payment is
' left on it). A Custom payment, and every other type, uses the Amount
' typed.
' ------------------------------------------------------------
Private Function SeriesAmountFromBalance(ws As Worksheet, ByVal sourceType As String) As Boolean
    SeriesAmountFromBalance = False
    Select Case sourceType
        Case "Credit Card Payment"
            Dim payOption As String
            payOption = Trim(Nz(ws.Range(NR_CC_AMOUNT_OPTION).Value, "Minimum"))
            If payOption <> "Custom" Then SeriesAmountFromBalance = True
        Case "HELOC Payment"
            If IsDrawHELOCForm(ws) Then
                If Trim(Nz(ws.Range(NR_HELOC_AMOUNT_OPTION).Value, "")) <> HELOC_OPT_CUSTOM Then
                    SeriesAmountFromBalance = True
                End If
            ElseIf IsRepaymentHELOCForm(ws) Then
                SeriesAmountFromBalance = True
            End If
    End Select
End Function

' ------------------------------------------------------------
' TwiceMonthlyDefaultsText - what a Twice Monthly schedule saved
' while no paydays are set in Settings tells the user.
' ------------------------------------------------------------
Public Function TwiceMonthlyDefaultsText() As String
    TwiceMonthlyDefaultsText = "Twice Monthly uses the two paydays set on the Settings sheet " & _
        "(Twice Monthly Income Scheduling). None are set, so this schedule falls on the " & _
        "1st and the 15th of each month until you set them."
End Function

' ------------------------------------------------------------
' ApplyEditorAsNextOnce - Write editor field values to the NextOnce*
' override columns for the given schedule and set NextOnceActive=TRUE.
' Used by Post (consumed by PostSingleScheduled) and EditNext (persisted
' until next AutoPost or manual Post).
'
' Folds in Transfer-payee auto-derivation: for Transfer source types,
' NextOncePayee = destination account name.
' ------------------------------------------------------------
Private Sub ApplyEditorAsNextOnce(ws As Worksheet, ByVal schedID As String)
    Dim tbl As ListObject
    On Error Resume Next
    Set tbl = ThisWorkbook.Worksheets(modFinance.SH_SCHEDULED) _
              .ListObjects(modFinance.TBL_SCHEDULED)
    On Error GoTo 0
    If tbl Is Nothing Then Exit Sub

    Dim ovAmt As Variant, ovPayee As String, ovMemo As String
    Dim ovDue As Variant, ovAcctName As String, ovCatName As String
    Dim ovAcctID As String, ovCatID As String

    ovAmt = ws.Range(NR_AMOUNT).Value
    ovPayee = Trim(Nz(ws.Range(NR_PAYEE).Value, ""))
    ovMemo = Nz(ws.Range(NR_MEMO).Value, "")
    ovDue = ws.Range(NR_NEXT_DUE).Value
    ovAcctName = Trim(Nz(ws.Range(NR_ACCOUNT).Value, ""))
    ovCatName = Trim(Nz(ws.Range(NR_CATEGORY).Value, ""))

    ovAcctID = ""
    If ovAcctName <> "" Then ovAcctID = modFinance.GetAccountIDByName(ovAcctName)

    ovCatID = ""
    If ovCatName <> "" And ovCatName <> "(Split)" Then
        ovCatID = modFinance.GetCategoryIDByName(ovCatName)
    End If

    ' A transfer's payee is its destination account
    Dim srcType As String
    srcType = Trim(Nz(ws.Range(NR_SOURCE_TYPE).Value, ""))
    If srcType = "Transfer" Then
        Dim destName As String
        destName = Trim(Nz(ws.Range(NR_DEST_ACCOUNT).Value, ""))
        If destName <> "" Then ovPayee = destName
    End If

    ' A transfer carries no category of its own.
    If srcType = "Transfer" Then ovCatID = ""

    ' A HELOC in its draw period keeps its Payment Option for the next
    ' payment, which is worked out when it posts; only a Custom option keeps
    ' an amount. Every other type clears the option.
    Dim onceType As String, drawOnce As Boolean
    onceType = ""
    drawOnce = False
    If srcType = "HELOC Payment" Then
        If IsDrawHELOCForm(ws) Then
            drawOnce = True
            onceType = HELOCStoredFromOption(Trim(Nz(ws.Range(NR_HELOC_AMOUNT_OPTION).Value, "")))
        End If
    End If

    modFinance.BeginBatch

    Dim cSID As Long, i As Long
    cSID = tbl.ListColumns("ScheduleID").Index
    For i = 1 To tbl.ListRows.count
        If Nz(tbl.ListRows(i).Range.Cells(1, cSID).Value, "") = schedID Then
            With tbl.ListRows(i).Range
                If IsDate(ovDue) Then
                    .Cells(1, tbl.ListColumns("NextOnceDueDate").Index).Value = CDate(ovDue)
                End If
                ' The form's amount is relative to the type; the override
                ' column keeps the stored direction like Amount does.
                If drawOnce And onceType <> HELOC_OPT_CUSTOM Then
                    .Cells(1, tbl.ListColumns("NextOnceAmount").Index).Value = ""
                ElseIf IsNumeric(ovAmt) Then
                    .Cells(1, tbl.ListColumns("NextOnceAmount").Index).Value = _
                        modFinance.AsMoney(CDbl(ovAmt) * TypeSign(srcType))
                End If
                .Cells(1, tbl.ListColumns("NextOnceAmountType").Index).Value = onceType
                .Cells(1, tbl.ListColumns("NextOncePayee").Index).Value = ovPayee
                .Cells(1, tbl.ListColumns("NextOnceMemo").Index).Value = ovMemo
                If ovAcctID <> "" Then
                    .Cells(1, tbl.ListColumns("NextOnceAccount").Index).Value = ovAcctID
                End If
                If ovCatID <> "" Then
                    .Cells(1, tbl.ListColumns("NextOnceCategory").Index).Value = ovCatID
                End If
                .Cells(1, tbl.ListColumns("NextOnceActive").Index).Value = True
            End With
            Exit For
        End If
    Next i

    modFinance.EndBatch
End Sub

' ------------------------------------------------------------
' ClearNextOnceOverride - Clears all NextOnce* columns and sets Active=FALSE
' for the given schedule.  Used as defensive cleanup when Post mode fails
' after writing the override.
' ------------------------------------------------------------
Private Sub ClearNextOnceOverride(ByVal schedID As String)
    Dim tbl As ListObject
    On Error Resume Next
    Set tbl = ThisWorkbook.Worksheets(modFinance.SH_SCHEDULED) _
              .ListObjects(modFinance.TBL_SCHEDULED)
    On Error GoTo 0
    If tbl Is Nothing Then Exit Sub

    modFinance.BeginBatch

    Dim cSID As Long, i As Long
    cSID = tbl.ListColumns("ScheduleID").Index
    For i = 1 To tbl.ListRows.count
        If Nz(tbl.ListRows(i).Range.Cells(1, cSID).Value, "") = schedID Then
            With tbl.ListRows(i).Range
                .Cells(1, tbl.ListColumns("NextOnceActive").Index).Value = False
                .Cells(1, tbl.ListColumns("NextOnceAmount").Index).Value = ""
                .Cells(1, tbl.ListColumns("NextOncePayee").Index).Value = ""
                .Cells(1, tbl.ListColumns("NextOnceMemo").Index).Value = ""
                .Cells(1, tbl.ListColumns("NextOnceDueDate").Index).Value = ""
                .Cells(1, tbl.ListColumns("NextOnceAccount").Index).Value = ""
                .Cells(1, tbl.ListColumns("NextOnceCategory").Index).Value = ""
                .Cells(1, tbl.ListColumns("NextOnceAmountType").Index).Value = ""
            End With
            Exit For
        End If
    Next i

    modFinance.EndBatch
End Sub

' ------------------------------------------------------------
' ResetSchedulerOnOpen - clears editor cells + module state.
' Called from Workbook_Open.  Does NOT call RefreshSchedulerGrid
' (assumes the caller will handle grid refresh separately).
' ------------------------------------------------------------
Public Sub ResetSchedulerOnOpen()
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = GetWS()
    If ws Is Nothing Then Exit Sub

    modFinance.UnprotectSheet ws

    ShowSchedulerMode ws, ""
    WriteEditMode ws, ""
    ws.Range(NR_SELECTED_ID).Value = ""
    RecordLoadedScheduleCode ws, ""

    mEditMode = ""
    mSplitMode = False
    mLoanAccountID = ""
    mFormIgnoresOverride = False
    mHELOCViewCapped = False

    ' Restore "editor closed" button visibility (NewScheduled + PostAllDue
    ' visible, mode buttons + Save + Cancel hidden)
    ApplyModeButtonVisibility ws, ""

    modFinance.ReprotectSheet ws
    On Error GoTo 0
End Sub
