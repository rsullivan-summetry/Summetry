Attribute VB_Name = "modTransactionWriters"
Option Explicit
' Computed-currency writes route through modFinance.AsMoney.

' ============================================================
' MODULE-LEVEL CONSTANTS
' ============================================================
' Side specifier for WriteTransferPair / WriteCCPayment bankRefID placement.
Public Const SIDE_SOURCE As String = "Source"
Public Const SIDE_DEST   As String = "Dest"

' ============================================================
' MODULE-LEVEL TYPE
' ============================================================
' Cache of column indices for all 16 stored columns of
' tbl_Transactions.  Populated once per writer by LoadColIdx,
' then used to avoid repeated tbl.ListColumns(...).Index lookups
' on every cell write.
Private Type TxColIdx
    transID     As Long
    parentID    As Long
    transDate   As Long
    accountID   As Long
    payee       As Long
    amount      As Long
    transType   As Long
    categoryID  As Long
    linkedID    As Long
    checkNum    As Long
    memo        As Long
    isRecon     As Long
    reconDate   As Long
    isSplit     As Long
    splitTotal  As Long
    bankRefID   As Long
End Type

' ============================================================
' WriteRegularTransaction
' Single-row transaction (Charge or Credit), no splits, no pair.
'
' Params:
'   accountID     - Required.  FK to tbl_Accounts.
'   transDate     - Required.
'   payee         - Required (non-empty).
'   amount        - Required, must be > 0 (always positive;
'                   sign determined by transType + AccountClass
'                   via the SignedAmount formula column).
'   transType     - "Charge" or "Credit" only.
'   categoryID    - Required.  FK to tbl_Categories.
'   checkNum      - Optional text.
'   memo          - Optional text.
'   isReconciled  - Boolean.
'   bankRefID     - Optional text (FITID for OFX/QFX, empty for manual).
'
' Returns: TransID on success, "" on validation failure.
' ============================================================
Public Function WriteRegularTransaction( _
        ByVal accountID As String, _
        ByVal transDate As Date, _
        ByVal payee As String, _
        ByVal amount As Double, _
        ByVal transType As String, _
        ByVal categoryID As String, _
        ByVal checkNum As String, _
        ByVal memo As String, _
        ByVal isReconciled As Boolean, _
        ByVal bankRefID As String) As String
    Dim errNum As Long
    Dim errDesc As String
    Dim addedIDs As Collection

    WriteRegularTransaction = ""
    ' The row this call adds, so a failure part way can take it out
    Set addedIDs = New Collection

    On Error GoTo CleanFail

    ' --- Validate inputs ---
    If Trim(accountID) = "" Then Exit Function
    If Trim(payee) = "" Then Exit Function
    amount = modFinance.AsMoney(amount)   ' Money boundary: whole cents only
    If amount <= 0 Then Exit Function
    If transType <> "Charge" And transType <> "Credit" Then Exit Function
    If Trim(categoryID) = "" Then Exit Function

    Dim tbl As ListObject
    Set tbl = GetTransactionsTable()
    If tbl Is Nothing Then Exit Function

    Dim newID As String
    newID = modFinance.GetNextTransactionID()
    If newID = "" Then Exit Function

    Dim col As TxColIdx
    LoadColIdx tbl, col

    Dim newRow As ListRow
    Set newRow = tbl.ListRows.Add
    addedIDs.Add newID
    PopulateTxnRow newRow, col, _
        newID, "", transDate, accountID, payee, _
        amount, transType, categoryID, "", _
        checkNum, memo, isReconciled, bankRefID, _
        False, 0

    WriteRegularTransaction = newID
    Exit Function

CleanFail:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "WriteRegularTransaction error: " & errNum & " - " & errDesc
    RemoveAddedRows addedIDs, "WriteRegularTransaction"
    WriteRegularTransaction = ""
End Function

' ============================================================
' WriteTransferPair
' Two-row transfer: TransferOut on sourceAccountID + TransferIn
' on destAccountID, linked via LinkedTransID.
'
' Payee strings follow AR convention:
'   * Source row payee = destination account name
'   * Dest   row payee = "<Transfer From: <source name>>"
'
' Params:
'   sourceAccountID, destAccountID - Required, must differ.
'   amount        - Required, > 0.
'   memo          - Optional.  Written to both rows.
'   checkNum      - Optional.  Written only to the source row.
'   isReconciled  - Written to both rows.
'   bankRefID     - Optional.  Written to ONE side per bankRefSide.
'   bankRefSide   - SIDE_SOURCE (default) or SIDE_DEST.
'                   For Import: pass SIDE_SOURCE if the imported row
'                   is the TransferOut side, SIDE_DEST if it's the
'                   TransferIn side.  AR pairs would always pass
'                   SIDE_SOURCE with bankRefID="".
'
' Returns: TransID of the SOURCE (TransferOut) row, "" on failure.
' ============================================================
Public Function WriteTransferPair( _
        ByVal sourceAccountID As String, _
        ByVal destAccountID As String, _
        ByVal transDate As Date, _
        ByVal amount As Double, _
        ByVal memo As String, _
        ByVal checkNum As String, _
        ByVal isReconciled As Boolean, _
        ByVal bankRefID As String, _
        Optional ByVal bankRefSide As String = SIDE_SOURCE) As String
    Dim errNum As Long
    Dim errDesc As String
    Dim addedIDs As Collection

    WriteTransferPair = ""
    ' Every row this call adds, so a failure part way can take them out
    Set addedIDs = New Collection

    On Error GoTo CleanFail

    If Trim(sourceAccountID) = "" Then Exit Function
    If Trim(destAccountID) = "" Then Exit Function
    If sourceAccountID = destAccountID Then Exit Function
    amount = modFinance.AsMoney(amount)   ' Money boundary: whole cents only
    If amount <= 0 Then Exit Function

    Dim destName As String, sourceName As String
    destName = modFinance.GetAccountName(destAccountID)
    sourceName = modFinance.GetAccountName(sourceAccountID)
    If destName = "" Or sourceName = "" Then Exit Function

    Dim tbl As ListObject
    Set tbl = GetTransactionsTable()
    If tbl Is Nothing Then Exit Function

    ' Allocate two sequential IDs (AR pattern)
    Dim srcID As String, dstID As String
    srcID = modFinance.GetNextTransactionID()
    If srcID = "" Then Exit Function
    dstID = NextSequentialTxnID(srcID)

    Dim col As TxColIdx
    LoadColIdx tbl, col

    ' The bank's reference ID and check number belong to the row of the
    ' account whose statement reported them: the source row unless the
    ' caller says the destination side is the one the bank described.
    Dim srcRefID As String, dstRefID As String
    Dim srcCheck As String, dstCheck As String
    If bankRefSide = SIDE_DEST Then
        srcRefID = ""
        dstRefID = bankRefID
        srcCheck = ""
        dstCheck = checkNum
    Else
        srcRefID = bankRefID
        dstRefID = ""
        srcCheck = checkNum
        dstCheck = ""
    End If

    ' --- TransferOut row ---
    Dim srcRow As ListRow
    Set srcRow = tbl.ListRows.Add
    addedIDs.Add srcID
    PopulateTxnRow srcRow, col, _
        srcID, "", transDate, sourceAccountID, destName, _
        amount, "TransferOut", "", dstID, _
        srcCheck, memo, isReconciled, srcRefID, _
        False, 0

    ' --- TransferIn row ---
    Dim dstRow As ListRow
    Set dstRow = tbl.ListRows.Add
    addedIDs.Add dstID
    PopulateTxnRow dstRow, col, _
        dstID, "", transDate, destAccountID, _
        "<Transfer From: " & sourceName & ">", _
        amount, "TransferIn", "", srcID, _
        dstCheck, memo, isReconciled, dstRefID, _
        False, 0

    WriteTransferPair = srcID
    Exit Function

CleanFail:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "WriteTransferPair error: " & errNum & " - " & errDesc
    RemoveAddedRows addedIDs, "WriteTransferPair"
    WriteTransferPair = ""
End Function

' ============================================================
' WriteSplitTransaction
' Parent row (Amount=0, IsSplitParent=TRUE, SplitTotal=Abs(sum))
' plus N child rows (one per split line, child TransType derived
' from amount sign: negative=Credit, positive=Charge).
'
' splitLines: VBA Collection of Scripting.Dictionary or VBA Dictionary,
' each item having keys:
'   "CategoryID"  (String, required)
'   "Amount"      (Double, signed)
'   "Description" (String, optional - written to child Memo)
'
' parentTransType is the PARENT row's TransType ("Charge" or "Credit").
' Each child derives its own TransType from its signed amount.
'
' Returns: parent TransID on success, "" on failure.
' (Does NOT handle loan-payment escrow + loan-side TransferIn -
'  use WriteLoanPayment for that.)
' ============================================================
Public Function WriteSplitTransaction( _
        ByVal accountID As String, _
        ByVal transDate As Date, _
        ByVal payee As String, _
        ByVal parentTransType As String, _
        ByRef splitLines As Collection, _
        ByVal checkNum As String, _
        ByVal memo As String, _
        ByVal isReconciled As Boolean, _
        ByVal bankRefID As String) As String
    Dim errNum As Long
    Dim errDesc As String
    Dim addedIDs As Collection
    Dim parentID As String

    WriteSplitTransaction = ""
    ' Every row this call adds, so a failure part way can take them out
    Set addedIDs = New Collection

    On Error GoTo CleanFail

    parentID = WriteSplitRows(accountID, transDate, payee, parentTransType, _
        splitLines, checkNum, memo, isReconciled, bankRefID, addedIDs)
    If parentID = "" Then
        ' A family that stopped part way leaves nothing behind
        RemoveAddedRows addedIDs, "WriteSplitTransaction"
        Exit Function
    End If

    WriteSplitTransaction = parentID
    Exit Function

CleanFail:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "WriteSplitTransaction error: " & errNum & " - " & errDesc
    RemoveAddedRows addedIDs, "WriteSplitTransaction"
    WriteSplitTransaction = ""
End Function

' ------------------------------------------------------------
' WriteSplitRows - the writing behind WriteSplitTransaction (see there):
' the parent row, then one row per line. Each row's TransID goes into
' addedIDs as the row is added, so the caller can take the rows out when
' the write does not finish. Returns the parent's TransID, or "" when the
' input or the table is not usable or an entry number cannot be issued
' (any row already added stays listed in addedIDs). An error is passed to
' the caller, which takes the rows out.
' ------------------------------------------------------------
Private Function WriteSplitRows( _
        ByVal accountID As String, _
        ByVal transDate As Date, _
        ByVal payee As String, _
        ByVal parentTransType As String, _
        ByRef splitLines As Collection, _
        ByVal checkNum As String, _
        ByVal memo As String, _
        ByVal isReconciled As Boolean, _
        ByVal bankRefID As String, _
        ByRef addedIDs As Collection) As String
    Dim i As Long
    Dim signedSum As Double
    Dim signedAmt As Double
    Dim childCat As String
    Dim tbl As ListObject
    Dim col As TxColIdx
    Dim parentID As String
    Dim parentRow As ListRow
    Dim childAmt As Double
    Dim childType As String
    Dim childMemo As String
    Dim childID As String
    Dim childRow As ListRow

    WriteSplitRows = ""

    If Trim(accountID) = "" Then Exit Function
    If Trim(payee) = "" Then Exit Function
    If parentTransType <> "Charge" And parentTransType <> "Credit" Then Exit Function
    If splitLines Is Nothing Then Exit Function
    If splitLines.count = 0 Then Exit Function

    ' Validate every line up front (no partial writes).
    ' Accumulate the SIGNED sum of children - SplitTotal on the parent
    ' must equal the net dollar effect on the account so summing the
    ' Account Register reconciles to the current balance.
    For i = 1 To splitLines.count
        childCat = Trim(CStr(splitLines(i)("CategoryID")))
        signedAmt = modFinance.AsMoney(CDbl(splitLines(i)("Amount")))   ' Money boundary
        If childCat = "" Then Exit Function
        If signedAmt = 0 Then Exit Function
        signedSum = signedSum + signedAmt
    Next i

    Set tbl = GetTransactionsTable()
    If tbl Is Nothing Then Exit Function

    LoadColIdx tbl, col

    parentID = modFinance.GetNextTransactionID()
    If parentID = "" Then Exit Function

    ' --- Parent row ---
    Set parentRow = tbl.ListRows.Add
    addedIDs.Add parentID
    PopulateTxnRow parentRow, col, _
        parentID, "", transDate, accountID, payee, _
        0, parentTransType, "", "", _
        checkNum, memo, isReconciled, bankRefID, _
        True, Abs(signedSum)

    ' --- Child rows ---
    For i = 1 To splitLines.count
        childID = modFinance.GetNextTransactionID()
        If childID = "" Then Exit Function

        signedAmt = modFinance.AsMoney(CDbl(splitLines(i)("Amount")))   ' Money boundary
        childAmt = Abs(signedAmt)
        ' Line signs are relative to the parent: positive is the parent's
        ' own direction, negative the opposite.
        If signedAmt < 0 Then
            If parentTransType = "Credit" Then childType = "Charge" Else childType = "Credit"
        Else
            childType = parentTransType
        End If

        childMemo = ""
        On Error Resume Next
        childMemo = CStr(splitLines(i)("Description"))
        On Error GoTo 0

        childCat = Trim(CStr(splitLines(i)("CategoryID")))

        Set childRow = tbl.ListRows.Add
        addedIDs.Add childID
        PopulateTxnRow childRow, col, _
            childID, parentID, transDate, accountID, payee, _
            childAmt, childType, childCat, "", _
            "", childMemo, False, "", _
            False, 0
    Next i

    WriteSplitRows = parentID
End Function

' ------------------------------------------------------------
' RemoveAddedRows - takes out the rows of tbl_Transactions with the given
' TransIDs, the last one added first (a write that stopped part way), so
' that posting it again cannot leave a second copy. Each row is found by
' its ID; an empty ID is passed over. writerName names the writer in the
' Immediate-window line.
' ------------------------------------------------------------
Private Sub RemoveAddedRows(ids As Collection, ByVal writerName As String)
    Dim tbl As ListObject
    Dim k As Long, r As Long
    Dim removedCount As Long
    Dim errNum As Long, errDesc As String

    If ids Is Nothing Then Exit Sub
    If ids.count = 0 Then Exit Sub
    On Error GoTo RemoveFail
    Set tbl = GetTransactionsTable()
    If tbl Is Nothing Then
        Debug.Print writerName & ": the register table was not found; the " & ids.count & _
                    " row(s) it added could not be taken out."
        Exit Sub
    End If
    removedCount = 0
    For k = ids.count To 1 Step -1
        If Len(CStr(ids(k))) > 0 Then
            r = modFinance.FindTableRow(tbl, "TransID", CStr(ids(k)))
            If r > 0 Then
                tbl.ListRows(r).Delete
                removedCount = removedCount + 1
            End If
        End If
    Next k
    Debug.Print writerName & ": the entry stopped part way; the " & removedCount & _
                " row(s) it added were taken out."
    Exit Sub

RemoveFail:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "RemoveAddedRows error: " & errNum & " - " & errDesc & "; " & writerName & _
                " may have left part of an entry in the register."
End Sub

' ============================================================
' WriteCCPayment
' Functionally a Transfer pair with a memo prefix.
' Source side (the FROM account) carries the payment;
' Destination side lands on the CC account as TransferIn.
'
' Memo logic mirrors AR.SaveCCPaymentTransaction:
'   * If userMemo already contains "(Credit Card Payment)", use as-is.
'   * Else prefix: "(Credit Card Payment) " & userMemo.
'   * Empty userMemo -> just "(Credit Card Payment)".
'
' Returns: TransID of source (TransferOut) row, "" on failure.
' ============================================================
Public Function WriteCCPayment( _
        ByVal fromAccountID As String, _
        ByVal ccAccountID As String, _
        ByVal transDate As Date, _
        ByVal amount As Double, _
        ByVal userMemo As String, _
        ByVal isReconciled As Boolean, _
        ByVal bankRefID As String, _
        Optional ByVal bankRefSide As String = SIDE_SOURCE, _
        Optional ByVal checkNum As String = "") As String
    Dim errNum As Long
    Dim errDesc As String

    WriteCCPayment = ""

    On Error GoTo CleanFail

    If Trim(fromAccountID) = "" Then Exit Function
    If Trim(ccAccountID) = "" Then Exit Function
    If fromAccountID = ccAccountID Then Exit Function
    If amount <= 0 Then Exit Function

    Dim finalMemo As String
    finalMemo = BuildCCPaymentMemo(userMemo)

    ' The check number, when the payment was a check, goes on the paying
    ' account's row, as the transfer writer places it.
    WriteCCPayment = WriteTransferPair( _
        fromAccountID, ccAccountID, transDate, amount, _
        finalMemo, checkNum, isReconciled, bankRefID, bankRefSide)

    Exit Function

CleanFail:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "WriteCCPayment error: " & errNum & " - " & errDesc
    WriteCCPayment = ""
End Function

' ============================================================
' WriteLoanPayment
' Full loan payment: parent + N children + loan-side TransferIn
' (Amount = principal portion) + amortization marking.
'
' splitLines must include at least one line with CategoryID =
' CAT-000002 (Loan Principal Reduction).  Other lines are
' interest and/or escrow items.
'
' The loan-side TransferIn is written to loanAccountID with
' Amount = the principal-line amount (NOT the full payment).
' This is what reduces the loan balance.
'
' If amortizationID is non-empty, the corresponding
' tbl_Amortization row is marked paid via
' modAmortization.MarkAmortizationPaid with paidAmount = P+I sum.
'
' Returns: parent TransID on success, "" on failure.
' ============================================================
Public Function WriteLoanPayment( _
        ByVal fromAccountID As String, _
        ByVal loanAccountID As String, _
        ByVal transDate As Date, _
        ByVal payee As String, _
        ByRef splitLines As Collection, _
        ByVal checkNum As String, _
        ByVal memo As String, _
        ByVal isReconciled As Boolean, _
        ByVal bankRefID As String, _
        ByVal amortizationID As String) As String
    Dim errNum As Long
    Dim errDesc As String
    Dim addedIDs As Collection
    Dim rowMarked As Boolean

    WriteLoanPayment = ""
    ' Every row this call adds, and whether it marked the amortization row
    ' paid, so a failure part way can undo both
    Set addedIDs = New Collection
    rowMarked = False

    On Error GoTo CleanFail

    If Trim(fromAccountID) = "" Then Exit Function
    If Trim(loanAccountID) = "" Then Exit Function
    If fromAccountID = loanAccountID Then Exit Function
    If splitLines Is Nothing Then Exit Function
    If splitLines.count = 0 Then Exit Function

    ' Drop zero-amount lines before writing anything - the Edit Next
    ' editor's blank-amount "Extra Principal Payment" affordance line must
    ' never post, and a zero CAT_LOAN_PRINCIPAL line would otherwise zero
    ' out principalAmt below and abort the post.
    Dim postLines As Collection
    Set postLines = New Collection
    Dim fi As Long
    For fi = 1 To splitLines.count
        If modFinance.AsMoney(Abs(CDbl(splitLines(fi)("Amount")))) >= 0.005 Then
            postLines.Add splitLines(fi)
        End If
    Next fi
    If postLines.count = 0 Then Exit Function

    ' Locate principal amount (required) and accumulate P+I total
    Dim i As Long
    Dim principalAmt As Double
    Dim piTotal As Double
    Dim catID As String
    Dim amt As Double
    Dim hasPrincipal As Boolean

    For i = 1 To postLines.count
        catID = Trim(CStr(postLines(i)("CategoryID")))
        amt = modFinance.AsMoney(CDbl(postLines(i)("Amount")))   ' Money boundary
        If catID = CAT_LOAN_PRINCIPAL Then
            principalAmt = principalAmt + amt   ' accumulate base + extra principal lines
            piTotal = piTotal + amt
            hasPrincipal = True
        ElseIf modFinance.IsLoanInterestCategoryID(catID) Then
            piTotal = piTotal + amt
        End If
    Next i

    ' A payment with no principal is a loan payment only when it pays a row
    ' of the loan's schedule (an interest-only row, or less principal than
    ' scheduled); its principal entry on the loan is then 0.00, as a post
    ' from Schedule & Pay Bills makes it
    If Not hasPrincipal Or principalAmt = 0 Then
        If Trim(amortizationID) = "" Then Exit Function
    End If

    ' --- Write the parent + children (the split writer's rows) ---
    Dim parentID As String
    parentID = WriteSplitRows(fromAccountID, transDate, payee, _
        "Charge", postLines, checkNum, memo, isReconciled, bankRefID, addedIDs)
    If parentID = "" Then
        RemoveAddedRows addedIDs, "WriteLoanPayment"
        Exit Function
    End If

    ' --- Write the loan-side TransferIn ---
    Dim tbl As ListObject
    Set tbl = GetTransactionsTable()
    If tbl Is Nothing Then
        RemoveAddedRows addedIDs, "WriteLoanPayment"
        Exit Function
    End If

    Dim col As TxColIdx
    LoadColIdx tbl, col

    Dim loanTransID As String
    loanTransID = modFinance.GetNextTransactionID()
    If loanTransID = "" Then
        RemoveAddedRows addedIDs, "WriteLoanPayment"
        Exit Function
    End If

    Dim loanRow As ListRow
    Set loanRow = tbl.ListRows.Add
    addedIDs.Add loanTransID
    PopulateTxnRow loanRow, col, _
        loanTransID, "", transDate, loanAccountID, payee, _
        Abs(principalAmt), "TransferIn", CAT_LOAN_PRINCIPAL, parentID, _
        "", "Loan Payment - Principal", False, "", _
        False, 0

    ' --- Mark the amortization row paid ---
    ' Principal beyond the row's scheduled principal is extra principal,
    ' which re-amortizes the rows that follow, exactly as a scheduled
    ' payment with extra principal does; principal below it (less paid than
    ' scheduled) is passed as a negative extra, so the rows that follow are
    ' worked out again from the larger balance left.
    If Trim(amortizationID) <> "" Then
        Dim extraPrin As Double
        Dim schedPrin As Variant
        extraPrin = 0
        schedPrin = modAmortization.GetAmortizationRowPrincipal(amortizationID)
        If IsEmpty(schedPrin) Then
            Debug.Print "WriteLoanPayment: amortization row " & amortizationID & _
                " not found; no extra principal applied."
        Else
            extraPrin = modFinance.AsMoney(principalAmt - CDbl(schedPrin))
            If Abs(extraPrin) < 0.005 Then extraPrin = 0
        End If
        ' A row that could not be marked is said in a message box; the
        ' payment stays entered, as the message says. When the row was
        ' found, MarkAmortizationPaid has said so in its own box already.
        On Error Resume Next
        rowMarked = modAmortization.MarkAmortizationPaid(amortizationID, _
            transDate, modFinance.AsMoney(piTotal), parentID, extraPrin)
        On Error GoTo CleanFail
        If Not rowMarked Then
            Debug.Print "WriteLoanPayment: " & parentID & " was entered, but amortization row " & _
                        amortizationID & " was not marked paid."
            If IsEmpty(schedPrin) Then
                MsgBox "The payment was entered in the register, but its row on the loan's payment schedule " & _
                       "couldn't be marked paid. Check the register before posting it again.", _
                       vbCritical, "Amortization Schedule"
            End If
        End If
    End If

    WriteLoanPayment = parentID
    Exit Function

CleanFail:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "WriteLoanPayment error: " & errNum & " - " & errDesc
    ' Undone in the reverse order of the writes: the amortization row
    ' first, then the rows
    If rowMarked Then
        If Not modAmortization.ReturnAmortizationToUnpaid(amortizationID) Then
            Debug.Print "WriteLoanPayment: amortization row " & amortizationID & _
                        " could not be returned to unpaid."
        End If
    End If
    RemoveAddedRows addedIDs, "WriteLoanPayment"
    WriteLoanPayment = ""
End Function

' ============================================================
' PRIVATE HELPERS
' ============================================================

Private Sub LoadColIdx(ByVal tbl As ListObject, ByRef col As TxColIdx)
    col.transID = tbl.ListColumns("TransID").Index
    col.parentID = tbl.ListColumns("ParentTransID").Index
    col.transDate = tbl.ListColumns("TransDate").Index
    col.accountID = tbl.ListColumns("AccountID").Index
    col.payee = tbl.ListColumns("PayeeName").Index
    col.amount = tbl.ListColumns("Amount").Index
    col.transType = tbl.ListColumns("TransType").Index
    col.categoryID = tbl.ListColumns("CategoryID").Index
    col.linkedID = tbl.ListColumns("LinkedTransID").Index
    col.checkNum = tbl.ListColumns("CheckNumber").Index
    col.memo = tbl.ListColumns("Memo").Index
    col.isRecon = tbl.ListColumns("IsReconciled").Index
    col.reconDate = tbl.ListColumns("ReconciledDate").Index
    col.isSplit = tbl.ListColumns("IsSplitParent").Index
    col.splitTotal = tbl.ListColumns("SplitTotal").Index
    col.bankRefID = tbl.ListColumns("BankRefID").Index
End Sub

Private Sub PopulateTxnRow( _
        ByVal newRow As ListRow, _
        ByRef col As TxColIdx, _
        ByVal pTransID As String, _
        ByVal pParentID As String, _
        ByVal pTransDate As Date, _
        ByVal pAccountID As String, _
        ByVal pPayee As String, _
        ByVal pAmount As Double, _
        ByVal pTransType As String, _
        ByVal pCategoryID As String, _
        ByVal pLinkedID As String, _
        ByVal pCheckNum As String, _
        ByVal pMemo As String, _
        ByVal pIsRecon As Boolean, _
        ByVal pBankRefID As String, _
        ByVal pIsSplit As Boolean, _
        ByVal pSplitTotal As Double)

    With newRow.Range
        .Cells(1, col.transID).Value = pTransID
        .Cells(1, col.parentID).Value = pParentID
        .Cells(1, col.transDate).Value = pTransDate
        .Cells(1, col.accountID).Value = pAccountID
        .Cells(1, col.payee).Value = pPayee
        .Cells(1, col.amount).Value = modFinance.AsMoney(pAmount)   ' Money boundary
        .Cells(1, col.transType).Value = pTransType
        .Cells(1, col.categoryID).Value = pCategoryID
        .Cells(1, col.linkedID).Value = pLinkedID
        .Cells(1, col.checkNum).Value = pCheckNum
        .Cells(1, col.memo).Value = pMemo
        .Cells(1, col.isRecon).Value = pIsRecon
        If pIsRecon Then
            .Cells(1, col.reconDate).Value = pTransDate
        Else
            .Cells(1, col.reconDate).Value = ""
        End If
        .Cells(1, col.isSplit).Value = pIsSplit
        If pIsSplit Then
            .Cells(1, col.splitTotal).Value = modFinance.AsMoney(pSplitTotal)   ' Money boundary
        Else
            .Cells(1, col.splitTotal).Value = ""
        End If
        .Cells(1, col.bankRefID).Value = pBankRefID
    End With
End Sub

Private Function GetTransactionsTable() As ListObject
    On Error Resume Next
    Set GetTransactionsTable = ThisWorkbook _
        .Worksheets(modFinance.SH_TRANSACTIONS) _
        .ListObjects(modFinance.TBL_TRANSACTIONS)
    On Error GoTo 0
End Function

' Returns the txn ID one greater than the given ID, preserving the
' "TXN-NNNNNN" zero-padded format.  Used for paired writes that need
' two consecutive IDs without re-reading the table.
Private Function NextSequentialTxnID(ByVal baseID As String) As String
    Dim errNum As Long
    Dim errDesc As String
    On Error GoTo CleanFail
    Dim n As Long
    n = CLng(Replace(baseID, "TXN-", "")) + 1
    NextSequentialTxnID = "TXN-" & Format(n, "000000")
    modFinance.NoteIDIssued "TXN-", n
    Exit Function
CleanFail:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "NextSequentialTxnID error: " & errNum & " - " & errDesc
    NextSequentialTxnID = ""
End Function

Private Function BuildCCPaymentMemo(ByVal userMemo As String) As String
    Const TAG As String = "(Credit Card Payment)"
    Dim m As String
    m = Trim(userMemo)
    If m = "" Then
        BuildCCPaymentMemo = TAG
    ElseIf InStr(1, m, TAG) > 0 Then
        BuildCCPaymentMemo = m
    Else
        BuildCCPaymentMemo = TAG & " " & m
    End If
End Function
