Attribute VB_Name = "modBankReconciliation"
' ============================================================
' modBankReconciliation
' Bank Reconciliation Management
' ============================================================
' Grid positions derived from BR_GridHeader named range.
' Column positions use 0-based offsets from the grid anchor.
' No hardcoded row numbers or column letters.
' ============================================================

Option Explicit

' Named range for grid anchor (points to first cell of header row)
Private Const BR_GRID_HEADER As String = "BR_GridHeader"

' Maximum data rows in the register grid (the oldest entries are listed)
Private Const REGISTER_MAX_ROWS As Long = 1000

' Column offsets (0-based from the BR_GridHeader column)
Private Const OFF_CHECKNUM As Long = 0     ' Check Number
Private Const OFF_DATE As Long = 1         ' Date
Private Const OFF_PAYEE As Long = 2        ' Payee
Private Const OFF_CHARGE As Long = 3       ' Charge
Private Const OFF_CREDIT As Long = 4       ' Credit
Private Const OFF_CATEGORY As Long = 5     ' Category
Private Const OFF_CLR As Long = 6          ' Clr check box (Excel's own)
Private Const OFF_TRANSID As Long = 7      ' TransID (hidden)
Private Const OFF_ISCLEARED As Long = 8    ' IsCleared (hidden)

' Default category IDs
Private Const DEFAULT_FEES_CATEGORY_ID As String = "CAT-000010"
Private Const DEFAULT_INTEREST_CATEGORY_ID As String = "CAT-000066"
' Statement credits: on a card, loan or HELOC statement a credit is usually
' a reward or a refund; on an asset account's statement it is usually
' interest earned.
Private Const DEFAULT_CREDITS_LIABILITY_CATEGORY_ID As String = "CAT-000120"
Private Const DEFAULT_CREDITS_ASSET_CATEGORY_ID As String = "CAT-000111"

' Module-level variables
Private mCurrentAccountID As String
Private mCurrentAccountName As String
Private mCurrentAccountType As String
Private mPreviousBalance As Double
Private mPreviousStatementDate As Date
Private mAllTransactions As Collection
' The message for an account with more unreconciled entries than the list
' holds, waiting to be shown once the sheet is on screen (ShowListNote)
Private mListNote As String

' ============================================================
' GRID POSITION HELPERS
' ============================================================

Private Function GetGridStartRow() As Long
    GetGridStartRow = Range(BR_GRID_HEADER).row + 1
End Function

Private Function GetGridStartCol() As Long
    GetGridStartCol = Range(BR_GRID_HEADER).Column
End Function

Private Function GetGridEndRow() As Long
    GetGridEndRow = GetGridStartRow() + REGISTER_MAX_ROWS - 1
End Function

' ============================================================
' MAIN REFRESH FUNCTION
' ============================================================

Public Sub RefreshReconciliation(Optional ByVal keepWork As Boolean = False)
    ' Main function to refresh the reconciliation display.
    ' Uses BeginBatch/EndBatch (reentry-counted) for consistent perf.
    ' keepWork (a navigation button arriving on the account already open):
    ' the list is brought up to date, and the entries checked and the
    ' categories, rate, limit and statement figures typed stay. Otherwise an
    ' account other than the one last loaded starts from empty statement
    ' fields, so figures typed for one account never carry to another.

    Dim ws As Worksheet
    Dim keptIDs As Object
    Dim isNewAccount As Boolean
    Dim errNum As Long, errDesc As String

    On Error GoTo ErrorHandler

    modFinance.BeginBatch
    mListNote = ""

    Set ws = ThisWorkbook.Worksheets("Bank Reconciliation")

    ' Get selected account
    Dim accountName As String
    accountName = Nz(ws.Range("ReconcilAccount").Value, "")

    If accountName = "" Or accountName = "Select Account..." Then
        mCurrentAccountID = ""
        mCurrentAccountName = ""
        mCurrentAccountType = ""
        ClearRegisterDisplay
        ClearInputFields
        ApplyWorkingRowsVisibility ws, False
        modFinance.EndBatch
        Exit Sub
    End If

    ' The entries checked before the list is redrawn
    If keepWork Then Set keptIDs = CheckedGridIDs(ws)

    ' A different account than the one last loaded starts from empty
    ' statement fields.
    isNewAccount = False
    If Not keepWork Then
        If StrComp(accountName, mCurrentAccountName, vbTextCompare) <> 0 Then
            isNewAccount = True
            ClearInputFields
        End If
    End If

    ' Set current account
    mCurrentAccountName = accountName
    mCurrentAccountID = GetAccountIDByName(accountName)
    mCurrentAccountType = GetAccountType(mCurrentAccountID)

    If mCurrentAccountID = "" Then
        ClearRegisterDisplay
        ClearInputFields
        ApplyWorkingRowsVisibility ws, False
        modFinance.EndBatch
        Exit Sub
    End If

    ' Set default values; kept work keeps what was chosen and typed
    If Not keepWork Then SetDefaultValues ws

    ' Get previous balance
    mPreviousBalance = GetPreviousBalance(mCurrentAccountID)
    ws.Range("ReconcilPrevBalance").Value = mPreviousBalance

    ' Load unreconciled transactions
    Set mAllTransactions = GetUnreconciledTransactions(mCurrentAccountID)

    ' Reveal the working rows and their buttons now that an account is
    ' active, before the list is written: the list then hides its own rows
    ' below the last entry, where the Clr check boxes would otherwise show
    ApplyWorkingRowsVisibility ws, True

    ' Display transactions (also handles empty-state message), then check
    ' again the entries that were checked and are still listed
    DisplayTransactions ws, mAllTransactions
    If keepWork Then RecheckGridIDs ws, keptIDs

    ' An account loaded with more unreconciled entries than the list holds
    ' is told so once (not on a refresh of the same account)
    If isNewAccount And mAllTransactions.count > REGISTER_MAX_ROWS Then
        mListNote = accountName & " has " & Format(mAllTransactions.count, "#,##0") & _
            " unreconciled transactions; the " & Format(REGISTER_MAX_ROWS, "#,##0") & _
            " oldest are listed. Reconcile your statements in order, oldest first: each " & _
            "Finish makes room for the next ones."
    End If

    ws.Activate

    modFinance.EndBatch

    ' Reset scroll position to top of register, after EndBatch so the
    ' screen is back: ScrollTo makes the scroll at once, or, while a
    ' navigation button holds the screen, when the sheet appears. The
    ' batch is closed, so a failure here is noted, not handled again.
    On Error Resume Next
    modFinance.ScrollTo ws.Range("ReconcilScrollTarget")
    If Err.Number <> 0 Then Debug.Print "RefreshReconciliation: the register was not scrolled to the top - " & Err.description
    On Error GoTo 0
    ' The message waits while a navigation button holds the screen; the
    ' button shows it once the sheet appears
    If Not modFinance.NavHoldRunning() Then ShowListNote
    Exit Sub
ErrorHandler:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.EndBatch
    Debug.Print "RefreshReconciliation error: " & errNum & " - " & errDesc
    MsgBox "The reconciliation couldn't be refreshed because of an unexpected error (" & _
           modFinance.ErrorDetail(errNum, errDesc) & "). Please try again.", vbCritical, "Bank Reconciliation"
End Sub

' ------------------------------------------------------------
' ShowListNote - shows, once, the message RefreshReconciliation left for an
' account with more unreconciled entries than the list holds. Called by
' RefreshReconciliation, or, when a navigation button held the screen while
' the account loaded, by that button once the sheet is on screen.
' ------------------------------------------------------------
Public Sub ShowListNote()
    Dim noteText As String
    If mListNote = "" Then Exit Sub
    noteText = mListNote
    mListNote = ""
    MsgBox noteText, vbInformation, "Bank Reconciliation"
End Sub

' ------------------------------------------------------------
' RecheckGridIDs - after the list is redrawn, checks again every entry that
' was checked before (keptIDs, from CheckedGridIDs) and is still listed.
' ------------------------------------------------------------
Private Sub RecheckGridIDs(ws As Worksheet, keptIDs As Object)
    Dim gc As Long, r As Long
    Dim firstRow As Long
    Dim ids As Variant
    Dim id As String

    If keptIDs Is Nothing Then Exit Sub
    If keptIDs.count = 0 Then Exit Sub

    gc = GetGridStartCol()
    firstRow = GetGridStartRow()
    ids = ws.Range(ws.Cells(firstRow, gc + OFF_TRANSID), _
                   ws.Cells(GetGridEndRow(), gc + OFF_TRANSID)).Value
    For r = 1 To UBound(ids, 1)
        id = modFinance.CellKey(ids(r, 1))
        If id <> "" Then
            If keptIDs.Exists(id) Then
                ws.Cells(firstRow + r - 1, gc + OFF_ISCLEARED).Value = True
                ws.Cells(firstRow + r - 1, gc + OFF_CLR).Value = True
            End If
        End If
    Next r
End Sub

' ------------------------------------------------------------
' HasWorkInProgress - True when the account open on Bank Reconciliation has
' work that loading another account would lose: an entry checked in the
' list, or a statement figure typed (Statement Date, Fees Charged, Interest
' Charged, Misc. Credits, New Statement Balance). The categories, rate and
' limit the sheet fills in itself do not count.
' ------------------------------------------------------------
Public Function HasWorkInProgress() As Boolean
    Dim ws As Worksheet
    Dim fieldNames As Variant
    Dim i As Long

    HasWorkInProgress = False
    If HasClearedTransactions() Then
        HasWorkInProgress = True
        Exit Function
    End If

    Set ws = ThisWorkbook.Worksheets("Bank Reconciliation")
    fieldNames = Array("ReconcilStatementDate", "ReconcilFees", "ReconcilInterestCharged", _
                       "ReconcilOtherCredits", "ReconcilStatementBalance")
    For i = LBound(fieldNames) To UBound(fieldNames)
        If modFinance.CellKey(ws.Range(fieldNames(i)).Value) <> "" Then
            HasWorkInProgress = True
            Exit Function
        End If
    Next i
End Function

' ============================================================
' SET DEFAULT VALUES
' ============================================================

Private Sub SetDefaultValues(ws As Worksheet)
    ' Sets default values when account is selected

    ' Default categories
    ws.Range("ReconcilFeesCategory").Value = GetCategoryName(DEFAULT_FEES_CATEGORY_ID)
    ws.Range("ReconcilInterestCategory").Value = GetCategoryName(DEFAULT_INTEREST_CATEGORY_ID)
    If modFinance.GetAccountClass(mCurrentAccountID) = "Liability" Then
        ws.Range("ReconcilOtherCreditsCategory").Value = GetCategoryName(DEFAULT_CREDITS_LIABILITY_CATEGORY_ID)
    Else
        ws.Range("ReconcilOtherCreditsCategory").Value = GetCategoryName(DEFAULT_CREDITS_ASSET_CATEGORY_ID)
    End If

    ' Credit Card specific defaults
    If mCurrentAccountType = "Credit Card" Then
        Dim intRate As Variant
        Dim creditLimit As Variant

        intRate = GetCreditCardField(mCurrentAccountName, "InterestRate")
        creditLimit = GetCreditCardField(mCurrentAccountName, "CreditLimit")

        If Not IsEmpty(intRate) Then ws.Range("ReconcilIntRate").Value = intRate
        If Not IsEmpty(creditLimit) Then ws.Range("ReconcilCreditLimit").Value = creditLimit
    Else
        ' seed the rate field from tbl_AcctLoan for a HELOC; Empty (and so
        ' blank) for any other loan type or non-loan account.
        Dim helocRate As Variant
        helocRate = GetHELOCRate(mCurrentAccountID)
        If IsEmpty(helocRate) Then
            ws.Range("ReconcilIntRate").Value = ""
        Else
            ws.Range("ReconcilIntRate").Value = helocRate
        End If
        ws.Range("ReconcilCreditLimit").Value = ""
    End If

    ' Category cell -- drives the type-aware decimal format (and any CF / prompt
    ' you key on it): Credit Card vs HELOC vs everything else.
    Dim acctClass As String
    If mCurrentAccountType = "Credit Card" Then
        acctClass = "Credit Card"
    ElseIf Not IsEmpty(GetHELOCRate(mCurrentAccountID)) Then
        acctClass = "HELOC"
    Else
        acctClass = "Other"
    End If
    On Error Resume Next
    ws.Range("ReconcilAcctClass").Value = acctClass
    On Error GoTo 0
End Sub

' ============================================================
' GET PREVIOUS BALANCE
' ============================================================

Private Function GetPreviousBalance(accountID As String) As Double
    ' Returns the previous statement balance or opening balance.
    ' Also stores the most recent statement date in
    ' mPreviousStatementDate for validation in FinishReconciliation.
    ' The reconciliation records are read in one block.

    Dim tbl As ListObject
    Dim body As Variant
    Dim i As Long
    Dim maxDate As Date
    Dim prevBalance As Double
    Dim foundPrevious As Boolean
    Dim completedDate As Date
    Dim stmtDate As Date

    GetPreviousBalance = 0
    foundPrevious = False
    maxDate = DateSerial(1900, 1, 1)
    mPreviousStatementDate = DateSerial(1900, 1, 1)

    Set tbl = modFinance.GetTable(modFinance.TBL_BANK_RECONCIL)

    If Not tbl Is Nothing Then
        Dim colAcctID As Long, colCompleted As Long, colIsCompleted As Long
        Dim colStmtBal As Long, colStmtDate As Long
        colAcctID = tbl.ListColumns("AccountID").Index
        colIsCompleted = tbl.ListColumns("IsCompleted").Index
        colCompleted = tbl.ListColumns("CompletedDate").Index
        colStmtBal = tbl.ListColumns("StatementBalance").Index
        colStmtDate = tbl.ListColumns("StatementDate").Index

        body = modFinance.ReadTableBody(tbl)
        If IsArray(body) Then
            For i = 1 To UBound(body, 1)
                If modFinance.CellKey(body(i, colAcctID)) = accountID Then
                    If modFinance.IsYesOrTrue(body(i, colIsCompleted)) Then
                        completedDate = RecordDateOrBlank(body(i, colCompleted), "Completed Date", accountID)
                        If completedDate > maxDate Then
                            maxDate = completedDate
                            ' A Statement Balance that is not a number is
                            ' read as a blank one
                            If IsNumeric(body(i, colStmtBal)) Then
                                prevBalance = CDbl(body(i, colStmtBal))
                            Else
                                If Not IsEmpty(body(i, colStmtBal)) Then
                                    Debug.Print "GetPreviousBalance: a statement of " & accountID & _
                                                " has a Statement Balance that is not a number; it was read as 0."
                                End If
                                prevBalance = 0
                            End If
                            foundPrevious = True

                            ' Also capture the statement date from this record
                            stmtDate = RecordDateOrBlank(body(i, colStmtDate), "Statement Date", accountID)
                            If stmtDate > mPreviousStatementDate Then
                                mPreviousStatementDate = stmtDate
                            End If
                        End If
                    End If
                End If
            Next i
        End If
    End If

    If Not foundPrevious Then
        prevBalance = GetAccountOpeningBalance(accountID)
    End If

    GetPreviousBalance = prevBalance
End Function

' A date read from a reconciliation record: a date as it is; text that is
' not a date, or an error value, is read as a blank date (the first of
' January 1900, which no record is later than) and printed; anything else
' as before (blank as that same date).
Private Function RecordDateOrBlank(ByVal cellValue As Variant, ByVal fieldName As String, _
                                   ByVal accountID As String) As Date
    If IsDate(cellValue) Then
        RecordDateOrBlank = CDate(cellValue)
    ElseIf isError(cellValue) Then
        Debug.Print "GetPreviousBalance: a statement of " & accountID & " has an error value for its " & _
                    fieldName & "; it was read as blank."
        RecordDateOrBlank = DateSerial(1900, 1, 1)
    ElseIf VarType(cellValue) = vbString Then
        If Len(cellValue) > 0 Then
            Debug.Print "GetPreviousBalance: a statement of " & accountID & " has text that is not a date " & _
                        "for its " & fieldName & "; it was read as blank."
        End If
        RecordDateOrBlank = DateSerial(1900, 1, 1)
    Else
        RecordDateOrBlank = Nz(cellValue, DateSerial(1900, 1, 1))
    End If
End Function

' ============================================================
' GET UNRECONCILED TRANSACTIONS
' ============================================================

Private Function GetUnreconciledTransactions(accountID As String) As Collection
    ' Returns a collection of unreconciled transactions for the account.
    ' The entries are read in one block and the category names once.

    Dim result As Collection
    Dim tbl As ListObject
    Dim body As Variant
    Dim catNames As Object
    Dim i As Long
    Dim parentTransID As String
    Dim item As Object

    Set result = New Collection
    Set GetUnreconciledTransactions = result

    Set tbl = modFinance.GetTable(modFinance.TBL_TRANSACTIONS)
    If tbl Is Nothing Then Exit Function

    body = modFinance.ReadTableBody(tbl)
    If Not IsArray(body) Then Exit Function

    Dim cAcct As Long, cRecon As Long, cParent As Long, cTID As Long
    Dim cTransDate As Long, cPayee As Long, cAmt As Long, cType As Long
    Dim cCat As Long, cCheck As Long, cSplit As Long, cSplitTotal As Long
    cAcct = tbl.ListColumns("AccountID").Index
    cRecon = tbl.ListColumns("IsReconciled").Index
    cParent = tbl.ListColumns("ParentTransID").Index
    cTID = tbl.ListColumns("TransID").Index
    cTransDate = tbl.ListColumns("TransDate").Index
    cPayee = tbl.ListColumns("PayeeName").Index
    cAmt = tbl.ListColumns("Amount").Index
    cType = tbl.ListColumns("TransType").Index
    cCat = tbl.ListColumns("CategoryID").Index
    cCheck = tbl.ListColumns("CheckNumber").Index
    cSplit = tbl.ListColumns("IsSplitParent").Index
    cSplitTotal = tbl.ListColumns("SplitTotal").Index

    Set catNames = modFinance.TableValueMap(modFinance.TBL_CATEGORIES, "CategoryID", "Category")

    ' Loop through transactions
    For i = 1 To UBound(body, 1)
        ' Check if this transaction belongs to the selected account
        If modFinance.CellKey(body(i, cAcct)) = accountID Then

            ' Check if unreconciled
            If Not modFinance.IsYesOrTrue(body(i, cRecon)) Then

                ' Check if this is a child transaction (skip - we only show parents)
                parentTransID = Nz(body(i, cParent), "")
                If parentTransID = "" Then

                    Set item = CreateObject("Scripting.Dictionary")
                    item("TransID") = Nz(body(i, cTID), "")
                    item("TransDate") = Nz(body(i, cTransDate), Date)
                    item("PayeeName") = Nz(body(i, cPayee), "")
                    item("Amount") = Nz(body(i, cAmt), 0)
                    item("TransType") = Nz(body(i, cType), "Charge")
                    item("CategoryID") = Nz(body(i, cCat), "")
                    item("CheckNumber") = Nz(body(i, cCheck), "")
                    item("IsSplitParent") = modFinance.IsYesOrTrue(body(i, cSplit))
                    item("SplitTotal") = Nz(body(i, cSplitTotal), 0)
                    item("IsCleared") = False  ' Staging flag

                    ' Category name: "" for none, the ID when the
                    ' category is not in the list (as GetCategoryName)
                    item("CategoryName") = modFinance.NameFromMap(catNames, CStr(item("CategoryID")))

                    result.Add item
                End If
            End If
        End If
    Next i

    ' Oldest first: by date, then by TransID
    Set GetUnreconciledTransactions = SortTransactionsByDate(result)
End Function

Private Function SortTransactionsByDate(col As Collection) As Collection
    ' Sorts transactions by date, oldest first, and entries of one date by
    ' TransID, ascending, so the list (which shows the oldest entries when
    ' an account has more than it holds) reads in the order the statements
    ' come. A merge sort: its time grows only a little faster than the list,
    ' so an account with years of unreconciled entries still opens at once.
    ' Equal keys keep their table order.
    Dim result As Collection
    Dim arr() As Variant
    Dim sortKey() As Variant
    Dim dateKey() As Long
    Dim order() As Long, merged() As Long
    Dim i As Long, n As Long
    Dim runLen As Long, loIdx As Long, midIdx As Long, hiIdx As Long
    Dim p As Long, q As Long, k As Long
    Dim item As Variant

    Set result = New Collection
    n = col.count

    If n = 0 Then
        Set SortTransactionsByDate = result
        Exit Function
    End If

    ' Copy to arrays for sorting (a date that is not a date sorts first)
    ReDim arr(1 To n)
    ReDim sortKey(1 To n)
    ReDim dateKey(1 To n)
    ReDim order(1 To n)
    ReDim merged(1 To n)
    i = 0
    For Each item In col
        i = i + 1
        Set arr(i) = item
        sortKey(i) = item("TransID")
        If IsDate(item("TransDate")) Then
            dateKey(i) = CLng(CDate(item("TransDate")))
        Else
            dateKey(i) = 0
        End If
        order(i) = i
    Next item

    ' Merge runs of 1, 2, 4, ... entries until one run holds them all
    runLen = 1
    Do While runLen < n
        loIdx = 1
        Do While loIdx <= n
            midIdx = loIdx + runLen - 1
            If midIdx > n Then midIdx = n
            hiIdx = loIdx + 2 * runLen - 1
            If hiIdx > n Then hiIdx = n
            p = loIdx
            q = midIdx + 1
            For k = loIdx To hiIdx
                If p > midIdx Then
                    merged(k) = order(q)
                    q = q + 1
                ElseIf q > hiIdx Then
                    merged(k) = order(p)
                    p = p + 1
                ElseIf dateKey(order(p)) > dateKey(order(q)) Then
                    merged(k) = order(q)
                    q = q + 1
                ElseIf dateKey(order(p)) = dateKey(order(q)) And _
                       sortKey(order(p)) > sortKey(order(q)) Then
                    merged(k) = order(q)
                    q = q + 1
                Else
                    merged(k) = order(p)
                    p = p + 1
                End If
            Next k
            loIdx = hiIdx + 1
        Loop
        For k = 1 To n
            order(k) = merged(k)
        Next k
        runLen = runLen * 2
    Loop

    ' Copy back to collection
    For i = 1 To n
        result.Add arr(order(i))
    Next i

    Set SortTransactionsByDate = result
End Function

' ============================================================
' DISPLAY TRANSACTIONS
' ============================================================

Private Sub DisplayTransactions(ws As Worksheet, transactions As Collection)
    ' Writes ONLY values + visibility.  Native cell formatting + CF rules
    ' on the sheet handle alternating stripes, borders, number formats,
    ' alignment, and split-parent italic. The rows listed are written in
    ' one block, Clr check boxes (FALSE) and hidden columns included; the
    ' caller holds events off, so the boxes fire no change.

    Dim i As Long
    Dim row As Long
    Dim displayCount As Long
    Dim item As Object
    Dim transType As String
    Dim amount As Double
    Dim gc As Long
    Dim listVals() As Variant
    Dim firstOff As Long, lastOff As Long

    ClearRegisterDisplay

    gc = GetGridStartCol()

    If transactions.count = 0 Then
        ' Empty-state: top-left grid cell carries a friendly message.
        ' ClearRegisterDisplay hid all rows -- explicitly show GridStartRow
        ' so the message is visible.
        ws.Rows(GetGridStartRow()).Hidden = False
        ws.Cells(GetGridStartRow(), gc + OFF_PAYEE).Value = _
            ChrW(8505) & " No unreconciled transactions for this account."
        Exit Sub
    End If

    ' The list's columns, Check Number through IsCleared, side by side
    firstOff = OFF_CHECKNUM
    lastOff = OFF_ISCLEARED

    displayCount = transactions.count
    If displayCount > REGISTER_MAX_ROWS Then displayCount = REGISTER_MAX_ROWS
    ReDim listVals(1 To displayCount, 1 To lastOff - firstOff + 1)

    For i = 1 To displayCount
        Set item = transactions(i)
        transType = item("TransType")

        If item("IsSplitParent") Then
            amount = Abs(item("SplitTotal"))
        Else
            amount = Abs(item("Amount"))
        End If

        listVals(i, OFF_CHECKNUM - firstOff + 1) = item("CheckNumber")
        listVals(i, OFF_DATE - firstOff + 1) = item("TransDate")
        listVals(i, OFF_PAYEE - firstOff + 1) = item("PayeeName")

        If transType = "Credit" Or transType = "TransferIn" Then
            listVals(i, OFF_CHARGE - firstOff + 1) = ""
            listVals(i, OFF_CREDIT - firstOff + 1) = amount
        Else
            listVals(i, OFF_CHARGE - firstOff + 1) = amount
            listVals(i, OFF_CREDIT - firstOff + 1) = ""
        End If

        If item("IsSplitParent") Then
            listVals(i, OFF_CATEGORY - firstOff + 1) = "(Split)"
        Else
            listVals(i, OFF_CATEGORY - firstOff + 1) = item("CategoryName")
        End If

        listVals(i, OFF_CLR - firstOff + 1) = False
        listVals(i, OFF_TRANSID - firstOff + 1) = item("TransID")
        listVals(i, OFF_ISCLEARED - firstOff + 1) = False
    Next i

    row = GetGridStartRow()
    ws.Range(ws.Cells(row, gc + firstOff), _
             ws.Cells(row + displayCount - 1, gc + lastOff)).Value = listVals
    row = row + displayCount

    ' Hide unused tail rows
    Dim gridLastRow As Long
    gridLastRow = GetGridStartRow() + REGISTER_MAX_ROWS - 1
    modTheme.HideGridTail ws, GetGridStartRow(), gridLastRow, row - 1
End Sub

Private Sub ClearRegisterDisplay()
    Dim ws As Worksheet
    Dim gc As Long
    Dim gridLastRow As Long

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Bank Reconciliation")
    gc = GetGridStartCol()
    gridLastRow = GetGridEndRow()

    ' Clear visible data columns (CheckNum through Clr)
    modTheme.ResetGridCells ws, GetGridStartRow(), gridLastRow, _
                             gc + OFF_CHECKNUM, gc + OFF_CLR

    ' Clear hidden TransID and IsCleared columns separately (values only)
    ws.Range(ws.Cells(GetGridStartRow(), gc + OFF_TRANSID), _
             ws.Cells(gridLastRow, gc + OFF_ISCLEARED)).ClearContents

    ' Hide all rows -- populate code re-shows as it writes
    modTheme.HideGridTail ws, GetGridStartRow(), gridLastRow, GetGridStartRow() - 1
    On Error GoTo 0
End Sub

' ============================================================
' CLEARED STATUS (the Clr check boxes)
' ============================================================

Public Function ClearedBoxRange() As Range
    ' The list's Clr column: one of Excel's own check boxes on each row.
    Dim ws As Worksheet
    Dim gc As Long
    Set ws = ThisWorkbook.Worksheets("Bank Reconciliation")
    gc = GetGridStartCol()
    Set ClearedBoxRange = ws.Range(ws.Cells(GetGridStartRow(), gc + OFF_CLR), _
                                   ws.Cells(GetGridEndRow(), gc + OFF_CLR))
End Function

Public Sub ClearedBoxChanged(ByVal gridRow As Long)
    ' A Clr check box was clicked, or its cell changed: the entry on that
    ' row is cleared when the box is checked and not cleared otherwise, and
    ' the box shows the same. A row with no entry (the line saying there is
    ' nothing to reconcile) keeps an empty box. A split's lines need no
    ' mark here: Finish reconciles the lines of every checked split with
    ' it. Called by the sheet's change handler with events off; an error is
    ' passed on to that handler, which reports it.
    Dim ws As Worksheet
    Dim gc As Long
    Dim isChecked As Boolean

    Set ws = ThisWorkbook.Worksheets("Bank Reconciliation")
    gc = GetGridStartCol()
    If gridRow < GetGridStartRow() Or gridRow > GetGridEndRow() Then
        Debug.Print "ClearedBoxChanged: row " & gridRow & " is outside the list; nothing changed."
        Exit Sub
    End If

    If Nz(ws.Cells(gridRow, gc + OFF_TRANSID).Value, "") = "" Then
        ws.Cells(gridRow, gc + OFF_CLR).ClearContents
        Exit Sub
    End If

    isChecked = modFinance.IsYesOrTrue(ws.Cells(gridRow, gc + OFF_CLR).Value)
    ws.Cells(gridRow, gc + OFF_CLR).Value = isChecked
    ws.Cells(gridRow, gc + OFF_ISCLEARED).Value = isChecked
End Sub

' ============================================================
' CLEARED TOTALS AND DIFFERENCE
' Native formulas own ReconcilClearedSummary and ReconcilDifference
' (count and sum of the working rows whose IsCleared flag is TRUE,
' and the statement-minus-calculated difference with the liability
' sign taken from the account's type).  VBA reads ReconcilDifference
' when completing a reconciliation and never writes either cell.
' ============================================================

' ============================================================
' CHECK FOR CLEARED TRANSACTIONS
' ============================================================

Private Function HasClearedTransactions() As Boolean
    Dim ws As Worksheet
    Dim i As Long
    Dim gc As Long

    HasClearedTransactions = False

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Bank Reconciliation")
    On Error GoTo 0

    If ws Is Nothing Then Exit Function

    gc = GetGridStartCol()

    For i = GetGridStartRow() To GetGridEndRow()
        If modFinance.IsYesOrTrue(ws.Cells(i, gc + OFF_ISCLEARED).Value) Then
            HasClearedTransactions = True
            Exit Function
        End If
    Next i
End Function

' ============================================================
' FINISH RECONCILIATION
' ============================================================

Public Sub FinishReconciliation()
    Dim ws As Worksheet
    Dim difference As Double
    Dim statementDate As Date
    Dim statementBalance As Double
    Dim finishNote As String
    Dim balanceText As String
    Dim errNum As Long
    Dim errDesc As String
    Dim tblTrans As ListObject
    Dim tblRec As ListObject
    Dim transRowsBefore As Long
    Dim recRowsBefore As Long
    Dim markedUndo As Collection
    Dim cardUndo As Variant
    Dim undoArmed As Boolean
    Dim entryDepth As Long, entryEvents As Boolean

    On Error GoTo ErrorHandler
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents

    Set ws = ThisWorkbook.Worksheets("Bank Reconciliation")

    ' ---- Validation ----
    If mCurrentAccountID = "" Then RecoverOpenAccount ws
    If mCurrentAccountID = "" Then
        MsgBox "Please select an account.", vbExclamation, "Finish"
        Exit Sub
    End If

    If Not IsDate(ws.Range("ReconcilStatementDate").Value) Then
        MsgBox "Please enter a valid statement date.", vbExclamation, "Finish"
        ws.Range("ReconcilStatementDate").Select
        Exit Sub
    End If
    statementDate = CDate(ws.Range("ReconcilStatementDate").Value)

    If mPreviousStatementDate > DateSerial(1900, 1, 1) Then
        If statementDate <= mPreviousStatementDate Then
            MsgBox "The statement date (" & modFinance.FormatDateShort(statementDate) & ") must be " & _
                   "later than the previous reconciliation's statement date (" & _
                   modFinance.FormatDateShort(mPreviousStatementDate) & ")." & vbCrLf & vbCrLf & _
                   "Please correct the statement date and try again.", _
                   vbExclamation, "Invalid Statement Date"
            ws.Range("ReconcilStatementDate").Select
            Exit Sub
        End If
    End If

    ' A statement in the period the last Periodic Rollover archived cannot
    ' be balanced (its entries are archived), and its fees and interest
    ' would be posted into that period. Undo refuses such statements too.
    Dim lastCutoff As Date
    lastCutoff = modRollover.LastRolloverCutoff(False)
    If lastCutoff > 0 And statementDate <= lastCutoff Then
        MsgBox "Statements dated on or before " & modFinance.FormatDateShort(lastCutoff) & _
               " fall in the period the last Periodic Rollover archived, so they can't be " & _
               "reconciled here.", vbExclamation, "Invalid Statement Date"
        ws.Range("ReconcilStatementDate").Select
        Exit Sub
    End If

    ' Read as text first: an error value in the cell is "no balance", never a
    ' comparison that fails.
    balanceText = modFinance.CellKey(ws.Range("ReconcilStatementBalance").Value)
    If balanceText = "" Or Not IsNumeric(balanceText) Then
        MsgBox "Please enter the statement balance.", vbExclamation, "Finish"
        ws.Range("ReconcilStatementBalance").Select
        Exit Sub
    End If
    statementBalance = CDbl(ws.Range("ReconcilStatementBalance").Value)

    ' The statement's other figures must be numbers: a box that holds
    ' anything else (e.g. letters typed in it) is named, and nothing is
    ' recorded. A blank box means none.
    Dim boxNames As Variant, boxLabels As Variant, k As Long
    boxNames = Array("ReconcilFees", "ReconcilInterestCharged", "ReconcilOtherCredits", _
                     "ReconcilIntRate", "ReconcilCreditLimit")
    boxLabels = Array("Fees Charged", "Interest Charged", "Misc. Credits", _
                      "Interest Rate", "Credit Limit")
    For k = LBound(boxNames) To UBound(boxNames)
        If modFinance.NotANumber(ws.Range(CStr(boxNames(k))).Value) Then
            MsgBox boxLabels(k) & " must be a number.", vbExclamation, "Finish"
            ws.Range(CStr(boxNames(k))).Select
            Exit Sub
        End If
    Next k

    ' Fees, interest and credits are entered as amounts above zero: a
    ' negative one would balance the statement but never reach the
    ' register. Interest earned goes in Misc. Credits.
    Dim signNames As Variant, signTexts As Variant
    signNames = Array("ReconcilFees", "ReconcilInterestCharged", "ReconcilOtherCredits")
    signTexts = Array("Fees Charged can't be negative. Enter a refunded fee in Misc. Credits.", _
                      "Interest Charged can't be negative. Enter interest earned in Misc. Credits.", _
                      "Misc. Credits can't be negative. Enter a charge in Fees Charged.")
    For k = LBound(signNames) To UBound(signNames)
        If modFinance.AsMoney(Nz(ws.Range(CStr(signNames(k))).Value, 0)) < 0 Then
            MsgBox signTexts(k), vbExclamation, "Finish"
            ws.Range(CStr(signNames(k))).Select
            Exit Sub
        End If
    Next k

    ' The statement's rate: 100% or more is refused, above 40% asked about
    ' when it differs from the account's own.
    Dim storedRate As Variant, rateRefusal As String
    storedRate = GetCreditCardField(mCurrentAccountName, "InterestRate")
    If IsEmpty(storedRate) Then storedRate = GetHELOCRate(mCurrentAccountID)
    If modFinance.InterestRateRefused(ws.Range("ReconcilIntRate").Value, "Interest Rate", _
                                      storedRate, rateRefusal) Then
        If rateRefusal <> "" Then MsgBox rateRefusal, vbExclamation, "Finish"
        ws.Range("ReconcilIntRate").Select
        Exit Sub
    End If

    ' A reconciliation is finished only at a zero difference; an
    ' unbalanced statement is never recorded as reconciled. The difference
    ' is compared in whole cents: a raw difference of two cent amounts can
    ' fall a hair under one cent.
    difference = modFinance.AsMoney(Nz(ws.Range("ReconcilDifference").Value, 0))
    If difference <> 0 Then
        MsgBox "The difference is " & Format(difference, "#,##0.00") & ". " & _
               "Clear the matching transactions or correct the statement figures " & _
               "until the difference is zero, then click Finish.", _
               vbExclamation, "Unbalanced Reconciliation"
        ws.Range("ReconcilStatementBalance").Select
        Exit Sub
    End If

    ' Validate categories for any auto-posted statement transactions
    ' (pre-BeginBatch so failure paths do not need EndBatch).
    Dim feesAmt As Double, intAmt As Double, credAmt As Double
    feesAmt = Nz(ws.Range("ReconcilFees").Value, 0)
    intAmt = Nz(ws.Range("ReconcilInterestCharged").Value, 0)
    credAmt = Nz(ws.Range("ReconcilOtherCredits").Value, 0)

    If feesAmt > 0 Then
        If GetCategoryIDByName(Nz(ws.Range("ReconcilFeesCategory").Value, "")) = "" Then
            MsgBox "Please select a valid category for the fees charged.", vbExclamation, "Finish"
            ws.Range("ReconcilFeesCategory").Select
            Exit Sub
        End If
    End If
    If intAmt > 0 Then
        If GetCategoryIDByName(Nz(ws.Range("ReconcilInterestCategory").Value, "")) = "" Then
            MsgBox "Please select a valid category for the interest charged.", vbExclamation, "Finish"
            ws.Range("ReconcilInterestCategory").Select
            Exit Sub
        End If
    End If
    If credAmt > 0 Then
        If GetCategoryIDByName(Nz(ws.Range("ReconcilOtherCreditsCategory").Value, "")) = "" Then
            MsgBox "Please select a valid category for the other credits.", vbExclamation, "Finish"
            ws.Range("ReconcilOtherCreditsCategory").Select
            Exit Sub
        End If
    End If

    ' A statement cannot close after today, so a later date is most likely
    ' a slip of the keys. It is asked about once everything else is in
    ' order, with No selected; No returns to the date and records nothing.
    If statementDate > Date Then
        If MsgBox("The Statement Date, " & modFinance.FormatDateShort(statementDate) & _
                  ", is after today. Finish with this date anyway?", _
                  vbYesNo + vbQuestion + vbDefaultButton2, "Finish") = vbNo Then
            ws.Range("ReconcilStatementDate").Select
            Exit Sub
        End If
    End If

    ' ---- Batched work: posting + marking + saving + reset ----
    ' A Finish is all or nothing: if any step up to the card's or HELOC's
    ' details fails, the handler takes back what this Finish wrote
    ' (UndoFinish), so the statement's entries are never left posted with
    ' the statement unfinished, and Finish can simply be clicked again.
    modFinance.BeginBatch

    Set tblTrans = ThisWorkbook.Worksheets(modFinance.SH_TRANSACTIONS).ListObjects(modFinance.TBL_TRANSACTIONS)
    Set tblRec = ThisWorkbook.Worksheets(modFinance.SH_BANK_RECONCILIATIONS).ListObjects(modFinance.TBL_BANK_RECONCIL)
    transRowsBefore = tblTrans.ListRows.count
    recRowsBefore = tblRec.ListRows.count
    Set markedUndo = New Collection
    cardUndo = Empty
    undoArmed = True

    PostStatementTransactions ws, statementDate

    ' Every checked entry, with its split lines, in one pass over the
    ' entries (the checked IDs are read from the grid in one block)
    MarkTransactionReconciled CheckedGridIDs(ws), statementDate, markedUndo

    SaveReconciliationRecord ws, statementDate, statementBalance

    ' A card's rate, limit and statement date; a HELOC's rate, which in
    ' the repayment period recalculates its remaining payments (the
    ' recalculation reports its own failure and passes no error here).
    finishNote = ""
    If mCurrentAccountType = "Credit Card" Then
        UpdateCreditCardFields ws, cardUndo
    ElseIf mCurrentAccountType = "Loan" Then
        finishNote = UpdateHELOCRate(ws)
    End If

    ' The reconciliation is recorded: nothing below passes an error on
    ' (ResetWorksheet traps its own).
    undoArmed = False

    ResetWorksheet

    modFinance.EndBatch

    If finishNote <> "" Then
        MsgBox "Reconciliation complete." & vbCrLf & vbCrLf & finishNote, vbInformation, "Reconciliation"
    Else
        MsgBox "Reconciliation complete.", vbInformation, "Reconciliation"
    End If

    ' Landing on the account field is owned by
    ' ApplyWorkingRowsVisibility (invoked via ResetWorksheet above),
    ' so Cancel, Finish, and the invalid-selection reset land alike.

    Exit Sub

ErrorHandler:
    errNum = Err.Number
    errDesc = Err.description
    ' What this Finish wrote is taken back first, while its batch keeps
    ' events off; then the batch is closed and the sheet protected again
    On Error Resume Next
    If undoArmed Then UndoFinish tblTrans, transRowsBefore, tblRec, recRowsBefore, markedUndo, cardUndo
    On Error GoTo 0
    modFinance.RecoverFromError "FinishReconciliation", errNum, errDesc, entryDepth, entryEvents, ws
    MsgBox "The reconciliation couldn't be finished because of an unexpected error (" & _
           modFinance.ErrorDetail(errNum, errDesc) & "). Please try again.", vbCritical, "Finish"
End Sub

' ------------------------------------------------------------
' UndoFinish - takes back what a Finish that failed part-way wrote, so the
' account is as it was before Finish was clicked: the card's rate, credit
' limit and next statement close date as they were, the reconciliation
' record removed, the entries it marked reconciled put back as they were,
' and the fee, interest and credit entries it posted removed. Run by
' FinishReconciliation's handler before its message; a step that fails is
' noted in the Immediate window and the other steps still run. The entry
' numbers given out are not taken back: a number issued once is never
' issued again.
' ------------------------------------------------------------
Private Sub UndoFinish(tblTrans As ListObject, ByVal transRowsBefore As Long, _
                       tblRec As ListObject, ByVal recRowsBefore As Long, _
                       markedUndo As Collection, ByVal cardUndo As Variant)
    Dim tblCC As ListObject
    Dim entry As Variant
    Dim cRecon As Long, cReconDate As Long
    Dim stepsFailed As Long

    On Error Resume Next
    stepsFailed = 0

    ' The card's details (read before Finish changed them)
    If IsArray(cardUndo) Then
        Err.Clear
        Set tblCC = ThisWorkbook.Worksheets(modFinance.SH_ACCT_CC).ListObjects("tbl_AcctCreditCard")
        With tblCC.ListRows(CLng(cardUndo(0))).Range
            .Cells(1, tblCC.ListColumns("InterestRate").Index).Value = cardUndo(1)
            .Cells(1, tblCC.ListColumns("CreditLimit").Index).Value = cardUndo(2)
            .Cells(1, tblCC.ListColumns("NextStatementCloseDate").Index).Value = cardUndo(3)
        End With
        If Err.Number <> 0 Then
            stepsFailed = stepsFailed + 1
            Debug.Print "UndoFinish: the card's details were not put back - " & Err.Number & " - " & Err.description
        End If
    End If

    ' The reconciliation record
    Err.Clear
    RemoveAddedRows tblRec, recRowsBefore
    If Err.Number <> 0 Then
        stepsFailed = stepsFailed + 1
        Debug.Print "UndoFinish: the reconciliation record was not removed - " & Err.Number & " - " & Err.description
    End If

    ' The entries marked reconciled
    Err.Clear
    If Not markedUndo Is Nothing Then
        If markedUndo.count > 0 Then
            cRecon = tblTrans.ListColumns("IsReconciled").Index
            cReconDate = tblTrans.ListColumns("ReconciledDate").Index
            For Each entry In markedUndo
                tblTrans.DataBodyRange.Cells(CLng(entry(0)), cRecon).Value = entry(1)
                tblTrans.DataBodyRange.Cells(CLng(entry(0)), cReconDate).Value = entry(2)
            Next entry
        End If
    End If
    If Err.Number <> 0 Then
        stepsFailed = stepsFailed + 1
        Debug.Print "UndoFinish: the entries marked reconciled were not all put back - " & Err.Number & " - " & Err.description
    End If

    ' The entries posted from the statement
    Err.Clear
    RemoveAddedRows tblTrans, transRowsBefore
    If Err.Number <> 0 Then
        stepsFailed = stepsFailed + 1
        Debug.Print "UndoFinish: the statement entries posted were not removed - " & Err.Number & " - " & Err.description
    End If

    If stepsFailed = 0 Then
        Debug.Print "UndoFinish: everything the failed Finish wrote was taken back."
    Else
        Debug.Print "UndoFinish: " & stepsFailed & " step(s) could not be taken back; see the lines above."
    End If
    On Error GoTo 0
End Sub

' ------------------------------------------------------------
' RemoveAddedRows - removes, bottom-up, the rows added to a table since it
' held rowsBefore rows. A table that held no row keeps its one row with
' its values emptied (any formula kept), the one-blank-row start its
' readers already pass over.
' ------------------------------------------------------------
Private Sub RemoveAddedRows(tbl As ListObject, ByVal rowsBefore As Long)
    Dim i As Long, c As Long
    Dim keepRows As Long

    keepRows = rowsBefore
    If keepRows < 1 Then keepRows = 1
    For i = tbl.ListRows.count To keepRows + 1 Step -1
        tbl.ListRows(i).Delete
    Next i
    If rowsBefore = 0 Then
        If tbl.ListRows.count = 1 Then
            For c = 1 To tbl.ListColumns.count
                If Not tbl.DataBodyRange.Cells(1, c).HasFormula Then tbl.DataBodyRange.Cells(1, c).ClearContents
            Next c
        End If
    End If
End Sub

Private Sub PostStatementTransactions(ws As Worksheet, statementDate As Date)
    ' Posts auto-generated transactions for fees, interest, and credits

    Dim wsTrans As Worksheet
    Dim tbl As ListObject
    Dim payeeName As String
    Dim feesAmount As Double
    Dim interestAmount As Double
    Dim creditsAmount As Double
    Dim feesCategoryID As String
    Dim interestCategoryID As String
    Dim creditsCategoryID As String

    Set wsTrans = ThisWorkbook.Worksheets("data_trans")
    Set tbl = wsTrans.ListObjects("tbl_Transactions")

    ' The entries are named for the account itself - its account name,
    ' never its institution - as every entry the workbook makes for an
    ' account is (transfers, card and loan payments).
    payeeName = modFinance.GetAccountName(mCurrentAccountID)

    ' Get amounts and categories
    feesAmount = Nz(ws.Range("ReconcilFees").Value, 0)
    interestAmount = Nz(ws.Range("ReconcilInterestCharged").Value, 0)
    creditsAmount = Nz(ws.Range("ReconcilOtherCredits").Value, 0)

    feesCategoryID = GetCategoryIDByName(Nz(ws.Range("ReconcilFeesCategory").Value, ""))
    interestCategoryID = GetCategoryIDByName(Nz(ws.Range("ReconcilInterestCategory").Value, ""))
    creditsCategoryID = GetCategoryIDByName(Nz(ws.Range("ReconcilOtherCreditsCategory").Value, ""))

    ' Post fees if amount > 0
    If feesAmount > 0 Then
        PostTransaction tbl, statementDate, mCurrentAccountID, payeeName, feesAmount, "Charge", feesCategoryID, "Bank fee from statement"
    End If

    ' Post interest charged if amount > 0
    If interestAmount > 0 Then
        PostTransaction tbl, statementDate, mCurrentAccountID, payeeName, interestAmount, "Charge", interestCategoryID, "Interest charge from statement"
    End If

    ' Post credits if amount > 0
    If creditsAmount > 0 Then
        PostTransaction tbl, statementDate, mCurrentAccountID, payeeName, creditsAmount, "Credit", creditsCategoryID, "Statement credit"
    End If
End Sub

Private Sub PostTransaction(tbl As ListObject, transDate As Date, accountID As String, _
                            payeeName As String, amount As Double, transType As String, _
                            categoryID As String, memo As String)
    ' Posts a single transaction and marks it as reconciled

    Dim transID As String
    Dim newRow As ListRow

    transID = GetNextTransactionID()
    Set newRow = tbl.ListRows.Add

    With newRow.Range
        .Cells(1, tbl.ListColumns("TransID").Index).Value = transID
        .Cells(1, tbl.ListColumns("ParentTransID").Index).Value = ""
        .Cells(1, tbl.ListColumns("TransDate").Index).Value = transDate
        .Cells(1, tbl.ListColumns("AccountID").Index).Value = accountID
        .Cells(1, tbl.ListColumns("PayeeName").Index).Value = payeeName
        .Cells(1, tbl.ListColumns("Amount").Index).Value = modFinance.AsMoney(amount)
        .Cells(1, tbl.ListColumns("TransType").Index).Value = transType
        .Cells(1, tbl.ListColumns("CategoryID").Index).Value = categoryID
        .Cells(1, tbl.ListColumns("LinkedTransID").Index).Value = ""
        .Cells(1, tbl.ListColumns("CheckNumber").Index).Value = ""
        .Cells(1, tbl.ListColumns("Memo").Index).Value = memo
        .Cells(1, tbl.ListColumns("IsReconciled").Index).Value = True
        .Cells(1, tbl.ListColumns("ReconciledDate").Index).Value = transDate
        .Cells(1, tbl.ListColumns("IsSplitParent").Index).Value = False
        .Cells(1, tbl.ListColumns("SplitTotal").Index).Value = ""
    End With
End Sub

' ============================================================
' MARK TRANSACTION RECONCILED
' ============================================================

Private Sub MarkTransactionReconciled(clearedIDs As Object, reconcileDate As Date, _
                                      markedUndo As Collection)
    ' Marks every checked entry and its split lines reconciled on the
    ' statement date: the rows of the selected account whose own ID, or
    ' whose parent's ID, is checked. The ID, parent, account and
    ' reconciled columns are read in one block; only the rows marked are
    ' written. Each row's number and its reconciled flag and date as they
    ' were are added to markedUndo before it is written, so a Finish that
    ' fails can put them back (UndoFinish).

    Dim tbl As ListObject
    Dim ids As Variant, parents As Variant, accts As Variant
    Dim oldRecon As Variant, oldDates As Variant
    Dim cRecon As Long, cReconDate As Long
    Dim i As Long

    If clearedIDs Is Nothing Then Exit Sub
    If clearedIDs.count = 0 Then Exit Sub

    Set tbl = ThisWorkbook.Worksheets(modFinance.SH_TRANSACTIONS).ListObjects(modFinance.TBL_TRANSACTIONS)

    ' An empty table has nothing to mark; a missing column is an error,
    ' so the statement is not recorded with its entries left unmarked.
    If tbl.DataBodyRange Is Nothing Then
        Debug.Print "MarkTransactionReconciled: the entries table is empty; nothing marked."
        Exit Sub
    End If
    ids = modFinance.ReadTableColumn(tbl, "TransID")
    parents = modFinance.ReadTableColumn(tbl, "ParentTransID")
    accts = modFinance.ReadTableColumn(tbl, "AccountID")
    If Not IsArray(ids) Then Err.Raise vbObjectError + 513, "MarkTransactionReconciled", "The entries have no TransID column."
    If Not IsArray(parents) Then Err.Raise vbObjectError + 513, "MarkTransactionReconciled", "The entries have no ParentTransID column."
    If Not IsArray(accts) Then Err.Raise vbObjectError + 513, "MarkTransactionReconciled", "The entries have no AccountID column."
    cRecon = tbl.ListColumns("IsReconciled").Index
    cReconDate = tbl.ListColumns("ReconciledDate").Index
    oldRecon = modFinance.ReadTableColumn(tbl, "IsReconciled")
    oldDates = modFinance.ReadTableColumn(tbl, "ReconciledDate")

    For i = 1 To UBound(ids, 1)
        ' Mark if this is a checked transaction or a line of one
        If clearedIDs.Exists(modFinance.CellKey(ids(i, 1))) Or _
           clearedIDs.Exists(modFinance.CellKey(parents(i, 1))) Then
            ' Only mark if in same account
            If modFinance.CellKey(accts(i, 1)) = mCurrentAccountID Then
                If Not markedUndo Is Nothing Then markedUndo.Add Array(i, oldRecon(i, 1), oldDates(i, 1))
                tbl.DataBodyRange.Cells(i, cRecon).Value = True
                tbl.DataBodyRange.Cells(i, cReconDate).Value = reconcileDate
            End If
        End If
    Next i
End Sub

' The IDs of the entries checked in the grid. The block from the grid's
' hidden ID column through its cleared column is read at once.
Private Function CheckedGridIDs(ws As Worksheet) As Object
    Dim d As Object
    Dim gridVals As Variant
    Dim gc As Long, r As Long
    Dim id As String
    Dim firstCol As Long, lastCol As Long

    Set d = CreateObject("Scripting.Dictionary")
    Set CheckedGridIDs = d
    gc = GetGridStartCol()
    If OFF_TRANSID < OFF_ISCLEARED Then
        firstCol = OFF_TRANSID
        lastCol = OFF_ISCLEARED
    Else
        firstCol = OFF_ISCLEARED
        lastCol = OFF_TRANSID
    End If
    gridVals = ws.Range(ws.Cells(GetGridStartRow(), gc + firstCol), _
                        ws.Cells(GetGridEndRow(), gc + lastCol)).Value
    For r = 1 To UBound(gridVals, 1)
        If modFinance.IsYesOrTrue(gridVals(r, OFF_ISCLEARED - firstCol + 1)) Then
            id = modFinance.CellKey(gridVals(r, OFF_TRANSID - firstCol + 1))
            If id <> "" Then
                If Not d.Exists(id) Then d.Add id, True
            End If
        End If
    Next r
End Function

' ============================================================
' SAVE RECONCILIATION RECORD
' ============================================================

Private Sub SaveReconciliationRecord(ws As Worksheet, statementDate As Date, statementBalance As Double)
    ' Saves the reconciliation record to tbl_BankReconcil

    Dim wsReconcil As Worksheet
    Dim tbl As ListObject
    Dim newRow As ListRow
    Dim reconcilID As String

    Set wsReconcil = ThisWorkbook.Worksheets("data_bankrecs")
    Set tbl = wsReconcil.ListObjects("tbl_BankReconcil")

    ' Generate ReconcilID
    reconcilID = "REC-" & Format(Now, "yyyymmddhhmmss")

    Set newRow = tbl.ListRows.Add

    With newRow.Range
        .Cells(1, tbl.ListColumns("ReconcilID").Index).Value = reconcilID
        .Cells(1, tbl.ListColumns("AccountID").Index).Value = mCurrentAccountID
        .Cells(1, tbl.ListColumns("StatementDate").Index).Value = statementDate
        .Cells(1, tbl.ListColumns("StatementBalance").Index).Value = modFinance.AsMoney(statementBalance)
        .Cells(1, tbl.ListColumns("PreviousBalance").Index).Value = modFinance.AsMoney(mPreviousBalance)
        .Cells(1, tbl.ListColumns("InterestCharged").Index).Value = modFinance.AsMoney(Nz(ws.Range("ReconcilInterestCharged").Value, 0))
        .Cells(1, tbl.ListColumns("FeesCharged").Index).Value = modFinance.AsMoney(Nz(ws.Range("ReconcilFees").Value, 0))
        .Cells(1, tbl.ListColumns("OtherCreditsAmount").Index).Value = modFinance.AsMoney(Nz(ws.Range("ReconcilOtherCredits").Value, 0))
        .Cells(1, tbl.ListColumns("NewInterestRate").Index).Value = Nz(ws.Range("ReconcilIntRate").Value, "")
        ' NewCreditLimit: blank means "no limit change" (mixed-type
        ' column by design); round only numeric entries, pass blanks.
        Dim newLimitVal As Variant
        newLimitVal = Nz(ws.Range("ReconcilCreditLimit").Value, "")
        If IsNumeric(newLimitVal) Then
            If CStr(newLimitVal) <> "" Then newLimitVal = modFinance.AsMoney(CDbl(newLimitVal))
        End If
        .Cells(1, tbl.ListColumns("NewCreditLimit").Index).Value = newLimitVal
        .Cells(1, tbl.ListColumns("IsCompleted").Index).Value = True
        .Cells(1, tbl.ListColumns("CompletedDate").Index).Value = statementDate
    End With
End Sub

' ============================================================
' RECONCILIATION HELOC RATE-UPDATE
' ============================================================

Private Function GetHELOCRate(ByVal accountID As String) As Variant
    ' Returns a HELOC's stored InterestRate, or Empty if the account is not a
    ' HELOC. Used to seed the reconciliation rate field for a HELOC statement.
    GetHELOCRate = Empty
    If accountID = "" Then Exit Function
    Dim tbl As ListObject
    Set tbl = modFinance.GetTable("tbl_AcctLoan")
    If tbl Is Nothing Then Exit Function
    Dim i As Long, cAcct As Long, cType As Long, cRate As Long
    cAcct = tbl.ListColumns("AccountID").Index
    cType = tbl.ListColumns("LoanType").Index
    cRate = tbl.ListColumns("InterestRate").Index
    For i = 1 To tbl.ListRows.count
        If Nz(tbl.ListRows(i).Range.Cells(1, cAcct).Value, "") = accountID Then
            If UCase(Trim(CStr(Nz(tbl.ListRows(i).Range.Cells(1, cType).Value, "")))) = "HELOC" Then
                GetHELOCRate = tbl.ListRows(i).Range.Cells(1, cRate).Value
            End If
            Exit Function
        End If
    Next i
End Function

Private Function UpdateHELOCRate(ws As Worksheet) As String
    ' On Finish, records the rate entered on a HELOC's statement. In the
    ' draw period the rate alone changes: interest is computed from the
    ' balance and the rate each time the payment posts. In the repayment
    ' period a changed rate recalculates the remaining payments (the
    ' payment that retires the balance over the remaining payments at the
    ' new rate; paid rows untouched). Returns a sentence for the user, or
    ' "" when the account is not a HELOC or the rate did not change.
    UpdateHELOCRate = ""

    Dim newRate As Variant
    newRate = ws.Range("ReconcilIntRate").Value
    If IsEmpty(newRate) Or Not IsNumeric(newRate) Then Exit Function

    Dim tbl As ListObject
    Set tbl = modFinance.GetTable(modFinance.TBL_LOAN)
    If tbl Is Nothing Then Exit Function

    Dim i As Long, cAcct As Long, cType As Long, cRate As Long
    Dim oldRate As Double
    cAcct = tbl.ListColumns("AccountID").Index
    cType = tbl.ListColumns("LoanType").Index
    cRate = tbl.ListColumns("InterestRate").Index
    For i = 1 To tbl.ListRows.count
        If Nz(tbl.ListRows(i).Range.Cells(1, cAcct).Value, "") = mCurrentAccountID Then
            If UCase(Trim(CStr(Nz(tbl.ListRows(i).Range.Cells(1, cType).Value, "")))) <> "HELOC" Then Exit Function
            oldRate = CDbl(Nz(tbl.ListRows(i).Range.Cells(1, cRate).Value, 0))
            If Abs(CDbl(newRate) - oldRate) < 0.0000005 Then Exit Function
            UpdateHELOCRate = modAmortization.ReamortizeHELOCAtRate(mCurrentAccountID, CDbl(newRate))
            Exit Function
        End If
    Next i
End Function

' ============================================================
' UNDO LAST RECONCILIATION
' ============================================================
' Assigned to btnRecUndo on 'Bank Reconciliation'. Acts on the selected
' account's most recent completed reconciliation (by statement date):
' every entry that reconciliation marked - the ones checked and the fee,
' interest and credit entries it posted - returns to unreconciled, and
' the reconciliation record is removed, so the previous balance and
' Account Manager's Last Reconciled fall back to the statement before.
' Nothing is deleted from the register. The rate and credit limit
' entered at the time stay as they are. A card's next statement close
' date, while it still holds what that Finish wrote, goes back to one
' month after the statement before (it is emptied when there is none).
' Each click walks back one more statement.
' ============================================================
Public Sub UndoLastReconciliation()
    Dim ws As Worksheet
    Dim tblRec As ListObject, tblTrans As ListObject
    Dim i As Long
    Dim recIdx As Long
    Dim stmtDate As Date, haveStmt As Boolean
    Dim entryCount As Long
    Dim batchStarted As Boolean
    Dim lastCut As Date
    Dim prevStmt As Date, havePrev As Boolean
    Dim errNum As Long, errDesc As String
    Dim recBody As Variant, transBody As Variant
    Dim markedRows As Collection

    On Error GoTo ErrorHandler

    Set ws = ThisWorkbook.Worksheets("Bank Reconciliation")

    If mCurrentAccountID = "" Then RecoverOpenAccount ws
    If mCurrentAccountID = "" Then
        MsgBox "Select the account first, then click Undo Last Reconciliation.", _
               vbExclamation, "Undo Last Reconciliation"
        Exit Sub
    End If

    Set tblRec = modFinance.GetTable(modFinance.TBL_BANK_RECONCIL)
    Set tblTrans = modFinance.GetTable(modFinance.TBL_TRANSACTIONS)
    If tblRec Is Nothing Or tblTrans Is Nothing Then
        Debug.Print "UndoLastReconciliation: a table was not found; nothing undone."
        MsgBox "The reconciliation records could not be found.", vbExclamation, "Undo Last Reconciliation"
        Exit Sub
    End If

    ' ---- The account's most recent completed reconciliation ----
    Dim cRecAcct As Long, cRecDone As Long, cRecStmt As Long
    cRecAcct = tblRec.ListColumns("AccountID").Index
    cRecDone = tblRec.ListColumns("IsCompleted").Index
    cRecStmt = tblRec.ListColumns("StatementDate").Index

    ' The records and the entries are each read in one block.
    recBody = modFinance.ReadTableBody(tblRec)
    recIdx = 0
    haveStmt = False
    If IsArray(recBody) Then
        For i = 1 To UBound(recBody, 1)
            If modFinance.CellKey(recBody(i, cRecAcct)) = mCurrentAccountID Then
                If modFinance.IsYesOrTrue(recBody(i, cRecDone)) Then
                    If IsDate(recBody(i, cRecStmt)) Then
                        If Not haveStmt Then
                            stmtDate = CDate(recBody(i, cRecStmt))
                            recIdx = i
                            haveStmt = True
                        ElseIf CDate(recBody(i, cRecStmt)) >= stmtDate Then
                            stmtDate = CDate(recBody(i, cRecStmt))
                            recIdx = i
                        End If
                    End If
                End If
            End If
        Next i
    End If

    If recIdx = 0 Then
        MsgBox mCurrentAccountName & " has no completed reconciliation to undo.", _
               vbInformation, "Undo Last Reconciliation"
        Exit Sub
    End If

    ' ---- A statement that reaches into a rolled-over period is not
    ' undone: its entries from those days are archived, so it could never
    ' be checked and balanced again. That is a statement dated on or before
    ' the last rollover's cutoff, or one whose period began on or before
    ' it (the account's statement before it is dated before the cutoff). ----
    lastCut = modRollover.LastRolloverCutoff(False)
    If lastCut > 0 Then
        havePrev = False
        For i = 1 To UBound(recBody, 1)
            If i <> recIdx Then
                If modFinance.CellKey(recBody(i, cRecAcct)) = mCurrentAccountID Then
                    If modFinance.IsYesOrTrue(recBody(i, cRecDone)) Then
                        If IsDate(recBody(i, cRecStmt)) Then
                            If CDate(recBody(i, cRecStmt)) < stmtDate Then
                                If Not havePrev Then
                                    prevStmt = CDate(recBody(i, cRecStmt))
                                    havePrev = True
                                ElseIf CDate(recBody(i, cRecStmt)) > prevStmt Then
                                    prevStmt = CDate(recBody(i, cRecStmt))
                                End If
                            End If
                        End If
                    End If
                End If
            End If
        Next i
        If stmtDate <= lastCut Or (havePrev And prevStmt < lastCut) Then
            MsgBox "The statement dated " & modFinance.FormatDateShort(stmtDate) & _
                   " covers days on or before " & modFinance.FormatDateShort(lastCut) & _
                   ", the last rollover's cutoff. Its entries from those days are in the " & _
                   "rollover's archive copy, so this reconciliation cannot be undone.", _
                   vbExclamation, "Undo Last Reconciliation"
            Exit Sub
        End If
    End If

    ' ---- The entries that reconciliation marked. The count is of
    ' register lines (a split's lines go with their parent). ----
    Dim cAcct As Long, cRecon As Long, cReconDate As Long, cParent As Long
    cAcct = tblTrans.ListColumns("AccountID").Index
    cRecon = tblTrans.ListColumns("IsReconciled").Index
    cReconDate = tblTrans.ListColumns("ReconciledDate").Index
    cParent = tblTrans.ListColumns("ParentTransID").Index

    entryCount = 0
    Set markedRows = New Collection
    transBody = modFinance.ReadTableBody(tblTrans)
    If IsArray(transBody) Then
        For i = 1 To UBound(transBody, 1)
            If EntryReconciledOn(transBody(i, cAcct), transBody(i, cRecon), _
                                 transBody(i, cReconDate), stmtDate) Then
                markedRows.Add i
                If modFinance.CellKey(transBody(i, cParent)) = "" Then
                    entryCount = entryCount + 1
                End If
            End If
        Next i
    End If

    ' Checks made toward the current statement are rebuilt away by the
    ' refresh that follows; say so before they go.
    Dim confirmText As String, entryText As String
    If entryCount = 1 Then
        entryText = "Its 1 entry returns to unreconciled"
    Else
        entryText = "Its " & entryCount & " entries return to unreconciled"
    End If
    confirmText = "Undo the reconciliation of " & mCurrentAccountName & " for the statement dated " & _
                  modFinance.FormatDateShort(stmtDate) & "?" & vbCrLf & vbCrLf & _
                  entryText & "; nothing is deleted."
    If HasClearedTransactions() Then
        confirmText = confirmText & vbCrLf & vbCrLf & _
                      "The entries you have checked for the current statement will be unchecked."
    End If
    If MsgBox(confirmText, vbYesNo + vbQuestion, "Undo Last Reconciliation") = vbNo Then Exit Sub

    modFinance.BeginBatch
    batchStarted = True

    ' A card's next statement close date goes back first, so a failure
    ' there leaves the reconciliation as it was. It follows the statement
    ' that is the card's latest once this one is undone.
    If mCurrentAccountType = "Credit Card" Then
        RestoreCardCloseDate stmtDate, _
            StatementBefore(recBody, recIdx, cRecAcct, cRecDone, cRecStmt)
    End If

    ' The rows found above (nothing can change them while the question
    ' is on screen)
    Dim rowNum As Variant
    For Each rowNum In markedRows
        tblTrans.DataBodyRange.Cells(rowNum, cRecon).Value = False
        tblTrans.DataBodyRange.Cells(rowNum, cReconDate).Value = ""
    Next rowNum

    tblRec.ListRows(recIdx).Delete

    modFinance.EndBatch
    batchStarted = False

    ' The previous balance, the statement date check and the list of
    ' unreconciled entries all come from the tables; rebuild them.
    RefreshReconciliation

    If entryCount = 1 Then
        entryText = "1 entry returned to unreconciled"
    Else
        entryText = entryCount & " entries returned to unreconciled"
    End If
    MsgBox "Reconciliation undone: " & entryText & ". " & _
           "The previous balance now shows the statement before it.", _
           vbInformation, "Undo Last Reconciliation"
    Exit Sub

ErrorHandler:
    errNum = Err.Number
    errDesc = Err.description
    On Error Resume Next
    If batchStarted Then modFinance.EndBatch
    Debug.Print "UndoLastReconciliation error: " & errNum & " - " & errDesc
    MsgBox "The reconciliation couldn't be undone because of an unexpected error (" & _
           modFinance.ErrorDetail(errNum, errDesc) & "). Please try again.", _
           vbCritical, "Undo Last Reconciliation"
End Sub

' ------------------------------------------------------------
' StatementBefore - the latest statement date among the selected
' account's other completed reconciliations: the statement that is its
' latest once the one in skipRow is undone. Empty when the account has
' no other. recBody is the block read of the reconciliation records;
' colAcct, colDone and colStmt are its account, completed and statement
' date columns.
' ------------------------------------------------------------
Private Function StatementBefore(ByRef recBody As Variant, ByVal skipRow As Long, _
                                 ByVal colAcct As Long, ByVal colDone As Long, _
                                 ByVal colStmt As Long) As Variant
    Dim i As Long
    Dim latestStmt As Variant

    latestStmt = Empty
    If IsArray(recBody) Then
        For i = 1 To UBound(recBody, 1)
            If i <> skipRow Then
                If modFinance.CellKey(recBody(i, colAcct)) = mCurrentAccountID Then
                    If modFinance.IsYesOrTrue(recBody(i, colDone)) Then
                        If IsDate(recBody(i, colStmt)) Then
                            If IsEmpty(latestStmt) Then
                                latestStmt = CDate(recBody(i, colStmt))
                            ElseIf CDate(recBody(i, colStmt)) > latestStmt Then
                                latestStmt = CDate(recBody(i, colStmt))
                            End If
                        End If
                    End If
                End If
            End If
        Next i
    End If
    StatementBefore = latestStmt
End Function

' ------------------------------------------------------------
' RestoreCardCloseDate - the reverse of what Finish did to the open
' card's next statement close date. Finish moves it to one month after
' the statement; when it still holds exactly that, it goes back to one
' month after the statement before (stmtBefore), which is what Finish
' wrote when that statement was finished. With no statement before
' (stmtBefore is not a date) the date is emptied: what the card held
' before its first statement is kept nowhere, and one month after a
' statement that no longer exists would be wrong. A date the user has
' changed since is left alone, and so are a saved value that is empty
' or not a date and a card with no details row. An error passes to the
' caller.
' ------------------------------------------------------------
Private Sub RestoreCardCloseDate(ByVal stmtDate As Date, ByVal stmtBefore As Variant)
    Dim tblCC As ListObject
    Dim cardRow As Long
    Dim closeCell As Range

    Set tblCC = modFinance.GetTable("tbl_AcctCreditCard")
    If tblCC Is Nothing Then
        Debug.Print "RestoreCardCloseDate: tbl_AcctCreditCard was not found; the date was left as it is."
        Exit Sub
    End If
    cardRow = modFinance.FindTableRow(tblCC, "AccountID", mCurrentAccountID)
    If cardRow = 0 Then
        Debug.Print "RestoreCardCloseDate: " & mCurrentAccountID & " has no card details row; nothing changed."
        Exit Sub
    End If

    Set closeCell = tblCC.DataBodyRange.Cells(cardRow, tblCC.ListColumns("NextStatementCloseDate").Index)
    If Not IsDate(closeCell.Value) Then
        Debug.Print "RestoreCardCloseDate: " & mCurrentAccountID & " has no next statement close date saved; nothing changed."
        Exit Sub
    End If
    If DateDiff("d", DateAdd("m", 1, stmtDate), CDate(closeCell.Value)) <> 0 Then
        Debug.Print "RestoreCardCloseDate: the next statement close date of " & mCurrentAccountID & _
                    " is not the one Finish wrote; it was left as it is."
        Exit Sub
    End If
    If IsDate(stmtBefore) Then
        closeCell.Value = DateAdd("m", 1, CDate(stmtBefore))
    Else
        closeCell.Value = ""
    End If
End Sub

' True when the register row belongs to the selected account and was
' reconciled on the given statement date.
Private Function EntryReconciledOn(ByVal acctVal As Variant, ByVal reconVal As Variant, _
                                   ByVal reconDateVal As Variant, ByVal stmtDate As Date) As Boolean
    ' From one register row's account, reconciled flag and reconciled date.
    EntryReconciledOn = False
    If modFinance.CellKey(acctVal) <> mCurrentAccountID Then Exit Function
    If Not modFinance.IsYesOrTrue(reconVal) Then Exit Function
    If Not IsDate(reconDateVal) Then Exit Function
    EntryReconciledOn = (DateDiff("d", CDate(reconDateVal), stmtDate) = 0)
End Function

' ============================================================
' UPDATE CREDIT CARD FIELDS
' ============================================================

Private Sub UpdateCreditCardFields(ws As Worksheet, ByRef cardUndo As Variant)
    ' Records the statement's rate, credit limit and next statement close
    ' date on the card. cardUndo receives the card's row and the three
    ' values as they were, before any is written, so a Finish that fails
    ' can put them back (UndoFinish).
    Dim wsCC As Worksheet
    Dim tbl As ListObject
    Dim i As Long
    Dim newRate As Variant
    Dim newLimit As Variant
    Dim statementDate As Variant

    On Error Resume Next
    Set wsCC = ThisWorkbook.Worksheets("data_accts_cc")
    Set tbl = wsCC.ListObjects("tbl_AcctCreditCard")
    On Error GoTo 0

    If tbl Is Nothing Then Exit Sub

    newRate = ws.Range("ReconcilIntRate").Value
    newLimit = ws.Range("ReconcilCreditLimit").Value
    statementDate = ws.Range("ReconcilStatementDate").Value

    For i = 1 To tbl.ListRows.count
        If Nz(tbl.ListRows(i).Range.Cells(1, tbl.ListColumns("AccountID").Index).Value, "") = mCurrentAccountID Then
            cardUndo = Array(i, _
                tbl.ListRows(i).Range.Cells(1, tbl.ListColumns("InterestRate").Index).Value, _
                tbl.ListRows(i).Range.Cells(1, tbl.ListColumns("CreditLimit").Index).Value, _
                tbl.ListRows(i).Range.Cells(1, tbl.ListColumns("NextStatementCloseDate").Index).Value)
            If Not IsEmpty(newRate) And IsNumeric(newRate) Then
                tbl.ListRows(i).Range.Cells(1, tbl.ListColumns("InterestRate").Index).Value = newRate
            End If
            If Not IsEmpty(newLimit) And IsNumeric(newLimit) Then
                tbl.ListRows(i).Range.Cells(1, tbl.ListColumns("CreditLimit").Index).Value = modFinance.AsMoney(newLimit)
            End If
            ' Advance NextStatementCloseDate by 1 month from this statement
            If IsDate(statementDate) Then
                tbl.ListRows(i).Range.Cells(1, tbl.ListColumns("NextStatementCloseDate").Index).Value = _
                    DateAdd("m", 1, CDate(statementDate))
            End If
            Exit For
        End If
    Next i
End Sub

' CANCEL RECONCILIATION
' ============================================================

Public Sub CancelReconciliation()
    ' Cancels the reconciliation and resets the worksheet
    Dim errNum As Long, errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean

    On Error GoTo CancelFail
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents

    If HasClearedTransactions() Then
        If MsgBox("This will clear all reconciliation progress. Continue?", _
                   vbYesNo + vbQuestion, "Confirm Cancel") = vbNo Then
            Exit Sub
        End If
    End If

    ResetWorksheet
    Exit Sub

CancelFail:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "CancelReconciliation", errNum, errDesc, entryDepth, entryEvents, _
                                ThisWorkbook.Worksheets("Bank Reconciliation")
    MsgBox "The reconciliation couldn't be canceled because of an unexpected error (" & _
           modFinance.ErrorDetail(errNum, errDesc) & "). Please try again.", _
           vbCritical, "Cancel"
End Sub

' ------------------------------------------------------------
' RecoverOpenAccount - after a reset of the macros (End clicked on Excel's
' own run-time error message, or the code edited) the account open on the
' sheet is forgotten while the sheet still shows it. It is loaded again,
' keeping the entries checked and the figures typed, so Finish and Undo
' Last Reconciliation carry on with it.
' ------------------------------------------------------------
Private Sub RecoverOpenAccount(ws As Worksheet)
    Dim shownName As String
    shownName = modFinance.CellKey(ws.Range("ReconcilAccount").Value)
    If shownName = "" Or shownName = "Select Account..." Then Exit Sub
    Debug.Print "RecoverOpenAccount: the macros were reset; " & shownName & _
                " is loaded again with its checked entries and typed figures kept."
    RefreshReconciliation True
End Sub

' ============================================================
' RESET WORKSHEET
' ============================================================

Public Sub ResetWorksheet()
    ' Resets the worksheet to initial state

    Dim ws As Worksheet

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Bank Reconciliation")

    modFinance.BeginBatch

    With ws
        ' Clear account selection
        .Range("ReconcilAccount").Value = "Select Account..."

        ' Clear input fields
        .Range("ReconcilStatementDate").Value = ""
        .Range("ReconcilPrevBalance").Value = ""
        .Range("ReconcilFees").Value = ""
        .Range("ReconcilFeesCategory").Value = ""
        .Range("ReconcilInterestCharged").Value = ""
        .Range("ReconcilInterestCategory").Value = ""
        .Range("ReconcilIntRate").Value = ""
        .Range("ReconcilOtherCredits").Value = ""
        .Range("ReconcilOtherCreditsCategory").Value = ""
        .Range("ReconcilCreditLimit").Value = ""
        .Range("ReconcilStatementBalance").Value = ""
        .Range("ReconcilAcctClass").Value = "Other"

    End With

    ' Clear register
    ClearRegisterDisplay

    ' Hide the working rows and their buttons (no account selected)
    ApplyWorkingRowsVisibility ws, False

    ' Reset module variables
    mCurrentAccountID = ""
    mCurrentAccountName = ""
    mCurrentAccountType = ""
    mPreviousBalance = 0
    Set mAllTransactions = Nothing

    modFinance.EndBatch
    On Error GoTo 0
End Sub

Private Sub ApplyWorkingRowsVisibility(ws As Worksheet, ByVal showRows As Boolean)
    ' The reconciliation working region (named range covering its
    ' rows) and the Cancel/Finish/Undo buttons are visible only while
    ' an account is selected.  Row hiding replaces the retired CF rule
    ' that merely blanked the region visually; the buttons are set
    ' explicitly even though they sit inside the region.
    '
    ' Landing: whenever the region HIDES, the selection is parked on
    ' the account field with the window at its left edge - Excel
    ' leaves the active cell in place when its row hides, so a cursor
    ' left inside the region would sit on an invisible cell.  The
    ' account field's row is in the frozen header pane, always in
    ' view.  Only acts when this sheet is active (never steals
    ' activation).
    On Error Resume Next
    modFinance.UnprotectSheet ws
    ws.Range("ReconcilWorkingRows").EntireRow.Hidden = Not showRows
    ws.Shapes("btnRecCancel").visible = showRows
    ws.Shapes("btnRecFinish").visible = showRows
    ws.Shapes("btnRecUndo").visible = showRows
    modFinance.ReprotectSheet ws
    ' The form's rows changed: whether it stays frozen above the list is
    ' decided again for the window.
    modView.FitFreezeToWindow ws

    If Not showRows Then
        If ActiveSheet Is ws Then
            ActiveWindow.ScrollColumn = 1
            ws.Range("ReconcilAccount").Select
        End If
    End If
    On Error GoTo 0
End Sub

' ============================================================
' CLEAR INPUT FIELDS
' ============================================================

Private Sub ClearInputFields()
    ' Clears input fields but keeps account selection

    Dim ws As Worksheet

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Bank Reconciliation")

    With ws
        .Range("ReconcilStatementDate").Value = ""
        .Range("ReconcilPrevBalance").Value = ""
        .Range("ReconcilFees").Value = ""
        .Range("ReconcilFeesCategory").Value = ""
        .Range("ReconcilInterestCharged").Value = ""
        .Range("ReconcilInterestCategory").Value = ""
        .Range("ReconcilIntRate").Value = ""
        .Range("ReconcilOtherCredits").Value = ""
        .Range("ReconcilOtherCreditsCategory").Value = ""
        .Range("ReconcilCreditLimit").Value = ""
        .Range("ReconcilStatementBalance").Value = ""

    End With
    On Error GoTo 0
End Sub

' ============================================================
' HELPER FUNCTIONS
' ============================================================

Private Function GetCreditCardField(accountName As String, fieldName As String) As Variant
    ' Gets a field value from tbl_AcctCreditCard by account name
    ' Resolves AccountName to AccountID first (no AccountName column in the CC table)

    Dim ws As Worksheet
    Dim tbl As ListObject
    Dim i As Long
    Dim accountID As String

    GetCreditCardField = Empty
    If accountName = "" Then Exit Function

    ' Resolve account name to ID
    accountID = modFinance.GetAccountIDByName(accountName)
    If accountID = "" Then Exit Function

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("data_accts_cc")
    Set tbl = ws.ListObjects("tbl_AcctCreditCard")
    On Error GoTo 0

    If tbl Is Nothing Then Exit Function

    For i = 1 To tbl.ListRows.count
        If Nz(tbl.ListRows(i).Range.Cells(1, tbl.ListColumns("AccountID").Index).Value, "") = accountID Then
            GetCreditCardField = tbl.ListRows(i).Range.Cells(1, tbl.ListColumns(fieldName).Index).Value
            Exit Function
        End If
    Next i
End Function

' Returns INDIVIDUAL alerts for open accounts of type Checking, Savings, or
' Credit Card whose most recent completed reconciliation is more than 45 days
' old. If an account has never been reconciled AND was opened > 45 days ago,
' the alert fires using OpeningDate as the baseline.
Public Function CollectReconOverdueAlerts() As Collection
    Dim result As Collection
    Set result = New Collection
    Set CollectReconOverdueAlerts = result

    Const RECON_OVERDUE_DAYS As Long = 45

    Dim tblAccts As ListObject
    Set tblAccts = modFinance.GetTable("tbl_Accounts")
    If tblAccts Is Nothing Then Exit Function
    If tblAccts.ListRows.count = 0 Then Exit Function

    Dim todayDate As Date
    todayDate = CDate(ThisWorkbook.names("Config_TodayNonVol").RefersToRange.Value)

    Dim colAcctID As Long, colAcctName As Long, colAcctType As Long
    Dim colIsClosed As Long, colOpeningDate As Long
    colAcctID = tblAccts.ListColumns("AccountID").Index
    colAcctName = tblAccts.ListColumns("AccountName").Index
    colAcctType = tblAccts.ListColumns("AccountType").Index
    colIsClosed = tblAccts.ListColumns("IsClosed").Index
    colOpeningDate = tblAccts.ListColumns("OpeningDate").Index

    Dim tplAccts As Long: tplAccts = modFinance.DetectTemplateRow(tblAccts)

    ' Each account's latest completed reconciliation
    Dim lastRecon As Object
    Set lastRecon = LastReconciledDates()

    Dim i As Long
    Dim acctID As String, acctName As String, acctType As String
    Dim isClosed As Boolean
    Dim openingDate As Variant
    Dim lastReconDate As Date, hasRecon As Boolean
    Dim daysSince As Long, shouldAlert As Boolean

    For i = 1 To tblAccts.ListRows.count
        If i <> tplAccts Then
            acctType = CStr(modFinance.Nz(tblAccts.ListRows(i).Range.Cells(1, colAcctType).Value, ""))

            ' Scope: Checking, Savings, Credit Card only
            If acctType = "Checking" Or acctType = "Savings" Or acctType = "Credit Card" Then
                isClosed = modFinance.IsYesOrTrue(tblAccts.ListRows(i).Range.Cells(1, colIsClosed).Value)

                If Not isClosed Then
                    acctID = CStr(modFinance.Nz(tblAccts.ListRows(i).Range.Cells(1, colAcctID).Value, ""))
                    If acctID <> "" Then
                        acctName = CStr(modFinance.Nz(tblAccts.ListRows(i).Range.Cells(1, colAcctName).Value, acctID))
                        openingDate = tblAccts.ListRows(i).Range.Cells(1, colOpeningDate).Value

                        ' Find latest completed reconciliation for this account
                        lastReconDate = 0
                        hasRecon = False

                        If lastRecon.Exists(acctID) Then
                            lastReconDate = lastRecon(acctID)
                            hasRecon = True
                        End If

                        ' Determine alert condition
                        shouldAlert = False
                        daysSince = 0

                        If hasRecon Then
                            daysSince = todayDate - lastReconDate
                            If daysSince > RECON_OVERDUE_DAYS Then shouldAlert = True
                        ElseIf IsDate(openingDate) Then
                            ' Never reconciled - use OpeningDate as baseline
                            daysSince = todayDate - CDate(openingDate)
                            If daysSince > RECON_OVERDUE_DAYS Then shouldAlert = True
                        End If

                        If shouldAlert Then
                            Dim msg As String, alertID As String
                            msg = acctName & " has not been reconciled to a bank statement in " & _
                                  daysSince & " days."
                            ' One ID until the account is next reconciled, so a
                            ' dismissal lasts that long
                            If hasRecon Then
                                alertID = "RECON-OVERDUE-" & acctID & "-" & Format(lastReconDate, "yyyymmdd")
                            Else
                                alertID = "RECON-OVERDUE-" & acctID & "-NEVER"
                            End If
                            result.Add modAlerts.NewAlertRecord( _
                                modAlerts.ALERT_PRIORITY_LOW, "Recon", msg, alertID)
                        End If
                    End If
                End If
            End If
        End If
    Next i
End Function

' Each account's latest completed reconciliation: AccountID -> the date it
' was completed (the statement's date), from one pass over the
' reconciliation records read in one block. Empty when there are none or
' the table can't be found. The reconciliation reminder and the rollover
' reminder both read it.
Public Function LastReconciledDates() As Object
    Dim lastRecon As Object
    Dim tblRec As ListObject
    Dim colRecAcctID As Long, colRecIsCompleted As Long, colRecCompletedDate As Long
    Dim tplRec As Long
    Dim recBody As Variant
    Dim recKey As String
    Dim recDone As Variant
    Dim jr As Long

    Set lastRecon = CreateObject("Scripting.Dictionary")
    Set LastReconciledDates = lastRecon

    Set tblRec = modFinance.GetTable("tbl_BankReconcil")
    If tblRec Is Nothing Then Exit Function
    colRecAcctID = tblRec.ListColumns("AccountID").Index
    colRecIsCompleted = tblRec.ListColumns("IsCompleted").Index
    colRecCompletedDate = tblRec.ListColumns("CompletedDate").Index
    tplRec = modFinance.DetectTemplateRow(tblRec)

    recBody = modFinance.ReadTableBody(tblRec)
    If Not IsArray(recBody) Then Exit Function
    For jr = 1 To UBound(recBody, 1)
        If jr <> tplRec Then
            recKey = modFinance.CellKey(recBody(jr, colRecAcctID))
            If recKey <> "" Then
                If modFinance.IsYesOrTrue(recBody(jr, colRecIsCompleted)) Then
                    recDone = recBody(jr, colRecCompletedDate)
                    If IsDate(recDone) Then
                        If Not lastRecon.Exists(recKey) Then
                            lastRecon.Add recKey, CDate(recDone)
                        ElseIf CDate(recDone) > lastRecon(recKey) Then
                            lastRecon(recKey) = CDate(recDone)
                        End If
                    End If
                End If
            End If
        End If
    Next jr
End Function
