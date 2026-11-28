Attribute VB_Name = "modPeriodClose"
' ============================================================
' modPeriodClose - Account Month-End Balance History
'
' Maintains tbl_AccountMonthClose: one row per (account,
' month-end date) holding the account's balance at the end of
' that month. The Net Worth chart on the Net Worth report and the
' Dashboard's debt-increase reminder read it.
'
' Rules:
'   - A balance at a month end = the account's Starting Balance
'     plus every entry dated on or before that day (the way
'     tbl_Accounts[CurrentBalance] figures the balance today).
'   - An account's history starts at the month of its Tracking
'     Start Date or of its first entry, whichever is earlier. An
'     account with a stored balance on or before the last rollover
'     cutoff goes on from the month after the cutoff.
'   - Months on or before the last rollover cutoff are never
'     touched: their entries are archived, so those stored figures
'     are the only record of them.
'   - After the cutoff, the table holds exactly one row per account
'     per completed month of its history; every other row in that
'     range (a deleted account's, a duplicate, a month before the
'     account's history) is removed.
'
' Callers:
'   - Workbook_Open calls RefreshPeriodCloseTable before the
'     Dashboard reminders, so they compare with current figures.
'   - modRollover.RunRollover calls RecalculateMonthEndBalances
'     before it records a new cutoff, so the months it freezes
'     are current when they freeze.
'   - The Refresh Chart button on the Net Worth report calls
'     RebuildPeriodCloseHistory.
' ============================================================
Option Explicit

' ============================================================
' Public entry points
' ============================================================

Public Sub RefreshPeriodCloseTable()
    ' The open-time refresh (and the sample build's): no message of its
    ' own; a failure at open is named in the message the open ends with,
    ' with its error when an unexpected error stopped it.
    ' A cutoff recognized from the accounts of a workbook rolled over
    ' before the Settings cell existed is stored in that cell.
    Dim failDetail As String
    If Not RecalculateMonthEndBalances(True, failDetail) Then
        Debug.Print "RefreshPeriodCloseTable: the month-end balances were not recalculated."
        modFinance.OpenStepReport "note", "the month-end balances", failDetail
    End If
End Sub

Public Sub RebuildPeriodCloseHistory()
    ' The Refresh Chart button on the Net Worth report: the same
    ' recalculation the open runs, then one message.
    Dim failDetail As String
    If RecalculateMonthEndBalances(False, failDetail) Then
        MsgBox "Net Worth chart refreshed.", vbInformation, "Refresh Chart"
    ElseIf failDetail <> "" Then
        MsgBox "The Net Worth chart couldn't be refreshed because of an unexpected error (" & _
               failDetail & "). Please try again.", vbCritical, "Refresh Chart"
    Else
        MsgBox "The Net Worth chart couldn't be refreshed because of an unexpected error. Please try again.", _
               vbCritical, "Refresh Chart"
    End If
End Sub

' ------------------------------------------------------------
' RecalculateMonthEndBalances - brings every stored month-end
' balance after the last rollover cutoff into line with the
' register, reading each table once. Rows whose balance changed
' are rewritten in one block, rows that should not exist are
' removed, missing rows are added. Rows dated on or before the
' cutoff, and rows after the last completed month, are left as
' they are. Returns False when it could not finish; it never
' shows a message itself.
' storeCutoff: passed through to modRollover.LastRolloverCutoff.
' ------------------------------------------------------------
Public Function RecalculateMonthEndBalances(Optional ByVal storeCutoff As Boolean = False, _
                                            Optional ByRef failDetail As String = "") As Boolean
    ' failDetail: set, when an unexpected error stops the recalculation, to
    ' the error as modFinance.ErrorDetail gives it; left empty otherwise.
    Dim tblClose As ListObject, tblAcct As ListObject, tblTrans As ListObject
    Dim todayD As Date, lastME As Date, cutoff As Date, afterCutoffME As Date
    Dim prevEvents As Boolean, prevScreen As Boolean
    Dim batchStarted As Boolean
    Dim stepName As String
    Dim errNum As Long, errDesc As String

    RecalculateMonthEndBalances = False
    On Error GoTo CleanFail

    stepName = "finding the tables"
    Set tblClose = modFinance.GetTable(modFinance.TBL_ACCT_CLOSE)
    Set tblAcct = modFinance.GetTable(modFinance.TBL_ACCOUNTS)
    Set tblTrans = modFinance.GetTable(modFinance.TBL_TRANSACTIONS)
    If tblClose Is Nothing Or tblAcct Is Nothing Or tblTrans Is Nothing Then
        Debug.Print "RecalculateMonthEndBalances: a table is missing; nothing recalculated."
        Exit Function
    End If

    ' The last completed month end: day 0 of the current month.
    todayD = CDate(ThisWorkbook.names("Config_TodayNonVol").RefersToRange.Value)
    lastME = DateSerial(Year(todayD), Month(todayD), 0)

    stepName = "reading the last rollover cutoff"
    cutoff = modRollover.LastRolloverCutoff(storeCutoff)
    If cutoff > 0 Then
        afterCutoffME = DateSerial(Year(cutoff), Month(cutoff) + 2, 0)
    Else
        afterCutoffME = 0
    End If

    ' This routine takes the state it needs whatever its caller left:
    ' the open path reaches it after a refresh that turns events and
    ' screen updating back on.
    prevEvents = Application.EnableEvents
    prevScreen = Application.ScreenUpdating
    modFinance.BeginBatch
    batchStarted = True
    Application.EnableEvents = False
    Application.ScreenUpdating = False

    ' ---- Accounts: one read ----
    stepName = "reading the accounts"
    Dim acctIdx As Object: Set acctIdx = CreateObject("Scripting.Dictionary")
    Dim nAcct As Long: nAcct = 0
    Dim acctIDs() As String, acctOB() As Double, acctStart() As Date
    Dim acctFirst() As Date, acctFirstME() As Date, acctBase() As Double

    Dim cAID As Long, cAOB As Long, cAOD As Long, cAName As Long
    cAID = tblAcct.ListColumns("AccountID").Index
    cAName = tblAcct.ListColumns("AccountName").Index
    cAOB = tblAcct.ListColumns("OpeningBalance").Index
    cAOD = tblAcct.ListColumns("OpeningDate").Index

    Dim aVals As Variant
    Dim i As Long, k As Long
    If tblAcct.ListRows.count > 0 Then
        aVals = tblAcct.DataBodyRange.Value
        ReDim acctIDs(1 To tblAcct.ListRows.count)
        ReDim acctOB(1 To tblAcct.ListRows.count)
        ReDim acctStart(1 To tblAcct.ListRows.count)
        ReDim acctFirst(1 To tblAcct.ListRows.count)
        ReDim acctFirstME(1 To tblAcct.ListRows.count)
        ReDim acctBase(1 To tblAcct.ListRows.count)
        For i = 1 To tblAcct.ListRows.count
            Dim aid As String
            aid = Trim$(CStr(modFinance.Nz(aVals(i, cAID), "")))
            If Len(aid) > 0 Then
                If Not acctIdx.Exists(aid) Then
                    nAcct = nAcct + 1
                    acctIdx.Add aid, nAcct
                    acctIDs(nAcct) = aid
                    acctOB(nAcct) = CDbl(modFinance.Nz(aVals(i, cAOB), 0))
                    If IsDate(aVals(i, cAOD)) Then
                        acctStart(nAcct) = CDate(aVals(i, cAOD))
                    Else
                        acctStart(nAcct) = 0
                    End If
                    acctFirst(nAcct) = 0
                    acctBase(nAcct) = 0
                End If
            ElseIf Len(Trim$(modFinance.CellKey(aVals(i, cAName)))) > 0 Then
                ' A row with a name but no ID is reported; the table's blank
                ' row (no ID, no name) is passed over without a line.
                Debug.Print "RecalculateMonthEndBalances: account row " & i & " (" & _
                    modFinance.CellKey(aVals(i, cAName)) & ") has no AccountID; skipped."
            End If
        Next i
    End If

    ' ---- Transactions: one read (SignedAmount calculated first; it
    '      is a formula column and calculation may be manual) ----
    stepName = "reading the transactions"
    Dim tVals As Variant
    Dim nTrans As Long: nTrans = tblTrans.ListRows.count
    Dim cTAcct As Long, cTDate As Long, cTSigned As Long
    cTAcct = tblTrans.ListColumns("AccountID").Index
    cTDate = tblTrans.ListColumns("TransDate").Index
    cTSigned = tblTrans.ListColumns("SignedAmount").Index
    If nTrans > 0 Then
        tblTrans.ListColumns("SignedAmount").DataBodyRange.Calculate
        tVals = tblTrans.DataBodyRange.Value
    End If

    ' Pass 1: each account's first entry
    Dim tAcct As String, tDate As Date, tSigned As Double, ai As Long
    For i = 1 To nTrans
        tAcct = Trim$(CStr(modFinance.Nz(tVals(i, cTAcct), "")))
        If Len(tAcct) > 0 And IsDate(tVals(i, cTDate)) Then
            If acctIdx.Exists(tAcct) Then
                ai = acctIdx(tAcct)
                tDate = CDate(tVals(i, cTDate))
                If acctFirst(ai) = 0 Or tDate < acctFirst(ai) Then acctFirst(ai) = tDate
            End If
        End If
    Next i

    ' ---- Stored month-end balances: one read. An account with a
    '      stored balance on or before the cutoff has history that
    '      reaches the cutoff: its archived entries are in its Starting
    '      Balance, so its history goes on from the month after the
    '      cutoff whatever its Tracking Start Date or first entry. ----
    stepName = "reading the stored balances"
    Dim cCID As Long, cCAcct As Long, cCDate As Long, cCBal As Long
    cCID = tblClose.ListColumns("CloseID").Index
    cCAcct = tblClose.ListColumns("AccountID").Index
    cCDate = tblClose.ListColumns("MonthEndDate").Index
    cCBal = tblClose.ListColumns("ClosingBalance").Index

    Dim nClose As Long: nClose = tblClose.ListRows.count
    Dim cVals As Variant
    Dim reachesCutoff As Object: Set reachesCutoff = CreateObject("Scripting.Dictionary")
    Dim cID As String, cAcct As String, rowME As Date
    If nClose > 0 Then
        cVals = tblClose.DataBodyRange.Value
        If cutoff > 0 Then
            For i = 1 To nClose
                cID = Trim$(CStr(modFinance.Nz(cVals(i, cCID), "")))
                If Len(cID) > 0 And IsDate(cVals(i, cCDate)) Then
                    If CDate(cVals(i, cCDate)) <= cutoff Then
                        cAcct = Trim$(CStr(modFinance.Nz(cVals(i, cCAcct), "")))
                        If Not reachesCutoff.Exists(cAcct) Then reachesCutoff.Add cAcct, True
                    End If
                End If
            Next i
        End If
    End If

    ' Each account's first month end to compute: the month of its
    ' history start, but never on or before the cutoff's month.
    Dim histStart As Date
    For ai = 1 To nAcct
        histStart = acctStart(ai)
        If acctFirst(ai) > 0 Then
            If histStart = 0 Or acctFirst(ai) < histStart Then histStart = acctFirst(ai)
        End If
        If afterCutoffME > 0 And reachesCutoff.Exists(acctIDs(ai)) Then
            acctFirstME(ai) = afterCutoffME
        ElseIf histStart = 0 Then
            acctFirstME(ai) = 0     ' no start date and no entries: no history
        Else
            acctFirstME(ai) = DateSerial(Year(histStart), Month(histStart) + 1, 0)
            If afterCutoffME > 0 And acctFirstME(ai) < afterCutoffME Then acctFirstME(ai) = afterCutoffME
        End If
    Next ai

    ' Pass 2: entries before an account's first computed month go
    ' into its base; later ones into per-month buckets.
    Dim buckets As Object: Set buckets = CreateObject("Scripting.Dictionary")
    Dim eME As Date, bKey As String
    For i = 1 To nTrans
        tAcct = Trim$(CStr(modFinance.Nz(tVals(i, cTAcct), "")))
        If Len(tAcct) > 0 And IsDate(tVals(i, cTDate)) Then
            If acctIdx.Exists(tAcct) Then
                ai = acctIdx(tAcct)
                If acctFirstME(ai) > 0 Then
                    tSigned = 0
                    If IsNumeric(tVals(i, cTSigned)) Then tSigned = CDbl(tVals(i, cTSigned))
                    tDate = CDate(tVals(i, cTDate))
                    eME = DateSerial(Year(tDate), Month(tDate) + 1, 0)
                    If eME < acctFirstME(ai) Then
                        acctBase(ai) = modFinance.AsMoney(acctBase(ai) + tSigned)   ' Money boundary: accumulate in cents
                    ElseIf eME <= lastME Then
                        bKey = tAcct & "|" & Format$(eME, "yyyy-mm-dd")
                        If buckets.Exists(bKey) Then
                            buckets(bKey) = modFinance.AsMoney(buckets(bKey) + tSigned)
                        Else
                            buckets.Add bKey, modFinance.AsMoney(tSigned)
                        End If
                    End If
                End If
            End If
        End If
    Next i

    ' ---- The balances the table should hold ----
    stepName = "computing the month-end balances"
    Dim desired As Object: Set desired = CreateObject("Scripting.Dictionary")
    Dim running As Double, me_d As Date, dKey As String
    For ai = 1 To nAcct
        If acctFirstME(ai) > 0 And acctFirstME(ai) <= lastME Then
            running = modFinance.AsMoney(acctOB(ai) + acctBase(ai))
            me_d = acctFirstME(ai)
            Do While me_d <= lastME
                dKey = acctIDs(ai) & "|" & Format$(me_d, "yyyy-mm-dd")
                If buckets.Exists(dKey) Then running = modFinance.AsMoney(running + buckets(dKey))
                desired.Add dKey, Array(acctIDs(ai), me_d, running)
                me_d = DateSerial(Year(me_d), Month(me_d) + 2, 0)
            Loop
        End If
    Next ai

    ' ---- Compare with what is stored ----
    stepName = "comparing with the stored balances"
    Dim doomed() As Boolean
    Dim balCol() As Variant
    Dim changedCount As Long, removedCount As Long, addedCount As Long
    Dim matched As Object: Set matched = CreateObject("Scripting.Dictionary")
    Dim maxCloseNum As Long: maxCloseNum = 0

    If nClose > 0 Then
        ReDim doomed(1 To nClose)
        ReDim balCol(1 To nClose, 1 To 1)
        Dim stored As Double
        For i = 1 To nClose
            balCol(i, 1) = cVals(i, cCBal)
            cID = Trim$(CStr(modFinance.Nz(cVals(i, cCID), "")))
            If Left$(cID, 6) = "CLOSE-" Then
                If IsNumeric(Mid$(cID, 7)) Then
                    If CLng(Mid$(cID, 7)) > maxCloseNum Then maxCloseNum = CLng(Mid$(cID, 7))
                End If
            End If
            If Len(cID) > 0 Then
                cAcct = Trim$(CStr(modFinance.Nz(cVals(i, cCAcct), "")))
                If IsDate(cVals(i, cCDate)) Then
                    rowME = CDate(cVals(i, cCDate))
                    If cutoff > 0 And rowME <= cutoff Then
                        ' archived history: never touched
                    ElseIf rowME > lastME Then
                        ' a month not yet complete by today's date: left as it is
                    Else
                        dKey = cAcct & "|" & Format$(rowME, "yyyy-mm-dd")
                        If desired.Exists(dKey) And Not matched.Exists(dKey) Then
                            matched.Add dKey, i
                            stored = 0
                            If IsNumeric(cVals(i, cCBal)) Then stored = CDbl(cVals(i, cCBal))
                            If modFinance.AsMoney(stored - desired(dKey)(2)) <> 0 Or IsEmpty(cVals(i, cCBal)) Then
                                balCol(i, 1) = desired(dKey)(2)
                                changedCount = changedCount + 1
                            End If
                        Else
                            doomed(i) = True
                            removedCount = removedCount + 1
                        End If
                    End If
                Else
                    Debug.Print "RecalculateMonthEndBalances: " & cID & " has no month-end date; left as it is."
                End If
            End If
        Next i
    End If

    ' ---- Write: balances, then removals, then additions ----
    If changedCount > 0 Then
        stepName = "rewriting changed balances"
        WriteColumnBlock tblClose, cCBal, 1, balCol
    End If

    If removedCount > 0 Then
        stepName = "removing rows that should not exist"
        modFinance.DeleteTableRowsInBlocks tblClose, doomed
    End If

    Dim key As Variant
    Dim newID() As Variant, newAcct() As Variant, newDate() As Variant, newBal() As Variant
    addedCount = desired.count - matched.count
    If addedCount > 0 Then
        stepName = "adding missing rows"
        ReDim newID(1 To addedCount, 1 To 1)
        ReDim newAcct(1 To addedCount, 1 To 1)
        ReDim newDate(1 To addedCount, 1 To 1)
        ReDim newBal(1 To addedCount, 1 To 1)
        k = 0
        For Each key In desired.keys
            If Not matched.Exists(key) Then
                k = k + 1
                If k = 1 Then
                    ' A number issued before, even one a delete freed, is
                    ' never issued again
                    If modFinance.LastIDIssued("CLOSE-") > maxCloseNum Then maxCloseNum = modFinance.LastIDIssued("CLOSE-")
                    modFinance.NoteIDIssued "CLOSE-", maxCloseNum + addedCount
                End If
                maxCloseNum = maxCloseNum + 1
                newID(k, 1) = "CLOSE-" & Format$(maxCloseNum, "000000")
                newAcct(k, 1) = desired(key)(0)
                newDate(k, 1) = desired(key)(1)
                newBal(k, 1) = desired(key)(2)
            End If
        Next key
        AppendRows tblClose, cCID, cCAcct, cCDate, cCBal, newID, newAcct, newDate, newBal
    End If

    Debug.Print "RecalculateMonthEndBalances: cutoff " & IIf(cutoff > 0, modFinance.FormatDateShort(cutoff), "none") & _
                "; " & changedCount & " corrected, " & removedCount & " removed, " & addedCount & " added."

    modFinance.EndBatch
    batchStarted = False
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    RecalculateMonthEndBalances = True
    Exit Function

CleanFail:
    errNum = Err.Number
    errDesc = Err.description
    On Error Resume Next
    If batchStarted Then
        modFinance.EndBatch
        Application.EnableEvents = prevEvents
        Application.ScreenUpdating = prevScreen
    End If
    Debug.Print "RecalculateMonthEndBalances error while " & stepName & ": " & errNum & " - " & errDesc
    failDetail = modFinance.ErrorDetail(errNum, errDesc)
End Function

' ============================================================
' Internal helpers
' ============================================================

' Writes an (n x 1) block into one table column starting at the
' given data row. A formula-owned column is never written; the skip
' is reported.
Private Sub WriteColumnBlock(tbl As ListObject, ByVal colIdx As Long, _
                             ByVal firstRow As Long, blockVals As Variant)
    Dim n As Long: n = UBound(blockVals, 1)
    If n < 1 Then Exit Sub

    Dim colBody As Range
    Set colBody = tbl.ListColumns(colIdx).DataBodyRange

    Dim hf As Variant
    hf = colBody.HasFormula
    If IsNull(hf) Then hf = True
    If hf Then
        Debug.Print "WriteColumnBlock: SKIPPED formula-owned column " & _
                    tbl.ListColumns(colIdx).Name & " in " & tbl.Name
        Exit Sub
    End If

    colBody.Cells(firstRow, 1).Resize(n, 1).Value = blockVals
End Sub

' Appends the given rows to the table in one resize and four
' column blocks. A table holding only its blank template row reuses
' that row for the first new row; a table with no rows gets its
' first row from ListRows.Add, because resizing an empty table does
' nothing.
Private Sub AppendRows(tbl As ListObject, ByVal colID As Long, ByVal colAcct As Long, _
                       ByVal colDate As Long, ByVal colBal As Long, _
                       newID As Variant, newAcct As Variant, newDate As Variant, newBal As Variant)
    Dim n As Long: n = UBound(newID, 1)
    If n < 1 Then Exit Sub

    Dim existingCount As Long: existingCount = tbl.ListRows.count
    Dim firstFill As Long, rowsToAdd As Long
    Dim onlyTemplate As Boolean
    onlyTemplate = False
    If existingCount = 1 Then
        onlyTemplate = (Len(Trim$(CStr(modFinance.Nz(tbl.ListRows(1).Range.Cells(1, colID).Value, "")))) = 0)
    End If

    If existingCount = 0 Then
        tbl.ListRows.Add
        firstFill = 1
        rowsToAdd = n - 1
    ElseIf onlyTemplate Then
        firstFill = 1
        rowsToAdd = n - 1
    Else
        firstFill = existingCount + 1
        rowsToAdd = n
    End If
    If rowsToAdd > 0 Then
        tbl.Resize tbl.Range.Resize(tbl.Range.Rows.count + rowsToAdd)
    End If
    If tbl.ListRows.count < firstFill + n - 1 Then
        Err.Raise vbObjectError + 5201, "AppendRows", _
                  "The month-end balance table could not be extended to hold " & n & " new row(s)."
    End If

    WriteColumnBlock tbl, colID, firstFill, newID
    WriteColumnBlock tbl, colAcct, firstFill, newAcct
    WriteColumnBlock tbl, colDate, firstFill, newDate
    WriteColumnBlock tbl, colBal, firstFill, newBal
End Sub
