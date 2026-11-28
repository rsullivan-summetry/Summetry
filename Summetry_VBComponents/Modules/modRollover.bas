Attribute VB_Name = "modRollover"
' ============================================================
' modRollover - Annual/Periodic Rollover
' ============================================================
'
' A rollover archives every entry dated on or before a cutoff (the
' last day of a month). It first saves a copy of the whole workbook
' (the archive copy), then removes the archived entries and moves
' each account's Starting Balance forward so its balance does not
' change. The cutoff is recorded in the Settings cell
' Config_LastRolloverCutoff the moment the archive copy is saved,
' before anything is removed; the month-end balance history, Undo
' Last Reconciliation and the next rollover all read it.
'
' The entries removed come from one list (the removal plan): every
' entry dated on or before the cutoff, except the parts of a
' transfer, split or loan payment any part of which is dated after
' the cutoff (those stay together in the register). The new
' Starting Balances, the archived spending and the archived payee
' list are all built from exactly that list.
' ============================================================

Option Explicit

' The Settings cell that records the last rollover's cutoff.
Private Const NR_LAST_CUTOFF As String = "Config_LastRolloverCutoff"

' The removal plan: one read of tbl_Transactions and a flag per row.
Private mPlanVals As Variant
Private mPlanDoomed() As Boolean
Private mPlanRows As Long
Private mPlanRemoved As Long
Private mPlanReady As Boolean
Private mPcTransID As Long
Private mPcParent As Long
Private mPcDate As Long
Private mPcAcct As Long
Private mPcLinked As Long
Private mPcRecon As Long
Private mPcPayee As Long
Private mPcSigned As Long
Private mPcType As Long
Private mPcAmt As Long
Private mPcCat As Long

' ============================================================
' PUBLIC: Annual rollover entry point
' ============================================================
Public Sub RunRollover()

    Dim cutoffDate As Date
    Dim archivePath As String
    Dim txnDeleteCount As Long
    Dim reconDeleteCount As Long
    Dim budgetDeleteCount As Long
    Dim movedCount As Long
    Dim missingText As String
    Dim refreshNote As String
    Dim stage As Long             ' 0 = nothing changed yet, 1 = part-way, 2 = removal done
    Dim stepName As String
    Dim batchStarted As Boolean
    Dim errNum As Long
    Dim errDesc As String
    Dim fileName As String
    Dim planBuilt As Boolean
    Dim archiveSaved As Boolean

    On Error GoTo ErrorHandler
    stage = 0
    stepName = "checking the workbook"
    fileName = ThisWorkbook.Name

    ' --- Everything the rollover needs is checked before anything else ---
    missingText = MissingRolloverParts()
    If Len(missingText) > 0 Then
        MsgBox "The rollover cannot run because part of the workbook it needs is missing:" & vbCrLf & _
               missingText & vbCrLf & "Nothing in " & fileName & " was changed.", _
               vbExclamation, "Rollover Not Started"
        Exit Sub
    End If

    ' --- Step 1: Get cutoff date ---
    stepName = "asking for the cutoff date"
    If Not GetCutoffDate(cutoffDate) Then Exit Sub

    ' --- Step 2: The removal plan, then the unreconciled question ---
    ' A rollover that removes nothing is refused: it would only record a
    ' cutoff, and every month on or before it would then be closed to
    ' entries typed later.
    stepName = "reading the transactions"
    planBuilt = BuildRemovalPlan(cutoffDate)
    If Not planBuilt Or mPlanRemoved = 0 Then
        ReleasePlan
        MsgBox "There are no transactions dated on or before " & modFinance.FormatDateShort(cutoffDate) & _
               " to archive. Nothing was changed.", vbExclamation, "Nothing to Archive"
        Exit Sub
    End If
    If Not ConfirmUnreconciled(cutoffDate) Then
        ReleasePlan
        Exit Sub
    End If

    ' --- Step 3: Get archive path ---
    stepName = "choosing the archive file"
    archivePath = GetArchivePath(cutoffDate)
    If archivePath = "" Then
        ReleasePlan
        Exit Sub
    End If

    ' --- Step 4: Final confirmation ---
    Dim confirmMsg As String
    confirmMsg = "Cutoff date: " & modFinance.FormatDateShort(cutoffDate) & vbCrLf & _
                 "Transactions to archive: " & mPlanRemoved & vbCrLf & _
                 "Archive file: " & archivePath & vbCrLf & vbCrLf & _
                 "This cannot be undone, except by restoring the archive file." & vbCrLf & vbCrLf & _
                 "Proceed with the rollover?"

    If MsgBox(confirmMsg, vbYesNo + vbExclamation, "Confirm Rollover") = vbNo Then
        ReleasePlan
        Exit Sub
    End If

    ' The Budgeting grid on screen is saved before anything else: the
    ' archive copy then holds it, and the redraw after the rollover
    ' would otherwise lose amounts typed there and not yet saved.
    stepName = "saving the Budgeting grid"
    modBudget.SaveGridShown

    ' --- Execute rollover ---
    ' From here to the last removal step Esc and Ctrl+Break do nothing:
    ' stopping between the steps would leave balances moved and entries
    ' not removed.
    Application.EnableCancelKey = xlDisabled
    modFinance.BeginBatch
    batchStarted = True

    ' Step 4a: the month-end balances are brought up to date first, so
    ' the months this rollover freezes are current when they freeze.
    stepName = "bringing the month-end balances up to date"
    Application.StatusBar = "Rollover: Updating month-end balances..."
    If Not modPeriodClose.RecalculateMonthEndBalances(False) Then
        Err.Raise vbObjectError + 5111, "RunRollover", _
                  "the month-end balances could not be brought up to date."
    End If

    ' Step 4b: the archive copy
    stepName = "saving the archive copy"
    Application.StatusBar = "Rollover: Creating archive copy..."
    CreateArchiveCopy archivePath
    archiveSaved = True

    ' Step 4c: the cutoff is recorded before anything is removed, so a
    ' workbook that stops part-way cannot be rolled over a second time.
    stepName = "recording the cutoff"
    StoreRolloverCutoff cutoffDate
    stage = 1

    ' Step 5: Preserve orphaned payees
    stepName = "saving the payee list"
    Application.StatusBar = "Rollover: Preserving payees..."
    PreserveOrphanedPayees

    ' Step 6: Archive spending by category
    stepName = "archiving spending by category"
    Application.StatusBar = "Rollover: Archiving budget data..."
    SnapshotBudgetActuals cutoffDate

    ' Step 7: Move the Starting Balances (and the Tracking Start Dates of
    ' accounts started on or before the cutoff)
    stepName = "moving the starting balances"
    Application.StatusBar = "Rollover: Updating opening balances..."
    movedCount = UpdateOpeningBalances(cutoffDate)

    ' Step 8: Delete archived transactions
    stepName = "removing archived transactions"
    Application.StatusBar = "Rollover: Removing archived transactions..."
    txnDeleteCount = DeleteArchivedTransactions()

    ' Step 9: Delete archived reconciliations. Paid loan schedule rows are
    ' kept: the Loan Wizard and the debt plan count them as payments made.
    Application.StatusBar = "Rollover: Cleaning supporting data..."
    stepName = "removing archived reconciliations"
    reconDeleteCount = DeleteArchivedReconciliations(cutoffDate)

    ' Step 10: Delete archived budget rows (bulk)
    stepName = "removing archived budget rows"
    Application.StatusBar = "Rollover: Removing archived budget rows..."
    budgetDeleteCount = DeleteArchivedBudgetRows(cutoffDate)

    modFinance.EndBatch
    batchStarted = False
    Application.EnableCancelKey = xlInterrupt
    stage = 2
    ReleasePlan

    ' Step 11: Refresh. A failure here does not undo the rollover; the
    ' summary says to reopen the workbook.
    stepName = "refreshing the sheets"
    refreshNote = RefreshAfterRollover()
    Application.StatusBar = False

    ' Return user to Settings (where the rollover button lives)
    ThisWorkbook.Worksheets(modFinance.SH_SETTINGS).Activate

    ' Step 12: Summary
    Dim summaryMsg As String
    summaryMsg = "Archive saved to:" & vbCrLf & archivePath & vbCrLf & vbCrLf & _
                 "Archived through: " & modFinance.FormatDateShort(cutoffDate) & vbCrLf & _
                 "Transactions archived: " & txnDeleteCount & vbCrLf & _
                 "Reconciliations archived: " & reconDeleteCount & vbCrLf & _
                 "Budget rows archived: " & budgetDeleteCount & vbCrLf & _
                 "Accounts whose Tracking Start Date moved to " & _
                 modFinance.FormatDateShort(cutoffDate + 1) & ": " & movedCount
    If Len(refreshNote) > 0 Then
        summaryMsg = summaryMsg & vbCrLf & vbCrLf & _
                     "Some sheets could not be refreshed afterwards (" & refreshNote & ")." & vbCrLf & _
                     "Close and reopen the workbook to refresh the sheets."
    End If

    MsgBox summaryMsg, vbInformation, "Rollover Complete"
    Exit Sub

ErrorHandler:
    errNum = Err.Number
    errDesc = Err.description
    On Error Resume Next
    If batchStarted Then modFinance.EndBatch
    Application.EnableCancelKey = xlInterrupt
    Application.StatusBar = False
    ReleasePlan
    Debug.Print "RunRollover error while " & stepName & ": " & errNum & " - " & errDesc
    On Error GoTo 0

    If stage = 0 Then
        If archiveSaved Then
            MsgBox "The rollover did not start: " & modFinance.ErrorDetail(errNum, errDesc) & "." & _
                   vbCrLf & vbCrLf & _
                   "Nothing in " & fileName & " was changed. The archive copy it had already saved is " & _
                   "not needed and can be deleted:" & vbCrLf & archivePath, vbCritical, "Rollover Not Started"
        Else
            MsgBox "The rollover did not start: " & modFinance.ErrorDetail(errNum, errDesc) & "." & _
                   vbCrLf & vbCrLf & _
                   "Nothing in " & fileName & " was changed.", vbCritical, "Rollover Not Started"
        End If
    ElseIf stage = 1 Then
        ' While AutoSave is on, Excel has saved the partly rolled-over
        ' workbook, so closing it without saving undoes nothing: the
        ' archive copy is the way back
        If modFinance.AutoSaveIsOn() Then
            MsgBox "The rollover stopped partway, while " & stepName & ", so " & fileName & _
                   " is only partly rolled over and its balances cannot be trusted." & vbCrLf & vbCrLf & _
                   "AutoSave is on, so Excel has already saved " & fileName & " in that state; " & _
                   "closing it without saving will not undo that." & vbCrLf & vbCrLf & _
                   "Before it changed anything, the rollover saved a complete copy of this " & _
                   "workbook, the archive copy:" & vbCrLf & archivePath & vbCrLf & vbCrLf & _
                   "Close " & fileName & ". Then open the archive copy and save it under the name " & _
                   fileName & " (File > Save As), replacing the partly rolled-over file." & _
                   vbCrLf & vbCrLf & _
                   "(Reason: " & modFinance.ErrorDetail(errNum, errDesc) & ")", vbCritical, "Rollover Stopped Partway"
        Else
            MsgBox "The rollover stopped partway, while " & stepName & ", so " & fileName & _
                   " is only partly rolled over and its balances cannot be trusted." & vbCrLf & vbCrLf & _
                   "Close it WITHOUT saving (answer No when asked to save)." & vbCrLf & vbCrLf & _
                   "The archive copy holds this workbook exactly as it was when the rollover began, " & _
                   "including any changes you had not saved:" & vbCrLf & archivePath & vbCrLf & vbCrLf & _
                   "Open that copy and save it under the name " & fileName & ", or reopen " & fileName & _
                   " as you last saved it." & vbCrLf & vbCrLf & _
                   "(Reason: " & modFinance.ErrorDetail(errNum, errDesc) & ")", vbCritical, "Rollover Stopped Partway"
        End If
    Else
        MsgBox "The rollover finished, but its summary could not be shown (" & _
               modFinance.ErrorDetail(errNum, errDesc) & ")." & vbCrLf & _
               "Close and reopen the workbook to refresh the sheets.", vbExclamation, "Rollover Complete"
    End If
End Sub

' ============================================================
' PUBLIC: The last rollover's cutoff
' ============================================================
' LastRolloverCutoff - the cutoff of the most recent rollover, or 0
' when the workbook has never been rolled over. Read from the Settings
' cell Config_LastRolloverCutoff. When that cell is blank (a workbook
' rolled over before the cell existed, or one whose cell was emptied)
' the cutoff is recognized from the accounts: a rollover stamps
' LastRolloverDate on each account whose Tracking Start Date it moves
' to the day after the cutoff, so the most common start date among the
' stamped accounts, less one day, is that cutoff (or the month end
' before that start date, if the day before it is not a month end).
' storeFound writes a cutoff found that way into the Settings cell, so
' the rollover card shows it. Errors go to the caller: a reader that
' cannot tell where the archived period ends must not carry on as if
' there were none.
Public Function LastRolloverCutoff(Optional ByVal storeFound As Boolean = False) As Date
    Dim cell As Range
    Dim tbl As ListObject
    Dim vals As Variant
    Dim counts As Object
    Dim i As Long
    Dim cStamp As Long, cOpen As Long
    Dim dayKey As Variant
    Dim bestDay As Long, bestCount As Long
    Dim startD As Date, found As Date

    LastRolloverCutoff = 0

    Set cell = modFinance.NamedCellOrNothing(NR_LAST_CUTOFF)
    If Not cell Is Nothing Then
        found = CellDateOrZero(cell.Value)
        If found > 0 Then
            LastRolloverCutoff = found
            Exit Function
        End If
    Else
        Debug.Print "LastRolloverCutoff: the Settings cell " & NR_LAST_CUTOFF & " is not defined."
    End If

    Set tbl = modFinance.GetTable(modFinance.TBL_ACCOUNTS)
    If tbl Is Nothing Then Exit Function
    If tbl.ListRows.count = 0 Then Exit Function
    If Not modFinance.TableHasColumn(tbl, "LastRolloverDate") Then Exit Function
    If Not modFinance.TableHasColumn(tbl, "OpeningDate") Then Exit Function

    cStamp = tbl.ListColumns("LastRolloverDate").Index
    cOpen = tbl.ListColumns("OpeningDate").Index
    vals = tbl.DataBodyRange.Value

    Set counts = CreateObject("Scripting.Dictionary")
    For i = 1 To tbl.ListRows.count
        If IsDate(vals(i, cStamp)) And IsDate(vals(i, cOpen)) Then
            dayKey = CLng(DateValue(CDate(vals(i, cOpen))))
            If counts.Exists(dayKey) Then
                counts(dayKey) = counts(dayKey) + 1
            Else
                counts.Add dayKey, 1
            End If
        End If
    Next i
    If counts.count = 0 Then Exit Function

    bestCount = 0
    For Each dayKey In counts.keys
        If counts(dayKey) > bestCount Then
            bestCount = counts(dayKey)
            bestDay = CLng(dayKey)
        End If
    Next dayKey

    startD = CDate(bestDay)
    If Day(startD) = 1 Then
        found = startD - 1
    Else
        found = DateSerial(Year(startD), Month(startD), 0)
    End If
    LastRolloverCutoff = found
    Debug.Print "LastRolloverCutoff: the Settings cell is blank; " & modFinance.FormatDateShort(found) & _
                " recognized from " & bestCount & " account(s) a rollover moved."

    If storeFound And Not cell Is Nothing Then
        If Not cell.HasFormula Then
            modFinance.UnprotectSheet cell.Worksheet
            On Error Resume Next
            Err.Clear
            cell.Value = found
            If Err.Number <> 0 Then
                Debug.Print "LastRolloverCutoff: the cutoff could not be stored - " & Err.description
                Err.Clear
            End If
            On Error GoTo 0
            modFinance.ReprotectSheet cell.Worksheet
        End If
    End If
End Function

' ============================================================
' PUBLIC: An entry dated in the archived period
' ============================================================
' ArchivedDateConfirmed - True when entryDate is after the last
' rollover's cutoff (or the workbook was never rolled over), or when the
' user answers Yes to recording it anyway. Asked by the saves where a
' date is typed: the Account Register, Schedule & Pay Bills and Import's
' Post Row. boxTitle is the box's title (the button's name). The
' automatic posting at open and Post All Due do not ask. Errors go to
' the caller, as LastRolloverCutoff's do.
Public Function ArchivedDateConfirmed(ByVal entryDate As Date, ByVal boxTitle As String) As Boolean
    Dim cutoffDate As Date
    ArchivedDateConfirmed = True
    cutoffDate = LastRolloverCutoff(False)
    If cutoffDate = 0 Then Exit Function
    If Int(entryDate) > cutoffDate Then Exit Function
    If MsgBox("This date is on or before " & modFinance.FormatDateShort(cutoffDate) & _
              ", the cutoff of the last Periodic Rollover. Entries from that period were " & _
              "archived; if this one was in the register then, recording it again counts it " & _
              "twice. Record it anyway?", _
              vbYesNo + vbExclamation + vbDefaultButton2, boxTitle) = vbNo Then
        ArchivedDateConfirmed = False
    End If
End Function

' ============================================================
' PRIVATE: Checks before anything changes
' ============================================================
' MissingRolloverParts - every table, column and Settings cell the
' rollover uses, asked for by name; returns one line per missing part,
' or "" when everything is there.
Private Function MissingRolloverParts() As String
    Dim msg As String
    Dim tbl As ListObject
    Dim specs As Variant, parts As Variant, cNames As Variant
    Dim k As Long, c As Long

    msg = ""
    ' "table|column,column,..." for each table the rollover reads or writes
    specs = Array( _
        modFinance.TBL_TRANSACTIONS & "|TransID,ParentTransID,TransDate,AccountID,LinkedTransID," & _
            "IsReconciled,PayeeName,SignedAmount,TransType,Amount,CategoryID", _
        modFinance.TBL_ACCOUNTS & "|AccountID,OpeningBalance,OpeningDate,LastRolloverDate", _
        modFinance.TBL_BUDGET & "|CategoryID,BudgetYear,BudgetMonth,BudgetAmount", _
        modFinance.TBL_BANK_RECONCIL & "|AccountID,StatementDate,IsCompleted", _
        modFinance.TBL_ACCT_CLOSE & "|CloseID,AccountID,MonthEndDate,ClosingBalance", _
        modFinance.TBL_SCHEDULED & "|PayeeName", _
        modFinance.TBL_CATEGORIES & "|CategoryID,CategoryType", _
        modFinance.TBL_PAYEE_ARCHIVE & "|PayeeName,ArchivedDate", _
        modFinance.TBL_BUDGET_ARCHIVE & "|ArchiveID,CategoryID,BudgetYear,BudgetMonth,BudgetAmount," & _
            "ActualAmount,ArchivedDate")

    For k = LBound(specs) To UBound(specs)
        parts = Split(CStr(specs(k)), "|")
        Set tbl = modFinance.GetTable(CStr(parts(0)))
        If tbl Is Nothing Then
            msg = msg & "  - the table " & parts(0) & vbCrLf
        Else
            cNames = Split(CStr(parts(1)), ",")
            For c = LBound(cNames) To UBound(cNames)
                If Not modFinance.TableHasColumn(tbl, CStr(cNames(c))) Then
                    msg = msg & "  - the column " & cNames(c) & " in " & tbl.Name & vbCrLf
                End If
            Next c
        End If
    Next k

    If modFinance.NamedCellOrNothing(NR_LAST_CUTOFF) Is Nothing Then
        msg = msg & "  - the Settings cell " & NR_LAST_CUTOFF & " (Last rollover cutoff)" & vbCrLf
    End If

    MissingRolloverParts = msg
End Function

' StoreRolloverCutoff - writes the cutoff into the Settings cell and
' reads it back. Any failure is raised: the removal steps must not run
' unless the cutoff is recorded.
Private Sub StoreRolloverCutoff(ByVal cutoffDate As Date)
    Dim cell As Range
    Dim writeErr As String
    Dim prevVal As Variant

    Set cell = modFinance.NamedCellOrNothing(NR_LAST_CUTOFF)
    If cell Is Nothing Then
        Err.Raise vbObjectError + 5112, "StoreRolloverCutoff", _
                  "the Settings cell " & NR_LAST_CUTOFF & " is missing."
    End If

    prevVal = cell.Value
    modFinance.UnprotectSheet cell.Worksheet
    On Error Resume Next
    Err.Clear
    cell.Value = cutoffDate
    If Err.Number <> 0 Then writeErr = Err.description
    Err.Clear
    ' A value that did not read back as the cutoff is put back as it was,
    ' so the failure leaves the cell unchanged.
    If Len(writeErr) = 0 And CellDateOrZero(cell.Value) <> cutoffDate Then
        writeErr = "it did not read back as " & modFinance.FormatDateShort(cutoffDate)
        cell.Value = prevVal
        Err.Clear
    End If
    On Error GoTo 0
    modFinance.ReprotectSheet cell.Worksheet

    If Len(writeErr) > 0 Then
        Err.Raise vbObjectError + 5113, "StoreRolloverCutoff", _
                  "the cutoff could not be recorded in Settings (" & writeErr & ")."
    End If
End Sub

' CellDateOrZero - a cell's value as a date, or 0 when it holds none.
' A date shown in a General-formatted cell arrives as a number.
Private Function CellDateOrZero(ByVal v As Variant) As Date
    CellDateOrZero = 0
    If IsEmpty(v) Then Exit Function
    If isError(v) Then Exit Function
    If VarType(v) = vbDate Then
        CellDateOrZero = CDate(v)
    ElseIf IsNumeric(v) Then
        If CDbl(v) > 0 Then CellDateOrZero = CDate(CDbl(v))
    ElseIf IsDate(v) Then
        CellDateOrZero = CDate(v)
    End If
End Function

' ============================================================
' PRIVATE: Input & Validation
' ============================================================

Private Function GetCutoffDate(ByRef cutoffDate As Date) As Boolean
    GetCutoffDate = False

    Dim inputStr As String
    Dim exampleEOM As String
    exampleEOM = modFinance.FormatDateShort(DateSerial(Year(Date), Month(Date), 0))
    inputStr = InputBox("Enter the rollover cutoff date (end-of-month)." & vbCrLf & vbCrLf & _
                        "All transactions ON or BEFORE this date will be archived." & vbCrLf & _
                        "Use your Windows date format (e.g., " & exampleEOM & ")", _
                        "Rollover Cutoff Date", _
                        exampleEOM)

    If inputStr = "" Then Exit Function

    ' Validate date. IsDate/CDate parse per the Windows regional
    ' settings, matching the Short Date example shown above.
    If Not IsDate(inputStr) Then
        MsgBox "That entry is not a valid date. Enter it like the " & _
               "example: " & exampleEOM, vbExclamation, "Invalid Date"
        Exit Function
    End If

    cutoffDate = CDate(inputStr)

    ' Must be end-of-month
    If Day(DateSerial(Year(cutoffDate), Month(cutoffDate) + 1, 0)) <> Day(cutoffDate) Then
        MsgBox "Cutoff date must be the last day of a month." & vbCrLf & _
               "Example: " & modFinance.FormatDateShort(DateSerial(Year(Date) - 1, 12, 31)), _
               vbExclamation, "End-of-Month Required"
        Exit Function
    End If

    ' Must be in the past
    Dim todayDate As Date
    todayDate = CDate(ThisWorkbook.names("Config_TodayNonVol").RefersToRange.Value)
    If cutoffDate >= todayDate Then
        MsgBox "Cutoff date must be before today (" & _
               modFinance.FormatDateShort(todayDate) & ").", _
               vbExclamation, "Future Date"
        Exit Function
    End If

    ' Must be after the last rollover's cutoff: everything on or before
    ' that date is already archived, and a second pass would overwrite
    ' its stored month-end balances and move start dates backward.
    Dim lastCut As Date
    lastCut = LastRolloverCutoff(False)
    If lastCut > 0 And cutoffDate <= lastCut Then
        MsgBox "This workbook has already been rolled over through " & _
               modFinance.FormatDateShort(lastCut) & ". Choose a cutoff after that date.", _
               vbExclamation, "Rollover Cutoff Date"
        Exit Function
    End If

    GetCutoffDate = True
End Function

' ============================================================
' PRIVATE: The removal plan
' ============================================================
' BuildRemovalPlan - one read of tbl_Transactions and a flag per row:
' every entry dated on or before the cutoff is removed, except every
' part of a transfer, split or loan payment any part of which is dated
' after the cutoff. Returns False when the table has no rows.
Private Function BuildRemovalPlan(ByVal cutoffDate As Date) As Boolean
    Dim tblTrans As ListObject

    BuildRemovalPlan = False
    ReleasePlan

    Set tblTrans = modFinance.GetTable(modFinance.TBL_TRANSACTIONS)
    If tblTrans Is Nothing Then Exit Function
    If tblTrans.ListRows.count = 0 Then Exit Function

    mPcTransID = tblTrans.ListColumns("TransID").Index
    mPcParent = tblTrans.ListColumns("ParentTransID").Index
    mPcDate = tblTrans.ListColumns("TransDate").Index
    mPcAcct = tblTrans.ListColumns("AccountID").Index
    mPcLinked = tblTrans.ListColumns("LinkedTransID").Index
    mPcRecon = tblTrans.ListColumns("IsReconciled").Index
    mPcPayee = tblTrans.ListColumns("PayeeName").Index
    mPcSigned = tblTrans.ListColumns("SignedAmount").Index
    mPcType = tblTrans.ListColumns("TransType").Index
    mPcAmt = tblTrans.ListColumns("Amount").Index
    mPcCat = tblTrans.ListColumns("CategoryID").Index

    ' SignedAmount is a formula column; calculation may be manual.
    tblTrans.ListColumns("SignedAmount").DataBodyRange.Calculate

    mPlanRows = tblTrans.ListRows.count
    mPlanVals = tblTrans.DataBodyRange.Value
    ReDim mPlanDoomed(1 To mPlanRows)

    ' --- Pass 1: Build maps ---
    Dim transDate As Object: Set transDate = CreateObject("Scripting.Dictionary")
    Dim parentOf As Object: Set parentOf = CreateObject("Scripting.Dictionary")
    Dim childrenOf As Object: Set childrenOf = CreateObject("Scripting.Dictionary")
    Dim linkedPair As Object: Set linkedPair = CreateObject("Scripting.Dictionary")
    Dim linkedFrom As Object: Set linkedFrom = CreateObject("Scripting.Dictionary")

    Dim i As Long
    Dim tid As String, par As String, lnk As String
    Dim tdt As Variant
    For i = 1 To mPlanRows
        tid = Nz(mPlanVals(i, mPcTransID), "")
        If tid <> "" Then
            tdt = mPlanVals(i, mPcDate)
            par = Nz(mPlanVals(i, mPcParent), "")
            lnk = Nz(mPlanVals(i, mPcLinked), "")

            If IsDate(tdt) Then transDate(tid) = CDate(tdt)

            If par <> "" Then
                parentOf(tid) = par
                If Not childrenOf.Exists(par) Then
                    Dim newCol As Collection
                    Set newCol = New Collection
                    childrenOf.Add par, newCol
                End If
                childrenOf(par).Add tid
            End If

            ' Links are followed both ways: an entry whose partner names
            ' it back, and one whose partner does not, keep each other.
            If lnk <> "" Then
                linkedPair(tid) = lnk
                If Not linkedFrom.Exists(lnk) Then
                    Dim fromCol As Collection
                    Set fromCol = New Collection
                    linkedFrom.Add lnk, fromCol
                End If
                linkedFrom(lnk).Add tid
            End If
        End If
    Next i

    ' --- Pass 2: Determine which TransIDs must be KEPT ---
    ' A transaction is kept if its date > cutoff, or if any member of
    ' its family (split parent and lines, linked partner either way,
    ' and theirs in turn) is after cutoff.
    Dim keepSet As Object: Set keepSet = CreateObject("Scripting.Dictionary")
    Dim key As Variant
    Dim thisID As String
    For Each key In transDate.keys
        thisID = CStr(key)
        If transDate(thisID) > cutoffDate Then
            MarkFamilyToKeep thisID, parentOf, childrenOf, linkedPair, linkedFrom, keepSet
        End If
    Next key

    ' --- Pass 3: Flag the rows to remove ---
    mPlanRemoved = 0
    For i = 1 To mPlanRows
        tid = Nz(mPlanVals(i, mPcTransID), "")
        tdt = mPlanVals(i, mPcDate)
        If tid <> "" And IsDate(tdt) Then
            If CDate(tdt) <= cutoffDate And Not keepSet.Exists(tid) Then
                mPlanDoomed(i) = True
                mPlanRemoved = mPlanRemoved + 1
            End If
        End If
    Next i

    mPlanReady = True
    BuildRemovalPlan = True
End Function

' ReleasePlan - forgets the removal plan.
Private Sub ReleasePlan()
    mPlanVals = Empty
    Erase mPlanDoomed
    mPlanRows = 0
    mPlanRemoved = 0
    mPlanReady = False
End Sub

' PlanSigned - one planned row's SignedAmount as a number.
Private Function PlanSigned(ByVal i As Long) As Double
    PlanSigned = 0
    If IsNumeric(mPlanVals(i, mPcSigned)) Then
        If Len(Trim$(CStr(mPlanVals(i, mPcSigned)))) > 0 Then PlanSigned = CDbl(mPlanVals(i, mPcSigned))
    End If
End Function

' ConfirmUnreconciled - asks before archiving entries that are not
' reconciled, naming the accounts that hold them. Counts register lines
' (a split's lines go with their parent). True = go on.
Private Function ConfirmUnreconciled(ByVal cutoffDate As Date) As Boolean
    Dim perAcct As Object
    Dim i As Long, total As Long
    Dim aid As String

    ConfirmUnreconciled = True
    If Not mPlanReady Then Exit Function

    Set perAcct = CreateObject("Scripting.Dictionary")
    total = 0
    For i = 1 To mPlanRows
        If mPlanDoomed(i) Then
            If Nz(mPlanVals(i, mPcParent), "") = "" Then
                If Not modFinance.IsYesOrTrue(mPlanVals(i, mPcRecon)) Then
                    aid = Nz(mPlanVals(i, mPcAcct), "")
                    If perAcct.Exists(aid) Then
                        perAcct(aid) = perAcct(aid) + 1
                    Else
                        perAcct.Add aid, 1
                    End If
                    total = total + 1
                End If
            End If
        End If
    Next i
    If total = 0 Then Exit Function

    ' Accounts by count, largest first, then by name A to Z; at most
    ' eight named.
    Dim n As Long: n = perAcct.count
    Dim acctNames() As String, cnts() As Long
    ReDim acctNames(1 To n)
    ReDim cnts(1 To n)
    Dim key As Variant
    i = 0
    For Each key In perAcct.keys
        i = i + 1
        acctNames(i) = modFinance.GetAccountName(CStr(key))
        If Len(acctNames(i)) = 0 Then acctNames(i) = CStr(key)
        If Len(acctNames(i)) = 0 Then acctNames(i) = "(no account)"
        cnts(i) = perAcct(key)
    Next key

    Dim j As Long, tmpName As String, tmpCnt As Long, goesFirst As Boolean
    For i = 1 To n - 1
        For j = i + 1 To n
            If cnts(j) <> cnts(i) Then
                goesFirst = (cnts(j) > cnts(i))
            Else
                goesFirst = (StrComp(acctNames(j), acctNames(i), vbTextCompare) < 0)
            End If
            If goesFirst Then
                tmpCnt = cnts(i): cnts(i) = cnts(j): cnts(j) = tmpCnt
                tmpName = acctNames(i): acctNames(i) = acctNames(j): acctNames(j) = tmpName
            End If
        Next j
    Next i

    Dim listText As String
    listText = ""
    For i = 1 To n
        If i > 8 Then
            listText = listText & ", and " & (n - 8) & IIf(n - 8 = 1, " more account", " more accounts")
            Exit For
        End If
        If i > 1 Then listText = listText & ", "
        listText = listText & acctNames(i) & " (" & cnts(i) & ")"
    Next i

    Dim msg As String
    If total = 1 Then
        msg = "1 entry dated on or before " & modFinance.FormatDateShort(cutoffDate) & " is not reconciled:"
    Else
        msg = total & " entries dated on or before " & modFinance.FormatDateShort(cutoffDate) & " are not reconciled:"
    End If
    msg = msg & vbCrLf & listText & vbCrLf & vbCrLf & _
          "If any of them will appear on a statement you have not reconciled yet, click No and " & _
          "reconcile that statement first: once archived they cannot be checked, and that statement " & _
          "will not balance." & vbCrLf & vbCrLf & "Archive them anyway?"

    If MsgBox(msg, vbYesNo + vbExclamation, "Unreconciled Transactions") = vbNo Then
        ConfirmUnreconciled = False
    End If
End Function

' ============================================================
' PRIVATE: Resolve archive file path via Save As dialog
' ============================================================
Private Function GetArchivePath(cutoffDate As Date) As String
    GetArchivePath = ""

    Dim wbPath As String
    wbPath = ThisWorkbook.Path
    If wbPath = "" Then
        MsgBox "Please save the workbook before running a rollover.", vbExclamation, "Save Required"
        Exit Function
    End If

    ' The archive is a SaveCopyAs snapshot, so it must carry this
    ' workbook's own extension (.xlsm or .xlsb) or Excel will not open it.
    Dim copyExt As String
    copyExt = modBackup.WorkbookFileExtension()

    Dim dialogFilter As String
    If copyExt = ".xlsb" Then
        dialogFilter = "Excel Binary Workbook (*.xlsb),*.xlsb"
    Else
        dialogFilter = "Excel Macro-Enabled Workbook (*.xlsm),*.xlsm"
    End If

    ' The suggested name starts with this workbook's own name, then the
    ' cutoff, then the date and time it is made (the backups' style), so
    ' a second try never suggests the name of an earlier archive.
    Dim wbBase As String
    Dim baseDot As Long
    wbBase = ThisWorkbook.Name
    baseDot = InStrRev(wbBase, ".")
    If baseDot > 1 Then wbBase = Left$(wbBase, baseDot - 1)

    Dim defaultFile As String
    defaultFile = wbBase & "_Archive_thru_" & Format(cutoffDate, "yyyy-mm-dd") & "_" & _
                  Format$(Now, "yyyymmdd_hhmmss") & copyExt

    ' The dialog starts in the Archives folder beside the workbook. A
    ' workbook kept online reports a web address, so its folder on this
    ' PC is used; when there is none, the dialog opens at its own
    ' default folder with the file name filled in.
    Dim localFolder As String
    localFolder = modBackup.WorkbookLocalFolder()

    Dim fullDefault As String
    If Len(localFolder) > 0 Then
        fullDefault = localFolder & Application.PathSeparator & "Archives" & _
                      Application.PathSeparator & defaultFile
    Else
        Debug.Print "GetArchivePath: the workbook's location has no folder on this PC; " & _
                    "the dialog opens at its own default folder."
        fullDefault = defaultFile
    End If

    Dim filePathVar As Variant
    filePathVar = Application.GetSaveAsFilename( _
        InitialFileName:=fullDefault, _
        FileFilter:=dialogFilter, _
        Title:="Archive Location")

    If VarType(filePathVar) = vbBoolean Then Exit Function  ' user canceled

    Dim inputPath As String
    inputPath = CStr(filePathVar)

    ' Defensive: the copy carries this workbook's extension even if the
    ' user typed another. A typed .xlsm/.xlsb is swapped; anything else
    ' (or no extension) has the correct extension appended.
    Dim typedExt As String
    Dim extPos As Long
    extPos = InStrRev(inputPath, ".")
    If extPos > InStrRev(inputPath, Application.PathSeparator) Then
        typedExt = LCase$(Mid$(inputPath, extPos))
    Else
        typedExt = ""
    End If
    If typedExt = ".xlsm" Or typedExt = ".xlsb" Then
        If typedExt <> copyExt Then
            inputPath = Left$(inputPath, extPos - 1) & copyExt
        End If
    Else
        inputPath = inputPath & copyExt
    End If

    ' Create folder if needed (only happens if user typed a non-existent path;
    ' navigating via the dialog cannot select a non-existent folder)
    Dim folderPath As String
    folderPath = Left(inputPath, InStrRev(inputPath, Application.PathSeparator))

    If Dir(folderPath, vbDirectory) = "" Then
        On Error GoTo FolderError
        MkDir folderPath
        On Error GoTo 0
    End If

    ' The copy may never replace this workbook's own file: the file on disk
    ' would then hold the copy, and the rolled-over workbook saved over it
    ' would leave no way back.
    Dim ownLocal As String
    ownLocal = modBackup.LocalFullNameOfWorkbook(ThisWorkbook)
    If StrComp(inputPath, ThisWorkbook.FullName, vbTextCompare) = 0 Or _
       (Len(ownLocal) > 0 And StrComp(inputPath, ownLocal, vbTextCompare) = 0) Then
        MsgBox "The archive copy cannot replace this workbook's own file. Choose another name.", _
               vbExclamation, "Archive Location"
        Exit Function
    End If

    ' The copy would replace a file of the same name without asking, and
    ' that file may be the only copy of an earlier state of the workbook.
    Dim archiveFileExists As Boolean
    archiveFileExists = False
    On Error Resume Next
    Err.Clear
    archiveFileExists = (Len(Dir(inputPath, vbNormal + vbReadOnly + vbHidden)) > 0)
    If Err.Number <> 0 Then
        Debug.Print "GetArchivePath: could not check for an existing file - " & Err.description
        archiveFileExists = False
    End If
    Err.Clear
    On Error GoTo 0
    If archiveFileExists Then
        If MsgBox("A file named " & Mid$(inputPath, InStrRev(inputPath, Application.PathSeparator) + 1) & _
                  " already exists in that folder." & vbCrLf & vbCrLf & "Replace it?", _
                  vbYesNo + vbExclamation + vbDefaultButton2, "Archive Location") = vbNo Then
            Exit Function
        End If
    End If

    GetArchivePath = inputPath
    Exit Function

FolderError:
    Debug.Print "GetArchivePath folder error: " & Err.Number & " - " & Err.description
    MsgBox "The archive folder couldn't be created:" & vbCrLf & folderPath & vbCrLf & vbCrLf & "Please check the location and try again.", vbCritical, "Folder Error"
    GetArchivePath = ""
End Function

' ============================================================
' PRIVATE: Step 4 - Archive Copy
' ============================================================

Private Sub CreateArchiveCopy(archivePath As String)
    modFinance.SaveCopyMarked archivePath
End Sub

' ============================================================
' PRIVATE: Step 5 - Preserve Orphaned Payees
' ============================================================
' A payee is kept in the payee archive when every entry that used it
' is being removed and no remaining entry or schedule uses it.
Private Sub PreserveOrphanedPayees()

    If Not mPlanReady Then Exit Sub

    ' Payees of the entries being removed, and of the entries that stay.
    ' For a removed payee, the category of its latest charge or credit (a
    ' split line excluded) is kept with it, so payee memory still knows it.
    ' Payee names are compared without regard to capitals: a bank file
    ' that writes AMAZON keeps the Amazon of the register.
    Dim archPayees As Object: Set archPayees = CreateObject("Scripting.Dictionary")
    archPayees.CompareMode = vbTextCompare
    Dim survivingPayees As Object: Set survivingPayees = CreateObject("Scripting.Dictionary")
    survivingPayees.CompareMode = vbTextCompare
    Dim lastCat As Object: Set lastCat = CreateObject("Scripting.Dictionary")
    lastCat.CompareMode = vbTextCompare
    Dim lastCatDate As Object: Set lastCatDate = CreateObject("Scripting.Dictionary")
    lastCatDate.CompareMode = vbTextCompare
    Dim i As Long
    Dim pName As String, pType As String, pCat As String
    Dim pDate As Variant
    For i = 1 To mPlanRows
        If Nz(mPlanVals(i, mPcTransID), "") <> "" Then
            pName = Trim(Nz(mPlanVals(i, mPcPayee), ""))
            If pName <> "" Then
                If mPlanDoomed(i) Then
                    If Not archPayees.Exists(pName) Then archPayees.Add pName, True
                    pType = CStr(Nz(mPlanVals(i, mPcType), ""))
                    pCat = Trim(CStr(Nz(mPlanVals(i, mPcCat), "")))
                    pDate = mPlanVals(i, mPcDate)
                    If (pType = "Charge" Or pType = "Credit") And pCat <> "" _
                       And Nz(mPlanVals(i, mPcParent), "") = "" And IsDate(pDate) Then
                        If Not lastCat.Exists(pName) Then
                            lastCat.Add pName, pCat
                            lastCatDate.Add pName, CDate(pDate)
                        ElseIf CDate(pDate) >= CDate(lastCatDate(pName)) Then
                            lastCat(pName) = pCat
                            lastCatDate(pName) = CDate(pDate)
                        End If
                    End If
                Else
                    If Not survivingPayees.Exists(pName) Then survivingPayees.Add pName, True
                End If
            End If
        End If
    Next i

    If archPayees.count = 0 Then Exit Sub

    ' Scheduled transactions
    Dim tblSched As ListObject
    Set tblSched = modFinance.GetTable(modFinance.TBL_SCHEDULED)
    If Not tblSched Is Nothing Then
        If tblSched.ListRows.count > 0 Then
            Dim colSchedPayee As Long: colSchedPayee = tblSched.ListColumns("PayeeName").Index
            For i = 1 To tblSched.ListRows.count
                Dim schP As String
                schP = Trim(Nz(tblSched.ListRows(i).Range.Cells(1, colSchedPayee).Value, ""))
                If schP <> "" Then
                    If Not survivingPayees.Exists(schP) Then survivingPayees.Add schP, True
                End If
            Next i
        End If
    End If

    ' Existing tbl_PayeeArchive entries
    Dim tblPA As ListObject
    Set tblPA = GetPayeeArchiveTable()
    If tblPA Is Nothing Then Exit Sub

    Dim existingArchived As Object: Set existingArchived = CreateObject("Scripting.Dictionary")
    existingArchived.CompareMode = vbTextCompare
    Dim colPAName As Long: colPAName = tblPA.ListColumns("PayeeName").Index

    If tblPA.ListRows.count > 0 Then
        If Not (tblPA.ListRows.count = 1 And _
                Nz(tblPA.ListRows(1).Range.Cells(1, colPAName).Value, "") = "") Then
            For i = 1 To tblPA.ListRows.count
                Dim eap As String
                eap = Trim(Nz(tblPA.ListRows(i).Range.Cells(1, colPAName).Value, ""))
                If eap <> "" Then
                    If Not existingArchived.Exists(eap) Then existingArchived.Add eap, True
                End If
            Next i
        End If
    End If

    ' Find orphaned payees (in archived but not in surviving or already archived)
    Dim orphaned As New Collection
    Dim key As Variant
    For Each key In archPayees.keys
        If Not survivingPayees.Exists(key) And Not existingArchived.Exists(key) Then
            orphaned.Add CStr(key)
        End If
    Next key

    If orphaned.count = 0 Then Exit Sub

    ' Write orphaned payees to tbl_PayeeArchive
    Dim colPADate As Long: colPADate = tblPA.ListColumns("ArchivedDate").Index
    Dim colPACat As Long: colPACat = 0
    If modFinance.TableHasColumn(tblPA, "LastCategoryID") Then
        colPACat = tblPA.ListColumns("LastCategoryID").Index
    Else
        Debug.Print "PreserveOrphanedPayees: tbl_PayeeArchive has no LastCategoryID column; categories not archived."
    End If
    ' The first row is read only when the table has exactly one row: VBA
    ' evaluates both sides of And, and a new workbook's archive table has
    ' no rows at all.
    Dim isFirstRowEmpty As Boolean
    isFirstRowEmpty = False
    If tblPA.ListRows.count = 1 Then
        isFirstRowEmpty = (Nz(tblPA.ListRows(1).Range.Cells(1, colPAName).Value, "") = "")
    End If

    Dim j As Long
    For j = 1 To orphaned.count
        Dim newRow As ListRow
        If isFirstRowEmpty And j = 1 Then
            Set newRow = tblPA.ListRows(1)
        Else
            Set newRow = tblPA.ListRows.Add
        End If
        newRow.Range.Cells(1, colPAName).Value = orphaned(j)
        newRow.Range.Cells(1, colPADate).Value = Now
        If colPACat > 0 Then
            If lastCat.Exists(orphaned(j)) Then
                newRow.Range.Cells(1, colPACat).Value = CStr(lastCat(orphaned(j)))
            Else
                newRow.Range.Cells(1, colPACat).Value = ""
            End If
        End If
    Next j
End Sub

Private Function GetPayeeArchiveTable() As ListObject
    ' The archive table exists natively on its sheet and is never created
    ' by code (its column formats are native). A missing table is raised
    ' as an error so a rollover cannot silently skip archiving; restore
    ' the sheet from the pristine copy.
    Set GetPayeeArchiveTable = modFinance.GetTable(modFinance.TBL_PAYEE_ARCHIVE)
    If GetPayeeArchiveTable Is Nothing Then
        Err.Raise vbObjectError + 5102, "modRollover.GetPayeeArchiveTable", _
                  "Archive table 'tbl_PayeeArchive' is missing. Restore the sheet 'data_arch_payee' from the pristine copy."
    End If
End Function

' ============================================================
' PRIVATE: Step 6 - Snapshot Budget Actuals
' ============================================================

Private Sub SnapshotBudgetActuals(cutoffDate As Date)

    ' Get or create tbl_BudgetArchive
    Dim tblArch As ListObject
    Set tblArch = GetBudgetArchiveTable()
    If tblArch Is Nothing Then Exit Sub

    Dim colArcCat As Long: colArcCat = tblArch.ListColumns("CategoryID").Index
    Dim colArcYear As Long: colArcYear = tblArch.ListColumns("BudgetYear").Index
    Dim colArcMonth As Long: colArcMonth = tblArch.ListColumns("BudgetMonth").Index
    Dim colArcBudAmt As Long: colArcBudAmt = tblArch.ListColumns("BudgetAmount").Index
    Dim colArcActAmt As Long: colArcActAmt = tblArch.ListColumns("ActualAmount").Index
    Dim colArcDate As Long: colArcDate = tblArch.ListColumns("ArchivedDate").Index
    Dim colArcID As Long: colArcID = tblArch.ListColumns("ArchiveID").Index

    ' Existing archive keys: one read of the archive body; every row that
    ' carries an ArchiveID counts, and each key remembers its first row so
    ' a month already archived can take more spending.
    Dim existingKeys As Object: Set existingKeys = CreateObject("Scripting.Dictionary")
    Dim existingCount As Long: existingCount = tblArch.ListRows.count
    Dim archVals As Variant
    Dim k As Long
    If existingCount > 0 Then
        archVals = tblArch.DataBodyRange.Value
        For k = 1 To existingCount
            If Nz(archVals(k, colArcID), "") <> "" Then
                Dim ek As String
                ek = Nz(archVals(k, colArcCat), "") & "|" & _
                     Nz(archVals(k, colArcYear), "") & "|" & _
                     Nz(archVals(k, colArcMonth), "")
                If Not existingKeys.Exists(ek) Then existingKeys.Add ek, k
            End If
        Next k
    End If

    ' The blank first row is reused for the first new row only when it is
    ' the table's single row (the same rule the row-at-a-time writer used).
    ' It is read only when that row exists: VBA evaluates both sides of
    ' And, and a new workbook's archive table has no rows at all.
    Dim isFirstRowEmpty As Boolean
    isFirstRowEmpty = False
    If existingCount = 1 Then
        isFirstRowEmpty = (Nz(tblArch.ListRows(1).Range.Cells(1, colArcID).Value, "") = "")
    End If

    ' Actual spending per category per closed month, from exactly the
    ' entries this rollover removes (see BuildArchivedActivity).
    Dim activity As Object
    Set activity = BuildArchivedActivity(cutoffDate)

    ' A month already archived (by an earlier rollover) takes the newly
    ' removed entries' spending: an entry typed later with a date in that
    ' month, or the older part of an entry an earlier rollover kept.
    Dim actKey As Variant
    Dim addedToExisting As Long: addedToExisting = 0
    If existingCount > 0 And activity.count > 0 Then
        Dim actCol() As Variant
        ReDim actCol(1 To existingCount, 1 To 1)
        For k = 1 To existingCount
            actCol(k, 1) = archVals(k, colArcActAmt)
        Next k
        For Each actKey In activity.keys
            If existingKeys.Exists(actKey) Then
                k = existingKeys(actKey)
                actCol(k, 1) = modFinance.AsMoney(CDbl(Nz(actCol(k, 1), 0)) + CDbl(activity(actKey)))   ' Money boundary
                addedToExisting = addedToExisting + 1
            End If
        Next actKey
        If addedToExisting > 0 Then WriteArchiveColumn tblArch, colArcActAmt, 1, actCol
    End If

    ' Rows to write, keyed "CategoryID|Year|Month" -> Array(catID, year,
    ' month, budgetAmount). Budgeted rows whose period has closed go first
    ' (their budget amount comes from tbl_Budget), then every category-
    ' month with activity that has no archive row yet (budget amount 0).
    Dim newRows As Object: Set newRows = CreateObject("Scripting.Dictionary")

    Dim tblBudget As ListObject
    Set tblBudget = modFinance.GetTable(modFinance.TBL_BUDGET)
    If Not tblBudget Is Nothing Then
        If tblBudget.ListRows.count > 0 Then
            Dim colCatID As Long: colCatID = tblBudget.ListColumns("CategoryID").Index
            Dim colYear As Long: colYear = tblBudget.ListColumns("BudgetYear").Index
            Dim colMonth As Long: colMonth = tblBudget.ListColumns("BudgetMonth").Index
            Dim colBAmount As Long: colBAmount = tblBudget.ListColumns("BudgetAmount").Index

            Dim budCount As Long: budCount = tblBudget.ListRows.count
            Dim budVals As Variant
            budVals = tblBudget.DataBodyRange.Value

            Dim i As Long
            For i = 1 To budCount
                Dim bYear As Long: bYear = CLng(Nz(budVals(i, colYear), 0))
                Dim bMonth As Long: bMonth = CLng(Nz(budVals(i, colMonth), 0))
                If IsBudgetRowArchived(bYear, bMonth, cutoffDate) Then
                    Dim catID As String: catID = Nz(budVals(i, colCatID), "")
                    Dim dupKey As String: dupKey = catID & "|" & bYear & "|" & bMonth
                    If catID <> "" And Not existingKeys.Exists(dupKey) And Not newRows.Exists(dupKey) Then
                        ' Money boundary: quantize the budget amount as it is picked up
                        newRows.Add dupKey, Array(catID, bYear, bMonth, _
                                                  modFinance.AsMoney(CDbl(Nz(budVals(i, colBAmount), 0))))
                    End If
                End If
            Next i
        End If
    End If

    Dim budgetedCount As Long: budgetedCount = newRows.count

    For Each actKey In activity.keys
        If Not existingKeys.Exists(actKey) And Not newRows.Exists(actKey) Then
            Dim parts As Variant
            parts = Split(actKey, "|")
            newRows.Add actKey, Array(CStr(parts(0)), CLng(parts(1)), CLng(parts(2)), 0#)
        End If
    Next actKey

    Dim newCount As Long: newCount = newRows.count
    If newCount = 0 Then
        Debug.Print "SnapshotBudgetActuals: no new archive rows through " & modFinance.FormatDateShort(cutoffDate) & _
                    " (" & addedToExisting & " archived month(s) took more spending)"
        Exit Sub
    End If

    ' Fill one block per archive column. Currency elements are quantized
    ' at the array fill (the activity values already are).
    Dim newID() As Variant, newCat() As Variant, newYear() As Variant
    Dim newMonth() As Variant, newBAmt() As Variant, newAAmt() As Variant
    Dim newDate() As Variant
    ReDim newID(1 To newCount, 1 To 1)
    ReDim newCat(1 To newCount, 1 To 1)
    ReDim newYear(1 To newCount, 1 To 1)
    ReDim newMonth(1 To newCount, 1 To 1)
    ReDim newBAmt(1 To newCount, 1 To 1)
    ReDim newAAmt(1 To newCount, 1 To 1)
    ReDim newDate(1 To newCount, 1 To 1)

    Dim nextIDNum As Long: nextIDNum = GetMaxArchiveIDNum(tblArch)
    ' A number issued before, even one a delete freed, is never issued again
    If modFinance.LastIDIssued("BDA-") > nextIDNum Then nextIDNum = modFinance.LastIDIssued("BDA-")
    nextIDNum = nextIDNum + 1
    modFinance.NoteIDIssued "BDA-", nextIDNum + newCount - 1
    Dim stampNow As Date: stampNow = Now
    Dim n As Long: n = 0
    For Each actKey In newRows.keys
        n = n + 1
        Dim info As Variant
        info = newRows(actKey)
        newID(n, 1) = "BDA-" & Format(nextIDNum, "000000")
        nextIDNum = nextIDNum + 1
        newCat(n, 1) = CStr(info(0))
        newYear(n, 1) = CLng(info(1))
        newMonth(n, 1) = CLng(info(2))
        newBAmt(n, 1) = CDbl(info(3))
        newAAmt(n, 1) = ArchivedActualFor(activity, CStr(info(0)), CLng(info(1)), CLng(info(2)))
        newDate(n, 1) = stampNow
    Next actKey

    ' Extend the table ONCE, then write each column as one block.
    ' Resize is a no-op on a zero-row table, so that case materializes
    ' its first row with ListRows.Add before resizing.
    Dim firstFill As Long, rowsToAdd As Long
    If existingCount = 0 Then
        tblArch.ListRows.Add
        firstFill = 1
        rowsToAdd = newCount - 1
    ElseIf isFirstRowEmpty Then
        firstFill = 1
        rowsToAdd = newCount - 1
    Else
        firstFill = existingCount + 1
        rowsToAdd = newCount
    End If
    If rowsToAdd > 0 Then
        tblArch.Resize tblArch.Range.Resize(tblArch.Range.Rows.count + rowsToAdd)
    End If
    If tblArch.ListRows.count < firstFill + newCount - 1 Then
        Err.Raise vbObjectError + 5101, "SnapshotBudgetActuals", _
                  "The budget archive table could not be extended to hold " & _
                  newCount & " new row(s)."
    End If

    WriteArchiveColumn tblArch, colArcID, firstFill, newID
    WriteArchiveColumn tblArch, colArcCat, firstFill, newCat
    WriteArchiveColumn tblArch, colArcYear, firstFill, newYear
    WriteArchiveColumn tblArch, colArcMonth, firstFill, newMonth
    WriteArchiveColumn tblArch, colArcBudAmt, firstFill, newBAmt
    WriteArchiveColumn tblArch, colArcActAmt, firstFill, newAAmt
    WriteArchiveColumn tblArch, colArcDate, firstFill, newDate

    Debug.Print "SnapshotBudgetActuals: archived " & newCount & " row(s) through " & _
                modFinance.FormatDateShort(cutoffDate) & " (" & budgetedCount & _
                " budgeted, " & (newCount - budgetedCount) & " activity only; " & _
                addedToExisting & " archived month(s) took more spending)"
End Sub

' ------------------------------------------------------------
' BuildArchivedActivity - actual spending per category per month
' over exactly the entries this rollover removes, computed the way
' the Budgeting sheet computes it: Charge minus Credit on the
' transaction Amount, shown positive for income categories. Only
' Income and Expense categories take part (the ones the Budgeting
' sheet and the Spending vs Budget report track). Keyed
' "CategoryID|Year|Month"; every category-month with activity gets
' a key whether or not a budget row exists for it.
' ------------------------------------------------------------
Private Function BuildArchivedActivity(ByVal cutoffDate As Date) As Object
    Dim activity As Object: Set activity = CreateObject("Scripting.Dictionary")
    Set BuildArchivedActivity = activity
    If Not mPlanReady Then Exit Function

    ' Category types, one read
    Dim catType As Object: Set catType = CreateObject("Scripting.Dictionary")
    Dim tblCat As ListObject
    Set tblCat = modFinance.GetTable(modFinance.TBL_CATEGORIES)
    If tblCat Is Nothing Then Exit Function
    If tblCat.ListRows.count = 0 Then Exit Function
    Dim colCID As Long: colCID = tblCat.ListColumns("CategoryID").Index
    Dim colCType As Long: colCType = tblCat.ListColumns("CategoryType").Index
    Dim catVals As Variant
    catVals = tblCat.DataBodyRange.Value
    Dim k As Long
    For k = 1 To tblCat.ListRows.count
        Dim cID As String: cID = Nz(catVals(k, colCID), "")
        If cID <> "" Then catType(cID) = Nz(catVals(k, colCType), "")
    Next k

    Dim i As Long
    For i = 1 To mPlanRows
        If mPlanDoomed(i) Then
            Dim tDate As Variant: tDate = mPlanVals(i, mPcDate)
            If IsDate(tDate) Then
                Dim tYear As Long: tYear = Year(CDate(tDate))
                Dim tMonth As Long: tMonth = Month(CDate(tDate))
                If IsBudgetRowArchived(tYear, tMonth, cutoffDate) Then
                    Dim tCat As String: tCat = Nz(mPlanVals(i, mPcCat), "")
                    If catType.Exists(tCat) Then
                        Dim cType As String: cType = catType(tCat)
                        If cType = "Income" Or cType = "Expense" Then
                            Dim tType As String: tType = Nz(mPlanVals(i, mPcType), "")
                            Dim delta As Double: delta = 0
                            If tType = "Charge" Then
                                delta = CDbl(Nz(mPlanVals(i, mPcAmt), 0))
                            ElseIf tType = "Credit" Then
                                delta = -CDbl(Nz(mPlanVals(i, mPcAmt), 0))
                            End If
                            If delta <> 0 Then
                                If cType = "Income" Then delta = -delta
                                Dim actKey As String
                                actKey = tCat & "|" & tYear & "|" & tMonth
                                If activity.Exists(actKey) Then
                                    activity(actKey) = modFinance.AsMoney(activity(actKey) + delta)   ' Money boundary: accumulate in cents
                                Else
                                    activity(actKey) = modFinance.AsMoney(delta)
                                End If
                            End If
                        End If
                    End If
                End If
            End If
        End If
    Next i
End Function

' ------------------------------------------------------------
' ArchivedActualFor - the actual amount for one archive row from the
' activity map: a monthly row reads its own key; an annual row
' (month 0) sums the twelve months of its year.
' ------------------------------------------------------------
Private Function ArchivedActualFor(activity As Object, ByVal catID As String, _
                                   ByVal bYear As Long, ByVal bMonth As Long) As Double
    ArchivedActualFor = 0
    If bMonth >= 1 And bMonth <= 12 Then
        Dim monthKey As String
        monthKey = catID & "|" & bYear & "|" & bMonth
        If activity.Exists(monthKey) Then ArchivedActualFor = CDbl(activity(monthKey))
    Else
        Dim total As Double: total = 0
        Dim m As Long
        For m = 1 To 12
            Dim yearKey As String
            yearKey = catID & "|" & bYear & "|" & m
            If activity.Exists(yearKey) Then total = modFinance.AsMoney(total + CDbl(activity(yearKey)))   ' Money boundary
        Next m
        ArchivedActualFor = total
    End If
End Function

Private Function GetBudgetArchiveTable() As ListObject
    ' The archive table exists natively on its sheet and is never created
    ' by code (its column formats are native). A missing table is raised
    ' as an error so a rollover cannot silently skip archiving; restore
    ' the sheet from the pristine copy.
    Set GetBudgetArchiveTable = modFinance.GetTable(modFinance.TBL_BUDGET_ARCHIVE)
    If GetBudgetArchiveTable Is Nothing Then
        Err.Raise vbObjectError + 5102, "modRollover.GetBudgetArchiveTable", _
                  "Archive table 'tbl_BudgetArchive' is missing. Restore the sheet 'data_arch_budget' from the pristine copy."
    End If
End Function

Private Function GetMaxArchiveIDNum(tblArch As ListObject) As Long
    GetMaxArchiveIDNum = 0
    If tblArch.ListRows.count = 0 Then Exit Function

    Dim colID As Long: colID = tblArch.ListColumns("ArchiveID").Index
    Dim i As Long
    For i = 1 To tblArch.ListRows.count
        Dim idVal As String: idVal = Nz(tblArch.ListRows(i).Range.Cells(1, colID).Value, "")
        If Left(idVal, 4) = "BDA-" Then
            Dim num As Long
            On Error Resume Next
            num = CLng(Mid(idVal, 5))
            On Error GoTo 0
            If num > GetMaxArchiveIDNum Then GetMaxArchiveIDNum = num
        End If
    Next i
End Function

' ============================================================
' PRIVATE: Step 7 - Update Opening Balances
' ============================================================
' Each account's Starting Balance takes the total of its entries this
' rollover removes, so its balance does not change. An account started
' on or before the cutoff (or with no start date) also gets the day
' after the cutoff as its Tracking Start Date and a LastRolloverDate
' stamp; an account started after the cutoff keeps its date. Returns
' the number of accounts whose start date moved.
Private Function UpdateOpeningBalances(cutoffDate As Date) As Long
    UpdateOpeningBalances = 0
    If Not mPlanReady Then Exit Function

    Dim tblAcct As ListObject
    Set tblAcct = modFinance.GetTable(modFinance.TBL_ACCOUNTS)
    If tblAcct Is Nothing Then Exit Function
    If tblAcct.ListRows.count = 0 Then Exit Function

    Dim colAcctID As Long: colAcctID = tblAcct.ListColumns("AccountID").Index
    Dim colOpenBal As Long: colOpenBal = tblAcct.ListColumns("OpeningBalance").Index
    Dim colOpenDate As Long: colOpenDate = tblAcct.ListColumns("OpeningDate").Index
    Dim colRollDate As Long: colRollDate = tblAcct.ListColumns("LastRolloverDate").Index

    ' Total of the removed entries per account
    Dim delta As Object: Set delta = CreateObject("Scripting.Dictionary")
    Dim i As Long
    Dim tAcct As String
    For i = 1 To mPlanRows
        If mPlanDoomed(i) Then
            tAcct = Nz(mPlanVals(i, mPcAcct), "")
            If tAcct <> "" Then
                If delta.Exists(tAcct) Then
                    delta(tAcct) = modFinance.AsMoney(delta(tAcct) + PlanSigned(i))   ' Money boundary: accumulate in cents
                Else
                    delta.Add tAcct, modFinance.AsMoney(PlanSigned(i))
                End If
            End If
        End If
    Next i

    Dim acctVals As Variant
    acctVals = tblAcct.DataBodyRange.Value

    Dim movedCount As Long: movedCount = 0
    Dim newOpenDate As Date: newOpenDate = cutoffDate + 1
    Dim aid As String
    Dim startedByCutoff As Boolean
    Dim d As Double

    For i = 1 To tblAcct.ListRows.count
        aid = Nz(acctVals(i, colAcctID), "")
        If aid <> "" Then
            startedByCutoff = True
            If IsDate(acctVals(i, colOpenDate)) Then
                startedByCutoff = (CDate(acctVals(i, colOpenDate)) <= cutoffDate)
            End If

            d = 0
            If delta.Exists(aid) Then d = CDbl(delta(aid))

            With tblAcct.ListRows(i).Range
                If d <> 0 Then
                    .Cells(1, colOpenBal).Value = modFinance.AsMoney(CDbl(Nz(acctVals(i, colOpenBal), 0)) + d)
                End If
                If startedByCutoff Then
                    .Cells(1, colOpenDate).Value = newOpenDate
                    .Cells(1, colRollDate).Value = Now
                    movedCount = movedCount + 1
                End If
            End With
        End If
    Next i

    UpdateOpeningBalances = movedCount
End Function

' ============================================================
' PRIVATE: Delete archived transactions (the removal plan)
' ============================================================
' Removes exactly the rows the plan flagged, after checking that the
' table still holds them where the plan found them.
Private Function DeleteArchivedTransactions() As Long
    DeleteArchivedTransactions = 0
    If Not mPlanReady Then
        Err.Raise vbObjectError + 5115, "DeleteArchivedTransactions", _
                  "the list of entries to remove was not ready."
    End If

    Dim tblTrans As ListObject
    Set tblTrans = modFinance.GetTable(modFinance.TBL_TRANSACTIONS)
    If tblTrans Is Nothing Then
        Err.Raise vbObjectError + 5116, "DeleteArchivedTransactions", _
                  "the transaction table could not be found."
    End If
    If tblTrans.ListRows.count <> mPlanRows Then
        Err.Raise vbObjectError + 5117, "DeleteArchivedTransactions", _
                  "the transaction list changed while the rollover was running."
    End If

    Dim ids As Variant
    ids = tblTrans.ListColumns(mPcTransID).DataBodyRange.Value
    If Not IsArray(ids) Then
        Dim oneID As Variant
        oneID = ids
        ReDim ids(1 To 1, 1 To 1)
        ids(1, 1) = oneID
    End If

    Dim i As Long
    For i = 1 To mPlanRows
        If mPlanDoomed(i) Then
            If CStr(Nz(ids(i, 1), "")) <> CStr(Nz(mPlanVals(i, mPcTransID), "")) Then
                Err.Raise vbObjectError + 5117, "DeleteArchivedTransactions", _
                          "the transaction list changed while the rollover was running."
            End If
        End If
    Next i

    DeleteArchivedTransactions = modFinance.DeleteTableRowsInBlocks(tblTrans, mPlanDoomed)
End Function

Private Sub MarkFamilyToKeep(ByVal transID As String, _
                              parentOf As Object, _
                              childrenOf As Object, _
                              linkedPair As Object, _
                              linkedFrom As Object, _
                              keepSet As Object)
    ' Keeps transID and every entry joined to it, however far: its split
    ' parent and lines, its linked partner in either direction, and
    ' their own parents, lines and partners in turn.
    Dim pending As Collection
    Dim thisID As String
    Dim member As Variant

    If keepSet.Exists(transID) Then Exit Sub
    Set pending = New Collection
    keepSet(transID) = True
    pending.Add transID
    Do While pending.count > 0
        thisID = CStr(pending(1))
        pending.Remove 1
        If parentOf.Exists(thisID) Then AddToKeep CStr(parentOf(thisID)), keepSet, pending
        If childrenOf.Exists(thisID) Then
            For Each member In childrenOf(thisID)
                AddToKeep CStr(member), keepSet, pending
            Next member
        End If
        If linkedPair.Exists(thisID) Then AddToKeep CStr(linkedPair(thisID)), keepSet, pending
        If linkedFrom.Exists(thisID) Then
            For Each member In linkedFrom(thisID)
                AddToKeep CStr(member), keepSet, pending
            Next member
        End If
    Loop
End Sub

' AddToKeep - marks one entry kept and queues it, so its own family is
' looked at in turn; an entry already kept is not queued again.
Private Sub AddToKeep(ByVal transID As String, keepSet As Object, pending As Collection)
    If Len(transID) = 0 Then Exit Sub
    If keepSet.Exists(transID) Then Exit Sub
    keepSet(transID) = True
    pending.Add transID
End Sub

' ============================================================
' PRIVATE: Delete archived reconciliations (keeps newest per account)
' ============================================================
Private Function DeleteArchivedReconciliations(cutoffDate As Date) As Long
    DeleteArchivedReconciliations = 0

    Dim tblRecon As ListObject
    Set tblRecon = modFinance.GetTable(modFinance.TBL_BANK_RECONCIL)
    If tblRecon Is Nothing Then Exit Function
    If tblRecon.ListRows.count = 0 Then Exit Function

    Dim colAcctID As Long: colAcctID = tblRecon.ListColumns("AccountID").Index
    Dim colStmtDate As Long: colStmtDate = tblRecon.ListColumns("StatementDate").Index
    Dim colCompleted As Long: colCompleted = tblRecon.ListColumns("IsCompleted").Index

    Dim templateRowIndex As Long
    templateRowIndex = modFinance.DetectTemplateRow(tblRecon)

    ' One read of the body; the passes below index the array
    Dim rowCount As Long: rowCount = tblRecon.ListRows.count
    Dim vals As Variant
    vals = tblRecon.DataBodyRange.Value

    ' Find the most recent completed reconciliation per account
    Dim latestPerAcct As Object: Set latestPerAcct = CreateObject("Scripting.Dictionary")

    Dim i As Long
    For i = 1 To rowCount
        If i <> templateRowIndex Then
            Dim aid As String: aid = Nz(vals(i, colAcctID), "")
            Dim stmtDt As Variant: stmtDt = vals(i, colStmtDate)
            Dim isComp As Boolean: isComp = modFinance.IsYesOrTrue(vals(i, colCompleted))

            If aid <> "" And IsDate(stmtDt) And isComp Then
                If CDate(stmtDt) <= cutoffDate Then
                    If latestPerAcct.Exists(aid) Then
                        If CDate(stmtDt) > CDate(latestPerAcct(aid)("Date")) Then
                            latestPerAcct(aid)("Date") = CDate(stmtDt)
                            latestPerAcct(aid)("RowIndex") = i
                        End If
                    Else
                        Dim info As Object: Set info = CreateObject("Scripting.Dictionary")
                        info.Add "Date", CDate(stmtDt)
                        info.Add "RowIndex", i
                        latestPerAcct.Add aid, info
                    End If
                End If
            End If
        End If
    Next i

    ' Build set of row indices to KEEP
    Dim keepRows As Object: Set keepRows = CreateObject("Scripting.Dictionary")
    Dim key As Variant
    For Each key In latestPerAcct.keys
        keepRows(latestPerAcct(key)("RowIndex")) = True
    Next key

    ' Flag the rows to remove, then remove them in blocks
    Dim doomed() As Boolean
    ReDim doomed(1 To rowCount)
    For i = 1 To rowCount
        If i <> templateRowIndex Then
            Dim rDate As Variant: rDate = vals(i, colStmtDate)
            If IsDate(rDate) Then
                If CDate(rDate) <= cutoffDate Then
                    If Not keepRows.Exists(i) Then doomed(i) = True
                End If
            End If
        End If
    Next i

    DeleteArchivedReconciliations = modFinance.DeleteTableRowsInBlocks(tblRecon, doomed)
End Function

' ============================================================
' PRIVATE: Step 10 - Delete Archived Budget Rows (BULK)
' Uses range-based bulk deletion instead of per-row ListRows.Delete.
' ============================================================
Private Function DeleteArchivedBudgetRows(cutoffDate As Date) As Long
    DeleteArchivedBudgetRows = 0

    Dim tblBudget As ListObject
    Set tblBudget = modFinance.GetTable(modFinance.TBL_BUDGET)
    If tblBudget Is Nothing Then Exit Function
    If tblBudget.ListRows.count = 0 Then Exit Function

    Dim colYear As Long: colYear = tblBudget.ListColumns("BudgetYear").Index
    Dim colMonth As Long: colMonth = tblBudget.ListColumns("BudgetMonth").Index

    Dim templateRowIndex As Long
    templateRowIndex = modFinance.DetectTemplateRow(tblBudget)

    ' One read of the body, then flag every row whose period closes on
    ' or before the cutoff (the same rule the snapshot used to archive it)
    Dim rowCount As Long: rowCount = tblBudget.ListRows.count
    Dim vals As Variant
    vals = tblBudget.DataBodyRange.Value

    Dim doomed() As Boolean
    ReDim doomed(1 To rowCount)

    Dim i As Long
    For i = 1 To rowCount
        If i <> templateRowIndex Then
            Dim bYear As Long: bYear = CLng(Nz(vals(i, colYear), 0))
            Dim bMonth As Long: bMonth = CLng(Nz(vals(i, colMonth), 0))
            If IsBudgetRowArchived(bYear, bMonth, cutoffDate) Then doomed(i) = True
        End If
    Next i

    DeleteArchivedBudgetRows = modFinance.DeleteTableRowsInBlocks(tblBudget, doomed)
End Function

' ============================================================
' PRIVATE: Which budget rows a cutoff archives
' ============================================================
' True when the row's budget period closes on or before the cutoff.
' A monthly row (BudgetMonth 1-12) compares its month end; an annual
' row (BudgetMonth 0) compares its year end, so it goes only with a
' December cutoff. Months after a mid-year cutoff stay live, which is
' what the Budgeting help promises and what the report and the
' Budgeting sheet assume when they blend live and archived months.
Private Function IsBudgetRowArchived(ByVal bYear As Long, ByVal bMonth As Long, _
                                     ByVal cutoffDate As Date) As Boolean
    IsBudgetRowArchived = False
    If bYear <= 0 Then Exit Function

    Dim periodEnd As Date
    If bMonth >= 1 And bMonth <= 12 Then
        periodEnd = DateSerial(bYear, bMonth + 1, 0)
    Else
        periodEnd = DateSerial(bYear, 12, 31)
    End If

    IsBudgetRowArchived = (periodEnd <= cutoffDate)
End Function

' ============================================================
' PRIVATE: One-block column write for the budget archive
' ============================================================
' Writes an (n x 1) block into one table column starting at the given
' data row. A formula-owned column is never written; the skip is
' reported so a future column change cannot stomp a formula silently.
Private Sub WriteArchiveColumn(tbl As ListObject, ByVal colIdx As Long, _
                               ByVal firstRow As Long, blockVals As Variant)
    Dim n As Long: n = UBound(blockVals, 1)
    If n < 1 Then Exit Sub

    Dim colBody As Range
    Set colBody = tbl.ListColumns(colIdx).DataBodyRange

    Dim hf As Variant
    hf = colBody.HasFormula
    If IsNull(hf) Then hf = True
    If hf Then
        Debug.Print "WriteArchiveColumn: SKIPPED formula-owned column " & _
                    tbl.ListColumns(colIdx).Name & " in " & tbl.Name
        Exit Sub
    End If

    colBody.Cells(firstRow, 1).Resize(n, 1).Value = blockVals
End Sub

' ============================================================
' PRIVATE: Step 11 - Refresh after the removal steps
' ============================================================
' Returns "" when every refresh ran, else the reason one failed.
Private Function RefreshAfterRollover() As String
    RefreshAfterRollover = ""
    On Error GoTo RefreshFail

    Application.StatusBar = "Rollover: Refreshing forecasts..."
    ' Import Bank Records is emptied, as opening the workbook empties it: a
    ' list read before the rollover may hold rows of the archived period,
    ' and a file read again leaves those rows out. The reset prints its own
    ' failure and never stops the rest of this refresh.
    modImport.ResetImportSheet
    modDebtPlan.RefreshDebtPlan
    modCashFlow.RefreshCashFlowForecast
    ' The Budgeting grid is redrawn from the table. What was on screen is
    ' discarded first: saving it would put the archived months back.
    modBudget.InvalidateBudgetGridSession
    modBudget.PopulateBudgetGrid
    ' A sheet the reset did not empty is named in the summary, so a list
    ' left on it is not taken for one read after the rollover.
    If Not modImport.ImportSheetEmptied() Then
        RefreshAfterRollover = "Import Bank Records was not emptied"
        Debug.Print "RefreshAfterRollover: Import Bank Records still names a file or holds a list after its reset."
    End If
    Exit Function

RefreshFail:
    RefreshAfterRollover = Err.description
    Debug.Print "RefreshAfterRollover: " & Err.Number & " - " & Err.description
End Function
