Attribute VB_Name = "modDebtPlan"
' ============================================================
' modDebtPlan - Debt Reduction Module
' ============================================================
' Computed-currency writes route through modFinance.AsMoney.
' ============================================================
' PURPOSE: Implements Avalanche and Snowball debt reduction
'          strategies with automatic payment calculations
'          and scheduled transaction integration.
' ============================================================
' DEPENDENCIES:
'   - tbl_Accounts (data_accts worksheet)
'   - tbl_AcctLoan (data_accts_loan worksheet)
'   - tbl_AcctCreditCard (data_accts_cc worksheet)
'   - tbl_ScheduledTrans (data_sched worksheet)
'   - tbl_DebtPlanProjections (data_debt worksheet - hidden)
'   - tbl_Budget and tbl_Categories (the budget-based monthly budget)
'   - tbl_EscrowItems (a loan's escrow categories)
'   - modCashFlow (the checking-account curve and the forecast refresh)
'   - Config_Strategy (named range on Debt Reduction worksheet)
'   - DebtReductionMsgArea / DebtReductionMsgAreaSev (message cell + severity)
' ============================================================
' STRATEGIES:
'   Avalanche - Pay minimums on all, extra to highest rate first
'   Snowball  - Pay minimums on all, extra to lowest balance first
' ============================================================
' HOW A REFRESH WORKS:
'   1. Monthly Budget for Debt = the lower of the month's budget
'      (income minus expenses, plus the budgeted interest and escrow
'      the plan's minimums already carry) and the scheduled income
'      minus bills; whichever side does not exist is skipped. A month's
'      budget that holds expenses and no income takes the scheduled
'      income in place of the budgeted income.
'   2. This month's payments: minimum on every in-plan account, the
'      rest handed down the strategy list and capped so the forecast
'      account never goes below zero at any due date in the forecast
'      window (DistributeExtraTimed); an account paid from another
'      account is capped at its balance only. These are the figures on
'      the grid's Plan Payment column, the schedules and projection
'      month 1.
'   3. The projection: every in-plan account simulated month by month
'      from one shared pool (the budget less that month's minimums),
'      re-sorted by strategy each month, so a paid-off account's money
'      rolls to the next; a card's minimum follows its projected
'      balance, and a card paid less than its interest owes the rest;
'      an intro rate switches to the regular rate when it expires;
'      balances are kept in cents. The "Original" comparison is the
'      same simulation at minimums only.
'   4. The message area carries only what needs the user's attention,
'      and its row grows to show the whole message.
' ============================================================

Option Explicit

' ============================================================
' PRIVATE CONSTANTS
' ============================================================

Private Const DEBT_PLAN_WS As String = "Debt Reduction"
Private Const DEBT_DATA_WS As String = "data_debt"
Private Const ACCOUNTS_WS As String = "data_accts"
Private Const LOANS_WS As String = "data_accts_loan"
Private Const CREDIT_CARDS_WS As String = "data_accts_cc"
Private Const SCHEDULED_WS As String = "data_sched"

Private Const ACCOUNTS_TABLE As String = "tbl_Accounts"
Private Const LOANS_TABLE As String = "tbl_AcctLoan"
Private Const CC_TABLE As String = "tbl_AcctCreditCard"
Private Const SCHEDULED_TABLE As String = "tbl_ScheduledTrans"
Private Const PROJECTIONS_TABLE As String = "tbl_DebtPlanProjections"

' --- Grid geometry contract ---
' Absolute position is SHEET-OWNED: GetGridStartRow / GetGridStartCol
' learn the grid's top-left at runtime from the DP_GridHeader named
' range. Their ErrFallback values mirror the anchor's current row and
' column and are emergency-only; if the anchor is ever moved, update
' the fallbacks to match.
Private Const DP_GRID_HEADER As String = "DP_GridHeader"

' Intra-grid layout is CODE-OWNED: 0-based column offsets RELATIVE to
' the anchor column (absolute column = GetGridStartCol() + offset).
' The Debt Reduction worksheet's change handler reaches the Include in Plan
' boxes and each row's account through IncludeBoxRange and
' IncludeBoxAccountID, which use these offsets.
Private Const COL_INCLUDE As Long = 0        ' Include in Plan check box (Excel's own)
Private Const COL_ACCOUNT_NAME As Long = 1   ' Account Name
Private Const COL_ACCOUNT_TYPE As Long = 2   ' Loan or Credit Card
Private Const COL_BALANCE As Long = 3        ' Current Balance
Private Const COL_RATE As Long = 4           ' Interest Rate
Private Const COL_MIN_PAYMENT As Long = 5    ' Minimum Payment
Private Const COL_PLAN_PAYMENT As Long = 6   ' Debt Plan Payment
Private Const COL_ORIG_PAYOFF As Long = 7    ' Original Payoff Date
Private Const COL_NEW_PAYOFF As Long = 8     ' New Payoff Date
Private Const COL_INTEREST_SAVED As Long = 9 ' Interest Saved
Private Const COL_ACCOUNT_ID As Long = 10    ' AccountID (hidden)

Private Const GRID_NUM_COLS As Long = 11
Private Const DEFAULT_GRID_ROWS As Long = 100

' De-minimis extra-grant floor. An account is only opened as a NEW
' extra-grant recipient when the grant is at least this amount, unless
' the grant completes the account's payoff. This rule can only reduce
' grants - the cash-flow overdraft guard (RecurringExtraCap) is never
' relaxed by it. Residue below the floor stays unallocated until the
' next refresh (reported in the Immediate window).
Private Const PLAN_MIN_EXTRA_GRANT As Double = 1#

' The projection's horizon: fifty years of months. An account not
' paid off by then has no payoff date and is named in the message area.
Private Const MAX_PROJECTION_MONTHS As Long = 600

' The message row: never lower than its design height, as tall as the
' message needs, and never past Excel's tallest row. The height is
' measured in a wrapped cell on a hidden sheet (MSG_MEASURE_NAME) set a
' little narrower than the message's visible columns (MSG_MEASURE_SHARE),
' so a measured height errs tall rather than cutting a line.
Private Const MSG_ROW_MIN_HEIGHT As Double = 45
Private Const MSG_ROW_MAX_HEIGHT As Double = 409
Private Const MSG_MEASURE_NAME As String = "DebtReductionMsgMeasure"
Private Const MSG_MEASURE_SHARE As Double = 0.95

' Sentinel for "no budget rows this month".
Private Const NO_BUDGET_DATA As Double = -999999

Private Function GetGridStartRow() As Long
    Dim errNum As Long
    Dim errDesc As String
    On Error GoTo ErrFallback
    GetGridStartRow = Range(DP_GRID_HEADER).row + 1
    Exit Function
ErrFallback:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "GetGridStartRow error: " & errNum & " - " & errDesc & "; using row 19"
    GetGridStartRow = 19
End Function

Private Function GetGridStartCol() As Long
    Dim errNum As Long
    Dim errDesc As String
    On Error GoTo ErrFallback
    GetGridStartCol = Range(DP_GRID_HEADER).Column
    Exit Function
ErrFallback:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "GetGridStartCol error: " & errNum & " - " & errDesc & "; using column 2"
    GetGridStartCol = 2
End Function

' ============================================================
' PUBLIC: MAIN ENTRY POINTS
' ============================================================

Public Sub RefreshDebtPlan()
    ' Main entry point - recalculates the entire debt plan
    ' Call this when strategy or account inclusion changes

    Dim debtAccounts As Collection
    Dim strategy As String
    Dim monthlyBudget As Double
    Dim budgetSource As String
    Dim incomeNote As String
    Dim haveCurve As Boolean
    Dim lowDate As Date
    Dim lowAmount As Double
    Dim planMessage As String
    Dim planIsError As Boolean
    Dim wasManual As Boolean
    Dim errNum As Long
    Dim errDesc As String

    On Error GoTo ErrorHandler

    ' GUARD: If caller already set manual, don't override on exit
    wasManual = (Application.Calculation = xlCalculationManual)

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    If Not wasManual Then Application.Calculation = xlCalculationManual

    ' Clear any previous message
    ClearDebtPlanMessage

    ' Get configuration
    strategy = GetConfigStrategy()

    ' Collect all debt accounts
    Set debtAccounts = CollectDebtAccounts()

    If debtAccounts.count = 0 Then
        ClearDebtPlanGrid
        UpdateSummarySection 0, 0, 0, 0, "", ""
        ShowDebtPlanMessage "There are no liability accounts in the debt plan yet.", False
        GoTo CleanExit
    End If

    ' Calculate monthly budget available for debt (the lower of the
    ' budget-based and the schedule-based figures; budgetSource says
    ' which side was used: "budget", "schedules", "schedules-only" or
    ' "none"; incomeNote says when a budget with no income took the
    ' scheduled income in its place)
    monthlyBudget = CalculateMonthlyDebtBudget(debtAccounts, budgetSource, incomeNote)

    ' This month's payments: minimums plus the extra handed down the
    ' strategy list, capped by the forecast account's balance curve.
    ' The curve at minimums also tells whether an overdraft is coming
    ' that no plan allocation can prevent (lowDate / lowAmount).
    CalculateDebtPayments debtAccounts, strategy, monthlyBudget, haveCurve, lowDate, lowAmount

    ' Generate projections (the month-by-month simulation, both runs)
    GenerateProjections debtAccounts, strategy, monthlyBudget

    ' This month's amount goes on each account's schedule
    UpdateScheduledTransactions debtAccounts

    ' Force EffectiveAmount formula column to recalculate before cash flow reads it
    ' (Calculation is manual at this point, so formula columns are stale)
    Dim tblSched As ListObject
    Set tblSched = modFinance.GetTable(modFinance.TBL_SCHEDULED)
    If Not tblSched Is Nothing Then
        On Error Resume Next
        tblSched.ListColumns("EffectiveAmount").DataBodyRange.Calculate
        On Error GoTo ErrorHandler
    End If

    ' Write to worksheet grid
    WriteDebtPlanGrid debtAccounts

    ' Update summary section
    UpdateSummaryFromAccounts debtAccounts, monthlyBudget

    ' Refresh cash flow forecast (reflects the schedule amounts just written)
    On Error Resume Next
    modCashFlow.RefreshCashFlowForecast
    On Error GoTo ErrorHandler

    ' Only what needs the user's attention goes to the message area
    planMessage = ComposeDebtPlanMessage(debtAccounts, budgetSource, incomeNote, monthlyBudget, haveCurve, _
                                         lowDate, lowAmount, planIsError)
    If Len(planMessage) > 0 Then
        ShowDebtPlanMessage planMessage, planIsError
    End If

CleanExit:
    If Not wasManual Then Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    ' The screen comes back on unless a navigation button is holding it
    ' until the sheet it is showing has refreshed
    modFinance.ShowScreen
    Exit Sub

ErrorHandler:
    errNum = Err.Number
    errDesc = Err.description
    On Error Resume Next
    If Not wasManual Then Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    modFinance.ShowScreen
    Debug.Print "RefreshDebtPlan error: " & errNum & " - " & errDesc
    MsgBox "The debt plan couldn't be refreshed because of an unexpected error (" & _
           modFinance.ErrorDetail(errNum, errDesc) & "). Please try again.", vbCritical, "Debt Plan"
End Sub

Public Sub SetAccountInPlan(accountID As String, ByVal includeIt As Boolean, _
                            Optional ByVal refreshPlan As Boolean = True)
    ' An account's Include in Plan check box was clicked: the account is in
    ' the debt plan when it is checked, and the plan is worked out again
    ' (by the caller, once, when several boxes changed together).

    Dim ws As Worksheet
    Dim tbl As ListObject
    Dim i As Long

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(ACCOUNTS_WS)
    Set tbl = ws.ListObjects(ACCOUNTS_TABLE)
    On Error GoTo 0

    If tbl Is Nothing Then Exit Sub

    For i = 1 To tbl.ListRows.count
        If CStr(Nz(tbl.ListRows(i).Range.Cells(1, tbl.ListColumns("AccountID").Index).Value, "")) = accountID Then
            tbl.ListRows(i).Range.Cells(1, tbl.ListColumns("IncludeInDebtPlan").Index).Value = includeIt
            Exit For
        End If
    Next i

    If refreshPlan Then RefreshDebtPlan
End Sub

Public Function IncludeBoxRange() As Range
    ' The grid's Include in Plan column: one of Excel's own check boxes on
    ' each row.
    Dim ws As Worksheet
    Dim gridStartRow As Long, gridStartCol As Long
    Set ws = ThisWorkbook.Worksheets(DEBT_PLAN_WS)
    gridStartRow = GetGridStartRow()
    gridStartCol = GetGridStartCol()
    Set IncludeBoxRange = ws.Range(ws.Cells(gridStartRow, gridStartCol + COL_INCLUDE), _
                                   ws.Cells(gridStartRow + DEFAULT_GRID_ROWS - 1, gridStartCol + COL_INCLUDE))
End Function

Public Function IncludeBoxAccountID(ByVal gridRow As Long) As String
    ' The account on a grid row (the hidden AccountID column), or "".
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(DEBT_PLAN_WS)
    IncludeBoxAccountID = CStr(Nz(ws.Cells(gridRow, GetGridStartCol() + COL_ACCOUNT_ID).Value, ""))
End Function

Public Sub IncludeAllAccounts()
    ' Includes all loan and credit card accounts in the debt plan

    Dim ws As Worksheet
    Dim tbl As ListObject
    Dim i As Long
    Dim accountType As String
    Dim errNum As Long, errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean

    On Error GoTo AllFail
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(ACCOUNTS_WS)
    Set tbl = ws.ListObjects(ACCOUNTS_TABLE)
    On Error GoTo AllFail

    If tbl Is Nothing Then Exit Sub

    Application.EnableEvents = False

    For i = 1 To tbl.ListRows.count
        accountType = Nz(tbl.ListRows(i).Range.Cells(1, tbl.ListColumns("AccountType").Index).Value, "")
        If accountType = "Loan" Or accountType = "Credit Card" Then
            If Not modFinance.IsYesOrTrue(tbl.ListRows(i).Range.Cells(1, tbl.ListColumns("IsClosed").Index).Value) Then
                tbl.ListRows(i).Range.Cells(1, tbl.ListColumns("IncludeInDebtPlan").Index).Value = True
            End If
        End If
    Next i

    Application.EnableEvents = True

    RefreshDebtPlan
    Exit Sub

AllFail:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "IncludeAllAccounts", errNum, errDesc, entryDepth, entryEvents
    MsgBox "Include All didn't complete because of an unexpected error (" & _
           modFinance.ErrorDetail(errNum, errDesc) & "). Please try again.", _
           vbCritical, "Include All"
End Sub

Public Sub ExcludeAllAccounts()
    ' Excludes all accounts from the debt plan

    Dim ws As Worksheet
    Dim tbl As ListObject
    Dim i As Long
    Dim accountType As String
    Dim errNum As Long, errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean

    On Error GoTo AllFail
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(ACCOUNTS_WS)
    Set tbl = ws.ListObjects(ACCOUNTS_TABLE)
    On Error GoTo AllFail

    If tbl Is Nothing Then Exit Sub

    Application.EnableEvents = False

    For i = 1 To tbl.ListRows.count
        accountType = Nz(tbl.ListRows(i).Range.Cells(1, tbl.ListColumns("AccountType").Index).Value, "")
        If accountType = "Loan" Or accountType = "Credit Card" Then
            tbl.ListRows(i).Range.Cells(1, tbl.ListColumns("IncludeInDebtPlan").Index).Value = False
        End If
    Next i

    Application.EnableEvents = True

    RefreshDebtPlan
    Exit Sub

AllFail:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "ExcludeAllAccounts", errNum, errDesc, entryDepth, entryEvents
    MsgBox "Exclude All didn't complete because of an unexpected error (" & _
           modFinance.ErrorDetail(errNum, errDesc) & "). Please try again.", _
           vbCritical, "Exclude All"
End Sub

Public Function IsAccountInDebtPlan(accountID As String) As Boolean
    ' Returns True if account is included in debt plan

    Dim ws As Worksheet
    Dim tbl As ListObject
    Dim i As Long

    IsAccountInDebtPlan = False

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(ACCOUNTS_WS)
    Set tbl = ws.ListObjects(ACCOUNTS_TABLE)
    On Error GoTo 0

    If tbl Is Nothing Then Exit Function

    For i = 1 To tbl.ListRows.count
        If CStr(Nz(tbl.ListRows(i).Range.Cells(1, tbl.ListColumns("AccountID").Index).Value, "")) = accountID Then
            IsAccountInDebtPlan = modFinance.IsYesOrTrue(tbl.ListRows(i).Range.Cells(1, tbl.ListColumns("IncludeInDebtPlan").Index).Value)
            Exit Function
        End If
    Next i
End Function

Public Function GetDebtPlanPayment(accountID As String) As Double
    ' Returns the debt plan payment amount for an account
    ' Used by EffectiveAmount formula and posting forms

    Dim ws As Worksheet
    Dim tbl As ListObject
    Dim i As Long

    GetDebtPlanPayment = 0

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(DEBT_DATA_WS)
    Set tbl = ws.ListObjects(PROJECTIONS_TABLE)
    On Error GoTo 0

    If tbl Is Nothing Then Exit Function
    If tbl.DataBodyRange Is Nothing Then Exit Function

    ' One read of the table, then the first projection row for this
    ' account (month 1 = the current month). Readers call this per loan
    ' row and per forecast pass, so the body is not walked cell by cell.
    Dim arr As Variant
    Dim colAcct As Long, colMonth As Long, colPay As Long
    arr = tbl.DataBodyRange.Value
    colAcct = tbl.ListColumns("AccountID").Index
    colMonth = tbl.ListColumns("MonthNumber").Index
    colPay = tbl.ListColumns("Payment").Index
    If Not IsArray(arr) Then Exit Function
    For i = 1 To UBound(arr, 1)
        If CStr(Nz(arr(i, colAcct), "")) = accountID Then
            If CDbl(Nz(arr(i, colMonth), 0)) = 1 Then
                If IsNumeric(arr(i, colPay)) Then GetDebtPlanPayment = CDbl(Nz(arr(i, colPay), 0))
                Exit Function
            End If
        End If
    Next i
End Function

Public Function PlanExtraForLoan(ByVal loanAcctID As String) As Double
    ' The plan's extra principal for a loan, or a HELOC in its repayment
    ' period, this month: the plan payment above the loan's regular
    ' payment plus escrow. Zero when the account is not in the plan, is a
    ' draw-period HELOC, or the plan adds nothing. The one rule every
    ' reader of a loan's plan extra uses: the posting run (as an extra
    ' principal line), the Schedule & Pay Bills grid and form, and the
    ' cash-flow forecast.
    Dim planPmt As Double
    Dim basePmt As Double
    Dim extra As Double
    Dim tbl As ListObject
    Dim i As Long

    PlanExtraForLoan = 0
    If loanAcctID = "" Then Exit Function
    If Not IsAccountInDebtPlan(loanAcctID) Then Exit Function

    planPmt = GetDebtPlanPayment(loanAcctID)
    If planPmt <= 0 Then Exit Function

    Set tbl = modFinance.GetTable(modFinance.TBL_LOAN)
    If tbl Is Nothing Then
        Debug.Print "PlanExtraForLoan: loan table not found; no plan extra for " & loanAcctID
        Exit Function
    End If

    For i = 1 To tbl.ListRows.count
        With tbl.ListRows(i).Range
            If CStr(Nz(.Cells(1, tbl.ListColumns("AccountID").Index).Value, "")) = loanAcctID Then
                If CStr(Nz(.Cells(1, tbl.ListColumns("HELOCPhase").Index).Value, "")) = "Draw" Then Exit Function
                ' The plan's payment is for the month; a loan paid more than
                ' once a month carries the month's extra split across its
                ' payments.
                Dim perMonth As Double
                perMonth = PaymentsPerMonth(CStr(Nz(.Cells(1, tbl.ListColumns("Frequency").Index).Value, "Monthly")))
                basePmt = modFinance.AsMoney(NumberOrZero(.Cells(1, tbl.ListColumns("MonthlyPayment").Index).Value) _
                    + NumberOrZero(.Cells(1, tbl.ListColumns("TotalEscrowMonthly").Index).Value))
                extra = modFinance.AsMoney((planPmt - basePmt * perMonth) / perMonth)
                If extra > 0 Then PlanExtraForLoan = extra
                Exit Function
            End If
        End With
    Next i
    Debug.Print "PlanExtraForLoan: no loan row for " & loanAcctID & "; no plan extra"
End Function

' ============================================================
' PRIVATE: MESSAGE DISPLAY
' ============================================================

Private Sub ShowDebtPlanMessage(message As String, Optional isErrorMsg As Boolean = False)
    ' Displays message in DebtReductionMsgArea named range and records
    ' its severity in the paired DebtReductionMsgAreaSev cell (settled
    ' message design: modFinance.SEV_ERROR for warnings, SEV_INFO
    ' otherwise; native CF keyed on the number owns coloring). The row
    ' grows to show the whole message (FitDebtPlanMessageRow). If the
    ' named range doesn't exist, uses MsgBox.

    Dim rng As Range

    On Error Resume Next
    Set rng = ThisWorkbook.names("DebtReductionMsgArea").RefersToRange
    On Error GoTo 0

    On Error Resume Next
    Err.Clear
    ThisWorkbook.names("DebtReductionMsgAreaSev").RefersToRange.Value = _
        IIf(isErrorMsg, modFinance.SEV_ERROR, modFinance.SEV_INFO)
    If Err.Number <> 0 Then
        Debug.Print "modDebtPlan.ShowDebtPlanMessage: severity cell 'DebtReductionMsgAreaSev' not defined; severity not recorded."
        Err.Clear
    End If
    On Error GoTo 0

    If rng Is Nothing Then
        ' Fallback to MsgBox
        If isErrorMsg Then
            MsgBox message, vbExclamation, "Debt Plan"
        Else
            MsgBox message, vbInformation, "Debt Plan"
        End If
    Else
        ' The whole message goes to the message area, and its row grows
        ' to show it
        rng.Value = message
        FitDebtPlanMessageRow
    End If
End Sub

Private Sub ClearDebtPlanMessage()
    ' Clears the DebtReductionMsgArea and resets its severity to neutral
    ' (a cleared severity is 0, never empty), so a refresh with nothing
    ' to say leaves no stale warning color behind.

    Dim rng As Range

    On Error Resume Next
    Set rng = ThisWorkbook.names("DebtReductionMsgArea").RefersToRange
    On Error GoTo 0

    If Not rng Is Nothing Then
        rng.Value = ""
    End If

    On Error Resume Next
    Err.Clear
    ThisWorkbook.names("DebtReductionMsgAreaSev").RefersToRange.Value = modFinance.SEV_INFO
    If Err.Number <> 0 Then
        Debug.Print "modDebtPlan.ClearDebtPlanMessage: severity cell 'DebtReductionMsgAreaSev' not defined; severity not reset."
        Err.Clear
    End If
    On Error GoTo 0

    ' An empty message area goes back to its design height
    If Not rng Is Nothing Then FitDebtPlanMessageRow
End Sub

Public Function FitDebtPlanMessageRow() As Double
    ' Fits the Debt Reduction message row to the message it shows: the
    ' larger of its design height and the height the text needs, never
    ' past Excel's tallest row. The text is measured in the named cell
    ' MSG_MEASURE_NAME on a hidden data sheet (wrapped, in the message's
    ' font), whose column is set to the width of the message's visible
    ' columns, a little narrower, so the measured height errs tall; the
    ' measuring cell is emptied again. After a change of height the
    ' frozen rows are fitted again when Debt Reduction is the active
    ' sheet. Returns the height the row was given, or 0 when the row
    ' could not be fitted (the reason is printed in the Immediate window).
    Dim msgCell As Range
    Dim measure As Range
    Dim c As Range
    Dim msgText As String
    Dim widthPts As Double
    Dim w10 As Double, w100 As Double
    Dim perUnit As Double, baseWidth As Double
    Dim wantUnits As Double
    Dim needHeight As Double, newHeight As Double
    Dim errNum As Long, errDesc As String

    FitDebtPlanMessageRow = 0
    On Error GoTo FitFail

    Set msgCell = modFinance.NamedRangeOrNothing("DebtReductionMsgArea")
    If msgCell Is Nothing Then
        Debug.Print "FitDebtPlanMessageRow: DebtReductionMsgArea is not defined; no row fitted."
        Exit Function
    End If
    Set msgCell = msgCell.MergeArea

    newHeight = MSG_ROW_MIN_HEIGHT
    msgText = CStr(modFinance.Nz(msgCell.Cells(1, 1).Value, ""))
    If Len(msgText) > 0 Then
        Set measure = modFinance.NamedRangeOrNothing(MSG_MEASURE_NAME)
        If measure Is Nothing Then
            Debug.Print "FitDebtPlanMessageRow: " & MSG_MEASURE_NAME & " is not defined; the message row keeps its design height."
        Else
            Set measure = measure.Cells(1, 1)
            ' The width of the message's visible columns, in points
            widthPts = 0
            For Each c In msgCell.Rows(1).Cells
                If Not c.EntireColumn.Hidden Then widthPts = widthPts + c.Width
            Next c
            ' The measuring column's points per width unit, read from two
            ' widths, then the width that matches the message's share
            measure.EntireColumn.ColumnWidth = 10
            w10 = measure.Width
            measure.EntireColumn.ColumnWidth = 100
            w100 = measure.Width
            perUnit = (w100 - w10) / 90
            baseWidth = w10 - 10 * perUnit
            If perUnit > 0 Then
                wantUnits = (widthPts * MSG_MEASURE_SHARE - baseWidth) / perUnit
                If wantUnits > 255 Then wantUnits = 255
                If wantUnits < 1 Then wantUnits = 1
                measure.EntireColumn.ColumnWidth = wantUnits
                measure.Value = msgText
                measure.EntireRow.AutoFit
                needHeight = measure.RowHeight
                measure.ClearContents
                measure.EntireRow.AutoFit
                If needHeight > newHeight Then newHeight = needHeight
            Else
                Debug.Print "FitDebtPlanMessageRow: the measuring column's width could not be read; the message row keeps its design height."
            End If
        End If
    End If
    If newHeight > MSG_ROW_MAX_HEIGHT Then newHeight = MSG_ROW_MAX_HEIGHT

    If Abs(msgCell.EntireRow.RowHeight - newHeight) > 0.1 Then
        msgCell.EntireRow.RowHeight = newHeight
        ' The frozen form is taller or shorter now (acts on the active
        ' sheet only)
        modView.FitFreezeToWindow msgCell.Worksheet
    End If
    FitDebtPlanMessageRow = newHeight
    Exit Function

FitFail:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "FitDebtPlanMessageRow error: " & errNum & " - " & errDesc & "; the message row was not fitted."
    FitDebtPlanMessageRow = 0
End Function

Private Function ComposeDebtPlanMessage(ByRef debtAccounts As Collection, _
                                        ByVal budgetSource As String, _
                                        ByVal incomeNote As String, _
                                        ByVal monthlyBudget As Double, _
                                        ByVal haveCurve As Boolean, _
                                        ByVal lowDate As Date, _
                                        ByVal lowAmount As Double, _
                                        ByRef showAsError As Boolean) As String
    ' The message area carries only what needs the user's attention:
    ' an overdraft the plan cannot prevent (every account already at
    ' its minimum), the forecast account to select, where the monthly
    ' budget came from when no budget exists for the month (when both a
    ' budget and schedules exist, the lower one is used silently), and an
    ' account the budget never pays off, and a budget below the minimum
    ' payments (the Total Minimum Payments the summary shows). A month's
    ' budget with expenses and no income says that the scheduled income
    ' stood in for it (incomeNote "scheduled-income"), or that there was
    ' none to stand in (incomeNote "no-income": the budget is 0.00 and the
    ' minimums sentence is left out). A plan with nothing included says so
    ' and nothing else, and so does a plan whose included accounts all owe
    ' nothing. The warning comes first; the severity is a warning
    ' (showAsError) only when one is present.
    Dim parts As String
    Dim i As Long
    Dim acctData As Object
    Dim anyInPlan As Boolean
    Dim anyIncluded As Boolean
    Dim monthLabel As String

    showAsError = False
    parts = ""

    anyInPlan = False
    anyIncluded = False
    For i = 1 To debtAccounts.count
        Set acctData = debtAccounts(i)
        If acctData("IncludeInPlan") Then
            anyIncluded = True
            If acctData("Balance") > 0 Then anyInPlan = True
        End If
    Next i
    If Not anyInPlan Then
        If anyIncluded Then
            ComposeDebtPlanMessage = "Every account in the debt plan is paid off."
        Else
            ComposeDebtPlanMessage = "There are no liability accounts in the debt plan yet."
        End If
        Exit Function
    End If

    If haveCurve And lowAmount < 0 Then
        parts = "Warning:  with every account at its minimum payment, the forecast for " & _
            modFinance.GetAccountName(modCashFlow.GetTargetAccountID()) & " goes below zero by " & _
            Format(Abs(lowAmount), "#,##0.00") & " on " & modFinance.FormatDateShort(lowDate) & _
            " - look at the bills due before then, or the budget."
        showAsError = True
    End If

    If Not haveCurve Then
        AppendMessagePart parts, "Select an Account to Forecast on the Dashboard so the plan can check its payments against your balance."
    End If

    ' The budget does not reach the minimums: only the minimums are paid
    Dim totalMin As Double
    totalMin = 0
    For i = 1 To debtAccounts.count
        Set acctData = debtAccounts(i)
        If acctData("IncludeInPlan") And acctData("Balance") > 0 Then
            totalMin = totalMin + CDbl(acctData("MinPayment"))
        End If
    Next i
    If budgetSource <> "none" And incomeNote <> "no-income" Then
        If modFinance.AsMoney(monthlyBudget - totalMin) < 0 Then
            AppendMessagePart parts, "Monthly Budget for Debt (" & Format(monthlyBudget, "#,##0.00") & _
                ") is less than the minimum payments (" & Format(totalMin, "#,##0.00") & _
                "), so only the minimums are scheduled."
        End If
    End If

    monthLabel = Format(DateSerial(Year(Date), Month(Date), 1), "mmmm yyyy")
    If incomeNote = "scheduled-income" Then
        AppendMessagePart parts, "Monthly Budget for Debt uses your scheduled income, as you have no " & _
            "budgeted income amounts saved in 'Budgeting' for " & monthLabel & "."
    ElseIf incomeNote = "no-income" Then
        AppendMessagePart parts, "No budgeted income amounts are saved in 'Budgeting' for " & monthLabel & _
            " and no scheduled income was found, so Monthly Budget for Debt is 0.00 and the plan " & _
            "pays minimums only."
    End If
    If budgetSource = "schedules-only" Then
        AppendMessagePart parts, "Monthly Budget for Debt comes from your scheduled income and bills; no budget has been entered for " & monthLabel & "."
    ElseIf budgetSource = "none" Then
        AppendMessagePart parts, "Monthly Budget for Debt is 0.00:  no budget has been entered for " & monthLabel & _
            " and no scheduled income or bills were found, so the plan pays minimums only."
    End If

    ' Accounts the budget never pays off: one sentence, three names at most
    Dim stalledCount As Long
    Dim stalledNames As String
    stalledCount = 0
    stalledNames = ""
    For i = 1 To debtAccounts.count
        Set acctData = debtAccounts(i)
        If acctData("IncludeInPlan") And acctData("Balance") > 0 Then
            If CLng(Nz(acctData("NewPayoffMonths"), 0)) = 0 Then
                stalledCount = stalledCount + 1
                If stalledCount <= 3 Then
                    If stalledNames = "" Then
                        stalledNames = CStr(acctData("AccountName"))
                    Else
                        stalledNames = stalledNames & ", " & CStr(acctData("AccountName"))
                    End If
                End If
            End If
        End If
    Next i
    If stalledCount = 1 Then
        AppendMessagePart parts, "At the current Monthly Budget for Debt, " & stalledNames & " is not paid off within 50 years."
    ElseIf stalledCount > 1 Then
        If stalledCount > 3 Then stalledNames = stalledNames & " and " & (stalledCount - 3) & " more"
        AppendMessagePart parts, "At the current Monthly Budget for Debt, " & stalledNames & " are not paid off within 50 years."
    End If

    ComposeDebtPlanMessage = parts
End Function

Private Sub AppendMessagePart(ByRef parts As String, ByVal sentence As String)
    ' Joins message sentences with two spaces.
    If Len(parts) = 0 Then
        parts = sentence
    Else
        parts = parts & "  " & sentence
    End If
End Sub

' ============================================================
' PRIVATE: CONFIGURATION HELPERS
' ============================================================

Private Function GetConfigStrategy() As String
    ' Returns the selected debt reduction strategy

    Dim rng As Range

    GetConfigStrategy = "Avalanche"  ' Default

    On Error Resume Next
    Set rng = ThisWorkbook.names("Config_Strategy").RefersToRange
    On Error GoTo 0

    If Not rng Is Nothing Then
        If Nz(rng.Value, "") <> "" Then
            GetConfigStrategy = CStr(rng.Value)
        End If
    End If
End Function

' ============================================================
' PRIVATE: DATA COLLECTION
' ============================================================

Private Function CollectDebtAccounts() As Collection
    ' Collects all debt accounts (loans and credit cards) with their details
    ' Returns a collection of Dictionary objects

    Dim result As Collection
    Dim wsAccounts As Worksheet
    Dim tblAccounts As ListObject
    Dim wsLoans As Worksheet
    Dim tblLoans As ListObject
    Dim wsCC As Worksheet
    Dim tblCC As ListObject
    Dim i As Long
    Dim accountID As String
    Dim accountName As String
    Dim accountType As String
    Dim includeInPlan As Boolean
    Dim isClosed As Boolean
    Dim acctData As Object

    Set result = New Collection

    ' Get tables
    On Error Resume Next
    Set wsAccounts = ThisWorkbook.Worksheets(ACCOUNTS_WS)
    Set tblAccounts = wsAccounts.ListObjects(ACCOUNTS_TABLE)
    Set wsLoans = ThisWorkbook.Worksheets(LOANS_WS)
    Set tblLoans = wsLoans.ListObjects(LOANS_TABLE)
    Set wsCC = ThisWorkbook.Worksheets(CREDIT_CARDS_WS)
    Set tblCC = wsCC.ListObjects(CC_TABLE)
    On Error GoTo 0

    If tblAccounts Is Nothing Then
        Set CollectDebtAccounts = result
        Exit Function
    End If

    ' Iterate through accounts
    For i = 1 To tblAccounts.ListRows.count
        With tblAccounts.ListRows(i).Range
            accountID = CStr(Nz(.Cells(1, tblAccounts.ListColumns("AccountID").Index).Value, ""))
            accountName = CStr(Nz(.Cells(1, tblAccounts.ListColumns("AccountName").Index).Value, ""))
            accountType = CStr(Nz(.Cells(1, tblAccounts.ListColumns("AccountType").Index).Value, ""))
            includeInPlan = modFinance.IsYesOrTrue(.Cells(1, tblAccounts.ListColumns("IncludeInDebtPlan").Index).Value)
            isClosed = modFinance.IsYesOrTrue(.Cells(1, tblAccounts.ListColumns("IsClosed").Index).Value)
        End With

        ' Skip if not a debt account or is closed
        If (accountType <> "Loan" And accountType <> "Credit Card") Or isClosed Then
            GoTo NextAccount
        End If

        ' Create account dictionary
        Set acctData = CreateObject("Scripting.Dictionary")
        acctData("AccountID") = accountID
        acctData("AccountName") = accountName
        acctData("AccountType") = accountType
        acctData("IncludeInPlan") = includeInPlan
        acctData("Balance") = 0
        acctData("InterestRate") = 0      ' the rate in force today (a card's EffectiveRate)
        acctData("RegularRate") = 0       ' the rate after any intro period
        acctData("HasIntro") = False
        acctData("IntroRate") = 0
        acctData("IntroEnd") = Empty      ' a date, or Empty for an intro rate with no expiration
        acctData("MinFixed") = 0          ' a card's fixed minimum
        acctData("MinPercent") = 0        ' a card's minimum as a share of the balance
        acctData("MinPayment") = 0
        acctData("PlanPayment") = 0
        acctData("HELOCPhase") = ""
        acctData("DrawEndDate") = ""
        acctData("RepaymentTermMonths") = 0
        acctData("LoanType") = ""
        acctData("OriginalPayoffDate") = Empty   ' a date once the minimums run reaches a payoff
        acctData("NewPayoffDate") = Empty        ' a date once the plan run reaches a payoff
        acctData("InterestSaved") = Empty  ' blank until both runs reach a payoff
        acctData("OriginalTotalInterest") = 0
        acctData("NewTotalInterest") = 0
        acctData("ScheduleID") = ""
        acctData("PayerAccountID") = ""   ' the account the scheduled payment is paid from
        acctData("NewPayoffMonths") = 0
        acctData("OrigPayoffMonths") = 0
        acctData("MonthlyEscrow") = 0   ' loans overwrite in PopulateLoanDetails
        acctData("PaymentsPerMonth") = 1   ' loans overwrite in PopulateLoanDetails
        acctData("ScheduledMonthsLeft") = 0

        ' Get balance from tbl_Accounts
        acctData("Balance") = GetAccountBalance(accountID)

        ' Get additional details based on account type
        If accountType = "Loan" Then
            PopulateLoanDetails acctData, tblLoans
        ElseIf accountType = "Credit Card" Then
            PopulateCreditCardDetails acctData, tblCC
        End If

        ' A draw-phase HELOC's actionable minimum is
        ' its current interest-only amount (tbl_AcctLoan stores no
        ' MonthlyPayment during the draw period). This feeds the
        ' budget math, the payment allocation, and the grid display.
        If acctData("HELOCPhase") = "Draw" And acctData("Balance") > 0 Then
            acctData("MinPayment") = modFinance.AsMoney(acctData("Balance") * acctData("InterestRate") / 12)
        End If

        ' Get linked scheduled transaction and the account it is paid from
        Dim payerID As String
        payerID = ""
        acctData("ScheduleID") = FindDebtScheduledTransaction(accountID, payerID)
        acctData("PayerAccountID") = payerID

        result.Add acctData

NextAccount:
    Next i

    Set CollectDebtAccounts = result
End Function

Private Sub PopulateLoanDetails(ByRef acctData As Object, tblLoans As ListObject)
    ' Populates loan-specific details into the account dictionary

    Dim i As Long
    Dim accountID As String

    If tblLoans Is Nothing Then Exit Sub

    accountID = acctData("AccountID")

    For i = 1 To tblLoans.ListRows.count
        If CStr(Nz(tblLoans.ListRows(i).Range.Cells(1, tblLoans.ListColumns("AccountID").Index).Value, "")) = accountID Then
            With tblLoans.ListRows(i).Range
                acctData("InterestRate") = Nz(.Cells(1, tblLoans.ListColumns("InterestRate").Index).Value, 0)
                acctData("RegularRate") = acctData("InterestRate")
                ' Full contractual payment = principal + interest
                ' + escrow (TotalEscrowMonthly is a live calculated column).
                ' MonthlyPayment alone omitted escrow. The draw-phase HELOC
                ' branch in CollectDebtAccounts overrides with interest-only.
                ' Both columns hold one payment's figure; the plan works by
                ' the month, so a loan paid every other week or weekly is
                ' counted at its payments per year / 12.
                Dim perMonth As Double
                perMonth = PaymentsPerMonth(CStr(Nz(.Cells(1, tblLoans.ListColumns("Frequency").Index).Value, "Monthly")))
                acctData("MinPayment") = modFinance.AsMoney((NumberOrZero(.Cells(1, tblLoans.ListColumns("MonthlyPayment").Index).Value) _
                    + NumberOrZero(.Cells(1, tblLoans.ListColumns("TotalEscrowMonthly").Index).Value)) * perMonth)   ' Money boundary
                ' Projections must amortize with the cash payment NET
                ' of escrow - store the escrow component separately.
                acctData("MonthlyEscrow") = modFinance.AsMoney(NumberOrZero(.Cells(1, tblLoans.ListColumns("TotalEscrowMonthly").Index).Value) * perMonth)   ' Money boundary
                acctData("PaymentsPerMonth") = perMonth
                ' A loan runs for as long as its schedule says, and no
                ' longer. The simulation amortizes month by month at the
                ' regular payment, which never retires an interest-only or
                ' balloon loan; capping at the remaining scheduled payments
                ' ends every loan on the date the lender set, and the last
                ' month pays whatever balance is left.
                Dim payLeft As Long
                payLeft = modAmortization.GetLoanTotalPayments(accountID) - _
                          modAmortization.CountPaidAmortizationRows(accountID)
                acctData("ScheduledMonthsLeft") = 0
                If payLeft > 0 Then
                    ' Payments left, in months: payments x 12 / payments per year.
                    acctData("ScheduledMonthsLeft") = CLng(Round(payLeft * 12 / _
                        modFinance.PeriodsPerYear(CStr(Nz(.Cells(1, tblLoans.ListColumns("Frequency").Index).Value, "Monthly"))), 0))
                    If CLng(acctData("ScheduledMonthsLeft")) < 1 Then acctData("ScheduledMonthsLeft") = 1
                End If
                acctData("HELOCPhase") = CStr(Nz(.Cells(1, tblLoans.ListColumns("HELOCPhase").Index).Value, ""))
                acctData("DrawEndDate") = .Cells(1, tblLoans.ListColumns("DrawPeriodEndDate").Index).Value
                acctData("RepaymentTermMonths") = Nz(.Cells(1, tblLoans.ListColumns("RepaymentTermMonths").Index).Value, 0)
                acctData("LoanType") = CStr(Nz(.Cells(1, tblLoans.ListColumns("LoanType").Index).Value, ""))
            End With
            Exit For
        End If
    Next i
End Sub

' ------------------------------------------------------------
' PaymentsPerMonth - how many of a loan's payments fall in a month on
' average: payments per year / 12 (1 for a monthly loan, about 2.17 every
' other week, about 4.33 weekly). A blank frequency is monthly.
' ------------------------------------------------------------
Public Function PaymentsPerMonth(ByVal frequency As String) As Double
    Dim ppy As Double
    If Len(Trim(frequency)) = 0 Then frequency = "Monthly"
    ppy = modFinance.PeriodsPerYear(frequency)
    If ppy <= 0 Then
        Debug.Print "PaymentsPerMonth: no payments per year for '" & frequency & "'; taken as monthly."
        ppy = 12
    End If
    PaymentsPerMonth = ppy / 12
End Function

Private Sub PopulateCreditCardDetails(ByRef acctData As Object, tblCC As ListObject)
    ' Populates credit card-specific details into the account dictionary

    Dim i As Long
    Dim accountID As String
    Dim introVal As Variant
    Dim introEndVal As Variant

    If tblCC Is Nothing Then Exit Sub

    accountID = acctData("AccountID")

    For i = 1 To tblCC.ListRows.count
        If CStr(Nz(tblCC.ListRows(i).Range.Cells(1, tblCC.ListColumns("AccountID").Index).Value, "")) = accountID Then
            With tblCC.ListRows(i).Range
                ' Use EffectiveRate (considers intro rate if active). The
                ' column is checked by asking the table - trapping an error
                ' here would fall back to the ordinary rate whenever Err
                ' still carried a number from earlier, and the plan would
                ' then project a card on an intro rate at the wrong rate.
                acctData("RegularRate") = Nz(.Cells(1, tblCC.ListColumns("InterestRate").Index).Value, 0)
                If modFinance.TableHasColumn(tblCC, "EffectiveRate") Then
                    acctData("InterestRate") = Nz(.Cells(1, tblCC.ListColumns("EffectiveRate").Index).Value, 0)
                Else
                    acctData("InterestRate") = acctData("RegularRate")
                End If
                ' An intro rate and when it ends, for the month-by-month
                ' simulation (the rate switches when the intro period
                ' expires). With no end date the simulation keeps the
                ' intro rate for the whole projection (RateForMonth), while
                ' the rate in force today read above - the sheet's
                ' EffectiveRate, the rate the grid shows - takes a blank
                ' end date as ended and gives the regular rate. Account
                ' Manager does not save an intro rate without an end date.
                If modFinance.TableHasColumn(tblCC, "IntroRate") Then
                    introVal = Nz(.Cells(1, tblCC.ListColumns("IntroRate").Index).Value, "")
                    If IsNumeric(introVal) Then
                        acctData("HasIntro") = True
                        acctData("IntroRate") = CDbl(introVal)
                        acctData("IntroEnd") = Empty
                        If modFinance.TableHasColumn(tblCC, "IntroExpirationDate") Then
                            introEndVal = Nz(.Cells(1, tblCC.ListColumns("IntroExpirationDate").Index).Value, "")
                            If IsDate(introEndVal) Then acctData("IntroEnd") = CDate(introEndVal)
                        End If
                    End If
                End If
                acctData("MinFixed") = Nz(.Cells(1, tblCC.ListColumns("EffectiveMinFixed").Index).Value, 0)
                acctData("MinPercent") = Nz(.Cells(1, tblCC.ListColumns("EffectiveMinPercent").Index).Value, 0)

                ' Minimum payment is the greater of fixed or percent
                ' of balance, never above the balance; a credit balance
                ' (<= 0) has nothing to pay (CardMinimum).
                acctData("MinPayment") = CardMinimum(CDbl(acctData("MinFixed")), CDbl(acctData("MinPercent")), CDbl(acctData("Balance")))
            End With
            Exit For
        End If
    Next i
End Sub

Private Function CardMinimum(ByVal minFixed As Double, ByVal minPercent As Double, ByVal balance As Double) As Double
    ' A card's minimum payment from a balance: the greater of the fixed
    ' minimum and the percentage of the balance, never more than the
    ' balance, and 0 for a credit balance. The grid's Min Payment uses
    ' today's balance; the simulation recomputes it from each month's
    ' projected balance, as the card issuer will.
    Dim calculatedMin As Double

    If balance <= 0 Then
        CardMinimum = 0
        Exit Function
    End If
    If minPercent > 0 Then
        calculatedMin = Application.WorksheetFunction.Max(minFixed, balance * minPercent)
    Else
        calculatedMin = minFixed
    End If
    If balance < calculatedMin Then
        CardMinimum = modFinance.AsMoney(balance)   ' Money boundary
    Else
        CardMinimum = modFinance.AsMoney(calculatedMin)   ' Money boundary
    End If
End Function

Private Function NumberOrZero(ByVal v As Variant) As Double
    ' A cell's number, or 0 when the cell is blank, text or an error
    ' value (a formula column can carry one).
    NumberOrZero = 0
    If isError(v) Then Exit Function
    If IsNumeric(v) Then NumberOrZero = CDbl(v)
End Function

Private Function RateForMonth(ByRef acctData As Object, ByVal monthNum As Long) As Double
    ' The annual rate the simulation uses in a projection month (1 = this
    ' month): a card's intro rate while the same day of that month is on
    ' or before the intro expiration date - month 1 is today, which is
    ' what the sheet's EffectiveRate tests - and the regular rate after
    ' that. Accounts without an intro rate use the rate in force today.
    If Not acctData("HasIntro") Then
        RateForMonth = CDbl(acctData("InterestRate"))
        Exit Function
    End If
    If IsEmpty(acctData("IntroEnd")) Then
        RateForMonth = CDbl(acctData("IntroRate"))
        Exit Function
    End If
    If DateAdd("m", monthNum - 1, Date) <= CDate(acctData("IntroEnd")) Then
        RateForMonth = CDbl(acctData("IntroRate"))
    Else
        RateForMonth = CDbl(acctData("RegularRate"))
    End If
End Function

Private Function FindDebtScheduledTransaction(debtAccountID As String, _
                                              Optional ByRef payerAccountID As String = "") As String
    ' Finds the ScheduleID for a debt account's payment, and gives the
    ' account the series is paid from (its AccountID) in payerAccountID.

    Dim ws As Worksheet
    Dim tbl As ListObject
    Dim i As Long

    FindDebtScheduledTransaction = ""
    payerAccountID = ""

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(SCHEDULED_WS)
    Set tbl = ws.ListObjects(SCHEDULED_TABLE)
    On Error GoTo 0

    If tbl Is Nothing Then Exit Function

    For i = 1 To tbl.ListRows.count
        If CStr(Nz(tbl.ListRows(i).Range.Cells(1, tbl.ListColumns("LinkedDebtAccountID").Index).Value, "")) = debtAccountID Then
            If modFinance.IsYesOrTrue(tbl.ListRows(i).Range.Cells(1, tbl.ListColumns("IsActive").Index).Value) Then
                FindDebtScheduledTransaction = CStr(tbl.ListRows(i).Range.Cells(1, tbl.ListColumns("ScheduleID").Index).Value)
                payerAccountID = modFinance.CellKey(tbl.ListRows(i).Range.Cells(1, tbl.ListColumns("AccountID").Index).Value)
                Exit Function
            End If
        End If
    Next i
End Function

' ============================================================
' PRIVATE: DEBT STRATEGY PLAN BUDGET CALCULATION
' ============================================================

Private Function CalculateMonthlyDebtBudget(debtAccounts As Collection, ByRef budgetSource As String, _
                                            ByRef incomeNote As String) As Double
    ' Monthly Budget for Debt: the money the plan has each month for the
    ' accounts in it. Two sources are computed and the LOWER one wins:
    '   - budget-based: the month's budgeted income minus budgeted
    '     expenses, plus whatever of those expenses the plan's own
    '     minimums already carry (a loan's budgeted interest and escrow,
    '     the cards' budgeted interest), so nothing is counted twice;
    '   - schedule-based: the scheduled income minus the scheduled bills
    '     (monthly equivalents), debt payments and transfers left out.
    ' Each side is reduced by the minimums of debts NOT in the plan. A
    ' side that does not exist (no budget rows for the month; no income
    ' or bill schedules) is skipped. budgetSource receives "budget",
    ' "schedules" (both exist, schedules lower), "schedules-only" (no
    ' budget rows) or "none"; the result is never negative.
    ' A month's budget that holds expense amounts and no income takes the
    ' scheduled income (the income schedules that are not debt payments
    ' or transfers, as monthly equivalents) in place of the budgeted
    ' income: incomeNote receives "scheduled-income" then, or "no-income"
    ' when there is no scheduled income either (the budget side is then
    ' 0.00); otherwise "".

    Dim budgetYear As Long
    Dim budgetMonth As Long
    Dim minPaymentsNotInPlan As Double
    Dim acctData As Object
    Dim i As Long
    Dim budgetedByCat As Object
    Dim claimedByCat As Object
    Dim catKey As Variant
    Dim addBack As Double
    Dim surplus As Double
    Dim haveBudgetSide As Boolean
    Dim budgetSide As Double
    Dim haveScheduleSide As Boolean
    Dim scheduleSide As Double
    Dim scheduleNet As Double
    Dim scheduledIncome As Double
    Dim budgetIncome As Double
    Dim budgetExpenses As Double

    budgetYear = Year(Date)
    budgetMonth = Month(Date)
    budgetSource = "none"
    incomeNote = ""
    CalculateMonthlyDebtBudget = 0

    ' Calculate minimum payments for debts NOT in the plan (used by both paths)
    minPaymentsNotInPlan = 0
    For i = 1 To debtAccounts.count
        Set acctData = debtAccounts(i)
        If Not acctData("IncludeInPlan") And acctData("Balance") > 0 Then
            minPaymentsNotInPlan = minPaymentsNotInPlan + acctData("MinPayment")
        End If
    Next i

    ' --- The schedules (read first: a budget without income uses their income) ---
    haveScheduleSide = ScheduleBasedBudget(scheduleNet, scheduledIncome)

    ' --- Budget-based side ---
    haveBudgetSide = False
    Set budgetedByCat = CreateObject("Scripting.Dictionary")
    surplus = GetBudgetSurplus(budgetYear, budgetMonth, budgetedByCat, budgetIncome, budgetExpenses)
    If surplus > NO_BUDGET_DATA Then
        ' Expenses budgeted and no income: the scheduled income stands in
        If modFinance.AsMoney(budgetIncome) = 0 And modFinance.AsMoney(budgetExpenses) > 0 Then
            If modFinance.AsMoney(scheduledIncome) > 0 Then
                surplus = scheduledIncome - budgetExpenses
                incomeNote = "scheduled-income"
                Debug.Print "CalculateMonthlyDebtBudget: the budget for " & Format(DateSerial(budgetYear, budgetMonth, 1), "mmmm yyyy") & _
                    " has no income; scheduled income " & Format(scheduledIncome, "0.00") & " used in its place"
            Else
                incomeNote = "no-income"
                Debug.Print "CalculateMonthlyDebtBudget: the budget for " & Format(DateSerial(budgetYear, budgetMonth, 1), "mmmm yyyy") & _
                    " has no income and there is no scheduled income; the budget side is 0"
            End If
        End If
        ' Add back the budgeted expense amounts the plan's minimums already
        ' carry, each capped at what the plan's accounts claim this month.
        Set claimedByCat = PlanClaimedByCategory(debtAccounts)
        addBack = 0
        For Each catKey In budgetedByCat.keys
            If CDbl(budgetedByCat(catKey)) > 0 Then
                If claimedByCat.Exists(catKey) Then
                    If CDbl(claimedByCat(catKey)) > 0 Then
                        addBack = addBack + Application.WorksheetFunction.Min(CDbl(budgetedByCat(catKey)), CDbl(claimedByCat(catKey)))
                    End If
                End If
            End If
        Next catKey
        addBack = modFinance.AsMoney(addBack)
        budgetSide = modFinance.AsMoney(surplus + addBack - minPaymentsNotInPlan)
        If budgetSide < 0 Then budgetSide = 0
        haveBudgetSide = True
    End If

    ' --- Schedule-based side ---
    If haveScheduleSide Then
        scheduleSide = modFinance.AsMoney(scheduleNet - minPaymentsNotInPlan)
        If scheduleSide < 0 Then scheduleSide = 0
    End If

    ' --- The lower of the two; a missing side is skipped ---
    If haveBudgetSide And haveScheduleSide Then
        If budgetSide <= scheduleSide Then
            CalculateMonthlyDebtBudget = budgetSide
            budgetSource = "budget"
        Else
            CalculateMonthlyDebtBudget = scheduleSide
            budgetSource = "schedules"
        End If
        Debug.Print "CalculateMonthlyDebtBudget: budget side " & Format(budgetSide, "0.00") & _
            " (add-back " & Format(addBack, "0.00") & "), schedule side " & Format(scheduleSide, "0.00") & _
            "; using " & budgetSource
    ElseIf haveBudgetSide Then
        CalculateMonthlyDebtBudget = budgetSide
        budgetSource = "budget"
        Debug.Print "CalculateMonthlyDebtBudget: no income or bill schedules; the budget side " & Format(budgetSide, "0.00") & " stands alone"
    ElseIf haveScheduleSide Then
        CalculateMonthlyDebtBudget = scheduleSide
        budgetSource = "schedules-only"
        Debug.Print "CalculateMonthlyDebtBudget: no budget rows for " & Format(DateSerial(budgetYear, budgetMonth, 1), "mmmm yyyy") & _
            "; the schedule side " & Format(scheduleSide, "0.00") & " stands alone"
    Else
        Debug.Print "CalculateMonthlyDebtBudget: no budget rows and no income or bill schedules; budget 0"
    End If
End Function

Private Function GetBudgetSurplus(budgetYear As Long, budgetMonth As Long, ByRef budgetedByCat As Object, _
                                  ByRef budgetIncome As Double, ByRef budgetExpenses As Double) As Double
    ' Returns budgeted income - budgeted expenses for the given month, and
    ' fills budgetedByCat (CategoryID -> budgeted amount) for the EXPENSE
    ' rows counted, so the caller can add back what the plan's minimums
    ' already carry; budgetIncome and budgetExpenses receive the two
    ' totals. Returns NO_BUDGET_DATA when the month has no budgeted
    ' amount at all (no rows, or rows that all hold zero).

    Dim wsBudget As Worksheet, tblBudget As ListObject
    Dim wsCat As Worksheet, tblCat As ListObject

    budgetIncome = 0
    budgetExpenses = 0
    On Error Resume Next
    Set wsBudget = ThisWorkbook.Worksheets("data_budget")
    Set tblBudget = wsBudget.ListObjects("tbl_Budget")
    Set wsCat = ThisWorkbook.Worksheets("data_cats")
    Set tblCat = wsCat.ListObjects("tbl_Categories")
    On Error GoTo 0

    If tblBudget Is Nothing Or tblCat Is Nothing Then
        GetBudgetSurplus = NO_BUDGET_DATA
        Exit Function
    End If
    If tblBudget.ListRows.count = 0 Then
        GetBudgetSurplus = NO_BUDGET_DATA
        Exit Function
    End If

    ' Build category type lookup
    Dim catTypes As Object
    Set catTypes = CreateObject("Scripting.Dictionary")
    Dim colCID As Long, colCType As Long
    colCID = tblCat.ListColumns("CategoryID").Index
    colCType = tblCat.ListColumns("CategoryType").Index

    ' Both tables are read in one block each
    Dim catBody As Variant
    Dim ci As Long
    catBody = modFinance.ReadTableBody(tblCat)
    If IsArray(catBody) Then
        For ci = 1 To UBound(catBody, 1)
            catTypes(Nz(catBody(ci, colCID), "")) = Nz(catBody(ci, colCType), "")
        Next ci
    End If

    ' Sum budgeted income and expenses for the target month
    Dim colBCatID As Long, colBYear As Long, colBMonth As Long, colBAmount As Long
    colBCatID = tblBudget.ListColumns("CategoryID").Index
    colBYear = tblBudget.ListColumns("BudgetYear").Index
    colBMonth = tblBudget.ListColumns("BudgetMonth").Index
    colBAmount = tblBudget.ListColumns("BudgetAmount").Index

    Dim totalIncome As Double: totalIncome = 0
    Dim totalExpenses As Double: totalExpenses = 0
    Dim foundData As Boolean: foundData = False

    Dim budBody As Variant
    Dim bi As Long
    budBody = modFinance.ReadTableBody(tblBudget)
    If Not IsArray(budBody) Then
        GetBudgetSurplus = NO_BUDGET_DATA
        Exit Function
    End If
    For bi = 1 To UBound(budBody, 1)
        If CLng(Nz(budBody(bi, colBYear), 0)) = budgetYear And _
           CLng(Nz(budBody(bi, colBMonth), 0)) = budgetMonth Then

            Dim bCatID As String: bCatID = Nz(budBody(bi, colBCatID), "")
            Dim bamt As Double: bamt = 0
            If IsNumeric(budBody(bi, colBAmount)) Then
                bamt = CDbl(budBody(bi, colBAmount))
            Else
                Debug.Print "GetBudgetSurplus: budget amount for " & bCatID & " is not a number; counted as 0"
            End If

            If catTypes.Exists(bCatID) Then
                If bamt <> 0 Then foundData = True
                If catTypes(bCatID) = "Income" Then
                    totalIncome = totalIncome + bamt
                ElseIf catTypes(bCatID) = "Expense" Then
                    totalExpenses = totalExpenses + bamt
                    If budgetedByCat.Exists(bCatID) Then
                        budgetedByCat(bCatID) = CDbl(budgetedByCat(bCatID)) + bamt
                    Else
                        budgetedByCat(bCatID) = bamt
                    End If
                End If
            End If
        End If
    Next bi

    budgetIncome = totalIncome
    budgetExpenses = totalExpenses
    If Not foundData Then
        GetBudgetSurplus = NO_BUDGET_DATA
    Else
        GetBudgetSurplus = totalIncome - totalExpenses
    End If
End Function

Private Function PlanClaimedByCategory(ByRef debtAccounts As Collection) As Object
    ' What the plan's minimums already carry this month, by budget
    ' category (CategoryID -> amount): each in-plan loan's monthly
    ' interest under its loan type's interest category, its active
    ' escrow items under their own categories (each item's per-payment
    ' figure times the loan's payments in a month, as its minimum counts
    ' them), and each in-plan card's monthly interest under the
    ' card-and-personal-loan interest category. A budgeted amount for one
    ' of these categories is money the minimums pay, so it is not an
    ' expense against the plan.
    Dim d As Object
    Dim i As Long
    Dim acctData As Object
    Dim catID As String
    Dim interest As Double
    Dim tblEscrow As ListObject
    Dim k As Long
    Dim cEscAcct As Long, cEscCat As Long, cEscActive As Long, cEscMonthly As Long
    Dim cEscEff As Long, cEscEnd As Long
    Dim perMonth As Double

    Set d = CreateObject("Scripting.Dictionary")
    Set PlanClaimedByCategory = d

    Set tblEscrow = modFinance.GetTable(modFinance.TBL_ESCROW)
    If tblEscrow Is Nothing Then
        Debug.Print "PlanClaimedByCategory: escrow table not found; escrow left out of the claimed amounts"
    Else
        cEscAcct = tblEscrow.ListColumns("AccountID").Index
        cEscCat = tblEscrow.ListColumns("CategoryID").Index
        cEscActive = tblEscrow.ListColumns("IsActive").Index
        cEscMonthly = tblEscrow.ListColumns("CalcMonthly").Index
        cEscEff = tblEscrow.ListColumns("EffectiveDate").Index
        cEscEnd = tblEscrow.ListColumns("EndDate").Index
    End If

    For i = 1 To debtAccounts.count
        Set acctData = debtAccounts(i)
        If acctData("IncludeInPlan") And acctData("Balance") > 0 Then
            interest = modFinance.AsMoney(CDbl(acctData("Balance")) * CDbl(acctData("InterestRate")) / 12)
            If acctData("AccountType") = "Loan" Then
                catID = modFinance.MapLoanTypeToInterestCategoryID(CStr(acctData("LoanType")))
                AddToCategoryTotal d, catID, interest
                perMonth = 1
                If acctData.Exists("PaymentsPerMonth") Then perMonth = CDbl(acctData("PaymentsPerMonth"))
                If Not tblEscrow Is Nothing Then
                    For k = 1 To tblEscrow.ListRows.count
                        With tblEscrow.ListRows(k).Range
                            If CStr(Nz(.Cells(1, cEscAcct).Value, "")) = CStr(acctData("AccountID")) Then
                                ' The items in effect today, as the loan's
                                ' TotalEscrowMonthly counts them (a change of
                                ' escrow from a later date leaves both sets)
                                If modEscrow.EscrowItemInEffect(modFinance.IsYesOrTrue(.Cells(1, cEscActive).Value), _
                                        .Cells(1, cEscEff).Value, .Cells(1, cEscEnd).Value, Date) Then
                                    AddToCategoryTotal d, CStr(Nz(.Cells(1, cEscCat).Value, "")), _
                                        modFinance.AsMoney(NumberOrZero(.Cells(1, cEscMonthly).Value) * perMonth)
                                End If
                            End If
                        End With
                    Next k
                End If
            Else
                AddToCategoryTotal d, modFinance.CAT_INTEREST_BANK, interest
            End If
        End If
    Next i
End Function

Private Sub AddToCategoryTotal(ByRef d As Object, ByVal catID As String, ByVal amount As Double)
    ' Adds an amount to a category's running total in a dictionary (a
    ' negative escrow item - a refund - counts with its sign).
    If catID = "" Then Exit Sub
    If amount = 0 Then Exit Sub
    If d.Exists(catID) Then
        d(catID) = CDbl(d(catID)) + amount
    Else
        d(catID) = amount
    End If
End Sub

Private Function ScheduleBasedBudget(ByRef scheduleNet As Double, ByRef scheduledIncome As Double) As Boolean
    ' The scheduled income minus the scheduled bills, as monthly
    ' equivalents, for every active schedule that is not a debt payment
    ' or a transfer, and the scheduled income alone (the money those
    ' schedules bring in). Returns False when there is no such schedule
    ' (the schedule side does not exist); both figures are then 0. A
    ' schedule whose amount can't be read as a number is left out.
    Dim ws As Worksheet
    Dim tbl As ListObject
    Dim i As Long
    Dim totalMonthlyNet As Double
    Dim scheduleID As String
    Dim linkedDebtID As String
    Dim sourceType As String
    Dim monthlyEquiv As Double
    Dim isActive As Boolean
    Dim counted As Long
    Dim incomeTotal As Double
    Dim amountUnreadable As Boolean

    ScheduleBasedBudget = False
    scheduleNet = 0
    scheduledIncome = 0
    totalMonthlyNet = 0
    incomeTotal = 0
    counted = 0

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(SCHEDULED_WS)
    Set tbl = ws.ListObjects(SCHEDULED_TABLE)
    On Error GoTo 0

    If tbl Is Nothing Then
        Debug.Print "ScheduleBasedBudget: schedule table not found; no schedule side"
        Exit Function
    End If

    ' Sum income and non-debt expenses (a blank-ID template row is skipped)
    For i = 1 To tbl.ListRows.count
        With tbl.ListRows(i).Range
            scheduleID = CStr(Nz(.Cells(1, tbl.ListColumns("ScheduleID").Index).Value, ""))
            linkedDebtID = CStr(Nz(.Cells(1, tbl.ListColumns("LinkedDebtAccountID").Index).Value, ""))
            sourceType = CStr(Nz(.Cells(1, tbl.ListColumns("SourceType").Index).Value, ""))
            ' No MonthlyEquivalent column -- calculate via modFinance helper
            monthlyEquiv = modFinance.GetMonthlyEquivalent(tbl.ListRows(i), tbl)
            isActive = modFinance.IsYesOrTrue(.Cells(1, tbl.ListColumns("IsActive").Index).Value)
            amountUnreadable = modFinance.NotANumber(.Cells(1, tbl.ListColumns("Amount").Index).Value)
        End With

        ' Include if: a real row, active, not a debt payment, not a transfer
        If scheduleID <> "" And isActive And linkedDebtID = "" And sourceType <> "Transfer" Then
            If amountUnreadable Then
                Debug.Print "ScheduleBasedBudget: the amount of " & scheduleID & " can't be read as a number; left out"
            Else
                totalMonthlyNet = totalMonthlyNet + monthlyEquiv
                ' Income is stored negative
                If monthlyEquiv < 0 Then incomeTotal = incomeTotal - monthlyEquiv
                counted = counted + 1
            End If
        End If
    Next i

    If counted = 0 Then Exit Function

    ' Income is stored negative, bills positive: income minus bills
    scheduleNet = -totalMonthlyNet
    scheduledIncome = incomeTotal
    ScheduleBasedBudget = True
End Function

' ============================================================
' PRIVATE: DEBT PAYMENT CALCULATION (THIS MONTH)
' ============================================================

Private Sub CalculateDebtPayments(ByRef debtAccounts As Collection, _
                                   strategy As String, _
                                   monthlyBudget As Double, _
                                   ByRef haveCurve As Boolean, _
                                   ByRef lowDate As Date, _
                                   ByRef lowAmount As Double)
    ' This month's payment per account - PlanPayment: the minimum plus
    ' the extra handed down the strategy list, each grant capped, per
    ' account, by the forecast account's affordable headroom on and after
    ' that debt's due dates (floor 0.00), against a shared daily balance
    ' curve that each grant is applied to before the next is considered.
    ' Money one due date cannot absorb spills to the next strategy
    ' account whose date can. It goes on the schedule (DebtPaymentAmount)
    ' and is projection month 1 - it is what posts and forecasts.
    ' Without a forecast target account the curve is unavailable
    ' (haveCurve False): the waterfall then caps at balances only. An
    ' account whose scheduled payment is paid from another account than
    ' the forecast account never reaches the curve, so it is capped at its
    ' balance only (CurveBlind).
    ' lowDate / lowAmount report the first day the curve at MINIMUMS
    ' goes below zero (lowAmount stays 0 when it never does): an
    ' overdraft no plan allocation can prevent.
    Dim sortedAccounts As Collection
    Dim i As Long
    Dim acctData As Object
    Dim totalMinPayments As Double
    Dim recurringPool As Double
    Dim occ As Variant
    Dim planMinOverride As Object
    Dim curve As Variant
    Dim curveStart As Date
    Dim forecastAcctID As String
    Dim forecastDays As Long
    Dim haveForecast As Boolean
    Dim occDays As Long

    haveCurve = False
    lowAmount = 0
    lowDate = Date

    ' The forecast account and window are read once for this call and used
    ' for every account's next occurrence and for the balance curve. When
    ' they cannot be read, the next occurrences look 60 days ahead and there
    ' is no curve.
    haveForecast = modCashFlow.GetForecastConfiguration(forecastAcctID, forecastDays)
    occDays = forecastDays
    If Not haveForecast Then occDays = 60

    ' --- Total minimums for included accounts ---
    totalMinPayments = 0
    For i = 1 To debtAccounts.count
        Set acctData = debtAccounts(i)
        If acctData("IncludeInPlan") And acctData("Balance") > 0 Then
            totalMinPayments = totalMinPayments + acctData("MinPayment")
        End If
    Next i

    recurringPool = monthlyBudget - totalMinPayments
    If recurringPool < 0 Then recurringPool = 0

    Set sortedAccounts = SortAccountsByStrategy(debtAccounts, strategy)

    ' --- Cache each account's next occurrence (the timed cap's fallback),
    ' and whether its payment reaches the forecast account's curve: only
    ' a series paid from the forecast account does (a one-time paying
    ' account does not change that) ---
    For i = 1 To sortedAccounts.count
        Set acctData = sortedAccounts(i)
        acctData("NextOccurrence") = Empty
        acctData("CurveBlind") = True
        If haveForecast Then
            If CStr(acctData("PayerAccountID")) = forecastAcctID Then acctData("CurveBlind") = False
        End If
        If acctData("IncludeInPlan") And acctData("Balance") > 0 Then
            occ = modCashFlow.ScheduleNextOccurrenceWithin(CStr(acctData("ScheduleID")), occDays)
            If IsDate(occ) Then acctData("NextOccurrence") = CDate(occ)
        End If
    Next i

    ' --- Affordability curve (payer account, plan at minimums) ---
    Set planMinOverride = BuildPlanMinOverride(debtAccounts)
    curve = Empty
    If haveForecast Then
        curve = modCashFlow.TargetBalanceCurveFor(forecastAcctID, forecastDays, curveStart, planMinOverride)
    End If
    haveCurve = IsArray(curve)

    If haveCurve Then
        ' The first day the minimums alone take the account below zero
        For i = LBound(curve) To UBound(curve)
            If curve(i) < 0 Then
                lowDate = curveStart + i
                lowAmount = curve(i)
                Exit For
            End If
        Next i
        ' --- Strategy waterfall, curve-capped per due date ---
        DistributeExtraTimed sortedAccounts, recurringPool, "PlanPayment", curve, curveStart
    Else
        Debug.Print "CalculateDebtPayments: no forecast account; the plan is capped at balances only"
        DistributeExtra sortedAccounts, recurringPool, "PlanPayment"
    End If
End Sub

Private Sub DistributeExtra(ByRef sortedAccounts As Collection, _
                            ByVal extraPool As Double, _
                            ByVal targetKey As String)
    ' Waterfall the extra pool over the (already strategy-sorted) accounts,
    ' writing minimum + allocated extra into acctData(targetKey). Spillover moves
    ' to the next account only when a balance cannot absorb the whole pool.
    ' Money boundary: settled amounts are whole cents; grants round to cents
    ' and the pool is clamped at zero.
    Dim i As Long
    Dim acctData As Object
    Dim extraForThis As Double
    Dim remaining As Double

    remaining = modFinance.AsMoney(extraPool)
    For i = 1 To sortedAccounts.count
        Set acctData = sortedAccounts(i)
        If Not acctData("IncludeInPlan") Or acctData("Balance") <= 0 Then
            acctData(targetKey) = 0
        Else
            acctData(targetKey) = modFinance.AsMoney(acctData("MinPayment"))
            If remaining > 0 Then
                extraForThis = Application.WorksheetFunction.Min(remaining, _
                               acctData("Balance") - acctData(targetKey))
                If extraForThis < 0 Then extraForThis = 0
                extraForThis = modFinance.AsMoney(extraForThis)
                acctData(targetKey) = acctData(targetKey) + extraForThis
                remaining = remaining - extraForThis
                If remaining < 0 Then remaining = 0
            End If
            If acctData(targetKey) > acctData("Balance") Then acctData(targetKey) = modFinance.AsMoney(acctData("Balance"))
            acctData(targetKey) = modFinance.AsMoney(acctData(targetKey))
        End If
    Next i
End Sub

Private Sub DistributeExtraTimed(ByRef sortedAccounts As Collection, _
                                 ByVal extraPool As Double, _
                                 ByVal targetKey As String, _
                                 ByRef curve As Variant, _
                                 ByVal curveStart As Date)
    ' Like DistributeExtra, but every grant of
    ' EXTRA (above minimum) is capped so the payer account's projected
    ' balance stays at or above zero at EVERY point in the window - counting
    ' the extra at EVERY occurrence of the debt's schedule inside the
    ' window, because a recurring extra is spent every cycle, not once.
    ' Each grant is then applied to the shared curve at each of those
    ' occurrences before the next account is considered, so grants are
    ' cumulative-aware across accounts AND across cycles. Accounts whose
    ' schedule cannot be resolved fall back to the single next occurrence;
    ' accounts paid from another account than the forecast account
    ' (CurveBlind) and accounts with no occurrence in the horizon are
    ' curve-blind (their payments never reach the forecast) and cap at
    ' balance only, and nothing of theirs is applied to the curve. Minimums
    ' are NOT capped here - they are contractual and already priced into
    ' the curve at every occurrence by BuildPlanMinOverride.
    ' Money boundary: settled amounts are whole cents; the recurring cap is
    ' floored to cents (never overshoots), and the pool is clamped at zero.
    ' De-minimis floor (PLAN_MIN_EXTRA_GRANT): a NEW extra-grant recipient
    ' is only opened when the grant is at least the policy floor, unless
    ' the grant completes the account's payoff. The rule can only REDUCE
    ' grants, never increase them, so the overdraft guard is unaffected;
    ' residue below the floor stays unallocated until the next refresh.
    Dim i As Long
    Dim acctData As Object
    Dim extraForThis As Double
    Dim remaining As Double
    Dim occ As Variant
    Dim headroom As Double
    Dim occs As Collection
    Dim horizonEnd As Date
    Dim o As Variant
    Dim dmSkipped As Double

    remaining = modFinance.AsMoney(extraPool)
    horizonEnd = curveStart + UBound(curve)

    For i = 1 To sortedAccounts.count
        Set acctData = sortedAccounts(i)
        If Not acctData("IncludeInPlan") Or acctData("Balance") <= 0 Then
            acctData(targetKey) = 0
        Else
            acctData(targetKey) = modFinance.AsMoney(acctData("MinPayment"))
            If remaining > 0 Then
                extraForThis = Application.WorksheetFunction.Min(remaining, _
                               acctData("Balance") - acctData(targetKey))
                If extraForThis < 0 Then extraForThis = 0

                ' Occurrence-aware curve cap: every due date in the window,
                ' for an account paid from the forecast account only.
                If acctData("CurveBlind") Then
                    Set occs = New Collection
                    occ = Empty
                Else
                    Set occs = GetPlanOccurrencesInWindow(CStr(Nz(acctData("ScheduleID"), "")), _
                                                          curveStart, horizonEnd)
                    occ = acctData("NextOccurrence")
                End If
                If occs.count = 0 And IsDate(occ) Then
                    ' Fallback: schedule not resolved - the single next
                    ' occurrence is the one date the cap can test.
                    Debug.Print "DistributeExtraTimed: no occurrences resolved for " & _
                        CStr(acctData("AccountName")) & "; capping on its next occurrence only"
                    occs.Add CDate(occ)
                End If
                If occs.count > 0 Then
                    headroom = RecurringExtraCap(curve, curveStart, occs)
                    If headroom < 0 Then headroom = 0
                    If extraForThis > headroom Then extraForThis = headroom
                End If

                extraForThis = modFinance.AsMoney(extraForThis)

                ' De-minimis policy: skip sub-floor grants that do not
                ' complete this account's payoff (see header note).
                If extraForThis > 0 And extraForThis < PLAN_MIN_EXTRA_GRANT Then
                    If extraForThis < modFinance.AsMoney(acctData("Balance") - acctData(targetKey)) Then
                        dmSkipped = modFinance.AsMoney(dmSkipped + extraForThis)
                        extraForThis = 0
                    End If
                End If

                acctData(targetKey) = acctData(targetKey) + extraForThis
                remaining = remaining - extraForThis
                If remaining < 0 Then remaining = 0

                If extraForThis > 0 Then
                    For Each o In occs
                        CurveApplyOutflow curve, curveStart, CDate(o), extraForThis
                    Next o
                End If
            End If
            If acctData(targetKey) > acctData("Balance") Then acctData(targetKey) = modFinance.AsMoney(acctData("Balance"))
            acctData(targetKey) = modFinance.AsMoney(acctData(targetKey))
        End If
    Next i

    ' Honest accounting: unallocated pool is dominated by the cash-flow
    ' overdraft guard's caps (the payer account's projected balance may
    ' not dip below zero at any point in the window); the de-minimis
    ' floor contributes at most a few sub-dollar skips on top.
    If remaining > 0.005 Then
        Debug.Print "DistributeExtraTimed: " & Format(remaining, "0.00") & _
            " left unallocated this refresh (cash-flow overdraft guard caps" & _
            IIf(dmSkipped > 0.005, "; includes up to " & Format(dmSkipped, "0.00") & _
            " in grants below the de-minimis floor", "") & ")"
    End If
End Sub

Private Sub CurveApplyOutflow(ByRef curve As Variant, ByVal curveStart As Date, _
                              ByVal onDate As Date, ByVal amount As Double)
    ' Commit an outflow on onDate - the balance drops from that day
    ' through the end of the horizon (money leaves and stays gone).
    Dim i As Long
    Dim idx As Long
    If amount <= 0 Then Exit Sub
    idx = CLng(onDate - curveStart)
    If idx > UBound(curve) Then Exit Sub
    If idx < LBound(curve) Then idx = LBound(curve)
    For i = idx To UBound(curve)
        curve(i) = curve(i) - amount
    Next i
End Sub

Private Function BuildPlanMinOverride(ByRef debtAccounts As Collection) As Object
    ' ScheduleID -> minimum payment, for in-plan accounts that
    ' have a linked schedule: one payment's figure (the plan's minimum is
    ' the month's, which a loan paid more than once a month spreads across
    ' its payments). Feeds modCashFlow.TargetBalanceCurveFor's minimums-priced
    ' daily balance curve (the affordability basis for all plan grants).
    Dim d As Object
    Dim i As Long
    Dim acctData As Object
    Dim sid As String

    Set d = CreateObject("Scripting.Dictionary")
    For i = 1 To debtAccounts.count
        Set acctData = debtAccounts(i)
        If acctData("IncludeInPlan") And acctData("Balance") > 0 Then
            sid = CStr(acctData("ScheduleID"))
            If sid <> "" Then
                d(sid) = modFinance.AsMoney(CDbl(acctData("MinPayment")) / CDbl(acctData("PaymentsPerMonth")))
            End If
        End If
    Next i
    Set BuildPlanMinOverride = d
End Function

Private Function SortAccountsByStrategy(debtAccounts As Collection, strategy As String) As Collection
    ' Returns accounts sorted by the selected strategy, at today's rate
    ' and balance (the simulation re-sorts each month with SortSimStates)
    '
    ' Avalanche: Highest interest rate first
    ' Snowball: Lowest balance first
    ' Ties keep account order (a stable insertion sort).

    Dim result As Collection
    Dim tempArray() As Variant
    Dim i As Long, j As Long
    Dim acctData As Object
    Dim keyIndex As Variant
    Dim keyValue As Variant
    Dim includedCount As Long

    Set result = New Collection

    ' Count included accounts with balance
    includedCount = 0
    For i = 1 To debtAccounts.count
        Set acctData = debtAccounts(i)
        If acctData("IncludeInPlan") And acctData("Balance") > 0 Then
            includedCount = includedCount + 1
        End If
    Next i

    If includedCount = 0 Then
        ' Return original collection
        For i = 1 To debtAccounts.count
            result.Add debtAccounts(i)
        Next i
        Set SortAccountsByStrategy = result
        Exit Function
    End If

    ' Build array for sorting (index, sortValue)
    ReDim tempArray(1 To includedCount, 1 To 2)
    j = 0
    For i = 1 To debtAccounts.count
        Set acctData = debtAccounts(i)
        If acctData("IncludeInPlan") And acctData("Balance") > 0 Then
            j = j + 1
            tempArray(j, 1) = i  ' Original index

            If UCase(strategy) = "AVALANCHE" Then
                ' Sort by interest rate descending (negate for ascending sort)
                tempArray(j, 2) = -acctData("InterestRate")
            Else  ' Snowball
                ' Sort by balance ascending
                tempArray(j, 2) = acctData("Balance")
            End If
        End If
    Next i

    ' Stable insertion sort: an entry moves ahead only of entries with a
    ' strictly larger key
    For i = 2 To includedCount
        keyIndex = tempArray(i, 1)
        keyValue = tempArray(i, 2)
        j = i - 1
        Do While j >= 1
            If Not (tempArray(j, 2) > keyValue) Then Exit Do
            tempArray(j + 1, 1) = tempArray(j, 1)
            tempArray(j + 1, 2) = tempArray(j, 2)
            j = j - 1
        Loop
        tempArray(j + 1, 1) = keyIndex
        tempArray(j + 1, 2) = keyValue
    Next i

    ' Build sorted collection (included accounts first, then excluded)
    For i = 1 To includedCount
        result.Add debtAccounts(CLng(tempArray(i, 1)))
    Next i

    ' Add excluded accounts at the end
    For i = 1 To debtAccounts.count
        Set acctData = debtAccounts(i)
        If Not acctData("IncludeInPlan") Or acctData("Balance") <= 0 Then
            result.Add acctData
        End If
    Next i

    Set SortAccountsByStrategy = result
End Function

' ============================================================
' PRIVATE: PROJECTION GENERATION
' ============================================================

Private Function SimulateProjection(ByRef debtAccounts As Collection, _
                                    ByVal strategy As String, _
                                    ByVal monthlyBudget As Double, _
                                    ByVal useBudget As Boolean, _
                                    ByVal keepRows As Boolean) As Object
    ' Every in-plan account with a balance, month by month, from one
    ' shared pool. Returns a dictionary AccountID -> state dictionary with
    ' "Months" (the payoff month, 0 = not paid off within the horizon),
    ' "Interest" (total projected interest) and, when keepRows, "Rows" -
    ' a collection of row arrays: month number, payment date, beginning
    ' balance, payment, principal, interest, ending balance, paid off.
    '
    ' Each month, for every open account: the rate (RateForMonth), the
    ' interest on the balance, and the minimum - a card's from its
    ' projected balance, a draw-period HELOC's interest-only until its
    ' draw end and then its repayment payment computed on the balance at
    ' that point, a loan's regular payment. With useBudget, month 1 pays
    ' the placed PlanPayment (never below the minimum) and later months
    ' pay the minimum plus the strategy's share of (budget - this month's
    ' minimums), handed down the list re-sorted at this month's rate or
    ' balance, each grant capped at what pays the account off. Without
    ' useBudget every account pays its minimum only (the "Original"
    ' comparison). A loan's last scheduled month pays whatever is left.
    ' A card paid less than its interest owes the rest: its principal is
    ' negative and its balance grows; a loan's principal is never below 0.
    ' The balance is kept in cents and an account is paid off at zero.
    Dim states As Collection
    Dim byID As Object
    Dim st As Object
    Dim acctData As Object
    Dim i As Long
    Dim monthNum As Long
    Dim firstOfMonth As Date
    Dim paymentDate As Date
    Dim anyOpen As Boolean
    Dim pool As Double
    Dim totalMin As Double
    Dim ordered As Collection
    Dim grant As Double
    Dim capacity As Double
    Dim payment As Double
    Dim topAmount As Double
    Dim principal As Double
    Dim escrowM As Double
    Dim beginBal As Double
    Dim schedMonths As Long
    Dim rowData(1 To 8) As Variant

    Set byID = CreateObject("Scripting.Dictionary")
    Set SimulateProjection = byID
    Set states = New Collection
    firstOfMonth = DateSerial(Year(Date), Month(Date), 1)

    For i = 1 To debtAccounts.count
        Set acctData = debtAccounts(i)
        If acctData("IncludeInPlan") And acctData("Balance") > 0 Then
            Set st = CreateObject("Scripting.Dictionary")
            Set st("Acct") = acctData
            st("Balance") = CDbl(acctData("Balance"))
            st("Interest") = 0
            st("Months") = 0
            st("Paid") = False
            st("Rate") = 0
            st("IntM") = 0
            st("MinM") = 0
            st("PayM") = 0
            st("IsDraw") = False
            If acctData("HELOCPhase") = "Draw" Then
                If IsDate(acctData("DrawEndDate")) Then
                    If CLng(Nz(acctData("RepaymentTermMonths"), 0)) > 0 Then st("IsDraw") = True
                End If
            End If
            st("RepayPmt") = Empty
            Set st("Rows") = New Collection
            states.Add st
            Set byID(CStr(acctData("AccountID"))) = st
        End If
    Next i

    If states.count = 0 Then Exit Function

    monthNum = 0
    anyOpen = True
    Do While anyOpen And monthNum < MAX_PROJECTION_MONTHS
        monthNum = monthNum + 1
        paymentDate = DateAdd("m", monthNum, firstOfMonth)

        ' --- This month's rate, interest and minimum per open account ---
        totalMin = 0
        For i = 1 To states.count
            Set st = states(i)
            If Not st("Paid") Then
                Set acctData = st("Acct")
                st("Rate") = RateForMonth(acctData, monthNum)
                st("IntM") = modFinance.AsMoney(CDbl(st("Balance")) * CDbl(st("Rate")) / 12)
                If acctData("AccountType") = "Credit Card" Then
                    st("MinM") = CardMinimum(CDbl(acctData("MinFixed")), CDbl(acctData("MinPercent")), CDbl(st("Balance")))
                ElseIf st("IsDraw") Then
                    If paymentDate <= CDate(acctData("DrawEndDate")) Then
                        st("MinM") = st("IntM")
                    Else
                        If IsEmpty(st("RepayPmt")) Then
                            st("RepayPmt") = HELOCRepaymentPayment(CDbl(st("Balance")), CDbl(acctData("InterestRate")), _
                                                                   CLng(acctData("RepaymentTermMonths")))
                        End If
                        st("MinM") = st("RepayPmt")
                    End If
                Else
                    st("MinM") = CDbl(acctData("MinPayment"))
                End If
                st("PayM") = st("MinM")
                totalMin = totalMin + CDbl(st("MinM"))
            End If
        Next i

        ' --- The extra: this month's placed figure, or the pool ---
        If useBudget Then
            If monthNum = 1 Then
                For i = 1 To states.count
                    Set st = states(i)
                    If Not st("Paid") Then
                        Set acctData = st("Acct")
                        If CDbl(acctData("PlanPayment")) > CDbl(st("MinM")) Then st("PayM") = CDbl(acctData("PlanPayment"))
                    End If
                Next i
            Else
                pool = modFinance.AsMoney(monthlyBudget - totalMin)
                If pool < 0 Then pool = 0
                Set ordered = SortSimStates(states, strategy, monthNum)
                For i = 1 To ordered.count
                    If pool <= 0 Then Exit For
                    Set st = ordered(i)
                    Set acctData = st("Acct")
                    capacity = modFinance.AsMoney(CDbl(st("Balance")) + CDbl(st("IntM")) + CDbl(acctData("MonthlyEscrow")) - CDbl(st("PayM")))
                    If capacity > 0 Then
                        grant = modFinance.AsMoney(Application.WorksheetFunction.Min(pool, capacity))
                        st("PayM") = modFinance.AsMoney(CDbl(st("PayM")) + grant)
                        pool = modFinance.AsMoney(pool - grant)
                    End If
                Next i
            End If
        End If

        ' --- Apply the month ---
        anyOpen = False
        For i = 1 To states.count
            Set st = states(i)
            If Not st("Paid") Then
                Set acctData = st("Acct")
                escrowM = CDbl(acctData("MonthlyEscrow"))
                schedMonths = CLng(Nz(acctData("ScheduledMonthsLeft"), 0))
                payment = CDbl(st("PayM"))
                topAmount = modFinance.AsMoney(CDbl(st("Balance")) + CDbl(st("IntM")) + escrowM)
                ' A loan's last scheduled month pays whatever is left -
                ' except month 1 of the plan run, which pays the placed
                ' figure, because that figure is what the schedule carries
                ' and what the plan's readers take as this month's payment.
                If schedMonths > 0 And monthNum >= schedMonths Then
                    If Not (useBudget And monthNum = 1) Then payment = topAmount
                End If
                If payment > topAmount Then payment = topAmount
                principal = modFinance.AsMoney(payment - escrowM - CDbl(st("IntM")))
                ' The interest a card's payment does not cover is added to
                ' what it owes; a loan's payment never adds to its balance
                If principal < 0 Then
                    If acctData("AccountType") <> "Credit Card" Then principal = 0
                End If
                beginBal = CDbl(st("Balance"))
                st("Balance") = modFinance.AsMoney(beginBal - principal)
                If CDbl(st("Balance")) <= 0 Then
                    st("Balance") = 0
                    st("Paid") = True
                    st("Months") = monthNum
                Else
                    anyOpen = True
                End If
                st("Interest") = modFinance.AsMoney(CDbl(st("Interest")) + CDbl(st("IntM")))
                If keepRows Then
                    rowData(1) = monthNum
                    rowData(2) = paymentDate
                    rowData(3) = beginBal
                    rowData(4) = modFinance.AsMoney(payment)
                    rowData(5) = principal
                    rowData(6) = CDbl(st("IntM"))
                    rowData(7) = CDbl(st("Balance"))
                    rowData(8) = CBool(st("Paid"))
                    st("Rows").Add rowData
                End If
            End If
        Next i
    Loop

    If anyOpen Then
        Debug.Print "SimulateProjection: " & IIf(useBudget, "plan", "minimums-only") & _
            " run reached the " & MAX_PROJECTION_MONTHS & "-month horizon with a balance left"
    End If
End Function

Private Function SortSimStates(ByRef states As Collection, ByVal strategy As String, ByVal monthNum As Long) As Collection
    ' The open accounts in strategy order for one projection month:
    ' Avalanche by that month's rate (highest first), Snowball by the
    ' projected balance (lowest first); ties keep account order.
    Dim result As Collection
    Dim tempArray() As Variant
    Dim i As Long, j As Long
    Dim st As Object
    Dim keyIndex As Variant
    Dim keyValue As Variant
    Dim openCount As Long

    Set result = New Collection
    Set SortSimStates = result

    openCount = 0
    For i = 1 To states.count
        Set st = states(i)
        If Not st("Paid") Then openCount = openCount + 1
    Next i
    If openCount = 0 Then Exit Function

    ReDim tempArray(1 To openCount, 1 To 2)
    j = 0
    For i = 1 To states.count
        Set st = states(i)
        If Not st("Paid") Then
            j = j + 1
            tempArray(j, 1) = i
            If UCase(strategy) = "AVALANCHE" Then
                tempArray(j, 2) = -CDbl(st("Rate"))
            Else
                tempArray(j, 2) = CDbl(st("Balance"))
            End If
        End If
    Next i

    ' Stable insertion sort: an entry moves ahead only of entries with a
    ' strictly larger key
    For i = 2 To openCount
        keyIndex = tempArray(i, 1)
        keyValue = tempArray(i, 2)
        j = i - 1
        Do While j >= 1
            If Not (tempArray(j, 2) > keyValue) Then Exit Do
            tempArray(j + 1, 1) = tempArray(j, 1)
            tempArray(j + 1, 2) = tempArray(j, 2)
            j = j - 1
        Loop
        tempArray(j + 1, 1) = keyIndex
        tempArray(j + 1, 2) = keyValue
    Next i

    For i = 1 To openCount
        result.Add states(CLng(tempArray(i, 1)))
    Next i
End Function

Private Function HELOCRepaymentPayment(ByVal balance As Double, ByVal annualRate As Double, _
                                       ByVal termMonths As Long) As Double
    ' The fixed repayment-period P&I of a HELOC over its repayment term,
    ' computed on the balance at the end of the draw period.
    Dim monthlyRate As Double
    monthlyRate = annualRate / 12
    If termMonths <= 0 Then
        HELOCRepaymentPayment = modFinance.AsMoney(balance)
    ElseIf monthlyRate > 0 Then
        HELOCRepaymentPayment = modFinance.AsMoney(-WorksheetFunction.pmt(monthlyRate, termMonths, balance))
    Else
        HELOCRepaymentPayment = modFinance.AsMoney(balance / termMonths)
    End If
End Function

Private Sub GenerateProjections(ByRef debtAccounts As Collection, ByVal strategy As String, ByVal monthlyBudget As Double)
    ' Runs the simulation twice - the plan, and minimums only - sets each
    ' account's payoff dates and Interest Saved, and writes the plan's
    ' rows to tbl_DebtPlanProjections using one bulk array write.

    Dim ws As Worksheet
    Dim tbl As ListObject
    Dim i As Long
    Dim acctData As Object
    Dim planRun As Object
    Dim origRun As Object
    Dim st As Object
    Dim stOrig As Object
    Dim firstPay As Date
    Dim totalRows As Long
    Dim projectionID As Long
    Dim rowItem As Variant

    ' Get or create projections worksheet and table
    Set ws = GetOrCreatedata_debtSheet()
    If ws Is Nothing Then Exit Sub

    Set tbl = ws.ListObjects(PROJECTIONS_TABLE)
    If tbl Is Nothing Then Exit Sub

    ' Clear existing data
    On Error Resume Next
    If Not tbl.DataBodyRange Is Nothing Then
        tbl.DataBodyRange.Delete
    End If
    On Error GoTo 0

    Set planRun = SimulateProjection(debtAccounts, strategy, monthlyBudget, True, True)
    Set origRun = SimulateProjection(debtAccounts, strategy, 0, False, False)

    ' --- PASS 1: account-level results ---
    ' A payoff month is counted from the account's own next payment, so
    ' an account that month 1 pays off shows the month of that payment
    ' (the payoff dates are dates: the grid's columns show them in their
    ' own format)
    totalRows = 0
    For i = 1 To debtAccounts.count
        Set acctData = debtAccounts(i)
        acctData("NewPayoffDate") = Empty
        acctData("NewPayoffOn") = Empty
        acctData("NewPayoffMonths") = 0
        acctData("NewTotalInterest") = 0
        acctData("OriginalPayoffDate") = Empty
        acctData("OrigPayoffMonths") = 0
        acctData("OriginalTotalInterest") = 0
        acctData("InterestSaved") = Empty
        If Not acctData("IncludeInPlan") Or acctData("Balance") <= 0 Then GoTo NextAccountPass1
        If Not planRun.Exists(CStr(acctData("AccountID"))) Then GoTo NextAccountPass1

        Set st = planRun(CStr(acctData("AccountID")))
        firstPay = PlanFirstPaymentDate(CStr(acctData("AccountID")))
        acctData("NewPayoffMonths") = CLng(st("Months"))
        acctData("NewTotalInterest") = CDbl(st("Interest"))
        If CLng(st("Months")) > 0 Then
            acctData("NewPayoffOn") = DateAdd("m", CLng(st("Months")) - 1, firstPay)
            acctData("NewPayoffDate") = CDate(acctData("NewPayoffOn"))
        End If
        totalRows = totalRows + st("Rows").count

        If origRun.Exists(CStr(acctData("AccountID"))) Then
            Set stOrig = origRun(CStr(acctData("AccountID")))
            acctData("OrigPayoffMonths") = CLng(stOrig("Months"))
            acctData("OriginalTotalInterest") = CDbl(stOrig("Interest"))
            If CLng(stOrig("Months")) > 0 Then
                acctData("OriginalPayoffDate") = DateAdd("m", CLng(stOrig("Months")) - 1, firstPay)
            End If
        End If

        ' Interest Saved compares two payoffs; without both it is blank.
        If CLng(acctData("NewPayoffMonths")) > 0 And CLng(acctData("OrigPayoffMonths")) > 0 Then
            acctData("InterestSaved") = modFinance.AsMoney(CDbl(acctData("OriginalTotalInterest")) - CDbl(acctData("NewTotalInterest")))
        End If

NextAccountPass1:
    Next i

    ' --- PASS 2: Build bulk array and write once ---
    If totalRows = 0 Then Exit Sub

    ' Get column indices
    Dim colProjID As Long, colAcctID As Long, colMonthNum As Long
    Dim colPayDate As Long, colBeginBal As Long, colPayment As Long
    Dim colPrincipal As Long, colInterest As Long, colEndBal As Long, colIsPaidOff As Long

    colProjID = tbl.ListColumns("ProjectionID").Index
    colAcctID = tbl.ListColumns("AccountID").Index
    colMonthNum = tbl.ListColumns("MonthNumber").Index
    colPayDate = tbl.ListColumns("PaymentDate").Index
    colBeginBal = tbl.ListColumns("BeginningBalance").Index
    colPayment = tbl.ListColumns("Payment").Index
    colPrincipal = tbl.ListColumns("Principal").Index
    colInterest = tbl.ListColumns("Interest").Index
    colEndBal = tbl.ListColumns("EndingBalance").Index
    colIsPaidOff = tbl.ListColumns("IsPaidOff").Index

    Dim numCols As Long
    numCols = tbl.ListColumns.count

    ' Build output array, account by account in account order
    Dim outArr() As Variant
    ReDim outArr(1 To totalRows, 1 To numCols)

    Dim outRow As Long
    outRow = 0
    projectionID = 0

    For i = 1 To debtAccounts.count
        Set acctData = debtAccounts(i)
        If acctData("IncludeInPlan") And acctData("Balance") > 0 Then
            If planRun.Exists(CStr(acctData("AccountID"))) Then
                Set st = planRun(CStr(acctData("AccountID")))
                For Each rowItem In st("Rows")
                    outRow = outRow + 1
                    projectionID = projectionID + 1
                    outArr(outRow, colProjID) = projectionID
                    outArr(outRow, colAcctID) = acctData("AccountID")
                    outArr(outRow, colMonthNum) = rowItem(1)
                    outArr(outRow, colPayDate) = rowItem(2)
                    ' Currency slots quantize to whole cents at the array
                    ' boundary (single choke point before the bulk table write).
                    outArr(outRow, colBeginBal) = modFinance.AsMoney(rowItem(3))
                    outArr(outRow, colPayment) = modFinance.AsMoney(rowItem(4))
                    outArr(outRow, colPrincipal) = modFinance.AsMoney(rowItem(5))
                    outArr(outRow, colInterest) = modFinance.AsMoney(rowItem(6))
                    outArr(outRow, colEndBal) = modFinance.AsMoney(rowItem(7))
                    outArr(outRow, colIsPaidOff) = rowItem(8)
                Next rowItem
            End If
        End If
    Next i

    ' Add rows to table in bulk: add one row to establish data body, then resize
    tbl.ListRows.Add

    If totalRows > 1 Then
        ' Resize table to accommodate all rows
        tbl.Resize tbl.Range.Resize(totalRows + 1, numCols)
    End If

    ' Write entire array at once
    tbl.DataBodyRange.Value = outArr
End Sub

' ------------------------------------------------------------
' PlanFirstPaymentDate - the day an account's next payment is made, from
' which its payoff month is counted (Debt Reduction's payoff columns and
' Debt-Free date, the Debt Progress report's Payoff Date): its active
' scheduled payment's next due date, or the date of a one-time change
' made to that payment; today when that date has passed; the 1st of next
' month when the account has no scheduled payment.
' ------------------------------------------------------------
Public Function PlanFirstPaymentDate(ByVal accountID As String) As Date
    Dim tbl As ListObject
    Dim scheduleID As String
    Dim r As Long
    Dim dueV As Variant
    Dim onceV As Variant
    Dim todayDate As Date

    todayDate = Date
    PlanFirstPaymentDate = DateAdd("m", 1, DateSerial(Year(todayDate), Month(todayDate), 1))
    scheduleID = FindDebtScheduledTransaction(accountID)
    If scheduleID = "" Then Exit Function
    Set tbl = modFinance.GetTable(SCHEDULED_TABLE)
    If tbl Is Nothing Then Exit Function
    r = modFinance.FindTableRow(tbl, "ScheduleID", scheduleID)
    If r = 0 Then Exit Function

    dueV = tbl.DataBodyRange.Cells(r, tbl.ListColumns("NextDueDate").Index).Value
    If modFinance.IsYesOrTrue(tbl.DataBodyRange.Cells(r, tbl.ListColumns("NextOnceActive").Index).Value) Then
        onceV = tbl.DataBodyRange.Cells(r, tbl.ListColumns("NextOnceDueDate").Index).Value
        If IsDate(onceV) Then dueV = onceV
    End If
    If Not IsDate(dueV) Then
        Debug.Print "PlanFirstPaymentDate: the scheduled payment of " & accountID & _
                    " has no next due date; its payoff is counted from the 1st of next month."
        Exit Function
    End If
    If CDate(dueV) < todayDate Then
        PlanFirstPaymentDate = todayDate
    Else
        PlanFirstPaymentDate = DateSerial(Year(CDate(dueV)), Month(CDate(dueV)), Day(CDate(dueV)))
    End If
End Function

Private Function GetOrCreatedata_debtSheet() As Worksheet
    ' Gets or creates the hidden data_debt worksheet with projections table.
    ' Sheet creation/hiding requires the workbook structure unlocked;
    ' it is relocked immediately after.

    Dim ws As Worksheet
    Dim tbl As ListObject
    Dim headerRange As Range

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(DEBT_DATA_WS)
    On Error GoTo 0

    ' Create worksheet if it doesn't exist
    If ws Is Nothing Then
        modFinance.UnlockWorkbookStructure
        Set ws = ThisWorkbook.Worksheets.Add(after:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.count))
        ws.Name = DEBT_DATA_WS
        ws.visible = xlSheetVeryHidden
        modFinance.LockWorkbookStructure
    End If

    ' Check for projections table
    On Error Resume Next
    Set tbl = ws.ListObjects(PROJECTIONS_TABLE)
    On Error GoTo 0

    ' Create table if it doesn't exist
    If tbl Is Nothing Then
        ' Create headers
        ws.Cells(1, 1).Value = "ProjectionID"
        ws.Cells(1, 2).Value = "AccountID"
        ws.Cells(1, 3).Value = "MonthNumber"
        ws.Cells(1, 4).Value = "PaymentDate"
        ws.Cells(1, 5).Value = "BeginningBalance"
        ws.Cells(1, 6).Value = "Payment"
        ws.Cells(1, 7).Value = "Principal"
        ws.Cells(1, 8).Value = "Interest"
        ws.Cells(1, 9).Value = "EndingBalance"
        ws.Cells(1, 10).Value = "IsPaidOff"

        Set headerRange = ws.Range("A1:J1")
        Set tbl = ws.ListObjects.Add(xlSrcRange, headerRange, , xlYes)
        tbl.Name = PROJECTIONS_TABLE
    End If

    Set GetOrCreatedata_debtSheet = ws
End Function

' ============================================================
' PRIVATE: SCHEDULED TRANSACTION UPDATES
' ============================================================

Private Sub UpdateScheduledTransactions(debtAccounts As Collection)
    ' Updates DebtPaymentAmount, AmountType, and UseDebtPlanAmount in
    ' data_sched for accounts in the debt plan. DebtPaymentAmount holds
    ' one payment's figure: the plan's payment for the month, spread
    ' across a loan's payments in a month. An account that joins the plan
    ' keeps the Payment Option it had (PrevAmountType) and gets it back
    ' when it leaves; with none kept, a card goes back to Minimum, a
    ' HELOC to its interest-only option and anything else to Fixed.

    Dim ws As Worksheet
    Dim tbl As ListObject
    Dim i As Long
    Dim j As Long
    Dim acctData As Object
    Dim scheduleID As String
    Dim currentAmountType As String
    Dim keptAmountType As String
    Dim havePrevColumn As Boolean
    Dim perMonth As Double

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(SCHEDULED_WS)
    Set tbl = ws.ListObjects(SCHEDULED_TABLE)
    On Error GoTo 0

    If tbl Is Nothing Then Exit Sub
    havePrevColumn = modFinance.TableHasColumn(tbl, "PrevAmountType")
    If Not havePrevColumn Then
        Debug.Print "UpdateScheduledTransactions: tbl_ScheduledTrans has no PrevAmountType column; " & _
                    "an account leaving the plan takes the default Payment Option"
    End If

    ' Update each account's scheduled transaction
    For j = 1 To debtAccounts.count
        Set acctData = debtAccounts(j)
        scheduleID = acctData("ScheduleID")

        If scheduleID = "" Then GoTo NextAccount

        For i = 1 To tbl.ListRows.count
            If CStr(Nz(tbl.ListRows(i).Range.Cells(1, tbl.ListColumns("ScheduleID").Index).Value, "")) = scheduleID Then
                With tbl.ListRows(i).Range
                    ' This month's plan payment: the strategy's figure
                    ' fitted to the payer account's cash timing at the
                    ' last refresh - what posts and what forecasts. The
                    ' schedule holds one payment's figure (a loan paid
                    ' more than once a month spreads the month's payment).
                    perMonth = 1
                    If acctData.Exists("PaymentsPerMonth") Then perMonth = CDbl(acctData("PaymentsPerMonth"))
                    If perMonth <= 0 Then perMonth = 1
                    .Cells(1, tbl.ListColumns("DebtPaymentAmount").Index).Value = _
                        modFinance.AsMoney(CDbl(acctData("PlanPayment")) / perMonth)   ' Money boundary

                    ' Set UseDebtPlanAmount based on inclusion
                    .Cells(1, tbl.ListColumns("UseDebtPlanAmount").Index).Value = acctData("IncludeInPlan")

                    ' Update AmountType based on inclusion
                    currentAmountType = modFinance.CellKey(.Cells(1, tbl.ListColumns("AmountType").Index).Value)
                    If acctData("IncludeInPlan") Then
                        ' Joining the plan: the Payment Option it had is kept
                        ' (once - a refresh while in the plan keeps it as it is)
                        If currentAmountType <> "Debt Plan" Then
                            If havePrevColumn Then
                                .Cells(1, tbl.ListColumns("PrevAmountType").Index).Value = currentAmountType
                            End If
                        End If
                        ' Set to "Debt Plan" when included (matches TS_CCAmountOption dropdown)
                        .Cells(1, tbl.ListColumns("AmountType").Index).Value = "Debt Plan"

                    Else
                        ' Leaving the plan: the Payment Option kept at joining
                        ' comes back; with none kept, the default for the type
                        keptAmountType = ""
                        If havePrevColumn Then
                            keptAmountType = modFinance.CellKey(.Cells(1, tbl.ListColumns("PrevAmountType").Index).Value)
                        End If
                        If currentAmountType = "Debt Plan" Or currentAmountType = "" Then
                            If keptAmountType <> "" And keptAmountType <> "Debt Plan" Then
                                .Cells(1, tbl.ListColumns("AmountType").Index).Value = keptAmountType
                            ElseIf acctData("AccountType") = "Credit Card" Then
                                .Cells(1, tbl.ListColumns("AmountType").Index).Value = "Minimum"
                            ElseIf CStr(Nz(.Cells(1, tbl.ListColumns("SourceType").Index).Value, "")) = "HELOC" Then
                                ' Restore the interest-only type so the
                                ' scheduler's monthly HELOC interest recompute
                                ' resumes after the account leaves the plan.
                                .Cells(1, tbl.ListColumns("AmountType").Index).Value = "HELOC Interest"
                            Else
                                .Cells(1, tbl.ListColumns("AmountType").Index).Value = "Fixed"
                            End If
                        End If
                        If havePrevColumn And keptAmountType <> "" Then
                            .Cells(1, tbl.ListColumns("PrevAmountType").Index).Value = ""
                        End If
                        ' Note: We don't revert Amount when excluding - user should manually adjust if needed
                    End If
                End With
                Exit For
            End If
        Next i

NextAccount:
    Next j
End Sub

' ============================================================
' PRIVATE: WORKSHEET GRID FUNCTIONS
' ============================================================

Private Sub WriteDebtPlanGrid(debtAccounts As Collection)
    Dim ws As Worksheet
    Dim i As Long
    Dim row As Long
    Dim acctData As Object
    Dim sortedAccounts As Collection
    Dim wasProtected As Boolean
    Dim gridStartRow As Long
    Dim gridLastRow As Long

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(DEBT_PLAN_WS)
    On Error GoTo 0
    If ws Is Nothing Then Exit Sub

    wasProtected = ws.ProtectContents
    If wasProtected Then ws.Unprotect Password:=""

    ClearDebtPlanGridInternal ws  ' hides all rows

    Set sortedAccounts = SortAccountsForDisplay(debtAccounts)

    gridStartRow = GetGridStartRow()
    gridLastRow = gridStartRow + DEFAULT_GRID_ROWS - 1

    row = gridStartRow
    For i = 1 To sortedAccounts.count
        Set acctData = sortedAccounts(i)
        WriteDebtPlanGridRow ws, row, acctData
        row = row + 1
    Next i

    ' Reveal populated rows; unused tail stays hidden
    If sortedAccounts.count > 0 Then
        modTheme.HideGridTail ws, gridStartRow, gridLastRow, row - 1
    End If

    ' Ensure hidden AccountID column stays hidden
    ws.Columns(GetGridStartCol() + COL_ACCOUNT_ID).Hidden = True

    If wasProtected Then ws.Protect Password:="", UserInterfaceOnly:=True
End Sub

Private Sub WriteDebtPlanGridRow(ws As Worksheet, row As Long, acctData As Object)
    ' Writes ONLY values.  Number formats, alignment, fonts, and fills
    ' are owned by native Excel cell formatting on the sheet.

    Dim col As Long
    col = GetGridStartCol()

    ' Excel's own check box: TRUE shows it checked
    ws.Cells(row, col + COL_INCLUDE).Value = CBool(acctData("IncludeInPlan"))

    ws.Cells(row, col + COL_ACCOUNT_NAME).Value = acctData("AccountName")
    ws.Cells(row, col + COL_ACCOUNT_TYPE).Value = acctData("AccountType")
    ws.Cells(row, col + COL_BALANCE).Value = acctData("Balance")
    ws.Cells(row, col + COL_RATE).Value = acctData("InterestRate")
    ws.Cells(row, col + COL_MIN_PAYMENT).Value = acctData("MinPayment")
    ws.Cells(row, col + COL_PLAN_PAYMENT).Value = acctData("PlanPayment")
    ' The payoff dates are dates (blank when that run reaches no payoff)
    If IsDate(acctData("OriginalPayoffDate")) Then
        ws.Cells(row, col + COL_ORIG_PAYOFF).Value = CDate(acctData("OriginalPayoffDate"))
    Else
        ws.Cells(row, col + COL_ORIG_PAYOFF).Value = ""
    End If
    If IsDate(acctData("NewPayoffDate")) Then
        ws.Cells(row, col + COL_NEW_PAYOFF).Value = CDate(acctData("NewPayoffDate"))
    Else
        ws.Cells(row, col + COL_NEW_PAYOFF).Value = ""
    End If
    ' Interest Saved is blank when either payoff is beyond the horizon
    If IsEmpty(acctData("InterestSaved")) Then
        ws.Cells(row, col + COL_INTEREST_SAVED).Value = ""
    Else
        ws.Cells(row, col + COL_INTEREST_SAVED).Value = acctData("InterestSaved")
    End If
    ws.Cells(row, col + COL_ACCOUNT_ID).Value = acctData("AccountID")
End Sub

Private Sub ClearDebtPlanGrid()
    ' Clears the debt plan grid data area (public-facing version with protection handling)

    Dim ws As Worksheet
    Dim wasProtected As Boolean

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(DEBT_PLAN_WS)
    On Error GoTo 0

    If ws Is Nothing Then Exit Sub

    ' Handle protection
    wasProtected = ws.ProtectContents
    If wasProtected Then
        ws.Unprotect Password:=""
    End If

    ClearDebtPlanGridInternal ws

    ' Restore protection
    If wasProtected Then
        ws.Protect Password:="", UserInterfaceOnly:=True
    End If
End Sub

Private Sub ClearDebtPlanGridInternal(ws As Worksheet)
    ' Canonical clear: resets the full fixed grid window, the same way
    ' every grid writer resets its window.

    Dim gridStartRow As Long
    Dim gridStartCol As Long
    Dim gridLastRow As Long
    Dim visibleLastCol As Long

    gridStartRow = GetGridStartRow()
    gridStartCol = GetGridStartCol()
    gridLastRow = gridStartRow + DEFAULT_GRID_ROWS - 1
    visibleLastCol = gridStartCol + COL_INTEREST_SAVED

    ' Reset visible data columns via canonical helper
    modTheme.ResetGridCells ws, gridStartRow, gridLastRow, _
                             gridStartCol, visibleLastCol

    ' Clear hidden AccountID column (value only, no formatting touch)
    ws.Range(ws.Cells(gridStartRow, gridStartCol + COL_ACCOUNT_ID), _
             ws.Cells(gridLastRow, gridStartCol + COL_ACCOUNT_ID)).ClearContents

    ' Hide all grid rows -- populate re-shows as it writes
    modTheme.HideGridTail ws, gridStartRow, gridLastRow, gridStartRow - 1
End Sub

Private Function SortAccountsForDisplay(debtAccounts As Collection) As Collection
    ' Sorts accounts for grid display: Loan first, then Credit Card, alphabetically within each

    Dim result As Collection
    Dim loans As Collection
    Dim creditCards As Collection
    Dim i As Long
    Dim acctData As Object

    Set result = New Collection
    Set loans = New Collection
    Set creditCards = New Collection

    ' Separate by type
    For i = 1 To debtAccounts.count
        Set acctData = debtAccounts(i)
        If acctData("AccountType") = "Loan" Then
            loans.Add acctData
        Else
            creditCards.Add acctData
        End If
    Next i

    ' Sort and add loans
    Set loans = SortCollectionByName(loans)
    For i = 1 To loans.count
        result.Add loans(i)
    Next i

    ' Sort and add credit cards
    Set creditCards = SortCollectionByName(creditCards)
    For i = 1 To creditCards.count
        result.Add creditCards(i)
    Next i

    Set SortAccountsForDisplay = result
End Function

Private Function SortCollectionByName(col As Collection) As Collection
    ' Simple alphabetical sort by AccountName

    Dim result As Collection
    Dim tempArray() As Variant
    Dim i As Long, j As Long
    Dim acctData As Object
    Dim tempVal As Variant

    Set result = New Collection

    If col.count = 0 Then
        Set SortCollectionByName = result
        Exit Function
    End If

    ' Build array for sorting
    ReDim tempArray(1 To col.count, 1 To 2)
    For i = 1 To col.count
        Set acctData = col(i)
        tempArray(i, 1) = i
        tempArray(i, 2) = acctData("AccountName")
    Next i

    ' Bubble sort
    For i = 1 To col.count - 1
        For j = i + 1 To col.count
            If tempArray(j, 2) < tempArray(i, 2) Then
                tempVal = tempArray(i, 1)
                tempArray(i, 1) = tempArray(j, 1)
                tempArray(j, 1) = tempVal

                tempVal = tempArray(i, 2)
                tempArray(i, 2) = tempArray(j, 2)
                tempArray(j, 2) = tempVal
            End If
        Next j
    Next i

    ' Build result
    For i = 1 To col.count
        result.Add col(CLng(tempArray(i, 1)))
    Next i

    Set SortCollectionByName = result
End Function

' ============================================================
' PRIVATE: SUMMARY SECTION
' ============================================================

Private Sub UpdateSummaryFromAccounts(debtAccounts As Collection, monthlyBudget As Double)
    ' Updates the summary section of the Debt Reduction worksheet

    Dim totalDebt As Double
    Dim totalMinPayments As Double
    Dim totalInterestSaved As Double
    Dim debtFreeDate As Variant
    Dim lastPayoff As Date
    Dim anyUnpaid As Boolean
    Dim i As Long
    Dim acctData As Object

    totalDebt = 0
    totalMinPayments = 0
    totalInterestSaved = 0
    lastPayoff = 0
    anyUnpaid = False

    For i = 1 To debtAccounts.count
        Set acctData = debtAccounts(i)

        If acctData("IncludeInPlan") And acctData("Balance") > 0 Then
            totalDebt = totalDebt + acctData("Balance")
            totalMinPayments = totalMinPayments + acctData("MinPayment")
            If Not IsEmpty(acctData("InterestSaved")) Then
                totalInterestSaved = totalInterestSaved + CDbl(acctData("InterestSaved"))
            End If

            If IsDate(acctData("NewPayoffOn")) Then
                If CDate(acctData("NewPayoffOn")) > lastPayoff Then lastPayoff = CDate(acctData("NewPayoffOn"))
            End If
            If CLng(Nz(acctData("NewPayoffMonths"), 0)) = 0 Then anyUnpaid = True
        End If
    Next i

    ' Calculate debt-free date: the last payoff, and only when every
    ' account in the plan is paid off within the horizon (a date; the
    ' cell shows it in its own format)
    If lastPayoff > 0 And Not anyUnpaid Then
        debtFreeDate = lastPayoff
    Else
        debtFreeDate = ""
    End If

    UpdateSummarySection totalDebt, totalMinPayments, monthlyBudget, totalInterestSaved, _
                         debtFreeDate, GetConfigStrategy()
End Sub

Private Sub UpdateSummarySection(totalDebt As Double, totalMinPayments As Double, _
                                  monthlyBudget As Double, interestSaved As Double, _
                                  ByVal debtFreeDate As Variant, strategy As String)
    Dim ws As Worksheet
    Dim wasProtected As Boolean

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(DEBT_PLAN_WS)
    On Error GoTo 0
    If ws Is Nothing Then Exit Sub

    wasProtected = ws.ProtectContents
    If wasProtected Then ws.Unprotect Password:=""

    On Error Resume Next
    Range("DebtInPlan").Value = modFinance.AsMoney(totalDebt)
    Range("DebtPlanMin").Value = modFinance.AsMoney(totalMinPayments)
    Range("DebtBudget").Value = modFinance.AsMoney(monthlyBudget)
    Range("DebtIntSaved").Value = modFinance.AsMoney(interestSaved)
    Range("DebtPlanEndDate").Value = debtFreeDate
    On Error GoTo 0

    If wasProtected Then ws.Protect Password:="", UserInterfaceOnly:=True
End Sub

' Returns a single alert when the current total of liability balances has
' increased by >= 2% compared to the most recent month-end snapshot in
' tbl_AccountMonthClose. Closed liability accounts are excluded, and both
' totals take the same accounts: those with a balance at that month end.
Public Function CollectDebtIncreaseAlert() As Collection
    Dim result As Collection
    Set result = New Collection
    Set CollectDebtIncreaseAlert = result

    Const INCREASE_THRESHOLD As Double = 0.02  ' 2%

    Dim tblAccts As ListObject
    Set tblAccts = modFinance.GetTable("tbl_Accounts")
    If tblAccts Is Nothing Then Exit Function
    If tblAccts.ListRows.count = 0 Then Exit Function

    Dim tblClose As ListObject
    Set tblClose = modFinance.GetTable("tbl_AccountMonthClose")
    If tblClose Is Nothing Then Exit Function
    If tblClose.ListRows.count = 0 Then Exit Function

    Dim colAcctID As Long, colClass As Long, colBalance As Long, colIsClosed As Long
    colAcctID = tblAccts.ListColumns("AccountID").Index
    colClass = tblAccts.ListColumns("AccountClass").Index
    colBalance = tblAccts.ListColumns("CurrentBalance").Index
    colIsClosed = tblAccts.ListColumns("IsClosed").Index

    Dim tplAccts As Long: tplAccts = modFinance.DetectTemplateRow(tblAccts)

    ' Each open liability's current balance, by AccountID
    Dim currentLiabSum As Double: currentLiabSum = 0
    Dim liabAccountIDs As Object
    Set liabAccountIDs = CreateObject("Scripting.Dictionary")

    Dim i As Long
    Dim acctClass As String, acctID As String
    Dim isClosed As Boolean, bal As Double

    For i = 1 To tblAccts.ListRows.count
        If i <> tplAccts Then
            acctClass = CStr(modFinance.Nz(tblAccts.ListRows(i).Range.Cells(1, colClass).Value, ""))
            If acctClass = "Liability" Then
                isClosed = modFinance.IsYesOrTrue(tblAccts.ListRows(i).Range.Cells(1, colIsClosed).Value)
                If Not isClosed Then
                    acctID = CStr(modFinance.Nz(tblAccts.ListRows(i).Range.Cells(1, colAcctID).Value, ""))
                    If acctID <> "" Then
                        bal = CDbl(modFinance.Nz(tblAccts.ListRows(i).Range.Cells(1, colBalance).Value, 0))
                        liabAccountIDs(acctID) = bal
                    End If
                End If
            End If
        End If
    Next i

    If liabAccountIDs.count = 0 Then Exit Function

    ' Find most recent MonthEndDate for any of these liability accounts
    Dim colCloseAcct As Long, colCloseDate As Long, colCloseBal As Long
    colCloseAcct = tblClose.ListColumns("AccountID").Index
    colCloseDate = tblClose.ListColumns("MonthEndDate").Index
    colCloseBal = tblClose.ListColumns("ClosingBalance").Index

    Dim mostRecentMonthEnd As Date
    mostRecentMonthEnd = 0

    Dim j As Long
    Dim closeAcctID As String, dateVal As Variant, cd As Date

    ' The month-end balances are read in one block
    Dim closeBody As Variant
    closeBody = modFinance.ReadTableBody(tblClose)
    If Not IsArray(closeBody) Then Exit Function

    For j = 1 To UBound(closeBody, 1)
        closeAcctID = CStr(modFinance.Nz(closeBody(j, colCloseAcct), ""))
        If liabAccountIDs.Exists(closeAcctID) Then
            dateVal = closeBody(j, colCloseDate)
            If IsDate(dateVal) Then
                cd = CDate(dateVal)
                If mostRecentMonthEnd = 0 Then
                    mostRecentMonthEnd = cd
                ElseIf cd > mostRecentMonthEnd Then
                    mostRecentMonthEnd = cd
                End If
            End If
        End If
    Next j

    If mostRecentMonthEnd = 0 Then Exit Function

    ' Sum closing balances for that month-end (only our liability
    ' accounts), and the current balances of the same accounts: an
    ' account opened since that month end is in neither total
    Dim priorLiabSum As Double: priorLiabSum = 0
    Dim countedIDs As Object
    Set countedIDs = CreateObject("Scripting.Dictionary")

    For j = 1 To UBound(closeBody, 1)
        closeAcctID = CStr(modFinance.Nz(closeBody(j, colCloseAcct), ""))
        If liabAccountIDs.Exists(closeAcctID) Then
            dateVal = closeBody(j, colCloseDate)
            If IsDate(dateVal) Then
                If CDate(dateVal) = mostRecentMonthEnd Then
                    priorLiabSum = priorLiabSum + _
                        CDbl(modFinance.Nz(closeBody(j, colCloseBal), 0))
                    If Not countedIDs.Exists(closeAcctID) Then
                        countedIDs.Add closeAcctID, True
                        currentLiabSum = currentLiabSum + CDbl(liabAccountIDs(closeAcctID))
                    End If
                End If
            End If
        End If
    Next j

    If priorLiabSum <= 0 Then Exit Function
    If currentLiabSum <= priorLiabSum Then Exit Function

    Dim increasePct As Double
    increasePct = (currentLiabSum - priorLiabSum) / priorLiabSum

    If increasePct >= INCREASE_THRESHOLD Then
        Dim msg As String, alertID As String
        Dim increaseDollars As Double, monthLabel As String
        increaseDollars = currentLiabSum - priorLiabSum
        monthLabel = Format(mostRecentMonthEnd, "mmmm yyyy")

        msg = "Total debt increased by " & Format(increaseDollars, "#,##0.00") & _
              " since " & monthLabel & "."
        alertID = "DEBT-INCREASE-" & Format(mostRecentMonthEnd, "yyyymm")

        result.Add modAlerts.NewAlertRecord( _
            modAlerts.ALERT_PRIORITY_INFO, "Debt", msg, alertID)
    End If
End Function

Private Function GetPlanOccurrencesInWindow(ByVal scheduleID As String, _
                                            ByVal windowStart As Date, _
                                            ByVal windowEnd As Date) As Collection
    ' All occurrences of a plan schedule inside the
    ' curve window, ascending. Series-based (NextDueDate, Frequency and
    ' AnchorDay), consistent with BuildPlanMinOverride's pricing, which also
    ' ignores per-occurrence overrides during allocation. An occurrence due
    ' before the window and not yet posted falls on the window's first day,
    ' as many of them as one Post All Due would post - the day the forecast
    ' charges them. Returns an empty collection when the schedule cannot be
    ' resolved; the caller then falls back to single-occurrence behavior.
    Dim result As New Collection
    Dim ws As Worksheet
    Dim tbl As ListObject
    Dim i As Long
    Dim nd As Variant
    Dim freq As String
    Dim occ As Collection
    Dim dueOcc As Collection
    Dim o As Variant
    Dim j As Long
    Dim inserted As Boolean
    Dim anchorN As Long
    Dim limitN As Long

    Set GetPlanOccurrencesInWindow = result
    If Len(scheduleID) = 0 Then Exit Function

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(SCHEDULED_WS)
    If Not ws Is Nothing Then Set tbl = ws.ListObjects(SCHEDULED_TABLE)
    On Error GoTo 0
    If tbl Is Nothing Then Exit Function

    For i = 1 To tbl.ListRows.count
        If CStr(Nz(tbl.ListRows(i).Range.Cells(1, tbl.ListColumns("ScheduleID").Index).Value, "")) = scheduleID Then
            If modFinance.IsYesOrTrue(tbl.ListRows(i).Range.Cells(1, tbl.ListColumns("IsActive").Index).Value) Then
                nd = tbl.ListRows(i).Range.Cells(1, tbl.ListColumns("NextDueDate").Index).Value
                freq = CStr(Nz(tbl.ListRows(i).Range.Cells(1, tbl.ListColumns("Frequency").Index).Value, ""))
                If IsDate(nd) Then
                    anchorN = modFinance.AnchorDayFrom(tbl.ListRows(i).Range.Cells(1, _
                                  tbl.ListColumns("AnchorDay").Index).Value, nd)
                    limitN = modFinance.CatchUpLimitFor(freq, _
                        CStr(Nz(tbl.ListRows(i).Range.Cells(1, tbl.ListColumns("DebtPaymentType").Index).Value, "")), _
                        CStr(Nz(tbl.ListRows(i).Range.Cells(1, tbl.ListColumns("LinkedDebtAccountID").Index).Value, "")))
                    Set occ = modCashFlow.GetScheduledOccurrences(CDate(nd), CDate(nd), freq, anchorN, _
                                  windowStart, windowEnd, limitN, dueOcc)
                    ' Insert ascending (defensive; n is small)
                    For Each o In occ
                        If IsDate(o) Then
                            inserted = False
                            For j = 1 To result.count
                                If CDate(o) < CDate(result(j)) Then
                                    result.Add CDate(o), Before:=j
                                    inserted = True
                                    Exit For
                                End If
                            Next j
                            If Not inserted Then result.Add CDate(o)
                        End If
                    Next o
                End If
            End If
            Exit For
        End If
    Next i
End Function

Private Function RecurringExtraCap(ByRef curve As Variant, _
                                   ByVal curveStart As Date, _
                                   ByRef occs As Collection) As Double
    ' The largest monthly EXTRA that keeps the projected
    ' balance at or above zero at EVERY point in the window, given that the
    ' extra repeats on each occurrence. With occurrences o(1..n), a candidate
    ' extra E depresses the curve by E after o1, 2E after o2, and so on, so
    ' the binding constraint per segment j (from o(j) up to just before
    ' o(j+1), or the horizon end) is: segment minimum / j. The cap is the
    ' smallest of those, FLOORED to whole cents so a granted extra can never
    ' exceed the certified amount even by a fraction of a cent (a tolerance
    ' would multiply with the repeats). With no occurrences, returns 1E+15
    ' (no curve constraint - the caller's balance cap still applies), the
    ' rule for curve-blind accounts.
    Dim n As Long
    Dim j As Long
    Dim k As Long
    Dim startIdx As Long
    Dim endIdx As Long
    Dim segMin As Double
    Dim allowed As Double
    Dim best As Double
    Dim haveBest As Boolean

    RecurringExtraCap = 1E+15
    n = occs.count
    If n = 0 Then Exit Function

    haveBest = False
    For j = 1 To n
        startIdx = CLng(CDate(occs(j)) - curveStart)
        If startIdx < LBound(curve) Then startIdx = LBound(curve)
        If startIdx > UBound(curve) Then Exit For
        endIdx = UBound(curve)
        If j < n Then
            endIdx = CLng(CDate(occs(j + 1)) - curveStart) - 1
            If endIdx > UBound(curve) Then endIdx = UBound(curve)
        End If
        If endIdx < startIdx Then endIdx = startIdx
        segMin = curve(startIdx)
        For k = startIdx + 1 To endIdx
            If curve(k) < segMin Then segMin = curve(k)
        Next k
        If segMin < 0 Then segMin = 0
        allowed = segMin / j
        If (Not haveBest) Or allowed < best Then
            best = allowed
            haveBest = True
        End If
    Next j

    If Not haveBest Then Exit Function
    RecurringExtraCap = Int(best * 100 + 0.000001) / 100   ' floor to cents
End Function
