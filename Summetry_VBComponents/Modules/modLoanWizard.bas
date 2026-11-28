Attribute VB_Name = "modLoanWizard"
' ============================================================
' modLoanWizard
' Loan Wizard Worksheet UI - Payment Configuration Center
' ============================================================
' Entry points:
'   LW_Open             - Called from Account Manager after Save
'   LW_OnCalcModeChange - Shows the fields for the answers to the questions
'                         at the top (LW_PaymentsYet or LW_WhatChanged,
'                         and LW_BasedUpon)
'   LW_OnStartDateChange - The first date field changed: for a change of
'                         rate, payment or escrow, fills in the balance and
'                         the payments left from that date; otherwise as
'                         LW_RefreshCompleted
'   LW_RefreshCompleted - Counts the payments already made again when a
'                         date, the number of payments, the frequency or
'                         Pay Bill From changes
'   LW_Calculate        - Solve-for-one-blank-field
'   LW_GenerateAmortization - The Generate button: builds the schedule,
'                         enters any completed payments chosen, and adds
'                         the next payment to Schedule & Pay Bills
'   LW_ClearAll         - Reset all fields
'   LW_NavigateBack     - Return to source sheet
' ============================================================

Option Explicit

' ---- Named Range Constants ----
Private Const NR_ACCOUNT_ID       As String = "LW_AccountID"
Private Const NR_ACCOUNT_NAME     As String = "LW_AccountName"
Private Const NR_RETURN_TARGET    As String = "LW_ReturnTarget"
Private Const NR_STATUS           As String = "LW_StatusMessage"
Private Const NR_PAYMENTS_YET     As String = "LW_PaymentsYet"
Private Const NR_WHAT_CHANGED     As String = "LW_WhatChanged"
Private Const NR_BASED_UPON       As String = "LW_BasedUpon"
Private Const NR_CHANGE_LIST      As String = "LW_ChangeList"
Private Const NR_BASIS_LIST       As String = "LW_BasisList"
Private Const NR_CALC_MODE_LABEL  As String = "LW_CalcModeLabel"
Private Const NR_LOAN_AMOUNT      As String = "LW_LoanAmount"
Private Const NR_ANNUAL_RATE      As String = "LW_AnnualRate"
Private Const NR_TERM_PAYMENTS    As String = "LW_TermPayments"
Private Const NR_PAYMENT_FREQ     As String = "LW_PaymentFreq"
Private Const NR_PI_PAYMENT       As String = "LW_PIPayment"
Private Const NR_BALLOON_ON       As String = "LW_HasBalloon"
Private Const NR_BALLOON_STRUCT   As String = "LW_BalloonStructure"
Private Const NR_BALLOON_STATED   As String = "LW_BalloonStated"
Private Const BS_PI               As String = "Principal and Interest payments"
Private Const BS_IO               As String = "Interest Only payments"
Private Const NR_SOLVE_FOR        As String = "LW_SolveFor"
Private Const NR_START_DATE       As String = "LW_StartDate"
Private Const NR_NEXT_DUE         As String = "LW_NextDueDate"
Private Const NR_COMPLETED_NOTE   As String = "LW_CompletedNote"
Private Const NR_COMPLETED_CHOICE As String = "LW_CompletedChoice"
Private Const NR_CHOICE_LIST      As String = "LW_ChoiceList"
Private Const NR_ESCROW_ANCHOR    As String = "LW_EscrowAnchor"
Private Const NR_ESCROW_TOTAL     As String = "LW_EscrowTotal"
Private Const NR_TOTAL_PAYMENT    As String = "LW_TotalPayment"
Private Const NR_STATED_TOTAL     As String = "LW_StatedTotal"
Private Const NR_PAY_FROM         As String = "LW_PayFrom"
Private Const NR_AUTO_PAY         As String = "LW_AutoPay"
Private Const NR_INTEREST_CAT     As String = "LW_InterestCategory"
Private Const NR_INTEREST_TYPE    As String = "LW_InterestType"
Private Const NR_ARM_ADJUST_PERIOD As String = "LW_ARMAdjustPeriodMonths"
Private Const NR_ARM_NEXT_ADJUST  As String = "LW_ARMNextAdjustDate"

' ---- Escrow Grid Constants ----
Private Const MAX_ESCROW_LINES    As Long = 4
Private Const ESCROW_STRIDE       As Long = 2

' ---- The Generate button (its row ends the form) ----
Private Const BTN_GENERATE As String = "btnGenerateAmort"

' ---- Answers to the questions at the top: No or Yes in LW_PaymentsYet
' ("Have you made any payments on this loan yet?", for a loan with no
' schedule), the next two in LW_WhatChanged ("What Changed?", for a loan
' that has one; its dropdown lists LW_ChangeList), and, for Yes and for
' Recalculate, the two bases in LW_BasedUpon ("Calculations will be based
' upon:"; its dropdown lists LW_BasisList). The macros write both lists. ----
Private Const ANS_NO   As String = "No"
Private Const ANS_YES  As String = "Yes"
Private Const ANS_RATE As String = "The interest rate, payment or escrow changes"
Private Const ANS_OVER As String = "Recalculate the loan from a new starting point"
Private Const BASIS_PAPERS    As String = "The first payment due date and the original loan amount (loan papers)"
Private Const BASIS_STATEMENT As String = "A specific statement's next due date and its listed principal balance"

' ---- What the wizard does for the answers (WizardMode); the sheet's
' hidden LW_CalcMode cell works out the same codes for its labels ----
Private Const WM_NEW       As String = "NEW"         ' No: no payments made yet
Private Const WM_PAPERS    As String = "PAPERS"      ' Yes or Recalculate, from the loan papers
Private Const WM_STATEMENT As String = "STATEMENT"   ' Yes or Recalculate, from a statement
Private Const WM_RATE      As String = "RATE"        ' The interest rate, payment or escrow changes
Private Const WM_CHOOSE    As String = "CHOOSE"      ' Yes or Recalculate, basis not chosen yet

' ---- What to do with completed payments on or after the Tracking Start
' Date (the LW_CompletedChoice dropdown, which lists LW_ChoiceList) ----
Private Const CC_ENTER   As String = "ENTER"     ' enter them in the register now
Private Const CC_ALREADY As String = "ALREADY"   ' they are already in the loan's register
Private Const CC_AFTER   As String = "AFTER"     ' start tracking after the last one

' ---- Lines the form shows ----
Private Const NO_LOAN_HINT As String = "Open a loan in Account Manager, check its Loan Wizard checkbox ('Setup Loan Payments after Save' or 'Update Remaining Amortization and Payments') and click 'Save'.  The Loan Wizard opens from there."

' ---- Module-level escrow ID tracking ----
Private mEscrowIDs As Object  ' Dictionary: index (0-3) -> EscrowItemID

' ============================================================
' PRIVATE HELPERS
' ============================================================

Private Function GetWS() As Worksheet
    Set GetWS = ThisWorkbook.Worksheets("Loan Wizard")
End Function

Private Function GetInterestCategoryID(ByVal loanType As String) As String
    ' Delegates to centralized mapping in modFinance
    GetInterestCategoryID = modFinance.MapLoanTypeToInterestCategoryID(loanType)
End Function

Private Function GetInterestCategoryName(ByVal loanType As String) As String
    GetInterestCategoryName = modFinance.GetCategoryName(GetInterestCategoryID(loanType))
End Function

Private Function GetLoanType(ByVal accountID As String) As String
    ' Reads LoanType from tbl_AcctLoan for the given account
    Dim tbl As ListObject, i As Long
    GetLoanType = "Other"
    Set tbl = modFinance.GetTable(modFinance.TBL_LOAN)
    If tbl Is Nothing Then Exit Function
    For i = 1 To tbl.ListRows.count
        If modFinance.Nz(tbl.ListRows(i).Range.Cells(1, _
                tbl.ListColumns("AccountID").Index).Value, "") = accountID Then
            GetLoanType = CStr(modFinance.Nz(tbl.ListRows(i).Range.Cells(1, _
                tbl.ListColumns("LoanType").Index).Value, "Other"))
            Exit Function
        End If
    Next i
End Function

Private Function GetLoanTableValue(ByVal accountID As String, _
                                    ByVal columnName As String) As Double
    Dim tbl As ListObject, i As Long
    GetLoanTableValue = 0
    Set tbl = modFinance.GetTable(modFinance.TBL_LOAN)
    If tbl Is Nothing Then Exit Function
    For i = 1 To tbl.ListRows.count
        If modFinance.Nz(tbl.ListRows(i).Range.Cells(1, _
                tbl.ListColumns("AccountID").Index).Value, "") = accountID Then
            GetLoanTableValue = CDbl(modFinance.Nz(tbl.ListRows(i).Range.Cells(1, _
                tbl.ListColumns(columnName).Index).Value, 0))
            Exit Function
        End If
    Next i
End Function

Private Function GetLoanTableValueVariant(ByVal accountID As String, _
                                           ByVal columnName As String) As Variant
    Dim tbl As ListObject, i As Long
    GetLoanTableValueVariant = Empty
    Set tbl = modFinance.GetTable(modFinance.TBL_LOAN)
    If tbl Is Nothing Then Exit Function
    For i = 1 To tbl.ListRows.count
        If modFinance.Nz(tbl.ListRows(i).Range.Cells(1, _
                tbl.ListColumns("AccountID").Index).Value, "") = accountID Then
            GetLoanTableValueVariant = tbl.ListRows(i).Range.Cells(1, _
                tbl.ListColumns(columnName).Index).Value
            Exit Function
        End If
    Next i
End Function

' ============================================================
' LW_Open - Entry point from AM and TS
' ============================================================

Public Sub LW_Open(ByVal accountID As String, ByVal returnTarget As String)
    ' Opens the Loan Wizard for a specific loan account.
    ' Called by the AM_Save post-save flow and AM_SetupLoanPayment.
    '
    ' Parameters:
    '   accountID    - The loan account ID
    '   returnTarget - "AccountManagement" or "TransactionScheduler"
    '
    ' The question at the top opens unanswered. A loan with no schedule is
    ' asked "Have you made any payments on this loan yet?" (No or Yes); a
    ' loan with one, "What Changed?" (the interest rate, payment or escrow
    ' changes, or recalculate the loan from a new starting point). Yes and
    ' Recalculate then ask what the calculations will be based upon. The
    ' rest of the form shows once they are answered.
    '
    ' The whole fill runs inside a batch (events and screen updating
    ' off): every write below would otherwise fire the wizard sheet's
    ' change handler many times over, and on a wizard sheet that is
    ' already visible that churn paints live. The one effect of those
    ' handlers that the fill needs, the lock state of the adjustable-rate
    ' fields, is applied explicitly. Navigation happens after the batch
    ' closes.

    Dim ws As Worksheet
    Set ws = GetWS()
    Dim errNum As Long, errDesc As String

    If Len(Trim(accountID)) = 0 Then
        MsgBox "No loan account was selected.", vbExclamation, "Loan Wizard"
        Exit Sub
    End If

    modFinance.BeginBatch
    On Error GoTo OpenFail

    ' Every open starts from an empty form: nothing typed or solved for
    ' the previous loan may survive into this one. The account cells are
    ' written again below, and the balloon band is restored from this
    ' loan's own record by the pre-populate helper.
    LW_ClearAll

    modFinance.UnprotectSheet ws

    ' Write hidden backing cells
    ws.Range(NR_ACCOUNT_ID).Value = accountID
    ws.Range(NR_RETURN_TARGET).Value = returnTarget
    ws.Range(NR_STATED_TOTAL).Value = ""   ' clear a prior loan's stale stated total on every open

    ' Display account name
    Dim acctName As String
    acctName = modFinance.GetAccountName(accountID)
    ws.Range(NR_ACCOUNT_NAME).Value = acctName

    ' Auto-populate interest category
    Dim loanType As String
    loanType = GetLoanType(accountID)
    ws.Range(NR_INTEREST_CAT).Value = GetInterestCategoryName(loanType)

    ' Populate InterestType and ARM fields from tbl_AcctLoan. A loan saved
    ' before its terms were entered has no Type of Interest yet; the
    ' wizard offers Fixed, which the user can change here.
    PopulateARMFields ws, accountID
    If Trim(CStr(Nz(ws.Range(NR_INTEREST_TYPE).Value, ""))) = "" Then
        ws.Range(NR_INTEREST_TYPE).Value = "Fixed"
    End If
    ' The adjustable-rate detail fields open only for an adjustable
    ' loan. The sheet's change handler does this on a typed change and
    ' cannot while events are off.
    LW_ApplyInterestTypeState

    ' The question's answers depend on whether the loan has a schedule
    Dim hasAmort As Boolean
    hasAmort = modAmortization.HasAmortizationSchedule(accountID)
    WriteAnswerLists ws
    ws.Range(NR_PAYMENTS_YET).Value = ""
    ws.Range(NR_WHAT_CHANGED).Value = ""
    ws.Range(NR_BASED_UPON).Value = ""
    ShowQuestion ws, hasAmort
    PrePopulateFromLoanTable ws, accountID

    ' Load escrow items
    LoadEscrowGrid ws, accountID

    ' Labels, locks and row visibility for the (unanswered) question
    LW_OnCalcModeChange

    ' Status: the line under the questions says what to do first, unless
    ' the call above stopped on an unexpected error and said so there
    If CStr(Nz(ws.Range(NR_STATUS & "Sev").Value, "")) <> CStr(modFinance.SEV_ERROR) Then
        ShowStatus ws, OpenStatusText(accountID), False
    End If

    modFinance.ReprotectSheet ws
    modFinance.EndBatch

    ' Navigate to Loan Wizard sheet (very hidden under the
    ' sheet lockdown -- unhide via the structure-aware helper,
    ' like the GoToReport_* Subs, then activate). This runs after
    ' the batch so the activation fits the zoom and the selection
    ' scrolls into view as it does for any sheet.
    modFinance.SetSheetVisible ws, xlSheetVisible
    ws.Activate
    If hasAmort Then
        ws.Range(NR_WHAT_CHANGED).Select
    Else
        ws.Range(NR_PAYMENTS_YET).Select
    End If
    Exit Sub

OpenFail:
    errNum = Err.Number: errDesc = Err.description
    On Error Resume Next
    modFinance.ReprotectSheet ws
    modFinance.EndBatch
    On Error GoTo 0
    Debug.Print "modLoanWizard.LW_Open error: " & errNum & " - " & errDesc
    Err.Raise errNum, "modLoanWizard.LW_Open", errDesc
End Sub

' ============================================================
' PRE-POPULATE HELPERS
' ============================================================

Private Function StoredBalloonStructure(ByVal accountID As String) As String
    ' The loan's saved balloon structure, or an empty string when the loan
    ' has no balloon (or the file's loan table predates the column).
    StoredBalloonStructure = ""
    If Not modFinance.TableHasColumn(modFinance.GetTable(modFinance.TBL_LOAN), "BalloonStructure") Then
        Debug.Print "modLoanWizard.StoredBalloonStructure: BalloonStructure column not found; read as no balloon."
        Exit Function
    End If
    StoredBalloonStructure = Trim(CStr(Nz(GetLoanTableValueVariant(accountID, "BalloonStructure"), "")))
End Function

Private Function StoredStatedBalloon(ByVal accountID As String) As Variant
    ' The balloon amount the user copied from the loan papers, or an empty
    ' string when none was entered. Used only for the schedule check.
    Dim v As Double
    StoredStatedBalloon = ""
    If Not modFinance.TableHasColumn(modFinance.GetTable(modFinance.TBL_LOAN), "BalloonStated") Then
        Debug.Print "modLoanWizard.StoredStatedBalloon: BalloonStated column not found; read as blank."
        Exit Function
    End If
    v = GetLoanTableValue(accountID, "BalloonStated")
    If v > 0 Then StoredStatedBalloon = v
End Function

Private Function BalloonIsOn(ws As Worksheet) As Boolean
    ' True when the balloon checkbox is checked.
    BalloonIsOn = modFinance.IsYesOrTrue(ws.Range(NR_BALLOON_ON).Value)
End Function

Private Function CurrentBalloonStructure(ws As Worksheet) As String
    ' The structure the form is set to, or an empty string when the
    ' balloon checkbox is clear. Every consumer asks this, never the cell.
    CurrentBalloonStructure = ""
    If Not BalloonIsOn(ws) Then Exit Function
    CurrentBalloonStructure = Trim(CStr(Nz(ws.Range(NR_BALLOON_STRUCT).Value, "")))
End Function

Private Sub ApplyBalloonBandState(ws As Worksheet)
    ' Shows or hides the two balloon detail rows, each with the thin row
    ' under it, to match the checkbox.
    ' Checking with no structure yet chosen offers the common one; clearing
    ' the box empties the detail so a later loan cannot inherit it.
    Dim isOn As Boolean
    isOn = BalloonIsOn(ws)

    If isOn Then
        If Trim(CStr(Nz(ws.Range(NR_BALLOON_STRUCT).Value, ""))) = "" Then
            ws.Range(NR_BALLOON_STRUCT).Value = BS_PI
        End If
    Else
        ws.Range(NR_BALLOON_STRUCT).Value = ""
        ws.Range(NR_BALLOON_STATED).Value = ""
    End If

    HideFieldRows ws, NR_BALLOON_STRUCT, Not isOn
    HideFieldRows ws, NR_BALLOON_STATED, Not isOn
End Sub

Private Sub RestoreBalloonFromLoanTable(ws As Worksheet, ByVal accountID As String)
    ' Sets the balloon band from the loan's own saved terms. A loan with no
    ' saved structure comes up with the box clear and the detail hidden.
    Dim savedStruct As String
    savedStruct = StoredBalloonStructure(accountID)

    ws.Range(NR_BALLOON_ON).Value = (savedStruct <> "")
    ws.Range(NR_BALLOON_STRUCT).Value = savedStruct
    If savedStruct = "" Then
        ws.Range(NR_BALLOON_STATED).Value = ""
    Else
        ws.Range(NR_BALLOON_STATED).Value = StoredStatedBalloon(accountID)
    End If

    ApplyBalloonBandState ws
End Sub

Public Sub LW_OnBalloonToggle()
    ' Called by the Loan Wizard sheet when the balloon checkbox or the
    ' Balloon Payment Structure dropdown changes. A structure change also
    ' changes what the P&I field means, so the solved-for note and the
    ' payment are cleared and the user calculates or types again.
    Dim ws As Worksheet
    Set ws = GetWS()

    modFinance.UnprotectSheet ws
    ApplyBalloonBandState ws
    ws.Range(NR_SOLVE_FOR).Value = ""
    ws.Range(NR_PI_PAYMENT).Value = ""
    modFinance.ReprotectSheet ws
End Sub

Public Sub LW_ApplyInterestTypeState()
    ' The adjustable-rate detail fields (months between adjustments and
    ' the next adjustment date) are open only while Type of Interest is
    ' Adjustable; for any other type they are locked and emptied. Called
    ' by the Loan Wizard sheet when the type is changed by hand, and by
    ' LW_Open after the type is loaded from the loan's record.
    Dim ws As Worksheet
    Set ws = GetWS()

    Dim isAdj As Boolean
    isAdj = (CStr(Nz(ws.Range(NR_INTEREST_TYPE).Value, "")) = "Adjustable")

    modFinance.UnprotectSheet ws
    modFinance.SetRangeLocked ws, NR_ARM_ADJUST_PERIOD, Not isAdj
    modFinance.SetRangeLocked ws, NR_ARM_NEXT_ADJUST, Not isAdj
    If Not isAdj Then
        ws.Range(NR_ARM_ADJUST_PERIOD).Value = ""
        ws.Range(NR_ARM_NEXT_ADJUST).Value = ""
    End If
    modFinance.ReprotectSheet ws
End Sub

Private Sub PrePopulateFromLoanTable(ws As Worksheet, ByVal accountID As String)
    ' Fills the fields every answer shares from the loan's record: its
    ' rate (left blank when none is saved yet), frequency, Pay Bill From,
    ' AutoPay, balloon terms and next due date.
    Dim tbl As ListObject, i As Long

    Set tbl = modFinance.GetTable(modFinance.TBL_LOAN)
    If tbl Is Nothing Then Exit Sub

    For i = 1 To tbl.ListRows.count
        If modFinance.Nz(tbl.ListRows(i).Range.Cells(1, _
                tbl.ListColumns("AccountID").Index).Value, "") = accountID Then
            With tbl.ListRows(i).Range
                ' A new loan's record holds no rate yet (Account Manager
                ' saves 0): the field is left blank for the user.
                ws.Range(NR_ANNUAL_RATE).Value = PositiveOrBlank(CDbl(modFinance.Nz( _
                    .Cells(1, tbl.ListColumns("InterestRate").Index).Value, 0)))

                Dim freq As String
                freq = CStr(modFinance.Nz( _
                    .Cells(1, tbl.ListColumns("Frequency").Index).Value, "Monthly"))
                If freq = "" Then freq = "Monthly"
                ws.Range(NR_PAYMENT_FREQ).Value = freq

                Dim payFromID As String
                payFromID = CStr(modFinance.Nz( _
                    .Cells(1, tbl.ListColumns("PayFromAccountID").Index).Value, ""))
                If payFromID <> "" Then
                    ws.Range(NR_PAY_FROM).Value = modFinance.GetAccountName(payFromID)
                End If

                ws.Range(NR_AUTO_PAY).Value = modFinance.IsYesOrTrue( _
                    .Cells(1, tbl.ListColumns("IsAutoPay").Index).Value)

                ws.Range(NR_PI_PAYMENT).Value = ""
                RestoreBalloonFromLoanTable ws, accountID

                ' The loan's saved next due date: the scheduled payment's,
                ' for a loan that has one
                Dim nDue As Variant
                nDue = .Cells(1, tbl.ListColumns("NextDueDate").Index).Value
                If IsDate(nDue) Then ws.Range(NR_NEXT_DUE).Value = CDate(nDue)
            End With
            Exit For
        End If
    Next i
End Sub

Private Sub PopulateARMFields(ws As Worksheet, ByVal accountID As String)
    Dim tbl As ListObject, i As Long

    Set tbl = modFinance.GetTable(modFinance.TBL_LOAN)
    If tbl Is Nothing Then Exit Sub

    For i = 1 To tbl.ListRows.count
        If modFinance.Nz(tbl.ListRows(i).Range.Cells(1, _
                tbl.ListColumns("AccountID").Index).Value, "") = accountID Then
            With tbl.ListRows(i).Range
                ' InterestType (Fixed or Adjustable)
                ws.Range(NR_INTEREST_TYPE).Value = modFinance.Nz( _
                    .Cells(1, tbl.ListColumns("InterestType").Index).Value, "Fixed")

                ' ARM-specific fields
                Dim intType As String
                intType = CStr(modFinance.Nz( _
                    .Cells(1, tbl.ListColumns("InterestType").Index).Value, "Fixed"))

                If intType = "Adjustable" Then
                    Dim adjPeriod As Variant
                    adjPeriod = .Cells(1, tbl.ListColumns("ARMAdjustPeriodMonths").Index).Value
                    If Not IsEmpty(adjPeriod) And Not IsNull(adjPeriod) Then
                        ws.Range(NR_ARM_ADJUST_PERIOD).Value = CLng(adjPeriod)
                    Else
                        ws.Range(NR_ARM_ADJUST_PERIOD).Value = ""
                    End If

                    Dim adjDate As Variant
                    adjDate = .Cells(1, tbl.ListColumns("ARMNextAdjustDate").Index).Value
                    If IsDate(adjDate) Then
                        ws.Range(NR_ARM_NEXT_ADJUST).Value = CDate(adjDate)
                    Else
                        ws.Range(NR_ARM_NEXT_ADJUST).Value = ""
                    End If
                Else
                    ' Fixed loan - clear Adjustable Rate fields
                    ws.Range(NR_ARM_ADJUST_PERIOD).Value = ""
                    ws.Range(NR_ARM_NEXT_ADJUST).Value = ""
                End If
            End With
            Exit For
        End If
    Next i
End Sub

' ============================================================
' LW_OnCalcModeChange - the answer to the question at the top
' ============================================================

Public Sub LW_OnCalcModeChange()
    ' Shows the fields the answers at the top need, fills in what the
    ' loan's own record already says, and sets which fields can be typed
    ' in. Called by the Loan Wizard sheet when an answer changes, and by
    ' LW_Open. Rows are addressed through the named ranges (no hardcoded
    ' row numbers).
    Dim ws As Worksheet
    Dim errNum As Long
    Dim errDesc As String
    Set ws = GetWS()

    Dim accountID As String
    accountID = CStr(Nz(ws.Range(NR_ACCOUNT_ID).Value, ""))
    If accountID = "" Then Exit Sub

    On Error GoTo CalcModeError

    modFinance.UnprotectSheet ws

    ' An error a date or a button left on the status line belongs to the
    ' answers just changed; a date problem in the new answers is said again
    ' below
    ClearDateProblem ws, accountID

    ' "Calculations will be based upon:" belongs to Yes and to Recalculate;
    ' any other answer empties it, so a later Yes asks it afresh.
    Dim basisWanted As Boolean, fromRecord As Boolean, showFields As Boolean
    Dim wMode As String
    basisWanted = BasisAsked(ws)
    If Not basisWanted Then ws.Range(NR_BASED_UPON).Value = ""
    fromRecord = (CStr(Nz(ws.Range(NR_WHAT_CHANGED).Value, "")) = ANS_OVER)
    wMode = WizardMode(ws)
    showFields = (wMode <> "" And wMode <> WM_CHOOSE)

    ' Each answer shows its own fields; nothing below the line under the
    ' questions shows until they are all answered. The Next Payment Due
    ' Date shows for Yes and Recalculate only: a new loan's first payment
    ' is its next one, and a change from a date keeps the loan's payment
    ' dates.
    HideFieldRows ws, NR_BASED_UPON, Not basisWanted
    If showFields Then
        ShowFormRows ws, True
        HideFieldRows ws, NR_NEXT_DUE, (wMode = WM_NEW Or wMode = WM_RATE)
    End If

    ' A new answer starts the payment from blank (a change of rate and a
    ' recalculation from the loan's record fill it below), and no
    ' completed-payment choice or note carries over.
    ws.Range(NR_SOLVE_FOR).Value = ""
    ws.Range(NR_PI_PAYMENT).Value = ""
    ws.Range(NR_COMPLETED_CHOICE).Value = ""
    ws.Range(NR_COMPLETED_NOTE).Value = ""

    ' A change from a date keeps the loan's balance and frequency: those
    ' fields are locked for it and open for every other answer.
    modFinance.SetRangeLocked ws, NR_LOAN_AMOUNT, (wMode = WM_RATE)
    modFinance.SetRangeLocked ws, NR_PAYMENT_FREQ, (wMode = WM_RATE)
    modFinance.SetRangeLocked ws, NR_START_DATE, False
    modFinance.SetRangeLocked ws, NR_NEXT_DUE, False

    Select Case wMode
        Case WM_NEW
            FillFromOriginalTerms ws, accountID
            ws.Range(NR_CALC_MODE_LABEL).Value = _
                "Enter the loan's first payment due date and terms from your loan papers."

        Case WM_CHOOSE
            ws.Range(NR_CALC_MODE_LABEL).Value = "Choose what the calculations will be based upon."

        Case WM_PAPERS
            If fromRecord Then
                ws.Range(NR_CALC_MODE_LABEL).Value = PrefillPapers(ws, accountID)
            Else
                FillFromOriginalTerms ws, accountID
                ws.Range(NR_CALC_MODE_LABEL).Value = _
                    "Enter the first payment due date and the loan's terms from your loan papers, and the " & _
                    "Next Payment Due Date:  the next payment you will make.  Payments due before it count as made."
            End If

        Case WM_STATEMENT
            If fromRecord Then
                ws.Range(NR_CALC_MODE_LABEL).Value = PrefillStatement(ws, accountID)
            Else
                ws.Range(NR_START_DATE).Value = ""
                ws.Range(NR_LOAN_AMOUNT).Value = ""
                ws.Range(NR_TERM_PAYMENTS).Value = ""
                ws.Range(NR_CALC_MODE_LABEL).Value = _
                    "Enter the next due date and principal balance listed on one statement, the loan's terms, " & _
                    "and the Next Payment Due Date:  the next payment you will make (the same date, if it is " & _
                    "your latest statement).  Payments due before it count as made."
            End If

        Case WM_RATE
            ws.Range(NR_CALC_MODE_LABEL).Value = PrefillRateChange(ws, accountID)

        Case Else
            ws.Range(NR_CALC_MODE_LABEL).Value = "Answer the question above to begin."
    End Select

    ' The balloon band belongs to the loan, not to the answer: it stays as
    ' the loan's record left it, and is locked for a change from a date
    ' (its terms are already set).
    ApplyBalloonBandState ws
    modFinance.SetRangeLocked ws, NR_BALLOON_ON, (wMode = WM_RATE)
    modFinance.SetRangeLocked ws, NR_BALLOON_STRUCT, (wMode = WM_RATE)
    modFinance.SetRangeLocked ws, NR_BALLOON_STATED, (wMode = WM_RATE)

    ' The note and the completed-payment row
    RefreshCompletedRow ws, accountID

    ' Nothing below the line under the questions shows until they are
    ' answered (after the balloon band, which shows its own rows)
    If Not showFields Then ShowFormRows ws, False

    modFinance.ReprotectSheet ws
    Exit Sub

CalcModeError:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "LW_OnCalcModeChange error: " & errNum & " - " & errDesc
    On Error Resume Next
    ShowUpdateError ws, errNum, errDesc
    modFinance.ReprotectSheet ws
    On Error GoTo 0
End Sub

Public Sub LW_RefreshCompleted()
    ' Called by the Loan Wizard sheet when the Next Payment Due Date, the
    ' number of payments, the Payment Frequency or Pay Bill From changes:
    ' counts the payments already made again, and renames the
    ' completed-payment choices after the paying account.
    Dim ws As Worksheet
    Dim errNum As Long, errDesc As String
    Dim accountID As String

    On Error GoTo RefreshFail
    Set ws = GetWS()
    accountID = CStr(Nz(ws.Range(NR_ACCOUNT_ID).Value, ""))
    If accountID = "" Then Exit Sub
    modFinance.UnprotectSheet ws
    RefreshCompletedRow ws, accountID
    modFinance.ReprotectSheet ws
    Exit Sub

RefreshFail:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "LW_RefreshCompleted error: " & errNum & " - " & errDesc
    On Error Resume Next
    ShowUpdateError ws, errNum, errDesc
    modFinance.ReprotectSheet ws
    On Error GoTo 0
End Sub

Public Sub LW_OnStartDateChange()
    ' Called by the Loan Wizard sheet when the first date field changes.
    ' For a change of rate, payment or escrow it fills in the balance and
    ' the payments left from the new date; for the other answers it counts
    ' the payments already made again.
    Dim ws As Worksheet
    Dim errNum As Long, errDesc As String
    Dim accountID As String

    On Error GoTo StartDateFail
    Set ws = GetWS()
    accountID = CStr(Nz(ws.Range(NR_ACCOUNT_ID).Value, ""))
    If accountID = "" Then Exit Sub
    modFinance.UnprotectSheet ws
    If WizardMode(ws) = WM_RATE Then
        FillRateFields ws, accountID
    Else
        RefreshCompletedRow ws, accountID
    End If
    modFinance.ReprotectSheet ws
    Exit Sub

StartDateFail:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "LW_OnStartDateChange error: " & errNum & " - " & errDesc
    On Error Resume Next
    ShowUpdateError ws, errNum, errDesc
    modFinance.ReprotectSheet ws
    On Error GoTo 0
End Sub

' ------------------------------------------------------------
' ShowUpdateError - the status line after an unexpected error stopped one
' of the three change routines above from updating the form (an answer at
' the top, the first date field, or a field the count of payments already
' made reads). The caller has read Err into errNum and errDesc.
' ------------------------------------------------------------
Private Sub ShowUpdateError(ws As Worksheet, ByVal errNum As Long, ByVal errDesc As String)
    ShowStatus ws, "The form couldn't be updated for that change because of an unexpected error (" & _
        modFinance.ErrorDetail(errNum, errDesc) & ").  Please make the change again.", True
End Sub

' ============================================================
' ANSWERS, CHOICES AND THE PAYMENTS ALREADY MADE
' ============================================================

Private Function WizardMode(ws As Worksheet) As String
    ' What the wizard does for the answers at the top: WM_NEW for No;
    ' WM_PAPERS or WM_STATEMENT for Yes and for Recalculate, by the basis
    ' chosen (WM_CHOOSE until one is); WM_RATE for a change of rate,
    ' payment or escrow; "" when unanswered. Only the loan's own question
    ' is answered (LW_Open and LW_ClearAll empty them).
    Select Case CStr(Nz(ws.Range(NR_WHAT_CHANGED).Value, ""))
        Case ANS_RATE
            WizardMode = WM_RATE
        Case ANS_OVER
            WizardMode = BasisMode(ws)
        Case Else
            Select Case CStr(Nz(ws.Range(NR_PAYMENTS_YET).Value, ""))
                Case ANS_NO
                    WizardMode = WM_NEW
                Case ANS_YES
                    WizardMode = BasisMode(ws)
                Case Else
                    WizardMode = ""
            End Select
    End Select
End Function

Private Function BasisMode(ws As Worksheet) As String
    ' The basis chosen for "Calculations will be based upon:": WM_PAPERS,
    ' WM_STATEMENT, or WM_CHOOSE while none is chosen.
    Select Case CStr(Nz(ws.Range(NR_BASED_UPON).Value, ""))
        Case BASIS_PAPERS
            BasisMode = WM_PAPERS
        Case BASIS_STATEMENT
            BasisMode = WM_STATEMENT
        Case Else
            BasisMode = WM_CHOOSE
    End Select
End Function

Private Function BasisAsked(ws As Worksheet) As Boolean
    ' True for Yes and for Recalculate, the answers that ask what the
    ' calculations will be based upon (read as WizardMode reads them).
    Dim changed As String
    changed = CStr(Nz(ws.Range(NR_WHAT_CHANGED).Value, ""))
    If changed = ANS_OVER Then
        BasisAsked = True
    ElseIf changed = ANS_RATE Then
        BasisAsked = False
    Else
        BasisAsked = (CStr(Nz(ws.Range(NR_PAYMENTS_YET).Value, "")) = ANS_YES)
    End If
End Function

Private Function QuestionPrompt(ws As Worksheet) As String
    ' What to answer first, for a button clicked before the questions at
    ' the top are answered, naming the question.
    If WizardMode(ws) = WM_CHOOSE Then
        QuestionPrompt = "Choose what the calculations will be based upon first."
    ElseIf ws.Range(NR_WHAT_CHANGED).EntireRow.Hidden Then
        QuestionPrompt = "Answer 'Have you made any payments on this loan yet?' first."
    Else
        QuestionPrompt = "Answer 'What Changed?' first."
    End If
End Function

Private Function FieldLabel(ws As Worksheet, ByVal which As String) As String
    ' The label a field shows for the current answers, without its colon or
    ' the paper it comes from, for messages that name it. which: "Amount",
    ' "Rate", "Term", "Payment" or "Start". The sheet's label formulas show
    ' the same words.
    Dim wMode As String, lbl As String
    wMode = WizardMode(ws)
    Select Case which
        Case "Amount"
            Select Case wMode
                Case WM_PAPERS
                    lbl = "Original Loan Amount"
                Case WM_STATEMENT
                    lbl = "Principal Balance Listed on the Statement"
                Case WM_RATE
                    lbl = "Principal Balance Before That Payment"
                Case Else
                    lbl = "Loan Amount"
            End Select
        Case "Rate"
            If wMode = WM_RATE Then
                lbl = "New Interest Rate"
            Else
                lbl = "Interest Rate"
            End If
        Case "Term"
            If wMode = WM_STATEMENT Or wMode = WM_RATE Then
                lbl = "Number of Payments Remaining"
            Else
                lbl = "Total Number of Payments"
            End If
        Case "Payment"
            If CurrentBalloonStructure(ws) = BS_IO Then
                lbl = "Interest Payment"
            Else
                lbl = "Principal + Interest Combined Subtotal"
            End If
            If wMode = WM_RATE Then lbl = "New " & lbl
        Case "Start"
            Select Case wMode
                Case WM_STATEMENT
                    lbl = "Next Due Date Listed on the Statement"
                Case WM_RATE
                    lbl = "First Payment Due at the New Amount"
                Case Else
                    lbl = "First Payment Due Date"
            End Select
        Case Else
            lbl = which
    End Select
    FieldLabel = lbl
End Function

Private Sub ShowQuestion(ws As Worksheet, ByVal hasSchedule As Boolean)
    ' A loan with no schedule is asked "Have you made any payments on this
    ' loan yet?" (LW_PaymentsYet); a loan with one, "What Changed?"
    ' (LW_WhatChanged). Only that question's row shows, with the thin row
    ' under it.
    HideFieldRows ws, NR_PAYMENTS_YET, hasSchedule
    HideFieldRows ws, NR_WHAT_CHANGED, Not hasSchedule
End Sub

Private Sub HideFieldRows(ws As Worksheet, ByVal fieldName As String, ByVal hide As Boolean)
    ' Hides, or shows again, a field's row and the thin row under it: every
    ' field row has a thin row above and below it, so the rows left showing
    ' keep one thin row between fields.
    Dim r As Long
    r = ws.Range(fieldName).row
    ws.Range(ws.Rows(r), ws.Rows(r + 1)).Hidden = hide
End Sub

Private Function OpenStatusText(ByVal accountID As String) As String
    ' The status line the wizard opens with: "Setting up <loan>." for a loan
    ' with no schedule; for one with a schedule, how many payments it has
    ' and how many of them are paid.
    Dim acctName As String, paidCount As Long, totalCount As Long
    acctName = modFinance.GetAccountName(accountID)
    If modAmortization.HasAmortizationSchedule(accountID) Then
        paidCount = modAmortization.CountPaidAmortizationRows(accountID)
        totalCount = modAmortization.GetLoanTotalPayments(accountID)
        OpenStatusText = acctName & "'s schedule has " & modFinance.PaymentCountText(totalCount) & _
            ", " & paidCount & " of them paid."
    Else
        OpenStatusText = "Setting up " & acctName & "."
    End If
End Function

Private Sub ClearDateProblem(ws As Worksheet, ByVal accountID As String)
    ' Once the dates check out, an error the status line shows (a date
    ' problem said there) gives way to the line the wizard opened
    ' with. Any other line is left as it is.
    Dim sevV As Variant
    sevV = ws.Range(NR_STATUS & "Sev").Value
    If Not IsNumeric(sevV) Then Exit Sub
    If IsEmpty(sevV) Then Exit Sub
    If CLng(sevV) = modFinance.SEV_ERROR Then ShowStatus ws, OpenStatusText(accountID), False
End Sub

Private Sub WriteAnswerLists(ws As Worksheet)
    ' The answers the What Changed? and "Calculations will be based upon:"
    ' dropdowns list (LW_ChangeList, LW_BasisList), written from the
    ' answers the wizard tells apart, so the two never differ.
    Dim rng As Range
    Set rng = modFinance.NamedRangeOrNothing(NR_CHANGE_LIST)
    If rng Is Nothing Then
        Debug.Print "WriteAnswerLists: " & NR_CHANGE_LIST & " not found; the What Changed? answers were not written."
    Else
        rng.Cells(1, 1).Value = ANS_RATE
        rng.Cells(2, 1).Value = ANS_OVER
    End If
    Set rng = modFinance.NamedRangeOrNothing(NR_BASIS_LIST)
    If rng Is Nothing Then
        Debug.Print "WriteAnswerLists: " & NR_BASIS_LIST & " not found; the bases were not written."
    Else
        rng.Cells(1, 1).Value = BASIS_PAPERS
        rng.Cells(2, 1).Value = BASIS_STATEMENT
    End If
End Sub

Private Sub FillFromOriginalTerms(ws As Worksheet, ByVal accountID As String)
    ' The loan papers' figures the loan's record holds: its original loan
    ' amount, total number of payments and first payment due date, each
    ' left blank when none is saved.
    Dim firstPay As Variant
    ws.Range(NR_LOAN_AMOUNT).Value = PositiveOrBlank(GetLoanTableValue(accountID, "OriginalAmount"))
    ws.Range(NR_TERM_PAYMENTS).Value = PositiveOrBlank(GetLoanTableValue(accountID, "TermMonths"))
    firstPay = GetLoanTableValueVariant(accountID, "FirstPaymentDate")
    If IsDate(firstPay) Then
        ws.Range(NR_START_DATE).Value = CDate(firstPay)
    Else
        ws.Range(NR_START_DATE).Value = ""
    End If
End Sub

Private Function PrefillPapers(ws As Worksheet, ByVal accountID As String) As String
    ' Recalculate from the loan papers: the first payment due date, the
    ' original loan amount and the total number of payments come from the
    ' loan's saved original terms (one not saved is left blank), and the
    ' Next Payment Due Date is the loan's next payment. Returns the line
    ' under the questions, naming what was filled in.
    Dim acctName As String, s As String, nDue As Variant
    Dim haveParts As Collection, missParts As Collection

    FillFromOriginalTerms ws, accountID
    nDue = NextPaymentDue(accountID)
    If IsDate(nDue) Then
        ws.Range(NR_NEXT_DUE).Value = CDate(nDue)
    Else
        ws.Range(NR_NEXT_DUE).Value = ""
    End If
    acctName = modFinance.GetAccountName(accountID)

    Set haveParts = New Collection
    Set missParts = New Collection
    If IsDate(ws.Range(NR_START_DATE).Value) Then
        haveParts.Add "first payment due date"
    Else
        missParts.Add "first payment due date"
    End If
    If CStr(Nz(ws.Range(NR_LOAN_AMOUNT).Value, "")) <> "" Then
        haveParts.Add "original loan amount"
    Else
        missParts.Add "original loan amount"
    End If
    If CStr(Nz(ws.Range(NR_TERM_PAYMENTS).Value, "")) <> "" Then
        haveParts.Add "total number of payments"
    Else
        missParts.Add "total number of payments"
    End If

    If haveParts.count = 0 Then
        s = "Enter the first payment due date and the loan's terms from your loan papers, and the Next " & _
            "Payment Due Date:  the next payment you will make."
    Else
        s = "Filled in from " & acctName & "'s saved original terms:  its " & JoinWords(haveParts) & "."
        If missParts.count > 0 Then
            s = s & "  Enter the " & JoinWords(missParts) & " from your loan papers."
        End If
    End If
    PrefillPapers = s & "  The loan's schedule is replaced; its register entries are kept."
End Function

Private Function PrefillStatement(ws As Worksheet, ByVal accountID As String) As String
    ' Recalculate from a statement: the loan's own record stands in for
    ' one, as of today - its next payment due date, its balance now, the
    ' payments left on its schedule from that date and its payment. The
    ' Next Payment Due Date is that same date. Returns the line under the
    ' questions.
    Dim acctName As String, nDue As Variant, bal As Double, rf As Object

    acctName = modFinance.GetAccountName(accountID)
    nDue = NextPaymentDue(accountID)
    If Not IsDate(nDue) Then
        ws.Range(NR_START_DATE).Value = ""
        ws.Range(NR_LOAN_AMOUNT).Value = ""
        ws.Range(NR_TERM_PAYMENTS).Value = ""
        ws.Range(NR_NEXT_DUE).Value = ""
        PrefillStatement = acctName & " has no unpaid payments left on its schedule to start from.  Enter the " & _
            "next due date and principal balance listed on one statement, the loan's terms, and the Next " & _
            "Payment Due Date.  The loan's schedule is replaced; its register entries are kept."
        Exit Function
    End If

    bal = modFinance.AsMoney(modFinance.GetAccountBalance(accountID))
    Set rf = CreateObject("Scripting.Dictionary")
    RowFacts accountID, CDate(nDue), rf
    ws.Range(NR_START_DATE).Value = CDate(nDue)
    ws.Range(NR_NEXT_DUE).Value = CDate(nDue)
    ws.Range(NR_LOAN_AMOUNT).Value = PositiveOrBlank(bal)
    ws.Range(NR_TERM_PAYMENTS).Value = PositiveOrBlank(CDbl(rf("RowsFrom")))
    ws.Range(NR_PI_PAYMENT).Value = PositiveOrBlank(GetLoanTableValue(accountID, "MonthlyPayment"))
    PrefillStatement = "Filled in from " & acctName & "'s record as of today:  its next payment due date (" & _
        MsgDate(nDue) & "), its principal balance now (" & modFinance.FormatMoney(bal) & "), its number of " & _
        "payments remaining and its payment.  Enter an actual statement's figures instead if you prefer.  " & _
        "The loan's schedule is replaced; its register entries are kept."
End Function

Private Function PrefillRateChange(ws As Worksheet, ByVal accountID As String) As String
    ' A change of rate, payment or escrow: the First Payment Due at the New
    ' Amount starts at the loan's first unpaid payment, the balance before
    ' it and the payments left come from its schedule (FillRateFields), and
    ' the rate and payment start at the loan's own. Returns the line under
    ' the questions.
    Dim nextPay As Object

    Set nextPay = modAmortization.GetNextAmortizationPayment(accountID)
    If nextPay Is Nothing Then
        Debug.Print "PrefillRateChange: no unpaid rows for " & accountID
        ws.Range(NR_START_DATE).Value = ""
        ws.Range(NR_LOAN_AMOUNT).Value = ""
        ws.Range(NR_TERM_PAYMENTS).Value = ""
        PrefillRateChange = "This loan has no unpaid payments left on its schedule to change.  If it is not " & _
            "paid off, choose '" & ANS_OVER & "' for What Changed? instead."
        Exit Function
    End If
    If IsDate(nextPay("ScheduledDate")) Then
        ws.Range(NR_START_DATE).Value = CDate(nextPay("ScheduledDate"))
    Else
        ws.Range(NR_START_DATE).Value = ""
    End If
    ws.Range(NR_ANNUAL_RATE).Value = GetLoanTableValue(accountID, "InterestRate")
    ws.Range(NR_PI_PAYMENT).Value = PositiveOrBlank(GetLoanTableValue(accountID, "MonthlyPayment"))
    FillRateFields ws, accountID
    PrefillRateChange = "From the lender's notice:  enter the due date of the first payment at the new amount, " & _
        "then the new interest rate or payment below and any escrow changes in section B.  Changing escrow " & _
        "changes the total payment, not the principal and interest.  Payments due before that date keep their " & _
        "amounts; paid payments never change."
End Function

Private Sub FillRateFields(ws As Worksheet, ByVal accountID As String)
    ' For a change of rate, payment or escrow: the balance before the
    ' payment due on the First Payment Due at the New Amount, and how many
    ' payments are left from it, come from the loan's schedule. A date that
    ' is not one of its unpaid payments' due dates empties both and says
    ' why on the status line.
    Dim effV As Variant, rf As Object, msg As String

    effV = ws.Range(NR_START_DATE).Value
    msg = ""
    Set rf = CreateObject("Scripting.Dictionary")
    If IsDate(effV) Then msg = RateDateRefused(ws, accountID, CDate(effV), rf)
    If Not IsDate(effV) Or msg <> "" Then
        ws.Range(NR_LOAN_AMOUNT).Value = ""
        ws.Range(NR_TERM_PAYMENTS).Value = ""
        If msg <> "" Then
            ShowStatus ws, msg, True
        Else
            ClearDateProblem ws, accountID
        End If
        Exit Sub
    End If
    ws.Range(NR_LOAN_AMOUNT).Value = rf("BeginBal")
    ws.Range(NR_TERM_PAYMENTS).Value = rf("RowsFrom")
    ClearDateProblem ws, accountID
End Sub

Private Function RateDateRefused(ws As Worksheet, ByVal accountID As String, ByVal effDate As Date, _
                                 rf As Object) As String
    ' Why a date cannot be the First Payment Due at the New Amount, or ""
    ' when it can: it must be the due date of one of the loan's unpaid
    ' payments (paid payments never change). rf is filled by RowFacts.
    Dim acctName As String
    RateDateRefused = ""
    acctName = modFinance.GetAccountName(accountID)
    If Not RowFacts(accountID, effDate, rf) Then
        RateDateRefused = acctName & " has no payment schedule to change."
        Exit Function
    End If
    If Not IsDate(rf("FirstUnpaid")) Then
        RateDateRefused = acctName & " has no unpaid payments left on its schedule to change."
        Exit Function
    End If
    If effDate < CDate(rf("FirstUnpaid")) Then
        RateDateRefused = "The " & FieldLabel(ws, "Start") & " (" & MsgDate(effDate) & ") is before " & _
            acctName & "'s first unpaid payment, due " & MsgDate(rf("FirstUnpaid")) & ".  Paid payments never change."
        Exit Function
    End If
    If Not rf("Found") Then
        If IsDate(rf("After")) Then
            RateDateRefused = "The " & FieldLabel(ws, "Start") & " (" & MsgDate(effDate) & ") is not one of " & _
                acctName & "'s payment due dates:  the nearest are " & MsgDate(rf("Before")) & " and " & _
                MsgDate(rf("After")) & "."
        Else
            RateDateRefused = "The " & FieldLabel(ws, "Start") & " (" & MsgDate(effDate) & ") is after " & _
                acctName & "'s last payment, due " & MsgDate(rf("Before")) & "."
        End If
    End If
End Function

Private Function RowFacts(ByVal accountID As String, ByVal onDate As Date, rf As Object) As Boolean
    ' The loan's schedule around one date, projection rows left out: Found
    ' (a row is due on onDate), BeginBal and IsPaid (that row's), RowsFrom
    ' (how many rows are due on or after onDate), PaidBefore (how many paid
    ' rows are due before it), Before (the latest due date before onDate),
    ' After (the first due date after it), FirstUnpaid (the earliest unpaid
    ' row's due date) and LastPaid (the latest paid row's); Before, After,
    ' FirstUnpaid and LastPaid are Empty when there is none. False when the
    ' loan has no rows. The schedule is read in one block.
    Dim tbl As ListObject, vals As Variant, r As Long, dt As Date, hasRows As Boolean
    Dim colAcct As Long, colDue As Long, colBegin As Long, colPaid As Long, colProj As Long

    RowFacts = False
    rf.RemoveAll
    rf("Found") = False
    rf("BeginBal") = 0
    rf("IsPaid") = False
    rf("RowsFrom") = 0
    rf("PaidBefore") = 0
    rf("Before") = Empty
    rf("After") = Empty
    rf("FirstUnpaid") = Empty
    rf("LastPaid") = Empty
    Set tbl = modFinance.GetTable(modFinance.TBL_AMORTIZATION)
    If tbl Is Nothing Then
        Debug.Print "RowFacts: the amortization table was not found; " & accountID & " read as having no rows."
        Exit Function
    End If
    colAcct = modFinance.TableColumnNumber(tbl, "AccountID")
    colDue = modFinance.TableColumnNumber(tbl, "ScheduledDate")
    colBegin = modFinance.TableColumnNumber(tbl, "BeginningBalance")
    colPaid = modFinance.TableColumnNumber(tbl, "IsPaid")
    colProj = modFinance.TableColumnNumber(tbl, "IsProjection")
    If colAcct = 0 Or colDue = 0 Or colBegin = 0 Or colPaid = 0 Or colProj = 0 Then
        Debug.Print "RowFacts: a schedule column is missing; " & accountID & " read as having no rows."
        Exit Function
    End If
    vals = modFinance.ReadTableBody(tbl)
    If Not IsArray(vals) Then Exit Function

    hasRows = False
    For r = 1 To UBound(vals, 1)
        If modFinance.CellKey(vals(r, colAcct)) = accountID Then
            If Not modFinance.IsYesOrTrue(vals(r, colProj)) And IsDate(vals(r, colDue)) Then
                hasRows = True
                dt = Int(CDate(vals(r, colDue)))
                If dt = onDate Then
                    rf("Found") = True
                    rf("BeginBal") = modFinance.AsMoney(CDbl(Nz(vals(r, colBegin), 0)))
                    rf("IsPaid") = modFinance.IsYesOrTrue(vals(r, colPaid))
                End If
                If dt >= onDate Then rf("RowsFrom") = CLng(rf("RowsFrom")) + 1
                If dt < onDate Then
                    If IsEmpty(rf("Before")) Then
                        rf("Before") = dt
                    ElseIf dt > CDate(rf("Before")) Then
                        rf("Before") = dt
                    End If
                ElseIf dt > onDate Then
                    If IsEmpty(rf("After")) Then
                        rf("After") = dt
                    ElseIf dt < CDate(rf("After")) Then
                        rf("After") = dt
                    End If
                End If
                If Not modFinance.IsYesOrTrue(vals(r, colPaid)) Then
                    If IsEmpty(rf("FirstUnpaid")) Then
                        rf("FirstUnpaid") = dt
                    ElseIf dt < CDate(rf("FirstUnpaid")) Then
                        rf("FirstUnpaid") = dt
                    End If
                Else
                    If dt < onDate Then rf("PaidBefore") = CLng(rf("PaidBefore")) + 1
                    If IsEmpty(rf("LastPaid")) Then
                        rf("LastPaid") = dt
                    ElseIf dt > CDate(rf("LastPaid")) Then
                        rf("LastPaid") = dt
                    End If
                End If
            End If
        End If
    Next r
    RowFacts = hasRows
End Function

Private Function NextPaymentDue(ByVal accountID As String) As Variant
    ' The loan's next payment due date: its scheduled payment's on Schedule
    ' & Pay Bills, or its first unpaid schedule row's when it has no
    ' scheduled payment; Empty when it has neither.
    Dim v As Variant, nextPay As Object
    NextPaymentDue = Empty
    v = LoanSeriesNextDue(accountID)
    If IsDate(v) Then
        NextPaymentDue = CDate(v)
        Exit Function
    End If
    Set nextPay = modAmortization.GetNextAmortizationPayment(accountID)
    If nextPay Is Nothing Then Exit Function
    If IsDate(nextPay("ScheduledDate")) Then NextPaymentDue = CDate(nextPay("ScheduledDate"))
End Function

Private Function JoinWords(parts As Collection) As String
    ' "a", "a and b", "a, b and c".
    Dim i As Long, s As String
    s = ""
    For i = 1 To parts.count
        If i = 1 Then
            s = CStr(parts(i))
        ElseIf i = parts.count Then
            s = s & " and " & CStr(parts(i))
        Else
            s = s & ", " & CStr(parts(i))
        End If
    Next i
    JoinWords = s
End Function

Private Function ChoiceText(ws As Worksheet, ByVal accountID As String, ByVal kind As String) As String
    ' The words of one completed-payment choice, naming the loan and the
    ' account in the Pay Bill From field.
    Dim loanName As String, payName As String
    loanName = modFinance.GetAccountName(accountID)
    payName = Trim(CStr(Nz(ws.Range(NR_PAY_FROM).Value, "")))
    If payName = "" Then payName = "the Pay Bill From account"
    Select Case kind
        Case CC_ENTER
            ChoiceText = "Enter completed payment transactions in the register now, paid from " & payName
        Case CC_ALREADY
            ChoiceText = "Completed payment transactions are already in " & loanName & "'s register"
        Case CC_AFTER
            ChoiceText = "Start tracking " & loanName & " after the last completed payment transaction"
        Case Else
            ChoiceText = ""
    End Select
End Function

Private Sub WriteChoiceList(ws As Worksheet, ByVal accountID As String)
    ' The three completed-payment choices the dropdown offers.
    Dim rng As Range
    Set rng = modFinance.NamedRangeOrNothing(NR_CHOICE_LIST)
    If rng Is Nothing Then
        Debug.Print "WriteChoiceList: " & NR_CHOICE_LIST & " not found; the choices were not written."
        Exit Sub
    End If
    rng.Cells(1, 1).Value = ChoiceText(ws, accountID, CC_ENTER)
    rng.Cells(2, 1).Value = ChoiceText(ws, accountID, CC_ALREADY)
    rng.Cells(3, 1).Value = ChoiceText(ws, accountID, CC_AFTER)
End Sub

Private Function CompletedChoiceKind(ws As Worksheet) As String
    ' Which completed-payment choice the dropdown holds: CC_ENTER,
    ' CC_ALREADY, CC_AFTER, or "" when none is chosen. The choices are
    ' told apart by the words before the account names.
    Dim v As String
    v = Trim(CStr(Nz(ws.Range(NR_COMPLETED_CHOICE).Value, "")))
    If v Like "Enter completed payment transactions in the register now*" Then
        CompletedChoiceKind = CC_ENTER
    ElseIf v Like "Completed payment transactions are already in *" Then
        CompletedChoiceKind = CC_ALREADY
    ElseIf v Like "Start tracking * after the last completed payment transaction" Then
        CompletedChoiceKind = CC_AFTER
    Else
        CompletedChoiceKind = ""
    End If
End Function

Private Sub ShowFormRows(ws As Worksheet, ByVal show As Boolean)
    ' Hides, or shows again, every row of the form below the line under the
    ' questions, from the first date field down to the Generate button.
    ' Showing them again leaves the rows each answer hides to
    ' LW_OnCalcModeChange and the balloon and completed-payment rows to
    ' their own helpers. Assumes the sheet is unprotected.
    Dim firstRow As Long, lastRow As Long, btnRow As Long

    firstRow = ws.Range(NR_START_DATE).row
    lastRow = ws.Range(NR_AUTO_PAY).row
    btnRow = 0
    On Error Resume Next
    btnRow = ws.Shapes(BTN_GENERATE).BottomRightCell.row
    If Err.Number <> 0 Then
        Debug.Print "ShowFormRows: the Generate button was not found; rows through AutoPay are used."
        btnRow = 0
    End If
    Err.Clear
    On Error GoTo 0
    If btnRow > lastRow Then lastRow = btnRow

    ws.Range(ws.Rows(firstRow), ws.Rows(lastRow)).Hidden = Not show
    If Not show Then ws.Range(NR_CALC_MODE_LABEL).EntireRow.Hidden = False
End Sub

Private Sub RefreshCompletedRow(ws As Worksheet, ByVal accountID As String)
    ' For Yes and for Recalculate: counts the payments due before the Next
    ' Payment Due Date, from the first date field on, and says in the note
    ' above the completed-payment row what Generate will do with them.
    ' Those before the Tracking Start Date show on the schedule as paid;
    ' those on or after it are completed payment transactions, and the row
    ' under the note asks what to do with them. The note shows only when it
    ' has something to say, and the row only when there are such payments;
    ' a date problem is said on the status line instead. Both are hidden
    ' for the other answers. Assumes the sheet is unprotected.
    Dim choiceCell As Range, noteCell As Range, facts As Object
    Dim msg As String, kind As String, note As String, acctName As String
    Dim startPhrase As String, wMode As String, them As String
    Dim n As Long, hist As Long

    Set choiceCell = ws.Range(NR_COMPLETED_CHOICE)
    Set noteCell = ws.Range(NR_COMPLETED_NOTE)
    wMode = WizardMode(ws)
    If wMode <> WM_PAPERS And wMode <> WM_STATEMENT Then
        noteCell.Value = ""
        HideFieldRows ws, NR_COMPLETED_NOTE, True
        HideFieldRows ws, NR_COMPLETED_CHOICE, True
        Exit Sub
    End If

    ' The choices name the paying account, so they follow the Pay Bill
    ' From field; a choice already made is kept.
    kind = CompletedChoiceKind(ws)
    WriteChoiceList ws, accountID
    If kind <> "" Then choiceCell.Value = ChoiceText(ws, accountID, kind)

    Set facts = CreateObject("Scripting.Dictionary")
    msg = SetupFacts(ws, accountID, facts, False)
    If msg <> "" Then
        noteCell.Value = ""
        HideFieldRows ws, NR_COMPLETED_NOTE, True
        HideFieldRows ws, NR_COMPLETED_CHOICE, True
        ' A date not filled in yet is only waited for; the line under the
        ' questions already asks for it
        If facts.Exists("Incomplete") Then
            ClearDateProblem ws, accountID
        Else
            ShowStatus ws, msg, True
        End If
        Exit Sub
    End If
    ClearDateProblem ws, accountID

    acctName = modFinance.GetAccountName(accountID)
    n = CLng(facts("CompletedCount"))
    hist = CLng(facts("HistoryRows"))
    If n = 1 Then
        them = "it"
    Else
        them = "them"
    End If
    If wMode = WM_STATEMENT Then
        startPhrase = "The statement's next due date"
    Else
        startPhrase = "The first payment due date"
    End If

    note = ""
    If facts("TrackMoved") = "GAP" Then
        note = startPhrase & " (" & MsgDate(facts("FirstRow")) & ") is after " & acctName & "'s Tracking " & _
               "Start Date (" & MsgDate(facts("TrackStart")) & "), with nothing in its register between them, " & _
               "so Generate makes " & MsgDate(facts("FirstRow")) & " its Tracking Start Date.  "
    End If
    If hist > 0 Then
        note = note & modFinance.CountText(hist, "payment before the Tracking Start Date shows", _
               "payments before the Tracking Start Date show") & " on the schedule as paid, with nothing entered.  "
    End If
    If n > 0 Then
        If facts("TrackMoved") = "GAP" Then
            note = note & modFinance.CountText(n, "payment is", "payments are") & " due before the Next Payment " & _
                   "Due Date " & DateRangeText(facts("CompletedFirst"), facts("CompletedLast")) & _
                   ":  choose what to do with " & them & "."
        ElseIf hist > 0 Then
            note = note & "The next " & modFinance.CountText(n, "payment", "payments") & " " & _
                   DateRangeText(facts("CompletedFirst"), facts("CompletedLast")) & IIf(n = 1, " falls", " fall") & _
                   " on or after the Tracking Start Date, so " & IIf(n = 1, "it belongs", "they belong") & _
                   " in the Account Register:  choose what to do with " & them & "."
        Else
            note = note & modFinance.CountText(n, "payment is", "payments are") & " due before the Next Payment " & _
                   "Due Date " & DateRangeText(facts("CompletedFirst"), facts("CompletedLast")) & ".  " & _
                   IIf(n = 1, "It falls", "They fall") & " on or after " & acctName & "'s Tracking Start Date (" & _
                   MsgDate(facts("TrackStart")) & "), so " & IIf(n = 1, "it belongs", "they belong") & _
                   " in the Account Register:  choose what to do with " & them & "."
        End If
    End If
    note = Trim(note)
    noteCell.Value = note
    HideFieldRows ws, NR_COMPLETED_NOTE, (note = "")

    If n = 0 Then
        choiceCell.Value = ""
        HideFieldRows ws, NR_COMPLETED_CHOICE, True
    Else
        choiceCell.Cells(1, 1).Offset(0, -1).Value = _
            modFinance.CountText(n, "Completed Payment Transaction", "Completed Payment Transactions") & _
            " " & DateRangeText(facts("CompletedFirst"), facts("CompletedLast")) & ":"
        HideFieldRows ws, NR_COMPLETED_CHOICE, False
    End If
End Sub

' ------------------------------------------------------------
' SetupFacts - works out from the form what Generate builds for No, Yes
' and Recalculate: the schedule's first row (the first date field), how
' many rows it has, which of them are marked paid, the date the Opening
' Balance is taken from, and what happens to the completed payment
' transactions on or after the Tracking Start Date. Returns "" with facts
' filled in, or the message that says what to fix (facts("Incomplete")
' is set when a needed date is simply not filled in yet). forGenerate
' adds the checks only Generate needs: a choice for the completed
' payments, and the checks that choice must pass.
' Keys: Mode, Frequency, TrackStart, TrackFrom, TrackMoved ("", "GAP" or
' "AFTER"), FirstRow, NextDue, Anchor, Term, LastRow, CompletedAll,
' HistoryRows, CompletedCount, CompletedFirst, CompletedLast, Choice,
' PaidRows, SeriesStart, OpeningFrom.
' ------------------------------------------------------------
Private Function SetupFacts(ws As Worksheet, ByVal accountID As String, facts As Object, _
                            ByVal forGenerate As Boolean) As String
    Dim wMode As String, freq As String, acctName As String, msg As String, kind As String
    Dim trackV As Variant, startV As Variant, nDueV As Variant
    Dim t As Date, nDue As Date, firstRow As Date, lastDone As Date, winStart As Date, rowDue As Date
    Dim steps As Long, hist As Long, term As Long, k As Long, cnt As Long
    Dim payFromID As String, fromTrack As Boolean, rf As Object

    ' One more key: KeptRows, the loan's paid rows due before the first
    ' row, which Generate keeps as they are.
    SetupFacts = ""
    facts.RemoveAll
    wMode = WizardMode(ws)
    acctName = modFinance.GetAccountName(accountID)
    freq = CStr(Nz(ws.Range(NR_PAYMENT_FREQ).Value, "Monthly"))
    If freq = "" Then freq = "Monthly"
    facts("Mode") = wMode
    facts("Frequency") = freq
    facts("TrackMoved") = ""
    facts("Choice") = ""
    facts("CompletedAll") = 0
    facts("HistoryRows") = 0
    facts("CompletedCount") = 0
    facts("PaidRows") = 0
    facts("KeptRows") = 0

    trackV = TrackingStartDate(accountID)
    If Not IsDate(trackV) Then
        SetupFacts = acctName & " has no Tracking Start Date.  Enter one in Account Manager first."
        Exit Function
    End If
    t = CDate(trackV)
    facts("TrackStart") = t
    facts("TrackFrom") = t

    ' The schedule's first row is due on the first date field: the loan's
    ' first payment, or the payment a statement lists next (its principal
    ' balance is the balance before that payment). Its rows fall on that
    ' date's day of the month.
    startV = ws.Range(NR_START_DATE).Value
    If Not IsDate(startV) Then
        facts("Incomplete") = True
        SetupFacts = "Enter the " & FieldLabel(ws, "Start") & "."
        Exit Function
    End If
    firstRow = CDate(startV)
    If BoxNumberOrZero(ws, NR_TERM_PAYMENTS) > 1200 Then
        SetupFacts = FieldLabel(ws, "Term") & " can't be more than 1,200."
        Exit Function
    End If
    term = CLng(BoxNumberOrZero(ws, NR_TERM_PAYMENTS))
    facts("FirstRow") = firstRow
    facts("Anchor") = 0
    facts("Term") = term
    If term > 0 Then facts("LastRow") = ScheduleRowDate(firstRow, term, freq, 0)

    ' ---- No: the schedule starts with the first payment ----
    If wMode = WM_NEW Then
        If firstRow < t Then
            SetupFacts = acctName & "'s First Payment Due Date (" & MsgDate(firstRow) & ") is before its " & _
                "Tracking Start Date (" & MsgDate(t) & ").  Change the Tracking Start Date in Account " & _
                "Manager, or answer Yes to 'Have you made any payments on this loan yet?' if payments " & _
                "have been made."
            Exit Function
        End If
        facts("NextDue") = firstRow
        facts("SeriesStart") = firstRow
        facts("OpeningFrom") = t
        Exit Function
    End If

    ' ---- Yes or Recalculate: the due dates before the Next Payment Due
    ' Date are payments already made ----
    nDueV = ws.Range(NR_NEXT_DUE).Value
    If Not IsDate(nDueV) Then
        facts("Incomplete") = True
        SetupFacts = "Enter the Next Payment Due Date."
        Exit Function
    End If
    nDue = CDate(nDueV)
    If nDue < firstRow Then
        SetupFacts = "The Next Payment Due Date (" & MsgDate(nDue) & ") is before the " & _
                     FieldLabel(ws, "Start") & " (" & MsgDate(firstRow) & ")."
        Exit Function
    End If
    steps = 0
    If nDue > firstRow Then steps = RowsThrough(firstRow, nDue - 1, freq, 0)
    If ScheduleRowDate(firstRow, steps + 1, freq, 0) <> nDue Then
        SetupFacts = "The Next Payment Due Date (" & MsgDate(nDue) & ") is not one of this loan's due dates " & _
            "counted from the " & FieldLabel(ws, "Start") & " (" & MsgDate(firstRow) & "):  the nearest are " & _
            MsgDate(ScheduleRowDate(firstRow, steps, freq, 0)) & " and " & _
            MsgDate(ScheduleRowDate(firstRow, steps + 1, freq, 0)) & "."
        Exit Function
    End If
    If term > 0 And steps >= term Then
        SetupFacts = "The Next Payment Due Date (" & MsgDate(nDue) & ") is after the loan's last payment, due " & _
                     MsgDate(facts("LastRow")) & "."
        Exit Function
    End If

    ' A loan that has a schedule (Recalculate): a rebuild cannot un-make a
    ' payment already paid, so the Next Payment Due Date comes after the
    ' latest one; the paid payments due before the new schedule's first row
    ' are kept as they are.
    Set rf = CreateObject("Scripting.Dictionary")
    If RowFacts(accountID, firstRow, rf) Then
        If IsDate(rf("LastPaid")) Then
            If nDue <= CDate(rf("LastPaid")) Then
                SetupFacts = acctName & "'s payment due " & MsgDate(rf("LastPaid")) & " is already paid.  The " & _
                             "Next Payment Due Date must be after it."
                Exit Function
            End If
        End If
        facts("KeptRows") = CLng(rf("PaidBefore"))
    End If
    If t > nDue Then
        If modAmortization.HasAmortizationSchedule(accountID) Then
            ' Account Manager keeps the Tracking Start Date of a loan with a
            ' payment schedule as it is, so the date to change is this one
            SetupFacts = "Choose a Next Payment Due Date on or after " & acctName & "'s Tracking Start " & _
                         "Date (" & MsgDate(t) & ")."
        Else
            SetupFacts = acctName & "'s Tracking Start Date (" & MsgDate(t) & ") is after the Next Payment " & _
                         "Due Date (" & MsgDate(nDue) & ").  Change the Tracking Start Date in Account " & _
                         "Manager to " & MsgDate(nDue) & " or earlier."
        End If
        Exit Function
    End If
    facts("NextDue") = nDue
    facts("CompletedAll") = steps
    facts("PaidRows") = steps
    facts("SeriesStart") = nDue

    ' The schedule's first balance is what the loan owes from the payment
    ' before its first row on: from the loan's start for the loan papers,
    ' from the day after the previous due date for a statement. When that
    ' reaches back to the Tracking Start Date, the Opening Balance is what
    ' the schedule owes on that date. A statement whose previous due date
    ' is on or after the Tracking Start Date leaves payments in between: with
    ' nothing in the loan's register from that date up to the statement's
    ' next due date they cannot be worked out, so tracking starts from that
    ' due date instead; with register entries between, those entries are
    ' taken as the payments made, and the Opening Balance is set so the
    ' balance comes out at the schedule's on the Next Payment Due Date.
    fromTrack = True
    If firstRow > t And wMode = WM_STATEMENT Then
        fromTrack = (PrevDueDate(firstRow, freq) < t)
    End If
    If Not fromTrack Then
        If EntriesBetween(accountID, t, firstRow) = 0 Then
            facts("TrackMoved") = "GAP"
            facts("TrackFrom") = firstRow
            t = firstRow
            fromTrack = True
        End If
    End If
    If fromTrack Then
        facts("OpeningFrom") = t
    Else
        facts("OpeningFrom") = nDue
    End If

    ' Payments before the Tracking Start Date are history; the rest are
    ' completed payment transactions, which belong in the register. The
    ' due dates are stepped as ScheduleRowDate steps them.
    hist = 0
    rowDue = firstRow
    For k = 1 To steps
        If rowDue < t Then
            hist = k
        Else
            Exit For
        End If
        rowDue = modFinance.CalculateNextDueDate(rowDue, freq, Day(firstRow))
    Next k
    facts("HistoryRows") = hist
    facts("CompletedCount") = steps - hist
    If steps - hist = 0 Then Exit Function
    facts("CompletedFirst") = ScheduleRowDate(firstRow, hist + 1, freq, 0)
    ' The register period the completed payments fall in: from the Tracking
    ' Start Date, or, when the statement's balance is later than that date,
    ' from the statement's next due date (entries before then are in its
    ' balance)
    If fromTrack Then
        winStart = t
    Else
        winStart = firstRow
    End If
    lastDone = ScheduleRowDate(firstRow, steps, freq, 0)
    facts("CompletedLast") = lastDone
    If Not forGenerate Then Exit Function

    kind = CompletedChoiceKind(ws)
    facts("Choice") = kind
    Select Case kind
        Case CC_ENTER
            ' Entered as Schedule & Pay Bills posts them: none may be in the
            ' register already, and neither account may be reconciled or
            ' archived past the first of them.
            If EntriesBetween(accountID, winStart, nDue) > 0 Then
                SetupFacts = acctName & "'s register already has entries between " & MsgDate(winStart) & _
                    " and " & MsgDate(nDue - 1) & ".  Choose '" & ChoiceText(ws, accountID, CC_ALREADY) & "'."
                Exit Function
            End If
            payFromID = GetAccountIDByName(Trim(CStr(Nz(ws.Range(NR_PAY_FROM).Value, ""))))
            msg = EntryDateRefused(payFromID, CDate(facts("CompletedFirst")))
            If msg = "" Then msg = EntryDateRefused(accountID, CDate(facts("CompletedFirst")))
            If msg <> "" Then
                SetupFacts = msg
                Exit Function
            End If
            If SeriesHasOneTimeChange(accountID) Then
                SetupFacts = acctName & "'s scheduled payment has a one-time change waiting in Schedule & " & _
                    "Pay Bills.  Remove it there first, or choose another option for the completed " & _
                    "payment transactions."
                Exit Function
            End If
            facts("PaidRows") = hist
            facts("SeriesStart") = facts("CompletedFirst")
            ' The Opening Balance is taken from the start of that period;
            ' the entries posted now carry the balance on from there
            facts("OpeningFrom") = winStart

        Case CC_ALREADY
            If EntriesBetween(accountID, winStart, nDue) = 0 Then
                SetupFacts = acctName & "'s register has no entries between " & MsgDate(winStart) & " and " & _
                    MsgDate(nDue - 1) & ".  Choose '" & ChoiceText(ws, accountID, CC_ENTER) & "' or '" & _
                    ChoiceText(ws, accountID, CC_AFTER) & "'."
                Exit Function
            End If
            facts("OpeningFrom") = nDue

        Case CC_AFTER
            ' Tracking starts the day after the last one, which is history
            ' then like the payments before it.
            LoanRegisterTotal accountID, lastDone + 1, cnt
            If cnt > 0 Then
                SetupFacts = acctName & "'s register has entries dated on or before " & MsgDate(lastDone) & _
                    ".  Choose '" & ChoiceText(ws, accountID, CC_ALREADY) & "'."
                Exit Function
            End If
            facts("TrackMoved") = "AFTER"
            facts("TrackFrom") = lastDone + 1
            facts("OpeningFrom") = lastDone + 1

        Case Else
            SetupFacts = "Choose what to do with the " & modFinance.CountText(steps - hist, _
                "Completed Payment Transaction", "Completed Payment Transactions") & ", in the field " & _
                "beside " & IIf(steps - hist = 1, "it", "them") & "."
    End Select
End Function

Private Function ScheduleRowDate(ByVal firstRow As Date, ByVal n As Long, ByVal frequency As String, _
                         ByVal rowAnchor As Long) As Date
    ' The date of a schedule's nth row (1 = firstRow), stepped as the
    ' amortization engine steps them: on rowAnchor's day of the month, or
    ' firstRow's when rowAnchor is 0.
    Dim d As Date, stepsLeft As Long
    If rowAnchor < 1 Or rowAnchor > 31 Then rowAnchor = Day(firstRow)
    d = firstRow
    stepsLeft = n - 1
    Do While stepsLeft > 0
        d = modFinance.CalculateNextDueDate(d, frequency, rowAnchor)
        stepsLeft = stepsLeft - 1
    Loop
    ScheduleRowDate = d
End Function

Private Function PrevDueDate(ByVal dueDate As Date, ByVal frequency As String) As Date
    ' The due date one payment before dueDate, stepped back as the
    ' schedule's rows step forward: on dueDate's day of the month (a
    ' shorter month's last day when that day does not exist), or the
    ' frequency's number of days earlier.
    Dim stepKind As String, stepCount As Long, perYear As Double
    modFinance.FrequencyRule frequency, stepKind, stepCount, perYear
    If stepKind = "Days" Then
        PrevDueDate = dueDate - stepCount
    Else
        If stepKind <> "Months" Then stepCount = 1
        PrevDueDate = modFinance.AnchoredMonthDate(Year(dueDate), Month(dueDate) - stepCount, Day(dueDate))
    End If
End Function

Private Function RowsThrough(ByVal firstRow As Date, ByVal lastDate As Date, ByVal frequency As String, _
                             ByVal rowAnchor As Long) As Long
    ' How many of a schedule's rows, stepped from firstRow as ScheduleRowDate
    ' steps them, fall on or before lastDate (0 when firstRow is after it).
    Dim d As Date, nextD As Date, n As Long
    RowsThrough = 0
    If firstRow > lastDate Then Exit Function
    If rowAnchor < 1 Or rowAnchor > 31 Then rowAnchor = Day(firstRow)
    d = firstRow
    n = 1
    Do While n < 2400
        nextD = modFinance.CalculateNextDueDate(d, frequency, rowAnchor)
        If nextD > lastDate Or nextD <= d Then Exit Do
        d = nextD
        n = n + 1
    Loop
    RowsThrough = n
End Function

Private Function TrackingStartDate(ByVal accountID As String) As Variant
    ' The account's Tracking Start Date (tbl_Accounts OpeningDate), or
    ' Empty when it has none.
    Dim tbl As ListObject, r As Long, v As Variant
    TrackingStartDate = Empty
    Set tbl = modFinance.GetTable(modFinance.TBL_ACCOUNTS)
    If tbl Is Nothing Then Exit Function
    r = modFinance.FindTableRow(tbl, "AccountID", accountID)
    If r = 0 Then Exit Function
    v = tbl.DataBodyRange.Cells(r, tbl.ListColumns("OpeningDate").Index).Value
    If IsDate(v) Then TrackingStartDate = CDate(v)
End Function

Private Sub SetTrackingStartDate(ByVal accountID As String, ByVal newDate As Date)
    ' Moves the account's Tracking Start Date (tbl_Accounts OpeningDate).
    Dim tbl As ListObject, r As Long
    Set tbl = modFinance.GetTable(modFinance.TBL_ACCOUNTS)
    If tbl Is Nothing Then
        Debug.Print "SetTrackingStartDate: tbl_Accounts not found; " & accountID & "'s date not moved."
        Exit Sub
    End If
    r = modFinance.FindTableRow(tbl, "AccountID", accountID)
    If r = 0 Then
        Debug.Print "SetTrackingStartDate: " & accountID & " not found; date not moved."
        Exit Sub
    End If
    tbl.DataBodyRange.Cells(r, tbl.ListColumns("OpeningDate").Index).Value = newDate
End Sub

Private Function EntriesBetween(ByVal accountID As String, ByVal fromDate As Date, _
                                ByVal beforeDate As Date) As Long
    ' How many of the loan's register entries are dated on or after
    ' fromDate and before beforeDate (a split counts once).
    Dim nBefore As Long, nFrom As Long
    LoanRegisterTotal accountID, beforeDate, nBefore
    LoanRegisterTotal accountID, fromDate, nFrom
    EntriesBetween = nBefore - nFrom
End Function

Private Function ReconciledThrough(ByVal accountID As String) As Variant
    ' The latest statement date among the account's completed
    ' reconciliations, or Empty when it has none.
    Dim tbl As ListObject, ids As Variant, dates As Variant, done As Variant
    Dim r As Long, best As Variant
    ReconciledThrough = Empty
    Set tbl = modFinance.GetTable(modFinance.TBL_BANK_RECONCIL)
    If tbl Is Nothing Then Exit Function
    ids = modFinance.ReadTableColumn(tbl, "AccountID")
    dates = modFinance.ReadTableColumn(tbl, "StatementDate")
    done = modFinance.ReadTableColumn(tbl, "IsCompleted")
    If Not IsArray(ids) Or Not IsArray(dates) Or Not IsArray(done) Then Exit Function
    best = Empty
    For r = 1 To UBound(ids, 1)
        If modFinance.CellKey(ids(r, 1)) = accountID Then
            If modFinance.IsYesOrTrue(done(r, 1)) And IsDate(dates(r, 1)) Then
                If IsEmpty(best) Then
                    best = CDate(dates(r, 1))
                ElseIf CDate(dates(r, 1)) > CDate(best) Then
                    best = CDate(dates(r, 1))
                End If
            End If
        End If
    Next r
    ReconciledThrough = best
End Function

Private Function EntryDateRefused(ByVal accountID As String, ByVal firstDate As Date) As String
    ' Why entries dated from firstDate on cannot be added to an account's
    ' register, or "" when they can: the account's Tracking Start Date is
    ' after that date (its starting balance already counts them), a
    ' completed reconciliation runs through that date or later, or the date
    ' falls in the period the last Periodic Rollover archived.
    Dim recV As Variant, trackV As Variant, cutoff As Date
    EntryDateRefused = ""
    If accountID = "" Then Exit Function
    trackV = TrackingStartDate(accountID)
    If IsDate(trackV) Then
        If CDate(trackV) > firstDate Then
            EntryDateRefused = modFinance.GetAccountName(accountID) & "'s Tracking Start Date is " & _
                MsgDate(trackV) & ", so payment transactions dated before then can't be entered in its " & _
                "register.  Choose another option for the completed payment transactions."
            Exit Function
        End If
    End If
    recV = ReconciledThrough(accountID)
    If IsDate(recV) Then
        If CDate(recV) >= firstDate Then
            EntryDateRefused = modFinance.GetAccountName(accountID) & " is reconciled through " & _
                MsgDate(recV) & ", so payment transactions dated on or before then can't be entered " & _
                "without changing balances you reconciled.  Choose another option for the completed " & _
                "payment transactions."
            Exit Function
        End If
    End If
    cutoff = modRollover.LastRolloverCutoff(False)
    If cutoff > 0 And cutoff >= firstDate Then
        EntryDateRefused = "Payment transactions dated on or before " & MsgDate(cutoff) & " fall in the " & _
            "period the last Periodic Rollover archived, so they can't be entered.  Choose another " & _
            "option for the completed payment transactions."
    End If
End Function

Private Function LoanSeriesNextDue(ByVal accountID As String) As Variant
    ' The next due date of the loan's scheduled payment on Schedule & Pay
    ' Bills, or Empty when it has none.
    Dim tbl As ListObject, schedID As String, r As Long, v As Variant
    LoanSeriesNextDue = Empty
    Set tbl = modFinance.GetTable(modFinance.TBL_SCHEDULED)
    If tbl Is Nothing Then Exit Function
    schedID = FindExistingLoanScheduleID(tbl, accountID)
    If schedID = "" Then Exit Function
    r = modFinance.FindTableRow(tbl, "ScheduleID", schedID)
    If r = 0 Then Exit Function
    v = tbl.DataBodyRange.Cells(r, tbl.ListColumns("NextDueDate").Index).Value
    If IsDate(v) Then LoanSeriesNextDue = CDate(v)
End Function

Private Function SeriesHasOneTimeChange(ByVal accountID As String) As Boolean
    ' True when the loan's scheduled payment has a one-time change
    ' waiting, which the next post would apply.
    Dim tbl As ListObject, schedID As String, r As Long, c As Long
    SeriesHasOneTimeChange = False
    Set tbl = modFinance.GetTable(modFinance.TBL_SCHEDULED)
    If tbl Is Nothing Then Exit Function
    schedID = FindExistingLoanScheduleID(tbl, accountID)
    If schedID = "" Then Exit Function
    r = modFinance.FindTableRow(tbl, "ScheduleID", schedID)
    c = modFinance.TableColumnNumber(tbl, "NextOnceActive")
    If r = 0 Or c = 0 Then Exit Function
    SeriesHasOneTimeChange = modFinance.IsYesOrTrue(tbl.DataBodyRange.Cells(r, c).Value)
End Function

Private Function PositiveOrBlank(ByVal v As Double) As Variant
    ' A figure for a form field: the number when above zero, otherwise
    ' blank (a record's 0 means nothing was entered).
    If v > 0 Then
        PositiveOrBlank = v
    Else
        PositiveOrBlank = ""
    End If
End Function

Private Function MsgDate(ByVal v As Variant) As String
    ' A date as messages show it (the Windows short date).
    MsgDate = modFinance.FormatDateShort(CDate(v))
End Function

Private Function DateRangeText(ByVal firstD As Variant, ByVal lastD As Variant) As String
    ' One date in brackets, or the first and the last joined by "to".
    If CDate(firstD) = CDate(lastD) Then
        DateRangeText = "(" & MsgDate(firstD) & ")"
    Else
        DateRangeText = "(" & MsgDate(firstD) & " to " & MsgDate(lastD) & ")"
    End If
End Function

' ============================================================
' LW_Calculate - Solve for one blank field
' ============================================================

Private Function WholePayments(ByVal exactCount As Double) As Long
    ' A solved payment count is a whole number of payments. A P&I rounded
    ' to the cent lands the exact count a hair either side of the whole
    ' number the loan was written for, so a count within a hundredth of a
    ' whole number is that number; anything else rounds up to the next
    ' payment (a partial payment is still a payment).
    Dim nearest As Double
    nearest = Round(exactCount, 0)
    If Abs(exactCount - nearest) < 0.01 Then
        WholePayments = CLng(nearest)
    Else
        WholePayments = CLng(Application.WorksheetFunction.RoundUp(exactCount, 0))
    End If
End Function

Public Sub LW_Calculate()
    ' Examines the 4 main loan term fields. Exactly one must be blank.
    ' Solves for the blank field and writes the result.

    Dim ws As Worksheet
    Dim errNum As Long, errDesc As String

    On Error GoTo CalcError
    Set ws = GetWS()

    Dim hasAmount As Boolean, hasRate As Boolean, hasTerm As Boolean
    Dim hasPayment As Boolean
    Dim blankCount As Long
    Dim solveField As String

    Dim loanAmount As Double, annualRate As Double
    Dim termPayments As Long, piPayment As Double
    Dim frequency As String
    Dim balloonStruct As String
    Dim wMode As String

    modFinance.UnprotectSheet ws

    wMode = WizardMode(ws)
    If wMode = "" Or wMode = WM_CHOOSE Then
        ShowStatus ws, QuestionPrompt(ws), True
        modFinance.ReprotectSheet ws
        Exit Sub
    End If

    ' Read values (blank = 0 or empty)
    Dim vAmt As Variant, vRate As Variant, vTerm As Variant
    Dim vPay As Variant

    vAmt = ws.Range(NR_LOAN_AMOUNT).Value
    vRate = ws.Range(NR_ANNUAL_RATE).Value
    vPay = ws.Range(NR_PI_PAYMENT).Value
    frequency = CStr(Nz(ws.Range(NR_PAYMENT_FREQ).Value, "Monthly"))
    If frequency = "" Then frequency = "Monthly"
    balloonStruct = CurrentBalloonStructure(ws)

    If WizardNumbersRefused(ws, True) Then
        modFinance.ReprotectSheet ws
        Exit Sub
    End If

    vTerm = ws.Range(NR_TERM_PAYMENTS).Value

    blankCount = 0
    solveField = ""

    ' Check each field
    If IsEmpty(vAmt) Or CStr(vAmt) = "" Then
        blankCount = blankCount + 1: solveField = "Amount"
    Else
        hasAmount = True: loanAmount = CDbl(vAmt)
    End If

    If IsEmpty(vRate) Or CStr(vRate) = "" Then
        blankCount = blankCount + 1: solveField = "Rate"
    Else
        hasRate = True: annualRate = CDbl(vRate)
    End If

    If IsEmpty(vTerm) Or CStr(vTerm) = "" Then
        blankCount = blankCount + 1: solveField = "Term"
    Else
        hasTerm = True: termPayments = CLng(vTerm)
    End If

    If IsEmpty(vPay) Or CStr(vPay) = "" Then
        blankCount = blankCount + 1: solveField = "Payment"
    Else
        hasPayment = True: piPayment = CDbl(vPay)
    End If

    If blankCount = 0 Then
        ShowStatus ws, "All four fields are filled.  Clear one of them to calculate it.", True
        modFinance.ReprotectSheet ws
        Exit Sub
    End If
    If blankCount > 1 Then
        ShowStatus ws, "Leave exactly ONE of the four fields blank (" & FieldLabel(ws, "Amount") & ", " & _
            FieldLabel(ws, "Rate") & ", " & FieldLabel(ws, "Term") & " or " & FieldLabel(ws, "Payment") & ").", True
        modFinance.ReprotectSheet ws
        Exit Sub
    End If

    ' The filled fields must be usable before any solve: a zero amount,
    ' term or payment, or a negative rate, would otherwise pass through
    ' the math and produce a wrong answer (or a division by zero) in
    ' silence. The wording matches Generate's checks.
    If hasAmount And loanAmount <= 0 Then
        ShowStatus ws, FieldLabel(ws, "Amount") & " must be greater than zero.", True
        modFinance.ReprotectSheet ws
        Exit Sub
    End If
    If hasRate And annualRate < 0 Then
        ShowStatus ws, FieldLabel(ws, "Rate") & " cannot be negative.", True
        modFinance.ReprotectSheet ws
        Exit Sub
    End If
    If hasTerm And termPayments <= 0 Then
        ShowStatus ws, FieldLabel(ws, "Term") & " must be greater than zero.", True
        modFinance.ReprotectSheet ws
        Exit Sub
    End If
    If hasPayment And piPayment <= 0 Then
        ShowStatus ws, FieldLabel(ws, "Payment") & " must be greater than zero.", True
        modFinance.ReprotectSheet ws
        Exit Sub
    End If

    ' A balloon loan's figures come from the loan papers. For a payment
    ' that includes principal there is no equation tying the four fields
    ' together without the lender's own amortization basis, so nothing is
    ' solved. An interest-only balloon is different: its payment is simply
    ' the interest on the balance, so three of the four still solve (below).
    If BalloonIsOn(ws) And balloonStruct = "" Then
        ShowStatus ws, "Choose a Balloon Payment Structure, or clear the balloon payment checkbox.", True
        modFinance.ReprotectSheet ws
        Exit Sub
    End If
    If balloonStruct = BS_PI Then
        If solveField = "Payment" Then
            ShowStatus ws, "A balloon loan's payment amount is set by your lender.  " & _
                "Enter the " & FieldLabel(ws, "Payment") & " from your loan papers.", True
        Else
            ShowStatus ws, "A balloon loan's terms are set by your lender.  Enter the " & _
                FieldLabel(ws, "Amount") & ", " & FieldLabel(ws, "Rate") & ", " & FieldLabel(ws, "Term") & _
                " and " & FieldLabel(ws, "Payment") & " from your loan papers or statement.", True
        End If
        modFinance.ReprotectSheet ws
        Exit Sub
    End If
    If balloonStruct = BS_IO And solveField = "Term" Then
        ShowStatus ws, "The " & FieldLabel(ws, "Term") & " cannot be calculated for an interest-only loan.  " & _
            "Enter it from your loan papers.", True
        modFinance.ReprotectSheet ws
        Exit Sub
    End If
    If balloonStruct = BS_IO And hasRate And annualRate <= 0 Then
        ShowStatus ws, FieldLabel(ws, "Rate") & " must be greater than zero for an interest-only loan.", True
        modFinance.ReprotectSheet ws
        Exit Sub
    End If

    ' Solve

    Dim ppy As Long
    ppy = CLng(modFinance.PeriodsPerYear(frequency))

    ' An interest-only loan pays the period's interest and no principal,
    ' so its four figures are tied by one plain equation: payment equals
    ' balance times the periodic rate. Every other loan amortizes as before.
    Dim periodRate As Double
    periodRate = annualRate / ppy

    Select Case solveField
        Case "Payment"
            If balloonStruct = BS_IO Then
                piPayment = modFinance.AsMoney(loanAmount * periodRate)
            Else
                piPayment = modAmortization.CalculatePayment(loanAmount, annualRate, termPayments, frequency)
            End If
            ws.Range(NR_PI_PAYMENT).Value = piPayment

        Case "Amount"
            If balloonStruct = BS_IO Then
                loanAmount = modFinance.AsMoney(piPayment / periodRate)
            ElseIf annualRate <= 0 Then
                loanAmount = piPayment * termPayments
            Else
                ' PV = PMT * [(1+r)^n - 1] / [r * (1+r)^n]
                Dim r1 As Double
                r1 = annualRate / ppy
                loanAmount = modFinance.AsMoney(piPayment * ((1 + r1) ^ termPayments - 1) / _
                    (r1 * (1 + r1) ^ termPayments))
            End If
            ws.Range(NR_LOAN_AMOUNT).Value = loanAmount

        Case "Term"
            ' n = -ln(1 - PV*r/PMT) / ln(1+r)
            If annualRate <= 0 Then
                termPayments = WholePayments(loanAmount / piPayment)
            Else
                Dim r2 As Double
                r2 = annualRate / ppy
                If piPayment <= loanAmount * r2 Then
                    ShowStatus ws, FieldLabel(ws, "Payment") & " is too low to ever pay off this loan at this rate.", True
                    modFinance.ReprotectSheet ws
                    Exit Sub
                End If
                termPayments = WholePayments( _
                    -Log(1 - loanAmount * r2 / piPayment) / Log(1 + r2))
            End If
            ws.Range(NR_TERM_PAYMENTS).Value = termPayments

        Case "Rate"
            If balloonStruct = BS_IO Then
                If loanAmount <= 0 Then
                    ShowStatus ws, FieldLabel(ws, "Amount") & " must be greater than zero.", True
                    modFinance.ReprotectSheet ws
                    Exit Sub
                End If
                annualRate = (piPayment / loanAmount) * ppy
                ws.Range(NR_ANNUAL_RATE).Value = annualRate
            Else
                ' Use Excel's built-in RATE function for reliability
                ' RATE(nper, pmt, pv) returns periodic rate; negate pmt per Excel sign convention
                ' The worksheet RATE function raises when it cannot
                ' converge, so trapping IS right here - but Err must be
                ' cleared immediately before the call, or a number left
                ' over from earlier reports a solve that worked as a
                ' failure.
                Dim periodicRate As Double
                On Error Resume Next
                Err.Clear
                periodicRate = Application.WorksheetFunction.Rate(termPayments, -piPayment, loanAmount)
                If Err.Number <> 0 Then
                    Err.Clear
                    On Error GoTo CalcError
                    ShowStatus ws, "The " & FieldLabel(ws, "Rate") & " could not be calculated from these " & _
                        "figures.  Check them.", True
                    modFinance.ReprotectSheet ws
                    Exit Sub
                End If
                On Error GoTo CalcError
                annualRate = periodicRate * ppy
                ws.Range(NR_ANNUAL_RATE).Value = annualRate
            End If
    End Select

    ' The "Solved for:" note gives the field a short name that fits its
    ' cell; the status line below names it in full
    Select Case solveField
        Case "Rate"
            ws.Range(NR_SOLVE_FOR).Value = "Interest Rate"
        Case "Amount"
            If wMode = WM_STATEMENT Or wMode = WM_RATE Then
                ws.Range(NR_SOLVE_FOR).Value = "Balance"
            Else
                ws.Range(NR_SOLVE_FOR).Value = "Loan Amount"
            End If
        Case "Term"
            If wMode = WM_STATEMENT Or wMode = WM_RATE Then
                ws.Range(NR_SOLVE_FOR).Value = "Payments Left"
            Else
                ws.Range(NR_SOLVE_FOR).Value = "Total Payments"
            End If
        Case Else
            ws.Range(NR_SOLVE_FOR).Value = "Payment"
    End Select

    ' LW_PIDisplay is a live mirror formula - no VBA write.

    ShowStatus ws, "Calculated the " & FieldLabel(ws, solveField) & ".", False
    modFinance.ReprotectSheet ws
    Exit Sub

CalcError:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "LW_Calculate error: " & errNum & " - " & errDesc
    ShowStatus ws, "Calculate didn't complete because of an unexpected error (" & _
                   modFinance.ErrorDetail(errNum, errDesc) & ").", True
    modFinance.ReprotectSheet ws
End Sub

' ------------------------------------------------------------
' WizardNumbersRefused - the wizard's number fields must hold numbers; a
' blank field is left to the action, which says what a blank means for
' it. mainOnly checks the number fields Calculate reads (the amount, the
' interest rate, the number of payments and the payment); otherwise
' every number field is checked: those, the Balloon Payment Amount, the
' months between adjustments and the escrow lines' amounts.
' Shows "<label> must be a number." for the first field that holds
' anything else (e.g. letters typed in it) and returns True; the action
' then stops before it writes anything.
' ------------------------------------------------------------
Private Function WizardNumbersRefused(ws As Worksheet, ByVal mainOnly As Boolean) As Boolean
    Dim boxNames As Variant, boxLabels As Variant
    Dim k As Long, lastK As Long

    WizardNumbersRefused = False
    boxNames = Array(NR_LOAN_AMOUNT, NR_ANNUAL_RATE, NR_TERM_PAYMENTS, NR_PI_PAYMENT, _
                     NR_BALLOON_STATED, NR_ARM_ADJUST_PERIOD)
    boxLabels = Array(FieldLabel(ws, "Amount"), FieldLabel(ws, "Rate"), FieldLabel(ws, "Term"), _
                      FieldLabel(ws, "Payment"), "Balloon Payment Amount", _
                      "Number of Months Between Adjustments")
    lastK = 3
    If Not mainOnly Then lastK = UBound(boxNames)

    For k = LBound(boxNames) To lastK
        If modFinance.NotANumber(ws.Range(CStr(boxNames(k))).Value) Then
            ShowStatus ws, boxLabels(k) & " must be a number.", True
            WizardNumbersRefused = True
            Exit Function
        End If
    Next k
    If mainOnly Then Exit Function

    Dim anchor As Range
    Set anchor = modFinance.NamedRangeOrNothing(NR_ESCROW_ANCHOR)
    If anchor Is Nothing Then
        Debug.Print "WizardNumbersRefused: " & NR_ESCROW_ANCHOR & " not found; escrow amounts not checked."
        Exit Function
    End If
    For k = 0 To MAX_ESCROW_LINES - 1
        If modFinance.NotANumber(ws.Cells(anchor.row + (k * ESCROW_STRIDE), _
                                          anchor.Column + 10).Value) Then
            ShowStatus ws, "Escrow line " & (k + 1) & " Amount must be a number.", True
            WizardNumbersRefused = True
            Exit Function
        End If
    Next k
End Function

' ------------------------------------------------------------
' BoxNumberOrZero - the number in a wizard box, or 0 when it is blank or
' holds anything but a number (e.g. letters typed in it).
' ------------------------------------------------------------
Private Function BoxNumberOrZero(ws As Worksheet, ByVal boxName As String) As Double
    Dim v As Variant
    BoxNumberOrZero = 0
    v = ws.Range(boxName).Value
    If modFinance.NotANumber(v) Then
        Debug.Print "BoxNumberOrZero: " & boxName & " is not a number; read as empty."
        Exit Function
    End If
    BoxNumberOrZero = CDbl(Nz(v, 0))
End Function

' ============================================================
' ESCROW GRID: Load / Clear / Sum / Save
' ============================================================

Private Sub LoadEscrowGrid(ws As Worksheet, ByVal accountID As String)
    Dim items As Collection
    Dim item As Object
    Dim anchor As Range
    Dim idx As Long, r As Long

    Set anchor = ws.Range(NR_ESCROW_ANCHOR)
    ClearEscrowGrid ws

    ' The items the loan pays from now on (an item a dated change ended is
    ' left out; one that starts at a later date is shown)
    Set mEscrowIDs = CreateObject("Scripting.Dictionary")
    Set items = modEscrow.LatestEscrowItems(accountID)

    idx = 0
    For Each item In items
        If idx >= MAX_ESCROW_LINES Then Exit For

        r = anchor.row + (idx * ESCROW_STRIDE)
        ws.Cells(r, anchor.Column).Value = item("Description")           ' merged 2 cols
        ws.Cells(r, anchor.Column + 3).Value = modFinance.GetCategoryName( _
            CStr(item("CategoryID")))                                     ' merged 2 cols
        ws.Cells(r, anchor.Column + 10).Value = item("MonthlyAmount")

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
        If idx >= MAX_ESCROW_LINES Then Exit For
        mEscrowIDs(idx) = CStr(item("EscrowItemID"))
        idx = idx + 1
    Next item
    Debug.Print "RecoverEscrowIDs: the escrow rows of " & accountID & " were matched again to " & _
                idx & " stored item(s)."
End Sub

Private Sub ClearEscrowGrid(ws As Worksheet)
    Dim anchor As Range
    Dim idx As Long, r As Long

    On Error Resume Next
    Set anchor = ws.Range(NR_ESCROW_ANCHOR)
    On Error GoTo 0
    If anchor Is Nothing Then Exit Sub

    For idx = 0 To MAX_ESCROW_LINES - 1
        r = anchor.row + (idx * ESCROW_STRIDE)
        ws.Cells(r, anchor.Column).Value = ""       ' Description
        ws.Cells(r, anchor.Column + 3).Value = ""   ' Category
        ws.Cells(r, anchor.Column + 10).Value = ""  ' Monthly
    Next idx

    Set mEscrowIDs = CreateObject("Scripting.Dictionary")
End Sub

Private Function SumEscrowGrid(ws As Worksheet) As Double
    ' Sum ONLY complete lines (resolving category + nonzero
    ' amount) -- the lines that will actually save -- so the
    ' displayed escrow total and payment math agree with the
    ' saved data. Negative amounts (refund offsets) net in.
    Dim anchor As Range
    Dim idx As Long, r As Long, total As Double
    Dim catName As String, catID As String, amt As Double

    On Error Resume Next
    Set anchor = ws.Range(NR_ESCROW_ANCHOR)
    On Error GoTo 0
    If anchor Is Nothing Then SumEscrowGrid = 0: Exit Function

    total = 0
    For idx = 0 To MAX_ESCROW_LINES - 1
        r = anchor.row + (idx * ESCROW_STRIDE)
        catName = Trim(CStr(Nz(ws.Cells(r, anchor.Column + 3).Value, "")))
        catID = ""
        If catName <> "" Then catID = modFinance.GetCategoryIDByName(catName)
        amt = CDbl(Nz(ws.Cells(r, anchor.Column + 10).Value, 0))
        If catID <> "" And amt <> 0 Then total = total + amt
    Next idx

    SumEscrowGrid = modFinance.AsMoney(total)   ' Money boundary
End Function

Private Function ValidateEscrowGrid(ws As Worksheet) As Boolean
    ' Each in-use escrow line (any cell populated) must have BOTH
    ' a resolving category and a nonzero amount; description is
    ' optional; amount may be + or -. Blocks on first bad line.
    Dim anchor As Range
    Dim idx As Long, r As Long
    Dim descS As String, cats As String, catID As String
    Dim amt As Double

    ValidateEscrowGrid = True          ' default pass (and if no grid)

    On Error Resume Next
    Set anchor = ws.Range(NR_ESCROW_ANCHOR)
    On Error GoTo 0
    If anchor Is Nothing Then Exit Function

    For idx = 0 To MAX_ESCROW_LINES - 1
        r = anchor.row + (idx * ESCROW_STRIDE)
        descS = Trim(CStr(Nz(ws.Cells(r, anchor.Column).Value, "")))
        cats = Trim(CStr(Nz(ws.Cells(r, anchor.Column + 3).Value, "")))
        amt = CDbl(Nz(ws.Cells(r, anchor.Column + 10).Value, 0))
        catID = ""
        If cats <> "" Then catID = modFinance.GetCategoryIDByName(cats)

        If (descS <> "") Or (cats <> "") Or (amt <> 0) Then   ' in use
            If catID = "" Or amt = 0 Then
                ShowStatus ws, "Escrow line " & (idx + 1) & ":  A category and an " & _
                    "amount are both required (or clear the line entirely).", True
                ValidateEscrowGrid = False
                Exit Function
            End If
        End If
    Next idx
End Function

Private Sub SaveEscrowFromGrid(ws As Worksheet, ByVal accountID As String, ByVal effDate As Variant)
    ' Saves the escrow grid to tbl_EscrowItems.
    '   effDate not a date (No, Yes, Recalculate): the lines apply to every
    '     payment. The items the rows were loaded from are updated in place
    '     and new lines added, each with no effective or end date, and every
    '     other item of the loan is deleted.
    '   effDate a date (a change of escrow from that date): SaveDatedEscrow.
    Dim anchor As Range
    Dim idx As Long, r As Long
    Dim desc As String, catName As String, catID As String
    Dim monthlyAmt As Double, existingID As String
    Dim processedIDs As Object

    If IsDate(effDate) Then
        SaveDatedEscrow ws, accountID, CDate(effDate)
        Exit Sub
    End If

    On Error Resume Next
    Set anchor = ws.Range(NR_ESCROW_ANCHOR)
    On Error GoTo 0
    If anchor Is Nothing Then Exit Sub

    If mEscrowIDs Is Nothing Then RecoverEscrowIDs accountID
    Set processedIDs = CreateObject("Scripting.Dictionary")

    For idx = 0 To MAX_ESCROW_LINES - 1
        r = anchor.row + (idx * ESCROW_STRIDE)
        desc = Trim(CStr(Nz(ws.Cells(r, anchor.Column).Value, "")))
        catName = CStr(Nz(ws.Cells(r, anchor.Column + 3).Value, ""))
        catID = modFinance.GetCategoryIDByName(catName)
        monthlyAmt = CDbl(Nz(ws.Cells(r, anchor.Column + 10).Value, 0))

        If catID <> "" And monthlyAmt <> 0 Then

            existingID = ""
            If mEscrowIDs.Exists(idx) Then existingID = CStr(mEscrowIDs(idx))

            ' "" for both dates: in effect for every payment
            If existingID <> "" Then
                modEscrow.UpdateEscrowItem existingID, desc, catID, monthlyAmt, monthlyAmt * 12, "", ""
                processedIDs(existingID) = True
            Else
                Dim newID As String
                newID = modEscrow.AddEscrowItem(accountID, desc, catID, monthlyAmt, monthlyAmt * 12, "")
                If newID <> "" Then processedIDs(newID) = True
            End If
        End If
    Next idx

    ' Delete every other escrow item of this account
    Dim tbl As ListObject
    Set tbl = modFinance.GetTable(modFinance.TBL_ESCROW)
    If Not tbl Is Nothing Then
        Dim i As Long
        For i = tbl.ListRows.count To 1 Step -1
            Dim itemAcctID As String, itemID As String
            itemAcctID = CStr(modFinance.Nz(tbl.ListRows(i).Range.Cells(1, _
                tbl.ListColumns("AccountID").Index).Value, ""))
            itemID = CStr(modFinance.Nz(tbl.ListRows(i).Range.Cells(1, _
                tbl.ListColumns("EscrowItemID").Index).Value, ""))
            If itemAcctID = accountID And Not processedIDs.Exists(itemID) Then
                tbl.ListRows(i).Delete
            End If
        Next i
    End If
End Sub

Private Sub SaveDatedEscrow(ws As Worksheet, ByVal accountID As String, ByVal effDate As Date)
    ' A change of escrow from effDate: the loan's items still in use on that
    ' date end the day before it (an item that was to start on or after it
    ' never takes effect and is deleted), the grid's lines are added from
    ' that date, and items that ended before the loan's first unpaid
    ' payment are deleted, since no payment is left to use them. Payments
    ' due before effDate keep the escrow they had.
    Dim tbl As ListObject, anchor As Range, nextPay As Object
    Dim i As Long, idx As Long, r As Long
    Dim cAcct As Long, cEff As Long, cEnd As Long, cActive As Long
    Dim effV As Variant, endV As Variant, firstUnpaid As Date
    Dim inUse As Boolean, startsLater As Boolean, dropIt As Boolean
    Dim desc As String, catID As String, monthlyAmt As Double

    Set tbl = modFinance.GetTable(modFinance.TBL_ESCROW)
    If tbl Is Nothing Then
        Debug.Print "SaveDatedEscrow: tbl_EscrowItems not found; " & accountID & "'s escrow change was not saved."
        Exit Sub
    End If
    Set anchor = modFinance.NamedRangeOrNothing(NR_ESCROW_ANCHOR)
    If anchor Is Nothing Then
        Debug.Print "SaveDatedEscrow: " & NR_ESCROW_ANCHOR & " not found; " & accountID & "'s escrow change was not saved."
        Exit Sub
    End If
    cAcct = tbl.ListColumns("AccountID").Index
    cEff = tbl.ListColumns("EffectiveDate").Index
    cEnd = tbl.ListColumns("EndDate").Index
    cActive = tbl.ListColumns("IsActive").Index

    ' The items in use on or after the date end the day before it
    For i = tbl.ListRows.count To 1 Step -1
        If modFinance.CellKey(tbl.ListRows(i).Range.Cells(1, cAcct).Value) = accountID Then
            If modFinance.IsYesOrTrue(Nz(tbl.ListRows(i).Range.Cells(1, cActive).Value, True)) Then
                effV = tbl.ListRows(i).Range.Cells(1, cEff).Value
                endV = tbl.ListRows(i).Range.Cells(1, cEnd).Value
                inUse = True
                If IsDate(endV) Then inUse = (CDate(endV) >= effDate)
                If inUse Then
                    startsLater = False
                    If IsDate(effV) Then startsLater = (CDate(effV) >= effDate)
                    If startsLater Then
                        tbl.ListRows(i).Delete
                    Else
                        tbl.ListRows(i).Range.Cells(1, cEnd).Value = effDate - 1
                    End If
                End If
            End If
        End If
    Next i

    ' The grid's lines, from the date
    For idx = 0 To MAX_ESCROW_LINES - 1
        r = anchor.row + (idx * ESCROW_STRIDE)
        desc = Trim(CStr(Nz(ws.Cells(r, anchor.Column).Value, "")))
        catID = modFinance.GetCategoryIDByName(CStr(Nz(ws.Cells(r, anchor.Column + 3).Value, "")))
        monthlyAmt = CDbl(Nz(ws.Cells(r, anchor.Column + 10).Value, 0))
        If catID <> "" And monthlyAmt <> 0 Then
            modEscrow.AddEscrowItem accountID, desc, catID, monthlyAmt, monthlyAmt * 12, effDate
        End If
    Next idx

    ' Items no unpaid payment can use any longer
    Set nextPay = modAmortization.GetNextAmortizationPayment(accountID)
    If Not nextPay Is Nothing Then
        If IsDate(nextPay("ScheduledDate")) Then
            firstUnpaid = CDate(nextPay("ScheduledDate"))
            For i = tbl.ListRows.count To 1 Step -1
                dropIt = False
                If modFinance.CellKey(tbl.ListRows(i).Range.Cells(1, cAcct).Value) = accountID Then
                    endV = tbl.ListRows(i).Range.Cells(1, cEnd).Value
                    If IsDate(endV) Then dropIt = (CDate(endV) < firstUnpaid)
                End If
                If dropIt Then tbl.ListRows(i).Delete
            Next i
        End If
    End If

    ' The grid's rows now stand for the items just added; the map is
    ' worked out again from them when it is next needed.
    Set mEscrowIDs = Nothing
End Sub

Private Function EscrowGridChanged(ws As Worksheet, ByVal accountID As String) As Boolean
    ' True when the escrow lines that save (category and amount both
    ' filled) differ from the escrow items the loan pays from now on, in
    ' description, category or amount. The order of the lines does not
    ' count.
    Dim gridKeys As Object, item As Object, anchor As Range
    Dim idx As Long, r As Long, lineCount As Long, itemCount As Long
    Dim desc As String, catID As String, amt As Double, key As String

    EscrowGridChanged = False
    Set anchor = modFinance.NamedRangeOrNothing(NR_ESCROW_ANCHOR)
    If anchor Is Nothing Then
        Debug.Print "EscrowGridChanged: " & NR_ESCROW_ANCHOR & " not found; the escrow lines read as unchanged."
        Exit Function
    End If
    Set gridKeys = CreateObject("Scripting.Dictionary")
    lineCount = 0
    For idx = 0 To MAX_ESCROW_LINES - 1
        r = anchor.row + (idx * ESCROW_STRIDE)
        desc = Trim(CStr(Nz(ws.Cells(r, anchor.Column).Value, "")))
        catID = modFinance.GetCategoryIDByName(CStr(Nz(ws.Cells(r, anchor.Column + 3).Value, "")))
        amt = CDbl(Nz(ws.Cells(r, anchor.Column + 10).Value, 0))
        If catID <> "" And amt <> 0 Then
            key = desc & "|" & catID & "|" & Format(modFinance.AsMoney(amt), "0.00")
            gridKeys(key) = CLng(Nz(gridKeys(key), 0)) + 1
            lineCount = lineCount + 1
        End If
    Next idx

    itemCount = 0
    For Each item In modEscrow.LatestEscrowItems(accountID)
        key = Trim(CStr(item("Description"))) & "|" & CStr(item("CategoryID")) & "|" & _
              Format(modFinance.AsMoney(item("EffectiveMonthly")), "0.00")
        If Not gridKeys.Exists(key) Then
            EscrowGridChanged = True
            Exit Function
        End If
        gridKeys(key) = CLng(gridKeys(key)) - 1
        If CLng(gridKeys(key)) < 0 Then
            EscrowGridChanged = True
            Exit Function
        End If
        itemCount = itemCount + 1
    Next item
    EscrowGridChanged = (itemCount <> lineCount)
End Function

' ============================================================
' LW_GenerateAmortization - the Generate button
' ============================================================

Public Sub LW_GenerateAmortization()
    ' The Generate button. After its checks it lists everything chosen on
    ' the form in one Yes/No message, and only then writes anything.
    '
    '   The interest rate, payment or escrow changes (GenerateRateChange):
    '     from the First Payment Due at the New Amount on, recalculates the
    '     unpaid amortization rows at a new rate or payment and puts new
    '     escrow lines in place of the old, and updates the scheduled
    '     payment. Payments due before that date keep their amounts; paid
    '     rows, payment dates, the Opening Balance and the register are
    '     never touched.
    '
    '   No, Yes and Recalculate: builds the schedule
    '     (replacing any the loan has), marks paid the payments made before
    '     the Tracking Start Date, handles the completed payment
    '     transactions on or after it as chosen, sets the Opening Balance
    '     (and, when SetupFacts says so, the Tracking Start Date), and
    '     creates or updates the scheduled payment on Schedule & Pay Bills.
    '     Nothing already in the Account Register is changed or deleted.

    Dim ws As Worksheet
    Dim errNum As Long, errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean

    On Error GoTo GenerateFail
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents
    Set ws = GetWS()

    Dim accountID As String
    accountID = CStr(Nz(ws.Range(NR_ACCOUNT_ID).Value, ""))
    If accountID = "" Then
        ShowStatus ws, NO_LOAN_HINT, True
        Exit Sub
    End If

    Dim wMode As String
    wMode = WizardMode(ws)
    If wMode = "" Or wMode = WM_CHOOSE Then
        ShowStatus ws, QuestionPrompt(ws), True
        Exit Sub
    End If
    If WizardNumbersRefused(ws, False) Then Exit Sub

    ' A rate of 100% or more is refused; one above 40% that differs from the
    ' loan's own is asked about.
    Dim rateRefusal As String
    If modFinance.InterestRateRefused(ws.Range(NR_ANNUAL_RATE).Value, FieldLabel(ws, "Rate"), _
                                      GetLoanTableValueVariant(accountID, "InterestRate"), rateRefusal) Then
        ' The refusal, or a blank line when the rate was not confirmed
        ShowStatus ws, rateRefusal, (rateRefusal <> "")
        Exit Sub
    End If

    Dim acctName As String
    acctName = modFinance.GetAccountName(accountID)

    Dim frequency As String
    frequency = CStr(Nz(ws.Range(NR_PAYMENT_FREQ).Value, "Monthly"))
    If frequency = "" Then frequency = "Monthly"

    Dim annualRate As Double, piPayment As Double
    annualRate = CDbl(Nz(ws.Range(NR_ANNUAL_RATE).Value, 0))
    piPayment = CDbl(Nz(ws.Range(NR_PI_PAYMENT).Value, 0))
    If piPayment <= 0 Then
        ShowStatus ws, "Enter the " & FieldLabel(ws, "Payment") & " from your loan papers or statement, " & _
            "or leave it blank and click Calculate first.", True
        Exit Sub
    End If
    If annualRate < 0 Then
        ShowStatus ws, FieldLabel(ws, "Rate") & " cannot be negative.", True
        Exit Sub
    End If
    ' The payment is principal and interest plus the escrow lines that save
    ' (category and amount both filled); a line missing either is refused.
    If Not ValidateEscrowGrid(ws) Then Exit Sub

    Dim payFromName As String, payFromID As String
    payFromName = Trim(CStr(Nz(ws.Range(NR_PAY_FROM).Value, "")))
    If payFromName = "" Then
        ShowStatus ws, "Choose the account the payments come from in the Pay Bill From field.", True
        Exit Sub
    End If
    payFromID = GetAccountIDByName(payFromName)
    If payFromID = "" Then
        ShowStatus ws, "The account in the Pay Bill From field, " & payFromName & ", was not found.  " & _
            "Choose it again.", True
        Exit Sub
    End If

    Dim escrowTotal As Double
    escrowTotal = SumEscrowGrid(ws)

    ' ================= The interest rate, payment or escrow changes =================
    If wMode = WM_RATE Then
        GenerateRateChange ws, accountID, acctName, frequency, annualRate, piPayment, _
                           escrowTotal, payFromID, payFromName
        Exit Sub
    End If

    ' ================= No / Yes / Recalculate: build the schedule =================
    Dim loanAmount As Double
    Dim balloonStruct As String
    Dim isInterestOnly As Boolean

    loanAmount = CDbl(Nz(ws.Range(NR_LOAN_AMOUNT).Value, 0))
    balloonStruct = CurrentBalloonStructure(ws)
    isInterestOnly = (balloonStruct = BS_IO)

    If loanAmount <= 0 Then
        ShowStatus ws, FieldLabel(ws, "Amount") & " must be greater than zero.", True: Exit Sub
    End If
    If BalloonIsOn(ws) And balloonStruct = "" Then
        ShowStatus ws, "Choose a Balloon Payment Structure, or clear the balloon payment checkbox.", True: Exit Sub
    End If

    ' What the form builds, checked against the loan's Tracking Start Date
    ' and register (SetupFacts)
    Dim facts As Object, factsMsg As String
    Set facts = CreateObject("Scripting.Dictionary")
    factsMsg = SetupFacts(ws, accountID, facts, True)
    If factsMsg <> "" Then
        ShowStatus ws, factsMsg, True
        Exit Sub
    End If

    Dim termPayments As Long
    termPayments = CLng(facts("Term"))
    If termPayments <= 0 Then
        ShowStatus ws, FieldLabel(ws, "Term") & " must be greater than zero.", True: Exit Sub
    End If

    ' The checks Calculate makes: a payment that covers the first period's
    ' interest (an interest-only loan's payment is that interest).
    Dim firstInterest As Double, payTooLow As Boolean
    firstInterest = modFinance.AsMoney(loanAmount * annualRate / modFinance.PeriodsPerYear(frequency))
    If isInterestOnly Then
        payTooLow = (modFinance.AsMoney(piPayment) < firstInterest)
    Else
        payTooLow = (piPayment <= firstInterest)
    End If
    If payTooLow Then
        ShowStatus ws, FieldLabel(ws, "Payment") & " is too low to ever pay off this loan at this rate.", True
        Exit Sub
    End If

    ' One message lists everything chosen; a schedule that would be
    ' replaced is said so first, with No as the default button.
    Dim hasAmort As Boolean, askButtons As Long
    hasAmort = modAmortization.HasAmortizationSchedule(accountID)
    askButtons = vbYesNo + vbQuestion
    If hasAmort Then askButtons = askButtons + vbDefaultButton2
    If MsgBox(SetupConfirmText(ws, accountID, facts, hasAmort, loanAmount, annualRate, piPayment, _
                               escrowTotal, payFromName), askButtons, "Generate") <> vbYes Then
        ShowStatus ws, "Nothing was generated.", False
        Exit Sub
    End If

    modFinance.BeginBatch
    modFinance.UnprotectSheet ws

    ShowStatus ws, "Generating " & acctName & "'s payment schedule...", False
    DoEvents

    Dim success As Boolean
    success = modAmortization.GenerateAmortizationSchedule( _
        accountID, True, _
        loanAmount, annualRate, termPayments, piPayment, _
        frequency, CDate(facts("FirstRow")), CLng(facts("PaidRows")), isInterestOnly, CLng(facts("Anchor")), _
        CDate(facts("FirstRow")))
    If Not success Then
        modFinance.ReprotectSheet ws
        modFinance.EndBatch
        modFinance.UnprotectSheet ws
        ShowStatus ws, "The payment schedule couldn't be generated.  Check the figures above and try again.", True
        modFinance.ReprotectSheet ws
        Exit Sub
    End If

    ' The escrow lines, for every payment of the new schedule: saved once
    ' the schedule is built, so a schedule that could not be built leaves
    ' the loan's escrow items as they were
    SaveEscrowFromGrid ws, accountID, Empty

    ' The loan's record, Tracking Start Date and Opening Balance follow the
    ' new schedule; the stored balances follow at once.
    ws.Range(NR_NEXT_DUE).Value = CDate(facts("NextDue"))
    UpdateLoanTableFromWizard accountID
    If facts("TrackMoved") <> "" Then SetTrackingStartDate accountID, CDate(facts("TrackFrom"))
    WriteOpeningBalance accountID, CDate(facts("OpeningFrom"))
    modFinance.CalculateAccountBalances

    ' The scheduled payment: from the first completed payment when those
    ' are to be entered now, otherwise from the Next Payment Due Date
    Dim scheduleID As String, seriesExisted As Boolean
    If Not ScheduleLoanPayment(ws, accountID, payFromID, CDate(facts("SeriesStart")), _
                               scheduleID, seriesExisted) Then
        modFinance.ReprotectSheet ws
        modFinance.EndBatch
        modFinance.UnprotectSheet ws
        ShowStatus ws, acctName & "'s payment schedule was generated, but its payment couldn't be added " & _
            "to Schedule & Pay Bills:  the scheduled transactions table was not found.", True
        modFinance.ReprotectSheet ws
        Exit Sub
    End If

    ' Completed payments entered now are posted exactly as Schedule & Pay
    ' Bills posts a loan payment, each on its own date
    Dim posted As Long, allPosted As Boolean
    allPosted = True
    If facts("Choice") = CC_ENTER Then
        ShowStatus ws, "Entering " & acctName & "'s completed payment transactions...", False
        DoEvents
        allPosted = PostCompletedPayments(scheduleID, CDate(facts("NextDue")), posted)
        modFinance.SyncAccountNextDueDate accountID, "Amortization Schedule", LoanSeriesNextDue(accountID)
        modFinance.CalculateAccountBalances
    End If

    modFinance.ReprotectSheet ws
    modFinance.EndBatch

    ' Refresh dependent surfaces immediately - the Schedule & Pay
    ' Bills grid shows plan-derived amounts (DebtPaymentAmount) and the
    ' cash-flow forecast reads the schedule amount; both are stale until
    ' the plan refreshes. Safe here: not a posting loop, and both
    ' routines are silent on the happy path and manage their own
    ' application state.
    If modDebtPlan.IsAccountInDebtPlan(accountID) Then
        modDebtPlan.RefreshDebtPlan
    Else
        modCashFlow.RefreshCashFlowForecast
    End If

    ' Reclaim activation: the refresh writes other sheets and can steal
    ' ActiveSheet under events-off.
    ws.Activate

    Dim doneMsg As String, doneIsWarning As Boolean
    doneMsg = SetupDoneText(ws, accountID, facts, loanAmount, piPayment, payFromName, _
                            posted, allPosted, doneIsWarning)
    modFinance.UnprotectSheet ws
    ResetToQuestion ws, accountID
    ShowStatus ws, doneMsg, doneIsWarning
    modFinance.ReprotectSheet ws
    Exit Sub

GenerateFail:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "LW_GenerateAmortization", errNum, errDesc, entryDepth, entryEvents, ws
    MsgBox "Generate didn't complete because of an unexpected error (" & _
           modFinance.ErrorDetail(errNum, errDesc) & "). Check the loan's schedule and its " & _
           "scheduled payment in Schedule & Pay Bills before trying again.", vbCritical, "Generate"
End Sub

Private Sub GenerateRateChange(ws As Worksheet, ByVal accountID As String, ByVal acctName As String, _
                               ByVal frequency As String, ByVal annualRate As Double, _
                               ByVal piPayment As Double, ByVal escrowTotal As Double, _
                               ByVal payFromID As String, ByVal payFromName As String)
    ' Generate for "The interest rate, payment or escrow changes", from the
    ' First Payment Due at the New Amount on. A new rate or payment
    ' recalculates the unpaid amortization rows from that date
    ' (modAmortization.ReamortizeUnpaidSchedule); new escrow lines take the
    ' place of the old ones from that date (SaveEscrowFromGrid). Either may
    ' change alone. Payments due before the date keep their amounts; paid
    ' rows, payment dates, the Opening Balance and the register are never
    ' touched, and the scheduled payment keeps its date. An unexpected
    ' error goes to LW_GenerateAmortization's handler.
    Dim effV As Variant, effDate As Date, rf As Object, msg As String
    Dim oldRate As Double, oldPI As Double, oldEscrow As Double, item As Object
    Dim termsChanged As Boolean, escrowChanged As Boolean
    Dim unpaidCount As Long, beforeCount As Long, remainBal As Double
    Dim ppyU As Long, updateIsIO As Boolean, tooLowU As Boolean
    Dim firstDue As Variant, q As String, s As String

    effV = ws.Range(NR_START_DATE).Value
    If Not IsDate(effV) Then
        ShowStatus ws, "Enter the " & FieldLabel(ws, "Start") & " from the lender's notice.", True
        Exit Sub
    End If
    effDate = CDate(effV)
    Set rf = CreateObject("Scripting.Dictionary")
    msg = RateDateRefused(ws, accountID, effDate, rf)
    If msg <> "" Then
        ShowStatus ws, msg, True
        Exit Sub
    End If

    ' What changes: the rate or payment against the loan's own, the escrow
    ' lines against the items it pays from now on
    oldRate = GetLoanTableValue(accountID, "InterestRate")
    oldPI = GetLoanTableValue(accountID, "MonthlyPayment")
    termsChanged = (Abs(annualRate - oldRate) > 0.0000001) Or _
                   (modFinance.AsMoney(piPayment) <> modFinance.AsMoney(oldPI))
    escrowChanged = EscrowGridChanged(ws, accountID)
    If Not termsChanged And Not escrowChanged Then
        ShowStatus ws, "Nothing to change:  the " & FieldLabel(ws, "Rate") & ", the " & FieldLabel(ws, "Payment") & _
            " and the escrow lines are the same as " & acctName & "'s now.", True
        Exit Sub
    End If
    oldEscrow = 0
    For Each item In modEscrow.LatestEscrowItems(accountID)
        oldEscrow = oldEscrow + modFinance.AsMoney(item("EffectiveMonthly"))
    Next item
    oldEscrow = modFinance.AsMoney(oldEscrow)

    unpaidCount = modAmortization.GetLoanTotalPayments(accountID) - _
                  modAmortization.CountPaidAmortizationRows(accountID)
    beforeCount = unpaidCount - CLng(rf("RowsFrom"))
    If beforeCount < 0 Then beforeCount = 0
    remainBal = CDbl(rf("BeginBal"))
    updateIsIO = (StoredBalloonStructure(accountID) = BS_IO)

    If termsChanged Then
        ' The payment must at least cover the first period's interest on
        ' the balance before that payment, or the balance can never fall.
        ' An interest-only balloon loan's payment is its interest: equal to
        ' it is the loan's own payment.
        ppyU = CLng(modFinance.PeriodsPerYear(frequency))
        If updateIsIO Then
            tooLowU = (modFinance.AsMoney(piPayment) < modFinance.AsMoney(remainBal * (annualRate / ppyU)))
        Else
            tooLowU = (piPayment <= modFinance.AsMoney(remainBal * (annualRate / ppyU)))
        End If
        If tooLowU Then
            ShowStatus ws, FieldLabel(ws, "Payment") & " is too low to ever pay off this loan at this rate.", True
            Exit Sub
        End If

        ' Soft ARM check: the point of an ARM update is recording the
        ' lender's NEXT adjustment date, so warn when it is not in the future.
        If CStr(Nz(ws.Range(NR_INTEREST_TYPE).Value, "")) = "Adjustable" Then
            Dim adjU As Variant, adjFuture As Boolean
            adjU = ws.Range(NR_ARM_NEXT_ADJUST).Value
            adjFuture = False
            If IsDate(adjU) Then
                If CDate(adjU) > Date Then adjFuture = True
            End If
            ' A date left as stored is moved on by the update itself
            If Not adjFuture Then adjFuture = ARMDateMovesOn(accountID, adjU)
            If Not adjFuture Then
                If MsgBox("The Next Interest Rate Adjustment Date field is not set to a future date." & _
                          vbCrLf & "The adjustable-rate reminder on the Dashboard may keep showing." & _
                          vbCrLf & vbCrLf & "Continue anyway?", _
                          vbYesNo + vbQuestion, "Generate") = vbNo Then
                    ShowStatus ws, "Nothing was changed.  Set the Next Interest Rate Adjustment Date and " & _
                        "click Generate again.", False
                    Exit Sub
                End If
            End If
        End If
    End If

    ' The scheduled payment keeps its date
    firstDue = NextPaymentDue(accountID)
    If Not IsDate(firstDue) Then
        ShowStatus ws, acctName & "'s next payment due date was not found.  Choose '" & ANS_OVER & _
            "' for What Changed? instead.", True
        Exit Sub
    End If

    ' One message lists the change
    q = "Change " & acctName & "'s payments from " & MsgDate(effDate) & "?" & vbCrLf & vbCrLf
    If termsChanged Then
        q = q & FieldLabel(ws, "Rate") & ": " & Format(annualRate, "0.000%") & " (was " & _
            Format(oldRate, "0.000%") & ")" & vbCrLf & _
            FieldLabel(ws, "Payment") & ": " & modFinance.FormatMoney(piPayment) & " (was " & _
            modFinance.FormatMoney(oldPI) & ")" & vbCrLf & _
            modFinance.CountText(CLng(rf("RowsFrom")), "payment is", "payments are") & _
            " recalculated from a balance of " & modFinance.FormatMoney(remainBal) & "." & vbCrLf
    Else
        q = q & FieldLabel(ws, "Rate") & ": " & Format(oldRate, "0.000%") & " (unchanged)" & vbCrLf & _
            FieldLabel(ws, "Payment") & ": " & modFinance.FormatMoney(oldPI) & " (unchanged)" & vbCrLf
    End If
    If escrowChanged Then
        q = q & "Escrow: " & modFinance.FormatMoney(escrowTotal) & " (was " & _
            modFinance.FormatMoney(oldEscrow) & ")" & vbCrLf
    Else
        q = q & "Escrow: " & modFinance.FormatMoney(oldEscrow) & " (unchanged)" & vbCrLf
    End If
    q = q & "Total payment from " & MsgDate(effDate) & ": " & modFinance.FormatMoney(piPayment + escrowTotal) & _
        " " & frequency & " (was " & modFinance.FormatMoney(oldPI + oldEscrow) & ")" & vbCrLf & vbCrLf
    If beforeCount > 0 Then
        q = q & modFinance.CountText(beforeCount, "payment due before " & MsgDate(effDate) & " keeps its amount", _
            "payments due before " & MsgDate(effDate) & " keep their amounts") & "; paid payments never change." & vbCrLf
    Else
        q = q & "Paid payments never change." & vbCrLf
    End If
    q = q & "Pay Bill From: " & payFromName & ", AutoPay " & _
        IIf(modFinance.IsYesOrTrue(ws.Range(NR_AUTO_PAY).Value), "on", "off") & vbCrLf & vbCrLf & _
        "Nothing in the Account Register is changed, and the loan's starting balance stays." & _
        vbCrLf & vbCrLf & "Continue?"
    If MsgBox(q, vbYesNo + vbQuestion, "Generate") <> vbYes Then
        ShowStatus ws, "Nothing was changed.", False
        Exit Sub
    End If

    modFinance.BeginBatch
    modFinance.UnprotectSheet ws

    ShowStatus ws, "Changing " & acctName & "'s payments from " & MsgDate(effDate) & "...", False
    DoEvents

    Dim success As Boolean, scheduleID As String, seriesExisted As Boolean, scheduled As Boolean
    success = True
    scheduled = False
    If termsChanged Then
        success = modAmortization.ReamortizeUnpaidSchedule(accountID, annualRate, piPayment, _
                      (StoredBalloonStructure(accountID) <> ""), updateIsIO, effDate)
    End If
    If success Then
        If escrowChanged Then SaveEscrowFromGrid ws, accountID, effDate
        UpdateLoanTableForRateUpdate accountID, termsChanged
        scheduled = ScheduleLoanPayment(ws, accountID, payFromID, CDate(firstDue), scheduleID, seriesExisted)
    End If

    modFinance.ReprotectSheet ws
    modFinance.EndBatch

    If success Then
        If modDebtPlan.IsAccountInDebtPlan(accountID) Then
            modDebtPlan.RefreshDebtPlan
        Else
            modCashFlow.RefreshCashFlowForecast
        End If
        ws.Activate
    End If

    modFinance.UnprotectSheet ws
    If Not success Then
        ShowStatus ws, "The remaining payments couldn't be recalculated.  Check the figures above.", True
    ElseIf Not scheduled Then
        ShowStatus ws, acctName & "'s payments were changed, but its scheduled payment couldn't be updated:  " & _
            "the scheduled transactions table was not found.", True
    Else
        s = "Done.  From " & MsgDate(effDate) & ", " & acctName & "'s payment is " & _
            modFinance.FormatMoney(piPayment + escrowTotal) & " " & frequency
        If escrowTotal = 0 Then
            If termsChanged Then s = s & " at " & Format(annualRate, "0.000%") & " interest"
            If escrowChanged Then s = s & ", with no escrow"
        ElseIf termsChanged Then
            s = s & " (principal and interest " & modFinance.FormatMoney(piPayment) & " at " & _
                Format(annualRate, "0.000%") & ", plus escrow " & modFinance.FormatMoney(escrowTotal) & ")"
        Else
            s = s & " (principal and interest " & modFinance.FormatMoney(piPayment) & ", plus escrow " & _
                modFinance.FormatMoney(escrowTotal) & ")"
        End If
        s = s & "."
        If beforeCount > 0 Then
            s = s & "  " & modFinance.CountText(beforeCount, "payment before then keeps its amount", _
                "payments before then keep their amounts") & "."
        End If
        s = s & "  Its next payment on Schedule & Pay Bills is due " & MsgDate(firstDue) & "."
        ResetToQuestion ws, accountID
        ShowStatus ws, s, False
    End If
    modFinance.ReprotectSheet ws
End Sub

Private Sub ResetToQuestion(ws As Worksheet, ByVal accountID As String)
    ' After Generate has done its work: the form goes back to the loan's
    ' question, now "What Changed?" (the loan has a schedule), with nothing
    ' below the line under it, so nothing left on the form reads as still
    ' to be done and Generate is not clicked twice. The escrow lines are
    ' read again from what was saved. The caller writes the status line
    ' after it. Assumes the sheet is unprotected. Its writes are made with
    ' events off (Generate's batch has ended by then), so the sheet's change
    ' handler does not react to the emptied answers.
    Dim eventsWere As Boolean
    eventsWere = Application.EnableEvents
    Application.EnableEvents = False
    ws.Range(NR_PAYMENTS_YET).Value = ""
    ws.Range(NR_WHAT_CHANGED).Value = ""
    ws.Range(NR_BASED_UPON).Value = ""
    ws.Range(NR_SOLVE_FOR).Value = ""
    ws.Range(NR_COMPLETED_NOTE).Value = ""
    ws.Range(NR_COMPLETED_CHOICE).Value = ""
    ws.Range(NR_COMPLETED_CHOICE).Cells(1, 1).Offset(0, -1).Value = ""
    ws.Range(NR_CALC_MODE_LABEL).Value = "Answer the question above to begin."
    ShowQuestion ws, modAmortization.HasAmortizationSchedule(accountID)
    HideFieldRows ws, NR_BASED_UPON, True
    HideFieldRows ws, NR_COMPLETED_NOTE, True
    HideFieldRows ws, NR_COMPLETED_CHOICE, True
    LoadEscrowGrid ws, accountID
    ShowFormRows ws, False
    Application.EnableEvents = eventsWere
End Sub

Private Function SetupConfirmText(ws As Worksheet, ByVal accountID As String, facts As Object, _
                                  ByVal hasAmort As Boolean, ByVal loanAmount As Double, _
                                  ByVal annualRate As Double, ByVal piPayment As Double, _
                                  ByVal escrowTotal As Double, ByVal payFromName As String) As String
    ' The Yes/No message Generate shows before it builds a schedule: every
    ' figure and choice on the form, in the order the form shows them, and,
    ' when the loan has a schedule, that it is replaced.
    Dim acctName As String, q As String, n As Long, hist As Long, paidNow As Long, kept As Long

    acctName = modFinance.GetAccountName(accountID)
    n = CLng(facts("CompletedCount"))
    hist = CLng(facts("HistoryRows"))

    If hasAmort Then
        paidNow = modAmortization.CountPaidAmortizationRows(accountID)
        kept = CLng(facts("KeptRows"))
        If kept > 0 Then
            q = "Rebuild " & acctName & "'s payment schedule from " & MsgDate(facts("FirstRow")) & "?" & vbCrLf & _
                "Its " & modFinance.CountText(kept, "paid payment", "paid payments") & " before then " & _
                IIf(kept = 1, "is", "are") & " kept as " & IIf(kept = 1, "it is", "they are") & "; the rest of " & _
                "its schedule of " & modFinance.PaymentCountText(modAmortization.GetLoanTotalPayments(accountID)) & _
                " is replaced by payments built from these figures:" & vbCrLf & vbCrLf
        Else
            q = "Rebuild " & acctName & "'s payment schedule?" & vbCrLf & "Its schedule of " & _
                modFinance.PaymentCountText(modAmortization.GetLoanTotalPayments(accountID)) & ", " & paidNow & _
                " of them marked paid, will be replaced by a new one built from these figures:" & vbCrLf & vbCrLf
        End If
    Else
        q = "Generate builds " & acctName & "'s payment schedule from these figures:" & vbCrLf & vbCrLf
    End If

    q = q & FieldLabel(ws, "Start") & ": " & MsgDate(facts("FirstRow")) & vbCrLf
    q = q & FieldLabel(ws, "Amount") & ": " & modFinance.FormatMoney(loanAmount) & vbCrLf
    q = q & FieldLabel(ws, "Rate") & ": " & Format(annualRate, "0.000%") & vbCrLf
    q = q & FieldLabel(ws, "Payment") & ": " & modFinance.FormatMoney(piPayment) & " " & _
        CStr(facts("Frequency"))
    If escrowTotal <> 0 Then
        q = q & ", plus escrow " & modFinance.FormatMoney(escrowTotal) & " = " & _
            modFinance.FormatMoney(piPayment + escrowTotal)
    End If
    q = q & vbCrLf
    If CurrentBalloonStructure(ws) <> "" Then
        q = q & "Balloon payment: " & CurrentBalloonStructure(ws) & vbCrLf
    End If
    q = q & FieldLabel(ws, "Term") & ": " & CLng(facts("Term")) & ", from " & MsgDate(facts("FirstRow")) & _
        " to " & MsgDate(facts("LastRow")) & vbCrLf

    If facts("Mode") = WM_NEW Then
        If CDate(facts("FirstRow")) < Date Then
            q = q & "The First Payment Due Date has passed: payments due since then will show as due. If " & _
                "they were made, click No below, then answer Yes to 'Have you made any payments on this " & _
                "loan yet?'." & vbCrLf
        End If
    Else
        q = q & "Next Payment Due Date: " & MsgDate(facts("NextDue")) & vbCrLf
        If hist > 0 Then
            q = q & modFinance.CountText(hist, "payment", "payments") & " before the Tracking Start Date: " & _
                "marked paid, nothing entered" & vbCrLf
        End If
        If n > 0 Then
            q = q & modFinance.CountText(n, "completed payment transaction", "completed payment transactions") & _
                " " & DateRangeText(facts("CompletedFirst"), facts("CompletedLast")) & ": " & _
                ChoiceText(ws, accountID, CStr(facts("Choice"))) & vbCrLf
        End If
    End If

    If facts("TrackMoved") <> "" Then
        q = q & "Tracking Start Date: changes from " & MsgDate(facts("TrackStart")) & " to " & _
            MsgDate(facts("TrackFrom")) & vbCrLf
    Else
        q = q & "Tracking Start Date: stays " & MsgDate(facts("TrackStart")) & vbCrLf
    End If
    q = q & "Pay Bill From: " & payFromName & ", AutoPay " & _
        IIf(modFinance.IsYesOrTrue(ws.Range(NR_AUTO_PAY).Value), "on", "off") & vbCrLf
    If IsDate(ReconciledThrough(accountID)) Then
        q = q & acctName & " has completed reconciliations: its balance on those statement dates may " & _
            "change." & vbCrLf
    End If

    If hasAmort Then
        q = q & vbCrLf & "Nothing already in the Account Register is changed or deleted."
        If paidNow > 0 Then
            q = q & " For a change of interest rate, payment or escrow, choose '" & ANS_RATE & _
                "' for What Changed? instead."
        End If
        q = q & vbCrLf
    End If
    SetupConfirmText = q & vbCrLf & "Continue?"
End Function

Private Function SetupDoneText(ws As Worksheet, ByVal accountID As String, facts As Object, _
                               ByVal loanAmount As Double, ByVal piPayment As Double, _
                               ByVal payFromName As String, ByVal posted As Long, _
                               ByVal allPosted As Boolean, ByRef isWarning As Boolean) As String
    ' The status line after Generate builds a schedule: one sentence per
    ' thing done. isWarning is set when the line reports something to
    ' check (posting that stopped, or a balloon that differs from the
    ' loan papers'). Paid payments kept from the old schedule are named.
    Dim acctName As String, s As String, n As Long
    Dim builtBalloon As Double, statedBalloon As Double

    isWarning = False
    acctName = modFinance.GetAccountName(accountID)
    n = CLng(facts("CompletedCount"))

    If facts("Choice") = CC_AFTER Then
        s = "Done.  " & acctName & "'s Tracking Start Date is now " & MsgDate(facts("TrackFrom")) & _
            ", and it owes " & modFinance.FormatMoney(modFinance.GetAccountBalance(accountID)) & "."
    ElseIf facts("Mode") = WM_NEW Then
        s = "Done.  " & acctName & " owes " & modFinance.FormatMoney(modFinance.GetAccountBalance(accountID)) & "."
    Else
        s = "Done.  " & acctName & " owes " & modFinance.FormatMoney(modFinance.GetAccountBalance(accountID)) & ", "
        If facts("Mode") = WM_STATEMENT Then
            s = s & "from a principal balance of " & modFinance.FormatMoney(loanAmount) & " before the payment due " & _
                MsgDate(facts("FirstRow")) & "."
        Else
            s = s & "from an original loan amount of " & modFinance.FormatMoney(loanAmount) & "."
        End If
        If facts("TrackMoved") = "GAP" Then
            s = s & "  Its Tracking Start Date is now " & MsgDate(facts("TrackFrom")) & "."
        End If
        If facts("Choice") = CC_ENTER Then
            If allPosted Then
                s = s & "  " & modFinance.CountText(n, "completed payment transaction", _
                    "completed payment transactions") & " " & _
                    DateRangeText(facts("CompletedFirst"), facts("CompletedLast")) & _
                    IIf(n = 1, " was", " were") & " entered in " & payFromName & "'s register."
            Else
                isWarning = True
                s = s & "  Entering the completed payment transactions stopped after " & posted & " of " & n & _
                    ":  check " & acctName & "'s scheduled payment in Schedule & Pay Bills and post the rest there."
            End If
        ElseIf facts("Choice") = CC_ALREADY Then
            s = s & "  Its " & modFinance.CountText(n, "completed payment transaction was", _
                "completed payment transactions were") & " already in its register."
        End If
    End If

    If CLng(facts("KeptRows")) > 0 Then
        s = s & "  Its " & modFinance.CountText(CLng(facts("KeptRows")), "paid payment", "paid payments") & _
            " before " & MsgDate(facts("FirstRow")) & IIf(CLng(facts("KeptRows")) = 1, " was", " were") & " kept."
    End If
    If facts("Mode") = WM_NEW Then
        s = s & "  Its first payment, " & MsgDate(facts("NextDue")) & ", is on Schedule & Pay Bills."
    ElseIf allPosted Then
        s = s & "  The next payment, " & MsgDate(facts("NextDue")) & ", is on Schedule & Pay Bills."
    End If
    s = s & "  Last payment " & MsgDate(facts("LastRow")) & "."

    ' The balloon is the part of the last scheduled payment that is over
    ' and above a regular payment. The schedule shows only a larger final
    ' row, so the line names it - and says so when it disagrees with the
    ' figure the user copied from the loan papers.
    If CurrentBalloonStructure(ws) <> "" Then
        builtBalloon = modAmortization.GetFinalBalloonAmount(accountID, piPayment)
        statedBalloon = CDbl(Nz(ws.Range(NR_BALLOON_STATED).Value, 0))
        If statedBalloon > 0 And Abs(builtBalloon - statedBalloon) > 1 Then
            isWarning = True
            s = s & "  The schedule's final balloon payment is " & modFinance.FormatMoney(builtBalloon) & _
                ", but your loan papers show " & modFinance.FormatMoney(statedBalloon) & ".  Check the " & _
                "interest rate, payment amount and number of payments."
        Else
            s = s & "  It includes a final balloon payment of " & modFinance.FormatMoney(builtBalloon) & "."
        End If
    End If
    SetupDoneText = s
End Function

Private Function PostCompletedPayments(ByVal scheduleID As String, ByVal untilDate As Date, _
                                       ByRef posted As Long) As Boolean
    ' Posts the loan's scheduled payment one occurrence at a time, the way
    ' Schedule & Pay Bills posts it - each on its own due date, with its
    ' interest, principal and escrow lines, marking its schedule row paid -
    ' until the series' next date reaches untilDate. Returns True when all
    ' were posted; otherwise False, with posted the number that were.
    Dim tbl As ListObject, r As Long, c As Long
    Dim due As Variant, prevDue As Variant, result As String

    PostCompletedPayments = False
    posted = 0
    Set tbl = modFinance.GetTable(modFinance.TBL_SCHEDULED)
    If tbl Is Nothing Then
        Debug.Print "PostCompletedPayments: tbl_ScheduledTrans not found; nothing posted."
        Exit Function
    End If
    c = modFinance.TableColumnNumber(tbl, "NextDueDate")
    If c = 0 Then
        Debug.Print "PostCompletedPayments: tbl_ScheduledTrans has no NextDueDate column; nothing posted."
        Exit Function
    End If
    prevDue = Empty
    Do While posted < 2400
        r = modFinance.FindTableRow(tbl, "ScheduleID", scheduleID)
        If r = 0 Then
            Debug.Print "PostCompletedPayments: " & scheduleID & " not found after " & posted & " posted."
            Exit Function
        End If
        due = tbl.DataBodyRange.Cells(r, c).Value
        If Not IsDate(due) Then
            Debug.Print "PostCompletedPayments: " & scheduleID & " has no next due date after " & posted & " posted."
            Exit Function
        End If
        If CDate(due) >= untilDate Then
            PostCompletedPayments = True
            Exit Function
        End If
        ' A post that left the series date where it was cannot be repeated
        If IsDate(prevDue) Then
            If CDate(due) <= CDate(prevDue) Then
                Debug.Print "PostCompletedPayments: " & scheduleID & "'s due date did not move on from " & _
                            MsgDate(prevDue) & "; no further posts."
                Exit Function
            End If
        End If
        result = modScheduler.PostSingleScheduled(scheduleID, "", CDate(due))
        If result <> "SUCCESS" Then
            Debug.Print "PostCompletedPayments: " & scheduleID & " on " & MsgDate(due) & " returned " & result
            Exit Function
        End If
        posted = posted + 1
        prevDue = due
    Loop
    Debug.Print "PostCompletedPayments: " & scheduleID & " stopped at the limit of " & posted & " posts."
End Function

Private Function ScheduleLoanPayment(ws As Worksheet, ByVal accountID As String, _
                                     ByVal payFromID As String, ByVal firstDue As Date, _
                                     ByRef scheduleID As String, ByRef existed As Boolean) As Boolean
    ' Creates the loan's scheduled payment on Schedule & Pay Bills, or
    ' updates the one it has, from the form: the payer, AutoPay, the
    ' frequency and the total payment (principal and interest plus the
    ' escrow lines), due first on firstDue. The split template is rebuilt
    ' from the loan's saved schedule and escrow items, and the loan's own
    ' next due date follows the series. Returns False, with nothing
    ' written, when the scheduled transactions table is missing.
    Dim tblSched As ListObject
    Dim frequency As String, isAutoPay As Boolean, totalPayment As Double
    Dim acctName As String, loanAnchor As Long

    ScheduleLoanPayment = False
    scheduleID = ""
    existed = False
    Set tblSched = modFinance.GetTable(modFinance.TBL_SCHEDULED)
    If tblSched Is Nothing Then
        Debug.Print "ScheduleLoanPayment: tbl_ScheduledTrans not found; no scheduled payment for " & accountID
        Exit Function
    End If

    frequency = CStr(Nz(ws.Range(NR_PAYMENT_FREQ).Value, "Monthly"))
    If frequency = "" Then frequency = "Monthly"
    isAutoPay = modFinance.IsYesOrTrue(ws.Range(NR_AUTO_PAY).Value)
    totalPayment = modFinance.AsMoney(CDbl(Nz(ws.Range(NR_PI_PAYMENT).Value, 0)) + SumEscrowGrid(ws))
    acctName = modFinance.GetAccountName(accountID)

    ' The scheduled payment steps on the day of the month the loan's
    ' amortization rows fall on, so the two never part.
    loanAnchor = modAmortization.LoanRowsAnchorDay(accountID)

    scheduleID = FindExistingLoanScheduleID(tblSched, accountID)
    If scheduleID <> "" Then
        existed = True
        UpdateExistingSchedule tblSched, scheduleID, payFromID, acctName, _
            totalPayment, firstDue, frequency, isAutoPay, loanAnchor, True
    Else
        scheduleID = CreateNewSchedule(tblSched, accountID, payFromID, acctName, _
            totalPayment, firstDue, frequency, isAutoPay, loanAnchor)
    End If

    RecreateSplitTemplate scheduleID, accountID, GetLoanType(accountID)
    modFinance.SyncAccountNextDueDate accountID, "Amortization Schedule", firstDue
    ScheduleLoanPayment = True
End Function

Public Function LW_SaveHELOC(ByVal accountID As String, ByRef outMsg As String, _
                             Optional ByVal scheduleWanted As Boolean = True) As Boolean
    ' HELOC setup: validate the terms entered on Account Manager and persist
    ' them to tbl_AcctLoan, then create or update the draw-period
    ' interest-only payment schedule. No amortization is generated during
    ' the draw period -- interest accrues on the drawn balance. A new HELOC
    ' starts at opening balance 0; draws are recorded in the Account
    ' Register. Called by AM_Save for a new HELOC and for a draw-period
    ' HELOC whose terms changed (the Loan Wizard is bypassed for HELOCs).
    ' What an existing HELOC already has is kept: its phase, and its
    ' schedule's AutoPay setting, Payment Option and Custom amount. Its
    ' schedule keeps its own series date (a waiting one-time change does not
    ' move it); a stopped one starts again on its first due date on or after
    ' today, so no past payment comes due. With scheduleWanted False (a
    ' closed HELOC) only the terms are saved: no schedule is created,
    ' changed or started.
    '
    ' Returns True and sets outMsg to a confirmation on success; on a validation
    ' failure returns False with outMsg set to the reason. AM_Save shows outMsg
    ' on the Account Manager status line (AM_Status), so this routine writes no
    ' status itself.
    LW_SaveHELOC = False
    outMsg = ""

    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(modFinance.SH_ACCT_MGMT)

    Dim creditLimit As Double, annualRate As Double
    Dim repayTerm As Long, drawEnd As Variant
    creditLimit = CDbl(Nz(ws.Range("AM_LN_CreditLimit").Value, 0))
    annualRate = CDbl(Nz(ws.Range("AM_LN_InterestRate").Value, 0))
    repayTerm = CLng(Nz(ws.Range("AM_LN_RepaymentTerm").Value, 0))
    drawEnd = ws.Range("AM_LN_DrawPeriodEnd").Value

    ' ---- Validate (defensive; AM_Save already validated pre-save, and it
    ' owns the rule that a new or changed draw end date lies ahead) ----
    If Not modAccountMgmt.ValidateHELOCFields(ws, outMsg, False, scheduleWanted) Then Exit Function

    ' ---- The schedule it already has, if any ----
    Dim tblSchedH As ListObject
    Dim existHID As String, existAutoPay As Boolean
    Dim existCustom As Boolean, existAmount As Double
    Dim existActive As Boolean, existSeriesDue As Variant, existRow As Long
    existHID = ""
    existAutoPay = False
    existCustom = False
    existAmount = 0
    existActive = False
    existSeriesDue = Empty
    existRow = 0
    Set tblSchedH = modFinance.GetTable(modFinance.TBL_SCHEDULED)
    If Not tblSchedH Is Nothing Then
        existHID = FindExistingHELOCScheduleID(tblSchedH, accountID)
        If existHID <> "" Then
            Dim sIdx As Long, cSIDh As Long
            cSIDh = tblSchedH.ListColumns("ScheduleID").Index
            For sIdx = 1 To tblSchedH.ListRows.count
                If modFinance.Nz(tblSchedH.ListRows(sIdx).Range.Cells(1, cSIDh).Value, "") = existHID Then
                    existAutoPay = modFinance.IsYesOrTrue(tblSchedH.ListRows(sIdx).Range.Cells(1, _
                        tblSchedH.ListColumns("IsAutoPay").Index).Value)
                    existActive = modFinance.IsYesOrTrue(tblSchedH.ListRows(sIdx).Range.Cells(1, _
                        tblSchedH.ListColumns("IsActive").Index).Value)
                    existSeriesDue = tblSchedH.ListRows(sIdx).Range.Cells(1, _
                        tblSchedH.ListColumns("NextDueDate").Index).Value
                    existRow = sIdx
                    ' A Custom Payment Option keeps its amount (the option
                    ' itself, AmountType, is never rewritten here).
                    If Trim(CStr(modFinance.Nz(tblSchedH.ListRows(sIdx).Range.Cells(1, _
                            tblSchedH.ListColumns("AmountType").Index).Value, ""))) = "Custom" Then
                        existCustom = True
                        existAmount = CDbl(modFinance.Nz(tblSchedH.ListRows(sIdx).Range.Cells(1, _
                            tblSchedH.ListColumns("Amount").Index).Value, 0))
                    End If
                    Exit For
                End If
            Next sIdx
        End If
    End If

    ' ---- Persist to tbl_AcctLoan (data-sheet writes need only BeginBatch) ----
    modFinance.BeginBatch

    Dim tbl As ListObject, i As Long, foundRow As Boolean
    Set tbl = modFinance.GetTable(modFinance.TBL_LOAN)
    If Not tbl Is Nothing Then
        For i = 1 To tbl.ListRows.count
            If modFinance.Nz(tbl.ListRows(i).Range.Cells(1, _
                    tbl.ListColumns("AccountID").Index).Value, "") = accountID Then
                With tbl.ListRows(i).Range
                    .Cells(1, tbl.ListColumns("CreditLimit").Index).Value = modFinance.AsMoney(creditLimit)
                    .Cells(1, tbl.ListColumns("InterestRate").Index).Value = annualRate
                    .Cells(1, tbl.ListColumns("DrawPeriodEndDate").Index).Value = CDate(drawEnd)
                    .Cells(1, tbl.ListColumns("RepaymentTermMonths").Index).Value = repayTerm
                    ' The phase is set once, at the start; a HELOC keeps the
                    ' phase it has reached.
                    If CStr(modFinance.Nz(.Cells(1, tbl.ListColumns("HELOCPhase").Index).Value, "")) = "" Then
                        .Cells(1, tbl.ListColumns("HELOCPhase").Index).Value = "Draw"
                    End If
                    ' Draw-period HELOC: no fixed P&I, no lump-sum disbursement
                    .Cells(1, tbl.ListColumns("MonthlyPayment").Index).Value = 0
                    .Cells(1, tbl.ListColumns("OriginalAmount").Index).Value = 0
                    .Cells(1, tbl.ListColumns("TermMonths").Index).Value = 0
                    .Cells(1, tbl.ListColumns("AmortizationGenerated").Index).Value = False

                    Dim payFromName As String
                    payFromName = CStr(Nz(ws.Range("AM_LN_PayFrom").Value, ""))
                    If payFromName <> "" Then
                        .Cells(1, tbl.ListColumns("PayFromAccountID").Index).Value = _
                            GetAccountIDByName(payFromName)
                    End If
                    ' AutoPay defaults off for a new HELOC; the user enables it
                    ' later in Schedule & Pay Bills, and that choice is kept.
                    If existHID = "" Then
                        .Cells(1, tbl.ListColumns("IsAutoPay").Index).Value = False
                    End If
                End With
                foundRow = True
                Exit For
            End If
        Next i
    End If

    modFinance.EndBatch

    If Not foundRow Then
        outMsg = "Could not find the loan row to update for this account."
        Exit Function
    End If

    ' ---- Create/update the draw-period interest-only payment schedule ----
    Dim payFromIDh As String, freqH As String, nextDueH As Variant
    payFromIDh = GetAccountIDByName(CStr(modFinance.Nz(ws.Range("AM_LN_PayFrom").Value, "")))
    freqH = CStr(modFinance.Nz(ws.Range("AM_LN_Frequency").Value, "Monthly"))
    If freqH = "" Then freqH = "Monthly"
    nextDueH = ws.Range("AM_LN_NextDueDate").Value
    ' A new HELOC has no live schedule yet, so NextDueDate (read from the live
    ' schedule) is blank -- fall back to the First Payment Date the user entered.
    ' Without this the schedule could never be created, which kept NextDueDate
    ' blank, a chicken-and-egg.
    If Not IsDate(nextDueH) Then nextDueH = ws.Range("AM_LN_FirstPaymentDate").Value
    ' A schedule it already has keeps its own series date: the form shows a
    ' waiting one-time change's date, or nothing for a stopped schedule.
    If existHID <> "" And IsDate(existSeriesDue) Then nextDueH = CDate(existSeriesDue)
    Dim restartedOn As Variant, restartOk As Boolean, onceCleared As Boolean
    restartedOn = Empty
    restartOk = True
    onceCleared = False
    If scheduleWanted And payFromIDh <> "" And IsDate(nextDueH) Then
        modFinance.BeginBatch
        If Not tblSchedH Is Nothing Then
            Dim seedIntH As Double
            seedIntH = modFinance.GetHELOCInterestPayment(accountID, freqH)
            ' The payment falls on the date's day of the month; an unchanged
            ' date and frequency keep the anchor the schedule has.
            If existHID = "" Then
                CreateHELOCSchedule tblSchedH, accountID, payFromIDh, _
                    modFinance.GetAccountName(accountID), seedIntH, _
                    CDate(nextDueH), freqH, False, 0
            Else
                ' A stopped schedule starts again on its first due date on or
                ' after today, on the day of the month it had.
                Dim anchorH As Long, stepsH As Long, prevDueH As Date
                anchorH = 0
                If Not existActive And existRow > 0 Then
                    anchorH = modFinance.FillScheduleAnchor(tblSchedH.ListRows(existRow).Range, tblSchedH)
                    stepsH = 0
                    Do While DateValue(CDate(nextDueH)) < Date
                        prevDueH = CDate(nextDueH)
                        nextDueH = modFinance.CalculateNextDueDate(prevDueH, freqH, anchorH)
                        stepsH = stepsH + 1
                        If CDate(nextDueH) <= prevDueH Or stepsH > 1000 Then
                            Debug.Print "LW_SaveHELOC: " & existHID & " could not be stepped past today; " & _
                                        "it stays stopped."
                            restartOk = False
                            Exit Do
                        End If
                    Loop
                    If restartOk Then
                        restartedOn = CDate(nextDueH)
                        ' A one-time change waiting for a payment that was
                        ' passed over goes with it.
                        If IsDate(existSeriesDue) Then
                            If DateValue(CDate(nextDueH)) > DateValue(CDate(existSeriesDue)) Then
                                onceCleared = ClearOneTimeChange(tblSchedH, existRow, existHID)
                            End If
                        End If
                    End If
                End If
                ' The schedule keeps its Payment Option; a Custom one keeps
                ' its amount, the others take today's interest as the seed.
                If existCustom Then seedIntH = existAmount
                If restartOk Then
                    UpdateExistingSchedule tblSchedH, existHID, payFromIDh, _
                        modFinance.GetAccountName(accountID), seedIntH, _
                        CDate(nextDueH), freqH, existAutoPay, anchorH, False
                End If
                ' The loan's own record shows the date it starts again on
                If IsDate(restartedOn) Then
                    modFinance.SyncAccountNextDueDate accountID, "HELOC", CDate(restartedOn)
                End If
            End If
        End If
        modFinance.EndBatch
    End If

    If Not scheduleWanted Then
        outMsg = "HELOC terms updated.  Draw period ends on " & _
            modFinance.FormatDateShort(CDate(drawEnd)) & " (limit " & _
            modFinance.FormatMoneyWhole(creditLimit) & ")."
    ElseIf existHID = "" Then
        outMsg = "HELOC setup complete and payments scheduled.  Draw period ends on " & _
            modFinance.FormatDateShort(CDate(drawEnd)) & " (limit " & _
            modFinance.FormatMoneyWhole(creditLimit) & ").  Record draws in the Account Register."
    ElseIf IsDate(restartedOn) Then
        outMsg = "HELOC terms updated.  Draw period ends on " & _
            modFinance.FormatDateShort(CDate(drawEnd)) & " (limit " & _
            modFinance.FormatMoneyWhole(creditLimit) & "); its scheduled payment, which had been " & _
            "stopped, starts again on " & modFinance.FormatDateShort(CDate(restartedOn)) & "."
        If onceCleared Then outMsg = outMsg & "  The one-time change you had made to it was cleared."
    Else
        outMsg = "HELOC terms updated.  Draw period ends on " & _
            modFinance.FormatDateShort(CDate(drawEnd)) & " (limit " & _
            modFinance.FormatMoneyWhole(creditLimit) & "); its scheduled payment was kept."
    End If
    LW_SaveHELOC = True
End Function

' ------------------------------------------------------------
' ClearOneTimeChange - empties the one-time change waiting on a scheduled
' transaction (the NextOnce columns of row rowIndex of tbl_ScheduledTrans,
' and its one-time split lines), as posting that payment would, and
' returns True. Nothing is written, and False returned, when no one-time
' change is waiting.
' ------------------------------------------------------------
Private Function ClearOneTimeChange(tbl As ListObject, ByVal rowIndex As Long, _
                                    ByVal scheduleID As String) As Boolean
    Dim cols As Variant, k As Long, c As Long, i As Long
    Dim tblSplits As ListObject

    ClearOneTimeChange = False
    c = modFinance.TableColumnNumber(tbl, "NextOnceActive")
    If c = 0 Then Exit Function
    If Not modFinance.IsYesOrTrue(tbl.ListRows(rowIndex).Range.Cells(1, c).Value) Then Exit Function
    tbl.ListRows(rowIndex).Range.Cells(1, c).Value = False
    ClearOneTimeChange = True
    cols = Array("NextOnceAmount", "NextOncePayee", "NextOnceMemo", "NextOnceDueDate", _
                 "NextOnceAccount", "NextOnceCategory", "NextOnceAmountType")
    For k = LBound(cols) To UBound(cols)
        c = modFinance.TableColumnNumber(tbl, CStr(cols(k)))
        If c > 0 Then tbl.ListRows(rowIndex).Range.Cells(1, c).Value = ""
    Next k
    Debug.Print "ClearOneTimeChange: " & scheduleID & "'s waiting one-time change was cleared."

    Set tblSplits = modFinance.GetTable("tbl_NextOnceSplits")
    If tblSplits Is Nothing Then Exit Function
    c = modFinance.TableColumnNumber(tblSplits, "ScheduleID")
    If c = 0 Then Exit Function
    For i = tblSplits.ListRows.count To 1 Step -1
        If modFinance.CellKey(tblSplits.ListRows(i).Range.Cells(1, c).Value) = scheduleID Then
            tblSplits.ListRows(i).Delete
        End If
    Next i
End Function

' ============================================================
' SCHEDULE HELPERS
' ============================================================

Private Function FindExistingLoanScheduleID(tbl As ListObject, _
                                             ByVal accountID As String) As String
    ' Finds existing scheduled transaction linked to this loan account.
    FindExistingLoanScheduleID = ""
    Dim cLinkedDebt As Long, cSID As Long, cDebtType As Long, i As Long
    cLinkedDebt = tbl.ListColumns("LinkedDebtAccountID").Index
    cSID = tbl.ListColumns("ScheduleID").Index
    cDebtType = tbl.ListColumns("DebtPaymentType").Index

    For i = 1 To tbl.ListRows.count
        If modFinance.Nz(tbl.ListRows(i).Range.Cells(1, cLinkedDebt).Value, "") = accountID And _
           modFinance.Nz(tbl.ListRows(i).Range.Cells(1, cDebtType).Value, "") = "Amortization Schedule" Then
            FindExistingLoanScheduleID = CStr(modFinance.Nz( _
                tbl.ListRows(i).Range.Cells(1, cSID).Value, ""))
            Exit Function
        End If
    Next i
End Function

Private Sub UpdateExistingSchedule(tbl As ListObject, ByVal scheduleID As String, _
        ByVal payFromID As String, ByVal acctName As String, _
        ByVal totalPayment As Double, ByVal nextDueDate As Date, _
        ByVal frequency As String, ByVal isAutoPay As Boolean, _
        ByVal anchorDay As Long, ByVal forceAnchor As Boolean)
    ' anchorDay: the day of the month the payment falls on (0 = the day of
    ' nextDueDate). forceAnchor writes it even when the date and the
    ' frequency are unchanged (a loan, whose anchor comes from its rows).
    Dim cSID As Long, i As Long
    cSID = tbl.ListColumns("ScheduleID").Index
    For i = 1 To tbl.ListRows.count
        If modFinance.Nz(tbl.ListRows(i).Range.Cells(1, cSID).Value, "") = scheduleID Then
            With tbl.ListRows(i).Range
                .Cells(1, tbl.ListColumns("AccountID").Index).Value = payFromID
                .Cells(1, tbl.ListColumns("PayeeName").Index).Value = acctName
                .Cells(1, tbl.ListColumns("Amount").Index).Value = modFinance.AsMoney(totalPayment)
                .Cells(1, tbl.ListColumns("IsAutoPay").Index).Value = isAutoPay
                .Cells(1, tbl.ListColumns("IsActive").Index).Value = True
            End With
            modFinance.SetScheduleDates tbl.ListRows(i).Range, tbl, nextDueDate, frequency, _
                                        anchorDay, forceAnchor
            Exit For
        End If
    Next i
End Sub

Private Function CreateNewSchedule(tbl As ListObject, ByVal accountID As String, _
        ByVal payFromID As String, ByVal acctName As String, _
        ByVal totalPayment As Double, ByVal nextDueDate As Date, _
        ByVal frequency As String, ByVal isAutoPay As Boolean, _
        ByVal anchorDay As Long) As String
    ' anchorDay: the day of the month the loan's rows fall on (0 = the day
    ' of nextDueDate).

    Dim scheduleID As String
    scheduleID = modFinance.GetNextScheduleID()

    Dim newRow As ListRow
    Set newRow = tbl.ListRows.Add
    With newRow.Range
        .Cells(1, tbl.ListColumns("ScheduleID").Index).Value = scheduleID
        .Cells(1, tbl.ListColumns("SourceType").Index).Value = "Amortization Schedule"
        .Cells(1, tbl.ListColumns("AccountID").Index).Value = payFromID
        .Cells(1, tbl.ListColumns("PayeeName").Index).Value = acctName
        .Cells(1, tbl.ListColumns("Amount").Index).Value = modFinance.AsMoney(totalPayment)
        .Cells(1, tbl.ListColumns("IsActive").Index).Value = True
        .Cells(1, tbl.ListColumns("IsAutoPay").Index).Value = isAutoPay
        .Cells(1, tbl.ListColumns("Memo").Index).Value = "Loan Payment"
        .Cells(1, tbl.ListColumns("LinkedDebtAccountID").Index).Value = accountID
        .Cells(1, tbl.ListColumns("DebtPaymentType").Index).Value = "Amortization Schedule"
        .Cells(1, tbl.ListColumns("CreatedDate").Index).Value = Date
        On Error Resume Next
        .Cells(1, tbl.ListColumns("DestinationAccountID").Index).Value = accountID
        On Error GoTo 0
    End With
    modFinance.SetScheduleDates newRow.Range, tbl, nextDueDate, frequency, anchorDay, True

    CreateNewSchedule = scheduleID
End Function

Private Function FindExistingHELOCScheduleID(tbl As ListObject, _
                                              ByVal accountID As String) As String
    ' Finds the interest-only scheduled transaction linked to this HELOC.
    FindExistingHELOCScheduleID = ""
    Dim cLinkedDebt As Long, cSID As Long, cDebtType As Long, i As Long
    cLinkedDebt = tbl.ListColumns("LinkedDebtAccountID").Index
    cSID = tbl.ListColumns("ScheduleID").Index
    cDebtType = tbl.ListColumns("DebtPaymentType").Index
    For i = 1 To tbl.ListRows.count
        If modFinance.Nz(tbl.ListRows(i).Range.Cells(1, cLinkedDebt).Value, "") = accountID And _
           modFinance.Nz(tbl.ListRows(i).Range.Cells(1, cDebtType).Value, "") = "HELOC" Then
            FindExistingHELOCScheduleID = CStr(modFinance.Nz( _
                tbl.ListRows(i).Range.Cells(1, cSID).Value, ""))
            Exit Function
        End If
    Next i
End Function

' ------------------------------------------------------------
' HELOCDrawPaymentDue - True when the HELOC's draw-period payment is due
' today or earlier and has not been posted or skipped: the repayment period
' does not begin until it is, or its first payment would be dated on that
' past due date and charge principal and interest for a period that owed
' only interest. A draw-period payment is one due no later than a month
' after the draw period ends (it pays the last month's interest); a payment
' due after that falls in the repayment period and does not hold the
' switch. The HELOC's active interest-only schedule is the one read.
' ------------------------------------------------------------
Public Function HELOCDrawPaymentDue(ByVal accountID As String) As Boolean
    Dim tbl As ListObject, tblLoan As ListObject
    Dim r As Long, lr As Long
    Dim dueV As Variant, drawEndV As Variant

    HELOCDrawPaymentDue = False
    If Len(Trim(accountID)) = 0 Then Exit Function
    Set tbl = modFinance.GetTable(modFinance.TBL_SCHEDULED)
    If tbl Is Nothing Then
        Debug.Print "HELOCDrawPaymentDue: the scheduled transactions table was not found."
        Exit Function
    End If

    dueV = Empty
    For r = 1 To tbl.ListRows.count
        With tbl.ListRows(r).Range
            If modFinance.CellKey(.Cells(1, tbl.ListColumns("LinkedDebtAccountID").Index).Value) = accountID And _
               modFinance.CellKey(.Cells(1, tbl.ListColumns("DebtPaymentType").Index).Value) = "HELOC" And _
               modFinance.IsYesOrTrue(.Cells(1, tbl.ListColumns("IsActive").Index).Value) Then
                dueV = .Cells(1, tbl.ListColumns("NextDueDate").Index).Value
                If modFinance.IsYesOrTrue(.Cells(1, tbl.ListColumns("NextOnceActive").Index).Value) Then
                    If IsDate(.Cells(1, tbl.ListColumns("NextOnceDueDate").Index).Value) Then
                        dueV = .Cells(1, tbl.ListColumns("NextOnceDueDate").Index).Value
                    End If
                End If
                Exit For
            End If
        End With
    Next r
    If Not IsDate(dueV) Then Exit Function
    If DateValue(CDate(dueV)) > Date Then Exit Function

    ' A payment due more than a month after the draw period ended is a
    ' repayment-period payment.
    Set tblLoan = modFinance.GetTable(modFinance.TBL_LOAN)
    If Not tblLoan Is Nothing Then
        lr = modFinance.FindTableRow(tblLoan, "AccountID", accountID)
        If lr > 0 Then
            drawEndV = tblLoan.DataBodyRange.Cells(lr, tblLoan.ListColumns("DrawPeriodEndDate").Index).Value
            If IsDate(drawEndV) Then
                If DateValue(CDate(dueV)) > DateAdd("m", 1, DateValue(CDate(drawEndV))) Then Exit Function
            End If
        End If
    End If
    HELOCDrawPaymentDue = True
End Function

Private Function CreateHELOCSchedule(tbl As ListObject, ByVal accountID As String, _
        ByVal payFromID As String, ByVal acctName As String, _
        ByVal interestAmt As Double, ByVal nextDueDate As Date, _
        ByVal frequency As String, ByVal isAutoPay As Boolean, _
        ByVal anchorDay As Long) As String
    ' Creates the draw-period interest-only scheduled payment for a HELOC.
    ' AmountType "HELOC Interest" is resolved live at grid/edit/post time via
    ' modFinance.GetHELOCInterestPayment, so the stored Amount is only a seed.
    ' No split template by default - principal paydown is added on demand.
    ' anchorDay: the day of the month the payment falls on (0 = the day of
    ' nextDueDate).
    Dim scheduleID As String
    scheduleID = modFinance.GetNextScheduleID()
    Dim newRow As ListRow
    Set newRow = tbl.ListRows.Add
    With newRow.Range
        .Cells(1, tbl.ListColumns("ScheduleID").Index).Value = scheduleID
        .Cells(1, tbl.ListColumns("SourceType").Index).Value = "HELOC"
        .Cells(1, tbl.ListColumns("AccountID").Index).Value = payFromID
        .Cells(1, tbl.ListColumns("PayeeName").Index).Value = acctName
        .Cells(1, tbl.ListColumns("Amount").Index).Value = modFinance.AsMoney(interestAmt)
        .Cells(1, tbl.ListColumns("AmountType").Index).Value = "HELOC Interest"
        .Cells(1, tbl.ListColumns("CategoryID").Index).Value = modFinance.CAT_INTEREST_HELOC
        .Cells(1, tbl.ListColumns("IsActive").Index).Value = True
        .Cells(1, tbl.ListColumns("IsAutoPay").Index).Value = isAutoPay
        .Cells(1, tbl.ListColumns("Memo").Index).Value = "HELOC Interest Payment"
        .Cells(1, tbl.ListColumns("LinkedDebtAccountID").Index).Value = accountID
        .Cells(1, tbl.ListColumns("DebtPaymentType").Index).Value = "HELOC"
        .Cells(1, tbl.ListColumns("CreatedDate").Index).Value = Date
    End With
    modFinance.SetScheduleDates newRow.Range, tbl, nextDueDate, frequency, anchorDay
    CreateHELOCSchedule = scheduleID
End Function

Private Sub RecreateSplitTemplate(ByVal scheduleID As String, _
                                   ByVal accountID As String, _
                                   ByVal loanType As String)
    ' Deletes existing template lines and recreates from LW state.
    Dim tbl As ListObject
    Set tbl = modFinance.GetTable(modFinance.TBL_SPLIT_TEMPLATES)
    If tbl Is Nothing Then Exit Sub

    ' Delete existing
    Dim cSched As Long, i As Long
    cSched = tbl.ListColumns("ScheduleID").Index
    For i = tbl.ListRows.count To 1 Step -1
        If modFinance.Nz(tbl.ListRows(i).Range.Cells(1, cSched).Value, "") = scheduleID Then
            tbl.ListRows(i).Delete
        End If
    Next i

    Dim ws As Worksheet
    Set ws = GetWS()

    Dim sortOrder As Long
    sortOrder = 10

    Dim interestCatID As String
    interestCatID = GetInterestCategoryID(loanType)

    ' Principal line
    Dim newRow As ListRow
    Set newRow = tbl.ListRows.Add
    With newRow.Range
        .Cells(1, tbl.ListColumns("TemplateLineID").Index).Value = modFinance.GetNextTemplateLineID()
        .Cells(1, tbl.ListColumns("ScheduleID").Index).Value = scheduleID
        .Cells(1, tbl.ListColumns("CategoryID").Index).Value = CAT_LOAN_PRINCIPAL
        .Cells(1, tbl.ListColumns("Description").Index).Value = "Principal"
        .Cells(1, tbl.ListColumns("AmountType").Index).Value = "Calculated"
        .Cells(1, tbl.ListColumns("SortOrder").Index).Value = sortOrder
        .Cells(1, tbl.ListColumns("IsActive").Index).Value = True
        .Cells(1, tbl.ListColumns("LineType").Index).Value = "Principal"
        .Cells(1, tbl.ListColumns("TargetAccountID").Index).Value = accountID
        .Cells(1, tbl.ListColumns("SourceField").Index).Value = "Amortization"
    End With
    sortOrder = sortOrder + 10

    ' Interest line
    Set newRow = tbl.ListRows.Add
    With newRow.Range
        .Cells(1, tbl.ListColumns("TemplateLineID").Index).Value = modFinance.GetNextTemplateLineID()
        .Cells(1, tbl.ListColumns("ScheduleID").Index).Value = scheduleID
        .Cells(1, tbl.ListColumns("CategoryID").Index).Value = interestCatID
        .Cells(1, tbl.ListColumns("Description").Index).Value = "Interest"
        .Cells(1, tbl.ListColumns("AmountType").Index).Value = "Calculated"
        .Cells(1, tbl.ListColumns("SortOrder").Index).Value = sortOrder
        .Cells(1, tbl.ListColumns("IsActive").Index).Value = True
        .Cells(1, tbl.ListColumns("LineType").Index).Value = "Interest"
        .Cells(1, tbl.ListColumns("SourceField").Index).Value = "Amortization"
    End With
    sortOrder = sortOrder + 10

    ' Escrow lines from tbl_EscrowItems
    Dim escrowItems As Collection
    Set escrowItems = modEscrow.GetEscrowItemsForAccount(accountID, True)
    Dim item As Object
    For Each item In escrowItems
        Set newRow = tbl.ListRows.Add
        With newRow.Range
            .Cells(1, tbl.ListColumns("TemplateLineID").Index).Value = modFinance.GetNextTemplateLineID()
            .Cells(1, tbl.ListColumns("ScheduleID").Index).Value = scheduleID
            .Cells(1, tbl.ListColumns("CategoryID").Index).Value = item("CategoryID")
            .Cells(1, tbl.ListColumns("Description").Index).Value = item("Description")
            .Cells(1, tbl.ListColumns("AmountType").Index).Value = "Fixed"
            .Cells(1, tbl.ListColumns("FixedAmount").Index).Value = modFinance.AsMoney(item("EffectiveMonthly"))
            .Cells(1, tbl.ListColumns("SortOrder").Index).Value = sortOrder
            .Cells(1, tbl.ListColumns("IsActive").Index).Value = True
            .Cells(1, tbl.ListColumns("LineType").Index).Value = "Escrow"
            .Cells(1, tbl.ListColumns("SourceField").Index).Value = "Escrow"
        End With
        sortOrder = sortOrder + 10
    Next item
End Sub

' ============================================================
' HELOC DRAW -> REPAYMENT TRANSITION
' ============================================================

Public Function LW_BeginHELOCRepayment(ByVal accountID As String, _
                                        ByRef outMsg As String) As Boolean
    ' Transitions a HELOC from the interest-only Draw phase to the amortizing
    ' Repayment phase: generates amortization on the CURRENT drawn balance over
    ' RepaymentTermMonths via the existing engine, installs the P&I split
    ' template, and flips HELOCPhase to "Repayment". A HELOC that owes nothing
    ' (a zero balance or a credit) is closed out (phase Repayment, the
    ' interest-only schedule deactivated, no amortization). Called by
    ' CheckHELOCTransitions (date-driven at open) and
    ' by Account Manager's Begin Repayment Period button.
    ' Returns True + a confirmation in outMsg, or False + the reason. Writes no
    ' status itself (so the caller can show outMsg on its own sheet).
    LW_BeginHELOCRepayment = False
    outMsg = ""
    If accountID = "" Then outMsg = "No account specified.": Exit Function

    Dim tbl As ListObject
    Set tbl = modFinance.GetTable(modFinance.TBL_LOAN)
    If tbl Is Nothing Then outMsg = "Loan table not found.": Exit Function

    ' ---- Locate the loan row + read terms ----
    Dim loanRow As Range, i As Long
    Set loanRow = Nothing
    For i = 1 To tbl.ListRows.count
        If modFinance.Nz(tbl.ListRows(i).Range.Cells(1, _
                tbl.ListColumns("AccountID").Index).Value, "") = accountID Then
            Set loanRow = tbl.ListRows(i).Range
            Exit For
        End If
    Next i
    If loanRow Is Nothing Then outMsg = "Loan row not found.": Exit Function

    Dim loanType As String, phase As String
    loanType = UCase(Trim(CStr(modFinance.Nz(loanRow.Cells(1, _
                   tbl.ListColumns("LoanType").Index).Value, ""))))
    phase = CStr(modFinance.Nz(loanRow.Cells(1, _
                   tbl.ListColumns("HELOCPhase").Index).Value, ""))
    If loanType <> "HELOC" Then outMsg = "That account is not a HELOC.": Exit Function
    If phase = "Repayment" Then
        outMsg = "This HELOC is already in its repayment period."
        Exit Function
    End If

    Dim annualRate As Double, repayTerm As Long, drawEnd As Variant
    annualRate = CDbl(modFinance.Nz(loanRow.Cells(1, _
                   tbl.ListColumns("InterestRate").Index).Value, 0))
    repayTerm = CLng(modFinance.Nz(loanRow.Cells(1, _
                   tbl.ListColumns("RepaymentTermMonths").Index).Value, 0))
    drawEnd = loanRow.Cells(1, tbl.ListColumns("DrawPeriodEndDate").Index).Value

    ' ---- Locate the interest-only schedule (freq, NextDueDate, template) ----
    Dim tblSched As ListObject
    Set tblSched = modFinance.GetTable(modFinance.TBL_SCHEDULED)
    Dim schedID As String, freq As String, startDate As Date, haveStart As Boolean
    Dim schedRowRng As Range
    Dim repayAnchor As Long
    schedID = "": freq = "Monthly": haveStart = False
    Set schedRowRng = Nothing
    If Not tblSched Is Nothing Then
        schedID = FindExistingHELOCScheduleID(tblSched, accountID)
        If schedID <> "" Then
            Dim j As Long, cSID As Long
            cSID = tblSched.ListColumns("ScheduleID").Index
            For j = 1 To tblSched.ListRows.count
                If CStr(modFinance.Nz(tblSched.ListRows(j).Range.Cells(1, cSID).Value, "")) = schedID Then
                    Set schedRowRng = tblSched.ListRows(j).Range
                    freq = CStr(modFinance.Nz(schedRowRng.Cells(1, _
                               tblSched.ListColumns("Frequency").Index).Value, "Monthly"))
                    If freq = "" Then freq = "Monthly"
                    Dim ndv As Variant
                    ndv = schedRowRng.Cells(1, tblSched.ListColumns("NextDueDate").Index).Value
                    If IsDate(ndv) Then startDate = CDate(ndv): haveStart = True
                    ' The repayment rows keep the payment's day of the month.
                    repayAnchor = modFinance.AnchorDayFrom( _
                        schedRowRng.Cells(1, tblSched.ListColumns("AnchorDay").Index).Value, ndv)
                    Exit For
                End If
            Next j
        End If
    End If
    If Not haveStart Then
        If IsDate(drawEnd) Then startDate = DateAdd("m", 1, CDate(drawEnd)) Else startDate = Date
    End If

    ' ---- Current drawn balance (positive while owed, below zero in credit) ----
    Dim balance As Double
    balance = modFinance.AsMoney(modFinance.GetAccountBalance(accountID))

    ' A draw-period payment still due is posted or skipped first (a HELOC
    ' that owes nothing has none to pay and moves on as it is).
    If balance > 0 And HELOCDrawPaymentDue(accountID) Then
        outMsg = "Post or skip " & modFinance.GetAccountName(accountID) & _
                 "'s past-due payment on Schedule & Pay Bills first."
        Exit Function
    End If

    ' ---- Nothing owed (a zero balance or a credit): close-out ----
    If balance <= 0 Then
        modFinance.BeginBatch
        With loanRow
            .Cells(1, tbl.ListColumns("HELOCPhase").Index).Value = "Repayment"
            .Cells(1, tbl.ListColumns("AmortizationGenerated").Index).Value = False
            .Cells(1, tbl.ListColumns("MonthlyPayment").Index).Value = 0
        End With
        If Not schedRowRng Is Nothing Then
            schedRowRng.Cells(1, tblSched.ListColumns("IsActive").Index).Value = False
        End If
        ' Defensive: clear any stale amortization rows + P&I template lines
        ' (normally none for a HELOC that owes nothing, but a re-used account may).
        modAmortization.DeleteAmortizationForAccount accountID
        If schedID <> "" Then
            Dim tmplT As ListObject
            Set tmplT = modFinance.GetTable(modFinance.TBL_SPLIT_TEMPLATES)
            If Not tmplT Is Nothing Then
                Dim cTS As Long, tT As Long
                cTS = tmplT.ListColumns("ScheduleID").Index
                For tT = tmplT.ListRows.count To 1 Step -1
                    If modFinance.Nz(tmplT.ListRows(tT).Range.Cells(1, cTS).Value, "") = schedID Then
                        tmplT.ListRows(tT).Delete
                    End If
                Next tT
            End If
        End If
        modFinance.EndBatch
        outMsg = "HELOC " & modFinance.GetAccountName(accountID) & _
            " reached the end of its draw period with no outstanding balance, " & _
            "so it was moved to the repayment period and its payment schedule was " & _
            "turned off.  No repayment amortization was needed."
        ' The Dashboard says so on the day the reminder first appears
        modAmortization.QueueHELOCRepaymentReminder accountID
        LW_BeginHELOCRepayment = True
        Exit Function
    End If

    ' ---- Guard the term before the engine (avoids its MsgBox at open) ----
    If repayTerm <= 0 Then
        outMsg = "This HELOC has no repayment term set (RepaymentTermMonths).  " & _
                 "Set it in Account Manager, then transition again."
        Exit Function
    End If

    ' ---- Generate amortization on the current balance, then write back ----
    modFinance.BeginBatch

    Dim ok As Boolean
    ok = modAmortization.GenerateAmortizationSchedule( _
            accountID, True, balance, annualRate, repayTerm, -1, _
            freq, startDate, 0, False, repayAnchor)

    If ok Then
        Dim pmt As Double
        pmt = modAmortization.CalculatePayment(balance, annualRate, repayTerm, freq)

        With loanRow
            .Cells(1, tbl.ListColumns("HELOCPhase").Index).Value = "Repayment"
            .Cells(1, tbl.ListColumns("MonthlyPayment").Index).Value = modFinance.AsMoney(pmt)
            .Cells(1, tbl.ListColumns("OriginalAmount").Index).Value = modFinance.AsMoney(balance)
            .Cells(1, tbl.ListColumns("TermMonths").Index).Value = repayTerm
            .Cells(1, tbl.ListColumns("FirstPaymentDate").Index).Value = startDate
            .Cells(1, tbl.ListColumns("NextDueDate").Index).Value = startDate
            ' Engine already set AmortizationGenerated / AmortizationGeneratedDate /
            ' Frequency / PaymentsMade.
        End With

        ' Install the P&I "Calculated" split template so the loan poster builds
        ' Principal + Interest from the amortization rows. "HELOC" -> CAT-000067.
        If schedID <> "" Then RecreateSplitTemplate schedID, accountID, "HELOC"

        ' Make the schedule row read like a loan payment: a repayment-period
        ' memo, a blank top-level CategoryID (the P&I categories live on the
        ' split template now, so the grid Category shows blank like other
        ' loans), and the repayment payment as the series amount, so the
        ' forecast and the schedule-based budget price it right from today
        ' (the draw-period interest seed would otherwise stay).
        If Not schedRowRng Is Nothing Then
            schedRowRng.Cells(1, tblSched.ListColumns("Memo").Index).Value = "HELOC Payment"
            schedRowRng.Cells(1, tblSched.ListColumns("CategoryID").Index).Value = ""
            schedRowRng.Cells(1, tblSched.ListColumns("Amount").Index).Value = modFinance.AsMoney(pmt)
        End If
    End If

    modFinance.EndBatch

    If Not ok Then
        ' The engine has already said why; at open the step is also named
        ' in the message the open ends with.
        modFinance.OpenStepReport "note", "the HELOC repayment check"
        outMsg = "The repayment schedule for this HELOC could not be created."
        Exit Function
    End If

    Dim scheduledVerb As String
    If repayTerm = 1 Then
        scheduledVerb = " was"
    Else
        scheduledVerb = " were"
    End If
    outMsg = "HELOC " & modFinance.GetAccountName(accountID) & _
        " has entered its repayment period.  " & modFinance.PaymentCountText(repayTerm) & _
        " of about " & modFinance.FormatMoney(modAmortization.CalculatePayment( _
        balance, annualRate, repayTerm, freq)) & _
        scheduledVerb & " scheduled on a balance of " & modFinance.FormatMoney(balance) & _
        ".  Further draws are no longer part of the draw period."
    ' The Dashboard says so on the day the reminder first appears
    modAmortization.QueueHELOCRepaymentReminder accountID
    LW_BeginHELOCRepayment = True
End Function

Public Sub CheckHELOCTransitions()
    ' Date-driven HELOC lifecycle sweep, run at workbook open before AutoPost
    ' and again after it (a HELOC whose draw-period payment was due waits for
    ' the posting).
    '  - Draw phase + draw period ended -> transition to repayment.
    '  - Repayment phase + nothing owed (a zero balance or a credit) -> its
    '    scheduled payment is turned off (EndRepaidHELOCSchedule), so a repaid
    '    HELOC stops appearing as due and cannot be posted. Loans have their
    '    own paid-off check (EndRetiredLoanSchedules), which leaves HELOCs
    '    alone. Amortization rows are left as history.
    Dim tbl As ListObject
    Set tbl = modFinance.GetTable(modFinance.TBL_LOAN)
    If tbl Is Nothing Then Exit Sub
    If tbl.ListRows.count = 0 Then Exit Sub

    Dim todayDate As Date
    On Error Resume Next
    todayDate = CDate(ThisWorkbook.names("Config_TodayNonVol").RefersToRange.Value)
    On Error GoTo 0
    If todayDate = 0 Then todayDate = Date

    Dim cAcct As Long, cType As Long, cPhase As Long, cDrawEnd As Long
    cAcct = tbl.ListColumns("AccountID").Index
    cType = tbl.ListColumns("LoanType").Index
    cPhase = tbl.ListColumns("HELOCPhase").Index
    cDrawEnd = tbl.ListColumns("DrawPeriodEndDate").Index

    Dim tmplRow As Long
    tmplRow = modFinance.DetectTemplateRow(tbl)

    Dim transitionIDs As Collection, payoffIDs As Collection
    Set transitionIDs = New Collection
    Set payoffIDs = New Collection

    Dim i As Long
    For i = 1 To tbl.ListRows.count
        If i <> tmplRow Then
            Dim r As Range
            Set r = tbl.ListRows(i).Range
            If UCase(Trim(CStr(modFinance.Nz(r.Cells(1, cType).Value, "")))) = "HELOC" Then
                Dim ph As String, aid As String
                ph = CStr(modFinance.Nz(r.Cells(1, cPhase).Value, ""))
                aid = CStr(modFinance.Nz(r.Cells(1, cAcct).Value, ""))
                If ph = "Draw" Then
                    Dim dv As Variant
                    dv = r.Cells(1, cDrawEnd).Value
                    If IsDate(dv) Then
                        If todayDate >= CDate(dv) Then
                            ' Not while a draw-period payment is due: the
                            ' open's posting runs first and this check runs
                            ' again after it.
                            If modFinance.AsMoney(modFinance.GetAccountBalance(aid)) > 0 And _
                               HELOCDrawPaymentDue(aid) Then
                                Debug.Print "CheckHELOCTransitions: " & aid & " waits for its draw-period " & _
                                            "payment due on or before today to be posted or skipped."
                            Else
                                transitionIDs.Add aid
                            End If
                        End If
                    End If
                ElseIf ph = "Repayment" Then
                    If modFinance.AsMoney(modFinance.GetAccountBalance(aid)) <= 0 Then payoffIDs.Add aid
                End If
            End If
        End If
    Next i

    ' --- Transitions (one HELOC's failure does not stop the others) ---
    Dim k As Long, msg As String, okT As Boolean
    For k = 1 To transitionIDs.count
        msg = ""
        okT = BeginRepaymentAtOpen(CStr(transitionIDs(k)), msg)
        Debug.Print "CheckHELOCTransitions(transition): " & CStr(transitionIDs(k)) & " -> " & okT & " : " & msg
    Next k

    ' --- Payoffs: turn off the schedule of a HELOC that owes nothing ---
    For k = 1 To payoffIDs.count
        EndRepaidHELOCSchedule CStr(payoffIDs(k))
    Next k
End Sub

' ------------------------------------------------------------
' EndRepaidHELOCSchedule - a HELOC in its repayment period that owes
' nothing: its scheduled payment is turned off, so it stops appearing as
' due and cannot be posted. The open's HELOC check runs it for every such
' HELOC. A payment that leaves the HELOC owing nothing runs it too (a post
' from Schedule & Pay Bills, AutoPay, Post All Due, or Import Bank Records'
' Post Row), as does a post of one whose schedule has no payment left. The
' amortization rows stay as history. Returns True when a schedule was
' turned off.
' ------------------------------------------------------------
Public Function EndRepaidHELOCSchedule(ByVal accountID As String) As Boolean
    Dim tbl As ListObject, tblSched As ListObject
    Dim i As Long, j As Long
    Dim cSID As Long, cActive As Long
    Dim phase As String, sid As String
    Dim found As Boolean

    EndRepaidHELOCSchedule = False
    If Trim(accountID) = "" Then Exit Function

    Set tbl = modFinance.GetTable(modFinance.TBL_LOAN)
    Set tblSched = modFinance.GetTable(modFinance.TBL_SCHEDULED)
    If tbl Is Nothing Or tblSched Is Nothing Then
        Debug.Print "EndRepaidHELOCSchedule: a loan or schedule table was not found; nothing ended."
        Exit Function
    End If

    For i = 1 To tbl.ListRows.count
        If CStr(modFinance.Nz(tbl.ListRows(i).Range.Cells(1, _
                tbl.ListColumns("AccountID").Index).Value, "")) = accountID Then
            phase = CStr(modFinance.Nz(tbl.ListRows(i).Range.Cells(1, _
                tbl.ListColumns("HELOCPhase").Index).Value, ""))
            found = True
            Exit For
        End If
    Next i
    If Not found Then Exit Function
    If phase <> "Repayment" Then Exit Function
    ' Owing nothing is a zero balance or a credit, to the cent.
    If modFinance.AsMoney(modFinance.GetAccountBalance(accountID)) > 0 Then Exit Function

    sid = FindExistingHELOCScheduleID(tblSched, accountID)
    If sid = "" Then Exit Function
    cSID = tblSched.ListColumns("ScheduleID").Index
    cActive = tblSched.ListColumns("IsActive").Index
    For j = 1 To tblSched.ListRows.count
        If CStr(modFinance.Nz(tblSched.ListRows(j).Range.Cells(1, cSID).Value, "")) = sid Then
            If modFinance.IsYesOrTrue(modFinance.Nz(tblSched.ListRows(j).Range.Cells(1, cActive).Value, True)) Then
                tblSched.ListRows(j).Range.Cells(1, cActive).Value = False
                Debug.Print "EndRepaidHELOCSchedule: " & accountID & " is repaid; schedule " & sid & _
                            " turned off."
                EndRepaidHELOCSchedule = True
            End If
            Exit For
        End If
    Next j
End Function

' ------------------------------------------------------------
' BeginRepaymentAtOpen - one HELOC's switch to repayment for the open-time
' sweep. An unexpected error is printed, any batch the switch left open is
' closed, and the step is named in the message the open ends with; the
' sweep goes on to the next HELOC.
' ------------------------------------------------------------
Private Function BeginRepaymentAtOpen(ByVal accountID As String, ByRef msg As String) As Boolean
    Dim errNum As Long, errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean

    On Error GoTo BeginFail
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents
    BeginRepaymentAtOpen = LW_BeginHELOCRepayment(accountID, msg)
    Exit Function

BeginFail:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "CheckHELOCTransitions (" & accountID & ")", _
                                errNum, errDesc, entryDepth, entryEvents
    modFinance.OpenStepReport "note", "the HELOC repayment check", modFinance.ErrorDetail(errNum, errDesc)
    msg = "unexpected error " & errNum
    BeginRepaymentAtOpen = False
End Function

' ============================================================
' UPDATE tbl_AcctLoan FROM WIZARD VALUES
' ============================================================

Private Sub UpdateLoanTableFromWizard(ByVal accountID As String)
    ' Writes current LW values back to tbl_AcctLoan.
    ' MonthlyPayment is PRINCIPAL + INTEREST ONLY. Escrow lives in
    ' tbl_EscrowItems and rolls up through the TotalEscrowMonthly
    ' calculated column; never fold it into MonthlyPayment.
    Dim ws As Worksheet
    Set ws = GetWS()

    Dim tbl As ListObject, i As Long
    Set tbl = modFinance.GetTable(modFinance.TBL_LOAN)
    If tbl Is Nothing Then Exit Sub

    ' The loan's original terms (amount, number of payments, first payment
    ' date) come from its papers, so only No and the loan papers basis
    ' write them; a statement keeps whatever the record holds.
    Dim fullHistory As Boolean
    fullHistory = (WizardMode(ws) = WM_NEW Or WizardMode(ws) = WM_PAPERS)

    For i = 1 To tbl.ListRows.count
        If modFinance.Nz(tbl.ListRows(i).Range.Cells(1, _
                tbl.ListColumns("AccountID").Index).Value, "") = accountID Then
            With tbl.ListRows(i).Range
                If fullHistory Then
                    .Cells(1, tbl.ListColumns("OriginalAmount").Index).Value = modFinance.AsMoney(CDbl(Nz(ws.Range(NR_LOAN_AMOUNT).Value, 0)))
                    .Cells(1, tbl.ListColumns("TermMonths").Index).Value = _
                        CLng(Nz(ws.Range(NR_TERM_PAYMENTS).Value, 0))
                End If
                .Cells(1, tbl.ListColumns("InterestRate").Index).Value = _
                    CDbl(Nz(ws.Range(NR_ANNUAL_RATE).Value, 0))
                .Cells(1, tbl.ListColumns("Frequency").Index).Value = _
                    CStr(Nz(ws.Range(NR_PAYMENT_FREQ).Value, "Monthly"))
                .Cells(1, tbl.ListColumns("MonthlyPayment").Index).Value = modFinance.AsMoney(CDbl(Nz(ws.Range(NR_PI_PAYMENT).Value, 0)))
                ' The balloon structure and the figure from the loan papers
                ' are terms of the loan and are kept with it. The balloon
                ' itself is never stored: it is read from the schedule's
                ' last row, so it cannot go stale. The columns are checked
                ' by asking the table, not by trapping an error.
                If modFinance.TableHasColumn(tbl, "BalloonStructure") And _
                   modFinance.TableHasColumn(tbl, "BalloonStated") Then
                    .Cells(1, tbl.ListColumns("BalloonStructure").Index).Value = CurrentBalloonStructure(ws)
                    .Cells(1, tbl.ListColumns("BalloonStated").Index).Value = _
                        modFinance.AsMoney(CDbl(Nz(ws.Range(NR_BALLOON_STATED).Value, 0)))
                Else
                    Debug.Print "modLoanWizard.UpdateLoanTableFromWizard: balloon columns not found; balloon terms not stored."
                End If

                Dim payFromName As String
                payFromName = CStr(Nz(ws.Range(NR_PAY_FROM).Value, ""))
                If payFromName <> "" Then
                    .Cells(1, tbl.ListColumns("PayFromAccountID").Index).Value = _
                        GetAccountIDByName(payFromName)
                End If

                .Cells(1, tbl.ListColumns("IsAutoPay").Index).Value = _
                    modFinance.IsYesOrTrue(ws.Range(NR_AUTO_PAY).Value)

                If fullHistory Then
                    If IsDate(ws.Range(NR_START_DATE).Value) Then
                        .Cells(1, tbl.ListColumns("FirstPaymentDate").Index).Value = _
                            CDate(ws.Range(NR_START_DATE).Value)
                    End If
                End If

                If IsDate(ws.Range(NR_NEXT_DUE).Value) Then
                    .Cells(1, tbl.ListColumns("NextDueDate").Index).Value = _
                        CDate(ws.Range(NR_NEXT_DUE).Value)
                End If

                 ' InterestType and ARM fields
                 .Cells(1, tbl.ListColumns("InterestType").Index).Value = _
                     CStr(Nz(ws.Range(NR_INTEREST_TYPE).Value, "Fixed"))

                 Dim lwIntType As String
                 lwIntType = CStr(Nz(ws.Range(NR_INTEREST_TYPE).Value, "Fixed"))
                 If lwIntType = "Adjustable" Then
                     Dim lwAdjPeriod As Variant
                     lwAdjPeriod = ws.Range(NR_ARM_ADJUST_PERIOD).Value
                     If IsNumeric(lwAdjPeriod) Then
                         If CLng(Nz(lwAdjPeriod, 0)) > 0 Then
                             .Cells(1, tbl.ListColumns("ARMAdjustPeriodMonths").Index).Value = CLng(lwAdjPeriod)
                         End If
                     End If

                     If IsDate(ws.Range(NR_ARM_NEXT_ADJUST).Value) Then
                         .Cells(1, tbl.ListColumns("ARMNextAdjustDate").Index).Value = _
                             CDate(ws.Range(NR_ARM_NEXT_ADJUST).Value)
                     End If
                 End If

            End With
            Exit For
        End If
    Next i
End Sub

Private Sub UpdateLoanTableForRateUpdate(ByVal accountID As String, ByVal termsChanged As Boolean)
    ' Writer for "The interest rate, payment or escrow changes". Persists
    ' ONLY the fields a keep-history update may change:
    '   InterestRate and MonthlyPayment (P&I ONLY; when termsChanged, the
    '   rate or payment changed), InterestType, ARM fields, and the payer
    '   and AutoPay, which the scheduled payment Generate updates with it
    '   carries too (the two must not disagree).
    ' A change of rate or payment made from 30 days before the stored next
    ' adjustment date on, with that date left as it was on the form, is the
    ' update for that adjustment: the date moves on by the adjustment
    ' period, by whole periods until it is more than 30 days after today,
    ' so the reminder that asked for the update goes.
    ' Deliberately NOT written: OriginalAmount, TermMonths, FirstPaymentDate,
    ' Frequency, NextDueDate - those are contract/schedule facts an update
    ' must not disturb.
    ' (AmortizationGenerated / AmortizationGeneratedDate are stamped by
    ' modAmortization.ReamortizeUnpaidSchedule.)

    Dim ws As Worksheet
    Set ws = GetWS()

    Dim tbl As ListObject, i As Long
    Set tbl = modFinance.GetTable(modFinance.TBL_LOAN)
    If tbl Is Nothing Then Exit Sub

    For i = 1 To tbl.ListRows.count
        If modFinance.Nz(tbl.ListRows(i).Range.Cells(1, _
                tbl.ListColumns("AccountID").Index).Value, "") = accountID Then
            With tbl.ListRows(i).Range
                If termsChanged Then
                    .Cells(1, tbl.ListColumns("InterestRate").Index).Value = _
                        CDbl(Nz(ws.Range(NR_ANNUAL_RATE).Value, 0))
                    .Cells(1, tbl.ListColumns("MonthlyPayment").Index).Value = _
                        modFinance.AsMoney(CDbl(Nz(ws.Range(NR_PI_PAYMENT).Value, 0)))
                End If

                Dim updPayFrom As String
                updPayFrom = GetAccountIDByName(Trim(CStr(Nz(ws.Range(NR_PAY_FROM).Value, ""))))
                If updPayFrom <> "" Then
                    .Cells(1, tbl.ListColumns("PayFromAccountID").Index).Value = updPayFrom
                End If
                .Cells(1, tbl.ListColumns("IsAutoPay").Index).Value = _
                    modFinance.IsYesOrTrue(ws.Range(NR_AUTO_PAY).Value)

                Dim updIntType As String
                updIntType = CStr(Nz(ws.Range(NR_INTEREST_TYPE).Value, ""))
                If updIntType <> "" Then
                    .Cells(1, tbl.ListColumns("InterestType").Index).Value = updIntType
                End If

                If updIntType = "Adjustable" Then
                    Dim updAdjPeriod As Variant
                    Dim storedAdj As Variant, formAdj As Variant
                    Dim nextAdj As Date, baseAdj As Date, todayDate As Date
                    Dim adjSteps As Long
                    updAdjPeriod = ws.Range(NR_ARM_ADJUST_PERIOD).Value
                    If IsNumeric(updAdjPeriod) Then
                        If CLng(Nz(updAdjPeriod, 0)) > 0 Then
                            .Cells(1, tbl.ListColumns("ARMAdjustPeriodMonths").Index).Value = _
                                CLng(updAdjPeriod)
                        End If
                    End If
                    storedAdj = .Cells(1, tbl.ListColumns("ARMNextAdjustDate").Index).Value
                    formAdj = ws.Range(NR_ARM_NEXT_ADJUST).Value
                    If IsDate(formAdj) Then
                        nextAdj = CDate(formAdj)
                        ' The form's date left as stored, a change of rate or
                        ' payment made from 30 days before it on: the date
                        ' moves on by the period
                        If IsDate(storedAdj) And IsNumeric(updAdjPeriod) And termsChanged Then
                            If CLng(CDate(storedAdj)) = CLng(nextAdj) And CLng(Nz(updAdjPeriod, 0)) > 0 Then
                                todayDate = CDate(ThisWorkbook.names("Config_TodayNonVol").RefersToRange.Value)
                                baseAdj = nextAdj
                                adjSteps = 0
                                Do While todayDate >= DateAdd("d", -30, nextAdj) And adjSteps < 600
                                    adjSteps = adjSteps + 1
                                    nextAdj = DateAdd("m", CLng(updAdjPeriod) * adjSteps, baseAdj)
                                Loop
                            End If
                        End If
                        .Cells(1, tbl.ListColumns("ARMNextAdjustDate").Index).Value = nextAdj
                        ' The form shows the date stored, so a second update
                        ' made without reopening the wizard keeps it
                        ws.Range(NR_ARM_NEXT_ADJUST).Value = nextAdj
                    End If
                End If
            End With
            Exit For
        End If
    Next i
End Sub

' True when a change of rate or payment will move the loan's stored next
' adjustment date on by itself (UpdateLoanTableForRateUpdate): the form
' shows the stored date and an adjustment period of a month or more.
Private Function ARMDateMovesOn(ByVal accountID As String, ByVal formAdj As Variant) As Boolean
    Dim tbl As ListObject
    Dim r As Long
    Dim storedAdj As Variant, adjPeriod As Variant

    ARMDateMovesOn = False
    If Not IsDate(formAdj) Then Exit Function
    adjPeriod = GetWS().Range(NR_ARM_ADJUST_PERIOD).Value
    If Not IsNumeric(adjPeriod) Then Exit Function
    If CLng(Nz(adjPeriod, 0)) <= 0 Then Exit Function
    Set tbl = modFinance.GetTable(modFinance.TBL_LOAN)
    If tbl Is Nothing Then Exit Function
    r = modFinance.FindTableRow(tbl, "AccountID", accountID)
    If r = 0 Then Exit Function
    storedAdj = tbl.DataBodyRange.Cells(r, tbl.ListColumns("ARMNextAdjustDate").Index).Value
    If Not IsDate(storedAdj) Then Exit Function
    ARMDateMovesOn = (CLng(CDate(storedAdj)) = CLng(CDate(formAdj)))
End Function

Private Function WriteOpeningBalance(ByVal accountID As String, ByVal fromDate As Date) As Variant
    ' Sets the loan's Opening Balance - its Balance Owed on the Tracking
    ' Start Date - and returns the figure written (Empty when nothing was
    ' written). It is what the new schedule owes from fromDate on (the
    ' beginning balance of its first payment row on or after that date),
    ' less the loan's register entries dated before fromDate, which its
    ' balance adds on top. fromDate is the Tracking Start Date when the
    ' schedule reaches back to it; it is the Next Payment Due Date when the
    ' register's entries are taken to be the payments already made, so the
    ' balance comes out at the schedule's whatever they hold. The Loan
    ' Wizard is the lone source for a loan's Opening Balance.
    Dim bal As Double, found As Boolean, cnt As Long, newOpen As Double
    Dim tblAcct As ListObject, r As Long

    WriteOpeningBalance = Empty
    bal = ScheduleBalanceFrom(accountID, fromDate, found)
    If Not found Then
        Debug.Print "WriteOpeningBalance: no amortization row for " & accountID & _
                    "; Opening Balance left as it was."
        Exit Function
    End If
    newOpen = modFinance.AsMoney(bal - LoanRegisterTotal(accountID, fromDate, cnt))

    Set tblAcct = modFinance.GetTable(modFinance.TBL_ACCOUNTS)
    If tblAcct Is Nothing Then
        Debug.Print "WriteOpeningBalance: tbl_Accounts not found; Opening Balance not written."
        Exit Function
    End If
    r = modFinance.FindTableRow(tblAcct, "AccountID", accountID)
    If r = 0 Then
        Debug.Print "WriteOpeningBalance: " & accountID & " not found; Opening Balance not written."
        Exit Function
    End If
    tblAcct.DataBodyRange.Cells(r, tblAcct.ListColumns("OpeningBalance").Index).Value = newOpen
    WriteOpeningBalance = newOpen
End Function

' The sum of a loan's entries in the Account Register - each entry's signed
' amount, as the account's balance adds them to its Opening Balance - and,
' in entryCount, how many there are (a split's lines are one entry, counted
' with its first line). With a date in beforeDate, only the entries dated
' before it count.
Private Function LoanRegisterTotal(ByVal accountID As String, ByVal beforeDate As Variant, _
                                   ByRef entryCount As Long) As Double
    Dim tbl As ListObject
    Dim ids As Variant, dates As Variant, amts As Variant, parents As Variant
    Dim i As Long, total As Double, counted As Boolean

    LoanRegisterTotal = 0
    entryCount = 0
    Set tbl = modFinance.GetTable(modFinance.TBL_TRANSACTIONS)
    If tbl Is Nothing Then Exit Function
    If tbl.DataBodyRange Is Nothing Then Exit Function
    ' The signed amounts are formulas; under manual calculation they are
    ' brought up to date before they are read.
    tbl.ListColumns("SignedAmount").DataBodyRange.Calculate
    ids = modFinance.ReadTableColumn(tbl, "AccountID")
    dates = modFinance.ReadTableColumn(tbl, "TransDate")
    amts = modFinance.ReadTableColumn(tbl, "SignedAmount")
    parents = modFinance.ReadTableColumn(tbl, "ParentTransID")
    If Not IsArray(ids) Then Exit Function
    If Not IsArray(dates) Then Exit Function
    If Not IsArray(amts) Then Exit Function
    If Not IsArray(parents) Then Exit Function

    total = 0
    For i = 1 To UBound(ids, 1)
        If modFinance.CellKey(ids(i, 1)) = accountID Then
            counted = True
            If IsDate(beforeDate) Then
                counted = False
                If IsDate(dates(i, 1)) Then
                    If CDate(dates(i, 1)) < CDate(beforeDate) Then counted = True
                End If
            End If
            If counted Then
                If IsNumeric(amts(i, 1)) And Not IsEmpty(amts(i, 1)) Then
                    total = total + CDbl(amts(i, 1))
                    If modFinance.CellKey(parents(i, 1)) = "" Then entryCount = entryCount + 1
                Else
                    Debug.Print "LoanRegisterTotal: row " & i & " of the register has no signed " & _
                                "amount for " & accountID & "; left out."
                End If
            End If
        End If
    Next i
    LoanRegisterTotal = modFinance.AsMoney(total)
End Function

' What a loan's amortization schedule owes from a date on: the beginning
' balance of its first payment row dated on or after it, or, when every
' row is before it, the last row's ending balance. Projection rows are
' left out. found is False when the loan has no schedule rows.
Private Function ScheduleBalanceFrom(ByVal accountID As String, ByVal fromDate As Date, _
                                     ByRef found As Boolean) As Double
    Dim tbl As ListObject
    Dim ids As Variant, dates As Variant, begs As Variant, ends As Variant, projs As Variant
    Dim i As Long, dt As Date
    Dim haveNext As Boolean, nextDate As Date, nextBal As Double
    Dim haveLast As Boolean, lastDate As Date, lastBal As Double

    ScheduleBalanceFrom = 0
    found = False
    Set tbl = modFinance.GetTable(modFinance.TBL_AMORTIZATION)
    If tbl Is Nothing Then Exit Function
    ids = modFinance.ReadTableColumn(tbl, "AccountID")
    dates = modFinance.ReadTableColumn(tbl, "ScheduledDate")
    begs = modFinance.ReadTableColumn(tbl, "BeginningBalance")
    ends = modFinance.ReadTableColumn(tbl, "EndingBalance")
    projs = modFinance.ReadTableColumn(tbl, "IsProjection")
    If Not IsArray(ids) Or Not IsArray(dates) Or Not IsArray(begs) Then Exit Function
    If Not IsArray(ends) Or Not IsArray(projs) Then Exit Function

    For i = 1 To UBound(ids, 1)
        If modFinance.CellKey(ids(i, 1)) = accountID Then
            If Not modFinance.IsYesOrTrue(projs(i, 1)) And IsDate(dates(i, 1)) Then
                dt = CDate(dates(i, 1))
                If dt >= fromDate Then
                    If Not haveNext Or dt < nextDate Then
                        nextDate = dt
                        nextBal = CDbl(Nz(begs(i, 1), 0))
                        haveNext = True
                    End If
                Else
                    If Not haveLast Or dt > lastDate Then
                        lastDate = dt
                        lastBal = CDbl(Nz(ends(i, 1), 0))
                        haveLast = True
                    End If
                End If
            End If
        End If
    Next i
    If haveNext Then
        ScheduleBalanceFrom = modFinance.AsMoney(nextBal)
        found = True
    ElseIf haveLast Then
        ScheduleBalanceFrom = modFinance.AsMoney(lastBal)
        found = True
    End If
End Function

' ============================================================
' LW_ClearAll - Reset all fields
' ============================================================

Public Sub LW_ClearAll()
    Dim ws As Worksheet
    Dim errNum As Long, errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean

    On Error GoTo ClearFail
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents
    Set ws = GetWS()

    modFinance.UnprotectSheet ws

    ws.Range(NR_ACCOUNT_ID).Value = ""
    ws.Range(NR_ACCOUNT_NAME).Value = ""
    ws.Range(NR_RETURN_TARGET).Value = ""
    modFinance.WriteStatusLine ws, NR_STATUS, NO_LOAN_HINT, modFinance.SEV_INFO
    ws.Range(NR_PAYMENTS_YET).Value = ""
    ws.Range(NR_WHAT_CHANGED).Value = ""
    ws.Range(NR_BASED_UPON).Value = ""
    ws.Range(NR_CALC_MODE_LABEL).Value = ""
    ws.Range(NR_LOAN_AMOUNT).Value = ""
    ws.Range(NR_ANNUAL_RATE).Value = ""
    ws.Range(NR_TERM_PAYMENTS).Value = ""
    ws.Range(NR_PAYMENT_FREQ).Value = "Monthly"
    ws.Range(NR_PI_PAYMENT).Value = ""
    ws.Range(NR_BALLOON_ON).Value = False
    ws.Range(NR_BALLOON_STRUCT).Value = ""
    ws.Range(NR_BALLOON_STATED).Value = ""
    ws.Range(NR_SOLVE_FOR).Value = ""
    ws.Range(NR_START_DATE).Value = ""
    ws.Range(NR_NEXT_DUE).Value = ""
    ws.Range(NR_COMPLETED_NOTE).Value = ""
    ws.Range(NR_COMPLETED_CHOICE).Value = ""
    ws.Range(NR_COMPLETED_CHOICE).Cells(1, 1).Offset(0, -1).Value = ""
    ws.Range(NR_STATED_TOTAL).Value = ""
    ws.Range(NR_PAY_FROM).Value = ""
    ws.Range(NR_AUTO_PAY).Value = False
    ws.Range(NR_INTEREST_CAT).Value = ""
    ws.Range(NR_INTEREST_TYPE).Value = ""
    ws.Range(NR_ARM_ADJUST_PERIOD).Value = ""
    ws.Range(NR_ARM_NEXT_ADJUST).Value = ""
    ShowQuestion ws, False
    HideFieldRows ws, NR_BASED_UPON, True

    ' Unlock fields an answer may have locked
    modFinance.SetRangeLocked ws, NR_START_DATE, False
    modFinance.SetRangeLocked ws, NR_NEXT_DUE, False
    modFinance.SetRangeLocked ws, NR_LOAN_AMOUNT, False
    modFinance.SetRangeLocked ws, NR_PAYMENT_FREQ, False
    modFinance.SetRangeLocked ws, NR_BALLOON_ON, False
    modFinance.SetRangeLocked ws, NR_BALLOON_STRUCT, False
    modFinance.SetRangeLocked ws, NR_BALLOON_STATED, False

    ' An empty form has no balloon, and shows nothing below the question
    ApplyBalloonBandState ws
    ShowFormRows ws, False

    ClearEscrowGrid ws

    modFinance.ReprotectSheet ws
    Exit Sub

ClearFail:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "LW_ClearAll", errNum, errDesc, entryDepth, entryEvents, ws
    ' Run from inside another action's batch (the Loan Wizard's open, the
    ' builds), the error is passed on to the caller to report.
    If entryDepth > 0 Then Err.Raise errNum, "modLoanWizard.LW_ClearAll", errDesc
    MsgBox "The Loan Wizard couldn't be cleared because of an unexpected error (" & _
           modFinance.ErrorDetail(errNum, errDesc) & "). Please try again.", _
           vbCritical, "Clear Loan Wizard"
End Sub

' ============================================================
' LW_NavigateBack - Return to source sheet
' ============================================================

Public Sub LW_NavigateBack(Optional ByVal target As String = "")
    Dim ws As Worksheet
    Dim errNum As Long, errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean

    On Error GoTo BackFail
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents
    Set ws = GetWS()

    If target = "" Then
        target = CStr(Nz(ws.Range(NR_RETURN_TARGET).Value, "AccountManagement"))
    End If

    ' Account Manager's read-only Payment Frequency shows the loan's saved
    ' one (blank until Generate saves it), never what the wizard shows
    If target = "AccountManagement" Or target = "AM" Then
        Dim acctID As String
        acctID = CStr(Nz(ws.Range(NR_ACCOUNT_ID).Value, ""))
        If acctID <> "" Then
            Dim wsAM As Worksheet
            Set wsAM = ThisWorkbook.Worksheets(modFinance.SH_ACCT_MGMT)
            modFinance.UnprotectSheet wsAM
            wsAM.Range("AM_LN_Frequency").Value = CStr(Nz(GetLoanTableValueVariant(acctID, "Frequency"), ""))
            modFinance.ReprotectSheet wsAM
        End If
    End If

    ' The sheet returned to is shown once, after its own refresh
    Select Case target
        Case "AccountManagement", "AM"
            On Error Resume Next
            modFinance.ShowSheet ThisWorkbook.Worksheets(modFinance.SH_ACCT_MGMT)
            On Error GoTo BackFail
        Case "TransactionScheduler", "TS"
            On Error Resume Next
            modFinance.ShowSheet ThisWorkbook.Worksheets(modFinance.SH_TRANSACTION_SCHEDULER)
            On Error GoTo BackFail
        Case Else
            On Error Resume Next
            modFinance.ShowSheet ThisWorkbook.Worksheets(modFinance.SH_ACCT_MGMT)
            On Error GoTo BackFail
    End Select
    Exit Sub

BackFail:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "LW_NavigateBack", errNum, errDesc, entryDepth, entryEvents, wsAM
    MsgBox "The previous sheet couldn't be shown because of an unexpected error (" & _
           modFinance.ErrorDetail(errNum, errDesc) & "). Please try again.", _
           vbCritical, "Go Back"
End Sub

' ============================================================
' STATUS HELPER
' ============================================================

Private Sub ShowStatus(ws As Worksheet, ByVal msg As String, ByVal isErrorMsg As Boolean)
    ' The Loan Wizard's status line (modFinance.WriteStatusLine writes the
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
    modFinance.WriteStatusLine ws, NR_STATUS, msg, sev
End Sub
