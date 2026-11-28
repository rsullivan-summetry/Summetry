Attribute VB_Name = "modAmortization"
' ============================================================
' modAmortization
' Amortization Schedule Generator and Utilities
' Computed-currency writes route through modFinance.AsMoney.
' ============================================================
' Frequency-aware, PaymentsMade marking,
' balloon support, re-run (unpaid delete)
' ============================================================
' Functions:
'   - GenerateAmortizationSchedule: Creates full payment schedule
'     (frequency-aware, marks already-paid rows, balloon support)
'   - CalculatePayment: Periodic P&I calculation
'   - GetNextAmortizationPayment: Retrieves next due payment
'   - MarkAmortizationPaid: Marks payment + triggers recalc on extra principal
'   - RecalculateAmortizationFromPayment: Updates after extra payments
'   - HasAmortizationSchedule / GetLoanTotalPayments: Quick checks
'   - CountPaidAmortizationRows: Count IsPaid=True for an account
'   - LoanRowsAnchorDay: the day of the month a loan's payments fall on
' Rows are added to the amortization table in one step
' (AppendAmortizationRows) and removed in blocks
' (modFinance.DeleteTableRowsInBlocks); the readers that run for every
' loan at each open and refresh read the table in one block.
' ============================================================

Option Explicit

' ============================================================
' FREQUENCY HELPER
' ============================================================
Private Function StepPaymentDate(ByVal currentDate As Date, _
                                  ByVal frequency As String, _
                                  ByVal anchorDay As Long) As Date
    ' Advances a payment date by one period the way the scheduler advances
    ' the loan's scheduled payment (modFinance.CalculateNextDueDate): a
    ' monthly loan keeps its anchor day, the day of the month its payments
    ' fall on, and uses a shorter month's last day when the anchor day does
    ' not exist in that month.
    StepPaymentDate = modFinance.CalculateNextDueDate(currentDate, frequency, anchorDay)
End Function

' ------------------------------------------------------------
' LoanRowsAnchorDay - the day of the month a loan's payments fall
' on, read from its latest amortization rows (up to 12, by date).
' Each of them falls on that day or on a shorter month's last day,
' so the largest day among them is the anchor; the latest rows are
' used because a loan set up before its payments kept an anchor
' may have its early rows on a different day. Returns 0 when the
' loan has no rows. (A loan paid weekly or every other week steps
' by days; its anchor is not used.)
' ------------------------------------------------------------
Public Function LoanRowsAnchorDay(ByVal accountID As String) As Long
    Dim tblA As ListObject
    Dim arr As Variant
    Dim r As Long, cAcct As Long, cSched As Long
    Dim latest(1 To 12) As Date
    Dim filled As Long, k As Long, pos As Long
    Dim d As Date

    LoanRowsAnchorDay = 0
    If Len(accountID) = 0 Then Exit Function
    Set tblA = modFinance.GetTable(modFinance.TBL_AMORTIZATION)
    If tblA Is Nothing Then Exit Function
    If tblA.ListRows.count = 0 Then Exit Function

    cAcct = tblA.ListColumns("AccountID").Index
    cSched = tblA.ListColumns("ScheduledDate").Index
    arr = tblA.DataBodyRange.Value

    ' The 12 latest row dates, kept in descending order.
    filled = 0
    For r = 1 To UBound(arr, 1)
        If CStr(modFinance.Nz(arr(r, cAcct), "")) = accountID Then
            If IsDate(arr(r, cSched)) Then
                d = CDate(arr(r, cSched))
                pos = filled + 1
                For k = 1 To filled
                    If d > latest(k) Then
                        pos = k
                        Exit For
                    End If
                Next k
                If pos <= 12 Then
                    If filled < 12 Then filled = filled + 1
                    For k = filled To pos + 1 Step -1
                        latest(k) = latest(k - 1)
                    Next k
                    latest(pos) = d
                End If
            End If
        End If
    Next r

    For k = 1 To filled
        If Day(latest(k)) > LoanRowsAnchorDay Then LoanRowsAnchorDay = Day(latest(k))
    Next k
End Function

' ============================================================
' PAYMENT CALCULATION (frequency-aware)
' ============================================================

Public Function CalculatePayment(ByVal principal As Double, _
                                  ByVal annualRate As Double, _
                                  ByVal totalPayments As Long, _
                                  Optional ByVal frequency As String = "Monthly") As Double
    ' Calculates periodic P&I payment using standard amortization formula.
    ' PMT = P * [r(1+r)^n] / [(1+r)^n - 1]
    '
    ' Parameters:
    '   principal    - Loan amount (or current balance for re-runs)
    '   annualRate   - Annual interest rate as decimal (e.g., 0.065 for 6.5%)
    '   totalPayments - Total number of payment periods
    '   frequency    - "Monthly", "Every Other Week", or "Weekly"

    Dim periodicRate As Double
    Dim ppy As Long

    If principal <= 0 Or totalPayments <= 0 Then
        CalculatePayment = 0
        Exit Function
    End If

    If annualRate <= 0 Then
        ' 0% interest - simple division
        CalculatePayment = modFinance.AsMoney(principal / totalPayments)
        Exit Function
    End If

    ppy = PeriodsPerYear(frequency)
    periodicRate = annualRate / ppy

    ' PMT formula
    CalculatePayment = modFinance.AsMoney(principal * _
        (periodicRate * (1 + periodicRate) ^ totalPayments) / _
        ((1 + periodicRate) ^ totalPayments - 1))
End Function

' ============================================================
' MAIN GENERATOR (frequency-aware, PaymentsMade, balloon)
' ============================================================

Public Function GenerateAmortizationSchedule(ByVal accountID As String, _
                                              Optional ByVal regenerate As Boolean = False, _
                                              Optional ByVal lwLoanAmount As Double = -1, _
                                              Optional ByVal lwAnnualRate As Double = -1, _
                                              Optional ByVal lwTermPayments As Long = -1, _
                                              Optional ByVal lwPIPayment As Double = -1, _
                                              Optional ByVal lwFrequency As String = "", _
                                              Optional ByVal lwStartDate As Date = 0, _
                                              Optional ByVal lwPaymentsMade As Long = 0, _
                                              Optional ByVal lwInterestOnly As Boolean = False, _
                                              Optional ByVal lwAnchorDay As Long = 0, _
                                              Optional ByVal lwKeepPaidBefore As Variant) As Boolean
    ' Generates complete amortization schedule for a loan account.
    ' Returns True if successful.
    '
    ' When called from Loan Wizard, lw* parameters override tbl_AcctLoan values.
    ' When called without lw* parameters (legacy), reads everything from tbl_AcctLoan.
    '
    ' PaymentsMade: first N rows are auto-marked IsPaid=True with synthetic dates.
    ' InterestOnly: every row but the last pays interest and no principal,
    '   so the balance never moves and the last row retires all of it.
    ' Frequency: drives periodic rate and date stepping.
    ' AnchorDay: the day of the month a monthly loan's payments fall on
    '   (the first payment's day when not given); each row's date is that
    '   day, or a shorter month's last day, so the rows and the scheduled
    '   payment step alike.
    ' KeepPaidBefore: on a re-run, the account's paid rows due before this
    '   date stay as they are, and the new rows are numbered on from them.
    '   A new row marked paid that falls on the due date of a paid row
    '   being replaced takes over that row's link to its register payment
    '   (TransID, PaidDate, PaidAmount), so deleting the payment from the
    '   register still returns the row to unpaid.
    '
    ' A balloon is not a parameter here and is never stored. A loan whose
    ' regular payment is smaller than a full amortizing payment still owes
    ' principal when the payments run out; the last row retires all of it,
    ' and the part of that row over and above a regular payment is the
    ' balloon the loan papers state (modAmortization.GetFinalBalloonAmount).

    Dim wsLoan As Worksheet, tblLoan As ListObject
    Dim wsAmort As Worksheet, tblAmort As ListObject
    Dim loanRow As Range
    Dim i As Long

    Dim loanAmount As Double
    Dim annualRate As Double
    Dim totalPayments As Long
    Dim piPayment As Double
    Dim frequency As String
    Dim startDate As Date
    Dim paymentsMade As Long
    Dim interestOnly As Boolean

    Dim balance As Double
    Dim paymentDate As Date
    Dim principal As Double
    Dim interest As Double
    Dim cumInterest As Double
    Dim rowPayment As Double
    Dim periodicRate As Double
    Dim ppy As Long
    Dim anchorN As Long
    Dim rowCols As Variant
    Dim rowVals() As Variant
    Dim rowIDs As Variant
    Dim missingCol As String

    On Error GoTo ErrorHandler

    GenerateAmortizationSchedule = False

    ' ---- Locate loan row in tbl_AcctLoan ----
    Set wsLoan = ThisWorkbook.Worksheets(modFinance.SH_ACCT_LOANS)
    Set tblLoan = wsLoan.ListObjects(modFinance.TBL_LOAN)

    Set loanRow = Nothing
    For i = 1 To tblLoan.ListRows.count
        If modFinance.Nz(tblLoan.ListRows(i).Range.Cells(1, _
                tblLoan.ListColumns("AccountID").Index).Value, "") = accountID Then
            Set loanRow = tblLoan.ListRows(i).Range
            Exit For
        End If
    Next i

    If loanRow Is Nothing Then
        MsgBox "That loan account could not be found.", vbExclamation, "Amortization Schedule"
        Exit Function
    End If

    ' ---- Resolve parameters: LW overrides vs tbl_AcctLoan ----
    If lwLoanAmount >= 0 Then
        loanAmount = lwLoanAmount
    Else
        loanAmount = CDbl(modFinance.Nz(loanRow.Cells(1, _
            tblLoan.ListColumns("OriginalAmount").Index).Value, 0))
    End If

    If lwAnnualRate >= 0 Then
        annualRate = lwAnnualRate
    Else
        annualRate = CDbl(modFinance.Nz(loanRow.Cells(1, _
            tblLoan.ListColumns("InterestRate").Index).Value, 0))
    End If

    If lwTermPayments >= 0 Then
        totalPayments = lwTermPayments
    Else
        totalPayments = CLng(modFinance.Nz(loanRow.Cells(1, _
            tblLoan.ListColumns("TermMonths").Index).Value, 0))
    End If

    If lwFrequency <> "" Then
        frequency = lwFrequency
    Else
        frequency = CStr(modFinance.Nz(loanRow.Cells(1, _
            tblLoan.ListColumns("Frequency").Index).Value, "Monthly"))
        If frequency = "" Then frequency = "Monthly"
    End If

    If lwStartDate > 0 Then
        startDate = lwStartDate
    Else
        Dim rawStart As Variant
        rawStart = loanRow.Cells(1, tblLoan.ListColumns("FirstPaymentDate").Index).Value
        If IsDate(rawStart) And Not IsEmpty(rawStart) Then
            startDate = CDate(rawStart)
        Else
            rawStart = loanRow.Cells(1, tblLoan.ListColumns("StartDate").Index).Value
            If IsDate(rawStart) And Not IsEmpty(rawStart) Then
                anchorN = Day(CDate(rawStart))
                startDate = StepPaymentDate(CDate(rawStart), frequency, anchorN)
            Else
                startDate = Date
            End If
        End If
    End If

    paymentsMade = lwPaymentsMade
    interestOnly = lwInterestOnly

    ' The day of the month the payments fall on.
    If lwAnchorDay >= 1 And lwAnchorDay <= 31 Then
        anchorN = lwAnchorDay
    ElseIf anchorN < 1 Then
        anchorN = Day(startDate)
    End If

    ' ---- Validate ----
    If loanAmount <= 0 Or totalPayments <= 0 Then
        MsgBox "Please enter a valid loan amount and term.", vbExclamation, "Amortization Schedule"
        Exit Function
    End If

    ' ---- Calculate P&I if not provided ----
    If lwPIPayment > 0 Then
        piPayment = lwPIPayment
    Else
        piPayment = CalculatePayment(loanAmount, annualRate, totalPayments, frequency)
    End If

    ' ---- Get amortization table (before anything is removed) ----
    On Error Resume Next
    Set wsAmort = ThisWorkbook.Worksheets(modFinance.SH_AMORTIZATION)
    Set tblAmort = wsAmort.ListObjects(modFinance.TBL_AMORTIZATION)
    On Error GoTo ErrorHandler

    rowCols = AmortizationRowColumns(True)
    If Not tblAmort Is Nothing Then missingCol = AmortizationColumnMissing(tblAmort, rowCols)
    If tblAmort Is Nothing Or Len(missingCol) > 0 Then
        Debug.Print "GenerateAmortizationSchedule: amortization table or column " & _
                    missingCol & " not found; nothing changed."
        MsgBox "The amortization schedule couldn't be created. Please try again.", vbExclamation, "Amortization Schedule"
        Exit Function
    End If

    ' ---- Handle existing schedule ----
    If Not regenerate Then
        If modFinance.IsYesOrTrue(loanRow.Cells(1, _
                tblLoan.ListColumns("AmortizationGenerated").Index).Value) Then
            If HasAmortizationSchedule(accountID) Then
                regenerate = True
            End If
        End If
    End If

    ' For re-runs called from Loan Wizard every old row goes (the wizard
    ' rebuilds the complete schedule, paid history included, through
    ' PaymentsMade). They are found now and removed only once the new rows
    ' are in, so a failure on the way leaves the old schedule standing.
    Dim oldRows() As Boolean
    Dim oldCount As Long
    oldCount = 0
    If regenerate Then oldCount = AmortizationRowsOf(accountID, oldRows)

    ' Paid rows due before KeepPaidBefore stay; a replaced paid row's link
    ' to its register payment goes to the new row due on its date.
    Dim keepBefore As Variant, keptCount As Long, keptCum As Double
    Dim links As Object, linkIDs As Object
    keepBefore = Empty
    If Not IsMissing(lwKeepPaidBefore) Then
        If IsDate(lwKeepPaidBefore) Then keepBefore = CDate(lwKeepPaidBefore)
    End If
    keptCount = 0
    keptCum = 0
    Set links = CreateObject("Scripting.Dictionary")
    Set linkIDs = CreateObject("Scripting.Dictionary")
    If oldCount > 0 Then
        keptCount = KeepPaidRows(tblAmort, keepBefore, keptCum, links, oldRows)
        oldCount = oldCount - keptCount
    End If

    ' ---- Generate schedule ----
    ' The rows are worked out in memory and added to the table in one
    ' step, with IDs counted on from one read of the ID column. The
    ' screen and events stay as the caller's batch set them.
    ppy = PeriodsPerYear(frequency)
    periodicRate = annualRate / ppy
    balance = loanAmount
    paymentDate = startDate
    cumInterest = keptCum

    ReDim rowVals(1 To totalPayments, 1 To UBound(rowCols) - LBound(rowCols) + 1)
    rowIDs = AmortizationIDs(totalPayments)

    For i = 1 To totalPayments
        ' Calculate interest for this period
        interest = modFinance.AsMoney(balance * periodicRate)

        ' The last row always retires whatever principal is left, which on
        ' a balloon loan is the balloon. An interest-only loan pays no
        ' principal before then. Every other row pays the regular payment
        ' less that period's interest.
        If i = totalPayments Then
            principal = balance
        ElseIf interestOnly Then
            principal = 0
        Else
            principal = modFinance.AsMoney(piPayment - interest)   ' Money boundary
        End If

        ' Ensure principal doesn't exceed balance
        If principal > balance Then principal = balance

        ' What the lender bills this period. The regular payment stands
        ' except on the last row, on an interest-only row, and where the
        ' clamp above left less principal than the regular payment covers.
        rowPayment = piPayment
        If i = totalPayments Or interestOnly Or _
           modFinance.AsMoney(principal + interest) < piPayment Then
            rowPayment = modFinance.AsMoney(principal + interest)
        End If

        cumInterest = modFinance.AsMoney(cumInterest + interest)   ' Money boundary: accumulate in cents

        ' The row, in the order of AmortizationRowColumns
        rowVals(i, 1) = rowIDs(i)
        rowVals(i, 2) = accountID
        rowVals(i, 3) = keptCount + i
        rowVals(i, 4) = paymentDate
        rowVals(i, 5) = modFinance.AsMoney(balance)
        rowVals(i, 6) = modFinance.AsMoney(rowPayment)
        rowVals(i, 7) = modFinance.AsMoney(principal)
        rowVals(i, 8) = interest
        rowVals(i, 9) = 0
        rowVals(i, 10) = modFinance.AsMoney(balance - principal)
        rowVals(i, 11) = modFinance.AsMoney(cumInterest)
        rowVals(i, 12) = False
        ' Auto-mark first N rows as paid (PaymentsMade)
        If i <= paymentsMade Then
            rowVals(i, 13) = True
            If links.Exists(CLng(paymentDate)) Then
                rowVals(i, 14) = links(CLng(paymentDate))(1)
                rowVals(i, 15) = links(CLng(paymentDate))(2)
                linkIDs(CStr(rowIDs(i))) = links(CLng(paymentDate))(0)
            Else
                rowVals(i, 14) = paymentDate
                rowVals(i, 15) = modFinance.AsMoney(rowPayment)
            End If
        Else
            rowVals(i, 13) = False
            rowVals(i, 14) = Empty
            rowVals(i, 15) = Empty
        End If

        ' Update for next iteration
        balance = modFinance.AsMoney(balance - principal)   ' Money boundary: accumulate in cents
        If balance < 0.005 Then balance = 0  ' Handle rounding
        paymentDate = StepPaymentDate(paymentDate, frequency, anchorN)
    Next i

    If Not AppendAmortizationRows(tblAmort, rowCols, rowVals) Then
        MsgBox "The amortization schedule couldn't be created. Please try again.", vbExclamation, "Amortization Schedule"
        Exit Function
    End If
    If linkIDs.count > 0 Then WriteRowLinks tblAmort, linkIDs
    If oldCount > 0 Then modFinance.DeleteTableRowsInBlocks tblAmort, oldRows

    ' ---- Update loan record ----
    With loanRow
        On Error Resume Next
        .Cells(1, tblLoan.ListColumns("AmortizationGenerated").Index).Value = True
        .Cells(1, tblLoan.ListColumns("AmortizationGeneratedDate").Index).Value = Now
        .Cells(1, tblLoan.ListColumns("PaymentsMade").Index).Value = keptCount + paymentsMade
        .Cells(1, tblLoan.ListColumns("Frequency").Index).Value = frequency
        On Error GoTo ErrorHandler
    End With

    GenerateAmortizationSchedule = True
    Exit Function

ErrorHandler:
    Dim errNum As Long, errDesc As String
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "GenerateAmortizationSchedule error: " & errNum & " - " & errDesc
    MsgBox "The amortization schedule couldn't be created because of an unexpected error (" & _
           modFinance.ErrorDetail(errNum, errDesc) & "). Please try again.", vbCritical, "Amortization Schedule"
    GenerateAmortizationSchedule = False
End Function

' ============================================================
' TABLE WRITE HELPERS
' ============================================================

' ------------------------------------------------------------
' AmortizationRowColumns - the columns a new amortization row is
' written in, in the order the writers fill their rows. withPaid adds
' PaidDate and PaidAmount (rows the generator marks paid).
' ------------------------------------------------------------
Private Function AmortizationRowColumns(ByVal withPaid As Boolean) As Variant
    If withPaid Then
        AmortizationRowColumns = Array("AmortizationID", "AccountID", "PaymentNumber", _
            "ScheduledDate", "BeginningBalance", "ScheduledPayment", "Principal", _
            "Interest", "ExtraPrincipal", "EndingBalance", "CumulativeInterest", _
            "IsProjection", "IsPaid", "PaidDate", "PaidAmount")
    Else
        AmortizationRowColumns = Array("AmortizationID", "AccountID", "PaymentNumber", _
            "ScheduledDate", "BeginningBalance", "ScheduledPayment", "Principal", _
            "Interest", "ExtraPrincipal", "EndingBalance", "CumulativeInterest", _
            "IsProjection", "IsPaid")
    End If
End Function

' ------------------------------------------------------------
' AmortizationColumnMissing - the first of the named columns the table
' does not have, or "" when it has them all.
' ------------------------------------------------------------
Private Function AmortizationColumnMissing(tbl As ListObject, colNames As Variant) As String
    Dim k As Long
    AmortizationColumnMissing = ""
    For k = LBound(colNames) To UBound(colNames)
        If modFinance.TableColumnNumber(tbl, CStr(colNames(k))) = 0 Then
            AmortizationColumnMissing = CStr(colNames(k))
            Exit Function
        End If
    Next k
End Function

' ------------------------------------------------------------
' AmortizationIDs - the next idCount AmortizationIDs, in order: the ID
' column is read once and the numbers counted on from there.
' ------------------------------------------------------------
Private Function AmortizationIDs(ByVal idCount As Long) As Variant
    Dim firstID As String
    Dim cut As Long, firstNum As Long, k As Long
    Dim ids() As String

    If idCount < 1 Then idCount = 1
    ReDim ids(1 To idCount)
    firstID = modFinance.GetNextAmortizationID()
    cut = InStrRev(firstID, "-")
    firstNum = CLng(Mid$(firstID, cut + 1))
    For k = 1 To idCount
        ids(k) = Left$(firstID, cut) & Format(firstNum + k - 1, "000000")
    Next k
    modFinance.NoteIDIssued Left$(firstID, cut), firstNum + idCount - 1
    AmortizationIDs = ids
End Function

' ------------------------------------------------------------
' AppendAmortizationRows - adds rows to the bottom of the amortization
' table in one step and fills them a column at a time. colNames lists the
' columns to fill; vals is (1 To rows, 1 To number of names), in the same
' order. A column the table computes itself is never written: the new
' rows carry its formula instead. Returns False, with an Immediate-window
' line, when a named column is missing (nothing is added then).
' ------------------------------------------------------------
Private Function AppendAmortizationRows(tbl As ListObject, colNames As Variant, vals As Variant) As Boolean
    Dim rowCount As Long, firstNew As Long, nCols As Long, nAll As Long
    Dim k As Long, r As Long, c As Long
    Dim colIdx() As Long
    Dim isCalc() As Boolean
    Dim block() As Variant
    Dim colBody As Range, newCells As Range
    Dim hf As Variant
    Dim missingCol As String

    AppendAmortizationRows = False
    If tbl Is Nothing Then Exit Function
    rowCount = UBound(vals, 1)
    If rowCount < 1 Then
        AppendAmortizationRows = True
        Exit Function
    End If

    missingCol = AmortizationColumnMissing(tbl, colNames)
    If Len(missingCol) > 0 Then
        Debug.Print "AppendAmortizationRows: " & tbl.Name & " has no column " & missingCol & "; no rows added."
        Exit Function
    End If
    nCols = UBound(colNames) - LBound(colNames) + 1
    ReDim colIdx(1 To nCols)
    For k = 1 To nCols
        colIdx(k) = modFinance.TableColumnNumber(tbl, CStr(colNames(LBound(colNames) + k - 1)))
    Next k

    ' One resize adds every row. A table with no rows does not resize, so
    ' it takes its first row on its own.
    If tbl.ListRows.count = 0 Then
        tbl.ListRows.Add
        firstNew = 1
    Else
        firstNew = tbl.ListRows.count + 1
    End If

    ' The columns the table computes: every row before the new ones (or
    ' the first row, for a table that had none) holds a formula
    nAll = tbl.ListColumns.count
    ReDim isCalc(1 To nAll)
    For c = 1 To nAll
        Set colBody = tbl.ListColumns(c).DataBodyRange
        If firstNew > 1 Then
            hf = colBody.Cells(1, 1).Resize(firstNew - 1, 1).HasFormula
        Else
            hf = colBody.Cells(1, 1).HasFormula
        End If
        If Not IsNull(hf) Then isCalc(c) = CBool(hf)
    Next c

    If firstNew = 1 Then
        If rowCount > 1 Then tbl.Resize tbl.Range.Resize(rowCount + 1)
    Else
        tbl.Resize tbl.Range.Resize(firstNew + rowCount)
    End If

    ' The named columns, one block each
    ReDim block(1 To rowCount, 1 To 1)
    For k = 1 To nCols
        If isCalc(colIdx(k)) Then
            Debug.Print "AppendAmortizationRows: SKIPPED formula-owned column " & _
                        tbl.ListColumns(colIdx(k)).Name & " in " & tbl.Name
        Else
            For r = 1 To rowCount
                block(r, 1) = vals(r, k)
            Next r
            tbl.ListColumns(colIdx(k)).DataBodyRange.Cells(firstNew, 1).Resize(rowCount, 1).Value = block
        End If
    Next k

    ' A computed column the resize did not fill takes the column's formula
    For c = 1 To nAll
        If isCalc(c) Then
            Set colBody = tbl.ListColumns(c).DataBodyRange
            Set newCells = colBody.Cells(firstNew, 1).Resize(rowCount, 1)
            hf = newCells.HasFormula
            If IsNull(hf) Then hf = False
            If Not hf Then newCells.Formula2R1C1 = colBody.Cells(1, 1).Formula2R1C1
        End If
    Next c

    AppendAmortizationRows = True
End Function

' ============================================================
' RETRIEVE NEXT PAYMENT
' ============================================================

Public Function GetNextAmortizationPayment(ByVal accountID As String) As Object
    ' Returns a Dictionary with next unpaid payment details.
    ' Keys: PaymentNumber, ScheduledDate, BeginningBalance, ScheduledPayment,
    '       Principal, Interest, EndingBalance, AmortizationID,
    '       ExtraPrincipal, CumulativeInterest
    ' Returns Nothing if no unpaid payments found. The schedule is read in
    ' one block: this runs for every loan at each open and refresh.

    Dim tbl As ListObject
    Dim vals As Variant
    Dim i As Long
    Dim result As Object
    Dim colID As Long, colAcct As Long, colNo As Long, colSched As Long, colBeg As Long
    Dim colPay As Long, colPrin As Long, colInt As Long, colExtra As Long, colEnd As Long
    Dim colCum As Long, colPaid As Long, colProj As Long

    Set GetNextAmortizationPayment = Nothing

    Set tbl = modFinance.GetTable(modFinance.TBL_AMORTIZATION)
    If tbl Is Nothing Then Exit Function
    vals = modFinance.ReadTableBody(tbl)
    If Not IsArray(vals) Then Exit Function

    colID = tbl.ListColumns("AmortizationID").Index
    colAcct = tbl.ListColumns("AccountID").Index
    colNo = tbl.ListColumns("PaymentNumber").Index
    colSched = tbl.ListColumns("ScheduledDate").Index
    colBeg = tbl.ListColumns("BeginningBalance").Index
    colPay = tbl.ListColumns("ScheduledPayment").Index
    colPrin = tbl.ListColumns("Principal").Index
    colInt = tbl.ListColumns("Interest").Index
    colExtra = tbl.ListColumns("ExtraPrincipal").Index
    colEnd = tbl.ListColumns("EndingBalance").Index
    colCum = tbl.ListColumns("CumulativeInterest").Index
    colPaid = tbl.ListColumns("IsPaid").Index
    colProj = tbl.ListColumns("IsProjection").Index

    For i = 1 To UBound(vals, 1)
        If modFinance.CellKey(vals(i, colAcct)) = accountID Then
            If Not modFinance.IsYesOrTrue(vals(i, colPaid)) Then
                If Not modFinance.IsYesOrTrue(vals(i, colProj)) Then
                    Set result = CreateObject("Scripting.Dictionary")
                    result("AmortizationID") = modFinance.Nz(vals(i, colID), "")
                    result("PaymentNumber") = modFinance.Nz(vals(i, colNo), 0)
                    result("ScheduledDate") = modFinance.Nz(vals(i, colSched), Date)
                    result("BeginningBalance") = modFinance.Nz(vals(i, colBeg), 0)
                    result("ScheduledPayment") = modFinance.Nz(vals(i, colPay), 0)
                    result("Principal") = modFinance.Nz(vals(i, colPrin), 0)
                    result("Interest") = modFinance.Nz(vals(i, colInt), 0)
                    result("ExtraPrincipal") = modFinance.Nz(vals(i, colExtra), 0)
                    result("EndingBalance") = modFinance.Nz(vals(i, colEnd), 0)
                    result("CumulativeInterest") = modFinance.Nz(vals(i, colCum), 0)

                    Set GetNextAmortizationPayment = result
                    Exit Function
                End If
            End If
        End If
    Next i
End Function

' ============================================================
' MARK PAYMENT AS PAID
' ============================================================

Public Function MarkAmortizationPaid(ByVal amortizationID As String, _
                                      ByVal paidDate As Date, _
                                      ByVal paidAmount As Double, _
                                      ByVal transID As String, _
                                      Optional ByVal extraPrincipal As Double = 0) As Boolean
    ' Marks an amortization payment as paid and updates records.
    '
    ' Parameters:
    '   amortizationID - The payment to mark
    '   paidDate       - Actual payment date
    '   paidAmount     - Actual amount paid (P+I only, not escrow)
    '   transID        - Transaction ID of posted payment (split parent)
    '   extraPrincipal - Principal paid above the row's own (below it when
    '                    negative: less principal than scheduled); either
    '                    way the rows after this one are worked out again

    Dim ws As Worksheet, tbl As ListObject
    Dim i As Long
    Dim accountID As String

    On Error GoTo ErrorHandler

    MarkAmortizationPaid = False

    Set ws = ThisWorkbook.Worksheets(modFinance.SH_AMORTIZATION)
    Set tbl = ws.ListObjects(modFinance.TBL_AMORTIZATION)

    If tbl Is Nothing Then Exit Function

    For i = 1 To tbl.ListRows.count
        If modFinance.Nz(tbl.ListRows(i).Range.Cells(1, _
                tbl.ListColumns("AmortizationID").Index).Value, "") = amortizationID Then
            With tbl.ListRows(i).Range
                accountID = modFinance.Nz(.Cells(1, tbl.ListColumns("AccountID").Index).Value, "")

                .Cells(1, tbl.ListColumns("IsPaid").Index).Value = True
                .Cells(1, tbl.ListColumns("PaidDate").Index).Value = paidDate
                .Cells(1, tbl.ListColumns("PaidAmount").Index).Value = modFinance.AsMoney(paidAmount)
                .Cells(1, tbl.ListColumns("TransID").Index).Value = transID

                If Abs(modFinance.AsMoney(extraPrincipal)) >= 0.005 Then
                    .Cells(1, tbl.ListColumns("ExtraPrincipal").Index).Value = modFinance.AsMoney(extraPrincipal)
                End If
            End With

            ' More or less principal than scheduled: the remaining schedule
            ' is worked out again from the balance actually left
            If Abs(modFinance.AsMoney(extraPrincipal)) >= 0.005 Then
                RecalculateAmortizationFromPayment accountID, amortizationID, extraPrincipal
            End If

            MarkAmortizationPaid = True
            Exit Function
        End If
    Next i

    ' The row is gone (the schedule was built again since the payment was
    ' matched to it): the payment is in the register all the same, and the
    ' caller says so.
    Debug.Print "MarkAmortizationPaid: row " & amortizationID & " not found; the payment " & _
                transID & " is in the register but no row was marked paid."
    Exit Function

ErrorHandler:
    Debug.Print "MarkAmortizationPaid error: " & Err.Number & " - " & Err.description
    MsgBox "The payment was entered in the register, but its row on the loan's payment schedule couldn't " & _
           "be marked paid. Check the register before posting it again.", vbCritical, "Amortization Schedule"
    MarkAmortizationPaid = False
End Function

' ------------------------------------------------------------
' ReturnAmortizationToUnpaid - the reverse of MarkAmortizationPaid, for a
' loan payment that is being deleted from the register. The row's paid
' flag, paid date, paid amount and transaction link are cleared. Extra
' principal the payment carried had lowered this row's ending balance and
' recomputed the unpaid rows after it; the same recomputation runs with
' the extra taken back out, so those rows read as they did before the
' payment was posted, and the row's extra is then zero. Paid rows are
' never touched. Returns True when the row was found and returned.
' ------------------------------------------------------------
Public Function ReturnAmortizationToUnpaid(ByVal amortizationID As String) As Boolean
    Dim tbl As ListObject
    Dim i As Long
    Dim accountID As String
    Dim extraPrincipal As Double

    On Error GoTo ErrorHandler

    ReturnAmortizationToUnpaid = False
    If Trim(amortizationID) = "" Then Exit Function

    Set tbl = modFinance.GetTable(modFinance.TBL_AMORTIZATION)
    If tbl Is Nothing Then
        Debug.Print "ReturnAmortizationToUnpaid: amortization table not found."
        Exit Function
    End If

    For i = 1 To tbl.ListRows.count
        If CStr(modFinance.Nz(tbl.ListRows(i).Range.Cells(1, _
                tbl.ListColumns("AmortizationID").Index).Value, "")) = amortizationID Then
            With tbl.ListRows(i).Range
                accountID = CStr(modFinance.Nz(.Cells(1, tbl.ListColumns("AccountID").Index).Value, ""))
                extraPrincipal = modFinance.AsMoney(CDbl(modFinance.Nz( _
                    .Cells(1, tbl.ListColumns("ExtraPrincipal").Index).Value, 0)))
            End With

            ' Take the extra principal back out first: the recomputation
            ' reads this row's ending balance and rewrites the rows after it.
            If Abs(extraPrincipal) >= 0.005 Then
                RecalculateAmortizationFromPayment accountID, amortizationID, -extraPrincipal
            End If

            With tbl.ListRows(i).Range
                .Cells(1, tbl.ListColumns("ExtraPrincipal").Index).Value = 0
                .Cells(1, tbl.ListColumns("IsPaid").Index).Value = False
                .Cells(1, tbl.ListColumns("PaidDate").Index).Value = ""
                .Cells(1, tbl.ListColumns("PaidAmount").Index).Value = ""
                .Cells(1, tbl.ListColumns("TransID").Index).Value = ""
            End With

            ReturnAmortizationToUnpaid = True
            Exit Function
        End If
    Next i

    Debug.Print "ReturnAmortizationToUnpaid: row " & amortizationID & " not found; nothing changed."
    Exit Function

ErrorHandler:
    Dim errNum As Long, errDesc As String
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "ReturnAmortizationToUnpaid error: " & errNum & " - " & errDesc
    MsgBox "The amortization row couldn't be returned to unpaid because of an unexpected error (" & _
           modFinance.ErrorDetail(errNum, errDesc) & "). Please try again.", vbCritical, "Amortization Schedule"
    ReturnAmortizationToUnpaid = False
End Function

' ------------------------------------------------------------
' ReamortizeHELOCAtRate - records a new interest rate for a HELOC and, when
' the HELOC is in its repayment period, recalculates its remaining
' payments: the payment that retires the remaining balance over the
' remaining number of payments at the new rate, every unpaid amortization
' row rewritten with it (paid rows untouched), the loan record's payment
' figure and the scheduled payment's amount updated to match. A HELOC in
' its draw period needs no recalculation: its interest-only payment is
' computed from the balance and the rate each time it posts.
' Returns a sentence for the user describing what was done, or "" when the
' account is not a HELOC. The caller owns BeginBatch/EndBatch.
' ------------------------------------------------------------
Public Function ReamortizeHELOCAtRate(ByVal accountID As String, _
                                      ByVal newAnnualRate As Double) As String
    Dim tblLoan As ListObject, tblA As ListObject, tblS As ListObject
    Dim loanRowRng As Range
    Dim i As Long
    Dim acctName As String
    Dim phase As String
    Dim freq As String
    Dim unpaidCount As Long
    Dim startBal As Double
    Dim haveStart As Boolean
    Dim newPayment As Double
    Dim recalcVerb As String

    On Error GoTo ErrorHandler

    ReamortizeHELOCAtRate = ""
    If Trim(accountID) = "" Then Exit Function

    Set tblLoan = modFinance.GetTable(modFinance.TBL_LOAN)
    If tblLoan Is Nothing Then
        Debug.Print "ReamortizeHELOCAtRate: loan table not found."
        Exit Function
    End If

    Set loanRowRng = Nothing
    For i = 1 To tblLoan.ListRows.count
        If CStr(modFinance.Nz(tblLoan.ListRows(i).Range.Cells(1, _
                tblLoan.ListColumns("AccountID").Index).Value, "")) = accountID Then
            Set loanRowRng = tblLoan.ListRows(i).Range
            Exit For
        End If
    Next i
    If loanRowRng Is Nothing Then
        Debug.Print "ReamortizeHELOCAtRate: " & accountID & " has no loan detail row."
        Exit Function
    End If
    If UCase(Trim(CStr(modFinance.Nz(loanRowRng.Cells(1, _
            tblLoan.ListColumns("LoanType").Index).Value, "")))) <> "HELOC" Then
        Exit Function
    End If

    acctName = modFinance.GetAccountName(accountID)
    phase = CStr(modFinance.Nz(loanRowRng.Cells(1, tblLoan.ListColumns("HELOCPhase").Index).Value, ""))
    freq = CStr(modFinance.Nz(loanRowRng.Cells(1, tblLoan.ListColumns("Frequency").Index).Value, "Monthly"))
    If freq = "" Then freq = "Monthly"

    ' ---- Draw period: the rate alone ----
    If phase <> "Repayment" Then
        loanRowRng.Cells(1, tblLoan.ListColumns("InterestRate").Index).Value = newAnnualRate
        ReamortizeHELOCAtRate = "The new rate was recorded for " & acctName & _
            "; its interest-only payment is computed from the balance and the rate each time it posts."
        Exit Function
    End If

    ' ---- Repayment period: remaining balance and remaining payments ----
    Set tblA = modFinance.GetTable(modFinance.TBL_AMORTIZATION)
    If tblA Is Nothing Then
        Debug.Print "ReamortizeHELOCAtRate: amortization table not found."
        loanRowRng.Cells(1, tblLoan.ListColumns("InterestRate").Index).Value = newAnnualRate
        ReamortizeHELOCAtRate = "The new rate was recorded for " & acctName & _
            ", but its amortization table could not be found, so its payments were not recalculated."
        Exit Function
    End If

    unpaidCount = 0
    haveStart = False
    For i = 1 To tblA.ListRows.count
        With tblA.ListRows(i).Range
            If CStr(modFinance.Nz(.Cells(1, tblA.ListColumns("AccountID").Index).Value, "")) = accountID Then
                If Not modFinance.IsYesOrTrue(.Cells(1, tblA.ListColumns("IsProjection").Index).Value) Then
                    If Not modFinance.IsYesOrTrue(.Cells(1, tblA.ListColumns("IsPaid").Index).Value) Then
                        unpaidCount = unpaidCount + 1
                        If Not haveStart Then
                            startBal = CDbl(modFinance.Nz(.Cells(1, _
                                tblA.ListColumns("BeginningBalance").Index).Value, 0))
                            haveStart = True
                        End If
                    End If
                End If
            End If
        End With
    Next i

    If unpaidCount = 0 Or startBal <= 0.005 Then
        loanRowRng.Cells(1, tblLoan.ListColumns("InterestRate").Index).Value = newAnnualRate
        ReamortizeHELOCAtRate = "The new rate was recorded for " & acctName & _
            "; it has no remaining scheduled payments to recalculate."
        Exit Function
    End If

    newPayment = CalculatePayment(startBal, newAnnualRate, unpaidCount, freq)
    If newPayment <= 0 Then
        Debug.Print "ReamortizeHELOCAtRate: payment came out " & newPayment & " for " & accountID
        loanRowRng.Cells(1, tblLoan.ListColumns("InterestRate").Index).Value = newAnnualRate
        ReamortizeHELOCAtRate = "The new rate was recorded for " & acctName & _
            ", but a payment could not be computed from it, so its payments were not recalculated."
        Exit Function
    End If

    ' ReamortizeUnpaidSchedule reports its own refusals to the user.
    If Not ReamortizeUnpaidSchedule(accountID, newAnnualRate, newPayment, False) Then
        ReamortizeHELOCAtRate = "The rate of " & acctName & " was not changed because its " & _
            "remaining payments could not be recalculated."
        Exit Function
    End If

    With loanRowRng
        .Cells(1, tblLoan.ListColumns("InterestRate").Index).Value = newAnnualRate
        .Cells(1, tblLoan.ListColumns("MonthlyPayment").Index).Value = modFinance.AsMoney(newPayment)
    End With

    ' The scheduled payment's stored amount follows the new payment.
    Set tblS = modFinance.GetTable(modFinance.TBL_SCHEDULED)
    If Not tblS Is Nothing Then
        Dim cLinked As Long, cDebtType As Long, cActive As Long, cAmt As Long
        Dim debtType As String
        cLinked = tblS.ListColumns("LinkedDebtAccountID").Index
        cDebtType = tblS.ListColumns("DebtPaymentType").Index
        cActive = tblS.ListColumns("IsActive").Index
        cAmt = tblS.ListColumns("Amount").Index
        For i = 1 To tblS.ListRows.count
            With tblS.ListRows(i).Range
                debtType = CStr(modFinance.Nz(.Cells(1, cDebtType).Value, ""))
                If CStr(modFinance.Nz(.Cells(1, cLinked).Value, "")) = accountID And _
                   (debtType = "HELOC" Or debtType = "Amortization Schedule") And _
                   modFinance.IsYesOrTrue(.Cells(1, cActive).Value) Then
                    .Cells(1, cAmt).Value = modFinance.AsMoney(newPayment)
                End If
            End With
        Next i
    End If

    If unpaidCount = 1 Then
        recalcVerb = " was"
    Else
        recalcVerb = " were"
    End If
    ReamortizeHELOCAtRate = "The rate of " & acctName & " is now " & _
        Format(newAnnualRate, "0.000%") & "; its remaining " & _
        modFinance.PaymentCountText(unpaidCount) & recalcVerb & " recalculated to " & _
        modFinance.FormatMoney(newPayment) & "."
    Exit Function

ErrorHandler:
    Dim errNum As Long, errDesc As String
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "ReamortizeHELOCAtRate error: " & errNum & " - " & errDesc
    MsgBox "The HELOC's remaining payments couldn't be recalculated because of an unexpected error (" & _
           modFinance.ErrorDetail(errNum, errDesc) & "). Please try again.", vbCritical, "HELOC Rate"
    ReamortizeHELOCAtRate = ""
End Function

' ============================================================
' RECALCULATE AFTER EXTRA PAYMENT
' ============================================================

Public Sub RecalculateAmortizationFromPayment(ByVal accountID As String, _
                                               ByVal fromAmortID As String, _
                                               ByVal extraPrincipal As Double, _
                                               Optional ByVal passOnError As Boolean = False)
    ' Recalculates the remaining amortization schedule after a payment that
    ' paid more principal than its row scheduled (extraPrincipal above 0)
    ' or less (below 0). Every unpaid row after the payment's row is worked
    ' out again at the loan's payment and periodic rate. A balance that
    ' runs out early leaves zero-payment rows; a balance still owed after
    ' the last unpaid row is retired the way the schedule generator ends a
    ' loan: when it is no more than one payment it is added to that last
    ' row's payment, otherwise payments are added after it, stepped by the
    ' loan's frequency on its anchor day, the last one smaller. A balloon
    ' loan keeps its maturity: its last unpaid row takes whatever is left.
    ' The amortization table is read in one block and the rows are worked
    ' out in memory; any added payments go in first, in one step, and each
    ' column is then written back in one block for each run of neighboring
    ' rows that changed (rows numbered from the top of the table body).

    Dim ws As Worksheet, tbl As ListObject
    Dim wsLoan As Worksheet, tblLoan As ListObject
    Dim i As Long
    Dim foundStart As Boolean
    Dim newBalance As Double
    Dim annualRate As Double
    Dim periodicRate As Double
    Dim periodicPayment As Double
    Dim frequency As String
    Dim interest As Double
    Dim principal As Double
    Dim cumInterest As Double
    Dim ppy As Long
    Dim keepMaturity As Boolean
    Dim lastUnpaidIdx As Long
    Dim vals As Variant
    Dim nRows As Long
    Dim cAcct As Long, cID As Long, cPaid As Long
    Dim cBeg As Long, cPay As Long, cPrin As Long, cIntr As Long, cEnd As Long, cCum As Long
    Dim touched() As Boolean
    Dim outCols As Variant
    Dim k As Long, r As Long, runEnd As Long
    Dim block() As Variant
    Dim errNum As Long, errDesc As String
    Dim cPayNo As Long, cSchedDate As Long, cProj As Long
    Dim lastRecalcIdx As Long, maxPayNo As Long
    Dim lastSchedDate As Date, haveLastDate As Boolean
    Dim addCount As Long, payNo As Long, apDate As Date, anchorDay As Long
    Dim appended As Collection
    Dim appCols As Variant, appVals() As Variant, appIDs As Variant, appRow As Variant

    On Error GoTo ErrorHandler

    Set ws = ThisWorkbook.Worksheets(modFinance.SH_AMORTIZATION)
    Set tbl = ws.ListObjects(modFinance.TBL_AMORTIZATION)

    Set wsLoan = ThisWorkbook.Worksheets(modFinance.SH_ACCT_LOANS)
    Set tblLoan = wsLoan.ListObjects(modFinance.TBL_LOAN)

    ' Get loan details
    For i = 1 To tblLoan.ListRows.count
        If modFinance.Nz(tblLoan.ListRows(i).Range.Cells(1, _
                tblLoan.ListColumns("AccountID").Index).Value, "") = accountID Then
            annualRate = CDbl(modFinance.Nz(tblLoan.ListRows(i).Range.Cells(1, _
                tblLoan.ListColumns("InterestRate").Index).Value, 0))
            periodicPayment = CDbl(modFinance.Nz(tblLoan.ListRows(i).Range.Cells(1, _
                tblLoan.ListColumns("MonthlyPayment").Index).Value, 0))
            frequency = CStr(modFinance.Nz(tblLoan.ListRows(i).Range.Cells(1, _
                tblLoan.ListColumns("Frequency").Index).Value, "Monthly"))
            If frequency = "" Then frequency = "Monthly"
            ' A balloon loan matures on a date the lender set. Extra
            ' principal lowers what is owed on that date; it never moves it.
            ' The column is found by asking the table: trapping an error
            ' around the read would discard a good value whenever Err still
            ' carried a number from something that ran earlier, and the loan
            ' would then lose its maturity on the next extra payment.
            keepMaturity = False
            If Not modFinance.TableHasColumn(tblLoan, "BalloonStructure") Then
                Debug.Print "RecalculateAmortizationFromPayment: BalloonStructure column not found; treated as no balloon."
            Else
                keepMaturity = (Trim(CStr(modFinance.Nz(tblLoan.ListRows(i).Range.Cells(1, _
                    tblLoan.ListColumns("BalloonStructure").Index).Value, ""))) <> "")
            End If
            Exit For
        End If
    Next i

    ppy = PeriodsPerYear(frequency)
    periodicRate = annualRate / ppy

    ' The schedule, in one block
    vals = modFinance.ReadTableBody(tbl)
    If Not IsArray(vals) Then
        Debug.Print "RecalculateAmortizationFromPayment: the amortization table has no rows; nothing recalculated."
        Exit Sub
    End If
    nRows = UBound(vals, 1)
    cAcct = tbl.ListColumns("AccountID").Index
    cID = tbl.ListColumns("AmortizationID").Index
    cPaid = tbl.ListColumns("IsPaid").Index
    cBeg = tbl.ListColumns("BeginningBalance").Index
    cPay = tbl.ListColumns("ScheduledPayment").Index
    cPrin = tbl.ListColumns("Principal").Index
    cIntr = tbl.ListColumns("Interest").Index
    cEnd = tbl.ListColumns("EndingBalance").Index
    cCum = tbl.ListColumns("CumulativeInterest").Index
    cPayNo = tbl.ListColumns("PaymentNumber").Index
    cSchedDate = tbl.ListColumns("ScheduledDate").Index
    cProj = tbl.ListColumns("IsProjection").Index
    ' Which cells (row, column) the recalculation changed
    ReDim touched(1 To nRows, 1 To UBound(vals, 2))

    ' The last unpaid row of a balloon loan is its maturity: it absorbs
    ' whatever principal is left, so the schedule keeps its length.
    lastUnpaidIdx = 0
    If keepMaturity Then
        For i = 1 To nRows
            If modFinance.Nz(vals(i, cAcct), "") = accountID Then
                If Not modFinance.IsYesOrTrue(vals(i, cPaid)) Then lastUnpaidIdx = i
            End If
        Next i
    End If

    ' The loan's last payment number and date, for any payments added
    maxPayNo = 0
    haveLastDate = False
    For i = 1 To nRows
        If modFinance.Nz(vals(i, cAcct), "") = accountID Then
            If Not modFinance.IsYesOrTrue(vals(i, cProj)) Then
                If IsNumeric(vals(i, cPayNo)) Then
                    If CLng(vals(i, cPayNo)) > maxPayNo Then maxPayNo = CLng(vals(i, cPayNo))
                End If
                If IsDate(vals(i, cSchedDate)) Then
                    If Not haveLastDate Then
                        lastSchedDate = CDate(vals(i, cSchedDate))
                        haveLastDate = True
                    ElseIf CDate(vals(i, cSchedDate)) > lastSchedDate Then
                        lastSchedDate = CDate(vals(i, cSchedDate))
                    End If
                End If
            End If
        End If
    Next i

    ' Find starting point and get new balance
    foundStart = False
    lastRecalcIdx = 0
    For i = 1 To nRows
        If modFinance.Nz(vals(i, cAcct), "") = accountID Then
            If modFinance.Nz(vals(i, cID), "") = fromAmortID Then
                ' This is the payment with extra principal
                newBalance = modFinance.AsMoney(CDbl(modFinance.Nz(vals(i, cEnd), 0)) - extraPrincipal)   ' Money boundary
                vals(i, cEnd) = newBalance
                touched(i, cEnd) = True
                cumInterest = CDbl(modFinance.Nz(vals(i, cCum), 0))
                foundStart = True

            ElseIf foundStart And _
                   Not modFinance.IsYesOrTrue(vals(i, cPaid)) Then
                ' Recalculate this future payment
                If newBalance <= 0 Then
                    vals(i, cBeg) = 0
                    vals(i, cPrin) = 0
                    vals(i, cIntr) = 0
                    vals(i, cPay) = 0
                    vals(i, cEnd) = 0
                    ' No interest accrues on a zero balance, so the interest
                    ' paid to date stays where the row before left it
                    cumInterest = modFinance.AsMoney(cumInterest)   ' Money boundary
                    vals(i, cCum) = cumInterest
                Else
                    interest = modFinance.AsMoney(newBalance * periodicRate)
                    principal = modFinance.AsMoney(periodicPayment - interest)   ' Money boundary

                    If principal > newBalance Then
                        principal = newBalance
                    End If
                    If i = lastUnpaidIdx Then principal = newBalance

                    cumInterest = modFinance.AsMoney(cumInterest + interest)   ' Money boundary

                    vals(i, cBeg) = newBalance
                    vals(i, cIntr) = interest
                    vals(i, cPrin) = modFinance.AsMoney(principal)
                    vals(i, cPay) = modFinance.AsMoney(principal + interest)
                    vals(i, cEnd) = modFinance.AsMoney(newBalance - principal)
                    vals(i, cCum) = cumInterest

                    newBalance = modFinance.AsMoney(newBalance - principal)   ' Money boundary
                    lastRecalcIdx = i
                End If
                touched(i, cBeg) = True
                touched(i, cPrin) = True
                touched(i, cIntr) = True
                touched(i, cPay) = True
                touched(i, cEnd) = True
                touched(i, cCum) = True
            End If
        End If
    Next i

    ' A balance still owed after the last unpaid row: no more than one
    ' payment is added to that row's payment; more becomes payments added
    ' after it (worked out here, added after the write-back below)
    addCount = 0
    Set appended = New Collection
    If foundStart And Not keepMaturity And newBalance > 0.005 Then
        If lastRecalcIdx > 0 And newBalance <= periodicPayment + 0.005 Then
            i = lastRecalcIdx
            vals(i, cPrin) = modFinance.AsMoney(CDbl(vals(i, cPrin)) + newBalance)
            vals(i, cPay) = modFinance.AsMoney(CDbl(vals(i, cPrin)) + CDbl(vals(i, cIntr)))
            vals(i, cEnd) = 0
            newBalance = 0
        Else
            payNo = maxPayNo
            anchorDay = LoanRowsAnchorDay(accountID)
            If haveLastDate Then
                apDate = lastSchedDate
            Else
                apDate = Date
            End If
            Do While newBalance > 0.005
                interest = modFinance.AsMoney(newBalance * periodicRate)
                principal = modFinance.AsMoney(periodicPayment - interest)   ' Money boundary
                If principal < 0.005 Or addCount >= 1300 Then
                    Err.Raise vbObjectError + 514, "RecalculateAmortizationFromPayment", _
                              "the loan's payment no longer pays off its balance"
                End If
                If principal > newBalance Then principal = newBalance
                cumInterest = modFinance.AsMoney(cumInterest + interest)   ' Money boundary
                payNo = payNo + 1
                apDate = StepPaymentDate(apDate, frequency, anchorDay)
                ' The row, in the order of AmortizationRowColumns (the ID
                ' is given when the rows are added)
                appended.Add Array("", accountID, payNo, apDate, modFinance.AsMoney(newBalance), _
                                   modFinance.AsMoney(principal + interest), modFinance.AsMoney(principal), _
                                   modFinance.AsMoney(interest), 0, modFinance.AsMoney(newBalance - principal), _
                                   modFinance.AsMoney(cumInterest), False, False)
                newBalance = modFinance.AsMoney(newBalance - principal)   ' Money boundary
                If newBalance < 0.005 Then newBalance = 0
                addCount = addCount + 1
            Loop
        End If
    End If

    ' The added payments, in one step, before any row above is written:
    ' when they cannot be added, the schedule is left as it was
    If addCount > 0 Then
        appCols = AmortizationRowColumns(False)
        ReDim appVals(1 To addCount, 1 To UBound(appCols) - LBound(appCols) + 1)
        appIDs = AmortizationIDs(addCount)
        For i = 1 To addCount
            appRow = appended(i)
            For k = 1 To UBound(appVals, 2)
                appVals(i, k) = appRow(k - 1)
            Next k
            appVals(i, 1) = appIDs(i)
        Next i
        If Not AppendAmortizationRows(tbl, appCols, appVals) Then
            Err.Raise vbObjectError + 513, "RecalculateAmortizationFromPayment", _
                      "the added payments could not be written to the schedule"
        End If
        Debug.Print "RecalculateAmortizationFromPayment: added " & addCount & _
                    " payment(s) to the schedule of " & accountID
    End If

    ' Each column the recalculation writes, one block per run of
    ' neighboring changed rows
    outCols = Array(cBeg, cPay, cPrin, cIntr, cEnd, cCum)
    For k = LBound(outCols) To UBound(outCols)
        i = 1
        Do While i <= nRows
            If touched(i, outCols(k)) Then
                runEnd = i
                Do While runEnd < nRows
                    If Not touched(runEnd + 1, outCols(k)) Then Exit Do
                    runEnd = runEnd + 1
                Loop
                ReDim block(1 To runEnd - i + 1, 1 To 1)
                For r = i To runEnd
                    block(r - i + 1, 1) = vals(r, outCols(k))
                Next r
                tbl.DataBodyRange.Cells(i, outCols(k)).Resize(runEnd - i + 1, 1).Value = block
                i = runEnd + 1
            Else
                i = i + 1
            End If
        Loop
    Next k

    Exit Sub

ErrorHandler:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "RecalculateAmortizationFromPayment error: " & errNum & " - " & errDesc
    ' passOnError: the caller reports the failure in its own message (the
    ' register's edit of a loan payment); otherwise it is said here
    If passOnError Then
        Err.Raise errNum, "RecalculateAmortizationFromPayment", errDesc
    End If
    MsgBox "The amortization schedule couldn't be recalculated because of an unexpected error (" & _
           modFinance.ErrorDetail(errNum, errDesc) & "). Please try again.", vbExclamation, "Amortization Schedule"
End Sub

' ============================================================
' LOAN PAYOFF
' ============================================================

' ------------------------------------------------------------
' EndLoanIfRetired - ends a loan's scheduled payment once the loan is paid
' off: its amortization schedule has no payment left to make (every unpaid
' row is a zero-payment row left behind by an early payoff, every row is
' paid, or a rollover has archived every paid row), and its balance is paid
' off.
'   - Removes the zero-payment rows.
'   - Stamps tbl_AcctLoan[ActualPayoffDate] with the latest paid date when
'     the cell is blank (a date already there is kept).
'   - Sets the loan's active scheduled payment inactive.
' Returns the message for the user when a scheduled payment was ended, and
' "" otherwise, so calling it again changes nothing and says nothing. The
' message names the escrow items the payment carried, whatever they are,
' because the ones that continue now need bills of their own.
' A HELOC is left alone: its payoff belongs to its draw and repayment
' phases (CheckHELOCTransitions).
' ------------------------------------------------------------
Public Function EndLoanIfRetired(ByVal loanAcctID As String) As String
    Dim tblLoan As ListObject, tblA As ListObject, tblS As ListObject
    Dim tblSplit As ListObject
    Dim i As Long, k As Long
    Dim loanRowIdx As Long
    Dim openCount As Long, rowsRead As Long
    Dim lastPaidDate As Variant
    Dim zeroRows As Collection
    Dim vals As Variant
    Dim doomed() As Boolean
    Dim errNum As Long, errDesc As String
    Dim bal As Double
    Dim endedSchedID As String
    Dim escrowNames As Object
    Dim nameKey As Variant, nameCount As Long, nameList As String
    Dim note As String
    Dim paidDateVal As Variant

    EndLoanIfRetired = ""
    If Trim(loanAcctID) = "" Then Exit Function

    On Error GoTo EndFail

    Set tblLoan = modFinance.GetTable(modFinance.TBL_LOAN)
    Set tblA = modFinance.GetTable(modFinance.TBL_AMORTIZATION)
    Set tblS = modFinance.GetTable(modFinance.TBL_SCHEDULED)
    If tblLoan Is Nothing Or tblA Is Nothing Or tblS Is Nothing Then
        Debug.Print "EndLoanIfRetired: a loan, amortization or schedule table was not found; nothing ended."
        Exit Function
    End If

    ' --- The loan's own row; a HELOC keeps its own payoff handling ---
    loanRowIdx = 0
    For i = 1 To tblLoan.ListRows.count
        If CStr(modFinance.Nz(tblLoan.ListRows(i).Range.Cells(1, _
                tblLoan.ListColumns("AccountID").Index).Value, "")) = loanAcctID Then
            loanRowIdx = i
            Exit For
        End If
    Next i
    If loanRowIdx = 0 Then
        Debug.Print "EndLoanIfRetired: " & loanAcctID & " has no loan detail row; nothing ended."
        Exit Function
    End If
    If UCase(Trim(CStr(modFinance.Nz(tblLoan.ListRows(loanRowIdx).Range.Cells(1, _
            tblLoan.ListColumns("LoanType").Index).Value, "")))) = "HELOC" Then
        Exit Function
    End If

    ' --- Read the amortization schedule (one block; this runs for every
    ' loan at each open) ---
    Dim cAcct As Long, cPaid As Long, cProj As Long
    Dim cPay As Long, cPrin As Long, cBeg As Long, cPaidDate As Long
    cAcct = tblA.ListColumns("AccountID").Index
    cPaid = tblA.ListColumns("IsPaid").Index
    cProj = tblA.ListColumns("IsProjection").Index
    cPay = tblA.ListColumns("ScheduledPayment").Index
    cPrin = tblA.ListColumns("Principal").Index
    cBeg = tblA.ListColumns("BeginningBalance").Index
    cPaidDate = tblA.ListColumns("PaidDate").Index

    Set zeroRows = New Collection
    lastPaidDate = Empty
    ' An empty table (a rollover can archive every row) leaves no payment
    ' to make either.
    vals = modFinance.ReadTableBody(tblA)
    rowsRead = 0
    If IsArray(vals) Then rowsRead = UBound(vals, 1)
    For i = 1 To rowsRead
        If modFinance.CellKey(vals(i, cAcct)) = loanAcctID Then
            If Not modFinance.IsYesOrTrue(vals(i, cProj)) Then
                If modFinance.IsYesOrTrue(vals(i, cPaid)) Then
                    paidDateVal = vals(i, cPaidDate)
                    If IsDate(paidDateVal) Then
                        If IsEmpty(lastPaidDate) Then
                            lastPaidDate = CDate(paidDateVal)
                        ElseIf CDate(paidDateVal) > lastPaidDate Then
                            lastPaidDate = CDate(paidDateVal)
                        End If
                    End If
                ElseIf Abs(CDbl(modFinance.Nz(vals(i, cPay), 0))) < 0.005 And _
                       Abs(CDbl(modFinance.Nz(vals(i, cPrin), 0))) < 0.005 And _
                       Abs(CDbl(modFinance.Nz(vals(i, cBeg), 0))) < 0.005 Then
                    zeroRows.Add i
                Else
                    openCount = openCount + 1
                End If
            End If
        End If
    Next i
    If openCount > 0 Then Exit Function

    ' --- Anything left to do? A loan already ended (no zero rows, date
    ' recorded, no active schedule) is the steady state: leave quietly. ---
    Dim cSID As Long, cLinked As Long, cDebtType As Long, cActive As Long
    cSID = tblS.ListColumns("ScheduleID").Index
    cLinked = tblS.ListColumns("LinkedDebtAccountID").Index
    cDebtType = tblS.ListColumns("DebtPaymentType").Index
    cActive = tblS.ListColumns("IsActive").Index

    Dim activeSchedCount As Long
    For i = 1 To tblS.ListRows.count
        With tblS.ListRows(i).Range
            If CStr(modFinance.Nz(.Cells(1, cLinked).Value, "")) = loanAcctID And _
               CStr(modFinance.Nz(.Cells(1, cDebtType).Value, "")) = "Amortization Schedule" Then
                If modFinance.IsYesOrTrue(.Cells(1, cActive).Value) Then activeSchedCount = activeSchedCount + 1
            End If
        End With
    Next i

    Dim needsDate As Boolean
    needsDate = False
    If Not IsEmpty(lastPaidDate) Then
        needsDate = Not IsDate(tblLoan.ListRows(loanRowIdx).Range.Cells(1, _
            tblLoan.ListColumns("ActualPayoffDate").Index).Value)
    End If
    If zeroRows.count = 0 And Not needsDate And activeSchedCount = 0 Then Exit Function

    ' --- The balance must be paid off as well: the schedule can run ahead
    ' of the register. Posting runs with calculation on manual, so the
    ' balance is calculated first.
    modFinance.CalculateAccountBalances
    bal = modFinance.GetAccountBalance(loanAcctID)
    If bal > 0.005 Then
        Debug.Print "EndLoanIfRetired: " & loanAcctID & " has no scheduled payment left but a balance of " & _
            Format(bal, "0.00") & "; its scheduled payment was left active."
        Exit Function
    End If

    ' --- Remove the zero-payment rows (in blocks) ---
    If zeroRows.count > 0 Then
        ReDim doomed(1 To tblA.ListRows.count)
        For k = 1 To zeroRows.count
            doomed(CLng(zeroRows(k))) = True
        Next k
        modFinance.DeleteTableRowsInBlocks tblA, doomed
    End If

    ' --- Stamp the payoff date unless one is already recorded ---
    If needsDate Then
        tblLoan.ListRows(loanRowIdx).Range.Cells(1, _
            tblLoan.ListColumns("ActualPayoffDate").Index).Value = lastPaidDate
    End If

    ' --- End the loan's active scheduled payment ---
    Set tblSplit = modFinance.GetTable(modFinance.TBL_SPLIT_TEMPLATES)
    endedSchedID = ""
    Set escrowNames = CreateObject("Scripting.Dictionary")
    For i = 1 To tblS.ListRows.count
        With tblS.ListRows(i).Range
            If CStr(modFinance.Nz(.Cells(1, cLinked).Value, "")) = loanAcctID And _
               CStr(modFinance.Nz(.Cells(1, cDebtType).Value, "")) = "Amortization Schedule" Then
                If modFinance.IsYesOrTrue(.Cells(1, cActive).Value) Then
                    .Cells(1, cActive).Value = False
                    If endedSchedID = "" Then endedSchedID = CStr(modFinance.Nz(.Cells(1, cSID).Value, ""))
                    CollectScheduleEscrowNames tblSplit, _
                        CStr(modFinance.Nz(.Cells(1, cSID).Value, "")), escrowNames
                End If
            End If
        End With
    Next i

    If endedSchedID = "" Then
        Debug.Print "EndLoanIfRetired: " & loanAcctID & " is paid off; zero-payment rows removed or " & _
            "payoff date recorded; it had no active scheduled payment."
        Exit Function
    End If

    note = "Loan paid off.  Its scheduled payment has ended."
    If escrowNames.count > 0 Then
        ' "A", "A and B", "A, B and C"
        nameCount = 0
        nameList = ""
        For Each nameKey In escrowNames.keys
            nameCount = nameCount + 1
            If nameCount = 1 Then
                nameList = escrowNames(nameKey)
            ElseIf nameCount = escrowNames.count Then
                nameList = nameList & " and " & escrowNames(nameKey)
            Else
                nameList = nameList & ", " & escrowNames(nameKey)
            End If
        Next nameKey
        note = note & "  The payment also included escrow for:  " & nameList & _
               ".  Set up any that continue as their own bills in Schedule & Pay Bills."
    End If
    Debug.Print "EndLoanIfRetired: " & loanAcctID & " paid off; schedule " & endedSchedID & " ended."
    EndLoanIfRetired = note
    Exit Function

EndFail:
    ' A failure at open is named in the message the open ends with
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "EndLoanIfRetired error " & errNum & ": " & errDesc
    modFinance.OpenStepReport "note", "the check for paid-off loans", modFinance.ErrorDetail(errNum, errDesc)
    EndLoanIfRetired = ""
End Function

' ------------------------------------------------------------
' Adds a name for each active escrow line of the schedule's split template
' to nameSet, a Dictionary keyed by the lowercased name so that a name is
' listed once: the line's description, or its category's name when the
' description is blank. A line with neither is left out.
' ------------------------------------------------------------
Private Sub CollectScheduleEscrowNames(tblSplit As ListObject, _
                                       ByVal scheduleID As String, _
                                       nameSet As Object)
    If tblSplit Is Nothing Or scheduleID = "" Or nameSet Is Nothing Then Exit Sub
    Dim i As Long
    Dim cSched As Long, cLineType As Long, cSource As Long
    Dim cDesc As Long, cCat As Long, cActive As Long
    Dim lineName As String
    cSched = tblSplit.ListColumns("ScheduleID").Index
    cLineType = tblSplit.ListColumns("LineType").Index
    cSource = tblSplit.ListColumns("SourceField").Index
    cDesc = tblSplit.ListColumns("Description").Index
    cCat = tblSplit.ListColumns("CategoryID").Index
    cActive = tblSplit.ListColumns("IsActive").Index
    For i = 1 To tblSplit.ListRows.count
        With tblSplit.ListRows(i).Range
            If CStr(modFinance.Nz(.Cells(1, cSched).Value, "")) = scheduleID Then
                If (CStr(modFinance.Nz(.Cells(1, cLineType).Value, "")) = "Escrow" Or _
                    CStr(modFinance.Nz(.Cells(1, cSource).Value, "")) = "Escrow") And _
                   modFinance.IsYesOrTrue(modFinance.Nz(.Cells(1, cActive).Value, True)) Then
                    lineName = Trim(CStr(modFinance.Nz(.Cells(1, cDesc).Value, "")))
                    If lineName = "" Then
                        lineName = Trim(modFinance.GetCategoryName( _
                            CStr(modFinance.Nz(.Cells(1, cCat).Value, ""))))
                    End If
                    If lineName = "" Then
                        Debug.Print "CollectScheduleEscrowNames: an escrow line of " & scheduleID & _
                            " has no description or category; left out of the payoff message."
                    ElseIf Not nameSet.Exists(LCase(lineName)) Then
                        nameSet.Add LCase(lineName), lineName
                    End If
                End If
            End If
        End With
    Next i
End Sub

' ------------------------------------------------------------
' EndRetiredLoanSchedules - runs once at open: ends the scheduled payment
' of every loan that is already paid off (a payoff recorded before the
' check existed, or through a path that does not run it). Changes nothing
' when there is nothing to end.
' ------------------------------------------------------------
Public Sub EndRetiredLoanSchedules()
    Dim tblLoan As ListObject
    Dim i As Long
    Dim acctID As String
    Dim note As String
    Dim errNum As Long, errDesc As String

    On Error GoTo SweepFail

    Set tblLoan = modFinance.GetTable(modFinance.TBL_LOAN)
    If tblLoan Is Nothing Then
        Debug.Print "EndRetiredLoanSchedules: loan table not found; nothing checked."
        Exit Sub
    End If

    For i = 1 To tblLoan.ListRows.count
        acctID = CStr(modFinance.Nz(tblLoan.ListRows(i).Range.Cells(1, _
            tblLoan.ListColumns("AccountID").Index).Value, ""))
        If acctID <> "" Then
            note = EndLoanIfRetired(acctID)
            If note <> "" Then Debug.Print "EndRetiredLoanSchedules: ended the scheduled payment of " & acctID
        End If
    Next i
    Exit Sub

SweepFail:
    ' A failure at open is named in the message the open ends with
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "EndRetiredLoanSchedules error " & errNum & ": " & errDesc
    modFinance.OpenStepReport "note", "the check for paid-off loans", modFinance.ErrorDetail(errNum, errDesc)
End Sub

' ------------------------------------------------------------
' GetAmortizationRowPrincipal - the scheduled principal of one amortization
' row, or Empty when the row is not found.
' ------------------------------------------------------------
Public Function GetAmortizationRowPrincipal(ByVal amortizationID As String) As Variant
    GetAmortizationRowPrincipal = Empty
    If Trim(amortizationID) = "" Then Exit Function

    Dim tbl As ListObject
    Set tbl = modFinance.GetTable(modFinance.TBL_AMORTIZATION)
    If tbl Is Nothing Then
        Debug.Print "GetAmortizationRowPrincipal: amortization table not found."
        Exit Function
    End If

    Dim i As Long
    For i = 1 To tbl.ListRows.count
        If CStr(modFinance.Nz(tbl.ListRows(i).Range.Cells(1, _
                tbl.ListColumns("AmortizationID").Index).Value, "")) = amortizationID Then
            GetAmortizationRowPrincipal = CDbl(modFinance.Nz(tbl.ListRows(i).Range.Cells(1, _
                tbl.ListColumns("Principal").Index).Value, 0))
            Exit Function
        End If
    Next i
End Function

' ------------------------------------------------------------
' ExtraPrincipalRefusalText - the one wording of the refusal shown when
' extra principal would take a loan below zero (Schedule & Pay Bills Post
' and Edit Next, Import Bank Records Post Row).
' ------------------------------------------------------------
Public Function ExtraPrincipalRefusalText(ByVal extraAmt As Double, _
                                          ByVal limitAmt As Double) As String
    ExtraPrincipalRefusalText = "The extra principal (" & Format(extraAmt, "#,##0.00") & _
        ") is more than this loan's remaining balance after this payment (" & _
        Format(limitAmt, "#,##0.00") & "). Reduce it to " & Format(limitAmt, "#,##0.00") & _
        " or less to pay the loan off."
End Function

Public Function ReamortizeUnpaidSchedule(ByVal accountID As String, _
                                          ByVal newAnnualRate As Double, _
                                          ByVal newPIPayment As Double, _
                                          Optional ByVal keepMaturity As Boolean = False, _
                                          Optional ByVal interestOnly As Boolean = False, _
                                          Optional ByVal fromDate As Variant) As Boolean
    ' Keep-history forward re-amortization (sibling of
    ' RecalculateAmortizationFromPayment, generalized to a NEW rate and NEW
    ' P&I payment starting at the first unpaid row, or, when fromDate is a
    ' date, at the first unpaid row due on or after it).
    '
    '   - Paid rows: NEVER touched.
    '   - Unpaid rows due before fromDate: NEVER touched either; they keep
    '     their amounts, and the recalculation starts from the balance the
    '     first row due on or after fromDate begins with.
    '   - Unpaid rows: recalculated IN PLACE; PaymentNumber and
    '     ScheduledDate are preserved.
    '   - Payment increased: balance retires early; the surplus unpaid tail
    '     rows are DELETED (walk-and-upsert end sweep).
    '   - Payment decreased: extra rows are APPENDED, continuing
    '     PaymentNumber and stepping ScheduledDate by the loan frequency
    '     on the loan's anchor day (LoanRowsAnchorDay).
    '   - keepMaturity (a balloon loan): the maturity date is fixed, so the
    '     last existing unpaid row retires whatever principal remains and no
    '     rows are appended. The balloon simply becomes that remainder.
    '   - interestOnly (an interest-only balloon loan): a payment equal to
    '     the interest is the loan's own payment, not one too low; the
    '     balance stays put until the last row.
    '   - tbl_Accounts[OpeningBalance]: NEVER touched.
    '   - Stamps AmortizationGenerated / AmortizationGeneratedDate on the
    '     loan row (the ARM alert suppression keys off the date).
    '
    ' Caller is responsible for BeginBatch/EndBatch (the Loan Wizard wraps
    ' this call). Returns True on success.

    Dim wsA As Worksheet, tblA As ListObject
    Dim wsL As Worksheet, tblL As ListObject
    Dim loanRowRng As Range
    Dim i As Long

    Dim freqL As String
    Dim ppy As Long
    Dim periodicRate As Double

    Dim colAcct As Long, colPayNo As Long
    Dim colDateSched As Long, colBegin As Long, colSchedPay As Long
    Dim colPrin As Long, colIntr As Long, colExtra As Long
    Dim colEndBal As Long, colCum As Long, colPaid As Long, colProj As Long

    Dim unpaidList As Collection
    Dim delDict As Object
    Dim startBal As Double, lastPaidCum As Double
    Dim maxPayNo As Long
    Dim lastSchedDate As Date
    Dim haveLastDate As Boolean

    Dim runBal As Double, cumI As Double
    Dim lastUnpaidIdx As Long
    Dim interestAmt As Double, prinAmt As Double
    Dim expectedN As Double
    Dim idxV As Variant
    Dim payNo As Long, apDate As Date, guardCt As Long
    Dim anchorL As Long
    Dim delCount As Long, appendCount As Long
    Dim vals As Variant
    Dim appended As Collection
    Dim appCols As Variant
    Dim appVals() As Variant
    Dim appIDs As Variant
    Dim appRow As Variant
    Dim doomed() As Boolean
    Dim k As Long
    Dim hasFrom As Boolean, fromD As Date, rowKept As Boolean

    On Error GoTo ErrorHandler

    ReamortizeUnpaidSchedule = False
    hasFrom = False
    If Not IsMissing(fromDate) Then
        If IsDate(fromDate) Then
            hasFrom = True
            fromD = CDate(fromDate)
        End If
    End If

    ' ---- Locate loan row ----
    Set wsL = ThisWorkbook.Worksheets(modFinance.SH_ACCT_LOANS)
    Set tblL = wsL.ListObjects(modFinance.TBL_LOAN)

    Set loanRowRng = Nothing
    For i = 1 To tblL.ListRows.count
        If modFinance.Nz(tblL.ListRows(i).Range.Cells(1, _
                tblL.ListColumns("AccountID").Index).Value, "") = accountID Then
            Set loanRowRng = tblL.ListRows(i).Range
            Exit For
        End If
    Next i
    If loanRowRng Is Nothing Then
        Debug.Print "ReamortizeUnpaidSchedule: loan row not found for " & accountID
        MsgBox "That loan account could not be found.", vbExclamation, "Rate/Payment Update"
        Exit Function
    End If

    freqL = CStr(modFinance.Nz(loanRowRng.Cells(1, _
        tblL.ListColumns("Frequency").Index).Value, "Monthly"))
    If freqL = "" Then freqL = "Monthly"
    ppy = PeriodsPerYear(freqL)
    periodicRate = newAnnualRate / ppy

    ' ---- Amortization table + column indexes (resolved once) ----
    Set wsA = ThisWorkbook.Worksheets(modFinance.SH_AMORTIZATION)
    Set tblA = wsA.ListObjects(modFinance.TBL_AMORTIZATION)
    If tblA Is Nothing Then
        Debug.Print "ReamortizeUnpaidSchedule: amortization table missing"
        MsgBox "The amortization table could not be found.", vbExclamation, "Rate/Payment Update"
        Exit Function
    End If

    colAcct = tblA.ListColumns("AccountID").Index
    colPayNo = tblA.ListColumns("PaymentNumber").Index
    colDateSched = tblA.ListColumns("ScheduledDate").Index
    colBegin = tblA.ListColumns("BeginningBalance").Index
    colSchedPay = tblA.ListColumns("ScheduledPayment").Index
    colPrin = tblA.ListColumns("Principal").Index
    colIntr = tblA.ListColumns("Interest").Index
    colExtra = tblA.ListColumns("ExtraPrincipal").Index
    colEndBal = tblA.ListColumns("EndingBalance").Index
    colCum = tblA.ListColumns("CumulativeInterest").Index
    colPaid = tblA.ListColumns("IsPaid").Index
    colProj = tblA.ListColumns("IsProjection").Index

    ' ---- Pass 1: collect state for this account (one read) ----
    Set unpaidList = New Collection
    startBal = -1
    lastPaidCum = 0
    maxPayNo = 0
    haveLastDate = False

    vals = modFinance.ReadTableBody(tblA)
    If IsArray(vals) Then
        For i = 1 To UBound(vals, 1)
            If modFinance.CellKey(vals(i, colAcct)) = accountID Then
                If Not modFinance.IsYesOrTrue(vals(i, colProj)) Then
                    If CLng(modFinance.Nz(vals(i, colPayNo), 0)) > maxPayNo Then
                        maxPayNo = CLng(modFinance.Nz(vals(i, colPayNo), 0))
                    End If
                    If IsDate(vals(i, colDateSched)) Then
                        lastSchedDate = CDate(vals(i, colDateSched))
                        haveLastDate = True
                    End If
                    ' A row kept as it is (paid, or unpaid but due before
                    ' fromDate) carries its cumulative interest on
                    rowKept = modFinance.IsYesOrTrue(vals(i, colPaid))
                    If hasFrom And Not rowKept Then
                        If IsDate(vals(i, colDateSched)) Then
                            rowKept = (CDate(vals(i, colDateSched)) < fromD)
                        End If
                    End If
                    If rowKept Then
                        lastPaidCum = CDbl(modFinance.Nz(vals(i, colCum), 0))
                    Else
                        unpaidList.Add i
                        If startBal < 0 Then
                            startBal = CDbl(modFinance.Nz(vals(i, colBegin), 0))
                        End If
                    End If
                End If
            End If
        Next i
    End If

    If unpaidList.count = 0 Or startBal < 0 Then
        Debug.Print "ReamortizeUnpaidSchedule: no unpaid rows for " & accountID
        MsgBox "This loan has no remaining unpaid payments to update.", _
               vbExclamation, "Rate/Payment Update"
        Exit Function
    End If

    ' ---- Sanity checks BEFORE mutating anything ----
    interestAmt = modFinance.AsMoney(startBal * periodicRate)
    Dim paymentTooLow As Boolean
    If interestOnly Then
        paymentTooLow = (modFinance.AsMoney(newPIPayment) < interestAmt)
    Else
        paymentTooLow = (newPIPayment <= interestAmt)
    End If
    If paymentTooLow Then
        Debug.Print "ReamortizeUnpaidSchedule: payment " & newPIPayment & _
                    " below first-period interest " & interestAmt
        MsgBox "That payment is too low to ever pay off this loan at this rate.", _
               vbExclamation, "Rate/Payment Update"
        Exit Function
    End If

    ' A loan whose maturity is fixed gains no rows, so the number of
    ' payments a payment would take is no limit for it.
    If Not keepMaturity Then
        If periodicRate <= 0 Then
            expectedN = Application.WorksheetFunction.RoundUp(startBal / newPIPayment, 0)
        Else
            expectedN = Application.WorksheetFunction.RoundUp( _
                -Log(1 - startBal * periodicRate / newPIPayment) / Log(1 + periodicRate), 0)
        End If
        If expectedN > 1200 Then
            Debug.Print "ReamortizeUnpaidSchedule: expected periods " & expectedN & " exceeds cap"
            MsgBox "That rate/payment combination would take more than 1,200 payments " & _
                   "to pay off. Check the inputs.", vbExclamation, "Rate/Payment Update"
            Exit Function
        End If
    End If

    ' ---- Pass 2: recalc unpaid rows in place ----
    Set delDict = CreateObject("Scripting.Dictionary")
    runBal = startBal
    cumI = lastPaidCum
    lastUnpaidIdx = CLng(unpaidList(unpaidList.count))

    For Each idxV In unpaidList
        interestAmt = 0
        prinAmt = 0
        i = CLng(idxV)
        With tblA.ListRows(i).Range
            If runBal <= 0.005 Then
                ' Balance already retired: this row's payment will never
                ' exist - sweep it after the loop.
                delDict(i) = True
            Else
                interestAmt = modFinance.AsMoney(runBal * periodicRate)
                prinAmt = modFinance.AsMoney(newPIPayment - interestAmt)   ' Money boundary
                If prinAmt > runBal Then prinAmt = runBal

                ' Final-payment absorb (generator convention): on the LAST
                ' existing unpaid row, when the residual after a regular
                ' payment is less than one payment, retire the loan here
                ' with a slightly larger final payment instead of leaving
                ' the residual to spawn a stub row one period later. This
                ' makes a rerun with unchanged terms reproduce the
                ' generator's schedule exactly.
                If i = lastUnpaidIdx Then
                    If keepMaturity Then
                        prinAmt = runBal
                    ElseIf runBal - prinAmt > 0.005 And runBal - prinAmt <= newPIPayment Then
                        prinAmt = runBal
                    End If
                End If

                cumI = modFinance.AsMoney(cumI + interestAmt)   ' Money boundary

                .Cells(1, colBegin).Value = modFinance.AsMoney(runBal)
                .Cells(1, colIntr).Value = modFinance.AsMoney(interestAmt)
                .Cells(1, colPrin).Value = modFinance.AsMoney(prinAmt)
                .Cells(1, colSchedPay).Value = modFinance.AsMoney(prinAmt + interestAmt)
                .Cells(1, colExtra).Value = 0
                .Cells(1, colEndBal).Value = modFinance.AsMoney(runBal - prinAmt)
                .Cells(1, colCum).Value = modFinance.AsMoney(cumI)

                runBal = modFinance.AsMoney(runBal - prinAmt)   ' Money boundary
                If runBal < 0.005 Then runBal = 0
            End If
        End With
    Next idxV

    ' ---- Pass 3: append rows if the new payment stretches the payoff ----
    ' The rows are worked out first and added in one step.
    appendCount = 0
    Set appended = New Collection
    If runBal > 0.005 Then
        payNo = maxPayNo
        anchorL = LoanRowsAnchorDay(accountID)
        If haveLastDate Then
            apDate = lastSchedDate
        Else
            apDate = Date
        End If
        guardCt = 0
        Do While runBal > 0.005
            guardCt = guardCt + 1
            If guardCt > 1300 Then
                Debug.Print "ReamortizeUnpaidSchedule: append guard tripped for " & accountID
                MsgBox "The re-amortization could not finish (safety cap reached). " & _
                       "Check the inputs and try again.", vbCritical, "Rate/Payment Update"
                Exit Function
            End If

            interestAmt = modFinance.AsMoney(runBal * periodicRate)
            prinAmt = modFinance.AsMoney(newPIPayment - interestAmt)   ' Money boundary
            If prinAmt > runBal Then prinAmt = runBal
            cumI = modFinance.AsMoney(cumI + interestAmt)   ' Money boundary

            payNo = payNo + 1
            apDate = StepPaymentDate(apDate, freqL, anchorL)

            ' The row, in the order of AmortizationRowColumns (the ID is
            ' given when the rows are added)
            appended.Add Array("", accountID, payNo, apDate, modFinance.AsMoney(runBal), _
                               modFinance.AsMoney(prinAmt + interestAmt), modFinance.AsMoney(prinAmt), _
                               modFinance.AsMoney(interestAmt), 0, modFinance.AsMoney(runBal - prinAmt), _
                               modFinance.AsMoney(cumI), False, False)

            runBal = modFinance.AsMoney(runBal - prinAmt)   ' Money boundary
            If runBal < 0.005 Then runBal = 0
            appendCount = appendCount + 1
        Loop

        appCols = AmortizationRowColumns(False)
        ReDim appVals(1 To appendCount, 1 To UBound(appCols) - LBound(appCols) + 1)
        appIDs = AmortizationIDs(appendCount)
        For i = 1 To appendCount
            appRow = appended(i)
            For k = 1 To UBound(appVals, 2)
                appVals(i, k) = appRow(k - 1)
            Next k
            appVals(i, 1) = appIDs(i)
        Next i
        If Not AppendAmortizationRows(tblA, appCols, appVals) Then
            Err.Raise vbObjectError + 513, "ReamortizeUnpaidSchedule", _
                      "the added payments could not be written to the schedule"
        End If
        Debug.Print "ReamortizeUnpaidSchedule: appended " & appendCount & _
                    " rows for " & accountID
    End If

    ' ---- Pass 4: sweep surplus retired tail rows (in blocks) ----
    delCount = 0
    If delDict.count > 0 Then
        ReDim doomed(1 To tblA.ListRows.count)
        For i = 1 To tblA.ListRows.count
            doomed(i) = delDict.Exists(i)
        Next i
        delCount = modFinance.DeleteTableRowsInBlocks(tblA, doomed)
        Debug.Print "ReamortizeUnpaidSchedule: deleted " & delCount & _
                    " surplus tail rows for " & accountID
    End If

    ' ---- Stamp the loan row (ARM alert suppression keys off the date) ----
    With loanRowRng
        On Error Resume Next
        .Cells(1, tblL.ListColumns("AmortizationGenerated").Index).Value = True
        .Cells(1, tblL.ListColumns("AmortizationGeneratedDate").Index).Value = Now
        On Error GoTo ErrorHandler
    End With

    ReamortizeUnpaidSchedule = True
    Exit Function

ErrorHandler:
    Dim errNum As Long, errDesc As String
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "ReamortizeUnpaidSchedule error: " & errNum & " - " & errDesc
    MsgBox "The remaining payments couldn't be recalculated because of an " & _
           "unexpected error (" & modFinance.ErrorDetail(errNum, errDesc) & "). Please try again.", _
           vbCritical, "Rate/Payment Update"
    ReamortizeUnpaidSchedule = False
End Function

' ============================================================
' DELETE FUNCTIONS
' ============================================================

Public Sub DeleteAmortizationForAccount(ByVal accountID As String)
    ' Deletes ALL amortization rows for an account (paid and unpaid): when
    ' a loan's schedule is rebuilt, and when a loan account is deleted. The
    ' account column is read once and the rows are removed in blocks.

    Dim tbl As ListObject
    Dim ids As Variant
    Dim doomed() As Boolean
    Dim i As Long, found As Long

    Set tbl = modFinance.GetTable(modFinance.TBL_AMORTIZATION)
    If tbl Is Nothing Then Exit Sub
    ids = modFinance.ReadTableColumn(tbl, "AccountID")
    If Not IsArray(ids) Then Exit Sub

    ReDim doomed(1 To UBound(ids, 1))
    found = 0
    For i = 1 To UBound(ids, 1)
        If modFinance.CellKey(ids(i, 1)) = accountID Then
            doomed(i) = True
            found = found + 1
        End If
    Next i
    If found > 0 Then modFinance.DeleteTableRowsInBlocks tbl, doomed
End Sub

' ------------------------------------------------------------
' AmortizationRowsOf - flags (rowsOut, by row of tbl_Amortization) the rows
' of an account's schedule and returns how many there are; 0 when there are
' none. The account column is read once.
' ------------------------------------------------------------
Private Function AmortizationRowsOf(ByVal accountID As String, ByRef rowsOut() As Boolean) As Long
    Dim tbl As ListObject
    Dim ids As Variant
    Dim i As Long, found As Long

    AmortizationRowsOf = 0
    Set tbl = modFinance.GetTable(modFinance.TBL_AMORTIZATION)
    If tbl Is Nothing Then Exit Function
    ids = modFinance.ReadTableColumn(tbl, "AccountID")
    If Not IsArray(ids) Then Exit Function

    ReDim rowsOut(1 To UBound(ids, 1))
    found = 0
    For i = 1 To UBound(ids, 1)
        If modFinance.CellKey(ids(i, 1)) = accountID Then
            rowsOut(i) = True
            found = found + 1
        End If
    Next i
    AmortizationRowsOf = found
End Function

' ------------------------------------------------------------
' KeepPaidRows - on a re-run, takes off the delete list (rowsOld, by row of
' tbl_Amortization) the account's paid rows due before keepBefore (when it
' is a date) and returns how many stay, with the latest one's cumulative
' interest in cumOut. Each paid row that goes and has a register payment
' files its link (TransID, PaidDate, PaidAmount) in links under its due
' date. Projection rows always go. The table is read in one block.
' ------------------------------------------------------------
Private Function KeepPaidRows(tbl As ListObject, ByVal keepBefore As Variant, ByRef cumOut As Double, _
                              links As Object, ByRef rowsOld() As Boolean) As Long
    Dim vals As Variant, r As Long, kept As Long, dt As Date, latestKept As Date
    Dim haveKept As Boolean, keepIt As Boolean, linkID As String
    Dim colDue As Long, colPaid As Long, colProj As Long, colCum As Long
    Dim colTrans As Long, colPaidDate As Long, colPaidAmt As Long

    KeepPaidRows = 0
    cumOut = 0
    colDue = modFinance.TableColumnNumber(tbl, "ScheduledDate")
    colPaid = modFinance.TableColumnNumber(tbl, "IsPaid")
    colProj = modFinance.TableColumnNumber(tbl, "IsProjection")
    colCum = modFinance.TableColumnNumber(tbl, "CumulativeInterest")
    colTrans = modFinance.TableColumnNumber(tbl, "TransID")
    colPaidDate = modFinance.TableColumnNumber(tbl, "PaidDate")
    colPaidAmt = modFinance.TableColumnNumber(tbl, "PaidAmount")
    If colDue = 0 Or colPaid = 0 Or colProj = 0 Or colCum = 0 Or colTrans = 0 Or _
       colPaidDate = 0 Or colPaidAmt = 0 Then
        Debug.Print "KeepPaidRows: a schedule column is missing; every old row is replaced."
        Exit Function
    End If
    vals = modFinance.ReadTableBody(tbl)
    If Not IsArray(vals) Then Exit Function

    kept = 0
    haveKept = False
    For r = 1 To UBound(vals, 1)
        If r <= UBound(rowsOld) Then
            If rowsOld(r) Then
                If modFinance.IsYesOrTrue(vals(r, colPaid)) And Not modFinance.IsYesOrTrue(vals(r, colProj)) _
                   And IsDate(vals(r, colDue)) Then
                    dt = Int(CDate(vals(r, colDue)))
                    keepIt = False
                    If IsDate(keepBefore) Then keepIt = (dt < CDate(keepBefore))
                    If keepIt Then
                        rowsOld(r) = False
                        kept = kept + 1
                        If Not haveKept Then
                            latestKept = dt
                            cumOut = CDbl(modFinance.Nz(vals(r, colCum), 0))
                            haveKept = True
                        ElseIf dt > latestKept Then
                            latestKept = dt
                            cumOut = CDbl(modFinance.Nz(vals(r, colCum), 0))
                        End If
                    Else
                        linkID = modFinance.CellKey(vals(r, colTrans))
                        If linkID <> "" Then
                            links(CLng(dt)) = Array(linkID, vals(r, colPaidDate), vals(r, colPaidAmt))
                        End If
                    End If
                End If
            End If
        End If
    Next r
    KeepPaidRows = kept
End Function

' ------------------------------------------------------------
' WriteRowLinks - writes each new row's link to its register payment
' (TransID), finding the row by its AmortizationID (linkIDs: ID -> link).
' The ID column is read in one block.
' ------------------------------------------------------------
Private Sub WriteRowLinks(tbl As ListObject, linkIDs As Object)
    Dim ids As Variant, r As Long, colTrans As Long, idKey As String
    colTrans = modFinance.TableColumnNumber(tbl, "TransID")
    If colTrans = 0 Then
        Debug.Print "WriteRowLinks: the TransID column was not found; the new rows carry no register links."
        Exit Sub
    End If
    ids = modFinance.ReadTableColumn(tbl, "AmortizationID")
    If Not IsArray(ids) Then Exit Sub
    For r = 1 To UBound(ids, 1)
        idKey = modFinance.CellKey(ids(r, 1))
        If linkIDs.Exists(idKey) Then tbl.DataBodyRange.Cells(r, colTrans).Value = linkIDs(idKey)
    Next r
End Sub

' ============================================================
' PUBLIC HELPERS
' ============================================================

Public Function HasAmortizationSchedule(ByVal accountID As String) As Boolean
    ' Returns True if the account has any amortization rows. The account
    ' column is read in one block.

    Dim tbl As ListObject
    Dim ids As Variant
    Dim i As Long

    HasAmortizationSchedule = False

    Set tbl = modFinance.GetTable(modFinance.TBL_AMORTIZATION)
    If tbl Is Nothing Then Exit Function
    ids = modFinance.ReadTableColumn(tbl, "AccountID")
    If Not IsArray(ids) Then Exit Function

    For i = 1 To UBound(ids, 1)
        If modFinance.CellKey(ids(i, 1)) = accountID Then
            HasAmortizationSchedule = True
            Exit Function
        End If
    Next i
End Function

Public Function GetLoanTotalPayments(ByVal accountID As String) As Long
    ' Returns total number of non-projection payments in amortization schedule.
    ' Two columns are read in one block each: the debt plan asks this for
    ' every loan at each refresh.

    Dim tbl As ListObject
    Dim ids As Variant, projs As Variant
    Dim i As Long, cnt As Long

    GetLoanTotalPayments = 0

    Set tbl = modFinance.GetTable(modFinance.TBL_AMORTIZATION)
    If tbl Is Nothing Then Exit Function
    ids = modFinance.ReadTableColumn(tbl, "AccountID")
    projs = modFinance.ReadTableColumn(tbl, "IsProjection")
    If Not IsArray(ids) Then Exit Function
    If Not IsArray(projs) Then Exit Function

    For i = 1 To UBound(ids, 1)
        If modFinance.CellKey(ids(i, 1)) = accountID Then
            If Not modFinance.IsYesOrTrue(projs(i, 1)) Then cnt = cnt + 1
        End If
    Next i

    GetLoanTotalPayments = cnt
End Function

Public Function CountPaidAmortizationRows(ByVal accountID As String) As Long
    ' Returns count of IsPaid=True rows for an account.
    ' Used by Loan Wizard re-run to pre-populate PaymentsMade, and by the
    ' debt plan for every loan at each refresh: two columns are read in one
    ' block each.

    Dim tbl As ListObject
    Dim ids As Variant, paids As Variant
    Dim i As Long, cnt As Long

    CountPaidAmortizationRows = 0

    Set tbl = modFinance.GetTable(modFinance.TBL_AMORTIZATION)
    If tbl Is Nothing Then Exit Function
    ids = modFinance.ReadTableColumn(tbl, "AccountID")
    paids = modFinance.ReadTableColumn(tbl, "IsPaid")
    If Not IsArray(ids) Then Exit Function
    If Not IsArray(paids) Then Exit Function

    For i = 1 To UBound(ids, 1)
        If modFinance.CellKey(ids(i, 1)) = accountID Then
            If modFinance.IsYesOrTrue(paids(i, 1)) Then cnt = cnt + 1
        End If
    Next i

    CountPaidAmortizationRows = cnt
End Function

Public Function GetFinalBalloonAmount(ByVal accountID As String, _
                                      ByVal regularPayment As Double) As Double
    ' The balloon: the part of the LAST scheduled payment that is over and
    ' above a regular payment - the figure the loan papers state.
    '
    ' The last row retires all the principal that is left. A regular
    ' payment would itself have retired (regularPayment - that row's
    ' interest) of it; whatever is still owed beyond that is the balloon.
    ' An interest-only loan retires no principal before then, so its
    ' balloon is the whole principal. A loan that amortizes to zero
    ' returns 0.
    '
    ' Nothing stores this figure: it is read from the schedule every time,
    ' so extra principal and re-amortizations are reflected without
    ' anything having to be kept in step.

    Dim ws As Worksheet, tbl As ListObject, i As Long
    Dim topNumber As Long, rowNumber As Long
    Dim lastPrincipal As Double, lastInterest As Double
    Dim regularPrincipal As Double, result As Double

    GetFinalBalloonAmount = 0
    topNumber = 0

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(modFinance.SH_AMORTIZATION)
    Set tbl = ws.ListObjects(modFinance.TBL_AMORTIZATION)
    On Error GoTo 0

    If tbl Is Nothing Then Exit Function

    For i = 1 To tbl.ListRows.count
        With tbl.ListRows(i).Range
            If modFinance.Nz(.Cells(1, tbl.ListColumns("AccountID").Index).Value, "") = accountID And _
               Not modFinance.IsYesOrTrue(.Cells(1, tbl.ListColumns("IsProjection").Index).Value) Then
                rowNumber = CLng(modFinance.Nz(.Cells(1, tbl.ListColumns("PaymentNumber").Index).Value, 0))
                If rowNumber >= topNumber Then
                    topNumber = rowNumber
                    lastPrincipal = CDbl(modFinance.Nz(.Cells(1, tbl.ListColumns("Principal").Index).Value, 0))
                    lastInterest = CDbl(modFinance.Nz(.Cells(1, tbl.ListColumns("Interest").Index).Value, 0))
                End If
            End If
        End With
    Next i

    If topNumber = 0 Then Exit Function

    regularPrincipal = regularPayment - lastInterest
    If regularPrincipal < 0 Then regularPrincipal = 0

    result = modFinance.AsMoney(lastPrincipal - regularPrincipal)
    If result < 0.005 Then result = 0
    GetFinalBalloonAmount = result
End Function

' === CollectARMAlerts =====================================================
' Returns a Collection of alert record dictionaries for ARM loans that
' are approaching or overdue for rate adjustment. It writes nothing: for a
' loan re-amortized after its stored adjustment date, the next date after
' the re-amortization is worked out in memory, and the alert is left out
' while that date is more than 30 days away.
' ===========================================================================
Public Function CollectARMAlerts() As Collection
    Dim result As Collection
    Set result = New Collection
    Set CollectARMAlerts = result

    Dim tblLoan As ListObject
    On Error Resume Next
    Set tblLoan = ThisWorkbook.Worksheets(modFinance.SH_ACCT_LOANS) _
                  .ListObjects(modFinance.TBL_LOAN)
    On Error GoTo 0
    If tblLoan Is Nothing Then Exit Function
    If tblLoan.ListRows.count = 0 Then Exit Function

    Dim todayDate As Date
    todayDate = CDate(ThisWorkbook.names("Config_TodayNonVol").RefersToRange.Value)

    Dim colAcctID As Long, colIntType As Long, colAdjDate As Long
    Dim colAdjPeriod As Long, colAmortGenDate As Long, colLoanType As Long
    colAcctID = tblLoan.ListColumns("AccountID").Index
    colIntType = tblLoan.ListColumns("InterestType").Index
    colLoanType = tblLoan.ListColumns("LoanType").Index
    colAdjDate = tblLoan.ListColumns("ARMNextAdjustDate").Index
    colAdjPeriod = tblLoan.ListColumns("ARMAdjustPeriodMonths").Index
    colAmortGenDate = tblLoan.ListColumns("AmortizationGeneratedDate").Index

    Dim templateRowIndex As Long
    templateRowIndex = modFinance.DetectTemplateRow(tblLoan)

    Dim i As Long
    For i = 1 To tblLoan.ListRows.count
        If i <> templateRowIndex Then
            Dim r As Range
            Set r = tblLoan.ListRows(i).Range

            Dim intTypeVal As String
            intTypeVal = modFinance.Nz(r.Cells(1, colIntType).Value, "")

            ' a HELOC is variable-rate but is NOT an ARM -- it never
            ' re-amortizes on a rate change, so the ARM rate-adjust alert
            ' must never fire for it. A HELOC's InterestType is blank by
            ' design, but skip explicitly by LoanType so a stray
            ' "Adjustable" value can never trip this alert.
            Dim loanTypeVal As String
            loanTypeVal = modFinance.Nz(r.Cells(1, colLoanType).Value, "")

            If intTypeVal = "Adjustable" And UCase(Trim(loanTypeVal)) <> "HELOC" Then
                Dim acctIDVal As String
                acctIDVal = modFinance.Nz(r.Cells(1, colAcctID).Value, "")

                Dim adjDateVal As Variant
                adjDateVal = r.Cells(1, colAdjDate).Value

                If acctIDVal <> "" And IsDate(adjDateVal) Then
                    Dim amortGenVal As Variant
                    amortGenVal = r.Cells(1, colAmortGenDate).Value

                    Dim adjPeriodVal As Variant
                    adjPeriodVal = r.Cells(1, colAdjPeriod).Value

                    Dim suppress As Boolean: suppress = False

                    ' The Rate/Payment Update moves the stored date on; a
                    ' loan re-amortized after its date under an earlier rule
                    ' still holds the old date, so the next date after the
                    ' re-amortization is worked out here, in memory only
                    ' (nothing is written).
                    If IsDate(amortGenVal) Then
                        If CDate(amortGenVal) > CDate(adjDateVal) Then
                            If IsNumeric(adjPeriodVal) Then
                                If CLng(modFinance.Nz(adjPeriodVal, 0)) > 0 Then
                                    Dim baseAdjDate As Date, stepsAdj As Long
                                    baseAdjDate = CDate(adjDateVal)
                                    stepsAdj = 0
                                    Do While CDate(adjDateVal) < CDate(amortGenVal) And stepsAdj < 600
                                        stepsAdj = stepsAdj + 1
                                        adjDateVal = DateAdd("m", CLng(adjPeriodVal) * stepsAdj, baseAdjDate)
                                    Loop
                                    If CDate(adjDateVal) > DateAdd("d", 30, todayDate) Then
                                        suppress = True
                                    End If
                                Else
                                    suppress = True
                                End If
                            Else
                                suppress = True
                            End If
                        End If
                    End If

                    If Not suppress Then
                        Dim acctName As String
                        acctName = modFinance.GetAccountName(acctIDVal)
                        If acctName = "" Then acctName = acctIDVal

                        ' Stable identity for dismiss/snooze persistence
                        Dim alertID As String
                        alertID = "ARM-" & acctIDVal & "-" & _
                                  Format(CDate(adjDateVal), "yyyymmdd")

                        Dim msg As String
                        If CDate(adjDateVal) <= todayDate Then
                            ' OVERDUE
                            msg = ChrW(9888) & " Adjustable rate change OVERDUE for " & acctName & _
                                  ".  Open the loan in Account Manager, check 'Update Remaining " & _
                                  "Amortization and Payments' and click Save, then answer 'The " & _
                                  "interest rate, payment or escrow changes' in the Loan Wizard."
                            result.Add modAlerts.NewAlertRecord( _
                                modAlerts.ALERT_PRIORITY_HIGH, "ARM", msg, alertID)
                        ElseIf CDate(adjDateVal) <= DateAdd("d", 30, todayDate) Then
                            ' APPROACHING
                            msg = "Adjustable rate change approaching for " & acctName & _
                                  " on " & modFinance.FormatDateShort(CDate(adjDateVal)) & _
                                  ".  Watch for the lender's notice, then answer 'The interest " & _
                                  "rate, payment or escrow changes' in the Loan Wizard."
                            result.Add modAlerts.NewAlertRecord( _
                                modAlerts.ALERT_PRIORITY_LOW, "ARM", msg, alertID)
                        End If
                    End If
                End If
            End If
        End If
    Next i
End Function

' ============================================================
' CollectHELOCDrawPeriodAlerts
' Warns that a HELOC's draw period is ending. Two levels:
'   - APPROACHING (Low): ends within Config_AlertHELOCDrawDays days.
'   - ENDED (High): the date has passed but the HELOC is still in Draw
'     phase (auto-transition pending or blocked) -- a safety net.
' Only Draw-phase HELOCs are considered; once in Repayment there is no
' draw period to warn about. alertID is stable for dismiss/snooze.
' ============================================================
Public Function CollectHELOCDrawPeriodAlerts() As Collection
    Dim result As Collection
    Set result = New Collection
    Set CollectHELOCDrawPeriodAlerts = result

    Dim tblLoan As ListObject
    On Error Resume Next
    Set tblLoan = ThisWorkbook.Worksheets(modFinance.SH_ACCT_LOANS) _
                  .ListObjects(modFinance.TBL_LOAN)
    On Error GoTo 0
    If tblLoan Is Nothing Then Exit Function
    If tblLoan.ListRows.count = 0 Then Exit Function

    Dim todayDate As Date
    todayDate = CDate(ThisWorkbook.names("Config_TodayNonVol").RefersToRange.Value)

    ' Warning window in days. Configurable via Config_AlertHELOCDrawDays
    ' (dropdown 30/60/90/120/180/365); 30-day fallback if absent/invalid.
    Dim warnDays As Long
    warnDays = 30
    On Error Resume Next
    Dim wv As Variant
    wv = ThisWorkbook.names("Config_AlertHELOCDrawDays").RefersToRange.Value
    If IsNumeric(wv) Then warnDays = CLng(wv)
    On Error GoTo 0
    If warnDays <= 0 Then warnDays = 30

    Dim colAcctID As Long, colLoanType As Long, colPhase As Long, colDrawEnd As Long
    colAcctID = tblLoan.ListColumns("AccountID").Index
    colLoanType = tblLoan.ListColumns("LoanType").Index
    colPhase = tblLoan.ListColumns("HELOCPhase").Index
    colDrawEnd = tblLoan.ListColumns("DrawPeriodEndDate").Index

    Dim templateRowIndex As Long
    templateRowIndex = modFinance.DetectTemplateRow(tblLoan)

    Dim i As Long
    For i = 1 To tblLoan.ListRows.count
        If i <> templateRowIndex Then
            Dim r As Range
            Set r = tblLoan.ListRows(i).Range

            If UCase(Trim(modFinance.Nz(r.Cells(1, colLoanType).Value, ""))) = "HELOC" Then
                If modFinance.Nz(r.Cells(1, colPhase).Value, "") = "Draw" Then
                    Dim drawEndVal As Variant
                    drawEndVal = r.Cells(1, colDrawEnd).Value
                    If IsDate(drawEndVal) Then
                        Dim acctIDVal As String
                        acctIDVal = modFinance.Nz(r.Cells(1, colAcctID).Value, "")
                        If acctIDVal <> "" Then
                            Dim acctName As String
                            acctName = modFinance.GetAccountName(acctIDVal)
                            If acctName = "" Then acctName = acctIDVal

                            Dim dEnd As Date
                            dEnd = CDate(drawEndVal)

                            Dim alertID As String
                            alertID = "HELOCDRAW-" & acctIDVal & "-" & Format(dEnd, "yyyymmdd")

                            Dim msg As String
                            If dEnd <= todayDate Then
                                ' ENDED but still in Draw phase
                                msg = ChrW(9888) & " HELOC draw period for " & acctName & _
                                      " has ended.  It will switch to repayment automatically, " & _
                                      "or you can use Begin Repayment in Account Manager."
                                result.Add modAlerts.NewAlertRecord( _
                                    modAlerts.ALERT_PRIORITY_HIGH, "HELOC", msg, alertID)
                            ElseIf dEnd <= DateAdd("d", warnDays, todayDate) Then
                                ' APPROACHING
                                msg = "HELOC draw period for " & acctName & " ends on " & _
                                      modFinance.FormatDateShort(dEnd) & ".  After that, no new draws are allowed " & _
                                      "and payments switch to principal + interest."
                                result.Add modAlerts.NewAlertRecord( _
                                    modAlerts.ALERT_PRIORITY_LOW, "HELOC", msg, alertID)
                            End If
                        End If
                    End If
                End If
            End If
        End If
    Next i
End Function

' ============================================================
' CollectHELOCRepaymentNotices
' Tells the Dashboard that a HELOC has just entered its repayment period
' (at the open, or from Account Manager's Begin Repayment Period button),
' on the day the reminder first appears on the card only: the switch
' queues it (QueueHELOCRepaymentReminder) and modAlerts.OneDayReminderDue
' keeps the day. Low priority, with the HELOC draw-period reminders'
' Settings box. A HELOC that owed nothing has no payments to name.
' ============================================================
Public Function CollectHELOCRepaymentNotices() As Collection
    Dim result As Collection
    Dim tblLoan As ListObject
    Dim vals As Variant
    Dim i As Long
    Dim cAcct As Long, cType As Long, cPhase As Long
    Dim acctID As String, acctName As String, alertID As String

    Set result = New Collection
    Set CollectHELOCRepaymentNotices = result

    Set tblLoan = modFinance.GetTable(modFinance.TBL_LOAN)
    If tblLoan Is Nothing Then Exit Function
    vals = modFinance.ReadTableBody(tblLoan)
    If Not IsArray(vals) Then Exit Function

    cAcct = tblLoan.ListColumns("AccountID").Index
    cType = tblLoan.ListColumns("LoanType").Index
    cPhase = tblLoan.ListColumns("HELOCPhase").Index

    For i = 1 To UBound(vals, 1)
        If UCase(Trim(modFinance.CellKey(vals(i, cType)))) = "HELOC" Then
            If modFinance.CellKey(vals(i, cPhase)) = "Repayment" Then
                acctID = modFinance.CellKey(vals(i, cAcct))
                If acctID <> "" Then
                    alertID = HELOCRepayAlertID(acctID)
                    If modAlerts.OneDayReminderDue(alertID) Then
                        acctName = modFinance.GetAccountName(acctID)
                        If acctName = "" Then acctName = acctID
                        result.Add modAlerts.NewAlertRecord( _
                            modAlerts.ALERT_PRIORITY_LOW, "HELOC", _
                            HELOCRepaymentNotice(acctID, acctName), alertID)
                    End If
                End If
            End If
        End If
    Next i
End Function

' Queues the Dashboard reminder for a HELOC that has just entered its
' repayment period (LW_BeginHELOCRepayment calls it on both switches).
Public Sub QueueHELOCRepaymentReminder(ByVal accountID As String)
    If Trim(accountID) = "" Then Exit Sub
    modAlerts.QueueOneDayReminder HELOCRepayAlertID(accountID)
End Sub

' The reminder's identity: one per HELOC, as a HELOC enters its repayment
' period once.
Private Function HELOCRepayAlertID(ByVal accountID As String) As String
    HELOCRepayAlertID = "HELOCREPAY-" & accountID
End Function

' The reminder's text: the payments the switch scheduled, or, for a HELOC
' that owed nothing, that none were.
Private Function HELOCRepaymentNotice(ByVal accountID As String, ByVal acctName As String) As String
    Dim rowCount As Long
    Dim firstPayment As Double, firstBalance As Double
    If HELOCRepaymentFacts(accountID, rowCount, firstPayment, firstBalance) Then
        If rowCount = 1 Then
            HELOCRepaymentNotice = acctName & " Now in Repayment Period:  1 payment of about " & _
                modFinance.FormatMoney(firstPayment) & " now scheduled on " & _
                modFinance.FormatMoney(firstBalance) & "; no further HELOC draws permitted."
        Else
            HELOCRepaymentNotice = acctName & " Now in Repayment Period:  " & rowCount & _
                " payments of about " & modFinance.FormatMoney(firstPayment) & " now scheduled on " & _
                modFinance.FormatMoney(firstBalance) & "; no further HELOC draws permitted."
        End If
    Else
        HELOCRepaymentNotice = acctName & " Now in Repayment Period:  nothing owed, so no payments " & _
            "scheduled; no further HELOC draws permitted."
    End If
End Function

' What the switch scheduled, from one read of the HELOC's amortization
' rows, paid or not (a payment posted the same day leaves the figures as
' they were): how many rows, and the first row's payment and beginning
' balance. False when it has none.
Private Function HELOCRepaymentFacts(ByVal accountID As String, ByRef rowCount As Long, _
                                     ByRef firstPayment As Double, ByRef firstBalance As Double) As Boolean
    Dim tblA As ListObject
    Dim vals As Variant
    Dim i As Long
    Dim colAcct As Long, colProj As Long, colNum As Long
    Dim colPay As Long, colBeg As Long
    Dim firstNum As Double, rowNum As Double

    HELOCRepaymentFacts = False
    rowCount = 0
    firstPayment = 0
    firstBalance = 0

    Set tblA = modFinance.GetTable(modFinance.TBL_AMORTIZATION)
    If tblA Is Nothing Then Exit Function
    vals = modFinance.ReadTableBody(tblA)
    If Not IsArray(vals) Then Exit Function

    colAcct = tblA.ListColumns("AccountID").Index
    colProj = tblA.ListColumns("IsProjection").Index
    colNum = tblA.ListColumns("PaymentNumber").Index
    colPay = tblA.ListColumns("ScheduledPayment").Index
    colBeg = tblA.ListColumns("BeginningBalance").Index

    For i = 1 To UBound(vals, 1)
        If modFinance.CellKey(vals(i, colAcct)) = accountID Then
            If Not modFinance.IsYesOrTrue(vals(i, colProj)) Then
                rowCount = rowCount + 1
                rowNum = 0
                If IsNumeric(vals(i, colNum)) Then rowNum = CDbl(vals(i, colNum))
                If rowCount = 1 Or rowNum < firstNum Then
                    firstNum = rowNum
                    firstPayment = modFinance.AsMoney(CDbl(modFinance.Nz(vals(i, colPay), 0)))
                    firstBalance = modFinance.AsMoney(CDbl(modFinance.Nz(vals(i, colBeg), 0)))
                End If
            End If
        End If
    Next i
    HELOCRepaymentFacts = (rowCount > 0)
End Function

' ============================================================
' CollectHELOCLimitAlerts
' Loan-table parallel of CollectCCLimitAlerts: warns when a Draw-phase
' HELOC's drawn balance nears or exceeds its credit limit.
'   - OVER (High): CreditAvailable < 0.
'   - APPROACHING (Low): 0 <= CreditAvailable <= threshold.
' Threshold = Config_AlertHELOCLimitDollars (1000 fallback).
' Draw phase only: a Repayment HELOC takes no new draws, so its balance
' only falls and a limit warning would be pointless. CreditAvailable is
' a HELOC-aware formula column (CreditLimit - current balance); blank
' for non-HELOCs / no limit. alertID is stable for dismiss/snooze.
' ============================================================
Public Function CollectHELOCLimitAlerts() As Collection
    Dim result As Collection
    Set result = New Collection
    Set CollectHELOCLimitAlerts = result

    Dim tblLoan As ListObject
    On Error Resume Next
    Set tblLoan = ThisWorkbook.Worksheets(modFinance.SH_ACCT_LOANS) _
                  .ListObjects(modFinance.TBL_LOAN)
    On Error GoTo 0
    If tblLoan Is Nothing Then Exit Function
    If tblLoan.ListRows.count = 0 Then Exit Function

    ' Threshold (dollars within the limit). Default 1000 if absent/invalid.
    Dim thresholdDollars As Double
    thresholdDollars = 1000
    On Error Resume Next
    Dim tv As Variant
    tv = ThisWorkbook.names("Config_AlertHELOCLimitDollars").RefersToRange.Value
    If IsNumeric(tv) Then thresholdDollars = CDbl(tv)
    On Error GoTo 0
    If thresholdDollars <= 0 Then thresholdDollars = 1000

    Dim colAcctID As Long, colLoanType As Long, colPhase As Long
    Dim colLimit As Long, colAvail As Long
    colAcctID = tblLoan.ListColumns("AccountID").Index
    colLoanType = tblLoan.ListColumns("LoanType").Index
    colPhase = tblLoan.ListColumns("HELOCPhase").Index
    colLimit = tblLoan.ListColumns("CreditLimit").Index
    colAvail = tblLoan.ListColumns("CreditAvailable").Index

    Dim tpl As Long
    tpl = modFinance.DetectTemplateRow(tblLoan)

    Dim i As Long
    For i = 1 To tblLoan.ListRows.count
        If i <> tpl Then
            Dim r As Range
            Set r = tblLoan.ListRows(i).Range

            If UCase(Trim(modFinance.Nz(r.Cells(1, colLoanType).Value, ""))) = "HELOC" Then
                If modFinance.Nz(r.Cells(1, colPhase).Value, "") = "Draw" Then
                    Dim creditLimit As Double
                    creditLimit = CDbl(modFinance.Nz(r.Cells(1, colLimit).Value, 0))
                    If creditLimit > 0 Then
                        Dim availVar As Variant
                        availVar = r.Cells(1, colAvail).Value
                        If IsNumeric(availVar) Then
                            Dim creditAvail As Double
                            creditAvail = CDbl(availVar)

                            Dim alertType As String
                            alertType = ""
                            If creditAvail < 0 Then
                                alertType = "OVER"
                            ElseIf creditAvail <= thresholdDollars Then
                                alertType = "APPROACHING"
                            End If

                            If alertType <> "" Then
                                Dim acctIDVal As String
                                acctIDVal = modFinance.Nz(r.Cells(1, colAcctID).Value, "")
                                If acctIDVal <> "" Then
                                    Dim acctName As String
                                    acctName = modFinance.GetAccountName(acctIDVal)
                                    If acctName = "" Then acctName = acctIDVal

                                    Dim msg As String, alertID As String, pri As Long
                                    If alertType = "OVER" Then
                                        msg = acctName & " (HELOC) is over its credit limit by " & _
                                              Format(Abs(creditAvail), "#,##0.00") & "!"
                                        alertID = "HELOC-LIMIT-OVER-" & acctIDVal
                                        pri = modAlerts.ALERT_PRIORITY_HIGH
                                    Else
                                        msg = acctName & " (HELOC) is within " & _
                                              Format(creditAvail, "#,##0.00") & _
                                              " of its credit limit."
                                        alertID = "HELOC-LIMIT-APPROACHING-" & acctIDVal
                                        pri = modAlerts.ALERT_PRIORITY_LOW
                                    End If
                                    result.Add modAlerts.NewAlertRecord(pri, "HELOC", msg, alertID)
                                End If
                            End If
                        End If
                    End If
                End If
            End If
        End If
    Next i
End Function
