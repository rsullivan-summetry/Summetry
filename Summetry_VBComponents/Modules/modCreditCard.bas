Attribute VB_Name = "modCreditCard"
' ============================================================
' modCreditCard
' Credit Card Payment Helper Functions
' ============================================================
' Functions:
'   - GetMinimumPayment: Calculates minimum payment due
'   - GetStatementBalance: Gets last statement balance from reconciliation
'   - GetCurrentBalance: Gets current balance via tbl_Accounts
'   - CardPaymentForOption: A payment's amount for a payment option
' ============================================================

Option Explicit

' ============================================================
' GET MINIMUM PAYMENT
' ============================================================

Public Function GetMinimumPayment(accountID As String) As Double
    ' Calculates minimum payment as greater of:
    '   - EffectiveMinFixed (fixed dollar amount)
    '   - EffectiveMinPercent * CurrentBalance (percentage of balance)
    ' Returns 0 when nothing is owed (no balance, or a credit balance) or
    ' the account is not found; never more than the balance owed.

    Dim tbl As ListObject
    Dim i As Long
    Dim minFixed As Double
    Dim minPercent As Double
    Dim currentBalance As Double
    Dim percentAmount As Double

    GetMinimumPayment = 0

    Set tbl = modFinance.GetTable(modFinance.TBL_CC)
    If tbl Is Nothing Then Exit Function

    For i = 1 To tbl.ListRows.count
        If modFinance.Nz(tbl.ListRows(i).Range.Cells(1, tbl.ListColumns("AccountID").Index).Value, "") = accountID Then
            With tbl.ListRows(i).Range
                minFixed = modFinance.Nz(.Cells(1, tbl.ListColumns("EffectiveMinFixed").Index).Value, 0)
                minPercent = modFinance.Nz(.Cells(1, tbl.ListColumns("EffectiveMinPercent").Index).Value, 0)
            End With
            Exit For
        End If
    Next i

    ' The balance is positive when owed (a liability); a credit balance
    ' has no minimum.
    currentBalance = modFinance.GetAccountBalance(accountID)
    If currentBalance <= 0 Then Exit Function

    ' Calculate percentage-based minimum
    percentAmount = currentBalance * minPercent

    ' Return greater of fixed or percentage (but not more than balance)
    If minFixed > percentAmount Then
        GetMinimumPayment = WorksheetFunction.Min(minFixed, currentBalance)
    Else
        GetMinimumPayment = WorksheetFunction.Min(percentAmount, currentBalance)
    End If

    GetMinimumPayment = modFinance.AsMoney(GetMinimumPayment)
End Function

' ============================================================
' GET STATEMENT BALANCE
' ============================================================

Public Function GetStatementBalance(accountID As String) As Variant
    ' The balance of the most recent completed statement in tbl_BankReconcil
    ' (owner ruling 2026-11-23: Statement pays the statement's balance as it
    ' was entered; payments made since are not taken off). Returns Null if no
    ' completed reconciliation exists. Never less than 0, and never more than
    ' what the card owes today: a payment never exceeds the balance owed. The
    ' EffectiveAmount formula of tbl_ScheduledTrans works out the same
    ' figure; the two change together.

    Dim tbl As ListObject
    Dim i As Long
    Dim latestDate As Date
    Dim latestBalance As Variant
    Dim rowDate As Date
    Dim isCompleted As Boolean
    Dim stmtVal As Variant

    GetStatementBalance = Null
    latestDate = #1/1/1900#

    Set tbl = modFinance.GetTable(modFinance.TBL_BANK_RECONCIL)
    If tbl Is Nothing Then Exit Function

    ' The records are read in one block
    Dim body As Variant
    Dim cAcct As Long, cDone As Long, cStmt As Long, cBal As Long
    body = modFinance.ReadTableBody(tbl)
    If Not IsArray(body) Then Exit Function
    cAcct = tbl.ListColumns("AccountID").Index
    cDone = tbl.ListColumns("IsCompleted").Index
    cStmt = tbl.ListColumns("StatementDate").Index
    cBal = tbl.ListColumns("StatementBalance").Index

    For i = 1 To UBound(body, 1)
        If modFinance.CellKey(body(i, cAcct)) = accountID Then
            isCompleted = modFinance.IsYesOrTrue(body(i, cDone))

            If isCompleted Then
                ' A Statement Date holding text that is not a date, or an
                ' error value, is read as a blank date: the record is
                ' passed over, as one with no date is
                stmtVal = body(i, cStmt)
                If IsDate(stmtVal) Then
                    rowDate = CDate(stmtVal)
                ElseIf isError(stmtVal) Then
                    Debug.Print "GetStatementBalance: a statement of " & accountID & _
                                " has an error value for its Statement Date; it was passed over."
                    rowDate = #1/1/1900#
                ElseIf VarType(stmtVal) = vbString Then
                    If Len(stmtVal) > 0 Then
                        Debug.Print "GetStatementBalance: a statement of " & accountID & _
                                    " has text that is not a date for its Statement Date; it was passed over."
                    End If
                    rowDate = #1/1/1900#
                Else
                    rowDate = modFinance.Nz(stmtVal, #1/1/1900#)
                End If

                If rowDate > latestDate Then
                    latestDate = rowDate
                    latestBalance = modFinance.Nz(body(i, cBal), 0)
                End If
            End If
        End If
    Next i

    If latestDate > #1/1/1900# Then
        Dim stmtOwed As Double, owedNow As Double
        ' A Statement Balance that is not a number is read as a blank one
        If IsNumeric(latestBalance) Then
            stmtOwed = CDbl(latestBalance)
        Else
            Debug.Print "GetStatementBalance: the latest statement of " & accountID & _
                        " has a Statement Balance that is not a number; it was read as 0."
            stmtOwed = 0
        End If
        If stmtOwed < 0 Then stmtOwed = 0
        owedNow = GetCurrentBalance(accountID)
        If stmtOwed > owedNow Then stmtOwed = owedNow
        GetStatementBalance = modFinance.AsMoney(stmtOwed)
    End If
End Function

' ============================================================
' GET CURRENT BALANCE
' ============================================================

Public Function GetCurrentBalance(accountID As String) As Double
    ' Gets current balance from tbl_Accounts (formula-calculated column)
    ' Returns the amount owed (positive); a credit balance owes nothing, so 0.

    Dim owed As Double
    owed = modFinance.GetAccountBalance(accountID)
    If owed < 0 Then owed = 0
    GetCurrentBalance = owed
End Function

' ============================================================
' PAYMENT AMOUNT FOR A PAYMENT OPTION
' ============================================================

Public Function CardPaymentForOption(ByVal accountID As String, _
                                     ByVal amountOption As String) As Double
    ' A card payment's amount for one of the payment options the workbook
    ' works out - the one rule the Account Register's card payment and
    ' Schedule & Pay Bills both use:
    '   Minimum         - the minimum payment
    '   Statement       - the last finished statement's balance, or the
    '                     minimum when no statement has been finished
    '   Current Balance - what the card owes today
    '   Debt Plan       - the plan's payment for this month, never more
    '                     than the card owes; the minimum when the card is
    '                     not in the plan
    ' Every figure is 0 when the card owes nothing. Custom is typed, not
    ' worked out: the forms keep the typed amount and do not ask.
    Dim stmtBal As Variant
    Dim owed As Double

    CardPaymentForOption = 0

    Select Case amountOption
        Case "Minimum"
            CardPaymentForOption = GetMinimumPayment(accountID)
        Case "Statement"
            stmtBal = GetStatementBalance(accountID)
            If IsNull(stmtBal) Then
                CardPaymentForOption = GetMinimumPayment(accountID)
            Else
                CardPaymentForOption = CDbl(stmtBal)
            End If
        Case "Current Balance"
            CardPaymentForOption = GetCurrentBalance(accountID)
        Case "Debt Plan"
            If modDebtPlan.IsAccountInDebtPlan(accountID) Then
                CardPaymentForOption = modDebtPlan.GetDebtPlanPayment(accountID)
                owed = GetCurrentBalance(accountID)
                If CardPaymentForOption > owed Then CardPaymentForOption = owed
            Else
                CardPaymentForOption = GetMinimumPayment(accountID)
            End If
        Case Else
            Debug.Print "CardPaymentForOption: '" & amountOption & _
                        "' is not a worked-out payment option; 0 used."
    End Select
End Function

' Looks up the AccountName for a given AccountID from tbl_Accounts. Returns
' "" if the account isn't found or is closed. Used by CC alert detectors
' to skip alerts for closed accounts and resolve the display name.
Private Function GetActiveCCAccountName(ByVal accountID As String) As String
    GetActiveCCAccountName = ""

    Dim tbl As ListObject
    Set tbl = modFinance.GetTable("tbl_Accounts")
    If tbl Is Nothing Then Exit Function
    If tbl.ListRows.count = 0 Then Exit Function

    Dim colAcctID As Long, colName As Long, colIsClosed As Long
    colAcctID = tbl.ListColumns("AccountID").Index
    colName = tbl.ListColumns("AccountName").Index
    colIsClosed = tbl.ListColumns("IsClosed").Index

    Dim tpl As Long: tpl = modFinance.DetectTemplateRow(tbl)

    Dim i As Long
    For i = 1 To tbl.ListRows.count
        If i <> tpl Then
            If CStr(modFinance.Nz(tbl.ListRows(i).Range.Cells(1, colAcctID).Value, "")) = accountID Then
                If Not modFinance.IsYesOrTrue(tbl.ListRows(i).Range.Cells(1, colIsClosed).Value) Then
                    GetActiveCCAccountName = CStr(modFinance.Nz(tbl.ListRows(i).Range.Cells(1, colName).Value, accountID))
                End If
                Exit Function
            End If
        End If
    Next i
End Function

' Returns INDIVIDUAL alerts for credit cards approaching or exceeding their
' credit limit. Two distinct alert types per card (at most one of each
' fires per card per refresh):
'   - APPROACHING: CreditAvailable in [0, Config_AlertCCLimitDollars]
'     Priority 2 (Low). Message: "{name} is within X.XX of its credit limit."
'   - OVER:        CreditAvailable < 0
'     Priority 1 (High). Message: "{name} is over its credit limit by X.XX!"
' Each card's reminder keeps one ID for as long as it applies, so a
' dismissal lasts until the card is no longer over or near its limit.
Public Function CollectCCLimitAlerts() As Collection
    Dim result As Collection
    Set result = New Collection
    Set CollectCCLimitAlerts = result

    Dim tblCC As ListObject
    Set tblCC = modFinance.GetTable("tbl_AcctCreditCard")
    If tblCC Is Nothing Then Exit Function
    If tblCC.ListRows.count = 0 Then Exit Function

    ' Read threshold; default 100 if missing or invalid
    Dim thresholdDollars As Double
    On Error Resume Next
    thresholdDollars = CDbl(ThisWorkbook.names("Config_AlertCCLimitDollars").RefersToRange.Value)
    On Error GoTo 0
    If thresholdDollars <= 0 Then thresholdDollars = 100

    Dim colCCAcctID As Long, colCreditLimit As Long, colCreditAvail As Long
    colCCAcctID = tblCC.ListColumns("AccountID").Index
    colCreditLimit = tblCC.ListColumns("CreditLimit").Index
    colCreditAvail = tblCC.ListColumns("CreditAvailable").Index

    Dim tplCC As Long
    tplCC = modFinance.DetectTemplateRow(tblCC)

    Dim i As Long
    Dim ccAcctID As String
    Dim creditLimit As Double, creditAvail As Double
    Dim alertType As String
    Dim acctName As String
    Dim msg As String, alertID As String
    Dim alertPriority As Long

    For i = 1 To tblCC.ListRows.count
        If i <> tplCC Then
            ccAcctID = CStr(modFinance.Nz(tblCC.ListRows(i).Range.Cells(1, colCCAcctID).Value, ""))
            If ccAcctID <> "" Then
                creditLimit = CDbl(modFinance.Nz(tblCC.ListRows(i).Range.Cells(1, colCreditLimit).Value, 0))

                ' Skip cards with no limit set (closed/inactive data)
                If creditLimit > 0 Then
                    creditAvail = CDbl(modFinance.Nz(tblCC.ListRows(i).Range.Cells(1, colCreditAvail).Value, 0))

                    alertType = ""
                    If creditAvail < 0 Then
                        alertType = "OVER"
                    ElseIf creditAvail <= thresholdDollars Then
                        alertType = "APPROACHING"
                    End If

                    If alertType <> "" Then
                        acctName = GetActiveCCAccountName(ccAcctID)
                        If acctName <> "" Then
                            If alertType = "OVER" Then
                                msg = acctName & " is over its credit limit by " & _
                                      Format(Abs(creditAvail), "#,##0.00") & "!"
                                alertID = "CC-LIMIT-OVER-" & ccAcctID
                                alertPriority = modAlerts.ALERT_PRIORITY_HIGH
                            Else
                                msg = acctName & " is within " & _
                                      Format(creditAvail, "#,##0.00") & _
                                      " of its credit limit."
                                alertID = "CC-LIMIT-APPROACHING-" & ccAcctID
                                alertPriority = modAlerts.ALERT_PRIORITY_LOW
                            End If

                            result.Add modAlerts.NewAlertRecord( _
                                alertPriority, "CC", msg, alertID)
                        End If
                    End If
                End If
            End If
        End If
    Next i
End Function

' Returns INDIVIDUAL alerts for credit cards that have an intro rate (a
' number, 0% included - a very common intro offer) and whose
' IntroExpirationDate falls within today through today +
' Config_AlertIntroRateDays. An expiration date with no intro rate gives
' no reminder.
Public Function CollectIntroRateAlerts() As Collection
    Dim result As Collection
    Set result = New Collection
    Set CollectIntroRateAlerts = result

    Dim tblCC As ListObject
    Set tblCC = modFinance.GetTable("tbl_AcctCreditCard")
    If tblCC Is Nothing Then Exit Function
    If tblCC.ListRows.count = 0 Then Exit Function

    Dim todayDate As Date
    todayDate = CDate(ThisWorkbook.names("Config_TodayNonVol").RefersToRange.Value)

    ' Read advance-notice window; default 30 if missing/invalid
    Dim windowDays As Long
    On Error Resume Next
    windowDays = CLng(ThisWorkbook.names("Config_AlertIntroRateDays").RefersToRange.Value)
    On Error GoTo 0
    If windowDays <= 0 Then windowDays = 30

    Dim colCCAcctID As Long, colIntroExp As Long, colIntroRate As Long
    colCCAcctID = tblCC.ListColumns("AccountID").Index
    colIntroExp = tblCC.ListColumns("IntroExpirationDate").Index
    colIntroRate = tblCC.ListColumns("IntroRate").Index

    Dim tplCC As Long
    tplCC = modFinance.DetectTemplateRow(tblCC)

    Dim i As Long
    Dim ccAcctID As String
    Dim introExpVal As Variant
    Dim introRateVal As Variant
    Dim introExp As Date
    Dim acctName As String
    Dim msg As String, alertID As String

    For i = 1 To tblCC.ListRows.count
        If i <> tplCC Then
            ccAcctID = CStr(modFinance.Nz(tblCC.ListRows(i).Range.Cells(1, colCCAcctID).Value, ""))
            If ccAcctID <> "" Then
                introExpVal = tblCC.ListRows(i).Range.Cells(1, colIntroExp).Value
                introRateVal = tblCC.ListRows(i).Range.Cells(1, colIntroRate).Value

                ' An intro rate is a number (0 counts); a blank is none
                If IsEmpty(introRateVal) Then introExpVal = Empty
                If modFinance.NotANumber(introRateVal) Then introExpVal = Empty
                If VarType(introRateVal) = vbString Then
                    If Len(Trim$(introRateVal)) = 0 Then introExpVal = Empty
                End If

                If IsDate(introExpVal) Then
                    introExp = CDate(introExpVal)

                    ' Alert if expiration is from today through windowDays out
                    If introExp >= todayDate And introExp <= todayDate + windowDays Then
                        acctName = GetActiveCCAccountName(ccAcctID)
                        If acctName <> "" Then
                            msg = "The introductory interest rate for " & acctName & _
                                  " expires " & modFinance.FormatDateShort(introExp) & "."
                            alertID = "CC-INTRO-" & ccAcctID & "-" & _
                                      Format(introExp, "yyyymmdd")

                            result.Add modAlerts.NewAlertRecord( _
                                modAlerts.ALERT_PRIORITY_LOW, "CC", msg, alertID)
                        End If
                    End If
                End If
            End If
        End If
    Next i
End Function
