Attribute VB_Name = "modCashFlow"
'=============================================================================
' Module: modCashFlow
'
' Description:
'   Generates a daily forecast of the target account balance over the
'   configured forecast period. Starts from the account's balance through
'   today (its register balance less the entries dated after today, each
'   of which is added on its own day) and projects forward based on
'   active scheduled transactions; a scheduled transaction whose date or
'   amount can't be read is left out, and the Dashboard says which.
'   Writes output to data_cashflow worksheet for chart/formula consumption.
'
' Output: tbl_CashFlowForecast on the hidden data_cashflow worksheet.
'   Columns, in table order:
'     ForecastDate (Date)
'     ScheduledAmount (Double) - Net amount of the day's scheduled transactions
'                                and entries dated after today
'     ProjectedBalance (Double) - End-of-day projected balance
'     TransactionCount (Long) - Number of those transactions and entries on the day
'
' Dependencies:
'   - Named Ranges: Config_TargetAccount, Config_ForecastDays
'   - Tables: tbl_Accounts, tbl_ScheduledTrans, tbl_Transactions
'   - Named Ranges: Config_DateOfBirth, Config_SSDay (Social Security
'     Monthly paydays, which modFinance.CalculateNextDueDate works out)
'   - Worksheet: data_cashflow (created if missing)
'=============================================================================

Option Explicit

' Module-level constants
Private Const WS_FORECAST_DATA As String = "data_cashflow"
Private Const MAX_FORECAST_DAYS As Long = 365
Private Const MIN_FORECAST_DAYS As Long = 1

' Pay-cycle anchor: the horizon always reaches at least
' ANCHOR_MARGIN_DAYS past the latest upcoming income occurrence, with the
' extension capped at ANCHOR_MAX_EXTENSION_DAYS beyond Config_ForecastDays.
Private Const ANCHOR_MARGIN_DAYS As Long = 3
Private Const ANCHOR_MAX_EXTENSION_DAYS As Long = 35

'=============================================================================
' PUBLIC FUNCTIONS - Main Entry Points
'=============================================================================

'-----------------------------------------------------------------------------
' Public Function: GenerateCashFlowForecast
' Purpose: Main entry point - generates the complete daily forecast array
'
' Returns:
'   Variant - 2D array (0 to ForecastDays-1, 0 to 3) with daily forecast data
'             Returns Empty if configuration is invalid or no data
'
' Array Structure (0-based, 4 columns):
'   Column 0: ForecastDate (Date)
'   Column 1: ScheduledAmount (Double)
'   Column 2: ProjectedBalance (Double)
'   Column 3: TransactionCount (Long)
'-----------------------------------------------------------------------------
Public Function GenerateCashFlowForecast() As Variant

    Dim targetAccountID As String
    Dim forecastDays As Long
    Dim startingBalance As Double
    Dim forecastStartDate As Date
    Dim arrForecast() As Variant
    Dim dictDailyAmounts As Object
    Dim i As Long
    Dim currentDate As Date
    Dim runningBalance As Double
    Dim dailyAmount As Double
    Dim dailyCount As Long
    Dim futureTotal As Double

    ' Initialize return value
    GenerateCashFlowForecast = Empty

    ' Get configuration values (handles AccountName to AccountID lookup)
    If Not GetForecastConfiguration(targetAccountID, forecastDays) Then
        Debug.Print "GenerateCashFlowForecast: Invalid configuration"
        Exit Function
    End If

    ' Get starting balance for target account
    If Not GetAccountCurrentBalance(targetAccountID, startingBalance) Then
        Debug.Print "GenerateCashFlowForecast: Could not retrieve account balance"
        Exit Function
    End If

    ' Forecast starts from today to include any bills due today
    forecastStartDate = Date

    ' Build dictionary of daily scheduled amounts
    Set dictDailyAmounts = BuildDailyScheduledAmounts(targetAccountID, forecastStartDate, forecastDays)

    If dictDailyAmounts Is Nothing Then
        Debug.Print "GenerateCashFlowForecast: Error building daily amounts"
        Exit Function
    End If

    ' The balance holds every entry, whatever its date: the entries dated
    ' after today come off the starting balance and go on their own days
    futureTotal = AddFutureDatedEntries(dictDailyAmounts, targetAccountID, forecastStartDate, _
                                        forecastStartDate + forecastDays - 1)
    startingBalance = modFinance.AsMoney(startingBalance - futureTotal)

    ' Initialize output array (0-based: rows = days, columns = 4 data points)
    ReDim arrForecast(0 To forecastDays - 1, 0 To 3)

    ' Populate forecast array
    runningBalance = startingBalance

    For i = 0 To forecastDays - 1
        currentDate = forecastStartDate + i

        ' Get daily scheduled amount and count from dictionary
        If dictDailyAmounts.Exists(CLng(currentDate)) Then
            dailyAmount = dictDailyAmounts(CLng(currentDate))("Amount")
            dailyCount = dictDailyAmounts(CLng(currentDate))("Count")
        Else
            dailyAmount = 0
            dailyCount = 0
        End If

        ' Calculate end-of-day balance
        runningBalance = modFinance.AsMoney(runningBalance + dailyAmount)   ' Money boundary

        ' Store in array
        arrForecast(i, 0) = currentDate           ' ForecastDate
        arrForecast(i, 1) = modFinance.AsMoney(dailyAmount)   ' ScheduledAmount (money boundary)
        arrForecast(i, 2) = runningBalance        ' ProjectedBalance
        arrForecast(i, 3) = dailyCount            ' TransactionCount
    Next i

    GenerateCashFlowForecast = arrForecast

End Function

'-----------------------------------------------------------------------------
' Public Sub: RefreshCashFlowForecast
' Purpose: Regenerates forecast and writes to data_cashflow worksheet
'          Call this after any transaction or scheduled transaction changes
'          that affect the target account
'-----------------------------------------------------------------------------
Public Sub RefreshCashFlowForecast()

    Dim arrForecast As Variant
    Dim wasManual As Boolean
    Dim wasUpdating As Boolean
    Dim wereEvents As Boolean
    Dim errNum As Long, errDesc As String

    ' GUARD: Save current state, only restore what we changed
    wasManual = (Application.Calculation = xlCalculationManual)
    wasUpdating = Application.ScreenUpdating
    wereEvents = Application.EnableEvents

    ' A failure here is reported and the settings put back: the forecast is
    ' a display that follows the work its callers have already done, so its
    ' failure never reaches their own error messages.
    On Error GoTo RefreshFail
    If Not wasManual Then Application.Calculation = xlCalculationManual
    Application.ScreenUpdating = False
    Application.EnableEvents = False

    ' With no forecast account (none chosen, or the one chosen no longer
    ' exists) the forecast is emptied, as in a new workbook, rather than
    ' left showing the figures of an account it can no longer find.
    If GetTargetAccountID() = "" Then
        Dim tblForecast As ListObject
        Set tblForecast = modFinance.GetTable(modFinance.TBL_CF_FORECAST)
        If tblForecast Is Nothing Then
            Debug.Print "RefreshCashFlowForecast: tbl_CashFlowForecast not found; nothing emptied."
        ElseIf tblForecast.ListRows.count > 0 Then
            modFinance.ClearTableKeepTemplate tblForecast
            Debug.Print "RefreshCashFlowForecast: no forecast account; the forecast was emptied."
        End If
        GoTo CleanExit
    End If

    ' Generate new forecast
    arrForecast = GenerateCashFlowForecast()

    If IsEmpty(arrForecast) Then
        Debug.Print "RefreshCashFlowForecast: No forecast data generated"
        GoTo CleanExit
    End If

    ' Write to worksheet
    WriteForecastToWorksheet arrForecast

    Debug.Print "RefreshCashFlowForecast: Forecast updated for " & _
                (UBound(arrForecast, 1) + 1) & " days"

CleanExit:
    On Error Resume Next
    If Not wasManual Then Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = wereEvents
    Application.ScreenUpdating = wasUpdating
    On Error GoTo 0
    Exit Sub

RefreshFail:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "RefreshCashFlowForecast error: " & errNum & " - " & errDesc & "; the forecast was not updated."
    Resume CleanExit
End Sub

' === Adds debt-plan support ===
Public Function ScheduleNextOccurrenceWithin(ByVal scheduleID As String, _
                                             ByVal forecastDays As Long) As Variant
    ' First occurrence date (>= today, within forecastDays days from today)
    ' for a schedule, from its series NextDueDate, Frequency and AnchorDay
    ' (ignores any NextOnce override). An occurrence already past is not
    ' returned. Returns Empty if not found or no occurrence in the window.
    ' The caller reads the forecast window once (GetForecastConfiguration,
    ' or 60 days when it cannot be read) and passes it for every schedule.
    Dim ws As Worksheet
    Dim lo As ListObject
    Dim i As Long
    Dim nd As Date
    Dim freq As String
    Dim occ As Collection
    Dim dueOcc As Collection
    Dim o As Variant
    Dim best As Variant
    Dim ndVal As Variant
    Dim anchorN As Long

    ScheduleNextOccurrenceWithin = Empty
    If scheduleID = "" Then Exit Function

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("data_sched")
    Set lo = ws.ListObjects("tbl_ScheduledTrans")
    On Error GoTo 0
    If lo Is Nothing Then Exit Function
    If lo.ListRows.count = 0 Then Exit Function

    For i = 1 To lo.ListRows.count
        With lo.ListRows(i).Range
            If CStr(modFinance.Nz(.Cells(1, lo.ListColumns("ScheduleID").Index).Value, "")) = scheduleID Then
                ndVal = .Cells(1, lo.ListColumns("NextDueDate").Index).Value
                If Not IsDate(ndVal) Then Exit Function
                nd = CDate(ndVal)
                freq = CStr(modFinance.Nz(.Cells(1, lo.ListColumns("Frequency").Index).Value, ""))
                anchorN = modFinance.AnchorDayFrom(.Cells(1, lo.ListColumns("AnchorDay").Index).Value, ndVal)
                Set occ = GetScheduledOccurrences(nd, nd, freq, anchorN, Date, _
                                                  Date + forecastDays - 1, 0, dueOcc)
                best = Empty
                For Each o In occ
                    If IsDate(o) Then
                        If IsEmpty(best) Then
                            best = CDate(o)
                        ElseIf CDate(o) < best Then
                            best = CDate(o)
                        End If
                    End If
                Next o
                ScheduleNextOccurrenceWithin = best
                Exit Function
            End If
        End With
    Next i
End Function

Public Function TargetBalanceCurveFor(ByVal targetAccountID As String, _
                                      ByVal forecastDays As Long, _
                                      ByRef outStartDate As Date, _
                                      ByVal planMinOverride As Object) As Variant
    ' The daily projected-balance curve of the forecast target account,
    ' with debt-plan schedules forced to their MINIMUM payment
    ' (planMinOverride: ScheduleID -> minimum). Element i = projected balance
    ' at end of day (outStartDate + i), i = 0..forecastDays-1. Read-only -
    ' it does NOT write tbl_CashFlowForecast, which breaks the
    ' plan<->forecast circular dependency during allocation. The caller
    ' passes the forecast account and window it read once
    ' (GetForecastConfiguration) and does not ask when they cannot be read.
    ' Returns Empty when the starting balance is unavailable; a Nothing
    ' daily dictionary yields a flat curve at the starting balance. The
    ' curve starts, as the forecast does, from the balance through today,
    ' with each entry dated after today on its own day.
    ' Supersedes GetDebtPlanHeadroom: the debt plan now performs the
    ' min-scan per grant against this shared curve.
    ' Horizon note: forecastDays arrives pay-cycle
    ' anchored from GetForecastConfiguration, so the curve always reaches the
    ' latest upcoming income and grants are capped by real pre-payday lows.
    Dim startingBalance As Double
    Dim startDate As Date
    Dim dictDaily As Object
    Dim i As Long
    Dim curDate As Date
    Dim runningBalance As Double
    Dim result() As Double
    Dim futureTotal As Double

    TargetBalanceCurveFor = Empty
    If Not GetAccountCurrentBalance(targetAccountID, startingBalance) Then Exit Function
    If forecastDays < 1 Then Exit Function

    startDate = Date
    outStartDate = startDate
    Set dictDaily = BuildDailyScheduledAmounts(targetAccountID, startDate, forecastDays, planMinOverride)
    If Not dictDaily Is Nothing Then
        futureTotal = AddFutureDatedEntries(dictDaily, targetAccountID, startDate, startDate + forecastDays - 1)
        startingBalance = modFinance.AsMoney(startingBalance - futureTotal)
    End If

    ReDim result(0 To forecastDays - 1)
    runningBalance = startingBalance
    For i = 0 To forecastDays - 1
        curDate = startDate + i
        If Not dictDaily Is Nothing Then
            If dictDaily.Exists(CLng(curDate)) Then
                runningBalance = modFinance.AsMoney(runningBalance + dictDaily(CLng(curDate))("Amount"))   ' Money boundary
            End If
        End If
        result(i) = runningBalance
    Next i

    TargetBalanceCurveFor = result
End Function

'-----------------------------------------------------------------------------
' Public Function: ShouldRefreshForecast
' Purpose: Determines if a transaction change affects the target account
'          Call this before RefreshCashFlowForecast to avoid unnecessary updates
'
' Parameters:
'   accountID - The AccountID of the changed transaction
'   destinationAccountID - (Optional) For transfers, the destination AccountID
'
' Returns:
'   Boolean - True if the change affects the forecast target account
'-----------------------------------------------------------------------------
Public Function ShouldRefreshForecast(ByVal accountID As String, _
                                       Optional ByVal destinationAccountID As String = "") As Boolean

    Dim targetAccountID As String

    ShouldRefreshForecast = False

    ' Get target account ID from configuration
    targetAccountID = GetTargetAccountID()

    If Len(targetAccountID) = 0 Then
        Exit Function
    End If

    ' Check if either account matches target
    If accountID = targetAccountID Then
        ShouldRefreshForecast = True
        Exit Function
    End If

    If Len(destinationAccountID) > 0 Then
        If destinationAccountID = targetAccountID Then
            ShouldRefreshForecast = True
        End If
    End If

End Function

'-----------------------------------------------------------------------------
' Public Function: GetTargetAccountID
' Purpose: Returns the AccountID for the configured target account
'          Performs AccountName to AccountID lookup
'
' Returns:
'   String - The AccountID, or empty string if not found/configured
'-----------------------------------------------------------------------------
Public Function GetTargetAccountID() As String

    Dim rngTargetAccount As Range
    Dim targetAccountName As String
    Dim ws As Worksheet
    Dim lo As ListObject
    Dim colAccountID As ListColumn
    Dim colAccountName As ListColumn
    Dim i As Long

    On Error Resume Next

    GetTargetAccountID = ""

    ' Get Config_TargetAccount named range (contains AccountName)
    Set rngTargetAccount = ThisWorkbook.names("Config_TargetAccount").RefersToRange
    If rngTargetAccount Is Nothing Then
        Debug.Print "GetTargetAccountID: Config_TargetAccount named range not found"
        Exit Function
    End If

    targetAccountName = Trim(CStr(rngTargetAccount.Value))
    If Len(targetAccountName) = 0 Then
        Debug.Print "GetTargetAccountID: Config_TargetAccount is empty"
        Exit Function
    End If

    ' Lookup AccountID from AccountName in tbl_Accounts
    Set ws = ThisWorkbook.Worksheets("data_accts")
    If ws Is Nothing Then
        Debug.Print "GetTargetAccountID: data_accts worksheet not found"
        Exit Function
    End If

    Set lo = ws.ListObjects("tbl_Accounts")
    If lo Is Nothing Then
        Debug.Print "GetTargetAccountID: tbl_Accounts not found"
        Exit Function
    End If

    Set colAccountID = lo.ListColumns("AccountID")
    Set colAccountName = lo.ListColumns("AccountName")

    If colAccountID Is Nothing Or colAccountName Is Nothing Then
        Debug.Print "GetTargetAccountID: Required columns not found"
        Exit Function
    End If

    On Error GoTo 0

    ' Search for matching account name
    For i = 1 To lo.ListRows.count
        If CStr(lo.ListRows(i).Range(colAccountName.Index).Value) = targetAccountName Then
            GetTargetAccountID = CStr(lo.ListRows(i).Range(colAccountID.Index).Value)
            Exit Function
        End If
    Next i

    Debug.Print "GetTargetAccountID: Account '" & targetAccountName & "' not found"

End Function

'=============================================================================
' WORKSHEET OUTPUT FUNCTIONS
'=============================================================================

'-----------------------------------------------------------------------------
' Public Sub: WriteForecastToWorksheet
' Purpose: Writes the forecast array to the data_cashflow worksheet
'
' Parameters:
'   arrForecast - The forecast array from GenerateCashFlowForecast
'-----------------------------------------------------------------------------
Public Sub WriteForecastToWorksheet(ByVal arrForecast As Variant)

    Dim ws As Worksheet
    Dim lo As ListObject
    Dim rowCount As Long
    Dim i As Long
    Dim arrOutput() As Variant

    ' Validate input
    If IsEmpty(arrForecast) Then
        Debug.Print "WriteForecastToWorksheet: Empty forecast array"
        Exit Sub
    End If

    ' The forecast sheet and its table exist natively (never created here).
    Set ws = GetForecastWorksheet()
    If ws Is Nothing Then Exit Sub

    ' Get the table
    On Error Resume Next
    Set lo = ws.ListObjects("tbl_CashFlowForecast")
    On Error GoTo 0

    If lo Is Nothing Then
        Debug.Print "WriteForecastToWorksheet: tbl_CashFlowForecast not found"
        Exit Sub
    End If

    ' Calculate row count
    rowCount = UBound(arrForecast, 1) - LBound(arrForecast, 1) + 1

    ' Clear existing data (keep headers)
    If Not lo.DataBodyRange Is Nothing Then
        lo.DataBodyRange.Delete
    End If

    ' Prepare output array (1-based for Excel, 4 columns)
    ReDim arrOutput(1 To rowCount, 1 To 4)

    For i = 0 To rowCount - 1
        arrOutput(i + 1, 1) = arrForecast(i, 0)  ' ForecastDate
        ' Currency columns quantize to whole cents at the array
        ' boundary (single choke point before the bulk table write).
        arrOutput(i + 1, 2) = modFinance.AsMoney(arrForecast(i, 1))  ' ScheduledAmount
        arrOutput(i + 1, 3) = modFinance.AsMoney(arrForecast(i, 2))  ' ProjectedBalance
        arrOutput(i + 1, 4) = arrForecast(i, 3)  ' TransactionCount
    Next i

    ' Resize table and write data
    lo.Resize lo.Range.Resize(rowCount + 1, 4)  ' +1 for header row

    ' Write data to table body
    If rowCount > 0 Then
        lo.DataBodyRange.Value = arrOutput
    End If

    ' Appearance is native: the sheet's columns carry the date, money
    ' and count formats, so rows added by the resize inherit them.

End Sub

'-----------------------------------------------------------------------------
' Private Function: GetForecastWorksheet
' Purpose: Returns the data_cashflow worksheet.  The sheet and its table
'          tbl_CashFlowForecast exist natively and are never created by
'          code; a missing sheet is reported and the forecast write is
'          skipped (restore the sheet from the pristine copy).
'
' Returns:
'   Worksheet - The data_cashflow worksheet, or Nothing if it is missing
'-----------------------------------------------------------------------------
Private Function GetForecastWorksheet() As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(WS_FORECAST_DATA)
    On Error GoTo 0

    If ws Is Nothing Then
        MsgBox "The forecast data sheet '" & WS_FORECAST_DATA & "' is missing. " & _
               "Restore it from the pristine copy of the workbook.", _
               vbExclamation, "Cash Flow Forecast"
    End If
    Set GetForecastWorksheet = ws
End Function

'=============================================================================
' HELPER FUNCTIONS - Configuration
'=============================================================================

'-----------------------------------------------------------------------------
' Public Function: GetForecastConfiguration
' Purpose: Retrieves and validates configuration from named ranges
'          Performs AccountName to AccountID lookup
'          The debt plan reads it once per plan and passes the account and
'          the window to ScheduleNextOccurrenceWithin and TargetBalanceCurveFor
'
' Parameters:
'   outTargetAccountID - (ByRef) Returns the target account ID
'   outForecastDays - (ByRef) Returns the number of forecast days
'
' Returns:
'   Boolean - True if configuration is valid, False otherwise
'-----------------------------------------------------------------------------
Public Function GetForecastConfiguration(ByRef outTargetAccountID As String, _
                                          ByRef outForecastDays As Long) As Boolean

    Dim rngForecastDays As Range

    On Error Resume Next

    GetForecastConfiguration = False

    ' Get target account ID (handles AccountName lookup)
    outTargetAccountID = GetTargetAccountID()
    If Len(outTargetAccountID) = 0 Then
        Debug.Print "GetForecastConfiguration: Could not resolve target account"
        Exit Function
    End If

    ' Get Config_ForecastDays named range
    Set rngForecastDays = ThisWorkbook.names("Config_ForecastDays").RefersToRange
    If rngForecastDays Is Nothing Then
        Debug.Print "GetForecastConfiguration: Config_ForecastDays named range not found"
        Exit Function
    End If

    On Error GoTo 0

    ' Validate forecast days
    If Not IsNumeric(rngForecastDays.Value) Then
        Debug.Print "GetForecastConfiguration: Config_ForecastDays is not numeric"
        Exit Function
    End If

    outForecastDays = CLng(rngForecastDays.Value)

    If outForecastDays < MIN_FORECAST_DAYS Or outForecastDays > MAX_FORECAST_DAYS Then
        Debug.Print "GetForecastConfiguration: Config_ForecastDays out of range (" & _
                    MIN_FORECAST_DAYS & "-" & MAX_FORECAST_DAYS & ")"
        Exit Function
    End If

    ' Pay-cycle anchor: extend the window at least
    ' through the latest upcoming income occurrence for the target account.
    ' Every consumer of this configuration inherits the anchored horizon:
    ' forecast table, chart, Dashboard forecast summary, affordability curve,
    ' and overdraft scan.
    outForecastDays = GetAnchoredForecastDays(outTargetAccountID, outForecastDays)

    GetForecastConfiguration = True

End Function

'-----------------------------------------------------------------------------
' Private Function: GetAccountCurrentBalance
' Purpose: Retrieves the current balance for the specified account
'
' Parameters:
'   accountID - The AccountID to look up
'   outBalance - (ByRef) Returns the current balance
'
' Returns:
'   Boolean - True if balance found, False otherwise
'-----------------------------------------------------------------------------
Private Function GetAccountCurrentBalance(ByVal accountID As String, _
                                          ByRef outBalance As Double) As Boolean
    Dim found As Boolean
    outBalance = modFinance.GetAccountBalance(accountID, found)
    GetAccountCurrentBalance = found
    If Not found Then Debug.Print "GetAccountCurrentBalance: Account " & accountID & " not found"
End Function

'-----------------------------------------------------------------------------
' Private Function: AddFutureDatedEntries
' Purpose: The account's register balance holds every entry, whatever its
'          date. Each entry of the account dated after startDate is added to
'          the daily dictionary on its own day when that day falls in the
'          window (startDate through endDate), and the total of all of them
'          is returned, for the caller to take off the starting balance. The
'          entries' signed amounts (the column the balance itself sums) are
'          read in one block; one that is not a number is left out.
'-----------------------------------------------------------------------------
Private Function AddFutureDatedEntries(ByVal dictDaily As Object, ByVal accountID As String, _
                                       ByVal startDate As Date, ByVal endDate As Date) As Double
    Dim tbl As ListObject
    Dim accts As Variant, dates As Variant, amounts As Variant
    Dim r As Long
    Dim onDay As Date
    Dim dayKey As Long
    Dim total As Double
    Dim dayRecord As Object
    Dim errNum As Long, errDesc As String

    AddFutureDatedEntries = 0
    If dictDaily Is Nothing Then Exit Function
    On Error GoTo FutureFail

    Set tbl = modFinance.GetTable(modFinance.TBL_TRANSACTIONS)
    If tbl Is Nothing Then
        Debug.Print "AddFutureDatedEntries: tbl_Transactions not found; no entries dated after today taken out."
        Exit Function
    End If
    accts = modFinance.ReadTableColumn(tbl, "AccountID")
    dates = modFinance.ReadTableColumn(tbl, "TransDate")
    amounts = modFinance.ReadTableColumn(tbl, "SignedAmount")
    If Not IsArray(accts) Then Exit Function
    If Not IsArray(dates) Then Exit Function
    If Not IsArray(amounts) Then Exit Function

    total = 0
    For r = 1 To UBound(accts, 1)
        If modFinance.CellKey(accts(r, 1)) = accountID Then
            If IsDate(dates(r, 1)) Then
                onDay = DateSerial(Year(CDate(dates(r, 1))), Month(CDate(dates(r, 1))), Day(CDate(dates(r, 1))))
                If onDay > startDate Then
                    If modFinance.NotANumber(amounts(r, 1)) Then
                        Debug.Print "AddFutureDatedEntries: an entry of " & accountID & " dated " & _
                                    modFinance.FormatDateShort(onDay) & " has no signed amount; left out."
                    ElseIf VarType(amounts(r, 1)) = vbString Then
                        ' "" (a blank amount gives a blank signed amount): nothing to count
                    ElseIf Not IsEmpty(amounts(r, 1)) Then
                        total = total + CDbl(amounts(r, 1))
                        If onDay <= endDate Then
                            dayKey = CLng(onDay)
                            If Not dictDaily.Exists(dayKey) Then
                                Set dayRecord = CreateObject("Scripting.Dictionary")
                                dayRecord("Amount") = 0#
                                dayRecord("Count") = 0&
                                dictDaily.Add dayKey, dayRecord
                            End If
                            dictDaily(dayKey)("Amount") = dictDaily(dayKey)("Amount") + CDbl(amounts(r, 1))
                            dictDaily(dayKey)("Count") = dictDaily(dayKey)("Count") + 1
                        End If
                    End If
                End If
            End If
        End If
    Next r
    AddFutureDatedEntries = modFinance.AsMoney(total)
    Exit Function

FutureFail:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "AddFutureDatedEntries error: " & errNum & " - " & errDesc & _
                "; the forecast starts from the whole register balance."
    AddFutureDatedEntries = 0
End Function

'=============================================================================
' PRIVATE HELPER FUNCTIONS - Scheduled Transaction Processing
'=============================================================================

Private Function AmortizationPaymentsByDate(ByVal loanAccountID As String) As Object
    ' Dictionary of the loan's UNPAID amortization rows: the row's date
    ' (as a day number) -> that row's own scheduled payment plus the loan's
    ' escrow items that apply on that date. A loan series forecasts each
    ' occurrence at the row falling on the same day, so a balloon final
    ' payment, an interest-only period, a re-amortized tail and a change of
    ' escrow from a date all forecast at their true size. An occurrence
    ' with no row on its day keeps the series amount. Returns an empty
    ' dictionary when nothing matches.
    Dim result As Object
    Set result = CreateObject("Scripting.Dictionary")
    Set AmortizationPaymentsByDate = result
    If loanAccountID = "" Then Exit Function

    Dim escItems As Collection, r As Long
    Set escItems = modEscrow.GetEscrowItemsForAccount(loanAccountID, False)

    ' The schedule is read in one block: this runs for every loan series
    ' each time the forecast is built.
    Dim tblA As ListObject
    Set tblA = modFinance.GetTable(modFinance.TBL_AMORTIZATION)
    If tblA Is Nothing Then
        Debug.Print "AmortizationPaymentsByDate: amortization table not found; series amounts used."
        Exit Function
    End If
    Dim vals As Variant
    vals = modFinance.ReadTableBody(tblA)
    If Not IsArray(vals) Then Exit Function
    Dim colAcct As Long, colDate As Long, colPay As Long, colPaid As Long, colProj As Long
    colAcct = modFinance.TableColumnNumber(tblA, "AccountID")
    colDate = modFinance.TableColumnNumber(tblA, "ScheduledDate")
    colPay = modFinance.TableColumnNumber(tblA, "ScheduledPayment")
    colPaid = modFinance.TableColumnNumber(tblA, "IsPaid")
    colProj = modFinance.TableColumnNumber(tblA, "IsProjection")
    If colAcct = 0 Or colDate = 0 Or colPay = 0 Or colPaid = 0 Or colProj = 0 Then
        Debug.Print "AmortizationPaymentsByDate: a schedule column is missing; series amounts used."
        Exit Function
    End If
    Dim dayKey As Long
    For r = 1 To UBound(vals, 1)
        If modFinance.CellKey(vals(r, colAcct)) = loanAccountID Then
            If Not modFinance.IsYesOrTrue(vals(r, colPaid)) Then
                If Not modFinance.IsYesOrTrue(vals(r, colProj)) Then
                    If IsDate(vals(r, colDate)) Then
                        dayKey = CLng(CDate(vals(r, colDate)))
                        result(dayKey) = modFinance.AsMoney(CDbl(modFinance.Nz(vals(r, colPay), 0)) + _
                            modEscrow.EscrowTotalOn(escItems, CDate(vals(r, colDate))))
                    End If
                End If
            End If
        End If
    Next r
End Function

'-----------------------------------------------------------------------------
' Private Function: BuildDailyScheduledAmounts
' Purpose: Builds a dictionary of daily net scheduled amounts for the forecast period
'
' Parameters:
'   targetAccountID - The account to forecast
'   startDate - First date of forecast period
'   numDays - Number of days to forecast
'
' Returns:
'   Object - Scripting.Dictionary keyed by date (as Long), containing nested
'            Dictionary with "Amount" (Double) and "Count" (Long)
'
' A schedule reaches the forecast when it is paid from the account, paid
' into it, or - for its next occurrence only - when a waiting one-time
' change pays it from the account (NextOnceAccount); a one-time change
' paying from another account takes its next occurrence away from the
' account. A schedule whose date or amount can't be read
' (ScheduleRowUnreadable) is left out, with a line in the Immediate window.
'-----------------------------------------------------------------------------
Private Function BuildDailyScheduledAmounts(ByVal targetAccountID As String, _
                                            ByVal startDate As Date, _
                                            ByVal numDays As Long, _
                                            Optional ByVal planMinOverride As Object = Nothing) As Object

    Dim dictDaily As Object
    Dim ws As Worksheet
    Dim lo As ListObject
    Dim arrScheduled As Variant
    Dim colIndices As Object
    Dim i As Long
    Dim endDate As Date
    Dim targetAcctClass As String

    ' Scheduled transaction fields
    Dim schedAccountID As String
    Dim schedDestAccountID As String
    Dim schedAmount As Double
    Dim schedNextDue As Date
    Dim schedFrequency As String
    Dim schedIsActive As Boolean
    Dim schedSourceType As String

    ' Calculated values
    Dim effectiveAmount As Double
    Dim occurrences As Collection
    Dim amortByDate As Object
    Dim rowAmount As Double
    Dim dateKey As Long
    Dim dictDayData As Object

    ' Occurrences and the anchor day
    Dim seriesDue As Date
    Dim schedAnchor As Long
    Dim catchUpN As Long
    Dim dueOcc As Collection
    Dim k As Long
    Dim sourceKey As Long
    Dim onceUsed As Boolean
    Dim loanAcctCF As String
    Dim loanExtraCF As Double
    Dim nextPayerID As String
    Dim schedSID As String
    Dim isOverridden As Boolean
    Dim hasOnce As Boolean
    Dim onceActiveCF As Variant

    On Error Resume Next

    Set BuildDailyScheduledAmounts = Nothing
    Set dictDaily = CreateObject("Scripting.Dictionary")
    ' Look up target account class once (lookup is invariant during this refresh)
    targetAcctClass = modFinance.GetAccountClass(targetAccountID)


    endDate = startDate + numDays - 1

    ' Get scheduled transactions table
    Set ws = ThisWorkbook.Worksheets("data_sched")
    If ws Is Nothing Then
        Debug.Print "BuildDailyScheduledAmounts: data_sched worksheet not found"
        Exit Function
    End If

    Set lo = ws.ListObjects("tbl_ScheduledTrans")
    If lo Is Nothing Then
        Debug.Print "BuildDailyScheduledAmounts: tbl_ScheduledTrans not found"
        Exit Function
    End If

    On Error GoTo 0

    ' Exit if no data
    If lo.ListRows.count = 0 Then
        Set BuildDailyScheduledAmounts = dictDaily
        Exit Function
    End If

    ' Get column indices
    Set colIndices = GetScheduledTransColumnIndices(lo)
    If colIndices Is Nothing Then
        Debug.Print "BuildDailyScheduledAmounts: Could not get column indices"
        Exit Function
    End If

    ' Load all data into array for performance
    arrScheduled = lo.DataBodyRange.Value

    ' Process each scheduled transaction
    For i = 1 To UBound(arrScheduled, 1)

        ' Check if active
        If IsNull(arrScheduled(i, colIndices("IsActive"))) Or _
           IsEmpty(arrScheduled(i, colIndices("IsActive"))) Then
            GoTo NextScheduled
        End If

        If isError(arrScheduled(i, colIndices("IsActive"))) Then GoTo NextScheduled
        schedIsActive = modFinance.IsYesOrTrue(arrScheduled(i, colIndices("IsActive")))
        If Not schedIsActive Then GoTo NextScheduled

        ' Get account IDs (blank for an empty cell)
        schedAccountID = modFinance.CellKey(arrScheduled(i, colIndices("AccountID")))
        schedDestAccountID = modFinance.CellKey(arrScheduled(i, colIndices("DestinationAccountID")))
        schedSID = modFinance.CellKey(arrScheduled(i, colIndices("ScheduleID")))

        ' Minimums-only headroom pass. When planMinOverride is supplied
        ' (ScheduleID -> minimum payment), plan-account schedules are forced to
        ' their minimum and any NextOnce override is ignored, so the extra being
        ' sized is not double-counted. Default (Nothing) => behavior unchanged.
        isOverridden = False
        If Not planMinOverride Is Nothing Then
            If schedSID <> "" Then isOverridden = planMinOverride.Exists(schedSID)
        End If

        ' A waiting one-time change: it may pay its occurrence from another
        ' account (ignored in the headroom pass)
        hasOnce = False
        onceActiveCF = arrScheduled(i, colIndices("NextOnceActive"))
        If Not isError(onceActiveCF) Then hasOnce = modFinance.IsYesOrTrue(onceActiveCF)
        If isOverridden Then hasOnce = False
        nextPayerID = schedAccountID
        If hasOnce Then
            If modFinance.CellKey(arrScheduled(i, colIndices("NextOnceAccount"))) <> "" Then
                nextPayerID = modFinance.CellKey(arrScheduled(i, colIndices("NextOnceAccount")))
            End If
        End If

        ' Check if this transaction affects target account
        If schedAccountID <> targetAccountID And schedDestAccountID <> targetAccountID _
           And nextPayerID <> targetAccountID Then
            GoTo NextScheduled
        End If

        ' A date or amount that can't be read leaves the schedule out
        If ScheduleRowUnreadable(arrScheduled(i, colIndices("NextDueDate")), _
                                 arrScheduled(i, colIndices("EffectiveAmount")), _
                                 arrScheduled(i, colIndices("NextOnceActive")), _
                                 arrScheduled(i, colIndices("NextOnceAmount"))) Then
            Debug.Print "BuildDailyScheduledAmounts: " & schedSID & " (" & _
                modFinance.CellKey(arrScheduled(i, colIndices("PayeeName"))) & _
                ") has a date or an amount that can't be read; left out of the forecast"
            GoTo NextScheduled
        End If

        ' Get transaction details
        schedSourceType = modFinance.CellKey(arrScheduled(i, colIndices("SourceType")))

        ' The series date; a one-time override's date replaces it as the next
        ' occurrence below.
        If IsNull(arrScheduled(i, colIndices("NextDueDate"))) Or _
           IsEmpty(arrScheduled(i, colIndices("NextDueDate"))) Then
            GoTo NextScheduled
        End If
        seriesDue = CDate(arrScheduled(i, colIndices("NextDueDate")))
        schedNextDue = seriesDue

        schedFrequency = modFinance.CellKey(arrScheduled(i, colIndices("Frequency")))
        schedAnchor = modFinance.AnchorDayFrom(arrScheduled(i, colIndices("AnchorDay")), seriesDue)

        ' Check for one-time override - substitute due date and amount when active
        If hasOnce Then
            ' An active override with a valid date is the next occurrence,
            ' before today or not: posting takes it, with the override's
            ' amount, as it takes an overdue series date. Without a valid
            ' date the series date stands, as it does when posting.
            Dim onceDueCF As Variant
            onceDueCF = arrScheduled(i, colIndices("NextOnceDueDate"))
            If IsNull(onceDueCF) Or IsEmpty(onceDueCF) Then
                hasOnce = False
            ElseIf Not IsDate(onceDueCF) Then
                hasOnce = False
            Else
                schedNextDue = CDate(onceDueCF)
            End If
        End If
        ' Without a one-time change the series account pays the next
        ' occurrence too; a schedule that reached the account only through
        ' the change no longer does
        If Not hasOnce Then
            nextPayerID = schedAccountID
            If schedAccountID <> targetAccountID And schedDestAccountID <> targetAccountID Then
                GoTo NextScheduled
            End If
        End If

        ' Use EffectiveAmount column (handles UseDebtPlanAmount placeholder)
        If IsNull(arrScheduled(i, colIndices("EffectiveAmount"))) Or _
           IsEmpty(arrScheduled(i, colIndices("EffectiveAmount"))) Then
            schedAmount = 0
        Else
            schedAmount = CDbl(arrScheduled(i, colIndices("EffectiveAmount")))
        End If
        If isOverridden Then schedAmount = CDbl(planMinOverride(schedSID))

        ' Override amount: use NextOnceAmount if override is active and value is present
        If hasOnce Then
            Dim onceAmtCF As Variant
            onceAmtCF = arrScheduled(i, colIndices("NextOnceAmount"))
            If Not IsNull(onceAmtCF) And Not IsEmpty(onceAmtCF) Then
                schedAmount = CDbl(onceAmtCF)
            End If
        End If

        ' Calculate effective amount based on source type and which account
        ' is target (the next occurrence is paid from nextPayerID)
        effectiveAmount = CalculateEffectiveAmountForAccount( _
            schedSourceType, schedAmount, nextPayerID, schedDestAccountID, targetAccountID, targetAcctClass)

        ' The occurrences in the forecast window, in the order posting makes
        ' them: the next occurrence (the override's date when one is active),
        ' then the series after its current date. When the next occurrence
        ' has passed, it and the missed series dates are forecast on the
        ' window's first day - as many as one Post All Due would post.
        catchUpN = modFinance.CatchUpLimitFor(schedFrequency, _
            CStr(modFinance.Nz(arrScheduled(i, colIndices("DebtPaymentType")), "")), _
            CStr(modFinance.Nz(arrScheduled(i, colIndices("LinkedDebtAccountID")), "")))
        Set occurrences = GetScheduledOccurrences(schedNextDue, seriesDue, schedFrequency, _
                              schedAnchor, startDate, endDate, catchUpN, dueOcc)

        ' A loan series posts what its amortization row says, so each
        ' occurrence falling on an unpaid row's day is forecast at that
        ' row's payment (plus escrow, plus the debt plan's extra for the
        ' loan, which the posting run pays as extra principal): a balloon
        ' final payment, or an interest-only period, is then its true size.
        ' Dates with no row keep the series amount. The loan is the linked
        ' debt account (the destination account when no link is stored).
        ' The minimums-only pass (planMinOverride supplied) carries no
        ' plan extra.
        Set amortByDate = Nothing
        loanAcctCF = ""
        loanExtraCF = 0
        If schedSourceType = "Amortization Schedule" Then
            loanAcctCF = CStr(modFinance.Nz(arrScheduled(i, colIndices("LinkedDebtAccountID")), ""))
            If loanAcctCF = "" Then
                Debug.Print "BuildDailyScheduledAmounts: loan schedule " & schedSID & _
                    " has no linked debt account; its destination account is used"
                loanAcctCF = schedDestAccountID
            End If
            Set amortByDate = AmortizationPaymentsByDate(loanAcctCF)
            If planMinOverride Is Nothing Then loanExtraCF = modDebtPlan.PlanExtraForLoan(loanAcctCF)
        End If

        ' Add each occurrence to daily dictionary
        ' When override is active, use override amount only for the
        ' override date; revert to regular amount for series dates.
        Dim seriesEffective As Double
        If hasOnce Then
            ' Recalculate effective amount using original EffectiveAmount (not override)
            Dim origSchedAmt As Double
            If IsNull(arrScheduled(i, colIndices("EffectiveAmount"))) Or _
               IsEmpty(arrScheduled(i, colIndices("EffectiveAmount"))) Then
                origSchedAmt = 0
            Else
                origSchedAmt = CDbl(arrScheduled(i, colIndices("EffectiveAmount")))
            End If
            seriesEffective = CalculateEffectiveAmountForAccount( _
                schedSourceType, origSchedAmt, schedAccountID, schedDestAccountID, targetAccountID, targetAcctClass)
        Else
            seriesEffective = effectiveAmount
        End If

        ' A HELOC in its draw period is forecast at what a post would pay, as
        ' Schedule & Pay Bills shows it: the next payment at what its Payment
        ' Option pays today (DrawHELOCPaymentDue), and each later payment by
        ' the series' option (DrawHELOCSeriesPayment: Interest Only at today's
        ' interest, Debt Plan at the plan's payment, Current Balance at
        ' nothing, Custom at its amount). The minimums-only pass keeps the
        ' minimum it was given.
        Dim drawDueCF As Double, drawNextCF As Boolean, drawSeriesCF As Double
        Dim drawHelocCF As String
        drawNextCF = False
        drawDueCF = 0
        drawSeriesCF = 0
        If Not isOverridden And schedSID <> "" Then
            If CStr(modFinance.Nz(arrScheduled(i, colIndices("DebtPaymentType")), "")) = "HELOC" Then
                drawHelocCF = CStr(modFinance.Nz(arrScheduled(i, colIndices("LinkedDebtAccountID")), ""))
                If modScheduler.DrawHELOCPaymentDue(schedSID, drawHelocCF, schedFrequency, drawDueCF) Then
                    effectiveAmount = CalculateEffectiveAmountForAccount( _
                        schedSourceType, drawDueCF, nextPayerID, schedDestAccountID, targetAccountID, targetAcctClass)
                    drawNextCF = True
                End If
                If modScheduler.DrawHELOCSeriesPayment(schedSID, drawHelocCF, schedFrequency, drawSeriesCF) Then
                    seriesEffective = CalculateEffectiveAmountForAccount( _
                        schedSourceType, drawSeriesCF, schedAccountID, schedDestAccountID, targetAccountID, targetAcctClass)
                End If
            End If
        End If

        ' Each occurrence lands on its forecast day and is priced by its own
        ' due date: the override's amount (or a draw-period HELOC's payment
        ' due today) for the next occurrence, a loan row's payment on its
        ' row's date, otherwise the series amount.
        onceUsed = False
        For k = 1 To occurrences.count
            dateKey = CLng(CDate(occurrences(k)))
            sourceKey = CLng(CDate(dueOcc(k)))

            If Not dictDaily.Exists(dateKey) Then
                Set dictDayData = CreateObject("Scripting.Dictionary")
                dictDayData("Amount") = 0#
                dictDayData("Count") = 0&
                dictDaily.Add dateKey, dictDayData
            End If

            ' Use override amount for the override occurrence only
            Dim useAmount As Double
            If (hasOnce Or drawNextCF) And Not onceUsed And sourceKey = CLng(schedNextDue) Then
                useAmount = effectiveAmount
                onceUsed = True
            ElseIf Not amortByDate Is Nothing Then
                If amortByDate.Exists(sourceKey) Then
                    rowAmount = modFinance.AsMoney(CDbl(amortByDate(sourceKey)) + loanExtraCF)
                    useAmount = CalculateEffectiveAmountForAccount( _
                        schedSourceType, rowAmount, schedAccountID, schedDestAccountID, targetAccountID, targetAcctClass)
                Else
                    useAmount = seriesEffective
                End If
            Else
                useAmount = seriesEffective
            End If

            dictDaily(dateKey)("Amount") = dictDaily(dateKey)("Amount") + useAmount
            dictDaily(dateKey)("Count") = dictDaily(dateKey)("Count") + 1
        Next k

NextScheduled:
    Next i

    Set BuildDailyScheduledAmounts = dictDaily

End Function

'-----------------------------------------------------------------------------
' Private Function: GetScheduledTransColumnIndices
' Purpose: Returns a dictionary mapping column names to their indices
'
' Parameters:
'   lo - The tbl_ScheduledTrans ListObject
'
' Returns:
'   Object - Scripting.Dictionary of column name -> index
'-----------------------------------------------------------------------------
Private Function GetScheduledTransColumnIndices(ByVal lo As ListObject) As Object

    Dim dict As Object
    Dim requiredColumns As Variant
    Dim colName As Variant
    Dim colIdx As Long

    Set GetScheduledTransColumnIndices = Nothing
    Set dict = CreateObject("Scripting.Dictionary")

    requiredColumns = Array("AccountID", "DestinationAccountID", "SourceType", _
                            "EffectiveAmount", "NextDueDate", "Frequency", "IsActive", _
                            "NextOnceActive", "NextOnceAmount", "NextOnceDueDate", _
                            "NextOnceAccount", "PayeeName", _
                            "ScheduleID", "AnchorDay", "DebtPaymentType", _
                            "LinkedDebtAccountID")

    For Each colName In requiredColumns
        colIdx = 0
        On Error Resume Next
        colIdx = lo.ListColumns(CStr(colName)).Index
        On Error GoTo 0
        If colIdx = 0 Then
            Debug.Print "GetScheduledTransColumnIndices: Column " & colName & " not found"
            Exit Function
        End If
        dict(CStr(colName)) = colIdx
    Next colName

    Set GetScheduledTransColumnIndices = dict

End Function

'-----------------------------------------------------------------------------
' Private Function: CalculateEffectiveAmountForAccount
' Purpose: Determines the signed amount effect on the target account
'
' Parameters:
'   amount - The transaction amount for source, the negative transaction amount for destination
'   accountID - Source account ID
'   destAccountID - Destination account ID (for transfers)
'   targetAccountID - The account being forecasted
'
' Returns:
'   Double - Signed amount (positive = increases balance, negative = decreases)
'-----------------------------------------------------------------------------
Private Function CalculateEffectiveAmountForAccount(ByVal sourceType As String, _
                                                     ByVal amount As Double, _
                                                     ByVal accountID As String, _
                                                     ByVal destAccountID As String, _
                                                     ByVal targetAccountID As String, _
                                                     ByVal acctClass As String) As Double

    Dim effectiveAmount As Double

    effectiveAmount = 0

    ' If target account is the source (AccountID), flip the sign
    If accountID = targetAccountID Then
        effectiveAmount = amount * -1

    ' If target account is the destination, use amount as-is
    ElseIf destAccountID = targetAccountID Then
        effectiveAmount = amount
    End If

    ' Liability accounts use the opposite sign convention from assets:
    ' a Charge raises the balance owed; a Credit lowers it; a Transfer
    ' IN (payment received) lowers it. Flip the asset-convention result.
    If acctClass = "Liability" Then
        effectiveAmount = effectiveAmount * -1
    End If

    CalculateEffectiveAmountForAccount = effectiveAmount

End Function

'=============================================================================
' PRIVATE HELPER FUNCTIONS - Date/Frequency Calculations
'=============================================================================

'-----------------------------------------------------------------------------
' Public Function: GetScheduledOccurrences
' Purpose: The occurrences of one scheduled transaction, in the order posting
'          makes them, each date stepped by modFinance.CalculateNextDueDate -
'          the step posting uses - so the forecast, the debt plan and posting
'          agree for every frequency.
'
' Parameters:
'   firstDate    - The next occurrence: the series NextDueDate, or an active
'                  one-time override's date
'   seriesDue    - The series NextDueDate; the series continues after it
'   frequency    - Frequency name (modFinance.FrequencyRule)
'   anchorDay    - The schedule's anchor day (modFinance.AnchorDayFrom)
'   rangeStart   - Start of the window
'   rangeEnd     - End of the window
'   catchUpLimit - 0: each occurrence falls on its own date, and one before
'                  the window is left out. Above 0: the first run posting
'                  makes - on the next occurrence's date, or on rangeStart
'                  when that date has passed - holds the next occurrence and
'                  every series date up to that day, catchUpLimit of them at
'                  most (modFinance.CatchUpLimitFor), and all of them fall on
'                  that day, as Post All Due posts them; the rest of a run
'                  over the limit is left out.
'   dueDates     - Receives each returned occurrence's own due date, in the
'                  same order (for pricing an occurrence by its date)
'
' Returns:
'   Collection - the day each occurrence falls on, from rangeStart through
'                rangeEnd
'-----------------------------------------------------------------------------
Public Function GetScheduledOccurrences(ByVal firstDate As Date, _
                                        ByVal seriesDue As Date, _
                                        ByVal frequency As String, _
                                        ByVal anchorDay As Long, _
                                        ByVal rangeStart As Date, _
                                        ByVal rangeEnd As Date, _
                                        ByVal catchUpLimit As Long, _
                                        ByRef dueDates As Collection) As Collection
    Dim result As Collection
    Dim stepFreq As String
    Dim stepKind As String, stepCount As Long, perYear As Double
    Dim day1 As Long, day2 As Long
    Dim runDay As Date
    Dim inRun As Long
    Dim d As Date, nd As Date
    Dim guardN As Long

    Set result = New Collection
    Set dueDates = New Collection
    Set GetScheduledOccurrences = result

    ' The step: the frequency's own, or Monthly for a name the list does
    ' not know. Twice Monthly paydays are read once for all the steps.
    stepFreq = frequency
    If Not modFinance.FrequencyRule(frequency, stepKind, stepCount, perYear) Then stepFreq = "Monthly"
    If stepKind = "TwiceMonthly" Then modFinance.TwiceMonthlyDays day1, day2

    ' The next occurrence.
    If catchUpLimit > 0 Then
        runDay = firstDate
        If runDay < rangeStart Then runDay = rangeStart
        If runDay <= rangeEnd Then
            result.Add runDay
            dueDates.Add firstDate
        End If
        inRun = 1
    ElseIf firstDate >= rangeStart And firstDate <= rangeEnd Then
        result.Add firstDate
        dueDates.Add firstDate
    End If
    If stepKind = "Once" Then Exit Function

    ' The series after its current date.
    d = seriesDue
    Do
        If stepKind = "TwiceMonthly" Then
            nd = modFinance.NextTwiceMonthlyDate(d, day1, day2)
        Else
            nd = modFinance.CalculateNextDueDate(d, stepFreq, anchorDay)
        End If
        If nd <= d Then
            Debug.Print "GetScheduledOccurrences: '" & frequency & "' did not advance from " & d
            Exit Do
        End If
        d = nd
        If catchUpLimit > 0 And d <= runDay Then
            ' Part of the first run: it falls on the run's day.
            If inRun < catchUpLimit And runDay <= rangeEnd Then
                result.Add runDay
                dueDates.Add d
                inRun = inRun + 1
            End If
        Else
            If d > rangeEnd Then Exit Do
            If d >= rangeStart Then
                result.Add d
                dueDates.Add d
            End If
        End If
        guardN = guardN + 1
        If guardN > 20000 Then
            Debug.Print "GetScheduledOccurrences: step limit reached for '" & frequency & "'"
            Exit Do
        End If
    Loop
End Function

' Returns a single alert when the cash flow forecast for the current
' Config_TargetAccount (Asset class only) shows ProjectedBalance < 0 on any
' day. Skips Credit Card targets (CC over-limit handled by CC Limit detector).
' Calls RefreshCashFlowForecast first to ensure tbl_CashFlowForecast is current.
Public Function CollectCashFlowOverdrawAlert(Optional ByVal assumeForecastFresh As Boolean = False) As Collection
    Dim result As Collection
    Set result = New Collection
    Set CollectCashFlowOverdrawAlert = result

    ' Read Config_TargetAccount (stores account name)
    Dim targetName As String
    On Error Resume Next
    targetName = CStr(ThisWorkbook.names("Config_TargetAccount").RefersToRange.Value)
    On Error GoTo 0
    If targetName = "" Then Exit Function

    ' Resolve to AccountID
    Dim targetAccountID As String
    targetAccountID = modFinance.GetAccountIDByName(targetName)
    If targetAccountID = "" Then Exit Function

    ' Asset class only
    If modFinance.GetAccountClass(targetAccountID) <> "Asset" Then Exit Function

    ' Ensure forecast is fresh (caller may certify it already is,
    ' e.g. Workbook_Open right after RefreshDebtPlan)
    If Not assumeForecastFresh Then RefreshCashFlowForecast

    Dim tbl As ListObject
    Set tbl = modFinance.GetTable("tbl_CashFlowForecast")
    If tbl Is Nothing Then Exit Function
    If tbl.ListRows.count = 0 Then Exit Function

    Dim colDate As Long, colBalance As Long
    colDate = tbl.ListColumns("ForecastDate").Index
    colBalance = tbl.ListColumns("ProjectedBalance").Index

    Dim earliestOverdrawDate As Date
    earliestOverdrawDate = 0

    Dim i As Long
    Dim balVal As Variant, dateVal As Variant
    For i = 1 To tbl.ListRows.count
        balVal = tbl.ListRows(i).Range.Cells(1, colBalance).Value
        If IsNumeric(balVal) Then
            If CDbl(balVal) < 0 Then
                dateVal = tbl.ListRows(i).Range.Cells(1, colDate).Value
                If IsDate(dateVal) Then
                    If earliestOverdrawDate = 0 Then
                        earliestOverdrawDate = CDate(dateVal)
                    ElseIf CDate(dateVal) < earliestOverdrawDate Then
                        earliestOverdrawDate = CDate(dateVal)
                    End If
                End If
            End If
        End If
    Next i

    If earliestOverdrawDate > 0 Then
        Dim msg As String, alertID As String
        msg = ChrW(9888) & " The forecast shows " & targetName & _
              " will be overdrawn on " & modFinance.FormatDateShort(earliestOverdrawDate) & "."
        alertID = "CASHFLOW-OVERDRAW-" & targetAccountID & "-" & _
                  Format(earliestOverdrawDate, "yyyymmdd")
        result.Add modAlerts.NewAlertRecord( _
            modAlerts.ALERT_PRIORITY_HIGH, "CashFlow", msg, alertID)
    End If
End Function

'-----------------------------------------------------------------------------
' Public Function: ScheduleRowUnreadable
' Purpose: True when a scheduled transaction holds something the forecast
'          cannot read: a Next Due Date that is not a date, an amount (the
'          EffectiveAmount the Amount works out to) that is not a number,
'          or - while a one-time change waits - a one-time amount that is
'          not a number. A blank cell is not unreadable.
'-----------------------------------------------------------------------------
Public Function ScheduleRowUnreadable(ByVal nextDue As Variant, ByVal effectiveAmt As Variant, _
                                      ByVal onceActive As Variant, ByVal onceAmount As Variant) As Boolean
    ScheduleRowUnreadable = True
    If modFinance.NotADate(nextDue) Then Exit Function
    If modFinance.NotANumber(effectiveAmt) Then Exit Function
    If Not isError(onceActive) Then
        If modFinance.IsYesOrTrue(onceActive) Then
            If modFinance.NotANumber(onceAmount) Then Exit Function
        End If
    End If
    ScheduleRowUnreadable = False
End Function

'-----------------------------------------------------------------------------
' Public Function: CollectUnreadableScheduleAlerts
' Purpose: One Dashboard reminder for each active scheduled transaction the
'          forecast leaves out because a date or an amount in it can't be
'          read (ScheduleRowUnreadable): those paid from the forecast
'          account, paid into it, or whose waiting one-time change pays from
'          it. None while no forecast account is chosen. The schedule table
'          is read in one block.
'-----------------------------------------------------------------------------
Public Function CollectUnreadableScheduleAlerts() As Collection
    Dim result As Collection
    Dim targetAccountID As String
    Dim tbl As ListObject
    Dim body As Variant
    Dim colIndices As Object
    Dim i As Long
    Dim reaches As Boolean
    Dim onceActive As Variant
    Dim payee As String
    Dim schedID As String
    Dim msg As String

    Set result = New Collection
    Set CollectUnreadableScheduleAlerts = result

    targetAccountID = GetTargetAccountID()
    If targetAccountID = "" Then Exit Function
    Set tbl = modFinance.GetTable(modFinance.TBL_SCHEDULED)
    If tbl Is Nothing Then Exit Function
    Set colIndices = GetScheduledTransColumnIndices(tbl)
    If colIndices Is Nothing Then Exit Function
    body = modFinance.ReadTableBody(tbl)
    If Not IsArray(body) Then Exit Function

    For i = 1 To UBound(body, 1)
        schedID = modFinance.CellKey(body(i, colIndices("ScheduleID")))
        If schedID <> "" Then
            If Not isError(body(i, colIndices("IsActive"))) Then
                If modFinance.IsYesOrTrue(body(i, colIndices("IsActive"))) Then
                    reaches = (modFinance.CellKey(body(i, colIndices("AccountID"))) = targetAccountID)
                    If modFinance.CellKey(body(i, colIndices("DestinationAccountID"))) = targetAccountID Then reaches = True
                    onceActive = body(i, colIndices("NextOnceActive"))
                    If Not isError(onceActive) Then
                        If modFinance.IsYesOrTrue(onceActive) Then
                            If modFinance.CellKey(body(i, colIndices("NextOnceAccount"))) = targetAccountID Then reaches = True
                        End If
                    End If
                    If reaches Then
                        If ScheduleRowUnreadable(body(i, colIndices("NextDueDate")), _
                                                 body(i, colIndices("EffectiveAmount")), _
                                                 onceActive, body(i, colIndices("NextOnceAmount"))) Then
                            payee = modFinance.CellKey(body(i, colIndices("PayeeName")))
                            If payee = "" Then payee = schedID
                            msg = payee & ":  this scheduled transaction can't be read, so the forecast " & _
                                  "leaves it out.  Use Check & Repair Data (Help & About, Developer Mode)."
                            result.Add modAlerts.NewAlertRecord( _
                                modAlerts.ALERT_PRIORITY_HIGH, "Sched", msg, "SCHED-UNREADABLE-" & schedID)
                        End If
                    End If
                End If
            End If
        End If
    Next i
End Function

Private Function GetAnchoredForecastDays(ByVal targetAccountID As String, _
                                         ByVal baseDays As Long) As Long
    ' Pay-cycle anchored horizon. The
    ' forecast window always reaches at least ANCHOR_MARGIN_DAYS past the
    ' LATEST upcoming occurrence that CREDITS the target account, so the
    ' affordability curve and the overdraft scan can never certify spending a buffer
    ' that must survive to payday. Money credits the target two ways:
    '   - directly:  SourceType "Income",   AccountID            = target
    '   - by sweep:  SourceType "Transfer", DestinationAccountID = target
    ' The second matters for pass-through architectures where income lands
    ' in one account and reaches the target only as a scheduled transfer -
    ' the transfer IS the receiving account's pay-cycle event.
    ' Extension is capped at ANCHOR_MAX_EXTENSION_DAYS beyond baseDays and
    ' never exceeds MAX_FORECAST_DAYS. With no qualifying occurrence inside
    ' the search window, returns baseDays unchanged.
    ' An active NextOnce override IS that schedule's next occurrence: a
    ' postponed occurrence moves the anchor with it, and an override
    ' postponed beyond the search window removes that schedule's anchor
    ' entirely. A NextOnce destination redirect is not re-evaluated for
    ' qualification (series destination governs; conservative).
    Dim ws As Worksheet
    Dim lo As ListObject
    Dim colIndices As Object
    Dim arrScheduled As Variant
    Dim i As Long
    Dim searchEnd As Date
    Dim latestAnchor As Variant
    Dim schedAnchor As Variant
    Dim occ As Collection
    Dim o As Variant
    Dim nd As Variant
    Dim freq As String
    Dim srcTypeU As String
    Dim qualifies As Boolean
    Dim onceActive As Boolean
    Dim onceDate As Variant
    Dim targetDays As Long
    Dim dueOcc As Collection
    Dim anchorN As Long
    Dim firstD As Date

    GetAnchoredForecastDays = baseDays
    If baseDays < 1 Then Exit Function
    If Len(targetAccountID) = 0 Then Exit Function

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("data_sched")
    If Not ws Is Nothing Then Set lo = ws.ListObjects("tbl_ScheduledTrans")
    On Error GoTo 0
    If lo Is Nothing Then Exit Function
    If lo.ListRows.count = 0 Then Exit Function

    Set colIndices = GetScheduledTransColumnIndices(lo)
    If colIndices Is Nothing Then Exit Function

    searchEnd = Date + baseDays + ANCHOR_MAX_EXTENSION_DAYS - 1
    arrScheduled = lo.DataBodyRange.Value
    latestAnchor = Empty

    For i = 1 To UBound(arrScheduled, 1)

        ' Active rows that CREDIT the target account - nothing else anchors.
        If IsNull(arrScheduled(i, colIndices("IsActive"))) Or _
           IsEmpty(arrScheduled(i, colIndices("IsActive"))) Then GoTo NextRow
        If Not modFinance.IsYesOrTrue(arrScheduled(i, colIndices("IsActive"))) Then GoTo NextRow

        srcTypeU = UCase(CStr(modFinance.Nz(arrScheduled(i, colIndices("SourceType")), "")))
        qualifies = False
        If srcTypeU = "INCOME" Then
            If CStr(modFinance.Nz(arrScheduled(i, colIndices("AccountID")), "")) = targetAccountID Then qualifies = True
        ElseIf srcTypeU = "TRANSFER" Then
            If CStr(modFinance.Nz(arrScheduled(i, colIndices("DestinationAccountID")), "")) = targetAccountID Then qualifies = True
        End If
        If Not qualifies Then GoTo NextRow

        schedAnchor = Empty

        ' A valid, active NextOnce override replaces the next occurrence.
        onceActive = False
        If Not IsNull(arrScheduled(i, colIndices("NextOnceActive"))) And _
           Not IsEmpty(arrScheduled(i, colIndices("NextOnceActive"))) Then
            onceActive = modFinance.IsYesOrTrue(arrScheduled(i, colIndices("NextOnceActive")))
        End If
        If onceActive Then
            onceDate = arrScheduled(i, colIndices("NextOnceDueDate"))
            If IsDate(onceDate) Then
                If CDate(onceDate) >= Date Then
                    If CDate(onceDate) <= searchEnd Then
                        schedAnchor = CDate(onceDate)
                    Else
                        GoTo NextRow   ' postponed beyond the cap: no anchor
                    End If
                End If
            End If
        End If

        ' Otherwise: first series occurrence on/after today in the window.
        ' A missed occurrence is not counted: it posts today and does not
        ' move the next payday. An override dated before today replaces the
        ' series date, and the series continues after it.
        If IsEmpty(schedAnchor) Then
            nd = arrScheduled(i, colIndices("NextDueDate"))
            If IsDate(nd) Then
                freq = CStr(modFinance.Nz(arrScheduled(i, colIndices("Frequency")), ""))
                anchorN = modFinance.AnchorDayFrom(arrScheduled(i, colIndices("AnchorDay")), nd)
                firstD = CDate(nd)
                If onceActive Then
                    If IsDate(onceDate) Then firstD = CDate(onceDate)
                End If
                Set occ = GetScheduledOccurrences(firstD, CDate(nd), freq, anchorN, _
                                                  Date, searchEnd, 0, dueOcc)
                If Not occ Is Nothing Then
                    For Each o In occ
                        If IsDate(o) Then
                            If IsEmpty(schedAnchor) Then
                                schedAnchor = CDate(o)
                            ElseIf CDate(o) < schedAnchor Then
                                schedAnchor = CDate(o)
                            End If
                        End If
                    Next o
                End If
            End If
        End If

        ' Latest across all qualifying schedules wins.
        If Not IsEmpty(schedAnchor) Then
            If IsEmpty(latestAnchor) Then
                latestAnchor = schedAnchor
            ElseIf CDate(schedAnchor) > CDate(latestAnchor) Then
                latestAnchor = schedAnchor
            End If
        End If

NextRow:
    Next i

    If IsEmpty(latestAnchor) Then Exit Function

    targetDays = CLng(CDate(latestAnchor) - Date) + 1 + ANCHOR_MARGIN_DAYS
    If targetDays > baseDays + ANCHOR_MAX_EXTENSION_DAYS Then targetDays = baseDays + ANCHOR_MAX_EXTENSION_DAYS
    If targetDays > MAX_FORECAST_DAYS Then targetDays = MAX_FORECAST_DAYS
    If targetDays < baseDays Then targetDays = baseDays
    GetAnchoredForecastDays = targetDays

End Function
