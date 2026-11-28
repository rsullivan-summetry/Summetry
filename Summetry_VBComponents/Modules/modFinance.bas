Attribute VB_Name = "modFinance"
' ============================================================
' modFinance - Summetry Core Module
' ============================================================
' Consolidated helpers, ID generation, navigation,
' data_sched, data_splits, performance wrappers
' ============================================================

Option Explicit

Private mReportDefaultsDone As Boolean   ' once-per-session report-filter init (EnsureReportDefaultsOnce)
' Message severity vocabulary (settled message design): VBA writes a
' message VALUE plus this number to the paired "<field>Sev" cell;
' native CF keyed on the number owns all message coloring.
Public Const SEV_INFO    As Long = 0   ' informational / neutral (also blank)
Public Const SEV_ERROR   As Long = 1   ' error or blocking warning
Public Const SEV_SUCCESS As Long = 2   ' action completed

' ============================================================
' SECTION 1: CONSTANTS
' ============================================================

' Sheet Names (ALL sheets - use these everywhere, never hardcode)
Public Const SH_DASHBOARD As String = "Dashboard"
Public Const SH_SETTINGS As String = "Settings"
Public Const SH_ACCOUNT_REGISTER As String = "Account Register"
Public Const SH_BANK_RECONCILIATION As String = "Bank Reconciliation"
Public Const SH_IMPORT_BANK_TRANS As String = "Import Bank Records"
Public Const SH_DEBT_REDUCTION As String = "Debt Reduction"
Public Const SH_BUDGET_MANAGER As String = "Budgeting"
Public Const SH_CATEGORY_MANAGER As String = "Categories"
Public Const SH_ACCOUNTS As String = "data_accts"
Public Const SH_TRANSACTIONS As String = "data_trans"
Public Const SH_SCHEDULED As String = "data_sched"
Public Const SH_CATEGORIES As String = "data_cats"
Public Const SH_SPLIT_TEMPLATES As String = "data_splits"
Public Const SH_AMORTIZATION As String = "data_amort"
Public Const SH_ESCROW As String = "data_escrow"
Public Const SH_DEBT_PLAN_DATA As String = "data_debt"
Public Const SH_ACCT_LOANS As String = "data_accts_loan"
Public Const SH_ACCT_CC As String = "data_accts_cc"
Public Const SH_ACCT_ASSETS As String = "data_accts_asset"
Public Const SH_BANK_RECONCILIATIONS As String = "data_bankrecs"
Public Const SH_BUDGET As String = "data_budget"
Public Const SH_CF_DATA As String = "data_cashflow"
Public Const SH_LISTS As String = "data_lists"
Public Const SH_PAYEE_ARCHIVE As String = "data_arch_payee"
Public Const SH_BUDGET_ARCHIVE As String = "data_arch_budget"
Public Const SH_ACCT_MGMT As String = "Account Manager"
Public Const SH_TRANSACTION_SCHEDULER As String = "Schedule & Pay Bills"
Public Const SH_LOAN_WIZARD As String = "Loan Wizard"
Public Const SH_REPORTS As String = "Reports"
Public Const SH_REPORT_NET_WORTH As String = "rpt_NetW"
Public Const SH_REPORT_ACCTS As String = "rpt_Accts"
Public Const SH_REPORT_TRANS As String = "rpt_Trans"
Public Const SH_REPORT_TAX_TRANS As String = "rpt_TaxTrans"
Public Const SH_REPORT_SPEND_BUDGET As String = "rpt_SpendBudget"
Public Const SH_REPORT_INC_SPEND As String = "rpt_IncSpend"
Public Const SH_REPORT_DEBT As String = "rpt_Debt"
Public Const SH_REPORT_AMORT As String = "rpt_Amort"
Public Const SH_ACCT_CLOSE As String = "data_acct_close"
Public Const SH_HELP As String = "Help & About"

' Table Names
Public Const TBL_ACCOUNTS As String = "tbl_Accounts"
Public Const TBL_TRANSACTIONS As String = "tbl_Transactions"
Public Const TBL_SCHEDULED As String = "tbl_ScheduledTrans"
Public Const TBL_CATEGORIES As String = "tbl_Categories"
Public Const TBL_SPLIT_TEMPLATES As String = "tbl_SplitTemplates"
Public Const TBL_AMORTIZATION As String = "tbl_Amortization"
Public Const TBL_ESCROW As String = "tbl_EscrowItems"
Public Const TBL_BUDGET As String = "tbl_Budget"
Public Const TBL_BANK_RECONCIL As String = "tbl_BankReconcil"
Public Const TBL_CC As String = "tbl_AcctCreditCard"
Public Const TBL_LOAN As String = "tbl_AcctLoan"
Public Const TBL_ASSET As String = "tbl_AcctAsset"
Public Const TBL_CF_FORECAST As String = "tbl_CashFlowForecast"
Public Const TBL_DEBT_PROJECTIONS As String = "tbl_DebtPlanProjections"
Public Const TBL_PAYEE_ARCHIVE As String = "tbl_PayeeArchive"
Public Const TBL_BUDGET_ARCHIVE As String = "tbl_BudgetArchive"
Public Const TBL_ACCT_CLOSE As String = "tbl_AccountMonthClose"
' Loan-payment split CategoryIDs
Public Const CAT_LOAN_PRINCIPAL As String = "CAT-000002"
Public Const CAT_INTEREST_AUTO As String = "CAT-000064"
Public Const CAT_INTEREST_BUSINESS As String = "CAT-000065"
Public Const CAT_INTEREST_BANK As String = "CAT-000066"
Public Const CAT_INTEREST_HELOC As String = "CAT-000067"
Public Const CAT_INTEREST_MORTGAGE As String = "CAT-000069"
Public Const CAT_INTEREST_STUDENT As String = "CAT-000070"
' ------------------------------------------------------------
' Application version
' Must match the value stored in the Config_AppVersion named
' cell on Help & About (BuildDistributionCopy rewrites that
' cell from this constant at release-build time; the migration
' importer reads it from older copies).
' ------------------------------------------------------------
Public Const APP_VERSION As String = "2026.001"

' ============================================================
' SECTION 2: PERFORMANCE WRAPPERS
' Reentry-counted: only the outermost BeginBatch / EndBatch pair
' actually changes Application state.  Nested calls just track depth.
' This prevents inner EndBatch from flipping Calculation to Automatic
' mid-flight when nested inside Workbook_Open or similar.
' The outermost BeginBatch also turns off interruption by Esc and
' Ctrl+Break for the rest of the action (see BeginBatch).
' ============================================================

Private mBatchDepth As Long

' Navigation hold: while a navigation button shows a sheet, the screen
' stays as it is until the sheet has refreshed itself, so the sheet is
' drawn once. A scroll asked for meanwhile is made once the sheet shows.
Private mNavHold As Boolean
Private mHeldScrollTarget As Range
Private mHeldScrollRow As Long
Private mHeldScrollColumn As Long
Private mHeldScrollSheet As Object

' The worksheet that holds each table, remembered for the session
' (table name in lower case -> worksheet).
Private mTableSheets As Object

Public Sub BeginBatch(Optional ByVal notFromMacroList As Boolean = False)
    ' The optional argument is never used: a routine that takes one is not
    ' offered in Alt+F8's list of macros, and this one is never run by hand
    ' (it would leave calculation on hold and the sheets' events off).
    ' The outermost batch also turns off interruption by Esc and
    ' Ctrl+Break, so an action is never stopped partway through its
    ' writes. Excel turns interruption back on by itself as soon as no
    ' macro is running; EndBatch leaves it alone, because an action's
    ' work often goes on after its batch closes.
    If mBatchDepth = 0 Then
        Application.EnableCancelKey = xlDisabled
        Application.ScreenUpdating = False
        Application.Calculation = xlCalculationManual
        Application.EnableEvents = False
    End If
    mBatchDepth = mBatchDepth + 1
End Sub

Public Sub EndBatch(Optional CalcNow As Boolean = True)
    ' The outermost EndBatch turns events and calculation back on and
    ' shows the screen - unless a navigation button is holding the screen
    ' until the sheet it is showing has refreshed (ShowSheet shows it).
    If mBatchDepth > 0 Then mBatchDepth = mBatchDepth - 1
    If mBatchDepth = 0 Then
        Application.EnableEvents = True
        If CalcNow Then Application.Calculation = xlCalculationAutomatic
        If Not mNavHold Then Application.ScreenUpdating = True
    End If
End Sub

' Forces a state reset -- use ONLY in error handlers when the
' counter may have desynced due to an unhandled exception.
Public Sub ResetBatchState()
    mBatchDepth = 0
    mNavHold = False
    Application.EnableEvents = True
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Application.EnableCancelKey = xlInterrupt
End Sub

' The number of batches open now. An action's error handler compares it
' with the number open when the action started (RecoverFromError).
Public Function BatchDepth() As Long
    BatchDepth = mBatchDepth
End Function

' The shared recovery of an action's error handler, called after the
' handler has read Err into errNum and errDesc: prints one Immediate-window
' line, closes every batch the action opened (the outermost EndBatch turns
' events and calculation back on), puts events back as the action found
' them and protects the given sheet again. An action that started outside
' any batch also gets automatic calculation and the screen back, in case it
' switched them itself. entryDepth and eventsWereOn are BatchDepth() and
' Application.EnableEvents as they were when the action started.
Public Sub RecoverFromError(ByVal procName As String, ByVal errNum As Long, _
                            ByVal errDesc As String, ByVal entryDepth As Long, _
                            ByVal eventsWereOn As Boolean, Optional ws As Worksheet = Nothing)
    On Error Resume Next
    Debug.Print procName & " error: " & errNum & " - " & errDesc
    Do While mBatchDepth > entryDepth
        EndBatch
    Loop
    If entryDepth = 0 Then
        Application.Calculation = xlCalculationAutomatic
        ShowScreen
    End If
    Application.EnableEvents = eventsWereOn
    If Not ws Is Nothing Then ReprotectSheet ws
    On Error GoTo 0
End Sub

' The error number and Excel's own wording, for a message that reports an
' unexpected error: "error 1004:  Method 'Range' of object '_Worksheet'
' failed". A line break in the wording becomes a space, and a closing
' period is dropped so the text can sit inside a sentence. An error the
' workbook raises itself (vbObjectError + 513 and up) gives its own words
' alone: VBA's number for it tells a reader nothing.
Public Function ErrorDetail(ByVal errNum As Long, ByVal errDesc As String) As String
    Dim wording As String
    wording = Trim(Replace(Replace(Replace(errDesc, vbCrLf, " "), vbCr, " "), vbLf, " "))
    If Right$(wording, 1) = "." Then wording = Left$(wording, Len(wording) - 1)
    If wording = "" Then
        ErrorDetail = "error " & errNum
    ElseIf errNum >= vbObjectError + 513 And errNum <= vbObjectError + 65535 Then
        ErrorDetail = wording
    Else
        ErrorDetail = "error " & errNum & ":  " & wording
    End If
End Function

' ------------------------------------------------------------
' CheckEnvironment - runtime platform/feature gate.
'
' Returns: 0 = supported (Microsoft 365, Windows desktop)
'          1 = soft warning (Windows Excel with dynamic arrays
'              but WITHOUT the in-cell checkbox object model -
'              almost certainly perpetual Excel 2024 / LTSC, or
'              a lagging Microsoft 365 servicing channel)
'          2 = hard fail (Mac, or Excel without VSTACK/dynamic
'              arrays: 2021, 2019, 2016 and older)
' reasonOut receives a user-ready explanation.
'
' Probes:
'   1) Application.OperatingSystem for Mac.
'   2) Evaluate("=ROWS(VSTACK(1,2))") - VSTACK exists in
'      Microsoft 365 and perpetual 2024, but NOT in 2021/2019/
'      2016, so an error value here means the formula layer of
'      this workbook cannot work at all.
'   3) CallByName(Range,"CellControl",VbGet) - the in-cell
'      checkbox object model. Err 438 (member not found) means
'      the build has no native checkbox support, so the
'      workbook's checkbox inputs render as TRUE/FALSE text and
'      never fire Worksheet_Change. Any other outcome
'      (including "no control in that cell" errors) proves the
'      member exists and the build is checkbox-capable.
' ------------------------------------------------------------
Public Function CheckEnvironment(ByRef reasonOut As String) As Long

    reasonOut = ""
    CheckEnvironment = 0

    ' ---- Probe 1: Mac ----
    If InStr(1, Application.OperatingSystem, "Mac", vbTextCompare) > 0 Then
        reasonOut = "Summetry currently supports Microsoft 365 on Windows desktop only." & vbCrLf & vbCrLf & _
                    "macOS is not supported (the VBA layer uses Windows-only components). " & _
                    "You can still view your data, but buttons and automation will not run."
        CheckEnvironment = 2
        Exit Function
    End If

    ' ---- Probe 2: dynamic arrays / VSTACK ----
    Dim probeVal As Variant
    On Error Resume Next
    probeVal = Application.Evaluate("=ROWS(VSTACK(1,2))")
    On Error GoTo 0

    Dim vstackOK As Boolean
    vstackOK = False
    If Not isError(probeVal) Then
        If IsNumeric(probeVal) Then vstackOK = (CDbl(probeVal) = 2)
    End If

    If Not vstackOK Then
        reasonOut = "This workbook requires Microsoft 365 (Windows desktop)." & vbCrLf & vbCrLf & _
                    "Your Excel version is missing required functions (VSTACK / dynamic arrays), " & _
                    "so formulas throughout the workbook cannot calculate. Excel 2021, 2019, 2016, " & _
                    "and older are not supported." & vbCrLf & vbCrLf & _
                    "Automation will not start. See the System Requirements section on the " & _
                    "Help & About sheet."
        CheckEnvironment = 2
        Exit Function
    End If

    ' ---- Probe 3: in-cell checkbox object model ----
    Dim probeObj As Object
    Dim memberMissing As Boolean
    On Error Resume Next
    Err.Clear
    Set probeObj = CallByName(ThisWorkbook.Worksheets(SH_HELP).Range("A1"), "CellControl", VbGet)
    memberMissing = (Err.Number = 438)
    Err.Clear
    On Error GoTo 0
    Set probeObj = Nothing

    If memberMissing Then
        reasonOut = "This Excel build does not appear to support in-cell checkboxes " & _
                    "(a Microsoft 365 feature). This usually means perpetual Excel 2024 " & _
                    "or Excel LTSC, where the workbook's checkbox settings show as " & _
                    "TRUE/FALSE text and cannot be clicked." & vbCrLf & vbCrLf & _
                    "(If you ARE on Microsoft 365, a slow servicing channel can also " & _
                    "trip this check.)"
        CheckEnvironment = 1
        Exit Function
    End If

End Function

' ============================================================
' SECTION 3: UNIVERSAL HELPERS (authoritative copies)
' ============================================================

Public Function Nz(v As Variant, Optional defaultValue As Variant = "") As Variant
    If IsNull(v) Or IsEmpty(v) Then
        Nz = defaultValue
    ElseIf VarType(v) = vbString And Len(v) = 0 Then
        Nz = defaultValue
    Else
        Nz = v
    End If
End Function

' ------------------------------------------------------------
' NotANumber - True when a value read from a box the user types a number
' into holds anything but a number (e.g. letters typed in it), so the
' action can refuse it before it saves anything. A blank box is not
' refused here: each action says what a blank means for it.
' ------------------------------------------------------------
Public Function NotANumber(ByVal v As Variant) As Boolean
    NotANumber = False
    If IsEmpty(v) Then Exit Function
    If VarType(v) = vbString Then
        If Len(v) = 0 Then Exit Function
    End If
    NotANumber = Not IsNumeric(v)
End Function

' ------------------------------------------------------------
' NotADate - True when a value read from a cell that holds a date holds
' anything else (e.g. text that is no date, or an error value). A blank
' cell is not refused, and a date's serial number (a plain number) is a
' date.
' ------------------------------------------------------------
Public Function NotADate(ByVal v As Variant) As Boolean
    NotADate = False
    If IsEmpty(v) Then Exit Function
    If IsNull(v) Then Exit Function
    If isError(v) Then
        NotADate = True
        Exit Function
    End If
    If VarType(v) = vbString Then
        If Len(v) = 0 Then Exit Function
        NotADate = Not IsDate(v)
        Exit Function
    End If
    If VarType(v) = vbBoolean Then
        NotADate = True
        Exit Function
    End If
    If IsDate(v) Then Exit Function
    NotADate = Not IsNumeric(v)
End Function

Public Function AsMoney(ByVal v As Variant) As Double
    ' The one canonical money boundary. Every computed
    ' currency write routes through this helper; inline Round is
    ' retired from money code. A half-cent rounds away from zero, as
    ' ROUND does in a sheet formula (VBA's own Round sends it to the
    ' even cent). The figure is read at 15 digits, as a cell shows it,
    ' and the arithmetic is decimal, so 2.675 gives 2.68 and 2.505 gives
    ' 2.51 on every computer.
    Dim figure As Variant
    figure = CDec(CDbl(v))
    AsMoney = CDbl(Fix(figure * 100 + Sgn(figure) * CDec(0.5)) / 100)
End Function

Public Function GetTable(tableName As String) As ListObject
    ' Finds a table by name across all worksheets. The sheet that holds
    ' each table is remembered for the session, so a later call asks that
    ' one sheet; a table no longer on it is looked for on every sheet
    ' again. Each sheet is asked for its own list of tables, so a sheet
    ' without the table costs no error.
    Dim ws As Worksheet
    Dim remembered As Worksheet
    Dim lo As ListObject
    Dim key As String

    Set GetTable = Nothing
    key = LCase$(tableName)
    If mTableSheets Is Nothing Then Set mTableSheets = CreateObject("Scripting.Dictionary")

    If mTableSheets.Exists(key) Then
        On Error Resume Next
        Set remembered = mTableSheets(key)
        On Error GoTo 0
        Set lo = FindTableOnSheet(remembered, tableName)
        If Not lo Is Nothing Then
            Set GetTable = lo
            Exit Function
        End If
        mTableSheets.Remove key
        Debug.Print "GetTable: " & tableName & " was not on its remembered sheet; looking on every sheet."
    End If

    For Each ws In ThisWorkbook.Worksheets
        Set lo = FindTableOnSheet(ws, tableName)
        If Not lo Is Nothing Then
            Set mTableSheets(key) = ws
            Set GetTable = lo
            Exit Function
        End If
    Next ws
End Function

' The named table when this sheet holds it, else Nothing. A remembered
' sheet that no longer exists answers Nothing.
Private Function FindTableOnSheet(ws As Worksheet, ByVal tableName As String) As ListObject
    Dim lo As ListObject
    Set FindTableOnSheet = Nothing
    If ws Is Nothing Then Exit Function
    On Error GoTo SheetGone
    For Each lo In ws.ListObjects
        If StrComp(lo.Name, tableName, vbTextCompare) = 0 Then
            Set FindTableOnSheet = lo
            Exit Function
        End If
    Next lo
    Exit Function
SheetGone:
    Debug.Print "FindTableOnSheet: the sheet could not be read (" & Err.Number & " - " & _
                Err.description & "); " & tableName & " not found on it."
    Set FindTableOnSheet = Nothing
End Function

Public Function TableHasColumn(tbl As ListObject, ByVal columnName As String) As Boolean
    ' True when the table carries the named column.
    '
    ' Asking the table IS the check. Trapping an error around the read is
    ' not: Err is not reliably cleared when execution passes into and back
    ' out of a helper that has no handler of its own, so a number left over
    ' from something earlier turns a read that worked into "column not
    ' found" and the value is thrown away. Where an error trap genuinely is
    ' the right tool - a function that raises on failure, such as the
    ' worksheet RATE function - Err.Clear goes immediately before the
    ' statement being tested.
    Dim col As ListColumn
    TableHasColumn = False
    If tbl Is Nothing Then Exit Function
    For Each col In tbl.ListColumns
        If StrComp(col.Name, columnName, vbTextCompare) = 0 Then
            TableHasColumn = True
            Exit Function
        End If
    Next col
End Function

' ============================================================
' TABLE READS IN ONE BLOCK
' A table is read with one request to Excel - the whole body, or one
' column - and searched in memory. Asking for each cell in turn costs a
' request per cell, and the entries table grows by a row for every
' entry, so every routine that looks through a table that grows with the
' years reads it this way.
' ============================================================

' The text of a cell's value for comparing keys: an empty cell or an
' error value is "".
Public Function CellKey(ByVal v As Variant) As String
    If isError(v) Then
        CellKey = ""
    ElseIf IsNull(v) Or IsEmpty(v) Then
        CellKey = ""
    Else
        CellKey = CStr(v)
    End If
End Function

' The column's position in the table (from 1), or 0 when the table has
' no such column. The header row is read in one block; the match ignores
' case, as the table's own column lookup does.
Public Function TableColumnNumber(tbl As ListObject, ByVal columnName As String) As Long
    Dim hdr As Variant
    Dim c As Long
    TableColumnNumber = 0
    If tbl Is Nothing Then Exit Function
    hdr = tbl.HeaderRowRange.Value
    If Not IsArray(hdr) Then
        If StrComp(CellKey(hdr), columnName, vbTextCompare) = 0 Then TableColumnNumber = 1
        Exit Function
    End If
    For c = LBound(hdr, 2) To UBound(hdr, 2)
        If StrComp(CellKey(hdr(1, c)), columnName, vbTextCompare) = 0 Then
            TableColumnNumber = c
            Exit Function
        End If
    Next c
End Function

' The table's body as a two-dimensional array (row, column; both from
' 1), or Empty when the table has no rows.
Public Function ReadTableBody(tbl As ListObject) As Variant
    Dim v As Variant
    ReadTableBody = Empty
    If tbl Is Nothing Then Exit Function
    If tbl.DataBodyRange Is Nothing Then Exit Function
    v = tbl.DataBodyRange.Value
    MakeTwoDimensional v
    ReadTableBody = v
End Function

' One column of the table as a two-dimensional array (row, 1), or Empty
' when the table has no rows or no such column.
Public Function ReadTableColumn(tbl As ListObject, ByVal columnName As String) As Variant
    Dim v As Variant
    Dim c As Long
    ReadTableColumn = Empty
    If tbl Is Nothing Then Exit Function
    If tbl.DataBodyRange Is Nothing Then Exit Function
    c = TableColumnNumber(tbl, columnName)
    If c = 0 Then
        Debug.Print "ReadTableColumn: " & tbl.Name & " has no column " & columnName & "; nothing read."
        Exit Function
    End If
    v = tbl.DataBodyRange.Columns(c).Value
    MakeTwoDimensional v
    ReadTableColumn = v
End Function

' A one-cell range reads back as a single value, not an array; this puts
' it in a one-by-one array so every reader indexes the same way.
Private Sub MakeTwoDimensional(ByRef v As Variant)
    Dim one() As Variant
    If IsArray(v) Then Exit Sub
    ReDim one(1 To 1, 1 To 1)
    one(1, 1) = v
    v = one
End Sub

' The number (from 1) of the first body row whose column holds keyValue,
' compared as text; 0 when no row does.
Public Function FindTableRow(tbl As ListObject, ByVal columnName As String, _
                             ByVal keyValue As String) As Long
    Dim rowsFound As Collection
    Set rowsFound = MatchingTableRows(tbl, Array(columnName, keyValue), True)
    If rowsFound.count > 0 Then
        FindTableRow = rowsFound(1)
    Else
        FindTableRow = 0
    End If
End Function

' The number of the first body row whose columns hold every given value,
' given as pairs of column name and value - ("LinkedTransID", id,
' "TransType", "TransferIn"); 0 when no row does.
Public Function FindTableRowWhere(tbl As ListObject, ParamArray pairs() As Variant) As Long
    Dim args As Variant
    Dim rowsFound As Collection
    args = pairs
    Set rowsFound = MatchingTableRows(tbl, args, True)
    If rowsFound.count > 0 Then
        FindTableRowWhere = rowsFound(1)
    Else
        FindTableRowWhere = 0
    End If
End Function

' Every body row number, in table order, whose columns hold every given
' value (pairs as for FindTableRowWhere). An empty collection when none.
Public Function FindTableRowsWhere(tbl As ListObject, ParamArray pairs() As Variant) As Collection
    Dim args As Variant
    args = pairs
    Set FindTableRowsWhere = MatchingTableRows(tbl, args, False)
End Function

' The worker for the three finders: each named column is read in one
' block and the rows are compared in memory.
Private Function MatchingTableRows(tbl As ListObject, ByVal pairs As Variant, _
                                   ByVal firstOnly As Boolean) As Collection
    Dim result As Collection
    Dim cols() As Variant, wanted() As String
    Dim nPairs As Long, p As Long, i As Long, base As Long
    Dim allMatch As Boolean

    Set result = New Collection
    Set MatchingTableRows = result
    If tbl Is Nothing Then Exit Function
    If tbl.DataBodyRange Is Nothing Then Exit Function

    base = LBound(pairs)
    nPairs = (UBound(pairs) - base + 1) \ 2
    If nPairs < 1 Then Exit Function
    ReDim cols(1 To nPairs)
    ReDim wanted(1 To nPairs)
    For p = 1 To nPairs
        cols(p) = ReadTableColumn(tbl, CStr(pairs(base + 2 * (p - 1))))
        If Not IsArray(cols(p)) Then Exit Function
        wanted(p) = CStr(pairs(base + 2 * (p - 1) + 1))
    Next p

    For i = 1 To UBound(cols(1), 1)
        allMatch = True
        For p = 1 To nPairs
            If CellKey(cols(p)(i, 1)) <> wanted(p) Then
                allMatch = False
                Exit For
            End If
        Next p
        If allMatch Then
            result.Add i
            If firstOnly Then Exit For
        End If
    Next i
End Function

' Every key in one column with the value beside it in another, read in
' one block each, for a routine that names many rows in one pass (the
' first row wins when a key repeats; blank keys are left out).
Public Function TableValueMap(ByVal tableName As String, ByVal keyColumn As String, _
                              ByVal valueColumn As String) As Object
    Dim d As Object
    Dim tbl As ListObject
    Dim keys As Variant, vals As Variant
    Dim i As Long
    Dim k As String

    Set d = CreateObject("Scripting.Dictionary")
    Set TableValueMap = d
    Set tbl = GetTable(tableName)
    If tbl Is Nothing Then
        Debug.Print "TableValueMap: " & tableName & " not found; the map is empty."
        Exit Function
    End If
    keys = ReadTableColumn(tbl, keyColumn)
    If Not IsArray(keys) Then Exit Function
    vals = ReadTableColumn(tbl, valueColumn)
    If Not IsArray(vals) Then Exit Function
    For i = 1 To UBound(keys, 1)
        k = CellKey(keys(i, 1))
        If Len(k) > 0 Then
            If Not d.Exists(k) Then d.Add k, vals(i, 1)
        End If
    Next i
End Function

' The value in resultColumn of the first row whose keyColumn holds
' keyValue; found says whether a row matched. The key column is read in
' one block and only the matching cell of the result column is read.
Private Function TableLookup(ByVal tableName As String, ByVal keyColumn As String, _
                             ByVal keyValue As String, ByVal resultColumn As String, _
                             ByRef found As Boolean) As Variant
    Dim tbl As ListObject
    Dim r As Long, c As Long

    found = False
    TableLookup = Empty
    Set tbl = GetTable(tableName)
    If tbl Is Nothing Then Exit Function
    r = FindTableRow(tbl, keyColumn, keyValue)
    If r = 0 Then Exit Function
    c = TableColumnNumber(tbl, resultColumn)
    If c = 0 Then
        Debug.Print "TableLookup: " & tableName & " has no column " & resultColumn & "; no value."
        Exit Function
    End If
    TableLookup = tbl.DataBodyRange.Cells(r, c).Value
    found = True
End Function

' ------------------------------------------------------------
' ClearTableKeepTemplate - deletes ALL data rows; if the table
' had CALCULATED columns, re-adds ONE blank-key template row and
' restores those formulas. Returns True when a template row was
' kept/created.
' A column counts as calculated ONLY when EVERY data cell holds
' a formula: multi-cell Range.HasFormula returns True (all),
' False (none), or Null (mixed). Mixed columns - e.g. a hand-
' entered formula in one row of a value column - are treated as
' VALUE columns, so no stray formula gets carried into the
' template.
' ------------------------------------------------------------
Public Function ClearTableKeepTemplate(tbl As ListObject) As Boolean
    Dim c As Long
    Dim colFormula() As String
    Dim hasAnyFormula As Boolean

    ClearTableKeepTemplate = False
    ReDim colFormula(1 To tbl.ListColumns.count)
    hasAnyFormula = False

    If tbl.ListRows.count > 0 Then
        For c = 1 To tbl.ListColumns.count
            Dim allFormula As Variant
            allFormula = tbl.ListColumns(c).DataBodyRange.HasFormula
            If Not IsNull(allFormula) Then
                If allFormula = True Then
                    On Error Resume Next
                    colFormula(c) = tbl.ListRows(1).Range.Cells(1, c).Formula2R1C1
                    If Len(colFormula(c)) = 0 Then colFormula(c) = tbl.ListRows(1).Range.Cells(1, c).FormulaR1C1
                    On Error GoTo 0
                    If Len(colFormula(c)) > 0 Then
                        hasAnyFormula = True
                    End If
                End If
            Else
                Debug.Print "ClearTableKeepTemplate: " & tbl.Name & "." & _
                            tbl.ListColumns(c).Name & _
                            " is MIXED formula/value - treated as a value column"
            End If
        Next c

        tbl.DataBodyRange.Delete
    End If

    If hasAnyFormula Then
        Dim tRow As ListRow
        Set tRow = tbl.ListRows.Add
        For c = 1 To tbl.ListColumns.count
            If Len(colFormula(c)) > 0 Then
                On Error Resume Next
                tRow.Range.Cells(1, c).Formula2R1C1 = colFormula(c)
                On Error GoTo 0
            End If
        Next c
        ClearTableKeepTemplate = True
    End If
End Function

' ------------------------------------------------------------
' WriteStatusLine - the one writer of a sheet's status line: the
' message VALUE into the named message cell and its numeric
' severity into the paired cell (the message cell's name + "Sev").
' Native conditional formatting keyed on both owns every color.
' Severity: SEV_INFO (0, also for a blank message - each sheet's
' routine decides), SEV_ERROR (1), SEV_SUCCESS (2). A cell that
' cannot be written is reported in the Immediate window.
' ------------------------------------------------------------
Public Sub WriteStatusLine(ws As Worksheet, ByVal cellName As String, _
                           ByVal msg As String, ByVal sev As Long)
    If ws Is Nothing Then
        Debug.Print "WriteStatusLine: no sheet for " & cellName & "; message not shown: " & msg
        Exit Sub
    End If
    On Error Resume Next
    Err.Clear
    ws.Range(cellName).Value = msg
    If Err.Number <> 0 Then
        Debug.Print "WriteStatusLine: " & ws.Name & " " & cellName & " was not written - " & _
                    Err.Number & " - " & Err.description & "; message: " & msg
    End If
    Err.Clear
    ws.Range(cellName & "Sev").Value = sev
    If Err.Number <> 0 Then
        Debug.Print "WriteStatusLine: severity cell '" & cellName & "Sev' on " & ws.Name & _
                    " not defined; severity not recorded."
        Err.Clear
    End If
    On Error GoTo 0
End Sub

Public Function GetAccountName(ByVal accountID As String) As String
    Dim v As Variant, found As Boolean
    If Len(Trim(accountID)) = 0 Then GetAccountName = "": Exit Function
    v = TableLookup(TBL_ACCOUNTS, "AccountID", accountID, "AccountName", found)
    If found Then
        GetAccountName = CStr(Nz(v, ""))
    Else
        GetAccountName = accountID
    End If
End Function

Public Function GetAccountIDByName(ByVal accountName As String) As String
    Dim v As Variant, found As Boolean
    GetAccountIDByName = ""
    If Len(Trim(accountName)) = 0 Then Exit Function
    v = TableLookup(TBL_ACCOUNTS, "AccountName", accountName, "AccountID", found)
    If found Then GetAccountIDByName = CStr(Nz(v, ""))
End Function

Public Function GetAccountClass(ByVal accountID As String) As String
    Dim v As Variant, found As Boolean
    GetAccountClass = "Asset"
    If Len(Trim(accountID)) = 0 Then Exit Function
    v = TableLookup(TBL_ACCOUNTS, "AccountID", accountID, "AccountClass", found)
    If found Then GetAccountClass = CStr(Nz(v, "Asset"))
End Function

Public Function GetAccountType(ByVal accountID As String) As String
    Dim v As Variant, found As Boolean
    GetAccountType = ""
    If Len(Trim(accountID)) = 0 Then Exit Function
    v = TableLookup(TBL_ACCOUNTS, "AccountID", accountID, "AccountType", found)
    If found Then GetAccountType = CStr(Nz(v, ""))
End Function

' ------------------------------------------------------------
' AccountOpenState - "OPEN" for an account that exists and is not closed,
' "CLOSED" for a closed one, "MISSING" when no account has this ID.
' ------------------------------------------------------------
Public Function AccountOpenState(ByVal accountID As String) As String
    Dim v As Variant, found As Boolean
    AccountOpenState = "MISSING"
    If Len(Trim(accountID)) = 0 Then Exit Function
    v = TableLookup(TBL_ACCOUNTS, "AccountID", accountID, "IsClosed", found)
    If Not found Then Exit Function
    If IsYesOrTrue(v) Then
        AccountOpenState = "CLOSED"
    Else
        AccountOpenState = "OPEN"
    End If
End Function

Public Function GetAccountBalance(ByVal accountID As String, _
                                  Optional ByRef found As Boolean) As Double
    ' The account's CurrentBalance (signed; a liability's debt is
    ' positive), 0 when the account is not found. found says whether it
    ' was.
    Dim v As Variant
    GetAccountBalance = 0
    found = False
    If Len(Trim(accountID)) = 0 Then Exit Function
    v = TableLookup(TBL_ACCOUNTS, "AccountID", accountID, "CurrentBalance", found)
    If found Then GetAccountBalance = CDbl(Nz(v, 0))
End Function

Public Function GetAccountOpeningBalance(ByVal accountID As String) As Double
    ' The account's OpeningBalance as stored (not the calculated
    ' CurrentBalance), 0 when the account is not found.
    Dim v As Variant, found As Boolean
    GetAccountOpeningBalance = 0
    If Len(Trim(accountID)) = 0 Then Exit Function
    v = TableLookup(TBL_ACCOUNTS, "AccountID", accountID, "OpeningBalance", found)
    If found Then
        GetAccountOpeningBalance = CDbl(Nz(v, 0))
    Else
        Debug.Print "GetAccountOpeningBalance: account " & accountID & " not found; 0 used."
    End If
End Function

Public Function GetCategoryName(ByVal categoryID As String) As String
    Dim v As Variant, found As Boolean
    If Len(Trim(categoryID)) = 0 Then GetCategoryName = "": Exit Function
    v = TableLookup(TBL_CATEGORIES, "CategoryID", categoryID, "Category", found)
    If found Then
        GetCategoryName = CStr(Nz(v, ""))
    Else
        GetCategoryName = categoryID
    End If
End Function

Public Function GetCategoryIDByName(ByVal categoryName As String) As String
    Dim v As Variant, found As Boolean
    GetCategoryIDByName = ""
    If Len(Trim(categoryName)) = 0 Then Exit Function
    v = TableLookup(TBL_CATEGORIES, "Category", categoryName, "CategoryID", found)
    If found Then GetCategoryIDByName = CStr(Nz(v, ""))
End Function

Public Function GetConfigValueWithDefault(configName As String, defaultValue As Variant) As Variant
    Dim rng As Range
    GetConfigValueWithDefault = defaultValue
    On Error Resume Next
    Set rng = ThisWorkbook.names(configName).RefersToRange
    If Not rng Is Nothing Then
        If Not IsEmpty(rng.Value) And Not IsNull(rng.Value) Then
            GetConfigValueWithDefault = rng.Value
        End If
    End If
    On Error GoTo 0
End Function

' ============================================================
' SECTION 4: ID GENERATION
' ============================================================

Public Function GetNextID(tableName As String, idColumnName As String, prefix As String) As String
    ' The next number for an ID of this kind: one above the highest number
    ' in the table or the highest ever issued (Config_LastIDs), whichever
    ' is larger, so a number freed by a delete is never issued again. The
    ' number given out is recorded as issued.
    Dim tbl As ListObject
    Dim maxID As Long, currentID As Long
    Dim cellValue As String
    Dim i As Long

    maxID = 0
    Set tbl = GetTable(tableName)

    If tbl Is Nothing Then
        Debug.Print "GetNextID: table " & tableName & " not found; numbering from the record of issued IDs."
    ElseIf tbl.ListRows.count > 0 Then
        ' Resolve the ID column once
        Dim idCol As ListColumn
        On Error Resume Next
        Set idCol = tbl.ListColumns(idColumnName)
        On Error GoTo 0
        If idCol Is Nothing Then
            Debug.Print "GetNextID: column '" & idColumnName & "' not found in " & tableName
        Else
            ' Single range read, then scan in memory
            Dim idArr As Variant
            idArr = idCol.DataBodyRange.Value

            If Not IsArray(idArr) Then
                ' One-row table returns a scalar; normalize to a 1x1 array
                Dim scalarVal As Variant
                scalarVal = idArr
                ReDim idArr(1 To 1, 1 To 1)
                idArr(1, 1) = scalarVal
            End If

            Dim suffix As String
            For i = 1 To UBound(idArr, 1)
                cellValue = CStr(Nz(idArr(i, 1), ""))
                If Left$(cellValue, Len(prefix)) = prefix Then
                    suffix = Mid$(cellValue, Len(prefix) + 1)
                    If IsNumeric(suffix) Then
                        currentID = CLng(suffix)
                        If currentID > maxID Then maxID = currentID
                    End If
                End If
            Next i
        End If
    End If

    Dim issued As Long
    issued = LastIDIssued(prefix)
    If issued > maxID Then maxID = issued

    NoteIDIssued prefix, maxID + 1
    GetNextID = prefix & Format(maxID + 1, "000000")
End Function

' ------------------------------------------------------------
' LastIDIssued - the highest number ever issued for IDs with this prefix,
' as recorded in the hidden cell Config_LastIDs ("TXN-:1520;ACCT-:14;..."),
' or 0 when none is recorded (or the cell does not exist).
' ------------------------------------------------------------
Public Function LastIDIssued(ByVal prefix As String) As Long
    Dim rng As Range
    Dim parts() As String
    Dim p As Long, k As Long
    Dim numText As String

    LastIDIssued = 0
    Set rng = LastIDsCell()
    If rng Is Nothing Then
        Debug.Print "LastIDIssued: the name Config_LastIDs is missing; IDs numbered from the tables alone."
        Exit Function
    End If
    parts = Split(CellKey(rng.Cells(1, 1).Value), ";")
    For p = LBound(parts) To UBound(parts)
        k = InStr(1, parts(p), ":")
        If k > 1 Then
            If Left$(parts(p), k - 1) = prefix Then
                numText = Mid$(parts(p), k + 1)
                If IsNumeric(numText) Then LastIDIssued = CLng(numText)
                Exit Function
            End If
        End If
    Next p
End Function

' ------------------------------------------------------------
' NoteIDIssued - records that the number has been issued for IDs with
' this prefix (it only ever raises the recorded number). Every routine
' that numbers IDs itself, counting on from one GetNextID gave it, calls
' this with the last number it used.
' ------------------------------------------------------------
Public Sub NoteIDIssued(ByVal prefix As String, ByVal numberIssued As Long)
    Dim rng As Range
    Dim parts() As String
    Dim p As Long, k As Long
    Dim result As String
    Dim found As Boolean
    Dim numText As String

    Set rng = LastIDsCell()
    If rng Is Nothing Then
        Debug.Print "NoteIDIssued: the name Config_LastIDs is missing; " & prefix & numberIssued & " not recorded."
        Exit Sub
    End If

    result = ""
    found = False
    parts = Split(CellKey(rng.Cells(1, 1).Value), ";")
    For p = LBound(parts) To UBound(parts)
        k = InStr(1, parts(p), ":")
        If k > 1 Then
            If Left$(parts(p), k - 1) = prefix Then
                found = True
                numText = Mid$(parts(p), k + 1)
                If IsNumeric(numText) Then
                    If CLng(numText) >= numberIssued Then Exit Sub
                End If
                parts(p) = prefix & ":" & CStr(numberIssued)
            End If
            If result <> "" Then result = result & ";"
            result = result & parts(p)
        End If
    Next p
    If Not found Then
        If result <> "" Then result = result & ";"
        result = result & prefix & ":" & CStr(numberIssued)
    End If

    WriteHiddenCell rng.Cells(1, 1), result, "NoteIDIssued: Config_LastIDs"
End Sub

' ------------------------------------------------------------
' WriteHiddenCell - writes a value the macros keep for themselves into a
' cell of a hidden sheet (Config_LastIDs, AB_GridYear). A sheet that is
' protected is unprotected for the write and protected again as it was
' found, so the value is kept however the sheet was left. A failed write
' prints one Immediate line naming the caller and returns False.
' ------------------------------------------------------------
Public Function WriteHiddenCell(cell As Range, ByVal newVal As Variant, ByVal whatFor As String) As Boolean
    Dim ws As Worksheet
    Dim wasProtected As Boolean
    Dim errNum As Long, errDesc As String

    WriteHiddenCell = False
    If cell Is Nothing Then Exit Function
    Set ws = cell.Worksheet
    wasProtected = ws.ProtectContents

    On Error Resume Next
    Err.Clear
    If wasProtected Then ws.Unprotect Password:=""
    Err.Clear
    cell.Value = newVal
    errNum = Err.Number
    errDesc = Err.description
    Err.Clear
    If wasProtected Then ws.Protect Password:="", UserInterfaceOnly:=True
    Err.Clear
    On Error GoTo 0

    If errNum <> 0 Then
        Debug.Print whatFor & " not written - " & errNum & " - " & errDesc
        Exit Function
    End If
    WriteHiddenCell = True
End Function

Public Sub MarkMacrosRunning(ByVal isOn As Boolean)
    ' The hidden cell Config_MacrosOff is TRUE in every saved file and copy,
    ' and FALSE (or empty) from the first moment of an open with macros
    ' running. The formula at the top of each sheet reads it, so a file
    ' opened with macros blocked shows its red "Macros are not running"
    ' line. Setting the cell does not by itself make Excel ask to save.
    Dim rng As Range
    Dim wasSaved As Boolean
    Dim current As Variant

    Set rng = NamedRangeOrNothing("Config_MacrosOff")
    If rng Is Nothing Then
        Debug.Print "MarkMacrosRunning: the name Config_MacrosOff is missing; not set."
        Exit Sub
    End If
    current = rng.Cells(1, 1).Value
    If VarType(current) = vbBoolean Then
        If current = (Not isOn) Then Exit Sub
    ElseIf isOn And IsEmpty(current) Then
        Exit Sub
    End If
    wasSaved = ThisWorkbook.Saved
    WriteHiddenCell rng.Cells(1, 1), (Not isOn), "MarkMacrosRunning: Config_MacrosOff"
    ' A sheet whose calculation the open put off (Budgeting, until it is
    ' first shown) is calculated from now on, as when it is shown, so the
    ' file saved now carries its warning line too.
    If Not isOn Then WakeDeferredSheets
    ' With calculation on manual (inside a batch) the warning line is
    ' worked out at once, so a copy saved now carries it.
    If Application.Calculation <> xlCalculationAutomatic Then CalculateTopRows
    ThisWorkbook.Saved = wasSaved
End Sub

Private Sub CalculateTopRows()
    ' Works out the formulas in the top row of every sheet, where the
    ' warning line that reads Config_MacrosOff sits.
    Dim ws As Worksheet
    On Error Resume Next
    For Each ws In ThisWorkbook.Worksheets
        Err.Clear
        ws.Rows(1).Calculate
        If Err.Number <> 0 Then
            Debug.Print "CalculateTopRows: " & ws.Name & " not calculated - " & Err.Number & " - " & Err.description
        End If
    Next ws
    On Error GoTo 0
End Sub

Private Sub WakeDeferredSheets()
    ' Turns calculation back on for any sheet that has it off.
    Dim ws As Worksheet
    On Error Resume Next
    For Each ws In ThisWorkbook.Worksheets
        If Not ws.EnableCalculation Then
            Err.Clear
            ws.EnableCalculation = True
            If Err.Number <> 0 Then
                Debug.Print "WakeDeferredSheets: " & ws.Name & " not calculated - " & Err.Number & " - " & Err.description
            End If
        End If
    Next ws
    On Error GoTo 0
End Sub

Public Sub SaveCopyMarked(ByVal copyPath As String)
    ' A copy of this workbook saved as every saved file is: marked as not
    ' running macros, so it shows the red line when opened with macros
    ' blocked, and with a report, the Loan Wizard and anything Developer
    ' Mode showed hidden, as an open shows it (backups, the rollover
    ' archive, the builds). Both are put back at once, with the screen held
    ' meanwhile so neither is seen, and the workbook keeps the saved state
    ' it had; an error in the save is passed on to the caller after.
    Dim errNum As Long, errDesc As String, errSrc As String
    Dim prevUpdating As Boolean, wasSaved As Boolean
    Dim hiddenForSave As String

    prevUpdating = Application.ScreenUpdating
    Application.ScreenUpdating = False
    wasSaved = ThisWorkbook.Saved
    hiddenForSave = modDev.HideSheetsForSave()
    MarkMacrosRunning False
    On Error Resume Next
    Err.Clear
    ThisWorkbook.SaveCopyAs copyPath
    errNum = Err.Number
    errDesc = Err.description
    errSrc = Err.Source
    On Error GoTo 0
    MarkMacrosRunning True
    If Len(hiddenForSave) > 0 Then
        modDev.ShowSheetsAfterSave hiddenForSave
        ThisWorkbook.Saved = wasSaved
    End If
    If prevUpdating Then ShowScreen
    If errNum <> 0 Then Err.Raise errNum, errSrc, errDesc
End Sub

Public Function RecordFingerprint(ByVal keyValue As String, ByVal tableList As Variant, _
                                  ByVal keyColumnList As Variant) As String
    ' A short code that changes whenever a stored record changes: every
    ' row of each table in tableList whose column in keyColumnList holds
    ' keyValue, its value columns only (a formula column changes with other
    ' records, as a balance does). A form keeps the code of the record it
    ' loaded; a different code later means the record was changed since.
    ' "" for a blank key.
    Dim k As Long, r As Long, c As Long
    Dim tbl As ListObject
    Dim body As Variant
    Dim keyCol As Long
    Dim recordText As String
    Dim valueCol() As Boolean
    Dim hasF As Variant

    RecordFingerprint = ""
    If Trim$(keyValue) = "" Then Exit Function
    recordText = ""
    For k = LBound(tableList) To UBound(tableList)
        recordText = recordText & Chr$(28)
        Set tbl = GetTable(CStr(tableList(k)))
        If Not tbl Is Nothing Then
            keyCol = TableColumnNumber(tbl, CStr(keyColumnList(k)))
            If keyCol > 0 And tbl.ListRows.count > 0 Then
                body = tbl.DataBodyRange.Value2
                ReDim valueCol(1 To tbl.ListColumns.count)
                For c = 1 To tbl.ListColumns.count
                    valueCol(c) = True
                    hasF = tbl.ListColumns(c).DataBodyRange.HasFormula
                    If Not IsNull(hasF) Then
                        If hasF = True Then valueCol(c) = False
                    End If
                Next c
                For r = 1 To UBound(body, 1)
                    If CellKey(body(r, keyCol)) = keyValue Then
                        recordText = recordText & Chr$(29)
                        For c = 1 To UBound(body, 2)
                            If valueCol(c) Then recordText = recordText & CellKey(body(r, c)) & Chr$(30)
                        Next c
                    End If
                Next r
            End If
        Else
            Debug.Print "RecordFingerprint: table " & CStr(tableList(k)) & " not found."
        End If
    Next k
    RecordFingerprint = "F" & CStr(Len(recordText)) & "-" & TextCode(recordText)
End Function

Private Function TextCode(ByVal s As String) As String
    ' A number standing for a text, built from every character in order,
    ' so two different texts almost never give the same number.
    Dim h As Double
    Dim i As Long, ch As Long
    h = 0
    For i = 1 To Len(s)
        ch = AscW(Mid$(s, i, 1))
        If ch < 0 Then ch = ch + 65536
        h = h * 31 + ch
        h = h - Int(h / 2147483647#) * 2147483647#
    Next i
    TextCode = Format$(h, "0")
End Function

Public Function BoxEditUndone(boxCells As Range) As Boolean
    ' Excel's own check boxes hold TRUE or FALSE. A Delete or a paste over
    ' them can leave anything else - and Delete on unchecked boxes takes
    ' the boxes away - so such a change is undone at once and True is
    ' returned; the caller then does nothing more. A click or the Space bar
    ' leaves TRUE or FALSE, and False is returned. Called by a sheet's
    ' change handler, with events off, before it writes anything.
    Dim boxCell As Range
    Dim errNum As Long, errDesc As String

    BoxEditUndone = False
    For Each boxCell In boxCells.Cells
        If VarType(boxCell.Value) <> vbBoolean Then
            BoxEditUndone = True
            Exit For
        End If
    Next boxCell
    If Not BoxEditUndone Then Exit Function

    On Error Resume Next
    Err.Clear
    Application.Undo
    errNum = Err.Number
    errDesc = Err.description
    On Error GoTo 0
    If errNum <> 0 Then
        Debug.Print "BoxEditUndone: a Delete or paste over the check boxes could not be undone - " & _
                    errNum & " - " & errDesc
        BoxEditUndone = False
    Else
        Debug.Print "BoxEditUndone: a Delete or paste over the check boxes was undone."
    End If
End Function

Public Function AutoSaveIsOn() As Boolean
    ' True when Excel's AutoSave is on for this workbook (a file kept in
    ' OneDrive or SharePoint); False when it is off or cannot be read.
    Dim errNum As Long, errDesc As String
    On Error Resume Next
    Err.Clear
    AutoSaveIsOn = ThisWorkbook.AutoSaveOn
    errNum = Err.Number
    errDesc = Err.description
    On Error GoTo 0
    If errNum <> 0 Then
        Debug.Print "AutoSaveIsOn: not read - " & errNum & " - " & errDesc
        AutoSaveIsOn = False
    End If
End Function

' ------------------------------------------------------------
' LastIDsCell - the cell named Config_LastIDs, found once a session (the
' name list is long and IDs are issued often), or Nothing.
' ------------------------------------------------------------
Private Function LastIDsCell() As Range
    Static cached As Range
    Dim stillThere As Boolean
    ' A remembered cell that has since been deleted is found again
    If Not cached Is Nothing Then
        stillThere = False
        On Error Resume Next
        Err.Clear
        stillThere = (Len(cached.Address) > 0)
        If Err.Number <> 0 Then stillThere = False
        Err.Clear
        On Error GoTo 0
        If Not stillThere Then Set cached = Nothing
    End If
    If cached Is Nothing Then Set cached = NamedRangeOrNothing("Config_LastIDs")
    Set LastIDsCell = cached
End Function

Public Function GetNextTransactionID() As String
    GetNextTransactionID = GetNextID(TBL_TRANSACTIONS, "TransID", "TXN-")
End Function

Public Function GetNextAccountID() As String
    GetNextAccountID = GetNextID(TBL_ACCOUNTS, "AccountID", "ACCT-")
End Function

Public Function GetNextCategoryID() As String
    GetNextCategoryID = GetNextID(TBL_CATEGORIES, "CategoryID", "CAT-")
End Function

Public Function GetNextScheduleID() As String
    GetNextScheduleID = GetNextID(TBL_SCHEDULED, "ScheduleID", "SCH-")
End Function

Public Function GetNextTemplateLineID() As String
    GetNextTemplateLineID = GetNextID(TBL_SPLIT_TEMPLATES, "TemplateLineID", "SPT-")
End Function

Public Function GetNextAmortizationID() As String
    GetNextAmortizationID = GetNextID(TBL_AMORTIZATION, "AmortizationID", "AMORT-")
End Function

Public Function GetNextEscrowID() As String
    GetNextEscrowID = GetNextID("tbl_EscrowItems", "EscrowItemID", "ESC-")
End Function

' ============================================================
' SECTION 5: SPLIT TEMPLATE FUNCTIONS
' ============================================================

Public Function HasSplitTemplate(ByVal scheduleID As String) As Boolean
    ' True when the schedule has a split line in tbl_SplitTemplates that
    ' the split loaders read: a line with its ScheduleID whose IsActive is
    ' true or blank. The lines are read in one block.
    Dim tbl As ListObject
    Dim ids As Variant, flags As Variant
    Dim i As Long
    HasSplitTemplate = False
    If Len(scheduleID) = 0 Then Exit Function
    Set tbl = GetTable(TBL_SPLIT_TEMPLATES)
    If tbl Is Nothing Then
        Debug.Print "HasSplitTemplate: " & TBL_SPLIT_TEMPLATES & " not found; no split lines for " & scheduleID & "."
        Exit Function
    End If
    ids = ReadTableColumn(tbl, "ScheduleID")
    If Not IsArray(ids) Then Exit Function
    flags = ReadTableColumn(tbl, "IsActive")
    For i = 1 To UBound(ids, 1)
        If CellKey(ids(i, 1)) = scheduleID Then
            If Not IsArray(flags) Then
                HasSplitTemplate = True
                Exit Function
            ElseIf CellKey(flags(i, 1)) = "" Then
                HasSplitTemplate = True
                Exit Function
            ElseIf IsYesOrTrue(flags(i, 1)) Then
                HasSplitTemplate = True
                Exit Function
            End If
        End If
    Next i
End Function

' ============================================================
' SECTION 6: NAVIGATION
' All user-facing worksheets. Data-only sheets (tables) are
' hidden from users and have no navigation sub.
' ============================================================

' ============================================================
' NAVIGATION
' Every navigation button shows its sheet inside a navigation hold: the
' screen is held while the sheet is activated - the sheet's own refresh
' runs inside the activation - and shown once the sheet is ready, so the
' sheet is drawn once instead of again after each refresh step.
' ShowSheet is the hold for a plain arrival; ShowBankReconciliationFor
' and GoToTransactionSearch hold around their whole arrival. A refresh
' that scrolls the window does it through ScrollTo or ScrollWindow, which
' make the scroll after the sheet shows; a refresh that turns the screen
' back on itself does it through ShowScreen, which leaves a hold alone.
' ============================================================

Public Sub ShowSheet(ws As Worksheet, Optional ByVal makeVisible As Boolean = False)
    Dim held As Boolean
    If ws Is Nothing Then Exit Sub
    held = BeginNavHold()
    On Error GoTo ShowFail
    If makeVisible Then SetSheetVisible ws, xlSheetVisible
    ws.Activate
ShowDone:
    If held Then EndNavHold
    Exit Sub
ShowFail:
    Debug.Print "ShowSheet: the sheet could not be shown - " & Err.Number & " - " & Err.description
    Resume ShowDone
End Sub

' ShowSheet for a sheet named by a constant; a missing sheet is passed
' over with a note.
Private Sub ShowSheetNamed(ByVal sheetName As String, Optional ByVal makeVisible As Boolean = False)
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(sheetName)
    On Error GoTo 0
    If ws Is Nothing Then
        Debug.Print "ShowSheetNamed: no sheet named " & sheetName & "; nothing shown."
        Exit Sub
    End If
    ShowSheet ws, makeVisible
End Sub

' Starts a navigation hold. False when a hold is already running or a
' batch already has the screen; the caller then has nothing to end.
Private Function BeginNavHold() As Boolean
    BeginNavHold = False
    If mNavHold Then Exit Function
    If mBatchDepth > 0 Then Exit Function
    mNavHold = True
    Set mHeldScrollTarget = Nothing
    Set mHeldScrollSheet = Nothing
    mHeldScrollRow = 0
    mHeldScrollColumn = 0
    Application.ScreenUpdating = False
    BeginNavHold = True
End Function

' Ends the hold: the screen shows the sheet, then the scroll its refresh
' asked for, if any, is made.
Private Sub EndNavHold()
    Dim target As Range
    mNavHold = False
    Application.ScreenUpdating = True
    If Not mHeldScrollTarget Is Nothing Then
        Set target = mHeldScrollTarget
        Set mHeldScrollTarget = Nothing
        On Error Resume Next
        Err.Clear
        If target.Worksheet Is ActiveSheet Then
            ' (to the form's first row instead while the sheet's form
            ' scrolls with its list)
            Application.GoTo modView.FormTopFor(target), True
        Else
            Debug.Print "EndNavHold: the scroll asked for on " & target.Worksheet.Name & _
                        " was not made; another sheet is showing."
        End If
        If Err.Number <> 0 Then Debug.Print "EndNavHold: the scroll was not made - " & Err.description
        On Error GoTo 0
    ElseIf mHeldScrollRow > 0 Then
        On Error Resume Next
        Err.Clear
        If mHeldScrollSheet Is ActiveSheet Then
            ActiveWindow.ScrollRow = modView.FormTopRowFor(ActiveSheet, mHeldScrollRow)
            ActiveWindow.ScrollColumn = mHeldScrollColumn
        Else
            Debug.Print "EndNavHold: the window scroll asked for was not made; another sheet is showing."
        End If
        If Err.Number <> 0 Then Debug.Print "EndNavHold: the window was not scrolled - " & Err.description
        On Error GoTo 0
    End If
    Set mHeldScrollSheet = Nothing
    mHeldScrollRow = 0
    mHeldScrollColumn = 0
End Sub

' Turns the screen back on - unless a navigation button is holding it
' until the sheet it is showing has refreshed (the hold shows it then).
' For routines that manage the screen themselves instead of through
' BeginBatch / EndBatch.
Public Sub ShowScreen()
    If Not mNavHold Then Application.ScreenUpdating = True
End Sub

' True while a navigation button holds the screen until the sheet it is
' showing has refreshed. A message box raised then would show over the
' previous sheet, so a refresh leaves an informational message for the
' button to show once the sheet appears.
Public Function NavHoldRunning() As Boolean
    NavHoldRunning = mNavHold
End Function

' Puts target at the window's top-left and selects it (Application.GoTo
' with Scroll) - at once, or, while a navigation button holds the screen,
' once the sheet shows.
Public Sub ScrollTo(target As Range)
    If target Is Nothing Then Exit Sub
    If mNavHold Then
        Set mHeldScrollTarget = target
        mHeldScrollRow = 0
        mHeldScrollColumn = 0
    Else
        ' (to the form's first row instead while the sheet's form scrolls
        ' with its list)
        Application.GoTo modView.FormTopFor(target), True
    End If
End Sub

' Scrolls the active window to a top row and left column - at once, or,
' while a navigation button holds the screen, once the sheet shows.
Public Sub ScrollWindow(ByVal topRow As Long, ByVal leftColumn As Long)
    If mNavHold Then
        Set mHeldScrollTarget = Nothing
        Set mHeldScrollSheet = ActiveSheet
        mHeldScrollRow = topRow
        mHeldScrollColumn = leftColumn
    Else
        ' (the form's first row instead while the sheet's form scrolls
        ' with its list)
        If TypeName(ActiveSheet) = "Worksheet" Then topRow = modView.FormTopRowFor(ActiveSheet, topRow)
        ActiveWindow.ScrollRow = topRow
        ActiveWindow.ScrollColumn = leftColumn
    End If
End Sub

Public Sub GoToDashboard()
    ShowSheetNamed SH_DASHBOARD
End Sub

Public Sub GoToHelp()
    ShowSheetNamed SH_HELP
End Sub

Public Sub GoToSettings()
    ShowSheetNamed SH_SETTINGS
End Sub

Public Sub GoToAccountManagement()
    ShowSheetNamed SH_ACCT_MGMT
End Sub

Public Sub GoToAccountRegister()
    ShowSheetNamed SH_ACCOUNT_REGISTER
End Sub

Public Sub GoToTransactionScheduler()
    ShowSheetNamed SH_TRANSACTION_SCHEDULER
End Sub

Public Sub GoToReports()
    ShowSheetNamed SH_REPORTS
End Sub

Public Sub GoToReport_NetWorth()
    ShowSheetNamed SH_REPORT_NET_WORTH, True
End Sub

Public Sub GoToReport_Accts()
    ShowSheetNamed SH_REPORT_ACCTS, True
End Sub

Public Sub GoToReport_Trans()
    ShowSheetNamed SH_REPORT_TRANS, True
End Sub

Public Sub GoToReport_TaxTrans()
    ShowSheetNamed SH_REPORT_TAX_TRANS, True
End Sub

Public Sub GoToReport_SpendBudget()
    ShowSheetNamed SH_REPORT_SPEND_BUDGET, True
End Sub

Public Sub GoToReport_IncSpend()
    ShowSheetNamed SH_REPORT_INC_SPEND, True
End Sub

Public Sub GoToReport_Debt()
    ShowSheetNamed SH_REPORT_DEBT, True
End Sub

Public Sub GoToReport_Amort()
    ShowSheetNamed SH_REPORT_AMORT, True
End Sub

Public Sub GoToCategoryManager()
    ShowSheetNamed SH_CATEGORY_MANAGER
End Sub

Public Sub GoToBankReconciliation()
    ' The top navigation button: shows Bank Reconciliation with whatever it
    ' holds. An account open there has its list brought up to date, with
    ' its checked entries and typed statement figures kept.
    ShowBankReconciliationFor ""
End Sub

' Shows Bank Reconciliation for the top navigation button (accountName "")
' and the Balance Account buttons (the account they carry; "" or "Select
' Account..." for none). The account already open there - or, with none
' wanted, whatever is open - has its list brought up to date with the work
' in progress kept. A different account replaces the one open; when that
' one has work in progress the user is asked first, and No keeps it and
' shows it. The question comes before the hold, so the box shows over the
' sheet the user is on. The activation and the refresh happen inside one
' navigation hold, so the sheet shows once.
Public Sub ShowBankReconciliationFor(ByVal accountName As String)
    Dim wsBR As Worksheet
    Dim held As Boolean
    Dim openName As String
    Dim wanted As String
    Dim loadWanted As Boolean
    Dim errNum As Long, errDesc As String

    On Error GoTo NavFail
    Set wsBR = ThisWorkbook.Worksheets(SH_BANK_RECONCILIATION)
    openName = CellKey(wsBR.Range("ReconcilAccount").Value)
    If openName = "Select Account..." Then openName = ""
    wanted = Trim$(accountName)
    If wanted = "Select Account..." Then wanted = ""

    loadWanted = False
    If wanted <> "" Then
        If openName = "" Then
            loadWanted = True
        ElseIf StrComp(wanted, openName, vbTextCompare) <> 0 Then
            If modBankReconciliation.HasWorkInProgress() Then
                If MsgBox("A reconciliation of " & openName & " is in progress on Bank Reconciliation." & _
                          vbCrLf & vbCrLf & _
                          "Yes - open " & wanted & " instead, canceling all progress on that reconciliation." & _
                          vbCrLf & _
                          "No - keep that reconciliation and go to it.", _
                          vbYesNo + vbQuestion + vbDefaultButton2, "Bank Reconciliation") = vbYes Then
                    loadWanted = True
                End If
            Else
                loadWanted = True
            End If
        End If
    End If

    held = BeginNavHold()
    wsBR.Activate
    If loadWanted Then
        Application.EnableEvents = False
        wsBR.Range("ReconcilAccount").Value = wanted
        Application.EnableEvents = True
        modBankReconciliation.RefreshReconciliation
    ElseIf openName <> "" Then
        modBankReconciliation.RefreshReconciliation True
    End If
NavDone:
    If held Then EndNavHold
    ' A failure is told once the screen is back, and so is the message a
    ' freshly loaded account left (more entries than the list holds).
    If errNum <> 0 Then
        MsgBox "Bank Reconciliation couldn't be shown because of an unexpected error (" & _
               ErrorDetail(errNum, errDesc) & "). Please try again.", _
               vbCritical, "Bank Reconciliation"
    Else
        modBankReconciliation.ShowListNote
    End If
    Exit Sub
NavFail:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "ShowBankReconciliationFor: " & errNum & " - " & errDesc
    Application.EnableEvents = True
    Resume NavDone
End Sub

Public Sub GoToImportBankTransactions()
    ShowSheetNamed SH_IMPORT_BANK_TRANS
End Sub

Public Sub GoToDebtReductionPlan()
    ShowSheetNamed SH_DEBT_REDUCTION
End Sub

Public Sub GoToBudgetManager()
    ShowSheetNamed SH_BUDGET_MANAGER
End Sub

' ============================================================
' Report filter defaults
' ============================================================

Public Sub PopulateReportDefaults(Optional ByVal forceReset As Boolean = False)
    ' Fills filter cells on report sheets with sensible defaults.
    ' Pass forceReset:=True (done at the first report visit of a
    ' session and by the builds) to overwrite existing values so
    ' stale dates/periods refresh for the new session. With
    ' forceReset:=False (default) only empty cells are written, so
    ' in-session user selections are preserved. The callers keep
    ' events off: a date written with events on would set its
    ' report's Period to "Custom Range".
    Dim errNum As Long, errDesc As String

    On Error GoTo CleanFail

    Dim today As Date
    today = CDate(ThisWorkbook.names("Config_TodayNonVol").RefersToRange.Value)

    Dim curMonStart As Date, curMonEnd As Date
    curMonStart = DateSerial(Year(today), Month(today), 1)
    curMonEnd = DateSerial(Year(today), Month(today) + 1, 0)

    Dim curYearStart As Date
    curYearStart = DateSerial(Year(today), 1, 1)

    ' --- rpt_Trans ---
    SetNamedRangeIfEmpty "TR_Period", "Current Month", forceReset
    SetNamedRangeIfEmpty "TR_StartDate", curMonStart, forceReset
    SetNamedRangeIfEmpty "TR_EndDate", curMonEnd, forceReset
    SetNamedRangeIfEmpty "TR_Account", "All Accounts", forceReset
    SetNamedRangeIfEmpty "TR_Category", "All Categories", forceReset
    SetNamedRangeIfEmpty "TR_SortBy", "Date (Oldest First)", forceReset
    SetNamedRangeIfEmpty "TR_ReconStatus", "All", forceReset
    SetNamedRangeIfEmpty "TR_SearchText", "", forceReset

    ' --- rpt_TaxTrans ---
    SetNamedRangeIfEmpty "TX_Year", Year(today), forceReset

    ' --- rpt_Accts ---
    SetNamedRangeIfEmpty "AC_SortBy", "Account Name (A-Z)", forceReset
    SetNamedRangeIfEmpty "AC_Show", "All Accounts", forceReset
    SetNamedRangeIfEmpty "AC_ShowAccountNumbers", False, forceReset

    ' --- rpt_SpendBudget ---
    SetNamedRangeIfEmpty "SP_Period", "Current Month", forceReset
    SetNamedRangeIfEmpty "SP_StartDate", curMonStart, forceReset
    SetNamedRangeIfEmpty "SP_EndDate", curMonEnd, forceReset
    SetNamedRangeIfEmpty "SP_Includes", "All Categories", forceReset
    SetNamedRangeIfEmpty "SP_SortBy", "Category (A-Z)", forceReset

    ' --- rpt_IncSpend ---
    SetNamedRangeIfEmpty "IS_Period", "Current Month", forceReset
    SetNamedRangeIfEmpty "IS_StartDate", curMonStart, forceReset
    SetNamedRangeIfEmpty "IS_EndDate", curMonEnd, forceReset

    ' --- rpt_NetW ---
    SetNamedRangeIfEmpty "NW_StartDate", curYearStart, forceReset
    SetNamedRangeIfEmpty "NW_EndDate", today, forceReset

    ' --- rpt_Amort ---
    ' The loan filter must reset like every other report filter;
    ' a stale account name here makes AT_TableAnchor error and
    ' leaks a previous loan name into a shipped copy.
    SetNamedRangeIfEmpty "AT_LoanAccount", "Select Loan Account...", forceReset

    Exit Sub

CleanFail:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "PopulateReportDefaults error: " & errNum & " - " & errDesc
End Sub

Private Sub SetNamedRangeIfEmpty(rangeName As String, defaultValue As Variant, Optional ByVal force As Boolean = False)
    ' Helper: write defaultValue into the named range. By default
    ' only writes when the cell is empty; when force:=True it
    ' overwrites any existing value. Resolves the named range to its
    ' target sheet/cell. Handles sheet protection.

    Dim cell As Range

    On Error Resume Next
    Set cell = ThisWorkbook.names(rangeName).RefersToRange
    On Error GoTo 0
    If cell Is Nothing Then Exit Sub

    If Not force Then
        If Not IsEmpty(cell.Value) And cell.Value <> "" Then Exit Sub
    End If

    Dim ws As Worksheet
    Set ws = cell.Worksheet

    Dim wasProtected As Boolean
    wasProtected = ws.ProtectContents
    If wasProtected Then ws.Unprotect Password:=""

    cell.Value = defaultValue

    If wasProtected Then ws.Protect Password:="", UserInterfaceOnly:=True
End Sub

' ============================================================
' SECTION 9: DATE CALCULATIONS
' ============================================================

Public Function GetNthWeekdayOfMonth(yr As Long, mo As Long, dayOfWeek As VbDayOfWeek, n As Long) As Date
    Dim firstOfMonth As Date, firstWeekday As Date, result As Date
    Dim daysUntilWeekday As Long
    firstOfMonth = DateSerial(yr, mo, 1)
    daysUntilWeekday = (dayOfWeek - Weekday(firstOfMonth) + 7) Mod 7
    firstWeekday = firstOfMonth + daysUntilWeekday
    result = firstWeekday + (n - 1) * 7
    If Month(result) <> mo Then result = result - 7
    GetNthWeekdayOfMonth = result
End Function

' ------------------------------------------------------------
' IsUSFederalHoliday - True when theDate is one of the eleven U.S.
' federal holidays as federal offices observe it: a holiday with a
' fixed date that falls on a Saturday is observed the Friday before,
' on a Sunday the Monday after (so a Saturday January 1 makes the
' December 31 before it a holiday). Worked out from the calendar for
' any year; no list is kept. Used only where a date follows U.S.
' rules (Social Security paydays).
' ------------------------------------------------------------
Public Function IsUSFederalHoliday(ByVal theDate As Date) As Boolean
    Dim d As Date, lastOfMay As Date
    Dim yr As Long

    d = DateSerial(Year(theDate), Month(theDate), Day(theDate))
    yr = Year(d)
    lastOfMay = DateSerial(yr, 5, 31)

    IsUSFederalHoliday = True
    If d = ObservedHolidayDate(DateSerial(yr, 1, 1)) Then Exit Function          ' New Year's Day
    If d = ObservedHolidayDate(DateSerial(yr + 1, 1, 1)) Then Exit Function      ' next New Year's Day, on December 31
    If d = GetNthWeekdayOfMonth(yr, 1, vbMonday, 3) Then Exit Function           ' Birthday of Martin Luther King, Jr.
    If d = GetNthWeekdayOfMonth(yr, 2, vbMonday, 3) Then Exit Function           ' Washington's Birthday
    If d = lastOfMay - (Weekday(lastOfMay, vbMonday) - 1) Then Exit Function     ' Memorial Day, the last Monday of May
    If d = ObservedHolidayDate(DateSerial(yr, 6, 19)) Then Exit Function         ' Juneteenth
    If d = ObservedHolidayDate(DateSerial(yr, 7, 4)) Then Exit Function          ' Independence Day
    If d = GetNthWeekdayOfMonth(yr, 9, vbMonday, 1) Then Exit Function           ' Labor Day
    If d = GetNthWeekdayOfMonth(yr, 10, vbMonday, 2) Then Exit Function          ' Columbus Day
    If d = ObservedHolidayDate(DateSerial(yr, 11, 11)) Then Exit Function        ' Veterans Day
    If d = GetNthWeekdayOfMonth(yr, 11, vbThursday, 4) Then Exit Function        ' Thanksgiving Day
    If d = ObservedHolidayDate(DateSerial(yr, 12, 25)) Then Exit Function        ' Christmas Day
    IsUSFederalHoliday = False
End Function

' The day a holiday with a fixed date is observed: the Friday before a
' Saturday, the Monday after a Sunday, otherwise the day itself.
Public Function ObservedHolidayDate(ByVal holidayDate As Date) As Date
    Select Case Weekday(holidayDate, vbSunday)
        Case vbSaturday: ObservedHolidayDate = holidayDate - 1
        Case vbSunday: ObservedHolidayDate = holidayDate + 1
        Case Else: ObservedHolidayDate = holidayDate
    End Select
End Function

' The last day on or before theDate that is not a Saturday, a Sunday or
' a U.S. federal holiday.
Public Function USBusinessDayOnOrBefore(ByVal theDate As Date) As Date
    Dim d As Date
    d = theDate
    Do While Weekday(d, vbSunday) = vbSaturday Or Weekday(d, vbSunday) = vbSunday Or IsUSFederalHoliday(d)
        d = d - 1
    Loop
    USBusinessDayOnOrBefore = d
End Function

Public Function CalculateNextDueDate(ByVal currentDueDate As Date, _
                                     ByVal frequency As String, _
                                     ByVal anchorDay As Long) As Date
    ' The due date after currentDueDate for a schedule of this frequency
    ' (FrequencyRule). A month-stepped schedule lands on its anchor day -
    ' the day of the month it falls on - or on a shorter month's last day,
    ' so a bill due on the 31st is due on the 31st again after February.
    ' An anchorDay outside 1-31 means the day of currentDueDate. Twice
    ' Monthly uses the Settings paydays, Social Security Monthly the
    ' benefit calendar, and Only Once does not advance.
    Dim stepKind As String, stepCount As Long, perYear As Double
    Dim dayN As Long

    FrequencyRule frequency, stepKind, stepCount, perYear
    Select Case stepKind
        Case "Once"
            CalculateNextDueDate = currentDueDate
        Case "Days"
            CalculateNextDueDate = currentDueDate + stepCount
        Case "TwiceMonthly"
            CalculateNextDueDate = NextTwiceMonthlyDate(currentDueDate)
        Case "SocialSecurity"
            CalculateNextDueDate = GetNextSocialSecurityDate(currentDueDate)
        Case Else
            dayN = anchorDay
            If dayN < 1 Or dayN > 31 Then dayN = Day(currentDueDate)
            CalculateNextDueDate = AnchoredMonthDate(Year(currentDueDate), _
                                       Month(currentDueDate) + stepCount, dayN)
    End Select
End Function

' ------------------------------------------------------------
' FrequencyRule - the one list of schedule frequencies. Every
' procedure that steps a due date, turns an annual rate into a
' per-payment rate, or turns an amount into a monthly equivalent
' reads its frequency here, and the build report checks every name
' in the frequency dropdowns against this list. A new frequency is
' added here and to the dropdowns, nowhere else.
'   stepKind   "Once", "Days", "Months", "TwiceMonthly" or
'              "SocialSecurity"
'   stepCount  days or months from one occurrence to the next
'              (0 for the other kinds)
'   perYear    occurrences in a year (0 for Only Once)
' Returns False for a name that is not in the list; such a
' schedule is treated as Monthly everywhere, so the forecast shows
' what posting does.
' ------------------------------------------------------------
Public Function FrequencyRule(ByVal frequency As String, ByRef stepKind As String, _
                              ByRef stepCount As Long, ByRef perYear As Double) As Boolean
    FrequencyRule = True
    Select Case UCase$(Trim$(frequency))
        Case "ONLY ONCE":               stepKind = "Once":           stepCount = 0:  perYear = 0
        Case "WEEKLY":                  stepKind = "Days":           stepCount = 7:  perYear = 52
        Case "EVERY OTHER WEEK":        stepKind = "Days":           stepCount = 14: perYear = 26
        Case "TWICE MONTHLY":           stepKind = "TwiceMonthly":   stepCount = 0:  perYear = 24
        Case "EVERY FOUR WEEKS":        stepKind = "Days":           stepCount = 28: perYear = 13
        Case "MONTHLY":                 stepKind = "Months":         stepCount = 1:  perYear = 12
        Case "QUARTERLY":               stepKind = "Months":         stepCount = 3:  perYear = 4
        Case "TWICE YEARLY":            stepKind = "Months":         stepCount = 6:  perYear = 2
        Case "YEARLY":                  stepKind = "Months":         stepCount = 12: perYear = 1
        Case "SOCIAL SECURITY MONTHLY": stepKind = "SocialSecurity": stepCount = 0:  perYear = 12
        Case Else
            stepKind = "Months": stepCount = 1: perYear = 12
            FrequencyRule = False
            Debug.Print "FrequencyRule: unknown frequency '" & frequency & "' is treated as Monthly."
    End Select
End Function

' ------------------------------------------------------------
' FrequencyStepKind - how a frequency steps ("Once", "Days",
' "Months", "TwiceMonthly" or "SocialSecurity"; FrequencyRule).
' ------------------------------------------------------------
Public Function FrequencyStepKind(ByVal frequency As String) As String
    Dim stepKind As String, stepCount As Long, perYear As Double
    FrequencyRule frequency, stepKind, stepCount, perYear
    FrequencyStepKind = stepKind
End Function

' ------------------------------------------------------------
' AnchoredMonthDate - the anchor day of the given month, or that
' month's last day when the month is shorter. A month number past
' 12 or below 1 rolls into the neighboring year.
' ------------------------------------------------------------
Public Function AnchoredMonthDate(ByVal yr As Long, ByVal mo As Long, _
                                  ByVal anchorDay As Long) As Date
    Dim firstOfMonth As Date
    Dim lastDay As Long

    firstOfMonth = DateSerial(yr, mo, 1)
    lastDay = Day(DateSerial(Year(firstOfMonth), Month(firstOfMonth) + 1, 0))
    If anchorDay > lastDay Then anchorDay = lastDay
    If anchorDay < 1 Then anchorDay = 1
    AnchoredMonthDate = DateSerial(Year(firstOfMonth), Month(firstOfMonth), anchorDay)
End Function

' ------------------------------------------------------------
' AnchorDayFrom - a schedule's anchor day from its AnchorDay and
' NextDueDate cells: the stored day when it holds a day of the
' month, else the day of the Next Due Date (a schedule saved before
' it had an anchor), else 0.
' ------------------------------------------------------------
Public Function AnchorDayFrom(ByVal anchorVal As Variant, ByVal nextDueVal As Variant) As Long
    AnchorDayFrom = 0
    If Not IsEmpty(anchorVal) And Not IsNull(anchorVal) Then
        If IsNumeric(anchorVal) Then
            If CDbl(anchorVal) >= 1 And CDbl(anchorVal) <= 31 Then
                AnchorDayFrom = CLng(anchorVal)
                Exit Function
            End If
        End If
    End If
    If IsDate(nextDueVal) Then AnchorDayFrom = Day(CDate(nextDueVal))
End Function

' ------------------------------------------------------------
' AnchorCellValue - what a schedule's AnchorDay cell holds: the
' anchor day for a month-stepped frequency, empty for any other.
' ------------------------------------------------------------
Public Function AnchorCellValue(ByVal frequency As String, ByVal anchorDay As Long) As Variant
    AnchorCellValue = Empty
    If FrequencyStepKind(frequency) = "Months" Then
        If anchorDay >= 1 And anchorDay <= 31 Then AnchorCellValue = anchorDay
    End If
End Function

' ------------------------------------------------------------
' SetScheduleDates - the writer of a saved schedule's Next Due
' Date, Frequency and anchor day. The anchor is written when the
' date or the frequency changed, when the row has no date yet, or
' when forceAnchor is set (a loan, whose anchor comes from its
' amortization rows); saving any other field keeps it, so a bill
' anchored on the 31st keeps its anchor while its date shows a
' shorter month's last day. A row with no anchor yet takes the day
' of its date. anchorDay 0 means the day of nextDue.
' ------------------------------------------------------------
Public Sub SetScheduleDates(rowRange As Range, tbl As ListObject, ByVal nextDue As Date, _
                            ByVal frequency As String, ByVal anchorDay As Long, _
                            Optional ByVal forceAnchor As Boolean = False)
    Dim cDue As Long, cFreq As Long, cAnchor As Long
    Dim oldDue As Variant
    Dim oldFreq As String
    Dim changed As Boolean

    cDue = tbl.ListColumns("NextDueDate").Index
    cFreq = tbl.ListColumns("Frequency").Index
    cAnchor = tbl.ListColumns("AnchorDay").Index

    oldDue = rowRange.Cells(1, cDue).Value
    oldFreq = CStr(Nz(rowRange.Cells(1, cFreq).Value, ""))
    changed = forceAnchor
    If Not IsDate(oldDue) Then
        changed = True
    ElseIf DateDiff("d", CDate(oldDue), nextDue) <> 0 Then
        changed = True
    End If
    If StrComp(Trim$(oldFreq), Trim$(frequency), vbTextCompare) <> 0 Then changed = True

    rowRange.Cells(1, cDue).Value = nextDue
    rowRange.Cells(1, cFreq).Value = frequency
    If changed Then
        If anchorDay < 1 Or anchorDay > 31 Then anchorDay = Day(nextDue)
        rowRange.Cells(1, cAnchor).Value = AnchorCellValue(frequency, anchorDay)
    ElseIf IsEmpty(rowRange.Cells(1, cAnchor).Value) Then
        ' A schedule saved before it had an anchor takes its date's day.
        rowRange.Cells(1, cAnchor).Value = AnchorCellValue(frequency, Day(nextDue))
    End If
End Sub

' ------------------------------------------------------------
' FillScheduleAnchor - the anchor day of a schedule row, for
' stepping its due date (Post, Skip Next). A month-stepped schedule
' with no anchor stored takes the day of its Next Due Date, and that
' day is written, so the schedule keeps it from then on.
' ------------------------------------------------------------
Public Function FillScheduleAnchor(rowRange As Range, tbl As ListObject) As Long
    Dim cDue As Long, cFreq As Long, cAnchor As Long
    Dim anchorVal As Variant
    Dim freq As String

    cDue = tbl.ListColumns("NextDueDate").Index
    cFreq = tbl.ListColumns("Frequency").Index
    cAnchor = tbl.ListColumns("AnchorDay").Index
    anchorVal = rowRange.Cells(1, cAnchor).Value
    freq = CStr(Nz(rowRange.Cells(1, cFreq).Value, ""))

    FillScheduleAnchor = AnchorDayFrom(anchorVal, rowRange.Cells(1, cDue).Value)
    If FillScheduleAnchor < 1 Then Exit Function
    If FrequencyStepKind(freq) <> "Months" Then Exit Function
    If IsEmpty(anchorVal) Then
        rowRange.Cells(1, cAnchor).Value = FillScheduleAnchor
    ElseIf Len(Trim$(CStr(anchorVal))) = 0 Then
        rowRange.Cells(1, cAnchor).Value = FillScheduleAnchor
    End If
End Function

' ------------------------------------------------------------
' TwiceMonthlyDays - the two Twice Monthly paydays set in Settings,
' the earlier one first. A payday left blank, or not a day of the
' month, takes its default: the 1st, and the 15th. Returns how many
' of the two came from Settings (0 when both are defaults). A
' payday of 29-31 falls on a shorter month's last day
' (AnchoredMonthDate); two paydays on the same date make one.
' ------------------------------------------------------------
Public Function TwiceMonthlyDays(ByRef day1 As Long, ByRef day2 As Long) As Long
    Dim cell As Range
    Dim v As Variant
    Dim swapDay As Long

    TwiceMonthlyDays = 0
    day1 = 1
    day2 = 15

    Set cell = NamedCellOrNothing("Config_TwiceMonthlyDay1")
    If Not cell Is Nothing Then
        v = cell.Value
        If Not IsEmpty(v) And Not isError(v) Then
            If IsNumeric(v) Then
                If CDbl(v) >= 1 And CDbl(v) <= 31 Then
                    day1 = CLng(v)
                    TwiceMonthlyDays = TwiceMonthlyDays + 1
                End If
            End If
        End If
    End If

    Set cell = NamedCellOrNothing("Config_TwiceMonthlyDay2")
    If Not cell Is Nothing Then
        v = cell.Value
        If Not IsEmpty(v) And Not isError(v) Then
            If IsNumeric(v) Then
                If CDbl(v) >= 1 And CDbl(v) <= 31 Then
                    day2 = CLng(v)
                    TwiceMonthlyDays = TwiceMonthlyDays + 1
                End If
            End If
        End If
    End If

    If day1 > day2 Then
        swapDay = day1
        day1 = day2
        day2 = swapDay
    End If
End Function

' ------------------------------------------------------------
' NextTwiceMonthlyDate - the first Twice Monthly payday after
' afterDate. A due date that is not a payday (typed by the user)
' is followed by the next payday. The two paydays are read from
' Settings (TwiceMonthlyDays) unless the caller, stepping many
' dates, passes the ones it read.
' ------------------------------------------------------------
Public Function NextTwiceMonthlyDate(ByVal afterDate As Date, _
                                     Optional ByVal day1 As Long = 0, _
                                     Optional ByVal day2 As Long = 0) As Date
    Dim k As Long
    Dim cand As Date

    If day1 < 1 Or day2 < 1 Then TwiceMonthlyDays day1, day2
    For k = 0 To 2
        cand = AnchoredMonthDate(Year(afterDate), Month(afterDate) + k, day1)
        If cand > afterDate Then
            NextTwiceMonthlyDate = cand
            Exit Function
        End If
        cand = AnchoredMonthDate(Year(afterDate), Month(afterDate) + k, day2)
        If cand > afterDate Then
            NextTwiceMonthlyDate = cand
            Exit Function
        End If
    Next k
    Debug.Print "NextTwiceMonthlyDate: no payday found after " & afterDate
    NextTwiceMonthlyDate = DateAdd("m", 1, afterDate)
End Function

Public Function DetectTemplateRow(tbl As ListObject) As Long
    ' Returns the table-data-row-index (1-based) of the template
    ' row, or 0 if none exists. A template row is identified as
    ' a row whose primary key column is empty.
    '
    ' Used by destructive operations to skip the formula-
    ' preserving template row when bulk-deleting.
    ' (tables may not always
    ' have template rows, and they may not always be in row 1.)
    ' The key column is read in one block.
    Dim i As Long
    Dim keys As Variant

    DetectTemplateRow = 0

    If tbl Is Nothing Then Exit Function
    If tbl.DataBodyRange Is Nothing Then Exit Function

    keys = tbl.DataBodyRange.Columns(1).Value
    MakeTwoDimensional keys
    For i = 1 To UBound(keys, 1)
        If Trim(CStr(modFinance.Nz(keys(i, 1), ""))) = "" Then
            DetectTemplateRow = i
            Exit Function
        End If
    Next i
End Function

Public Function GetNextSocialSecurityDate(currentDueDate As Date) As Date
    ' The Social Security payday after currentDueDate: the 2nd, 3rd or 4th
    ' Benefits Deposit Day of a month (Settings), by the day of the month of
    ' the Date of Birth (1-10, 11-20, 21-31). It is worked out for any month,
    ' so a catch-up of missed paydays takes each month in turn. A payday that
    ' falls on a U.S. federal holiday is paid the business day before, as the
    ' Social Security Administration pays it. Without a Date of Birth there
    ' is no payday rule, and the date moves on a month.
    Dim dob As Variant, dayName As String
    Dim nth As Long, wd As VbDayOfWeek
    Dim k As Long, monthStart As Date, candidate As Date

    dob = GetConfigValueWithDefault("Config_DateOfBirth", "")
    If Not IsDate(dob) Then
        GetNextSocialSecurityDate = DateAdd("m", 1, currentDueDate)
        Exit Function
    End If
    Select Case Day(CDate(dob))
        Case Is <= 10: nth = 2
        Case Is <= 20: nth = 3
        Case Else: nth = 4
    End Select
    dayName = LCase$(Trim$(CStr(GetConfigValueWithDefault("Config_SSDay", "Wednesday"))))
    Select Case dayName
        Case "sunday": wd = vbSunday
        Case "monday": wd = vbMonday
        Case "tuesday": wd = vbTuesday
        Case "wednesday": wd = vbWednesday
        Case "thursday": wd = vbThursday
        Case "friday": wd = vbFriday
        Case "saturday": wd = vbSaturday
        Case Else
            Debug.Print "GetNextSocialSecurityDate: Benefits Deposit Day '" & dayName & _
                        "' not recognized; Wednesday used."
            wd = vbWednesday
    End Select
    ' This month's payday, or the next month's when it is not later
    For k = 0 To 2
        monthStart = DateSerial(Year(currentDueDate), Month(currentDueDate) + k, 1)
        candidate = GetNthWeekdayOfMonth(Year(monthStart), Month(monthStart), wd, nth)
        If IsUSFederalHoliday(candidate) Then candidate = USBusinessDayOnOrBefore(candidate)
        If candidate > currentDueDate Then
            GetNextSocialSecurityDate = candidate
            Exit Function
        End If
    Next k
    GetNextSocialSecurityDate = DateAdd("m", 1, currentDueDate)
End Function

Public Sub SyncAccountNextDueDate(ByVal accountID As String, _
                                   ByVal debtType As String, _
                                   ByVal nextDue As Variant)
    ' Mirrors a scheduled transaction's NextDueDate value into the
    ' corresponding account detail table so Account Manager, Dashboard,
    ' and any formulas reading those tables see a current value.
    '
    ' accountID  - ID of the CC or loan account
    ' debtType   - "Credit Card" (writes to tbl_AcctCreditCard) or
    '              "Amortization Schedule" (writes to tbl_AcctLoan)
    ' nextDue    - new date to write; if not a date, target cell is cleared

    If accountID = "" Then Exit Sub

    Dim tblName As String
    Select Case debtType
        Case "Credit Card":         tblName = TBL_CC
        Case "Amortization Schedule": tblName = TBL_LOAN
        Case "HELOC":               tblName = TBL_LOAN
        Case Else: Exit Sub
    End Select

    Dim tbl As ListObject
    Set tbl = GetTable(tblName)
    If tbl Is Nothing Then Exit Sub

    ' Confirm target column exists
    Dim cAcct As Long, cDue As Long
    On Error Resume Next
    cAcct = tbl.ListColumns("AccountID").Index
    cDue = tbl.ListColumns("NextDueDate").Index
    On Error GoTo 0
    If cAcct = 0 Or cDue = 0 Then Exit Sub

    Dim i As Long
    For i = 1 To tbl.ListRows.count
        If CStr(Nz(tbl.ListRows(i).Range.Cells(1, cAcct).Value, "")) = accountID Then
            If IsDate(nextDue) Then
                tbl.ListRows(i).Range.Cells(1, cDue).Value = CDate(nextDue)
            Else
                tbl.ListRows(i).Range.Cells(1, cDue).Value = ""
            End If
            Exit Sub
        End If
    Next i
End Sub

Public Function PeriodsPerYear(ByVal frequency As String) As Double
    ' Payments per year for a schedule frequency (FrequencyRule), used to
    ' turn an annual rate into a per-payment rate. A one-time payment has
    ' no period of its own; its interest is figured as for a monthly one.
    Dim stepKind As String, stepCount As Long, perYear As Double
    FrequencyRule frequency, stepKind, stepCount, perYear
    If perYear <= 0 Then perYear = 12
    PeriodsPerYear = perYear
End Function

Public Function GetHELOCInterestPayment(ByVal accountID As String, _
                                         ByVal frequency As String) As Double
    ' Draw-period HELOC minimum = interest only = current drawn balance x
    ' periodic rate, where periodic rate = annual rate / payments-per-year.
    ' Returns 0 when nothing is owed - no balance, or a credit balance -
    ' and the caller leaves that occurrence due.
    GetHELOCInterestPayment = 0
    If accountID = "" Then Exit Function

    Dim tbl As ListObject
    Set tbl = GetTable(TBL_LOAN)
    If tbl Is Nothing Then Exit Function

    Dim annualRate As Double, foundLoan As Boolean, i As Long
    For i = 1 To tbl.ListRows.count
        If Nz(tbl.ListRows(i).Range.Cells(1, tbl.ListColumns("AccountID").Index).Value, "") = accountID Then
            annualRate = CDbl(Nz(tbl.ListRows(i).Range.Cells(1, tbl.ListColumns("InterestRate").Index).Value, 0))
            foundLoan = True
            Exit For
        End If
    Next i
    If Not foundLoan Then Exit Function

    Dim periods As Double
    periods = PeriodsPerYear(frequency)
    If periods <= 0 Then Exit Function

    ' The balance is positive when owed (a liability); a credit balance owes
    ' no interest.
    Dim owed As Double
    owed = GetAccountBalance(accountID)
    If owed <= 0 Then Exit Function
    GetHELOCInterestPayment = AsMoney(owed * annualRate / periods)
End Function

' ============================================================
' SECTION 10: AUTO-POST SCHEDULED TRANSACTIONS
' ============================================================

Public Sub AutoPostDueScheduledTransactions(Optional ByVal IncludeManualPay As Boolean = False)
    ' Posts every occurrence that has come due (AutoPay schedules at
    ' open; every schedule from Post All Due), each on its own due
    ' date, up to AutoPostCatchUpLimit per schedule per run. A payment
    ' whose amount comes from the account's balance (a credit card
    ' payment, or a HELOC payment in its draw period) posts one
    ' occurrence per run: the balance is not recalculated between
    ' posts, and the missed months' statements are not in the
    ' workbook. A schedule stops early when it ends (Only Once, a loan
    ' paid off), when its amount is zero, or when a post fails. The
    ' summary lists the problems first - each schedule whose post failed,
    ' was entered and then stopped, or is a loan with no payment left on its
    ' schedule - then each balance-driven payment that was due with nothing
    ' to pay (that schedule is never advanced here: the user posts a typed
    ' amount or skips the occurrence on Schedule & Pay Bills), each schedule
    ' that stopped with more still due, and each loan paid off. An
    ' unexpected error stops the run, and the summary says so first. A
    ' summary too long for a message box ends with the number of lines left
    ' out.
    Dim tblScheduled As ListObject
    Dim i As Long
    Dim scheduleID As String, payeeName As String
    Dim nextDueDate As Date
    Dim isActive As Boolean, isAutoPay As Boolean
    Dim postedCount As Long, postedHere As Long
    Dim payoffNote As String, payoffLines As String, cappedLines As String
    Dim nothingLines As String, owedNow As Double
    Dim hasOverride As Boolean
    Dim effectiveDueDate As Variant
    Dim seriesBefore As Variant, seriesAfter As Variant
    Dim postResult As String
    Dim cSID As Long, cActive As Long, cAutoPay As Long, cPayee As Long
    Dim cNextDue As Long, cOnceActive As Long, cOnceDue As Long
    Dim cDebtType As Long, cLinked As Long, cFreq As Long
    Dim limitHere As Long
    Dim balanceDriven As Boolean
    Dim errNum As Long
    Dim errDesc As String
    Dim failedLines As String
    Dim stoppedEarly As Boolean
    Dim postedLines As String
    Dim cLastPayee As Long, cLastAmt As Long
    Dim batchOpen As Boolean
    Dim entryDepth As Long

    On Error GoTo AutoPostFail
    entryDepth = mBatchDepth
    Set tblScheduled = GetTable(TBL_SCHEDULED)
    If tblScheduled Is Nothing Then Exit Sub

    cSID = tblScheduled.ListColumns("ScheduleID").Index
    cActive = tblScheduled.ListColumns("IsActive").Index
    cAutoPay = tblScheduled.ListColumns("IsAutoPay").Index
    cPayee = tblScheduled.ListColumns("PayeeName").Index
    cNextDue = tblScheduled.ListColumns("NextDueDate").Index
    cOnceActive = tblScheduled.ListColumns("NextOnceActive").Index
    cOnceDue = tblScheduled.ListColumns("NextOnceDueDate").Index
    cDebtType = tblScheduled.ListColumns("DebtPaymentType").Index
    cLinked = tblScheduled.ListColumns("LinkedDebtAccountID").Index
    cFreq = tblScheduled.ListColumns("Frequency").Index
    cLastPayee = tblScheduled.ListColumns("LastPostedPayee").Index
    cLastAmt = tblScheduled.ListColumns("LastPostedAmount").Index

    BeginBatch
    batchOpen = True

    postedCount = 0

    For i = 1 To tblScheduled.ListRows.count
        With tblScheduled.ListRows(i).Range
            scheduleID = Nz(.Cells(1, cSID).Value, "")
            If scheduleID = "" Then GoTo NextSchedRow

            isAutoPay = IsYesOrTrue(.Cells(1, cAutoPay).Value)
            If Not IncludeManualPay And Not isAutoPay Then GoTo NextSchedRow

            payeeName = CStr(Nz(.Cells(1, cPayee).Value, ""))
            postedHere = 0
            balanceDriven = IsBalanceDrivenSchedule(CStr(Nz(.Cells(1, cDebtType).Value, "")), _
                                                    CStr(Nz(.Cells(1, cLinked).Value, "")))
            limitHere = CatchUpLimitFor(CStr(Nz(.Cells(1, cFreq).Value, "")), _
                                        CStr(Nz(.Cells(1, cDebtType).Value, "")), _
                                        CStr(Nz(.Cells(1, cLinked).Value, "")))

            ' The row is read again before every post: a post advances the
            ' due date, clears a one-time override, and can end the schedule.
            Do
                isActive = IsYesOrTrue(.Cells(1, cActive).Value)
                If Not isActive Then Exit Do

                ' The one-time override's date, when one is active, is the
                ' next occurrence.
                hasOverride = IsYesOrTrue(.Cells(1, cOnceActive).Value)
                If hasOverride Then
                    effectiveDueDate = .Cells(1, cOnceDue).Value
                    If Not IsDate(effectiveDueDate) Then
                        ' Override active but no valid date - fall back to NextDueDate
                        effectiveDueDate = .Cells(1, cNextDue).Value
                    End If
                Else
                    effectiveDueDate = .Cells(1, cNextDue).Value
                End If

                If Not IsDate(effectiveDueDate) Then Exit Do
                nextDueDate = CDate(effectiveDueDate)
                If nextDueDate > Date Then Exit Do

                If postedHere >= limitHere Then
                    If balanceDriven Then
                        cappedLines = cappedLines & vbCrLf & payeeName & ": " & postedHere & _
                            " posted; more are still due. Check your statements for this " & _
                            "account, then post the rest from Schedule & Pay Bills."
                    ElseIf IncludeManualPay Then
                        cappedLines = cappedLines & vbCrLf & payeeName & ": " & postedHere & _
                            " posted; more are still due. Click Post All Due again to post the rest."
                    Else
                        cappedLines = cappedLines & vbCrLf & payeeName & ": " & postedHere & _
                            " posted; more are still due. They post at the next open, or use Post All Due."
                    End If
                    Exit Do
                End If

                seriesBefore = .Cells(1, cNextDue).Value
                postResult = modScheduler.PostSingleScheduled(scheduleID, "", nextDueDate)
                If postResult = "SUCCESS" Then
                    postedCount = postedCount + 1
                    postedHere = postedHere + 1
                    ' What posted, on its own due date: the payee and amount
                    ' the post recorded on the schedule.
                    postedLines = postedLines & vbCrLf & CStr(Nz(.Cells(1, cLastPayee).Value, payeeName)) & _
                        ": " & FormatMoney(CDbl(Nz(.Cells(1, cLastAmt).Value, 0))) & _
                        " on " & FormatDateShort(nextDueDate)
                    ' A loan payment that retired its loan ends the schedule;
                    ' the summary says so under the schedule's payee.
                    payoffNote = modScheduler.TakePayoffNote()
                    If payoffNote <> "" Then
                        payoffLines = payoffLines & vbCrLf & payeeName & ": " & payoffNote
                    End If
                    ' A post that left the series date where it was cannot be
                    ' repeated safely.
                    seriesAfter = .Cells(1, cNextDue).Value
                    If IsDate(seriesBefore) And IsDate(seriesAfter) Then
                        If CDate(seriesAfter) <= CDate(seriesBefore) And _
                           IsYesOrTrue(.Cells(1, cActive).Value) Then
                            Debug.Print "AutoPostDueScheduledTransactions: " & scheduleID & _
                                        " due date did not advance; no further posts this run."
                            Exit Do
                        End If
                    End If
                ElseIf postResult = "ZERO_AMOUNT" Then
                    If balanceDriven Then
                        ' Nothing to pay on the card or line today; the
                        ' occurrence stays due for the user to post or skip.
                        ' A credit is named as a credit, not as 0.00.
                        owedNow = AsMoney(GetAccountBalance(CStr(Nz(.Cells(1, cLinked).Value, ""))))
                        If owedNow < 0 Then
                            nothingLines = nothingLines & vbCrLf & payeeName & _
                                ", balance is a credit of " & FormatMoney(-owedNow) & _
                                " - manually post or skip this scheduled " & _
                                "transaction if an amount is actually due."
                        Else
                            nothingLines = nothingLines & vbCrLf & payeeName & ", balance " & _
                                FormatMoney(owedNow) & " - manually post or skip this scheduled " & _
                                "transaction if an amount is actually due."
                        End If
                    Else
                        ' A typed amount of 0.00: never posted, and left due
                        ' for the user to post with an amount or to skip.
                        nothingLines = nothingLines & vbCrLf & payeeName & _
                            ": its amount is 0.00, so it was not posted. Post it with an " & _
                            "amount, or use Skip This Occurrence, on Schedule & Pay Bills."
                    End If
                    Exit Do
                ElseIf postResult = "ENDED" Then
                    ' A paid-off loan with no payment left on its schedule:
                    ' its scheduled payment was ended, nothing posted.
                    payoffNote = modScheduler.TakePayoffNote()
                    If payoffNote <> "" Then
                        payoffLines = payoffLines & vbCrLf & payeeName & ": " & payoffNote
                    End If
                    Exit Do
                Else
                    Debug.Print "AutoPostDueScheduledTransactions: " & scheduleID & _
                                " post returned " & postResult & "; no further posts this run."
                    Select Case postResult
                        Case "ERROR"
                            Dim postDetail As String
                            postDetail = modScheduler.PostErrorDetail("take")
                            If postDetail <> "" Then
                                failedLines = failedLines & vbCrLf & payeeName & _
                                    ": couldn't be posted because of an unexpected error (" & postDetail & _
                                    "). To try again, double-click it in the Schedule & Pay Bills " & _
                                    "grid and click Save."
                            Else
                                failedLines = failedLines & vbCrLf & payeeName & _
                                    ": couldn't be posted. To post it, double-click it in the " & _
                                    "Schedule & Pay Bills grid and click Save."
                            End If
                        Case "PARTIAL"
                            postDetail = modScheduler.PostErrorDetail("take")
                            If postDetail <> "" Then postDetail = " (" & postDetail & ")"
                            failedLines = failedLines & vbCrLf & payeeName & _
                                ": entered in the register, but an unexpected error" & postDetail & _
                                " stopped the rest of the post. Check the register before posting it again; if " & _
                                "Schedule & Pay Bills still shows it due on " & FormatDateShort(nextDueDate) & _
                                ", use Skip This Occurrence (then Save) instead."
                        Case "NO_ROW"
                            failedLines = failedLines & vbCrLf & payeeName & ": " & _
                                modScheduler.LoanNoRowText(CStr(Nz(.Cells(1, cLinked).Value, "")))
                        Case "CLOSED"
                            Dim closedWhy As String
                            closedWhy = modScheduler.ScheduleAccountProblem(scheduleID)
                            If closedWhy = "" Then closedWhy = "one of its accounts is closed"
                            failedLines = failedLines & vbCrLf & payeeName & _
                                ": couldn't be posted because " & closedWhy & _
                                ". To change its account or delete it, double-click it in the " & _
                                "Schedule & Pay Bills grid."
                    End Select
                    Exit Do
                End If
            Loop
        End With
NextSchedRow:
    Next i

AutoPostCleanup:
    ' Every batch opened since the run began is closed: its own, and any
    ' that a step stopped by an error left open
    If batchOpen Then
        Do While mBatchDepth > entryDepth
            EndBatch
        Loop
    End If
    ' The posting is over; an error in its summary has a handler of its own
    On Error GoTo SummaryFail

    If postedCount > 0 Or nothingLines <> "" Or _
       failedLines <> "" Or payoffLines <> "" Or stoppedEarly Then
        Dim msg As String, titleTxt As String, bodyTxt As String
        Dim msgIcon As VbMsgBoxStyle
        msg = ""
        msgIcon = vbInformation
        If stoppedEarly Then
            msg = "Posting stopped early because of an unexpected error (" & _
                  ErrorDetail(errNum, errDesc) & "), so some due " & _
                  "transactions may not have been posted. The Schedule & Pay Bills grid " & _
                  "shows what is still due." & _
                  vbCrLf & vbCrLf
            msgIcon = vbExclamation
        End If
        If failedLines <> "" Then msgIcon = vbExclamation
        If IncludeManualPay Then
            msg = msg & "Post All Due Summary:" & vbCrLf & vbCrLf
            titleTxt = "Post All Due Complete"
        Else
            msg = msg & "Auto-Post Summary:" & vbCrLf & vbCrLf
            titleTxt = "Auto-Post Complete"
        End If
        msg = msg & "Transactions posted: " & postedCount
        ' Each list starts on a new line, so one blank line sits before it.
        ' The problems come first.
        bodyTxt = ""
        If failedLines <> "" Then bodyTxt = bodyTxt & vbCrLf & failedLines
        If nothingLines <> "" Then bodyTxt = bodyTxt & vbCrLf & nothingLines
        If cappedLines <> "" Then bodyTxt = bodyTxt & vbCrLf & cappedLines
        If payoffLines <> "" Then bodyTxt = bodyTxt & vbCrLf & payoffLines
        ' Then each payment posted, when the whole list fits in the box
        ' (FitPostingSummary keeps a summary to 1,000 characters, with room
        ' for its closing note); otherwise only their number above.
        If postedLines <> "" Then
            If Len(msg) + Len(bodyTxt) + Len(postedLines) + 2 <= 880 Then
                bodyTxt = bodyTxt & vbCrLf & postedLines
            Else
                Debug.Print "AutoPostDueScheduledTransactions: the list of " & postedCount & _
                            " payments posted is too long for the summary; only the count is shown."
            End If
        End If
        MsgBox FitPostingSummary(msg, bodyTxt), msgIcon, titleTxt
    End If
    Exit Sub

AutoPostFail:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "AutoPostDueScheduledTransactions error: " & errNum & " - " & errDesc & _
                "; posting stopped at this schedule"
    stoppedEarly = True
    Resume AutoPostCleanup

SummaryFail:
    ' Only the summary was lost: the posts are written and the batch closed.
    ' Post All Due passes the error on to its own message; at open the step
    ' is named in the message the open ends with.
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "AutoPostDueScheduledTransactions: the posting summary could not be shown: " & _
                errNum & " - " & errDesc
    If IncludeManualPay Then Err.Raise errNum, "AutoPostDueScheduledTransactions", errDesc
    OpenStepReport "note", "AutoPay posting", ErrorDetail(errNum, errDesc)
End Sub

' ------------------------------------------------------------
' FitPostingSummary - the posting summary as it goes in its message box:
' the heading, then the lists, line by line, while they fit (a message box
' shows about 1,024 characters; the summary keeps within 1,000); the lines
' left out are counted at the end.
' ------------------------------------------------------------
Private Function FitPostingSummary(ByVal headTxt As String, ByVal bodyTxt As String) As String
    Const BOX_LIMIT As Long = 1000
    Const TAIL_ROOM As Long = 120
    Dim parts() As String
    Dim k As Long, shown As Long, total As Long, leftOut As Long
    Dim outTxt As String

    If Len(headTxt) + Len(bodyTxt) <= BOX_LIMIT Then
        FitPostingSummary = headTxt & bodyTxt
        Exit Function
    End If

    ' Each list starts with a line break; the first is the break after the
    ' heading, which the loop below adds itself, so the cut summary keeps
    ' the one blank line the whole summary has.
    If Left$(bodyTxt, 2) = vbCrLf Then
        parts = Split(Mid$(bodyTxt, 3), vbCrLf)
    Else
        parts = Split(bodyTxt, vbCrLf)
    End If
    For k = LBound(parts) To UBound(parts)
        If Len(parts(k)) > 0 Then total = total + 1
    Next k

    outTxt = headTxt
    For k = LBound(parts) To UBound(parts)
        If Len(outTxt) + 2 + Len(parts(k)) > BOX_LIMIT - TAIL_ROOM Then Exit For
        outTxt = outTxt & vbCrLf & parts(k)
        If Len(parts(k)) > 0 Then shown = shown + 1
    Next k

    leftOut = total - shown
    If leftOut = 1 Then
        outTxt = outTxt & vbCrLf & vbCrLf & "...and 1 more line. The Schedule & Pay Bills grid " & _
                 "shows what is still due."
    ElseIf leftOut > 1 Then
        outTxt = outTxt & vbCrLf & vbCrLf & "...and " & leftOut & " more lines. The Schedule & " & _
                 "Pay Bills grid shows what is still due."
    End If
    Debug.Print "FitPostingSummary: the summary was " & (Len(headTxt) + Len(bodyTxt)) & _
                " characters; " & leftOut & " line(s) left out of the message box."
    FitPostingSummary = outTxt
End Function

' ------------------------------------------------------------
' CalculateAccountBalances - the two formula columns an account's balance
' comes from (each entry's signed amount, each account's current balance),
' calculated now: posting runs with calculation on manual, so a balance read
' after a post in the same run would otherwise be the one before it.
' ------------------------------------------------------------
Public Sub CalculateAccountBalances()
    Dim tblTrans As ListObject, tblAcct As ListObject
    Set tblTrans = GetTable(TBL_TRANSACTIONS)
    Set tblAcct = GetTable(TBL_ACCOUNTS)
    If Not tblTrans Is Nothing Then
        If Not tblTrans.DataBodyRange Is Nothing Then
            tblTrans.ListColumns("SignedAmount").DataBodyRange.Calculate
        End If
    End If
    If Not tblAcct Is Nothing Then
        If Not tblAcct.DataBodyRange Is Nothing Then
            tblAcct.ListColumns("CurrentBalance").DataBodyRange.Calculate
        End If
    End If
End Sub

' ------------------------------------------------------------
' CalculateCardPaymentFigures - inside a batch calculation is manual, so a
' card payment worked out from the card's balance (its minimum, its
' statement or current balance, the debt plan's payment) would miss an
' entry posted earlier in the same batch. The account balances, each
' card's minimum due and the scheduled transactions' effective amounts
' are calculated here, in that order: each reads the one before it.
' ------------------------------------------------------------
Public Sub CalculateCardPaymentFigures()
    Dim tblCard As ListObject, tblSched As ListObject

    CalculateAccountBalances
    Set tblCard = GetTable(TBL_CC)
    If Not tblCard Is Nothing Then
        If Not tblCard.DataBodyRange Is Nothing Then
            tblCard.ListColumns("MinAmountDue").DataBodyRange.Calculate
        End If
    End If
    Set tblSched = GetTable(TBL_SCHEDULED)
    If Not tblSched Is Nothing Then
        If Not tblSched.DataBodyRange Is Nothing Then
            tblSched.ListColumns("EffectiveAmount").DataBodyRange.Calculate
        End If
    End If
End Sub

' ------------------------------------------------------------
' OpenStepReport - the opening steps that did not complete, kept while
' the workbook opens, for the one message the open ends with.
'   "start" empties the list and starts keeping it (Workbook_Open, first)
'   "note"  adds stepLabel, once, with detail (the step's error) after it in
'           brackets; ignored when no open is running, so the same routines
'           can note a failure on any other path
'   "take"  returns the list, one step per line, and stops keeping it
' ------------------------------------------------------------
Public Function OpenStepReport(ByVal action As String, Optional ByVal stepLabel As String = "", _
                               Optional ByVal detail As String = "") As String
    ' A step is noted once, by its name; detail (the error, as ErrorDetail
    ' gives it) follows the name in brackets. When the list with every
    ' detail would be too long for the open's message box, the names alone
    ' are given.
    Static keeping As Boolean
    Static steps As String
    Static stepNames As String
    OpenStepReport = ""
    Select Case action
        Case "start"
            keeping = True
            steps = ""
            stepNames = ""
        Case "note"
            If keeping And Len(stepLabel) > 0 Then
                If InStr(1, vbLf & stepNames & vbLf, vbLf & stepLabel & vbLf, vbBinaryCompare) = 0 Then
                    If Len(stepNames) > 0 Then
                        stepNames = stepNames & vbLf
                        steps = steps & vbLf
                    End If
                    stepNames = stepNames & stepLabel
                    steps = steps & stepLabel
                    If Len(detail) > 0 Then steps = steps & " (" & detail & ")"
                End If
            End If
        Case "take"
            If Len(steps) > 600 Then
                OpenStepReport = stepNames
            Else
                OpenStepReport = steps
            End If
            keeping = False
            steps = ""
            stepNames = ""
    End Select
End Function

' ------------------------------------------------------------
' DeleteTableRowsInBlocks - removes the flagged rows of a table. Walks
' from the bottom so the row numbers still to be visited never move, and
' removes the rows with one Range.Delete per block of up to 200 areas
' instead of one ListRows.Delete per row: per-row deletion re-validates
' the table and its calculated columns on every call. Flags are indexed
' by ListRow number (1-based). Returns the number of rows removed.
' ------------------------------------------------------------
Public Function DeleteTableRowsInBlocks(tbl As ListObject, doomed() As Boolean) As Long
    Const MAX_BLOCK_AREAS As Long = 200
    Dim lastIdx As Long
    Dim blockRange As Range
    Dim deleteCount As Long
    Dim i As Long

    DeleteTableRowsInBlocks = 0
    If tbl Is Nothing Then Exit Function

    lastIdx = UBound(doomed)
    If lastIdx > tbl.ListRows.count Then lastIdx = tbl.ListRows.count

    deleteCount = 0
    For i = lastIdx To LBound(doomed) Step -1
        If doomed(i) Then
            If blockRange Is Nothing Then
                Set blockRange = tbl.ListRows(i).Range
            Else
                Set blockRange = Union(blockRange, tbl.ListRows(i).Range)
            End If
            deleteCount = deleteCount + 1
            If blockRange.Areas.count >= MAX_BLOCK_AREAS Then
                blockRange.Delete xlShiftUp
                Set blockRange = Nothing
            End If
        End If
    Next i
    If Not blockRange Is Nothing Then blockRange.Delete xlShiftUp

    Debug.Print "DeleteTableRowsInBlocks: " & tbl.Name & " - removed " & deleteCount & " row(s)"
    DeleteTableRowsInBlocks = deleteCount
End Function

' ------------------------------------------------------------
' PayeeMemoryMap - every payee of the Payee List, with the category name
' the workbook last used for that payee (the register's most recent
' charge or credit, else the payee's active schedule, else the payee
' archive), or an empty string when nothing is remembered. Read from the
' memory column on the lists sheet, which spills beside the Payee List
' in the list's order: Payee_ListAnchor names the list's first cell and
' Payee_LastCategory names the column's first cell. Keys compare without
' regard to case. The map is empty when either name is missing.
' ------------------------------------------------------------
Public Function PayeeMemoryMap() As Object
    Dim result As Object
    Set result = CreateObject("Scripting.Dictionary")
    result.CompareMode = vbTextCompare
    Set PayeeMemoryMap = result

    Dim listAnchor As Range, memAnchor As Range
    Set listAnchor = NamedRangeOrNothing("Payee_ListAnchor")
    If listAnchor Is Nothing Then
        Debug.Print "PayeeMemoryMap: Payee_ListAnchor is not defined; no payee memory."
        Exit Function
    End If
    Set memAnchor = NamedRangeOrNothing("Payee_LastCategory")
    If memAnchor Is Nothing Then
        Debug.Print "PayeeMemoryMap: Payee_LastCategory is not defined; no payee memory."
        Exit Function
    End If

    ' A formula state that cannot be read (a blocked spill, a reference
    ' error) means no memory, never a failure of the caller.
    If isError(listAnchor.Value) Then
        Debug.Print "PayeeMemoryMap: the Payee List shows an error value; no payee memory."
        Exit Function
    End If
    If isError(memAnchor.Value) Then
        Debug.Print "PayeeMemoryMap: the memory column shows an error value; no payee memory."
        Exit Function
    End If

    Dim listCount As Long, memCount As Long
    listCount = SpillRowCount(listAnchor)
    memCount = SpillRowCount(memAnchor)
    If memCount <> listCount Then
        Debug.Print "PayeeMemoryMap: the Payee List spills " & listCount & _
                    " rows and the memory column " & memCount & "; the shorter is used."
        If memCount < listCount Then listCount = memCount
    End If
    If listCount < 1 Then Exit Function

    Dim payeeNames As Variant, memCats As Variant
    payeeNames = listAnchor.Resize(listCount, 1).Value
    memCats = memAnchor.Resize(listCount, 1).Value

    Dim i As Long, payeeName As String, catName As String
    If listCount = 1 Then
        ' A one-cell read returns a scalar, not an array.
        payeeName = CellTextOrEmpty(payeeNames)
        catName = CellTextOrEmpty(memCats)
        If payeeName <> "" Then result(payeeName) = catName
        Exit Function
    End If
    For i = 1 To listCount
        payeeName = CellTextOrEmpty(payeeNames(i, 1))
        catName = CellTextOrEmpty(memCats(i, 1))
        If payeeName <> "" Then
            If Not result.Exists(payeeName) Then result.Add payeeName, catName
        End If
    Next i
End Function

' ------------------------------------------------------------
' CellTextOrEmpty - a cell value as trimmed text; an error value or an
' empty cell gives an empty string.
' ------------------------------------------------------------
Private Function CellTextOrEmpty(ByVal cellValue As Variant) As String
    CellTextOrEmpty = ""
    If isError(cellValue) Then Exit Function
    CellTextOrEmpty = Trim(CStr(Nz(cellValue, "")))
End Function

' ------------------------------------------------------------
' SpillRowCount - how many rows a dynamic-array formula spills from its
' first cell; 1 when the cell holds a single value or an error (a
' formula that returns one value does not spill).
' ------------------------------------------------------------
Private Function SpillRowCount(anchor As Range) As Long
    Dim spillRows As Variant
    SpillRowCount = 1
    On Error Resume Next
    spillRows = anchor.Worksheet.Evaluate("ROWS(" & anchor.Address(False, False) & "#)")
    On Error GoTo 0
    If IsEmpty(spillRows) Then Exit Function
    If isError(spillRows) Then Exit Function
    If IsNumeric(spillRows) Then
        If CLng(spillRows) > 0 Then SpillRowCount = CLng(spillRows)
    End If
End Function

' ------------------------------------------------------------
' PayeeMemoryCategory - the category name the workbook last used with a
' payee (PayeeMemoryMap), or an empty string.
' ------------------------------------------------------------
Public Function PayeeMemoryCategory(ByVal payeeName As String) As String
    PayeeMemoryCategory = ""
    payeeName = Trim(payeeName)
    If payeeName = "" Then Exit Function
    Dim memMap As Object
    Set memMap = PayeeMemoryMap()
    If memMap.Exists(payeeName) Then PayeeMemoryCategory = CStr(memMap(payeeName))
End Function

' ------------------------------------------------------------
' PayeeMemoryApply - fills a form's Category field from payee memory and
' remembers what it filled, so a later payee change replaces a suggestion
' but never a category the user chose. categoryCellName is the field's
' defined name (the field may be a merged cell).
'   action "Fill"   : when the field is empty, or still holds the last
'                     suggestion, write the suggestion (an empty
'                     suggestion clears a stale one) and remember it.
'                     The sheet is unprotected for the write.
'   action "Track"  : remember the field's current content as a
'                     suggestion (an import row's category came from
'                     memory), without writing.
'   action "Forget" : the field now holds a loaded or cleared value, which
'                     a later payee change must not replace.
' Returns True when the field was written.
' ------------------------------------------------------------
Public Function PayeeMemoryApply(ws As Worksheet, ByVal categoryCellName As String, _
                                 ByVal action As String, _
                                 Optional ByVal suggestion As String = "") As Boolean
    Static tracked As Object   ' category field name -> the suggestion it holds
    If tracked Is Nothing Then
        Set tracked = CreateObject("Scripting.Dictionary")
        tracked.CompareMode = vbTextCompare
    End If
    PayeeMemoryApply = False
    suggestion = Trim(suggestion)

    Select Case action
        Case "Forget"
            If tracked.Exists(categoryCellName) Then tracked.Remove categoryCellName
            Exit Function
        Case "Track"
            If suggestion = "" Then
                If tracked.Exists(categoryCellName) Then tracked.Remove categoryCellName
            Else
                tracked(categoryCellName) = suggestion
            End If
            Exit Function
        Case "Fill"
            ' handled below
        Case Else
            Debug.Print "PayeeMemoryApply: unknown action '" & action & "'; nothing done."
            Exit Function
    End Select

    Dim fieldCell As Range
    Set fieldCell = NamedRangeOrNothing(categoryCellName)
    If fieldCell Is Nothing Then
        Debug.Print "PayeeMemoryApply: " & categoryCellName & " is not defined; nothing filled."
        Exit Function
    End If
    Set fieldCell = fieldCell.MergeArea.Cells(1, 1)

    Dim currentText As String, lastSuggestion As String
    currentText = Trim(CStr(Nz(fieldCell.Value, "")))
    lastSuggestion = ""
    If tracked.Exists(categoryCellName) Then lastSuggestion = CStr(tracked(categoryCellName))

    ' A category the user chose (or one the loader placed) is kept.
    If currentText <> "" Then
        If StrComp(currentText, lastSuggestion, vbTextCompare) <> 0 Then Exit Function
    End If

    If StrComp(currentText, suggestion, vbTextCompare) <> 0 Then
        Dim wasProtected As Boolean
        wasProtected = ws.ProtectContents
        If wasProtected Then UnprotectSheet ws
        fieldCell.Value = suggestion
        If wasProtected Then ReprotectSheet ws
        PayeeMemoryApply = True
    End If

    If suggestion = "" Then
        If tracked.Exists(categoryCellName) Then tracked.Remove categoryCellName
    Else
        tracked(categoryCellName) = suggestion
    End If
End Function

' ------------------------------------------------------------
' LoanAnnualRate - a loan or HELOC's annual interest rate from its loan
' row, as a fraction (0.07 for 7%); 0 when the account has no loan row.
' ------------------------------------------------------------
Public Function LoanAnnualRate(ByVal accountID As String) As Double
    LoanAnnualRate = 0
    If accountID = "" Then Exit Function
    Dim tbl As ListObject
    Set tbl = GetTable(TBL_LOAN)
    If tbl Is Nothing Then
        Debug.Print "LoanAnnualRate: the loan table was not found; rate 0."
        Exit Function
    End If
    Dim i As Long, cAcct As Long, cRate As Long
    cAcct = tbl.ListColumns("AccountID").Index
    cRate = tbl.ListColumns("InterestRate").Index
    For i = 1 To tbl.ListRows.count
        If CStr(Nz(tbl.ListRows(i).Range.Cells(1, cAcct).Value, "")) = accountID Then
            LoanAnnualRate = CDbl(Nz(tbl.ListRows(i).Range.Cells(1, cRate).Value, 0))
            Exit Function
        End If
    Next i
    Debug.Print "LoanAnnualRate: no loan row for " & accountID & "; rate 0."
End Function

' ------------------------------------------------------------
' AutoPostCatchUpLimit - the most occurrences one schedule posts
' in one run of AutoPostDueScheduledTransactions (CatchUpLimitFor
' gives each schedule's own limit).
' ------------------------------------------------------------
Public Function AutoPostCatchUpLimit() As Long
    AutoPostCatchUpLimit = 12
End Function

' ------------------------------------------------------------
' IsBalanceDrivenSchedule - True for a schedule whose amount is
' worked out from the paid account's balance at post time: a
' credit card payment, or a HELOC payment while the line is in its
' draw period (interest on the drawn balance). Reads the schedule's
' stored DebtPaymentType vocabulary ("Credit Card", "HELOC",
' "Amortization Schedule") and the HELOC's phase from its loan row.
' ------------------------------------------------------------
Public Function IsBalanceDrivenSchedule(ByVal debtType As String, ByVal linkedID As String) As Boolean
    Dim tbl As ListObject
    Dim i As Long, cAcct As Long, cPhase As Long

    IsBalanceDrivenSchedule = False
    If debtType = "Credit Card" Then
        IsBalanceDrivenSchedule = True
        Exit Function
    End If
    If debtType <> "HELOC" Then Exit Function

    ' A HELOC is balance-driven unless its loan row says Repayment.
    IsBalanceDrivenSchedule = True
    Set tbl = GetTable(TBL_LOAN)
    If tbl Is Nothing Or Len(linkedID) = 0 Then Exit Function
    cAcct = tbl.ListColumns("AccountID").Index
    cPhase = tbl.ListColumns("HELOCPhase").Index
    For i = 1 To tbl.ListRows.count
        If CStr(Nz(tbl.ListRows(i).Range.Cells(1, cAcct).Value, "")) = linkedID Then
            If CStr(Nz(tbl.ListRows(i).Range.Cells(1, cPhase).Value, "")) = "Repayment" Then
                IsBalanceDrivenSchedule = False
            End If
            Exit Function
        End If
    Next i
End Function

' ------------------------------------------------------------
' CatchUpLimitFor - how many due occurrences of one schedule a
' single run of AutoPostDueScheduledTransactions posts: one for a
' balance-driven payment (IsBalanceDrivenSchedule), one for an Only
' Once schedule, otherwise AutoPostCatchUpLimit. The long-gap count
' at open and the cash-flow forecast's missed occurrences use the
' same number.
' ------------------------------------------------------------
Public Function CatchUpLimitFor(ByVal frequency As String, ByVal debtType As String, _
                                ByVal linkedID As String) As Long
    If FrequencyStepKind(frequency) = "Once" Then
        CatchUpLimitFor = 1
    ElseIf IsBalanceDrivenSchedule(debtType, linkedID) Then
        CatchUpLimitFor = 1
    Else
        CatchUpLimitFor = AutoPostCatchUpLimit()
    End If
End Function

' ------------------------------------------------------------
' ConfirmOpenAutomation - called by Workbook_Open before the
' date-driven steps (the HELOC switch from its draw period to its
' repayment period, and AutoPay posting). Guards them against a
' wrong computer date, using the date stored in the named cell
' Config_LastOpenDate:
'   - the computer's date is earlier than the stored date: asks
'     whether today's date is right;
'   - more than the long-gap limit of days has passed and an
'     AutoPay occurrence or a HELOC switch is due: asks before
'     anything posts or switches.
' Returns True when the steps should run. The stored date is set
' to today whenever they run after these checks; it is left alone
' when the answer is No, so the question comes back at the next
' open. With the name missing, or on an unexpected error, the steps
' run as they did before these checks existed, the stored date is
' not changed, and the skip is logged.
' ------------------------------------------------------------
Public Function ConfirmOpenAutomation() As Boolean
    Const NR_LAST_OPEN As String = "Config_LastOpenDate"
    Const LONG_GAP_DAYS As Long = 45

    Dim cell As Range
    Dim lastVal As Variant
    Dim todayD As Date, lastD As Date
    Dim fileName As String, msg As String
    Dim dueCount As Long, helocCount As Long, gapDays As Long

    ConfirmOpenAutomation = True
    On Error GoTo ConfirmFail

    fileName = ThisWorkbook.Name
    todayD = Date

    Set cell = NamedCellOrNothing(NR_LAST_OPEN)
    If cell Is Nothing Then
        Debug.Print "ConfirmOpenAutomation: " & NR_LAST_OPEN & " is not defined; date checks skipped."
        Exit Function
    End If

    lastVal = cell.Value
    If Not IsDate(lastVal) Then
        ' First open of this copy: nothing to compare with yet.
        StoreLastOpenDate cell, todayD
        Exit Function
    End If
    lastD = DateValue(CDate(lastVal))

    ' ---- The computer's date is earlier than the last open ----
    If todayD < lastD Then
        msg = "Your computer's date (" & FormatDateShort(todayD) & _
              ") is earlier than the last time " & fileName & " was opened (" & _
              FormatDateShort(lastD) & ")." & vbCrLf & vbCrLf & _
              "If your computer's date is correct, choose Yes and automatic posting " & _
              "continues from today." & vbCrLf & _
              "Choose No to skip automatic posting this time."
        If MsgBox(msg, vbYesNo + vbExclamation + vbDefaultButton2, _
                  "Summetry - Computer Date") = vbYes Then
            StoreLastOpenDate cell, todayD
        Else
            Debug.Print "ConfirmOpenAutomation: computer date earlier than the last open; " & _
                        "date-driven steps skipped at the user's answer."
            ConfirmOpenAutomation = False
        End If
        Exit Function
    End If

    ' ---- A long gap with something due ----
    gapDays = CLng(todayD - lastD)
    If gapDays > LONG_GAP_DAYS Then
        dueCount = CountDueAutoPayOccurrences(todayD)
        helocCount = CountPendingHELOCSwitches(todayD)
        If dueCount > 0 Or helocCount > 0 Then
            msg = fileName & " was last opened on " & FormatDateShort(lastD) & ", " & _
                  gapDays & " days ago. Since then, " & LongGapDueText(dueCount, helocCount) & _
                  "." & vbCrLf & vbCrLf & LongGapYesText(dueCount, helocCount) & vbCrLf
            If dueCount > 0 Then
                msg = msg & "No: post nothing this time; "
            Else
                msg = msg & "No: change nothing this time; "
            End If
            msg = msg & "you'll be asked again the next time you open the workbook. " & _
                  "Choose No if your computer's date is wrong."
            If MsgBox(msg, vbYesNo + vbQuestion + vbDefaultButton2, _
                      "Summetry - Automatic Posting") = vbYes Then
                StoreLastOpenDate cell, todayD
            Else
                Debug.Print "ConfirmOpenAutomation: " & gapDays & " days since the last open; " & _
                            "date-driven steps skipped at the user's answer."
                ConfirmOpenAutomation = False
            End If
            Exit Function
        End If
    End If

    StoreLastOpenDate cell, todayD
    Exit Function

ConfirmFail:
    Debug.Print "ConfirmOpenAutomation error " & Err.Number & " - " & Err.description & _
                "; the date-driven steps run without the date checks."
    ConfirmOpenAutomation = True
End Function

' The "Since then, ..." part of the long-gap question.
Private Function LongGapDueText(ByVal dueCount As Long, ByVal helocCount As Long) As String
    Dim dueText As String, helocText As String
    If dueCount = 1 Then
        dueText = "1 AutoPay transaction has come due"
    ElseIf dueCount > 1 Then
        dueText = dueCount & " AutoPay transactions have come due"
    End If
    If helocCount = 1 Then
        helocText = "1 home equity line has reached the end of its draw period"
    ElseIf helocCount > 1 Then
        helocText = helocCount & " home equity lines have reached the end of their draw periods"
    End If
    If Len(dueText) > 0 And Len(helocText) > 0 Then
        LongGapDueText = dueText & " and " & helocText
    Else
        LongGapDueText = dueText & helocText
    End If
End Function

' The "Yes: ..." line of the long-gap question.
Private Function LongGapYesText(ByVal dueCount As Long, ByVal helocCount As Long) As String
    If dueCount > 0 And helocCount = 0 Then
        LongGapYesText = "Yes: post them now, each on its own due date."
    ElseIf dueCount > 0 And helocCount = 1 Then
        LongGapYesText = "Yes: post them now, each on its own due date, and start the " & _
                         "repayment period."
    ElseIf dueCount > 0 Then
        LongGapYesText = "Yes: post them now, each on its own due date, and start the " & _
                         "repayment periods."
    ElseIf helocCount = 1 Then
        LongGapYesText = "Yes: start its repayment period now."
    Else
        LongGapYesText = "Yes: start their repayment periods now."
    End If
End Function

' ------------------------------------------------------------
' CountDueAutoPayOccurrences - how many AutoPay occurrences have
' come due by todayD across all active schedules, counting each
' schedule the way AutoPostDueScheduledTransactions posts it: up to
' CatchUpLimitFor; the one-time override's date first when one is
' active, then the series dates.
' ------------------------------------------------------------
Private Function CountDueAutoPayOccurrences(ByVal todayD As Date) As Long
    Dim tbl As ListObject
    Dim i As Long, n As Long, total As Long
    Dim cSID As Long, cActive As Long, cAutoPay As Long, cNextDue As Long
    Dim cOnceActive As Long, cOnceDue As Long, cFreq As Long, cAnchor As Long
    Dim cDebtType As Long, cLinked As Long, limitHere As Long
    Dim seriesVal As Variant, onceVal As Variant
    Dim firstD As Date, prevD As Date, nextD As Date
    Dim freq As String
    Dim anchorN As Long

    Set tbl = GetTable(TBL_SCHEDULED)
    If tbl Is Nothing Then Exit Function

    cSID = tbl.ListColumns("ScheduleID").Index
    cActive = tbl.ListColumns("IsActive").Index
    cAutoPay = tbl.ListColumns("IsAutoPay").Index
    cNextDue = tbl.ListColumns("NextDueDate").Index
    cOnceActive = tbl.ListColumns("NextOnceActive").Index
    cOnceDue = tbl.ListColumns("NextOnceDueDate").Index
    cFreq = tbl.ListColumns("Frequency").Index
    cDebtType = tbl.ListColumns("DebtPaymentType").Index
    cLinked = tbl.ListColumns("LinkedDebtAccountID").Index
    cAnchor = tbl.ListColumns("AnchorDay").Index

    For i = 1 To tbl.ListRows.count
        With tbl.ListRows(i).Range
            n = 0
            If Len(CStr(Nz(.Cells(1, cSID).Value, ""))) > 0 Then
                If IsYesOrTrue(.Cells(1, cActive).Value) And IsYesOrTrue(.Cells(1, cAutoPay).Value) Then
                    seriesVal = .Cells(1, cNextDue).Value
                    If IsDate(seriesVal) Then
                        firstD = CDate(seriesVal)
                        If IsYesOrTrue(.Cells(1, cOnceActive).Value) Then
                            onceVal = .Cells(1, cOnceDue).Value
                            If IsDate(onceVal) Then firstD = CDate(onceVal)
                        End If
                        If firstD <= todayD Then
                            n = 1
                            freq = CStr(Nz(.Cells(1, cFreq).Value, ""))
                            limitHere = CatchUpLimitFor(freq, CStr(Nz(.Cells(1, cDebtType).Value, "")), _
                                                        CStr(Nz(.Cells(1, cLinked).Value, "")))
                            If FrequencyStepKind(freq) <> "Once" Then
                                anchorN = AnchorDayFrom(.Cells(1, cAnchor).Value, seriesVal)
                                nextD = CDate(seriesVal)
                                Do While n < limitHere
                                    prevD = nextD
                                    nextD = CalculateNextDueDate(prevD, freq, anchorN)
                                    If nextD <= prevD Or nextD > todayD Then Exit Do
                                    n = n + 1
                                Loop
                            End If
                        End If
                    End If
                End If
            End If
            total = total + n
        End With
    Next i

    CountDueAutoPayOccurrences = total
End Function

' ------------------------------------------------------------
' CountPendingHELOCSwitches - HELOCs still in their draw period
' whose draw-period end date is on or before todayD; the same
' test modLoanWizard.CheckHELOCTransitions applies.
' ------------------------------------------------------------
Private Function CountPendingHELOCSwitches(ByVal todayD As Date) As Long
    Dim tbl As ListObject
    Dim i As Long, total As Long
    Dim cType As Long, cPhase As Long, cDrawEnd As Long
    Dim drawEnd As Variant

    Set tbl = GetTable(TBL_LOAN)
    If tbl Is Nothing Then Exit Function

    cType = tbl.ListColumns("LoanType").Index
    cPhase = tbl.ListColumns("HELOCPhase").Index
    cDrawEnd = tbl.ListColumns("DrawPeriodEndDate").Index

    For i = 1 To tbl.ListRows.count
        With tbl.ListRows(i).Range
            If UCase$(Trim$(CStr(Nz(.Cells(1, cType).Value, "")))) = "HELOC" Then
                If CStr(Nz(.Cells(1, cPhase).Value, "")) = "Draw" Then
                    drawEnd = .Cells(1, cDrawEnd).Value
                    If IsDate(drawEnd) Then
                        If todayD >= CDate(drawEnd) Then total = total + 1
                    End If
                End If
            End If
        End With
    Next i

    CountPendingHELOCSwitches = total
End Function

' ------------------------------------------------------------
' StoreLastOpenDate - writes the date to the stored last-open
' cell; no write when it already holds that date.
' ------------------------------------------------------------
Private Sub StoreLastOpenDate(cell As Range, ByVal newDate As Date)
    If IsDate(cell.Value) Then
        If DateValue(CDate(cell.Value)) = newDate Then Exit Sub
    End If
    UnprotectSheet cell.Worksheet
    On Error Resume Next
    Err.Clear
    cell.Value = newDate
    If Err.Number <> 0 Then
        Debug.Print "StoreLastOpenDate: write failed - " & Err.description
        Err.Clear
    End If
    On Error GoTo 0
    ReprotectSheet cell.Worksheet
End Sub

' ------------------------------------------------------------
' NamedCellOrNothing - the top-left cell (merge anchor) of a
' defined name, found by asking the workbook's name list; Nothing
' when no such name exists or it does not refer to a cell. Used by
' ConfirmOpenAutomation and the build reports' blank-field check.
' ------------------------------------------------------------
Public Function NamedCellOrNothing(ByVal rangeName As String) As Range
    Dim rng As Range

    Set rng = NamedRangeOrNothing(rangeName)
    If Not rng Is Nothing Then
        Set rng = rng.Cells(1, 1)
        If rng.MergeCells Then Set rng = rng.MergeArea.Cells(1, 1)
    End If
    Set NamedCellOrNothing = rng
End Function

' ------------------------------------------------------------
' NamedRangeOrNothing - the range a workbook- or sheet-level name
' refers to, or Nothing when no such name refers to cells. The
' name list is asked; nothing is decided by trapping a failed use.
' ------------------------------------------------------------
Public Function NamedRangeOrNothing(ByVal rangeName As String) As Range
    Dim nm As Object
    Dim rng As Range
    Dim nmText As String

    For Each nm In ThisWorkbook.names
        nmText = CStr(nm.Name)
        If StrComp(nmText, rangeName, vbTextCompare) = 0 Or _
           StrComp(Right$(nmText, Len(rangeName) + 1), "!" & rangeName, vbTextCompare) = 0 Then
            On Error Resume Next
            Err.Clear
            Set rng = nm.RefersToRange
            If Err.Number <> 0 Then
                Debug.Print "NamedRangeOrNothing: " & nmText & " does not refer to cells."
                Set rng = Nothing
            End If
            Err.Clear
            On Error GoTo 0
            If Not rng Is Nothing Then Exit For
        End If
    Next nm
    Set NamedRangeOrNothing = rng
End Function

Public Function PostTransferFromSchedule(tblTrans As ListObject, postDate As Date, _
                                          sourceAccountID As String, destAccountID As String, _
                                          amount As Double, memo As String, markReconciled As Boolean) As String
    Dim sourceTransID As String, destTransID As String
    Dim sourceRow As ListRow, destRow As ListRow
    Dim sourceAccountName As String, destAccountName As String
    Dim idNum As Long

    sourceAccountName = GetAccountName(sourceAccountID)
    destAccountName = GetAccountName(destAccountID)

    sourceTransID = GetNextTransactionID()
    idNum = CLng(Replace(sourceTransID, "TXN-", "")) + 1
    destTransID = "TXN-" & Format(idNum, "000000")
    NoteIDIssued "TXN-", idNum

    Set sourceRow = tblTrans.ListRows.Add
    With sourceRow.Range
        .Cells(1, tblTrans.ListColumns("TransID").Index).Value = sourceTransID
        .Cells(1, tblTrans.ListColumns("ParentTransID").Index).Value = ""
        .Cells(1, tblTrans.ListColumns("TransDate").Index).Value = postDate
        .Cells(1, tblTrans.ListColumns("AccountID").Index).Value = sourceAccountID
        .Cells(1, tblTrans.ListColumns("PayeeName").Index).Value = destAccountName
        .Cells(1, tblTrans.ListColumns("Amount").Index).Value = AsMoney(amount)
        .Cells(1, tblTrans.ListColumns("TransType").Index).Value = "TransferOut"
        .Cells(1, tblTrans.ListColumns("CategoryID").Index).Value = ""
        .Cells(1, tblTrans.ListColumns("LinkedTransID").Index).Value = destTransID
        .Cells(1, tblTrans.ListColumns("CheckNumber").Index).Value = ""
        .Cells(1, tblTrans.ListColumns("Memo").Index).Value = memo
        .Cells(1, tblTrans.ListColumns("IsReconciled").Index).Value = False
        .Cells(1, tblTrans.ListColumns("ReconciledDate").Index).Value = ""
        .Cells(1, tblTrans.ListColumns("IsSplitParent").Index).Value = False
        .Cells(1, tblTrans.ListColumns("SplitTotal").Index).Value = ""
    End With

    Set destRow = tblTrans.ListRows.Add
    With destRow.Range
        .Cells(1, tblTrans.ListColumns("TransID").Index).Value = destTransID
        .Cells(1, tblTrans.ListColumns("ParentTransID").Index).Value = ""
        .Cells(1, tblTrans.ListColumns("TransDate").Index).Value = postDate
        .Cells(1, tblTrans.ListColumns("AccountID").Index).Value = destAccountID
        .Cells(1, tblTrans.ListColumns("PayeeName").Index).Value = "<Transfer From: " & sourceAccountName & ">"
        .Cells(1, tblTrans.ListColumns("Amount").Index).Value = AsMoney(amount)
        .Cells(1, tblTrans.ListColumns("TransType").Index).Value = "TransferIn"
        .Cells(1, tblTrans.ListColumns("CategoryID").Index).Value = ""
        .Cells(1, tblTrans.ListColumns("LinkedTransID").Index).Value = sourceTransID
        .Cells(1, tblTrans.ListColumns("CheckNumber").Index).Value = ""
        .Cells(1, tblTrans.ListColumns("Memo").Index).Value = memo
        .Cells(1, tblTrans.ListColumns("IsReconciled").Index).Value = False
        .Cells(1, tblTrans.ListColumns("ReconciledDate").Index).Value = ""
        .Cells(1, tblTrans.ListColumns("IsSplitParent").Index).Value = False
        .Cells(1, tblTrans.ListColumns("SplitTotal").Index).Value = ""
    End With

    PostTransferFromSchedule = sourceTransID
End Function

' ============================================================
' SECTION 11: MONTHLY EQUIVALENT HELPER
' ============================================================
' Replaces the deleted MonthlyEquivalent formula column on
' tbl_ScheduledTrans. Used by modDebtPlan.

Public Function GetMonthlyEquivalent(schedRow As ListRow, tbl As ListObject) As Double
    ' The monthly equivalent of a scheduled amount: the amount times its
    ' payments per year (FrequencyRule), divided by 12. An Only Once
    ' schedule has no monthly equivalent.
    Dim effectiveAmt As Double
    Dim frequency As String
    Dim useDebt As Boolean
    Dim debtAmt As Variant
    Dim stepKind As String, stepCount As Long, perYear As Double

    On Error Resume Next

    ' Calculate effective amount (same logic as the EffectiveAmount formula column)
    useDebt = IsYesOrTrue(schedRow.Range.Cells(1, tbl.ListColumns("UseDebtPlanAmount").Index).Value)
    If useDebt Then
        debtAmt = schedRow.Range.Cells(1, tbl.ListColumns("DebtPaymentAmount").Index).Value
        If IsEmpty(debtAmt) Or CStr(debtAmt) = "" Then
            effectiveAmt = CDbl(Nz(schedRow.Range.Cells(1, tbl.ListColumns("Amount").Index).Value, 0))
        Else
            effectiveAmt = CDbl(debtAmt)
        End If
    Else
        effectiveAmt = CDbl(Nz(schedRow.Range.Cells(1, tbl.ListColumns("Amount").Index).Value, 0))
    End If

    If effectiveAmt = 0 Then GetMonthlyEquivalent = 0: Exit Function

    frequency = CStr(Nz(schedRow.Range.Cells(1, tbl.ListColumns("Frequency").Index).Value, "Monthly"))
    FrequencyRule frequency, stepKind, stepCount, perYear

    On Error GoTo 0
    GetMonthlyEquivalent = effectiveAmt * perYear / 12
End Function

Public Sub UnprotectSheet(ws As Worksheet)
    If ws Is Nothing Then Exit Sub
    If ws.ProtectContents Then
        On Error Resume Next
        ws.Unprotect Password:=""
        On Error GoTo 0
    End If
End Sub

Public Sub ReprotectSheet(ws As Worksheet)
    If ws Is Nothing Then Exit Sub
    On Error Resume Next
    ws.Protect UserInterfaceOnly:=True

    ' Non-grid sheets: Tab navigates unlocked input cells only.
    ' Also forces double-click to ignore locked cells, preventing
    ' spill-formula precedent-jumps to source tables.
    Select Case ws.Name
        Case SH_DASHBOARD, SH_SETTINGS, SH_CATEGORY_MANAGER, SH_LOAN_WIZARD, _
             SH_REPORTS, SH_REPORT_NET_WORTH, SH_REPORT_ACCTS, _
             SH_REPORT_TRANS, SH_REPORT_TAX_TRANS, SH_REPORT_SPEND_BUDGET, _
             SH_REPORT_INC_SPEND, SH_REPORT_DEBT, SH_REPORT_AMORT
            ws.EnableSelection = xlUnlockedCells
        Case Else
            ' Grid sheets need locked cell selection for double-click
            ws.EnableSelection = xlNoRestrictions
    End Select
    On Error GoTo 0
End Sub

' ------------------------------------------------------------
' Workbook STRUCTURE protection (blank password by design -
' one-click removable via Review > Protect Workbook; exists to
' stop accidental tab renames/moves/deletes, not as security).
' Structure protection blocks VBA sheet Visibility writes and
' Worksheets.Add, so all such code routes through these
' helpers. Defensive On Error.
' ------------------------------------------------------------
Public Sub LockWorkbookStructure()
    On Error Resume Next
    If Not ThisWorkbook.ProtectStructure Then
        ThisWorkbook.Protect Password:="", Structure:=True
    End If
    On Error GoTo 0
End Sub

Public Sub UnlockWorkbookStructure()
    On Error Resume Next
    If ThisWorkbook.ProtectStructure Then
        ThisWorkbook.Unprotect Password:=""
    End If
    On Error GoTo 0
End Sub

' ------------------------------------------------------------
' ShowPasswordProblems - run once, at the end of the open. A password put
' on a sheet with Review > Protect Sheet keeps the macros from writing to
' that sheet, and one put on the structure with Review > Protect Workbook
' keeps them from showing and hiding sheets; each is told in one box,
' which ends with the way to keep others out that leaves the macros
' working. A sheet the open could not protect for the macros (protected,
' but not for the user interface only) is tried with the blank password:
' when that fails the sheet has a password, and when it works the sheet
' is protected again as usual. The structure is tried the same way.
' ------------------------------------------------------------
Public Sub ShowPasswordProblems()
    Const KEEP_OUT As String = "To keep others out of your workbook, give the file a " & _
        "password instead (File > Info > Protect Workbook > Encrypt with Password)."
    Dim ws As Worksheet
    Dim lockedNames As Collection
    Dim nameText As String
    Dim i As Long
    Dim refused As Boolean
    Dim stepName As String
    Dim errNum As Long, errDesc As String

    On Error GoTo CheckFail
    stepName = "check the sheets"
    Set lockedNames = New Collection
    For Each ws In ThisWorkbook.Worksheets
        If ws.ProtectContents Then
            If Not ws.ProtectionMode Then
                On Error Resume Next
                Err.Clear
                ws.Unprotect Password:=""
                refused = (Err.Number <> 0)
                On Error GoTo CheckFail
                If refused Then
                    lockedNames.Add ws.Name
                Else
                    Debug.Print "ShowPasswordProblems: " & ws.Name & " was not protected for the macros; protected again."
                    ReprotectSheet ws
                End If
            End If
        End If
    Next ws

    stepName = "tell about the sheets"
    If lockedNames.count = 1 Then
        MsgBox "The " & lockedNames(1) & " sheet has a password, so " & ThisWorkbook.Name & _
               " can't update it and its buttons won't work. Remove the password on that " & _
               "sheet: Review > Unprotect Sheet. " & KEEP_OUT, vbExclamation, "Summetry"
    ElseIf lockedNames.count > 1 Then
        nameText = lockedNames(1)
        For i = 2 To lockedNames.count
            If i = lockedNames.count Then
                nameText = nameText & " and " & lockedNames(i)
            Else
                nameText = nameText & ", " & lockedNames(i)
            End If
        Next i
        MsgBox "The " & nameText & " sheets have a password, so " & ThisWorkbook.Name & _
               " can't update them and their buttons won't work. Remove the password on each " & _
               "of those sheets: Review > Unprotect Sheet. " & KEEP_OUT, vbExclamation, "Summetry"
    End If

    stepName = "check the structure"
    If ThisWorkbook.ProtectStructure Then
        On Error Resume Next
        Err.Clear
        ThisWorkbook.Unprotect Password:=""
        refused = (Err.Number <> 0)
        On Error GoTo CheckFail
        If refused Then
            stepName = "tell about the structure"
            MsgBox "This workbook's structure has a password, so " & ThisWorkbook.Name & _
                   " can't show or hide its sheets. Remove the password: Review > Protect " & _
                   "Workbook. " & KEEP_OUT, vbExclamation, "Summetry"
        Else
            LockWorkbookStructure
        End If
    End If
    Exit Sub

CheckFail:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "ShowPasswordProblems: could not " & stepName & " - " & errNum & " - " & errDesc
    OpenStepReport "note", "the password check", ErrorDetail(errNum, errDesc)
End Sub

' ------------------------------------------------------------
' SetSheetVisible - the ONLY sanctioned way to change a sheet's
' visibility once structure protection is on. Unlocks, writes,
' relocks. Never activates anything: callers that need activation
' do it themselves.
' ------------------------------------------------------------
Public Sub SetSheetVisible(ws As Worksheet, ByVal newState As XlSheetVisibility)
    If ws Is Nothing Then Exit Sub
    If ws.visible = newState Then Exit Sub
    UnlockWorkbookStructure
    On Error Resume Next
    Err.Clear
    ws.visible = newState
    If Err.Number <> 0 Then
        Debug.Print "SetSheetVisible: failed for " & ws.Name & " - " & Err.description
        Err.Clear
    End If
    On Error GoTo 0
    LockWorkbookStructure
End Sub

Public Sub BrowseBackupPath()
    ' Assigned to shape button near Config_BackupPath on Settings sheet.
    ' Opens the folder browser at the folder backups use now (see
    ' modBackup.BrowseStartFolder) and writes the choice to
    ' Config_BackupPath. A web address is never stored: it is turned
    ' into its synced folder on this PC, or refused with a message.

    Dim ws As Worksheet
    Dim currentPath As String
    Dim selectedPath As String
    Dim mappedPath As String
    Dim errNum As Long, errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean

    On Error GoTo BrowseFail
    entryDepth = BatchDepth()
    entryEvents = Application.EnableEvents

    Set ws = ThisWorkbook.Worksheets(SH_SETTINGS)
    currentPath = modBackup.BrowseStartFolder(CStr(Nz(ws.Range("Config_BackupPath").Value, "")))
    If Len(currentPath) = 0 Then
        Debug.Print "BrowseBackupPath: the browser opens at its own default folder."
    End If

    With Application.FileDialog(msoFileDialogFolderPicker)
        .Title = "Select Backup Folder"
        If Len(currentPath) > 0 Then .InitialFileName = currentPath
        If .show = -1 Then
            selectedPath = .SelectedItems(1)

            If modBackup.IsWebAddress(selectedPath) Then
                mappedPath = modBackup.LocalFolderFor(selectedPath)
                If Len(mappedPath) = 0 Then
                    MsgBox "That folder is shown as a web address:" & vbCrLf & selectedPath & _
                           vbCrLf & vbCrLf & _
                           "Backups need a folder on this PC or on your network. Choose a folder " & _
                           "under This PC, a drive letter, or a network share.", _
                           vbExclamation, "Summetry Backup"
                    Exit Sub
                End If
                selectedPath = mappedPath
            End If

            If Right$(selectedPath, 1) <> "\" Then selectedPath = selectedPath & "\"

            UnprotectSheet ws
            ws.Range("Config_BackupPath").Value = selectedPath
            ReprotectSheet ws
        End If
    End With
    Exit Sub

BrowseFail:
    errNum = Err.Number
    errDesc = Err.description
    RecoverFromError "BrowseBackupPath", errNum, errDesc, entryDepth, entryEvents, ws
    MsgBox "The backup folder couldn't be chosen because of an unexpected error (" & _
           ErrorDetail(errNum, errDesc) & "). Please try again.", _
           vbCritical, "Browse"
End Sub

Public Function IsYesOrTrue(ByVal v As Variant) As Boolean
    If IsNull(v) Or IsEmpty(v) Then
        IsYesOrTrue = False
        Exit Function
    End If
    If VarType(v) = vbBoolean Then
        IsYesOrTrue = CBool(v)
        Exit Function
    End If
    If IsNumeric(v) Then
        IsYesOrTrue = (CDbl(v) <> 0)
        Exit Function
    End If
    Dim s As String
    s = UCase(Trim(CStr(v)))
    IsYesOrTrue = (s = "YES" Or s = "TRUE" Or s = "Y")
End Function

' ------------------------------------------------------------
' Loan interest-category mapping
'   MapLoanTypeToInterestCategoryID : LoanType string -> interest CategoryID
'   GetLoanInterestCategoryID       : loan AccountID  -> interest CategoryID
'                                     (reads tbl_AcctLoan[LoanType])
'   IsLoanInterestCategoryID        : CategoryID -> True for any category
'                                     the mapper can assign
' Case-insensitive on LoanType. Personal / Other / blank / missing all
' default to CAT_INTEREST_BANK (Interest Expense : Credit Card & Personal
' Loan). A new loan type is added to the mapper AND to the membership
' test, and nowhere else: every routine that totals a loan payment's
' principal and interest asks IsLoanInterestCategoryID.
' ------------------------------------------------------------
Public Function MapLoanTypeToInterestCategoryID(ByVal loanType As String) As String
    Select Case LCase(Trim(loanType))
        Case "mortgage": MapLoanTypeToInterestCategoryID = CAT_INTEREST_MORTGAGE
        Case "heloc":    MapLoanTypeToInterestCategoryID = CAT_INTEREST_HELOC
        Case "student":  MapLoanTypeToInterestCategoryID = CAT_INTEREST_STUDENT
        Case "auto":     MapLoanTypeToInterestCategoryID = CAT_INTEREST_AUTO
        Case "business": MapLoanTypeToInterestCategoryID = CAT_INTEREST_BUSINESS
        Case Else:       MapLoanTypeToInterestCategoryID = CAT_INTEREST_BANK
    End Select
End Function

Public Function GetLoanInterestCategoryID(ByVal loanAccountID As String) As String
    GetLoanInterestCategoryID = CAT_INTEREST_BANK
    If Trim(loanAccountID) = "" Then Exit Function

    Dim tbl As ListObject
    Set tbl = GetTable(TBL_LOAN)
    If tbl Is Nothing Then Exit Function

    Dim cAcctID As Long, cType As Long
    cAcctID = tbl.ListColumns("AccountID").Index
    cType = tbl.ListColumns("LoanType").Index

    Dim i As Long
    For i = 1 To tbl.ListRows.count
        If CStr(Nz(tbl.ListRows(i).Range.Cells(1, cAcctID).Value, "")) = loanAccountID Then
            GetLoanInterestCategoryID = MapLoanTypeToInterestCategoryID( _
                CStr(Nz(tbl.ListRows(i).Range.Cells(1, cType).Value, "")))
            Exit Function
        End If
    Next i
End Function

Public Function IsLoanInterestCategoryID(ByVal categoryID As String) As Boolean
    Select Case Trim(categoryID)
        Case CAT_INTEREST_AUTO, CAT_INTEREST_BUSINESS, CAT_INTEREST_BANK, _
             CAT_INTEREST_HELOC, CAT_INTEREST_MORTGAGE, CAT_INTEREST_STUDENT
            IsLoanInterestCategoryID = True
        Case Else
            IsLoanInterestCategoryID = False
    End Select
End Function

' ------------------------------------------------------------
' AutoCategoryUse - the one list of the categories the workbook keeps
' for its own use (the three system categories and the nine it fills
' in by number), with the sentence the Categories sheet shows about
' each (its note when one is chosen).  Returns "" for every other
' category.  The Categories sheet refuses to delete any category
' on this list, and refuses any change to a system category.
' A category the code starts to fill in by number joins this list in
' the same change; a new loan type or interest category joins it
' together with the mapper and the membership test above.  The Bank
' Reconciliation default categories and the card payment category are
' named by the same numbers in their own modules.
' ------------------------------------------------------------
Public Function AutoCategoryUse(ByVal categoryID As String) As String
    Select Case Trim$(categoryID)
        Case "CAT-000001"
            AutoCategoryUse = "This is one of the workbook's three system categories."
        Case CAT_LOAN_PRINCIPAL
            AutoCategoryUse = "The workbook uses this category for the assigned principal " & _
                              "of every loan and HELOC payment."
        Case "CAT-000003"
            AutoCategoryUse = "Schedule & Pay Bills uses this category for credit card payments."
        Case CAT_INTEREST_AUTO
            AutoCategoryUse = "The workbook uses this category for the assigned interest " & _
                              "of every Auto loan payment."
        Case CAT_INTEREST_BUSINESS
            AutoCategoryUse = "The workbook uses this category for the assigned interest " & _
                              "of every Business loan payment."
        Case CAT_INTEREST_BANK
            AutoCategoryUse = "The workbook uses this category for the assigned interest " & _
                              "of every Personal or Other loan payment, and Bank " & _
                              "Reconciliation suggests it for a statement's Interest Charged."
        Case CAT_INTEREST_HELOC
            AutoCategoryUse = "The workbook uses this category for the assigned interest " & _
                              "of every HELOC payment."
        Case CAT_INTEREST_MORTGAGE
            AutoCategoryUse = "The workbook uses this category for the assigned interest " & _
                              "of every Mortgage loan payment."
        Case CAT_INTEREST_STUDENT
            AutoCategoryUse = "The workbook uses this category for the assigned interest " & _
                              "of every Student loan payment."
        Case "CAT-000010"
            AutoCategoryUse = "Bank Reconciliation suggests this category for a statement's " & _
                              "Fees Charged."
        Case "CAT-000111"
            AutoCategoryUse = "Bank Reconciliation suggests this category for a statement's " & _
                              "Misc. Credits on a checking, savings or other asset account."
        Case "CAT-000120"
            AutoCategoryUse = "Bank Reconciliation suggests this category for a statement's " & _
                              "Misc. Credits on a credit card, loan or other debt account."
        Case Else
            AutoCategoryUse = ""
    End Select
End Function

Public Sub SetRangeLocked(ws As Worksheet, ByVal rangeName As String, ByVal isLocked As Boolean)
    ' Lock choke point for named input fields.  Delegates to the style
    ' registry so one call sets the field's locked state AND its
    ' locked/active appearance (input-styled fields), or the locked
    ' state alone (toggle and display cells).  Merged fields are
    ' routed through MergeArea inside the registry call.  Callers run
    ' between UnprotectSheet and ReprotectSheet; errors propagate
    ' (the former silent swallow hid a lock gap).
    modTheme.ApplyInputStateToRange ws.Range(rangeName), Not isLocked, _
                                    modTheme.CardForField(rangeName)
End Sub

'==============================================================================
' RevertCategorySpacerSelection
' If the user picks a category-group spacer row (display row beginning with
' the U+25B6 right-pointing triangle marker) from any category dropdown, clear
' the selection so the user picks a real category.  Called from each user-
' facing sheet's Worksheet_Change handler.
'
' VBA .bas files are ANSI-encoded; use ChrW for U+25B6.
' ClearContents on a merged-cell named range can fail silently;
'             use MergeArea.ClearContents when the cell is merged.
' Called from Worksheet_Change - this Sub MUST NOT call
'             BeginBatch/EndBatch.  The temporary EnableEvents toggle is
'             restored on every exit path, success or error.
'
' Errors are intentionally NOT swallowed.  CleanExit restores EnableEvents
' and re-raises the original error, which the calling sheet's change
' handler reports in the Immediate window.
'==============================================================================
Public Sub RevertCategorySpacerSelection(ws As Worksheet, ByVal target As Range)
    If target Is Nothing Then Exit Sub
    If target.Cells.count > 1 Then Exit Sub

    Dim pickedText As String
    pickedText = Nz(target.Value, "")
    If Len(pickedText) = 0 Then Exit Sub

    ' Spacer rows always begin with the U+25B6 right-pointing triangle.
    If Left(pickedText, 1) <> ChrW(&H25B6) Then Exit Sub

    Dim savedErr As Long, savedDesc As String, savedSrc As String

    On Error GoTo CleanExit
    Application.EnableEvents = False

    If target.MergeCells Then
        target.MergeArea.ClearContents
    Else
        target.ClearContents
    End If

    Application.EnableEvents = True
    Exit Sub

CleanExit:
    savedErr = Err.Number
    savedDesc = Err.description
    savedSrc = Err.Source
    On Error Resume Next
    Application.EnableEvents = True
    On Error GoTo 0
    If savedErr <> 0 Then
        Err.Raise savedErr, savedSrc, savedDesc
    End If
End Sub

' === ExportAllTransactions ============================================
' Exports every row in tbl_Transactions to a user-chosen CSV file.
' Includes split parent + child rows. Includes closed-account transactions.
' Encoding: UTF-8 with BOM. Line endings: CRLF. CSV quoting per RFC 4180.
'======================================================================
Public Sub ExportAllTransactions()
    Dim filePath As String
    Dim filePathVar As Variant
    Dim suggestedName As String
    Dim tbl As ListObject
    Dim body As Variant
    Dim i As Long
    Dim acctNames As Object, catNames As Object
    Dim stream As Object
    Dim rowCount As Long

    Dim colTransID As Long, colParent As Long, colTransDate As Long
    Dim colAcctID As Long, colPayee As Long, colAmount As Long
    Dim colTransType As Long, colCatID As Long, colLinkedID As Long
    Dim colCheck As Long, colMemo As Long, colIsRec As Long
    Dim colRecDate As Long, colSplitTotal As Long, colBankRefID As Long

    On Error GoTo CleanFail

    suggestedName = "Summetry_Transactions_" & Format(Date, "yyyy-mm-dd") & ".csv"

    filePathVar = Application.GetSaveAsFilename( _
        InitialFileName:=suggestedName, _
        FileFilter:="CSV Files (*.csv),*.csv", _
        Title:="Export All Transactions to CSV")

    If VarType(filePathVar) = vbBoolean Then GoTo CleanExit  ' user canceled
    filePath = CStr(filePathVar)

    ' Defensive: ensure .csv extension even if user typed a different one
    If LCase(Right(filePath, 4)) <> ".csv" Then
        filePath = filePath & ".csv"
    End If

    ' The file chooser does not ask before a file is written over, so an
    ' existing file of that name is replaced only when the user says so
    If modBackup.fileExists(filePath) Then
        If MsgBox("A file named " & Mid$(filePath, InStrRev(filePath, "\") + 1) & _
                  " already exists in that folder." & vbCrLf & vbCrLf & "Replace it?", _
                  vbYesNo + vbExclamation + vbDefaultButton2, "Export All Transactions to CSV") = vbNo Then
            Debug.Print "ExportAllTransactions: " & filePath & " not replaced; nothing exported."
            GoTo CleanExit
        End If
    End If

    Set tbl = modFinance.GetTable("tbl_Transactions")
    If tbl Is Nothing Then
        MsgBox "Couldn't find your transactions. Export canceled.", _
               vbExclamation, "Export Failed"
        GoTo CleanExit
    End If

    colTransID = TableColumnNumber(tbl, "TransID")
    colParent = TableColumnNumber(tbl, "ParentTransID")
    colTransDate = TableColumnNumber(tbl, "TransDate")
    colAcctID = TableColumnNumber(tbl, "AccountID")
    colPayee = TableColumnNumber(tbl, "PayeeName")
    colAmount = TableColumnNumber(tbl, "Amount")
    colTransType = TableColumnNumber(tbl, "TransType")
    colCatID = TableColumnNumber(tbl, "CategoryID")
    colLinkedID = TableColumnNumber(tbl, "LinkedTransID")
    colCheck = TableColumnNumber(tbl, "CheckNumber")
    colMemo = TableColumnNumber(tbl, "Memo")
    colIsRec = TableColumnNumber(tbl, "IsReconciled")
    colRecDate = TableColumnNumber(tbl, "ReconciledDate")
    colSplitTotal = TableColumnNumber(tbl, "SplitTotal")
    colBankRefID = TableColumnNumber(tbl, "BankRefID")

    If colTransID = 0 Or colTransDate = 0 Or colAcctID = 0 Or colAmount = 0 Then
        MsgBox "Some required transaction columns are missing. Export canceled.", _
               vbExclamation, "Export Failed"
        GoTo CleanExit
    End If

    ' An optional column the table lacks is written as an empty cell
    ' would be; say which.
    Dim missingCols As String
    missingCols = ""
    If colParent = 0 Then missingCols = missingCols & " ParentTransID"
    If colPayee = 0 Then missingCols = missingCols & " PayeeName"
    If colTransType = 0 Then missingCols = missingCols & " TransType"
    If colCatID = 0 Then missingCols = missingCols & " CategoryID"
    If colLinkedID = 0 Then missingCols = missingCols & " LinkedTransID"
    If colCheck = 0 Then missingCols = missingCols & " CheckNumber"
    If colMemo = 0 Then missingCols = missingCols & " Memo"
    If colIsRec = 0 Then missingCols = missingCols & " IsReconciled"
    If colRecDate = 0 Then missingCols = missingCols & " ReconciledDate"
    If colSplitTotal = 0 Then missingCols = missingCols & " SplitTotal"
    If colBankRefID = 0 Then missingCols = missingCols & " BankRefID"
    If Len(missingCols) > 0 Then
        Debug.Print "ExportAllTransactions: not in the table, written as empty cells:" & missingCols
    End If

    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2                ' adTypeText
    stream.Charset = "UTF-8"
    stream.Open

    ' Header row
    stream.WriteText _
        "TransDate,AccountName,PayeeName,Category,Charge,Credit," & _
        "CheckNumber,Memo,IsReconciled,ReconciledDate,TransID," & _
        "ParentTransID,LinkedTransID,BankRefID,TransType,SplitTotal" & vbCrLf

    ' The entries are read in one block, and the account and category
    ' names once each, so the export takes about the same time per entry
    ' however many there are.
    rowCount = 0
    body = ReadTableBody(tbl)
    If IsArray(body) Then
        Set acctNames = TableValueMap(TBL_ACCOUNTS, "AccountID", "AccountName")
        Set catNames = TableValueMap(TBL_CATEGORIES, "CategoryID", "Category")
        For i = 1 To UBound(body, 1)
            ' Skip template row (empty primary key)
            If Len(modFinance.Nz(body(i, colTransID), "")) > 0 Then
                stream.WriteText BuildTransactionCsvLine(body, i, acctNames, catNames, _
                    colTransID, colParent, colTransDate, colAcctID, colPayee, _
                    colAmount, colTransType, colCatID, colLinkedID, colCheck, _
                    colMemo, colIsRec, colRecDate, colSplitTotal, colBankRefID)
                rowCount = rowCount + 1
            End If
        Next i
    End If

    stream.SaveToFile filePath, 2  ' adSaveCreateOverwrite
    stream.Close
    Set stream = Nothing

    MsgBox "Exported " & rowCount & " transaction(s) to:" & vbCrLf & filePath, _
           vbInformation, "Export Complete"

CleanExit:
    If Not stream Is Nothing Then
        On Error Resume Next
        stream.Close
        On Error GoTo 0
        Set stream = Nothing
    End If
    Exit Sub

CleanFail:
    Debug.Print "ExportAllTransactions write error: " & Err.Number & " - " & Err.description
    MsgBox "Couldn't write the file. Try a different folder, or close the file if it's open elsewhere.", vbExclamation, "Export Failed"
    Resume CleanExit
End Sub

' Builds a single CRLF-terminated CSV line for one transaction row.
Private Function BuildTransactionCsvLine(body As Variant, ByVal r As Long, _
        acctNames As Object, catNames As Object, _
        ByVal colTransID As Long, ByVal colParent As Long, _
        ByVal colTransDate As Long, ByVal colAcctID As Long, _
        ByVal colPayee As Long, ByVal colAmount As Long, _
        ByVal colTransType As Long, ByVal colCatID As Long, _
        ByVal colLinkedID As Long, ByVal colCheck As Long, _
        ByVal colMemo As Long, ByVal colIsRec As Long, _
        ByVal colRecDate As Long, ByVal colSplitTotal As Long, _
        ByVal colBankRefID As Long) As String
    ' One entry's line, from row r of the entries read in one block. An
    ' account or category the maps do not know is written as its ID, as
    ' GetAccountName and GetCategoryName do.

    Dim transType As String
    Dim amt As Double
    Dim chargeVal As String, creditVal As String
    Dim acctID As String, acctName As String
    Dim catID As String, catName As String
    Dim transDateStr As String, recDateStr As String
    Dim isRecStr As String
    Dim splitTotalStr As String
    Dim splitVal As Variant
    Dim dateVal As Variant

    transType = CStr(modFinance.Nz(BodyCell(body, r, colTransType), ""))
    amt = CDbl(modFinance.Nz(BodyCell(body, r, colAmount), 0))

    Select Case transType
        Case "Charge", "TransferOut"
            chargeVal = CsvMoney(amt)
            creditVal = ""
        Case "Credit", "TransferIn"
            chargeVal = ""
            creditVal = CsvMoney(amt)
        Case Else
            chargeVal = CsvMoney(amt)
            creditVal = ""
    End Select

    acctID = CStr(modFinance.Nz(BodyCell(body, r, colAcctID), ""))
    acctName = NameFromMap(acctNames, acctID)

    catID = CStr(modFinance.Nz(BodyCell(body, r, colCatID), ""))
    catName = NameFromMap(catNames, catID)

    dateVal = BodyCell(body, r, colTransDate)
    If IsDate(dateVal) Then
        transDateStr = Format(dateVal, "yyyy-mm-dd")
    Else
        transDateStr = ""
    End If

    dateVal = BodyCell(body, r, colRecDate)
    If IsDate(dateVal) Then
        recDateStr = Format(dateVal, "yyyy-mm-dd")
    Else
        recDateStr = ""
    End If

    If modFinance.IsYesOrTrue(BodyCell(body, r, colIsRec)) Then
        isRecStr = "Yes"
    Else
        isRecStr = "No"
    End If

    splitVal = BodyCell(body, r, colSplitTotal)
    If IsNumeric(splitVal) Then
        If CDbl(splitVal) <> 0 Then
            splitTotalStr = CsvMoney(CDbl(splitVal))
        Else
            splitTotalStr = ""
        End If
    Else
        splitTotalStr = ""
    End If

    BuildTransactionCsvLine = _
        transDateStr & "," & _
        CsvField(acctName) & "," & _
        CsvField(CStr(modFinance.Nz(BodyCell(body, r, colPayee), ""))) & "," & _
        CsvField(catName) & "," & _
        chargeVal & "," & _
        creditVal & "," & _
        CsvField(CStr(modFinance.Nz(BodyCell(body, r, colCheck), ""))) & "," & _
        CsvField(CStr(modFinance.Nz(BodyCell(body, r, colMemo), ""))) & "," & _
        isRecStr & "," & _
        recDateStr & "," & _
        CsvField(CStr(modFinance.Nz(BodyCell(body, r, colTransID), ""))) & "," & _
        CsvField(CStr(modFinance.Nz(BodyCell(body, r, colParent), ""))) & "," & _
        CsvField(CStr(modFinance.Nz(BodyCell(body, r, colLinkedID), ""))) & "," & _
        CsvField(CStr(modFinance.Nz(BodyCell(body, r, colBankRefID), ""))) & "," & _
        CsvField(transType) & "," & _
        splitTotalStr & vbCrLf
End Function

Private Function CsvMoney(ByVal amt As Double) As String
    ' A money figure for the export: a period before the cents and no
    ' thousands separator, whatever the computer's number settings, so the
    ' file reads the same everywhere. Format would write the comma of a
    ' comma-decimal computer, which splits the field in two.
    Dim cents As Variant
    Dim isNeg As Boolean
    cents = CDec(Round(AsMoney(amt) * 100, 0))
    isNeg = (cents < 0)
    If isNeg Then cents = -cents
    CsvMoney = IIf(isNeg, "-", "") & CStr(Int(cents / 100)) & "." & _
               Right$("0" & CStr(cents - Int(cents / 100) * 100), 2)
End Function

' One cell of a body read in one block; Empty for a column the table
' does not have (column 0).
Private Function BodyCell(body As Variant, ByVal r As Long, ByVal c As Long) As Variant
    If c < 1 Then
        BodyCell = Empty
    Else
        BodyCell = body(r, c)
    End If
End Function

' A name from an ID-to-name map: "" for a blank ID, the ID itself when
' the map does not know it.
Public Function NameFromMap(nameMap As Object, ByVal id As String) As String
    If Len(Trim(id)) = 0 Then
        NameFromMap = ""
    ElseIf nameMap.Exists(id) Then
        NameFromMap = CStr(modFinance.Nz(nameMap(id), ""))
    Else
        NameFromMap = id
    End If
End Function

' Wraps a CSV field in double quotes if it contains comma, double-quote, CR, or LF.
' Doubles internal double-quotes per RFC 4180.
Private Function CsvField(ByVal s As String) As String
    Dim needsQuote As Boolean

    needsQuote = (InStr(1, s, ",", vbBinaryCompare) > 0) Or _
                 (InStr(1, s, """", vbBinaryCompare) > 0) Or _
                 (InStr(1, s, vbCr, vbBinaryCompare) > 0) Or _
                 (InStr(1, s, vbLf, vbBinaryCompare) > 0)

    If needsQuote Then
        CsvField = """" & Replace(s, """", """""") & """"
    Else
        CsvField = s
    End If
End Function

Public Function FormatMoney(ByVal amount As Double) As String
    ' Canonical VBA currency display: thousands separators, two
    ' decimals, NO currency symbol (workbook-wide convention).
    ' Route every VBA-built currency string through
    ' this helper so any future display change is a one-line edit.
    FormatMoney = Format(amount, "#,##0.00")
End Function

' ------------------------------------------------------------
' InterestRateRefused - the check every interest rate box makes before it
' is saved (rates are stored as fractions: 0.18 is 18%). A rate of 100% or
' more is refused: True, with refusalOut "<label> can't be 100% or more."
' for the caller to show. A rate above 40% that differs from the stored one
' (storedV; Empty for a new account) is asked about - "The interest rate is
' 45.00%. Is that right?" - and No returns True with refusalOut empty.
' Anything else (a blank, letters, which the caller's own checks refuse,
' 40% or less, an unchanged rate) returns False.
' ------------------------------------------------------------
Public Function InterestRateRefused(ByVal rateV As Variant, ByVal label As String, _
                                    ByVal storedV As Variant, ByRef refusalOut As String) As Boolean
    Dim r As Double
    InterestRateRefused = False
    refusalOut = ""
    If isError(rateV) Then Exit Function
    If Len(Trim(CStr(rateV))) = 0 Or Not IsNumeric(rateV) Then Exit Function
    r = CDbl(rateV)
    If r >= 1 Then
        refusalOut = label & " can't be 100% or more."
        InterestRateRefused = True
        Exit Function
    End If
    If r <= 0.4 Then Exit Function
    If Not isError(storedV) Then
        If Len(Trim(CStr(Nz(storedV, "")))) > 0 And IsNumeric(storedV) Then
            If Abs(r - CDbl(storedV)) < 0.0000005 Then Exit Function
        End If
    End If
    If MsgBox("The " & LCase$(label) & " is " & Format(r, "0.00%") & ". Is that right?", _
              vbYesNo + vbQuestion, label) <> vbYes Then
        Debug.Print "InterestRateRefused: " & label & " " & Format(r, "0.00%") & " not confirmed; nothing saved."
        InterestRateRefused = True
    End If
End Function

Public Function FormatMoneyWhole(ByVal amount As Double) As String
    ' Whole-number currency display (no decimals), no currency symbol.
    ' Used where compact figures read better (e.g. credit limits).
    FormatMoneyWhole = Format(amount, "#,##0")
End Function

Public Function FormatDateShort(ByVal dateVal As Date) As String
    ' Locale-responsive short-date display: renders per the user's
    ' Windows regional Short Date setting.
    ' Route every VBA-built date display string through this helper.
    FormatDateShort = Format(dateVal, "Short Date")
End Function

Public Function PaymentCountText(ByVal paymentCount As Long, _
                                 Optional ByVal kind As String = "") As String
    ' A count of payments as a message shows it: "1 payment" and
    ' "3 payments"; with a kind, "1 remaining payment" and "3 remaining
    ' payments". A verb that follows the count is the caller's to match.
    If Len(kind) > 0 Then
        PaymentCountText = CountText(paymentCount, kind & " payment", kind & " payments")
    Else
        PaymentCountText = CountText(paymentCount, "payment", "payments")
    End If
End Function

Public Function CountText(ByVal itemCount As Long, ByVal oneText As String, _
                          ByVal manyText As String) As String
    ' A count as a message shows it: CountText(1, "entry", "entries") is
    ' "1 entry" and CountText(3, "entry", "entries") is "3 entries". A verb
    ' that follows the count is the caller's to match.
    If itemCount = 1 Then
        CountText = "1 " & oneText
    Else
        CountText = CStr(itemCount) & " " & manyText
    End If
End Function

Public Sub ApplyDateLocaleSettings()
    ' Open-time date-locale artifacts. Writes:
    '   1. The two Settings date-hint labels, with a live example in
    '      the user's Windows Short Date format.
    '   2. Config_DateFmt - a TEXT()-compatible date pattern derived
    '      from the OS (date order + separator via
    '      Application.International). Consumed by native formulas
    '      that concatenate a locale-true date (the Account Register
    '      and Bank Reconciliation status texts and the data_lists chart
    '      titles). Order and separator are what disambiguate;
    '      leading-zero nuances of the exact Windows pattern are
    '      not reproduced. TEXT() reads a pattern in the letters of the
    '      language Windows is set to (German writes the year JJJJ), so
    '      this pattern and the four beside it - month and year, short
    '      month and year, weekday, long date - are built from the
    '      letters Excel reports for year, month and day.
    '   3. Config_DateHeader on the Dashboard: the date greeting as
    '      text - VBA's "Long Date" is the guaranteed locale-true
    '      system long date. Fresh at every open, the same cadence
    '      as Config_TodayNonVol.
    ' Called from Workbook_Open inside the batch envelope, after the
    ' protection block (UserInterfaceOnly active - no unprotect
    ' needed for these locked cells).
    Dim hintText As String, fmtPattern As String, sep As String
    Dim dayName As String, longDate As String
    Dim curSym As String, curFmt As String
    Dim yearLetter As String, monthLetter As String, dayLetter As String
    Dim year4 As String, month3 As String, month4 As String, day4 As String
    Dim curGap As String, curPart As String
    On Error GoTo LocaleFail

    hintText = "(e.g. " & Format(Date, "Short Date") & ")"
    ThisWorkbook.names("Config_DateHint1").RefersToRange.Value = hintText
    ThisWorkbook.names("Config_DateHint2").RefersToRange.Value = hintText

    yearLetter = CStr(Application.International(xlYearCode))
    monthLetter = CStr(Application.International(xlMonthCode))
    dayLetter = CStr(Application.International(xlDayCode))
    If Len(yearLetter) = 0 Then yearLetter = "y"
    If Len(monthLetter) = 0 Then monthLetter = "m"
    If Len(dayLetter) = 0 Then dayLetter = "d"
    year4 = String$(4, yearLetter)
    month3 = String$(3, monthLetter)
    month4 = String$(4, monthLetter)
    day4 = String$(4, dayLetter)

    sep = Application.International(xlDateSeparator)
    Select Case Application.International(xlDateOrder)
        Case 1: fmtPattern = dayLetter & sep & monthLetter & sep & year4    ' day-month-year
        Case 2: fmtPattern = year4 & sep & monthLetter & sep & dayLetter    ' year-month-day
        Case Else: fmtPattern = monthLetter & sep & dayLetter & sep & year4 ' month-day-year
    End Select
    ThisWorkbook.names("Config_DateFmt").RefersToRange.Value = fmtPattern
    WriteDatePattern "Config_MonthYearFmt", month4 & " " & year4
    WriteDatePattern "Config_MonYearFmt", month3 & " " & year4
    WriteDatePattern "Config_WeekdayFmt", day4
    WriteDatePattern "Config_LongDateFmt", "[$-x-sysdate]" & day4 & ", " & month4 & " " & _
                     dayLetter & ", " & year4

    ' Some locales' Long Date pattern omits the weekday (e.g. UK
    ' "06 July 2026") - prepend the locale's own weekday name only
    ' when the system pattern lacks it (US output is unchanged).
    dayName = Format(Date, "dddd")
    longDate = Format(Date, "Long Date")
    If InStr(1, longDate, dayName, vbTextCompare) = 0 Then
        longDate = dayName & ", " & longDate
    End If
    ThisWorkbook.names("Config_DateHeader").RefersToRange.Value = _
        "Today is " & longDate & "."

    ' 4. Locale currency symbol on the three Dashboard headline
    '    figures. Number formats (not text) so the cells stay numeric
    '    for their formula consumers; the symbol comes from the
    '    Windows currency setting (Application.International), which
    '    the user can override independently of locale. Once-per-open
    '    locale stamping - the established exception to the
    '    no-per-refresh-NumberFormat rule, same class as the date
    '    hint labels above. Quoted symbol handles multi-character
    '    currency codes. The symbol stands before or after the amount,
    '    with or without a space, as Windows places it; a negative
    '    amount stays red in parentheses.
    curSym = Application.International(xlCurrencyCode)
    curGap = ""
    If Application.International(xlCurrencySpaceBefore) Then curGap = " "
    If Application.International(xlCurrencyBefore) Then
        curPart = Chr(34) & curSym & Chr(34) & curGap & "#,##0.00"
    Else
        curPart = "#,##0.00" & curGap & Chr(34) & curSym & Chr(34)
    End If
    curFmt = curPart & "_);[Red](" & curPart & ")"
    ThisWorkbook.names("Net_Worth").RefersToRange.NumberFormat = curFmt
    ThisWorkbook.names("Dash_OpenAcctsTotal").RefersToRange.NumberFormat = curFmt
    ThisWorkbook.names("Dash_CCDebtTotal").RefersToRange.NumberFormat = curFmt
    Exit Sub
LocaleFail:
    Debug.Print "ApplyDateLocaleSettings skipped: " & Err.Number & " - " & Err.description
End Sub

' Writes one date pattern for TEXT() into the hidden cell of that name. A
' workbook that does not have the cell yet keeps working: the line says so.
Private Sub WriteDatePattern(ByVal cellName As String, ByVal patternText As String)
    Dim cell As Range

    Set cell = NamedCellOrNothing(cellName)
    If cell Is Nothing Then
        Debug.Print "ApplyDateLocaleSettings: the name " & cellName & " is not defined; " & _
                    "its date pattern was not written."
        Exit Sub
    End If
    cell.Value = patternText
End Sub

Public Sub GoToTransactionSearch()
    ' The Account Register's "Search All Accounts..." button. Arrival
    ' resets ALL of the Transactions report's filters to their defaults,
    ' sets Period to All Time with its dates, and places the cursor in
    ' the search box - a click is always a true everything-search. The
    ' report is shown once, after the filters are set (one navigation
    ' hold around the whole arrival).
    Dim held As Boolean
    Dim errNum As Long
    Dim errDesc As String
    On Error GoTo NavFail

    held = BeginNavHold()

    ' First report entry of the session initializes every report's
    ' defaults (shared flag with the Reports hub).
    EnsureReportDefaultsOnce

    GoToReport_Trans

    ' Reset the filters silently. Direct writes are fine: the sheet is
    ' protected UserInterfaceOnly (GoToBankReconciliation precedent).
    ' The Period goes in last and its dates are filled right here, by
    ' the routine a manual pick runs, so every click sets them whatever
    ' the report showed before; that routine also resizes the print
    ' area. Events stay off throughout: no part of this rests on the
    ' sheet's change handler.
    Application.EnableEvents = False
    ThisWorkbook.names("TR_Account").RefersToRange.Value = "All Accounts"
    ThisWorkbook.names("TR_Category").RefersToRange.Value = "All Categories"
    ThisWorkbook.names("TR_SortBy").RefersToRange.Value = "Date (Oldest First)"
    ThisWorkbook.names("TR_ReconStatus").RefersToRange.Value = "All"
    ThisWorkbook.names("TR_SearchText").RefersToRange.Value = ""
    ThisWorkbook.names("TR_Period").RefersToRange.Value = "All Time"
    modReports.ApplyReportPeriod ThisWorkbook.Worksheets(SH_REPORT_TRANS), "TR"
    Application.EnableEvents = True

    If held Then EndNavHold
    held = False
    Application.GoTo ThisWorkbook.names("TR_SearchText").RefersToRange
    Exit Sub
NavFail:
    errNum = Err.Number
    errDesc = Err.description
    On Error Resume Next
    Application.EnableEvents = True
    If held Then EndNavHold
    Debug.Print "GoToTransactionSearch skipped: " & errNum & " - " & errDesc
End Sub

Public Sub EnsureReportDefaultsOnce()
    ' Once-per-session report-filter initialization, shared by the
    ' Reports hub Worksheet_Activate and GoToTransactionSearch, so
    ' the FIRST report entry of a session - hub or shortcut - resets
    ' every report's filters exactly once, and later entries never
    ' clobber in-session selections.
    Dim errNum As Long
    Dim errDesc As String
    If mReportDefaultsDone Then Exit Sub
    On Error GoTo EnsureFail
    modFinance.BeginBatch
    PopulateReportDefaults forceReset:=True
    mReportDefaultsDone = True
    modFinance.EndBatch
    Exit Sub
EnsureFail:
    errNum = Err.Number
    errDesc = Err.description
    On Error Resume Next
    modFinance.EndBatch
    Debug.Print "EnsureReportDefaultsOnce failed: " & errNum & " - " & errDesc
End Sub
