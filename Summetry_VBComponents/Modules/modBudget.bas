Attribute VB_Name = "modBudget"
' ============================================================
' modBudget - Budgeting (Formula-Driven)
' Grid columns are anchor-relative to the AB_DataStart named range.
' ============================================================

Option Explicit

' --- Named Range Constants ---
Private Const AB_YEAR As String = "AB_Year"
Private Const AB_STATUS As String = "AB_Status"
Private Const AB_DATA_START As String = "AB_DataStart"
Private Const AB_FREEZE As String = "AB_FreezeTarget"

' --- Grid geometry contract ---
' Absolute position is SHEET-OWNED: code learns the grid's top-left cell
' at runtime from the AB_DataStart named range (.Row / .Column).
' Intra-grid layout is CODE-OWNED: the Consts below are 0-based column
' offsets RELATIVE to the anchor column.  The only permitted column
' arithmetic is:  absolute column = baseCol + offset, where baseCol
' comes from GridBaseCol() or dataStart.Column.
'
' Layout contract (column roles by 0-based offset from the anchor column):
'   offset  0  Category name
'   offset  1  CatID / row-type marker, hidden
'   offset  2  Jan Budget; month m budget = 2 + (m-1)*2
'   offset  3  Jan Actual; month m actual = 3 + (m-1)*2
'   offset 26  Year Budget
'   offset 27  Year Actual
'   offset 28  Prior Year Actual = last visible grid column
'   offset 29  Stripe helper, hidden, outside the grid
Private Const COL_NAME As Long = 0
Private Const COL_CATID As Long = 1
Private Const COL_FIRST_BUDGET As Long = 2
Private Const COL_YEAR_BUDGET As Long = 26
Private Const COL_YEAR_ACTUAL As Long = 27
Private Const COL_PRIOR_YEAR As Long = 28
Private Const COL_GRID_LAST As Long = 28     ' = COL_PRIOR_YEAR (last visible grid column)
Private Const COL_STRIPE_HELPER As Long = 29  ' hidden helper: 1 on data rows, blank elsewhere
Private Const DEFAULT_GRID_ROWS As Long = 250

' The budget years the grid works with: the Budget Year list
' (the BudgetReportYears list on data_lists) offers years after 2000.
Private Const BUDGET_YEAR_FIRST As Long = 2001
Private Const BUDGET_YEAR_LAST As Long = 2099

' --- Row Type Markers: the shared modTheme.MARKER_* constants (stored in hidden column) ---

' The year the grid shows is kept in the hidden cell AB_GridYear (see GridYear).
Private Const AB_GRID_YEAR As String = "AB_GridYear"

' --- Suggest Amount panel: the named cells the code finds it by ---
Private Const AB_SUGGEST_PANEL As String = "AB_SuggestPanel"
Private Const AB_SUGGEST_INFO As String = "AB_SuggestInfo"
Private Const AB_SUGGEST_BASIS As String = "AB_SuggestBasis"
Private Const AB_SUGGEST_MONTH As String = "AB_SuggestMonth"
Private Const AB_SUGGEST_AMOUNT As String = "AB_SuggestAmount"
Private Const AB_SUGGEST_CATID As String = "AB_SuggestCatID"
Private Const MONTH_NAMES As String = "MonthNames"

' --- The Basis dropdown's entries (the Budget_Basis list on data_lists) ---
Private Const BASIS_SCHEDULED As String = "Scheduled series"
Private Const BASIS_LAST12 As String = "Last 12 months"
Private Const BASIS_MONTHLY As String = "Monthly"
Private Const BASIS_QUARTERLY As String = "Quarterly"
Private Const BASIS_TWICE_YEARLY As String = "Twice Yearly"
Private Const BASIS_YEARLY As String = "Yearly"

' What Suggest Amount learns about one category
Private Type SuggestReading
    catID As String
    catName As String
    catIsIncome As Boolean
    budgetYear As Long            ' the year the panel budgets
    windowStart As Date           ' first day of the oldest of the 12 full months
    windowEnd As Date             ' last day of the newest full month
    calMonth(1 To 12) As Long     ' calendar month of the j-th window month (j = 1 is the oldest)
    monthYear(1 To 12) As Long    ' year of the window month that has calendar month m
    hist(1 To 12) As Double       ' net for calendar month m, display sign
    activeCount As Long           ' months with a positive net
    totalNet As Double
    monthsAvailable As Long       ' full months the workbook existed for, inside the window (0-12)
    historyFull As Boolean        ' monthsAvailable = 12
    haveActivity As Boolean       ' any non-zero month
    netRefund As Boolean          ' activity, but the net is zero or below
    sched(1 To 12) As Double      ' scheduled amounts per month of the budget year, display sign
    schedCount As Long
    schedText As String
    hasSchedule As Boolean        ' a schedule puts something in the budget year
End Type

' ============================================================
' GRID ANCHOR
' ============================================================

Private Function GridBaseCol() As Long
    ' Anchor column of the Budgeting grid, learned at runtime.
    ' Errors (missing name) propagate to the caller's handler.
    GridBaseCol = Range(AB_DATA_START).Column
End Function

' ============================================================
' ARCHIVED MONTHS
' ============================================================
' A rollover archives every month whose last day is on or before its
' cutoff (the Settings cell Config_LastRolloverCutoff, read through
' modRollover.LastRolloverCutoff). On the grid those months show their
' archived budgeted and actual amounts and are read only: no button and
' no save writes them, because a figure written there is counted a
' second time beside the archived one. The archived months of a year
' are always its first months, so the rest of the year is described by
' the first month left open.

Private Function FirstOpenBudgetMonth(ByVal budgetYear As Long) As Long
    ' The first month of the year a rollover has not archived: 1 when
    ' none of it is archived, 13 when all of it is. A month is archived
    ' when its last day is on or before the cutoff, the rule the
    ' rollover itself uses.
    Dim cutoff As Date
    Dim m As Long

    cutoff = modRollover.LastRolloverCutoff(False)
    m = 1
    If cutoff > 0 Then
        Do While m <= 12
            If DateSerial(budgetYear, m + 1, 0) > cutoff Then Exit Do
            m = m + 1
        Loop
    End If
    FirstOpenBudgetMonth = m
End Function

Private Function ArchivedSpanText(ByVal openFrom As Long, ByVal budgetYear As Long) As String
    ' The archived months as the user would say them: "January 2026",
    ' "January to March 2026".
    If openFrom <= 2 Then
        ArchivedSpanText = monthName(1) & " " & budgetYear
    Else
        ArchivedSpanText = monthName(1) & " to " & monthName(openFrom - 1) & " " & budgetYear
    End If
End Function

Private Function OpenSpanText(ByVal openFrom As Long) As String
    ' The months left open: "April to December", or "December".
    If openFrom >= 12 Then
        OpenSpanText = monthName(12)
    Else
        OpenSpanText = monthName(openFrom) & " to " & monthName(12)
    End If
End Function

Private Function ArchivedYearText(ByVal budgetYear As Long) As String
    ' The refusal every button gives for a year a rollover archived whole.
    ArchivedYearText = "Every month of " & budgetYear & " has been archived by a rollover, " & _
                       "so its budgeted amounts cannot be changed."
End Function

Private Function ArchivedMonthsNote(ByVal openFrom As Long, ByVal budgetYear As Long) As String
    ' The sentence the grid's status line adds when part or all of the
    ' displayed year is archived; empty when none of it is.
    If openFrom <= 1 Then
        ArchivedMonthsNote = ""
    ElseIf openFrom > 12 Then
        ArchivedMonthsNote = "  Every month of " & budgetYear & " is archived by a rollover and is read-only."
    ElseIf openFrom = 2 Then
        ArchivedMonthsNote = "  " & ArchivedSpanText(openFrom, budgetYear) & _
                             " is archived by a rollover and is read-only."
    Else
        ArchivedMonthsNote = "  " & ArchivedSpanText(openFrom, budgetYear) & _
                             " are archived by a rollover and are read-only."
    End If
End Function

' ============================================================
' POPULATE BUDGET GRID
' ============================================================

Public Sub PopulateBudgetGrid()

    Dim wsBM As Worksheet
    Dim wsCat As Worksheet
    Dim wsBudget As Worksheet
    Dim tblCat As ListObject
    Dim tblBudget As ListObject
    Dim dataStart As Range
    Dim budgetYear As Long

    Dim incomeRows As Collection
    Dim fixedRows As Collection
    Dim discrRows As Collection

    Dim currentRow As Long
    Dim openFrom As Long

    On Error GoTo ErrorHandler

    Set wsBM = ThisWorkbook.Worksheets("Budgeting")

    budgetYear = 0
    On Error Resume Next
    budgetYear = CLng(Range(AB_YEAR).Value)
    On Error GoTo ErrorHandler

    If Not BudgetYearAllowed(budgetYear) Then
        SetStatus "Please select a valid budget year.", True
        Exit Sub
    End If

    modFinance.BeginBatch
    modFinance.UnprotectSheet wsBM

    ' A year change or a rebuild closes and empties the Suggest Amount panel
    HideSuggestPanel wsBM

    ' Every month before openFrom was archived by a rollover: it shows its
    ' archived amounts and is read only.
    openFrom = FirstOpenBudgetMonth(budgetYear)

    Set dataStart = Range(AB_DATA_START)
    Set wsBudget = ThisWorkbook.Worksheets("data_budget")
    Set tblBudget = wsBudget.ListObjects("tbl_Budget")

    ' --- AUTO-SAVE GUARD ---
    ' Auto-save only if the grid on screen was drawn for the SAME year
    ' about to be drawn. Otherwise the OLD year's grid values would be saved
    ' into the NEW year's tbl_Budget rows (a change of year saves the old
    ' grid under its own year first, in SaveGridBeforeYearChange).
    If GridYear() = budgetYear Then
        On Error Resume Next
        SaveBudgetToTable
        On Error GoTo ErrorHandler
    End If

    ' Until the drawing below finishes, the grid is not saved by anything:
    ' a drawing stopped by an error leaves a part-drawn grid whose blanks
    ' would erase saved amounts.
    SetGridYear 0

    ' --- CLEAR FIRST (then populate from table) ---
    ClearDataArea wsBM, dataStart

    ' --- BUILD CATEGORY COLLECTIONS ---
    Set wsCat = ThisWorkbook.Worksheets("data_cats")
    Set tblCat = wsCat.ListObjects("tbl_Categories")

    Set incomeRows = New Collection
    Set fixedRows = New Collection
    Set discrRows = New Collection

    AssignCategoriesToSections tblCat, budgetYear, incomeRows, fixedRows, discrRows

    Dim totalCats As Long
    totalCats = incomeRows.count + fixedRows.count + discrRows.count

    ' --- EMPTY STATE ---
    If totalCats = 0 Then
        ' Truly degenerate case: tbl_Categories produced zero rows.
        SetStatus "No active categories defined.", True
        SetGridYear budgetYear
        GoTo CleanExit
    End If

    Dim budgetLookup As Object
    Set budgetLookup = BuildBudgetLookup(tblBudget, budgetYear)
    If openFrom > 1 Then AddArchivedBudgets budgetLookup, budgetYear, openFrom

    currentRow = dataStart.row

    ' === INCOME ===
    Dim incomeStartRow As Long, incomeEndRow As Long
    WriteSectionHeader wsBM, currentRow, "Income"
    currentRow = currentRow + 1
    incomeStartRow = currentRow
    WriteCategoryBlock wsBM, currentRow, incomeRows, budgetYear, budgetLookup, True, openFrom
    incomeEndRow = currentRow - 1
    WriteSectionTotal wsBM, currentRow, "Income Total", incomeStartRow, incomeEndRow
    Dim incomeTotalRow As Long: incomeTotalRow = currentRow
    currentRow = currentRow + 1

    ' === FIXED EXPENSES ===
    ' Spacer row between sections (marker-only; the sheet CF rule
    ' keyed on the spacer marker renders it blank)
    WriteSpacerRow wsBM, currentRow
    currentRow = currentRow + 1

    Dim fixedStartRow As Long, fixedEndRow As Long
    WriteSectionHeader wsBM, currentRow, "Fixed Expenses"
    currentRow = currentRow + 1
    fixedStartRow = currentRow
    WriteCategoryBlock wsBM, currentRow, fixedRows, budgetYear, budgetLookup, False, openFrom
    fixedEndRow = currentRow - 1
    WriteSectionTotal wsBM, currentRow, "Fixed Expenses Total", fixedStartRow, fixedEndRow
    Dim fixedTotalRow As Long: fixedTotalRow = currentRow
    currentRow = currentRow + 1

    ' === DISCRETIONARY ===
    ' Spacer row between sections (marker-only; the sheet CF rule
    ' keyed on the spacer marker renders it blank)
    WriteSpacerRow wsBM, currentRow
    currentRow = currentRow + 1

    Dim discrStartRow As Long, discrEndRow As Long
    WriteSectionHeader wsBM, currentRow, "Discretionary"
    currentRow = currentRow + 1
    discrStartRow = currentRow
    WriteCategoryBlock wsBM, currentRow, discrRows, budgetYear, budgetLookup, False, openFrom
    discrEndRow = currentRow - 1
    WriteSectionTotal wsBM, currentRow, "Discretionary Total", discrStartRow, discrEndRow
    Dim discrTotalRow As Long: discrTotalRow = currentRow
    currentRow = currentRow + 1

    ' === CORE SUMMARY ===
    ' Spacer row between sections (marker-only; the sheet CF rule
    ' keyed on the spacer marker renders it blank)
    WriteSpacerRow wsBM, currentRow
    currentRow = currentRow + 1

    WriteSectionHeader wsBM, currentRow, "Summary"
    currentRow = currentRow + 1
    WriteCoreSummary wsBM, currentRow, incomeTotalRow, fixedTotalRow, discrTotalRow

    ' BLOOD font color on negative actuals is a separate CF rule, preserved on the
    ' worksheet (not managed here).

    ' === HIDE UNUSED TAIL ===
    Dim gridLastRow As Long
    gridLastRow = dataStart.row + DEFAULT_GRID_ROWS - 1
    If currentRow <= gridLastRow Then
        modTheme.HideGridTail wsBM, dataStart.row, gridLastRow, currentRow - 1
    End If

    ' All categories are always shown.

    Dim hasYearData As Boolean
    hasYearData = False
    If Not tblBudget Is Nothing Then
        Dim yearColIdx As Long
        On Error Resume Next
        yearColIdx = tblBudget.ListColumns("BudgetYear").Index
        On Error GoTo ErrorHandler
        If yearColIdx > 0 Then
            ' The year column is read in one block
            Dim ybr As Long
            Dim yearVals As Variant
            yearVals = modFinance.ReadTableColumn(tblBudget, "BudgetYear")
            If IsArray(yearVals) Then
                For ybr = 1 To UBound(yearVals, 1)
                    If CLng(modFinance.Nz(yearVals(ybr, 1), 0)) = budgetYear Then
                        hasYearData = True
                        Exit For
                    End If
                Next ybr
            End If
        End If
    End If

    ' A year whose budgets a rollover archived still has budget data.
    If Not hasYearData Then
        If openFrom > 1 Then hasYearData = (BuildArchiveBudgetLookup(budgetYear).count > 0)
    End If

    If hasYearData Then
        SetStatus totalCats & " categories for " & budgetYear & "." & _
                  ArchivedMonthsNote(openFrom, budgetYear), False
    Else
        SetStatus totalCats & " categories for " & budgetYear & " (no budget entered yet)." & _
                  ArchivedMonthsNote(openFrom, budgetYear), False
    End If
    SetGridYear budgetYear

CleanExit:
    modFinance.ReprotectSheet wsBM
    modFinance.EndBatch

    ' Scroll-reset (after EndBatch)
    On Error Resume Next
    Dim freezeCell As Range
    Set freezeCell = Range(AB_FREEZE)
    If Not freezeCell Is Nothing Then
        ' (to the form's first row instead while the form scrolls with
        ' the grid)
        Application.GoTo modView.FormTopFor(freezeCell), True
    End If
    On Error GoTo 0
    Exit Sub

ErrorHandler:
    Dim errNum As Long
    Dim errDesc As String
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "PopulateBudgetGrid error: " & errNum & " - " & errDesc
    On Error Resume Next
    modFinance.ReprotectSheet wsBM
    modFinance.EndBatch
    SetStatus "The budget grid couldn't be drawn because of an unexpected error (" & _
              modFinance.ErrorDetail(errNum, errDesc) & ").", True
End Sub

Public Sub InvalidateBudgetGridSession()
    ' Marks the grid on screen as not to be saved, so the NEXT
    ' PopulateBudgetGrid call skips its auto-save of the visible grid.
    ' Used by the builds, the upgrade, the rollover and the Categories
    ' sheet before they redraw the grid over a changed tbl_Budget: a stale
    ' visible grid saved over the table would erase amounts (zero erases
    ' prior) or put deleted rows back.
    SetGridYear 0
End Sub

' ------------------------------------------------------------
' GridYear - the budget year the grid on screen was drawn for, kept in the
' hidden cell AB_GridYear: 0 while a drawing is under way or after one
' stopped part-way (the grid is then never saved), -1 when unknown (the
' cell does not exist or has never been written; the grid is then taken
' to show the Budget Year, as it always was before).
' ------------------------------------------------------------
Private Function GridYear() As Long
    Dim rng As Range
    Dim v As Variant
    GridYear = -1
    Set rng = modFinance.NamedRangeOrNothing(AB_GRID_YEAR)
    If rng Is Nothing Then
        Debug.Print "GridYear: the name " & AB_GRID_YEAR & " is missing; the grid is taken to show the Budget Year."
        Exit Function
    End If
    v = rng.Cells(1, 1).Value
    If IsEmpty(v) Then Exit Function
    If IsNumeric(v) Then GridYear = CLng(v)
End Function

' ------------------------------------------------------------
' SetGridYear - records the year the grid on screen shows (0: not
' completely drawn).
' ------------------------------------------------------------
Private Sub SetGridYear(ByVal budgetYear As Long)
    Dim rng As Range
    Set rng = modFinance.NamedRangeOrNothing(AB_GRID_YEAR)
    If rng Is Nothing Then
        Debug.Print "SetGridYear: the name " & AB_GRID_YEAR & " is missing; " & budgetYear & " not recorded."
        Exit Sub
    End If
    modFinance.WriteHiddenCell rng.Cells(1, 1), budgetYear, "SetGridYear: " & AB_GRID_YEAR
End Sub

' ------------------------------------------------------------
' SaveGridBeforeYearChange - called by the Budgeting sheet when the Budget
' Year changes, before the new year is drawn: the grid on screen is saved
' under the year it was drawn for, as leaving the sheet saves it, so
' nothing typed is lost. Nothing is saved when that year is not known or
' the grid was not completely drawn.
' ------------------------------------------------------------
Public Sub SaveGridBeforeYearChange()
    Dim shownYear As Long
    Dim newYear As Long
    shownYear = GridYear()
    newYear = 0
    On Error Resume Next
    newYear = CLng(Range(AB_YEAR).Value)
    On Error GoTo 0
    If Not BudgetYearAllowed(shownYear) Then
        Debug.Print "SaveGridBeforeYearChange: the grid's year is not known (" & shownYear & "); nothing saved."
        Exit Sub
    End If
    If shownYear = newYear Then Exit Sub
    SaveBudgetForYear shownYear
End Sub

' ------------------------------------------------------------
' RestoreBudgetYear - called by the Budgeting sheet when the Budget Year
' is cleared or holds a year the grid cannot show: the year the grid on
' screen was drawn for is put back (nothing is put back when that year
' is not known), and the status line says why. The caller turns events
' off first.
' ------------------------------------------------------------
Public Sub RestoreBudgetYear()
    Dim shownYear As Long
    shownYear = GridYear()
    If BudgetYearAllowed(shownYear) Then
        Range(AB_YEAR).Value = shownYear
    Else
        Debug.Print "RestoreBudgetYear: the grid's year is not known (" & shownYear & _
                    "); the Budget Year was left as it is."
    End If
    SetStatus "Please select a valid budget year.", True
End Sub

' ------------------------------------------------------------
' BudgetYearAllowed - True for a year the Budgeting grid works with
' (2001 to 2099, every year the Budget Year list can offer).
' ------------------------------------------------------------
Public Function BudgetYearAllowed(ByVal budgetYear As Long) As Boolean
    BudgetYearAllowed = (budgetYear >= BUDGET_YEAR_FIRST And budgetYear <= BUDGET_YEAR_LAST)
End Function

' ------------------------------------------------------------
' SaveGridShown - saves the grid on screen under the year it was drawn
' for, whichever sheet is showing. Leaving Budgeting saves the grid;
' this is called where the grid could otherwise be drawn again from the
' table before that happens: a save of the workbook made while Budgeting
' shows, a change on Categories, and a rollover. Nothing is saved while
' a drawing is under way or after one stopped part-way. An error goes
' to the Immediate window only, so the action that called it goes on.
' ------------------------------------------------------------
Public Sub SaveGridShown()
    Dim shownYear As Long
    Dim errNum As Long
    Dim errDesc As String
    On Error GoTo SaveFail
    ' The grid's names are read from the workbook in front: with another
    ' workbook active (Excel closing several), nothing is saved here.
    If Not Application.ActiveWorkbook Is ThisWorkbook Then
        Debug.Print "SaveGridShown: another workbook is active; the Budgeting grid was not saved."
        Exit Sub
    End If
    shownYear = GridYear()
    If shownYear = -1 Then
        shownYear = 0
        If IsNumeric(Range(AB_YEAR).Value) Then shownYear = CLng(Range(AB_YEAR).Value)
    End If
    If Not BudgetYearAllowed(shownYear) Then
        Debug.Print "SaveGridShown: the grid on screen has no year it was completely drawn for (" & _
                    shownYear & "); nothing saved."
        Exit Sub
    End If
    SaveBudgetForYear shownYear
    Exit Sub

SaveFail:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "SaveGridShown error: " & errNum & " - " & errDesc
End Sub

' ============================================================
' SAVE BUDGET TO TABLE
' ============================================================

Public Sub SaveBudgetToTable()
    ' The Save Budget button, leaving the sheet and the grid's own redraw:
    ' the grid is saved under the Budget Year it shows.
    Dim budgetYear As Long
    Dim errNum As Long, errDesc As String
    On Error GoTo SaveFail
    budgetYear = 0
    If IsNumeric(Range(AB_YEAR).Value) Then budgetYear = CLng(Range(AB_YEAR).Value)
    SaveBudgetForYear budgetYear
    Exit Sub

SaveFail:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "SaveBudgetToTable error: " & errNum & " - " & errDesc
    SetStatus "Saving the budget didn't complete because of an unexpected error (" & _
              modFinance.ErrorDetail(errNum, errDesc) & ").", True
End Sub

Private Sub SaveBudgetForYear(ByVal budgetYear As Long)

    Dim wsBM As Worksheet
    Dim wsBudget As Worksheet
    Dim tblBudget As ListObject
    Dim dataStart As Range
    Dim baseCol As Long
    Dim r As Long, m As Long
    Dim lastRow As Long
    Dim catID As String
    Dim budgetAmt As Double
    Dim changeCount As Long
    Dim budgetWasProtected As Boolean
    Dim openFrom As Long
    Dim errNum As Long
    Dim errDesc As String

    On Error GoTo ErrorHandler

    Set wsBM = ThisWorkbook.Worksheets("Budgeting")

    If Not BudgetYearAllowed(budgetYear) Then
        SetStatus "Invalid budget year.", True
        Exit Sub
    End If

    ' Only a grid completely drawn for this year is saved
    Dim shownYear As Long
    shownYear = GridYear()
    If shownYear <> -1 And shownYear <> budgetYear Then
        Debug.Print "SaveBudgetForYear: the grid shows " & shownYear & _
                    " (0 = not completely drawn), not " & budgetYear & "; not saved."
        ' Said in a box as well: leaving the sheet is one way here, and the
        ' status line would then be on a sheet no longer showing
        Dim notSavedText As String
        notSavedText = "Your budget changes were not saved:  the grid on screen was not drawn for " & _
                       budgetYear & ".  Choose the Budget Year again to draw it, and then make " & _
                       "your changes again."
        SetStatus notSavedText, True
        MsgBox notSavedText, vbExclamation, "Budgeting"
        Exit Sub
    End If

    modFinance.BeginBatch

    ' Months a rollover archived are never saved: their cells show the
    ' archived amounts, and a live row beside an archived one would be
    ' counted twice. A year archived whole has nothing to save.
    openFrom = FirstOpenBudgetMonth(budgetYear)
    If openFrom > 12 Then
        modFinance.EndBatch
        SetStatus ArchivedYearText(budgetYear), True
        Exit Sub
    End If

    Set wsBudget = ThisWorkbook.Worksheets("data_budget")
    Set tblBudget = wsBudget.ListObjects("tbl_Budget")

    budgetWasProtected = wsBudget.ProtectContents
    If budgetWasProtected Then wsBudget.Unprotect Password:=""

    Set dataStart = Range(AB_DATA_START)
    baseCol = dataStart.Column
    lastRow = FindLastDataRow(wsBM, dataStart)

    ' --- Build lookup of existing budget rows for this year ---
    Dim existingRows As Object
    Set existingRows = CreateObject("Scripting.Dictionary")

    Dim colBID As Long, colBCatID As Long, colBYear As Long, colBMonth As Long
    Dim colBAmount As Long, colBIsActive As Long
    colBID = tblBudget.ListColumns("BudgetID").Index
    colBCatID = tblBudget.ListColumns("CategoryID").Index
    colBYear = tblBudget.ListColumns("BudgetYear").Index
    colBMonth = tblBudget.ListColumns("BudgetMonth").Index
    colBAmount = tblBudget.ListColumns("BudgetAmount").Index
    colBIsActive = tblBudget.ListColumns("IsActive").Index

    ' The budget rows are read in one block for both passes below
    Dim budBody As Variant
    Dim budRows As Long
    budBody = modFinance.ReadTableBody(tblBudget)
    budRows = 0
    If IsArray(budBody) Then budRows = UBound(budBody, 1)

    Dim i As Long
    For i = 1 To budRows
        If CLng(Nz(budBody(i, colBYear), 0)) = budgetYear Then
            Dim bKey As String
            bKey = Nz(budBody(i, colBCatID), "") & "|" & _
                   CLng(Nz(budBody(i, colBMonth), 0))
            existingRows(bKey) = i
        End If
    Next i

    ' --- Compute next BudgetID once (avoid O(n^2) per-row lookup) ---
    Dim nextIDSeq As Long
    nextIDSeq = 0
    For i = 1 To budRows
        Dim cidVal As String
        cidVal = Nz(budBody(i, colBID), "")
        If Left(cidVal, 4) = "BDG-" Then
            On Error Resume Next
            Dim np As Long: np = CLng(Mid(cidVal, 5))
            If Err.Number = 0 And np > nextIDSeq Then nextIDSeq = np
            Err.Clear
            On Error GoTo ErrorHandler
        End If
    Next i
    ' A number issued before, even one a delete freed, is never issued again
    If modFinance.LastIDIssued("BDG-") > nextIDSeq Then nextIDSeq = modFinance.LastIDIssued("BDG-")

    changeCount = 0
    Dim notNumberList As Collection
    Set notNumberList = New Collection

    For r = dataStart.row To lastRow
        catID = Nz(wsBM.Cells(r, baseCol + COL_CATID).Value, "")
        If catID = "" Then GoTo NextGridRow
        If Left(catID, 2) = "##" Then GoTo NextGridRow

        For m = openFrom To 12
            Dim budgetCol As Long
            budgetCol = baseCol + COL_FIRST_BUDGET + (m - 1) * 2
            ' A locked Budgeted cell was drawn as an archived month; its
            ' amount is the archive's and is never saved as a live row.
            If wsBM.Cells(r, budgetCol).Locked Then GoTo NextSaveMonth
            ' A Budgeted cell that holds anything but a number (e.g. letters
            ' typed in it) is not saved: any amount saved before is
            ' kept, and the user is told which after the save.
            If modFinance.NotANumber(wsBM.Cells(r, budgetCol).Value) Then
                notNumberList.Add Trim(CStr(Nz(wsBM.Cells(r, baseCol + COL_NAME).Value, ""))) & _
                                  " - " & Format(DateSerial(budgetYear, m, 1), "mmmm yyyy")
                GoTo NextSaveMonth
            End If
            budgetAmt = modFinance.AsMoney(CDblSafe(wsBM.Cells(r, budgetCol).Value))   ' Money boundary: user-typed

            Dim lookupKey As String
            lookupKey = catID & "|" & m

            If existingRows.Exists(lookupKey) Then
                ' An existing row is written only when its amount changed
                ' (zero erases an amount saved before), so a visit that
                ' changed nothing rewrites nothing.
                Dim rowIdx As Long
                rowIdx = existingRows(lookupKey)
                If modFinance.AsMoney(CDblSafe(budBody(rowIdx, colBAmount))) <> budgetAmt Then
                    tblBudget.ListRows(rowIdx).Range.Cells(1, colBAmount).Value = budgetAmt
                    changeCount = changeCount + 1
                End If
            Else
                ' New row only when value is non-zero -- skip writing
                ' "0.00 = no entry" rows that bloat the table.
                If budgetAmt <> 0 Then
                    nextIDSeq = nextIDSeq + 1
                    Dim newRow As ListRow
                    Set newRow = tblBudget.ListRows.Add
                    With newRow.Range
                        .Cells(1, colBID).Value = "BDG-" & Format(nextIDSeq, "000000")
                        .Cells(1, colBCatID).Value = catID
                        .Cells(1, colBYear).Value = budgetYear
                        .Cells(1, colBMonth).Value = m
                        .Cells(1, colBAmount).Value = budgetAmt
                        .Cells(1, colBIsActive).Value = True
                    End With
                    changeCount = changeCount + 1
                End If
            End If
NextSaveMonth:
            Next m
NextGridRow:
    Next r

    If nextIDSeq > 0 Then modFinance.NoteIDIssued "BDG-", nextIDSeq
    If budgetWasProtected Then wsBudget.Protect Password:="", UserInterfaceOnly:=True
    modFinance.EndBatch

    If changeCount = 0 Then
        SetStatus "No budget changes to save for " & budgetYear & ".", False
    Else
        SetStatus "Saved " & modFinance.CountText(changeCount, "budget change", "budget changes") & _
                  " for " & budgetYear & ".", False
    End If
    If notNumberList.count > 0 Then ShowBudgetNotNumbers notNumberList

    Exit Sub

ErrorHandler:
    errNum = Err.Number
    errDesc = Err.description
    On Error Resume Next
    If budgetWasProtected Then wsBudget.Protect Password:="", UserInterfaceOnly:=True
    modFinance.EndBatch
    Debug.Print "SaveBudgetForYear error: " & errNum & " - " & errDesc
    SetStatus "Saving the budget didn't complete because of an unexpected error (" & _
              modFinance.ErrorDetail(errNum, errDesc) & ").", True
End Sub

' ------------------------------------------------------------
' ShowBudgetNotNumbers - tells the user which Budgeted cells the save left
' out because they hold anything but a number ("<category> - <month>
' <year>", the first ten listed); each keeps any amount saved before.
' ------------------------------------------------------------
Private Sub ShowBudgetNotNumbers(cellList As Collection)
    Dim msg As String, k As Long
    If cellList.count = 1 Then
        msg = "The Budgeted amount for " & cellList(1) & " is not a number, so it was not " & _
              "saved; any amount saved before is kept."
    Else
        msg = "These Budgeted amounts are not numbers, so they were not saved; any amounts " & _
              "saved before are kept:" & vbCrLf
        For k = 1 To cellList.count
            If k > 10 Then
                msg = msg & vbCrLf & "...and " & (cellList.count - 10) & " more."
                Exit For
            End If
            msg = msg & vbCrLf & cellList(k)
        Next k
    End If
    For k = 1 To cellList.count
        Debug.Print "SaveBudgetToTable: not a number, not saved: " & cellList(k)
    Next k
    MsgBox msg, vbExclamation, "Budgeting"
End Sub

' ============================================================
' FILL ACROSS
' ============================================================

Public Sub FillAcross()

    Dim wsBM As Worksheet
    Dim sel As Range
    Dim selCol As Long, selRow As Long
    Dim baseCol As Long, selOffset As Long
    Dim sourceValue As Double
    Dim m As Long, targetCol As Long
    Dim wasProtected As Boolean
    Dim budgetYear As Long
    Dim openFrom As Long
    Dim errNum As Long
    Dim errDesc As String

    On Error GoTo ErrorHandler

    Set wsBM = ThisWorkbook.Worksheets("Budgeting")
    baseCol = GridBaseCol()
    ' A selection of several cells fills from its first cell, as one cell
    ' would; anything but cells is not a budget cell.
    If TypeName(Selection) <> "Range" Then SetStatus "Select a budget cell first.", True: Exit Sub
    Set sel = Selection.Cells(1, 1)

    selCol = sel.Column
    selRow = sel.row

    ' Rows above the grid (the column headings) are not category rows
    If selRow < Range(AB_DATA_START).row Then
        SetStatus "Select a category row.", True: Exit Sub
    End If

    ' Monthly Budget cells sit at even offsets COL_FIRST_BUDGET,
    ' COL_FIRST_BUDGET+2, ..., COL_FIRST_BUDGET+22 from the anchor
    ' (the month-budget columns).  Odd offsets in that band are Actuals.
    selOffset = selCol - baseCol
    If selOffset < COL_FIRST_BUDGET Or selOffset > COL_FIRST_BUDGET + 22 _
       Or ((selOffset - COL_FIRST_BUDGET) Mod 2 <> 0) Then
        SetStatus "Select a monthly Budget cell (not Actual).", True: Exit Sub
    End If

    Dim catID As String
    catID = Nz(wsBM.Cells(selRow, baseCol + COL_CATID).Value, "")
    If catID = "" Or Left(catID, 2) = "##" Then
        SetStatus "Select a category row.", True: Exit Sub
    End If

    ' Archived months are never filled; the selected cell may be one
    ' (its amount is then copied into the open months after it).
    budgetYear = CLng(Range(AB_YEAR).Value)
    openFrom = FirstOpenBudgetMonth(budgetYear)
    If openFrom > 12 Then SetStatus ArchivedYearText(budgetYear), True: Exit Sub

    If modFinance.NotANumber(sel.Cells(1, 1).Value) Then
        SetStatus "The selected Budgeted amount must be a number.", True: Exit Sub
    End If
    sourceValue = CDblSafe(sel.Cells(1, 1).Value)
    wasProtected = wsBM.ProtectContents
    If wasProtected Then wsBM.Unprotect Password:=""

    Dim fillCount As Long: fillCount = 0
    ' Budget col for month m: baseCol + COL_FIRST_BUDGET + (m-1)*2
    For m = openFrom To 12
        targetCol = baseCol + COL_FIRST_BUDGET + (m - 1) * 2
        If targetCol > selCol Then
            wsBM.Cells(selRow, targetCol).Value = sourceValue
            fillCount = fillCount + 1
        End If
    Next m

    If wasProtected Then wsBM.Protect Password:="", UserInterfaceOnly:=True
    SetStatus "Filled " & Format(sourceValue, "#,##0.00") & " across " & _
              modFinance.CountText(fillCount, "month", "months") & ".", False
    Exit Sub

ErrorHandler:
    errNum = Err.Number
    errDesc = Err.description
    On Error Resume Next
    If wasProtected Then wsBM.Protect Password:="", UserInterfaceOnly:=True
    Debug.Print "FillAcross error: " & errNum & " - " & errDesc
    SetStatus "Fill Across didn't complete because of an unexpected error (" & _
              modFinance.ErrorDetail(errNum, errDesc) & ").", True
End Sub

' ============================================================
' DISTRIBUTE YEARLY
' ============================================================

Public Sub DistributeYearly()

    Dim wsBM As Worksheet
    Dim sel As Range
    Dim selRow As Long
    Dim baseCol As Long
    Dim yearlyTotal As Double, monthlyAmount As Double, remainder As Double
    Dim m As Long, targetCol As Long
    Dim wasProtected As Boolean
    Dim currentTotal As Double
    Dim inputVal As String
    Dim budgetYear As Long
    Dim openFrom As Long, openCount As Long
    Dim promptText As String
    Dim errNum As Long
    Dim errDesc As String

    On Error GoTo ErrorHandler

    Set wsBM = ThisWorkbook.Worksheets("Budgeting")
    baseCol = GridBaseCol()
    If TypeName(Selection) <> "Range" Then SetStatus "Select a category row.", True: Exit Sub
    Set sel = Selection

    selRow = sel.row
    ' Rows above the grid (the column headings) are not category rows
    If selRow < Range(AB_DATA_START).row Then
        SetStatus "Select a category row.", True: Exit Sub
    End If
    Dim catID As String
    catID = Nz(wsBM.Cells(selRow, baseCol + COL_CATID).Value, "")
    If catID = "" Or Left(catID, 2) = "##" Then
        SetStatus "Select a category row.", True: Exit Sub
    End If

    ' The amount is spread over the months a rollover has not archived.
    budgetYear = CLng(Range(AB_YEAR).Value)
    openFrom = FirstOpenBudgetMonth(budgetYear)
    If openFrom > 12 Then SetStatus ArchivedYearText(budgetYear), True: Exit Sub
    openCount = 13 - openFrom

    ' The prompt is pre-filled with the current total of those months
    If openFrom = 1 Then
        currentTotal = CDblSafe(wsBM.Cells(selRow, baseCol + COL_YEAR_BUDGET).Value)
        promptText = "Enter yearly budget to distribute across 12 months:"
    Else
        currentTotal = 0
        For m = openFrom To 12
            currentTotal = currentTotal + CDblSafe(wsBM.Cells(selRow, baseCol + COL_FIRST_BUDGET + (m - 1) * 2).Value)
        Next m
        currentTotal = modFinance.AsMoney(currentTotal)
        promptText = "Enter the budget to distribute across " & OpenSpanText(openFrom) & _
                     " (" & ArchivedSpanText(openFrom, budgetYear) & _
                     IIf(openFrom = 2, " is", " are") & " archived):"
    End If

    ' The pre-filled amount has no thousands separator, so it reads back
    ' as the same number whatever the region's separators.
    inputVal = InputBox(promptText, "Distribute Yearly Budget", Format(currentTotal, "0.00"))
    If inputVal = "" Then Exit Sub
    If Not IsNumeric(inputVal) Then SetStatus "Invalid amount.", True: Exit Sub
    yearlyTotal = modFinance.AsMoney(inputVal)   ' Money boundary: user-typed

    If yearlyTotal = 0 Then
        SetStatus "No amount to distribute.", True
        Exit Sub
    End If

    monthlyAmount = modFinance.AsMoney(yearlyTotal / openCount)
    remainder = modFinance.AsMoney(yearlyTotal - (monthlyAmount * openCount))

    wasProtected = wsBM.ProtectContents
    If wasProtected Then wsBM.Unprotect Password:=""

    For m = openFrom To 12
        targetCol = baseCol + COL_FIRST_BUDGET + (m - 1) * 2
        wsBM.Cells(selRow, targetCol).Value = IIf(m = 12, modFinance.AsMoney(monthlyAmount + remainder), monthlyAmount)
    Next m

    If wasProtected Then wsBM.Protect Password:="", UserInterfaceOnly:=True
    If openFrom = 1 Then
        SetStatus "Distributed " & Format(yearlyTotal, "#,##0.00") & " (" & Format(monthlyAmount, "#,##0.00") & "/mo).", False
    Else
        SetStatus "Distributed " & Format(yearlyTotal, "#,##0.00") & " across " & OpenSpanText(openFrom) & _
                  " (" & Format(monthlyAmount, "#,##0.00") & "/mo); " & ArchivedSpanText(openFrom, budgetYear) & _
                  IIf(openFrom = 2, " is", " are") & " archived and did not change.", False
    End If
    Exit Sub

ErrorHandler:
    errNum = Err.Number
    errDesc = Err.description
    On Error Resume Next
    If wasProtected Then wsBM.Protect Password:="", UserInterfaceOnly:=True
    Debug.Print "DistributeYearly error: " & errNum & " - " & errDesc
    SetStatus "Distribute didn't complete because of an unexpected error (" & _
              modFinance.ErrorDetail(errNum, errDesc) & ").", True
End Sub

' ============================================================
' SUGGEST AMOUNT
' ============================================================
' The grid budgets twelve months, so a suggestion is a month-by-month
' pattern: a bill paid twice a year belongs in its two months, a
' monthly expense in all twelve, a paycheck every other week in two
' or three paydays a month. Clicking the Suggest Amount button reads
' the category's evidence - its last 12 full months (live and
' archived) and the scheduled transactions that use it - proposes a
' basis, and opens the panel of hidden rows above the grid
' (AB_SuggestPanel), where the user confirms or changes the basis,
' the first month and the amount; Apply writes the pattern, Cancel
' closes the panel. The six bases are the Budget_Basis dropdown list
' on data_lists; the code matches them by these names:
'   Scheduled series  each month as the category's scheduled
'                     transactions will post in it
'   Last 12 months    each month as it was a year earlier
'   Monthly           the amount in every month
'   Quarterly, Twice Yearly, Yearly
'                     the amount in the first month and every 3, 6 or
'                     12 months from it within the year
' The panel's cells are found by their names when the code runs, so
' they may sit anywhere on the sheet; while a name is missing the code
' says so and does nothing. PopulateBudgetGrid hides and clears the
' panel, so a year change and both builds leave it closed and empty.

Public Sub SuggestFromHistory()
    ' Opens the Suggest Amount panel for the category on the selected
    ' row, filled with the evidence found and the proposed basis.
    Dim wsBM As Worksheet
    Dim sel As Range
    Dim selRow As Long
    Dim baseCol As Long
    Dim catID As String, catName As String
    Dim budgetYear As Long
    Dim rd As SuggestReading
    Dim basis As String
    Dim firstMonth As Long
    Dim amount As Variant
    Dim infotext As String
    Dim missingName As String
    Dim inBatch As Boolean

    On Error GoTo ErrorHandler

    Set wsBM = ThisWorkbook.Worksheets("Budgeting")
    baseCol = GridBaseCol()
    Set sel = Selection
    If sel Is Nothing Then SetStatus "Select a category row first.", True: Exit Sub
    selRow = sel.Cells(1, 1).row
    If selRow < Range(AB_DATA_START).row Then
        SetStatus "Select a category row.", True: Exit Sub
    End If

    catID = Nz(wsBM.Cells(selRow, baseCol + COL_CATID).Value, "")
    If catID = "" Or Left(catID, 2) = "##" Then
        SetStatus "Select a category row.", True: Exit Sub
    End If
    catName = Trim$(CStr(Nz(wsBM.Cells(selRow, baseCol + COL_NAME).Value, "")))

    If Not SuggestPanelReady(missingName) Then
        SetStatus "The Suggest Amount panel is not set up on this sheet (named cell " & _
                  missingName & " is missing).", True
        Exit Sub
    End If

    budgetYear = CLng(Range(AB_YEAR).Value)
    If FirstOpenBudgetMonth(budgetYear) > 12 Then
        SetStatus ArchivedYearText(budgetYear), True
        Exit Sub
    End If

    ReadSuggestEvidence catID, catName, budgetYear, rd
    ChooseSuggestBasis rd, basis, firstMonth, amount, infotext

    modFinance.BeginBatch
    inBatch = True
    modFinance.UnprotectSheet wsBM

    modFinance.NamedCellOrNothing(AB_SUGGEST_CATID).Value = catID
    modFinance.NamedCellOrNothing(AB_SUGGEST_INFO).Value = infotext
    modFinance.NamedCellOrNothing(AB_SUGGEST_BASIS).Value = basis
    If firstMonth >= 1 And firstMonth <= 12 Then
        modFinance.NamedCellOrNothing(AB_SUGGEST_MONTH).Value = MonthNameFor(firstMonth)
    Else
        modFinance.NamedCellOrNothing(AB_SUGGEST_MONTH).ClearContents
    End If
    If IsEmpty(amount) Then
        modFinance.NamedCellOrNothing(AB_SUGGEST_AMOUNT).ClearContents
    Else
        modFinance.NamedCellOrNothing(AB_SUGGEST_AMOUNT).Value = modFinance.AsMoney(amount)
    End If
    SetSuggestPanelVisible wsBM, True

    modFinance.ReprotectSheet wsBM
    modFinance.EndBatch
    inBatch = False

    SetStatus "Suggest Amount for " & catName & ":  check the choices above the grid, " & _
              "then click Apply or Cancel.", False
    On Error Resume Next
    modFinance.NamedCellOrNothing(AB_SUGGEST_BASIS).Select
    On Error GoTo 0
    Exit Sub

ErrorHandler:
    Dim errNum As Long
    Dim errDesc As String
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "SuggestFromHistory error: " & errNum & " - " & errDesc
    On Error Resume Next
    modFinance.ReprotectSheet wsBM
    If inBatch Then modFinance.EndBatch
    SetStatus "Suggest Amount didn't complete because of an unexpected error (" & _
              modFinance.ErrorDetail(errNum, errDesc) & ").", True
End Sub

Public Sub ApplySuggestedBudget()
    ' The panel's Apply button: writes the chosen pattern into the
    ' category's monthly Budgeted cells for the displayed year. The
    ' months written are the current month and later (all twelve in a
    ' year that has not started) and any earlier month that is empty,
    ' never a month a rollover archived; within those months the
    ' pattern's months get the amount and the others are cleared, so an
    ' earlier flat fill does not sit beside a twice-yearly one. Budgeted
    ' amounts already entered are replaced only after the user agrees.
    Dim wsBM As Worksheet
    Dim baseCol As Long
    Dim catID As String, catName As String
    Dim catRow As Long
    Dim budgetYear As Long
    Dim basis As String
    Dim firstMonth As Long
    Dim amountV As Variant
    Dim amount As Double
    Dim rd As SuggestReading
    Dim target() As Variant
    Dim errText As String
    Dim m As Long, targetCol As Long
    Dim cellAmt As Double
    Dim firstOpenMonth As Long
    Dim inScope As Boolean, changed As Boolean
    Dim writeMonth(1 To 12) As Boolean
    Dim filledMonth() As Boolean
    Dim clearedMonth() As Boolean
    Dim archHitMonth() As Boolean
    Dim archHitCount As Long
    Dim archNote As String
    Dim scopeCount As Long, changeCount As Long, replaceCount As Long
    Dim filledCount As Long, clearedCount As Long
    Dim missingName As String
    Dim kindWord As String
    Dim msg As String
    Dim inBatch As Boolean
    Dim todayDate As Date
    Dim openFrom As Long

    On Error GoTo ErrorHandler

    Set wsBM = ThisWorkbook.Worksheets("Budgeting")
    baseCol = GridBaseCol()

    If Not SuggestPanelReady(missingName) Then
        SetStatus "The Suggest Amount panel is not set up on this sheet (named cell " & _
                  missingName & " is missing).", True
        Exit Sub
    End If

    catID = Trim$(CStr(Nz(modFinance.NamedCellOrNothing(AB_SUGGEST_CATID).Value, "")))
    If catID = "" Then
        SetStatus "Click Suggest Amount on a category row first.", True
        Exit Sub
    End If

    catRow = FindCategoryGridRow(wsBM, catID)
    If catRow = 0 Then
        SetStatus "That category's row is no longer on the grid (the budget year changed).  " & _
                  "Click Suggest Amount on the row again.", True
        Exit Sub
    End If
    catName = Trim$(CStr(Nz(wsBM.Cells(catRow, baseCol + COL_NAME).Value, "")))

    budgetYear = CLng(Range(AB_YEAR).Value)
    openFrom = FirstOpenBudgetMonth(budgetYear)
    If openFrom > 12 Then
        SetStatus ArchivedYearText(budgetYear), True
        Exit Sub
    End If
    basis = Trim$(CStr(Nz(modFinance.NamedCellOrNothing(AB_SUGGEST_BASIS).Value, "")))
    If basis = "" Then
        SetStatus "Choose how to budget " & catName & " in the Basis dropdown, then click Apply.", True
        Exit Sub
    End If

    amountV = Nz(modFinance.NamedCellOrNothing(AB_SUGGEST_AMOUNT).Value, "")
    amount = 0
    If isError(amountV) Then
        SetStatus "Enter the budgeted amount as a number.", True
        Exit Sub
    End If
    If CStr(amountV) <> "" Then
        If Not IsNumeric(amountV) Then
            SetStatus "Enter the budgeted amount as a number.", True
            Exit Sub
        End If
        amount = modFinance.AsMoney(amountV)
    End If
    firstMonth = MonthNumberFromName(CStr(Nz(modFinance.NamedCellOrNothing(AB_SUGGEST_MONTH).Value, "")))

    ReDim target(1 To 12)
    ' The evidence is read again here so a scheduled or historical basis
    ' reflects the displayed year and today's tables, not the panel's
    ' opening moment.
    ReadSuggestEvidence catID, catName, budgetYear, rd
    If Not BuildSuggestTargets(rd, basis, firstMonth, amount, target, errText) Then
        SetStatus errText, True
        Exit Sub
    End If
    kindWord = IIf(rd.catIsIncome, "income", "spending")
    ReDim filledMonth(1 To 12)
    ReDim clearedMonth(1 To 12)
    ReDim archHitMonth(1 To 12)

    ' The months in scope: the current month and later (every month of
    ' a year that has not started); an earlier month only when empty.
    todayDate = CDate(ThisWorkbook.names("Config_TodayNonVol").RefersToRange.Value)
    If budgetYear > Year(todayDate) Then
        firstOpenMonth = 1
    ElseIf budgetYear = Year(todayDate) Then
        firstOpenMonth = Month(todayDate)
    Else
        firstOpenMonth = 13
    End If

    scopeCount = 0: changeCount = 0: replaceCount = 0
    filledCount = 0: clearedCount = 0: archHitCount = 0
    For m = 1 To 12
        writeMonth(m) = False: filledMonth(m) = False: clearedMonth(m) = False
        archHitMonth(m) = False
        targetCol = baseCol + COL_FIRST_BUDGET + (m - 1) * 2
        cellAmt = modFinance.AsMoney(CDblSafe(wsBM.Cells(catRow, targetCol).Value))
        If m < openFrom Then
            ' An archived month is never written; one the pattern puts an
            ' amount in is named in the message.
            inScope = False
            If Not IsEmpty(target(m)) Then archHitMonth(m) = True: archHitCount = archHitCount + 1
        Else
            inScope = (m >= firstOpenMonth) Or (cellAmt = 0)
        End If
        If inScope Then
            scopeCount = scopeCount + 1
            If IsEmpty(target(m)) Then
                changed = (cellAmt <> 0)
                If changed Then clearedMonth(m) = True: clearedCount = clearedCount + 1
            Else
                changed = (modFinance.AsMoney(target(m)) <> cellAmt)
                filledMonth(m) = True: filledCount = filledCount + 1
            End If
            If changed Then
                writeMonth(m) = True
                changeCount = changeCount + 1
                If cellAmt <> 0 Then replaceCount = replaceCount + 1
            End If
        End If
    Next m

    archNote = ""
    If archHitCount = 1 Then
        archNote = "  " & MonthListText(archHitMonth) & " " & budgetYear & _
                   " is archived by a rollover and was not changed."
    ElseIf archHitCount > 1 Then
        archNote = "  " & MonthListText(archHitMonth) & " " & budgetYear & _
                   " are archived by a rollover and were not changed."
    End If

    If scopeCount = 0 Then
        SetStatus "Nothing changed:  every " & IIf(openFrom > 1, "open ", "") & "month of " & budgetYear & _
                  " has passed and already has a budgeted amount." & archNote, False
        Exit Sub
    End If
    If changeCount = 0 Then
        If archHitCount > 0 Then
            SetStatus "Nothing changed:  the budgeted amounts for " & catName & " in the open months of " & _
                      budgetYear & " already match this suggestion." & archNote, False
        Else
            SetStatus "Nothing changed:  the budgeted amounts for " & catName & " in " & budgetYear & _
                      " already match this suggestion.", False
        End If
        Exit Sub
    End If

    If replaceCount > 0 Then
        msg = "Assign the suggested budgeted amounts to " & catName & " for " & budgetYear & "?" & _
              vbCrLf & vbCrLf & "This replaces the budgeted amounts already entered in " & _
              replaceCount & IIf(replaceCount = 1, " month.", " months.")
        If MsgBox(msg, vbYesNo + vbQuestion, "Suggest Amount") = vbNo Then
            SetStatus "Suggest Amount canceled; no budgeted amounts changed.", False
            Exit Sub
        End If
    End If

    modFinance.BeginBatch
    inBatch = True
    modFinance.UnprotectSheet wsBM

    For m = 1 To 12
        If writeMonth(m) Then
            targetCol = baseCol + COL_FIRST_BUDGET + (m - 1) * 2
            If IsEmpty(target(m)) Then
                wsBM.Cells(catRow, targetCol).ClearContents
            Else
                wsBM.Cells(catRow, targetCol).Value = modFinance.AsMoney(target(m))
            End If
        End If
    Next m

    SetSuggestPanelVisible wsBM, False
    ClearSuggestPanel wsBM

    modFinance.ReprotectSheet wsBM
    modFinance.EndBatch
    inBatch = False

    Select Case basis
        Case BASIS_SCHEDULED
            msg = "Assigned budgeted amounts for " & catName & " in " & MonthListText(filledMonth) & _
                  " from your existing scheduled transactions."
        Case BASIS_LAST12
            msg = "Assigned budgeted amounts for " & catName & " in " & MonthListText(filledMonth) & _
                  " from its last 12 months of " & kindWord & "."
        Case BASIS_MONTHLY
            msg = "Assigned " & Format(amount, "#,##0.00") & " as the monthly budgeted amount for " & _
                  catName & " (" & MonthListText(filledMonth) & ")."
        Case Else
            msg = "Assigned " & Format(amount, "#,##0.00") & " as the " & basis & _
                  " budgeted amount for " & catName & " in " & MonthListText(filledMonth) & "."
    End Select
    If filledCount = 0 Then
        msg = "Cleared the budgeted amounts for " & catName & " in " & MonthListText(clearedMonth) & "."
    ElseIf clearedCount > 0 Then
        msg = msg & "  Cleared " & MonthListText(clearedMonth) & "."
    End If
    SetStatus msg & archNote, False

    On Error Resume Next
    wsBM.Cells(catRow, baseCol + COL_FIRST_BUDGET).Select
    On Error GoTo 0
    Exit Sub

ErrorHandler:
    Dim errNum As Long
    Dim errDesc As String
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "ApplySuggestedBudget error: " & errNum & " - " & errDesc
    On Error Resume Next
    modFinance.ReprotectSheet wsBM
    If inBatch Then modFinance.EndBatch
    SetStatus "Apply didn't complete because of an unexpected error (" & _
              modFinance.ErrorDetail(errNum, errDesc) & ").", True
End Sub

Public Sub CancelSuggestedBudget()
    ' The panel's Cancel button: closes the panel and changes nothing.
    Dim wsBM As Worksheet
    Dim baseCol As Long
    Dim catID As String
    Dim catRow As Long
    Dim inBatch As Boolean

    On Error GoTo ErrorHandler

    Set wsBM = ThisWorkbook.Worksheets("Budgeting")
    baseCol = GridBaseCol()
    catID = ""
    If Not modFinance.NamedCellOrNothing(AB_SUGGEST_CATID) Is Nothing Then
        catID = Trim$(CStr(Nz(modFinance.NamedCellOrNothing(AB_SUGGEST_CATID).Value, "")))
    End If
    catRow = 0
    If catID <> "" Then catRow = FindCategoryGridRow(wsBM, catID)

    modFinance.BeginBatch
    inBatch = True
    modFinance.UnprotectSheet wsBM
    HideSuggestPanel wsBM
    modFinance.ReprotectSheet wsBM
    modFinance.EndBatch
    inBatch = False

    SetStatus "Suggest Amount canceled; no budgeted amounts changed.", False
    On Error Resume Next
    If catRow > 0 Then
        wsBM.Cells(catRow, baseCol + COL_FIRST_BUDGET).Select
    Else
        Range(AB_FREEZE).Select
    End If
    On Error GoTo 0
    Exit Sub

ErrorHandler:
    Dim errNum As Long
    Dim errDesc As String
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "CancelSuggestedBudget error: " & errNum & " - " & errDesc
    On Error Resume Next
    modFinance.ReprotectSheet wsBM
    If inBatch Then modFinance.EndBatch
    SetStatus "Cancel didn't complete because of an unexpected error (" & _
              modFinance.ErrorDetail(errNum, errDesc) & ").", True
End Sub

Private Function SuggestPanelReady(ByRef missingName As String) As Boolean
    ' True when every named cell the panel needs exists; otherwise the
    ' first missing name. Asked of the workbook's name list, never by
    ' trapping a failed use.
    Dim panelNames As Variant
    Dim i As Long

    SuggestPanelReady = False
    missingName = ""
    If modFinance.NamedRangeOrNothing(AB_SUGGEST_PANEL) Is Nothing Then
        missingName = AB_SUGGEST_PANEL
        Exit Function
    End If
    panelNames = Array(AB_SUGGEST_INFO, AB_SUGGEST_BASIS, AB_SUGGEST_MONTH, _
                       AB_SUGGEST_AMOUNT, AB_SUGGEST_CATID)
    For i = LBound(panelNames) To UBound(panelNames)
        If modFinance.NamedCellOrNothing(CStr(panelNames(i))) Is Nothing Then
            missingName = CStr(panelNames(i))
            Exit Function
        End If
    Next i
    If modFinance.NamedRangeOrNothing(MONTH_NAMES) Is Nothing Then
        missingName = MONTH_NAMES
        Exit Function
    End If
    SuggestPanelReady = True
End Function

Private Sub HideSuggestPanel(ws As Worksheet)
    ' Closes and empties the panel. Safe before the panel exists and
    ' safe under BeginBatch; the caller holds the sheet unprotected.
    Dim missingName As String
    If Not SuggestPanelReady(missingName) Then
        Debug.Print "modBudget.HideSuggestPanel: " & missingName & " not defined; panel left alone."
        Exit Sub
    End If
    SetSuggestPanelVisible ws, False
    ClearSuggestPanel ws
End Sub

Private Sub SetSuggestPanelVisible(ws As Worksheet, ByVal show As Boolean)
    ' The one place the panel's rows and its two buttons are shown or
    ' hidden. The buttons are the shapes whose top-left cell sits in
    ' the panel's rows, whatever they are named. The caller holds the
    ' sheet unprotected.
    Dim panel As Range, shp As Shape
    Dim firstRow As Long, lastRow As Long, shpRow As Long

    Set panel = modFinance.NamedRangeOrNothing(AB_SUGGEST_PANEL)
    If panel Is Nothing Then
        Debug.Print "modBudget.SetSuggestPanelVisible: " & AB_SUGGEST_PANEL & " not defined."
        Exit Sub
    End If
    firstRow = panel.row
    lastRow = panel.row + panel.Rows.count - 1

    panel.EntireRow.Hidden = Not show
    For Each shp In ws.Shapes
        shpRow = 0
        On Error Resume Next
        shpRow = shp.TopLeftCell.row
        On Error GoTo 0
        If shpRow >= firstRow And shpRow <= lastRow Then shp.visible = show
    Next shp
    ' The form's rows changed: whether it stays frozen above the grid is
    ' decided again for the window.
    modView.FitFreezeToWindow ws
End Sub

Private Sub ClearSuggestPanel(ws As Worksheet)
    ' Empties the panel's five cells. The caller holds the sheet
    ' unprotected; a merged cell is cleared through its anchor.
    Dim panelNames As Variant
    Dim i As Long
    Dim cell As Range

    panelNames = Array(AB_SUGGEST_INFO, AB_SUGGEST_BASIS, AB_SUGGEST_MONTH, _
                       AB_SUGGEST_AMOUNT, AB_SUGGEST_CATID)
    For i = LBound(panelNames) To UBound(panelNames)
        Set cell = modFinance.NamedCellOrNothing(CStr(panelNames(i)))
        If cell Is Nothing Then
            Debug.Print "modBudget.ClearSuggestPanel: " & panelNames(i) & " not defined; not cleared."
        ElseIf cell.MergeCells Then
            cell.MergeArea.ClearContents
        Else
            cell.ClearContents
        End If
    Next i
End Sub

Private Function FindCategoryGridRow(ws As Worksheet, ByVal catID As String) As Long
    ' The grid row that carries this CategoryID in the hidden marker
    ' column, or 0 when the displayed year's grid has no such row.
    Dim dataStart As Range
    Dim baseCol As Long
    Dim r As Long, lastRow As Long

    FindCategoryGridRow = 0
    If catID = "" Then Exit Function
    Set dataStart = Range(AB_DATA_START)
    baseCol = dataStart.Column
    lastRow = FindLastDataRow(ws, dataStart)
    For r = dataStart.row To lastRow
        If CStr(Nz(ws.Cells(r, baseCol + COL_CATID).Value, "")) = catID Then
            FindCategoryGridRow = r
            Exit Function
        End If
    Next r
End Function

Private Sub ReadSuggestEvidence(ByVal catID As String, ByVal catName As String, _
                                ByVal budgetYear As Long, ByRef rd As SuggestReading)
    ' Fills rd: the category's net for each of the last 12 full months
    ' (live transactions plus what a rollover archived), in display sign
    ' (spending positive for an expense category, income positive for an
    ' income category); how many of
    ' those months the workbook existed for; and what its scheduled
    ' transactions would post in each month of the budget year.
    Dim tblTrans As ListObject, tblArch As ListObject
    Dim colCatID As Long, colTransType As Long, colAmount As Long, colDate As Long
    Dim colArcCat As Long, colArcYear As Long, colArcMonth As Long
    Dim colArcActual As Long, colArcID As Long
    Dim arrT As Variant, arrA As Variant
    Dim i As Long, j As Long, m As Long
    Dim tT As String
    Dim transDate As Date, arcDate As Date
    Dim amt As Double, arcAmt As Double
    Dim arcYear As Long, arcMonth As Long
    Dim firstActivity As Date, haveFirst As Boolean
    Dim startMonthDate As Date, windowMonth As Date
    Dim todayDate As Date

    rd.catID = catID
    rd.catName = catName
    rd.budgetYear = budgetYear
    rd.catIsIncome = (LookupCategoryType(catID) = "Income")
    todayDate = CDate(ThisWorkbook.names("Config_TodayNonVol").RefersToRange.Value)
    rd.windowStart = DateSerial(Year(todayDate), Month(todayDate) - 12, 1)
    rd.windowEnd = DateSerial(Year(todayDate), Month(todayDate), 1) - 1
    rd.activeCount = 0
    rd.totalNet = 0
    rd.monthsAvailable = 0
    rd.historyFull = False
    rd.haveActivity = False
    rd.netRefund = False
    rd.schedCount = 0
    rd.schedText = ""
    rd.hasSchedule = False
    For j = 1 To 12
        windowMonth = DateAdd("m", j - 1, rd.windowStart)
        rd.calMonth(j) = Month(windowMonth)
        rd.monthYear(Month(windowMonth)) = Year(windowMonth)
        rd.hist(j) = 0
        rd.sched(j) = 0
    Next j
    haveFirst = False

    ' --- Live transactions: this category's months in the window, and
    ' the date of the workbook's first Charge or Credit in any category ---
    Set tblTrans = modFinance.GetTable(modFinance.TBL_TRANSACTIONS)
    If Not tblTrans Is Nothing Then
        If tblTrans.ListRows.count > 0 Then
            colCatID = tblTrans.ListColumns("CategoryID").Index
            colTransType = tblTrans.ListColumns("TransType").Index
            colAmount = tblTrans.ListColumns("Amount").Index
            colDate = tblTrans.ListColumns("TransDate").Index
            arrT = tblTrans.DataBodyRange.Value
            For i = 1 To UBound(arrT, 1)
                tT = CStr(Nz(arrT(i, colTransType), ""))
                If tT = "Charge" Or tT = "Credit" Then
                    If IsDate(arrT(i, colDate)) Then
                        transDate = CDate(arrT(i, colDate))
                        If Not haveFirst Then
                            firstActivity = transDate
                            haveFirst = True
                        ElseIf transDate < firstActivity Then
                            firstActivity = transDate
                        End If
                        If CStr(Nz(arrT(i, colCatID), "")) = catID Then
                            If transDate >= rd.windowStart And transDate <= rd.windowEnd Then
                                amt = CDblSafe(arrT(i, colAmount))
                                If tT = "Credit" Then amt = -amt
                                If rd.catIsIncome Then amt = -amt
                                m = Month(transDate)
                                rd.hist(m) = rd.hist(m) + amt
                                If amt <> 0 Then rd.haveActivity = True
                            End If
                        End If
                    End If
                End If
            Next i
        End If
    End If

    ' --- Archive: this category's archived months, and the earliest
    ' archived month with any activity. The archive holds only the
    ' entries a rollover removed, so an archived month adds to any live
    ' entry dated in it later. ---
    Set tblArch = GetBudgetArchiveTableSafe()
    If Not tblArch Is Nothing Then
        If tblArch.ListRows.count > 0 Then
            colArcCat = tblArch.ListColumns("CategoryID").Index
            colArcYear = tblArch.ListColumns("BudgetYear").Index
            colArcMonth = tblArch.ListColumns("BudgetMonth").Index
            colArcActual = tblArch.ListColumns("ActualAmount").Index
            colArcID = tblArch.ListColumns("ArchiveID").Index
            arrA = tblArch.DataBodyRange.Value
            For i = 1 To UBound(arrA, 1)
                If CStr(Nz(arrA(i, colArcID), "")) <> "" Then
                    arcYear = CLng(Nz(arrA(i, colArcYear), 0))
                    arcMonth = CLng(Nz(arrA(i, colArcMonth), 0))
                    If arcMonth >= 1 And arcMonth <= 12 And arcYear > 0 Then
                        arcDate = DateSerial(arcYear, arcMonth, 1)
                        arcAmt = CDblSafe(arrA(i, colArcActual))
                        If arcAmt <> 0 Then
                            If Not haveFirst Then
                                firstActivity = arcDate
                                haveFirst = True
                            ElseIf arcDate < firstActivity Then
                                firstActivity = arcDate
                            End If
                        End If
                        If CStr(Nz(arrA(i, colArcCat), "")) = catID Then
                            If arcDate >= rd.windowStart And arcDate <= rd.windowEnd Then
                                rd.hist(arcMonth) = rd.hist(arcMonth) + arcAmt
                                If arcAmt <> 0 Then rd.haveActivity = True
                            End If
                        End If
                    End If
                End If
            Next i
        End If
    End If

    ' --- The full months the workbook had in the window ---
    If haveFirst Then
        startMonthDate = DateSerial(Year(firstActivity), Month(firstActivity), 1)
        If startMonthDate < rd.windowStart Then startMonthDate = rd.windowStart
        If startMonthDate <= rd.windowEnd Then
            rd.monthsAvailable = DateDiff("m", startMonthDate, rd.windowEnd) + 1
        End If
    End If
    If rd.monthsAvailable > 12 Then rd.monthsAvailable = 12
    rd.historyFull = (rd.monthsAvailable = 12)

    For m = 1 To 12
        rd.hist(m) = modFinance.AsMoney(rd.hist(m))
        rd.totalNet = rd.totalNet + rd.hist(m)
        If rd.hist(m) > 0 Then rd.activeCount = rd.activeCount + 1
    Next m
    rd.totalNet = modFinance.AsMoney(rd.totalNet)
    rd.netRefund = (rd.haveActivity And rd.totalNet <= 0)

    ProjectScheduledForCategory catID, rd.catIsIncome, budgetYear, rd
End Sub

Private Sub ProjectScheduledForCategory(ByVal catID As String, ByVal catIsIncome As Boolean, _
                                        ByVal budgetYear As Long, ByRef rd As SuggestReading)
    ' Adds to rd.sched(m) what the category's active scheduled
    ' transactions post in each month of the budget year: a series whose
    ' own category this is (a draw-period HELOC's interest at today's
    ' balance and rate), and every active split line with this category
    ' at its parent series' frequency - a Fixed line at its amount, a
    ' Calculated line (a loan payment's interest or principal) from the
    ' amortization rows dated in the month. Stored amounts carry the
    ' absolute direction (income negative), so an income category's
    ' amounts are negated into display sign. Card payments and
    ' transfers normally carry no category; one that does is budgeted
    ' at its stored amount like any other series.
    Dim tblS As ListObject, tblT As ListObject
    Dim arrS As Variant, arrT As Variant
    Dim cID As Long, cSrc As Long, cAmount As Long, cNextDue As Long, cFreq As Long
    Dim cCat As Long, cActive As Long, cLinked As Long, cPayee As Long
    Dim tSched As Long, tCat As Long, tAmtType As Long, tFixed As Long
    Dim tActive As Long, tLineType As Long
    Dim haveLines As Boolean
    Dim i As Long, k As Long, m As Long
    Dim schedID As String, srcType As String, freq As String, linkedID As String
    Dim payee As String, fieldName As String
    Dim nextDueV As Variant, actV As Variant
    Dim nextDue As Date
    Dim amt As Double
    Dim counts() As Long
    Dim lineActive As Boolean

    Set tblS = modFinance.GetTable(modFinance.TBL_SCHEDULED)
    If tblS Is Nothing Then Exit Sub
    If tblS.ListRows.count = 0 Then Exit Sub
    cID = tblS.ListColumns("ScheduleID").Index
    cSrc = tblS.ListColumns("SourceType").Index
    cAmount = tblS.ListColumns("Amount").Index
    cNextDue = tblS.ListColumns("NextDueDate").Index
    cFreq = tblS.ListColumns("Frequency").Index
    cCat = tblS.ListColumns("CategoryID").Index
    cActive = tblS.ListColumns("IsActive").Index
    cLinked = tblS.ListColumns("LinkedDebtAccountID").Index
    cPayee = tblS.ListColumns("PayeeName").Index
    arrS = tblS.DataBodyRange.Value

    haveLines = False
    Set tblT = modFinance.GetTable(modFinance.TBL_SPLIT_TEMPLATES)
    If Not tblT Is Nothing Then
        If tblT.ListRows.count > 0 Then
            tSched = tblT.ListColumns("ScheduleID").Index
            tCat = tblT.ListColumns("CategoryID").Index
            tAmtType = tblT.ListColumns("AmountType").Index
            tFixed = tblT.ListColumns("FixedAmount").Index
            tActive = tblT.ListColumns("IsActive").Index
            tLineType = tblT.ListColumns("LineType").Index
            arrT = tblT.DataBodyRange.Value
            haveLines = True
        End If
    End If

    ReDim counts(1 To 12)

    For i = 1 To UBound(arrS, 1)
        schedID = CStr(Nz(arrS(i, cID), ""))
        If schedID = "" Then GoTo NextSched
        If Not modFinance.IsYesOrTrue(arrS(i, cActive)) Then GoTo NextSched
        nextDueV = arrS(i, cNextDue)
        If Not IsDate(nextDueV) Then GoTo NextSched
        nextDue = CDate(nextDueV)
        freq = CStr(Nz(arrS(i, cFreq), ""))
        srcType = CStr(Nz(arrS(i, cSrc), ""))
        linkedID = CStr(Nz(arrS(i, cLinked), ""))
        payee = CStr(Nz(arrS(i, cPayee), ""))

        ' The series' own category
        If CStr(Nz(arrS(i, cCat), "")) = catID Then
            If srcType = "HELOC" Then
                amt = modFinance.GetHELOCInterestPayment(linkedID, freq)
            Else
                amt = CDblSafe(arrS(i, cAmount))
            End If
            If catIsIncome Then amt = -amt
            CountLatticeOccurrences nextDue, freq, budgetYear, counts
            For m = 1 To 12
                rd.sched(m) = rd.sched(m) + counts(m) * amt
            Next m
            AddScheduleNote rd, freq & " " & Format(Abs(amt), "#,##0.00") & _
                                IIf(srcType = "HELOC", " (HELOC interest at today's balance)", "") & _
                                IIf(payee <> "", " to " & payee, "")
        End If

        ' Split lines of this series that carry the category
        If haveLines Then
            For k = 1 To UBound(arrT, 1)
                If CStr(Nz(arrT(k, tSched), "")) = schedID Then
                    If CStr(Nz(arrT(k, tCat), "")) = catID Then
                        actV = arrT(k, tActive)
                        If IsEmpty(actV) Then
                            lineActive = True
                        ElseIf CStr(actV) = "" Then
                            lineActive = True
                        Else
                            lineActive = modFinance.IsYesOrTrue(actV)
                        End If
                        If lineActive Then
                            If UCase$(CStr(Nz(arrT(k, tAmtType), ""))) = "CALCULATED" Then
                                If UCase$(CStr(Nz(arrT(k, tLineType), ""))) = "PRINCIPAL" Then
                                    fieldName = "Principal"
                                Else
                                    fieldName = "Interest"
                                End If
                                AddAmortizationByMonth linkedID, fieldName, budgetYear, rd
                                AddScheduleNote rd, "the " & LCase$(fieldName) & " of the " & payee & _
                                                    " loan payments (from its amortization schedule)"
                            Else
                                amt = CDblSafe(arrT(k, tFixed))
                                If catIsIncome Then amt = -amt
                                CountLatticeOccurrences nextDue, freq, budgetYear, counts
                                For m = 1 To 12
                                    rd.sched(m) = rd.sched(m) + counts(m) * amt
                                Next m
                                AddScheduleNote rd, freq & " " & Format(Abs(amt), "#,##0.00") & _
                                                    " (a line of the " & payee & " series)"
                            End If
                        End If
                    End If
                End If
            Next k
        End If
NextSched:
    Next i

    rd.hasSchedule = False
    For m = 1 To 12
        rd.sched(m) = modFinance.AsMoney(rd.sched(m))
        If rd.sched(m) > 0 Then rd.hasSchedule = True
    Next m
End Sub

Private Sub AddScheduleNote(ByRef rd As SuggestReading, ByVal note As String)
    ' Counts one scheduled source and keeps the first three for the
    ' information line.
    rd.schedCount = rd.schedCount + 1
    If rd.schedCount <= 3 Then
        If rd.schedText <> "" Then rd.schedText = rd.schedText & "; "
        rd.schedText = rd.schedText & note
    ElseIf rd.schedCount = 4 Then
        rd.schedText = rd.schedText & "; ..."
    End If
End Sub

Private Sub CountLatticeOccurrences(ByVal nextDue As Date, ByVal frequency As String, _
                                    ByVal budgetYear As Long, ByRef counts() As Long)
    ' How many times a series of this frequency falls in each month of
    ' the budget year, over the whole year: the series' own lattice of
    ' dates (every step from its Next Due Date, forward and back), so a
    ' paycheck every other week lands two or three times a month and a
    ' quarterly bill in its four months. A month-stepped series lands in
    ' every month a whole number of steps from its Next Due Date's month,
    ' whatever day it falls on. Twice Monthly is the two Settings paydays
    ' each month (one when they are the same day) and Social Security
    ' Monthly is once a month; Only Once is its own month alone.
    Dim stepKind As String, stepCount As Long, perYear As Double
    Dim yearStart As Date, yearEnd As Date
    Dim d As Date
    Dim m As Long
    Dim monthsDiff As Long
    Dim day1 As Long, day2 As Long

    For m = 1 To 12
        counts(m) = 0
    Next m
    yearStart = DateSerial(budgetYear, 1, 1)
    yearEnd = DateSerial(budgetYear, 12, 31)

    modFinance.FrequencyRule frequency, stepKind, stepCount, perYear
    Select Case stepKind
        Case "Once"
            If nextDue >= yearStart And nextDue <= yearEnd Then counts(Month(nextDue)) = 1
        Case "Days"
            If stepCount < 1 Then Exit Sub
            ' The lattice date on or just after the year's first day
            d = nextDue - Int((nextDue - yearStart) / stepCount) * stepCount
            Do While d <= yearEnd
                If d >= yearStart Then counts(Month(d)) = counts(Month(d)) + 1
                d = d + stepCount
            Loop
        Case "TwiceMonthly"
            modFinance.TwiceMonthlyDays day1, day2
            For m = 1 To 12
                counts(m) = IIf(day1 = day2, 1, 2)
            Next m
        Case "SocialSecurity"
            For m = 1 To 12
                counts(m) = 1
            Next m
        Case Else
            ' Month-stepped: every month a whole number of steps from
            ' the Next Due Date's month
            If stepCount < 1 Then stepCount = 1
            For m = 1 To 12
                monthsDiff = (budgetYear * 12 + m) - (Year(nextDue) * 12 + Month(nextDue))
                If monthsDiff Mod stepCount = 0 Then counts(m) = 1
            Next m
    End Select
End Sub

Private Sub AddAmortizationByMonth(ByVal accountID As String, ByVal fieldName As String, _
                                   ByVal budgetYear As Long, ByRef rd As SuggestReading)
    ' Adds the loan's amortization rows dated in each month of the
    ' budget year (Interest or Principal) to rd.sched. What-if
    ' projection rows are skipped.
    Dim tblA As ListObject
    Dim arrA As Variant
    Dim cAcct As Long, cRowDate As Long, cProj As Long, cField As Long
    Dim i As Long
    Dim rowDate As Date

    If accountID = "" Then Exit Sub
    Set tblA = modFinance.GetTable(modFinance.TBL_AMORTIZATION)
    If tblA Is Nothing Then Exit Sub
    If tblA.ListRows.count = 0 Then Exit Sub
    cAcct = tblA.ListColumns("AccountID").Index
    cRowDate = tblA.ListColumns("ScheduledDate").Index
    cProj = tblA.ListColumns("IsProjection").Index
    cField = tblA.ListColumns(fieldName).Index
    arrA = tblA.DataBodyRange.Value
    For i = 1 To UBound(arrA, 1)
        If CStr(Nz(arrA(i, cAcct), "")) = accountID Then
            If Not modFinance.IsYesOrTrue(arrA(i, cProj)) Then
                If IsDate(arrA(i, cRowDate)) Then
                    rowDate = CDate(arrA(i, cRowDate))
                    If Year(rowDate) = budgetYear Then
                        rd.sched(Month(rowDate)) = rd.sched(Month(rowDate)) + CDblSafe(arrA(i, cField))
                    End If
                End If
            End If
        End If
    Next i
End Sub

Private Sub ChooseSuggestBasis(ByRef rd As SuggestReading, ByRef basis As String, _
                               ByRef firstMonth As Long, ByRef amount As Variant, _
                               ByRef infotext As String)
    ' The panel's opening proposal and its information line.
    ' Basis: with 12 full months of history, Monthly when every month
    ' had activity (the average), Monthly at the run's average when the
    ' activity is a run of three or more months ending at the window's
    ' end (an expense that started recently), otherwise Last 12 months
    ' (a bill in its own months, or a scattered pattern shown as it
    ' was); with no history but a schedule, Scheduled series. With
    ' fewer than 12 full months: Scheduled series when a schedule
    ' exists, Monthly when every available month had activity,
    ' otherwise no basis - the user chooses. Refunds that outweigh
    ' spending leave the basis and the amount blank.
    ' First month: the earliest month with activity, else with a
    ' scheduled amount. Amount: one payment (the average of the active
    ' months) for a periodic-looking pattern, else a month's share.
    Dim m As Long, j As Long
    Dim runLen As Long
    Dim runTotal As Double
    Dim kindWord As String
    Dim s As String
    Dim monthsText As String
    Dim nAvail As Long
    Dim jFirst As Long

    basis = ""
    firstMonth = 0
    amount = Empty
    nAvail = rd.monthsAvailable
    kindWord = IIf(rd.catIsIncome, "income", "spending")

    ' First month: the earliest active month, else the earliest scheduled
    For m = 1 To 12
        If rd.hist(m) > 0 Then firstMonth = m: Exit For
    Next m
    If firstMonth = 0 Then
        For m = 1 To 12
            If rd.sched(m) > 0 Then firstMonth = m: Exit For
        Next m
    End If

    ' A run of active months ending at the window's last month
    runLen = 0
    runTotal = 0
    For j = 12 To 1 Step -1
        m = rd.calMonth(j)
        If rd.hist(m) > 0 Then
            runLen = runLen + 1
            runTotal = runTotal + rd.hist(m)
        Else
            Exit For
        End If
    Next j

    ' Default amount
    If rd.activeCount > 0 And rd.totalNet > 0 Then
        If IsEvenlySpaced(rd) Or rd.activeCount <= 2 Then
            amount = modFinance.AsMoney(rd.totalNet / rd.activeCount)
        ElseIf nAvail > 0 Then
            amount = modFinance.AsMoney(rd.totalNet / nAvail)
        End If
    End If

    ' Basis
    If rd.netRefund Then
        basis = ""
        amount = Empty
    ElseIf rd.historyFull Then
        If rd.activeCount = 0 Then
            If rd.hasSchedule Then basis = BASIS_SCHEDULED Else basis = ""
        ElseIf rd.activeCount = 12 Then
            basis = BASIS_MONTHLY
            amount = modFinance.AsMoney(rd.totalNet / 12)
        ElseIf runLen >= 3 Then
            basis = BASIS_MONTHLY
            amount = modFinance.AsMoney(runTotal / runLen)
        Else
            basis = BASIS_LAST12
        End If
    Else
        If rd.hasSchedule Then
            basis = BASIS_SCHEDULED
        ElseIf nAvail >= 1 And rd.activeCount = nAvail Then
            basis = BASIS_MONTHLY
            amount = modFinance.AsMoney(rd.totalNet / nAvail)
        Else
            basis = ""
        End If
    End If

    ' Information line
    s = rd.catName & ":  "
    jFirst = 13 - nAvail
    If nAvail = 0 Then
        s = s & "no full month of history yet"
    ElseIf rd.netRefund Then
        If rd.catIsIncome Then
            s = s & "charges in the last " & nAvail & " full month" & IIf(nAvail = 1, "", "s") & _
                    " were at least as large as its income, so there is no income pattern to suggest"
        Else
            s = s & "refunds in the last " & nAvail & " full month" & IIf(nAvail = 1, "", "s") & _
                    " were at least as large as its spending, so there is no spending pattern to suggest"
        End If
    ElseIf rd.activeCount = 0 Then
        s = s & "no " & kindWord & " in the last " & nAvail & " full month" & IIf(nAvail = 1, "", "s")
    ElseIf rd.activeCount = nAvail Then
        s = s & kindWord & " in every one of the last " & nAvail & " full month" & IIf(nAvail = 1, "", "s") & _
                " (" & WindowMonthLabel(rd, jFirst) & IIf(nAvail > 1, "-" & WindowMonthLabel(rd, 12), "") & "), " & _
                Format(rd.totalNet / nAvail, "#,##0.00") & " a month on average"
    ElseIf rd.activeCount <= 6 Then
        monthsText = ""
        For j = jFirst To 12
            m = rd.calMonth(j)
            If rd.hist(m) > 0 Then
                If monthsText <> "" Then monthsText = monthsText & "; "
                monthsText = monthsText & WindowMonthLabel(rd, j) & " " & Format(rd.hist(m), "#,##0.00")
            End If
        Next j
        s = s & kindWord & " in " & rd.activeCount & " of the last " & nAvail & " full months (" & monthsText & ")"
    Else
        s = s & kindWord & " in " & rd.activeCount & " of the last " & nAvail & " full months, " & _
                Format(rd.totalNet, "#,##0.00") & " in all"
    End If
    If rd.schedCount > 0 Then
        s = s & "; " & IIf(rd.schedCount = 1, "1 scheduled transaction:  ", _
                           rd.schedCount & " scheduled transactions:  ") & rd.schedText & _
                IIf(rd.hasSchedule, ".", " (nothing of it falls in " & rd.budgetYear & ").")
    Else
        s = s & "; no scheduled transactions use this category."
    End If

    If rd.netRefund Or (rd.activeCount = 0 And Not rd.hasSchedule) Then
        s = s & "  Choose how to budget it and enter the budgeted amount, then click Apply."
    ElseIf basis = "" Then
        s = s & "  The workbook has fewer than 12 full months of history, so a yearly pattern " & _
                "cannot be seen yet:  choose how to budget it below, then click Apply."
    Else
        s = s & "  Adjust the choices below if needed, then click Apply."
    End If
    infotext = s
End Sub

Private Function WindowMonthLabel(ByRef rd As SuggestReading, ByVal j As Long) As String
    ' "Jul 2026" for the j-th month of the window (j = 1 is the oldest).
    Dim m As Long
    m = rd.calMonth(j)
    WindowMonthLabel = Left$(MonthNameFor(m), 3) & " " & rd.monthYear(m)
End Function

Private Function IsEvenlySpaced(ByRef rd As SuggestReading) As Boolean
    ' True when the months with activity are 1, 2, 3, 4, 6 or 12 months
    ' apart at equal gaps - the shape of a bill paid a fixed number of
    ' times a year.
    Dim n As Long, gap As Long, first As Long, m As Long

    IsEvenlySpaced = False
    n = rd.activeCount
    If n <> 1 And n <> 2 And n <> 3 And n <> 4 And n <> 6 And n <> 12 Then Exit Function
    gap = 12 \ n
    first = 0
    For m = 1 To 12
        If rd.hist(m) > 0 Then
            If first = 0 Then first = m
            If (m - first) Mod gap <> 0 Then Exit Function
        End If
    Next m
    IsEvenlySpaced = True
End Function

Private Function BuildSuggestTargets(ByRef rd As SuggestReading, ByVal basis As String, _
                                     ByVal firstMonth As Long, ByVal amount As Double, _
                                     ByRef target() As Variant, ByRef errText As String) As Boolean
    ' The twelve budgeted amounts a basis produces (Empty = the month
    ' holds nothing), or False with the reason it cannot.
    Dim m As Long
    Dim stepMonths As Long
    Dim kindWord As String

    BuildSuggestTargets = False
    errText = ""
    kindWord = IIf(rd.catIsIncome, "income", "spending")
    For m = 1 To 12
        target(m) = Empty
    Next m

    Select Case basis
        Case BASIS_SCHEDULED
            If Not rd.hasSchedule Then
                errText = "Nothing is scheduled for " & rd.catName & " in " & rd.budgetYear & "; choose another basis."
                Exit Function
            End If
            For m = 1 To 12
                If rd.sched(m) > 0 Then target(m) = modFinance.AsMoney(rd.sched(m))
            Next m
        Case BASIS_LAST12
            If rd.activeCount = 0 Then
                errText = "No " & kindWord & " for " & rd.catName & " in the last 12 full months; choose another basis."
                Exit Function
            End If
            For m = 1 To 12
                If rd.hist(m) > 0 Then target(m) = modFinance.AsMoney(rd.hist(m))
            Next m
        Case BASIS_MONTHLY
            If amount <= 0 Then
                errText = "Enter a budgeted amount greater than zero."
                Exit Function
            End If
            For m = 1 To 12
                target(m) = modFinance.AsMoney(amount)
            Next m
        Case BASIS_QUARTERLY, BASIS_TWICE_YEARLY, BASIS_YEARLY
            If amount <= 0 Then
                errText = "Enter a budgeted amount greater than zero."
                Exit Function
            End If
            If firstMonth < 1 Or firstMonth > 12 Then
                errText = "Choose the first month."
                Exit Function
            End If
            If basis = BASIS_QUARTERLY Then
                stepMonths = 3
            ElseIf basis = BASIS_TWICE_YEARLY Then
                stepMonths = 6
            Else
                stepMonths = 12
            End If
            For m = 1 To 12
                If (m - firstMonth) Mod stepMonths = 0 Then target(m) = modFinance.AsMoney(amount)
            Next m
        Case Else
            errText = "The Basis dropdown holds a choice the code does not know:  " & basis
            Exit Function
    End Select
    BuildSuggestTargets = True
End Function

Private Function MonthNumberFromName(ByVal monthText As String) As Long
    ' 1-12 for an entry of the MonthNames list, else 0.
    Dim lst As Range
    Dim i As Long

    MonthNumberFromName = 0
    monthText = Trim$(monthText)
    If monthText = "" Then Exit Function
    Set lst = modFinance.NamedRangeOrNothing(MONTH_NAMES)
    If lst Is Nothing Then Exit Function
    For i = 1 To lst.Cells.count
        If StrComp(Trim$(CStr(Nz(lst.Cells(i).Value, ""))), monthText, vbTextCompare) = 0 Then
            MonthNumberFromName = i
            Exit Function
        End If
    Next i
End Function

Private Function MonthNameFor(ByVal m As Long) As String
    ' The MonthNames list's entry for month m (its own spelling, so a
    ' value written to the First month dropdown is one it accepts).
    Dim lst As Range

    MonthNameFor = ""
    If m < 1 Or m > 12 Then Exit Function
    Set lst = modFinance.NamedRangeOrNothing(MONTH_NAMES)
    If lst Is Nothing Then Exit Function
    If lst.Cells.count < m Then Exit Function
    MonthNameFor = CStr(Nz(lst.Cells(m).Value, ""))
End Function

Private Function MonthListText(ByRef flags() As Boolean) As String
    ' The flagged months as the user would say them: "every month",
    ' "Jan and Jul", "Feb, May, Aug and Nov", "Sep-Dec", "Jan and Mar-Dec".
    Dim parts As Collection
    Dim m As Long, runStart As Long, runEnd As Long
    Dim total As Long
    Dim s As String
    Dim i As Long

    Set parts = New Collection
    total = 0
    For m = 1 To 12
        If flags(m) Then total = total + 1
    Next m
    If total = 0 Then MonthListText = "": Exit Function
    If total = 12 Then MonthListText = "every month": Exit Function

    m = 1
    Do While m <= 12
        If flags(m) Then
            runStart = m
            runEnd = m
            Do While runEnd < 12
                If flags(runEnd + 1) Then runEnd = runEnd + 1 Else Exit Do
            Loop
            If runEnd - runStart >= 2 Then
                parts.Add Left$(MonthNameFor(runStart), 3) & "-" & Left$(MonthNameFor(runEnd), 3)
            Else
                For i = runStart To runEnd
                    parts.Add Left$(MonthNameFor(i), 3)
                Next i
            End If
            m = runEnd + 1
        Else
            m = m + 1
        End If
    Loop

    s = ""
    For i = 1 To parts.count
        If i > 1 Then
            If i = parts.count Then s = s & " and " Else s = s & ", "
        End If
        s = s & parts(i)
    Next i
    MonthListText = s
End Function

' ============================================================
' COPY PRIOR YEAR
' ============================================================

Public Sub CopyPriorYear()

    Dim wsBM As Worksheet
    Dim wsBudget As Worksheet
    Dim tblBudget As ListObject
    Dim budgetYear As Long, priorYear As Long
    Dim dataStart As Range
    Dim baseCol As Long
    Dim r As Long, lastRow As Long
    Dim wasProtected As Boolean
    Dim openFrom As Long
    Dim errNum As Long
    Dim errDesc As String
    Dim batchOpen As Boolean

    On Error GoTo ErrorHandler
    batchOpen = False

    Set wsBM = ThisWorkbook.Worksheets("Budgeting")
    budgetYear = CLng(Range(AB_YEAR).Value)
    priorYear = budgetYear - 1

    ' Archived months of the displayed year are never written.
    openFrom = FirstOpenBudgetMonth(budgetYear)
    If openFrom > 12 Then SetStatus ArchivedYearText(budgetYear), True: Exit Sub

    If MsgBox("Copy budget amounts from " & priorYear & " into " & budgetYear & "?" & vbCrLf & _
              "This overwrites existing grid values.", _
              vbYesNo + vbQuestion, "Copy Prior Year") = vbNo Then Exit Sub

    ' The grid cells are written with events off and calculation on hold;
    ' the totals recalculate once at the end.
    modFinance.BeginBatch
    batchOpen = True

    Set wsBudget = ThisWorkbook.Worksheets("data_budget")
    Set tblBudget = wsBudget.ListObjects("tbl_Budget")
    ' Archived months of the prior year and any months still live are
    ' merged. Only an archived month can have both; there the live
    ' amount is added to the archived one, as the grid and the Spending
    ' report count it.
    Dim priorLookup As Object
    Set priorLookup = BuildArchiveBudgetLookup(priorYear)
    Dim liveLookup As Object
    Set liveLookup = BuildBudgetLookup(tblBudget, priorYear)
    Dim mergeKey As Variant
    For Each mergeKey In liveLookup.keys
        If priorLookup.Exists(mergeKey) Then
            priorLookup(mergeKey) = modFinance.AsMoney(CDblSafe(priorLookup(mergeKey)) + CDblSafe(liveLookup(mergeKey)))
        Else
            priorLookup(mergeKey) = liveLookup(mergeKey)
        End If
    Next mergeKey

    ' Only a month last year budgeted (an amount above zero) is copied.
    ' A month it did not budget - never typed, cleared to zero, or kept
    ' by a rollover only for its spending - leaves this year's cell as
    ' it is, so the copy is the same before and after a rollover.
    Dim budgetedCount As Long: budgetedCount = 0
    For Each mergeKey In priorLookup.keys
        If CDblSafe(priorLookup(mergeKey)) > 0 Then budgetedCount = budgetedCount + 1
    Next mergeKey

    If budgetedCount = 0 Then
        batchOpen = False
        modFinance.EndBatch
        SetStatus "No budget data for " & priorYear & " (checked live and archive).", True: Exit Sub
    End If

    wasProtected = wsBM.ProtectContents
    If wasProtected Then wsBM.Unprotect Password:=""

    Set dataStart = Range(AB_DATA_START)
    baseCol = dataStart.Column
    lastRow = FindLastDataRow(wsBM, dataStart)
    Dim copyCount As Long: copyCount = 0

    For r = dataStart.row To lastRow
        Dim catID As String
        catID = Nz(wsBM.Cells(r, baseCol + COL_CATID).Value, "")
        If catID = "" Or Left(catID, 2) = "##" Then GoTo NextCopyRow
        Dim m As Long
        For m = openFrom To 12
            Dim pKey As String: pKey = catID & "|" & m
            If priorLookup.Exists(pKey) Then
                If CDblSafe(priorLookup(pKey)) > 0 Then
                    wsBM.Cells(r, baseCol + COL_FIRST_BUDGET + (m - 1) * 2).Value = priorLookup(pKey)
                    copyCount = copyCount + 1
                End If
            End If
        Next m
NextCopyRow:
    Next r

    If wasProtected Then wsBM.Protect Password:="", UserInterfaceOnly:=True
    batchOpen = False
    modFinance.EndBatch
    If openFrom = 1 Then
        SetStatus "Copied " & modFinance.CountText(copyCount, "value", "values") & " from " & priorYear & ".", False
    Else
        SetStatus "Copied " & modFinance.CountText(copyCount, "value", "values") & " from " & priorYear & ".  " & _
                  ArchivedSpanText(openFrom, budgetYear) & _
                  IIf(openFrom = 2, " is archived and was", " are archived and were") & " not changed.", False
    End If
    Exit Sub

ErrorHandler:
    errNum = Err.Number
    errDesc = Err.description
    On Error Resume Next
    If wasProtected Then wsBM.Protect Password:="", UserInterfaceOnly:=True
    If batchOpen Then modFinance.EndBatch
    Debug.Print "CopyPriorYear error: " & errNum & " - " & errDesc
    SetStatus "Copy Last Year didn't complete because of an unexpected error (" & _
              modFinance.ErrorDetail(errNum, errDesc) & ").", True
End Sub

' ============================================================
' CLEAR CURRENT YEAR'S BUDGET
' ============================================================
'
' Deletes the tbl_Budget rows of the displayed year, then clears
' the monthly budget input cells on every data row of the grid.
' Months a rollover archived are left as they are: their rows and
' cells are not touched. Section headers / totals / summary
' structure remain. Year Actual and Prior Year columns are
' unaffected.
'
' Confirmation dialog defaults to "No". Single user-triggered
' destructive action -- recovery via backup only.
' ============================================================

Public Sub ClearCurrentYearBudget()

    Dim wsBM As Worksheet
    Dim wsBudget As Worksheet
    Dim tblBudget As ListObject
    Dim budgetYear As Long
    Dim dataStart As Range
    Dim baseCol As Long
    Dim r As Long, m As Long, lastRow As Long
    Dim wasProtectedBM As Boolean, wasProtectedBudget As Boolean
    Dim deleteCount As Long
    Dim catID As String
    Dim i As Long
    Dim colBYear As Long
    Dim colBMonth As Long
    Dim openFrom As Long
    Dim confirmText As String
    Dim rowMonth As Long
    Dim errNum As Long
    Dim errDesc As String

    On Error GoTo ErrorHandler

    Set wsBM = ThisWorkbook.Worksheets("Budgeting")

    budgetYear = 0
    On Error Resume Next
    budgetYear = CLng(Range(AB_YEAR).Value)
    On Error GoTo ErrorHandler

    If Not BudgetYearAllowed(budgetYear) Then
        SetStatus "Please select a valid budget year before clearing.", True
        Exit Sub
    End If

    ' Months a rollover archived are not cleared.
    openFrom = FirstOpenBudgetMonth(budgetYear)
    If openFrom > 12 Then SetStatus ArchivedYearText(budgetYear), True: Exit Sub

    ' --- Confirmation (default No) ---
    If openFrom = 1 Then
        confirmText = "Clear all " & budgetYear & " budgeted values?" & vbCrLf & vbCrLf & _
                      "This cannot be undone except by restoring a previous version of the workbook."
    Else
        confirmText = "Clear the " & budgetYear & " budgeted values for " & OpenSpanText(openFrom) & "?" & _
                      vbCrLf & vbCrLf & ArchivedSpanText(openFrom, budgetYear) & _
                      IIf(openFrom = 2, " is", " are") & " archived and will not change." & vbCrLf & vbCrLf & _
                      "This cannot be undone except by restoring a previous version of the workbook."
    End If
    If MsgBox(confirmText, vbYesNo + vbExclamation + vbDefaultButton2, _
              "Clear " & budgetYear & " Budget") = vbNo Then
        Exit Sub
    End If

    modFinance.BeginBatch

    ' --- Delete tbl_Budget rows for the year (all at once) ---
    Set wsBudget = ThisWorkbook.Worksheets("data_budget")
    Set tblBudget = wsBudget.ListObjects("tbl_Budget")

    wasProtectedBudget = wsBudget.ProtectContents
    If wasProtectedBudget Then wsBudget.Unprotect Password:=""

    colBYear = tblBudget.ListColumns("BudgetYear").Index
    colBMonth = tblBudget.ListColumns("BudgetMonth").Index

    ' The budget rows are read in one block, the year's rows are marked,
    ' and the marked rows are deleted together.
    Dim budBody As Variant
    Dim doomed() As Boolean
    budBody = modFinance.ReadTableBody(tblBudget)

    deleteCount = 0
    If IsArray(budBody) Then
        ReDim doomed(1 To UBound(budBody, 1))
        For i = 1 To UBound(budBody, 1)
            If CLng(Nz(budBody(i, colBYear), 0)) = budgetYear Then
                ' A yearly row (month 0) goes with the open months; a monthly
                ' row of an archived month stays.
                rowMonth = CLng(Nz(budBody(i, colBMonth), 0))
                If rowMonth = 0 Or rowMonth >= openFrom Then doomed(i) = True
            End If
        Next i
        deleteCount = modFinance.DeleteTableRowsInBlocks(tblBudget, doomed)
    End If

    If wasProtectedBudget Then wsBudget.Protect Password:="", UserInterfaceOnly:=True

    ' --- Clear the 12 monthly input cells on each data row of the grid ---
    wasProtectedBM = wsBM.ProtectContents
    If wasProtectedBM Then wsBM.Unprotect Password:=""

    Set dataStart = Range(AB_DATA_START)
    baseCol = dataStart.Column
    lastRow = FindLastDataRow(wsBM, dataStart)

    For r = dataStart.row To lastRow
        catID = Nz(wsBM.Cells(r, baseCol + COL_CATID).Value, "")
        If catID = "" Then GoTo NextClearRow
        If Left(catID, 2) = "##" Then GoTo NextClearRow

        For m = openFrom To 12
            ' Monthly budget input cells: even offsets from the anchor
            wsBM.Cells(r, baseCol + COL_FIRST_BUDGET + (m - 1) * 2).ClearContents
        Next m
NextClearRow:
    Next r

    If wasProtectedBM Then wsBM.Protect Password:="", UserInterfaceOnly:=True

    modFinance.EndBatch

    If openFrom = 1 Then
        SetStatus "Cleared " & budgetYear & " budget (" & _
                  modFinance.CountText(deleteCount, "entry", "entries") & " removed).", False
    Else
        SetStatus "Cleared the " & OpenSpanText(openFrom) & " " & budgetYear & " budget (" & _
                  modFinance.CountText(deleteCount, "entry", "entries") & _
                  " removed); " & ArchivedSpanText(openFrom, budgetYear) & _
                  IIf(openFrom = 2, " is", " are") & " archived and did not change.", False
    End If

    Exit Sub

ErrorHandler:
    errNum = Err.Number
    errDesc = Err.description
    On Error Resume Next
    If wasProtectedBudget Then wsBudget.Protect Password:="", UserInterfaceOnly:=True
    If wasProtectedBM Then wsBM.Protect Password:="", UserInterfaceOnly:=True
    modFinance.EndBatch
    Debug.Print "ClearCurrentYearBudget error: " & errNum & " - " & errDesc
    SetStatus "Clearing this year's budget didn't complete because of an unexpected error (" & _
              modFinance.ErrorDetail(errNum, errDesc) & ").", True
End Sub

' ============================================================
' PRIVATE: Category Section Building
' ============================================================

Private Sub AssignCategoriesToSections(tblCat As ListObject, _
                                       ByVal budgetYear As Long, _
                                       ByRef incomeRows As Collection, _
                                       ByRef fixedRows As Collection, _
                                       ByRef discrRows As Collection)
    ' Sorts the Income and Expense categories, leaving out the system
    ' ones, into the grid's three sections, each in name order. An
    ' inactive category is included, its name followed by " (inactive)",
    ' while budgetYear or the year before has a budgeted amount, archived
    ' spending or an entry for it, so the year's totals still count it.
    ' The categories are read in one block.
    Dim i As Long
    Dim colCatID As Long, colCatName As Long, colCatGroup As Long
    Dim colCatType As Long, colIsSystem As Long, colIsActive As Long
    Dim colIsDisc As Long
    Dim hasDisc As Boolean
    Dim body As Variant
    Dim catType As String
    Dim catDict As Object
    Dim isDisc As Boolean
    Dim isInactive As Boolean
    Dim catName As String
    Dim history As Object

    colCatID = tblCat.ListColumns("CategoryID").Index
    colCatName = tblCat.ListColumns("Category").Index
    colCatGroup = tblCat.ListColumns("CategoryGroup").Index
    colCatType = tblCat.ListColumns("CategoryType").Index
    colIsSystem = tblCat.ListColumns("IsSystem").Index
    colIsActive = tblCat.ListColumns("IsActive").Index

    ' A table without the discretionary column puts every expense in
    ' Fixed Expenses.
    colIsDisc = modFinance.TableColumnNumber(tblCat, "IsDiscretionary")
    hasDisc = (colIsDisc > 0)

    body = modFinance.ReadTableBody(tblCat)
    If Not IsArray(body) Then Exit Sub

    For i = 1 To UBound(body, 1)
        If modFinance.IsYesOrTrue(body(i, colIsSystem)) Then GoTo NextCat

        catType = Nz(body(i, colCatType), "")
        If catType <> "Expense" And catType <> "Income" Then GoTo NextCat

        isInactive = Not modFinance.IsYesOrTrue(body(i, colIsActive))
        If isInactive Then
            If history Is Nothing Then Set history = CategoriesWithHistory(budgetYear)
            If Not history.Exists(CStr(Nz(body(i, colCatID), ""))) Then GoTo NextCat
        End If

        catName = Nz(body(i, colCatName), "")
        Set catDict = CreateObject("Scripting.Dictionary")
        catDict("ID") = Nz(body(i, colCatID), "")
        If isInactive Then
            catDict("Name") = catName & " (inactive)"
        Else
            catDict("Name") = catName
        End If
        catDict("Group") = Nz(body(i, colCatGroup), "")
        catDict("Type") = catType

        isDisc = False
        If hasDisc Then isDisc = modFinance.IsYesOrTrue(body(i, colIsDisc))

        catDict("SortKey") = LCase(catName)

        If catType = "Income" Then
            InsertSorted incomeRows, catDict
        ElseIf isDisc Then
            InsertSorted discrRows, catDict
        Else
            InsertSorted fixedRows, catDict
        End If
NextCat:
    Next i
End Sub

' CategoriesWithHistory - the CategoryIDs (as keys) that budgetYear or
' the year before gives a budgeted amount (tbl_Budget), an archived
' budget or spending (tbl_BudgetArchive) or any entry (tbl_Transactions,
' dated January 1 of the year before to December 31 of budgetYear).
Private Function CategoriesWithHistory(ByVal budgetYear As Long) As Object
    Dim found As Object
    Dim tbl As ListObject
    Dim body As Variant
    Dim colCat As Long, colYear As Long, colBud As Long, colAct As Long
    Dim catCol As Variant, dateCol As Variant
    Dim i As Long, y As Long
    Dim key As String
    Dim firstDay As Date, lastDay As Date

    Set found = CreateObject("Scripting.Dictionary")
    Set CategoriesWithHistory = found

    ' Budget rows that hold an amount
    Set tbl = modFinance.GetTable(modFinance.TBL_BUDGET)
    body = modFinance.ReadTableBody(tbl)
    If IsArray(body) Then
        colCat = tbl.ListColumns("CategoryID").Index
        colYear = tbl.ListColumns("BudgetYear").Index
        colBud = tbl.ListColumns("BudgetAmount").Index
        For i = 1 To UBound(body, 1)
            y = CLng(Nz(body(i, colYear), 0))
            If y = budgetYear Or y = budgetYear - 1 Then
                key = CStr(Nz(body(i, colCat), ""))
                If Len(key) > 0 And modFinance.AsMoney(CDblSafe(body(i, colBud))) <> 0 Then found(key) = True
            End If
        Next i
    End If

    ' Archived months with a budget or spending
    Set tbl = GetBudgetArchiveTableSafe()
    body = modFinance.ReadTableBody(tbl)
    If IsArray(body) Then
        colCat = tbl.ListColumns("CategoryID").Index
        colYear = tbl.ListColumns("BudgetYear").Index
        colBud = tbl.ListColumns("BudgetAmount").Index
        colAct = tbl.ListColumns("ActualAmount").Index
        For i = 1 To UBound(body, 1)
            y = CLng(Nz(body(i, colYear), 0))
            If y = budgetYear Or y = budgetYear - 1 Then
                key = CStr(Nz(body(i, colCat), ""))
                If Len(key) > 0 Then
                    If modFinance.AsMoney(CDblSafe(body(i, colBud))) <> 0 Or _
                       modFinance.AsMoney(CDblSafe(body(i, colAct))) <> 0 Then found(key) = True
                End If
            End If
        Next i
    End If

    ' Entries dated in the two years
    Set tbl = modFinance.GetTable(modFinance.TBL_TRANSACTIONS)
    catCol = modFinance.ReadTableColumn(tbl, "CategoryID")
    dateCol = modFinance.ReadTableColumn(tbl, "TransDate")
    If IsArray(catCol) And IsArray(dateCol) Then
        firstDay = DateSerial(budgetYear - 1, 1, 1)
        lastDay = DateSerial(budgetYear, 12, 31)
        For i = 1 To UBound(catCol, 1)
            key = CStr(Nz(catCol(i, 1), ""))
            If Len(key) > 0 And IsDate(dateCol(i, 1)) Then
                If Int(CDate(dateCol(i, 1))) >= firstDay And Int(CDate(dateCol(i, 1))) <= lastDay Then
                    found(key) = True
                End If
            End If
        Next i
    End If
End Function

Private Sub InsertSorted(col As Collection, catDict As Object)
    Dim i As Long, newKey As String
    newKey = catDict("SortKey")
    For i = 1 To col.count
        If newKey < col(i)("SortKey") Then
            col.Add catDict, Before:=i
            Exit Sub
        End If
    Next i
    col.Add catDict
End Sub

' ============================================================
' PRIVATE: WriteCategoryBlock
' PERFORMANCE: Uses FormulaR1C1 bulk writes instead of
' cell-by-cell .Formula assignments. One write per column
' across all category rows.
' ============================================================

Private Sub WriteCategoryBlock(ws As Worksheet, ByRef currentRow As Long, _
                                categories As Collection, budgetYear As Long, _
                                budgetLookup As Object, isIncomeSection As Boolean, _
                                ByVal openFrom As Long)
    ' openFrom: the first month a rollover has not archived (1 = none
    ' archived, 13 = all). An archived month's Actual adds the archived
    ' actual to any entry dated in it later, and its Budgeted cell stays
    ' locked.

    If categories.count = 0 Then Exit Sub

    Dim catCount As Long: catCount = categories.count
    Dim startRow As Long: startRow = currentRow
    Dim endRow As Long: endRow = startRow + catCount - 1
    Dim yearRef As String: yearRef = Range(AB_YEAR).Address(True, True, xlR1C1)
    Dim i As Long, m As Long
    Dim catDict As Object
    Dim baseCol As Long: baseCol = GridBaseCol()

    ' R1C1 reference to hidden CatID column for same row
    Dim catRefR1C1 As String: catRefR1C1 = "RC" & CStr(baseCol + COL_CATID)

    ' Sign handling for income (negate to show positive)
    ' Every money formula is quantized to whole cents at the cell, so
    ' the over-budget cue and the totals never react to binary residue
    ' from summing many decimal amounts.
    Dim signOpen As String, signClose As String
    If isIncomeSection Then signOpen = "=ROUND(-(" Else signOpen = "=ROUND("
    If isIncomeSection Then signClose = "),2)" Else signClose = ",2)"

    ' --- STEP 1: Write names and IDs via array ---
    Dim arrAB() As Variant
    ReDim arrAB(1 To catCount, 1 To 2)
    For i = 1 To catCount
        Set catDict = categories(i)
        arrAB(i, 1) = catDict("Name")
        arrAB(i, 2) = catDict("ID")
    Next i
    ws.Range(ws.Cells(startRow, baseCol + COL_NAME), ws.Cells(endRow, baseCol + COL_CATID)).Value = arrAB

    ' Stripe helper: write 1 to the hidden helper column (anchor offset
    ' COL_STRIPE_HELPER) for every data row.  CF rule
    ' SUBTOTAL counts only these cells (visible data rows), giving
    ' clean parity regardless of section structure.
    Dim arrStripe() As Variant
    ReDim arrStripe(1 To catCount, 1 To 1)
    Dim si As Long
    For si = 1 To catCount: arrStripe(si, 1) = 1: Next si
    ws.Range(ws.Cells(startRow, baseCol + COL_STRIPE_HELPER), _
             ws.Cells(endRow, baseCol + COL_STRIPE_HELPER)).Value = arrStripe


    ' --- STEP 2: Write budget values via array (12 months) ---
    For m = 1 To 12
        Dim budgetCol As Long: budgetCol = baseCol + COL_FIRST_BUDGET + (m - 1) * 2
        Dim arrBud() As Variant
        ReDim arrBud(1 To catCount, 1 To 1)
        For i = 1 To catCount
            Dim lk As String: lk = categories(i)("ID") & "|" & m
            If budgetLookup.Exists(lk) Then
                arrBud(i, 1) = budgetLookup(lk)
            Else
                arrBud(i, 1) = 0
            End If
        Next i
        ws.Range(ws.Cells(startRow, budgetCol), ws.Cells(endRow, budgetCol)).Value = arrBud
    Next m

    ' --- STEP 3: Write actual formulas BULK via FormulaR1C1 ---
    ' An open month sums the live entries. An archived month adds the
    ' archived actual (display sign, income positive) to any live entry
    ' dated in it, one formula per row like the Previous Year column.
    Dim archMonthLookup As Object
    If openFrom > 1 Then Set archMonthLookup = BuildArchiveMonthActualLookup(budgetYear)
    Dim arrActF() As Variant
    Dim monthKey As String
    Dim monthArch As Double
    For m = 1 To 12
        Dim actCol As Long: actCol = baseCol + COL_FIRST_BUDGET + (m - 1) * 2 + 1
        Dim actFormula As String
        Dim liveMonth As String
        liveMonth = "SUMIFS(tbl_Transactions[Amount]," & _
            "tbl_Transactions[CategoryID]," & catRefR1C1 & "," & _
            "tbl_Transactions[TransType],""Charge""," & _
            "tbl_Transactions[MonthStart],DATE(" & yearRef & "," & m & ",1))" & _
            "-SUMIFS(tbl_Transactions[Amount]," & _
            "tbl_Transactions[CategoryID]," & catRefR1C1 & "," & _
            "tbl_Transactions[TransType],""Credit""," & _
            "tbl_Transactions[MonthStart],DATE(" & yearRef & "," & m & ",1))"

        If m < openFrom Then
            ReDim arrActF(1 To catCount, 1 To 1)
            For i = 1 To catCount
                monthKey = categories(i)("ID") & "|" & m
                monthArch = 0
                If archMonthLookup.Exists(monthKey) Then monthArch = modFinance.AsMoney(CDbl(archMonthLookup(monthKey)))
                ' Str$ always writes a period decimal, which is what R1C1 formulas expect
                If isIncomeSection Then
                    arrActF(i, 1) = "=ROUND(" & Trim$(Str$(monthArch)) & "-(" & liveMonth & "),2)"
                Else
                    arrActF(i, 1) = "=ROUND(" & Trim$(Str$(monthArch)) & "+" & liveMonth & ",2)"
                End If
            Next i
            ws.Range(ws.Cells(startRow, actCol), ws.Cells(endRow, actCol)).FormulaR1C1 = arrActF
        Else
            actFormula = signOpen & liveMonth & signClose
            ws.Range(ws.Cells(startRow, actCol), ws.Cells(endRow, actCol)).FormulaR1C1 = actFormula
        End If
    Next m

    ' Year Budget = SUM of 12 monthly budget columns (R1C1: one write)
    Dim yrBudR1C1 As String: yrBudR1C1 = "=ROUND("
    For m = 1 To 12
        If m > 1 Then yrBudR1C1 = yrBudR1C1 & "+"
        yrBudR1C1 = yrBudR1C1 & "RC" & (baseCol + COL_FIRST_BUDGET + (m - 1) * 2)
    Next m
    yrBudR1C1 = yrBudR1C1 & ",2)"
    ws.Range(ws.Cells(startRow, baseCol + COL_YEAR_BUDGET), _
             ws.Cells(endRow, baseCol + COL_YEAR_BUDGET)).FormulaR1C1 = yrBudR1C1

    ' Year Actual = SUM of 12 monthly actual columns
    Dim yrActR1C1 As String: yrActR1C1 = "=ROUND("
    For m = 1 To 12
        If m > 1 Then yrActR1C1 = yrActR1C1 & "+"
        yrActR1C1 = yrActR1C1 & "RC" & (baseCol + COL_FIRST_BUDGET + (m - 1) * 2 + 1)
    Next m
    yrActR1C1 = yrActR1C1 & ",2)"
    ws.Range(ws.Cells(startRow, baseCol + COL_YEAR_ACTUAL), _
             ws.Cells(endRow, baseCol + COL_YEAR_ACTUAL)).FormulaR1C1 = yrActR1C1

    ' --- Prior Year Actual ---
    ' Archived months of the prior year are static amounts in
    ' tbl_BudgetArchive (display sign, income positive); any months of
    ' that year still live are summed from tbl_Transactions. Each cell
    ' adds the two, so a prior year rolled over mid-year still shows its
    ' full total, and a year never rolled over shows the live sum alone.
    Dim priorYear As Long: priorYear = budgetYear - 1
    Dim archLookup As Object
    Set archLookup = BuildArchiveActualLookup(priorYear)

    Dim liveTail As String
    liveTail = "SUMIFS(tbl_Transactions[Amount]," & _
        "tbl_Transactions[CategoryID]," & catRefR1C1 & "," & _
        "tbl_Transactions[TransType],""Charge""," & _
        "tbl_Transactions[MonthStart],"">=""" & "&DATE(" & yearRef & "-1,1,1)," & _
        "tbl_Transactions[MonthStart],""<=""" & "&DATE(" & yearRef & "-1,12,1))" & _
        "-SUMIFS(tbl_Transactions[Amount]," & _
        "tbl_Transactions[CategoryID]," & catRefR1C1 & "," & _
        "tbl_Transactions[TransType],""Credit""," & _
        "tbl_Transactions[MonthStart],"">=""" & "&DATE(" & yearRef & "-1,1,1)," & _
        "tbl_Transactions[MonthStart],""<=""" & "&DATE(" & yearRef & "-1,12,1))"

    Dim arrPriorF() As Variant
    ReDim arrPriorF(1 To catCount, 1 To 1)
    For i = 1 To catCount
        Dim archKey As String: archKey = categories(i)("ID")
        Dim archVal As Double: archVal = 0
        If archLookup.Exists(archKey) Then archVal = modFinance.AsMoney(CDbl(archLookup(archKey)))
        ' Str$ always writes a period decimal, which is what R1C1 formulas expect
        If isIncomeSection Then
            arrPriorF(i, 1) = "=ROUND(" & Trim$(Str$(archVal)) & "-(" & liveTail & "),2)"
        Else
            arrPriorF(i, 1) = "=ROUND(" & Trim$(Str$(archVal)) & "+" & liveTail & ",2)"
        End If
    Next i
    ws.Range(ws.Cells(startRow, baseCol + COL_PRIOR_YEAR), _
             ws.Cells(endRow, baseCol + COL_PRIOR_YEAR)).FormulaR1C1 = arrPriorF

    ' --- STEP 4: Protection state ---
    ' Appearance is fully native (styles + CF); this step only sets
    ' the lock states.  Stripe painting is owned by the sheet's CF
    ' rule, which counts visible stripe-helper cells continuously
    ' across all sections; VBA does not paint alternating fills.
    Dim blockRange As Range
    Set blockRange = ws.Range(ws.Cells(startRow, baseCol + COL_NAME), ws.Cells(endRow, baseCol + COL_GRID_LAST))

    ' Lock entire block first
    blockRange.Locked = True

    ' Unlock the monthly budget input columns of the months a rollover
    ' has not archived
    For m = openFrom To 12
        Dim bCol As Long: bCol = baseCol + COL_FIRST_BUDGET + (m - 1) * 2
        Dim inputRng As Range
        Set inputRng = ws.Range(ws.Cells(startRow, bCol), ws.Cells(endRow, bCol))
        inputRng.Locked = False
    Next m

    currentRow = endRow + 1
End Sub

' ============================================================
' PRIVATE: Section Headers, Totals, Spacers
' ============================================================

Private Sub WriteSectionHeader(ws As Worksheet, ByVal rowNum As Long, headerText As String)
    ' Writes values + visibility.  CF handles bold + color.  Font size
    ' is not CF-changeable, so VBA sets it here on the row range
    ' (data-dependent presentation, justified exception).
    Dim baseCol As Long: baseCol = GridBaseCol()
    ws.Rows(rowNum).Hidden = False
    ws.Cells(rowNum, baseCol + COL_NAME).Value = headerText
    ws.Cells(rowNum, baseCol + COL_CATID).Value = modTheme.MARKER_SECTION
    ws.Range(ws.Cells(rowNum, baseCol + COL_NAME), _
             ws.Cells(rowNum, baseCol + COL_GRID_LAST)).Font.Size = modTheme.FONT_SIZE_SECTION
End Sub

Private Sub WriteSpacerRow(ws As Worksheet, ByVal rowNum As Long)
    ' Blank separator row between grid sections.  Writes ONLY the
    ' row-type marker to the hidden marker column; the sheet CF rule
    ' keyed on the spacer marker suppresses banding and striping so
    ' the row renders blank.  The row is locked (it accepts no
    ' input), and every save/fill handler already skips rows whose
    ' marker starts with the marker prefix.
    Dim baseCol As Long: baseCol = GridBaseCol()
    ws.Rows(rowNum).Hidden = False
    ws.Cells(rowNum, baseCol + COL_CATID).Value = modTheme.MARKER_SPACER
    ws.Range(ws.Cells(rowNum, baseCol + COL_NAME), _
             ws.Cells(rowNum, baseCol + COL_GRID_LAST)).Locked = True
End Sub

Private Sub WriteSectionTotal(ws As Worksheet, ByVal rowNum As Long, _
                               totalLabel As String, startRow As Long, endRow As Long)
    ' Writes values, formulas, and locks; native + CF handle styling.
    Dim baseCol As Long: baseCol = GridBaseCol()
    ws.Rows(rowNum).Hidden = False
    ws.Cells(rowNum, baseCol + COL_NAME).Value = totalLabel
    ws.Cells(rowNum, baseCol + COL_CATID).Value = modTheme.MARKER_TOTAL

    Dim c As Long
    For c = baseCol + COL_FIRST_BUDGET To baseCol + COL_GRID_LAST
        If startRow <= endRow Then
            ws.Cells(rowNum, c).Formula = "=SUM(" & _
                ws.Cells(startRow, c).Address(False, False) & ":" & _
                ws.Cells(endRow, c).Address(False, False) & ")"
        Else
            ws.Cells(rowNum, c).Value = 0
        End If
    Next c

    ' Marker font size (data-dependent presentation, justified
    ' exception; the refresh clear restores the data baseline first)
    ws.Range(ws.Cells(rowNum, baseCol + COL_NAME), _
             ws.Cells(rowNum, baseCol + COL_GRID_LAST)).Font.Size = modTheme.FONT_SIZE_TOTAL

    ' Lock the row from edits
    ws.Range(ws.Cells(rowNum, baseCol + COL_NAME), ws.Cells(rowNum, baseCol + COL_GRID_LAST)).Locked = True
End Sub

' ============================================================
' PRIVATE: Core Summary (always visible)
' ============================================================

Private Sub WriteCoreSummary(ws As Worksheet, ByRef currentRow As Long, _
                              incomeTotalRow As Long, fixedTotalRow As Long, _
                              discrTotalRow As Long)
    Dim c As Long
    Dim fullRng As Range
    Dim baseCol As Long: baseCol = GridBaseCol()

    ' Total Income
    Set fullRng = ws.Range(ws.Cells(currentRow, baseCol + COL_NAME), ws.Cells(currentRow, baseCol + COL_GRID_LAST))
    ws.Cells(currentRow, baseCol + COL_NAME).Value = "Total Income"
    ws.Cells(currentRow, baseCol + COL_CATID).Value = modTheme.MARKER_SUMMARY
    fullRng.Font.Size = modTheme.FONT_SIZE_SUMMARY
    For c = baseCol + COL_FIRST_BUDGET To baseCol + COL_GRID_LAST
        ws.Cells(currentRow, c).Formula = "=" & ws.Cells(incomeTotalRow, c).Address(False, False)
        ws.Cells(currentRow, c).Locked = True
    Next c
    Dim summaryIncomeRow As Long: summaryIncomeRow = currentRow
    currentRow = currentRow + 1

    ' Total Expenses
    Set fullRng = ws.Range(ws.Cells(currentRow, baseCol + COL_NAME), ws.Cells(currentRow, baseCol + COL_GRID_LAST))
    ws.Cells(currentRow, baseCol + COL_NAME).Value = "Total Expenses"
    ws.Cells(currentRow, baseCol + COL_CATID).Value = modTheme.MARKER_SUMMARY
    fullRng.Font.Size = modTheme.FONT_SIZE_SUMMARY
    For c = baseCol + COL_FIRST_BUDGET To baseCol + COL_GRID_LAST
        Dim ef As String
        ef = "=" & ws.Cells(fixedTotalRow, c).Address(False, False) & _
             "+" & ws.Cells(discrTotalRow, c).Address(False, False)
        ws.Cells(currentRow, c).Formula = ef
        ws.Cells(currentRow, c).Locked = True
    Next c
    Dim summaryExpenseRow As Long: summaryExpenseRow = currentRow
    currentRow = currentRow + 1

    ' Net
    Dim netRng As Range
    Set netRng = ws.Range(ws.Cells(currentRow, baseCol + COL_NAME), ws.Cells(currentRow, baseCol + COL_GRID_LAST))
    ws.Cells(currentRow, baseCol + COL_NAME).Value = "Net (Income - Expenses)"
    ' Net formats via the section-total path: the row-type marker CF
    ' rule for totals owns its appearance natively.
    ws.Cells(currentRow, baseCol + COL_CATID).Value = modTheme.MARKER_TOTAL
    netRng.Font.Size = modTheme.FONT_SIZE_TOTAL
    For c = baseCol + COL_FIRST_BUDGET To baseCol + COL_GRID_LAST
        ws.Cells(currentRow, c).Formula = "=" & _
            ws.Cells(summaryIncomeRow, c).Address(False, False) & "-" & _
            ws.Cells(summaryExpenseRow, c).Address(False, False)
        ws.Cells(currentRow, c).Locked = True
    Next c
    currentRow = currentRow + 1
End Sub

' ============================================================
' PRIVATE: Data Access Helpers
' ============================================================

Private Function BuildBudgetLookup(tblBudget As ListObject, budgetYear As Long) As Object
    ' The year's budget amounts keyed "CategoryID|month", from the budget
    ' rows read in one block.
    Dim dict As Object: Set dict = CreateObject("Scripting.Dictionary")
    If tblBudget.ListRows.count = 0 Then Set BuildBudgetLookup = dict: Exit Function

    Dim colBID As Long: colBID = tblBudget.ListColumns("BudgetID").Index
    If tblBudget.ListRows.count = 1 Then
        If Nz(tblBudget.ListRows(1).Range.Cells(1, colBID).Value, "") = "" Then
            Set BuildBudgetLookup = dict: Exit Function
        End If
    End If

    Dim colCatID As Long, colYear As Long, colMonth As Long, colAmount As Long
    colCatID = tblBudget.ListColumns("CategoryID").Index
    colYear = tblBudget.ListColumns("BudgetYear").Index
    colMonth = tblBudget.ListColumns("BudgetMonth").Index
    colAmount = tblBudget.ListColumns("BudgetAmount").Index

    Dim body As Variant
    body = modFinance.ReadTableBody(tblBudget)
    If Not IsArray(body) Then Set BuildBudgetLookup = dict: Exit Function

    Dim i As Long
    Dim key As String
    For i = 1 To UBound(body, 1)
        If CLng(Nz(body(i, colYear), 0)) = budgetYear Then
            key = Nz(body(i, colCatID), "") & "|" & CLng(Nz(body(i, colMonth), 0))
            dict(key) = CDblSafe(body(i, colAmount))
        End If
    Next i
    Set BuildBudgetLookup = dict
End Function

Private Function BuildArchiveBudgetLookup(budgetYear As Long) As Object
    ' The year's archived budget amounts keyed "CategoryID|month", from
    ' the archive read in one block.
    Dim dict As Object: Set dict = CreateObject("Scripting.Dictionary")
    Set BuildArchiveBudgetLookup = dict

    Dim tblArch As ListObject
    Set tblArch = GetBudgetArchiveTableSafe()
    If tblArch Is Nothing Then Exit Function
    If tblArch.ListRows.count = 0 Then Exit Function

    Dim colID As Long: colID = tblArch.ListColumns("ArchiveID").Index
    If Nz(tblArch.ListRows(1).Range.Cells(1, colID).Value, "") = "" Then Exit Function

    Dim colCatID As Long: colCatID = tblArch.ListColumns("CategoryID").Index
    Dim colYear As Long: colYear = tblArch.ListColumns("BudgetYear").Index
    Dim colMonth As Long: colMonth = tblArch.ListColumns("BudgetMonth").Index
    Dim colBudAmt As Long: colBudAmt = tblArch.ListColumns("BudgetAmount").Index

    Dim body As Variant
    body = modFinance.ReadTableBody(tblArch)
    If Not IsArray(body) Then Exit Function

    Dim i As Long
    Dim key As String
    For i = 1 To UBound(body, 1)
        If CLng(Nz(body(i, colYear), 0)) = budgetYear Then
            key = Nz(body(i, colCatID), "") & "|" & CLng(Nz(body(i, colMonth), 0))
            dict(key) = CDblSafe(body(i, colBudAmt))
        End If
    Next i
    Set BuildArchiveBudgetLookup = dict
End Function

Private Function BuildArchiveActualLookup(budgetYear As Long) As Object
    ' The year's archived spending per category (monthly rows summed),
    ' from the archive read in one block.
    Dim dict As Object: Set dict = CreateObject("Scripting.Dictionary")
    Set BuildArchiveActualLookup = dict

    Dim tblArch As ListObject
    Set tblArch = GetBudgetArchiveTableSafe()
    If tblArch Is Nothing Then Exit Function
    If tblArch.ListRows.count = 0 Then Exit Function

    Dim colID As Long: colID = tblArch.ListColumns("ArchiveID").Index
    If Nz(tblArch.ListRows(1).Range.Cells(1, colID).Value, "") = "" Then Exit Function

    Dim colCatID As Long: colCatID = tblArch.ListColumns("CategoryID").Index
    Dim colYear As Long: colYear = tblArch.ListColumns("BudgetYear").Index
    Dim colMonth As Long: colMonth = tblArch.ListColumns("BudgetMonth").Index
    Dim colActual As Long: colActual = tblArch.ListColumns("ActualAmount").Index

    Dim body As Variant
    body = modFinance.ReadTableBody(tblArch)
    If Not IsArray(body) Then Exit Function

    Dim i As Long
    Dim mth As Long
    Dim catKey As String
    Dim actVal As Double
    For i = 1 To UBound(body, 1)
        If CLng(Nz(body(i, colYear), 0)) = budgetYear Then
            mth = CLng(Nz(body(i, colMonth), 0))
            If mth > 0 Then  ' Skip annual (month=0) rows; sum monthly
                catKey = Nz(body(i, colCatID), "")
                actVal = CDblSafe(body(i, colActual))
                If dict.Exists(catKey) Then
                    dict(catKey) = dict(catKey) + actVal
                Else
                    dict(catKey) = actVal
                End If
            End If
        End If
    Next i
    Set BuildArchiveActualLookup = dict
End Function

Private Function BuildArchiveMonthActualLookup(ByVal budgetYear As Long) As Object
    ' Archived actual amount per category per month of the year, keyed
    ' "CategoryID|month" (display sign, income positive). Rows with no
    ' ArchiveID (a blank first row) and yearly rows (month 0) are left out.
    Dim dict As Object: Set dict = CreateObject("Scripting.Dictionary")
    Set BuildArchiveMonthActualLookup = dict

    Dim tblArch As ListObject
    Set tblArch = GetBudgetArchiveTableSafe()
    If tblArch Is Nothing Then Exit Function
    If tblArch.ListRows.count = 0 Then Exit Function

    Dim colID As Long: colID = tblArch.ListColumns("ArchiveID").Index
    Dim colCatID As Long: colCatID = tblArch.ListColumns("CategoryID").Index
    Dim colYear As Long: colYear = tblArch.ListColumns("BudgetYear").Index
    Dim colMonth As Long: colMonth = tblArch.ListColumns("BudgetMonth").Index
    Dim colActual As Long: colActual = tblArch.ListColumns("ActualAmount").Index

    Dim vals As Variant
    vals = tblArch.DataBodyRange.Value

    Dim i As Long
    Dim mth As Long
    Dim actKey As String
    For i = 1 To tblArch.ListRows.count
        If Nz(vals(i, colID), "") <> "" Then
            If CLng(Nz(vals(i, colYear), 0)) = budgetYear Then
                mth = CLng(Nz(vals(i, colMonth), 0))
                If mth >= 1 And mth <= 12 Then
                    actKey = Nz(vals(i, colCatID), "") & "|" & mth
                    If dict.Exists(actKey) Then
                        dict(actKey) = modFinance.AsMoney(CDbl(dict(actKey)) + CDblSafe(vals(i, colActual)))
                    Else
                        dict(actKey) = modFinance.AsMoney(CDblSafe(vals(i, colActual)))
                    End If
                End If
            End If
        End If
    Next i
End Function

Private Sub AddArchivedBudgets(lookup As Object, ByVal budgetYear As Long, ByVal openFrom As Long)
    ' Adds the archived budgeted amount of every archived month of the
    ' year to the grid's lookup (keys "CategoryID|month"), so an archived
    ' month shows what the Spending report counts for it: the archived
    ' amount, plus any live amount left in that month.
    Dim archLookup As Object
    Dim archKey As Variant
    Dim parts As Variant
    Dim mth As Long

    Set archLookup = BuildArchiveBudgetLookup(budgetYear)
    For Each archKey In archLookup.keys
        parts = Split(CStr(archKey), "|")
        If UBound(parts) = 1 Then
            mth = CLng(parts(1))
            If mth >= 1 And mth < openFrom Then
                If lookup.Exists(archKey) Then
                    lookup(archKey) = modFinance.AsMoney(CDbl(lookup(archKey)) + CDbl(archLookup(archKey)))
                Else
                    lookup(archKey) = modFinance.AsMoney(CDbl(archLookup(archKey)))
                End If
            End If
        End If
    Next archKey
End Sub

Private Function GetBudgetArchiveTableSafe() As ListObject
    Set GetBudgetArchiveTableSafe = Nothing
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("data_arch_budget")
    If Not ws Is Nothing Then
        Set GetBudgetArchiveTableSafe = ws.ListObjects("tbl_BudgetArchive")
    End If
    On Error GoTo 0
End Function

Private Function LookupCategoryType(ByVal catID As String) As String
    ' Returns the CategoryType for one category, or an empty string
    ' if the category is not found.
    LookupCategoryType = ""
    If catID = "" Then Exit Function

    Dim tblCats As ListObject
    Set tblCats = modFinance.GetTable("tbl_Categories")
    If tblCats Is Nothing Then Exit Function
    If tblCats.ListRows.count = 0 Then Exit Function

    Dim colID As Long, colType As Long
    colID = tblCats.ListColumns("CategoryID").Index
    colType = tblCats.ListColumns("CategoryType").Index

    Dim i As Long
    For i = 1 To tblCats.ListRows.count
        If Nz(tblCats.ListRows(i).Range.Cells(1, colID).Value, "") = catID Then
            LookupCategoryType = CStr(Nz(tblCats.ListRows(i).Range.Cells(1, colType).Value, ""))
            Exit Function
        End If
    Next i
End Function

' ============================================================
' Grid Management
' ============================================================

Private Sub ClearDataArea(ws As Worksheet, dataStart As Range)
    ' Fixed-window canonical clear: Values + helper column.
    ' Native cell formatting and structural CF rules are preserved.
    Dim baseCol As Long: baseCol = dataStart.Column
    Dim gridLastRow As Long
    gridLastRow = dataStart.row + DEFAULT_GRID_ROWS - 1

    ' Clear values across the visible data window (Category name through Prior Year Actual)
    ws.Range(ws.Cells(dataStart.row, baseCol + COL_NAME), _
             ws.Cells(gridLastRow, baseCol + COL_GRID_LAST)).ClearContents

    ' Clear the hidden stripe helper column
    ws.Range(ws.Cells(dataStart.row, baseCol + COL_STRIPE_HELPER), _
             ws.Cells(gridLastRow, baseCol + COL_STRIPE_HELPER)).ClearContents

    ' Reset Font.Size to data baseline (11pt).  Section headers got
    ' 16pt during last refresh; if their row index shifts this refresh,
    ' the cells inheriting must reset to baseline.
    ws.Range(ws.Cells(dataStart.row, baseCol + COL_NAME), _
             ws.Cells(gridLastRow, baseCol + COL_GRID_LAST)).Font.Size = modTheme.FONT_SIZE_DATA

    ' Unlock all cells (some may be locked by prior section totals)
    ws.Range(ws.Cells(dataStart.row, baseCol + COL_NAME), _
             ws.Cells(gridLastRow, baseCol + COL_GRID_LAST)).Locked = False

    ' All grid rows visible to start, shown in one write (populate code
    ' re-hides via HideGridTail)
    ws.Range(ws.Cells(dataStart.row, baseCol), ws.Cells(gridLastRow, baseCol)).EntireRow.Hidden = False
End Sub

Private Function FindLastDataRow(ws As Worksheet, dataStart As Range) As Long
    Dim lr As Long: lr = ws.Cells(ws.Rows.count, dataStart.Column + COL_NAME).End(xlUp).row
    If lr < dataStart.row Then lr = dataStart.row
    FindLastDataRow = lr
End Function

' ============================================================
' Utility
' ============================================================

Private Sub SetStatus(message As String, isErrorMsg As Boolean)
    ' Budgeting's status line (modFinance.WriteStatusLine writes the
    ' message and its severity; native formatting owns the colors).
    ' Severity: 0 = informational, 1 = error.
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(modFinance.SH_BUDGET_MANAGER)
    On Error GoTo 0
    If isErrorMsg Then
        modFinance.WriteStatusLine ws, AB_STATUS, message, modFinance.SEV_ERROR
    Else
        modFinance.WriteStatusLine ws, AB_STATUS, message, modFinance.SEV_INFO
    End If
End Sub

Private Function CDblSafe(v As Variant) As Double
    On Error Resume Next
    If IsEmpty(v) Or IsNull(v) Or v = "" Then CDblSafe = 0 Else CDblSafe = CDbl(v)
    On Error GoTo 0
End Function

' Returns a single SUMMARY alert counting EXPENSE categories whose
' spending this month (charges less credits in the register, as the
' Budgeting grid counts it) is above their budget for the month.
' Categories with no budget for the month (0) are not tracked; income
' above its budget is not overspending. The register is read only when
' some expense category is budgeted this month.
Public Function CollectBudgetOverspendAlerts() As Collection
    Dim result As Collection
    Set result = New Collection
    Set CollectBudgetOverspendAlerts = result

    Dim tblBudget As ListObject
    Set tblBudget = modFinance.GetTable("tbl_Budget")
    If tblBudget Is Nothing Then Exit Function
    If tblBudget.ListRows.count = 0 Then Exit Function

    Dim tblCats As ListObject
    Set tblCats = modFinance.GetTable("tbl_Categories")
    If tblCats Is Nothing Then Exit Function

    Dim todayDate As Date
    todayDate = CDate(ThisWorkbook.names("Config_TodayNonVol").RefersToRange.Value)

    Dim currentYear As Long, currentMonth As Long
    currentYear = Year(todayDate)
    currentMonth = Month(todayDate)

    ' Build CategoryID -> CategoryType lookup once
    Dim catTypeMap As Object
    Set catTypeMap = CreateObject("Scripting.Dictionary")

    Dim catCol1 As Long, catCol2 As Long
    catCol1 = tblCats.ListColumns("CategoryID").Index
    catCol2 = tblCats.ListColumns("CategoryType").Index

    Dim tplCats As Long: tplCats = modFinance.DetectTemplateRow(tblCats)

    Dim catBody As Variant
    Dim k As Long, catID As String, catType As String
    catBody = modFinance.ReadTableBody(tblCats)
    If IsArray(catBody) Then
        For k = 1 To UBound(catBody, 1)
            If k <> tplCats Then
                catID = CStr(modFinance.Nz(catBody(k, catCol1), ""))
                If catID <> "" Then
                    catType = CStr(modFinance.Nz(catBody(k, catCol2), ""))
                    catTypeMap(catID) = catType
                End If
            End If
        Next k
    End If

    ' This month's budget of each budgeted Expense category
    Dim colCatID As Long, colYear As Long, colMonth As Long
    Dim colBudgetAmt As Long, colIsActive As Long
    colCatID = tblBudget.ListColumns("CategoryID").Index
    colYear = tblBudget.ListColumns("BudgetYear").Index
    colMonth = tblBudget.ListColumns("BudgetMonth").Index
    colBudgetAmt = tblBudget.ListColumns("BudgetAmount").Index
    colIsActive = tblBudget.ListColumns("IsActive").Index

    Dim tplBudget As Long: tplBudget = modFinance.DetectTemplateRow(tblBudget)

    Dim budgeted As Object
    Set budgeted = CreateObject("Scripting.Dictionary")
    Dim i As Long
    Dim yearVal As Variant, monthVal As Variant
    Dim budgetAmt As Double
    Dim rowCatID As String

    Dim budBody As Variant
    budBody = modFinance.ReadTableBody(tblBudget)
    If Not IsArray(budBody) Then Exit Function

    For i = 1 To UBound(budBody, 1)
        If i <> tplBudget Then
            If modFinance.IsYesOrTrue(budBody(i, colIsActive)) Then
                yearVal = budBody(i, colYear)
                monthVal = budBody(i, colMonth)
                If IsNumeric(yearVal) And IsNumeric(monthVal) Then
                    If CLng(yearVal) = currentYear And CLng(monthVal) = currentMonth Then
                        budgetAmt = CDbl(modFinance.Nz(budBody(i, colBudgetAmt), 0))
                        ' Skip 0-budget categories (not tracked)
                        If budgetAmt > 0 Then
                            rowCatID = CStr(modFinance.Nz(budBody(i, colCatID), ""))
                            If catTypeMap.Exists(rowCatID) Then
                                If catTypeMap(rowCatID) = "Expense" Then
                                    budgeted(rowCatID) = budgetAmt
                                End If
                            End If
                        End If
                    End If
                End If
            End If
        End If
    Next i
    If budgeted.count = 0 Then Exit Function

    ' This month's spending of those categories, from the register in one
    ' read of four columns
    Dim tblTrans As ListObject
    Set tblTrans = modFinance.GetTable(modFinance.TBL_TRANSACTIONS)
    Dim tCat As Variant, tType As Variant, tAmt As Variant, tDate As Variant
    tCat = modFinance.ReadTableColumn(tblTrans, "CategoryID")
    tType = modFinance.ReadTableColumn(tblTrans, "TransType")
    tAmt = modFinance.ReadTableColumn(tblTrans, "Amount")
    tDate = modFinance.ReadTableColumn(tblTrans, "TransDate")
    If Not (IsArray(tCat) And IsArray(tType) And IsArray(tAmt) And IsArray(tDate)) Then Exit Function

    Dim monthStart As Date, monthEnd As Date
    monthStart = DateSerial(currentYear, currentMonth, 1)
    monthEnd = DateSerial(currentYear, currentMonth + 1, 0)

    Dim spent As Object
    Set spent = CreateObject("Scripting.Dictionary")
    Dim tT As String
    Dim amt As Double
    For i = 1 To UBound(tCat, 1)
        rowCatID = CStr(modFinance.Nz(tCat(i, 1), ""))
        If budgeted.Exists(rowCatID) And IsDate(tDate(i, 1)) Then
            If Int(CDate(tDate(i, 1))) >= monthStart And Int(CDate(tDate(i, 1))) <= monthEnd Then
                tT = CStr(modFinance.Nz(tType(i, 1), ""))
                If tT = "Charge" Or tT = "Credit" Then
                    amt = CDblSafe(tAmt(i, 1))
                    If tT = "Credit" Then amt = -amt
                    If spent.Exists(rowCatID) Then
                        spent(rowCatID) = spent(rowCatID) + amt
                    Else
                        spent.Add rowCatID, amt
                    End If
                End If
            End If
        End If
    Next i

    Dim overspendCount As Long: overspendCount = 0
    Dim budKey As Variant
    For Each budKey In budgeted.keys
        If spent.Exists(budKey) Then
            If modFinance.AsMoney(CDbl(spent(budKey))) > CDbl(budgeted(budKey)) Then
                overspendCount = overspendCount + 1
            End If
        End If
    Next budKey

    If overspendCount > 0 Then
        Dim msg As String, alertID As String
        If overspendCount = 1 Then
            msg = "1 Category Over Budget This Month."
        Else
            msg = overspendCount & " Categories Over Budget This Month."
        End If
        alertID = "BUDGET-OVERSPEND-" & Format(todayDate, "yyyymm")
        result.Add modAlerts.NewAlertRecord( _
            modAlerts.ALERT_PRIORITY_LOW, "Budget", msg, alertID)
    End If
End Function
