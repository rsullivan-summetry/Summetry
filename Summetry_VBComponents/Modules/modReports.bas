Attribute VB_Name = "modReports"
Option Explicit
' Computed-currency writes route through modFinance.AsMoney.

' Module-level constants and state
Private Const DR_NOT_IN_PLAN_MAX_ROWS As Long = 40
Private Const RPT_GC_ROW_CODE As Long = 14   ' hidden row-code column, offset from each report's table anchor
Private Const RPT_GRID_ROWS   As Long = 200  ' rows in the Net Worth report's grid window
Private Const TX_GRID_ROWS    As Long = 250  ' rows in the Tax report's grid window
Private Const RPT_GRID_COLS   As Long = 2    ' label column + amount column

' Reentry guard for BuildDebtProgressReport. Prevents recursion
' when called from rpt_Debt Worksheet_Activate while internal
' refresh work activates other sheets.
Private mInDebtRefresh As Boolean

' ============================================================
' modReports - VBA-populated report tables and charts
'
' Reports with structurally non-uniform layouts (sections,
' sub-sections, subtotals) or with dynamic chart series live
' here. Spill-formula reports do not need this module.
'
' Currently hosts:
'   BuildTaxTransReport     - rpt_TaxTrans sectioned table
'   BuildDebtProgressReport - rpt_Debt chart + table
'   BuildDebtNotInPlanCard  - rpt_Debt secondary card
' ============================================================

' ============================================================
' BuildTaxTransReport
'
' Walks tbl_Categories filtered to non-empty TaxForm, computes
' the net amount per category for the selected tax year using
' Charge-minus-Credit logic (sign aware per CategoryType), and
' writes a sectioned table starting at the TX_TableAnchor cell.
'
' Categories with zero net activity in the year are hidden.
' TaxFormLines with no qualifying categories are hidden.
' TaxForms with no qualifying TaxFormLines are hidden.
' ============================================================

Public Sub BuildTaxTransReport(Optional ByVal fromBuild As Boolean = False)
    ' fromBuild: True when a build routine calls this. A failure is then
    ' passed up after the cleanup, so the build report shows the step as
    ' failed; opening the sheet only shows the line in the status cell.
    On Error GoTo CleanFail

    Dim ws As Worksheet
    Dim errNum As Long
    Dim errDesc As String
    Dim batchOpen As Boolean
    Set ws = ThisWorkbook.Worksheets(modFinance.SH_REPORT_TAX_TRANS)
    On Error Resume Next
    ws.Range("TX_StatusMessage").Value = ""
    On Error GoTo CleanFail

    Dim anchor As Range
    On Error Resume Next
    Set anchor = ThisWorkbook.names("TX_TableAnchor").RefersToRange
    On Error GoTo CleanFail
    If anchor Is Nothing Then
        Err.Raise vbObjectError + 513, "BuildTaxTransReport", "the name TX_TableAnchor is missing"
    End If

    Dim taxYear As Long
    On Error Resume Next
    taxYear = CLng(ThisWorkbook.names("TX_Year").RefersToRange.Value)
    On Error GoTo CleanFail
    If taxYear = 0 Then
        ClearTaxTransTable ws, anchor
        Exit Sub
    End If

    Dim yearStart As Date, yearEnd As Date
    yearStart = DateSerial(taxYear, 1, 1)
    yearEnd = DateSerial(taxYear, 12, 31)

    modFinance.BeginBatch
    batchOpen = True
    modFinance.UnprotectSheet ws

    ClearTaxTransTable ws, anchor

    Dim tblCats As ListObject, tblTrans As ListObject
    Set tblCats = modFinance.GetTable(modFinance.TBL_CATEGORIES)
    Set tblTrans = modFinance.GetTable(modFinance.TBL_TRANSACTIONS)
    If tblCats Is Nothing Or tblTrans Is Nothing Then
        Err.Raise vbObjectError + 513, "BuildTaxTransReport", _
                  "the categories table or the transactions table was not found"
    End If
    If tblCats.ListRows.count = 0 Then GoTo Finalize

    Dim catData As Variant
    catData = tblCats.DataBodyRange.Value

    Dim colCatID As Long, colCatName As Long, colCatType As Long
    Dim colTaxForm As Long, colTaxLine As Long
    colCatID = tblCats.ListColumns("CategoryID").Index
    colCatName = tblCats.ListColumns("Category").Index
    colCatType = tblCats.ListColumns("CategoryType").Index
    colTaxForm = tblCats.ListColumns("TaxForm").Index
    colTaxLine = tblCats.ListColumns("TaxFormLine").Index

    Dim records As Collection
    Set records = New Collection

    ' What a Periodic Rollover archived of the year, per category
    Dim archived As Object
    Set archived = ArchivedYearTotals(taxYear)

    Dim r As Long
    Dim taxForm As String, taxFormLine As String
    Dim catID As String, catName As String, catType As String
    Dim chargeSum As Double, creditSum As Double, netAmt As Double

    For r = 1 To UBound(catData, 1)
        catID = CStr(modFinance.Nz(catData(r, colCatID), ""))
        If Len(catID) = 0 Then GoTo NextCat

        taxForm = CStr(modFinance.Nz(catData(r, colTaxForm), ""))
        If Len(taxForm) = 0 Then GoTo NextCat

        taxFormLine = CStr(modFinance.Nz(catData(r, colTaxLine), ""))
        catName = CStr(modFinance.Nz(catData(r, colCatName), ""))
        catType = CStr(modFinance.Nz(catData(r, colCatType), ""))

        chargeSum = SumByCategoryAndType(tblTrans, catID, "Charge", yearStart, yearEnd) _
                  + SumByCategoryAndType(tblTrans, catID, "TransferOut", yearStart, yearEnd)
        creditSum = SumByCategoryAndType(tblTrans, catID, "Credit", yearStart, yearEnd) _
                  + SumByCategoryAndType(tblTrans, catID, "TransferIn", yearStart, yearEnd)

        If catType = "Income" Then
            netAmt = creditSum - chargeSum
        Else
            netAmt = chargeSum - creditSum
        End If

        ' The months a rollover archived are added from the totals it
        ' kept (stored as the report shows them: income and spending
        ' both positive). Entries still in the workbook are counted above.
        If archived.Exists(catID) Then
            netAmt = modFinance.AsMoney(netAmt + CDbl(archived(catID)))
        End If

        If netAmt = 0 Then GoTo NextCat

        Dim rec As Variant
        rec = Array(taxForm, taxFormLine, catName, catType, catID, netAmt)
        records.Add rec
NextCat:
    Next r

    If records.count = 0 Then
        WriteTaxEmptyState ws, taxYear
        GoTo Finalize
    End If

    SortTaxRecords records

    Dim writeRow As Long
    writeRow = anchor.row

    Dim curForm As String, curLine As String
    Dim formSubtotal As Double, lineSubtotal As Double
    Dim i As Long

    curForm = ""
    curLine = ""
    formSubtotal = 0
    lineSubtotal = 0

    For i = 1 To records.count
        Dim recArr As Variant
        recArr = records(i)
        Dim rForm As String, rLine As String, rCat As String, rAmt As Double
        rForm = CStr(recArr(0))
        rLine = CStr(recArr(1))
        rCat = CStr(recArr(2))
        rAmt = CDbl(recArr(5))

        If rForm <> curForm Then
            If curForm <> "" Then
                ' A form whose categories carry no line has no line
                ' subtotal: its rows sit under the form header alone
                If curLine <> "" Then
                    WriteLineSubtotal ws, writeRow, anchor.Column, curLine, lineSubtotal
                    writeRow = writeRow + 1
                    writeRow = writeRow + 1
                End If
                WriteFormSubtotal ws, writeRow, anchor.Column, curForm, formSubtotal
                writeRow = writeRow + 1
                writeRow = writeRow + 1
            End If
            WriteFormHeader ws, writeRow, anchor.Column, rForm
            writeRow = writeRow + 1
            curForm = rForm
            curLine = ""
            formSubtotal = 0
        End If

        If rLine <> curLine Then
            If curLine <> "" Then
                WriteLineSubtotal ws, writeRow, anchor.Column, curLine, lineSubtotal
                writeRow = writeRow + 1
                writeRow = writeRow + 1
            End If
            WriteLineHeader ws, writeRow, anchor.Column, rLine
            writeRow = writeRow + 1
            curLine = rLine
            lineSubtotal = 0
        End If

        WriteCategoryRow ws, writeRow, anchor.Column, rCat, rAmt
        writeRow = writeRow + 1
        lineSubtotal = lineSubtotal + rAmt
        formSubtotal = formSubtotal + rAmt
    Next i

    If curLine <> "" Then
        WriteLineSubtotal ws, writeRow, anchor.Column, curLine, lineSubtotal
        writeRow = writeRow + 1
        writeRow = writeRow + 1
    End If
    If curForm <> "" Then
        WriteFormSubtotal ws, writeRow, anchor.Column, curForm, formSubtotal
    End If

    ' No grand total: a cross-form total has no use when filing.
    UpdatePrintAreaBottom ws, writeRow

Finalize:
    modFinance.ReprotectSheet ws
    modFinance.EndBatch
    Exit Sub

CleanFail:
    errNum = Err.Number
    errDesc = Err.description
    On Error Resume Next
    ' The sheet says so: a half-drawn or old report under a blank status
    ' line looks finished
    ws.Range("TX_StatusMessage").Value = ReportFailureLine("report", errNum, errDesc)
    modFinance.ReprotectSheet ws
    ' A batch is closed only when this routine opened it: an error before
    ' that leaves a caller's batch (a build's) open
    If batchOpen Then modFinance.EndBatch
    On Error GoTo 0
    Debug.Print "BuildTaxTransReport error: " & errNum & " - " & errDesc
    If fromBuild Then Err.Raise errNum, "BuildTaxTransReport", errDesc
End Sub

' The line a report shows in place of its status when it could not be
' drawn; whatText is "report" or "list". The text goes into a cell.
Private Function ReportFailureLine(ByVal whatText As String, ByVal errNum As Long, _
                                   ByVal errDesc As String) As String
    ReportFailureLine = "The " & whatText & " couldn't be drawn because of an unexpected error (" & _
                        modFinance.ErrorDetail(errNum, errDesc) & ").  Please try again."
End Function

' ------------------------------------------------------------
' ArchivedYearTotals - what a Periodic Rollover archived of one
' year: a map of CategoryID to the sum of that category's archived
' monthly totals for the year (income and spending both positive,
' as the rollover stores them). A row kept for a whole year carries
' the same months again and is left out. The archive is read in one
' block; an empty or missing archive gives an empty map. An error
' passes to the caller.
' ------------------------------------------------------------
Private Function ArchivedYearTotals(ByVal taxYear As Long) As Object
    Dim totals As Object
    Dim tbl As ListObject
    Dim body As Variant
    Dim colCat As Long, colYear As Long, colMonth As Long, colActual As Long
    Dim i As Long
    Dim catID As String
    Dim monthNum As Long

    Set totals = CreateObject("Scripting.Dictionary")
    Set ArchivedYearTotals = totals

    Set tbl = modFinance.GetTable(modFinance.TBL_BUDGET_ARCHIVE)
    If tbl Is Nothing Then
        Debug.Print "ArchivedYearTotals: " & modFinance.TBL_BUDGET_ARCHIVE & _
                    " was not found; no archived totals were added."
        Exit Function
    End If
    body = modFinance.ReadTableBody(tbl)
    If Not IsArray(body) Then Exit Function

    colCat = tbl.ListColumns("CategoryID").Index
    colYear = tbl.ListColumns("BudgetYear").Index
    colMonth = tbl.ListColumns("BudgetMonth").Index
    colActual = tbl.ListColumns("ActualAmount").Index

    For i = 1 To UBound(body, 1)
        catID = modFinance.CellKey(body(i, colCat))
        If catID <> "" Then
            If IsNumeric(body(i, colYear)) And IsNumeric(body(i, colMonth)) Then
                If CLng(body(i, colYear)) = taxYear Then
                    monthNum = CLng(body(i, colMonth))
                    If monthNum >= 1 And monthNum <= 12 Then
                        If IsNumeric(body(i, colActual)) Then
                            totals(catID) = modFinance.AsMoney(CDbl(totals(catID)) + CDbl(body(i, colActual)))
                        End If
                    End If
                End If
            End If
        End If
    Next i
End Function

Private Function SumByCategoryAndType(tbl As ListObject, _
                                       catID As String, _
                                       transType As String, _
                                       dStart As Date, _
                                       dEnd As Date) As Double
    On Error Resume Next
    Err.Clear
    SumByCategoryAndType = Application.WorksheetFunction.SumIfs( _
        tbl.ListColumns("Amount").DataBodyRange, _
        tbl.ListColumns("CategoryID").DataBodyRange, catID, _
        tbl.ListColumns("TransType").DataBodyRange, transType, _
        tbl.ListColumns("TransDate").DataBodyRange, ">=" & CDbl(dStart), _
        tbl.ListColumns("TransDate").DataBodyRange, "<=" & CDbl(dEnd))
    If Err.Number <> 0 Then SumByCategoryAndType = 0
    On Error GoTo 0
End Function

Private Sub SortTaxRecords(records As Collection)
    Dim n As Long, i As Long, j As Long
    n = records.count
    If n <= 1 Then Exit Sub

    Dim arr() As Variant
    ReDim arr(1 To n)
    For i = 1 To n
        arr(i) = records(i)
    Next i

    Dim sortKey As Variant
    For i = 2 To n
        sortKey = arr(i)
        j = i - 1
        Do While j >= 1
            If CompareTaxRecords(arr(j), sortKey) > 0 Then
                arr(j + 1) = arr(j)
                j = j - 1
            Else
                Exit Do
            End If
        Loop
        arr(j + 1) = sortKey
    Next i

    Do While records.count > 0
        records.Remove 1
    Loop
    For i = 1 To n
        records.Add arr(i)
    Next i
End Sub

Private Function CompareTaxRecords(a As Variant, b As Variant) As Long
    Dim cmp As Long
    cmp = StrComp(CStr(a(0)), CStr(b(0)), vbTextCompare)
    If cmp <> 0 Then
        CompareTaxRecords = cmp
        Exit Function
    End If
    cmp = StrComp(CStr(a(1)), CStr(b(1)), vbTextCompare)
    If cmp <> 0 Then
        CompareTaxRecords = cmp
        Exit Function
    End If
    CompareTaxRecords = StrComp(CStr(a(2)), CStr(b(2)), vbTextCompare)
End Function

Private Sub ClearTaxTransTable(ws As Worksheet, anchor As Range)
    ' The window holds every shipped tax category with activity in one
    ' year, with room to spare.
    ClearReportGrid ws, anchor, TX_GRID_ROWS
End Sub

' ------------------------------------------------------------
' ClearReportGrid - empties a report's grid from its anchor row
' down: values and the data font-size baseline via the canonical
' reset, the hidden row-code column alongside. Appearance is native
' CF keyed on the row code. The clear covers the grid window, and
' further when a longer report was drawn past it: the last row in
' use is read from the sheet on the spot, so rows written below the
' window are gone the next time with nothing to remember between
' runs. Nothing else sits below a report's grid in its columns.
' ------------------------------------------------------------
Private Sub ClearReportGrid(ws As Worksheet, anchor As Range, ByVal windowRows As Long)
    Dim lastRow As Long, colLast As Long
    Dim colOffset As Variant

    lastRow = anchor.row + windowRows
    For Each colOffset In Array(0, 1, RPT_GC_ROW_CODE)
        colLast = ws.Cells(ws.Rows.count, anchor.Column + CLng(colOffset)).End(xlUp).row
        If colLast > lastRow Then lastRow = colLast
    Next colOffset

    modTheme.ResetGridCells ws, anchor.row, lastRow, _
                            anchor.Column, anchor.Column + RPT_GRID_COLS - 1
    ws.Range(ws.Cells(anchor.row, anchor.Column + RPT_GC_ROW_CODE), _
             ws.Cells(lastRow, anchor.Column + RPT_GC_ROW_CODE)).ClearContents
End Sub

Private Sub WriteFormHeader(ws As Worksheet, r As Long, c As Long, formName As String)
    ' Section row: label at the section size; the row code lets native
    ' CF own the rest of the look.
    ws.Cells(r, c).Value = formName
    ws.Cells(r, c).Font.Size = modTheme.FONT_SIZE_SECTION
    ws.Cells(r, c + RPT_GC_ROW_CODE).Value = modTheme.MARKER_SECTION
End Sub

Private Sub WriteLineHeader(ws As Worksheet, r As Long, c As Long, lineName As String)
    ws.Cells(r, c).Value = "  " & lineName
    ws.Cells(r, c + RPT_GC_ROW_CODE).Value = modTheme.MARKER_SUBSECTION
End Sub

Private Sub WriteCategoryRow(ws As Worksheet, r As Long, c As Long, catName As String, amt As Double)
    ws.Cells(r, c).Value = "    " & catName
    ws.Cells(r, c + 1).Value = modFinance.AsMoney(amt)   ' Money boundary
End Sub

Private Sub WriteLineSubtotal(ws As Worksheet, r As Long, c As Long, lineName As String, amt As Double)
    ' Subtotal row carries the amount only; CF (bold, top line) marks it
    ' as closing the subsection above.  lineName is kept in the signature
    ' for the callers; it is not displayed.
    ws.Cells(r, c + 1).Value = modFinance.AsMoney(amt)   ' Money boundary
    ws.Cells(r, c + RPT_GC_ROW_CODE).Value = modTheme.MARKER_SUBTOTAL
End Sub

Private Sub WriteFormSubtotal(ws As Worksheet, r As Long, c As Long, formName As String, amt As Double)
    ws.Cells(r, c).Value = "Total " & formName
    ws.Cells(r, c + 1).Value = modFinance.AsMoney(amt)   ' Money boundary
    ws.Range(ws.Cells(r, c), ws.Cells(r, c + 1)).Font.Size = modTheme.FONT_SIZE_TOTAL
    ws.Cells(r, c + RPT_GC_ROW_CODE).Value = modTheme.MARKER_TOTAL
End Sub

Private Sub WriteTaxEmptyState(ws As Worksheet, taxYear As Long)
    On Error Resume Next
    ws.Range("TX_StatusMessage").Value = "No Tax-Related Transactions for " & taxYear
    On Error GoTo 0
End Sub

' ============================================================
' BuildDebtProgressReport
'
' Refreshes the debt plan, then populates:
'   1. The in-plan liability accounts table
'   2. Chart helper data (date column + per-account
'      EndingBalance columns) for top-10 accounts + "All Others"
'   3. Chart series (rebuilt from scratch to match data shape)
' ============================================================

Public Sub BuildDebtProgressReport(Optional ByVal fromBuild As Boolean = False)
    ' Reentry guard: prevents recursive entry when this Sub is
    ' called from rpt_Debt Worksheet_Activate and internal refresh
    ' work activates other sheets.
    ' fromBuild: True when a build routine calls this to leave the
    ' report in the shipped copy. The build has already refreshed the
    ' debt plan, so that refresh is skipped here, and the deferred
    ' reactivation at the end is skipped too: the build closes the
    ' workbook, and a pending deferred call would make Excel reopen it.
    If mInDebtRefresh Then Exit Sub
    mInDebtRefresh = True

    Dim ws As Worksheet
    Dim eventsWereOn As Boolean
    Dim errNum As Long
    Dim errDesc As String
    Dim batchOpen As Boolean
    eventsWereOn = Application.EnableEvents
    batchOpen = False

    On Error GoTo CleanFail

    ' Suppress events while RefreshDebtPlan does its work
    ' (it activates Debt Reduction worksheet as a side effect).
    Application.EnableEvents = False
    If Not fromBuild Then modDebtPlan.RefreshDebtPlan

    Set ws = ThisWorkbook.Worksheets(modFinance.SH_REPORT_DEBT)
    On Error GoTo CleanFail

    Dim chartAnchor As Range, tableAnchor As Range
    On Error Resume Next
    Set chartAnchor = ThisWorkbook.names("DR_ChartDataAnchor").RefersToRange
    Set tableAnchor = ThisWorkbook.names("DR_TableAnchor").RefersToRange
    On Error GoTo CleanFail
    If chartAnchor Is Nothing Or tableAnchor Is Nothing Then
        ' No batch is open yet: events go back as they were found and the
        ' re-entry guard is cleared, so the report builds again once the
        ' names exist
        Debug.Print "BuildDebtProgressReport: DR_ChartDataAnchor or DR_TableAnchor is not defined; " & _
                    "the report was not built."
        Application.EnableEvents = eventsWereOn
        mInDebtRefresh = False
        ' A build is told, so its report shows the step as failed
        If fromBuild Then
            Err.Raise vbObjectError + 513, "BuildDebtProgressReport", _
                      "the name DR_ChartDataAnchor or DR_TableAnchor is missing"
        End If
        Exit Sub
    End If

    modFinance.BeginBatch
    batchOpen = True
    modFinance.UnprotectSheet ws

    Dim tblAccts As ListObject, tblProj As ListObject
    Set tblAccts = modFinance.GetTable(modFinance.TBL_ACCOUNTS)
    Set tblProj = modFinance.GetTable(modFinance.TBL_DEBT_PROJECTIONS)
    If tblAccts Is Nothing Or tblProj Is Nothing Then
        Debug.Print "BuildDebtProgressReport: tbl_Accounts or tbl_DebtPlanProjections not found; " & _
                    "the report was not built."
        If fromBuild Then
            Err.Raise vbObjectError + 513, "BuildDebtProgressReport", _
                      "the accounts table or the debt plan's projections table was not found"
        End If
        GoTo Finalize
    End If

    Dim inPlanAccts As Collection
    Set inPlanAccts = BuildInPlanAccountList(tblAccts)

    ClearDebtChartHelper ws, chartAnchor
    ClearDebtTable ws, tableAnchor

    If inPlanAccts.count = 0 Then
        ' DR_StatusMessage is a native formula over tbl_Accounts that
        ' mirrors BuildInPlanAccountList; nothing to write here.
        RemoveAllChartSeries ws
        GoTo Finalize
    End If

    PopulateDebtAccountsTable ws, tableAnchor, inPlanAccts, tblProj
    UpdatePrintAreaBottom ws, tableAnchor.row + inPlanAccts.count - 1
    PopulateDebtChartData ws, chartAnchor, inPlanAccts, tblProj
    RebuildDebtChartSeries ws, chartAnchor, inPlanAccts

Finalize:
    modFinance.ReprotectSheet ws
    modFinance.EndBatch
    batchOpen = False
    Application.EnableEvents = eventsWereOn
    mInDebtRefresh = False
    ' Defer reactivation of rpt_Debt to after the current event
    ' chain unwinds (RefreshDebtPlan side-effect-activated Debt
    ' Reduction worksheet; we want the user back on rpt_Debt).
    If Not fromBuild Then
        On Error Resume Next
        ' An apostrophe in the file name is doubled inside the quoted name
        Application.OnTime Now, "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!modReports.ReactivateDebtReport"
        On Error GoTo 0
    End If
    Exit Sub

CleanFail:
    errNum = Err.Number
    errDesc = Err.description
    On Error Resume Next
    modFinance.ReprotectSheet ws
    If batchOpen Then modFinance.EndBatch
    Application.EnableEvents = eventsWereOn
    mInDebtRefresh = False
    On Error GoTo 0
    Debug.Print "BuildDebtProgressReport error: " & errNum & " - " & errDesc
    ' A click on Refresh Report is told and a build has the error passed
    ' up, so its report shows the step as failed; the sheet's activation
    ' leaves the Immediate line only
    If fromBuild Then Err.Raise errNum, "BuildDebtProgressReport", errDesc
    If StartedByRefreshButton() Then
        MsgBox "The Debt Progress report couldn't be refreshed because of an unexpected error (" & _
               modFinance.ErrorDetail(errNum, errDesc) & "). " & _
               "Please try again.", vbCritical, "Refresh Report"
    End If
End Sub

' True when this run was started by the Debt Progress sheet's own button
' for this report (Refresh Report), not by the sheet's activation, a build
' or a button elsewhere: Excel names the shape that started a macro, and
' that shape's macro is this report's.
Private Function StartedByRefreshButton() As Boolean
    Dim callerName As Variant
    Dim shp As Shape
    Dim errNum As Long, errDesc As String

    StartedByRefreshButton = False
    On Error GoTo CallerFail
    callerName = Application.Caller
    If VarType(callerName) <> vbString Then Exit Function
    For Each shp In ThisWorkbook.Worksheets(modFinance.SH_REPORT_DEBT).Shapes
        If StrComp(shp.Name, CStr(callerName), vbTextCompare) = 0 Then
            StartedByRefreshButton = (InStr(1, shp.OnAction, "BuildDebtProgressReport", vbTextCompare) > 0)
            Exit Function
        End If
    Next shp
    Exit Function

CallerFail:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "StartedByRefreshButton error: " & errNum & " - " & errDesc
    StartedByRefreshButton = False
End Function

' ============================================================
' BuildDebtNotInPlanCard
'
' Populates a card area listing liability accounts where
' IncludeInDebtPlan = FALSE and IsClosed = FALSE. When no open
' liability accounts exist at all, says so instead of claiming
' they are all included in the plan.
' ============================================================

Public Sub BuildDebtNotInPlanCard(Optional ByVal fromBuild As Boolean = False)
    ' fromBuild: True when a build routine calls this. A failure is then
    ' passed up after the cleanup, so the build report shows the step as
    ' failed; opening the sheet only shows the line in the card.
    On Error GoTo CleanFail

    Dim ws As Worksheet
    Dim errNum As Long
    Dim errDesc As String
    Dim batchOpen As Boolean
    Set ws = ThisWorkbook.Worksheets(modFinance.SH_REPORT_DEBT)

    Dim cardAnchor As Range
    On Error Resume Next
    Set cardAnchor = ThisWorkbook.names("DR_NotInPlanAnchor").RefersToRange
    On Error GoTo CleanFail
    If cardAnchor Is Nothing Then
        Debug.Print "BuildDebtNotInPlanCard: DR_NotInPlanAnchor is not defined; the card was not built."
        ' Without its anchor the card has no cell for a line; a build is told
        If fromBuild Then
            Err.Raise vbObjectError + 513, "BuildDebtNotInPlanCard", "the name DR_NotInPlanAnchor is missing"
        End If
        Exit Sub
    End If

    modFinance.BeginBatch
    batchOpen = True
    modFinance.UnprotectSheet ws

    Dim clearRange As Range
    Set clearRange = ws.Range( _
        ws.Cells(cardAnchor.row, cardAnchor.Column), _
        ws.Cells(cardAnchor.row + DR_NOT_IN_PLAN_MAX_ROWS - 1, cardAnchor.Column + 3))
    clearRange.ClearContents

    Dim tblAccts As ListObject
    Set tblAccts = modFinance.GetTable(modFinance.TBL_ACCOUNTS)

    Dim writeRow As Long
    writeRow = cardAnchor.row

    Dim anyFound As Boolean
    Dim openLiabCount As Long
    anyFound = False
    openLiabCount = 0

    If Not tblAccts Is Nothing Then
        If tblAccts.ListRows.count > 0 Then

            Dim acctData As Variant
            acctData = tblAccts.DataBodyRange.Value

            Dim colName As Long, colType As Long, colBal As Long
            Dim colClass As Long, colInPlan As Long, colClosed As Long
            Dim colID As Long
            colID = tblAccts.ListColumns("AccountID").Index
            colName = tblAccts.ListColumns("AccountName").Index
            colType = tblAccts.ListColumns("AccountType").Index
            colBal = tblAccts.ListColumns("CurrentBalance").Index
            colClass = tblAccts.ListColumns("AccountClass").Index
            colInPlan = tblAccts.ListColumns("IncludeInDebtPlan").Index
            colClosed = tblAccts.ListColumns("IsClosed").Index

            ' The card holds DR_NOT_IN_PLAN_MAX_ROWS rows and the in-plan
            ' table's title follows it. The accounts are counted first:
            ' when they do not all fit, the card's last row says how many
            ' are not shown, and nothing is written past the card.
            Dim r As Long
            Dim notInPlanCount As Long, showCount As Long, shownCount As Long
            For r = 1 To UBound(acctData, 1)
                If modFinance.Nz(acctData(r, colClass), "") = "Liability" Then
                    If Not modFinance.IsYesOrTrue(acctData(r, colClosed)) Then
                        If Not modFinance.IsYesOrTrue(acctData(r, colInPlan)) Then
                            notInPlanCount = notInPlanCount + 1
                        End If
                    End If
                End If
            Next r
            showCount = notInPlanCount
            If showCount > DR_NOT_IN_PLAN_MAX_ROWS Then showCount = DR_NOT_IN_PLAN_MAX_ROWS - 1

            For r = 1 To UBound(acctData, 1)
                If modFinance.Nz(acctData(r, colClass), "") <> "Liability" Then GoTo NextAcct
                If modFinance.IsYesOrTrue(acctData(r, colClosed)) Then GoTo NextAcct

                openLiabCount = openLiabCount + 1

                If modFinance.IsYesOrTrue(acctData(r, colInPlan)) Then GoTo NextAcct
                If shownCount >= showCount Then GoTo NextAcct

                ws.Cells(writeRow, cardAnchor.Column).Value = CStr(modFinance.Nz(acctData(r, colName), ""))
                ws.Cells(writeRow, cardAnchor.Column + 1).Value = CStr(modFinance.Nz(acctData(r, colType), ""))
                ws.Cells(writeRow, cardAnchor.Column + 2).Value = modFinance.AsMoney(modFinance.Nz(acctData(r, colBal), 0))
                ' Interest Rate column (the card's fourth column), from the
                ' account's CC or loan record, same source as the plan table.
                ws.Cells(writeRow, cardAnchor.Column + 3).Value = GetAccountInterestRate( _
                    CStr(modFinance.Nz(acctData(r, colID), "")), _
                    CStr(modFinance.Nz(acctData(r, colType), "")))

                writeRow = writeRow + 1
                shownCount = shownCount + 1
                anyFound = True
NextAcct:
            Next r

            If notInPlanCount > showCount Then
                ws.Cells(writeRow, cardAnchor.Column).Value = "+" & modFinance.CountText( _
                    notInPlanCount - showCount, "more account", "more accounts") & " not shown."
                writeRow = writeRow + 1
            End If
        End If
    End If

    If Not anyFound Then
        If openLiabCount = 0 Then
            ws.Cells(cardAnchor.row, cardAnchor.Column).Value = _
                "No open liability accounts exist yet."
        Else
            ws.Cells(cardAnchor.row, cardAnchor.Column).Value = _
                "All liability accounts are included in the debt plan."
        End If
    End If

    ' Hide unused rows in the fixed 40-row allocation
    HideUnusedNotInPlanRows ws, cardAnchor, IIf(anyFound, writeRow - cardAnchor.row, 0)

Finalize:
    modFinance.ReprotectSheet ws
    modFinance.EndBatch
    Exit Sub

CleanFail:
    errNum = Err.Number
    errDesc = Err.description
    On Error Resume Next
    ' The card's first two rows say so (a half-drawn card looks finished);
    ' two rows, because the card is too narrow for the sentence and Excel's
    ' wording on one
    If Not cardAnchor Is Nothing Then
        ws.Range(cardAnchor, cardAnchor.Offset(DR_NOT_IN_PLAN_MAX_ROWS - 1, 3)).ClearContents
        cardAnchor.Value = "The list couldn't be drawn because of an unexpected error."
        cardAnchor.Offset(1, 0).Value = "(" & modFinance.ErrorDetail(errNum, errDesc) & ").  Please try again."
        HideUnusedNotInPlanRows ws, cardAnchor, 2
    End If
    modFinance.ReprotectSheet ws
    ' A batch is closed only when this routine opened it: an error before
    ' that leaves a caller's batch (a build's) open
    If batchOpen Then modFinance.EndBatch
    On Error GoTo 0
    Debug.Print "BuildDebtNotInPlanCard error: " & errNum & " - " & errDesc
    If fromBuild Then Err.Raise errNum, "BuildDebtNotInPlanCard", errDesc
End Sub

' ============================================================
' Private helpers for rpt_Debt
' ============================================================

Private Function BuildInPlanAccountList(tblAccts As ListObject) As Collection
    Dim result As Collection
    Set result = New Collection

    If tblAccts.ListRows.count = 0 Then
        Set BuildInPlanAccountList = result
        Exit Function
    End If

    Dim acctData As Variant
    acctData = tblAccts.DataBodyRange.Value

    Dim colID As Long, colName As Long, colType As Long
    Dim colBal As Long, colClass As Long, colInPlan As Long, colClosed As Long
    colID = tblAccts.ListColumns("AccountID").Index
    colName = tblAccts.ListColumns("AccountName").Index
    colType = tblAccts.ListColumns("AccountType").Index
    colBal = tblAccts.ListColumns("CurrentBalance").Index
    colClass = tblAccts.ListColumns("AccountClass").Index
    colInPlan = tblAccts.ListColumns("IncludeInDebtPlan").Index
    colClosed = tblAccts.ListColumns("IsClosed").Index

    Dim tempList() As Variant
    ReDim tempList(1 To UBound(acctData, 1))
    Dim cnt As Long
    cnt = 0

    Dim r As Long
    For r = 1 To UBound(acctData, 1)
        If modFinance.Nz(acctData(r, colClass), "") <> "Liability" Then GoTo NextR
        If modFinance.IsYesOrTrue(acctData(r, colInPlan)) <> True Then GoTo NextR
        If modFinance.IsYesOrTrue(acctData(r, colClosed)) Then GoTo NextR

        cnt = cnt + 1
        tempList(cnt) = Array( _
            CStr(modFinance.Nz(acctData(r, colID), "")), _
            CStr(modFinance.Nz(acctData(r, colName), "")), _
            CDbl(modFinance.Nz(acctData(r, colBal), 0)), _
            CStr(modFinance.Nz(acctData(r, colType), "")))
NextR:
    Next r

    Dim i As Long, j As Long, sortKey As Variant
    For i = 2 To cnt
        sortKey = tempList(i)
        j = i - 1
        Do While j >= 1
            If CDbl(tempList(j)(2)) < CDbl(sortKey(2)) Then
                tempList(j + 1) = tempList(j)
                j = j - 1
            Else
                Exit Do
            End If
        Loop
        tempList(j + 1) = sortKey
    Next i

    For i = 1 To cnt
        result.Add tempList(i)
    Next i

    Set BuildInPlanAccountList = result
End Function

Private Sub PopulateDebtAccountsTable(ws As Worksheet, _
                                       tableAnchor As Range, _
                                       inPlanAccts As Collection, _
                                       tblProj As ListObject)
    Dim writeRow As Long
    writeRow = tableAnchor.row

    Dim i As Long
    For i = 1 To inPlanAccts.count
        Dim rec As Variant
        rec = inPlanAccts(i)
        Dim acctID As String, acctName As String
        Dim acctType As String, curBal As Double
        acctID = CStr(rec(0))
        acctName = CStr(rec(1))
        curBal = CDbl(rec(2))
        acctType = CStr(rec(3))

        Dim ir As Double, minPay As Double
        Dim planPay As Double, payoffDate As Date, totIntr As Double
        ir = GetAccountInterestRate(acctID, acctType)
        minPay = GetAccountMinPayment(acctID, acctType)
        planPay = GetAccountPlanPayment(acctID, tblProj)
        payoffDate = GetAccountPayoffDate(acctID, tblProj)
        totIntr = GetAccountTotalInterest(acctID, tblProj)

        Dim c As Long
        c = tableAnchor.Column
        ws.Cells(writeRow, c).Value = acctName
        ws.Cells(writeRow, c + 1).Value = acctType
        ws.Cells(writeRow, c + 2).Value = modFinance.AsMoney(curBal)
        ws.Cells(writeRow, c + 3).Value = ir
        ' Interest rate percentage format owned by CF rules per account type
        ws.Cells(writeRow, c + 4).Value = modFinance.AsMoney(minPay)
        ws.Cells(writeRow, c + 5).Value = modFinance.AsMoney(planPay)
        If payoffDate > 0 Then ws.Cells(writeRow, c + 6).Value = payoffDate
        ws.Cells(writeRow, c + 7).Value = modFinance.AsMoney(totIntr)

        writeRow = writeRow + 1
    Next i
End Sub

Private Sub PopulateDebtChartData(ws As Worksheet, _
                                   chartAnchor As Range, _
                                   inPlanAccts As Collection, _
                                   tblProj As ListObject)
    Dim projData As Variant
    Dim chartBlock() As Variant
    Dim outRow As Long
    projData = tblProj.DataBodyRange.Value

    Dim colAcctID As Long, colPayDate As Long, colEndBal As Long
    colAcctID = tblProj.ListColumns("AccountID").Index
    colPayDate = tblProj.ListColumns("PaymentDate").Index
    colEndBal = tblProj.ListColumns("EndingBalance").Index

    Dim dateDict As Object
    Set dateDict = CreateObject("Scripting.Dictionary")
    Dim r As Long
    For r = 1 To UBound(projData, 1)
        Dim d As Variant
        d = projData(r, colPayDate)
        If IsDate(d) Then
            If Not dateDict.Exists(CDbl(d)) Then dateDict.Add CDbl(d), CDbl(d)
        End If
    Next r

    If dateDict.count = 0 Then Exit Sub

    Dim dateArr() As Double
    ReDim dateArr(1 To dateDict.count)
    Dim k As Variant, idx As Long
    idx = 0
    For Each k In dateDict.keys
        idx = idx + 1
        dateArr(idx) = CDbl(k)
    Next k

    Dim i As Long, j As Long, sortKey As Double
    For i = 2 To idx
        sortKey = dateArr(i)
        j = i - 1
        Do While j >= 1
            If dateArr(j) > sortKey Then
                dateArr(j + 1) = dateArr(j)
                j = j - 1
            Else
                Exit Do
            End If
        Loop
        dateArr(j + 1) = sortKey
    Next i

    Dim totalAccts As Long
    totalAccts = inPlanAccts.count
    Dim individualCount As Long, hasAggregate As Boolean
    If totalAccts <= 11 Then
        individualCount = totalAccts
        hasAggregate = False
    Else
        individualCount = 10
        hasAggregate = True
    End If

    Dim seriesCount As Long
    seriesCount = individualCount + IIf(hasAggregate, 1, 0)

    Dim balDict As Object
    Set balDict = CreateObject("Scripting.Dictionary")

    For r = 1 To UBound(projData, 1)
        Dim aid As String, pd As Variant, eb As Variant
        aid = CStr(modFinance.Nz(projData(r, colAcctID), ""))
        pd = projData(r, colPayDate)
        eb = projData(r, colEndBal)
        If Len(aid) = 0 Then GoTo NextProj
        If Not IsDate(pd) Then GoTo NextProj

        Dim dictKey As String
        dictKey = aid & "|" & CDbl(pd)
        If Not balDict.Exists(dictKey) Then
            balDict.Add dictKey, CDbl(modFinance.Nz(eb, 0))
        End If
NextProj:
    Next r

    Dim cAnchor As Long, rAnchor As Long
    rAnchor = chartAnchor.row
    cAnchor = chartAnchor.Column

    ' The block - a header row, then one row per payment date, a date
    ' column and one column per series - is filled in memory, every cell
    ' of it, and written to the sheet with one assignment
    ReDim chartBlock(1 To UBound(dateArr) + 1, 1 To seriesCount + 1)

    chartBlock(1, 1) = "PaymentDate"

    For i = 1 To individualCount
        Dim recI As Variant
        recI = inPlanAccts(i)
        chartBlock(1, 1 + i) = CStr(recI(1))
    Next i
    If hasAggregate Then
        chartBlock(1, 1 + seriesCount) = "All Others"
    End If

    outRow = 2

    Dim dt As Long
    For dt = 1 To UBound(dateArr)
        Dim curDate As Double
        curDate = dateArr(dt)
        chartBlock(outRow, 1) = CDate(curDate)

        For i = 1 To individualCount
            Dim recX As Variant
            recX = inPlanAccts(i)
            Dim aIDi As String
            aIDi = CStr(recX(0))
            Dim dictKeyI As String
            dictKeyI = aIDi & "|" & curDate
            If balDict.Exists(dictKeyI) Then
                chartBlock(outRow, 1 + i) = modFinance.AsMoney(balDict(dictKeyI))
            Else
                chartBlock(outRow, 1 + i) = 0
            End If
        Next i

        If hasAggregate Then
            Dim othersSum As Double
            othersSum = 0
            For i = 11 To totalAccts
                Dim recA As Variant
                recA = inPlanAccts(i)
                Dim aIDa As String
                aIDa = CStr(recA(0))
                Dim dictKeyA As String
                dictKeyA = aIDa & "|" & curDate
                If balDict.Exists(dictKeyA) Then
                    othersSum = othersSum + balDict(dictKeyA)
                End If
            Next i
            chartBlock(outRow, 1 + seriesCount) = modFinance.AsMoney(othersSum)
        End If

        outRow = outRow + 1
    Next dt

    ws.Range(ws.Cells(rAnchor, cAnchor), _
             ws.Cells(rAnchor + UBound(dateArr), cAnchor + seriesCount)).Value = chartBlock
End Sub

Private Sub RebuildDebtChartSeries(ws As Worksheet, _
                                    chartAnchor As Range, _
                                    inPlanAccts As Collection)
    If ws.ChartObjects.count = 0 Then Exit Sub

    Dim ch As Chart
    Set ch = ws.ChartObjects(1).Chart

    Do While ch.SeriesCollection.count > 0
        ch.SeriesCollection(1).Delete
    Loop

    Dim totalAccts As Long, individualCount As Long, hasAggregate As Boolean
    totalAccts = inPlanAccts.count
    If totalAccts <= 11 Then
        individualCount = totalAccts
        hasAggregate = False
    Else
        individualCount = 10
        hasAggregate = True
    End If

    Dim seriesCount As Long
    seriesCount = individualCount + IIf(hasAggregate, 1, 0)

    Dim lastDataRow As Long
    lastDataRow = chartAnchor.row + 1
    Do While Not IsEmpty(ws.Cells(lastDataRow + 1, chartAnchor.Column).Value) _
         And IsDate(ws.Cells(lastDataRow + 1, chartAnchor.Column).Value)
        lastDataRow = lastDataRow + 1
        If lastDataRow > chartAnchor.row + 1000 Then Exit Do
    Loop

    Dim xRng As Range
    Set xRng = ws.Range( _
        ws.Cells(chartAnchor.row + 1, chartAnchor.Column), _
        ws.Cells(lastDataRow, chartAnchor.Column))

    Dim s As Long
    For s = 1 To seriesCount
        Dim newSeries As Series
        Set newSeries = ch.SeriesCollection.newSeries
        newSeries.Name = "=" & ws.Cells(chartAnchor.row, chartAnchor.Column + s).Address(External:=True)
        newSeries.Values = ws.Range( _
            ws.Cells(chartAnchor.row + 1, chartAnchor.Column + s), _
            ws.Cells(lastDataRow, chartAnchor.Column + s))
        newSeries.XValues = xRng
    Next s
End Sub

Private Sub RemoveAllChartSeries(ws As Worksheet)
    If ws.ChartObjects.count = 0 Then Exit Sub
    Dim ch As Chart
    Set ch = ws.ChartObjects(1).Chart
    Do While ch.SeriesCollection.count > 0
        ch.SeriesCollection(1).Delete
    Loop
End Sub

Private Sub ClearDebtChartHelper(ws As Worksheet, chartAnchor As Range)
    Dim clearRange As Range
    Set clearRange = ws.Range( _
        ws.Cells(chartAnchor.row, chartAnchor.Column), _
        ws.Cells(chartAnchor.row + 600, chartAnchor.Column + 15))
    clearRange.ClearContents
End Sub

Private Sub ClearDebtTable(ws As Worksheet, tableAnchor As Range)
    Dim clearRange As Range
    Set clearRange = ws.Range( _
        ws.Cells(tableAnchor.row, tableAnchor.Column), _
        ws.Cells(tableAnchor.row + 100, tableAnchor.Column + 7))
    clearRange.ClearContents
End Sub

Private Function GetAccountInterestRate(acctID As String, acctType As String) As Double
    On Error Resume Next
    GetAccountInterestRate = 0

    Dim tbl As ListObject
    If acctType = "Credit Card" Then
        Set tbl = modFinance.GetTable(modFinance.TBL_CC)
    Else
        Set tbl = modFinance.GetTable(modFinance.TBL_LOAN)
    End If
    If tbl Is Nothing Then Exit Function
    If tbl.ListRows.count = 0 Then Exit Function

    ' The account's row in the table, read through the table's own columns
    Dim acctRow As Long
    acctRow = modFinance.FindTableRow(tbl, "AccountID", acctID)
    If acctRow > 0 Then
        GetAccountInterestRate = CDbl(modFinance.Nz(tbl.ListColumns("InterestRate").DataBodyRange.Cells(acctRow, 1).Value, 0))
    End If
    On Error GoTo 0
End Function

Private Function GetAccountMinPayment(acctID As String, acctType As String) As Double
    ' A loan's minimum is the full contractual payment =
    ' MonthlyPayment (P&I only, the canonical form) + TotalEscrowMonthly,
    ' both one payment's figure, counted by the month: a loan paid every
    ' other week or weekly at its payments per year / 12, as the debt plan
    ' counts it. Credit cards keep MinAmountDue.
    On Error Resume Next
    GetAccountMinPayment = 0

    Dim tbl As ListObject, payCol As String
    If acctType = "Credit Card" Then
        Set tbl = modFinance.GetTable(modFinance.TBL_CC)
        payCol = "MinAmountDue"
    Else
        Set tbl = modFinance.GetTable(modFinance.TBL_LOAN)
        payCol = "MonthlyPayment"
    End If
    If tbl Is Nothing Then Exit Function
    If tbl.ListRows.count = 0 Then Exit Function

    ' The account's row in the table, read through the table's own columns
    Dim acctRow As Long
    acctRow = modFinance.FindTableRow(tbl, "AccountID", acctID)
    If acctRow > 0 Then
        GetAccountMinPayment = CDbl(modFinance.Nz(tbl.ListColumns(payCol).DataBodyRange.Cells(acctRow, 1).Value, 0))
        If acctType <> "Credit Card" Then
            GetAccountMinPayment = modFinance.AsMoney((GetAccountMinPayment + CDbl(modFinance.Nz( _
                tbl.ListColumns("TotalEscrowMonthly").DataBodyRange.Cells(acctRow, 1).Value, 0))) * _
                modDebtPlan.PaymentsPerMonth(CStr(modFinance.Nz( _
                tbl.ListColumns("Frequency").DataBodyRange.Cells(acctRow, 1).Value, "Monthly"))))
        End If
    End If
    On Error GoTo 0
End Function

Private Function GetAccountPlanPayment(acctID As String, tblProj As ListObject) As Double
    ' Returns the account's CURRENT plan payment: the Payment value of
    ' its EARLIEST projection month. This is the same executable value
    ' the Debt Reduction grid shows.
    ' Why not MAX: later projection months step UP when higher-priority
    ' accounts pay off and their payments roll over (snowball), so MAX
    ' reports a peak future payment, not the current plan - the grid
    ' and the report then disagree by the rolled-over amount. Why not
    ' the final month: that payment may be REDUCED to the remaining
    ' balance. The earliest month is the one the plan executes now
    ' (an account paying off in one month has only that row, which is
    ' then both earliest and correct).
    On Error Resume Next
    GetAccountPlanPayment = 0
    If tblProj.ListRows.count = 0 Then Exit Function

    Dim projData As Variant
    projData = tblProj.DataBodyRange.Value
    Dim colAID As Long, colPay As Long, colMonth As Long
    colAID = tblProj.ListColumns("AccountID").Index
    colPay = tblProj.ListColumns("Payment").Index
    colMonth = tblProj.ListColumns("MonthNumber").Index

    Dim bestMonth As Long
    Dim bestPay As Double
    bestMonth = 0

    Dim r As Long
    For r = 1 To UBound(projData, 1)
        If CStr(modFinance.Nz(projData(r, colAID), "")) = acctID Then
            Dim mn As Long
            mn = CLng(modFinance.Nz(projData(r, colMonth), 0))
            If bestMonth = 0 Or mn < bestMonth Then
                bestMonth = mn
                bestPay = CDbl(modFinance.Nz(projData(r, colPay), 0))
            End If
        End If
    Next r

    GetAccountPlanPayment = bestPay
    On Error GoTo 0
End Function

Private Function GetAccountPayoffDate(acctID As String, tblProj As ListObject) As Date
    ' The account's last projected month, counted from its own next
    ' payment, as Debt Reduction's New Payoff counts it
    On Error Resume Next
    GetAccountPayoffDate = 0
    If tblProj.ListRows.count = 0 Then Exit Function

    Dim projData As Variant
    projData = tblProj.DataBodyRange.Value
    Dim colAID As Long, colMN As Long
    colAID = tblProj.ListColumns("AccountID").Index
    colMN = tblProj.ListColumns("MonthNumber").Index

    Dim lastMonth As Long
    lastMonth = 0
    Dim r As Long
    For r = 1 To UBound(projData, 1)
        If CStr(modFinance.Nz(projData(r, colAID), "")) = acctID Then
            Dim mn As Variant
            mn = projData(r, colMN)
            If IsNumeric(mn) Then
                If CLng(mn) > lastMonth Then lastMonth = CLng(mn)
            End If
        End If
    Next r

    If lastMonth > 0 Then
        GetAccountPayoffDate = DateAdd("m", lastMonth - 1, modDebtPlan.PlanFirstPaymentDate(acctID))
    End If
    On Error GoTo 0
End Function

Private Function GetAccountTotalInterest(acctID As String, tblProj As ListObject) As Double
    On Error Resume Next
    GetAccountTotalInterest = 0
    If tblProj.ListRows.count = 0 Then Exit Function

    Dim total As Double
    total = 0

    Dim projData As Variant
    projData = tblProj.DataBodyRange.Value
    Dim colAID As Long, colInt As Long
    colAID = tblProj.ListColumns("AccountID").Index
    colInt = tblProj.ListColumns("Interest").Index

    Dim r As Long
    For r = 1 To UBound(projData, 1)
        If CStr(modFinance.Nz(projData(r, colAID), "")) = acctID Then
            total = total + CDbl(modFinance.Nz(projData(r, colInt), 0))
        End If
    Next r

    GetAccountTotalInterest = total
    On Error GoTo 0
End Function

' ============================================================
' Row visibility helper for the not-in-plan card
' ============================================================
' The not-in-plan card has a fixed maximum row allocation on
' the sheet. This helper unhides all rows in the allocation,
' then hides the unused tail beyond the populated count.

Private Sub HideUnusedNotInPlanRows(ws As Worksheet, cardAnchor As Range, populatedCount As Long)
    Dim firstRow As Long, lastRow As Long
    firstRow = cardAnchor.row
    lastRow = firstRow + DR_NOT_IN_PLAN_MAX_ROWS - 1

    ' Unhide everything first
    ws.Range(ws.Rows(firstRow), ws.Rows(lastRow)).EntireRow.Hidden = False

    ' If empty-state message is shown, hide rows below the message row
    If populatedCount = 0 Then
        If lastRow > firstRow Then
            ws.Range(ws.Rows(firstRow + 1), ws.Rows(lastRow)).EntireRow.Hidden = True
        End If
        Exit Sub
    End If

    ' Hide rows beyond the populated count
    Dim firstUnused As Long
    firstUnused = firstRow + populatedCount
    If firstUnused <= lastRow Then
        ws.Range(ws.Rows(firstUnused), ws.Rows(lastRow)).EntireRow.Hidden = True
    End If
End Sub

' ============================================================
' Deferred sheet reactivation for rpt_Debt
' ============================================================
' RefreshDebtPlan activates Debt Reduction worksheet as a side
' effect. Calling Activate directly from inside BuildDebtProgressReport
' would re-trigger rpt_Debt's Worksheet_Activate handler and create
' recursion (the reentry guard catches that, but the activation
' still happens from within the event chain which Excel handles
' inconsistently). The safe approach: defer the reactivation
' until after the current event chain unwinds, using
' Application.OnTime with Now (immediate but deferred).

Public Sub ReactivateDebtReport()
    ' Suppress events so the .Activate call does NOT fire
    ' rpt_Debt's Worksheet_Activate handler (which would call
    ' BuildDebtProgressReport again - cheap thanks to the reentry
    ' guard, but pointless since the refresh just completed).
    Dim ws As Worksheet
    Dim eventsWereOn As Boolean
    Dim entryDepth As Long
    Dim errNum As Long, errDesc As String

    On Error GoTo ReactivateFail
    entryDepth = modFinance.BatchDepth()
    eventsWereOn = Application.EnableEvents
    Set ws = ThisWorkbook.Worksheets(modFinance.SH_REPORT_DEBT)
    Application.EnableEvents = False

    ' Unhide via the structure-aware helper (no Activate inside it)
    modFinance.SetSheetVisible ws, xlSheetVisible
    ws.Activate

    Application.EnableEvents = eventsWereOn
    Exit Sub

ReactivateFail:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "ReactivateDebtReport", errNum, errDesc, entryDepth, eventsWereOn
End Sub

' ============================================================
' BuildNetWorthReport
'
' Walks tbl_Accounts filtered to open (non-closed) accounts,
' groups by AccountClass / Grouping / AccountType / Account,
' and writes a sectioned table to rpt_NetW starting at the
' NW_TableAnchor named range.
'
' Structure:
'   ASSETS (header)
'     Bank & Cash Accounts (grouping)
'       Individual accounts (Checking, Savings, Cash or Payment Service)
'       Subtotal Bank & Cash Accounts
'     Other Assets (grouping)
'       Individual accounts (Asset, Investment)
'       Subtotal Other Assets
'     Total Assets
'   LIABILITIES (header)
'     Credit Cards (grouping)
'       Individual accounts
'       Subtotal Credit Cards
'     Loans (grouping)
'       Individual accounts
'       Subtotal Loans
'     Total Liabilities
'   Net Worth
'
' Groupings with no qualifying accounts are hidden.
' Section headers/totals are hidden if both groupings are empty.
'
' Called from rpt_NetW Worksheet_Activate.
' ============================================================

Public Sub BuildNetWorthReport(Optional ByVal fromBuild As Boolean = False)
    ' fromBuild: True when a build routine calls this. A failure is then
    ' passed up after the cleanup, so the build report shows the step as
    ' failed; opening the sheet only shows the line in the status cell.
    On Error GoTo CleanFail

    Dim ws As Worksheet
    Dim errNum As Long
    Dim errDesc As String
    Dim batchOpen As Boolean
    Set ws = ThisWorkbook.Worksheets(modFinance.SH_REPORT_NET_WORTH)
    On Error Resume Next
    ws.Range("NW_StatusMessage").Value = ""
    On Error GoTo CleanFail

    Dim anchor As Range
    On Error Resume Next
    Set anchor = ThisWorkbook.names("NW_TableAnchor").RefersToRange
    On Error GoTo CleanFail
    If anchor Is Nothing Then
        Err.Raise vbObjectError + 513, "BuildNetWorthReport", "the name NW_TableAnchor is missing"
    End If

    modFinance.BeginBatch
    batchOpen = True
    modFinance.UnprotectSheet ws

    ClearNetWorthTable ws, anchor

    Dim tblAccts As ListObject
    Set tblAccts = modFinance.GetTable(modFinance.TBL_ACCOUNTS)
    If tblAccts Is Nothing Then
        Err.Raise vbObjectError + 513, "BuildNetWorthReport", "the accounts table was not found"
    End If
    If tblAccts.ListRows.count = 0 Then
        WriteNetWorthEmptyState ws
        GoTo Finalize
    End If

    ' Collect open accounts into a Collection of arrays:
    '   (AccountClass, Grouping, AccountType, AccountName, CurrentBalance)
    ' Grouping is the user-defined category:
    '   Asset/Checking, Savings, Cash or Payment Service -> "Bank & Cash Accounts"
    '   Asset/Asset, Investment                          -> "Other Assets"
    '   Liability/Credit Card                            -> "Credit Cards"
    '   Liability/Loan                                   -> "Loans"

    Dim acctData As Variant
    acctData = tblAccts.DataBodyRange.Value

    Dim colID As Long, colName As Long, colType As Long
    Dim colBal As Long, colClass As Long, colClosed As Long
    colID = tblAccts.ListColumns("AccountID").Index
    colName = tblAccts.ListColumns("AccountName").Index
    colType = tblAccts.ListColumns("AccountType").Index
    colBal = tblAccts.ListColumns("CurrentBalance").Index
    colClass = tblAccts.ListColumns("AccountClass").Index
    colClosed = tblAccts.ListColumns("IsClosed").Index

    Dim records As Collection
    Set records = New Collection

    Dim r As Long
    For r = 1 To UBound(acctData, 1)
        Dim acctID As String
        acctID = CStr(modFinance.Nz(acctData(r, colID), ""))
        If Len(acctID) = 0 Then GoTo NextAcct   ' template row

        If modFinance.IsYesOrTrue(acctData(r, colClosed)) Then GoTo NextAcct

        Dim acctClass As String, acctType As String
        Dim acctName As String, curBal As Double
        acctClass = CStr(modFinance.Nz(acctData(r, colClass), ""))
        acctType = CStr(modFinance.Nz(acctData(r, colType), ""))
        acctName = CStr(modFinance.Nz(acctData(r, colName), ""))
        curBal = CDbl(modFinance.Nz(acctData(r, colBal), 0))

        Dim grouping As String
        grouping = GetNetWorthGrouping(acctClass, acctType)
        If Len(grouping) = 0 Then GoTo NextAcct   ' unrecognized type

        records.Add Array(acctClass, grouping, acctType, acctName, curBal)
NextAcct:
    Next r

    If records.count = 0 Then
        WriteNetWorthEmptyState ws
        GoTo Finalize
    End If

    SortNetWorthRecords records

    ' Walk records, writing sections/groupings/accounts/subtotals
    Dim writeRow As Long
    writeRow = anchor.row
    Dim baseCol As Long
    baseCol = anchor.Column

    Dim curClass As String, curGrouping As String
    Dim assetsTotal As Double, liabsTotal As Double
    Dim groupingSubtotal As Double, classSubtotal As Double
    Dim i As Long

    curClass = ""
    curGrouping = ""
    assetsTotal = 0
    liabsTotal = 0
    groupingSubtotal = 0
    classSubtotal = 0

    For i = 1 To records.count
        Dim recArr As Variant
        recArr = records(i)
        Dim rClass As String, rGrouping As String
        Dim rName As String, rBal As Double
        rClass = CStr(recArr(0))
        rGrouping = CStr(recArr(1))
        rName = CStr(recArr(3))
        rBal = CDbl(recArr(4))

        ' Class boundary check (Assets / Liabilities transition)
        If rClass <> curClass Then
            ' Close out previous class
            If curClass <> "" Then
                ' Close previous grouping
                WriteNWGroupingSubtotal ws, writeRow, baseCol, curGrouping, groupingSubtotal
                writeRow = writeRow + 1
                writeRow = writeRow + 1   ' empty row after grouping subtotal
                ' Write class total
                WriteNWClassTotal ws, writeRow, baseCol, curClass, classSubtotal
                writeRow = writeRow + 1
                writeRow = writeRow + 1   ' empty row after class total
            End If
            ' Start new class
            WriteNWClassHeader ws, writeRow, baseCol, rClass
            writeRow = writeRow + 1
            curClass = rClass
            curGrouping = ""
            classSubtotal = 0
        End If

        ' Grouping boundary check
        If rGrouping <> curGrouping Then
            If curGrouping <> "" Then
                WriteNWGroupingSubtotal ws, writeRow, baseCol, curGrouping, groupingSubtotal
                writeRow = writeRow + 1
                writeRow = writeRow + 1   ' empty row after grouping subtotal
            End If
            WriteNWGroupingHeader ws, writeRow, baseCol, rGrouping
            writeRow = writeRow + 1
            curGrouping = rGrouping
            groupingSubtotal = 0
        End If

        ' Account row
        WriteNWAccountRow ws, writeRow, baseCol, rName, rBal
        writeRow = writeRow + 1
        groupingSubtotal = groupingSubtotal + rBal
        classSubtotal = classSubtotal + rBal

        If rClass = "Asset" Then
            assetsTotal = assetsTotal + rBal
        ElseIf rClass = "Liability" Then
            liabsTotal = liabsTotal + rBal
        End If
    Next i

    ' Close out the final grouping and class
    If curGrouping <> "" Then
        WriteNWGroupingSubtotal ws, writeRow, baseCol, curGrouping, groupingSubtotal
        writeRow = writeRow + 1
        writeRow = writeRow + 1   ' empty row
    End If
    If curClass <> "" Then
        WriteNWClassTotal ws, writeRow, baseCol, curClass, classSubtotal
        writeRow = writeRow + 1
        writeRow = writeRow + 1   ' empty row
    End If

    ' Net Worth total (assets minus liabilities)
    WriteNWNetWorth ws, writeRow, baseCol, assetsTotal - liabsTotal
    UpdatePrintAreaBottom ws, writeRow

Finalize:
    modFinance.ReprotectSheet ws
    modFinance.EndBatch
    Exit Sub

CleanFail:
    errNum = Err.Number
    errDesc = Err.description
    On Error Resume Next
    ' The sheet says so: a half-drawn or old report under a blank status
    ' line looks finished
    ws.Range("NW_StatusMessage").Value = ReportFailureLine("report", errNum, errDesc)
    modFinance.ReprotectSheet ws
    ' A batch is closed only when this routine opened it: an error before
    ' that leaves a caller's batch (a build's) open
    If batchOpen Then modFinance.EndBatch
    On Error GoTo 0
    Debug.Print "BuildNetWorthReport error: " & errNum & " - " & errDesc
    If fromBuild Then Err.Raise errNum, "BuildNetWorthReport", errDesc
End Sub

' ============================================================
' Net Worth helpers
' ============================================================

Private Function GetNetWorthGrouping(acctClass As String, acctType As String) As String
    ' Map AccountClass + AccountType -> Grouping label
    Select Case acctClass
        Case "Asset"
            Select Case acctType
                Case "Checking", "Savings", "Cash or Payment Service"
                    GetNetWorthGrouping = "Bank & Cash Accounts"
                Case "Asset", "Investment"
                    GetNetWorthGrouping = "Other Assets"
                Case Else
                    GetNetWorthGrouping = ""
            End Select
        Case "Liability"
            Select Case acctType
                Case "Credit Card"
                    GetNetWorthGrouping = "Credit Cards"
                Case "Loan"
                    GetNetWorthGrouping = "Loans"
                Case Else
                    GetNetWorthGrouping = ""
            End Select
        Case Else
            GetNetWorthGrouping = ""
    End Select
End Function

Private Sub SortNetWorthRecords(records As Collection)
    ' Sort by (Class, Grouping, AccountType, AccountName) so that
    ' the walk produces clean section/grouping/account ordering.
    ' Class sort order: Asset first, then Liability (alphabetical
    ' happens to give this naturally).
    ' Grouping order within class: defined by GetGroupingSortKey
    ' AccountType order within grouping: defined by GetTypeSortKey
    ' Account name within type: alphabetical

    Dim n As Long, i As Long, j As Long
    n = records.count
    If n <= 1 Then Exit Sub

    Dim arr() As Variant
    ReDim arr(1 To n)
    For i = 1 To n
        arr(i) = records(i)
    Next i

    Dim sortKey As Variant
    For i = 2 To n
        sortKey = arr(i)
        j = i - 1
        Do While j >= 1
            If CompareNetWorthRecords(arr(j), sortKey) > 0 Then
                arr(j + 1) = arr(j)
                j = j - 1
            Else
                Exit Do
            End If
        Loop
        arr(j + 1) = sortKey
    Next i

    Do While records.count > 0
        records.Remove 1
    Loop
    For i = 1 To n
        records.Add arr(i)
    Next i
End Sub

Private Function CompareNetWorthRecords(a As Variant, b As Variant) As Long
    ' Multi-level sort: Class, Grouping order, AccountType order, AccountName
    ' Element indices: 0=Class, 1=Grouping, 2=AccountType, 3=AccountName

    Dim aClass As String, bClass As String
    aClass = CStr(a(0))
    bClass = CStr(b(0))

    ' Class order: Asset before Liability (alphabetical matches this)
    Dim cmp As Long
    cmp = StrComp(aClass, bClass, vbTextCompare)
    If cmp <> 0 Then
        CompareNetWorthRecords = cmp
        Exit Function
    End If

    ' Grouping sort order (within class)
    Dim aGroupSort As Long, bGroupSort As Long
    aGroupSort = GetGroupingSortKey(CStr(a(1)))
    bGroupSort = GetGroupingSortKey(CStr(b(1)))
    If aGroupSort <> bGroupSort Then
        CompareNetWorthRecords = Sgn(aGroupSort - bGroupSort)
        Exit Function
    End If

    ' AccountType sort order (within grouping)
    Dim aTypeSort As Long, bTypeSort As Long
    aTypeSort = GetTypeSortKey(CStr(a(2)))
    bTypeSort = GetTypeSortKey(CStr(b(2)))
    If aTypeSort <> bTypeSort Then
        CompareNetWorthRecords = Sgn(aTypeSort - bTypeSort)
        Exit Function
    End If

    ' AccountName alphabetical
    CompareNetWorthRecords = StrComp(CStr(a(3)), CStr(b(3)), vbTextCompare)
End Function

Private Function GetGroupingSortKey(grouping As String) As Long
    Select Case grouping
        Case "Bank & Cash Accounts": GetGroupingSortKey = 1
        Case "Other Assets":          GetGroupingSortKey = 2
        Case "Credit Cards":          GetGroupingSortKey = 1
        Case "Loans":                 GetGroupingSortKey = 2
        Case Else:                    GetGroupingSortKey = 99
    End Select
End Function

Private Function GetTypeSortKey(acctType As String) As Long
    Select Case acctType
        Case "Checking":                  GetTypeSortKey = 1
        Case "Savings":                   GetTypeSortKey = 2
        Case "Cash or Payment Service":   GetTypeSortKey = 3
        Case "Asset":                     GetTypeSortKey = 1
        Case "Investment":                GetTypeSortKey = 2
        Case "Credit Card":               GetTypeSortKey = 1
        Case "Loan":                      GetTypeSortKey = 1
        Case Else:                        GetTypeSortKey = 99
    End Select
End Function

Private Sub ClearNetWorthTable(ws As Worksheet, anchor As Range)
    ClearReportGrid ws, anchor, RPT_GRID_ROWS
End Sub

Private Sub WriteNWClassHeader(ws As Worksheet, r As Long, c As Long, className As String)
    ' "Assets" or "Liabilities" section row: label at the section
    ' size; the row code lets native CF own the rest of the look.
    Dim displayName As String
    Select Case className
        Case "Asset":     displayName = "Assets"
        Case "Liability": displayName = "Liabilities"
        Case Else:        displayName = className
    End Select

    ws.Cells(r, c).Value = displayName
    ws.Cells(r, c).Font.Size = modTheme.FONT_SIZE_SECTION
    ws.Cells(r, c + RPT_GC_ROW_CODE).Value = modTheme.MARKER_SECTION
End Sub

Private Sub WriteNWGroupingHeader(ws As Worksheet, r As Long, c As Long, groupingName As String)
    ' Grouping header (Bank & Cash Accounts, Other Assets, etc.),
    ' indent 2; subsection row code.
    ws.Cells(r, c).Value = "  " & groupingName
    ws.Cells(r, c + RPT_GC_ROW_CODE).Value = modTheme.MARKER_SUBSECTION
End Sub

Private Sub WriteNWAccountRow(ws As Worksheet, r As Long, c As Long, acctName As String, bal As Double)
    ' Account row: indent 4, balance in next column
    ws.Cells(r, c).Value = "    " & acctName
    ws.Cells(r, c + 1).Value = modFinance.AsMoney(bal)   ' Money boundary
End Sub

Private Sub WriteNWGroupingSubtotal(ws As Worksheet, r As Long, c As Long, groupingName As String, amt As Double)
    ' Subtotal row carries the amount only; CF (bold, top line) marks it
    ' as closing the grouping above.  groupingName is kept in the
    ' signature for the callers; it is not displayed.
    ws.Cells(r, c + 1).Value = modFinance.AsMoney(amt)   ' Money boundary
    ws.Cells(r, c + RPT_GC_ROW_CODE).Value = modTheme.MARKER_SUBTOTAL
End Sub

Private Sub WriteNWClassTotal(ws As Worksheet, r As Long, c As Long, className As String, amt As Double)
    ' "Total Assets" or "Total Liabilities"; total row code.
    Dim displayName As String
    Select Case className
        Case "Asset":     displayName = "Total Assets"
        Case "Liability": displayName = "Total Liabilities"
        Case Else:        displayName = "Total " & className
    End Select

    ws.Cells(r, c).Value = displayName
    ws.Cells(r, c + 1).Value = modFinance.AsMoney(amt)   ' Money boundary
    ws.Range(ws.Cells(r, c), ws.Cells(r, c + 1)).Font.Size = modTheme.FONT_SIZE_TOTAL
    ws.Cells(r, c + RPT_GC_ROW_CODE).Value = modTheme.MARKER_TOTAL
End Sub

Private Sub WriteNWNetWorth(ws As Worksheet, r As Long, c As Long, amt As Double)
    ' Final Net Worth summary row: label and amount at the summary
    ' size; the row code lets native CF own the rest of the look.
    ws.Cells(r, c).Value = "Net Worth"
    ws.Cells(r, c + 1).Value = modFinance.AsMoney(amt)   ' Money boundary
    ws.Range(ws.Cells(r, c), ws.Cells(r, c + 1)).Font.Size = modTheme.FONT_SIZE_SUMMARY
    ws.Cells(r, c + RPT_GC_ROW_CODE).Value = modTheme.MARKER_SUMMARY
End Sub

Private Sub WriteNetWorthEmptyState(ws As Worksheet)
    On Error Resume Next
    ws.Range("NW_StatusMessage").Value = "No Open Accounts Found"
    On Error GoTo 0
End Sub

' ============================================================
' UpdatePrintAreaBottom
' Keeps the sheet's EXISTING print area top-left and width,
' replacing only the bottom row. Resolution: plain address via
' PageSetup.PrintArea; if the underlying Print_Area name holds
' a FORMULA (legacy dynamic areas), fall back to evaluating the
' sheet-scoped name via RefersToRange. After the first
' successful update the name holds a plain static address.
' No-ops silently when the area is already correct (this runs
' on sheet recalculation). Logs all skips, writes, and failures
' to the Immediate window. Never blocks printing.
' ============================================================
Private Sub UpdatePrintAreaBottom(ws As Worksheet, ByVal lastRow As Long)
    Dim pa As String
    Dim rngOld As Range
    Dim rngNew As Range
    Dim parsedDirect As Boolean

    On Error Resume Next
    pa = ws.PageSetup.PrintArea
    If Len(pa) > 0 Then Set rngOld = ws.Range(pa)
    parsedDirect = Not rngOld Is Nothing
    If rngOld Is Nothing Then
        Set rngOld = ws.names("Print_Area").RefersToRange
    End If
    On Error GoTo 0

    If rngOld Is Nothing Then
        Debug.Print "UpdatePrintAreaBottom skip (no resolvable print area): " & ws.Name
        Exit Sub
    End If
    If rngOld.Areas.count > 1 Then
        Debug.Print "UpdatePrintAreaBottom skip (multi-area print range): " & ws.Name
        Exit Sub
    End If

    If lastRow < rngOld.row Then lastRow = rngOld.row

    Set rngNew = ws.Range( _
        ws.Cells(rngOld.row, rngOld.Column), _
        ws.Cells(lastRow, rngOld.Column + rngOld.Columns.count - 1))

    ' Already correct: nothing to do (common case under recalc)
    If parsedDirect And rngNew.Address = rngOld.Address Then Exit Sub

    On Error Resume Next
    Err.Clear
    ws.PageSetup.PrintArea = rngNew.Address
    If Err.Number <> 0 Then
        Debug.Print "UpdatePrintAreaBottom write failed: " & ws.Name & _
                    " - " & Err.description
    Else
        Debug.Print "UpdatePrintAreaBottom: " & ws.Name & " -> " & rngNew.Address
    End If
    On Error GoTo 0
End Sub

' ============================================================
' RefreshSpillPrintAreas
' Sizes the print areas of the four spill-formula reports from
' their live spill extents (Evaluate of the "#" operator).
' Called by Workbook_SheetCalculate with the recalculated
' sheet's name (fires AFTER recalc, so extents are current);
' callable with no argument to refresh all four (manual/dev,
' and the BeforePrint backstop).
' Not spilling => Evaluate returns an error VALUE and the area
' floors at the anchor row (header + first row).
' ============================================================
Public Sub RefreshSpillPrintAreas(Optional ByVal onlySheet As String = "")
    Dim anchorNames As Variant
    anchorNames = Array("AC_TableAnchor", "TR_TableAnchor", _
                        "SP_TableAnchor", "AT_TableAnchor")

    Dim i As Long
    Dim anchor As Range
    Dim spillRows As Variant
    Dim lastRow As Long

    On Error Resume Next
    For i = LBound(anchorNames) To UBound(anchorNames)
        Set anchor = Nothing
        Set anchor = ThisWorkbook.names(anchorNames(i)).RefersToRange
        If anchor Is Nothing Then
            Debug.Print "RefreshSpillPrintAreas: " & anchorNames(i) & _
                        " not found - skipped"
        ElseIf onlySheet = "" Or anchor.Worksheet.Name = onlySheet Then
            spillRows = Empty
            spillRows = anchor.Worksheet.Evaluate( _
                "ROWS(" & anchor.Address(False, False) & "#)")

            lastRow = anchor.row
            If Not IsEmpty(spillRows) Then
                If Not isError(spillRows) Then
                    lastRow = anchor.row + CLng(spillRows) - 1
                End If
            End If
            If lastRow < anchor.row Then lastRow = anchor.row

            UpdatePrintAreaBottom anchor.Worksheet, lastRow
        End If
    Next i
    On Error GoTo 0
End Sub

' ------------------------------------------------------------
' ApplyReportPeriod - fills a report's Start Date and End Date from
' its Period choice: the cells named prefix & "_Period",
' "_StartDate" and "_EndDate" on the report's sheet. "Custom Range"
' and a blank choice leave the dates as they are, for the user to
' type. The dates are written with events off by the caller, which
' swallows the recalculation event that resizes a report's print
' area, so the print area is resized here. Returns True when the
' dates were written.
' ------------------------------------------------------------
Public Function ApplyReportPeriod(ws As Worksheet, ByVal prefix As String) As Boolean
    Dim period As String
    Dim todayVal As Variant
    Dim today As Date
    Dim startD As Date, endD As Date

    ApplyReportPeriod = False
    period = modFinance.CellKey(ThisWorkbook.names(prefix & "_Period").RefersToRange.Value)
    If period = "Custom Range" Or period = "" Then Exit Function

    todayVal = ThisWorkbook.names("Config_TodayNonVol").RefersToRange.Value
    If Not IsDate(todayVal) Then
        Debug.Print "ApplyReportPeriod: Config_TodayNonVol holds no date; " & prefix & _
                    " dates were left as they are."
        Exit Function
    End If
    today = CDate(todayVal)

    Select Case period
        Case "Current Month"
            startD = DateSerial(Year(today), Month(today), 1)
            endD = DateSerial(Year(today), Month(today) + 1, 0)
        Case "Last Month"
            startD = DateSerial(Year(today), Month(today) - 1, 1)
            endD = DateSerial(Year(today), Month(today), 0)
        Case "Last 30 Days"
            startD = today - 29
            endD = today
        Case "Year-to-Date"
            startD = DateSerial(Year(today), 1, 1)
            endD = today
        Case "Last Year"
            startD = DateSerial(Year(today) - 1, 1, 1)
            endD = DateSerial(Year(today) - 1, 12, 31)
        Case "Last 12 Months"
            startD = DateSerial(Year(today), Month(today) - 12, Day(today) + 1)
            endD = today
        Case "All Time"
            AllTimeRange today, startD, endD
        Case Else
            Debug.Print "ApplyReportPeriod: " & prefix & "_Period holds '" & period & _
                        "', not a period it knows; the dates were left as they are."
            Exit Function
    End Select

    modFinance.UnprotectSheet ws
    ThisWorkbook.names(prefix & "_StartDate").RefersToRange.Value = startD
    ThisWorkbook.names(prefix & "_EndDate").RefersToRange.Value = endD
    modFinance.ReprotectSheet ws

    RefreshSpillPrintAreas ws.Name
    ApplyReportPeriod = True
End Function

' ------------------------------------------------------------
' AllTimeRange - the dates "All Time" covers: from January 1 of the
' earliest year the workbook holds anything for (an entry, a
' budgeted amount or a month a rollover archived) through today, or
' through the latest entry's date when that is later (an entry
' dated after today). A workbook that holds nothing yet gets this
' year so far. The entries' dates are read in one block.
' ------------------------------------------------------------
Private Sub AllTimeRange(ByVal today As Date, ByRef startD As Date, ByRef endD As Date)
    Dim firstYear As Long
    Dim lastDate As Date
    Dim dates As Variant
    Dim i As Long
    Dim dateNum As Double
    Const MAX_DATE_NUMBER As Double = 2958465   ' the last day a date can hold

    firstYear = Year(today)
    lastDate = today

    dates = modFinance.ReadTableColumn(modFinance.GetTable(modFinance.TBL_TRANSACTIONS), "TransDate")
    If IsArray(dates) Then
        For i = 1 To UBound(dates, 1)
            ' Real dates only: the reports' formulas pass over text
            If VarType(dates(i, 1)) = vbDate Or VarType(dates(i, 1)) = vbDouble Then
                dateNum = CDbl(dates(i, 1))
                ' A number no date can be is passed over too
                If dateNum >= 1 And dateNum <= MAX_DATE_NUMBER Then
                    If Year(CDate(dateNum)) < firstYear Then firstYear = Year(CDate(dateNum))
                    If CDate(dateNum) > lastDate Then lastDate = CDate(dateNum)
                End If
            End If
        Next i
    End If

    firstYear = EarliestYearIn(modFinance.TBL_BUDGET, firstYear)
    firstYear = EarliestYearIn(modFinance.TBL_BUDGET_ARCHIVE, firstYear)

    startD = DateSerial(firstYear, 1, 1)
    endD = lastDate
End Sub

' The earlier of soFar and the earliest BudgetYear the named table
' holds (a year from 1900 on; anything else in the column is passed
' over). A missing or empty table leaves soFar.
Private Function EarliestYearIn(ByVal tableName As String, ByVal soFar As Long) As Long
    Dim years As Variant
    Dim i As Long
    Dim earliest As Long

    earliest = soFar
    EarliestYearIn = earliest
    years = modFinance.ReadTableColumn(modFinance.GetTable(tableName), "BudgetYear")
    If Not IsArray(years) Then Exit Function
    For i = 1 To UBound(years, 1)
        If VarType(years(i, 1)) = vbDouble Then
            If years(i, 1) >= 1900 And years(i, 1) <= 9999 Then
                If years(i, 1) < earliest Then earliest = CLng(years(i, 1))
            End If
        End If
    Next i
    EarliestYearIn = earliest
End Function

' ------------------------------------------------------------
' NoteTypedReportDate - a Start Date or End Date typed over on a
' report sets its Period to "Custom Range", so the Period always
' says what the dates are. Called by the report sheet's change
' handler (which owns the error handling) for a change that is not
' the Period itself; a change elsewhere on the sheet does nothing.
' The Period is written with events off, which swallows the
' recalculation event that resizes a report's print area, so the
' print area is resized here.
' ------------------------------------------------------------
Public Sub NoteTypedReportDate(ByVal target As Range, ByVal prefix As String)
    Dim periodCell As Range
    Dim eventsWere As Boolean

    If Intersect(target, ThisWorkbook.names(prefix & "_StartDate").RefersToRange) Is Nothing Then
        If Intersect(target, ThisWorkbook.names(prefix & "_EndDate").RefersToRange) Is Nothing Then Exit Sub
    End If

    Set periodCell = ThisWorkbook.names(prefix & "_Period").RefersToRange
    If modFinance.CellKey(periodCell.Value) = "Custom Range" Then Exit Sub

    eventsWere = Application.EnableEvents
    Application.EnableEvents = False
    periodCell.Value = "Custom Range"
    Application.EnableEvents = eventsWere

    RefreshSpillPrintAreas periodCell.Worksheet.Name
End Sub
