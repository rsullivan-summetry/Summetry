Attribute VB_Name = "modDev"
Option Explicit
' The maintainer tools run from their buttons on Help & About; Alt+F8's
' list of macros does not offer them.
Option Private Module

' ============================================================
' modDev - developer / disclosure utilities
' ============================================================
' Sheet lockdown: all data_* and rpt_* sheets plus the Loan
' Wizard are kept xlSheetVeryHidden in normal use -- for
' tidiness, not secrecy (CC0 full disclosure; see the Dev Mode
' card on Help & About).  The same card holds a maintainer-tools
' block (rows named HA_DevTools, with button shapes) that is
' hidden unless Dev Mode is on.
' - EnforceSheetLockdown runs at every Workbook_Open (first, ahead
'   of the environment gate), at close when a target is showing, in
'   both builds just before the copy is saved, and for the moment of
'   every save and saved copy (HideSheetsForSave, ShowSheetsAfterSave
'   show them again after): re-locks all targets, hides the tools
'   block and clears Config_DevMode, so Dev Mode is strictly
'   session-scoped, no saved file holds it on, and a copy opened
'   with macros blocked shows only the user worksheets.
' - ToggleDevMode is the OnAction of the chkDevMode checkbox on
'   Help & About (linked cell = named range Config_DevMode); it
'   reveals/hides the sheets and the tools block together.
' - CheckAndRepairData, BuildDistributionCopy and BuildSampleCopy
'   are the OnActions of the tools-block buttons.
' ============================================================

' The problems a release build finds while it runs (each build sets it at
' its start): each item holds four texts - the short line the build's box
' shows, what was found, what it means for the copy, and what to do.
' Nothing while no build runs.
Private mBuildProblems As Collection

' ------------------------------------------------------------
' True if the sheet's visibility is managed by the lockdown
' ------------------------------------------------------------
Private Function IsLockdownTarget(ws As Worksheet) As Boolean
    If LCase$(Left$(ws.Name, 5)) = "data_" Then
        IsLockdownTarget = True
    ElseIf LCase$(Left$(ws.Name, 4)) = "rpt_" Then
        IsLockdownTarget = True
    ElseIf ws.Name = modFinance.SH_LOAN_WIZARD Then
        IsLockdownTarget = True
    End If
End Function

Public Function SheetsNeedHiding() As Boolean
    ' True when a sheet the open hides is showing (a report or the Loan
    ' Wizard opened this session, or a data sheet Developer Mode showed),
    ' or Developer Mode is on: closing then hides them again, so a save made
    ' at the close, and the backup, are as an open shows it.
    Dim ws As Worksheet
    SheetsNeedHiding = modFinance.IsYesOrTrue(modFinance.GetConfigValueWithDefault("Config_DevMode", False))
    If SheetsNeedHiding Then Exit Function
    For Each ws In ThisWorkbook.Worksheets
        If IsLockdownTarget(ws) Then
            If ws.visible <> xlSheetVeryHidden Then
                SheetsNeedHiding = True
                Exit Function
            End If
        End If
    Next ws
End Function

Public Function HideSheetsForSave() As String
    ' Before a save, or a saved copy, made while a report, the Loan Wizard
    ' or anything Developer Mode showed is on screen: hides them as an open
    ' does, so the saved file shows only the user sheets (each with the red
    ' line when it is opened with macros blocked), and returns what
    ' ShowSheetsAfterSave needs to show them again - the active sheet, on
    ' the first line; whether Developer Mode was on, on the second; then
    ' each sheet hidden, with how it was shown. Returns "" when nothing
    ' needed hiding. The caller holds the screen.
    Dim ws As Worksheet
    Dim shownList As String, activeName As String
    Dim devOn As Boolean

    HideSheetsForSave = ""
    If Not SheetsNeedHiding() Then Exit Function
    devOn = modFinance.IsYesOrTrue(modFinance.GetConfigValueWithDefault("Config_DevMode", False))
    If TypeOf ThisWorkbook.ActiveSheet Is Worksheet Then activeName = ThisWorkbook.ActiveSheet.Name
    For Each ws In ThisWorkbook.Worksheets
        If IsLockdownTarget(ws) Then
            If ws.visible <> xlSheetVeryHidden Then
                shownList = shownList & vbLf & ws.Name & vbTab & CStr(ws.visible)
            End If
        End If
    Next ws
    EnforceSheetLockdown
    HideSheetsForSave = activeName & vbLf & IIf(devOn, "1", "0") & shownList
End Function

Public Sub ShowSheetsAfterSave(ByVal hiddenForSave As String)
    ' After the save: shows again what HideSheetsForSave hid - each sheet as
    ' it was shown, Developer Mode and its maintainer tools when it was on,
    ' and the sheet that was active. Events stay off meanwhile, so no
    ' sheet's Activate handler runs. The caller holds the screen and sets
    ' ThisWorkbook.Saved, since showing them is a change Excel would ask
    ' about. A sheet that cannot be shown again is printed and the rest go
    ' on; it is shown again by its own button.
    Dim parts() As String
    Dim k As Long, tabAt As Long
    Dim prevEvents As Boolean
    Dim errNum As Long, errDesc As String
    Dim sheetName As String

    If Len(hiddenForSave) = 0 Then Exit Sub
    prevEvents = Application.EnableEvents
    Application.EnableEvents = False
    parts = Split(hiddenForSave, vbLf)
    modFinance.UnlockWorkbookStructure
    On Error Resume Next
    For k = 2 To UBound(parts)
        tabAt = InStr(parts(k), vbTab)
        If tabAt > 0 Then
            sheetName = Left$(parts(k), tabAt - 1)
            Err.Clear
            ThisWorkbook.Worksheets(sheetName).visible = CLng(Mid$(parts(k), tabAt + 1))
            If Err.Number <> 0 Then
                errNum = Err.Number
                errDesc = Err.description
                Debug.Print "ShowSheetsAfterSave: " & sheetName & " could not be shown again: " & _
                            errNum & " - " & errDesc
            End If
        End If
    Next k
    If parts(1) = "1" Then
        Err.Clear
        ThisWorkbook.names("Config_DevMode").RefersToRange.Value = True
        If Err.Number <> 0 Then
            errNum = Err.Number
            errDesc = Err.description
            Debug.Print "ShowSheetsAfterSave: Developer Mode could not be turned back on: " & _
                        errNum & " - " & errDesc
        Else
            SetDevToolsVisible True
        End If
    End If
    If Len(parts(0)) > 0 Then
        Err.Clear
        ThisWorkbook.Worksheets(parts(0)).Activate
        If Err.Number <> 0 Then
            errNum = Err.Number
            errDesc = Err.description
            Debug.Print "ShowSheetsAfterSave: " & parts(0) & " could not be activated again: " & _
                        errNum & " - " & errDesc
        End If
    End If
    On Error GoTo 0
    modFinance.LockWorkbookStructure
    Application.EnableEvents = prevEvents
End Sub

' ------------------------------------------------------------
' Called first thing in Workbook_Open (ahead of the environment
' gate), by Workbook_BeforeClose after the save question and
' before the save and the backup, by both builds just before the
' copy is saved, and by HideSheetsForSave before every save the
' workbook makes and every copy it saves.
' Very-hides every lockdown target and clears the Dev Mode flag
' so the checkbox and the warning indicators reset together with
' the sheets.
' Events stay off while it runs: hiding the active sheet makes
' Excel activate another one, and no sheet's Activate handler
' may run from here (a report sheet's handler rebuilds its report
' and schedules a later reactivation). When an internal sheet is
' active, Help & About is activated first, so no hide has to pick
' the next sheet.
' Unlocks workbook structure ONCE around the loop (a saved copy
' is structure-locked from its previous session) and relocks it
' at the end.
' ------------------------------------------------------------
Public Sub EnforceSheetLockdown()
    Dim ws As Worksheet
    Dim wsActive As Worksheet
    Dim prevEvents As Boolean
    Dim onInternalSheet As Boolean

    prevEvents = Application.EnableEvents
    Application.EnableEvents = False

    modFinance.UnlockWorkbookStructure

    onInternalSheet = False
    If TypeOf ThisWorkbook.ActiveSheet Is Worksheet Then
        Set wsActive = ThisWorkbook.ActiveSheet
        onInternalSheet = IsLockdownTarget(wsActive)
    End If

    On Error Resume Next
    If onInternalSheet Then ThisWorkbook.Worksheets(modFinance.SH_HELP).Activate
    For Each ws In ThisWorkbook.Worksheets
        If IsLockdownTarget(ws) Then
            If ws.visible <> xlSheetVeryHidden Then
                ws.visible = xlSheetVeryHidden
            End If
        End If
    Next ws
    ThisWorkbook.names("Config_DevMode").RefersToRange.Value = False
    SetDevToolsVisible False
    On Error GoTo 0

    modFinance.LockWorkbookStructure
    Application.EnableEvents = prevEvents
End Sub

' ------------------------------------------------------------
' OnAction of the chkDevMode checkbox (Help & About). The
' checkbox writes its state to Config_DevMode BEFORE this runs;
' read it and apply. No confirmation dialog by design -- the
' card text, the warning indicators, and the appearing tabs are
' the feedback.
' Visibility writes inside a shape-macro chain can silently
' steal activation -- capture the home
' sheet on entry and reclaim focus on exit.
' Structure is unlocked ONCE around the loop and relocked after
' (visibility writes are blocked while structure is protected).
' ------------------------------------------------------------
Public Sub ToggleDevMode()
    Dim ws As Worksheet
    Dim wsHome As Worksheet
    Dim devOn As Boolean
    Dim errNum As Long, errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean

    On Error GoTo DevFail
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents
    On Error Resume Next
    Set wsHome = ActiveSheet
    devOn = modFinance.IsYesOrTrue( _
        ThisWorkbook.names("Config_DevMode").RefersToRange.Value)
    On Error GoTo DevFail

    modFinance.UnlockWorkbookStructure

    On Error Resume Next
    For Each ws In ThisWorkbook.Worksheets
        If devOn Then
            ' Reveal everything (full disclosure)
            If ws.visible <> xlSheetVisible Then
                ws.visible = xlSheetVisible
            End If
        Else
            If IsLockdownTarget(ws) Then
                ws.visible = xlSheetVeryHidden
            End If
        End If
    Next ws
    On Error GoTo DevFail

    modFinance.LockWorkbookStructure

    SetDevToolsVisible devOn

    ' Reclaim focus stolen by visibility writes in this macro chain
    On Error Resume Next
    If Not wsHome Is Nothing Then
        If Not ActiveSheet Is wsHome Then wsHome.Activate
    End If
    On Error GoTo DevFail
    Exit Sub

DevFail:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "ToggleDevMode", errNum, errDesc, entryDepth, entryEvents
    modFinance.LockWorkbookStructure
    MsgBox "DEV Mode couldn't be switched because of an unexpected error (" & _
           modFinance.ErrorDetail(errNum, errDesc) & "). Please try again.", _
           vbCritical, "DEV Mode"
End Sub

' ------------------------------------------------------------
' SetDevToolsVisible - shows or hides the maintainer-tools block
' on Help & About: the rows named HA_DevTools and every shape
' whose top-left cell sits inside those rows (the buttons and any
' caption shapes).  Shapes are toggled explicitly as well as
' riding the row hide, so no sliver or mis-sized shape survives
' a hide/unhide cycle.  Tolerates a missing name (nothing to do).
' ------------------------------------------------------------
Private Sub SetDevToolsVisible(ByVal show As Boolean)
    Dim ws As Worksheet, blk As Range, shp As Shape
    Dim firstRow As Long, lastRow As Long, shpRow As Long

    On Error Resume Next
    Set blk = ThisWorkbook.names("HA_DevTools").RefersToRange
    On Error GoTo 0
    If blk Is Nothing Then Exit Sub

    Set ws = blk.Worksheet
    firstRow = blk.row
    lastRow = blk.row + blk.Rows.count - 1

    modFinance.UnprotectSheet ws
    On Error Resume Next
    blk.EntireRow.Hidden = Not show
    For Each shp In ws.Shapes
        shpRow = 0
        shpRow = shp.TopLeftCell.row
        If shpRow >= firstRow And shpRow <= lastRow Then shp.visible = show
    Next shp
    On Error GoTo 0
    modFinance.ReprotectSheet ws
End Sub

' ------------------------------------------------------------
' CheckAndRepairData - OnAction of the tools-block button.  Runs
' the three data-integrity routines in sequence on the LIVE data:
'   1. CalcColumnAudit      (read-only census, dialog verdict)
'   2. RepairSubCentAmounts (idempotent; self-verifies)
'   3. RepairSplitParentRows (confirms before any repair)
'   4. ListUnreadableValues (read-only, lists table cells containing non-matching date/amount formatting)
' One confirm here; each routine keeps its own verdict dialog, so
' nothing is duplicated.  Not wrapped in BeginBatch - the routines
' manage their own state.
' ------------------------------------------------------------
Public Sub CheckAndRepairData()
    Dim errNum As Long, errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean

    On Error GoTo CheckFail
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents
    If MsgBox("CHECK AND REPAIR DATA" & vbCrLf & vbCrLf & _
              "Runs four maintenance routines on the data in THIS workbook:" & vbCrLf & _
              "  1. Calculated-column audit (read-only)" & vbCrLf & _
              "  2. Sub-cent amount repair (rounds stored amounts to the cent)" & vbCrLf & _
              "  3. Split-parent repair (asks before changing anything)" & vbCrLf & _
              "  4. Unreadable dates and amounts (read-only list)" & vbCrLf & vbCrLf & _
              "Each routine reports its own result.  Steps 2 and 3 can change " & _
              "stored data; make sure you have a current backup." & vbCrLf & vbCrLf & _
              "Continue?", _
              vbYesNo + vbExclamation + vbDefaultButton2, _
              "Check and Repair Data") = vbNo Then Exit Sub

    CalcColumnAudit
    RepairSubCentAmounts
    RepairSplitParentRows
    ListUnreadableValues
    Exit Sub

CheckFail:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "CheckAndRepairData", errNum, errDesc, entryDepth, entryEvents
    MsgBox "Check and Repair Data didn't complete because of an unexpected error (" & _
           modFinance.ErrorDetail(errNum, errDesc) & "). The steps that " & _
           "finished reported their own results.", vbCritical, "Check and Repair Data"
End Sub

' ------------------------------------------------------------
' ListUnreadableValues - the fourth step of Check and Repair Data, and
' read-only: every table cell that holds something other than a number
' where an amount belongs (the amount columns RepairSubCentAmounts
' rounds, RSA_MoneySpec) or other than a date where a date belongs (the
' date columns of the same tables, LUV_DateSpec), each named by sheet,
' cell, column and what it holds. Blank cells are left out. The box
' lists ten at most, and fewer when they are long (a box shows about
' 1,024 characters, and its closing line must show); every one is printed
' in the Immediate window.
' ------------------------------------------------------------
Private Sub ListUnreadableValues()
    Const MAX_LISTED As Long = 10
    Const MAX_LIST_CHARS As Long = 620
    Dim found As Collection
    Dim lines As String
    Dim msg As String
    Dim k As Long
    Dim listed As Long
    Dim errNum As Long, errDesc As String

    On Error GoTo ListFail
    Set found = New Collection
    LUV_ScanSpec RSA_MoneySpec(), False, found
    LUV_ScanSpec LUV_DateSpec(), True, found

    Debug.Print "===== Unreadable dates and amounts " & Format(Now, "yyyy-mm-dd hh:nn") & " ====="
    If found.count = 0 Then
        Debug.Print "None found."
        MsgBox "No unreadable dates or amounts were found.", vbInformation, "Check and Repair Data"
        Exit Sub
    End If

    lines = ""
    listed = 0
    For k = 1 To found.count
        Debug.Print found(k)
        If listed = k - 1 And listed < MAX_LISTED Then
            If Len(lines) + Len(found(k)) + 2 <= MAX_LIST_CHARS Then
                lines = lines & vbCrLf & found(k)
                listed = listed + 1
            End If
        End If
    Next k
    msg = "Unreadable dates and amounts: " & modFinance.CountText(found.count, "cell", "cells") & _
          IIf(found.count = 1, " holds", " hold") & _
          " something other than a date or a number where one belongs:" & lines
    If found.count > listed Then
        msg = msg & vbCrLf & "...and " & (found.count - listed) & _
              " more (all are listed in the VBA editor's Immediate window)."
    End If
    msg = msg & vbCrLf & vbCrLf & "With DEV Mode still active, correct each cell listed above " & _
          "(use worksheet tabs for navigation to data sheets)."
    MsgBox msg, vbExclamation, "Check and Repair Data"
    Exit Sub

ListFail:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "ListUnreadableValues error: " & errNum & " - " & errDesc
    MsgBox "The list of unreadable dates and amounts couldn't be made because of an unexpected error (" & _
           modFinance.ErrorDetail(errNum, errDesc) & ").", _
           vbExclamation, "Check and Repair Data"
End Sub

' The date columns of the tables RSA_MoneySpec names: each entry is a
' table name followed by its date columns.
Private Function LUV_DateSpec() As Variant
    LUV_DateSpec = Array( _
        Array("tbl_Transactions", "TransDate", "ReconciledDate"), _
        Array("tbl_ScheduledTrans", "NextDueDate", "LastPostedDate", "CreatedDate", "NextOnceDueDate"), _
        Array("tbl_Amortization", "ScheduledDate", "PaidDate"), _
        Array("tbl_Accounts", "OpeningDate", "ClosedDate", "LastRolloverDate"), _
        Array("tbl_AcctAsset", "PurchaseDate"), _
        Array("tbl_AcctCreditCard", "ExpirationDate", "IntroExpirationDate", "NextDueDate", _
              "NextStatementCloseDate"), _
        Array("tbl_AcctLoan", "ARMNextAdjustDate", "StartDate", "NextDueDate", "FirstPaymentDate", _
              "DrawPeriodEndDate", "AmortizationGeneratedDate", "ActualPayoffDate"), _
        Array("tbl_EscrowItems", "EffectiveDate", "EndDate"), _
        Array("tbl_BudgetArchive", "ArchivedDate"), _
        Array("tbl_DebtPlanProjections", "PaymentDate"), _
        Array("tbl_BankReconcil", "StatementDate", "CompletedDate"), _
        Array("tbl_CashFlowForecast", "ForecastDate"), _
        Array("tbl_AccountMonthClose", "MonthEndDate"))
End Function

' Adds to found one line for each cell of the spec's columns that holds
' something other than a date (datesWanted) or a number: "sheet!cell
' (Column Name): what it holds". Each table is read in one block; a table
' or column that is not there is skipped with a line in the Immediate
' window.
Private Sub LUV_ScanSpec(ByVal spec As Variant, ByVal datesWanted As Boolean, found As Collection)
    Dim entry As Variant
    Dim tbl As ListObject
    Dim body As Variant
    Dim k As Long, c As Long, r As Long
    Dim colNum As Long
    Dim v As Variant
    Dim unreadable As Boolean

    For k = LBound(spec) To UBound(spec)
        entry = spec(k)
        Set tbl = RSA_FindTable(CStr(entry(0)))
        If tbl Is Nothing Then
            Debug.Print "ListUnreadableValues: " & CStr(entry(0)) & " not found; skipped."
        ElseIf Not tbl.DataBodyRange Is Nothing Then
            body = modFinance.ReadTableBody(tbl)
            If IsArray(body) Then
                For c = LBound(entry) + 1 To UBound(entry)
                    colNum = modFinance.TableColumnNumber(tbl, CStr(entry(c)))
                    If colNum = 0 Then
                        Debug.Print "ListUnreadableValues: " & CStr(entry(0)) & " has no " & CStr(entry(c)) & _
                                    " column; skipped."
                    Else
                        For r = 1 To UBound(body, 1)
                            v = body(r, colNum)
                            If datesWanted Then
                                unreadable = modFinance.NotADate(v)
                            Else
                                unreadable = modFinance.NotANumber(v)
                                If Not unreadable Then
                                    If VarType(v) = vbBoolean Then unreadable = True
                                End If
                            End If
                            If unreadable Then
                                found.Add tbl.Parent.Name & "!" & _
                                    tbl.DataBodyRange.Cells(r, colNum).Address(False, False) & _
                                    " (" & LUV_ColumnLabel(CStr(entry(c))) & "): " & LUV_Shown(v)
                            End If
                        Next r
                    End If
                Next c
            End If
        End If
    Next k
End Sub

' A column's name with a space before each word: "NextDueDate" is
' "Next Due Date" and "ARMNextAdjustDate" is "ARM Next Adjust Date".
Private Function LUV_ColumnLabel(ByVal colName As String) As String
    Dim i As Long
    Dim ch As String, prevCh As String, nextCh As String
    Dim outText As String

    outText = ""
    For i = 1 To Len(colName)
        ch = Mid$(colName, i, 1)
        If i > 1 Then
            prevCh = Mid$(colName, i - 1, 1)
            nextCh = ""
            If i < Len(colName) Then nextCh = Mid$(colName, i + 1, 1)
            If ch Like "[A-Z]" Then
                If prevCh Like "[a-z]" Then
                    outText = outText & " "
                ElseIf prevCh Like "[A-Z]" And nextCh Like "[a-z]" Then
                    outText = outText & " "
                End If
            End If
        End If
        outText = outText & ch
    Next i
    LUV_ColumnLabel = outText
End Function

' What a cell holds, as a line of the list shows it: an error value by
' the name Excel shows, anything else as text, cut at 40 characters.
Private Function LUV_Shown(ByVal v As Variant) As String
    Dim shown As String
    If isError(v) Then
        Select Case CStr(v)
            Case "Error 2000": shown = "#NULL!"
            Case "Error 2007": shown = "#DIV/0!"
            Case "Error 2015": shown = "#VALUE!"
            Case "Error 2023": shown = "#REF!"
            Case "Error 2029": shown = "#NAME?"
            Case "Error 2036": shown = "#NUM!"
            Case "Error 2042": shown = "#N/A"
            Case Else: shown = CStr(v)
        End Select
    Else
        shown = CStr(v)
    End If
    If Len(shown) > 40 Then shown = Left$(shown, 40) & "..."
    LUV_Shown = shown
End Function

' ============================================================
' BUILD DISTRIBUTION COPY (Release Scrubber)
' ============================================================
' Kept intact in the shipped file: tbl_Categories, tbl_HelpText.
' Constants are procedure-level: no module-top edit needed.

Public Sub BuildDistributionCopy()

    ' Every data table cleared to template state:
    Const CLEAR_TABLES As String = _
        "tbl_Accounts,tbl_AcctLoan,tbl_AcctCreditCard,tbl_AcctAsset," & _
        "tbl_Transactions,tbl_ScheduledTrans,tbl_SplitTemplates," & _
        "tbl_NextOnceSplits,tbl_Amortization,tbl_EscrowItems,tbl_Budget," & _
        "tbl_BankReconcil,tbl_ImportProfiles,tbl_AlertState," & _
        "tbl_PayeeArchive,tbl_BudgetArchive,tbl_AccountMonthClose," & _
        "tbl_DebtPlanProjections,tbl_CashFlowForecast"

    Dim report As String
    Dim errNum As Long
    Dim errDesc As String
    report = ""

    ' ---- Confirm ----
    If MsgBox("BUILD DISTRIBUTION COPY" & vbCrLf & vbCrLf & _
              "This will ERASE all personal data in this OPEN copy (in memory), " & _
              "write shipped defaults, save the scrubbed result to a NEW file you " & _
              "choose, and then close this workbook WITHOUT saving - so the file " & _
              "on disk keeps all your data." & vbCrLf & vbCrLf & _
              "Anything unsaved in this session will be discarded when it closes." & vbCrLf & vbCrLf & _
              "Continue?", _
              vbYesNo + vbExclamation + vbDefaultButton2, _
              "Build Distribution Copy") = vbNo Then Exit Sub

    On Error GoTo BuildFail
    Set mBuildProblems = New Collection

    modFinance.BeginBatch

    ' ============================================================
    ' 1. TABLE SCRUB (a table with a formula column keeps one blank row)
    ' ============================================================
    Dim tblNames() As String
    tblNames = Split(CLEAR_TABLES, ",")

    Dim t As Long
    For t = LBound(tblNames) To UBound(tblNames)
        Dim tbl As ListObject
        Set tbl = modFinance.GetTable(Trim$(tblNames(t)))
        If tbl Is Nothing Then
            Debug.Print "BuildDistributionCopy: table not found, skipped: " & tblNames(t)
            report = report & tblNames(t) & ": NOT FOUND" & vbCrLf
            AddTableMissing Trim$(tblNames(t))
        Else
            Dim keptTemplate As Boolean
            keptTemplate = ClearTableKeepTemplate(tbl)
            report = report & tbl.Name & ": " & tbl.ListRows.count & _
                     " row(s) remain" & IIf(keptTemplate, " (template)", "") & vbCrLf
        End If
    Next t

    ' ============================================================
    ' 2. SHIPPED DEFAULTS  <<< EDIT DEFAULTS HERE >>>
    ' Curated (name, value) pairs. Empty string = clear the cell.
    ' Config_TodayNonVol is deliberately ABSENT (formula cell);
    ' the writer below also refuses to overwrite any formula.
    ' ============================================================
    Dim nextTaxDue As Date
    If DateSerial(Year(Date), 4, 15) >= Date Then
        nextTaxDue = DateSerial(Year(Date), 4, 15)
    Else
        nextTaxDue = DateSerial(Year(Date) + 1, 4, 15)
    End If

    ' Alert toggles (all ON in the shipped copy)
    SetNamedValueForce "Config_AlertARM", True
    SetNamedValueForce "Config_AlertBudgetOverspend", True
    SetNamedValueForce "Config_AlertCCLimit", True
    SetNamedValueForce "Config_AlertCashFlow", True
    SetNamedValueForce "Config_AlertDebtIncrease", True
    SetNamedValueForce "Config_AlertHELOCDraw", True
    SetNamedValueForce "Config_AlertHELOCLimit", True
    SetNamedValueForce "Config_AlertInfreqUpcoming", True
    SetNamedValueForce "Config_AlertIntroRate", True
    SetNamedValueForce "Config_AlertReconOverdue", True
    SetNamedValueForce "Config_AlertRollover", True
    SetNamedValueForce "Config_AlertSchedDueToday", True
    SetNamedValueForce "Config_AlertSchedOverdue", True
    SetNamedValueForce "Config_AlertStaleAsset", True
    SetNamedValueForce "Config_AlertTaxDue", True

    ' Alert thresholds (generic shipped defaults)
    SetNamedValueForce "Config_AlertCCLimitDollars", 100
    SetNamedValueForce "Config_AlertHELOCDrawDays", 30
    SetNamedValueForce "Config_AlertHELOCLimitDollars", 1000
    SetNamedValueForce "Config_AlertInfreqUpcomingDays", "Next 30 Days"
    SetNamedValueForce "Config_AlertIntroRateDays", 30
    SetNamedValueForce "Config_AlertStaleAssetMonths", 12
    SetNamedValueForce "Config_AlertTaxDueDate", nextTaxDue

    ' Backups
    SetNamedValueForce "Config_BackupEnabled", True
    SetNamedValueForce "Config_BackupPath", ""
    SetNamedValueForce "Config_BackupRetention", 30

    ' Personal fields (cleared)
    SetNamedValueForce "Config_DateOfBirth", ""
    ' Social Security pays most people on a Wednesday (which one follows
    ' the date of birth, shipped blank), so Wednesday is not personal;
    ' people paid on the 3rd use the Monthly frequency, as Settings says.
    SetNamedValueForce "Config_SSDay", "Wednesday"
    SetNamedValueForce "Config_TwiceMonthlyDay1", ""
    SetNamedValueForce "Config_TwiceMonthlyDay2", ""
    SetNamedValueForce "Config_TargetAccount", ""

    ' Dashboard / Debt Reduction defaults
    SetNamedValueForce "Config_ForecastDays", 30
    SetNamedValueForce "Config_Strategy", "Avalanche"
    SetNamedValueForce "Config_FixedMinimum", 30
    SetNamedValueForce "Config_PercentMinimum", 0.035
    SetNamedValueForce "Config_SpendingStartDate", DateSerial(Year(Date), Month(Date), 1)
    SetNamedValueForce "Config_SpendingEndDate", Date

    ' Session / build stamps
    SetNamedValueForce "Config_DevMode", False
    SetDevToolsVisible False   ' the saved copy must not show the tools block
    ' The first open of the saved copy records its own last-open date.
    SetNamedValueForce "Config_LastOpenDate", ""
    ' A shipped copy has no history, so no rollover cutoff and no record
    ' of IDs issued.
    SetNamedValueForce "Config_LastRolloverCutoff", ""
    SetNamedValueForce "Config_LastIDs", ""
    SetNamedValueForce "AB_Year", Year(Date)
    SetNamedValueForce "Config_AppVersion", modFinance.APP_VERSION

    ' ============================================================
    ' 3. FORM RESETS (existing public routines; events are off
    '    inside BeginBatch). Each is tolerated individually and a
    '    failure is recorded in the build report.
    ' ============================================================
    RunBuildStep "modAccountRegister.ClearSearch", report
    RunBuildStep "modAccountRegister.ClearEntryForm", report
    RunBuildStep "modAccountRegister.ClearRegisterDisplayPublic", report
    SetNamedValueForce "AcctRegAccount", "Select Account..."
    RunBuildStep "modScheduler.ClearSchedulerForm", report
    RunBuildStep "modBankReconciliation.ResetWorksheet", report
    RunBuildStep "modImport.ResetImportSheet", report
    RunBuildStep "modCategoryManager.ClearCategoryForm", report
    RunBuildStep "modAccountMgmt.AM_Clear", report
    RunBuildStep "modLoanWizard.LW_ClearAll", report
    ' Rebuild the Budgeting grid from the (now template-only) tbl_Budget
    ' for the AB_Year written above. The sheet's refresh is deliberately
    ' suppressed elsewhere for performance, so without this call the
    ' grid ships with the previous user's static budget amounts.
    ' PopulateBudgetGrid's scroll-reset tail (Application.GoTo on the
    ' Budgeting freeze cell) ACTIVATES Budgeting; capture and reclaim
    ' the active sheet around it so the
    ' first repaint at EndBatch does not land there.
    Dim wsHomeBD As Worksheet
    On Error Resume Next
    Set wsHomeBD = ActiveSheet
    On Error GoTo BuildFail
    modBudget.InvalidateBudgetGridSession   ' skip stale-grid auto-save (leak guard)
    RunBuildStep "modBudget.PopulateBudgetGrid", report
    Application.ScreenUpdating = False    ' defensive re-freeze
    On Error Resume Next
    If Not wsHomeBD Is Nothing Then
        If Not ActiveSheet Is wsHomeBD Then wsHomeBD.Activate
    End If
    On Error GoTo BuildFail

    ' ============================================================
    ' 3b. VISIBLE GRIDS AND REPORTS
    ' The tables above are scrubbed, but the grids and report tables
    ' that VBA paints onto the visible sheets still hold whatever this
    ' workbook last showed, and a copy opened with macros blocked can
    ' browse every tab without any refresh running. Each is rewritten
    ' here against the scrubbed tables so the saved copy carries none
    ' of this workbook's data. RefreshDebtPlan restores events and
    ' screen updating on its way out; both are re-frozen because the
    ' batch is still open. The report filters go to their shipped
    ' values first, so the report tables are built from them.
    ' ============================================================
    RunBuildStep "modAccountMgmt.AM_RefreshGrid", report
    RunBuildStep "modScheduler.RefreshSchedulerGrid", report
    RunBuildStep "modDebtPlan.RefreshDebtPlan", report
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    RunBuildStep "modFinance.PopulateReportDefaults", report, True
    RunBuildStep "modReports.BuildNetWorthReport", report, True
    RunBuildStep "modReports.BuildTaxTransReport", report, True
    RunBuildStep "modReports.BuildDebtProgressReport", report, True
    RunBuildStep "modReports.BuildDebtNotInPlanCard", report, True
    ' The grid writers scroll their own sheets into view and the plan
    ' refresh activates Debt Reduction; reclaim the home sheet while
    ' events are still off.
    On Error Resume Next
    If Not wsHomeBD Is Nothing Then
        If Not ActiveSheet Is wsHomeBD Then wsHomeBD.Activate
    End If
    On Error GoTo BuildFail

    ' ============================================================
    ' 4. DOCUMENT PROPERTIES
    ' ============================================================
    SetDocProp "Author", "Russell Sullivan"
    SetDocProp "Title", "Summetry"
    SetDocProp "Last author", ""
    SetDocProp "Company", ""
    SetDocProp "Manager", ""
    SetDocProp "Subject", ""
    SetDocProp "Keywords", ""
    SetDocProp "Comments", ""

    ' ============================================================
    ' 5. RECALC + SESSION-STATE REBUILD
    ' ============================================================
    modFinance.EndBatch True

    RunBuildStep "modAlerts.RefreshDashboardAlerts", report

    ' Land on Help & About, scrolled to the top, so a macros-blocked
    ' first open of the shipped file shows the instructions.
    RunBuildStep "modView.PrepareViewForShip", report
    On Error Resume Next
    ' Re-hide the internal sheets (Dev Mode showed them for the build):
    ' a copy opened with macros blocked runs no open-time lockdown. The
    ' sheet check below puts right anything this leaves showing.
    EnforceSheetLockdown
    With ThisWorkbook.Worksheets(modFinance.SH_HELP)
        .Activate
        ActiveWindow.ScrollRow = 1
        ActiveWindow.ScrollColumn = 1
        .Range("A1").Select
    End With
    On Error GoTo BuildFail

    ' ============================================================
    ' 6. VERIFICATION (personal Config cells must be blank)
    ' ============================================================
    report = report & vbCrLf & VerifyPersonalConfigsBlank()
    report = report & VerifyGridsScrubbed()
    report = report & VerifyShipReadiness()

    ' ============================================================
    ' 7. SAVE THE SCRUBBED COPY, THEN CLOSE WITHOUT SAVING
    ' A build that found problems first asks whether to save the copy at
    ' all, and then offers a name that marks it as not for release.
    ' ============================================================
    Dim savedPath As String, copyName As String
    copyName = "Summetry.xlsm"
    If BuildProblemCount() > 0 Then
        If SaveCopyAnyway("Build Distribution Copy") Then
            copyName = "Summetry_NotForRelease.xlsm"
        Else
            copyName = ""
        End If
    End If
    If Len(copyName) > 0 Then savedPath = SaveBuildCopy(copyName, "Build Distribution Copy", report)

    ' Persist the report to a file: the Immediate window dies with the
    ' workbook close below, so it can never be read after this Sub.
    Dim reportPath As String
    reportPath = WriteBuildReport(savedPath, "DistributionBuild_Report.txt", _
                                  "BuildDistributionCopy report " & Now, report)
    MsgBox BuildFinishedText("Distribution build") & vbCrLf & vbCrLf & _
           IIf(Len(savedPath) > 0, "Saved to:" & vbCrLf & savedPath, _
               "NO COPY WAS SAVED (dialog canceled or save failed).") & _
           vbCrLf & vbCrLf & _
           "Full build report written to:" & vbCrLf & reportPath & _
           vbCrLf & vbCrLf & _
           "Do NOT include the report file in release bundles." & _
           vbCrLf & vbCrLf & _
           "This workbook will now close WITHOUT saving, leaving your " & _
           "personal file on disk unchanged.", _
           IIf(BuildProblemCount() > 0, vbExclamation, vbInformation), "Build Distribution Copy"

    ' No backup of the scrubbed state: the close handler skips it while
    ' BuildIsClosing is set. Events go back on first, so Excel is not left
    ' with them off for every other open workbook.
    BuildIsClosing True
    Application.EnableEvents = True
    ThisWorkbook.Close SaveChanges:=False
    Exit Sub

BuildFail:
    errNum = Err.Number
    errDesc = Err.description
    On Error Resume Next
    Set mBuildProblems = Nothing
    modFinance.ResetBatchState
    Debug.Print "BuildDistributionCopy error: " & errNum & " - " & errDesc
    MsgBox "The build failed: " & modFinance.ErrorDetail(errNum, errDesc) & "." & vbCrLf & vbCrLf & _
           "IMPORTANT: this open copy is partially scrubbed. Close it " & _
           "WITHOUT saving to protect your file on disk.", _
           vbCritical, "Build Distribution Copy"
End Sub

' ------------------------------------------------------------
' SetNamedValueForce - writes a build's value to a named setting
' cell (the first cell of a merged one), unprotecting and
' reprotecting its sheet as needed; it never overwrites a formula.
' A value it cannot write - the name missing, a formula in the
' cell, or Excel refusing - is a build problem, with its reason.
' ------------------------------------------------------------
Private Sub SetNamedValueForce(ByVal rangeName As String, ByVal newVal As Variant)
    Dim rng As Range
    Dim wasProtected As Boolean
    Dim errNum As Long, errDesc As String
    Dim whatText As String, place As String, meansText As String

    If Len(CStr(newVal)) = 0 Then
        whatText = "cleared"
    Else
        whatText = "set to " & ValueShown(newVal)
    End If
    If IsPersonalSetting(rangeName) Then
        meansText = "The copy still holds your own value."
    Else
        meansText = "The copy would ship with your setting, not the release value."
    End If

    Set rng = modFinance.NamedCellOrNothing(rangeName)
    If rng Is Nothing Then
        AddBuildProblem "The name " & rangeName & " is missing, so its cell was not " & whatText & ".", _
            "The name " & rangeName & " is missing, so its cell was not " & whatText & ".", _
            meansText, _
            "Define the name again on its cell (Formulas > Name Manager > New). Save and build again."
        Exit Sub
    End If
    place = rangeName & " (" & rng.Worksheet.Name & ", cell " & rng.Address(False, False) & ")"
    If rng.HasFormula Then
        AddBuildProblem place & " was not " & whatText & ".", _
            place & " was not " & whatText & ": the cell holds a formula, and the build never " & _
            "overwrites a formula.", _
            meansText, _
            "Replace the formula with a typed value. Save and build again."
        Exit Sub
    End If

    ' A sheet left unprotected (data_lists) stays unprotected: protection
    ' saved by a build is not UserInterfaceOnly when the copy opens, so the
    ' macros could no longer write there.
    wasProtected = rng.Worksheet.ProtectContents
    modFinance.UnprotectSheet rng.Worksheet
    On Error Resume Next
    Err.Clear
    rng.Value = newVal
    errNum = Err.Number
    errDesc = Err.description
    On Error GoTo 0
    If wasProtected Then modFinance.ReprotectSheet rng.Worksheet
    If errNum <> 0 Then
        AddBuildProblem place & " was not " & whatText & ".", _
            place & " was not " & whatText & ": Excel refused (" & ExcelReason(errNum, errDesc) & ").", _
            meansText, _
            "Excel's wording says why; most often the sheet has a password (Review > Unprotect " & _
            "Sheet). Save and build again."
    End If
End Sub

' ------------------------------------------------------------
' BuildIsClosing - True while a build is closing this workbook: the close
' handler then makes no backup and asks nothing. Called with True by the
' builds just before they close the workbook; called with no argument to
' read it.
' ------------------------------------------------------------
Public Function BuildIsClosing(Optional ByVal setTo As Variant) As Boolean
    Static closing As Boolean
    If Not IsMissing(setTo) Then closing = CBool(setTo)
    BuildIsClosing = closing
End Function

' ------------------------------------------------------------
' RunBuildStep - runs one build step by procedure name (form
' reset, grid refresh, report build), tolerating its failure so
' the build continues, and records a failed step in the build
' report and as a build problem, with Excel's error number and a
' plain name for the step: the Immediate window does not survive
' the close that ends every build, so a Debug.Print alone would
' be lost. stepArg, when given, is passed to the procedure as its
' one argument.
' ------------------------------------------------------------
Private Sub RunBuildStep(ByVal procName As String, ByRef report As String, _
                         Optional ByVal stepArg As Variant)
    Dim errNum As Long, errDesc As String
    Dim stepText As String

    On Error Resume Next
    If IsMissing(stepArg) Then
        Err.Clear
        Application.Run "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!" & procName
    Else
        Err.Clear
        Application.Run "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!" & procName, stepArg
    End If
    errNum = Err.Number
    errDesc = Err.description
    On Error GoTo 0
    If errNum <> 0 Then
        Debug.Print "RunBuildStep: " & procName & " failed - " & errNum & " - " & errDesc
        report = report & "STEP FAILED: " & procName & " - error " & errNum & " - " & errDesc & vbCrLf
        stepText = "The step that " & StepPlainName(procName) & " stopped"
        AddBuildProblem stepText & ": error " & errNum & ".", _
            stepText & ": " & ExcelReason(errNum, errDesc) & " (routine " & procName & ").", _
            "That part of the copy was not reset or redrawn and may still show your data.", _
            "This is a fault in the workbook's code, not a setting. Close Excel, open the " & _
            "workbook again and build once more. If the same line comes back, the routine " & _
            "named needs a code fix, and this line is what to report."
    End If
End Sub

' What a build step does, in a user's words, for its problem line.
Private Function StepPlainName(ByVal procName As String) As String
    Select Case procName
        Case "modAccountRegister.ClearSearch": StepPlainName = "empties the Account Register's search box"
        Case "modAccountRegister.ClearEntryForm": StepPlainName = "empties the Account Register's entry form"
        Case "modAccountRegister.ClearRegisterDisplayPublic": StepPlainName = "empties the Account Register's list"
        Case "modScheduler.ClearSchedulerForm": StepPlainName = "empties the Schedule & Pay Bills form"
        Case "modBankReconciliation.ResetWorksheet": StepPlainName = "empties Bank Reconciliation"
        Case "modImport.ResetImportSheet": StepPlainName = "empties Import Bank Records"
        Case "modCategoryManager.ClearCategoryForm": StepPlainName = "empties the Categories form"
        Case "modAccountMgmt.AM_Clear": StepPlainName = "empties the Account Manager form"
        Case "modLoanWizard.LW_ClearAll": StepPlainName = "empties the Loan Wizard"
        Case "modBudget.PopulateBudgetGrid": StepPlainName = "redraws the Budgeting grid"
        Case "modAccountMgmt.AM_RefreshGrid": StepPlainName = "redraws the Account Manager list"
        Case "modScheduler.RefreshSchedulerGrid": StepPlainName = "redraws the Schedule & Pay Bills list"
        Case "modDebtPlan.RefreshDebtPlan": StepPlainName = "works out the debt plan and redraws the Debt Reduction list"
        Case "modFinance.PopulateReportDefaults": StepPlainName = "sets the report filters to their release values"
        Case "modReports.BuildNetWorthReport": StepPlainName = "redraws the Net Worth report"
        Case "modReports.BuildTaxTransReport": StepPlainName = "redraws the Tax report"
        Case "modReports.BuildDebtProgressReport": StepPlainName = "redraws the Debt Progress report"
        Case "modReports.BuildDebtNotInPlanCard": StepPlainName = "redraws the Debt Progress report's card of debts not in the plan"
        Case "modAlerts.RefreshDashboardAlerts": StepPlainName = "redraws the Dashboard reminders"
        Case "modView.PrepareViewForShip": StepPlainName = "prepares each sheet's first view"
        Case Else: StepPlainName = "runs " & procName
    End Select
End Function

' ------------------------------------------------------------
' SetDocProp - tolerant BuiltinDocumentProperties writer.
' ------------------------------------------------------------
Private Sub SetDocProp(ByVal propName As String, ByVal propVal As String)
    On Error Resume Next
    Err.Clear
    ThisWorkbook.BuiltinDocumentProperties(propName).Value = propVal
    If Err.Number <> 0 Then
        Debug.Print "SetDocProp: could not set '" & propName & "' - " & Err.description
        Err.Clear
    End If
    On Error GoTo 0
End Sub

' ------------------------------------------------------------
' VerifyPersonalConfigsBlank - flags personal fields that are
' still non-blank after the scrub, as a report line. A field the
' build could not clear is already a build problem, with its
' reason (SetNamedValueForce).
' ------------------------------------------------------------
Private Function VerifyPersonalConfigsBlank() As String
    Dim personalNames As Variant
    personalNames = PersonalSettingNames()
    Dim msg As String
    msg = "Personal fields check: "
    Dim flagged As String, missingNames As String
    flagged = ""
    missingNames = ""

    Dim k As Long
    Dim rng As Range
    For k = LBound(personalNames) To UBound(personalNames)
        Set rng = modFinance.NamedCellOrNothing(CStr(personalNames(k)))
        If rng Is Nothing Then
            missingNames = missingNames & personalNames(k) & " "
        ElseIf Len(Trim$(CStr(modFinance.Nz(rng.Value, "")))) > 0 Then
            flagged = flagged & personalNames(k) & " "
        End If
    Next k

    ' The line ends with a line break so the next report line starts
    ' on its own line.
    If Len(flagged) = 0 And Len(missingNames) = 0 Then
        VerifyPersonalConfigsBlank = msg & "ALL CLEAR" & vbCrLf
    Else
        If Len(flagged) > 0 Then msg = msg & "STILL SET -> " & flagged
        If Len(missingNames) > 0 Then msg = msg & "NAME MISSING -> " & missingNames
        VerifyPersonalConfigsBlank = msg & vbCrLf
    End If
End Function

' ------------------------------------------------------------
' AskSaveCopyPath - the Save window for a copy; returns "" on
' cancel; forces the .xlsm extension. The boxes it shows carry the
' title of the button that started it.
' ------------------------------------------------------------
Private Function AskSaveCopyPath(ByVal suggestedName As String, ByVal boxTitle As String) As String
    ' GetSaveAsFilename with an xlsm-only filter. The generic SaveAs
    ' FileDialog advertises "Excel Workbook (*.xlsx)" as the type even
    ' though the builders always write .xlsm - confusing. This dialog
    ' offers only the macro-enabled type. The window does not ask before a
    ' file is replaced, so this workbook's own file is refused and any
    ' other existing file is replaced only when the user says so (No
    ' selected); both bring the window back.
    Dim startFolder As String, initialName As String
    Dim chosen As Variant
    Dim chosenPath As String, ownPath As String, chosenFile As String
    Dim dotPos As Long

    AskSaveCopyPath = ""
    ' The dialog starts in this workbook's folder on this PC; a workbook
    ' kept online with no folder here starts at the dialog's default. A
    ' full path (a second try) starts where it points.
    If InStr(suggestedName, "\") > 0 Then
        initialName = suggestedName
    Else
        startFolder = modBackup.WorkbookLocalFolder()
        If Len(startFolder) > 0 Then
            initialName = startFolder & "\" & suggestedName
        Else
            initialName = suggestedName
        End If
    End If
    ownPath = modBackup.LocalFullNameOfWorkbook(ThisWorkbook)

    Do
        chosen = Application.GetSaveAsFilename( _
            InitialFileName:=initialName, _
            FileFilter:="Excel Macro-Enabled Workbook (*.xlsm), *.xlsm", _
            Title:="Save copy as")
        If VarType(chosen) = vbBoolean Then
            Debug.Print "AskSaveCopyPath: Save window canceled; no copy chosen."
            Exit Function
        End If
        chosenPath = CStr(chosen)
        If LCase$(Right$(chosenPath, 5)) <> ".xlsm" Then
            dotPos = InStrRev(chosenPath, ".")
            If dotPos > InStrRev(chosenPath, "\") Then chosenPath = Left$(chosenPath, dotPos - 1)
            chosenPath = chosenPath & ".xlsm"
        End If
        chosenFile = Mid$(chosenPath, InStrRev(chosenPath, "\") + 1)
        initialName = chosenPath

        If Len(ownPath) > 0 And StrComp(chosenPath, ownPath, vbTextCompare) = 0 Then
            MsgBox "That is this workbook's own file. Choose another folder or another name " & _
                   "for the copy.", vbExclamation, boxTitle
        ElseIf modBackup.fileExists(chosenPath) Then
            If MsgBox("A file named " & chosenFile & " already exists in that folder." & _
                      vbCrLf & vbCrLf & "Replace it?", _
                      vbYesNo + vbExclamation + vbDefaultButton2, boxTitle) = vbYes Then
                AskSaveCopyPath = chosenPath
                Exit Function
            End If
            Debug.Print "AskSaveCopyPath: " & chosenPath & " not replaced; the Save window comes back."
        Else
            AskSaveCopyPath = chosenPath
            Exit Function
        End If
    Loop
End Function

' ------------------------------------------------------------
' SaveBuildCopy - asks where to save a build's copy and saves it
' there as every saved copy is (SaveCopyMarked). A save that fails
' says why, in the words the workbook's own Save As uses, and
' brings the Save window back. Returns the path saved, or "" when
' the window is canceled; each failure is a report line.
' ------------------------------------------------------------
Private Function SaveBuildCopy(ByVal suggestedName As String, ByVal boxTitle As String, _
                               ByRef report As String) As String
    Dim chosenPath As String
    Dim errNum As Long, errDesc As String

    SaveBuildCopy = ""
    Do
        chosenPath = AskSaveCopyPath(suggestedName, boxTitle)
        If Len(chosenPath) = 0 Then Exit Function
        On Error Resume Next
        Err.Clear
        modFinance.SaveCopyMarked chosenPath
        errNum = Err.Number
        errDesc = Err.description
        On Error GoTo 0
        If errNum = 0 Then
            SaveBuildCopy = chosenPath
            Exit Function
        End If
        Debug.Print "SaveBuildCopy: " & chosenPath & " could not be saved - " & errNum & " - " & errDesc
        report = report & "SAVE FAILED: " & chosenPath & " - error " & errNum & " - " & errDesc & vbCrLf
        MsgBox Mid$(chosenPath, InStrRev(chosenPath, "\") + 1) & " could not be saved." & vbCrLf & vbCrLf & _
               "Excel reported: " & errDesc & vbCrLf & vbCrLf & _
               "The file you chose may be open in Excel or read-only. Close it, or choose another " & _
               "name, and try again.", vbExclamation, boxTitle
        suggestedName = chosenPath
    Loop
End Function

' ------------------------------------------------------------
' SaveCopyAnyway - before the Save window of a build that found
' problems: lists them, as many as fit in the box, and asks
' whether to save the copy anyway, to look at it (No selected).
' The build report gives each one in full.
' ------------------------------------------------------------
Private Function SaveCopyAnyway(ByVal boxTitle As String) As Boolean
    Const BOX_ROOM As Long = 1000
    Dim headText As String, tailText As String, bodyText As String, oneLine As String
    Dim prob As Variant
    Dim k As Long, n As Long, moreRoom As Long

    n = BuildProblemCount()
    headText = "This build found " & modFinance.CountText(n, "problem", "problems") & ":" & vbCrLf & vbCrLf
    tailText = "The build report gives each one with its reason and what to do." & vbCrLf & vbCrLf & _
               "Save the copy anyway, to look at it? It must not be published."
    For k = 1 To n
        prob = mBuildProblems(k)
        oneLine = k & ". " & prob(0) & vbCrLf & vbCrLf
        If k < n Then
            moreRoom = Len("...and " & (n - k) & " more." & vbCrLf & vbCrLf)
        Else
            moreRoom = 0
        End If
        If Len(headText) + Len(bodyText) + Len(oneLine) + moreRoom + Len(tailText) > BOX_ROOM Then
            bodyText = bodyText & "...and " & (n - k + 1) & " more." & vbCrLf & vbCrLf
            Exit For
        End If
        bodyText = bodyText & oneLine
    Next k
    SaveCopyAnyway = (MsgBox(headText & bodyText & tailText, _
                             vbYesNo + vbExclamation + vbDefaultButton2, boxTitle) = vbYes)
    Debug.Print "SaveCopyAnyway: " & n & " problem(s); save anyway = " & SaveCopyAnyway
End Function

' ------------------------------------------------------------
' WriteBuildReport - writes a build's report beside the saved copy
' (or, with no copy, to the fallback folder) and returns its path:
' first the problems found, numbered, each with what was found,
' what it means and what to do; then the full log. The Immediate
' window does not survive the close that ends every build, so the
' file is the record.
' ------------------------------------------------------------
Private Function WriteBuildReport(ByVal savedPath As String, ByVal fallbackName As String, _
                                  ByVal firstLine As String, ByVal report As String) As String
    Dim reportPath As String, ff As Integer
    Dim errNum As Long, errDesc As String

    If Len(savedPath) > 0 Then
        reportPath = Left$(savedPath, InStrRev(savedPath, ".") - 1) & "_BuildReport.txt"
    Else
        reportPath = ReportFallbackFolder() & "\" & fallbackName
    End If
    ff = FreeFile
    On Error Resume Next
    Err.Clear
    Open reportPath For Output As #ff
    errNum = Err.Number
    errDesc = Err.description
    If errNum = 0 Then
        Print #ff, firstLine
        Print #ff, ""
        Print #ff, ProblemsForReport()
        Print #ff, "FULL BUILD LOG"
        Print #ff, report
        Close #ff
        errNum = Err.Number
        errDesc = Err.description
    End If
    On Error GoTo 0
    If errNum <> 0 Then
        Debug.Print "WriteBuildReport: " & reportPath & " could not be written - " & errNum & " - " & errDesc
        reportPath = "(report file could not be written)"
    End If
    WriteBuildReport = reportPath
End Function

' The first line of a build's closing box: "<build> complete." when it
' found nothing; otherwise how many problems, and where to read them.
Private Function BuildFinishedText(ByVal buildWord As String) As String
    Dim n As Long
    n = BuildProblemCount()
    If n = 0 Then
        BuildFinishedText = buildWord & " complete."
    Else
        BuildFinishedText = buildWord & " finished with " & _
            modFinance.CountText(n, "problem", "problems") & ". Do not publish this copy." & _
            vbCrLf & vbCrLf & _
            "Read the build report first: it gives each problem with its reason and what to do."
    End If
End Function

' ------------------------------------------------------------
' The build's problem list (mBuildProblems). AddBuildProblem adds
' one: the short line the build's box shows, what was found, what
' it means for the copy, and what to do. Outside a build it only
' prints the line.
' ------------------------------------------------------------
Private Sub AddBuildProblem(ByVal shortLine As String, ByVal foundText As String, _
                            ByVal meansText As String, ByVal toDoText As String)
    Debug.Print "Build problem: " & foundText
    If mBuildProblems Is Nothing Then Exit Sub
    mBuildProblems.Add Array(shortLine, foundText, meansText, toDoText)
End Sub

Private Function BuildProblemCount() As Long
    If mBuildProblems Is Nothing Then
        BuildProblemCount = 0
    Else
        BuildProblemCount = mBuildProblems.count
    End If
End Function

' The problems as the report file starts with them.
Private Function ProblemsForReport() As String
    Dim s As String
    Dim prob As Variant
    Dim k As Long

    If BuildProblemCount() = 0 Then
        ProblemsForReport = "No problems found." & vbCrLf
        Exit Function
    End If
    s = "PROBLEMS FOUND: " & mBuildProblems.count & ". Do not publish this copy." & vbCrLf & vbCrLf
    For k = 1 To mBuildProblems.count
        prob = mBuildProblems(k)
        s = s & k & ". Found: " & prob(1) & vbCrLf & _
            "   Means: " & prob(2) & vbCrLf & _
            "   What to do: " & prob(3) & vbCrLf & vbCrLf
    Next k
    ProblemsForReport = s
End Function

' A table the build empties was not found.
Private Sub AddTableMissing(ByVal tableName As String)
    AddBuildProblem "The table " & tableName & " was not found, so it was not emptied.", _
        "The table " & tableName & " was not found, so it was not emptied.", _
        "If the table was renamed, its rows are still in the copy.", _
        "In your working file, click in the table and give it its name back (Table Design > " & _
        "Table Name), save, and build again. If it was removed on purpose, the list of tables " & _
        "in the build code needs the same change."
End Sub

' Excel's error number and wording as a problem line gives them:
' "error 1004 - Application-defined or object-defined error" (a line
' break in the wording becomes a space; a closing period is dropped).
Private Function ExcelReason(ByVal errNum As Long, ByVal errDesc As String) As String
    Dim wording As String
    wording = Trim$(Replace(Replace(Replace(errDesc, vbCrLf, " "), vbCr, " "), vbLf, " "))
    If Right$(wording, 1) = "." Then wording = Left$(wording, Len(wording) - 1)
    If Len(wording) = 0 Then
        ExcelReason = "error " & errNum
    Else
        ExcelReason = "error " & errNum & " - " & wording
    End If
End Function

' A setting's value as a problem line shows it: TRUE or FALSE, as Excel
' shows a check box's cell; text in quotation marks; anything else as text.
Private Function ValueShown(ByVal v As Variant) As String
    Select Case VarType(v)
        Case vbBoolean
            If v Then ValueShown = "TRUE" Else ValueShown = "FALSE"
        Case vbString
            ValueShown = """" & v & """"
        Case Else
            ValueShown = CStr(v)
    End Select
End Function

' The settings that hold the user's own details: the builds clear each one,
' and the report checks them again. The Social Security payment day ships as
' "Wednesday" (most people's day), so it is not here.
Private Function PersonalSettingNames() As Variant
    PersonalSettingNames = Array("Config_DateOfBirth", "Config_BackupPath", _
                                 "Config_TargetAccount", "Config_TwiceMonthlyDay1", _
                                 "Config_TwiceMonthlyDay2", "Config_LastOpenDate", _
                                 "Config_LastRolloverCutoff")
End Function

Private Function IsPersonalSetting(ByVal rangeName As String) As Boolean
    Dim nm As Variant
    For Each nm In PersonalSettingNames()
        If StrComp(CStr(nm), rangeName, vbTextCompare) = 0 Then
            IsPersonalSetting = True
            Exit Function
        End If
    Next nm
End Function

' ------------------------------------------------------------
' ReportFallbackFolder - where a build report goes when no copy
' was saved: this workbook's folder on this PC, else Windows'
' temporary folder.
' ------------------------------------------------------------
Private Function ReportFallbackFolder() As String
    Dim folder As String
    folder = modBackup.WorkbookLocalFolder()
    If Len(folder) = 0 Then folder = Environ$("TEMP")
    ReportFallbackFolder = folder
End Function

' ============================================================
' SAMPLE DATA ROSTER (all fictional)
' Bank: Example Credit Union / Example National Bank /
'       Example Mortgage Co. / Example Insurance Co.
' Employer: Acme Widget Co.   Payees: Acme Grocery, Corner Cafe,
' Sample Street Bistro, Speedy Fuel Station, Example Power & Light,
' Example Broadband, Sample City Utilities, StreamFlix, Big Box
' Superstore, Old Coffee Shop (archived).
' ============================================================

Private Function VerifyShipReadiness() As String
    ' Shared ship checks - empty help text rows, external workbook
    ' links, the Dev Mode flag and tools block, the sheet lockdown,
    ' and the frequency dropdowns. Used by BuildDistributionCopy and
    ' BuildSampleCopy verification reports. Each problem is also a
    ' build problem, with what it means and what to do; maintainer
    ' tools found showing are hidden here first.
    Dim s As String, i As Long, hCol As Long, nCol As Long
    Dim tblH As ListObject
    Dim sheetLabel As String, toolsReason As String
    Dim problemsBefore As Long
    Dim toolsShown As Boolean

    problemsBefore = BuildProblemCount()
    Set tblH = modFinance.GetTable("tbl_HelpText")
    If Not tblH Is Nothing Then
        hCol = tblH.ListColumns("HelpText").Index
        nCol = tblH.ListColumns("SheetName").Index
        For i = 1 To tblH.ListRows.count
            If Len(Trim$(CStr(modFinance.Nz(tblH.ListRows(i).Range.Cells(1, hCol).Value, "")))) = 0 Then
                sheetLabel = CStr(modFinance.Nz(tblH.ListRows(i).Range.Cells(1, nCol).Value, "(blank)"))
                s = s & "HELP TEXT MISSING: " & sheetLabel & vbCrLf
                AddBuildProblem "The help table's row for " & sheetLabel & " has no text.", _
                    "The help table's row for " & sheetLabel & " has no text.", _
                    "That sheet's help panel would open empty.", _
                    "In your working file, with DEV Mode on, open the sheet data_help and fill in " & _
                    "the row. Save and build again."
            End If
        Next i
    End If
    Dim links As Variant, j As Long
    links = ThisWorkbook.LinkSources(xlExcelLinks)
    If Not IsEmpty(links) Then
        For j = LBound(links) To UBound(links)
            s = s & "EXTERNAL WORKBOOK LINK PRESENT: " & links(j) & vbCrLf
            AddBuildProblem "A formula or a name refers to another workbook.", _
                "A formula or a name refers to another workbook: " & links(j) & ".", _
                "Every user would be asked about updating links when the copy opens, and the " & _
                "copy carries that folder path.", _
                "In your working file, use Data > Workbook Links (Edit Links in older Excel) > " & _
                "Break Link, or find the formula (Ctrl+F for the file's name; Within: Workbook; " & _
                "Look in: Formulas) and correct it. Save and build again."
        Next j
    End If
    Dim devFlag As Boolean, blkDev As Range, devCell As Range
    Set devCell = modFinance.NamedCellOrNothing("Config_DevMode")
    If Not devCell Is Nothing Then devFlag = modFinance.IsYesOrTrue(devCell.Value)
    Set blkDev = modFinance.NamedRangeOrNothing("HA_DevTools")
    If devFlag Then
        s = s & "DEV MODE FLAG IS ON (Config_DevMode)" & vbCrLf
        AddBuildProblem "DEV Mode is still on in the copy.", _
            "DEV Mode is still on in the copy.", _
            "Opened with macros blocked, the copy shows the red DEV MODE line.", _
            "The setting Config_DevMode could not be turned off; its own problem line gives the reason."
    End If
    If blkDev Is Nothing Then
        s = s & "HA_DevTools NAME MISSING (tools block cannot be hidden)" & vbCrLf
        AddBuildProblem "The name HA_DevTools is missing, so the maintainer tools on Help & About " & _
            "could not be hidden.", _
            "The name HA_DevTools is missing, so the maintainer tools on Help & About could not be hidden.", _
            "Users would see the build buttons.", _
            "Define HA_DevTools again on the tools' rows of Help & About (rows 120 to 128 when " & _
            "this was written), save, and build again."
    Else
        ' A block partly shown reads as neither hidden nor shown
        If VarType(blkDev.EntireRow.Hidden) = vbBoolean Then
            toolsShown = Not blkDev.EntireRow.Hidden
        Else
            toolsShown = True
        End If
        If toolsShown Then
            toolsReason = HideDevToolsNow(blkDev)
            If Len(toolsReason) = 0 Then
                s = s & "Ship check: the maintainer tools on Help & About were showing; the build hid them." & vbCrLf
            Else
                s = s & "DEV TOOLS BLOCK IS VISIBLE (HA_DevTools rows): " & toolsReason & vbCrLf
                AddBuildProblem "The maintainer tools on Help & About could not be hidden.", _
                    "The maintainer tools on Help & About could not be hidden: " & toolsReason & ".", _
                    "Users would see the build buttons.", _
                    "Excel's wording says why; most often the sheet has a password (Review > " & _
                    "Unprotect Sheet)."
            End If
        End If
    End If
    If BuildProblemCount() = problemsBefore Then
        s = s & "Ship checks OK: help text complete; no external links; DEV Mode off and tools hidden." & vbCrLf
    End If
    VerifyShipReadiness = s & VerifySheetLockdown() & VerifyFrequencyLists()
End Function

' ------------------------------------------------------------
' HideDevToolsNow - hides the maintainer tools a build found
' showing (the HA_DevTools rows and every shape whose top-left cell
' sits in them) and returns Excel's reason when it refuses, or ""
' when they are hidden.
' ------------------------------------------------------------
Private Function HideDevToolsNow(ByVal blk As Range) As String
    Dim ws As Worksheet, shp As Shape
    Dim firstRow As Long, lastRow As Long, shpRow As Long
    Dim errNum As Long, errDesc As String

    Set ws = blk.Worksheet
    firstRow = blk.row
    lastRow = blk.row + blk.Rows.count - 1
    modFinance.UnprotectSheet ws
    On Error Resume Next
    Err.Clear
    blk.EntireRow.Hidden = True
    If Err.Number <> 0 Then
        errNum = Err.Number
        errDesc = Err.description
    End If
    For Each shp In ws.Shapes
        shpRow = 0
        Err.Clear
        shpRow = shp.TopLeftCell.row
        If shpRow >= firstRow And shpRow <= lastRow Then
            Err.Clear
            shp.visible = False
            If Err.Number <> 0 Then
                If errNum = 0 Then
                    errNum = Err.Number
                    errDesc = Err.description
                End If
            End If
        End If
    Next shp
    On Error GoTo 0
    modFinance.ReprotectSheet ws
    If errNum <> 0 Then
        Debug.Print "HideDevToolsNow: the maintainer tools could not be hidden - " & errNum & " - " & errDesc
        HideDevToolsNow = ExcelReason(errNum, errDesc)
    Else
        HideDevToolsNow = ""
    End If
End Function

' ------------------------------------------------------------
' VerifyFrequencyLists - every entry in the three frequency
' dropdowns (the Frequencies list behind Schedule & Pay Bills, the
' Account Register's Make Recurring frequency, the Loan Wizard's
' payment frequency) must be a frequency the code knows
' (modFinance.FrequencyRule); one it does not know would be posted
' and forecast as Monthly. One report line when all are known.
' ------------------------------------------------------------
Private Function VerifyFrequencyLists() As String
    Dim s As String
    Dim checked As Long, problemsBefore As Long
    Dim lst As Range, cell As Range
    Dim listText As String, entry As String
    Dim parts As Variant
    Dim j As Long, n As Long
    Dim srcNames As Variant, srcLabels As Variant, boxLabels As Variant
    Dim stepKind As String, stepCount As Long, perYear As Double

    problemsBefore = BuildProblemCount()
    Set lst = modFinance.NamedRangeOrNothing("Frequencies")
    If lst Is Nothing Then
        s = s & "NAME MISSING -> Frequencies" & vbCrLf
        AddBuildProblem "The Frequencies list was not checked: the name Frequencies is missing.", _
            "The Frequencies list was not checked: the name Frequencies is missing.", _
            "The build cannot tell whether every frequency in it is one the code knows.", _
            "Define the name again on the list's cells (Formulas > Name Manager > New), save, " & _
            "and build again."
    Else
        For Each cell In lst.Cells
            entry = Trim$(CStr(modFinance.Nz(cell.Value, "")))
            If Len(entry) > 0 Then
                checked = checked + 1
                If Not modFinance.FrequencyRule(entry, stepKind, stepCount, perYear) Then
                    s = s & "FREQUENCY NOT KNOWN TO THE CODE: """ & entry & """ in the Frequencies list" & vbCrLf
                    AddUnknownFrequency "The Frequencies list holds """ & entry & """, which the code does not know."
                End If
            End If
        Next cell
    End If

    srcNames = Array("EntryFrequency", "LW_PaymentFreq")
    srcLabels = Array("Account Register Make Recurring", "Loan Wizard Payment Frequency")
    boxLabels = Array("Account Register's Make Recurring frequency box", "Loan Wizard's Payment Frequency box")
    For n = 0 To 1
        Set cell = modFinance.NamedCellOrNothing(CStr(srcNames(n)))
        If cell Is Nothing Then
            s = s & "NAME MISSING -> " & srcNames(n) & vbCrLf
            AddBuildProblem "The " & boxLabels(n) & " was not checked: the name " & srcNames(n) & " is missing.", _
                "The " & boxLabels(n) & " was not checked: the name " & srcNames(n) & " is missing.", _
                "The build cannot tell whether every frequency in it is one the code knows.", _
                "Define the name again on the box (Formulas > Name Manager > New), save, and build again."
        Else
            listText = ValidationListText(cell)
            If Len(listText) = 0 Then
                s = s & "NO FREQUENCY DROPDOWN: " & srcLabels(n) & vbCrLf
                AddBuildProblem "The " & boxLabels(n) & " has no list.", _
                    "The " & boxLabels(n) & " has no list.", _
                    "Users could type any frequency there.", _
                    "Put its list back (Data > Data Validation > List), save, and build again."
            ElseIf Left$(listText, 1) = "=" Then
                ' A dropdown that reads a named list: the Frequencies list is
                ' checked above; any other source is reported for a look.
                If StrComp(Mid$(listText, 2), "Frequencies", vbTextCompare) <> 0 Then
                    s = s & "FREQUENCY DROPDOWN READS " & listText & ": " & srcLabels(n) & vbCrLf
                    AddBuildProblem "The " & boxLabels(n) & " takes its list from " & listText & _
                        ", not from the Frequencies list.", _
                        "The " & boxLabels(n) & " takes its list from " & listText & _
                        ", not from the Frequencies list.", _
                        "The build did not check its entries.", _
                        "Check that every entry is one of the ten frequencies the code knows, or " & _
                        "point the box at =Frequencies."
                End If
            Else
                parts = Split(listText, ",")
                For j = LBound(parts) To UBound(parts)
                    entry = Trim$(CStr(parts(j)))
                    If Len(entry) > 0 Then
                        checked = checked + 1
                        If Not modFinance.FrequencyRule(entry, stepKind, stepCount, perYear) Then
                            s = s & "FREQUENCY NOT KNOWN TO THE CODE: """ & entry & """ in the " & _
                                srcLabels(n) & " dropdown" & vbCrLf
                            AddUnknownFrequency "The " & boxLabels(n) & " lists """ & entry & _
                                """, which the code does not know."
                        End If
                    End If
                Next j
            End If
        End If
    Next n

    If BuildProblemCount() = problemsBefore Then
        s = "Frequency check OK: all " & checked & _
            " frequency dropdown entries are frequencies the code knows." & vbCrLf
    End If
    VerifyFrequencyLists = s
End Function

' A frequency list or box holds a frequency the code does not know.
Private Sub AddUnknownFrequency(ByVal foundText As String)
    AddBuildProblem foundText, foundText, _
        "A schedule saved with it would be posted and forecast as Monthly.", _
        "Correct it to one of the ten the code knows (Only Once, Weekly, Every Other Week, " & _
        "Twice Monthly, Every Four Weeks, Monthly, Quarterly, Twice Yearly, Yearly, Social " & _
        "Security Monthly) or remove it; a new frequency needs a code change first. Save and " & _
        "build again."
End Sub

' ------------------------------------------------------------
' ValidationListText - the source of a cell's list dropdown (its
' Data Validation Formula1: a typed list, or "=" and a reference),
' or empty when the cell has no list dropdown. A cell with no
' validation at all raises an error on reading its type; that one
' read is trapped.
' ------------------------------------------------------------
Private Function ValidationListText(ByVal cell As Range) As String
    Dim vType As Long

    ValidationListText = ""
    On Error Resume Next
    Err.Clear
    vType = cell.Validation.Type
    If Err.Number <> 0 Then
        Err.Clear
        On Error GoTo 0
        Exit Function
    End If
    On Error GoTo 0
    If vType <> xlValidateList Then Exit Function
    ValidationListText = CStr(cell.Validation.Formula1)
End Function

' ------------------------------------------------------------
' VerifySheetLockdown - a shipped copy opened with macros blocked
' runs no open-time lockdown, so the saved file itself must have
' every data, report and Loan Wizard sheet very hidden, every
' other sheet visible, and the tab structure locked. What is not
' so is put right here first; only what Excel refuses is a build
' problem, with Excel's reason. Returns a line for each sheet put
' right or refused, and the OK line when nothing was refused.
' ------------------------------------------------------------
Private Function VerifySheetLockdown() As String
    Dim structureToDo As String
    Dim ws As Worksheet
    Dim s As String
    Dim hiddenCount As Long, visibleCount As Long, refusedCount As Long
    Dim errNum As Long, errDesc As String
    Dim prevEvents As Boolean, unlocked As Boolean, structureWasLocked As Boolean

    structureWasLocked = ThisWorkbook.ProtectStructure
    structureToDo = "Excel's wording says why; most often the workbook structure has a " & _
        "password (Review > Protect Workbook). Remove it in your working file, save, and build again."
    ' Events stay off while sheets are hidden or shown here: no sheet's
    ' Activate handler may run from a build's check.
    prevEvents = Application.EnableEvents
    Application.EnableEvents = False
    For Each ws In ThisWorkbook.Worksheets
        If IsLockdownTarget(ws) Then
            If ws.visible <> xlSheetVeryHidden Then
                If Not unlocked Then
                    modFinance.UnlockWorkbookStructure
                    unlocked = True
                End If
                On Error Resume Next
                If ThisWorkbook.ActiveSheet Is ws Then ThisWorkbook.Worksheets(modFinance.SH_HELP).Activate
                Err.Clear
                ws.visible = xlSheetVeryHidden
                errNum = Err.Number
                errDesc = Err.description
                On Error GoTo 0
                If errNum = 0 Then
                    s = s & "Sheet check: " & ws.Name & " was showing; the build hid it." & vbCrLf
                Else
                    refusedCount = refusedCount + 1
                    s = s & "SHEET NOT VERY HIDDEN: " & ws.Name & " - error " & errNum & " - " & errDesc & vbCrLf
                    AddBuildProblem "The internal sheet " & ws.Name & " could not be hidden: error " & errNum & ".", _
                        "The internal sheet " & ws.Name & " could not be hidden: " & _
                        ExcelReason(errNum, errDesc) & ".", _
                        "Someone who opens the copy with macros blocked could see or change it.", _
                        structureToDo
                End If
            End If
            If ws.visible = xlSheetVeryHidden Then hiddenCount = hiddenCount + 1
        Else
            If ws.visible <> xlSheetVisible Then
                If Not unlocked Then
                    modFinance.UnlockWorkbookStructure
                    unlocked = True
                End If
                On Error Resume Next
                Err.Clear
                ws.visible = xlSheetVisible
                errNum = Err.Number
                errDesc = Err.description
                On Error GoTo 0
                If errNum = 0 Then
                    s = s & "Sheet check: " & ws.Name & " was hidden; the build showed it." & vbCrLf
                Else
                    refusedCount = refusedCount + 1
                    s = s & "USER SHEET NOT VISIBLE: " & ws.Name & " - error " & errNum & " - " & errDesc & vbCrLf
                    AddBuildProblem "The sheet " & ws.Name & " could not be shown: error " & errNum & ".", _
                        "The sheet " & ws.Name & " could not be shown: " & ExcelReason(errNum, errDesc) & ".", _
                        "Users could not reach it.", _
                        structureToDo
                End If
            End If
            If ws.visible = xlSheetVisible Then visibleCount = visibleCount + 1
        End If
    Next ws
    If Not ThisWorkbook.ProtectStructure Then
        errNum = 0
        errDesc = ""
        On Error Resume Next
        Err.Clear
        ThisWorkbook.Protect Password:="", Structure:=True
        errNum = Err.Number
        errDesc = Err.description
        On Error GoTo 0
        If ThisWorkbook.ProtectStructure Then
            If Not structureWasLocked Then
                s = s & "Sheet check: the tab structure was not locked; the build locked it." & vbCrLf
            End If
        Else
            refusedCount = refusedCount + 1
            s = s & "TAB STRUCTURE NOT LOCKED - error " & errNum & " - " & errDesc & vbCrLf
            AddBuildProblem "The tab structure could not be locked: error " & errNum & ".", _
                "The tab structure could not be locked: " & ExcelReason(errNum, errDesc) & ".", _
                "A user could delete or rename a sheet the code needs.", _
                structureToDo
        End If
    End If
    Application.EnableEvents = prevEvents

    If refusedCount = 0 Then
        s = s & "Sheet check OK: " & hiddenCount & " data, report and Loan Wizard sheets very hidden; " & _
            visibleCount & " user sheets visible; tab structure locked." & vbCrLf
    End If
    VerifySheetLockdown = s
End Function

' ------------------------------------------------------------
' VerifyGridsScrubbed - the grids and report tables that VBA
' paints onto the visible sheets, checked after the build's own
' refresh of them. Any painted NUMBER (an amount, a date) left in
' one of these areas is data this workbook showed and the saved
' copy would carry. Formula cells are native and are skipped; the
' empty-state notices the writers leave are text, so a scrubbed
' area reports zero. The extent of each area is the extent its own
' writer clears. Distribution build only: the sample build expects
' these areas populated.
' ------------------------------------------------------------
Private Function VerifyGridsScrubbed() As String
    Dim s As String
    s = s & CensusArea("Account Manager list", "AM_GridHeader", 1, 120, 13, _
                       "the first cell of the list's heading row")
    s = s & CensusArea("Schedule & Pay Bills list", "TS_GridData", 0, 0, 0, "the list's cells")
    s = s & CensusArea("Debt Reduction list", "DP_GridHeader", 1, 100, 11, _
                       "the first cell of the list's heading row")
    s = s & CensusArea("Net Worth report table", "NW_TableAnchor", 0, 200, 2, "the table's first cell")
    s = s & CensusArea("Tax report table", "TX_TableAnchor", 0, 251, 2, "the table's first cell")
    s = s & CensusArea("Debt Progress report table", "DR_TableAnchor", 0, 101, 8, "the table's first cell")
    s = s & CensusArea("Debt Progress chart data", "DR_ChartDataAnchor", 0, 601, 16, _
                       "the first cell of the chart's data")
    s = s & CensusArea("Debt Progress not-in-plan card", "DR_NotInPlanAnchor", 0, 40, 4, _
                       "the card's first cell")
    s = s & CensusArea("Budgeting Suggest Amount panel", "AB_SuggestAmount", 0, 0, 0, _
                       "the panel's Amount cell")
    s = s & CensusArea("Import Bank Records list", "IP_GridHeader", 1, 250, 12, _
                       "the first cell of the list's heading row")
    If Len(s) = 0 Then
        s = "Grid census OK: no painted data remains in the Account Manager, " & _
            "Schedule & Pay Bills, Debt Reduction and Import Bank Records grids, " & _
            "the Net Worth, Tax and Debt Progress report tables or the Budgeting " & _
            "Suggest Amount panel." & vbCrLf
    End If
    VerifyGridsScrubbed = s
End Function

' ------------------------------------------------------------
' CensusArea - counts painted numbers in one area. The area is
' the named anchor's top-left cell moved down rowOffset rows and
' sized rowCount by colCount; rowCount 0 means the named range
' itself is the area. Returns one report line when data remains,
' one when the name is missing (a skip is never silent), and an
' empty string when the area is clean; each problem is also a
' build problem, naming the first cells or where the name belongs
' (anchorPlace).
' ------------------------------------------------------------
Private Function CensusArea(ByVal areaLabel As String, ByVal anchorName As String, _
                            ByVal rowOffset As Long, ByVal rowCount As Long, _
                            ByVal colCount As Long, ByVal anchorPlace As String) As String
    Dim anchor As Range, area As Range
    Set anchor = modFinance.NamedRangeOrNothing(anchorName)
    If anchor Is Nothing Then
        Debug.Print "CensusArea: " & anchorName & " not defined; " & areaLabel & " not checked."
        CensusArea = "GRID CENSUS SKIPPED: " & areaLabel & " (name " & anchorName & _
                     " not defined)" & vbCrLf
        AddBuildProblem "The " & areaLabel & " was not checked: the name " & anchorName & " is missing.", _
            "The " & areaLabel & " was not checked: the name " & anchorName & " is missing.", _
            "The build cannot tell whether your figures are still there.", _
            "Define the name again on " & anchorPlace & " (Formulas > Name Manager > New), save, " & _
            "and build again."
        Exit Function
    End If
    If rowCount = 0 Then
        Set area = anchor
    Else
        Set area = anchor.Cells(1, 1).Offset(rowOffset, 0).Resize(rowCount, colCount)
    End If

    Dim vals As Variant, fmls As Variant
    vals = area.Value
    fmls = area.Formula

    Dim r As Long, c As Long, found As Long
    Dim firstCells As String, cellsText As String
    If IsArray(vals) Then
        For r = 1 To UBound(vals, 1)
            For c = 1 To UBound(vals, 2)
                If IsPaintedNumber(vals(r, c)) Then
                    If Left$(CStr(fmls(r, c)), 1) <> "=" Then
                        found = found + 1
                        If found <= 3 Then
                            If found > 1 Then firstCells = firstCells & ", "
                            firstCells = firstCells & area.Cells(r, c).Address(False, False)
                        End If
                    End If
                End If
            Next c
        Next r
    ElseIf IsPaintedNumber(vals) Then
        If Left$(CStr(fmls), 1) <> "=" Then
            found = 1
            firstCells = area.Cells(1, 1).Address(False, False)
        End If
    End If

    If found > 0 Then
        If found > 3 Then
            cellsText = "first: " & firstCells
        Else
            cellsText = firstCells
        End If
        CensusArea = "GRID DATA REMAINS: " & areaLabel & " (" & found & _
                     " numeric cell(s); " & cellsText & ")" & vbCrLf
        AddBuildProblem areaLabel & ": " & _
            modFinance.CountText(found, "cell still holds a number.", "cells still hold numbers."), _
            areaLabel & ": " & _
            modFinance.CountText(found, "cell still holds a number", "cells still hold numbers") & _
            " after the build redrew it (" & cellsText & ").", _
            "The copy would show these figures to anyone who opens it, even with macros blocked.", _
            "If a 'step stopped' problem names this sheet, that is the cause. If not, the routine " & _
            "that redraws this list left them behind: a fault in the code, and this line is what " & _
            "to report."
    End If
End Function

' A number or a date; never text, a checkbox value, an error or
' an empty cell.
Private Function IsPaintedNumber(ByVal v As Variant) As Boolean
    Select Case VarType(v)
        Case vbInteger, vbLong, vbSingle, vbDouble, vbCurrency, vbDate, vbDecimal
            IsPaintedNumber = True
        Case Else
            IsPaintedNumber = False
    End Select
End Function

Private Function SampleRow(tbl As ListObject, ParamArray kv() As Variant) As ListRow
    ' Adds a table row and writes header-keyed value pairs.
    Dim r As ListRow, i As Long
    Set r = tbl.ListRows.Add
    For i = LBound(kv) To UBound(kv) - 1 Step 2
        r.Range.Cells(1, tbl.ListColumns(CStr(kv(i))).Index).Value = kv(i + 1)
    Next i
    Set SampleRow = r
End Function

Private Function SampleTxn(tblT As ListObject, ByVal txnDate As Date, _
        ByVal acctID As String, ByVal payee As String, ByVal amt As Double, _
        ByVal txnType As String, ByVal catID As String, ByVal memoTxt As String) As String
    Dim newID As String
    newID = modFinance.GetNextID("tbl_Transactions", "TransID", "TXN-")
    SampleRow tblT, "TransID", newID, "TransDate", txnDate, "AccountID", acctID, _
        "PayeeName", payee, "Amount", amt, "TransType", txnType, _
        "CategoryID", catID, "Memo", memoTxt, "IsReconciled", False, "IsSplitParent", False
    SampleTxn = newID
End Function

Private Sub SampleTransferPair(ByVal txnDate As Date, ByVal fromID As String, ByVal toID As String, _
        ByVal amt As Double, ByVal memoTxt As String, ByVal isCardPayment As Boolean)
    ' A transfer, or a credit card payment, written by the writers Import
    ' Bank Records uses, so the sample's pairs read as the workbook's own
    ' do: the paying account's row names the other account, the other
    ' row reads "<Transfer From: account>", and a card payment's memo
    ' carries "(Credit Card Payment)". A pair that was not written is a
    ' build problem.
    Dim newID As String
    Dim kindText As String
    If isCardPayment Then
        kindText = "card payment"
        newID = modTransactionWriters.WriteCCPayment(fromID, toID, txnDate, amt, memoTxt, False, "")
    Else
        kindText = "transfer"
        newID = modTransactionWriters.WriteTransferPair(fromID, toID, txnDate, amt, memoTxt, "", False, "")
    End If
    If Len(newID) = 0 Then
        AddBuildProblem "A sample " & kindText & " was not written.", _
            "The sample " & kindText & " dated " & modFinance.FormatDateShort(txnDate) & " was not written.", _
            "The sample's balances would be wrong by that entry.", _
            SampleFaultText()
    End If
End Sub

Private Sub SamplePostDue(ByVal scheduleID As String, ByVal dueDate As Date, ByVal kindText As String)
    ' Posts a sample scheduled payment through the routine Post All Due
    ' uses (modScheduler.PostSingleScheduled), so a sample loan or HELOC
    ' payment is written to the register, and its scheduled payment moved
    ' on, exactly as the workbook does it. The payment is dated on the
    ' schedule's Next Due Date, which must be dueDate. Anything but a
    ' full post is a build problem.
    Dim tblS As ListObject
    Dim r As Long
    Dim dueNow As Variant
    Dim whyNot As String
    Dim detail As String

    Set tblS = modFinance.GetTable(modFinance.TBL_SCHEDULED)
    r = 0
    If Not tblS Is Nothing Then r = modFinance.FindTableRow(tblS, "ScheduleID", scheduleID)
    If r = 0 Then
        whyNot = "its scheduled payment was not found"
    Else
        dueNow = tblS.DataBodyRange.Cells(r, tblS.ListColumns("NextDueDate").Index).Value
        If Not IsDate(dueNow) Then
            whyNot = "its scheduled payment has no Next Due Date"
        ElseIf DateDiff("d", CDate(dueNow), dueDate) <> 0 Then
            whyNot = "its scheduled payment was due " & modFinance.FormatDateShort(CDate(dueNow)) & " instead"
        Else
            whyNot = modScheduler.PostSingleScheduled(scheduleID, "")
            If whyNot = "SUCCESS" Then Exit Sub
            whyNot = "the routine that posts a scheduled payment answered " & whyNot
            detail = modScheduler.PostErrorDetail("take")
            If Len(detail) > 0 Then whyNot = whyNot & " (" & detail & ")"
        End If
    End If
    AddBuildProblem "A sample " & kindText & " was not posted.", _
        "The sample " & kindText & " due " & modFinance.FormatDateShort(dueDate) & " was not posted: " & whyNot & ".", _
        "The sample's register, its balances and its scheduled payments would not agree.", _
        SampleFaultText()
End Sub

' What to do about a fault in the sample data the build writes.
Private Function SampleFaultText() As String
    SampleFaultText = "This is a fault in the sample data the build writes (code), and this line " & _
        "is what to report."
End Function

Public Sub BuildSampleCopy()
    ' Builds Summetry_SampleData.xlsm from THIS live workbook:
    ' scrubs in memory (same statements as BuildDistributionCopy -
    ' deliberately duplicated rather than refactoring the proven
    ' scrubber), injects the deterministic fictional dataset with
    ' dates relative to today, rebuilds derived state, verifies,
    ' saves the copy, and closes WITHOUT saving.
    Dim report As String, stepName As String
    Dim sampleFault As String
    Dim errNum As Long, errDesc As String
    If MsgBox("Build the SAMPLE DATA copy from this live workbook?" & vbCrLf & vbCrLf & _
              "This workbook will be scrubbed IN MEMORY, filled with fictional data, " & _
              "saved as a copy, and then closed WITHOUT saving. Your file on disk is untouched.", _
              vbYesNo + vbExclamation + vbDefaultButton2, "Build Sample Copy") <> vbYes Then Exit Sub
    On Error GoTo SampleFail
    Set mBuildProblems = New Collection
    modFinance.BeginBatch

    stepName = "scrub tables"
    Const CLEAR_TABLES As String = _
        "tbl_Accounts,tbl_AcctLoan,tbl_AcctCreditCard,tbl_AcctAsset," & _
        "tbl_Transactions,tbl_ScheduledTrans,tbl_SplitTemplates," & _
        "tbl_NextOnceSplits,tbl_Amortization,tbl_EscrowItems,tbl_Budget," & _
        "tbl_BankReconcil,tbl_ImportProfiles,tbl_AlertState," & _
        "tbl_PayeeArchive,tbl_BudgetArchive,tbl_AccountMonthClose," & _
        "tbl_DebtPlanProjections,tbl_CashFlowForecast"

    Dim tblNames() As String
    tblNames = Split(CLEAR_TABLES, ",")

    Dim t As Long
    For t = LBound(tblNames) To UBound(tblNames)
        Dim tbl As ListObject
        Set tbl = modFinance.GetTable(Trim$(tblNames(t)))
        If tbl Is Nothing Then
            Debug.Print "BuildSampleCopy: table not found, skipped: " & tblNames(t)
            report = report & tblNames(t) & ": NOT FOUND" & vbCrLf
            AddTableMissing Trim$(tblNames(t))
        Else
            Dim keptTemplate As Boolean
            keptTemplate = ClearTableKeepTemplate(tbl)
            report = report & tbl.Name & ": " & tbl.ListRows.count & _
                     " row(s) remain" & IIf(keptTemplate, " (template)", "") & vbCrLf
        End If
    Next t

    stepName = "scrub configs"
    Dim nextTaxDue As Date
    If DateSerial(Year(Date), 4, 15) >= Date Then
        nextTaxDue = DateSerial(Year(Date), 4, 15)
    Else
        nextTaxDue = DateSerial(Year(Date) + 1, 4, 15)
    End If

    ' Alert toggles (all ON in the shipped copy)
    SetNamedValueForce "Config_AlertARM", True
    SetNamedValueForce "Config_AlertBudgetOverspend", True
    SetNamedValueForce "Config_AlertCCLimit", True
    SetNamedValueForce "Config_AlertCashFlow", True
    SetNamedValueForce "Config_AlertDebtIncrease", True
    SetNamedValueForce "Config_AlertHELOCDraw", True
    SetNamedValueForce "Config_AlertHELOCLimit", True
    SetNamedValueForce "Config_AlertInfreqUpcoming", True
    SetNamedValueForce "Config_AlertIntroRate", True
    SetNamedValueForce "Config_AlertReconOverdue", True
    SetNamedValueForce "Config_AlertRollover", True
    SetNamedValueForce "Config_AlertSchedDueToday", True
    SetNamedValueForce "Config_AlertSchedOverdue", True
    SetNamedValueForce "Config_AlertStaleAsset", True
    SetNamedValueForce "Config_AlertTaxDue", True

    ' Alert thresholds (generic shipped defaults)
    SetNamedValueForce "Config_AlertCCLimitDollars", 100
    SetNamedValueForce "Config_AlertHELOCDrawDays", 30
    SetNamedValueForce "Config_AlertHELOCLimitDollars", 1000
    SetNamedValueForce "Config_AlertInfreqUpcomingDays", "Next 30 Days"
    SetNamedValueForce "Config_AlertIntroRateDays", 30
    SetNamedValueForce "Config_AlertStaleAssetMonths", 12
    SetNamedValueForce "Config_AlertTaxDueDate", nextTaxDue

    ' Backups
    SetNamedValueForce "Config_BackupEnabled", True
    SetNamedValueForce "Config_BackupPath", ""
    SetNamedValueForce "Config_BackupRetention", 30

    ' Personal fields (cleared)
    SetNamedValueForce "Config_DateOfBirth", ""
    ' Social Security pays most people on a Wednesday (which one follows
    ' the date of birth, shipped blank), so Wednesday is not personal;
    ' people paid on the 3rd use the Monthly frequency, as Settings says.
    SetNamedValueForce "Config_SSDay", "Wednesday"
    SetNamedValueForce "Config_TwiceMonthlyDay1", ""
    SetNamedValueForce "Config_TwiceMonthlyDay2", ""
    SetNamedValueForce "Config_TargetAccount", ""

    ' Dashboard / Debt Reduction defaults
    SetNamedValueForce "Config_ForecastDays", 30
    SetNamedValueForce "Config_Strategy", "Avalanche"
    SetNamedValueForce "Config_FixedMinimum", 30
    SetNamedValueForce "Config_PercentMinimum", 0.035
    SetNamedValueForce "Config_SpendingStartDate", DateSerial(Year(Date), Month(Date), 1)
    SetNamedValueForce "Config_SpendingEndDate", Date

    ' Session / build stamps
    SetNamedValueForce "Config_DevMode", False
    SetDevToolsVisible False   ' the saved copy must not show the tools block
    ' The first open of the saved copy records its own last-open date.
    SetNamedValueForce "Config_LastOpenDate", ""
    ' A shipped copy has no history, so no rollover cutoff and no record
    ' of IDs issued.
    SetNamedValueForce "Config_LastRolloverCutoff", ""
    SetNamedValueForce "Config_LastIDs", ""
    SetNamedValueForce "AB_Year", Year(Date)
    SetNamedValueForce "Config_AppVersion", modFinance.APP_VERSION

    stepName = "form resets"
    RunBuildStep "modAccountRegister.ClearSearch", report
    RunBuildStep "modAccountRegister.ClearEntryForm", report
    RunBuildStep "modAccountRegister.ClearRegisterDisplayPublic", report
    SetNamedValueForce "AcctRegAccount", "Select Account..."
    RunBuildStep "modScheduler.ClearSchedulerForm", report
    RunBuildStep "modBankReconciliation.ResetWorksheet", report
    RunBuildStep "modImport.ResetImportSheet", report
    RunBuildStep "modCategoryManager.ClearCategoryForm", report
    RunBuildStep "modAccountMgmt.AM_Clear", report
    RunBuildStep "modLoanWizard.LW_ClearAll", report
    ' Rebuild the Budgeting grid from the (now template-only) tbl_Budget
    ' for the AB_Year written above. The sheet's refresh is deliberately
    ' suppressed elsewhere for performance, so without this call the
    ' grid ships with the previous user's static budget amounts.
    ' PopulateBudgetGrid's scroll-reset tail (Application.GoTo on the
    ' Budgeting freeze cell) ACTIVATES Budgeting; capture and reclaim
    ' the active sheet around it so the
    ' first repaint at EndBatch does not land there.
    Dim wsHomeBD As Worksheet
    On Error Resume Next
    Set wsHomeBD = ActiveSheet
    On Error GoTo SampleFail
    modBudget.InvalidateBudgetGridSession   ' skip stale-grid auto-save (leak guard)
    RunBuildStep "modBudget.PopulateBudgetGrid", report
    Application.ScreenUpdating = False    ' defensive re-freeze
    On Error Resume Next
    If Not wsHomeBD Is Nothing Then
        If Not ActiveSheet Is wsHomeBD Then wsHomeBD.Activate
    End If
    On Error GoTo SampleFail

    stepName = "doc properties"
    SetDocProp "Author", "Russell Sullivan"
    SetDocProp "Title", "Summetry (Sample Data)"
    SetDocProp "Last author", ""
    SetDocProp "Company", ""
    SetDocProp "Manager", ""
    SetDocProp "Subject", ""
    SetDocProp "Keywords", ""
    SetDocProp "Comments", ""

    ' ============================================================
    ' INJECT FICTIONAL DATASET (deterministic; dates relative to today)
    ' ============================================================
    stepName = "accounts"
    Dim tA As ListObject, tL As ListObject, tC As ListObject, tAs As ListObject
    Dim tE As ListObject, tS As ListObject, tT As ListObject, tB As ListObject
    Dim tR As ListObject, tP As ListObject, tSp As ListObject
    Set tA = modFinance.GetTable("tbl_Accounts"): Set tL = modFinance.GetTable("tbl_AcctLoan")
    Set tC = modFinance.GetTable("tbl_AcctCreditCard"): Set tAs = modFinance.GetTable("tbl_AcctAsset")
    Set tE = modFinance.GetTable("tbl_EscrowItems"): Set tS = modFinance.GetTable("tbl_ScheduledTrans")
    Set tT = modFinance.GetTable("tbl_Transactions"): Set tB = modFinance.GetTable("tbl_Budget")
    Set tR = modFinance.GetTable("tbl_BankReconcil")
    Set tP = modFinance.GetTable("tbl_PayeeArchive"): Set tSp = modFinance.GetTable("tbl_SplitTemplates")

    Dim m3 As Date
    m3 = DateSerial(Year(Date), Month(Date) - 3, 1)   ' history start

    Dim idCHK As String, idSAV As String, idCC As String, idMTG As String
    Dim idHEL As String, idHOME As String, idCAR As String, idWAL As String, idBRK As String
    idCHK = modFinance.GetNextID("tbl_Accounts", "AccountID", "ACCT-")
    SampleRow tA, "AccountID", idCHK, "AccountName", "Everyday Checking", "AccountType", "Checking", _
        "AccountNumber", "1000012345", "Institution", "Example Credit Union", _
        "OpeningBalance", 2500, "OpeningDate", m3, "IsClosed", False, "IncludeInDebtPlan", False
    idSAV = modFinance.GetNextID("tbl_Accounts", "AccountID", "ACCT-")
    SampleRow tA, "AccountID", idSAV, "AccountName", "Rainy Day Savings", "AccountType", "Savings", _
        "AccountNumber", "2000023456", "Institution", "Example Credit Union", _
        "OpeningBalance", 8000, "OpeningDate", m3, "IsClosed", False, "IncludeInDebtPlan", False
    idCC = modFinance.GetNextID("tbl_Accounts", "AccountID", "ACCT-")
    SampleRow tA, "AccountID", idCC, "AccountName", "Sample Rewards Visa", "AccountType", "Credit Card", _
        "AccountNumber", "4111222233334444", "Institution", "Example National Bank", _
        "OpeningBalance", 350, "OpeningDate", m3, "IsClosed", False, "IncludeInDebtPlan", True
    SampleRow tC, "AccountID", idCC, "CreditLimit", 5000, "InterestRate", 0.2199, _
        "ExpirationDate", DateSerial(Year(Date) + 3, Month(Date) + 1, 0), _
        "IntroRate", 0.0099, "IntroExpirationDate", Date + 45, "MinPaymentFixed", 30, _
        "MinPaymentPercent", 0.035, "NextStatementCloseDate", Date + 4, _
        "AnnualFee", 0, "IsAutoPay", False, "PayFromAccountID", idCHK
    ' The mortgage's records begin the day after payment 33 was due, so
    ' payments 1 to 33 are history, as the Loan Wizard counts them: it
    ' takes a payment due on the Tracking Start Date itself as one that
    ' belongs in the register. The Starting Balance is what the loan owed
    ' after payment 33.
    idMTG = modFinance.GetNextID("tbl_Accounts", "AccountID", "ACCT-")
    SampleRow tA, "AccountID", idMTG, "AccountName", "Sample Home Mortgage", "AccountType", "Loan", _
        "AccountNumber", "7000034567", "Institution", "Example Mortgage Co.", _
        "OpeningBalance", 193186.73, "OpeningDate", m3 + 1, "IsClosed", False, "IncludeInDebtPlan", True
    SampleRow tL, "AccountID", idMTG, "LoanType", "Mortgage", "InterestType", "Fixed", _
        "InterestRate", 0.0625, "OriginalAmount", 200000, "TermMonths", 360, _
        "MonthlyPayment", 1231.43, "StartDate", DateSerial(Year(Date) - 3, Month(Date), 1), _
        "FirstPaymentDate", DateSerial(Year(Date) - 3, Month(Date) + 1, 1), _
        "NextDueDate", DateSerial(Year(Date), Month(Date) + 1, 1), _
        "PaymentsMade", 33, "PayFromAccountID", idCHK, "Frequency", "Monthly", _
        "IsAutoPay", False, "ExtraPaymentAmount", 0, "AmortizationGenerated", False
    idHEL = modFinance.GetNextID("tbl_Accounts", "AccountID", "ACCT-")
    SampleRow tA, "AccountID", idHEL, "AccountName", "Sample Home Equity Line", "AccountType", "Loan", _
        "AccountNumber", "7000045678", "Institution", "Example National Bank", _
        "OpeningBalance", 4500, "OpeningDate", m3, "IsClosed", False, "IncludeInDebtPlan", True
    ' A HELOC's loan row as Account Manager writes one: no rate type.
    SampleRow tL, "AccountID", idHEL, "LoanType", "HELOC", "HELOCPhase", "Draw", _
        "InterestType", "", "InterestRate", 0.085, "CreditLimit", 30000, _
        "DrawPeriodEndDate", Date + 400, "RepaymentTermMonths", 180, _
        "PayFromAccountID", idCHK, "Frequency", "Monthly", "IsAutoPay", False
    idHOME = modFinance.GetNextID("tbl_Accounts", "AccountID", "ACCT-")
    SampleRow tA, "AccountID", idHOME, "AccountName", "Primary Residence", "AccountType", "Asset", _
        "Institution", "", "OpeningBalance", 240000, "OpeningDate", m3, "IsClosed", False
    SampleRow tAs, "AccountID", idHOME, "AssetType", "Real Estate", "PurchasePrice", 240000, _
        "PurchaseDate", DateSerial(Year(Date) - 3, Month(Date), 1), _
        "AssociatedLoanID", idMTG, "AssociatedHELOCID", idHEL, _
        "AssetDescription", "Sample single-family home"
    idCAR = modFinance.GetNextID("tbl_Accounts", "AccountID", "ACCT-")
    SampleRow tA, "AccountID", idCAR, "AccountName", "Sample Vehicle", "AccountType", "Asset", _
        "Institution", "", "OpeningBalance", 15500, "OpeningDate", m3, "IsClosed", False
    SampleRow tAs, "AccountID", idCAR, "AssetType", "Vehicle", "PurchasePrice", 22000, _
        "PurchaseDate", DateSerial(Year(Date) - 2, Month(Date), 15), _
        "AssetDescription", "Sample sedan"
    idWAL = modFinance.GetNextID("tbl_Accounts", "AccountID", "ACCT-")
    SampleRow tA, "AccountID", idWAL, "AccountName", "Cash Wallet", "AccountType", "Cash or Payment Service", _
        "Institution", "", "OpeningBalance", 120, "OpeningDate", m3, "IsClosed", False
    ' An account of type Investment: the common fields only, as Account
    ' Manager saves one (it has no asset details).
    idBRK = modFinance.GetNextID("tbl_Accounts", "AccountID", "ACCT-")
    SampleRow tA, "AccountID", idBRK, "AccountName", "Sample Brokerage", "AccountType", "Investment", _
        "Institution", "Example National Bank", "OpeningBalance", 12000, "OpeningDate", m3, _
        "IsClosed", False, "IncludeInDebtPlan", False, "AccountNumber", "3000056789", _
        "Notes", "Balance-only investment tracking"

    stepName = "escrow items"
    SampleRow tE, "EscrowItemID", modFinance.GetNextID("tbl_EscrowItems", "EscrowItemID", "ESC-"), _
        "AccountID", idMTG, "Description", "County property tax", "CategoryID", "CAT-000091", _
        "MonthlyAmount", 210, "EffectiveDate", m3, "IsActive", True, "SortOrder", 1
    SampleRow tE, "EscrowItemID", modFinance.GetNextID("tbl_EscrowItems", "EscrowItemID", "ESC-"), _
        "AccountID", idMTG, "Description", "Homeowners insurance", "CategoryID", "CAT-000060", _
        "MonthlyAmount", 95, "EffectiveDate", m3, "IsActive", True, "SortOrder", 2

    stepName = "mortgage payment schedule"
    ' The mortgage's payment schedule, with payments 1 to 33 made before
    ' the loan's records begin: the Loan Wizard's own way (the rows are
    ' marked paid on their due dates and the loan's Payments Made is
    ' written). Payments 34 to 36 are posted with the entries below.
    Dim amortOK As Boolean
    Dim paidBefore As Long, postedMTG As Long
    amortOK = modAmortization.GenerateAmortizationSchedule(idMTG, True, lwPaymentsMade:=33)
    report = report & "Amortization generated: " & amortOK & vbCrLf
    If amortOK Then
        Dim rL As Long
        For rL = 1 To tL.ListRows.count
            If tL.ListRows(rL).Range.Cells(1, tL.ListColumns("AccountID").Index).Value = idMTG Then
                tL.ListRows(rL).Range.Cells(1, tL.ListColumns("AmortizationGenerated").Index).Value = True
                tL.ListRows(rL).Range.Cells(1, tL.ListColumns("AmortizationGeneratedDate").Index).Value = Date
                Exit For
            End If
        Next rL
        paidBefore = modAmortization.CountPaidAmortizationRows(idMTG)
        report = report & "Amortization rows paid before the loan's records begin (expect 33): " & _
                 paidBefore & vbCrLf
        If paidBefore <> 33 Then
            AddBuildProblem "The sample mortgage's earlier payments are miscounted.", _
                "The sample mortgage's payment schedule shows " & modFinance.PaymentCountText(paidBefore) & _
                " made before " & _
                "its records begin; it should show 33.", _
                "The sample loan's Starting Balance and its next payment would not agree with its " & _
                "payment schedule.", _
                SampleFaultText()
        End If
        ' The mortgage's Starting Balance is what its schedule owes after
        ' payment 33, so its balance and its next payment agree to the cent.
        Dim tAm As ListObject, rAm As Long
        Dim lastPaidBal As Double
        Set tAm = modFinance.GetTable("tbl_Amortization")
        For rAm = 1 To tAm.ListRows.count
            With tAm.ListRows(rAm).Range
                If .Cells(1, tAm.ListColumns("AccountID").Index).Value = idMTG And _
                   CLng(modFinance.Nz(.Cells(1, tAm.ListColumns("PaymentNumber").Index).Value, 0)) = 33 Then
                    lastPaidBal = CDbl(modFinance.Nz(.Cells(1, tAm.ListColumns("EndingBalance").Index).Value, 0))
                    Exit For
                End If
            End With
        Next rAm
        If lastPaidBal > 0 Then
            For rL = 1 To tA.ListRows.count
                If tA.ListRows(rL).Range.Cells(1, tA.ListColumns("AccountID").Index).Value = idMTG Then
                    tA.ListRows(rL).Range.Cells(1, tA.ListColumns("OpeningBalance").Index).Value = _
                        modFinance.AsMoney(lastPaidBal)
                    Exit For
                End If
            Next rL
            report = report & "Sample mortgage Starting Balance (after payment 33): " & _
                     modFinance.AsMoney(lastPaidBal) & vbCrLf
        Else
            report = report & "Sample mortgage Starting Balance: payment 33 not found; " & _
                     "193186.73 kept." & vbCrLf
            AddBuildProblem "Payment 33 of the sample mortgage was not found.", _
                "Payment 33 was not found in the sample mortgage's payment schedule, so the loan's " & _
                "Starting Balance was left at 193,186.73 without being checked.", _
                "The sample loan's balance may not agree with its payment schedule.", _
                SampleFaultText()
        End If
    End If

    stepName = "schedules"
    ' Written before the entries: the sample's loan and HELOC payments are
    ' posted from their scheduled payments, as the workbook posts them.
    ' Each row's Next Due Date, Frequency and anchor day go in through the
    ' writer the forms use (modFinance.SetScheduleDates).
    Dim schMTG As String, schHEL As String, schRow As ListRow
    Dim nextFirst As Date, next8 As Date, next2 As Date, next25 As Date
    nextFirst = DateSerial(Year(Date), Month(Date) + 1, 1)
    next8 = DateSerial(Year(Date), Month(Date) + IIf(Day(Date) >= 8, 1, 0), 8)
    next2 = DateSerial(Year(Date), Month(Date) + IIf(Day(Date) >= 2, 1, 0), 2)
    next25 = DateSerial(Year(Date), Month(Date) + IIf(Day(Date) >= 25, 1, 0), 25)
    Set schRow = SampleRow(tS, "ScheduleID", modFinance.GetNextScheduleID(), "SourceType", "Income", _
        "PayeeName", "Acme Widget Co.", "AmountType", "Fixed", "Amount", -4200, _
        "AccountID", idCHK, "CategoryID", "CAT-000130", "Memo", "Payroll deposit", _
        "IsActive", True, "IsAutoPay", False, "CreatedDate", Date)
    modFinance.SetScheduleDates schRow.Range, tS, nextFirst, "Monthly", 0
    Set schRow = SampleRow(tS, "ScheduleID", modFinance.GetNextScheduleID(), "SourceType", "Bill", _
        "PayeeName", "Example Power & Light", "AmountType", "Fixed", "Amount", 132.5, _
        "AccountID", idCHK, "CategoryID", "CAT-000102", "Memo", "Electric service", _
        "IsActive", True, "IsAutoPay", False, "CreatedDate", Date)
    modFinance.SetScheduleDates schRow.Range, tS, next8, "Monthly", 0
    Set schRow = SampleRow(tS, "ScheduleID", modFinance.GetNextScheduleID(), "SourceType", "Bill", _
        "PayeeName", "Example Insurance Co.", "AmountType", "Fixed", "Amount", 420, _
        "AccountID", idCHK, "CategoryID", "CAT-000058", "Memo", "Auto insurance premium", _
        "IsActive", True, "IsAutoPay", False, "CreatedDate", Date)
    modFinance.SetScheduleDates schRow.Range, tS, Date + 45, "Twice Yearly", 0
    Set schRow = SampleRow(tS, "ScheduleID", modFinance.GetNextScheduleID(), "SourceType", "Bill", _
        "PayeeName", "Sample County Treasurer", "AmountType", "Fixed", "Amount", 2520, _
        "AccountID", idCHK, "CategoryID", "CAT-000091", "Memo", "Property tax (direct portion)", _
        "IsActive", True, "IsAutoPay", False, "CreatedDate", Date)
    modFinance.SetScheduleDates schRow.Range, tS, Date + 95, "Yearly", 0
    ' A transfer's scheduled item is named for the account it pays into,
    ' as Schedule & Pay Bills names one.
    Set schRow = SampleRow(tS, "ScheduleID", modFinance.GetNextScheduleID(), "SourceType", "Transfer", _
        "PayeeName", "Rainy Day Savings", "AmountType", "Fixed", "Amount", 400, _
        "AccountID", idCHK, "DestinationAccountID", idSAV, "CategoryID", "", "Memo", "Monthly savings", _
        "IsActive", True, "IsAutoPay", False, "CreatedDate", Date)
    modFinance.SetScheduleDates schRow.Range, tS, next2, "Monthly", 0
    ' The card's scheduled payment as it is saved when Account Manager
    ' sets one up (Schedule Monthly Payments): the memo "(Credit Card
    ' Payment)" and the Minimum option. The debt plan's refresh below
    ' gives it the plan's payment, as it does for any card in the plan.
    Set schRow = SampleRow(tS, "ScheduleID", modFinance.GetNextScheduleID(), "SourceType", "Transfer", _
        "PayeeName", "Sample Rewards Visa", "AmountType", "Minimum", "Amount", 150, _
        "AccountID", idCHK, "DestinationAccountID", idCC, "CategoryID", "CAT-000003", _
        "Memo", "(Credit Card Payment)", "IsActive", True, "IsAutoPay", False, _
        "DebtPaymentType", "Credit Card", "LinkedDebtAccountID", idCC, "CreatedDate", Date)
    modFinance.SetScheduleDates schRow.Range, tS, next25, "Monthly", 0
    ' Saving a card's scheduled payment also writes its date as the card's
    ' own Next Due Date; the sample's card gets it the same way.
    modFinance.SyncAccountNextDueDate idCC, "Credit Card", next25
    ' The mortgage's scheduled payment and its lines as the Loan Wizard
    ' writes them: named for the loan, memo "Loan Payment", the principal
    ' line in the loan-principal category. It starts at payment 34, due on
    ' the 1st two months back; posting the sample's payments below moves
    ' it on to the 1st of next month.
    schMTG = modFinance.GetNextScheduleID()
    Set schRow = SampleRow(tS, "ScheduleID", schMTG, "SourceType", "Amortization Schedule", _
        "PayeeName", "Sample Home Mortgage", "Amount", 1536.43, "AccountID", idCHK, _
        "DestinationAccountID", idMTG, "Memo", "Loan Payment", "IsActive", True, "IsAutoPay", False, _
        "DebtPaymentType", "Amortization Schedule", "LinkedDebtAccountID", idMTG, "CreatedDate", Date)
    modFinance.SetScheduleDates schRow.Range, tS, DateSerial(Year(Date), Month(Date) - 2, 1), "Monthly", 0, True
    SampleRow tSp, "TemplateLineID", modFinance.GetNextID("tbl_SplitTemplates", "TemplateLineID", "SPT-"), _
        "ScheduleID", schMTG, "LineType", "Principal", "AmountType", "Calculated", _
        "SourceField", "Amortization", "CategoryID", modFinance.CAT_LOAN_PRINCIPAL, "SortOrder", 10, _
        "IsActive", True, "Description", "Principal", "TargetAccountID", idMTG
    SampleRow tSp, "TemplateLineID", modFinance.GetNextID("tbl_SplitTemplates", "TemplateLineID", "SPT-"), _
        "ScheduleID", schMTG, "LineType", "Interest", "AmountType", "Calculated", _
        "SourceField", "Amortization", "CategoryID", modFinance.CAT_INTEREST_MORTGAGE, "SortOrder", 20, _
        "IsActive", True, "Description", "Interest"
    SampleRow tSp, "TemplateLineID", modFinance.GetNextID("tbl_SplitTemplates", "TemplateLineID", "SPT-"), _
        "ScheduleID", schMTG, "LineType", "Escrow", "AmountType", "Fixed", _
        "SourceField", "Escrow", "FixedAmount", 210, "CategoryID", "CAT-000091", _
        "SortOrder", 30, "IsActive", True, "Description", "County property tax"
    SampleRow tSp, "TemplateLineID", modFinance.GetNextID("tbl_SplitTemplates", "TemplateLineID", "SPT-"), _
        "ScheduleID", schMTG, "LineType", "Escrow", "AmountType", "Fixed", _
        "SourceField", "Escrow", "FixedAmount", 95, "CategoryID", "CAT-000060", _
        "SortOrder", 40, "IsActive", True, "Description", "Homeowners insurance"
    ' The HELOC's interest-only scheduled payment as the Loan Wizard writes
    ' it. It starts on the 15th three months back; posting the sample's
    ' payments below moves it on to its next 15th.
    schHEL = modFinance.GetNextScheduleID()
    Set schRow = SampleRow(tS, "ScheduleID", schHEL, "SourceType", "HELOC", _
        "PayeeName", "Sample Home Equity Line", "AmountType", "HELOC Interest", "Amount", 31.88, _
        "AccountID", idCHK, "CategoryID", modFinance.CAT_INTEREST_HELOC, "Memo", "HELOC Interest Payment", _
        "IsActive", True, "IsAutoPay", False, "LinkedDebtAccountID", idHEL, _
        "DebtPaymentType", "HELOC", "CreatedDate", Date)
    modFinance.SetScheduleDates schRow.Range, tS, DateSerial(Year(Date), Month(Date) - 3, 15), "Monthly", 0

    stepName = "calculation before the entries"
    ' The batch holds calculation on manual, and each sample row's values
    ' went in after its table's formulas were filled in. The formulas are
    ' calculated now, so the posts below read each account as the workbook
    ' does in use (its class, its balance).
    Application.Calculate

    stepName = "transactions"
    Dim mo As Long, base As Date, txDay As Date, parentID As String
    For mo = -3 To 0
        base = DateSerial(Year(Date), Month(Date) + mo, 1)
        If base <= Date Then SampleTxn tT, base, idCHK, "Acme Widget Co.", 4200, "Credit", "CAT-000130", "Payroll deposit"
        ' The mortgage payment due on the 1st, from payment 34 on: the
        ' loan's Starting Balance is what it owed after payment 33.
        If mo >= -2 Then SamplePostDue schMTG, base, "mortgage payment"
        txDay = DateSerial(Year(base), Month(base), 2)
        If txDay <= Date Then SampleTransferPair txDay, idCHK, idSAV, 400, "Monthly savings", False
        txDay = DateSerial(Year(base), Month(base), 8)
        If txDay <= Date Then SampleTxn tT, txDay, idCHK, "Example Power & Light", 132.5, "Charge", "CAT-000102", "Electric service"
        txDay = DateSerial(Year(base), Month(base), 12)
        If txDay <= Date Then SampleTxn tT, txDay, idCHK, "Example Broadband", 79.99, "Charge", "CAT-000018", "Internet service"
        txDay = DateSerial(Year(base), Month(base), 20)
        If txDay <= Date Then SampleTxn tT, txDay, idCHK, "Sample City Utilities", 48#, "Charge", "CAT-000104", "Water and sewer"
        txDay = DateSerial(Year(base), Month(base), 5)
        If txDay <= Date Then SampleTxn tT, txDay, idCC, "StreamFlix", 15.99, "Charge", "CAT-000030", "Streaming subscription"
        Dim g As Long
        For g = 0 To 3
            txDay = DateSerial(Year(base), Month(base), 3 + g * 7)
            If txDay <= Date Then SampleTxn tT, txDay, idCHK, "Acme Grocery", Array(67.5, 82.13, 54.2, 91.08)(g), "Charge", "CAT-000035", "Groceries"
        Next g
        For g = 0 To 2
            txDay = DateSerial(Year(base), Month(base), Array(1, 9, 18)(g))
            If txDay <= Date Then SampleTxn tT, txDay, idCC, Array("Corner Cafe", "Sample Street Bistro", "Corner Cafe")(g), Array(96.4, 42.75, 23.1)(g), "Charge", "CAT-000034", "Dining out"
        Next g
        For g = 0 To 1
            txDay = DateSerial(Year(base), Month(base), 9 + g * 12)
            If txDay <= Date Then SampleTxn tT, txDay, idCHK, "Speedy Fuel Station", Array(41.2, 38.65)(g), "Charge", "CAT-000006", "Gasoline"
        Next g
        ' The HELOC's interest for the month, posted before the debt plan
        ' is refreshed (below), so it is the interest alone.
        txDay = DateSerial(Year(base), Month(base), 15)
        If txDay <= Date Then SamplePostDue schHEL, txDay, "HELOC interest payment"
        txDay = DateSerial(Year(base), Month(base), 25)
        If txDay <= Date Then SampleTransferPair txDay, idCHK, idCC, 150, "", True
    Next mo
    ' one split, one check, one asset value adjustment
    txDay = DateSerial(Year(Date), Month(Date) - 1, 10)
    parentID = modFinance.GetNextID("tbl_Transactions", "TransID", "TXN-")
    SampleRow tT, "TransID", parentID, "TransDate", txDay, "AccountID", idCHK, _
        "PayeeName", "Big Box Superstore", "Amount", 0, "TransType", "Charge", _
        "IsSplitParent", True, "SplitTotal", 156.8, "IsReconciled", False, "Memo", "Split purchase"
    SampleRow tT, "TransID", modFinance.GetNextID("tbl_Transactions", "TransID", "TXN-"), _
        "ParentTransID", parentID, "TransDate", txDay, "AccountID", idCHK, _
        "PayeeName", "Big Box Superstore", "Amount", 98.3, "TransType", "Charge", _
        "CategoryID", "CAT-000035", "IsSplitParent", False, "IsReconciled", False, "Memo", "Groceries portion"
    SampleRow tT, "TransID", modFinance.GetNextID("tbl_Transactions", "TransID", "TXN-"), _
        "ParentTransID", parentID, "TransDate", txDay, "AccountID", idCHK, _
        "PayeeName", "Big Box Superstore", "Amount", 58.5, "TransType", "Charge", _
        "CategoryID", "CAT-000054", "IsSplitParent", False, "IsReconciled", False, "Memo", "Household portion"
    txDay = DateSerial(Year(Date), Month(Date) - 2, 14)
    Dim chkID As String
    chkID = SampleTxn(tT, txDay, idCHK, "Sample City Utilities", 65#, "Charge", "CAT-000104", "Quarterly recycle fee")
    Dim i2 As Long
    For i2 = 1 To tT.ListRows.count
        If tT.ListRows(i2).Range.Cells(1, tT.ListColumns("TransID").Index).Value = chkID Then
            ' A check number is stored as text, as the register stores one.
            ' The cell is given the column's Text format first, so the
            ' value stays text whatever format the new row took.
            With tT.ListRows(i2).Range.Cells(1, tT.ListColumns("CheckNumber").Index)
                .NumberFormat = "@"
                .Value = "1041"
            End With
            Exit For
        End If
    Next i2
    SampleTxn tT, DateSerial(Year(Date), Month(Date) - 2, 1), idHOME, "Account Adjustment", 20000, "Credit", "CAT-000105", "Estimated appreciation"
    SampleTxn tT, Date - 45, idCAR, "Account Adjustment", 250, "Charge", "CAT-000004", "Estimated depreciation"
    SampleTxn tT, Date - 30, idBRK, "Account Adjustment", 350, "Credit", "CAT-000105", "Market gain"

    stepName = "reconciliation"
    Dim stmtDate As Date, stmtBal As Double, r3 As Long
    Dim txnTypeStr As String, sgnAmt As Double
    Dim reconAccts As Variant, reconOpens As Variant, reconLiab As Variant, ra As Long
    reconAccts = Array(idCHK, idSAV, idCC)
    reconOpens = Array(2500, 8000, 350)
    reconLiab = Array(False, False, True)
    stmtDate = DateSerial(Year(Date), Month(Date), 1) - 1
    For ra = 0 To 2
        stmtBal = CDbl(reconOpens(ra))
        For r3 = 1 To tT.ListRows.count
            With tT.ListRows(r3).Range
                If .Cells(1, tT.ListColumns("AccountID").Index).Value = reconAccts(ra) And _
                   .Cells(1, tT.ListColumns("TransDate").Index).Value <= stmtDate And _
                   Len(CStr(modFinance.Nz(.Cells(1, tT.ListColumns("TransID").Index).Value, ""))) > 0 Then
                    txnTypeStr = CStr(.Cells(1, tT.ListColumns("TransType").Index).Value)
                    If Not modFinance.IsYesOrTrue(.Cells(1, tT.ListColumns("IsSplitParent").Index).Value) Then
                        If CBool(reconLiab(ra)) Then
                            ' Liability: charges grow the debt, payments shrink it
                            sgnAmt = IIf(txnTypeStr = "Charge" Or txnTypeStr = "TransferOut", 1#, -1#)
                        Else
                            sgnAmt = IIf(txnTypeStr = "Credit" Or txnTypeStr = "TransferIn", 1#, -1#)
                        End If
                        stmtBal = stmtBal + sgnAmt * CDbl(modFinance.Nz(.Cells(1, tT.ListColumns("Amount").Index).Value, 0))
                    End If
                    .Cells(1, tT.ListColumns("IsReconciled").Index).Value = True
                    .Cells(1, tT.ListColumns("ReconciledDate").Index).Value = stmtDate
                End If
            End With
        Next r3
        SampleRow tR, "ReconcilID", modFinance.GetNextID("tbl_BankReconcil", "ReconcilID", "REC-"), _
            "AccountID", CStr(reconAccts(ra)), "StatementDate", stmtDate, _
            "StatementBalance", modFinance.AsMoney(stmtBal), "PreviousBalance", CDbl(reconOpens(ra)), _
            "InterestCharged", 0, "FeesCharged", 0, "OtherCreditsAmount", 0, _
            "IsCompleted", True, "CompletedDate", stmtDate
    Next ra

    stepName = "budget"
    Dim cats As Variant, amts As Variant, cb As Long, mb As Long
    ' Last entry is INCOME (Net Pay): a budget surplus must exist or
    ' CalculateMonthlyDebtBudget floors at zero and the Debt Reduction
    ' plan is inoperable (GetBudgetSurplus = income - expenses).
    cats = Array("CAT-000035", "CAT-000034", "CAT-000006", "CAT-000102", "CAT-000018", "CAT-000104", "CAT-000030", "CAT-000058", "CAT-000130")
    amts = Array(350, 80, 120, 140, 80, 50, 20, 70, 4200)
    ' This year and next: a sample opened in January still has a budget.
    Dim yb As Long
    For yb = Year(Date) To Year(Date) + 1
        For cb = 0 To UBound(cats)
            For mb = 1 To 12
                SampleRow tB, "BudgetID", modFinance.GetNextID("tbl_Budget", "BudgetID", "BDG-"), _
                    "CategoryID", cats(cb), "BudgetYear", yb, "BudgetMonth", mb, _
                    "BudgetAmount", amts(cb), "IsActive", True
            Next mb
        Next cb
    Next yb

    ' The sample ships with no saved import mapping: a mapping is saved by
    ' its user, for a file of the user's bank.
    stepName = "payee archive"
    SampleRow tP, "PayeeName", "Old Coffee Shop", "ArchivedDate", Date - 45

    stepName = "calculation"
    ' The same for the entries, the reconciliations and the budget just
    ' written: every formula is calculated now, so the debt plan, the
    ' lists, the reports and the reminders drawn below read the sample's
    ' own balances.
    Application.Calculate

    stepName = "derived rebuilds"
    ' Neutralize the grid auto-save guard again: the visible grid still
    ' holds the ZERO state from the scrub-phase populate; saving it now
    ' would erase the sample budget rows just written (zero erases prior).
    modBudget.InvalidateBudgetGridSession
    modBudget.PopulateBudgetGrid
    ' Silent worker (the one the open runs). RebuildPeriodCloseHistory,
    ' the Refresh Chart button, ends with a message box; against a
    ' just-scrubbed empty table this recalculation adds every row.
    modPeriodClose.RefreshPeriodCloseTable
    ' Populate the debt plan (grid + tbl_DebtPlanProjections + schedule
    ' DebtPaymentAmount) so GetDebtPlanPayment returns real figures at
    ' first open, before the user visits Debt Reduction. RefreshDebtPlan
    ' is silent on the happy path (its only MsgBox is the error handler).
    RunBuildStep "modDebtPlan.RefreshDebtPlan", report
    ' RefreshDebtPlan restores events and screen updating on its way
    ' out; both are re-frozen because the batch is still open.
    Application.ScreenUpdating = False
    Application.EnableEvents = False

    stepName = "visible grids and reports"
    ' The grids and report tables that VBA paints onto the visible
    ' sheets still show this workbook's own data; each is rewritten
    ' from the sample tables so a copy opened with macros blocked shows
    ' sample data on every tab. The report filters go to their shipped
    ' values first, so the report tables are built from them.
    RunBuildStep "modFinance.PopulateReportDefaults", report, True
    RunBuildStep "modAccountMgmt.AM_RefreshGrid", report
    RunBuildStep "modScheduler.RefreshSchedulerGrid", report
    RunBuildStep "modReports.BuildNetWorthReport", report, True
    RunBuildStep "modReports.BuildTaxTransReport", report, True
    RunBuildStep "modReports.BuildDebtProgressReport", report, True
    RunBuildStep "modReports.BuildDebtNotInPlanCard", report, True

    stepName = "session rebuild"
    ' Run inside the batch (Workbook_Open-proven context) so no
    ' interactive flows or partial repaints occur; land on Help &
    ' About BEFORE EndBatch so the single repaint shows the final
    ' state.
    RunBuildStep "modAlerts.RefreshDashboardAlerts", report
    RunBuildStep "modView.PrepareViewForShip", report
    On Error Resume Next
    ' Re-hide the internal sheets (Dev Mode showed them for the build):
    ' a copy opened with macros blocked runs no open-time lockdown. The
    ' sheet check below puts right anything this leaves showing.
    EnforceSheetLockdown
    With ThisWorkbook.Worksheets(modFinance.SH_HELP)
        .Activate
        ActiveWindow.ScrollRow = 1
        ActiveWindow.ScrollColumn = 1
        .Range("A1").Select
    End With
    On Error GoTo SampleFail
    modFinance.EndBatch True
    ' The four reports that spill size their print areas when Excel says
    ' their sheet was recalculated, and the two calculations above ran
    ' with events off. The print areas are sized here, from the final data.
    modReports.RefreshSpillPrintAreas

    stepName = "verification"
    report = report & "Rows - Accounts: " & tA.ListRows.count & ", Trans: " & tT.ListRows.count & _
             ", Sched: " & tS.ListRows.count & ", Budget: " & tB.ListRows.count & vbCrLf
    Dim badAuto As Long, badDue As Long, r4 As Long
    For r4 = 1 To tS.ListRows.count
        With tS.ListRows(r4).Range
            If Len(CStr(modFinance.Nz(.Cells(1, tS.ListColumns("ScheduleID").Index).Value, ""))) > 0 Then
                If modFinance.IsYesOrTrue(.Cells(1, tS.ListColumns("IsAutoPay").Index).Value) Then badAuto = badAuto + 1
                If CDbl(modFinance.Nz(.Cells(1, tS.ListColumns("NextDueDate").Index).Value, 0)) < CDbl(Date) Then badDue = badDue + 1
            End If
        End With
    Next r4
    report = report & "AutoPay schedules (expect 0): " & badAuto & vbCrLf & _
             "Overdue schedules at build (expect 0): " & badDue & vbCrLf
    If amortOK Then
        postedMTG = modAmortization.CountPaidAmortizationRows(idMTG) - paidBefore
        report = report & "Sample mortgage payments posted (expect 3): " & postedMTG & vbCrLf
    End If
    sampleFault = SampleFaultText()
    If badAuto > 0 Then
        AddBuildProblem modFinance.CountText(badAuto, "sample schedule has", "sample schedules have") & _
            " AutoPay When Due on.", _
            modFinance.CountText(badAuto, "sample schedule has", "sample schedules have") & _
            " AutoPay When Due on.", _
            "The sample file would post entries by itself the first time a tester opens it.", _
            sampleFault
    End If
    If badDue > 0 Then
        AddBuildProblem modFinance.CountText(badDue, "sample schedule is", "sample schedules are") & _
            " due before today.", _
            modFinance.CountText(badDue, "sample schedule is", "sample schedules are") & _
            " due before today.", _
            "A tester's first look at the sample would show an overdue reminder.", _
            sampleFault
    End If
    If Not amortOK Then
        AddBuildProblem "The sample mortgage's payment schedule was not made.", _
            "The sample mortgage's payment schedule was not made.", _
            "The sample loan would have no payments to post and no Amortization report.", _
            sampleFault
    ElseIf postedMTG <> 3 Then
        ' A post answers that it succeeded even when the payment could not
        ' be marked paid in the loan's schedule, so the count is checked.
        AddBuildProblem "The sample mortgage's posted payments are miscounted.", _
            "The sample mortgage's payment schedule shows " & modFinance.PaymentCountText(postedMTG) & _
            " posted by the " & _
            "build; it should show 3.", _
            "A sample mortgage payment may be in the register twice, or not marked paid in the " & _
            "loan's payment schedule.", _
            sampleFault
    End If
    report = report & VerifyPersonalConfigsBlank()
    report = report & VerifyShipReadiness()

    stepName = "save copy"
    ' A build that found problems first asks whether to save the copy at
    ' all, and then offers a name that marks it as not for release.
    Dim savedPath As String, copyName As String
    copyName = "Summetry_SampleData.xlsm"
    If BuildProblemCount() > 0 Then
        If SaveCopyAnyway("Build Sample Copy") Then
            copyName = "Summetry_SampleData_NotForRelease.xlsm"
        Else
            copyName = ""
        End If
    End If
    If Len(copyName) > 0 Then savedPath = SaveBuildCopy(copyName, "Build Sample Copy", report)
    ' Persist the report to a file: the Immediate window dies with the
    ' workbook close below, so it can never be read after this Sub.
    Dim reportPath As String
    reportPath = WriteBuildReport(savedPath, "SampleBuild_Report.txt", _
                                  "BuildSampleCopy report " & Now, report)
    MsgBox BuildFinishedText("Sample data build") & vbCrLf & vbCrLf & _
           IIf(Len(savedPath) > 0, "Saved to:" & vbCrLf & savedPath, _
               "NO COPY WAS SAVED (dialog canceled or save failed).") & _
           vbCrLf & vbCrLf & _
           "Full build report written to:" & vbCrLf & reportPath & _
           vbCrLf & vbCrLf & _
           "Do NOT include the report file in release bundles." & _
           vbCrLf & vbCrLf & _
           "This workbook will now close WITHOUT saving, leaving your " & _
           "personal file on disk unchanged.", _
           IIf(BuildProblemCount() > 0, vbExclamation, vbInformation), "Build Sample Copy"
    BuildIsClosing True
    Application.EnableEvents = True
    ThisWorkbook.Close SaveChanges:=False
    Exit Sub

SampleFail:
    errNum = Err.Number: errDesc = Err.description
    On Error Resume Next
    Set mBuildProblems = Nothing
    modFinance.ResetBatchState
    Debug.Print "BuildSampleCopy error at " & stepName & ": " & errNum & " - " & errDesc
    MsgBox "The sample build failed at step: " & stepName & vbCrLf & errNum & " - " & errDesc & vbCrLf & vbCrLf & _
           "IMPORTANT: this open copy holds scrubbed/sample state. Close it " & _
           "WITHOUT saving to protect your file on disk.", _
           vbCritical, "Build Sample Copy"
End Sub

Public Sub CalcColumnAudit()
    ' Verifies calculated-column REGISTRATION for every expected
    ' formula column.  For each table in the spec it
    ' adds a temporary probe row, checks that every expected column
    ' auto-filled a formula, and deletes the probe row - the table is
    ' left exactly as found.  It also counts STATIC cells inside the
    ' expected formula columns of the existing rows (the precursor
    ' state to silent deregistration).  Data-driven: each spec entry
    ' is a table name followed by its expected formula columns.  A
    ' column missing from a table is reported as spec drift.  Safe
    ' to run at any time; the dialog carries verdicts, the Immediate
    ' window carries the per-column detail.
    Dim spec As Variant
    Dim errNum As Long
    Dim errDesc As String
    spec = Array( _
        Array("tbl_Accounts", "AccountClass", "CurrentBalance"), _
        Array("tbl_AcctAsset", "Equity"), _
        Array("tbl_AcctCreditCard", "CreditAvailable", "EffectiveMinFixed", _
              "EffectiveMinPercent", "MinAmountDue", "EffectiveRate"), _
        Array("tbl_AcctLoan", "CreditAvailable", "TotalEscrowMonthly"), _
        Array("tbl_Transactions", "MonthStart", "SignedAmount"), _
        Array("tbl_ScheduledTrans", "EffectiveAmount"), _
        Array("tbl_EscrowItems", "CalcMonthly"))

    Dim detail As String, summary As String
    Dim failList As String, staticList As String, missing As String
    Dim tablesAudited As Long, colsPass As Long, colsFail As Long
    Dim tbl As ListObject
    Dim probeRow As ListRow
    Dim wsProtected As Boolean

    On Error GoTo CleanFail
    modFinance.BeginBatch

    detail = "Calculated-column registration probe:" & vbCrLf

    Dim entry As Variant
    Dim k As Long, c As Long, r As Long
    Dim colIdx As Long, statics As Long
    For k = LBound(spec) To UBound(spec)
        entry = spec(k)
        Set tbl = RSA_FindTable(CStr(entry(0)))
        If tbl Is Nothing Then
            missing = missing & "  " & CStr(entry(0)) & vbCrLf
        Else
            tablesAudited = tablesAudited + 1
            detail = detail & tbl.Name & vbCrLf

            ' Static-cell scan of the existing rows
            For c = LBound(entry) + 1 To UBound(entry)
                colIdx = CCA_ColIndex(tbl, CStr(entry(c)))
                If colIdx > 0 And tbl.ListRows.count > 0 Then
                    statics = 0
                    For r = 1 To tbl.ListRows.count
                        If Not tbl.DataBodyRange.Cells(r, colIdx).HasFormula Then statics = statics + 1
                    Next r
                    If statics > 0 Then
                        staticList = staticList & "  " & tbl.Name & "[" & CStr(entry(c)) & "]: " & _
                                     statics & " static cell(s)" & vbCrLf
                    End If
                End If
            Next c

            ' Probe row: does each expected column auto-fill?
            wsProtected = tbl.Parent.ProtectContents
            If wsProtected Then modFinance.UnprotectSheet tbl.Parent
            Set probeRow = tbl.ListRows.Add
            For c = LBound(entry) + 1 To UBound(entry)
                colIdx = CCA_ColIndex(tbl, CStr(entry(c)))
                If colIdx = 0 Then
                    colsFail = colsFail + 1
                    failList = failList & "  " & tbl.Name & "[" & CStr(entry(c)) & "]: COLUMN NOT FOUND (spec drift)" & vbCrLf
                    detail = detail & "  [" & CStr(entry(c)) & "] COLUMN NOT FOUND" & vbCrLf
                ElseIf probeRow.Range.Cells(1, colIdx).HasFormula Then
                    colsPass = colsPass + 1
                    detail = detail & "  [" & CStr(entry(c)) & "] PASS - auto-filled" & vbCrLf
                Else
                    colsFail = colsFail + 1
                    failList = failList & "  " & tbl.Name & "[" & CStr(entry(c)) & "]" & vbCrLf
                    detail = detail & "  [" & CStr(entry(c)) & "] FAIL - not registered" & vbCrLf
                End If
            Next c
            probeRow.Delete
            Set probeRow = Nothing
            If wsProtected Then modFinance.ReprotectSheet tbl.Parent
        End If
    Next k

    modFinance.EndBatch

    summary = "Tables audited: " & tablesAudited & vbCrLf & _
              "Columns registered (PASS): " & colsPass & vbCrLf & _
              "Columns NOT registered (FAIL): " & colsFail & vbCrLf & vbCrLf
    If colsFail > 0 Then
        summary = summary & "Re-commit these columns (F2, Enter, accept the overwrite prompt):" & vbCrLf & failList & vbCrLf
    End If
    If staticList <> "" Then
        summary = summary & "Static cells inside expected formula columns:" & vbCrLf & staticList & vbCrLf
    End If
    If missing <> "" Then
        summary = summary & "Tables not found (skipped):" & vbCrLf & missing & vbCrLf
    End If
    summary = summary & "Per-column detail is in the VBE Immediate window (Ctrl+G)."

    Debug.Print "===== Calc-Column Audit " & Format(Now, "yyyy-mm-dd hh:nn") & " ====="
    Debug.Print detail
    Debug.Print summary
    MsgBox summary, IIf(colsFail > 0 Or staticList <> "", vbExclamation, vbInformation), "Calculated-Column Audit"
    Exit Sub

CleanFail:
    errNum = Err.Number
    errDesc = Err.description
    On Error Resume Next
    If Not probeRow Is Nothing Then probeRow.Delete
    If Not tbl Is Nothing Then
        If wsProtected Then modFinance.ReprotectSheet tbl.Parent
    End If
    modFinance.EndBatch
    Debug.Print "CalcColumnAudit error: " & errNum & " - " & errDesc
    MsgBox "Audit stopped by an unexpected error (" & modFinance.ErrorDetail(errNum, errDesc) & ")." & _
           vbCrLf & "Any probe row was removed. Safe to re-run.", vbExclamation, "Calculated-Column Audit"
End Sub

Private Function CCA_ColIndex(ByVal tbl As ListObject, ByVal colName As String) As Long
    ' Returns the ListColumn index for a column name, or 0 when the
    ' column does not exist (no error raised).
    Dim lc As ListColumn
    CCA_ColIndex = 0
    For Each lc In tbl.ListColumns
        If StrComp(lc.Name, colName, vbTextCompare) = 0 Then
            CCA_ColIndex = lc.Index
            Exit Function
        End If
    Next lc
End Function

' ============================================================
' RepairSubCentAmounts  (one-time data repair; idempotent -
' safe to re-run any time; a clean workbook reports all zeros)
' Self-verifies after repairing:
'   1. Zero sub-cent values remain.
'   2. Every linked transfer pair still matches to the cent.
' ============================================================
Public Sub RepairSubCentAmounts()
    ' Rounds every stored currency value to whole cents across the
    ' FULL currency-column census.  Data-driven: each spec
    ' entry is a table name followed by its currency columns.
    ' Non-numeric cells (e.g. the blank "no limit change" convention
    ' in the bank reconciliation credit-limit column) are skipped by
    ' the numeric guard inside RSA_RoundColumn.  Safe to re-run.
    '
    ' OWNERSHIP RULE: the spec lists VALUE-OWNED columns
    ' only.  Formula-owned columns are excluded by ownership - the
    ' formula computes, nothing repairs it (excluded: accounts
    ' CurrentBalance, credit-card MinAmountDue, loan
    ' TotalEscrowMonthly).
    ' The register balance is the single source of asset value.
    ' RSA_RoundColumn also skips formula CELLS outright, so a future
    ' spec mistake cannot stomp a formula. The spec is RSA_MoneySpec,
    ' which Check and Repair Data's list of unreadable amounts reads too.
    Dim spec As Variant
    spec = RSA_MoneySpec()

    Dim detail As String
    Dim summary As String
    Dim totalFixed As Long
    Dim leftover As Long
    Dim mismatches As String
    Dim missing As String

    On Error GoTo CleanFail
    modFinance.BeginBatch

    totalFixed = 0
    leftover = 0
    detail = "Repaired values (stored sub-cent -> whole cents):" & vbCrLf

    Dim entry As Variant, tbl As ListObject
    Dim k As Long, c As Long
    For k = LBound(spec) To UBound(spec)
        entry = spec(k)
        Set tbl = RSA_FindTable(CStr(entry(0)))
        If tbl Is Nothing Then
            missing = missing & "  " & CStr(entry(0)) & vbCrLf
        Else
            For c = LBound(entry) + 1 To UBound(entry)
                detail = detail & RSA_RoundColumn(tbl, CStr(entry(c)), totalFixed)
            Next c
            For c = LBound(entry) + 1 To UBound(entry)
                leftover = leftover + RSA_CountSubCent(tbl, CStr(entry(c)))
            Next c
        End If
    Next k

    Dim tblTx As ListObject
    Set tblTx = RSA_FindTable("tbl_Transactions")
    If tblTx Is Nothing Then
        mismatches = "tbl_Transactions not found"
    Else
        mismatches = RSA_CheckPairEquality(tblTx)
    End If

    modFinance.EndBatch

    ' MsgBox prompts truncate near 1024 characters, so the dialog
    ' carries ONLY the verdicts and
    ' totals; the per-column detail goes to the Immediate window.
    summary = "Total values repaired: " & totalFixed & vbCrLf & vbCrLf
    If missing <> "" Then
        summary = summary & "Tables not found (skipped):" & vbCrLf & missing & vbCrLf
    End If
    If leftover = 0 Then
        summary = summary & "Verification 1: PASS - no sub-cent values remain." & vbCrLf
    Else
        summary = summary & "Verification 1: FAIL - " & leftover & _
                  " sub-cent value(s) remain." & vbCrLf
    End If
    If mismatches = "" Then
        summary = summary & "Verification 2: PASS - all linked transfer pairs match."
    Else
        summary = summary & "Verification 2: FAIL - pair mismatch at: " & mismatches
    End If
    summary = summary & vbCrLf & vbCrLf & _
              "Per-column detail is in the VBE Immediate window (Ctrl+G)."

    Debug.Print "===== Repair Sub-Cent Amounts " & Format(Now, "yyyy-mm-dd hh:nn") & " ====="
    Debug.Print detail
    Debug.Print summary

    MsgBox summary, vbInformation, "Repair Sub-Cent Amounts"
    Exit Sub

CleanFail:
    Dim errNum As Long, errDesc As String
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "RepairSubCentAmounts error: " & errNum & " - " & errDesc
    modFinance.EndBatch
    MsgBox "Repair stopped by an unexpected error (" & modFinance.ErrorDetail(errNum, errDesc) & ")." & _
           vbCrLf & "Re-run after resolving; the routine is safe to re-run.", _
           vbExclamation, "Repair Sub-Cent Amounts"
End Sub

' The full currency-column census of value-owned amount columns: each
' entry is a table name followed by its currency columns.
Private Function RSA_MoneySpec() As Variant
    RSA_MoneySpec = Array( _
        Array("tbl_Transactions", "Amount", "SplitTotal"), _
        Array("tbl_ScheduledTrans", "Amount", "DebtPaymentAmount", "NextOnceAmount", _
              "LastPostedAmount"), _
        Array("tbl_Amortization", "BeginningBalance", "ScheduledPayment", "Principal", _
              "Interest", "ExtraPrincipal", "EndingBalance", "CumulativeInterest", _
              "PaidAmount"), _
        Array("tbl_Accounts", "OpeningBalance"), _
        Array("tbl_AcctAsset", "PurchasePrice"), _
        Array("tbl_AcctCreditCard", "CreditLimit", "MinPaymentFixed", _
              "AnnualFee", "AutoPayFixedAmount"), _
        Array("tbl_AcctLoan", "OriginalAmount", "MonthlyPayment", "CreditLimit", _
              "ExtraPaymentAmount", "BalloonStated"), _
        Array("tbl_SplitTemplates", "FixedAmount"), _
        Array("tbl_NextOnceSplits", "FixedAmount"), _
        Array("tbl_EscrowItems", "MonthlyAmount", "AnnualAmount"), _
        Array("tbl_Budget", "BudgetAmount"), _
        Array("tbl_BudgetArchive", "BudgetAmount", "ActualAmount"), _
        Array("tbl_DebtPlanProjections", "BeginningBalance", "Payment", "Principal", _
              "Interest", "EndingBalance"), _
        Array("tbl_BankReconcil", "StatementBalance", "PreviousBalance", _
              "InterestCharged", "FeesCharged", "OtherCreditsAmount", "NewCreditLimit"), _
        Array("tbl_CashFlowForecast", "ScheduledAmount", "ProjectedBalance"), _
        Array("tbl_AccountMonthClose", "ClosingBalance"))
End Function

Private Function RSA_FindTable(ByVal tableName As String) As ListObject
    Dim ws As Worksheet
    Dim lo As ListObject
    For Each ws In ThisWorkbook.Worksheets
        For Each lo In ws.ListObjects
            If lo.Name = tableName Then
                Set RSA_FindTable = lo
                Exit Function
            End If
        Next lo
    Next ws
End Function

Private Function RSA_IsMoneyValue(ByVal v As Variant) As Boolean
    ' True only for the numeric types a stored amount can be. Excludes
    ' Empty, strings, booleans, and dates so no cell type is coerced.
    Select Case VarType(v)
        Case vbDouble, vbSingle, vbCurrency
            RSA_IsMoneyValue = True
        Case Else
            RSA_IsMoneyValue = False
    End Select
End Function

Private Function RSA_RoundColumn(ByVal tbl As ListObject, _
                                 ByVal colName As String, _
                                 ByRef totalFixed As Long) As String
    Dim r As Long
    Dim cIdx As Long
    Dim fixed As Long
    Dim v As Variant

    On Error Resume Next
    cIdx = tbl.ListColumns(colName).Index
    On Error GoTo 0
    If cIdx = 0 Then
        RSA_RoundColumn = "  " & tbl.Name & "[" & colName & "]: column not found" & vbCrLf
        Exit Function
    End If
    If tbl.ListRows.count = 0 Then
        RSA_RoundColumn = "  " & tbl.Name & "[" & colName & "]: 0" & vbCrLf
        Exit Function
    End If

    ' Formula cells are NEVER written: writing .Value over a formula
    ' replaces the formula with a static number (the ownership rule;
    ' see the spec comment in RepairSubCentAmounts).  Skips are
    ' reported so a formula column accidentally spec'd is visible.
    Dim skippedFormulas As Long
    fixed = 0
    skippedFormulas = 0
    For r = 1 To tbl.ListRows.count
        If tbl.DataBodyRange.Cells(r, cIdx).HasFormula Then
            skippedFormulas = skippedFormulas + 1
        Else
            v = tbl.DataBodyRange.Cells(r, cIdx).Value
            If RSA_IsMoneyValue(v) Then
                If CDbl(v) <> modFinance.AsMoney(CDbl(v)) Then
                    tbl.DataBodyRange.Cells(r, cIdx).Value = modFinance.AsMoney(CDbl(v))
                    fixed = fixed + 1
                End If
            End If
        End If
    Next r
    totalFixed = totalFixed + fixed
    RSA_RoundColumn = "  " & tbl.Name & "[" & colName & "]: " & fixed & _
        IIf(skippedFormulas > 0, "  (skipped " & skippedFormulas & " formula cell(s))", "") & vbCrLf
End Function

Private Function RSA_CountSubCent(ByVal tbl As ListObject, _
                                  ByVal colName As String) As Long
    Dim r As Long
    Dim cIdx As Long
    Dim n As Long
    Dim v As Variant

    On Error Resume Next
    cIdx = tbl.ListColumns(colName).Index
    On Error GoTo 0
    If cIdx = 0 Or tbl.ListRows.count = 0 Then Exit Function

    For r = 1 To tbl.ListRows.count
        ' Formula cells are excluded, mirroring RSA_RoundColumn's
        ' ownership guard, so Verification 1 counts only what the
        ' repair is allowed to touch.
        If Not tbl.DataBodyRange.Cells(r, cIdx).HasFormula Then
            v = tbl.DataBodyRange.Cells(r, cIdx).Value
            If RSA_IsMoneyValue(v) Then
                If CDbl(v) <> modFinance.AsMoney(CDbl(v)) Then n = n + 1
            End If
        End If
    Next r
    RSA_CountSubCent = n
End Function

Private Function RSA_CheckPairEquality(ByVal tblTx As ListObject) As String
    ' Linkage-aware integrity check over LinkedTransID:
    '   Mutual pair  (partner links back)      -> Amounts must match exactly.
    '   One-way link (loan-side principal row) -> target must be a split
    '                                             parent; amounts differ by
    '                                             design and are not compared.
    '   Anything else (dangling / unexpected)  -> reported.
    ' Returns "" when all invariants hold, else a space-separated list of
    ' offending TransIDs, prefixed dangling: or badlink: where applicable.
    Dim amts As Object
    Dim links As Object
    Dim splits As Object
    Dim r As Long
    Dim idIdx As Long
    Dim amtIdx As Long
    Dim linkIdx As Long
    Dim splitIdx As Long
    Dim tid As String
    Dim linkID As String
    Dim bad As String

    If tblTx.ListRows.count = 0 Then Exit Function

    Set amts = CreateObject("Scripting.Dictionary")
    Set links = CreateObject("Scripting.Dictionary")
    Set splits = CreateObject("Scripting.Dictionary")
    idIdx = tblTx.ListColumns("TransID").Index
    amtIdx = tblTx.ListColumns("Amount").Index
    linkIdx = tblTx.ListColumns("LinkedTransID").Index
    splitIdx = tblTx.ListColumns("IsSplitParent").Index

    For r = 1 To tblTx.ListRows.count
        tid = CStr(modFinance.Nz(tblTx.DataBodyRange.Cells(r, idIdx).Value, ""))
        If tid <> "" Then
            amts(tid) = modFinance.Nz(tblTx.DataBodyRange.Cells(r, amtIdx).Value, 0)
            links(tid) = CStr(modFinance.Nz(tblTx.DataBodyRange.Cells(r, linkIdx).Value, ""))
            splits(tid) = modFinance.IsYesOrTrue(tblTx.DataBodyRange.Cells(r, splitIdx).Value)
        End If
    Next r

    bad = ""
    Dim k As Variant
    For Each k In links.keys
        tid = CStr(k)
        linkID = CStr(links(tid))
        If linkID <> "" Then
            If Not amts.Exists(linkID) Then
                bad = bad & "dangling:" & tid & " "
            ElseIf CStr(links(linkID)) = tid Then
                ' Mutual pair - amounts must match exactly.
                If CDbl(amts(tid)) <> CDbl(amts(linkID)) Then
                    bad = bad & tid & " "
                End If
            Else
                ' One-way link - valid only when it lands on a split parent
                ' (the loan-payment convention). Amounts are not compared.
                If Not splits(linkID) Then
                    bad = bad & "badlink:" & tid & " "
                End If
            End If
        End If
    Next k
    RSA_CheckPairEquality = Trim(bad)
End Function

Public Sub RepairSplitParentRows()
    ' Detector and repair for half-converted split parents: rows that
    ' have split children referencing them while the parent row itself
    ' still carries a regular Amount, a CategoryID, or a False split
    ' flag (the regular-to-split conversion defect). Reports first,
    ' repairs only on confirmation. Safe to run repeatedly.
    Dim tbl As ListObject
    On Error Resume Next
    Set tbl = ThisWorkbook.Worksheets(modFinance.SH_TRANSACTIONS) _
              .ListObjects(modFinance.TBL_TRANSACTIONS)
    On Error GoTo 0
    If tbl Is Nothing Then Exit Sub
    If tbl.ListRows.count = 0 Then Exit Sub

    Dim cTID As Long, cParent As Long, cAmt As Long, cCatID As Long, cIsSplit As Long
    cTID = tbl.ListColumns("TransID").Index
    cParent = tbl.ListColumns("ParentTransID").Index
    cAmt = tbl.ListColumns("Amount").Index
    cCatID = tbl.ListColumns("CategoryID").Index
    cIsSplit = tbl.ListColumns("IsSplitParent").Index

    Dim data As Variant
    data = tbl.DataBodyRange.Value

    ' Pass 1: every TransID referenced as a parent by at least one child
    Dim parents As Object
    Set parents = CreateObject("Scripting.Dictionary")
    Dim r As Long, pid As String
    For r = 1 To UBound(data, 1)
        pid = Trim(CStr(modFinance.Nz(data(r, cParent), "")))
        If pid <> "" Then parents(pid) = True
    Next r

    ' Pass 2: find parent rows in a half-converted state
    Dim badList As String, badCount As Long
    For r = 1 To UBound(data, 1)
        Dim tid As String
        tid = Trim(CStr(modFinance.Nz(data(r, cTID), "")))
        If tid <> "" Then
            If parents.Exists(tid) Then
                Dim amtBad As Boolean, catBad As Boolean, flagBad As Boolean
                amtBad = (modFinance.AsMoney(modFinance.Nz(data(r, cAmt), 0)) <> 0)
                catBad = (Trim(CStr(modFinance.Nz(data(r, cCatID), ""))) <> "")
                flagBad = Not modFinance.IsYesOrTrue(data(r, cIsSplit))
                If amtBad Or catBad Or flagBad Then
                    badCount = badCount + 1
                    If badCount <= 15 Then badList = badList & vbCrLf & "  " & tid & _
                        IIf(amtBad, " [Amount]", "") & IIf(catBad, " [CategoryID]", "") & _
                        IIf(flagBad, " [IsSplitParent]", "")
                End If
            End If
        End If
    Next r

    If badCount = 0 Then
        MsgBox "No half-converted split parents found.", vbInformation, "Repair Split Parents"
        Exit Sub
    End If

    If MsgBox("Half-converted split parent row(s) found: " & badCount & badList & _
              IIf(badCount > 15, vbCrLf & "  ...", "") & vbCrLf & vbCrLf & _
              "Repair them now (Amount 0, CategoryID cleared, split flag True)?", _
              vbYesNo + vbExclamation, "Repair Split Parents") = vbNo Then Exit Sub

    Dim fixedCount As Long
    Application.EnableEvents = False
    For r = 1 To tbl.ListRows.count
        pid = Trim(CStr(modFinance.Nz(tbl.ListRows(r).Range.Cells(1, cTID).Value, "")))
        If pid <> "" Then
            If parents.Exists(pid) Then
                With tbl.ListRows(r).Range
                    If modFinance.AsMoney(modFinance.Nz(.Cells(1, cAmt).Value, 0)) <> 0 _
                       Or Trim(CStr(modFinance.Nz(.Cells(1, cCatID).Value, ""))) <> "" _
                       Or Not modFinance.IsYesOrTrue(.Cells(1, cIsSplit).Value) Then
                        .Cells(1, cAmt).Value = 0
                        .Cells(1, cCatID).Value = ""
                        .Cells(1, cIsSplit).Value = True
                        fixedCount = fixedCount + 1
                    End If
                End With
            End If
        End If
    Next r
    Application.EnableEvents = True

    MsgBox "Repaired " & fixedCount & " split parent row(s). Revisit the " & _
           "Account Register to refresh balances.", vbInformation, "Repair Split Parents"
End Sub

' ============================================================
' TEN-YEAR TEST COPY (maintainer tool, run from the Immediate window:
' modDev.BuildTenYearTestCopy)
' Saves a separate copy of this workbook and gives it about ten years of
' history, so the workbook can be timed as a long-time user's would run.
' This workbook's entries are copied back in time, block after block,
' each block as many months earlier as the history spans, with new IDs
' (split lines and transfer links follow their own copy), marked
' reconciled and with their bank IDs cleared; the reconciliation records
' are copied back the same way. Each account's starting balance is
' lowered by what its copies add, so every balance today is unchanged.
' Backups are turned off in the copy. This workbook is not changed.
' ============================================================
Public Sub BuildTenYearTestCopy()
    Const TARGET_ROWS As Long = 15000
    Dim savedPath As String
    Dim wb As Workbook
    Dim prevAutoSec As Long
    Dim batchOpen As Boolean
    Dim stepName As String
    Dim errNum As Long, errDesc As String
    Dim copies As Long, spanMonths As Long
    Dim added As Long, recAdded As Long
    Dim copySaved As Boolean
    Dim copyName As String
    Dim openWb As Workbook

    If MsgBox("Build a ten-year TEST copy of this workbook?" & vbCrLf & vbCrLf & _
              "A copy is saved under a new name and filled with about ten years of " & _
              "history made from your entries. This workbook is not changed.", _
              vbYesNo + vbQuestion + vbDefaultButton2, "Ten-Year Test Copy") <> vbYes Then Exit Sub

    ' The Save window refuses this workbook's own file and asks before it
    ' replaces another one.
    savedPath = AskSaveCopyPath(TestCopyBaseName() & "_TenYearTest.xlsm", "Ten-Year Test Copy")
    If Len(savedPath) = 0 Then
        Debug.Print "BuildTenYearTestCopy: no file chosen; nothing built."
        Exit Sub
    End If
    ' Excel opens only one workbook of a given file name at a time
    copyName = Mid$(savedPath, InStrRev(savedPath, "\") + 1)
    For Each openWb In Application.Workbooks
        If StrComp(openWb.Name, copyName, vbTextCompare) = 0 Then
            MsgBox "A workbook named " & copyName & " is open. Close it, or choose a " & _
                   "different name for the test copy.", vbExclamation, "Ten-Year Test Copy"
            Exit Sub
        End If
    Next openWb

    On Error GoTo BuildFail

    stepName = "saving the copy"
    modFinance.SaveCopyMarked savedPath
    copySaved = True

    stepName = "opening the copy"
    modFinance.BeginBatch
    batchOpen = True
    prevAutoSec = Application.AutomationSecurity
    Application.AutomationSecurity = msoAutomationSecurityForceDisable
    Set wb = Application.Workbooks.Open( _
        fileName:=savedPath, UpdateLinks:=0, ReadOnly:=False, AddToMru:=False)
    Application.AutomationSecurity = prevAutoSec
    prevAutoSec = 0

    stepName = "copying the entries back in time"
    added = AddTenYearEntries(wb, TARGET_ROWS, copies, spanMonths)
    If added = 0 Then Err.Raise vbObjectError + 5301, "BuildTenYearTestCopy", _
                                "The workbook has no dated entries to copy."

    stepName = "copying the reconciliations back in time"
    recAdded = AddTenYearReconciliations(wb, copies, spanMonths)

    stepName = "turning backups off in the copy"
    On Error Resume Next
    Err.Clear
    wb.names("Config_BackupEnabled").RefersToRange.Value = False
    If Err.Number <> 0 Then Debug.Print "BuildTenYearTestCopy: backups could not be turned off in the copy - " & Err.description
    On Error GoTo BuildFail

    stepName = "saving the test copy"
    ' Saved with calculation automatic, as the workbook ships, so each
    ' open of the copy times as a real file does
    Application.Calculation = xlCalculationAutomatic
    wb.Save
    wb.Close SaveChanges:=False
    Set wb = Nothing

    modFinance.EndBatch
    batchOpen = False

    MsgBox "Ten-year test copy saved:" & vbCrLf & savedPath & vbCrLf & vbCrLf & _
           added & " entries and " & recAdded & " reconciliations were added: " & copies & _
           " copies of your history, each " & spanMonths & " months earlier than the one before. " & _
           "Its first open also builds the month-end history once, so time the second open.", _
           vbInformation, "Ten-Year Test Copy"
    Exit Sub

BuildFail:
    errNum = Err.Number
    errDesc = Err.description
    On Error Resume Next
    If prevAutoSec <> 0 Then Application.AutomationSecurity = prevAutoSec
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    If batchOpen Then modFinance.EndBatch
    Debug.Print "BuildTenYearTestCopy: stopped while " & stepName & " - " & errNum & " - " & errDesc
    If copySaved Then
        MsgBox "The test copy could not be finished (" & stepName & "): " & _
               modFinance.ErrorDetail(errNum, errDesc) & "." & _
               vbCrLf & vbCrLf & "The unfinished copy is at " & savedPath & "; delete it.", _
               vbExclamation, "Ten-Year Test Copy"
    Else
        MsgBox "The test copy could not be finished (" & stepName & "): " & _
               modFinance.ErrorDetail(errNum, errDesc) & ".", _
               vbExclamation, "Ten-Year Test Copy"
    End If
End Sub

' This workbook's file name without its extension.
Private Function TestCopyBaseName() As String
    Dim dotPos As Long
    dotPos = InStrRev(ThisWorkbook.Name, ".")
    If dotPos > 1 Then
        TestCopyBaseName = Left$(ThisWorkbook.Name, dotPos - 1)
    Else
        TestCopyBaseName = ThisWorkbook.Name
    End If
End Function

' Copies the copy's entries back in time until it holds about targetRows
' entries; returns how many were added and reports the number of copies
' and the months between them. Each account's starting balance is
' lowered by what its copies add.
Private Function AddTenYearEntries(wb As Workbook, ByVal targetRows As Long, _
                                   ByRef copies As Long, ByRef spanMonths As Long) As Long
    Dim tblT As ListObject, tblA As ListObject
    Dim body As Variant, signed As Variant
    Dim dataRows As Collection
    Dim acctSum As Object, idMap As Object
    Dim newVals() As Variant
    Dim r As Variant
    Dim i As Long, k As Long, c As Long, outRow As Long, n As Long
    Dim minDate As Date, maxDate As Date, haveDate As Boolean
    Dim key As String, idText As String
    Dim nextNum As Long, num As Long
    Dim cTID As Long, cParent As Long, cTransDate As Long, cAcct As Long
    Dim cLinked As Long, cRecon As Long, cReconDate As Long, cBankRef As Long

    AddTenYearEntries = 0
    copies = 0
    spanMonths = 0

    Set tblT = wb.Worksheets(modFinance.SH_TRANSACTIONS).ListObjects(modFinance.TBL_TRANSACTIONS)
    Set tblA = wb.Worksheets(modFinance.SH_ACCOUNTS).ListObjects(modFinance.TBL_ACCOUNTS)
    body = modFinance.ReadTableBody(tblT)
    If Not IsArray(body) Then Exit Function
    signed = modFinance.ReadTableColumn(tblT, "SignedAmount")

    cTID = tblT.ListColumns("TransID").Index
    cParent = tblT.ListColumns("ParentTransID").Index
    cTransDate = tblT.ListColumns("TransDate").Index
    cAcct = tblT.ListColumns("AccountID").Index
    cLinked = tblT.ListColumns("LinkedTransID").Index
    cRecon = tblT.ListColumns("IsReconciled").Index
    cReconDate = tblT.ListColumns("ReconciledDate").Index
    cBankRef = tblT.ListColumns("BankRefID").Index

    ' The entries with an ID: their date span, each account's total and
    ' the next free entry number
    Set dataRows = New Collection
    Set acctSum = CreateObject("Scripting.Dictionary")
    haveDate = False
    nextNum = 0
    For i = 1 To UBound(body, 1)
        idText = modFinance.CellKey(body(i, cTID))
        If idText <> "" Then
            dataRows.Add i
            If IsDate(body(i, cTransDate)) Then
                If Not haveDate Then
                    minDate = CDate(body(i, cTransDate))
                    maxDate = minDate
                    haveDate = True
                ElseIf CDate(body(i, cTransDate)) < minDate Then
                    minDate = CDate(body(i, cTransDate))
                ElseIf CDate(body(i, cTransDate)) > maxDate Then
                    maxDate = CDate(body(i, cTransDate))
                End If
            End If
            key = modFinance.CellKey(body(i, cAcct))
            If IsArray(signed) Then
                If IsNumeric(signed(i, 1)) Then
                    If Len(CStr(signed(i, 1))) > 0 Then
                        acctSum(key) = CDbl(modFinance.Nz(acctSum(key), 0)) + CDbl(signed(i, 1))
                    End If
                End If
            End If
            If Left$(idText, 4) = "TXN-" Then
                If IsNumeric(Mid$(idText, 5)) Then
                    num = CLng(Mid$(idText, 5))
                    If num > nextNum Then nextNum = num
                End If
            End If
        End If
    Next i
    n = dataRows.count
    If n = 0 Then Exit Function
    If Not haveDate Then Exit Function
    nextNum = nextNum + 1

    spanMonths = (Year(maxDate) - Year(minDate)) * 12 + Month(maxDate) - Month(minDate) + 1
    ' A history of ten years or more needs no test copy (an early date
    ' typed by mistake shows here too)
    If spanMonths > 120 Then
        Err.Raise vbObjectError + 5303, "AddTenYearEntries", _
                  "The entries already span more than ten years, from " & _
                  modFinance.FormatDateShort(minDate) & "; no test copy is needed."
    End If
    copies = -Int(-(targetRows - n) / n)
    ' About ten years back at most: a short history gives fewer rows
    ' rather than dates earlier than a worksheet can hold
    If copies * spanMonths > 120 Then copies = 120 \ spanMonths
    If copies < 1 Then copies = 1

    ReDim newVals(1 To n * copies, 1 To UBound(body, 2))
    outRow = 0
    For k = 1 To copies
        ' This copy's new IDs first, so its split lines and links can follow
        Set idMap = CreateObject("Scripting.Dictionary")
        For Each r In dataRows
            idMap(modFinance.CellKey(body(r, cTID))) = "TXN-" & Format(nextNum, "000000")
            nextNum = nextNum + 1
        Next r
        For Each r In dataRows
            outRow = outRow + 1
            For c = 1 To UBound(body, 2)
                newVals(outRow, c) = body(r, c)
            Next c
            newVals(outRow, cTID) = idMap(modFinance.CellKey(body(r, cTID)))
            newVals(outRow, cParent) = MappedTestID(idMap, body(r, cParent))
            newVals(outRow, cLinked) = MappedTestID(idMap, body(r, cLinked))
            If IsDate(body(r, cTransDate)) Then
                newVals(outRow, cTransDate) = DateAdd("m", -k * spanMonths, CDate(body(r, cTransDate)))
            End If
            newVals(outRow, cRecon) = True
            If IsDate(body(r, cReconDate)) Then
                newVals(outRow, cReconDate) = DateAdd("m", -k * spanMonths, CDate(body(r, cReconDate)))
            Else
                newVals(outRow, cReconDate) = newVals(outRow, cTransDate)
            End If
            newVals(outRow, cBankRef) = ""
        Next r
    Next k

    AddTenYearEntries = AppendRowsToTable(tblT, newVals)

    ' The balances below count on the entries' formula columns reaching
    ' the new rows; stop rather than save a copy whose balances are wrong.
    If Left$(CStr(tblT.ListColumns("SignedAmount").DataBodyRange.Cells( _
            tblT.ListRows.count, 1).Formula), 1) <> "=" Then
        Err.Raise vbObjectError + 5303, "AddTenYearEntries", _
                  "The new entries did not take the signed-amount formula."
    End If

    ' Starting balances: lowered by what each account's copies add
    Dim acctIDs As Variant
    Dim cOpen As Long
    acctIDs = modFinance.ReadTableColumn(tblA, "AccountID")
    cOpen = tblA.ListColumns("OpeningBalance").Index
    If IsArray(acctIDs) Then
        For i = 1 To UBound(acctIDs, 1)
            key = modFinance.CellKey(acctIDs(i, 1))
            If key <> "" Then
                If acctSum.Exists(key) Then
                    With tblA.DataBodyRange.Cells(i, cOpen)
                        .Value = modFinance.AsMoney(CDbl(modFinance.Nz(.Value, 0)) - copies * CDbl(acctSum(key)))
                    End With
                End If
            End If
        Next i
    End If
End Function

' An entry ID as the copy knows it: blank stays blank, an entry in the
' copy takes its new ID, and a link to anything else is dropped.
Private Function MappedTestID(idMap As Object, ByVal oldID As Variant) As Variant
    Dim key As String
    key = modFinance.CellKey(oldID)
    If key = "" Then
        MappedTestID = ""
    ElseIf idMap.Exists(key) Then
        MappedTestID = idMap(key)
    Else
        MappedTestID = ""
    End If
End Function

' Copies the copy's reconciliation records back in time, as many copies
' and months apart as the entries; returns how many were added.
Private Function AddTenYearReconciliations(wb As Workbook, ByVal copies As Long, _
                                           ByVal spanMonths As Long) As Long
    Dim tblR As ListObject
    Dim body As Variant
    Dim dataRows As Collection
    Dim newVals() As Variant
    Dim r As Variant
    Dim k As Long, c As Long, outRow As Long, seq As Long
    Dim cID As Long, cStmt As Long, cDone As Long

    AddTenYearReconciliations = 0
    If copies < 1 Then Exit Function

    Set tblR = wb.Worksheets(modFinance.SH_BANK_RECONCILIATIONS).ListObjects(modFinance.TBL_BANK_RECONCIL)
    body = modFinance.ReadTableBody(tblR)
    If Not IsArray(body) Then Exit Function
    cID = tblR.ListColumns("ReconcilID").Index
    cStmt = tblR.ListColumns("StatementDate").Index
    cDone = tblR.ListColumns("CompletedDate").Index

    Set dataRows = New Collection
    For k = 1 To UBound(body, 1)
        If modFinance.CellKey(body(k, cID)) <> "" Then dataRows.Add k
    Next k
    If dataRows.count = 0 Then Exit Function

    ReDim newVals(1 To dataRows.count * copies, 1 To UBound(body, 2))
    outRow = 0
    seq = 0
    For k = 1 To copies
        For Each r In dataRows
            outRow = outRow + 1
            seq = seq + 1
            For c = 1 To UBound(body, 2)
                newVals(outRow, c) = body(r, c)
            Next c
            newVals(outRow, cID) = "REC-T" & Format(seq, "000000")
            If IsDate(body(r, cStmt)) Then
                newVals(outRow, cStmt) = DateAdd("m", -k * spanMonths, CDate(body(r, cStmt)))
            End If
            If IsDate(body(r, cDone)) Then
                newVals(outRow, cDone) = DateAdd("m", -k * spanMonths, CDate(body(r, cDone)))
            End If
        Next r
    Next k

    AddTenYearReconciliations = AppendRowsToTable(tblR, newVals)
End Function

' Adds the rows of vals (row, column - the table's own columns) after the
' table's last row in one extension, writing each value column in one
' block; a column whose new rows the table fills by formula is left to
' its formula.
Private Function AppendRowsToTable(tbl As ListObject, vals As Variant) As Long
    Dim total As Long, firstNew As Long
    Dim c As Long, r As Long
    Dim colVals() As Variant
    Dim colBody As Range
    Dim hf As Variant

    AppendRowsToTable = 0
    total = UBound(vals, 1)
    If total < 1 Then Exit Function

    If tbl.ListRows.count = 0 Then
        tbl.ListRows.Add
        firstNew = 1
        If total > 1 Then tbl.Resize tbl.Range.Resize(tbl.Range.Rows.count + total - 1)
    Else
        firstNew = tbl.ListRows.count + 1
        tbl.Resize tbl.Range.Resize(tbl.Range.Rows.count + total)
    End If
    If tbl.ListRows.count < firstNew + total - 1 Then
        Err.Raise vbObjectError + 5302, "AppendRowsToTable", tbl.Name & " could not be extended."
    End If

    ReDim colVals(1 To total, 1 To 1)
    For c = 1 To tbl.ListColumns.count
        ' A column the table fills by formula has filled the new rows
        ' already; the rest take their values in one block.
        Set colBody = tbl.ListColumns(c).DataBodyRange.Cells(firstNew, 1).Resize(total, 1)
        hf = colBody.HasFormula
        If IsNull(hf) Then hf = True
        If hf Then
            Debug.Print "AppendRowsToTable: " & tbl.ListColumns(c).Name & " in " & tbl.Name & _
                        " is filled by its formula; left as it is."
        Else
            If firstNew > 1 Then
                If tbl.ListColumns(c).DataBodyRange.Cells(1, 1).HasFormula Then
                    Debug.Print "AppendRowsToTable: " & tbl.ListColumns(c).Name & " in " & tbl.Name & _
                                " has formulas in earlier rows that the table did not carry to the " & _
                                "new rows; the copied values were written instead."
                End If
            End If
            For r = 1 To total
                colVals(r, 1) = vals(r, c)
            Next r
            colBody.Value = colVals
        End If
    Next c
    AppendRowsToTable = total
End Function
