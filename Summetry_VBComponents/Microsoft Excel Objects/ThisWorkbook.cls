VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ThisWorkbook"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Option Explicit
' ============================================================
' ThisWorkbook - Workbook-level Events
' ============================================================
' PURPOSE: Handle workbook open/close events including:
'   - Re-apply worksheet protection with UserInterfaceOnly
'   - Mark a saved file as not running macros (the red line at the top
'     of each sheet when it is opened with macros blocked), each save
'     made by the workbook itself with the screen held, so the line is
'     never seen
'   - Navigate to Dashboard on open
'   - Auto-post due scheduled transactions
'   - Refresh debt plan
'   - Ask the save question at close, then create a backup copy (if
'     enabled)
'   - Defers Budgeting calculation until user navigates there
'   - Ends the open with one message naming any opening step that did
'     not complete
'   - Notes Excel's calculation setting when the workbook opens beside
'     another open workbook, and puts it back at the close, unless
'     another copy of this workbook is still open (a workbook that then
'     stays open goes back to automatic at the first move on a sheet)
' ============================================================

' The opening steps, in the order Workbook_Open runs them; OpenStepName
' gives the words the end-of-open message uses for each.
Private Enum OpenStep
    osLockdown = 1
    osVersionCheck
    osPrepare
    osDateCheck
    osHELOC
    osPaidOffLoans
    osPosting
    osDebtPlan
    osScheduleList
    osMonthEnd
    osReminders
End Enum

' True while the workbook makes a save itself (SaveHeld), with the screen
' held: the save event then marks the file and lets the save go ahead.
Private mOwnSave As Boolean
' True after an unexpected error at the close, until the next save or the
' next close: the save Excel then makes from its own save question goes
' ahead as Excel makes it.
Private mCloseFailed As Boolean
' Excel's calculation setting as this workbook found it when it opened
' beside another open workbook; the close puts it back. Nothing is noted
' when this workbook opens alone: the setting then came from its own file.
Private mCalcNoted As Boolean
Private mCalcFound As XlCalculation
' True once a close has put that setting back. Should the workbook then
' stay open after all (Excel's quit canceled at another workbook's save
' question), the first move on any of its sheets switches calculation to
' automatic again.
Private mCalcPutBack As Boolean

Private Sub Workbook_BeforePrint(Cancel As Boolean)
    modReports.RefreshSpillPrintAreas
End Sub

Private Sub Workbook_Open()
    Dim errNum As Long
    Dim errDesc As String
    Dim stepNo As Long
    Dim notDone As String

    On Error GoTo OpenError
    ' Opening steps that fail are listed here and named at the end
    modFinance.OpenStepReport "start"
    ' Excel's calculation setting, which every open workbook shares, is
    ' noted before any step below changes it
    NoteCalculationFound

    ' How long each opening step takes goes to the Immediate window
    ' (one line at the end), for anyone measuring the open.
    Dim openStart As Single, stepStart As Single, openTimes As String
    openStart = Timer
    stepStart = openStart

    ' ============================================================
    ' SHEET LOCKDOWN (first, ahead of the environment gate)
    ' Very-hide data_*/rpt_*/Loan Wizard and clear the Dev Mode flag
    ' (session-only; see modDev), so that an unsupported Excel that
    ' stops at the gate below also shows only the user worksheets.
    ' ============================================================
    stepNo = osLockdown
    ' The macros are running: the red line at the top of each sheet, which
    ' a file opened with macros blocked shows, goes away
    modFinance.MarkMacrosRunning True
    modDev.EnforceSheetLockdown
    MarkOpenStep openTimes, stepStart, "lockdown"

    ' ============================================================
    ' RUNTIME ENVIRONMENT GATE (must run BEFORE BeginBatch)
    ' Hard fail: leave the workbook viewable, land on Help & About,
    ' and skip all automation. Soft warning: let the user choose.
    ' ============================================================
    Dim envMsg As String
    Dim envState As Long
    stepNo = osVersionCheck
    envState = modFinance.CheckEnvironment(envMsg)

    If envState = 2 Then
        MsgBox envMsg, vbCritical, "Summetry - Unsupported Environment"
        On Error Resume Next
        ThisWorkbook.Worksheets(modFinance.SH_HELP).Activate
        modFinance.OpenStepReport "take"
        On Error GoTo OpenError
        Exit Sub
    ElseIf envState = 1 Then
        If MsgBox(envMsg & vbCrLf & vbCrLf & _
                  "Continue starting the workbook anyway?", _
                  vbExclamation + vbYesNo, _
                  "Summetry - Environment Warning") = vbNo Then
            On Error Resume Next
            ThisWorkbook.Worksheets(modFinance.SH_HELP).Activate
            modFinance.OpenStepReport "take"
            On Error GoTo OpenError
            Exit Sub
        End If
    End If

    MarkOpenStep openTimes, stepStart, "environment check"

    stepNo = osPrepare
    modFinance.BeginBatch
    ' Today's date, which the steps below read, is calculated now even when
    ' Excel's calculation is set to manual
    ThisWorkbook.names("Config_TodayNonVol").RefersToRange.Calculate
    modScheduler.ResetSchedulerOnOpen

    ' ============================================================
    ' NAVIGATE TO DASHBOARD
    ' ============================================================
    On Error Resume Next
    ThisWorkbook.Worksheets(modFinance.SH_DASHBOARD).Activate
    ActiveWindow.ScrollRow = 1
    ActiveWindow.ScrollColumn = 1
    On Error GoTo OpenError

    ' ============================================================
    ' RE-APPLY WORKSHEET PROTECTION WITH USERINTERFACEONLY
    ' (Excel does not persist UserInterfaceOnly between sessions)
    ' Selecting locked cells (xlNoRestrictions) enables double-click on
    ' grid rows
    ' ============================================================

    On Error Resume Next

    With ThisWorkbook.Worksheets(modFinance.SH_ACCOUNT_REGISTER)
        .Unprotect Password:=""
        .Protect Password:="", UserInterfaceOnly:=True, _
            AllowFormattingCells:=False, _
            AllowFormattingColumns:=False, _
            AllowFormattingRows:=False, _
            AllowInsertingColumns:=False, _
            AllowInsertingRows:=False, _
            AllowInsertingHyperlinks:=False, _
            AllowDeletingColumns:=False, _
            AllowDeletingRows:=False, _
            AllowSorting:=False, _
            AllowFiltering:=False, _
            AllowUsingPivotTables:=False
        .EnableSelection = xlNoRestrictions
    End With

With ThisWorkbook.Worksheets(modFinance.SH_BANK_RECONCILIATION)
        .Unprotect Password:=""
        .Protect Password:="", UserInterfaceOnly:=True
        .EnableSelection = xlNoRestrictions
    End With

    With ThisWorkbook.Worksheets(modFinance.SH_IMPORT_BANK_TRANS)
        .Unprotect Password:=""
        .Protect Password:="", UserInterfaceOnly:=True
        .EnableSelection = xlNoRestrictions
    End With

    With ThisWorkbook.Worksheets(modFinance.SH_DEBT_REDUCTION)
        .Unprotect Password:=""
        .Protect Password:="", UserInterfaceOnly:=True
        .EnableSelection = xlNoRestrictions
    End With

    With ThisWorkbook.Worksheets(modFinance.SH_BUDGET_MANAGER)
        .Unprotect Password:=""
        .Protect Password:="", UserInterfaceOnly:=True
        .EnableSelection = xlNoRestrictions
    End With

    With ThisWorkbook.Worksheets(modFinance.SH_ACCT_MGMT)
        .Unprotect Password:=""
        .Protect Password:="", UserInterfaceOnly:=True
        .EnableSelection = xlNoRestrictions
    End With

    With ThisWorkbook.Worksheets(modFinance.SH_TRANSACTION_SCHEDULER)
        .Unprotect Password:=""
        .Protect Password:="", UserInterfaceOnly:=True
        .EnableSelection = xlNoRestrictions
    End With

    With ThisWorkbook.Worksheets(modFinance.SH_LOAN_WIZARD)
        .Unprotect Password:=""
        .Protect Password:="", UserInterfaceOnly:=True
        .EnableSelection = xlUnlockedCells
    End With

    With ThisWorkbook.Worksheets(modFinance.SH_DASHBOARD)
        .Unprotect Password:=""
        .Protect Password:="", UserInterfaceOnly:=True
        .EnableSelection = xlUnlockedCells
    End With

    With ThisWorkbook.Worksheets(modFinance.SH_CATEGORY_MANAGER)
        .Unprotect Password:=""
        .Protect Password:="", UserInterfaceOnly:=True
        .EnableSelection = xlUnlockedCells
    End With

    With ThisWorkbook.Worksheets(modFinance.SH_SETTINGS)
        .Unprotect Password:=""
        .Protect Password:="", UserInterfaceOnly:=True
        .EnableSelection = xlUnlockedCells
    End With

    With ThisWorkbook.Worksheets(modFinance.SH_REPORTS)
        .Unprotect Password:=""
        .Protect Password:="", UserInterfaceOnly:=True
        .EnableSelection = xlUnlockedCells
    End With

    With ThisWorkbook.Worksheets(modFinance.SH_REPORT_NET_WORTH)
        .Unprotect Password:=""
        .Protect Password:="", UserInterfaceOnly:=True
        .EnableSelection = xlUnlockedCells
    End With

    With ThisWorkbook.Worksheets(modFinance.SH_REPORT_ACCTS)
        .Unprotect Password:=""
        .Protect Password:="", UserInterfaceOnly:=True
        .EnableSelection = xlUnlockedCells
    End With

    With ThisWorkbook.Worksheets(modFinance.SH_REPORT_TRANS)
        .Unprotect Password:=""
        .Protect Password:="", UserInterfaceOnly:=True
        .EnableSelection = xlUnlockedCells
    End With

    With ThisWorkbook.Worksheets(modFinance.SH_REPORT_TAX_TRANS)
        .Unprotect Password:=""
        .Protect Password:="", UserInterfaceOnly:=True
        .EnableSelection = xlUnlockedCells
    End With

    With ThisWorkbook.Worksheets(modFinance.SH_REPORT_SPEND_BUDGET)
        .Unprotect Password:=""
        .Protect Password:="", UserInterfaceOnly:=True
        .EnableSelection = xlUnlockedCells
    End With

    With ThisWorkbook.Worksheets(modFinance.SH_REPORT_INC_SPEND)
        .Unprotect Password:=""
        .Protect Password:="", UserInterfaceOnly:=True
        .EnableSelection = xlUnlockedCells
    End With

    With ThisWorkbook.Worksheets(modFinance.SH_REPORT_DEBT)
        .Unprotect Password:=""
        .Protect Password:="", UserInterfaceOnly:=True
        .EnableSelection = xlUnlockedCells
    End With

    With ThisWorkbook.Worksheets(modFinance.SH_REPORT_AMORT)
        .Unprotect Password:=""
        .Protect Password:="", UserInterfaceOnly:=True
        .EnableSelection = xlUnlockedCells
    End With

    With ThisWorkbook.Worksheets(modFinance.SH_HELP)
        .Unprotect Password:=""
        .Protect Password:="", UserInterfaceOnly:=True
        .EnableSelection = xlUnlockedCells
    End With
    On Error GoTo OpenError
    MarkOpenStep openTimes, stepStart, "protection"

    ' Reset worksheet dropdowns and clear grids
    ThisWorkbook.Worksheets(modFinance.SH_ACCOUNT_REGISTER).Range("AcctRegAccount").Value = "Select Account..."
    modAccountRegister.ClearRegisterDisplayPublic
    modAccountRegister.ClearEntryForm
    modBankReconciliation.ResetWorksheet
    modImport.ResetImportSheet
    modAccountMgmt.ResetFormOnOpen

    ' Reset the Dashboard spending-chart date window to month-to-date
    With ThisWorkbook.Worksheets(modFinance.SH_DASHBOARD)
        .Range("Config_SpendingStartDate").Value = DateSerial(Year(Date), Month(Date), 1)
        .Range("Config_SpendingEndDate").Value = Date
    End With
    ' Date hint labels follow the user's Windows Short Date format.
    modFinance.ApplyDateLocaleSettings
    MarkOpenStep openTimes, stepStart, "form resets"

    On Error GoTo OpenError

    ' ============================================================
    ' DATE CHECK before the date-driven steps (the HELOC switch to
    ' repayment and AutoPay posting). When the computer's date is
    ' earlier than the last open, or a long gap has passed with
    ' something due, the user is asked first; a No holds both steps
    ' for this open.
    ' ============================================================
    Dim runDatedSteps As Boolean
    stepNo = osDateCheck
    runDatedSteps = modFinance.ConfirmOpenAutomation()
    MarkOpenStep openTimes, stepStart, "date check"

    ' ============================================================
    ' HELOC DRAW -> REPAYMENT TRANSITIONS (date-driven; before AutoPost)
    ' The steps run through RunOpenStep carry on past a failure, which
    ' is named in the message the open ends with.
    ' ============================================================
    stepNo = osHELOC
    If runDatedSteps Then RunOpenStep osHELOC
    ' Loans already paid off: end their scheduled payment before AutoPost.
    stepNo = osPaidOffLoans
    RunOpenStep osPaidOffLoans
    MarkOpenStep openTimes, stepStart, "loans"

    ' ============================================================
    ' AUTO-POST DUE SCHEDULED TRANSACTIONS (every due occurrence)
    ' Its summary says when posting stopped early or a post failed.
    ' ============================================================
    stepNo = osPosting
    If runDatedSteps Then RunOpenStep osPosting
    ' A HELOC whose draw period has ended waited above while a draw-period
    ' payment was due; one that AutoPay has just paid moves on now.
    stepNo = osHELOC
    If runDatedSteps Then RunOpenStep osHELOC
    MarkOpenStep openTimes, stepStart, "posting"

    ' ============================================================
    ' DEBT PLAN - Refresh on open (it shows its own error message)
    ' ============================================================
    stepNo = osDebtPlan
    RunOpenStep osDebtPlan
    MarkOpenStep openTimes, stepStart, "debt plan"

    ' The Schedule & Pay Bills list after the debt plan, which can change
    ' the plan payments it shows (the Dashboard's upcoming bills and
    ' deposits card lists its first rows).
    stepNo = osScheduleList
    RunOpenStep osScheduleList
    MarkOpenStep openTimes, stepStart, "schedule grid"

    ' ============================================================
    ' ACCOUNT MONTH-END BALANCES - Recalculated on open
    ' Every month-end balance after the last rollover cutoff is
    ' brought into line with the register. Runs after AutoPost (which
    ' can post into a finished month) and before the Dashboard
    ' reminders, whose debt-increase check reads these balances.
    ' ============================================================
    stepNo = osMonthEnd
    RunOpenStep osMonthEnd
    MarkOpenStep openTimes, stepStart, "month-end balances"

    ' ============================================================
    ' DASHBOARD REMINDERS (ARM adjustments and the rest)
    ' ============================================================
    stepNo = osReminders
    RunOpenStep osReminders
    MarkOpenStep openTimes, stepStart, "reminders"

    ' ============================================================
    ' DEFER BUDGETING RECALCULATION
    ' ============================================================
    On Error Resume Next
    ThisWorkbook.Worksheets(modFinance.SH_BUDGET_MANAGER).EnableCalculation = False
    On Error GoTo OpenError

OpenCleanup:
    ' The end of the open has its own handler, so a failure here still
    ' ends with the message below rather than Excel's error box
    On Error GoTo FinishError
    modFinance.EndBatch True
    MarkOpenStep openTimes, stepStart, "recalculation"

    ' Re-protect Dashboard after all batch operations
    ' (CheckARMAlerts and other routines may have unprotected it)
    On Error Resume Next
    With ThisWorkbook.Worksheets(modFinance.SH_DASHBOARD)
        .Protect Password:="", UserInterfaceOnly:=True
        .EnableSelection = xlUnlockedCells
    End With
    On Error GoTo FinishError

    ' Land on the Dashboard. The first-run Getting Started nudge is surfaced
    ' by modAlerts.CollectGettingStartedAlert when no accounts exist yet
    ' (RefreshDashboardAlerts ran earlier in this open sequence).
    On Error Resume Next
    ThisWorkbook.Worksheets(modFinance.SH_DASHBOARD).Activate
    ActiveWindow.ScrollRow = 1
    ActiveWindow.ScrollColumn = 1
    Range("A1").Select
    On Error GoTo FinishError
    
    ' Fit the landing sheet's zoom to this window
    modView.FitZoomToWindow ActiveSheet

    ' Lock workbook structure for the session (blank password;
    ' users can release it via Review > Protect Workbook).
    ' All VBA visibility changes route through
    ' modFinance.SetSheetVisible, which unlocks/relocks.
    modFinance.LockWorkbookStructure
    MarkOpenStep openTimes, stepStart, "landing"
    Debug.Print "Open timing (seconds):" & openTimes & "  total " & _
                Format(ElapsedSeconds(openStart), "0.00")

    ' A password put on a sheet or on the structure stops the macros
    ' there; it is told once, now that the Dashboard is on screen
    modFinance.ShowPasswordProblems

OpenReport:
    ' One message names every opening step that did not complete
    On Error GoTo ReportError
    notDone = modFinance.OpenStepReport("take")
    If Len(notDone) > 0 Then
        MsgBox "Some steps of opening " & ThisWorkbook.Name & " didn't complete because of " & _
               "an unexpected error:" & vbCrLf & vbCrLf & _
               "  - " & Replace(notDone, vbLf, vbCrLf & "  - ") & vbCrLf & vbCrLf & _
               "Close " & ThisWorkbook.Name & " and open it again to retry them. If this " & _
               "message keeps appearing, please report it (see Getting Help in README.txt).", _
               vbCritical, "Summetry"
    End If
    Exit Sub

OpenError:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "Workbook open error while " & OpenStepName(stepNo) & ": " & errNum & " - " & errDesc
    modFinance.ResetBatchState
    ' The open stops here: this step and every one after it are named
    NoteOpenStopped stepNo, modFinance.ErrorDetail(errNum, errDesc)
    Resume OpenCleanup

FinishError:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "Workbook open error while finishing the open: " & errNum & " - " & errDesc
    modFinance.ResetBatchState
    modFinance.OpenStepReport "note", "finishing the open", modFinance.ErrorDetail(errNum, errDesc)
    Resume OpenReport

ReportError:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "Workbook open: the closing message could not be shown: " & errNum & " - " & errDesc

End Sub

' Adds one opening step's seconds to the timing line and starts the next
' step's clock.
Private Sub MarkOpenStep(ByRef timesLine As String, ByRef stepStart As Single, ByVal stepName As String)
    timesLine = timesLine & "  " & stepName & " " & Format(ElapsedSeconds(stepStart), "0.00")
    stepStart = Timer
End Sub

' Seconds since a Timer reading, across midnight.
Private Function ElapsedSeconds(ByVal fromTime As Single) As Single
    Dim elapsed As Single
    elapsed = Timer - fromTime
    If elapsed < 0 Then elapsed = elapsed + 86400
    ElapsedSeconds = elapsed
End Function

' Runs one opening step the open carries on past. The step reports what
' its own error handling catches; an error it passes on is printed here,
' any batch it left open is closed, and the step is named in the message
' the open ends with.
Private Sub RunOpenStep(ByVal stepNo As OpenStep)
    Dim errNum As Long, errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean

    On Error GoTo StepFail
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents
    Select Case stepNo
        Case osHELOC
            modLoanWizard.CheckHELOCTransitions
        Case osPaidOffLoans
            modAmortization.EndRetiredLoanSchedules
        Case osPosting
            modFinance.AutoPostDueScheduledTransactions
        Case osScheduleList
            modScheduler.RefreshSchedulerGrid
        Case osDebtPlan
            modDebtPlan.RefreshDebtPlan
            ' The debt plan turns events and the screen back on as it
            ' finishes; the open's batch is still running, so both go off
            ' again for the steps after it.
            Application.ScreenUpdating = False
            Application.EnableEvents = False
        Case osMonthEnd
            modPeriodClose.RefreshPeriodCloseTable
        Case osReminders
            ' assumeForecastFresh: the debt plan refreshed the cash flow
            ' forecast moments ago and AutoPost ran before it; the
            ' overdraw reminder skips a second refresh.
            modAlerts.RefreshDashboardAlerts assumeForecastFresh:=True
    End Select
    Exit Sub

StepFail:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "Workbook open (" & OpenStepName(stepNo) & ")", _
                                errNum, errDesc, entryDepth, entryEvents
    modFinance.OpenStepReport "note", OpenStepName(stepNo), modFinance.ErrorDetail(errNum, errDesc)
End Sub

' Names the step the open stopped at, and each step after it as not run,
' for the message the open ends with.
Private Sub NoteOpenStopped(ByVal stepNo As Long, ByVal detail As String)
    ' detail: the error that stopped the open, as modFinance.ErrorDetail gives it
    Dim k As Long
    If stepNo < osLockdown Then Exit Sub
    modFinance.OpenStepReport "note", OpenStepName(stepNo), detail
    For k = stepNo + 1 To osReminders
        modFinance.OpenStepReport "note", OpenStepName(k) & " (not run)"
    Next k
End Sub

' The words the end-of-open message uses for each opening step. The steps
' that note their own failure (modAlerts, modScheduler, modPeriodClose,
' modAmortization, modLoanWizard) use the same words.
Private Function OpenStepName(ByVal stepNo As Long) As String
    Select Case stepNo
        Case osLockdown: OpenStepName = "hiding the data sheets"
        Case osVersionCheck: OpenStepName = "the Excel version check"
        Case osPrepare: OpenStepName = "preparing the sheets"
        Case osDateCheck: OpenStepName = "the date check before AutoPay"
        Case osHELOC: OpenStepName = "the HELOC repayment check"
        Case osPaidOffLoans: OpenStepName = "the check for paid-off loans"
        Case osPosting: OpenStepName = "AutoPay posting"
        Case osScheduleList: OpenStepName = "the Schedule & Pay Bills list"
        Case osDebtPlan: OpenStepName = "the debt plan"
        Case osMonthEnd: OpenStepName = "the month-end balances"
        Case osReminders: OpenStepName = "the Dashboard reminders"
        Case Else: OpenStepName = ""
    End Select
End Function

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    Dim errNum As Long, errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean
    Dim wasSaved As Boolean, autoSaving As Boolean, answeredYes As Boolean
    Dim saveAsPath As String, saveErr As String
    Dim prevUpdating As Boolean

    On Error GoTo CloseFail
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents
    prevUpdating = Application.ScreenUpdating
    mCloseFailed = False

    ' A build closing the workbook it scrubbed: no backup, no question
    If modDev.BuildIsClosing() Then Exit Sub

    ' Close the help window first, before anything below.
    modHelp.UnloadHelpForm

    ' The save question comes first, and only when something changed since
    ' the last save, so Cancel leaves everything as it was but the help
    ' window. Excel runs this event before its own save question, and each
    ' answer below leaves nothing for Excel to ask about. While AutoSave is
    ' on, Excel saves changes by itself as they are made, so nothing is
    ' asked.
    wasSaved = ThisWorkbook.Saved
    autoSaving = modFinance.AutoSaveIsOn()
    answeredYes = False
    If Not wasSaved And Not autoSaving Then
        Select Case MsgBox("Save changes to " & ThisWorkbook.Name & " before closing?", _
                           vbYesNoCancel + vbQuestion, "Summetry")
            Case vbCancel
                Cancel = True
                Debug.Print "Workbook_BeforeClose: close canceled at the save question."
                Exit Sub
            Case vbNo
                ' Closed without saving, and so without a backup
                ThisWorkbook.Saved = True
                Debug.Print "Workbook_BeforeClose: closed without saving; no backup made."
                RestoreCalculationFound
                Exit Sub
        End Select
        answeredYes = True
        ' A workbook opened read-only, or never saved, is saved under a name
        ' chosen now
        If ThisWorkbook.ReadOnly Or Len(ThisWorkbook.Path) = 0 Then
            saveAsPath = modBackup.AskSaveAsPath()
            If Len(saveAsPath) = 0 Then
                Cancel = True
                Debug.Print "Workbook_BeforeClose: no file name chosen; the close is canceled."
                Exit Sub
            End If
        End If
    ElseIf Not wasSaved Then
        Debug.Print "Workbook_BeforeClose: AutoSave is on; no save question asked."
    End If

    ' From here on the screen is held, so the sheets hidden below and the
    ' mark every saved file and backup carries are never seen.
    Application.ScreenUpdating = False

    ' The report sheets, the Loan Wizard and anything Developer Mode showed
    ' are hidden again, so a save made below and the backup are as an open
    ' shows them: opened with macros blocked, every sheet shown carries the
    ' red line. Hiding them is not a change to save: a workbook saved
    ' before the close stays saved, and every save hides them in its file.
    If modDev.SheetsNeedHiding() Then
        modDev.EnforceSheetLockdown
        If wasSaved Then ThisWorkbook.Saved = True
    End If

    If answeredYes Then
        If Not SaveHeld(saveAsPath, saveErr) Then
            Application.ScreenUpdating = prevUpdating
            MsgBox ThisWorkbook.Name & " could not be saved." & vbCrLf & vbCrLf & _
                   "Excel reported: " & saveErr & SaveAsFailedNote(saveAsPath) & vbCrLf & vbCrLf & _
                   "The workbook stays open so nothing is lost.", _
                   vbExclamation, "Summetry"
            Cancel = True
            Exit Sub
        End If
    End If

    ' The close-time backup (enabled, folder and retention read from
    ' Settings). All failure paths surface a message - see modBackup.
    modBackup.RunCloseBackup
    Application.ScreenUpdating = prevUpdating
    ' The close goes ahead: Excel's calculation setting is put back as it
    ' was found at the open
    RestoreCalculationFound
    Exit Sub

CloseFail:
    ' Excel's own close goes on from here: with changes still unsaved,
    ' Excel asks its own save question, and a save chosen there is made by
    ' Excel (Workbook_BeforeSave lets it through).
    errNum = Err.Number
    errDesc = Err.description
    mCloseFailed = True
    modFinance.RecoverFromError "Workbook_BeforeClose", errNum, errDesc, entryDepth, entryEvents
    MsgBox "An unexpected error (" & modFinance.ErrorDetail(errNum, errDesc) & ") interrupted the " & _
           "closing of " & ThisWorkbook.Name & ", so its backup may not have been made. If Excel " & _
           "now asks whether to save your changes, click Save to keep them.", vbCritical, "Summetry"
End Sub

Private Sub Workbook_BeforeSave(ByVal SaveAsUI As Boolean, Cancel As Boolean)
    ' Every saved file is marked as not running macros, so it shows the red
    ' line at the top of each sheet when it is opened with macros blocked;
    ' the mark comes off again once the save is done. A save Excel starts
    ' (Ctrl+S, the Save button, File > Save, Save As) is stopped here and
    ' made again by the workbook with the screen held, so the mark is never
    ' seen; Save As asks for the file name first, so nothing is marked until
    ' a name is chosen (after an unexpected error at the close, Excel's own
    ' save goes ahead instead). While AutoSave is on, Excel saves by itself
    ' every few seconds, keeps trying a save that is stopped, and saves
    ' again after any change made around a save, so the save is neither
    ' marked nor made again.
    Dim errNum As Long, errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean
    Dim saveAsPath As String, saveErr As String

    On Error GoTo BeforeSaveFail
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents
    If modFinance.AutoSaveIsOn() Then Exit Sub

    ' The workbook's own save, with the screen already held: mark the file
    If mOwnSave Then
        modFinance.MarkMacrosRunning False
        Exit Sub
    End If

    ' After an unexpected error at the close, the save Excel makes from its
    ' own save question goes ahead as Excel makes it, marked as every saved
    ' file is. A Save As window can be canceled, which leaves no after-save
    ' event to take the mark off again, so a Save As goes ahead unmarked.
    ' Excel's own save is let through once: the save after it is the
    ' workbook's own again.
    If mCloseFailed Then
        mCloseFailed = False
        If Not SaveAsUI Then modFinance.MarkMacrosRunning False
        Debug.Print "Workbook_BeforeSave: after an error at the close, Excel's own save goes ahead."
        Exit Sub
    End If

    ' Excel's save: stopped, and made again by the workbook. A workbook
    ' opened read-only, or never saved, is saved under a name chosen now.
    Cancel = True
    If SaveAsUI Or ThisWorkbook.ReadOnly Or Len(ThisWorkbook.Path) = 0 Then
        saveAsPath = modBackup.AskSaveAsPath()
        If Len(saveAsPath) = 0 Then Exit Sub
    End If
    If Not SaveHeld(saveAsPath, saveErr) Then
        MsgBox ThisWorkbook.Name & " could not be saved." & vbCrLf & vbCrLf & _
               "Excel reported: " & saveErr & SaveAsFailedNote(saveAsPath), _
               vbExclamation, "Summetry"
    End If
    Exit Sub

BeforeSaveFail:
    ' The save goes ahead without the mark, so nothing is lost: Excel's own
    ' save, or the workbook's own when the error came while marking it
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "Workbook_BeforeSave", errNum, errDesc, entryDepth, entryEvents
    If Not mOwnSave Then Cancel = False
End Sub

Private Sub Workbook_AfterSave(ByVal success As Boolean)
    ' The save is done (or failed): the workbook in use is marked as
    ' running macros again, without making Excel think it has changed.
    Dim errNum As Long, errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean

    On Error GoTo AfterSaveFail
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents
    modFinance.MarkMacrosRunning True
    Exit Sub

AfterSaveFail:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "Workbook_AfterSave", errNum, errDesc, entryDepth, entryEvents
End Sub

' Saves the workbook with the screen held, so the mark every saved file
' carries - put on by the save event, taken off after the save - and the
' sheets hidden for the moment of the save are never seen: to saveAsPath
' as a Save As when one is given (its format from its extension), else
' to its own file; its own file chosen as saveAsPath is
' saved again, unless the workbook was opened read-only. A Save As to a
' web address leaves Excel's own question about replacing a file on. True
' when the file was saved; when it was not, saveErr holds what Excel
' reported.
Private Function SaveHeld(ByVal saveAsPath As String, ByRef saveErr As String) As Boolean
    Dim errNum As Long, errDesc As String
    Dim prevUpdating As Boolean, prevAlerts As Boolean
    Dim wasSaved As Boolean, hiddenForSave As String

    SaveHeld = False
    saveErr = ""
    prevUpdating = Application.ScreenUpdating
    prevAlerts = Application.DisplayAlerts
    ' Amounts typed on Budgeting reach its table when the sheet is left; a
    ' save made while Budgeting shows saves them first, so the saved file
    ' holds them in the table as well as on the grid.
    If TypeName(ThisWorkbook.ActiveSheet) = "Worksheet" Then
        If ThisWorkbook.ActiveSheet.Name = modFinance.SH_BUDGET_MANAGER Then modBudget.SaveGridShown
    End If
    Application.ScreenUpdating = False
    ' A report, the Loan Wizard and anything Developer Mode showed are
    ' hidden for the moment of the save, so the saved file shows what an
    ' open shows, and are shown again after it
    wasSaved = ThisWorkbook.Saved
    hiddenForSave = modDev.HideSheetsForSave()
    mOwnSave = True
    On Error Resume Next
    Err.Clear
    If Len(saveAsPath) = 0 Then
        ThisWorkbook.Save
    ElseIf Not ThisWorkbook.ReadOnly And _
           StrComp(saveAsPath, modBackup.LocalFullNameOfWorkbook(ThisWorkbook), vbTextCompare) = 0 Then
        ThisWorkbook.Save
    Else
        ' Replacing a file of the same name was asked about with the name.
        ' At a web address this workbook cannot see such a file, so Excel's
        ' own question stays on for that save.
        Application.DisplayAlerts = modBackup.IsWebAddress(saveAsPath)
        ThisWorkbook.SaveAs fileName:=saveAsPath, fileFormat:=modBackup.FileFormatFor(saveAsPath)
    End If
    errNum = Err.Number
    errDesc = Err.description
    Application.DisplayAlerts = prevAlerts
    mOwnSave = False
    ' The mark comes off here too, in case the save stopped before Excel's
    ' after-save event
    modFinance.MarkMacrosRunning True
    If Len(hiddenForSave) > 0 Then
        modDev.ShowSheetsAfterSave hiddenForSave
        ' Showing them again is not a change to save
        If errNum = 0 Then
            ThisWorkbook.Saved = True
        Else
            ThisWorkbook.Saved = wasSaved
        End If
    End If
    Application.ScreenUpdating = prevUpdating
    On Error GoTo 0
    If errNum <> 0 Then
        saveErr = errDesc
        Debug.Print "SaveHeld: the workbook was not saved - " & errNum & " - " & errDesc
        Exit Function
    End If
    SaveHeld = True
End Function

' The line a failed save adds after Excel's reason when the file was chosen
' in the Save As window: Excel's own reason for a failed Save As does not say
' why. At a web address Excel asks before it replaces a file, and a No there
' reaches this workbook as a failed save.
Private Function SaveAsFailedNote(ByVal saveAsPath As String) As String
    If Len(saveAsPath) = 0 Then
        SaveAsFailedNote = ""
    ElseIf modBackup.IsWebAddress(saveAsPath) Then
        SaveAsFailedNote = vbCrLf & vbCrLf & "If you chose not to replace a file there, " & _
                           "nothing was saved."
    Else
        SaveAsFailedNote = vbCrLf & vbCrLf & "The file you chose may be open in Excel or " & _
                           "read-only. Close it, or choose another name, and try again."
    End If
End Function

' Notes Excel's calculation setting (automatic or manual) when this
' workbook opens beside another open workbook: the setting is then the
' user's own, kept for that other workbook, and this workbook switches it
' to automatic for as long as it is open. Opened alone, Excel takes the
' setting from this workbook's own file, so there is nothing to keep.
Private Sub NoteCalculationFound()
    Dim errNum As Long, errDesc As String

    On Error GoTo NoteFail
    mCalcNoted = False
    If Application.Workbooks.count > 1 Then
        mCalcFound = Application.Calculation
        mCalcNoted = True
        If mCalcFound <> xlCalculationAutomatic Then
            Debug.Print "Workbook_Open: Excel's calculation was not on automatic (setting " & _
                        mCalcFound & "); it is put back when " & ThisWorkbook.Name & " closes."
        End If
    End If
    Exit Sub

NoteFail:
    errNum = Err.Number
    errDesc = Err.description
    mCalcNoted = False
    Debug.Print "NoteCalculationFound: Excel's calculation setting was not noted - " & _
                errNum & " - " & errDesc
End Sub

' Puts Excel's calculation setting back as NoteCalculationFound found it,
' once the close is going ahead. Changing the setting is not a change to
' save, so a saved workbook stays saved and Excel asks nothing more.
Private Sub RestoreCalculationFound()
    Dim errNum As Long, errDesc As String
    Dim wasSaved As Boolean

    On Error GoTo RestoreFail
    If Not mCalcNoted Then Exit Sub
    If Application.Calculation = mCalcFound Then Exit Sub
    ' Another copy of this workbook that is still open counts on automatic
    ' calculation, so the setting is left as it is
    If AnotherCopyIsOpen() Then
        Debug.Print "Workbook_BeforeClose: Excel's calculation setting was not put back: " & _
                    "another copy of this workbook is still open."
        Exit Sub
    End If
    wasSaved = ThisWorkbook.Saved
    Application.Calculation = mCalcFound
    mCalcPutBack = True
    If wasSaved Then ThisWorkbook.Saved = True
    Debug.Print "Workbook_BeforeClose: Excel's calculation setting was put back as it was " & _
                "found at the open (setting " & mCalcFound & ")."
    Exit Sub

RestoreFail:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "RestoreCalculationFound: Excel's calculation setting was not put back - " & _
                errNum & " - " & errDesc
End Sub

' True when another open workbook holds the cell every copy of this
' workbook marks its saved files with, found by its name: a copy of this
' workbook is open beside this one.
Private Function AnotherCopyIsOpen() As Boolean
    Dim wb As Workbook
    Dim nm As Object

    AnotherCopyIsOpen = False
    For Each wb In Application.Workbooks
        If Not wb Is ThisWorkbook Then
            For Each nm In wb.names
                If StrComp(nm.Name, "Config_MacrosOff", vbTextCompare) = 0 Then
                    AnotherCopyIsOpen = True
                    Exit Function
                End If
            Next nm
        End If
    Next wb
End Function

Private Sub Workbook_SheetSelectionChange(ByVal Sh As Object, ByVal target As Range)
    ' Does nothing but after a close that put Excel's calculation setting
    ' back and then did not happen: the workbook is still in use, so its
    ' calculation is switched to automatic again
    Dim errNum As Long, errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean
    Dim wasSaved As Boolean

    On Error GoTo SelectionFail
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents
    If Not mCalcPutBack Then Exit Sub
    If entryDepth > 0 Then Exit Sub
    mCalcPutBack = False
    If Application.Calculation <> xlCalculationAutomatic Then
        wasSaved = ThisWorkbook.Saved
        Application.Calculation = xlCalculationAutomatic
        If wasSaved Then ThisWorkbook.Saved = True
        Debug.Print "Workbook_SheetSelectionChange: " & ThisWorkbook.Name & " stayed open after " & _
                    "its close; calculation is automatic again."
    End If
    Exit Sub

SelectionFail:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "Workbook_SheetSelectionChange", errNum, errDesc, entryDepth, entryEvents
End Sub

Private Sub Workbook_SheetCalculate(ByVal Sh As Object)
    ' Keeps the four spill-report print areas sized to their
    ' tables. SheetCalculate fires AFTER recalculation, so the
    ' spill extents read here are current -- and it fires when a
    ' report table resizes due to data edits made on OTHER
    ' sheets, not just filter changes on the report itself.
    ' (SheetChange rejected: fires BEFORE recalc = stale reads.
    ' BeforePrint never fires on this Excel build; that handler
    ' remains as a harmless backstop only.)
    Select Case Sh.Name
        Case modFinance.SH_REPORT_ACCTS, modFinance.SH_REPORT_TRANS, _
             modFinance.SH_REPORT_SPEND_BUDGET, modFinance.SH_REPORT_AMORT
            On Error Resume Next
            modReports.RefreshSpillPrintAreas Sh.Name
            On Error GoTo 0
    End Select

End Sub

Private Sub Workbook_SheetActivate(ByVal Sh As Object)
    ' Fit the sheet's zoom to the window the first time it shows this
    ' session (and again after a window resize)
    Dim errNum As Long, errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean

    On Error GoTo ActivateFail
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents
    If TypeName(Sh) = "Worksheet" Then modView.FitZoomToWindow Sh
    Exit Sub

ActivateFail:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "Workbook_SheetActivate", errNum, errDesc, entryDepth, entryEvents
End Sub

Private Sub Workbook_WindowResize(ByVal Wn As Window)
    ' A window that grew re-fits upward; a window that shrank changes nothing
    Dim errNum As Long, errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean

    On Error GoTo ResizeFail
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents
    modView.OnWindowResize
    Exit Sub

ResizeFail:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "Workbook_WindowResize", errNum, errDesc, entryDepth, entryEvents
End Sub

