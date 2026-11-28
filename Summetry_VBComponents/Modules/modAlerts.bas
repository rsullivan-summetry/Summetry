Attribute VB_Name = "modAlerts"
' === modAlerts ============================================================
' Dashboard alerts orchestration. Collects alert records from detector
' functions across the codebase, filters out dismissed/snoozed alerts via
' tbl_AlertState, sorts by priority, and fills the DB_AlertMessage card
' top-down with row hiding for unused capacity.
'
' Alert records are Scripting.Dictionary objects with keys:
'   Priority    Long (1=High, 2=Low, 3=Info)
'   Category    String (e.g., "ARM")
'   Message     String
'   DetectedAt  Date
'   AlertID     String (stable identity; empty -> not dismissable)
'
' Dismiss/snooze persistence lives in tbl_AlertState on data_alerts.
' Action dropdowns at DB_AlertAction trigger ProcessAlertAction from
' Dashboard Worksheet_Change. A dismissal lasts while what its reminder
' reports stays true (the reminder is offered again under the same ID),
' and a snooze lasts its days at most: each refresh removes the dismissed
' and snoozed rows its detectors no longer offer.
' ===========================================================================
Option Explicit

Public Const ALERT_PRIORITY_HIGH As Long = 1
Public Const ALERT_PRIORITY_LOW As Long = 2
Public Const ALERT_PRIORITY_INFO As Long = 3

' Factory: build a new alert record dictionary.
Public Function NewAlertRecord(ByVal priority As Long, _
                                ByVal category As String, _
                                ByVal msg As String, _
                                Optional ByVal alertID As String = "") As Object
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d.Add "Priority", priority
    d.Add "Category", category
    d.Add "Message", msg
    d.Add "DetectedAt", Now
    d.Add "AlertID", alertID
    Set NewAlertRecord = d
End Function

Public Sub RefreshDashboardAlerts(Optional ByVal assumeForecastFresh As Boolean = False)
    Dim alerts As Collection
    Dim ranFamilies As Object
    Set alerts = New Collection

    On Error GoTo CleanFail

    modFinance.BeginBatch

    ' --- Sweep expired snoozes ---
    SweepStaleSnoozes

    ' Each detector that runs notes the start of the reminder IDs it
    ' answers for (ranFamilies), so a dismissal or snooze it no longer
    ' offers can be removed below; a detector switched off on Settings
    ' does not run, and its dismissals are kept.
    Set ranFamilies = CreateObject("Scripting.Dictionary")

    ' --- First-run onboarding (ungated; self-clears once an account exists) ---
    MergeAlerts alerts, CollectGettingStartedAlert()
    ranFamilies("GETTING-STARTED") = True

    ' --- Scheduler detectors ---

    If GetAlertSetting("Config_AlertSchedOverdue", True) Then
        MergeAlerts alerts, modScheduler.CollectSchedOverdueSummary()
        ranFamilies("SCHED-OVERDUE-") = True
    End If

    If GetAlertSetting("Config_AlertSchedDueToday", True) Then
        MergeAlerts alerts, modScheduler.CollectSchedDueTodaySummary()
        ranFamilies("SCHED-DUE-TODAY-") = True
    End If

    If GetAlertSetting("Config_AlertInfreqUpcoming", True) Then
        MergeAlerts alerts, modScheduler.CollectInfreqUpcomingAlerts()
        ranFamilies("SCHED-INFREQ-") = True
    End If

    ' Auto-Pay confirmations always run (no toggle)
    MergeAlerts alerts, modScheduler.CollectAutoPayConfirmAlerts()
    ranFamilies("AUTOPAY-") = True

    ' A scheduled transaction the forecast can't read always shows (no
    ' toggle)
    MergeAlerts alerts, modCashFlow.CollectUnreadableScheduleAlerts()
    ranFamilies("SCHED-UNREADABLE-") = True

    ' --- Account-specific detectors ---

    If GetAlertSetting("Config_AlertARM", True) Then
        MergeAlerts alerts, modAmortization.CollectARMAlerts()
        ranFamilies("ARM-") = True
    End If

    If GetAlertSetting("Config_AlertHELOCDraw", True) Then
        MergeAlerts alerts, modAmortization.CollectHELOCDrawPeriodAlerts()
        MergeAlerts alerts, modAmortization.CollectHELOCRepaymentNotices()
        ranFamilies("HELOCDRAW-") = True
        ranFamilies("HELOCREPAY-") = True
    End If

    If GetAlertSetting("Config_AlertCCLimit", True) Then
        MergeAlerts alerts, modCreditCard.CollectCCLimitAlerts()
        ranFamilies("CC-LIMIT-") = True
    End If

    If GetAlertSetting("Config_AlertHELOCLimit", True) Then
        MergeAlerts alerts, modAmortization.CollectHELOCLimitAlerts()
        ranFamilies("HELOC-LIMIT-") = True
    End If

    If GetAlertSetting("Config_AlertIntroRate", True) Then
        MergeAlerts alerts, modCreditCard.CollectIntroRateAlerts()
        ranFamilies("CC-INTRO-") = True
    End If

    ' --- Cross-module detectors ---

    If GetAlertSetting("Config_AlertCashFlow", True) Then
        MergeAlerts alerts, modCashFlow.CollectCashFlowOverdrawAlert(assumeForecastFresh)
        ranFamilies("CASHFLOW-OVERDRAW-") = True
    End If

    If GetAlertSetting("Config_AlertReconOverdue", True) Then
        MergeAlerts alerts, modBankReconciliation.CollectReconOverdueAlerts()
        ranFamilies("RECON-OVERDUE-") = True
    End If

    If GetAlertSetting("Config_AlertBudgetOverspend", True) Then
        MergeAlerts alerts, modBudget.CollectBudgetOverspendAlerts()
        ranFamilies("BUDGET-OVERSPEND-") = True
    End If

    If GetAlertSetting("Config_AlertDebtIncrease", True) Then
        MergeAlerts alerts, modDebtPlan.CollectDebtIncreaseAlert()
        ranFamilies("DEBT-INCREASE-") = True
    End If

    If GetAlertSetting("Config_AlertStaleAsset", True) Then
        MergeAlerts alerts, modAccountMgmt.CollectStaleAssetAlerts()
        ranFamilies("STALE-ASSET-") = True
    End If

    ' --- modAlerts-internal date-window detectors ---

    If GetAlertSetting("Config_AlertRollover", True) Then
        MergeAlerts alerts, CollectRolloverReminder()
        ranFamilies("ROLLOVER-") = True
    End If

    If GetAlertSetting("Config_AlertTaxDue", True) Then
        MergeAlerts alerts, CollectTaxDueReminder()
        ranFamilies("TAX-DUE-") = True
    End If

    ' --- Remove what is no longer offered, then filter, sort, write ---
    PruneAlertStateNotOffered alerts, ranFamilies
    Set alerts = FilterSuppressedAlerts(alerts)
    SortAlerts alerts
    WriteAlertsToDashboard alerts

CleanExit:
    modFinance.EndBatch
    Exit Sub

CleanFail:
    Dim errNum As Long, errDesc As String
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "RefreshDashboardAlerts error: " & errNum & " - " & errDesc
    modFinance.OpenStepReport "note", "the Dashboard reminders", modFinance.ErrorDetail(errNum, errDesc)
    Resume CleanExit
End Sub

' Called by Dashboard Worksheet_Change when DB_AlertAction dropdown changes.
' Reads the AlertID at the same row offset, applies the action, resets the
' dropdown to default, and refreshes the card.
Public Sub ProcessAlertAction(actionCell As Range)
    Dim wsDash As Worksheet
    Set wsDash = ThisWorkbook.Worksheets(modFinance.SH_DASHBOARD)

    Dim rngAction As Range, rngAlertID As Range
    On Error Resume Next
    Set rngAction = wsDash.Range("DB_AlertAction")
    Set rngAlertID = wsDash.Range("DB_AlertID")
    On Error GoTo 0

    If rngAction Is Nothing Or rngAlertID Is Nothing Then Exit Sub

    Dim rowOffset As Long
    rowOffset = actionCell.row - rngAction.row + 1
    If rowOffset < 1 Or rowOffset > rngAction.Rows.count Then Exit Sub

    Dim selectedAction As String
    selectedAction = CStr(modFinance.Nz(actionCell.Value, ""))

    Dim alertID As String
    alertID = CStr(modFinance.Nz(rngAlertID.Cells(rowOffset, 1).Value, ""))

    ' No-op cases. A row with no reminder (the "+n more" line) keeps no
    ' action: one chosen there is emptied again.
    If alertID = "" Then
        If selectedAction <> "" Then
            Application.EnableEvents = False
            actionCell.ClearContents
            Application.EnableEvents = True
        End If
        Exit Sub
    End If
    If selectedAction = "" Or selectedAction = "Keep reminder active" Then Exit Sub

    Application.EnableEvents = False

    Select Case selectedAction
        Case "Dismiss reminder"
            RegisterDismiss alertID
        Case "Remind in 7 days"
            RegisterSnooze alertID, 7
    End Select

    ' Reset dropdown to default
    actionCell.Value = "Keep reminder active"

    ' Refresh the card (alert should now be suppressed and hidden)
    RefreshDashboardAlerts

    Application.EnableEvents = True
End Sub

' ----- Private helpers -----

' Reads a Boolean Settings flag named range. Returns defaultVal if missing.
Private Function GetAlertSetting(ByVal rangeName As String, _
                                  ByVal defaultVal As Boolean) As Boolean
    Dim v As Variant
    On Error Resume Next
    v = ThisWorkbook.names(rangeName).RefersToRange.Value
    On Error GoTo 0
    If IsEmpty(v) Or IsNull(v) Then
        GetAlertSetting = defaultVal
    Else
        GetAlertSetting = modFinance.IsYesOrTrue(v)
    End If
End Function

' Merges items from one Collection into another. Tolerates Nothing.
Private Sub MergeAlerts(master As Collection, additions As Collection)
    If additions Is Nothing Then Exit Sub
    Dim rec As Variant
    For Each rec In additions
        master.Add rec
    Next rec
End Sub

' In-place insertion sort. Priority asc, then DetectedAt asc.
Private Sub SortAlerts(coll As Collection)
    Dim n As Long
    n = coll.count
    If n <= 1 Then Exit Sub

    Dim arr() As Object
    ReDim arr(1 To n)
    Dim i As Long
    For i = 1 To n
        Set arr(i) = coll(i)
    Next i

    Dim j As Long
    Dim key As Object
    For i = 2 To n
        Set key = arr(i)
        j = i - 1
        Do While j >= 1
            If arr(j)("Priority") < key("Priority") Then Exit Do
            If arr(j)("Priority") = key("Priority") Then
                If arr(j)("DetectedAt") <= key("DetectedAt") Then Exit Do
            End If
            Set arr(j + 1) = arr(j)
            j = j - 1
        Loop
        Set arr(j + 1) = key
    Next i

    Do While coll.count > 0
        coll.Remove 1
    Loop
    For i = 1 To n
        coll.Add arr(i)
    Next i
End Sub

' Returns a new Collection containing only non-suppressed alerts. The
' dismissed and snoozed reminders are read from tbl_AlertState once, when
' the first reminder that can be dismissed is checked, and that list
' answers for every reminder of the refresh: nothing writes the table
' while the reminders are filtered (expired snoozes are swept before the
' detectors run; a one-day reminder is marked shown after the card is
' written).
Private Function FilterSuppressedAlerts(alerts As Collection) As Collection
    Dim result As Collection
    Dim suppressedIDs As Object
    Set result = New Collection
    Set FilterSuppressedAlerts = result

    Dim rec As Variant
    Dim alertID As String
    For Each rec In alerts
        alertID = CStr(rec("AlertID"))
        If alertID = "" Then
            ' Alerts without IDs can't be dismissed; always include
            result.Add rec
        Else
            If suppressedIDs Is Nothing Then Set suppressedIDs = SuppressedAlertIDs()
            If Not suppressedIDs.Exists(alertID) Then result.Add rec
        End If
    Next rec
End Function

' Every AlertID that tbl_AlertState holds as dismissed, or as snoozed with
' SnoozeUntil after today, read from the table in one block. Empty when
' the table has no rows.
Private Function SuppressedAlertIDs() As Object
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    Set SuppressedAlertIDs = d

    Dim tbl As ListObject
    Set tbl = modFinance.GetTable("tbl_AlertState")
    If tbl Is Nothing Then Exit Function
    If tbl.ListRows.count = 0 Then Exit Function

    Dim colAlertID As Long, colAction As Long, colSnoozeUntil As Long
    colAlertID = tbl.ListColumns("AlertID").Index
    colAction = tbl.ListColumns("Action").Index
    colSnoozeUntil = tbl.ListColumns("SnoozeUntil").Index

    Dim todayDate As Date
    todayDate = CDate(ThisWorkbook.names("Config_TodayNonVol").RefersToRange.Value)

    Dim body As Variant
    body = modFinance.ReadTableBody(tbl)
    If Not IsArray(body) Then Exit Function

    Dim i As Long
    Dim rowAlertID As String, rowAction As String
    Dim rowSnoozeUntil As Variant

    For i = 1 To UBound(body, 1)
        rowAlertID = CStr(modFinance.Nz(body(i, colAlertID), ""))
        If rowAlertID <> "" Then
            rowAction = CStr(modFinance.Nz(body(i, colAction), ""))
            If rowAction = "Dismissed" Then
                d(rowAlertID) = True
            ElseIf rowAction = "Snoozed" Then
                rowSnoozeUntil = body(i, colSnoozeUntil)
                If IsDate(rowSnoozeUntil) Then
                    If CDate(rowSnoozeUntil) > todayDate Then d(rowAlertID) = True
                End If
            End If
        End If
    Next i
End Function

' Records a permanent dismissal for alertID in tbl_AlertState.
Public Sub RegisterDismiss(ByVal alertID As String)
    AddAlertStateEntry alertID, "Dismissed", 0
End Sub

' Records a temporary snooze for alertID for the next 'days' days.
Private Sub RegisterSnooze(ByVal alertID As String, ByVal days As Long)
    Dim todayDate As Date
    todayDate = CDate(ThisWorkbook.names("Config_TodayNonVol").RefersToRange.Value)
    AddAlertStateEntry alertID, "Snoozed", DateAdd("d", days, todayDate)
End Sub

' Adds or replaces an alert state entry. Removes any existing entry for the
' same alertID first (so toggling dismiss/snooze updates cleanly).
Private Sub AddAlertStateEntry(ByVal alertID As String, _
                                ByVal action As String, _
                                ByVal snoozeUntil As Variant)
    If alertID = "" Then Exit Sub

    Dim tbl As ListObject
    Set tbl = modFinance.GetTable("tbl_AlertState")
    If tbl Is Nothing Then Exit Sub

    RemoveAlertStateEntry alertID

    Dim newRow As ListRow
    Set newRow = tbl.ListRows.Add

    Dim colAlertID As Long, colAction As Long, colSnoozeUntil As Long
    colAlertID = tbl.ListColumns("AlertID").Index
    colAction = tbl.ListColumns("Action").Index
    colSnoozeUntil = tbl.ListColumns("SnoozeUntil").Index

    newRow.Range.Cells(1, colAlertID).Value = alertID
    newRow.Range.Cells(1, colAction).Value = action
    If action = "Snoozed" Then
        newRow.Range.Cells(1, colSnoozeUntil).Value = CDate(snoozeUntil)
    End If
End Sub

' Removes the entry (if any) for alertID from tbl_AlertState.
Private Sub RemoveAlertStateEntry(ByVal alertID As String)
    Dim tbl As ListObject
    Set tbl = modFinance.GetTable("tbl_AlertState")
    If tbl Is Nothing Then Exit Sub
    If tbl.ListRows.count = 0 Then Exit Sub

    Dim colAlertID As Long
    colAlertID = tbl.ListColumns("AlertID").Index

    Dim i As Long
    For i = tbl.ListRows.count To 1 Step -1
        If CStr(modFinance.Nz(tbl.ListRows(i).Range.Cells(1, colAlertID).Value, "")) = alertID Then
            tbl.ListRows(i).Delete
            Exit For
        End If
    Next i
End Sub

' Removes Snoozed entries whose SnoozeUntil <= today (snooze period expired).
' Called once per refresh.
Private Sub SweepStaleSnoozes()
    Dim tbl As ListObject
    Set tbl = modFinance.GetTable("tbl_AlertState")
    If tbl Is Nothing Then Exit Sub
    If tbl.ListRows.count = 0 Then Exit Sub

    Dim colAction As Long, colSnoozeUntil As Long
    colAction = tbl.ListColumns("Action").Index
    colSnoozeUntil = tbl.ListColumns("SnoozeUntil").Index

    Dim todayDate As Date
    todayDate = CDate(ThisWorkbook.names("Config_TodayNonVol").RefersToRange.Value)

    Dim i As Long
    Dim rowAction As String
    Dim rowSnoozeUntil As Variant

    For i = tbl.ListRows.count To 1 Step -1
        rowAction = CStr(modFinance.Nz(tbl.ListRows(i).Range.Cells(1, colAction).Value, ""))
        If rowAction = "Snoozed" Then
            rowSnoozeUntil = tbl.ListRows(i).Range.Cells(1, colSnoozeUntil).Value
            If IsDate(rowSnoozeUntil) Then
                If CDate(rowSnoozeUntil) <= todayDate Then
                    tbl.ListRows(i).Delete
                End If
            Else
                ' Snoozed without date - garbage, delete
                tbl.ListRows(i).Delete
            End If
        End If
    Next i
End Sub

' ============================================================
' A dismissal lasts while what its reminder reports stays true; a snooze
' lasts its days at most. Each refresh removes from tbl_AlertState the
' Dismissed and Snoozed rows whose reminder it did not offer, among the ID
' families whose detectors ran (ranFamilies: the start of the IDs a
' detector gives -> True). A family whose detector is switched off on
' Settings keeps its rows, and a one-day reminder's Pending or Shown row is
' left to its own routines. A reminder whose ID carries what it reports
' (an account and its last reconciliation, a count of overdue schedules
' and the newest overdue date) is offered under the same ID while that
' holds, and so stays dismissed. A failure leaves the rows as they are.
' ============================================================
Private Sub PruneAlertStateNotOffered(alerts As Collection, ranFamilies As Object)
    Dim tbl As ListObject
    Dim offeredIDs As Object
    Dim rec As Variant
    Dim body As Variant
    Dim colAlertID As Long, colAction As Long
    Dim i As Long
    Dim rowID As String, rowAction As String
    Dim fam As Variant
    Dim inFamily As Boolean
    Dim removed As Long
    Dim errNum As Long, errDesc As String

    On Error GoTo PruneFail
    If ranFamilies Is Nothing Then Exit Sub
    Set tbl = modFinance.GetTable("tbl_AlertState")
    If tbl Is Nothing Then Exit Sub
    If tbl.ListRows.count = 0 Then Exit Sub

    Set offeredIDs = CreateObject("Scripting.Dictionary")
    For Each rec In alerts
        If CStr(rec("AlertID")) <> "" Then offeredIDs(CStr(rec("AlertID"))) = True
    Next rec

    colAlertID = tbl.ListColumns("AlertID").Index
    colAction = tbl.ListColumns("Action").Index
    body = modFinance.ReadTableBody(tbl)
    If Not IsArray(body) Then Exit Sub

    ' The rows are read once and removed from the bottom up
    removed = 0
    For i = UBound(body, 1) To 1 Step -1
        rowAction = modFinance.CellKey(body(i, colAction))
        If rowAction = "Dismissed" Or rowAction = "Snoozed" Then
            rowID = modFinance.CellKey(body(i, colAlertID))
            If rowID <> "" Then
                If Not offeredIDs.Exists(rowID) Then
                    inFamily = False
                    For Each fam In ranFamilies.keys
                        If Left$(rowID, Len(CStr(fam))) = CStr(fam) Then
                            inFamily = True
                            Exit For
                        End If
                    Next fam
                    If inFamily Then
                        tbl.ListRows(i).Delete
                        removed = removed + 1
                    End If
                End If
            End If
        End If
    Next i
    If removed > 0 Then
        Debug.Print "PruneAlertStateNotOffered: " & removed & " dismissed or snoozed reminder row(s) " & _
                    "no longer offered were removed."
    End If
    Exit Sub

PruneFail:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "PruneAlertStateNotOffered error: " & errNum & " - " & errDesc & _
                "; the dismissed and snoozed reminders were left as they are."
End Sub

' Merge-cell-aware ClearContents.
Private Sub ClearCellSafe(target As Range)
    If target.MergeCells Then
        target.MergeArea.ClearContents
    Else
        target.ClearContents
    End If
End Sub

' Writes alert records to the Dashboard card using stride indexing.
' Range layout: 20 rows. Odd offsets (1, 3, 5, ..., 19) are spacer rows.
' Even offsets (2, 4, 6, ..., 20) are alert rows; alertIndex = offset / 2.
' More reminders than alert rows: the last alert row says how many are not
' shown. Visibility: the rows written and their spacers show; the rest hide.
Private Sub WriteAlertsToDashboard(alerts As Collection)
    Dim wsDash As Worksheet
    Set wsDash = ThisWorkbook.Worksheets(modFinance.SH_DASHBOARD)

    Dim rngCard As Range
    Dim rngPriority As Range
    Dim rngAlertID As Range
    Dim rngAction As Range

    On Error Resume Next
    Set rngCard = wsDash.Range("DB_AlertMessage")
    Set rngPriority = wsDash.Range("DB_AlertPriority")
    Set rngAlertID = wsDash.Range("DB_AlertID")
    Set rngAction = wsDash.Range("DB_AlertAction")
    On Error GoTo 0

    If rngCard Is Nothing Then
        Debug.Print "WriteAlertsToDashboard: the Dashboard has no DB_AlertMessage range; " & _
                    "no reminders were written."
        modFinance.OpenStepReport "note", "the Dashboard reminders"
        Exit Sub
    End If

    Dim i As Long
    On Error GoTo CleanFail

    modFinance.UnprotectSheet wsDash

    Dim firstRow As Long, rowSpan As Long
    firstRow = rngCard.row
    rowSpan = rngCard.Rows.count  ' 20 (10 alert rows + 10 spacer rows)

    Dim maxAlerts As Long
    maxAlerts = rowSpan \ 2  ' 10

    Dim alertCount As Long: alertCount = alerts.count
    Dim writeCount As Long
    Dim moreCount As Long
    writeCount = alertCount
    moreCount = 0
    ' More reminders than rows: the last row says how many are not shown
    If alertCount > maxAlerts Then
        writeCount = maxAlerts - 1
        moreCount = alertCount - writeCount
    End If

    Dim visibleRows As Long
    ' Each visible row needs its preceding spacer too
    If moreCount > 0 Then
        visibleRows = maxAlerts * 2
    Else
        visibleRows = writeCount * 2
    End If

    Dim cellInRow As Range, priorityCell As Range
    Dim alertIDCell As Range, actionCell As Range
    Dim rec As Object
    Dim alertIndex As Long
    Dim isAlertRow As Boolean
    Dim writtenIDs As Object
    Set writtenIDs = CreateObject("Scripting.Dictionary")

    For i = 1 To rowSpan
        ' Even offsets are alert rows; odd offsets are spacers (skip content)
        isAlertRow = (i Mod 2 = 0)

        If isAlertRow Then
            alertIndex = i \ 2  ' 1..10

            Set cellInRow = rngCard.Cells(i, 1)
            ClearCellSafe cellInRow

            If Not rngPriority Is Nothing Then
                Set priorityCell = rngPriority.Cells(i, 1)
                priorityCell.ClearContents
            End If

            If Not rngAlertID Is Nothing Then
                Set alertIDCell = rngAlertID.Cells(i, 1)
                alertIDCell.ClearContents
            End If

            If Not rngAction Is Nothing Then
                Set actionCell = rngAction.Cells(i, 1)
            End If

            If alertIndex <= writeCount Then
                Set rec = alerts(alertIndex)
                cellInRow.Value = CStr(rec("Message"))
                If CStr(rec("AlertID")) <> "" Then writtenIDs(CStr(rec("AlertID"))) = True

                If Not rngPriority Is Nothing Then
                    priorityCell.Value = CLng(rec("Priority"))
                End If

                If Not rngAlertID Is Nothing Then
                    alertIDCell.Value = CStr(rec("AlertID"))
                End If

                If Not rngAction Is Nothing Then
                    actionCell.Value = "Keep reminder active"
                End If
            ElseIf moreCount > 0 And alertIndex = writeCount + 1 Then
                ' Not a reminder: no ID, no priority and no action
                cellInRow.Value = "+" & modFinance.CountText(moreCount, "more reminder", _
                                  "more reminders") & " not shown."
                If Not rngAction Is Nothing Then
                    actionCell.ClearContents
                End If
            Else
                If Not rngAction Is Nothing Then
                    actionCell.ClearContents
                End If
            End If
        End If
        ' Spacer rows: no content writes. Visibility handled below.

        ' Hide/show this row based on the visible window
        If i <= visibleRows Then
            If wsDash.Rows(firstRow + i - 1).Hidden Then
                wsDash.Rows(firstRow + i - 1).Hidden = False
            End If
        Else
            If Not wsDash.Rows(firstRow + i - 1).Hidden Then
                wsDash.Rows(firstRow + i - 1).Hidden = True
            End If
        End If
    Next i

    ' A one-day reminder written just now is recorded as shown today
    MarkOneDayRemindersShown writtenIDs

CleanExit:
    modFinance.ReprotectSheet wsDash
    Exit Sub

CleanFail:
    Dim errNum As Long, errDesc As String
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "WriteAlertsToDashboard error: " & errNum & " - " & errDesc & _
                " (row index " & i & ")"
    modFinance.OpenStepReport "note", "the Dashboard reminders", modFinance.ErrorDetail(errNum, errDesc)
    Resume CleanExit
End Sub

' A reminder shown only on the day it first appears on the card (a HELOC
' that has just entered its repayment period). The action that causes it
' queues it here, as "Pending" in tbl_AlertState; its detector asks
' OneDayReminderDue on every refresh, and the card writer records it as
' "Shown", with that day in the SnoozeUntil column, once it has been
' written to the card. A failure costs this reminder only, and is named in
' the message an open ends with.
Public Sub QueueOneDayReminder(ByVal alertID As String)
    Dim errNum As Long, errDesc As String
    If alertID = "" Then Exit Sub
    On Error GoTo QueueFail
    If modFinance.GetTable("tbl_AlertState") Is Nothing Then
        Debug.Print "QueueOneDayReminder: tbl_AlertState not found; " & alertID & " will not be shown."
        modFinance.OpenStepReport "note", "the Dashboard reminders"
        Exit Sub
    End If
    AddAlertStateEntry alertID, "Pending", 0
    Exit Sub

QueueFail:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "QueueOneDayReminder error: " & errNum & " - " & errDesc & " (" & alertID & ")"
    modFinance.OpenStepReport "note", "the Dashboard reminders", modFinance.ErrorDetail(errNum, errDesc)
End Sub

' True when a one-day reminder may show now: from the time it is queued
' until it has been on the card, and then for the rest of the day it was
' first written there. False before it is queued, on any later day, and
' once it is dismissed or snoozed (a snoozed one does not come back: it
' shows on its first day only). It changes nothing: a reminder that does
' not fit on the card stays queued for the next refresh.
Public Function OneDayReminderDue(ByVal alertID As String) As Boolean
    Dim tbl As ListObject
    Dim i As Long
    Dim colAlertID As Long, colAction As Long, colSnoozeUntil As Long
    Dim todayDate As Date
    Dim shownOn As Variant
    Dim errNum As Long, errDesc As String

    OneDayReminderDue = False
    If alertID = "" Then Exit Function
    On Error GoTo DueFail

    Set tbl = modFinance.GetTable("tbl_AlertState")
    If tbl Is Nothing Then
        Debug.Print "OneDayReminderDue: tbl_AlertState not found; " & alertID & " not shown."
        Exit Function
    End If
    If tbl.ListRows.count = 0 Then Exit Function

    colAlertID = tbl.ListColumns("AlertID").Index
    colAction = tbl.ListColumns("Action").Index
    colSnoozeUntil = tbl.ListColumns("SnoozeUntil").Index
    todayDate = CDate(ThisWorkbook.names("Config_TodayNonVol").RefersToRange.Value)

    For i = 1 To tbl.ListRows.count
        If CStr(modFinance.Nz(tbl.ListRows(i).Range.Cells(1, colAlertID).Value, "")) = alertID Then
            Select Case CStr(modFinance.Nz(tbl.ListRows(i).Range.Cells(1, colAction).Value, ""))
                Case "Pending"
                    OneDayReminderDue = True
                Case "Shown"
                    shownOn = tbl.ListRows(i).Range.Cells(1, colSnoozeUntil).Value
                    If IsDate(shownOn) Then
                        OneDayReminderDue = (Int(CDate(shownOn)) = Int(todayDate))
                    End If
            End Select
            Exit Function
        End If
    Next i
    Exit Function

DueFail:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "OneDayReminderDue error: " & errNum & " - " & errDesc & " (" & alertID & ")"
    modFinance.OpenStepReport "note", "the Dashboard reminders", modFinance.ErrorDetail(errNum, errDesc)
    OneDayReminderDue = False
End Function

' The reminders just written to the card: each one-day reminder among them
' still queued ("Pending") is recorded as "Shown" today, so it shows for
' the rest of today only. A failure here leaves it queued, so it shows
' again at the next refresh; the card itself is already written.
Private Sub MarkOneDayRemindersShown(writtenIDs As Object)
    Dim tbl As ListObject
    Dim i As Long
    Dim colAlertID As Long, colAction As Long, colSnoozeUntil As Long
    Dim todayDate As Date
    Dim rowID As String
    Dim errNum As Long, errDesc As String

    If writtenIDs Is Nothing Then Exit Sub
    If writtenIDs.count = 0 Then Exit Sub
    On Error GoTo MarkFail

    Set tbl = modFinance.GetTable("tbl_AlertState")
    If tbl Is Nothing Then Exit Sub
    If tbl.ListRows.count = 0 Then Exit Sub

    colAlertID = tbl.ListColumns("AlertID").Index
    colAction = tbl.ListColumns("Action").Index
    colSnoozeUntil = tbl.ListColumns("SnoozeUntil").Index
    todayDate = CDate(ThisWorkbook.names("Config_TodayNonVol").RefersToRange.Value)

    For i = 1 To tbl.ListRows.count
        rowID = CStr(modFinance.Nz(tbl.ListRows(i).Range.Cells(1, colAlertID).Value, ""))
        If rowID <> "" Then
            If writtenIDs.Exists(rowID) Then
                If CStr(modFinance.Nz(tbl.ListRows(i).Range.Cells(1, colAction).Value, "")) = "Pending" Then
                    tbl.ListRows(i).Range.Cells(1, colAction).Value = "Shown"
                    tbl.ListRows(i).Range.Cells(1, colSnoozeUntil).Value = todayDate
                End If
            End If
        End If
    Next i
    Exit Sub

MarkFail:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "MarkOneDayRemindersShown error: " & errNum & " - " & errDesc & _
                "; a one-day reminder stays queued and shows again at the next refresh."
End Sub

' Shown from January 1 until last year is rolled over (the last rollover's
' cutoff, modRollover.LastRolloverCutoff, is December 31 of last year or
' later) or the reminder is dismissed, while something is dated on or
' before December 31 of last year. It waits until every open checking,
' savings and credit card account that has been reconciled has its latest
' reconciliation dated December 31 of last year or later; an account never
' reconciled does not hold it back.
Private Function CollectRolloverReminder() As Collection
    Dim result As Collection
    Set result = New Collection
    Set CollectRolloverReminder = result

    Dim todayDate As Date
    todayDate = CDate(ThisWorkbook.names("Config_TodayNonVol").RefersToRange.Value)

    Dim currentYear As Long
    currentYear = Year(todayDate)

    ' Suppressed once last year is rolled over: the last rollover's
    ' cutoff is December 31 of last year or later. A cutoff that cannot
    ' be read costs this reminder only, never the rest of the card.
    Dim lastCut As Date
    On Error Resume Next
    Err.Clear
    lastCut = modRollover.LastRolloverCutoff(False)
    If Err.Number <> 0 Then
        Debug.Print "CollectRolloverReminder: the last rollover cutoff could not be read - " & Err.description
        Err.Clear
        On Error GoTo 0
        Exit Function
    End If
    On Error GoTo 0
    If lastCut >= DateSerial(currentYear - 1, 12, 31) Then Exit Function

    ' Nothing dated before January 1 means a rollover would archive
    ' nothing, so there is nothing to remind about
    Dim dates As Variant, dr As Long, anyOld As Boolean
    anyOld = False
    dates = modFinance.ReadTableColumn(modFinance.GetTable(modFinance.TBL_TRANSACTIONS), "TransDate")
    If IsArray(dates) Then
        For dr = 1 To UBound(dates, 1)
            If IsDate(dates(dr, 1)) Then
                If CDate(dates(dr, 1)) <= DateSerial(currentYear - 1, 12, 31) Then
                    anyOld = True
                    Exit For
                End If
            End If
        Next dr
    End If
    If Not anyOld Then Exit Function

    ' It waits for last year's statements to be reconciled
    If Not YearEndReconciled(DateSerial(currentYear - 1, 12, 31)) Then Exit Function

    ' Build alert
    Dim priorYear As Long
    priorYear = currentYear - 1

    Dim msg As String, alertID As String
    msg = "Annual rollover for " & priorYear & _
          " can be run from the Settings worksheet."
    alertID = "ROLLOVER-" & currentYear

    result.Add NewAlertRecord( _
        ALERT_PRIORITY_INFO, "Rollover", msg, alertID)
End Function

' True when every open Checking, Savings or Credit Card account that has a
' completed reconciliation has its latest one dated yearEnd or later
' (modBankReconciliation.LastReconciledDates, the reader the reconciliation
' reminder uses). An account never reconciled is not counted. A table that
' can't be read holds nothing back.
Private Function YearEndReconciled(ByVal yearEnd As Date) As Boolean
    Dim lastRecon As Object
    Dim tbl As ListObject
    Dim body As Variant
    Dim colID As Long, colType As Long, colClosed As Long
    Dim i As Long
    Dim acctID As String, acctType As String
    Dim errNum As Long, errDesc As String

    YearEndReconciled = True
    On Error GoTo YearEndFail
    Set lastRecon = modBankReconciliation.LastReconciledDates()
    If lastRecon Is Nothing Then Exit Function
    If lastRecon.count = 0 Then Exit Function

    Set tbl = modFinance.GetTable("tbl_Accounts")
    If tbl Is Nothing Then Exit Function
    body = modFinance.ReadTableBody(tbl)
    If Not IsArray(body) Then Exit Function
    colID = tbl.ListColumns("AccountID").Index
    colType = tbl.ListColumns("AccountType").Index
    colClosed = tbl.ListColumns("IsClosed").Index

    For i = 1 To UBound(body, 1)
        acctID = modFinance.CellKey(body(i, colID))
        If acctID <> "" Then
            acctType = modFinance.CellKey(body(i, colType))
            If acctType = "Checking" Or acctType = "Savings" Or acctType = "Credit Card" Then
                If Not modFinance.IsYesOrTrue(body(i, colClosed)) Then
                    If lastRecon.Exists(acctID) Then
                        If CDate(lastRecon(acctID)) < yearEnd Then
                            YearEndReconciled = False
                            Exit Function
                        End If
                    End If
                End If
            End If
        End If
    Next i
    Exit Function

YearEndFail:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "YearEndReconciled error: " & errNum & " - " & errDesc & "; the rollover reminder is not held back."
    YearEndReconciled = True
End Function

' Fires when today falls within the 45-day window leading up to the user's
' configured tax filing deadline. Reads Config_AlertTaxDueDate's month and
' day only; the year is replaced with the current year at runtime (or next
' year if the current-year date has already passed). Handles year-boundary
' jurisdictions automatically (e.g., UK self-assessment on 1/31). April 15,
' the U.S. federal date, is shown as the IRS moves it in a year when it
' falls on a weekend or a holiday (TaxDeadlineInYear); any other month and
' day is used as typed.
Private Function CollectTaxDueReminder() As Collection
    Dim result As Collection
    Set result = New Collection
    Set CollectTaxDueReminder = result

    Dim todayDate As Date
    todayDate = CDate(ThisWorkbook.names("Config_TodayNonVol").RefersToRange.Value)

    ' Read configured deadline (year ignored)
    Dim configuredDate As Variant
    On Error Resume Next
    configuredDate = ThisWorkbook.names("Config_AlertTaxDueDate").RefersToRange.Value
    On Error GoTo 0
    If Not IsDate(configuredDate) Then Exit Function

    Dim deadlineMonth As Long, deadlineDay As Long
    deadlineMonth = Month(CDate(configuredDate))
    deadlineDay = Day(CDate(configuredDate))

    ' Build this year's deadline; if it's already passed, advance to next year
    Dim deadlineDate As Date
    deadlineDate = TaxDeadlineInYear(Year(todayDate), deadlineMonth, deadlineDay)
    If todayDate > deadlineDate Then
        deadlineDate = TaxDeadlineInYear(Year(todayDate) + 1, deadlineMonth, deadlineDay)
    End If

    ' Alert window: 45 days before deadline through deadline itself
    Dim windowStart As Date
    windowStart = DateAdd("d", -45, deadlineDate)
    If todayDate < windowStart Then Exit Function

    ' How far off the deadline is, in whole days
    Dim daysLeft As Long
    daysLeft = CLng(Int(deadlineDate) - Int(todayDate))

    Dim msg As String, alertID As String
    Select Case daysLeft
        Case 0
            msg = "Tax filing deadline today:  " & modFinance.FormatDateShort(deadlineDate)
        Case 1
            msg = "Tax filing deadline tomorrow:  " & modFinance.FormatDateShort(deadlineDate)
        Case Else
            msg = "Tax filing deadline in " & modFinance.CountText(daysLeft, "day", "days") & _
                  ":  " & modFinance.FormatDateShort(deadlineDate)
    End Select
    alertID = "TAX-DUE-" & Year(deadlineDate)

    result.Add NewAlertRecord( _
        ALERT_PRIORITY_INFO, "Tax", msg, alertID)
End Function

' The tax filing deadline of one year for the month and day on Settings.
' April 15 is the U.S. federal date, and the IRS moves it to the next day
' that is not a Saturday, a Sunday or a legal holiday in the District of
' Columbia. The one such holiday near it is Emancipation Day, April 16,
' observed the Friday before when it falls on a Saturday and the Monday
' after when it falls on a Sunday; no federal holiday falls in mid-April.
' Any other month and day is another deadline (another country's, an
' extension) and is returned as typed. Public so that a year can be asked
' for in the Immediate window.
Public Function TaxDeadlineInYear(ByVal yr As Long, ByVal deadlineMonth As Long, _
                                   ByVal deadlineDay As Long) As Date
    Dim d As Date, emancipationDay As Date

    d = DateSerial(yr, deadlineMonth, deadlineDay)
    If deadlineMonth = 4 And deadlineDay = 15 Then
        emancipationDay = modFinance.ObservedHolidayDate(DateSerial(yr, 4, 16))
        Do While Weekday(d, vbSunday) = vbSaturday Or Weekday(d, vbSunday) = vbSunday Or d = emancipationDay
            d = d + 1
        Loop
    End If
    TaxDeadlineInYear = d
End Function

Private Function CollectGettingStartedAlert() As Collection
    ' Shown only while no real accounts exist yet (a brand-new or freshly
    ' scrubbed workbook). Self-clears the moment the first account is created.
    ' The AlertID is intentionally period-less, so a user "Dismiss" is
    ' permanent; High priority so it leads the card.
    Dim result As Collection
    Set result = New Collection
    Set CollectGettingStartedAlert = result

    Dim tbl As ListObject
    Set tbl = modFinance.GetTable("tbl_Accounts")
    If tbl Is Nothing Then Exit Function

    ' Any row with a non-blank AccountID (column 1) means accounts exist.
    ' A blank-key template row does not count.
    Dim i As Long
    For i = 1 To tbl.ListRows.count
        If Trim(CStr(modFinance.Nz(tbl.ListRows(i).Range.Cells(1, 1).Value, ""))) <> "" Then
            Exit Function   ' At least one real account; no nudge
        End If
    Next i

    Dim msg As String
    msg = "No Accounts:  Open the Help & About page (button on the navigation bar at the top) " & _
          "and follow the Getting Started section to set up your workbook."
          
    result.Add NewAlertRecord( _
        ALERT_PRIORITY_HIGH, "Getting Started", msg, "GETTING-STARTED")
End Function
