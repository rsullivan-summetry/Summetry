VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Sheet1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Option Explicit

Private Sub Worksheet_Change(ByVal target As Range)
    Dim errNum As Long, errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean

    On Error GoTo ChangeFail
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents
    Dim rngAlertAction As Range
    Dim rngTargetAccount As Range
    Dim rngForecastDays As Range
    Dim rngReminderFirst As Range
    Dim undone As Boolean

    On Error Resume Next
    Set rngAlertAction = ThisWorkbook.names("DB_AlertAction").RefersToRange
    Set rngTargetAccount = ThisWorkbook.names("Config_TargetAccount").RefersToRange
    Set rngForecastDays = ThisWorkbook.names("Config_ForecastDays").RefersToRange
    Set rngReminderFirst = ThisWorkbook.names("DB_Reminder1").RefersToRange
    On Error GoTo ChangeFail

    ' Alert action dropdown changed -> dispatch dismiss/snooze. The
    ' handler rewrites the reminders area with events disabled, so no
    ' Change event will follow; sync the indicator here afterward.
    If Not rngAlertAction Is Nothing Then
        If Not Intersect(target, rngAlertAction) Is Nothing Then
            modAlerts.ProcessAlertAction target
            UpdateReminderIndicator
            Exit Sub
        End If
    End If

    ' Target account changed -> refresh cash flow forecast
    If Not rngTargetAccount Is Nothing Then
        If Not Intersect(target, rngTargetAccount) Is Nothing Then
            modCashFlow.RefreshCashFlowForecast
            Exit Sub
        End If
    End If

    ' Forecast days changed -> refresh cash flow forecast. A Delete, or a
    ' paste of anything not in the box's list, is undone at once, so the
    ' number comes back and the forecast stays as it was.
    If Not rngForecastDays Is Nothing Then
        If Not Intersect(target, rngForecastDays) Is Nothing Then
            Application.EnableEvents = False
            undone = ForecastDaysEditUndone(rngForecastDays)
            Application.EnableEvents = entryEvents
            If undone Then Exit Sub
            modCashFlow.RefreshCashFlowForecast
            Exit Sub
        End If
    End If

    ' First reminder cell edited directly (manual path, belt and
    ' braces - VBA writers are covered at their call sites above).
    If Not rngReminderFirst Is Nothing Then
        If Not Intersect(target, rngReminderFirst) Is Nothing Then
            UpdateReminderIndicator
        End If
    End If
    Exit Sub

ChangeFail:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "Dashboard change", errNum, errDesc, entryDepth, entryEvents, Me
End Sub

' True when the Forecast Days box was left holding something its list does
' not offer (a Delete empties it; a paste can put anything there) and the
' change was undone, so the number chosen before comes back. Called by the
' change handler, with events off, before anything is written.
Private Function ForecastDaysEditUndone(boxCell As Range) As Boolean
    ' The same numbers as the box's dropdown list
    Const DAY_CHOICES As String = ",30,60,90,120,180,365,"
    Dim v As Variant
    Dim errNum As Long, errDesc As String

    ForecastDaysEditUndone = False
    v = boxCell.Cells(1, 1).Value
    If Not isError(v) Then
        If VarType(v) <> vbBoolean And Not IsEmpty(v) Then
            If IsNumeric(v) Then
                If InStr(DAY_CHOICES, "," & Trim$(CStr(v)) & ",") > 0 Then Exit Function
            End If
        End If
    End If

    On Error Resume Next
    Err.Clear
    Application.Undo
    errNum = Err.Number
    errDesc = Err.description
    On Error GoTo 0
    If errNum <> 0 Then
        Debug.Print "ForecastDaysEditUndone: a change to Forecast Days that is not in its list " & _
                    "could not be undone - " & errNum & " - " & errDesc
    Else
        Debug.Print "ForecastDaysEditUndone: a change to Forecast Days that is not in its list was undone."
        ForecastDaysEditUndone = True
    End If
End Function

Private Sub Worksheet_Activate()
    Dim errNum As Long, errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean

    On Error GoTo ActivateFail
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents
    ' The upcoming bills and deposits card lists the first rows of the
    ' Schedule & Pay Bills grid, so the grid is drawn again first: a
    ' scheduled transaction changed on another sheet then shows here at once.
    modScheduler.RefreshSchedulerGrid
    On Error Resume Next
    modAlerts.RefreshDashboardAlerts
    On Error GoTo ActivateFail
    ' The refresh writes reminders with events disabled; sync the
    ' indicator to the freshly written state.
    UpdateReminderIndicator
    Exit Sub

ActivateFail:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "Dashboard activate", errNum, errDesc, entryDepth, entryEvents, Me
End Sub

Private Sub UpdateReminderIndicator()
    ' Shows exactly one of the two overlapped indicator images beside
    ' the Reminders card header: thumbs-up when the first reminder
    ' cell is empty (no reminders), sticky-note when reminders exist.
    Dim rngReminderFirst As Range
    Dim hasReminder As Boolean

    On Error Resume Next
    Set rngReminderFirst = ThisWorkbook.names("DB_Reminder1").RefersToRange
    On Error GoTo 0
    If rngReminderFirst Is Nothing Then Exit Sub

    hasReminder = (Len(Trim(CStr(modFinance.Nz(rngReminderFirst.Cells(1, 1).Value, "")))) > 0)

    On Error Resume Next   ' images may not exist yet mid-build
    Me.Shapes("imageThumbsUp").visible = Not hasReminder
    Me.Shapes("imageStickyNote").visible = hasReminder
    On Error GoTo 0
End Sub

