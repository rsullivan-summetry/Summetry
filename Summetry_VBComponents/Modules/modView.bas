Attribute VB_Name = "modView"
Option Explicit

' ============================================================
' modView - fit each user-facing sheet's zoom to the window
' ============================================================
' Every user-facing layout is designed to the width of its
' navigation bar. When the window is narrower than that (a 1080p
' laptop at 125% display scaling, a 1366-wide screen, a half-width
' window at open) the zoom is lowered so the bar fits; it is never
' raised above the design zoom.
'
' The fit measures against the REFERENCE width: the widest this
' workbook's window has been during the session, taken at open.
' Shrinking the window - e.g. to work beside a bank statement -
' never lowers any sheet's zoom; growing the window raises the
' reference and re-fits upward. The width comes from the
' application's document area in points, which already reflects
' resolution and Windows display scaling and does not depend on
' the zoom. A zoom the user sets by hand is respected for the rest
' of the session on that sheet. The Settings checkbox
' (Config_FitZoom) turns the behavior off; a missing name means on.
' The build routines call PrepareViewForShip so the shipped files
' open at the design zoom with row and column headings hidden.
'
' Frozen forms. Six sheets keep a form frozen above a list (Account
' Register, Account Manager, Bank Reconciliation, Debt Reduction,
' Budgeting, Categories). A form stays frozen only while the window
' has room for it and a few rows of its list; otherwise only the logo
' and navigation rows stay frozen and the form scrolls with the list.
' FitFreezeToWindow decides which, when a sheet is shown, when the
' window changes size and when a form shows or hides rows; a routine
' that shows or hides a frozen form's rows calls it afterward. While a
' form scrolls, a scroll to its list's first row goes to the form's
' first row instead (FormTopFor, FormTopRowFor), and a list row loaded
' into the form brings the form into view (ShowLoadedForm). The shipped
' files carry every form frozen (PrepareViewForShip).
' ============================================================

Private Const FIT_ZOOM_MAX As Long = 100        ' the design zoom
Private Const FIT_ZOOM_MIN As Long = 75         ' below this, scrolling beats unreadable text
Private Const FIT_MARGIN_PCT As Long = 98       ' keeps the bar's right edge clear of the scrollbar
Private Const HEADING_GUTTER_PT As Double = 30  ' row-heading column when headings are shown
Private Const NR_FIT_ZOOM As String = "Config_FitZoom"
Private Const NAV_FREEZE_ROWS As Long = 2       ' the logo and navigation rows, frozen on every sheet
Private Const LIST_ROWS_WANTED As Long = 3      ' list rows that must show below a frozen form
Private Const SHIP_FREEZE_ZOOM As Long = 10     ' the zoom a build freezes the forms at (Excel's smallest)

' Widest usable width (points) seen this session; 0 until first measured
Private mRefWidth As Double

' Zoom values this module set during the session, by sheet name
Private mAutoZoom As Object

' Frozen forms, by sheet name: the cell that marks where each form ends,
' what the last fit measured and chose, and the list row a form that
' started scrolling was showing (put back when the form freezes again)
Private mFormMark As Object
Private mFormRowsAbove As Object
Private mFreezeNote As Object
Private mListRowKept As Object

' ------------------------------------------------------------
' IsFitZoomEnabled - the Settings checkbox; on when the name is
' missing so an older copy behaves like a new one.
' ------------------------------------------------------------
Public Function IsFitZoomEnabled() As Boolean
    IsFitZoomEnabled = modFinance.IsYesOrTrue( _
        modFinance.GetConfigValueWithDefault(NR_FIT_ZOOM, True))
End Function

' ------------------------------------------------------------
' CurrentUsableWidth - the document area of the application window
' in points, less the row-heading gutter when headings are shown.
' ------------------------------------------------------------
Private Function CurrentUsableWidth() As Double
    Dim w As Double
    On Error Resume Next
    w = Application.UsableWidth
    If Not ActiveWindow Is Nothing Then
        If ActiveWindow.DisplayHeadings Then w = w - HEADING_GUTTER_PT
    End If
    On Error GoTo 0
    CurrentUsableWidth = w
End Function

' ------------------------------------------------------------
' NavBarRightEdge - points from the left of the sheet to the right
' edge of the navigation bar (the btnNav* buttons and the logo).
' 0 when the sheet carries no bar.
' ------------------------------------------------------------
Private Function NavBarRightEdge(ws As Worksheet) As Double
    Dim edge As Double: edge = 0
    Dim shp As Shape
    For Each shp In ws.Shapes
        If LCase$(Left$(shp.Name, 6)) = "btnnav" Or shp.Name = "SummetryLogo" Then
            If shp.Left + shp.Width > edge Then edge = shp.Left + shp.Width
        End If
    Next shp
    NavBarRightEdge = edge
End Function

' ------------------------------------------------------------
' FitZoomToWindow - fit the ACTIVE sheet to the window: its zoom to
' the reference width, then its frozen form to the height (the zoom
' decides how many rows show). Called at open and when a sheet is
' activated.
' ------------------------------------------------------------
Public Sub FitZoomToWindow(ws As Worksheet)
    FitZoomOnly ws
    FitFreezeToWindow ws
End Sub

' ------------------------------------------------------------
' FitZoomOnly - the zoom part. Does nothing when the feature is off,
' when the sheet is not the active sheet, when it has no navigation
' bar, or when the user changed the zoom by hand since the last fit.
' ------------------------------------------------------------
Private Sub FitZoomOnly(ws As Worksheet)
    If ws Is Nothing Then Exit Sub
    If Not IsFitZoomEnabled() Then Exit Sub
    If ActiveWindow Is Nothing Then Exit Sub
    If Not ws Is ActiveSheet Then Exit Sub

    ' The screen and events are touched only when the zoom changes, so a
    ' sheet already at its zoom is not drawn again.
    Dim prevUpdating As Boolean: prevUpdating = Application.ScreenUpdating
    Dim prevEvents As Boolean: prevEvents = Application.EnableEvents
    On Error GoTo FitFail

    If mAutoZoom Is Nothing Then Set mAutoZoom = CreateObject("Scripting.Dictionary")

    ' A zoom the user set by hand wins for the rest of the session
    If mAutoZoom.Exists(ws.Name) Then
        If ActiveWindow.Zoom <> mAutoZoom(ws.Name) Then GoTo FitCleanup
    End If

    Dim edge As Double: edge = NavBarRightEdge(ws)
    If edge <= 0 Then GoTo FitCleanup

    ' The reference width only ever grows
    Dim w As Double: w = CurrentUsableWidth()
    If w > mRefWidth Then mRefWidth = w
    If mRefWidth <= 0 Then GoTo FitCleanup

    Dim z As Long
    z = Int(mRefWidth / edge * FIT_MARGIN_PCT)
    If z > FIT_ZOOM_MAX Then z = FIT_ZOOM_MAX
    If z < FIT_ZOOM_MIN Then z = FIT_ZOOM_MIN

    If ActiveWindow.Zoom <> z Then
        Application.ScreenUpdating = False
        Application.EnableEvents = False
        ActiveWindow.Zoom = z
    End If
    mAutoZoom(ws.Name) = z

FitCleanup:
    If Application.EnableEvents <> prevEvents Then Application.EnableEvents = prevEvents
    If Application.ScreenUpdating <> prevUpdating Then Application.ScreenUpdating = prevUpdating
    Exit Sub

FitFail:
    Dim errNum As Long, errDesc As String
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "FitZoomToWindow: " & ws.Name & " - " & errNum & " - " & errDesc
    Resume FitCleanup
End Sub

' ------------------------------------------------------------
' OnWindowResize - called from the workbook's WindowResize event.
' Zoom: a window that shrank changes nothing: whoever made it smaller
' wants to keep working at the current zoom. A window that grew
' raises the reference width and re-fits the active sheet (upward
' only, never above the design zoom); other sheets follow when
' they are next activated. Frozen form: decided again for the new
' height, either way.
' ------------------------------------------------------------
Public Sub OnWindowResize()
    If TypeName(ActiveSheet) <> "Worksheet" Then Exit Sub
    If IsFitZoomEnabled() Then
        If CurrentUsableWidth() > mRefWidth Then FitZoomOnly ActiveSheet
    End If
    FitFreezeToWindow ActiveSheet
End Sub

' ------------------------------------------------------------
' FormEndRow - the last row of the form a sheet keeps frozen above its
' list, or 0 for a sheet without one (or of another workbook). Each such
' sheet has a named cell at its list's first row (for Debt Reduction, the
' list's heading row, the form's last); the cell is found once and
' followed from then on.
' ------------------------------------------------------------
Private Function FormEndRow(ws As Worksheet) As Long
    Dim markName As String
    Dim rowsAbove As Long
    Dim mark As Range
    Dim errNum As Long, errDesc As String

    FormEndRow = 0
    If ws Is Nothing Then Exit Function
    On Error GoTo EndRowFail
    If Not ws.Parent Is ThisWorkbook Then Exit Function

    If mFormMark Is Nothing Then
        Set mFormMark = CreateObject("Scripting.Dictionary")
        Set mFormRowsAbove = CreateObject("Scripting.Dictionary")
    End If
    If Not mFormMark.Exists(ws.Name) Then
        rowsAbove = 1
        Select Case ws.Name
            Case modFinance.SH_ACCOUNT_REGISTER
                markName = "AcctRegScrollTarget"
            Case modFinance.SH_ACCT_MGMT
                markName = "AM_ScrollTarget"
            Case modFinance.SH_BANK_RECONCILIATION
                markName = "ReconcilScrollTarget"
            Case modFinance.SH_CATEGORY_MANAGER
                markName = "CM_ScrollTarget"
            Case modFinance.SH_BUDGET_MANAGER
                markName = "AB_FreezeTarget"
            Case modFinance.SH_DEBT_REDUCTION
                markName = "DP_GridHeader"
                rowsAbove = 0
            Case Else
                markName = ""
        End Select
        Set mark = Nothing
        If markName <> "" Then
            Set mark = modFinance.NamedRangeOrNothing(markName)
            If mark Is Nothing Then
                Debug.Print "modView.FormEndRow: " & markName & " is not defined; " & ws.Name & _
                            " keeps its frozen rows as they are."
            ElseIf Not mark.Worksheet Is ws Then
                Debug.Print "modView.FormEndRow: " & markName & " is not on " & ws.Name & _
                            "; the sheet keeps its frozen rows as they are."
                Set mark = Nothing
            End If
        End If
        Set mFormMark(ws.Name) = mark
        mFormRowsAbove(ws.Name) = rowsAbove
    End If
    If Not mFormMark(ws.Name) Is Nothing Then
        FormEndRow = mFormMark(ws.Name).row - mFormRowsAbove(ws.Name)
    End If
    Exit Function

EndRowFail:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "modView.FormEndRow: " & errNum & " - " & errDesc & "; no form end was found."
    FormEndRow = 0
End Function

' ------------------------------------------------------------
' FormScrolls - True when the sheet is the active one, has a form above
' a list, and that form is not frozen right now (only the logo and
' navigation rows are, or nothing is), so it scrolls with its list.
' ------------------------------------------------------------
Public Function FormScrolls(ws As Worksheet) As Boolean
    Dim formEnd As Long

    FormScrolls = False
    If ws Is Nothing Then Exit Function
    If ActiveWindow Is Nothing Then Exit Function
    If Not ws Is ActiveSheet Then Exit Function
    formEnd = FormEndRow(ws)
    If formEnd = 0 Then Exit Function
    If ActiveWindow.FreezePanes Then
        FormScrolls = (ActiveWindow.splitRow <= NAV_FREEZE_ROWS)
    Else
        FormScrolls = True
    End If
End Function

' ------------------------------------------------------------
' FormTopFor, FormTopRowFor - where a scroll to a list's first row goes.
' While the sheet's form is frozen that is the row asked for. While the
' form scrolls with its list, the scroll goes to the form's first row
' instead, so the form (its message line with it) is what shows.
' ------------------------------------------------------------
Public Function FormTopFor(target As Range) As Range
    Set FormTopFor = target
    If target Is Nothing Then Exit Function
    If Not FormScrolls(target.Worksheet) Then Exit Function
    If target.row < FormEndRow(target.Worksheet) Then Exit Function
    Set FormTopFor = target.Worksheet.Cells(NAV_FREEZE_ROWS + 1, target.Column)
End Function

Public Function FormTopRowFor(ws As Worksheet, ByVal topRow As Long) As Long
    FormTopRowFor = topRow
    If Not FormScrolls(ws) Then Exit Function
    If topRow < FormEndRow(ws) Then Exit Function
    FormTopRowFor = NAV_FREEZE_ROWS + 1
End Function

' ------------------------------------------------------------
' ShowLoadedForm - called after a list row has been loaded into the
' sheet's form (a double-click on the list). A frozen form is already in
' view; one that scrolls with its list is scrolled into view.
' ------------------------------------------------------------
Public Sub ShowLoadedForm(ws As Worksheet)
    Dim errNum As Long, errDesc As String

    On Error GoTo ShowFail
    If Not FormScrolls(ws) Then Exit Sub
    ActiveWindow.ScrollRow = NAV_FREEZE_ROWS + 1
    Exit Sub

ShowFail:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "modView.ShowLoadedForm: " & errNum & " - " & errDesc & "; the form was not scrolled into view."
End Sub

' ------------------------------------------------------------
' FitFreezeToWindow - for the ACTIVE sheet, when it keeps a form above a
' list: the form stays frozen while the window shows it whole with at
' least a few rows of the list below it; otherwise only the logo and
' navigation rows are frozen and the form scrolls with the list.
'
' The room is read from the window itself: with the screen held, the
' freeze is taken off, the sheet scrolled to its top, and the last row
' the window shows is compared with the form's end. Nothing is measured
' again while the window's height and zoom, the height of the form's
' rows and the freeze are all as the last fit left them.
'
' The list keeps its place when the freeze does not change. A form that
' starts scrolling is shown from its top; when it freezes again the list
' goes back to the row it was showing. A failure is noted in the
' Immediate window and leaves at least the navigation rows frozen.
' ------------------------------------------------------------
Public Sub FitFreezeToWindow(ws As Worksheet)
    Dim formEnd As Long, haveSplit As Long, wantSplit As Long
    Dim boundaryHidden As Boolean
    Dim keepRow As Long, keepColumn As Long
    Dim lastShown As Long, checkRow As Long, listRowsShown As Long
    Dim noteNow As String
    Dim prevUpdating As Boolean, screenHeld As Boolean
    Dim errNum As Long, errDesc As String

    If ws Is Nothing Then Exit Sub
    If ActiveWindow Is Nothing Then Exit Sub
    If Not ws Is ActiveSheet Then Exit Sub

    prevUpdating = Application.ScreenUpdating
    screenHeld = False
    On Error GoTo FreezeFail

    formEnd = FormEndRow(ws)
    If formEnd <= NAV_FREEZE_ROWS Then Exit Sub

    haveSplit = 0
    If ActiveWindow.FreezePanes Then haveSplit = ActiveWindow.splitRow
    noteNow = FreezeNoteText(ws, formEnd, haveSplit)
    If mFreezeNote Is Nothing Then Set mFreezeNote = CreateObject("Scripting.Dictionary")
    If mFreezeNote.Exists(ws.Name) Then
        If mFreezeNote(ws.Name) = noteNow Then Exit Sub
    End If

    ' Setting the freeze shows the form's last row and the row below it
    ' for a moment when either is hidden, which a sheet protected without
    ' the workbook's own protection does not allow: such a sheet keeps the
    ' freeze it has
    If ws.ProtectContents Then
        If Not ws.ProtectionMode Then
            boundaryHidden = ws.Rows(formEnd).Hidden
            If Not boundaryHidden Then boundaryHidden = ws.Rows(formEnd + 1).Hidden
            If boundaryHidden Then
                Debug.Print "modView.FitFreezeToWindow: " & ws.Name & " is protected without the workbook's own protection; its freeze is left as it is."
                Exit Sub
            End If
        End If
    End If

    Application.ScreenUpdating = False
    screenHeld = True

    ' Measure: no freeze, the sheet at its top; the last row may show
    ' only in part, so the rows counted end one above it.
    keepRow = ActiveWindow.ScrollRow
    keepColumn = ActiveWindow.ScrollColumn
    ActiveWindow.FreezePanes = False
    ActiveWindow.Split = False
    ActiveWindow.ScrollRow = 1
    lastShown = ActiveWindow.VisibleRange.row + ActiveWindow.VisibleRange.Rows.count - 1
    listRowsShown = 0
    checkRow = lastShown - 1
    Do While checkRow > formEnd
        If listRowsShown >= LIST_ROWS_WANTED Then Exit Do
        If Not ws.Rows(checkRow).Hidden Then listRowsShown = listRowsShown + 1
        checkRow = checkRow - 1
    Loop
    If listRowsShown >= LIST_ROWS_WANTED Then
        wantSplit = formEnd
    Else
        wantSplit = NAV_FREEZE_ROWS
    End If

    ' Freeze (the sheet is at its top, so the frozen rows start at row 1)
    If wantSplit = formEnd Then
        If Not FreezeRowsAbove(ws, formEnd + 1) Then
            ' Not kept: rows frozen below the form would be list rows. Only
            ' the logo and navigation rows are frozen instead.
            Debug.Print "modView.FitFreezeToWindow: " & ws.Name & " - the freeze below row " & formEnd & _
                        " did not hold; the form scrolls with its list."
            wantSplit = NAV_FREEZE_ROWS
            ActiveWindow.FreezePanes = False
            ActiveWindow.Split = False
            ActiveWindow.ScrollRow = 1
        End If
    End If
    If wantSplit = NAV_FREEZE_ROWS Then
        If Not FreezeRowsAbove(ws, NAV_FREEZE_ROWS + 1) Then
            Debug.Print "modView.FitFreezeToWindow: " & ws.Name & " - the freeze below row " & NAV_FREEZE_ROWS & _
                        " did not hold."
            ActiveWindow.FreezePanes = False
            RestoreNavFreeze ws
        End If
    End If

    ' Where the rows below the freeze start. A freeze found between the
    ' navigation rows and the form's end is the form's own: while the
    ' form's last row is hidden the window reports it one row short.
    If mListRowKept Is Nothing Then Set mListRowKept = CreateObject("Scripting.Dictionary")
    If wantSplit = formEnd Then
        If haveSplit > formEnd Then
            ' A freeze found below the form was misplaced: the list starts
            ' from its top
        ElseIf haveSplit > NAV_FREEZE_ROWS Then
            ' Frozen before and still: the list keeps its place
            If keepRow > formEnd Then ActiveWindow.ScrollRow = keepRow
        Else
            ' The form is frozen again: the list goes back to the row it
            ' showed before the form started scrolling, or stays where the
            ' user had scrolled it to
            If keepRow > formEnd Then
                ActiveWindow.ScrollRow = keepRow
            ElseIf mListRowKept.Exists(ws.Name) Then
                If mListRowKept(ws.Name) > formEnd Then ActiveWindow.ScrollRow = mListRowKept(ws.Name)
            End If
        End If
        If mListRowKept.Exists(ws.Name) Then mListRowKept.Remove ws.Name
    ElseIf haveSplit = NAV_FREEZE_ROWS Then
        ' Scrolling before and still: the sheet keeps its place
        If keepRow > NAV_FREEZE_ROWS Then ActiveWindow.ScrollRow = keepRow
    Else
        ' The form scrolls from now on and shows from its top; the list's
        ' row is kept for when the form freezes again
        If haveSplit > NAV_FREEZE_ROWS Then
            If haveSplit <= formEnd Then mListRowKept(ws.Name) = keepRow
        End If
    End If
    ActiveWindow.ScrollColumn = keepColumn

    ' Noted with the frozen rows the window reports, so a freeze the window
    ' took differently is not measured again at every call
    mFreezeNote(ws.Name) = FreezeNoteText(ws, formEnd, ActiveWindow.splitRow)
    If Application.ScreenUpdating <> prevUpdating Then Application.ScreenUpdating = prevUpdating
    Exit Sub

FreezeFail:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "modView.FitFreezeToWindow: " & ws.Name & " - " & errNum & " - " & errDesc & _
                "; the frozen rows were not fitted to the window."
    If screenHeld Then
        ' (a freeze the failed fit may have left in an unknown place is
        ' taken off first)
        On Error Resume Next
        ActiveWindow.FreezePanes = False
        On Error GoTo 0
    End If
    RestoreNavFreeze ws
    If screenHeld Then
        If Application.ScreenUpdating <> prevUpdating Then Application.ScreenUpdating = prevUpdating
    End If
End Sub

' ------------------------------------------------------------
' FreezeNoteText - what a fit depends on, as one text: the window's
' height and zoom, whether headings show, the height of the form's rows
' (hidden rows have none) and where the freeze is.
' ------------------------------------------------------------
Private Function FreezeNoteText(ws As Worksheet, ByVal formEnd As Long, ByVal frozenRows As Long) As String
    FreezeNoteText = CStr(ActiveWindow.UsableHeight) & "|" & CStr(ActiveWindow.Zoom) & "|" & _
                     CStr(ActiveWindow.DisplayHeadings) & "|" & _
                     CStr(ws.Range(ws.Rows(1), ws.Rows(formEnd)).Height) & "|" & CStr(frozenRows)
End Function

' ------------------------------------------------------------
' FreezeRowsAbove - freezes the rows above firstFreeRow and says whether
' the window took exactly that. The caller has taken any freeze or split
' off and scrolled to row 1.
' The freeze is set the way a person sets one: the cell below the rows
' to freeze is selected, in the first column, and the panes are frozen
' there. Excel places a freeze by its position on the screen, and a
' hidden row has no height, so the last row to freeze and the row below
' it are shown for the moment the freeze is set, then hidden again; the
' freeze stays where it was set. It is checked while both rows show
' (once the last frozen row is hidden, the window reports one row
' fewer). The selection is put back.
' An error puts the rows, the selection and events back as they were
' and goes to the caller.
' ------------------------------------------------------------
Private Function FreezeRowsAbove(ws As Worksheet, ByVal firstFreeRow As Long) As Boolean
    Dim lastHidden As Boolean, nextHidden As Boolean
    Dim prevEvents As Boolean, eventsHeld As Boolean
    Dim prevSel As Range, prevCell As Range
    Dim prevSelecting As XlEnableSelection, selectingOpened As Boolean
    Dim selectedCell As Boolean
    Dim keptRow As Long, keptColumn As Long
    Dim errNum As Long, errDesc As String

    FreezeRowsAbove = False
    On Error GoTo SetFail
    prevEvents = Application.EnableEvents
    lastHidden = ws.Rows(firstFreeRow - 1).Hidden
    nextHidden = ws.Rows(firstFreeRow).Hidden
    If TypeName(Selection) = "Range" Then
        Set prevSel = Selection
        Set prevCell = ActiveCell
    End If
    Application.EnableEvents = False
    eventsHeld = True
    ' (a sheet that lets only its unlocked cells be selected is opened to
    ' any selection for the moment)
    prevSelecting = ws.EnableSelection
    If prevSelecting <> xlNoRestrictions Then
        ws.EnableSelection = xlNoRestrictions
        selectingOpened = True
    End If
    If lastHidden Then ws.Rows(firstFreeRow - 1).Hidden = False
    If nextHidden Then ws.Rows(firstFreeRow).Hidden = False
    ActiveWindow.ScrollColumn = 1

    ' The cell is selected when the sheet lets code select it; where it
    ' does not, the freeze is asked for by its row count instead
    On Error Resume Next
    ws.Cells(firstFreeRow, 1).Select
    On Error GoTo SetFail
    selectedCell = False
    If ActiveCell.row = firstFreeRow Then
        If ActiveCell.Column = 1 Then selectedCell = True
    End If
    If Not selectedCell Then
        Debug.Print "modView.FreezeRowsAbove: " & ws.Name & " - the cell in row " & firstFreeRow & _
                    " could not be selected; the freeze is asked for by its row count."
        ActiveWindow.SplitColumn = 0
        ActiveWindow.splitRow = firstFreeRow - 1
    End If
    ActiveWindow.FreezePanes = True

    If ActiveWindow.FreezePanes Then
        If ActiveWindow.splitRow = firstFreeRow - 1 Then
            If ActiveWindow.SplitColumn = 0 Then FreezeRowsAbove = True
        End If
    End If
    If Not FreezeRowsAbove Then
        Debug.Print "modView.FreezeRowsAbove: " & ws.Name & " - asked for " & (firstFreeRow - 1) & _
                    " frozen rows; with both rows at the freeze shown the window reports " & ActiveWindow.splitRow & _
                    " (frozen: " & ActiveWindow.FreezePanes & ", columns: " & ActiveWindow.SplitColumn & ")."
    End If

    If lastHidden Then ws.Rows(firstFreeRow - 1).Hidden = True
    If nextHidden Then ws.Rows(firstFreeRow).Hidden = True
    If selectingOpened Then ws.EnableSelection = prevSelecting
    ' The selection goes back without moving the rows below the freeze
    keptRow = ActiveWindow.ScrollRow
    keptColumn = ActiveWindow.ScrollColumn
    On Error Resume Next
    If Not prevSel Is Nothing Then
        prevSel.Select
        prevCell.Activate
    End If
    ActiveWindow.ScrollRow = keptRow
    ActiveWindow.ScrollColumn = keptColumn
    On Error GoTo SetFail
    Application.EnableEvents = prevEvents
    Exit Function

SetFail:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "modView.FreezeRowsAbove error (" & ws.Name & ", row " & firstFreeRow & "): " & errNum & " - " & errDesc
    On Error Resume Next
    If lastHidden Then ws.Rows(firstFreeRow - 1).Hidden = True
    If nextHidden Then ws.Rows(firstFreeRow).Hidden = True
    If selectingOpened Then ws.EnableSelection = prevSelecting
    If Not prevSel Is Nothing Then
        prevSel.Select
        prevCell.Activate
    End If
    If eventsHeld Then Application.EnableEvents = prevEvents
    On Error GoTo 0
    Err.Raise errNum, "modView.FreezeRowsAbove", errDesc
End Function

' ------------------------------------------------------------
' RestoreNavFreeze - after a fit that failed part way: when the window
' was left with nothing frozen, the logo and navigation rows are frozen
' again, so the sheet can at least be scrolled as a whole. What the last
' fit noted for the sheet is forgotten, so the next one measures again.
' ------------------------------------------------------------
Private Sub RestoreNavFreeze(ws As Worksheet)
    On Error Resume Next
    If Not mFreezeNote Is Nothing Then
        If mFreezeNote.Exists(ws.Name) Then mFreezeNote.Remove ws.Name
    End If
    If ws Is ActiveSheet Then
        If Not ActiveWindow.FreezePanes Then
            ActiveWindow.Split = False
            ActiveWindow.ScrollRow = 1
            ActiveWindow.SplitColumn = 0
            ActiveWindow.splitRow = NAV_FREEZE_ROWS
            ActiveWindow.FreezePanes = True
            If Not ActiveWindow.FreezePanes Then
                Debug.Print "modView.RestoreNavFreeze: " & ws.Name & " - " & Err.Number & " - " & _
                            Err.description & "; nothing is frozen on the sheet."
            End If
        End If
    End If
    On Error GoTo 0
End Sub

' ------------------------------------------------------------
' PrepareViewForShip - called by the build routines before the copy
' is saved: every user-facing sheet (everything except the data_
' sheets) is set to the design zoom with row and column headings
' hidden and scrolled to the top-left, and the fit-zoom setting is
' turned on, so the shipped file opens the way it was designed.
' A sheet with a form above a list ships with the form frozen (a file
' opened with macros blocked fits nothing to its window).
' Hidden sheets are shown for the moment it takes and put back.
' ------------------------------------------------------------
Public Sub PrepareViewForShip()
    Dim prevUpdating As Boolean: prevUpdating = Application.ScreenUpdating
    Dim prevEvents As Boolean: prevEvents = Application.EnableEvents
    Application.ScreenUpdating = False
    Application.EnableEvents = False

    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If LCase$(Left$(ws.Name, 5)) <> "data_" Then
            Dim wasVisible As XlSheetVisibility
            wasVisible = ws.visible
            On Error Resume Next
            If wasVisible <> xlSheetVisible Then modFinance.SetSheetVisible ws, xlSheetVisible
            ws.Activate
            If ws Is ActiveSheet Then
                ActiveWindow.DisplayHeadings = False
                If FormEndRow(ws) > NAV_FREEZE_ROWS Then
                    ' The form is frozen at the smallest zoom, where it fits
                    ' whatever the size of the window the build runs in
                    ActiveWindow.Zoom = SHIP_FREEZE_ZOOM
                    ActiveWindow.FreezePanes = False
                    ActiveWindow.Split = False
                    ActiveWindow.ScrollRow = 1
                    If Not FreezeRowsAbove(ws, FormEndRow(ws) + 1) Then
                        Debug.Print "modView.PrepareViewForShip: " & ws.Name & " - the freeze below row " & FormEndRow(ws) & _
                                    " did not hold; only the top rows are frozen."
                        ActiveWindow.FreezePanes = False
                        ActiveWindow.Split = False
                        ActiveWindow.ScrollRow = 1
                        If Not FreezeRowsAbove(ws, NAV_FREEZE_ROWS + 1) Then
                            Debug.Print "modView.PrepareViewForShip: " & ws.Name & " - the freeze below row " & _
                                        NAV_FREEZE_ROWS & " did not hold either."
                        End If
                    End If
                End If
                ActiveWindow.Zoom = FIT_ZOOM_MAX
                ActiveWindow.ScrollRow = 1
                ActiveWindow.ScrollColumn = 1
            Else
                Debug.Print "PrepareViewForShip: could not activate " & ws.Name
            End If
            If wasVisible <> xlSheetVisible Then modFinance.SetSheetVisible ws, wasVisible
            On Error GoTo 0
        End If
    Next ws

    ' Shipped default: fitting on (the name may not exist in an old copy)
    On Error Resume Next
    ThisWorkbook.names(NR_FIT_ZOOM).RefersToRange.Value = True
    On Error GoTo 0

    Set mAutoZoom = Nothing
    Set mFreezeNote = Nothing
    Set mListRowKept = Nothing
    mRefWidth = 0
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevUpdating
End Sub
