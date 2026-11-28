Attribute VB_Name = "modCategoryManager"
Option Explicit

' Named range constants
Private Const CM_MODE                 As String = "CM_Mode"
Private Const CM_SELECT_CATEGORY      As String = "CM_SelectCategory"
Private Const CM_SELECT_CATEGORY_RANGE As String = "CM_SelectCategoryRange"
Private Const CM_REASSIGN_TO          As String = "CM_ReassignTo"
Private Const CM_REASSIGN_TO_RANGE    As String = "CM_ReassignToRange"
Private Const CM_CATEGORY_NAME        As String = "CM_CategoryName"
Private Const CM_CATEGORY_TYPE        As String = "CM_CategoryType"
Private Const CM_IS_ACTIVE            As String = "CM_IsActive"
Private Const CM_CATEGORY_GROUP       As String = "CM_CategoryGroup"
Private Const CM_TAX_FORM             As String = "CM_TaxForm"
Private Const CM_TAX_FORM_LINE        As String = "CM_TaxFormLine"
Private Const CM_IS_SYSTEM            As String = "CM_IsSystem"
Private Const CM_IS_DISCRETIONARY     As String = "CM_IsDiscretionary"
Private Const CM_STATUS               As String = "CM_Status"
Private Const CM_CATEGORY_NOTE        As String = "CM_CategoryNote"
Private Const CM_GRID_HEADER          As String = "CM_GridHeader"

' --- Grid geometry contract ---
' Absolute position is SHEET-OWNED: RefreshCategoryGrid learns the grid
' top-left at runtime from CM_GridHeader (.Row / .Column).  Intra-grid
' layout is CODE-OWNED: the GC_* Consts below are 0-based column offsets
' RELATIVE to the anchor column (absolute column = firstCol + offset).
' Offsets match tbl_Categories column order.

Private Const GC_CAT_ID       As Long = 0
Private Const GC_CAT_NAME     As Long = 1
Private Const GC_CAT_GROUP    As Long = 2
Private Const GC_CAT_TYPE     As Long = 3
Private Const GC_TAX_FORM     As Long = 4
Private Const GC_TAX_LINE     As Long = 5
Private Const GC_IS_SYS       As Long = 6
Private Const GC_IS_ACTIVE    As Long = 7
Private Const GC_IS_DISC      As Long = 8
Private Const GC_TOTAL_COLS   As Long = 9
Private Const DEFAULT_GRID_ROWS As Long = 200

' What the last start-over of the form (HandleModeChange) failed on, or
' "" when it worked.  ClearCategoryForm passes a failure on to the builds.
Private mLastModeError As String

' ----------------------------------------------------------------
' InitializeCategoryManager
' Sets default mode, hides select-category row, refreshes grid.
' ----------------------------------------------------------------
Public Sub InitializeCategoryManager()
    Dim ws As Worksheet
    Dim eventsWereOn As Boolean
    Dim errNum As Long, errDesc As String

    ' Every step is tried: a step that fails is printed and the next one
    ' runs. Events go back as they were found.
    eventsWereOn = Application.EnableEvents
    On Error GoTo InitStepFail
    Set ws = ThisWorkbook.Worksheets("Categories")
    If ws Is Nothing Then Exit Sub

    Application.EnableEvents = False

    modFinance.UnprotectSheet ws
    ws.Range(CM_MODE).Value = "Select Action..."
    modFinance.ReprotectSheet ws

    ' All mode-dependent UI state (row visibility for the selector
    ' and Reassign To ranges, action-button visibility, field
    ' clearing, idle status and severity) is owned by
    ' HandleModeChange, the single choke point.  Initialize sets
    ' the mode value and delegates; it duplicates none of it.
    HandleModeChange

    Application.EnableEvents = eventsWereOn

    RefreshCategoryGrid
    Exit Sub

InitStepFail:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "InitializeCategoryManager error: " & errNum & " - " & errDesc & _
                "; that step was skipped and the next one ran."
    Resume Next
End Sub

' ----------------------------------------------------------------
' HandleModeChange - the mode choke point.  Called when the action
' dropdown changes, by InitializeCategoryManager, by Cancel
' (ClearCategoryForm) and when the chosen category is emptied.  It
' starts the chosen action over: the detail fields unlocked and
' emptied, the category note cleared, the mode's rows and buttons
' shown, and the mode's opening message.
' ----------------------------------------------------------------
Public Sub HandleModeChange()
    Dim ws As Worksheet
    Dim mode As String
    Dim stepName As String
    Dim errNum As Long
    Dim errDesc As String

    On Error GoTo ModeFail
    mLastModeError = ""

    stepName = "find the sheet"
    Set ws = ThisWorkbook.Worksheets(modFinance.SH_CATEGORY_MANAGER)
    mode = Nz(ws.Range(CM_MODE).Value, "Select Action...")

    stepName = "unlock and empty the fields"
    modFinance.UnprotectSheet ws
    SetDetailFieldsLocked ws, False
    ClearAllCategoryFields ws

    stepName = "show the mode's rows"
    If mode = "Select Action..." Or mode = "Create New Category" Then
        ws.Range(CM_SELECT_CATEGORY_RANGE).EntireRow.Hidden = True
    Else
        ws.Range(CM_SELECT_CATEGORY_RANGE).EntireRow.Hidden = False
    End If

    ' Reassign To rows (field row + spacer row) show only in Delete
    ' mode; the field only participates in in-use deletions.
    ws.Range(CM_REASSIGN_TO_RANGE).EntireRow.Hidden = (mode <> "Delete Category")
    modFinance.ReprotectSheet ws
    ' The form's rows changed: whether it stays frozen above the list is
    ' decided again for the window.
    modView.FitFreezeToWindow ws

    ' Action-button visibility per mode: Delete mode shows the
    ' Delete button and hides Save; every other mode (including the
    ' idle prompt) shows Save and hides Delete.
    stepName = "show the mode's buttons"
    ShowActionButtons ws, mode, True

    Select Case mode
        Case "Select Action..."
            SetStatus "Select an action to begin.", False
        Case "Create New Category"
            SetStatus "Enter new category details below.", False
        Case "Edit Category"
            SetStatus "Select a category to edit.", False
        Case "Delete Category"
            SetStatus "Select a category to delete.  If it is in use, also choose a Reassign To category.", False
    End Select
    Exit Sub

ModeFail:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "modCategoryManager.HandleModeChange error at " & stepName & ": " & _
                errNum & " - " & errDesc
    mLastModeError = "HandleModeChange failed at " & stepName & ": " & errDesc
    On Error Resume Next
    If Not ws Is Nothing Then modFinance.ReprotectSheet ws
    SetStatus "The form couldn't be set up for that choice because of an unexpected error (" & _
              modFinance.ErrorDetail(errNum, errDesc) & ").", True
End Sub

' ----------------------------------------------------------------
' RefreshCategoryGrid
' Writes all tbl_Categories rows to the grid below CM_GridHeader.
' Read-only display - editing is done directly in tbl_Categories.
' Canonical pattern: writes ONLY values; native cell formatting
' and CF rules on the sheet handle stripes, borders, alignment,
' and number formats.
' ----------------------------------------------------------------
Public Sub RefreshCategoryGrid()
    Dim ws As Worksheet
    Dim tbl As ListObject
    Dim hdrCell As Range
    Dim firstDataRow As Long, firstCol As Long
    Dim gridLastRow As Long
    Dim i As Long, writeRow As Long
    Dim writtenCount As Long
    Dim rowCount As Long
    Dim batchOpen As Boolean
    Dim errNum As Long
    Dim errDesc As String
    Dim cID As Long, cName As Long, cGroup As Long, cType As Long
    Dim cTaxF As Long, cTaxL As Long, cSys As Long, cActive As Long
    Dim cDisc As Long
    Dim body As Variant
    Dim gridVals() As Variant

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Categories")
    If ws Is Nothing Then Exit Sub
    Set tbl = ThisWorkbook.Worksheets("data_cats").ListObjects("tbl_Categories")
    If tbl Is Nothing Then Exit Sub
    Set hdrCell = ws.Range(CM_GRID_HEADER)
    If hdrCell Is Nothing Then Exit Sub

    ' The grid only shows the table: a failure here is reported and the
    ' sheet left protected, and never reaches the caller, whose work is
    ' already done.
    On Error GoTo GridFail

    firstDataRow = hdrCell.row + 1
    firstCol = hdrCell.Column
    gridLastRow = firstDataRow + DEFAULT_GRID_ROWS - 1
    rowCount = tbl.ListRows.count

    modFinance.BeginBatch
    batchOpen = True
    modFinance.UnprotectSheet ws

    ' Canonical clear: full window reset. The rows are shown and hidden
    ' once, below, when it is known how many the categories fill.
    modTheme.ResetGridCells ws, firstDataRow, gridLastRow, _
                             firstCol, firstCol + GC_TOTAL_COLS - 1

    If rowCount = 0 Then GoTo HandleEmpty

    ' Get column indices
    cID = tbl.ListColumns("CategoryID").Index
    cName = tbl.ListColumns("Category").Index
    cGroup = tbl.ListColumns("CategoryGroup").Index
    cType = tbl.ListColumns("CategoryType").Index
    cTaxF = tbl.ListColumns("TaxForm").Index
    cTaxL = tbl.ListColumns("TaxFormLine").Index
    cSys = tbl.ListColumns("IsSystem").Index
    cActive = tbl.ListColumns("IsActive").Index
    cDisc = tbl.ListColumns("IsDiscretionary").Index

    ' The categories are read in one block. The grid lists every row with
    ' a CategoryID (template rows are left out), up to its capacity.
    body = modFinance.ReadTableBody(tbl)
    writtenCount = 0
    If IsArray(body) Then
        For i = 1 To UBound(body, 1)
            If Nz(body(i, cID), "") <> "" Then
                If writtenCount < DEFAULT_GRID_ROWS Then writtenCount = writtenCount + 1
            End If
        Next i
    End If

    ' The rows listed are written in one block
    If writtenCount > 0 Then
        ReDim gridVals(1 To writtenCount, 1 To GC_TOTAL_COLS)
        writeRow = 0
        For i = 1 To UBound(body, 1)
            ' Skip template rows (empty CategoryID)
            If Nz(body(i, cID), "") = "" Then GoTo NextCatRow

            ' Cap at grid capacity
            If writeRow >= writtenCount Then Exit For
            writeRow = writeRow + 1

            gridVals(writeRow, GC_CAT_ID + 1) = Nz(body(i, cID), "")
            gridVals(writeRow, GC_CAT_NAME + 1) = Nz(body(i, cName), "")
            gridVals(writeRow, GC_CAT_GROUP + 1) = Nz(body(i, cGroup), "")
            gridVals(writeRow, GC_CAT_TYPE + 1) = Nz(body(i, cType), "")
            gridVals(writeRow, GC_TAX_FORM + 1) = Nz(body(i, cTaxF), "")
            gridVals(writeRow, GC_TAX_LINE + 1) = Nz(body(i, cTaxL), "")
            gridVals(writeRow, GC_IS_SYS + 1) = IIf(modFinance.IsYesOrTrue(body(i, cSys)), "Yes", "No")
            gridVals(writeRow, GC_IS_ACTIVE + 1) = IIf(modFinance.IsYesOrTrue(body(i, cActive)), "Yes", "No")
            gridVals(writeRow, GC_IS_DISC + 1) = IIf(modFinance.IsYesOrTrue(body(i, cDisc)), "Yes", "No")
NextCatRow:
        Next i
        ws.Range(ws.Cells(firstDataRow, firstCol), _
                 ws.Cells(firstDataRow + writtenCount - 1, firstCol + GC_TOTAL_COLS - 1)).Value = gridVals
    End If

    ' The rows listed are shown and the rest of the window hidden (every
    ' row hidden when nothing is listed)
    modTheme.HideGridTail ws, firstDataRow, gridLastRow, _
                           firstDataRow + writtenCount - 1

    GoTo FinishGrid

HandleEmpty:
    ' Defensive: the workbook ships with its categories, so this is rarely hit.
    ' If somehow empty, write a friendly message in the first grid row,
    ' the one row shown.
    modTheme.HideGridTail ws, firstDataRow, gridLastRow, firstDataRow
    ws.Cells(firstDataRow, firstCol + GC_CAT_NAME).Value = _
        ChrW(8505) & " No existing categories."

FinishGrid:
    modFinance.ReprotectSheet ws
    modFinance.EndBatch
    batchOpen = False

    ' Reset scroll position to top of grid. ScrollTo makes the scroll
    ' once the screen shows: at once after EndBatch, or, while a
    ' navigation button holds the screen, when the sheet appears.
    On Error Resume Next
    modFinance.ScrollTo ws.Range("CM_ScrollTarget")
    On Error GoTo 0
    Exit Sub

GridFail:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "modCategoryManager.RefreshCategoryGrid error: " & errNum & " - " & errDesc
    On Error Resume Next
    modFinance.ReprotectSheet ws
    If batchOpen Then modFinance.EndBatch
End Sub

Private Sub ClearAllCategoryFields(Optional ws As Worksheet = Nothing)
    ' Empties the form.  The sheet's change handler is kept out of it:
    ' emptying the category choice would otherwise start the action
    ' over and replace the message the caller has just written.
    Dim eventsWereOn As Boolean

    On Error Resume Next
    eventsWereOn = Application.EnableEvents
    Application.EnableEvents = False

    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets("Categories")
    End If

    If ws Is Nothing Then
        Debug.Print "modCategoryManager.ClearAllCategoryFields: the Categories sheet was not found; nothing cleared."
        Application.EnableEvents = eventsWereOn
        Exit Sub
    End If

    ws.Range("CM_SelectCategory").Value = ""
    ws.Range("CM_ReassignTo").Value = ""
    ws.Range("CM_CategoryName").Value = ""
    ws.Range("CM_CategoryType").Value = ""
    ws.Range("CM_IsActive").Value = True
    ws.Range("CM_CategoryGroup").Value = ""
    ws.Range("CM_TaxForm").Value = ""
    ws.Range("CM_TaxFormLine").Value = ""
    ws.Range("CM_IsSystem").Value = False
    ws.Range("CM_IsDiscretionary").Value = False

    ' The note area goes back to its own text with the form.
    Err.Clear
    SetCategoryNote ""
    If Err.Number <> 0 Then
        Debug.Print "modCategoryManager.ClearAllCategoryFields: the category note was not cleared - " & _
                    Err.Number & " - " & Err.description
        Err.Clear
    End If

    Application.EnableEvents = eventsWereOn
    On Error GoTo 0
End Sub

Public Sub SaveCategory()
    Dim ws As Worksheet
    Dim tbl As ListObject
    Dim mode As String
    Dim categoryName As String
    Dim categoryType As String
    Dim categoryGroup As String
    Dim taxForm As String
    Dim taxFormLine As String
    Dim isSystem As Boolean
    Dim isActive As Boolean
    Dim isDiscretionary As Boolean
    Dim categoryID As String
    Dim newRow As ListRow
    Dim i As Long
    Dim foundRow As Long
    Dim errNum As Long
    Dim errDesc As String
    Dim stepName As String
    Dim entryDepth As Long, entryEvents As Boolean

    On Error GoTo ErrorHandler
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents
    stepName = "read the form"

    mode = Nz(Range(CM_MODE).Value, "Select Action...")
    categoryName = Trim(Nz(Range(CM_CATEGORY_NAME).Value, ""))
    categoryType = Nz(Range(CM_CATEGORY_TYPE).Value, "")
    categoryGroup = Nz(Range(CM_CATEGORY_GROUP).Value, "")

    taxForm = Nz(Range(CM_TAX_FORM).Value, "")
    taxFormLine = Nz(Range(CM_TAX_FORM_LINE).Value, "")
    isSystem = modFinance.IsYesOrTrue(Range(CM_IS_SYSTEM).Value)
    isActive = modFinance.IsYesOrTrue(Range(CM_IS_ACTIVE).Value)
    isDiscretionary = modFinance.IsYesOrTrue(Range(CM_IS_DISCRETIONARY).Value)

    If categoryName = "" Then
        SetStatus "Error:  Category Name is required.", True
        Range(CM_CATEGORY_NAME).Select
        Exit Sub
    End If

    If categoryType = "" Then
        SetStatus "Error:  Category Type is required.", True
        Range(CM_CATEGORY_TYPE).Select
        Exit Sub
    End If

    ' The Category Type list offers Expense, Income and Non-Cash; the system
    ' types belong to the system categories, which are never saved here.
    ' Non-Cash (the two Asset Valuation categories) stays out of every
    ' income and spending total, as the system types do.
    If categoryType <> "Expense" And categoryType <> "Income" And categoryType <> "Non-Cash" Then
        SetStatus "Error:  Category Type must be Expense, Income or Non-Cash.", True
        Range(CM_CATEGORY_TYPE).Select
        Exit Sub
    End If

    ' The tax report lists a category only with both its form and its line
    If (Trim$(taxForm) = "") <> (Trim$(taxFormLine) = "") Then
        SetStatus "Error:  Fill in both Tax Form and Tax Form Line, or leave both empty.  " & _
                  "The Tax-Related Transactions report needs both to list this category.", True
        If Trim$(taxForm) = "" Then
            Range(CM_TAX_FORM).Select
        Else
            Range(CM_TAX_FORM_LINE).Select
        End If
        Exit Sub
    End If

    Set ws = ThisWorkbook.Worksheets("data_cats")
    Set tbl = ws.ListObjects("tbl_Categories")

    ' The Budgeting grid on screen is saved before the tables change: the
    ' redraw after the save draws it again from the table.
    stepName = "save the Budgeting grid"
    modBudget.SaveGridShown

    If mode = "Create New Category" Then
        stepName = "create the category"
        If Trim$(categoryGroup) = "" Then
            SetStatus "Error:  Category Group is required.", True
            Range(CM_CATEGORY_GROUP).Select
            Exit Sub
        End If

        Dim catCount As Long
        catCount = 0
        For i = 1 To tbl.ListRows.count
            If LCase(Nz(tbl.ListRows(i).Range.Cells(1, tbl.ListColumns("Category").Index).Value, "")) = LCase(categoryName) Then
                SetStatus "Error:  A category with this name already exists.", True
                Exit Sub
            End If
            If Nz(tbl.ListRows(i).Range.Cells(1, tbl.ListColumns("CategoryID").Index).Value, "") <> "" Then
                catCount = catCount + 1
            End If
        Next i

        ' The Categories list shows 200 rows, and Budgeting has room for
        ' that many categories.
        If catCount >= DEFAULT_GRID_ROWS Then
            SetStatus "Error:  The workbook holds up to " & _
                      modFinance.CountText(DEFAULT_GRID_ROWS, "category", "categories") & _
                      ".  To add another, delete one you no longer use.", True
            Exit Sub
        End If

        categoryID = GetNextCategoryID()

        modFinance.BeginBatch
        Set newRow = tbl.ListRows.Add
        With newRow.Range
            .Cells(1, tbl.ListColumns("CategoryID").Index).Value = categoryID
            .Cells(1, tbl.ListColumns("Category").Index).Value = categoryName
            .Cells(1, tbl.ListColumns("CategoryType").Index).Value = categoryType
            .Cells(1, tbl.ListColumns("IsActive").Index).Value = isActive

            On Error Resume Next
            .Cells(1, tbl.ListColumns("CategoryGroup").Index).Value = categoryGroup
            .Cells(1, tbl.ListColumns("TaxForm").Index).Value = taxForm
            .Cells(1, tbl.ListColumns("TaxFormLine").Index).Value = taxFormLine
            .Cells(1, tbl.ListColumns("IsSystem").Index).Value = isSystem
            .Cells(1, tbl.ListColumns("IsDiscretionary").Index).Value = isDiscretionary
            On Error GoTo ErrorHandler
        End With

        stepName = "empty the form"
        ClearAllCategoryFields
        RefreshCategoryGrid
        RedrawBudgeting
        modFinance.EndBatch
        SetStatus "Category '" & categoryName & "' created.", False

    ElseIf mode = "Edit Category" Then
        stepName = "update the category"
        Dim selectedCategory As String
        selectedCategory = Nz(Range(CM_SELECT_CATEGORY).Value, "")

        If selectedCategory = "" Then
            SetStatus "Error:  Please select a category to edit.", True
            Exit Sub
        End If

        foundRow = 0
        For i = 1 To tbl.ListRows.count
            If Nz(tbl.ListRows(i).Range.Cells(1, tbl.ListColumns("Category").Index).Value, "") = selectedCategory Then
                foundRow = i
                Exit For
            End If
        Next i

        If foundRow = 0 Then
            SetStatus "Error:  Selected category not found.", True
            Exit Sub
        End If

        ' A system category is never changed through the form: its
        ' fields lock and Save hides while one is loaded, and this
        ' refusal stands behind both.  The stored flag is the
        ' authority, never the form's checkbox.
        If modFinance.IsYesOrTrue(tbl.ListRows(foundRow).Range.Cells(1, tbl.ListColumns("IsSystem").Index).Value) Then
            SetStatus "Error:  '" & selectedCategory & "' is a system category and cannot be edited.", True
            Exit Sub
        End If

        If LCase(categoryName) <> LCase(selectedCategory) Then
            For i = 1 To tbl.ListRows.count
                If i <> foundRow And LCase(Nz(tbl.ListRows(i).Range.Cells(1, tbl.ListColumns("Category").Index).Value, "")) = LCase(categoryName) Then
                    SetStatus "Error:  A category with this name already exists.", True
                    Exit Sub
                End If
            Next i
        End If

        ' A category whose spending a rollover archived keeps its type: the
        ' archive stores that spending with income as a plus figure, so a
        ' new type would turn every archived month to the wrong sign.
        If categoryType <> Nz(tbl.ListRows(foundRow).Range.Cells(1, tbl.ListColumns("CategoryType").Index).Value, "") Then
            Dim editID As String
            editID = Nz(tbl.ListRows(foundRow).Range.Cells(1, tbl.ListColumns("CategoryID").Index).Value, "")
            If RowsWithCategory(modFinance.GetTable(modFinance.TBL_BUDGET_ARCHIVE), "CategoryID", editID) > 0 Then
                SetStatus "Error:  '" & selectedCategory & "' has spending archived by a Periodic Rollover, " & _
                          "so its Category Type can't be changed.  Create a new category instead.", True
                Range(CM_CATEGORY_TYPE).Select
                Exit Sub
            End If
        End If

        ' The stored system flag is left as it is (an edited category is
        ' never a system one).
        modFinance.BeginBatch
        With tbl.ListRows(foundRow).Range
            .Cells(1, tbl.ListColumns("Category").Index).Value = categoryName
            .Cells(1, tbl.ListColumns("CategoryType").Index).Value = categoryType
            .Cells(1, tbl.ListColumns("IsActive").Index).Value = isActive

            On Error Resume Next
            .Cells(1, tbl.ListColumns("CategoryGroup").Index).Value = categoryGroup
            .Cells(1, tbl.ListColumns("TaxForm").Index).Value = taxForm
            .Cells(1, tbl.ListColumns("TaxFormLine").Index).Value = taxFormLine
            .Cells(1, tbl.ListColumns("IsDiscretionary").Index).Value = isDiscretionary
            On Error GoTo ErrorHandler
        End With

        stepName = "empty the form"
        ClearAllCategoryFields
        RefreshCategoryGrid
        RedrawBudgeting
        modFinance.EndBatch
        SetStatus "Category '" & categoryName & "' updated successfully.", False
    End If

    Exit Sub

ErrorHandler:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "modCategoryManager.SaveCategory at " & stepName, errNum, errDesc, _
                                entryDepth, entryEvents, ThisWorkbook.Worksheets(modFinance.SH_CATEGORY_MANAGER)
    SetStatus "Saving the category didn't complete because of an unexpected error (" & _
              modFinance.ErrorDetail(errNum, errDesc) & ").", True
End Sub

Public Sub DeleteCategory()
    Dim ws As Worksheet
    Dim tbl As ListObject
    Dim selectedCategory As String
    Dim categoryID As String
    Dim i As Long
    Dim foundRow As Long
    Dim usage As Variant
    Dim useCount As Long
    Dim errNum As Long
    Dim errDesc As String
    Dim stepName As String
    Dim entryDepth As Long, entryEvents As Boolean

    On Error GoTo ErrorHandler
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents
    stepName = "find the category"

    If Nz(Range(CM_MODE).Value, "") <> "Delete Category" Then
        SetStatus "Error:  Switch to Delete Category mode first.", True
        Exit Sub
    End If

    selectedCategory = Nz(Range(CM_SELECT_CATEGORY).Value, "")

    If selectedCategory = "" Then
        SetStatus "Error:  Please select a category to delete.", True
        Exit Sub
    End If

    Set ws = ThisWorkbook.Worksheets("data_cats")
    Set tbl = ws.ListObjects("tbl_Categories")

    foundRow = 0
    For i = 1 To tbl.ListRows.count
        If Nz(tbl.ListRows(i).Range.Cells(1, tbl.ListColumns("Category").Index).Value, "") = selectedCategory Then
            foundRow = i
            categoryID = Nz(tbl.ListRows(i).Range.Cells(1, tbl.ListColumns("CategoryID").Index).Value, "")
            Exit For
        End If
    Next i

    If foundRow = 0 Then
        SetStatus "Error:  Selected category not found.", True
        Exit Sub
    End If

    ' System categories are never deleted: the workbook keeps them for
    ' its own use.
    If modFinance.IsYesOrTrue(tbl.ListRows(foundRow).Range.Cells(1, tbl.ListColumns("IsSystem").Index).Value) Then
        SetStatus "Error:  '" & selectedCategory & "' is a system category and cannot be deleted.", True
        Exit Sub
    End If

    ' Nor is a category the workbook fills in by number
    ' (modFinance.AutoCategoryUse): later entries would carry a number
    ' with no category.  The Delete button hides while one is chosen;
    ' this refusal stands behind it.
    If modFinance.AutoCategoryUse(categoryID) <> "" Then
        SetStatus "Error:  '" & selectedCategory & "' cannot be deleted because the workbook relies on it.", True
        Exit Sub
    End If

    ' The Budgeting grid on screen is saved first, so its amounts are
    ' counted below and the redraw after the delete loses nothing.
    stepName = "save the Budgeting grid"
    modBudget.SaveGridShown

    stepName = "count its uses"
    usage = CategoryUsageCounts(categoryID)
    useCount = UsageTotal(usage)

    If useCount > 0 Then
        ' In-use deletion requires a reassignment target chosen in the
        ' native Reassign To field (validation-list dropdown).  There
        ' is no deactivate branch here: hiding a category lives in
        ' Edit Category mode via the Active field.
        Dim reassignName As String
        reassignName = Nz(Range(CM_REASSIGN_TO).Value, "")

        If reassignName = "" Then
            SetStatus "Error:  '" & selectedCategory & "' is used by " & UsageText(usage) & _
                      ".  Choose a Reassign To category, " & _
                      "or hide the category instead (Edit Category mode, uncheck 'Active Category').", True
            Exit Sub
        End If

        ' Resolve the reassignment target by its category name
        Dim newCategoryID As String: newCategoryID = ""
        Dim targetActive As Boolean: targetActive = False
        Dim targetType As String: targetType = ""
        For i = 1 To tbl.ListRows.count
            If Nz(tbl.ListRows(i).Range.Cells(1, tbl.ListColumns("Category").Index).Value, "") = reassignName Then
                newCategoryID = Nz(tbl.ListRows(i).Range.Cells(1, tbl.ListColumns("CategoryID").Index).Value, "")
                targetActive = modFinance.IsYesOrTrue(tbl.ListRows(i).Range.Cells(1, tbl.ListColumns("IsActive").Index).Value)
                targetType = Nz(tbl.ListRows(i).Range.Cells(1, tbl.ListColumns("CategoryType").Index).Value, "")
                Exit For
            End If
        Next i

        If newCategoryID = "" Then
            SetStatus "Error:  Reassigned category not found.  Pick it from the dropdown list.", True
            Exit Sub
        End If

        If newCategoryID = categoryID Then
            SetStatus "Error:  Reassigned category must differ from the category being deleted.", True
            Exit Sub
        End If

        If Not targetActive Then
            SetStatus "Error:  Reassigned category is inactive.  Choose an active category.", True
            Exit Sub
        End If

        ' An Expense category is reassigned only to an Expense category, and
        ' an Income one only to an Income one: its budgets and archived
        ' spending move with it, and would otherwise count on the wrong side.
        ' A Non-Cash one goes only to a Non-Cash one: its entries are in no
        ' income or spending total and would otherwise enter one.
        Dim deletedType As String
        deletedType = Nz(tbl.ListRows(foundRow).Range.Cells(1, tbl.ListColumns("CategoryType").Index).Value, "")
        If (deletedType = "Expense" Or deletedType = "Income" Or deletedType = "Non-Cash") And targetType <> deletedType Then
            SetStatus "Error:  Reassign To must be " & _
                      IIf(deletedType = "Income", "an Income", IIf(deletedType = "Expense", "an Expense", "a Non-Cash")) & _
                      " category, like '" & selectedCategory & "'.", True
            Exit Sub
        End If

        If MsgBox("Delete '" & selectedCategory & "' and reassign its " & UsageText(usage) & _
                  " to '" & reassignName & "'?", vbYesNo + vbQuestion, "Confirm Delete And Reassign") = vbNo Then
            SetStatus "Delete operation canceled.", False
            Exit Sub
        End If

        stepName = "reassign and delete"
        modFinance.BeginBatch
        ReassignCategory categoryID, newCategoryID

        For i = 1 To tbl.ListRows.count
            If Nz(tbl.ListRows(i).Range.Cells(1, tbl.ListColumns("CategoryID").Index).Value, "") = categoryID Then
                tbl.ListRows(i).Delete
                Exit For
            End If
        Next i

        ClearAllCategoryFields
        RefreshCategoryGrid
        RedrawBudgeting
        modFinance.EndBatch
        SetStatus "Category reassigned and deleted.  " & _
                  modFinance.CountText(useCount, "item", "items") & " updated.", False
        Exit Sub
    End If

    If MsgBox("Delete category '" & selectedCategory & "'?" & vbCrLf & vbCrLf & _
              "This cannot be undone!", vbYesNo + vbExclamation, "Confirm Delete") = vbNo Then
        SetStatus "Delete operation canceled.", False
        Exit Sub
    End If

    stepName = "delete"
    modFinance.BeginBatch
    tbl.ListRows(foundRow).Delete
    RemoveBudgetRows modFinance.GetTable(modFinance.TBL_BUDGET), categoryID
    RemoveBudgetRows modFinance.GetTable(modFinance.TBL_BUDGET_ARCHIVE), categoryID

    ClearAllCategoryFields
    RefreshCategoryGrid
    RedrawBudgeting
    modFinance.EndBatch
    SetStatus "Category '" & selectedCategory & "' deleted.", False

    Exit Sub

ErrorHandler:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "modCategoryManager.DeleteCategory at " & stepName, errNum, errDesc, _
                                entryDepth, entryEvents, ThisWorkbook.Worksheets(modFinance.SH_CATEGORY_MANAGER)
    SetStatus "Deleting the category didn't complete because of an unexpected error (" & _
              modFinance.ErrorDetail(errNum, errDesc) & ").", True
End Sub

Public Sub ClearCategoryForm()
    ' Cancel: starts the chosen action over, exactly as choosing it
    ' again in the action dropdown does.  Both builds run it as well,
    ' inside their batch, so a shipped copy carries no loaded category and
    ' no note.  A failure shows on the status line; run inside a batch it
    ' is also passed on, so the build report records it.
    Dim errNum As Long, errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean

    On Error GoTo ClearFail
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents
    HandleModeChange
    If mLastModeError <> "" Then
        If entryDepth > 0 Then
            Err.Raise vbObjectError + 513, "modCategoryManager.ClearCategoryForm", mLastModeError
        End If
    End If
    Exit Sub

ClearFail:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "ClearCategoryForm", errNum, errDesc, entryDepth, entryEvents, _
                                ThisWorkbook.Worksheets(modFinance.SH_CATEGORY_MANAGER)
    If entryDepth > 0 Then Err.Raise errNum, "modCategoryManager.ClearCategoryForm", errDesc
    MsgBox "The form couldn't be cleared because of an unexpected error (" & _
           modFinance.ErrorDetail(errNum, errDesc) & "). Please try again.", _
           vbCritical, "Cancel"
End Sub

Public Sub LoadCategoryForEdit()
    Dim wsForm As Worksheet
    Dim tbl As ListObject
    Dim selectedCategory As String
    Dim mode As String
    Dim i As Long
    Dim foundRow As Long
    Dim loadedID As String
    Dim loadedIsSystem As Boolean
    Dim useText As String
    Dim actionAllowed As Boolean
    Dim discVal As Variant
    Dim stepName As String
    Dim errNum As Long
    Dim errDesc As String

    On Error GoTo ErrorHandler

    stepName = "read the choice"
    Set wsForm = ThisWorkbook.Worksheets(modFinance.SH_CATEGORY_MANAGER)
    selectedCategory = Nz(wsForm.Range(CM_SELECT_CATEGORY).Value, "")
    mode = Nz(wsForm.Range(CM_MODE).Value, "")

    ' An emptied choice starts the chosen action over.
    If selectedCategory = "" Then
        HandleModeChange
        Exit Sub
    End If

    stepName = "find the category"
    Set tbl = ThisWorkbook.Worksheets("data_cats").ListObjects("tbl_Categories")
    foundRow = 0
    For i = 1 To tbl.ListRows.count
        If Nz(tbl.ListRows(i).Range.Cells(1, tbl.ListColumns("Category").Index).Value, "") = selectedCategory Then
            foundRow = i
            Exit For
        End If
    Next i

    If foundRow = 0 Then
        Debug.Print "modCategoryManager.LoadCategoryForEdit: '" & selectedCategory & _
                    "' is not in the category table; the form starts over."
        HandleModeChange
        SetStatus "Error:  Selected category not found.", True
        Exit Sub
    End If

    ' What the workbook does with this category decides what the chosen
    ' action may do with it: a system category (the stored flag is the
    ' authority) is neither edited nor deleted, and a category the
    ' workbook fills in by number (modFinance.AutoCategoryUse) is never
    ' deleted.
    With tbl.ListRows(foundRow).Range
        loadedID = Trim$(CStr(Nz(.Cells(1, tbl.ListColumns("CategoryID").Index).Value, "")))
        loadedIsSystem = modFinance.IsYesOrTrue(.Cells(1, tbl.ListColumns("IsSystem").Index).Value)
    End With
    useText = modFinance.AutoCategoryUse(loadedID)
    If mode = "Delete Category" Then
        actionAllowed = (Not loadedIsSystem) And (useText = "")
    Else
        actionAllowed = Not loadedIsSystem
    End If

    stepName = "fill the form"
    modFinance.UnprotectSheet wsForm
    With tbl.ListRows(foundRow).Range
        wsForm.Range(CM_CATEGORY_NAME).Value = Nz(.Cells(1, tbl.ListColumns("Category").Index).Value, "")
        wsForm.Range(CM_CATEGORY_TYPE).Value = Nz(.Cells(1, tbl.ListColumns("CategoryType").Index).Value, "")
        wsForm.Range(CM_IS_ACTIVE).Value = modFinance.IsYesOrTrue(.Cells(1, tbl.ListColumns("IsActive").Index).Value)
        wsForm.Range(CM_CATEGORY_GROUP).Value = Nz(.Cells(1, tbl.ListColumns("CategoryGroup").Index).Value, "")
        wsForm.Range(CM_TAX_FORM).Value = Nz(.Cells(1, tbl.ListColumns("TaxForm").Index).Value, "")
        wsForm.Range(CM_TAX_FORM_LINE).Value = Nz(.Cells(1, tbl.ListColumns("TaxFormLine").Index).Value, "")
        wsForm.Range(CM_IS_SYSTEM).Value = loadedIsSystem

        discVal = .Cells(1, tbl.ListColumns("IsDiscretionary").Index).Value
        If IsEmpty(discVal) Or IsNull(discVal) Then
            wsForm.Range(CM_IS_DISCRETIONARY).Value = False
        Else
            wsForm.Range(CM_IS_DISCRETIONARY).Value = modFinance.IsYesOrTrue(discVal)
        End If
    End With

    ' A system category in Edit Category is shown, never changed: its
    ' fields lock.  Every other load leaves them open.
    stepName = "lock or unlock the fields"
    SetDetailFieldsLocked wsForm, (mode = "Edit Category") And loadedIsSystem

    stepName = "write the category note"
    SetCategoryNote CategoryNoteText(mode, loadedIsSystem, useText)
    modFinance.ReprotectSheet wsForm

    stepName = "show the buttons"
    ShowActionButtons wsForm, mode, actionAllowed

    ' The status line is the last thing written.
    If mode = "Delete Category" Then
        If loadedIsSystem Then
            SetStatus "'" & selectedCategory & "' is a system category and cannot be deleted.  See the note below.", True
        ElseIf useText <> "" Then
            SetStatus "'" & selectedCategory & "' cannot be deleted.  See the note below.", True
        Else
            SetStatus "Category loaded.  Click 'Delete' to delete it.", False
        End If
    ElseIf loadedIsSystem Then
        SetStatus "'" & selectedCategory & "' is a system category and cannot be edited.  See the note below.", True
    Else
        SetStatus "Category loaded for editing.", False
    End If
    Exit Sub

ErrorHandler:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "modCategoryManager.LoadCategoryForEdit error at " & stepName & ": " & _
                errNum & " - " & errDesc
    On Error Resume Next
    If Not wsForm Is Nothing Then modFinance.ReprotectSheet wsForm
    SetStatus "The category couldn't be loaded because of an unexpected error (" & _
              modFinance.ErrorDetail(errNum, errDesc) & ").", True
End Sub

Private Sub SetStatus(message As String, isErrorMsg As Boolean)
    ' The Categories sheet's status line (modFinance.WriteStatusLine writes
    ' the message and its severity; native formatting owns the colors).
    ' Severity: 0 = informational, 1 = error.
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(modFinance.SH_CATEGORY_MANAGER)
    On Error GoTo 0
    If isErrorMsg Then
        modFinance.WriteStatusLine ws, CM_STATUS, message, modFinance.SEV_ERROR
    Else
        modFinance.WriteStatusLine ws, CM_STATUS, message, modFinance.SEV_INFO
    End If
End Sub

' ----------------------------------------------------------------
' SetDetailFieldsLocked - the one place the detail fields (Category
' Name through Discretionary Category) lock and unlock: locked while
' a system category is loaded in Edit Category, open at every other
' time.  Each field's look follows its lock through the style
' registry.  The caller holds the sheet unprotected; errors reach
' the caller's handler.
' ----------------------------------------------------------------
Private Sub SetDetailFieldsLocked(ws As Worksheet, ByVal isLocked As Boolean)
    Dim fieldNames As Variant
    Dim i As Long

    fieldNames = Array(CM_CATEGORY_NAME, CM_CATEGORY_GROUP, CM_CATEGORY_TYPE, _
                       CM_TAX_FORM, CM_TAX_FORM_LINE, CM_IS_ACTIVE, _
                       CM_IS_DISCRETIONARY)
    For i = LBound(fieldNames) To UBound(fieldNames)
        modFinance.SetRangeLocked ws, CStr(fieldNames(i)), isLocked
    Next i
End Sub

' ----------------------------------------------------------------
' ShowActionButtons - Save shows in every action except Delete
' Category, and Delete only in Delete Category.  A category the
' chosen action may not change (a system category in Edit Category;
' a system category or one the workbook fills in by number in Delete
' Category) hides that action's button.
' ----------------------------------------------------------------
Private Sub ShowActionButtons(ws As Worksheet, ByVal mode As String, ByVal actionAllowed As Boolean)
    ws.Shapes("btnCMSave").visible = (mode <> "Delete Category") And actionAllowed
    ws.Shapes("btnCMDelete").visible = (mode = "Delete Category") And actionAllowed
End Sub

' ----------------------------------------------------------------
' SetCategoryNote - writes the note the note area under the action
' shows: the area's formula shows this cell whenever it holds text,
' and its own text otherwise.  An empty note clears the cell.  The
' sheet is unprotected by the caller, or protected for the user
' interface only.
' ----------------------------------------------------------------
Private Sub SetCategoryNote(ByVal noteText As String)
    Dim rng As Range

    On Error Resume Next
    Set rng = ThisWorkbook.names(CM_CATEGORY_NOTE).RefersToRange
    On Error GoTo 0

    If rng Is Nothing Then
        Debug.Print "modCategoryManager.SetCategoryNote: the name " & CM_CATEGORY_NOTE & _
                    " is not defined; no category note shown."
        Exit Sub
    End If

    If noteText = "" Then
        rng.ClearContents
    Else
        rng.Value = noteText
    End If
End Sub

' ----------------------------------------------------------------
' CategoryNoteText - the note for a category the workbook uses
' itself: what it is used for (modFinance.AutoCategoryUse) followed
' by what the chosen action may do with it.  Empty for every other
' category, which leaves the note area to its own text.
' ----------------------------------------------------------------
Private Function CategoryNoteText(ByVal mode As String, ByVal isSystem As Boolean, _
                                  ByVal useText As String) As String
    Dim ending As String

    CategoryNoteText = ""
    If useText = "" And Not isSystem Then Exit Function

    If mode = "Delete Category" Then
        If isSystem Then
            ending = "As a system category, it cannot be edited, deleted or deactivated."
        Else
            ending = "It cannot be deleted because the workbook relies on it.  To take it " & _
                     "off your category lists, choose Edit Category and uncheck its " & _
                     "'Active Category' checkbox instead; the workbook will keep using it."
        End If
    Else
        If isSystem Then
            ending = "System categories stay active and cannot be edited or deleted."
        Else
            ending = "Renaming it or changing its other settings does not change how the " & _
                     "workbook uses it.  If you deactivate it, it no longer appears in your " & _
                     "category lists, but the workbook keeps using it."
        End If
    End If

    If useText <> "" Then
        CategoryNoteText = "Note:  " & useText & "  " & ending
    Else
        CategoryNoteText = "Note:  " & ending
    End If
End Function

Private Function CategoryUsageCounts(ByVal categoryID As String) As Variant
    ' Every use of the category, by kind, as the delete question names them:
    ' (0) transactions, (1) scheduled transactions (the series' category or a
    ' waiting one-time category), (2) split lines (a schedule's lines and a
    ' waiting one-time change's lines), (3) budget amounts that are not
    ' zero (live, and archived with their actual spending), (4) escrow
    ' items. Each column is read in one block.
    Dim usage(0 To 4) As Long
    Dim tbl As ListObject
    Dim catCol As Variant, onceCol As Variant
    Dim r As Long

    CategoryUsageCounts = usage
    ' A blank ID would count every row with no category (transfers, split
    ' parents)
    If Len(categoryID) = 0 Then
        Debug.Print "CategoryUsageCounts: the category has no ID; nothing counted."
        Exit Function
    End If

    usage(0) = RowsWithCategory(modFinance.GetTable(modFinance.TBL_TRANSACTIONS), "CategoryID", categoryID)

    Set tbl = modFinance.GetTable(modFinance.TBL_SCHEDULED)
    If tbl Is Nothing Then
        Debug.Print "CategoryUsageCounts: the scheduled transactions table was not found; none counted."
    Else
        catCol = modFinance.ReadTableColumn(tbl, "CategoryID")
        onceCol = modFinance.ReadTableColumn(tbl, "NextOnceCategory")
        If IsArray(catCol) Then
            For r = 1 To UBound(catCol, 1)
                If modFinance.CellKey(catCol(r, 1)) = categoryID Then
                    usage(1) = usage(1) + 1
                ElseIf IsArray(onceCol) Then
                    If modFinance.CellKey(onceCol(r, 1)) = categoryID Then usage(1) = usage(1) + 1
                End If
            Next r
        End If
    End If

    usage(2) = RowsWithCategory(modFinance.GetTable(modFinance.TBL_SPLIT_TEMPLATES), "CategoryID", categoryID) + _
               RowsWithCategory(modFinance.GetTable("tbl_NextOnceSplits"), "CategoryID", categoryID)
    usage(3) = BudgetRowsWithAmount(modFinance.GetTable(modFinance.TBL_BUDGET), categoryID, False) + _
               BudgetRowsWithAmount(modFinance.GetTable(modFinance.TBL_BUDGET_ARCHIVE), categoryID, True)
    usage(4) = RowsWithCategory(modFinance.GetTable("tbl_EscrowItems"), "CategoryID", categoryID)

    CategoryUsageCounts = usage
End Function

' The number of rows of the table whose column holds the category.
Private Function RowsWithCategory(tbl As ListObject, ByVal columnName As String, _
                                  ByVal categoryID As String) As Long
    RowsWithCategory = 0
    If tbl Is Nothing Then
        Debug.Print "RowsWithCategory: a table was not found; none counted in it."
        Exit Function
    End If
    RowsWithCategory = modFinance.FindTableRowsWhere(tbl, columnName, categoryID).count
End Function

' The number of budget rows of the category that hold an amount: a
' Budgeted amount other than zero, or in the archive an actual amount
' other than zero. A month saved as 0.00 is no use of the category.
Private Function BudgetRowsWithAmount(tbl As ListObject, ByVal categoryID As String, _
                                      ByVal isArchive As Boolean) As Long
    Dim body As Variant
    Dim cCat As Long, cBud As Long, cAct As Long
    Dim r As Long
    BudgetRowsWithAmount = 0
    If tbl Is Nothing Then
        Debug.Print "BudgetRowsWithAmount: a budget table was not found; none counted in it."
        Exit Function
    End If
    body = modFinance.ReadTableBody(tbl)
    If Not IsArray(body) Then Exit Function
    cCat = modFinance.TableColumnNumber(tbl, "CategoryID")
    cBud = modFinance.TableColumnNumber(tbl, "BudgetAmount")
    cAct = 0
    If isArchive Then cAct = modFinance.TableColumnNumber(tbl, "ActualAmount")
    If cCat = 0 Or cBud = 0 Then
        Debug.Print "BudgetRowsWithAmount: " & tbl.Name & " lacks a budget column; none counted."
        Exit Function
    End If
    For r = 1 To UBound(body, 1)
        If modFinance.CellKey(body(r, cCat)) = categoryID Then
            If modFinance.AsMoney(CDbl(modFinance.Nz(body(r, cBud), 0))) <> 0 Then
                BudgetRowsWithAmount = BudgetRowsWithAmount + 1
            ElseIf cAct > 0 Then
                If modFinance.AsMoney(CDbl(modFinance.Nz(body(r, cAct), 0))) <> 0 Then
                    BudgetRowsWithAmount = BudgetRowsWithAmount + 1
                End If
            End If
        End If
    Next r
End Function

' Removes every budget row of the category (a plain delete calls it once
' no row holds an amount, so only 0.00 rows remain).
Private Sub RemoveBudgetRows(tbl As ListObject, ByVal categoryID As String)
    Dim col As Variant
    Dim doomed() As Boolean
    Dim r As Long, n As Long
    If tbl Is Nothing Then
        Debug.Print "RemoveBudgetRows: a budget table was not found; nothing removed from it."
        Exit Sub
    End If
    If Len(categoryID) = 0 Then Exit Sub
    col = modFinance.ReadTableColumn(tbl, "CategoryID")
    If Not IsArray(col) Then Exit Sub
    ReDim doomed(1 To UBound(col, 1))
    n = 0
    For r = 1 To UBound(col, 1)
        If modFinance.CellKey(col(r, 1)) = categoryID Then
            doomed(r) = True
            n = n + 1
        End If
    Next r
    If n > 0 Then
        Debug.Print "RemoveBudgetRows: " & tbl.Name & " - " & n & " row(s) of 0.00 removed with the category."
        modFinance.DeleteTableRowsInBlocks tbl, doomed
    End If
End Sub

' The sum of the counts CategoryUsageCounts returns.
Private Function UsageTotal(ByVal usage As Variant) As Long
    Dim k As Long
    UsageTotal = 0
    For k = LBound(usage) To UBound(usage)
        UsageTotal = UsageTotal + usage(k)
    Next k
End Function

' The uses as a message names them: "12 transactions, 2 scheduled
' transactions, 1 split line, 6 budget amounts and 1 escrow item"; kinds
' with no use are left out.
Private Function UsageText(ByVal usage As Variant) As String
    Dim parts(0 To 4) As String
    Dim n As Long, k As Long
    Dim result As String

    n = 0
    If usage(0) > 0 Then parts(n) = modFinance.CountText(usage(0), "transaction", "transactions"): n = n + 1
    If usage(1) > 0 Then parts(n) = modFinance.CountText(usage(1), "scheduled transaction", "scheduled transactions"): n = n + 1
    If usage(2) > 0 Then parts(n) = modFinance.CountText(usage(2), "split line", "split lines"): n = n + 1
    If usage(3) > 0 Then parts(n) = modFinance.CountText(usage(3), "budget amount", "budget amounts"): n = n + 1
    If usage(4) > 0 Then parts(n) = modFinance.CountText(usage(4), "escrow item", "escrow items"): n = n + 1

    result = ""
    For k = 0 To n - 1
        If k = 0 Then
            result = parts(k)
        ElseIf k = n - 1 Then
            result = result & " and " & parts(k)
        Else
            result = result & ", " & parts(k)
        End If
    Next k
    UsageText = result
End Function

Private Sub ReassignCategory(oldCategoryID As String, newCategoryID As String)
    ' Moves every use of the old category to the new one: entries,
    ' schedules (the series' category and a waiting one-time category),
    ' split lines, waiting one-time split lines, escrow items, the payee
    ' memory archive, and the live and archived budget amounts. A budget
    ' amount the new category already has for the same month is added to,
    ' never doubled into a second row.
    ReassignInTable modFinance.GetTable(modFinance.TBL_TRANSACTIONS), "CategoryID", oldCategoryID, newCategoryID
    ReassignInTable modFinance.GetTable(modFinance.TBL_SCHEDULED), "CategoryID", oldCategoryID, newCategoryID
    ReassignInTable modFinance.GetTable(modFinance.TBL_SCHEDULED), "NextOnceCategory", oldCategoryID, newCategoryID
    ReassignInTable modFinance.GetTable(modFinance.TBL_SPLIT_TEMPLATES), "CategoryID", oldCategoryID, newCategoryID
    ReassignInTable modFinance.GetTable("tbl_NextOnceSplits"), "CategoryID", oldCategoryID, newCategoryID
    ReassignInTable modFinance.GetTable("tbl_EscrowItems"), "CategoryID", oldCategoryID, newCategoryID
    ReassignInTable modFinance.GetTable(modFinance.TBL_PAYEE_ARCHIVE), "LastCategoryID", oldCategoryID, newCategoryID
    MergeBudgetRows modFinance.GetTable(modFinance.TBL_BUDGET), oldCategoryID, newCategoryID, False
    MergeBudgetRows modFinance.GetTable(modFinance.TBL_BUDGET_ARCHIVE), oldCategoryID, newCategoryID, True
End Sub

' Every row of the table whose column holds oldCategoryID gets
' newCategoryID. The column is read in one block; only the matching cells
' are written.
Private Sub ReassignInTable(tbl As ListObject, ByVal columnName As String, _
                            ByVal oldCategoryID As String, ByVal newCategoryID As String)
    Dim rowNum As Variant
    Dim c As Long
    If tbl Is Nothing Then
        Debug.Print "ReassignInTable: a table was not found; nothing reassigned in it."
        Exit Sub
    End If
    ' A blank ID would move every row with no category
    If Len(oldCategoryID) = 0 Then
        Debug.Print "ReassignInTable: the category has no ID; nothing reassigned."
        Exit Sub
    End If
    c = modFinance.TableColumnNumber(tbl, columnName)
    If c = 0 Then
        Debug.Print "ReassignInTable: " & tbl.Name & " has no column " & columnName & "; nothing reassigned."
        Exit Sub
    End If
    For Each rowNum In modFinance.FindTableRowsWhere(tbl, columnName, oldCategoryID)
        tbl.DataBodyRange.Cells(rowNum, c).Value = newCategoryID
    Next rowNum
End Sub

' The budget rows of the old category move to the new one. Where the new
' category already has a row for the same year and month, the old row's
' amount is added to it and the old row removed, so a month never has two
' rows for one category (the grid shows one, the reports would add both).
' The archive's actual amount is added the same way; the live table's is a
' formula and works itself out.
Private Sub MergeBudgetRows(tbl As ListObject, ByVal oldCategoryID As String, _
                            ByVal newCategoryID As String, ByVal isArchive As Boolean)
    Dim body As Variant
    Dim cCat As Long, cYear As Long, cMonth As Long, cBud As Long, cAct As Long
    Dim targetRow As Object
    Dim doomed() As Boolean
    Dim r As Long, key As String, t As Long
    Dim mergedCount As Long

    If tbl Is Nothing Then
        Debug.Print "MergeBudgetRows: a budget table was not found; nothing reassigned in it."
        Exit Sub
    End If
    If Len(oldCategoryID) = 0 Then
        Debug.Print "MergeBudgetRows: the category has no ID; nothing reassigned."
        Exit Sub
    End If
    body = modFinance.ReadTableBody(tbl)
    If Not IsArray(body) Then Exit Sub

    cCat = modFinance.TableColumnNumber(tbl, "CategoryID")
    cYear = modFinance.TableColumnNumber(tbl, "BudgetYear")
    cMonth = modFinance.TableColumnNumber(tbl, "BudgetMonth")
    cBud = modFinance.TableColumnNumber(tbl, "BudgetAmount")
    cAct = 0
    If isArchive Then cAct = modFinance.TableColumnNumber(tbl, "ActualAmount")
    If cCat = 0 Or cYear = 0 Or cMonth = 0 Or cBud = 0 Then
        Debug.Print "MergeBudgetRows: " & tbl.Name & " lacks a budget column; nothing reassigned."
        Exit Sub
    End If

    ' The new category's rows, by year and month (the first one found)
    Set targetRow = CreateObject("Scripting.Dictionary")
    For r = 1 To UBound(body, 1)
        If modFinance.CellKey(body(r, cCat)) = newCategoryID Then
            key = modFinance.CellKey(body(r, cYear)) & "|" & modFinance.CellKey(body(r, cMonth))
            If Not targetRow.Exists(key) Then targetRow(key) = r
        End If
    Next r

    ReDim doomed(1 To UBound(body, 1))
    mergedCount = 0
    For r = 1 To UBound(body, 1)
        If modFinance.CellKey(body(r, cCat)) = oldCategoryID Then
            key = modFinance.CellKey(body(r, cYear)) & "|" & modFinance.CellKey(body(r, cMonth))
            If targetRow.Exists(key) Then
                t = targetRow(key)
                tbl.DataBodyRange.Cells(t, cBud).Value = modFinance.AsMoney( _
                    CDbl(modFinance.Nz(body(t, cBud), 0)) + CDbl(modFinance.Nz(body(r, cBud), 0)))
                body(t, cBud) = tbl.DataBodyRange.Cells(t, cBud).Value
                If cAct > 0 Then
                    tbl.DataBodyRange.Cells(t, cAct).Value = modFinance.AsMoney( _
                        CDbl(modFinance.Nz(body(t, cAct), 0)) + CDbl(modFinance.Nz(body(r, cAct), 0)))
                    body(t, cAct) = tbl.DataBodyRange.Cells(t, cAct).Value
                End If
                doomed(r) = True
                mergedCount = mergedCount + 1
            Else
                tbl.DataBodyRange.Cells(r, cCat).Value = newCategoryID
                targetRow(key) = r
            End If
        End If
    Next r

    If mergedCount > 0 Then
        Debug.Print "MergeBudgetRows: " & tbl.Name & " - " & mergedCount & _
                    " row(s) added to the new category's row for the same month."
        modFinance.DeleteTableRowsInBlocks tbl, doomed
    End If
End Sub

' ------------------------------------------------------------
' RedrawBudgeting - after a category is created, changed or deleted, the
' Budgeting grid is drawn again from the tables, so it lists the
' categories as they now are and never saves rows for a deleted one. The
' grid on screen is not saved first: leaving Budgeting already saved it,
' and a reassignment has just changed the rows it shows. The redraw
' activates Budgeting; the sheet that was showing is put back with events
' off, so Budgeting's leave handler does not save anything. A display step:
' a failure is reported here and the category work stands.
' ------------------------------------------------------------
Private Sub RedrawBudgeting()
    Dim wsHome As Worksheet
    Dim prevEvents As Boolean
    Dim errNum As Long, errDesc As String

    On Error GoTo RedrawFail
    Set wsHome = ActiveSheet
    prevEvents = Application.EnableEvents
    Application.EnableEvents = False
    modBudget.InvalidateBudgetGridSession
    modBudget.PopulateBudgetGrid
    If Not ActiveSheet Is wsHome Then wsHome.Activate
    Application.EnableEvents = prevEvents
    Exit Sub

RedrawFail:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "RedrawBudgeting error: " & errNum & " - " & errDesc & "; Budgeting is drawn again when its Budget Year is chosen."
    On Error Resume Next
    If Not wsHome Is Nothing Then
        If Not ActiveSheet Is wsHome Then wsHome.Activate
    End If
    Application.EnableEvents = prevEvents
End Sub
