Attribute VB_Name = "modMigration"
Option Explicit

' ============================================================
' modMigration - import all user data from a previous version
' ============================================================
' Entry point: ImportFromPreviousVersion (wire to a button on
' Help & About). Run it in the NEW, freshly downloaded copy.
' ============================================================

' Tables copied, in this order:
Private Const MIGRATE_TABLES As String = _
    "tbl_Accounts,tbl_AcctLoan,tbl_AcctCreditCard,tbl_AcctAsset," & _
    "tbl_Categories,tbl_ScheduledTrans,tbl_SplitTemplates," & _
    "tbl_NextOnceSplits,tbl_Transactions,tbl_Amortization," & _
    "tbl_EscrowItems,tbl_Budget,tbl_BankReconcil,tbl_ImportProfiles," & _
    "tbl_AlertState,tbl_PayeeArchive,tbl_BudgetArchive,tbl_AccountMonthClose"

' Settings values copied when the name exists in BOTH files and
' the target cell holds no formula. The last rollover cutoff is copied
' because the tables copied carry the old file's rollovers, the record
' of the highest IDs issued because the tables carry the old file's IDs,
' and the date the old file was last opened so that a long gap since
' then is still asked about before anything is posted automatically:
Private Const MIGRATE_CONFIGS As String = _
    "Config_AlertARM,Config_AlertBudgetOverspend,Config_AlertCCLimit," & _
    "Config_AlertCCLimitDollars,Config_AlertCashFlow,Config_AlertDebtIncrease," & _
    "Config_AlertHELOCDraw,Config_AlertHELOCDrawDays,Config_AlertHELOCLimit," & _
    "Config_AlertHELOCLimitDollars,Config_AlertInfreqUpcoming," & _
    "Config_AlertInfreqUpcomingDays,Config_AlertIntroRate,Config_AlertIntroRateDays," & _
    "Config_AlertReconOverdue,Config_AlertRollover,Config_AlertSchedDueToday," & _
    "Config_AlertSchedOverdue,Config_AlertStaleAsset,Config_AlertStaleAssetMonths," & _
    "Config_AlertTaxDue,Config_AlertTaxDueDate,Config_BackupEnabled," & _
    "Config_BackupPath,Config_BackupRetention,Config_DateOfBirth,Config_SSDay," & _
    "Config_TwiceMonthlyDay1,Config_TwiceMonthlyDay2,Config_TargetAccount," & _
    "Config_ForecastDays,Config_Strategy," & _
    "Config_FixedMinimum,Config_PercentMinimum,AB_Year," & _
    "Config_LastRolloverCutoff,Config_LastIDs,Config_LastOpenDate,Config_FitZoom"

Public Sub ImportFromPreviousVersion()

    Dim wbOld As Workbook
    Dim prevAutoSec As Long
    Dim summary As String
    Dim skippedColsNote As String
    Dim stepName As String
    Dim errNum As Long
    Dim errDesc As String
    Dim wsLaunch As Worksheet
    Dim wbOpen As Workbook
    Dim tempDir As String, tempPath As String
    Dim oldExt As String, copyErr As String, wbBase As String
    Dim dotAt As Long
    Dim ownUseRows As Object
    Dim failText As String
    On Error GoTo MigrateFail
    summary = ""
    skippedColsNote = ""
    stepName = "starting"

    ' ---- Current-state warning (real rows only; template rows with a
    '      blank primary key are not user data) ----
    Dim curTransRows As Long
    curTransRows = 0
    On Error Resume Next
    curTransRows = CountRealDataRows(modFinance.GetTable(modFinance.TBL_TRANSACTIONS))
    On Error GoTo MigrateFail

    If MsgBox("IMPORT FROM A PREVIOUS VERSION" & vbCrLf & vbCrLf & _
              "This copies ALL data (accounts, transactions, schedules, " & _
              "budgets, categories, settings, history) from an older " & _
              "Summetry file into THIS workbook, REPLACING everything " & _
              "currently here." & vbCrLf & vbCrLf & _
              "This workbook currently holds " & curTransRows & _
              " transaction(s), which will be replaced." & vbCrLf & vbCrLf & _
              "Run this only in a fresh copy of the new version. Continue?", _
              vbYesNo + vbExclamation + vbDefaultButton2, _
              "Import From Previous Version") = vbNo Then Exit Sub

    ' ---- Pick the old file ----
    Dim oldPath As String
    oldPath = ""
    With Application.FileDialog(msoFileDialogFilePicker)
        .Title = "Select your PREVIOUS Summetry file"
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add "Summetry Workbook", "*.xlsm; *.xlsb"
        If .show = 0 Then Exit Sub
        oldPath = .SelectedItems(1)
    End With

    ' This workbook itself? A workbook kept online reports a web
    ' address, so its folder on this PC is compared as well.
    If StrComp(oldPath, ThisWorkbook.FullName, vbTextCompare) = 0 Or _
       StrComp(oldPath, modBackup.LocalFullNameOfWorkbook(ThisWorkbook), vbTextCompare) = 0 Then
        MsgBox "That is this workbook. Pick your OLD file instead.", _
               vbExclamation, "Import From Previous Version"
        Exit Sub
    End If

    ' A file open in this Excel is refused: the import reads the file as
    ' last saved, so changes not yet saved in the open copy would be
    ' left out without a word.
    For Each wbOpen In Application.Workbooks
        If Not wbOpen Is ThisWorkbook Then
            If StrComp(oldPath, wbOpen.FullName, vbTextCompare) = 0 Or _
               StrComp(oldPath, modBackup.LocalFullNameOfWorkbook(wbOpen), vbTextCompare) = 0 Then
                MsgBox "Your old file, " & wbOpen.Name & ", is open in Excel. Close it " & _
                       "(saving any changes you want to keep), then click Import from " & _
                       "Previous Version again.", _
                       vbExclamation, "Import From Previous Version"
                Exit Sub
            End If
        End If
    Next wbOpen

    ' The import reads a temporary copy of the old file. The old file
    ' usually has the same name as this workbook, and Excel cannot open
    ' two workbooks with one name; the copy is named after this
    ' workbook, with "_import_" and a timestamp, in Windows' temporary
    ' folder, and it is deleted when the import ends.
    stepName = "copying the old file"
    copyErr = ""
    tempPath = ""
    tempDir = Environ$("TEMP")
    If Len(tempDir) = 0 Then tempDir = Environ$("TMP")
    oldExt = ""
    dotAt = InStrRev(oldPath, ".")
    If dotAt > InStrRev(oldPath, "\") Then oldExt = LCase$(Mid$(oldPath, dotAt))
    wbBase = ThisWorkbook.Name
    dotAt = InStrRev(wbBase, ".")
    If dotAt > 1 Then wbBase = Left$(wbBase, dotAt - 1)
    If Len(tempDir) = 0 Then
        copyErr = "no temporary folder is set on this PC"
    Else
        tempPath = tempDir & "\" & wbBase & "_import_" & Format$(Now, "yyyymmdd_hhmmss") & oldExt
        On Error Resume Next
        Err.Clear
        FileCopy oldPath, tempPath
        If Err.Number <> 0 Then
            copyErr = Err.description
        Else
            ' The copy of a read-only file is read-only too, and could
            ' not be deleted when the import ends.
            Err.Clear
            SetAttr tempPath, vbNormal
            If Err.Number <> 0 Then Debug.Print "ImportFromPreviousVersion: could not clear the temporary copy's attributes - " & Err.description
        End If
        Err.Clear
        On Error GoTo MigrateFail
    End If
    If Len(copyErr) > 0 Then
        Debug.Print "ImportFromPreviousVersion: the old file could not be copied - " & copyErr
        ' A copy that failed part-way is removed.
        If Len(tempPath) > 0 Then
            If Len(Dir$(tempPath)) > 0 Then
                On Error Resume Next
                Err.Clear
                SetAttr tempPath, vbNormal
                Err.Clear
                Kill tempPath
                If Err.Number <> 0 Then Debug.Print "ImportFromPreviousVersion: a partial temporary copy could not be deleted: " & tempPath
                Err.Clear
                On Error GoTo MigrateFail
            End If
        End If
        tempPath = ""
        MsgBox "The file " & oldPath & " could not be read. If it is open in another " & _
               "window or program, close it and try again. Nothing was imported.", _
               vbExclamation, "Import From Previous Version"
        Exit Sub
    End If

    ' Remember the sheet the user launched from so the workbook lands
    ' back on it at the end.
    On Error Resume Next
    Set wsLaunch = ActiveSheet
    On Error GoTo MigrateFail

    ' ---- Open the old copy: macros force-disabled, read-only ----
    stepName = "opening the old file"
    prevAutoSec = Application.AutomationSecurity
    Application.AutomationSecurity = msoAutomationSecurityForceDisable

    modFinance.BeginBatch

    Set wbOld = Application.Workbooks.Open( _
        fileName:=tempPath, UpdateLinks:=0, ReadOnly:=True, AddToMru:=False)

    ' ---- Sanity: is it a Summetry file? ----
    stepName = "validating the old file"
    If FindTableInWorkbook(wbOld, modFinance.TBL_TRANSACTIONS) Is Nothing _
       Or FindTableInWorkbook(wbOld, modFinance.TBL_ACCOUNTS) Is Nothing Then
        MsgBox "The selected file does not look like a Summetry workbook " & _
               "(required tables were not found). Nothing was imported.", _
               vbExclamation, "Import From Previous Version"
        GoTo CleanClose
    End If

    ' ---- Version note / newer-than-me guard ----
    Dim oldVer As String
    oldVer = "(unversioned)"
    On Error Resume Next
    oldVer = CStr(wbOld.names("Config_AppVersion").RefersToRange.Cells(1, 1).Value)
    On Error GoTo MigrateFail
    If StrComp(oldVer, modFinance.APP_VERSION, vbTextCompare) > 0 Then
        If MsgBox("The selected file reports version " & oldVer & _
                  ", which is NEWER than this workbook (" & _
                  modFinance.APP_VERSION & "). Importing newer data into an " & _
                  "older version is not supported and may lose fields." & _
                  vbCrLf & vbCrLf & "Continue anyway?", _
                  vbYesNo + vbExclamation + vbDefaultButton2, _
                  "Version Mismatch") = vbNo Then GoTo CleanClose
    End If

    ' ---- Copy each table ----
    Dim tblNames() As String
    tblNames = Split(MIGRATE_TABLES, ",")

    Dim t As Long
    For t = LBound(tblNames) To UBound(tblNames)
        Dim tName As String
        tName = Trim$(tblNames(t))
        stepName = "copying " & tName
        Debug.Print "Migration: " & stepName

        Dim tblOld As ListObject, tblNew As ListObject
        Set tblOld = FindTableInWorkbook(wbOld, tName)
        Set tblNew = modFinance.GetTable(tName)

        If tblNew Is Nothing Then
            Debug.Print "Migration: table missing in NEW file, skipped: " & tName
            summary = summary & tName & ": missing here - skipped" & vbCrLf
        ElseIf tblOld Is Nothing Then
            Debug.Print "Migration: table missing in OLD file, skipped: " & tName
            summary = summary & tName & ": not in old file - skipped" & vbCrLf
        Else
            Dim copiedRows As Long
            ' The categories this workbook posts to by itself are noted
            ' before the old file's list replaces this one's, and any of
            ' them the old file's list lacks is put back after it
            If StrComp(tName, modFinance.TBL_CATEGORIES, vbTextCompare) = 0 Then
                Set ownUseRows = OwnUseCategoryRows(tblNew)
            End If
            copiedRows = CopyOneTable(tblOld, tblNew, skippedColsNote)
            summary = summary & tName & ": " & copiedRows & " row(s)" & vbCrLf
            If StrComp(tName, modFinance.TBL_CATEGORIES, vbTextCompare) = 0 Then
                PutBackOwnUseCategories tblNew, ownUseRows
            End If
        End If
    Next t

    ' ---- Copy Settings values ----
    stepName = "copying settings values"
    Dim cfgNames() As String
    cfgNames = Split(MIGRATE_CONFIGS, ",")
    Dim copiedCfg As Long
    copiedCfg = 0
    Dim k As Long
    For k = LBound(cfgNames) To UBound(cfgNames)
        If CopyOneConfig(wbOld, Trim$(cfgNames(k))) Then copiedCfg = copiedCfg + 1
    Next k
    summary = summary & "Settings values copied: " & copiedCfg & vbCrLf

    ' ---- Rebuild the Budgeting grid from the imported data ----
    ' Budgeting's Worksheet_Deactivate auto-save (SaveBudgetToTable)
    ' trusts the VISIBLE grid: for every existing row of the
    ' displayed year it overwrites tbl_Budget[BudgetAmount] with
    ' the grid value ("zero erases prior"). Left stale, a single
    ' visit to Budgeting after this import would zero every
    ' imported amount. Rebuilding here makes any later auto-save
    ' idempotent.
    ' The redraw must not first save the grid it is about to replace: if
    ' the Budget Year was changed before the import, the grid on screen is
    ' this file's empty grid for that year, and saving it would zero the
    ' imported rows.  The session flag is cleared, as the builds and the
    ' rollover clear it before their redraws.
    stepName = "rebuilding the Budgeting grid"
    On Error Resume Next
    Err.Clear
    modBudget.InvalidateBudgetGridSession
    modBudget.PopulateBudgetGrid
    If Err.Number <> 0 Then
        Debug.Print "Migration: PopulateBudgetGrid failed - " & Err.description
        Err.Clear
    End If
    On Error GoTo MigrateFail
    summary = summary & "Budgeting grid rebuilt." & vbCrLf

    ' PopulateBudgetGrid's scroll-reset activates Budgeting.
    ' Reclaim the launch sheet NOW, while events are still off,
    ' so Budgeting's Deactivate auto-save cannot fire during the
    ' import.
    On Error Resume Next
    If Not wsLaunch Is Nothing Then
        If Not ActiveSheet Is wsLaunch Then wsLaunch.Activate
    End If
    On Error GoTo MigrateFail

CleanClose:
    stepName = "finalizing (closing old file / recalculating)"
    On Error Resume Next
    wbOld.Close SaveChanges:=False
    Set wbOld = Nothing
    Application.AutomationSecurity = prevAutoSec
    If Len(tempPath) > 0 Then
        Err.Clear
        Kill tempPath
        If Err.Number <> 0 Then Debug.Print "ImportFromPreviousVersion: the temporary copy could not be deleted: " & tempPath
        Err.Clear
        tempPath = ""
    End If
    On Error GoTo MigrateFail

    modFinance.EndBatch True

    ' Land back on the launch sheet (backstop; typically already there).
    On Error Resume Next
    If Not wsLaunch Is Nothing Then
        If Not ActiveSheet Is wsLaunch Then wsLaunch.Activate
    End If
    On Error GoTo MigrateFail

    If Len(summary) > 0 Then
        MsgBox "Import complete (from " & oldVer & ")." & vbCrLf & vbCrLf & _
               summary & _
               IIf(Len(skippedColsNote) > 0, vbCrLf & "Columns not in the old file " & _
                   "(left blank): " & skippedColsNote & vbCrLf, "") & vbCrLf & _
               "Not copied by design: debt projections and the cash flow " & _
               "forecast (rebuilt automatically) and Help text (this " & _
               "version's help is newer)." & vbCrLf & vbCrLf & _
               "Next: save this workbook, then close and reopen it so every " & _
               "view, forecast, and report rebuilds. Afterwards, spot-check " & _
               "a few accounts and recent transactions against your old file.", _
               vbInformation, "Import From Previous Version"
    End If
    Exit Sub

MigrateFail:
    ' Capture the error BEFORE arming Resume Next (which clears Err)
    errNum = Err.Number
    errDesc = Err.description
    On Error Resume Next
    If Not wbOld Is Nothing Then wbOld.Close SaveChanges:=False
    If prevAutoSec <> 0 Then Application.AutomationSecurity = prevAutoSec
    If Len(tempPath) > 0 Then
        Err.Clear
        Kill tempPath
        If Err.Number <> 0 Then Debug.Print "ImportFromPreviousVersion: the temporary copy could not be deleted: " & tempPath
        Err.Clear
    End If
    modFinance.ResetBatchState
    Debug.Print "ImportFromPreviousVersion error at [" & stepName & "]: " & _
                errNum & " - " & errDesc
    If stepName = "starting" Or stepName = "copying the old file" Then
        ' Stopped before the old file was opened: nothing was imported.
        MsgBox "The import stopped because of an unexpected error while " & _
               stepName & ":" & vbCrLf & vbCrLf & _
               "Error " & errNum & ": " & errDesc & vbCrLf & vbCrLf & _
               "Nothing was imported. Please try again.", _
               vbCritical, "Import From Previous Version"
    Else
        ' Stopped after the copying began: this workbook is partly filled.
        ' While AutoSave is on, Excel has saved it that way, so closing
        ' without saving undoes nothing.
        failText = "This workbook, the one you are importing into, now holds only part " & _
                   "of your old file's data, so it should not be used. "
        If modFinance.AutoSaveIsOn() Then
            failText = failText & "AutoSave is on, so Excel has already saved it that way; " & _
                       "closing it without saving will not undo that. Your old file was " & _
                       "not changed." & vbCrLf & vbCrLf & _
                       "Close this workbook and do not use it again. "
        Else
            failText = failText & "Your old file was not changed." & vbCrLf & vbCrLf & _
                       "Close this workbook without saving (answer No when asked to save). "
        End If
        failText = failText & "Then start over with a fresh copy of the workbook you " & _
                   "downloaded: extract it from the ZIP again, open it and click Import " & _
                   "from Previous Version."
        MsgBox "The import stopped because of an unexpected error while " & _
               stepName & ":" & vbCrLf & vbCrLf & _
               "Error " & errNum & ": " & errDesc & vbCrLf & vbCrLf & failText, _
               vbCritical, "Import From Previous Version"
    End If
End Sub

' ------------------------------------------------------------
' OwnUseCategoryRows - this workbook's own rows of the category
' table for the categories the workbook posts to by itself (the
' list is modFinance.AutoCategoryUse), read before the import
' replaces the table: CategoryID -> the row's values in the
' table's column order. An empty collection when there are none.
' ------------------------------------------------------------
Private Function OwnUseCategoryRows(tbl As ListObject) As Object
    Dim found As Object
    Dim body As Variant
    Dim rowVals() As Variant
    Dim r As Long, c As Long, colID As Long
    Dim catID As String

    Set found = CreateObject("Scripting.Dictionary")
    found.CompareMode = vbTextCompare
    Set OwnUseCategoryRows = found
    If tbl Is Nothing Then Exit Function

    colID = modFinance.TableColumnNumber(tbl, "CategoryID")
    If colID = 0 Then
        Debug.Print "OwnUseCategoryRows: " & tbl.Name & " has no CategoryID column; nothing noted."
        Exit Function
    End If
    body = modFinance.ReadTableBody(tbl)
    If Not IsArray(body) Then Exit Function

    For r = 1 To UBound(body, 1)
        catID = Trim$(modFinance.CellKey(body(r, colID)))
        If Len(catID) > 0 Then
            If modFinance.AutoCategoryUse(catID) <> "" Then
                ReDim rowVals(1 To UBound(body, 2))
                For c = 1 To UBound(body, 2)
                    rowVals(c) = body(r, c)
                Next c
                found(catID) = rowVals
            End If
        End If
    Next r
End Function

' ------------------------------------------------------------
' PutBackOwnUseCategories - after the old file's category list has
' replaced this workbook's: each category the workbook posts to by
' itself that the old list lacks gets this workbook's own row back
' (keptRows, from OwnUseCategoryRows), so a later version's new
' one survives an import from a file made before it (a later
' version gives such a category an ID no user's file can already
' hold: a file that has a category of its own under that ID keeps
' its own). Nothing else of this workbook's list is kept: a
' category the user deleted in the old file stays deleted. Each
' row put back is named in the Immediate window.
' ------------------------------------------------------------
Private Sub PutBackOwnUseCategories(tbl As ListObject, keptRows As Object)
    Dim present As Object
    Dim nowIDs As Variant, catIDs As Variant, rowVals As Variant
    Dim k As Long, r As Long, c As Long, colName As Long
    Dim target As Range
    Dim catName As String
    Dim firstRowBlank As Boolean

    If tbl Is Nothing Then Exit Sub
    If keptRows Is Nothing Then Exit Sub
    If keptRows.count = 0 Then Exit Sub

    Set present = CreateObject("Scripting.Dictionary")
    present.CompareMode = vbTextCompare
    nowIDs = modFinance.ReadTableColumn(tbl, "CategoryID")
    If IsArray(nowIDs) Then
        For r = 1 To UBound(nowIDs, 1)
            present(Trim$(modFinance.CellKey(nowIDs(r, 1)))) = True
        Next r
    End If
    colName = modFinance.TableColumnNumber(tbl, "Category")

    catIDs = keptRows.keys
    For k = LBound(catIDs) To UBound(catIDs)
        If Not present.Exists(CStr(catIDs(k))) Then
            rowVals = keptRows(catIDs(k))
            ' An emptied table may keep one blank row: it is filled first
            firstRowBlank = False
            If tbl.ListRows.count = 1 Then
                If Len(Trim$(modFinance.CellKey(tbl.ListRows(1).Range.Cells(1, 1).Value))) = 0 Then
                    firstRowBlank = True
                End If
            End If
            If firstRowBlank Then
                Set target = tbl.ListRows(1).Range
            Else
                Set target = tbl.ListRows.Add.Range
            End If
            For c = 1 To UBound(rowVals)
                If Not target.Cells(1, c).HasFormula Then
                    ' Text that reads as a number or a date stays text
                    If VarType(rowVals(c)) = vbString Then
                        If IsNumeric(rowVals(c)) Then
                            target.Cells(1, c).NumberFormat = "@"
                        ElseIf IsDate(rowVals(c)) Then
                            target.Cells(1, c).NumberFormat = "@"
                        End If
                    End If
                    target.Cells(1, c).Value = rowVals(c)
                End If
            Next c
            catName = CStr(catIDs(k))
            If colName > 0 Then catName = CStr(modFinance.Nz(rowVals(colName), catName))
            Debug.Print "Migration: the old file has no category " & CStr(catIDs(k)) & _
                        "; this workbook's own row for it (" & catName & ") was put back."
        End If
    Next k
End Sub

' ------------------------------------------------------------
' CountRealDataRows - rows whose first (key) column is non-blank.
' Template rows (blank primary key) are excluded.
' ------------------------------------------------------------
Private Function CountRealDataRows(tbl As ListObject) As Long
    CountRealDataRows = 0
    If tbl Is Nothing Then Exit Function
    If tbl.ListRows.count = 0 Then Exit Function

    Dim keyArr As Variant
    keyArr = tbl.ListColumns(1).DataBodyRange.Value

    If Not IsArray(keyArr) Then
        If Len(Trim$(CStr(modFinance.Nz(keyArr, "")))) > 0 Then CountRealDataRows = 1
        Exit Function
    End If

    Dim r As Long
    For r = 1 To UBound(keyArr, 1)
        If Len(Trim$(CStr(modFinance.Nz(keyArr(r, 1), "")))) > 0 Then
            CountRealDataRows = CountRealDataRows + 1
        End If
    Next r
End Function

' ------------------------------------------------------------
' CopyOneTable - clears the target to template state, then bulk
' copies the old table's REAL rows (blank-PK template rows are
' filtered out), mapping columns by header name. Returns the
' number of rows copied.
' Classification: a column is treated as CALCULATED only when
' the template row holds a formula AND the old file's same-named
' column is missing or is itself entirely formulas. A stray
' formula in the template of a value column is therefore
' overridden: the old VALUES are copied and the stray template
' formula is cleared.
' ------------------------------------------------------------
Private Function CopyOneTable(tblOld As ListObject, _
                              tblNew As ListObject, _
                              ByRef skippedColsNote As String) As Long

    CopyOneTable = 0

    Dim newCols As Long
    newCols = tblNew.ListColumns.count

    ' ---- Map new column name -> old column index (ALL columns) ----
    Dim oldColFor() As Long
    ReDim oldColFor(1 To newCols)
    Dim c As Long, oc As Long
    For c = 1 To newCols
        oldColFor(c) = 0
        For oc = 1 To tblOld.ListColumns.count
            If StrComp(tblOld.ListColumns(oc).Name, _
                       tblNew.ListColumns(c).Name, vbTextCompare) = 0 Then
                oldColFor(c) = oc
                Exit For
            End If
        Next oc
    Next c

    ' ---- Capture NEW schema: template formulas + text formats ----
    Dim tmplFormula() As String
    Dim colIsText() As Boolean
    ReDim tmplFormula(1 To newCols)
    ReDim colIsText(1 To newCols)
    If tblNew.ListRows.count > 0 Then
        For c = 1 To newCols
            If tblNew.ListRows(1).Range.Cells(1, c).HasFormula Then
                On Error Resume Next
                tmplFormula(c) = tblNew.ListRows(1).Range.Cells(1, c).Formula2R1C1
                If Len(tmplFormula(c)) = 0 Then tmplFormula(c) = tblNew.ListRows(1).Range.Cells(1, c).FormulaR1C1
                On Error GoTo 0
            End If
            colIsText(c) = (tblNew.ListRows(1).Range.Cells(1, c).NumberFormat = "@")
        Next c
    End If

    ' ---- Authoritative classification against the OLD data ----
    Dim isFormulaCol() As Boolean
    ReDim isFormulaCol(1 To newCols)
    Dim oldRowCount As Long
    oldRowCount = tblOld.ListRows.count

    For c = 1 To newCols
        isFormulaCol(c) = False
        If Len(tmplFormula(c)) > 0 Then
            If oldColFor(c) = 0 Or oldRowCount = 0 Then
                ' No old data to contradict the template - trust it
                isFormulaCol(c) = True
            Else
                Dim oldAllFormula As Variant
                oldAllFormula = tblOld.ListColumns(oldColFor(c)).DataBodyRange.HasFormula
                If Not IsNull(oldAllFormula) Then
                    If oldAllFormula = True Then isFormulaCol(c) = True
                End If
                If Not isFormulaCol(c) Then
                    Debug.Print "Migration: " & tblNew.Name & "." & _
                                tblNew.ListColumns(c).Name & _
                                " template holds a formula but the old column " & _
                                "holds values - copying VALUES (stray template " & _
                                "formula cleared)"
                End If
            End If
        End If
    Next c

    ' ---- Note new columns that have no old source ----
    For c = 1 To newCols
        If Not isFormulaCol(c) And oldColFor(c) = 0 Then
            If InStr(1, skippedColsNote, tblNew.Name & "." & tblNew.ListColumns(c).Name, vbTextCompare) = 0 Then
                skippedColsNote = skippedColsNote & tblNew.Name & "." & _
                                  tblNew.ListColumns(c).Name & " "
            End If
            Debug.Print "Migration: no old source for " & tblNew.Name & _
                        "." & tblNew.ListColumns(c).Name
        End If
    Next c

    ' ---- Read the OLD table once; find its real (non-template) rows ----
    Dim oldArr As Variant
    Dim realIdx() As Long
    Dim realCount As Long
    realCount = 0

    If oldRowCount > 0 Then
        oldArr = tblOld.DataBodyRange.Value
        If oldRowCount = 1 And tblOld.ListColumns.count = 1 Then
            ' 1x1 DataBodyRange returns a scalar; normalize
            Dim scalarVal As Variant
            scalarVal = oldArr
            ReDim oldArr(1 To 1, 1 To 1)
            oldArr(1, 1) = scalarVal
        End If
        ReDim realIdx(1 To oldRowCount)
        Dim r As Long
        For r = 1 To oldRowCount
            If Len(Trim$(CStr(modFinance.Nz(oldArr(r, 1), "")))) > 0 Then
                realCount = realCount + 1
                realIdx(realCount) = r
            End If
        Next r
    End If

    ' ---- Clear target to template state ----
    Dim hasTemplate As Boolean
    hasTemplate = ClearTableKeepTemplate(tblNew)

    ' Clear any stray formula from the template row of a column
    ' that classification decided is a VALUE column.
    If hasTemplate Then
        For c = 1 To newCols
            If Len(tmplFormula(c)) > 0 And Not isFormulaCol(c) Then
                On Error Resume Next
                tblNew.ListRows(1).Range.Cells(1, c).ClearContents
                On Error GoTo 0
            End If
        Next c
    End If

    If realCount = 0 Then Exit Function

    ' ---- Resize the target in one shot ----
    Dim startDataRow As Long          ' first table data row for real rows
    Dim totalDataRows As Long
    If hasTemplate Then
        startDataRow = 2
        totalDataRows = realCount + 1
    Else
        startDataRow = 1
        totalDataRows = realCount
    End If

    ' An empty ListObject's Range already spans header + insert row,
    ' so resizing it to header + one data row is a NO-OP and leaves
    ' DataBodyRange = Nothing (error 91 downstream). Materialize the
    ' first data row before resizing.
    If tblNew.ListRows.count = 0 Then tblNew.ListRows.Add

    Dim wsNew As Worksheet
    Set wsNew = tblNew.Range.Worksheet
    tblNew.Resize wsNew.Range(tblNew.Range.Cells(1, 1), _
                              tblNew.Range.Cells(1, 1).Offset(totalDataRows, newCols - 1))

    ' ---- Build the value block in memory ----
    Dim outArr() As Variant
    ReDim outArr(1 To realCount, 1 To newCols)
    Dim i As Long
    For i = 1 To realCount
        For c = 1 To newCols
            If (Not isFormulaCol(c)) And oldColFor(c) > 0 Then
                outArr(i, c) = oldArr(realIdx(i), oldColFor(c))
            Else
                outArr(i, c) = Empty
            End If
        Next c
    Next i

    ' ---- Target block; apply "@" formats BEFORE values ----
    Dim targetBlock As Range
    Set targetBlock = tblNew.DataBodyRange.Rows(startDataRow).Resize(realCount, newCols)

    For c = 1 To newCols
        If colIsText(c) And Not isFormulaCol(c) Then
            targetBlock.Columns(c).NumberFormat = "@"
        End If
    Next c

    targetBlock.Value = outArr

    ' ---- Re-fill calculated columns over the whole data body ----
    For c = 1 To newCols
        If isFormulaCol(c) Then
            On Error Resume Next
            tblNew.ListColumns(c).DataBodyRange.Formula2R1C1 = tmplFormula(c)
            On Error GoTo 0
        End If
    Next c

    CopyOneTable = realCount
End Function

' ------------------------------------------------------------
' FindTableInWorkbook - locate a ListObject by name anywhere in
' the given workbook.
' ------------------------------------------------------------
Private Function FindTableInWorkbook(wb As Workbook, ByVal tableName As String) As ListObject
    Dim ws As Worksheet
    Dim lo As ListObject
    For Each ws In wb.Worksheets
        On Error Resume Next
        Set lo = ws.ListObjects(tableName)
        On Error GoTo 0
        If Not lo Is Nothing Then
            Set FindTableInWorkbook = lo
            Exit Function
        End If
    Next ws
End Function

' ------------------------------------------------------------
' CopyOneConfig - copies one named value old -> new when the
' name exists in BOTH files and the target is not a formula.
' Unprotect-aware. Returns True when copied.
' ------------------------------------------------------------
Private Function CopyOneConfig(wbOld As Workbook, ByVal rangeName As String) As Boolean
    CopyOneConfig = False

    Dim rngOld As Range, rngNew As Range
    On Error Resume Next
    Set rngOld = wbOld.names(rangeName).RefersToRange
    Set rngNew = ThisWorkbook.names(rangeName).RefersToRange
    On Error GoTo 0

    If rngOld Is Nothing Then
        Debug.Print "Migration config: not in old file, skipped: " & rangeName
        Exit Function
    End If
    If rngNew Is Nothing Then
        Debug.Print "Migration config: not in this file, skipped: " & rangeName
        Exit Function
    End If
    If rngNew.Cells(1, 1).HasFormula Then
        Debug.Print "Migration config: target is a formula, skipped: " & rangeName
        Exit Function
    End If

    modFinance.UnprotectSheet rngNew.Worksheet
    On Error Resume Next
    Err.Clear
    If rngNew.MergeCells Then
        rngNew.MergeArea.Cells(1, 1).Value = rngOld.Cells(1, 1).Value
    Else
        rngNew.Cells(1, 1).Value = rngOld.Cells(1, 1).Value
    End If
    CopyOneConfig = (Err.Number = 0)
    If Err.Number <> 0 Then
        Debug.Print "Migration config: write failed for " & rangeName & " - " & Err.description
        Err.Clear
    End If
    On Error GoTo 0
    modFinance.ReprotectSheet rngNew.Worksheet
End Function
