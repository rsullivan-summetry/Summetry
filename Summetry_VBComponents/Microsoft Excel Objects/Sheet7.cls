VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Sheet7"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
'============================================================
' Import Bank Records (Sheet Event Handlers)
'============================================================
Option Explicit

Private Sub Worksheet_Activate()
    ' The list, the Selected Row Editor and the mapping card are set to match
    ' what the sheet holds. The screen is held while they change and left as
    ' it was found, so the sheet is drawn once, and a navigation button that
    ' is holding the screen until the sheet is ready keeps holding it.
    Dim errNum As Long, errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean
    Dim wasProtected As Boolean, prevScreen As Boolean

    On Error GoTo ActivateFail
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents
    prevScreen = Application.ScreenUpdating
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    wasProtected = Me.ProtectContents
    If wasProtected Then modFinance.UnprotectSheet Me
    modImport.RefreshResultsSectionVisibility
    ' The mapping card and the Account in File row follow the chosen file's
    ' format, so rows left showing without a file are hidden on entry.
    modImport.UpdateMappingSectionVisibility
    If wasProtected Then modFinance.ReprotectSheet Me
    Application.EnableEvents = entryEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ActivateFail:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "Import Bank Records activate", errNum, errDesc, entryDepth, entryEvents, Me
End Sub

Private Sub Worksheet_Change(ByVal target As Range)
    Dim errNum As Long, errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean

    On Error GoTo ChangeFail
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents

    Dim rgFormat As Range, rgFilePath As Range, rgAccount As Range
    Dim rgFlipSign As Range, rgMappingCells As Range, rgGridData As Range
    Dim rgIPEType As Range, rgAccountInFile As Range, rgIPEPayee As Range
    Dim mappingNames As Variant, nameItem As Variant, rgOne As Range
    On Error Resume Next
    Set rgFormat = Me.Range("Import_Format")
    Set rgFilePath = Me.Range("Import_FilePath")
    Set rgAccount = Me.Range("Import_Account")
    Set rgFlipSign = Me.Range("Import_FlipSign")
    Set rgGridData = Me.Range("IP_GridData")
    Set rgIPEType = Me.Range("IPE_Type")
    Set rgIPEPayee = Me.Range("IPE_Payee")
    Set rgAccountInFile = Me.Range("Import_AccountInFile")
    ' Every mapping-card cell whose change reloads the file; a cell the
    ' sheet does not carry is left out rather than losing the others.
    mappingNames = Array("Import_MapDate", "Import_MapAmount", "Import_MapDebit", _
                         "Import_MapCredit", "Import_MapPayee", "Import_MapCheckNum", _
                         "Import_MapRefID", "Import_DecimalMark", "Import_DateOrder")
    Set rgMappingCells = Nothing
    For Each nameItem In mappingNames
        Set rgOne = Nothing
        Set rgOne = Me.Range(CStr(nameItem))
        If Not rgOne Is Nothing Then
            If rgMappingCells Is Nothing Then
                Set rgMappingCells = rgOne
            Else
                Set rgMappingCells = Application.Union(rgMappingCells, rgOne)
            End If
        End If
    Next nameItem
    On Error GoTo ChangeFail

    Dim canReload As Boolean
    canReload = (Trim(CStr(modFinance.Nz(Me.Range("Import_Account").Value, ""))) <> "") _
            And (Trim(CStr(modFinance.Nz(Me.Range("Import_FilePath").Value, ""))) <> "")

    ' --- Import_Format change ----------------------------------------------
    If Not rgFormat Is Nothing Then
        If Not Intersect(target, rgFormat) Is Nothing Then
            Application.EnableEvents = False
            modImport.UpdateMappingSectionVisibility
            Application.EnableEvents = entryEvents
            Exit Sub
        End If
    End If

    ' --- Import_Account change ---------------------------------------------
    ' Every change unchecks Flip Signs (NoteAccountChanged).
    ' Empty  -> ClearImportResults (results cleared; FilePath/mapping kept).
    ' Filled -> ClearImportResults + OnFilePathChangedFromEvent (which,
    '           for a CSV file, applies the new Account's saved mapping);
    '           LoadImportFile if canReload.
    ' The results, the mapping card and the list change inside one batch,
    ' so the sheet is drawn once, when they are done.
    If Not rgAccount Is Nothing Then
        If Not Intersect(target, rgAccount) Is Nothing Then
            modFinance.BeginBatch
            Application.EnableEvents = False
            modImport.NoteAccountChanged
            If Trim(CStr(modFinance.Nz(Me.Range("Import_Account").Value, ""))) = "" Then
                modImport.ClearImportResults
            Else
                modImport.ClearImportResults
                modImport.OnFilePathChangedFromEvent
                If canReload Then modImport.LoadImportFile
            End If
            modFinance.EndBatch
            Application.EnableEvents = entryEvents
            Exit Sub
        End If
    End If

    ' --- Import_FilePath change --------------------------------------------
    ' Empty  -> OnFilePathCleared (results, mapping and Import_Format
    '           cleared together; Account and FlipSign kept).
    ' Filled -> OnFilePathChangedFromEvent (the mapping card reset, and a
    '           CSV file's saved mapping applied);
    '           LoadImportFile if canReload.  LoadImportFile internally
    '           clears the grid before populating, so no separate
    '           ClearImportResults call is needed here.
    ' As for the Account, everything changes inside one batch and the sheet
    ' is drawn once.
    If Not rgFilePath Is Nothing Then
        If Not Intersect(target, rgFilePath) Is Nothing Then
            modFinance.BeginBatch
            Application.EnableEvents = False
            If Trim(CStr(modFinance.Nz(Me.Range("Import_FilePath").Value, ""))) = "" Then
                modImport.OnFilePathCleared
            Else
                modImport.OnFilePathChangedFromEvent
                If canReload Then modImport.LoadImportFile
            End If
            modFinance.EndBatch
            Application.EnableEvents = entryEvents
            Exit Sub
        End If
    End If

    ' --- Mapping cell change (a column, Decimal Mark or Date Order) --------
    If Not rgMappingCells Is Nothing Then
        If Not Intersect(target, rgMappingCells) Is Nothing Then
            If canReload Then
                Application.EnableEvents = False
                modImport.LoadImportFile
                Application.EnableEvents = entryEvents
            End If
            Exit Sub
        End If
    End If

    ' --- Import_FlipSign change --------------------------------------------
    If Not rgFlipSign Is Nothing Then
        If Not Intersect(target, rgFlipSign) Is Nothing Then
            If canReload Then
                Application.EnableEvents = False
                modImport.LoadImportFile
                Application.EnableEvents = entryEvents
            End If
            Exit Sub
        End If
    End If

    ' --- Account in File change (OFX/QFX: another of the file's accounts) --
    If Not rgAccountInFile Is Nothing Then
        If Not Intersect(target, rgAccountInFile) Is Nothing Then
            If canReload Then
                Application.EnableEvents = False
                modImport.LoadImportFile
                Application.EnableEvents = entryEvents
            End If
            Exit Sub
        End If
    End If

    ' --- IPE_Type change ---------------------------------------------------
    If Not rgIPEType Is Nothing Then
        If Not Intersect(target, rgIPEType) Is Nothing Then
            Application.EnableEvents = False
            modImport.ToggleIPEType
            Application.EnableEvents = entryEvents
            Exit Sub
        End If
    End If

    ' --- IPE_Payee change (payee memory fills an empty Category) -----------
    If Not rgIPEPayee Is Nothing Then
        If Not Intersect(target, rgIPEPayee) Is Nothing Then
            Application.EnableEvents = False
            modImport.OnIPEPayeeChanged
            Application.EnableEvents = entryEvents
            Exit Sub
        End If
    End If

    ' --- IP_GridData change (Match Found toggle) ---------------------------
    ' A Delete or paste over the Match Found boxes (the grid's first
    ' column) is undone.
    If Not rgGridData Is Nothing Then
        Dim isect As Range, matchCells As Range
        Set isect = Intersect(target, rgGridData)
        If Not isect Is Nothing Then
            Application.EnableEvents = False
            Set matchCells = Intersect(isect, rgGridData.Columns(1))
            If Not matchCells Is Nothing Then
                If modFinance.BoxEditUndone(matchCells) Then
                    Application.EnableEvents = entryEvents
                    Exit Sub
                End If
            End If

            Dim seen As Object
            Set seen = CreateObject("Scripting.Dictionary")

            Dim cell As Range
            For Each cell In isect.Cells
                If Not seen.Exists(CStr(cell.row)) Then
                    seen.Add CStr(cell.row), True
                    modImport.UpdateRowStatus cell.row
                End If
            Next cell

            modImport.RecalcBalanceImpact
            ' The status line counts the rows again.
            modImport.RefreshGridStatus

            Application.EnableEvents = entryEvents
            Exit Sub
        End If
    End If

    Exit Sub

ChangeFail:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "Import Bank Records change", errNum, errDesc, entryDepth, entryEvents, Me
End Sub

Private Sub Worksheet_BeforeDoubleClick(ByVal target As Range, Cancel As Boolean)
    Cancel = modImport.HandleGridDoubleClick(target)
End Sub
