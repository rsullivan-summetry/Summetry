VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Sheet9"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
' ============================================================
' Budgeting Worksheet Events
' ============================================================
' - Worksheet_Activate: re-enable deferred calculation
' - PopulateBudgetGrid (rebuild)
' - Worksheet_Deactivate: auto-save budget to tbl_Budget
' ============================================================

Option Explicit

Private Sub Worksheet_Activate()
    ' Re-enable calculation if deferred at startup. The screen is left
    ' as it was found, so a navigation button that is holding it until
    ' the sheet is ready keeps holding it.
    Dim errNum As Long, errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean

    On Error GoTo ActivateFail
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents
    Dim prevScreen As Boolean
    If Not Me.EnableCalculation Then
        prevScreen = Application.ScreenUpdating
        Application.ScreenUpdating = False
        Me.EnableCalculation = True
        Me.Calculate
        Application.ScreenUpdating = prevScreen
    End If
    Exit Sub

ActivateFail:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "Budgeting activate", errNum, errDesc, entryDepth, entryEvents, Me
End Sub

Private Sub Worksheet_Change(ByVal target As Range)
    Dim errNum As Long, errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean

    On Error GoTo ChangeFail
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents

    Dim triggerRebuild As Boolean
    triggerRebuild = False

    On Error Resume Next

    ' Year change -> full rebuild
    If Not Intersect(target, Range("AB_Year")) Is Nothing Then
        triggerRebuild = True
    End If

    On Error GoTo ChangeFail

    If triggerRebuild Then
        Dim budgetYear As Long

        On Error Resume Next
        budgetYear = CLng(Range("AB_Year").Value)
        On Error GoTo ChangeFail

        If modBudget.BudgetYearAllowed(budgetYear) Then
            Application.EnableEvents = False
            ' The grid on screen is saved under its own year first, as
            ' leaving the sheet would save it
            modBudget.SaveGridBeforeYearChange
            modBudget.PopulateBudgetGrid
            Application.EnableEvents = entryEvents
        Else
            ' A cleared Budget Year: the year the grid shows is put back,
            ' so the grid and the year above it agree.
            Application.EnableEvents = False
            modBudget.RestoreBudgetYear
            Application.EnableEvents = entryEvents
        End If
    End If
    Exit Sub

ChangeFail:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "Budgeting change", errNum, errDesc, entryDepth, entryEvents, Me
End Sub

Private Sub Worksheet_Deactivate()
    ' Leaving the sheet saves the grid (zero erases prior). The save itself
    ' refuses a grid that is not completely drawn for the Budget Year.
    Dim errNum As Long, errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean

    On Error GoTo DeactivateFail
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents

    Dim dataStart As Range
    Set dataStart = modFinance.NamedRangeOrNothing("AB_DataStart")
    If dataStart Is Nothing Then
        Debug.Print "Budgeting deactivate: AB_DataStart is missing; nothing saved."
        Exit Sub
    End If
    If modFinance.CellKey(dataStart.Cells(1, 1).Value) = "" Then Exit Sub

    Application.StatusBar = "Saving budget..."
    modBudget.SaveBudgetToTable
    Application.StatusBar = False
    Exit Sub

DeactivateFail:
    errNum = Err.Number
    errDesc = Err.description
    Application.StatusBar = False
    modFinance.RecoverFromError "Budgeting deactivate", errNum, errDesc, entryDepth, entryEvents, Me
End Sub
