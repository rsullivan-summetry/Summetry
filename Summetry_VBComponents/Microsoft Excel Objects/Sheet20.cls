VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Sheet20"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Option Explicit

Private Sub Worksheet_Activate()
    ' Auto-refresh debt projections, chart, table, and
    ' "not in plan" card whenever the sheet is activated.
    Dim errNum As Long, errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean

    On Error GoTo ActivateFail
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents
    modReports.BuildDebtProgressReport
    modReports.BuildDebtNotInPlanCard
    Exit Sub

ActivateFail:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "Debt Progress activate", errNum, errDesc, entryDepth, entryEvents, Me
End Sub
