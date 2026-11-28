VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Sheet11"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Option Explicit

Private Sub Worksheet_Activate()
    ' First report entry each session resets report filters to
    ' defaults. The once-per-session flag and the reset itself live in
    ' modFinance.EnsureReportDefaultsOnce (shared with
    ' GoToTransactionSearch, so a shortcut-first session behaves
    ' identically to a hub-first one).
    Dim errNum As Long
    Dim errDesc As String
    On Error GoTo ActivateError
    modFinance.BeginBatch
    modFinance.EnsureReportDefaultsOnce

SafeExit:
    ' SetNamedRangeIfEmpty's Unprotect/Protect cycle on the report
    ' sheets can silently steal activation (last sheet written =
    ' rpt_NetW) when this handler runs from a nav-button macro
    ' chain -- native tab clicks are unaffected. Reclaim focus
    ' BEFORE EndBatch: events are still suppressed, so this
    ' self-activation cannot re-fire any Activate handler.
    ' (Deliberate, safe exception to the no-Activate-in-Activate
    ' rule: target is Me, under EnableEvents=False.)
    On Error Resume Next
    If Not ActiveSheet Is Me Then Me.Activate
    On Error GoTo 0
    modFinance.EndBatch
    Exit Sub

ActivateError:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "Reports activate error: " & errNum & " - " & errDesc
    Resume SafeExit
End Sub
