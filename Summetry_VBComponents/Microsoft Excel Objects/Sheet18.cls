VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Sheet18"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Option Explicit

Private Sub Worksheet_Change(ByVal target As Range)
    ' A new Period choice fills the report's Start Date and End Date
    ' (modReports.ApplyReportPeriod; "Custom Range" leaves them for the
    ' user to type). A Start Date or End Date typed over sets the Period
    ' to "Custom Range" (modReports.NoteTypedReportDate).
    Dim errNum As Long, errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean

    On Error GoTo ChangeFail
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents

    If Intersect(target, ThisWorkbook.names("SP_Period").RefersToRange) Is Nothing Then
        modReports.NoteTypedReportDate target, "SP"
        Exit Sub
    End If

    Application.EnableEvents = False
    modReports.ApplyReportPeriod Me, "SP"
    Application.EnableEvents = entryEvents
    Exit Sub

ChangeFail:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "Spending vs Budget report period change", errNum, errDesc, entryDepth, entryEvents, Me
End Sub
