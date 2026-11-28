VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Sheet10"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Option Explicit
Private Sub Worksheet_Activate()
    Dim errNum As Long, errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean

    On Error GoTo ActivateError
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents
    modCategoryManager.InitializeCategoryManager
    Exit Sub

ActivateError:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "Categories activate", errNum, errDesc, entryDepth, entryEvents, Me
End Sub

Private Sub Worksheet_Change(ByVal target As Range)
    ' Handles changes to the Categories form
    Dim errNum As Long, errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean

    On Error GoTo ChangeFail
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents

    Dim modeRange As Range
    Dim selectRange As Range

    On Error Resume Next
    Set modeRange = Range("CM_Mode")
    Set selectRange = Range("CM_SelectCategory")
    On Error GoTo ChangeFail

    If modeRange Is Nothing Or selectRange Is Nothing Then Exit Sub

    ' Check if mode changed
    If Not Intersect(target, modeRange) Is Nothing Then
        Application.EnableEvents = False
        modCategoryManager.HandleModeChange
        Application.EnableEvents = True
    End If

    ' Check if category selection changed
    If Not Intersect(target, selectRange) Is Nothing Then
        Application.EnableEvents = False
        modCategoryManager.LoadCategoryForEdit
        Application.EnableEvents = True
    End If
    Exit Sub

ChangeFail:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "Categories change", errNum, errDesc, entryDepth, entryEvents, Me
End Sub
