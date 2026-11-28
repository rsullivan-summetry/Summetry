Attribute VB_Name = "modHelp"
Option Explicit

' Holds the text captured at right-click time, used by the popup "Copy".
Private mCopyText As String

' ============================================================
' Single-click handler for every sheet's "?" icon (each icon's
' OnAction still points here). Opens the modeless help window
' frmHelp and loads it for the active sheet. Clicking an icon
' while the window is already open refreshes it to that sheet.
' ============================================================
Public Sub ToggleHelpPanel()
    Dim shtName As String
    Dim errNum As Long, errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean

    On Error GoTo HelpFail
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents
    shtName = ActiveSheet.Name

    If IsUserFormLoaded("frmHelp") Then
        frmHelp.LoadForSheet shtName          ' already open: refresh
    Else
        frmHelp.LoadForSheet shtName          ' set content, then show
        frmHelp.show vbModeless
    End If
    Exit Sub

HelpFail:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "ToggleHelpPanel", errNum, errDesc, entryDepth, entryEvents
    MsgBox "The help panel couldn't be opened because of an unexpected error (" & _
           modFinance.ErrorDetail(errNum, errDesc) & "). Please try again.", _
           vbCritical, "Help"
End Sub

' True if the named UserForm is currently loaded.
Private Function IsUserFormLoaded(ByVal formName As String) As Boolean
    Dim i As Long
    For i = 0 To VBA.UserForms.count - 1
        If VBA.UserForms(i).Name = formName Then
            IsUserFormLoaded = True
            Exit Function
        End If
    Next i
End Function

' Called from Workbook_BeforeClose so the window never outlives the
' workbook or interferes with the programmatic save.
Public Sub UnloadHelpForm()
    On Error Resume Next
    If IsUserFormLoaded("frmHelp") Then Unload frmHelp
    On Error GoTo 0
End Sub

' --- Right-click "Copy" popup for the help textbox ------------
' Called from frmHelp.txtHelp_MouseUp with the selected text.
Public Sub ShowCopyMenu(ByVal selText As String)
    mCopyText = selText

    On Error Resume Next
    Application.CommandBars("HelpCopyPopup").Delete   ' clear any leftover
    On Error GoTo 0

    Dim bar As CommandBar
    Set bar = Application.CommandBars.Add( _
        Name:="HelpCopyPopup", Position:=msoBarPopup, Temporary:=True)

    Dim btn As CommandBarButton
    Set btn = bar.Controls.Add(Type:=msoControlButton)
    btn.Caption = "Copy"
    btn.FaceId = 19                       ' standard Copy icon
    ' The macro is named with this workbook, so a macro of the same name
    ' in another open workbook is never run in its place
    btn.OnAction = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!modHelp.CopyHelpSelection"
    btn.enabled = (Len(selText) > 0)      ' grayed out when nothing is selected

    bar.ShowPopup

    On Error Resume Next
    bar.Delete
    On Error GoTo 0
End Sub

' Puts the captured selection on the clipboard.
Public Sub CopyHelpSelection()
    If Len(mCopyText) = 0 Then Exit Sub
    On Error Resume Next
    Dim dobj As New MSForms.DataObject
    dobj.SetText mCopyText
    dobj.PutInClipboard
    On Error GoTo 0
End Sub
