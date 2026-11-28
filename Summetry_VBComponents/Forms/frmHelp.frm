VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmHelp 
   Caption         =   "Help for the Active Worksheet"
   ClientHeight    =   9420.001
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   13755
   OleObjectBlob   =   "frmHelp.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmHelp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False



















Option Explicit

' frmHelp - modeless per-sheet help window. Text comes from tbl_HelpText on the
' very-hidden data_help sheet, keyed by sheet name, and is loaded by LoadForSheet
' (called from modHelp.ToggleHelpPanel) each time the window opens or is re-clicked.

Private Const DEFAULT_MSG As String = "Help for this sheet has not been written yet."

Public Sub LoadForSheet(ByVal sheetName As String)
    Me.Caption = sheetName & " Help Window"

    Dim t As String
    t = LookupHelpText(sheetName)

    ' Cells store a bare line feed (Chr 10); the TextBox needs CrLf.
    t = Replace(t, vbCrLf, vbLf)
    t = Replace(t, vbCr, vbLf)
    t = Replace(t, vbLf, vbCrLf)

    Me.txtHelp.Text = t
    Me.txtHelp.SelStart = 0                ' open scrolled to the top
End Sub

' Returns the help text for a sheet, or the default message when there is no
' matching row OR the matching HelpText cell is blank (not yet written).
Private Function LookupHelpText(ByVal sheetName As String) As String
    Dim errNum As Long
    Dim errDesc As String
    LookupHelpText = DEFAULT_MSG

    On Error GoTo Fallback
    Dim tbl As ListObject
    Set tbl = ThisWorkbook.Worksheets("data_help").ListObjects("tbl_HelpText")
    If tbl.ListRows.count = 0 Then Exit Function

    Dim colName As Long, colText As Long
    colName = tbl.ListColumns("SheetName").Index
    colText = tbl.ListColumns("HelpText").Index

    Dim r As Long
    For r = 1 To tbl.ListRows.count
        If StrComp(Trim$(CStr(tbl.ListRows(r).Range.Cells(1, colName).Value)), _
                   Trim$(sheetName), vbTextCompare) = 0 Then
            Dim cellText As String
            cellText = CStr(tbl.ListRows(r).Range.Cells(1, colText).Value)
            If Len(Trim$(cellText)) > 0 Then LookupHelpText = cellText
            Exit Function
        End If
    Next r
    Exit Function

Fallback:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "LookupHelpText error: " & errNum & " - " & errDesc
End Function

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub txtHelp_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, _
                            ByVal X As Single, ByVal y As Single)
    Dim errNum As Long, errDesc As String

    On Error GoTo MenuFail
    If Button <> 2 Then Exit Sub          ' right button only
    modHelp.ShowCopyMenu Me.txtHelp.selText
    Exit Sub

MenuFail:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "frmHelp.txtHelp_MouseUp error: " & errNum & " - " & errDesc
End Sub

