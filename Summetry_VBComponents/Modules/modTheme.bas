Attribute VB_Name = "modTheme"
' ============================================================
' modTheme - Style registry, palette listing, grid helpers
' ============================================================
'
' OWNERSHIP RULE: all static appearance is native.
' Cell styles, conditional formatting, and the workbook theme own
' fills, font colors, borders, bold, italic, and number formats.
' VBA applies appearance ONLY by assigning a named cell style
' (Range.Style = registry name).  The only sanctioned exceptions:
'   1. FONT_SIZE_* baselines written by grid writers, because
'      conditional formatting cannot set font size.
'   2. Locale stamping once per workbook open (modFinance
'      .ApplyDateLocaleSettings), because the currency symbol and
'      date order come from the user's Windows settings.
'   3. The "@" text format applied to text columns before values
'      are written into tables (data integrity, not appearance).
'
' The CLR_* constants below are a VERIFICATION LISTING of the
' workbook theme slots.  Nothing reads them.  A theme edit made in
' Excel propagates natively; VBA never re-themes.
'
' STYLE INCLUDE-FLAG RULES (the six checkboxes in Excel's Style
' dialog: Number, Alignment, Font, Border, Fill, Protection):
'   (1)   Only the four input-state styles (Input_Active and
'         Input_Lock1..3) are pinned by VBA.  All other styles are
'         native-owned and are only reported, never modified.
'   (2)   The four input-state styles EXCLUDE Number and Alignment,
'         so a field's typed number format and alignment survive
'         every lock/unlock cycle.  They INCLUDE Font, Border, Fill
'         and Protection, so one style assignment flips appearance
'         and locked state atomically.
'
' RECOVERY: a damaged style is restored from the VBA-free pristine
' copy of the workbook, not rebuilt by code.  EnsureStyles reports
' every change it makes so the pristine copy can be kept in sync.
' ============================================================

Option Explicit
' The workbook's own styling routines; Alt+F8's list of macros does not
' offer them.
Option Private Module

' ============================================================
' FONT SIZE BASELINES (sanctioned exception 1)
' Theme font is Aptos Display (major and minor), set natively.
' ============================================================

Public Const FONT_SIZE_SECTION  As Long = 16
Public Const FONT_SIZE_TOTAL    As Long = 12
Public Const FONT_SIZE_SUMMARY  As Long = 12
Public Const FONT_SIZE_DATA     As Long = 11

' ============================================================
' THEME PALETTE LISTING (verification only; nothing reads these)
' Value format: VBA Long in BGR order (&HBBGGRR&); the trailing &
' forces a Long so no value is misread as a signed Integer.
' ============================================================

Public Const CLR_CHARCOAL   As Long = &H3C3C3C    ' Dark 1   #3C3C3C
Public Const CLR_CREAM      As Long = &HF0F3F4    ' Light 1  #F4F3F0
Public Const CLR_ROYAL      As Long = &HAA0000    ' Dark 2   #0000AA
Public Const CLR_DARKCREAM  As Long = &HE5E9EB    ' Light 2  #EBE9E5
Public Const CLR_PURPLEDUST As Long = &H604270    ' Accent 1 #704260
Public Const CLR_BLOOD      As Long = &HAA&       ' Accent 2 #AA0000
Public Const CLR_MOSS       As Long = &H77C3A8    ' Accent 3 #A8C377
Public Const CLR_FADEDGOLD  As Long = &H97DFE8    ' Accent 4 #E8DF97
Public Const CLR_BLUEGREY   As Long = &HC6A0A0    ' Accent 5 #A0A0C6
Public Const CLR_GREENVIBE  As Long = &HD600&     ' Accent 6 #00D600

' ============================================================
' GRID ROW-CODE VOCABULARY
' Grid writers stamp one of these codes into a hidden row-code
' column on marker rows; native CF keyed on the code owns the row's
' bold, color and fill (the Budgeting pattern).  VBA writes the code
' and the FONT_SIZE_* baseline only.
' ============================================================

Public Const MARKER_SECTION    As String = "##SECTION##"      ' section header row
Public Const MARKER_SUBSECTION As String = "##SUBSECTION##"   ' second-level header row
Public Const MARKER_SUBTOTAL   As String = "##SUBTOTAL##"     ' subtotal closing a subsection
Public Const MARKER_TOTAL      As String = "##TOTAL##"        ' section or grand total row
Public Const MARKER_SUMMARY    As String = "##SUMMARY##"      ' summary row
Public Const MARKER_SPACER     As String = "##SPACER##"       ' spacer row

' ============================================================
' STYLE REGISTRY
' Every cell style VBA may name.  Names are frozen exactly as they
' exist natively (renaming would touch every styled cell).
' ============================================================

' Input-state styles (the runtime lock/unlock pair; include-flag rules 1 and 2)
Public Const STY_INPUT_ACTIVE As String = "Input_Active"
Public Const STY_INPUT_LOCK1  As String = "Input_Lock1"   ' royal cards
Public Const STY_INPUT_LOCK2  As String = "Input_Lock2"   ' dark cream cards
Public Const STY_INPUT_LOCK3  As String = "Input_Lock3"   ' cream cards

' Typed input styles (design-time only; VBA never applies these)
Public Const STY_INPUT_MONEY   As String = "InputMoney"
Public Const STY_INPUT_DATE    As String = "InputDate"
Public Const STY_INPUT_INTEGER As String = "InputInteger"
Public Const STY_INPUT_TEXT    As String = "InputText"
Public Const STY_INPUT_PCT2    As String = "Input#.00%"
Public Const STY_INPUT_PCT3    As String = "Input#.000%"

' Display styles (design-time only; VBA never applies these)
Public Const STY_TITLE       As String = "MFTitle"
Public Const STY_HEADING1    As String = "MFHeading 1"
Public Const STY_HEADING2    As String = "MFHeading 2"
Public Const STY_HEADING3    As String = "MFHeading 3"
Public Const STY_HEADING4    As String = "MFHeading 4"
Public Const STY_GRID_HEADER As String = "MFGridHeader"
Public Const STY_LABEL       As String = "MFLabel:"
Public Const STY_EXPLANATORY As String = "MFExplanatory Text..."

' Card palettes.  Every VBA-lockable input field sits on one of three
' card colors; the locked style must match the field's card.
Public Enum InputCard
    cardRoyal = 1
    cardDarkCream = 2
    cardCream = 3
End Enum

Private Function RegistryStyleNames() As Variant
    RegistryStyleNames = Array( _
        STY_INPUT_ACTIVE, STY_INPUT_LOCK1, STY_INPUT_LOCK2, STY_INPUT_LOCK3, _
        STY_INPUT_MONEY, STY_INPUT_DATE, STY_INPUT_INTEGER, STY_INPUT_TEXT, _
        STY_INPUT_PCT2, STY_INPUT_PCT3, _
        STY_TITLE, STY_HEADING1, STY_HEADING2, STY_HEADING3, STY_HEADING4, _
        STY_GRID_HEADER, STY_LABEL, STY_EXPLANATORY)
End Function

Private Function IsInputStateStyle(styleName As String) As Boolean
    Select Case styleName
        Case STY_INPUT_ACTIVE, STY_INPUT_LOCK1, STY_INPUT_LOCK2, STY_INPUT_LOCK3
            IsInputStateStyle = True
        Case Else
            IsInputStateStyle = False
    End Select
End Function

' ============================================================
' FIELD-TO-CARD REGISTRY
' Maps a VBA-lockable input field (its defined name) to the card
' color it sits on, so the locked style matches the card.  Seeded
' from the style design and confirmed against the workbook's base
' fills.  Unlisted fields sit on royal cards (Loan Wizard,
' the Schedule & Pay Bills editor and split lines, most of Account
' Manager, and the Account Register entry form).  Fields whose
' lock/unlock look is owned natively (rpt_* inputs, Bank
' Reconciliation inputs) are deliberately absent.  When a field
' moves to a different card, update this list.
' ============================================================

Public Function CardForField(fieldName As String) As InputCard
    ' Import Bank Records editor: split-line fields come in numbered
    ' families (IPE_SplitDesc1..8, IPE_SplitCat1..8, IPE_SplitAmt1..8).
    If Left$(fieldName, 13) = "IPE_SplitDesc" Or _
       Left$(fieldName, 12) = "IPE_SplitCat" Or _
       Left$(fieldName, 12) = "IPE_SplitAmt" Then
        CardForField = cardDarkCream
        Exit Function
    End If

    Select Case fieldName
        Case "EntryStatusRange", "EntryDateRange", "EntrySearch", _
             "EntryFrequency", "EntryNextDueDate", _
             "AM_ClosedDate", "AM_CC_IntroRate", "AM_CC_IntroExpDate", _
             "AM_CC_AnnualFee", _
             "IPE_Type", "IPE_Payee", "IPE_Memo", "IPE_Category", _
             "IPE_DestAccount", "IPE_CCAccount", "IPE_LoanAccount", _
             "AB_Year"
            CardForField = cardDarkCream
        Case "AcctRegAccount"
            CardForField = cardCream
        Case Else
            CardForField = cardRoyal
    End Select
End Function

Public Function CardForRange(rng As Range) As InputCard
    ' Card for a field held as a Range (Account Manager passes ranges).
    ' The range's defined name identifies the field; a range with no
    ' defined name takes the royal default.  Sheet-scoped names carry
    ' a sheet prefix, which is stripped before the lookup.
    Dim fieldName As String
    On Error Resume Next
    fieldName = rng.Name.Name
    On Error GoTo 0
    If InStr(fieldName, "!") > 0 Then
        fieldName = Mid$(fieldName, InStrRev(fieldName, "!") + 1)
    End If
    CardForRange = CardForField(fieldName)
End Function

Public Function LockStyleForCard(card As InputCard) As String
    Select Case card
        Case cardDarkCream: LockStyleForCard = STY_INPUT_LOCK2
        Case cardCream:     LockStyleForCard = STY_INPUT_LOCK3
        Case Else:          LockStyleForCard = STY_INPUT_LOCK1
    End Select
End Function

' ============================================================
' INPUT STATE APPLICATION
' The ONLY sanctioned way for VBA to change an input field's
' appearance or locked state.  One style assignment does both.
' A cell's DESIGN-TIME style declares what it is: cells carrying an
' input style (the typed Input* styles or an input-state style) flip
' between the card's lock style and Input_Active; any other cell
' (Yes/No toggles on Normal, display cells on Comma) receives the
' locked state only, because it has no input look to flip.
' Requires the sheet to be unprotected or protected with
' UserInterfaceOnly (modFinance.ReprotectSheet does this).
' Errors propagate to the caller.
' ============================================================

Public Sub ApplyInputStateToRange(rng As Range, enabled As Boolean, _
                                  card As InputCard)
    ' Range-based variant for callers that already hold the range.
    ' A style assignment carries a lock write, and a lock write on a
    ' merged field only takes effect when addressed through its
    ' MergeArea, so merged fields are routed through it here.
    Dim target As Range
    Set target = rng
    If rng.Cells(1, 1).MergeCells Then Set target = rng.Cells(1, 1).MergeArea

    If Not IsStyledInputCell(target) Then
        ' Toggle or display cell: locked state only.
        target.Locked = Not enabled
    ElseIf enabled Then
        target.Style = STY_INPUT_ACTIVE
    Else
        target.Style = LockStyleForCard(card)
    End If
End Sub

Public Function IsStyledInputCell(rng As Range) As Boolean
    ' True when the cell's current style is an input style: one of
    ' the typed design-time styles or one of the four input-state
    ' styles (a field already flipped once carries the latter).
    Select Case rng.Cells(1, 1).Style.Name
        Case STY_INPUT_ACTIVE, STY_INPUT_LOCK1, STY_INPUT_LOCK2, STY_INPUT_LOCK3, _
             STY_INPUT_MONEY, STY_INPUT_DATE, STY_INPUT_INTEGER, STY_INPUT_TEXT, _
             STY_INPUT_PCT2, STY_INPUT_PCT3
            IsStyledInputCell = True
        Case Else
            IsStyledInputCell = False
    End Select
End Function

' ============================================================
' STYLE CHECK AND PIN
' Run from the Immediate window:  modTheme.EnsureStyles
' Verifies every registry style exists, pins the include flags and
' Locked state of the four input-state styles (rules 1 and 2), prints
' one flag line per style to the Immediate window, and reports each
' pinned change so the pristine copy can be mirrored by hand.
' Writes NO colors, fonts, or borders.
' ============================================================

Public Sub EnsureStyles()
    Dim names As Variant
    Dim i As Long
    Dim sty As Style
    Dim missing As String
    Dim present As Long, pinned As Long
    Dim stepName As String

    On Error GoTo EnsureFail

    names = RegistryStyleNames()
    Debug.Print "--- Style check " & Format(Now, "yyyy-mm-dd hh:nn") & " ---"
    Debug.Print "flags: N=Number A=Alignment F=Font B=Border P=Fill X=Protection"

    For i = LBound(names) To UBound(names)
        stepName = "locate style " & names(i)
        Set sty = Nothing
        On Error Resume Next
        Set sty = ThisWorkbook.Styles(CStr(names(i)))
        On Error GoTo EnsureFail

        If sty Is Nothing Then
            missing = missing & vbLf & "  " & names(i)
            Debug.Print "MISSING: " & names(i)
        Else
            present = present + 1
            If IsInputStateStyle(CStr(names(i))) Then
                stepName = "pin " & names(i)
                pinned = pinned + PinInputStateStyle(sty)
            End If
            Debug.Print StyleFlagLine(sty)
        End If
    Next i

    Dim verdict As String
    verdict = "Registry styles present: " & present & " of " & _
              (UBound(names) - LBound(names) + 1)
    If Len(missing) > 0 Then
        verdict = verdict & vbLf & "MISSING (restore from the pristine copy):" & missing
    End If
    verdict = verdict & vbLf & "Input-state flags pinned: " & pinned & _
              " change(s). See the Immediate window for details."
    MsgBox verdict, IIf(Len(missing) > 0, vbExclamation, vbInformation), "Style Check"
    Exit Sub

EnsureFail:
    Dim errNum As Long, errDesc As String
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "EnsureStyles error at step " & stepName & ": " & errNum & " - " & errDesc
    MsgBox "Style check stopped at step: " & stepName & vbLf & _
           errNum & " - " & errDesc, vbExclamation, "Style Check"
End Sub

Private Function PinInputStateStyle(sty As Style) As Long
    ' Pins include-flag rules 1 and 2 on one input-state style.  Returns the
    ' number of properties actually changed; each change is printed so the
    ' pristine copy can be updated by hand.
    Dim n As Long
    n = n + PinFlag(sty, "IncludeNumber", sty.IncludeNumber, False)
    If sty.IncludeNumber <> False Then sty.IncludeNumber = False
    n = n + PinFlag(sty, "IncludeAlignment", sty.IncludeAlignment, False)
    If sty.IncludeAlignment <> False Then sty.IncludeAlignment = False
    n = n + PinFlag(sty, "IncludeFont", sty.IncludeFont, True)
    If sty.IncludeFont <> True Then sty.IncludeFont = True
    n = n + PinFlag(sty, "IncludeBorder", sty.IncludeBorder, True)
    If sty.IncludeBorder <> True Then sty.IncludeBorder = True
    n = n + PinFlag(sty, "IncludePatterns", sty.IncludePatterns, True)
    If sty.IncludePatterns <> True Then sty.IncludePatterns = True
    n = n + PinFlag(sty, "IncludeProtection", sty.IncludeProtection, True)
    If sty.IncludeProtection <> True Then sty.IncludeProtection = True

    Dim wantLocked As Boolean
    wantLocked = (sty.Name <> STY_INPUT_ACTIVE)
    n = n + PinFlag(sty, "Locked", sty.Locked, wantLocked)
    If sty.Locked <> wantLocked Then sty.Locked = wantLocked
    n = n + PinFlag(sty, "FormulaHidden", sty.FormulaHidden, False)
    If sty.FormulaHidden <> False Then sty.FormulaHidden = False

    PinInputStateStyle = n
End Function

Private Function PinFlag(sty As Style, propName As String, _
                         current As Boolean, wanted As Boolean) As Long
    ' Reports a pending change; the caller performs the write.
    If current <> wanted Then
        Debug.Print "PINNED: " & sty.Name & "." & propName & " " & _
                    current & " -> " & wanted
        PinFlag = 1
    Else
        PinFlag = 0
    End If
End Function

Private Function StyleFlagLine(sty As Style) As String
    StyleFlagLine = sty.Name & ": " & _
        "N=" & IIf(sty.IncludeNumber, 1, 0) & _
        " A=" & IIf(sty.IncludeAlignment, 1, 0) & _
        " F=" & IIf(sty.IncludeFont, 1, 0) & _
        " B=" & IIf(sty.IncludeBorder, 1, 0) & _
        " P=" & IIf(sty.IncludePatterns, 1, 0) & _
        " X=" & IIf(sty.IncludeProtection, 1, 0) & _
        " Locked=" & sty.Locked
End Function

' ============================================================
' CANONICAL GRID RESET
' ============================================================

Public Sub ResetGridCells(ws As Worksheet, firstRow As Long, lastRow As Long, _
                          firstCol As Long, lastCol As Long)
    ' Minimal reset called at the start of grid refreshes.
    ' Clears values and restores the baseline data font size, so a
    ' marker row's larger size from the prior layout cannot linger
    ' when row positions shift between refreshes.  Touches NOTHING
    ' else: colors, fills, borders, bold, number formats, and CF
    ' rules are native and stay intact across refreshes.

    If firstRow > lastRow Then Exit Sub

    Dim windowRange As Range
    Set windowRange = ws.Range(ws.Cells(firstRow, firstCol), _
                                ws.Cells(lastRow, lastCol))

    windowRange.ClearContents
    windowRange.Font.Size = FONT_SIZE_DATA
End Sub

Public Sub HideGridTail(ws As Worksheet, firstRow As Long, lastRow As Long, _
                        lastUsedRow As Long)
    ' Hides rows from lastUsedRow+1 through lastRow.  Shows rows firstRow
    ' through lastUsedRow.  Called at the end of every Refresh*Grid.
    '
    ' If lastUsedRow < firstRow, all grid-window rows are hidden.
    ' Each part is set in one assignment: the rows shown, then the rows
    ' hidden.

    Dim showLast As Long, hideFirst As Long
    If firstRow > lastRow Then Exit Sub

    showLast = lastUsedRow
    If showLast > lastRow Then showLast = lastRow
    If showLast >= firstRow Then
        ws.Range(ws.Rows(firstRow), ws.Rows(showLast)).EntireRow.Hidden = False
    End If

    hideFirst = lastUsedRow + 1
    If hideFirst < firstRow Then hideFirst = firstRow
    If hideFirst <= lastRow Then
        ws.Range(ws.Rows(hideFirst), ws.Rows(lastRow)).EntireRow.Hidden = True
    End If
End Sub
