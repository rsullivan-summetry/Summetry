Attribute VB_Name = "modImport"
'===============================================================================
' Module: modImport
' Purpose: Import Bank Records - reads a bank's CSV, OFX or QFX download,
'          shows its rows in the review grid, recognizes rows the register
'          already holds, and posts each reviewed row through the
'          transaction writers.  Column mappings are saved per account.
' Dependencies: modFinance (BeginBatch/EndBatch, GetTable, Nz, IsYesOrTrue,
'               AsMoney, GetAccountClass, GetAccountName, GetAccountIDByName,
'               UnprotectSheet/ReprotectSheet), modTransactionWriters,
'               modAmortization
'===============================================================================

Option Explicit

' ---------------------------------------------------------------------------
' Constants
' ---------------------------------------------------------------------------
Private Const IMPORT_PROFILE_PREFIX As String = "IPR-"

Private Const SIGN_AUTO As String = "Auto-Detect"
Private Const SIGN_POSITIVE_IN As String = "Positive In / Negative Out"
Private Const SIGN_POSITIVE_OUT As String = "Positive Out / Negative In"

' Status values written to the grid's status column.  Auto-derived by
' UpdateRowStatus on every change inside the grid, except "Posted", which
' is terminal and set only by PostIPERow and PostReadyRows, and "Skipped",
' set by SkipIPERow.  "Ready" means the row could post as it stands: a
' Charge or Credit with a payee, an active category, a date and an amount
' above zero (ReadyRowProblem) - payee memory fills those at load.
Private Const STATUS_PENDING As String = "Pending"
Private Const STATUS_READY As String = "Ready"
Private Const STATUS_POSTED As String = "Posted"
Private Const STATUS_SKIPPED As String = "Skipped"
Private Const STATUS_POSSIBLE_DUP As String = "Possible duplicate"

' The mapping-cell value that means "this file has no such column".
Private Const MAP_NONE As String = "(none)"

' Decimal Mark and Date Order choices (the mapping card's dropdown texts).
Private Const DECIMAL_PERIOD As String = "Period"
Private Const DECIMAL_COMMA As String = "Comma"
Private Const DATE_ORDER_MDY As String = "Month-Day-Year"
Private Const DATE_ORDER_DMY As String = "Day-Month-Year"
Private Const DATE_ORDER_YMD As String = "Year-Month-Day"

' --- Grid geometry contract ---
' Absolute position is SHEET-OWNED: code learns the grid's leftmost
' column at runtime from IP_GridHeader (.Column). Intra-grid layout is
' CODE-OWNED: 0-based offsets RELATIVE to the anchor column (absolute
' column = firstCol + offset). Column roles by offset:
Private Const IPGC_MATCHED As Long = 0        ' Match Found (possible duplicate)
Private Const IPGC_STATUS As Long = 1         ' Status (locked, auto-derived)
Private Const IPGC_DATE As Long = 2           ' Date
Private Const IPGC_PAYEE As Long = 3          ' Payee (free-text dropdown)
Private Const IPGC_AMOUNT As Long = 4         ' Amount
Private Const IPGC_TYPE As Long = 5           ' Transaction Type
Private Const IPGC_RELACCT As Long = 6        ' Related Account
Private Const IPGC_CATEGORY As Long = 7       ' Category
Private Const IPGC_DESCRIPTION As Long = 8    ' Description (raw bank text)
Private Const IPGC_BANKREFID As Long = 9      ' Bank Ref ID (hidden column)
Private Const IPGC_ROWINDEX As Long = 10      ' RowIndex (hidden column)
Private Const IPGC_CHECKNUM As Long = 11      ' Check number (hidden column)

Private Const GRID_ROW_COUNT As Long = 250
Private Const DUP_WINDOW_DAYS As Long = 5     ' possible-duplicate date window
Private Const HEADING_SEARCH_LINES As Long = 20
Private Const LEFT_OUT_LINES_NAMED As Long = 5

' Private module-level state
' ---------------------------------------------------------------------------
' Captured by PopulateIPEFromAmortization, consumed by
' PostIPERow for Loan Payment posts.  Cleared inside ClearIPESectionFields
' so every Type change / row reload / Cancel / full reset zeroes it -
' a Post can only consume an ID set by a *fresh* Pop-Amort click.
Private mIPEAmortizationID As String

' Facts gathered by one load, read back when the status line is written.
Private mSkippedHeaderLines As Long     ' lines above the column headings
Private mBadDateLines As String         ' file lines whose date could not be read
Private mBadDateCount As Long
Private mNoAmountLines As String        ' file lines with no amount
Private mNoAmountCount As Long
Private mMarkDiffersCount As Long       ' CSV amounts read by a mark other than the setting
Private mRefIDsIgnored As Boolean       ' the Bank Ref ID column repeated values
Private mLeftOutUnit As String          ' "file line" for a CSV, "transaction" for an OFX
Private mMappingRedone As Boolean       ' a saved mapping named columns this file lacks
Private mAccountNote As String          ' OFX: the file's account vs the selected one
Private mUnmatchedQuoteLine As Long     ' CSV: the file line whose quote mark never closes
Private mSkippedLeftOut As Long         ' rows skipped earlier and left out of this load
Private mActiveCatIDs As Object         ' active category name -> ID (ActiveCategoryID)

' Rows skipped while one file stays loaded are left out when it is read
' again (with Browse, or a mapping change), so rows skipped in great number
' never keep the rest of the file from the grid. mSkippedFor names the
' account, file (its path, size and time saved) and account in file they
' belong to; mSkippedRows holds the RowKey of each skipped row;
' mLoadedRowKeys holds the RowKey of each row of the grid, by its
' RowIndex. Clear Form, an emptied File box, or another file or account
' forgets them.
Private mSkippedFor As String
Private mSkippedRows As Object
Private mLoadedRowKeys As Variant

' Flip Signs follows the Account: every change of Account unchecks it, and
' for a CSV file the account's own saved mapping then checks it once if it
' was saved checked. mFlipSetFor names the account it was last set for, so
' a file chosen again for the same account (to load the rest of a long
' file) keeps the box as the user left it. mBorrowedNote is the status
' sentence while a CSV file's mapping came from another account's saved
' mapping, whose Flip Signs is never used.
Private mFlipSetFor As String
Private mBorrowedNote As String

' ===========================================================================
' FILE READING
' ===========================================================================

'----------------------------------------------------------------------------
' ReadTextFile - Reads a whole file into a string.  A file that is UTF-8
' (a byte-order mark, or multibyte sequences that are all valid UTF-8) is
' decoded as UTF-8.  With honorOFXCharset, an OFX or QFX file whose header
' names another character set (CHARSET:1252, encoding="windows-1251") is
' decoded in that set, so its accented letters read the same on every
' computer.  Any other file is read as the computer's own code page.
'----------------------------------------------------------------------------
Private Function ReadTextFile(ByVal filePath As String, _
                              Optional ByVal honorOFXCharset As Boolean = False) As String
    Dim fileNum As Integer
    Dim byteCount As Long
    Dim buf() As Byte
    Dim charsetName As String
    Dim decodedText As String

    ReadTextFile = ""

    fileNum = FreeFile
    Open filePath For Binary As #fileNum
    On Error GoTo ReadFail
    byteCount = LOF(fileNum)
    If byteCount = 0 Then
        Close #fileNum
        Exit Function
    End If
    ReDim buf(0 To byteCount - 1)
    Get #fileNum, , buf
    Close #fileNum
    On Error GoTo 0

    Dim startAt As Long
    startAt = 0
    If byteCount >= 3 Then
        If buf(0) = 239 And buf(1) = 187 And buf(2) = 191 Then startAt = 3
    End If

    If startAt = 3 Then
        ReadTextFile = DecodeUtf8(buf, startAt)
    ElseIf LooksLikeUtf8(buf) Then
        ReadTextFile = DecodeUtf8(buf, 0)
    Else
        charsetName = ""
        If honorOFXCharset Then charsetName = OFXCharsetName(buf)
        If charsetName = "" Then
            ReadTextFile = StrConv(buf, vbUnicode)
        ElseIf DecodeWithCharset(buf, charsetName, decodedText) Then
            Debug.Print "ReadTextFile: read as " & charsetName & ", the character set the file names."
            ReadTextFile = decodedText
        Else
            ReadTextFile = StrConv(buf, vbUnicode)
        End If
    End If
    Exit Function

ReadFail:
    Dim failNumber As Long, failText As String
    failNumber = Err.Number
    failText = Err.description
    On Error Resume Next
    Close #fileNum
    On Error GoTo 0
    Err.Raise failNumber, "ReadTextFile", failText
End Function

'----------------------------------------------------------------------------
' OFXCharsetName - The character set an OFX or QFX file's header names, as
' the name the decoder takes: "" for none, for plain ASCII and for UTF-8
' (a file in valid UTF-8 is already decoded as UTF-8; one that only says so
' is read as the computer's own code page, as before), windows-1252 for
' 1252 and ISO-8859-1, windows-<n> for any other number.
'----------------------------------------------------------------------------
Private Function OFXCharsetName(ByRef buf() As Byte) As String
    Dim headText As String
    Dim upperHead As String
    Dim valueText As String
    Dim lastByte As Long
    Dim i As Long
    Dim pos As Long
    Dim endPos As Long
    Dim ch As String

    OFXCharsetName = ""
    lastByte = UBound(buf)
    If lastByte > 1023 Then lastByte = 1023
    For i = LBound(buf) To lastByte
        If buf(i) < 128 Then
            headText = headText & Chr$(buf(i))
        Else
            headText = headText & "?"
        End If
    Next i
    upperHead = UCase$(headText)

    ' An OFX 2 file names it in its XML declaration (encoding="..."), an
    ' OFX 1 file in a header line (CHARSET:1252).
    valueText = ""
    pos = InStr(upperHead, "ENCODING=""")
    If pos > 0 Then
        valueText = Mid$(headText, pos + 10)
        endPos = InStr(valueText, """")
        If endPos > 0 Then valueText = Left$(valueText, endPos - 1)
    Else
        pos = InStr(upperHead, "CHARSET:")
        If pos = 0 Then Exit Function
        valueText = ""
        For i = pos + 8 To Len(headText)
            ch = Mid$(headText, i, 1)
            If ch = vbCr Or ch = vbLf Or ch = " " Or ch = vbTab Or ch = "<" Then Exit For
            valueText = valueText & ch
        Next i
    End If

    valueText = UCase$(Trim$(valueText))
    Select Case valueText
        Case "", "NONE", "USASCII", "US-ASCII", "ASCII", "UTF-8", "UTF8"
            OFXCharsetName = ""
        Case "1252", "WINDOWS-1252", "CP1252", "ISO-8859-1", "8859-1", "LATIN1", "LATIN-1"
            OFXCharsetName = "windows-1252"
        Case Else
            If valueText Like "#*" And Not (valueText Like "*[!0-9]*") Then
                OFXCharsetName = "windows-" & valueText
            Else
                OFXCharsetName = LCase$(valueText)
            End If
    End Select
End Function

'----------------------------------------------------------------------------
' DecodeWithCharset - Decodes a file's bytes in the named character set.
' False when the set is unknown to Windows or the decoding fails; the
' caller then reads the file in the computer's own code page.
'----------------------------------------------------------------------------
Private Function DecodeWithCharset(ByRef buf() As Byte, ByVal charsetName As String, _
                                   ByRef textOut As String) As Boolean
    Dim stream As Object
    Dim errNum As Long
    Dim errDesc As String

    DecodeWithCharset = False
    textOut = ""
    On Error GoTo DecodeFail

    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 1                ' adTypeBinary
    stream.Open
    stream.Write buf
    stream.Position = 0
    stream.Type = 2                ' adTypeText
    stream.Charset = charsetName
    textOut = stream.ReadText(-1)  ' adReadAll
    stream.Close
    DecodeWithCharset = True
    Exit Function

DecodeFail:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "DecodeWithCharset: error " & errNum & " - " & errDesc & " (character set '" & _
                charsetName & "'); the file is read in the computer's own code page."
    On Error Resume Next
    If Not stream Is Nothing Then stream.Close
    textOut = ""
End Function

'----------------------------------------------------------------------------
' LooksLikeUtf8 - True when the bytes hold at least one multibyte sequence
' and every byte above 127 belongs to a well-formed UTF-8 sequence.
'----------------------------------------------------------------------------
Private Function LooksLikeUtf8(ByRef buf() As Byte) As Boolean
    Dim i As Long, n As Long, extra As Long, k As Long
    Dim b As Long
    Dim sawMultibyte As Boolean

    LooksLikeUtf8 = False
    sawMultibyte = False
    n = UBound(buf) + 1
    i = 0
    Do While i < n
        b = buf(i)
        If b < 128 Then
            i = i + 1
        Else
            If b >= 194 And b <= 223 Then
                extra = 1
            ElseIf b >= 224 And b <= 239 Then
                extra = 2
            ElseIf b >= 240 And b <= 244 Then
                extra = 3
            Else
                Exit Function
            End If
            If i + extra >= n Then Exit Function
            For k = 1 To extra
                If buf(i + k) < 128 Or buf(i + k) > 191 Then Exit Function
            Next k
            sawMultibyte = True
            i = i + extra + 1
        End If
    Loop
    LooksLikeUtf8 = sawMultibyte
End Function

'----------------------------------------------------------------------------
' DecodeUtf8 - Decodes UTF-8 bytes from startAt to the end into a string.
' A byte that is not valid UTF-8 is kept as the character of its own code.
'----------------------------------------------------------------------------
Private Function DecodeUtf8(ByRef buf() As Byte, ByVal startAt As Long) As String
    Dim i As Long, n As Long
    Dim b As Long, cp As Long, extra As Long, k As Long
    Dim parts() As String
    Dim partCount As Long
    Dim chunk As String

    n = UBound(buf) + 1
    ReDim parts(0 To 255)
    partCount = 0
    chunk = ""
    i = startAt
    Do While i < n
        b = buf(i)
        If b < 128 Then
            cp = b
            extra = 0
        ElseIf b >= 194 And b <= 223 Then
            cp = b And 31
            extra = 1
        ElseIf b >= 224 And b <= 239 Then
            cp = b And 15
            extra = 2
        ElseIf b >= 240 And b <= 244 Then
            cp = b And 7
            extra = 3
        Else
            cp = b
            extra = 0
        End If
        If extra > 0 Then
            If i + extra < n Then
                For k = 1 To extra
                    cp = cp * 64 + (buf(i + k) And 63)
                Next k
                i = i + extra
            Else
                cp = b
            End If
        End If
        If cp < 65536 Then
            chunk = chunk & ChrW(cp)
        Else
            cp = cp - 65536
            chunk = chunk & ChrW(55296 + (cp \ 1024)) & ChrW(56320 + (cp Mod 1024))
        End If
        If Len(chunk) >= 4096 Then
            If partCount > UBound(parts) Then ReDim Preserve parts(0 To UBound(parts) * 2)
            parts(partCount) = chunk
            partCount = partCount + 1
            chunk = ""
        End If
        i = i + 1
    Loop
    If partCount > UBound(parts) Then ReDim Preserve parts(0 To UBound(parts) * 2)
    parts(partCount) = chunk
    partCount = partCount + 1
    ReDim Preserve parts(0 To partCount - 1)
    DecodeUtf8 = Join(parts, "")
End Function

'----------------------------------------------------------------------------
' SplitTextLines - Splits file text into physical lines (CR LF, LF or CR).
'----------------------------------------------------------------------------
Private Function SplitTextLines(ByVal fileText As String) As String()
    Dim normalized As String
    normalized = Replace(fileText, vbCrLf, vbLf)
    normalized = Replace(normalized, vbCr, vbLf)
    SplitTextLines = Split(normalized, vbLf)
End Function

' ===========================================================================
' CSV PARSING
' ===========================================================================

'----------------------------------------------------------------------------
' ReadCSVRecords - Joins physical lines into logical CSV records (a quoted
' field may contain a line break) and keeps the file line number each
' record starts on.  Records are returned in recordsOut, their line
' numbers in linesOut, both 1-based Collections in file order.  Blank
' lines are not records.
'----------------------------------------------------------------------------
Private Sub ReadCSVRecords(ByRef fileLines() As String, ByRef recordsOut As Collection, _
                           ByRef linesOut As Collection)
    Dim i As Long
    Dim lineText As String
    Dim currentRecord As String
    Dim recordLine As Long
    Dim inQuotes As Boolean
    Dim quoteCount As Long

    Set recordsOut = New Collection
    Set linesOut = New Collection

    inQuotes = False
    currentRecord = ""
    recordLine = 0

    For i = LBound(fileLines) To UBound(fileLines)
        lineText = fileLines(i)
        If currentRecord = "" And Not inQuotes Then recordLine = i - LBound(fileLines) + 1

        If inQuotes Then
            currentRecord = currentRecord & " " & lineText
        Else
            currentRecord = lineText
        End If

        ' Count the quotes of this line to learn whether a field is still
        ' open: an odd count opens or closes one.
        quoteCount = Len(lineText) - Len(Replace(lineText, """", ""))
        If quoteCount Mod 2 = 1 Then inQuotes = Not inQuotes

        If Not inQuotes Then
            If Len(Trim$(currentRecord)) > 0 Then
                recordsOut.Add currentRecord
                linesOut.Add recordLine
            End If
            currentRecord = ""
        End If
    Next i

    If Len(Trim$(currentRecord)) > 0 Then
        recordsOut.Add currentRecord
        linesOut.Add recordLine
    End If

    ' A quote mark that never closes joins every line after it into one
    ' record; the status line names the line it is on.
    If inQuotes Then
        mUnmatchedQuoteLine = recordLine
        Debug.Print "ReadCSVRecords: the quote mark on file line " & recordLine & _
                    " is never closed; the lines after it were read as one record."
    End If
End Sub

'----------------------------------------------------------------------------
' SplitCSVLine - Splits one CSV record on the given separator, respecting
' quoted fields ("" inside quotes is one quote character).
'----------------------------------------------------------------------------
Private Function SplitCSVLine(ByVal lineText As String, ByVal separator As String) As String()
    Dim fields() As String
    Dim fieldCount As Long
    Dim i As Long
    Dim inQuotes As Boolean
    Dim currentField As String
    Dim ch As String

    ' A record with no quote mark is split by Split, which gives the same
    ' fields as the loop below; the separator is one character (the comma,
    ' semicolon, tab or bar DetectSeparator chose). Split gives no field at
    ' all for an empty record, so that one still goes through the loop (one
    ' empty field).
    If Len(lineText) > 0 Then
        If InStr(1, lineText, """", vbBinaryCompare) = 0 Then
            SplitCSVLine = Split(lineText, separator)
            Exit Function
        End If
    End If

    fieldCount = 0
    ReDim fields(0 To 50)
    inQuotes = False
    currentField = ""

    For i = 1 To Len(lineText)
        ch = Mid$(lineText, i, 1)

        If ch = """" Then
            If inQuotes And i < Len(lineText) Then
                If Mid$(lineText, i + 1, 1) = """" Then
                    currentField = currentField & """"
                    i = i + 1
                Else
                    inQuotes = Not inQuotes
                End If
            Else
                inQuotes = Not inQuotes
            End If
        ElseIf ch = separator And Not inQuotes Then
            If fieldCount > UBound(fields) Then ReDim Preserve fields(0 To fieldCount + 10)
            fields(fieldCount) = currentField
            fieldCount = fieldCount + 1
            currentField = ""
        Else
            currentField = currentField & ch
        End If
    Next i

    ' Last field
    If fieldCount > UBound(fields) Then ReDim Preserve fields(0 To fieldCount)
    fields(fieldCount) = currentField

    ReDim Preserve fields(0 To fieldCount)
    SplitCSVLine = fields
End Function

'----------------------------------------------------------------------------
' DetectSeparator - The separator (comma, semicolon, tab or bar) that splits
' the heading line into the most fields.  Comma wins a tie.
'----------------------------------------------------------------------------
Private Function DetectSeparator(ByVal headingLine As String) As String
    Dim candidates As Variant
    Dim best As String
    Dim bestCount As Long
    Dim i As Long
    Dim parts() As String
    Dim partCount As Long

    candidates = Array(",", ";", vbTab, "|")
    best = ","
    bestCount = -1
    For i = LBound(candidates) To UBound(candidates)
        parts = SplitCSVLine(headingLine, CStr(candidates(i)))
        partCount = UBound(parts) - LBound(parts) + 1
        If partCount > bestCount Then
            bestCount = partCount
            best = CStr(candidates(i))
        End If
    Next i
    DetectSeparator = best
End Function

'----------------------------------------------------------------------------
' FindHeadingRecord - Among the first records of the file, the first one
' that names a date column and an amount, debit or credit column, split on
' the separator that gives it the most fields.  Returns its 1-based record
' number, or 0 when none qualifies (a headerless file, or an unreadable
' one).  separatorOut receives the separator chosen for it.
'----------------------------------------------------------------------------
Private Function FindHeadingRecord(ByRef records As Collection, ByRef separatorOut As String) As Long
    Dim r As Long
    Dim recordText As String
    Dim sep As String
    Dim fields() As String
    Dim lastToTry As Long

    FindHeadingRecord = 0
    separatorOut = ","

    lastToTry = records.count
    If lastToTry > HEADING_SEARCH_LINES Then lastToTry = HEADING_SEARCH_LINES

    For r = 1 To lastToTry
        recordText = CStr(records(r))
        sep = DetectSeparator(recordText)
        fields = SplitCSVLine(recordText, sep)
        If UBound(fields) - LBound(fields) + 1 >= 2 And Not LooksLikeDataRecord(fields) Then
            If AutoDetectColumn(fields, DateHeadingPatterns()) <> "" Then
                If AutoDetectColumn(fields, AmountHeadingPatterns()) <> "" _
                   Or AutoDetectColumn(fields, DebitHeadingPatterns()) <> "" _
                   Or AutoDetectColumn(fields, CreditHeadingPatterns()) <> "" Then
                    FindHeadingRecord = r
                    separatorOut = sep
                    Exit Function
                End If
            End If
        End If
    Next r
End Function

'----------------------------------------------------------------------------
' LooksLikeDataRecord - True when any field reads as a date (in any order)
' or as a number: a heading line holds neither, a data line or a summary
' line ("Total: 1,234.56") holds one.
'----------------------------------------------------------------------------
Private Function LooksLikeDataRecord(fields() As String) As Boolean
    Dim i As Long
    Dim fieldVal As String
    Dim parsedAmount As Double
    Dim hasLetters As Boolean

    LooksLikeDataRecord = False
    For i = LBound(fields) To UBound(fields)
        fieldVal = Trim$(fields(i))
        If Not (fieldVal Like "*#*") Then GoTo NextField      ' no digit: a heading word
        hasLetters = (fieldVal Like "*[A-Za-z]*")
        If Not hasLetters Then
            ' Digits and punctuation only: a number or a numeric date is data.
            If Not IsEmpty(ParseDateText(fieldVal, DATE_ORDER_MDY)) Then
                LooksLikeDataRecord = True
                Exit Function
            End If
            If Not IsEmpty(ParseDateText(fieldVal, DATE_ORDER_DMY)) Then
                LooksLikeDataRecord = True
                Exit Function
            End If
            If TryParseAmount(fieldVal, ".", parsedAmount) Then
                LooksLikeDataRecord = True
                Exit Function
            End If
        Else
            ' Words with digits ("Account 1234") head a column; a decimal
            ' amount or a date inside the words ("Total: 1,234.56",
            ' "Statement date: 01/30/2026") is a summary line.
            If fieldVal Like "*#[.,]##*" Or fieldVal Like "*#[/.-]#*[/.-]#*" Then
                LooksLikeDataRecord = True
                Exit Function
            End If
        End If
NextField:
    Next i
End Function

'----------------------------------------------------------------------------
' FindHeadingByShape - The heading line of a file whose headings are in
' words the reader does not know. Of the first lines, a line qualifies when
' it does not look like data, has at least three fields that are not empty
' (a bank's list has a date, a text and an amount), and is followed by
' records that look like data with as many fields: two or more, or one when
' that one is the last record. Of the lines that qualify, the one followed
' by the most such records (counted up to the search limit) is the heading
' line, the first of them on a tie: a few lines of dates a bank puts above
' its headings are not its list. 0 when no line qualifies; separatorOut is
' the heading line's separator.
'----------------------------------------------------------------------------
Private Function FindHeadingByShape(ByRef records As Collection, ByRef separatorOut As String) As Long
    Dim r As Long
    Dim k As Long
    Dim i As Long
    Dim lastToTry As Long
    Dim sep As String
    Dim fields() As String
    Dim nextFields() As String
    Dim fieldCount As Long
    Dim filledCount As Long
    Dim followers As Long
    Dim qualifies As Boolean
    Dim bestRecord As Long
    Dim bestFollowers As Long

    FindHeadingByShape = 0
    bestRecord = 0
    bestFollowers = 0
    lastToTry = records.count - 1
    If lastToTry > HEADING_SEARCH_LINES Then lastToTry = HEADING_SEARCH_LINES

    For r = 1 To lastToTry
        sep = DetectSeparator(CStr(records(r)))
        fields = SplitCSVLine(CStr(records(r)), sep)
        fieldCount = UBound(fields) - LBound(fields) + 1
        filledCount = 0
        For i = LBound(fields) To UBound(fields)
            If Len(Trim$(fields(i))) > 0 Then filledCount = filledCount + 1
        Next i
        If filledCount >= 3 Then
            If Not LooksLikeDataRecord(fields) Then
                followers = 0
                k = r + 1
                Do While k <= records.count And followers < HEADING_SEARCH_LINES
                    nextFields = SplitCSVLine(CStr(records(k)), sep)
                    If UBound(nextFields) - LBound(nextFields) + 1 <> fieldCount Then Exit Do
                    If Not LooksLikeDataRecord(nextFields) Then Exit Do
                    followers = followers + 1
                    k = k + 1
                Loop
                qualifies = (followers >= 2)
                If followers = 1 And r + 1 = records.count Then qualifies = True
                If qualifies And followers > bestFollowers Then
                    bestRecord = r
                    bestFollowers = followers
                    separatorOut = sep
                End If
            End If
        End If
    Next r

    If bestRecord > 0 Then
        Debug.Print "FindHeadingByShape: record " & bestRecord & " is taken as the heading line (" & _
                    bestFollowers & " records after it look like data)."
    End If
    FindHeadingByShape = bestRecord
End Function

' The heading words each mapped field is recognized by.  Date, amount,
' debit, credit and description match a whole heading first and part of a
' heading second; the check number and the bank's reference ID match a
' whole heading only, because a part match ("Paid In" holds "id") would
' make a wrong column hide real rows as duplicates.
Private Function DateHeadingPatterns() As Variant
    DateHeadingPatterns = Array("date", "trans date", "transaction date", "posted date", _
                                "post date", "posting date", "booking date", "value date")
End Function

Private Function AmountHeadingPatterns() As Variant
    AmountHeadingPatterns = Array("amount", "sum", "total", "transaction amount")
End Function

Private Function DebitHeadingPatterns() As Variant
    DebitHeadingPatterns = Array("debit", "charge", "charges", "withdrawal", "withdrawals", _
                                 "paid out", "money out")
End Function

Private Function CreditHeadingPatterns() As Variant
    CreditHeadingPatterns = Array("credit", "credits", "payment", "deposit", "deposits", _
                                  "paid in", "money in")
End Function

Private Function DescriptionHeadingPatterns() As Variant
    DescriptionHeadingPatterns = Array("description", "payee", "memo", "narrative", "details", _
                                       "name", "merchant", "transaction description")
End Function

Private Function CheckHeadingPatterns() As Variant
    CheckHeadingPatterns = Array("check", "check no", "check number", "check #", "check num", _
                                 "cheque", "cheque no", "cheque number", "chk", "chk no")
End Function

Private Function RefIDHeadingPatterns() As Variant
    RefIDHeadingPatterns = Array("reference", "reference number", "reference no", "reference id", _
                                 "ref", "ref no", "ref number", "ref id", "fitid", _
                                 "transaction id", "id", "transaction number", "confirmation number")
End Function

'----------------------------------------------------------------------------
' ParseCSVFile - Reads the CSV, finds its heading line and separator,
' applies and completes the column mapping, and returns the parsed rows
' (a Collection of Scripting.Dictionary items) or Nothing when the file
' cannot be read yet (a status line has then been written).
'----------------------------------------------------------------------------
Private Function ParseCSVFile(ByVal filePath As String, ByVal accountID As String, _
                              ByVal signMode As String) As Collection
    Dim ws As Worksheet
    Dim records As Collection
    Dim recordLines As Collection
    Dim headers() As String
    Dim fields() As String
    Dim transactions As New Collection
    Dim trans As Object
    Dim i As Long
    Dim isHeaderless As Boolean
    Dim startRecord As Long
    Dim separator As String
    Dim headingRecord As Long
    Dim fileLines() As String
    Dim errNum As Long
    Dim errDesc As String

    On Error GoTo ParseError

    Set ws = GetImportSheet()
    Debug.Print "ParseCSVFile: START - " & filePath

    fileLines = SplitTextLines(ReadTextFile(filePath))
    ReadCSVRecords fileLines, records, recordLines
    Debug.Print "ParseCSVFile: " & records.count & " records"

    If records.count = 0 Then
        SetStatus ws, "That file is empty.", modFinance.SEV_ERROR
        Set ParseCSVFile = Nothing
        Exit Function
    End If

    ' --- The heading line, the separator and the lines above the heading ---
    headingRecord = FindHeadingRecord(records, separator)
    Dim firstLineFields() As String
    If headingRecord > 0 Then
        isHeaderless = False
        headers = SplitCSVLine(CStr(records(headingRecord)), separator)
        startRecord = headingRecord + 1
        mSkippedHeaderLines = CLng(recordLines(headingRecord)) - 1
    Else
        ' No heading line found by its words: the first record is data when
        ' its fields look like a date and a number, and the mapping is
        ' positional.
        separator = DetectSeparator(CStr(records(1)))
        firstLineFields = SplitCSVLine(CStr(records(1)), separator)
        isHeaderless = DetectHeaderlessCSV(firstLineFields)
        If Not isHeaderless Then
            ' Headings in words the reader does not know (another language):
            ' the record with three filled fields or more just above the
            ' longest run of records that look like data, with as many fields,
            ' is the heading line, and the lines above it are passed over.
            ' Without one, the first record is taken as the headings. Either
            ' way the user maps the columns.
            headingRecord = FindHeadingByShape(records, separator)
            If headingRecord > 0 Then
                headers = SplitCSVLine(CStr(records(headingRecord)), separator)
                startRecord = headingRecord + 1
                mSkippedHeaderLines = CLng(recordLines(headingRecord)) - 1
            Else
                headers = firstLineFields
                startRecord = 2
                mSkippedHeaderLines = CLng(recordLines(1)) - 1
            End If
        Else
            startRecord = 1
            mSkippedHeaderLines = CLng(recordLines(1)) - 1
        End If
    End If
    Debug.Print "ParseCSVFile: heading record " & headingRecord & ", separator '" & separator & _
                "', headerless " & isHeaderless & ", skipped lines " & mSkippedHeaderLines

    ' A saved positional mapping ("Column 3") also marks a file as headerless.
    Dim profileMapDate As String
    profileMapDate = Trim$(Nz(ws.Range("Import_MapDate").Value, ""))
    If Left$(profileMapDate, 7) = "Column " Then
        isHeaderless = True
        If headingRecord = 0 Then startRecord = 1
    End If

    ' --- Mapping cells: the dropdowns list this file's headings; a saved or
    ' typed value is kept, "(none)" is kept, and only a blank cell is filled
    ' by detection below.
    Dim savedMapDate As String, savedMapAmount As String, savedMapPayee As String
    Dim savedMapCheckNum As String, savedMapRefID As String
    Dim savedMapDebit As String, savedMapCredit As String
    savedMapDate = Nz(ws.Range("Import_MapDate").Value, "")
    savedMapAmount = Nz(ws.Range("Import_MapAmount").Value, "")
    savedMapPayee = Nz(ws.Range("Import_MapPayee").Value, "")
    savedMapCheckNum = Nz(ws.Range("Import_MapCheckNum").Value, "")
    savedMapRefID = Nz(ws.Range("Import_MapRefID").Value, "")
    savedMapDebit = Nz(ws.Range("Import_MapDebit").Value, "")
    savedMapCredit = Nz(ws.Range("Import_MapCredit").Value, "")

    If isHeaderless Then
        firstLineFields = SplitCSVLine(CStr(records(startRecord)), separator)
        Dim fieldCount As Long
        fieldCount = UBound(firstLineFields) - LBound(firstLineFields) + 1
        ReDim headers(0 To fieldCount - 1)
        For i = 0 To fieldCount - 1
            headers(i) = "Col " & (i + 1) & " (" & PreviewText(firstLineFields(i)) & ")"
        Next i
        PopulateColumnMappingDropdowns ws, headers

        ' A stored "Column N" shows as "Col N (preview)" for this file.
        ws.Range("Import_MapDate").Value = ColumnToPreview(savedMapDate, firstLineFields)
        ws.Range("Import_MapAmount").Value = ColumnToPreview(savedMapAmount, firstLineFields)
        ws.Range("Import_MapPayee").Value = ColumnToPreview(savedMapPayee, firstLineFields)
        ws.Range("Import_MapCheckNum").Value = ColumnToPreview(savedMapCheckNum, firstLineFields)
        ws.Range("Import_MapRefID").Value = ColumnToPreview(savedMapRefID, firstLineFields)
        ws.Range("Import_MapDebit").Value = ColumnToPreview(savedMapDebit, firstLineFields)
        ws.Range("Import_MapCredit").Value = ColumnToPreview(savedMapCredit, firstLineFields)

        If Trim$(Nz(ws.Range("Import_MapDate").Value, "")) = "" Then
            SetStatus ws, "This file has no column headings:  " & _
                          modFinance.CountText(fieldCount, "column", "columns") & ", " & _
                          modFinance.CountText(records.count - startRecord + 1, "row", "rows") & _
                          ".  Set the column mapping above; " & _
                          "the file reloads as you map.", modFinance.SEV_INFO
            Set ParseCSVFile = Nothing
            Exit Function
        End If
    Else
        Debug.Print "ParseCSVFile: Headers = " & Join(headers, " | ")
        PopulateColumnMappingDropdowns ws, headers
    End If

    ' --- Resolve column mappings ---
    Dim mapDate As String, mapAmount As String, mapPayee As String
    Dim mapCheckNum As String, mapRefID As String
    Dim mapDebit As String, mapCredit As String

    mapDate = Nz(ws.Range("Import_MapDate").Value, "")
    mapAmount = Nz(ws.Range("Import_MapAmount").Value, "")
    mapPayee = Nz(ws.Range("Import_MapPayee").Value, "")
    mapCheckNum = Nz(ws.Range("Import_MapCheckNum").Value, "")
    mapRefID = Nz(ws.Range("Import_MapRefID").Value, "")
    mapDebit = Nz(ws.Range("Import_MapDebit").Value, "")
    mapCredit = Nz(ws.Range("Import_MapCredit").Value, "")

    ' A saved mapping may name a column this file does not have (the bank
    ' changed its headings, or the mapping came from another account): such
    ' a value is dropped and worked out again, and the status line says so.
    If Not isHeaderless Then
        DropMissingHeading headers, mapDate
        DropMissingHeading headers, mapAmount
        DropMissingHeading headers, mapDebit
        DropMissingHeading headers, mapCredit
        DropMissingHeading headers, mapPayee
        DropMissingHeading headers, mapCheckNum
        DropMissingHeading headers, mapRefID
    End If

    Dim hasDualColumns As Boolean
    hasDualColumns = IsMapped(mapDebit) Or IsMapped(mapCredit)

    ' Detection fills blank cells only; a typed value and "(none)" are kept.
    If Not isHeaderless Then
        If mapDate = "" Then mapDate = AutoDetectColumn(headers, DateHeadingPatterns())
        If Not hasDualColumns Then
            If mapAmount = "" Then mapAmount = AutoDetectColumn(headers, AmountHeadingPatterns())
        End If
        If Not IsMapped(mapAmount) Then
            If mapDebit = "" Then mapDebit = AutoDetectColumn(headers, DebitHeadingPatterns())
            If mapCredit = "" Then mapCredit = AutoDetectColumn(headers, CreditHeadingPatterns())
            If IsMapped(mapDebit) Or IsMapped(mapCredit) Then hasDualColumns = True
        End If
        If mapPayee = "" Then mapPayee = AutoDetectColumn(headers, DescriptionHeadingPatterns())
        If mapCheckNum = "" Then mapCheckNum = AutoDetectWholeHeading(headers, CheckHeadingPatterns())
        If mapRefID = "" Then mapRefID = AutoDetectWholeHeading(headers, RefIDHeadingPatterns())
    End If

    ' Write the resolved values back so the user sees them (a dropped
    ' saved value that detection could not replace leaves its cell blank).
    ws.Range("Import_MapDate").Value = mapDate
    ws.Range("Import_MapAmount").Value = mapAmount
    ws.Range("Import_MapDebit").Value = mapDebit
    ws.Range("Import_MapCredit").Value = mapCredit
    ws.Range("Import_MapPayee").Value = mapPayee
    ws.Range("Import_MapCheckNum").Value = mapCheckNum
    ws.Range("Import_MapRefID").Value = mapRefID

    Debug.Print "ParseCSVFile: mapDate='" & mapDate & "' mapAmount='" & mapAmount & _
                "' mapPayee='" & mapPayee & "' debit='" & mapDebit & "' credit='" & mapCredit & "'"

    ' Validate required mappings
    If Not IsMapped(mapDate) Then
        SetStatus ws, "Map the Date column above; the file reloads automatically.", modFinance.SEV_ERROR
        Set ParseCSVFile = Nothing
        Exit Function
    End If
    If Not IsMapped(mapAmount) And Not hasDualColumns Then
        SetStatus ws, "Map the Amount column above; the file reloads automatically.", modFinance.SEV_ERROR
        Set ParseCSVFile = Nothing
        Exit Function
    End If

    ' --- The amount and date settings ---
    Dim decimalMark As String, dateOrder As String
    decimalMark = CurrentDecimalMark(ws)
    dateOrder = CurrentDateOrder(ws)

    ' --- Find column indices ---
    Dim idxDate As Long, idxAmount As Long, idxPayee As Long
    Dim idxCheckNum As Long, idxRefID As Long
    Dim idxDebit As Long, idxCredit As Long

    idxDate = FindHeaderIndex(headers, mapDate)
    idxAmount = FindHeaderIndex(headers, mapAmount)
    idxPayee = FindHeaderIndex(headers, mapPayee)
    idxCheckNum = FindHeaderIndex(headers, mapCheckNum)
    idxRefID = FindHeaderIndex(headers, mapRefID)
    idxDebit = FindHeaderIndex(headers, mapDebit)
    idxCredit = FindHeaderIndex(headers, mapCredit)

    Debug.Print "ParseCSVFile: idxDate=" & idxDate & " idxAmount=" & idxAmount & _
                " idxPayee=" & idxPayee & " records " & startRecord & " to " & records.count

    ' --- Parse each data record ---
    Dim accountClass As String
    accountClass = modFinance.GetAccountClass(accountID)

    Dim rawAmount As Double
    Dim normalizedAmount As Double
    Dim normalizedType As String
    Dim fileLine As Long
    Dim parsedDate As Variant
    Dim hasAmount As Boolean

    For i = startRecord To records.count
        fields = SplitCSVLine(CStr(records(i)), separator)
        fileLine = CLng(recordLines(i))

        ' A record with no field at all (a stray separator line) is not a row.
        If Len(Trim$(Join(fields, ""))) = 0 Then GoTo NextRecord

        Set trans = CreateObject("Scripting.Dictionary")
        trans("FileLine") = fileLine

        ' Date
        parsedDate = Empty
        If idxDate >= 0 And idxDate <= UBound(fields) Then
            parsedDate = ParseDateText(fields(idxDate), dateOrder)
        End If
        If IsEmpty(parsedDate) Then
            NoteLeftOutRow mBadDateCount, mBadDateLines, fileLine
            GoTo NextRecord
        End If
        trans("TransDate") = parsedDate

        ' Amount -> single column or dual debit/credit
        hasAmount = False
        If hasDualColumns Then
            Dim debitVal As Double
            Dim creditVal As Double
            Dim gotDebit As Boolean, gotCredit As Boolean
            Dim debitDiffers As Boolean, creditDiffers As Boolean
            debitVal = 0
            creditVal = 0
            gotDebit = False
            gotCredit = False
            debitDiffers = False
            creditDiffers = False
            If idxDebit >= 0 And idxDebit <= UBound(fields) Then
                gotDebit = TryParseAmount(fields(idxDebit), decimalMark, debitVal, debitDiffers)
            End If
            If idxCredit >= 0 And idxCredit <= UBound(fields) Then
                gotCredit = TryParseAmount(fields(idxCredit), decimalMark, creditVal, creditDiffers)
            End If
            If gotDebit And Abs(debitVal) > 0 Then
                trans("Amount") = Abs(debitVal)
                trans("TransType") = "Charge"
                trans("RawAmount") = -Abs(debitVal)
                hasAmount = True
                If debitDiffers Then mMarkDiffersCount = mMarkDiffersCount + 1
            ElseIf gotCredit And Abs(creditVal) > 0 Then
                trans("Amount") = Abs(creditVal)
                trans("TransType") = "Credit"
                trans("RawAmount") = Abs(creditVal)
                hasAmount = True
                If creditDiffers Then mMarkDiffersCount = mMarkDiffersCount + 1
            End If
        Else
            If idxAmount >= 0 And idxAmount <= UBound(fields) Then
                Dim amountDiffers As Boolean
                amountDiffers = False
                If TryParseAmount(fields(idxAmount), decimalMark, rawAmount, amountDiffers) Then
                    If rawAmount <> 0 Then
                        NormalizeSign rawAmount, accountClass, signMode, normalizedAmount, normalizedType
                        trans("Amount") = normalizedAmount
                        trans("TransType") = normalizedType
                        trans("RawAmount") = rawAmount
                        hasAmount = True
                        If amountDiffers Then mMarkDiffersCount = mMarkDiffersCount + 1
                    End If
                End If
            End If
        End If
        If Not hasAmount Then
            NoteLeftOutRow mNoAmountCount, mNoAmountLines, fileLine
            GoTo NextRecord
        End If

        ' Description (the bank's text; embedded line breaks become spaces)
        If idxPayee >= 0 And idxPayee <= UBound(fields) Then
            trans("PayeeName") = CleanBankText(fields(idxPayee))
        Else
            trans("PayeeName") = ""
        End If

        ' Check number
        If idxCheckNum >= 0 And idxCheckNum <= UBound(fields) Then
            trans("CheckNumber") = Trim$(fields(idxCheckNum))
        Else
            trans("CheckNumber") = ""
        End If

        ' Bank reference ID
        If idxRefID >= 0 And idxRefID <= UBound(fields) Then
            trans("BankRefID") = Trim$(fields(idxRefID))
        Else
            trans("BankRefID") = ""
        End If

        trans("Status") = "New"
        transactions.Add trans

NextRecord:
    Next i

    Debug.Print "ParseCSVFile: Parsed " & transactions.count & " transactions from " & records.count & " records"

    Set ParseCSVFile = transactions
    Exit Function

ParseError:
    errNum = Err.Number
    errDesc = Err.description
    SetStatus ws, "That CSV file couldn't be read.  Check the file and column mapping, then try again.", modFinance.SEV_ERROR
    Debug.Print "ParseCSVFile ERROR: " & errNum & " - " & errDesc
    Set ParseCSVFile = Nothing
End Function

'----------------------------------------------------------------------------
' DropMissingHeading - Blanks a mapping value that names a heading this
' file does not have, and notes it for the status line.  "" and "(none)"
' name nothing and are kept.
'----------------------------------------------------------------------------
Private Sub DropMissingHeading(headers() As String, ByRef mappingValue As String)
    If Not IsMapped(mappingValue) Then Exit Sub
    If FindHeaderIndex(headers, mappingValue) = -1 Then
        Debug.Print "ParseCSVFile: the saved mapping names '" & mappingValue & _
                    "', which this file does not have; worked out again."
        mappingValue = ""
        mMappingRedone = True
    End If
End Sub

'----------------------------------------------------------------------------
' IsMapped - True for a mapping value that names a column ("" and "(none)"
' do not).
'----------------------------------------------------------------------------
Private Function IsMapped(ByVal mappingValue As String) As Boolean
    Dim t As String
    t = Trim$(mappingValue)
    IsMapped = (t <> "" And LCase$(t) <> LCase$(MAP_NONE))
End Function

'----------------------------------------------------------------------------
' PreviewText - The first characters of a field, for a positional heading.
'----------------------------------------------------------------------------
Private Function PreviewText(ByVal fieldText As String) As String
    Dim preview As String
    preview = Trim$(fieldText)
    If Len(preview) = 0 Then
        preview = "empty"
    ElseIf Len(preview) > 15 Then
        preview = Left$(preview, 15) & "..."
    End If
    PreviewText = preview
End Function

'----------------------------------------------------------------------------
' CleanBankText - Trims a bank's text field and collapses line breaks and
' runs of spaces inside it.
'----------------------------------------------------------------------------
Private Function CleanBankText(ByVal rawText As String) As String
    Dim t As String
    t = Trim$(rawText)
    t = Replace(t, vbCr, " ")
    t = Replace(t, vbLf, " ")
    t = Replace(t, vbTab, " ")
    Do While InStr(t, "  ") > 0
        t = Replace(t, "  ", " ")
    Loop
    CleanBankText = t
End Function

'----------------------------------------------------------------------------
' NoteLeftOutRow - Counts a row the load leaves out and keeps the first few
' file line numbers for the status line.
'----------------------------------------------------------------------------
Private Sub NoteLeftOutRow(ByRef counter As Long, ByRef lineList As String, ByVal fileLine As Long)
    counter = counter + 1
    If counter <= LEFT_OUT_LINES_NAMED Then
        If lineList <> "" Then lineList = lineList & ", "
        lineList = lineList & CStr(fileLine)
    End If
End Sub

'----------------------------------------------------------------------------
' DetectHeaderlessCSV
' Checks if the first row of a CSV looks like data rather than headers.
' Returns True if headerless (first row is data).
'----------------------------------------------------------------------------
Private Function DetectHeaderlessCSV(firstLineFields() As String) As Boolean
    Dim i As Long
    Dim dateCount As Long
    Dim numCount As Long
    Dim fieldVal As String
    Dim parsedDate As Variant
    Dim parsedAmount As Double

    dateCount = 0
    numCount = 0

    For i = LBound(firstLineFields) To UBound(firstLineFields)
        fieldVal = Trim$(firstLineFields(i))
        If fieldVal = "" Then GoTo NextField

        ' A date in any of the three orders counts as a date.
        parsedDate = ParseDateText(fieldVal, DATE_ORDER_MDY)
        If IsEmpty(parsedDate) Then parsedDate = ParseDateText(fieldVal, DATE_ORDER_DMY)
        If IsEmpty(parsedDate) Then parsedDate = ParseDateText(fieldVal, DATE_ORDER_YMD)
        If Not IsEmpty(parsedDate) Then
            dateCount = dateCount + 1
            GoTo NextField
        End If

        ' A field that reads as a number with either decimal mark counts.
        If TryParseAmount(fieldVal, ".", parsedAmount) Then
            numCount = numCount + 1
            GoTo NextField
        End If

NextField:
    Next i

    ' A first row with both a date-like and a number-like field is data;
    ' real headings (Date, Amount, Description) read as neither.
    DetectHeaderlessCSV = (dateCount >= 1 And numCount >= 1)
End Function

' ===========================================================================
' AMOUNTS AND DATES
' ===========================================================================

'----------------------------------------------------------------------------
' TryParseAmount - Reads an amount written the bank's way.  decimalMark is
' "." or ",".  Handles currency symbols, thousands separators, a leading or
' trailing minus, parentheses, and a trailing CR (money in) or DR (money
' out).  Returns False when the text holds no number at all.
' What the amount itself shows wins over decimalMark: with a comma and a
' period both present, the rightmost is the decimal mark; a mark that
' appears twice or more groups thousands, so the other one is the decimal
' mark.  One mark, once: it is the decimal mark unless exactly three digits
' follow it (a thousands group looks the same), and then decimalMark
' decides.  markDiffers comes back True when the amount was read by a mark
' other than decimalMark.
'----------------------------------------------------------------------------
Private Function TryParseAmount(ByVal amountText As String, ByVal decimalMark As String, _
                                ByRef amountOut As Double, _
                                Optional ByRef markDiffers As Boolean = False) As Boolean
    Dim t As String
    Dim i As Long
    Dim ch As String
    Dim isNegative As Boolean
    Dim digits As String
    Dim upperText As String

    TryParseAmount = False
    amountOut = 0
    markDiffers = False

    t = Trim$(amountText)
    If t = "" Then Exit Function
    isNegative = False

    ' Trailing CR / DR
    upperText = UCase$(t)
    If Len(t) > 2 Then
        If Right$(upperText, 2) = "DR" Then
            isNegative = True
            t = Trim$(Left$(t, Len(t) - 2))
        ElseIf Right$(upperText, 2) = "CR" Then
            t = Trim$(Left$(t, Len(t) - 2))
        End If
    End If

    ' Parentheses
    If Left$(t, 1) = "(" And Right$(t, 1) = ")" Then
        isNegative = True
        t = Mid$(t, 2, Len(t) - 2)
    End If

    ' A minus before or after the number
    If InStr(t, "-") > 0 Then
        isNegative = True
        t = Replace(t, "-", "")
    End If

    ' Keep the digits and the two marks only (currency symbols and spaces go)
    digits = ""
    For i = 1 To Len(t)
        ch = Mid$(t, i, 1)
        If ch Like "[0-9]" Or ch = "." Or ch = "," Then digits = digits & ch
    Next i
    If digits = "" Then Exit Function

    ' The amount's own marks decide where they can (see the heading)
    Dim commaCount As Long, periodCount As Long
    Dim markSetting As String
    markSetting = IIf(decimalMark = ",", ",", ".")
    commaCount = Len(digits) - Len(Replace(digits, ",", ""))
    periodCount = Len(digits) - Len(Replace(digits, ".", ""))
    If commaCount > 0 And periodCount > 0 Then
        decimalMark = IIf(InStrRev(digits, ",") > InStrRev(digits, "."), ",", ".")
    ElseIf commaCount > 1 Then
        decimalMark = "."
    ElseIf periodCount > 1 Then
        decimalMark = ","
    ElseIf commaCount + periodCount = 1 Then
        ' One mark, once: only three digits after it can be a thousands group
        Dim onlyMark As String, afterMark As Long
        onlyMark = IIf(commaCount = 1, ",", ".")
        afterMark = Len(digits) - InStr(digits, onlyMark)
        If afterMark > 0 And afterMark <> 3 Then decimalMark = onlyMark
    End If
    markDiffers = (decimalMark <> markSetting)

    ' The other mark groups thousands; the decimal mark becomes a period.
    If decimalMark = "," Then
        digits = Replace(digits, ".", "")
        digits = Replace(digits, ",", ".")
    Else
        digits = Replace(digits, ",", "")
    End If

    ' More than one period left (a thousands group written with periods):
    ' the last one is the decimal mark.
    Dim firstDot As Long, lastDot As Long
    firstDot = InStr(digits, ".")
    lastDot = InStrRev(digits, ".")
    Do While firstDot > 0 And firstDot < lastDot
        digits = Left$(digits, firstDot - 1) & Mid$(digits, firstDot + 1)
        firstDot = InStr(digits, ".")
        lastDot = InStrRev(digits, ".")
    Loop

    If Not (digits Like "*[0-9]*") Then Exit Function

    amountOut = val(digits)
    If isNegative Then amountOut = -amountOut
    TryParseAmount = True
End Function

'----------------------------------------------------------------------------
' ParseDateText - Reads a date written the bank's way.  dateOrder is one of
' the Date Order choices.  Eight digits first are YYYYMMDD (a time may
' follow); three numeric parts follow the order (a four-digit first part is
' always the year); a two-digit year is 2000 on.  In text with letters, a
' date written in numbers (eight digits first, or three numbers joined by
' "/", "-" or ".") is still read so (a weekday, AM or PM or a time zone
' beside it changes nothing); otherwise an English month name is read here,
' whatever the computer's language, and any other word is left to Excel,
' which knows the computer's own month names.  So is text that is no date in
' numbers and holds a letter beyond A to Z (a month name in another
' alphabet).  Returns Empty when the text is not a date.
'----------------------------------------------------------------------------
Private Function ParseDateText(ByVal dateText As String, ByVal dateOrder As String) As Variant
    Dim t As String
    Dim i As Long
    Dim ch As String
    Dim parts() As String
    Dim partCount As Long
    Dim current As String
    Dim y As Long, m As Long, d As Long
    Dim result As Date
    Dim englishDate As Variant
    Dim eightDigits As Boolean
    Dim charCode As Long

    ParseDateText = Empty
    t = Trim$(dateText)
    If t = "" Then Exit Function

    ' A date written year first with a time after a T: the date part only.
    If Len(t) >= 11 Then
        If Mid$(t, 11, 1) = "T" And (Left$(t, 10) Like "####[-/]##[-/]##") Then t = Left$(t, 10)
    End If

    ' Words with no numeric date: an English month name is read here, and
    ' any other word (a month in the computer's own language) by Excel.
    ' Words beside a numeric date are passed over below.
    If t Like "*[A-Za-z]*" Then
        If Not HasNumericDate(t) Then
            englishDate = EnglishMonthDate(t, dateOrder)
            If Not IsEmpty(englishDate) Then
                ParseDateText = englishDate
                Exit Function
            End If
            On Error Resume Next
            result = CDate(t)
            If Err.Number = 0 Then ParseDateText = result
            Err.Clear
            On Error GoTo 0
            Exit Function
        End If
    End If

    ' Split on anything that is not a digit.
    ReDim parts(0 To 7)
    partCount = 0
    current = ""
    For i = 1 To Len(t)
        ch = Mid$(t, i, 1)
        If ch Like "[0-9]" Then
            current = current & ch
        ElseIf current <> "" Then
            If partCount > UBound(parts) Then Exit For
            parts(partCount) = current
            partCount = partCount + 1
            current = ""
        End If
    Next i
    If current <> "" And partCount <= UBound(parts) Then
        parts(partCount) = current
        partCount = partCount + 1
    End If

    eightDigits = False
    If partCount >= 1 Then
        If Len(parts(0)) = 8 Then eightDigits = True
    End If
    If eightDigits Then
        y = CLng(Left$(parts(0), 4))
        m = CLng(Mid$(parts(0), 5, 2))
        d = CLng(Right$(parts(0), 2))
    ElseIf partCount >= 3 Then
        If Len(parts(0)) = 4 Then
            y = CLng(parts(0)): m = CLng(parts(1)): d = CLng(parts(2))
        ElseIf dateOrder = DATE_ORDER_DMY Then
            d = CLng(parts(0)): m = CLng(parts(1)): y = CLng(parts(2))
        ElseIf dateOrder = DATE_ORDER_YMD Then
            y = CLng(parts(0)): m = CLng(parts(1)): d = CLng(parts(2))
        Else
            m = CLng(parts(0)): d = CLng(parts(1)): y = CLng(parts(2))
        End If
        If y < 100 Then y = y + 2000
    Else
        GoTo NotNumeric
    End If

    If y < 1900 Or y > 2200 Then GoTo NotNumeric
    If m < 1 Or m > 12 Then GoTo NotNumeric
    If d < 1 Or d > 31 Then GoTo NotNumeric
    result = DateSerial(y, m, d)
    If Month(result) <> m Then GoTo NotNumeric

    ParseDateText = result
    Exit Function

NotNumeric:
    ' A date written in numbers that is not a valid date stays unread, so
    ' the status line asks for the Date Order to be checked. Other text with
    ' a word in another alphabet (a month name in Cyrillic or Greek, for
    ' example) holds no letter A to Z, so it arrives here, and is left to
    ' Excel as any other word is.
    If HasNumericDate(t) Then Exit Function
    For i = 1 To Len(t)
        charCode = AscW(Mid$(t, i, 1))
        If charCode < 0 Or charCode > 127 Then
            On Error Resume Next
            result = CDate(t)
            If Err.Number = 0 Then ParseDateText = result
            Err.Clear
            On Error GoTo 0
            Exit Function
        End If
    Next i
End Function

'----------------------------------------------------------------------------
' HasNumericDate - True when the text holds a date written in numbers,
' whatever words go with it: a first number of eight digits (year, month,
' day), or a first number followed by two more, each joined to the one
' before by a single "/", "-" or ".".
'----------------------------------------------------------------------------
Private Function HasNumericDate(ByVal t As String) As Boolean
    Dim pos As Long
    Dim k As Long
    Dim digitCount As Long

    HasNumericDate = False
    pos = 1
    Do While pos <= Len(t)
        If Mid$(t, pos, 1) Like "[0-9]" Then Exit Do
        pos = pos + 1
    Loop
    If pos > Len(t) Then Exit Function

    For k = 1 To 3
        digitCount = 0
        Do While pos <= Len(t)
            If Not (Mid$(t, pos, 1) Like "[0-9]") Then Exit Do
            digitCount = digitCount + 1
            pos = pos + 1
        Loop
        If digitCount = 0 Then Exit Function
        If k = 1 Then
            If digitCount = 8 Then
                HasNumericDate = True
                Exit Function
            End If
        End If
        If k < 3 Then
            If pos > Len(t) Then Exit Function
            If InStr("/-.", Mid$(t, pos, 1)) = 0 Then Exit Function
            pos = pos + 1
        End If
    Next k
    HasNumericDate = True
End Function

'----------------------------------------------------------------------------
' EnglishMonthDate - A date written with an English month name ("05 Mar
' 2026", "March 5, 2026 10:30 AM", "05-Mar-26"), or Empty.  The year is the
' first four-digit number and the day the first number of one or two
' digits; with no four-digit number, the first two numbers are the day and
' the two-digit year (the year first when the Date Order is year first and
' it comes before the month).  The numbers of a time (10:30, 12:00:00) are
' passed over.
'----------------------------------------------------------------------------
Private Function EnglishMonthDate(ByVal t As String, ByVal dateOrder As String) As Variant
    Dim tokText(1 To 40) As String
    Dim tokIsNum(1 To 40) As Boolean
    Dim tokCount As Long
    Dim wordSoFar As String
    Dim soFarIsNum As Boolean
    Dim ch As String
    Dim chIsNum As Boolean
    Dim chIsLetter As Boolean
    Dim i As Long
    Dim k As Long
    Dim m As Long
    Dim monthAt As Long
    Dim yearAt As Long
    Dim dayAt As Long
    Dim firstNum As Long
    Dim secondNum As Long
    Dim y As Long
    Dim d As Long
    Dim result As Date

    EnglishMonthDate = Empty

    ' The numbers of a time are neither the day nor the year: the digits on
    ' each side of every colon are blanked first.
    For i = 1 To Len(t)
        If Mid$(t, i, 1) = ":" Then
            k = i - 1
            Do While k >= 1
                If Not (Mid$(t, k, 1) Like "[0-9]") Then Exit Do
                Mid$(t, k, 1) = " "
                k = k - 1
            Loop
            k = i + 1
            Do While k <= Len(t)
                If Not (Mid$(t, k, 1) Like "[0-9]") Then Exit Do
                Mid$(t, k, 1) = " "
                k = k + 1
            Loop
        End If
    Next i

    ' Words and numbers, in order; every other character separates them.
    t = t & " "
    wordSoFar = ""
    For i = 1 To Len(t)
        ch = Mid$(t, i, 1)
        chIsNum = (ch Like "[0-9]")
        chIsLetter = (ch Like "[A-Za-z]")
        If wordSoFar <> "" Then
            If Not ((chIsNum And soFarIsNum) Or (chIsLetter And Not soFarIsNum)) Then
                If tokCount < 40 Then
                    tokCount = tokCount + 1
                    tokText(tokCount) = wordSoFar
                    tokIsNum(tokCount) = soFarIsNum
                End If
                wordSoFar = ""
            End If
        End If
        If chIsNum Or chIsLetter Then
            wordSoFar = wordSoFar & ch
            soFarIsNum = chIsNum
        End If
    Next i

    For k = 1 To tokCount
        If Not tokIsNum(k) Then
            m = EnglishMonthNumber(tokText(k))
            If m > 0 Then
                monthAt = k
                Exit For
            End If
        End If
    Next k
    If m = 0 Then Exit Function

    For k = 1 To tokCount
        If tokIsNum(k) Then
            If Len(tokText(k)) = 4 Then
                If yearAt = 0 Then yearAt = k
            ElseIf Len(tokText(k)) <= 2 Then
                If firstNum = 0 Then
                    firstNum = k
                ElseIf secondNum = 0 Then
                    secondNum = k
                End If
            End If
        End If
    Next k

    If yearAt > 0 Then
        dayAt = firstNum
    ElseIf firstNum > 0 And secondNum > 0 Then
        If dateOrder = DATE_ORDER_YMD And firstNum < monthAt Then
            yearAt = firstNum
            dayAt = secondNum
        Else
            dayAt = firstNum
            yearAt = secondNum
        End If
    End If
    If yearAt = 0 Or dayAt = 0 Then Exit Function

    y = CLng(tokText(yearAt))
    d = CLng(tokText(dayAt))
    If y < 100 Then y = y + 2000
    If y < 1900 Or y > 2200 Then Exit Function
    If d < 1 Or d > 31 Then Exit Function
    result = DateSerial(y, m, d)
    If Month(result) <> m Then Exit Function
    EnglishMonthDate = result
End Function

'----------------------------------------------------------------------------
' EnglishMonthNumber - 1 to 12 for an English month name, whole or in its
' first three letters (and "Sept"), whatever the capitals; else 0.
'----------------------------------------------------------------------------
Private Function EnglishMonthNumber(ByVal word As String) As Long
    Dim w As String
    Dim monthNames As Variant
    Dim k As Long

    EnglishMonthNumber = 0
    w = LCase$(word)
    If Len(w) < 3 Then Exit Function
    monthNames = Array("january", "february", "march", "april", "may", "june", "july", _
                       "august", "september", "october", "november", "december")
    For k = 0 To 11
        If w = Left$(monthNames(k), 3) Or w = monthNames(k) Then
            EnglishMonthNumber = k + 1
            Exit Function
        End If
    Next k
    If w = "sept" Then EnglishMonthNumber = 9
End Function

'----------------------------------------------------------------------------
' CurrentDecimalMark / CurrentDateOrder - The mapping card's settings as the
' reader needs them; a blank cell means the computer's own setting.
'----------------------------------------------------------------------------
Private Function CurrentDecimalMark(ws As Worksheet) As String
    Dim choice As String
    choice = Trim$(Nz(CellValueByName(ws, "Import_DecimalMark"), ""))
    If choice = "" Then choice = ComputerDecimalMark()
    If choice = DECIMAL_COMMA Then
        CurrentDecimalMark = ","
    Else
        CurrentDecimalMark = "."
    End If
End Function

Private Function CurrentDateOrder(ws As Worksheet) As String
    Dim choice As String
    choice = Trim$(Nz(CellValueByName(ws, "Import_DateOrder"), ""))
    If choice = "" Then choice = ComputerDateOrder()
    CurrentDateOrder = choice
End Function

' The computer's own settings, as the two dropdown texts.
Private Function ComputerDecimalMark() As String
    If CStr(Application.International(xlDecimalSeparator)) = "," Then
        ComputerDecimalMark = DECIMAL_COMMA
    Else
        ComputerDecimalMark = DECIMAL_PERIOD
    End If
End Function

Private Function ComputerDateOrder() As String
    Select Case CLng(Application.International(xlDateOrder))
        Case 1
            ComputerDateOrder = DATE_ORDER_DMY
        Case 2
            ComputerDateOrder = DATE_ORDER_YMD
        Case Else
            ComputerDateOrder = DATE_ORDER_MDY
    End Select
End Function

'----------------------------------------------------------------------------
' CellValueByName / SetCellByName - Read or write a named cell that the
' sheet may not carry yet; a missing name is reported, never an error.
'----------------------------------------------------------------------------
Private Function CellValueByName(ws As Worksheet, ByVal cellName As String) As Variant
    Dim rng As Range
    Set rng = modFinance.NamedRangeOrNothing(cellName)
    If rng Is Nothing Then
        Debug.Print "modImport: named cell '" & cellName & "' is not defined; read as blank."
        CellValueByName = ""
    Else
        CellValueByName = rng.MergeArea.Cells(1, 1).Value
    End If
End Function

Private Sub SetCellByName(ws As Worksheet, ByVal cellName As String, ByVal newValue As Variant)
    Dim rng As Range
    Set rng = modFinance.NamedRangeOrNothing(cellName)
    If rng Is Nothing Then
        Debug.Print "modImport: named cell '" & cellName & "' is not defined; not written."
    Else
        rng.MergeArea.Cells(1, 1).Value = newValue
    End If
End Sub

' ===========================================================================
' OFX PARSING
' ===========================================================================

'----------------------------------------------------------------------------
' ParseOFXFile - Parses an OFX/QFX file (SGML, not always well-formed XML).
' The file may hold more than one account's statement; the Account in
' File field chooses which one loads.  Returns the chosen statement's rows,
' or Nothing when the file cannot be read (a status line is then written).
'----------------------------------------------------------------------------
Private Function ParseOFXFile(ByVal filePath As String, ByVal accountID As String, _
                              ByVal signMode As String) As Collection
    Dim ws As Worksheet
    Dim fileContent As String
    Dim statements As Collection
    Dim chosen As Object
    Dim errNum As Long
    Dim errDesc As String

    On Error GoTo ParseError

    Set ws = GetImportSheet()

    fileContent = ReadTextFile(filePath, True)
    If Len(Trim$(fileContent)) = 0 Then
        SetStatus ws, "That file is empty.", modFinance.SEV_ERROR
        Set ParseOFXFile = Nothing
        Exit Function
    End If

    Set statements = SplitOFXStatements(fileContent)
    If statements.count = 0 Then
        SetStatus ws, "That OFX/QFX file holds no transactions.", modFinance.SEV_ERROR
        Set ParseOFXFile = Nothing
        Exit Function
    End If

    Set chosen = ChooseOFXStatement(ws, statements, accountID)

    Set ParseOFXFile = ParseOFXTransactions(ws, CStr(chosen("Block")), accountID, signMode)
    Exit Function

ParseError:
    errNum = Err.Number
    errDesc = Err.description
    SetStatus ws, "That OFX/QFX file couldn't be read.  Check the file, then try again.", modFinance.SEV_ERROR
    Debug.Print "ParseOFXFile error: " & errNum & " - " & errDesc
    Set ParseOFXFile = Nothing
End Function

'----------------------------------------------------------------------------
' SplitOFXStatements - One item per statement in the file (a bank statement
' or a credit card statement), each a Scripting.Dictionary with the
' account number the file names ("AcctID"), the statement text ("Block")
' and its transaction count ("Rows").  A file with no statement wrapper
' is one unnamed statement.
'----------------------------------------------------------------------------
Private Function SplitOFXStatements(ByVal fileContent As String) As Collection
    Dim result As New Collection
    Dim upperText As String
    Dim pos As Long, nextPos As Long, endPos As Long
    Dim blockText As String
    Dim stmt As Object
    Dim startTags As Variant
    Dim i As Long
    Dim candidate As Long

    upperText = UCase$(fileContent)
    startTags = Array("<STMTRS>", "<CCSTMTRS>")

    pos = NextOFXStart(upperText, 1, startTags)
    If pos = 0 Then
        If InStr(1, upperText, "<STMTTRN>") > 0 Then
            Set stmt = CreateObject("Scripting.Dictionary")
            stmt("AcctID") = ""
            stmt("Block") = fileContent
            stmt("Rows") = CountOFXTransactions(upperText)
            result.Add stmt
        End If
        Set SplitOFXStatements = result
        Exit Function
    End If

    Do While pos > 0
        nextPos = NextOFXStart(upperText, pos + 1, startTags)
        endPos = Len(fileContent) + 1
        For i = LBound(startTags) To UBound(startTags)
            candidate = InStr(pos, upperText, Replace(CStr(startTags(i)), "<", "</"))
            If candidate > 0 And candidate < endPos Then endPos = candidate
        Next i
        If nextPos > 0 And nextPos < endPos Then endPos = nextPos
        blockText = Mid$(fileContent, pos, endPos - pos)

        Set stmt = CreateObject("Scripting.Dictionary")
        stmt("AcctID") = ExtractOFXTag(blockText, "ACCTID")
        stmt("Block") = blockText
        stmt("Rows") = CountOFXTransactions(UCase$(blockText))
        result.Add stmt

        pos = nextPos
    Loop

    Set SplitOFXStatements = result
End Function

' The first position at or after startAt where any of the tags begins.
Private Function NextOFXStart(ByVal upperText As String, ByVal startAt As Long, _
                              ByVal tags As Variant) As Long
    Dim i As Long, p As Long, best As Long
    best = 0
    For i = LBound(tags) To UBound(tags)
        p = InStr(startAt, upperText, CStr(tags(i)))
        If p > 0 Then
            If best = 0 Or p < best Then best = p
        End If
    Next i
    NextOFXStart = best
End Function

Private Function CountOFXTransactions(ByVal upperText As String) As Long
    Dim p As Long, n As Long
    n = 0
    p = InStr(1, upperText, "<STMTTRN>")
    Do While p > 0
        n = n + 1
        p = InStr(p + 9, upperText, "<STMTTRN>")
    Loop
    CountOFXTransactions = n
End Function

'----------------------------------------------------------------------------
' ChooseOFXStatement - Fills the Account in File dropdown with the file's
' accounts and returns the chosen statement: the one the user picked, else
' the one whose number ends like the selected account's Account Number,
' else the first.  Notes a mismatch for the status line.
'----------------------------------------------------------------------------
Private Function ChooseOFXStatement(ws As Worksheet, ByRef statements As Collection, _
                                    ByVal accountID As String) As Object
    Dim i As Long
    Dim labels() As String
    Dim listText As String
    Dim currentChoice As String
    Dim chosenIndex As Long
    Dim acctLastFour As String
    Dim fileLastFour As String
    Dim stmt As Object

    ReDim labels(1 To statements.count)
    listText = ""
    For i = 1 To statements.count
        Set stmt = statements(i)
        labels(i) = OFXStatementLabel(stmt)
        If listText <> "" Then listText = listText & ","
        listText = listText & labels(i)
    Next i
    SetAccountInFileList ws, listText

    acctLastFour = AccountNumberLastFour(accountID)

    ' The user's pick, when it is one of this file's accounts.
    currentChoice = Trim$(Nz(CellValueByName(ws, "Import_AccountInFile"), ""))
    chosenIndex = 0
    For i = 1 To statements.count
        If labels(i) = currentChoice Then chosenIndex = i
    Next i

    ' Else the account whose number ends like the selected account's.
    If chosenIndex = 0 And acctLastFour <> "" Then
        For i = 1 To statements.count
            Set stmt = statements(i)
            fileLastFour = Right$(CStr(stmt("AcctID")), 4)
            If fileLastFour <> "" And fileLastFour = acctLastFour Then
                chosenIndex = i
                Exit For
            End If
        Next i
    End If
    If chosenIndex = 0 Then chosenIndex = 1

    SetCellByName ws, "Import_AccountInFile", labels(chosenIndex)

    mAccountNote = ""
    Set stmt = statements(chosenIndex)
    fileLastFour = Right$(CStr(stmt("AcctID")), 4)
    If fileLastFour <> "" And acctLastFour <> "" And fileLastFour <> acctLastFour Then
        mAccountNote = "This file is for an account ending " & fileLastFour & "; " & _
                       modFinance.GetAccountName(accountID) & " (ending " & acctLastFour & ") is selected."
    End If

    Set ChooseOFXStatement = stmt
End Function

' The dropdown text for one statement: "Ending nnnn (nn rows)".
Private Function OFXStatementLabel(stmt As Object) As String
    Dim acct As String
    acct = CStr(stmt("AcctID"))
    If acct = "" Then
        OFXStatementLabel = "Account not named in the file (" & _
            modFinance.CountText(CLng(stmt("Rows")), "row", "rows") & ")"
    Else
        OFXStatementLabel = "Ending " & Right$(acct, 4) & " (" & _
            modFinance.CountText(CLng(stmt("Rows")), "row", "rows") & ")"
    End If
End Function

' The last four characters of the account's Account Number, or "".
Private Function AccountNumberLastFour(ByVal accountID As String) As String
    Dim tbl As ListObject
    Dim colAcctID As Long, colNumber As Long
    Dim i As Long
    Dim numberText As String

    AccountNumberLastFour = ""
    Set tbl = modFinance.GetTable(modFinance.TBL_ACCOUNTS)
    If tbl Is Nothing Then Exit Function
    colAcctID = tbl.ListColumns("AccountID").Index
    If Not modFinance.TableHasColumn(tbl, "AccountNumber") Then Exit Function
    colNumber = tbl.ListColumns("AccountNumber").Index

    For i = 1 To tbl.ListRows.count
        If CStr(Nz(tbl.ListRows(i).Range.Cells(1, colAcctID).Value, "")) = accountID Then
            numberText = Trim$(CStr(Nz(tbl.ListRows(i).Range.Cells(1, colNumber).Value, "")))
            If Len(numberText) >= 4 Then AccountNumberLastFour = Right$(numberText, 4)
            Exit Function
        End If
    Next i
End Function

'----------------------------------------------------------------------------
' SetAccountInFileList - The Account in File dropdown lists the file's
' accounts; the cell is unlocked so the user can pick one.
'----------------------------------------------------------------------------
Private Sub SetAccountInFileList(ws As Worksheet, ByVal listText As String)
    Dim rng As Range
    Set rng = modFinance.NamedRangeOrNothing("Import_AccountInFile")
    If rng Is Nothing Then
        Debug.Print "modImport: named cell 'Import_AccountInFile' is not defined; the file's accounts are not listed."
        Exit Sub
    End If
    If Len(listText) > 255 Then
        Debug.Print "modImport: the Account in File list is too long for a dropdown; truncated."
        listText = Left$(listText, 255)
        If InStrRev(listText, ",") > 0 Then listText = Left$(listText, InStrRev(listText, ",") - 1)
    End If
    On Error Resume Next
    rng.Validation.Delete
    Err.Clear
    rng.Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertWarning, _
                       Operator:=xlBetween, Formula1:=listText
    If Err.Number <> 0 Then
        Debug.Print "SetAccountInFileList: validation not set: " & Err.Number & " - " & Err.description
        Err.Clear
    Else
        rng.Validation.InCellDropdown = True
        rng.Locked = False
    End If
    On Error GoTo 0
End Sub

'----------------------------------------------------------------------------
' ParseOFXTransactions - The rows of one statement block.
'----------------------------------------------------------------------------
Private Function ParseOFXTransactions(ws As Worksheet, ByVal blockText As String, _
                                      ByVal accountID As String, ByVal signMode As String) As Collection
    Dim transactions As New Collection
    Dim trans As Object
    Dim upperBlock As String
    Dim pos As Long
    Dim endPos As Long
    Dim stmtTrn As String
    Dim accountClass As String
    Dim normalizedAmount As Double
    Dim normalizedType As String
    Dim rowNumber As Long

    accountClass = modFinance.GetAccountClass(accountID)
    upperBlock = UCase$(blockText)
    rowNumber = 0

    pos = 1
    Do
        pos = InStr(pos, upperBlock, "<STMTTRN>")
        If pos = 0 Then Exit Do

        endPos = InStr(pos, upperBlock, "</STMTTRN>")
        If endPos = 0 Then
            endPos = InStr(pos + 9, upperBlock, "<STMTTRN>")
            If endPos = 0 Then endPos = Len(blockText) + 1
        Else
            endPos = endPos + Len("</STMTTRN>")
        End If

        stmtTrn = Mid$(blockText, pos, endPos - pos)
        rowNumber = rowNumber + 1

        Set trans = CreateObject("Scripting.Dictionary")
        trans("FileLine") = rowNumber

        ' FITID (the bank's reference ID)
        trans("BankRefID") = ExtractOFXTag(stmtTrn, "FITID")

        ' Date (DTPOSTED: YYYYMMDD, often followed by a time)
        Dim rawDate As String
        Dim parsedDate As Variant
        rawDate = ExtractOFXTag(stmtTrn, "DTPOSTED")
        parsedDate = Empty
        If Len(rawDate) >= 8 Then parsedDate = ParseDateText(Left$(rawDate, 8), DATE_ORDER_YMD)
        If IsEmpty(parsedDate) Then
            NoteLeftOutRow mBadDateCount, mBadDateLines, rowNumber
            mLeftOutUnit = "transaction"
            GoTo NextTransaction
        End If
        trans("TransDate") = parsedDate

        ' Amount (TRNAMT): a period or a comma may be its decimal mark
        Dim rawAmountStr As String
        Dim rawAmount As Double
        Dim markForOFX As String
        rawAmountStr = ExtractOFXTag(stmtTrn, "TRNAMT")
        ' The rightmost of a comma and a period is the decimal mark.
        markForOFX = "."
        If InStrRev(rawAmountStr, ",") > InStrRev(rawAmountStr, ".") Then markForOFX = ","
        If Not TryParseAmount(rawAmountStr, markForOFX, rawAmount) Then
            NoteLeftOutRow mNoAmountCount, mNoAmountLines, rowNumber
            mLeftOutUnit = "transaction"
            GoTo NextTransaction
        End If
        If rawAmount = 0 Then
            NoteLeftOutRow mNoAmountCount, mNoAmountLines, rowNumber
            mLeftOutUnit = "transaction"
            GoTo NextTransaction
        End If

        ' OFX standard: positive = money in, negative = money out
        Dim effectiveSignMode As String
        If signMode = SIGN_AUTO Then
            effectiveSignMode = SIGN_POSITIVE_IN
        Else
            effectiveSignMode = signMode
        End If
        NormalizeSign rawAmount, accountClass, effectiveSignMode, normalizedAmount, normalizedType
        trans("Amount") = normalizedAmount
        trans("TransType") = normalizedType
        trans("RawAmount") = rawAmount

        ' Description: the payee name, and the memo when it says something else
        Dim nameText As String, memoText As String
        nameText = CleanBankText(ExtractOFXTag(stmtTrn, "NAME"))
        memoText = CleanBankText(ExtractOFXTag(stmtTrn, "MEMO"))
        If nameText = "" Then
            trans("PayeeName") = memoText
        ElseIf memoText = "" Or StrComp(nameText, memoText, vbTextCompare) = 0 Then
            trans("PayeeName") = nameText
        Else
            trans("PayeeName") = nameText & " / " & memoText
        End If

        trans("CheckNumber") = ExtractOFXTag(stmtTrn, "CHECKNUM")
        trans("Status") = "New"
        transactions.Add trans

NextTransaction:
        pos = endPos
    Loop

    Set ParseOFXTransactions = transactions
End Function

'----------------------------------------------------------------------------
' ExtractOFXTag - Extracts the value of an OFX/SGML tag from a text block,
' with the file's entities decoded (&amp; &lt; &gt; &quot; &apos; &#nn;).
'----------------------------------------------------------------------------
Private Function ExtractOFXTag(ByVal block As String, ByVal tagName As String) As String
    Dim startTag As String
    Dim startPos As Long
    Dim endPos As Long
    Dim tagText As String
    Dim upperBlock As String

    upperBlock = UCase$(block)
    startTag = "<" & UCase$(tagName) & ">"
    startPos = InStr(1, upperBlock, startTag)

    If startPos = 0 Then
        ExtractOFXTag = ""
        Exit Function
    End If

    startPos = startPos + Len(startTag)

    ' OFX may or may not have closing tags
    Dim endTag As String
    endTag = "</" & UCase$(tagName) & ">"
    endPos = InStr(startPos, upperBlock, endTag)

    If endPos = 0 Then
        ' No closing tag - read until the next tag or line end
        endPos = InStr(startPos, block, "<")
        If endPos = 0 Then
            endPos = InStr(startPos, block, vbCr)
            If endPos = 0 Then endPos = InStr(startPos, block, vbLf)
            If endPos = 0 Then endPos = Len(block) + 1
        End If
    End If

    tagText = Trim$(Mid$(block, startPos, endPos - startPos))

    ' Remove trailing line breaks
    Do While Len(tagText) > 0
        If Right$(tagText, 1) = vbCr Or Right$(tagText, 1) = vbLf Or Right$(tagText, 1) = " " Then
            tagText = Left$(tagText, Len(tagText) - 1)
        Else
            Exit Do
        End If
    Loop

    ExtractOFXTag = DecodeEntities(tagText)
End Function

'----------------------------------------------------------------------------
' DecodeEntities - Turns the entities a bank's file may carry back into
' the characters they stand for.
'----------------------------------------------------------------------------
Private Function DecodeEntities(ByVal textIn As String) As String
    Dim t As String
    Dim p As Long, q As Long
    Dim codeText As String
    Dim codeValue As Long

    t = textIn
    If InStr(t, "&") = 0 Then
        DecodeEntities = t
        Exit Function
    End If

    t = Replace(t, "&lt;", "<", , , vbTextCompare)
    t = Replace(t, "&gt;", ">", , , vbTextCompare)
    t = Replace(t, "&quot;", """", , , vbTextCompare)
    t = Replace(t, "&apos;", "'", , , vbTextCompare)
    t = Replace(t, "&nbsp;", " ", , , vbTextCompare)

    ' Numeric entities: &#38; and &#x26;
    p = InStr(t, "&#")
    Do While p > 0
        q = InStr(p, t, ";")
        If q = 0 Then Exit Do
        codeText = Mid$(t, p + 2, q - p - 2)
        codeValue = -1
        On Error Resume Next
        If LCase$(Left$(codeText, 1)) = "x" Then
            codeValue = CLng("&H" & Mid$(codeText, 2))
        Else
            codeValue = CLng(codeText)
        End If
        If Err.Number <> 0 Then codeValue = -1
        Err.Clear
        On Error GoTo 0
        If codeValue >= 0 And codeValue < 65536 Then
            t = Left$(t, p - 1) & ChrW(codeValue) & Mid$(t, q + 1)
            p = InStr(p + 1, t, "&#")
        Else
            p = InStr(q, t, "&#")
        End If
    Loop

    ' Last, so the ampersands written as &amp; survive the other decodes.
    t = Replace(t, "&amp;", "&", , , vbTextCompare)
    DecodeEntities = t
End Function

' ===========================================================================
' SIGN NORMALIZATION
' ===========================================================================

'----------------------------------------------------------------------------
' NormalizeSign - Converts raw amount to internal Amount (positive) + TransType
'
' Internal model:
'   Amount always stored positive; TransType indicates direction.
'
' Customer Perspective (most bank exports):
'   Positive = money in  -> Credit
'   Negative = money out -> Charge
'
' Bank Perspective (some institutions):
'   Positive = bank credit (debit to customer) -> Charge
'   Negative = bank debit (credit to customer) -> Credit
'----------------------------------------------------------------------------
Private Sub NormalizeSign(rawAmount As Double, accountClass As String, _
                          signMode As String, ByRef outAmount As Double, _
                          ByRef outType As String)

    outAmount = Abs(rawAmount)

    Select Case signMode
        Case SIGN_POSITIVE_IN, SIGN_AUTO
            ' Positive = money coming in, Negative = money going out
            If rawAmount >= 0 Then
                outType = "Credit"
            Else
                outType = "Charge"
            End If

        Case SIGN_POSITIVE_OUT
            ' Positive = money going out, Negative = money coming in
            If rawAmount >= 0 Then
                outType = "Charge"
            Else
                outType = "Credit"
            End If

        Case Else
            If rawAmount >= 0 Then
                outType = "Credit"
            Else
                outType = "Charge"
            End If
    End Select
End Sub

' ===========================================================================
' SAVED MAPPINGS (one per account)
' ===========================================================================

'----------------------------------------------------------------------------
' LoadMappingProfile - Applies the saved mapping for this account to the
' mapping card; OnFilePathChanged calls it for a CSV file only.  An account
' with no saved mapping of its own starts from another account's at the
' same institution (or a mapping saved by an earlier version, which was
' kept by institution): its column headings and number and date settings
' are used, never its Flip Signs, and the status line says whose mapping
' it was (mBorrowedNote).  The account's own mapping checks Flip Signs only
' the first time it is applied after a change of Account (mFlipSetFor).  A
' blank Decimal Mark or Date Order in the saved row means the computer's
' own setting.
'----------------------------------------------------------------------------
Private Sub LoadMappingProfile(ws As Worksheet, ByVal accountID As String)
    Dim tblProfiles As ListObject
    Dim profileRow As ListRow
    Dim isOwn As Boolean, flipFirstTime As Boolean
    Dim srcName As String

    ' Whatever is found, Flip Signs has now been set for this account
    flipFirstTime = (mFlipSetFor <> accountID)
    mFlipSetFor = accountID
    mBorrowedNote = ""

    On Error Resume Next
    Set tblProfiles = modFinance.GetTable("tbl_ImportProfiles")
    On Error GoTo 0
    If tblProfiles Is Nothing Then Exit Sub
    If tblProfiles.ListRows.count = 0 Then Exit Sub

    Set profileRow = FindProfileRow(tblProfiles, accountID)
    isOwn = Not profileRow Is Nothing
    If profileRow Is Nothing Then
        Set profileRow = FindProfileRowByInstitution(tblProfiles, GetAccountInstitution(accountID))
    End If
    If profileRow Is Nothing Then
        Debug.Print "LoadMappingProfile: no saved mapping for " & accountID
        Exit Sub
    End If

    Dim cellText As String
    Dim colIdx As Long

    ' Flip Signs (an older table may still head the column SignMode): from
    ' the account's own mapping only, and only the first time after a change
    ' of Account; a borrowed mapping is named on the status line instead
    If isOwn Then
        If flipFirstTime Then
            colIdx = ProfileColumn(tblProfiles, "FlipSign")
            If colIdx = 0 Then colIdx = ProfileColumn(tblProfiles, "SignMode")
            If colIdx > 0 Then
                ws.Range("Import_FlipSign").Value = modFinance.IsYesOrTrue(profileRow.Range.Cells(1, colIdx).Value)
            End If
        End If
    Else
        srcName = ""
        colIdx = ProfileColumn(tblProfiles, "AccountID")
        If colIdx > 0 Then
            srcName = Trim$(CStr(Nz(profileRow.Range.Cells(1, colIdx).Value, "")))
            If srcName <> "" Then srcName = modFinance.GetAccountName(srcName)
        End If
        If srcName = "" Then
            colIdx = ProfileColumn(tblProfiles, "InstitutionName")
            If colIdx > 0 Then srcName = Trim$(CStr(Nz(profileRow.Range.Cells(1, colIdx).Value, "")))
        End If
        If srcName = "" Then srcName = "another account"
        mBorrowedNote = "Column headings were set from the saved mapping for " & srcName & _
            ".  Ensure that 'Type' is evaluated correctly; check the 'Flip Signs?' checkbox above if incorrect."
    End If

    ApplyProfileCell tblProfiles, profileRow, "MapDate", ws, "Import_MapDate"
    ApplyProfileCell tblProfiles, profileRow, "MapAmount", ws, "Import_MapAmount"
    ApplyProfileCell tblProfiles, profileRow, "MapDebit", ws, "Import_MapDebit"
    ApplyProfileCell tblProfiles, profileRow, "MapCredit", ws, "Import_MapCredit"
    ApplyProfileCell tblProfiles, profileRow, "MapPayee", ws, "Import_MapPayee"
    ApplyProfileCell tblProfiles, profileRow, "MapCheckNum", ws, "Import_MapCheckNum"
    ApplyProfileCell tblProfiles, profileRow, "MapRefID", ws, "Import_MapRefID"

    colIdx = ProfileColumn(tblProfiles, "DecimalMark")
    If colIdx > 0 Then
        cellText = Trim$(Nz(profileRow.Range.Cells(1, colIdx).Value, ""))
        If cellText <> "" Then SetCellByName ws, "Import_DecimalMark", cellText
    End If
    colIdx = ProfileColumn(tblProfiles, "DateOrder")
    If colIdx > 0 Then
        cellText = Trim$(Nz(profileRow.Range.Cells(1, colIdx).Value, ""))
        If cellText <> "" Then SetCellByName ws, "Import_DateOrder", cellText
    End If

    Debug.Print "LoadMappingProfile: loaded the saved mapping for " & accountID
End Sub

' Copies one saved mapping value to its card cell; a blank saved value
' leaves the cell as it is.
Private Sub ApplyProfileCell(tblProfiles As ListObject, profileRow As ListRow, _
                             ByVal columnName As String, ws As Worksheet, ByVal cellName As String)
    Dim colIdx As Long
    Dim cellText As String
    colIdx = ProfileColumn(tblProfiles, columnName)
    If colIdx = 0 Then Exit Sub
    cellText = Trim$(Nz(profileRow.Range.Cells(1, colIdx).Value, ""))
    If cellText <> "" Then ws.Range(cellName).Value = cellText
End Sub

' The index of a saved-mappings column, or 0 when the table lacks it (an
' older table): the skip is reported, never an error.
Private Function ProfileColumn(tblProfiles As ListObject, ByVal columnName As String) As Long
    ProfileColumn = 0
    If modFinance.TableHasColumn(tblProfiles, columnName) Then
        ProfileColumn = tblProfiles.ListColumns(columnName).Index
    Else
        Debug.Print "modImport: tbl_ImportProfiles has no column '" & columnName & "'; skipped."
    End If
End Function

' The saved-mappings row for an account, or Nothing.
Private Function FindProfileRow(tblProfiles As ListObject, ByVal accountID As String) As ListRow
    Dim colAcct As Long
    Dim profileRow As ListRow
    Set FindProfileRow = Nothing
    If accountID = "" Then Exit Function
    colAcct = ProfileColumn(tblProfiles, "AccountID")
    If colAcct = 0 Then Exit Function
    For Each profileRow In tblProfiles.ListRows
        If CStr(Nz(profileRow.Range.Cells(1, colAcct).Value, "")) = accountID Then
            Set FindProfileRow = profileRow
            Exit Function
        End If
    Next profileRow
End Function

' The first saved-mappings row of an institution, or Nothing.
Private Function FindProfileRowByInstitution(tblProfiles As ListObject, _
                                             ByVal institution As String) As ListRow
    Dim colInst As Long
    Dim profileRow As ListRow
    Set FindProfileRowByInstitution = Nothing
    If Trim$(institution) = "" Then Exit Function
    colInst = ProfileColumn(tblProfiles, "InstitutionName")
    If colInst = 0 Then Exit Function
    For Each profileRow In tblProfiles.ListRows
        If StrComp(Trim$(CStr(Nz(profileRow.Range.Cells(1, colInst).Value, ""))), _
                   Trim$(institution), vbTextCompare) = 0 Then
            Set FindProfileRowByInstitution = profileRow
            Exit Function
        End If
    Next profileRow
End Function

'----------------------------------------------------------------------------
' SaveMappingProfile - Saves the mapping card for the selected account:
' every mapping cell ("(none)" included), Flip Signs, Decimal Mark and
' Date Order.  The account's institution is kept beside it so another
' account at the same bank can start from it.  Assigned to the Save
' Mapping Profile button.
'----------------------------------------------------------------------------
Public Sub SaveMappingProfile()
    Dim ws As Worksheet
    Dim tblProfiles As ListObject
    Dim accountName As String
    Dim accountID As String
    Dim institution As String
    Dim errNum As Long
    Dim errDesc As String

    On Error GoTo ErrorHandler

    Set ws = GetImportSheet()

    accountName = Trim$(Nz(ws.Range("Import_Account").Value, ""))
    If accountName = "" Or accountName = "Select Account..." Then
        SetStatus ws, "Please select an account first.", modFinance.SEV_ERROR
        Exit Sub
    End If
    accountID = modFinance.GetAccountIDByName(accountName)
    If accountID = "" Then
        SetStatus ws, "That account could not be found.", modFinance.SEV_ERROR
        Exit Sub
    End If

    institution = GetAccountInstitution(accountID)

    On Error Resume Next
    Set tblProfiles = modFinance.GetTable("tbl_ImportProfiles")
    On Error GoTo ErrorHandler

    If tblProfiles Is Nothing Then
        SetStatus ws, "The mapping couldn't be saved.  Please try again.", modFinance.SEV_ERROR
        Exit Sub
    End If
    If ProfileColumn(tblProfiles, "AccountID") = 0 Then
        SetStatus ws, "The saved-mappings table has no AccountID column, so the mapping couldn't be saved.", modFinance.SEV_ERROR
        Exit Sub
    End If

    modFinance.BeginBatch

    Dim existingRow As ListRow
    Set existingRow = FindProfileRow(tblProfiles, accountID)

    Dim targetRow As ListRow
    Dim isNewRow As Boolean
    If existingRow Is Nothing Then
        ' No mapping for this account yet: a new mapping, whether it goes
        ' into the blank row a fresh table starts with or into a row added.
        isNewRow = True
        Set targetRow = Nothing
        If tblProfiles.ListRows.count = 1 Then
            If Trim$(CStr(Nz(tblProfiles.ListRows(1).Range.Cells(1, ProfileColumn(tblProfiles, "ProfileID")).Value, ""))) = "" Then
                Set targetRow = tblProfiles.ListRows(1)
            End If
        End If
        If targetRow Is Nothing Then Set targetRow = tblProfiles.ListRows.Add
        targetRow.Range.Cells(1, ProfileColumn(tblProfiles, "ProfileID")).Value = GetNextProfileID()
    Else
        isNewRow = False
        Set targetRow = existingRow
    End If

    ' Headerless when the mappings are positional
    Dim isHeaderless As String
    Dim mapDateVal As String
    mapDateVal = Nz(ws.Range("Import_MapDate").Value, "")
    If Left$(mapDateVal, 4) = "Col " Or Left$(mapDateVal, 7) = "Column " Then
        isHeaderless = "Yes"
    Else
        isHeaderless = "No"
    End If

    Dim colIdx As Long
    With targetRow.Range
        .Cells(1, ProfileColumn(tblProfiles, "AccountID")).Value = accountID
        colIdx = ProfileColumn(tblProfiles, "InstitutionName")
        If colIdx > 0 Then .Cells(1, colIdx).Value = institution
        colIdx = ProfileColumn(tblProfiles, "FlipSign")
        If colIdx = 0 Then colIdx = ProfileColumn(tblProfiles, "SignMode")
        If colIdx > 0 Then .Cells(1, colIdx).Value = modFinance.IsYesOrTrue(ws.Range("Import_FlipSign").Value)
        SaveProfileCell tblProfiles, targetRow, "MapDate", StripColumnPreview(Nz(ws.Range("Import_MapDate").Value, ""))
        SaveProfileCell tblProfiles, targetRow, "MapAmount", StripColumnPreview(Nz(ws.Range("Import_MapAmount").Value, ""))
        SaveProfileCell tblProfiles, targetRow, "MapDebit", StripColumnPreview(Nz(ws.Range("Import_MapDebit").Value, ""))
        SaveProfileCell tblProfiles, targetRow, "MapCredit", StripColumnPreview(Nz(ws.Range("Import_MapCredit").Value, ""))
        SaveProfileCell tblProfiles, targetRow, "MapPayee", StripColumnPreview(Nz(ws.Range("Import_MapPayee").Value, ""))
        SaveProfileCell tblProfiles, targetRow, "MapCheckNum", StripColumnPreview(Nz(ws.Range("Import_MapCheckNum").Value, ""))
        SaveProfileCell tblProfiles, targetRow, "MapRefID", StripColumnPreview(Nz(ws.Range("Import_MapRefID").Value, ""))
        SaveProfileCell tblProfiles, targetRow, "DecimalMark", Trim$(Nz(CellValueByName(ws, "Import_DecimalMark"), ""))
        SaveProfileCell tblProfiles, targetRow, "DateOrder", Trim$(Nz(CellValueByName(ws, "Import_DateOrder"), ""))
        colIdx = ProfileColumn(tblProfiles, "IsHeaderless")
        If colIdx > 0 Then .Cells(1, colIdx).Value = isHeaderless
    End With

    modFinance.EndBatch

    If isNewRow Then
        mBorrowedNote = ""
        SetStatus ws, "Saved the mapping for " & accountName & ".", modFinance.SEV_SUCCESS
    Else
        mBorrowedNote = ""
        SetStatus ws, "Updated the mapping for " & accountName & ".", modFinance.SEV_SUCCESS
    End If
    Exit Sub

ErrorHandler:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.EndBatch
    SetStatus ws, "The mapping couldn't be saved because of an unexpected error (" & _
                  modFinance.ErrorDetail(errNum, errDesc) & ").  Please try again.", modFinance.SEV_ERROR
    Debug.Print "SaveMappingProfile error: " & errNum & " - " & errDesc
End Sub

' Writes one saved-mappings column when the table has it.
Private Sub SaveProfileCell(tblProfiles As ListObject, targetRow As ListRow, _
                            ByVal columnName As String, ByVal cellText As String)
    Dim colIdx As Long
    colIdx = ProfileColumn(tblProfiles, columnName)
    If colIdx > 0 Then
        targetRow.Range.Cells(1, colIdx).NumberFormat = "@"
        targetRow.Range.Cells(1, colIdx).Value = cellText
    End If
End Sub

Private Function StripColumnPreview(mappingValue As String) As String
    ' Converts "Col 1 (2/9/2026)" back to "Column 1" for profile storage
    If Left$(mappingValue, 4) = "Col " Then
        Dim spacePos As Long
        spacePos = InStr(5, mappingValue, " ")
        If spacePos > 0 Then
            StripColumnPreview = "Column " & Mid$(mappingValue, 5, spacePos - 5)
        Else
            StripColumnPreview = mappingValue
        End If
    Else
        StripColumnPreview = mappingValue
    End If
End Function

Private Function ColumnToPreview(storedValue As String, firstLineFields() As String) As String
    ' Converts "Column 1" to "Col 1 (2/9/2026)" using current file's data
    If Left$(storedValue, 7) = "Column " Then
        Dim colNum As Long
        colNum = CLng(val(Mid$(storedValue, 8)))
        If colNum >= 1 And colNum <= (UBound(firstLineFields) - LBound(firstLineFields) + 1) Then
            ColumnToPreview = "Col " & colNum & " (" & _
                              PreviewText(firstLineFields(LBound(firstLineFields) + colNum - 1)) & ")"
        Else
            ColumnToPreview = storedValue
        End If
    Else
        ColumnToPreview = storedValue
    End If
End Function

'----------------------------------------------------------------------------
' GetAccountInstitution - Reads Institution field from tbl_Accounts
'----------------------------------------------------------------------------
Private Function GetAccountInstitution(accountID As String) As String
    Dim tbl As ListObject
    Dim acctRow As ListRow
    Dim colAcctID As Long, colInst As Long

    GetAccountInstitution = ""
    Set tbl = modFinance.GetTable("tbl_Accounts")
    If tbl Is Nothing Then Exit Function
    colAcctID = tbl.ListColumns("AccountID").Index
    colInst = tbl.ListColumns("Institution").Index

    For Each acctRow In tbl.ListRows
        If Nz(acctRow.Range.Cells(1, colAcctID).Value, "") = accountID Then
            GetAccountInstitution = Trim$(Nz(acctRow.Range.Cells(1, colInst).Value, ""))
            Exit Function
        End If
    Next acctRow
End Function

Private Function GetNextProfileID() As String
    On Error Resume Next
    Err.Clear
    GetNextProfileID = modFinance.GetNextID("tbl_ImportProfiles", "ProfileID", IMPORT_PROFILE_PREFIX)
    If Err.Number <> 0 Then
        GetNextProfileID = IMPORT_PROFILE_PREFIX & "000001"
        Err.Clear
    End If
    On Error GoTo 0
End Function

'----------------------------------------------------------------------------
' ResetImportSheet - Full reset of the Import Bank Records sheet.  Clears
'                    all user input (Account, FilePath, Format, FlipSign,
'                    mapping cells, the file's account) AND all results
'                    (grid, editor, summary, section visibility).  Used by
'                    Workbook_Open, the builds and the Clear Form button.
'
'                    For partial reset (clears results but preserves user
'                    input), use ClearImportResults instead.
'----------------------------------------------------------------------------
Public Sub ResetImportSheet()
    Dim ws As Worksheet
    Dim eventsWereOn As Boolean
    Dim batchOpen As Boolean

    On Error GoTo CleanFail
    eventsWereOn = Application.EnableEvents
    ' Everything the reset changes is drawn once, when it is done.
    modFinance.BeginBatch
    batchOpen = True
    Application.EnableEvents = False

    ' Clear results first (this Sub handles its own protect cycle).
    ClearImportResults
    ForgetSkippedRows
    ResetActiveCategoryCache

    ' Now clear user-input cells.
    Set ws = GetImportSheet()

    modFinance.UnprotectSheet ws

    ClearMappingCells ws

    On Error Resume Next
    ws.Range("Import_Account").Value = ""
    ws.Range("Import_FilePath").Value = ""
    ws.Range("Import_Format").Value = ""
    ws.Range("Import_FlipSign").Value = False
    mFlipSetFor = ""
    mBorrowedNote = ""
    On Error GoTo CleanFail
    SetCellByName ws, "Import_AccountInFile", ""

    ' With no file chosen, neither the mapping card nor the Account in
    ' File row applies: both hide by the now blank file format.
    UpdateMappingSectionVisibility

CleanExit:
    If Not ws Is Nothing Then modFinance.ReprotectSheet ws
    If batchOpen Then modFinance.EndBatch
    Application.EnableEvents = eventsWereOn
    Exit Sub
CleanFail:
    Debug.Print "ResetImportSheet error: " & Err.Number & " - " & Err.description
    Resume CleanExit
End Sub

'----------------------------------------------------------------------------
' ImportSheetEmptied - True when the sheet names no file and its list holds
'   no row, as the reset leaves it. A Periodic Rollover asks after its
'   reset, so its summary can name a sheet left as it was.
'----------------------------------------------------------------------------
Public Function ImportSheetEmptied() As Boolean
    Dim ws As Worksheet
    Dim gridHdr As Range

    ImportSheetEmptied = False
    Set ws = GetImportSheet()
    If Trim$(CStr(modFinance.Nz(ws.Range("Import_FilePath").Value, ""))) <> "" Then Exit Function
    Set gridHdr = ws.Range("IP_GridHeader")
    If Trim$(modFinance.CellKey(ws.Cells(gridHdr.row + 1, gridHdr.Column + IPGC_DATE).Value)) <> "" Then
        Exit Function
    End If
    ImportSheetEmptied = True
End Function

'----------------------------------------------------------------------------
' CalcSignedImpact - Returns signed balance impact for a single transaction
'----------------------------------------------------------------------------
Private Function CalcSignedImpact(amount As Double, transType As String, accountClass As String) As Double
    If transType = "Credit" Then
        If accountClass = "Asset" Then
            CalcSignedImpact = amount           ' Credit increases asset balance
        Else
            CalcSignedImpact = -amount          ' Credit reduces liability balance
        End If
    Else ' Charge
        If accountClass = "Asset" Then
            CalcSignedImpact = -amount          ' Charge reduces asset balance
        Else
            CalcSignedImpact = amount           ' Charge increases liability balance
        End If
    End If
End Function

' ===========================================================================
' HELPER FUNCTIONS
' ===========================================================================

'----------------------------------------------------------------------------
' GetImportSheet - Returns the Import Bank Records worksheet
'----------------------------------------------------------------------------
Private Function GetImportSheet() As Worksheet
    Set GetImportSheet = ThisWorkbook.Sheets(modFinance.SH_IMPORT_BANK_TRANS)
End Function

'----------------------------------------------------------------------------
' SetStatus - Writes message to Import_Status named range
'----------------------------------------------------------------------------
Private Sub SetStatus(ws As Worksheet, msg As String, _
                      Optional ByVal sev As Long = 0)   ' 0 = SEV_INFO
    ' Import Bank Records' status line (modFinance.WriteStatusLine writes
    ' the message and its severity; native formatting owns the colors).
    ' modFinance.SEV_INFO (0), SEV_ERROR (1), SEV_SUCCESS (2); a blank
    ' message records 0.
    If Len(Trim$(msg)) = 0 Then sev = modFinance.SEV_INFO
    modFinance.WriteStatusLine ws, "Import_Status", msg, sev
End Sub

Private Sub ShowIPEMode(ws As Worksheet, msg As String, _
                        Optional ByVal sev As Long = 0)   ' 0 = SEV_INFO
    ' Banner writer for the in-place transaction editor (IPE_EntryMode
    ' plus its paired IPE_EntryModeSev cell).  Same vocabulary as
    ' SetStatus.
    If Len(Trim$(msg)) = 0 Then sev = modFinance.SEV_INFO
    On Error Resume Next
    ws.Range("IPE_EntryMode").Value = msg
    Err.Clear
    ws.Range("IPE_EntryModeSev").Value = sev
    If Err.Number <> 0 Then
        Debug.Print "modImport.ShowIPEMode: severity cell 'IPE_EntryModeSev' not defined; severity not recorded."
        Err.Clear
    End If
    On Error GoTo 0
End Sub

'----------------------------------------------------------------------------
' PopulateColumnMappingDropdowns -> Sets data validation on mapping cells
'----------------------------------------------------------------------------
Private Sub PopulateColumnMappingDropdowns(ws As Worksheet, headers() As String)
    Dim headerList As String
    Dim i As Long
    Dim rng As Range
    Dim wasMerged As Boolean
    Dim mergeAddr As String
    Dim rngName As Variant
    Dim mappingRanges As Variant

    ' Build comma-separated list of headers
    If ws.ProtectContents Then ws.Unprotect Password:=""
    headerList = MAP_NONE
    For i = LBound(headers) To UBound(headers)
        If Trim$(headers(i)) <> "" Then
            headerList = headerList & "," & Replace(Trim$(headers(i)), ",", " ")
        End If
    Next i

    Debug.Print "PopulateColumnMappingDropdowns: headerList = " & Left$(headerList, 200)

    ' A dropdown list holds 255 characters at most
    If Len(headerList) > 255 Then
        Debug.Print "PopulateColumnMappingDropdowns: WARNING - headerList exceeds 255 chars, truncating"
        headerList = Left$(headerList, 255)
        Dim lastComma As Long
        lastComma = InStrRev(headerList, ",")
        If lastComma > 0 Then headerList = Left$(headerList, lastComma - 1)
    End If

    mappingRanges = Array("Import_MapDate", "Import_MapAmount", "Import_MapDebit", "Import_MapCredit", _
                          "Import_MapPayee", "Import_MapCheckNum", "Import_MapRefID")

    For Each rngName In mappingRanges
        Set rng = Nothing
        On Error Resume Next
        Set rng = ws.Range(CStr(rngName))
        On Error GoTo 0

        If rng Is Nothing Then
            Debug.Print "PopulateColumnMappingDropdowns: Named range '" & rngName & "' not found"
        Else
            wasMerged = False
            mergeAddr = ""
            If rng.MergeCells Then
                wasMerged = True
                mergeAddr = rng.MergeArea.Address
                rng.MergeArea.UnMerge
                Set rng = ws.Range(CStr(rngName))
            End If

            On Error Resume Next
            rng.Validation.Delete
            Err.Clear
            rng.Validation.Add Type:=xlValidateList, _
                               AlertStyle:=xlValidAlertWarning, _
                               Operator:=xlBetween, _
                               Formula1:=headerList
            If Err.Number <> 0 Then
                Debug.Print "PopulateColumnMappingDropdowns: .Add FAILED on " & rngName & ": " & Err.Number & " - " & Err.description
                Err.Clear
            Else
                rng.Validation.InCellDropdown = True
                rng.Locked = False
            End If
            On Error GoTo 0

            If wasMerged Then ws.Range(mergeAddr).Merge
        End If
    Next rngName
    ws.Protect UserInterfaceOnly:=True
End Sub

'----------------------------------------------------------------------------
' AutoDetectColumn - The heading that matches one of the patterns: a whole
' heading first, then part of a heading.
'----------------------------------------------------------------------------
Private Function AutoDetectColumn(headers() As String, patterns As Variant) As String
    Dim i As Long, p As Long
    Dim headerLower As String

    AutoDetectColumn = AutoDetectWholeHeading(headers, patterns)
    If AutoDetectColumn <> "" Then Exit Function

    ' Partial match fallback
    For p = LBound(patterns) To UBound(patterns)
        For i = LBound(headers) To UBound(headers)
            headerLower = NormalizedHeading(headers(i))
            If InStr(1, headerLower, LCase$(CStr(patterns(p)))) > 0 Then
                AutoDetectColumn = Trim$(headers(i))
                Exit Function
            End If
        Next i
    Next p

    AutoDetectColumn = ""
End Function

'----------------------------------------------------------------------------
' AutoDetectWholeHeading - The heading that IS one of the patterns (case,
' surrounding spaces and a trailing period or colon ignored).
'----------------------------------------------------------------------------
Private Function AutoDetectWholeHeading(headers() As String, patterns As Variant) As String
    Dim i As Long, p As Long
    Dim headerLower As String

    For p = LBound(patterns) To UBound(patterns)
        For i = LBound(headers) To UBound(headers)
            headerLower = NormalizedHeading(headers(i))
            If headerLower = LCase$(CStr(patterns(p))) Then
                AutoDetectWholeHeading = Trim$(headers(i))
                Exit Function
            End If
        Next i
    Next p

    AutoDetectWholeHeading = ""
End Function

' A heading lowered and trimmed, without a trailing period or colon and
' with runs of spaces collapsed.
Private Function NormalizedHeading(ByVal headingText As String) As String
    Dim t As String
    t = LCase$(Trim$(headingText))
    Do While Len(t) > 0
        If Right$(t, 1) = "." Or Right$(t, 1) = ":" Then
            t = Trim$(Left$(t, Len(t) - 1))
        Else
            Exit Do
        End If
    Loop
    Do While InStr(t, "  ") > 0
        t = Replace(t, "  ", " ")
    Loop
    NormalizedHeading = t
End Function

'----------------------------------------------------------------------------
' FindHeaderIndex - Returns 0-based index of header name in array
'----------------------------------------------------------------------------
Private Function FindHeaderIndex(headers() As String, headerName As String) As Long
    Dim i As Long

    If Not IsMapped(headerName) Then
        FindHeaderIndex = -1
        Exit Function
    End If

    For i = LBound(headers) To UBound(headers)
        If LCase$(Trim$(headers(i))) = LCase$(Trim$(headerName)) Then
            FindHeaderIndex = i
            Exit Function
        End If
    Next i

    ' The dropdown shows a heading with its commas as spaces.
    For i = LBound(headers) To UBound(headers)
        If LCase$(Replace(Trim$(headers(i)), ",", " ")) = LCase$(Trim$(headerName)) Then
            FindHeaderIndex = i
            Exit Function
        End If
    Next i

    FindHeaderIndex = -1
End Function

'----------------------------------------------------------------------------
' ResolveCategoryID - Resolves category name to ID
'----------------------------------------------------------------------------
Private Function ResolveCategoryID(categoryName As String) As String
    Dim trimmedName As String
    Dim tblCat As ListObject
    Dim colID As Long
    Dim r As Long

    trimmedName = Trim$(categoryName)
    If trimmedName = "" Then
        ResolveCategoryID = ""
        Exit Function
    End If

    On Error Resume Next
    Set tblCat = ThisWorkbook.Worksheets("data_cats").ListObjects("tbl_Categories")
    On Error GoTo 0

    If tblCat Is Nothing Then
        Debug.Print "ResolveCategoryID: tbl_Categories not found"
        ResolveCategoryID = ""
        Exit Function
    End If

    colID = tblCat.ListColumns("CategoryID").Index

    ' The name column is read in one block (asked for each row posted,
    ' and for each split line as it is checked and as it is posted)
    r = modFinance.FindTableRow(tblCat, "Category", trimmedName)
    If r > 0 Then
        ResolveCategoryID = CStr(tblCat.ListRows(r).Range.Cells(1, colID).Value)
        Exit Function
    End If

    Debug.Print "ResolveCategoryID: No match for '" & trimmedName & "'"
    ResolveCategoryID = ""
End Function

'----------------------------------------------------------------------------
' BrowseForImportFile
' Opens file picker, writes Import_FilePath, auto-derives Import_Format
' from the file extension (CSV / OFX / QFX).  Import Bank Records Worksheet_Change
' then handles section visibility on the Format change.
'----------------------------------------------------------------------------
Public Sub BrowseForImportFile()
    Dim fd As FileDialog
    Dim ws As Worksheet
    Dim errNum As Long, errDesc As String
    Dim entryDepth As Long, entryEvents As Boolean

    On Error GoTo BrowseFail
    entryDepth = modFinance.BatchDepth()
    entryEvents = Application.EnableEvents

    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    With fd
        .Title = "Select Bank Import File"
        .Filters.Clear
        .Filters.Add "Bank Files", "*.csv;*.ofx;*.qfx"
        .Filters.Add "CSV Files", "*.csv"
        .Filters.Add "OFX/QFX Files", "*.ofx;*.qfx"
        .Filters.Add "All Files", "*.*"
        .AllowMultiSelect = False

        If .show <> -1 Then Exit Sub

        Set ws = GetImportSheet()
        modFinance.UnprotectSheet ws

        Dim eventsWereOn As Boolean
        eventsWereOn = Application.EnableEvents
        If eventsWereOn Then Application.EnableEvents = False

        ws.Range("Import_FilePath").Value = .SelectedItems(1)
        ws.Range("Import_Format").Value = GetExtensionUpper(.SelectedItems(1))

        ' Reset the mapping cells and, for a CSV file, apply this account's
        ' saved mapping.
        ' Encapsulated so manual Import_FilePath edits (via Worksheet_Change)
        ' do exactly the same work.
        OnFilePathChanged ws

        UpdateMappingSectionVisibility

        If eventsWereOn Then Application.EnableEvents = True

        modFinance.ReprotectSheet ws
    End With

    ' Auto-trigger the load.  We're outside the With block so the file
    ' dialog is fully gone before the (re)load runs.  LoadImportFile
    ' has its own BeginBatch / Unprotect / Reprotect envelope.
    LoadImportFile
    Exit Sub

BrowseFail:
    errNum = Err.Number
    errDesc = Err.description
    modFinance.RecoverFromError "BrowseForImportFile", errNum, errDesc, entryDepth, entryEvents, ws
    MsgBox "The bank file couldn't be chosen or loaded because of an unexpected error (" & _
           modFinance.ErrorDetail(errNum, errDesc) & "). Please try again.", _
           vbCritical, "Browse"
End Sub

'----------------------------------------------------------------------------
' OnFilePathChanged - Called when Import_FilePath changes (Browse or manual
' edit via Worksheet_Change) and when the Account changes.  Resets the
' mapping cells, starts the amount and date settings from the computer's
' own, clears the file's account, and, for a CSV file, applies the saved
' mapping for the current account; for an OFX or QFX file it unchecks
' Flip Signs instead.
'
' This is the SINGLE place mapping cells are reset and profile-loaded.
' ParseCSVFile does not clear mapping cells or call LoadMappingProfile
' - that ensures user edits to mapping cells survive auto-reload cycles
' under Worksheet_Change.
'----------------------------------------------------------------------------
Private Sub OnFilePathChanged(ws As Worksheet)
    Dim accountName As String, accountID As String
    Dim pathText As String
    Dim quotesRemoved As Boolean
    Dim wasProtected As Boolean
    Dim fileFormat As String

    wasProtected = ws.ProtectContents
    If wasProtected Then modFinance.UnprotectSheet ws
    On Error GoTo CleanFail

    ' A path pasted from File Explorer's "Copy as path" arrives inside
    ' double quotes; the file name within them is what counts.
    pathText = Trim$(CStr(modFinance.Nz(ws.Range("Import_FilePath").Value, "")))
    quotesRemoved = False
    If Len(pathText) >= 2 Then
        If Left$(pathText, 1) = """" Then
            If Right$(pathText, 1) = """" Then
                pathText = Trim$(Mid$(pathText, 2, Len(pathText) - 2))
                ws.Range("Import_FilePath").Value = pathText
                quotesRemoved = True
            End If
        End If
    End If

    ' Quotation marks with nothing inside leave no file: the previous
    ' file's results go, as when the field is emptied.
    If quotesRemoved Then
        If pathText = "" Then
            Debug.Print "OnFilePathChanged: the pasted path was empty quotation marks; results cleared."
            ClearImportResults
            ForgetSkippedRows
        End If
    End If

    ' The file's format follows its name, whether the file was browsed to,
    ' typed or pasted; the mapping card and the Account in File row follow
    ' the format.
    fileFormat = GetExtensionUpper(pathText)
    ws.Range("Import_Format").Value = fileFormat
    UpdateMappingSectionVisibility

    accountName = Trim$(CStr(modFinance.Nz(ws.Range("Import_Account").Value, "")))
    accountID = modFinance.GetAccountIDByName(accountName)

    ClearMappingCells ws
    SetCellByName ws, "Import_DecimalMark", ComputerDecimalMark()
    SetCellByName ws, "Import_DateOrder", ComputerDateOrder()
    SetCellByName ws, "Import_AccountInFile", ""
    ' A saved mapping holds a CSV file's columns, its number and date
    ' settings and its Flip Signs setting. An OFX or QFX file uses none of
    ' them, and Flip Signs shows only on the CSV mapping card, so the mapping
    ' is applied to a CSV file only and Flip Signs is unchecked for any other
    ' file. With no file chosen the box is left as it is; it does nothing
    ' without a file.
    ' An OFX or QFX file leaves Flip Signs to be set again by a later CSV
    ' file's own mapping.
    If fileFormat = "CSV" Then
        If accountID <> "" Then LoadMappingProfile ws, accountID
    ElseIf fileFormat <> "" Then
        ws.Range("Import_FlipSign").Value = False
        mFlipSetFor = ""
        mBorrowedNote = ""
    End If

CleanExit:
    If wasProtected Then modFinance.ReprotectSheet ws
    Exit Sub
CleanFail:
    Debug.Print "OnFilePathChanged error: " & Err.Number & " - " & Err.description
    Resume CleanExit
End Sub

' Public entry for Import Bank Records Worksheet_Change on manual Import_FilePath edit.
Public Sub OnFilePathChangedFromEvent()
    OnFilePathChanged GetImportSheet()
End Sub

' ---------------------------------------------------------------------------
' NoteAccountChanged - Called by the Import Bank Records change handler on
'   every change of Account, events off, before the new account's mapping
'   is applied: Flip Signs is unchecked, and the account's own saved mapping
'   (a CSV file) may check it again; a borrowed mapping's sentence goes.
' ---------------------------------------------------------------------------
Public Sub NoteAccountChanged()
    Dim ws As Worksheet
    Dim wasProtected As Boolean
    Dim errNum As Long, errDesc As String

    On Error GoTo NoteFail
    Set ws = GetImportSheet()
    mFlipSetFor = ""
    mBorrowedNote = ""
    wasProtected = ws.ProtectContents
    If wasProtected Then modFinance.UnprotectSheet ws
    ws.Range("Import_FlipSign").Value = False
    If wasProtected Then modFinance.ReprotectSheet ws
    Exit Sub

NoteFail:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "NoteAccountChanged error: " & errNum & " - " & errDesc & "; Flip Signs may still be checked."
    If wasProtected Then modFinance.ReprotectSheet ws
End Sub

' ---------------------------------------------------------------------------
' OnFilePathCleared - The user emptied Import_FilePath.  A new file will
' need its own mapping, so the results, the mapping cells and the derived
' Import_Format are cleared together; Import_Account and Import_FlipSign
' are kept.  Called from the sheet's change handler.
' ---------------------------------------------------------------------------
Public Sub OnFilePathCleared()
    Dim ws As Worksheet
    Set ws = GetImportSheet()

    ' Results first (handles its own protect cycle).
    ClearImportResults
    ForgetSkippedRows

    modFinance.UnprotectSheet ws
    On Error GoTo CleanFail
    ClearMappingCells ws
    On Error Resume Next
    ws.Range("Import_Format").Value = ""
    On Error GoTo CleanFail
    SetCellByName ws, "Import_AccountInFile", ""

    ' No file: the mapping card and the Account in File row both hide.
    UpdateMappingSectionVisibility

CleanExit:
    modFinance.ReprotectSheet ws
    Exit Sub
CleanFail:
    Debug.Print "OnFilePathCleared error: " & Err.Number & " - " & Err.description
    Resume CleanExit
End Sub

'----------------------------------------------------------------------------
' ClearMappingCells - Wipes every mapping cell (Date, Amount, Debit,
' Credit, Description, Check No., Bank Ref ID, Decimal Mark, Date Order).
' Caller manages Application.EnableEvents.
'----------------------------------------------------------------------------
Private Sub ClearMappingCells(ws As Worksheet)
    On Error Resume Next
    ws.Range("Import_MapDate").Value = ""
    ws.Range("Import_MapAmount").Value = ""
    ws.Range("Import_MapDebit").Value = ""
    ws.Range("Import_MapCredit").Value = ""
    ws.Range("Import_MapPayee").Value = ""
    ws.Range("Import_MapCheckNum").Value = ""
    ws.Range("Import_MapRefID").Value = ""
    On Error GoTo 0
    SetCellByName ws, "Import_DecimalMark", ""
    SetCellByName ws, "Import_DateOrder", ""
End Sub

Private Function GetExtensionUpper(ByVal filePath As String) As String
    Dim p As Long
    p = InStrRev(filePath, ".")
    If p = 0 Then
        GetExtensionUpper = ""
    Else
        GetExtensionUpper = UCase$(Mid$(filePath, p + 1))
    End If
End Function

'----------------------------------------------------------------------------
' LoadImportFile
' Validates inputs, reads the whole file, passes over the rows the
' register already holds, flags possible duplicates, leaves out the rows
' skipped earlier while this file was loaded, shows the oldest rows that
' fit the grid, sets the initial Status on every row, and recalculates
' IP_BalanceImpact.
'
' Posting is intentionally NOT performed here.  Load only stages the
' rows; the user reviews each row, sets Type/Category/Related Account,
' then posts via the per-row editor below the grid.
'----------------------------------------------------------------------------
Public Sub LoadImportFile()
    Dim ws As Worksheet
    Dim filePath As String, fileFormat As String, accountName As String
    Dim accountID As String
    Dim flipSign As Boolean
    Dim transactions As Collection
    Dim errNum As Long
    Dim errDesc As String
    Dim batchStarted As Boolean

    On Error GoTo CleanFail

    ResetActiveCategoryCache
    Set ws = GetImportSheet()
    modFinance.UnprotectSheet ws

    filePath = Trim$(CStr(modFinance.Nz(ws.Range("Import_FilePath").Value, "")))
    fileFormat = UCase$(Trim$(CStr(modFinance.Nz(ws.Range("Import_Format").Value, ""))))
    accountName = Trim$(CStr(modFinance.Nz(ws.Range("Import_Account").Value, "")))
    flipSign = modFinance.IsYesOrTrue(ws.Range("Import_FlipSign").Value)

    If filePath = "" Then
        SetStatus ws, "Pick an import file first - click Browse above.", modFinance.SEV_ERROR
        GoTo CleanExit
    End If
    If Dir(filePath) = "" Then
        SetStatus ws, "That file could not be found.  Check the path and try again.", modFinance.SEV_ERROR
        GoTo CleanExit
    End If
    If accountName = "" Or accountName = "Select Account..." Then
        SetStatus ws, "Pick the account these transactions belong to.", modFinance.SEV_ERROR
        GoTo CleanExit
    End If
    If fileFormat = "" Then
        SetStatus ws, "Could not determine file format.  Re-browse for the file.", modFinance.SEV_ERROR
        GoTo CleanExit
    End If

    accountID = modFinance.GetAccountIDByName(accountName)
    If accountID = "" Then
        SetStatus ws, "That account could not be found.", modFinance.SEV_ERROR
        GoTo CleanExit
    End If

    ' --- CSV mapping configuration validation ---
    ' For CSV imports, exactly one of these two configurations must hold:
    '   single-column: Import_MapAmount populated, MapDebit and MapCredit empty
    '   dual-column:   MapDebit AND MapCredit populated, MapAmount empty
    ' All other combinations are user errors with a friendly explanation.
    If fileFormat = "CSV" Then
        Dim hasAmt As Boolean, hasDeb As Boolean, hasCrd As Boolean
        hasAmt = IsMapped(CStr(modFinance.Nz(ws.Range("Import_MapAmount").Value, "")))
        hasDeb = IsMapped(CStr(modFinance.Nz(ws.Range("Import_MapDebit").Value, "")))
        hasCrd = IsMapped(CStr(modFinance.Nz(ws.Range("Import_MapCredit").Value, "")))

        ' A Debit column chosen before its Credit column (or the other way
        ' round) is a step part way, said in the plain color; both kinds of
        ' amount column at once is a clash, said in the error color.
        If hasAmt And (hasDeb Or hasCrd) Then
            SetStatus ws, "Use either the Single Amount Column or the Debit and Credit Amount Columns.  " & _
                          "Set the ones you don't use to (none).", modFinance.SEV_ERROR
            GoTo CleanExit
        End If
        If hasDeb And Not hasCrd Then
            SetStatus ws, "Now choose the Credit Amount Column, or set the Debit Amount Column to (none) " & _
                          "and use the Single Amount Column.", modFinance.SEV_INFO
            GoTo CleanExit
        End If
        If hasCrd And Not hasDeb Then
            SetStatus ws, "Now choose the Debit Amount Column, or set the Credit Amount Column to (none) " & _
                          "and use the Single Amount Column.", modFinance.SEV_INFO
            GoTo CleanExit
        End If
        ' "All empty" is not flagged here: the parser fills the column
        ' dropdowns from the file and asks for the columns it cannot find.
    End If

    SetStatus ws, "Reading file...", modFinance.SEV_INFO

    modFinance.BeginBatch
    batchStarted = True

    ResetLoadNotes

    ' Always pass SIGN_AUTO to the parser; FlipSign is applied
    ' post-parse so the same code path covers both single-column
    ' and dual-column modes uniformly.
    Select Case fileFormat
        Case "CSV"
            Set transactions = ParseCSVFile(filePath, accountID, SIGN_AUTO)
        Case "OFX", "QFX"
            Set transactions = ParseOFXFile(filePath, accountID, SIGN_AUTO)
        Case Else
            SetStatus ws, "Unsupported file format:  " & fileFormat & ".  Use CSV, OFX, or QFX.", modFinance.SEV_ERROR
            GoTo CleanExit
    End Select

    If transactions Is Nothing Then
        ' Parser already set a status (e.g. mapping required for a headerless CSV)
        GoTo CleanExit
    End If

    ' Rows skipped in the list now shown are remembered before it goes.
    HarvestSkippedRows ws

    ' Apply FlipSign: swap Charge <-> Credit on every parsed row.
    ' Works for both single-column (NormalizeSign produced the type)
    ' and dual-column (parser assigned type from debit vs credit).
    If flipSign Then
        Dim t As Object, i As Long
        For i = 1 To transactions.count
            Set t = transactions(i)
            Select Case CStr(modFinance.Nz(t("TransType"), ""))
                Case "Charge"
                    t("TransType") = "Credit"
                Case "Credit"
                    t("TransType") = "Charge"
            End Select
        Next i
    End If

    ' A Bank Ref ID column whose values repeat inside the file is not an ID.
    DropRepeatedRefIDs transactions

    ' Rows dated in the period the last Periodic Rollover archived are left
    ' out: their entries are no longer in the register to match them.
    Dim archivedOut As Long
    Dim archiveCutoff As Date
    Set transactions = LeaveOutArchivedRows(transactions, archivedOut, archiveCutoff)

    ' Rows the register already holds are passed over; rows that may be
    ' duplicates are checked.
    Dim passedOver As Long
    Dim remaining As Collection
    Set remaining = MatchAgainstRegister(transactions, accountID, passedOver)

    ' Rows skipped earlier while this file was loaded are left out; another
    ' account, file or account in file (read now, as the file chose it)
    ' starts with none.
    Dim loadFor As String
    loadFor = LCase$(accountID & "|" & filePath & "|" & _
                     Trim$(CStr(modFinance.Nz(CellValueByName(ws, "Import_AccountInFile"), "")))) & _
              "|" & FileStamp(filePath)
    If loadFor <> mSkippedFor Or mSkippedRows Is Nothing Then
        ForgetSkippedRows
        mSkippedFor = loadFor
    End If
    Set remaining = LeaveOutSkippedRows(remaining)

    ' Oldest first; the grid shows what fits.
    SortRowsByDate remaining

    Dim newCount As Long, shownCount As Long
    newCount = remaining.count
    shownCount = newCount
    If shownCount > GRID_ROW_COUNT Then shownCount = GRID_ROW_COUNT

    ' The file is read again: a row open in the Selected Row Editor belongs
    ' to the list being replaced, so it is closed.
    If Trim$(modFinance.CellKey(ws.Range("IPE_SelectedGridRow").Value)) <> "" Then
        Debug.Print "LoadImportFile: the file is read again; the row open in the Selected Row Editor is closed."
        CloseOpenRow ws
    End If

    ClearImportGrid ws
    PopulateClassificationGrid ws, remaining, shownCount, accountID
    NoteLoadedRowKeys remaining

    ' Initial Status for every populated row (a checked row reads
    ' "Possible duplicate"; a row payee memory filled reads "Ready").
    Dim gridHdr As Range
    Set gridHdr = ws.Range("IP_GridHeader")
    Dim firstRow As Long, firstCol As Long
    firstRow = gridHdr.row + 1
    firstCol = gridHdr.Column

    Dim gridRow As Long, readyCount As Long
    readyCount = 0
    For gridRow = firstRow To firstRow + shownCount - 1
        UpdateRowStatus gridRow
        If CStr(modFinance.Nz(ws.Cells(gridRow, firstCol + IPGC_STATUS).Value, "")) = STATUS_READY Then
            readyCount = readyCount + 1
        End If
    Next gridRow

    RecalcBalanceImpact

    ' Reveal the grid + IPE area now that we have data to show.
    ' MUST happen BEFORE HideUnpopulatedGridRows, otherwise ShowResultsSection's
    ' blanket "unhide all rows in the section" undoes the tail-hide.
    If shownCount > 0 Then
        ShowResultsSection ws
    Else
        HideResultsSection ws
    End If

    ' Hide every grid row past the last populated one so the user only
    ' sees their imported data, not 250 blank rows.  Visibility only -
    ' row heights are not touched.
    HideUnpopulatedGridRows ws, shownCount

    Dim dupCount As Long
    dupCount = CountDuplicateMatches(ws)

    Dim sev As Long
    Dim msg As String
    msg = BuildLoadStatus(newCount, shownCount, passedOver, archivedOut, archiveCutoff, _
                          dupCount, readyCount, sev)
    If mBorrowedNote <> "" And fileFormat = "CSV" Then msg = msg & "  " & mBorrowedNote
    SetStatus ws, msg, sev

CleanExit:
    ' The checks before the file is read stop before any batch is open.
    If batchStarted Then modFinance.EndBatch
    modFinance.ReprotectSheet ws
    Exit Sub

CleanFail:
    errNum = Err.Number
    errDesc = Err.description
    If batchStarted Then modFinance.EndBatch
    modFinance.ReprotectSheet ws
    SetStatus ws, "That file couldn't be read because of an unexpected error (" & _
                  modFinance.ErrorDetail(errNum, errDesc) & ").  Check the file, then try again.", modFinance.SEV_ERROR
    Debug.Print "LoadImportFile error: " & errNum & " - " & errDesc
End Sub

' Clears what one load gathers for its status line.
Private Sub ResetLoadNotes()
    mSkippedHeaderLines = 0
    mBadDateLines = ""
    mBadDateCount = 0
    mNoAmountLines = ""
    mNoAmountCount = 0
    mMarkDiffersCount = 0
    mRefIDsIgnored = False
    mLeftOutUnit = "file line"
    mMappingRedone = False
    mAccountNote = ""
    mUnmatchedQuoteLine = 0
    mSkippedLeftOut = 0
End Sub

'----------------------------------------------------------------------------
' BuildLoadStatus - The status line after a load: what was shown, what was
' passed over, what was flagged, and what was left out and why.
'----------------------------------------------------------------------------
Private Function BuildLoadStatus(ByVal newCount As Long, ByVal shownCount As Long, _
                                 ByVal passedOver As Long, ByVal archivedOut As Long, _
                                 ByVal archiveCutoff As Date, ByVal dupCount As Long, _
                                 ByVal readyCount As Long, ByRef sevOut As Long) As String
    Dim msg As String
    sevOut = modFinance.SEV_SUCCESS

    If newCount > shownCount Then
        msg = "This file has " & newCount & " new rows; the oldest " & shownCount & " are shown.  " & _
              "Post or skip them, then choose the file again with Browse to load the rest."
        sevOut = modFinance.SEV_ERROR
    ElseIf newCount = 0 Then
        msg = "No new rows to load."
        sevOut = modFinance.SEV_INFO
    Else
        msg = "Loaded " & shownCount & IIf(shownCount = 1, " row.", " rows.")
    End If

    If readyCount > 0 Then
        msg = msg & "  " & readyCount & IIf(readyCount = 1, " row reads", " rows read") & _
              " Ready:  " & IIf(readyCount = 1, "its", "their") & _
              " payee and category were recognized."
    End If

    If passedOver > 0 Then
        msg = msg & "  " & passedOver & " already in the register " & _
              IIf(passedOver = 1, "was", "were") & " passed over."
    End If
    ' Rows left out as dated on or before the last Periodic Rollover's
    ' cutoff (archiveCutoff)
    If archivedOut > 0 Then
        msg = msg & "  " & modFinance.CountText(archivedOut, "row", "rows") & " dated on or before " & _
              modFinance.FormatDateShort(archiveCutoff) & IIf(archivedOut = 1, " was", " were") & _
              " left out:  the last Periodic Rollover archived that period."
    End If
    If dupCount > 0 Then
        msg = msg & "  " & dupCount & " flagged as " & _
              IIf(dupCount = 1, "a possible duplicate", "possible duplicates") & "."
    End If
    If mBadDateCount > 0 Then
        msg = msg & "  " & mBadDateCount & IIf(mBadDateCount = 1, " row was", " rows were") & _
              " left out because " & IIf(mBadDateCount = 1, "its", "their") & _
              " date could not be read (" & mLeftOutUnit & IIf(mBadDateCount = 1, " ", "s ") & _
              mBadDateLines & IIf(mBadDateCount > LEFT_OUT_LINES_NAMED, ", ...", "") & _
              ").  Check the Date Order setting."
        If sevOut = modFinance.SEV_SUCCESS Then sevOut = modFinance.SEV_ERROR
    End If
    If mNoAmountCount > 0 Then
        msg = msg & "  " & mNoAmountCount & IIf(mNoAmountCount = 1, " row", " rows") & _
              " had no amount (" & mLeftOutUnit & IIf(mNoAmountCount = 1, " ", "s ") & _
              mNoAmountLines & IIf(mNoAmountCount > LEFT_OUT_LINES_NAMED, ", ...", "") & ")."
        If sevOut = modFinance.SEV_SUCCESS Then sevOut = modFinance.SEV_ERROR
    End If
    ' Amounts whose own marks showed a decimal mark other than the setting
    ' were read by their own marks; an amount with a single mark follows
    ' the setting, so the reader is sent to check it
    If mMarkDiffersCount > 0 Then
        msg = msg & "  " & modFinance.CountText(mMarkDiffersCount, "amount does", "amounts do") & _
              " not match the Decimal Mark Format setting and " & _
              IIf(mMarkDiffersCount = 1, "was", "were") & " read as written.  Check that setting."
        If sevOut = modFinance.SEV_SUCCESS Then sevOut = modFinance.SEV_ERROR
    End If
    If mSkippedLeftOut > 0 Then
        msg = msg & "  " & modFinance.CountText(mSkippedLeftOut, "row you skipped is", _
              "rows you skipped are") & " not listed."
    End If
    If mUnmatchedQuoteLine > 0 Then
        msg = msg & "  Line " & mUnmatchedQuoteLine & " has an unmatched quote mark; the rows after " & _
              "it may be missing."
        If sevOut = modFinance.SEV_SUCCESS Then sevOut = modFinance.SEV_ERROR
    End If
    If mSkippedHeaderLines > 0 Then
        msg = msg & "  " & mSkippedHeaderLines & IIf(mSkippedHeaderLines = 1, " line", " lines") & _
              " above the column headings " & IIf(mSkippedHeaderLines = 1, "was", "were") & " skipped."
    End If
    If mRefIDsIgnored Then
        msg = msg & "  The Bank Ref ID column repeats values, so it was not used."
    End If
    If mMappingRedone Then
        msg = msg & "  The saved mapping names columns this file does not have; they were worked out again."
    End If
    If mAccountNote <> "" Then
        msg = msg & "  " & mAccountNote
    End If

    BuildLoadStatus = msg
End Function

'----------------------------------------------------------------------------
' LeaveOutArchivedRows - The rows of a load less those dated on or before
' the last Periodic Rollover's cutoff. The rollover removed that period's
' entries and their Bank Ref IDs, so such a row would match nothing in the
' register and could be posted a second time. leftOut counts the rows left
' out and cutoffDate is that cutoff (0 when the workbook was never rolled
' over, and nothing is left out).
'----------------------------------------------------------------------------
Private Function LeaveOutArchivedRows(rowList As Collection, ByRef leftOut As Long, _
                                      ByRef cutoffDate As Date) As Collection
    Dim result As Collection
    Dim rowItem As Object
    Dim i As Long

    leftOut = 0
    cutoffDate = modRollover.LastRolloverCutoff(False)
    If cutoffDate = 0 Then
        Set LeaveOutArchivedRows = rowList
        Exit Function
    End If
    Set result = New Collection
    For i = 1 To rowList.count
        Set rowItem = rowList(i)
        If Int(CDate(rowItem("TransDate"))) <= cutoffDate Then
            leftOut = leftOut + 1
        Else
            result.Add rowItem
        End If
    Next i
    Set LeaveOutArchivedRows = result
End Function

'----------------------------------------------------------------------------
' DropRepeatedRefIDs - When any Bank Ref ID appears more than once among
' the file's rows, the column is not an ID: every row's ID is blanked, so
' no row is hidden or posted on the strength of it.
'----------------------------------------------------------------------------
Private Sub DropRepeatedRefIDs(ByRef transactions As Collection)
    Dim seen As Object
    Dim i As Long
    Dim refID As String
    Dim repeated As Boolean

    Dim rowItem As Object
    Set seen = CreateObject("Scripting.Dictionary")
    repeated = False
    For i = 1 To transactions.count
        Set rowItem = transactions(i)
        refID = Trim$(CStr(modFinance.Nz(rowItem("BankRefID"), "")))
        If refID <> "" Then
            If seen.Exists(refID) Then
                repeated = True
                Exit For
            End If
            seen.Add refID, True
        End If
    Next i

    If repeated Then
        For i = 1 To transactions.count
            Set rowItem = transactions(i)
            rowItem("BankRefID") = ""
        Next i
        mRefIDsIgnored = True
        Debug.Print "DropRepeatedRefIDs: the file's Bank Ref ID column repeats values; IDs ignored."
    End If
End Sub

'----------------------------------------------------------------------------
' MatchAgainstRegister - Recognizes the file's rows in the register.
'
' Already in the register (passed over, not shown, counted):
'   - the same bank ID on the same account, or
'   - when one side has no bank ID: the same direction (money in or out),
'     the same amount, the same date and the same payee (the register
'     entry's payee is the payee the bank text names, or the bank text),
'     or a memo that is the bank text itself (as a row posted from this
'     sheet keeps it).
' Possibly a duplicate (shown, checked, "Possible duplicate"):
'   - the same direction and amount within DUP_WINDOW_DAYS, a payee that
'     differs on the same date included.
' Each register entry answers for one file row at most, the closest date
' first, and two different bank IDs never match.
'
' Register rows considered: the account's own rows; a split parent counts
' by its split total; a split child never counts (a bank file reports
' the parent total, not its lines).
'----------------------------------------------------------------------------
Private Function MatchAgainstRegister(ByRef transactions As Collection, ByVal accountID As String, _
                                      ByRef passedOverOut As Long) As Collection
    Dim remaining As New Collection
    Dim tbl As ListObject
    Dim i As Long, j As Long

    passedOverOut = 0
    Set tbl = modFinance.GetTable("tbl_Transactions")

    ' --- The register's entries for this account ---
    Dim regCount As Long
    Dim regKey() As String      ' direction and amount
    Dim regDate() As Date
    Dim regRef() As String
    Dim regUsed() As Boolean
    Dim regPayee() As String
    Dim regMemo() As String
    regCount = 0
    ReDim regKey(1 To 1): ReDim regDate(1 To 1): ReDim regRef(1 To 1): ReDim regUsed(1 To 1)
    ReDim regPayee(1 To 1): ReDim regMemo(1 To 1)

    If Not tbl Is Nothing Then
        Dim colAcctID As Long, colDate As Long, colAmt As Long, colType As Long
        Dim colRef As Long, colSplitTotal As Long, colIsSplitParent As Long, colParentID As Long
        Dim colPayee As Long, colMemo As Long
        colAcctID = tbl.ListColumns("AccountID").Index
        colDate = tbl.ListColumns("TransDate").Index
        colAmt = tbl.ListColumns("Amount").Index
        colType = tbl.ListColumns("TransType").Index
        colRef = tbl.ListColumns("BankRefID").Index
        colSplitTotal = tbl.ListColumns("SplitTotal").Index
        colIsSplitParent = tbl.ListColumns("IsSplitParent").Index
        colParentID = tbl.ListColumns("ParentTransID").Index
        colPayee = tbl.ListColumns("PayeeName").Index
        colMemo = tbl.ListColumns("Memo").Index

        Dim rowCount As Long
        rowCount = tbl.ListRows.count
        If rowCount > 0 Then
            ReDim regKey(1 To rowCount): ReDim regDate(1 To rowCount)
            ReDim regRef(1 To rowCount): ReDim regUsed(1 To rowCount)
            ReDim regPayee(1 To rowCount): ReDim regMemo(1 To rowCount)

            Dim vals As Variant
            vals = tbl.DataBodyRange.Value
            Dim r As Long
            Dim matchAmount As Double
            Dim dateVal As Variant
            For r = 1 To rowCount
                If CStr(modFinance.Nz(vals(r, colAcctID), "")) <> accountID Then GoTo NextRegRow
                If Trim$(CStr(modFinance.Nz(vals(r, colParentID), ""))) <> "" Then GoTo NextRegRow
                If modFinance.IsYesOrTrue(vals(r, colIsSplitParent)) Then
                    matchAmount = Abs(CDbl(modFinance.Nz(vals(r, colSplitTotal), 0)))
                Else
                    matchAmount = Abs(CDbl(modFinance.Nz(vals(r, colAmt), 0)))
                End If
                If matchAmount = 0 Then GoTo NextRegRow
                dateVal = vals(r, colDate)
                If Not IsDate(dateVal) Then GoTo NextRegRow

                regCount = regCount + 1
                regKey(regCount) = MatchKey(CStr(modFinance.Nz(vals(r, colType), "")), matchAmount)
                regDate(regCount) = Int(CDate(dateVal))
                regRef(regCount) = Trim$(CStr(modFinance.Nz(vals(r, colRef), "")))
                regPayee(regCount) = Trim$(CStr(modFinance.Nz(vals(r, colPayee), "")))
                regMemo(regCount) = Trim$(CStr(modFinance.Nz(vals(r, colMemo), "")))
                regUsed(regCount) = False
NextRegRow:
            Next r
        End If
    End If

    ' --- Index the register entries by bank ID and by key ---
    Dim refIndex As Object, byKey As Object
    Dim keyList As Collection
    Set refIndex = CreateObject("Scripting.Dictionary")
    Set byKey = CreateObject("Scripting.Dictionary")
    For j = 1 To regCount
        If regRef(j) <> "" Then
            If Not refIndex.Exists(regRef(j)) Then refIndex.Add regRef(j), j
        End If
        If Not byKey.Exists(regKey(j)) Then
            Set keyList = New Collection
            byKey.Add regKey(j), keyList
        End If
        byKey(regKey(j)).Add j
    Next j

    Dim fileCount As Long
    fileCount = transactions.count
    Dim fileState() As Long        ' 0 new, 1 passed over, 2 possible duplicate
    ReDim fileState(1 To fileCount + 1)
    Dim fileKey() As String
    ReDim fileKey(1 To fileCount + 1)
    Dim fileRef() As String
    ReDim fileRef(1 To fileCount + 1)
    Dim fileDate() As Date
    ReDim fileDate(1 To fileCount + 1)

    Dim fileItem As Object
    For i = 1 To fileCount
        Set fileItem = transactions(i)
        fileState(i) = 0
        fileKey(i) = MatchKey(CStr(modFinance.Nz(fileItem("TransType"), "")), _
                              CDbl(modFinance.Nz(fileItem("Amount"), 0)))
        fileRef(i) = Trim$(CStr(modFinance.Nz(fileItem("BankRefID"), "")))
        fileDate(i) = CDate(fileItem("TransDate"))
    Next i

    ' --- Pass 1: the same bank ID ---
    For i = 1 To fileCount
        If fileRef(i) <> "" Then
            If refIndex.Exists(fileRef(i)) Then
                j = CLng(refIndex(fileRef(i)))
                If Not regUsed(j) Then
                    regUsed(j) = True
                    fileState(i) = 1
                End If
            End If
        End If
    Next i

    ' --- Pass 2: the same direction, amount, date and payee (or a memo
    ' that is the bank text), one side without an ID. The payee the bank
    ' text names is found as the grid finds it, once per file row that
    ' needs it. ---
    Dim candidates As Collection
    Dim k As Long
    Dim memMap As Object, ownNames As Object, allNames As Object
    Dim matcher As Collection
    Dim bankText As String, namedPayee As String, payeeKnown As Boolean
    For i = 1 To fileCount
        If fileState(i) <> 0 Then GoTo NextPass2
        If Not byKey.Exists(fileKey(i)) Then GoTo NextPass2
        Set candidates = byKey(fileKey(i))
        payeeKnown = False
        For k = 1 To candidates.count
            j = CLng(candidates(k))
            If regUsed(j) Then GoTo NextCandidate2
            If regDate(j) <> fileDate(i) Then GoTo NextCandidate2
            If fileRef(i) <> "" And regRef(j) <> "" Then GoTo NextCandidate2   ' two IDs that differ
            If Not payeeKnown Then
                If matcher Is Nothing Then
                    Set memMap = modFinance.PayeeMemoryMap()
                    Set allNames = AccountNameSet(accountID, ownNames)
                    Set matcher = BuildPayeeMatcher(memMap, allNames)
                End If
                bankText = Trim$(CStr(modFinance.Nz(transactions(i)("PayeeName"), "")))
                namedPayee = MatchPayeeInText(bankText, matcher)
                payeeKnown = True
            End If
            If Not RegisterEntryAgrees(regPayee(j), regMemo(j), bankText, namedPayee) Then GoTo NextCandidate2
            regUsed(j) = True
            fileState(i) = 1
            Exit For
NextCandidate2:
        Next k
NextPass2:
    Next i

    ' --- Pass 3: the same direction and amount within the window, closest first ---
    Dim pairFile() As Long, pairReg() As Long, pairDiff() As Long
    Dim pairCount As Long
    pairCount = 0
    ReDim pairFile(1 To 64): ReDim pairReg(1 To 64): ReDim pairDiff(1 To 64)
    Dim diffDays As Long
    For i = 1 To fileCount
        If fileState(i) <> 0 Then GoTo NextPass3
        If Not byKey.Exists(fileKey(i)) Then GoTo NextPass3
        Set candidates = byKey(fileKey(i))
        For k = 1 To candidates.count
            j = CLng(candidates(k))
            If regUsed(j) Then GoTo NextCandidate3
            If fileRef(i) <> "" And regRef(j) <> "" Then GoTo NextCandidate3
            diffDays = Abs(Int(regDate(j)) - Int(fileDate(i)))
            If diffDays > DUP_WINDOW_DAYS Then GoTo NextCandidate3
            pairCount = pairCount + 1
            If pairCount > UBound(pairFile) Then
                ReDim Preserve pairFile(1 To pairCount * 2)
                ReDim Preserve pairReg(1 To pairCount * 2)
                ReDim Preserve pairDiff(1 To pairCount * 2)
            End If
            pairFile(pairCount) = i
            pairReg(pairCount) = j
            pairDiff(pairCount) = diffDays
NextCandidate3:
        Next k
NextPass3:
    Next i

    If pairCount > 0 Then
        Dim pairOrder() As Long
        ReDim pairOrder(1 To pairCount)
        For k = 1 To pairCount
            pairOrder(k) = k
        Next k
        SortIndexesByLongKey pairOrder, pairDiff, pairCount
        For k = 1 To pairCount
            i = pairFile(pairOrder(k))
            j = pairReg(pairOrder(k))
            If fileState(i) = 0 And Not regUsed(j) Then
                regUsed(j) = True
                fileState(i) = 2
            End If
        Next k
    End If

    ' --- The rows that go to the grid ---
    Dim rowItem As Object
    For i = 1 To fileCount
        If fileState(i) = 1 Then
            passedOverOut = passedOverOut + 1
        Else
            Set rowItem = transactions(i)
            rowItem("Matched") = (fileState(i) = 2)
            remaining.Add rowItem
        End If
    Next i

    Set MatchAgainstRegister = remaining
End Function

Private Function RegisterEntryAgrees(ByVal registerPayee As String, ByVal registerMemo As String, _
                                     ByVal bankText As String, ByVal namedPayee As String) As Boolean
    ' True when a register entry is the one a bank row describes: its payee
    ' is the payee the bank text is recognized as, or the bank text itself
    ' (an entry posted with the bank's own words), or its memo is the bank
    ' text (a row posted from this sheet keeps the bank's text as its memo,
    ' whatever payee was chosen, and a transfer has none; a card payment's
    ' memo is the bank text after the card-payment tag).
    ' Otherwise its look-alike row is shown as a possible duplicate.
    Const CARD_PAYMENT_TAG As String = "(Credit Card Payment)"
    Dim memoText As String
    RegisterEntryAgrees = False
    memoText = registerMemo
    If Left$(memoText, Len(CARD_PAYMENT_TAG)) = CARD_PAYMENT_TAG Then
        memoText = Trim$(Mid$(memoText, Len(CARD_PAYMENT_TAG) + 1))
    End If
    If bankText <> "" And memoText <> "" Then
        If StrComp(memoText, bankText, vbTextCompare) = 0 Then
            RegisterEntryAgrees = True
            Exit Function
        End If
    End If
    If registerPayee = "" Then Exit Function
    If namedPayee <> "" Then
        If StrComp(registerPayee, namedPayee, vbTextCompare) = 0 Then
            RegisterEntryAgrees = True
            Exit Function
        End If
    End If
    If bankText <> "" Then
        If StrComp(registerPayee, bankText, vbTextCompare) = 0 Then RegisterEntryAgrees = True
    End If
End Function

' The matching key: the direction of the money and the amount in cents.
Private Function MatchKey(ByVal transType As String, ByVal amount As Double) As String
    Dim direction As String
    Select Case transType
        Case "Credit", "TransferIn", "Deposit"
            direction = "in"
        Case Else
            direction = "out"
    End Select
    MatchKey = direction & "|" & CStr(CLng(modFinance.AsMoney(Abs(amount)) * 100))
End Function

'----------------------------------------------------------------------------
' SortIndexesByLongKey - Orders the first n entries of indexes by their
' key (ascending, stable).  A merge sort; a large file stays quick.
'----------------------------------------------------------------------------
Private Sub SortIndexesByLongKey(ByRef indexes() As Long, ByRef keys() As Long, ByVal n As Long)
    Dim runWidth As Long
    Dim scratch() As Long
    Dim lo As Long, midPt As Long, hi As Long
    Dim a As Long, b As Long, out As Long
    If n < 2 Then Exit Sub
    ReDim scratch(1 To n)
    runWidth = 1
    Do While runWidth < n
        lo = 1
        Do While lo <= n
            midPt = lo + runWidth - 1
            If midPt > n Then midPt = n
            hi = lo + 2 * runWidth - 1
            If hi > n Then hi = n
            a = lo: b = midPt + 1: out = lo
            Do While a <= midPt And b <= hi
                If keys(indexes(a)) <= keys(indexes(b)) Then
                    scratch(out) = indexes(a): a = a + 1
                Else
                    scratch(out) = indexes(b): b = b + 1
                End If
                out = out + 1
            Loop
            Do While a <= midPt
                scratch(out) = indexes(a): a = a + 1: out = out + 1
            Loop
            Do While b <= hi
                scratch(out) = indexes(b): b = b + 1: out = out + 1
            Loop
            lo = lo + 2 * runWidth
        Loop
        For a = 1 To n
            indexes(a) = scratch(a)
        Next a
        runWidth = runWidth * 2
    Loop
End Sub

'----------------------------------------------------------------------------
' SortRowsByDate - Puts the parsed rows in date pairOrder, oldest first; rows
' on the same date keep the file's pairOrder.
'----------------------------------------------------------------------------
Private Sub SortRowsByDate(ByRef rowList As Collection)
    Dim n As Long
    Dim i As Long
    Dim indexes() As Long
    Dim keys() As Long
    Dim sorted As New Collection
    Dim rowItem As Object

    n = rowList.count
    If n < 2 Then Exit Sub
    ReDim indexes(1 To n)
    ReDim keys(1 To n)
    For i = 1 To n
        indexes(i) = i
        Set rowItem = rowList(i)
        keys(i) = CLng(CDate(rowItem("TransDate")))
    Next i
    SortIndexesByLongKey indexes, keys, n
    For i = 1 To n
        sorted.Add rowList(indexes(i))
    Next i
    Do While rowList.count > 0
        rowList.Remove 1
    Loop
    For i = 1 To n
        rowList.Add sorted(i)
    Next i
End Sub

'----------------------------------------------------------------------------
' HideUnpopulatedGridRows - hide grid rows past populated count.
' Visibility only.  Row heights are never changed.
'----------------------------------------------------------------------------
Private Sub HideUnpopulatedGridRows(ws As Worksheet, populatedCount As Long)
    Dim gridHdr As Range
    Set gridHdr = ws.Range("IP_GridHeader")
    Dim firstRow As Long
    firstRow = gridHdr.row + 1

    Dim eventsWereOn As Boolean
    eventsWereOn = Application.EnableEvents
    If eventsWereOn Then Application.EnableEvents = False

    ' Unhide every grid row first (handles re-load after a previous Load)
    ws.Rows(firstRow & ":" & (firstRow + GRID_ROW_COUNT - 1)).EntireRow.Hidden = False

    ' Hide the tail beyond populatedCount.
    If populatedCount < GRID_ROW_COUNT Then
        ws.Rows((firstRow + populatedCount) & ":" & (firstRow + GRID_ROW_COUNT - 1)).EntireRow.Hidden = True
    End If

    If eventsWereOn Then Application.EnableEvents = True
End Sub

'----------------------------------------------------------------------------
' ClearImportGrid - Wipe IP_GridData for a fresh load.
' Caller is responsible for BeginBatch and Unprotect.
'----------------------------------------------------------------------------
Private Sub ClearImportGrid(ws As Worksheet)
    Dim eventsWereOn As Boolean
    eventsWereOn = Application.EnableEvents
    If eventsWereOn Then Application.EnableEvents = False

    ' The rows skipped in the list are remembered before it goes
    HarvestSkippedRows ws

    ' Unhide every grid row before clearing - prior loads may have
    ' hidden the tail of the range.
    Dim gridHdr As Range
    Set gridHdr = ws.Range("IP_GridHeader")
    Dim firstRow As Long
    firstRow = gridHdr.row + 1
    ws.Rows(firstRow & ":" & (firstRow + GRID_ROW_COUNT - 1)).EntireRow.Hidden = False

    ws.Range("IP_GridData").ClearContents

    If eventsWereOn Then Application.EnableEvents = True
End Sub

Private Function RowKey(rowItem As Object) As String
    ' What tells one row of a file from another for the skipped-row memory:
    ' where it sits in the file (the CSV line it starts on, or the OFX
    ' transaction's number), which no mapping change, Date Order or Flip
    ' Signs alters, and which tells two identical rows apart.
    RowKey = "L" & CStr(modFinance.Nz(rowItem("FileLine"), ""))
End Function

Private Function FileStamp(ByVal filePath As String) As String
    ' The file's size and the time it was saved: a file saved over at the
    ' same path (a new download) is another file to the skipped-row memory.
    Dim errNum As Long, errDesc As String
    On Error Resume Next
    Err.Clear
    FileStamp = CStr(FileLen(filePath)) & "|" & Format$(FileDateTime(filePath), "yyyymmddhhnnss")
    errNum = Err.Number
    errDesc = Err.description
    On Error GoTo 0
    If errNum <> 0 Then
        Debug.Print "FileStamp: " & filePath & " not read - " & errNum & " - " & errDesc
        FileStamp = ""
    End If
End Function

Private Sub NoteLoadedRowKeys(rowList As Collection)
    ' The RowKey of each row the grid lists, by its RowIndex (its place in
    ' the sorted list).
    Dim i As Long
    Dim keys() As String
    If rowList.count = 0 Then
        mLoadedRowKeys = Empty
        Exit Sub
    End If
    ReDim keys(1 To rowList.count)
    For i = 1 To rowList.count
        keys(i) = RowKey(rowList(i))
    Next i
    mLoadedRowKeys = keys
End Sub

Private Sub HarvestSkippedRows(ws As Worksheet)
    ' Every row of the list now shown whose Status is Skipped is counted in
    ' the skipped-row memory, once: the list is then forgotten, so reading
    ' it again adds nothing.
    Dim gridHdr As Range
    Dim firstRow As Long, firstCol As Long, r As Long
    Dim idx As Variant, rowKeyText As String

    If Not IsArray(mLoadedRowKeys) Then Exit Sub
    If mSkippedRows Is Nothing Then
        Set mSkippedRows = CreateObject("Scripting.Dictionary")
    End If
    Set gridHdr = ws.Range("IP_GridHeader")
    firstRow = gridHdr.row + 1
    firstCol = gridHdr.Column
    For r = firstRow To firstRow + GRID_ROW_COUNT - 1
        If CStr(modFinance.Nz(ws.Cells(r, firstCol + IPGC_STATUS).Value, "")) = STATUS_SKIPPED Then
            idx = ws.Cells(r, firstCol + IPGC_ROWINDEX).Value
            rowKeyText = ""
            If IsNumeric(idx) Then
                If CLng(idx) >= LBound(mLoadedRowKeys) And CLng(idx) <= UBound(mLoadedRowKeys) Then
                    rowKeyText = mLoadedRowKeys(CLng(idx))
                End If
            End If
            If rowKeyText = "" Then
                Debug.Print "HarvestSkippedRows: the skipped row on sheet row " & r & _
                            " has no known place in the file; not remembered."
            Else
                mSkippedRows(rowKeyText) = CLng(modFinance.Nz(mSkippedRows.item(rowKeyText), 0)) + 1
            End If
        End If
    Next r
    mLoadedRowKeys = Empty
End Sub

Private Sub ForgetSkippedRows()
    ' The skipped-row memory starts again empty.
    Set mSkippedRows = CreateObject("Scripting.Dictionary")
    mSkippedFor = ""
    mLoadedRowKeys = Empty
End Sub

Private Function LeaveOutSkippedRows(rowList As Collection) As Collection
    ' The rows of a load less those skipped earlier while this file was
    ' loaded, each skipped row leaving out one row that matches it.
    ' mSkippedLeftOut counts them for the status line.
    Dim result As Collection
    Dim stillOut As Object
    Dim i As Long
    Dim rowKeyText As String

    mSkippedLeftOut = 0
    If mSkippedRows Is Nothing Then
        Set LeaveOutSkippedRows = rowList
        Exit Function
    End If
    If mSkippedRows.count = 0 Then
        Set LeaveOutSkippedRows = rowList
        Exit Function
    End If
    Set stillOut = CreateObject("Scripting.Dictionary")
    For i = 1 To rowList.count
        rowKeyText = RowKey(rowList(i))
        If Not stillOut.Exists(rowKeyText) Then
            stillOut(rowKeyText) = 0
            If mSkippedRows.Exists(rowKeyText) Then stillOut(rowKeyText) = CLng(mSkippedRows(rowKeyText))
        End If
    Next i
    Set result = New Collection
    For i = 1 To rowList.count
        rowKeyText = RowKey(rowList(i))
        If CLng(stillOut(rowKeyText)) > 0 Then
            stillOut(rowKeyText) = CLng(stillOut(rowKeyText)) - 1
            mSkippedLeftOut = mSkippedLeftOut + 1
        Else
            result.Add rowList(i)
        End If
    Next i
    Set LeaveOutSkippedRows = result
End Function

'----------------------------------------------------------------------------
' PopulateClassificationGrid - Writes the first shownCount parsed rows into
' the grid: Match Found / Status / Date / Payee / Amount / Type /
' (Related Account empty) / Category / Description / Bank Ref ID /
' RowIndex / Check number.
'
' Payee and Category come from payee memory when the bank's description
' contains a payee name the workbook knows (a payee that is one of the
' user's account or institution names fills the Category only for the
' import account's own name or institution); otherwise both are empty
' for the editor to fill on Post.  Related Account is always empty on
' load.  Type is a smart default (Charge/Credit per the parser's sign
' reading) so the user can sanity-check the sign convention and toggle
' Flip Signs before per-row edits begin.
'----------------------------------------------------------------------------
Private Sub PopulateClassificationGrid(ws As Worksheet, transactions As Collection, _
                                       ByVal shownCount As Long, ByVal accountID As String)
    Dim gridHdr As Range
    Set gridHdr = ws.Range("IP_GridHeader")
    Dim firstCol As Long, firstRow As Long
    firstCol = gridHdr.Column
    firstRow = gridHdr.row + 1

    Dim eventsWereOn As Boolean
    eventsWereOn = Application.EnableEvents
    If eventsWereOn Then Application.EnableEvents = False

    ' Payee memory: a row whose bank text names one of the user's payees
    ' (MatchPayeeInText: the name's words together, run together, or all
    ' found apart; the best-found name wins) gets that payee, and the
    ' category the payee was last used with - unless the name is one of the
    ' user's own accounts or institutions other than the import account,
    ' when the row is a payment or transfer between accounts and the
    ' category is left for the editor.
    Dim memMap As Object, ownNames As Object, allNames As Object
    Dim matcher As Collection
    Set memMap = modFinance.PayeeMemoryMap()
    Set allNames = AccountNameSet(accountID, ownNames)
    Set matcher = BuildPayeeMatcher(memMap, allNames)

    Dim i As Long, gridRow As Long
    Dim t As Object   ' Scripting.Dictionary
    Dim matchedPayee As String, suggestedCat As String

    For i = 1 To shownCount
        Set t = transactions(i)
        gridRow = firstRow + i - 1
        matchedPayee = MatchPayeeInText(CStr(modFinance.Nz(t("PayeeName"), "")), matcher)
        suggestedCat = ""
        If matchedPayee <> "" Then
            suggestedCat = ImportSuggestedCategory(matchedPayee, memMap, allNames, ownNames)
        End If
        ws.Cells(gridRow, firstCol + IPGC_MATCHED).Value = modFinance.IsYesOrTrue(t("Matched"))
        ws.Cells(gridRow, firstCol + IPGC_STATUS).Value = STATUS_PENDING
        ws.Cells(gridRow, firstCol + IPGC_DATE).Value = t("TransDate")
        ws.Cells(gridRow, firstCol + IPGC_PAYEE).Value = matchedPayee
        ws.Cells(gridRow, firstCol + IPGC_AMOUNT).Value = modFinance.AsMoney(CDbl(modFinance.Nz(t("Amount"), 0)))
        ws.Cells(gridRow, firstCol + IPGC_TYPE).Value = CStr(modFinance.Nz(t("TransType"), "Charge"))
        ws.Cells(gridRow, firstCol + IPGC_RELACCT).Value = ""
        ws.Cells(gridRow, firstCol + IPGC_CATEGORY).Value = suggestedCat
        ws.Cells(gridRow, firstCol + IPGC_DESCRIPTION).Value = CStr(modFinance.Nz(t("PayeeName"), ""))
        ws.Cells(gridRow, firstCol + IPGC_BANKREFID).Value = CStr(modFinance.Nz(t("BankRefID"), ""))
        ws.Cells(gridRow, firstCol + IPGC_ROWINDEX).Value = i
        ws.Cells(gridRow, firstCol + IPGC_CHECKNUM).Value = CStr(modFinance.Nz(t("CheckNumber"), ""))
    Next i

    If eventsWereOn Then Application.EnableEvents = True
End Sub

'----------------------------------------------------------------------------
' UpdateRowStatus - Recompute Status for one grid row and write it.
' Called from Import Bank Records Worksheet_Change when the grid's matched column toggles on
' an IP_GridData row, and from LoadImportFile after initial population.
' "Posted" is terminal - never overwritten here.
'----------------------------------------------------------------------------
Public Sub UpdateRowStatus(ByVal gridRowNum As Long)
    Dim ws As Worksheet
    Set ws = GetImportSheet()

    Dim gridHdr As Range
    Set gridHdr = ws.Range("IP_GridHeader")
    Dim firstCol As Long, firstRow As Long
    firstCol = gridHdr.Column
    firstRow = gridHdr.row + 1

    If gridRowNum < firstRow Or gridRowNum >= firstRow + GRID_ROW_COUNT Then Exit Sub

    ' Skip empty rows - guard against rare events on cells beyond
    ' the last populated grid row.
    If ws.Cells(gridRowNum, firstCol + IPGC_DATE).Value = "" Then Exit Sub

    Dim newStatus As String
    newStatus = ComputeRowStatus(ws, gridRowNum, firstCol)

    Dim eventsWereOn As Boolean
    eventsWereOn = Application.EnableEvents
    If eventsWereOn Then Application.EnableEvents = False

    ws.Cells(gridRowNum, firstCol + IPGC_STATUS).Value = newStatus

    If eventsWereOn Then Application.EnableEvents = True
End Sub

Private Function ComputeRowStatus(ws As Worksheet, gridRowNum As Long, firstCol As Long) As String
    Dim curStatus As String
    curStatus = CStr(modFinance.Nz(ws.Cells(gridRowNum, firstCol + IPGC_STATUS).Value, ""))
    If curStatus = STATUS_POSTED Then
        ComputeRowStatus = STATUS_POSTED
        Exit Function
    End If

    ' A checked row is a possible duplicate: it is kept out of the balance
    ' impact and refused by Post Row until the user unchecks it.
    If modFinance.IsYesOrTrue(ws.Cells(gridRowNum, firstCol + IPGC_MATCHED).Value) Then
        ComputeRowStatus = STATUS_POSSIBLE_DUP
        Exit Function
    End If

    ' A row is Ready when it could post as it stands: a Charge or Credit
    ' with a payee, an active category, a date and an amount above zero
    ' (payee memory fills the payee and category at load); a row of another
    ' type when its payee and related account are filled. Otherwise Pending.
    Dim payeeVal As String, typeVal As String, relAcctVal As String, catID As String
    payeeVal = Trim$(CStr(modFinance.Nz(ws.Cells(gridRowNum, firstCol + IPGC_PAYEE).Value, "")))
    typeVal = Trim$(CStr(modFinance.Nz(ws.Cells(gridRowNum, firstCol + IPGC_TYPE).Value, "")))
    relAcctVal = Trim$(CStr(modFinance.Nz(ws.Cells(gridRowNum, firstCol + IPGC_RELACCT).Value, "")))

    Dim isReady As Boolean
    isReady = False
    Select Case typeVal
        Case "Charge", "Credit"
            isReady = (ReadyRowProblem(ws, gridRowNum, firstCol, catID) = "")
        Case "Transfer Out", "Transfer In", "CC Payment", "Loan Payment"
            isReady = (payeeVal <> "" And relAcctVal <> "")
    End Select

    If isReady Then
        ComputeRowStatus = STATUS_READY
    Else
        ComputeRowStatus = STATUS_PENDING
    End If
End Function

'----------------------------------------------------------------------------
' RecalcBalanceImpact - Sums signed balance impact of every row still to
' be dealt with (Skipped, Possible duplicate and Posted excluded; a posted
' row has already changed the account balance).
'----------------------------------------------------------------------------
Public Sub RecalcBalanceImpact()
    Dim ws As Worksheet
    Set ws = GetImportSheet()

    Dim accountName As String, accountID As String, accountClass As String
    accountName = Trim$(CStr(modFinance.Nz(ws.Range("Import_Account").Value, "")))
    accountID = modFinance.GetAccountIDByName(accountName)

    Dim eventsWereOn As Boolean
    eventsWereOn = Application.EnableEvents
    If eventsWereOn Then Application.EnableEvents = False

    If accountID = "" Then
        ws.Range("IP_BalanceImpact").Value = 0
        If eventsWereOn Then Application.EnableEvents = True
        Exit Sub
    End If

    accountClass = modFinance.GetAccountClass(accountID)

    Dim gridHdr As Range
    Set gridHdr = ws.Range("IP_GridHeader")
    Dim firstCol As Long, firstRow As Long
    firstCol = gridHdr.Column
    firstRow = gridHdr.row + 1

    Dim total As Double, gridRow As Long
    Dim statusVal As String, amt As Double, typeVal As String

    For gridRow = firstRow To firstRow + GRID_ROW_COUNT - 1
        If ws.Cells(gridRow, firstCol + IPGC_DATE).Value = "" Then Exit For
        statusVal = CStr(modFinance.Nz(ws.Cells(gridRow, firstCol + IPGC_STATUS).Value, ""))
        If statusVal <> STATUS_SKIPPED And statusVal <> STATUS_POSTED And statusVal <> STATUS_POSSIBLE_DUP Then
            amt = CDbl(modFinance.Nz(ws.Cells(gridRow, firstCol + IPGC_AMOUNT).Value, 0))
            typeVal = CStr(modFinance.Nz(ws.Cells(gridRow, firstCol + IPGC_TYPE).Value, ""))
            total = total + CalcSignedImpact(amt, typeVal, accountClass)
        End If
    Next gridRow

    ws.Range("IP_BalanceImpact").Value = modFinance.AsMoney(total)

    If eventsWereOn Then Application.EnableEvents = True
End Sub

'----------------------------------------------------------------------------
' ShowResultsSection - Reveal Import_ResultsSection (grid header, grid data,
'                      summary).  Keeps Import_IPEArea hidden - the IPE
'                      editor only appears when the user double-clicks a
'                      grid row (PopulateInputArea).
'----------------------------------------------------------------------------
Public Sub ShowResultsSection(ws As Worksheet)
    Dim eventsWereOn As Boolean
    eventsWereOn = Application.EnableEvents
    If eventsWereOn Then Application.EnableEvents = False

    On Error Resume Next
    ws.Range("Import_ResultsSection").EntireRow.Hidden = False
    On Error GoTo 0

    ToggleResultsSectionShapes ws, True

    ' IPE area stays hidden until a row is loaded via PopulateInputArea.
    ' Rows + shapes both managed: row hide alone is unreliable per the
    ' existing note in ToggleResultsSectionShapes.
    On Error Resume Next
    ws.Range("Import_IPEArea").EntireRow.Hidden = True
    On Error GoTo 0
    ToggleIPEAreaShapes ws, False

    If eventsWereOn Then Application.EnableEvents = True
End Sub

Public Sub HideResultsSection(ws As Worksheet)
    Dim eventsWereOn As Boolean
    eventsWereOn = Application.EnableEvents
    If eventsWereOn Then Application.EnableEvents = False

    On Error Resume Next
    ws.Range("Import_ResultsSection").EntireRow.Hidden = True
    On Error GoTo 0

    ToggleResultsSectionShapes ws, False

    If eventsWereOn Then Application.EnableEvents = True
End Sub

' Walk every shape on the sheet and set its visibility based on whether its
' anchor row falls inside Import_ResultsSection.
Private Sub ToggleResultsSectionShapes(ws As Worksheet, makeVisible As Boolean)
    Dim sec As Range
    On Error Resume Next
    Set sec = ws.Range("Import_ResultsSection")
    On Error GoTo 0
    If sec Is Nothing Then Exit Sub

    Dim firstRow As Long, lastRow As Long
    firstRow = sec.row
    lastRow = sec.row + sec.Rows.count - 1

    Dim shp As Shape, anchorRow As Long
    On Error Resume Next
    For Each shp In ws.Shapes
        anchorRow = 0
        anchorRow = shp.TopLeftCell.row
        If anchorRow >= firstRow And anchorRow <= lastRow Then
            shp.visible = makeVisible
        End If
    Next shp
    On Error GoTo 0
End Sub

' Refresh ResultsSection visibility based on whether the grid has data.
' Called from Import Bank Records Worksheet_Activate, with events off and the
' sheet unprotected.  The rows past the last populated one stay hidden.  A
' row open in the Selected Row Editor stays open as it was left: the grid
' rows below it stay hidden and the editor is not touched, unless its rows
' were hidden, when it is shown again with the sections its type uses.  An
' open row the list no longer holds is closed.
Public Sub RefreshResultsSectionVisibility()
    Dim ws As Worksheet
    Set ws = GetImportSheet()

    Dim populated As Long, openRow As Long, stale As Boolean
    populated = CountPopulatedGridRows(ws)
    openRow = OpenGridRow(ws, populated, stale)
    If stale Then
        Debug.Print "RefreshResultsSectionVisibility: the row open in the Selected Row Editor is " & _
                    "no longer in the list; the editor is closed."
        CloseOpenRow ws
    End If

    If populated = 0 Then
        HideResultsSection ws
    ElseIf openRow = 0 Then
        ShowResultsSection ws
        HideUnpopulatedGridRows ws, populated
    Else
        ShowGridKeepingEditor ws, populated
        ShowOpenRowEditor ws, openRow
    End If
End Sub

'----------------------------------------------------------------------------
' OpenGridRow - the sheet row of the grid row open in the Selected Row
'   Editor (IPE_SelectedGridRow), or 0 when none is open.  stale is True
'   when the cell names a row the list no longer holds (past the populated
'   rows, or a posted row); 0 is returned then too.
'----------------------------------------------------------------------------
Private Function OpenGridRow(ws As Worksheet, ByVal populated As Long, _
                             ByRef stale As Boolean) As Long
    Dim v As Variant, r As Long
    Dim gridHdr As Range, firstRow As Long, firstCol As Long

    OpenGridRow = 0
    stale = False
    v = ws.Range("IPE_SelectedGridRow").Value
    If Trim$(modFinance.CellKey(v)) = "" Then Exit Function
    If Not IsNumeric(v) Then
        stale = True
        Exit Function
    End If
    If Abs(CDbl(v)) > ws.Rows.count Then
        stale = True
        Exit Function
    End If
    r = CLng(v)
    If r = 0 Then Exit Function

    Set gridHdr = ws.Range("IP_GridHeader")
    firstRow = gridHdr.row + 1
    firstCol = gridHdr.Column
    If r < firstRow Or r > firstRow + populated - 1 Then
        stale = True
        Exit Function
    End If
    If CStr(modFinance.Nz(ws.Cells(r, firstCol + IPGC_STATUS).Value, "")) = STATUS_POSTED Then
        stale = True
        Exit Function
    End If
    OpenGridRow = r
End Function

'----------------------------------------------------------------------------
' ShowGridKeepingEditor - ShowResultsSection for a list with a row open:
'   shows the results section's rows outside the Selected Row Editor and
'   the section's shapes, leaves the editor's rows as they are, and hides
'   the grid rows past the populated ones.
'----------------------------------------------------------------------------
Private Sub ShowGridKeepingEditor(ws As Worksheet, ByVal populated As Long)
    Dim sec As Range, ipe As Range
    Dim firstRow As Long, lastRow As Long, ipeFirst As Long, ipeLast As Long
    Dim topEnd As Long
    Dim eventsWereOn As Boolean

    eventsWereOn = Application.EnableEvents
    If eventsWereOn Then Application.EnableEvents = False

    Set sec = ws.Range("Import_ResultsSection")
    Set ipe = ws.Range("Import_IPEArea")
    firstRow = sec.row
    lastRow = sec.row + sec.Rows.count - 1
    ipeFirst = ipe.row
    ipeLast = ipe.row + ipe.Rows.count - 1

    topEnd = ipeFirst - 1
    If topEnd > lastRow Then topEnd = lastRow
    If topEnd >= firstRow Then ws.Rows(firstRow & ":" & topEnd).EntireRow.Hidden = False
    If lastRow > ipeLast Then ws.Rows((ipeLast + 1) & ":" & lastRow).EntireRow.Hidden = False
    ToggleResultsSectionShapes ws, True
    HideUnpopulatedGridRows ws, populated

    If eventsWereOn Then Application.EnableEvents = True
End Sub

'----------------------------------------------------------------------------
' ShowOpenRowEditor - shows the Selected Row Editor of the open grid row
'   openRow and hides the grid rows below it.  An editor whose rows show is
'   left exactly as it is; one whose rows were hidden is shown with the
'   sections its type uses and, for a Charge or Credit with split lines
'   filled in, the Split Line Entries too (whether they were showing is
'   not stored, so the filled lines decide).  The caller holds the sheet
'   unprotected.
'----------------------------------------------------------------------------
Private Sub ShowOpenRowEditor(ws As Worksheet, ByVal openRow As Long)
    Dim ipe As Range, sType As String
    Dim eventsWereOn As Boolean

    eventsWereOn = Application.EnableEvents
    If eventsWereOn Then Application.EnableEvents = False

    Set ipe = ws.Range("Import_IPEArea")
    If ipe.Rows(1).EntireRow.Hidden Then
        ipe.EntireRow.Hidden = False
        sType = CStr(modFinance.Nz(ws.Range("IPE_Type").Value, ""))
        RefreshIPESectionVisibility sType
        If sType = "Charge" Or sType = "Credit" Then
            If SplitLinesFilled(ws) Then ws.Range("IPE_SplitSection").EntireRow.Hidden = False
        End If
        Debug.Print "ShowOpenRowEditor: the Selected Row Editor of the open row was hidden; it is shown again."
    End If
    ToggleIPEAreaShapes ws, True

    If eventsWereOn Then Application.EnableEvents = True
    HideGridBelow openRow
End Sub

' True when any of the editor's eight split lines holds something.
Private Function SplitLinesFilled(ws As Worksheet) As Boolean
    Dim i As Long, part As Variant
    SplitLinesFilled = False
    For i = 1 To 8
        For Each part In Array("IPE_SplitDesc", "IPE_SplitCat", "IPE_SplitAmt")
            If Trim$(modFinance.CellKey(ws.Range(CStr(part) & i).Value)) <> "" Then
                SplitLinesFilled = True
                Exit Function
            End If
        Next part
    Next i
End Function

'----------------------------------------------------------------------------
' CloseOpenRow - empties the Selected Row Editor, forgets its row and hides
'   it (rows and shapes): after a post, a skip or Cancel Row Edit
'   (ClearInputArea), when the file is read again (LoadImportFile), when
'   the results are cleared (ClearImportResults) and when the open row is
'   no longer in the list.  The caller holds the sheet unprotected.
'----------------------------------------------------------------------------
Private Sub CloseOpenRow(ws As Worksheet)
    Dim eventsWereOn As Boolean
    eventsWereOn = Application.EnableEvents
    If eventsWereOn Then Application.EnableEvents = False

    ClearIPEBaseFields ws
    ClearIPESectionFields ws
    modFinance.PayeeMemoryApply ws, "IPE_Category", "Forget"
    ws.Range("IPE_SelectedGridRow").Value = ""
    ws.Range("IPE_SelectedRowIndex").Value = ""
    RefreshIPESectionVisibility ""

    On Error Resume Next
    ws.Range("Import_IPEArea").EntireRow.Hidden = True
    On Error GoTo 0
    ToggleIPEAreaShapes ws, False

    If eventsWereOn Then Application.EnableEvents = True
End Sub

' Walk grid rows from the first data row, counting until we hit one with
' an empty Date cell.  Returns 0 if the grid is empty.
Private Function CountPopulatedGridRows(ws As Worksheet) As Long
    Dim gridHdr As Range
    Set gridHdr = ws.Range("IP_GridHeader")
    Dim firstCol As Long, firstRow As Long
    firstCol = gridHdr.Column
    firstRow = gridHdr.row + 1

    Dim cnt As Long, gridRow As Long
    For gridRow = firstRow To firstRow + GRID_ROW_COUNT - 1
        If ws.Cells(gridRow, firstCol + IPGC_DATE).Value = "" Then Exit For
        cnt = cnt + 1
    Next gridRow
    CountPopulatedGridRows = cnt
End Function

'----------------------------------------------------------------------------
' UpdateMappingSectionVisibility - hide/show the CSV mapping section and
' the Account in File row by Import_Format.  CSV -> the mapping section;
' OFX/QFX -> the Account in File row; anything else -> neither.
'----------------------------------------------------------------------------
Public Sub UpdateMappingSectionVisibility()
    Dim ws As Worksheet
    Set ws = GetImportSheet()

    Dim fmt As String
    fmt = UCase$(Trim$(CStr(modFinance.Nz(ws.Range("Import_Format").Value, ""))))
    Dim isCSV As Boolean, isOFX As Boolean
    isCSV = (fmt = "CSV")
    isOFX = (fmt = "OFX" Or fmt = "QFX")

    Dim eventsWereOn As Boolean
    eventsWereOn = Application.EnableEvents
    If eventsWereOn Then Application.EnableEvents = False

    Dim mapRows As Range
    Set mapRows = modFinance.NamedRangeOrNothing("Import_MappingSection")
    If mapRows Is Nothing Then
        Debug.Print "modImport: named range 'Import_MappingSection' is not defined; the mapping card is not toggled."
    Else
        mapRows.EntireRow.Hidden = Not isCSV
    End If

    Dim acctRow As Range
    Set acctRow = modFinance.NamedRangeOrNothing("Import_AccountInFileSection")
    If acctRow Is Nothing Then
        Debug.Print "modImport: named range 'Import_AccountInFileSection' is not defined; the Account in File row is not toggled."
    Else
        acctRow.EntireRow.Hidden = Not isOFX
    End If

    LandSelectionOutsideHiddenRows ws

    If eventsWereOn Then Application.EnableEvents = True
End Sub

'----------------------------------------------------------------------------
' LandSelectionOutsideHiddenRows - When the Import Bank Records worksheet is
' in view and its active cell sits in a row that is now hidden, typing
' would go into a cell nobody can see: the selection moves to the Account
' field, the first thing to fill on the sheet.
'----------------------------------------------------------------------------
Private Sub LandSelectionOutsideHiddenRows(ws As Worksheet)
    If Not ActiveSheet Is ws Then Exit Sub
    If ActiveCell Is Nothing Then Exit Sub
    If Not ActiveCell.EntireRow.Hidden Then Exit Sub

    Dim landing As Range
    Set landing = modFinance.NamedRangeOrNothing("Import_Account")
    If landing Is Nothing Then
        Debug.Print "modImport: named cell 'Import_Account' is not defined; the selection stays in a hidden row."
        Exit Sub
    End If
    If landing.EntireRow.Hidden Then
        Debug.Print "modImport: the Account field's row is hidden; the selection stays where it is."
        Exit Sub
    End If

    On Error Resume Next
    Err.Clear
    landing.Select
    If Err.Number <> 0 Then
        Debug.Print "LandSelectionOutsideHiddenRows: selection not moved: " & Err.Number & " - " & Err.description
        Err.Clear
    End If
    On Error GoTo 0
End Sub

'----------------------------------------------------------------------------
' CountDuplicateMatches - helper for the Load status message.
'----------------------------------------------------------------------------
Private Function CountDuplicateMatches(ws As Worksheet) As Long
    Dim gridHdr As Range
    Set gridHdr = ws.Range("IP_GridHeader")
    Dim firstCol As Long, firstRow As Long
    firstCol = gridHdr.Column
    firstRow = gridHdr.row + 1

    Dim cnt As Long, gridRow As Long
    For gridRow = firstRow To firstRow + GRID_ROW_COUNT - 1
        If ws.Cells(gridRow, firstCol + IPGC_DATE).Value = "" Then Exit For
        If modFinance.IsYesOrTrue(ws.Cells(gridRow, firstCol + IPGC_MATCHED).Value) Then
            cnt = cnt + 1
        End If
    Next gridRow
    CountDuplicateMatches = cnt
End Function

'============================================================
' IPE per-row edit area
'   HandleGridDoubleClick   - Import Bank Records dispatch entry point
'   PopulateInputArea       - Load grid row -> IPE fields + sections
'   ToggleIPEType           - User-driven Type change handler
'   HideGridBelow           - Row-hide-below active row
'   ShowAllGridRows         - Restore grid rows up to populated count
'   ClearInputArea          - Cancel handler (and post-Post cleanup)
'============================================================

'----------------------------------------------------------------------------
' HandleGridDoubleClick - Import Bank Records Worksheet_BeforeDoubleClick dispatch.
'   Returns True when the event has been handled (caller sets Cancel=True).
'   Returns False to let Excel handle the double-click normally.
'
'   Cases:
'     - Target outside IP_GridData       -> return False (let Excel handle)
'     - Target in Matched column -> return True (suppress edit mode;
'                                            single-click toggles checkbox;
'                                            a line in the Immediate window)
'     - Empty grid row (Date blank)      -> return True (suppress; no IPE pop)
'     - Same row already in IPE          -> return True (its editor shown
'                                            again if its rows were hidden)
'     - Different row in IPE             -> confirm-discard dialog;
'                                            Yes -> load new; No -> keep
'     - Otherwise                        -> load + hide-below; return True
'----------------------------------------------------------------------------
Public Function HandleGridDoubleClick(ByVal target As Range) As Boolean
    Dim ws As Worksheet
    Dim errNum As Long, errDesc As String
    Dim eventsWereOn As Boolean, inGrid As Boolean, unprotected As Boolean
    Dim screenWasOn As Boolean, holding As Boolean

    eventsWereOn = Application.EnableEvents
    On Error GoTo CleanFail

    Set ws = GetImportSheet()

    Dim rgGridData As Range, rgGridHdr As Range
    Set rgGridData = ws.Range("IP_GridData")
    Set rgGridHdr = ws.Range("IP_GridHeader")
    Dim firstCol As Long
    firstCol = rgGridHdr.Column

    ' Outside the grid: let Excel handle (e.g., a double-click inside the
    ' IPE input area could be a normal cell edit).
    If Intersect(target, rgGridData) Is Nothing Then
        HandleGridDoubleClick = False
        Exit Function
    End If
    ' A grid cell is never left to Excel's own double-click, even when this
    ' routine fails partway.
    inGrid = True

    ' Matched checkbox column: suppress edit mode but take no further action.
    ' A line says so: a double-click that seems to do nothing leaves a trace.
    If target.Column = firstCol Then
        Debug.Print "HandleGridDoubleClick: a double-click on Match Found does not open the row; " & _
                    "double-click another cell of the row."
        HandleGridDoubleClick = True
        Exit Function
    End If

    ' Empty row (rows past the populated count): no-op.
    Dim sheetRow As Long
    sheetRow = target.row
    If ws.Cells(sheetRow, firstCol + IPGC_DATE).Value = "" Then
        HandleGridDoubleClick = True
        Exit Function
    End If

    ' Posted rows are terminal - block edit attempts.
    ' Surfaced as a brief MsgBox so the user knows why the row didn't load.
    If CStr(modFinance.Nz(ws.Cells(sheetRow, firstCol + IPGC_STATUS).Value, "")) _
       = STATUS_POSTED Then
        MsgBox "This row has already been posted and cannot be edited.", _
               vbInformation, "Row Already Posted"
        HandleGridDoubleClick = True
        Exit Function
    End If

    ' From here on we own the event.
    HandleGridDoubleClick = True

    ' The row already open: its editor stays as it is, or shows again if
    ' its rows were hidden.
    Dim currentRow As Variant
    currentRow = ws.Range("IPE_SelectedGridRow").Value
    If IsNumeric(currentRow) Then
        If CLng(currentRow) = sheetRow Then
            If ws.Range("Import_IPEArea").Rows(1).EntireRow.Hidden Then
                screenWasOn = Application.ScreenUpdating
                Application.ScreenUpdating = False
                holding = True
                Application.EnableEvents = False
                modFinance.UnprotectSheet ws
                unprotected = True
                ShowOpenRowEditor ws, sheetRow
                modFinance.ReprotectSheet ws
                unprotected = False
                Application.EnableEvents = eventsWereOn
                Application.ScreenUpdating = screenWasOn
                holding = False
            Else
                Debug.Print "HandleGridDoubleClick: that row is already open in the Selected Row Editor."
            End If
            Exit Function
        End If
        If CLng(currentRow) > 0 Then
            Dim resp As VbMsgBoxResult
            resp = MsgBox( _
                "Discard the currently loaded transaction and load the new one?", _
                vbYesNo + vbQuestion, _
                "Discard Current Edit?")
            If resp <> vbYes Then Exit Function
        End If
    End If

    ' The editor opens with only the sections its type uses and the rows
    ' below the chosen one hidden; the screen is held until all of that is
    ' done and left as it was found, so the editor appears once.
    screenWasOn = Application.ScreenUpdating
    Application.ScreenUpdating = False
    holding = True
    Application.EnableEvents = False
    PopulateInputArea sheetRow
    HideGridBelow sheetRow
    Application.EnableEvents = eventsWereOn
    Application.ScreenUpdating = screenWasOn
    holding = False
    Exit Function

CleanFail:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "HandleGridDoubleClick error: " & errNum & " - " & errDesc
    If unprotected Then modFinance.ReprotectSheet ws
    Application.EnableEvents = eventsWereOn
    If holding Then Application.ScreenUpdating = screenWasOn
    HandleGridDoubleClick = inGrid
End Function

'----------------------------------------------------------------------------
' PopulateInputArea - Load a grid row's values into the IPE_* fields and
'                     show the correct type-specific section(s).
'                     Writes IPE_SelectedGridRow and IPE_SelectedRowIndex so
'                     the active-edit CF rule lights up the source row.
'                     Reveals the IPE area (which is kept hidden by
'                     LoadImportFile / ShowResultsSection until the user
'                     selects a row to edit).
'
'   Order of operations matters:
'     1. Write IPE field values
'     2. Write IPE_SelectedGridRow / SelectedRowIndex
'     3. Unhide Import_IPEArea (all rows of the editor area -> visible)
'     4. Show IPE-area shapes
'     5. RefreshIPESectionVisibility (per-section Hidden) - LAST so
'        non-active sections re-hide on top of step 3's blanket unhide.
'----------------------------------------------------------------------------
Public Sub PopulateInputArea(ByVal gridSheetRow As Long)
    Dim eventsWereOn As Boolean
    eventsWereOn = Application.EnableEvents
    If eventsWereOn Then Application.EnableEvents = False

    On Error GoTo CleanFail

    Dim ws As Worksheet
    Set ws = GetImportSheet()

    modFinance.UnprotectSheet ws

    Dim gridHdr As Range
    Set gridHdr = ws.Range("IP_GridHeader")
    Dim firstCol As Long
    firstCol = gridHdr.Column

    Dim vDate As Variant, vAmount As Variant, vRowIndex As Variant
    Dim sPayee As String, sType As String, sRelAcct As String
    Dim sCategory As String, sDescription As String
    Dim sCheckNum As String, sBankRef As String

    vDate = ws.Cells(gridSheetRow, firstCol + IPGC_DATE).Value
    vAmount = ws.Cells(gridSheetRow, firstCol + IPGC_AMOUNT).Value
    sPayee = CStr(modFinance.Nz(ws.Cells(gridSheetRow, firstCol + IPGC_PAYEE).Value, ""))
    sType = CStr(modFinance.Nz(ws.Cells(gridSheetRow, firstCol + IPGC_TYPE).Value, ""))
    sRelAcct = CStr(modFinance.Nz(ws.Cells(gridSheetRow, firstCol + IPGC_RELACCT).Value, ""))
    sCategory = CStr(modFinance.Nz(ws.Cells(gridSheetRow, firstCol + IPGC_CATEGORY).Value, ""))
    sDescription = CStr(modFinance.Nz(ws.Cells(gridSheetRow, firstCol + IPGC_DESCRIPTION).Value, ""))
    sCheckNum = CStr(modFinance.Nz(ws.Cells(gridSheetRow, firstCol + IPGC_CHECKNUM).Value, ""))
    sBankRef = CStr(modFinance.Nz(ws.Cells(gridSheetRow, firstCol + IPGC_BANKREFID).Value, ""))
    vRowIndex = ws.Cells(gridSheetRow, firstCol + IPGC_ROWINDEX).Value

    If sType = "" Then sType = "Charge"

    ShowIPEMode ws, "Editing transaction - click Post Row when ready, or Cancel to discard."
    ws.Range("IPE_Date").Value = vDate
    ws.Range("IPE_Amount").Value = vAmount
    ws.Range("IPE_Description").Value = sDescription
    ws.Range("IPE_Payee").Value = sPayee
    ws.Range("IPE_Memo").Value = sDescription
    ws.Range("IPE_Type").Value = sType
    ' The bank's check number and reference ID are shown, never edited.
    SetCellByName ws, "IPE_CheckNo", sCheckNum
    SetCellByName ws, "IPE_BankRefID", sBankRef

    ClearIPESectionFields ws

    Select Case sType
        Case "Charge", "Credit"
            ws.Range("IPE_Category").Value = sCategory
            ' A loaded row's category came from payee memory, so a new payee
            ' may replace it; an empty one leaves nothing to track.
            modFinance.PayeeMemoryApply ws, "IPE_Category", "Track", sCategory
        Case "Transfer Out", "Transfer In"
            ws.Range("IPE_DestAccount").Value = sRelAcct
        Case "CC Payment"
            ws.Range("IPE_CCAccount").Value = sRelAcct
        Case "Loan Payment"
            ws.Range("IPE_LoanAccount").Value = sRelAcct
    End Select

    ws.Range("IPE_SelectedGridRow").Value = gridSheetRow
    ws.Range("IPE_SelectedRowIndex").Value = vRowIndex

    ' Reveal the IPE editing area (rows + shapes) - blanket unhide.
    On Error Resume Next
    ws.Range("Import_IPEArea").EntireRow.Hidden = False
    On Error GoTo CleanFail
    ToggleIPEAreaShapes ws, True

    ' Apply per-section visibility LAST so the non-active sections
    ' re-hide on top of the blanket unhide above.  Order matters.
    RefreshIPESectionVisibility sType

CleanExit:
    modFinance.ReprotectSheet ws
    If eventsWereOn Then Application.EnableEvents = True
    Exit Sub
CleanFail:
    Debug.Print "PopulateInputArea error: " & Err.Number & " - " & Err.description
    GoTo CleanExit
End Sub

'----------------------------------------------------------------------------
' ToggleIPEType - Import Bank Records Worksheet_Change handler for IPE_Type edits.
'   Clears all section-owned fields (Category, DestAccount, CCAccount,
'   LoanAccount, Split Line Entries), then shows the section appropriate
'   to the new Type.
'
'   "Clear everything on Type change" mirrors AR's ToggleEntryType pattern
'   and avoids stale data leaking across a Type switch.
'----------------------------------------------------------------------------
Public Sub ToggleIPEType()
    Dim eventsWereOn As Boolean
    eventsWereOn = Application.EnableEvents
    If eventsWereOn Then Application.EnableEvents = False

    On Error GoTo CleanFail

    Dim ws As Worksheet
    Set ws = GetImportSheet()

    modFinance.UnprotectSheet ws

    Dim sType As String
    sType = CStr(modFinance.Nz(ws.Range("IPE_Type").Value, ""))

    ClearIPESectionFields ws
    RefreshIPESectionVisibility sType

CleanExit:
    modFinance.ReprotectSheet ws
    If eventsWereOn Then Application.EnableEvents = True
    Exit Sub
CleanFail:
    Debug.Print "ToggleIPEType error: " & Err.Number & " - " & Err.description
    GoTo CleanExit
End Sub

'----------------------------------------------------------------------------
' RefreshIPESectionVisibility - Show only the section(s) for the given Type.
'   Charge / Credit      -> CategorySection
'   Transfer Out / In    -> TransferSection
'   CC Payment           -> CCPaymentSection
'   Loan Payment         -> LoanPaymentSection + SplitSection
'   anything else        -> hide all sections
'----------------------------------------------------------------------------
Private Sub RefreshIPESectionVisibility(ByVal typeValue As String)
    Dim ws As Worksheet
    Set ws = GetImportSheet()

    Dim showCat As Boolean, showXfer As Boolean
    Dim showCC As Boolean, showLoan As Boolean, showSplit As Boolean

    Select Case typeValue
        Case "Charge", "Credit"
            showCat = True
        Case "Transfer Out", "Transfer In"
            showXfer = True
        Case "CC Payment"
            showCC = True
        Case "Loan Payment"
            showLoan = True
            showSplit = True
    End Select

    On Error Resume Next
    ws.Range("IPE_CategorySection").EntireRow.Hidden = Not showCat
    ws.Range("IPE_TransferSection").EntireRow.Hidden = Not showXfer
    ws.Range("IPE_CCPaymentSection").EntireRow.Hidden = Not showCC
    ws.Range("IPE_LoanPaymentSection").EntireRow.Hidden = Not showLoan
    ws.Range("IPE_SplitSection").EntireRow.Hidden = Not showSplit
    On Error GoTo 0

    SyncSplitButton ws
End Sub

'----------------------------------------------------------------------------
' ClearIPESectionFields - Wipe every section-owned field plus the 8 split
'                         editor lines.  Used by PopulateInputArea,
'                         ToggleIPEType, and ClearInputArea.
'----------------------------------------------------------------------------
Private Sub ClearIPESectionFields(ws As Worksheet)
    ws.Range("IPE_Category").Value = ""
    ws.Range("IPE_DestAccount").Value = ""
    ws.Range("IPE_CCAccount").Value = ""
    ws.Range("IPE_LoanAccount").Value = ""

    Dim i As Long
    For i = 1 To 8
        On Error Resume Next
        ws.Range("IPE_SplitDesc" & i).Value = ""
        ws.Range("IPE_SplitCat" & i).Value = ""
        ws.Range("IPE_SplitAmt" & i).Value = ""
        On Error GoTo 0
    Next i

    ' clear the Loan Payment amortization-ID capture.  A Post can
    ' only consume an ID set by a fresh PopulateIPEFromAmortization click.
    mIPEAmortizationID = ""
End Sub

'----------------------------------------------------------------------------
' ClearIPEBaseFields - Wipe the editor's first rows: date, amount, bank
'                      text, check number, bank reference, payee, memo
'                      and type.  Used by ClearInputArea and
'                      ClearImportResults.
'----------------------------------------------------------------------------
Private Sub ClearIPEBaseFields(ws As Worksheet)
    ShowIPEMode ws, ""
    ws.Range("IPE_Date").Value = ""
    ws.Range("IPE_Amount").Value = ""
    ws.Range("IPE_Description").Value = ""
    ws.Range("IPE_Payee").Value = ""
    ws.Range("IPE_Memo").Value = ""
    ws.Range("IPE_Type").Value = ""
    SetCellByName ws, "IPE_CheckNo", ""
    SetCellByName ws, "IPE_BankRefID", ""
End Sub

'----------------------------------------------------------------------------
' HideGridBelow - Hide grid rows from (activeSheetRow + 1) through the last
'                 grid row.  Rows ABOVE the active row stay visible so the
'                 user can scroll back to review earlier classifications.
'----------------------------------------------------------------------------
Public Sub HideGridBelow(ByVal activeSheetRow As Long)
    Dim eventsWereOn As Boolean
    eventsWereOn = Application.EnableEvents
    If eventsWereOn Then Application.EnableEvents = False

    On Error GoTo CleanFail

    Dim ws As Worksheet
    Set ws = GetImportSheet()

    Dim gridHdr As Range
    Set gridHdr = ws.Range("IP_GridHeader")
    Dim firstRow As Long, lastRow As Long
    firstRow = gridHdr.row + 1
    lastRow = gridHdr.row + GRID_ROW_COUNT

    If activeSheetRow < firstRow Or activeSheetRow > lastRow Then GoTo CleanExit
    If activeSheetRow + 1 > lastRow Then GoTo CleanExit

    ws.Rows(activeSheetRow + 1 & ":" & lastRow).EntireRow.Hidden = True

CleanExit:
    If eventsWereOn Then Application.EnableEvents = True
    Exit Sub
CleanFail:
    Debug.Print "HideGridBelow error: " & Err.Number & " - " & Err.description
    GoTo CleanExit
End Sub

'----------------------------------------------------------------------------
' ShowAllGridRows - Unhide every grid row, then re-hide rows past the
'                   populated count (using the existing dense-rows
'                   convention - rows are contiguous from firstRow).
'   Called by ClearInputArea and on Post completion.
'----------------------------------------------------------------------------
Public Sub ShowAllGridRows()
    Dim eventsWereOn As Boolean
    eventsWereOn = Application.EnableEvents
    If eventsWereOn Then Application.EnableEvents = False

    On Error GoTo CleanFail

    Dim ws As Worksheet
    Set ws = GetImportSheet()

    Dim gridHdr As Range
    Set gridHdr = ws.Range("IP_GridHeader")
    Dim firstCol As Long, firstRow As Long, lastRow As Long
    firstCol = gridHdr.Column
    firstRow = gridHdr.row + 1
    lastRow = gridHdr.row + GRID_ROW_COUNT

    ws.Rows(firstRow & ":" & lastRow).EntireRow.Hidden = False

    ' Walk to first empty Date column to count populated rows.
    Dim populatedCount As Long, i As Long
    populatedCount = 0
    For i = firstRow To lastRow
        If ws.Cells(i, firstCol + IPGC_DATE).Value <> "" Then
            populatedCount = populatedCount + 1
        Else
            Exit For
        End If
    Next i

    If populatedCount < GRID_ROW_COUNT Then
        ws.Rows(firstRow + populatedCount & ":" & lastRow).EntireRow.Hidden = True
    End If

CleanExit:
    If eventsWereOn Then Application.EnableEvents = True
    Exit Sub
CleanFail:
    Debug.Print "ShowAllGridRows error: " & Err.Number & " - " & Err.description
    GoTo CleanExit
End Sub

'----------------------------------------------------------------------------
' ClearInputArea - Wipe the IPE editor entirely; hide all sections; hide
'                  the IPE area; restore grid rows up to populated count.
'                  Assigned to btnIPECancelEdit.  Also called at the end
'                  of a successful post.
'----------------------------------------------------------------------------
Public Sub ClearInputArea()
    Dim eventsWereOn As Boolean
    Dim screenWasOn As Boolean
    Dim ws As Worksheet

    On Error GoTo CleanFail
    eventsWereOn = Application.EnableEvents
    ' The editor closes and the list's rows return in one step: the screen
    ' is held until both are done and left as it was found.
    screenWasOn = Application.ScreenUpdating
    Application.ScreenUpdating = False
    If eventsWereOn Then Application.EnableEvents = False

    Set ws = GetImportSheet()

    modFinance.UnprotectSheet ws

    ' Empty the editor and hide it (rows + shapes).
    CloseOpenRow ws

CleanExit:
    modFinance.ReprotectSheet ws
    If eventsWereOn Then Application.EnableEvents = True
    ShowAllGridRows
    ' The editor's rows are hidden now; a selection left in one of its
    ' fields moves to the Account field, so typing never lands out of sight.
    LandSelectionOutsideHiddenRows ws
    Application.ScreenUpdating = screenWasOn
    Exit Sub
CleanFail:
    Debug.Print "ClearInputArea error: " & Err.Number & " - " & Err.description
    GoTo CleanExit
End Sub

'----------------------------------------------------------------------------
' ToggleIPESplitEditor - Show / hide the IPE Split Line Entries.  Assigned to
'                        btnIPESplit, which lives inside IPE_CategorySection;
'                        SyncSplitButton hides it for Transfer / CC Payment /
'                        Loan Payment Types (it does not hide with its rows).
'
'   No EnableEvents wrapping: the Sub only sets EntireRow.Hidden, which does
'   NOT trigger Worksheet_Change.  Matches AR's ToggleSplitEditor pattern.
'----------------------------------------------------------------------------
Public Sub ToggleIPESplitEditor()
    Dim ws As Worksheet
    Dim errNum As Long, errDesc As String

    On Error GoTo CleanFail
    Set ws = GetImportSheet()

    Dim sType As String
    sType = CStr(modFinance.Nz(ws.Range("IPE_Type").Value, ""))
    If sType <> "Charge" And sType <> "Credit" Then Exit Sub

    modFinance.UnprotectSheet ws

    Dim currentlyHidden As Boolean
    currentlyHidden = ws.Range("IPE_SplitSection").EntireRow.Hidden
    ws.Range("IPE_SplitSection").EntireRow.Hidden = Not currentlyHidden

CleanExit:
    modFinance.ReprotectSheet ws
    If errNum <> 0 Then
        MsgBox "The split lines couldn't be shown or hidden because of an unexpected error (" & _
               modFinance.ErrorDetail(errNum, errDesc) & "). Please try again.", _
               vbCritical, "Split"
    End If
    Exit Sub
CleanFail:
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "ToggleIPESplitEditor error: " & errNum & " - " & errDesc
    Resume CleanExit
End Sub

'----------------------------------------------------------------------------
' ClearImportResults - Wipe grid contents, status message, summary, and
'                      IPE editor; hide the Results section.  Preserves
'                      user-input cells (Account, FilePath, Format,
'                      FlipSign, mapping cells).  Used by:
'                        - ResetImportSheet (which then additionally
'                          clears user input)
'                        - Import Bank Records Worksheet_Change when Account or
'                          FilePath is cleared by the user
'----------------------------------------------------------------------------
Public Sub ClearImportResults()
    Dim eventsWereOn As Boolean
    eventsWereOn = Application.EnableEvents
    If eventsWereOn Then Application.EnableEvents = False

    On Error GoTo CleanFail

    Dim ws As Worksheet
    Set ws = GetImportSheet()

    modFinance.UnprotectSheet ws

    ' Grid
    ClearImportGrid ws
    HideUnpopulatedGridRows ws, 0

    ' Status message ("Loaded NN rows..." or similar)
    On Error Resume Next
    SetStatus ws, ""
    On Error GoTo CleanFail

    ' Summary
    On Error Resume Next
    ws.Range("IP_BalanceImpact").Value = 0
    On Error GoTo CleanFail

    ' IPE editor: emptied and hidden
    CloseOpenRow ws

    ' Hide Results section
    HideResultsSection ws

CleanExit:
    modFinance.ReprotectSheet ws
    If eventsWereOn Then Application.EnableEvents = True
    Exit Sub
CleanFail:
    Debug.Print "ClearImportResults error: " & Err.Number & " - " & Err.description
    GoTo CleanExit
End Sub

'----------------------------------------------------------------------------
' ToggleIPEAreaShapes - Walk every shape on the Import sheet and set its
'                       visibility based on whether its anchor row falls
'                       inside Import_IPEArea.  Belt-and-braces alongside
'                       row-level hiding (per the existing pattern in
'                       ToggleResultsSectionShapes - Excel shape auto-hide
'                       with row visibility is unreliable across versions).
'----------------------------------------------------------------------------
Private Sub ToggleIPEAreaShapes(ws As Worksheet, makeVisible As Boolean)
    Dim sec As Range
    On Error Resume Next
    Set sec = ws.Range("Import_IPEArea")
    On Error GoTo 0
    If sec Is Nothing Then Exit Sub

    Dim firstRow As Long, lastRow As Long
    firstRow = sec.row
    lastRow = sec.row + sec.Rows.count - 1

    Dim shp As Shape, anchorRow As Long
    On Error Resume Next
    For Each shp In ws.Shapes
        anchorRow = 0
        anchorRow = shp.TopLeftCell.row
        If anchorRow >= firstRow And anchorRow <= lastRow Then
            shp.visible = makeVisible
        End If
    Next shp
    On Error GoTo 0

    If makeVisible Then SyncSplitButton ws
End Sub

'----------------------------------------------------------------------------
' SyncSplitButton - btnIPESplit sits in IPE_CategorySection but moves without
'   sizing with cells, so hiding its rows leaves it on screen.  It shows
'   only while the editor and that section both show (a Charge or a
'   Credit).  Called last by RefreshIPESectionVisibility and by
'   ToggleIPEAreaShapes when it shows the editor's shapes, so the order of
'   those two never matters.
'----------------------------------------------------------------------------
Private Sub SyncSplitButton(ws As Worksheet)
    Dim showIt As Boolean
    On Error Resume Next
    showIt = Not ws.Range("Import_IPEArea").Rows(1).EntireRow.Hidden
    If showIt Then showIt = Not ws.Range("IPE_CategorySection").Rows(1).EntireRow.Hidden
    ws.Shapes("btnIPESplit").visible = showIt
    On Error GoTo 0
End Sub

'============================================================================
' IPE ROW POSTING
'
' Three public entry points, wired to IPE button shapes:
'   PostIPERow  -> btnIPEPostRow
'   SkipIPERow  -> btnIPESkipRow
'   PopulateIPEFromAmortization -> btnIPEPopAmort
'
' Private helpers:
'   IsIPESplitModeVisible   - True iff IPE_SplitSection is visible.
'                             Discriminates split vs regular for
'                             Charge/Credit (always visible for Loan
'                             Payment per RefreshIPESectionVisibility).
'   ValidateRawIPESplitLines- raw-cell validation.  Walks
'                             IPE_SplitCat1..8 / IPE_SplitAmt1..8
'                             directly BEFORE any filtered reader runs.
'   ReadIPESplitLines       - Filtered reader.  Returns a Collection
'                             of Scripting.Dictionary items shaped for
'                             modTransactionWriters consumers (keys:
'                             CategoryID / Amount / Description).
'   PopulateIPEEscrowLines  - Helper for PopulateIPEFromAmortization;
'                             mirrors modScheduler.PopulateLoanEscrowLines.
'
' Conventions:
'   * Imported transactions write with isReconciled = False.  User
'     reconciles via the Bank Reconciliation flow as the canonical path.
'   * CC Payment and Loan Payment are FUNDING-SIDE ONLY.  Import_Account
'     must be the asset (checking) account; IPE_CCAccount / IPE_LoanAccount
'     is the liability counterparty.  A CC-card-side payment landing would
'     be imported as Transfer In.
'   * After a successful Post, IPE collapses and stops; no auto-advance
'     to the next Ready row.
'   * Validation errors surface via MsgBox (matches AR/Scheduler).
'   * The bank's check number and reference ID travel with every type; the
'     writers put both on the row of the account whose statement they came
'     from (the import account).
'============================================================================

'----------------------------------------------------------------------------
' PostIPERow - Write the currently-loaded IPE row to tbl_Transactions via
'  modTransactionWriters, mark the grid row Posted, then
'  collapse the IPE editor and recalc the balance impact.
'  Assigned to btnIPEPostRow.
'
' Flow:
'   1. Confirm a grid row is loaded, not already Posted and not checked.
'   2. Resolve Import_Account name -> AccountID.
'   3. Read & validate IPE fields (Type / Date / Payee, Amount if not Loan).
'   4. Read the bank reference ID and check number from the source grid row.
'   5. Dispatch by IPE_Type to the appropriate writer.
'   6. On success: write STATUS_POSTED to the grid (terminal status).
'   7. ClearInputArea + RecalcBalanceImpact.
'----------------------------------------------------------------------------
Public Sub PostIPERow()
    Dim eventsWereOn As Boolean
    Dim payoffNote As String
    eventsWereOn = Application.EnableEvents
    If eventsWereOn Then Application.EnableEvents = False

    On Error GoTo CleanFail

    Dim ws As Worksheet
    Set ws = GetImportSheet()

    ' --- 1. Confirm a row is loaded -----------------------------------------
    Dim vSelected As Variant
    vSelected = ws.Range("IPE_SelectedGridRow").Value
    If Not IsNumeric(vSelected) Then
        MsgBox "No transaction is loaded for posting. Double-click a grid " & _
               "row to load it first.", vbExclamation, "Post Row"
        GoTo CleanExit
    End If
    Dim selectedRow As Long
    selectedRow = CLng(vSelected)

    Dim gridHdr As Range
    Set gridHdr = ws.Range("IP_GridHeader")
    Dim firstCol As Long, firstRow As Long
    firstCol = gridHdr.Column
    firstRow = gridHdr.row + 1

    If selectedRow < firstRow Or selectedRow >= firstRow + GRID_ROW_COUNT Then
        MsgBox "The loaded row could not be found. Double-click a grid row to load it again.", _
               vbExclamation, "Post Row"
        GoTo CleanExit
    End If

    Dim curStatus As String
    curStatus = CStr(modFinance.Nz(ws.Cells(selectedRow, firstCol + IPGC_STATUS).Value, ""))
    If curStatus = STATUS_POSTED Then
        MsgBox "This row has already been posted.", vbInformation, "Post Row"
        GoTo CleanExit
    End If
    If modFinance.IsYesOrTrue(ws.Cells(selectedRow, firstCol + IPGC_MATCHED).Value) Then
        MsgBox "This row is checked as a possible duplicate of an entry already in the " & _
               "register. Uncheck Match Found on the row to post it.", vbExclamation, "Post Row"
        GoTo CleanExit
    End If

    ' --- 2. Resolve the bank-statement Account ------------------------------
    Dim acctName As String, accountID As String
    acctName = Trim$(CStr(modFinance.Nz(ws.Range("Import_Account").Value, "")))
    If acctName = "" Then
        MsgBox "Please select an Account first.", vbExclamation, "Post Row"
        GoTo CleanExit
    End If
    accountID = modFinance.GetAccountIDByName(acctName)
    If accountID = "" Then
        MsgBox "Account '" & acctName & "' could not be found.", _
               vbExclamation, "Post Row"
        GoTo CleanExit
    End If

    ' --- 3. Read & validate IPE base fields ---------------------------------
    Dim sType As String, sPayee As String, sMemo As String
    sType = Trim$(CStr(modFinance.Nz(ws.Range("IPE_Type").Value, "")))
    sPayee = Trim$(CStr(modFinance.Nz(ws.Range("IPE_Payee").Value, "")))
    sMemo = CStr(modFinance.Nz(ws.Range("IPE_Memo").Value, ""))

    Dim vDate As Variant, vAmount As Variant
    vDate = ws.Range("IPE_Date").Value
    vAmount = ws.Range("IPE_Amount").Value

    If sType = "" Then
        MsgBox "Type is required.", vbExclamation, "Post Row"
        GoTo CleanExit
    End If
    If Not IsDate(vDate) Then
        MsgBox "A valid Date is required.", vbExclamation, "Post Row"
        GoTo CleanExit
    End If
    If sPayee = "" Then
        MsgBox "Payee is required.", vbExclamation, "Post Row"
        GoTo CleanExit
    End If

    Dim dDate As Date, dAmount As Double
    dDate = CDate(vDate)

    ' For Loan Payment the writer derives the parent amount from split lines.
    ' For every other type, IPE_Amount must be > 0.
    If sType <> "Loan Payment" Then
        If Not IsNumeric(vAmount) Then
            MsgBox "A numeric Amount is required.", vbExclamation, "Post Row"
            GoTo CleanExit
        End If
        dAmount = CDbl(vAmount)
        If dAmount <= 0 Then
            MsgBox "Amount must be greater than zero.", vbExclamation, "Post Row"
            GoTo CleanExit
        End If
    End If

    ' A date in the period the last Periodic Rollover archived is asked
    ' about before anything is posted. The rollover empties this sheet and a
    ' file read afterward leaves such rows out, so this is a guard.
    If Not modRollover.ArchivedDateConfirmed(dDate, "Post Row") Then GoTo CleanExit

    ' --- 4. The bank's reference ID and check number from the grid row ------
    Dim bankRefID As String, checkNum As String
    bankRefID = Trim$(CStr(modFinance.Nz(ws.Cells(selectedRow, firstCol + IPGC_BANKREFID).Value, "")))
    checkNum = Trim$(CStr(modFinance.Nz(ws.Cells(selectedRow, firstCol + IPGC_CHECKNUM).Value, "")))

    ' --- 5. Dispatch by Type ------------------------------------------------
    Dim newTxID As String
    newTxID = ""

    Dim sCatName As String, catID As String
    Dim relName As String, relID As String
    Dim ccName As String, cCID As String
    Dim loanName As String, loanID As String

    Select Case sType
        Case "Charge", "Credit"
            ' Only an active category posts, as Post Ready Rows posts only
            ' one; the categories are read again, since one may have been
            ' switched off on Categories after the list was loaded.
            ResetActiveCategoryCache
            If IsIPESplitModeVisible(ws) Then
                ' Raw-cell validation BEFORE any filtered read
                If Not ValidateRawIPESplitLines(ws, False, True) Then GoTo CleanExit

                Dim splitDiff As Double
                splitDiff = CDbl(modFinance.Nz(ws.Range("IPE_SplitDiff").Value, 0))
                If Abs(splitDiff) > 0.005 Then
                    MsgBox "Split total does not match the Amount " & _
                           "(difference: " & Format$(splitDiff, "#,##0.00") & ").", _
                           vbExclamation, "Post Row"
                    GoTo CleanExit
                End If

                Dim splitLines As Collection
                Set splitLines = ReadIPESplitLines(ws)
                If splitLines Is Nothing Then GoTo CleanExit
                If splitLines.count = 0 Then
                    MsgBox "The split editor is empty.", vbExclamation, "Post Row"
                    GoTo CleanExit
                End If

                newTxID = modTransactionWriters.WriteSplitTransaction( _
                    accountID, dDate, sPayee, sType, splitLines, _
                    checkNum, sMemo, False, bankRefID)
            Else
                sCatName = Trim$(CStr(modFinance.Nz(ws.Range("IPE_Category").Value, "")))
                If sCatName = "" Then
                    MsgBox "Category is required.", vbExclamation, "Post Row"
                    GoTo CleanExit
                End If
                catID = ResolveCategoryID(sCatName)
                If catID = "" Then
                    MsgBox "Category '" & sCatName & "' is not recognized.", _
                           vbExclamation, "Post Row"
                    GoTo CleanExit
                End If
                If ActiveCategoryID(sCatName) = "" Then
                    MsgBox "'" & sCatName & "' is not an active category. Choose another Category.", _
                           vbExclamation, "Post Row"
                    GoTo CleanExit
                End If
                newTxID = modTransactionWriters.WriteRegularTransaction( _
                    accountID, dDate, sPayee, dAmount, sType, catID, _
                    checkNum, sMemo, False, bankRefID)
            End If

        Case "Transfer Out", "Transfer In"
            relName = Trim$(CStr(modFinance.Nz(ws.Range("IPE_DestAccount").Value, "")))
            If relName = "" Then
                MsgBox "Please select an 'Other Account'.", _
                       vbExclamation, "Post Row"
                GoTo CleanExit
            End If
            relID = modFinance.GetAccountIDByName(relName)
            If relID = "" Then
                MsgBox "Account '" & relName & "' could not be found.", _
                       vbExclamation, "Post Row"
                GoTo CleanExit
            End If
            If relID = accountID Then
                MsgBox "The 'Other Account' must be different from the import account.", _
                       vbExclamation, "Post Row"
                GoTo CleanExit
            End If

            If sType = "Transfer Out" Then
                newTxID = modTransactionWriters.WriteTransferPair( _
                    accountID, relID, dDate, dAmount, sMemo, checkNum, _
                    False, bankRefID, modTransactionWriters.SIDE_SOURCE)
            Else
                newTxID = modTransactionWriters.WriteTransferPair( _
                    relID, accountID, dDate, dAmount, sMemo, checkNum, _
                    False, bankRefID, modTransactionWriters.SIDE_DEST)
            End If

        Case "CC Payment"
            ccName = Trim$(CStr(modFinance.Nz(ws.Range("IPE_CCAccount").Value, "")))
            If ccName = "" Then
                MsgBox "Please select a 'CC Account'.", _
                       vbExclamation, "Post Row"
                GoTo CleanExit
            End If
            cCID = modFinance.GetAccountIDByName(ccName)
            If cCID = "" Then
                MsgBox "Account '" & ccName & "' could not be found.", _
                       vbExclamation, "Post Row"
                GoTo CleanExit
            End If
            If cCID = accountID Then
                MsgBox "This card can't pay itself. For a payment this card received, choose " & _
                       "the Type Transfer In and, as Other Account, the account the payment " & _
                       "came from.", vbExclamation, "Post Row"
                GoTo CleanExit
            End If
            newTxID = modTransactionWriters.WriteCCPayment( _
                accountID, cCID, dDate, dAmount, sMemo, False, bankRefID, _
                modTransactionWriters.SIDE_SOURCE, checkNum)

        Case "Loan Payment"
            loanName = Trim$(CStr(modFinance.Nz(ws.Range("IPE_LoanAccount").Value, "")))
            If loanName = "" Then
                MsgBox "Please select a 'Loan Account'.", _
                       vbExclamation, "Post Row"
                GoTo CleanExit
            End If
            loanID = modFinance.GetAccountIDByName(loanName)
            If loanID = "" Then
                MsgBox "Account '" & loanName & "' could not be found.", _
                       vbExclamation, "Post Row"
                GoTo CleanExit
            End If
            If loanID = accountID Then
                MsgBox "The 'Loan Account' cannot be the same as the import account.", _
                       vbExclamation, "Post Row"
                GoTo CleanExit
            End If

            ' A loan whose schedule has an unpaid row is paid against that row,
            ' the one Populate from Amortization Schedule loads for this loan:
            ' it is the row marked paid. A loan with no unpaid row (a HELOC in
            ' its draw period) posts its lines as entered and marks none.
            Dim ipePay As Object
            Dim markAmortID As String
            markAmortID = ""
            Set ipePay = modAmortization.GetNextAmortizationPayment(loanID)
            If Not ipePay Is Nothing Then
                If mIPEAmortizationID = "" Or _
                   CStr(modFinance.Nz(ipePay("AmortizationID"), "")) <> mIPEAmortizationID Then
                    Debug.Print "PostIPERow: the payment is not matched to " & loanName & _
                                "'s next unpaid amortization row; nothing posted."
                    MsgBox "Click Populate from Amortization Schedule for " & loanName & " first, so this " & _
                           "payment is matched to its row on the loan's schedule. Then click Post Row.", _
                           vbExclamation, "Post Row"
                    GoTo CleanExit
                End If
                markAmortID = mIPEAmortizationID
            ElseIf mIPEAmortizationID <> "" Then
                Debug.Print "PostIPERow: " & loanName & " has no unpaid amortization row; row " & _
                            mIPEAmortizationID & " is not marked paid."
            End If

            ' Raw-cell validation BEFORE any filtered read (a 0.00 line, an
            ' interest-only row's principal, is allowed)
            If Not ValidateRawIPESplitLines(ws, True) Then GoTo CleanExit

            Dim loanDiff As Double
            loanDiff = CDbl(modFinance.Nz(ws.Range("IPE_SplitDiff").Value, 0))
            If Abs(loanDiff) > 0.005 Then
                MsgBox "The lines must add up to the bank's amount " & _
                       "(difference: " & Format$(loanDiff, "#,##0.00") & ").", _
                       vbExclamation, "Post Row"
                GoTo CleanExit
            End If

            Dim loanLines As Collection
            Set loanLines = ReadIPESplitLines(ws)
            If loanLines Is Nothing Then GoTo CleanExit
            If loanLines.count = 0 Then
                MsgBox "No payment breakdown is loaded. Click 'Populate from " & _
                       "Amortization' to load Principal / Interest / Escrow " & _
                       "lines.", vbExclamation, "Post Row"
                GoTo CleanExit
            End If

            ' The principal lines may come to less than the schedule's
            ' principal, never to less than zero: a payment smaller than its
            ' interest has nothing to take off the loan
            Dim prinTotal As Double, prinK As Long
            prinTotal = 0
            For prinK = 1 To loanLines.count
                If Trim$(CStr(loanLines(prinK)("CategoryID"))) = CAT_LOAN_PRINCIPAL Then
                    prinTotal = prinTotal + modFinance.AsMoney(CDbl(loanLines(prinK)("Amount")))
                End If
            Next prinK
            If modFinance.AsMoney(prinTotal) < 0 Then
                MsgBox "The principal lines add up to less than zero. Change them so they add up " & _
                       "to 0.00 or more.", vbExclamation, "Post Row"
                GoTo CleanExit
            End If

            ' Extra principal may pay the loan off but never past zero: the principal
            ' lines above the amortization row's scheduled principal are the extra,
            ' and the row's ending balance is the most it may be.
            If markAmortID <> "" Then
                Dim ipePrin As Double, ipeExtra As Double, ipeLimit As Double
                Dim ipeK As Long
                ipePrin = 0
                For ipeK = 1 To loanLines.count
                    If Trim$(CStr(loanLines(ipeK)("CategoryID"))) = CAT_LOAN_PRINCIPAL Then
                        ipePrin = ipePrin + CDbl(loanLines(ipeK)("Amount"))
                    End If
                Next ipeK
                ipeExtra = modFinance.AsMoney(ipePrin - CDbl(modFinance.Nz(ipePay("Principal"), 0)))
                ipeLimit = modFinance.AsMoney(CDbl(modFinance.Nz(ipePay("EndingBalance"), 0)))
                If ipeExtra > ipeLimit + 0.005 Then
                    MsgBox modAmortization.ExtraPrincipalRefusalText(ipeExtra, ipeLimit), _
                           vbExclamation, "Post Row"
                    GoTo CleanExit
                End If
            End If

            ' A payment with no principal and no row of the schedule to pay (a
            ' HELOC paying only interest in its draw period) is entered as
            ' Schedule & Pay Bills enters one: from the paying account, one
            ' entry for a single line, a split entry for several
            Dim payLines As Collection
            Dim linePrin As Double
            Dim lineK As Long
            Dim loanPostedAs As String, loanPostedCat As String
            linePrin = 0
            loanPostedAs = ""
            loanPostedCat = ""
            Set payLines = New Collection
            For lineK = 1 To loanLines.count
                If Trim$(CStr(loanLines(lineK)("CategoryID"))) = CAT_LOAN_PRINCIPAL Then
                    linePrin = linePrin + CDbl(loanLines(lineK)("Amount"))
                End If
                If modFinance.AsMoney(Abs(CDbl(loanLines(lineK)("Amount")))) >= 0.005 Then
                    payLines.Add loanLines(lineK)
                End If
            Next lineK

            If markAmortID = "" And modFinance.AsMoney(linePrin) = 0 And payLines.count > 0 Then
                If payLines.count = 1 Then
                    newTxID = modTransactionWriters.WriteRegularTransaction( _
                        accountID, dDate, sPayee, Abs(CDbl(payLines(1)("Amount"))), _
                        IIf(CDbl(payLines(1)("Amount")) < 0, "Credit", "Charge"), _
                        CStr(payLines(1)("CategoryID")), checkNum, sMemo, False, bankRefID)
                    loanPostedAs = IIf(CDbl(payLines(1)("Amount")) < 0, "Credit", "Charge")
                    loanPostedCat = modFinance.GetCategoryName(CStr(payLines(1)("CategoryID")))
                Else
                    newTxID = modTransactionWriters.WriteSplitTransaction( _
                        accountID, dDate, sPayee, "Charge", payLines, _
                        checkNum, sMemo, False, bankRefID)
                    loanPostedAs = "Charge"
                    loanPostedCat = "(Split)"
                End If
            Else
                newTxID = modTransactionWriters.WriteLoanPayment( _
                    accountID, loanID, dDate, sPayee, loanLines, _
                    checkNum, sMemo, False, bankRefID, markAmortID)
            End If

            ' The payment paid the loan's next row, so its scheduled payment
            ' moves on to the next date, as a post from Schedule & Pay Bills
            ' does; otherwise the same payment would come due again.
            If newTxID <> "" And markAmortID <> "" Then
                modScheduler.MoveLoanScheduleOnForPaidRow loanID
            End If

            ' A payment that retires the loan, or leaves a HELOC in its repayment
            ' period owing nothing, ends its scheduled payment; the note follows
            ' this post's status line once the form has closed.
            If newTxID <> "" Then payoffNote = modScheduler.EndLoanOrHELOCIfPaidOff(loanID)

        Case Else
            MsgBox "That transaction type isn't recognized: '" & sType & "'.", _
                   vbExclamation, "Post Row"
            GoTo CleanExit
    End Select

    If newTxID = "" Then
        MsgBox "Posting failed. Please verify all required fields, then " & _
               "try again.", vbExclamation, "Post Row"
        GoTo CleanExit
    End If

    ' --- 6. Show what posted on the grid row, then mark it Posted -----------
    ' A posted row cannot be opened again, so it shows what the register
    ' received: the editor's date, payee, amount, type, other account and
    ' category, and the memo in place of the bank's text.  A split family (a
    ' loan payment is one) shows "(Split)", as the Account Register does; a
    ' transfer or card payment names the other account and has no category.
    ' A loan payment entered as a plain entry from the paying account (no
    ' principal and no row of the schedule to pay) shows that entry.
    Dim postedRel As String, postedCat As String, postedType As String
    postedRel = ""
    postedCat = ""
    postedType = sType
    Select Case sType
        Case "Charge", "Credit"
            If IsIPESplitModeVisible(ws) Then
                postedCat = "(Split)"
            Else
                postedCat = sCatName
            End If
        Case "Transfer Out", "Transfer In"
            postedRel = relName
        Case "CC Payment"
            postedRel = ccName
        Case "Loan Payment"
            If loanPostedAs <> "" Then
                postedType = loanPostedAs
                postedCat = loanPostedCat
            Else
                postedRel = loanName
                postedCat = "(Split)"
            End If
    End Select

    modFinance.UnprotectSheet ws
    ws.Cells(selectedRow, firstCol + IPGC_DATE).Value = dDate
    ws.Cells(selectedRow, firstCol + IPGC_PAYEE).Value = sPayee
    If IsNumeric(vAmount) Then
        ws.Cells(selectedRow, firstCol + IPGC_AMOUNT).Value = modFinance.AsMoney(vAmount)
    End If
    ws.Cells(selectedRow, firstCol + IPGC_TYPE).Value = postedType
    ws.Cells(selectedRow, firstCol + IPGC_RELACCT).Value = postedRel
    ws.Cells(selectedRow, firstCol + IPGC_CATEGORY).Value = postedCat
    ws.Cells(selectedRow, firstCol + IPGC_DESCRIPTION).Value = sMemo
    ws.Cells(selectedRow, firstCol + IPGC_STATUS).Value = STATUS_POSTED
    modFinance.ReprotectSheet ws

    ' --- 7. Collapse IPE and recalc summary ---------------------------------
    ' ClearInputArea manages its own EnableEvents / protect cycle.
    If eventsWereOn Then Application.EnableEvents = True
    ClearInputArea
    RecalcBalanceImpact

    ' --- 8. The status line, from the grid as it now stands -----------------
    ShowGridStatus ws, True, 0, payoffNote
    Exit Sub

CleanExit:
    If eventsWereOn Then Application.EnableEvents = True
    Exit Sub
CleanFail:
    Dim errNum As Long, errDesc As String
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "PostIPERow error: " & errNum & " - " & errDesc
    On Error Resume Next
    If newTxID <> "" Then
        ' The register already holds the entry: the row is marked Posted and
        ' the editor closed, so trying again cannot post it twice.
        modFinance.UnprotectSheet ws
        ws.Cells(selectedRow, firstCol + IPGC_STATUS).Value = STATUS_POSTED
        modFinance.ReprotectSheet ws
        If eventsWereOn Then Application.EnableEvents = True
        ClearInputArea
        RecalcBalanceImpact
        Debug.Print "PostIPERow: the entry is in the register; the row is marked Posted."
        MsgBox "The entry was added to the register, but this list could not be fully " & _
               "updated because of an unexpected error (" & _
               modFinance.ErrorDetail(errNum, errDesc) & "). The row is marked Posted; check " & _
               "the entry in the Account Register.", vbExclamation, "Post Row"
    Else
        modFinance.ReprotectSheet ws
        MsgBox "Posting this row didn't complete because of an unexpected " & _
               "error (" & modFinance.ErrorDetail(errNum, errDesc) & "). Please try again.", vbCritical, "Post Row"
    End If
    GoTo CleanExit
End Sub

'----------------------------------------------------------------------------
' SkipIPERow - Mark the currently-loaded grid row Skipped (no writer call),
'  then collapse the IPE editor and recalc the balance impact.
'  Assigned to btnIPESkipRow.
'----------------------------------------------------------------------------
Public Sub SkipIPERow()
    Dim eventsWereOn As Boolean
    eventsWereOn = Application.EnableEvents
    If eventsWereOn Then Application.EnableEvents = False

    On Error GoTo CleanFail

    Dim ws As Worksheet
    Set ws = GetImportSheet()

    Dim vSelected As Variant
    vSelected = ws.Range("IPE_SelectedGridRow").Value
    If Not IsNumeric(vSelected) Then
        MsgBox "No transaction is loaded to skip.", _
               vbExclamation, "Skip Row"
        GoTo CleanExit
    End If

    Dim selectedRow As Long
    selectedRow = CLng(vSelected)

    Dim gridHdr As Range
    Set gridHdr = ws.Range("IP_GridHeader")
    Dim firstCol As Long, firstRow As Long
    firstCol = gridHdr.Column
    firstRow = gridHdr.row + 1

    If selectedRow < firstRow Or selectedRow >= firstRow + GRID_ROW_COUNT Then
        MsgBox "The loaded row could not be found. Double-click a grid row to load it again.", _
               vbExclamation, "Skip Row"
        GoTo CleanExit
    End If

    Dim curStatus As String
    curStatus = CStr(modFinance.Nz(ws.Cells(selectedRow, firstCol + IPGC_STATUS).Value, ""))
    If curStatus = STATUS_POSTED Then
        MsgBox "This row has already been posted; it cannot be skipped.", _
               vbInformation, "Skip Row"
        GoTo CleanExit
    End If

    modFinance.UnprotectSheet ws
    ws.Cells(selectedRow, firstCol + IPGC_STATUS).Value = STATUS_SKIPPED
    modFinance.ReprotectSheet ws

    If eventsWereOn Then Application.EnableEvents = True
    ClearInputArea
    RecalcBalanceImpact

    ' The status line, from the grid as it now stands.
    ShowGridStatus ws, False, 0, ""
    Exit Sub

CleanExit:
    If eventsWereOn Then Application.EnableEvents = True
    Exit Sub
CleanFail:
    Dim errNum As Long, errDesc As String
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "SkipIPERow error: " & errNum & " - " & errDesc
    On Error Resume Next
    modFinance.ReprotectSheet ws
    MsgBox "Skipping this row didn't complete because of an unexpected " & _
           "error (" & modFinance.ErrorDetail(errNum, errDesc) & "). Please try again.", vbCritical, "Skip Row"
    GoTo CleanExit
End Sub

'----------------------------------------------------------------------------
' PostReadyRows - Post every grid row whose Status reads Ready, each exactly
'   as Post Row would post it with the editor untouched: the row's date,
'   amount, type (Charge or Credit), payee and category, the bank's text as
'   the memo, and the check number and reference ID from the hidden columns.
'   Pending, Possible duplicate, Skipped and Posted rows are left alone. A
'   row that fails its check stays in the grid and is named at the end; the
'   rest post. Refused while a row is open in the editor. Assigned to
'   btnIPEPostReady.
'----------------------------------------------------------------------------
Public Sub PostReadyRows()
    Dim eventsWereOn As Boolean
    Dim batchStarted As Boolean
    eventsWereOn = Application.EnableEvents
    If eventsWereOn Then Application.EnableEvents = False
    batchStarted = False

    On Error GoTo CleanFail

    Dim ws As Worksheet
    Set ws = GetImportSheet()

    ' --- 1. No row may be open in the editor --------------------------------
    Dim vSelected As Variant
    vSelected = ws.Range("IPE_SelectedGridRow").Value
    If IsNumeric(vSelected) Then
        If CLng(vSelected) > 0 Then
            MsgBox "Finish or cancel the row in the editor first.", _
                   vbExclamation, "Post Ready Rows"
            GoTo CleanExit
        End If
    End If

    ' --- 2. Resolve the bank-statement Account ------------------------------
    Dim acctName As String, accountID As String
    acctName = Trim$(CStr(modFinance.Nz(ws.Range("Import_Account").Value, "")))
    If acctName = "" Or acctName = "Select Account..." Then
        MsgBox "Please select an Account first.", vbExclamation, "Post Ready Rows"
        GoTo CleanExit
    End If
    accountID = modFinance.GetAccountIDByName(acctName)
    If accountID = "" Then
        MsgBox "Account '" & acctName & "' could not be found.", _
               vbExclamation, "Post Ready Rows"
        GoTo CleanExit
    End If

    ' --- 3. Count the rows by status ----------------------------------------
    ResetActiveCategoryCache
    Dim gridHdr As Range
    Set gridHdr = ws.Range("IP_GridHeader")
    Dim firstCol As Long, firstRow As Long
    firstCol = gridHdr.Column
    firstRow = gridHdr.row + 1

    Dim gridRow As Long, statusVal As String
    Dim readyCount As Long, pendingCount As Long
    For gridRow = firstRow To firstRow + GRID_ROW_COUNT - 1
        If ws.Cells(gridRow, firstCol + IPGC_DATE).Value = "" Then Exit For
        statusVal = CStr(modFinance.Nz(ws.Cells(gridRow, firstCol + IPGC_STATUS).Value, ""))
        If statusVal = STATUS_READY Then readyCount = readyCount + 1
        If statusVal = STATUS_PENDING Then pendingCount = pendingCount + 1
    Next gridRow

    If readyCount = 0 Then
        MsgBox "No row reads Ready. A row is Ready when its Payee and Category are " & _
               "filled in the grid; double-click a Pending row to fill them in the editor.", _
               vbInformation, "Post Ready Rows"
        GoTo CleanExit
    End If

    ' --- 4. Confirm ---------------------------------------------------------
    Dim confMsg As String
    confMsg = "Post " & readyCount & " Ready " & IIf(readyCount = 1, "row", "rows") & _
              " to " & acctName & "?"
    If pendingCount > 0 Then
        confMsg = confMsg & vbCrLf & pendingCount & _
                  IIf(pendingCount = 1, " row still needs", " rows still need") & _
                  " a payee or category and " & IIf(pendingCount = 1, "stays", "stay") & " in the grid."
    End If
    If MsgBox(confMsg, vbYesNo + vbQuestion, "Post Ready Rows") <> vbYes Then GoTo CleanExit

    ' --- 5. Post each Ready row ---------------------------------------------
    modFinance.BeginBatch
    batchStarted = True
    modFinance.UnprotectSheet ws

    Dim postedCount As Long, failedCount As Long
    Dim failedLines As String, failedShown As Long
    Dim sPayee As String, sType As String, sCatName As String, sMemo As String
    Dim catID As String, checkNum As String, bankRefID As String
    Dim vDate As Variant, vAmount As Variant
    Dim problem As String, newTxID As String
    Dim failedRows As Collection
    Set failedRows = New Collection

    For gridRow = firstRow To firstRow + GRID_ROW_COUNT - 1
        If ws.Cells(gridRow, firstCol + IPGC_DATE).Value = "" Then Exit For
        statusVal = CStr(modFinance.Nz(ws.Cells(gridRow, firstCol + IPGC_STATUS).Value, ""))
        If statusVal = STATUS_READY Then
            vDate = ws.Cells(gridRow, firstCol + IPGC_DATE).Value
            vAmount = ws.Cells(gridRow, firstCol + IPGC_AMOUNT).Value
            sPayee = Trim$(CStr(modFinance.Nz(ws.Cells(gridRow, firstCol + IPGC_PAYEE).Value, "")))
            sType = Trim$(CStr(modFinance.Nz(ws.Cells(gridRow, firstCol + IPGC_TYPE).Value, "")))
            sCatName = Trim$(CStr(modFinance.Nz(ws.Cells(gridRow, firstCol + IPGC_CATEGORY).Value, "")))
            sMemo = CStr(modFinance.Nz(ws.Cells(gridRow, firstCol + IPGC_DESCRIPTION).Value, ""))
            checkNum = Trim$(CStr(modFinance.Nz(ws.Cells(gridRow, firstCol + IPGC_CHECKNUM).Value, "")))
            bankRefID = Trim$(CStr(modFinance.Nz(ws.Cells(gridRow, firstCol + IPGC_BANKREFID).Value, "")))

            ' The Ready test, run again at the moment of posting.
            problem = ReadyRowProblem(ws, gridRow, firstCol, catID)
            If problem = "" Then
                If sType <> "Charge" And sType <> "Credit" Then
                    problem = "a " & sType & " is finished in the editor"
                End If
            End If

            newTxID = ""
            If problem = "" Then
                newTxID = modTransactionWriters.WriteRegularTransaction( _
                    accountID, CDate(vDate), sPayee, CDbl(vAmount), sType, catID, _
                    checkNum, sMemo, False, bankRefID)
                If newTxID = "" Then problem = "the register did not accept it"
            End If

            If problem = "" Then
                ' The register holds the entry, so the row reads Posted before
                ' anything else is written: trying again after an error cannot
                ' post it twice. It then shows what the register received, as
                ' Post Row does.
                ws.Cells(gridRow, firstCol + IPGC_STATUS).Value = STATUS_POSTED
                postedCount = postedCount + 1
                ws.Cells(gridRow, firstCol + IPGC_DATE).Value = CDate(vDate)
                ws.Cells(gridRow, firstCol + IPGC_PAYEE).Value = sPayee
                ws.Cells(gridRow, firstCol + IPGC_AMOUNT).Value = modFinance.AsMoney(CDbl(vAmount))
                ws.Cells(gridRow, firstCol + IPGC_TYPE).Value = sType
                ws.Cells(gridRow, firstCol + IPGC_RELACCT).Value = ""
                ws.Cells(gridRow, firstCol + IPGC_CATEGORY).Value = sCatName
                ws.Cells(gridRow, firstCol + IPGC_DESCRIPTION).Value = sMemo
            Else
                failedCount = failedCount + 1
                failedRows.Add gridRow
                Debug.Print "PostReadyRows: grid row " & gridRow & " not posted - " & problem
                If failedShown < LEFT_OUT_LINES_NAMED Then
                    failedLines = failedLines & vbCrLf & _
                        Format$(vDate, "Short Date") & "  " & sMemo & "  (" & problem & ")"
                    failedShown = failedShown + 1
                End If
            End If
        End If
    Next gridRow

    modFinance.ReprotectSheet ws
    modFinance.EndBatch
    batchStarted = False

    ' --- 6. Report ----------------------------------------------------------
    ' A row that failed no longer passes the Ready test; its status says so.
    Dim k As Long
    For k = 1 To failedRows.count
        UpdateRowStatus CLng(failedRows(k))
    Next k

    If eventsWereOn Then Application.EnableEvents = True
    RecalcBalanceImpact

    ' The status line, from the grid as it now stands, with the rows this
    ' run could not post.
    ShowGridStatus ws, True, failedCount, ""

    If failedCount > 0 Then
        MsgBox failedCount & IIf(failedCount = 1, " row was", " rows were") & _
               " not posted and " & IIf(failedCount = 1, "stays", "stay") & " in the grid:" & _
               failedLines & IIf(failedCount > failedShown, vbCrLf & "and " & _
               (failedCount - failedShown) & " more.", ""), _
               vbExclamation, "Post Ready Rows"
    End If
    Exit Sub

CleanExit:
    If eventsWereOn Then Application.EnableEvents = True
    Exit Sub
CleanFail:
    Dim errNum As Long, errDesc As String
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "PostReadyRows error: " & errNum & " - " & errDesc
    On Error Resume Next
    modFinance.ReprotectSheet ws
    If batchStarted Then modFinance.EndBatch
    ' Rows that read Posted were entered: once any row was posted or
    ' refused, the grid, the balance and the status line are brought into
    ' line with them.
    If postedCount + failedCount > 0 Then
        If Not failedRows Is Nothing Then
            For k = 1 To failedRows.count
                UpdateRowStatus CLng(failedRows(k))
            Next k
        End If
        RecalcBalanceImpact
        ShowGridStatus ws, True, failedCount, ""
    End If
    MsgBox "Posting the Ready rows didn't complete because of an unexpected " & _
           "error (" & modFinance.ErrorDetail(errNum, errDesc) & "). The rows that read Posted were entered; try " & _
           "again for the rest.", _
           vbCritical, "Post Ready Rows"
    GoTo CleanExit
End Sub

'----------------------------------------------------------------------------
' ShowGridStatus - Rewrites the status line from the grid after Post Row,
'   Skip Row and Post Ready Rows: the totals for the file loaded, in the
'   order posted, skipped, Ready, still needing a payee or category, each
'   only when its count is above zero; then the rows the last Post Ready
'   Rows could not post, and any note the post produced (a loan payoff).
'   The success color follows a post, the plain color a skip, and the
'   error color any row that could not be posted. Possible duplicate rows
'   are not counted; the balance line covers what is left to post.
'----------------------------------------------------------------------------
Private Sub ShowGridStatus(ws As Worksheet, ByVal afterPost As Boolean, _
                           ByVal failedCount As Long, ByVal extraNote As String)
    ' The post or skip has already happened; a failure here only leaves
    ' the line as it was.
    On Error GoTo StatusFail

    Dim gridHdr As Range
    Set gridHdr = ws.Range("IP_GridHeader")
    Dim firstCol As Long, firstRow As Long
    firstCol = gridHdr.Column
    firstRow = gridHdr.row + 1

    Dim gridRow As Long, statusVal As String
    Dim postedN As Long, skippedN As Long, readyN As Long, pendingN As Long
    For gridRow = firstRow To firstRow + GRID_ROW_COUNT - 1
        If ws.Cells(gridRow, firstCol + IPGC_DATE).Value = "" Then Exit For
        statusVal = CStr(modFinance.Nz(ws.Cells(gridRow, firstCol + IPGC_STATUS).Value, ""))
        Select Case statusVal
            Case STATUS_POSTED
                postedN = postedN + 1
            Case STATUS_SKIPPED
                skippedN = skippedN + 1
            Case STATUS_READY
                readyN = readyN + 1
            Case STATUS_PENDING
                pendingN = pendingN + 1
        End Select
    Next gridRow

    Dim msg As String
    msg = ""
    If postedN > 0 Then
        msg = msg & "  Posted " & postedN & IIf(postedN = 1, " row.", " rows.")
    End If
    If skippedN > 0 Then
        msg = msg & "  Skipped " & skippedN & IIf(skippedN = 1, " row.", " rows.")
    End If
    If readyN > 0 Then
        msg = msg & "  " & readyN & IIf(readyN = 1, " row reads", " rows read") & " Ready."
    End If
    If pendingN > 0 Then
        msg = msg & "  " & pendingN & IIf(pendingN = 1, " row still needs", " rows still need") & _
              " a payee or category."
    End If

    Dim sev As Long
    If afterPost Then
        sev = modFinance.SEV_SUCCESS
    Else
        sev = modFinance.SEV_INFO
    End If
    If failedCount > 0 Then
        msg = msg & "  " & failedCount & IIf(failedCount = 1, " row", " rows") & " could not be posted."
        sev = modFinance.SEV_ERROR
    End If
    If extraNote <> "" Then msg = msg & "  " & extraNote

    ' Only possible duplicates left to count (a check can leave that): the
    ' line is left as it is rather than emptied.
    If Trim$(msg) = "" Then
        Debug.Print "ShowGridStatus: no row to count; the status line is left as it is."
        Exit Sub
    End If

    SetStatus ws, Trim$(msg), sev
    Exit Sub

StatusFail:
    Debug.Print "ShowGridStatus error: " & Err.Number & " - " & Err.description
End Sub

'----------------------------------------------------------------------------
' RefreshGridStatus - The status line written again from the grid after
'   the user checks or unchecks Match Found (the Import Bank Records change
'   handler), in the plain color, as after a skip. Nothing is written
'   while the grid is empty.
'----------------------------------------------------------------------------
Public Sub RefreshGridStatus()
    On Error GoTo RefreshFail
    Dim ws As Worksheet
    Set ws = GetImportSheet()
    Dim gridHdr As Range
    Set gridHdr = ws.Range("IP_GridHeader")
    If ws.Cells(gridHdr.row + 1, gridHdr.Column + IPGC_DATE).Value = "" Then
        Debug.Print "RefreshGridStatus: the grid is empty; the status line is left as it is."
        Exit Sub
    End If
    ShowGridStatus ws, False, 0, ""
    Exit Sub

RefreshFail:
    Debug.Print "RefreshGridStatus error: " & Err.Number & " - " & Err.description
End Sub

'----------------------------------------------------------------------------
' ReadyRowProblem - Why a Charge or Credit grid row cannot post as it
'   stands: empty when it can. Fills catIDOut with the active category's ID.
'   The Ready status and Post Ready Rows both use this test.
'----------------------------------------------------------------------------
Private Function ReadyRowProblem(ws As Worksheet, ByVal gridRowNum As Long, _
                                 ByVal firstCol As Long, ByRef catIDOut As String) As String
    catIDOut = ""
    ReadyRowProblem = ""

    Dim payeeVal As String, catVal As String
    Dim dateVal As Variant, amtVal As Variant

    payeeVal = Trim$(CStr(modFinance.Nz(ws.Cells(gridRowNum, firstCol + IPGC_PAYEE).Value, "")))
    If payeeVal = "" Then
        ReadyRowProblem = "no payee"
        Exit Function
    End If

    catVal = Trim$(CStr(modFinance.Nz(ws.Cells(gridRowNum, firstCol + IPGC_CATEGORY).Value, "")))
    If catVal = "" Then
        ReadyRowProblem = "no category"
        Exit Function
    End If
    catIDOut = ActiveCategoryID(catVal)
    If catIDOut = "" Then
        ReadyRowProblem = "'" & catVal & "' is not an active category"
        Exit Function
    End If

    dateVal = ws.Cells(gridRowNum, firstCol + IPGC_DATE).Value
    If Not IsDate(dateVal) Then
        ReadyRowProblem = "the date could not be read"
        Exit Function
    End If

    amtVal = ws.Cells(gridRowNum, firstCol + IPGC_AMOUNT).Value
    If Not IsNumeric(amtVal) Then
        ReadyRowProblem = "no amount"
        Exit Function
    End If
    If CDbl(amtVal) <= 0 Then
        ReadyRowProblem = "the amount is not above zero"
        Exit Function
    End If
End Function

'----------------------------------------------------------------------------
' ActiveCategoryID - The ID of an active category named exactly, else "".
'   The active categories are read once into a name-to-ID map that lives
'   until the next file load, Post Row of a Charge or Credit, Post Ready
'   Rows or Clear Form (ResetActiveCategoryCache), so a 250-row grid is not
'   250 table scans.
'----------------------------------------------------------------------------
Private Function ActiveCategoryID(ByVal categoryName As String) As String
    ActiveCategoryID = ""
    categoryName = Trim$(categoryName)
    If categoryName = "" Then Exit Function

    If mActiveCatIDs Is Nothing Then
        Set mActiveCatIDs = CreateObject("Scripting.Dictionary")
        mActiveCatIDs.CompareMode = vbBinaryCompare
        Dim tblCat As ListObject
        Set tblCat = modFinance.GetTable(modFinance.TBL_CATEGORIES)
        If tblCat Is Nothing Then
            Debug.Print "ActiveCategoryID: tbl_Categories not found"
            Exit Function
        End If
        Dim colName As Long, colID As Long, colActive As Long, r As Long
        Dim nameText As String
        colName = tblCat.ListColumns("Category").Index
        colID = tblCat.ListColumns("CategoryID").Index
        colActive = tblCat.ListColumns("IsActive").Index
        For r = 1 To tblCat.ListRows.count
            If modFinance.IsYesOrTrue(tblCat.ListRows(r).Range.Cells(1, colActive).Value) Then
                nameText = Trim$(CStr(modFinance.Nz(tblCat.ListRows(r).Range.Cells(1, colName).Value, "")))
                If nameText <> "" Then
                    If Not mActiveCatIDs.Exists(nameText) Then
                        mActiveCatIDs.Add nameText, CStr(modFinance.Nz(tblCat.ListRows(r).Range.Cells(1, colID).Value, ""))
                    End If
                End If
            End If
        Next r
    End If

    If mActiveCatIDs.Exists(categoryName) Then
        ActiveCategoryID = CStr(mActiveCatIDs(categoryName))
    Else
        Debug.Print "ActiveCategoryID: no active category named '" & categoryName & "'"
    End If
End Function

'----------------------------------------------------------------------------
' ResetActiveCategoryCache - Forgets the active-category map so the next
'   Ready test reads tbl_Categories again.
'----------------------------------------------------------------------------
Private Sub ResetActiveCategoryCache()
    Set mActiveCatIDs = Nothing
End Sub

'----------------------------------------------------------------------------
' OnIPEPayeeChanged - Import Bank Records change handler for the editor's
'   Payee field. For a Charge or Credit that is not split, a Category that
'   is empty, or still holds the last suggestion, is filled with the
'   category the payee was last used with (payee memory), under the same
'   rule as a loaded row: a payee that names another of the user's accounts
'   leaves the category for the user.
'----------------------------------------------------------------------------
Public Sub OnIPEPayeeChanged()
    Dim ws As Worksheet
    Set ws = GetImportSheet()

    Dim sType As String
    sType = Trim$(CStr(modFinance.Nz(ws.Range("IPE_Type").Value, "")))
    If sType <> "Charge" And sType <> "Credit" Then Exit Sub
    If IsIPESplitModeVisible(ws) Then Exit Sub

    Dim payee As String, suggestion As String
    payee = Trim$(CStr(modFinance.Nz(ws.Range("IPE_Payee").Value, "")))
    suggestion = ""
    If payee <> "" Then
        Dim accountID As String
        accountID = modFinance.GetAccountIDByName( _
            Trim$(CStr(modFinance.Nz(ws.Range("Import_Account").Value, ""))))
        Dim ownNames As Object, allNames As Object
        Set allNames = AccountNameSet(accountID, ownNames)
        suggestion = ImportSuggestedCategory(payee, modFinance.PayeeMemoryMap(), allNames, ownNames)
    End If
    modFinance.PayeeMemoryApply ws, "IPE_Category", "Fill", suggestion
End Sub

'----------------------------------------------------------------------------
' ImportSuggestedCategory - The category payee memory suggests for an
'   imported row: the payee's remembered category, unless the payee is one
'   of the user's account names or institutions other than the account the
'   file belongs to - then the row is a payment or transfer between the
'   user's accounts, and the category is left for the editor.
'----------------------------------------------------------------------------
Private Function ImportSuggestedCategory(ByVal payee As String, memMap As Object, _
                                         allNames As Object, ownNames As Object) As String
    ImportSuggestedCategory = ""
    If payee = "" Then Exit Function
    If allNames.Exists(payee) Then
        If Not ownNames.Exists(payee) Then Exit Function
    End If
    If memMap.Exists(payee) Then ImportSuggestedCategory = CStr(memMap(payee))
End Function

'----------------------------------------------------------------------------
' AccountNameSet - Every account name and institution in the accounts
'   table (closed accounts included), compared without regard to case;
'   ownNamesOut holds the given account's own name and institution.
'----------------------------------------------------------------------------
Private Function AccountNameSet(ByVal accountID As String, ByRef ownNamesOut As Object) As Object
    Dim allNames As Object
    Set allNames = CreateObject("Scripting.Dictionary")
    allNames.CompareMode = vbTextCompare
    Set ownNamesOut = CreateObject("Scripting.Dictionary")
    ownNamesOut.CompareMode = vbTextCompare
    Set AccountNameSet = allNames

    Dim tbl As ListObject
    Set tbl = modFinance.GetTable(modFinance.TBL_ACCOUNTS)
    If tbl Is Nothing Then
        Debug.Print "AccountNameSet: tbl_Accounts not found; no account names."
        Exit Function
    End If

    Dim cID As Long, cName As Long, cInst As Long, r As Long
    Dim rowID As String, acctName As String, instName As String
    cID = tbl.ListColumns("AccountID").Index
    cName = tbl.ListColumns("AccountName").Index
    cInst = tbl.ListColumns("Institution").Index
    For r = 1 To tbl.ListRows.count
        rowID = CStr(modFinance.Nz(tbl.ListRows(r).Range.Cells(1, cID).Value, ""))
        If rowID <> "" Then
            acctName = Trim$(CStr(modFinance.Nz(tbl.ListRows(r).Range.Cells(1, cName).Value, "")))
            instName = Trim$(CStr(modFinance.Nz(tbl.ListRows(r).Range.Cells(1, cInst).Value, "")))
            If acctName <> "" Then
                If Not allNames.Exists(acctName) Then allNames.Add acctName, True
                If rowID = accountID Then
                    If Not ownNamesOut.Exists(acctName) Then ownNamesOut.Add acctName, True
                End If
            End If
            If instName <> "" Then
                If Not allNames.Exists(instName) Then allNames.Add instName, True
                If rowID = accountID Then
                    If Not ownNamesOut.Exists(instName) Then ownNamesOut.Add instName, True
                End If
            End If
        End If
    Next r
End Function

'----------------------------------------------------------------------------
' BuildPayeeMatcher - The payee names to look for in a bank description,
'   one entry per name (a Scripting.Dictionary): "Name", "Count" and, for
'   each way the name may be written there, "Phrase<n>", "Squeeze<n>" and
'   "Req<n>" (see AddMatchForm). The ways are the whole name and, for a
'   name with a place after a dash ("Caffe Europa - Las Olas"), the part
'   before the dash - except for the user's own account and institution
'   names, which are looked for whole. A web ending (.com, .net, .org, a
'   leading www.) is dropped from a name before it is looked for, as banks
'   seldom print it. A name under three characters is never looked for.
'----------------------------------------------------------------------------
Private Function BuildPayeeMatcher(memMap As Object, allNames As Object) As Collection
    Dim result As Collection
    Set result = New Collection
    Set BuildPayeeMatcher = result
    If memMap.count = 0 Then Exit Function

    Dim keyItem As Variant, payeeName As String, corePart As String
    Dim matchName As String
    Dim dashPos As Long
    Dim entry As Object
    For Each keyItem In memMap.keys
        payeeName = CStr(keyItem)
        ' The name as looked for: without a web ending, unless that would
        ' leave under three characters
        matchName = WithoutWebEnding(payeeName)
        If Len(matchName) < 3 Then matchName = payeeName
        If Len(payeeName) >= 3 Then
            Set entry = CreateObject("Scripting.Dictionary")
            entry.CompareMode = vbBinaryCompare
            entry("Name") = payeeName
            entry("Count") = 0
            AddMatchForm entry, matchName
            dashPos = InStr(1, matchName, "- ", vbBinaryCompare)
            If dashPos > 1 Then
                If Not allNames.Exists(payeeName) Then
                    corePart = Trim$(Left$(matchName, dashPos - 1))
                    If corePart <> "" Then AddMatchForm entry, corePart
                End If
            End If
            If entry("Count") > 0 Then result.Add entry
        Else
            Debug.Print "BuildPayeeMatcher: '" & payeeName & "' is under three characters; not looked for."
        End If
    Next keyItem
End Function

'----------------------------------------------------------------------------
' WithoutWebEnding - A payee name without a leading "www." and without a
'   ".com", ".net" or ".org" at its end ("Amazon.com" -> "Amazon"). A name
'   with none of them comes back as it was ("Com Ed" is not changed).
'----------------------------------------------------------------------------
Private Function WithoutWebEnding(ByVal nameText As String) As String
    Dim t As String
    t = Trim$(nameText)
    If LCase$(Left$(t, 4)) = "www." Then t = Mid$(t, 5)
    Select Case LCase$(Right$(t, 4))
        Case ".com", ".net", ".org"
            t = Left$(t, Len(t) - 4)
    End Select
    WithoutWebEnding = Trim$(t)
End Function

'----------------------------------------------------------------------------
' AddMatchForm - Adds one way of writing a payee name to its matcher entry:
'   the words with a space at each end and between them ("Phrase"), the
'   words run together ("Squeeze"), and the words that must all be found
'   when they are apart in the description ("Req", an array; every word
'   but the optional ones of IsMatchOptionalWord), kept only when one of
'   them is a word of three or more letters.
'----------------------------------------------------------------------------
Private Sub AddMatchForm(entry As Object, ByVal formText As String)
    Dim formWords() As String, wordCount As Long
    wordCount = MatchWords(formText, formWords)
    If wordCount = 0 Then
        Debug.Print "AddMatchForm: '" & formText & "' has no letters or digits; not looked for."
        Exit Sub
    End If

    Dim i As Long, phraseText As String, squeezeText As String, reqText As String
    Dim hasLongWord As Boolean
    phraseText = ""
    squeezeText = ""
    reqText = ""
    hasLongWord = False
    For i = 1 To wordCount
        phraseText = phraseText & " " & formWords(i)
        squeezeText = squeezeText & formWords(i)
        If Not IsMatchOptionalWord(formWords(i)) Then
            reqText = reqText & " " & formWords(i)
            If Len(formWords(i)) >= 3 Then
                If IsAllLetters(formWords(i)) Then hasLongWord = True
            End If
        End If
    Next i

    Dim n As Long
    n = CLng(entry("Count")) + 1
    entry("Count") = n
    entry("Phrase" & n) = phraseText & " "
    entry("Squeeze" & n) = squeezeText
    If hasLongWord Then
        entry("Req" & n) = Split(Trim$(reqText), " ")
    Else
        entry("Req" & n) = Empty
    End If
End Sub

'----------------------------------------------------------------------------
' MatchWords - The words of a text as the match reads them: cleaned by
'   NormalizeForMatch, with the Roman numerals II to IX read as 2 to 9.
'   Fills wordsOut (from 1) and returns the count; 0 for a text with no
'   letters or digits.
'----------------------------------------------------------------------------
Private Function MatchWords(ByVal textIn As String, ByRef wordsOut() As String) As Long
    MatchWords = 0
    Dim cleaned As String
    cleaned = NormalizeForMatch(textIn)
    If cleaned = "" Then Exit Function

    Dim parts() As String, i As Long
    parts = Split(cleaned, " ")
    ReDim wordsOut(1 To UBound(parts) + 1)
    For i = 0 To UBound(parts)
        wordsOut(i + 1) = RomanAsNumber(parts(i))
    Next i
    MatchWords = UBound(parts) + 1
End Function

'----------------------------------------------------------------------------
' RomanAsNumber - II to IX as their numbers ("Acme Subdivision II" is the bank's
'   "Acme Subdivision 2"); I, V and X stay letters, as they are usually initials.
'----------------------------------------------------------------------------
Private Function RomanAsNumber(ByVal wordIn As String) As String
    Select Case wordIn
        Case "II": RomanAsNumber = "2"
        Case "III": RomanAsNumber = "3"
        Case "IV": RomanAsNumber = "4"
        Case "VI": RomanAsNumber = "6"
        Case "VII": RomanAsNumber = "7"
        Case "VIII": RomanAsNumber = "8"
        Case "IX": RomanAsNumber = "9"
        Case Else: RomanAsNumber = wordIn
    End Select
End Function

'----------------------------------------------------------------------------
' IsMatchOptionalWord - A word of a payee name that the bank's description
'   need not carry when the name's words are found apart: articles, company
'   endings and the card words banks leave out.
'----------------------------------------------------------------------------
Private Function IsMatchOptionalWord(ByVal wordIn As String) As Boolean
    Select Case wordIn
        Case "THE", "OF", "AND", "A", "AN", "INC", "LLC", "CO", "CORP", _
             "CARD", "CREDIT", "VISA", "MASTERCARD", "MC", "STORE", "STORES"
            IsMatchOptionalWord = True
        Case Else
            IsMatchOptionalWord = False
    End Select
End Function

'----------------------------------------------------------------------------
' MatchAbbreviation - The whole words a bank abbreviation stands for,
'   separated by spaces ("AMER" is America or American), or "".
'----------------------------------------------------------------------------
Private Function MatchAbbreviation(ByVal wordIn As String) As String
    Select Case wordIn
        Case "BK", "BNK": MatchAbbreviation = "BANK"
        Case "AMER": MatchAbbreviation = "AMERICA AMERICAN"
        Case "MTG", "MTGE": MatchAbbreviation = "MORTGAGE"
        Case "PMT", "PYMT", "PYMNT", "PAYMNT": MatchAbbreviation = "PAYMENT"
        Case "MSTRCRD": MatchAbbreviation = "MASTERCARD"
        Case "NATL": MatchAbbreviation = "NATIONAL"
        Case "INTL": MatchAbbreviation = "INTERNATIONAL"
        Case "SVC": MatchAbbreviation = "SERVICE"
        Case "SVCS": MatchAbbreviation = "SERVICES"
        Case "CTR": MatchAbbreviation = "CENTER"
        Case "MKT": MatchAbbreviation = "MARKET"
        Case "ASSN", "ASSOC": MatchAbbreviation = "ASSOCIATION"
        Case "DEPT": MatchAbbreviation = "DEPARTMENT"
        Case "HOSP": MatchAbbreviation = "HOSPITAL"
        Case "MED": MatchAbbreviation = "MEDICAL"
        Case "PHARM": MatchAbbreviation = "PHARMACY"
        Case "UNIV": MatchAbbreviation = "UNIVERSITY"
        Case "ELEC": MatchAbbreviation = "ELECTRIC"
        Case "INS": MatchAbbreviation = "INSURANCE"
        Case "FIN": MatchAbbreviation = "FINANCIAL"
        Case "GRP": MatchAbbreviation = "GROUP"
        Case Else: MatchAbbreviation = ""
    End Select
End Function

'----------------------------------------------------------------------------
' IsAllLetters - True when every character of the word is a capital letter.
'----------------------------------------------------------------------------
Private Function IsAllLetters(ByVal wordIn As String) As Boolean
    Dim i As Long, code As Long
    IsAllLetters = (Len(wordIn) > 0)
    For i = 1 To Len(wordIn)
        code = AscW(Mid$(wordIn, i, 1))
        If code < 65 Or code > 90 Then
            IsAllLetters = False
            Exit Function
        End If
    Next i
End Function

'----------------------------------------------------------------------------
' MatchPayeeInText - The payee a bank description names, or "". A way of
'   writing a payee's name (BuildPayeeMatcher) is found when its words
'   stand together in the description, or stand there run together, or
'   when every one of its required words is somewhere in the description,
'   in any order - a word counting as found when the description holds it,
'   holds an abbreviation of it (MatchAbbreviation), or holds it run
'   together with the next required word. The payee whose found words are
'   the longest wins; on a tie, the longer name.
'----------------------------------------------------------------------------
Private Function MatchPayeeInText(ByVal bankText As String, matcher As Collection) As String
    MatchPayeeInText = ""
    If matcher Is Nothing Then Exit Function
    If matcher.count = 0 Then Exit Function

    Dim descWords() As String, wordCount As Long
    wordCount = MatchWords(bankText, descWords)
    If wordCount = 0 Then Exit Function

    ' The description with spaces, run together, where its words begin and
    ' end in the run-together text, and every word with what it abbreviates.
    Dim spacedText As String, squeezedText As String, boundsText As String
    Dim wordSet As Object, i As Long, k As Long
    Dim expansions() As String, expansionText As String
    Set wordSet = CreateObject("Scripting.Dictionary")
    wordSet.CompareMode = vbBinaryCompare
    spacedText = ""
    squeezedText = ""
    boundsText = "|0|"
    For i = 1 To wordCount
        spacedText = spacedText & " " & descWords(i)
        squeezedText = squeezedText & descWords(i)
        boundsText = boundsText & Len(squeezedText) & "|"
        If Not wordSet.Exists(descWords(i)) Then wordSet.Add descWords(i), True
        expansionText = MatchAbbreviation(descWords(i))
        If expansionText <> "" Then
            expansions = Split(expansionText, " ")
            For k = 0 To UBound(expansions)
                If Not wordSet.Exists(expansions(k)) Then wordSet.Add expansions(k), True
            Next k
        End If
    Next i
    spacedText = spacedText & " "

    Dim entry As Variant, formIndex As Long, formCount As Long
    Dim formScore As Double, bestScore As Double, bestName As String
    bestScore = 0
    bestName = ""
    For Each entry In matcher
        formCount = CLng(entry("Count"))
        For formIndex = 1 To formCount
            formScore = PayeeFormScore(CStr(entry("Phrase" & formIndex)), _
                                       CStr(entry("Squeeze" & formIndex)), _
                                       entry("Req" & formIndex), _
                                       spacedText, squeezedText, boundsText, wordSet)
            If formScore > bestScore Then
                bestScore = formScore
                bestName = CStr(entry("Name"))
            ElseIf formScore > 0 Then
                If formScore = bestScore Then
                    If Len(CStr(entry("Name"))) > Len(bestName) Then bestName = CStr(entry("Name"))
                End If
            End If
        Next formIndex
    Next entry
    MatchPayeeInText = bestName
End Function

'----------------------------------------------------------------------------
' PayeeFormScore - How well one way of writing a payee name is found in a
'   description: 0 when it is not found; the length of its run-together
'   words plus a half when they stand together (or run together between
'   word boundaries); the total length of its required words when all are
'   found apart - whichever is larger.
'----------------------------------------------------------------------------
Private Function PayeeFormScore(ByVal phraseText As String, ByVal squeezeText As String, _
                                ByVal reqWords As Variant, ByVal spacedText As String, _
                                ByVal squeezedText As String, ByVal boundsText As String, _
                                wordSet As Object) As Double
    Dim score As Double, p As Long
    score = 0

    If InStr(1, spacedText, phraseText, vbBinaryCompare) > 0 Then
        score = Len(squeezeText) + 0.5
    Else
        p = InStr(1, squeezedText, squeezeText, vbBinaryCompare)
        Do While p > 0
            If InStr(1, boundsText, "|" & CStr(p - 1) & "|", vbBinaryCompare) > 0 Then
                If InStr(1, boundsText, "|" & CStr(p - 1 + Len(squeezeText)) & "|", vbBinaryCompare) > 0 Then
                    score = Len(squeezeText) + 0.5
                    Exit Do
                End If
            End If
            p = InStr(p + 1, squeezedText, squeezeText, vbBinaryCompare)
        Loop
    End If

    If IsArray(reqWords) Then
        Dim j As Long, lastIndex As Long, foundLen As Long, allFound As Boolean
        Dim pairFound As Boolean
        lastIndex = UBound(reqWords)
        j = 0
        foundLen = 0
        allFound = True
        Do While j <= lastIndex
            If wordSet.Exists(CStr(reqWords(j))) Then
                foundLen = foundLen + Len(reqWords(j))
                j = j + 1
            Else
                pairFound = False
                If j < lastIndex Then
                    If wordSet.Exists(CStr(reqWords(j)) & CStr(reqWords(j + 1))) Then pairFound = True
                End If
                If pairFound Then
                    foundLen = foundLen + Len(reqWords(j)) + Len(reqWords(j + 1))
                    j = j + 2
                Else
                    allFound = False
                    Exit Do
                End If
            End If
        Loop
        If allFound Then
            If foundLen > score Then score = foundLen
        End If
    End If

    PayeeFormScore = score
End Function

'----------------------------------------------------------------------------
' NormalizeForMatch - Text in capitals with apostrophes dropped, every other
'   character that is not a letter or digit read as a space, letters and
'   digits that touch read apart, and runs of spaces collapsed: "Domino's"
'   and "DOMINOS 6633" both hold "DOMINOS", and "SHELL57443810007" holds
'   "SHELL".
'----------------------------------------------------------------------------
Private Function NormalizeForMatch(ByVal textIn As String) As String
    Dim i As Long, ch As String, code As Long
    Dim buf As String, lastKind As Long, thisKind As Long
    buf = ""
    lastKind = 0       ' 0 = a space (or the start), 1 = a letter, 2 = a digit
    textIn = UCase$(textIn)
    For i = 1 To Len(textIn)
        ch = Mid$(textIn, i, 1)
        code = AscW(ch)
        If code = 39 Or code = 8217 Then
            ' an apostrophe (straight or curly) is dropped
        Else
            If code >= 65 And code <= 90 Then
                thisKind = 1
            ElseIf code >= 48 And code <= 57 Then
                thisKind = 2
            Else
                thisKind = 0
            End If
            If thisKind = 0 Then
                If lastKind <> 0 Then buf = buf & " "
            Else
                If lastKind <> 0 Then
                    If lastKind <> thisKind Then buf = buf & " "
                End If
                buf = buf & ch
            End If
            lastKind = thisKind
        End If
    Next i
    NormalizeForMatch = Trim$(buf)
End Function

'----------------------------------------------------------------------------
' PopulateIPEFromAmortization - Fill the Split Line Entries with the
'   loan's next unpaid Principal and Interest plus its active escrow items,
'   keeping the bank's amount: anything above the scheduled payment goes on
'   an Extra Principal Payment line; anything below shows on the Remaining
'   line until the user adjusts the lines.  Captures the amortizationID in
'   mIPEAmortizationID for PostIPERow to consume.  Assigned to btnIPEPopAmort.
'
' Note: interest category is resolved from tbl_AcctLoan[LoanType] via
' modFinance.GetLoanInterestCategoryID.
'----------------------------------------------------------------------------
Public Sub PopulateIPEFromAmortization()
    Dim eventsWereOn As Boolean
    eventsWereOn = Application.EnableEvents
    If eventsWereOn Then Application.EnableEvents = False

    On Error GoTo CleanFail

    Dim ws As Worksheet
    Set ws = GetImportSheet()

    ' --- Guards -------------------------------------------------------------
    Dim sType As String
    sType = Trim$(CStr(modFinance.Nz(ws.Range("IPE_Type").Value, "")))
    If sType <> "Loan Payment" Then
        MsgBox "Populate from Amortization is only available when Type is " & _
               "'Loan Payment'.", vbExclamation, "Populate from Amortization"
        GoTo CleanExit
    End If

    Dim loanName As String, loanID As String
    loanName = Trim$(CStr(modFinance.Nz(ws.Range("IPE_LoanAccount").Value, "")))
    If loanName = "" Then
        MsgBox "Please select a Loan Account first.", _
               vbExclamation, "Populate from Amortization"
        GoTo CleanExit
    End If
    loanID = modFinance.GetAccountIDByName(loanName)
    If loanID = "" Then
        MsgBox "Loan account '" & loanName & "' could not be found.", _
               vbExclamation, "Populate from Amortization"
        GoTo CleanExit
    End If

    ' --- Fetch next unpaid amortization row ---------------------------------
    Dim payInfo As Object
    Set payInfo = modAmortization.GetNextAmortizationPayment(loanID)
    If payInfo Is Nothing Then
        MsgBox "No upcoming amortization payment found for '" & loanName & "'.", _
               vbInformation, "Populate from Amortization"
        GoTo CleanExit
    End If

    Dim principal As Double, interest As Double
    principal = CDbl(modFinance.Nz(payInfo("Principal"), 0))
    interest = CDbl(modFinance.Nz(payInfo("Interest"), 0))

    ' --- Determine interest category via tbl_AcctLoan[LoanType] -------------
    Dim interestCatID As String
    interestCatID = modFinance.GetLoanInterestCategoryID(loanID)

    ' --- Populate the Split Line Entries ------------------------------------
    modFinance.UnprotectSheet ws

    ' Clear all 8 lines first
    Dim i As Long
    For i = 1 To 8
        On Error Resume Next
        ws.Range("IPE_SplitDesc" & i).Value = ""
        ws.Range("IPE_SplitCat" & i).Value = ""
        ws.Range("IPE_SplitAmt" & i).Value = ""
        On Error GoTo CleanFail
    Next i

    ' Line 1: Principal
    ws.Range("IPE_SplitDesc1").Value = "Loan Principal Reduction"
    ws.Range("IPE_SplitCat1").Value = _
        modFinance.GetCategoryName(CAT_LOAN_PRINCIPAL)
    ws.Range("IPE_SplitAmt1").Value = modFinance.AsMoney(principal)

    ' Line 2: Interest
    ws.Range("IPE_SplitDesc2").Value = "Loan Interest"
    ws.Range("IPE_SplitCat2").Value = _
        modFinance.GetCategoryName(interestCatID)
    ws.Range("IPE_SplitAmt2").Value = modFinance.AsMoney(interest)

    ' Lines 3..N: active escrow items
    Dim escrowTotal As Double
    Dim NextLine As Long
    escrowTotal = PopulateIPEEscrowLines(ws, loanID, 3, NextLine, payInfo("ScheduledDate"))

    Dim scheduledTotal As Double
    scheduledTotal = modFinance.AsMoney(principal + interest + escrowTotal)

    ' --- The bank's amount stays; the difference is shown -------------------
    Dim vAmount As Variant
    Dim bankAmount As Double
    Dim difference As Double
    vAmount = ws.Range("IPE_Amount").Value
    If IsNumeric(vAmount) And Not IsEmpty(vAmount) Then
        bankAmount = modFinance.AsMoney(CDbl(vAmount))
    Else
        ' No amount came with the row: the scheduled payment is the amount.
        bankAmount = scheduledTotal
        ws.Range("IPE_Amount").Value = scheduledTotal
    End If
    difference = modFinance.AsMoney(bankAmount - scheduledTotal)

    If difference > 0 Then
        If NextLine <= 8 Then
            ws.Range("IPE_SplitDesc" & NextLine).Value = "Extra Principal Payment"
            ws.Range("IPE_SplitCat" & NextLine).Value = _
                modFinance.GetCategoryName(CAT_LOAN_PRINCIPAL)
            ws.Range("IPE_SplitAmt" & NextLine).Value = difference
            ShowIPEMode ws, "The bank amount is " & Format$(difference, "#,##0.00") & _
                " more than the scheduled payment of " & Format$(scheduledTotal, "#,##0.00") & _
                ".  It is shown as extra principal; if part of it is escrow, move it to the " & _
                "escrow line before posting.", modFinance.SEV_INFO
        Else
            ShowIPEMode ws, "The bank amount is " & Format$(difference, "#,##0.00") & _
                " more than the scheduled payment of " & Format$(scheduledTotal, "#,##0.00") & _
                ", and every split line is in use.  Adjust the lines so they add up to the " & _
                "bank amount before posting.", modFinance.SEV_ERROR
        End If
    ElseIf difference < 0 Then
        ShowIPEMode ws, "The bank amount is " & Format$(-difference, "#,##0.00") & _
            " less than the scheduled payment of " & Format$(scheduledTotal, "#,##0.00") & _
            ".  Adjust the lines so they add up to the bank amount before posting.", _
            modFinance.SEV_ERROR
    Else
        ShowIPEMode ws, "The lines match the scheduled payment of " & _
            Format$(scheduledTotal, "#,##0.00") & " - click Post Row when ready.", modFinance.SEV_INFO
    End If

    ' Capture amortization ID for PostIPERow
    mIPEAmortizationID = CStr(modFinance.Nz(payInfo("AmortizationID"), ""))

    modFinance.ReprotectSheet ws

CleanExit:
    If eventsWereOn Then Application.EnableEvents = True
    Exit Sub
CleanFail:
    Dim errNum As Long, errDesc As String
    errNum = Err.Number
    errDesc = Err.description
    Debug.Print "PopulateIPEFromAmortization error: " & errNum & " - " & errDesc
    On Error Resume Next
    modFinance.ReprotectSheet ws
    MsgBox "Loading the amortization defaults didn't complete because of " & _
           "an unexpected error (" & modFinance.ErrorDetail(errNum, errDesc) & "). Please try again.", _
           vbCritical, "Populate from Amortization"
    GoTo CleanExit
End Sub

'----------------------------------------------------------------------------
' IsIPESplitModeVisible - Returns True iff IPE_SplitSection's first row is
'   visible.  Used by PostIPERow to discriminate split vs regular for
'   Charge / Credit dispatch.  Loan Payment always has it visible
'   (RefreshIPESectionVisibility), so the check is only behaviorally
'   meaningful for Charge / Credit.
'----------------------------------------------------------------------------
Private Function IsIPESplitModeVisible(ws As Worksheet) As Boolean
    IsIPESplitModeVisible = False
    On Error Resume Next
    IsIPESplitModeVisible = _
        Not ws.Range("IPE_SplitSection").Rows(1).EntireRow.Hidden
    On Error GoTo 0
End Function

'----------------------------------------------------------------------------
' ValidateRawIPESplitLines - raw-cell walk.  Iterates the 8
'   split-editor lines via their named ranges (no intermediate filter).
'   Fails (returns False with a MsgBox already shown) if any line has:
'     * letters in its amount, OR
'     * an amount but no category, OR
'     * a category but no amount, OR
'     * a category that doesn't resolve to a CategoryID, OR
'     * with activeCategoriesOnly (a Charge or Credit), a category that is
'       not active.
'   Also fails if NO line is populated at all. With zeroLineAllowed (a
'   loan payment), a category beside an amount of 0.00 - an interest-only
'   row's principal line as Populate from Amortization Schedule writes it -
'   is a line with nothing to post, not a missing amount.
'
'   Must be called BEFORE ReadIPESplitLines, which silently skips lines
'   with an empty category - exactly the failure mode this validation
'   guards against.
'----------------------------------------------------------------------------
Private Function ValidateRawIPESplitLines(ws As Worksheet, _
                                          Optional ByVal zeroLineAllowed As Boolean = False, _
                                          Optional ByVal activeCategoriesOnly As Boolean = False) As Boolean
    ValidateRawIPESplitLines = False

    Dim i As Long
    Dim catName As String
    Dim vAmt As Variant
    Dim amtVal As Double
    Dim hasAnyLine As Boolean
    Dim amtGiven As Boolean
    hasAnyLine = False

    For i = 1 To 8
        catName = Trim$(CStr(modFinance.Nz(ws.Range("IPE_SplitCat" & i).Value, "")))
        vAmt = ws.Range("IPE_SplitAmt" & i).Value
        If modFinance.NotANumber(vAmt) Then
            MsgBox "Split line " & i & " Amount must be a number.", vbExclamation, "Post Row"
            Exit Function
        End If
        If IsNumeric(vAmt) Then
            amtVal = CDbl(vAmt)
        Else
            amtVal = 0
        End If

        If amtVal <> 0 Then
            If catName = "" Then
                MsgBox "Split line " & i & " has an amount but no Category.", _
                       vbExclamation, "Post Row"
                Exit Function
            End If
            If ResolveCategoryID(catName) = "" Then
                MsgBox "Split line " & i & " Category '" & catName & _
                       "' is not recognized.", vbExclamation, "Post Row"
                Exit Function
            End If
            If activeCategoriesOnly Then
                If ActiveCategoryID(catName) = "" Then
                    MsgBox "Split line " & i & " Category '" & catName & _
                           "' is not an active category.", vbExclamation, "Post Row"
                    Exit Function
                End If
            End If
            hasAnyLine = True
        ElseIf catName <> "" Then
            amtGiven = False
            If zeroLineAllowed Then
                If Not IsEmpty(vAmt) Then
                    If IsNumeric(vAmt) Then amtGiven = True
                End If
            End If
            If Not amtGiven Then
                If zeroLineAllowed Then
                    MsgBox "Split line " & i & " has a Category but no Amount.", _
                           vbExclamation, "Post Row"
                Else
                    MsgBox "Split line " & i & " has a Category but its Amount is blank or 0.00.", _
                           vbExclamation, "Post Row"
                End If
                Exit Function
            End If
        End If
    Next i

    If Not hasAnyLine Then
        MsgBox "No split lines have an amount entered.", _
               vbExclamation, "Post Row"
        Exit Function
    End If

    ValidateRawIPESplitLines = True
End Function

'----------------------------------------------------------------------------
' ReadIPESplitLines - Filtered reader.  Returns a Collection of
'   Scripting.Dictionary items, each with keys:
'     "CategoryID"  (String)
'     "Amount"      (Double, signed as entered)
'     "Description" (String)
'   Lines with both an empty Category AND zero Amount are skipped.
'   Lines with an unresolvable Category are skipped (ValidateRawIPESplitLines
'   has already caught these by the time we get here, but be defensive).
'   Empty Description is fine.
'----------------------------------------------------------------------------
Private Function ReadIPESplitLines(ws As Worksheet) As Collection
    Dim result As Collection
    Set result = New Collection

    Dim i As Long
    Dim catName As String, descVal As String
    Dim vAmt As Variant, amtVal As Double
    Dim catID As String

    For i = 1 To 8
        catName = Trim$(CStr(modFinance.Nz(ws.Range("IPE_SplitCat" & i).Value, "")))
        descVal = Trim$(CStr(modFinance.Nz(ws.Range("IPE_SplitDesc" & i).Value, "")))
        vAmt = ws.Range("IPE_SplitAmt" & i).Value
        If IsNumeric(vAmt) Then
            amtVal = CDbl(vAmt)
        Else
            amtVal = 0
        End If

        ' Skip wholly-empty lines
        If catName = "" And amtVal = 0 Then GoTo NextLine

        catID = ResolveCategoryID(catName)
        If catID = "" Then GoTo NextLine

        Dim item As Object
        Set item = CreateObject("Scripting.Dictionary")
        item("CategoryID") = catID
        item("Amount") = amtVal
        item("Description") = descVal
        result.Add item
NextLine:
    Next i

    Set ReadIPESplitLines = result
End Function

'----------------------------------------------------------------------------
' PopulateIPEEscrowLines - Helper for PopulateIPEFromAmortization.
'   Mirrors modScheduler.PopulateLoanEscrowLines: walks tbl_EscrowItems,
'   filters to active escrow items for the given loanAccountID, and writes
'   one IPE split line per match starting at startLine.  Returns the sum
'   of escrow amounts written; nextLineOut is the first line left free.
'----------------------------------------------------------------------------
Private Function PopulateIPEEscrowLines(ws As Worksheet, _
                                        ByVal loanAccountID As String, _
                                        ByVal startLine As Long, _
                                        ByRef nextLineOut As Long, _
                                        ByVal escrowDate As Variant) As Double
    ' "Active" means in effect on escrowDate, the next payment's due date
    ' (today when it is not a date), as for a post.
    PopulateIPEEscrowLines = 0
    nextLineOut = startLine

    Dim lineNum As Long, escrowTotal As Double
    Dim escItem As Object
    Dim escAmt As Double
    lineNum = startLine
    escrowTotal = 0

    For Each escItem In modEscrow.GetEscrowItemsForAccount(loanAccountID, True, escrowDate)
        If lineNum > 8 Then Exit For
        escAmt = modFinance.AsMoney(escItem("EffectiveMonthly"))
        ws.Range("IPE_SplitDesc" & lineNum).Value = _
            IIf(CStr(escItem("Description")) = "", "Escrow", escItem("Description"))
        ws.Range("IPE_SplitCat" & lineNum).Value = _
            modFinance.GetCategoryName(CStr(escItem("CategoryID")))
        ws.Range("IPE_SplitAmt" & lineNum).Value = escAmt
        escrowTotal = escrowTotal + escAmt
        lineNum = lineNum + 1
    Next escItem

    nextLineOut = lineNum
    PopulateIPEEscrowLines = escrowTotal
End Function
