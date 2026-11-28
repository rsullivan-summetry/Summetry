Attribute VB_Name = "modBackup"
Option Explicit

' ============================================================
' modBackup - close-time backup copies, and the workbook's
' folder on this PC
' ============================================================
' The backup is called from ThisWorkbook.Workbook_BeforeClose; the
' Save As helpers serve the workbook's own Save As (the save event
' and the close).
'
' Behavior notes (documented for Help & About and Settings):
'   - The close asks "Save changes?" before anything else (see
'     Workbook_BeforeClose). The backup is made after Yes, when
'     nothing changed since the last save, or while AutoSave is on
'     (Excel then saves changes by itself). No closes without
'     saving and without a backup; Cancel stops the close.
'   - The backup is a SaveCopyAs snapshot of the workbook as it
'     stands at the close, with the report and Developer Mode
'     sheets hidden (after Yes, as it was just saved).
'   - SaveCopyAs writes the workbook in its CURRENT file format
'     (.xlsm or .xlsb). A copy must carry the same extension as
'     the source file or Excel will not open it, so every copy
'     this workbook writes takes its extension from
'     WorkbookFileExtension below (the rollover archive uses it
'     too).
'   - A workbook kept in a OneDrive folder reports its location
'     as a web address. LocalFolderOfWorkbook turns that address
'     back into the synced folder on this PC and uses it only
'     when the workbook is actually found there (a folder name
'     with accented letters included). When it cannot,
'     the default backup folder is Summetry\Backups under the
'     Windows local application-data folder, and the close that
'     first creates that folder says so.
'   - Config_BackupRetention: 0 (or blank) keeps every backup;
'     N > 0 keeps the newest N. Only files exactly matching
'       <name>.YYYYMMDD_HHMMSS.xlsm or .xlsb
'     for THIS workbook's base name are ever considered for
'     pruning, and both extensions count toward N so the limit
'     holds across a change of save format.
' ============================================================

Private Const STAMP_LEN As Long = 15            ' yyyymmdd_hhmmss
Private Const FALLBACK_SUBFOLDER As String = "\Summetry\Backups\"
Private Const BACKUP_TITLE As String = "Summetry Backup"

' ------------------------------------------------------------
' WorkbookFileExtension - the extension every copy of this
' workbook must carry: ".xlsm" or ".xlsb", lower case, with the
' dot. Resolved from the saved file format first, then from the
' file name; ".xlsm" when neither is recognized.
' ------------------------------------------------------------
Public Function WorkbookFileExtension() As String
    Dim ext As String
    ext = ""

    On Error Resume Next
    Select Case ThisWorkbook.fileFormat
        Case xlOpenXMLWorkbookMacroEnabled
            ext = ".xlsm"
        Case xlExcel12
            ext = ".xlsb"
    End Select
    On Error GoTo 0

    If Len(ext) = 0 Then
        Dim dotPos As Long
        dotPos = InStrRev(ThisWorkbook.Name, ".")
        If dotPos > 1 And dotPos < Len(ThisWorkbook.Name) Then
            ext = LCase$(Mid$(ThisWorkbook.Name, dotPos))
        End If
    End If

    If ext <> ".xlsm" And ext <> ".xlsb" Then
        Debug.Print "WorkbookFileExtension: format " & ThisWorkbook.fileFormat & _
                    " / name " & ThisWorkbook.Name & " not recognized; using .xlsm"
        ext = ".xlsm"
    End If

    WorkbookFileExtension = ext
End Function

' ------------------------------------------------------------
' FileFormatFor - the format a Save As to this path uses, from
' its extension: Excel Binary Workbook for ".xlsb", else
' Excel Macro-Enabled Workbook.
' ------------------------------------------------------------
Public Function FileFormatFor(ByVal filePath As String) As XlFileFormat
    If LCase$(Right$(filePath, 5)) = ".xlsb" Then
        FileFormatFor = xlExcel12
    Else
        FileFormatFor = xlOpenXMLWorkbookMacroEnabled
    End If
End Function

' ------------------------------------------------------------
' AskSaveAsPath - the file a Save As goes to, chosen in a Save As
' window that offers the two formats this workbook can be kept in
' (.xlsm and .xlsb). A name typed with another Excel extension
' (e.g. xlsx) has it replaced by this workbook's own, and any
' other name has this workbook's own added. A web address is
' turned into its folder on this PC when it has one; one that has
' none is returned as it is, and the save then leaves Excel's own
' question about replacing a file on. "" when Cancel is clicked,
' or when an existing file of that name is not to be replaced.
' ------------------------------------------------------------
Public Function AskSaveAsPath() As String
    Dim startName As String, ownName As String
    Dim chosen As Variant
    Dim chosenPath As String
    Dim typedExt As String
    Dim dotPos As Long, slashPos As Long
    Dim formatIndex As Long
    Dim webCut As Long, pcFolder As String

    AskSaveAsPath = ""
    ownName = LocalFullNameOfWorkbook(ThisWorkbook)
    startName = ownName
    If Len(startName) = 0 Then startName = ThisWorkbook.Name
    If WorkbookFileExtension() = ".xlsb" Then
        formatIndex = 2
    Else
        formatIndex = 1
    End If

    chosen = Application.GetSaveAsFilename( _
        InitialFileName:=startName, _
        FileFilter:="Excel Macro-Enabled Workbook (*.xlsm),*.xlsm,Excel Binary Workbook (*.xlsb),*.xlsb", _
        FilterIndex:=formatIndex, _
        Title:="Save As")
    If VarType(chosen) = vbBoolean Then
        Debug.Print "AskSaveAsPath: Save As canceled; nothing saved."
        Exit Function
    End If
    chosenPath = CStr(chosen)

    ' A web address (a folder kept online) becomes its folder on this PC
    ' when it has one, so a file already there is seen below
    If IsWebAddress(chosenPath) Then
        webCut = InStrRev(chosenPath, "/")
        pcFolder = ""
        If webCut > 8 Then pcFolder = LocalFolderFor(Left$(chosenPath, webCut - 1))
        If Len(pcFolder) > 0 Then
            chosenPath = pcFolder & "\" & DecodeWebPath(Mid$(chosenPath, webCut + 1))
            Debug.Print "AskSaveAsPath: the web address chosen is the folder " & pcFolder & " on this PC."
        Else
            Debug.Print "AskSaveAsPath: the web address chosen has no folder on this PC; " & _
                        "Excel asks before it replaces a file there."
        End If
    End If

    ' The file keeps a format this workbook can be saved in
    dotPos = InStrRev(chosenPath, ".")
    slashPos = InStrRev(chosenPath, "\")
    If InStrRev(chosenPath, "/") > slashPos Then slashPos = InStrRev(chosenPath, "/")
    typedExt = ""
    If dotPos > slashPos Then typedExt = LCase$(Mid$(chosenPath, dotPos))
    If typedExt <> ".xlsm" And typedExt <> ".xlsb" Then
        If Left$(typedExt, 3) = ".xl" Then chosenPath = Left$(chosenPath, dotPos - 1)
        chosenPath = chosenPath & WorkbookFileExtension()
        Debug.Print "AskSaveAsPath: the name did not end in .xlsm or .xlsb; saving as " & chosenPath
    End If

    ' Another file of that name is replaced only when the user says so, and
    ' so is the workbook's own file when it was opened read-only; otherwise
    ' the workbook's own file is simply saved again
    If StrComp(chosenPath, ownName, vbTextCompare) <> 0 Or ThisWorkbook.ReadOnly Then
        If fileExists(chosenPath) Then
            If MsgBox("A file named " & Mid$(chosenPath, InStrRev(chosenPath, "\") + 1) & _
                      " already exists in that folder." & vbCrLf & vbCrLf & "Replace it?", _
                      vbYesNo + vbExclamation + vbDefaultButton2, "Save As") = vbNo Then
                Debug.Print "AskSaveAsPath: " & chosenPath & " not replaced; nothing saved."
                Exit Function
            End If
        End If
    End If
    AskSaveAsPath = chosenPath
End Function

' ------------------------------------------------------------
' RunCloseBackup - called by Workbook_BeforeClose after Yes to
' the save question, when nothing changed since the last save,
' or while AutoSave is on: makes the backup when backups are on.
' A close without saving makes none.
' ------------------------------------------------------------
Public Sub RunCloseBackup()

    Dim backupEnabled As Boolean
    backupEnabled = modFinance.IsYesOrTrue( _
        modFinance.GetConfigValueWithDefault("Config_BackupEnabled", False))

    If Not backupEnabled Then
        Debug.Print "RunCloseBackup: skipped (backups disabled)."
        Exit Sub
    End If

    If ThisWorkbook.Path = "" Then
        Debug.Print "RunCloseBackup: skipped (workbook has never been saved)."
        Exit Sub
    End If

    MakeBackupCopy
End Sub

' ------------------------------------------------------------
' MakeBackupCopy - resolves the backup folder, writes the
' timestamped copy and prunes by the retention setting. Every
' failure path shows a message; nothing here stops the close.
' ------------------------------------------------------------
Private Sub MakeBackupCopy()

    ' ---- Resolve target folder ----
    Dim backupPath As String
    Dim usingFallback As Boolean, fallbackExisted As Boolean
    usingFallback = False
    fallbackExisted = True

    backupPath = Trim$(CStr(modFinance.GetConfigValueWithDefault("Config_BackupPath", "")))
    If Len(backupPath) = 0 Then
        backupPath = DefaultBackupFolder(usingFallback)
        If Len(backupPath) = 0 Then
            MsgBox "Automatic backup FAILED." & vbCrLf & vbCrLf & _
                   "No backup folder could be found for " & ThisWorkbook.Name & ". Click " & _
                   "Browse on the Settings sheet to choose one. No backup was made this time.", _
                   vbExclamation, BACKUP_TITLE
            Exit Sub
        End If
    ElseIf IsWebAddress(backupPath) Then
        Dim mappedPath As String
        mappedPath = LocalFolderFor(backupPath)
        If Len(mappedPath) = 0 Then
            MsgBox "Automatic backup FAILED." & vbCrLf & vbCrLf & _
                   "The Preferred Backup Path on the Settings sheet is a web address:" & vbCrLf & _
                   backupPath & vbCrLf & vbCrLf & _
                   "Backups need a folder on this PC or on your network. Click Browse on " & _
                   "the Settings sheet to choose one. No backup was made this time.", _
                   vbExclamation, BACKUP_TITLE
            Exit Sub
        End If
        backupPath = mappedPath
    End If
    If Right$(backupPath, 1) <> "\" Then backupPath = backupPath & "\"

    If usingFallback Then fallbackExisted = PathExists(backupPath)

    If Not EnsureFolderPath(backupPath) Then
        MsgBox "Automatic backup FAILED." & vbCrLf & vbCrLf & _
               "The backup folder could not be reached or created:" & vbCrLf & _
               backupPath & vbCrLf & vbCrLf & _
               "Check the drive and the Preferred Backup Path on the Settings sheet. " & _
               "No backup was made this time.", _
               vbExclamation, BACKUP_TITLE
        Exit Sub
    End If

    ' ---- Build timestamped copy name ----
    Dim baseName As String
    Dim dotPos As Long
    dotPos = InStrRev(ThisWorkbook.Name, ".")
    If dotPos > 1 Then
        baseName = Left$(ThisWorkbook.Name, dotPos - 1)
    Else
        baseName = ThisWorkbook.Name
    End If

    ' The copy must carry this workbook's own extension (see
    ' WorkbookFileExtension) or Excel will refuse to open it.
    Dim copyExt As String
    copyExt = WorkbookFileExtension()

    Dim backupName As String
    backupName = baseName & "." & Format$(Now, "yyyymmdd_hhmmss") & copyExt

    ' ---- Save the copy ----
    On Error Resume Next
    Err.Clear
    modFinance.SaveCopyMarked backupPath & backupName
    If Err.Number <> 0 Then
        Dim failReason As String
        failReason = Err.description
        Err.Clear
        On Error GoTo 0
        MsgBox "Automatic backup FAILED." & vbCrLf & vbCrLf & _
               "Excel reported: " & failReason & vbCrLf & vbCrLf & _
               "Target: " & backupPath & backupName & vbCrLf & vbCrLf & _
               "Check the drive and the Preferred Backup Path on the Settings sheet.", _
               vbExclamation, BACKUP_TITLE
        Exit Sub
    End If
    On Error GoTo 0

    ' ---- The local fallback folder is announced once, when created ----
    If usingFallback And Not fallbackExisted Then
        MsgBox ThisWorkbook.Name & " is in OneDrive or SharePoint and its folder on " & _
               "this PC couldn't be found, so its backups are being saved to:" & vbCrLf & _
               backupPath & vbCrLf & vbCrLf & _
               "To use a different folder, click Browse on the Settings sheet.", _
               vbInformation, BACKUP_TITLE
    End If

    ' ---- Optional retention pruning ----
    Dim retainCount As Long
    retainCount = 0
    On Error Resume Next
    retainCount = CLng(modFinance.GetConfigValueWithDefault("Config_BackupRetention", 0))
    On Error GoTo 0

    If retainCount > 0 Then
        PruneOldBackups backupPath, baseName, retainCount
    End If

End Sub

' ------------------------------------------------------------
' DefaultBackupFolder - the folder a blank Preferred Backup Path
' means, with a trailing backslash: the Backups folder beside the
' workbook, or, when the workbook's online location has no folder
' on this PC, the local fallback folder (usingFallback returns
' True). Returns "" only when neither can be formed.
' ------------------------------------------------------------
Public Function DefaultBackupFolder(ByRef usingFallback As Boolean) As String
    usingFallback = False
    DefaultBackupFolder = ""

    Dim wbFolder As String
    wbFolder = WorkbookLocalFolder()
    If Len(wbFolder) > 0 Then
        DefaultBackupFolder = wbFolder & "\Backups\"
        Exit Function
    End If

    usingFallback = True
    Dim appData As String
    appData = Environ$("LOCALAPPDATA")
    If Len(appData) = 0 Then
        Debug.Print "DefaultBackupFolder: no local application-data folder is set; no default backup folder."
        Exit Function
    End If
    DefaultBackupFolder = appData & FALLBACK_SUBFOLDER
End Function

' ------------------------------------------------------------
' BrowseStartFolder - the folder the Settings sheet's Browse
' button opens at, with a trailing backslash: the Preferred Backup
' Path (a web address turned into its folder on this PC), else the
' Backups folder beside the workbook, created if needed. The local
' fallback folder is used only once it exists, so the close that
' first creates it still announces it. "" lets the browser open at
' its own default folder.
' ------------------------------------------------------------
Public Function BrowseStartFolder(ByVal preferredPath As String) As String
    Dim startPath As String
    Dim usingFallback As Boolean

    BrowseStartFolder = ""
    usingFallback = False

    startPath = Trim$(preferredPath)
    If Len(startPath) > 0 And IsWebAddress(startPath) Then startPath = LocalFolderFor(startPath)
    If Len(startPath) = 0 Then startPath = DefaultBackupFolder(usingFallback)
    If Len(startPath) = 0 Then
        Debug.Print "BrowseStartFolder: no backup folder is known yet."
        Exit Function
    End If
    If Right$(startPath, 1) <> "\" Then startPath = startPath & "\"

    If usingFallback Then
        If PathExists(startPath) Then
            BrowseStartFolder = startPath
        Else
            Debug.Print "BrowseStartFolder: the local fallback folder does not exist yet; not created here."
        End If
        Exit Function
    End If

    If EnsureFolderPath(startPath) Then
        BrowseStartFolder = startPath
    Else
        Debug.Print "BrowseStartFolder: could not reach or create " & startPath
    End If
End Function

' ------------------------------------------------------------
' WorkbookLocalFolder - this workbook's folder as a path on this
' PC or network, without a trailing backslash; "" when the
' workbook has never been saved or its web address cannot be
' matched to a synced folder that holds it.
' ------------------------------------------------------------
Public Function WorkbookLocalFolder() As String
    WorkbookLocalFolder = LocalFolderOfWorkbook(ThisWorkbook)
End Function

' ------------------------------------------------------------
' LocalFolderOfWorkbook - the same for any open workbook. A web
' address is accepted only when the workbook's file is found in
' the synced folder it maps to.
' ------------------------------------------------------------
Public Function LocalFolderOfWorkbook(wb As Workbook) As String
    LocalFolderOfWorkbook = ""
    If wb Is Nothing Then Exit Function

    Dim wbPath As String
    wbPath = wb.Path
    If Len(wbPath) = 0 Then Exit Function

    If Not IsWebAddress(wbPath) Then
        LocalFolderOfWorkbook = wbPath
        Exit Function
    End If

    Dim candidate As String
    candidate = LocalFolderFor(wbPath)
    If Len(candidate) = 0 Then Exit Function

    If fileExists(candidate & "\" & wb.Name) Then
        LocalFolderOfWorkbook = candidate
    Else
        Debug.Print "LocalFolderOfWorkbook: " & wb.Name & " was not found in " & candidate & _
                    "; its web address is not matched to a folder on this PC."
    End If
End Function

' ------------------------------------------------------------
' LocalFullNameOfWorkbook - folder plus file name on this PC, or
' "" when the folder cannot be found (see LocalFolderOfWorkbook).
' ------------------------------------------------------------
Public Function LocalFullNameOfWorkbook(wb As Workbook) As String
    LocalFullNameOfWorkbook = ""
    If wb Is Nothing Then Exit Function

    Dim folder As String
    folder = LocalFolderOfWorkbook(wb)
    If Len(folder) > 0 Then LocalFullNameOfWorkbook = folder & "\" & wb.Name
End Function

' ------------------------------------------------------------
' IsWebAddress - True for a location that starts http:// or
' https://, which is how Excel reports a workbook kept online.
' ------------------------------------------------------------
Public Function IsWebAddress(ByVal location As String) As Boolean
    Dim lowerLoc As String
    lowerLoc = LCase$(Trim$(location))
    IsWebAddress = (Left$(lowerLoc, 7) = "http://") Or (Left$(lowerLoc, 8) = "https://")
End Function

' ------------------------------------------------------------
' LocalFolderFor - turns a OneDrive web address into the matching
' synced folder on this PC, without a trailing backslash, and
' returns it only when that folder exists; "" otherwise. A
' location that is not a web address is returned unchanged.
'   Personal OneDrive:    https://d.docs.live.net/<id>/<folders>
'                         -> the personal OneDrive folder\<folders>
'   Work/school OneDrive: https://<org>-my.sharepoint.com/personal/
'                         <user>/Documents/<folders>
'                         -> the work OneDrive folder\<folders>
' The synced folders come from the OneDriveConsumer,
' OneDriveCommercial and OneDrive environment values Windows
' sets. Other online libraries are not matched.
' ------------------------------------------------------------
Public Function LocalFolderFor(ByVal location As String) As String
    LocalFolderFor = ""

    If Not IsWebAddress(location) Then
        LocalFolderFor = location
        Exit Function
    End If

    Dim addr As String, lowerAddr As String, marker As String
    Dim rest As String, root As String
    Dim cut As Long

    addr = DecodeWebPath(Trim$(location))
    Do While Right$(addr, 1) = "/"
        addr = Left$(addr, Len(addr) - 1)
    Loop
    lowerAddr = LCase$(addr)

    marker = "d.docs.live.net/"
    cut = InStr(1, lowerAddr, marker)
    If cut > 0 Then
        rest = Mid$(addr, cut + Len(marker))       ' <id>/<folders>
        rest = AfterFirstSegment(rest)             ' <folders>
        root = FirstNonBlank(Environ$("OneDriveConsumer"), Environ$("OneDrive"))
    Else
        marker = "-my.sharepoint.com/personal/"
        cut = InStr(1, lowerAddr, marker)
        If cut > 0 Then
            rest = Mid$(addr, cut + Len(marker))   ' <user>/Documents/<folders>
            rest = AfterFirstSegment(rest)         ' Documents/<folders>
            rest = AfterFirstSegment(rest)         ' <folders>
            root = FirstNonBlank(Environ$("OneDriveCommercial"), Environ$("OneDrive"))
        End If
    End If

    If Len(root) = 0 Then
        Debug.Print "LocalFolderFor: no synced folder on this PC is known for " & location
        Exit Function
    End If

    Dim candidate As String
    candidate = root
    Do While Right$(candidate, 1) = "\"
        candidate = Left$(candidate, Len(candidate) - 1)
    Loop
    If Len(rest) > 0 Then candidate = candidate & "\" & Replace(rest, "/", "\")

    If PathExists(candidate) Then
        LocalFolderFor = candidate
    Else
        Debug.Print "LocalFolderFor: " & candidate & " does not exist; " & location & " is not matched."
    End If
End Function

' ------------------------------------------------------------
' DecodeWebPath - replaces the %XX escapes of a web address with
' the characters themselves: a plain character (a space is %20),
' or a letter written as two to four escapes in a row (UTF-8: an
' accented letter such as %C3%A7). An escape that is neither is
' left as it is, and the folder check that follows then fails,
' which leads to the fallback folder.
' ------------------------------------------------------------
Private Function DecodeWebPath(ByVal webPath As String) As String
    Dim outText As String
    Dim i As Long, k As Long
    Dim firstByte As Long, nextByte As Long
    Dim codePoint As Long, moreBytes As Long
    Dim wholeLetter As Boolean

    i = 1
    Do While i <= Len(webPath)
        firstByte = EscapedByte(webPath, i)
        If firstByte < 0 Then
            ' not an escape
            outText = outText & Mid$(webPath, i, 1)
            i = i + 1
        ElseIf firstByte < 128 Then
            ' a plain character; a control character stays escaped
            If firstByte >= 32 And firstByte < 127 Then
                outText = outText & Chr$(firstByte)
            Else
                outText = outText & Mid$(webPath, i, 3)
            End If
            i = i + 3
        Else
            ' the first of two to four escapes that make one letter
            moreBytes = 0
            If firstByte >= 194 And firstByte <= 223 Then
                codePoint = firstByte And 31
                moreBytes = 1
            ElseIf firstByte >= 224 And firstByte <= 239 Then
                codePoint = firstByte And 15
                moreBytes = 2
            ElseIf firstByte >= 240 And firstByte <= 244 Then
                codePoint = firstByte And 7
                moreBytes = 3
            End If
            wholeLetter = (moreBytes > 0)
            For k = 1 To moreBytes
                nextByte = EscapedByte(webPath, i + 3 * k)
                If nextByte < 128 Or nextByte > 191 Then
                    wholeLetter = False
                    Exit For
                End If
                codePoint = codePoint * 64 + (nextByte And 63)
            Next k
            ' Escapes that are not a letter's proper form are left as written:
            ' a letter written longer than it needs, half of a pair, or a
            ' number above the last letter there is
            If wholeLetter Then
                If moreBytes = 2 And codePoint < 2048 Then wholeLetter = False
                If moreBytes = 3 And codePoint < 65536 Then wholeLetter = False
                If codePoint >= 55296 And codePoint <= 57343 Then wholeLetter = False
                If codePoint > 1114111 Then wholeLetter = False
            End If
            If wholeLetter Then
                If codePoint < 65536 Then
                    outText = outText & ChrW$(codePoint)
                Else
                    codePoint = codePoint - 65536
                    outText = outText & ChrW$(55296 + (codePoint \ 1024)) & _
                              ChrW$(56320 + (codePoint Mod 1024))
                End If
                i = i + 3 * (moreBytes + 1)
            Else
                outText = outText & Mid$(webPath, i, 3)
                i = i + 3
            End If
        End If
    Loop
    DecodeWebPath = outText
End Function

' The byte an escape stands for (0 to 255) when the text holds "%" and two
' hexadecimal digits at this place; -1 when it does not.
Private Function EscapedByte(ByVal webPath As String, ByVal startAt As Long) As Long
    Dim hexPair As String

    EscapedByte = -1
    If startAt + 2 > Len(webPath) Then Exit Function
    If Mid$(webPath, startAt, 1) <> "%" Then Exit Function
    hexPair = Mid$(webPath, startAt + 1, 2)
    If Not IsHexPair(hexPair) Then Exit Function
    EscapedByte = CLng("&H" & hexPair)
End Function

Private Function IsHexPair(ByVal pair As String) As Boolean
    Const HEX_DIGITS As String = "0123456789ABCDEFabcdef"
    IsHexPair = False
    If Len(pair) <> 2 Then Exit Function
    If InStr(1, HEX_DIGITS, Mid$(pair, 1, 1), vbBinaryCompare) = 0 Then Exit Function
    If InStr(1, HEX_DIGITS, Mid$(pair, 2, 1), vbBinaryCompare) = 0 Then Exit Function
    IsHexPair = True
End Function

' Everything after the first "/" of a web path; "" when there is
' no further segment.
Private Function AfterFirstSegment(ByVal webPath As String) As String
    Dim slashPos As Long
    slashPos = InStr(1, webPath, "/")
    If slashPos = 0 Then
        AfterFirstSegment = ""
    Else
        AfterFirstSegment = Mid$(webPath, slashPos + 1)
    End If
End Function

Private Function FirstNonBlank(ByVal firstChoice As String, ByVal secondChoice As String) As String
    If Len(Trim$(firstChoice)) > 0 Then
        FirstNonBlank = Trim$(firstChoice)
    Else
        FirstNonBlank = Trim$(secondChoice)
    End If
End Function

' ------------------------------------------------------------
' EnsureFolderPath - creates every missing segment of a folder
' path. Handles drive paths (E:\A\B\) and UNC (\\server\share\A\).
' Returns True when the full path exists on exit.
' ------------------------------------------------------------
Public Function EnsureFolderPath(ByVal folderPath As String) As Boolean

    EnsureFolderPath = False
    If Len(Trim$(folderPath)) = 0 Then Exit Function
    If Right$(folderPath, 1) <> "\" Then folderPath = folderPath & "\"

    ' ---- Determine the fixed root that must already exist ----
    Dim rootLen As Long
    If Left$(folderPath, 2) = "\\" Then
        ' UNC: root = \\server\share\
        Dim slash1 As Long, slash2 As Long
        slash1 = InStr(3, folderPath, "\")
        If slash1 = 0 Then Exit Function
        slash2 = InStr(slash1 + 1, folderPath, "\")
        If slash2 = 0 Then Exit Function
        rootLen = slash2
    Else
        ' Drive: root = X:\
        If Len(folderPath) < 3 Or Mid$(folderPath, 2, 2) <> ":\" Then Exit Function
        rootLen = 3
    End If

    If Not PathExists(Left$(folderPath, rootLen)) Then
        Debug.Print "EnsureFolderPath: root not reachable: " & Left$(folderPath, rootLen)
        Exit Function
    End If

    ' ---- Walk and create each remaining segment ----
    Dim pos As Long
    pos = rootLen
    Do
        pos = InStr(pos + 1, folderPath, "\")
        If pos = 0 Then Exit Do
        Dim partial As String
        partial = Left$(folderPath, pos)
        If Not PathExists(partial) Then
            On Error Resume Next
            MkDir partial
            On Error GoTo 0
            If Not PathExists(partial) Then
                Debug.Print "EnsureFolderPath: could not create: " & partial
                Exit Function
            End If
        End If
    Loop

    EnsureFolderPath = PathExists(folderPath)
End Function

' ------------------------------------------------------------
' PathExists - True when the path is an existing folder.
' ------------------------------------------------------------
Private Function PathExists(ByVal checkPath As String) As Boolean
    Dim attrs As Long
    On Error Resume Next
    Err.Clear
    attrs = GetAttr(checkPath)
    PathExists = (Err.Number = 0) And ((attrs And vbDirectory) = vbDirectory)
    Err.Clear
    On Error GoTo 0
End Function

' ------------------------------------------------------------
' FileExists - True when the path is an existing file (not a
' folder).
' ------------------------------------------------------------
Public Function fileExists(ByVal checkPath As String) As Boolean
    Dim attrs As Long
    On Error Resume Next
    Err.Clear
    attrs = GetAttr(checkPath)
    fileExists = (Err.Number = 0) And ((attrs And vbDirectory) = 0)
    Err.Clear
    On Error GoTo 0
End Function

' ------------------------------------------------------------
' PruneOldBackups - keeps the newest keepCount backups of this
' workbook and deletes the older ones. Nothing but files
' IsBackupFileName accepts is ever touched.
' ------------------------------------------------------------
Private Sub PruneOldBackups(ByVal folderPath As String, _
                            ByVal baseName As String, _
                            ByVal keepCount As Long)

    Dim backupFiles As Collection
    Set backupFiles = New Collection

    ' One wildcard character after ".xls" catches both extensions;
    ' IsBackupFileName then rejects every other name.
    Dim fName As String
    On Error Resume Next
    fName = Dir(folderPath & baseName & ".*.xls?")
    On Error GoTo 0

    Do While Len(fName) > 0
        If IsBackupFileName(fName, baseName) Then backupFiles.Add fName
        fName = Dir()
    Loop

    PruneOldest folderPath, backupFiles, keepCount
End Sub

' ------------------------------------------------------------
' PruneOldest - deletes the oldest backups until only keepCount
' remain. The names differ only in their timestamp and
' extension, so a text sort is a time sort.
' ------------------------------------------------------------
Private Sub PruneOldest(ByVal folderPath As String, ByVal files As Collection, _
                        ByVal keepCount As Long)

    If files.count <= keepCount Then Exit Sub

    Dim arr() As String
    ReDim arr(1 To files.count)
    Dim i As Long, j As Long
    For i = 1 To files.count
        arr(i) = files(i)
    Next i
    Dim tmpName As String
    For i = 1 To UBound(arr) - 1
        For j = i + 1 To UBound(arr)
            If StrComp(arr(j), arr(i), vbTextCompare) < 0 Then
                tmpName = arr(i): arr(i) = arr(j): arr(j) = tmpName
            End If
        Next j
    Next i

    Dim deleteCount As Long
    deleteCount = UBound(arr) - keepCount
    For i = 1 To deleteCount
        On Error Resume Next
        Err.Clear
        Kill folderPath & arr(i)
        If Err.Number <> 0 Then
            Debug.Print "PruneOldest: could not delete " & arr(i) & " - " & Err.description
            Err.Clear
        End If
        On Error GoTo 0
    Next i
End Sub

' ------------------------------------------------------------
' IsBackupFileName - strict pattern check:
'   <baseName> + "." + 8 digits + "_" + 6 digits
'   + (".xlsm" or ".xlsb")
' ------------------------------------------------------------
Private Function IsBackupFileName(ByVal fName As String, _
                                  ByVal baseName As String) As Boolean
    IsBackupFileName = False

    Dim dotPos As Long
    dotPos = InStrRev(fName, ".")
    If dotPos = 0 Then Exit Function

    Dim ext As String
    ext = LCase$(Mid$(fName, dotPos))
    If ext <> ".xlsm" And ext <> ".xlsb" Then Exit Function

    If Len(fName) <= Len(baseName) + 1 + Len(ext) Then Exit Function
    If StrComp(Left$(fName, Len(baseName) + 1), baseName & ".", vbTextCompare) <> 0 Then Exit Function

    ' The part between "<baseName>." and the extension
    Dim core As String
    core = Mid$(fName, Len(baseName) + 2, Len(fName) - Len(baseName) - 1 - Len(ext))

    If Len(core) <> STAMP_LEN Then Exit Function
    If Mid$(core, 9, 1) <> "_" Then Exit Function

    Dim k As Long
    For k = 1 To STAMP_LEN
        If k <> 9 Then
            If Mid$(core, k, 1) < "0" Or Mid$(core, k, 1) > "9" Then Exit Function
        End If
    Next k

    IsBackupFileName = True
End Function
