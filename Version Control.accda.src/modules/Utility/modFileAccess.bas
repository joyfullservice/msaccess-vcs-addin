Attribute VB_Name = "modFileAccess"
'---------------------------------------------------------------------------------------
' Module    : modFileAccess
' Author    : Adam Waller
' Date      : 12/4/2020
' Purpose   : General functions for reading and writing files, building and verifying
'           : paths, and parsing file names.
'---------------------------------------------------------------------------------------
Option Compare Database
Option Private Module
Option Explicit
'@Folder("Utility")

Private Const ModuleName As String = "modFileAccess"

Private Const GIT_CONFLICT_SCAN_MAX_BYTES As Double = 26214400  ' 25 MB
Private Const GIT_MARKER_OVERLAP As Long = 6
Private Const GIT_MARKER_OPEN As String = "<<<<<<<"
Private Const GIT_MARKER_CLOSE As String = ">>>>>>>"

Private Declare PtrSafe Function getTempPath Lib "kernel32" Alias "GetTempPathA" ( _
    ByVal nBufferLength As Long, _
    ByVal lpBuffer As String) As Long

Private Declare PtrSafe Function getTempFileName Lib "kernel32" Alias "GetTempFileNameA" ( _
    ByVal lpszPath As String, _
    ByVal lpPrefixString As String, _
    ByVal wUnique As Long, _
    ByVal lpTempFileName As String) As Long

Private Declare PtrSafe Function SHCreateDirectoryEx Lib "shell32" Alias "SHCreateDirectoryExW" ( _
    ByVal hwnd As LongPtr, _
    ByVal pszPath As LongPtr, _
    ByVal psa As Any) As Long

'---------------------------------------------------------------------------------------
' Procedure : GetTempFile
' Author    : Adapted by Adam Waller
' Date      : 1/23/2019
' Purpose   : Generate Random / Unique temporary file name. (Also creates the file)
'---------------------------------------------------------------------------------------
'
Public Function GetTempFile(Optional strPrefix As String = "VBA") As String

    Dim strPath As String * 512
    Dim strName As String * 576
    Dim lngReturn As Long

    lngReturn = getTempPath(512, strPath)
    lngReturn = getTempFileName(strPath, strPrefix, 0, strName)
    If lngReturn <> 0 Then GetTempFile = Left$(strName, InStr(strName, vbNullChar) - 1)

End Function


'---------------------------------------------------------------------------------------
' Procedure : GetTempFolder
' Author    : Adam Waller
' Date      : 9/24/2021
' Purpose   : Get a random unique folder name and create the folder.
'---------------------------------------------------------------------------------------
'
Public Function GetTempFolder(Optional strPrefix As String = "VBA") As String

    Dim strPath As String
    Dim strFile As String
    Dim strFolder As String

    ' Generate a random temporary file name, and delete the temp file
    strPath = GetTempFile(strPrefix)
    DeleteFile strPath

    ' Change path to use underscore instead of period.
    strFile = PathSep & FSO.GetFileName(strPath)
    strFolder = Replace(strFile, ".", "_")
    strPath = Replace(strPath, strFile, strFolder)

    If FSO.FolderExists(strPath) Then
        ' Oops, this folder already exists. Try again.
        GetTempFolder = GetTempFolder(strPrefix)
    Else
        ' Create folder and return path
        FSO.CreateFolder strPath
        GetTempFolder = strPath
    End If

End Function


'---------------------------------------------------------------------------------------
' Procedure : ReadFile
' Author    : Adam Waller / Indigo
' Date      : 11/4/2020
' Purpose   : Read text file.
'           : Read in UTF-8 encoding, removing a BOM if found at start of file.
'---------------------------------------------------------------------------------------
'
Public Function ReadFile(strPath As String, Optional strCharset As String = "utf-8") As String

    Dim cData As clsConcat

    Set cData = New clsConcat

    If FSO.FileExists(strPath) Then
        Perf.OperationStart "Read File"
        With New ADODB.Stream
            .Charset = strCharset
            .Open
            .LoadFromFile strPath
            ' Read chunks of text, rather than the whole thing at once for massive
            ' performance gains when reading large files.
            ' See https://docs.microsoft.com/is-is/sql/ado/reference/ado-api/readtext-method
            Do While Not .EOS
                cData.Add .ReadText(CHUNK_SIZE) ' 128K
            Loop
            .Close
        End With
        ' Return text contents of file, normalizing line endings in case a file
        ' was saved with LF-only or mixed line endings by an external tool.
        ReadFile = NormalizeLineEndings(cData.GetStr)
        Perf.OperationEnd
    End If

End Function


'---------------------------------------------------------------------------------------
' Procedure : NormalizeLineEndings
' Author    : Adam Waller
' Date      : 5/11/2026
' Purpose   : Converts any mix of LF, CR, or CRLF line endings to CRLF so that
'           : Split(..., vbCrLf) works reliably regardless of how the file was saved.
'           : This is called automatically by ReadFile so that all downstream text
'           : parsing is protected from files saved with non-Windows line endings
'           : (e.g. by an AI agent or Linux-based tool).
'---------------------------------------------------------------------------------------
'
Public Function NormalizeLineEndings(strText As String) As String
    NormalizeLineEndings = Replace(Replace(strText, vbCrLf, vbLf, , , vbBinaryCompare), vbCr, vbLf, , , vbBinaryCompare)
    NormalizeLineEndings = Replace(NormalizeLineEndings, vbLf, vbCrLf, , , vbBinaryCompare)
End Function


'---------------------------------------------------------------------------------------
' Procedure : GitConflictMarkerLine
' Author    : Adam Waller
' Date      : 8/20/2026
' Purpose   : Returns the 1-based line number of the first unresolved Git conflict
'           : marker at the start of a line, or 0 when the content is clean.
'           : Only <<<<<<< and >>>>>>> are tested; ======= appears legitimately in
'           : comment separators.
'---------------------------------------------------------------------------------------
'
Public Function GitConflictMarkerLine(strContent As String) As Long

    Dim lngPos As Long

    lngPos = FindGitConflictMarker(strContent, 1)
    If lngPos > 0 Then GitConflictMarkerLine = CountLinesBefore(strContent, lngPos)

End Function


'---------------------------------------------------------------------------------------
' Procedure : FileHasGitConflictMarkers
' Author    : Adam Waller
' Date      : 8/20/2026
' Purpose   : Returns True when a source file contains unresolved Git conflict
'           : markers at the start of a line. Logs a clear error and skips binary
'           : extensions and files larger than GIT_CONFLICT_SCAN_MAX_BYTES.
'---------------------------------------------------------------------------------------
'
Public Function FileHasGitConflictMarkers(strFile As String, strSource As String) As Boolean

    Dim lngLine As Long

    lngLine = GitConflictMarkerLineInFile(strFile, False)
    If lngLine > 0 Then
        LogGitConflictMarkerError strFile, lngLine, strSource
        FileHasGitConflictMarkers = True
    End If

End Function


'---------------------------------------------------------------------------------------
' Procedure : LogGitConflictMarkerIfPresent
' Author    : Adam Waller
' Date      : 8/20/2026
' Purpose   : After a failed import, explain cryptic Access errors when the source
'           : file actually contains Git conflict markers. Ignores the size gate.
'---------------------------------------------------------------------------------------
'
Public Sub LogGitConflictMarkerIfPresent(strFile As String, strSource As String)

    Dim lngLine As Long

    lngLine = GitConflictMarkerLineInFile(strFile, True)
    If lngLine > 0 Then LogGitConflictMarkerError strFile, lngLine, strSource

End Sub


'---------------------------------------------------------------------------------------
' Procedure : GitConflictMarkerLineInFile
' Author    : Adam Waller
' Date      : 8/20/2026
' Purpose   : Scan a file on disk for Git conflict markers without loading it
'           : through ReadFile. Uses chunked stream reads with a short overlap so
'           : markers straddling chunk boundaries are still found.
'---------------------------------------------------------------------------------------
'
Public Function GitConflictMarkerLineInFile(strFile As String, _
    Optional blnIgnoreSizeLimit As Boolean = False) As Long

    Dim dblSize As Double
    Dim strActualName As String
    Dim strExt As String
    Dim strChunk As String
    Dim strTail As String
    Dim lngMarkerPos As Long
    Dim lngLinesSoFar As Long
    Dim lngAdvance As Long

    Perf.OperationStart "Scan Conflict Markers"

    If Not FSO.FileExists(strFile) Then
        Perf.OperationEnd
        Exit Function
    End If

    strExt = LCase$(FSO.GetExtensionName(strFile))
    If IsGitConflictScanSkippedExtension(strExt) Then
        Perf.OperationEnd
        Exit Function
    End If

    If Not GetFileInfo(strFile, dblSize, strActualName) Then
        Perf.OperationEnd
        Exit Function
    End If
    If Not blnIgnoreSizeLimit Then
        If dblSize > GIT_CONFLICT_SCAN_MAX_BYTES Then
            Perf.OperationEnd
            Exit Function
        End If
    End If

    With New ADODB.Stream
        .Charset = "utf-8"
        .Open
        .LoadFromFile strFile

        strTail = vbNullString
        lngLinesSoFar = 0

        Do While Not .EOS
            strChunk = strTail & .ReadText(CHUNK_SIZE)

            lngMarkerPos = FindGitConflictMarker(strChunk, 1)
            If lngMarkerPos > 0 Then
                GitConflictMarkerLineInFile = lngLinesSoFar + CountLinesBefore(strChunk, lngMarkerPos)
                .Close
                Perf.OperationEnd
                Exit Function
            End If

            lngAdvance = Len(strChunk) - GIT_MARKER_OVERLAP
            If .EOS Then
                ' Last chunk: the running count is never read again.
            ElseIf lngAdvance > 0 Then
                lngLinesSoFar = lngLinesSoFar + CountCompleteLines(Left$(strChunk, lngAdvance))
                strTail = Right$(strChunk, GIT_MARKER_OVERLAP)
            Else
                strTail = strChunk
            End If
        Loop

        .Close
    End With

    Perf.OperationEnd

End Function


'---------------------------------------------------------------------------------------
' Procedure : FindGitConflictMarker
' Purpose   : Return the position of the next Git conflict marker at column 0.
'---------------------------------------------------------------------------------------
'
Private Function FindGitConflictMarker(strContent As String, lngStart As Long) As Long

    Dim lngOpen As Long
    Dim lngClose As Long
    Dim lngPos As Long

    Do
        lngOpen = InStr(lngStart, strContent, GIT_MARKER_OPEN, vbBinaryCompare)
        lngClose = InStr(lngStart, strContent, GIT_MARKER_CLOSE, vbBinaryCompare)

        If lngOpen = 0 And lngClose = 0 Then Exit Function

        If lngOpen > 0 And (lngClose = 0 Or lngOpen < lngClose) Then
            lngPos = lngOpen
        Else
            lngPos = lngClose
        End If

        If GitMarkerAtLineStart(strContent, lngPos) Then
            FindGitConflictMarker = lngPos
            Exit Function
        End If

        lngStart = lngPos + 1
    Loop

End Function


Private Function GitMarkerAtLineStart(strContent As String, lngPos As Long) As Boolean

    Dim strPrev As String

    If lngPos = 1 Then
        GitMarkerAtLineStart = True
    Else
        strPrev = Mid$(strContent, lngPos - 1, 1)
        GitMarkerAtLineStart = (strPrev = vbLf Or strPrev = vbCr)
    End If

End Function


Private Function CountLinesBefore(strContent As String, lngPos As Long) As Long

    Dim lngSearch As Long
    Dim lngCount As Long

    If lngPos <= 1 Then
        CountLinesBefore = 1
        Exit Function
    End If

    lngSearch = 1
    Do
        lngSearch = InStr(lngSearch, strContent, vbCrLf, vbBinaryCompare)
        If lngSearch = 0 Or lngSearch >= lngPos Then Exit Do
        lngCount = lngCount + 1
        lngSearch = lngSearch + 2
    Loop
    CountLinesBefore = lngCount + 1

End Function


Private Function CountCompleteLines(strContent As String) As Long

    Dim lngSearch As Long

    lngSearch = 1
    Do
        lngSearch = InStr(lngSearch, strContent, vbCrLf, vbBinaryCompare)
        If lngSearch = 0 Then Exit Function
        CountCompleteLines = CountCompleteLines + 1
        lngSearch = lngSearch + 2
    Loop

End Function


Private Function IsGitConflictScanSkippedExtension(strExt As String) As Boolean

    Select Case strExt
        Case "thmx", "frx", "jpg", "jpeg", "jpe", "gif", "png", "ico"
            IsGitConflictScanSkippedExtension = True
    End Select

End Function


Private Sub LogGitConflictMarkerError(strFile As String, lngLine As Long, strSource As String)

    Log.Error eelError, T("Unresolved Git conflict markers in '{0}' (line {1}). " & _
        "Resolve the conflict in this file, then merge again.", _
        var0:=FSO.GetFileName(strFile), var1:=lngLine), strSource

End Sub


'---------------------------------------------------------------------------------------
' Procedure : WriteFile
' Author    : Adam Waller
' Date      : 1/23/2019
' Purpose   : Save string variable to text file. (Building the folder path if needed)
'           : Saves in UTF-8 encoding, adding a BOM if extended or unicode content
'           : is found in the file. https://stackoverflow.com/a/53036838/4121863
'---------------------------------------------------------------------------------------
'
Public Sub WriteFile(strText As String, strPath As String, Optional strEncoding As String = "utf-8")

    Dim bteContent() As Byte
    Dim dblFileSize As Double
    Dim strActualName As String

    ' If writing an empty string, remove any existing file instead.
    If Len(strText) = 0 Then
        If FSO.FileExists(strPath) Then DeleteFile strPath
        Exit Sub
    End If

    Perf.OperationStart "Compare File"

    ' Encode content once (UTF-8 w/ BOM by default), ensuring a trailing CRLF,
    ' then capture the exact bytes that would be written to disk.
    With New ADODB.Stream
        .Type = adTypeText
        .Open
        .Charset = strEncoding
        .WriteText strText
        If Right(strText, 2) <> vbCrLf Then .WriteText vbCrLf
        .Position = 0
        .Type = adTypeBinary
        bteContent = .Read
        .Close
    End With

    VerifyPath strPath

    ' Skip / case-correct based on the existing file (single Win32 stat, no COM).
    If GetFileInfo(strPath, dblFileSize, strActualName) Then
        If StrComp(FSO.GetFileName(strPath), strActualName, vbBinaryCompare) = 0 Then
            ' Same name case: size gate, then content compare -> skip if identical.
            If dblFileSize = (UBound(bteContent) - LBound(bteContent) + 1) Then
                If GetBytesHash(bteContent) = GetFileHash(strPath) Then
                    Perf.OperationEnd
                    Exit Sub
                End If
            End If
        Else
            ' Name case differs; remove so the new file uses the correct case.
            DeleteFile strPath
        End If
    End If

    Perf.OperationEnd

    SaveByteArrayToFile bteContent, strPath, ModuleName & ".WriteFile"

End Sub


'---------------------------------------------------------------------------------------
' Procedure : WriteFileNoBom
' Author    : Adam Waller
' Date      : 11/7/2024
' Purpose   : Save a string to a text file without a BOM. (Needed for exporting *.po
'           : files for translation since editors are not expecting a UTF-8 BOM.)
'           : See: https://stackoverflow.com/a/31436631/4121863
'---------------------------------------------------------------------------------------
'
Public Sub WriteFileNoBom(strText As String, strPath As String, Optional strEncoding As String = "utf-8")

    Dim bteContent() As Byte
    Dim dblFileSize As Double
    Dim strActualName As String
    Dim stmNoBom As ADODB.Stream

    Perf.OperationStart "Compare File"

    ' Write to a UTF-8 encoded file, then capture bytes without the BOM.
    With New ADODB.Stream
        .Type = adTypeText
        .Open
        .Charset = strEncoding
        .WriteText strText
        If Right(strText, 2) <> vbCrLf Then .WriteText vbCrLf

        Set stmNoBom = New ADODB.Stream
        stmNoBom.Type = adTypeBinary
        stmNoBom.Open
        .Position = 3
        .CopyTo stmNoBom
        stmNoBom.Position = 0
        bteContent = stmNoBom.Read
        stmNoBom.Close
        .Close
    End With

    VerifyPath strPath

    If GetFileInfo(strPath, dblFileSize, strActualName) Then
        If StrComp(FSO.GetFileName(strPath), strActualName, vbBinaryCompare) = 0 Then
            If dblFileSize = (UBound(bteContent) - LBound(bteContent) + 1) Then
                If GetBytesHash(bteContent) = GetFileHash(strPath) Then
                    Perf.OperationEnd
                    Exit Sub
                End If
            End If
        Else
            DeleteFile strPath
        End If
    End If

    Perf.OperationEnd

    SaveByteArrayToFile bteContent, strPath, ModuleName & ".WriteFileNoBom"

End Sub


'---------------------------------------------------------------------------------------
' Procedure : AppendToFile
' Author    : Adam Waller
' Date      : 2/19/2026
' Purpose   : Append string to an existing text file, or create a new one if it
'           : doesn't exist. Maintains encoding consistency with WriteFile.
'---------------------------------------------------------------------------------------
'
Public Sub AppendToFile(strText As String, strPath As String, Optional strEncoding As String = "utf-8")

    Dim bteAppend() As Byte

    ' If the file doesn't exist yet, delegate to WriteFile
    If Not FSO.FileExists(strPath) Then
        WriteFile strText, strPath, strEncoding
        Exit Sub
    End If

    Perf.OperationStart "Append File"

    ' Encode the new text into a temporary stream
    With New ADODB.Stream
        .Type = adTypeText
        .Open
        .Charset = strEncoding
        .WriteText strText
        If Right(strText, 2) <> vbCrLf Then .WriteText vbCrLf

        ' Switch to binary and skip the BOM so we don't inject it mid-file
        .Position = 0
        .Type = adTypeBinary
        If LCase(strEncoding) = "utf-8" Then .Position = 3
        bteAppend = .Read
        .Close
    End With

    ' Load the existing file as binary and append the new bytes
    With New ADODB.Stream
        .Type = adTypeBinary
        .Open

        LogUnhandledErrors
        On Error Resume Next
        .LoadFromFile strPath
        .Position = .Size
        .Write bteAppend
        .SaveToFile strPath, adSaveCreateOverWrite
        If Catch(3004) Then
            Err.Clear
            Pause 1
            .SaveToFile strPath, adSaveCreateOverWrite
        End If
        CatchAny eelError, "Error appending to file: " & strPath, ModuleName & ".AppendToFile"
        .Close
    End With

    Perf.OperationEnd

End Sub


'---------------------------------------------------------------------------------------
' Procedure : GetFileBytes
' Author    : Adam Waller
' Date      : 7/31/2020
' Purpose   : Returns a byte array of the file contents.
'           : This function supports Unicode paths, unlike VBA's Open statement.
'---------------------------------------------------------------------------------------
'
Public Function GetFileBytes(strPath As String, Optional lngBytes As Long = adReadAll) As Byte()
    Perf.OperationStart "Read File Bytes"
    With New ADODB.Stream
        .Type = adTypeBinary
        .Open
        .LoadFromFile strPath
        GetFileBytes = .Read(lngBytes)
        .Close
    End With
    Perf.OperationEnd
End Function


'---------------------------------------------------------------------------------------
' Procedure : WriteBinaryFile
' Author    : Adam Waller
' Date      : 7/9/2021
' Purpose   : Writes the file bytes to a file (with Unicode path support)
'---------------------------------------------------------------------------------------
'
Public Function WriteBinaryFile(strPath As String, bteArray() As Byte)

    Dim dblFileSize As Double
    Dim strActualName As String

    Perf.OperationStart "Compare File"

    VerifyPath strPath

    If GetFileInfo(strPath, dblFileSize, strActualName) Then
        If StrComp(FSO.GetFileName(strPath), strActualName, vbBinaryCompare) = 0 Then
            If dblFileSize = (UBound(bteArray) - LBound(bteArray) + 1) Then
                If GetBytesHash(bteArray) = GetFileHash(strPath) Then
                    Perf.OperationEnd
                    Exit Function
                End If
            End If
        Else
            DeleteFile strPath
        End If
    End If

    Perf.OperationEnd

    SaveByteArrayToFile bteArray, strPath, ModuleName & ".WriteBinaryFile"

End Function


'---------------------------------------------------------------------------------------
' Procedure : SaveByteArrayToFile
' Author    : Adam Waller
' Date      : 7/24/2026
' Purpose   : Write a byte array to disk with performance timing and locked-file retry.
'---------------------------------------------------------------------------------------
'
Private Sub SaveByteArrayToFile(bteContent() As Byte, strPath As String, strCallingFunction As String)

    Perf.OperationStart "Write File"
    With New ADODB.Stream
        .Type = adTypeBinary
        .Open
        .Write bteContent
        LogUnhandledErrors
        On Error Resume Next
        .SaveToFile strPath, adSaveCreateOverWrite
        If Catch(3004) Then
            ' File is locked. Try again after 1 second, just in case something
            ' like Google Drive momentarily locked the file.
            Err.Clear
            Pause 1
            .SaveToFile strPath, adSaveCreateOverWrite
        End If
        CatchAny eelError, "Error writing file: " & strPath, strCallingFunction
        .Close
    End With
    Perf.OperationEnd

End Sub


'---------------------------------------------------------------------------------------
' Procedure : DeleteFile
' Author    : Adam Waller
' Date      : 11/5/2020
' Purpose   : Wrapper to delete file while monitoring performance. Deleting a file
'           : that does not exist is treated as a no-op rather than an error, so
'           : callers do not need to guard with their own existence check.
'           : Accepts a wildcard pattern (such as "C:\Folder\*.json") in addition
'           : to a specific file path.
'---------------------------------------------------------------------------------------
'
Public Sub DeleteFile(strFile As String, Optional blnForce As Boolean = True)

    ' FSO.FileExists cannot evaluate a wildcard, so patterns use an API scan instead.
    If InStr(strFile, "*") > 0 Or InStr(strFile, "?") > 0 Then
        If Not FilePatternExists(FSO.GetParentFolderName(strFile), _
            FSO.GetFileName(strFile)) Then Exit Sub
    ElseIf Not FSO.FileExists(strFile) Then
        Exit Sub
    End If

    Perf.OperationStart "Delete File"
    FSO.DeleteFile strFile, blnForce
    Perf.OperationEnd

End Sub


'---------------------------------------------------------------------------------------
' Procedure : MoveFileIfExists
' Author    : Adam Waller
' Date      : 9/10/2022
' Purpose   : Moves a file to a specified destination folder, creating the destination
'           : folder if it does not exist.
'---------------------------------------------------------------------------------------
'
Public Sub MoveFileIfExists(strFilePath As String, strToFolder As String)
    Dim strNewPath As String
    If FSO.FileExists(strFilePath) Then
        Perf.OperationStart "Move File"
        VerifyPath strToFolder
        strNewPath = StripSlash(strToFolder) & PathSep & FSO.GetFileName(strFilePath)
        If FSO.FileExists(strNewPath) Then DeleteFile strNewPath
        FSO.MoveFile strFilePath, strNewPath
        Perf.OperationEnd
    End If
End Sub


'---------------------------------------------------------------------------------------
' Procedure : MoveFolderIfExists
' Author    : Adam Waller
' Date      : 9/10/2022
' Purpose   : Move a folder to a new location, replacing any existing folder.
'---------------------------------------------------------------------------------------
'
Public Sub MoveFolderIfExists(strFolderPath As String, strToParentFolder As String)
    Dim strNewPath As String
    If FSO.FolderExists(strFolderPath) Then
        Perf.OperationStart "Move Folder"
        VerifyPath strToParentFolder
        strNewPath = StripSlash(strToParentFolder) & PathSep & FSO.GetFolder(strFolderPath).Name
        If FSO.FolderExists(strNewPath) Then FSO.DeleteFolder strNewPath, True
        FSO.MoveFolder strFolderPath, strNewPath
        Perf.OperationEnd
    End If
End Sub


'---------------------------------------------------------------------------------------
' Procedure : clearfilesbyextension
' Author    : Adam Waller
' Date      : 1/25/2019
' Purpose   : Erase all *.`ext` files in `Path`.
'---------------------------------------------------------------------------------------
'
Public Sub ClearFilesByExtension(ByVal strFolder As String, strExt As String)
    Perf.OperationStart "Clear Files by Ext"
    DeleteFile FSO.BuildPath(StripSlash(strFolder), "*." & strExt)
    Perf.OperationEnd
End Sub


' ----------------------------------------------------------------
' Procedure : VerifyPath (Renamed from EnsurePathExists)
' Date      : 8/15/2022, 10/24/2024, 3/25/2025
' Author    : Mike Wolfe, hecon5, Adam Waller
' Source    : https://nolongerset.com/ensurepathexists/
' Purpose   : Unicode-safe method to ensure a folder exists and
'           : create the folder (and all subfolders) if it does not.
'           : Added in additional error handling and logging.
' ----------------------------------------------------------------
Public Function VerifyPath(PathToCheck As String, _
                         Optional EnableLongPath As Boolean = True, _
                         Optional ExpandEnvironmentVariablesInPath As Boolean = True) As Boolean

    Const FunctionName As String = ModuleName & ".VerifyPath"

    Const ERROR_SUCCESS As Long = &H0
    Const ERROR_ACCESS_DENIED As Long = &H5         'Could not create directory; access denied.
    Const ERROR_BAD_PATHNAME As Long = &HA1         'The pszPath parameter was set to a relative path.
    Const ERROR_FILENAME_EXCED_RANGE As Long = &HCE 'The path pointed to by pszPath is too long.
    Const ERROR_FILE_EXISTS As Long = &H50          'The directory exists.
    Const ERROR_ALREADY_EXISTS As Long = &HB7       'The directory exists.
    Const ERROR_CANCELLED As Long = &H4C7           'The user canceled the operation.
    Const ERROR_INVALID_NAME As Long = &H7B         'Unicode path passed when SHCreateDirectoryEx passes PathToCheck as string.

    Const LONG_PATH_PREFIX As String = "\\?\"
    Const LONG_PATH_UNC_PREFIX As String = "\\?\UNC\"

    Dim lngReturnCode As Long
    Dim strFolder As String

    LogUnhandledErrors FunctionName
    On Error Resume Next

    Perf.OperationStart "Verify Path"

    If PathToCheck = vbNullString Then GoTo Exit_Here

    If ExpandEnvironmentVariablesInPath Then
        PathToCheck = ExpandEnvironmentVariables(PathToCheck)
    End If

    If Right$(PathToCheck, 1) = PathSep Then
        ' Folder name. (Folder names can contain periods)
        strFolder = Left$(PathToCheck, Len(PathToCheck) - 1)
    Else
        ' File name
        strFolder = FSO.GetParentFolderName(PathToCheck)
    End If

    ' Because enabling long paths disables automatic folder expansion (i.e. "\..\") we don't want to use this
    ' unless we are actually dealing with a path that exceeds the normal MAX_PATH limit. See issue #612
    If EnableLongPath And Len(strFolder) > 260 And Not StartsWith(strFolder, ".") Then  ' Can't use relative paths for LongPaths.
        If Not LongPathsEnabled() Then
            ' The "\\?\" prefix only works when Windows long-path support is turned on
            ' at the OS level. Without it, SHCreateDirectoryEx returns
            ' ERROR_FILENAME_EXCED_RANGE regardless of how the path is formatted. Bail
            ' out with an actionable error instead of issuing a doomed API call.
            Log.Error eelError, _
                "Path exceeds MAX_PATH (260) but long-path support is not enabled. " & _
                "Set HKLM\SYSTEM\CurrentControlSet\Control\FileSystem\LongPathsEnabled " & _
                "= 1 (DWORD) and sign out to apply. Path: " & PathToCheck, FunctionName
            GoTo Exit_Here
        End If
        If StartsWith(strFolder, "\\") Then
            ' Use UNC style long path prefix
            lngReturnCode = SHCreateDirectoryEx(ByVal 0&, StrPtr(LONG_PATH_UNC_PREFIX & Mid(strFolder, 3)), ByVal 0&)
        Else
            ' Standard drive letter prefix
            lngReturnCode = SHCreateDirectoryEx(ByVal 0&, StrPtr(LONG_PATH_PREFIX & strFolder), ByVal 0&)
        End If
    Else
        ' Call API without long path prefix
        lngReturnCode = SHCreateDirectoryEx(ByVal 0&, StrPtr(strFolder), ByVal 0&)
    End If

    ' Check return code from API call
    Select Case lngReturnCode
        Case ERROR_SUCCESS, _
             ERROR_FILE_EXISTS, _
             ERROR_ALREADY_EXISTS
            VerifyPath = True
        Case ERROR_ACCESS_DENIED: Log.Error eelError, "Could not create path: Access denied. Path: " & PathToCheck
        Case ERROR_BAD_PATHNAME: Log.Error eelError, "Cannot use relative path. Path: " & PathToCheck, FunctionName
        Case ERROR_FILENAME_EXCED_RANGE: Log.Error eelError, "Path too long. Path: " & PathToCheck, FunctionName
        Case ERROR_CANCELLED: Log.Error eelError, "User cancelled CreateDirectory operation. Path: " & PathToCheck, FunctionName
        Case ERROR_INVALID_NAME: Log.Error eelError, "Invalid path name. Path: " & PathToCheck, FunctionName
        Case Else: Log.Error eelError, "Unexpected error verifying path. Return Code: " & CStr(lngReturnCode) & vbNewLine & vbNewLine & "Path: " & PathToCheck, FunctionName
    End Select

Exit_Here:
    CatchAny eelError, "Unexpected Error verifying path: " & vbNewLine & vbNewLine & PathToCheck, FunctionName
    Perf.OperationEnd

End Function


'---------------------------------------------------------------------------------------
' Procedure : ProgramFilesFolder
' Author    : Adam Waller
' Date      : 5/15/2015
' Purpose   : Returns the program files folder on the OS. (32 or 64 bit)
'---------------------------------------------------------------------------------------
'
Public Function ProgramFilesFolder() As String
    Dim strFolder As String
    strFolder = Environ$("PROGRAMFILES")
    ' Should always work, but just in case!
    If strFolder = vbNullString Then strFolder = "C:\Program Files (x86)"
    ProgramFilesFolder = strFolder & PathSep
End Function


'---------------------------------------------------------------------------------------
' Procedure : GetFilePathsInFolder
' Author    : Adam Waller
' Date      : 4/23/2020
' Purpose   : Returns a dictionary keyed by the full paths of files in a folder whose
'           : name matches any of the supplied wildcard patterns. One or more patterns
'           : may be passed (e.g. "*.macro", "*.bas"); with no pattern, all files are
'           : returned. Multiple patterns are matched in a single folder scan, so
'           : multi-format component types do not pay for one full scan per extension.
'---------------------------------------------------------------------------------------
'
Public Function GetFilePathsInFolder(strFolder As String, ParamArray varPatterns()) As Dictionary
    ' A ParamArray cannot be forwarded directly to another procedure; copy it to a
    ' plain Variant array first (avoids the "Invalid ParamArray use" compile error).
    Dim varArgs As Variant
    varArgs = varPatterns
    Perf.OperationStart "Get File List"
    Set GetFilePathsInFolder = GetMatchingFilePaths(strFolder, NormalizePatterns(varArgs), False)
    Perf.OperationEnd
End Function


'---------------------------------------------------------------------------------------
' Procedure : GetFilePathsInFolderRecursive
' Author    : Adam Waller
' Date      : 3/10/2026
' Purpose   : Returns a dictionary of full file paths matching any of the supplied
'           : patterns in the specified folder and all subfolders. Used for @Folder
'           : annotation support where source files may be organized into subfolders.
'           : Accepts one or more wildcard patterns (matched in a single scan per folder).
'---------------------------------------------------------------------------------------
'
Public Function GetFilePathsInFolderRecursive(strFolder As String, ParamArray varPatterns()) As Dictionary
    ' A ParamArray cannot be forwarded directly to another procedure; copy it to a
    ' plain Variant array first (avoids the "Invalid ParamArray use" compile error).
    Dim varArgs As Variant
    varArgs = varPatterns
    Perf.OperationStart "Get File List Recursive"
    Set GetFilePathsInFolderRecursive = GetMatchingFilePaths(strFolder, NormalizePatterns(varArgs), True)
    Perf.OperationEnd
End Function


'---------------------------------------------------------------------------------------
' Procedure : GetMatchingFilePaths
' Author    : Adam Waller
' Date      : 6/9/2026
' Purpose   : Core enumeration shared by GetFilePathsInFolder(Recursive). Performs a
'           : single Win32 ScanFolderContents pass and returns a dictionary of full file
'           : paths whose file name matches ANY of the supplied patterns. When
'           : blnRecursive is True, subfolders from the same pass are walked depth-first.
'           : Matching uses VBA Like (not the Win32 mask) to preserve exact pattern
'           : semantics and avoid 8.3 short-name false positives. Accepting multiple
'           : patterns lets multi-format component types (e.g. forms = .form + .bas)
'           : enumerate a folder once instead of one full scan per extension.
'           : varPatterns must be a non-empty array of pattern strings (callers route
'           : through NormalizePatterns to guarantee this).
'---------------------------------------------------------------------------------------
'
Private Function GetMatchingFilePaths(strFolder As String, varPatterns As Variant, blnRecursive As Boolean) As Dictionary

    Dim colFiles As Collection
    Dim colSubFolders As Collection
    Dim varFile As Variant
    Dim varSubFolder As Variant
    Dim varPattern As Variant
    Dim strFile As String
    Dim strName As String
    Dim dSubResults As Dictionary
    Dim varKey As Variant

    Set GetMatchingFilePaths = New Dictionary
    Set colFiles = New Collection
    Set colSubFolders = New Collection

    ' Single Win32 pass returns this folder's files and subfolders without COM overhead.
    ScanFolderContents StripSlash(strFolder), colFiles, colSubFolders

    ' Add files whose name matches any supplied pattern.
    For Each varFile In colFiles
        strFile = varFile
        strName = Mid$(strFile, InStrRev(strFile, PathSep) + 1)
        For Each varPattern In varPatterns
            If strName Like varPattern Then
                GetMatchingFilePaths.Add strFile, vbNullString
                Exit For
            End If
        Next varPattern
    Next varFile

    ' Recurse into subfolders when requested.
    If blnRecursive Then
        For Each varSubFolder In colSubFolders
            Set dSubResults = GetMatchingFilePaths(CStr(varSubFolder), varPatterns, True)
            For Each varKey In dSubResults.Keys
                GetMatchingFilePaths.Add varKey, vbNullString
            Next varKey
        Next varSubFolder
    End If

End Function


'---------------------------------------------------------------------------------------
' Procedure : NormalizePatterns
' Author    : Adam Waller
' Date      : 6/9/2026
' Purpose   : Return a usable array of file-name patterns from a ParamArray. An empty
'           : ParamArray (caller supplied no pattern) defaults to "*.*", preserving the
'           : previous Optional-parameter default so existing single-pattern and
'           : no-pattern callers continue to work unchanged.
'---------------------------------------------------------------------------------------
'
Private Function NormalizePatterns(varPatterns As Variant) As Variant
    If Not IsArray(varPatterns) Then
        NormalizePatterns = Array("*.*")
    ElseIf UBound(varPatterns) < LBound(varPatterns) Then
        NormalizePatterns = Array("*.*")
    Else
        NormalizePatterns = varPatterns
    End If
End Function


'---------------------------------------------------------------------------------------
' Procedure : GetSubfolderPaths
' Author    : Adam Waller
' Date      : 7/30/2020
' Purpose   : Return a collection of subfolders inside a folder.
'---------------------------------------------------------------------------------------
'
Public Function GetSubfolderPaths(strPath As String) As Dictionary

    Dim strBase As String
    Dim oFolder As Scripting.Folder

    Set GetSubfolderPaths = New Dictionary

    strBase = StripSlash(strPath)
    If FSO.FolderExists(strBase) Then
        For Each oFolder In FSO.GetFolder(strBase).SubFolders
            GetSubfolderPaths.Add oFolder.Path, vbNullString
        Next oFolder
    End If

End Function


'---------------------------------------------------------------------------------------
' Procedure : RegRead
' Author    : Adam Waller
' Date      : 2/10/2025
' Purpose   : Simple wrapper to read a registry value.
'---------------------------------------------------------------------------------------
'
Public Function RegRead(strPath As String) As String
    LogUnhandledErrors
    On Error Resume Next
    With New IWshRuntimeLibrary.WshShell
        RegRead = .RegRead(strPath)
    End With
    If Err Then Err.Clear
End Function


'---------------------------------------------------------------------------------------
' Procedure : LongPathsEnabled
' Author    : Adam Waller
' Date      : 5/4/2026
' Purpose   : Returns True when the OS-level long-path support switch is set, i.e.
'           : HKLM\SYSTEM\CurrentControlSet\Control\FileSystem\LongPathsEnabled = 1.
'           : This is the user-controlled toggle (Group Policy or registry edit) that
'           : permits Win32 APIs and shell APIs to accept paths longer than MAX_PATH.
'           : When False, attempts to create or address paths > 260 chars typically
'           : fail with ERROR_FILENAME_EXCED_RANGE (206) -- regardless of any "\\?\"
'           : prefix the caller adds. Test code and any future opt-in long-path
'           : behaviour should gate on this. Note: the calling process also needs a
'           : long-path-aware application manifest for some APIs to honour this flag;
'           : recent Office (16.0+) ships such a manifest, so for our purposes the
'           : registry value is the practical gate.
'           :
'           : The result is cached for the life of the VBA project: changes to this
'           : registry value require a logoff (and Access restart) to take effect, so
'           : re-reading it on every VerifyPath call would just be wasted work.
'---------------------------------------------------------------------------------------
'
Public Function LongPathsEnabled() As Boolean
    Const REG_LONG_PATHS As String = _
        "HKLM\SYSTEM\CurrentControlSet\Control\FileSystem\LongPathsEnabled"
    Static blnLoaded As Boolean
    Static blnEnabled As Boolean
    If Not blnLoaded Then
        blnEnabled = (RegRead(REG_LONG_PATHS) = "1")
        blnLoaded = True
    End If
    LongPathsEnabled = blnEnabled
End Function


'---------------------------------------------------------------------------------------
' Procedure : ReadJsonFile
' Author    : Adam Waller
' Date      : 5/5/2020
' Purpose   : Reads a Json file into a dictionary object
'---------------------------------------------------------------------------------------
'
Public Function ReadJsonFile(strPath As String) As Dictionary

    Dim strText As String
    Dim lngLine As Long

    strText = ReadFile(strPath)

    lngLine = GitConflictMarkerLine(strText)
    If lngLine > 0 Then
        LogGitConflictMarkerError strPath, lngLine, ModuleName & ".ReadJsonFile"
        Exit Function
    End If

    ' If it looks like json content, then parse into a dictionary object.
    If Left$(strText, 1) = "{" Then
        Set ReadJsonFile = ParseJson(strText)
    End If

End Function


'---------------------------------------------------------------------------------------
' Procedure : BuildPath2
' Author    : Adam Waller
' Date      : 3/3/2021
' Purpose   : Like FSO.BuildPath, but with unlimited arguments)
'---------------------------------------------------------------------------------------
'
Public Function BuildPath2(ParamArray Segments())
    Dim lngPart As Long
    Dim strSegment As String
    Dim blnPreserveUnc As Boolean

    With New clsConcat
        For lngPart = LBound(Segments) To UBound(Segments)
            strSegment = Segments(lngPart)
            ' Preserve a leading "\\" UNC prefix on the first segment so a network
            ' path like "\\server\share\..." is not collapsed to "server\share\...".
            blnPreserveUnc = (lngPart = LBound(Segments)) _
                And (Left$(strSegment, 2) = PathSep & PathSep)
            Do
                ' Remove leading & trailing slashes that may be included in the segment
                If Not blnPreserveUnc And Left$(strSegment, 1) = PathSep Then
                    If Right$(strSegment, 1) = PathSep Then
                        strSegment = Mid$(strSegment, 2, Len(strSegment) - 2)
                    Else
                        strSegment = Mid$(strSegment, 2)
                    End If
                ElseIf Right$(strSegment, 1) = PathSep Then
                    strSegment = Left$(strSegment, Len(strSegment) - 1)
                Else
                    Exit Do
                End If
            Loop
            .Add CStr(strSegment)
            If lngPart < UBound(Segments) Then
                .Add PathSep
            End If
        Next lngPart
    BuildPath2 = .GetStr
    End With
End Function


'---------------------------------------------------------------------------------------
' Procedure : GetRelativePath
' Author    : Adam Waller
' Date      : 5/11/2020
' Purpose   : Returns a path relative to a specified folder. If folder path is omitted,
'           : the current database's path is assumed.
'           : If a relative path is not possible, it returns the original full path.
'---------------------------------------------------------------------------------------
'
Public Function GetRelativePath(strPath As String, Optional strFolder As String = vbNullString) As String

    Dim strUncPath As String
    Dim strUncTest As String
    Dim strRelative As String

    ' Check for matching parent folder as relative to the project path.
    If Len(strFolder) = 0 Then
        strFolder = GetUncPath(CurrentProject.Path) & PathSep
    End If

    ' Default to original path if no relative path could be resolved.
    strRelative = strPath

    ' Compare strPath to the current project path
    If InStr(1, strPath, strFolder, vbTextCompare) = 1 Then
        ' In export folder or subfolder. Simple replacement
        strRelative = "rel:" & Mid$(strPath, Len(strFolder) + 1)
    Else
        ' Make sure we have a path, not just a file name.
        If InStr(1, strRelative, PathSep) > 0 Then
            ' Check UNC path for network drives
            strUncPath = GetUncPath(strPath)
            If StrComp(strUncPath, strPath, vbTextCompare) <> 0 Then
                ' We are dealing with a network drive
                strUncTest = GetRelativePath(strUncPath)
                If StrComp(strUncPath, strUncTest, vbTextCompare) <> 0 Then
                    ' Resolved to relative UNC path
                    strRelative = strUncTest
                End If
            End If
        End If
    End If

    ' Return relative (or original) path
    GetRelativePath = strRelative

End Function


'---------------------------------------------------------------------------------------
' Procedure : GetPathFromRelative
' Author    : Adam Waller
' Date      : 5/11/2020
' Purpose   : Expands a relative path out to the full path.
'---------------------------------------------------------------------------------------
'
Public Function GetPathFromRelative(strPath As String, Optional strFolder As String = vbNullString) As String
    If Len(strFolder) = 0 Then
        strFolder = CurrentProject.Path
    End If
    If IsRelativePath(strPath) Then
        GetPathFromRelative = FSO.BuildPath(strFolder, Mid$(strPath, 5))
    Else
        ' No relative path used.
        GetPathFromRelative = strPath
    End If
End Function


'---------------------------------------------------------------------------------------
' Procedure : IsRelativePath
' Author    : Adam Waller
' Date      : 10/29/2021
' Purpose   : Returns true if the specified path is stored as relative.
'---------------------------------------------------------------------------------------
'
Public Function IsRelativePath(strPath As String) As Boolean
    IsRelativePath = (Left$(strPath, 4) = "rel:")
End Function


'---------------------------------------------------------------------------------------
' Procedure : GetUncPath
' Author    : Adam Waller, hecon5
' Date      : 7/14/2020, 2022 Sept 27
' Purpose   : Returns the UNC path for a network location (if applicable)
'---------------------------------------------------------------------------------------
'
Public Function GetUncPath(ByRef PathIn As String)

    Const FunctionName As String = ModuleName & ".GetUncPath"
    Dim DriveLetter As String
    Dim UNCPath As String

    LogUnhandledErrors FunctionName
    On Error Resume Next

    Perf.OperationStart FunctionName
    UNCPath = ExpandEnvironmentVariables(PathIn)

Retry:
    DriveLetter = FSO.GetDriveName(UNCPath)
    If Catch(68) Then GoTo HandleDriveLoss
    CatchAny eelError, "Issue getting drive paths.", FunctionName
    If Len(DriveLetter) = 0 Then
        GetUncPath = UNCPath
        GoTo Exit_Here
    End If
    With FSO.GetDrive(DriveLetter)
        If Catch(68) Then GoTo HandleDriveLoss
        If .DriveType = Remote Then
            If .IsReady Then
                UNCPath = Replace(UNCPath, DriveLetter, .ShareName, , 1, vbTextCompare)
            Else
                GoTo HandleDriveLoss
            End If
        End If
    End With
    GetUncPath = UNCPath

Exit_Here:
    Perf.OperationEnd
    CatchAny eelError, "Issue getting drive paths.", FunctionName
    Exit Function

HandleDriveLoss:
    ' This was borrowed from our applicaion, which has more error handling, so we're doing this in two steps now.
    Log.Error eelError, "Your drive isn't ready! Reconnect " & DriveLetter & " to continue." _
                        , FunctionName

    Select Case MsgBox2(T("Click [Retry] AFTER reconnecting drive {0} to continue.", var0:=DriveLetter) _
                        , T("This usually just means you need to simply open the drive in File Explorer.") _
                        , T("Click Cancel to stop operation.") _
                        , vbRetryCancel + vbDefaultButton1 + vbExclamation _
                        , T("Drive not ready."), vbCancel)

        Case vbRetry
            GoTo Retry

        Case Else
            ' Log error, quit operation.
            GoTo Exit_Here
    End Select

End Function


'---------------------------------------------------------------------------------------
' Procedure : GetLastModifiedDate
' Author    : Adam Waller
' Date      : 7/30/2020
' Purpose   : Get the last modified date on a folder or file with Unicode support.
'           : Returns 0 (blank date) if the file is not found.
'---------------------------------------------------------------------------------------
'
Public Function GetLastModifiedDate(strPath As String) As Date

    Dim oFile As Scripting.File
    Dim oFolder As Scripting.Folder

    Perf.OperationStart "Get Modified Date"
    If FSO.FileExists(strPath) Then
        Set oFile = FSO.GetFile(strPath)
        GetLastModifiedDate = oFile.DateLastModified
    ElseIf FSO.FolderExists(strPath) Then
        Set oFolder = FSO.GetFolder(strPath)
        GetLastModifiedDate = oFolder.DateLastModified
    End If
    Perf.OperationEnd

End Function


'---------------------------------------------------------------------------------------
' Procedure : StripSlash
' Author    : Adam Waller
' Date      : 1/25/2019
' Purpose   : Strip the trailing slash (or other path separator)
'---------------------------------------------------------------------------------------
'
Public Function StripSlash(strText As String) As String
    If Right$(strText, 1) = PathSep Then
        StripSlash = Left$(strText, Len(strText) - 1)
    Else
        StripSlash = strText
    End If
End Function


'---------------------------------------------------------------------------------------
' Procedure : AddSlash
' Author    : Adam Waller
' Date      : 7/28/2023
' Purpose   : Ensure that the string or path ends with a slash (or path separator)
'---------------------------------------------------------------------------------------
'
Public Function AddSlash(strText As String) As String
    If Right$(strText, 1) = PathSep Then
        AddSlash = strText
    Else
        AddSlash = strText & PathSep
    End If
End Function


'---------------------------------------------------------------------------------------
' Procedure : PathSep
' Author    : Adam Waller
' Date      : 3/3/2021
' Purpose   : Return the current path separator, based on language settings.
'           : Caches value to avoid extra calls to FSO object.
'---------------------------------------------------------------------------------------
'
Public Function PathSep() As String
    Static strSeparator As String
    If strSeparator = vbNullString Then strSeparator = Mid$(FSO.BuildPath("a", "b"), 2, 1)
    PathSep = strSeparator
End Function
