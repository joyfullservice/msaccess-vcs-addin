Attribute VB_Name = "modFileWinAPI"
'---------------------------------------------------------------------------------------
' Module    : modFileWinAPI
' Author    : Adam Waller
' Date      : 7/25/2023
' Purpose   : Functions for extremely fast file system scan utilizing the Windows API.
'           : Other functions to accurately return/set file modified dates with dates
'           : that correctly convert for time zone/daylight savings time for historical
'           : files in other years.
'---------------------------------------------------------------------------------------
Option Compare Database
Option Private Module
Option Explicit
'@Folder("Utility")


Private Declare PtrSafe Function FindFirstFileW Lib "kernel32" (ByVal lpFileName As LongPtr, ByVal lpFindFileData As LongPtr) As LongPtr
Private Declare PtrSafe Function FindNextFileW Lib "kernel32" (ByVal hFindFile As LongPtr, ByVal lpFindFileData As LongPtr) As LongPtr
Private Declare PtrSafe Function FindClose Lib "kernel32" (ByVal hFindFile As LongPtr) As Long
Private Declare PtrSafe Function FileTimeToLocalFileTime Lib "kernel32" (lpFileTime As FILETIME, lpLocalFileTime As FILETIME) As LongPtr
Private Declare PtrSafe Sub GetSystemTime Lib "kernel32" (lpSystemTime As SYSTEMTIME)
Private Declare PtrSafe Sub GetLocalTime Lib "kernel32" (lpSystemTime As SYSTEMTIME)

' Used to relaunch Access as an administrator to install the addin.
Private Declare PtrSafe Function ShellExecute Lib "shell32.dll" Alias "ShellExecuteA" ( _
    ByVal hwnd As LongPtr, _
    ByVal lpOperation As String, _
    ByVal lpFile As String, _
    ByVal lpParameters As String, _
    ByVal lpDirectory As String, _
    ByVal nShowCmd As Long) As LongPtr

' Check file access
Private Declare PtrSafe Function CreateFileW Lib "kernel32" ( _
    ByVal lpFileName As LongPtr, _
    ByVal dwDesiredAccess As Long, _
    ByVal dwShareMode As Long, _
    ByVal lpSecurityAttributes As LongPtr, _
    ByVal dwCreationDisposition As Long, _
    ByVal dwFlagsAndAttributes As Long, _
    ByVal hTemplateFile As LongPtr) As LongPtr

' Convert a long path to its 8.3 short form (used to obtain a space-free path)
Private Declare PtrSafe Function GetShortPathNameW Lib "kernel32" ( _
    ByVal lpszLongPath As LongPtr, _
    ByVal lpszShortPath As LongPtr, _
    ByVal cchBuffer As Long) As Long

' Time zone conversions
Private Declare PtrSafe Function GetTimeZoneInformation Lib "kernel32" (lpTimeZoneInformation As TIME_ZONE_INFORMATION) As Long
Private Declare PtrSafe Function FileTimeToSystemTime Lib "kernel32" (lpFileTime As FILETIME, lpSystemTime As SYSTEMTIME) As Long
Private Declare PtrSafe Function SystemTimeToFileTime Lib "kernel32" (lpSystemTime As SYSTEMTIME, lpFileTime As FILETIME) As Long
Private Declare PtrSafe Function TzSpecificLocalTimeToSystemTime Lib "kernel32" (lpTimeZoneInformation As TIME_ZONE_INFORMATION, lpLocalTime As SYSTEMTIME, lpUniversalTime As SYSTEMTIME) As LongPtr
Private Declare PtrSafe Function SystemTimeToTzSpecificLocalTime Lib "kernel32" (lpTimeZoneInformation As TIME_ZONE_INFORMATION, lpUniversalTime As SYSTEMTIME, lpLocalTime As SYSTEMTIME) As LongPtr

' Set file time
Private Declare PtrSafe Function GetFileTime Lib "kernel32" (ByVal hFile As LongPtr, lpCreationTime As FILETIME, lpLastAccessTime As FILETIME, lpLastWriteTime As FILETIME) As Long
Private Declare PtrSafe Function SetFileTime Lib "kernel32" (ByVal hFile As LongPtr, lpCreationTime As FILETIME, lpLastAccessTime As FILETIME, lpLastWriteTime As FILETIME) As Long
Declare PtrSafe Function CloseHandle Lib "kernel32" (ByVal hObject As LongPtr) As Long

'lpSecurityAttributes As SECURITY_ATTRIBUTES,
Private Declare PtrSafe Function CreateFile Lib "kernel32" Alias "CreateFileA" ( _
    ByVal lpFileName As String, _
    ByVal dwDesiredAccess As Long, _
    ByVal dwShareMode As Long, _
    lpSecurityAttributes As Any, _
    ByVal dwCreationDisposition As Long, _
    ByVal dwFlagsAndAttributes As Long, _
    ByVal hTemplateFile As LongPtr) As LongPtr

' Constants for CreateFile (used when changing modified date)
Private Const OPEN_EXISTING = &H3
Private Const FILE_SHARE_READ = &H1
Private Const FILE_SHARE_WRITE = &H2
Private Const CREATE_ALWAYS = &H2
Private Const OPEN_ALWAYS = &H4
Private Const INVALID_HANDLE_VALUE = -1
Private Const ERROR_ALREADY_EXISTS = &HB7
Private Const GENERIC_ALL = &H10000000
Private Const GENERIC_EXECUTE = &H20000000
Private Const GENERIC_READ = &H80000000
Private Const GENERIC_WRITE = &H40000000

' Other constants
Private Const MAX_PATH  As Long = 260
Private Const ALTERNATE As Long = 14
Private Const FILE_ATTRIBUTE_DIRECTORY As Long = 16 '0x10

Private Type FILETIME
    dwLowDateTime  As Long
    dwHighDateTime As Long
End Type

Private Type SECURITY_ATTRIBUTES
    nLength As Long
    lpSecurityDescriptor As LongPtr
    bInheritHandle As Long
End Type

Private Type SYSTEMTIME
    wYear As Integer
    wMonth As Integer
    wDayOfWeek As Integer
    wDay As Integer
    wHour As Integer
    wMinute As Integer
    wSecond As Integer
    wMilliseconds As Integer
End Type

Private Type TIME_ZONE_INFORMATION
    Bias As Long
    StandardName(0 To 31) As Integer
    StandardDate As SYSTEMTIME
    StandardBias As Long
    DaylightName(0 To 31) As Integer
    DaylightDate As SYSTEMTIME
    DaylightBias As Long
End Type

Private Enum TIME_ZONE
    TIME_ZONE_ID_INVALID = 0
    TIME_ZONE_STANDARD = 1
    TIME_ZONE_DAYLIGHT = 2
End Enum

' Can be used with either W or A functions
' Pass VarPtr(wfd) to W or simply wfd to A
Private Type WIN32_FIND_DATA
    dwFileAttributes As Long
    ftCreationTime   As FILETIME
    ftLastAccessTime As FILETIME
    ftLastWriteTime  As FILETIME
    nFileSizeHigh    As Long
    nFileSizeLow     As Long
    dwReserved0      As Long
    dwReserved1      As Long
    cFileName        As String * MAX_PATH
    cAlternate       As String * ALTERNATE
End Type


'---------------------------------------------------------------------------------------
' Procedure : GetShortPath
' Author    : Adam Waller
' Date      : 7/7/2026
' Purpose   : Return the 8.3 short form of an existing path (no spaces). Falls back to
'           : the original path if the volume has 8.3 name creation disabled or the
'           : path does not exist. The path must exist for a short name to be produced.
'---------------------------------------------------------------------------------------
'
Public Function GetShortPath(strPath As String) As String

    Dim strBuffer As String
    Dim lngLen As Long

    GetShortPath = strPath
    If Len(strPath) = 0 Then Exit Function

    strBuffer = String$(1024, vbNullChar)
    lngLen = GetShortPathNameW(StrPtr(strPath), StrPtr(strBuffer), 1024)
    If lngLen > 0 And lngLen <= 1024 Then GetShortPath = Left$(strBuffer, lngLen)

End Function


'---------------------------------------------------------------------------------------
' Procedure : IsFileOpenExclusive
' Author    : Adam Waller
' Date      : 5/16/2025
' Purpose   : Returns true if the file is open in exclusive mode. (This will prevent
'           : some operations such as making a backup copy of the file.)
'---------------------------------------------------------------------------------------
'
Public Function IsFileOpenExclusive(filePath As String) As Boolean

    Dim hFile As LongPtr

    ' Attempt to open the file for shared read/write access
    hFile = CreateFileW(StrPtr(filePath), GENERIC_READ, _
                        FILE_SHARE_READ Or FILE_SHARE_WRITE, _
                        0, OPEN_EXISTING, 0, 0)

    ' Check returned handle
    If hFile = INVALID_HANDLE_VALUE Then
        ' If handle is invalid, the file might be locked exclusively
        IsFileOpenExclusive = True
    Else
        ' We could open the file, so it's not exclusively locked
        CloseHandle hFile
        IsFileOpenExclusive = False
    End If

End Function


'---------------------------------------------------------------------------------------
' Procedure : ShellEx
' Author    : Adam Waller
' Date      : 2/8/2025
' Purpose   : Wrapper for the ShellExecute API call (resolves file names automatically)
'---------------------------------------------------------------------------------------
'
Public Sub ShellEx(strFile As String, Optional strParams As String, _
    Optional strOperation As String = "open", Optional blnVisible As Boolean = True)
    ShellExecute 0, strOperation, strFile, strParams, vbNullString, IIf(blnVisible, 1, 0)
End Sub


'---------------------------------------------------------------------------------------
' Procedure : GetFileList
' Author    : Adam Waller
' Date      : 7/25/2023
' Purpose   : Return a list of files from the specified folder. Returns a dictionary
'           : with the filename as the key, and the modified date as the value.
'           : (Could be extended in the future to return other values)
'---------------------------------------------------------------------------------------
'
Public Function GetFileList(strFolder As String, Optional strPattern As String = "*.*", Optional blnAsLocalTime As Boolean = True) As Dictionary

    Dim dList As Dictionary
    Dim pFileHandle As LongPtr
    Dim strSearchPath As String
    Dim tFileData As WIN32_FIND_DATA
    Dim strName As String

    Perf.OperationStart "Get File Listing (API)"
    Set dList = New Dictionary

    ' Build full search path
    strSearchPath = AddSlash(strFolder) & strPattern

    ' Attempt to find first file
    pFileHandle = FindFirstFileW(StrPtr(strSearchPath), VarPtr(tFileData))
    If pFileHandle <> INVALID_HANDLE_VALUE Then
        Do
            ' Get file name from API call
            strName = Left$(tFileData.cFileName, InStr(tFileData.cFileName, vbNullChar) - 1)
            If strName = "." Or strName = ".." Then
                ' Skip meta directories
            ElseIf tFileData.dwFileAttributes And FILE_ATTRIBUTE_DIRECTORY Then
                ' Skip subfolders
            Else
                ' Save file to list
                dList.Add strName, FileTimeToDate(tFileData.ftLastWriteTime, blnAsLocalTime)
            End If
        Loop While FindNextFileW(pFileHandle, VarPtr(tFileData))
    End If

    ' Close handle
    FindClose pFileHandle
    Perf.OperationEnd

    ' Return listing of files
    Set GetFileList = dList

End Function


'---------------------------------------------------------------------------------------
' Procedure : FilePatternExists
' Author    : Adam Waller
' Date      : 4/28/2026
' Purpose   : Uses FindFirstFileW to check whether any files match a wildcard pattern
'           : in the specified folder. Returns immediately on the first match, making
'           : this O(1) for the common "no matches" case. Use this instead of iterating
'           : an entire folder via FSO just to check if a file type exists.
'---------------------------------------------------------------------------------------
'
Public Function FilePatternExists(strFolder As String, strPattern As String) As Boolean

    Dim pFileHandle As LongPtr
    Dim tFileData As WIN32_FIND_DATA
    Dim strSearchPath As String
    Dim strName As String

    Perf.OperationStart "File Pattern Exists (API)"
    strSearchPath = AddSlash(strFolder) & strPattern
    pFileHandle = FindFirstFileW(StrPtr(strSearchPath), VarPtr(tFileData))
    If pFileHandle <> INVALID_HANDLE_VALUE Then
        Do
            strName = Left$(tFileData.cFileName, InStr(tFileData.cFileName, vbNullChar) - 1)
            If strName <> "." And strName <> ".." Then
                If (tFileData.dwFileAttributes And FILE_ATTRIBUTE_DIRECTORY) = 0 Then
                    FilePatternExists = True
                    Exit Do
                End If
            End If
        Loop While FindNextFileW(pFileHandle, VarPtr(tFileData))
        FindClose pFileHandle
    End If
    Perf.OperationEnd

End Function


'---------------------------------------------------------------------------------------
' Procedure : GetFileInfo
' Author    : Adam Waller
' Date      : 7/24/2026
' Purpose   : Single kernel-level stat of one file via FindFirstFileW. Returns True if the
'           : file exists (and is not a directory), reporting its size in bytes and its
'           : actual on-disk name (correct case) via ByRef. Replaces the multiple
'           : filesystem-hitting COM calls of FSO.FileExists + FSO.GetFile(...).Size / .Name.
'---------------------------------------------------------------------------------------
'
Public Function GetFileInfo(strPath As String, ByRef dblSize As Double, _
    ByRef strActualName As String) As Boolean

    Dim pFileHandle As LongPtr
    Dim tFileData As WIN32_FIND_DATA

    pFileHandle = FindFirstFileW(StrPtr(strPath), VarPtr(tFileData))
    If pFileHandle = INVALID_HANDLE_VALUE Then Exit Function

    If (tFileData.dwFileAttributes And FILE_ATTRIBUTE_DIRECTORY) = 0 Then
        strActualName = Left$(tFileData.cFileName, InStr(tFileData.cFileName, vbNullChar) - 1)
        dblSize = (tFileData.nFileSizeHigh * 4294967296#) + tFileData.nFileSizeLow
        If tFileData.nFileSizeLow < 0 Then dblSize = dblSize + 4294967296#
        GetFileInfo = True
    End If
    FindClose pFileHandle

End Function


'---------------------------------------------------------------------------------------
' Procedure : ScanFolderContents
' Author    : Adam Waller
' Date      : 4/28/2026
' Purpose   : Performs a single-pass FindFirstFileW/FindNextFileW scan of a folder,
'           : populating two output collections: full file paths and full subfolder
'           : paths. This replaces two separate FSO iterations (oFolder.Files +
'           : oFolder.SubFolders) with one kernel-level pass and no COM overhead.
'---------------------------------------------------------------------------------------
'
Public Sub ScanFolderContents(strFolder As String, colFiles As Collection, colSubFolders As Collection)

    Dim pFileHandle As LongPtr
    Dim tFileData As WIN32_FIND_DATA
    Dim strSearchPath As String
    Dim strName As String
    Dim strBase As String

    Perf.OperationStart "Scan Folder Contents (API)"
    strBase = AddSlash(strFolder)
    strSearchPath = strBase & "*"
    pFileHandle = FindFirstFileW(StrPtr(strSearchPath), VarPtr(tFileData))
    If pFileHandle = INVALID_HANDLE_VALUE Then
        Perf.OperationEnd
        Exit Sub
    End If
    Do
        strName = Left$(tFileData.cFileName, InStr(tFileData.cFileName, vbNullChar) - 1)
        If strName = "." Or strName = ".." Then
            ' Skip meta entries
        ElseIf tFileData.dwFileAttributes And FILE_ATTRIBUTE_DIRECTORY Then
            colSubFolders.Add strBase & strName
        Else
            colFiles.Add strBase & strName
        End If
    Loop While FindNextFileW(pFileHandle, VarPtr(tFileData))
    FindClose pFileHandle
    Perf.OperationEnd

End Sub


'---------------------------------------------------------------------------------------
' Procedure : ScanFolderMetadata
' Author    : Adam Waller
' Date      : 6/9/2026
' Purpose   : Single-pass Win32 scan returning a dictionary keyed by full file path with
'           : a Variant array value of (DateLastModified, Size) for every file in the
'           : folder (and subfolders when blnRecursive). This lets callers obtain dates
'           : and sizes for an entire folder in one directory walk instead of issuing a
'           : per-file FSO.GetFile, which is ~20x faster on large source folders.
'           : The date is converted to the same local VBA Date that FSO.DateLastModified
'           : returns, so property hashes built from this data match the FSO-based values
'           : already stored in the index (see FileTimeToFsoDate). Keys use
'           : case-insensitive comparison to mirror FSO.FileExists semantics.
'---------------------------------------------------------------------------------------
'
Public Function ScanFolderMetadata(strFolder As String, Optional blnRecursive As Boolean = True) As Dictionary

    Dim dMeta As Dictionary

    Set dMeta = New Dictionary
    dMeta.CompareMode = TextCompare

    Perf.OperationStart "Scan Folder Metadata (API)"
    ScanMetadataRecurse StripSlash(strFolder), dMeta, blnRecursive
    Perf.OperationEnd

    Set ScanFolderMetadata = dMeta

End Function


'---------------------------------------------------------------------------------------
' Procedure : FindFileRecursive
' Author    : bclothier
' Date      : 8/24/2026
' Purpose   : Search an entire folder tree (via ScanFolderMetadata's single Win32 pass)
'           : for a file named strBaseName, trying each extension in aExtensions in order.
'           : Returns the full path of the first match found anywhere under strFolder, or
'           : a zero-length string if none exists. Used as the subfolder-search fallback
'           : when a flat, base-folder-only check has already failed to find the file.
'---------------------------------------------------------------------------------------
'
Public Function FindFileRecursive(strFolder As String, strBaseName As String, aExtensions As Variant) As String

    Dim dMeta As Dictionary
    Dim varExt As Variant
    Dim varKey As Variant
    Dim strFileName As String

    Set dMeta = ScanFolderMetadata(strFolder, True)

    ' Preserve the caller's extension priority: check every file in the tree
    ' against the first extension before moving on to the next, matching the
    ' same precedence a flat, single-folder check would use.
    For Each varExt In aExtensions
        strFileName = strBaseName & CStr(varExt)
        For Each varKey In dMeta.Keys
            If StrComp(FSO.GetFileName(CStr(varKey)), strFileName, vbTextCompare) = 0 Then
                FindFileRecursive = CStr(varKey)
                Exit Function
            End If
        Next varKey
    Next varExt

End Function


'---------------------------------------------------------------------------------------
' Procedure : ScanMetadataRecurse
' Author    : Adam Waller
' Date      : 6/9/2026
' Purpose   : Recursive worker for ScanFolderMetadata. Walks one folder via
'           : FindFirstFileW/FindNextFileW, recording (date, size) for each file and
'           : recursing into subfolders when requested.
'---------------------------------------------------------------------------------------
'
Private Sub ScanMetadataRecurse(strFolder As String, dMeta As Dictionary, blnRecursive As Boolean)

    Dim pFileHandle As LongPtr
    Dim tFileData As WIN32_FIND_DATA
    Dim strSearchPath As String
    Dim strName As String
    Dim strBase As String
    Dim dblSize As Double

    strBase = AddSlash(strFolder)
    strSearchPath = strBase & "*"
    pFileHandle = FindFirstFileW(StrPtr(strSearchPath), VarPtr(tFileData))
    If pFileHandle = INVALID_HANDLE_VALUE Then Exit Sub
    Do
        strName = Left$(tFileData.cFileName, InStr(tFileData.cFileName, vbNullChar) - 1)
        If strName = "." Or strName = ".." Then
            ' Skip meta entries
        ElseIf tFileData.dwFileAttributes And FILE_ATTRIBUTE_DIRECTORY Then
            If blnRecursive Then ScanMetadataRecurse strBase & strName, dMeta, True
        Else
            ' Reconstruct the unsigned 64-bit file size. (Source files are small, but
            ' nFileSizeLow is a signed Long, so correct the sign for 2-4 GB files.)
            dblSize = (tFileData.nFileSizeHigh * 4294967296#) + tFileData.nFileSizeLow
            If tFileData.nFileSizeLow < 0 Then dblSize = dblSize + 4294967296#
            dMeta.Add strBase & strName, Array(FileTimeToFsoDate(tFileData.ftLastWriteTime), dblSize)
        End If
    Loop While FindNextFileW(pFileHandle, VarPtr(tFileData))
    FindClose pFileHandle

End Sub


'---------------------------------------------------------------------------------------
' Procedure : SetFileDate
' Author    : Adam Waller
' Date      : 7/28/2023
' Purpose   : This is WAY more complicated than it might first appear. In Windows 7 and
'           : newer, Windows Explorer attempts to display file modified dates as
'           : relative to the Daylight Savings Time offset in effect at the time the
'           : file was modified. Setting a file date to match what you see in Windows
'           : explorer requires converting the local date/time to a UTC time using the
'           : same DST rules used by Windows. (Hence the additional API calls required
'           : to make this conversion.)
'           : Further Reading: https://stackoverflow.com/q/66615978/4121863
'---------------------------------------------------------------------------------------
'
Public Sub SetFileDate(strFile As String, dteDate As Date, blnAsLocalTime As Boolean)

    Dim lngHandle As LongPtr
    Dim stNewDate As SYSTEMTIME
    Dim stUtc As SYSTEMTIME
    Dim ftUtc As FILETIME
    Dim ftBlank As FILETIME
    Dim lngResult As LongPtr
    Dim strFullPath As String

    Perf.OperationStart "Set file modified date"

    ' Support long paths
    strFullPath = "\\?\" & strFile

    ' Don't attempt this if the file does not exist
    If Not FSO.FileExists(strFile) Then Exit Sub

    ' Open a handle to the existing file with write access
    lngHandle = CreateFile(strFullPath, GENERIC_WRITE, FILE_SHARE_READ Or FILE_SHARE_WRITE, ByVal 0&, OPEN_EXISTING, 0&, 0&)
    If lngHandle = INVALID_HANDLE_VALUE Then
        'Debug.Print GetSystemErrorMessageText(Err.LastDllError)
        'Log.Error eelError, "Unable to set file date for " & strFile & ". (Unable to write to file)", ModuleName & "SetFileDate"
        Exit Sub
    End If

    ' Convert the date to a SYSTEMTIME
    stNewDate = DateToSystemTime(dteDate)

    ' See if we are converting this from a local time
    If blnAsLocalTime Then
        ' Convert to UTC using an API that is able to translate Timezone/DST to UTC
        ' This is SUPPOSED to default to the local TZ if null is provided, but this was not the case
        ' in my testing, so we are passing the current time zone information just to be safe.
        lngResult = TzSpecificLocalTimeToSystemTime(GetLocalTimeZoneInfo, stNewDate, stUtc)
        stNewDate = stUtc
    End If

    ' Convert the UTC system time to a FILETIME
    lngResult = SystemTimeToFileTime(stNewDate, ftUtc)

    ' Set the file date using the converted UTC time
    lngResult = SetFileTime(lngHandle, ftBlank, ftBlank, ftUtc)

    ' Close the file handle
    CloseHandle lngHandle

    Perf.OperationEnd

End Sub


'---------------------------------------------------------------------------------------
' Procedure : GetFileDateEx
' Author    : Adam Waller
' Date      : 7/28/2023
' Purpose   : Return the actual date displayed in Windows Explorer (DST aware for
'           : historical dates), not just the FSO LastModified date, which may not be
'           : accurate for dates outside the current DST settings.
'---------------------------------------------------------------------------------------
'
Public Function GetFileModifiedDateEx(strFile As String) As Date

End Function


'---------------------------------------------------------------------------------------
' Procedure : FileTimeToDate
' Author    : Adam Waller
' Date      : 7/25/2023
' Purpose   : Convert a Win32 API FileTime to a VBA Datetime value
'---------------------------------------------------------------------------------------
'
Public Function FileTimeToDate(tFileTime As FILETIME, blnAsLocalTime As Boolean) As Date

    Dim tReturnTime As SYSTEMTIME
    Dim tUtcTime As SYSTEMTIME
    Dim lngResult As LongPtr

    ' Get UTC file time
    FileTimeToSystemTime tFileTime, tUtcTime

    ' Perform local time conversion, if requested
    If blnAsLocalTime Then
        lngResult = SystemTimeToTzSpecificLocalTime(GetLocalTimeZoneInfo, tUtcTime, tReturnTime)
    Else
        tReturnTime = tUtcTime
    End If

    ' Convert to a VBA date value
    With tReturnTime
        FileTimeToDate = DateSerial(.wYear, .wMonth, .wDay) + TimeSerial(.wHour, .wMinute, .wSecond)
    End With

End Function


'---------------------------------------------------------------------------------------
' Procedure : FileTimeToFsoDate
' Author    : Adam Waller
' Date      : 11/30/2026
' Purpose   : Convert a Win32 FILETIME to the local VBA date FSO.DateLastModified reports
'           : for the same file.
'           :
'           : FSO CONVERTS WITH THE OFFSET IN FORCE NOW, not the one in force at the file's
'           : own date: a file written in summer reads an hour earlier from FSO once
'           : daylight saving has ended. FileTimeToDate(..., True) uses the file's own
'           : date (SystemTimeToTzSpecificLocalTime), which is what Explorer shows, and is
'           : an hour away from FSO for every file from the other period.
'           :
'           : That difference is not cosmetic. The index records each component's
'           : property hash through FSO, and a merge checks it against a folder scan; if
'           : the scan converted the other way, every component with a file from the
'           : other period would miss the "nothing written since" fast path after each
'           : daylight-saving change, and a legacy multi-file entry would be merged.
'           : FileTimeToLocalFileTime applies the current offset, exactly as FSO does.
'---------------------------------------------------------------------------------------
'
Private Function FileTimeToFsoDate(tFileTime As FILETIME) As Date

    Dim tLocalFileTime As FILETIME
    Dim tLocalTime As SYSTEMTIME

    FileTimeToLocalFileTime tFileTime, tLocalFileTime
    FileTimeToSystemTime tLocalFileTime, tLocalTime

    With tLocalTime
        FileTimeToFsoDate = DateSerial(.wYear, .wMonth, .wDay) + TimeSerial(.wHour, .wMinute, .wSecond)
    End With

End Function


'---------------------------------------------------------------------------------------
' Procedure : DateToSystemTime
' Author    : Adam Waller
' Date      : 7/28/2023
' Purpose   : Convert a VBA date to a systemtime structure
'---------------------------------------------------------------------------------------
'
Private Function DateToSystemTime(dteDate) As SYSTEMTIME
    With DateToSystemTime
        .wYear = Year(dteDate)
        .wMonth = Month(dteDate)
        .wDay = Day(dteDate)
        .wDayOfWeek = Weekday(dteDate) - 1 ' Adjust to expected format
        .wHour = Hour(dteDate)
        .wMinute = Minute(dteDate)
        .wSecond = Second(dteDate)
        .wMilliseconds = 0  ' Not used with VBA dates
    End With
End Function


'---------------------------------------------------------------------------------------
' Procedure : GetLocalTimeZoneInfo
' Author    : Adam Waller
' Date      : 7/28/2023
' Purpose   : A function to return a copy of the current time zone information
'           : (Cached for performance reasons)
'---------------------------------------------------------------------------------------
'
Private Function GetLocalTimeZoneInfo() As TIME_ZONE_INFORMATION
    Static blnCached As Boolean
    Static tzLocal As TIME_ZONE_INFORMATION
    If Not blnCached Then
        GetTimeZoneInformation tzLocal
        blnCached = True
    End If
    GetLocalTimeZoneInfo = tzLocal
End Function
