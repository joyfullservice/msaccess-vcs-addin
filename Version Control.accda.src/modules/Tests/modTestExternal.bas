Attribute VB_Name = "modTestExternal"
'---------------------------------------------------------------------------------------
' Module    : modTestExternal
' Author    : bclothier
' Date      : 9/30/2026
' Purpose   : Where the unit suites of the add-in's compiled binaries -- the worker
'           : executable and the ribbon library -- come from, and whether their results
'           : can be believed.
'           :
'           : Those suites run inside the binaries, and the binaries that run are the
'           : INSTALLED ones. A result is only about this checkout's code if the file
'           : that ran is byte-for-byte this checkout's build; otherwise it describes
'           : some other build and must not be reported as a pass. The check compares
'           : the path each binary reports for itself with the build output here, hashed
'           : with the same function on both sides.
'---------------------------------------------------------------------------------------
Option Compare Database
Option Explicit
Option Private Module
'@Folder("Tests")

Private Const ModuleName As String = "modTestExternal"

' How often a run's heartbeat is rewritten at most, and so the shortest silence that
' can mean anything: a threshold below a few beat intervals would call a healthy run
' stuck between two throttled writes.
Public Const BEAT_INTERVAL_MS As Long = 1000

' The silence allowed when there is no history to derive it from -- a first run, or a
' phase never recorded. Generous on purpose: it applies only until one run has been
' measured, after which the threshold comes from what that run actually took.
Public Const STALL_FLOOR_MS As Long = 120000

' The least silence ever called stuck, whatever the history says. A suite's history
' measures its own work, not the host it runs in: on this kind of machine a process
' has been seen to take 6-15 s merely to start, and a library suite that normally
' takes 60 ms was ended as stuck after 3 s of silence -- the earlier minimum, three
' beat intervals -- in a hidden Access. A real hang is silent far longer than this.
Public Const STALL_MIN_MS As Long = 30000

#If VBA7 Then
    Private Declare PtrSafe Function GetTickCount64 Lib "kernel32" () As LongLong
    Private Declare PtrSafe Function OpenProcess Lib "kernel32" (ByVal dwDesiredAccess As Long, _
        ByVal bInheritHandle As Long, ByVal dwProcessId As Long) As LongPtr
    Private Declare PtrSafe Function TerminateProcess Lib "kernel32" (ByVal hProcess As LongPtr, _
        ByVal uExitCode As Long) As Long
    Private Declare PtrSafe Function CloseHandle Lib "kernel32" (ByVal hObject As LongPtr) As Long
    Private Declare PtrSafe Function SetEnvironmentVariableW Lib "kernel32" (ByVal lpName As LongPtr, _
        ByVal lpValue As LongPtr) As Long
#End If

Private Const PROCESS_TERMINATE As Long = &H1

' The binaries in the order their suites run, after the VBA tests.
Public Const EXTERNAL_BINARIES As String = "Worker,Library"

' The checkout's scratch folder: host databases and their per-run copies. Never the
' temp folder, which Access does not trust. Gitignored whole.
Private Const SCRATCH_FOLDER_NAME As String = "scratch"

' Set in a host process to make each binary record one deliberately failing check.
Public Const NEGATIVE_CONTROL_VARIABLE As String = "MSACCESSVCS_TEST_NEGATIVE_CONTROL"


'---------------------------------------------------------------------------------------
' Procedure : ExternalRunPlan
' Author    : bclothier
' Date      : 9/30/2026
' Purpose   : Which binaries a test run's filters select, and with which suite filter:
'           : a Dictionary of "Worker" / "Library" -> suite list ("" = every suite).
'           : No filters select both. "-external" (or "-worker" / "-library") excludes;
'           : "external", "worker" or "library" includes; a module name such as
'           : Worker_ContractTests, or a key such as Library_JobWaitTests.Check,
'           : selects that binary with that suite. Filters naming only VBA tests select
'           : no binary.
'---------------------------------------------------------------------------------------
'
Public Function ExternalRunPlan(ByVal varFilters As Variant) As Dictionary

    Dim dPlan As Dictionary
    Dim dWhole As Dictionary        ' binary -> True when included without a suite
    Dim dSuites As Dictionary       ' binary -> Dictionary of suite names
    Dim dExcluded As Dictionary     ' binary -> True
    Dim varItem As Variant
    Dim strToken As String
    Dim blnExclude As Boolean
    Dim blnAnyInclusion As Boolean
    Dim blnExternalInclusion As Boolean
    Dim strBinary As String
    Dim strSuite As String
    Dim varBinary As Variant
    Dim varSuite As Variant
    Dim strList As String

    Set dPlan = New Dictionary
    Set dWhole = New Dictionary
    Set dSuites = New Dictionary
    Set dExcluded = New Dictionary

    If IsArray(varFilters) Then
        For Each varItem In varFilters
            strToken = Trim$(CStr(Nz(varItem, vbNullString)))
            blnExclude = (Left$(strToken, 1) = "-")
            If blnExclude Then strToken = Trim$(Mid$(strToken, 2))
            If Len(strToken) = 0 Then GoTo NextFilter

            ' What the token names: every binary, one binary, one binary's suite, or
            ' nothing external at all (a VBA module, procedure or tag).
            strBinary = vbNullString
            strSuite = vbNullString
            Select Case LCase$(strToken)
                Case "external": strBinary = "*"
                Case "worker": strBinary = "Worker"
                Case "library": strBinary = "Library"
                Case Else
                    For Each varBinary In Split(EXTERNAL_BINARIES, ",")
                        If StrComp(Left$(strToken, Len(varBinary) + 1), varBinary & "_", vbTextCompare) = 0 Then
                            strBinary = CStr(varBinary)
                            strSuite = Mid$(strToken, Len(varBinary) + 2)
                            If InStr(1, strSuite, ".") > 0 Then strSuite = Left$(strSuite, InStr(1, strSuite, ".") - 1)
                        End If
                    Next varBinary
            End Select

            If blnExclude Then
                ' Only whole binaries can be excluded: a suite-level exclusion would need
                ' the binary's suite list, which only the binary has.
                If strBinary = "*" Then
                    dExcluded("Worker") = True
                    dExcluded("Library") = True
                ElseIf Len(strBinary) > 0 And Len(strSuite) = 0 Then
                    dExcluded(strBinary) = True
                End If
            Else
                blnAnyInclusion = True
                If strBinary = "*" Then
                    dWhole("Worker") = True
                    dWhole("Library") = True
                    blnExternalInclusion = True
                ElseIf Len(strBinary) > 0 Then
                    blnExternalInclusion = True
                    If Len(strSuite) = 0 Then
                        dWhole(strBinary) = True
                    Else
                        If Not dSuites.Exists(strBinary) Then dSuites.Add strBinary, New Dictionary
                        If Not dSuites(strBinary).Exists(LCase$(strSuite)) Then dSuites(strBinary).Add LCase$(strSuite), strSuite
                    End If
                End If
            End If
NextFilter:
        Next varItem
    End If

    ' No inclusions at all -- no filters, or exclusions only -- starts from everything,
    ' as the VBA filter does. Inclusions that name only VBA tests select no binary.
    If Not blnAnyInclusion Then
        dWhole("Worker") = True
        dWhole("Library") = True
    ElseIf Not blnExternalInclusion Then
        Set ExternalRunPlan = dPlan
        Exit Function
    End If

    For Each varBinary In Split(EXTERNAL_BINARIES, ",")
        strBinary = CStr(varBinary)
        If Not dExcluded.Exists(strBinary) Then
            If dWhole.Exists(strBinary) Then
                dPlan.Add strBinary, vbNullString
            ElseIf dSuites.Exists(strBinary) Then
                strList = vbNullString
                For Each varSuite In dSuites(strBinary).Items
                    If Len(strList) > 0 Then strList = strList & ","
                    strList = strList & CStr(varSuite)
                Next varSuite
                dPlan.Add strBinary, strList
            End If
        End If
    Next varBinary

    Set ExternalRunPlan = dPlan

End Function


'---------------------------------------------------------------------------------------
' Procedure : StallThresholdMs
' Author    : bclothier
' Date      : 9/30/2026
' Purpose   : How long a run may be silent -- measured from its LAST heartbeat -- before
'           : it is called stuck. Three times the longest this phase (or suite) has been
'           : seen to take (dHistory: key -> ms), never less than STALL_MIN_MS;
'           : STALL_FLOOR_MS when it has no history.
'---------------------------------------------------------------------------------------
'
Public Function StallThresholdMs(ByVal dHistory As Dictionary, ByVal strPhase As String) As Long

    Dim dblMs As Double

    StallThresholdMs = STALL_FLOOR_MS
    If dHistory Is Nothing Then Exit Function
    If Not dHistory.Exists(strPhase) Then Exit Function

    dblMs = 3# * CDbl(Nz(dHistory(strPhase), 0))
    If dblMs < STALL_MIN_MS Then dblMs = STALL_MIN_MS
    If dblMs > 2147483647# Then dblMs = 2147483647#
    StallThresholdMs = CLng(dblMs)

End Function


'---------------------------------------------------------------------------------------
' Procedure : ReadHeartbeat / HeartbeatAgeMs
' Author    : bclothier
' Date      : 9/30/2026
' Purpose   : The last heartbeat a run wrote (Nothing if none yet or unreadable), and how
'           : long ago it was written, from the system tick it carries -- the same
'           : clock in every process, unlike a file's timestamp.
'---------------------------------------------------------------------------------------
'
Public Function ReadHeartbeat(ByVal strPath As String) As Dictionary

    Dim strText As String
    Dim objParsed As Object

    ' A beat that is missing, being replaced this instant, or garbled is NO beat --
    ' never an error: the caller is a poll loop, and its next poll reads it again.
    On Error Resume Next
    If Len(strPath) = 0 Then Exit Function
    If Not FSO.FileExists(strPath) Then Exit Function
    strText = ReadFile(strPath)
    If Err.Number <> 0 Or Len(Trim$(strText)) = 0 Then
        Err.Clear
        Exit Function
    End If
    If AscW(Left$(strText, 1)) = &HFEFF Then strText = Mid$(strText, 2)
    Set objParsed = ParseJson(strText)
    If Err.Number <> 0 Then
        Err.Clear
        Exit Function
    End If
    If TypeName(objParsed) <> "Dictionary" Then Exit Function
    If Not objParsed.Exists("tick") Then Exit Function
    Set ReadHeartbeat = objParsed
    Err.Clear

End Function

Public Function HeartbeatAgeMs(ByVal dBeat As Dictionary) As Double
    If dBeat Is Nothing Then Exit Function
    HeartbeatAgeMs = CDbl(GetTickCount64()) - CDbl(Nz(dBeat("tick"), 0))
End Function


'---------------------------------------------------------------------------------------
' Procedure : EndProcess
' Author    : bclothier
' Date      : 9/30/2026
' Purpose   : End a process this runner started, directly or through the worker, when
'           : it has stalled or the run was cancelled -- so a hung worker or a hidden
'           : second Access is never left behind. True when it was ended or was gone.
'---------------------------------------------------------------------------------------
'
Public Function EndProcess(ByVal lngPid As Long) As Boolean
    Dim hProcess As LongPtr
    If lngPid <= 0 Then Exit Function
    hProcess = OpenProcess(PROCESS_TERMINATE, 0, lngPid)
    If hProcess = 0 Then
        EndProcess = Not modRunVbaJobs.ProcessIsRunning(lngPid)
        Exit Function
    End If
    EndProcess = (TerminateProcess(hProcess, 1) <> 0)
    CloseHandle hProcess
End Function


'---------------------------------------------------------------------------------------
' Procedure : SetProcessEnvironment
' Author    : bclothier
' Date      : 9/30/2026
' Purpose   : Set an environment variable in THIS process, where an in-process library
'           : activated afterwards can read it.
'---------------------------------------------------------------------------------------
'
Public Sub SetProcessEnvironment(ByVal strName As String, ByVal strValue As String)
    SetEnvironmentVariableW StrPtr(strName), StrPtr(strValue)
End Sub


'---------------------------------------------------------------------------------------
' Procedure : InstalledAddInRunPath / ScratchFolder
' Author    : bclothier
' Date      : 9/30/2026
' Purpose   : The installed add-in as Application.Run addresses it (its path without the
'           : extension), and a checkout's scratch folder.
'---------------------------------------------------------------------------------------
'
Public Function InstalledAddInRunPath() As String
    Dim strFile As String
    strFile = modInstall.GetInstalledAddInFileName
    If Len(strFile) = 0 Then Exit Function
    InstalledAddInRunPath = FSO.BuildPath(FSO.GetParentFolderName(strFile), FSO.GetBaseName(strFile))
End Function

'---------------------------------------------------------------------------------------
' Procedure : SweepRunCopies
' Author    : bclothier
' Date      : 10/1/2026
' Purpose   : Delete per-run host databases left in scratch\run by a library run that
'           : did not finish -- the worker deletes its copy as its last step, so a worker
'           : that was ended, or died, leaves one behind. A copy still open by a running
'           : instance cannot be deleted and is simply left.
'---------------------------------------------------------------------------------------
'
Public Sub SweepRunCopies(ByVal strCheckout As String)
    Dim strFolder As String
    Dim objFile As Object
    On Error Resume Next
    strFolder = ScratchFolder(strCheckout) & PathSep & "run"
    If Not FSO.FolderExists(strFolder) Then Exit Sub
    For Each objFile In FSO.GetFolder(strFolder).Files
        If LCase$(FSO.GetExtensionName(objFile.Path)) = "accdb" Then FSO.DeleteFile objFile.Path, True
        Err.Clear
    Next objFile
End Sub


Public Function ScratchFolder(ByVal strCheckout As String) As String
    ScratchFolder = BuildPath2(strCheckout, SCRATCH_FOLDER_NAME, vbNullString)
    If Right$(ScratchFolder, 1) = PathSep Then ScratchFolder = Left$(ScratchFolder, Len(ScratchFolder) - 1)
End Function


'---------------------------------------------------------------------------------------
' Procedure : IsAddInCheckout
' Author    : bclothier
' Date      : 9/30/2026
' Purpose   : True when the folder is a checkout of the add-in's repository -- the only
'           : place the binaries' sources and builds exist, and so the only place their
'           : suites mean anything. Recognised by the Worker and Ribbon source folders.
'---------------------------------------------------------------------------------------
'
Public Function IsAddInCheckout(ByVal strFolder As String) As Boolean
    If Len(strFolder) = 0 Then Exit Function
    IsAddInCheckout = FSO.FolderExists(BuildPath2(strFolder, "Worker", "Source")) And _
                      FSO.FolderExists(BuildPath2(strFolder, "Ribbon", "Source"))
End Function


'---------------------------------------------------------------------------------------
' Procedure : BuiltBinaryPath
' Author    : bclothier
' Date      : 9/30/2026
' Purpose   : Where this checkout's build of a binary is: "Worker" or "Library". The
'           : build for this Office's bitness, since that is the one installed.
'---------------------------------------------------------------------------------------
'
Public Function BuiltBinaryPath(ByVal strCheckout As String, ByVal strBinary As String) As String
    Select Case strBinary
        Case "Worker"
            BuiltBinaryPath = BuildPath2(strCheckout, "Worker", "Build") & PathSep & _
                modWorkerBinary.WorkerFileName
        Case "Library"
            BuiltBinaryPath = BuildPath2(strCheckout, "Ribbon", "Build") & PathSep & _
                "MSAccessVCSLib_win" & GetOfficeBitness & ".dll"
    End Select
End Function


'---------------------------------------------------------------------------------------
' Procedure : IdentitySkipReason
' Author    : bclothier
' Date      : 9/30/2026
' Purpose   : Why results from the binary at strReportedPath cannot be credited to this
'           : checkout's build at strBuiltPath -- naming both paths and both hashes --
'           : or "" when the two files are identical.
'---------------------------------------------------------------------------------------
'
Public Function IdentitySkipReason(ByVal strReportedPath As String, _
    ByVal strBuiltPath As String) As String

    Dim strRanHash As String
    Dim strBuiltHash As String

    If Len(strBuiltPath) = 0 Or Not FSO.FileExists(strBuiltPath) Then
        IdentitySkipReason = T("Not tested against this checkout: there is no build at {0} to compare " & _
            "with the binary that ran ({1}). Build it, install it, and run the tests again.", _
            var0:=strBuiltPath, var1:=strReportedPath)
        Exit Function
    End If
    If Len(strReportedPath) = 0 Or Not FSO.FileExists(strReportedPath) Then
        IdentitySkipReason = T("Not tested against this checkout: the binary that ran did not report " & _
            "a file that exists ({0}), so it cannot be compared with the build at {1}.", _
            var0:=strReportedPath, var1:=strBuiltPath)
        Exit Function
    End If

    strRanHash = GetFileHash(strReportedPath)
    strBuiltHash = GetFileHash(strBuiltPath)
    If strRanHash <> strBuiltHash Then
        IdentitySkipReason = T("Not tested against this checkout: the binary that ran is {0} ({1}), " & _
            "but this checkout's build is {2} ({3}). Install the build and run the tests again.", _
            var0:=strReportedPath, var1:=strRanHash, var2:=strBuiltPath, var3:=strBuiltHash)
    End If

End Function


Private Function BuildPath2(ByVal strRoot As String, ByVal strA As String, ByVal strB As String) As String
    BuildPath2 = StripSlash(strRoot) & PathSep & strA & PathSep & strB
End Function
