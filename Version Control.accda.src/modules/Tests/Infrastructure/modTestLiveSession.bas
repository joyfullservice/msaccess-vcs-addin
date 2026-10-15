Attribute VB_Name = "modTestLiveSession"
'---------------------------------------------------------------------------------------
' Module    : modTestLiveSession
' Author    : bclothier
' Date      : 10/13/2026
' Purpose   : One hidden Access instance for the whole test run's live tests, instead of
'           : one per test. Starting Access is the largest step of a live test's setup;
'           : closing one database and creating another costs a fraction of it, and the
'           : libraries a test loads (the add-in copy, the companion) stay loaded across
'           : that switch, their module state with them.
'           :
'           : WHAT EACH TEST GETS: the shared instance with a NEW, empty current database
'           : of its own, and the add-in copy's test seams and caches reset -- so a test
'           : starts from what it would have had in a fresh instance, minus the start.
'           :
'           : WHAT IS SHARED FOR THE RUN: the instance, one copy of this add-in and one
'           : companion, in a run-level scratch folder. One companion path for the run is
'           : not a choice: once a companion is loaded, a second path is refused by name.
'           :
'           : A SESSION THAT MAY BE DAMAGED IS NOT REUSED. Before handing it out, and when
'           : a test hands it back, it must be alive, show no dialog, answer its window,
'           : and hold one copy of the current database's project; otherwise it is ended
'           : and the next test gets a new one. Ending is bounded: a quit that does not
'           : return within its grace period is followed by ending the process.
'           :
'           : Security levels are per instance, so a test that needs another level gets
'           : a session of its own for that level, shared the same way.
'           :
'           : The run's GlobalTestSetup ends a session an aborted run left behind (its
'           : process id is in a file in the run folder); GlobalTestTeardown closes the
'           : sessions at the end of the run.
'---------------------------------------------------------------------------------------
Option Compare Database
Option Explicit
'@Folder("Tests.Infrastructure")

Private Const ModuleName As String = "modTestLiveSession"

' msoAutomationSecurityLow / ByUI.
Public Const LIVE_SECURITY_LOW As Long = 1
Public Const LIVE_SECURITY_BY_UI As Long = 2

Private Const RUN_FOLDER_NAME As String = "live-session"
Private Const PID_FILE_NAME As String = "sessions.pid"
Private Const ACCESS_IMAGE As String = "MSACCESS.EXE"

' How long a window may take to answer before the instance counts as busy, and how long
' an ended process may take to disappear.
Private Const ANSWER_TIMEOUT_MS As Long = 2000
Private Const EXIT_WAIT_SECONDS As Single = 5

Private Const WM_NULL As Long = 0
Private Const SMTO_ABORTIFHUNG As Long = 2
Private Const PROCESS_QUERY_LIMITED_INFORMATION As Long = &H1000

Private Declare PtrSafe Function GetWindowThreadProcessId Lib "user32" (ByVal hWnd As LongPtr, _
    ByRef lpdwProcessId As Long) As Long
Private Declare PtrSafe Function FindWindowExW Lib "user32" (ByVal hWndParent As LongPtr, _
    ByVal hWndChildAfter As LongPtr, ByVal lpszClass As LongPtr, ByVal lpszWindow As LongPtr) As LongPtr
Private Declare PtrSafe Function IsWindowVisible Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare PtrSafe Function SendMessageTimeoutW Lib "user32" (ByVal hWnd As LongPtr, _
    ByVal Msg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr, ByVal fuFlags As Long, _
    ByVal uTimeout As Long, ByRef lpdwResult As LongPtr) As LongPtr
Private Declare PtrSafe Function OpenProcess Lib "kernel32" (ByVal dwDesiredAccess As Long, _
    ByVal bInheritHandle As Long, ByVal dwProcessId As Long) As LongPtr
Private Declare PtrSafe Function QueryFullProcessImageNameW Lib "kernel32" (ByVal hProcess As LongPtr, _
    ByVal dwFlags As Long, ByVal lpExeName As LongPtr, ByRef lpdwSize As Long) As Long
Private Declare PtrSafe Function CloseHandle Lib "kernel32" (ByVal hObject As LongPtr) As Long

' One session per security level: the instance, its process and its main window. The
' window is kept so health can be read without a COM call into a busy instance.
Private Type tSession
    App As Object
    Pid As Long
    hWnd As LongPtr
End Type
Private m_Low As tSession
Private m_ByUI As tSession

Private m_strRunFolder As String
Private m_strAddInCopy As String
Private m_strCompanion As String
Private m_lngCase As Long


'---------------------------------------------------------------------------------------
' Procedure : LiveSkipReason
' Author    : bclothier
' Date      : 10/13/2026
' Purpose   : Why live tests cannot use a session here, or "" when they can: they need the
'           : checkout's scratch folder. Whether that folder must be trusted is the caller's
'           : question: only the tests that load the companion need it.
'---------------------------------------------------------------------------------------
'
Public Function LiveSkipReason() As String
    If Not modTestExternal.IsAddInCheckout(CodeProject.Path) Then
        LiveSkipReason = "not running from a checkout of the add-in: no scratch folder for fixtures"
    End If
End Function


'---------------------------------------------------------------------------------------
' Procedure : AcquireLiveHost
' Author    : bclothier
' Date      : 10/13/2026
' Purpose   : The run's shared instance for lngSecurity, with a new empty current database
'           : at <run folder>\<strCase>-<n>\Host.accdb and the add-in copy's seams and caches
'           : reset. False, with the reason, when no healthy instance could be had.
'---------------------------------------------------------------------------------------
'
Public Function AcquireLiveHost(ByVal strCase As String, ByRef oApp As Object, _
    Optional ByRef strError As String, Optional ByVal lngSecurity As Long = LIVE_SECURITY_LOW) As Boolean

    Dim strReason As String
    Dim strFolder As String
    Dim strHost As String
    Dim strResult As String

    strError = LiveSkipReason
    Set oApp = Nothing
    If Len(strError) > 0 Then Exit Function

    ' A session that may be damaged is not handed out: it is ended, and a new one started.
    If Not SessionApp(lngSecurity) Is Nothing Then
        If Not CheckLiveHealth(SessionApp(lngSecurity), strReason) Then EndSession lngSecurity
    End If
    If SessionApp(lngSecurity) Is Nothing Then
        If Not StartSession(lngSecurity, strError) Then Exit Function
    End If
    Set oApp = SessionApp(lngSecurity)

    ' A NEW path per test: reopening one would let a held reference load a second copy.
    m_lngCase = m_lngCase + 1
    strFolder = BuildPath2(LiveRunFolder, strCase & "-" & m_lngCase)
    VerifyPath strFolder & PathSep
    strHost = BuildPath2(strFolder, "Host.accdb")

    On Error Resume Next
    oApp.CloseCurrentDatabase
    Err.Clear
    If FSO.FileExists(strHost) Then FSO.DeleteFile strHost, True
    oApp.NewCurrentDatabase strHost
    If Err.Number <> 0 Then
        strError = "could not create " & strHost & ": " & Err.Number & " " & Err.Description
        Err.Clear
        On Error GoTo 0
        Set oApp = Nothing
        EndSession lngSecurity
        Exit Function
    End If
    On Error GoTo 0

    ' The add-in copy back to where a fresh instance would have it. Only the Low session
    ' loads the add-in: the ByUI one serves tests whose subject is an instance without it.
    If lngSecurity = LIVE_SECURITY_LOW Then
        If modTestDisposableAccess.RunInLibrary(oApp, LiveAddInCopy, "ResetLiveProbe", vbNullString, _
            strResult, strError) <> 0 Or strResult <> "reset" Then
            strError = "could not reset the add-in copy: " & strResult & " " & strError
            Set oApp = Nothing
            EndSession lngSecurity
            Exit Function
        End If
    End If

    strError = vbNullString
    AcquireLiveHost = True

End Function


'---------------------------------------------------------------------------------------
' Procedure : ReleaseLiveHost
' Author    : bclothier
' Date      : 10/13/2026
' Purpose   : A test is done with the session. Checked now, so a test that left a dialog
'           : up, a payload running or a second copy of its host loaded costs one new
'           : instance rather than the next test's result. blnDiscard ends it regardless --
'           : for a test that leaves something loaded the next test must not meet. oApp is
'           : released either way.
'---------------------------------------------------------------------------------------
'
Public Sub ReleaseLiveHost(ByRef oApp As Object, Optional ByVal blnDiscard As Boolean)

    Dim lngSecurity As Long
    Dim strReason As String

    If oApp Is Nothing Then Exit Sub
    lngSecurity = SecurityOf(oApp)
    If lngSecurity <> 0 Then
        If blnDiscard Or Not CheckLiveHealth(oApp, strReason) Then
            Set oApp = Nothing
            EndSession lngSecurity
        End If
    End If
    Set oApp = Nothing

End Sub


'---------------------------------------------------------------------------------------
' Procedure : LiveRunFolder / LiveAddInCopy / LiveCompanion / LivePidFile
' Author    : bclothier
' Date      : 10/13/2026
' Purpose   : The run-level fixtures: a scratch folder, one copy of this add-in, one copy
'           : of the companion, and the file naming the sessions' processes. Created on
'           : first use; empty when the checkout's scratch folder cannot be used.
'---------------------------------------------------------------------------------------
'
Public Function LiveRunFolder() As String
    If Len(m_strRunFolder) = 0 Then
        If Not modTestExternal.IsAddInCheckout(CodeProject.Path) Then Exit Function
        m_strRunFolder = BuildPath2(modTestExternal.ScratchFolder(CodeProject.Path), RUN_FOLDER_NAME)
    End If
    If Not FSO.FolderExists(m_strRunFolder) Then VerifyPath m_strRunFolder & PathSep
    LiveRunFolder = m_strRunFolder
End Function

Public Function LiveAddInCopy() As String
    If Len(LiveRunFolder) = 0 Then Exit Function
    If Len(m_strAddInCopy) = 0 Or Not FSO.FileExists(m_strAddInCopy) Then
        m_strAddInCopy = modTestDisposableAccess.FreshAddInCopy(LiveRunFolder)
    End If
    LiveAddInCopy = m_strAddInCopy
End Function

Public Function LiveCompanion() As String
    If Len(LiveRunFolder) = 0 Then Exit Function
    If Len(m_strCompanion) = 0 Or Not FSO.FileExists(m_strCompanion) Then
        m_strCompanion = BuildPath2(LiveRunFolder, modCompanion.COMPANION_FILE_NAME)
        modResource.ExtractResourceTo modCompanion.COMPANION_RESOURCE_KEY, m_strCompanion
    End If
    LiveCompanion = m_strCompanion
End Function

' The file naming the run's session process ids, one per line, so the next run can end
' what an aborted one left.
Public Function LivePidFile() As String
    If Len(LiveRunFolder) = 0 Then Exit Function
    LivePidFile = BuildPath2(LiveRunFolder, PID_FILE_NAME)
End Function


'---------------------------------------------------------------------------------------
' Procedure : HealthVerdict
' Author    : bclothier
' Date      : 10/13/2026
' Purpose   : Whether an instance may be handed to the next test, from what was observed
'           : of it; False with the first reason it may not. No current database (0 copies)
'           : is healthy: a test may have closed its own.
'---------------------------------------------------------------------------------------
'
Public Function HealthVerdict(ByVal blnAlive As Boolean, ByVal blnDialogUp As Boolean, _
    ByVal blnResponsive As Boolean, ByVal lngHostCopies As Long, ByRef strReason As String) As Boolean

    strReason = vbNullString
    If Not blnAlive Then
        strReason = "the instance is no longer running"
    ElseIf blnDialogUp Then
        strReason = "a dialog is up in the instance"
    ElseIf Not blnResponsive Then
        strReason = "the instance does not answer its window: it is busy or hung"
    ElseIf lngHostCopies > 1 Then
        strReason = lngHostCopies & " copies of the current database's project are loaded"
    Else
        HealthVerdict = True
    End If

End Function


'---------------------------------------------------------------------------------------
' Procedure : CheckLiveHealth
' Author    : bclothier
' Date      : 10/13/2026
' Purpose   : Observe an instance and give HealthVerdict's answer. Win32 first (alive, a
'           : dialog of its process, its main window answering a message within a short
'           : timeout) -- a COM call into a busy instance would wait for it -- then COM
'           : only when those say it can answer.
'---------------------------------------------------------------------------------------
'
Public Function CheckLiveHealth(ByVal oApp As Object, ByRef strReason As String) As Boolean

    Dim lngPid As Long
    Dim hWnd As LongPtr
    Dim blnAlive As Boolean
    Dim blnDialog As Boolean
    Dim blnResponsive As Boolean
    Dim lngCopies As Long
    Dim lngResult As LongPtr

    If oApp Is Nothing Then
        strReason = "no instance"
        Exit Function
    End If

    ' The session's own record first: reading hWndAccessApp is a COM call.
    Select Case SecurityOf(oApp)
        Case LIVE_SECURITY_LOW: lngPid = m_Low.Pid: hWnd = m_Low.hWnd
        Case LIVE_SECURITY_BY_UI: lngPid = m_ByUI.Pid: hWnd = m_ByUI.hWnd
        Case Else
            On Error Resume Next
            hWnd = oApp.hWndAccessApp
            Err.Clear
            On Error GoTo 0
            lngPid = ProcessOfWindow(hWnd)
    End Select

    blnAlive = (lngPid > 0) And modRunVbaJobs.ProcessIsRunning(lngPid)
    If blnAlive Then blnDialog = ProcessHasDialog(lngPid)
    If blnAlive And Not blnDialog Then
        blnResponsive = (SendMessageTimeoutW(hWnd, WM_NULL, 0, 0, SMTO_ABORTIFHUNG, ANSWER_TIMEOUT_MS, lngResult) <> 0)
    End If
    If blnAlive And Not blnDialog And blnResponsive Then lngCopies = HostCopies(oApp)

    CheckLiveHealth = HealthVerdict(blnAlive, blnDialog, blnResponsive, lngCopies, strReason)

End Function


'---------------------------------------------------------------------------------------
' Procedure : ProcessOfWindow / ProcessHasDialog
' Author    : bclothier
' Date      : 10/13/2026
' Purpose   : The process that owns a window; whether a process shows a dialog (a visible
'           : top-level #32770 window). Win32 only: they answer while the instance is busy.
'---------------------------------------------------------------------------------------
'
Public Function ProcessOfWindow(ByVal hWnd As LongPtr) As Long
    Dim lngPid As Long
    If hWnd = 0 Then Exit Function
    GetWindowThreadProcessId hWnd, lngPid
    ProcessOfWindow = lngPid
End Function

Public Function ProcessHasDialog(ByVal lngPid As Long) As Boolean
    Dim hDialog As LongPtr
    Dim lngOwner As Long
    Dim strClass As String
    If lngPid <= 0 Then Exit Function
    strClass = "#32770"
    hDialog = FindWindowExW(0, 0, StrPtr(strClass), 0)
    Do While hDialog <> 0
        lngOwner = 0
        GetWindowThreadProcessId hDialog, lngOwner
        If lngOwner = lngPid Then
            If IsWindowVisible(hDialog) <> 0 Then
                ProcessHasDialog = True
                Exit Function
            End If
        End If
        hDialog = FindWindowExW(0, hDialog, StrPtr(strClass), 0)
    Loop
End Function


'---------------------------------------------------------------------------------------
' Procedure : LiveSessionPid
' Author    : bclothier
' Date      : 10/13/2026
' Purpose   : The process id of the run's session at lngSecurity, 0 when there is none.
'---------------------------------------------------------------------------------------
'
Public Function LiveSessionPid(Optional ByVal lngSecurity As Long = LIVE_SECURITY_LOW) As Long
    If lngSecurity = LIVE_SECURITY_BY_UI Then LiveSessionPid = m_ByUI.Pid Else LiveSessionPid = m_Low.Pid
End Function


'---------------------------------------------------------------------------------------
' Procedure : CloseLiveSessions
' Author    : bclothier
' Date      : 10/13/2026
' Purpose   : End every session, remove the pid file and the run's fixtures. Ending is
'           : bounded: the references are released and the process is ended, never a
'           : wait on Quit (which once did not return for 52 minutes).
'---------------------------------------------------------------------------------------
'
Public Sub CloseLiveSessions()
    EndSession LIVE_SECURITY_LOW
    EndSession LIVE_SECURITY_BY_UI
    If Len(m_strRunFolder) > 0 Then DeleteFolderWhenReleased m_strRunFolder
    m_strRunFolder = vbNullString
    m_strAddInCopy = vbNullString
    m_strCompanion = vbNullString
End Sub


'---------------------------------------------------------------------------------------
' Procedure : EndOrphanedLiveSessions
' Author    : bclothier
' Date      : 10/13/2026
' Purpose   : End the sessions an aborted run left: the process ids in the pid file, each
'           : ended only if it is still an Access process and is not this one. Returns how
'           : many were ended; the file is removed.
'---------------------------------------------------------------------------------------
'
Public Function EndOrphanedLiveSessions() As Long

    Dim varLine As Variant
    Dim lngPid As Long

    If Len(LivePidFile) = 0 Then Exit Function
    If Not FSO.FileExists(LivePidFile) Then Exit Function

    For Each varLine In Split(Replace(ReadFile(LivePidFile), vbCr, vbNullString), vbLf)
        lngPid = CLng(Val(Trim$(varLine)))
        If lngPid > 0 And lngPid <> modInstall.GetThisProcessId Then
            If lngPid = m_Low.Pid Then
                EndSession LIVE_SECURITY_LOW
                EndOrphanedLiveSessions = EndOrphanedLiveSessions + 1
            ElseIf lngPid = m_ByUI.Pid Then
                EndSession LIVE_SECURITY_BY_UI
                EndOrphanedLiveSessions = EndOrphanedLiveSessions + 1
            ElseIf modRunVbaJobs.ProcessIsRunning(lngPid) And IsAccessProcess(lngPid) Then
                modTestExternal.EndProcess lngPid
                WaitForExit lngPid
                EndOrphanedLiveSessions = EndOrphanedLiveSessions + 1
            End If
        End If
    Next varLine

    On Error Resume Next
    If FSO.FileExists(LivePidFile) Then FSO.DeleteFile LivePidFile, True
    Err.Clear

End Function


'---------------------------------------------------------------------------------------
' Procedure : GlobalTestSetup / GlobalTestTeardown
' Author    : bclothier
' Date      : 10/13/2026
' Purpose   : The test runner's optional run hooks (clsTestRunner calls them by name once
'           : per run): end what an aborted run left; close the sessions when it ends.
'---------------------------------------------------------------------------------------
'
Public Sub GlobalTestSetup()
    EndOrphanedLiveSessions
End Sub

Public Sub GlobalTestTeardown()
    CloseLiveSessions
End Sub


'---------------------------------------------------------------------------------------
' Private
'---------------------------------------------------------------------------------------

Private Function SessionApp(ByVal lngSecurity As Long) As Object
    If lngSecurity = LIVE_SECURITY_BY_UI Then Set SessionApp = m_ByUI.App Else Set SessionApp = m_Low.App
End Function


' Which session an instance is, by identity; 0 for an instance that is not a session.
Private Function SecurityOf(ByVal oApp As Object) As Long
    If oApp Is Nothing Then Exit Function
    If Not m_Low.App Is Nothing Then
        If ObjPtr(oApp) = ObjPtr(m_Low.App) Then SecurityOf = LIVE_SECURITY_LOW: Exit Function
    End If
    If Not m_ByUI.App Is Nothing Then
        If ObjPtr(oApp) = ObjPtr(m_ByUI.App) Then SecurityOf = LIVE_SECURITY_BY_UI
    End If
End Function


Private Function StartSession(ByVal lngSecurity As Long, ByRef strError As String) As Boolean
    Dim oApp As Object
    Dim s As tSession
    If Not modTestDisposableAccess.OpenDisposableAccess(oApp, , strError, lngSecurity) Then Exit Function
    Set s.App = oApp
    On Error Resume Next
    s.hWnd = oApp.hWndAccessApp
    Err.Clear
    On Error GoTo 0
    s.Pid = ProcessOfWindow(s.hWnd)
    If lngSecurity = LIVE_SECURITY_BY_UI Then m_ByUI = s Else m_Low = s
    WritePidFile
    StartSession = True
End Function


' Release the references, end the process, wait for it to go. Bounded by construction.
Private Sub EndSession(ByVal lngSecurity As Long)
    Dim lngPid As Long
    Dim s As tSession
    If lngSecurity = LIVE_SECURITY_BY_UI Then lngPid = m_ByUI.Pid: m_ByUI = s Else lngPid = m_Low.Pid: m_Low = s
    If lngPid = 0 Then Exit Sub
    modTestExternal.EndProcess lngPid
    WaitForExit lngPid
    WritePidFile
End Sub


Private Sub WaitForExit(ByVal lngPid As Long)
    Dim sngStart As Single
    sngStart = Timer
    Do While modRunVbaJobs.ProcessIsRunning(lngPid)
        If Abs(Timer - sngStart) > EXIT_WAIT_SECONDS Then Exit Do
        Pause 0.1
    Loop
End Sub


' The pid file names the live sessions; it is removed when there are none.
Private Sub WritePidFile()
    Dim strText As String
    If Len(LivePidFile) = 0 Then Exit Sub
    If m_Low.Pid > 0 Then strText = strText & m_Low.Pid & vbCrLf
    If m_ByUI.Pid > 0 Then strText = strText & m_ByUI.Pid & vbCrLf
    On Error Resume Next
    If Len(strText) = 0 Then
        If FSO.FileExists(LivePidFile) Then FSO.DeleteFile LivePidFile, True
    Else
        WriteFile strText, LivePidFile, "us-ascii"
    End If
    Err.Clear
End Sub


' Copies of the current database's project loaded in the instance (COM: call only when
' the instance is known to answer).
Private Function HostCopies(ByVal oApp As Object) As Long
    Dim strHost As String
    Dim strFile As String
    Dim lngProject As Long
    On Error Resume Next
    strHost = oApp.CurrentProject.FullName
    If Len(strHost) = 0 Then Exit Function
    For lngProject = 1 To oApp.VBE.VBProjects.Count
        ' Read first: under Resume Next, an error inside an If's condition runs its body.
        strFile = vbNullString
        strFile = oApp.VBE.VBProjects(lngProject).FileName
        If StrComp(strFile, strHost, vbTextCompare) = 0 Then HostCopies = HostCopies + 1
    Next lngProject
    Err.Clear
End Function


Private Function IsAccessProcess(ByVal lngPid As Long) As Boolean
    Dim hProcess As LongPtr
    Dim strBuffer As String
    Dim lngSize As Long
    hProcess = OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, 0, lngPid)
    If hProcess = 0 Then Exit Function
    lngSize = 1024
    strBuffer = String$(lngSize, vbNullChar)
    If QueryFullProcessImageNameW(hProcess, 0, StrPtr(strBuffer), lngSize) <> 0 Then
        IsAccessProcess = (StrComp(FSO.GetFileName(Left$(strBuffer, lngSize)), ACCESS_IMAGE, vbTextCompare) = 0)
    End If
    CloseHandle hProcess
End Function


' Delete a folder whose files a just-ended process may still hold for a moment: retried,
' and Err cleared right after EVERY attempt. The project's procedures report an error
' still pending when they are entered (LogUnhandledErrors), and with BreakOnUnhandledError
' on that report is a Stop -- so a failed attempt must never reach the next call.
Public Sub DeleteFolderWhenReleased(ByVal strFolder As String)
    Dim lngAttempt As Long
    Dim blnGone As Boolean
    For lngAttempt = 1 To 10
        On Error Resume Next
        If FSO.FolderExists(strFolder) Then FSO.DeleteFolder strFolder, True
        Err.Clear
        blnGone = Not FSO.FolderExists(strFolder)
        Err.Clear
        On Error GoTo 0
        If blnGone Then Exit Sub
        Pause 0.3
    Next lngAttempt
End Sub
