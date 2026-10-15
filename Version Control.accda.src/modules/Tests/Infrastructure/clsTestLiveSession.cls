VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsTestLiveSession"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'---------------------------------------------------------------------------------------
' Module    : clsTestLiveSession
' Author    : bclothier
' Date      : 10/13/2026
' Purpose   : Tests for the run's shared hidden Access instance (modTestLiveSession): the
'           : health verdict, the run-level fixtures, the pid file, and -- live -- that
'           : consecutive tests share one instance with fresh databases and a reset add-in
'           : copy, that a session left with a dialog up is replaced, and that closing and
'           : orphan clean-up end the right processes and no others.
'---------------------------------------------------------------------------------------
Option Compare Database
Option Explicit
'@Folder("Tests.Infrastructure")
'@Tag("unit")

' Windows process ids are multiples of four, so this one never names a process.
Private Const DEAD_PID As Long = 999999


'---------------------------------------------------------------------------------------
' Procedure : TestHealth_AHealthyInstanceIsReused
' Author    : bclothier
' Date      : 10/13/2026
'---------------------------------------------------------------------------------------
'
Public Sub TestHealth_AHealthyInstanceIsReused()
    Dim strReason As String
    TestAssert modTestLiveSession.HealthVerdict(True, False, True, 1, strReason), "healthy: " & strReason
    TestAssert strReason = vbNullString, "no reason: " & strReason
    TestAssert modTestLiveSession.HealthVerdict(True, False, True, 0, strReason), "no current database is healthy: " & strReason
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestHealth_EachProblemRefusesWithItsReason
' Author    : bclothier
' Date      : 10/13/2026
' Purpose   : Each observation alone refuses reuse, and says which.
'---------------------------------------------------------------------------------------
'
Public Sub TestHealth_EachProblemRefusesWithItsReason()
    Dim strReason As String
    TestAssert Not modTestLiveSession.HealthVerdict(False, False, True, 1, strReason), "a dead process"
    TestAssert InStr(1, strReason, "running", vbTextCompare) > 0, "says it is not running: " & strReason
    TestAssert Not modTestLiveSession.HealthVerdict(True, True, True, 1, strReason), "a dialog up"
    TestAssert InStr(1, strReason, "dialog", vbTextCompare) > 0, "says dialog: " & strReason
    TestAssert Not modTestLiveSession.HealthVerdict(True, False, False, 1, strReason), "a busy window"
    TestAssert InStr(1, strReason, "answer", vbTextCompare) > 0, "says it does not answer: " & strReason
    TestAssert Not modTestLiveSession.HealthVerdict(True, False, True, 2, strReason), "two copies of the host"
    TestAssert InStr(1, strReason, "copies", vbTextCompare) > 0, "says copies: " & strReason
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestFixtures_CreatedOnceForTheRun
' Author    : bclothier
' Date      : 10/13/2026
' Purpose   : One add-in copy and one companion for the run, in the run folder, and asking
'           : again does not copy again.
'---------------------------------------------------------------------------------------
'
Public Sub TestFixtures_CreatedOnceForTheRun()
    Dim strCopy As String
    Dim dteCopied As Date
    If Not modTestExternal.IsAddInCheckout(CodeProject.Path) Then
        TestSkip "not running from a checkout of the add-in: no scratch folder for fixtures"
        Exit Sub
    End If
    TestAssert Len(modTestLiveSession.LiveRunFolder) > 0, "a run folder"
    TestAssert FSO.FolderExists(modTestLiveSession.LiveRunFolder), "it exists: " & modTestLiveSession.LiveRunFolder
    strCopy = modTestLiveSession.LiveAddInCopy
    TestAssert FSO.FileExists(strCopy), "the add-in copy exists: " & strCopy
    TestAssert StrComp(FSO.GetParentFolderName(strCopy), modTestLiveSession.LiveRunFolder, vbTextCompare) = 0, "in the run folder"
    TestAssert FSO.FileExists(modTestLiveSession.LiveCompanion), "the companion exists: " & modTestLiveSession.LiveCompanion
    If Not FSO.FileExists(strCopy) Then Exit Sub
    dteCopied = FSO.GetFile(strCopy).DateLastModified
    TestAssert modTestLiveSession.LiveAddInCopy = strCopy, "the same copy the second time"
    TestAssert FSO.GetFile(strCopy).DateLastModified = dteCopied, "not copied again"
    TestAssert StrComp(FSO.GetParentFolderName(modTestLiveSession.LivePidFile), modTestLiveSession.LiveRunFolder, vbTextCompare) = 0, _
        "the pid file is in the run folder: " & modTestLiveSession.LivePidFile
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestOrphans_OnlyAccessProcessesAreEnded
' Author    : bclothier
' Date      : 10/13/2026
' Purpose   : A pid file left by an aborted run is trusted for nothing: a process that has
'           : gone, one that is not Access, and THIS Access are all left alone; the file
'           : is removed.
'---------------------------------------------------------------------------------------
'
Public Sub TestOrphans_OnlyAccessProcessesAreEnded()
    Dim lngOther As Long
    If Not modTestExternal.IsAddInCheckout(CodeProject.Path) Then
        TestSkip "not running from a checkout of the add-in: no scratch folder for fixtures"
        Exit Sub
    End If
    ' A harmless process that is not Access, to name in the file.
    lngOther = Shell("cmd.exe /c ping -n 30 127.0.0.1 >nul", vbHide)
    WriteFile CStr(DEAD_PID) & vbCrLf & CStr(lngOther) & vbCrLf & CStr(modInstall.GetThisProcessId) & vbCrLf, _
        modTestLiveSession.LivePidFile, "us-ascii"
    ' The fixture must exist, or every assertion below holds for a file never written.
    TestAssert FSO.FileExists(modTestLiveSession.LivePidFile), "the fixture pid file was written: " & modTestLiveSession.LivePidFile
    TestAssert modTestLiveSession.EndOrphanedLiveSessions = 0, "nothing in the file was an orphaned Access"
    TestAssert modRunVbaJobs.ProcessIsRunning(lngOther), "a process that is not Access was left alone"
    TestAssert Not FSO.FileExists(modTestLiveSession.LivePidFile), "the pid file is removed"
    modTestExternal.EndProcess lngOther
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestNoSession_CloseIsHarmless
' Author    : bclothier
' Date      : 10/13/2026
'---------------------------------------------------------------------------------------
'
Public Sub TestNoSession_CloseIsHarmless()
    modTestLiveSession.CloseLiveSessions
    TestAssert modTestLiveSession.LiveSessionPid = 0, "no session after closing"
    modTestLiveSession.CloseLiveSessions
    TestAssert modTestLiveSession.LiveSessionPid = 0, "closing twice is harmless"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestLive_ConsecutiveTestsShareOneInstance
' Author    : bclothier
' Date      : 10/13/2026
' Purpose   : LIVE. Two acquisitions in a row: the same process, each with its own new
'           : database.
'---------------------------------------------------------------------------------------
'
Public Sub TestLive_ConsecutiveTestsShareOneInstance()
    Dim oApp As Object
    Dim strError As String
    Dim lngFirst As Long
    Dim strFirstHost As String
    If Len(modTestLiveSession.LiveSkipReason) > 0 Then
        TestSkip modTestLiveSession.LiveSkipReason
        Exit Sub
    End If
    If Not modTestLiveSession.AcquireLiveHost("share-a", oApp, strError) Then
        TestAssert False, "acquire: " & strError
        Exit Sub
    End If
    lngFirst = modTestLiveSession.LiveSessionPid
    strFirstHost = oApp.CurrentProject.FullName
    TestAssert lngFirst > 0, "a session pid"
    TestAssert InStr(1, strFirstHost, "share-a", vbTextCompare) > 0, "the first host is the case's: " & strFirstHost
    modTestLiveSession.ReleaseLiveHost oApp
    TestAssert oApp Is Nothing, "released"
    If Not modTestLiveSession.AcquireLiveHost("share-b", oApp, strError) Then
        TestAssert False, "second acquire: " & strError
        Exit Sub
    End If
    TestAssert modTestLiveSession.LiveSessionPid = lngFirst, "the same instance: " & modTestLiveSession.LiveSessionPid & " vs " & lngFirst
    TestAssert InStr(1, oApp.CurrentProject.FullName, "share-b", vbTextCompare) > 0, "a new database: " & oApp.CurrentProject.FullName
    modTestLiveSession.ReleaseLiveHost oApp
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestLive_TheAddInCopyIsResetBetweenTests
' Author    : bclothier
' Date      : 10/13/2026
' Purpose   : LIVE. A seam a test set in the shared add-in copy is back to its default for
'           : the next test.
'---------------------------------------------------------------------------------------
'
Public Sub TestLive_TheAddInCopyIsResetBetweenTests()
    Dim oApp As Object
    Dim strError As String
    Dim strResult As String
    If Len(modTestLiveSession.LiveSkipReason) > 0 Then
        TestSkip modTestLiveSession.LiveSkipReason
        Exit Sub
    End If
    If Not modTestLiveSession.AcquireLiveHost("reset-a", oApp, strError) Then
        TestAssert False, "acquire: " & strError
        Exit Sub
    End If
    modTestDisposableAccess.RunInLibrary oApp, modTestLiveSession.LiveAddInCopy, "SetRunVbaRouteForTest", "host", strResult, strError
    strResult = RouteSeam(oApp)
    TestAssert strResult = "host", "the seam was set: " & strResult & " " & strError
    modTestLiveSession.ReleaseLiveHost oApp
    If Not modTestLiveSession.AcquireLiveHost("reset-b", oApp, strError) Then
        TestAssert False, "second acquire: " & strError
        Exit Sub
    End If
    strResult = RouteSeam(oApp)
    TestAssert strResult = "auto", "reset for the next test: " & strResult & " " & strError
    modTestLiveSession.ReleaseLiveHost oApp
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestLive_ADialogLeftUpGetsANewInstance
' Author    : bclothier
' Date      : 10/13/2026
' Purpose   : LIVE. A test that leaves a dialog up hands back a session that is not
'           : reused: the health check sees the dialog, the instance is ended, and the
'           : next test gets another.
'---------------------------------------------------------------------------------------
'
Public Sub TestLive_ADialogLeftUpGetsANewInstance()
    Dim oApp As Object
    Dim strError As String
    Dim strReason As String
    Dim lngFirst As Long
    If Len(modTestLiveSession.LiveSkipReason) > 0 Then
        TestSkip modTestLiveSession.LiveSkipReason
        Exit Sub
    End If
    If Not modTestLiveSession.AcquireLiveHost("dialog", oApp, strError) Then
        TestAssert False, "acquire: " & strError
        Exit Sub
    End If
    lngFirst = modTestLiveSession.LiveSessionPid
    If Not RaiseDialogLater(oApp) Then
        modTestLiveSession.ReleaseLiveHost oApp
        Exit Sub
    End If
    TestAssert Not modTestLiveSession.CheckLiveHealth(oApp, strReason), "a dialog is unhealthy"
    TestAssert InStr(1, strReason, "dialog", vbTextCompare) > 0, "and says so: " & strReason
    modTestLiveSession.ReleaseLiveHost oApp
    TestAssert Not modRunVbaJobs.ProcessIsRunning(lngFirst), "the instance with the dialog was ended"
    If Not modTestLiveSession.AcquireLiveHost("dialog-after", oApp, strError) Then
        TestAssert False, "acquire after: " & strError
        Exit Sub
    End If
    TestAssert modTestLiveSession.LiveSessionPid <> lngFirst, "a new instance"
    modTestLiveSession.ReleaseLiveHost oApp
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestLive_ClosingEndsTheSessionAndItsPidFile
' Author    : bclothier
' Date      : 10/13/2026
'---------------------------------------------------------------------------------------
'
Public Sub TestLive_ClosingEndsTheSessionAndItsPidFile()
    Dim oApp As Object
    Dim strError As String
    Dim lngPid As Long
    If Len(modTestLiveSession.LiveSkipReason) > 0 Then
        TestSkip modTestLiveSession.LiveSkipReason
        Exit Sub
    End If
    If Not modTestLiveSession.AcquireLiveHost("close", oApp, strError) Then
        TestAssert False, "acquire: " & strError
        Exit Sub
    End If
    lngPid = modTestLiveSession.LiveSessionPid
    TestAssert InStr(1, ReadFile(modTestLiveSession.LivePidFile), CStr(lngPid)) > 0, "the pid file names it"
    modTestLiveSession.ReleaseLiveHost oApp
    modTestLiveSession.CloseLiveSessions
    TestAssert Not modRunVbaJobs.ProcessIsRunning(lngPid), "the instance is gone"
    TestAssert modTestLiveSession.LiveSessionPid = 0, "no session"
    TestAssert Not FSO.FileExists(modTestLiveSession.LivePidFile), "the pid file is removed"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestLive_AnOrphanedSessionIsEnded
' Author    : bclothier
' Date      : 10/13/2026
' Purpose   : LIVE. An Access the pid file names, left by an aborted run, is ended.
'---------------------------------------------------------------------------------------
'
Public Sub TestLive_AnOrphanedSessionIsEnded()
    Dim oOrphan As Object
    Dim strError As String
    Dim lngPid As Long
    If Not modTestExternal.IsAddInCheckout(CodeProject.Path) Then
        TestSkip "not running from a checkout of the add-in: no scratch folder for fixtures"
        Exit Sub
    End If
    If Not modTestDisposableAccess.OpenDisposableAccess(oOrphan, , strError) Then
        TestAssert False, "could not start an Access to orphan: " & strError
        Exit Sub
    End If
    lngPid = AccessPid(oOrphan)
    Set oOrphan = Nothing
    WriteFile CStr(lngPid) & vbCrLf, modTestLiveSession.LivePidFile, "us-ascii"
    TestAssert modTestLiveSession.EndOrphanedLiveSessions = 1, "one orphan ended"
    Pause 1
    TestAssert Not modRunVbaJobs.ProcessIsRunning(lngPid), "it is gone"
    If modRunVbaJobs.ProcessIsRunning(lngPid) Then modTestExternal.EndProcess lngPid
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestLive_AnotherSecurityLevelIsAnotherSession
' Author    : bclothier
' Date      : 10/13/2026
' Purpose   : LIVE. Automation security belongs to the instance, so a test that needs ByUI
'           : gets a session of its own, at that level.
'---------------------------------------------------------------------------------------
'
Public Sub TestLive_AnotherSecurityLevelIsAnotherSession()
    Dim oLow As Object
    Dim oByUI As Object
    Dim strError As String
    If Len(modTestLiveSession.LiveSkipReason) > 0 Then
        TestSkip modTestLiveSession.LiveSkipReason
        Exit Sub
    End If
    If Not modTestLiveSession.AcquireLiveHost("level-low", oLow, strError) Then
        TestAssert False, "acquire Low: " & strError
        Exit Sub
    End If
    If Not modTestLiveSession.AcquireLiveHost("level-byui", oByUI, strError, modTestLiveSession.LIVE_SECURITY_BY_UI) Then
        TestAssert False, "acquire ByUI: " & strError
        modTestLiveSession.ReleaseLiveHost oLow
        Exit Sub
    End If
    TestAssert modTestLiveSession.LiveSessionPid(modTestLiveSession.LIVE_SECURITY_BY_UI) <> modTestLiveSession.LiveSessionPid, _
        "two instances"
    TestAssert oByUI.AutomationSecurity = modTestLiveSession.LIVE_SECURITY_BY_UI, "ByUI: " & oByUI.AutomationSecurity
    TestAssert oLow.AutomationSecurity = modTestLiveSession.LIVE_SECURITY_LOW, "Low: " & oLow.AutomationSecurity
    modTestLiveSession.ReleaseLiveHost oByUI
    modTestLiveSession.ReleaseLiveHost oLow
End Sub


'---------------------------------------------------------------------------------------
' Helpers
'---------------------------------------------------------------------------------------

' A form whose timer raises a MsgBox, opened so the dialog appears AFTER the call that
' opened it has returned -- a dialog raised by a call would block this test on it.
Private Function RaiseDialogLater(ByVal oApp As Object) As Boolean
    Dim objForm As Object
    Dim strName As String
    Dim sngStart As Single
    On Error GoTo Failed
    Set objForm = oApp.CreateForm
    objForm.HasModule = True
    objForm.TimerInterval = 300
    strName = objForm.Name
    objForm.Module.AddFromString "Private Sub Form_Timer()" & vbCrLf & "    Me.TimerInterval = 0" & vbCrLf & _
        "    MsgBox ""left up by a test""" & vbCrLf & "End Sub"
    Set objForm = Nothing
    oApp.DoCmd.Close acForm, strName, acSaveYes
    oApp.DoCmd.OpenForm strName
    sngStart = Timer
    Do While Timer - sngStart < 10
        If DialogOf(AccessPid(oApp)) Then
            RaiseDialogLater = True
            Exit Function
        End If
        Pause 0.2
    Loop
    TestAssert False, "the fixture dialog never appeared"
    Exit Function
Failed:
    TestAssert False, "raising the fixture dialog: " & Err.Number & " " & Err.Description
    Err.Clear
End Function


Private Function AccessPid(ByVal oApp As Object) As Long
    AccessPid = modTestLiveSession.ProcessOfWindow(oApp.hWndAccessApp)
End Function


Private Function DialogOf(ByVal lngPid As Long) As Boolean
    DialogOf = modTestLiveSession.ProcessHasDialog(lngPid)
End Function


' The add-in copy's route seam. Read with a direct Run: the getter takes no argument, and
' RunInLibrary always passes one.
Private Function RouteSeam(ByVal oApp As Object) As String
    Dim strCopy As String
    strCopy = modTestLiveSession.LiveAddInCopy
    On Error Resume Next
    RouteSeam = CStr(oApp.Run(BuildPath2(FSO.GetParentFolderName(strCopy), FSO.GetBaseName(strCopy)) & ".RunVbaRouteForTest"))
    If Err.Number <> 0 Then RouteSeam = "<raised " & Err.Number & " " & Err.Description & ">"
    Err.Clear
End Function
