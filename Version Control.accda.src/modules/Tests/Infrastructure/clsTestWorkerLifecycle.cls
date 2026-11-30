VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsTestWorkerLifecycle"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'---------------------------------------------------------------------------------------
' Module    : clsTestWorkerLifecycle
' Author    : Adam Waller
' Date      : 9/7/2026
' Purpose   : Queue-lifecycle tests for the worker file result channel, plus an
'           : end-to-end probe against the current database. Uses Friend seams so
'           : timeout and late-write cases do not log session errors.
'---------------------------------------------------------------------------------------
Option Compare Database
Option Explicit
'@Folder("Tests.Infrastructure")
'@Tag("unit")

Private m_strTempFolder As String


Private Sub Class_Initialize()
    m_strTempFolder = GetTempFolder("vcs_worker_result")
End Sub


Private Sub Class_Terminate()
    If Len(m_strTempFolder) > 0 Then
        If FSO.FolderExists(m_strTempFolder) Then FSO.DeleteFolder StripSlash(m_strTempFolder), True
    End If
End Sub


Public Sub TestQueueFileResultCompletesAndDeletesFile()

    Dim cWorker As clsWorker
    Dim cJob As clsJob
    Dim strFile As String

    Set cWorker = New clsWorker
    strFile = WriteTokenFile(EnvelopeToken(True))
    Set cJob = cWorker.QueueFileResultJob("lifecycle-complete", "CheckDatabaseAccessible", strFile)
    TestAssert Not cJob Is Nothing, "job was queued"
    cWorker.PollJobResults

    TestAssert cJob.Result = True, "an accessible envelope completed as accessible"
    TestAssert Not cWorker.Queue.Exists(cJob.KeyHash), "queue entry removed"

    ' BOTH FILES, because a job now owns two. Asserting only on the reservation would
    ' let an orphaned ready file accumulate unnoticed -- one per job, and the next job
    ' on a reused scratch path would see a finished result that was not its own.
    TestAssert Not FSO.FileExists(strFile), "the reservation is deleted after completion"
    TestAssert Not FSO.FileExists(strFile & RESULT_READY_SUFFIX), _
        "and so is the published result"

End Sub


Public Sub TestQueueFileResultUnknownCompletes()

    Dim cWorker As clsWorker
    Dim cJob As clsJob
    Dim strFile As String

    Set cWorker = New clsWorker
    strFile = WriteTokenFile(EnvelopeToken(Empty))
    Set cJob = cWorker.QueueFileResultJob("lifecycle-unknown", "CheckDatabaseAccessible", strFile)
    cWorker.PollJobResults

    TestAssert IsEmpty(cJob.Result), "a null verdict completes as Empty"
    TestAssert Not cWorker.Queue.Exists(cJob.KeyHash), "queue entry removed after unknown"

End Sub


Public Sub TestQueueFileResultIgnoresPartialContent()

    Dim cWorker As clsWorker
    Dim cJob As clsJob
    Dim strFile As String

    Set cWorker = New clsWorker
    strFile = WriteTokenFile("{""id"":""check_db_acce")
    Set cJob = cWorker.QueueFileResultJob("lifecycle-partial", "CheckDatabaseAccessible", strFile)
    cWorker.PollJobResults

    TestAssert IsEmpty(cJob.Result), "partial content is not a verdict"
    TestAssert cWorker.Queue.Exists(cJob.KeyHash), "job stays queued for retry"

    ' THE READY FILE, NOT THE RESERVATION. The reservation exists from dispatch, so
    ' asserting on it would pass regardless of what the poller did. The claim worth
    ' making is that the PUBLISHED result survives until it can be parsed.
    TestAssert FSO.FileExists(strFile & RESULT_READY_SUFFIX), _
        "the published file is kept until a complete envelope arrives"

    ' The worker's second write lands where the worker publishes.
    WriteFile EnvelopeToken(False), strFile & RESULT_READY_SUFFIX
    cWorker.PollJobResults
    TestAssert Not IsEmpty(cJob.Result), "a verdict was actually parsed"
    TestAssert cJob.Result = False, "the later complete envelope is accepted"
    TestAssert Not cWorker.Queue.Exists(cJob.KeyHash), "queue cleared after the real envelope"

End Sub


Public Sub TestDuplicateEnqueueLeavesFirstJob()

    Dim cWorker As clsWorker
    Dim cFirst As clsJob
    Dim cSecond As clsJob
    Dim strFile As String

    Set cWorker = New clsWorker
    strFile = WriteTokenFile(vbNullString)
    Set cFirst = cWorker.QueueFileResultJob("lifecycle-dup", "CheckDatabaseAccessible", strFile)
    Set cSecond = cWorker.QueueFileResultJob("lifecycle-dup", "CheckDatabaseAccessible", strFile)

    TestAssert Not cFirst Is Nothing, "first enqueue succeeds"
    TestAssert cSecond Is Nothing, "duplicate key is rejected without replacing the first"
    TestAssert cWorker.Queue.Count = 1, "only one job is queued"

End Sub


Public Sub TestExpireJobIgnoresLatePublication()

    Dim cWorker As clsWorker
    Dim cExpired As clsJob
    Dim cLater As clsJob
    Dim strExpired As String
    Dim strLater As String

    Set cWorker = New clsWorker
    strExpired = WriteTokenFile(vbNullString)
    Set cExpired = cWorker.QueueFileResultJob("lifecycle-late", "CheckDatabaseAccessible", strExpired)
    cWorker.ExpireJob cExpired

    TestAssert Not cWorker.Queue.Exists(cExpired.KeyHash), "expired job left the queue"
    TestAssert Not FSO.FileExists(strExpired), "reserved file deleted on expire"

    ' Simulate a late worker write to the old path after expiry.
    WriteFile "1", strExpired

    strLater = WriteTokenFile(vbNullString)
    Set cLater = cWorker.QueueFileResultJob("lifecycle-later", "CheckDatabaseAccessible", strLater)
    cWorker.PollJobResults

    TestAssert IsEmpty(cLater.Result), "later job is not completed by the stale file"
    TestAssert cWorker.Queue.Exists(cLater.KeyHash), "later job is still waiting on its own file"
    TestAssert cWorker.Queue.Count = 1, "expired job was not resurrected"

    cWorker.ExpireJob cLater
    If FSO.FileExists(strExpired) Then DeleteFile strExpired

End Sub


Public Sub TestReserveJobResultFileIsExclusive()

    Dim cWorker As clsWorker
    Dim strFirst As String
    Dim strSecond As String

    Set cWorker = New clsWorker
    strFirst = cWorker.ReserveJobResultFile("CheckDatabaseAccessible")
    strSecond = cWorker.ReserveJobResultFile("CheckDatabaseAccessible")

    TestAssert Len(strFirst) > 0, "first reservation produced a path"
    TestAssert Len(strSecond) > 0, "second reservation produced a path"
    TestAssert strFirst <> strSecond, "reservations do not share a name"
    TestAssert FSO.FileExists(strFirst), "first path was created exclusively"
    TestAssert FSO.FileExists(strSecond), "second path was created exclusively"

    DeleteFile strFirst
    DeleteFile strSecond

End Sub


Public Sub TestIsDatabaseAccessibleFileChannelCompletes()

    Dim cWorker As clsWorker
    Dim varResult As Variant

    If Not modInstall.UseWorker Then
        Set cWorker = New clsWorker
        varResult = cWorker.IsDatabaseAccessible
        TestAssert IsEmpty(varResult), "disabled worker returns Empty without launching"
        Exit Sub
    End If

    Set cWorker = New clsWorker

    ' A DATABASE THE OUT-OF-PROCESS ENGINE CANNOT READ IS A LEGITIMATE UNKNOWN, and on
    ' this machine it is the ordinary case rather than a corner: the add-in itself is a
    ' 16.7 file, so a suite running inside it takes this branch.
    '
    ' Asserted as a SKIP WITHOUT A LAUNCH, not merely as Empty. Before the guard moved
    ' into IsDatabaseAccessible this test launched the worker, collected a
    ' guaranteed-wrong 3956 and waited out the entire ten-second timeout -- so "Empty"
    ' alone would have passed against the slow, wrong path as readily as the fast,
    ' correct one. The duration is the assertion that tells them apart.
    If Not cWorker.CurrentDatabaseFormatIsReadableOutOfProcess Then

        Dim dblStart As Double
        dblStart = Timer
        varResult = cWorker.IsDatabaseAccessible

        TestAssert IsEmpty(varResult), "an unreadable format reports unknown, never a verdict"
        TestAssert cWorker.Queue.Count = 0, "and nothing was queued"
        TestAssert Timer - dblStart < 1, "and it returned without launching the worker"

        Exit Sub

    End If

    varResult = cWorker.IsDatabaseAccessible
    TestAssert Not IsEmpty(varResult), "probe returned a verdict through the file channel"
    TestAssert varResult = True Or varResult = False, "verdict is 1 or 0"
    TestAssert cWorker.Queue.Count = 0, "queue is empty after the probe"

End Sub


' The published envelope, for fixtures that need a real verdict. Named for what it
' replaces: these tests used to write a single character, and the file they write is
' still the same channel.
'
' varAccessible: True, False, or Empty for the null (unknown) case.
Private Function EnvelopeToken(varAccessible As Variant) As String

    With New clsConcat
        .Add "{""id"":""check_db_accessible"",""success"":true"
        .Add ",""error_type"":null,""error_message"":null,""user_action"":null"
        .Add ",""accessible"":"
        If IsEmpty(varAccessible) Then
            .Add "null"
        Else
            .Add IIf(CBool(varAccessible), "true", "false")
        End If
        .Add ",""reason"":""""}"
        EnvelopeToken = .GetStr
    End With

End Function


'---------------------------------------------------------------------------------------
' Procedure : WriteTokenFile
' Purpose   : Stand in for a finished worker, returning the RESERVATION path -- what a
'           : caller holds and what the poller is handed.
'           :
'           : The token goes to the READY path, because that is where a real worker
'           : publishes. The reservation stays empty, exactly as dispatch leaves it.
'           : A fixture writing its verdict to the reservation would be simulating a
'           : worker that no longer exists, and its assertions would then pass or fail
'           : for reasons unconnected to the code under test.
'---------------------------------------------------------------------------------------
'
Private Function WriteTokenFile(strToken As String) As String

    Dim strReservation As String

    strReservation = m_strTempFolder & PathSep & UniqueHashSuffix("worker-result") & ".result"

    ' WriteFile deletes the path when the text is empty; keep a non-verdict
    ' placeholder so PollJobResults can observe the reservation exists.
    WriteFile " ", strReservation

    If Len(strToken) = 0 Then
        WriteFile " ", strReservation & RESULT_READY_SUFFIX
    Else
        WriteFile strToken, strReservation & RESULT_READY_SUFFIX
    End If

    WriteTokenFile = strReservation

End Function


Public Sub TestTimeoutSeverityWarnsOnlyForTheAccessibilityCheck()

    Dim cWorker As clsWorker
    Dim varAction As Variant
    Dim strName As String

    Set cWorker = New clsWorker

    ' THE ONE ACTION WHOSE CALLER HAS AN ANSWER FOR "NO ANSWER".
    '
    ' A build that cannot learn whether other clients can open the database reopens it
    ' in shared mode, which is always safe, and says so in its own warning. Logging the
    ' timeout as an error as well counted a diagnostic against a build that succeeded.
    TestAssert cWorker.TimeoutSeverity("CheckDatabaseAccessible") = eelWarning, _
        "a timed-out accessibility check is a warning: its caller reopens the database instead"

    ' Every other action's result is the work itself, so losing it is still an error --
    ' and so is anything this class does not know, or the whole queue.
    For Each varAction In Array("SaveVbaProject", "Uninstall", "BuildAndInstall", _
        "InstallAddIn", "All", "NoSuchAction", vbNullString)
        strName = IIf(Len(varAction) = 0, "(no name)", CStr(varAction))
        TestAssert cWorker.TimeoutSeverity(CStr(varAction)) = eelError, _
            "a timed-out " & strName & " job is still an error"
    Next varAction

End Sub


Public Sub TestAnExpiredAccessibilityCheckLogsAWarningNotAnError()

    Dim cWorker As clsWorker
    Dim cJob As clsJob
    Dim lngErrors As Long
    Dim lngWarnings As Long

    ' A job already past its own deadline, with no verdict on disk: the per-job
    ' timeout inside WaitForQueue is the path that expires it.
    Set cWorker = New clsWorker
    Set cJob = cWorker.QueueFileResultJob("lifecycle-expired", "CheckDatabaseAccessible", _
        WriteTokenFile(vbNullString), 0)
    TestAssert Not cJob Is Nothing, "job was queued, already past its deadline"

    lngErrors = Log.ErrorCount
    lngWarnings = Log.WarningCount
    cWorker.WaitForQueue 5, "CheckDatabaseAccessible", 0.05

    TestAssert Not cWorker.Queue.Exists(cJob.KeyHash), "the expired job left the queue"
    TestAssert IsEmpty(cJob.Result), "its result is still unknown, for the caller to decide"
    TestAssert Log.ErrorCount = lngErrors, "no error was logged for the timeout"
    TestAssert Log.WarningCount = lngWarnings + 1, "one warning was"

End Sub


Public Sub TestAQueueTimeoutWaitingOnTheAccessibilityCheckLogsAWarning()

    Dim cWorker As clsWorker
    Dim cJob As clsJob
    Dim lngErrors As Long
    Dim lngWarnings As Long

    ' THE OTHER TIMEOUT. A job whose own deadline is still far off, and a wait that
    ' gives up first: the overall "timed out waiting for job queue" path, which must
    ' follow the same rule when the wait is for this action alone.
    Set cWorker = New clsWorker
    Set cJob = cWorker.QueueFileResultJob("lifecycle-wait", "CheckDatabaseAccessible", _
        WriteTokenFile(vbNullString), 60)
    TestAssert Not cJob Is Nothing, "job was queued with a distant deadline"

    lngErrors = Log.ErrorCount
    lngWarnings = Log.WarningCount
    cWorker.WaitForQueue 0.2, "CheckDatabaseAccessible", 0.05

    TestAssert Not cWorker.Queue.Exists(cJob.KeyHash), "the abandoned job was expired"
    TestAssert Log.ErrorCount = lngErrors, "no error was logged for the wait"
    TestAssert Log.WarningCount = lngWarnings + 1, "one warning was"

End Sub
