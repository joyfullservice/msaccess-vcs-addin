VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsTestWorkerLaunch"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'---------------------------------------------------------------------------------------
' Module    : clsTestWorkerLaunch
' Author    : bclothier
' Date      : 9/11/2026
' Purpose   : Tests for the worker launch and result contract after moving background
'           : jobs from the extracted VBScript helper to a compiled worker executable.
'           :
'           : Kept separate from clsTestWorkerLifecycle on purpose. That class still
'           : encodes the VBScript-era single-token result file ("1"/"0"/"U") and is
'           : correct until the implementation replaces it; these tests encode the
'           : envelope contract that replaces it. Two classes make the changeover
'           : legible in one diff instead of hiding it inside edits to passing tests.
'---------------------------------------------------------------------------------------
Option Compare Database
Option Explicit
'@Folder("Tests.Infrastructure")
'@Tag("unit")

Private m_strTempFolder As String


Private Sub Class_Initialize()
    m_strTempFolder = GetTempFolder("vcs_worker_launch")
End Sub


'---------------------------------------------------------------------------------------
' Procedure : RequestPathFromCommand
' Purpose   : The request file a --job command points at.
'           :
'           : Parsed out of the command rather than rebuilt here. A helper that
'           : recomputed the path would agree with its own arithmetic and keep agreeing
'           : after the command stopped naming the file it writes.
'---------------------------------------------------------------------------------------
'
Private Function RequestPathFromCommand(strCmd As String) As String

    Dim lngStart As Long
    Dim lngEnd As Long

    lngStart = InStr(1, strCmd, "--job """, vbTextCompare)
    If lngStart = 0 Then Exit Function
    lngStart = lngStart + Len("--job """)
    lngEnd = InStr(lngStart, strCmd, """")
    If lngEnd <= lngStart Then Exit Function

    RequestPathFromCommand = Mid$(strCmd, lngStart, lngEnd - lngStart)

End Function


'---------------------------------------------------------------------------------------
' Procedure : RequestFromCommand
' Purpose   : The request JSON a --job command points at, or an empty string if there
'           : is no such file. Empty is returned rather than raising so the caller can
'           : assert on it and say what was missing.
'---------------------------------------------------------------------------------------
'
Private Function RequestFromCommand(strCmd As String) As String

    Dim strPath As String

    strPath = RequestPathFromCommand(strCmd)
    If Len(strPath) = 0 Then Exit Function
    If Not FSO.FileExists(strPath) Then Exit Function

    RequestFromCommand = ReadFile(strPath)

End Function


'---------------------------------------------------------------------------------------
' Procedure : JsonPath
' Purpose   : A Windows path as it appears INSIDE JSON, where every backslash is
'           : doubled. Comparing a raw path against the request would fail for a reason
'           : that has nothing to do with the requirement under test.
'---------------------------------------------------------------------------------------
'
Private Function JsonPath(strPath As String) As String
    JsonPath = Replace(strPath, "\", "\\")
End Function


'---------------------------------------------------------------------------------------
' Procedure : TestWorkerCommandNamesBinaryNotScriptHost
' Purpose   : The add-in must not generate, write or execute .vbs files, and must not
'           : invoke wscript/cscript. An extracted script trips endpoint protection on
'           : locked-down machines (#727), and a background job should not depend on a
'           : scripting host being enabled at all.
'           :
'           : Asserted against the command STRING rather than by launching. A test that
'           : launched and then looked for a running wscript would pass just as happily
'           : when the launch failed outright.
'---------------------------------------------------------------------------------------
'
Public Sub TestWorkerCommandNamesBinaryNotScriptHost()

    Dim cWorker As clsWorker
    Dim strCmd As String

    Set cWorker = New clsWorker
    strCmd = cWorker.BuildWorkerCommand("req1-key", "CheckDatabaseAccessible")

    TestAssert Len(strCmd) > 0, "a launch command is produced"
    TestAssert InStr(1, strCmd, "wscript", vbTextCompare) = 0, "no wscript in the command"
    TestAssert InStr(1, strCmd, "cscript", vbTextCompare) = 0, "no cscript in the command"
    TestAssert InStr(1, strCmd, ".vbs", vbTextCompare) = 0, "no .vbs in the command"
    TestAssert InStr(1, strCmd, "MSAccessVCSWorker", vbTextCompare) > 0, _
        "the worker binary is named in the command"

End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestWorkerCommandTargetsCurrentDatabase
' Purpose   : The job must run against the CURRENT database, so it cannot accidentally
'           : target CodeDB.
'           :
'           : Worth a dedicated test because the failure is silent: the job would still
'           : succeed, having operated on the add-in instead of the user's file. There
'           : is no error to notice -- only a correct-looking answer about the wrong
'           : file.
'           :
'           : The path used to be the first positional argument on the command line.
'           : The binary reads it from the request file instead, so that is where this
'           : now looks. The requirement is unchanged; only its address moved.
'---------------------------------------------------------------------------------------
'
Public Sub TestWorkerCommandTargetsCurrentDatabase()

    Dim cWorker As clsWorker
    Dim strCmd As String
    Dim strRequest As String

    Set cWorker = New clsWorker
    strCmd = cWorker.BuildWorkerCommand("req10-key", "CheckDatabaseAccessible")
    strRequest = RequestFromCommand(strCmd)

    TestAssert Len(strRequest) > 0, "the command's request file was written and read back"
    TestAssert InStr(1, strRequest, JsonPath(CurrentProject.FullName), vbTextCompare) > 0, _
        "the current database path is passed to the worker"

    ' Asserted explicitly rather than inferred from the line above. When the add-in
    ' is itself the current database the two paths are equal and the first assertion
    ' would pass for the wrong reason -- so this only means anything when they differ,
    ' and it is skipped honestly when they do not.
    If StrComp(CurrentProject.FullName, CodeProject.FullName, vbTextCompare) <> 0 Then
        TestAssert InStr(1, strRequest, JsonPath(CodeProject.FullName), vbTextCompare) = 0, _
            "the add-in's own path is NOT what the job targets"
    End If

    DeleteFile RequestPathFromCommand(strCmd)

End Sub

'---------------------------------------------------------------------------------------
' Procedure : TestWorkerCommandIncludesJobParameters
' Purpose   : A job's own arguments must survive into the request the worker reads.
'           :
'           : This one was originally written passing a hand-built array straight to
'           : BuildWorkerCommand, and it PASSED while the real path was broken -- the
'           : caller receives its arguments as a ParamArray, and forwarding one on to
'           : another procedure does not reliably carry its contents. The test proved
'           : the seam worked when called the way no caller calls it.
'           :
'           : It then asserted the POSITIONAL command line the VBScript worker took.
'           : The binary has no positional mode -- its only interface is
'           : --job <requestfile> -- so the assertion is now made against the REQUEST
'           : FILE the command points at, which is where a job's inputs actually live.
'           :
'           : The failure it guards against is unchanged and still silent: the command
'           : still launches and still names the right database, it merely omits the
'           : result file, so the job runs with nowhere to report and the caller waits
'           : out its entire timeout.
'---------------------------------------------------------------------------------------
'
Public Sub TestWorkerCommandIncludesJobParameters()

    Dim cWorker As clsWorker
    Dim strCmd As String
    Dim strRequestFile As String
    Dim strRequest As String

    Set cWorker = New clsWorker
    strCmd = cWorker.BuildWorkerCommand("param-key", "CheckDatabaseAccessible", _
        " ""C:\Temp\probe-marker.result""")

    TestAssert InStr(1, strCmd, "--job", vbTextCompare) > 0, _
        "the command points the worker at a request file"

    strRequestFile = RequestPathFromCommand(strCmd)
    TestAssert Len(strRequestFile) > 0, "the request path is quoted in the command"
    TestAssert FSO.FileExists(strRequestFile), "the request file was actually written"
    strRequest = ReadFile(strRequestFile)

    TestAssert InStr(1, strRequest, "probe-marker.result", vbTextCompare) > 0, _
        "the job's result file reaches the worker"
    TestAssert InStr(1, strRequest, """result_file""", vbTextCompare) > 0, _
        "and it arrives in the field the worker reads it from"

    ' The quoting the old command line required must not survive into the JSON: a
    ' path wrapped in literal quote characters is a different path, and the worker
    ' would report the file missing rather than write to it.
    TestAssert InStr(1, strRequest, "\""C:", vbTextCompare) = 0, _
        "the path is not double-quoted inside the request"

    DeleteFile strRequestFile

End Sub

'---------------------------------------------------------------------------------------
' Procedure : TestEnvelopeSuccessCompletesAsAccessible
' Purpose   : The worker executable publishes a JSON envelope, not the single-character
'           : token file the VBScript helper wrote.
'---------------------------------------------------------------------------------------
'
Public Sub TestEnvelopeSuccessCompletesAsAccessible()

    Dim cWorker As clsWorker
    Dim cJob As clsJob
    Dim strFile As String

    Set cWorker = New clsWorker
    strFile = WriteResultFile(EnvelopeJson(True, True, vbNullString))
    Set cJob = cWorker.QueueFileResultJob("envelope-ok", "CheckDatabaseAccessible", strFile)
    cWorker.PollJobResults

    TestAssert cJob.Result = True, "payload 1 completes as accessible"
    TestAssert Not cWorker.Queue.Exists(cJob.KeyHash), "queue entry removed"

    ' BOTH FILES, because a job now owns two. Asserting only on the reservation would
    ' let an orphaned ready file accumulate unnoticed -- one per job, in the user's
    ' roaming profile, and the next job on a reused scratch path would see a finished
    ' result that was not its own.
    TestAssert Not FSO.FileExists(strFile), "the reservation is deleted after completion"
    TestAssert Not FSO.FileExists(strFile & RESULT_READY_SUFFIX), _
        "and so is the published result"

End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestEnvelopeFailureCompletesAsUnknown
' Purpose   : A failed job completes with an UNKNOWN verdict, never a False one.
'           :
'           : This is the gain over the old "U" token: the envelope carries why the job
'           : failed, so the caller can log a cause instead of an absence. Collapsing a
'           : failure to False would be worse than unknown -- it would look like a
'           : definite answer.
'---------------------------------------------------------------------------------------
'
Public Sub TestEnvelopeFailureCompletesAsUnknown()

    Dim cWorker As clsWorker
    Dim cJob As clsJob
    Dim strFile As String

    Set cWorker = New clsWorker
    strFile = WriteResultFile(EnvelopeJson(False, Empty, "the database could not be opened"))
    Set cJob = cWorker.QueueFileResultJob("envelope-fail", "CheckDatabaseAccessible", strFile)
    cWorker.PollJobResults

    ' These two must be read together. IsEmpty alone would also hold if the envelope
    ' had not been parsed at all, so the queue assertion is what distinguishes "the
    ' worker reported a failure" from "nothing was understood".
    TestAssert IsEmpty(cJob.Result), "a failed job is unknown, never False"
    TestAssert Not cWorker.Queue.Exists(cJob.KeyHash), "a reported failure completes the job"

End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestPartialEnvelopeIsNotAVerdict
' Purpose   : A half-written file must never be read as an answer.
'           :
'           : The worker writes to a temporary name and renames into place, so a reader
'           : should never see a partial file -- but the reader must not depend on the
'           : writer being careful. This preserves the safety the token-era test had.
'---------------------------------------------------------------------------------------
'
Public Sub TestPartialEnvelopeIsNotAVerdict()

    Dim cWorker As clsWorker
    Dim cJob As clsJob
    Dim strFile As String

    Set cWorker = New clsWorker
    strFile = WriteResultFile("{""id"":""check_db_acce")
    Set cJob = cWorker.QueueFileResultJob("envelope-partial", "CheckDatabaseAccessible", strFile)
    cWorker.PollJobResults

    TestAssert IsEmpty(cJob.Result), "truncated JSON is not a verdict"
    TestAssert cWorker.Queue.Exists(cJob.KeyHash), "job stays queued for retry"

    ' THE READY FILE, NOT THE RESERVATION. The reservation exists from dispatch and
    ' would satisfy this assertion no matter what the poller did -- it would pass
    ' forever while proving nothing. What this test cares about is that the PUBLISHED
    ' result is left alone until it can be parsed.
    TestAssert FSO.FileExists(strFile & RESULT_READY_SUFFIX), _
        "the published file is kept until a complete envelope arrives"

    ' The worker's second write lands where the worker publishes.
    WriteFile EnvelopeJson(True, False, vbNullString), strFile & RESULT_READY_SUFFIX
    cWorker.PollJobResults

    ' Not-Empty is asserted separately and FIRST. In VBA an Empty variant compares
    ' equal to False, so "Result = False" on its own is true both when the verdict is
    ' genuinely False and when nothing was parsed at all -- it would pass forever
    ' while proving nothing.
    TestAssert Not IsEmpty(cJob.Result), "a verdict was actually parsed"
    TestAssert cJob.Result = False, "the later complete envelope is accepted"
    TestAssert Not cWorker.Queue.Exists(cJob.KeyHash), "queue cleared after a real verdict"

End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestConcurrentJobsDoNotCollide
' Purpose   : Concurrent jobs. Two distinct jobs hold separate queue entries and
'           : separate result files, and completing one must not disturb the other.
'---------------------------------------------------------------------------------------
'
Public Sub TestConcurrentJobsDoNotCollide()

    Dim cWorker As clsWorker
    Dim cFirst As clsJob
    Dim cSecond As clsJob
    Dim strFileA As String
    Dim strFileB As String

    Set cWorker = New clsWorker
    strFileA = WriteResultFile("{""id"":""pending")
    strFileB = WriteResultFile(EnvelopeJson(True, True, vbNullString))

    Set cFirst = cWorker.QueueFileResultJob("concurrent-a", "CheckDatabaseAccessible", strFileA)
    Set cSecond = cWorker.QueueFileResultJob("concurrent-b", "CheckDatabaseAccessible", strFileB)
    TestAssert cWorker.Queue.Count = 2, "two distinct jobs coexist in the queue"

    cWorker.PollJobResults

    TestAssert cSecond.Result = True, "the completed job returns its own verdict"
    TestAssert Not cWorker.Queue.Exists(cSecond.KeyHash), "the completed job left the queue"
    TestAssert IsEmpty(cFirst.Result), "the incomplete job is untouched by its neighbour"
    TestAssert cWorker.Queue.Exists(cFirst.KeyHash), "the incomplete job is still queued"

End Sub


'---------------------------------------------------------------------------------------
' Procedure : EnvelopeJson
' Purpose   : Build the result envelope the worker executable publishes.
'           :
'           : Written out longhand here rather than produced by the add-in's own
'           : serialiser on purpose: a fixture built by the code under test agrees with
'           : that code by construction, and would keep agreeing after a change that
'           : broke every real caller.
'           :
'           : THE VERDICT IS A TYPED TRI-STATE, NOT A TOKEN. An earlier version of this
'           : fixture carried "payload":"1" / "0" / "U" -- the single-character channel
'           : wrapped in an envelope, which still required the caller to know that "1"
'           : meant accessible and "U" meant unknown. The worker publishes
'           : "accessible": true / false / null instead, so unknown is not expressible
'           : as a verdict at all, and a "reason" travels with it saying why. That
'           : distinction is the whole point of the probe: a failure must never be
'           : readable as a definite False.
'           :
'           : varAccessible: True, False, or Empty for the null (unknown) case.
'---------------------------------------------------------------------------------------
'
Private Function EnvelopeJson(blnSuccess As Boolean, varAccessible As Variant, _
    strReason As String) As String

    With New clsConcat
        .Add "{""id"":""check_db_accessible"",""success"":"
        .Add IIf(blnSuccess, "true", "false")
        .Add ",""error_type"":"
        .Add IIf(blnSuccess, "null", """runtime_error""")
        .Add ",""error_message"":"
        .Add IIf(blnSuccess, "null", """" & strReason & """")
        .Add ",""user_action"":null,""accessible"":"
        ' Empty is the unknown case and must serialise as JSON null, never as the
        ' string "Empty" -- which would parse as an unrecognised value and, worse,
        ' could be mistaken for a verdict by a lenient reader.
        If IsEmpty(varAccessible) Then
            .Add "null"
        Else
            .Add IIf(CBool(varAccessible), "true", "false")
        End If
        .Add ",""reason"":"""
        .Add strReason
        .Add """}"
        EnvelopeJson = .GetStr
    End With

End Function


'---------------------------------------------------------------------------------------
' Procedure : WriteResultFile
' Purpose   : Stand in for a worker that has finished a job, and return the RESERVATION
'           : path -- which is what a caller holds and what the poller is given.
'           :
'           : THE CONTENT GOES TO THE READY PATH, because that is where a real worker
'           : publishes. The reservation is created empty and left that way, exactly as
'           : dispatch leaves it: it owns the job's name and is never written to again.
'           :
'           : A fixture that wrote its verdict to the reservation would be simulating a
'           : worker that no longer exists. Every assertion built on it would pass or
'           : fail for reasons unrelated to the code under test -- which is what happened
'           : when the ready path was introduced and these fixtures were not moved with
'           : it: sixteen assertions failed while the product was working correctly.
'---------------------------------------------------------------------------------------
'
Private Function WriteResultFile(strContent As String) As String

    Dim strReservation As String

    strReservation = m_strTempFolder & PathSep & UniqueHashSuffix("worker-launch") & ".result"

    ' The empty reservation, as dispatch creates it. Written with a space because
    ' WriteFile deletes the path when given an empty string, and the poller has to be
    ' able to observe that the reservation exists.
    WriteFile " ", strReservation

    ' The verdict, where a worker would publish it.
    If Len(strContent) = 0 Then
        WriteFile " ", strReservation & RESULT_READY_SUFFIX
    Else
        WriteFile strContent, strReservation & RESULT_READY_SUFFIX
    End If

    WriteResultFile = strReservation

End Function


'---------------------------------------------------------------------------------------
' Procedure : TestUninstallIsRoutedToTheWorker
' Purpose   : The uninstall action must reach the compiled worker, not the helper script.
'           :
'           : Asserted on the COMMAND rather than on a mapping function, because the
'           : mapping is private and a test calling it directly would prove the table
'           : agrees with itself while the call site still routed to wscript.
'---------------------------------------------------------------------------------------
'
Public Sub TestUninstallIsRoutedToTheWorker()

    Dim cWorker As clsWorker
    Dim strCmd As String

    Set cWorker = New clsWorker
    strCmd = cWorker.BuildWorkerCommand("uninstall-route", "Uninstall", _
        " """ & CodeProject.FullName & """")

    TestAssert InStr(1, strCmd, "--job", vbTextCompare) > 0, _
        "uninstall is dispatched as a worker job"
    TestAssert InStr(1, strCmd, "wscript", vbTextCompare) = 0, _
        "and no longer launches the script host"

    DeleteFile RequestPathFromCommand(strCmd)

End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestUninstallTargetsTheAddInNotTheCurrentDatabase
' Purpose   : THE ONE JOB WHOSE TARGET IS THE ADD-IN ITSELF.
'           :
'           : Every other job acts on the database the user has open, and the request
'           : builder hardcoded that. Uninstall must delete the ADD-IN -- so a request
'           : built the usual way would name the user's own database as the file to
'           : remove.
'           :
'           : This is the assertion most worth having, because the mistake is invisible
'           : in the ordinary case: when the add-in is itself the current database the
'           : two paths are equal and a wrong implementation passes. The test is
'           : therefore only meaningful when they differ, and says so rather than
'           : pretending to cover the case it cannot reach.
'---------------------------------------------------------------------------------------
'
Public Sub TestUninstallTargetsTheAddInNotTheCurrentDatabase()

    Dim cWorker As clsWorker
    Dim strCmd As String
    Dim strRequest As String

    Set cWorker = New clsWorker
    strCmd = cWorker.BuildWorkerCommand("uninstall-target", "Uninstall", _
        " """ & CodeProject.FullName & """")
    strRequest = RequestFromCommand(strCmd)

    TestAssert Len(strRequest) > 0, "the uninstall request file was written and read back"
    TestAssert InStr(1, strRequest, JsonPath(CodeProject.FullName), vbTextCompare) > 0, _
        "the add-in's own path is what the uninstall job targets"

    ' Only separable when the two differ. Skipped honestly rather than asserted
    ' vacuously: with the add-in open as the current database, any implementation
    ' passes this and the test would be reporting agreement with itself.
    If StrComp(CurrentProject.FullName, CodeProject.FullName, vbTextCompare) <> 0 Then
        TestAssert InStr(1, strRequest, JsonPath(CurrentProject.FullName), vbTextCompare) = 0, _
            "the user's current database is NOT what gets deleted"
    End If

    DeleteFile RequestPathFromCommand(strCmd)

End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestInstallAddInIsRoutedToTheWorker
' Purpose   : With the background worker on, the Install button's install runs in the
'           : worker, through the same routine as the rebuild. Asserted on the
'           : COMMAND and the REQUEST, for the reason TestUninstallIsRoutedToTheWorker
'           : gives: the mapping is private, and agreeing with itself proves nothing.
'---------------------------------------------------------------------------------------
'
Public Sub TestInstallAddInIsRoutedToTheWorker()

    Dim cWorker As clsWorker
    Dim strCmd As String

    Set cWorker = New clsWorker
    strCmd = cWorker.BuildWorkerCommand("install-route", "InstallAddIn", _
        " """ & CodeProject.FullName & """")

    TestAssert InStr(1, strCmd, "--job", vbTextCompare) > 0, _
        "the install is dispatched as a worker job"
    TestAssert InStr(1, RequestFromCommand(strCmd), """install_addin""", vbTextCompare) > 0, _
        "and the request names the install_addin job"

    DeleteFile RequestPathFromCommand(strCmd)

End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestInstallerBatchFileIsGone
' Purpose   : The reopen after install moved to the worker. OpenAddinFile wrote
'           : a .cmd that polled with ping in a visible console; nothing may write or
'           : shell one now. A source assertion, as TestMigratedJobCallersReserveAResultFile
'           : explains: running the installer from a test would replace the add-in that
'           : is running the suite.
'---------------------------------------------------------------------------------------
'
Public Sub TestInstallerBatchFileIsGone()

    Dim strSource As String

    strSource = ProcedureSource("modInstall", vbNullString)
    TestAssert Len(strSource) > 0, "modInstall's source was read"
    TestAssert Len(ProcedureSource("modInstall", "OpenAddinFile")) = 0, _
        "OpenAddinFile no longer exists"
    TestAssert InStr(1, strSource, "Shell strScriptFile", vbTextCompare) = 0, _
        "no installer batch file is shelled"

End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestUninstallAsksToBeReportedOnScreen
' Purpose   : The uninstall closes the session that asked for it, so nothing is left
'           :   with a user to report the outcome. The request therefore carries
'           :   permission for the worker to report on its behalf.
'           :
'           : The add-in's only uninstall caller is a button, so this path is always
'           : interactive -- and it is the ONLY path that sets the flag. Any other
'           : caller gets the silent default, which is what keeps a modal dialog off a
'           : machine with nobody to dismiss it.
'---------------------------------------------------------------------------------------
'
Public Sub TestUninstallAsksToBeReportedOnScreen()

    Dim cWorker As clsWorker
    Dim strCmd As String
    Dim strRequest As String

    Set cWorker = New clsWorker
    strCmd = cWorker.BuildWorkerCommand("uninstall-notify", "Uninstall", _
        " """ & CodeProject.FullName & """")
    strRequest = RequestFromCommand(strCmd)

    TestAssert InStr(1, strRequest, """notify""", vbTextCompare) > 0, _
        "the request carries the notify field"
    TestAssert InStr(1, strRequest, "true", vbTextCompare) > 0, _
        "and the uninstall asks to be reported, because its caller will be gone"

    DeleteFile RequestPathFromCommand(strCmd)

End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestOtherJobsStaySilent
' Purpose   : THE NEGATIVE CONTROL FOR THE FLAG, and the reason the test above means
'           :   anything.
'           :
'           : If every request carried notify:true, the assertion that uninstall does
'           : would pass for a build that set it unconditionally -- and every job would
'           : then be able to raise a dialog in a process with no interactive user,
'           : which does not fail a job but HANGS it.
'---------------------------------------------------------------------------------------
'
Public Sub TestOtherJobsStaySilent()

    Dim cWorker As clsWorker
    Dim strCmd As String
    Dim strRequest As String

    Set cWorker = New clsWorker
    strCmd = cWorker.BuildWorkerCommand("silent-key", "CheckDatabaseAccessible")
    strRequest = RequestFromCommand(strCmd)

    TestAssert Len(strRequest) > 0, "the request file was written and read back"
    TestAssert InStr(1, strRequest, """notify"":true", vbTextCompare) = 0, _
        "an ordinary job does not ask the worker to show anything"

    DeleteFile RequestPathFromCommand(strCmd)

End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestSaveVbaProjectStillTargetsTheCurrentDatabase
' Purpose   : Guards the change above from overreaching.
'           :
'           : Uninstall needed the request's target to become variable. The risk in
'           : making it variable is that it moves for jobs that were correct -- and
'           : SaveVbaProject pointed at the add-in instead of the user's project would
'           : save the wrong thing and report success for it.
'---------------------------------------------------------------------------------------
'
Public Sub TestSaveVbaProjectStillTargetsTheCurrentDatabase()

    Dim cWorker As clsWorker
    Dim strCmd As String
    Dim strRequest As String

    Set cWorker = New clsWorker
    strCmd = cWorker.BuildWorkerCommand("save-target", "SaveVbaProject")
    strRequest = RequestFromCommand(strCmd)

    TestAssert Len(strRequest) > 0, "the request file was written and read back"
    TestAssert InStr(1, strRequest, JsonPath(CurrentProject.FullName), vbTextCompare) > 0, _
        "the save job still targets the database the user has open"

    DeleteFile RequestPathFromCommand(strCmd)

End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestMigratedJobCallersReserveAResultFile
' Purpose   : EVERY CALLER OF A MIGRATED JOB MUST RESERVE A RESULT FILE, and this
'           :   asserts it of the CALLERS rather than of the plumbing.
'           :
'           : THIS IS THE TEST THAT WAS MISSING WHEN A REAL DEFECT SHIPPED. Two green
'           : layers surrounded the gap and neither could see it. The unit tests assert
'           : that a result file reaches the worker WHEN A CALLER PASSES ONE. The
'           : integration probe builds its own request by hand, so it exercises the job
'           : while bypassing the add-in code that builds requests. Whether the real
'           : caller passes one belonged to neither, and Run_SaveVbaProject did not.
'           :
'           : The symptom is silent and expensive. The worker runs, does the work, and
'           : succeeds -- it simply has nowhere to write the verdict. The caller then
'           : waits out its ENTIRE timeout for a file that can never appear and reports
'           : a timeout for work that was already finished. Nothing in the worker's own
'           : logs looks wrong, because from its side nothing was.
'           :
'           : ASSERTED AGAINST SOURCE, because the callers cannot be run. Invoking
'           : Run_SaveVbaProject would save this project and Run_UninstallAddin would
'           : delete the add-in out from under the suite. A source assertion is weaker
'           : than an execution -- it can be satisfied by a line that never runs -- but
'           : it catches the absence that actually occurred, and the alternative is no
'           : coverage at all.
'---------------------------------------------------------------------------------------
'
Public Sub TestMigratedJobCallersReserveAResultFile()

    Dim strSource As String
    Dim varProc As Variant
    Dim strBody As String

    strSource = ProcedureSource("clsWorker", vbNullString)
    TestAssert Len(strSource) > 0, "clsWorker's source was read"

    ' The callers of actions the worker binary now owns. An action migrated in
    ' WorkerJobType whose caller is not listed here is the gap this guards.
    For Each varProc In Array("Run_SaveVbaProject", "Run_UninstallAddin", "IsDatabaseAccessible")

        strBody = ProcedureSource("clsWorker", CStr(varProc))
        TestAssert Len(strBody) > 0, CStr(varProc) & ": the procedure was found"

        TestAssert InStr(1, strBody, "ReserveJobResultFile", vbTextCompare) > 0, _
            CStr(varProc) & ": reserves a result file for the job to publish into"

    Next varProc

    ' AND A CALLER THAT WAITS MUST ALSO ASSIGN IT TO THE JOB. These are two
    ' different facts and the first does not imply the second, which is exactly
    ' how the defect survived its own fix: the reservation was added, the path
    ' reached the worker, the worker wrote a correct envelope -- and the caller
    ' still timed out, because PollJobResults skips any queued job whose
    ' ResultFile is empty and nothing had set it.
    '
    ' Only callers that WAIT need it. Run_UninstallAddin deliberately does not:
    ' it closes this session, so there is no later turn in which this process
    ' could read a result, and asserting it there would demand a line that could
    ' never do anything.
    For Each varProc In Array("Run_SaveVbaProject", "IsDatabaseAccessible")

        strBody = ProcedureSource("clsWorker", CStr(varProc))

        TestAssert InStr(1, strBody, "WaitForQueue", vbTextCompare) > 0, _
            CStr(varProc) & ": waits for its result, so the next assertion applies to it"
        TestAssert InStr(1, strBody, ".ResultFile", vbTextCompare) > 0, _
            CStr(varProc) & ": tells the poller where to read, not only the worker where to write"

    Next varProc

End Sub


'---------------------------------------------------------------------------------------
' Procedure : AddInVBProject
' Purpose   : The loaded VBE project whose file is this add-in, or Nothing.
'           :
'           : Reading a project's FileName can raise -- an unsaved or protected project
'           : has none -- so each is read defensively and one unreadable project must
'           : not stop the search: the one being looked for may be next in the
'           : collection.
'---------------------------------------------------------------------------------------
'
Private Function AddInVBProject() As Object

    Dim objProj As Object
    Dim strTarget As String
    Dim strFile As String

    On Error Resume Next

    strTarget = CodeProject.FullName
    If Len(strTarget) = 0 Then Err.Clear: Exit Function

    For Each objProj In VBE.VBProjects
        strFile = vbNullString
        strFile = objProj.FileName
        Err.Clear
        If StrComp(strFile, strTarget, vbTextCompare) = 0 Then
            Set AddInVBProject = objProj
            Exit Function
        End If
    Next objProj

    Err.Clear

End Function


'---------------------------------------------------------------------------------------
' Procedure : ExecutableLines
' Purpose   : Strip VBA comments from a block of source, so an assertion about what the
'           : code DOES is not answered by what the comments SAY.
'           :
'           : Written because a test asserting a procedure never touches CodeDb failed on
'           : that procedure's own comment explaining why it must not -- the rule's
'           : documentation read as a violation of it.
'           :
'           : WHY THIS TRACKS STRING LITERALS rather than just dropping lines that begin
'           : with an apostrophe. Two ways the simpler version gives a WRONG answer, and
'           : both are silent:
'           :   - A trailing comment is kept, so `x = CurrentDb ' never CodeDb` still
'           :     matches the very word the assertion is searching for.
'           :   - An apostrophe inside a string literal starts no comment, so a line
'           :     containing "it's" must not be truncated at it.
'           : A comment therefore begins at the first apostrophe OUTSIDE a string
'           : literal. VBA delimits literals with double quotes and escapes them by
'           : doubling, which needs no special case below: a doubled quote toggles the
'           : state twice and lands back inside.
'           :
'           : Kept deliberately small -- it resolves comment-or-not and nothing else. It
'           : is not a VBA parser, and a line continuation inside a literal would defeat
'           : it. Assertions built on it should search for identifiers, not punctuation.
'---------------------------------------------------------------------------------------
'
Private Function ExecutableLines(strSource As String) As String

    Dim varLine As Variant
    Dim strLine As String
    Dim strOut As String
    Dim lngChar As Long
    Dim blnInString As Boolean
    Dim strChar As String

    For Each varLine In Split(strSource, vbCrLf)

        strLine = CStr(varLine)
        blnInString = False

        For lngChar = 1 To Len(strLine)

            strChar = Mid$(strLine, lngChar, 1)

            If strChar = Chr$(34) Then
                ' A doubled quote is VBA's escape, but needs no special handling here:
                ' toggling twice returns to the state it started in.
                blnInString = Not blnInString

            ElseIf strChar = Chr$(39) And Not blnInString Then
                ' The comment starts here and runs to end of line. Whatever precedes it
                ' on this line is still code, so keep that and stop.
                strLine = Left$(strLine, lngChar - 1)
                Exit For

            End If

        Next lngChar

        strOut = strOut & strLine & vbCrLf

    Next varLine

    ExecutableLines = strOut

End Function


Public Sub TestWorkerDiagnosticsAndSweepAreSwitchable()

    Dim strJobId As String
    Dim strReservation As String
    Dim strResult As String
    Dim strError As String
    Dim blnPriorSweep As Boolean
    Dim blnPriorDiag As Boolean

    blnPriorSweep = Options.SweepFinishedJobFiles
    blnPriorDiag = Options.WorkerJobDiagnostics

    ' THE DEFAULTS ARE THE PRODUCTION BEHAVIOUR and are asserted, not assumed. A
    ' diagnostic that shipped on would pay its cost on every poll of every job on every
    ' user's machine; a sweep that shipped off would leak four files per job forever.
    '
    ' Asked of a FRESH INSTANCE, never of the global Options. Calling LoadDefaults on
    ' the live object would discard whatever the user actually has configured, in the
    ' middle of a run that is still using it -- the same reason clsTestOptions builds
    ' its own instance rather than touching the session's.
    Dim cDefaults As clsOptions
    Set cDefaults = New clsOptions
    cDefaults.LoadDefaults

    TestAssert cDefaults.WorkerJobDiagnostics = False, _
        "run-state reporting is OFF by default -- it costs two file opens per poll"
    TestAssert cDefaults.SweepFinishedJobFiles = True, _
        "sweeping collected jobs is ON by default -- their files have served their purpose"

    ' SWEEP OFF KEEPS A HEALTHY JOB'S FILES. This is the switch that matters for
    ' investigation: failures are kept either way, so the thing being turned on is the
    ' ability to compare a failure against the successes around it -- which is how the
    ' publish race was identified.
    Options.SweepFinishedJobFiles = False

    strJobId = "sweepoff-" & UniqueHashSuffix("sweep")
    strReservation = modRunVbaJobs.JobReservationPath(strJobId)
    WriteFile " ", strReservation
    WriteFile "{""pid"":1}", modRunVbaJobs.JobMarkerPath(strReservation)
    WriteFile "{""job_type"":""echo""}", modRunVbaJobs.JobRequestPath(strJobId)
    WriteFile "{""id"":""echo"",""success"":true,""echoed"":""x""}", _
        strReservation & RESULT_READY_SUFFIX

    TestAssert modRunVbaJobs.CollectJob(strJobId, strResult, strError), _
        "the job still collects with sweeping off"
    TestAssert FSO.FileExists(strReservation & RESULT_READY_SUFFIX), _
        "and its published result is kept for inspection"
    TestAssert FSO.FileExists(modRunVbaJobs.JobRequestPath(strJobId)), _
        "along with the request that produced it"

    ' Clean up by hand, since the sweep was told not to.
    DeleteFile strReservation & RESULT_READY_SUFFIX
    DeleteFile modRunVbaJobs.JobMarkerPath(strReservation)
    DeleteFile modRunVbaJobs.JobRequestPath(strJobId)
    DeleteFile strReservation

    Options.SweepFinishedJobFiles = blnPriorSweep
    Options.WorkerJobDiagnostics = blnPriorDiag

End Sub


Public Sub TestCollectSweepsACleanJobAndKeepsAFailedOne()

    Dim strJobId As String
    Dim strReservation As String
    Dim strResult As String
    Dim strError As String
    Dim blnReady As Boolean

    ' A job whose four files all exist and whose result is complete and parseable.
    strJobId = "sweeptest-" & UniqueHashSuffix("sweep")
    strReservation = modRunVbaJobs.JobReservationPath(strJobId)

    WriteFile " ", strReservation
    WriteFile "{""pid"":1}", modRunVbaJobs.JobMarkerPath(strReservation)
    WriteFile "{""job_type"":""echo""}", modRunVbaJobs.JobRequestPath(strJobId)
    WriteFile "{""id"":""echo"",""success"":true,""echoed"":""x""}", _
        strReservation & RESULT_READY_SUFFIX

    blnReady = modRunVbaJobs.CollectJob(strJobId, strResult, strError)

    ' The answer comes back first -- the sweep must never cost the caller its result.
    TestAssert blnReady, "a complete result is collected"
    TestAssert InStr(1, strResult, "echoed") > 0, "and the payload is returned intact"

    ' ALL FOUR FILES GO. The queue-based path cleaned up after itself; the
    ' dispatch/collect path did not, so every job through it left its whole set
    ' behind -- 28 complete sets accumulated in one morning before this existed.
    TestAssert Not FSO.FileExists(strReservation & RESULT_READY_SUFFIX), _
        "the published result is swept"
    TestAssert Not FSO.FileExists(modRunVbaJobs.JobMarkerPath(strReservation)), _
        "the started marker is swept"
    TestAssert Not FSO.FileExists(strReservation), "the reservation is swept"
    TestAssert Not FSO.FileExists(modRunVbaJobs.JobRequestPath(strJobId)), _
        "the request is swept"

End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestAnUncollectedJobKeepsItsEvidence
' Purpose   : A job that has NOT produced a readable result keeps every one of its
'           : files.
'           :
'           : THIS IS THE HALF THAT MATTERS MOST. A failed job is diagnosed by reading
'           : these files afterwards -- a zero-byte result, a marker naming a dead pid, a
'           : staged answer that never landed. A sweep that ran on the failure path would
'           : destroy exactly that evidence and leave the defect unexplained.
'---------------------------------------------------------------------------------------
'
Public Sub TestAnUncollectedJobKeepsItsEvidence()

    Dim strJobId As String
    Dim strReservation As String
    Dim strResult As String
    Dim strError As String
    Dim blnReady As Boolean

    ' A job that started and never published: the exact shape of the failures that
    ' were being investigated.
    strJobId = "sweepkeep-" & UniqueHashSuffix("sweep")
    strReservation = modRunVbaJobs.JobReservationPath(strJobId)

    WriteFile " ", strReservation
    WriteFile "{""pid"":1}", modRunVbaJobs.JobMarkerPath(strReservation)
    WriteFile "{""job_type"":""echo""}", modRunVbaJobs.JobRequestPath(strJobId)
    ' No ready file at all.

    blnReady = modRunVbaJobs.CollectJob(strJobId, strResult, strError)

    TestAssert Not blnReady, "an unpublished job is not ready"
    TestAssert Len(strError) = 0, "and that is not an error -- the caller comes back later"

    TestAssert FSO.FileExists(strReservation), "the reservation is kept"
    TestAssert FSO.FileExists(modRunVbaJobs.JobMarkerPath(strReservation)), _
        "the started marker is kept, naming the worker that ran"
    TestAssert FSO.FileExists(modRunVbaJobs.JobRequestPath(strJobId)), _
        "the request is kept, showing what the worker was asked to do"

    ' Leave nothing behind from the test itself.
    DeleteFile modRunVbaJobs.JobMarkerPath(strReservation)
    DeleteFile modRunVbaJobs.JobRequestPath(strJobId)
    DeleteFile strReservation

End Sub


Public Sub TestReadyPathIsNotTheReservationPath()

    Dim strReady As String
    Dim strReserved As String

    strReady = modRunVbaJobs.JobReadyPath("probe-job")
    strReserved = modRunVbaJobs.JobReservationPath("probe-job")

    TestAssert Len(strReady) > 0, "a ready path is produced"
    TestAssert Len(strReserved) > 0, "a reservation path is produced"

    ' THE WHOLE POINT OF THE SPLIT. The reservation is polled and therefore held open;
    ' the ready path is not. If these two ever resolve to the same file, the publish
    ' race is back and nothing else here would notice.
    TestAssert strReady <> strReserved, _
        "the finished result does not land on the file the collector polls"

    ' The ready path is derived from the reservation, so a job id maps to exactly one
    ' of each and neither side has to be told where the other is.
    TestAssert strReady = strReserved & RESULT_READY_SUFFIX, _
        "the ready path is the reservation plus the agreed suffix"

    ' An empty id yields nothing rather than a bare suffix in some arbitrary folder.
    TestAssert Len(modRunVbaJobs.JobReadyPath(vbNullString)) = 0, _
        "an empty job id produces no path at all"

End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestReadyPathSuffixMatchesTheWorkerContract
' Purpose   : The suffix this side appends is the one the worker publishes to.
'           :
'           : THIS AGREEMENT SPANS TWO LANGUAGES AND CANNOT BE SHARED. The worker
'           : declares it in JobContract.RESULT_READY_SUFFIX (twinBASIC); VBA cannot
'           : reference that constant, so the literal is repeated here. A drift between
'           : the two is SILENT in the worst way: the worker publishes correctly, to a
'           : path nobody watches, and every single job reports a timeout despite having
'           : succeeded. Nothing errors, nothing logs, and the symptom points at timing.
'           :
'           : So the literal is asserted rather than trusted. This test cannot read the
'           : twinBASIC source, so it pins the VBA side to the agreed spelling -- if the
'           : worker's constant changes, this fails and names what to change with it.
'---------------------------------------------------------------------------------------
'
Public Sub TestReadyPathSuffixMatchesTheWorkerContract()

    TestAssert RESULT_READY_SUFFIX = ".done", _
        "the suffix is the one JobContract.RESULT_READY_SUFFIX declares on the worker side"

    ' Not the reservation's own extension, and not the marker's. A suffix that collided
    ' with either would make one file masquerade as another.
    TestAssert RESULT_READY_SUFFIX <> ".result", "it is distinct from the reservation"
    TestAssert RESULT_READY_SUFFIX <> ".started", "it is distinct from the started marker"
    TestAssert RESULT_READY_SUFFIX <> ".tmp", "it is distinct from the staging file"

End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestPollingReadsTheReadyFileNotTheReservation
' Purpose   : The poll loop that broke publishing now watches the path nothing holds.
'           :
'           : ConsumeJobResultFile re-opens its target roughly every 7 ms. While that
'           : target was the reservation, the worker's rename onto the same path was
'           : refused often enough to lose completed results. Asserted against the
'           : source because the behaviour is a choice of PATH, and a future edit that
'           : quietly reverts it would reintroduce a defect whose symptom is a timeout.
'---------------------------------------------------------------------------------------
'
Public Sub TestPollingReadsTheReadyFileNotTheReservation()

    Dim strSource As String

    strSource = ExecutableLines(ProcedureSource("clsWorker", "ConsumeJobResultFile"))

    TestAssert Len(strSource) > 0, "the poll consumer's source was found"
    TestAssert InStr(1, strSource, "RESULT_READY_SUFFIX", vbTextCompare) > 0, _
        "it derives the ready path before reading anything"
    TestAssert InStr(1, strSource, "TryReadJobResult(strReady", vbTextCompare) > 0, _
        "and reads the ready file, not the reservation"
    TestAssert InStr(1, strSource, "TryReadJobResult(cJob.ResultFile", vbTextCompare) = 0, _
        "the reservation is never opened for content"

End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestExpiredJobsLeaveNothingBehind
' Purpose   : Expiring a job removes its answer as well as its name.
'           :
'           : An expired job is by definition one whose worker was slow, so it is the
'           : case MOST likely to publish after the caller has stopped waiting. Nothing
'           : polls an unqueued job, so anything left then is left for good.
'---------------------------------------------------------------------------------------
'
Public Sub TestExpiredJobsLeaveNothingBehind()

    Dim strSource As String

    strSource = ExecutableLines(ProcedureSource("clsWorker", "ExpireJob"))

    TestAssert Len(strSource) > 0, "ExpireJob's source was found"
    TestAssert InStr(1, strSource, "RESULT_READY_SUFFIX", vbTextCompare) > 0, _
        "it deletes the ready file as well as the reservation"

End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestExecutableLinesIgnoresCommentsButNotStrings
' Purpose   : The comment stripper the source assertions depend on is itself asserted.
'           :
'           : A helper that silently returns too much makes every assertion built on it
'           : pass for the wrong reason, so the cases that would have fooled the simpler
'           : version are pinned here rather than left to trust.
'---------------------------------------------------------------------------------------
'
Public Sub TestExecutableLinesIgnoresCommentsButNotStrings()

    Dim strQ As String

    strQ = Chr$(34)

    ' A whole-line comment contributes nothing.
    TestAssert InStr(1, ExecutableLines("    ' never CodeDb here"), "CodeDb") = 0, _
        "a whole-line comment is stripped"

    ' THE CASE THAT BROKE THE FIRST VERSION: a trailing comment on a real line.
    TestAssert InStr(1, ExecutableLines("x = CurrentDb.Version ' never CodeDb"), "CodeDb") = 0, _
        "a trailing comment is stripped"
    TestAssert InStr(1, ExecutableLines("x = CurrentDb.Version ' never CodeDb"), "CurrentDb") > 0, _
        "and the code before it is kept"

    ' THE CASE A NAIVE STRIPPER WOULD BREAK: an apostrophe inside a string literal
    ' starts no comment, so nothing after it may be discarded.
    TestAssert InStr(1, ExecutableLines("s = " & strQ & "it's CodeDb" & strQ), "CodeDb") > 0, _
        "an apostrophe inside a string does not start a comment"

    ' A doubled quote is an escape, so the literal has not ended and the apostrophe
    ' following it is still inside it.
    TestAssert InStr(1, ExecutableLines("s = " & strQ & "a" & strQ & strQ & " b ' c" & strQ & " & CodeDb"), "CodeDb") > 0, _
        "a doubled quote inside a literal does not end it"

    ' A genuine comment after a closed literal is still a comment.
    TestAssert InStr(1, ExecutableLines("s = " & strQ & "value" & strQ & " ' never CodeDb"), "CodeDb") = 0, _
        "a comment following a closed string literal is stripped"

End Sub


'---------------------------------------------------------------------------------------
' Procedure : ProcedureSource
' Purpose   : The source text of one procedure, or of a whole module when strProc is
'           :   empty. Returns an empty string rather than raising if either is absent,
'           :   so a rename fails the assertion that names it instead of aborting the
'           :   run before the other checks happen.
'---------------------------------------------------------------------------------------
'
Private Function ProcedureSource(strModule As String, strProc As String) As String

    Dim objProj As Object
    Dim objCmp As Object
    Dim objCodeModule As Object
    Dim lngStart As Long
    Dim lngCount As Long

    On Error Resume Next

    ' THE ADD-IN'S OWN PROJECT, FOUND BY FILE NAME.
    '
    ' Not CodeProject.VBProject: Access's CodeProject has no VBProject member, so
    ' that reads as an empty string under On Error Resume Next and every assertion
    ' downstream fails on a helper fault rather than on the thing being tested.
    '
    ' Not CurrentVBProject either -- that is the database the user has open, which
    ' is only this add-in when the add-in happens to be open as a database.
    '
    ' Matched by FILE NAME rather than by project name, because two loaded projects
    ' routinely share a name: an add-in beside a copy of itself is the ordinary
    ' case, and a name match returns whichever the collection yields first.
    Set objProj = AddInVBProject()
    If objProj Is Nothing Then Err.Clear: Exit Function

    Set objCmp = objProj.VBComponents(strModule)
    If objCmp Is Nothing Then Err.Clear: Exit Function
    Set objCodeModule = objCmp.CodeModule
    If objCodeModule Is Nothing Then Err.Clear: Exit Function

    If Len(strProc) = 0 Then
        If objCodeModule.CountOfLines > 0 Then ProcedureSource = objCodeModule.Lines(1, objCodeModule.CountOfLines)
        Err.Clear
        Exit Function
    End If

    lngStart = objCodeModule.ProcStartLine(strProc, 0)
    If Err.Number <> 0 Then Err.Clear: Exit Function
    lngCount = objCodeModule.ProcCountLines(strProc, 0)
    If Err.Number <> 0 Or lngCount = 0 Then Err.Clear: Exit Function

    ProcedureSource = objCodeModule.Lines(lngStart, lngCount)
    Err.Clear

End Function


'---------------------------------------------------------------------------------------
' Procedure : TestEachJobTypeHasItsOwnVerdictField
' Purpose   : THE COLLECTOR MUST READ THE FIELD THE JOB ACTUALLY PUBLISHES.
'           :
'           : This is the test for a defect that made a working job look broken, and it
'           : was the hardest kind to see because every visible signal was green. The
'           : worker ran, bound to the right session, saved the project, and published a
'           : correct envelope. The save DID happen. The collector then rejected the
'           : envelope and left the job in the queue until it timed out -- so the caller
'           : reported a thirty-second timeout for work that had already succeeded.
'           :
'           : THE CAUSE WAS A HARDCODED FIELD NAME. The result reader was written when
'           : the only job type was the accessibility probe, which answers in
'           : "accessible". It required that field. When two more job types were pointed
'           : at the same reader, they answer in "saved" and "removed" -- so their
'           : envelopes were well formed, complete, and unreadable.
'           :
'           : Nothing else could have caught it. The worker's own suite asserts the
'           : envelope it writes. The add-in's tests asserted the reader against
'           : accessibility envelopes. The integration probe read the result file
'           : itself rather than through this reader. Each layer was right about its own
'           : half and the disagreement lived exactly between them.
'---------------------------------------------------------------------------------------
'
Public Sub TestEachJobTypeHasItsOwnVerdictField()

    Dim cWorker As clsWorker
    Dim varResult As Variant
    Dim blnTerminal As Boolean

    Set cWorker = New clsWorker

    ' The accessibility probe answers in "accessible" -- the original contract,
    ' asserted here so the fix cannot be made by swapping one hardcoded name for
    ' another.
    blnTerminal = cWorker.JobResultFromContent( _
        "{""id"":""check_db_accessible"",""success"":true,""accessible"":true}", varResult)
    TestAssert blnTerminal, "an accessibility envelope is a terminal answer"
    TestAssert varResult = True, "and its verdict is read from 'accessible'"

    ' The save job answers in "saved". THIS IS THE ONE THAT WAS BROKEN: a correct
    ' envelope from a job that had genuinely saved the project was read as 'not
    ' finished yet' and waited out its whole timeout.
    blnTerminal = cWorker.JobResultFromContent( _
        "{""id"":""save_vba_project"",""success"":true,""saved"":true,""reason"":""""}", varResult)
    TestAssert blnTerminal, "a save envelope is a terminal answer"
    TestAssert varResult = True, "and its verdict is read from 'saved'"

    ' False must be carried through as False, not as unknown. A save that reported
    ' it could not save is a finished job with a definite negative answer, and
    ' collapsing it to Empty would make the caller retry work that will not succeed.
    blnTerminal = cWorker.JobResultFromContent( _
        "{""id"":""save_vba_project"",""success"":true,""saved"":false,""reason"":""locked""}", varResult)
    TestAssert blnTerminal, "a save that could not save is still a finished job"
    TestAssert varResult = False, "and answers False rather than unknown"

    ' The uninstall job answers in "removed". Nothing polls for it today -- it
    ' closes the session that would have read it -- but the reader must not be the
    ' reason a future caller cannot.
    blnTerminal = cWorker.JobResultFromContent( _
        "{""id"":""uninstall"",""success"":true,""removed"":true,""reason"":"""",""attempts"":1}", varResult)
    TestAssert blnTerminal, "an uninstall envelope is a terminal answer"
    TestAssert varResult = True, "and its verdict is read from 'removed'"

    ' == WHAT MUST STILL BE REFUSED ======================================
    '
    ' Widening the reader to accept three field names must not widen it into
    ' accepting anything. Each of these left the job in the queue before and must
    ' continue to.

    ' A successful envelope carrying NO verdict field at all is a contract
    ' mismatch, not an unknown. Treating it as unknown would let a worker
    ' publishing the wrong shape look like one reporting honestly.
    varResult = "untouched"
    blnTerminal = cWorker.JobResultFromContent( _
        "{""id"":""save_vba_project"",""success"":true,""reason"":""""}", varResult)
    TestAssert Not blnTerminal, "a successful envelope with no verdict field is not terminal"
    TestAssert varResult = "untouched", "and it leaves the caller's variable alone"

    ' A half-written file must never become a negative result.
    varResult = "untouched"
    blnTerminal = cWorker.JobResultFromContent("{""id"":""save_vba_pro", varResult)
    TestAssert Not blnTerminal, "a truncated envelope is not terminal"
    TestAssert varResult = "untouched", "and does not overwrite the verdict"

    ' A reported failure is a FINISHED job with an UNKNOWN verdict -- unchanged
    ' behaviour, asserted here because the fix touches the lines around it.
    blnTerminal = cWorker.JobResultFromContent( _
        "{""id"":""save_vba_project"",""success"":false,""error_message"":""nope""}", varResult)
    TestAssert blnTerminal, "a reported failure is a finished job"
    TestAssert IsEmpty(varResult), "with an unknown verdict rather than False"

    ' == A MALFORMED ID MUST NOT TAKE DOWN THE POLL ======================
    '
    ' The id selects which field to read, so it is parsed on every result -- and
    ' this reader runs inside the caller's wait loop. An id that raised while being
    ' read would abort the poll rather than reject one envelope.
    '
    ' JSON null is the case that matters: it arrives from the parser as Null, and
    ' CStr RAISES on Null rather than returning an empty string. The verdict is
    ' resolved from the fields present instead, so a job with an unusable id still
    ' completes rather than waiting out its timeout.
    blnTerminal = cWorker.JobResultFromContent( _
        "{""id"":null,""success"":true,""saved"":true}", varResult)
    TestAssert blnTerminal, "an envelope with a null id is still read"
    TestAssert varResult = True, "and its verdict comes from the field it carries"

    ' A missing id, same reasoning by a different route.
    blnTerminal = cWorker.JobResultFromContent( _
        "{""success"":true,""removed"":true}", varResult)
    TestAssert blnTerminal, "an envelope with no id at all is still read"
    TestAssert varResult = True, "and resolves from the field present"

End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestWorkerSkipsFormatsItsEngineCannotRead
' Purpose   : The probe is not launched for a database whose format the out-of-process
'           : engine cannot read.
'           :
'           : Asked of the engine rather than against a hard-coded list on purpose. A
'           : literal set of readable versions has a shelf life -- it needs revisiting
'           : whenever either side moves, and it fails silently, quietly skipping a
'           : format that became readable. Comparing the file's requirement against the
'           : engine's capability means a future engine starts probing 16.7 with no edit
'           : here, which is the property being asserted by the last two cases.
'---------------------------------------------------------------------------------------
'
Public Sub TestWorkerSkipsFormatsItsEngineCannotRead()

    Dim cWorker As clsWorker

    Set cWorker = New clsWorker

    ' The case that prompted this: a 16.7 file against the 16.0 standalone engine. It
    ' is refused with 3956 however accessible the file is, so probing cannot inform.
    TestAssert Not cWorker.WorkerCanReadDatabaseFormat(16.7, 16#), _
        "a 16.7 file is not probed by a 16.0 engine"

    ' The ordinary case, which must keep probing exactly as before.
    TestAssert cWorker.WorkerCanReadDatabaseFormat(12#, 16#), _
        "a 12.0 file is probed by a 16.0 engine"

    ' Equal versions are readable -- the boundary is <=, not <.
    TestAssert cWorker.WorkerCanReadDatabaseFormat(16#, 16#), _
        "a file matching the engine exactly is probed"

    ' THE SELF-CORRECTING PROPERTY. When a future engine can read 16.7, this starts
    ' probing it without a code change. A hard-coded rule would still be skipping.
    TestAssert cWorker.WorkerCanReadDatabaseFormat(16.7, 17#), _
        "a 16.7 file IS probed once the engine reports 17.0"

    ' An unreadable version on either side is not evidence. Probe, and let the probe
    ' report what it finds: turning a missing reading into a skip would invent a
    ' verdict from an absence.
    TestAssert cWorker.WorkerCanReadDatabaseFormat(0, 16#), _
        "an unreadable file version probes rather than skips"
    TestAssert cWorker.WorkerCanReadDatabaseFormat(16.7, 0), _
        "an unreadable engine version probes rather than skips"

End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestSkippedFormatCheckNamesBothVersions
' Purpose   : The warning that explains a skipped check names the file format AND the
'           : engine that could not read it.
'           :
'           : This exists because the bare symptom cost days to interpret: an error 3956
'           : names neither version, so a reader cannot tell a format gap from a damaged
'           : file. One line carrying both readings is the whole remedy.
'---------------------------------------------------------------------------------------
'
Public Sub TestSkippedFormatCheckNamesBothVersions()

    Dim cWorker As clsWorker
    Dim strText As String

    Set cWorker = New clsWorker
    strText = cWorker.CurrentDatabaseFormatDescription

    TestAssert Len(strText) > 0, "the description is not empty"
    TestAssert InStr(1, strText, CStr(CurrentDb.Version), vbTextCompare) > 0, _
        "it names the current database's file format"
    TestAssert InStr(1, strText, CStr(DBEngine.Version), vbTextCompare) > 0, _
        "it names the engine version that could not read it"

End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestFormatGuardReadsTheDatabaseTheProbeTargets
' Purpose   : The guard reads the version of the CURRENT database -- the file the probe
'           : is aimed at -- and never the add-in's own.
'           :
'           : The same CurrentDb/CodeDb trap BuildWorkerRequest documents, pointing the
'           : other way. Reading CodeDb here would answer confidently about the wrong
'           : file, and in the common case where the add-in IS the current database the
'           : two agree, so the mistake would stay invisible until someone built from a
'           : database whose format differed from the add-in's.
'---------------------------------------------------------------------------------------
'
Public Sub TestFormatGuardReadsTheDatabaseTheProbeTargets()

    Dim cWorker As clsWorker
    Dim strSource As String

    Set cWorker = New clsWorker
    ' CODE ONLY, NOT COMMENTS -- applied to the whole reading, not just one assertion.
    ' The first version searched the raw procedure text and failed against the comment
    ' that warns AGAINST CodeDb: the documentation of the rule read as a violation of
    ' it. A source-text assertion has to strip comments or it tests the prose.
    strSource = ExecutableLines( _
        ProcedureSource("clsWorker", "CurrentDatabaseFormatIsReadableOutOfProcess"))

    TestAssert Len(strSource) > 0, "the guard's source was found"
    TestAssert InStr(1, strSource, "CurrentDb.Version", vbTextCompare) > 0, _
        "it reads CurrentDb, the file the probe targets"
    TestAssert InStr(1, strSource, "CodeDb", vbTextCompare) = 0, _
        "and never CodeDb, which is the add-in"

    ' The live reading agrees with the decision table above, whatever this database is.
    TestAssert cWorker.CurrentDatabaseFormatIsReadableOutOfProcess = _
        cWorker.WorkerCanReadDatabaseFormat(Val(CurrentDb.Version), Val(DBEngine.Version)), _
        "the live guard matches the comparison it delegates to"

End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestFormatGuardSitsAtTheEntryPointAndWarnsRatherThanErrors
' Purpose   : The guard is inside the entry point every caller goes through, and an
'           : unreadable format is reported as a WARNING that names its own cause.
'           :
'           : Two things that were both wrong in the first version, and both silent:
'           :   - The guard sat at one caller, so any other route into the probe kept
'           :     the old behaviour -- a wrong verdict after a full timeout.
'           :   - An unreadable format and a silent worker were logged identically,
'           :     although one is a permanent property of the database and the other is
'           :     a failure. Nothing failed here: the check is simply not answerable
'           :     from outside this process, and the reopen is chosen on purpose.
'           : Logging that as an error is what sent a reader hunting a fault that did
'           : not exist, which is precisely what error 3956 did for several days.
'---------------------------------------------------------------------------------------
'
Public Sub TestFormatGuardSitsAtTheEntryPointAndWarnsRatherThanErrors()

    Dim strSource As String

    ' THE GUARD LIVES AT THE ENTRY POINT, not at the caller.
    '
    ' It was written in modBuild first, and a test calling IsDatabaseAccessible directly
    ' went straight past it into a launch, a guaranteed-wrong 3956 and the full ten-second
    ' timeout. A guard at one caller protects one caller; a second one -- a test, an API
    ' surface, a future build path -- silently gets the old behaviour. Asserted here so
    ' the protection cannot drift back out to a caller.
    strSource = ExecutableLines(ProcedureSource("clsWorker", "IsDatabaseAccessible"))

    TestAssert Len(strSource) > 0, "the entry point's source was found"
    TestAssert InStr(1, strSource, "CurrentDatabaseFormatIsReadableOutOfProcess", vbTextCompare) > 0, _
        "the guard is consulted inside IsDatabaseAccessible"

    ' Before the launch, or it saves nothing. ReserveJobResultFile is the first step of
    ' the launch, so the guard has to precede it.
    TestAssert InStr(1, strSource, "CurrentDatabaseFormatIsReadableOutOfProcess", vbTextCompare) < _
        InStr(1, strSource, "ReserveJobResultFile", vbTextCompare), _
        "and before anything is reserved or launched"

    ' THE CALLER STILL REPORTS, AT WARNING LEVEL, AND DISTINGUISHES THE TWO UNKNOWNS.
    ' An unreadable format and a silent worker both arrive as Empty, but one is a
    ' permanent property of the database and the other is a failure. Logging them with
    ' the same words is what sent a reader hunting a fault that did not exist.
    strSource = ExecutableLines(ProcedureSource("modBuild", "DatabaseAccessibleToOtherClients"))

    TestAssert Len(strSource) > 0, "the policy boundary's source was found"
    TestAssert InStr(1, strSource, "eelWarning", vbTextCompare) > 0, _
        "the caller reports at warning level, not error"
    TestAssert InStr(1, strSource, "CurrentDatabaseFormatIsReadableOutOfProcess", vbTextCompare) > 0, _
        "and tells an unreadable format apart from a silent worker"

End Sub
