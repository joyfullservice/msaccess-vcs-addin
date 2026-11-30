VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsWorker"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'---------------------------------------------------------------------------------------
' Module    : clsWorker
' Author    : Adam Waller
' Date      : 3/2/2023
' Purpose   : This module has two primary purposes.
'           :
'           : 1. To run commands in the `current database` that would otherwise risk
'           : running in the add-in database. (Deleting a database object, for example,
'           : will default to the CodeDB before CurrentDB.)
'           :
'           : 2. Opens up the opportunity for parallel execution, since the work runs
'           : in another process. (For example, scanning through a large number of
'           : source files can be slow, but this gives us the ability to scan multiple
'           : folders at the same time which should improve performance on SSD drives.)
'           :
'           : THE BACKEND IS A COMPILED BINARY. It used to be Worker.vbs, extracted
'           : verbatim from this file and run under Windows Script Host; that script,
'           : and the code that wrote it, are gone. `WorkerFilePath` and
'           : `RemoveWorkerScript` remain solely to DELETE a leftover copy from an
'           : installation that predates the change -- removing the writer does not
'           : remove the file.
'           :
'           : Every action must still work with no worker at all: see the gate in
'           : CallWorker, and the in-process fallbacks it points to.
'---------------------------------------------------------------------------------------
Option Compare Database
Option Explicit
'@Folder("Integration")


' Worker Job queue of jobs in progress
Public Queue As Dictionary

' Staging for the rebuild request, set by Run_BuildAndInstall and read by
' BuildWorkerRequest a moment later.
'
' WHY NOT ARGUMENTS. BuildWorkerRequest takes a job type and one parameter
' string, and every other job fits that because every other job acts on one
' subject. The rebuild needs eight values, and widening the signature for one
' caller would make every other call site carry empties. The request is already
' built from instance state -- CurrentProject, the window handle -- so this is
' the same pattern rather than a new one.
'
' CLEARED IMMEDIATELY AFTER THE CALL. A status file left behind here would be
' picked up by the next rebuild that did not supply one, which is the kind of
' cross-job bleed that produces a correct-looking answer about the wrong run.
Private m_blnRebuildUnattended As Boolean
Private m_strRebuildStatusFile As String
Private m_strRebuildPhaseStarted As String
Private m_strRebuildCallbackUrl As String
Private m_strRebuildOperationId As String

' The Install button's equivalents, staged and cleared the same way.
Private m_strInstallStatusFile As String
Private m_strInstallPhaseStarted As String
Private m_blnInstallOpenAfter As Boolean
Private m_blnInstallCompiled As Boolean


'---------------------------------------------------------------------------------------
' Procedure : Run_UninstallAddin
' Author    : Adam Waller
' Date      : 5/22/2023
' Purpose   : Remove the actual add-in file and lock file during uninstall.
'           :
'           : THE ADD-IN'S PATH IS NO LONGER PASSED HERE. It is resolved inside the
'           : request builder, which is the only place that knows whether a job type
'           : targets the add-in or the database the user has open -- and getting that
'           : wrong would ask the worker to delete somebody's own database.
'           :
'           : What travels in its place is a RESULT FILE, as for every other migrated
'           : job. Nobody waits on it: this call closes Access, so the session that
'           : would have read it is gone before there is anything to read. It is
'           : reserved anyway, because the envelope is the only record a later session
'           : can find -- and the case it exists for is the worker dying part way,
'           : where the job's own observation never happens either.
'---------------------------------------------------------------------------------------
'
Public Function Run_UninstallAddin() As Boolean

    Dim strResultFile As String

    strResultFile = ReserveJobResultFile("Uninstall")

    ' NOT assigned to the job, and that is deliberate rather than an omission.
    ' cJob.ResultFile exists so the POLLER knows where to read, and nothing polls
    ' for this one: the job closes this session, so there is no later turn in
    ' which this process could read anything. The path goes in the request so the
    ' WORKER has somewhere to write, and the envelope waits on disk for whoever
    ' looks next.
    '
    ' A reservation failure is not fatal here. The uninstall still has to happen
    ' -- refusing to remove the add-in because a log file could not be created
    ' would strand the user with an installation they asked to be rid of. The job
    ' simply runs without a record, which is what it did before there was one.
    Dim cJob As clsJob

    ' A REFUSED LAUNCH RAISES. Shell starts the worker through CreateProcess, and a
    ' policy that blocks it -- an AppLocker path rule over %TEMP%, where the
    ' uninstall's worker is staged -- makes Shell raise rather than return. Trapped
    ' here and answered as "not started", so the caller falls back to the in-place
    ' uninstall whatever its own error mode. Measured: let through, the raise ended
    ' the uninstall half done, with no message and Access left open.
    LogUnhandledErrors
    On Error Resume Next
    Set cJob = CallWorker(PROJECT_NAME, 10, "Uninstall", """" & strResultFile & """")
    If Err.Number <> 0 Then
        ' Logged, not shown: the in-place uninstall that follows tells the user what
        ' happened and what is left, and a box quoting VBA's raw "Invalid procedure
        ' call or argument" in front of it read as a crash.
        Log.Add T("The uninstall's background worker could not be started, so the add-in " & _
            "is uninstalled in place: {0}", var0:=Err.Description), False
        Err.Clear
        Exit Function
    End If
    On Error GoTo 0
    If cJob Is Nothing Then Exit Function

    ' TRUE ONLY ONCE THE WORKER HAS SAID IT STARTED. The uninstall's worker is staged
    ' in %TEMP%, and a policy that blocks executables there stops it silently: Shell
    ' reports a process created, not one that ran. The caller falls back to the
    ' in-place uninstall when this is False.
    Run_UninstallAddin = WorkerStarted(strResultFile)

End Function


'---------------------------------------------------------------------------------------
' Procedure : WorkerStarted
' Author    : bclothier
' Date      : 10/3/2026
' Purpose   : Wait for the job's .started marker, which the worker writes as its first
'           : act, for as long as the rebuild's hand-off waits. With no result file there
'           : is no marker to wait for, so the launch is taken on trust, as before.
'---------------------------------------------------------------------------------------
'
Private Function WorkerStarted(strResultFile As String) As Boolean

    Const POLL_SECONDS As Single = 0.2
    Dim sngWaited As Single

    If Len(strResultFile) = 0 Then
        WorkerStarted = True
        Exit Function
    End If

    Do While sngWaited < modInstall.REBUILD_HANDOFF_SECONDS
        If FSO.FileExists(modRunVbaJobs.JobMarkerPath(strResultFile)) Then
            WorkerStarted = True
            Exit Function
        End If
        ' Pumped, so the worker can bind to this session and close it.
        DoEvents
        Pause POLL_SECONDS
        sngWaited = sngWaited + POLL_SECONDS
    Loop

End Function


'---------------------------------------------------------------------------------------
' Procedure : Run_BuildAndInstall
' Author    : Adam Waller
' Date      : 5/8/2026
' Purpose   : Rebuild the VCS add-in from source files and install the result.
'           : Runs disconnected: waits for the current Access instance to exit, opens a
'           : new one to perform the build, then launches the install via /cmd INSTALL.
'           : blnUnattended suppresses worker MsgBox prompts and uses /cmd INSTALL SILENT.
'           :
'           : The Access executable path and this process ID are passed as arguments
'           : rather than read back off a COM reference, because this is the one job
'           : that must still run when the worker cannot attach to its caller. See the
'           : attach in Main.
'---------------------------------------------------------------------------------------
'
Public Function Run_BuildAndInstall(strSourcePath As String, _
    Optional blnUnattended As Boolean = False, _
    Optional strStatusFile As String, _
    Optional strPhaseStarted As String, _
    Optional strCallbackUrl As String, _
    Optional strOperationId As String)

    ' STAGED ON THE INSTANCE RATHER THAN PASSED THROUGH THE COMMAND LINE.
    '
    ' The script took these positionally -- eight quoted arguments, order
    ' significant, every one of them a path or a flag that had to survive two
    ' rounds of shell quoting. The worker takes a JSON request instead, and
    ' BuildWorkerRequest builds it from the instance rather than from arguments,
    ' the way it already reads CurrentProject and the window handle.
    '
    ' Cleared on the way out, so a later job of a different type cannot pick up a
    ' status file that belonged to a rebuild.
    m_blnRebuildUnattended = blnUnattended
    m_strRebuildStatusFile = strStatusFile
    m_strRebuildPhaseStarted = strPhaseStarted
    m_strRebuildCallbackUrl = strCallbackUrl
    m_strRebuildOperationId = strOperationId

    ' NO RESULT FILE, AND NOTHING WAITS HERE.
    '
    ' This job closes the session that asked for it -- that is its first act,
    ' because the add-in cannot be rebuilt while this process holds it open. So
    ' there is nobody left to read an envelope, exactly as with the uninstall.
    ' The caller's channel is the STATUS FILE, which the worker writes as it goes
    ' and which survives this process. WaitForRebuildHandoff is watching it
    ' already.
    CallWorker PROJECT_NAME, 300, "BuildAndInstall", strSourcePath

    m_blnRebuildUnattended = False
    m_strRebuildStatusFile = vbNullString
    m_strRebuildPhaseStarted = vbNullString
    m_strRebuildCallbackUrl = vbNullString
    m_strRebuildOperationId = vbNullString

End Function


'---------------------------------------------------------------------------------------
' Procedure : Run_InstallAddIn
' Author    : bclothier
' Date      : 10/3/2026
' Purpose   : Install THIS add-in file through the worker: the rebuild's install steps
'           : without the build, with the same progress dialog. Like the rebuild it
'           : closes this session first, so nothing waits here; the status file is the
'           : channel back, and modInstall.InstallThroughWorker watches it for the
'           : hand-off.
'---------------------------------------------------------------------------------------
'
Public Function Run_InstallAddIn(strStatusFile As String, strPhaseStarted As String, _
    blnOpenAfterInstall As Boolean, blnCompiled As Boolean)

    m_strInstallStatusFile = strStatusFile
    m_strInstallPhaseStarted = strPhaseStarted
    m_blnInstallOpenAfter = blnOpenAfterInstall
    m_blnInstallCompiled = blnCompiled

    CallWorker PROJECT_NAME, 300, "InstallAddIn"

    m_strInstallStatusFile = vbNullString
    m_strInstallPhaseStarted = vbNullString
    m_blnInstallOpenAfter = False
    m_blnInstallCompiled = False

End Function


'---------------------------------------------------------------------------------------
' Procedure : IsDatabaseAccessible
' Author    : Adam Waller
' Date      : 4/2/2026
' Purpose   : Check if the database file is accessible to external clients by running
'           : an out-of-process DAO connection test via the worker script. This detects
'           : the JET/ACE engine-level lock state (error 3734) that an in-process check
'           : cannot detect.
'---------------------------------------------------------------------------------------
'
Public Function IsDatabaseAccessible() As Variant

    ' This action reports through a file instead of the callback. It is the only one that
    ' does not need the Access instance to do its work -- it builds its own DAO engine --
    ' so attaching would be a dependency taken out purely in order to answer, and that is
    ' the attach that cannot succeed when the caller's current database is the add-in
    ' itself. See the 2026-08-12 entry in DECISIONS.md for the measured 432.
    Dim cJob As clsJob
    Dim strFile As String

    ' A FORMAT THE OUT-OF-PROCESS ENGINE CANNOT READ IS NOT AN INACCESSIBLE DATABASE.
    '
    ' Checked HERE rather than at the caller, because this is the entry point every
    ' caller goes through. The guard first lived in modBuild, and a test calling this
    ' method directly walked straight past it into a launch, a guaranteed-wrong 3956 and
    ' the full timeout -- which is exactly what a second real caller would have done.
    '
    ' Returns Empty, the established "we could not find out", so nothing new has to be
    ' understood by callers: they already collapse unknown at their own policy boundary.
    ' The warning naming both versions belongs there too, where the decision is visible.
    If Not Me.CurrentDatabaseFormatIsReadableOutOfProcess Then Exit Function

    ' Three outcomes, not two: True, False, or Empty. Empty means the worker never
    ' answered (disabled, failed launch, timeout, or explicit unknown). Callers that
    ' need a Boolean collapse that at their policy boundary; this function must not.
    strFile = ReserveJobResultFile("CheckDatabaseAccessible")
    If Len(strFile) = 0 Then Exit Function

    Set cJob = CallWorker("DbAccessCheck", 10, "CheckDatabaseAccessible", """" & strFile & """")
    If cJob Is Nothing Then
        DeleteFile strFile
        Exit Function
    End If
    cJob.ResultFile = strFile
    Me.WaitForQueue 10, "CheckDatabaseAccessible", 0.1
    IsDatabaseAccessible = cJob.Result

End Function


'---------------------------------------------------------------------------------------
' Procedure : Run_SaveVbaProject
' Author    : Adam Waller
' Date      : 7/29/2026
' Purpose   : Save the current database's VBA project from outside the VBA stack, which is
'           : the only way the VBE Save command actually saves it. In process the same
'           : command reports success and leaves the project dirty. Returns the resulting
'           : Saved state. See modVbeUtility.SaveCurrentVBProject for what else was tried,
'           : including resetting the project in this same job (reverted -- it broke export).
'---------------------------------------------------------------------------------------
'
Public Function Run_SaveVbaProject() As Boolean

    Dim cJob As clsJob
    Dim strResultFile As String

    ' A RESULT FILE MUST BE RESERVED HERE, and this caller waits on it.
    '
    ' Without one the request carries an empty result_file, so the worker does the
    ' save and then has nowhere to publish its verdict. The job SUCCEEDS and the
    ' caller still waits out its entire timeout, because it is waiting for a file
    ' that can never appear -- thirty seconds, then an error, for work that was
    ' already done. That is the failure this line prevents, and it is invisible
    ' from the worker's side: the job's own logs show it finishing normally.
    strResultFile = ReserveJobResultFile("SaveVbaProject")
    If Len(strResultFile) = 0 Then Exit Function

    Set cJob = CallWorker("VbaProjectSave", 30, "SaveVbaProject", _
        """" & strResultFile & """")
    If cJob Is Nothing Then
        ' The job never queued, so nothing will ever consume the file that was
        ' reserved for it. Left behind it would accumulate one orphan per attempt.
        DeleteFile strResultFile
        Exit Function
    End If

    ' THE JOB MUST BE TOLD WHERE ITS RESULT WILL BE, and this is not the same as
    ' putting the path in the request.
    '
    ' The request tells the WORKER where to write. This tells the poller where to
    ' read. PollJobResults skips any queued job whose ResultFile is empty, so
    ' without this line the worker writes a perfectly good envelope that nothing
    ' ever opens -- and the caller waits out its whole timeout beside a finished
    ' result sitting on disk.
    cJob.ResultFile = strResultFile

    Me.WaitForQueue 30, "SaveVbaProject", 0.1
    If Not IsEmpty(cJob.Result) Then Run_SaveVbaProject = CBool(cJob.Result)

End Function


'---------------------------------------------------------------------------------------
' Procedure : WaitForQueue
' Author    : Adam Waller
' Date      : 3/2/2023
' Purpose   : Wait for the job queue to finish processing, checking at each specified
'           : interval. (Don't make the poll interval too high, or the workers may not
'           : be able to complete their callbacks.)
'---------------------------------------------------------------------------------------
'
Public Sub WaitForQueue(dblTimeout As Double, Optional strAction As String = "All", Optional sngPollSeconds As Single = 0.5)

    Dim cJob As clsJob
    Dim varKey As Variant
    Dim blnFound As Boolean
    Dim dblStart As Double
    Dim dblPollStart As Double
    Dim colRemove As Collection
    Dim varJob As Variant

    ' No need to wait if there is nothing in the queue
    If Me.Queue.Count = 0 Then Exit Sub

    ' Get start time so we can monitor the timeout
    dblStart = Perf.MicroTimer
    Set colRemove = New Collection

    ' Monitor performance of waiting for the job queue to clear
    Perf.OperationStart "Wait for Job Queue"

    ' Loop while periodically checking the queue
    Do
        ' Pause for the poll interval
        dblPollStart = Perf.MicroTimer
        Do While dblPollStart + sngPollSeconds > Perf.MicroTimer
            ' A tight DoEvents loop is required here. The worker
            ' VBScript makes many individual COM calls back into
            ' Access (property access, VBE iteration, etc.), each
            ' needing message pump dispatch. Sleep would add ~100ms
            ' latency per round-trip, compounding to seconds of delay.
            DoEvents
        Loop
        DoEvents

        ' Pick up a result delivered through the file channel. An action that does not
        ' attach has no callback to make, so nothing arrives here on its own.
        PollJobResults

        ' We can exit early if there is nothing in the queue
        If Me.Queue.Count = 0 Then Exit Do

        ' Reset flag for this iteration
        blnFound = False

        ' Loop through queue of jobs
        For Each varKey In Me.Queue.Keys
            Set cJob = Me.Queue(varKey)

            ' Check for job timeout (all jobs)
            If Perf.MicroTimer > cJob.Timeout Then
                ' Add to list of items to remove
                colRemove.Add CStr(varKey)
            Else
                ' Look for matching actions
                If cJob.Action = strAction Then
                    blnFound = True
                    Exit For
                End If
            End If
        Next varKey
        Set cJob = Nothing

        ' Log and expire any individual jobs that have timed out. ExpireJob
        ' deletes a reserved result file so a late write cannot complete later.
        For Each varJob In colRemove
            If Me.Queue.Exists(varJob) Then
                Set cJob = Me.Queue(varJob)

                ' WHAT STATE WAS THE JOB ACTUALLY IN WHEN WE GAVE UP?
                '
                ' A timeout on its own cannot say, and the candidate causes need
                ' opposite fixes. Read BEFORE ExpireJob, which deletes the result
                ' file -- after it, every timeout looks like 'never launched'.
                '
                '   done            the worker finished and published, and we
                '                   expired it anyway. That is a RACE in this
                '                   loop, not a slow job, and raising the
                '                   timeout would hide it rather than fix it.
                '   running         genuinely slower than the budget. A timeout
                '                   is the honest answer and the budget is the
                '                   thing to revisit.
                '   died            the worker started and stopped without
                '                   publishing. The job is at fault, not the wait.
                '   never_launched  the process never started at all -- a launch
                '                   failure that currently costs a full timeout
                '                   to discover.
                Log.Error TimeoutSeverity(cJob.Action), _
                    T("Job {0} ({1}) timed out after {2} seconds. Job state at timeout: {3}.", _
                    var0:=cJob.KeyHash, var1:=cJob.Action, _
                    var2:=Round(Perf.MicroTimer - cJob.Start, 0), _
                    var3:=modRunVbaJobs.JobState(cJob.ResultFile)), _
                    ModuleName(Me) & ".WaitForQueue"

                ExpireJob cJob
            End If
        Next varJob
        Set colRemove = New Collection

        ' If nothing found of a specified action, we can exit the loop
        If (strAction <> "All") And (Not blnFound) Then Exit Do

        ' Check the overall timeout before we start another iteration
        If dblStart + dblTimeout < Perf.MicroTimer Then
            ' At the level the awaited action calls for (TimeoutSeverity); waiting on
            ' the whole queue is always an error.
            Log.Error TimeoutSeverity(strAction), T("Timed out waiting for job queue"), _
                ModuleName(Me) & ".WaitForQueue"
            Log.Add " (" & Me.Queue.Count & " jobs still in the queue.)", False

            ' Name what is still outstanding and what state each one is in, for
            ' the same reason as the per-job timeout above: this line is the only
            ' record that survives, and "the queue did not clear" does not say
            ' whether anything ran. Read before ExpireFileChannelJobs, which
            ' deletes the result files this reading depends on.
            LogOutstandingJobStates

            ExpireFileChannelJobs
            Exit Do
        End If
    Loop
    Perf.OperationEnd

End Sub

'---------------------------------------------------------------------------------------
' Procedure : WorkerFilePath
' Author    : Adam Waller
' Date      : 3/2/2023
' Purpose   : File path to the installed worker script.
'---------------------------------------------------------------------------------------
'
Private Function WorkerFilePath() As String
    WorkerFilePath = FSO.GetParentFolderName(modInstall.GetAddInFileName) _
        & PathSep & "Worker.vbs"
End Function


'---------------------------------------------------------------------------------------
' Procedure : RemoveWorkerScript
' Author    : Adam Waller
' Date      : 8/7/2026
' Purpose   : Delete the extracted worker script, if it is present. Used when the user
'           : turns the helper script off, and during uninstall. For a user whose
'           : endpoint protection objects to the script (#727), leaving the file sitting
'           : in the add-in folder is part of the problem, so disabling the feature
'           : removes the artifact rather than merely stopping its use.
'           : Lives here so the file path is defined in exactly one place.
'---------------------------------------------------------------------------------------
'
Public Sub RemoveWorkerScript()
    If DebugMode(True) Then On Error GoTo 0 Else On Error Resume Next
    ' DeleteFile is a no-op when the file is already gone.
    DeleteFile WorkerFilePath, True
    CatchAny eelWarning, T("Unable to remove worker script: {0}", var0:=WorkerFilePath), _
        ModuleName(Me) & ".RemoveWorkerScript"
    RemoveWorkerJobsFolder
End Sub


'---------------------------------------------------------------------------------------
' Procedure : CallWorker
' Author    : Adam Waller
' Date      : 3/2/2023
' Purpose   : Call the worker script to run a specified operation.
'---------------------------------------------------------------------------------------
'
Private Function CallWorker(strKey As String, dblTimeoutSeconds As Double, _
    strAction As String, ParamArray varParams()) As clsJob

    Dim intParam As Integer
    Dim strHash As String
    Dim cJob As clsJob
    Dim strParams As String

    ' THE ESCAPE HATCH FOR AN ENVIRONMENT THAT CANNOT RUN A HELPER PROCESS AT ALL.
    '
    ' This option was added for #758, where AppLocker blocked Worker.vbs from
    ' %APPDATA% and the reporter noted the add-in "functioned without the worker in
    ' version 4.1.2". It was never "use VBScript instead of something else" -- it was
    ' "do the work in-process and accept the manual steps", and that is still exactly
    ' what it means now the backend is a compiled binary rather than a script.
    '
    ' AN EXE IS NOT AUTOMATICALLY PERMITTED WHERE A SCRIPT IS NOT. AppLocker keeps
    ' executables and scripts in SEPARATE rule collections, so a policy that enforces
    ' scripts while leaving executables unconfigured lets the worker run where the
    ' script could not -- but a PATH rule over a user-writable folder, which is what
    ' #758 actually hit, blocks both equally. Assume the worst: some installations can
    ' run neither, and every caller must still work without one.
    '
    ' Every job becomes a no-op: nothing is queued, a caller that waits returns
    ' straight away and reads an empty result. See the in-process fallbacks in
    ' modBuild (accessibility unknown, build proceeds) and modVbeUtility (report what
    ' the project's Saved flag actually says). RebuildAddIn is the one action with no
    ' in-process equivalent and refuses up front rather than half-running -- see
    ' clsVersionControl.RebuildAddIn.
    If Not modInstall.UseWorker Then
        Log.Add "Out-of-process worker is disabled. Skipping job: " & strAction, False
        Exit Function
    End If

    ' Make sure this key/action is not already running
    strHash = JobKeyHash(strKey, strAction)
    If Me.Queue.Exists(strHash) Then
        Log.Error eelError, T("Duplicate job in queue: {0}.{1}", var0:=strAction, var1:=strKey), _
            ModuleName(Me) & ".CallWorker"
        Exit Function
    End If

    ' Flatten this job's own arguments here, where the ParamArray actually lives.
    ' They are handed to BuildWorkerCommand as a plain string rather than forwarded:
    ' passing a ParamArray on to another procedure does not reliably carry its
    ' contents, and when it silently arrives empty the command still looks well
    ' formed -- it simply omits the result file, so the worker runs with nowhere to
    ' report and the caller waits out its entire timeout.
    For intParam = 0 To UBound(varParams)
        strParams = strParams & " " & CStr(varParams(intParam))
    Next intParam

    ' Build command with parameters
    With New clsConcat

        .Add BuildWorkerCommand(strHash, strAction, strParams)

        ' Add to job queue (before launching, just in case it runs very fast)
        Set cJob = New clsJob
        With cJob
            .KeyHash = strHash
            .Action = strAction
            .Start = Perf.MicroTimer
            .Timeout = .Start + dblTimeoutSeconds
        End With
        Me.Queue.Add strHash, cJob

        ' Launch the worker as an external asynchronous process.
        Shell .GetStr, vbHide

    End With

    Set CallWorker = cJob

End Function


'---------------------------------------------------------------------------------------
' Procedure : BuildWorkerCommand
' Author    : bclothier
' Date      : 9/11/2026
' Purpose   : Build the command line that launches one background job.
'           :
'           : TWO BACKENDS, AND THE ACTION DECIDES WHICH. The actions are being moved
'           : off the helper script one at a time. An action the worker binary
'           : implements is launched as --job <requestfile>. WorkerJobType maps an
'           : action name to a job type and is the single place that knows the mapping.
'           :
'           : THE INTERMEDIATE STATE IS OVER: every action is now a worker job and no
'           : .vbs is written. An action with no job type is a programming error, and
'           : BuildWorkerCommand refuses it rather than routing it anywhere.
'           :
'           : Routing an unmapped action to the binary is the specific mistake this
'           : gate exists to prevent. The worker refuses an unrecognised job_type by
'           : name -- which is the right behaviour -- but it refuses on stdout, and a
'           : job launched hidden with no result file has nobody reading stdout. The
'           : caller therefore waits out its entire timeout to learn nothing: measured,
'           : SaveVbaProject took the full 30 seconds and reported a failed save that
'           : had never been attempted. A loud failure is only loud if something is
'           : listening.
'           :
'           : Split out of CallWorker so the command can be asserted directly by a test.
'           : Friend rather than Private for that reason. Checking afterwards for a
'           : running process would pass equally well when the launch simply failed,
'           : so the command itself is what gets examined.
'           :
'           : strParams arrives already flattened, each argument carrying its own
'           : leading space. The caller keeps that loop because that is where its
'           : ParamArray lives -- forwarding a ParamArray to another procedure does not
'           : reliably carry its contents, and when it arrives empty the command still
'           : looks well formed while omitting the result file entirely.
'---------------------------------------------------------------------------------------
'
Friend Function BuildWorkerCommand(strKey As String, strAction As String, _
    Optional strParams As String) As String

    Dim strJobType As String
    Dim strRequestFile As String
    Dim strRequest As String

    strJobType = WorkerJobType(strAction)

    ' THERE IS NO LONGER A FALLBACK BACKEND. Every action is a worker job; the
    ' helper script that used to catch unmigrated actions has been removed, so an
    ' unrecognised action is a programming error rather than a routing decision.
    ' Refused loudly here because the alternative -- returning an empty command --
    ' produced a job that launched nothing and then waited out its full timeout
    ' before reporting a failure that had never been attempted.
    If Len(strJobType) = 0 Then
        Log.Error eelError, T("No worker job type for action: {0}", var0:=strAction), _
            ModuleName(Me) & ".BuildWorkerCommand"
        Exit Function
    End If

    ' Migrated: the job's inputs travel in a FILE, not on the command line. The
    ' binary takes one switch and reads what it needs from the JSON inside. A
    ' command line is capped at roughly 32k and pushes everything through shell
    ' quoting; a file has no quoting layer.
    strRequestFile = WorkerJobsFolder & PathSep & strKey & ".request.json"
    strRequest = BuildWorkerRequest(strJobType, strParams)

    LogUnhandledErrors
    On Error Resume Next
    VerifyPath WorkerJobsFolder & PathSep
    WriteFile strRequest, strRequestFile
    ' Returns empty on failure. A command naming a request file that does not exist
    ' launches a worker that fails immediately, and the caller would wait out its
    ' whole timeout to learn something knowable right here.
    If CatchAny(eelWarning, T("Unable to write the worker request: {0}", var0:=strRequestFile), _
        ModuleName(Me) & ".BuildWorkerCommand") Then Exit Function

    ' Run by the worker embedded in THIS add-in: the installed one when it is the same
    ' build, otherwise a staged copy (see modWorkerBinary.WorkerLaunchPath).
    BuildWorkerCommand = """" & modWorkerBinary.WorkerLaunchPath(strAction) & """ --job """ & strRequestFile & """"

End Function

'---------------------------------------------------------------------------------------
' Procedure : BuildWorkerRequest
' Author    : bclothier
' Date      : 9/16/2026
' Purpose   : The JSON request one job is described by.
'           :
'           : Built through the JSON converter rather than by concatenation, so a value
'           : containing quotes or backslashes -- every one of these is a file path --
'           : cannot break the request it travels in.
'           :
'           : THE CURRENT DATABASE IS THE SUBJECT, ALWAYS. It travels as `payload`
'           : because that is the field the worker's request schema already carries, and
'           : it must be CurrentProject and never CodeDB: a job aimed at the add-in
'           : itself would still report success, so the mistake would not surface as an
'           : error -- it would surface as a correct-looking answer about the wrong file.
'           :
'           : strParams is the flattened argument string the script took positionally.
'           : For the actions that reach the binary it carries the result file, which
'           : the worker needs in its own field, so it is trimmed of the quoting the
'           : command line required and passed as `result_file`.
'---------------------------------------------------------------------------------------
'
Private Function BuildWorkerRequest(strJobType As String, strParams As String) As String

    Dim dRequest As Dictionary
    Dim strResultFile As String

    strResultFile = Trim$(strParams)
    If Left$(strResultFile, 1) = """" Then strResultFile = Mid$(strResultFile, 2)
    If Right$(strResultFile, 1) = """" Then strResultFile = Left$(strResultFile, Len(strResultFile) - 1)

    Set dRequest = New Dictionary
    dRequest.Add "job_type", strJobType

    ' WHAT THE JOB ACTS ON, and it is not the same file for every job.
    '
    ' Almost every job acts on the database the user has open, so that is the
    ' default. The uninstall is the exception: it removes the ADD-IN, and a
    ' request built the ordinary way would name the user's own database as the
    ' file to delete.
    '
    ' The mistake would be invisible in the common case. When the add-in is
    ' itself the current database the two paths are equal, so a wrong target
    ' behaves correctly right up until somebody uninstalls from a different
    ' database -- and then it deletes their work instead.
    ' The Install button's install is the other: it installs THIS add-in file, which
    ' is the code running here rather than whatever database happens to be current.
    If strJobType = "uninstall" Then
        dRequest.Add "payload", modInstall.GetInstalledAddInFileName
    ElseIf strJobType = "install_addin" Then
        dRequest.Add "payload", CodeProject.FullName
    Else
        dRequest.Add "payload", CurrentProject.FullName
    End If

    ' `strParams` IS THE RESULT FILE FOR EVERY JOB EXCEPT THIS ONE.
    '
    ' The migrated jobs pass a reserved result path here and the worker publishes
    ' into it. The rebuild passes its SOURCE FOLDER instead, because it has no
    ' result file to reserve -- it closes the session that asked for it, so there
    ' is nobody left to collect an envelope, and its channel is the status file.
    '
    ' Without this branch the source folder was written into `result_file`, and
    ' the worker then tried to publish its envelope into a DIRECTORY. Measured:
    ' the job never reached dispatch, nothing was written to the status file, and
    ' the caller saw its Access close and nothing happen -- with no entry in the
    ' worker's own log to say why, because the failure came before the job ran.
    If strJobType = "build_and_install" Or strJobType = "install_addin" Then
        dRequest.Add "result_file", vbNullString
    Else
        dRequest.Add "result_file", strResultFile
    End If

    ' MAY THE WORKER REPORT ON SCREEN? Only when the caller cannot report for
    ' itself, and only the uninstall is in that position: it closes this very
    ' session as its first act, so by the time there is an outcome there is no
    ' process left here to show it.
    '
    ' Every other job leaves this session running to read the result and decide
    ' what to say, so they stay silent. That default is the important half: a
    ' dialog raised in a process with no interactive user does not fail a job,
    ' it HANGS it, and hangs whatever waits on the result.
    If strJobType = "uninstall" Then dRequest.Add "notify", True

    ' THE WINDOW HANDLE OF THIS SESSION, for jobs that must act on it.
    '
    ' A handle names ONE window. The alternative -- letting the worker bind by
    ' file moniker from the database path -- identifies a FILE, so with two Access
    ' sessions holding the same database it resolves to whichever the moniker
    ' picks, and it cannot bind at all when the current database is the add-in
    ' itself. For a job that saves a project, binding the wrong session would
    ' report success about somebody else's work.
    '
    ' Sent on every request, including jobs that must NOT bind. A field present
    ' and unread costs nothing; a field missing when a job needs it costs a
    ' round trip to discover.
    dRequest.Add "hwnd", Application.hWndAccessApp

    ' THE REBUILD NEEDS MORE THAN A SUBJECT, because it is the only job that
    ' outlives this session AND does work in a third process. Every other job
    ' acts on one file and reports back; this one closes the caller, spawns its
    ' own Access to build in, then spawns another to install with. Each field
    ' below is something it cannot look up for itself once this session is gone.
    If strJobType = "build_and_install" Then

        ' Where the source lives, and where MSACCESS.EXE is. The second is read
        ' from this session rather than guessed: an installation can sit
        ' anywhere, and the worker has no Access to ask once we have quit.
        ' TRIMMED, because CallWorker joins arguments with a leading separator:
        ' `strParams = strParams & " " & value`, so the FIRST argument arrives
        ' with a space in front of it. The other jobs never notice -- they strip
        ' the surrounding quotes and the space with them -- and this one read the
        ' value raw, producing a source path beginning with a space that no build
        ' could find.
        dRequest.Add "source_path", Trim$(strParams)
        dRequest.Add "access_path", FSO.BuildPath(SysCmd(acSysCmdAccessDir), "MSACCESS.EXE")

        ' The installed library the build is driven THROUGH -- not the file being
        ' built. BuildHeadless runs in a spawned instance that opens the repo
        ' .accda, and the code doing the building comes from the installed add-in.
        dRequest.Add "installed_lib", Left$(modInstall.GetInstalledAddInFileName, _
            Len(modInstall.GetInstalledAddInFileName) - Len(".accda"))

        ' WHICH FILE TO WATCH, named for what it does. It cannot redirect the
        ' install -- /cmd INSTALL builds its destination from persisted settings
        ' and takes no destination argument -- so calling it a path to install TO
        ' would be a lie that produces a false failure when a caller believes it.
        dRequest.Add "verify_path", modInstall.GetInstalledAddInFileName

        ' The pid to wait for. This session holds the add-in open, so the build
        ' cannot start until it has gone.
        dRequest.Add "launch_pid", modInstall.GetThisProcessId

        dRequest.Add "unattended", m_blnRebuildUnattended
        dRequest.Add "status_file", m_strRebuildStatusFile
        dRequest.Add "phase_started", m_strRebuildPhaseStarted
        dRequest.Add "callback_url", m_strRebuildCallbackUrl
        dRequest.Add "operation_id", m_strRebuildOperationId

    End If

    ' THE INSTALL BUTTON'S INSTALL: the rebuild's install fields, minus the build.
    ' The installed path is the one the SAVED settings name, since that is where the
    ' installer will write; this session's pid and Access location for the same
    ' reasons as the rebuild.
    If strJobType = "install_addin" Then
        dRequest.Add "verify_path", modInstall.GetAddInFileName(m_blnInstallCompiled)
        dRequest.Add "open_after_install", m_blnInstallOpenAfter
        dRequest.Add "access_path", FSO.BuildPath(SysCmd(acSysCmdAccessDir), "MSACCESS.EXE")
        dRequest.Add "launch_pid", modInstall.GetThisProcessId
        dRequest.Add "unattended", False
        dRequest.Add "status_file", m_strInstallStatusFile
        dRequest.Add "phase_started", m_strInstallPhaseStarted
    End If

    BuildWorkerRequest = ConvertToJson(dRequest)

End Function


'---------------------------------------------------------------------------------------
' Procedure : WorkerJobType
' Author    : bclothier
' Date      : 9/16/2026
' Purpose   : The worker binary's job type for an action, or an EMPTY STRING when the
'           : action has not been migrated and still belongs to the helper script.
'           :
'           : Empty means "not mine", and that is the whole point: an action absent from
'           : this list must fall back to the script rather than be handed to a binary
'           : that does not implement it. Returning the action's own name instead was
'           : tried and was wrong -- it produced a request the worker refused by name,
'           : on stdout, in a hidden process with no result file, so the caller waited
'           : out its full timeout and reported a failure that had never been attempted.
'           :
'           : The two vocabularies are deliberately separate. Action names are this
'           : class's own and appear in the queue, in logs and in every caller; job
'           : types are the worker's published command surface. One translation point
'           : means an action moves between backends without touching a caller.
'---------------------------------------------------------------------------------------
'
Private Function WorkerJobType(strAction As String) As String
    Select Case strAction
        Case "CheckDatabaseAccessible"
            WorkerJobType = "check_db_accessible"
        Case "SaveVbaProject"
            WorkerJobType = "save_vba_project"
        Case "Uninstall"
            WorkerJobType = "uninstall"
        Case "BuildAndInstall"
            WorkerJobType = "build_and_install"
        Case "InstallAddIn"
            WorkerJobType = "install_addin"
        Case Else
            ' Unknown. BuildWorkerCommand refuses rather than routing anywhere.
            WorkerJobType = vbNullString
    End Select
End Function

'---------------------------------------------------------------------------------------
' Procedure : JobKeyHash
' Author    : Adam Waller
' Date      : 8/23/2026
' Purpose   : The queue key for a job. Deterministic on purpose: it is what makes the
'           : duplicate check work, and what the worker echoes back in a callback.
'---------------------------------------------------------------------------------------
'
Private Function JobKeyHash(strKey As String, strAction As String) As String
    JobKeyHash = GetStringHash(strKey & strAction)
End Function


'---------------------------------------------------------------------------------------
' Procedure : WorkerJobsFolder
' Author    : Adam Waller
' Date      : 9/7/2026
' Purpose   : Folder for nonce-named worker result files, beside Worker.vbs.
'---------------------------------------------------------------------------------------
'
Friend Property Get WorkerJobsFolder() As String
    WorkerJobsFolder = FSO.GetParentFolderName(WorkerFilePath) & PathSep & "WorkerJobs"
End Property


'---------------------------------------------------------------------------------------
' Procedure : ReserveJobResultFile
' Author    : Adam Waller
' Date      : 9/7/2026
' Purpose   : Create-new reservation of a result path so two Access processes cannot
'           : share a name. The suffix includes this process id plus UniqueHashSuffix;
'           : CreateTextFile(overwrite:=False) is the exclusive claim. Empty string
'           : means the folder could not be prepared or every attempt collided.
'---------------------------------------------------------------------------------------
'
Friend Function ReserveJobResultFile(Optional strAction As String = "CheckDatabaseAccessible") As String

    Const StaleJobHours As Double = 1
    Const MaxAttempts As Long = 8

    Dim oFS As Object
    Dim strFolder As String
    Dim colStale As Collection
    Dim varFile As Variant
    Dim lngAttempt As Long
    Dim strPath As String
    Dim ts As Object

    Set oFS = FSO
    strFolder = WorkerJobsFolder

    LogUnhandledErrors
    On Error Resume Next
    VerifyPath strFolder & PathSep
    If CatchAny(eelWarning, T("Unable to prepare the worker result folder: {0}", var0:=strFolder), _
        ModuleName(Me) & ".ReserveJobResultFile") Then Exit Function

    If Not oFS.FolderExists(strFolder) Then Exit Function

    Set colStale = New Collection
    For Each varFile In oFS.GetFolder(strFolder).Files
        If varFile.DateLastModified < Now - (StaleJobHours / 24) Then
            ' Not a job that is still running: one wedged for an hour is waiting
            ' for an answer, and without its files there is nothing to collect.
            If Not modRunVbaJobs.JobIsLive(varFile.Path) Then colStale.Add varFile.Path
        End If
    Next varFile
    For Each varFile In colStale
        DeleteFile CStr(varFile)
    Next varFile

    For lngAttempt = 1 To MaxAttempts
        Err.Clear
        strPath = strFolder & PathSep & strAction & "-" & _
            CStr(modInstall.GetThisProcessId) & "-" & _
            UniqueHashSuffix(strAction) & ".result"
        Set ts = oFS.CreateTextFile(strPath, False)
        If Err.Number = 0 Then
            ts.Close
            ReserveJobResultFile = strPath
            Exit Function
        End If
        Err.Clear
    Next lngAttempt

    Log.Error eelWarning, T("Unable to reserve a worker result file in {0}", var0:=strFolder), _
        ModuleName(Me) & ".ReserveJobResultFile"

End Function


'---------------------------------------------------------------------------------------
' Procedure : JobResultFromContent
' Author    : Ricardo Hernandez (Notarnet)
' Date      : 9/1/2026
' Purpose   : Decide whether what was read from a result file is a terminal answer.
'           :
'           : THREE OUTCOMES, AND THE RETURN VALUE IS A SEPARATE QUESTION FROM THE
'           : VERDICT. The function returns True when the file contained a complete
'           : answer -- whatever that answer was -- and False when it did not. The
'           : answer itself comes back in varResult as True, False, or Empty for an
'           : explicit unknown. Those two must stay separate: "the job is finished and
'           : the result is unknown" and "the file is not finished being written" are
'           : both Empty in varResult, and only the return value tells them apart.
'           : Getting this wrong would either complete a job that has not answered or
'           : leave a finished job in the queue until it times out.
'           :
'           : The worker publishes a JSON envelope carrying "accessible": true, false
'           : or null. An earlier format put a single character on line 1 ("1", "0",
'           : "U"); that form is no longer written and is not accepted here, because a
'           : parser that took both would keep passing if the worker silently reverted.
'           :
'           : Anything unrecognised leaves varResult untouched and returns False, so a
'           : half-written file cannot become a negative result. That matters more than
'           : it sounds: the worker stages to a temporary name and renames into place,
'           : so a reader should never see a partial file -- but the reader must not
'           : depend on the writer being careful.
'           :
'           : Friend scope keeps this testable without exposing it through COM.
'---------------------------------------------------------------------------------------
'
Friend Function JobResultFromContent(ByVal strContent As String, _
                                     ByRef varResult As Variant) As Boolean

    Dim dEnvelope As Dictionary
    Dim strTrimmed As String
    Dim strVerdictField As String

    strTrimmed = Trim$(strContent)
    If Len(strTrimmed) = 0 Then Exit Function

    ' Cheap shape check before the parser. ParseJson RAISES on malformed input, and
    ' a truncated file is the expected case here rather than an exceptional one -- a
    ' job whose result is still being written is read on every poll. Letting that
    ' raise and catching it would work, but it would also fill the log with errors
    ' for something entirely normal.
    If Left$(strTrimmed, 1) <> "{" Then Exit Function

    ' Even with the shape check, the parse can still fail on a file that is
    ' truncated mid-object, which looks well formed at the first character. The
    ' error is expected and must be cleared: LogUnhandledErrors would otherwise
    ' report a routine partial read, and during an unattended build that means a
    ' modal dialog for something that resolves itself on the next poll.
    LogUnhandledErrors
    On Error Resume Next
    Set dEnvelope = ParseJson(strTrimmed)
    If Err Then
        Err.Clear
        Exit Function
    End If
    On Error GoTo 0

    If dEnvelope Is Nothing Then Exit Function

    ' A job that reported failure is a FINISHED job with an UNKNOWN verdict, not a
    ' job that answered False. Collapsing it to False would hand the caller a
    ' definite answer it would act on -- and the whole reason the envelope carries a
    ' reason is so the caller can log a cause instead of an absence.
    If Not dEnvelope.Exists("success") Then Exit Function
    If Not CBool(dEnvelope("success")) Then
        varResult = Empty
        JobResultFromContent = True
        Exit Function
    End If

    ' A successful envelope must carry a VERDICT FIELD, and which field that is
    ' depends on the job.
    '
    ' THIS WAS HARDCODED TO "accessible" AND IT MADE A WORKING JOB LOOK BROKEN.
    ' When the accessibility probe was the only job type, one field name was the
    ' whole contract. Two more job types now answer through this same reader and
    ' they answer in their own words: a save reports "saved", an uninstall reports
    ' "removed". Their envelopes were well formed, complete, and unreadable -- so
    ' the job stayed in the queue and the caller waited out its entire timeout for
    ' work that had already succeeded.
    '
    ' The field is named by the JOB rather than guessed from the envelope's shape.
    ' Accepting the first boolean-looking field would make the reader agree with
    ' whatever it was sent, including an envelope carrying the wrong one.
    strVerdictField = VerdictFieldFor(dEnvelope)

    ' No recognised verdict field is a contract mismatch, not an unknown: treating
    ' it as unknown would let a worker that publishes the wrong shape look like one
    ' reporting honestly.
    If Len(strVerdictField) = 0 Then Exit Function

    ' Null is the explicit unknown -- the job ran and could not tell. It arrives
    ' from the parser as Null rather than Empty, so both are accepted here; the
    ' caller's contract is Empty, which is what gets assigned.
    If IsNull(dEnvelope(strVerdictField)) Or IsEmpty(dEnvelope(strVerdictField)) Then
        varResult = Empty
    Else
        varResult = CBool(dEnvelope(strVerdictField))
    End If

    JobResultFromContent = True

End Function


'---------------------------------------------------------------------------------------
' Procedure : VerdictFieldFor
' Author    : bclothier
' Date      : 9/18/2026
' Purpose   : Which field in this envelope carries the job's answer.
'           :
'           : EACH JOB TYPE ANSWERS IN ITS OWN WORD, and that is the right shape: a
'           : probe reports whether the database is "accessible", a save reports
'           : whether the project is "saved", an uninstall reports whether the add-in
'           : was "removed". A single generic name would read worse in every envelope
'           : and tell a reader less.
'           :
'           : MATCHED BY JOB ID, NOT BY LOOKING FOR A BOOLEAN. Taking whichever
'           : boolean-looking field appears first would make this agree with whatever
'           : it was sent -- including an envelope carrying the wrong field for its
'           : job, which is exactly the mismatch worth catching. The id is the job's
'           : own declaration of what it is, so a disagreement between the id and the
'           : fields present is reported as no verdict rather than resolved by guessing.
'           :
'           : An unrecognised id falls back to checking every known field. A worker
'           : newer than this add-in may publish a job type this build has never heard
'           : of, and refusing a well-formed envelope on that basis would strand a job
'           : in the queue until it timed out -- the failure this whole function
'           : exists to avoid.
'---------------------------------------------------------------------------------------
'
Private Function VerdictFieldFor(dEnvelope As Dictionary) As String

    Dim strId As String
    Dim varField As Variant

    If dEnvelope Is Nothing Then Exit Function

    ' Nz2 rather than CStr, and the difference matters here. The parser yields a
    ' Variant, and JSON null arrives as Null -- on which CStr raises rather than
    ' returning an empty string. An id of null must fall through to the Case Else
    ' and be resolved by the fields present, not take down the poll it runs inside.
    If dEnvelope.Exists("id") Then strId = Nz2(dEnvelope("id"), vbNullString)

    Select Case strId
        Case "check_db_accessible"
            If dEnvelope.Exists("accessible") Then VerdictFieldFor = "accessible"
        Case "save_vba_project"
            If dEnvelope.Exists("saved") Then VerdictFieldFor = "saved"
        Case "uninstall"
            If dEnvelope.Exists("removed") Then VerdictFieldFor = "removed"
        Case Else
            ' Unknown job type: accept any field this build recognises rather than
            ' stranding the job. Ordered, so a malformed envelope carrying two of
            ' them resolves the same way every time instead of by dictionary order.
            For Each varField In Array("accessible", "saved", "removed")
                If dEnvelope.Exists(CStr(varField)) Then
                    VerdictFieldFor = CStr(varField)
                    Exit For
                End If
            Next varField
    End Select

End Function


'---------------------------------------------------------------------------------------
' Procedure : AccessibilityFromProbeResult
' Author    : Adam Waller
' Date      : 9/7/2026
' Purpose   : Collapse a probe transport result to the conservative Boolean the build
'           : callers need. Empty/unknown is False. Logging stays at the policy
'           : boundary in modBuild so tests can assert the decision without writing
'           : to the session log.
'---------------------------------------------------------------------------------------
'
Friend Function AccessibilityFromProbeResult(ByVal varResult As Variant) As Boolean
    If IsEmpty(varResult) Then Exit Function
    AccessibilityFromProbeResult = CBool(varResult)
End Function


'---------------------------------------------------------------------------------------
' Procedure : WorkerCanReadDatabaseFormat
' Purpose   : Can the out-of-process engine read this database's file format at all?
'           :
'           : ASKED BEFORE THE PROBE IS LAUNCHED, because a "no" here is not a fact about
'           : the database -- it is a fact about the worker. A file format newer than the
'           : standalone engine understands is refused with error 3956 ("requires a newer
'           : version of Microsoft Access") no matter how accessible the file actually is,
'           : so probing it would spend a worker launch and a timeout window to obtain a
'           : verdict that is guaranteed wrong.
'           :
'           : THE COMPARISON IS ASKED OF THE ENGINE, NOT HARD-CODED. An explicit list of
'           : readable formats would be a guess with a shelf life: it has to be revisited
'           : every time either the file format or the engine moves, and the failure mode
'           : is silent -- a newly readable format keeps being skipped. DBEngine.Version
'           : reports what the engine supports and Database.Version what the file needs,
'           : so when a future ACE learns to read 16.7 this starts probing it with no
'           : code change here.
'           :
'           : Numeric comparison via Val, not string comparison: "16.7" > "16.0" happens
'           : to sort correctly, but a hypothetical "16.10" would not.
'           :
'           : Unreadable is NOT a failure and must not be logged as one. Nothing went
'           : wrong -- the check simply cannot be performed out of process, and the caller
'           : takes the safe branch on purpose. The warning belongs at that policy
'           : boundary in modBuild, which is also where the reason is worth naming.
'           :
'           : WHY THE HOSTS DISAGREE IS UNRESOLVED. The same ProgID, the same resolved
'           : ACEDAO.DLL and the same DBEngine.Version of 16.0 will open a 16.7 file from
'           : inside Access or Excel and refuse it from a bare process. DAO and OLEDB
'           : both refuse it, and no newer DAO ProgID is registered, so this is routed
'           : around rather than explained.
'---------------------------------------------------------------------------------------
'
Friend Function WorkerCanReadDatabaseFormat(ByVal dblFileVersion As Double, _
    ByVal dblEngineVersion As Double) As Boolean

    ' An unreadable version on either side is not evidence of anything. Probe, and let
    ' the probe report what it finds: refusing to check on the strength of a value we
    ' could not read would turn a missing reading into a verdict.
    If dblFileVersion <= 0 Or dblEngineVersion <= 0 Then
        WorkerCanReadDatabaseFormat = True
        Exit Function
    End If

    WorkerCanReadDatabaseFormat = (dblFileVersion <= dblEngineVersion)

End Function


'---------------------------------------------------------------------------------------
' Procedure : CurrentDatabaseFormatIsReadableOutOfProcess
' Purpose   : Take both version readings for the database the probe would target, and
'           : report whether it is worth probing.
'           :
'           : THE SUBJECT IS THE CURRENT DATABASE, matching the probe's payload. It must
'           : be CurrentDb and never CodeDb: CodeDb is the add-in, and reading its format
'           : instead would answer confidently about the wrong file -- the same trap
'           : BuildWorkerRequest documents, pointing the other way.
'           :
'           : Any failure to read a version returns True, so a database that cannot be
'           : interrogated is probed rather than skipped.
'---------------------------------------------------------------------------------------
'
Friend Function CurrentDatabaseFormatIsReadableOutOfProcess() As Boolean

    Dim dblFile As Double
    Dim dblEngine As Double

    On Error Resume Next
    dblFile = Val(CurrentDb.Version)
    dblEngine = Val(DBEngine.Version)
    If Err.Number <> 0 Then
        Err.Clear
        CurrentDatabaseFormatIsReadableOutOfProcess = True
        Exit Function
    End If
    On Error GoTo 0

    CurrentDatabaseFormatIsReadableOutOfProcess = _
        WorkerCanReadDatabaseFormat(dblFile, dblEngine)

End Function


'---------------------------------------------------------------------------------------
' Procedure : CurrentDatabaseFormatDescription
' Purpose   : The two version readings, for the warning that says why the check was
'           : skipped. A warning naming neither version leaves the reader to rediscover
'           : which formats are involved, which is most of the work.
'---------------------------------------------------------------------------------------
'
Friend Function CurrentDatabaseFormatDescription() As String

    Dim strFile As String
    Dim strEngine As String

    On Error Resume Next
    strFile = CStr(CurrentDb.Version)
    strEngine = CStr(DBEngine.Version)
    Err.Clear
    On Error GoTo 0

    If Len(strFile) = 0 Then strFile = "unknown"
    If Len(strEngine) = 0 Then strEngine = "unknown"

    CurrentDatabaseFormatDescription = "file format " & strFile & _
        ", out-of-process engine " & strEngine

End Function


'---------------------------------------------------------------------------------------
' Procedure : QueueFileResultJob
' Author    : Adam Waller
' Date      : 9/7/2026
' Purpose   : Test seam: enqueue a file-channel job without launching wscript.
'           : Returns Nothing when the key is already queued.
'---------------------------------------------------------------------------------------
'
Friend Function QueueFileResultJob(strKey As String, strAction As String, _
    strResultFile As String, Optional dblTimeoutSeconds As Double = 10) As clsJob

    Dim strHash As String
    Dim cJob As clsJob

    If Me.Queue Is Nothing Then Set Me.Queue = New Dictionary
    strHash = JobKeyHash(strKey, strAction)
    If Me.Queue.Exists(strHash) Then Exit Function

    Set cJob = New clsJob
    cJob.KeyHash = strHash
    cJob.Action = strAction
    cJob.Start = Perf.MicroTimer
    cJob.Timeout = cJob.Start + dblTimeoutSeconds
    cJob.ResultFile = strResultFile
    Me.Queue.Add strHash, cJob
    Set QueueFileResultJob = cJob

End Function


'---------------------------------------------------------------------------------------
' Procedure : TimeoutSeverity
' Author    : Adam Waller
' Date      : 11/30/2026
' Purpose   : The level at which a timed-out job of this action is logged.
'           :
'           : A TIMEOUT IS AN ERROR UNLESS THE CALLER HAS AN ANSWER FOR "NO ANSWER".
'           :
'           : The accessibility check is the one that does. Its caller treats an
'           : unknown result as "not accessible" and reopens the database in shared
'           : mode, which is always safe, and logs its own warning saying so. The
'           : check is also the job most exposed to its deadline: one budget pays for
'           : the worker's launch and for opening the database from a second engine
'           : while this one still holds it. Logging that timeout as an error counted
'           : a diagnostic against a build whose objects had all imported, and a
'           : build log with an error is a failed build to anything reading it.
'           :
'           : Every other action's result IS the work -- a save, an install -- so
'           : losing it stays an error. So does an action this class does not know,
'           : and a wait on the whole queue.
'---------------------------------------------------------------------------------------
'
Friend Function TimeoutSeverity(strAction As String) As eErrorLevel
    Select Case strAction
        Case "CheckDatabaseAccessible"
            TimeoutSeverity = eelWarning
        Case Else
            TimeoutSeverity = eelError
    End Select
End Function


'---------------------------------------------------------------------------------------
' Procedure : ExpireJob
' Author    : Adam Waller
' Date      : 9/7/2026
' Purpose   : Mark a job expired, delete its result file, and drop it from the queue.
'           : A late worker write to the old path is then ignored because polling only
'           : looks at queued jobs.
'---------------------------------------------------------------------------------------
'
Friend Sub ExpireJob(cJob As clsJob)
    If cJob Is Nothing Then Exit Sub
    cJob.ResultExpired = True
    If Len(cJob.ResultFile) > 0 Then
        ' BOTH FILES, and the ready file first. A job expires precisely when the worker
        ' was slow, so it is the case MOST likely to publish afterwards -- a launch
        ' stall of nineteen seconds against a fifteen-second deadline has been measured.
        ' Deleting only the reservation would leave its answer behind for good: nothing
        ' polls an unqueued job, so no later pass would ever collect or clean it.
        DeleteFile cJob.ResultFile & RESULT_READY_SUFFIX
        DeleteFile cJob.ResultFile
        cJob.ResultFile = vbNullString
    End If
    If Not Me.Queue Is Nothing Then
        If Me.Queue.Exists(cJob.KeyHash) Then Me.Queue.Remove cJob.KeyHash
    End If
End Sub


'---------------------------------------------------------------------------------------
' Procedure : PollJobResults
' Author    : Adam Waller
' Date      : 8/23/2026
' Purpose   : Pick up results delivered through the file channel and hand them to
'           : ReturnWorker, so job logging and queue removal stay in one place.
'           : Anything other than a terminal token is left alone and retried on the
'           : next interval. The job timeout bounds the retrying.
'---------------------------------------------------------------------------------------
'
Friend Sub PollJobResults()

    Dim varKey As Variant
    Dim colKeys As Collection
    Dim cJob As clsJob

    If Me.Queue Is Nothing Then Exit Sub
    If Me.Queue.Count = 0 Then Exit Sub

    Set colKeys = New Collection
    For Each varKey In Me.Queue.Keys
        colKeys.Add CStr(varKey)
    Next varKey

    For Each varKey In colKeys
        If Me.Queue.Exists(CStr(varKey)) Then
            Set cJob = Me.Queue(CStr(varKey))
            If Len(cJob.ResultFile) > 0 Then ConsumeJobResultFile cJob
        End If
    Next varKey

End Sub


'---------------------------------------------------------------------------------------
' Procedure : ConsumeJobResultFile
' Author    : Adam Waller
' Date      : 9/7/2026
' Purpose   : Read one job's result file. File observation errors are retried; queue
'           : completion must succeed before the file is deleted.
'---------------------------------------------------------------------------------------
'
Private Sub ConsumeJobResultFile(cJob As clsJob)

    Dim strContent As String
    Dim varResult As Variant
    Dim strReady As String

    ' POLL THE READY FILE, NEVER THE RESERVATION.
    '
    ' cJob.ResultFile is the reservation -- the empty file created at dispatch that owns
    ' this job's name, and the path the worker was handed. THIS LOOP is what made
    ' publishing fail: it re-opened that path roughly every 7 ms, and a rename with
    ' REPLACE_EXISTING cannot complete while its destination is open, so the worker lost
    ' the race and reported failure for jobs that had already produced a correct answer.
    '
    ' The worker now publishes to the ready path instead. Nothing holds that open: its
    ' existence is tested here, and it is read exactly once, after it appears.
    strReady = cJob.ResultFile & RESULT_READY_SUFFIX

    If cJob.ResultExpired Then
        ' Both files go. The reservation is this job's claim on its name and the ready
        ' file is its answer; leaving either behind would outlive the job it belongs to.
        DeleteFile strReady
        DeleteFile cJob.ResultFile
        cJob.ResultFile = vbNullString
        Exit Sub
    End If

    If Not FileExistsSafe(strReady) Then Exit Sub
    If Not TryReadJobResult(strReady, strContent) Then Exit Sub
    If Not JobResultFromContent(strContent, varResult) Then Exit Sub
    If Not Me.Queue.Exists(cJob.KeyHash) Then
        DeleteFile strReady
        DeleteFile cJob.ResultFile
        cJob.ResultFile = vbNullString
        Exit Sub
    End If

    cJob.Result = varResult
    Me.ReturnWorker cJob.KeyHash, varResult
    If Me.Queue.Exists(cJob.KeyHash) Then Exit Sub

    DeleteFile strReady
    DeleteFile cJob.ResultFile
    cJob.ResultFile = vbNullString

End Sub


'---------------------------------------------------------------------------------------
' Procedure : TryReadJobResult
' Author    : Adam Waller
' Date      : 9/7/2026
' Purpose   : Read a short result file without using ReadFile, whose Perf frame is
'           : not closed when LoadFromFile fails. A sharing violation is retried on
'           : the next poll interval rather than treated as a verdict.
'---------------------------------------------------------------------------------------
'
Private Function TryReadJobResult(strPath As String, ByRef strContent As String) As Boolean

    Dim stm As ADODB.Stream

    LogUnhandledErrors
    On Error Resume Next

    Set stm = New ADODB.Stream
    stm.Charset = "utf-8"
    stm.Open
    stm.LoadFromFile strPath
    If Err.Number = 0 Then
        strContent = stm.ReadText
        If Err.Number = 0 Then
            If Left$(strContent, 1) = ChrW$(&HFEFF) Then strContent = Mid$(strContent, 2)
            TryReadJobResult = True
        End If
    End If
    stm.Close
    Err.Clear

End Function


'---------------------------------------------------------------------------------------
' Procedure : FileExistsSafe
' Author    : Adam Waller
' Date      : 9/7/2026
' Purpose   : Existence check that swallows a transient scan error instead of raising.
'---------------------------------------------------------------------------------------
'
Private Function FileExistsSafe(strPath As String) As Boolean
    LogUnhandledErrors
    On Error Resume Next
    FileExistsSafe = FSO.FileExists(strPath)
    If Err.Number Then Err.Clear
End Function


'---------------------------------------------------------------------------------------
' Procedure : LogOutstandingJobStates
' Author    : bclothier
' Date      : 9/18/2026
' Purpose   : Record what each job still in the queue was doing when we gave up.
'           :
'           : A timeout says only that the deadline passed, and the candidate causes
'           : need opposite responses: a job that had already PUBLISHED points at a
'           : race in the wait loop, one still RUNNING points at the budget, one that
'           : DIED points at the job, and one that NEVER LAUNCHED points at the launch.
'           : Without this, all four produce the same line.
'           :
'           : Must be called BEFORE the expiry that deletes the result files, or every
'           : state reads as never launched -- which would be the one reading this
'           : cannot afford to invent, since it is also a real state.
'           :
'           : Never raises and never fails the caller. A diagnostic that broke the path
'           : it reports on would cost more than the information is worth.
'---------------------------------------------------------------------------------------
'
Private Sub LogOutstandingJobStates()

    Dim varKey As Variant
    Dim cJob As clsJob

    LogUnhandledErrors
    On Error Resume Next

    If Me.Queue Is Nothing Then GoTo Finished

    For Each varKey In Me.Queue.Keys
        Set cJob = Me.Queue(varKey)
        If Not cJob Is Nothing Then
            Log.Add "  [job] " & cJob.Action & " (" & cJob.KeyHash & ") state: " & _
                modRunVbaJobs.JobState(cJob.ResultFile), False
        End If
    Next varKey

Finished:
    If Err Then Err.Clear
    On Error GoTo 0

End Sub


'---------------------------------------------------------------------------------------
' Procedure : ExpireFileChannelJobs
' Author    : Adam Waller
' Date      : 9/7/2026
' Purpose   : After an overall wait timeout, expire remaining file-channel jobs so a
'           : late write cannot complete a later operation.
'---------------------------------------------------------------------------------------
'
Private Sub ExpireFileChannelJobs()

    Dim varKey As Variant
    Dim colJobs As Collection
    Dim cJob As clsJob

    If Me.Queue Is Nothing Then Exit Sub
    Set colJobs = New Collection
    For Each varKey In Me.Queue.Keys
        Set cJob = Me.Queue(varKey)
        If Len(cJob.ResultFile) > 0 Then colJobs.Add cJob
    Next varKey
    For Each cJob In colJobs
        ExpireJob cJob
    Next cJob

End Sub


'---------------------------------------------------------------------------------------
' Procedure : RemoveWorkerJobsFolder
' Author    : Adam Waller
' Date      : 9/7/2026
' Purpose   : Remove leftover result files when the helper script is disabled or
'           : uninstalled.
'---------------------------------------------------------------------------------------
'
Private Sub RemoveWorkerJobsFolder()

    Dim strFolder As String

    strFolder = WorkerJobsFolder
    If DebugMode(True) Then On Error GoTo 0 Else On Error Resume Next
    If FSO.FolderExists(strFolder) Then FSO.DeleteFolder strFolder, True
    CatchAny eelWarning, T("Unable to remove worker result folder: {0}", var0:=strFolder), _
        ModuleName(Me) & ".RemoveWorkerJobsFolder"

End Sub


'---------------------------------------------------------------------------------------
' Procedure : Class_Initialize
' Author    : Adam Waller
' Date      : 3/2/2023
' Purpose   : Initialize the worker queue.
'---------------------------------------------------------------------------------------
'
Private Sub Class_Initialize()
    Set Me.Queue = New Dictionary
End Sub


'---------------------------------------------------------------------------------------
' Procedure : ReturnWorker
' Author    : Adam Waller
' Date      : 3/2/2023
' Purpose   : Complete any post-call processes and remove from job queue.
'---------------------------------------------------------------------------------------
'
Public Function ReturnWorker(strKey As String, varParams As Variant)

    Dim cJob As clsJob

    ' Guard clause in case the code is stopped while workers are running.
    If Me.Queue Is Nothing Then Exit Function

    ' Make sure this job exists in the queue
    If Not Me.Queue.Exists(strKey) Then
        Log.Error eelError, "Returned worker not found in job queue: " & strKey, _
            ModuleName(Me) & ".ReturnWorker"
        Exit Function
    Else
        Set cJob = Me.Queue(strKey)
    End If

    ' Store the return value on the job so the caller that holds this
    ' reference can read it after the queue entry is removed.
    cJob.Result = varParams

    ' Log and remove from job queue
    With cJob
        Log.Add "Worker job " & .Action & " (" & .KeyHash & ") completed in " & _
            Round(Perf.MicroTimer - .Start, 2) & " seconds.", False
    End With
    Set cJob = Nothing
    Me.Queue.Remove strKey

End Function
