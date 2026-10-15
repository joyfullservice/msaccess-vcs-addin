Attribute VB_Name = "modRunVbaJobs"
'---------------------------------------------------------------------------------------
' Module    : modRunVbaJobs
' Author    : bclothier
' Date      : 9/14/2026
' Purpose   : Mechanics behind the dispatch/collect API: reserving a job id, writing the
'           : request file, launching the worker, and reading a result back.
'           :
'           : WHY DISPATCH AND COLLECT ARE SEPARATE CALLS. Every CodeModule edit that
'           : lands while VBA is executing causes a deferred reset of this project's
'           : state - measured five times out of five, with the edit provably inside the
'           : executing frame. The worker edits the scratch companion's module in this
'           : process, so the add-in has to be IDLE when that lands. Returning a job id
'           : and letting the
'           : caller come back is the only known way to be idle at the right moment; a
'           : synchronous call keeps this frame on the stack for exactly the window that
'           : wipes it.
'           :
'           : NOTHING ABOUT A JOB IS HELD IN MEMORY HERE. The job id names a file, and
'           : collect reads that file. Anything remembered between dispatch and collect
'           : would be remembered across the window where this project's state is at
'           : risk, which is the problem this design exists to avoid.
'---------------------------------------------------------------------------------------
Option Compare Database
Option Private Module
Option Explicit
'@Folder("Integration")

Private Const ModuleName As String = "modRunVbaJobs"

' WHERE A FINISHED RESULT LANDS, as distinct from the file that owns the job's name.
'
' Must match JobContract.RESULT_READY_SUFFIX on the worker side. The two cannot share a
' declaration -- one is VBA and the other twinBASIC -- so this is a repeated literal,
' and TestReadyPathSuffixMatchesTheWorkerContract asserts they have not drifted. A
' silent disagreement here means the worker publishes where nobody looks and every job
' reports a timeout despite succeeding.
Public Const RESULT_READY_SUFFIX As String = ".done"

' Liveness is read through the process API rather than WMI. The VBScript worker
' used a WMI query per second to wait for a pid; this is asked once, costs no
' subprocess, and cannot be blocked by a WMI service that is slow or unavailable.
Private Declare PtrSafe Function OpenProcess Lib "kernel32" ( _
    ByVal dwDesiredAccess As Long, ByVal bInheritHandle As Long, _
    ByVal dwProcessId As Long) As LongPtr
Private Declare PtrSafe Function CloseHandle Lib "kernel32" ( _
    ByVal hObject As LongPtr) As Long
Private Declare PtrSafe Function GetExitCodeProcess Lib "kernel32" ( _
    ByVal hProcess As LongPtr, ByRef lpExitCode As Long) As Long

' PROCESS_QUERY_LIMITED_INFORMATION. The narrowest right that answers the
' question: it is granted for processes this user could not otherwise open, so a
' worker running at a different integrity level still reads correctly.
Private Const PROCESS_QUERY_LIMITED_INFO As Long = &H1000

' Returned by GetExitCodeProcess while a process is still running. A process that
' genuinely exited with this code is indistinguishable -- a documented Win32 wart
' -- but the consequence here is a dead job reading as running, which is the
' status quo and is caught by the caller's timeout.
Private Const STILL_ACTIVE As Long = 259

' The suffix the WORKER appends to a result path. Both sides must agree, and this
' is the add-in's half of that agreement.
Private Const JOB_MARKER_SUFFIX As String = ".started"

' Beside the result, like the marker. The worker appends the same suffix.
Private Const JOB_HEARTBEAT_SUFFIX As String = ".beat"

' A run_vba job's live report, written by the worker's observer while the payload
' runs: "running", or "wedged" with the dialog's report. The same
' convention as the marker: the worker appends the suffix to the result path.
Public Const JOB_STATUS_SUFFIX As String = ".status"

' The four states a job can be in, plus the honest refusal.
Public Const JOB_STATE_NEVER_LAUNCHED As String = "never_launched"
Public Const JOB_STATE_RUNNING        As String = "running"
Public Const JOB_STATE_DIED           As String = "died"
Public Const JOB_STATE_DONE           As String = "done"
Public Const JOB_STATE_UNKNOWN        As String = "unknown"

' Job types the worker understands. Echo needs no Access, no scratch module and no
' payload, so it answers "is the dispatch path alive?" on its own - which is the
' question worth asking when a real job fails and the cause could be the transport
' or the work itself.
Public Const JOB_TYPE_ECHO As String = "echo"
Public Const JOB_TYPE_RUN_VBA As String = "run_vba"
' Run the worker's own unit suites / the ribbon library's, for the add-in's test runner.
Public Const JOB_TYPE_RUN_TESTS As String = "run_tests"
Public Const JOB_TYPE_RUN_LIBRARY_TESTS As String = "run_library_tests"


'---------------------------------------------------------------------------------------
' Procedure : DispatchJob
' Purpose   : Write the request, launch the worker, and return the job id immediately.
'           : Returns an empty string if the job could not be dispatched, with the
'           : reason in strError.
'           :
'           : The job id is the RESULT FILE'S base name. That is deliberate: it means a
'           : caller holding an id can find its result with no lookup table, and there is
'           : no in-memory map to be lost if this project's state resets between the two
'           : calls.
'---------------------------------------------------------------------------------------
'
Public Function DispatchJob(ByVal strJobType As String, _
                            ByVal strPayload As String, _
                            ByRef strError As String, _
                            Optional ByVal dExtraFields As Dictionary, _
                            Optional ByRef strWorkerPath As String) As String

    Dim cWorker As clsWorker
    Dim strResultFile As String
    Dim strRequestFile As String
    Dim strJobId As String
    Dim strRequest As String
    Dim strCommand As String

    If DebugMode(True) Then On Error GoTo 0 Else On Error Resume Next

    strError = vbNullString

    Set cWorker = New clsWorker

    ' Reserve the result path first. The reservation is an exclusive create-new
    ' including this process id, so two Access instances running jobs at the same
    ' time cannot pick the same name.
    strResultFile = cWorker.ReserveJobResultFile(strJobType)
    If CatchAny(eelWarning, T("Unable to reserve a job result file"), _
        ModuleName & ".DispatchJob") Or Len(strResultFile) = 0 Then
        strError = T("Could not reserve a result file for the job")
        Exit Function
    End If

    ' The job id is the reserved file's base name; the reservation names it
    ' ".result", so collect must look for that same extension. Deriving the id
    ' with GetBaseName and then rebuilding the path with a DIFFERENT extension
    ' is how the two halves came to disagree about one file.
    strJobId = FSO.GetBaseName(strResultFile)
    strRequestFile = cWorker.WorkerJobsFolder & PathSep & strJobId & ".request.json"

    strRequest = BuildJobRequest(strJobType, strPayload, strResultFile, dExtraFields)

    WriteFile strRequest, strRequestFile
    If CatchAny(eelWarning, T("Unable to write the job request file: {0}", var0:=strRequestFile), _
        ModuleName & ".DispatchJob") Then
        strError = T("Could not write the job request")
        Exit Function
    End If

    ' THE WORKER EMBEDDED IN THIS ADD-IN, as every other launch uses: an installed
    ' worker older than this add-in would not know the job it is handed.
    strWorkerPath = modWorkerBinary.WorkerLaunchPath(strJobType)
    strCommand = """" & strWorkerPath & """ --job """ & strRequestFile & """"

    ' vbHide, and no wait. Waiting here would put this frame back on the stack for
    ' the duration of the job, which is the condition that resets project state.
    Shell strCommand, vbHide
    If CatchAny(eelError, T("Unable to launch the worker: {0}", var0:=strCommand), _
        ModuleName & ".DispatchJob") Then
        strError = T("Could not launch the worker")
        Exit Function
    End If

    DispatchJob = strJobId

End Function


'---------------------------------------------------------------------------------------
' Procedure : JobMarkerPath
' Author    : bclothier
' Date      : 9/17/2026
' Purpose   : The marker file the worker writes beside a job's result.
'           :
'           : THE TWO SIDES MUST AGREE ON THIS PATH. The worker appends the suffix to
'           : the result path it was given; this must compute the same thing. If they
'           : ever diverged, every job would read as 'never launched' -- which is a
'           : silent failure that looks exactly like the condition being detected.
'---------------------------------------------------------------------------------------
'
Public Function JobMarkerPath(ByVal strResultFile As String) As String

    ' An empty result path has no marker path. Returning a bare suffix would
    ' name a file in whatever folder the process happened to be in.
    If Len(Trim$(strResultFile)) = 0 Then Exit Function

    JobMarkerPath = strResultFile & JOB_MARKER_SUFFIX

End Function


'---------------------------------------------------------------------------------------
' Procedure : JobHeartbeatPath
' Author    : bclothier
' Date      : 9/30/2026
' Purpose   : The heartbeat file a test-run job writes beside its result, so a waiter
'           : can tell a slow run from a stuck one. The same contract as the marker
'           : above: the worker appends its suffix to the result path it was given, and
'           : this must compute the same thing.
'---------------------------------------------------------------------------------------
'
Public Function JobHeartbeatPath(ByVal strResultFile As String) As String
    If Len(Trim$(strResultFile)) = 0 Then Exit Function
    JobHeartbeatPath = strResultFile & JOB_HEARTBEAT_SUFFIX
End Function


'---------------------------------------------------------------------------------------
' Procedure : JobStatusPath
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : The live report the worker writes beside a run_vba job's result. The same
'           : contract as the marker: the worker appends its suffix to the result path.
'---------------------------------------------------------------------------------------
'
Public Function JobStatusPath(ByVal strResultFile As String) As String
    If Len(Trim$(strResultFile)) = 0 Then Exit Function
    JobStatusPath = strResultFile & JOB_STATUS_SUFFIX
End Function


'---------------------------------------------------------------------------------------
' Procedure : JobDialogReport
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : The report of the dialog a running job is wedged on, as the JSON object the
'           : worker wrote; empty when the job is not wedged, not running, or has no
'           : report. Read from the job's files only -- nothing here touches Access.
'---------------------------------------------------------------------------------------
'
Public Function JobDialogReport(ByVal strJobId As String) As String

    Dim strReservation As String
    Dim strStatus As String
    Dim dStatus As Dictionary

    On Error Resume Next

    ' THIS IS IN THE POLL LOOP, so the cheap question comes first: most jobs have
    ' no status file at all (every job type but run_vba), and one existence check
    ' answers them.
    strReservation = JobReservationPath(strJobId)
    If Len(strReservation) = 0 Then Exit Function
    If Not FSO.FileExists(JobStatusPath(strReservation)) Then Exit Function

    ' A dead worker's last report is not a live wedge.
    If JobState(strReservation) <> JOB_STATE_RUNNING Then Exit Function

    strStatus = ReadFileSafe(JobStatusPath(strReservation))
    If Len(Trim$(strStatus)) = 0 Then Exit Function
    Set dStatus = ParseJson(strStatus)
    If dStatus Is Nothing Then Exit Function
    If Nz2(dStatus("state"), vbNullString) <> "wedged" Then Exit Function
    If Not IsObject(dStatus("dialog")) Then Exit Function

    JobDialogReport = ConvertToJson(dStatus("dialog"))
    Err.Clear

End Function


'---------------------------------------------------------------------------------------
' Procedure : JobIsLive
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : True when strFilePath belongs to a job whose worker is still running. The
'           : stale-file sweep skips those: a job left wedged for an hour is waiting for
'           : an answer, and deleting its files would leave nothing to collect.
'---------------------------------------------------------------------------------------
'
Public Function JobIsLive(ByVal strFilePath As String) As Boolean

    Dim strName As String
    Dim lngAt As Long

    On Error Resume Next

    ' Every file of a job is named <id>.result... or <id>.request.json.
    strName = FSO.GetFileName(strFilePath)
    lngAt = InStr(1, strName, ".result", vbTextCompare)
    If lngAt = 0 Then lngAt = InStr(1, strName, ".request.json", vbTextCompare)
    If lngAt <= 1 Then Exit Function

    JobIsLive = (JobState(BuildPath2(FSO.GetParentFolderName(strFilePath), _
        Left$(strName, lngAt - 1) & ".result")) = JOB_STATE_RUNNING)
    Err.Clear

End Function


'---------------------------------------------------------------------------------------
' Procedure : RunVbaRequestFields
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : The fields a run_vba request carries besides the payload: this instance's
'           : window handle, the current database (the job refuses if it has
'           : changed by the time it runs), and the add-in's own file (the job calls its
'           : API by its file's path, never by project name). False, with the reason, when there is no current
'           : database to run against.
'---------------------------------------------------------------------------------------
'
Public Function RunVbaRequestFields(ByRef dFields As Dictionary, ByRef strError As String) As Boolean

    Dim strHost As String

    strError = vbNullString
    On Error Resume Next
    strHost = CurrentProject.FullName
    Err.Clear
    On Error GoTo 0

    If Len(strHost) = 0 Then
        strError = T("No database is open, so there is nothing for the code to run against")
        Exit Function
    End If

    If dFields Is Nothing Then Set dFields = New Dictionary
    dFields("hwnd") = CStr(Application.hWndAccessApp)
    dFields("host_path") = strHost
    dFields("addin_path") = CodeProject.FullName
    RunVbaRequestFields = True

End Function


'---------------------------------------------------------------------------------------
' Procedure : JobWorkerPid
' Author    : bclothier
' Date      : 9/30/2026
' Purpose   : The process id the worker wrote into a job's started marker, or 0 when
'           : there is no marker yet or it cannot be read. Needed to END a worker that
'           : has stalled; JobRunState reads the same file to decide whether it lives.
'---------------------------------------------------------------------------------------
'
Public Function JobWorkerPid(ByVal strJobId As String) As Long
    Dim strMarker As String
    On Error Resume Next
    If Len(strJobId) = 0 Then Exit Function
    strMarker = JobReservationPath(strJobId) & JOB_MARKER_SUFFIX
    If Not FSO.FileExists(strMarker) Then Exit Function
    JobWorkerPid = Val(Nz2(ReadFile(strMarker), vbNullString))
    Err.Clear
End Function


'---------------------------------------------------------------------------------------
' Procedure : ProcessIsRunning
' Author    : bclothier
' Date      : 9/17/2026
' Purpose   : Is a process with this id alive?
'           :
'           : Queried by id rather than through a kept handle, and that is forced by
'           : the design rather than chosen: the collector runs in a LATER TURN, and
'           : often in a different process, so there is no handle from the launch to
'           : hold on to. That is the whole point of dispatch-and-return.
'           :
'           : The exposure is pid reuse, and its direction is what makes it
'           : acceptable: a recycled id can make a DEAD job look running -- which is
'           : the status quo, caught by the caller's existing timeout -- but can never
'           : make a live job look dead.
'---------------------------------------------------------------------------------------
'
Public Function ProcessIsRunning(ByVal lngProcessId As Long) As Boolean

    Dim hProcess As LongPtr
    Dim lngExitCode As Long

    ' Zero is not a process id anyone can ask about -- it is the System Idle
    ' Process, which is always 'running' and would make every marker holding a
    ' failed write read as a live job.
    If lngProcessId <= 0 Then Exit Function

    LogUnhandledErrors
    On Error Resume Next

    hProcess = OpenProcess(PROCESS_QUERY_LIMITED_INFO, 0, lngProcessId)

    ' A pid that cannot be opened is treated as not running. That is the right
    ' answer for the common case -- the process has exited -- and the wrong one
    ' only for a process this user may not touch, which a worker launched by
    ' this same session never is.
    If hProcess = 0 Then
        Err.Clear
        Exit Function
    End If

    If GetExitCodeProcess(hProcess, lngExitCode) <> 0 Then
        ProcessIsRunning = (lngExitCode = STILL_ACTIVE)
    End If

    CloseHandle hProcess
    Err.Clear

End Function


'---------------------------------------------------------------------------------------
' Procedure : JobState
' Author    : bclothier
' Date      : 9/17/2026
' Purpose   : Which of four states a job is in, from the marker and result on disk.
'           :
'           : Collecting asks the file system one question -- does the result exist? --
'           : and absence answers 'not ready, come back later' for four different
'           : states at once: never launched, running, died mid-flight, and published-
'           : then-removed. So a worker that crashed costs the caller its entire
'           : timeout and is then reported as no answer, indistinguishable from a slow
'           : one. The observable symptom of a crashed job is a slow build, never an
'           : error.
'           :
'           :   no marker + no result           -> never_launched
'           :   marker + no result + pid alive  -> running
'           :   marker + no result + pid gone   -> died
'           :   result present                  -> done
'           :
'           : Anything unreadable is 'unknown', never 'died'. A corrupt or half-written
'           : marker is not evidence that a worker crashed, and reporting it as one
'           : would have a caller abandon a job that may be running perfectly well.
'---------------------------------------------------------------------------------------
'
Public Function JobState(ByVal strResultFile As String) As String

    Dim strMarker As String
    Dim strPid As String
    Dim lngPid As Long

    JobState = JOB_STATE_UNKNOWN

    If Len(Trim$(strResultFile)) = 0 Then Exit Function

    ' THE RESULT IS CHECKED FIRST, AND THE ORDER IS THE WHOLE DESIGN.
    ' A worker that published and exited leaves a DEAD pid behind -- measured,
    ' immediately after a successful job the marker always names a process that
    ' has already gone. Reading the pid first would report every completed job
    ' as died.
    '
    ' THE ANSWER IS AT THE READY PATH, NOT THE PATH PASSED IN. strResultFile is the
    ' reservation -- the empty file that owns the job's name -- and it STAYS empty for
    ' the job's whole life now that publishing lands elsewhere. Reading it for content
    ' would find nothing for every job, including finished ones, and this function
    ' would fall through to the marker and report a completed job as died.
    If FSO.FileExists(strResultFile & RESULT_READY_SUFFIX) Then
        If Len(Trim$(ReadFileSafe(strResultFile & RESULT_READY_SUFFIX))) > 0 Then
            JobState = JOB_STATE_DONE
            Exit Function
        End If
    End If

    ' No usable result. Now the marker decides between the three remaining
    ' states, which are indistinguishable without it.
    strMarker = JobMarkerPath(strResultFile)
    If Not FSO.FileExists(strMarker) Then
        JobState = JOB_STATE_NEVER_LAUNCHED
        Exit Function
    End If

    strPid = Trim$(ReadFileSafe(strMarker))

    ' An unreadable marker is UNKNOWN, never DIED. A corrupt or half-written
    ' file is not evidence that a worker crashed, and a caller acting on 'died'
    ' would abandon a job that may be running perfectly well.
    If Len(strPid) = 0 Then Exit Function
    If Not IsNumeric(strPid) Then Exit Function

    lngPid = CLng(Val(strPid))
    If lngPid <= 0 Then Exit Function

    If ProcessIsRunning(lngPid) Then
        JobState = JOB_STATE_RUNNING
    Else
        JobState = JOB_STATE_DIED
    End If

End Function


'---------------------------------------------------------------------------------------
' Procedure : ReadFileSafe
' Author    : bclothier
' Date      : 9/17/2026
' Purpose   : A file's contents, or an empty string if it cannot be read.
'           :
'           : ReadFile has no handler of its own and RAISES when the file cannot be
'           : opened -- which happens routinely here, because the worker publishes by
'           : renaming over the destination and that briefly makes it unopenable.
'           : Reporting a state must never raise at the caller: the caller is polling,
'           : and an error escaping would fail a job that is merely mid-publish.
'---------------------------------------------------------------------------------------
'
Private Function ReadFileSafe(ByVal strPath As String) As String

    LogUnhandledErrors
    On Error Resume Next

    ReadFileSafe = ReadFile(strPath)
    If Err.Number <> 0 Then
        ReadFileSafe = vbNullString
        Err.Clear
    End If

End Function


'---------------------------------------------------------------------------------------
' Procedure : JobReadyPath
' Purpose   : Where a finished result actually lands, for a given job id.
'           :
'           : THE RESERVATION AND THE DELIVERY ARE DIFFERENT FILES, and keeping them
'           : apart is what stopped the publish race. `<job>.result` is created empty at
'           : dispatch purely to own the name; the worker publishes to
'           : `<job>.result.done`. Collect watches the second and never holds it open,
'           : so the worker's rename has no reader to lose to.
'           :
'           : THE SUFFIX IS AN AGREEMENT WITH THE WORKER. It is declared on that side in
'           : the shared JobContract module, beside the cancel marker, for the same
'           : reason: one side writes it and the other reads it, and a disagreement is
'           : SILENT -- the worker publishes somewhere nobody looks and the caller
'           : reports a timeout for a job that succeeded. The literal is repeated here
'           : because VBA cannot reference the twinBASIC constant; if it ever changes,
'           : both sides change together and the tests below fail loudly if they do not.
'---------------------------------------------------------------------------------------
'
Public Function JobReadyPath(ByVal strJobId As String) As String

    Dim cWorker As clsWorker

    If Len(strJobId) = 0 Then Exit Function

    Set cWorker = New clsWorker
    JobReadyPath = cWorker.WorkerJobsFolder & PathSep & strJobId & ".result" & RESULT_READY_SUFFIX

End Function


'---------------------------------------------------------------------------------------
' Procedure : JobReservationPath
' Purpose   : The empty file that owns a job's name. Separate from JobReadyPath so a
'           : reader cannot reach for one when it means the other -- which is exactly
'           : the confusion the publish race grew out of.
'---------------------------------------------------------------------------------------
'
Public Function JobReservationPath(ByVal strJobId As String) As String

    Dim cWorker As clsWorker

    If Len(strJobId) = 0 Then Exit Function

    Set cWorker = New clsWorker
    JobReservationPath = cWorker.WorkerJobsFolder & PathSep & strJobId & ".result"

End Function


'---------------------------------------------------------------------------------------
' Procedure : JobRunState
' Purpose   : Which of the four states a dispatched job is actually in, rather than the
'           : two a result-file check can see.
'           :
'           : WHY THIS EXISTS. Collect answers one question -- does the result exist? --
'           : and absence means four different things at once: never launched, launched
'           : and running, launched and died, and finished. A caller that times out
'           : cannot tell a job that never began from one still working, so both are
'           : reported as "no answer" and the distinction is lost exactly when it is
'           : needed. StartedMarker has said as much since it was written; it records
'           : the pid on entry and notes that it deliberately does not read it back,
'           : because the reader belongs with whoever collects. This is that reader.
'           :
'           : THE CASE THAT FORCED IT, measured: a worker launched NINETEEN SECONDS
'           : after its request file was written, against a caller's fifteen-second
'           : deadline. The job then ran and published normally. Every visible signal
'           : said "nothing there" -- an empty result file, no marker -- and all of them
'           : were true and none of them meant what they appeared to: the job had simply
'           : not begun. Launch latency for every other job in that run was 0-1 s.
'           :
'           : A caller holding this can wait longer for a job that has not started,
'           : stop early for one whose process is gone, and say which in its error
'           : instead of reporting a bare timeout for four different faults.
'---------------------------------------------------------------------------------------
'
Public Function JobRunState(ByVal strJobId As String) As eWorkerJobRunState

    Dim cWorker As clsWorker
    Dim strResultFile As String
    Dim strMarkerFile As String
    Dim strMarkerText As String
    Dim lngPid As Long
    Dim lngSize As Long

    JobRunState = ejrsUnknown

    ' ON ERROR RESUME NEXT UNCONDITIONALLY, AND NOT THE DebugMode PATTERN THE REST OF
    ' THIS MODULE USES.
    '
    ' This function is a DIAGNOSTIC, read on the path where something has already gone
    ' wrong. Under Options.BreakOnError -- which is on during a test run -- the usual
    ' `If DebugMode(True) Then On Error GoTo 0` lets anything raised here propagate into
    ' the caller, so an explanation of a failure becomes a second, louder failure that
    ' replaces it. That is not theoretical: the first version of this function did
    ' exactly that, turning two timing failures into two errored tests and losing the
    ' evidence both times.
    '
    ' Its whole contract is that it always returns a state and never raises. An
    ' unreadable anything is ejrsUnknown, which is a legitimate answer here -- unlike in
    ' CollectJob, where swallowing an error would report a broken machine as a busy one.
    On Error Resume Next

    If Len(strJobId) = 0 Then Exit Function

    Set cWorker = New clsWorker

    ' The marker sits beside the RESERVATION, which is the path the worker was handed
    ' and the name it derives its marker from. The finished result lands elsewhere.
    strResultFile = JobReadyPath(strJobId)
    strMarkerFile = JobReservationPath(strJobId) & ".started"

    ' FINISHED IS THE READY FILE EXISTING AT ALL. Only a completed publish creates it,
    ' so unlike the reservation -- which exists from dispatch and stays empty -- its
    ' presence is itself the answer. The size is still checked rather than assumed: a
    ' rename is atomic, but a zero-byte file here would mean something wrote it that
    ' was not a publish, and reporting that as finished would hand the collector an
    ' empty result to parse.
    If FSO.FileExists(strResultFile) Then
        ' GetFile can fail on a file being replaced right now -- the transport stages
        ' to a .tmp and renames over this path -- so the size is taken defensively and
        ' a failure falls through to the marker checks rather than being read as zero.
        ' Treating an unreadable size as "not finished" is safe: the next poll sees it.
        Err.Clear
        lngSize = FSO.GetFile(strResultFile).Size
        If Err.Number <> 0 Then
            Err.Clear
            lngSize = 0
        End If
        If lngSize > 0 Then
            JobRunState = ejrsFinished
            Exit Function
        End If
    End If

    ' NO MARKER MEANS THE WORKER HAS NOT REACHED ITS FIRST INSTRUCTION. The marker
    ' is written on entry, before any job runs, so its absence is not ambiguous in
    ' the way the result file's is.
    '
    ' A failed marker write also lands here, and that is the right side to err on:
    ' it costs a caller extra patience for a job that is in fact running, where the
    ' opposite error would abandon a job that had barely begun.
    If Not FSO.FileExists(strMarkerFile) Then
        JobRunState = ejrsNotStarted
        Exit Function
    End If

    ' The marker holds the worker's process id, which is the only thing that can
    ' separate a job still working from one whose process is gone.
    '
    ' THE READ CAN FAIL TRANSIENTLY, exactly as CollectJob's can and for the same
    ' reason: a file being written is briefly unopenable, and ReadFile surfaces that
    ' as ADODB error 3002. The marker is written by the worker as its first act, so a
    ' collector polling every few milliseconds will sometimes look at precisely that
    ' moment. A failed read here is a timing artefact, never a fact about the job.
    '
    ' Err is cleared before AND after, because this runs inside a caller's poll loop:
    ' a stale error number from an earlier statement would otherwise be read as this
    ' one's, and an uncleared one left behind would surface in whatever runs next.
    Err.Clear
    strMarkerText = ReadFile(strMarkerFile)
    If Err.Number <> 0 Then
        ' Could not read it this time. The marker EXISTS, so the worker did start;
        ' running is the honest reading, and the next poll will read the pid.
        Err.Clear
        JobRunState = ejrsRunning
        Exit Function
    End If

    lngPid = Val(Nz2(strMarkerText, vbNullString))
    If lngPid <= 0 Then
        ' A marker that exists but carries no readable pid says a worker started
        ' and nothing more. Running is the safer reading: the job may well be in
        ' flight, and calling it dead would cut short work that is progressing.
        JobRunState = ejrsRunning
        Exit Function
    End If

    If ProcessIsRunning(lngPid) Then
        JobRunState = ejrsRunning
    Else
        ' Started, the process is gone, and nothing was published. A caller need
        ' not spend the rest of its deadline on this one.
        JobRunState = ejrsDied
    End If

End Function


'---------------------------------------------------------------------------------------
' Procedure : JobRunStateDescription
' Purpose   : The run state in words, for an error or a log line. A caller that reports
'           : "timed out" for a job that never launched sends its reader looking in the
'           : wrong place, which is precisely what happened here for four days.
'---------------------------------------------------------------------------------------
'
Public Function JobRunStateDescription(ByVal eState As eWorkerJobRunState) As String

    Select Case eState
        Case ejrsNotStarted
            JobRunStateDescription = T("the worker had not started yet")
        Case ejrsRunning
            JobRunStateDescription = T("the worker is still running")
        Case ejrsDied
            JobRunStateDescription = T("the worker started and is no longer running")
        Case ejrsFinished
            JobRunStateDescription = T("the job finished")
        Case Else
            JobRunStateDescription = T("the job state could not be determined")
    End Select

End Function


'---------------------------------------------------------------------------------------
' Procedure : CollectJob
' Purpose   : Read a dispatched job's result. Returns True when a result was present,
'           : False when it is not ready yet. A missing result is NOT an error - the
'           : caller is expected to come back - so the distinction between "not yet" and
'           : "something went wrong" is carried by the return value rather than by an
'           : error string a caller would have to parse.
'---------------------------------------------------------------------------------------
'
Public Function CollectJob(ByVal strJobId As String, _
                           ByRef strResult As String, _
                           ByRef strError As String) As Boolean

    Dim cWorker As clsWorker
    Dim strResultFile As String

    If DebugMode(True) Then On Error GoTo 0 Else On Error Resume Next

    strResult = vbNullString
    strError = vbNullString

    If Len(strJobId) = 0 Then
        strError = T("No job id was supplied")
        Exit Function
    End If

    ' A job id is a file name, so anything that could escape the jobs folder has to
    ' be refused here rather than trusted. A caller passing "..\..\something" would
    ' otherwise read a file this function was never meant to reach.
    If InStr(1, strJobId, "\") > 0 Or InStr(1, strJobId, "/") > 0 _
        Or InStr(1, strJobId, "..") > 0 Or InStr(1, strJobId, ":") > 0 Then
        strError = T("The job id is not a valid job identifier")
        Exit Function
    End If

    Set cWorker = New clsWorker

    ' READ THE READY PATH, NOT THE RESERVATION.
    '
    ' `<job>.result` is the job's NAME RESERVATION -- created empty at dispatch so two
    ' Access processes cannot claim one id -- and polling it was what broke publishing.
    ' A poll opens the file, a rename with REPLACE_EXISTING cannot complete while its
    ' destination is open, and this loop re-opens it roughly every 7 ms. The worker
    ' therefore lost the race often enough to report failure for jobs that had already
    ' produced a correct answer.
    '
    ' The worker now publishes to `<job>.result.done`, which nothing polls: its
    ' existence is tested here, and it is opened exactly once, after it appears. The
    ' reservation is never written to again after dispatch.
    strResultFile = JobReadyPath(strJobId)

    If Not FSO.FileExists(strResultFile) Then
        ' Not ready. Deliberately not an error: the whole point of dispatch and
        ' collect is that the caller returns later.
        Exit Function
    End If

    ' THE READ CAN FAIL TRANSIENTLY, AND THAT IS NOT AN ERROR.
    '
    ' The worker publishes by staging to a .tmp and renaming it over this path.
    ' The rename is atomic to a reader -- measured, 2751 reads across live
    ' replacements produced ZERO partial reads -- but it does briefly make the
    ' destination unopenable, and 2 of those 2751 reads failed to open it at all.
    '
    ' ReadFile has no handler of its own, so that surfaces as ADODB error 3002,
    ' "File could not be opened". Under Options.BreakOnError -- which is on during
    ' a test run -- the On Error above is GoTo 0, so the 3002 propagated out of
    ' this function and errored whatever was polling. That is the whole of the
    ' intermittent failure this guard removes.
    '
    ' It is reported as NOT READY rather than retried here. Every caller of this
    ' function is already a poll loop with a deadline it owns, so the retry exists
    ' -- adding a second waiting loop inside this one would nest two budgets and
    ' let an inner wait outlive the outer deadline. The file is readable again
    ' milliseconds later, which is the caller's very next poll.
    '
    ' A caller that wants to distinguish a transient miss from a permanently
    ' unreadable file can count how many times it has been told 'not ready' -- it
    ' has the loop and the state; this function deliberately has neither.
    '
    ' ONLY 3002 IS ABSORBED, AND THE NARROWNESS IS THE POINT. ReadFile can also
    ' raise 91 or 429 (ADODB missing or not creatable) and 7 (out of memory), and
    ' those are defects rather than timing. Treating every error as 'not ready'
    ' would make a permanent fault report 'still working' on every poll, so the
    ' caller would spend its whole deadline and then report a timeout -- a broken
    ' machine and a busy one would look identical. Anything that is not 3002 falls
    ' through to the CatchAny below, which logs it and returns it as an error.
    Const ERR_FILE_COULD_NOT_BE_OPENED As Long = 3002

    Dim lngReadErr As Long

    On Error Resume Next
    strResult = ReadFile(strResultFile)
    lngReadErr = Err.Number
    If lngReadErr = ERR_FILE_COULD_NOT_BE_OPENED Then Err.Clear
    If DebugMode(True) Then On Error GoTo 0 Else On Error Resume Next

    If lngReadErr = ERR_FILE_COULD_NOT_BE_OPENED Then
        ' Not ready, and not an error the caller should see. strResult is left
        ' empty so nothing downstream reads a value from a failed open.
        strResult = vbNullString
        Exit Function
    End If

    ' STRIP A LEADING BOM. The worker's transport writes UTF-8 with a byte order
    ' mark, and ReadFile opens with Charset "utf-8", which preserves it as a
    ' leading U+FEFF character rather than consuming it. The text then looks
    ' identical in any log or message box while ParseJson raises 3002 on the
    ' invisible first character - a failure that reads as malformed JSON when the
    ' JSON is perfectly well formed.
    If Len(strResult) > 0 Then
        If AscW(Left$(strResult, 1)) = &HFEFF Then strResult = Mid$(strResult, 2)
    End If
    If CatchAny(eelWarning, T("Unable to read the job result: {0}", var0:=strResultFile), _
        ModuleName & ".CollectJob") Then
        strError = T("Could not read the job result")
        Exit Function
    End If

    ' AN EMPTY FILE MEANS NOT READY, NOT FAILED. The reservation that hands out a
    ' job id creates the file as its exclusive claim -- that is how two Access
    ' processes are stopped from picking the same name -- so the file EXISTS from
    ' the moment of dispatch and stays empty until the worker publishes into it.
    ' Treating empty as an error would make every collect before completion a hard
    ' failure, which is the normal case for a caller that dispatched and came back
    ' promptly.
    If Len(Trim(strResult)) = 0 Then
        strResult = vbNullString
        Exit Function
    End If

    ' SWEEP A CLEANLY FINISHED JOB, AND ONLY A CLEANLY FINISHED ONE.
    '
    ' Reached only when a complete, parseable result is in strResult and about to be
    ' handed back, so the caller has its answer and nothing here can cost it one. A
    ' job that is still running, never launched, unreadable or half-written has
    ' already returned above and keeps every one of its files.
    '
    ' WHY THIS WAS MISSING. The queue-based path cleans up after itself in
    ' clsWorker.ConsumeJobResultFile, but the dispatch/collect API does not go through
    ' that queue at all -- deliberately, since nothing about a job may be held in
    ' memory across the window where this project's state is at risk. So jobs
    ' collected through DispatchVba/CollectVba were leaving all FOUR of their files
    ' behind: measured, 28 jobs with a complete set in a single morning's testing.
    '
    ' FAILURES ARE LEFT ON DISK ON PURPOSE. They are the evidence when a job goes
    ' wrong: a zero-byte result, a marker naming a dead pid, a staged .tmp holding an
    ' answer that never landed. Each of those has been diagnosed only by reading these
    ' files afterwards, and sweeping on failure would destroy exactly that evidence. The folder
    ' should therefore accumulate only what went wrong, which also makes a glance at
    ' it meaningful rather than a wall of successful noise.
    SweepFinishedJob strJobId

    CollectJob = True

End Function


'---------------------------------------------------------------------------------------
' Procedure : SweepFinishedJob
' Purpose   : Remove the four files a successfully collected job leaves behind.
'           :
'           : A job owns four: the request, the reservation that holds its name, the
'           : started marker naming the worker's pid, and the published result. All
'           : four are disposable once the result has been read and returned; none is
'           : disposable before that.
'           :
'           : NOTHING HERE MAY RAISE OR REPORT. It runs after the caller's answer is
'           : secured, so a failure to tidy up must not turn a successful collect into
'           : an error -- the cost of a file left behind is one stray file, and the
'           : cost of raising here is a job that succeeded being reported as failed.
'           : A file that cannot be deleted now is simply left for the next sweep or
'           : for a person.
'---------------------------------------------------------------------------------------
'
Private Sub SweepFinishedJob(ByVal strJobId As String)

    Dim strReservation As String

    On Error Resume Next

    If Len(strJobId) = 0 Then Exit Sub

    ' ON BY DEFAULT: a collected job's files have done their work, and leaving them
    ' costs four files per job in the user's roaming profile forever.
    '
    ' Turned OFF (Options.SweepFinishedJobFiles = False) to keep the SUCCESSES as well
    ' as the failures. Failures are kept either way -- this function is only reached
    ' once a complete result has been read -- so switching it off is for the case where
    ' the question is "what does a HEALTHY job look like", which is exactly the
    ' comparison that identified the publish race: the failing jobs only meant
    ' something beside the twenty that had worked.
    If Not Options.SweepFinishedJobFiles Then Exit Sub

    strReservation = JobReservationPath(strJobId)
    If Len(strReservation) = 0 Then Exit Sub

    ' Ready file first: it is the one that says "finished", so removing it before the
    ' others means an interrupted sweep cannot leave a job looking collectable with
    ' its request already gone.
    DeleteFile strReservation & RESULT_READY_SUFFIX
    DeleteFile JobMarkerPath(strReservation)
    ' A run_vba job's live report; absent for every other job type.
    DeleteFile JobStatusPath(strReservation)
    DeleteFile strReservation
    DeleteFile JobRequestPath(strJobId)

    Err.Clear

End Sub


'---------------------------------------------------------------------------------------
' Procedure : JobRequestPath
' Purpose   : The request file a job was dispatched with. Named here so the sweep and
'           : the dispatcher cannot disagree about where it is -- the same reasoning
'           : that gives the result and ready paths their own functions.
'---------------------------------------------------------------------------------------
'
Public Function JobRequestPath(ByVal strJobId As String) As String

    Dim cWorker As clsWorker

    If Len(strJobId) = 0 Then Exit Function

    Set cWorker = New clsWorker
    JobRequestPath = cWorker.WorkerJobsFolder & PathSep & strJobId & ".request.json"

End Function


'---------------------------------------------------------------------------------------
' Procedure : BuildJobRequest
' Purpose   : The request the worker reads. Built through the JSON converter rather
'           : than by string concatenation so a payload containing quotes or newlines -
'           : which VBA source routinely does - cannot break the request it travels in.
'---------------------------------------------------------------------------------------
'
Private Function BuildJobRequest(ByVal strJobType As String, _
                                 ByVal strPayload As String, _
                                 ByVal strResultFile As String, _
                                 Optional ByVal dExtraFields As Dictionary) As String

    Dim dRequest As Dictionary
    Dim varKey As Variant

    Set dRequest = New Dictionary
    dRequest.Add "job_type", strJobType
    dRequest.Add "payload", strPayload
    dRequest.Add "result_file", strResultFile

    ' Fields a job type needs beyond the payload, at the top level where the worker
    ' reads them. The three above are the contract every job shares and cannot be
    ' overridden from here.
    If Not dExtraFields Is Nothing Then
        For Each varKey In dExtraFields.Keys
            If Not dRequest.Exists(CStr(varKey)) Then dRequest.Add CStr(varKey), dExtraFields(varKey)
        Next varKey
    End If

    BuildJobRequest = ConvertToJson(dRequest)

End Function


'---------------------------------------------------------------------------------------
' Procedure : WorkerBinaryPath
' Purpose   : The compiled worker, which installs beside the add-in: the build for this
'           : Office's bitness (see modWorkerBinary).
'---------------------------------------------------------------------------------------
'
Public Function WorkerBinaryPath() As String
    WorkerBinaryPath = modWorkerBinary.InstalledWorkerFolder _
        & PathSep & modWorkerBinary.WorkerFileName
End Function
