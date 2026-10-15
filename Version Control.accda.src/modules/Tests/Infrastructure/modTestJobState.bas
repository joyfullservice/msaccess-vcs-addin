Attribute VB_Name = "modTestJobState"
'---------------------------------------------------------------------------------------
' Module    : modTestJobState
' Author    : bclothier
' Date      : 9/17/2026
' Purpose   : Asserts that a collector can tell four job states apart.
'           :
'           : WHY THIS EXISTS. Collecting a job asks the file system one question --
'           : does the result exist? -- and absence answers "not ready, come back
'           : later" for four different states at once: never launched, running,
'           : died mid-flight, and published-then-removed. A worker that crashed
'           : therefore costs the caller its entire timeout and is then reported as
'           : no answer, which is indistinguishable from a slow one. The observable
'           : symptom of a crashed job is a slow build, never an error.
'           :
'           : The worker writes a marker beside the result on entry, carrying its
'           : own process id. This reads that pair back.
'           :
'           : WHAT THESE TESTS MUST NOT DO, and it is the easy mistake: assert that
'           : a marker can be read. That proves nothing about the ambiguity the
'           : marker exists to remove. The four states have to come out as four
'           : DISTINCT readings, and DIED is the one the whole design is for.
'---------------------------------------------------------------------------------------
Option Compare Database
Option Private Module
Option Explicit
'@Folder("Tests.Infrastructure")
'@Tag("unit")

Private Declare PtrSafe Function GetCurrentProcessId Lib "kernel32" () As Long


Public Sub TestJobStateNeverLaunched()

    Dim strResult As String

    ' Neither file present. The distinguishing case from "running": a caller can
    ' stop waiting immediately rather than spending its whole timeout on a worker
    ' that was never there.
    strResult = ScratchResultPath()
    ClearJobFiles strResult

    TestAssert modRunVbaJobs.JobState(strResult) = "never_launched", _
        "no marker and no result means the worker was never launched"

    ClearJobFiles strResult

End Sub


Public Sub TestJobStateRunning()

    Dim strResult As String

    ' A marker carrying a LIVE pid, and no result yet. This process is used as the
    ' live pid because it is certainly alive -- a fabricated number could belong to
    ' nothing, and the test would pass as "died" while proving nothing.
    strResult = ScratchResultPath()
    ClearJobFiles strResult
    WriteMarker strResult, CStr(GetCurrentProcessId)

    TestAssert modRunVbaJobs.JobState(strResult) = "running", _
        "a marker with a live pid and no result means the job is still running"

    ClearJobFiles strResult

End Sub


Public Sub TestJobStateDied()

    Dim strResult As String
    Dim lngDead As Long

    ' THE CASE THE DESIGN EXISTS FOR, and the one most easily faked into passing.
    ' A marker whose pid is not running, and still no result. Today this is
    ' indistinguishable from "running" and costs the caller its whole timeout.
    strResult = ScratchResultPath()
    ClearJobFiles strResult

    lngDead = DeadProcessId
    ' Asserted rather than assumed: if this number happened to belong to a live
    ' process the test would be measuring "running" while claiming to measure
    ' "died", and would pass for the wrong reason forever.
    TestAssert Not modRunVbaJobs.ProcessIsRunning(lngDead), _
        "setup: the pid chosen for the died case is genuinely not running"

    WriteMarker strResult, CStr(lngDead)

    TestAssert modRunVbaJobs.JobState(strResult) = "died", _
        "a marker with a dead pid and no result means the worker died mid-flight"

    ClearJobFiles strResult

End Sub


Public Sub TestJobStateDone()

    Dim strResult As String

    ' A result exists, so the job is finished whatever the pid says. THE RESULT
    ' MUST BE CHECKED FIRST: a worker that published and exited leaves a dead pid
    ' behind, so reading the pid first would report every completed job as died.
    ' Measured, not theorised -- immediately after a successful job the marker
    ' always names a process that has already gone.
    strResult = ScratchResultPath()
    ClearJobFiles strResult
    WriteMarker strResult, CStr(DeadProcessId)

    ' PUBLISHED WHERE A WORKER PUBLISHES. JobState is handed the reservation, but the
    ' finished result lands on the ready path beside it -- the reservation itself is
    ' created empty at dispatch and never written to again. Writing the verdict to the
    ' reservation would simulate a worker that no longer exists, and this test would
    ' then be asserting against a shape the product never produces.
    WriteFile "{""id"":""x"",""success"":true}", strResult & RESULT_READY_SUFFIX

    TestAssert modRunVbaJobs.JobState(strResult) = "done", _
        "a result present means done, even though the worker's pid is gone"

    ' And done is still done with no marker at all -- a job from before the marker
    ' existed, or one whose marker was swept.
    DeleteFile modRunVbaJobs.JobMarkerPath(strResult)
    TestAssert modRunVbaJobs.JobState(strResult) = "done", _
        "a result present means done even with no marker to read"

    ClearJobFiles strResult

End Sub


Public Sub TestJobStatePidReuseAsymmetry()

    Dim strResult As String

    ' Windows recycles process ids, so a pid read after exit can match an
    ' unrelated process. That makes a dead job look RUNNING -- which is the status
    ' quo, and the caller's existing timeout still catches it. It can never make a
    ' live job look DEAD, which is the direction that would cause harm.
    '
    ' Pinned rather than assumed, because the whole safety argument for reading a
    ' recorded pid rests on this direction.
    strResult = ScratchResultPath()
    ClearJobFiles strResult
    WriteMarker strResult, CStr(GetCurrentProcessId)

    TestAssert modRunVbaJobs.JobState(strResult) <> "died", _
        "a live pid must never read as died"
    TestAssert modRunVbaJobs.JobState(strResult) = "running", _
        "and it reads as running"

    ClearJobFiles strResult

End Sub


Public Sub TestJobStateRefusesGarbage()

    Dim strResult As String

    ' A marker whose contents are not a pid is not a verdict. It must not read as
    ' "died": that would turn a corrupt or half-written file into a reported crash,
    ' and a caller acting on it would abandon a job that may be running fine.
    strResult = ScratchResultPath()
    ClearJobFiles strResult
    WriteMarker strResult, "this is not a pid"

    TestAssert modRunVbaJobs.JobState(strResult) = "unknown", _
        "an unreadable marker is unknown, never died"

    ' An empty path cannot be asked about at all.
    TestAssert modRunVbaJobs.JobState(vbNullString) = "unknown", _
        "no path means nothing can be said"

    ClearJobFiles strResult

End Sub


Public Sub TestJobMarkerPathMatchesTheWorkers()

    Dim strResult As String

    ' THE TWO SIDES MUST AGREE ON WHERE THE MARKER IS. The worker appends
    ' ".started" to the result path; if this computed anything else, every job
    ' would read as "never launched" -- a silent failure that looks exactly like
    ' the condition being detected.
    strResult = ScratchResultPath()

    TestAssert modRunVbaJobs.JobMarkerPath(strResult) = strResult & ".started", _
        "the marker path matches what the worker writes"
    TestAssert modRunVbaJobs.JobMarkerPath(vbNullString) = vbNullString, _
        "no result path means no marker path"

End Sub


'---------------------------------------------------------------------------------------
' Procedure : DeadProcessId
' Purpose   : A process id that is not running. Searched for rather than assumed:
'           : 0 is the System Idle Process and reads as alive, and any fixed number
'           : might belong to something. A test that measured a live process while
'           : claiming to measure a dead one would pass for the wrong reason.
'---------------------------------------------------------------------------------------
'
Private Function DeadProcessId() As Long

    Dim lngCandidate As Long

    lngCandidate = 999999
    Do While modRunVbaJobs.ProcessIsRunning(lngCandidate) And lngCandidate < 1000200
        lngCandidate = lngCandidate + 1
    Loop

    DeadProcessId = lngCandidate

End Function


Private Function ScratchResultPath() As String
    ScratchResultPath = Environ$("TEMP") & PathSep & "jobstate-" & _
        UniqueHashSuffix("jobstate") & ".result"
End Function


Private Sub WriteMarker(strResultPath As String, strContent As String)
    WriteFile strContent, modRunVbaJobs.JobMarkerPath(strResultPath)
End Sub


' All three of a job's files: the marker, the published result, and the reservation.
' The ready file is easy to forget because nothing names it in the path handed around,
' and one left behind makes the NEXT test using a scratch path see a finished job.
Private Sub ClearJobFiles(strResultPath As String)
    DeleteFile modRunVbaJobs.JobMarkerPath(strResultPath)
    DeleteFile strResultPath & RESULT_READY_SUFFIX
    DeleteFile strResultPath
End Sub
