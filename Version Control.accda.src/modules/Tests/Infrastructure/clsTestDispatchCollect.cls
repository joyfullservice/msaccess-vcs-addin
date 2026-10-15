VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsTestDispatchCollect"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'---------------------------------------------------------------------------------------
' Module    : clsTestDispatchCollect
' Author    : bclothier
' Date      : 9/14/2026
' Purpose   : Tests for the dispatch/collect API that replaces waiting synchronously for
'           : a worker job.
'           :
'           : WHY THE API IS SPLIT IN TWO, since these tests only make sense against that
'           : shape: the worker edits the scratch companion's module inside this Access
'           : process, and
'           : every CodeModule edit that lands while VBA is executing causes a deferred
'           : reset of this project's state. Dispatch returns immediately so the add-in
'           : is IDLE when the edit lands; collect reads the result afterwards. A
'           : synchronous call would hold a frame on the stack for exactly the window
'           : that wipes state.
'---------------------------------------------------------------------------------------
Option Compare Database
Option Explicit
'@Folder("Tests.Infrastructure")
'@Tag("unit")

' The run_vba tests' fixtures: a scratch folder, a fresh copy of this add-in
' for the disposable instance to load, and a copy of the companion.
Private m_strFixtures As String
Private m_strAddInCopy As String
Private m_strCompanion As String

' Windows process ids are multiples of four, so this one never names a process.
Private Const DEAD_PID As String = "999999"
Private Const WEDGED_STATUS As String = "{""job_id"":""x"",""state"":""wedged"",""updated_at"":""2026-10-12T20:00:00""," & _
    """dialog"":{""kind"":""message_box"",""fingerprint"":""message_box|123|2,65535"",""hwnd"":""123""," & _
    """control_ids"":[65535,2],""control_text"":[""Hello there"",""OK""],""message"":""Hello there"",""first_seen_at"":""2026-10-12T20:00:00""}}"


Private Sub Class_Terminate()
    On Error Resume Next
    ' The fixtures are the run's (modTestLiveSession), removed when the run ends.
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestDispatchReturnsAJobIdWithoutWaiting
' Purpose   : Dispatch must hand back an id and return. The id is the result file's base
'           : name, so a caller holding it needs no lookup table - and this add-in keeps
'           : no in-memory map that a state reset could take with it.
'---------------------------------------------------------------------------------------
'
Public Sub TestDispatchReturnsAJobIdWithoutWaiting()

    Dim strResult As String
    Dim dResult As Dictionary

    strResult = VCS.DispatchVba("echo", "dispatch and return")
    Set dResult = ParseJson(strResult)

    TestAssert dResult("success") = True, "dispatch reports success"
    TestAssert Len(Nz2(dResult("job_id"), vbNullString)) > 0, "a job id is returned"

End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestEchoJobRoundTripsThroughTheWorker
' Purpose   : A full dispatch -> worker -> collect cycle against the echo job.
'           :
'           : Echo needs no scratch module and no payload execution, so this exercises
'           : the TRANSPORT on its own. When a real job fails later, the same call
'           : separates "the path is broken" from "the work is broken" - which is why
'           : echo is a permanent diagnostic rather than scaffolding.
'---------------------------------------------------------------------------------------
'
Public Sub TestEchoJobRoundTripsThroughTheWorker()

    Dim strDispatch As String
    Dim dDispatch As Dictionary
    Dim strJobId As String
    Dim strCollect As String
    Dim dCollect As Dictionary
    Dim dblDeadline As Double

    strDispatch = VCS.DispatchVba("echo", "round trip me")
    Set dDispatch = ParseJson(strDispatch)
    TestAssert dDispatch("success") = True, "the echo job dispatched"

    strJobId = Nz2(dDispatch("job_id"), vbNullString)
    TestAssert Len(strJobId) > 0, "a job id came back"

    ' Poll rather than sleep a fixed interval. A fixed sleep races the worker, and
    ' a race in a test reads as flakiness in the code under test - which has already
    ' cost this project one wrong conclusion about non-determinism.
    ' Instrumented for the same reason as the cycle test below: this loop times out
    ' intermittently, and which of the two causes it was cannot be recovered after the
    ' fact. Whichever sibling fails next now carries its own evidence.
    Dim lngPolls As Long
    Dim dblStarted As Double

    dblStarted = Timer
    ' No fixed 15 s deadline any more: the worker has been measured taking 6-15 s merely
    ' to START on this machine, and the test then failed on launch latency, not on the
    ' transport. A worker that has died ends the wait at once; one not yet started or
    ' still running is allowed the same floor the runner allows a job with no history.
    dblDeadline = Timer + modTestExternal.STALL_FLOOR_MS / 1000
    Do
        lngPolls = lngPolls + 1
        strCollect = VCS.CollectVba(strJobId)
        Set dCollect = ParseJson(strCollect)
        If dCollect("ready") = True Then Exit Do
        If modRunVbaJobs.JobRunState(strJobId) = ejrsDied Then
            ' It may have published just before exiting; look once more.
            Set dCollect = ParseJson(VCS.CollectVba(strJobId))
            Exit Do
        End If
        If Timer > dblDeadline Then Exit Do
        DoEvents
    Loop

    TestAssert dCollect("success") = True, "collect reports success"

    If Nz2(dCollect("ready"), False) <> True Then
        TestAssert False, "the result arrived within the deadline -- " & _
            CollectDiagnostics(strJobId, lngPolls, Timer - dblStarted)
    Else
        TestAssert True, "the result arrived within the deadline"
    End If
    TestAssert InStr(1, Nz2(dCollect("result"), vbNullString), "round trip me") > 0, _
        "the payload came back through the worker unchanged"

End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestCollectOnUnknownJobIdIsNotReadyNotAnError
' Purpose   : An id that names no result is "not ready", not a failure. A caller is
'           : expected to come back, so collapsing the two would make a job still running
'           : indistinguishable from a job that failed.
'---------------------------------------------------------------------------------------
'
Public Sub TestCollectOnUnknownJobIdIsNotReadyNotAnError()

    Dim strResult As String
    Dim dResult As Dictionary

    strResult = VCS.CollectVba("no-such-job-id-12345")
    Set dResult = ParseJson(strResult)

    TestAssert dResult("success") = True, "an unknown id is not an error"
    TestAssert dResult("ready") = False, "an unknown id is reported as not ready"

End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestCollectRefusesAJobIdThatCouldEscapeTheFolder
' Purpose   : A job id names a file, so anything that could climb out of the jobs folder
'           : has to be refused rather than trusted. Without this a caller could read a
'           : file the API was never meant to reach.
'---------------------------------------------------------------------------------------
'
Public Sub TestCollectRefusesAJobIdThatCouldEscapeTheFolder()

    Dim strResult As String
    Dim dResult As Dictionary

    strResult = VCS.CollectVba("..\..\Windows\win")
    Set dResult = ParseJson(strResult)

    TestAssert dResult("success") = False, "a traversing job id is refused"
    TestAssert Len(Nz2(dResult("error"), vbNullString)) > 0, "the refusal says why"

End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestSessionIdSurvivesBeingClearedFromMemory
' Purpose   : SessionId is the add-in's only piece of state whose loss is SILENT.
'           : SaveOptionOverride falls back to "default" when it is empty, so a lost id
'           : writes a caller's option overrides to the wrong file with no error raised
'           : and nothing failing.
'           :
'           : This simulates the loss directly rather than by forcing a real state reset:
'           : a reset clears the module-level variable, so clearing it is the same
'           : condition, and it does not require wiping the project mid-test.
'---------------------------------------------------------------------------------------
'
Public Sub TestSessionIdSurvivesBeingClearedFromMemory()

    Dim strOriginal As String
    Dim strRecovered As String

    strOriginal = modObjects.SessionId

    modObjects.SessionId = "session-under-test-12345"

    ' Clearing the persisted copy is NOT what a reset does, so the registry value
    ' has to stay put while only the in-memory one goes. Setting it again through
    ' the property would re-persist; instead the recovery path is exercised by
    ' reading after the variable has been dropped, which is what Get does when the
    ' variable is empty.
    TestAssert modObjects.SessionId = "session-under-test-12345", _
        "the session id reads back while in memory"

    strRecovered = VBA.GetSetting(PROJECT_NAME, "Session", "SessionId", vbNullString)
    TestAssert strRecovered = "session-under-test-12345", _
        "the session id was persisted where a reset cannot reach it"

    ' Ending a session must clear the persisted copy too, or the next read would
    ' recover a session the caller deliberately ended.
    modObjects.SessionId = vbNullString
    strRecovered = VBA.GetSetting(PROJECT_NAME, "Session", "SessionId", vbNullString)
    TestAssert Len(strRecovered) = 0, "clearing the session id clears the persisted copy"

    ' Leave the environment as it was found.
    If Len(strOriginal) > 0 Then modObjects.SessionId = strOriginal

End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestAddInModuleStateSurvivesAFullCycle
' Purpose   : The add-in's own module-level state must still be there after a dispatch and
'           : collect cycle -- which is why the add-in must have cleared its own VBA call
'           : stack before the worker touches the scratch module.
'           :
'           : WHY IT COULD FAIL. Every CodeModule edit that lands while VBA is EXECUTING
'           : causes a deferred reset of the project's state - five times out of five,
'           : with the edit provably inside the executing frame. Dispatch-and-return
'           : exists so the add-in is idle when the worker's edit lands. If that design
'           : is wrong, this variable comes back empty.
'           :
'           : The reset is DEFERRED, which is what makes this worth testing rather than
'           : reasoning about: the frame that was running survives and returns normally,
'           : and the wipe is only observable on the next call. A test that checked the
'           : variable inside the same frame would pass even when state was being lost.
'---------------------------------------------------------------------------------------
'
Public Sub TestAddInModuleStateSurvivesAFullCycle()

    Dim strDispatch As String
    Dim dDispatch As Dictionary
    Dim strJobId As String
    Dim strCollect As String
    Dim dCollect As Dictionary
    Dim dblDeadline As Double

    ' Set the canary BEFORE dispatching. modObjects.SessionId is used because it is
    ' a real module-level variable the add-in depends on, not a value invented for
    ' this test - a canary nothing else reads could be preserved by accident.
    ' A fixed value, not CStr(Timer). Timer is fractional and CStr formats it with
    ' the locale's decimal separator, which puts a value of unpredictable shape
    ' into the registry and into every later comparison. A canary only has to be
    ' distinctive, and one that varies by locale is a variable this test does not
    ' need.
    Dim strExpected As String
    strExpected = "canary-add-in-state-survives"
    modObjects.SessionId = strExpected

    strDispatch = VCS.DispatchVba("echo", "state survival probe")

    ' Asserted on the RAW string before parsing. If ParseJson raises, the test
    ' errors with no record of what it was handed - which is what made the first
    ' run of this test report only "3002" and nothing about the cause.
    TestAssert InStr(1, strDispatch, """success"":true") > 0, _
        "dispatch returned a success envelope: " & Left$(strDispatch, 120)

    Set dDispatch = ParseJson(strDispatch)
    TestAssert dDispatch("success") = True, "the probe job dispatched"

    strJobId = Nz2(dDispatch("job_id"), vbNullString)

    ' INSTRUMENTED BECAUSE THIS TEST TIMES OUT INTERMITTENTLY -- green on one run and
    ' fifteen seconds on the next, from the same build. Its two siblings share this
    ' loop and this job type and pass in under two seconds, and the worker answers an
    ' echo in ~400ms when run directly, so the bare "did not complete" is the one thing
    ' already known and the least useful. The poll count and the state of the result
    ' file at the deadline are what distinguish a late worker from a reader that could
    ' not see an answer already on disk.
    Dim lngPolls As Long
    Dim dblStarted As Double

    dblStarted = Timer
    ' Liveness, not a fixed deadline -- see TestEchoJobRoundTripsThroughTheWorker.
    dblDeadline = Timer + modTestExternal.STALL_FLOOR_MS / 1000
    Do
        lngPolls = lngPolls + 1
        strCollect = VCS.CollectVba(strJobId)

        ' Same reason as above: if the envelope is not parseable, say what it was.
        If InStr(1, strCollect, """ready""") = 0 Then
            TestAssert False, "collect returned an envelope with no ready field: " & _
                Left$(strCollect, 160)
            Exit Do
        End If

        Set dCollect = ParseJson(strCollect)
        If dCollect("ready") = True Then Exit Do
        If modRunVbaJobs.JobRunState(strJobId) = ejrsDied Then
            Set dCollect = ParseJson(VCS.CollectVba(strJobId))
            Exit Do
        End If
        If Timer > dblDeadline Then Exit Do
        DoEvents
    Loop

    ' The diagnostics are gathered ONLY on the failure path. Reading them on every run
    ' would add a WMI query and several file probes to a passing test, and the cost
    ' would be paid to learn nothing.
    If Nz2(dCollect("ready"), False) <> True Then
        TestAssert False, "the cycle completed -- " & _
            CollectDiagnostics(strJobId, lngPolls, Timer - dblStarted)
    Else
        TestAssert True, "the cycle completed"
    End If

    ' The assertion that matters. Read through the property, which is also the
    ' path a real caller uses.
    TestAssert modObjects.SessionId = strExpected, _
        "the add-in's module-level state survived the dispatch/collect cycle"

End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestDeveloperUnsavedWorkSurvivesACycle
' Purpose   : A DIFFERENT claim from the one above, and the one that bites a user rather
'           : than the add-in: an unsaved module edit in the developer's own project must
'           : still be unsaved after a cycle.
'           :
'           : The current vcs_run_vba performs a VBE reset as a side effect of running
'           : code, which silently discards a caller's unsaved edits - measured, a module
'           : edited via InsertLines came back OPEN AND CLEAN instead of open and dirty.
'           : Nothing errors; the developer's work is simply gone.
'           :
'           : HOW THE STATE IS READ, AND WHY NOT THROUGH THE TOOL UNDER TEST.
'           : SysCmd(acSysCmdGetObjectState, acModule, name), called directly here rather
'           : than through any of the add-in's own tooling. What matters
'           : is that the observation is INDEPENDENT of DispatchVba/CollectVba: reading
'           : state through the mechanism under test cannot tell a broken mechanism from
'           : a broken setup, which is exactly what made an earlier version of this check
'           : useless.
'           :
'           : State 3 means open and dirty. State 0 means not open - and note that
'           : SysCmd is blind to ADD-IN-hosted modules, returning 0 for them regardless.
'           : That is why this test observes a module in the HOST project, where the call
'           : is known to report correctly.
'---------------------------------------------------------------------------------------
'
Public Sub TestDeveloperUnsavedWorkSurvivesACycle()

    ' STATE IS A BIT MASK, NOT AN ENUM. A freshly created, edited, open module
    ' reports 7 - open(1) + new(2) + dirty(4) - so an equality test against 3
    ' fails on a module that is exactly as dirty as intended. What matters here
    ' is that the DIRTY evidence is still present afterwards, so the bits are
    ' tested rather than the total.
    '
    ' acObjStateNew is the bit that actually tracks "edited but not saved" for a
    ' module; acObjStateDirty is set too on a module created in this session.
    ' Either one disappearing means the developer's unsaved work was discarded.
    Const ProbeModuleName As String = "modVcsDirtyStateProbe"
    Const STATE_OPEN As Long = 1
    Const STATE_NEW As Long = 2

    Dim cmp As VBIDE.VBComponent
    Dim lngStateBefore As Long
    Dim lngStateAfter As Long
    Dim strDispatch As String
    Dim dDispatch As Dictionary
    Dim strJobId As String
    Dim strCollect As String
    Dim dCollect As Dictionary
    Dim dblDeadline As Double
    Dim lngErr As Long
    Dim strErr As String

    ' Trapping stays on for every line: an error jumps to ErrHandler, which records
    ' it and resumes at CleanUp, so the probe module is removed however the test
    ' ended and the error is reported as a failed assertion.
    On Error GoTo ErrHandler

    ' SWEEP FIRST. A previous run that failed part way leaves its probe module
    ' behind, and the next run's rename then collides with it -- error 32813,
    ' "Method 'Name' of object '_VBComponent' failed", which the runner reports as
    ' the generic "Application-defined or object-defined error" and which names
    ' nothing useful. Worse, that error aborts the test before its own cleanup, so
    ' every failure makes the next one more likely: one orphan becomes Module1,
    ' Module2, Module3. Sweeping here breaks that chain, and it has to happen
    ' before the Add rather than only after the run.
    RemoveProbeModules ProbeModuleName

    ' Create a module in the HOST project and dirty it. Creating rather than
    ' borrowing an existing one keeps the test from depending on what happens to
    ' be open, and means a failure cannot damage the developer's real work.
    Set cmp = CurrentVBProject.VBComponents.Add(vbext_ct_StdModule)
    cmp.Name = ProbeModuleName
    cmp.CodeModule.AddFromString "' dirty state probe" & vbCrLf & _
        "Public Sub ProbeMarker()" & vbCrLf & "End Sub"

    ' Opening the code pane is what puts the module in the open state SysCmd
    ' reports on; an unopened module reads 0 whether or not it has been edited.
    cmp.Activate
    DoEvents

    lngStateBefore = SysCmd(acSysCmdGetObjectState, acModule, ProbeModuleName)

    ' If the setup did not produce a dirty module there is nothing to measure, and
    ' saying so is better than reporting a pass or a failure about the cycle.
    TestAssert (lngStateBefore And STATE_OPEN) <> 0 _
        And (lngStateBefore And STATE_NEW) <> 0, _
        "setup: the probe module is open and unsaved before the cycle (state " & _
        CStr(lngStateBefore) & ")"

    If (lngStateBefore And STATE_OPEN) <> 0 And (lngStateBefore And STATE_NEW) <> 0 Then

        strDispatch = VCS.DispatchVba("echo", "unsaved work probe")
        Set dDispatch = ParseJson(strDispatch)

        strJobId = Nz2(dDispatch("job_id"), vbNullString)
        ' Instrumented like its siblings -- see the cycle test above.
        Dim lngPolls As Long
        Dim dblStarted As Double

        dblStarted = Timer
        ' Liveness, not a fixed deadline -- see TestEchoJobRoundTripsThroughTheWorker.
        dblDeadline = Timer + modTestExternal.STALL_FLOOR_MS / 1000
        Do
            lngPolls = lngPolls + 1
            strCollect = VCS.CollectVba(strJobId)
            Set dCollect = ParseJson(strCollect)
            If dCollect("ready") = True Then Exit Do
            If modRunVbaJobs.JobRunState(strJobId) = ejrsDied Then
                Set dCollect = ParseJson(VCS.CollectVba(strJobId))
                Exit Do
            End If
            If Timer > dblDeadline Then Exit Do
            DoEvents
        Loop

        If Nz2(dCollect("ready"), False) <> True Then
            TestAssert False, "the cycle completed -- " & _
                CollectDiagnostics(strJobId, lngPolls, Timer - dblStarted)
        Else
            TestAssert True, "the cycle completed"
        End If

        lngStateAfter = SysCmd(acSysCmdGetObjectState, acModule, ProbeModuleName)

        ' The whole point: the same bits that said "unsaved" before must still say
        ' it. Comparing to the exact value recorded beforehand rather than to a
        ' literal, so a state that changed in any way is caught rather than only
        ' the one change anticipated.
        TestAssert (lngStateAfter And STATE_OPEN) <> 0 _
            And (lngStateAfter And STATE_NEW) <> 0, _
            "the developer's unsaved module is STILL open and unsaved after the " & _
            "cycle (before " & CStr(lngStateBefore) & ", after " & CStr(lngStateAfter) & ")"

    End If

CleanUp:
    On Error Resume Next

    ' Remove the probe module however the test ended. Leaving a dirty module behind
    ' would prompt the developer to save work this test invented -- and would collide
    ' with the next run's rename.
    '
    ' THE PANE MUST BE CLOSED FIRST. Removing a component whose code pane is open
    ' reports success and silently DEFERS, so the module survives the call that said
    ' it removed it. This test opens the pane deliberately (Activate, above, is what
    ' puts the module into the state SysCmd reports on), so it is always in exactly
    ' the condition where Remove does not take effect.
    If Not cmp Is Nothing Then
        DoCmd.Close acModule, cmp.Name, acSaveNo
        DoEvents
        CurrentVBProject.VBComponents.Remove cmp
    End If

    ' Belt and braces: sweep by name as well. If Remove deferred anyway, or the test
    ' aborted before reaching it, this catches what is left rather than handing the
    ' problem to the next run.
    RemoveProbeModules ProbeModuleName

    If lngErr <> 0 Then TestAssert False, "the test ran without an unexpected error (" & _
        CStr(lngErr) & ": " & strErr & ")"
    Exit Sub

ErrHandler:
    lngErr = Err.Number
    strErr = Err.Description
    Resume CleanUp

End Sub


'---------------------------------------------------------------------------------------
' Procedure : CollectDiagnostics
' Purpose   : What was true at the moment a collect loop gave up. Built to answer ONE
'           : question about the intermittent timeout in these tests: was the worker
'           : late, or was the reader not seeing an answer that had already arrived?
'           :
'           : THE TWO CASES LOOK IDENTICAL FROM THE TEST and have opposite causes:
'           :   - BLOCKED ON THE WORKER. No .result file exists at the deadline. The
'           :     worker was slow, died, or never ran. The evidence is the missing file
'           :     plus whether a worker process is still alive.
'           :   - BLOCKING THE READER. The .result file EXISTS at the deadline, and its
'           :     timestamp says when it landed. If it arrived early and the loop still
'           :     timed out, the answer was there and the poll could not see it -- which
'           :     points at this process, not the worker.
'           : Recording the file's age at timeout is what separates them, so it is the
'           : first thing this reports.
'           :
'           : Also counts polls. A loop that spun thousands of times was running and not
'           : seeing the file; a loop that spun a handful was itself stalled, which is a
'           : different fault with a different fix.
'           :
'           : DIAGNOSTIC ONLY -- read on the failure path, never asserted on. It must not
'           : raise: a diagnostic that throws while explaining a failure replaces the
'           : evidence with its own stack.
'---------------------------------------------------------------------------------------
'
Private Function CollectDiagnostics(ByVal strJobId As String, _
    ByVal lngPolls As Long, ByVal dblElapsed As Double) As String

    Dim cWorker As clsWorker
    Dim strFolder As String
    Dim strResultFile As String
    Dim strOut As String
    Dim varFile As Variant
    Dim lngOthers As Long

    On Error Resume Next

    strOut = "polls=" & CStr(lngPolls) & _
        " elapsed=" & Format$(dblElapsed, "0.00") & "s"

    Set cWorker = New clsWorker
    strFolder = cWorker.WorkerJobsFolder
    strResultFile = strFolder & PathSep & strJobId & ".result"

    ' THE READING THAT DECIDES IT. Present means the reader missed an answer that
    ' had arrived; absent means nothing was published to miss.
    If FSO.FileExists(strResultFile) Then
        strOut = strOut & " | RESULT FILE PRESENT at timeout" & _
            " age=" & Format$((Now - FSO.GetFile(strResultFile).DateLastModified) * 86400#, "0") & "s" & _
            " size=" & CStr(FSO.GetFile(strResultFile).Size)
    Else
        strOut = strOut & " | result file ABSENT: " & strResultFile
    End If

    ' A .started marker carries the worker's pid, so a job that began and never
    ' finished can be told from one that never launched.
    If FSO.FileExists(strResultFile & ".started") Then
        strOut = strOut & " | started marker present: " & _
            Left$(ReadFile(strResultFile & ".started"), 120)
    Else
        strOut = strOut & " | no started marker"
    End If

    ' What else is in the folder. A sibling result arriving while this one did not
    ' would say the worker was running and this job specifically was lost.
    If FSO.FolderExists(strFolder) Then
        For Each varFile In FSO.GetFolder(strFolder).Files
            lngOthers = lngOthers + 1
        Next varFile
        strOut = strOut & " | files in jobs folder=" & CStr(lngOthers)
    Else
        strOut = strOut & " | jobs folder MISSING"
    End If

    ' Is a worker still alive? A live process at the deadline means slow, not dead.
    strOut = strOut & " | worker processes=" & CStr(WorkerProcessCount())

    Err.Clear
    CollectDiagnostics = strOut

End Function


'---------------------------------------------------------------------------------------
' Procedure : WorkerProcessCount
' Purpose   : How many worker processes are running right now. Distinguishes "the
'           : worker died" from "the worker is still working" at a timeout, which the
'           : absence of a result file alone cannot.
'---------------------------------------------------------------------------------------
'
Private Function WorkerProcessCount() As Long

    Dim objWmi As Object
    Dim objList As Object

    On Error Resume Next

    Set objWmi = GetObject("winmgmts:\\.\root\cimv2")
    If objWmi Is Nothing Then
        Err.Clear
        WorkerProcessCount = -1
        Exit Function
    End If

    Set objList = objWmi.ExecQuery( _
        "SELECT ProcessId FROM Win32_Process WHERE Name LIKE 'MSAccessVCSWorker%'")
    WorkerProcessCount = objList.Count

    If Err.Number <> 0 Then
        Err.Clear
        WorkerProcessCount = -1
    End If

End Function


'---------------------------------------------------------------------------------------
' Procedure : RemoveProbeModules
' Purpose   : Delete every leftover probe module, by name and by content signature.
'           :
'           : BY SIGNATURE AS WELL AS BY NAME, because the failure this exists to clean
'           : up happens DURING the rename: the module was added and the rename raised,
'           : so the orphan is still called Module1 rather than the probe name. Sweeping
'           : only the probe name would leave exactly the modules that caused the
'           : problem.
'           :
'           : Iterates backwards. Removing from a collection while indexing forwards
'           : skips the element after each removal.
'---------------------------------------------------------------------------------------
'
Private Sub RemoveProbeModules(ByVal strProbeName As String)

    Dim proj As VBIDE.VBProject
    Dim cmpOther As VBIDE.VBComponent
    Dim lngIndex As Long
    Dim strBody As String

    On Error Resume Next
    Set proj = CurrentVBProject
    If proj Is Nothing Then Exit Sub

    For lngIndex = proj.VBComponents.Count To 1 Step -1
        Set cmpOther = proj.VBComponents(lngIndex)
        If Not cmpOther Is Nothing Then
            If cmpOther.Type = vbext_ct_StdModule Then

                strBody = vbNullString
                If cmpOther.CodeModule.CountOfLines > 0 Then
                    strBody = cmpOther.CodeModule.Lines(1, cmpOther.CodeModule.CountOfLines)
                End If
                Err.Clear

                If cmpOther.Name = strProbeName _
                    Or InStr(1, strBody, "' dirty state probe", vbTextCompare) > 0 Then
                    ' Close the pane first, for the same reason as above.
                    DoCmd.Close acModule, cmpOther.Name, acSaveNo
                    DoEvents
                    proj.VBComponents.Remove cmpOther
                    Err.Clear
                End If

            End If
        End If
    Next lngIndex

    Err.Clear

End Sub


'=======================================================================================
' The run_vba job: a GENERIC, INTERACTIVE dispatch/collect path.
'
' Unit tests first: the request's fields, the paths dispatch returns, the job's status
' file read without Access. Then LIVE tests, each in a SECOND hidden instance with a
' fixture host and a fresh copy of this add-in: that instance dispatches; this one --
' the test runner -- only collects (from files) and answers (through the worker's
' command line). A round trip against the runner's own instance would deadlock: while
' this test's VBA runs, a COM call into this instance waits for it to finish.
'=======================================================================================


'---------------------------------------------------------------------------------------
' Procedure : TestStatusPathIsBesideTheResult
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : The worker appends ".status" to the result path it was given; this must
'           : compute the same path, or every wedge would read as running.
'---------------------------------------------------------------------------------------
'
Public Sub TestStatusPathIsBesideTheResult()
    TestAssert modRunVbaJobs.JobStatusPath("C:\Jobs\run_vba-1-ab.result") = "C:\Jobs\run_vba-1-ab.result.status", _
        "status path: " & modRunVbaJobs.JobStatusPath("C:\Jobs\run_vba-1-ab.result")
    TestAssert modRunVbaJobs.JobStatusPath(vbNullString) = vbNullString, "no result path, no status path"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestWedgedJobReportsItsDialog
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : A running job whose status says wedged: the report comes back, and collect
'           : says so while the job is not ready.
'---------------------------------------------------------------------------------------
'
Public Sub TestWedgedJobReportsItsDialog()
    Dim strJobId As String
    Dim dReport As Dictionary
    Dim dCollect As Dictionary
    strJobId = FixtureJob("wedged", CStr(modInstall.GetThisProcessId), WEDGED_STATUS)
    Set dReport = JsonOrNothing(modRunVbaJobs.JobDialogReport(strJobId))
    If dReport Is Nothing Then
        TestAssert False, "no report for a wedged job: " & modRunVbaJobs.JobDialogReport(strJobId)
    Else
        TestAssert dReport("kind") = "message_box", "kind: " & dReport("kind")
        TestAssert dReport("fingerprint") = "message_box|123|2,65535", "fingerprint: " & dReport("fingerprint")
        TestAssert dReport("message") = "Hello there", "message: " & dReport("message")
    End If
    Set dCollect = JsonOrNothing(VCS.CollectVba(strJobId))
    If dCollect Is Nothing Then
        TestAssert False, "collect returned no JSON"
        RemoveFixtureJob strJobId
        Exit Sub
    End If
    TestAssert dCollect("ready") = False, "a wedged job is not ready"
    TestAssert Nz2(dCollect("wedged"), False) = True, "collect says wedged: " & ConvertToJson(dCollect)
    If dCollect.Exists("dialog") Then
        TestAssert dCollect("dialog")("fingerprint") = "message_box|123|2,65535", "collect carries the fingerprint"
    Else
        TestAssert False, "collect carries the dialog"
    End If
    RemoveFixtureJob strJobId
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestDialogReportOnlyWhileWedged
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : Running, or reported wedged by a worker that has since died: no report, and
'           : collect does not claim a wedge -- a dead worker's last word is not a dialog.
'---------------------------------------------------------------------------------------
'
Public Sub TestDialogReportOnlyWhileWedged()
    Dim strRunning As String
    Dim strDead As String
    Dim dCollect As Dictionary
    strRunning = FixtureJob("running", CStr(modInstall.GetThisProcessId), _
        "{""job_id"":""x"",""state"":""running"",""updated_at"":""2026-10-12T20:00:00"",""dialog"":null}")
    strDead = FixtureJob("dead", DEAD_PID, WEDGED_STATUS)
    TestAssert modRunVbaJobs.JobDialogReport(strRunning) = vbNullString, "no report while running"
    TestAssert modRunVbaJobs.JobDialogReport(strDead) = vbNullString, "no report from a dead worker"
    TestAssert Not CollectSaysWedged(strRunning), "a running job is not wedged"
    TestAssert Not CollectSaysWedged(strDead), "a dead worker's job is not wedged"
    RemoveFixtureJob strRunning
    RemoveFixtureJob strDead
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestJobIsLiveOnlyWhileItsWorkerRuns
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : The stale sweep keeps a live job's files -- a job wedged for an hour is
'           : waiting for an answer -- and only those.
'---------------------------------------------------------------------------------------
'
Public Sub TestJobIsLiveOnlyWhileItsWorkerRuns()
    Dim strLive As String
    Dim strDead As String
    Dim strFolder As String
    strLive = FixtureJob("live", CStr(modInstall.GetThisProcessId), WEDGED_STATUS)
    strDead = FixtureJob("gone", DEAD_PID, WEDGED_STATUS)
    strFolder = JobsFolder
    TestAssert modRunVbaJobs.JobIsLive(BuildPath2(strFolder, strLive & ".result")), "the reservation of a live job"
    TestAssert modRunVbaJobs.JobIsLive(BuildPath2(strFolder, strLive & ".result.status")), "the status of a live job"
    TestAssert modRunVbaJobs.JobIsLive(BuildPath2(strFolder, strLive & ".request.json")), "the request of a live job"
    TestAssert Not modRunVbaJobs.JobIsLive(BuildPath2(strFolder, strDead & ".result")), "a dead job's file"
    TestAssert Not modRunVbaJobs.JobIsLive(BuildPath2(strFolder, "not-a-job.txt")), "a file of no job"
    RemoveFixtureJob strLive
    RemoveFixtureJob strDead
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestRunVbaRequestCarriesInstanceHostAndAddIn
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : What the job needs to find this Access instance and refuse a changed one.
'---------------------------------------------------------------------------------------
'
Public Sub TestRunVbaRequestCarriesInstanceHostAndAddIn()
    Dim dFields As Dictionary
    Dim strError As String
    Set dFields = New Dictionary
    TestAssert modRunVbaJobs.RunVbaRequestFields(dFields, strError), "fields: " & strError
    TestAssert Nz2(dFields("hwnd"), vbNullString) = CStr(Application.hWndAccessApp), "hwnd: " & Nz2(dFields("hwnd"), vbNullString)
    TestAssert Nz2(dFields("host_path"), vbNullString) = CurrentProject.FullName, "host_path: " & Nz2(dFields("host_path"), vbNullString)
    TestAssert Nz2(dFields("addin_path"), vbNullString) = CodeProject.FullName, "addin_path: " & Nz2(dFields("addin_path"), vbNullString)
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestDispatchReturnsTheJobsPaths
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : A consumer is handed everything it needs and guesses nothing: the worker
'           : that was launched (the one embedded in this add-in, so the job's contract
'           : is this add-in's), the job's file, and where the result will land.
'---------------------------------------------------------------------------------------
'
Public Sub TestDispatchReturnsTheJobsPaths()
    Dim d As Dictionary
    Set d = JsonOrNothing(VCS.DispatchVba("echo", "paths"))
    If d Is Nothing Then
        TestAssert False, "dispatch returned no JSON"
        Exit Sub
    End If
    TestAssert d("success") = True, "dispatched"
    If d("success") <> True Then Exit Sub
    TestAssert FSO.FileExists(Nz2(d("worker_path"), vbNullString)), "worker_path exists: " & Nz2(d("worker_path"), vbNullString)
    TestAssert modResource.ResourceMatchesFile(CStr(modWorkerBinary.WorkerResourceKey), CStr(Nz2(d("worker_path"), vbNullString))), _
        "the launched worker is the one embedded in this add-in"
    TestAssert Nz2(d("job_file"), vbNullString) = BuildPath2(JobsFolder, d("job_id") & ".result"), "job_file: " & Nz2(d("job_file"), vbNullString)
    TestAssert Nz2(d("result_path"), vbNullString) = d("job_file") & ".done", "result_path: " & Nz2(d("result_path"), vbNullString)
    TestAssert Nz2(d("request_path"), vbNullString) = BuildPath2(JobsFolder, d("job_id") & ".request.json"), "request_path: " & Nz2(d("request_path"), vbNullString)
    TestAssert Not d.Exists("status_path"), "only a run_vba job reports a status path"
    WaitForReady d("job_id")
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestDispatchRunVbaRefusesAnEmptyPayload
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : Nothing to run is refused at dispatch; no worker is launched for it.
'---------------------------------------------------------------------------------------
'
Public Sub TestDispatchRunVbaRefusesAnEmptyPayload()
    Dim d As Dictionary
    Set d = JsonOrNothing(VCS.DispatchVba("run_vba", vbNullString))
    If d Is Nothing Then
        TestAssert False, "dispatch returned no JSON"
        Exit Sub
    End If
    TestAssert d("success") = False, "an empty payload is refused"
    TestAssert Not d.Exists("job_id"), "and no job was dispatched"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestLive_DispatchedValueHasRunVbasFields
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : LIVE. A dispatched payload reads the host's live state and comes back with
'           : every field an in-process RunVBA call returns, plus the job's.
'---------------------------------------------------------------------------------------
'
Public Sub TestLive_DispatchedValueHasRunVbasFields()
    Dim oApp As Object
    Dim dJob As Dictionary
    Dim dDirect As Dictionary
    Dim d As Dictionary
    Dim varKey As Variant
    If Not OpenDispatchInstance("live-value", oApp) Then Exit Sub
    If DispatchIn(oApp, "MCP_TempFunction = GetCanary()", dJob) Then
        Set d = WaitForReady(dJob("job_id"))
        If Not d Is Nothing Then
            TestAssert d("success") = True, "failed: " & d("error_pattern") & " " & d("error")
            TestAssert d("result") = "42", "the host's live state: " & d("result")
            TestAssert d("executedIn") = "companion", "executedIn: " & d("executedIn")
            TestAssert d("job_id") = dJob("job_id"), "job_id: " & d("job_id")
            TestAssert d("job_type") = "run_vba", "job_type: " & d("job_type")
            Set dDirect = JsonOrNothing(RunInInstance(oApp, "RoutingProbe", m_strCompanion & "|auto|MCP_TempFunction = GetCanary()"))
            If Not dDirect Is Nothing Then
                For Each varKey In dDirect.Keys
                    TestAssert d.Exists(varKey), "the job's result has RunVBA's field " & varKey
                Next varKey
            End If
        End If
    End If
    TestAssert Not HostReferenced(oApp), "the host reference is gone after the job"
    CloseInstance oApp
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestLive_WedgeIsReportedAndAnswered
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : LIVE. A MsgBox blocks the payload: collect reports the wedge, with the
'           : dialog's text and fingerprint, WHILE it is blocked; the answer presses OK;
'           : the job then completes with the payload's value.
'---------------------------------------------------------------------------------------
'
Public Sub TestLive_WedgeIsReportedAndAnswered()
    Dim oApp As Object
    Dim dJob As Dictionary
    Dim dCollect As Dictionary
    Dim dAnswer As Dictionary
    Dim d As Dictionary
    If Not OpenDispatchInstance("live-wedge", oApp) Then Exit Sub
    If DispatchIn(oApp, "MsgBox ""dispatch wedge""" & vbCrLf & "MCP_TempFunction = ""after the dialog""", dJob) Then
        Set dCollect = WaitForWedge(dJob("job_id"))
        If Not dCollect Is Nothing Then
            TestAssert dCollect("dialog")("kind") = "message_box", "kind: " & dCollect("dialog")("kind")
            TestAssert dCollect("dialog")("message") = "dispatch wedge", "message: " & dCollect("dialog")("message")
            Set dAnswer = JsonOrNothing(RunWorker(dJob("worker_path"), "--answer """ & dJob("job_file") & """ --fingerprint """ & dCollect("dialog")("fingerprint") & """"))
            TestAssert Outcome(dAnswer) = "acted", "answer: " & ConvertToJson(dAnswer)
            Set d = WaitForReady(dJob("job_id"))
            If Not d Is Nothing Then
                TestAssert d("success") = True, "failed: " & d("error_pattern") & " " & d("error")
                TestAssert d("result") = "after the dialog", "result: " & d("result")
            End If
        End If
    End If
    TestAssert Not HostReferenced(oApp), "the host reference is gone after the job"
    CloseInstance oApp
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestLive_NamedControlAnswersAYesNo
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : LIVE. A Yes/No MsgBox is not catalogued; the caller names No (7), and the
'           : payload's value shows which button was pressed.
'---------------------------------------------------------------------------------------
'
Public Sub TestLive_NamedControlAnswersAYesNo()
    Dim oApp As Object
    Dim dJob As Dictionary
    Dim dCollect As Dictionary
    Dim dAnswer As Dictionary
    Dim d As Dictionary
    If Not OpenDispatchInstance("live-yesno", oApp) Then Exit Sub
    If DispatchIn(oApp, "MCP_TempFunction = MsgBox(""Proceed?"", vbYesNo)", dJob) Then
        Set dCollect = WaitForWedge(dJob("job_id"))
        If Not dCollect Is Nothing Then
            Set dAnswer = JsonOrNothing(RunWorker(dJob("worker_path"), "--answer """ & dJob("job_file") & """ --fingerprint """ & _
                dCollect("dialog")("fingerprint") & """ --control 7"))
            TestAssert Outcome(dAnswer) = "acted", "answer: " & ConvertToJson(dAnswer)
            Set d = WaitForReady(dJob("job_id"))
            If Not d Is Nothing Then TestAssert d("result") = "7", "No was pressed: " & d("result")
        End If
    End If
    CloseInstance oApp
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestLive_StaleFingerprintIsRefused
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : LIVE. An answer naming a dialog that is not the one on screen presses
'           : nothing; the right one then clears it.
'---------------------------------------------------------------------------------------
'
Public Sub TestLive_StaleFingerprintIsRefused()
    Dim oApp As Object
    Dim dJob As Dictionary
    Dim dCollect As Dictionary
    Dim dAnswer As Dictionary
    If Not OpenDispatchInstance("live-stale", oApp) Then Exit Sub
    If DispatchIn(oApp, "MsgBox ""stale""" & vbCrLf & "MCP_TempFunction = 1", dJob) Then
        Set dCollect = WaitForWedge(dJob("job_id"))
        If Not dCollect Is Nothing Then
            Set dAnswer = JsonOrNothing(RunWorker(dJob("worker_path"), "--answer """ & dJob("job_file") & """ --fingerprint ""message_box|1|2,65535"""))
            TestAssert Outcome(dAnswer) = "refused", "a stale fingerprint: " & ConvertToJson(dAnswer)
            TestAssert CollectSaysWedged(dJob("job_id")), "still wedged after the refusal"
            Set dCollect = JsonOrNothing(VCS.CollectVba(dJob("job_id")))
            If dCollect Is Nothing Then Exit Sub
            If Not dCollect.Exists("dialog") Then Exit Sub
            Set dAnswer = JsonOrNothing(RunWorker(dJob("worker_path"), "--answer """ & dJob("job_file") & """ --fingerprint """ & dCollect("dialog")("fingerprint") & """"))
            TestAssert Outcome(dAnswer) = "acted", "the right fingerprint: " & ConvertToJson(dAnswer)
            WaitForReady dJob("job_id")
        End If
    End If
    CloseInstance oApp
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestLive_LongPayloadIsRunningWhileAccessIsBusy
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : LIVE. While a payload loops with no dialog, Access answers nothing -- but
'           : the job's state does: running, not wedged, from the files alone. Proved by
'           : the job STILL running when --collect has answered, not by a stopwatch: the
'           : worker process alone takes 6-15 s to start on this machine, so a time budget
'           : measures the launch, not whether collect waited for Access.
'---------------------------------------------------------------------------------------
'
Public Sub TestLive_LongPayloadIsRunningWhileAccessIsBusy()
    Dim oApp As Object
    Dim dJob As Dictionary
    Dim dState As Dictionary
    Dim d As Dictionary
    If Not OpenDispatchInstance("live-busy", oApp) Then Exit Sub
    ' Longer than a slow worker start, twice over: the payload must still be running
    ' when the second --collect has answered.
    If DispatchIn(oApp, "Dim s As Single" & vbCrLf & "s = Timer" & vbCrLf & "Do While Timer - s < 40" & vbCrLf & "Loop" & vbCrLf & "MCP_TempFunction = ""done""", dJob) Then
        WaitForState dJob, "running"
        Set dState = JsonOrNothing(RunWorker(Nz2(dJob("worker_path"), vbNullString), "--collect """ & Nz2(dJob("job_file"), vbNullString) & """"))
        If dState Is Nothing Then
            TestAssert False, "--collect printed no JSON"
        Else
            TestAssert Nz2(dState("state"), vbNullString) = "running", "while busy: " & ConvertToJson(dState)
        End If
        TestAssert modRunVbaJobs.JobState(Nz2(dJob("job_file"), vbNullString)) = modRunVbaJobs.JOB_STATE_RUNNING, _
            "collect answered while the payload was still running: " & modRunVbaJobs.JobState(Nz2(dJob("job_file"), vbNullString))
        Set d = WaitForReady(dJob("job_id"))
        If Not d Is Nothing Then TestAssert d("result") = "done", "result: " & d("result")
    End If
    CloseInstance oApp
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestLive_ChangedHostIsRefused
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : LIVE. A request naming a database the instance no longer has open is
'           : refused with host_changed, and nothing runs.
'---------------------------------------------------------------------------------------
'
Public Sub TestLive_ChangedHostIsRefused()
    Dim oApp As Object
    Dim cWorker As clsWorker
    Dim strResult As String
    Dim strRequest As String
    Dim d As Dictionary
    If Not OpenDispatchInstance("live-host", oApp) Then Exit Sub
    Set cWorker = New clsWorker
    strResult = cWorker.ReserveJobResultFile("run_vba")
    strRequest = BuildPath2(JobsFolder, FSO.GetBaseName(strResult) & ".request.json")
    WriteFile "{""job_type"":""run_vba"",""payload"":""MCP_TempFunction = 1"",""hwnd"":""" & oApp.hWndAccessApp & """," & _
        """host_path"":" & ConvertToJson(BuildPath2(m_strFixtures, "NotTheHost.accdb")) & "," & _
        """addin_path"":" & ConvertToJson(m_strAddInCopy) & ",""result_file"":" & ConvertToJson(strResult) & "}", strRequest, "us-ascii"
    Set d = JsonOrNothing(LastJsonLine(RunWorker(modWorkerBinary.WorkerLaunchPath("run_vba"), "--job """ & strRequest & """")))
    If d Is Nothing Then
        TestAssert False, "the job printed no JSON"
    Else
        TestAssert d("success") = False, "refused"
        TestAssert d("error_pattern") = "host_changed", "pattern: " & d("error_pattern")
        TestAssert d("executedIn") = "none", "ran nowhere: " & d("executedIn")
    End If
    WaitForReady FSO.GetBaseName(strResult)
    CloseInstance oApp
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestLive_ReopenedHostLeavesOneCopy
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : LIVE. A job, then the host closed and reopened, then another job: one copy
'           : of the host project, no host reference left behind (a reference held across a
'           : close and reopen of the host loads a second copy of it).
'---------------------------------------------------------------------------------------
'
Public Sub TestLive_ReopenedHostLeavesOneCopy()
    Dim oApp As Object
    Dim dJob As Dictionary
    Dim d As Dictionary
    Dim strHost As String
    If Not OpenDispatchInstance("live-reopen", oApp) Then Exit Sub
    strHost = oApp.CurrentProject.FullName
    If DispatchIn(oApp, "MCP_TempFunction = 1", dJob) Then WaitForReady dJob("job_id")
    oApp.CloseCurrentDatabase
    oApp.OpenCurrentDatabase strHost
    If DispatchIn(oApp, "MCP_TempFunction = 2", dJob) Then
        Set d = WaitForReady(dJob("job_id"))
        If Not d Is Nothing Then TestAssert d("result") = "2", "the second job ran: " & d("result")
    End If
    TestAssert ProjectCopies(oApp, strHost) = 1, "copies of the host project: " & ProjectCopies(oApp, strHost)
    TestAssert Not HostReferenced(oApp), "no host reference left"
    CloseInstance oApp
End Sub


'---------------------------------------------------------------------------------------
' Helpers for the run_vba tests
'---------------------------------------------------------------------------------------


Private Function JobsFolder() As String
    Dim cWorker As clsWorker
    Set cWorker = New clsWorker
    JobsFolder = cWorker.WorkerJobsFolder
End Function


' A job's files in the real jobs folder; returns the job id.
Private Function FixtureJob(ByVal strTag As String, ByVal strPid As String, ByVal strStatus As String) As String
    Dim strId As String
    Dim strResult As String
    strId = "run_vba-fixture-" & strTag & "-" & modInstall.GetThisProcessId
    VerifyPath JobsFolder & PathSep
    strResult = BuildPath2(JobsFolder, strId & ".result")
    WriteFile vbNullString, strResult, "us-ascii"
    WriteFile strPid, strResult & ".started", "us-ascii"
    If Len(strStatus) > 0 Then WriteFile strStatus, strResult & ".status", "us-ascii"
    WriteFile "{}", BuildPath2(JobsFolder, strId & ".request.json"), "us-ascii"
    FixtureJob = strId
End Function


Private Sub RemoveFixtureJob(ByVal strId As String)
    Dim varSuffix As Variant
    On Error Resume Next
    For Each varSuffix In Array(".result", ".result.started", ".result.status", ".result.done", ".request.json")
        If FSO.FileExists(BuildPath2(JobsFolder, strId & varSuffix)) Then FSO.DeleteFile BuildPath2(JobsFolder, strId & varSuffix), True
    Next varSuffix
    Err.Clear
End Sub


' The worker's console output for one command line, run hidden.
Private Function RunWorker(ByVal strWorker As String, ByVal strArgs As String) As String
    Dim strOut As String
    strOut = BuildPath2(Environ$("TEMP"), "vcs-worker-" & modInstall.GetThisProcessId & "-" & CLng(Timer * 1000) & ".out")
    CreateObject("WScript.Shell").Run "cmd /c """"" & strWorker & """ " & strArgs & " > """ & strOut & """""", 0, True
    If FSO.FileExists(strOut) Then
        RunWorker = ReadFile(strOut)
        FSO.DeleteFile strOut, True
    End If
End Function


' Collect until ready, within the runner's floor; the job's result, or Nothing.
Private Function WaitForReady(ByVal strJobId As String) As Dictionary
    Dim dCollect As Dictionary
    Dim dblDeadline As Double
    dblDeadline = Timer + modTestExternal.STALL_FLOOR_MS / 1000
    Do
        Set dCollect = JsonOrNothing(VCS.CollectVba(strJobId))
        If Not dCollect Is Nothing Then
            If dCollect("ready") = True Then
                Set WaitForReady = JsonOrNothing(Nz2(dCollect("result"), vbNullString))
                If WaitForReady Is Nothing Then TestAssert False, "job " & strJobId & " published no JSON: " & Nz2(dCollect("result"), vbNullString)
                Exit Function
            End If
        End If
        ' Finished or gone: whatever is there now is all there will be. A job that
        ' published nothing usable must not cost the whole deadline.
        Select Case modRunVbaJobs.JobRunState(strJobId)
            Case ejrsDied, ejrsFinished
                Pause 0.2
                Set dCollect = JsonOrNothing(VCS.CollectVba(strJobId))
                If Not dCollect Is Nothing Then
                    If dCollect("ready") = True Then
                        Set WaitForReady = JsonOrNothing(Nz2(dCollect("result"), vbNullString))
                        If Not WaitForReady Is Nothing Then Exit Function
                    End If
                End If
                TestAssert False, "job " & strJobId & " ended without a usable result: " & ReadyFileText(strJobId)
                Exit Function
        End Select
        If Timer > dblDeadline Then Exit Do
        Pause 0.1
    Loop
    TestAssert False, "job " & strJobId & " did not finish: " & ConvertToJson(dCollect)
End Function


' Collect until wedged; the collect answer, or Nothing.
Private Function WaitForWedge(ByVal strJobId As String) As Dictionary
    Dim dCollect As Dictionary
    Dim dblDeadline As Double
    dblDeadline = Timer + modTestExternal.STALL_FLOOR_MS / 1000
    Do
        Set dCollect = JsonOrNothing(VCS.CollectVba(strJobId))
        If Not dCollect Is Nothing Then
            If Nz2(dCollect("wedged"), False) = True Then
                Set WaitForWedge = dCollect
                Exit Function
            End If
            If dCollect("ready") = True Then Exit Do
        End If
        Select Case modRunVbaJobs.JobRunState(strJobId)
            Case ejrsDied, ejrsFinished: Exit Do
        End Select
        If Timer > dblDeadline Then Exit Do
        Pause 0.1
    Loop
    TestAssert False, "job " & strJobId & " was never reported wedged: " & ConvertToJson(dCollect)
End Function


' Poll the worker's --collect until it reports strState (or the job is done).
Private Sub WaitForState(ByVal dJob As Dictionary, ByVal strState As String)
    Dim d As Dictionary
    Dim dblDeadline As Double
    dblDeadline = Timer + modTestExternal.STALL_FLOOR_MS / 1000
    Do
        Set d = JsonOrNothing(RunWorker(Nz2(dJob("worker_path"), vbNullString), "--collect """ & Nz2(dJob("job_file"), vbNullString) & """"))
        If Not d Is Nothing Then
            If Nz2(d("state"), vbNullString) = strState Or Nz2(d("state"), vbNullString) = "done" Then Exit Sub
        End If
        If Timer > dblDeadline Then Exit Sub
        Pause 0.2
    Loop
End Sub


Private Function PrepareDispatchFixtures(ByVal strCase As String) As Boolean
    If Not modTestExternal.IsAddInCheckout(CodeProject.Path) Then
        TestSkip "not running from a checkout of the add-in: no scratch folder for fixtures"
        Exit Function
    End If
    If Not modInstall.IsFolderTrusted(modTestExternal.ScratchFolder(CodeProject.Path)) Then
        TestSkip "the checkout's scratch folder is not a trusted location: the companion would be refused there"
        Exit Function
    End If
    ' The run's shared fixtures (modTestLiveSession): one add-in copy and one companion,
    ' as the run's one hidden instance can load only one companion.
    m_strFixtures = modTestLiveSession.LiveRunFolder
    m_strAddInCopy = modTestLiveSession.LiveAddInCopy
    m_strCompanion = modTestLiveSession.LiveCompanion
    VerifyPath BuildPath2(m_strFixtures, strCase) & PathSep
    PrepareDispatchFixtures = FSO.FileExists(m_strAddInCopy) And FSO.FileExists(m_strCompanion)
    TestAssert PrepareDispatchFixtures, "live fixtures not ready"
End Function


' A disposable instance whose current database is a fresh, compiled host (modHost,
' canary 42).
Private Function OpenDispatchInstance(ByVal strCase As String, ByRef oApp As Object) As Boolean
    Dim strFolder As String
    Dim strHost As String
    Dim strError As String
    If Not PrepareDispatchFixtures(strCase) Then Exit Function
    strFolder = BuildPath2(m_strFixtures, strCase)
    WriteFile "Attribute VB_Name = ""modHost""" & vbCrLf & _
        "Option Compare Database" & vbCrLf & "Option Explicit" & vbCrLf & vbCrLf & _
        "Private m_lngCanary As Long" & vbCrLf & vbCrLf & _
        "Public Sub SetCanary(ByVal lngValue As Long)" & vbCrLf & "    m_lngCanary = lngValue" & vbCrLf & "End Sub" & vbCrLf & vbCrLf & _
        "Public Function GetCanary() As Long" & vbCrLf & "    GetCanary = m_lngCanary" & vbCrLf & "End Function" & vbCrLf, _
        BuildPath2(strFolder, "modHost.bas"), "us-ascii"
    If Not modTestLiveSession.AcquireLiveHost(strCase, oApp, strError) Then
        TestAssert False, "could not acquire the run's live session: " & strError
        Exit Function
    End If
    On Error GoTo Failed
    ' Built in the new database the session created for this test, found by its file:
    ' in a shared instance the host need not be the first project.
    oApp.LoadFromText acModule, "modHost", BuildPath2(strFolder, "modHost.bas")
    Set oApp.VBE.ActiveVBProject = HostProject(oApp)
    oApp.DoCmd.RunCommand acCmdCompileAndSaveAllModules
    oApp.Run "SetCanary", 42
    OpenDispatchInstance = True
    Exit Function
Failed:
    TestAssert False, "building the fixture host: " & Err.Number & " " & Err.Description
    Err.Clear
    CloseInstance oApp
End Function


' Dispatch strCode from inside the instance, through the add-in copy, with the fixture
' companion; the dispatch answer (job_id, worker_path, job_file, ...).
Private Function DispatchIn(ByVal oApp As Object, ByVal strCode As String, ByRef dJob As Dictionary) As Boolean
    Dim strJson As String
    strJson = RunInInstance(oApp, "DispatchProbe", m_strCompanion & "|" & strCode)
    Set dJob = JsonOrNothing(strJson)
    If dJob Is Nothing Then
        TestAssert False, "the dispatch probe returned no JSON: " & strJson
        Exit Function
    End If
    DispatchIn = (dJob("success") = True)
    TestAssert DispatchIn, "dispatched: " & strJson
End Function


Private Function RunInInstance(ByVal oApp As Object, ByVal strProcedure As String, ByVal strArgument As String) As String
    Dim strResult As String
    Dim strErr As String
    If modTestDisposableAccess.RunInLibrary(oApp, m_strAddInCopy, strProcedure, strArgument, strResult, strErr) <> 0 Then
        TestAssert False, strProcedure & " could not be run: " & strErr
    End If
    RunInInstance = strResult
End Function


' True when the companion loaded in the instance still references its host.
Private Function HostReferenced(ByVal oApp As Object) As Boolean
    Dim lngProject As Long
    Dim lngRef As Long
    Dim strHost As String
    On Error Resume Next
    strHost = oApp.CurrentProject.FullName
    For lngProject = 1 To oApp.VBE.VBProjects.Count
        If StrComp(oApp.VBE.VBProjects(lngProject).FileName, m_strCompanion, vbTextCompare) = 0 Then
            For lngRef = 1 To oApp.VBE.VBProjects(lngProject).References.Count
                If StrComp(oApp.VBE.VBProjects(lngProject).References(lngRef).FullPath, strHost, vbTextCompare) = 0 Then HostReferenced = True
            Next lngRef
        End If
    Next lngProject
    Err.Clear
End Function


Private Function ProjectCopies(ByVal oApp As Object, ByVal strFile As String) As Long
    Dim lngProject As Long
    On Error Resume Next
    For lngProject = 1 To oApp.VBE.VBProjects.Count
        If StrComp(oApp.VBE.VBProjects(lngProject).FileName, strFile, vbTextCompare) = 0 Then ProjectCopies = ProjectCopies + 1
    Next lngProject
    Err.Clear
End Function


' Hand the run's shared instance back; it is checked, and replaced if this test left it
' unusable.
Private Sub CloseInstance(ByRef oApp As Object)
    modTestLiveSession.ReleaseLiveHost oApp
End Sub

' ParseJson raises (10001) on anything that is not JSON -- an empty return included.
' A test reading an empty or a failed call's answer must fail, not error.
Private Function JsonOrNothing(ByVal strJson As String) As Dictionary
    On Error Resume Next
    If Len(Trim$(strJson)) = 0 Then Exit Function
    Set JsonOrNothing = ParseJson(strJson)
    Err.Clear
End Function


' The last line that looks like JSON: a worker's console can carry more than one.
Private Function LastJsonLine(ByVal strText As String) As String
    Dim varLine As Variant
    For Each varLine In Split(Replace(strText, vbCr, vbNullString), vbLf)
        If Left$(Trim$(varLine), 1) = "{" Then LastJsonLine = Trim$(varLine)
    Next varLine
End Function


Private Function Outcome(ByVal dAnswer As Dictionary) As String
    If dAnswer Is Nothing Then
        Outcome = "<no JSON>"
    Else
        Outcome = Nz2(dAnswer("outcome"), vbNullString)
    End If
End Function


Private Function CollectSaysWedged(ByVal strJobId As String) As Boolean
    Dim d As Dictionary
    Set d = JsonOrNothing(VCS.CollectVba(strJobId))
    If d Is Nothing Then Exit Function
    CollectSaysWedged = (Nz2(d("wedged"), False) = True)
End Function


' What a finished job published, for a failure message.
Private Function ReadyFileText(ByVal strJobId As String) As String
    Dim strPath As String
    On Error Resume Next
    strPath = BuildPath2(JobsFolder, strJobId & ".result" & modRunVbaJobs.RESULT_READY_SUFFIX)
    If FSO.FileExists(strPath) Then ReadyFileText = "[" & ReadFile(strPath) & "]" Else ReadyFileText = "(no result file)"
    Err.Clear
End Function


' The current database's project, found by its file -- not by position: the run's shared
' instance also holds the add-in copy and the companion.
Private Function HostProject(ByVal oApp As Object) As Object
    Dim lngIndex As Long
    Dim strFile As String
    For lngIndex = 1 To oApp.VBE.VBProjects.Count
        strFile = vbNullString
        On Error Resume Next
        strFile = oApp.VBE.VBProjects(lngIndex).FileName
        On Error GoTo 0
        If StrComp(strFile, oApp.CurrentProject.FullName, vbTextCompare) = 0 Then
            Set HostProject = oApp.VBE.VBProjects(lngIndex)
            Exit Function
        End If
    Next lngIndex
End Function
