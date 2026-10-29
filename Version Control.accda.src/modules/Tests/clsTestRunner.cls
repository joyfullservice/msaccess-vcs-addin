VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsTestRunner"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'---------------------------------------------------------------------------------------
' Module    : clsTestRunner
' Author    : Adam Waller
' Date      : 5/7/2026
' Purpose   : Test runner engine for the TestAssert framework. Discovers test subs in
'           : CurrentVBProject, drives execution, records assertion results, and streams
'           : progress to frmVCSMain (console fallback) and/or frmVCSTestRunner (web UI).
'           :
'           : This class is a singleton managed through modObjects.TestRunner.
'---------------------------------------------------------------------------------------
Option Compare Database
Option Explicit
'@Folder("Tests")

Private Const ModuleName As String = "clsTestRunner"
Private Const GlobalTestSetupProc As String = "GlobalTestSetup"
Private Const GlobalTestTeardownProc As String = "GlobalTestTeardown"
Private Const MCP_SLOW_MS As Long = 1000
Private Const MCP_DOT_FLUSH_SEC As Currency = 0.2

' Runner state machine
Public Enum eTestRunnerState
    etrsIdle = 0
    etrsScanning = 1
    etrsReady = 2
    etrsRunning = 3
    etrsComplete = 4
    etrsCancelled = 5
End Enum

' Test result status
Public Enum eTestStatus
    etsPending = 0
    etsPassed = 1
    etsFailed = 2
    etsErrored = 3
    etsEmpty = 4
    etsSkipped = 5      ' The test declared it could not run here (TestSkip), or its result came
                        ' from a build other than this checkout's. Never counts as a pass.
End Enum

' Private UDT for internal state
Private Type udtTestRunner
    State As eTestRunnerState
    Tests As Dictionary             ' Key: "ModuleName.ProcName", Value: Dictionary (test record)
    SuiteMap As Dictionary          ' Key: folder path, Value: Collection of test keys
    CurrentTestKey As String
    AssertionCounter As Long
    AssertionResults As Collection  ' Collection of assertion result Dictionaries for current test
    CancelRequested As Boolean
    RunStartTime As Currency
    PassedCount As Long
    FailedCount As Long
    ErroredCount As Long
    EmptyCount As Long
    SkippedCount As Long
    SkipRequested As Boolean        ' The current test called TestSkip
    SkipReason As String            ' ...and why (the first reason given wins)
    TotalAssertions As Long
    PassedAssertions As Long
    FailedAssertions As Long
    ScannedAssertionCount As Long
    LastRunDurationMs As Long
    LastRunKeys As Collection
    LastResultsPath As String
    McpDots As String
    LastMcpDotFlush As Currency
    ExternalPlan As Dictionary      ' Which compiled binaries the next run includes (see SetExternalPlan)
End Type
Private this As udtTestRunner


'---------------------------------------------------------------------------------------
' Procedure : State
' Author    : Adam Waller
' Date      : 5/7/2026
' Purpose   : Current state of the test runner.
'---------------------------------------------------------------------------------------
'
Public Property Get State() As eTestRunnerState
    State = this.State
End Property


'---------------------------------------------------------------------------------------
' Procedure : Tests
' Author    : Adam Waller
' Date      : 5/7/2026
' Purpose   : Dictionary of discovered test records (populated after scan).
'---------------------------------------------------------------------------------------
'
Public Property Get Tests() As Dictionary
    Set Tests = this.Tests
End Property


'---------------------------------------------------------------------------------------
' Procedure : SuiteMap
' Author    : Adam Waller
' Date      : 5/7/2026
' Purpose   : Dictionary mapping folder/suite names to collections of test keys.
'---------------------------------------------------------------------------------------
'
Public Property Get SuiteMap() As Dictionary
    Set SuiteMap = this.SuiteMap
End Property


'---------------------------------------------------------------------------------------
' Procedure : PassedCount / FailedCount / ErroredCount / EmptyCount
' Author    : Adam Waller
' Date      : 5/7/2026
' Purpose   : Summary counts from the most recent run.
'---------------------------------------------------------------------------------------
'
Public Property Get PassedCount() As Long
    PassedCount = this.PassedCount
End Property
Public Property Get FailedCount() As Long
    FailedCount = this.FailedCount
End Property
Public Property Get ErroredCount() As Long
    ErroredCount = this.ErroredCount
End Property
Public Property Get EmptyCount() As Long
    EmptyCount = this.EmptyCount
End Property
Public Property Get SkippedCount() As Long
    SkippedCount = this.SkippedCount
End Property
Public Property Get ScannedAssertionCount() As Long
    ScannedAssertionCount = this.ScannedAssertionCount
End Property


'---------------------------------------------------------------------------------------
' Procedure : LastRunDurationMs
' Author    : Adam Waller
' Date      : 7/7/2026
' Purpose   : Duration of the most recent RunSelected/RunAll execution in milliseconds.
'---------------------------------------------------------------------------------------
'
Public Property Get LastRunDurationMs() As Long
    LastRunDurationMs = this.LastRunDurationMs
End Property


'---------------------------------------------------------------------------------------
' Procedure : LastRunKeys
' Author    : Adam Waller
' Date      : 7/8/2026
' Purpose   : Test keys executed in the most recent RunSelected/RunAll invocation.
'---------------------------------------------------------------------------------------
'
Public Property Get LastRunKeys() As Collection
    Set LastRunKeys = this.LastRunKeys
End Property


'---------------------------------------------------------------------------------------
' Procedure : LastResultsPath
' Author    : Adam Waller
' Date      : 8/28/2026
' Purpose   : Path of the TestResults_*.json written by the most recent SaveResults.
'           : Empty until a run saves, and cleared at the start of Scan so a skipped
'           : run cannot hand MCP a previous suite's file.
'---------------------------------------------------------------------------------------
'
Public Property Get LastResultsPath() As String
    LastResultsPath = this.LastResultsPath
End Property


'---------------------------------------------------------------------------------------
' Procedure : Scan
' Author    : Adam Waller
' Date      : 5/7/2026
' Purpose   : Discover test modules and test subs in CurrentVBProject.
'           : Populates the Tests dictionary and SuiteMap.
'---------------------------------------------------------------------------------------
'
Public Sub Scan()

    this.LastResultsPath = vbNullString
    this.State = etrsScanning
    ScanDiscover
    this.State = etrsReady

End Sub


'---------------------------------------------------------------------------------------
' Procedure : ScanMergingPriorResults
' Author    : Adam Waller
' Date      : 7/8/2026
' Purpose   : Rediscover tests without wiping pass/fail state for unchanged Module.Proc
'           : keys. Used when reopening the warm web runner or refreshing the tree.
'---------------------------------------------------------------------------------------
'
Public Sub ScanMergingPriorResults()

    Dim dPrior As Dictionary

    this.State = etrsScanning
    modTestRunnerDiag.DiagBegin "scan.merge"
    modTestRunnerDiag.DiagBegin "scan.snapshot"
    Set dPrior = SnapshotTestsByModuleProc()
    modTestRunnerDiag.DiagEnd "scan.snapshot"
    ScanDiscover
    modTestRunnerDiag.DiagBegin "scan.merge_prior"
    MergePriorResultsIntoDiscovered dPrior
    RebuildCountsFromTests
    modTestRunnerDiag.DiagEnd "scan.merge_prior"
    this.State = etrsReady
    modTestRunnerDiag.DiagEnd "scan.merge", "tests=" & this.Tests.Count

End Sub


'---------------------------------------------------------------------------------------
' Procedure : RunAll
' Author    : Adam Waller
' Date      : 5/7/2026
' Purpose   : Run every discovered test.
'---------------------------------------------------------------------------------------
'
Public Sub RunAll()

    ' Scan when there are no discovered tests. Covers a page-initiated (bridge) RunAll
    ' after the singleton was reset (empty Tests) -- previously this exited silently.
    If this.Tests Is Nothing Then Scan
    If this.Tests.Count = 0 Then Scan
    modTestRunnerDiag.Diag "runall", "tests=" & this.Tests.Count
    If this.Tests.Count = 0 Then
        this.State = etrsComplete
        Exit Sub
    End If

    Dim colKeys As New Collection
    Dim varKey As Variant
    For Each varKey In this.Tests.Keys
        colKeys.Add CStr(varKey)
    Next varKey
    ' Everything means the compiled binaries' suites too, unless a caller already
    ' said otherwise for this run.
    If this.ExternalPlan Is Nothing Then Set this.ExternalPlan = modTestExternal.ExternalRunPlan(Array())
    RunSelected colKeys

End Sub


'---------------------------------------------------------------------------------------
' Procedure : RunSelected
' Author    : Adam Waller
' Date      : 5/7/2026
' Purpose   : Run a specific set of tests identified by their keys.
'---------------------------------------------------------------------------------------
'
Public Sub RunSelected(colTestKeys As Collection)

    Dim varKey As Variant
    Dim dTest As Dictionary
    Dim strCmd As String
    Dim lngErrNum As Long
    Dim strErrDesc As String
    Dim strTestKey As String
    Dim strProcName As String
    Dim strCurrentModule As String
    Dim curStart As Currency
    Dim intErrorTrapping As Integer
    Dim obj As Object
    Dim lngCurrent As Long
    Dim lngTotal As Long
    Dim lngErrAtStart As Long
    Dim lngErrJournalAtStart As Long
    Dim eelAtStart As eErrorLevel
    Dim colVbaKeys As Collection
    Dim colExternalKeys As Collection
    Dim dExternalPlan As Dictionary

    ' Re-entrancy guard: a run must never nest. The web runner streams progress with
    ' DoEvents between tests, which can dispatch a queued bridge call (RunAll/etc.).
    ' A nested run would call Scan/ResetCounts and repoint this.Tests, corrupting the
    ' outer loop (stale keys -> Scripting.Dictionary auto-vivifies Empty entries ->
    ' "Object required" in the summary). Ignore any invocation while already running.
    If this.State = etrsRunning Then
        modTestRunnerDiag.Diag "run.skip", "re-entrant (already running)"
        Exit Sub
    End If

    ' Ensure tests are discovered. A targeted rerun (per-test/suite button or "Rerun
    ' failed") can arrive long after the initial scan, by which point a VBA state reset
    ' may have cleared the singleton's Tests. Unlike RunAll, RunSelected does not scan,
    ' so every supplied key would miss this.Tests and the run would stream nothing
    ' (onRunStart -> onRunComplete with no tests, leaving the rows blank). Self-heal by
    ' scanning first; the deterministic keys (Module.Proc) still match the UI's keys.
    If this.Tests Is Nothing Then Scan
    If this.Tests.Count = 0 Then Scan

    ' The compiled binaries' tests are not VBA procedures: they run in their own
    ' processes after the VBA tests, and a selected one runs its whole suite. The plan
    ' set for this run wins; otherwise it follows from the external keys selected.
    SplitRunKeys colTestKeys, colVbaKeys, colExternalKeys
    Set dExternalPlan = this.ExternalPlan
    Set this.ExternalPlan = Nothing
    If colExternalKeys.Count > 0 Then
        If dExternalPlan Is Nothing Then Set dExternalPlan = New Dictionary
        MergePlans dExternalPlan, modTestExternal.ExternalRunPlan(CollectionToArray(colExternalKeys))
    End If
    ' Their suites mean something only in a checkout of the add-in, where their builds are.
    If Not modTestExternal.IsAddInCheckout(CurrentProject.Path) Then Set dExternalPlan = Nothing

    modTestRunnerDiag.Diag "run.begin", "tests=" & colTestKeys.Count & " known=" & this.Tests.Count
    this.State = etrsRunning
    SetHostedTestRunFlag True
    this.CancelRequested = False
    Set this.LastRunKeys = New Collection
    Dim lngKeyIdx As Long
    For lngKeyIdx = 1 To colTestKeys.Count
        this.LastRunKeys.Add CStr(colTestKeys(lngKeyIdx))
    Next lngKeyIdx
    ResetCounts
    Perf.OperationStart "Run Tests"
    this.RunStartTime = Perf.MicroTimer

    ' Disable break-on-error so test errors don't stop in the debugger
    intErrorTrapping = Application.GetOption("Error Trapping")
    Application.SetOption "Error Trapping", 2  ' Break on Unhandled Errors
    SuppressErrorBreaks

    ' Set active VB project to Current DB (not Add-in)
    Set VBE.ActiveVBProject = CurrentVBProject

    ' Compile project before running tests
    On Error Resume Next
    DoCmd.RunCommand acCmdCompileAllModules
    DoEvents
    On Error GoTo 0
    If modTestRunnerUI.WebRunnerActive() Then modTestRunnerUI.RefocusWebRunner
    If Not Application.IsCompiled Then
        modTestRunnerDiag.Diag "run.skip", "not compiled"
        Log.Add T("Project has compile errors. Please resolve before running tests."), , , "red"
        ' Notify the web runner (no-op in console mode); this path exits before the
        ' normal StreamRunCancelled/StreamRunComplete events, so without it the page
        ' gets no feedback at all.
        modTestRunnerUI.StreamRunError T("Project has compile errors. Please resolve before running tests.")
        this.State = etrsCancelled
        GoTo CleanUp
    End If

    ' Form timer may have set CancelRequested during DoEvents above (or earlier).
    If this.CancelRequested Or (Operation.Status <> eosRunning) Then
        this.State = etrsCancelled
        GoTo AfterTestLoop
    End If

    ' Set up progress bar (absent when hosted in the web runner, where frmVCSMain
    ' and its progress control are never opened).
    lngTotal = colVbaKeys.Count
    this.McpDots = vbNullString
    this.LastMcpDotFlush = Perf.MicroTimer
    Log.KeepProgressVisible = True
    If Not Log.ProgressBar Is Nothing Then
        Log.ProgressBar.Reset
        Log.ProgressBar.Max = lngTotal
    End If

    modTestRunnerUI.StreamRunStart colTestKeys

    ' Reset status on all selected tests (external ones are replaced when they report)
    For Each varKey In colVbaKeys
        If this.Tests.Exists(CStr(varKey)) Then
            Set dTest = this.Tests(CStr(varKey))
            dTest("status") = etsPending
            Set dTest("assertionResults") = New Collection
            ' A message from the last run -- an error, or a skip's reason -- must not
            ' survive into a run where the test passes.
            If dTest.Exists("errorMessage") Then dTest.Remove "errorMessage"
        End If
    Next varKey

    DoEvents
    modTestRunnerUI.PollBridgeCancel
    If this.CancelRequested Or (Operation.Status <> eosRunning) Then
        this.State = etrsCancelled
        GoTo AfterTestLoop
    End If

    For Each varKey In colVbaKeys

        ' Allow pending UI events (e.g. form close) to fire
        DoEvents
        modTestRunnerUI.PollBridgeCancel

        ' Check both internal flag and operation-level cancellation
        If this.CancelRequested Or (Operation.Status <> eosRunning) Then
            this.State = etrsCancelled
            Exit For
        End If

        strTestKey = CStr(varKey)
        If Not this.Tests.Exists(strTestKey) Then GoTo NextTest

        Set dTest = this.Tests(strTestKey)
        strProcName = CStr(dTest("procName"))
        this.CurrentTestKey = strTestKey
        this.AssertionCounter = 0
        Set this.AssertionResults = New Collection
        this.SkipRequested = False
        this.SkipReason = vbNullString
        lngErrAtStart = Log.ErrorCount
        lngErrJournalAtStart = Log.ErrorJournalCount
        eelAtStart = Operation.ErrorLevel

        If dTest.Exists("fromPriorRun") Then dTest("fromPriorRun") = False

        ' Throttled progress names the current test for a hang; do not force a
        ' POST on every sub (that was ~468 HTTP calls on a full suite).
        Log.Progress lngCurrent + 1, lngTotal, strTestKey

        Log.SuppressMCPEcho = True
        modTestRunnerUI.StreamTestStart strTestKey, dTest

        ' Emit module heading when the module changes
        If StrComp(CStr(dTest("moduleName")), strCurrentModule, vbTextCompare) <> 0 Then
            strCurrentModule = CStr(dTest("moduleName"))
            Log.Add strCurrentModule, True, True, vbNullString, True
            ' Console form only; headless MCP has nothing to paint.
            If Not MCP.IsActive Then Log.Flush
        End If

        If dTest("sourceType") = "class" Then
            ' --- Class-based test: instantiate via factory, call via CallByName ---
            curStart = Perf.MicroTimer
            On Error Resume Next
            Set obj = Application.Run(BuildRunCmd("TestClassFactory"), CStr(dTest("moduleName")))
            lngErrNum = Err.Number
            strErrDesc = Err.Description
            If lngErrNum <> 0 Then Err.Clear
            On Error GoTo 0

            If lngErrNum <> 0 Then
                dTest("status") = etsErrored
                dTest("errorMessage") = "Factory error " & lngErrNum & ": " & strErrDesc
                this.ErroredCount = this.ErroredCount + 1
                LogTestResult strProcName, "ERROR", "red"
                Log.Add "    " & dTest("errorMessage"), False
                GoTo NextTest
            End If

            On Error Resume Next
            CallByName obj, strProcName, VbMethod
            lngErrNum = Err.Number
            strErrDesc = Err.Description
            If lngErrNum <> 0 Then Err.Clear
            On Error GoTo 0

            ' Release instance (fires Class_Terminate for teardown)
            Set obj = Nothing
        Else
            ' --- Standard module test: Application.Run ---
            If Not GlobalProcExists(strProcName) Then
                dTest("status") = etsErrored
                dTest("errorMessage") = "Not callable (Option Private Module or not found): " & strProcName
                this.ErroredCount = this.ErroredCount + 1
                ' Recorded as an error, as it always was -- it was never a skip, and
                ' "SKIP" now names the SKIPPED status.
                LogTestResult strProcName, "NOT CALLABLE", "red"
                Log.Add "    " & dTest("errorMessage"), False
                GoTo NextTest
            End If

            strCmd = BuildRunCmd(strProcName)
            curStart = Perf.MicroTimer
            On Error Resume Next
            Application.Run strCmd
            lngErrNum = Err.Number
            strErrDesc = Err.Description
            If lngErrNum <> 0 Then Err.Clear
            On Error GoTo 0
        End If

        ' Store assertion results and duration
        Set dTest("assertionResults") = this.AssertionResults
        dTest("durationMs") = CLng((Perf.MicroTimer - curStart) * 1000)

        ' Classify outcome and log result (see ClassifyOutcome for the order)
        Select Case ClassifyOutcome(lngErrNum, _
                (Log.ErrorCount > lngErrAtStart Or Operation.ErrorLevel > eelAtStart), _
                this.AssertionCounter, AnyAssertionFailed(this.AssertionResults), _
                this.SkipRequested)
            Case etsErrored
                dTest("status") = etsErrored
                If lngErrNum <> 0 Then
                    dTest("errorMessage") = "Error " & lngErrNum & ": " & strErrDesc
                Else
                    AttachLoggedErrors dTest, lngErrJournalAtStart
                    If Not dTest.Exists("errorMessage") Then
                        dTest("errorMessage") = T("Logged error(s) during test (see console or TestRun log)")
                    End If
                End If
                this.ErroredCount = this.ErroredCount + 1
                LogTestResult strProcName, "ERROR", "red", dTest("durationMs")
                Log.Add "    " & dTest("errorMessage"), False
            Case etsFailed
                dTest("status") = etsFailed
                this.FailedCount = this.FailedCount + 1
                LogTestResult strProcName, "FAIL", "red", dTest("durationMs")
                LogAssertionDetails this.AssertionResults
            Case etsSkipped
                dTest("status") = etsSkipped
                dTest("errorMessage") = this.SkipReason
                this.SkippedCount = this.SkippedCount + 1
                LogTestResult strProcName, "SKIP", "orange", dTest("durationMs")
                Log.Add "    " & this.SkipReason, False
            Case etsEmpty
                dTest("status") = etsEmpty
                this.EmptyCount = this.EmptyCount + 1
                LogTestResult strProcName, "EMPTY", "gray", dTest("durationMs")
            Case Else
                dTest("status") = etsPassed
                this.PassedCount = this.PassedCount + 1
                LogTestResult strProcName, "PASS", "green", dTest("durationMs")
                LogAssertionDetails this.AssertionResults
        End Select

NextTest:
        ' Compact MCP stream (dots / named slow / FAIL) is separate from the
        ' Access console layout, which stayed file-only via SuppressMCPEcho.
        Log.SuppressMCPEcho = False
        If Len(this.CurrentTestKey) > 0 Then
            If this.Tests.Exists(this.CurrentTestKey) Then
                Set dTest = this.Tests(this.CurrentTestKey)
                If CLng(dTest("status")) <> etsPending Then
                    McpNoteTest this.CurrentTestKey, dTest
                    modTestRunnerUI.StreamTestComplete this.CurrentTestKey, dTest
                    lngCurrent = lngCurrent + 1
                    Operation.Pulse
                End If
            End If
            this.CurrentTestKey = vbNullString
        End If
    Next varKey

    ' Then the compiled binaries' suites, one binary at a time, as decided.
    If Not dExternalPlan Is Nothing And this.State <> etrsCancelled Then
        If dExternalPlan.Count > 0 Then RunExternalHosts dExternalPlan
    End If

AfterTestLoop:
    FlushMcpDots
    Log.SuppressMCPEcho = False
    Log.KeepProgressVisible = False
    If Not Log.ProgressBar Is Nothing Then Log.ProgressBar.Hide
    Perf.OperationEnd
    this.CurrentTestKey = vbNullString
    If this.State <> etrsCancelled Then this.State = etrsComplete

    this.LastRunDurationMs = CLng((Perf.MicroTimer - this.RunStartTime) * 1000)
    If this.State = etrsCancelled Then
        modTestRunnerUI.StreamRunCancelled
    Else
        modTestRunnerUI.StreamRunComplete this.LastRunDurationMs
    End If

    modTestRunnerDiag.DiagBegin "run.summary"
    LogRunSummary
    modTestRunnerDiag.DiagEnd "run.summary"

CleanUp:
    ' Restore original error trapping settings
    RestoreErrorBreaks
    Application.SetOption "Error Trapping", intErrorTrapping
    SetHostedTestRunFlag False

End Sub


'---------------------------------------------------------------------------------------
' Procedure : SetHostedTestRunFlag
' Author    : Adam Waller
' Date      : 8/21/2026
' Purpose   : Tell the project under test that a run is driving it. The operation that
'           : owns the run lives here, in the add-in, but test procedures execute in the
'           : project being tested, where nothing about that operation is visible - and a
'           : user project has no operation API at all. modTestAssert is the one module
'           : present in every project that runs tests, so it carries the signal.
'           : A project whose copy of modTestAssert predates SetTestRunActive simply does
'           : not get the notification.
'---------------------------------------------------------------------------------------
'
Private Sub SetHostedTestRunFlag(blnActive As Boolean)

    LogUnhandledErrors
    On Error Resume Next

    ' BuildRunCmd qualifies by file path, which matters here more than anywhere else:
    ' when the add-in tests its own source both projects are named MSAccessVCS and both
    ' contain a modTestAssert, so an unqualified call would set the flag on the wrong one.
    If GlobalProcExists("SetTestRunActive") Then
        Application.Run BuildRunCmd("SetTestRunActive"), blnActive
    End If
    Err.Clear

End Sub


'---------------------------------------------------------------------------------------
' Procedure : RunFailed
' Author    : Adam Waller
' Date      : 5/7/2026
' Purpose   : Re-run only tests that failed or errored in the last run.
'---------------------------------------------------------------------------------------
'
Public Sub RunFailed()

    If this.Tests Is Nothing Then Exit Sub

    Dim colKeys As New Collection
    Dim varKey As Variant
    Dim dTest As Dictionary
    For Each varKey In this.Tests.Keys
        Set dTest = this.Tests(CStr(varKey))
        If dTest("status") = etsFailed Or dTest("status") = etsErrored Then
            colKeys.Add CStr(varKey)
        End If
    Next varKey

    If colKeys.Count > 0 Then RunSelected colKeys

End Sub


'---------------------------------------------------------------------------------------
' Procedure : HasFailedTests
' Author    : Adam Waller
' Date      : 7/9/2026
' Purpose   : True when any discovered test is currently failed or errored (including
'           : statuses reloaded from durable state).
'---------------------------------------------------------------------------------------
'
Public Function HasFailedTests() As Boolean

    Dim varKey As Variant
    Dim dTest As Dictionary

    If this.Tests Is Nothing Then Exit Function
    For Each varKey In this.Tests.Keys
        Set dTest = this.Tests(CStr(varKey))
        If dTest("status") = etsFailed Or dTest("status") = etsErrored Then
            HasFailedTests = True
            Exit Function
        End If
    Next varKey

End Function


'---------------------------------------------------------------------------------------
' Procedure : InvokeGlobalTestSetup
' Author    : Adam Waller
' Date      : 6/2/2026
' Purpose   : Call the target project's optional GlobalTestSetup hook once per test run.
'           : No-op when the procedure is absent. Hook errors are logged and non-fatal.
'---------------------------------------------------------------------------------------
'
Public Sub InvokeGlobalTestSetup()
    InvokeOptionalGlobalHook GlobalTestSetupProc
End Sub


'---------------------------------------------------------------------------------------
' Procedure : InvokeGlobalTestTeardown
' Author    : Adam Waller
' Date      : 6/2/2026
' Purpose   : Call the target project's optional GlobalTestTeardown hook once per test
'           : run. No-op when the procedure is absent. Hook errors are logged and
'           : non-fatal.
'---------------------------------------------------------------------------------------
'
Public Sub InvokeGlobalTestTeardown()
    InvokeOptionalGlobalHook GlobalTestTeardownProc
End Sub


'---------------------------------------------------------------------------------------
' Procedure : Cancel
' Author    : Adam Waller
' Date      : 5/7/2026
' Purpose   : Request cancellation of the current run. The current test will finish
'           : before the run stops.
'---------------------------------------------------------------------------------------
'
Public Sub Cancel()
    this.CancelRequested = True
End Sub


'---------------------------------------------------------------------------------------
' Procedure : ResolveFilters
' Author    : Adam Waller
' Date      : 5/18/2026
' Purpose   : Resolve ParamArray filter arguments into a collection of test keys to run.
'           : Each argument is resolved in priority order:
'           :   1. Module name (exact match)
'           :   2. Suite/folder name (exact or final-segment match on SuiteMap keys)
'           :   3. Procedure name (match on procName or full Module.Procedure key)
'           :   4. Tag (match against test tags)
'           : Prefix with "-" to exclude. Inclusions combine with OR; exclusions with AND.
'           : If only exclusions are specified, the base set is all tests.
'---------------------------------------------------------------------------------------
'
Public Function ResolveFilters(varFilters As Variant) As Collection

    Dim colIncludeKeys As New Collection
    Dim dExcludeKeys As New Dictionary
    Dim blnHasIncludes As Boolean
    Dim lngIdx As Long
    Dim strFilter As String
    Dim strRaw As String
    Dim blnExclude As Boolean
    Dim colMatched As Collection
    Dim varKey As Variant
    Dim i As Long

    For lngIdx = LBound(varFilters) To UBound(varFilters)
        strFilter = Trim$(CStr(varFilters(lngIdx)))
        If Len(strFilter) = 0 Then GoTo NextFilter

        ' Determine if exclusion
        If Left$(strFilter, 1) = "-" Then
            blnExclude = True
            strRaw = Mid$(strFilter, 2)
        Else
            blnExclude = False
            strRaw = strFilter
        End If
        If Len(strRaw) = 0 Then GoTo NextFilter

        ' Resolve the filter value to a set of test keys
        Set colMatched = ResolveOneFilter(strRaw)

        ' Add to inclusion or exclusion set
        If blnExclude Then
            For i = 1 To colMatched.Count
                If Not dExcludeKeys.Exists(CStr(colMatched(i))) Then
                    dExcludeKeys.Add CStr(colMatched(i)), True
                End If
            Next i
        Else
            blnHasIncludes = True
            For i = 1 To colMatched.Count
                On Error Resume Next
                colIncludeKeys.Add CStr(colMatched(i)), CStr(colMatched(i))
                On Error GoTo 0
            Next i
        End If

NextFilter:
    Next lngIdx

    ' Build final result: start from includes (or all tests), then remove exclusions
    Dim colResult As New Collection
    If blnHasIncludes Then
        ' Use the inclusion set as the base
        For i = 1 To colIncludeKeys.Count
            If Not dExcludeKeys.Exists(CStr(colIncludeKeys(i))) Then
                colResult.Add CStr(colIncludeKeys(i))
            End If
        Next i
    Else
        ' No inclusions specified — start with all tests
        For Each varKey In this.Tests.Keys
            If Not dExcludeKeys.Exists(CStr(varKey)) Then
                colResult.Add CStr(varKey)
            End If
        Next varKey
    End If

    Set ResolveFilters = colResult

End Function


'---------------------------------------------------------------------------------------
' Procedure : ResolveOneFilter
' Author    : Adam Waller
' Date      : 5/18/2026
' Purpose   : Resolve a single filter value (without the "-" prefix) to matching test
'           : keys using the 4-level priority: module, suite, procedure, tag.
'---------------------------------------------------------------------------------------
'
Private Function ResolveOneFilter(strValue As String) As Collection

    Dim colResult As New Collection
    Dim varKey As Variant
    Dim dTest As Dictionary
    Dim varSuiteKey As Variant
    Dim colSuiteTests As Collection
    Dim varParts As Variant
    Dim strLastSegment As String
    Dim i As Long
    Dim colTags As Collection

    ' 1. Try as module name
    For Each varKey In this.Tests.Keys
        Set dTest = this.Tests(CStr(varKey))
        If StrComp(CStr(dTest("moduleName")), strValue, vbTextCompare) = 0 Then
            colResult.Add CStr(varKey)
        End If
    Next varKey
    If colResult.Count > 0 Then
        Set ResolveOneFilter = colResult
        Exit Function
    End If

    ' 2. Try as suite/folder name (exact match or final-segment match)
    For Each varSuiteKey In this.SuiteMap.Keys
        If StrComp(CStr(varSuiteKey), strValue, vbTextCompare) = 0 Then
            ' Exact match on suite key
            Set colSuiteTests = this.SuiteMap(CStr(varSuiteKey))
            For i = 1 To colSuiteTests.Count
                colResult.Add CStr(colSuiteTests(i))
            Next i
        Else
            ' Check if the last dot-segment matches
            varParts = Split(CStr(varSuiteKey), ".")
            strLastSegment = CStr(varParts(UBound(varParts)))
            If StrComp(strLastSegment, strValue, vbTextCompare) = 0 Then
                Set colSuiteTests = this.SuiteMap(CStr(varSuiteKey))
                For i = 1 To colSuiteTests.Count
                    colResult.Add CStr(colSuiteTests(i))
                Next i
            End If
        End If
    Next varSuiteKey
    If colResult.Count > 0 Then
        Set ResolveOneFilter = colResult
        Exit Function
    End If

    ' 3. Try as procedure name or full Module.Procedure key
    For Each varKey In this.Tests.Keys
        Set dTest = this.Tests(CStr(varKey))
        If StrComp(CStr(dTest("procName")), strValue, vbTextCompare) = 0 Then
            colResult.Add CStr(varKey)
        ElseIf StrComp(CStr(varKey), strValue, vbTextCompare) = 0 Then
            colResult.Add CStr(varKey)
        End If
    Next varKey
    If colResult.Count > 0 Then
        Set ResolveOneFilter = colResult
        Exit Function
    End If

    ' 4. Treat as tag
    For Each varKey In this.Tests.Keys
        Set dTest = this.Tests(CStr(varKey))
        Set colTags = dTest("tags")
        If TestHasTag(colTags, strValue) Then
            colResult.Add CStr(varKey)
        End If
    Next varKey

    Set ResolveOneFilter = colResult

End Function


'---------------------------------------------------------------------------------------
' Procedure : TestHasTag
' Author    : Adam Waller
' Date      : 5/18/2026
' Purpose   : Check if a test's tag collection contains the specified tag (case-insensitive).
'---------------------------------------------------------------------------------------
'
Private Function TestHasTag(colTags As Collection, strTag As String) As Boolean

    Dim i As Long
    Dim strLower As String

    If colTags Is Nothing Then Exit Function
    strLower = LCase$(strTag)

    For i = 1 To colTags.Count
        If StrComp(CStr(colTags(i)), strLower, vbTextCompare) = 0 Then
            TestHasTag = True
            Exit Function
        End If
    Next i

End Function


'---------------------------------------------------------------------------------------
' Procedure : RecordAssertion
' Author    : Adam Waller
' Date      : 5/7/2026
' Purpose   : Called by HandleTestAssertion when a TestAssert fires during a test run.
'           : Records the result for the current test.
'---------------------------------------------------------------------------------------
'
Public Sub RecordAssertion(ByVal blnCondition As Boolean, ByVal varContext As Variant)

    Dim dResult As Dictionary

    this.AssertionCounter = this.AssertionCounter + 1
    this.TotalAssertions = this.TotalAssertions + 1
    If blnCondition Then
        this.PassedAssertions = this.PassedAssertions + 1
    Else
        this.FailedAssertions = this.FailedAssertions + 1
    End If

    Set dResult = New Dictionary
    dResult.Add "seq", this.AssertionCounter
    dResult.Add "passed", blnCondition
    dResult.Add "context", IIf(IsMissing(varContext) Or IsEmpty(varContext), vbNullString, CStr(varContext))

    this.AssertionResults.Add dResult

End Sub


'---------------------------------------------------------------------------------------
' Procedure : RecordSkip
' Author    : bclothier
' Date      : 9/30/2026
' Purpose   : Called by HandleTestSkip when a test declares, through TestSkip, that it
'           : cannot run here. The test is recorded as SKIPPED with the reason -- unless
'           : something worse has already happened to it; see ClassifyOutcome.
'---------------------------------------------------------------------------------------
'
Public Sub RecordSkip(ByVal strReason As String)
    this.SkipRequested = True
    If Len(this.SkipReason) = 0 Then
        If Len(strReason) = 0 Then strReason = T("Skipped (no reason given)")
        this.SkipReason = strReason
    End If
End Sub


'---------------------------------------------------------------------------------------
' Procedure : ClassifyOutcome
' Author    : bclothier
' Date      : 9/30/2026
' Purpose   : The status a finished test earns, from what happened while it ran.
'           : ERRORED > FAILED > SKIPPED > EMPTY > PASSED: a failure before a skip is
'           : still a failure that happened, and passing setup checks before a skip do
'           : not make the test a pass.
'---------------------------------------------------------------------------------------
'
Public Function ClassifyOutcome(ByVal lngErrNumber As Long, ByVal blnLoggedError As Boolean, _
    ByVal lngAssertions As Long, ByVal blnAnyFailed As Boolean, _
    ByVal blnSkipped As Boolean) As eTestStatus
    If lngErrNumber <> 0 Or blnLoggedError Then
        ClassifyOutcome = etsErrored
    ElseIf blnAnyFailed Then
        ClassifyOutcome = etsFailed
    ElseIf blnSkipped Then
        ClassifyOutcome = etsSkipped
    ElseIf lngAssertions = 0 Then
        ClassifyOutcome = etsEmpty
    Else
        ClassifyOutcome = etsPassed
    End If
End Function


'---------------------------------------------------------------------------------------
' Procedure : RunIsGreen
' Author    : bclothier
' Date      : 9/30/2026
' Purpose   : The one definition of a green run, used everywhere a verdict is given:
'           : not cancelled, something passed, and nothing failed, errored or was
'           : skipped. A skipped test was not tested, so a run containing one has not
'           : shown that everything works.
'---------------------------------------------------------------------------------------
'
Public Function RunIsGreen(ByVal blnCancelled As Boolean, ByVal lngPassed As Long, _
    ByVal lngFailed As Long, ByVal lngErrored As Long, ByVal lngSkipped As Long) As Boolean
    RunIsGreen = (Not blnCancelled) And _
        (lngFailed = 0 And lngErrored = 0 And lngSkipped = 0 And lngPassed > 0)
End Function


'---------------------------------------------------------------------------------------
' Procedure : IsInsideTestedProject / SelfHostRefusalJson
' Author    : bclothier
' Date      : 9/30/2026
' Purpose   : True when the runner's own code (strCodePath, CodeProject) is the database
'           : it is about to test (strCurrentPath, CurrentProject). Assertions reach the
'           : runner through the INSTALLED add-in, so a runner executing inside the
'           : project under test never receives one: every test reports EMPTY and the
'           : run proves nothing -- and running a runner inside the project it rewrites
'           : has crashed Access. ExecuteTests refuses the run when this is True, and
'           : SelfHostRefusalJson is what a headless caller gets back instead.
'---------------------------------------------------------------------------------------
'
Public Function IsInsideTestedProject(ByVal strCodePath As String, ByVal strCurrentPath As String) As Boolean
    ' An empty path names no database, so it cannot be the same one. ExecuteTests
    ' has already refused a run with no database open; this keeps the predicate
    ' from reading two unknowns as a match.
    If Len(strCodePath) = 0 Or Len(strCurrentPath) = 0 Then Exit Function
    IsInsideTestedProject = (StrComp(strCodePath, strCurrentPath, vbTextCompare) = 0)
End Function

Public Function SelfHostRefusalJson() As String
    SelfHostRefusalJson = "{""error"":""Refusing to run tests from inside the project under test: " & _
        "its assertions would never reach the runner. Install the add-in and run the tests " & _
        "through the installed add-in."",""allPassed"":false}"
End Function


'---------------------------------------------------------------------------------------
' Procedure : MergeExternalRun
' Author    : bclothier
' Date      : 9/30/2026
' Purpose   : Merge the results of a compiled binary's unit suites (the worker's --test,
'           : the library's TestRunner.RunAll) into this runner, one test per check.
'           : strBuiltPath is this checkout's build of that binary: if the file that
'           : actually ran is not identical to it, or there is no build, every result
'           : from the binary is recorded as SKIPPED with the reason, because it
'           : describes some other build. JSON that cannot be read, or that reports an
'           : error, becomes one ERRORED entry -- never zero tests.
'---------------------------------------------------------------------------------------
'
Public Sub MergeExternalRun(ByVal strBinary As String, ByVal strJson As String, _
    ByVal strBuiltPath As String)

    Dim dRoot As Dictionary
    Dim dTests As Dictionary
    Dim dTest As Dictionary
    Dim varKey As Variant
    Dim strReason As String

    If this.Tests Is Nothing Then Set this.Tests = New Dictionary
    If this.SuiteMap Is Nothing Then Set this.SuiteMap = New Dictionary

    ' A result that does not parse is not "no tests": it is a run that failed.
    On Error Resume Next
    Set dRoot = ParseJson(strJson)
    If Err.Number <> 0 Then Set dRoot = Nothing
    Err.Clear
    On Error GoTo 0

    If dRoot Is Nothing Then
        AddExternalRunError strBinary, T("The {0} test run did not return readable results: {1}", _
            var0:=strBinary, var1:=Left$(strJson, 200))
    ElseIf dRoot.Exists("error") Then
        AddExternalRunError strBinary, T("The {0} test run reported an error: {1}", _
            var0:=strBinary, var1:=CStr(Nz(dRoot("error"), vbNullString)))
    ElseIf Not dRoot.Exists("tests") Then
        AddExternalRunError strBinary, T("The {0} test run returned no tests.", var0:=strBinary)
    ElseIf TypeName(dRoot("tests")) <> "Dictionary" Then
        AddExternalRunError strBinary, T("The {0} test run returned no tests.", var0:=strBinary)
    Else
        ' Results from a file that is not this checkout's build describe some other
        ' code. Every one of them is SKIPPED, with the reason, rather than trusted.
        strReason = modTestExternal.IdentitySkipReason( _
            CStr(Nz(dRoot("path"), vbNullString)), strBuiltPath)
        Set dTests = dRoot("tests")
        For Each varKey In dTests.Keys
            Set dTest = DictionaryFromStateEntry(CStr(varKey), dTests(CStr(varKey)))
            dTest("sourceType") = "external"
            dTest("fromPriorRun") = False
            If Len(strReason) > 0 Then
                dTest("status") = etsSkipped
                dTest("errorMessage") = strReason
            End If
            AddOrReplaceTest CStr(varKey), dTest
        Next varKey
    End If

    RebuildCountsFromTests

End Sub


'---------------------------------------------------------------------------------------
' Procedure : SetExternalPlan
' Author    : bclothier
' Date      : 9/30/2026
' Purpose   : Which compiled binaries the NEXT run includes, and with which suites
'           : (see modTestExternal.ExternalRunPlan). Used once and then cleared. A
'           : filtered run sets it from its filters; without it, RunAll includes every
'           : binary and RunSelected the binaries of the external keys it was given.
'---------------------------------------------------------------------------------------
'
Public Sub SetExternalPlan(ByVal dPlan As Dictionary)
    Set this.ExternalPlan = dPlan
End Sub


'---------------------------------------------------------------------------------------
' Procedure : RunExternalHosts
' Author    : bclothier
' Date      : 9/30/2026
' Purpose   : Run the planned binaries' suites as worker jobs -- the worker's own, then
'           : the library's in a disposable second Access -- and merge each binary's
'           : results as tests of this run. One binary at a time.
'---------------------------------------------------------------------------------------
'
Private Sub RunExternalHosts(ByVal dPlan As Dictionary)

    Dim varBinary As Variant
    Dim strBinary As String
    Dim strJson As String
    Dim strError As String
    Dim colChanged As Collection
    Dim varKey As Variant

    Set colChanged = New Collection

    For Each varBinary In Split(modTestExternal.EXTERNAL_BINARIES, ",")
        strBinary = CStr(varBinary)
        If dPlan.Exists(strBinary) Then
            If this.CancelRequested Or (Operation.Status <> eosRunning) Then
                this.State = etrsCancelled
                Exit For
            End If
            Log.Add strBinary & " (" & IIf(Len(CStr(dPlan(strBinary))) = 0, T("all suites"), _
                CStr(dPlan(strBinary))) & ")", True, True, vbNullString, True
            If Not MCP.IsActive Then Log.Flush
            strJson = RunExternalJob(strBinary, CStr(dPlan(strBinary)), ExternalHistory(strBinary), strError)
            MergeExternalResult strBinary, strJson, strError, CStr(dPlan(strBinary)), colChanged
        End If
    Next varBinary

    modTestRunnerUI.StreamExternalProgress vbNullString

    ' The web runner's tree was published before these tests existed. Republish it,
    ' then send their results, so each appears as a row of its own.
    If colChanged.Count > 0 Then
        modTestRunnerUI.RepublishTestTree Me.GetTestTreeAsJson
        For Each varKey In colChanged
            If this.Tests.Exists(CStr(varKey)) Then
                modTestRunnerUI.StreamTestComplete CStr(varKey), this.Tests(CStr(varKey))
            End If
        Next varKey
    End If

End Sub


'---------------------------------------------------------------------------------------
' Procedure : RunExternalJob
' Author    : bclothier
' Date      : 9/30/2026
' Purpose   : Dispatch one binary's test job and wait for its result. Returns the
'           : recorder's JSON, or "" with the reason in strError.
'           :
'           : NO FIXED TIMEOUT. The wait ends when the result arrives, when the worker's
'           : process is gone, or when the run has been SILENT -- measured from its last
'           : heartbeat -- for longer than StallThresholdMs allows for the phase it is in.
'           : A slow run keeps beating and is waited for; a stuck one stops beating and
'           : is ended, worker and any Access it started, so nothing is left behind.
'---------------------------------------------------------------------------------------
'
Private Function RunExternalJob(ByVal strBinary As String, ByVal strSuites As String, _
    ByVal dHistory As Dictionary, ByRef strError As String) As String

    Dim strJobType As String
    Dim dExtra As Dictionary
    Dim strJobId As String
    Dim strDispatchError As String
    Dim strBeatPath As String
    Dim curDispatched As Currency
    Dim strResult As String
    Dim strCollectError As String
    Dim dBeat As Dictionary
    Dim strPhase As String
    Dim dblSilentMs As Double
    Dim lngWorkerPid As Long
    Dim lngHostPid As Long
    Dim lngBeatPid As Long
    Dim strLabel As String
    Dim strLastLabel As String
    Dim strHistoryKey As String
    Dim objRoot As Object

    strError = vbNullString

    If strBinary = "Worker" Then
        strJobType = JOB_TYPE_RUN_TESTS
    Else
        strJobType = JOB_TYPE_RUN_LIBRARY_TESTS
        ' Runs are one at a time, so any copy still there belongs to a run that ended early.
        modTestExternal.SweepRunCopies CurrentProject.Path
        Set dExtra = New Dictionary
        dExtra.Add "addin_path", modTestExternal.InstalledAddInRunPath
        dExtra.Add "scratch_folder", modTestExternal.ScratchFolder(CurrentProject.Path)
        ' Forwarded, not inherited: an Access started through COM does not get this
        ' process's environment.
        dExtra.Add "negative_control", (Len(Environ$(modTestExternal.NEGATIVE_CONTROL_VARIABLE)) > 0)
    End If

    strJobId = modRunVbaJobs.DispatchJob(strJobType, strSuites, strDispatchError, dExtra)
    If Len(strJobId) = 0 Then
        strError = T("The {0} suites could not be started: {1}", var0:=strBinary, var1:=strDispatchError)
        Exit Function
    End If

    strBeatPath = modRunVbaJobs.JobHeartbeatPath(modRunVbaJobs.JobReservationPath(strJobId))
    curDispatched = Perf.MicroTimer

    Do
        DoEvents
        modTestRunnerUI.PollBridgeCancel

        If modRunVbaJobs.CollectJob(strJobId, strResult, strCollectError) Then Exit Do
        If Len(strCollectError) > 0 Then
            strError = T("The {0} suites' result could not be read: {1}", var0:=strBinary, var1:=strCollectError)
            Exit Function
        End If

        If lngWorkerPid = 0 Then lngWorkerPid = modRunVbaJobs.JobWorkerPid(strJobId)

        If this.CancelRequested Or (Operation.Status <> eosRunning) Then
            modTestExternal.EndProcess lngWorkerPid
            modTestExternal.EndProcess lngHostPid
            this.State = etrsCancelled
            strError = T("The {0} suites were cancelled.", var0:=strBinary)
            Exit Function
        End If

        If modRunVbaJobs.JobRunState(strJobId) = ejrsDied Then
            ' A worker can publish and exit between two polls; look once more.
            If modRunVbaJobs.CollectJob(strJobId, strResult, strCollectError) Then Exit Do
            modTestExternal.EndProcess lngHostPid
            strError = T("The {0} worker stopped without returning a result.", var0:=strBinary)
            Exit Function
        End If

        Set dBeat = modTestExternal.ReadHeartbeat(strBeatPath)
        If dBeat Is Nothing Then
            strPhase = "dispatch"
            dblSilentMs = (Perf.MicroTimer - curDispatched) * 1000
            strLabel = strBinary & ": " & T("starting")
        Else
            strPhase = CStr(Nz(dBeat("phase"), vbNullString))
            dblSilentMs = modTestExternal.HeartbeatAgeMs(dBeat)
            ' Beats written from inside a second Access carry that instance's pid; the
            ' worker's own beats name it as host_pid. Either way, remember it.
            If dBeat.Exists("host_pid") Then lngHostPid = CLng(Nz(dBeat("host_pid"), 0))
            lngBeatPid = CLng(Nz(dBeat("pid"), 0))
            If lngBeatPid > 0 And lngWorkerPid > 0 And lngBeatPid <> lngWorkerPid Then lngHostPid = lngBeatPid
            If strPhase = "suite" Then
                strLabel = CStr(Nz(dBeat("suite"), strBinary)) & " (" & _
                    (CLng(Nz(dBeat("suites_done"), 0)) + 1) & "/" & CLng(Nz(dBeat("suites_total"), 0)) & ")"
            Else
                strLabel = strBinary & ": " & strPhase
            End If
        End If

        If strLabel <> strLastLabel Then
            strLastLabel = strLabel
            Log.Progress 0, 1, strLabel
            modTestRunnerUI.StreamExternalProgress strLabel
            Operation.Pulse
        End If

        ' During a suite, the history that applies is that suite's own; the host's
        ' steps around the suites have none and get the floor.
        strHistoryKey = strPhase
        If strPhase = "suite" And Not dBeat Is Nothing Then strHistoryKey = CStr(Nz(dBeat("suite"), strPhase))
        If dblSilentMs > modTestExternal.StallThresholdMs(dHistory, strHistoryKey) Then
            modTestExternal.EndProcess lngWorkerPid
            modTestExternal.EndProcess lngHostPid
            strError = T("The {0} suites stopped responding: nothing was heard for {1} s during '{2}'. " & _
                "The worker and any Access instance it started were ended.", _
                var0:=strBinary, var1:=Format$(dblSilentMs / 1000, "0"), var2:=strLabel)
            Exit Function
        End If

        Pause 0.1
    Loop

    ' A job that could not run returns the worker's failure envelope, not results.
    On Error Resume Next
    Set objRoot = ParseJson(strResult)
    If Err.Number <> 0 Then Set objRoot = Nothing
    Err.Clear
    On Error GoTo 0
    If Not objRoot Is Nothing Then
        If TypeName(objRoot) = "Dictionary" Then
            If objRoot.Exists("success") Then
                If objRoot("success") = False Then
                    strError = T("The {0} suites could not run: {1}", var0:=strBinary, _
                        var1:=CStr(Nz(objRoot("error_message"), vbNullString)))
                    Exit Function
                End If
            End If
        End If
    End If

    RunExternalJob = strResult

End Function


'---------------------------------------------------------------------------------------
' Procedure : ExternalHistory
' Author    : bclothier
' Date      : 9/30/2026
' Purpose   : How long each of this binary's suites took when last recorded -- module
'           : name ("Worker_WatchdogGuardTests") -> ms, from the durable state. The
'           : silence allowed while a suite runs is derived from THAT suite's history
'           : only. A single bound for every suite was tried first, and after a run of
'           : one fast suite it allowed three seconds to a suite that legitimately
'           : blocks for longer, which was then killed as stuck. A suite with no history
'           : gets the floor.
'---------------------------------------------------------------------------------------
'
Private Function ExternalHistory(ByVal strBinary As String) As Dictionary

    Dim dRoot As Dictionary
    Dim dTests As Dictionary
    Dim dEntry As Dictionary
    Dim dSums As Dictionary
    Dim varKey As Variant
    Dim strModule As String

    Set ExternalHistory = New Dictionary
    On Error Resume Next

    Set dRoot = modTestState.LoadState
    If dRoot Is Nothing Then Exit Function
    If Not dRoot.Exists("tests") Then Exit Function
    If TypeName(dRoot("tests")) <> "Dictionary" Then Exit Function
    Set dTests = dRoot("tests")

    Set dSums = New Dictionary
    For Each varKey In dTests.Keys
        If StrComp(Left$(CStr(varKey), Len(strBinary) + 1), strBinary & "_", vbTextCompare) = 0 Then
            If TypeName(dTests(varKey)) = "Dictionary" Then
                Set dEntry = dTests(varKey)
                If dEntry.Exists("moduleName") And dEntry.Exists("durationMs") Then
                    strModule = CStr(Nz(dEntry("moduleName"), vbNullString))
                    If Len(strModule) > 0 And strModule <> strBinary & "_Run" Then
                        dSums(strModule) = CDbl(Nz(dSums(strModule), 0)) + CDbl(Nz(dEntry("durationMs"), 0))
                    End If
                End If
            End If
        End If
    Next varKey

    For Each varKey In dSums.Keys
        If CDbl(dSums(varKey)) > 0 Then ExternalHistory.Add CStr(varKey), CDbl(dSums(varKey))
    Next varKey
    Err.Clear

End Function


'---------------------------------------------------------------------------------------
' Procedure : MergeExternalResult
' Author    : bclothier
' Date      : 9/30/2026
' Purpose   : Merge one binary's run into this run: its results, or one ERRORED entry
'           : with the reason. The counts stay this RUN's -- MergeExternalRun recounts
'           : the whole dictionary, which after a partial run holds earlier results too
'           : -- and entries of the suites this run covered that it no longer reports are
'           : removed, so an old result never stands in for a new one. Every entry that
'           : changed is logged and added to colChanged for the web runner.
'---------------------------------------------------------------------------------------
'
Private Sub MergeExternalResult(ByVal strBinary As String, ByVal strJson As String, _
    ByVal strError As String, ByVal strSuites As String, ByVal colChanged As Collection)

    Dim dBefore As Dictionary
    Dim colMine As Collection
    Dim varKey As Variant
    Dim dTest As Dictionary
    Dim strModule As String
    Dim lngPassed As Long, lngFailed As Long, lngErrored As Long, lngEmpty As Long
    Dim lngSkipped As Long, lngTotalA As Long, lngPassedA As Long, lngFailedA As Long
    Dim colAssertions As Collection

    lngPassed = this.PassedCount: lngFailed = this.FailedCount
    lngErrored = this.ErroredCount: lngEmpty = this.EmptyCount
    lngSkipped = this.SkippedCount: lngTotalA = this.TotalAssertions
    lngPassedA = this.PassedAssertions: lngFailedA = this.FailedAssertions

    Set dBefore = New Dictionary
    For Each varKey In this.Tests.Keys
        dBefore.Add CStr(varKey), ObjPtr(this.Tests(CStr(varKey)))
    Next varKey

    If Len(strError) > 0 Then
        AddExternalRunError strBinary, strError
    Else
        MergeExternalRun strBinary, strJson, modTestExternal.BuiltBinaryPath(CurrentProject.Path, strBinary)
    End If

    this.PassedCount = lngPassed: this.FailedCount = lngFailed
    this.ErroredCount = lngErrored: this.EmptyCount = lngEmpty
    this.SkippedCount = lngSkipped: this.TotalAssertions = lngTotalA
    this.PassedAssertions = lngPassedA: this.FailedAssertions = lngFailedA

    ' What this run produced: new keys, and keys whose record was replaced.
    Set colMine = New Collection
    For Each varKey In this.Tests.Keys
        If Not dBefore.Exists(CStr(varKey)) Then
            colMine.Add CStr(varKey)
        ElseIf dBefore(CStr(varKey)) <> ObjPtr(this.Tests(CStr(varKey))) Then
            colMine.Add CStr(varKey)
        End If
    Next varKey

    RemoveUnreported strBinary, strSuites, colMine

    ' These ran in THIS run, so they join its keys: the durable state saves a test's
    ' result only when its key is among them, and keeps anything else as it was.
    If this.LastRunKeys Is Nothing Then Set this.LastRunKeys = New Collection
    For Each varKey In colMine
        Set dTest = this.Tests(CStr(varKey))
        AccumulateCountsFromTest dTest
        colChanged.Add CStr(varKey)
        this.LastRunKeys.Add CStr(varKey)
        If CStr(Nz(dTest("moduleName"), vbNullString)) <> strModule Then
            strModule = CStr(Nz(dTest("moduleName"), vbNullString))
            Log.Add strModule, True, True, vbNullString, True
        End If
        Select Case CLng(dTest("status"))
            Case etsPassed: LogTestResult CStr(dTest("procName")), "PASS", "green", CLng(Nz(dTest("durationMs"), 0))
            Case etsFailed: LogTestResult CStr(dTest("procName")), "FAIL", "red", CLng(Nz(dTest("durationMs"), 0))
            Case etsErrored: LogTestResult CStr(dTest("procName")), "ERROR", "red", CLng(Nz(dTest("durationMs"), 0))
            Case etsSkipped: LogTestResult CStr(dTest("procName")), "SKIP", "orange", CLng(Nz(dTest("durationMs"), 0))
            Case Else: LogTestResult CStr(dTest("procName")), "EMPTY", "gray", CLng(Nz(dTest("durationMs"), 0))
        End Select
        If CLng(dTest("status")) <> etsPassed Then
            If dTest.Exists("errorMessage") Then Log.Add "    " & CStr(Nz(dTest("errorMessage"), vbNullString)), False
            If CLng(dTest("status")) = etsFailed And dTest.Exists("assertionResults") Then
                Set colAssertions = dTest("assertionResults")
                LogAssertionDetails colAssertions
            End If
        End If
    Next varKey

End Sub


' Removes this binary's entries that the run covered but did not report: a check that
' no longer exists, or every result of a run that failed and was recorded as one
' ERRORED entry. Suites the run did not cover keep their results.
Private Sub RemoveUnreported(ByVal strBinary As String, ByVal strSuites As String, ByVal colMine As Collection)

    Dim dMine As Dictionary
    Dim colStale As Collection
    Dim varKey As Variant
    Dim varSuite As Variant
    Dim strModule As String
    Dim blnCovered As Boolean

    Set dMine = New Dictionary
    For Each varKey In colMine
        dMine(CStr(varKey)) = True
    Next varKey

    Set colStale = New Collection
    For Each varKey In this.Tests.Keys
        If Not dMine.Exists(CStr(varKey)) Then
            If StrComp(Left$(CStr(varKey), Len(strBinary) + 1), strBinary & "_", vbTextCompare) = 0 Then
                strModule = Left$(CStr(varKey), InStr(1, CStr(varKey) & ".", ".") - 1)
                If StrComp(strModule, strBinary & "_Run", vbTextCompare) = 0 Or Len(strSuites) = 0 Then
                    blnCovered = True
                Else
                    blnCovered = False
                    For Each varSuite In Split(strSuites, ",")
                        If StrComp(strModule, strBinary & "_" & Trim$(CStr(varSuite)), vbTextCompare) = 0 Then blnCovered = True
                    Next varSuite
                End If
                If blnCovered Then colStale.Add CStr(varKey)
            End If
        End If
    Next varKey

    For Each varKey In colStale
        RemoveTest CStr(varKey)
    Next varKey

End Sub


' Removes a test record, keeping SuiteMap in step.
Private Sub RemoveTest(ByVal strKey As String)

    Dim strFolder As String
    Dim colKeys As Collection
    Dim lngIdx As Long

    If Not this.Tests.Exists(strKey) Then Exit Sub
    strFolder = CStr(Nz(this.Tests(strKey)("folder"), vbNullString))
    this.Tests.Remove strKey
    If this.SuiteMap.Exists(strFolder) Then
        Set colKeys = this.SuiteMap(strFolder)
        For lngIdx = colKeys.Count To 1 Step -1
            If CStr(colKeys(lngIdx)) = strKey Then colKeys.Remove lngIdx
        Next lngIdx
    End If

End Sub


' Splits a run's keys into VBA tests and the compiled binaries' tests.
Private Sub SplitRunKeys(ByVal colKeys As Collection, ByRef colVba As Collection, ByRef colExternal As Collection)

    Dim varKey As Variant
    Dim varBinary As Variant
    Dim blnExternal As Boolean
    Dim dTest As Dictionary

    Set colVba = New Collection
    Set colExternal = New Collection

    For Each varKey In colKeys
        blnExternal = False
        If this.Tests.Exists(CStr(varKey)) Then
            Set dTest = this.Tests(CStr(varKey))
            If dTest.Exists("sourceType") Then blnExternal = (CStr(Nz(dTest("sourceType"), vbNullString)) = "external")
        End If
        If Not blnExternal Then
            For Each varBinary In Split(modTestExternal.EXTERNAL_BINARIES, ",")
                If StrComp(Left$(CStr(varKey), Len(varBinary) + 1), varBinary & "_", vbTextCompare) = 0 Then blnExternal = True
            Next varBinary
        End If
        If blnExternal Then
            colExternal.Add CStr(varKey)
        Else
            colVba.Add CStr(varKey)
        End If
    Next varKey

End Sub


' Adds dFrom's binaries to dInto. A binary with every suite ("") on either side keeps
' every suite; otherwise the suite lists are combined.
Private Sub MergePlans(ByVal dInto As Dictionary, ByVal dFrom As Dictionary)

    Dim varBinary As Variant
    Dim varSuite As Variant
    Dim strList As String

    For Each varBinary In dFrom.Keys
        If Not dInto.Exists(varBinary) Then
            dInto.Add varBinary, dFrom(varBinary)
        ElseIf Len(CStr(dInto(varBinary))) = 0 Or Len(CStr(dFrom(varBinary))) = 0 Then
            dInto(varBinary) = vbNullString
        Else
            strList = CStr(dInto(varBinary))
            For Each varSuite In Split(CStr(dFrom(varBinary)), ",")
                If InStr(1, "," & strList & ",", "," & varSuite & ",", vbTextCompare) = 0 Then
                    strList = strList & "," & varSuite
                End If
            Next varSuite
            dInto(varBinary) = strList
        End If
    Next varBinary

End Sub


Private Function CollectionToArray(ByVal col As Collection) As Variant
    Dim varOut() As Variant
    Dim lngIdx As Long
    If col.Count = 0 Then
        CollectionToArray = Array()
        Exit Function
    End If
    ReDim varOut(0 To col.Count - 1)
    For lngIdx = 1 To col.Count
        varOut(lngIdx - 1) = col(lngIdx)
    Next lngIdx
    CollectionToArray = varOut
End Function


' One ERRORED test standing for a binary's whole run, so a run that could not report
' is visible as a failure rather than as a binary with no tests.
Private Sub AddExternalRunError(ByVal strBinary As String, ByVal strMessage As String)

    Dim dTest As Dictionary
    Dim colAssertions As Collection
    Dim dA As Dictionary
    Dim colTags As Collection

    Set dA = New Dictionary
    dA.Add "seq", 1&
    dA.Add "passed", False
    dA.Add "context", strMessage
    Set colAssertions = New Collection
    colAssertions.Add dA
    Set colTags = New Collection
    colTags.Add "external"
    colTags.Add LCase$(strBinary)

    Set dTest = New Dictionary
    dTest.Add "moduleName", strBinary & "_Run"
    dTest.Add "procName", "RunAll"
    dTest.Add "folder", "Tests." & strBinary
    dTest.Add "line", 0&
    dTest.Add "sourceType", "external"
    dTest.Add "status", etsErrored
    dTest.Add "durationMs", 0&
    Set dTest("assertionResults") = colAssertions
    Set dTest("tags") = colTags
    dTest.Add "errorMessage", strMessage
    dTest.Add "lastRunAt", Format$(Now, "yyyy-mm-dd hh:nn:ss")
    dTest.Add "fromPriorRun", False

    AddOrReplaceTest strBinary & "_Run.RunAll", dTest

End Sub


' Adds a test record, or replaces the one under the same key, keeping SuiteMap in step.
Private Sub AddOrReplaceTest(ByVal strKey As String, ByVal dTest As Dictionary)

    Dim strFolder As String

    If this.Tests.Exists(strKey) Then
        Set this.Tests(strKey) = dTest
        Exit Sub
    End If

    this.Tests.Add strKey, dTest
    strFolder = CStr(Nz(dTest("folder"), vbNullString))
    If Not this.SuiteMap.Exists(strFolder) Then this.SuiteMap.Add strFolder, New Collection
    this.SuiteMap(strFolder).Add strKey

End Sub


'---------------------------------------------------------------------------------------
' Procedure : GetResultsAsJson
' Author    : Adam Waller
' Date      : 5/7/2026
' Purpose   : Serialize the current test results to a JSON string for persistence.
'           : Optional artifact paths are included for automation callers (CI parses
'           : the returned JSON to locate the JUnit XML, durable state, log, and
'           : ephemeral per-run results files).
'---------------------------------------------------------------------------------------
'
Public Function GetResultsAsJson(Optional ByVal strJUnitPath As String = vbNullString, _
    Optional ByVal strStatePath As String = vbNullString, _
    Optional ByVal strLogPath As String = vbNullString, _
    Optional ByVal strResultsPath As String = vbNullString) As String

    modTestRunnerDiag.DiagBegin "results.json"
    GetResultsAsJson = modJsonEmit.EmitTestResultsJson(this.Tests, RunDurationMs, _
        (this.State = etrsCancelled), _
        RunIsGreen((this.State = etrsCancelled), this.PassedCount, this.FailedCount, _
            this.ErroredCount, this.SkippedCount), _
        this.PassedCount, this.FailedCount, this.ErroredCount, this.EmptyCount, _
        this.TotalAssertions, this.PassedAssertions, this.FailedAssertions, _
        strJUnitPath, strStatePath, strLogPath, strResultsPath, this.SkippedCount)
    modTestRunnerDiag.DiagEnd "results.json", "chars=" & Len(GetResultsAsJson)
    modTestRunnerDiag.DiagSize "results.json", Len(GetResultsAsJson)

End Function


'---------------------------------------------------------------------------------------
' Procedure : RunDurationMs
' Author    : Adam Waller
' Date      : 7/7/2026
' Purpose   : Overflow-safe total run duration in ms. Perf.MicroTimer is seconds since
'           : boot; if RunStartTime is 0 (no run on this instance, or state was reset)
'           : then (MicroTimer - 0) * 1000 overflows Long on a machine with meaningful
'           : uptime. Fall back to the last computed duration in that case.
'---------------------------------------------------------------------------------------
'
Private Function RunDurationMs() As Long

    Dim dblMs As Double

    If this.RunStartTime <= 0 Then
        RunDurationMs = this.LastRunDurationMs
        Exit Function
    End If

    dblMs = (Perf.MicroTimer - this.RunStartTime) * 1000
    If dblMs < 0 Or dblMs > 2147483647# Then
        RunDurationMs = this.LastRunDurationMs
    Else
        RunDurationMs = CLng(dblMs)
    End If

End Function


'---------------------------------------------------------------------------------------
' Procedure : GetTestTreeAsJson
' Author    : Adam Waller
' Date      : 7/7/2026
' Purpose   : Serialize the scanned test tree for the web runner sidebar (module suites).
'---------------------------------------------------------------------------------------
'
Public Function GetTestTreeAsJson() As String

    modTestRunnerDiag.DiagBegin "tree.json"
    GetTestTreeAsJson = modJsonEmit.EmitTestTreeJson(this.Tests)
    modTestRunnerDiag.DiagEnd "tree.json", "chars=" & Len(GetTestTreeAsJson)
    modTestRunnerDiag.DiagSize "tree.json", Len(GetTestTreeAsJson)

End Function


'---------------------------------------------------------------------------------------
' Procedure : SaveResults
' Author    : Adam Waller
' Date      : 5/7/2026
' Purpose   : Write test results to a timestamped JSON file in the logs folder.
'           : Retention follows Options.MaxLogFiles via Log.CleanupOldLogs.
'---------------------------------------------------------------------------------------
'
Public Function SaveResults() As String

    Dim strFolder As String
    Dim strFile As String

    strFolder = Options.GetExportFolder & "logs" & PathSep
    VerifyPath strFolder
    strFile = strFolder & "TestResults_" & _
        Format$(Now, "yyyymmdd\_hhnnss") & "_" & _
        Format$(Timer * 1000 Mod 1000, "000") & ".json"

    modTestRunnerDiag.DiagBegin "save.results"
    WriteFile GetResultsAsJson, strFile
    this.LastResultsPath = strFile
    SaveResults = strFile

    Log.CleanupOldLogs strFolder, "TestResults_*.json", Options.MaxLogFiles
    modTestRunnerDiag.DiagEnd "save.results"

End Function


'---------------------------------------------------------------------------------------
' Procedure : LoadStateTests
' Author    : Adam Waller
' Date      : 7/8/2026
' Purpose   : Reconstruct the Tests dictionary and summary counts from durable state.
'---------------------------------------------------------------------------------------
'
Public Sub LoadStateTests(dStateTests As Dictionary)

    Dim varKey As Variant
    Dim dSrc As Dictionary
    Dim dTest As Dictionary
    Dim strFolder As String
    Dim colSuite As Collection

    Set this.Tests = New Dictionary
    Set this.SuiteMap = New Dictionary
    ResetCounts

    For Each varKey In dStateTests.Keys
        Set dSrc = dStateTests(CStr(varKey))
        Set dTest = DictionaryFromStateEntry(CStr(varKey), dSrc)
        this.Tests.Add CStr(varKey), dTest

        strFolder = CStr(dTest("folder"))
        If Not this.SuiteMap.Exists(strFolder) Then
            Set colSuite = New Collection
            this.SuiteMap.Add strFolder, colSuite
        End If
        this.SuiteMap(strFolder).Add CStr(varKey)

        AccumulateCountsFromTest dTest
    Next varKey

    this.State = etrsComplete

End Sub


'---------------------------------------------------------------------------------------
' Procedure : MergeStateResults
' Author    : Adam Waller
' Date      : 7/27/2026
' Purpose   : Overlay durable test-state.json results onto already-discovered tests
'           : (keyed by Module.Proc) without replacing the scanned tree.
'---------------------------------------------------------------------------------------
'
Public Sub MergeStateResults(dStateTests As Dictionary)

    Dim varKey As Variant
    Dim dSrc As Dictionary
    Dim dTest As Dictionary

    If this.Tests Is Nothing Then Exit Sub
    If dStateTests Is Nothing Then Exit Sub
    If this.Tests.Count = 0 Then Exit Sub

    For Each varKey In dStateTests.Keys
        Set dSrc = dStateTests(CStr(varKey))
        If this.Tests.Exists(CStr(varKey)) Then
            Set dTest = this.Tests(CStr(varKey))
            ApplyStateResultsToTest dTest, dSrc, True
        ElseIf IsExternalStateEntry(dSrc) Then
            ' A binary's test has no VBA source for a scan to find. It stays listed
            ' from its last result until the binary is run again. A VBA test that
            ' the scan did not find really is gone, and is not brought back.
            AddOrReplaceTest CStr(varKey), DictionaryFromStateEntry(CStr(varKey), dSrc)
        End If
    Next varKey

    modTestRunnerDiag.DiagBegin "merge.counts"
    RebuildCountsFromTests
    modTestRunnerDiag.DiagEnd "merge.counts"
    this.State = etrsComplete

End Sub


' ===================== Private helpers =====================


'---------------------------------------------------------------------------------------
' Procedure : ProjectHasFolderAnnotations
' Author    : Adam Waller
' Date      : 5/7/2026
' Purpose   : Quick check whether any module in the project contains @Folder annotations.
'---------------------------------------------------------------------------------------
'
Private Function ProjectHasFolderAnnotations(proj As VBIDE.VBProject) As Boolean

    Dim cmp As VBIDE.VBComponent
    Dim strCode As String

    On Error Resume Next
    For Each cmp In proj.VBComponents
        If cmp.Type = vbext_ct_StdModule Or cmp.Type = vbext_ct_ClassModule Then
            If cmp.CodeModule.CountOfLines > 0 Then
                strCode = UCase$(cmp.CodeModule.Lines(1, IIf(cmp.CodeModule.CountOfLines < 30, cmp.CodeModule.CountOfLines, 30)))
                If InStr(strCode, "'@FOLDER(") > 0 Then
                    ProjectHasFolderAnnotations = True
                    Exit Function
                End If
            End If
        End If
    Next cmp
    On Error GoTo 0

End Function


'---------------------------------------------------------------------------------------
' Procedure : IsTestModule
' Author    : Adam Waller
' Date      : 5/7/2026
' Purpose   : Determine whether a VBComponent is a test module using discovery rules:
'           :   1. Standard modules or standalone class modules (not forms/reports)
'           :   2. @Folder annotation containing "Tests" segment (if project uses folders)
'           :   3. Name containing "Test" (fallback if no @Folder tags in project)
'---------------------------------------------------------------------------------------
'
Private Function IsTestModule(cmp As VBIDE.VBComponent, _
                              blnHasFolderTags As Boolean) As Boolean

    Dim strCode As String
    Dim strFolder As String

    ' Only scan standard modules and standalone class modules
    Select Case cmp.Type
        Case vbext_ct_StdModule, vbext_ct_ClassModule
        Case Else: Exit Function
    End Select

    On Error Resume Next

    If blnHasFolderTags Then
        ' Use @Folder annotation: look for a "Tests" segment
        If cmp.CodeModule.CountOfLines > 0 Then
            strCode = cmp.CodeModule.Lines(1, IIf(cmp.CodeModule.CountOfLines < 30, cmp.CodeModule.CountOfLines, 30))
            strFolder = ExtractFolderAnnotation(strCode)
            If Len(strFolder) > 0 Then
                IsTestModule = FolderContainsTestsSegment(strFolder)
                Exit Function
            End If
        End If
    End If

    ' Fallback: name-based discovery (*Test* in the name)
    If InStr(1, cmp.Name, "Test", vbTextCompare) > 0 Then
        IsTestModule = True
    End If

    On Error GoTo 0

End Function


'---------------------------------------------------------------------------------------
' Procedure : ExtractFolderAnnotation
' Author    : Adam Waller
' Date      : 5/7/2026
' Purpose   : Extract the folder path from an @Folder annotation in module source.
'           : Returns empty string if not found.
'---------------------------------------------------------------------------------------
'
Private Function ExtractFolderAnnotation(strCode As String) As String

    Dim strUpper As String
    Dim lngPos As Long
    Dim lngStart As Long
    Dim lngEnd As Long

    Const TAG As String = "'@FOLDER("

    strUpper = UCase$(strCode)
    lngPos = InStr(1, strUpper, TAG)
    If lngPos = 0 Then Exit Function

    lngStart = InStr(lngPos, strCode, """")
    If lngStart > 0 Then
        lngEnd = InStr(lngStart + 1, strCode, """")
        If lngEnd > lngStart + 1 Then
            ExtractFolderAnnotation = Mid$(strCode, lngStart + 1, lngEnd - lngStart - 1)
        End If
    End If

End Function


'---------------------------------------------------------------------------------------
' Procedure : FolderContainsTestsSegment
' Author    : Adam Waller
' Date      : 5/7/2026
' Purpose   : Check if a folder path (dot-separated) contains "Tests" as a segment.
'---------------------------------------------------------------------------------------
'
Private Function FolderContainsTestsSegment(strFolder As String) As Boolean

    Dim varParts As Variant
    Dim i As Long
    varParts = Split(strFolder, ".")
    For i = LBound(varParts) To UBound(varParts)
        If StrComp(varParts(i), "Tests", vbTextCompare) = 0 Then
            FolderContainsTestsSegment = True
            Exit Function
        End If
    Next i

End Function


'---------------------------------------------------------------------------------------
' Procedure : ExtractTags
' Author    : Adam Waller
' Date      : 5/18/2026
' Purpose   : Parse all '@Tag("...") annotations from a block of text. Returns a
'           : collection of tag name strings (lowercased for case-insensitive matching).
'---------------------------------------------------------------------------------------
'
Private Function ExtractTags(strCode As String) As Collection

    Dim colResult As New Collection
    Dim strUpper As String
    Dim lngPos As Long
    Dim lngQuoteStart As Long
    Dim lngQuoteEnd As Long
    Dim strTag As String

    Const TAG_MARKER As String = "'@TAG("

    strUpper = UCase$(strCode)
    lngPos = 1

    Do
        lngPos = InStr(lngPos, strUpper, TAG_MARKER)
        If lngPos = 0 Then Exit Do

        ' Find the quoted tag name
        lngQuoteStart = InStr(lngPos, strCode, """")
        If lngQuoteStart = 0 Then Exit Do

        lngQuoteEnd = InStr(lngQuoteStart + 1, strCode, """")
        If lngQuoteEnd <= lngQuoteStart Then Exit Do

        strTag = LCase$(Mid$(strCode, lngQuoteStart + 1, lngQuoteEnd - lngQuoteStart - 1))
        If Len(strTag) > 0 Then
            ' Avoid duplicates
            On Error Resume Next
            colResult.Add strTag, strTag
            On Error GoTo 0
        End If

        lngPos = lngQuoteEnd + 1
    Loop

    Set ExtractTags = colResult

End Function


'---------------------------------------------------------------------------------------
' Procedure : ExtractProcedureTags
' Author    : Adam Waller
' Date      : 5/18/2026
' Purpose   : Scan forward from the procedure declaration line to find '@Tag("...")
'           : annotations inside the procedure body. Collects tags from comment and
'           : blank lines at the top of the body; stops at the first executable line.
'---------------------------------------------------------------------------------------
'
Private Function ExtractProcedureTags(varLines As Variant, ByVal lngDeclLine As Long) As Collection

    Dim colResult As New Collection
    Dim lngScan As Long
    Dim strTrimmed As String
    Dim strBlock As String

    strBlock = vbNullString

    ' Walk forward from the line after the declaration
    For lngScan = lngDeclLine + 1 To UBound(varLines)
        strTrimmed = Trim$(varLines(lngScan))

        ' Blank line — continue scanning
        If Len(strTrimmed) = 0 Then
            ' Skip
        ElseIf Left$(strTrimmed, 1) = "'" Then
            ' Comment line — accumulate for tag extraction
            strBlock = strBlock & strTrimmed & vbCrLf
        ElseIf Left$(UCase$(strTrimmed), 10) = "ATTRIBUTE " Then
            ' VBA member attribute line — skip (appears after declaration in .cls files)
        Else
            ' Hit executable code — stop
            Exit For
        End If
    Next lngScan

    If Len(strBlock) > 0 Then
        Set colResult = ExtractTags(strBlock)
    End If

    Set ExtractProcedureTags = colResult

End Function


'---------------------------------------------------------------------------------------
' Procedure : MergeTagCollections
' Author    : Adam Waller
' Date      : 5/18/2026
' Purpose   : Combine two tag collections into one, de-duplicating by key.
'---------------------------------------------------------------------------------------
'
Private Function MergeTagCollections(col1 As Collection, col2 As Collection) As Collection

    Dim colResult As New Collection
    Dim i As Long
    Dim strTag As String

    On Error Resume Next
    If Not col1 Is Nothing Then
        For i = 1 To col1.Count
            strTag = col1(i)
            colResult.Add strTag, strTag
        Next i
    End If
    If Not col2 Is Nothing Then
        For i = 1 To col2.Count
            strTag = col2(i)
            colResult.Add strTag, strTag
        Next i
    End If
    On Error GoTo 0

    Set MergeTagCollections = colResult

End Function


'---------------------------------------------------------------------------------------
' Procedure : SyncFactoryEntries
' Author    : Adam Waller
' Date      : 5/8/2026
' Purpose   : Ensure the TestClassFactory function in modTestAssert has Select Case
'           : entries matching the currently discovered test classes. Only modifies
'           : the CodeModule if the entries are out of date.
'---------------------------------------------------------------------------------------
'
Private Sub SyncFactoryEntries(proj As VBIDE.VBProject)

    Dim cmp As VBIDE.VBComponent
    Dim colClassNames As Collection
    Dim varKey As Variant
    Dim dTest As Dictionary
    Dim strClassName As String
    Dim lngBegin As Long
    Dim lngEnd As Long
    Dim lngLine As Long
    Dim strLine As String
    Dim strExpected As String
    Dim strExisting As String
    Dim i As Long

    ' Collect unique class names from discovered tests
    Set colClassNames = New Collection
    For Each varKey In this.Tests.Keys
        Set dTest = this.Tests(CStr(varKey))
        If dTest("sourceType") = "class" Then
            strClassName = CStr(dTest("moduleName"))
            ' Use dictionary-style uniqueness check via error trapping
            On Error Resume Next
            colClassNames.Add strClassName, strClassName
            On Error GoTo 0
        End If
    Next varKey

    ' No class-based tests — nothing to sync
    If colClassNames.Count = 0 Then Exit Sub

    ' Sort for deterministic output
    Set colClassNames = SortCollectionByValue(colClassNames)

    ' Locate modTestAssert in the project
    On Error Resume Next
    Set cmp = proj.VBComponents("modTestAssert")
    On Error GoTo 0
    If cmp Is Nothing Then Exit Sub

    ' Find the BEGIN/END markers
    lngBegin = 0
    lngEnd = 0
    For lngLine = 1 To cmp.CodeModule.CountOfLines
        strLine = cmp.CodeModule.Lines(lngLine, 1)
        If InStr(1, strLine, "BEGIN TEST CLASS ENTRIES", vbTextCompare) > 0 Then
            lngBegin = lngLine
        ElseIf InStr(1, strLine, "END TEST CLASS ENTRIES", vbTextCompare) > 0 Then
            lngEnd = lngLine
            Exit For
        End If
    Next lngLine

    ' Markers not found — append the full TestClassFactory template
    If lngBegin = 0 Or lngEnd = 0 Then
        AppendFactoryTemplate cmp, colClassNames
        SaveFactoryModule proj, cmp
        Exit Sub
    End If

    ' Build expected content between markers
    strExpected = BuildFactorySelectCase(colClassNames)

    ' Read existing content between markers
    strExisting = vbNullString
    If lngEnd > lngBegin + 1 Then
        strExisting = cmp.CodeModule.Lines(lngBegin + 1, lngEnd - lngBegin - 1)
    End If

    ' Only modify if different
    If StrComp(strExisting, strExpected, vbBinaryCompare) = 0 Then Exit Sub

    ' Replace lines between markers
    If lngEnd > lngBegin + 1 Then
        cmp.CodeModule.DeleteLines lngBegin + 1, lngEnd - lngBegin - 1
    End If
    cmp.CodeModule.InsertLines lngBegin + 1, strExpected
    SaveFactoryModule proj, cmp

End Sub


'---------------------------------------------------------------------------------------
' Procedure : SaveFactoryModule
' Author    : Adam Waller
' Date      : 10/27/2026
' Purpose   : Save modTestAssert after the factory entries change, or Access prompts
'           : the user to save it when the database closes.
'---------------------------------------------------------------------------------------
'
Private Sub SaveFactoryModule(proj As VBIDE.VBProject, cmp As VBIDE.VBComponent)
    Set VBE.ActiveVBProject = proj
    DoCmd.Save acModule, cmp.Name
End Sub


'---------------------------------------------------------------------------------------
' Procedure : BuildFactorySelectCase
' Author    : Adam Waller
' Date      : 5/8/2026
' Purpose   : Generate the Select Case block for TestClassFactory given a collection
'           : of class names.
'---------------------------------------------------------------------------------------
'
Private Function BuildFactorySelectCase(colClassNames As Collection) As String

    Dim strLines As String
    Dim i As Long

    strLines = "    Select Case strClassName" & vbCrLf
    For i = 1 To colClassNames.Count
        strLines = strLines & "        Case """ & colClassNames(i) & """: Set TestClassFactory = New " & colClassNames(i) & vbCrLf
    Next i
    strLines = strLines & "    End Select"

    BuildFactorySelectCase = strLines

End Function


'---------------------------------------------------------------------------------------
' Procedure : AppendFactoryTemplate
' Author    : Adam Waller
' Date      : 5/8/2026
' Purpose   : Append the full TestClassFactory function to modTestAssert when the
'           : BEGIN/END markers are not yet present.
'---------------------------------------------------------------------------------------
'
Private Sub AppendFactoryTemplate(cmp As VBIDE.VBComponent, colClassNames As Collection)

    Dim strTemplate As String

    strTemplate = vbCrLf & vbCrLf & _
        "'---------------------------------------------------------------------------------------" & vbCrLf & _
        "' Procedure : TestClassFactory" & vbCrLf & _
        "' Purpose   : Create a new instance of a test class by name. The Select Case entries" & vbCrLf & _
        "'           : below are auto-generated by the VCS test runner during test discovery." & vbCrLf & _
        "'           : Do not manually edit the lines between the BEGIN/END markers." & vbCrLf & _
        "'---------------------------------------------------------------------------------------" & vbCrLf & _
        "'" & vbCrLf & _
        "Public Function TestClassFactory(ByVal strClassName As String) As Object" & vbCrLf & _
        "'--- BEGIN TEST CLASS ENTRIES (auto-generated by VCS test runner) ---" & vbCrLf & _
        BuildFactorySelectCase(colClassNames) & vbCrLf & _
        "'--- END TEST CLASS ENTRIES ---" & vbCrLf & _
        "End Function"

    cmp.CodeModule.InsertLines cmp.CodeModule.CountOfLines + 1, strTemplate

End Sub


'---------------------------------------------------------------------------------------
' Procedure : ScanModuleForTests
' Author    : Adam Waller
' Date      : 5/7/2026
' Purpose   : Scan a test module for parameterless Public Subs (and Functions for class
'           : modules) and register each one as a test. Populates the Tests dictionary.
'---------------------------------------------------------------------------------------
'
Private Sub ScanModuleForTests(cmp As VBIDE.VBComponent, blnHasFolderTags As Boolean)

    Dim strAllCode As String
    Dim varLines As Variant
    Dim lngLine As Long
    Dim strTrimmed As String
    Dim strProcName As String
    Dim strFolder As String
    Dim strTestKey As String
    Dim dTest As Dictionary
    Dim blnIsClass As Boolean
    Dim blnMatched As Boolean
    Dim colModuleTags As Collection
    Dim colProcTags As Collection
    Dim colCombined As Collection
    Dim strHeader As String

    On Error Resume Next
    If cmp.CodeModule.CountOfLines = 0 Then Exit Sub
    strAllCode = cmp.CodeModule.Lines(1, cmp.CodeModule.CountOfLines)
    On Error GoTo 0
    If Len(strAllCode) = 0 Then Exit Sub

    blnIsClass = (cmp.Type = vbext_ct_ClassModule)

    ' Determine folder annotation for suite grouping
    If blnHasFolderTags Then
        strFolder = ExtractFolderAnnotation(strAllCode)
    End If
    If Len(strFolder) = 0 Then strFolder = cmp.Name

    varLines = Split(strAllCode, vbCrLf)

    ' Extract module-level tags from the header area (~30 lines)
    Dim lngHeaderEnd As Long
    lngHeaderEnd = UBound(varLines)
    If lngHeaderEnd > 29 Then lngHeaderEnd = 29
    strHeader = vbNullString
    For lngLine = LBound(varLines) To lngHeaderEnd
        strHeader = strHeader & varLines(lngLine) & vbCrLf
    Next lngLine
    Set colModuleTags = ExtractTags(strHeader)

    ' Count TestAssert calls to determine if this is a test module and how many assertions it contains
    Dim lngAssertCount As Long
    For lngLine = LBound(varLines) To UBound(varLines)
        If Left$(UCase$(Trim$(varLines(lngLine))), 11) = "TESTASSERT " Then
            lngAssertCount = lngAssertCount + 1
        End If
    Next lngLine
    If lngAssertCount = 0 Then Exit Sub
    this.ScannedAssertionCount = this.ScannedAssertionCount + lngAssertCount

    For lngLine = LBound(varLines) To UBound(varLines)
        strTrimmed = Trim$(varLines(lngLine))

        ' For class modules, match both Sub and Function
        If blnIsClass Then
            blnMatched = IsParameterlessMethod(strTrimmed, strProcName)
        Else
            blnMatched = IsParameterlessSub(strTrimmed, strProcName)
        End If

        If blnMatched Then
            ' Skip class lifecycle methods
            If blnIsClass And Left$(LCase$(strProcName), 6) = "class_" Then GoTo NextLine

            strTestKey = cmp.Name & "." & strProcName

            ' Collect procedure-level tags from the preceding comment block
            Set colProcTags = ExtractProcedureTags(varLines, lngLine)

            ' Combine module-level and procedure-level tags
            Set colCombined = MergeTagCollections(colModuleTags, colProcTags)

            Set dTest = New Dictionary
            dTest.Add "moduleName", cmp.Name
            dTest.Add "procName", strProcName
            dTest.Add "line", CLng(lngLine + 1)
            dTest.Add "folder", strFolder
            dTest.Add "sourceType", IIf(blnIsClass, "class", "module")
            dTest.Add "status", CLng(etsPending)
            dTest.Add "durationMs", CLng(0)
            Set dTest("tags") = colCombined
            Set dTest("assertionResults") = New Collection

            this.Tests.Add strTestKey, dTest

            ' Add to suite map
            If Not this.SuiteMap.Exists(strFolder) Then
                this.SuiteMap.Add strFolder, New Collection
            End If
            this.SuiteMap(strFolder).Add strTestKey
        End If

NextLine:
    Next lngLine

End Sub


'---------------------------------------------------------------------------------------
' Procedure : IsParameterlessSub
' Author    : Adam Waller
' Date      : 5/7/2026
' Purpose   : Check if a line declares a parameterless Public Sub. Returns the sub name
'           : via the ByRef parameter if matched.
'---------------------------------------------------------------------------------------
'
Private Function IsParameterlessSub(strTrimmed As String, ByRef strName As String) As Boolean

    Dim strUpper As String
    Dim lngSubPos As Long
    Dim lngParenOpen As Long
    Dim lngParenClose As Long
    Dim strBetween As String

    strUpper = UCase$(strTrimmed)

    ' Match "Public Sub X()" or "Sub X()" (Public is default)
    If Left$(strUpper, 11) = "PUBLIC SUB " Then
        lngSubPos = 12
    ElseIf Left$(strUpper, 4) = "SUB " Then
        ' Exclude "Private Sub"
        If Left$(strUpper, 12) = "PRIVATE SUB " Then Exit Function
        lngSubPos = 5
    Else
        Exit Function
    End If

    ' Extract name (everything up to the opening paren)
    lngParenOpen = InStr(lngSubPos, strTrimmed, "(")
    If lngParenOpen = 0 Then Exit Function

    strName = Trim$(Mid$(strTrimmed, lngSubPos, lngParenOpen - lngSubPos))
    If Len(strName) = 0 Then Exit Function

    ' Check for empty parameter list
    lngParenClose = InStr(lngParenOpen + 1, strTrimmed, ")")
    If lngParenClose = 0 Then Exit Function

    strBetween = Trim$(Mid$(strTrimmed, lngParenOpen + 1, lngParenClose - lngParenOpen - 1))
    IsParameterlessSub = (Len(strBetween) = 0)

End Function


'---------------------------------------------------------------------------------------
' Procedure : IsParameterlessMethod
' Author    : Adam Waller
' Date      : 5/8/2026
' Purpose   : Check if a line declares a parameterless Public Sub or Public Function.
'           : Returns the method name via the ByRef parameter if matched. Used for
'           : class-based test discovery where both Subs and Functions are valid tests.
'---------------------------------------------------------------------------------------
'
Private Function IsParameterlessMethod(strTrimmed As String, ByRef strName As String) As Boolean

    Dim strUpper As String
    Dim lngPos As Long
    Dim lngParenOpen As Long
    Dim lngParenClose As Long
    Dim strBetween As String

    strUpper = UCase$(strTrimmed)

    ' Match Public Sub/Function or bare Sub/Function (implicit Public)
    If Left$(strUpper, 11) = "PUBLIC SUB " Then
        lngPos = 12
    ElseIf Left$(strUpper, 16) = "PUBLIC FUNCTION " Then
        lngPos = 17
    ElseIf Left$(strUpper, 4) = "SUB " Then
        If Left$(strUpper, 12) = "PRIVATE SUB " Then Exit Function
        lngPos = 5
    ElseIf Left$(strUpper, 9) = "FUNCTION " Then
        If Left$(strUpper, 17) = "PRIVATE FUNCTION " Then Exit Function
        lngPos = 10
    Else
        Exit Function
    End If

    lngParenOpen = InStr(lngPos, strTrimmed, "(")
    If lngParenOpen = 0 Then Exit Function

    strName = Trim$(Mid$(strTrimmed, lngPos, lngParenOpen - lngPos))
    If Len(strName) = 0 Then Exit Function

    lngParenClose = InStr(lngParenOpen + 1, strTrimmed, ")")
    If lngParenClose = 0 Then Exit Function

    strBetween = Trim$(Mid$(strTrimmed, lngParenOpen + 1, lngParenClose - lngParenOpen - 1))
    IsParameterlessMethod = (Len(strBetween) = 0)

End Function


'---------------------------------------------------------------------------------------
' Procedure : FindTestAssertCall
' Author    : Adam Waller
' Date      : 5/7/2026
' Purpose   : Find "TestAssert " at the start of a statement (case-insensitive).
'           : Returns the position of the character after "TestAssert " (the expression
'           : start), or 0 if not found.
'---------------------------------------------------------------------------------------
' Procedure : BuildRunCmd
' Author    : Adam Waller
' Date      : 5/7/2026
' Purpose   : Build a project-qualified Application.Run command for a procedure in
'           : CurrentVBProject. Follows the RunSubInCurrentProject pattern from
'           : modDatabase.bas.
'---------------------------------------------------------------------------------------
'
Private Function BuildRunCmd(strProcName As String) As String

    If CurrentVBProject.Name = PROJECT_NAME Then
        With CurrentProject
            BuildRunCmd = .Path & PathSep & FSO.GetBaseName(.Name) & "." & strProcName
        End With
    Else
        BuildRunCmd = "[" & CurrentVBProject.Name & "]." & strProcName
    End If

End Function


'---------------------------------------------------------------------------------------
' Procedure : InvokeOptionalGlobalHook
' Author    : Adam Waller
' Date      : 6/2/2026
' Purpose   : Invoke an optional parameterless public hook in the target database via
'           : Application.Run. Silent when the procedure does not exist. Logs hook
'           : failures via Log.Add (never Log.Error) so they do not affect test counts.
'---------------------------------------------------------------------------------------
'
Private Sub InvokeOptionalGlobalHook(strProcName As String)

    Dim lngErrNum As Long
    Dim strErrDesc As String

    On Error Resume Next
    Set VBE.ActiveVBProject = CurrentVBProject
    On Error GoTo 0

    If Not GlobalProcExists(strProcName) Then Exit Sub

    On Error Resume Next
    Application.Run BuildRunCmd(strProcName)
    lngErrNum = Err.Number
    strErrDesc = Err.Description
    Err.Clear
    On Error GoTo 0

    If lngErrNum <> 0 Then
        Log.Add T("Global hook {0} error {1}: {2}", _
            var0:=strProcName, var1:=lngErrNum, var2:=strErrDesc), False, , "orange"
    End If

End Sub


'---------------------------------------------------------------------------------------
' Procedure : AttachLoggedErrors
' Author    : Adam Waller
' Date      : 5/29/2026
' Purpose   : Copy Log.Error journal entries from a test run into the test dictionary
'           : for TestResults JSON export (loggedErrors + errorMessage).
'---------------------------------------------------------------------------------------
'
Private Sub AttachLoggedErrors(dTest As Dictionary, lngJournalAtStart As Long)

    Dim colNew As Collection
    Dim colStored As Collection
    Dim dErr As Dictionary
    Dim varItem As Variant
    Dim strFirst As String

    If Log.ErrorJournalCount <= lngJournalAtStart Then Exit Sub

    Set colNew = Log.GetErrorJournalSince(lngJournalAtStart)
    Set colStored = New Collection
    For Each varItem In colNew
        Set dErr = varItem
        colStored.Add dErr
        If Len(strFirst) = 0 Then strFirst = CStr(dErr("message"))
    Next varItem

    Set dTest("loggedErrors") = colStored
    If colNew.Count > 1 Then
        dTest("errorMessage") = strFirst & T(" (+{0} more logged error(s))", var0:=colNew.Count - 1)
    Else
        dTest("errorMessage") = strFirst
    End If

End Sub


'---------------------------------------------------------------------------------------
' Procedure : AnyAssertionFailed
' Author    : Adam Waller
' Date      : 5/7/2026
' Purpose   : Check if any assertion in a results collection failed.
'---------------------------------------------------------------------------------------
'
Private Function AnyAssertionFailed(colResults As Collection) As Boolean

    Dim dResult As Dictionary
    Dim i As Long
    For i = 1 To colResults.Count
        Set dResult = colResults(i)
        If Not CBool(dResult("passed")) Then
            AnyAssertionFailed = True
            Exit Function
        End If
    Next i

End Function


'---------------------------------------------------------------------------------------
' Procedure : StatusToString
' Author    : Adam Waller
' Date      : 5/7/2026
' Purpose   : Convert a numeric test status to a display string.
'---------------------------------------------------------------------------------------
'
Private Function StatusToString(lngStatus As Long) As String
    StatusToString = modTestState.TestStatusName(lngStatus)
End Function


Private Function StringToStatus(ByVal strStatus As String) As eTestStatus
    StringToStatus = modTestState.TestStatusFromName(strStatus)
End Function


' True for a state entry that came from one of the add-in's compiled binaries.
Private Function IsExternalStateEntry(ByVal dSrc As Dictionary) As Boolean
    If dSrc.Exists("sourceType") Then
        IsExternalStateEntry = (CStr(Nz(dSrc("sourceType"), vbNullString)) = "external")
    End If
End Function


Private Function DictionaryFromStateEntry(ByVal strKey As String, ByVal dSrc As Dictionary) As Dictionary

    Dim dTest As Dictionary
    Dim colTags As Collection
    Dim colTagsOut As Collection
    Dim i As Long

    Set dTest = New Dictionary
    dTest.Add "moduleName", CStr(dSrc("moduleName"))
    dTest.Add "procName", CStr(dSrc("procName"))
    dTest.Add "folder", CStr(dSrc("folder"))
    dTest.Add "line", CLng(Nz(dSrc("line"), 0))
    dTest.Add "sourceType", CStr(Nz(dSrc("sourceType"), "module"))
    dTest.Add "status", etsPending
    dTest.Add "durationMs", CLng(0)
    Set dTest("assertionResults") = New Collection

    Set colTagsOut = New Collection
    If dSrc.Exists("tags") Then
        If TypeName(dSrc("tags")) = "Collection" Then
            Set colTags = dSrc("tags")
            For i = 1 To colTags.Count
                colTagsOut.Add CStr(colTags(i))
            Next i
        End If
    End If
    Set dTest("tags") = colTagsOut

    ApplyStateResultsToTest dTest, dSrc, True

    Set DictionaryFromStateEntry = dTest

End Function


'---------------------------------------------------------------------------------------
' Procedure : ApplyStateResultsToTest
' Author    : Adam Waller
' Date      : 7/27/2026
' Purpose   : Copy result fields from a durable-state entry onto a test dictionary.
'---------------------------------------------------------------------------------------
'
Private Sub ApplyStateResultsToTest(ByVal dTest As Dictionary, ByVal dSrc As Dictionary, ByVal blnMarkPrior As Boolean)

    Dim lngStatus As eTestStatus

    lngStatus = StringToStatus(CStr(Nz(dSrc("status"), "PENDING")))
    dTest("status") = CLng(lngStatus)
    dTest("durationMs") = CLng(Nz(dSrc("durationMs"), 0))

    If dSrc.Exists("errorMessage") Then
        If Len(CStr(dSrc("errorMessage"))) > 0 Then
            If dTest.Exists("errorMessage") Then
                dTest("errorMessage") = CStr(dSrc("errorMessage"))
            Else
                dTest.Add "errorMessage", CStr(dSrc("errorMessage"))
            End If
        ElseIf dTest.Exists("errorMessage") Then
            dTest.Remove "errorMessage"
        End If
    ElseIf dTest.Exists("errorMessage") Then
        dTest.Remove "errorMessage"
    End If

    Set dTest("assertionResults") = StateAssertions(dSrc)
    ApplyLoggedErrorsFromState dTest, dSrc

    If dSrc.Exists("lastRunAt") Then
        If Len(CStr(dSrc("lastRunAt"))) > 0 Then
            If dTest.Exists("lastRunAt") Then
                dTest("lastRunAt") = CStr(dSrc("lastRunAt"))
            Else
                dTest.Add "lastRunAt", CStr(dSrc("lastRunAt"))
            End If
        ElseIf dTest.Exists("lastRunAt") Then
            dTest.Remove "lastRunAt"
        End If
    ElseIf dTest.Exists("lastRunAt") Then
        dTest.Remove "lastRunAt"
    End If

    If blnMarkPrior And lngStatus <> etsPending Then
        If dTest.Exists("fromPriorRun") Then
            dTest("fromPriorRun") = True
        Else
            dTest.Add "fromPriorRun", True
        End If
    ElseIf dTest.Exists("fromPriorRun") Then
        dTest("fromPriorRun") = False
    End If

End Sub


' Hands back the parsed state's own assertion collection rather than a deep copy.
'
' Assertion records are write-once: every producer replaces the whole collection (see the
' `Set dTest("assertionResults") = ...` sites) and no code mutates a record in place, so
' sharing them with the durable-state cache is safe. Copying them is not cheap -- creating
' a Scripting.Dictionary costs ~0.4 ms in a live Access session, so cloning ~2K assertion
' records cost ~0.9 s of the runner's open path all by itself.
Private Function StateAssertions(ByVal dSrc As Dictionary) As Collection

    If dSrc.Exists("assertions") Then
        If TypeName(dSrc("assertions")) = "Collection" Then
            Set StateAssertions = dSrc("assertions")
            Exit Function
        End If
    End If

    Set StateAssertions = New Collection

End Function


Private Sub ApplyLoggedErrorsFromState(ByVal dTest As Dictionary, ByVal dSrc As Dictionary)

    Dim colLoggedOut As Collection
    Dim colLogged As Collection
    Dim dErr As Dictionary
    Dim dErrOut As Dictionary
    Dim i As Long

    If dTest.Exists("loggedErrors") Then dTest.Remove "loggedErrors"

    If Not dSrc.Exists("loggedErrors") Then Exit Sub
    If TypeName(dSrc("loggedErrors")) <> "Collection" Then Exit Sub

    Set colLoggedOut = New Collection
    Set colLogged = dSrc("loggedErrors")
    For i = 1 To colLogged.Count
        Set dErr = colLogged(i)
        Set dErrOut = New Dictionary
        dErrOut.Add "level", dErr("level")
        dErrOut.Add "message", dErr("message")
        If dErr.Exists("source") Then dErrOut.Add "source", CStr(dErr("source"))
        If dErr.Exists("errNumber") Then dErrOut.Add "errNumber", CLng(dErr("errNumber"))
        If dErr.Exists("errDescription") Then
            dErrOut.Add "errDescription", CStr(dErr("errDescription"))
        End If
        colLoggedOut.Add dErrOut
    Next i
    Set dTest("loggedErrors") = colLoggedOut

End Sub


Private Sub AccumulateCountsFromTest(ByVal dTest As Dictionary)

    Dim colAssertions As Collection
    Dim dA As Dictionary
    Dim i As Long

    Select Case CLng(dTest("status"))
        Case etsPassed
            this.PassedCount = this.PassedCount + 1
        Case etsFailed
            this.FailedCount = this.FailedCount + 1
        Case etsErrored
            this.ErroredCount = this.ErroredCount + 1
        Case etsEmpty
            this.EmptyCount = this.EmptyCount + 1
        Case etsSkipped
            this.SkippedCount = this.SkippedCount + 1
        Case Else
            Exit Sub
    End Select

    If dTest.Exists("assertionResults") Then
        Set colAssertions = dTest("assertionResults")
        For i = 1 To colAssertions.Count
            Set dA = colAssertions(i)
            this.TotalAssertions = this.TotalAssertions + 1
            If CBool(Nz(dA("passed"), False)) Then
                this.PassedAssertions = this.PassedAssertions + 1
            Else
                this.FailedAssertions = this.FailedAssertions + 1
            End If
        Next i
    End If

End Sub


'---------------------------------------------------------------------------------------
' Procedure : McpNoteTest
' Author    : Adam Waller
' Date      : 8/28/2026
' Purpose   : Compact MCP/CLI stream. Fast passes accumulate as dots and POST
'           : on a 200ms timer so a burst of cheap tests is one callback.
'           : A named line (pass >= 1s, FAIL/ERROR/EMPTY) takes any pending
'           : dots in the same POST.
'---------------------------------------------------------------------------------------
'
Private Sub McpNoteTest(ByVal strTestKey As String, ByVal dTest As Dictionary)

    Dim lngStatus As Long
    Dim lngMs As Long
    Dim strTag As String
    Dim strLine As String
    Dim colResults As Collection
    Dim dResult As Dictionary
    Dim i As Long

    lngStatus = CLng(dTest("status"))
    If dTest.Exists("durationMs") Then lngMs = CLng(dTest("durationMs")) Else lngMs = 0

    If lngStatus = etsPassed And lngMs < MCP_SLOW_MS Then
        this.McpDots = this.McpDots & "."
        If (Perf.MicroTimer - this.LastMcpDotFlush) >= MCP_DOT_FLUSH_SEC Then FlushMcpDots
        Exit Sub
    End If

    strTag = McpStatusTag(lngStatus)
    strLine = strTag & "  " & strTestKey
    If lngMs > 0 Then strLine = strLine & "  " & FormatDuration(lngMs)
    McpLogLine strLine

    If lngStatus = etsErrored Or lngStatus = etsSkipped Then
        If dTest.Exists("errorMessage") Then
            If Len(CStr(dTest("errorMessage"))) > 0 Then
                McpLogLine "    " & CStr(dTest("errorMessage"))
            End If
        End If
    ElseIf lngStatus = etsFailed Then
        If dTest.Exists("assertionResults") Then
            If IsObject(dTest("assertionResults")) Then
                Set colResults = dTest("assertionResults")
                For i = 1 To colResults.Count
                    Set dResult = colResults(i)
                    If Not CBool(dResult("passed")) Then
                        strLine = "    #" & dResult("seq") & " FAIL"
                        If Len(Nz(dResult("context"), vbNullString)) > 0 Then
                            strLine = strLine & ": " & CStr(dResult("context"))
                        End If
                        McpLogLine strLine
                    End If
                Next i
            End If
        End If
    End If

End Sub


'---------------------------------------------------------------------------------------
' Procedure : FlushMcpDots
' Author    : Adam Waller
' Date      : 8/28/2026
' Purpose   : POST accumulated pass-dots as one log callback for the CLI to print.
'---------------------------------------------------------------------------------------
'
Private Sub FlushMcpDots()
    If Len(this.McpDots) = 0 Then Exit Sub
    McpLogLine this.McpDots
    this.McpDots = vbNullString
    this.LastMcpDotFlush = Perf.MicroTimer
End Sub


'---------------------------------------------------------------------------------------
' Procedure : McpLogLine
' Author    : Adam Waller
' Date      : 8/28/2026
' Purpose   : POST a named compact-stream line. Pending timer-batched dots ride
'           : in the same callback so a slow/FAIL line is not a second HTTP POST.
'---------------------------------------------------------------------------------------
'
Private Sub McpLogLine(ByVal strLine As String)
    Dim strPayload As String
    If Len(this.McpDots) > 0 Then
        strPayload = this.McpDots & vbLf & strLine
        this.McpDots = vbNullString
        this.LastMcpDotFlush = Perf.MicroTimer
    Else
        strPayload = strLine
    End If
    If MCP.IsActive Then MCP.PostCallback "log", -1, -1, strPayload
End Sub


'---------------------------------------------------------------------------------------
' Procedure : McpStatusTag
' Author    : Adam Waller
' Date      : 8/28/2026
' Purpose   : Short status word for the compact MCP stream.
'---------------------------------------------------------------------------------------
'
Private Function McpStatusTag(ByVal lngStatus As Long) As String
    Select Case lngStatus
        Case etsPassed:  McpStatusTag = "PASS"
        Case etsFailed:  McpStatusTag = "FAIL"
        Case etsErrored: McpStatusTag = "ERROR"
        Case etsEmpty:   McpStatusTag = "EMPTY"
        Case etsSkipped: McpStatusTag = "SKIP"
        Case Else:       McpStatusTag = "PEND"
    End Select
End Function


'---------------------------------------------------------------------------------------
' Procedure : LogTestResult
' Author    : Adam Waller
' Date      : 5/8/2026
' Purpose   : Log a single test result line with the status left-justified at a
'           : fixed column position so all result labels start at the same place,
'           : followed by the test duration.
'---------------------------------------------------------------------------------------
'
Private Sub LogTestResult(strProcName As String, strStatus As String, strColor As String, _
    Optional lngDurationMs As Long = -1)
    Const STATUS_COL As Long = 46
    Dim strLine As String
    Dim lngPad As Long
    strLine = "  " & strProcName
    lngPad = STATUS_COL - Len(strLine)
    If lngPad < 2 Then lngPad = 2
    Log.Add strLine & Space$(lngPad), True, False
    If lngDurationMs >= 0 Then
        Log.Add strStatus & "  " & FormatDuration(lngDurationMs), True, True, strColor
    Else
        Log.Add strStatus, True, True, strColor
    End If
End Sub


'---------------------------------------------------------------------------------------
' Procedure : LogRunSummary
' Author    : Adam Waller
' Date      : 5/8/2026
' Purpose   : Print an end-of-run summary with each result category on its own line,
'           : non-zero counts bold in the appropriate color.
'---------------------------------------------------------------------------------------
'
Private Sub LogRunSummary()

    Const SPACER_LEN As Long = 61

    Dim lngTotal As Long
    Dim dblElapsed As Double

    lngTotal = this.PassedCount + this.FailedCount + this.ErroredCount + this.EmptyCount + _
        this.SkippedCount
    dblElapsed = Round((Perf.MicroTimer - this.RunStartTime), 3)

    With Log
        .Spacer True, SPACER_LEN
        .Add "Test summary", True, , "blue", True
        .Add "  Subs:         " & lngTotal
        .Add "  Assertions:   " & this.TotalAssertions
        LogSummaryLine "    Passed:     ", CStr(this.PassedAssertions), _
            IIf(this.PassedAssertions > 0, "green", vbNullString)
        LogSummaryLine "    Failed:     ", CStr(this.FailedAssertions), _
            IIf(this.FailedAssertions > 0, "red", vbNullString)
        LogSummaryLine "  Errored:      ", CStr(this.ErroredCount), _
            IIf(this.ErroredCount > 0, "red", vbNullString)
        LogSummaryLine "  Empty:        ", CStr(this.EmptyCount), _
            IIf(this.EmptyCount > 0, "gray", vbNullString)
        LogSummaryLine "  Skipped:      ", CStr(this.SkippedCount), _
            IIf(this.SkippedCount > 0, "orange", vbNullString)
        .Add "  Elapsed:      " & FormatDuration(CLng(dblElapsed * 1000))
        .Spacer True, SPACER_LEN
    End With

    Log.SuppressMCPEcho = True
    LogTestTimingTable SPACER_LEN
    Log.SuppressMCPEcho = False

End Sub


'---------------------------------------------------------------------------------------
' Procedure : LogSummaryLine
' Author    : Adam Waller
' Date      : 5/8/2026
' Purpose   : Print a summary label + value, with the value bold and colored when
'           : a color is specified (non-zero count).
'---------------------------------------------------------------------------------------
'
Private Sub LogSummaryLine(ByVal strLabel As String, ByVal strValue As String, ByVal strColor As String)
    If Len(strColor) > 0 Then
        Log.Add strLabel, True, False
        Log.Add strValue, True, True, strColor, True
    Else
        Log.Add strLabel & strValue
    End If
End Sub


'---------------------------------------------------------------------------------------
' Procedure : LogTestTimingTable
' Author    : Adam Waller
' Date      : 5/11/2026
' Purpose   : Print a slowest-first table of per-test durations after the summary.
'           : Only shown when 2+ tests were run.
'---------------------------------------------------------------------------------------
'
Private Sub LogTestTimingTable(ByVal lngSpacerLen As Long)

    Dim lngCount As Long
    Dim lngExecuted As Long
    Dim varKey As Variant
    Dim dTest As Dictionary
    Dim i As Long
    Dim lngMaxName As Long
    Dim strProcName As String
    Dim strDur As String
    Dim lngPad As Long
    Dim varParts As Variant

    If this.Tests Is Nothing Then Exit Sub

    ' Count only tests that actually ran (skip pending/unexecuted). Guard against
    ' non-object entries (a defensive backstop should this.Tests ever hold a stray
    ' Empty value from an auto-vivified key).
    For Each varKey In this.Tests.Keys
        If IsObject(this.Tests(CStr(varKey))) Then
            Set dTest = this.Tests(CStr(varKey))
            If CLng(dTest("status")) <> etsPending Then lngExecuted = lngExecuted + 1
        End If
    Next varKey
    If lngExecuted < 2 Then Exit Sub

    ' Build sortable records: "00000000|procName|STATUS"
    ' Same pattern as clsPerformance.SortItemsByTime -- fixed-width key
    ' on the left so QuickSort produces ascending order, then walk
    ' backwards for descending (slowest first).
    Dim varRecords() As Variant
    ReDim varRecords(0 To lngExecuted - 1)

    i = 0
    For Each varKey In this.Tests.Keys
        If Not IsObject(this.Tests(CStr(varKey))) Then GoTo NextTimingEntry
        Set dTest = this.Tests(CStr(varKey))
        If CLng(dTest("status")) = etsPending Then GoTo NextTimingEntry
        strProcName = CStr(dTest("procName"))
        varRecords(i) = Format$(CLng(dTest("durationMs")), "00000000") & "|" & _
            strProcName & "|" & StatusToString(CLng(dTest("status")))
        If Len(strProcName) > lngMaxName Then lngMaxName = Len(strProcName)
        i = i + 1
NextTimingEntry:
    Next varKey

    QuickSort varRecords

    Const DUR_COL As Long = 10

    With Log
        .Add T("Test timing (slowest first)"), False
        For i = lngExecuted - 1 To 0 Step -1
            varParts = Split(CStr(varRecords(i)), "|")
            strProcName = CStr(varParts(1))
            strDur = FormatDuration(CLng(varParts(0)))
            lngPad = (lngMaxName + 2) - Len(strProcName)
            If lngPad < 2 Then lngPad = 2
            .Add "  " & strProcName & Space$(lngPad) & _
                Space$(DUR_COL - Len(strDur)) & strDur & "  " & CStr(varParts(2)), False
        Next i
        .Spacer False, lngSpacerLen
    End With

End Sub


'---------------------------------------------------------------------------------------
' Procedure : LogAssertionDetails
' Author    : Adam Waller
' Date      : 5/8/2026
' Purpose   : Log per-assertion detail lines to the console with color coding.
'---------------------------------------------------------------------------------------
'
Private Sub LogAssertionDetails(colResults As Collection)
    Dim dResult As Dictionary
    Dim i As Long
    Dim strTag As String
    Dim strColor As String
    For i = 1 To colResults.Count
        Set dResult = colResults(i)
        If CBool(dResult("passed")) Then
            strTag = "PASS"
            strColor = "green"
        Else
            strTag = "FAIL"
            strColor = "red"
        End If
        Log.Add "    #" & dResult("seq") & " ", True, False, "gray"
        Log.Add strTag, True, IIf(Len(dResult("context")) = 0, True, False), strColor
        If Len(dResult("context")) > 0 Then
            Log.Add ": " & dResult("context"), True, True, "gray"
        End If
    Next i
End Sub


'---------------------------------------------------------------------------------------
' Procedure : FormatDuration
' Author    : Adam Waller
' Date      : 5/11/2026
' Purpose   : Convert milliseconds to a compact human-readable string.
'           :   < 1000  -> "25ms"
'           :   < 60000 -> "12.5s"
'           :   else    -> "2.1m"
'---------------------------------------------------------------------------------------
'
Private Function FormatDuration(ByVal lngMs As Long) As String
    If lngMs < 1000 Then
        FormatDuration = lngMs & "ms"
    ElseIf lngMs < 60000 Then
        FormatDuration = Format$(lngMs / 1000, "0.00") & "s"
    Else
        FormatDuration = Format$(lngMs / 60000, "0.0") & "m"
    End If
End Function


'---------------------------------------------------------------------------------------
' Procedure : ResetCounts
' Author    : Adam Waller
' Date      : 5/7/2026
' Purpose   : Reset run summary counters.
'---------------------------------------------------------------------------------------
'
Private Sub ResetCounts()
    this.PassedCount = 0
    this.FailedCount = 0
    this.ErroredCount = 0
    this.EmptyCount = 0
    this.SkippedCount = 0
    this.TotalAssertions = 0
    this.PassedAssertions = 0
    this.FailedAssertions = 0
End Sub


'---------------------------------------------------------------------------------------
' Procedure : ScanDiscover
' Author    : Adam Waller
' Date      : 7/8/2026
' Purpose   : Discover test modules and procedures into fresh Tests/SuiteMap dictionaries.
'           : Caller sets etrsScanning and final state.
'---------------------------------------------------------------------------------------
'
Private Sub ScanDiscover()

    Dim cmp As VBIDE.VBComponent
    Dim proj As VBIDE.VBProject
    Dim blnHasFolderTags As Boolean
    Dim dModules As Dictionary
    Dim varKey As Variant

    Dim curMod As Currency
    Dim dblMod As Double
    Dim lngModCount As Long

    Set this.Tests = New Dictionary
    Set this.SuiteMap = New Dictionary
    this.ScannedAssertionCount = 0
    ResetCounts

    Set proj = CurrentVBProject

    modTestRunnerDiag.DiagBegin "scan.discover"
    modTestRunnerDiag.DiagBegin "scan.folder_tags"
    blnHasFolderTags = ProjectHasFolderAnnotations(proj)
    modTestRunnerDiag.DiagEnd "scan.folder_tags"

    modTestRunnerDiag.DiagBegin "scan.enum_modules"
    Set dModules = New Dictionary
    For Each cmp In proj.VBComponents
        If IsTestModule(cmp, blnHasFolderTags) Then
            dModules.Add cmp.Name, cmp
        End If
    Next cmp
    modTestRunnerDiag.DiagEnd "scan.enum_modules", "modules=" & dModules.Count

    modTestRunnerDiag.DiagBegin "scan.modules"
    For Each varKey In dModules.Keys
        curMod = Perf.MicroTimer
        ScanModuleForTests dModules(varKey), blnHasFolderTags
        dblMod = (Perf.MicroTimer - curMod) * 1000
        lngModCount = lngModCount + 1
        If dblMod >= 50 Then
            modTestRunnerDiag.Diag "scan.module.slow", CStr(varKey) & " ms=" & Format$(dblMod, "0.0")
        End If
    Next varKey
    modTestRunnerDiag.DiagEnd "scan.modules", "n=" & lngModCount

    modTestRunnerDiag.DiagBegin "scan.factory"
    SyncFactoryEntries proj
    modTestRunnerDiag.DiagEnd "scan.factory"
    modTestRunnerDiag.DiagEnd "scan.discover", "tests=" & this.Tests.Count

End Sub


'---------------------------------------------------------------------------------------
' Procedure : SnapshotTestsByModuleProc
' Author    : Adam Waller
' Date      : 7/8/2026
' Purpose   : Snapshot the current Tests dictionary keyed by Module.Proc for merge-scan.
'---------------------------------------------------------------------------------------
'
Private Function SnapshotTestsByModuleProc() As Dictionary

    Dim dPrior As Dictionary
    Dim varKey As Variant
    Dim dTest As Dictionary
    Dim strMatchKey As String

    Set dPrior = New Dictionary
    If this.Tests Is Nothing Then
        Set SnapshotTestsByModuleProc = dPrior
        Exit Function
    End If

    For Each varKey In this.Tests.Keys
        Set dTest = this.Tests(CStr(varKey))
        strMatchKey = CStr(dTest("moduleName")) & "." & CStr(dTest("procName"))
        If Not dPrior.Exists(strMatchKey) Then
            Set dPrior(strMatchKey) = dTest
        End If
    Next varKey

    Set SnapshotTestsByModuleProc = dPrior

End Function


'---------------------------------------------------------------------------------------
' Procedure : MergePriorResultsIntoDiscovered
' Author    : Adam Waller
' Date      : 7/8/2026
' Purpose   : Copy prior pass/fail state onto freshly discovered tests when Module.Proc
'           : still matches.
'---------------------------------------------------------------------------------------
'
Private Sub MergePriorResultsIntoDiscovered(ByVal dPrior As Dictionary)

    Dim varKey As Variant
    Dim dNew As Dictionary
    Dim dOld As Dictionary
    Dim strMatchKey As String

    If dPrior Is Nothing Then Exit Sub
    If dPrior.Count = 0 Then Exit Sub

    For Each varKey In this.Tests.Keys
        Set dNew = this.Tests(CStr(varKey))
        strMatchKey = CStr(dNew("moduleName")) & "." & CStr(dNew("procName"))
        If dPrior.Exists(strMatchKey) Then
            Set dOld = dPrior(strMatchKey)
            MergePriorTestResult dNew, dOld
        End If
    Next varKey

    ' The compiled binaries' tests are not procedures, so no scan rediscovers them.
    ' Dropping them here lost every one of their results on the next save: the page
    ' would show fewer tests than a run then ran, and a partial run would write only
    ' the suites it touched.
    For Each varKey In dPrior.Keys
        Set dOld = dPrior(CStr(varKey))
        If dOld.Exists("sourceType") Then
            If CStr(Nz(dOld("sourceType"), vbNullString)) = "external" Then
                If Not this.Tests.Exists(CStr(varKey)) Then AddOrReplaceTest CStr(varKey), dOld
            End If
        End If
    Next varKey

End Sub


'---------------------------------------------------------------------------------------
' Procedure : MergePriorTestResult
' Author    : Adam Waller
' Date      : 7/8/2026
' Purpose   : Copy result fields from a prior test record onto a newly discovered one.
'---------------------------------------------------------------------------------------
'
Private Sub MergePriorTestResult(ByVal dNew As Dictionary, ByVal dOld As Dictionary)

    If CLng(Nz(dOld("status"), etsPending)) = etsPending Then Exit Sub

    dNew("status") = dOld("status")
    dNew("durationMs") = CLng(Nz(dOld("durationMs"), 0))

    If dOld.Exists("errorMessage") Then
        If Len(CStr(dOld("errorMessage"))) > 0 Then
            If dNew.Exists("errorMessage") Then
                dNew("errorMessage") = CStr(dOld("errorMessage"))
            Else
                dNew.Add "errorMessage", CStr(dOld("errorMessage"))
            End If
        End If
    End If

    ' Shared, not copied: the snapshot holds the only other reference to these records and
    ' they are never mutated in place. See StateAssertions.
    If dOld.Exists("assertionResults") Then
        Set dNew("assertionResults") = dOld("assertionResults")
    End If

    If dOld.Exists("lastRunAt") Then
        If Len(CStr(dOld("lastRunAt"))) > 0 Then
            If dNew.Exists("lastRunAt") Then
                dNew("lastRunAt") = CStr(dOld("lastRunAt"))
            Else
                dNew.Add "lastRunAt", CStr(dOld("lastRunAt"))
            End If
        End If
    End If

    If dOld.Exists("fromPriorRun") Then
        If dNew.Exists("fromPriorRun") Then
            dNew("fromPriorRun") = CBool(dOld("fromPriorRun"))
        Else
            dNew.Add "fromPriorRun", CBool(dOld("fromPriorRun"))
        End If
    End If

End Sub


'---------------------------------------------------------------------------------------
' Procedure : RebuildCountsFromTests
' Author    : Adam Waller
' Date      : 7/8/2026
' Purpose   : Recompute run summary counters from the current Tests dictionary.
'---------------------------------------------------------------------------------------
'
Private Sub RebuildCountsFromTests()

    Dim varKey As Variant
    Dim dTest As Dictionary

    ResetCounts
    If this.Tests Is Nothing Then Exit Sub

    For Each varKey In this.Tests.Keys
        Set dTest = this.Tests(CStr(varKey))
        AccumulateCountsFromTest dTest
    Next varKey

End Sub


'---------------------------------------------------------------------------------------
' Procedure : Class_Initialize
' Author    : Adam Waller
' Date      : 5/7/2026
' Purpose   : Initialize with empty collections.
'---------------------------------------------------------------------------------------
'
Private Sub Class_Initialize()
    Set this.Tests = New Dictionary
    Set this.SuiteMap = New Dictionary
    Set this.AssertionResults = New Collection
End Sub


'---------------------------------------------------------------------------------------
' Procedure : Class_Terminate
' Author    : Adam Waller
' Date      : 8/21/2026
' Purpose   : Clear the hosted-project run flag when the runner singleton is released.
'           : ReleaseObjects runs at root completion, so this fires on every path the
'           : root clears on, including abandonment when a lease is dropped without
'           : Complete.
'---------------------------------------------------------------------------------------
'
Private Sub Class_Terminate()
    SetHostedTestRunFlag False
End Sub
