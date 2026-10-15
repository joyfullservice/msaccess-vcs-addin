Attribute VB_Name = "modTestExternalHosts"
'---------------------------------------------------------------------------------------
' Module    : modTestExternalHosts
' Author    : bclothier
' Date      : 9/30/2026
' Purpose   : How the add-in's runner starts the compiled binaries' unit suites and
'           : waits for them: the job contract, which binaries a filter selects, and
'           : when a silent run counts as stuck.
'           :
'           : There are no fixed timeouts. A worker that dies is seen through its
'           : process; a worker that is alive but stuck is seen through its heartbeat,
'           : and the silence allowed is measured from the LAST beat and derived from
'           : how long the same step took before. These tests hold the pieces of that
'           : decision; the end-to-end run is exercised against the real binaries.
'---------------------------------------------------------------------------------------
Option Compare Database
Option Explicit
Option Private Module
'@Folder("Tests.Infrastructure")
'@Tag("unit")

#If VBA7 Then
    Private Declare PtrSafe Function GetTickCount64 Lib "kernel32" () As LongLong
#End If


Private Function PlanOf(ParamArray varFilters() As Variant) As Dictionary
    Dim varCopy As Variant
    varCopy = varFilters
    Set PlanOf = modTestExternal.ExternalRunPlan(varCopy)
End Function


'---------------------------------------------------------------------------------------
' The job names and the heartbeat path are a contract with the worker, which
' spells them independently. Written out longhand for that reason.
'---------------------------------------------------------------------------------------
'
Public Sub TestJobContract_TestRunJobs()
    TestAssert JOB_TYPE_RUN_TESTS = "run_tests", "run_tests job name"
    TestAssert JOB_TYPE_RUN_LIBRARY_TESTS = "run_library_tests", "run_library_tests job name"
    TestAssert modRunVbaJobs.JobHeartbeatPath("C:\jobs\abc.result") = "C:\jobs\abc.result.beat", _
        "the heartbeat sits beside the result, as the worker writes it"
    TestAssert modRunVbaJobs.JobHeartbeatPath(vbNullString) = vbNullString, "no result path, no heartbeat path"
End Sub


'---------------------------------------------------------------------------------------
' RunLibraryTests refuses an unknown suite BEFORE running anything -- which is also
' why it is safe to call here, in the developer's own session: none of the library's
' window or dialog suites can start.
'---------------------------------------------------------------------------------------
'
Public Sub TestRunLibraryTests_RefusesUnknownSuite()
    Dim strJson As String
    Dim dResult As Dictionary

    strJson = modAPI.RunLibraryTests("Zed", vbNullString)
    If Len(strJson) = 0 Then
        TestAssert False, "RunLibraryTests returned the recorder's JSON"
        Exit Sub
    End If
    Set dResult = ParseJson(strJson)
    TestAssert dResult("binary") = "Library", "the library answered"
    TestAssert InStr(1, CStr(Nz(dResult("error"), vbNullString)), "Zed") > 0, "the unknown suite is named"
    TestAssert CLng(Nz(dResult("tests_run"), -1)) = 0, "and nothing ran"
End Sub


'---------------------------------------------------------------------------------------
' Which binaries a run's filters select, and with which suites.
'---------------------------------------------------------------------------------------
'
Public Sub TestExternalRunPlan()
    Dim d As Dictionary

    Set d = PlanOf()
    TestAssert d.Count = 2, "no filters: both binaries"
    If d.Count = 2 Then
        TestAssert d("Worker") = vbNullString And d("Library") = vbNullString, "...each with every suite"
    End If

    TestAssert PlanOf("-external").Count = 0, "-external excludes both"
    TestAssert PlanOf("external").Count = 2, "external includes both"

    Set d = PlanOf("worker")
    TestAssert d.Count = 1 And d.Exists("Worker"), "a binary tag selects that binary"

    Set d = PlanOf("-worker")
    TestAssert d.Count = 1 And d.Exists("Library"), "only an exclusion starts from both"

    Set d = PlanOf("Worker_ContractTests")
    TestAssert d.Count = 1 And d.Exists("Worker"), "a module name selects its binary"
    If d.Exists("Worker") Then TestAssert d("Worker") = "ContractTests", "...with that suite"

    Set d = PlanOf("Library_JobWaitTests.Alpha")
    TestAssert d.Count = 1 And d.Exists("Library"), "a test key selects its binary"
    If d.Exists("Library") Then TestAssert d("Library") = "JobWaitTests", "...with its suite"

    Set d = PlanOf("Worker_ContractTests", "Worker_VbeModeTests.X")
    If d.Exists("Worker") Then
        TestAssert d("Worker") = "ContractTests,VbeModeTests", "several suites of one binary are listed together"
    Else
        TestAssert False, "several suites of one binary are listed together"
    End If

    ' A run that names only VBA tests starts no binary.
    TestAssert PlanOf("modTestHash").Count = 0, "VBA-only filters select no binary"
End Sub


'---------------------------------------------------------------------------------------
' The silence allowed is derived from history, never a fixed guess.
'---------------------------------------------------------------------------------------
'
Public Sub TestStallThresholdMs()
    Dim dHistory As Dictionary
    Set dHistory = New Dictionary
    dHistory.Add "Worker_SlowTests", 20000&
    dHistory.Add "start", 50000&
    dHistory.Add "Library_FastTests", 60&

    TestAssert modTestExternal.StallThresholdMs(dHistory, "Worker_SlowTests") = 60000, "three times the longest recorded step"
    TestAssert modTestExternal.StallThresholdMs(dHistory, "start") = 150000, "per phase or suite"
    ' A 60 ms suite once got a 3 s allowance and was ended as stuck in a hidden Access.
    TestAssert modTestExternal.StallThresholdMs(dHistory, "Library_FastTests") = modTestExternal.STALL_MIN_MS, _
        "never shorter than the minimum silence, however fast the history"
    TestAssert modTestExternal.StallThresholdMs(dHistory, "never_seen") = modTestExternal.STALL_FLOOR_MS, _
        "no history: the floor"
    TestAssert modTestExternal.StallThresholdMs(Nothing, "suite") = modTestExternal.STALL_FLOOR_MS, _
        "no history at all: the floor"
End Sub


'---------------------------------------------------------------------------------------
' Reading a heartbeat, and its age from the tick it carries.
'---------------------------------------------------------------------------------------
'
Public Sub TestReadHeartbeat()
    Dim strFolder As String
    Dim strPath As String
    Dim dBeat As Dictionary
    Dim dRead As Dictionary
    Dim dblAge As Double

    strFolder = GetTempFolder("VCSBeat")
    strPath = strFolder & PathSep & "job.result.beat"

    TestAssert modTestExternal.ReadHeartbeat(strPath) Is Nothing, "no file yet: no beat"

    Set dBeat = New Dictionary
    dBeat.Add "tick", CDbl(GetTickCount64() - 5000)
    dBeat.Add "phase", "suite"
    dBeat.Add "suite", "Library_JobWaitTests"
    dBeat.Add "suites_done", 2&
    dBeat.Add "suites_total", 9&
    dBeat.Add "pid", 1234&
    WriteFile ConvertToJson(dBeat), strPath

    Set dRead = modTestExternal.ReadHeartbeat(strPath)
    TestAssert Not dRead Is Nothing, "a written beat is read"
    If Not dRead Is Nothing Then
        TestAssert dRead("suite") = "Library_JobWaitTests", "with what it says"
        dblAge = modTestExternal.HeartbeatAgeMs(dRead)
        TestAssert dblAge >= 4000 And dblAge < 60000, "aged from its own tick (about 5 s): " & dblAge
    End If

    ' A half-written or garbled file is no beat, not an error.
    WriteFile "{""tick"":12", strPath
    TestAssert modTestExternal.ReadHeartbeat(strPath) Is Nothing, "an unreadable beat is no beat"

    FSO.DeleteFolder strFolder, True
End Sub
