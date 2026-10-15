Attribute VB_Name = "modTestSkippedStatus"
'---------------------------------------------------------------------------------------
' Module    : modTestSkippedStatus
' Author    : bclothier
' Date      : 9/30/2026
' Purpose   : The SKIPPED status, and the results merged in from the compiled binaries'
'           : own unit suites.
'           :
'           : SKIPPED means "this was not tested": a test declared it could not run
'           : here, or its result came from a build other than this checkout's. The rule
'           : these tests hold the runner to is that SKIPPED is never green and never
'           : lost. Every status-to-name mapping in the runner used to end in PENDING
'           : for anything it did not know, so a status that only reached the enum would
'           : have been written as PENDING, counted nowhere and shown as "not run". The
'           : tests therefore round-trip it through each surface rather than trusting
'           : the enum.
'           :
'           : Every test builds its own clsTestRunner, never the TestRunner singleton
'           : reporting this very run.
'---------------------------------------------------------------------------------------
Option Compare Database
Option Explicit
Option Private Module
'@Folder("Tests.Infrastructure")
'@Tag("unit")


' A state entry in the shape test-state.json stores.
Private Function MakeEntry(ByVal strModule As String, ByVal strProc As String, _
    ByVal strStatus As String, Optional ByVal strMessage As String, _
    Optional ByVal strSourceType As String = "module") As Dictionary

    Dim d As Dictionary
    Dim colAssertions As Collection
    Dim dA As Dictionary

    Set d = New Dictionary
    d.Add "moduleName", strModule
    d.Add "procName", strProc
    d.Add "folder", "Tests.Sample"
    d.Add "line", 0&
    d.Add "sourceType", strSourceType
    d.Add "status", strStatus
    d.Add "durationMs", 3&
    d.Add "lastRunAt", "2026-09-30 12:00:00"
    Set d("tags") = New Collection
    Set colAssertions = New Collection
    If strStatus = "PASSED" Or strStatus = "FAILED" Then
        Set dA = New Dictionary
        dA.Add "seq", 1&
        dA.Add "passed", (strStatus = "PASSED")
        colAssertions.Add dA
    End If
    Set d("assertions") = colAssertions
    If Len(strMessage) > 0 Then d.Add "errorMessage", strMessage
    Set MakeEntry = d

End Function


Private Function StateOf(ParamArray varEntries() As Variant) As Dictionary
    Dim d As Dictionary
    Dim i As Long
    Set d = New Dictionary
    For i = LBound(varEntries) To UBound(varEntries)
        d.Add varEntries(i)("moduleName") & "." & varEntries(i)("procName"), varEntries(i)
    Next i
    Set StateOf = d
End Function


' A binary's --test / RunAll result, as the compiled runners emit it.
Private Function ExternalJson(ByVal strBinary As String, ByVal strPath As String, _
    ParamArray varTests() As Variant) As String

    Dim dRoot As Dictionary
    Dim dTests As Dictionary
    Dim dEntry As Dictionary
    Dim i As Long

    Set dTests = New Dictionary
    For i = LBound(varTests) To UBound(varTests)
        Set dEntry = varTests(i)
        dEntry("sourceType") = "external"
        dEntry("folder") = "Tests." & strBinary
        dTests.Add dEntry("moduleName") & "." & dEntry("procName"), dEntry
    Next i

    Set dRoot = New Dictionary
    dRoot.Add "binary", strBinary
    dRoot.Add "path", strPath
    dRoot.Add "tests_run", CLng(dTests.Count)
    dRoot.Add "tests_passed", 0&
    Set dRoot("failures") = New Collection
    dRoot.Add "suites", 1&
    Set dRoot("suite_results") = New Collection
    Set dRoot("tests") = dTests
    ExternalJson = ConvertToJson(dRoot)

End Function


Private Function WriteScratch(ByVal strFolder As String, ByVal strName As String, _
    ByVal strContent As String) As String
    WriteScratch = strFolder & PathSep & strName
    WriteFile strContent, WriteScratch
End Function


'---------------------------------------------------------------------------------------
' The outcome order: ERRORED > FAILED > SKIPPED > EMPTY > PASSED.
'---------------------------------------------------------------------------------------
'
Public Sub TestClassifyOutcome_Order()
    Dim r As clsTestRunner
    Set r = New clsTestRunner

    TestAssert r.ClassifyOutcome(5, False, 2, False, True) = etsErrored, "a raise wins over a skip"
    TestAssert r.ClassifyOutcome(0, True, 1, False, False) = etsErrored, "a logged error is an error"
    ' A failure that happened before the skip is not hidden by it.
    TestAssert r.ClassifyOutcome(0, False, 2, True, True) = etsFailed, "a failure before a skip stays FAILED"
    ' Passing setup checks before the skip do not make it a pass.
    TestAssert r.ClassifyOutcome(0, False, 2, False, True) = etsSkipped, "passing checks then a skip is SKIPPED"
    TestAssert r.ClassifyOutcome(0, False, 0, False, True) = etsSkipped, "a bare skip is SKIPPED"
    TestAssert r.ClassifyOutcome(0, False, 0, False, False) = etsEmpty, "nothing recorded is EMPTY"
    TestAssert r.ClassifyOutcome(0, False, 3, False, False) = etsPassed, "all passing is PASSED"
    TestAssert r.ClassifyOutcome(0, False, 3, True, False) = etsFailed, "any failure is FAILED"
End Sub


'---------------------------------------------------------------------------------------
' One mapping between a status and its durable name, in both directions.
'---------------------------------------------------------------------------------------
'
Public Sub TestStatusNames_RoundTrip()
    TestAssert modTestState.TestStatusName(etsSkipped) = "SKIPPED", "SKIPPED has a name"
    TestAssert modTestState.TestStatusFromName("SKIPPED") = etsSkipped, "SKIPPED reads back"
    TestAssert modTestState.TestStatusFromName("skipped") = etsSkipped, "case does not matter"
    ' The existing names still map, both ways -- a positive guard, since a stub that
    ' answered PENDING for everything would pass the PENDING line below.
    TestAssert modTestState.TestStatusName(etsPassed) = "PASSED", "PASSED"
    TestAssert modTestState.TestStatusName(etsFailed) = "FAILED", "FAILED"
    TestAssert modTestState.TestStatusName(etsErrored) = "ERRORED", "ERRORED"
    TestAssert modTestState.TestStatusName(etsEmpty) = "EMPTY", "EMPTY"
    TestAssert modTestState.TestStatusFromName("EMPTY") = etsEmpty, "EMPTY reads back"
    TestAssert modTestState.TestStatusName(etsPending) = "PENDING", "PENDING"
End Sub


'---------------------------------------------------------------------------------------
' A SKIPPED entry survives a load, is counted, and keeps its reason.
'---------------------------------------------------------------------------------------
'
Public Sub TestLoadState_CountsSkipped()
    Dim r As clsTestRunner
    Set r = New clsTestRunner
    r.LoadStateTests StateOf( _
        MakeEntry("modSample", "TestPass", "PASSED"), _
        MakeEntry("modSample", "TestSkip", "SKIPPED", "no fixture here"), _
        MakeEntry("modSample", "TestEmpty", "EMPTY"))

    TestAssert r.SkippedCount = 1, "one skipped test counted"
    TestAssert r.PassedCount = 1, "the pass is still counted"
    TestAssert r.EmptyCount = 1, "EMPTY is still its own count"
    TestAssert r.Tests("modSample.TestSkip")("status") = etsSkipped, "status is SKIPPED, not PENDING"
    TestAssert r.Tests("modSample.TestSkip")("errorMessage") = "no fixture here", "the reason is kept"
End Sub


'---------------------------------------------------------------------------------------
' A run with a skip is not green, in the JSON automation reads.
'---------------------------------------------------------------------------------------
'
Public Sub TestResultsJson_SkippedIsNotGreen()
    Dim r As clsTestRunner
    Dim dParsed As Dictionary

    ' The control first: without the skip, the same run IS green. Without this, a
    ' runner that never reported green at all would pass the assertion that follows.
    Set r = New clsTestRunner
    r.LoadStateTests StateOf(MakeEntry("modSample", "TestPass", "PASSED"))
    Set dParsed = ParseJson(r.GetResultsAsJson())
    TestAssert dParsed("allPassed") = True, "control: a run of passes is green"

    Set r = New clsTestRunner
    r.LoadStateTests StateOf( _
        MakeEntry("modSample", "TestPass", "PASSED"), _
        MakeEntry("modSample", "TestSkip", "SKIPPED", "no fixture here"))
    Set dParsed = ParseJson(r.GetResultsAsJson())
    TestAssert dParsed("allPassed") = False, "a skip makes the run not green"
    TestAssert dParsed("summary")("skipped") = 1, "the summary counts it"
    If dParsed("tests").Exists("modSample.TestSkip") Then
        TestAssert dParsed("tests")("modSample.TestSkip")("status") = "SKIPPED", "written as SKIPPED"
    Else
        TestAssert False, "the skipped test is in the results at all"
    End If
End Sub


'---------------------------------------------------------------------------------------
' The one definition of green.
'---------------------------------------------------------------------------------------
'
Public Sub TestRunIsGreen()
    Dim r As clsTestRunner
    Set r = New clsTestRunner
    TestAssert r.RunIsGreen(False, 3, 0, 0, 0) = True, "passes only is green"
    TestAssert r.RunIsGreen(False, 3, 0, 0, 1) = False, "one skip is not green"
    TestAssert r.RunIsGreen(False, 3, 1, 0, 0) = False, "one failure is not green"
    TestAssert r.RunIsGreen(False, 0, 0, 0, 0) = False, "nothing passed is not green"
    TestAssert r.RunIsGreen(True, 3, 0, 0, 0) = False, "a cancelled run is not green"
End Sub


'---------------------------------------------------------------------------------------
' The web runner tells SKIPPED and EMPTY apart. Its "skip" style used to be EMPTY's.
'---------------------------------------------------------------------------------------
'
Public Sub TestWebStatus_SkipAndEmptyDistinct()
    Dim dTest As Dictionary

    Set dTest = New Dictionary
    dTest.Add "status", etsSkipped
    TestAssert ParseJson(modJsonEmit.EmitWebResultJson("m.S", dTest))("status") = "skip", "SKIPPED shows as skip"

    Set dTest = New Dictionary
    dTest.Add "status", etsEmpty
    TestAssert ParseJson(modJsonEmit.EmitWebResultJson("m.E", dTest))("status") = "empty", "EMPTY shows as empty"

    Set dTest = New Dictionary
    dTest.Add "status", etsPassed
    TestAssert ParseJson(modJsonEmit.EmitWebResultJson("m.P", dTest))("status") = "pass", "control: PASSED shows as pass"
End Sub


'---------------------------------------------------------------------------------------
' JUnit counts skipped tests and says why.
'---------------------------------------------------------------------------------------
'
Public Sub TestJUnit_CountsSkipped()
    Dim strFolder As String
    Dim strPath As String
    Dim dRoot As Dictionary
    Dim strXml As String

    strFolder = GetTempFolder("VCSJUnit")
    strPath = strFolder & PathSep & "test-results.xml"
    Set dRoot = New Dictionary
    Set dRoot("tests") = StateOf( _
        MakeEntry("modSample", "TestPass", "PASSED"), _
        MakeEntry("modSample", "TestFail", "FAILED"), _
        MakeEntry("modSample", "TestSkip", "SKIPPED", "no fixture here"), _
        MakeEntry("modSample", "TestEmpty", "EMPTY"))

    modTestJUnit.ExportFromState strPath, dRoot
    strXml = ReadFile(strPath)

    TestAssert InStr(1, strXml, "tests=""4""") > 0, "control: all four tests exported"
    TestAssert InStr(1, strXml, "skipped=""2""") > 0, "SKIPPED and EMPTY are both counted as skipped"
    TestAssert InStr(1, strXml, "no fixture here") > 0, "the skip reason is in the XML"

    FSO.DeleteFolder strFolder, True
End Sub


'---------------------------------------------------------------------------------------
' A binary's results merge in as individual tests when its build is this one.
'---------------------------------------------------------------------------------------
'
Public Sub TestMergeExternal_AddsFreshTests()
    Dim strFolder As String
    Dim strRan As String
    Dim strBuilt As String
    Dim r As clsTestRunner

    strFolder = GetTempFolder("VCSExt")
    strRan = WriteScratch(strFolder, "ran.bin", "identical build")
    strBuilt = WriteScratch(strFolder, "built.bin", "identical build")

    Set r = New clsTestRunner
    r.LoadStateTests StateOf(MakeEntry("modSample", "TestPass", "PASSED"))
    r.MergeExternalRun "Worker", ExternalJson("Worker", strRan, _
        MakeEntry("Worker_DialogPolicyTests", "Alpha", "PASSED"), _
        MakeEntry("Worker_DialogPolicyTests", "Beta", "FAILED", "Beta: condition was False")), strBuilt

    TestAssert r.Tests.Exists("Worker_DialogPolicyTests.Alpha"), "an unknown key is added"
    TestAssert r.Tests.Exists("modSample.TestPass"), "the runner's own tests are kept"
    If r.Tests.Exists("Worker_DialogPolicyTests.Beta") Then
        TestAssert r.Tests("Worker_DialogPolicyTests.Alpha")("status") = etsPassed, "a pass stays a pass"
        TestAssert r.Tests("Worker_DialogPolicyTests.Beta")("status") = etsFailed, "a failure stays a failure"
        TestAssert Not CBool(Nz(r.Tests("Worker_DialogPolicyTests.Alpha")("fromPriorRun"), False)), "merged as fresh, not prior"
        TestAssert r.Tests("Worker_DialogPolicyTests.Alpha")("sourceType") = "external", "marked external"
    Else
        TestAssert False, "the failing external test was merged"
    End If
    TestAssert r.FailedCount = 1, "counts include merged tests"

    FSO.DeleteFolder strFolder, True
End Sub


'---------------------------------------------------------------------------------------
' Results from a different build are SKIPPED, every one, and say why.
'---------------------------------------------------------------------------------------
'
Public Sub TestMergeExternal_OtherBuildIsSkipped()
    Dim strFolder As String
    Dim strRan As String
    Dim strBuilt As String
    Dim r As clsTestRunner
    Dim strReason As String

    strFolder = GetTempFolder("VCSExt")
    strRan = WriteScratch(strFolder, "ran.bin", "the build that ran")
    strBuilt = WriteScratch(strFolder, "built.bin", "this checkout's build")

    Set r = New clsTestRunner
    r.LoadStateTests StateOf(MakeEntry("modSample", "TestPass", "PASSED"))
    r.MergeExternalRun "Library", ExternalJson("Library", strRan, _
        MakeEntry("Library_JobWaitTests", "Alpha", "PASSED"), _
        MakeEntry("Library_JobWaitTests", "Beta", "FAILED")), strBuilt

    If r.Tests.Exists("Library_JobWaitTests.Alpha") And r.Tests.Exists("Library_JobWaitTests.Beta") Then
        TestAssert r.Tests("Library_JobWaitTests.Alpha")("status") = etsSkipped, "a pass from another build is SKIPPED"
        TestAssert r.Tests("Library_JobWaitTests.Beta")("status") = etsSkipped, "so is a failure"
        strReason = CStr(r.Tests("Library_JobWaitTests.Alpha")("errorMessage"))
        TestAssert InStr(1, strReason, strRan, vbTextCompare) > 0, "the reason names the file that ran"
        TestAssert InStr(1, strReason, strBuilt, vbTextCompare) > 0, "the reason names this checkout's build"
    Else
        TestAssert False, "the external tests were merged"
    End If
    TestAssert r.SkippedCount = 2, "both counted as skipped"
    TestAssert ParseJson(r.GetResultsAsJson())("allPassed") = False, "and the run is not green"

    FSO.DeleteFolder strFolder, True
End Sub


'---------------------------------------------------------------------------------------
' No build to compare with is also not a pass.
'---------------------------------------------------------------------------------------
'
Public Sub TestMergeExternal_MissingBuildIsSkipped()
    Dim strFolder As String
    Dim strRan As String
    Dim strBuilt As String
    Dim r As clsTestRunner

    strFolder = GetTempFolder("VCSExt")
    strRan = WriteScratch(strFolder, "ran.bin", "the build that ran")
    strBuilt = strFolder & PathSep & "never-built.bin"

    Set r = New clsTestRunner
    r.LoadStateTests StateOf(MakeEntry("modSample", "TestPass", "PASSED"))
    r.MergeExternalRun "Worker", ExternalJson("Worker", strRan, _
        MakeEntry("Worker_MainModuleTests", "Alpha", "PASSED")), strBuilt

    If r.Tests.Exists("Worker_MainModuleTests.Alpha") Then
        TestAssert r.Tests("Worker_MainModuleTests.Alpha")("status") = etsSkipped, "no build: SKIPPED"
        TestAssert InStr(1, CStr(r.Tests("Worker_MainModuleTests.Alpha")("errorMessage")), strBuilt, vbTextCompare) > 0, _
            "the reason names the missing build"
    Else
        TestAssert False, "the external test was merged"
    End If

    FSO.DeleteFolder strFolder, True
End Sub


'---------------------------------------------------------------------------------------
' A result that cannot be read, or that reports an error, is an ERRORED test -- never
' zero tests, which would read as nothing wrong.
'---------------------------------------------------------------------------------------
'
Public Sub TestMergeExternal_BadResultIsErrored()
    Dim r As clsTestRunner
    Dim dRoot As Dictionary

    Set r = New clsTestRunner
    r.LoadStateTests StateOf(MakeEntry("modSample", "TestPass", "PASSED"))
    r.MergeExternalRun "Worker", "this is not JSON", "C:\nowhere\worker.exe"
    TestAssert r.Tests.Exists("Worker_Run.RunAll"), "unreadable output becomes a test"
    If r.Tests.Exists("Worker_Run.RunAll") Then
        TestAssert r.Tests("Worker_Run.RunAll")("status") = etsErrored, "and it is ERRORED"
    End If
    TestAssert r.ErroredCount = 1, "counted as errored"

    Set dRoot = New Dictionary
    dRoot.Add "binary", "Library"
    dRoot.Add "error", "unknown suite(s): Zed"
    dRoot.Add "tests_run", 0&
    Set r = New clsTestRunner
    r.LoadStateTests StateOf(MakeEntry("modSample", "TestPass", "PASSED"))
    r.MergeExternalRun "Library", ConvertToJson(dRoot), "C:\nowhere\lib.dll"
    TestAssert r.Tests.Exists("Library_Run.RunAll"), "a reported error becomes a test"
    If r.Tests.Exists("Library_Run.RunAll") Then
        TestAssert r.Tests("Library_Run.RunAll")("status") = etsErrored, "ERRORED"
        TestAssert InStr(1, CStr(r.Tests("Library_Run.RunAll")("errorMessage")), "Zed") > 0, "carrying the reported error"
    End If
End Sub


'---------------------------------------------------------------------------------------
' External tests stay listed when a source scan cannot find them.
'---------------------------------------------------------------------------------------
'
Public Sub TestExternalSurviveStateMerge()
    Dim r As clsTestRunner
    Set r = New clsTestRunner
    r.LoadStateTests StateOf(MakeEntry("modSample", "TestPass", "PASSED"))
    r.MergeStateResults StateOf( _
        MakeEntry("modSample", "TestPass", "PASSED"), _
        MakeEntry("Worker_ContractTests", "Alpha", "PASSED", , "external"), _
        MakeEntry("modGone", "TestRemoved", "PASSED"))
    TestAssert r.Tests.Exists("Worker_ContractTests.Alpha"), "an external test from the last state is kept"
    ' A VBA test that no longer exists in source must still disappear.
    TestAssert Not r.Tests.Exists("modGone.TestRemoved"), "a deleted VBA test is not resurrected"
End Sub


'---------------------------------------------------------------------------------------
' The checkout is recognised; anywhere else the external suites do not apply.
'---------------------------------------------------------------------------------------
'
Public Sub TestIsAddInCheckout()
    Dim strFolder As String
    strFolder = GetTempFolder("VCSCheckout")
    TestAssert Not modTestExternal.IsAddInCheckout(strFolder), "an empty folder is not a checkout"
    FSO.CreateFolder strFolder & PathSep & "Worker"
    FSO.CreateFolder strFolder & PathSep & "Worker" & PathSep & "Source"
    FSO.CreateFolder strFolder & PathSep & "Ribbon"
    FSO.CreateFolder strFolder & PathSep & "Ribbon" & PathSep & "Source"
    TestAssert modTestExternal.IsAddInCheckout(strFolder), "Worker and Ribbon sources make a checkout"
    FSO.DeleteFolder strFolder, True
End Sub


'---------------------------------------------------------------------------------------
' The identity check itself.
'---------------------------------------------------------------------------------------
'
Public Sub TestIdentitySkipReason()
    Dim strFolder As String
    Dim strA As String
    Dim strB As String
    Dim strC As String
    Dim strReason As String

    strFolder = GetTempFolder("VCSIdentity")
    strA = WriteScratch(strFolder, "a.bin", "same bytes")
    strB = WriteScratch(strFolder, "b.bin", "same bytes")
    strC = WriteScratch(strFolder, "c.bin", "other bytes")

    strReason = modTestExternal.IdentitySkipReason(strA, strC)
    TestAssert Len(strReason) > 0, "different files give a reason"
    TestAssert InStr(1, strReason, strA, vbTextCompare) > 0 And InStr(1, strReason, strC, vbTextCompare) > 0, _
        "the reason names both files"
    TestAssert InStr(1, strReason, GetFileHash(strA), vbTextCompare) > 0, "and the hash of the one that ran"
    ' Identical files: no reason. Paired with the case above, since "" alone is
    ' also what a check that never compared anything would return.
    TestAssert modTestExternal.IdentitySkipReason(strA, strB) = vbNullString, "identical files give none"

    FSO.DeleteFolder strFolder, True
End Sub
