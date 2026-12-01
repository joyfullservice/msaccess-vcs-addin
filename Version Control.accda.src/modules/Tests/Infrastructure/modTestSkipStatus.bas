Attribute VB_Name = "modTestSkipStatus"
'---------------------------------------------------------------------------------------
' Module    : modTestSkipStatus
' Author    : Adam Waller
' Date      : 12/1/2026
' Purpose   : A test that calls TestSkip is reported as SKIPPED with its reason. A skip
'           : is neither a pass nor a failure: it is counted on its own and does not
'           : stop a run from passing.
'---------------------------------------------------------------------------------------
Option Compare Database
Option Explicit
Option Private Module
'@Folder("Tests.Infrastructure")


Public Sub TestStatusNamesRoundTrip()

    Dim lngStatus As Long

    For lngStatus = etsPending To etsSkipped
        TestAssert TestStatusFromName(TestStatusName(lngStatus)) = lngStatus, _
            "status " & lngStatus & " survives a save and reload"
    Next lngStatus
    TestAssert TestStatusName(etsSkipped) = "SKIPPED", "skipped status name"

End Sub


Public Sub TestResultsJsonCountsSkippedWithReason()

    Dim dTests As Dictionary
    Dim strJson As String

    Set dTests = New Dictionary
    dTests.Add "modExample.TestPasses", NewTestRecord(etsPassed, vbNullString)
    dTests.Add "modExample.TestNeedsFixture", NewTestRecord(etsSkipped, "fixture not found")

    strJson = EmitTestResultsJson(dTests, 5, False, True, 1, 0, 0, 0, 1, 1, 0, _
        lngSkippedCount:=1)

    TestAssert InStr(1, strJson, """subs"":2") > 0, "a skipped test counts toward the total"
    TestAssert InStr(1, strJson, """skipped"":1") > 0, "summary counts the skip"
    TestAssert InStr(1, strJson, """status"":""SKIPPED""") > 0, "test record is SKIPPED"
    TestAssert InStr(1, strJson, """errorMessage"":""fixture not found""") > 0, _
        "the skip reason is kept"
    TestAssert InStr(1, strJson, """allPassed"":true") > 0, "a skip does not fail the run"

End Sub


Private Function NewTestRecord(ByVal lngStatus As eTestStatus, ByVal strReason As String) As Dictionary
    Dim dTest As Dictionary
    Set dTest = New Dictionary
    dTest.Add "status", lngStatus
    dTest.Add "durationMs", 1
    If Len(strReason) > 0 Then dTest.Add "errorMessage", strReason
    dTest.Add "assertionResults", New Collection
    Set NewTestRecord = dTest
End Function
