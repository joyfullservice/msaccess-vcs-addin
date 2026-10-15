Attribute VB_Name = "modTestRunnerHosting"
'---------------------------------------------------------------------------------------
' Module    : modTestRunnerHosting
' Author    : bclothier
' Date      : 9/30/2026
' Purpose   : A test run is refused when its runner is executing inside the project it
'           : tests. Assertions reach the runner through the INSTALLED add-in, so such a
'           : run records nothing -- every test EMPTY -- and running a runner inside the
'           : project it rewrites has crashed Access.
'           :
'           : The guard itself sits at the top of ExecuteTests, which cannot be called
'           : from inside a test without starting a runner inside a running one. These
'           : tests hold the decision and the refusal; the guard is exercised live once,
'           : as a deliberate negative control.
'---------------------------------------------------------------------------------------
Option Compare Database
Option Explicit
Option Private Module
'@Folder("Tests.Infrastructure")
'@Tag("unit")


Public Sub TestRunnerInsideTestedProject()
    Dim r As clsTestRunner
    Set r = New clsTestRunner
    TestAssert r.IsInsideTestedProject("C:\Repo\Version Control.accda", "C:\Repo\Version Control.accda"), _
        "the same database: the runner is inside what it tests"
    TestAssert r.IsInsideTestedProject("C:\REPO\version control.ACCDA", "c:\repo\Version Control.accda"), _
        "the same database in different case: still inside (Windows paths)"
    ' The normal case -- the installed add-in testing the development copy, or any
    ' project -- must not be refused. Paired with the two above: a predicate that
    ' always answered False would pass this line alone.
    TestAssert Not r.IsInsideTestedProject("C:\Users\me\AppData\Roaming\MSAccessVCS\Version Control.accda", _
        "C:\Repo\Version Control.accda"), "the installed add-in testing the development copy is allowed"
End Sub


Public Sub TestSelfHostRefusalJson()
    Dim r As clsTestRunner
    Dim strJson As String
    Dim dResult As Dictionary
    Dim strError As String

    Set r = New clsTestRunner
    strJson = r.SelfHostRefusalJson()
    If Len(strJson) = 0 Then
        TestAssert False, "a headless caller gets a refusal it can read"
        Exit Sub
    End If
    Set dResult = ParseJson(strJson)
    strError = CStr(Nz(dResult("error"), vbNullString))
    TestAssert Len(strError) > 0, "the refusal is an error, not a result"
    TestAssert InStr(1, strError, "installed add-in", vbTextCompare) > 0, "it says to run through the installed add-in"
    TestAssert dResult("allPassed") = False, "and it is never read as a pass"
End Sub

