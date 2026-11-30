Attribute VB_Name = "modTestAssert"
'---------------------------------------------------------------------------------------
' Module    : modTestAssert
' Author    : Adam Waller
' Date      : 5/7/2026
' Purpose   : Lightweight assertion module for VBA test suites. Drop this file into any
'           : Access project to gain TestAssert, a near-drop-in replacement for
'           : Debug.Assert that integrates with the VCS add-in test runner.
'           :
'           : When the VCS test runner is driving execution, TestAssert reports each
'           : assertion result back to the add-in for streaming display.
'           : When called outside a test run (or when the add-in is not installed),
'           : TestAssert falls back to Debug.Assert, preserving the standard
'           : debugger-break behavior.
'           :
'           : It also reports whether a test run is currently driving this project, so
'           : project code can skip anything that would wait for a person. See
'           : TestRunActive.
'           :
'           : This module has ZERO compile-time dependencies on the VCS add-in.
'           : It compiles and runs in any Access database.
'---------------------------------------------------------------------------------------
Option Compare Database
Option Explicit
'@Folder("Tests")

' True while a test run is driving this project. Set by the test runner, which executes
' in the add-in - a different VBA project - and so cannot be observed from here any other
' way. Guard anything that waits for a person, so an unattended run cannot stall on it:
'
'   If Not TestRunActive Then MsgBox "Import complete.", vbInformation
'
Public TestRunActive As Boolean

' Cached path for the add-in library, resolved on first use.
Private m_strAddInPath As String


'---------------------------------------------------------------------------------------
' Procedure : TestAssert
' Author    : Adam Waller
' Date      : 5/7/2026
' Purpose   : Evaluate a Boolean condition. When the VCS test runner is active, reports
'           : the result to the add-in. Otherwise falls back to Debug.Assert.
'           :
'           : condition - Any expression that evaluates to Boolean.
'           : context   - Optional label for disambiguation when the same assertion
'           :             runs multiple times (loops, shared helpers, etc.).
'---------------------------------------------------------------------------------------
'
Public Sub TestAssert(ByVal condition As Boolean, _
                      Optional ByVal context As Variant)

    On Error Resume Next
    Dim blnHandled As Boolean
    blnHandled = Application.Run(ResolveAddInPath() & ".HandleTestAssertion", condition, context)
    If Err.Number <> 0 Or Not blnHandled Then
        Err.Clear
        Debug.Assert condition
    End If

End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestSkip
' Author    : bclothier
' Date      : 9/30/2026
' Purpose   : Declare that the current test cannot run here, and why -- a fixture that
'           : is missing, a setting this project does not have. The runner reports the
'           : test as SKIPPED with the reason, and a run containing a skip is not
'           : reported as passing: the test did not run, so it proved nothing.
'           :
'           : Exit the test straight after calling it:
'           :
'           :   If Not FixturePresent Then
'           :       TestSkip "fixture not found: " & strFixture
'           :       Exit Sub
'           :   End If
'           :
'           : Use it instead of "TestAssert True" with an explanation, which records a
'           : pass for something that was never checked. An assertion that FAILED
'           : before the skip still makes the test FAILED.
'---------------------------------------------------------------------------------------
'
Public Sub TestSkip(ByVal reason As String)

    On Error Resume Next
    Dim blnHandled As Boolean
    blnHandled = Application.Run(ResolveAddInPath() & ".HandleTestSkip", reason)
    If Err.Number <> 0 Or Not blnHandled Then
        Err.Clear
        ' Outside a test run there is nothing to record; say so where a person
        ' stepping through the test will see it.
        Debug.Print "TestSkip: " & reason
    End If

End Sub


'---------------------------------------------------------------------------------------
' Procedure : SetTestRunActive
' Author    : Adam Waller
' Date      : 8/21/2026
' Purpose   : Called by the VCS test runner as a run starts and finishes. Application.Run
'           : reaches procedures, not variables, so the flag is set through here.
'---------------------------------------------------------------------------------------
'
Public Sub SetTestRunActive(ByVal blnActive As Boolean)
    TestRunActive = blnActive
End Sub


'---------------------------------------------------------------------------------------
' Procedure : ResolveAddInPath
' Author    : Adam Waller
' Date      : 5/7/2026
' Purpose   : Return the path-qualified library name for Application.Run, built from
'           : the installed add-in location in the registry. Cached after first call.
'           : If the add-in is not installed, the default path is used. If that also
'           : fails, Application.Run will error (handled gracefully by TestAssert).
'---------------------------------------------------------------------------------------
'
Private Function ResolveAddInPath() As String
    If Len(m_strAddInPath) = 0 Then
        ' Qualify with VBA. so a host project's own GetSetting cannot shadow the built-in.
        m_strAddInPath = VBA.GetSetting("MSAccessVCS", "Install", "Install Folder", _
            Environ$("AppData") & "\MSAccessVCS") & "\Version Control"
    End If
    ResolveAddInPath = m_strAddInPath
End Function


'---------------------------------------------------------------------------------------
' Procedure : TestClassFactory
' Author    : Adam Waller
' Date      : 5/8/2026
' Purpose   : Create a new instance of a test class by name. The Select Case entries
'           : below are auto-generated by the VCS test runner during test discovery.
'           : Do not manually edit the lines between the BEGIN/END markers.
'---------------------------------------------------------------------------------------
'
Public Function TestClassFactory(ByVal strClassName As String) As Object
'--- BEGIN TEST CLASS ENTRIES (auto-generated by VCS test runner) ---
    Select Case strClassName
        Case "clsTestConnectionODBC": Set TestClassFactory = New clsTestConnectionODBC
        Case "clsTestDotEnv": Set TestClassFactory = New clsTestDotEnv
        Case "clsTestEncoding": Set TestClassFactory = New clsTestEncoding
        Case "clsTestInstall": Set TestClassFactory = New clsTestInstall
        Case "clsTestOptions": Set TestClassFactory = New clsTestOptions
        Case "clsTestPrinterSettings": Set TestClassFactory = New clsTestPrinterSettings
        Case "clsTestQueryComposer": Set TestClassFactory = New clsTestQueryComposer
        Case "clsTestQueryComposerCrosstab": Set TestClassFactory = New clsTestQueryComposerCrosstab
        Case "clsTestQueryComposerJoins": Set TestClassFactory = New clsTestQueryComposerJoins
        Case "clsTestQueryComposerParameters": Set TestClassFactory = New clsTestQueryComposerParameters
        Case "clsTestQueryLayout": Set TestClassFactory = New clsTestQueryLayout
        Case "clsTestRunnerFilters": Set TestClassFactory = New clsTestRunnerFilters
        Case "clsTestSourceParser": Set TestClassFactory = New clsTestSourceParser
        Case "clsTestSqlCanonicalizer": Set TestClassFactory = New clsTestSqlCanonicalizer
        Case "clsTestSqlFormatter": Set TestClassFactory = New clsTestSqlFormatter
        Case "clsTestSqlSyntax": Set TestClassFactory = New clsTestSqlSyntax
        Case "clsTestWorkerLifecycle": Set TestClassFactory = New clsTestWorkerLifecycle
    End Select
'--- END TEST CLASS ENTRIES ---
End Function
