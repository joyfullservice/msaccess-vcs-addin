VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsTestRunVbaCompanion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'---------------------------------------------------------------------------------------
' Module    : clsTestRunVbaCompanion
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : Running an agent's VBA in the scratch companion (modCompanionRun). The
'           : in-session checks cover what needs no real host: the wrapper written
'           : into the companion, the refusals that come before anything is bound, and
'           : the shape of a refusal. Everything that runs a payload is checked in a
'           : disposable Access instance whose current database is a fixture host,
'           : reached there through a copy of this add-in (modTestCompanionLive).
'---------------------------------------------------------------------------------------
Option Compare Database
Option Explicit
'@Folder("Tests.Infrastructure")
'@Tag("unit")

' Live tests: one fixture folder, one copy of this add-in and one extracted companion,
' made on first use and removed with the class.
Private m_strFixtures As String
Private m_strAddInCopy As String
Private m_strCompanion As String


Private Sub Class_Terminate()
    On Error Resume Next
    modCompanionRun.SetCompanionRunBusyForTest False
    ' The fixtures are the run's (modTestLiveSession), removed when the run ends.
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestWrapper_IsTheHostPathsWrapper
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : The agent's code runs under On Error Resume Next with every line
'           : numbered as the host-module path numbers it, so errorLine means the same
'           : thing wherever the code ran; the error is captured and cleared before
'           : the function returns.
'---------------------------------------------------------------------------------------
'
Public Sub TestWrapper_IsTheHostPathsWrapper()
    Dim strWrapper As String
    strWrapper = modCompanionRun.CompanionWrapper("Dim x As Long" & vbCrLf & "MCP_TempFunction = x + 1")
    TestAssert InStr(1, strWrapper, "Public Function MCP_TempFunction() As Variant", vbBinaryCompare) = 1, _
        "does not start with the payload procedure: " & Left$(strWrapper, 60)
    TestAssert InStr(1, strWrapper, "On Error Resume Next", vbBinaryCompare) > 0, "no On Error Resume Next"
    TestAssert InStr(1, strWrapper, "    1 Dim x As Long" & vbCrLf & "    2 MCP_TempFunction = x + 1", vbBinaryCompare) > 0, _
        "lines not numbered as the host path numbers them: " & strWrapper
    TestAssert InStr(1, strWrapper, "Erl", vbBinaryCompare) > 0, "the failing line is not captured"
    TestAssert InStr(1, strWrapper, "Err.Clear", vbBinaryCompare) > 0, "the error is not cleared before returning"
    TestAssert Right$(strWrapper, Len("End Function")) = "End Function", "does not end the procedure"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestWrapper_IsOneProcedureAndNoDeclarations
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : It replaces one procedure in a module that already holds the error
'           : state: no module-level declarations (they would land below a procedure,
'           : which does not compile) and no second procedure to clean up afterwards.
'---------------------------------------------------------------------------------------
'
Public Sub TestWrapper_IsOneProcedureAndNoDeclarations()
    Dim strWrapper As String
    strWrapper = modCompanionRun.CompanionWrapper("MCP_TempFunction = 1")
    TestAssert UBound(Split(strWrapper, "Function ")) = 2, "expected exactly one Function ... End Function: " & strWrapper
    TestAssert InStr(1, strWrapper, "Private m_", vbTextCompare) = 0, "declares module-level state: " & strWrapper
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestWrapper_ExactTextSharedWithTheWorker
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : The worker writes the same wrapper into the companion
'           : (PayloadWriter.BuildCompanionPayload). Both suites assert this one
'           : literal, so neither side can change it alone.
'---------------------------------------------------------------------------------------
'
Public Sub TestWrapper_ExactTextSharedWithTheWorker()
    Dim strExpected As String
    strExpected = "Public Function MCP_TempFunction() As Variant" & vbCrLf & _
        "    On Error Resume Next" & vbCrLf & _
        "    m_lngErrNumber = 0: m_strErrDescription = vbNullString: m_lngErrLine = 0" & vbCrLf & _
        "    1 MCP_TempFunction = 1" & vbCrLf & _
        "    m_lngErrNumber = Err.Number" & vbCrLf & _
        "    m_strErrDescription = Err.Description" & vbCrLf & _
        "    m_lngErrLine = Erl" & vbCrLf & _
        "    Err.Clear" & vbCrLf & _
        "End Function"
    TestAssert modCompanionRun.CompanionWrapper("MCP_TempFunction = 1") = strExpected, _
        "the wrapper differs from the worker's: " & modCompanionRun.CompanionWrapper("MCP_TempFunction = 1")
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestNumbering_CasesSharedWithTheWorker
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : errorLine must mean the same whichever process numbered the lines: the
'           : worker's CompanionScratchTests asserts these same cases.
'---------------------------------------------------------------------------------------
'
Public Sub TestNumbering_CasesSharedWithTheWorker()
    TestAssert AddVbaLineNumbers("Dim a As Long" & vbLf & "a = 1", "    ") = _
        "    1 Dim a As Long" & vbCrLf & "    2 a = 1", "Dim, then a statement"
    TestAssert AddVbaLineNumbers("' note" & vbLf & "" & vbLf & "x = 1", "    ") = _
        "    ' note" & vbCrLf & "    " & vbCrLf & "    3 x = 1", "a comment and a blank keep their place"
    TestAssert AddVbaLineNumbers("x = 1 + _" & vbLf & "    2", "    ") = _
        "    1 x = 1 + _" & vbCrLf & "        2", "a continuation is not numbered"
    TestAssert AddVbaLineNumbers("10 x = 1", "    ") = "    10 x = 1", "the caller's number wins"
    TestAssert AddVbaLineNumbers("a = 1" & vbCrLf & "b = 2", "    ") = _
        "    1 a = 1" & vbCrLf & "    2 b = 2", "CRLF input"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestRun_RefusesWhileAnotherCallIsRunning
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : The gate's DoEvents can let a second call in; it must be refused, not
'           : allowed to rewrite a payload that is being compiled.
'---------------------------------------------------------------------------------------
'
Public Sub TestRun_RefusesWhileAnotherCallIsRunning()
    Dim d As Dictionary
    modCompanionRun.SetCompanionRunBusyForTest True
    Set d = TryRun("MCP_TempFunction = 1")
    modCompanionRun.SetCompanionRunBusyForTest False
    TestAssert Not d Is Nothing, "no result"
    If d Is Nothing Then Exit Sub
    TestAssert d("success") = False, "ran while busy"
    TestAssert d("error_pattern") = "companion_busy", "pattern: " & d("error_pattern")
    TestAssert Len(d("error")) > 0, "no reason given"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestRun_RefusesTheAddInAsHost
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : In the test host the current database is the add-in: the binding's
'           : refusal comes back as the call's result, with its reason, and nothing ran.
'---------------------------------------------------------------------------------------
'
Public Sub TestRun_RefusesTheAddInAsHost()
    Dim d As Dictionary
    If StrComp(CurrentProject.FullName, CodeProject.FullName, vbTextCompare) <> 0 Then
        TestSkip "the current database is not the add-in: the test host is not in use"
        Exit Sub
    End If
    Set d = TryRun("MCP_TempFunction = 1")
    TestAssert Not d Is Nothing, "no result"
    If d Is Nothing Then Exit Sub
    TestAssert d("success") = False, "ran against the add-in"
    TestAssert d("error_pattern") = "companion_host_is_addin", "pattern: " & d("error_pattern")
    TestAssert Len(d("error")) > 0, "no reason given"
    TestAssert Not d.Exists("result"), "a refused call reports a result"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestRun_RefusalCarriesTheCompanionDiagnostics
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : Every result has a "companion" object, refusals included, so a caller
'           : can always see what the binding did.
'---------------------------------------------------------------------------------------
'
Public Sub TestRun_RefusalCarriesTheCompanionDiagnostics()
    Dim d As Dictionary
    modCompanionRun.SetCompanionRunBusyForTest True
    Set d = TryRun("MCP_TempFunction = 1")
    modCompanionRun.SetCompanionRunBusyForTest False
    TestAssert Not d Is Nothing, "no result"
    If d Is Nothing Then Exit Sub
    TestAssert d.Exists("companion"), "no companion diagnostics"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestRun_ARefusalLeavesItNotBusy
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : The busy flag is cleared on every exit: after a refused call the next
'           : one is not refused as busy.
'---------------------------------------------------------------------------------------
'
Public Sub TestRun_ARefusalLeavesItNotBusy()
    Dim d As Dictionary
    Set d = TryRun("MCP_TempFunction = 1")
    Set d = TryRun("MCP_TempFunction = 1")
    TestAssert Not d Is Nothing, "no result"
    If d Is Nothing Then Exit Sub
    TestAssert d("error_pattern") <> "companion_busy", "still busy after a refused call"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestLive_ReturnsTheValue
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : LIVE. The value assigned to MCP_TempFunction comes back as the result.
'---------------------------------------------------------------------------------------
'
Public Sub TestLive_ReturnsTheValue()
    Dim oApp As Object
    Dim d As Dictionary
    If Not OpenHostInstance("live-value", False, oApp) Then Exit Sub
    If Probe(oApp, "MCP_TempFunction = 6 * 7", d) Then
        TestAssert d("success") = True, "not successful: " & d("error_pattern") & " " & d("error")
        TestAssert d("result") = "42", "result: " & d("result")
    End If
    CloseInstance oApp
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestLive_ReturnedNothingIsReported
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : LIVE. A payload that never assigns MCP_TempFunction is told apart from one
'           : that returns an empty string: returnedNothing.
'---------------------------------------------------------------------------------------
'
Public Sub TestLive_ReturnedNothingIsReported()
    Dim oApp As Object
    Dim d As Dictionary
    If Not OpenHostInstance("live-nothing", False, oApp) Then Exit Sub
    If Probe(oApp, "Dim x As Long" & vbCrLf & "x = GetCanary()", d) Then
        TestAssert d("success") = True, "failed: " & d("error_pattern") & " " & d("error")
        TestAssert d("returnedNothing") = True, "a payload that assigned nothing: returnedNothing " & d("returnedNothing")
    End If
    If Probe(oApp, "MCP_TempFunction = """"", d) Then
        TestAssert d("returnedNothing") = False, "an empty string is a value: returnedNothing " & d("returnedNothing")
    End If
    CloseInstance oApp
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestLive_RuntimeErrorIsDataWithItsLine
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : LIVE. A runtime error comes back as data, with the line of the agent's
'           : code that raised it -- not as a dialog.
'---------------------------------------------------------------------------------------
'
Public Sub TestLive_RuntimeErrorIsDataWithItsLine()
    Dim oApp As Object
    Dim d As Dictionary
    If Not OpenHostInstance("live-runtime", False, oApp) Then Exit Sub
    ' The host path's contract payload (clsTestRunVbaContract): divides by a variable on
    ' line 4. With a constant divisor (1 / 0) the companion reported the line BEFORE it.
    If Probe(oApp, "Dim a As Long" & vbCrLf & "Dim b As Long" & vbCrLf & "b = 0" & vbCrLf & "a = 1 / b" & vbCrLf & "MCP_TempFunction = a", d) Then
        TestAssert d("success") = False, "a division by zero succeeded"
        TestAssert d("error_pattern") = "runtime_error", "pattern: " & d("error_pattern")
        TestAssert d("errorNumber") = 11, "error number: " & d("errorNumber")
        TestAssert d("errorLine") = 4, "error line: " & d("errorLine")
    End If
    CloseInstance oApp
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestLive_CompileErrorIsNotInvokedAndTheNextCallWorks
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : LIVE. A payload that does not compile is stopped at the gate: the
'           : compiler's text and where it is come back, none of it ran (its first line
'           : would have changed the host's canary), and the next call works.
'---------------------------------------------------------------------------------------
'
Public Sub TestLive_CompileErrorIsNotInvokedAndTheNextCallWorks()
    Dim oApp As Object
    Dim d As Dictionary
    If Not OpenHostInstance("live-compile", False, oApp) Then Exit Sub
    If Probe(oApp, "SetCanary 99" & vbCrLf & "MCP_TempFunction = NoSuchNameAnywhere()", d) Then
        TestAssert d("success") = False, "a payload that does not compile succeeded"
        TestAssert d("error_pattern") = "compile_error", "pattern: " & d("error_pattern")
        TestAssert InStr(1, d("compileError"), "Sub or Function not defined", vbTextCompare) > 0, _
            "compiler text: " & d("compileError")
        TestAssert Not d.Exists("result"), "reports a result"
        TestAssert InStr(1, d("generatedSource"), "Option Explicit", vbBinaryCompare) > 0 And _
            InStr(1, d("generatedSource"), "Public Function MCP_TempFunction()", vbBinaryCompare) > 0, _
            "generatedSource is not the host path's shape: " & Left$(d("generatedSource"), 80)
        If d.Exists("compileErrorLocation") Then
            TestAssert d("compileErrorLocation")("module") = "modVcsScratch", "module: " & d("compileErrorLocation")("module")
            TestAssert d("compileErrorLocation")("inHost") = False, "attributed to the host"
        Else
            TestAssert False, "no compileErrorLocation"
        End If
    End If
    If Probe(oApp, "MCP_TempFunction = GetCanary()", d) Then
        TestAssert d("success") = True, "the next call failed: " & d("error_pattern") & " " & d("error")
        TestAssert d("result") = "42", "the failed payload ran (canary " & d("result") & ")"
    End If
    CloseInstance oApp
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestLive_CompileErrorInHostCodeIsTheHosts
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : LIVE. A payload calling a host function whose module does not compile is
'           : stopped at the gate too, and the error is reported as the host's: the
'           : agent's code is fine, the host's is not.
'---------------------------------------------------------------------------------------
'
Public Sub TestLive_CompileErrorInHostCodeIsTheHosts()
    Dim oApp As Object
    Dim d As Dictionary
    If Not OpenHostInstance("live-hostcompile", True, oApp) Then Exit Sub
    If Probe(oApp, "MCP_TempFunction = Broken()", d) Then
        TestAssert d("error_pattern") = "compile_error", "pattern: " & d("error_pattern")
        If d.Exists("compileErrorLocation") Then
            TestAssert d("compileErrorLocation")("inHost") = True, "not attributed to the host"
            TestAssert d("compileErrorLocation")("module") = "modBroken", "module: " & d("compileErrorLocation")("module")
        Else
            TestAssert False, "no compileErrorLocation"
        End If
    End If
    CloseInstance oApp
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestLive_CodeProjectAndCodeDbMeanTheHost
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : LIVE. Written in a module of the user's database, CodeProject and CodeDb
'           : would mean that database; in the companion they do too.
'---------------------------------------------------------------------------------------
'
Public Sub TestLive_CodeProjectAndCodeDbMeanTheHost()
    Dim oApp As Object
    Dim d As Dictionary
    Dim strHost As String
    If Not OpenHostInstance("live-codeproject", False, oApp) Then Exit Sub
    strHost = oApp.CurrentProject.FullName
    If Probe(oApp, "MCP_TempFunction = CodeProject.FullName & ""|"" & CodeDb.Name", d) Then
        TestAssert d("success") = True, "failed: " & d("error_pattern") & " " & d("error") & " " & d("compileError")
        TestAssert StrComp(d("result"), strHost & "|" & strHost, vbTextCompare) = 0, "result: " & d("result")
    End If
    CloseInstance oApp
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestLive_HostPublicsAndPublicNotCreatableClass
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : LIVE. A host Public variable, and a PublicNotCreatable host class declared
'           : early-bound and obtained from a host factory, work as they would in a
'           : module of the host.
'---------------------------------------------------------------------------------------
'
Public Sub TestLive_HostPublicsAndPublicNotCreatableClass()
    Dim oApp As Object
    Dim d As Dictionary
    If Not OpenHostInstance("live-publics", False, oApp) Then Exit Sub
    If Probe(oApp, "Dim o As clsHostPNC" & vbCrLf & "Set o = MakePNC()" & vbCrLf & _
        "MCP_TempFunction = o.Value & ""|"" & g_hostVar", d) Then
        TestAssert d("success") = True, "failed: " & d("error_pattern") & " " & d("error") & " " & d("compileError")
        TestAssert d("result") = "pnc|5", "result: " & d("result")
    End If
    CloseInstance oApp
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestLive_HostStateSurvivesAndHostStaysCompiled
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : LIVE. What running in the companion buys over a temporary module in the
'           : user's database: their module state survives the call, their project
'           : stays compiled, and its module list is untouched. Read from the HOST
'           : itself, not through the companion.
'---------------------------------------------------------------------------------------
'
Public Sub TestLive_HostStateSurvivesAndHostStaysCompiled()
    Dim oApp As Object
    Dim d As Dictionary
    Dim strHost As String
    Dim colBefore As Collection
    Dim colAfter As Collection
    If Not OpenHostInstance("live-hoststate", False, oApp) Then Exit Sub
    strHost = oApp.CurrentProject.FullName
    TestAssert HostIsCompiled(oApp), "the fixture host is not compiled to begin with"
    Set colBefore = modTestDisposableAccess.LoadedComponentNames(oApp, strHost)
    If Probe(oApp, "MCP_TempFunction = GetCanary() & ""|"" & g_hostVar", d) Then
        TestAssert d("result") = "42|5", "the payload did not see the host's state: " & d("result") & " " & d("error")
    End If
    If Probe(oApp, "MCP_TempFunction = ""second""", d) Then
        TestAssert d("result") = "second", "the second call: " & d("result") & " " & d("error")
    End If
    TestAssert HostCall(oApp, "GetCanary") = "42", "the host's canary after the calls: " & HostCall(oApp, "GetCanary")
    TestAssert HostIsCompiled(oApp), "the host is no longer compiled"
    Set colAfter = modTestDisposableAccess.LoadedComponentNames(oApp, strHost)
    If Not colBefore Is Nothing And Not colAfter Is Nothing Then
        TestAssert colAfter.Count = colBefore.Count, "the host's modules changed: " & colBefore.Count & " -> " & colAfter.Count
        TestAssert modTestDisposableAccess.ExtraComponents(colAfter, colBefore).Count = 0, "a module was added to the host"
    Else
        TestAssert False, "the host's module list could not be read"
    End If
    CloseInstance oApp
End Sub


Private Function HostIsCompiled(ByVal oApp As Object) As Boolean
    On Error Resume Next
    HostIsCompiled = oApp.IsCompiled
    Err.Clear
End Function


Private Function HostCall(ByVal oApp As Object, ByVal strProcedure As String) As String
    On Error Resume Next
    HostCall = CStr(oApp.Run(strProcedure))
    If Err.Number <> 0 Then HostCall = "ERR " & Err.Number & " " & Err.Description
    Err.Clear
End Function

'---------------------------------------------------------------------------------------
' Procedure : TryRun
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : RunInCompanion in the instance running the tests, trapped: a raise is reported as a failed
'           : assertion and Nothing, never passed up to the runner.
'---------------------------------------------------------------------------------------
'
Private Function TryRun(ByVal strCode As String) As Dictionary
    On Error GoTo Failed
    Set TryRun = modCompanionRun.RunInCompanion(strCode)
    Exit Function
Failed:
    TestAssert False, "RunInCompanion raised " & Err.Number & ": " & Err.Description
    Err.Clear
End Function


'---------------------------------------------------------------------------------------
' Procedure : PrepareLive
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : The shared fixtures: a folder under the checkout's scratch folder, a copy
'           : of this add-in and the embedded companion. False, with the test skipped
'           : or failed, when they cannot be made.
'---------------------------------------------------------------------------------------
'
Private Function PrepareLive(ByVal strCase As String) As Boolean
    If Not modTestExternal.IsAddInCheckout(CodeProject.Path) Then
        TestSkip "not running from a checkout of the add-in: no scratch folder for fixtures"
        Exit Function
    End If
    ' The companion is refused outside a trusted location (clsTestCompanion covers that).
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
    PrepareLive = FSO.FileExists(m_strAddInCopy) And FSO.FileExists(m_strCompanion)
    TestAssert PrepareLive, "live fixtures not ready: add-in copy " & FSO.FileExists(m_strAddInCopy) & _
        ", companion " & FSO.FileExists(m_strCompanion)
End Function


'---------------------------------------------------------------------------------------
' Procedure : OpenHostInstance
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : A disposable instance whose current database is a fresh fixture host:
'           : modHost (a canary set to 42, a Public variable set to 5, a factory for
'           : clsHostPNC), the PublicNotCreatable class clsHostPNC, and -- when
'           : blnBrokenModule -- modBroken, whose one function does not compile and
'           : which nothing calls unless a test does.
'---------------------------------------------------------------------------------------
'
Private Function OpenHostInstance(ByVal strCase As String, ByVal blnBrokenModule As Boolean, ByRef oApp As Object) As Boolean
    Dim strFolder As String
    Dim strError As String
    If Not PrepareLive(strCase) Then Exit Function
    strFolder = BuildPath2(m_strFixtures, strCase)
    WriteFile "Attribute VB_Name = ""modHost""" & vbCrLf & _
        "Option Compare Database" & vbCrLf & "Option Explicit" & vbCrLf & vbCrLf & _
        "Public g_hostVar As Long" & vbCrLf & "Private m_lngCanary As Long" & vbCrLf & vbCrLf & _
        "Public Sub SetCanary(ByVal lngValue As Long)" & vbCrLf & "    m_lngCanary = lngValue" & vbCrLf & "End Sub" & vbCrLf & vbCrLf & _
        "Public Function GetCanary() As Long" & vbCrLf & "    GetCanary = m_lngCanary" & vbCrLf & "End Function" & vbCrLf & vbCrLf & _
        "Public Sub SetHostVar(ByVal lngValue As Long)" & vbCrLf & "    g_hostVar = lngValue" & vbCrLf & "End Sub" & vbCrLf & vbCrLf & _
        "Public Function MakePNC() As clsHostPNC" & vbCrLf & "    Set MakePNC = New clsHostPNC" & vbCrLf & "End Function" & vbCrLf, _
        BuildPath2(strFolder, "modHost.bas"), "us-ascii"
    WriteFile "Attribute VB_Name = ""modBroken""" & vbCrLf & _
        "Option Compare Database" & vbCrLf & "Option Explicit" & vbCrLf & vbCrLf & _
        "Public Function Broken() As Long" & vbCrLf & "    Broken = NoSuchFunctionAnywhere()" & vbCrLf & "End Function" & vbCrLf, _
        BuildPath2(strFolder, "modBroken.bas"), "us-ascii"
    If Not modTestLiveSession.AcquireLiveHost(strCase, oApp, strError) Then
        TestAssert False, "could not acquire the run's live session: " & strError
        Exit Function
    End If
    ' Built in the new database the session created for this test.
    OpenHostInstance = BuildHost(oApp, oApp.CurrentProject.FullName, strFolder, blnBrokenModule)
    If Not OpenHostInstance Then CloseInstance oApp
End Function


Private Function BuildHost(ByVal oApp As Object, ByVal strHost As String, ByVal strFolder As String, _
    ByVal blnBrokenModule As Boolean) As Boolean
    Dim objProject As Object
    Dim objClass As Object
    Dim lngIndex As Long
    On Error GoTo Failed
    oApp.LoadFromText acModule, "modHost", BuildPath2(strFolder, "modHost.bas")
    If blnBrokenModule Then oApp.LoadFromText acModule, "modBroken", BuildPath2(strFolder, "modBroken.bas")
    For lngIndex = 1 To oApp.VBE.VBProjects.Count
        If StrComp(oApp.VBE.VBProjects(lngIndex).FileName, strHost, vbTextCompare) = 0 Then
            Set objProject = oApp.VBE.VBProjects(lngIndex)
        End If
    Next lngIndex
    ' A class through the VBE: LoadFromText(acModule) turns a class export into a
    ' standard module. Instancing 2 = PublicNotCreatable.
    Set objClass = objProject.VBComponents.Add(vbext_ct_ClassModule)
    objClass.Name = "clsHostPNC"
    objClass.CodeModule.AddFromString "Public Function Value() As String" & vbCrLf & "    Value = ""pnc""" & vbCrLf & "End Function"
    objClass.Properties("Instancing").Value = 2
    oApp.DoCmd.Save acModule, "clsHostPNC"
    Set objClass = Nothing
    ' A host with a module that does not compile cannot be compiled; the others are.
    If Not blnBrokenModule Then
        Set oApp.VBE.ActiveVBProject = objProject
        oApp.DoCmd.RunCommand acCmdCompileAndSaveAllModules
    End If
    Set objProject = Nothing
    oApp.Run "SetCanary", 42
    oApp.Run "SetHostVar", 5
    BuildHost = True
    Exit Function
Failed:
    TestAssert False, "building the fixture host: " & Err.Number & " " & Err.Description
    Err.Clear
End Function

' Hand the run's shared instance back; it is checked, and replaced if this test left it
' unusable.
Private Sub CloseInstance(ByRef oApp As Object)
    modTestLiveSession.ReleaseLiveHost oApp
End Sub


'---------------------------------------------------------------------------------------
' Procedure : Probe
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : modTestCompanionLive.CompanionRunProbe in the disposable instance,
'           : through the copy of this add-in loaded by its path; its JSON parsed.
'---------------------------------------------------------------------------------------
'
Private Function Probe(ByVal oApp As Object, ByVal strCode As String, ByRef d As Dictionary) As Boolean
    Dim strJson As String
    Dim strErr As String
    Dim lngErr As Long
    lngErr = modTestDisposableAccess.RunInLibrary(oApp, m_strAddInCopy, "CompanionRunProbe", _
        m_strCompanion & "|" & strCode, strJson, strErr)
    If lngErr <> 0 Then
        TestAssert False, "the probe could not be run: " & lngErr & " " & strErr
        Exit Function
    End If
    Set d = ParseJson(strJson)
    Probe = Not d Is Nothing
    TestAssert Probe, "the probe returned no JSON: " & strJson
    If Probe Then
        If d.Exists("probeError") Then
            TestAssert False, "the probe failed: " & d("probeError")
            Probe = False
        End If
    End If
End Function
