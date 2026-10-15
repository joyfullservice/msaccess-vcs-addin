VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsTestRunVbaRouting"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'---------------------------------------------------------------------------------------
' Module    : clsTestRunVbaRouting
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : Where RunVBA runs a payload, decided by RunVBA and never by its caller:
'           : the scratch companion, or -- only when the companion cannot be used and
'           : the database is not compiled -- a temporary module of the user's
'           : database. The decision table and the guidance are pure and checked here;
'           : RunVBA's own routing is checked in the test host (whose current database
'           : is the add-in, so the companion is refused and the call falls back) and,
'           : for a real host, in a disposable Access instance.
'---------------------------------------------------------------------------------------
Option Compare Database
Option Explicit
'@Folder("Tests.Infrastructure")
'@Tag("unit")

' The companion results that mean it could not be USED, and so may fall back.
Private Const FALLBACK_PATTERNS As String = "companion_missing,companion_untrusted,companion_name_conflict," & _
    "companion_not_empty,companion_compiled,companion_load_failed,companion_reference_failed," & _
    "companion_gate_unavailable,companion_host_is_addin"

' Results that stand: retrying them in the user's module would change nothing, or
' would run code the agent did not expect to run there.
Private Const KEPT_PATTERNS As String = ",compile_error,runtime_error,invoke_failed," & _
    "companion_gate_inconclusive,companion_busy"

Private m_strFixtures As String
Private m_strAddInCopy As String
Private m_strCompanion As String


Private Sub Class_Terminate()
    On Error Resume Next
    modCompanionRun.SetRunVbaRouteForTest "auto"
    modCompanionRun.SetCompanionPathForTest vbNullString
    ' The fixtures are the run's (modTestLiveSession), removed when the run ends.
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestFallback_UnusableCompanionFallsBackInAnUncompiledDatabase
' Author    : bclothier
' Date      : 10/12/2026
'---------------------------------------------------------------------------------------
'
Public Sub TestFallback_UnusableCompanionFallsBackInAnUncompiledDatabase()
    Dim varPattern As Variant
    For Each varPattern In Split(FALLBACK_PATTERNS, ",")
        TestAssert modCompanionRun.RunVbaFallback(CStr(varPattern), "auto", False) = "host", _
            varPattern & " did not fall back to the host module"
    Next varPattern
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestFallback_CompiledDatabaseIsRefusedNotFallenBack
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : A compiled database cannot take a module: the companion's reason is the
'           : answer.
'---------------------------------------------------------------------------------------
'
Public Sub TestFallback_CompiledDatabaseIsRefusedNotFallenBack()
    Dim varPattern As Variant
    For Each varPattern In Split(FALLBACK_PATTERNS, ",")
        TestAssert modCompanionRun.RunVbaFallback(CStr(varPattern), "auto", True) = "refuse", _
            varPattern & " in a compiled database was not refused"
    Next varPattern
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestFallback_ResultsThatStandAreNeverRetried
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : Success, and failures of the payload itself -- a compile error above all
'           : -- are returned as they are, compiled database or not.
'---------------------------------------------------------------------------------------
'
Public Sub TestFallback_ResultsThatStandAreNeverRetried()
    Dim varPattern As Variant
    For Each varPattern In Split(KEPT_PATTERNS, ",")
        TestAssert modCompanionRun.RunVbaFallback(CStr(varPattern), "auto", False) = vbNullString, _
            "'" & varPattern & "' was retried elsewhere"
        TestAssert modCompanionRun.RunVbaFallback(CStr(varPattern), "auto", True) = vbNullString, _
            "'" & varPattern & "' was retried or refused in a compiled database"
    Next varPattern
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestFallback_ForcedCompanionNeverFallsBack
' Author    : bclothier
' Date      : 10/12/2026
'---------------------------------------------------------------------------------------
'
Public Sub TestFallback_ForcedCompanionNeverFallsBack()
    Dim varPattern As Variant
    For Each varPattern In Split(FALLBACK_PATTERNS, ",")
        TestAssert modCompanionRun.RunVbaFallback(CStr(varPattern), "companion", False) = vbNullString, _
            varPattern & " fell back although the companion was forced"
    Next varPattern
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestGuidance_HostClassFormOrReportByName
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : A compile error on a line that names one of the user's class, form or
'           : report modules -- by type or with New -- comes with the alternative.
'---------------------------------------------------------------------------------------
'
Public Sub TestGuidance_HostClassFormOrReportByName()
    Dim colTypes As Collection
    Set colTypes = New Collection
    colTypes.Add "clsHostPriv"
    colTypes.Add "clsHostPNC"
    colTypes.Add "Form_frmHostOnly"
    TestAssert Len(modCompanionRun.CompileGuidance("1 Dim o As clsHostPriv", colTypes)) > 0, "a class by type name"
    TestAssert Len(modCompanionRun.CompileGuidance("2 Set o = New clsHostPNC", colTypes)) > 0, "New of a class"
    TestAssert Len(modCompanionRun.CompileGuidance("3 x = Form_frmHostOnly.Value", colTypes)) > 0, "a form module"
    TestAssert InStr(1, modCompanionRun.CompileGuidance("1 Dim o As clsHostPriv", colTypes), "clsHostPriv", vbTextCompare) > 0, _
        "the guidance does not name the module"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestGuidance_NoneForOtherLines
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : No guidance for a line that names none of them, or only a longer name
'           : that begins with one.
'---------------------------------------------------------------------------------------
'
Public Sub TestGuidance_NoneForOtherLines()
    Dim colTypes As Collection
    Set colTypes = New Collection
    colTypes.Add "clsHostPriv"
    TestAssert Len(modCompanionRun.CompileGuidance("1 x = NoSuchFunction()", colTypes)) = 0, "an unrelated line"
    TestAssert Len(modCompanionRun.CompileGuidance("1 Dim o As clsHostPrivate", colTypes)) = 0, "a longer name"
    TestAssert Len(modCompanionRun.CompileGuidance("1 Dim o As clsHostPriv", New Collection)) = 0, "no host types"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestRoute_DefaultIsAuto
' Author    : bclothier
' Date      : 10/12/2026
'---------------------------------------------------------------------------------------
'
Public Sub TestRoute_DefaultIsAuto()
    modCompanionRun.SetRunVbaRouteForTest "auto"
    TestAssert modCompanionRun.RunVbaRouteForTest() = "auto", "route: " & modCompanionRun.RunVbaRouteForTest()
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestRunVba_AddInAsHostFallsBackToTheHostModule
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : In the test host the current database is the add-in, which the companion
'           : refuses; RunVBA falls back, says so, and says the host's state was reset.
'---------------------------------------------------------------------------------------
'
Public Sub TestRunVba_AddInAsHostFallsBackToTheHostModule()
    Dim d As Dictionary
    If Not AddInIsHost() Then Exit Sub
    Set d = RunPayload("MCP_TempFunction = 6 * 7")
    If d Is Nothing Then Exit Sub
    TestAssert d("success") = True, "failed: " & d("error_pattern") & " " & d("error")
    TestAssert d("result") = "42", "result: " & d("result")
    TestAssert d("executedIn") = "host", "executedIn: " & d("executedIn")
    TestAssert d("routingReason") = "companion_host_is_addin", "routingReason: " & d("routingReason")
    TestAssert d("hostStateReset") = True, "hostStateReset: " & d("hostStateReset")
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestRunVba_ReturnedNothingOnTheHostRoute
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : The host module route tells "assigned nothing" from "an empty string"
'           : too, so the field means the same wherever the call ran.
'---------------------------------------------------------------------------------------
'
Public Sub TestRunVba_ReturnedNothingOnTheHostRoute()
    Dim d As Dictionary
    modCompanionRun.SetRunVbaRouteForTest "host"
    Set d = RunPayload("Dim x As Long" & vbCrLf & "x = 1")
    modCompanionRun.SetRunVbaRouteForTest "auto"
    If d Is Nothing Then Exit Sub
    TestAssert d("executedIn") = "host", "executedIn: " & d("executedIn")
    TestAssert d("returnedNothing") = True, "assigned nothing: returnedNothing " & d("returnedNothing")
    modCompanionRun.SetRunVbaRouteForTest "host"
    Set d = RunPayload("MCP_TempFunction = """"")
    modCompanionRun.SetRunVbaRouteForTest "auto"
    If d Is Nothing Then Exit Sub
    TestAssert d("returnedNothing") = False, "an empty string: returnedNothing " & d("returnedNothing")
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestRunVba_ForcedHostRoute
' Author    : bclothier
' Date      : 10/12/2026
'---------------------------------------------------------------------------------------
'
Public Sub TestRunVba_ForcedHostRoute()
    Dim d As Dictionary
    modCompanionRun.SetRunVbaRouteForTest "host"
    Set d = RunPayload("MCP_TempFunction = ""forced""")
    modCompanionRun.SetRunVbaRouteForTest "auto"
    If d Is Nothing Then Exit Sub
    TestAssert d("result") = "forced", "result: " & d("result") & " " & d("error")
    TestAssert d("executedIn") = "host", "executedIn: " & d("executedIn")
    TestAssert d("routingReason") = "override", "routingReason: " & d("routingReason")
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestRunVba_ForcedCompanionDoesNotFallBack
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : Forced to the companion with the add-in as host: refused, nothing ran,
'           : and the result still carries the three routing fields.
'---------------------------------------------------------------------------------------
'
Public Sub TestRunVba_ForcedCompanionDoesNotFallBack()
    Dim d As Dictionary
    If Not AddInIsHost() Then Exit Sub
    modCompanionRun.SetRunVbaRouteForTest "companion"
    Set d = RunPayload("MCP_TempFunction = 1")
    modCompanionRun.SetRunVbaRouteForTest "auto"
    If d Is Nothing Then Exit Sub
    TestAssert d("success") = False, "ran although the companion refused"
    TestAssert d("error_pattern") = "companion_host_is_addin", "pattern: " & d("error_pattern")
    TestAssert d("executedIn") = "none", "executedIn: " & d("executedIn")
    TestAssert d.Exists("routingReason"), "no routingReason"
    TestAssert d("hostStateReset") = False, "hostStateReset: " & d("hostStateReset")
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestLive_HostTypesGetGuidanceAndAreNeverRunInTheHost
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : LIVE. Each form the companion cannot compile -- a Private host class by
'           : type name, New of a host class, a form module by name -- comes back as a
'           : compile error with the guidance, from the companion, and is not retried
'           : in the user's module.
'---------------------------------------------------------------------------------------
'
Public Sub TestLive_HostTypesGetGuidanceAndAreNeverRunInTheHost()
    Dim oApp As Object
    Dim d As Dictionary
    Dim varCode As Variant
    If Not OpenHostInstance("live-guidance", oApp) Then Exit Sub
    For Each varCode In Array( _
        "Dim o As clsHostPriv" & vbCrLf & "Set o = MakePriv()" & vbCrLf & "MCP_TempFunction = o.Value", _
        "Dim o As clsHostPNC" & vbCrLf & "Set o = New clsHostPNC" & vbCrLf & "MCP_TempFunction = o.Value", _
        "MCP_TempFunction = Form_frmHostOnly.Name")
        If Probe(oApp, m_strCompanion, CStr(varCode), d) Then
            TestAssert d("error_pattern") = "compile_error", "pattern for [" & varCode & "]: " & d("error_pattern")
            TestAssert Len(d("guidance")) > 0, "no guidance for [" & varCode & "]"
            TestAssert d("executedIn") = "companion", "executedIn for [" & varCode & "]: " & d("executedIn")
            TestAssert d("hostStateReset") = False, "the host was touched for [" & varCode & "]"
        End If
    Next varCode
    CloseInstance oApp
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestLive_CompanionIsTheDefault
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : LIVE. With a usable companion and a real host, RunVBA runs in the
'           : companion and leaves the host alone.
'---------------------------------------------------------------------------------------
'
Public Sub TestLive_CompanionIsTheDefault()
    Dim oApp As Object
    Dim d As Dictionary
    If Not OpenHostInstance("live-default", oApp) Then Exit Sub
    If Probe(oApp, m_strCompanion, "MCP_TempFunction = GetCanary()", d) Then
        TestAssert d("success") = True, "failed: " & d("error_pattern") & " " & d("error")
        TestAssert d("result") = "42", "result: " & d("result")
        TestAssert d("executedIn") = "companion", "executedIn: " & d("executedIn")
        TestAssert d("routingReason") = "companion", "routingReason: " & d("routingReason")
        TestAssert d("hostStateReset") = False, "hostStateReset: " & d("hostStateReset")
    End If
    CloseInstance oApp
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestLive_MissingCompanionFallsBackToTheHost
' Author    : bclothier
' Date      : 10/12/2026
'---------------------------------------------------------------------------------------
'
Public Sub TestLive_MissingCompanionFallsBackToTheHost()
    Dim oApp As Object
    Dim d As Dictionary
    If Not OpenHostInstance("live-missing", oApp) Then Exit Sub
    If Probe(oApp, BuildPath2(m_strFixtures, "absent", modCompanion.COMPANION_FILE_NAME), "MCP_TempFunction = GetCanary()", d) Then
        TestAssert d("success") = True, "failed: " & d("error_pattern") & " " & d("error")
        TestAssert d("executedIn") = "host", "executedIn: " & d("executedIn")
        TestAssert d("routingReason") = "companion_missing", "routingReason: " & d("routingReason")
        TestAssert d("hostStateReset") = True, "hostStateReset: " & d("hostStateReset")
    End If
    CloseInstance oApp
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestLive_CompiledHostWithUnusableCompanionIsRefused
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : LIVE. A compiled database cannot take a module, so a missing companion
'           : is the answer, with its reason. Uses the hand-made compiled fixture
'           : (Access will not compile one from automation); skipped without it.
'---------------------------------------------------------------------------------------
'
Public Sub TestLive_CompiledHostWithUnusableCompanionIsRefused()
    Dim oApp As Object
    Dim d As Dictionary
    Dim strSource As String
    Dim strHost As String
    Dim strError As String
    If Not PrepareLive("routing-compiled") Then Exit Sub
    strSource = BuildPath2(modTestExternal.ScratchFolder(CodeProject.Path), "spike-23g", "G.accde")
    If Not FSO.FileExists(strSource) Then
        TestSkip "no compiled host fixture at " & strSource
        Exit Sub
    End If
    strHost = BuildPath2(m_strFixtures, "routing-compiled", "G.accde")
    FSO.CopyFile strSource, strHost
    If Not modTestLiveSession.AcquireLiveHost("routing-compiled", oApp, strError) Then
        TestAssert False, "could not acquire the run's live session: " & strError
        Exit Sub
    End If
    If OpenDatabaseIn(oApp, strHost) Then
        If Probe(oApp, BuildPath2(m_strFixtures, "absent", modCompanion.COMPANION_FILE_NAME), "MCP_TempFunction = 1", d) Then
            TestAssert d("success") = False, "ran in a compiled database without a companion"
            TestAssert d("error_pattern") = "companion_missing", "pattern: " & d("error_pattern")
            TestAssert Len(d("error")) > 0, "no reason given"
            TestAssert d("executedIn") = "none", "executedIn: " & d("executedIn")
            TestAssert d("hostStateReset") = False, "hostStateReset: " & d("hostStateReset")
        End If
    End If
    CloseInstance oApp
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestLive_SameValueEitherRoute
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : LIVE. A payload written to the contract gives the same value wherever
'           : RunVBA runs it -- which is what lets RunVBA choose and the caller not.
'---------------------------------------------------------------------------------------
'
Public Sub TestLive_SameValueEitherRoute()
    Dim oApp As Object
    Dim d As Dictionary
    Dim strCode As String
    Dim strCompanion As String
    If Not OpenHostInstance("live-either", oApp) Then Exit Sub
    strCode = "Dim o As clsHostPNC" & vbCrLf & "Set o = MakePNC()" & vbCrLf & _
        "MCP_TempFunction = GetCanary() & ""|"" & o.Value & ""|"" & CodeProject.Name"
    If Probe(oApp, m_strCompanion, strCode, d, "companion") Then
        TestAssert d("executedIn") = "companion", "executedIn: " & d("executedIn")
        strCompanion = d("result")
        TestAssert d("success") = True, "companion: " & d("error_pattern") & " " & d("error")
    End If
    If Probe(oApp, m_strCompanion, strCode, d, "host") Then
        TestAssert d("executedIn") = "host", "executedIn: " & d("executedIn")
        TestAssert d("success") = True, "host: " & d("error_pattern") & " " & d("error")
        TestAssert Len(strCompanion) > 0 And d("result") = strCompanion, _
            "companion gave '" & strCompanion & "', host gave '" & d("result") & "'"
    End If
    CloseInstance oApp
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestLive_PrivateHostProcedureThroughReflection
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : LIVE. The contract's one way into another module's Private procedure:
'           : VbaReflection, called from the companion against the host's file.
'---------------------------------------------------------------------------------------
'
Public Sub TestLive_PrivateHostProcedureThroughReflection()
    Dim oApp As Object
    Dim d As Dictionary
    If Not OpenHostInstance("live-reflection", oApp) Then Exit Sub
    If Probe(oApp, m_strCompanion, "Dim r As Object" & vbCrLf & _
        "Set r = CreateObject(""MSAccessVCSLib.VbaReflection"")" & vbCrLf & _
        "MCP_TempFunction = r.Execute(Application.VBE, CurrentDb.Name, ""modHost"", ""HostSecret"")", d) Then
        TestAssert d("success") = True, "failed: " & d("error_pattern") & " " & d("error") & " " & d("compileError")
        TestAssert d("executedIn") = "companion", "executedIn: " & d("executedIn")
        TestAssert InStr(1, d("result"), """value"":""secret""", vbTextCompare) > 0, "reflection result: " & d("result")
    End If
    CloseInstance oApp
End Sub

Private Function AddInIsHost() As Boolean
    AddInIsHost = (StrComp(CurrentProject.FullName, CodeProject.FullName, vbTextCompare) = 0)
    If Not AddInIsHost Then TestSkip "the current database is not the add-in: the test host is not in use"
End Function


Private Function RunPayload(ByVal strCode As String) As Dictionary
    On Error GoTo Failed
    Set RunPayload = ParseJson(VCS.RunVBA(strCode))
    TestAssert Not RunPayload Is Nothing, "RunVBA returned no JSON"
    Exit Function
Failed:
    TestAssert False, "RunVBA raised " & Err.Number & ": " & Err.Description
    Err.Clear
End Function


Private Function PrepareLive(ByVal strCase As String) As Boolean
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
    PrepareLive = FSO.FileExists(m_strAddInCopy) And FSO.FileExists(m_strCompanion)
    TestAssert PrepareLive, "live fixtures not ready"
End Function


'---------------------------------------------------------------------------------------
' Procedure : OpenHostInstance
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : A disposable instance whose current database is a fresh, compiled fixture
'           : host: modHost (canary 42, factories), a Private class, a
'           : PublicNotCreatable class, and a form with a module.
'---------------------------------------------------------------------------------------
'
Private Function OpenHostInstance(ByVal strCase As String, ByRef oApp As Object) As Boolean
    Dim strFolder As String
    Dim strError As String
    If Not PrepareLive(strCase) Then Exit Function
    strFolder = BuildPath2(m_strFixtures, strCase)
    WriteFile "Attribute VB_Name = ""modHost""" & vbCrLf & _
        "Option Compare Database" & vbCrLf & "Option Explicit" & vbCrLf & vbCrLf & _
        "Private m_lngCanary As Long" & vbCrLf & vbCrLf & _
        "Public Sub SetCanary(ByVal lngValue As Long)" & vbCrLf & "    m_lngCanary = lngValue" & vbCrLf & "End Sub" & vbCrLf & vbCrLf & _
        "Public Function GetCanary() As Long" & vbCrLf & "    GetCanary = m_lngCanary" & vbCrLf & "End Function" & vbCrLf & vbCrLf & _
        "Public Function MakePNC() As clsHostPNC" & vbCrLf & "    Set MakePNC = New clsHostPNC" & vbCrLf & "End Function" & vbCrLf & vbCrLf & _
        "Public Function MakePriv() As Object" & vbCrLf & "    Set MakePriv = New clsHostPriv" & vbCrLf & "End Function" & vbCrLf & vbCrLf & _
        "Private Function HostSecret() As String" & vbCrLf & "    HostSecret = ""secret""" & vbCrLf & "End Function" & vbCrLf, _
        BuildPath2(strFolder, "modHost.bas"), "us-ascii"
    If Not modTestLiveSession.AcquireLiveHost(strCase, oApp, strError) Then
        TestAssert False, "could not acquire the run's live session: " & strError
        Exit Function
    End If
    ' Built in the new database the session created for this test.
    OpenHostInstance = BuildHost(oApp, oApp.CurrentProject.FullName, strFolder)
    If Not OpenHostInstance Then CloseInstance oApp
End Function


Private Function BuildHost(ByVal oApp As Object, ByVal strHost As String, ByVal strFolder As String) As Boolean
    Dim objProject As Object
    Dim objClass As Object
    Dim objForm As Object
    Dim strFormName As String
    Dim varClass As Variant
    Dim lngIndex As Long
    On Error GoTo Failed
    oApp.LoadFromText acModule, "modHost", BuildPath2(strFolder, "modHost.bas")
    For lngIndex = 1 To oApp.VBE.VBProjects.Count
        If StrComp(oApp.VBE.VBProjects(lngIndex).FileName, strHost, vbTextCompare) = 0 Then
            Set objProject = oApp.VBE.VBProjects(lngIndex)
        End If
    Next lngIndex
    ' Classes through the VBE (LoadFromText makes a class a standard module).
    ' Instancing: 1 = Private, 2 = PublicNotCreatable.
    For Each varClass In Array(Array("clsHostPriv", 1, "priv"), Array("clsHostPNC", 2, "pnc"))
        Set objClass = objProject.VBComponents.Add(vbext_ct_ClassModule)
        objClass.Name = varClass(0)
        objClass.CodeModule.AddFromString "Public Function Value() As String" & vbCrLf & "    Value = """ & varClass(2) & """" & vbCrLf & "End Function"
        objClass.Properties("Instancing").Value = varClass(1)
        oApp.DoCmd.Save acModule, varClass(0)
        Set objClass = Nothing
    Next varClass
    Set objForm = oApp.CreateForm
    objForm.HasModule = True
    strFormName = objForm.Name
    Set objForm = Nothing
    oApp.DoCmd.Close acForm, strFormName, acSaveYes
    oApp.DoCmd.Rename "frmHostOnly", acForm, strFormName
    Set oApp.VBE.ActiveVBProject = objProject
    oApp.DoCmd.RunCommand acCmdCompileAndSaveAllModules
    Set objProject = Nothing
    oApp.Run "SetCanary", 42
    BuildHost = True
    Exit Function
Failed:
    TestAssert False, "building the fixture host: " & Err.Number & " " & Err.Description
    Err.Clear
End Function


Private Function OpenDatabaseIn(ByVal oApp As Object, ByVal strPath As String) As Boolean
    On Error GoTo Failed
    oApp.CloseCurrentDatabase
    oApp.OpenCurrentDatabase strPath
    OpenDatabaseIn = True
    Exit Function
Failed:
    TestAssert False, "could not open " & strPath & ": " & Err.Description
    Err.Clear
End Function


' Hand the run's shared instance back; it is checked, and replaced if this test left it
' unusable.
Private Sub CloseInstance(ByRef oApp As Object)
    modTestLiveSession.ReleaseLiveHost oApp
End Sub


Private Function Probe(ByVal oApp As Object, ByVal strCompanion As String, ByVal strCode As String, _
    ByRef d As Dictionary, Optional ByVal strRoute As String = "auto") As Boolean
    Dim strJson As String
    Dim strErr As String
    Dim lngErr As Long
    lngErr = modTestDisposableAccess.RunInLibrary(oApp, m_strAddInCopy, "RoutingProbe", _
        strCompanion & "|" & strRoute & "|" & strCode, strJson, strErr)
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
