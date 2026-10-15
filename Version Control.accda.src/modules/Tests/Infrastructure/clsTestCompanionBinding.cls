VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsTestCompanionBinding"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'---------------------------------------------------------------------------------------
' Module    : clsTestCompanionBinding
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : Binding the scratch companion to the user's database for one call. These
'           : checks run in the session running the tests, where the current database
'           : is the add-in itself, so they cover what can be decided without binding
'           : for real: the reference plan, the refusals that come before anything is
'           : loaded, and the shape of what a binding reports. Binding to a real host
'           : is checked in a disposable Access instance, by the live tests.
'---------------------------------------------------------------------------------------
Option Compare Database
Option Explicit
'@Folder("Tests.Infrastructure")
'@Tag("unit")

Private Const HOST_PATH As String = "C:\Data\Orders.accdb"
Private Const COMPANION_PATH As String = "C:\Install\MSAccessVCSScratch.accda"
Private Const GUID_STDOLE As String = "{00020430-0000-0000-C000-000000000046}"
Private Const GUID_ADODB As String = "{B691E011-1797-432E-907A-4D8C69339129}"
Private Const GUID_DAO As String = "{4AC9E1DA-5BAD-4AC7-86E3-24F4CDCECA28}"
Private Const GUID_SCRIPTING As String = "{420B2830-E718-11CF-893D-00A0C9054228}"

' Live tests: one fixture folder, one copy of this add-in and one extracted companion,
' made on first use and removed with the class.
Private m_strFixtures As String
Private m_strAddInCopy As String
Private m_strCompanion As String


Private Sub Class_Terminate()
    On Error Resume Next
    ' The fixtures are the run's (modTestLiveSession), removed when the run ends.
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestPlanReferences_IdenticalListsNeedNoChange
' Author    : bclothier
' Date      : 10/11/2026
'---------------------------------------------------------------------------------------
'
Public Sub TestPlanReferences_IdenticalListsNeedNoChange()
    Dim b As clsCompanionBinding
    Set b = New clsCompanionBinding
    TestAssert Not b.PlanReferences(HostRefs, HostRefs, HOST_PATH, COMPANION_PATH), _
        "identical lists were planned for a change"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestPlanReferences_OrderMatters
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : The same libraries in another order are a change: the order decides which
'           : library a bare type name such as Recordset comes from.
'---------------------------------------------------------------------------------------
'
Public Sub TestPlanReferences_OrderMatters()
    Dim b As clsCompanionBinding
    Dim colCompanion As Collection
    Set b = New clsCompanionBinding
    Set colCompanion = New Collection
    colCompanion.Add Ref("stdole", GUID_STDOLE, 2, 0)
    colCompanion.Add Ref("DAO", GUID_DAO, 12, 0)
    colCompanion.Add Ref("ADODB", GUID_ADODB, 6, 1)
    TestAssert b.PlanReferences(HostRefs, colCompanion, HOST_PATH, COMPANION_PATH), _
        "DAO ahead of ADODB was not planned for a change"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestPlanReferences_MissingOrExtraLibrary
' Author    : bclothier
' Date      : 10/11/2026
'---------------------------------------------------------------------------------------
'
Public Sub TestPlanReferences_MissingOrExtraLibrary()
    Dim b As clsCompanionBinding
    Dim colMissing As Collection
    Dim colExtra As Collection
    Set b = New clsCompanionBinding

    Set colMissing = New Collection
    colMissing.Add Ref("stdole", GUID_STDOLE, 2, 0)
    colMissing.Add Ref("DAO", GUID_DAO, 12, 0)
    TestAssert b.PlanReferences(HostRefs, colMissing, HOST_PATH, COMPANION_PATH), "a missing library"

    Set colExtra = HostRefs
    colExtra.Add Ref("Scripting", GUID_SCRIPTING, 1, 0)
    TestAssert b.PlanReferences(HostRefs, colExtra, HOST_PATH, COMPANION_PATH), "an extra library"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestPlanReferences_IgnoresTheHostAndCompanionThemselves
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : The companion's reference to the host -- in whatever case the VBE reports
'           : the path -- and any reference the host holds to the companion are not
'           : libraries to mirror, so they never make a difference.
'---------------------------------------------------------------------------------------
'
Public Sub TestPlanReferences_IgnoresTheHostAndCompanionThemselves()
    Dim b As clsCompanionBinding
    Dim colCompanion As Collection
    Dim colHost As Collection
    Set b = New clsCompanionBinding

    Set colCompanion = HostRefs
    colCompanion.Add Ref("Orders", vbNullString, 0, 0, UCase$(HOST_PATH))
    TestAssert Not b.PlanReferences(HostRefs, colCompanion, HOST_PATH, COMPANION_PATH), _
        "the companion's own reference to the host was counted as a library"

    Set colHost = HostRefs
    colHost.Add Ref("MSAccessVCSScratch", vbNullString, 0, 0, COMPANION_PATH)
    TestAssert Not b.PlanReferences(colHost, HostRefs, HOST_PATH, COMPANION_PATH), _
        "a host reference to the companion was counted as a library"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestPlanReferences_DatabaseReferencesComparedByPath
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : A reference to another database has no Guid; it is the same reference
'           : when the path is the same, whatever the case.
'---------------------------------------------------------------------------------------
'
Public Sub TestPlanReferences_DatabaseReferencesComparedByPath()
    Dim b As clsCompanionBinding
    Dim colHost As Collection
    Dim colSame As Collection
    Dim colOther As Collection
    Set b = New clsCompanionBinding

    Set colHost = HostRefs
    colHost.Add Ref("SharedLib", vbNullString, 0, 0, "C:\Libs\SharedLib.accda")
    Set colSame = HostRefs
    colSame.Add Ref("SharedLib", vbNullString, 0, 0, "C:\LIBS\SHAREDLIB.ACCDA")
    Set colOther = HostRefs
    colOther.Add Ref("SharedLib", vbNullString, 0, 0, "D:\Other\SharedLib.accda")

    TestAssert Not b.PlanReferences(colHost, colSame, HOST_PATH, COMPANION_PATH), "same path, other case"
    TestAssert b.PlanReferences(colHost, colOther, HOST_PATH, COMPANION_PATH), "a different file"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestReferenceList_ThisProjectsLibrariesInOrder
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : Read from a real project -- the one running the tests -- the list holds
'           : every non-built-in reference, in the project's own order.
'---------------------------------------------------------------------------------------
'
Public Sub TestReferenceList_ThisProjectsLibrariesInOrder()
    Dim b As clsCompanionBinding
    Dim objProject As Object
    Dim colList As Collection
    Dim lngIndex As Long
    Dim lngExpected As Long
    Dim strFirst As String

    Set objProject = ThisProject
    TestAssert Not objProject Is Nothing, "the running project was not found by its file"
    If objProject Is Nothing Then Exit Sub
    For lngIndex = 1 To objProject.References.Count
        If Not objProject.References(lngIndex).BuiltIn Then
            lngExpected = lngExpected + 1
            If Len(strFirst) = 0 Then strFirst = objProject.References(lngIndex).Name
        End If
    Next lngIndex

    Set b = New clsCompanionBinding
    Set colList = b.ReferenceList(objProject)
    TestAssert Not colList Is Nothing, "no list returned"
    If colList Is Nothing Then Exit Sub
    TestAssert colList.Count = lngExpected, "expected " & lngExpected & " references, got " & colList.Count
    If colList.Count > 0 Then TestAssert colList(1)(0) = strFirst, "first reference: " & colList(1)(0)
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestBind_RefusesAHostThatIsNotTheCurrentDatabase
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : Referencing a database that is not open as the current one would load it
'           : as a library, which then stays loaded. Refused before anything is loaded.
'---------------------------------------------------------------------------------------
'
Public Sub TestBind_RefusesAHostThatIsNotTheCurrentDatabase()
    Dim b As clsCompanionBinding
    Dim lngBefore As Long
    lngBefore = modCompanion.LoadedProjects.Count
    Set b = New clsCompanionBinding
    TestAssert Not b.Bind(HOST_PATH), "bound to a database that is not the current one"
    TestAssert b.ErrorPattern = "companion_host_not_current", "pattern: " & b.ErrorPattern
    TestAssert InStr(1, b.Reason, HOST_PATH, vbTextCompare) > 0, "reason does not name the host: " & b.Reason
    TestAssert Not b.IsBound, "reports bound after a refusal"
    TestAssert modCompanion.LoadedProjects.Count = lngBefore, "something was loaded before refusing"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestBind_RefusesTheAddInItself
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : In the test host the current database is the add-in: binding to it is
'           : refused, before anything is loaded.
'---------------------------------------------------------------------------------------
'
Public Sub TestBind_RefusesTheAddInItself()
    Dim b As clsCompanionBinding
    Dim lngBefore As Long
    If StrComp(CurrentProject.FullName, CodeProject.FullName, vbTextCompare) <> 0 Then
        TestSkip "the current database is not the add-in: the test host is not in use"
        Exit Sub
    End If
    lngBefore = modCompanion.LoadedProjects.Count
    Set b = New clsCompanionBinding
    TestAssert Not b.Bind, "bound to the add-in's own file"
    TestAssert b.ErrorPattern = "companion_host_is_addin", "pattern: " & b.ErrorPattern
    TestAssert Len(b.Reason) > 0, "no reason given"
    TestAssert Not b.IsBound, "reports bound after a refusal"
    TestAssert modCompanion.LoadedProjects.Count = lngBefore, "something was loaded before refusing"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestUnbind_SafeWhenNotBound
' Author    : bclothier
' Date      : 10/11/2026
'---------------------------------------------------------------------------------------
'
Public Sub TestUnbind_SafeWhenNotBound()
    Dim b As clsCompanionBinding
    Set b = New clsCompanionBinding
    b.Unbind
    b.Unbind
    TestAssert Not b.IsBound, "reports bound"
    Set b = Nothing
    TestAssert True, "Unbind twice, and release without binding, did not raise"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestRunPath_IsTheCompanionPathWithoutItsExtension
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : Before any Bind, the path is the installed companion's.
'---------------------------------------------------------------------------------------
'
Public Sub TestRunPath_IsTheCompanionPathWithoutItsExtension()
    Dim b As clsCompanionBinding
    Dim strExpected As String
    Set b = New clsCompanionBinding
    strExpected = FSO.BuildPath(FSO.GetParentFolderName(modCompanion.InstalledCompanionPath), _
        FSO.GetBaseName(modCompanion.InstalledCompanionPath)) & "." & b.PayloadProcedure
    TestAssert StrComp(b.RunPath(b.PayloadProcedure), strExpected, vbTextCompare) = 0, _
        "run path: '" & b.RunPath(b.PayloadProcedure) & "', expected '" & strExpected & "'"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestDiagnostics_CarriesItsFieldsEvenUnbound
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : A result can always include the diagnostics, refusal or not.
'---------------------------------------------------------------------------------------
'
Public Sub TestDiagnostics_CarriesItsFieldsEvenUnbound()
    Dim b As clsCompanionBinding
    Dim dDiag As Dictionary
    Dim varKey As Variant
    Set b = New clsCompanionBinding
    Set dDiag = b.Diagnostics
    TestAssert Not dDiag Is Nothing, "no diagnostics"
    If dDiag Is Nothing Then Exit Sub
    For Each varKey In Array("loaded", "referencesChanged", "bindMs", "unbindMs")
        TestAssert dDiag.Exists(varKey), "missing field: " & varKey
    Next varKey
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestLive_BindRunUnbindAgainstTheLiveHost
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : LIVE. Bound to a real host, a payload written as if in that database
'           : reaches its live state; the companion's library references match the
'           : host's, in order; the reference to the host is gone after Unbind. Also
'           : pins one thing binding cannot match: a host procedure named like a VBA
'           : built-in (the fixture's own Round) loses to the built-in when called by
'           : its bare name, and is reached when qualified with its module.
'---------------------------------------------------------------------------------------
'
Public Sub TestLive_BindRunUnbindAgainstTheLiveHost()
    Dim oApp As Object
    Dim d As Dictionary
    If Not OpenHostInstance("live-run", oApp) Then Exit Sub
    If ProbeInInstance(oApp, "full", m_strCompanion, d) Then
        TestAssert d("bound"), "not bound: " & d("errorPattern") & " " & d("reason")
        TestAssert d("hostReferenceWhileBound"), "no reference to the host while bound"
        TestAssert d("canary") = "42", "host's live state through the reference: " & d("canary")
        TestAssert d("companionReferences") = d("hostReferences"), _
            "companion references '" & d("companionReferences") & "' <> host's '" & d("hostReferences") & "'"
        TestAssert Not d("hostReferenceAfterUnbind"), "the reference to the host survived Unbind"
        TestAssert d("bareRound") = "2", "bare Round should reach VBA's built-in first: " & d("bareRound")
        TestAssert d("qualifiedRound") = "host-round", "modHost.Round should reach the host's: " & d("qualifiedRound")
        TestAssert d("hostCopies") = 1, "copies of the host project: " & d("hostCopies")
    End If
    CloseInstance oApp
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestLive_RefusesAnUnusableCompanion
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : LIVE. With a real host, a companion that is not there is refused with
'           : its status's pattern, and nothing is loaded.
'---------------------------------------------------------------------------------------
'
Public Sub TestLive_RefusesAnUnusableCompanion()
    Dim oApp As Object
    Dim d As Dictionary
    Dim strMissing As String
    If Not OpenHostInstance("live-refuse", oApp) Then Exit Sub
    strMissing = BuildPath2(m_strFixtures, "absent", modCompanion.COMPANION_FILE_NAME)
    If ProbeInInstance(oApp, "canary", strMissing, d) Then
        TestAssert Not d("bound"), "bound to a missing companion"
        TestAssert d("errorPattern") = "companion_missing", "pattern: " & d("errorPattern")
        TestAssert Not d("companionLoaded"), "something was loaded for a missing companion"
    End If
    CloseInstance oApp
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestLive_ReleaseUnbindsAndReopenLeavesOneCopy
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : LIVE. A binding released without Unbind still removes the reference, so
'           : the user closing and reopening their database loads ONE copy of their
'           : project, and the next call reaches the reopened database's fresh state.
'---------------------------------------------------------------------------------------
'
Public Sub TestLive_ReleaseUnbindsAndReopenLeavesOneCopy()
    Dim oApp As Object
    Dim d As Dictionary
    Dim strHost As String
    If Not OpenHostInstance("live-reopen", oApp) Then Exit Sub
    strHost = oApp.CurrentProject.FullName
    If ProbeInInstance(oApp, "release", m_strCompanion, d) Then
        TestAssert d("bound"), "not bound: " & d("errorPattern")
        TestAssert d("canary") = "42", "canary: " & d("canary")
        TestAssert Not d("hostReferenceAfterRelease"), "the reference survived the binding's release"
    End If
    oApp.CloseCurrentDatabase
    oApp.OpenCurrentDatabase strHost
    oApp.Run "SetCanary", 7
    If ProbeInInstance(oApp, "canary", m_strCompanion, d) Then
        TestAssert d("hostCopies") = 1, "copies of the host project after reopening: " & d("hostCopies")
        TestAssert d("bound"), "not bound after reopening: " & d("errorPattern")
        TestAssert d("canary") = "7", "the reopened database's state: " & d("canary")
    End If
    CloseInstance oApp
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestLive_BindsToACompiledHost
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : LIVE. A compiled host, where no temporary module can be added, is still
'           : reached through the companion. Uses a compiled fixture made by hand (Access
'           : will not compile one from automation); skipped when it is not there.
'---------------------------------------------------------------------------------------
'
Public Sub TestLive_BindsToACompiledHost()
    Dim oApp As Object
    Dim d As Dictionary
    Dim strSource As String
    Dim strHost As String
    If Not PrepareLive("binding-compiled") Then Exit Sub
    strSource = BuildPath2(modTestExternal.ScratchFolder(CodeProject.Path), "spike-23g", "G.accde")
    If Not FSO.FileExists(strSource) Then
        TestSkip "no compiled host fixture at " & strSource
        Exit Sub
    End If
    strHost = BuildPath2(m_strFixtures, "binding-compiled", "G.accde")
    FSO.CopyFile strSource, strHost
    If Not OpenInstance("binding-compiled", oApp) Then Exit Sub
    oApp.CloseCurrentDatabase
    oApp.OpenCurrentDatabase strHost
    oApp.Run "SetCanary", 99
    If ProbeInInstance(oApp, "canary", m_strCompanion, d) Then
        TestAssert d("bound"), "not bound to the compiled host: " & d("errorPattern") & " " & d("reason")
        TestAssert d("canary") = "99", "compiled host's live state: " & d("canary")
        TestAssert Not d("hostReferenceAfterUnbind"), "the reference to the host survived Unbind"
    End If
    CloseInstance oApp
End Sub


'---------------------------------------------------------------------------------------
' Procedure : PrepareLive
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : The shared fixtures for the live tests: a folder under the checkout's
'           : scratch folder, a copy of this add-in (the disposable instance loads the
'           : copy, never the file the tests run from), and the embedded companion.
'           : A fresh subfolder for the case. False, with the test skipped or failed,
'           : when they cannot be made.
'---------------------------------------------------------------------------------------
'
Private Function PrepareLive(ByVal strCase As String) As Boolean
    If Not modTestExternal.IsAddInCheckout(CodeProject.Path) Then
        TestSkip "not running from a checkout of the add-in: no scratch folder for fixtures"
        Exit Function
    End If
    ' The companion is refused outside a trusted location, so here a binding could only
    ' report that -- which clsTestCompanion already checks.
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
' Date      : 10/11/2026
' Purpose   : A disposable instance whose current database is a fresh fixture host: a
'           : module with a canary (set to 42) and its own Round, and ADODB referenced
'           : ahead of DAO so the companion's mirrored order is observable.
'---------------------------------------------------------------------------------------
'
Private Function OpenHostInstance(ByVal strCase As String, ByRef oApp As Object) As Boolean
    Dim strFolder As String
    Dim strBas As String
    Dim strHost As String
    If Not PrepareLive(strCase) Then Exit Function
    strFolder = BuildPath2(m_strFixtures, strCase)
    strBas = BuildPath2(strFolder, "modHost.bas")
    WriteFile "Attribute VB_Name = ""modHost""" & vbCrLf & _
        "Option Compare Database" & vbCrLf & "Option Explicit" & vbCrLf & vbCrLf & _
        "Private m_lngCanary As Long" & vbCrLf & vbCrLf & _
        "Public Sub SetCanary(ByVal lngValue As Long)" & vbCrLf & "    m_lngCanary = lngValue" & vbCrLf & "End Sub" & vbCrLf & vbCrLf & _
        "Public Function GetCanary() As Long" & vbCrLf & "    GetCanary = m_lngCanary" & vbCrLf & "End Function" & vbCrLf & vbCrLf & _
        "Public Function Round(ByVal dblValue As Double, Optional ByVal lngPlaces As Long) As Variant" & vbCrLf & _
        "    Round = ""host-round""" & vbCrLf & "End Function" & vbCrLf, strBas, "us-ascii"
    If Not OpenInstance(strCase, oApp) Then Exit Function
    ' Built in the new database the session created for this test.
    strHost = oApp.CurrentProject.FullName
    OpenHostInstance = BuildHost(oApp, strHost, strBas)
    If Not OpenHostInstance Then CloseInstance oApp
    TestAssert OpenHostInstance, "the fixture host could not be built in the disposable instance"
End Function


'---------------------------------------------------------------------------------------
' Procedure : BuildHost
' Author    : bclothier
' Date      : 10/11/2026
'---------------------------------------------------------------------------------------
'
Private Function BuildHost(ByVal oApp As Object, ByVal strHost As String, ByVal strBas As String) As Boolean
    Dim objProject As Object
    Dim lngIndex As Long
    On Error GoTo Failed
    oApp.LoadFromText acModule, "modHost", strBas
    For lngIndex = 1 To oApp.VBE.VBProjects.Count
        If StrComp(oApp.VBE.VBProjects(lngIndex).FileName, strHost, vbTextCompare) = 0 Then
            Set objProject = oApp.VBE.VBProjects(lngIndex)
        End If
    Next lngIndex
    For lngIndex = objProject.References.Count To 1 Step -1
        If objProject.References(lngIndex).Guid = GUID_DAO Then objProject.References.Remove objProject.References(lngIndex)
    Next lngIndex
    objProject.References.AddFromGuid GUID_ADODB, 6, 1
    objProject.References.AddFromGuid GUID_DAO, 12, 0
    Set oApp.VBE.ActiveVBProject = objProject
    oApp.DoCmd.RunCommand acCmdCompileAndSaveAllModules
    oApp.Run "SetCanary", 42
    BuildHost = True
    Exit Function
Failed:
    TestAssert False, "building the fixture host: " & Err.Description
    Err.Clear
End Function


Private Function OpenInstance(ByVal strCase As String, ByRef oApp As Object) As Boolean
    Dim strError As String
    OpenInstance = modTestLiveSession.AcquireLiveHost(strCase, oApp, strError)
    TestAssert OpenInstance, "could not acquire the run's live session: " & strError
End Function


' Hand the run's shared instance back; it is checked, and replaced if this test left it
' unusable.
Private Sub CloseInstance(ByRef oApp As Object)
    modTestLiveSession.ReleaseLiveHost oApp
End Sub


'---------------------------------------------------------------------------------------
' Procedure : ProbeInInstance
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : Run modTestCompanionLive.CompanionBindingProbe in the disposable instance,
'           : through the copy of this add-in loaded by its path, and parse its JSON.
'---------------------------------------------------------------------------------------
'
Private Function ProbeInInstance(ByVal oApp As Object, ByVal strScenario As String, _
    ByVal strCompanion As String, ByRef d As Dictionary) As Boolean
    Dim strJson As String
    Dim strErr As String
    Dim lngErr As Long
    lngErr = modTestDisposableAccess.RunInLibrary(oApp, m_strAddInCopy, "CompanionBindingProbe", _
        strScenario & "|" & strCompanion, strJson, strErr)
    ' 2517 here means the copy cannot be called at all: its file holds a component it
    ' cannot load (modTestAddInIntegrity names it). A failure, never a skip.
    If lngErr <> 0 Then
        TestAssert False, "the probe could not be run (" & strScenario & "): " & lngErr & " " & strErr
        Exit Function
    End If
    Set d = ParseJson(strJson)
    ProbeInInstance = Not d Is Nothing
    TestAssert ProbeInInstance, "the probe returned no JSON: " & strJson
End Function



'---------------------------------------------------------------------------------------
' Procedure : HostRefs
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : A fresh list of a typical host's libraries: ADODB ahead of DAO.
'---------------------------------------------------------------------------------------
'
Private Function HostRefs() As Collection
    Set HostRefs = New Collection
    HostRefs.Add Ref("stdole", GUID_STDOLE, 2, 0)
    HostRefs.Add Ref("ADODB", GUID_ADODB, 6, 1)
    HostRefs.Add Ref("DAO", GUID_DAO, 12, 0)
End Function


'---------------------------------------------------------------------------------------
' Procedure : Ref
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : One reference in the shape ReferenceList returns.
'---------------------------------------------------------------------------------------
'
Private Function Ref(ByVal strName As String, ByVal strGuid As String, ByVal lngMajor As Long, _
    ByVal lngMinor As Long, Optional ByVal strPath As String) As Variant
    Ref = Array(strName, strGuid, lngMajor, lngMinor, strPath)
End Function


'---------------------------------------------------------------------------------------
' Procedure : ThisProject
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : The VBA project running the tests, found by its file.
'---------------------------------------------------------------------------------------
'
Private Function ThisProject() As Object
    Dim lngIndex As Long
    Dim strFile As String
    For lngIndex = 1 To VBE.VBProjects.Count
        strFile = vbNullString
        strFile = ProjectFile(lngIndex)
        If StrComp(strFile, CodeProject.FullName, vbTextCompare) = 0 Then
            Set ThisProject = VBE.VBProjects(lngIndex)
            Exit Function
        End If
    Next lngIndex
End Function


Private Function ProjectFile(ByVal lngIndex As Long) As String
    On Error Resume Next
    ProjectFile = VBE.VBProjects(lngIndex).FileName
    Err.Clear
End Function
