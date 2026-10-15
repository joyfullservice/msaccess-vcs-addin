VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsTestCompanionSysCmd"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'---------------------------------------------------------------------------------------
' Module    : clsTestCompanionSysCmd
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : SysCmd from a payload must answer as it would in a module of the user's
'           : database. Called from the companion -- a library -- the object state of
'           : a MODULE answers for the library, so the companion shadows that one case
'           : and passes every other call to SysCmd untouched. Each check runs the
'           : same payload through the companion and through the host route, in one
'           : disposable instance, and compares what came back: value, or error.
'---------------------------------------------------------------------------------------
Option Compare Database
Option Explicit
'@Folder("Tests.Infrastructure")
'@Tag("unit")

Private m_strFixtures As String
Private m_strAddInCopy As String
Private m_strCompanion As String

' Finds the current database's VBA project as hp, then clears any error the search
' raised (the payload runs under On Error Resume Next and reports Err at the end).
Private Const FIND_HOST As String = _
    "Dim pr As Object, hp As Object, strFile As String" & vbCrLf & _
    "For Each pr In Application.VBE.VBProjects" & vbCrLf & _
    "    strFile = vbNullString" & vbCrLf & _
    "    strFile = pr.FileName" & vbCrLf & _
    "    If StrComp(strFile, CurrentProject.FullName, vbTextCompare) = 0 Then Set hp = pr" & vbCrLf & _
    "Next pr" & vbCrLf & _
    "Err.Clear" & vbCrLf


Private Sub Class_Terminate()
    On Error Resume Next
    ' The fixtures are the run's (modTestLiveSession), removed when the run ends.
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestLive_SysCmdAnswersAsInTheHost
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : LIVE. Module object state -- the shadowed case -- in three states, and
'           : every other kind of call, give the same answer through the companion as
'           : through a module of the user's database.
'---------------------------------------------------------------------------------------
'
Public Sub TestLive_SysCmdAnswersAsInTheHost()
    Dim oApp As Object
    If Not OpenHostInstance(oApp) Then Exit Sub

    ' The shadowed case: acSysCmdGetObjectState for a module.
    Compare oApp, "module never opened", _
        "MCP_TempFunction = SysCmd(acSysCmdGetObjectState, acModule, ""modNever"")"
    Compare oApp, "module opened", FIND_HOST & _
        "hp.VBComponents(""modOpen"").Activate" & vbCrLf & _
        "MCP_TempFunction = SysCmd(acSysCmdGetObjectState, acModule, ""modOpen"")"
    Compare oApp, "module opened and edited", FIND_HOST & _
        "hp.VBComponents(""modDirty"").Activate" & vbCrLf & _
        "hp.VBComponents(""modDirty"").CodeModule.InsertLines hp.VBComponents(""modDirty"").CodeModule.CountOfLines + 1, ""' edited""" & vbCrLf & _
        "MCP_TempFunction = SysCmd(acSysCmdGetObjectState, acModule, ""modDirty"")"
    Compare oApp, "module the database does not have", _
        "MCP_TempFunction = SysCmd(acSysCmdGetObjectState, acModule, ""modNoSuchModule"")"

    ' Everything else falls through to SysCmd itself.
    Compare oApp, "form open", _
        "DoCmd.OpenForm ""frmHostOnly"", acNormal, , , , acHidden" & vbCrLf & _
        "MCP_TempFunction = SysCmd(acSysCmdGetObjectState, acForm, ""frmHostOnly"")" & vbCrLf & _
        "DoCmd.Close acForm, ""frmHostOnly"", acSaveNo"
    Compare oApp, "table not open", _
        "MCP_TempFunction = SysCmd(acSysCmdGetObjectState, acTable, ""tblT"")"
    Compare oApp, "Access version", "MCP_TempFunction = SysCmd(acSysCmdAccessVer)"
    Compare oApp, "runtime", "MCP_TempFunction = SysCmd(acSysCmdRuntime)"
    Compare oApp, "status bar set and clear", _
        "MCP_TempFunction = SysCmd(acSysCmdSetStatus, ""probe"") & ""|"" & SysCmd(acSysCmdClearStatus)"
    Compare oApp, "invalid action", "MCP_TempFunction = SysCmd(9999)"

    CloseInstance oApp
End Sub


'---------------------------------------------------------------------------------------
' Procedure : Compare
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : Run strCode through the companion, then through the host route, and
'           : assert both gave the same: success, value, error number.
'---------------------------------------------------------------------------------------
'
Private Sub Compare(ByVal oApp As Object, ByVal strCase As String, ByVal strCode As String)
    Dim dCompanion As Dictionary
    Dim dHost As Dictionary
    If Not Probe(oApp, "companion", strCode, dCompanion) Then Exit Sub
    If Not Probe(oApp, "host", strCode, dHost) Then Exit Sub
    TestAssert dCompanion("executedIn") = "companion" And dHost("executedIn") = "host", _
        strCase & ": routes " & dCompanion("executedIn") & " / " & dHost("executedIn")
    TestAssert Describe(dCompanion) = Describe(dHost), _
        strCase & ": companion [" & Describe(dCompanion) & "] host [" & Describe(dHost) & "]"
End Sub


Private Function Describe(ByVal d As Dictionary) As String
    If d("success") = True Then
        Describe = "value " & d("result")
    ElseIf d("error_pattern") = "temp_module_cleanup_failed" And d.Exists("payloadResult") Then
        ' The host path ran the payload but could not remove its temporary module
        ' afterwards (it cannot when the payload edited another module of the
        ' project); the payload's own value is what is compared.
        Describe = "value " & d("payloadResult")
    Else
        Describe = d("error_pattern") & " " & d("errorNumber")
    End If
End Function


Private Function PrepareLive() As Boolean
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
    m_strFixtures = BuildPath2(m_strFixtures, "syscmd")
    VerifyPath m_strFixtures & PathSep
    PrepareLive = FSO.FileExists(m_strAddInCopy) And FSO.FileExists(m_strCompanion)
    TestAssert PrepareLive, "live fixtures not ready"
End Function


'---------------------------------------------------------------------------------------
' Procedure : OpenHostInstance
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : A disposable instance whose current database is a compiled fixture host:
'           : modules modOpen, modDirty and modNever, a form frmHostOnly and a table
'           : tblT.
'---------------------------------------------------------------------------------------
'
Private Function OpenHostInstance(ByRef oApp As Object) As Boolean
    Dim strError As String
    If Not PrepareLive() Then Exit Function
    If Not modTestLiveSession.AcquireLiveHost("syscmd", oApp, strError) Then
        TestAssert False, "could not acquire the run's live session: " & strError
        Exit Function
    End If
    OpenHostInstance = BuildHost(oApp)
    If Not OpenHostInstance Then CloseInstance oApp
End Function


Private Function BuildHost(ByVal oApp As Object) As Boolean
    Dim varModule As Variant
    Dim strBas As String
    Dim objForm As Object
    Dim strFormName As String
    On Error GoTo Failed
    For Each varModule In Array("modOpen", "modDirty", "modNever")
        strBas = BuildPath2(m_strFixtures, varModule & ".bas")
        WriteFile "Attribute VB_Name = """ & varModule & """" & vbCrLf & _
            "Option Compare Database" & vbCrLf & "Option Explicit" & vbCrLf & vbCrLf & _
            "Public Function Ping_" & varModule & "() As Long" & vbCrLf & "    Ping_" & varModule & " = 1" & vbCrLf & _
            "End Function" & vbCrLf, strBas, "us-ascii"
        oApp.LoadFromText acModule, varModule, strBas
    Next varModule
    oApp.CurrentDb.Execute "CREATE TABLE tblT (v TEXT(20))"
    Set objForm = oApp.CreateForm
    strFormName = objForm.Name
    Set objForm = Nothing
    oApp.DoCmd.Close acForm, strFormName, acSaveYes
    oApp.DoCmd.Rename "frmHostOnly", acForm, strFormName
    ' The host by its file: in a shared instance it need not be the first project.
    Set oApp.VBE.ActiveVBProject = HostProject(oApp)
    oApp.DoCmd.RunCommand acCmdCompileAndSaveAllModules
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


Private Function Probe(ByVal oApp As Object, ByVal strRoute As String, ByVal strCode As String, _
    ByRef d As Dictionary) As Boolean
    Dim strJson As String
    Dim strErr As String
    Dim lngErr As Long
    lngErr = modTestDisposableAccess.RunInLibrary(oApp, m_strAddInCopy, "RoutingProbe", _
        m_strCompanion & "|" & strRoute & "|" & strCode, strJson, strErr)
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
