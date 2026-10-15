Attribute VB_Name = "modTestCompanionLive"
'---------------------------------------------------------------------------------------
' Module    : modTestCompanionLive
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : Test plumbing for the live binding tests. Those run a disposable Access
'           : instance with a fixture database as its CURRENT database -- binding needs
'           : a real host, and in the session running the tests the current database
'           : is the add-in itself -- and call CompanionBindingProbe there through a
'           : copy of this add-in, loaded by its path. The probe binds, runs payloads,
'           : unbinds, and reports what it saw as JSON for the test to assert on.
'           :
'           : Payloads are written here directly into the companion's module: writing
'           : and running them for real is not what these tests are about.
'---------------------------------------------------------------------------------------
Option Compare Database
Option Explicit
'@Folder("Tests.Infrastructure")

Private Const ModuleName As String = "modTestCompanionLive"


'---------------------------------------------------------------------------------------
' Procedure : CompanionBindingProbe
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : strSpec is "<scenario>|<companion path>". Scenarios:
'           :   canary   bind, read the host's live state, unbind
'           :   full     canary, plus the built-in-name case (the fixture host defines
'           :            its own Round) and the module-qualified call that reaches it
'           :   release  bind, run, then release the binding WITHOUT calling Unbind
'           :   projects how many loaded projects are the current database
'---------------------------------------------------------------------------------------
'
Public Function CompanionBindingProbe(ByVal strSpec As String) As String

    Dim varParts As Variant
    Dim dResult As Dictionary
    Dim strCompanion As String

    Set dResult = New Dictionary
    varParts = Split(strSpec, "|")
    dResult("scenario") = varParts(0)
    dResult("host") = CurrentProject.FullName
    If UBound(varParts) >= 1 Then strCompanion = varParts(1)

    Select Case varParts(0)
        Case "canary":      ProbeBindRunUnbind strCompanion, False, dResult
        Case "full":        ProbeBindRunUnbind strCompanion, True, dResult
        Case "release":     ProbeRelease strCompanion, dResult
        Case "projects":    dResult("hostCopies") = CopiesOf(CurrentProject.FullName)
        Case Else:          dResult("error") = "unknown scenario: " & varParts(0)
    End Select
    dResult("hostCopies") = CopiesOf(CurrentProject.FullName)
    CompanionBindingProbe = ConvertToJson(dResult)

End Function


'---------------------------------------------------------------------------------------
' Procedure : CompanionRunProbe
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : strSpec is "<companion path>|<agent code>" (the code may itself contain
'           : "|"). Runs the code through modCompanionRun.RunInCompanion against the
'           : current database, unobserved, and returns its result as JSON; a probe
'           : that could not produce one says so in probeError.
'---------------------------------------------------------------------------------------
'
Public Function CompanionRunProbe(ByVal strSpec As String) As String

    Dim lngSplit As Long
    Dim dResult As Dictionary

    On Error GoTo Failed
    lngSplit = InStr(1, strSpec, "|")
    Set dResult = modCompanionRun.RunInCompanion(Mid$(strSpec, lngSplit + 1), ervmNone, Left$(strSpec, lngSplit - 1))
    If dResult Is Nothing Then
        CompanionRunProbe = "{""probeError"":""RunInCompanion returned nothing""}"
    Else
        CompanionRunProbe = ConvertToJson(dResult)
    End If
    Exit Function

Failed:
    CompanionRunProbe = "{""probeError"":" & ConvertToJson(Err.Number & " " & Err.Description) & "}"
    Err.Clear

End Function

'---------------------------------------------------------------------------------------
' Procedure : RoutingProbe
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : strSpec is "<companion path>|<route>|<agent code>". Calls RunVBA as any
'           : caller does, with the companion it binds pointed at that path (a fixture,
'           : or a path with no file) and the route seam set ("auto", "host" or
'           : "companion"), and returns RunVBA's JSON. Both seams are reset after.
'---------------------------------------------------------------------------------------
'
Public Function RoutingProbe(ByVal strSpec As String) As String

    Dim varParts As Variant

    On Error GoTo Failed
    varParts = Split(strSpec, "|", 3)
    modCompanionRun.SetCompanionPathForTest varParts(0)
    modCompanionRun.SetRunVbaRouteForTest varParts(1)
    ' A fixture host starts with RunVBA disabled, as any database does; this is the
    ' disposable instance's own session, so enabling it here touches nothing else.
    Options.McpAllowRunVBA = True
    RoutingProbe = VCS.RunVBA(varParts(2))
    modCompanionRun.SetCompanionPathForTest vbNullString
    modCompanionRun.SetRunVbaRouteForTest "auto"
    Exit Function

Failed:
    RoutingProbe = "{""probeError"":" & ConvertToJson(Err.Number & " " & Err.Description) & "}"
    Err.Clear
    modCompanionRun.SetCompanionPathForTest vbNullString
    modCompanionRun.SetRunVbaRouteForTest "auto"

End Function

'---------------------------------------------------------------------------------------
' Procedure : DispatchProbe
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : strSpec is "<companion path>|<agent code>". Dispatches a run_vba job from
'           : this instance, as any caller does, with the companion the job's RunVBA
'           : binds pointed at that path, and returns DispatchVba's JSON. The seam is NOT
'           : reset here: the job's RunVBA runs later, in this instance, and must find it.
'---------------------------------------------------------------------------------------
'
Public Function DispatchProbe(ByVal strSpec As String) As String

    Dim varParts As Variant

    On Error GoTo Failed
    varParts = Split(strSpec, "|", 2)
    modCompanionRun.SetCompanionPathForTest varParts(0)
    ' As in RoutingProbe: a fixture host starts with RunVBA disabled, and this is the
    ' disposable instance's own session.
    Options.McpAllowRunVBA = True
    DispatchProbe = VCS.DispatchVba("run_vba", varParts(1))
    Exit Function

Failed:
    DispatchProbe = "{""success"":false,""probeError"":" & ConvertToJson(Err.Number & " " & Err.Description) & "}"
    Err.Clear

End Function

'---------------------------------------------------------------------------------------
' Procedure : ResetLiveProbe
' Author    : bclothier
' Date      : 10/13/2026
' Purpose   : Put this copy of the add-in back to where a fresh instance would have it, for
'           : the next test sharing the instance: the route and companion seams, the
'           : companion busy flag, and the cached options and index (both reload from the
'           : current database on next use). Returns "reset", or the error.
'---------------------------------------------------------------------------------------
'
Public Function ResetLiveProbe(Optional ByVal strUnused As String) As String

    On Error GoTo Failed
    modCompanionRun.SetRunVbaRouteForTest "auto"
    modCompanionRun.SetCompanionPathForTest vbNullString
    modCompanionRun.SetCompanionRunBusyForTest False
    ' Both reload from the current database on next use -- the new host's, not the last.
    Set Options = Nothing
    Set VCSIndex = Nothing
    ResetLiveProbe = "reset"
    Exit Function

Failed:
    ResetLiveProbe = Err.Number & " " & Err.Description
    Err.Clear

End Function


Private Sub ProbeBindRunUnbind(ByVal strCompanion As String, ByVal blnFull As Boolean, ByRef dResult As Dictionary)

    Dim b As clsCompanionBinding

    Set b = New clsCompanionBinding
    dResult("bound") = b.Bind(, strCompanion)
    dResult("errorPattern") = b.ErrorPattern
    dResult("reason") = b.Reason
    dResult("companionLoaded") = Not (ProjectByFile(strCompanion) Is Nothing)
    If Not dResult("bound") Then Exit Sub

    dResult("hostReferences") = ReferenceNames(ProjectByFile(CurrentProject.FullName), vbNullString)
    dResult("companionReferences") = ReferenceNames(b.CompanionProject, CurrentProject.FullName)
    dResult("hostReferenceWhileBound") = HasReferenceTo(b.CompanionProject, CurrentProject.FullName)
    dResult("canary") = RunPayload(b, b.PayloadProcedure & " = GetCanary()")
    If blnFull Then
        dResult("bareRound") = RunPayload(b, b.PayloadProcedure & " = Round(2.5)")
        dResult("qualifiedRound") = RunPayload(b, b.PayloadProcedure & " = modHost.Round(2.5)")
    End If
    b.Unbind
    dResult("hostReferenceAfterUnbind") = HasReferenceTo(ProjectByFile(strCompanion), CurrentProject.FullName)
    Set dResult("diagnostics") = b.Diagnostics

End Sub


Private Sub ProbeRelease(ByVal strCompanion As String, ByRef dResult As Dictionary)

    Dim b As clsCompanionBinding

    Set b = New clsCompanionBinding
    dResult("bound") = b.Bind(, strCompanion)
    dResult("errorPattern") = b.ErrorPattern
    If Not dResult("bound") Then Exit Sub
    dResult("canary") = RunPayload(b, b.PayloadProcedure & " = GetCanary()")
    ' Released without Unbind: the binding's own clean-up must remove the reference.
    Set b = Nothing
    dResult("hostReferenceAfterRelease") = HasReferenceTo(ProjectByFile(strCompanion), CurrentProject.FullName)

End Sub


'---------------------------------------------------------------------------------------
' Procedure : RunPayload
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : Replace the payload procedure's body with one line, run it, and return
'           : its value -- or "ERR <number>: <description>".
'---------------------------------------------------------------------------------------
'
Private Function RunPayload(ByVal b As clsCompanionBinding, ByVal strLine As String) As String

    Dim objModule As Object
    Dim lngStart As Long
    Dim lngCount As Long
    Dim varValue As Variant

    On Error GoTo Failed
    Set objModule = b.CompanionProject.VBComponents(b.ScratchModuleName).CodeModule
    lngStart = objModule.ProcStartLine(b.PayloadProcedure, 0)
    lngCount = objModule.ProcCountLines(b.PayloadProcedure, 0)
    objModule.DeleteLines lngStart, lngCount
    objModule.InsertLines lngStart, "Public Function " & b.PayloadProcedure & "() As Variant" & vbCrLf & _
        "    " & strLine & vbCrLf & "End Function"
    varValue = Application.Run(b.RunPath(b.PayloadProcedure))
    RunPayload = CStr(varValue)
    Exit Function

Failed:
    RunPayload = "ERR " & Err.Number & ": " & Err.Description
    Err.Clear

End Function


Private Function ProjectByFile(ByVal strFile As String) As Object
    Dim lngIndex As Long
    For lngIndex = 1 To VBE.VBProjects.Count
        If StrComp(ProjectFile(lngIndex), strFile, vbTextCompare) = 0 Then
            Set ProjectByFile = VBE.VBProjects(lngIndex)
            Exit Function
        End If
    Next lngIndex
End Function


Private Function CopiesOf(ByVal strFile As String) As Long
    Dim lngIndex As Long
    For lngIndex = 1 To VBE.VBProjects.Count
        If StrComp(ProjectFile(lngIndex), strFile, vbTextCompare) = 0 Then CopiesOf = CopiesOf + 1
    Next lngIndex
End Function


Private Function ProjectFile(ByVal lngIndex As Long) As String
    On Error Resume Next
    ProjectFile = VBE.VBProjects(lngIndex).FileName
    Err.Clear
End Function


'---------------------------------------------------------------------------------------
' Procedure : ReferenceNames
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : A project's non-built-in reference names in order, comma-separated,
'           : leaving out any reference to strExclude.
'---------------------------------------------------------------------------------------
'
Private Function ReferenceNames(ByVal objProject As Object, ByVal strExclude As String) As String
    Dim lngIndex As Long
    Dim strPath As String
    If objProject Is Nothing Then Exit Function
    For lngIndex = 1 To objProject.References.Count
        If Not objProject.References(lngIndex).BuiltIn Then
            strPath = ReferencePath(objProject, lngIndex)
            If StrComp(strPath, strExclude, vbTextCompare) <> 0 Then
                If Len(ReferenceNames) > 0 Then ReferenceNames = ReferenceNames & ","
                ReferenceNames = ReferenceNames & objProject.References(lngIndex).Name
            End If
        End If
    Next lngIndex
End Function


Private Function HasReferenceTo(ByVal objProject As Object, ByVal strFile As String) As Boolean
    Dim lngIndex As Long
    If objProject Is Nothing Then Exit Function
    For lngIndex = 1 To objProject.References.Count
        If StrComp(ReferencePath(objProject, lngIndex), strFile, vbTextCompare) = 0 Then HasReferenceTo = True
    Next lngIndex
End Function


Private Function ReferencePath(ByVal objProject As Object, ByVal lngIndex As Long) As String
    On Error Resume Next
    ReferencePath = objProject.References(lngIndex).FullPath
    Err.Clear
End Function
