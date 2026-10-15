VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsCompanionBinding"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'---------------------------------------------------------------------------------------
' Module    : clsCompanionBinding
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : Binds the scratch companion to the user's database for ONE call, and
'           : unbinds it afterwards, whatever happened in between.
'           :
'           : BINDING is what lets code written as if it were in the user's database
'           : compile in the companion: the companion takes the user's database's
'           : library references, in the same order, and a reference to the database
'           : itself -- through which that database's public procedures, variables,
'           : constants, enums and types are reached in the SAME running instance,
'           : with its current state.
'           :
'           : ONLY THE CURRENT DATABASE can be bound. Referencing any other database
'           : would load it as a library, which then stays loaded until Access closes.
'           : The add-in's own file is refused too: its project is the one executing
'           : this code. Both are refused before anything is loaded; the companion's
'           : own state (CompanionStatus) is checked after them.
'           :
'           : UNBINDING IS NOT OPTIONAL. A reference left in place keeps the user's
'           : project loaded after they close their database; reopening it then loads
'           : a SECOND copy of their project, after which code in the companion can
'           : no longer even be written. The reference therefore lives for one call:
'           : added by Bind, removed by Unbind -- which also runs when this object is
'           : released, so an error between the two cannot leave it behind. The
'           : payload is blanked before the reference goes: removing a reference that
'           : code still names is the slow case.
'           :
'           : ONE THING BINDING CANNOT MATCH. The reference to the user's database is
'           : added after the built-in VBA and Access libraries, which cannot be moved.
'           : A procedure of theirs that shares a name with a built-in one -- a custom
'           : Round, say -- is therefore found AFTER the built-in when called by its
'           : bare name from the companion, where in their own module it would be
'           : found first. Qualifying it with its module (modMath.Round) reaches theirs.
'---------------------------------------------------------------------------------------
Option Compare Database
Option Explicit
'@Folder("Integration")

Private Const ModuleName As String = "clsCompanionBinding"

' Positions in the arrays ReferenceList returns.
Private Const REF_NAME As Long = 0
Private Const REF_GUID As Long = 1
Private Const REF_MAJOR As Long = 2
Private Const REF_MINOR As Long = 3
Private Const REF_PATH As Long = 4

Private Type udtThis
    strHostPath As String
    strCompanionPath As String
    objCompanion As Object
    blnBound As Boolean
    blnHostReferenced As Boolean
    strErrorPattern As String
    strReason As String
    dDiagnostics As Dictionary
End Type
Private this As udtThis


' The companion's one module and its procedures.
Public Property Get ScratchModuleName() As String
    ScratchModuleName = "modVcsScratch"
End Property
Public Property Get PayloadProcedure() As String
    PayloadProcedure = "MCP_TempFunction"
End Property
Public Property Get PingProcedure() As String
    PingProcedure = "VcsScratchPing"
End Property


Private Sub Class_Initialize()
    this.strCompanionPath = modCompanion.InstalledCompanionPath
    ResetDiagnostics
End Sub


'---------------------------------------------------------------------------------------
' Procedure : Bind
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : Make the companion ready to compile code written for strHostPath (the
'           : current database by default): load it if it is not loaded, require
'           : CompanionStatus to be ready, bring its library references into line with
'           : the host's, and add a reference to the host. Returns True when bound;
'           : otherwise False, with ErrorPattern and Reason saying why, and nothing
'           : left referencing the host.
'           :
'           : Checked in this order, the first two before anything is loaded: the host
'           : is the current database (companion_host_not_current), the host is not
'           : the add-in (companion_host_is_addin), the companion is ready (one of
'           : CompanionStatus's patterns). Then companion_load_failed or
'           : companion_reference_failed if loading or referencing fails.
'---------------------------------------------------------------------------------------
'
Public Function Bind(Optional ByVal strHostPath As String, _
    Optional ByVal strCompanionPath As String) As Boolean

    Dim sngStart As Single
    Dim intStatus As eCompanionStatus
    Dim strReason As String

    If this.blnBound Or this.blnHostReferenced Then Unbind
    sngStart = Timer
    ResetDiagnostics
    this.strErrorPattern = vbNullString
    this.strReason = vbNullString
    Set this.objCompanion = Nothing

    If Len(strHostPath) = 0 Then strHostPath = CurrentProject.FullName
    If Len(strCompanionPath) = 0 Then strCompanionPath = modCompanion.InstalledCompanionPath
    this.strHostPath = strHostPath
    this.strCompanionPath = strCompanionPath

    If StrComp(strHostPath, CurrentProject.FullName, vbTextCompare) <> 0 Then
        Refuse "companion_host_not_current", T("{0} is not the database open in Access ({1}). " & _
            "Code can only be run against the current database.", _
            var0:=strHostPath, var1:=CurrentProject.FullName)
    ElseIf StrComp(strHostPath, CodeProject.FullName, vbTextCompare) = 0 Then
        Refuse "companion_host_is_addin", T("{0} is the version control add-in itself. " & _
            "Open the database to run code against, then try again.", var0:=strHostPath)
    Else
        intStatus = modCompanion.CompanionStatus(strCompanionPath, strReason)
        If intStatus <> ecsReady Then
            Refuse modCompanion.CompanionErrorPattern(intStatus), strReason
        ElseIf LoadCompanion Then
            If MirrorReferences Then
                If AddHostReference Then this.blnBound = True
            End If
        End If
    End If

    ' Half way is never left behind: a failure after the reference was added removes it.
    If Not this.blnBound And this.blnHostReferenced Then RemoveHostReference
    If Not this.blnBound Then Set this.objCompanion = Nothing
    this.dDiagnostics("bindMs") = ElapsedMs(sngStart)
    Bind = this.blnBound

End Function


'---------------------------------------------------------------------------------------
' Procedure : Unbind
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : Blank the payload, then remove the reference to the host. Safe to call
'           : when not bound, and more than once; never raises, since it also runs
'           : when the binding is released. Library references mirrored from the
'           : host are left in place: they do not hold the host's project open, and
'           : the next call to the same host would only add them again.
'---------------------------------------------------------------------------------------
'
Public Sub Unbind()

    Dim sngStart As Single

    If Not (this.blnBound Or this.blnHostReferenced) Then Exit Sub
    sngStart = Timer
    BlankPayload
    RemoveHostReference
    this.blnBound = False
    Set this.objCompanion = Nothing
    If Not this.dDiagnostics Is Nothing Then this.dDiagnostics("unbindMs") = ElapsedMs(sngStart)

End Sub


'---------------------------------------------------------------------------------------
' Procedure : IsBound
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : True between a successful Bind and the next Unbind.
'---------------------------------------------------------------------------------------
'
Public Property Get IsBound() As Boolean
    IsBound = this.blnBound
End Property


'---------------------------------------------------------------------------------------
' Procedure : CompanionProject
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : The companion's VBA project while bound, else Nothing. Found by its file,
'           : never by its name.
'---------------------------------------------------------------------------------------
'
Public Property Get CompanionProject() As Object
    If this.blnBound Then Set CompanionProject = this.objCompanion
End Property


'---------------------------------------------------------------------------------------
' Procedure : RunPath
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : What Application.Run is given to reach a procedure in the companion: its
'           : full path without the extension, followed by "." and the procedure name.
'           : The installed companion's until a Bind names another.
'---------------------------------------------------------------------------------------
'
Public Function RunPath(ByVal strProcedure As String) As String
    RunPath = BuildPath2(FSO.GetParentFolderName(this.strCompanionPath), _
        FSO.GetBaseName(this.strCompanionPath)) & "." & strProcedure
End Function


'---------------------------------------------------------------------------------------
' Procedure : ErrorPattern / Reason
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : Why the last Bind failed: companion_host_not_current,
'           : companion_host_is_addin, one of CompanionStatus's patterns,
'           : companion_load_failed or companion_reference_failed. Empty after a
'           : successful Bind.
'---------------------------------------------------------------------------------------
'
Public Property Get ErrorPattern() As String
    ErrorPattern = this.strErrorPattern
End Property
Public Property Get Reason() As String
    Reason = this.strReason
End Property


'---------------------------------------------------------------------------------------
' Procedure : Diagnostics
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : What the last Bind and Unbind did, for the call's result: loaded (the
'           : companion had to be loaded), referencesChanged (the library references
'           : were brought into line), bindMs, unbindMs. Always has every field.
'---------------------------------------------------------------------------------------
'
Public Property Get Diagnostics() As Dictionary
    Set Diagnostics = this.dDiagnostics
End Property


'---------------------------------------------------------------------------------------
' Procedure : PlanReferences
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : Whether the companion's library references must change to match the
'           : host's, decided from two lists in the shape ReferenceList returns. True
'           : when they differ in any way, ORDER INCLUDED: the order decides which
'           : library a bare type name like Recordset comes from. The host's reference
'           : to the companion, if it ever had one, and the companion's reference to
'           : the host are not part of the comparison.
'           :
'           : A type library is the same reference when its Guid is; its version is
'           : not compared, since Access may register a later minor version than the
'           : one asked for. A reference to another database has no Guid and is the
'           : same when its path is, compared without regard to case.
'---------------------------------------------------------------------------------------
'
Public Function PlanReferences(ByVal colHost As Collection, ByVal colCompanion As Collection, _
    ByVal strHostPath As String, ByVal strCompanionPath As String) As Boolean

    Dim colA As Collection
    Dim colB As Collection
    Dim lngIndex As Long

    Set colA = Libraries(colHost, strHostPath, strCompanionPath)
    Set colB = Libraries(colCompanion, strHostPath, strCompanionPath)

    If colA.Count <> colB.Count Then
        PlanReferences = True
        Exit Function
    End If
    For lngIndex = 1 To colA.Count
        If Not SameReference(colA(lngIndex), colB(lngIndex)) Then
            PlanReferences = True
            Exit Function
        End If
    Next lngIndex

End Function


'---------------------------------------------------------------------------------------
' Procedure : ReferenceList
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : A project's non-built-in references in priority order, each as
'           : Array(Name, Guid, Major, Minor, FullPath). A reference to another
'           : database has no Guid and is identified by its FullPath. Empty for
'           : Nothing.
'---------------------------------------------------------------------------------------
'
Public Function ReferenceList(ByVal objProject As Object) As Collection

    Dim colList As Collection
    Dim objRef As Object

    Set colList = New Collection
    If Not objProject Is Nothing Then
        For Each objRef In objProject.References
            If Not objRef.BuiltIn Then
                colList.Add Array(objRef.Name, SafeGuid(objRef), objRef.Major, objRef.Minor, SafePath(objRef))
            End If
        Next objRef
    End If
    Set ReferenceList = colList

End Function


'---------------------------------------------------------------------------------------
' Procedure : LoadCompanion
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : Find the companion's project by its file, loading it first (by calling its
'           : ping by path) when it is not loaded. False, refused, when it cannot be.
'---------------------------------------------------------------------------------------
'
Private Function LoadCompanion() As Boolean

    Dim strAnswer As String
    Dim strError As String

    Set this.objCompanion = ProjectByFile(this.strCompanionPath)
    If this.objCompanion Is Nothing Then
        this.dDiagnostics("loaded") = True
        strError = TryPing(strAnswer)
        Set this.objCompanion = ProjectByFile(this.strCompanionPath)
        If Len(strError) = 0 And strAnswer <> "pong" Then strError = T("it answered '{0}'", var0:=strAnswer)
        If this.objCompanion Is Nothing And Len(strError) = 0 Then strError = T("no project was loaded from it")
        If Len(strError) > 0 Then
            Refuse "companion_load_failed", T("The scratch companion {0} could not be loaded: {1}", _
                var0:=this.strCompanionPath, var1:=strError)
            Exit Function
        End If
    End If
    LoadCompanion = True

End Function


'---------------------------------------------------------------------------------------
' Procedure : MirrorReferences
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : Give the companion the host's library references, in the host's order,
'           : when PlanReferences says they differ: every non-built-in reference of the
'           : companion is removed, then the host's are added one by one. A host whose
'           : references cannot be read (a compiled database may not show them) is
'           : left as it is.
'---------------------------------------------------------------------------------------
'
Private Function MirrorReferences() As Boolean

    Dim colHost As Collection
    Dim varRef As Variant
    Dim lngIndex As Long
    Dim strStep As String

    If Not ReadHostReferences(colHost) Then
        MirrorReferences = True
        Exit Function
    End If
    If Not PlanReferences(colHost, ReferenceList(this.objCompanion), this.strHostPath, this.strCompanionPath) Then
        MirrorReferences = True
        Exit Function
    End If

    LogUnhandledErrors
    On Error GoTo Failed

    With this.objCompanion.References
        strStep = T("removing the companion's own references")
        For lngIndex = .Count To 1 Step -1
            If Not .Item(lngIndex).BuiltIn Then .Remove .Item(lngIndex)
        Next lngIndex
        For Each varRef In Libraries(colHost, this.strHostPath, this.strCompanionPath)
            strStep = varRef(REF_NAME)
            If Len(varRef(REF_GUID)) > 0 Then
                .AddFromGuid varRef(REF_GUID), varRef(REF_MAJOR), varRef(REF_MINOR)
            Else
                .AddFromFile varRef(REF_PATH)
            End If
        Next varRef
    End With
    this.dDiagnostics("referencesChanged") = True
    MirrorReferences = True
    Exit Function

Failed:
    Refuse "companion_reference_failed", T("The scratch companion could not take the reference {0} " & _
        "from {1}: {2}", var0:=strStep, var1:=this.strHostPath, var2:=Err.Description)
    Err.Clear

End Function


'---------------------------------------------------------------------------------------
' Procedure : AddHostReference
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : Add the reference to the host, last. False, refused, when it fails.
'---------------------------------------------------------------------------------------
'
Private Function AddHostReference() As Boolean

    LogUnhandledErrors
    On Error GoTo Failed

    If Not HasReferenceTo(this.objCompanion, this.strHostPath) Then
        this.objCompanion.References.AddFromFile this.strHostPath
    End If
    this.blnHostReferenced = True
    AddHostReference = True
    Exit Function

Failed:
    Refuse "companion_reference_failed", T("The scratch companion could not reference {0}: {1}", _
        var0:=this.strHostPath, var1:=Err.Description)
    Err.Clear

End Function


'---------------------------------------------------------------------------------------
' Procedure : BlankPayload
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : Put the payload procedure back to its empty body, so nothing in the
'           : companion names the host when its reference is removed.
'---------------------------------------------------------------------------------------
'
Private Sub BlankPayload()

    Dim objModule As Object
    Dim lngBody As Long
    Dim lngEnd As Long

    On Error Resume Next
    If this.objCompanion Is Nothing Then Set this.objCompanion = ProjectByFile(this.strCompanionPath)
    Set objModule = this.objCompanion.VBComponents(ScratchModuleName).CodeModule
    If objModule Is Nothing Then Exit Sub

    ' From the declaration line to End Function, leaving the comment block above it.
    lngBody = objModule.ProcBodyLine(PayloadProcedure, 0)
    lngEnd = objModule.ProcStartLine(PayloadProcedure, 0) + objModule.ProcCountLines(PayloadProcedure, 0) - 1
    Do While lngEnd > lngBody And Len(Trim$(objModule.Lines(lngEnd, 1))) = 0
        lngEnd = lngEnd - 1
    Loop
    If lngBody > 0 And lngEnd >= lngBody Then
        objModule.DeleteLines lngBody, lngEnd - lngBody + 1
        objModule.InsertLines lngBody, "Public Function " & PayloadProcedure & "() As Variant" & vbCrLf & _
            "    " & PayloadProcedure & " = Empty" & vbCrLf & "End Function"
    End If
    Err.Clear

End Sub


'---------------------------------------------------------------------------------------
' Procedure : RemoveHostReference
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : Remove every reference the companion holds to the host. Never raises.
'---------------------------------------------------------------------------------------
'
Private Sub RemoveHostReference()

    Dim objProject As Object
    Dim lngIndex As Long

    On Error Resume Next
    Set objProject = this.objCompanion
    If objProject Is Nothing Then Set objProject = ProjectByFile(this.strCompanionPath)
    If Not objProject Is Nothing Then
        For lngIndex = objProject.References.Count To 1 Step -1
            If StrComp(SafePath(objProject.References(lngIndex)), this.strHostPath, vbTextCompare) = 0 Then
                objProject.References.Remove objProject.References(lngIndex)
            End If
        Next lngIndex
    End If
    this.blnHostReferenced = False
    Err.Clear

End Sub


Private Sub Refuse(ByVal strPattern As String, ByVal strReason As String)
    this.strErrorPattern = strPattern
    this.strReason = strReason
End Sub


Private Sub ResetDiagnostics()
    Set this.dDiagnostics = New Dictionary
    this.dDiagnostics("loaded") = False
    this.dDiagnostics("referencesChanged") = False
    this.dDiagnostics("bindMs") = 0
    this.dDiagnostics("unbindMs") = 0
End Sub


'---------------------------------------------------------------------------------------
' Procedure : Libraries
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : A reference list without any reference to the host or the companion.
'---------------------------------------------------------------------------------------
'
Private Function Libraries(ByVal colList As Collection, ByVal strHostPath As String, _
    ByVal strCompanionPath As String) As Collection

    Dim colLibraries As Collection
    Dim varRef As Variant

    Set colLibraries = New Collection
    If Not colList Is Nothing Then
        For Each varRef In colList
            If StrComp(varRef(REF_PATH), strHostPath, vbTextCompare) <> 0 _
                And StrComp(varRef(REF_PATH), strCompanionPath, vbTextCompare) <> 0 Then
                colLibraries.Add varRef
            End If
        Next varRef
    End If
    Set Libraries = colLibraries

End Function


Private Function SameReference(ByVal varA As Variant, ByVal varB As Variant) As Boolean
    If Len(varA(REF_GUID)) > 0 Or Len(varB(REF_GUID)) > 0 Then
        SameReference = (StrComp(varA(REF_GUID), varB(REF_GUID), vbTextCompare) = 0)
    Else
        SameReference = (StrComp(varA(REF_PATH), varB(REF_PATH), vbTextCompare) = 0)
    End If
End Function


Private Function ReadHostReferences(ByRef colHost As Collection) As Boolean
    On Error Resume Next
    Set colHost = ReferenceList(ProjectByFile(this.strHostPath))
    ReadHostReferences = (Err.Number = 0 And Not colHost Is Nothing)
    Err.Clear
End Function


Private Function TryPing(ByRef strAnswer As String) As String
    On Error Resume Next
    strAnswer = CStr(Application.Run(RunPath(PingProcedure)))
    If Err.Number <> 0 Then TryPing = Err.Number & " " & Err.Description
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


Private Function ProjectFile(ByVal lngIndex As Long) As String
    ' An entry that is not a VBA project raises when asked for its file.
    On Error Resume Next
    ProjectFile = VBE.VBProjects(lngIndex).FileName
    Err.Clear
End Function


Private Function HasReferenceTo(ByVal objProject As Object, ByVal strFile As String) As Boolean
    Dim objRef As Object
    For Each objRef In objProject.References
        If StrComp(SafePath(objRef), strFile, vbTextCompare) = 0 Then
            HasReferenceTo = True
            Exit Function
        End If
    Next objRef
End Function


Private Function SafePath(ByVal objRef As Object) As String
    ' A broken reference raises when asked for its path.
    On Error Resume Next
    SafePath = objRef.FullPath
    Err.Clear
End Function


Private Function SafeGuid(ByVal objRef As Object) As String
    ' A reference to a database has no Guid.
    On Error Resume Next
    SafeGuid = objRef.Guid
    Err.Clear
End Function


Private Function ElapsedMs(ByVal sngStart As Single) As Long
    Dim sngElapsed As Single
    sngElapsed = Timer - sngStart
    If sngElapsed < 0 Then sngElapsed = sngElapsed + 86400     ' past midnight
    ElapsedMs = CLng(sngElapsed * 1000)
End Function


Private Sub Class_Terminate()
    ' The safety net: a binding released without Unbind still unbinds.
    Unbind
End Sub
