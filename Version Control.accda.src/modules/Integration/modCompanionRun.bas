Attribute VB_Name = "modCompanionRun"
'---------------------------------------------------------------------------------------
' Module    : modCompanionRun
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : Run an agent's VBA in the scratch companion: bind it to the user's
'           : database, write the payload, compile it at the gate, invoke it only if
'           : it compiled, and unbind -- whatever happens in between.
'           :
'           : THE PAYLOAD IS WRITTEN AS IF IT WERE IN THE USER'S DATABASE. The wrapper
'           : is the one the host-module path has always generated -- the agent
'           : assigns its value to MCP_TempFunction, numbered lines give errorLine --
'           : written into the companion's MCP_TempFunction, which holds the error
'           : state it captures.
'           :
'           : THE GATE COMES BEFORE ANY CODE RUNS. A payload that does not compile
'           : raises the compiler's dialog. Raised by the VBE's Compile command, OK
'           : leaves design mode and the companion uncompiled; raised by running
'           : code, the same dialog leaves break mode, the call ends in error 40040
'           : and clearing the break resets the user's module state. So the payload
'           : is compiled first, with the library's observer armed for the gate to
'           : close that dialog, and it is never invoked unless the compile succeeded.
'           :
'           : FROM RUNNING VBA THE COMPILE COMMAND ONLY QUEUES. One DoEvents after it
'           : runs the whole compile, dialog included. DoEvents also lets anything
'           : else that is waiting run, including a second call into this module;
'           : that call is refused (companion_busy) rather than allowed to rewrite a
'           : payload that is being compiled.
'---------------------------------------------------------------------------------------
Option Compare Database
Option Explicit
'@Folder("Integration")

Private Const ModuleName As String = "modCompanionRun"

' The VBE's "Compile <project>" command.
Private Const COMPILE_CONTROL_ID As Long = 578

' How long a stopped observer may take to finish before it is reported unjoined.
Private Const OBSERVER_JOIN_MS As Long = 5000

' The companion's accessor for the error its payload recorded.
Private Const ERROR_PROCEDURE As String = "VcsScratchError"

' True while RunInCompanion is between its first and last line.
Private m_blnBusy As Boolean

' Test seams only (see SetRunVbaRouteForTest, SetCompanionPathForTest).
Private m_strRouteForTest As String
Private m_strCompanionPathForTest As String

' The companion results that mean it could not be USED -- the payload never got as far
' as the gate -- and so may fall back to a temporary module of the user's database.
Private Const UNUSABLE_PATTERNS As String = ",companion_missing,companion_untrusted,companion_name_conflict," & _
    "companion_not_empty,companion_compiled,companion_load_failed,companion_reference_failed," & _
    "companion_gate_unavailable,companion_host_is_addin,"


'---------------------------------------------------------------------------------------
' Procedure : RunInCompanion
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : Run strCode in the companion bound to the current database and return
'           : RunVBA's result fields: success, result, or error, errorNumber,
'           : errorLine and error_pattern (runtime_error, compile_error with
'           : compileError, compileErrorLocation and generatedSource, or a refusal:
'           : companion_busy, companion_gate_unavailable, companion_gate_inconclusive,
'           : or one of the binding's patterns). intMode arms the payload observer as
'           : RunVBA's observed modes do (a nested "observer"); "companion" carries the
'           : binding's diagnostics, the gate's time and the gate observer's report.
'           : strCompanionPath overrides the installed companion (tests).
'---------------------------------------------------------------------------------------
'
Public Function RunInCompanion(ByVal strCode As String, _
    Optional ByVal intMode As eRunVbaMode = ervmNone, _
    Optional ByVal strCompanionPath As String) As Dictionary

    Dim dResult As Dictionary
    Dim dCompanion As Dictionary
    Dim bBinding As clsCompanionBinding
    Dim oGate As Object
    Dim strWrapper As String

    Set dResult = New Dictionary
    Set dCompanion = New Dictionary
    Set RunInCompanion = dResult

    ' Reached again through the gate's DoEvents, a second call would rewrite the
    ' payload the first is compiling. Refused, and the flag left as it is: it
    ' belongs to the call that set it.
    If m_blnBusy Then
        Refuse dResult, "companion_busy", T("Another RunVBA call is already running in the scratch " & _
            "companion. Wait for it to finish, then try again.")
        Set dResult("companion") = dCompanion
        Exit Function
    End If
    m_blnBusy = True

    SuppressErrorBreaks
    LogUnhandledErrors
    On Error GoTo Failed

    ' Without the library there is no observer to close a compile error at the
    ' gate, and that dialog would block this call until someone clicked it.
    If Not CreateGate(oGate) Then
        Refuse dResult, "companion_gate_unavailable", T("The ribbon library (MSAccessVCSLib) could not " & _
            "be created, so the scratch companion's compile check cannot run unattended.")
        GoTo Finish
    End If

    If Len(strCompanionPath) = 0 Then strCompanionPath = m_strCompanionPathForTest
    Set bBinding = New clsCompanionBinding
    If Not bBinding.Bind(, strCompanionPath) Then
        Refuse dResult, bBinding.ErrorPattern, bBinding.Reason
        GoTo Finish
    End If

    strWrapper = CompanionWrapper(strCode)
    WritePayload bBinding, strWrapper

    ' Never invoked unless it compiled: a compile error raised by running code
    ' leaves break mode, ends the call in 40040 and resets the user's state.
    If PassesGate(bBinding, oGate, strWrapper, dResult, dCompanion) Then
        InvokePayload bBinding, oGate, intMode, dResult
    End If

Finish:
    On Error Resume Next
    If Not bBinding Is Nothing Then
        bBinding.Unbind
        Set dCompanion("binding") = bBinding.Diagnostics
        Set bBinding = Nothing
    End If
    Set dResult("companion") = dCompanion
    RestoreErrorBreaks
    m_blnBusy = False
    Err.Clear
    Exit Function

Failed:
    dResult("success") = False
    dResult("error") = Err.Description
    dResult("errorNumber") = CLng(Err.Number)
    dResult("error_pattern") = "unhandled_error"
    Err.Clear
    Resume Finish

End Function


'---------------------------------------------------------------------------------------
' Procedure : CompanionWrapper
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : The MCP_TempFunction written into the companion for strCode: the
'           : numbered lines under On Error Resume Next, the error captured into the
'           : companion's error state, Err cleared before returning. The state is
'           : reset first, so a payload that leaves early cannot report the last
'           : call's error.
'---------------------------------------------------------------------------------------
'
Public Function CompanionWrapper(ByVal strCode As String) As String
    CompanionWrapper = "Public Function MCP_TempFunction() As Variant" & vbCrLf & _
        "    On Error Resume Next" & vbCrLf & _
        "    m_lngErrNumber = 0: m_strErrDescription = vbNullString: m_lngErrLine = 0" & vbCrLf & _
        AddVbaLineNumbers(strCode, "    ") & vbCrLf & _
        "    m_lngErrNumber = Err.Number" & vbCrLf & _
        "    m_strErrDescription = Err.Description" & vbCrLf & _
        "    m_lngErrLine = Erl" & vbCrLf & _
        "    Err.Clear" & vbCrLf & _
        "End Function"
End Function


'---------------------------------------------------------------------------------------
' Procedure : SetCompanionRunBusyForTest
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : Test seam: a call made while another is running can only happen through
'           : DoEvents, which a test cannot arrange; this sets the flag that call sees.
'---------------------------------------------------------------------------------------
'
Public Sub SetCompanionRunBusyForTest(ByVal blnBusy As Boolean)
    m_blnBusy = blnBusy
End Sub



'---------------------------------------------------------------------------------------
' Procedure : RunVbaFallback
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : What RunVBA does with a companion result whose error_pattern is
'           : strPattern: "" keeps it (it ran, or failed in a way a retry elsewhere
'           : would not fix -- a compile error is never retried in the user's module),
'           : "host" runs the call in a temporary module of the user's database
'           : instead, "refuse" returns the companion's reason. Only a companion that
'           : could not be used falls back, and never into a compiled database, where
'           : no module can be added. strRoute is RunVbaRouteForTest's override:
'           : "auto" normally, "companion" forbids the fallback.
'---------------------------------------------------------------------------------------
'
Public Function RunVbaFallback(ByVal strPattern As String, ByVal strRoute As String, _
    ByVal blnHostCompiled As Boolean) As String
    If strRoute = "companion" Then Exit Function
    If Len(strPattern) = 0 Then Exit Function
    If InStr(1, UNUSABLE_PATTERNS, "," & strPattern & ",", vbTextCompare) = 0 Then Exit Function
    RunVbaFallback = IIf(blnHostCompiled, "refuse", "host")
End Function


'---------------------------------------------------------------------------------------
' Procedure : SetRunVbaRouteForTest / RunVbaRouteForTest
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : Test seam, and nothing else: force RunVBA to run in "host" or
'           : "companion", or "auto" (the default) to let it decide. Deliberately not
'           : an argument of RunVBA -- a parameter on a published API reads as a choice
'           : the caller is meant to make, and where code runs is not the caller's to
'           : choose.
'---------------------------------------------------------------------------------------
'
Public Sub SetRunVbaRouteForTest(ByVal strRoute As String)
    m_strRouteForTest = LCase$(strRoute)
    If m_strRouteForTest = "auto" Then m_strRouteForTest = vbNullString
End Sub
Public Function RunVbaRouteForTest() As String
    RunVbaRouteForTest = IIf(Len(m_strRouteForTest) = 0, "auto", m_strRouteForTest)
End Function


'---------------------------------------------------------------------------------------
' Procedure : SetCompanionPathForTest
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : Test seam: the companion RunInCompanion binds when its caller names
'           : none (RunVBA never does) -- a fixture, or a path with no file to make
'           : the companion unusable. "" restores the installed companion.
'---------------------------------------------------------------------------------------
'
Public Sub SetCompanionPathForTest(ByVal strPath As String)
    m_strCompanionPathForTest = strPath
End Sub

'---------------------------------------------------------------------------------------
' Procedure : CompileGuidance
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : For a compile error on a line naming one of the user's class, form or
'           : report modules -- which code outside their project cannot name or New --
'           : the documented alternative; otherwise "". colHostTypeNames is
'           : HostTypeNames().
'---------------------------------------------------------------------------------------
'
Public Function CompileGuidance(ByVal strLineText As String, ByVal colHostTypeNames As Collection) As String
    Dim varWord As Variant
    Dim varName As Variant
    Dim strWords As String
    Dim lngIndex As Long
    Dim strChar As String

    If colHostTypeNames Is Nothing Then Exit Function
    ' Whole identifiers only: every character that cannot be part of one becomes a
    ' space, so clsHostPrivate never matches clsHostPriv.
    For lngIndex = 1 To Len(strLineText)
        strChar = Mid$(strLineText, lngIndex, 1)
        If strChar Like "[A-Za-z0-9_]" Then strWords = strWords & strChar Else strWords = strWords & " "
    Next lngIndex
    For Each varWord In Split(strWords, " ")
        For Each varName In colHostTypeNames
            If Len(varWord) > 0 And StrComp(varWord, varName, vbTextCompare) = 0 Then
                CompileGuidance = T("{0} is a class, form or report module of your database. Code outside " & _
                    "that database cannot name it as a type or create it with New. Return the object from a " & _
                    "Public function in a standard module of your database and use it As Object, or make the " & _
                    "class PublicNotCreatable and get it from such a function.", var0:=CStr(varName))
                Exit Function
            End If
        Next varName
    Next varWord
End Function


'---------------------------------------------------------------------------------------
' Procedure : HostTypeNames
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : The names of the current database's class, form and report modules.
'           : Empty when they cannot be read (a compiled database).
'---------------------------------------------------------------------------------------
'
Public Function HostTypeNames() As Collection
    Dim colNames As Collection
    Dim objComponent As Object

    Set colNames = New Collection
    Set HostTypeNames = colNames
    On Error Resume Next
    For Each objComponent In CurrentVBProject.VBComponents
        If objComponent.Type = vbext_ct_ClassModule Or objComponent.Type = vbext_ct_Document Then colNames.Add objComponent.Name
    Next objComponent
    Err.Clear
End Function


'---------------------------------------------------------------------------------------
' Procedure : IsCompiledDatabase
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : True when the current database is compiled (.accde / .mde): its project
'           : cannot take a module, so there is no host path to fall back to.
'---------------------------------------------------------------------------------------
'
Public Function IsCompiledDatabase() As Boolean
    On Error Resume Next
    IsCompiledDatabase = (CurrentDb.Properties("MDE").Value = "T")
    Err.Clear
End Function

'---------------------------------------------------------------------------------------
' Procedure : PassesGate
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : Compile the companion with the VBE's Compile command, the observer armed
'           : for the gate. From running VBA the command only queues; the one
'           : DoEvents after it runs the whole compile, dialog included. True when
'           : the companion compiled; otherwise the result says why -- compile_error
'           : with the compiler's text and where it is, or companion_gate_inconclusive
'           : when the command left it uncompiled without a dialog.
'---------------------------------------------------------------------------------------
'
Private Function PassesGate(ByVal bBinding As clsCompanionBinding, ByVal oGate As Object, _
    ByVal strWrapper As String, ByRef dResult As Dictionary, ByRef dCompanion As Dictionary) As Boolean

    Dim objPrevious As Object
    Dim hThread As LongPtr
    Dim sngStart As Single
    Dim blnCompiled As Boolean
    Dim dReport As Dictionary
    Dim dLocation As Dictionary

    Set objPrevious = ActiveProject()
    Set VBE.ActiveVBProject = bBinding.CompanionProject

    hThread = oGate.ArmCompileGate(modInstall.GetThisProcessId(), Application.hWndAccessApp)
    sngStart = Timer
    VBE.CommandBars.FindControl(Id:=COMPILE_CONTROL_ID).Execute
    DoEvents
    dCompanion("gateMs") = ElapsedMs(sngStart)

    ' Where the VBE points, read before anything changes the active project: after
    ' a compile error it shows the module and line of the error.
    Set dLocation = CompileErrorLocation(bBinding)

    ' The compile may have left the host active (an error in the host's code).
    Set VBE.ActiveVBProject = bBinding.CompanionProject
    blnCompiled = Not VBE.CommandBars.FindControl(Id:=COMPILE_CONTROL_ID).Enabled

    Set dReport = StopObserver(oGate, hThread)
    Set dCompanion("gate") = dReport
    RestoreActiveProject objPrevious

    If blnCompiled Then
        PassesGate = True
    ElseIf dReport("wedged") Then
        dResult("success") = False
        dResult("error_pattern") = "compile_error"
        dResult("compileError") = CStr(dReport("dialog_text"))
        Set dResult("compileErrorLocation") = dLocation
        ' As the host path reports it: the options the payload compiles under -- the
        ' companion's module declares both -- then the procedure written.
        dResult("generatedSource") = "Option Compare Database" & vbCrLf & "Option Explicit" & vbCrLf & vbCrLf & strWrapper
    Else
        Refuse dResult, "companion_gate_inconclusive", T("The scratch companion was not compiled by the " & _
            "compile check, and no compile error was reported. The code was not run.")
    End If

End Function


'---------------------------------------------------------------------------------------
' Procedure : InvokePayload
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : Run the compiled payload by the companion's path, the observer armed per
'           : intMode exactly as RunVBA's observed modes arm it, and record the value,
'           : or the error the wrapper captured.
'---------------------------------------------------------------------------------------
'
Private Sub InvokePayload(ByVal bBinding As clsCompanionBinding, ByVal oGate As Object, _
    ByVal intMode As eRunVbaMode, ByRef dResult As Dictionary)

    Dim hThread As LongPtr
    Dim varReturn As Variant
    Dim varError As Variant
    Dim lngRunError As Long
    Dim strRunError As String

    If intMode <> ervmNone Then
        hThread = oGate.ArmObserver(modInstall.GetThisProcessId(), Application.hWndAccessApp, _
            (intMode = ervmAttemptAutoDismiss))
    End If

    On Error Resume Next
    varReturn = Application.Run(bBinding.RunPath(bBinding.PayloadProcedure))
    lngRunError = Err.Number
    strRunError = Err.Description
    Err.Clear
    varError = Application.Run(bBinding.RunPath(ERROR_PROCEDURE))
    If Err.Number <> 0 And lngRunError = 0 Then
        lngRunError = Err.Number
        strRunError = Err.Description
    End If
    Err.Clear
    On Error GoTo 0

    If intMode <> ervmNone Then Set dResult("observer") = StopObserver(oGate, hThread)

    If lngRunError <> 0 Then
        dResult("success") = False
        dResult("error_pattern") = "invoke_failed"
        dResult("error") = strRunError
        dResult("errorNumber") = lngRunError
    Else
        ' It ran. Assigned nothing (Empty or Null) is not the same answer as an
        ' empty string, and the result alone cannot tell them apart.
        dResult("returnedNothing") = (IsEmpty(varReturn) Or IsNull(varReturn))
        If varError(0) <> 0 Then
            ' It compiled and ran; something inside it raised.
            dResult("success") = False
            dResult("error_pattern") = "runtime_error"
            dResult("error") = varError(1)
            dResult("errorNumber") = varError(0)
            If varError(2) > 0 Then dResult("errorLine") = varError(2)
        Else
            dResult("success") = True
            If dResult("returnedNothing") Then
                dResult("result") = vbNullString
            Else
                dResult("result") = CStr(varReturn)
            End If
        End If
    End If

End Sub


'---------------------------------------------------------------------------------------
' Procedure : CompileErrorLocation
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : Where the VBE points after a compile error: project, module, line and its
'           : text, inHost when it is not the companion, and agentLine -- the line of
'           : the agent's code -- when it is in the payload.
'---------------------------------------------------------------------------------------
'
Private Function CompileErrorLocation(ByVal bBinding As clsCompanionBinding) As Dictionary

    Dim dLocation As Dictionary
    Dim objModule As Object
    Dim strFile As String
    Dim lngStartLine As Long
    Dim lngStartColumn As Long
    Dim lngEndLine As Long
    Dim lngEndColumn As Long
    Dim strText As String

    Set dLocation = New Dictionary
    Set CompileErrorLocation = dLocation
    On Error Resume Next
    Set objModule = VBE.ActiveCodePane.CodeModule
    If objModule Is Nothing Then Exit Function
    dLocation("project") = objModule.Parent.Collection.Parent.Name
    dLocation("module") = objModule.Parent.Name
    strFile = objModule.Parent.Collection.Parent.FileName
    dLocation("inHost") = (StrComp(strFile, bBinding.CompanionProject.FileName, vbTextCompare) <> 0)
    VBE.ActiveCodePane.GetSelection lngStartLine, lngStartColumn, lngEndLine, lngEndColumn
    If lngStartLine > 0 Then
        strText = Trim$(objModule.Lines(lngStartLine, 1))
        dLocation("line") = lngStartLine
        dLocation("text") = strText
        ' The wrapper numbers every line of the agent's code with its ordinal.
        If Not dLocation("inHost") And Val(strText) > 0 Then dLocation("agentLine") = CLng(Val(strText))
    End If
    Err.Clear

End Function


' Write the wrapper over the payload procedure, leaving the comment block above it.
Private Sub WritePayload(ByVal bBinding As clsCompanionBinding, ByVal strWrapper As String)

    Dim objModule As Object
    Dim lngBody As Long
    Dim lngEnd As Long

    Set objModule = bBinding.CompanionProject.VBComponents(bBinding.ScratchModuleName).CodeModule
    lngBody = objModule.ProcBodyLine(bBinding.PayloadProcedure, 0)
    lngEnd = objModule.ProcStartLine(bBinding.PayloadProcedure, 0) + objModule.ProcCountLines(bBinding.PayloadProcedure, 0) - 1
    Do While lngEnd > lngBody And Len(Trim$(objModule.Lines(lngEnd, 1))) = 0
        lngEnd = lngEnd - 1
    Loop
    objModule.DeleteLines lngBody, lngEnd - lngBody + 1
    objModule.InsertLines lngBody, strWrapper

End Sub


Private Function CreateGate(ByRef oGate As Object) As Boolean
    On Error Resume Next
    Set oGate = CreateObject("MSAccessVCSLib.JobWait")
    CreateGate = (Err.Number = 0 And Not oGate Is Nothing)
    Err.Clear
End Function


' Stop and join the observer, then its report; a failure to stop is reported, never raised.
Private Function StopObserver(ByVal oGate As Object, ByVal hThread As LongPtr) As Dictionary
    Dim blnJoined As Boolean
    Dim dReport As Dictionary
    On Error Resume Next
    blnJoined = oGate.DisarmObserver(hThread, OBSERVER_JOIN_MS)
    Set dReport = ParseJson(oGate.ObserverReportJson())
    If dReport Is Nothing Then Set dReport = New Dictionary
    dReport("thread_joined") = blnJoined
    Set StopObserver = dReport
    Err.Clear
End Function


Private Function ActiveProject() As Object
    On Error Resume Next
    Set ActiveProject = VBE.ActiveVBProject
    Err.Clear
End Function


Private Sub RestoreActiveProject(ByVal objProject As Object)
    On Error Resume Next
    If Not objProject Is Nothing Then Set VBE.ActiveVBProject = objProject
    Err.Clear
End Sub


Private Sub Refuse(ByRef dResult As Dictionary, ByVal strPattern As String, ByVal strReason As String)
    dResult("success") = False
    dResult("error_pattern") = strPattern
    dResult("error") = strReason
End Sub


Private Function ElapsedMs(ByVal sngStart As Single) As Long
    Dim sngElapsed As Single
    sngElapsed = Timer - sngStart
    If sngElapsed < 0 Then sngElapsed = sngElapsed + 86400     ' past midnight
    ElapsedMs = CLng(sngElapsed * 1000)
End Function
