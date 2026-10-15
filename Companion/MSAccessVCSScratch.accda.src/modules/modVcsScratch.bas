Attribute VB_Name = "modVcsScratch"
'---------------------------------------------------------------------------------------
' Module    : modVcsScratch
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : The one module of the scratch companion. The body of MCP_TempFunction is
'           : replaced before every call and blanked after it; nothing else here
'           : changes at run time. The name is the one RunVBA has always documented:
'           : agents assign their result to MCP_TempFunction.
'           :
'           : CODE WRITTEN HERE READS AS IF IT WERE IN THE USER'S DATABASE. While a
'           : payload runs, this project holds a reference to that database, so its
'           : public procedures, variables, constants, enums and types compile here.
'           : CodeProject and CodeDb are answered below with the user's database for
'           : the same reason: written in a module of that database, they would mean
'           : it, not this library. So is SysCmd's object state for a MODULE -- the
'           : one SysCmd answer that, asked from a library, is about the library.
'           :
'           : KEEP IT THIS SMALL. Every public name here is seen BEFORE the user's when
'           : a payload is compiled, so a new procedure could hide one of theirs. Do
'           : not add database objects to this file either: code running in a library
'           : finds the library's objects first.
'---------------------------------------------------------------------------------------
Option Compare Database
Option Explicit

' What the last payload raised, recorded by the wrapper written into
' MCP_TempFunction before it clears Err; read through VcsScratchError.
Private m_lngErrNumber As Long
Private m_strErrDescription As String
Private m_lngErrLine As Long


'---------------------------------------------------------------------------------------
' Procedure : VcsScratchPing
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : Answers "pong": proof that this library loads and its code is allowed to
'           : run. Named so it cannot plausibly hide a procedure of the user's.
'---------------------------------------------------------------------------------------
'
Public Function VcsScratchPing() As String
    VcsScratchPing = "pong"
End Function


'---------------------------------------------------------------------------------------
' Procedure : MCP_TempFunction
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : Replaced before every call with the agent's code, wrapped so that any
'           : error is recorded and cleared, and blanked after it. Empty when nothing
'           : is running, so invoking it then does nothing.
'---------------------------------------------------------------------------------------
'
Public Function MCP_TempFunction() As Variant
    MCP_TempFunction = Empty
End Function


'---------------------------------------------------------------------------------------
' Procedure : VcsScratchError
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : What the last payload raised: Array(number, description, line), the line
'           : being the 1-based line of the agent's code. Zeros when it raised nothing.
'---------------------------------------------------------------------------------------
'
Public Function VcsScratchError() As Variant
    VcsScratchError = Array(m_lngErrNumber, m_strErrDescription, m_lngErrLine)
End Function


'---------------------------------------------------------------------------------------
' Procedure : CodeProject
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : The user's database, as CodeProject would mean in a module of it.
'           : Application.CodeProject, written in full, still means this library.
'---------------------------------------------------------------------------------------
'
Private Property Get CodeProject() As Object
    Set CodeProject = Application.CurrentProject
End Property


'---------------------------------------------------------------------------------------
' Procedure : CodeDb
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : The user's database, as CodeDb would mean in a module of it.
'---------------------------------------------------------------------------------------
'
Private Function CodeDb() As Object
    Set CodeDb = Application.CurrentDb
End Function

'---------------------------------------------------------------------------------------
' Procedure : SysCmd
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : SysCmd as a module of the user's database would see it. Asked from this
'           : library, the object state of a MODULE answers for the library -- 0 for
'           : every module of theirs, without an error -- so that ONE case is answered
'           : here from the VBE: 0 without a code window; otherwise open, + dirty when
'           : the module has unsaved changes, + new when it was never saved. Measured
'           : against SysCmd run in their database, in every state tried.
'           :
'           : EVERY OTHER CALL IS SYSCMD ITSELF, with exactly the arguments given --
'           : forms, tables, queries, every other action, and its errors. Only an
'           : unqualified SysCmd in the payload comes here; Application.SysCmd does not.
'---------------------------------------------------------------------------------------
'
Private Function SysCmd(ByVal Action As Variant, Optional ByVal Argument2 As Variant, _
    Optional ByVal Argument3 As Variant) As Variant
    If IsNumeric(Action) And Not IsMissing(Argument2) And Not IsMissing(Argument3) Then
        If Action = acSysCmdGetObjectState And IsNumeric(Argument2) Then
            If Argument2 = acModule Then
                SysCmd = VcsScratchModuleState(CStr(Argument3))
                Exit Function
            End If
        End If
    End If
    ' The same number of arguments the caller gave: some actions behave differently
    ' by count, and a missing argument must not arrive as a value.
    If IsMissing(Argument2) Then
        SysCmd = Application.SysCmd(Action)
    ElseIf IsMissing(Argument3) Then
        SysCmd = Application.SysCmd(Action, Argument2)
    Else
        SysCmd = Application.SysCmd(Action, Argument2, Argument3)
    End If
End Function


'---------------------------------------------------------------------------------------
' Procedure : VcsScratchModuleState
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : The object state of a module of the current database, from the VBE: 0
'           : when it has no code window (SysCmd hides unsaved changes then too) or
'           : the database has no such module; otherwise acObjStateOpen, plus
'           : acObjStateDirty when it has unsaved changes, plus acObjStateNew when it
'           : was never saved. Reading these opens nothing and activates nothing.
'---------------------------------------------------------------------------------------
'
Private Function VcsScratchModuleState(ByVal strName As String) As Long
    Dim objProject As Object
    Dim objComponent As Object
    Dim objPane As Object
    Dim objSaved As Object
    Dim blnOpen As Boolean

    On Error Resume Next
    Set objProject = VcsScratchUserProject()
    Set objComponent = objProject.VBComponents(strName)
    ' A name the database does not have is 0, as SysCmd answers -- and no error: the
    ' payload's wrapper would report one left in Err as its own.
    If objComponent Is Nothing Then
        Err.Clear
        Exit Function
    End If
    ' By name and project file, as measured: COM wrappers of one VBE object need not
    ' compare equal with Is.
    For Each objPane In Application.VBE.CodePanes
        If StrComp(objPane.CodeModule.Parent.Name, objComponent.Name, vbTextCompare) = 0 Then
            If StrComp(objPane.CodeModule.Parent.Collection.Parent.FileName, objProject.FileName, vbTextCompare) = 0 Then blnOpen = True
        End If
    Next objPane
    If Not blnOpen Then
        Err.Clear
        Exit Function
    End If
    VcsScratchModuleState = acObjStateOpen
    ' Saved hands back a True of 1, not -1: Not 1 is -2, which is still True, so Not
    ' cannot be used on it -- and neither can = True. Only a comparison with False is safe.
    If objComponent.Saved = False Then VcsScratchModuleState = VcsScratchModuleState + acObjStateDirty
    Set objSaved = CurrentProject.AllModules(objComponent.Name)
    If objSaved Is Nothing Then VcsScratchModuleState = VcsScratchModuleState + acObjStateNew
    Err.Clear
End Function


' The current database's VBA project, found by its file. (Names in this module are seen
' before the user's when a payload compiles, hence the prefix.)
Private Function VcsScratchUserProject() As Object
    Dim objProject As Object
    Dim strFile As String
    On Error Resume Next
    For Each objProject In Application.VBE.VBProjects
        strFile = vbNullString
        strFile = objProject.FileName
        If StrComp(strFile, CurrentProject.FullName, vbTextCompare) = 0 Then
            Set VcsScratchUserProject = objProject
            Exit For
        End If
    Next objProject
    Err.Clear
End Function
