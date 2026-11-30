Attribute VB_Name = "modTimer"
'---------------------------------------------------------------------------------------
' Module    : modTimer
' Author    : Adam Waller
' Date      : 12/4/2020
' Purpose   : API timer functions for callbacks
'---------------------------------------------------------------------------------------
Option Compare Database
Option Private Module
Option Explicit
'@Folder("Utility")

' Windows API calls for Timer functionality
Private Declare PtrSafe Function ApiSetTimer Lib "user32" Alias "SetTimer" (ByVal hwnd As LongPtr, ByVal nIDEvent As LongPtr, ByVal uElapse As Long, ByVal lpTimerFunc As LongPtr) As LongPtr
Private Declare PtrSafe Function ApiKillTimer Lib "user32" Alias "KillTimer" (ByVal hwnd As LongPtr, ByVal nIDEvent As LongPtr) As Long

Private Const REG_TIMER_OP_TOKEN As String = "OpToken"

Private m_lngTimerID As LongPtr


'---------------------------------------------------------------------------------------
' Procedure : WinAPITimerCallback
' Author    : Adam Waller
' Date      : 2/25/2022
' Purpose   : Generic callback function to handle timer requests to resume operations.
'---------------------------------------------------------------------------------------
'
Public Sub WinAPITimerCallback()

    Dim strParam1 As String
    Dim strParam2 As String
    Dim strCommand As String
    Dim strOpToken As String
    Dim intMergeFilter As eContainerFilter

    TraceToFile "WinAPITimerCallback: entered"

    ' First, make sure we kill the timer!
    KillTimer
    TraceToFile "WinAPITimerCallback: timer killed"

    ' Read in parameter values
    strCommand = GetSetting(PROJECT_NAME, TimerSection, "Operation")
    strParam1 = GetSetting(PROJECT_NAME, TimerSection, "Param1")
    strParam2 = GetSetting(PROJECT_NAME, TimerSection, "Param2")

    ' Read callback info before clearing (needed for APIAsyncOperation)
    Dim strCallbackInfo As String
    strCallbackInfo = GetSetting(PROJECT_NAME, TimerSection, "CallbackInfo")
    strOpToken = GetSetting(PROJECT_NAME, TimerSection, REG_TIMER_OP_TOKEN)
    MCPDebugLog "WinAPITimerCallback: Command=" & strCommand & ", CallbackInfo length=" & Len(strCallbackInfo)

    ' Clear values from registry (In case an operation sets another timer)
    ClearTimerSection

    ' Now, run the desired operation. Root ownership crosses this boundary in strOpToken,
    ' never in mutable global state: a continuation resumes only the root it was armed
    ' for, and a stale or foreign token resumes nothing.
    Select Case strCommand

        Case "HandleRibbonCommand"
            HandleRibbonCommand strParam1

        Case "Build"
            ' Build from source (full or merge build)
            RunBuildFromContinuation strOpToken, strParam1, CBool(strParam2)

        Case "MergeReset"
            ' Reset the target database's VBA project between the two merge stages, on the
            ' smallest stack available: the call that prepared the database has fully
            ' unwound, and the merge has not started.
            '
            ' The next stage is armed BEFORE the reset on purpose. The reset's teardown
            ' lands asynchronously, so this stack must do nothing afterwards and simply
            ' return to the message loop. (See modBuild.ResetProjectForInPlaceMerge.)
            '
            ' The root is normally already staged by the call that armed this timer. Stage
            ' it here only if it is somehow still running, so the reset's asynchronous
            ' teardown is not mistaken for a canceled operation.
            If Operation.Status = eosRunning Then Operation.DetachRootLease strOpToken
            TraceInPlaceMerge "reset stage: merge timer armed"
            SetTimer "MergeResume", strParam1, strParam2, strOpToken
            ResetProjectForInPlaceMerge

        Case "MergeResume"
            ' Continue a merge build after the database was prepared in place and its VBA
            ' project reset. (See modBuild.PrepareMergeInPlace.)
            intMergeFilter = Val(strParam2)
            RunBuildFromContinuation strOpToken, strParam1, False, intMergeFilter, vbNullString, True

        Case "APIAsyncOperation"
            ' Handle async operation with MCP callbacks
            HandleAPIAsyncOperation strParam1, strParam2, strCallbackInfo

        Case Else
            ' Use the Run command to execute the specified operation with supplied parameters
            If strParam2 <> vbNullString Then
                Application.Run strCommand, strParam1, strParam2
            ElseIf strParam1 <> vbNullString Then
                Application.Run strCommand, strParam1
            Else
                Application.Run strCommand
            End If

    End Select

End Sub


'---------------------------------------------------------------------------------------
' Procedure : SetTimer
' Author    : Adam Waller
' Date      : 2/25/2022
' Purpose   : Set the API timer to trigger the desired operation.
'           : strOpToken carries root ownership to the continuation; pass the token from
'           : the lease that was detached for this handoff. It defaults to the current
'           : root so a timer armed inside an operation resumes that same operation.
'---------------------------------------------------------------------------------------
'
Public Sub SetTimer(strOperation As String, _
    Optional strParam1 As String, Optional strParam2 As String, _
    Optional strOpToken As String, Optional sngSeconds As Single = 0.5)

    If Len(strOpToken) = 0 Then strOpToken = Operation.CurrentRootToken

    ' Make sure we are not trying to stack timer operations
    If m_lngTimerID <> 0 Then
        MsgBox2 "Failed to Set Callback Timer", _
            "Multiple callback timers are not currently supported.", _
            "Please ensure that any previous timer was completed or killed first.", vbExclamation
        Exit Sub
    End If

    ' Save parameter values
    SaveSetting PROJECT_NAME, TimerSection, "Param1", strParam1
    SaveSetting PROJECT_NAME, TimerSection, "Param2", strParam2
    SaveSetting PROJECT_NAME, TimerSection, REG_TIMER_OP_TOKEN, strOpToken

    SaveSetting PROJECT_NAME, TimerSection, "Operation", strOperation

    ' SAVE THE ID **AFTER** CREATING THE TIMER, because before it there is no id to
    ' save -- m_lngTimerID is still 0 at that point, so the registry recorded a zero
    ' and the real handle was never persisted at all.
    '
    ' WHY THE REGISTRY HOLDS IT AT ALL, in the original author's words when this was
    ' introduced in 2020: "We will also lose the TimerID private variable value, so
    ' save it to registry as well." The module-level variable does not survive the
    ' database closing -- which is the entire situation this timer exists to work
    ' across -- so the registry is the only copy that outlives it.
    '
    ' AND KillTimer DEPENDS ON THAT COPY. It falls back to the registry when the
    ' in-memory value is zero, which is exactly the state left by a closed database,
    ' a VBE reset, or a crash. Reading a zero there means it kills nothing, and a
    ' Win32 timer then survives holding a callback address into a VBA project whose
    ' state has been torn down.
    '
    ' The two statements had been transposed, and a comment written to describe the
    ' transposed order rather than the intent. The fault is invisible on the happy
    ' path: the in-memory variable is correct there, so KillTimer never reaches the
    ' fallback and the stale zero is never read.
    m_lngTimerID = ApiSetTimer(0, 0, 1000 * sngSeconds, AddressOf WinAPITimerCallback)
    SaveSetting PROJECT_NAME, TimerSection, "TimerID", m_lngTimerID

End Sub


'---------------------------------------------------------------------------------------
' Procedure : TimerSection
' Author    : Adam Waller
' Date      : 11/27/2026
' Purpose   : The registry section that carries this Access window's timer operation to
'           : its callback. Every Access process with the add-in loaded shares the
'           : registry, so with one shared section a second process starting an
'           : operation within the timer's delay handed the first one its operation and
'           : callback target.
'---------------------------------------------------------------------------------------
'
Public Function TimerSection() As String
    TimerSection = "Timer " & CStr(Application.hWndAccessApp)
End Function


'---------------------------------------------------------------------------------------
' Procedure : ClearTimerSection
' Author    : Adam Waller
' Date      : 11/27/2026
' Purpose   : Remove this window's timer section once its callback has read it, so
'           : sections do not pile up for windows that have closed.
'---------------------------------------------------------------------------------------
'
Private Sub ClearTimerSection()
    LogUnhandledErrors
    On Error Resume Next
    DeleteSetting PROJECT_NAME, TimerSection
    If Err.Number <> 0 Then Err.Clear
    On Error GoTo 0
End Sub


'---------------------------------------------------------------------------------------
' Procedure : KillTimer
' Author    : Adam Waller
' Date      : 2/25/2022
' Purpose   : Kill any existing timer
'---------------------------------------------------------------------------------------
'
Private Sub KillTimer()
    If m_lngTimerID = 0 Then m_lngTimerID = GetSetting(PROJECT_NAME, TimerSection, "TimerID", 0)
    If m_lngTimerID <> 0 Then
        ApiKillTimer 0, m_lngTimerID
        Debug.Print "Killed API Timer " & m_lngTimerID
        m_lngTimerID = 0
        SaveSetting PROJECT_NAME, TimerSection, "TimerID", 0
    End If
End Sub


'---------------------------------------------------------------------------------------
' Procedure : HandleAPIAsyncOperation
' Author    : Adam Waller
' Date      : 1/23/2026
' Purpose   : Handle async operation with MCP callbacks. Reads callback info from
'           : registry, registers with MCP, then starts the operation.
'---------------------------------------------------------------------------------------
'
Private Sub HandleAPIAsyncOperation(strMethod As String, strArgs As String, strCallbackInfo As String)

    SuppressErrorBreaks
    LogUnhandledErrors
    On Error GoTo ErrHandler

    Dim strArg1 As String
    Dim strArg2 As String
    Dim lngPipePos As Long

    ' Register callback with MCP if provided
    MCPDebugLog "HandleAPIAsyncOperation: Method=" & strMethod & ", CallbackInfo length=" & Len(strCallbackInfo)
    If Len(strCallbackInfo) > 0 Then
        MCPDebugLog "HandleAPIAsyncOperation: Registering callback..."
        MCP.RegisterCallback strCallbackInfo
        MCPDebugLog "HandleAPIAsyncOperation: MCP.IsActive=" & MCP.IsActive
        Operation.Source = eosMCPTool
    Else
        MCPDebugLog "HandleAPIAsyncOperation: No callback info, using External API source"
        Operation.Source = eosExternalAPI
    End If

    ' Parse arguments (format: "arg1|arg2" or just "arg1")
    If Len(strArgs) > 0 Then
        lngPipePos = InStr(strArgs, "|")
        If lngPipePos > 0 Then
            strArg1 = Left(strArgs, lngPipePos - 1)
            strArg2 = Mid(strArgs, lngPipePos + 1)
        Else
            strArg1 = strArgs
        End If
    End If

    ' Start the operation via API
    ' Log.Add automatically routes to MCP when MCP.IsActive
    If Len(strArg2) > 0 Then
        API strMethod, strArg1, strArg2
    ElseIf Len(strArg1) > 0 Then
        API strMethod, strArg1
    Else
        API strMethod
    End If

    ' Completion callback is sent from the root operation's completion, before ReleaseObjects
    MCPDebugLog "HandleAPIAsyncOperation: Operation complete, Result=" & Operation.Result

    RestoreErrorBreaks
    Exit Sub

ErrHandler:
    ' Post error callback if MCP is active
    If MCP.IsActive Then
        MCP.PostCallback "error", -1, -1, strMethod & " failed: " & Err.Description
    End If

    RestoreErrorBreaks

    ' Re-throw error
    Err.Raise Err.Number, Err.Source, Err.Description, Err.HelpFile, Err.HelpContext

End Sub
