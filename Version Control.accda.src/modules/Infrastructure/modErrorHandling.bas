Attribute VB_Name = "modErrorHandling"
'---------------------------------------------------------------------------------------
' Module    : modErrorHandling
' Author    : Adam Waller
' Date      : 5/13/2023
' Purpose   : General error handling functions.
' Layer     : Infrastructure
' Depends on: modObjects (Log singleton, Options.BreakOnError via OptionsLoaded guard)
'           : modTestAssert (TestRunActive, to suppress breaks during a test run)
'---------------------------------------------------------------------------------------
Option Compare Database
Option Private Module
Option Explicit
'@Folder("Infrastructure")

Private Const ModuleName As String = "modErrorHandling"

Private Type udtThis
    blnInError As Boolean       ' Monitor error state
    lngSuppressBreaks As Long   ' Nesting depth for MCP/API non-interactive scopes
End Type
Private this As udtThis


'---------------------------------------------------------------------------------------
' Procedure : SuppressErrorBreaks
' Author    : Adam Waller
' Date      : 8/6/2026
' Purpose   : Begin a scope where LogUnhandledErrors must not Stop and DebugMode
'           : must not select On Error GoTo 0. Used by MCP/API entry points so
'           : automation never blocks waiting for a human at a debugger break.
'           : Nesting counter (not a Boolean) because APIAsync -> API -> RunVBA
'           : can push multiple scopes on one thread.
'---------------------------------------------------------------------------------------
'
Public Sub SuppressErrorBreaks()
    this.lngSuppressBreaks = this.lngSuppressBreaks + 1
End Sub


'---------------------------------------------------------------------------------------
' Procedure : RestoreErrorBreaks
' Author    : Adam Waller
' Date      : 8/6/2026
' Purpose   : End one SuppressErrorBreaks scope. Floors at zero.
'---------------------------------------------------------------------------------------
'
Public Sub RestoreErrorBreaks()
    If this.lngSuppressBreaks > 0 Then this.lngSuppressBreaks = this.lngSuppressBreaks - 1
End Sub


'---------------------------------------------------------------------------------------
' Procedure : ErrorBreaksSuppressed
' Author    : Adam Waller
' Date      : 8/6/2026
' Purpose   : True while at least one SuppressErrorBreaks scope is active.
'---------------------------------------------------------------------------------------
'
Public Property Get ErrorBreaksSuppressed() As Boolean
    ErrorBreaksSuppressed = (this.lngSuppressBreaks > 0)
End Property


'---------------------------------------------------------------------------------------
' Procedure : BreakOnUnhandledError
' Author    : Adam Waller
' Date      : 9/16/2026
' Purpose   : Whether an unhandled error should Stop in the debugger. Only the break
'           : decision: DebugMode still reports the raw BreakOnError option, because
'           : callers use it to choose between On Error GoTo 0 and Resume Next, and
'           : changing that would reroute error handling throughout the product.
'           : A test run never breaks. The runner calls SuppressErrorBreaks, but it
'           : runs in the add-in, so that scope only covers the add-in's copy of this
'           : module; test procedures execute in the project under test, whose copy has
'           : its own counter sitting at zero. A test that tripped BreakOnError hit the
'           : Stop and parked the run on a modal break with nobody to dismiss it.
'           : TestRunActive is the signal the runner does propagate across that
'           : boundary, so honor it here.
'---------------------------------------------------------------------------------------
'
Public Function BreakOnUnhandledError() As Boolean
    If Not OptionsLoaded Then Exit Function
    If Not Options.BreakOnError Then Exit Function
    If ErrorBreaksSuppressed Then Exit Function
    If modTestAssert.TestRunActive Then Exit Function
    BreakOnUnhandledError = True
End Function


'---------------------------------------------------------------------------------------
' Procedure : ErrorBreakSuppressionDepth
' Author    : Adam Waller
' Date      : 9/11/2026
' Purpose   : Return the nesting depth for diagnostics and balance tests.
'---------------------------------------------------------------------------------------
'
Public Property Get ErrorBreakSuppressionDepth() As Long
    ErrorBreakSuppressionDepth = this.lngSuppressBreaks
End Property


'---------------------------------------------------------------------------------------
' Procedure : DebugMode
' Author    : Adam Waller
' Date      : 4/14/2023
' Purpose   : Wrapper for use in error handling.
'---------------------------------------------------------------------------------------
'
Public Function DebugMode(blnTrapUnhandledErrors As Boolean) As Boolean

    ' Log any unhandled errors
    If blnTrapUnhandledErrors Then LogUnhandledErrors

    ' Read directly from Options. Guard with OptionsLoaded to prevent
    ' circular initialization (Options getter -> load -> DebugMode -> Options).
    If OptionsLoaded Then DebugMode = Options.BreakOnError
    If ErrorBreaksSuppressed Then DebugMode = False

End Function


'---------------------------------------------------------------------------------------
' Procedure : LogUnhandledErrors
' Author    : Adam Waller
' Date      : 4/14/2023
' Purpose   : Log any unhandled error condition, also breaking code execution if that
'           : option is currently set. (Run this before any ON ERROR directive which
'           : will siently reset any current VBA error condition.)
'
' Example   : See Sub `TestCatch` for example use.
'
'---------------------------------------------------------------------------------------
'
Public Sub LogUnhandledErrors(Optional ByRef CallingFunction As String = vbNullString)

    Dim blnBreak As Boolean

    ' Check for any unhandled errors
    If (Err.Number <> 0) And Not this.blnInError Then

        this.blnInError = True ' Set flag so we don't create a loop while logging the error

        ' Check live BreakOnError setting
        blnBreak = BreakOnUnhandledError
        If blnBreak Then
            ' Stop the code here so we can investigate the source of the error.
            Debug.Print "Error " & Err.Number & ": " & Err.Description
            Stop
            '===========================================================================
            '   NOTE: IF THE CODE STOPS HERE, PLEASE READ BEFORE CONTINUING
            '===========================================================================
            '   An unhandled error was (probably) found just before an `On Error ...`
            '   statement. Since any existing errors are cleared when the On Error
            '   statement is executed, this is your chance to identify the source of the
            '   unhandled error.
            '
            '   Note that the error will typically be from the THIRD item in the call
            '   stack, if the On Error statement is at the beginning of the calling
            '   procedure. Use CTL+L to view the call stack. For example:
            '
            '   (1) MSAccessVCS.modErrorHandling.DebugMode  <--- This function
            '   (2) MSAccessVCS.clsLog.Flush                <--- Calling function
            '   (3) MSAccessVCS.clsLog.Add                  <--- Likely origin of error
            '
            '   You can use standard VBA debugging techniques to inspect variables and
            '   step through code to pinpoint the source and cause of the error.
            '   For additional information, please see the add-in wiki on GitHub at:
            '   https://github.com/joyfullservice/msaccess-vcs-addin/wiki
            '===========================================================================
        Else
            ' Log otherwise unhandled error
            ' We don't know the procedure that it originated from, but we should at least
            ' log that the error occurred. A review of the log file may help identify the source.
            Log.Error eelError, "Unhandled error, likely before `On Error` directive", CallingFunction & ".Unknown.LogUnhandledErrors"
        End If
        this.blnInError = False
    End If

End Sub


'---------------------------------------------------------------------------------------
' Procedure : Catch
' Author    : Adam Waller
' Date      : 11/23/2020
' Purpose   : Returns true if the last error matches any of the passed error numbers,
'           : and clears the error object.
'---------------------------------------------------------------------------------------
'
Public Function Catch(ParamArray lngErrorNumbers()) As Boolean
    Dim intCnt As Integer
    For intCnt = LBound(lngErrorNumbers) To UBound(lngErrorNumbers)
        If lngErrorNumbers(intCnt) = Err.Number Then
            Err.Clear
            Catch = True
            Exit For
        End If
    Next intCnt
End Function


'---------------------------------------------------------------------------------------
' Procedure : LogCrashTrace
' Author    : Adam Waller
' Date      : 7/29/2026
' Purpose   : Record a step in the log and persist the log to disk immediately, so that
'           : a hard fault leaves evidence of how far execution got.
'           :
'           : Ordinary logging is not sufficient for code that can take the process down:
'           : an access violation inside VBE7.DLL (which is what manipulating a VBA
'           : project can produce) terminates Access without unwinding, so nothing
'           : buffered in memory is ever written. The last line in the log file is then
'           : the last step that completed. Reserve this for operations that can fault
'           : rather than raise a trappable error — the disk write is not free.
'           :
'           : Two non-obvious costs. The ShowDebug argument below only suppresses the
'           : console echo; Log.Add always appends to the file, so a trace is never
'           : silenced by debug settings. And Log.SaveFile rewrites the whole log from
'           : scratch and then runs CleanupOldLogs, which enumerates the logs folder --
'           : so this is a folder scan per call, not an append. Traces on trappable
'           : operations were removed for that reason (2026-07-30); do not reintroduce
'           : them inside per-category loops.
'---------------------------------------------------------------------------------------
'
Public Sub LogCrashTrace(strStep As String)
    LogUnhandledErrors
    On Error Resume Next
    Log.Add "  [trace] " & strStep, Options.ShowDebug
    Log.SaveFile
    If Err Then Err.Clear
    On Error GoTo 0
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TraceToFile
' Purpose   : Append one breadcrumb to a standalone file, independent of the Log
'           : singleton and of any operation being open.
'           :
'           : WHY NOT LogCrashTrace. That writes through Log.Add and Log.SaveFile, which
'           : need an operation to be live -- and the paths worth tracing here are the
'           : ones that run as an operation is finishing or as Access is quitting, where
'           : the singleton may already be released. A trace that is silent for exactly
'           : the case being investigated is worse than none, because its silence reads
'           : as "we never got there".
'           :
'           : WRITTEN AND CLOSED ON EVERY CALL. A crash gives no chance to flush, so a
'           : buffered breadcrumb is a breadcrumb that never existed. The cost is a file
'           : open per step, which is irrelevant next to losing the evidence.
'           :
'           : Path is fixed and in TEMP so it survives whatever happens to the database,
'           : the add-in, or the current folder.
'---------------------------------------------------------------------------------------
'
Public Sub TraceToFile(strStep As String)

    Dim intFile As Integer
    Dim strPath As String

    On Error Resume Next

    strPath = Environ$("TEMP") & "\VCS-RebuildTrace.log"

    intFile = FreeFile
    Open strPath For Append As #intFile
    Print #intFile, Format$(Now, "hh:nn:ss") & "." & Right$("00" & (Timer * 100) Mod 100, 2) & _
        "  pid=" & modInstall.GetThisProcessId & "  " & strStep
    Close #intFile

    Err.Clear

End Sub


'---------------------------------------------------------------------------------------
' Procedure : CatchAny
' Author    : Adam Waller
' Date      : 12/3/2020
' Purpose   : Generic error handler with logging.
'---------------------------------------------------------------------------------------
'
Public Function CatchAny(eLevel As eErrorLevel, strDescription As String, Optional strSource As String, _
    Optional blnLogError As Boolean = True, Optional blnClearError As Boolean = True, _
    Optional blnIncludeErrorWithDescription As Boolean = False) As Boolean
    If Err Then
        If blnLogError Then
            this.blnInError = True
            Log.Error eLevel, strDescription, strSource, blnIncludeErrorWithDescription
            this.blnInError = False
        End If
        If blnClearError Then Err.Clear
        CatchAny = True
    End If
End Function


'---------------------------------------------------------------------------------------
' Procedure : SaveUserErrorTrapping
' Author    : Adam Waller
' Date      : 7/17/2026
' Purpose   : Return the current VBE error trapping setting for later restore.
'---------------------------------------------------------------------------------------
'
Public Function SaveUserErrorTrapping() As eVbeErrorTrapping
    SaveUserErrorTrapping = Application.GetOption("Error Trapping")
End Function


'---------------------------------------------------------------------------------------
' Procedure : SaveUserErrorTrappingOnApp
' Author    : Adam Waller
' Date      : 7/17/2026
' Purpose   : Return the current VBE error trapping setting on another Access instance.
'---------------------------------------------------------------------------------------
'
Public Function SaveUserErrorTrappingOnApp(objAccess As Access.Application) As eVbeErrorTrapping
    SaveUserErrorTrappingOnApp = objAccess.GetOption("Error Trapping")
End Function


'---------------------------------------------------------------------------------------
' Procedure : ApplyUserErrorTrapping
' Author    : Adam Waller
' Date      : 7/17/2026
' Purpose   : Set the VBE error trapping mode on the current Access instance.
'---------------------------------------------------------------------------------------
'
Public Sub ApplyUserErrorTrapping(intMode As eVbeErrorTrapping)
    If Application.GetOption("Error Trapping") <> intMode Then
        Application.SetOption "Error Trapping", intMode
    End If
End Sub


'---------------------------------------------------------------------------------------
' Procedure : ApplyUserErrorTrappingOnApp
' Author    : Adam Waller
' Date      : 7/17/2026
' Purpose   : Set the VBE error trapping mode on another Access instance.
'---------------------------------------------------------------------------------------
'
Public Sub ApplyUserErrorTrappingOnApp(objAccess As Access.Application, intMode As eVbeErrorTrapping)
    If objAccess.GetOption("Error Trapping") <> intMode Then
        objAccess.SetOption "Error Trapping", intMode
    End If
End Sub


'---------------------------------------------------------------------------------------
' Procedure : RestoreUserErrorTrapping
' Author    : Adam Waller
' Date      : 7/17/2026
' Purpose   : Restore a previously saved VBE error trapping setting.
'---------------------------------------------------------------------------------------
'
Public Sub RestoreUserErrorTrapping(intSaved As eVbeErrorTrapping)
    If intSaved <> Application.GetOption("Error Trapping") Then
        Application.SetOption "Error Trapping", intSaved
    End If
End Sub


'---------------------------------------------------------------------------------------
' Procedure : RestoreUserErrorTrappingOnApp
' Author    : Adam Waller
' Date      : 7/17/2026
' Purpose   : Restore a previously saved VBE error trapping setting on another instance.
'---------------------------------------------------------------------------------------
'
Public Sub RestoreUserErrorTrappingOnApp(objAccess As Access.Application, intSaved As eVbeErrorTrapping)
    If intSaved <> objAccess.GetOption("Error Trapping") Then
        objAccess.SetOption "Error Trapping", intSaved
    End If
End Sub


'---------------------------------------------------------------------------------------
' Procedure : EffectiveVbeErrorTrapping
' Author    : Adam Waller
' Date      : 9/7/2026
' Purpose   : Pure policy for a restorable Error Trapping override. Enum values are
'           : ordered by permissiveness (0 Break on All Errors < 1 Break in Class
'           : Module < 2 Break on Unhandled Errors), so the effective mode is the
'           : higher of the current setting and the required floor. Never lowers a
'           : caller already at a more permissive mode.
'---------------------------------------------------------------------------------------
'
Public Function EffectiveVbeErrorTrapping(intCurrent As eVbeErrorTrapping, _
    intRequired As eVbeErrorTrapping) As eVbeErrorTrapping
    If intCurrent < intRequired Then
        EffectiveVbeErrorTrapping = intRequired
    Else
        EffectiveVbeErrorTrapping = intCurrent
    End If
End Function


'---------------------------------------------------------------------------------------
' Procedure : BeginVbeErrorTrappingScope
' Author    : Adam Waller
' Date      : 9/7/2026
' Purpose   : Start a restorable scope that raises Error Trapping to intRequired (or
'           : leaves a more permissive current value). Hold the returned object until
'           : the call is finished; Class_Terminate restores the saved mode.
'---------------------------------------------------------------------------------------
'
Public Function BeginVbeErrorTrappingScope(intRequired As eVbeErrorTrapping) As clsVbeErrorTrappingScope
    Dim cScope As clsVbeErrorTrappingScope
    Set cScope = New clsVbeErrorTrappingScope
    cScope.Init intRequired
    Set BeginVbeErrorTrappingScope = cScope
End Function
