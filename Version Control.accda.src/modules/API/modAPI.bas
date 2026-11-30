Attribute VB_Name = "modAPI"
'---------------------------------------------------------------------------------------
' Module    : modAPI
' Author    : Adam Waller
' Date      : 1/13/2021
' Purpose   : This module exposes a set of VCS tools to other projects.
'---------------------------------------------------------------------------------------
Option Compare Database
Option Explicit
'@Folder("API")

' MCP Debug log file path (set when first used)
Private m_strMCPDebugLogPath As String

' True while this project is dispatching a call on to the installed add-in. A refusal that
' arrives while it is set came back through that dispatch into the project that issued it,
' which is a different failure from a genuinely nested call and needs to say so.
' RedirectTargetIsSelf exists to make that unreachable; this reports it if it ever is not.
Private m_blnRedirecting As Boolean

' Why an API entry point turned a call away. The two cases need opposite advice, and the
' wrong one costs the caller the whole diagnosis -- see RefuseReentrantCall.
Private Enum eRefusalReason
    rrNested = 0            ' A call arrived from inside another API call
    rrSelfDispatch = 1      ' A dispatch to the installed add-in came back to its sender
End Enum

' Returned by API (and embedded in the APIAsync JSON) when a call arrives while another
' is still in progress. Published as a prefix rather than an error number because the
' refusal cannot be raised -- see RefuseReentrantCall. External callers (the MCP server
' in particular) match on this to report a refusal instead of treating it as data.
Public Const API_REFUSED_PREFIX As String = "VCS_API_REFUSED: "


' Note, some enums are listed here when they are directly exposed
' through the Options and VCS classes. (Allowing them to be used externally)
' Use hard-coded enum index values to preserve user settings in existing projects
' if new values are added in the future.

' Control the interaction mode
Public Enum eInteractionMode
    eimNormal = 0
    eimSilent = 1
End Enum

' How RunVBA should behave if the payload it runs blocks on a dialog.
'
' WHY THIS EXISTS. A synchronous RunVBA is blind to a wedge: the component that
' would report it is the one that is blocked. A caller gets error 40040 and
' nothing else -- it cannot tell a torn-down stack from a modal dialog, and if a
' human clears the dialog the caller never learns that either. With an observer
' on its own thread, the same call returns whether a dialog appeared, what kind
' it was, what it said, and whether anything cleared it. Measured: 187 ms
' unattended against 36,156 ms waiting for a person.
'
' ervmNone IS THE DEFAULT AND MUST STAY SO. RunVBA is published API with
' external consumers, and a mode that changed existing behaviour would break
' callers this project does not control. ervmNone routes through the original
' code path rather than the new one with observation switched off, so "unchanged"
' is structural rather than a claim.
'
' ervmAttemptAutoDismiss IS AN ATTEMPT, AND THE NAME SAYS SO. It cannot promise
' to clear any given dialog, so a caller must read what came back rather than
' assume the way is now clear.
'
' Three reasons a dismissal may not happen, all of them correct behaviour:
'   * The dialog is not recognised. Pressing a button on a window nobody
'     catalogued is how a watchdog does damage, so it is reported and left.
'   * The dialog is recognised but not safely dismissable from in-process. A
'     runtime error's only enabled button is End, which ends the whole VBA stack
'     INCLUDING the frame waiting to report -- dismissing it would destroy the
'     answer it exists to deliver.
'   * The press was delivered and the window did not close. The caller is told
'     that too, rather than being left to infer it from a still-blocked call.
Public Enum eRunVbaMode
    ervmNone = 0                ' Today's behaviour, unchanged. No observer.
    ervmObserveOnly = 1         ' Watch and report. A human is expected to clear it.
    ervmAttemptAutoDismiss = 2  ' Also TRY to clear it, when that is recognised and safe.
End Enum

' Formats used when exporting table data.
Public Enum eTableDataExportFormat
    etdNoData = 0
    etdTabDelimited = 1
    etdXML = 2
    [_Last]
End Enum

' Sanitize levels used for sanitizing general and color elements in source files.
Public Enum eSanitizeLevel
    eslNone = 0     ' Don't sanitize anything.
    eslMinimal = 1  ' Sanitize minimal things like GUIDs.
    eslStandard = 2 ' Remove non-critical elements that cause VCS noise between builds.
    eslExtended = 3 ' Remove as much as possible. May have possible negative effects.
    [_Last]         ' Placeholder for the end of the list.
End Enum

' Controls whether connection strings with credentials are stored in a .env file.
' Export: Auto = only when UID/PWD detected; Always = all connections; Never = keep in source.
' Build: Auto = prompt to save new credentials; Always = save silently; Never = never write .env.
Public Enum eUseEnvConnections
    uecAuto = 0     ' Export when credentials detected; build prompts before saving.
    uecAlways = 1   ' Always store connection strings in .env file.
    uecNever = 2    ' Leave connection strings in source; never write .env on build.
    [_Last]
End Enum


'---------------------------------------------------------------------------------------
' Procedure : HandleRibbonCommand
' Author    : Adam Waller
' Date      : 2/28/2022
' Purpose   : Handle an incoming command from the TwinBasic ribbon COM add-in.
'           : (Allows us to keep all the logic between the XML ribbon file and the
'           :  Access add-in.)
'---------------------------------------------------------------------------------------
'
Public Function HandleRibbonCommand(strCommand As String, Optional strArgument As String) As Boolean
    ' The function is called by Application.Run which can be re-entrant but we really
    ' don't want it to be since that'd cause errors. To avoid this, we will ignore any
    ' commands while the current command is running.
    Static IsRunning As Boolean

    Dim lngErrNumber As Long
    Dim strErrSource As String
    Dim strErrDescription As String
    Dim strErrHelpFile As String
    Dim lngErrHelpContext As Long

    LogUnhandledErrors
    On Error GoTo ErrHandler

    If IsRunning Then
        ' Ignore the re-entry; do NOT go to clean-up.
        Exit Function
    End If

    IsRunning = True

    ' Make sure we are not attempting to run this from the current database when making
    ' changes to the add-in itself. (It will re-run the command through the add-in.)
    If RunningOnLocal() Then
        RunInAddIn "HandleRibbonCommand", True, strCommand, strArgument
        GoTo CleanUp
    End If

    ' Ribbon commands are interactive by definition.
    Operation.ResetForInteractiveCommand

    ' If a function is not found, this will throw an error. It is up to the ribbon
    ' designer to ensure that the control IDs match public procedures in the VCS
    ' (clsVersionControl) class module.
    ' For example, to run VCS.Export, the ribbon button ID should be named "btnExport"

    ' Trim off control ID prefix when calling command
    If Len(strArgument) Then
        CallByName VCS, Mid(strCommand, 4), VbMethod, strArgument
    Else
        CallByName VCS, Mid(strCommand, 4), VbMethod
    End If

CleanUp:
    Operation.EndInteractiveCommand
    IsRunning = False
    Exit Function

ErrHandler:
    ' An error occurred so we need to make it available for further attempts
    ' but do not handle the error.
    lngErrNumber = Err.Number
    strErrSource = Err.Source
    strErrDescription = Err.Description
    strErrHelpFile = Err.HelpFile
    lngErrHelpContext = Err.HelpContext
    Operation.EndInteractiveCommand
    IsRunning = False

    ' Re-throw
    Err.Raise lngErrNumber, strErrSource, strErrDescription, strErrHelpFile, lngErrHelpContext

End Function


'---------------------------------------------------------------------------------------
' Procedure : HandleTestAssertion
' Author    : Adam Waller
' Date      : 5/7/2026
' Purpose   : Entry point for TestAssert calls from user projects. Must live in a
'           : standard module so Application.Run can reach it.
'---------------------------------------------------------------------------------------
'
Public Function HandleTestAssertion(ByVal blnCondition As Boolean, _
                                     Optional ByVal varContext As Variant) As Boolean
    If TestRunner.State <> etrsRunning Then
        HandleTestAssertion = False
        Exit Function
    End If
    HandleTestAssertion = True
    TestRunner.RecordAssertion blnCondition, varContext
End Function


'---------------------------------------------------------------------------------------
' Procedure : HandleTestSkip
' Author    : bclothier
' Date      : 9/30/2026
' Purpose   : Entry point for TestSkip calls from user projects: the current test
'           : declares that it cannot run here, and why. Must live in a standard module
'           : so Application.Run can reach it.
'---------------------------------------------------------------------------------------
'
Public Function HandleTestSkip(ByVal strReason As String) As Boolean
    If TestRunner.State <> etrsRunning Then
        HandleTestSkip = False
        Exit Function
    End If
    HandleTestSkip = True
    TestRunner.RecordSkip strReason
End Function


'---------------------------------------------------------------------------------------
' Procedure : RunLibraryTests
' Author    : bclothier
' Date      : 9/30/2026
' Purpose   : Run the ribbon library's unit suites IN THIS ACCESS PROCESS and return
'           : the recorder's JSON. Activates the library from the add-in's own VBA, as
'           : production activates it, which is the point: the worker calls this in a
'           : disposable second Access (Application.Run by the add-in's path), so the
'           : suites run where the library is used without sharing a session with the
'           : developer. strFilter is a suite list ("" = all); an unknown name is refused
'           : before anything runs. strHeartbeatPath is where the run writes its
'           : heartbeat. Must live in a standard module so Application.Run can reach it.
'           : blnNegativeControl sets the negative-control variable in this process
'           : first: an Access started through COM does not inherit its caller's
'           : environment, so the worker passes the request on explicitly.
'---------------------------------------------------------------------------------------
'
Public Function RunLibraryTests(ByVal strFilter As String, ByVal strHeartbeatPath As String, _
    Optional ByVal blnNegativeControl As Boolean = False) As String

    Dim objRunner As Object
    Dim dError As Dictionary

    On Error GoTo ErrHandler

    If blnNegativeControl Then modTestExternal.SetProcessEnvironment NEGATIVE_CONTROL_VARIABLE, "1"

    ' Activated here, in this process, as production activates the library.
    Set objRunner = CreateObject("MSAccessVCSLib.TestRunner")
    RunLibraryTests = objRunner.RunAll(strFilter, strHeartbeatPath)
    Set objRunner = Nothing
    Exit Function

ErrHandler:
    ' Reported in the recorder's own shape, so the caller merges it as an errored
    ' run of the library rather than as unreadable output.
    Set dError = New Dictionary
    dError.Add "binary", "Library"
    dError.Add "error", "RunLibraryTests could not run the library's suites: error " & _
        Err.Number & ": " & Err.Description
    dError.Add "tests_run", 0&
    dError.Add "tests_passed", 0&
    Err.Clear
    Set objRunner = Nothing
    RunLibraryTests = ConvertToJson(dError)

End Function


'---------------------------------------------------------------------------------------
' Procedure : VCS
' Author    : Adam Waller
' Date      : 3/28/2022
' Purpose   : Wrapper for the VCS class, providing easy API access to VCS functions.
'           : *NOTE* that this class is not persisted. This allows us to wrap up and
'           : remove any object references after the call completes.
'---------------------------------------------------------------------------------------
'
Public Function VCS() As clsVersionControl
    Set VCS = New clsVersionControl
End Function


'---------------------------------------------------------------------------------------
' Procedure : Preload
' Author    : Adam Waller
' Date      : 2/22/2025
' Purpose   : A simple generic function that does nothing in particular, but allows
'           : us to call it from external applications (i.e. Ribbon) to ensure that
'           : the add-in has been loaded into Microsoft Access.
'---------------------------------------------------------------------------------------
'
Public Function Preload()
    ' Hello, Add-In!
End Function


'---------------------------------------------------------------------------------------
' Procedure : WorkerCallback
' Author    : Adam Waller
' Date      : 3/2/2023
' Purpose   : A public callback endpoint for worker script operations to check back in
'           : after completion.
'---------------------------------------------------------------------------------------
'
Public Function WorkerCallback(strKey As String, Optional varParams As Variant)
    If RunningOnLocal Then
        RunInAddIn "WorkerCallback", False, strKey, varParams
    Else
        Worker.ReturnWorker strKey, varParams
    End If
End Function


'---------------------------------------------------------------------------------------
' Procedure : SetInteractionMode
' Author    : Adam Waller
' Date      : 6/24/2023
' Purpose   : Control the types of UI interaction. (For example, you might set the
'           : interaction mode to silent during an automated build.)
'---------------------------------------------------------------------------------------
'
Public Sub SetInteractionMode(intMode As eInteractionMode)
    Operation.InteractionMode = intMode
End Sub


'---------------------------------------------------------------------------------------
' Procedure : RunningOnLocal
' Author    : Adam Waller
' Date      : 5/18/2022
' Purpose   : Returns true if the code is running in the current database instead of
'           : the add-in database.
'---------------------------------------------------------------------------------------
'
Private Function RunningOnLocal() As Boolean
    RunningOnLocal = (StrComp(CurrentProject.FullName, CodeProject.FullName, vbTextCompare) = 0)
End Function


'---------------------------------------------------------------------------------------
' Procedure : RedirectTargetIsSelf
' Author    : Adam Waller
' Date      : 8/21/2026
' Purpose   : Returns true when a redirect to the installed add-in would land back in the
'           : project that is already running.
'           :
'           : `RunningOnLocal` only reports that the current database and the running code
'           : are the same file. That is true of a development copy open as the current
'           : database, where redirecting to the installed add-in is the whole point -- and
'           : equally true of the *installed* add-in open as the current database, where the
'           : redirect target is the same file. `Application.Run` then re-enters the entry
'           : point while the outer call still holds its `Static IsRunning`, so every call
'           : came back as a re-entrant refusal blaming nesting that never happened.
'           : Nothing is supposed to open the install as the current database, but a user
'           : who double-clicks the file does exactly that, and a misleading refusal sends
'           : whoever reads it looking for a caller that does not exist.
'           :
'           : Compare the extension-less form, which is exactly the string handed to
'           : `Application.Run`, so an installed .accde never reads as a different file
'           : from the .accda it was built from.
'---------------------------------------------------------------------------------------
'
Private Function RedirectTargetIsSelf() As Boolean
    RedirectTargetIsSelf = (StrComp( _
        FSO.BuildPath(FSO.GetParentFolderName(CodeProject.FullName), _
            FSO.GetBaseName(CodeProject.FullName)), _
        GetRunCmdAddInFullLibName, vbTextCompare) = 0)
End Function


'---------------------------------------------------------------------------------------
' Procedure : RunInAddIn
' Author    : Adam Waller
' Date      : 3/3/2023
' Purpose   : Run a proceedure with optional parameters in the VCS add-in database.
'---------------------------------------------------------------------------------------
'
Public Function RunInAddIn(strProcedure As String, blnUseTimer As Boolean, Optional varArg1 As Variant, Optional varArg2 As Variant)

    Dim strLibName As String
    Dim strRunCmd As String

    ' Make sure the add-in is loaded.
    If Not AddinLoaded Then LoadVCSAddIn

    ' When running code from the add-in project itself, it gets a little
    ' tricky because both the add-in and the currentdb have the same VBProject name.
    ' This means we can't just call `Run "MSAccessVCS.*" because it will run in
    ' the local project instead of the add-in. We can resolve this by using the
    ' full path to the add-in library instead. (#593)
    If RunningOnLocal Then
        strLibName = GetRunCmdAddInFullLibName
    Else
        strLibName = PROJECT_NAME
    End If

    ' See if we should run the command directly, or with an API timer callback.
    ' (The API timer is helpful when you need to clear the call stack on the
    '  current database before running the add-in code.)
    If blnUseTimer And Not RunningOnLocal Then
        ' The dispatched procedure begins and owns its own root, so nothing here stages or
        ' resumes the current one. A root that is still active when the callback fires
        ' belongs to another caller: that caller's request is refused and logged, which is
        ' far better than silently resuming an operation nobody holds a lease on.
        SetTimer strProcedure, CStr(varArg1), CStr(varArg2)
    Else
        ' Build the command to execute using Application.Run
        strRunCmd = strLibName & "." & strProcedure
        ' Call based on arguments
        If Not IsMissing(varArg2) Then
            Application.Run strRunCmd, varArg1, varArg2
        ElseIf Not IsMissing(varArg1) Then
            Application.Run strRunCmd, varArg1
        Else
            Application.Run strRunCmd
        End If
    End If

End Function


'---------------------------------------------------------------------------------------
' Procedure : GetRunCmdAddInFullLibName
' Author    : Josef Poetzl
' Date      : 2/20/2025
' Purpose   : Return the full path to the add-in library without the file extension.
'---------------------------------------------------------------------------------------
'
Private Function GetRunCmdAddInFullLibName() As String
    GetRunCmdAddInFullLibName = FSO.BuildPath( _
        GetInstallSettings.strInstallFolder, ADDIN_BASENAME)
End Function


'---------------------------------------------------------------------------------------
' Procedure : ExampleLoadAddInAndRunExport
' Author    : Adam Waller
' Date      : 2/21/2025
' Purpose   : This function can be copied to a local database and triggered with a
'           : command line argument or other automation technique to load the VCS
'           : add-in file and initiate an export.
'           : NOTE: This expects the add-in to be installed in the default location
'           : and using the default file name.
'---------------------------------------------------------------------------------------
'
Public Function ExampleLoadAddInAndRunExport()
    Application.Run Environ$("AppData") & "\" & PROJECT_NAME & "\" & ADDIN_BASENAME & _
        ".HandleRibbonCommand", "btnExport"
End Function


'---------------------------------------------------------------------------------------
' Procedure : ExampleBuildFromSource
' Author    : Adam Waller
' Date      : 2/21/2025
' Purpose   : This function can be copied to a local database and triggered with a
'           : command line argument or other automation technique to load the VCS
'           : add-in file and build this project from source.
'           : NOTE: This expects the add-in to be installed in the default location
'           : and using the default file name.
'---------------------------------------------------------------------------------------
'
Public Function ExampleBuildFromSource(Optional strSourcePath As String)
    Application.Run Environ$("AppData") & "\" & PROJECT_NAME & "\" & ADDIN_BASENAME & _
        ".HandleRibbonCommand", "btnBuild", strSourcePath
End Function


'---------------------------------------------------------------------------------------
' Procedure : API
' Author    : Adam Waller
' Date      : 1/22/2026
' Purpose   : Public API function for external automation (e.g., MCP tools) to call
'           : VCS methods via Application.Run and receive return values.
'           : Routes method calls to clsVersionControl class methods.
'           : Usage: Application.Run("Version Control.API", "GetVCSVersion")
'---------------------------------------------------------------------------------------
'
Public Function API(strMethod As String, _
    Optional varArg1 As Variant, _
    Optional varArg2 As Variant, _
    Optional varArg3 As Variant) As Variant

    ' The function is called by Application.Run, which can be re-entrant. We really don't
    ' want it to be, since a nested call would run against Operation state the outer call
    ' owns. Refuse it, and say so in the return value rather than coming back Empty --
    ' see RefuseReentrantCall for why silence was worse and why this is not an Err.Raise.
    Static IsRunning As Boolean
    Dim varResult As Variant
    Dim strLibName As String
    Dim strRunCmd As String

    SuppressErrorBreaks
    LogUnhandledErrors
    On Error GoTo ErrHandler

    If IsRunning Then
        API = RefuseReentrantCall(strMethod, "API", RefusalReason)
        RestoreErrorBreaks
        Exit Function
    End If

    IsRunning = True

    ' Set operation source before any operations
    Operation.Source = eosExternalAPI

    ' Make sure we are not attempting to run this from the current database when making
    ' changes to the add-in itself. (It will re-run the command through the add-in.)
    ' Only redirect when the installed add-in is a *different* file than the one running:
    ' where they are the same, the redirect re-enters this function and refuses itself.
    ' See RedirectTargetIsSelf.
    If RunningOnLocal() And Not RedirectTargetIsSelf() Then
        ' When running from within the add-in database, we need to use the full path
        ' to ensure we call the add-in version, not a local version.
        strLibName = GetRunCmdAddInFullLibName
        strRunCmd = strLibName & ".API"

        ' Use Application.Run to call the add-in version, which will return the value
        m_blnRedirecting = True
        If Not IsMissing(varArg3) Then
            API = Application.Run(strRunCmd, strMethod, varArg1, varArg2, varArg3)
        ElseIf Not IsMissing(varArg2) Then
            API = Application.Run(strRunCmd, strMethod, varArg1, varArg2)
        ElseIf Not IsMissing(varArg1) Then
            API = Application.Run(strRunCmd, strMethod, varArg1)
        Else
            API = Application.Run(strRunCmd, strMethod)
        End If
        GoTo CleanUp
    End If

    ' Use the VCS() function to get an instance (same pattern as HandleRibbonCommand)
    ' This ensures we don't interfere with any staging of settings during a running operation
    ' Use CallByName to invoke the method dynamically
    ' Handle different numbers of arguments
    ' Every parameter of a method reachable from here must be declared ByVal. These
    ' arguments arrive as Variants, and CallByName cannot bind a Variant to a ByRef typed
    ' parameter: it raises a type mismatch before the method runs a single line, which
    ' reads to the caller as the method having done nothing.
    If Not IsMissing(varArg3) Then
        ' Three arguments
        varResult = CallByName(VCS, strMethod, VbMethod, varArg1, varArg2, varArg3)
    ElseIf Not IsMissing(varArg2) Then
        ' Two arguments
        varResult = CallByName(VCS, strMethod, VbMethod, varArg1, varArg2)
    ElseIf Not IsMissing(varArg1) Then
        ' One argument
        varResult = CallByName(VCS, strMethod, VbMethod, varArg1)
    Else
        ' No arguments
        varResult = CallByName(VCS, strMethod, VbMethod)
    End If

    ' Return the result (will be Empty for Subs)
    API = varResult

CleanUp:
    IsRunning = False
    m_blnRedirecting = False
    RestoreErrorBreaks
    Exit Function

ErrHandler:
    ' An error occurred so we need to make it available for further attempts
    ' but do not handle the error.
    IsRunning = False
    m_blnRedirecting = False
    RestoreErrorBreaks

    ' Re-throw
    Err.Raise Err.Number, Err.Source, Err.Description, Err.HelpFile, Err.HelpContext

End Function


'---------------------------------------------------------------------------------------
' Procedure : APIAsync
' Author    : Adam Waller
' Date      : 1/23/2026
' Purpose   : Public API function for async operations with MCP callbacks.
'           : Routes async operations through timer mechanism with callback support.
'           : Usage: Application.Run("Version Control.APIAsync", strCallbackInfo, "Export")
'---------------------------------------------------------------------------------------
'
Public Function APIAsync(strCallbackInfo As String, strMethod As String, _
    Optional varArg1 As Variant, Optional varArg2 As Variant, Optional varArg3 As Variant) As String

    ' The function is called by Application.Run, which can be re-entrant. We really don't
    ' want it to be, since a nested call would run against Operation state the outer call
    ' owns. Refuse it, and say so in the return value rather than coming back Empty --
    ' see RefuseReentrantCall for why silence was worse and why this is not an Err.Raise.
    Static IsRunning As Boolean
    Dim varResult As Variant
    Dim strLibName As String
    Dim strRunCmd As String
    Dim strJsonResult As String
    Dim dResult As Dictionary
    Dim lngTimeoutMs As Long

    SuppressErrorBreaks
    LogUnhandledErrors
    On Error GoTo ErrHandler

    If IsRunning Then
        ' Callers parse this return value as JSON, so the refusal has to arrive as JSON.
        Set dResult = New Dictionary
        dResult.Add "success", False
        dResult.Add "error", RefuseReentrantCall(strMethod, "APIAsync", RefusalReason)
        APIAsync = modJsonConverter.ConvertToJson(dResult)
        RestoreErrorBreaks
        Exit Function
    End If

    IsRunning = True

    ' Set operation source - MCP if callback provided, otherwise external API
    If Len(strCallbackInfo) > 0 Then
        Operation.Source = eosMCPTool
    Else
        Operation.Source = eosExternalAPI
    End If

    ' Make sure we are not attempting to run this from the current database when making
    ' changes to the add-in itself. (It will re-run the command through the add-in.)
    ' Same self-dispatch guard as API -- see RedirectTargetIsSelf.
    If RunningOnLocal() And Not RedirectTargetIsSelf() Then
        ' When running from within the add-in database, we need to use the full path
        ' to ensure we call the add-in version, not a local version.
        strLibName = GetRunCmdAddInFullLibName
        strRunCmd = strLibName & ".APIAsync"

        ' Use Application.Run to call the add-in version
        m_blnRedirecting = True
        If Not IsMissing(varArg3) Then
            APIAsync = Application.Run(strRunCmd, strCallbackInfo, strMethod, varArg1, varArg2, varArg3)
        ElseIf Not IsMissing(varArg2) Then
            APIAsync = Application.Run(strRunCmd, strCallbackInfo, strMethod, varArg1, varArg2)
        ElseIf Not IsMissing(varArg1) Then
            APIAsync = Application.Run(strRunCmd, strCallbackInfo, strMethod, varArg1)
        Else
            APIAsync = Application.Run(strRunCmd, strCallbackInfo, strMethod)
        End If
        GoTo CleanUp
    End If

    ' Determine if this is an async operation or should fall back to sync
    Select Case strMethod
        Case "Export", "FullExport", "ExportVBA", "Build", "BuildAs", "MergeBuild", _
            "RunFilteredTests", "RunTestsMatching"
            ' These are async operations - spawn via timer with callback support

            ' Store callback info in registry for timer callback to retrieve
            SaveSetting PROJECT_NAME, TimerSection, "CallbackInfo", strCallbackInfo
            MCPDebugLog "APIAsync: Method=" & strMethod & ", CallbackInfo length=" & Len(strCallbackInfo)
            MCPDebugLog "APIAsync: CallbackInfo=" & Left$(strCallbackInfo, 200)

            ' Determine timeout based on operation type
            Select Case strMethod
                Case "Export"
                    lngTimeoutMs = 300000  ' 5 minutes
                Case "FullExport"
                    lngTimeoutMs = 600000  ' 10 minutes (full export takes longer)
                Case "ExportVBA"
                    lngTimeoutMs = 120000  ' 2 minutes
                Case "Build", "BuildAs", "RunFilteredTests", "RunTestsMatching"
                    lngTimeoutMs = 600000  ' 10 minutes
                Case "MergeBuild"
                    lngTimeoutMs = 300000  ' 5 minutes
            End Select

            ' Use timer to spawn async operation
            ' The timer callback will read the callback info and start the operation
            If Not IsMissing(varArg2) Then
                SetTimer "APIAsyncOperation", strMethod, CStr(varArg1) & "|" & CStr(varArg2)
            ElseIf Not IsMissing(varArg1) Then
                SetTimer "APIAsyncOperation", strMethod, CStr(varArg1)
            Else
                SetTimer "APIAsyncOperation", strMethod, vbNullString
            End If

            ' Return async response immediately
            Set dResult = New Dictionary
            dResult.Add "async", True
            dResult.Add "timeout_ms", lngTimeoutMs
            APIAsync = modJsonConverter.ConvertToJson(dResult)

        Case Else
            ' Fall back to sync API for quick operations
            ' Call existing API function
            If Not IsMissing(varArg3) Then
                varResult = API(strMethod, varArg1, varArg2, varArg3)
            ElseIf Not IsMissing(varArg2) Then
                varResult = API(strMethod, varArg1, varArg2)
            ElseIf Not IsMissing(varArg1) Then
                varResult = API(strMethod, varArg1)
            Else
                varResult = API(strMethod)
            End If

            ' Return sync response
            Set dResult = New Dictionary
            dResult.Add "sync", True
            dResult.Add "result", varResult
            APIAsync = modJsonConverter.ConvertToJson(dResult)
    End Select

CleanUp:
    IsRunning = False
    m_blnRedirecting = False
    RestoreErrorBreaks
    Exit Function

ErrHandler:
    ' An error occurred so we need to make it available for further attempts
    ' but do not handle the error.
    IsRunning = False
    m_blnRedirecting = False
    RestoreErrorBreaks

    ' Re-throw
    Err.Raise Err.Number, Err.Source, Err.Description, Err.HelpFile, Err.HelpContext

End Function


'---------------------------------------------------------------------------------------
' Procedure : RefuseReentrantCall
' Author    : Adam Waller
' Date      : 7/30/2026
' Purpose   : Build the message for a call that arrived while another is still running.
'           :
'           : The reason decides the advice, and getting it wrong is expensive. A nested
'           : call is the caller's own doing and the message says how to restructure it.
'           : A self-dispatched one is a defect here, and telling that caller to
'           : restructure sends it looking for a different database to host the call from
'           : -- a search that ends somewhere plausible and wrong, such as the sample
'           : database in Testing\. Name the defect instead.
'           :
'           : This used to be a bare `Exit Function`, returning Empty -- indistinguishable
'           : from a method that legitimately returned nothing. The most common way to
'           : reach it makes that silence actively misleading: code submitted through
'           : vcs_run_vba is itself delivered via API, so anything it calls back into API
'           : is nested by construction, and every call coming back Empty reads as a
'           : broken add-in rather than a refused call.
'           :
'           : Returning a marked string rather than raising is deliberate, and was
'           : arrived at the hard way. An Err.Raise here does not reach the caller: an
'           : error raised inside a library database does not propagate across
'           : Application.Run into the calling project's handler, so even a caller with
'           : `On Error GoTo` active gets a modal "Run-time error" dialog that blocks
'           : Access until a human dismisses it. Since this guard only ever trips on a
'           : nested call -- precisely the case that crosses that boundary -- raising is
'           : guaranteed to hit it. A blocking dialog is worse for automation than the
'           : silence it replaced. Callers match API_REFUSED_PREFIX to tell a refusal
'           : from a real return value.
'---------------------------------------------------------------------------------------
'
Private Function RefuseReentrantCall(strMethod As String, strEntryPoint As String, _
    Optional intReason As eRefusalReason = rrNested) As String

    Dim strMsg As String

    strMsg = API_REFUSED_PREFIX & "VCS " & strEntryPoint & " refused a call to '" & _
        strMethod & "': "

    Select Case intReason
        Case rrSelfDispatch
            strMsg = strMsg & "the call was dispatched to the installed add-in and " & _
                "arrived back in the project that sent it, so it refused itself. " & _
                "Nothing ran. This is a defect in the add-in's own dispatch, not " & _
                "something the caller can host its way around: another database will " & _
                "not help, and the sample database in the Testing folder is not a " & _
                "workaround. Report it with the method name above."
        Case Else
            strMsg = strMsg & "another API command is still running. Note that code " & _
                "executed through vcs_run_vba already runs inside an API call, so it " & _
                "cannot call back into the API; invoke API methods directly " & _
                "(vcs_call_vba) instead."
    End Select

    RefuseReentrantCall = strMsg

End Function


'---------------------------------------------------------------------------------------
' Procedure : RefusalReason
' Author    : Adam Waller
' Date      : 8/21/2026
' Purpose   : Classify a refusal about to be returned. A dispatch still in flight from
'           : this project means the call we are turning away is the one we just sent.
'---------------------------------------------------------------------------------------
'
Private Function RefusalReason() As eRefusalReason
    If m_blnRedirecting Then
        RefusalReason = rrSelfDispatch
    Else
        RefusalReason = rrNested
    End If
End Function


'---------------------------------------------------------------------------------------
' Procedure : MCPDebugLog
' Author    : Adam Waller
' Date      : 1/26/2026
' Purpose   : Write debug messages to a file for MCP callback troubleshooting.
'           : Writes to logs/MCP_Debug.log in the source folder.
'           : Do not call this from the per-callback streaming path (PostCallback
'           : log/progress). File appends dominated agentic build time.
'---------------------------------------------------------------------------------------
'
Public Sub MCPDebugLog(strMessage As String)

    ' No logging unless MCP is active
    If Not MCP.IsActive Then Exit Sub

    ' Initialize log path if needed
    If m_strMCPDebugLogPath = vbNullString Then
        m_strMCPDebugLogPath = Options.GetExportFolder & "logs\MCP_Debug.log"
    End If

    ' Append to log file
    AppendToFile Format$(Now, "yyyy-mm-dd hh:nn:ss") & " | " & strMessage, m_strMCPDebugLogPath

End Sub


'---------------------------------------------------------------------------------------
' Procedure : PreferFullPowerCore
' Author    : Adam Waller
' Date      : 8/28/2026
' Purpose   : Public entry for Worker.vbs / Application.Run. Turns EcoQoS off
'           : on this Access process so MCP-launched work prefers a P-core.
'---------------------------------------------------------------------------------------
'
Public Sub PreferFullPowerCore()
    PreferFullPowerCurrentProcess
End Sub
