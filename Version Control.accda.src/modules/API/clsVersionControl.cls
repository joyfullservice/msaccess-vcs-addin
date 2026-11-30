VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsVersionControl"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
'---------------------------------------------------------------------------------------
' Module    : clsVersionControl
' Author    : Adam Waller
' Date      : 1/13/2021
' Purpose   : This class is publicly exposed through the VCS object in modAPI and can
'           : be used to automate add-in functionality from other systems.
'---------------------------------------------------------------------------------------
Option Compare Database
Option Explicit
'@Folder("API")


Private Const MCP_TEMP_MODULE_PREFIX As String = "MCP_Temp_"

' How long to wait for RunVBA's observer thread to end before giving up on it.
' Bounded deliberately: a thread that will not stop must not take the caller
' down with it, and reporting that it did not stop is better than blocking
' forever inside cleanup.
Private Const OBSERVER_JOIN_MS As Long = 5000



'---------------------------------------------------------------------------------------
' Procedure : Show
' Author    : Adam Waller
' Date      : 1/13/2021
' Purpose   : Show the Version Control System main form
'---------------------------------------------------------------------------------------
'
Public Sub Show()
    DoCmd.OpenForm "frmVCSMain"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : ShowOptions
' Author    : Adam Waller
' Date      : 3/4/2022
' Purpose   : Show the options form
'---------------------------------------------------------------------------------------
'
Public Sub ShowOptions()
    If Operation.Begin(eotOther) Then
        If DatabaseFileOpen Then
            Set modObjects.Options = Nothing
            DoCmd.OpenForm "frmVCSOptions"
        Else
            MsgBox2 "No Database Open", "Please open a database file before configuring VCS options.", , vbInformation
            Operation.Finish eorCanceled
        End If
    End If
End Sub


'---------------------------------------------------------------------------------------
' Procedure : Export
' Author    : Adam Waller
' Date      : 1/13/2021
' Purpose   : Export the source code for the current database. Returns False when the
'           : export did not run to the end: refused, stopped by a check, or failed.
'---------------------------------------------------------------------------------------
'
Public Function Export(Optional ByVal strExportFolder As String) As Boolean
    Export = RunExportTo(strExportFolder, ecfAllObjects)
End Function


'---------------------------------------------------------------------------------------
' Procedure : FullExport
' Author    : Adam Waller
' Date      : 1/26/2026
' Purpose   : Force a full export of all objects (ignoring Fast Save). Returns False
'           : as Export does.
'---------------------------------------------------------------------------------------
'
Public Function FullExport(Optional ByVal strExportFolder As String) As Boolean
    FullExport = RunExportTo(strExportFolder, ecfAllObjects, True)
End Function


'---------------------------------------------------------------------------------------
' Procedure : ExportVBA
' Author    : Adam Waller
' Date      : 4/1/2022
' Purpose   : Export just the VBA related components. Returns False as Export does.
'---------------------------------------------------------------------------------------
'
Public Function ExportVBA(Optional ByVal strExportFolder As String) As Boolean
    ExportVBA = RunExportTo(strExportFolder, ecfVBAItems)
End Function


'---------------------------------------------------------------------------------------
' Procedure : RunExportTo
' Author    : Adam Waller
' Date      : 11/27/2026
' Purpose   : Run a form-driven export, to strExportFolder when one is given. An export
'           : to another folder has no index, so it exports every object in scope.
'---------------------------------------------------------------------------------------
'
Private Function RunExportTo(strExportFolder As String, intFilter As eContainerFilter, _
    Optional blnFullExport As Boolean = False) As Boolean

    Dim strError As String

    strError = RequestExportFolder(strExportFolder)
    If Len(strError) > 0 Then
        ReportExportFolderError strError
        Exit Function
    End If

    RunExportTo = RunExport(intFilter, , blnFullExport Or Len(strExportFolder) > 0)
    Operation.PendingExportFolder = vbNullString

End Function


'---------------------------------------------------------------------------------------
' Procedure : RequestExportFolder
' Author    : Adam Waller
' Date      : 11/27/2026
' Purpose   : Check an export folder override and stage it for the next operation.
'           : Returns an error message, or empty when the folder may be used (or none
'           : was given). A folder holding a vcs-index.idx is some database's export
'           : folder; an export to another folder runs without an index, so writing
'           : there would overwrite that database's source files unchecked.
'---------------------------------------------------------------------------------------
'
Private Function RequestExportFolder(ByVal strExportFolder As String) As String

    Dim strFolder As String

    If Len(strExportFolder) = 0 Then Exit Function

    strFolder = StripSlash(FSO.GetAbsolutePathName(strExportFolder)) & PathSep
    If FSO.FileExists(strFolder & "vcs-index.idx") Then
        RequestExportFolder = T("{0} holds a vcs-index.idx, so it is the export folder of a " & _
            "database. Export to an empty folder, or to one an earlier export to another " & _
            "folder created.", var0:=strFolder)
        Exit Function
    End If

    VerifyPath strFolder & "vcs-options.json"
    Operation.PendingExportFolder = strFolder

End Function


'---------------------------------------------------------------------------------------
' Procedure : ReportExportFolderError
' Author    : Adam Waller
' Date      : 11/27/2026
' Purpose   : Report a refused export folder from an export that returns only a Boolean.
'           : No operation began, so an MCP caller hears it from this callback.
'---------------------------------------------------------------------------------------
'
Private Sub ReportExportFolderError(strError As String)
    If MCP.IsActive Then
        MCP.PostCallback "error", -1, -1, strError
    Else
        MsgBox2 T("Cannot Export to This Folder"), strError, , vbExclamation
    End If
End Sub


'---------------------------------------------------------------------------------------
' Procedure : ExportSelected
' Author    : Adam Waller
' Date      : 2/21/2023
' Purpose   : Export the selected object
'---------------------------------------------------------------------------------------
'
Public Sub ExportSelected()

    Dim objSelected As AccessObject

    Set objSelected = GetSelectedNavPaneObject
    If objSelected Is Nothing Then
        MsgBox2 "Please Select an Object First", _
            "Select a single object in the Navigation Pane to export (this item must have the keyboard focus).", _
            "If you are using a non-English version of Access and it is still not working, please open an issue on GitHub to add support for your language.", vbInformation
    Else
        ' Export the item
        RunExport , objSelected
    End If

End Sub


'---------------------------------------------------------------------------------------
' Procedure : RunExport
' Author    : Adam Waller
' Date      : 4/1/2022
' Purpose   : Handle different kinds of exports based on filter
'---------------------------------------------------------------------------------------
'
Private Function RunExport(Optional intFilter As eContainerFilter = ecfAllObjects, Optional objItem As AccessObject, Optional blnFullExport As Boolean = False) As Boolean
    DoCmd.OpenForm "frmVCSMain", , , , , acHidden
    With Form_frmVCSMain
        If objItem Is Nothing Then
            .intContainerFilter = intFilter
        Else
            Set .objSingleObject = objItem
        End If
        ' Set full export checkbox if requested
        If blnFullExport Then .chkFullExport = True
        .Visible = True
        .cmdExport_Click
        RunExport = .blnLastExportSucceeded
        If Operation.ErrorLevel < eelError Then .AutoClose
    End With
End Function


'---------------------------------------------------------------------------------------
' Procedure : Build
' Author    : Adam Waller
' Date      : 3/30/2022
' Purpose   : Initiate a full build from source
'---------------------------------------------------------------------------------------
'
Public Sub Build(Optional ByVal strSourceFolder As String)
    DoCmd.OpenForm "frmVCSMain", , , , , acHidden
    With Form_frmVCSMain
        ' Make sure we are doing a full build.
        If Not .chkFullBuild Then .chkFullBuild = True
        .strSourcePath = strSourceFolder
        .cmdBuild_Click
    End With
End Sub


'---------------------------------------------------------------------------------------
' Procedure : MergeBuild
' Author    : Adam Waller
' Date      : 2/21/2023
' Purpose   : Merge modified source files into the existing database.
'---------------------------------------------------------------------------------------
'
Public Sub MergeBuild()
    DoCmd.OpenForm "frmVCSMain", , , , , acHidden
    With Form_frmVCSMain
        ' See if merge build is available
        If .chkFullBuild.Enabled Then
            ' Initiate the merge build
            .chkFullBuild = False
            .cmdBuild_Click
        Else
            MsgBox2 T("Merge Build Not Available"), _
                T("A full build or full export must be performed before you can merge from source."), _
                T("Please perform a full build or full export of this database first."), vbInformation
        End If
    End With
End Sub


'---------------------------------------------------------------------------------------
' Procedure : BuildHeadless
' Author    : Adam Waller
' Date      : 8/12/2026
' Purpose   : Full build from source for unattended callers. Unlike Build, this runs
'           : synchronously and returns a machine-readable result, so a CI pipeline can
'           : tell success from failure without scraping the log or watching the UI.
'           :
'           : Pass strSourceFolder to build from a specific folder, or omit it to use
'           : the export folder configured for the currently open database.
'           :
'           : Pass strOutputPath (a full path) to build to a different file, as
'           : Build As... does. Omit it to build to the file named in the source files.
'           :
'           : Returns JSON: {"success":true/false, "logPath":"...", "errorCount":0,
'           :   "warningCount":0, "durationMs":0, "databasePath":"...", "error":"..."}
'---------------------------------------------------------------------------------------
'
Public Function BuildHeadless(Optional ByVal strSourceFolder As String, _
    Optional ByVal strOutputPath As String) As String
    BuildHeadless = RunHeadlessBuild(strSourceFolder, True, strOutputPath)
End Function


'---------------------------------------------------------------------------------------
' Procedure : InstallHeadless
' Author    : bclothier
' Date      : 9/24/2026
' Purpose   : Install this add-in file to the configured install folder, returning a
'           : machine-readable result. The headless counterpart to the Install button
'           : on frmVCSInstall, and to the /cmd INSTALL command line.
'           :
'           : WHY THIS EXISTS RATHER THAN A COMMAND LINE. `/cmd INSTALL` is only
'           : reachable by launching MSACCESS.EXE, and a command-line Access ALWAYS
'           : creates a visible main window -- measured: it appears within 700 ms, and
'           : neither /nostartup nor a hidden WshShell window style prevents it. On an
'           : unattended rebuild that window flashes up and vanishes after the build
'           : has already finished, which reads as a fault rather than as progress.
'           :
'           : An Access created over COM has no window at all -- also measured, and it
'           : stays at MainWindowHandle=0 even after opening a database. So an install
'           : driven through this entry point is genuinely silent, and it reports its
'           : outcome as a return value instead of through a status file the caller has
'           : to poll. That is the difference the worker exists to make: a result, not
'           : a side channel.
'           :
'           : Returns JSON: {"success":true/false, "installedPath":"...", "error":"..."}
'---------------------------------------------------------------------------------------
'
Public Function InstallHeadless() As String

    Dim dResult As Dictionary
    Dim intPriorMode As eInteractionMode

    LogUnhandledErrors
    On Error GoTo ErrHandler

    Set dResult = New Dictionary
    intPriorMode = Operation.InteractionMode

    ' THIS FILE INSTALLS ITSELF, so it has to BE the add-in being installed. Refused
    ' rather than guessed: an install driven from some other database would copy the
    ' wrong file to the install folder, and the mistake would look like a success.
    If Not DatabaseFileOpen Then
        dResult.Add "success", False
        dResult.Add "error", "No database is open, so there is nothing to install."
        InstallHeadless = ConvertToJson(dResult)
        Exit Function
    End If

    ' Silent for the same reason BuildHeadless is: MsgBox2 prompts route to the log
    ' and return their default answer, and nothing modal can appear in a process with
    ' no interactive user. Restored on every path out.
    Operation.Source = eosExternalAPI
    Operation.ForceUnattended = True
    Operation.InteractionMode = eimSilent

    modResource.VerifyResources
    modInstall.GetInstallSettings

    ' The same call AutoRun makes for /cmd INSTALL, with the saved preferences rather
    ' than parameter defaults -- so an unattended reinstall cannot silently re-enable
    ' a helper script the user deliberately turned off.
    '
    ' blnOpenAfterInstall is FALSE here regardless of the saved setting. It exists to
    ' reopen the add-in so it can show "Installation Complete!" and quit, which is a
    ' batch-file-era way of reporting that this function replaces by returning.
    ' blnQuitWhenDone IS FALSE, and it is what makes this function able to return at
    ' all. InstallVCSAddin normally ends with DoCmd.Quit, which is right when the
    ' installer owns the process. Called synchronously over COM it ends the VBA stack
    ' mid-procedure instead: the caller receives error 40040 for an install that
    ' already succeeded -- measured, with the installed file written and the call
    ' reported as a failure. It also suppresses the status file the worker owns.
    modInstall.InstallVCSAddin modInstall.GetInstallSettings.blnTrustAddInFolder, _
        modInstall.GetInstallSettings.blnUseRibbonAddIn, _
        False, _
        modInstall.GetInstallSettings.strInstallFolder, _
        modInstall.GetInstallSettings.blnUseCompiledAddIn, _
        modInstall.GetInstallSettings.blnUseWorker, _
        False

    Operation.ForceUnattended = False
    Operation.InteractionMode = intPriorMode

    ' VERIFY BY OBSERVED EFFECT, because returning without raising is not evidence.
    ' InstallVCSAddin is a Sub that handles its own failures with GoTo CleanExit --
    ' an exclusive default open mode, a source that equals the destination, a failed
    ' file copy -- and every one of those comes back here looking exactly like
    ' success. Reporting True on "did not raise" would hand the caller a verdict the
    ' procedure never actually gave.
    Dim strInstalled As String
    strInstalled = modInstall.GetInstalledAddInFileName

    If Not FSO.FileExists(strInstalled) Then
        dResult.Add "success", False
        dResult.Add "error", "The install reported no error, but no add-in file is " & _
            "present at " & strInstalled & "."
        InstallHeadless = ConvertToJson(dResult)
        Exit Function
    End If

    dResult.Add "success", True
    dResult.Add "installedPath", strInstalled
    InstallHeadless = ConvertToJson(dResult)
    Exit Function

ErrHandler:
    Operation.ForceUnattended = False
    Operation.InteractionMode = intPriorMode
    Set dResult = New Dictionary
    dResult.Add "success", False
    dResult.Add "error", Err.Description
    dResult.Add "errorNumber", CLng(Err.Number)
    InstallHeadless = ConvertToJson(dResult)

End Function


'---------------------------------------------------------------------------------------
' Procedure : MergeHeadless
' Author    : Adam Waller
' Date      : 8/12/2026
' Purpose   : Merge changed source files into the open database for unattended callers.
'           : The headless counterpart to MergeBuild, returning the same JSON shape as
'           : BuildHeadless. Requires an open database.
'---------------------------------------------------------------------------------------
'
Public Function MergeHeadless(Optional ByVal strSourceFolder As String) As String
    MergeHeadless = RunHeadlessBuild(strSourceFolder, False)
End Function


'---------------------------------------------------------------------------------------
' Procedure : RunHeadlessBuild
' Author    : Adam Waller
' Date      : 8/12/2026
' Purpose   : Shared implementation for BuildHeadless / MergeHeadless.
'           :
'           : Deliberately bypasses clsVersionControl.Build, which opens frmVCSMain and
'           : hands the work to SetTimer "Build" -- that returns before the build starts,
'           : so there is nothing to report. The timer exists to release the form
'           : reference before a same-named form is imported, which cannot matter here
'           : because no form is opened. modBuild.Build is called directly instead, and
'           : reports back through its dOutcome out-param (Operation.Finish releases the
'           : Log singleton, so the log path cannot be read after the call returns).
'---------------------------------------------------------------------------------------
'
Private Function RunHeadlessBuild(ByVal strSourceFolder As String, _
    ByVal blnFullBuild As Boolean, Optional ByVal strOutputPath As String) As String

    Dim dResult As Dictionary
    Dim dOutcome As Dictionary
    Dim intPriorMode As eInteractionMode
    Dim varKey As Variant
    Dim intOperationType As eOperationType
    Dim cTrapping As clsVbeErrorTrappingScope
    Dim strOutputError As String

    LogUnhandledErrors
    On Error GoTo ErrHandler

    ' Cover preflight and the operation itself. Operation.Begin will save the
    ' already-raised mode and restore it on Finish; this scope then puts the
    ' caller's original value back.
    Set cTrapping = BeginVbeErrorTrappingScope(eetBreakOnUnhandledErrors)

    Set dResult = New Dictionary

    ' Captured before anything can fail, so the error handler always restores the
    ' caller's own mode rather than assuming it was the default.
    intPriorMode = Operation.InteractionMode

    ' A merge updates the database that is open; a full build can create one.
    ' Checked first, since CurrentProject cannot be read with nothing open.
    If Not DatabaseFileOpen Then
        If Not blnFullBuild Then
            SetPreflightError dResult, "No database is currently open. A merge requires an open database."
            RunHeadlessBuild = ConvertToJson(dResult)
            Exit Function
        End If

    ' The add-in cannot rebuild itself out from under the code that is running.
    ' (RebuildAddIn exists for that, and drives a separate Access instance.)
    ElseIf StrComp(CodeProject.FullName, CurrentProject.FullName, vbTextCompare) = 0 Then
        SetPreflightError dResult, "Cannot build the add-in from within itself. Use RebuildAddIn instead."
        RunHeadlessBuild = ConvertToJson(dResult)
        Exit Function
    End If

    ' Fall back to the export folder configured for the open database.
    If Len(strSourceFolder) = 0 Then
        If DatabaseFileOpen Then strSourceFolder = Options.GetExportFolder
    End If
    If Len(strSourceFolder) = 0 Then
        SetPreflightError dResult, "No source folder specified, and none could be determined " & _
            "from the current database."
        RunHeadlessBuild = ConvertToJson(dResult)
        Exit Function
    End If
    If Not FolderHasVcsOptionsFile(strSourceFolder) Then
        SetPreflightError dResult, "Source files not found in folder: " & strSourceFolder
        RunHeadlessBuild = ConvertToJson(dResult)
        Exit Function
    End If
    If Len(strOutputPath) Then strOutputError = GetBuildOutputPathError(strOutputPath)
    If Len(strOutputError) Then
        SetPreflightError dResult, strOutputError
        RunHeadlessBuild = ConvertToJson(dResult)
        Exit Function
    End If

    ' Silent mode routes MsgBox2 prompts to the log and returns their default answer,
    ' and suppresses the progress form. Set before Begin, which raises its own modal
    ' dialog when it refuses -- exactly the prompt an unattended session cannot answer.
    ' Restored on every path out, so a session that called this once is not left silent.
    Operation.ForceUnattended = True
    Operation.InteractionMode = eimSilent

    intOperationType = IIf(blnFullBuild, eotBuild, eotMerge)
    If Not Operation.Begin(intOperationType) Then
        Operation.ForceUnattended = False
        Operation.InteractionMode = intPriorMode
        SetPreflightError dResult, "Could not begin operation (another operation may be running)"
        RunHeadlessBuild = ConvertToJson(dResult)
        Exit Function
    End If

    ' Seed the outcome so a build that dies before CleanUp still reports a failure
    ' rather than an empty result.
    Set dOutcome = New Dictionary
    dOutcome.Add "success", False

    modBuild.Build strSourceFolder, blnFullBuild, ecfAllObjects, strOutputPath, , dOutcome
    CompleteBuildOperation CBool(dOutcome("success"))

    For Each varKey In dOutcome.Keys
        dResult.Add CStr(varKey), dOutcome(varKey)
    Next varKey
    If Not dResult("success") Then
        dResult.Add "error", IIf(blnFullBuild, "Build", "Merge") & _
            " did not complete successfully. Check the log for details."
    End If

    RunHeadlessBuild = ConvertToJson(dResult)
    Exit Function

ErrHandler:
    CompleteBuildOperation False
    If Operation.Status <> eosReady Then
        Operation.ForceUnattended = False
        Operation.InteractionMode = intPriorMode
    End If
    Set dResult = New Dictionary
    dResult.Add "success", False
    dResult.Add "error", Err.Description
    dResult.Add "errorNumber", CLng(Err.Number)
    RunHeadlessBuild = ConvertToJson(dResult)

End Function


'---------------------------------------------------------------------------------------
' Procedure : SetPreflightError
' Author    : Adam Waller
' Date      : 8/12/2026
' Purpose   : Populate a preflight failure result for the headless build entry points.
'---------------------------------------------------------------------------------------
'
Private Sub SetPreflightError(dResult As Dictionary, strError As String)
    dResult.Add "success", False
    dResult.Add "error", strError
End Sub


'---------------------------------------------------------------------------------------
' Procedure : BuildAs
' Author    : Adam Waller
' Date      : 7/8/2023
' Purpose   : Build the source files to a new file name or location.
'           : If source files are identified for the currently open database, it will
'           : build from those files. Otherwise it will ask the use to select a folder
'           : with source files.
'---------------------------------------------------------------------------------------
'
Public Sub BuildAs()

    Dim strNewDbPath As String
    Dim strSourceFolder As String

    If Not Operation.Begin(eotBuild) Then Exit Sub

    ' See if we can find source files for the currently open database.
    If DatabaseFileOpen Then
        If FolderHasVcsOptionsFile(Options.GetExportFolder) Then
            ' Get the source folder location.
            strSourceFolder = Options.GetExportFolder
        End If
    End If

    ' If we aren't doing the current database, then prompt user to find a folder
    ' with source files to use for the build.
    If strSourceFolder = vbNullString Then

        ' Show a folder picker to select the file with source code.
        With Application.FileDialog(msoFileDialogFolderPicker)
            .AllowMultiSelect = False
            .ButtonName = "Select Source Files Folder"
            .Title = "Select Source Folder"
            .Show
            If .SelectedItems.Count > 0 Then
                ' Selected a folder
                If FolderHasVcsOptionsFile(.SelectedItems(1)) Then
                    ' Has source files
                    strSourceFolder = .SelectedItems(1) & PathSep
                Else
                    MsgBox2 "Source files not found", "Required source files were not found in this folder.", _
                        "You selected: " & .SelectedItems(1), vbExclamation
                    Operation.Finish eorCanceled
                    Exit Sub
                End If
            Else
                ' Canceled dialog
                Operation.Finish eorCanceled
                Exit Sub
            End If
        End With
    End If

    ' At this point, we should have identified the source files folder.
    ' Now, we need to get the desired new database file name.
    With Application.FileDialog(msoFileDialogSaveAs)
        .AllowMultiSelect = False
        .ButtonName = "Build Here"
        .Title = "Build New Database File"
        If DatabaseFileOpen Then
            .InitialFileName = CurrentProject.FullName
        Else
            .InitialFileName = GetOriginalDbFullPathFromSource(strSourceFolder)
        End If
        .Show
        ' Return path to new file
        If .SelectedItems.Count > 0 Then strNewDbPath = .SelectedItems(1)
    End With

    ' Proceed with build if we have the new path.
    If Len(strNewDbPath) Then
        modBuild.Build strSourceFolder, True, , strNewDbPath
        CompleteBuildOperation True
    Else
        Operation.Finish eorCanceled
    End If

End Sub


'---------------------------------------------------------------------------------------
' Procedure : MergeAllSource
' Author    : Adam Waller
' Date      : 5/16/2023
' Purpose   : Merge ALL source files into the current database, regardless of modified
'           : status. (Used for testing and development purposes.)
'---------------------------------------------------------------------------------------
'
Public Sub MergeAllSource()
    If Operation.Begin(eotMerge) Then
        modBuild.MergeAllSource
        If Operation.ErrorLevel = eelCritical Then
            Operation.Finish eorFailed
        Else
            Operation.Finish eorSuccess
        End If
    End If
End Sub


'---------------------------------------------------------------------------------------
' Procedure : LoadSelected
' Author    : Adam Waller
' Date      : 2/21/2023
' Purpose   : Load the selected item from source files
'---------------------------------------------------------------------------------------
'
Public Sub LoadSelected()

    Dim objSelected As AccessObject
    Dim cComponentClass As IDbComponent
    Dim strObjectName As String
    Dim strSourceFilePath As String

    If Not Operation.Begin(eotMerge) Then Exit Sub

    Set objSelected = GetSelectedNavPaneObject
    If objSelected Is Nothing Then
        MsgBox2 "Please Select an Object First", _
            "Select a single object in the Navigation Pane to reload from source (this item must have the keyboard focus).", _
            "If you are using a non-English version of Access and it is still not working, please open an issue on GitHub to add support for your language.", vbInformation
        Operation.Finish eorCanceled
    Else
        ' Remove all object references to selected item
        Set cComponentClass = GetClassFromObject(objSelected)
        With cComponentClass
            strObjectName = .Name
            strSourceFilePath = .SourceFile
            Set .DbObject = Nothing
        End With
        Set objSelected = Nothing

        ' Import the object from source files
        DoCmd.OpenForm "frmVCSMain", , , , , acHidden
        Form_frmVCSMain.StartBuild False
        LoadSingleObject cComponentClass, strObjectName, strSourceFilePath
        Form_frmVCSMain.FinishBuild False
        CompleteLoadSingleObject IIf(Operation.ErrorLevel >= eelCritical, eorFailed, eorSuccess)
    End If

End Sub


'---------------------------------------------------------------------------------------
' Procedure : Options
' Author    : Adam Waller
' Date      : 1/13/2021
' Purpose   : Access the options singleton. This must be a property, not a Function:
'           : `Set Options = Nothing` inside this class binds to the local name, and a
'           : Function has no setter (error 438). That left EndSession reporting
'           : failure after deleting the override file, and the two On Error Resume Next
'           : reloads (single-object export, scoped sync) silently keeping a cached
'           : instance whose session overrides never reverted.
'---------------------------------------------------------------------------------------
'
Public Property Get Options() As clsOptions
    Set Options = modObjects.Options
End Property
Public Property Set Options(cNewOptions As clsOptions)
    Set modObjects.Options = cNewOptions
End Property


'---------------------------------------------------------------------------------------
' Procedure : OpenRepository
' Author    : Adam Waller
' Date      : 2/8/2025
' Purpose   : Open the configured tool for interacting with the repository.
'           : (I.e GitHub Desktop or SourceTree)
'---------------------------------------------------------------------------------------
'
Public Sub OpenRepository()

    Dim strFolder As String
    Dim strPath As String

    ' Build quoted path to source folder
    strFolder = """" & StripSlash(Options.GetExportFolder) & """"

    ' Launch user-specified tool
    Select Case Nz2(GetSetting(PROJECT_NAME, "Options", "Open Repository Tool"), 0)
        Case eraUndefined
            MsgBox2 "No Repository Tool Selected", _
                "Please choose a program to launch in the add-in Options", _
                "GitHub Desktop is a great choice for most users", vbInformation

        Case eraGitHubDesktop
            ' Open GitHub Desktop, and switch to the relevant repository.
            ' Utilizes a built-in batch file installed as a part of GitHub Desktop
            ShellEx "GitHub.bat", strFolder, , False

        Case eraVSCode  ' Visual Studio Code
            ShellEx "code", "--reuse-window " & strFolder, , False

        Case eraSourceTree
            ' Look up install path for SourceTree
            strPath = RegRead("HKCU\Software\Microsoft\Windows\CurrentVersion\Uninstall\SourceTree\InstallLocation")
            ' Check install for all users
            If strPath = vbNullString Then strPath = RegRead("HKLM\Software\Microsoft\Windows\CurrentVersion\Uninstall\SourceTree\InstallLocation")
            If Len(strPath) Then
                Shell FSO.BuildPath(strPath, "SourceTree.exe") & " -f " & strFolder
                AppActivate "Sourcetree", True  ' Try to switch to this window
            Else
                MsgBox2 "SourceTree Not Found", "Path to SourceTree.exe could not be found in the Windows Registry", , vbExclamation
            End If

        Case eraTortoiseGit
            ' See discussion in #580 regarding command to use here
            ShellEx "TortoiseGitProc.exe", "/command:repostatus /closeonend:0 /path:" & strFolder

    End Select

End Sub


'---------------------------------------------------------------------------------------
' Procedure : OpenSourceFolder
' Author    : Adam Waller
' Date      : 4/1/2022
' Purpose   : Open the source files folder for the current project
'---------------------------------------------------------------------------------------
'
Public Sub OpenSourceFolder()
    Shell "explorer """ & Options.GetExportFolder & """", vbNormalFocus
End Sub


'---------------------------------------------------------------------------------------
' Procedure : OpenExportLog
' Author    : Adam Waller
' Date      : 4/1/2022
' Purpose   : Open the export log file
'---------------------------------------------------------------------------------------
'
Public Sub OpenExportLog()
    OpenLog "Export"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : OpenBuildLog
' Author    : Adam Waller
' Date      : 4/1/2022
' Purpose   : Open the build log file
'---------------------------------------------------------------------------------------
'
Public Sub OpenBuildLog()
    OpenLog "Build"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : OpenLog
' Author    : Adam Waller
' Date      : 4/1/2022
' Purpose   : Open the most recent log file matching the base name (e.g., "Export")
'---------------------------------------------------------------------------------------
'
Private Sub OpenLog(strBaseName As String)

    Dim strFolder As String
    Dim strPath As String
    Dim oFolder As Object
    Dim oFile As Object
    Dim strNewest As String

    ' Look in the logs subfolder
    strFolder = FSO.BuildPath(Options.GetExportFolder, "logs")

    If FSO.FolderExists(strFolder) Then
        Set oFolder = FSO.GetFolder(strFolder)
        ' Find the most recent file matching pattern (alphabetical = chronological with timestamp naming)
        For Each oFile In oFolder.Files
            If oFile.Name Like strBaseName & "_*.log" Then
                If oFile.Path > strNewest Then strNewest = oFile.Path
            End If
        Next oFile
    End If

    If Len(strNewest) > 0 Then
        ' Note that the parentheses around the path are required for this to work.
        CreateObject("Shell.Application").Open (strNewest)
    Else
        strPath = FSO.BuildPath(strFolder, strBaseName & "_*.log")
        MsgBox2 "Log File Not Found", "Could not find any log files matching:", strPath, vbExclamation
    End If

End Sub


'---------------------------------------------------------------------------------------
' Procedure : ReloadRibbon
' Author    : Adam Waller
' Date      : 4/1/2022
' Purpose   : Reload the add-in ribbon to reflect changes in XML source
'---------------------------------------------------------------------------------------
'
Public Sub ReloadRibbon()
    modCOMAddIn.ReloadRibbon
End Sub


'---------------------------------------------------------------------------------------
' Procedure : RebuildAddIn
' Author    : Adam Waller
' Date      : 5/8/2026
' Purpose   : Rebuild the VCS add-in from source files and install it.
'           : Access will close during this process.
'           : Source path is resolved from (1) the optional argument, (2) current
'           : database, (3) registry, or (4) a folder picker dialog (interactive only).
'           : Returns JSON describing launch or refusal. Unattended callers (MCP/API)
'           : must pass a source folder if it cannot be derived. The rebuild refuses
'           : when another Access process in the session holds one of the files it must
'           : replace, or cannot be asked which files it holds. Other instances are only
'           : reported, never closed.
'---------------------------------------------------------------------------------------
'
Public Function RebuildAddIn(Optional ByVal strSourceFolder As String, _
    Optional ByVal strCallbackInfo As String) As String

    Dim strPath As String
    Dim strDetail As String
    Dim strStatusFile As String
    Dim strPhaseStarted As String
    Dim strRepoFolder As String
    Dim strTargetFiles As String
    Dim lngOthers As Long
    Dim lngBlocking As Long
    Dim blnUnattended As Boolean
    Dim eimPrior As eInteractionMode
    Dim dResult As Dictionary
    Dim colOthers As Collection
    Dim varLine As Variant

    blnUnattended = (Operation.Source = eosMCPTool Or Operation.Source = eosExternalAPI)
    eimPrior = Operation.InteractionMode
    If blnUnattended Then Operation.InteractionMode = eimSilent

    Set dResult = New Dictionary

    ' THE ONE JOB WITH NO IN-PROCESS EQUIVALENT. Everything else degrades when the worker
    ' is turned off: a build proceeds without the accessibility probe, a save reports what
    ' the project's Saved flag actually says, an install runs entirely in VBA. A rebuild
    ' cannot, and not for want of trying -- Access cannot replace the add-in that is
    ' loaded in the session doing the replacing, which is the whole reason this work is
    ' handed to a process that outlives this one.
    '
    ' Checked BEFORE the source folder is resolved, so the user is not asked to pick a
    ' folder for an operation that cannot run, and nothing is built before the refusal --
    ' a half-finished rebuild strands the caller worse than never starting. (#727, #758)
    '
    ' The pieces still work by hand, so the message names them rather than reporting a
    ' bare failure: build from source, then install from the options form. Both run
    ' in-process and neither needs a worker. What is lost is the ORCHESTRATION -- close,
    ' wait, build, compile, install, report -- not the capability.
    If Not modInstall.UseWorker Then
        If Not blnUnattended Then
            MsgBox2 T("Background Worker Required"), _
                T("Rebuilding the add-in in one step requires the background worker, " & _
                "which is currently turned off."), _
                T("Build the add-in from source, then use Install on the options form to " & _
                "install the result. Alternatively, turn the background worker back on in " & _
                "the install options."), vbExclamation
        End If
        dResult.Add "success", False
        dResult.Add "status", "refused"
        dResult.Add "error", "The background worker is turned off, so the add-in cannot " & _
            "rebuild itself. Build from source and install from the options form instead."
        GoTo Finish
    End If

    ' Optional argument, then current project, then registry.
    If Len(strSourceFolder) > 0 Then
        strPath = StripSlash(strSourceFolder) & PathSep
    ElseIf StrComp(FSO.GetBaseName(CurrentProject.Name), ADDIN_BASENAME, vbTextCompare) = 0 Then
        strPath = CurrentProject.Path & PathSep & CurrentProject.Name & ".src" & PathSep
    Else
        strPath = GetSetting(PROJECT_NAME, "Install", "Source Path", vbNullString)
    End If

    ' Last resort: ask the user to pick the source folder (interactive only).
    If Len(strPath) = 0 Then
        If blnUnattended Then
            dResult.Add "success", False
            dResult.Add "status", "refused"
            dResult.Add "error", "sourceFolderRequired"
            GoTo Finish
        End If
        With Application.FileDialog(msoFileDialogFolderPicker)
            .Title = T("Select Add-In Source Folder")
            .ButtonName = T("Select")
            If .Show = True Then
                strPath = StripSlash(.SelectedItems(1)) & PathSep
            Else
                dResult.Add "success", False
                dResult.Add "status", "refused"
                dResult.Add "error", "cancelled"
                GoTo Finish
            End If
        End With
    End If

    ' Validate source folder exists
    If Not FSO.FolderExists(strPath) Then
        If Not blnUnattended Then
            MsgBox2 T("Source Folder Not Found"), _
                T("The source folder was not found:") & vbCrLf & strPath, _
                , vbExclamation
        End If
        dResult.Add "success", False
        dResult.Add "status", "refused"
        dResult.Add "error", "The source folder was not found: " & strPath
        GoTo Finish
    End If

    ' Claim the status file before anything that can refuse. The caller watches this path,
    ' and until now only the launch path ever wrote to it: a refusal returned its verdict
    ' in the JSON and left whatever the *previous* rebuild had written on disk, so a
    ' caller that polled -- as it is told to do -- read an earlier run's "complete" as the
    ' outcome of the attempt it had just made. Stamping here makes every attempt that has
    ' somewhere to write say so. The timestamp is explicit because the writer otherwise
    ' inherits it from the file it is replacing, and it stays fixed for the rest of the
    ' run, which is what lets a caller tell this attempt's records from the last one's.
    strStatusFile = GetRebuildStatusFilePath(strPath)
    strPhaseStarted = Format$(Now, "yyyy-mm-dd hh:nn:ss")
    WriteRebuildStatusFile strStatusFile, "starting", strPhaseStarted:=strPhaseStarted

    If Not FSO.FileExists(strPath & "vcs-options.json") Then
        If Not blnUnattended Then
            MsgBox2 T("Invalid Source Folder"), _
                T("The source folder does not contain the expected VCS source files.") & vbCrLf & strPath, _
                , vbExclamation
        End If
        dResult.Add "success", False
        dResult.Add "status", "refused"
        dResult.Add "error", "The source folder does not contain the expected VCS source files: " & strPath
        GoTo Finish
    End If

    ' Another Access process only matters if it holds a file this rebuild has to
    ' replace, because a loaded VBA project is what keeps that file open. An instance
    ' that never loaded the add-in locks nothing, so it is left alone rather than
    ' refused over. Instances that cannot be asked are counted as blocking: a busy one
    ' rejects the automation calls that would answer, arriving indistinguishable from an
    ' idle one, and an unknown answer must not be read as safe. Nothing is ever closed
    ' here -- report what was seen and let the caller decide.
    strTargetFiles = GetInstalledAddInFileName() & vbCrLf & GetBuildTargetFileName(strPath)
    lngOthers = GetOtherAccessInstances(strDetail, lngBlocking, strTargetFiles)
    If lngOthers < 0 Or lngBlocking <> 0 Then
        If lngOthers < 0 Then
            dResult.Add "success", False
            dResult.Add "status", "refused"
            dResult.Add "error", "Could not enumerate Access processes. " & strDetail
        Else
            Set colOthers = New Collection
            For Each varLine In Split(strDetail, vbCrLf)
                If Len(varLine) > 0 Then colOthers.Add CStr(varLine)
            Next varLine
            dResult.Add "success", False
            dResult.Add "status", "refused"
            dResult.Add "error", T("Rebuild refused: {0} other Access instance(s) hold a file " & _
                "this rebuild must replace, or could not be asked. Close them, then try again.", _
                var0:=lngBlocking)
            dResult.Add "otherInstances", colOthers
        End If
        If Not blnUnattended Then
            MsgBox2 T("Other Access Instances Running"), _
                Nz(dResult("error"), vbNullString), _
                strDetail, vbExclamation
        End If
        GoTo Finish
    End If

    ' /cmd INSTALL opens the repo .accda in a new process. If that folder is not a
    ' trusted location, autoexec raises a native untrusted-file MsgBox that nobody
    ' can dismiss, and the rebuild hangs.
    strRepoFolder = FSO.GetParentFolderName(StripSlash(strPath))
    If Not IsFolderTrusted(strRepoFolder) Then
        If Not blnUnattended Then
            MsgBox2 T("Trusted Location Required"), _
                T("The add-in folder is not a Microsoft Access trusted location:") & vbCrLf & strRepoFolder, _
                T("Add it in File > Options > Trust Center > Trusted Locations, then try again."), vbExclamation
        End If
        dResult.Add "success", False
        dResult.Add "status", "refused"
        dResult.Add "error", "The add-in folder is not a trusted location: " & strRepoFolder
        GoTo Finish
    End If

    ' Verify resource files are available
    VerifyResources

    ' The launching Access instance exits after the worker handoff, but the MCP callback
    ' server stays alive. Extract its address and operation id here so they can travel as
    ' shell-safe worker arguments and be reconstructed by the builder Access instance.
    If Len(strCallbackInfo) > 0 Then MCP.RegisterCallback strCallbackInfo

    ' Inherit the phaseStarted stamped when this attempt claimed the status file above.
    ' It marks when the attempt began rather than when it reached this line, and holding
    ' it constant is what makes it usable as this run's identity.
    WriteRebuildStatusFile strStatusFile, "launched"
    TraceToFile "RebuildAddIn: status=launched written"

    ' Launch the worker to handle the build and install disconnected
    TraceToFile "RebuildAddIn: calling Run_BuildAndInstall"
    Worker.Run_BuildAndInstall strPath, blnUnattended, strStatusFile, _
        strPhaseStarted, MCP.CallbackUrl, MCP.OperationId
    TraceToFile "RebuildAddIn: Run_BuildAndInstall returned"

    ' Shell() reports that a process was created, not that the script lived long enough
    ' to do anything, and a worker that dies on startup leaves the status file reading
    ' "launched" forever -- indistinguishable from a rebuild still in progress. The
    ' worker writes "building" as its first act, so waiting for the status to move is
    ' the only confirmation available that the handoff took.
    TraceToFile "RebuildAddIn: waiting for handoff"
    If Not WaitForRebuildHandoff(strStatusFile, REBUILD_HANDOFF_SECONDS) Then
        strDetail = T("The rebuild worker did not start within {0} seconds. Nothing was " & _
            "rebuilt, and this instance of Microsoft Access was left open.", _
            var0:=REBUILD_HANDOFF_SECONDS)
        WriteRebuildStatusFile strStatusFile, "launch-failed", strDetail
        dResult.Add "success", False
        dResult.Add "status", "launch-failed"
        dResult.Add "error", strDetail
        dResult.Add "statusFile", strStatusFile
        dResult.Add "logFolder", StripSlash(strPath) & PathSep & "logs"
        If Not blnUnattended Then
            MsgBox2 T("Rebuild Did Not Start"), strDetail, _
                T("Check that the helper script is present in the add-in folder."), vbExclamation
        End If
        GoTo Finish
    End If

    ' The worker is alive and will now close this instance itself, then wait for the
    ' process to go before building.
    '
    ' THIS INSTANCE NO LONGER CLOSES ITSELF, and the change is a crash fix rather than
    ' a tidy-up. An add-in whose own VBA calls Application.Quit on the instance hosting
    ' it crashes Access -- measured four times at an identical fault offset in VBE7.DLL,
    ' the VBA engine, because the library project is torn down while running the code
    ' that asked for it. Isolated by elimination: bare Access quits cleanly, the add-in
    ' opened AS a database quits cleanly, and the add-in loaded AS AN ADD-IN quits
    ' cleanly when something else does the quitting. Only self-quit crashes.
    '
    ' The old comment here said the worker "cannot attach to us and cannot quit us"
    ' because a file moniker will not bind to an add-in. That was true of MONIKERS. The
    ' worker binds by WINDOW HANDLE, which names one instance regardless of what it has
    ' open -- the same mechanism the uninstall job has always used to close its caller,
    ' and the reason that path never crashed.
    '
    ' The handle travels in the request, so there is nothing to arm and nothing to wait
    ' for here.
    TraceToFile "RebuildAddIn: handoff OK, worker will close this instance"

    dResult.Add "success", True
    dResult.Add "status", "launched"
    dResult.Add "statusFile", strStatusFile
    dResult.Add "logFolder", StripSlash(strPath) & PathSep & "logs"

Finish:
    ' Record the refusal for anyone polling the file rather than reading the return value.
    ' Handled here rather than at each refusal so a path added later cannot forget to.
    ' Refusals that never reached a valid source folder have nowhere to write and are
    ' also nowhere anyone could be polling, so they leave no record but the JSON below.
    If Len(strStatusFile) > 0 Then
        If dResult.Exists("status") Then
            If StrComp(Nz(dResult("status"), vbNullString), "refused", vbBinaryCompare) = 0 Then
                WriteRebuildStatusFile strStatusFile, "refused", _
                    Nz(dResult("error"), vbNullString)
            End If
        End If
        If Not dResult.Exists("statusFile") Then dResult.Add "statusFile", strStatusFile
        dResult.Add "phaseStarted", strPhaseStarted
    End If

    RebuildAddIn = ConvertToJson(dResult, JSON_WHITESPACE)
    If blnUnattended Then Operation.InteractionMode = eimPrior

End Function


'---------------------------------------------------------------------------------------
' Procedure : RepairColors
' Author    : Adam Waller
' Date      : 6/8/2021
' Purpose   : Reapply the color properties in the current database
'---------------------------------------------------------------------------------------
'
Public Sub RepairColors()
    If Operation.Begin(eotOther) Then
        RepairColorDefinitionBlocks
        Operation.Finish
    End If
End Sub


'---------------------------------------------------------------------------------------
' Procedure : SplitFiles
' Author    : Adam Waller
' Date      : 11/14/2023
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Sub SplitFiles()
    If Operation.Begin(eotOther) Then DoCmd.OpenForm "frmVCSSplitFiles"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : LocalizeLibraryReferences
' Author    : Adam Waller
' Date      : 5/4/2022
' Purpose   : Localize Access database libraries to files in same folder as the
'           : current database.
'---------------------------------------------------------------------------------------
'
Public Sub LocalizeLibraryReferences()
    If Operation.Begin(eotOther) Then
        modLibReference.LocalizeLibraryReferences True
        Operation.Finish
    End If
End Sub


'---------------------------------------------------------------------------------------
' Procedure : ActivateHook
' Author    : bclothier
' Date      : 3/28/2023
' Purpose   : Activates the hook for automatic export on save.
'---------------------------------------------------------------------------------------
'
Public Sub ActivateHook()
    If Operation.Begin(eotOther) Then
        If modExportOnSaveHook.ActivateHook = False Then
            MsgBox2 T("Error activating the hook"), , , vbCritical, T("Unable to activate hook")
        End If
        Operation.Finish
    End If
End Sub


'---------------------------------------------------------------------------------------
' Procedure : StandardizeLetterCasing
' Author    : Adam Waller
' Date      : 3/18/2026
' Purpose   : Apply standard letter casing rules to VBA identifiers.
'           : Requires a clsStandardLetterCasing module in the current project.
'           : If the module is not found, offers to create a starter template.
'           : Returns True when the rules were applied with no invalid entry, or when
'           : the starter template was created. A caller nobody can ask gets no
'           : template, and False.
'---------------------------------------------------------------------------------------
'
Public Function StandardizeLetterCasing() As Boolean

    Dim colResult As Collection
    Dim colIssues As New Collection
    Dim varChange As Variant
    Dim strDetails As String
    Dim strIssueDetails As String
    Dim lngShown As Long
    Const MaxDetailLines As Long = 10

    If Not Operation.Begin(eotOther) Then Exit Function

    Set colResult = modLetterCasing.StandardizeLetterCasing(colIssues)

    If colResult Is Nothing Then
        If vbYes = MsgBox2(T("Module Not Found"), _
            T("The clsStandardLetterCasing class module was not found in the current project."), _
            T("Would you like to create a starter template?"), _
            vbYesNo + vbQuestion, , vbNo) Then
            CreateLetterCasingTemplate
            StandardizeLetterCasing = True
        End If
    Else
        If colResult.Count > 0 Then
            lngShown = 0
            For Each varChange In colResult
                lngShown = lngShown + 1
                If lngShown <= MaxDetailLines Then
                    If Len(strDetails) > 0 Then strDetails = strDetails & vbCrLf
                    strDetails = strDetails & varChange
                End If
            Next varChange
            If colResult.Count > MaxDetailLines Then
                strDetails = strDetails & vbCrLf & T("... and {0} more (see export log for full list)", _
                    var0:=colResult.Count - MaxDetailLines)
            End If
            MsgBox2 T("Letter Casing Standardized"), _
                T("{0} correction(s) applied to VBA identifiers.", var0:=colResult.Count), _
                strDetails, vbInformation
        End If
        If colIssues.Count > 0 Then
            lngShown = 0
            For Each varChange In colIssues
                lngShown = lngShown + 1
                If lngShown <= MaxDetailLines Then
                    If Len(strIssueDetails) > 0 Then strIssueDetails = strIssueDetails & vbCrLf
                    strIssueDetails = strIssueDetails & varChange
                End If
            Next varChange
            If colIssues.Count > MaxDetailLines Then
                strIssueDetails = strIssueDetails & vbCrLf & T("... and {0} more (see export log for full list)", _
                    var0:=colIssues.Count - MaxDetailLines)
            End If
            MsgBox2 T("Invalid Letter Casing Entries"), _
                T("{0} invalid entry/entries found in clsStandardLetterCasing. Correct the module and run again.", _
                    var0:=colIssues.Count), _
                strIssueDetails, vbExclamation
        ElseIf colResult.Count = 0 Then
            MsgBox2 T("Letter Casing Consistent"), _
                T("All VBA identifiers already match the standard letter casing rules."), _
                , vbInformation
        End If
        StandardizeLetterCasing = (colIssues.Count = 0)
    End If

    Operation.Finish IIf(StandardizeLetterCasing, eorSuccess, eorFailed)

End Function


'---------------------------------------------------------------------------------------
' Procedure : CreateLetterCasingTemplate
' Author    : Adam Waller
' Date      : 3/18/2026
' Purpose   : Create a starter clsStandardLetterCasing module in the current project
'           : and open it in the VBE for editing.
'---------------------------------------------------------------------------------------
'
Private Sub CreateLetterCasingTemplate()

    Dim cmp As VBIDE.VBComponent
    Dim strCode As String

    Set cmp = CurrentVBProject.VBComponents.Add(vbext_ct_ClassModule)
    cmp.Name = "clsStandardLetterCasing"

    strCode = "'---------------------------------------------------------------------------------------" & vbCrLf & _
              "' Module    : clsStandardLetterCasing" & vbCrLf & _
              "' Purpose   : Enforce consistent letter casing for VBA identifiers." & vbCrLf & _
              "'           : Add one Dim line per identifier: Dim IdentifierName 'IdentifierName" & vbCrLf & _
              "'           : The comment holds the canonical casing. Run Standardize Letter Casing" & vbCrLf & _
              "'           : from the ribbon to apply, or it runs automatically on export and build." & vbCrLf & _
              "'           : See: https://nolongerset.com/standardizelettercasing/" & vbCrLf & _
              "'---------------------------------------------------------------------------------------" & vbCrLf & _
              "Option Compare Database" & vbCrLf & _
              "Option Explicit" & vbCrLf & _
              vbCrLf & _
              "' Add identifiers below (one per line):" & vbCrLf & _
              "Dim i 'i" & vbCrLf & _
              "Dim strSql 'strSql"

    cmp.CodeModule.InsertLines 1, strCode

    MsgBox2 T("Template Created"), _
        T("The clsStandardLetterCasing class module has been added to your project."), _
        T("Add Dim lines for identifiers whose casing you want to standardize, then run this command again."), _
        vbInformation

    ' Save the module in the Access database components before opening
    DoCmd.Save acModule, cmp.Name
    DoEvents
    DoCmd.OpenModule "clsStandardLetterCasing"

End Sub


'---------------------------------------------------------------------------------------
' Procedure : ExportObject
' Author    : Adam Waller
' Date      : 4/14/2026
' Purpose   : Export a single named object by type and name.
'           : Accepts any type string recognized by ResolveComponentType (singular,
'           : plural, or alias forms). For core Access objects the name is required;
'           : for single-file component types the name is ignored.
'           : Returns JSON: {"success":true/false, "logPath":"...", "sourceFile":"...", "error":"..."}
'           : sourceFile is the full path of the source file written for the object (for a
'           : single-file component type, that type's file); it is present only when that
'           : file exists after the export.
'           : Public method for external API access (e.g., via MCP tools).
'---------------------------------------------------------------------------------------
'
Public Function ExportObject(ByVal strObjectType As String, Optional ByVal strObjectName As String, _
    Optional ByVal strExportFolder As String) As String

    Dim intComponentType As eDatabaseComponentType
    Dim objItem As AccessObject
    Dim cComponent As IDbComponent
    Dim cItem As IDbComponent
    Dim dItems As Dictionary
    Dim varKey As Variant
    Dim blnFound As Boolean
    Dim dResult As Dictionary
    Dim strSourceFile As String
    Dim blnBegun As Boolean
    Dim strError As String

    LogUnhandledErrors
    On Error GoTo ErrHandler

    Set dResult = New Dictionary

    If Len(strExportFolder) > 0 Then
        If FSO.FileExists(StripSlash(FSO.GetAbsolutePathName(strExportFolder)) & PathSep & "vcs-index.idx") Then
            dResult.Add "success", False
            dResult.Add "error", RequestExportFolder(strExportFolder)
            dResult.Add "error_pattern", "export_folder_has_index"
            ExportObject = ConvertToJson(dResult)
            Exit Function
        End If
    End If

    ' Resolve type string to eDatabaseComponentType via the shared helper
    intComponentType = ResolveComponentType(strObjectType)
    If intComponentType = -1 Then
        dResult.Add "success", False
        dResult.Add "error", "Unknown object type: " & strObjectType & _
            ". See ResolveComponentType in modContainers for accepted values."
        ExportObject = ConvertToJson(dResult)
        Exit Function
    End If

    ' Branch based on whether this is a core AccessObject type
    Select Case intComponentType
        Case edbQuery, edbForm, edbReport, edbModule, edbTableDef, edbMacro
            ' --- Core AccessObject path (uses ExportSingleObject) ---
            If Len(strObjectName) = 0 Then
                dResult.Add "success", False
                dResult.Add "error", "Object name is required for type: " & strObjectType
                ExportObject = ConvertToJson(dResult)
                Exit Function
            End If

            On Error Resume Next
            Select Case intComponentType
                Case edbQuery:      Set objItem = CurrentData.AllQueries(strObjectName)
                Case edbForm:       Set objItem = CurrentProject.AllForms(strObjectName)
                Case edbReport:     Set objItem = CurrentProject.AllReports(strObjectName)
                Case edbModule:     Set objItem = CurrentProject.AllModules(strObjectName)
                Case edbTableDef:   Set objItem = CurrentData.AllTables(strObjectName)
                Case edbMacro:      Set objItem = CurrentProject.AllMacros(strObjectName)
            End Select
            On Error GoTo ErrHandler

            If objItem Is Nothing Then
                dResult.Add "success", False
                dResult.Add "error", "Object not found: " & strObjectType & " '" & strObjectName & "'"
                ExportObject = ConvertToJson(dResult)
                Exit Function
            End If

            ' Begin operation and delegate to ExportSingleObject
            strError = RequestExportFolder(strExportFolder)
            If Not Operation.Begin(eotExport) Then
                dResult.Add "success", False
                dResult.Add "error", "Could not begin export operation (another operation may be running)"
                ExportObject = ConvertToJson(dResult)
                Exit Function
            End If
            blnBegun = True

            modExport.ExportSingleObject objItem, , _
                blnNoIndex:=(Operation.Source = eosMCPTool) Or (Operation.Source = eosExternalAPI)
            strSourceFile = GetClassFromObject(objItem).SourceFile
            Set objItem = Nothing

        Case Else
            ' --- Non-core component type path ---
            strError = RequestExportFolder(strExportFolder)
            If Not Operation.Begin(eotExport) Then
                dResult.Add "success", False
                dResult.Add "error", "Could not begin export operation (another operation may be running)"
                ExportObject = ConvertToJson(dResult)
                Exit Function
            End If
            blnBegun = True

            ' Set up options and logging (mirrors ExportSingleObject setup)
            If DebugMode(True) Then On Error GoTo 0 Else On Error Resume Next

            Dim blnNoIndex As Boolean
            Dim cDisabledIndex As clsVCSIndex
            blnNoIndex = (Operation.Source = eosMCPTool) Or (Operation.Source = eosExternalAPI)

            If blnNoIndex Then
                ' Skip index persistence for direct agent/API exports, but still
                ' reload options below so session overrides are honored.
                Set cDisabledIndex = New clsVCSIndex
                cDisabledIndex.Disabled = True
                Set VCSIndex = cDisabledIndex
            Else
                Set VCSIndex = Nothing
            End If
            ReloadOptions
            Log.Clear
            Log.SourcePath = Options.GetExportFolder
            Log.Active = True
            Perf.StartTiming

            If DebugMode(True) Then On Error GoTo 0 Else On Error Resume Next

            With Log
                .Spacer
                .Add T("Beginning Export of Component"), False
                .Add CurrentProject.Name
                .Add T("VCS Version {0}", var0:=GetVCSVersion)
                .Add T("Full Path: {0}", var0:=CurrentProject.FullName), False
                .Add T("Export Folder: {0}", var0:=Options.GetExportFolder), False
                If Len(Operation.SourceName) > 0 Then .Add T("Source: {0}", var0:=Operation.SourceName), False
                .Add Now
                .Spacer
            End With
            WarnIfExportFolderOutsideWorkingTree

            Set cComponent = GetComponentClass(intComponentType)
            If cComponent Is Nothing Then
                dResult.Add "success", False
                dResult.Add "error", "Could not create component class for type: " & strObjectType
                GoTo ExportCleanUp
            End If

            If cComponent.SingleFile Then
                ' Single-file type: export all items (name is irrelevant)
                Log.Add T("Exporting {0}...", var0:=cComponent.Category)
                Set dItems = cComponent.GetAllFromDB()
                For Each varKey In dItems.Keys
                    Set cItem = dItems(varKey)
                    cItem.Export
                    strSourceFile = cItem.SourceFile
                Next varKey
            Else
                ' Multi-file type: find the named item
                If Len(strObjectName) = 0 Then
                    dResult.Add "success", False
                    dResult.Add "error", "Object name is required for type: " & strObjectType
                    GoTo ExportCleanUp
                End If

                Log.Add T("Exporting {0}: {1}...", var0:=cComponent.Category, var1:=strObjectName)
                Set dItems = cComponent.GetAllFromDB()
                blnFound = False
                For Each varKey In dItems.Keys
                    Set cItem = dItems(varKey)
                    If StrComp(FSO.GetBaseName(CStr(varKey)), strObjectName, vbTextCompare) = 0 Then
                        cItem.Export
                        strSourceFile = cItem.SourceFile
                        blnFound = True
                        Exit For
                    End If
                Next varKey

                If Not blnFound Then
                    dResult.Add "success", False
                    dResult.Add "error", "Object not found: " & strObjectType & " '" & strObjectName & "'"
                    GoTo ExportCleanUp
                End If
            End If

            ' Export AGENTS.md and its reference documents
            modResource.ExtractAgentDocs Options.GetExportFolder

            Log.Spacer
            Log.Add T("Done. ({0} seconds)", var0:=Round(Perf.TotalTime, 2)), , False, "green", True

ExportCleanUp:
            Perf.EndTiming
            With Log
                .Add vbNewLine & Perf.GetReports, False
                .SaveFile
                .Active = False
                .Flush
            End With
            If blnNoIndex Then
                Set VCSIndex = Nothing
            Else
                VCSIndex.Save
            End If

    End Select

    ' Build result if not already set by an error path above
    If Not dResult.Exists("success") Then
        dResult.Add "success", (Operation.ErrorLevel < eelError)
        If Operation.ErrorLevel >= eelError Then
            dResult.Add "error", "Export completed with errors. Check the log for details."
        End If
        dResult.Add "logPath", Log.SavedLogFilePath
        If Len(strSourceFile) > 0 Then
            If FSO.FileExists(strSourceFile) Then dResult.Add "sourceFile", strSourceFile
        End If
    End If

    Operation.Finish
    ExportObject = ConvertToJson(dResult)
    Exit Function

ErrHandler:
    Set dResult = New Dictionary
    dResult.Add "success", False
    dResult.Add "error", Err.Description
    dResult.Add "errorNumber", CLng(Err.Number)
    ExportObject = ConvertToJson(dResult)
    ' Finish what this call began, so neither the root nor its export folder outlives it.
    Operation.PendingExportFolder = vbNullString
    If blnBegun Then Operation.Finish eorFailed

End Function


'---------------------------------------------------------------------------------------
' Procedure : ImportObject
' Author    : Adam Waller
' Date      : 4/14/2026
' Purpose   : Import (load) a single named object from source files.
'           : Accepts any type string recognized by ResolveComponentType (singular,
'           : plural, or alias forms). For single-file component types the name is
'           : ignored and the entire category is imported.
'           : Returns JSON: {"success":true/false, "error":"..."}
'           : Public method for external API access (e.g., via MCP tools).
'---------------------------------------------------------------------------------------
'
Public Function ImportObject(ByVal strObjectType As String, Optional ByVal strObjectName As String) As String

    Dim intComponentType As eDatabaseComponentType
    Dim cComponent As IDbComponent
    Dim cItem As IDbComponent
    Dim dItems As Dictionary
    Dim varKey As Variant
    Dim strSourceFile As String
    Dim strLogPath As String
    Dim blnFound As Boolean
    Dim dResult As Dictionary

    LogUnhandledErrors
    On Error GoTo ErrHandler

    Set dResult = New Dictionary

    ' Resolve type string to eDatabaseComponentType via the shared helper
    intComponentType = ResolveComponentType(strObjectType)
    If intComponentType = -1 Then
        dResult.Add "success", False
        dResult.Add "error", "Unknown object type: " & strObjectType & _
            ". See ResolveComponentType in modContainers for accepted values."
        ImportObject = ConvertToJson(dResult)
        Exit Function
    End If

    ' Create the component class
    Set cComponent = GetComponentClass(intComponentType)
    If cComponent Is Nothing Then
        dResult.Add "success", False
        dResult.Add "error", "Could not create component class for type: " & strObjectType
        ImportObject = ConvertToJson(dResult)
        Exit Function
    End If

    ' Determine the source file path based on component type
    If cComponent.SingleFile Then
        ' Single-file type: use the component's fixed source file path
        strSourceFile = cComponent.SourceFile
        If Len(strSourceFile) = 0 Or Not FSO.FileExists(strSourceFile) Then
            dResult.Add "success", False
            dResult.Add "error", "Source file not found for " & strObjectType
            If Len(strSourceFile) > 0 Then dResult.Add "expectedPath", strSourceFile
            ImportObject = ConvertToJson(dResult)
            Exit Function
        End If
        ' Use the category as the display name for single-file types
        If Len(strObjectName) = 0 Then strObjectName = cComponent.Category
    Else
        ' Multi-file type: need the object name
        If Len(strObjectName) = 0 Then
            dResult.Add "success", False
            dResult.Add "error", "Object name is required for type: " & strObjectType
            ImportObject = ConvertToJson(dResult)
            Exit Function
        End If

        ' For core AccessObject types, try to resolve the database object
        Select Case intComponentType
            Case edbQuery, edbForm, edbReport, edbModule, edbTableDef, edbMacro
                Dim objItem As AccessObject
                On Error Resume Next
                Select Case intComponentType
                    Case edbQuery:      Set objItem = CurrentData.AllQueries(strObjectName)
                    Case edbForm:       Set objItem = CurrentProject.AllForms(strObjectName)
                    Case edbReport:     Set objItem = CurrentProject.AllReports(strObjectName)
                    Case edbModule:     Set objItem = CurrentProject.AllModules(strObjectName)
                    Case edbTableDef:   Set objItem = CurrentData.AllTables(strObjectName)
                    Case edbMacro:      Set objItem = CurrentProject.AllMacros(strObjectName)
                End Select
                On Error GoTo ErrHandler

                If Not objItem Is Nothing Then
                    Set cComponent.DbObject = objItem
                    strSourceFile = cComponent.SourceFile
                    Set objItem = Nothing
                End If

            Case Else
                ' For non-core multi-file types, search GetAllFromDB by name
                Set dItems = cComponent.GetAllFromDB()
                For Each varKey In dItems.Keys
                    Set cItem = dItems(varKey)
                    If StrComp(FSO.GetBaseName(CStr(varKey)), strObjectName, vbTextCompare) = 0 Then
                        strSourceFile = CStr(varKey)
                        Set cComponent = cItem
                        Exit For
                    End If
                Next varKey
        End Select

        ' If we couldn't get the source file, try searching by file name
        If Len(strSourceFile) = 0 Then
            strSourceFile = FindSourceFile(cComponent, strObjectName)
        End If

        If Len(strSourceFile) = 0 Or Not FSO.FileExists(strSourceFile) Then
            dResult.Add "success", False
            dResult.Add "error", "Source file not found for " & strObjectType & " '" & strObjectName & "'"
            If Len(strSourceFile) > 0 Then dResult.Add "expectedPath", strSourceFile
            ImportObject = ConvertToJson(dResult)
            Exit Function
        End If
    End If

    ' Begin operation and delegate to LoadSingleObject
    If Not Operation.Begin(eotMerge) Then
        dResult.Add "success", False
        dResult.Add "error", "Could not begin import operation (another operation may be running)"
        ImportObject = ConvertToJson(dResult)
        Exit Function
    End If

    ' Completing the operation releases the Log singleton, so the log path has to come
    ' back through the out-param rather than be read from Log afterwards.
    LoadSingleObject cComponent, strObjectName, strSourceFile, _
        blnNoIndex:=(Operation.Source = eosMCPTool) Or (Operation.Source = eosExternalAPI), _
        strSavedLogPath:=strLogPath
    CompleteLoadSingleObject IIf(Operation.ErrorLevel >= eelCritical, eorFailed, eorSuccess)

    dResult.Add "success", (Operation.ErrorLevel < eelError)
    If Operation.ErrorLevel >= eelError Then
        dResult.Add "error", "Import completed with errors. Check the log for details."
    End If
    dResult.Add "logPath", strLogPath
    ImportObject = ConvertToJson(dResult)
    Exit Function

ErrHandler:
    Set dResult = New Dictionary
    dResult.Add "success", False
    dResult.Add "error", Err.Description
    dResult.Add "errorNumber", CLng(Err.Number)
    ImportObject = ConvertToJson(dResult)

End Function


'---------------------------------------------------------------------------------------
' Procedure : ExportByType
' Author    : Adam Waller
' Date      : 7/17/2026
' Purpose   : Category-scoped export: sync one or more whole component categories
'           : from the database to source files. Reconciles deletions (orphaned source
'           : files) within the named categories. Conflicts are auto-resolved under
'           : MCP/API or prompted interactively.
'           :
'           : This is a middle tier between ExportObject (one named object, no orphan
'           : cleanup) and Export/FullExport (entire project with global front-matter).
'           :
'           : varTypes accepts a single eDatabaseComponentType enum, a string alias
'           : (anything ResolveComponentType accepts), or an Array of either.
'           : blnFullExport=False (default) re-exports only changed objects;
'           : True re-exports all objects. Both modes reconcile deletions.
'           :
'           : Returns JSON: {"success":true/false, "logPath":"...", "error":"..."}
'---------------------------------------------------------------------------------------
'
Public Function ExportByType(ByVal varTypes As Variant, _
    Optional ByVal blnFullExport As Boolean = False, _
    Optional ByVal strExportFolder As String) As String

    Dim dResult As Dictionary
    Dim colContainers As Collection
    Dim strError As String

    LogUnhandledErrors
    On Error GoTo ErrHandler

    Set dResult = New Dictionary

    If Not DatabaseFileOpen Then
        dResult.Add "success", False
        dResult.Add "error", "No database is currently open."
        ExportByType = ConvertToJson(dResult)
        Exit Function
    End If

    Set colContainers = GetContainersForTypes(varTypes, strError)
    If Len(strError) > 0 Then
        dResult.Add "success", False
        dResult.Add "error", strError
        ExportByType = ConvertToJson(dResult)
        Exit Function
    End If

    If Not ScopedExportPreflight(strError) Then
        dResult.Add "success", False
        dResult.Add "error", strError
        ExportByType = ConvertToJson(dResult)
        Exit Function
    End If

    ' An export to another folder has no index, so it exports every object in scope.
    strError = RequestExportFolder(strExportFolder)
    If Len(strError) > 0 Then
        dResult.Add "success", False
        dResult.Add "error", strError
        dResult.Add "error_pattern", "export_folder_has_index"
        ExportByType = ConvertToJson(dResult)
        Exit Function
    End If
    If Len(strExportFolder) > 0 Then blnFullExport = True

    If Not Operation.Begin(eotExport) Then
        dResult.Add "success", False
        dResult.Add "error", "Could not begin export operation (another operation may be running)"
        ExportByType = ConvertToJson(dResult)
        Exit Function
    End If

    BeginScopedSyncLog T("Beginning Category Export")
    modExport.ExportScoped colContainers, blnFullExport
    ExportByType = FinishScopedSync(dResult, colContainers, True)
    Exit Function

ErrHandler:
    ExportByType = ScopedSyncErrHandler(dResult)

End Function


'---------------------------------------------------------------------------------------
' Procedure : ImportByType
' Author    : Adam Waller
' Date      : 7/17/2026
' Purpose   : Category-scoped import (merge): merge source files for one or more
'           : whole component categories into the current database. Reconciles
'           : deletions (DB objects no longer represented in source) within the
'           : named categories. Conflicts are auto-resolved under MCP/API or prompted
'           : interactively.
'           :
'           : This is a middle tier between ImportObject (one named object, no orphan
'           : reconciliation) and MergeBuild (entire project with backup).
'           : No database backup is taken - the caller/pipeline owns backups.
'           :
'           : varTypes accepts a single eDatabaseComponentType enum, a string alias
'           : (anything ResolveComponentType accepts), or an Array of either.
'           : blnFullImport=False (default) merges only changed source files;
'           : True merges all source files. Both modes reconcile deletions.
'           :
'           : Returns JSON: {"success":true/false, "logPath":"...", "error":"..."}
'---------------------------------------------------------------------------------------
'
Public Function ImportByType(ByVal varTypes As Variant, _
    Optional ByVal blnFullImport As Boolean = False) As String

    Dim dResult As Dictionary
    Dim colContainers As Collection
    Dim strError As String

    LogUnhandledErrors
    On Error GoTo ErrHandler

    Set dResult = New Dictionary

    If Not DatabaseFileOpen Then
        dResult.Add "success", False
        dResult.Add "error", "No database is currently open."
        ImportByType = ConvertToJson(dResult)
        Exit Function
    End If

    Set colContainers = GetContainersForTypes(varTypes, strError, True)
    If Len(strError) > 0 Then
        dResult.Add "success", False
        dResult.Add "error", strError
        ImportByType = ConvertToJson(dResult)
        Exit Function
    End If

    If Not ScopedImportPreflight(strError) Then
        dResult.Add "success", False
        dResult.Add "error", strError
        ImportByType = ConvertToJson(dResult)
        Exit Function
    End If

    If Not Operation.Begin(eotMerge) Then
        dResult.Add "success", False
        dResult.Add "error", "Could not begin import operation (another operation may be running)"
        ImportByType = ConvertToJson(dResult)
        Exit Function
    End If

    BeginScopedSyncLog T("Beginning Category Import")
    modBuild.MergeScoped colContainers, blnFullImport
    ImportByType = FinishScopedSync(dResult, colContainers, False)
    Exit Function

ErrHandler:
    ImportByType = ScopedSyncErrHandler(dResult)

End Function


'---------------------------------------------------------------------------------------
' Procedure : BeginScopedSyncLog
' Purpose   : Shared setup for ExportByType / ImportByType.
'---------------------------------------------------------------------------------------
'
Private Sub BeginScopedSyncLog(strHeading As String)

    If DebugMode(True) Then On Error GoTo 0 Else On Error Resume Next

    Set VCSIndex = Nothing
    ReloadOptions
    Log.Clear
    Log.SourcePath = Options.GetExportFolder
    Log.Active = True
    Perf.StartTiming

    If DebugMode(True) Then On Error GoTo 0 Else On Error Resume Next

    With Log
        .Spacer
        .Add strHeading, False
        .Add CurrentProject.Name
        .Add T("VCS Version {0}", var0:=GetVCSVersion)
        .Add T("Full Path: {0}", var0:=CurrentProject.FullName), False
        .Add T("Export Folder: {0}", var0:=Options.GetExportFolder), False
        If Len(Operation.SourceName) > 0 Then .Add T("Source: {0}", var0:=Operation.SourceName), False
        .Add Now
        .Spacer
    End With
    WarnIfExportFolderOutsideWorkingTree

End Sub


'---------------------------------------------------------------------------------------
' Procedure : FinishScopedSync
' Purpose   : Shared wrap-up for ExportByType / ImportByType.
'---------------------------------------------------------------------------------------
'
Private Function FinishScopedSync(dResult As Dictionary, colContainers As Collection, _
    blnExport As Boolean) As String

    Dim blnCanceled As Boolean
    Dim blnCritical As Boolean
    Dim blnUserCanceled As Boolean
    Dim intResult As eOperationResult
    Dim strColor As String

    blnUserCanceled = VCSIndex.Conflicts.UserCanceled
    blnCritical = (Operation.ErrorLevel = eelCritical)
    blnCanceled = blnCritical Or blnUserCanceled

    If blnCanceled Then
        strColor = "Red"
    ElseIf Operation.ErrorLevel >= eelError Then
        strColor = "red"
    Else
        strColor = "green"
    End If

    Log.Spacer
    If Not blnCanceled Then
        Log.Add T("Done. ({0} seconds)", var0:=Round(Perf.TotalTime, 2)), , False, strColor, True
    End If

    VCSIndex.ClearTempExportFolder
    ReleaseTableDataSortExport
    Perf.EndTiming
    With Log
        .Add vbNewLine & Perf.GetReports, False
        .SaveFile
        .Active = False
        .Flush
    End With

    If Not blnCanceled Then
        If blnExport Then modExport.UpdateScopedExportIndex colContainers
        VCSIndex.Save
    End If

    If blnUserCanceled Then
        intResult = eorCanceled
    ElseIf blnCritical Or Operation.ErrorLevel >= eelError Then
        intResult = eorFailed
    Else
        intResult = eorSuccess
    End If

    If Not dResult.Exists("success") Then
        dResult.Add "success", (intResult = eorSuccess)
        If intResult <> eorSuccess Then
            dResult.Add "error", IIf(blnUserCanceled, _
                "Operation was canceled.", _
                "Operation completed with errors. Check the log for details.")
        End If
        dResult.Add "logPath", Log.SavedLogFilePath
    End If

    Operation.Finish intResult
    FinishScopedSync = ConvertToJson(dResult)

End Function


'---------------------------------------------------------------------------------------
' Procedure : ScopedSyncErrHandler
' Purpose   : Ensure scoped sync operations always finish the Operation on error.
'---------------------------------------------------------------------------------------
'
Private Function ScopedSyncErrHandler(dResult As Dictionary) As String

    If Operation.Status = eosRunning Then
        Perf.EndTiming
        ReleaseTableDataSortExport
        Log.Active = False
        Operation.Finish eorFailed
    End If

    Set dResult = New Dictionary
    dResult.Add "success", False
    dResult.Add "error", Err.Description
    dResult.Add "errorNumber", CLng(Err.Number)
    ScopedSyncErrHandler = ConvertToJson(dResult)

End Function


'---------------------------------------------------------------------------------------
' Procedure : FindSourceFile
' Author    : Adam Waller
' Date      : 4/14/2026
' Purpose   : Find the source file for a named object when the component doesn't
'           : already have a database object reference set.
'---------------------------------------------------------------------------------------
'
Private Function FindSourceFile(cComponent As IDbComponent, strObjectName As String) As String

    Dim strFolder As String
    Dim strFile As String

    ' Get the base folder for this component type
    strFolder = cComponent.BaseFolder

    ' Try common extensions used for this type of component
    Dim varExt As Variant
    Dim aExtensions As Variant

    Select Case TypeName(cComponent)
        Case "clsDbQuery":      aExtensions = Array(".sql", ".qdef", ".bas")
        Case "clsDbForm":       aExtensions = Array(".form", ".cls", ".bas")
        Case "clsDbReport":     aExtensions = Array(".report", ".cls", ".bas")
        Case "clsDbModule":     aExtensions = Array(".bas", ".cls")
        Case "clsDbTableDef":   aExtensions = Array(".xml", ".sql")
        Case "clsDbMacro":      aExtensions = Array(".macro", ".bas")
        Case Else:              aExtensions = Array(".bas", ".cls", ".xml", ".sql")
    End Select

    For Each varExt In aExtensions
        strFile = strFolder & strObjectName & CStr(varExt)
        If FSO.FileExists(strFile) Then
            FindSourceFile = strFile
            Exit Function
        End If
    Next varExt

    ' Not found at the flat base-folder root -- the object may live under a
    ' '@Folder-nested subfolder (e.g. a brand-new object created directly at
    ' its real, nested location rather than the flat root, per issue tracked
    ' upstream). Fall back to a single recursive scan of the whole category
    ' folder rather than reporting "not found" prematurely.
    FindSourceFile = modFileWinAPI.FindFileRecursive(strFolder, strObjectName, aExtensions)

End Function


'---------------------------------------------------------------------------------------
' Procedure : ResetVbaProjectState
' Author    : Adam Waller
' Date      : 8/27/2026
' Purpose   : Queue a reset of the current database's VBA project before RunVBA modifies
'           : its VBComponents. This must be called as a separate external API call:
'           : control 228 returns before its teardown runs, so no payload work may follow
'           : it on this VBA stack. The MCP worker provides the post-call message-pump
'           : barrier and starts RunVBA only after the reset has settled.
'---------------------------------------------------------------------------------------
'
Public Function ResetVbaProjectState() As String

    Dim dResult As Dictionary

    SuppressErrorBreaks
    LogUnhandledErrors
    On Error GoTo ErrHandler

    Set dResult = New Dictionary

    If Not Options.McpAllowRunVBA Then
        dResult.Add "success", False
        dResult.Add "resetQueued", False
        dResult.Add "error", T("RunVBA is disabled. Enable McpAllowRunVBA in VCS Options > MCP to allow agent-generated code execution.")
        dResult.Add "error_pattern", "run_vba_disabled"
        GoTo CleanUp
    End If

    If ResetWouldEndOurOwnCode Then
        dResult.Add "success", False
        dResult.Add "resetQueued", False
        dResult.Add "error", T("The VBA project cannot be reset from code running inside that same project.")
        dResult.Add "error_pattern", "reset_refused"
        GoTo CleanUp
    End If

    If ResetCurrentVBProjectState Then
        dResult.Add "success", True
        dResult.Add "resetQueued", True
    Else
        dResult.Add "success", False
        dResult.Add "resetQueued", False
        dResult.Add "error", T("The current database VBA project could not be reset.")
        dResult.Add "error_pattern", "reset_failed"
    End If

CleanUp:
    ResetVbaProjectState = ConvertToJson(dResult)
    RestoreErrorBreaks
    Exit Function

ErrHandler:
    Set dResult = New Dictionary
    dResult.Add "success", False
    dResult.Add "resetQueued", False
    dResult.Add "error", Err.Description
    dResult.Add "errorNumber", CLng(Err.Number)
    dResult.Add "error_pattern", "reset_failed"
    GoTo CleanUp

End Function


'---------------------------------------------------------------------------------------
' Procedure : DispatchVba
' Author    : bclothier
' Date      : 9/14/2026
' Purpose   : Hand a job to the worker and return its id immediately, WITHOUT waiting.
'           : Returns JSON: {"success":true/false, "job_id":"...", "error":"..."}
'           :
'           : WHY THIS RETURNS INSTEAD OF WAITING. The worker edits the scratch
'           : companion's module in this Access process. When that module was the
'           : add-in's own, every CodeModule edit that landed while VBA was executing
'           : caused a deferred reset of this project's state - measured five times out
'           : of five. The scratch module now lives in the companion, but the edit still
'           : lands in this process while VBA runs, so this frame is not held on the
'           : stack through it: the call returns and the caller collects the result
'           : separately.
'           :
'           : The job id is the result file's base name, so a caller holding an id needs
'           : no lookup table - and this add-in keeps no in-memory map that a state reset
'           : could take with it.
'---------------------------------------------------------------------------------------
'
Public Function DispatchVba(ByVal strJobType As String, ByVal strPayload As String) As String

    Dim dResult As Dictionary
    Dim dExtra As Dictionary
    Dim strJobId As String
    Dim strError As String
    Dim strWorker As String
    Dim strJobFile As String

    If DebugMode(True) Then On Error GoTo 0 Else On Error Resume Next

    Set dResult = New Dictionary

    ' A run_vba job needs to find THIS Access instance and refuse a changed one: the
    ' window handle, the current database and this add-in's file go with it.
    If strJobType = modRunVbaJobs.JOB_TYPE_RUN_VBA Then
        If Len(strPayload) = 0 Then
            strError = T("There is no code to run")
        Else
            Set dExtra = New Dictionary
            If Not modRunVbaJobs.RunVbaRequestFields(dExtra, strError) Then Set dExtra = Nothing
        End If
    End If

    If Len(strError) = 0 Then strJobId = modRunVbaJobs.DispatchJob(strJobType, strPayload, strError, dExtra, strWorker)

    If Len(strJobId) = 0 Then
        dResult.Add "success", False
        dResult.Add "error", strError
    Else
        ' Everything a caller in another process needs, so none of it is guessed:
        ' the worker that was launched (its --collect and --answer read these files
        ' without Access), the job's file, and where the result will land.
        strJobFile = modRunVbaJobs.JobReservationPath(strJobId)
        dResult.Add "success", True
        dResult.Add "job_id", strJobId
        dResult.Add "worker_path", strWorker
        dResult.Add "job_file", strJobFile
        dResult.Add "result_path", strJobFile & modRunVbaJobs.RESULT_READY_SUFFIX
        dResult.Add "request_path", FSO.GetParentFolderName(strJobFile) & PathSep & strJobId & ".request.json"
        If strJobType = modRunVbaJobs.JOB_TYPE_RUN_VBA Then dResult.Add "status_path", modRunVbaJobs.JobStatusPath(strJobFile)
    End If

    DispatchVba = ConvertToJson(dResult)

    CatchAny eelWarning, T("Unable to dispatch the job"), _
        ModuleName(Me) & ".DispatchVba"

End Function


'---------------------------------------------------------------------------------------
' Procedure : CollectVba
' Author    : bclothier
' Date      : 9/14/2026
' Purpose   : Read a dispatched job's result.
'           : Returns JSON: {"success":true/false, "ready":true/false, "result":"...",
'           :   "error":"..."}
'           :
'           : NOT READY IS NOT AN ERROR. A caller is expected to come back, so "the
'           : worker has not finished" and "something went wrong" are different answers:
'           : the first sets ready=false with success=true, the second sets success=false
'           : and says why. Collapsing them would make a caller treat a job still running
'           : as a failed one.
'---------------------------------------------------------------------------------------
'
Public Function CollectVba(ByVal strJobId As String) As String

    Dim dResult As Dictionary
    Dim strJobResult As String
    Dim strError As String
    Dim blnReady As Boolean

    If DebugMode(True) Then On Error GoTo 0 Else On Error Resume Next

    Set dResult = New Dictionary

    blnReady = modRunVbaJobs.CollectJob(strJobId, strJobResult, strError)

    If Len(strError) > 0 Then
        dResult.Add "success", False
        dResult.Add "ready", False
        dResult.Add "error", strError
    ElseIf Not blnReady Then
        dResult.Add "success", True
        dResult.Add "ready", False

        ' A run_vba job blocked on a dialog says so WHILE it is blocked, with the
        ' dialog's report -- its kind, text, controls and the fingerprint an answer
        ' must carry. Read from the job's files only.
        Dim strReport As String
        strReport = modRunVbaJobs.JobDialogReport(strJobId)
        If Len(strReport) > 0 Then
            dResult.Add "wedged", True
            dResult.Add "dialog", ParseJson(strReport)
        End If

        ' NOT READY IS FOUR SITUATIONS, AND THE CALLER CANNOT ACT ON ALL OF THEM THE
        ' SAME WAY. Never launched, still running, started and gone, and finished all
        ' reach here as a bare "not ready", so a caller that eventually times out
        ' reports one message for four faults. A worker observed launching nineteen
        ' seconds late against a fifteen-second deadline looked identical to one that
        ' had crashed, and the two want opposite responses -- wait longer, or stop.
        '
        ' Added alongside `ready` rather than replacing it: every existing caller polls
        ' on `ready` and must keep working untouched. This is extra information for
        ' those that want it, not a change to the contract.
        ' OFF BY DEFAULT, BECAUSE IT IS NOT FREE. Resolving the run state opens the
        ' job's files twice more, and THIS IS THE POLL LOOP: measured at 2075 polls
        ' across a fifteen-second wait, roughly one every 7 ms. Those extra opens are
        ' also what widened the publish race that was fixed by moving the result to a
        ' path nothing polls -- a diagnostic that makes its own subject more likely to
        ' fail earns its place only while someone is watching.
        '
        ' Switch it on (Options.WorkerJobDiagnostics) while reproducing a problem, and
        ' every not-ready answer then carries WHY: not started, running, or died. That
        ' distinction is what separates a slow launch from a crash, and neither is
        ' visible from a bare timeout.
        If Options.WorkerJobDiagnostics Then

            ' BELT AND BRACES. JobRunState promises never to raise and handles its own
            ' errors, but a diagnostic must not be able to break the collect it
            ' annotates. It already did once: an unguarded read inside it turned two
            ' timing failures into two errored tests and destroyed the evidence.
            On Error Resume Next
            dResult.Add "run_state", modRunVbaJobs.JobRunStateDescription( _
                modRunVbaJobs.JobRunState(strJobId))
            Err.Clear
            If DebugMode(True) Then On Error GoTo 0 Else On Error Resume Next

        End If
    Else
        dResult.Add "success", True
        dResult.Add "ready", True
        dResult.Add "result", strJobResult
    End If

    CollectVba = ConvertToJson(dResult)

    CatchAny eelWarning, T("Unable to collect the job result"), _
        ModuleName(Me) & ".CollectVba"

End Function


'---------------------------------------------------------------------------------------
' Procedure : RunVBA
' Author    : Adam Waller
' Date      : 4/14/2026
' Purpose   : Execute agent-generated VBA code in a temporary module, optionally
'           : watching for a dialog that blocks it.
'           :
'           : Creates a temp module, wraps code in a function with error handling,
'           : compiles to validate, executes, captures result, cleans up.
'           : Returns JSON: {"success":true/false, "result":"...", "error":"...",
'           :   "compileError":"..."}
'           : Gated by McpAllowRunVBA option.
'           : Suppresses BreakOnError Stop/debug breaks for the call so MCP and
'           : automation never block waiting for a human (errors are logged instead).
'           :
'           : THE DEFAULT IS THE OLD CODE, NOT THE NEW CODE WITH A SWITCH OFF.
'           : eRunVbaMode.ervmNone calls RunVbaUnobserved directly -- the body
'           : this function used to be, unchanged. That is deliberate and is the
'           : reason this dispatcher exists at all: RunVBA is published API with
'           : external consumers, so "the default behaves exactly as before" has
'           : to be true by construction rather than by inspection.
'           :
'           : WHAT THE OTHER TWO MODES BUY. A synchronous call cannot report its
'           : own wedge -- the component that would report it is the one that is
'           : blocked -- so today a caller gets error 40040 and cannot tell a
'           : torn-down stack from a modal dialog, nor learn that a human cleared
'           : one. With an observer on its own thread the same call reports
'           : whether a dialog appeared, its kind, its text, and whether anything
'           : cleared it.
'           :
'           : WHERE IT RUNS is decided here, never by the caller: in the scratch
'           : companion, or -- only when the companion cannot be used and the
'           : database is not compiled -- in a temporary module of the user's
'           : database. executedIn, routingReason and hostStateReset say which and
'           : why. There is no argument to choose: the caller writes to one contract.
'---------------------------------------------------------------------------------------
'
Public Function RunVBA(ByVal strCode As String, _
    Optional ByVal intMode As eRunVbaMode = ervmNone) As String

    Dim dResult As Dictionary
    Dim strRoute As String
    Dim strPattern As String
    Dim strReason As String

    ' Refused before anything is touched, wherever it would have run.
    If Not Options.McpAllowRunVBA Then
        RunVBA = StampRouting(RunVbaOnHost(strCode, intMode), "none", "run_vba_disabled", False)
        Exit Function
    End If

    strRoute = modCompanionRun.RunVbaRouteForTest()
    If strRoute = "host" Then
        strReason = "override"
    Else
        Set dResult = modCompanionRun.RunInCompanion(strCode, intMode)
        If dResult.Exists("error_pattern") Then strPattern = CStr(dResult("error_pattern"))
        Select Case modCompanionRun.RunVbaFallback(strPattern, strRoute, modCompanionRun.IsCompiledDatabase())
            Case "host"
                strReason = strPattern
            Case "refuse"
                RunVBA = FinishCompanionResult(dResult, "none", strPattern)
                Exit Function
            Case Else
                If strRoute = "companion" And Not CompanionRan(dResult) Then
                    RunVBA = FinishCompanionResult(dResult, "none", "override")
                Else
                    RunVBA = FinishCompanionResult(dResult, IIf(CompanionRan(dResult), "companion", "none"), "companion")
                End If
                Exit Function
        End Select
    End If

    ' A temporary module of the user's database: the path RunVBA has always taken,
    ' unchanged. It resets their module state and leaves their project uncompiled.
    RunVBA = StampRouting(RunVbaOnHost(strCode, intMode), "host", strReason, True)

End Function


'---------------------------------------------------------------------------------------
' Procedure : RunVbaOnHost
' Purpose   : The host-module path, observed or not, exactly as it was.
'---------------------------------------------------------------------------------------
'
Private Function RunVbaOnHost(ByVal strCode As String, ByVal intMode As eRunVbaMode) As String
    ' The unobserved path is not a special case of the observed one. It is the
    ' original function, reached without touching any of the new machinery.
    If intMode = ervmNone Then
        RunVbaOnHost = RunVbaUnobserved(strCode)
    Else
        RunVbaOnHost = RunVbaObserved(strCode, intMode)
    End If
End Function


'---------------------------------------------------------------------------------------
' Procedure : StampRouting
' Purpose   : Add where the call ran, why, and whether the user's project was reset,
'           : to a finished result (JSON in, JSON out).
'---------------------------------------------------------------------------------------
'
Private Function StampRouting(ByVal strJson As String, ByVal strExecutedIn As String, _
    ByVal strReason As String, ByVal blnHostStateReset As Boolean) As String
    Dim dResult As Dictionary
    Set dResult = ParseJson(strJson)
    If dResult Is Nothing Then
        StampRouting = strJson
        Exit Function
    End If
    dResult("executedIn") = strExecutedIn
    dResult("routingReason") = strReason
    dResult("hostStateReset") = blnHostStateReset
    StampRouting = ConvertToJson(dResult)
End Function


'---------------------------------------------------------------------------------------
' Procedure : FinishCompanionResult
' Purpose   : A companion result as RunVBA returns it: the routing fields, guidance for
'           : a compile error naming one of the user's class, form or report modules,
'           : and the fields every RunVBA result carries.
'---------------------------------------------------------------------------------------
'
Private Function FinishCompanionResult(ByVal dResult As Dictionary, ByVal strExecutedIn As String, _
    ByVal strReason As String) As String
    Dim strGuidance As String
    dResult("executedIn") = strExecutedIn
    dResult("routingReason") = strReason
    dResult("hostStateReset") = False
    If dResult.Exists("compileErrorLocation") Then
        If dResult("compileErrorLocation").Exists("text") Then
            strGuidance = modCompanionRun.CompileGuidance(dResult("compileErrorLocation")("text"), _
                modCompanionRun.HostTypeNames())
            If Len(strGuidance) > 0 Then dResult("guidance") = strGuidance
        End If
    End If
    FinalizeRunVbaResult dResult
    FinishCompanionResult = ConvertToJson(dResult)
End Function


' Did the companion get as far as the payload -- compiled it, or ran it?
Private Function CompanionRan(ByVal dResult As Dictionary) As Boolean
    If dResult.Exists("success") Then
        If dResult("success") = True Then
            CompanionRan = True
            Exit Function
        End If
    End If
    If dResult.Exists("error_pattern") Then
        Select Case dResult("error_pattern")
            Case "compile_error", "runtime_error", "invoke_failed": CompanionRan = True
        End Select
    End If
End Function


'---------------------------------------------------------------------------------------
' Procedure : RunVbaObserved
' Author    : bclothier
' Date      : 9/25/2026
' Purpose   : RunVBA's observed path, for ervmObserveOnly and ervmAttemptAutoDismiss.
'           : Arms the ribbon library's in-process observer on a thread of its own,
'           : runs the payload through the unchanged RunVbaUnobserved, then stops the
'           : observer and adds what it saw -- any dialog, its kind and text, and
'           : whether it was dismissed -- as a nested `observer` object.
'           :
'           : Observation is best-effort and the payload is not: if the library
'           : cannot be created, the payload still runs, unobserved.
'---------------------------------------------------------------------------------------
'
Private Function RunVbaObserved(ByVal strCode As String, _
    ByVal intMode As eRunVbaMode) As String

    Dim oObserver As Object
    Dim hThread   As LongPtr
    Dim strInner  As String
    Dim dResult   As Dictionary
    Dim dObserver As Dictionary

    LogUnhandledErrors
    On Error GoTo ErrHandler

    ' THE OBSERVER IS BEST-EFFORT; THE PAYLOAD IS NOT.
    '
    ' If the library cannot be created -- not registered, wrong bitness, blocked
    ' -- the payload must still run. Degrading to the unobserved path is the
    ' honest response: the caller loses observation, which is an addition, rather
    ' than losing the execution they actually asked for.
    On Error Resume Next
    Set oObserver = CreateObject("MSAccessVCSLib.JobWait")
    If Err.Number <> 0 Or oObserver Is Nothing Then
        Err.Clear
        On Error GoTo ErrHandler
        RunVbaObserved = RunVbaUnobserved(strCode)
        Exit Function
    End If
    Err.Clear
    On Error GoTo ErrHandler

    ' Armed BEFORE the payload runs, which is the whole ordering constraint: once
    ' Access is blocked on a dialog it cannot run the VBA that would start an
    ' observer. So a caller can only be protected by an observer it started
    ' itself, beforehand -- one started later, from anywhere, arrives too late.
    hThread = oObserver.ArmObserver(modInstall.GetThisProcessId(), _
        Application.hWndAccessApp, (intMode = ervmAttemptAutoDismiss))

    ' THE PAYLOAD RUNS THROUGH THE UNCHANGED PATH. Observation wraps it; it does
    ' not replace it. Every existing guarantee -- the On Error Resume Next
    ' wrapper, the temp-module cleanup, the compile gate, the error contract --
    ' belongs to RunVbaUnobserved and is inherited rather than reimplemented.
    strInner = RunVbaUnobserved(strCode)

    ' Stop and JOIN before reading, so nothing reported is half-written by a
    ' thread still running. A failure to stop is reported, never raised: the
    ' payload has already run and its result must not be lost to a cleanup
    ' problem.
    Dim blnJoined As Boolean
    On Error Resume Next
    blnJoined = oObserver.DisarmObserver(hThread, OBSERVER_JOIN_MS)
    If Err.Number <> 0 Then
        blnJoined = False
        Err.Clear
    End If
    On Error GoTo ErrHandler

    ' Merge: the payload's own result, plus one nested `observer` object. Nested
    ' rather than flattened so a caller can tell an observation field from a
    ' payload field without knowing both vocabularies, and so the unobserved
    ' shape stays byte-identical to what it always was.
    Set dResult = ParseJson(strInner)
    Set dObserver = ParseJson(oObserver.ObserverReportJson())
    dObserver("thread_joined") = blnJoined
    Set dResult("observer") = dObserver

    RunVbaObserved = ConvertToJson(dResult)
    Exit Function

ErrHandler:
    ' An observed run that failed in the OBSERVATION must still hand back
    ' whatever the payload produced. Losing a completed payload's result to a
    ' reporting fault would be the worst possible trade.
    If Len(strInner) > 0 Then
        RunVbaObserved = strInner
    Else
        Set dResult = New Dictionary
        dResult.Add "success", False
        dResult.Add "error", Err.Description
        dResult.Add "errorNumber", CLng(Err.Number)
        dResult.Add "error_pattern", "unhandled_error"
        RunVbaObserved = ConvertToJson(dResult)
    End If

End Function


'---------------------------------------------------------------------------------------
' Procedure : RunVbaUnobserved
' Purpose   : RunVBA's original body, reached when no observation was asked for.
'           : Renamed rather than rewritten, so the default path is provably the
'           : same code it always was.
'---------------------------------------------------------------------------------------
'
Private Function RunVbaUnobserved(ByVal strCode As String) As String

    Dim dResult As Dictionary
    Dim cmp As VBIDE.VBComponent
    Dim strModuleName As String
    Dim strWrapper As String
    Dim varReturn As Variant
    Dim blnModuleCreated As Boolean
    Dim colSweptModules As Collection
    Dim colOrphanModules As Collection

    SuppressErrorBreaks
    LogUnhandledErrors
    On Error GoTo ErrHandler

    Set dResult = New Dictionary
    ' THE NAME MUST BE UNIQUE PER CALL, NOT PER CLOCK TICK.
    '
    ' This was Format$(Timer * 100, "0"), which yields one distinct name per 0.01
    ' second -- and Timer's own resolution is coarser than that. Two calls inside the
    ' same tick produced the SAME module name, and the collision surfaced as
    ' "Method 'Name' of object '_VBComponent' failed" raised from injected VBA, which
    ' has no reachable call stack: breaking into it shows no current statement and no
    ' caller. That is a long way from the actual cause for anyone diagnosing it.
    '
    ' UniqueHashSuffix is used rather than a finer clock because a clock of any
    ' resolution is still only a clock: it cannot distinguish two calls that read it
    ' at the same instant, and it says nothing about a second Access process doing the
    ' same thing. The suffix hashes the caller's input together with a high-resolution
    ' reading AND a Static counter, so repeated calls differ even when the clock does
    ' not.
    strModuleName = MCP_TEMP_MODULE_PREFIX & UniqueHashSuffix(MCP_TEMP_MODULE_PREFIX)

    ' Check permission
    If Not Options.McpAllowRunVBA Then
        dResult.Add "success", False
        dResult.Add "error", T("RunVBA is disabled. Enable McpAllowRunVBA in VCS Options > MCP to allow agent-generated code execution.")
        ' Classified here rather than left to inference. The value already
        ' existed in this codebase -- emitted by a different procedure for the
        ' same condition -- while this path carried none, so two callers hitting
        ' the same refusal saw different results depending on which door they
        ' came through.
        dResult.Add "error_pattern", "run_vba_disabled"
        ' This path returns WITHOUT reaching CleanUp, so it must finalise for
        ' itself. Every other exit converges there; this one is the exception,
        ' and an exception that forgets is how a field goes missing on exactly
        ' one path.
        FinalizeRunVbaResult dResult
        RunVbaUnobserved = ConvertToJson(dResult)
        RestoreErrorBreaks
        Exit Function
    End If

    If Not SweepMcpTempModules(colSweptModules, colOrphanModules) Then
        dResult.Add "success", False
        dResult.Add "error", T("One or more stale RunVBA temporary modules could not be removed.")
        dResult.Add "error_pattern", "temp_module_sweep_failed"
        dResult.Add "orphanModules", colOrphanModules
        GoTo CleanUp
    End If

    ' Build the wrapper function with error number/description stored in
    ' module-level vars. Function names must NOT start with an underscore --
    Dim strNumberedCode As String
    ' Inject sequential 1-based line numbers into the agent's code so Err.Erl
    ' can pinpoint the line that raised the runtime error. The number written
    ' on each line equals the 1-based ordinal of that line within strCode,
    ' which means an "errorLine" value of 7 maps directly to line 7 of what
    ' the caller submitted (the counter advances on every physical input
    ' line, including blanks/comments/continuations, even though only
    ' executable lines actually carry a number).
    strNumberedCode = AddVbaLineNumbers(strCode, "    ")
    ' Wrapper structure: capture user code's runtime error into module-level
    ' state, then Err.Clear before returning. Without the Err.Clear the
    ' raised error leaks out through Application.Run to the caller, which
    ' makes error 2517 (procedure not found) indistinguishable from a real
    ' user-raised runtime error in the diagnostics.
    strWrapper = "Private m_ErrNum As Long" & vbCrLf & _
                 "Private m_ErrDesc As String" & vbCrLf & _
                 "Private m_ErrLine As Long" & vbCrLf & vbCrLf & _
                 "Public Function MCP_TempFunction() As Variant" & vbCrLf & _
                 "    On Error Resume Next" & vbCrLf & _
                 strNumberedCode & vbCrLf & _
                 "    m_ErrNum = Err.Number" & vbCrLf & _
                 "    m_ErrDesc = Err.Description" & vbCrLf & _
                 "    m_ErrLine = Erl" & vbCrLf & _
                 "    Err.Clear" & vbCrLf & _
                 "End Function" & vbCrLf & vbCrLf & _
                 "Public Function MCP_GetErrNum() As Long" & vbCrLf & _
                 "    MCP_GetErrNum = m_ErrNum" & vbCrLf & _
                 "End Function" & vbCrLf & vbCrLf & _
                 "Public Function MCP_GetErrDesc() As String" & vbCrLf & _
                 "    MCP_GetErrDesc = m_ErrDesc" & vbCrLf & _
                 "End Function" & vbCrLf & vbCrLf & _
                 "Public Function MCP_GetErrLine() As Long" & vbCrLf & _
                 "    MCP_GetErrLine = m_ErrLine" & vbCrLf & _
                 "End Function"

    ' Create temp module in the current database. New modules in Access are
    ' usually pre-populated with "Option Compare Database" (and sometimes
    ' "Option Explicit" depending on VBE settings). InsertLines 1 prepends,
    ' which would leave duplicate Option statements at the bottom and trigger
    ' "Multiple Option Compare statements are not allowed". Clear the module
    ' first so our wrapper is the entire content.
    Set cmp = CurrentVBProject.VBComponents.Add(vbext_ct_StdModule)
    cmp.Name = strModuleName
    blnModuleCreated = True
    If cmp.CodeModule.CountOfLines > 0 Then
        cmp.CodeModule.DeleteLines 1, cmp.CodeModule.CountOfLines
    End If
    cmp.CodeModule.InsertLines 1, "Option Compare Database" & vbCrLf & "Option Explicit" & vbCrLf & vbCrLf & strWrapper

    ' Compile the project to validate the code. We must explicitly activate
    ' the host CurrentVBProject in the VBE first -- otherwise acCmdCompileAllModules
    ' compiles whichever project is currently active in the VBE (typically the
    ' add-in itself, which already compiles), leaving our just-inserted temp
    ' module uncompiled. Application.IsCompiled would then return False because
    ' the host has an uncompiled module, and we'd report a misleading
    ' "compile failed" with no details. Same pattern as CompileVBA below.
    On Error Resume Next
    Set VBE.ActiveVBProject = CurrentVBProject
    DoCmd.RunCommand acCmdCompileAllModules
    DoEvents

    If Not Application.IsCompiled Then
        ' Distinguish between pre-existing host compile issues and a wrapper
        ' that itself failed to compile by removing the temp module and
        ' re-checking the host's compile state.
        Dim strHostState As String
        strHostState = "unknown"
        If blnModuleCreated Then
            Set cmp = Nothing
            If TryRemoveMcpTempModule(strModuleName) Then
                blnModuleCreated = False
                DoCmd.RunCommand acCmdCompileAllModules
                DoEvents
                If Application.IsCompiled Then
                    strHostState = "host compiles cleanly without the wrapper -- the failure is in the agent code"
                Else
                    strHostState = "host project does not compile on its own -- fix host compile errors before retrying RunVBA"
                End If
            Else
                strHostState = "the temporary wrapper could not be removed to verify the host compile state"
            End If
        End If
        dResult.Add "success", False
        ' Classified where the failure is KNOWN rather than inferred downstream.
        ' Inference would reach the same answer here, but a path that states its
        ' own kind cannot be re-classified by accident when the inference rules
        ' change for some other reason.
        dResult.Add "error_pattern", "compile_error"
        dResult.Add "compileError", "VBA compilation failed. " & strHostState & "."
        dResult.Add "generatedSource", "Option Compare Database" & vbCrLf & _
            "Option Explicit" & vbCrLf & vbCrLf & strWrapper
        GoTo CleanUp
    End If
    On Error GoTo ErrHandler

    ' Execute the wrapper function. File-path qualifiers in Application.Run
    ' only work for referenced library projects (.accda add-ins), NOT for
    ' the current database's own project. When the temp module lives in the
    ' current database (the normal agent-calling-database case), we must use
    ' an unqualified call. When developing the add-in itself (the add-in IS
    ' the current database), the module is also in the current database, so
    ' unqualified still works. The file-path prefix is only needed when
    ' CurrentVBProject is a library reference (not the current database).
    Dim strProjPrefix As String
    Dim strCurrentDbPath As String
    strCurrentDbPath = GetUncPath(CurrentProject.FullName)
    If StrComp(CurrentVBProject.FileName, strCurrentDbPath, vbTextCompare) = 0 Then
        strProjPrefix = vbNullString
    Else
        strProjPrefix = FSO.GetParentFolderName(CurrentVBProject.FileName) & "\" & _
            FSO.GetBaseName(CurrentVBProject.FileName) & "."
    End If
    ' Resolve an accessor before executing the payload. This canary prevents
    ' side effects when a stale duplicate or other VBE state has made the
    ' generated module unreachable despite a successful compile.
    Dim varCanary As Variant
    Dim lngCanaryErrNum As Long
    Dim strCanaryErrDesc As String
    On Error Resume Next
    Err.Clear
    varCanary = Application.Run(strProjPrefix & "MCP_GetErrNum")
    lngCanaryErrNum = Err.Number
    strCanaryErrDesc = Err.Description
    Err.Clear
    On Error GoTo ErrHandler
    If lngCanaryErrNum <> 0 Then
        dResult.Add "success", False
        dResult.Add "error", strCanaryErrDesc
        dResult.Add "errorNumber", lngCanaryErrNum
        dResult.Add "error_pattern", "temp_module_unresolvable"
        dResult.Add "tempModule", strModuleName
        GoTo CleanUp
    End If

    varReturn = Application.Run(strProjPrefix & "MCP_TempFunction")

    ' Check for runtime errors captured by the wrapper (Err is cleared
    ' inside MCP_TempFunction before returning, so any error here is from
    ' Application.Run itself, not the user code).
    Dim lngErrNum As Long
    Dim strErrDesc As String
    Dim lngErrLine As Long
    lngErrNum = Application.Run(strProjPrefix & "MCP_GetErrNum")
    ' Assigned nothing (Empty or Null) is not the same answer as an empty
    ' string; reported the same way on the companion route.
    dResult.Add "returnedNothing", (IsEmpty(varReturn) Or IsNull(varReturn))
    If lngErrNum <> 0 Then
        strErrDesc = Application.Run(strProjPrefix & "MCP_GetErrDesc")
        lngErrLine = Application.Run(strProjPrefix & "MCP_GetErrLine")
        dResult.Add "success", False
        ' The payload compiled and ran; something inside it raised. Distinct
        ' from a compile failure in the one way that matters to a caller: the
        ' code is not necessarily wrong, the run is.
        dResult.Add "error_pattern", "runtime_error"
        dResult.Add "error", strErrDesc
        dResult.Add "errorNumber", lngErrNum
        ' Erl resolves to the most recent labeled line at the time the error
        ' was raised. Because every executable user line is auto-numbered
        ' above, this is normally the exact failing line. Omit when 0 (means
        ' the error fired before any numbered line ran, e.g. a setup-only
        ' script with no numbered statements).
        If lngErrLine > 0 Then dResult.Add "errorLine", lngErrLine
    Else
        dResult.Add "success", True
        If Not IsEmpty(varReturn) And Not IsNull(varReturn) Then
            dResult.Add "result", CStr(varReturn)
        Else
            dResult.Add "result", vbNullString
        End If
    End If

CleanUp:
    If Not colSweptModules Is Nothing Then
        If colSweptModules.Count > 0 And Not dResult.Exists("sweptModules") Then
            dResult.Add "sweptModules", colSweptModules
        End If
    End If

    If blnModuleCreated Then
        ' Release our stored reference BEFORE removing the component.
        ' Holding a stored COM reference through Remove leaves a dangling
        ' pointer when the underlying VBComponent is destroyed; the
        ' implicit Release at function exit then dereferences freed memory.
        Set cmp = Nothing
        If Not TryRemoveMcpTempModule(strModuleName) Then
            If dResult.Exists("success") Then
                If CBool(dResult("success")) Then
                    If dResult.Exists("result") Then
                        dResult.Add "payloadResult", dResult("result")
                        dResult.Remove "result"
                    End If
                    dResult("success") = False
                    dResult.Add "error", T("The RunVBA temporary module could not be removed.")
                Else
                    dResult.Add "cleanupError", T("The RunVBA temporary module could not be removed.")
                End If
            Else
                dResult.Add "success", False
                dResult.Add "error", T("The RunVBA temporary module could not be removed.")
            End If
            If Not dResult.Exists("error_pattern") Then
                dResult.Add "error_pattern", "temp_module_cleanup_failed"
            End If
            dResult.Add "cleanupFailed", True
            dResult.Add "orphanModule", strModuleName
        End If
    End If
    FinalizeRunVbaResult dResult
    RunVbaUnobserved = ConvertToJson(dResult)
    RestoreErrorBreaks
    Exit Function

ErrHandler:
    Set dResult = New Dictionary
    dResult.Add "success", False
    dResult.Add "error", Err.Description
    dResult.Add "errorNumber", CLng(Err.Number)
    ' An error that reached here was not anticipated by any specific path, and
    ' that is exactly what this classification means. Naming it is what lets a
    ' caller tell "something we understand went wrong" from "something we did
    ' not" -- before this, the two were indistinguishable.
    dResult.Add "error_pattern", "unhandled_error"
    GoTo CleanUp

End Function


'---------------------------------------------------------------------------------------
' Procedure : FinalizeRunVbaResult
' Purpose   : Completes a RunVBA result so every caller sees the same shape.
'           :
'           : CALLED FROM ONE PLACE, deliberately. RunVBA has seven exit paths and
'           : every one of them converges on CleanUp before the dictionary is
'           : serialised, so filling the common fields here covers all of them --
'           : including the unhandled-error path, which is the one most likely to be
'           : forgotten if each exit had to remember for itself.
'           :
'           : WHAT IT ADDS, AND WHY EACH IS NEEDED:
'           :
'           : error_pattern - every failure names its kind. Three paths used to carry
'           :   no classification at all, including compile failure, which is the
'           :   likeliest failure of all. A caller could see that something failed but
'           :   not what kind, which is the difference between a diagnosis and a shrug.
'           :
'           : error - failures carry human-readable text. The compile path populated
'           :   only compileError, so a caller reading `error` uniformly across
'           :   failures got nothing on the most common one. compileError keeps its
'           :   meaning; this is added beside it, not instead of it.
'           :
'           : interventionMode / actionTaken - what was allowed, and what was done.
'           :   Without BOTH, a call that dismissed a blocking dialog and a call where
'           :   nothing happened produce identical records. actionTaken is Null rather
'           :   than absent when nothing was done: absent means "did not report",
'           :   Null means "reported that nothing happened", and a caller needs to
'           :   tell those apart.
'           :
'           : detectors / actuators - which implementations were live. Comparing a
'           :   result gathered under one implementation with the same result under
'           :   another is meaningless unless each says which it was.
'           :
'           : NOTHING HERE OVERWRITES A FIELD A PATH ALREADY SET. Each path knows
'           : more about its own failure than this does; this only fills what is
'           : missing.
'---------------------------------------------------------------------------------------
'
Private Sub FinalizeRunVbaResult(ByRef dResult As Dictionary)

    If dResult Is Nothing Then Exit Sub

    ' --- The intervention record: which mechanisms were in use, and what they did
    ' Recorded on SUCCESS as well as failure. A successful call that cleared a
    ' blocking dialog on the way is precisely the case these fields exist to
    ' make visible, and restricting them to failures would lose it.
    If Not dResult.Exists("interventionMode") Then
        dResult.Add "interventionMode", CurrentInterventionMode()
    End If

    ' Null, not absent, and not the empty string. Null is the value that says
    ' "nothing was done" out loud.
    If Not dResult.Exists("actionTaken") Then
        dResult.Add "actionTaken", Null
    End If

    If Not dResult.Exists("detectors") Then
        dResult.Add "detectors", ActiveDetectorNames()
    End If
    If Not dResult.Exists("actuators") Then
        dResult.Add "actuators", ActiveActuatorNames()
    End If

    ' --- Classification and text, on failures only ------------------------
    If Not dResult.Exists("success") Then Exit Sub
    If CBool(dResult("success")) Then Exit Sub

    If Not dResult.Exists("error_pattern") Then
        dResult.Add "error_pattern", InferErrorPattern(dResult)
    End If

    ' A failure with no readable text tells a caller only that something went
    ' wrong. Where a path recorded its detail elsewhere, borrow it rather than
    ' inventing a generic sentence that says less than the field beside it.
    If Len(Nz2(dResult("error"), vbNullString)) = 0 Then
        If dResult.Exists("compileError") Then
            dResult("error") = dResult("compileError")
        Else
            dResult("error") = T("The operation failed.")
        End If
    End If

End Sub


'---------------------------------------------------------------------------------------
' Procedure : InferErrorPattern
' Purpose   : Names the kind of failure from what the result already carries.
'           :
'           : Inference is a FALLBACK, not the mechanism. A path that knows its own
'           : failure sets error_pattern directly and this never sees it; this exists
'           : so that a path which did not is still classified rather than left blank.
'           :
'           : The order matters: compileError is checked before errorNumber because a
'           : compile failure can also carry an error number, and reporting it as a
'           : runtime error would send a caller looking for a bug in code that never
'           : ran.
'---------------------------------------------------------------------------------------
'
Private Function InferErrorPattern(ByRef dResult As Dictionary) As String

    If dResult.Exists("compileError") Then
        InferErrorPattern = "compile_error"
    ElseIf dResult.Exists("errorNumber") Then
        InferErrorPattern = "runtime_error"
    Else
        InferErrorPattern = "unhandled_error"
    End If

End Function


'---------------------------------------------------------------------------------------
' Procedure : CurrentInterventionMode
' Purpose   : The intervention mode in effect for this call.
'           :
'           : OBSERVE IS THE DEFAULT AND THE ONLY MODE THIS BUILD IMPLEMENTS. The
'           : watchdog does not run here yet; nothing is detected and nothing is
'           : dismissed, so reporting "observe" is an accurate description of what
'           : happened rather than a placeholder.
'           :
'           : It is a function rather than a constant so that the call which
'           : introduces a second mode changes one place, and so that a caller
'           : reading the field never has to ask whether it means anything yet.
'---------------------------------------------------------------------------------------
'
Private Function CurrentInterventionMode() As String
    CurrentInterventionMode = "observe"
End Function


'---------------------------------------------------------------------------------------
' Procedure : ActiveDetectorNames
' Purpose   : Which detector implementations were live for this call.
'           :
'           : Empty is the honest answer on this build: RunVBA runs no watchdog, so
'           : no detector was active. An empty list says "none were running"; the
'           : field being absent would say "we did not record it", and those are
'           : different claims.
'---------------------------------------------------------------------------------------
'
Private Function ActiveDetectorNames() As Collection
    Set ActiveDetectorNames = New Collection
End Function


'---------------------------------------------------------------------------------------
' Procedure : ActiveActuatorNames
' Purpose   : Which actuator implementations were live for this call. Empty for the
'           : same reason as ActiveDetectorNames.
'---------------------------------------------------------------------------------------
'
Private Function ActiveActuatorNames() As Collection
    Set ActiveActuatorNames = New Collection
End Function


'---------------------------------------------------------------------------------------
' Procedure : IsMcpTempModuleName
' Author    : Adam Waller
' Date      : 8/27/2026
' Purpose   : Identify standard modules owned by RunVBA. Friend scope keeps this
'           : testable inside the add-in project without exposing it through COM.
'---------------------------------------------------------------------------------------
'
Friend Function IsMcpTempModuleName(ByVal strName As String, _
                                    ByVal lngComponentType As Long) As Boolean
    IsMcpTempModuleName = (lngComponentType = vbext_ct_StdModule) And _
        (StrComp(Left$(strName, Len(MCP_TEMP_MODULE_PREFIX)), _
                 MCP_TEMP_MODULE_PREFIX, vbTextCompare) = 0)
End Function


'---------------------------------------------------------------------------------------
' Procedure : SweepMcpTempModules
' Author    : Adam Waller
' Date      : 8/27/2026
' Purpose   : Remove stale RunVBA modules before adding another public
'           : MCP_TempFunction declaration. Returns False when any orphan remains.
'---------------------------------------------------------------------------------------
'
Friend Function SweepMcpTempModules(ByRef colRemoved As Collection, _
                                    ByRef colRemaining As Collection) As Boolean

    Dim cmp As VBIDE.VBComponent
    Dim intIdx As Long
    Dim strName As String

    Set colRemoved = New Collection
    Set colRemaining = New Collection

    For intIdx = CurrentVBProject.VBComponents.Count To 1 Step -1
        Set cmp = CurrentVBProject.VBComponents(intIdx)
        If IsMcpTempModuleName(cmp.Name, cmp.Type) Then
            strName = cmp.Name
            Set cmp = Nothing
            If TryRemoveMcpTempModule(strName) Then colRemoved.Add strName
        End If
        Set cmp = Nothing
    Next intIdx

    ' Verify from a fresh enumeration rather than trusting Remove.
    For intIdx = 1 To CurrentVBProject.VBComponents.Count
        Set cmp = CurrentVBProject.VBComponents(intIdx)
        If IsMcpTempModuleName(cmp.Name, cmp.Type) Then
            colRemaining.Add cmp.Name
        End If
        Set cmp = Nothing
    Next intIdx

    SweepMcpTempModules = (colRemaining.Count = 0)

End Function


'---------------------------------------------------------------------------------------
' Procedure : TryRemoveMcpTempModule
' Author    : Adam Waller
' Date      : 8/27/2026
' Purpose   : Remove a RunVBA component with one retry, releasing every stored COM
'           : reference before Remove and verifying absence from a fresh lookup.
'---------------------------------------------------------------------------------------
'
Private Function TryRemoveMcpTempModule(ByVal strModuleName As String) As Boolean

    Dim cmp As VBIDE.VBComponent
    Dim intAttempt As Long

    On Error Resume Next

    For intAttempt = 1 To 2
        Set cmp = Nothing
        Err.Clear
        Set cmp = CurrentVBProject.VBComponents(strModuleName)
        If cmp Is Nothing Then
            TryRemoveMcpTempModule = True
            Exit For
        End If

        Set cmp = Nothing
        Err.Clear
        CurrentVBProject.VBComponents.Remove CurrentVBProject.VBComponents(strModuleName)
    Next intAttempt

    If Not TryRemoveMcpTempModule Then
        Set cmp = Nothing
        Err.Clear
        Set cmp = CurrentVBProject.VBComponents(strModuleName)
        TryRemoveMcpTempModule = (cmp Is Nothing)
    End If

    Set cmp = Nothing
    If Err Then Err.Clear
    On Error GoTo 0

End Function


'---------------------------------------------------------------------------------------
' Procedure : ExecuteSQL
' Author    : Adam Waller
' Date      : 4/14/2026
' Purpose   : Execute a read-only SELECT query via CurrentDb.OpenRecordset.
'           : Returns JSON rows (field names + values), capped at lngMaxRows.
'           : Rejects non-SELECT statements.
'           : Public method for external API access (e.g., via MCP tools).
'---------------------------------------------------------------------------------------
'
Public Function ExecuteSQL(ByVal strSql As String, Optional ByVal lngMaxRows As Long = 100) As String

    Dim dResult As Dictionary
    Dim dRows As Collection
    Dim dRow As Dictionary
    Dim rst As DAO.Recordset
    Dim dbs As DAO.Database
    Dim lngRow As Long
    Dim lngField As Long

    LogUnhandledErrors
    On Error GoTo ErrHandler

    Set dResult = New Dictionary

    ' Check permission
    If Not Options.McpAllowExecuteSQL Then
        dResult.Add "success", False
        dResult.Add "error", "ExecuteSQL is disabled. Enable McpAllowExecuteSQL in VCS Options > MCP."
        ExecuteSQL = ConvertToJson(dResult)
        Exit Function
    End If

    ' Validate: only SELECT statements allowed
    Dim strTrimmed As String
    strTrimmed = Trim$(strSql)
    If LCase$(Left$(strTrimmed, 7)) <> "select " And LCase$(Left$(strTrimmed, 7)) <> "select" & vbTab Then
        dResult.Add "success", False
        dResult.Add "error", "Only SELECT statements are allowed. Received: " & Left$(strTrimmed, 50)
        ExecuteSQL = ConvertToJson(dResult)
        Exit Function
    End If

    ' Execute query
    Set dbs = CurrentDb
    Set rst = dbs.OpenRecordset(strSql, dbOpenSnapshot, dbReadOnly)

    Set dRows = New Collection
    Do While Not rst.EOF And lngRow < lngMaxRows
        Set dRow = New Dictionary
        For lngField = 0 To rst.Fields.Count - 1
            If IsNull(rst.Fields(lngField).Value) Then
                dRow.Add rst.Fields(lngField).Name, Null
            Else
                dRow.Add rst.Fields(lngField).Name, rst.Fields(lngField).Value
            End If
        Next lngField
        dRows.Add dRow
        lngRow = lngRow + 1
        rst.MoveNext
    Loop

    dResult.Add "success", True
    dResult.Add "rows", dRows
    dResult.Add "rowCount", lngRow
    dResult.Add "truncated", (Not rst.EOF)

    rst.Close
    Set rst = Nothing
    Set dbs = Nothing

    ExecuteSQL = ConvertToJson(dResult)
    Exit Function

ErrHandler:
    Set dResult = New Dictionary
    dResult.Add "success", False
    dResult.Add "error", Err.Description
    dResult.Add "errorNumber", CLng(Err.Number)
    ExecuteSQL = ConvertToJson(dResult)

End Function


'---------------------------------------------------------------------------------------
' Procedure : GetOption
' Author    : Adam Waller
' Date      : 4/14/2026
' Purpose   : Return the current value of any clsOptions property by name, with the
'           : session overrides applied.
'           : Uses CallByName for dynamic property access.
'           : Public method for external API access (e.g., via MCP tools).
'---------------------------------------------------------------------------------------
'
Public Function GetOption(ByVal strName As String) As Variant

    LogUnhandledErrors
    On Error GoTo ErrHandler

    GetOption = CallByName(SessionOptions, strName, VbGet)
    Exit Function

ErrHandler:
    ' Return error info as JSON string when property doesn't exist
    Dim dResult As Dictionary
    Set dResult = New Dictionary
    dResult.Add "success", False
    dResult.Add "error", "Could not read option '" & strName & "': " & Err.Description
    GetOption = ConvertToJson(dResult)

End Function


'---------------------------------------------------------------------------------------
' Procedure : SetOption
' Author    : Adam Waller
' Date      : 4/14/2026
' Purpose   : Set a clsOptions property by name. The change is applied immediately
'           : in memory AND persisted to a session-scoped override file in the mcp/
'           : subfolder so it survives Options reloads across operations.
'           : The user's vcs-options.json is never modified.
'           : The McpAllow* permissions are refused: they belong to the user.
'---------------------------------------------------------------------------------------
'
Public Function SetOption(ByVal strName As String, ByVal varValue As Variant) As String

    Dim dResult As Dictionary

    LogUnhandledErrors
    On Error GoTo ErrHandler

    Set dResult = New Dictionary

    If Options.IsUserControlledOption(strName) Then
        dResult.Add "success", False
        dResult.Add "error", T("{0} is the user's decision. It is set in the add-in's " & _
            "MCP options form and cannot be changed through any tool, including " & _
            "vcs_call_vba. Ask the user to change it.", var0:=strName)
        dResult.Add "error_pattern", "user_controlled_option"
        SetOption = ConvertToJson(dResult)
        Exit Function
    End If

    ' The override file lives in the export folder, so an override of the export
    ' folder itself is saved where the next options load never looks.
    If StrComp(strName, "ExportFolder", vbTextCompare) = 0 Then
        dResult.Add "success", False
        dResult.Add "error", T("ExportFolder cannot be set for a session. Export to another " & _
            "folder with the export folder argument instead.")
        dResult.Add "error_pattern", "export_folder_not_settable"
        SetOption = ConvertToJson(dResult)
        Exit Function
    End If

    ' Apply to current in-memory options
    SessionOptions.ApplySessionOverride strName, varValue

    ' Persist to session override file so the change survives Options reload
    SaveOptionOverride strName, varValue

    dResult.Add "success", True
    dResult.Add "option", strName
    dResult.Add "value", varValue
    SetOption = ConvertToJson(dResult)
    Exit Function

ErrHandler:
    Set dResult = New Dictionary
    dResult.Add "success", False
    dResult.Add "error", "Could not set option '" & strName & "': " & Err.Description
    SetOption = ConvertToJson(dResult)

End Function


'---------------------------------------------------------------------------------------
' Procedure : SessionOptions
' Author    : Adam Waller
' Date      : 11/27/2026
' Purpose   : The options with the session overrides applied. Every root operation
'           : discards the options when it finishes, and the next access loads the
'           : project file alone.
'---------------------------------------------------------------------------------------
'
Private Function SessionOptions() As clsOptions
    If Not Options.SessionOverridesLoaded Then Options.LoadOptionOverrides
    Set SessionOptions = Options
End Function


'---------------------------------------------------------------------------------------
' Procedure : SaveOptionOverride
' Author    : Adam Waller
' Date      : 4/15/2026
' Purpose   : Write an option override to the session-specific file in the mcp/
'           : subfolder. Creates the subfolder and file if they don't exist.
'           : Uses the SessionId from modObjects (set via RegisterSession) or
'           : falls back to "default" for non-session API callers.
'---------------------------------------------------------------------------------------
'
Private Sub SaveOptionOverride(strName As String, varValue As Variant)

    Dim strFolder As String
    Dim strFile As String
    Dim strSessionId As String
    Dim dFile As Dictionary
    Dim dInfo As Dictionary
    Dim dOptions As Dictionary

    LogUnhandledErrors
    On Error Resume Next

    ' Determine session ID
    strSessionId = modObjects.SessionId
    If Len(strSessionId) = 0 Then strSessionId = "default"

    ' Build file path
    strFolder = Options.GetConfiguredExportFolder & "mcp" & PathSep
    strFile = strFolder & "options-" & strSessionId & ".json"

    ' Create mcp subfolder if needed
    If Not FSO.FolderExists(strFolder) Then
        VerifyPath strFolder & "placeholder"
    End If

    ' Read existing file or create new dictionary
    If FSO.FileExists(strFile) Then
        Set dFile = ReadJsonFile(strFile)
    End If
    If dFile Is Nothing Then Set dFile = New Dictionary

    ' Update Info section
    If Not dFile.Exists("Info") Then
        Set dInfo = New Dictionary
        dInfo.Add "SessionId", strSessionId
        dInfo.Add "Source", IIf(Operation.Source = eosMCPTool, "MCP", "API")
        dInfo.Add "Created", Format$(Now, "yyyy-mm-dd hh:nn:ss")
        dInfo.Add "Modified", Format$(Now, "yyyy-mm-dd hh:nn:ss")
        dFile.Add "Info", dInfo
    Else
        dFile("Info")("Modified") = Format$(Now, "yyyy-mm-dd hh:nn:ss")
    End If

    ' Update Options section
    If Not dFile.Exists("Options") Then
        Set dOptions = New Dictionary
        dFile.Add "Options", dOptions
    End If
    If dFile("Options").Exists(strName) Then
        dFile("Options")(strName) = varValue
    Else
        dFile("Options").Add strName, varValue
    End If

    ' Write file
    WriteFile ConvertToJson(dFile, 4), strFile

    CatchAny eelWarning, "Writing option override for " & strName, ModuleName(Me) & ".SaveOptionOverride"

End Sub


'---------------------------------------------------------------------------------------
' Procedure : RegisterSession
' Author    : Adam Waller
' Date      : 4/15/2026
' Purpose   : Register an MCP/API session identifier used to scope option overrides.
'           : The session ID determines the override filename (options-{id}.json in mcp/).
'           : Called by the MCP server at startup; idempotent.
'---------------------------------------------------------------------------------------
'
Public Function RegisterSession(ByVal strSessionId As String) As String

    Dim dResult As Dictionary

    LogUnhandledErrors
    On Error GoTo ErrHandler

    modObjects.SessionId = strSessionId

    Set dResult = New Dictionary
    dResult.Add "success", True
    dResult.Add "session_id", strSessionId
    RegisterSession = ConvertToJson(dResult)
    Exit Function

ErrHandler:
    Set dResult = New Dictionary
    dResult.Add "success", False
    dResult.Add "error", "Could not register session: " & Err.Description
    RegisterSession = ConvertToJson(dResult)

End Function


'---------------------------------------------------------------------------------------
' Procedure : EndSession
' Author    : Adam Waller
' Date      : 4/15/2026
' Purpose   : End an MCP/API session by deleting its override file and reloading
'           : options without those overrides. If strSessionId is empty, uses the
'           : currently registered session.
'---------------------------------------------------------------------------------------
'
Public Function EndSession(Optional ByVal strSessionId As String) As String

    Dim dResult As Dictionary
    Dim strFile As String

    LogUnhandledErrors
    On Error GoTo ErrHandler

    If Len(strSessionId) = 0 Then strSessionId = modObjects.SessionId
    If Len(strSessionId) = 0 Then strSessionId = "default"

    ' Delete the session's override file
    strFile = Options.GetConfiguredExportFolder & "mcp" & PathSep & "options-" & strSessionId & ".json"
    If FSO.FileExists(strFile) Then DeleteFile strFile

    ' Clear session ID if it matches
    If StrComp(strSessionId, modObjects.SessionId, vbTextCompare) = 0 Then
        modObjects.SessionId = vbNullString
    End If

    ' Reload options without this session's overrides
    Set Options = Nothing
    Options.LoadProjectOptions

    Set dResult = New Dictionary
    dResult.Add "success", True
    dResult.Add "session_id", strSessionId
    dResult.Add "overrides_cleared", True
    EndSession = ConvertToJson(dResult)
    Exit Function

ErrHandler:
    Set dResult = New Dictionary
    dResult.Add "success", False
    dResult.Add "error", "Could not end session: " & Err.Description
    EndSession = ConvertToJson(dResult)

End Function


'---------------------------------------------------------------------------------------
' Procedure : GetLogContent
' Author    : Adam Waller
' Date      : 4/14/2026
' Purpose   : Read the most recent log file matching the base name (e.g., "Export").
'           : Returns the log file content as a string.
'           : Public method for external API access (e.g., via MCP tools).
'---------------------------------------------------------------------------------------
'
Public Function GetLogContent(Optional ByVal strBaseName As String = "Export") As String

    Dim strFolder As String
    Dim strPath As String
    Dim oFolder As Object
    Dim oFile As Object
    Dim strNewest As String
    Dim dResult As Dictionary

    LogUnhandledErrors
    On Error GoTo ErrHandler

    Set dResult = New Dictionary

    ' Look in the logs subfolder
    strFolder = FSO.BuildPath(Options.GetExportFolder, "logs")

    If FSO.FolderExists(strFolder) Then
        Set oFolder = FSO.GetFolder(strFolder)
        For Each oFile In oFolder.Files
            If oFile.Name Like strBaseName & "_*.log" Then
                If oFile.Path > strNewest Then strNewest = oFile.Path
            End If
        Next oFile
    End If

    If Len(strNewest) > 0 Then
        dResult.Add "success", True
        dResult.Add "logPath", strNewest
        dResult.Add "content", ReadFile(strNewest)
    Else
        dResult.Add "success", False
        dResult.Add "error", "No log files found matching '" & strBaseName & "_*.log' in " & strFolder
    End If

    GetLogContent = ConvertToJson(dResult)
    Exit Function

ErrHandler:
    Set dResult = New Dictionary
    dResult.Add "success", False
    dResult.Add "error", Err.Description
    GetLogContent = ConvertToJson(dResult)

End Function


'---------------------------------------------------------------------------------------
' Procedure : Version
' Author    : Adam Waller
' Date      : 1/13/2021
' Purpose   : Return the version of this (CodeDB) instance of VCS.
'---------------------------------------------------------------------------------------
'
Public Property Get Version() As String
    Version = GetVCSVersion
End Property


'---------------------------------------------------------------------------------------
' Procedure : GetVCSVersion
' Author    : Adam Waller
' Date      : 1/22/2026
' Purpose   : Return the version of this (CodeDB) instance of VCS.
'           : Public method for external API access (e.g., via API function).
'---------------------------------------------------------------------------------------
'
Public Function GetVCSVersion() As String
    GetVCSVersion = modVCSUtility.GetVCSVersion
End Function


'---------------------------------------------------------------------------------------
' Procedure : GetExportFolder
' Author    : Adam Waller
' Date      : 1/22/2026
' Purpose   : Return the current export folder path for the project.
'           : Public method for external API access (e.g., via API function).
'---------------------------------------------------------------------------------------
'
Public Function GetExportFolder() As String
    GetExportFolder = Options.GetExportFolder
End Function


'---------------------------------------------------------------------------------------
' Procedure : IsDatabaseOpen
' Author    : Adam Waller
' Date      : 1/22/2026
' Purpose   : Return whether a database file is currently open.
'           : Public method for external API access (e.g., via API function).
'---------------------------------------------------------------------------------------
'
Public Function IsDatabaseOpen() As Boolean
    IsDatabaseOpen = modDatabase.DatabaseFileOpen
End Function


'---------------------------------------------------------------------------------------
' Procedure : GetProjectName
' Author    : Adam Waller
' Date      : 1/22/2026
' Purpose   : Return the name of the currently open project/database.
'           : Returns empty string if no database is open.
'           : Public method for external API access (e.g., via API function).
'---------------------------------------------------------------------------------------
'
Public Function GetProjectName() As String
    If modDatabase.DatabaseFileOpen Then
        GetProjectName = CurrentProject.Name
    Else
        GetProjectName = vbNullString
    End If
End Function


'---------------------------------------------------------------------------------------
' Procedure : IsVBACompiled
' Author    : Adam Waller
' Date      : 1/26/2026
' Purpose   : Check if the VBA project is in a compiled state.
'           : Returns True if compiled, False otherwise.
'           : Public method for external API access (e.g., via API function).
'---------------------------------------------------------------------------------------
'
Public Function IsVBACompiled() As Boolean
    LogUnhandledErrors
    On Error Resume Next
    ' Application.IsCompiled returns True if project is compiled, False if not
    IsVBACompiled = Application.IsCompiled
    On Error GoTo 0
End Function


'---------------------------------------------------------------------------------------
' Procedure : CompileVBA
' Author    : Adam Waller
' Date      : 1/26/2026
' Purpose   : Compile all VBA modules in the current database and return success status.
'           : Returns True if compilation succeeded (project is compiled), False if failed.
'           : Public method for external API access (e.g., via API function).
'---------------------------------------------------------------------------------------
'
Public Function CompileVBA(Optional ByVal blnSuppressWarnings As Boolean = False) As Boolean
    LogUnhandledErrors
    On Error GoTo ErrHandler

    Dim blnCompiledAfter As Boolean

    ' Suppress warnings if requested (we'll restore them in cleanup)
    If blnSuppressWarnings Then
        DoCmd.SetWarnings False
    End If

    ' Make sure we are running this in the CurrentDB, not the CodeDB
    Set VBE.ActiveVBProject = CurrentVBProject

    ' Compile all modules
    DoCmd.RunCommand acCmdCompileAllModules
    DoEvents

    ' Check if compilation succeeded by checking IsCompiled
    LogUnhandledErrors
    On Error Resume Next
    blnCompiledAfter = Application.IsCompiled
    On Error GoTo ErrHandler

    ' Restore warnings if we suppressed them
    If blnSuppressWarnings Then
        DoCmd.SetWarnings True
    End If

    ' Return True if compiled, False if not
    CompileVBA = blnCompiledAfter
    Exit Function

ErrHandler:
    ' Always restore warnings if we suppressed them, even on error
    If blnSuppressWarnings Then
        LogUnhandledErrors
        On Error Resume Next
        DoCmd.SetWarnings True
        On Error GoTo 0
    End If

    ' Return False on any error
    CompileVBA = False
End Function


'---------------------------------------------------------------------------------------
' Procedure : RunRoundtripTests
' Author    : Adam Waller
' Date      : 4/24/2026
' Purpose   : Run the object round-trip regression harness against a fixture
'           : folder. Each fixture is imported into a sandbox object, exported,
'           : re-imported, and re-exported, with comparisons at every step.
'           :
'           : strFixtureFolder
'           :   - When empty (default), uses the corpus shipped with the add-in
'           :     at <addin>.src/../Testing/Fixtures/.
'           :   - Otherwise, the absolute path of a folder containing fixture
'           :     subfolders by component type (e.g. queries/select/, queries/
'           :     regression/) following the layout documented in
'           :     Wiki/Regression-Testing.md.
'           :
'           : blnRebaseline
'           :   - False (default): comparisons that mismatch are reported as
'           :     failures.
'           :   - True: mismatched fixture files are overwritten by the actual
'           :     export output (with name-bearing fields normalized back to
'           :     the canonical name). Use sparingly and review the diff in
'           :     git before committing.
'           :
'           : Returns a JSON string with this shape:
'           :   { "success": Boolean,
'           :     "fixtureFolder": String,
'           :     "scratchFolder": String,
'           :     "rebaseline": Boolean,
'           :     "logPath": String,
'           :     "stats": { "total","passed","failed","skipped","errors","elapsedSeconds" },
'           :     "results": [ { "fixture", "name", "type", "status", "checks":[...] }, ... ] }
'           :
'           : Live progress is also emitted through the standard Log singleton
'           : (visible in the main console form) and the per-session log file
'           : at <fixtureFolder>/logs/ObjectRoundtrip_<opId>.log.
'           :
'           : This is a developer/CI tool, not a user feature. It will refuse
'           : to run while another VCS operation (export/build/merge) is in
'           : progress, and it disables the change-tracking index for the
'           : duration of the run so test imports/exports do not pollute
'           : vcs-index.idx.
'---------------------------------------------------------------------------------------
'
Public Function RunRoundtripTests(Optional ByVal strFixtureFolder As String = vbNullString, _
    Optional ByVal blnRebaseline As Boolean = False) As String
    RunRoundtripTests = modTestRoundtrip.RunObjectRoundtripTests(strFixtureFolder, blnRebaseline)
End Function


'---------------------------------------------------------------------------------------
' Procedure : ValidateQuerySqlBuilder
' Author    : Adam Waller
' Date      : 4/29/2026
' Purpose   : Run the query SQL builder validation tool against the current database.
'           : The validator compares fast MSysQueries-based SQL reconstruction against
'           : Access's QueryDefs.SQL text and writes diagnostic artifacts for review.
'           : Pass no arguments to validate all queries, or one/more query names to
'           : validate a targeted batch in a single log/artifact folder.
'---------------------------------------------------------------------------------------
'
Public Function ValidateQuerySqlBuilder(ParamArray varQueryNames() As Variant) As String
    ValidateQuerySqlBuilder = modTestQuerySqlBuilder.RunQuerySqlBuilderValidation(varQueryNames)
End Function


'---------------------------------------------------------------------------------------
' Procedure : InspectQuerySqlStorage
' Author    : Adam Waller
' Date      : 4/30/2026
' Purpose   : Developer diagnostic helper. Creates a temporary sandbox query from
'           : SQL, optionally asks Access to save it from Design View, reads the
'           : resulting MSysQueries rows, and deletes the sandbox query.
'---------------------------------------------------------------------------------------
'
Public Function InspectQuerySqlStorage(ByVal strSql As String, _
    Optional ByVal blnForceDesignView As Boolean = False) As String
    InspectQuerySqlStorage = modTestQuerySqlBuilder.InspectQuerySqlStorage(strSql, blnForceDesignView)
End Function


'---------------------------------------------------------------------------------------
' Procedure : CompareSqlBuilderArtifacts
' Author    : Adam Waller
' Date      : 4/30/2026
' Purpose   : Developer diagnostic helper. Compares validation artifact
'           : access.sql/generated.sql pairs through DAO row counts and schemas,
'           : writing a ledger beside the artifact folders.
'---------------------------------------------------------------------------------------
'
Public Function CompareSqlBuilderArtifacts(ByVal strArtifactRoot As String) As String
    CompareSqlBuilderArtifacts = modTestQuerySqlBuilder.CompareSqlBuilderArtifacts(strArtifactRoot)
End Function


'---------------------------------------------------------------------------------------
' Procedure : HandleTestAssertion
' Author    : Adam Waller
' Date      : 5/7/2026
' Purpose   : Assertion dispatcher called from modTestAssert.TestAssert via
'           : Application.Run. When a test run is active, records the assertion
'           : result and returns True. When no run is active, returns False so
'           : the caller falls back to Debug.Assert.
'---------------------------------------------------------------------------------------
'
Public Function HandleTestAssertion(ByVal blnCondition As Boolean, _
                                     ByVal varContext As Variant) As Boolean
    If TestRunner.State <> etrsRunning Then
        HandleTestAssertion = False
        Exit Function
    End If
    HandleTestAssertion = True
    TestRunner.RecordAssertion blnCondition, varContext
End Function


'---------------------------------------------------------------------------------------
' Procedure : RunTests
' Author    : Adam Waller
' Date      : 5/7/2026
' Purpose   : Scan for tests in CurrentVBProject and run them. Streams progress to
'           : the frmVCSMain log console. Returns a JSON summary of results.
'           : Pass one or more filter arguments to restrict which tests run:
'           :   ?VCS.RunTests("clsTestParser", "modTestEncoding")
'           :   ?VCS.RunTests("-slow")
'           : Omit arguments to run all tests. The DefaultTestFilter option is NOT
'           : applied here; use RunFilteredTests for that (ribbon entry point).
'---------------------------------------------------------------------------------------
'
Public Function RunTests(ParamArray varFilters() As Variant) As String

    Dim blnFiltered As Boolean

    ' Determine whether a filter was supplied
    blnFiltered = (UBound(varFilters) >= LBound(varFilters))

    If blnFiltered Then
        RunTests = ExecuteTests(CVar(varFilters), True)
    Else
        RunTests = ExecuteTests(Empty, False)
    End If

End Function


'---------------------------------------------------------------------------------------
' Procedure : RunTestsHeadless
' Author    : Adam Waller
' Date      : 7/9/2026
' Purpose   : Automation/CI entry point. Runs tests with no forms and no prompts
'           : (missing modTestAssert is installed silently), always exports JUnit
'           : XML, and returns a machine-readable JSON summary including allPassed,
'           : cancelled, junitPath, and statePath. Same filter syntax as RunTests.
'           : Example (COM automation):
'           :   ?VCS.RunTestsHeadless("SQL", "-slow")
'---------------------------------------------------------------------------------------
'
Public Function RunTestsHeadless(ParamArray varFilters() As Variant) As String

    Dim blnFiltered As Boolean

    blnFiltered = (UBound(varFilters) >= LBound(varFilters))

    If blnFiltered Then
        RunTestsHeadless = ExecuteTests(CVar(varFilters), True, blnHeadless:=True)
    Else
        RunTestsHeadless = ExecuteTests(Empty, False, blnHeadless:=True)
    End If

End Function


'---------------------------------------------------------------------------------------
' Procedure : RunFilteredTests
' Author    : Adam Waller
' Date      : 5/21/2026
' Purpose   : Ribbon entry point for running tests. Reads the DefaultTestFilter option
'           : and applies it automatically. If the option is empty, runs all tests.
'---------------------------------------------------------------------------------------
'
Public Function RunFilteredTests() As String
    RunFilteredTests = RunTestsMatching(Nz(Options.DefaultTestFilter, vbNullString))
End Function


'---------------------------------------------------------------------------------------
' Procedure : RunTestsMatching
' Author    : Adam Waller
' Date      : 11/24/2026
' Purpose   : Run the tests matching a comma-separated filter string, or all tests
'           : when it is empty. Unlike RunFilteredTests, the DefaultTestFilter option
'           : is not read, so a caller passing its own filter (the MCP server) has no
'           : need to set that option and leave a session override file behind.
'           :   ?VCS.RunTestsMatching("SQL,-slow")
'---------------------------------------------------------------------------------------
'
Public Function RunTestsMatching(Optional ByVal strFilter As String = vbNullString) As String

    Dim arrParts() As String
    Dim lngIdx As Long

    strFilter = Trim$(strFilter)

    If Len(strFilter) = 0 Then
        RunTestsMatching = ExecuteTests(Empty, False)
    Else
        arrParts = Split(strFilter, ",")
        For lngIdx = LBound(arrParts) To UBound(arrParts)
            arrParts(lngIdx) = Trim$(arrParts(lngIdx))
        Next lngIdx
        RunTestsMatching = ExecuteTests(CVar(arrParts), True)
    End If

End Function


'---------------------------------------------------------------------------------------
' Procedure : OpenTestRunner
' Author    : Adam Waller
' Date      : 7/8/2026
' Purpose   : Open the web test runner to VIEW the last run's results without running.
'           : The UI rehydrates from the in-memory results (failed set ready to re-run).
'           : Requires the web runner to be enabled and supported on this Access build.
'---------------------------------------------------------------------------------------
'
Public Sub OpenTestRunner()
    If Not Options.UseWebTestRunner Or Not modTestRunnerUI.EdgeTestRunnerSupported() Then
        MsgBox2 T("Web Test Runner Unavailable"), _
            T("The HTML test runner is disabled or not supported on this Access build."), _
            T("Enable it in Options, or use Run Tests for the console runner."), vbInformation
        Exit Sub
    End If
    modTestRunnerUI.OpenTestRunnerForResults
    modTestRunnerUI.WaitForWebRunnerReady
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestRunnerDiag
' Author    : Adam Waller
' Date      : 8/17/2026
' Purpose   : Enable or disable the web test runner diagnostic trace. When enabling,
'           : returns the folder where the next session file will be written (the file
'           : itself is created when the runner opens). When disabling, flushes the
'           : current session and returns its log path.
'---------------------------------------------------------------------------------------
'
Public Function TestRunnerDiag(ByVal blnEnabled As Boolean) As String

    modTestRunnerDiag.DiagEnabled = blnEnabled
    If blnEnabled Then
        If Len(modTestRunnerDiag.CurrentLogPath) > 0 Then
            TestRunnerDiag = modTestRunnerDiag.CurrentLogPath
        Else
            TestRunnerDiag = modTestRunnerDiag.DiagFolder
        End If
    Else
        TestRunnerDiag = modTestRunnerDiag.CurrentLogPath
    End If

End Function


'---------------------------------------------------------------------------------------
' Procedure : ExportTestResultsJUnit
' Author    : Adam Waller
' Date      : 7/8/2026
' Purpose   : Generate JUnit XML from the durable test-state.json without running tests.
'---------------------------------------------------------------------------------------
'
Public Sub ExportTestResultsJUnit(Optional ByVal strPath As String = vbNullString)

    Dim strResult As String

    strResult = modTestJUnit.ExportFromState(strPath)
    If Len(strResult) = 0 Then
        MsgBox2 T("No Test State"), _
            T("No durable test state file was found to export."), _
            T("Run tests first, or check the test-results folder."), vbInformation
    End If

End Sub


'---------------------------------------------------------------------------------------
' Procedure : ExportTestResultsHtml
' Author    : Adam Waller
' Date      : 7/8/2026
' Purpose   : Generate the HTML test-results report from durable test-state.json
'           : without running tests.
'---------------------------------------------------------------------------------------
'
Public Sub ExportTestResultsHtml(Optional ByVal strPath As String = vbNullString)

    Dim strResult As String

    strResult = modTestReport.ExportResultsHtml(strPath)
    If Len(strResult) = 0 Then
        MsgBox2 T("No Test State"), _
            T("No durable test state file was found to export."), _
            T("Run tests first, or check the test-results folder."), vbInformation
    End If

End Sub


'---------------------------------------------------------------------------------------
' Procedure : ExecuteTests
' Author    : Adam Waller
' Date      : 5/21/2026
' Purpose   : Shared implementation for RunTests, RunFilteredTests, and
'           : RunTestsHeadless. Scans for tests, optionally applies filters, runs the
'           : suite, and returns a JSON summary. Headless mode is for automation/CI:
'           : no forms, no prompts, console path forced, JUnit always exported.
'---------------------------------------------------------------------------------------
'
Private Function ExecuteTests(varFilters As Variant, blnFiltered As Boolean, _
    Optional ByVal blnHeadless As Boolean = False) As String

    Dim blnAllPassed As Boolean
    Dim lngPassed As Long
    Dim lngFailed As Long
    Dim lngErrored As Long
    Dim lngEmpty As Long
    Dim colKeys As Collection
    Dim lngIdx As Long
    Dim strFilter As String
    Dim blnLogWasActive As Boolean
    Dim blnUseWebRunner As Boolean
    Dim strJUnitPath As String
    Dim cRoot As clsRootOperationLease
    Dim cTrapping As clsVbeErrorTrappingScope
    Dim dExternalPlan As Dictionary

    ' An automation session has no one to click Run in the web runner and no
    ' console to watch, so any API/MCP-initiated run is headless regardless of
    ' which entry point was called. Operation.Source is the established signal
    ' for suppressing UI on behalf of these callers.
    If Operation.AutomationSource Then blnHeadless = True
    If blnHeadless Then Set cTrapping = BeginVbeErrorTrappingScope(eetBreakOnUnhandledErrors)

    If Not DatabaseFileOpen Then
        If blnHeadless Then
            ExecuteTests = "{""error"":""No database open""}"
        Else
            MsgBox2 T("No Database Open"), _
                T("Please open a database file before running tests."), _
                , vbInformation
        End If
        Exit Function
    End If

    ' A test run needs two projects: the installed add-in, loaded as a library, hosts
    ' the runner singleton and the TestAssert every assertion routes through, while the
    ' code under test is whatever CurrentVBProject holds. Opening the installed copy as
    ' the current database collapses both roles onto one file -- scanning then finds the
    ' library's own components, and InstallTestAssertModule below would write a module
    ' into a VBA project that is currently executing, which resets it mid-run. Refuse
    ' before either can happen; the development copy in the repository is the host.
    If CurrentDbIsInstalledAddIn Then
        If blnHeadless Then
            ExecuteTests = "{""error"":""Refusing to run tests in the installed add-in. " & _
                "Open the development copy of the add-in and run them there.""}"
        Else
            MsgBox2 T("Wrong Database for Tests"), _
                T("Tests cannot be run in the installed add-in, which is only meant to " & _
                  "be loaded as a library."), _
                T("Open the development copy of the add-in and run the tests there."), _
                vbExclamation
        End If
        Exit Function
    End If

    ' Ensure modTestAssert is present. A headless run installs it further down, inside
    ' its root: an automation session has no one to answer a prompt.
    If Not TestAssertModuleExists And Not blnHeadless Then
        If vbYes = MsgBox2(T("Test Helper Not Found"), _
            T("The modTestAssert module was not found in the current project."), _
            T("Would you like to install it now?"), _
            vbYesNo + vbQuestion, , vbNo) Then
            InstallTestAssertModule
        Else
            Exit Function
        End If
    End If

    ' Offer to migrate if no module (other than modTestAssert) uses TestAssert yet
    ' (skipped in headless mode)
    If Not TestAssertInUse And Not blnHeadless Then
        If vbYes = MsgBox2(T("TestAssert Not In Use"), _
            T("No test modules are using TestAssert yet. Would you like to migrate " & _
              "Debug.Assert calls to TestAssert in your test modules?"), _
            T("You can always do this manually later."), _
            vbYesNo + vbQuestion, , vbNo) Then
            MigrateDebugAssert
        End If
    End If

    blnLogWasActive = Log.Active

    blnUseWebRunner = Options.UseWebTestRunner And modTestRunnerUI.EdgeTestRunnerSupported() _
        And Not blnHeadless

    ' Web runner path: open the form only. Do NOT begin an Operation here — bridge
    ' callbacks own the operation lifecycle when the user clicks Run. Beginning here
    ' left eosRunning stuck after hide/reopen and blocked the next Run Tests click.
    If blnUseWebRunner Then
        If blnFiltered Then
            For lngIdx = LBound(varFilters) To UBound(varFilters)
                If Len(strFilter) > 0 Then strFilter = strFilter & ", "
                strFilter = strFilter & Trim$(CStr(varFilters(lngIdx)))
            Next lngIdx
            modTestRunnerUI.SetWebRunnerDefaultFilter strFilter
        Else
            modTestRunnerUI.SetWebRunnerDefaultFilter vbNullString
        End If

        modTestRunnerUI.OpenWebTestRunner
        modTestRunnerUI.WaitForWebRunnerReady
        Exit Function
    End If

    ' The mirror of the installed-add-in guard above, placed where tests are about to
    ' EXECUTE rather than at the entry point, so opening the web runner is unaffected.
    ' When the code running here is the database under test, the run would happen in
    ' that database's own runner. Assertions reach the runner through the installed
    ' add-in, so such a run records nothing -- every test EMPTY -- and a runner
    ' executing inside the project it rewrites has crashed Access. The web runner's
    ' Run button is guarded the same way in modTestRunnerUI.AcceptBridgeRun.
    ' Asked of the existing singleton, never of a New clsTestRunner: releasing an
    ' instance runs Class_Terminate, which calls into the project under test.
    With TestRunner
        If .IsInsideTestedProject(CodeProject.FullName, CurrentProject.FullName) Then
            If blnHeadless Then
                ExecuteTests = .SelfHostRefusalJson
            Else
                MsgBox2 T("Wrong Runner for Tests"), _
                    T("The test runner is running inside the project it would test, so no " & _
                      "assertion could be recorded."), _
                    T("Install the add-in and run the tests through the installed add-in."), _
                    vbExclamation
            End If
            Exit Function
        End If
    End With

    ' A headless root has to be marked unattended before it begins: Attended is captured
    ' once, at root creation, and is immutable for the life of the operation.
    If blnHeadless Then
        Set cRoot = Operation.TryBeginUnattendedRoot(eotTestRun)
    Else
        Set cRoot = Operation.TryBeginRoot(eotTestRun)
    End If
    If cRoot Is Nothing Then Exit Function

    Operation.InteractionMode = eimSilent
    Log.Active = True
    Log.ClearErrorJournal

    ' No console form in headless mode (automation sessions have no UI to update).
    ' Same Immediate-window mute the web runner uses: thousands of Debug.Print
    ' fragments otherwise stall the Access thread for a full suite.
    If Not blnHeadless Then
        PrepareTestConsole
    Else
        Log.SuppressDebugOutput = True
    End If

    ' Build filter description for log heading
    If blnFiltered Then
        For lngIdx = LBound(varFilters) To UBound(varFilters)
            If Len(strFilter) > 0 Then strFilter = strFilter & ", "
            strFilter = strFilter & CStr(varFilters(lngIdx))
        Next lngIdx
    End If

    ' Display heading
    With Log
        .Spacer
        If blnFiltered Then
            .Add T("Running Tests (filtered: {0})", var0:=strFilter), False
        Else
            .Add T("Running Tests"), False
        End If
        .Add CurrentProject.Name
        .Add T("VCS Version {0}", var0:=GetVCSVersion)
        .Add T("Full Path: {0}", var0:=CurrentProject.FullName), False
        If Len(Operation.SourceName) > 0 Then .Add T("Source: {0}", var0:=Operation.SourceName), False
        .Add Now
        .Spacer
    End With

    ' A headless run installs a missing modTestAssert here rather than before the root:
    ' InstallTestAssertModule reports with MsgBox2, which the silent root routes to the
    ' log instead of a dialog, and a refused run leaves the project untouched.
    If blnHeadless Then
        If Not TestAssertModuleExists Then InstallTestAssertModule
    End If

    ' Scan for tests
    Log.Add T("Scanning for tests...")
    Log.Flush
    TestRunner.Scan

    If TestRunner.Tests.Count = 0 Then
        Log.Add T("No test subs found in the current project.")
        If Not blnHeadless Then FinalizeTestConsole True
        Log.Active = blnLogWasActive
        Log.SuppressDebugOutput = False
        cRoot.Complete eorSuccess
        Exit Function
    End If

    ' Apply filter if specified (resolves module, suite, procedure, and tag matches)
    If blnFiltered Then
        Set colKeys = TestRunner.ResolveFilters(varFilters)
        ' The same filters decide which compiled binaries' suites run. A filter that
        ' names only those ("worker", a Library_ suite) selects no VBA test and is
        ' still a run.
        Set dExternalPlan = New Dictionary
        If modTestExternal.IsAddInCheckout(CurrentProject.Path) Then
            Set dExternalPlan = modTestExternal.ExternalRunPlan(varFilters)
        End If
        TestRunner.SetExternalPlan dExternalPlan
        If colKeys.Count = 0 And dExternalPlan.Count = 0 Then
            TestRunner.SetExternalPlan Nothing
            Log.Add T("No tests found matching filter: {0}", var0:=strFilter)
            If Not blnHeadless Then FinalizeTestConsole True
            Log.Active = blnLogWasActive
            Log.SuppressDebugOutput = False
            cRoot.Complete eorSuccess
            Exit Function
        End If
        Log.Add T("Found {0} sub(s) matching filter. Running...", var0:=colKeys.Count)
    Else
        Log.Add T("Found {0} test sub(s). Running...", var0:=TestRunner.Tests.Count)
    End If
    Log.Spacer True, 61

    DoCmd.Hourglass True

    TestRunner.InvokeGlobalTestSetup

    ' Run tests (filtered or all)
    If blnFiltered Then
        TestRunner.RunSelected colKeys
    Else
        TestRunner.RunAll
    End If
    Dim strJsonPath As String
    strJsonPath = TestRunner.SaveResults
    modTestState.PersistAfterRun

    ' CI must always get the JUnit XML, regardless of the export option
    If blnHeadless Then strJUnitPath = modTestJUnit.ExportFromState()

    ' Detect cancellation (before computing summary, so "all passed" is not
    ' incorrectly reported when only a subset ran before the user canceled)
    Dim blnCanceled As Boolean
    blnCanceled = (TestRunner.State = etrsCancelled)

    ' Summary
    lngPassed = TestRunner.PassedCount
    lngFailed = TestRunner.FailedCount
    lngErrored = TestRunner.ErroredCount
    lngEmpty = TestRunner.EmptyCount
    ' The one definition of green, shared with the results JSON: skipped tests were not
    ' tested, so a run containing one has not shown that everything works.
    blnAllPassed = TestRunner.RunIsGreen(blnCanceled, lngPassed, lngFailed, lngErrored, _
        TestRunner.SkippedCount)

    Log.Flush
    DoCmd.Hourglass False

    ' Add performance data to log file and save
    Perf.EndTiming
    With Log
        .Add vbNewLine & Perf.GetReports, False
        .SaveFile
    End With

    If blnHeadless Then
        ExecuteTests = TestRunner.GetResultsAsJson(strJUnitPath, _
            modTestState.GetStateFilePath, Log.SavedLogFilePath, strJsonPath)
    Else
        FinalizeTestConsole blnAllPassed, Log.SavedLogFilePath, blnCanceled, strJsonPath
        ExecuteTests = TestRunner.GetResultsAsJson
    End If

    TestRunner.InvokeGlobalTestTeardown

    Log.Active = blnLogWasActive
    Log.SuppressDebugOutput = False
    cRoot.Complete IIf(blnCanceled, eorCanceled, IIf(blnAllPassed, eorSuccess, eorFailed))

End Function


'---------------------------------------------------------------------------------------
' Procedure : PrepareTestConsole
' Author    : Adam Waller
' Date      : 5/8/2026
' Purpose   : Open frmVCSMain and configure it for test runner output.
'---------------------------------------------------------------------------------------
'
Private Sub PrepareTestConsole()
    On Error Resume Next
    If Not IsLoaded(acForm, "frmVCSMain", False) Then
        DoCmd.OpenForm "frmVCSMain", , , , , acHidden
    End If
    With Form_frmVCSMain
        .ApplyTestConsoleLayout
        .ResetForOperation
        .SetStatusText T("Running Tests"), _
            T("Executing tests in the current project"), _
            T("Results are displayed below as each test completes.")
    End With
    Err.Clear
End Sub


'---------------------------------------------------------------------------------------
' Procedure : FinalizeTestConsole
' Author    : Adam Waller
' Date      : 5/8/2026
' Purpose   : Update the main form after test execution completes.
'---------------------------------------------------------------------------------------
'
Private Sub FinalizeTestConsole(blnAllPassed As Boolean, _
    Optional ByVal strLogPath As String = vbNullString, _
    Optional ByVal blnCanceled As Boolean = False, _
    Optional ByVal strCopyPath As String = vbNullString)

    Dim strReportPath As String

    On Error Resume Next
    With Form_frmVCSMain
        .txtLog.ScrollBars = 2
        .strLastLogFilePath = strLogPath
        .cmdOpenLogFile.Visible = (Len(strLogPath) > 0)
        .cmdCopyPath.Visible = .cmdOpenLogFile.Visible
        .strCopyToClipboardPath = IIf(Len(strCopyPath) > 0, strCopyPath, strLogPath)
        .strLastTestResultsPath = vbNullString
        .cmdOpenTestResults.Visible = False
        If Options.ExportTestResultsHtml Then
            strReportPath = modTestState.GetTestResultsFolder() & "test-results.html"
            If FSO.FileExists(strReportPath) Then
                .strLastTestResultsPath = strReportPath
                .cmdOpenTestResults.Visible = True
            End If
        End If
        If blnCanceled Then
            .SetStatusText T("Canceled"), T("Tests Canceled"), _
                T("The test run was canceled. Partial results are available in the log file.")
        ElseIf blnAllPassed Then
            .SetStatusText T("Finished"), T("All Tests Passed"), _
                T("All tests completed successfully. Click the log button to view the full results.")
        ElseIf TestRunner.FailedCount = 0 And TestRunner.ErroredCount = 0 And TestRunner.SkippedCount > 0 Then
            ' Nothing failed, but not everything ran -- say that, rather than "failed".
            .SetStatusText T("Finished"), T("Some Tests Were Skipped"), _
                T("Nothing failed, but skipped tests did not run, so this run does not show that everything works. The SKIP lines above give each reason.")
        Else
            .SetStatusText T("Finished"), T("Some Tests Failed"), _
                T("Review the results above for details on failed tests. Click the log button to view the full log.")
        End If
    End With
    Err.Clear
End Sub


'---------------------------------------------------------------------------------------
' Procedure : InstallTestAssertModule
' Author    : Adam Waller
' Date      : 5/7/2026
' Purpose   : Install the modTestAssert helper module into the current project.
'           : Follows the same pattern as CreateLetterCasingTemplate.
'---------------------------------------------------------------------------------------
'
Public Sub InstallTestAssertModule()

    Dim cmp As VBIDE.VBComponent
    Dim cCode As New clsConcat

    If TestAssertModuleExists Then
        MsgBox2 T("Already Installed"), _
            T("The modTestAssert module already exists in the current project."), _
            , vbInformation
        Exit Sub
    End If

    Set cmp = CurrentVBProject.VBComponents.Add(vbext_ct_StdModule)
    cmp.Name = "modTestAssert"

    With cCode
        .AppendOnAdd = vbCrLf
        .Add "'---------------------------------------------------------------------------------------"
        .Add "' Module    : modTestAssert"
        .Add "' Purpose   : Lightweight assertion module for VBA test suites. TestAssert is a"
        .Add "'           : near-drop-in replacement for Debug.Assert that integrates with the"
        .Add "'           : VCS add-in test runner when available, and falls back to Debug.Assert"
        .Add "'           : when the add-in is not loaded or no test run is active."
        .Add "'---------------------------------------------------------------------------------------"
        .Add "Option Compare Database"
        .Add "Option Explicit"
        .Add "'@Folder(""Tests"")"
        .Add vbNullString
        .Add "' True while a test run is driving this project. Set by the test runner,"
        .Add "' which executes in the add-in - a different VBA project - and so cannot be"
        .Add "' observed from here any other way. Guard anything that waits for a person,"
        .Add "' so an unattended run cannot stall on it:"
        .Add "'"
        .Add "'   If Not TestRunActive Then MsgBox ""Import complete."", vbInformation"
        .Add "'"
        .Add "Public TestRunActive As Boolean"
        .Add vbNullString
        .Add "Private m_strAddInPath As String"
        .Add vbNullString
        .Add "Public Sub TestAssert(ByVal condition As Boolean, _"
        .Add "                      Optional ByVal context As Variant)"
        .Add "    On Error Resume Next"
        .Add "    Dim blnHandled As Boolean"
        .Add "    blnHandled = Application.Run(ResolveAddInPath() & "".HandleTestAssertion"", condition, context)"
        .Add "    If Err.Number <> 0 Or Not blnHandled Then"
        .Add "        Err.Clear"
        .Add "        Debug.Assert condition"
        .Add "    End If"
        .Add "End Sub"
        .Add vbNullString
        .Add "'---------------------------------------------------------------------------------------"
        .Add "' Procedure : TestSkip"
        .Add "' Purpose   : Declare that the current test cannot run here, and why. The runner"
        .Add "'           : reports it as SKIPPED, and a run with a skip is not reported as"
        .Add "'           : passing. Exit the test straight after calling it."
        .Add "'---------------------------------------------------------------------------------------"
        .Add "Public Sub TestSkip(ByVal reason As String)"
        .Add "    On Error Resume Next"
        .Add "    Dim blnHandled As Boolean"
        .Add "    blnHandled = Application.Run(ResolveAddInPath() & "".HandleTestSkip"", reason)"
        .Add "    If Err.Number <> 0 Or Not blnHandled Then"
        .Add "        Err.Clear"
        .Add "        Debug.Print ""TestSkip: "" & reason"
        .Add "    End If"
        .Add "End Sub"
        .Add vbNullString
        .Add "'---------------------------------------------------------------------------------------"
        .Add "' Procedure : SetTestRunActive"
        .Add "' Purpose   : Called by the VCS test runner as a run starts and finishes."
        .Add "'           : Application.Run reaches procedures, not variables, so the flag is"
        .Add "'           : set through here."
        .Add "'---------------------------------------------------------------------------------------"
        .Add "Public Sub SetTestRunActive(ByVal blnActive As Boolean)"
        .Add "    TestRunActive = blnActive"
        .Add "End Sub"
        .Add vbNullString
        .Add "Private Function ResolveAddInPath() As String"
        .Add "    If Len(m_strAddInPath) = 0 Then"
        .Add "        m_strAddInPath = GetSetting(""MSAccessVCS"", ""Install"", ""Install Folder"", _"
        .Add "            Environ$(""AppData"") & ""\MSAccessVCS"") & ""\Version Control"""
        .Add "    End If"
        .Add "    ResolveAddInPath = m_strAddInPath"
        .Add "End Function"
        .Add vbNullString
        .Add "'---------------------------------------------------------------------------------------"
        .Add "' Procedure : GlobalTestSetup"
        .Add "' Purpose   : Optional suite-level setup. Called once per VCS.RunTests invocation,"
        .Add "'           : immediately before the first test runs."
        .Add "'---------------------------------------------------------------------------------------"
        .Add "Public Sub GlobalTestSetup()"
        .Add "    ' Add one-time setup here (e.g. reset shared test state, sweep leftover temp data)."
        .Add "    ' Leave empty if your project does not need suite-level setup."
        .Add "End Sub"
        .Add vbNullString
        .Add "'---------------------------------------------------------------------------------------"
        .Add "' Procedure : GlobalTestTeardown"
        .Add "' Purpose   : Optional suite-level cleanup. Called once per VCS.RunTests invocation"
        .Add "'           : after all tests complete and results JSON is built."
        .Add "'---------------------------------------------------------------------------------------"
        .Add "Public Sub GlobalTestTeardown()"
        .Add "    ' Add one-time cleanup here (e.g. delete temp objects created during the run)."
        .Add "    ' Leave empty if your project does not need suite-level teardown."
        .Add "End Sub"
    End With

    If cmp.CodeModule.CountOfLines > 0 Then
        cmp.CodeModule.DeleteLines 1, cmp.CodeModule.CountOfLines
    End If
    cmp.CodeModule.InsertLines 1, cCode.GetStr

    ' Save now, or Access prompts the user to save the new module on close.
    Set VBE.ActiveVBProject = CurrentVBProject
    DoCmd.Save acModule, cmp.Name

    MsgBox2 T("Test Helper Installed"), _
        T("The modTestAssert module has been added to your project."), _
        T("Use TestAssert in your test subs to record assertions. " & _
          "Run tests from the VCS ribbon or call VCS.RunTests."), _
        vbInformation

End Sub


'---------------------------------------------------------------------------------------
' Procedure : MigrateDebugAssert
' Author    : Adam Waller
' Date      : 5/7/2026
' Purpose   : Scoped migration tool: replace Debug.Assert with TestAssert in test
'           : modules only. Uses @Folder("Tests") discovery when folder annotations
'           : exist in the project, otherwise falls back to *Test* in the module name.
'           : The module that defines TestAssert itself is skipped (detected by
'           : procedure signature, so a renamed helper is still excluded) -- its
'           : Debug.Assert is the intentional fallback when the add-in is not
'           : driving the run. Shows a preview and requires confirmation.
'           : Returns True when it ran to the end, with nothing to migrate or with the
'           : replacements made. A caller nobody can ask is not migrated, and gets False.
'---------------------------------------------------------------------------------------
'
Public Function MigrateDebugAssert() As Boolean

    Dim proj As VBIDE.VBProject
    Dim cmp As VBIDE.VBComponent
    Dim blnHasFolders As Boolean
    Dim dReplacements As New Dictionary
    Dim lngTotalCount As Long
    Dim blnIsTest As Boolean
    Dim strHeader As String
    Dim strFolder As String
    Dim lngFolderPos As Long
    Dim lngQStart As Long
    Dim lngQEnd As Long
    Dim varParts As Variant
    Dim p As Long
    Dim colLines As Collection
    Dim lngLine As Long
    Dim strLine As String
    Dim strPreview As String
    Dim varModName As Variant
    Dim colModLines As Collection
    Dim lngApplied As Long
    Dim lngIdx As Long
    Dim strOriginal As String
    Dim strNew As String

    If Not DatabaseFileOpen Then
        MsgBox2 T("No Database Open"), _
            T("Please open a database file first."), , vbInformation
        Exit Function
    End If

    Set proj = CurrentVBProject

    ' Check if project uses @Folder annotations
    blnHasFolders = TestRunner.State >= etrsReady
    If Not blnHasFolders Then
        TestRunner.Scan
    End If

    ' Scan for Debug.Assert in qualifying modules
    For Each cmp In proj.VBComponents
        If cmp.Type <> vbext_ct_StdModule Then GoTo NextModule

        blnIsTest = False

        On Error Resume Next
        If cmp.CodeModule.CountOfLines = 0 Then GoTo NextModule
        strHeader = cmp.CodeModule.Lines(1, IIf(cmp.CodeModule.CountOfLines < 30, cmp.CodeModule.CountOfLines, 30))

        ' Check for @Folder("Tests") annotation
        strFolder = vbNullString
        lngFolderPos = InStr(1, UCase$(strHeader), "'@FOLDER(")
        If lngFolderPos > 0 Then
            lngQStart = InStr(lngFolderPos, strHeader, """")
            If lngQStart > 0 Then
                lngQEnd = InStr(lngQStart + 1, strHeader, """")
                If lngQEnd > lngQStart Then
                    strFolder = Mid$(strHeader, lngQStart + 1, lngQEnd - lngQStart - 1)
                End If
            End If
        End If
        On Error GoTo 0

        If Len(strFolder) > 0 Then
            varParts = Split(strFolder, ".")
            For p = LBound(varParts) To UBound(varParts)
                If StrComp(varParts(p), "Tests", vbTextCompare) = 0 Then
                    blnIsTest = True
                    Exit For
                End If
            Next p
        ElseIf InStr(1, cmp.Name, "Test", vbTextCompare) > 0 Then
            blnIsTest = True
        End If

        If Not blnIsTest Then GoTo NextModule

        ' Scan this module for Debug.Assert. If the module defines TestAssert
        ' itself, skip it entirely -- its Debug.Assert is the intentional
        ' fallback for when the add-in is not driving the run. Detected by
        ' procedure signature (not module name) so a renamed helper is still
        ' excluded.
        Set colLines = New Collection
        On Error Resume Next
        For lngLine = 1 To cmp.CodeModule.CountOfLines
            strLine = Trim$(cmp.CodeModule.Lines(lngLine, 1))
            If InStr(1, strLine, "Public Sub TestAssert(", vbTextCompare) > 0 Then
                On Error GoTo 0
                GoTo NextModule
            End If
            If InStr(1, strLine, "Debug.Assert ", vbTextCompare) > 0 Or _
               InStr(1, strLine, "Debug.Assert(", vbTextCompare) > 0 Then
                colLines.Add lngLine
            End If
        Next lngLine
        On Error GoTo 0

        If colLines.Count > 0 Then
            dReplacements.Add cmp.Name, colLines
            lngTotalCount = lngTotalCount + colLines.Count
        End If

NextModule:
    Next cmp

    If lngTotalCount = 0 Then
        MsgBox2 T("No Replacements Found"), _
            T("No Debug.Assert calls were found in test modules."), _
            , vbInformation
        MigrateDebugAssert = True
        Exit Function
    End If

    ' Build preview text
    strPreview = T("{0} occurrence(s) in {1} module(s):", _
        var0:=lngTotalCount, var1:=dReplacements.Count) & vbCrLf & vbCrLf
    For Each varModName In dReplacements.Keys
        Set colModLines = dReplacements(CStr(varModName))
        strPreview = strPreview & CStr(varModName) & " (" & colModLines.Count & " lines)" & vbCrLf
    Next varModName
    strPreview = strPreview & vbCrLf & _
        T("Note: Debug.Assert breaks into the debugger on failure. " & _
          "TestAssert records the failure and continues. " & _
          "This change can be reverted with git.")

    ' Confirm
    If vbYes <> MsgBox2(T("Migrate Debug.Assert to TestAssert"), _
        T("Replace Debug.Assert with TestAssert in the following test modules?"), _
        strPreview, _
        vbYesNo + vbQuestion, , vbNo) Then
        Exit Function
    End If

    ' Apply replacements (bottom to top so line numbers stay valid)
    For Each varModName In dReplacements.Keys
        Set cmp = proj.VBComponents(CStr(varModName))
        Set colModLines = dReplacements(CStr(varModName))
        For lngIdx = colModLines.Count To 1 Step -1
            lngLine = colModLines(lngIdx)
            strOriginal = cmp.CodeModule.Lines(lngLine, 1)
            strNew = Replace(strOriginal, "Debug.Assert ", "TestAssert ", , , vbTextCompare)
            strNew = Replace(strNew, "Debug.Assert(", "TestAssert(", , , vbTextCompare)
            If strNew <> strOriginal Then
                cmp.CodeModule.ReplaceLine lngLine, strNew
                lngApplied = lngApplied + 1
            End If
        Next lngIdx
    Next varModName

    MsgBox2 T("Migration Complete"), _
        T("{0} Debug.Assert call(s) replaced with TestAssert.", var0:=lngApplied), _
        , vbInformation

    MigrateDebugAssert = True

End Function


'---------------------------------------------------------------------------------------
' Procedure : TestAssertModuleExists
' Author    : Adam Waller
' Date      : 5/7/2026
' Purpose   : Check if modTestAssert already exists in CurrentVBProject.
'---------------------------------------------------------------------------------------
'
Private Function TestAssertModuleExists() As Boolean
    Dim cmp As VBIDE.VBComponent
    On Error Resume Next
    Set cmp = CurrentVBProject.VBComponents("modTestAssert")
    TestAssertModuleExists = (Not cmp Is Nothing)
    On Error GoTo 0
End Function


'---------------------------------------------------------------------------------------
' Procedure : TestAssertInUse
' Author    : Adam Waller
' Date      : 5/8/2026
' Purpose   : Returns True if any standard module (other than modTestAssert itself)
'           : contains a "TestAssert " call. Used to decide whether to offer the
'           : Debug.Assert migration prompt -- once the user has adopted TestAssert
'           : in at least one place, we stop asking.
'---------------------------------------------------------------------------------------
'
Private Function TestAssertInUse() As Boolean

    Dim cmp As VBIDE.VBComponent
    Dim strCode As String

    On Error Resume Next
    For Each cmp In CurrentVBProject.VBComponents
        If cmp.Type = vbext_ct_StdModule Then
            If StrComp(cmp.Name, "modTestAssert", vbTextCompare) <> 0 Then
                If cmp.CodeModule.CountOfLines > 0 Then
                    strCode = cmp.CodeModule.Lines(1, cmp.CodeModule.CountOfLines)
                    If InStr(1, strCode, "TestAssert ", vbTextCompare) > 0 Then
                        TestAssertInUse = True
                        Exit Function
                    End If
                End If
            End If
        End If
    Next cmp
    On Error GoTo 0

End Function


'---------------------------------------------------------------------------------------
' Procedure : GoToLink...
' Author    : Adam Waller
' Date      : 3/4/2022
' Purpose   : Wrapper functions to visit online links (called from Ribbon menu)
'---------------------------------------------------------------------------------------
'
Public Sub GoToLinkAdvancedTools()
    ' TODO: Create page describing advanced tools.
    FollowHyperlink "https://github.com/joyfullservice/msaccess-vcs-addin/wiki"
End Sub
Public Sub GoToLinkHome()
    FollowHyperlink "https://github.com/joyfullservice/msaccess-vcs-addin"
End Sub
Public Sub GoToLinkDocumentation()
    FollowHyperlink "https://github.com/joyfullservice/msaccess-vcs-addin/wiki"
End Sub
Public Sub GoToLinkSupport()
    FollowHyperlink "https://github.com/joyfullservice/msaccess-vcs-addin/issues"
End Sub
Public Sub GoToLinkDownload()
    FollowHyperlink "https://github.com/joyfullservice/msaccess-vcs-addin/releases"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : Class_Initialize
' Author    : Adam Waller
' Date      : 3/28/2022
' Purpose   : Save the current state so we can restore it after the current operation.
'---------------------------------------------------------------------------------------
'
Private Sub Class_Initialize()
    ' When the class is initialized, make sure the ribbon is active (if installed).
    ' This way if the COM add-in is not active, it will be automatically activated
    ' when the add-in is opened from the [Database Tools\Add-ins] menu. (See #451)
    If GetInstallSettings.blnUseRibbonAddIn Then modCOMAddIn.VerifyRibbon
End Sub
