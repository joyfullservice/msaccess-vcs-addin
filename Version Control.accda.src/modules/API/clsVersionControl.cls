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
            MsgBox2 T("No Database Open"), T("Please open a database file before configuring VCS options."), , vbInformation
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
        MsgBox2 T("Please Select an Object First"), _
            T("Select a single object in the Navigation Pane to export (this item must have the keyboard focus)."), _
            T("If you are using a non-English version of Access and it is still not working, please open an issue on GitHub to add support for your language."), vbInformation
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
                    MsgBox2 T("Source files not found"), T("Required source files were not found in this folder."), _
                        T("You selected: {0}", var0:=.SelectedItems(1)), vbExclamation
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
        MsgBox2 T("Please Select an Object First"), _
            T("Select a single object in the Navigation Pane to reload from source (this item must have the keyboard focus)."), _
            T("If you are using a non-English version of Access and it is still not working, please open an issue on GitHub to add support for your language."), vbInformation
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
            MsgBox2 T("No Repository Tool Selected"), _
                T("Please choose a program to launch in the add-in Options"), _
                T("GitHub Desktop is a great choice for most users"), vbInformation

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
                MsgBox2 T("SourceTree Not Found"), T("Path to SourceTree.exe could not be found in the Windows Registry"), , vbExclamation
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
        MsgBox2 T("Log File Not Found"), T("Could not find any log files matching:"), strPath, vbExclamation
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

    ' Of everything the helper script does, this is the one job with no in-process
    ' equivalent: the add-in cannot rebuild and reinstall itself while it is loaded, which
    ' is why the work is handed to a process that outlives this one. Checked before the
    ' source folder is resolved, so the user is not asked to pick a folder for an
    ' operation that cannot run. (#727)
    If Not modInstall.UseWorkerScript Then
        If Not blnUnattended Then
            MsgBox2 T("Helper Script Required"), _
                T("Rebuilding the add-in requires the helper script, which is currently " & _
                "disabled."), _
                T("Use Build From Source to build the add-in, then open the resulting file " & _
                "to install it."), vbExclamation
        End If
        dResult.Add "success", False
        dResult.Add "status", "refused"
        dResult.Add "error", T("Helper script is disabled.")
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
        dResult.Add "error", T("The source folder was not found: {0}", var0:=strPath)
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
        dResult.Add "error", T("The source folder does not contain the expected VCS source files: {0}", var0:=strPath)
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
            dResult.Add "error", T("Could not enumerate Access processes. {0}", var0:=strDetail)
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
        dResult.Add "error", T("The add-in folder is not a trusted location: ", var0:=strRepoFolder)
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

    ' Launch the worker to handle the build and install disconnected
    Worker.Run_BuildAndInstall strPath, blnUnattended, strStatusFile, _
        strPhaseStarted, MCP.CallbackUrl, MCP.OperationId

    ' Shell() reports that a process was created, not that the script lived long enough
    ' to do anything, and a worker that dies on startup leaves the status file reading
    ' "launched" forever -- indistinguishable from a rebuild still in progress. The
    ' worker writes "building" as its first act, so waiting for the status to move is
    ' the only confirmation available that the handoff took.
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

    ' The worker is alive and is now waiting for this instance to release the files it
    ' holds. Closing ourselves is what makes a rebuild possible when the current
    ' database is the add-in itself: a file moniker will not bind to an add-in, so the
    ' worker cannot attach to us and cannot quit us. Armed only after the handoff is
    ' confirmed, so a launch that failed never closes the caller's Access. The delay
    ' leaves room for the result below to reach an MCP client over COM.
    SetTimer "QuitForRebuild", sngSeconds:=QUIT_FOR_REBUILD_SECONDS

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
    Dim blnBegun As Boolean
    Dim strError As String
    Dim strSourceFile As String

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
' Procedure : RunVBA
' Author    : Adam Waller
' Date      : 4/14/2026
' Purpose   : Execute agent-generated VBA code in a temporary module.
'           : Creates a temp module, wraps code in a function with error handling,
'           : compiles to validate, executes, captures result, cleans up.
'           : Returns JSON: {"success":true/false, "result":"...", "error":"...",
'           :   "compileError":"..."}
'           : Gated by McpAllowRunVBA option.
'           : Suppresses BreakOnError Stop/debug breaks for the call so MCP and
'           : automation never block waiting for a human (errors are logged instead).
'---------------------------------------------------------------------------------------
'
Public Function RunVBA(ByVal strCode As String) As String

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
    ' Unique per call: a clock-based name collides when two calls land in one tick.
    strModuleName = MCP_TEMP_MODULE_PREFIX & UniqueHashSuffix(MCP_TEMP_MODULE_PREFIX)

    ' Check permission
    If Not Options.McpAllowRunVBA Then
        dResult.Add "success", False
        dResult.Add "error", T("RunVBA is disabled. Enable McpAllowRunVBA in VCS Options > MCP to allow agent-generated code execution.")
        RunVBA = ConvertToJson(dResult)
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
    If lngErrNum <> 0 Then
        strErrDesc = Application.Run(strProjPrefix & "MCP_GetErrDesc")
        lngErrLine = Application.Run(strProjPrefix & "MCP_GetErrLine")
        dResult.Add "success", False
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
    RunVBA = ConvertToJson(dResult)
    RestoreErrorBreaks
    Exit Function

ErrHandler:
    Set dResult = New Dictionary
    dResult.Add "success", False
    dResult.Add "error", Err.Description
    dResult.Add "errorNumber", CLng(Err.Number)
    GoTo CleanUp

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
' Procedure : AddVbaLineNumbers
' Author    : Adam Waller
' Date      : 4/20/2026
' Purpose   : Prepend sequential 1-based line numbers to each executable VBA
'           : statement in strCode so Err.Erl can identify the failing line
'           : when the code is executed inside the RunVBA wrapper.
'           : The number written on each line equals the 1-based ordinal of
'           : that line within strCode (the counter advances on every input
'           : line, blanks/comments/continuations included), so an Erl value
'           : of N maps directly to "line N of the original submission".
'           : Lines that cannot legally carry a line number are passed
'           : through untouched:
'           :   - blank lines
'           :   - pure-comment lines (first non-whitespace char is ')
'           :   - continuations of the prior physical line (previous line
'           :     ended with " _" or vbTab & "_")
'           :   - lines whose first non-whitespace char is already a digit
'           :     (caller already supplied a number; theirs wins)
'           : Input is split on vbLf (handles both LF and CRLF input);
'           : output uses vbCrLf and prefixes each line with strIndent so the
'           : result can be embedded directly inside an indented wrapper.
'---------------------------------------------------------------------------------------
'
Private Function AddVbaLineNumbers(ByVal strCode As String, Optional ByVal strIndent As String = "    ") As String

    Dim aLines() As String
    Dim lngIdx As Long
    Dim strLine As String
    Dim strTrimmed As String
    Dim strFirstChar As String
    Dim strCharBefore As String
    Dim blnPrevContinuation As Boolean
    Dim blnEndsWithContinuation As Boolean
    Dim strResult As String

    aLines = Split(strCode, vbLf)

    For lngIdx = LBound(aLines) To UBound(aLines)
        ' Strip a trailing CR if present so we cleanly handle CRLF input.
        strLine = aLines(lngIdx)
        If Len(strLine) > 0 Then
            If Right$(strLine, 1) = vbCr Then strLine = Left$(strLine, Len(strLine) - 1)
        End If
        strTrimmed = Trim$(strLine)

        ' Decide whether this physical line can carry a line number.
        If Len(strTrimmed) > 0 And Not blnPrevContinuation Then
            strFirstChar = Left$(strTrimmed, 1)
            If strFirstChar <> "'" And Not (strFirstChar Like "[0-9]") Then
                ' Inject the 1-based ordinal between the leading whitespace
                ' (added below via strIndent) and the trimmed code body.
                strLine = (lngIdx + 1) & " " & LTrim$(strLine)
            End If
        End If

        ' Determine whether THIS (trimmed) line ends with a continuation
        ' marker so the NEXT physical line is treated as a continuation.
        ' VBA's continuation marker is " _" (or tab + "_") at end of line;
        ' a bare trailing "_" without preceding whitespace is just an
        ' identifier character, not a line continuation.
        blnEndsWithContinuation = False
        If Len(strTrimmed) >= 2 Then
            If Right$(strTrimmed, 1) = "_" Then
                strCharBefore = Mid$(strTrimmed, Len(strTrimmed) - 1, 1)
                If strCharBefore = " " Or strCharBefore = vbTab Then
                    blnEndsWithContinuation = True
                End If
            End If
        End If
        blnPrevContinuation = blnEndsWithContinuation

        If lngIdx > LBound(aLines) Then strResult = strResult & vbCrLf
        strResult = strResult & strIndent & strLine
    Next lngIdx

    AddVbaLineNumbers = strResult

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
' Procedure : HandleTestSkip
' Author    : bclothier
' Date      : 9/30/2026
' Purpose   : Skip dispatcher called from modTestAssert.TestSkip via Application.Run.
'           : Returns False when no run is active.
'---------------------------------------------------------------------------------------
'
Public Function HandleTestSkip(ByVal strReason As String) As Boolean
    If TestRunner.State <> etrsRunning Then Exit Function
    HandleTestSkip = True
    TestRunner.RecordSkip strReason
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
        If colKeys.Count = 0 Then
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
    blnAllPassed = (Not blnCanceled) And (lngFailed = 0 And lngErrored = 0 And lngPassed > 0)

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
        .Add "'           : reports it as SKIPPED with the reason; a skip does not fail the run."
        .Add "'           : Exit the test straight after calling it."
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
        strPreview = strPreview & T("{0} ({1} lines)", var0:=CStr(varModName), var1:=CStr(colModLines.Count)) & vbCrLf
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
