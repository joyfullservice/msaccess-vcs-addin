Attribute VB_Name = "modWorkerBinary"
'---------------------------------------------------------------------------------------
' Module    : modWorkerBinary
' Author    : bclothier
' Date      : 10/1/2026
' Purpose   : The compiled background worker, which the add-in ships embedded in itself
'           : in two builds and installs beside the add-in file.
'           :
'           : TWO BUILDS, NOT ONE. Most of what the worker does crosses bitness: it
'           : drives Access out of process, and windows through Win32. One job does not:
'           : the database lock check creates DAO in process, and DAO is installed only
'           : at Office's bitness. So the build installed is Office's, as it is for the
'           : ribbon dll.
'           :
'           : A RUNNING WORKER CANNOT BE DELETED, but Windows lets it be renamed. The
'           : rebuild job installs the add-in while its own executable is running, so a
'           : replacement renames the old file aside, and a later install removes it.
'---------------------------------------------------------------------------------------
Option Compare Database
Option Private Module
Option Explicit
'@Folder("Install")

Private Const ModuleName As String = "modWorkerBinary"

' Appended to a worker that was renamed aside because it was running.
Private Const ASIDE_SUFFIX As String = ".old"

' Where staged workers run from, under the install folder.
Private Const STAGING_FOLDER As String = "staging"

' Makes two staging folders created in the same second distinct.
Private m_lngStageSequence As Long


'---------------------------------------------------------------------------------------
' Procedure : WorkerFileName
' Author    : bclothier
' Date      : 10/1/2026
' Purpose   : The worker's file name for a bitness ("32" or "64"), Office's by default.
'---------------------------------------------------------------------------------------
'
Public Function WorkerFileName(Optional ByVal strBitness As String) As String
    WorkerFileName = "MSAccessVCSWorker_win" & ResolveBitness(strBitness) & ".exe"
End Function


'---------------------------------------------------------------------------------------
' Procedure : WorkerResourceKey
' Author    : bclothier
' Date      : 10/1/2026
' Purpose   : The embedded resource holding the worker for a bitness, Office's by
'           : default. Named like the ribbon dll's ("COM Addin x64").
'---------------------------------------------------------------------------------------
'
Public Function WorkerResourceKey(Optional ByVal strBitness As String) As String
    WorkerResourceKey = "Worker x" & ResolveBitness(strBitness)
End Function


'---------------------------------------------------------------------------------------
' Procedure : InstalledWorkerFolder
' Author    : bclothier
' Date      : 10/1/2026
' Purpose   : Where the worker is installed and launched from: beside the add-in.
'---------------------------------------------------------------------------------------
'
Public Function InstalledWorkerFolder() As String
    InstalledWorkerFolder = FSO.GetParentFolderName(modInstall.GetAddInFileName)
End Function


'---------------------------------------------------------------------------------------
' Procedure : VerifyWorkerBinary
' Author    : bclothier
' Date      : 10/1/2026
' Purpose   : Install this Office's worker beside the add-in, or replace it when the
'           : embedded build differs. Called by the installer.
'---------------------------------------------------------------------------------------
'
Public Sub VerifyWorkerBinary()
    If Not InstallWorkerBinary(InstalledWorkerFolder) Then
        Log.Error eelError, T("Unable to install the background worker {0} to {1}", _
            var0:=WorkerFileName, var1:=InstalledWorkerFolder), ModuleName & ".VerifyWorkerBinary"
    End If
End Sub


'---------------------------------------------------------------------------------------
' Procedure : InstallWorkerBinary
' Author    : bclothier
' Date      : 10/1/2026
' Purpose   : Write the embedded worker for a bitness (Office's by default) into a
'           : folder, unless an identical one is already there. Returns True when the
'           : folder ends up holding exactly the embedded build.
'---------------------------------------------------------------------------------------
'
Public Function InstallWorkerBinary(ByVal strFolder As String, _
    Optional ByVal strBitness As String) As Boolean

    Dim strKey As String
    Dim strPath As String
    Dim strHash As String

    strFolder = StripSlash(strFolder) & PathSep
    strKey = WorkerResourceKey(strBitness)
    strPath = strFolder & WorkerFileName(strBitness)

    ' Nothing embedded for this bitness is a failure, not a no-op: the add-in would
    ' go on to launch a worker that is not there.
    strHash = modResource.GetResourceHash(strKey)
    If strHash = vbNullString Then Exit Function

    RemoveAsideCopies strFolder

    If FSO.FileExists(strPath) Then
        ' Already current. Left alone rather than rewritten, since it may be running.
        If GetFileHash(strPath) = strHash Then
            InstallWorkerBinary = True
            Exit Function
        End If
        If Not ClearPath(strPath) Then Exit Function
    End If

    If Not VerifyPath(strFolder) Then Exit Function
    modResource.ExtractResourceTo strKey, strPath
    InstallWorkerBinary = modResource.ResourceMatchesFile(strKey, strPath)

End Function


'---------------------------------------------------------------------------------------
' Procedure : RemoveWorkerBinary
' Author    : bclothier
' Date      : 10/1/2026
' Purpose   : Remove the worker from a folder. Both builds unless one is named: a
'           : machine whose Office changed bitness can hold the other one. Used when
'           : the background worker is turned off, so a disabled feature leaves no
'           : executable behind (#727).
'---------------------------------------------------------------------------------------
'
Public Sub RemoveWorkerBinary(ByVal strFolder As String, Optional ByVal strBitness As String)

    Dim varBitness As Variant

    strFolder = StripSlash(strFolder) & PathSep
    If Len(strBitness) > 0 Then
        ClearPath strFolder & WorkerFileName(strBitness)
    Else
        For Each varBitness In Array("32", "64")
            ClearPath strFolder & WorkerFileName(CStr(varBitness))
        Next varBitness
    End If
    RemoveAsideCopies strFolder

End Sub


'---------------------------------------------------------------------------------------
' Procedure : WorkerLaunchPath
' Author    : bclothier
' Date      : 10/3/2026
' Purpose   : The worker a job is launched from: the one EMBEDDED IN THIS ADD-IN. The
'           : installed copy when it is that same build; otherwise a copy staged for
'           : this launch. The Install button runs new add-in code against whatever
'           : worker is installed -- an older build, or none on a first install -- and a
'           : job's contract must match the code that requested it. Falls back to the
'           : installed path when nothing could be staged.
'---------------------------------------------------------------------------------------
'
Public Function WorkerLaunchPath(strAction As String) As String

    Dim strInstalled As String
    Dim strInstalledHash As String
    Dim strEmbeddedHash As String
    Dim strFolder As String
    Dim strStaged As String

    strInstalled = BuildPath2(InstalledWorkerFolder, WorkerFileName)
    WorkerLaunchPath = strInstalled

    If FSO.FileExists(strInstalled) Then strInstalledHash = GetFileHash(strInstalled)
    strEmbeddedHash = modResource.GetResourceHash(WorkerResourceKey)
    If ChooseWorkerLaunch(strAction, strInstalledHash, strEmbeddedHash) = "installed" Then Exit Function

    ' Uninstall stages in %TEMP%, not the install folder: the staged worker is still
    ' running when the uninstall finishes and cannot delete itself, and a copy left in
    ' %TEMP% is where Windows expects disposable files -- one left in the install
    ' folder would be the very leftover staging exists to remove.
    Dim strBase As String
    If strAction = "Uninstall" Then strBase = TempStagingBase Else strBase = InstalledWorkerFolder
    SweepStagingFolders InstalledWorkerFolder
    SweepStagingFolders TempStagingBase
    strFolder = StagingFolderFor(strBase)
    If Len(strFolder) = 0 Then Exit Function
    If Not VerifyPath(strFolder & PathSep) Then Exit Function

    strStaged = BuildPath2(strFolder, WorkerFileName)
    If DebugMode(True) Then On Error GoTo 0 Else On Error Resume Next
    modResource.ExtractResourceTo WorkerResourceKey, strStaged
    CatchAny eelWarning, T("Unable to stage the background worker at {0}", var0:=strStaged), _
        ModuleName & ".WorkerLaunchPath"
    On Error GoTo 0

    If modResource.ResourceMatchesFile(WorkerResourceKey, strStaged) Then WorkerLaunchPath = strStaged

End Function


'---------------------------------------------------------------------------------------
' Procedure : TempStagingBase
' Author    : bclothier
' Date      : 10/3/2026
' Purpose   : The %TEMP% folder an uninstall's worker is staged under (its own
'           : "staging" subfolder is added by StagingFolderFor).
'---------------------------------------------------------------------------------------
'
Private Function TempStagingBase() As String
    TempStagingBase = StripSlash(Environ$("TEMP")) & PathSep & PROJECT_NAME
End Function


'---------------------------------------------------------------------------------------
' Procedure : ChooseWorkerLaunch
' Author    : bclothier
' Date      : 10/3/2026
' Purpose   : "installed" or "staged". The installed worker when it is this add-in's own
'           : build; staged otherwise. Uninstall ALWAYS stages, so the installed worker
'           : is an ordinary file it can delete. With nothing embedded there is nothing
'           : to stage, and the installed one is all there is.
'---------------------------------------------------------------------------------------
'
Public Function ChooseWorkerLaunch(strAction As String, strInstalledHash As String, _
    strEmbeddedHash As String) As String

    If Len(strEmbeddedHash) = 0 Then
        ChooseWorkerLaunch = "installed"
    ElseIf strAction = "Uninstall" Then
        ChooseWorkerLaunch = "staged"
    ElseIf Len(strInstalledHash) > 0 And strInstalledHash = strEmbeddedHash Then
        ChooseWorkerLaunch = "installed"
    Else
        ChooseWorkerLaunch = "staged"
    End If

End Function


'---------------------------------------------------------------------------------------
' Procedure : StagingFolderFor
' Author    : bclothier
' Date      : 10/3/2026
' Purpose   : A fresh folder for one staged launch, under the install folder's "staging".
'           : Not %TEMP%: policies that block executables there (#758) would block the
'           : staged worker, and the install folder is already where the worker runs.
'           : Unique per call, so two jobs never share -- or delete -- one worker.
'---------------------------------------------------------------------------------------
'
Public Function StagingFolderFor(strInstallFolder As String) As String
    If Len(strInstallFolder) = 0 Then Exit Function
    m_lngStageSequence = m_lngStageSequence + 1
    StagingFolderFor = StripSlash(strInstallFolder) & PathSep & STAGING_FOLDER & PathSep & _
        Format$(Now, "yyyymmdd-hhnnss") & "-" & CStr(GetThisProcessId) & "-" & CStr(m_lngStageSequence)
End Function


'---------------------------------------------------------------------------------------
' Procedure : SweepStagingFolders
' Author    : bclothier
' Date      : 10/3/2026
' Purpose   : Remove staging folders left by earlier launches. A worker still running
'           : holds its folder, so the delete fails and that folder stays for a later
'           : sweep -- which is the intended outcome, not an error.
'---------------------------------------------------------------------------------------
'
Public Sub SweepStagingFolders(strInstallFolder As String)

    Dim strRoot As String
    Dim colFolders As Collection
    Dim oFolder As Scripting.Folder
    Dim varPath As Variant

    If Len(strInstallFolder) = 0 Then Exit Sub
    strRoot = StripSlash(strInstallFolder) & PathSep & STAGING_FOLDER
    If Not FSO.FolderExists(strRoot) Then Exit Sub

    ' Collected first, so the collection is not changed while enumerating it.
    Set colFolders = New Collection
    For Each oFolder In FSO.GetFolder(strRoot).SubFolders
        colFolders.Add oFolder.Path
    Next oFolder

    LogUnhandledErrors
    On Error Resume Next
    For Each varPath In colFolders
        FSO.DeleteFolder CStr(varPath), True
        Err.Clear
    Next varPath
    On Error GoTo 0

End Sub


'---------------------------------------------------------------------------------------
' Procedure : ClearPath
' Author    : bclothier
' Date      : 10/1/2026
' Purpose   : Make the worker's path free: delete the file, or rename it aside when it
'           : is running. Returns True when nothing is left at the path.
'---------------------------------------------------------------------------------------
'
Private Function ClearPath(strPath As String) As Boolean

    Dim strAside As String

    LogUnhandledErrors
    On Error Resume Next
    DeleteFile strPath
    If Err.Number <> 0 Then
        Err.Clear
        strAside = strPath & "." & Format$(Now, "yyyymmddhhnnss") & ASIDE_SUFFIX
        FSO.MoveFile strPath, strAside
        CatchAny eelError, T("Unable to replace the background worker at {0}", var0:=strPath), _
            ModuleName & ".ClearPath"
    End If
    On Error GoTo 0

    ClearPath = Not FSO.FileExists(strPath)

End Function


'---------------------------------------------------------------------------------------
' Procedure : RemoveAsideCopies
' Author    : bclothier
' Date      : 10/1/2026
' Purpose   : Delete workers renamed aside by an earlier replacement. One still running
'           : stays until a later install; that is not an error.
'---------------------------------------------------------------------------------------
'
Private Sub RemoveAsideCopies(strFolder As String)

    Dim colAside As Collection
    Dim oFile As Scripting.File
    Dim varPath As Variant

    If Not FSO.FolderExists(StripSlash(strFolder)) Then Exit Sub

    ' Collected first, so the Files collection is not changed while enumerating it.
    Set colAside = New Collection
    For Each oFile In FSO.GetFolder(StripSlash(strFolder)).Files
        If oFile.Name Like "MSAccessVCSWorker_win*.exe.*" & ASIDE_SUFFIX Then colAside.Add oFile.Path
    Next oFile

    LogUnhandledErrors
    On Error Resume Next
    For Each varPath In colAside
        DeleteFile CStr(varPath)
        Err.Clear
    Next varPath
    On Error GoTo 0

End Sub


'---------------------------------------------------------------------------------------
' Procedure : ResolveBitness
' Author    : bclothier
' Date      : 10/1/2026
' Purpose   : The bitness given, or Office's when none is.
'---------------------------------------------------------------------------------------
'
Private Function ResolveBitness(strBitness As String) As String
    If Len(strBitness) > 0 Then ResolveBitness = strBitness Else ResolveBitness = GetOfficeBitness
End Function
