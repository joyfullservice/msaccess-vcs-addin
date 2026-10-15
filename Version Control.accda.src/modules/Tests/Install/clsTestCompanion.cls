VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsTestCompanion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'---------------------------------------------------------------------------------------
' Module    : clsTestCompanion
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : The scratch companion the add-in ships and installs beside itself: its
'           : identity, its install and removal, and CompanionStatus -- each reason it
'           : can refuse to be used, produced by a fixture with exactly that defect.
'           :
'           : Database fixtures live in the checkout's scratch folder, beside the
'           : database that runs the tests, never in the temp folder: Access does not
'           : trust the temp folder on a default install, and a fixture's verdict must
'           : not depend on that. The one deliberate exception is the untrusted case,
'           : which needs a folder Access does not trust, and is skipped -- not passed
'           : -- when the chosen folder turns out to be trusted on this machine.
'           :
'           : CompanionStatus decides from the file, the folder's trust and the projects
'           : already loaded, so its checks load nothing. The TestLive_ procedures do
'           : load the companion as a library -- that is what they prove -- and each
'           : does it in a disposable Access instance of its own, quit at the end, so
'           : the session running the tests is left as it was.
'---------------------------------------------------------------------------------------
Option Compare Database
Option Explicit
'@Folder("Tests.Install")
'@Tag("unit")

Private m_strFixtures As String
Private m_strUntrusted As String


Private Sub Class_Initialize()
    m_strFixtures = vbNullString
    If modTestExternal.IsAddInCheckout(CodeProject.Path) Then
        m_strFixtures = BuildPath2(modTestExternal.ScratchFolder(CodeProject.Path), "companion-tests")
    End If
End Sub


Private Sub Class_Terminate()
    ' Retried and cleared: the companions loaded from these folders were in an instance
    ' that has only just been ended, and its files can be held for a moment.
    If Len(m_strFixtures) > 0 Then modTestLiveSession.DeleteFolderWhenReleased m_strFixtures
    If Len(m_strUntrusted) > 0 Then modTestLiveSession.DeleteFolderWhenReleased m_strUntrusted
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestIdentity_NamesWithoutSpaces
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : The file and the VBA project carry the agreed names, neither with a space,
'           : and the project name is not the add-in's own.
'---------------------------------------------------------------------------------------
'
Public Sub TestIdentity_NamesWithoutSpaces()
    TestAssert modCompanion.COMPANION_FILE_NAME = "MSAccessVCSScratch.accda", "file name"
    TestAssert modCompanion.COMPANION_PROJECT_NAME = "MSAccessVCSScratch", "project name"
    TestAssert InStr(1, modCompanion.COMPANION_FILE_NAME, " ") = 0, "file name has a space"
    TestAssert StrComp(modCompanion.COMPANION_PROJECT_NAME, "MSAccessVCS", vbTextCompare) <> 0, _
        "the companion must not share the add-in's project name"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestManifest_ListsTheCompanion
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : The companion is embedded from its build, under its resource key, like the
'           : other shipped binaries -- so the manifest tests that cover every entry
'           : (present on disk, embedded copy current) cover it too.
'---------------------------------------------------------------------------------------
'
Public Sub TestManifest_ListsTheCompanion()
    Dim dManifest As Dictionary
    Set dManifest = modResource.GetResourceManifest
    TestAssert dManifest.Exists(modCompanion.COMPANION_RESOURCE_KEY), "not in the resource manifest"
    If dManifest.Exists(modCompanion.COMPANION_RESOURCE_KEY) Then
        TestAssert dManifest(modCompanion.COMPANION_RESOURCE_KEY) = "\Companion\MSAccessVCSScratch.accda", _
            "manifest path: " & dManifest(modCompanion.COMPANION_RESOURCE_KEY)
    End If
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestInstalledCompanionPath_BesideTheAddInAndNeverCompiled
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : Installed in the add-in's own folder -- the trusted location the installer
'           : registers -- and always as the .accda, whatever the add-in's own install
'           : option: the companion's module is rewritten on every call.
'---------------------------------------------------------------------------------------
'
Public Sub TestInstalledCompanionPath_BesideTheAddInAndNeverCompiled()
    Dim strPath As String
    strPath = modCompanion.InstalledCompanionPath
    TestAssert Len(strPath) > 0, "no installed path"
    TestAssert StrComp(FSO.GetFileName(strPath), modCompanion.COMPANION_FILE_NAME, vbTextCompare) = 0, _
        "file name: " & strPath
    TestAssert StrComp(StripSlash(FSO.GetParentFolderName(strPath)), _
        StripSlash(modWorkerBinary.InstalledWorkerFolder), vbTextCompare) = 0, _
        "not beside the add-in: " & strPath
    TestAssert StrComp(FSO.GetExtensionName(strPath), "accda", vbTextCompare) = 0, _
        "must be the uncompiled library: " & strPath
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestInstallCompanion_ExtractsTheEmbeddedBuild
' Author    : bclothier
' Date      : 10/11/2026
'---------------------------------------------------------------------------------------
'
Public Sub TestInstallCompanion_ExtractsTheEmbeddedBuild()
    Dim strFolder As String
    If Not FixtureFolder("install", strFolder) Then Exit Sub
    TestAssert modCompanion.InstallCompanion(strFolder), "install reported failure"
    TestAssert FSO.FileExists(BuildPath2(strFolder, modCompanion.COMPANION_FILE_NAME)), "no companion written"
    TestAssert modResource.ResourceMatchesFile(modCompanion.COMPANION_RESOURCE_KEY, _
        BuildPath2(strFolder, modCompanion.COMPANION_FILE_NAME)), "written file is not the embedded build"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestInstallCompanion_ReplacesADifferentFile
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : An older companion is replaced, as an upgrade must.
'---------------------------------------------------------------------------------------
'
Public Sub TestInstallCompanion_ReplacesADifferentFile()
    Dim strFolder As String
    Dim strPath As String
    If Not FixtureFolder("replace", strFolder) Then Exit Sub
    strPath = BuildPath2(strFolder, modCompanion.COMPANION_FILE_NAME)
    WriteFile "not the companion", strPath
    TestAssert FSO.FileExists(strPath), "fixture not created"
    TestAssert modCompanion.InstallCompanion(strFolder), "install reported failure"
    TestAssert modResource.ResourceMatchesFile(modCompanion.COMPANION_RESOURCE_KEY, strPath), _
        "the different file was not replaced"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestInstallCompanion_LeavesAnIdenticalFileAlone
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : A current companion is not rewritten: Access may hold it loaded.
'---------------------------------------------------------------------------------------
'
Public Sub TestInstallCompanion_LeavesAnIdenticalFileAlone()
    Dim strFolder As String
    Dim strPath As String
    Dim dteBefore As Date
    If Not FixtureFolder("identical", strFolder) Then Exit Sub
    strPath = BuildPath2(strFolder, modCompanion.COMPANION_FILE_NAME)
    TestAssert modCompanion.InstallCompanion(strFolder), "first install reported failure"
    If Not FSO.FileExists(strPath) Then Exit Sub
    dteBefore = FSO.GetFile(strPath).DateLastModified
    Pause 1.1
    TestAssert modCompanion.InstallCompanion(strFolder), "second install reported failure"
    TestAssert FSO.GetFile(strPath).DateLastModified = dteBefore, "an identical companion was rewritten"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestRemoveCompanion_RemovesAndToleratesAbsence
' Author    : bclothier
' Date      : 10/11/2026
'---------------------------------------------------------------------------------------
'
Public Sub TestRemoveCompanion_RemovesAndToleratesAbsence()
    Dim strFolder As String
    Dim strPath As String
    If Not FixtureFolder("remove", strFolder) Then Exit Sub
    strPath = BuildPath2(strFolder, modCompanion.COMPANION_FILE_NAME)
    WriteFile "stand-in", strPath
    modCompanion.RemoveCompanion strFolder
    TestAssert Not FSO.FileExists(strPath), "the companion was not removed"
    modCompanion.RemoveCompanion strFolder
    TestAssert True, "removing an absent companion did not raise"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestStatus_ReadyForTheEmbeddedBuild
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : The build the add-in ships, in a trusted folder, is usable as it stands --
'           : which also proves the build carries no database object.
'---------------------------------------------------------------------------------------
'
Public Sub TestStatus_ReadyForTheEmbeddedBuild()
    Dim strPath As String
    Dim strReason As String
    If Not GoodFixture("ready", strPath) Then Exit Sub
    If Not modInstall.IsFolderTrusted(FSO.GetParentFolderName(strPath)) Then
        TestSkip "the checkout's scratch folder is not a trusted location on this machine"
        Exit Sub
    End If
    TestAssert modCompanion.CompanionStatus(strPath, strReason) = ecsReady, "not ready: " & strReason
    TestAssert Len(strReason) = 0, "a ready companion carries a reason: " & strReason
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestStatus_Missing
' Author    : bclothier
' Date      : 10/11/2026
'---------------------------------------------------------------------------------------
'
Public Sub TestStatus_Missing()
    Dim strFolder As String
    If Not FixtureFolder("missing", strFolder) Then Exit Sub
    AssertStatus BuildPath2(strFolder, modCompanion.COMPANION_FILE_NAME), ecsMissing, "missing"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestStatus_Untrusted
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : Outside every trusted location Access loads the library but will not run
'           : it, and says nothing -- so the add-in must say it, before trying.
'---------------------------------------------------------------------------------------
'
Public Sub TestStatus_Untrusted()
    Dim strGood As String
    Dim strPath As String
    If Not GoodFixture("untrusted-source", strGood) Then Exit Sub
    m_strUntrusted = NewUntrustedFolder
    If modInstall.IsFolderTrusted(m_strUntrusted) Then
        TestSkip "no untrusted folder available: " & m_strUntrusted & " is trusted on this machine"
        Exit Sub
    End If
    VerifyPath m_strUntrusted & PathSep
    strPath = BuildPath2(m_strUntrusted, modCompanion.COMPANION_FILE_NAME)
    FSO.CopyFile strGood, strPath
    AssertStatus strPath, ecsUntrusted, "untrusted"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestStatus_NotEmpty
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : One stray table is enough to refuse it: DoCmd would find that table
'           : instead of a user's table of the same name.
'---------------------------------------------------------------------------------------
'
Public Sub TestStatus_NotEmpty()
    Dim strPath As String
    Dim dbs As DAO.Database
    If Not GoodFixture("not-empty", strPath) Then Exit Sub
    Set dbs = DBEngine.OpenDatabase(strPath)
    dbs.Execute "CREATE TABLE tblStray (ID LONG)", dbFailOnError
    dbs.Close
    Set dbs = Nothing
    AssertStatus strPath, ecsNotEmpty, "not-empty"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestStatus_Compiled
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : A compiled library has no source to rewrite.
'---------------------------------------------------------------------------------------
'
Public Sub TestStatus_Compiled()
    Dim strGood As String
    Dim strPath As String
    If Not GoodFixture("compiled-source", strGood) Then Exit Sub
    strPath = FSO.BuildPath(FSO.GetParentFolderName(strGood), FSO.GetBaseName(strGood) & ".accde")
    FSO.CopyFile strGood, strPath
    AssertStatus strPath, ecsCompiled, "compiled"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestProjectNameConflict_FindsAnotherCopy
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : A loaded project with the companion's name at a different file is a
'           : conflict; the companion itself, in whatever case the VBE reports its path,
'           : is not; nor is any other project.
'---------------------------------------------------------------------------------------
'
Public Sub TestProjectNameConflict_FindsAnotherCopy()
    Dim colLoaded As Collection
    Const PATH_OURS As String = "C:\Install\MSAccessVCSScratch.accda"
    Const PATH_OTHER As String = "C:\Elsewhere\MSAccessVCSScratch.accda"

    Set colLoaded = New Collection
    colLoaded.Add Array("MSAccessVCS", "C:\Install\Version Control.accda")
    colLoaded.Add Array(modCompanion.COMPANION_PROJECT_NAME, UCase$(PATH_OURS))
    TestAssert modCompanion.ProjectNameConflict(colLoaded, PATH_OURS) = vbNullString, _
        "the companion itself, upper-cased by the VBE, was reported as a conflict"

    colLoaded.Add Array(modCompanion.COMPANION_PROJECT_NAME, UCase$(PATH_OTHER))
    TestAssert StrComp(modCompanion.ProjectNameConflict(colLoaded, PATH_OURS), PATH_OTHER, vbTextCompare) = 0, _
        "a second copy elsewhere was not reported"

    Set colLoaded = New Collection
    colLoaded.Add Array("SomethingElse", PATH_OTHER)
    TestAssert modCompanion.ProjectNameConflict(colLoaded, PATH_OURS) = vbNullString, _
        "a different project name was reported"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestLoadedProjects_IncludesThisProject
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : The list the conflict check reads from includes the project running the
'           : tests, by name and file.
'---------------------------------------------------------------------------------------
'
Public Sub TestLoadedProjects_IncludesThisProject()
    Dim colLoaded As Collection
    Dim varItem As Variant
    Dim blnFound As Boolean
    Set colLoaded = modCompanion.LoadedProjects
    TestAssert Not colLoaded Is Nothing, "no list returned"
    If colLoaded Is Nothing Then Exit Sub
    For Each varItem In colLoaded
        If StrComp(varItem(1), CodeProject.FullName, vbTextCompare) = 0 Then blnFound = True
    Next varItem
    TestAssert blnFound, "the running project is not listed: " & CodeProject.FullName
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestErrorPattern_OnePerReason
' Author    : bclothier
' Date      : 10/11/2026
'---------------------------------------------------------------------------------------
'
Public Sub TestErrorPattern_OnePerReason()
    TestAssert modCompanion.CompanionErrorPattern(ecsReady) = vbNullString, "ready"
    TestAssert modCompanion.CompanionErrorPattern(ecsMissing) = "companion_missing", "missing"
    TestAssert modCompanion.CompanionErrorPattern(ecsUntrusted) = "companion_untrusted", "untrusted"
    TestAssert modCompanion.CompanionErrorPattern(ecsNameConflict) = "companion_name_conflict", "name conflict"
    TestAssert modCompanion.CompanionErrorPattern(ecsNotEmpty) = "companion_not_empty", "not empty"
    TestAssert modCompanion.CompanionErrorPattern(ecsCompiled) = "companion_compiled", "compiled"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestLive_TrustedCompanionLoadsAndAnswers
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : LIVE. The embedded build, in a trusted folder, loads as a library when a
'           : procedure in it is called by its path -- no registration, no prompt -- and
'           : answers. Run in a disposable Access instance of its own, so nothing is left
'           : loaded in the session running the tests.
'---------------------------------------------------------------------------------------
'
Public Sub TestLive_TrustedCompanionLoadsAndAnswers()
    Dim strPath As String
    Dim oApp As Object
    Dim varAnswer As Variant
    Dim lngErr As Long
    Dim strErr As String

    If Not GoodFixture("live-trusted", strPath) Then Exit Sub
    If Not modInstall.IsFolderTrusted(FSO.GetParentFolderName(strPath)) Then
        TestSkip "the checkout's scratch folder is not a trusted location on this machine"
        Exit Sub
    End If
    If Not OpenDisposableAccess(FSO.GetParentFolderName(strPath), oApp) Then Exit Sub

    lngErr = TryRun(oApp, RunPath(strPath) & ".VcsScratchPing", varAnswer, strErr)

    TestAssert lngErr = 0, "calling the companion by its path raised " & lngErr & ": " & strErr
    TestAssert CStr(varAnswer) = "pong", "unexpected answer: '" & CStr(varAnswer) & "'"
    TestAssert LoadedInInstance(oApp, strPath), "the companion is not among the instance's loaded projects"
    CloseDisposableAccess oApp
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestLive_UntrustedCompanionLoadsButCannotRun
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : LIVE. Outside every trusted location Access loads the library and then
'           : refuses to run it, raising 40351 with no prompt. CompanionStatus must name
'           : that case before anything is loaded, so a user is told why rather than
'           : shown a bare error number. The disposable instance takes the trust
'           : settings the user has (AutomationSecurity "by UI"); an automation instance
'           : otherwise trusts everything, which would hide this case.
'---------------------------------------------------------------------------------------
'
Public Sub TestLive_UntrustedCompanionLoadsButCannotRun()
    Dim strGood As String
    Dim strPath As String
    Dim oApp As Object
    Dim lngErr As Long
    Dim varAnswer As Variant
    Dim strErr As String

    If Not GoodFixture("live-untrusted-source", strGood) Then Exit Sub
    m_strUntrusted = NewUntrustedFolder
    If modInstall.IsFolderTrusted(m_strUntrusted) Then
        TestSkip "no untrusted folder available: " & m_strUntrusted & " is trusted on this machine"
        Exit Sub
    End If
    VerifyPath m_strUntrusted & PathSep
    strPath = BuildPath2(m_strUntrusted, modCompanion.COMPANION_FILE_NAME)
    FSO.CopyFile strGood, strPath

    TestAssert modCompanion.CompanionStatus(strPath) = ecsUntrusted, "CompanionStatus does not report it untrusted"

    If Not OpenDisposableAccess(FSO.GetParentFolderName(strGood), oApp) Then Exit Sub
    lngErr = TryRun(oApp, RunPath(strPath) & ".VcsScratchPing", varAnswer, strErr)
    TestAssert lngErr = 40351, "expected error 40351 from an untrusted companion, got " & lngErr & ": " & strErr
    CloseDisposableAccess oApp
End Sub


'---------------------------------------------------------------------------------------
' Procedure : OpenDisposableAccess
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : A hidden Access instance of its own, with the user's trust settings and an
'           : empty current database in strFolder, for a test that must load a library.
'---------------------------------------------------------------------------------------
'
Private Function OpenDisposableAccess(ByVal strFolder As String, ByRef oApp As Object) As Boolean
    Dim strError As String
    ' The run's ByUI session (the user's trust settings), with a new database. strFolder is
    ' kept for the callers' shape; the session places the database itself.
    OpenDisposableAccess = modTestLiveSession.AcquireLiveHost("companion-trust", oApp, strError, _
        modTestLiveSession.LIVE_SECURITY_BY_UI)
    TestAssert OpenDisposableAccess, "could not acquire the run's ByUI session: " & strError
End Function


'---------------------------------------------------------------------------------------
' Procedure : CloseDisposableAccess
' Author    : bclothier
' Date      : 10/11/2026
'---------------------------------------------------------------------------------------
'
Private Sub CloseDisposableAccess(ByRef oApp As Object)
    ' Discarded, not handed back: each of these tests loads a companion -- one of them from
    ' an untrusted folder -- and the next must meet an instance with none loaded.
    modTestLiveSession.ReleaseLiveHost oApp, True
End Sub


'---------------------------------------------------------------------------------------
' Procedure : LoadedInInstance
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : True when the instance has loaded a project from strPath. The VBE reports
'           : a library's path upper-cased, so the comparison ignores case.
'---------------------------------------------------------------------------------------
'
Private Function LoadedInInstance(ByVal oApp As Object, ByVal strPath As String) As Boolean
    Dim lngIndex As Long
    Dim strFile As String
    On Error Resume Next
    For lngIndex = 1 To oApp.VBE.VBProjects.Count
        strFile = vbNullString
        strFile = oApp.VBE.VBProjects(lngIndex).FileName
        If StrComp(strFile, strPath, vbTextCompare) = 0 Then LoadedInInstance = True
    Next lngIndex
End Function


'---------------------------------------------------------------------------------------
' Procedure : NewUntrustedFolder
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : A folder name under the user profile, outside the usual trusted locations,
'           : for the untrusted cases. Any folder a previous case left is removed first,
'           : so at most one exists and Class_Terminate removes it.
'---------------------------------------------------------------------------------------
'
Private Function NewUntrustedFolder() As String
    On Error Resume Next
    If Len(m_strUntrusted) > 0 Then
        If FSO.FolderExists(m_strUntrusted) Then FSO.DeleteFolder m_strUntrusted, True
    End If
    On Error GoTo 0
    NewUntrustedFolder = BuildPath2(Environ$("USERPROFILE"), "vcs_companion_untrusted_" & Format$(Now, "yyyymmddhhnnss"))
End Function


'---------------------------------------------------------------------------------------
' Procedure : TryRun
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : Call a procedure in another instance through Application.Run and return the
'           : error number, 0 on success. Kept out of the test procedures themselves so
'           : no test ever turns error trapping off: a failure there would stop an
'           : unattended run on a modal dialog.
'---------------------------------------------------------------------------------------
'
Private Function TryRun(ByVal oApp As Object, ByVal strCall As String, _
    ByRef varAnswer As Variant, ByRef strErr As String) As Long
    On Error Resume Next
    varAnswer = oApp.Run(strCall)
    TryRun = Err.Number
    strErr = Err.Description
    Err.Clear
End Function


'---------------------------------------------------------------------------------------
' Procedure : RunPath
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : The qualifier Application.Run takes to reach a library by its file: the
'           : full path without the extension.
'---------------------------------------------------------------------------------------
'
Private Function RunPath(ByVal strPath As String) As String
    RunPath = FSO.BuildPath(FSO.GetParentFolderName(strPath), FSO.GetBaseName(strPath))
End Function


'---------------------------------------------------------------------------------------
' Procedure : AssertStatus
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : The status is the expected one, and its reason names the file, so a user
'           : reading it knows which copy is meant.
'---------------------------------------------------------------------------------------
'
Private Sub AssertStatus(ByVal strPath As String, ByVal intExpected As eCompanionStatus, ByVal strCase As String)
    Dim intActual As eCompanionStatus
    Dim strReason As String
    intActual = modCompanion.CompanionStatus(strPath, strReason)
    TestAssert intActual = intExpected, strCase & ": expected status " & intExpected & ", got " & intActual
    TestAssert InStr(1, strReason, FSO.GetFileName(strPath), vbTextCompare) > 0, _
        strCase & ": the reason does not name the file: '" & strReason & "'"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : FixtureFolder
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : A fresh, empty folder for one case under the checkout's scratch folder;
'           : False, with the test skipped, when not run from a checkout.
'---------------------------------------------------------------------------------------
'
Private Function FixtureFolder(ByVal strCase As String, ByRef strFolder As String) As Boolean
    If Len(m_strFixtures) = 0 Then
        TestSkip "not running from a checkout of the add-in: no scratch folder for fixtures"
        Exit Function
    End If
    strFolder = BuildPath2(m_strFixtures, strCase)
    If FSO.FolderExists(strFolder) Then FSO.DeleteFolder strFolder, True
    VerifyPath strFolder & PathSep
    FixtureFolder = FSO.FolderExists(strFolder)
    TestAssert FixtureFolder, "fixture folder not created: " & strFolder
End Function


'---------------------------------------------------------------------------------------
' Procedure : GoodFixture
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : A copy of the embedded companion in its own fixture folder.
'---------------------------------------------------------------------------------------
'
Private Function GoodFixture(ByVal strCase As String, ByRef strPath As String) As Boolean
    Dim strFolder As String
    If Not FixtureFolder(strCase, strFolder) Then Exit Function
    strPath = BuildPath2(strFolder, modCompanion.COMPANION_FILE_NAME)
    modResource.ExtractResourceTo modCompanion.COMPANION_RESOURCE_KEY, strPath
    GoodFixture = FSO.FileExists(strPath)
    TestAssert GoodFixture, "the embedded companion could not be extracted (resource '" & _
        modCompanion.COMPANION_RESOURCE_KEY & "')"
End Function
