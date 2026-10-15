VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsTestPackagedBinaries"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'---------------------------------------------------------------------------------------
' Module    : clsTestPackagedBinaries
' Author    : bclothier
' Date      : 10/1/2026
' Purpose   : The compiled binaries the add-in ships inside itself: the ribbon dll and
'           : the background worker, each in a 32-bit and a 64-bit build. Every name
'           : must follow Office's bitness rather than assume one, every listed build
'           : must exist, and the copy embedded in this database must be the build on
'           : disk -- a stale embedded copy installs old code with nothing to say so.
'           : The worker comes in both bitnesses because one of its jobs uses DAO in
'           : process, and DAO is only installed at Office's bitness.
'---------------------------------------------------------------------------------------
Option Compare Database
Option Explicit
'@Folder("Tests.Install")
'@Tag("unit")

Private m_strTempFolder As String


Private Sub Class_Initialize()
    ' With a trailing separator: ExtractResource appends the file name directly.
    m_strTempFolder = GetTempFolder("vcs_packaged_binaries") & PathSep
End Sub


Private Sub Class_Terminate()
    If Len(m_strTempFolder) > 0 Then
        If FSO.FolderExists(m_strTempFolder) Then FSO.DeleteFolder StripSlash(m_strTempFolder), True
    End If
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestWorkerFileName_FollowsBitness
' Author    : bclothier
' Date      : 10/1/2026
' Purpose   : Each bitness names its own build, and the default is Office's.
'---------------------------------------------------------------------------------------
'
Public Sub TestWorkerFileName_FollowsBitness()
    TestAssert modWorkerBinary.WorkerFileName("32") = "MSAccessVCSWorker_win32.exe", "32-bit name"
    TestAssert modWorkerBinary.WorkerFileName("64") = "MSAccessVCSWorker_win64.exe", "64-bit name"
    TestAssert modWorkerBinary.WorkerFileName = modWorkerBinary.WorkerFileName(GetOfficeBitness), _
        "default is Office's bitness"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestWorkerResourceKey_FollowsBitness
' Author    : bclothier
' Date      : 10/1/2026
' Purpose   : The embedded resources are named like the ribbon dll's ("COM Addin x64").
'---------------------------------------------------------------------------------------
'
Public Sub TestWorkerResourceKey_FollowsBitness()
    TestAssert modWorkerBinary.WorkerResourceKey("32") = "Worker x32", "32-bit key"
    TestAssert modWorkerBinary.WorkerResourceKey("64") = "Worker x64", "64-bit key"
    TestAssert modWorkerBinary.WorkerResourceKey = modWorkerBinary.WorkerResourceKey(GetOfficeBitness), _
        "default is Office's bitness"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestWorkerBinaryPath_MatchesOfficeBitness
' Author    : bclothier
' Date      : 10/1/2026
' Purpose   : The path every job is launched from names the build for this Office. A
'           : 64-bit worker under 32-bit Office runs, but cannot create DAO.
'---------------------------------------------------------------------------------------
'
Public Sub TestWorkerBinaryPath_MatchesOfficeBitness()
    Dim strName As String
    strName = FSO.GetFileName(modRunVbaJobs.WorkerBinaryPath)
    TestAssert Len(modWorkerBinary.WorkerFileName) > 0, "no worker file name"
    TestAssert StrComp(strName, modWorkerBinary.WorkerFileName, vbTextCompare) = 0, _
        "launch path names " & strName
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestBuiltBinaryPath_MatchesOfficeBitness
' Author    : bclothier
' Date      : 10/1/2026
' Purpose   : The builds a test run credits its external results to are this Office's.
'---------------------------------------------------------------------------------------
'
Public Sub TestBuiltBinaryPath_MatchesOfficeBitness()
    Dim strWorker As String
    Dim strLibrary As String
    strWorker = FSO.GetFileName(modTestExternal.BuiltBinaryPath("C:\checkout", "Worker"))
    strLibrary = FSO.GetFileName(modTestExternal.BuiltBinaryPath("C:\checkout", "Library"))
    TestAssert Len(modWorkerBinary.WorkerFileName) > 0, "no worker file name"
    TestAssert StrComp(strWorker, modWorkerBinary.WorkerFileName, vbTextCompare) = 0, _
        "worker build " & strWorker
    TestAssert StrComp(strLibrary, "MSAccessVCSLib_win" & GetOfficeBitness & ".dll", vbTextCompare) = 0, _
        "library build " & strLibrary
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestManifest_ListsBothBuildsOfEachBinary
' Author    : bclothier
' Date      : 10/1/2026
' Purpose   : Both bitnesses of the ribbon dll and the worker are embedded, from the
'           : build folders, so one add-in file installs on either Office.
'---------------------------------------------------------------------------------------
'
Public Sub TestManifest_ListsBothBuildsOfEachBinary()
    Dim dManifest As Dictionary
    Set dManifest = modResource.GetResourceManifest
    AssertManifestEntry dManifest, "COM Addin x32", "\Ribbon\Build\MSAccessVCSLib_win32.dll"
    AssertManifestEntry dManifest, "COM Addin x64", "\Ribbon\Build\MSAccessVCSLib_win64.dll"
    AssertManifestEntry dManifest, "Worker x32", "\Worker\Build\MSAccessVCSWorker_win32.exe"
    AssertManifestEntry dManifest, "Worker x64", "\Worker\Build\MSAccessVCSWorker_win64.exe"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestManifest_EveryListedFileExists
' Author    : bclothier
' Date      : 10/1/2026
' Purpose   : VerifyResource skips a missing file without a word, so a build that was
'           : never produced would ship as whatever was embedded before.
'---------------------------------------------------------------------------------------
'
Public Sub TestManifest_EveryListedFileExists()
    Dim dManifest As Dictionary
    Dim varKey As Variant
    If Not CheckoutIsAvailable Then Exit Sub
    Set dManifest = modResource.GetResourceManifest
    TestAssert dManifest.Count > 0, "the manifest lists no resources"
    For Each varKey In dManifest.Keys
        TestAssert FSO.FileExists(CodeProject.Path & dManifest(varKey)), _
            varKey & " has no file at " & dManifest(varKey)
    Next varKey
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestManifest_EmbeddedCopiesMatchTheBuilds
' Author    : bclothier
' Date      : 10/1/2026
' Purpose   : What this database would install is what is on disk. Building from
'           : source refreshes every listed resource, so a mismatch here means a
'           : binary was rebuilt after this database was.
'---------------------------------------------------------------------------------------
'
Public Sub TestManifest_EmbeddedCopiesMatchTheBuilds()
    Dim dManifest As Dictionary
    Dim varKey As Variant
    If Not CheckoutIsAvailable Then Exit Sub
    Set dManifest = modResource.GetResourceManifest
    TestAssert dManifest.Count > 0, "the manifest lists no resources"
    For Each varKey In dManifest.Keys
        TestAssert modResource.ResourceMatchesFile(CStr(varKey), CodeProject.Path & dManifest(varKey)), _
            varKey & " embedded copy differs from " & dManifest(varKey) & _
            " -- rebuild the add-in from source"
    Next varKey
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestResourceMatchesFile_ReportsStaleAndUnknown
' Author    : bclothier
' Date      : 10/1/2026
' Purpose   : The staleness check can say no: a different file, a key that was never
'           : embedded, and a missing file all fail rather than pass by default. The
'           : last assertion is the positive control, so the check cannot pass by
'           : always saying no.
'---------------------------------------------------------------------------------------
'
Public Sub TestResourceMatchesFile_ReportsStaleAndUnknown()
    Dim strFile As String
    strFile = m_strTempFolder & "not-the-ribbon.xml"
    WriteFile "<customUI/>", strFile
    TestAssert Not modResource.ResourceMatchesFile("Ribbon XML", strFile), _
        "different content reported as matching"
    TestAssert Not modResource.ResourceMatchesFile("No Such Resource", strFile), _
        "a key that was never embedded reported as matching"
    TestAssert Not modResource.ResourceMatchesFile("Ribbon XML", m_strTempFolder & "missing.xml"), _
        "a missing file reported as matching"
    modResource.ExtractResource "Ribbon XML", m_strTempFolder
    TestAssert modResource.ResourceMatchesFile("Ribbon XML", m_strTempFolder & "Ribbon.xml"), _
        "the extracted resource itself reported as not matching"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestInstallWorkerBinary_ExtractsThisBitness
' Author    : bclothier
' Date      : 10/1/2026
' Purpose   : Installing into an empty folder writes the embedded build, byte for byte.
'---------------------------------------------------------------------------------------
'
Public Sub TestInstallWorkerBinary_ExtractsThisBitness()
    Dim strPath As String
    strPath = m_strTempFolder & modWorkerBinary.WorkerFileName
    TestAssert modWorkerBinary.InstallWorkerBinary(m_strTempFolder), "install reported failure"
    TestAssert FSO.FileExists(strPath), "no worker at " & strPath
    TestAssert modResource.ResourceMatchesFile(modWorkerBinary.WorkerResourceKey, strPath), _
        "installed worker differs from the embedded one"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestInstallWorkerBinary_ReplacesADifferentFile
' Author    : bclothier
' Date      : 10/1/2026
' Purpose   : An older worker already installed is replaced, not kept.
'---------------------------------------------------------------------------------------
'
Public Sub TestInstallWorkerBinary_ReplacesADifferentFile()
    Dim strPath As String
    strPath = m_strTempFolder & modWorkerBinary.WorkerFileName
    WriteFile "an older worker", strPath
    TestAssert FSO.FileExists(strPath), "fixture worker not created at " & strPath
    TestAssert modWorkerBinary.InstallWorkerBinary(m_strTempFolder), "install reported failure"
    TestAssert modResource.ResourceMatchesFile(modWorkerBinary.WorkerResourceKey, strPath), _
        "the older file was kept"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestRemoveWorkerBinary_RemovesAndToleratesAbsence
' Author    : bclothier
' Date      : 10/1/2026
' Purpose   : With the background worker turned off its binary is removed, and removing
'           : one that is not there is not an error.
'---------------------------------------------------------------------------------------
'
Public Sub TestRemoveWorkerBinary_RemovesAndToleratesAbsence()
    Dim strPath As String
    strPath = m_strTempFolder & modWorkerBinary.WorkerFileName
    WriteFile "a worker", strPath
    ' Without this the test passes on an empty file name: the "worker" is then the
    ' folder itself, nothing is written, and its absence proves nothing.
    TestAssert FSO.FileExists(strPath), "fixture worker not created at " & strPath
    modWorkerBinary.RemoveWorkerBinary m_strTempFolder
    TestAssert Not FSO.FileExists(strPath), "worker still present"
    modWorkerBinary.RemoveWorkerBinary m_strTempFolder
    TestAssert Not FSO.FileExists(strPath), "second removal changed something"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestChooseWorkerLaunch
' Author    : bclothier
' Date      : 10/3/2026
' Purpose   : A job is run by the worker embedded in the add-in that requests it:
'           : the installed one when it is that same build, otherwise a staged
'           : copy -- the Install button runs new add-in code against whatever worker
'           : is installed, possibly an older one or none. Uninstall always runs
'           : staged, so the installed worker is a file it can delete. With nothing
'           : embedded there is nothing to stage, and the installed one is all there is.
'---------------------------------------------------------------------------------------
'
Public Sub TestChooseWorkerLaunch()
    TestAssert modWorkerBinary.ChooseWorkerLaunch("InstallAddIn", "h1", "h1") = "installed", _
        "same build installed: run it"
    TestAssert modWorkerBinary.ChooseWorkerLaunch("InstallAddIn", "h1", "h2") = "staged", _
        "a different build installed: stage the requester's own"
    TestAssert modWorkerBinary.ChooseWorkerLaunch("InstallAddIn", "", "h2") = "staged", _
        "nothing installed: stage the requester's own"
    TestAssert modWorkerBinary.ChooseWorkerLaunch("Uninstall", "h1", "h1") = "staged", _
        "uninstall stages even when the builds match, so it can delete the installed one"
    TestAssert modWorkerBinary.ChooseWorkerLaunch("InstallAddIn", "h1", "") = "installed", _
        "nothing embedded: the installed worker is all there is"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestStagingFolderFor
' Author    : bclothier
' Date      : 10/3/2026
' Purpose   : Each staged launch gets its own folder under the install folder's
'           : "staging" -- not %TEMP%, which some policies block for executables (#758)
'           : -- so two jobs never share, or delete, each other's worker.
'---------------------------------------------------------------------------------------
'
Public Sub TestStagingFolderFor()
    Dim strFirst As String
    Dim strSecond As String
    strFirst = modWorkerBinary.StagingFolderFor("C:\inst")
    strSecond = modWorkerBinary.StagingFolderFor("C:\inst")
    TestAssert StrComp(Left$(strFirst, Len("C:\inst\staging\")), "C:\inst\staging\", vbTextCompare) = 0, _
        "under the install folder's staging folder: " & strFirst
    TestAssert Len(strFirst) > Len("C:\inst\staging\"), "and named, not the staging root itself"
    TestAssert strFirst <> strSecond, "a fresh folder for each launch"
    TestAssert modWorkerBinary.StagingFolderFor(vbNullString) = vbNullString, _
        "no install folder, no staging folder"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestSweepStagingFolders
' Author    : bclothier
' Date      : 10/3/2026
' Purpose   : Earlier staging folders are removed once their workers have exited, and a
'           : missing staging root is not an error.
'---------------------------------------------------------------------------------------
'
Public Sub TestSweepStagingFolders()
    Dim strRoot As String
    strRoot = m_strTempFolder & "staging" & PathSep
    VerifyPath strRoot & "run-a" & PathSep
    VerifyPath strRoot & "run-b" & PathSep
    WriteFile "a finished worker", strRoot & "run-a" & PathSep & modWorkerBinary.WorkerFileName
    WriteFile "another", strRoot & "run-b" & PathSep & modWorkerBinary.WorkerFileName
    TestAssert FSO.FolderExists(strRoot & "run-a"), "fixture created"

    modWorkerBinary.SweepStagingFolders m_strTempFolder
    TestAssert Not FSO.FolderExists(strRoot & "run-a"), "a finished run's folder is removed"
    TestAssert Not FSO.FolderExists(strRoot & "run-b"), "every finished run's folder is removed"

    FSO.DeleteFolder StripSlash(strRoot), True
    modWorkerBinary.SweepStagingFolders m_strTempFolder
    TestAssert Not FSO.FolderExists(strRoot), "no staging root: nothing to do, and no error"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : AssertManifestEntry
' Author    : bclothier
' Date      : 10/1/2026
' Purpose   : The manifest lists the key, at the given repo-relative path.
'---------------------------------------------------------------------------------------
'
Private Sub AssertManifestEntry(dManifest As Dictionary, strKey As String, strPath As String)
    If dManifest.Exists(strKey) Then
        TestAssert StrComp(dManifest(strKey), strPath, vbTextCompare) = 0, _
            strKey & " is listed at " & dManifest(strKey) & ", expected " & strPath
    Else
        TestAssert False, strKey & " is not in the resource manifest"
    End If
End Sub


'---------------------------------------------------------------------------------------
' Procedure : CheckoutIsAvailable
' Author    : bclothier
' Date      : 10/1/2026
' Purpose   : The build folders exist only in a checkout of the add-in's repository.
'---------------------------------------------------------------------------------------
'
Private Function CheckoutIsAvailable() As Boolean
    CheckoutIsAvailable = modTestExternal.IsAddInCheckout(CodeProject.Path)
    If Not CheckoutIsAvailable Then TestSkip "not running from a checkout: " & CodeProject.Path
End Function
