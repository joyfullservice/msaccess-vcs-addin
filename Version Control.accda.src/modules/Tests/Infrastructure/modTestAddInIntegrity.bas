Attribute VB_Name = "modTestAddInIntegrity"
'---------------------------------------------------------------------------------------
' Module    : modTestAddInIntegrity
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : The add-in's FILE holds exactly the VBA components its source defines.
'           :
'           : A test that creates a module in the project it runs in -- the add-in,
'           : in the test host -- writes it into the add-in's file at once, and its
'           : removal afterwards never reaches the file. The session that ran the test
'           : still looks clean; the file is left with a component it cannot load,
'           : after which no other instance can compile or call the add-in. So the
'           : check reads the FILE, through a fresh copy loaded in a disposable Access
'           : instance -- the running project would show nothing wrong.
'           :
'           : The damage stays in the file until it is rebuilt, so wherever this runs
'           : in the order, it catches what earlier tests in the run, or earlier runs,
'           : left behind.
'---------------------------------------------------------------------------------------
Option Compare Database
Option Explicit
Option Private Module
'@Folder("Tests.Infrastructure")
'@Tag("unit")


'---------------------------------------------------------------------------------------
' Procedure : TestExtraComponents_NoneWhenTheProjectMatchesItsSource
' Author    : bclothier
' Date      : 10/11/2026
'---------------------------------------------------------------------------------------
'
Public Sub TestExtraComponents_NoneWhenTheProjectMatchesItsSource()
    Dim colExtra As Collection
    Set colExtra = modTestDisposableAccess.ExtraComponents(Names("modA", "clsB", "Form_frmC"), _
        Names("Form_frmC", "modA", "clsB"))
    TestAssert Not colExtra Is Nothing, "no collection returned"
    If colExtra Is Nothing Then Exit Sub
    TestAssert colExtra.Count = 0, "reported extras for a matching project: " & Joined(colExtra)
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestExtraComponents_NamesTheComponentTheSourceLacks
' Author    : bclothier
' Date      : 10/11/2026
'---------------------------------------------------------------------------------------
'
Public Sub TestExtraComponents_NamesTheComponentTheSourceLacks()
    Dim colExtra As Collection
    Set colExtra = modTestDisposableAccess.ExtraComponents(Names("modA", "vcs_test_import_beta", "clsB"), _
        Names("modA", "clsB"))
    TestAssert Not colExtra Is Nothing, "no collection returned"
    If colExtra Is Nothing Then Exit Sub
    TestAssert colExtra.Count = 1, "expected one extra, got " & colExtra.Count & ": " & Joined(colExtra)
    If colExtra.Count = 1 Then TestAssert colExtra(1) = "vcs_test_import_beta", "the extra: " & colExtra(1)
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestExtraComponents_IgnoresCase
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : VBA names are not case-sensitive, and the VBE rewrites a name's case
'           : project-wide; a difference in case alone is not an extra component.
'---------------------------------------------------------------------------------------
'
Public Sub TestExtraComponents_IgnoresCase()
    Dim colExtra As Collection
    Set colExtra = modTestDisposableAccess.ExtraComponents(Names("MODA"), Names("modA"))
    TestAssert Not colExtra Is Nothing, "no collection returned"
    If colExtra Is Nothing Then Exit Sub
    TestAssert colExtra.Count = 0, "a difference in case was reported: " & Joined(colExtra)
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestSourceComponentNames_MatchTheRunningProject
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : Read from this checkout's source tree, the names are exactly the running
'           : project's components -- whose in-memory project is clean even when its
'           : file is not, so it is the right yardstick for the reader.
'---------------------------------------------------------------------------------------
'
Public Sub TestSourceComponentNames_MatchTheRunningProject()
    Dim colSource As Collection
    Dim colRunning As Collection
    Dim strSource As String
    If Not modTestExternal.IsAddInCheckout(CodeProject.Path) Then
        TestSkip "not running from a checkout of the add-in: no source tree to read"
        Exit Sub
    End If
    strSource = BuildPath2(CodeProject.Path, "Version Control.accda.src")
    Set colSource = modTestDisposableAccess.SourceComponentNames(strSource)
    Set colRunning = RunningComponentNames
    TestAssert Not colSource Is Nothing, "no names read from " & strSource
    If colSource Is Nothing Then Exit Sub
    TestAssert colSource.Count = colRunning.Count, "source defines " & colSource.Count & _
        " components, the running project has " & colRunning.Count
    TestAssert modTestDisposableAccess.ExtraComponents(colRunning, colSource).Count = 0, _
        "running components the source does not define: " & Joined(modTestDisposableAccess.ExtraComponents(colRunning, colSource))
    TestAssert modTestDisposableAccess.ExtraComponents(colSource, colRunning).Count = 0, _
        "source components the running project lacks: " & Joined(modTestDisposableAccess.ExtraComponents(colSource, colRunning))
End Sub


'---------------------------------------------------------------------------------------
' Procedure : TestScratchModuleNoLongerShipsInTheAddIn
' Author    : bclothier
' Date      : 10/12/2026
' Purpose   : Agents' VBA runs in the scratch companion; the add-in's own project no
'           : longer carries a scratch module, and nothing in its source still names
'           : the old payload procedure.
'---------------------------------------------------------------------------------------
'
Public Sub TestScratchModuleNoLongerShipsInTheAddIn()
    Dim strSource As String
    Dim varName As Variant
    Dim strFile As String
    Dim strName As String
    strSource = BuildPath2(CodeProject.Path, "Version Control.accda.src")
    If Not FSO.FolderExists(strSource) Then
        TestSkip "no source tree beside the add-in"
        Exit Sub
    End If
    For Each varName In modTestDisposableAccess.SourceComponentNames(strSource)
        TestAssert StrComp(varName, "modVcsScratch", vbTextCompare) <> 0, "the add-in's source still has modVcsScratch"
    Next varName
    ' Built from parts so this file, which searches for the name, does not contain it.
    strName = "VcsScratch" & "Payload"
    strFile = SourceFileNaming(BuildPath2(strSource, "modules"), strName)
    TestAssert Len(strFile) = 0, "the add-in's source still names " & strName & ": " & strFile
End Sub


' The first .bas or .cls under strFolder (recursively) whose text contains strText.
Private Function SourceFileNaming(ByVal strFolder As String, ByVal strText As String) As String
    Dim oFolder As Object
    Dim oFile As Object
    Dim oSub As Object
    Set oFolder = FSO.GetFolder(strFolder)
    For Each oFile In oFolder.Files
        Select Case LCase$(FSO.GetExtensionName(oFile.Name))
            Case "bas", "cls"
                If InStr(1, ReadFile(oFile.Path), strText, vbTextCompare) > 0 Then
                    SourceFileNaming = oFile.Path
                    Exit Function
                End If
        End Select
    Next oFile
    For Each oSub In oFolder.SubFolders
        SourceFileNaming = SourceFileNaming(oSub.Path, strText)
        If Len(SourceFileNaming) > 0 Then Exit Function
    Next oSub
End Function


'---------------------------------------------------------------------------------------
' Procedure : TestAddInFileHoldsOnlySourceComponents
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : LIVE. A fresh copy of the add-in's file, loaded in a disposable instance,
'           : holds no component its source does not define, and can be called there.
'---------------------------------------------------------------------------------------
'
Public Sub TestAddInFileHoldsOnlySourceComponents()
    Dim strFolder As String
    Dim strCopy As String
    Dim strResult As String
    Dim strError As String
    Dim lngErr As Long
    Dim oApp As Object
    Dim colLoaded As Collection
    Dim colExtra As Collection

    If Not modTestExternal.IsAddInCheckout(CodeProject.Path) Then
        TestSkip "not running from a checkout of the add-in: no source tree to compare with"
        Exit Sub
    End If
    strFolder = BuildPath2(modTestExternal.ScratchFolder(CodeProject.Path), "integrity")
    If FSO.FolderExists(strFolder) Then FSO.DeleteFolder strFolder, True
    VerifyPath strFolder & PathSep

    ' The run's shared instance; the copy below is this test's own, taken now, at its own
    ' path -- copies of the add-in coexist in one instance, each reached by its file.
    If Not modTestLiveSession.AcquireLiveHost("integrity", oApp, strError) Then
        TestAssert False, "could not acquire the run's live session: " & strError
        Exit Sub
    End If
    strCopy = modTestDisposableAccess.FreshAddInCopy(strFolder)
    ' A failed call still loads the library, so its components can be read either way.
    lngErr = modTestDisposableAccess.RunInLibrary(oApp, strCopy, "HandleTestAssertion", "True", strResult, strError)
    Set colLoaded = modTestDisposableAccess.LoadedComponentNames(oApp, strCopy)
    modTestLiveSession.ReleaseLiveHost oApp

    TestAssert Not colLoaded Is Nothing, "the copy of the add-in was not loaded in the disposable instance"
    If colLoaded Is Nothing Then Exit Sub
    Set colExtra = modTestDisposableAccess.ExtraComponents(colLoaded, _
        modTestDisposableAccess.SourceComponentNames(BuildPath2(CodeProject.Path, "Version Control.accda.src")))
    TestAssert colExtra.Count = 0, "the add-in's file holds components its source does not define -- " & _
        "left by a test that created them in the add-in (rebuild to clear them): " & Joined(colExtra)
    TestAssert lngErr = 0, "the add-in's file cannot be called from another instance: " & lngErr & " " & strError
End Sub


Private Function RunningComponentNames() As Collection
    Dim lngIndex As Long
    Dim objComponent As Object
    Set RunningComponentNames = New Collection
    For lngIndex = 1 To VBE.VBProjects.Count
        If StrComp(ProjectFile(lngIndex), CodeProject.FullName, vbTextCompare) = 0 Then
            For Each objComponent In VBE.VBProjects(lngIndex).VBComponents
                RunningComponentNames.Add objComponent.Name
            Next objComponent
            Exit Function
        End If
    Next lngIndex
End Function


Private Function ProjectFile(ByVal lngIndex As Long) As String
    On Error Resume Next
    ProjectFile = VBE.VBProjects(lngIndex).FileName
    Err.Clear
End Function


Private Function Names(ParamArray varNames() As Variant) As Collection
    Dim varName As Variant
    Set Names = New Collection
    For Each varName In varNames
        Names.Add CStr(varName)
    Next varName
End Function


Private Function Joined(ByVal colNames As Collection) As String
    Dim varName As Variant
    If colNames Is Nothing Then Exit Function
    For Each varName In colNames
        If Len(Joined) > 0 Then Joined = Joined & ", "
        Joined = Joined & varName
    Next varName
End Function
