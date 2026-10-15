Attribute VB_Name = "modTestDisposableAccess"
'---------------------------------------------------------------------------------------
' Module    : modTestDisposableAccess
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : Test plumbing for checks that must run in an Access instance OTHER than the
'           : one running the tests: a hidden instance of their own, with whatever
'           : current database the check needs, quit at the end.
'           :
'           : WHY. The test host is the add-in itself (its development copy is the
'           : current database). Anything a test creates in CurrentVBProject is
'           : therefore created in the add-in -- and creating a module writes the
'           : add-in's file at once, while removing it afterwards never reaches the
'           : file. The module is left half-present in the file, and from then on no
'           : other instance can compile or call the add-in. Checks that need a
'           : project to change, or a different current database, run here instead.
'           :
'           : The add-in's code is reached in that instance through a COPY of this
'           : add-in's file, loaded as a library by its path. The copy, never the file
'           : the tests run from: loading a library can write to its file.
'---------------------------------------------------------------------------------------
Option Compare Database
Option Private Module
Option Explicit
'@Folder("Tests.Infrastructure")

Private Const ModuleName As String = "modTestDisposableAccess"

#If VBA7 Then
    Private Declare PtrSafe Function GetWindowThreadProcessId Lib "user32" (ByVal hwnd As LongPtr, _
        ByRef lpdwProcessId As Long) As Long
#End If

' The name every fresh copy of the add-in is given in its folder.
Private Const ADDIN_COPY_NAME As String = "VcsAddInUnderTest.accda"

' How long an instance may take to go away after Quit before its process is ended.
Private Const QUIT_GRACE_SECONDS As Single = 5

' msoAutomationSecurityLow: code in the libraries the instance loads runs without the
' trust prompts a hidden instance could never answer.
Private Const AUTOMATION_SECURITY_LOW As Long = 1

' The process of each instance opened here, by the instance, so CloseDisposableAccess
' can end it even when the instance no longer answers.
Private m_dPids As Dictionary


'---------------------------------------------------------------------------------------
' Procedure : OpenDisposableAccess
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : A hidden Access instance. With strNewDatabase, a new empty database at
'           : that path (replacing any file there) is its current database. Automation
'           : security defaults to Low, so the add-in copy it loads runs wherever the
'           : checkout is; a check about trust passes the level it needs. False, with
'           : the reason in strError, when it cannot be started.
'---------------------------------------------------------------------------------------
'
Public Function OpenDisposableAccess(ByRef oApp As Object, Optional ByVal strNewDatabase As String, _
    Optional ByRef strError As String, Optional ByVal lngAutomationSecurity As Long = AUTOMATION_SECURITY_LOW) As Boolean

    Dim lngPid As Long
    Dim strStep As String

    strError = vbNullString
    Set oApp = Nothing
    On Error Resume Next

    strStep = "start Access"
    Set oApp = CreateObject("Access.Application")
    If Err.Number <> 0 Or oApp Is Nothing Then GoTo Failed

    ' Record the process first, so whatever fails next can still be cleaned up. Keyed
    ' by text: ObjPtr is a LongLong in 64-bit Office, which a Dictionary refuses as a key.
    strStep = "find its process"
    GetWindowThreadProcessId oApp.hWndAccessApp, lngPid
    If m_dPids Is Nothing Then Set m_dPids = New Dictionary
    If lngPid > 0 Then m_dPids(CStr(ObjPtr(oApp))) = lngPid
    If Err.Number <> 0 Then GoTo Failed

    strStep = "hide it"
    oApp.Visible = False
    If Err.Number <> 0 Then GoTo Failed
    strStep = "set its automation security to " & lngAutomationSecurity
    oApp.AutomationSecurity = lngAutomationSecurity
    If Err.Number <> 0 Then GoTo Failed

    If Len(strNewDatabase) > 0 Then
        strStep = "create " & strNewDatabase
        If FSO.FileExists(strNewDatabase) Then FSO.DeleteFile strNewDatabase, True
        If Err.Number <> 0 Then GoTo Failed
        oApp.NewCurrentDatabase strNewDatabase
        If Err.Number <> 0 Then GoTo Failed
    End If

    OpenDisposableAccess = True
    Exit Function

Failed:
    strError = "could not " & strStep & ": " & Err.Number & " " & Err.Description
    Err.Clear
    If Not oApp Is Nothing Then CloseDisposableAccess oApp

End Function


'---------------------------------------------------------------------------------------
' Procedure : CloseDisposableAccess
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : Quit the instance without saving. If it is still running a few seconds
'           : later -- an instance can outlive Quit -- its process is ended, so nothing
'           : is left holding the fixture files.
'---------------------------------------------------------------------------------------
'
Public Sub CloseDisposableAccess(ByRef oApp As Object)

    Dim lngPid As Long
    Dim sngStart As Single

    If oApp Is Nothing Then Exit Sub
    On Error Resume Next

    If Not m_dPids Is Nothing Then
        If m_dPids.Exists(CStr(ObjPtr(oApp))) Then
            lngPid = m_dPids(CStr(ObjPtr(oApp)))
            m_dPids.Remove CStr(ObjPtr(oApp))
        End If
    End If
    If lngPid = 0 Then GetWindowThreadProcessId oApp.hWndAccessApp, lngPid

    oApp.CloseCurrentDatabase
    oApp.Quit 2     ' acQuitSaveNone
    Set oApp = Nothing
    Err.Clear

    If lngPid = 0 Then Exit Sub
    sngStart = Timer
    Do While modRunVbaJobs.ProcessIsRunning(lngPid)
        If Abs(Timer - sngStart) > QUIT_GRACE_SECONDS Then
            modTestExternal.EndProcess lngPid
            Exit Do
        End If
        Pause 0.2
    Loop
    Err.Clear

End Sub


'---------------------------------------------------------------------------------------
' Procedure : FreshAddInCopy
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : Copy this add-in's file into strFolder and return the copy's path. A new
'           : copy every time: the file on disk can change during a run.
'---------------------------------------------------------------------------------------
'
Public Function FreshAddInCopy(ByVal strFolder As String) As String

    Dim strCopy As String

    strCopy = BuildPath2(strFolder, ADDIN_COPY_NAME)
    VerifyPath StripSlash(strFolder) & PathSep
    If FSO.FileExists(strCopy) Then FSO.DeleteFile strCopy, True
    FSO.CopyFile CodeProject.FullName, strCopy, True
    FreshAddInCopy = strCopy

End Function


'---------------------------------------------------------------------------------------
' Procedure : RunInLibrary
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : Application.Run "<strLibrary without its extension>.<strProcedure>" in the
'           : instance, with one string argument; the value through strResult. Returns
'           : the error number, 0 on success (2517: the library could not be reached).
'---------------------------------------------------------------------------------------
'
Public Function RunInLibrary(ByVal oApp As Object, ByVal strLibrary As String, ByVal strProcedure As String, _
    ByVal strArgument As String, ByRef strResult As String, ByRef strError As String) As Long

    Dim strRunPath As String
    Dim varResult As Variant

    strResult = vbNullString
    strError = vbNullString
    strRunPath = BuildPath2(FSO.GetParentFolderName(strLibrary), FSO.GetBaseName(strLibrary)) & "." & strProcedure

    On Error Resume Next
    varResult = oApp.Run(strRunPath, strArgument)
    RunInLibrary = Err.Number
    If Err.Number <> 0 Then
        strError = Err.Number & " " & Err.Description
    Else
        strResult = CStr(Nz(varResult, vbNullString))
        If Err.Number <> 0 Then strResult = vbNullString
    End If
    Err.Clear

End Function


'---------------------------------------------------------------------------------------
' Procedure : LoadedComponentNames
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : The component names of the project the instance has loaded from strFile,
'           : or Nothing when no such project is loaded.
'---------------------------------------------------------------------------------------
'
Public Function LoadedComponentNames(ByVal oApp As Object, ByVal strFile As String) As Collection

    Dim oProject As Object
    Dim oComponent As Object
    Dim strProjectFile As String
    Dim colNames As Collection
    Dim lngIndex As Long

    On Error Resume Next
    For lngIndex = 1 To oApp.VBE.VBProjects.Count
        strProjectFile = vbNullString
        Set oProject = oApp.VBE.VBProjects.Item(lngIndex)
        ' An unsaved project raises on FileName.
        strProjectFile = oProject.FileName
        Err.Clear
        If StrComp(strProjectFile, strFile, vbTextCompare) = 0 Then
            Set colNames = New Collection
            For Each oComponent In oProject.VBComponents
                colNames.Add oComponent.Name
            Next oComponent
            Exit For
        End If
    Next lngIndex
    Err.Clear

    ' Let go of the instance's objects before the caller closes it.
    Set oComponent = Nothing
    Set oProject = Nothing
    Set LoadedComponentNames = colNames

End Function


'---------------------------------------------------------------------------------------
' Procedure : SourceComponentNames
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : The component names an exported source tree defines: every module and
'           : class under modules\, and Form_<name> / Report_<name> for each form and
'           : report that has code.
'---------------------------------------------------------------------------------------
'
Public Function SourceComponentNames(ByVal strSourceFolder As String) As Collection

    Dim colNames As Collection

    Set colNames = New Collection
    AddCodeFileNames colNames, BuildPath2(strSourceFolder, "modules"), vbNullString, True
    AddCodeFileNames colNames, BuildPath2(strSourceFolder, "forms"), "Form_", False
    AddCodeFileNames colNames, BuildPath2(strSourceFolder, "reports"), "Report_", False
    Set SourceComponentNames = colNames

End Function


'---------------------------------------------------------------------------------------
' Procedure : ExtraComponents
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : The names in colLoaded that colSource does not have, compared without
'           : regard to case. Empty when the project holds only what its source defines.
'---------------------------------------------------------------------------------------
'
Public Function ExtraComponents(ByVal colLoaded As Collection, ByVal colSource As Collection) As Collection

    Dim dSource As Dictionary
    Dim colExtra As Collection
    Dim varName As Variant

    Set colExtra = New Collection
    Set dSource = New Dictionary
    dSource.CompareMode = TextCompare

    If Not colSource Is Nothing Then
        For Each varName In colSource
            dSource(CStr(varName)) = True
        Next varName
    End If
    If Not colLoaded Is Nothing Then
        For Each varName In colLoaded
            If Not dSource.Exists(CStr(varName)) Then colExtra.Add CStr(varName)
        Next varName
    End If

    Set ExtraComponents = colExtra

End Function


'---------------------------------------------------------------------------------------
' Procedure : AddCodeFileNames
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : Add strPrefix & <base name> for each .bas / .cls file in strFolder (and its
'           : subfolders when blnRecurse). A missing folder adds nothing.
'---------------------------------------------------------------------------------------
'
Private Sub AddCodeFileNames(colNames As Collection, ByVal strFolder As String, _
    ByVal strPrefix As String, ByVal blnRecurse As Boolean)

    Dim oFolder As Object
    Dim oFile As Object
    Dim oSubFolder As Object

    If Not FSO.FolderExists(strFolder) Then Exit Sub
    Set oFolder = FSO.GetFolder(strFolder)

    For Each oFile In oFolder.Files
        Select Case LCase$(FSO.GetExtensionName(oFile.Name))
            Case "bas", "cls": colNames.Add strPrefix & FSO.GetBaseName(oFile.Name)
        End Select
    Next oFile

    If blnRecurse Then
        For Each oSubFolder In oFolder.SubFolders
            AddCodeFileNames colNames, oSubFolder.Path, strPrefix, True
        Next oSubFolder
    End If

End Sub
