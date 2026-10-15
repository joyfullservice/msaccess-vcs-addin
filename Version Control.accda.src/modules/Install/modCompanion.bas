Attribute VB_Name = "modCompanion"
'---------------------------------------------------------------------------------------
' Module    : modCompanion
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : The scratch companion: a small library the add-in ships embedded in itself
'           : and installs beside the add-in file, in which agents' VBA is written and
'           : run instead of in the user's database or in the add-in's own project.
'           :
'           : WHY A SEPARATE LIBRARY. Writing a temporary module into the user's
'           : database decompiles it and resets its VBA state on every call; writing
'           : into the add-in's own project cannot work at all when the add-in is
'           : installed compiled, and would expose every public name of the add-in to
'           : the payload. A library holding nothing but the scratch module has
'           : neither problem.
'           :
'           : WHAT MAKES IT SAFE, each checked by CompanionStatus:
'           :   - It holds NO database objects. DoCmd and the Forms collection look in
'           :     the library first when code runs there, so any object it held could
'           :     be found -- and changed for good -- instead of the user's.
'           :   - It is installed in a trusted location. Elsewhere Access still loads
'           :     it, but refuses to run its code, with no prompt to explain why.
'           :   - Its VBA project name is its own. Two loaded projects sharing a name
'           :     make calls by project name ambiguous.
'           :   - It is never compiled, even when the add-in is installed compiled: its
'           :     one module is rewritten on every call.
'---------------------------------------------------------------------------------------
Option Compare Database
Option Private Module
Option Explicit
'@Folder("Install")

Private Const ModuleName As String = "modCompanion"

' The file installed beside the add-in, and the VBA project name inside it.
Public Const COMPANION_FILE_NAME As String = "MSAccessVCSScratch.accda"
Public Const COMPANION_PROJECT_NAME As String = "MSAccessVCSScratch"

' The embedded resource holding the companion (see modResource.GetResourceManifest).
Public Const COMPANION_RESOURCE_KEY As String = "Scratch Companion"

' The only extension the companion may have: the uncompiled library.
Private Const COMPANION_EXTENSION As String = "accda"

' Why the companion cannot be used. The order carries no meaning.
Public Enum eCompanionStatus
    ecsReady = 0
    ecsMissing
    ecsUntrusted
    ecsNameConflict
    ecsNotEmpty
    ecsCompiled
End Enum


'---------------------------------------------------------------------------------------
' Procedure : InstalledCompanionPath
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : The full path of the companion beside the installed add-in. Always the
'           : .accda, whatever extension the add-in itself was installed with.
'---------------------------------------------------------------------------------------
'
Public Function InstalledCompanionPath() As String
    InstalledCompanionPath = BuildPath2(modWorkerBinary.InstalledWorkerFolder, COMPANION_FILE_NAME)
End Function


'---------------------------------------------------------------------------------------
' Procedure : VerifyCompanion
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : Install the companion beside the add-in, or replace it when the embedded
'           : build differs. Called by the installer.
'---------------------------------------------------------------------------------------
'
Public Sub VerifyCompanion()
    If Not InstallCompanion(modWorkerBinary.InstalledWorkerFolder) Then
        Log.Error eelError, T("Unable to install the scratch companion {0} to {1}", _
            var0:=COMPANION_FILE_NAME, var1:=modWorkerBinary.InstalledWorkerFolder), _
            ModuleName & ".VerifyCompanion"
    End If
End Sub


'---------------------------------------------------------------------------------------
' Procedure : InstallCompanion
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : Write the embedded companion into a folder, unless an identical one is
'           : already there. Returns True when the folder ends up holding exactly the
'           : embedded build.
'           :
'           : AN IDENTICAL FILE IS LEFT ALONE, not rewritten: the session installing
'           : the add-in may have the companion loaded, and a loaded library cannot be
'           : replaced. A DIFFERENT file that cannot be replaced for the same reason is
'           : reported as a failure, never skipped silently -- the add-in would go on to
'           : write payloads into an older companion than the one it ships.
'---------------------------------------------------------------------------------------
'
Public Function InstallCompanion(ByVal strFolder As String) As Boolean

    Dim strPath As String
    Dim strHash As String

    strPath = BuildPath2(strFolder, COMPANION_FILE_NAME)

    ' Nothing embedded is a failure, not a no-op: callers rely on the file being there.
    strHash = modResource.GetResourceHash(COMPANION_RESOURCE_KEY)
    If strHash = vbNullString Then Exit Function

    If FSO.FileExists(strPath) Then
        If GetFileHash(strPath) = strHash Then
            InstallCompanion = True
            Exit Function
        End If
        If Not DeleteIfPossible(strPath) Then Exit Function
    End If

    If Not VerifyPath(StripSlash(strFolder) & PathSep) Then Exit Function
    modResource.ExtractResourceTo COMPANION_RESOURCE_KEY, strPath
    InstallCompanion = modResource.ResourceMatchesFile(COMPANION_RESOURCE_KEY, strPath)

End Function


'---------------------------------------------------------------------------------------
' Procedure : RemoveCompanion
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : Remove the companion from a folder. Used on uninstall. A missing file is
'           : not an error; one that cannot be deleted (still loaded by a session) is
'           : left for the user, as the add-in file itself is.
'---------------------------------------------------------------------------------------
'
Public Sub RemoveCompanion(ByVal strFolder As String)
    Dim strPath As String
    strPath = BuildPath2(strFolder, COMPANION_FILE_NAME)
    If FSO.FileExists(strPath) Then DeleteIfPossible strPath
End Sub


'---------------------------------------------------------------------------------------
' Procedure : CompanionStatus
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : Whether the companion at a path (the installed one by default) can be
'           : used, and if not, why -- in words a user can act on, through strReason.
'           : Checked in this order: present, in a trusted location, project name not
'           : taken by another loaded project, no database objects, not compiled.
'           :
'           : Nothing is loaded to decide: a library loaded to be inspected stays
'           : loaded until Access closes, and the inspection itself would be the
'           : collision the name check exists to prevent.
'---------------------------------------------------------------------------------------
'
Public Function CompanionStatus(Optional ByVal strPath As String, _
    Optional ByRef strReason As String) As eCompanionStatus

    Dim strConflict As String
    Dim strObjects As String

    strReason = vbNullString
    If Len(strPath) = 0 Then strPath = InstalledCompanionPath

    If Not FSO.FileExists(strPath) Then
        strReason = T("The scratch companion was not found at {0}. Reinstall the add-in to restore it.", _
            var0:=strPath)
        CompanionStatus = ecsMissing

    ElseIf Not modInstall.IsFolderTrusted(FSO.GetParentFolderName(strPath)) Then
        strReason = T("The scratch companion {0} is not in a trusted location. Access loads it there " & _
            "but will not run it. Reinstall the add-in, or trust its folder.", var0:=strPath)
        CompanionStatus = ecsUntrusted

    Else
        strConflict = ProjectNameConflict(LoadedProjects, strPath)
        If Len(strConflict) > 0 Then
            strReason = T("Another copy of the scratch companion is already loaded from {0}, so {1} " & _
                "cannot be told apart from it. Close Access and open it again.", _
                var0:=strConflict, var1:=strPath)
            CompanionStatus = ecsNameConflict

        Else
            strObjects = DatabaseObjectsIn(strPath)
            If Len(strObjects) > 0 Then
                strReason = T("The scratch companion {0} contains database objects ({1}), which code " & _
                    "running in it could change in place of the user's. Reinstall the add-in to " & _
                    "restore a clean copy.", var0:=strPath, var1:=strObjects)
                CompanionStatus = ecsNotEmpty

            ElseIf StrComp(FSO.GetExtensionName(strPath), COMPANION_EXTENSION, vbTextCompare) <> 0 Then
                strReason = T("The scratch companion {0} is compiled, so code cannot be written into it. " & _
                    "Only the {1} file can be used.", var0:=strPath, var1:=COMPANION_FILE_NAME)
                CompanionStatus = ecsCompiled

            Else
                CompanionStatus = ecsReady
            End If
        End If
    End If

End Function


'---------------------------------------------------------------------------------------
' Procedure : LoadedProjects
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : Every VBA project Access currently has loaded, as Array(Name, FileName). An
'           : entry the VBE cannot name -- a type library some VBE add-ins register --
'           : is left out rather than failing the list.
'---------------------------------------------------------------------------------------
'
Public Function LoadedProjects() As Collection

    Dim colProjects As Collection
    Dim lngIndex As Long
    Dim strName As String
    Dim strFile As String

    Set colProjects = New Collection
    For lngIndex = 1 To VBE.VBProjects.Count
        If ReadProject(lngIndex, strName, strFile) Then colProjects.Add Array(strName, strFile)
    Next lngIndex
    Set LoadedProjects = colProjects

End Function


'---------------------------------------------------------------------------------------
' Procedure : ProjectNameConflict
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : The file of a loaded project that carries the companion's project name but
'           : is NOT the companion at strPath, or an empty string. colLoaded is in the
'           : shape LoadedProjects returns. Files are compared without regard to case:
'           : the VBE reports a library's path upper-cased.
'---------------------------------------------------------------------------------------
'
Public Function ProjectNameConflict(ByVal colLoaded As Collection, ByVal strPath As String) As String
    Dim varItem As Variant
    If colLoaded Is Nothing Then Exit Function
    For Each varItem In colLoaded
        If StrComp(varItem(0), COMPANION_PROJECT_NAME, vbTextCompare) = 0 Then
            If StrComp(varItem(1), strPath, vbTextCompare) <> 0 Then
                ProjectNameConflict = varItem(1)
                Exit Function
            End If
        End If
    Next varItem
End Function


'---------------------------------------------------------------------------------------
' Procedure : CompanionErrorPattern
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : The error_pattern a result carries for a status, so a caller can tell the
'           : reasons apart without parsing text. Empty for ecsReady.
'---------------------------------------------------------------------------------------
'
Public Function CompanionErrorPattern(ByVal intStatus As eCompanionStatus) As String
    Select Case intStatus
        Case ecsMissing:        CompanionErrorPattern = "companion_missing"
        Case ecsUntrusted:      CompanionErrorPattern = "companion_untrusted"
        Case ecsNameConflict:   CompanionErrorPattern = "companion_name_conflict"
        Case ecsNotEmpty:       CompanionErrorPattern = "companion_not_empty"
        Case ecsCompiled:       CompanionErrorPattern = "companion_compiled"
        Case Else:              CompanionErrorPattern = vbNullString
    End Select
End Function


'---------------------------------------------------------------------------------------
' Procedure : DatabaseObjectsIn
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : The names of the database objects a file holds -- tables, linked tables,
'           : queries, forms, reports, macros -- comma-separated, or an empty string.
'           : Read through DAO's collections, without loading the file as a library --
'           : not from MSysObjects, which a database opened this way may refuse to let
'           : us read. System tables and temporary queries do not count; modules do not
'           : either, since the companion's one module is the point of it. A file that
'           : cannot be read is reported as holding something: the check fails closed.
'---------------------------------------------------------------------------------------
'
Private Function DatabaseObjectsIn(ByVal strPath As String) As String

    Dim dbs As DAO.Database
    Dim tdf As DAO.TableDef
    Dim qdf As DAO.QueryDef
    Dim doc As DAO.Document
    Dim varContainer As Variant

    LogUnhandledErrors
    On Error GoTo Unreadable

    With New clsConcat
        .AppendOnAdd = ", "
        Set dbs = DBEngine.OpenDatabase(strPath, False, True)
        For Each tdf In dbs.TableDefs
            If Left$(tdf.Name, 4) <> "MSys" And Left$(tdf.Name, 1) <> "~" Then .Add tdf.Name
        Next tdf
        For Each qdf In dbs.QueryDefs
            If Left$(qdf.Name, 1) <> "~" Then .Add qdf.Name
        Next qdf
        ' Macros are kept in the "Scripts" container.
        For Each varContainer In Array("Forms", "Reports", "Scripts")
            For Each doc In dbs.Containers(varContainer).Documents
                .Add doc.Name
            Next doc
        Next varContainer
        dbs.Close
        ' Add appends the separator after every name; drop the last one.
        If .Length > 0 Then .Remove Len(.AppendOnAdd)
        DatabaseObjectsIn = .GetStr
    End With
    Exit Function

Unreadable:
    DatabaseObjectsIn = T("its object list could not be read: {0}", var0:=Err.Description)
    Err.Clear
    On Error Resume Next
    If Not dbs Is Nothing Then dbs.Close

End Function


'---------------------------------------------------------------------------------------
' Procedure : ReadProject
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : The name and file of the VBE's project at an index. False for an entry
'           : that is not a VBA project and raises when asked for its file.
'---------------------------------------------------------------------------------------
'
Private Function ReadProject(ByVal lngIndex As Long, ByRef strName As String, _
    ByRef strFile As String) As Boolean
    On Error GoTo NotAProject
    strName = VBE.VBProjects(lngIndex).Name
    strFile = VBE.VBProjects(lngIndex).FileName
    ReadProject = True
    Exit Function
NotAProject:
    Err.Clear
End Function


'---------------------------------------------------------------------------------------
' Procedure : DeleteIfPossible
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : Delete a file and say whether it is gone. A loaded library cannot be
'           : deleted; that is reported, not raised.
'---------------------------------------------------------------------------------------
'
Private Function DeleteIfPossible(ByVal strPath As String) As Boolean
    On Error Resume Next
    FSO.DeleteFile strPath, True
    Err.Clear
    DeleteIfPossible = Not FSO.FileExists(strPath)
End Function
