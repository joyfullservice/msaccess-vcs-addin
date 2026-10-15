Attribute VB_Name = "modResource"
'---------------------------------------------------------------------------------------
' Module    : modResource
' Author    : Adam Waller
' Date      : 2/28/2022
' Purpose   : Manage the resource files (such as ribbon XML and COM add-in files) used
'           : when installing/updating the add-in.
'---------------------------------------------------------------------------------------
Option Compare Database
Option Private Module
Option Explicit
'@Folder("Install")

Private Const ModuleName As String = "modResource"

' Reference documents extracted alongside AGENTS.md. The resource key is prefixed so
' it cannot collide with any other resource sharing the same file name.
Private Const AGENT_DOCS_FOLDER As String = "vcs-agent-docs"
Private Const AGENT_DOC_PREFIX As String = "Agent Doc "
Private Const RESOURCE_UPDATES_LOG As String = "ResourceUpdates.log"

' Access refuses an executable's file type in an attachment field, both loading it in
' and saving it out (HRESULT &H800C000E). Such a file is embedded and extracted under
' this added suffix, and renamed to its real name once written.
Private Const STAGED_SUFFIX As String = ".bin"


'---------------------------------------------------------------------------------------
' Procedure : LoadResources
' Author    : Adam Waller
' Date      : 2/28/2022
' Purpose   : Verify resource files in tblResources. (Run after building from source
'           : or launching installer on a development computer.)
'---------------------------------------------------------------------------------------
'
Public Sub VerifyResources()

    Dim dManifest As Dictionary
    Dim varKey As Variant

    Set dManifest = GetResourceManifest
    For Each varKey In dManifest.Keys
        VerifyResource CStr(varKey), CStr(dManifest(varKey))
    Next varKey

End Sub


'---------------------------------------------------------------------------------------
' Procedure : GetResourceManifest
' Author    : bclothier
' Date      : 10/1/2026
' Purpose   : Every embedded resource: key -> source file, relative to the repository
'           : root. The one list that VerifyResources embeds from, so what ships and
'           : what the tests check cannot drift apart.
'---------------------------------------------------------------------------------------
'
Public Function GetResourceManifest() As Dictionary

    Dim varFile As Variant
    Dim varBitness As Variant

    Set GetResourceManifest = New Dictionary
    With GetResourceManifest

        ' Ribbon XML and COM add-in for the ribbon
        .Add "Ribbon XML", "\Ribbon\Ribbon.xml"
        .Add "COM Addin x32", "\Ribbon\Build\MSAccessVCSLib_win32.dll"
        .Add "COM Addin x64", "\Ribbon\Build\MSAccessVCSLib_win64.dll"
        .Add "Hook x32", "\Hook\Build\MSAccessVCSHook_win32.dll"
        .Add "Hook x64", "\Hook\Build\MSAccessVCSHook_win64.dll"

        ' The scratch companion agents' VBA runs in (see modCompanion). Never compiled.
        .Add modCompanion.COMPANION_RESOURCE_KEY, "\Companion\" & modCompanion.COMPANION_FILE_NAME

        ' Background worker, one build per Office bitness (see modWorkerBinary)
        For Each varBitness In Array("32", "64")
            .Add modWorkerBinary.WorkerResourceKey(CStr(varBitness)), _
                "\Worker\Build\" & modWorkerBinary.WorkerFileName(CStr(varBitness))
        Next varBitness

        ' Template .gitignore and .gitattributes files
        .Add "Default .gitignore", "\.gitignore.default"
        .Add "Default .gitattributes", "\.gitattributes.default"

        ' AGENTS.md entry file and its reference documents, for AI agent assistance
        .Add "AGENTS.md", "\Version Control.accda.src\AGENTS.md"
        For Each varFile In GetAgentDocFiles
            .Add AGENT_DOC_PREFIX & varFile, _
                "\Version Control.accda.src\" & AGENT_DOCS_FOLDER & "\" & varFile
        Next varFile

        ' Web test runner HTML (repo-root packaging asset; embedded at build like
        ' Ribbon.xml; extracted to a temp folder at runtime — not the install folder).
        .Add "Test Runner HTML", "\TestRunner\runner.html"

        ' Standalone test-results dashboard (inlined snapshot for file:// viewing).
        .Add "Test Results HTML", "\TestRunner\results.html"

    End With

End Function


'---------------------------------------------------------------------------------------
' Procedure : GetResourceHash
' Author    : Adam Waller
' Date      : 3/5/2022
' Purpose   : Returns the hash of the resource, or an empty string if the key is not
'           : found.
'---------------------------------------------------------------------------------------
'
Public Function GetResourceHash(strKey As String) As String

    Dim dbs As DAO.Database
    Dim rst As DAO.Recordset2

    ' Look for specified record in resources table
    Set dbs = CodeDb
    Set rst = dbs.OpenRecordset( _
        "select * from tblResources where ResourceName='" & strKey & "'", dbOpenDynaset)

    ' Return hash if we found a record
    If Not rst.EOF Then GetResourceHash = GetRstResourceHash(rst)
    rst.Close

End Function


'---------------------------------------------------------------------------------------
' Procedure : ResourceMatchesFile
' Author    : bclothier
' Date      : 10/1/2026
' Purpose   : True when the embedded resource is byte for byte the file at strPath.
'           : A missing file, or a key that was never embedded, is not a match.
'---------------------------------------------------------------------------------------
'
Public Function ResourceMatchesFile(strKey As String, strPath As String) As Boolean

    Dim strHash As String

    If Not FSO.FileExists(strPath) Then Exit Function
    strHash = GetResourceHash(strKey)
    If strHash = vbNullString Then Exit Function
    ResourceMatchesFile = (strHash = GetFileHash(strPath))

End Function


'---------------------------------------------------------------------------------------
' Procedure : ExtractResource
' Author    : Adam Waller
' Date      : 2/28/2022
' Purpose   : Extract a resource to a specified folder
'---------------------------------------------------------------------------------------
'
Public Sub ExtractResource(strKey As String, strFolder As String)

    Dim dbs As DAO.Database
    Dim rst As DAO.Recordset2
    Dim rstFiles As DAO.Recordset2
    Dim strPath As String

    Set dbs = CodeDb
    Set rst = dbs.OpenRecordset( _
        "select * from tblResources where ResourceName='" & strKey & "'", dbOpenDynaset)

    ' Check for requested key
    If Not rst.EOF Then

        ' Get embedded recordset of files
        Set rstFiles = rst.Fields("Content").Value
        With rstFiles
            If Not .EOF Then
                strPath = strFolder & .Fields("FileName")
                If FSO.FileExists(strPath) Then DeleteFile strPath
                .Fields("FileData").SaveToFile strPath
            End If
        End With
    End If

End Sub


'---------------------------------------------------------------------------------------
' Procedure : ExtractResourceTo
' Author    : bclothier
' Date      : 10/1/2026
' Purpose   : Extract a resource to an exact file path, whatever name it was embedded
'           : under. A file type Access will not save from an attachment (an
'           : executable) is saved under a neutral name and renamed.
'---------------------------------------------------------------------------------------
'
Public Sub ExtractResourceTo(strKey As String, strPath As String)

    Dim dbs As DAO.Database
    Dim rst As DAO.Recordset2
    Dim rstFiles As DAO.Recordset2
    Dim strSaveAs As String

    Set dbs = CodeDb
    Set rst = dbs.OpenRecordset( _
        "select * from tblResources where ResourceName='" & strKey & "'", dbOpenDynaset)

    If Not rst.EOF Then
        Set rstFiles = rst.Fields("Content").Value
        If Not rstFiles.EOF Then
            strSaveAs = strPath
            If IsBlockedAttachmentType(strPath) Then strSaveAs = strPath & STAGED_SUFFIX
            If FSO.FileExists(strSaveAs) Then DeleteFile strSaveAs
            rstFiles.Fields("FileData").SaveToFile strSaveAs
            If strSaveAs <> strPath Then
                If FSO.FileExists(strPath) Then DeleteFile strPath
                FSO.MoveFile strSaveAs, strPath
            End If
        End If
    End If
    rst.Close

End Sub


'---------------------------------------------------------------------------------------
' Procedure : GetAgentDocFiles
' Author    : Adam Waller
' Date      : 8/6/2026
' Purpose   : The reference documents shipped alongside AGENTS.md. This single list
'           : registers the resources, extracts them, and identifies which files in
'           : the reference folder are current. Adding a document here and creating
'           : it under the source folder is all that is required to ship it.
'---------------------------------------------------------------------------------------
'
Public Function GetAgentDocFiles() As Variant
    GetAgentDocFiles = Array( _
        "forms-reports.md", _
        "queries.md", _
        "testing.md", _
        "troubleshooting.md", _
        "vba-modules.md")
End Function


'---------------------------------------------------------------------------------------
' Procedure : ExtractAgentDocs
' Author    : Adam Waller
' Date      : 8/6/2026
' Purpose   : Write AGENTS.md and its reference documents to an export folder. The
'           : add-in owns these files outright and rewrites them on every export, so
'           : any other markdown found in the reference folder was shipped by an
'           : earlier version and is removed rather than left to go stale.
'---------------------------------------------------------------------------------------
'
Public Sub ExtractAgentDocs(strExportFolder As String)

    Dim strFolder As String
    Dim dShipped As Dictionary
    Dim colRetired As Collection
    Dim varFile As Variant
    Dim oFile As Scripting.File

    ' Entry file sits at the root of the export folder
    ExtractResource "AGENTS.md", strExportFolder

    ' Reference documents live in a subfolder beside it
    strFolder = strExportFolder & AGENT_DOCS_FOLDER & PathSep
    If Not VerifyPath(strFolder) Then Exit Sub

    Set dShipped = New Dictionary
    dShipped.CompareMode = TextCompare
    For Each varFile In GetAgentDocFiles
        ExtractResource AGENT_DOC_PREFIX & varFile, strFolder
        dShipped(CStr(varFile)) = True
    Next varFile

    ' Remove documents retired since the user last exported. Paths are collected
    ' before deleting so the Files collection is not modified while enumerating it.
    If DebugMode(True) Then On Error GoTo 0 Else On Error Resume Next
    Set colRetired = New Collection
    For Each oFile In FSO.GetFolder(StripSlash(strFolder)).Files
        If StrComp(FSO.GetExtensionName(oFile.Name), "md", vbTextCompare) = 0 Then
            If Not dShipped.Exists(oFile.Name) Then colRetired.Add oFile.Path
        End If
    Next oFile
    For Each varFile In colRetired
        DeleteFile CStr(varFile)
    Next varFile
    CatchAny eelWarning, T("Error removing retired agent reference documents"), _
        ModuleName & ".ExtractAgentDocs"

End Sub


'---------------------------------------------------------------------------------------
' Procedure : VerifyResource
' Author    : Adam Waller
' Date      : 2/28/2022
' Purpose   : Verify a resource in the embedded resources table. (Compare hash to file)
'---------------------------------------------------------------------------------------
'
Private Sub VerifyResource(strKey As String, strFile As String)

    Dim strPath As String
    Dim dbs As DAO.Database
    Dim rst As DAO.Recordset2

    ' Build full path to file using system path separator
    strPath = Replace(CodeProject.Path & strFile, "\", PathSep)

    ' First check to make sure the file exists
    If FSO.FileExists(strPath) Then

        ' Look for specified record in resources table
        Set dbs = CodeDb
        Set rst = dbs.OpenRecordset( _
            "select * from tblResources where ResourceName='" & strKey & "'", dbOpenDynaset)
        If rst.EOF Then
            ' Record does not exist. Add it (silently)
            rst.AddNew
                rst!ResourceName = strKey
                LoadResource rst, strPath
            rst.Update
        Else
            ' Compare the resource hash with the file hash to see if they match.
            If GetFileHash(strPath) <> GetRstResourceHash(rst) Then
                rst.Edit
                    LoadResource rst, strPath
                    LogResourceUpdate strKey, strPath
                rst.Update
            End If
        End If
    Else
        ' Source file does not exist. No need to go any further. (Might be running
        ' on a client computer during the installation process.)
    End If

End Sub


'---------------------------------------------------------------------------------------
' Procedure : LogResourceUpdate
' Author    : Adam Waller
' Date      : 9/7/2026
' Purpose   : Record a resource hash refresh in a stable audit file. AfterBuild and
'           : AutoRun run in a different VBA project than the builder, so Log.Add
'           : here would not reach Build_*.log. This file works on the first rebuild
'           : driven by an older installed add-in that has no new callback entry point.
'---------------------------------------------------------------------------------------
'
Private Sub LogResourceUpdate(strKey As String, strSourcePath As String)

    Dim strSrcFolder As String
    Dim strLogPath As String

    If DebugMode(True) Then On Error GoTo 0 Else On Error Resume Next

    strSrcFolder = CodeProject.Path & PathSep & "Version Control.accda.src"
    If Not FSO.FolderExists(strSrcFolder) Then Exit Sub

    strLogPath = strSrcFolder & PathSep & "logs" & PathSep & RESOURCE_UPDATES_LOG
    AppendToFile Format$(Now, "yyyy-mm-dd hh:nn:ss") & " | " & _
        T("Updated resource '{0}' from source: {1}", var0:=strKey, var1:=strSourcePath), _
        strLogPath
    CatchAny eelWarning, T("Error writing resource update log"), _
        ModuleName & ".LogResourceUpdate"

End Sub


'---------------------------------------------------------------------------------------
' Procedure : AddResource
' Author    : Adam Waller
' Date      : 2/28/2022
' Purpose   : Add a resource to the table
'---------------------------------------------------------------------------------------
'
Private Sub LoadResource(rst As DAO.Recordset2, strFile As String)

    Dim rstFiles As Recordset2
    Dim strFolder As String
    Dim strLoad As String

    ' A blocked file type is loaded from a copy carrying a neutral suffix. The content,
    ' and so the hash VerifyResource compares, is the original's.
    strLoad = strFile
    If IsBlockedAttachmentType(strFile) Then
        strFolder = GetTempFolder("vcs_resource")
        strLoad = strFolder & PathSep & FSO.GetFileName(strFile) & STAGED_SUFFIX
        FSO.CopyFile strFile, strLoad
    End If

    Set rstFiles = rst.Fields("Content").Value
    With rstFiles
        If .EOF Then
            .AddNew
        Else
            .Edit
        End If
        .Fields("FileData").LoadFromFile strLoad
        .Update
    End With

    If Len(strFolder) > 0 Then FSO.DeleteFolder strFolder, True

End Sub


'---------------------------------------------------------------------------------------
' Procedure : IsBlockedAttachmentType
' Author    : bclothier
' Date      : 10/1/2026
' Purpose   : True for a file type Access will not load into, or save from, an
'           : attachment field (it fails with &H800C000E). Only the types this add-in
'           : ships are listed -- the worker executable and the scratch companion
'           : library; Access blocks others too.
'---------------------------------------------------------------------------------------
'
Private Function IsBlockedAttachmentType(strPath As String) As Boolean
    Select Case LCase$(FSO.GetExtensionName(strPath))
        Case "exe", "accda": IsBlockedAttachmentType = True
    End Select
End Function


'---------------------------------------------------------------------------------------
' Procedure : GetRstResourceHash
' Author    : Adam Waller
' Date      : 3/5/2022
' Purpose   : Return a hash of the resource item. (After the header portion)
'---------------------------------------------------------------------------------------
'
Private Function GetRstResourceHash(rst As DAO.Recordset2)

    Dim rstFiles As Recordset2
    Dim bteContent() As Byte
    Dim strExt As String

    Set rstFiles = rst.Fields("Content").Value
    With rstFiles
        If Not .EOF Then
            strExt = .Fields("FileType").Value
            bteContent = .Fields("FileData").Value
            GetRstResourceHash = GetBytesHash(StripOLEHeader(strExt, bteContent))
        End If
    End With

End Function


'---------------------------------------------------------------------------------------
' Procedure : StripOLEHeader
' Author    : Adam Waller
' Date      : 5/12/2020
' Purpose   : Strip out the OLE header so we can return the raw binary data the way
'           : it would be saved as a file. (First 20 bytes (10 chars) of the data)
'---------------------------------------------------------------------------------------
'
Private Function StripOLEHeader(strExt As String, bteData() As Byte) As Byte()

    Dim strData As String

    ' Convert to string
    strData = bteData

    ' Strip off header, and convert back to byte array
    StripOLEHeader = Mid$(strData, 8 + Len(strExt))

End Function
