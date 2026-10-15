Attribute VB_Name = "modTestImportLive"
'---------------------------------------------------------------------------------------
' Module    : modTestImportLive
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : Test plumbing for the module-import tests. ImportIndexProbe runs in a
'           : disposable Access instance (modTestDisposableAccess) whose current
'           : database is a scratch database, reached there through a copy of this
'           : add-in loaded by its path. It imports the fixture modules into THAT
'           : database -- CurrentVBProject is the scratch database there, never the
'           : add-in -- and reports what the index recorded, as JSON for the test to
'           : assert on.
'---------------------------------------------------------------------------------------
Option Compare Database
Option Explicit
'@Folder("Tests.Infrastructure")

Private Const ModuleName As String = "modTestImportLive"


'---------------------------------------------------------------------------------------
' Procedure : ImportIndexProbe
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : strSpec is "<mode>|<first file>|<second file>", mode "import" (Import each
'           : file on one shared clsDbModule) or "importfast" (ImportFast each, then
'           : FinalizeImports). Returns JSON: firstIndexed, secondIndexed (VCSIndex.Exists
'           : for each file), host (the current database), hostComponents (its component
'           : names afterwards), error (if the import itself failed).
'---------------------------------------------------------------------------------------
'
Public Function ImportIndexProbe(ByVal strSpec As String) As String

    Dim dResult As Dictionary
    Dim varParts As Variant
    Dim strMode As String
    Dim strFile1 As String
    Dim strFile2 As String
    Dim cComponent As IDbComponent
    Dim cModule As clsDbModule
    Dim eelSavedLevel As eErrorLevel
    Dim strStep As String

    Set dResult = New Dictionary
    dResult("firstIndexed") = False
    dResult("secondIndexed") = False
    dResult("host") = vbNullString
    dResult("hostComponents") = vbNullString
    dResult("error") = vbNullString

    On Error GoTo Failed

    strStep = "read the spec"
    varParts = Split(strSpec, "|")
    If UBound(varParts) <> 2 Then
        dResult("error") = "spec must be <mode>|<file1>|<file2>: " & strSpec
        GoTo Finish
    End If
    strMode = LCase$(varParts(0))
    strFile1 = varParts(1)
    strFile2 = varParts(2)
    dResult("host") = CurrentProject.FullName

    ' Import skips indexing at eelError or above, and no operation begins in this
    ' probe to reset the level.
    eelSavedLevel = Operation.ErrorLevel
    Operation.ErrorLevel = eelNoError

    Set cModule = New clsDbModule
    Select Case strMode
        Case "import"
            ' Through the interface, as the import loop calls it.
            Set cComponent = cModule
            strStep = "Import " & strFile1
            cComponent.Import strFile1
            strStep = "Import " & strFile2
            cComponent.Import strFile2
            strStep = "read the index"
            dResult("firstIndexed") = VCSIndex.Exists(cComponent, strFile1)
            dResult("secondIndexed") = VCSIndex.Exists(cComponent, strFile2)
        Case "importfast"
            strStep = "ImportFast " & strFile1
            cModule.ImportFast strFile1
            strStep = "ImportFast " & strFile2
            cModule.ImportFast strFile2
            strStep = "FinalizeImports"
            cModule.FinalizeImports
            strStep = "read the index"
            dResult("firstIndexed") = VCSIndex.Exists(cModule.Parent, strFile1)
            dResult("secondIndexed") = VCSIndex.Exists(cModule.Parent, strFile2)
        Case Else
            dResult("error") = "unknown mode: " & strMode
    End Select

    Operation.ErrorLevel = eelSavedLevel
    strStep = "list the host's components"
    dResult("hostComponents") = HostComponentNames

Finish:
    ImportIndexProbe = ConvertToJson(dResult)
    Exit Function

Failed:
    dResult("error") = "could not " & strStep & ": " & Err.Number & " " & Err.Description
    Resume Restore
Restore:
    On Error Resume Next
    Operation.ErrorLevel = eelSavedLevel
    dResult("hostComponents") = HostComponentNames
    Err.Clear
    GoTo Finish

End Function


'---------------------------------------------------------------------------------------
' Procedure : HostComponentNames
' Author    : bclothier
' Date      : 10/11/2026
' Purpose   : The current database's component names, comma-separated.
'---------------------------------------------------------------------------------------
'
Private Function HostComponentNames() As String

    Dim cNames As clsConcat
    Dim oComponent As VBComponent

    Set cNames = New clsConcat
    cNames.AppendOnAdd = ","
    For Each oComponent In CurrentVBProject.VBComponents
        cNames.Add oComponent.Name
    Next oComponent
    If cNames.Length > 0 Then cNames.Remove 1
    HostComponentNames = cNames.GetStr

End Function
