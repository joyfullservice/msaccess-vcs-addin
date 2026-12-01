VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsQueryComposer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'---------------------------------------------------------------------------------------
' Module    : clsQueryComposer
' Author    : Adam Waller
' Date      : 4/10/2026
' Purpose   : Bidirectional translation class for Access query definitions.
'           :
'           : EXPORT direction:
'           :   MSysQueries rows -> ReconstructSQL() -> Access SQL string
'           :
'           : IMPORT direction:
'           :   Access SQL string -> DecomposeSQL() -> internal structure
'           :   Internal structure + .json metadata -> GenerateQdef() -> .qdef text
'           :
'           : The internal structure is never serialized; it exists only transiently
'           : during the composition/decomposition process. The .sql file is the sole
'           : source of truth for SQL text and for every modifier SQL can express.
'           : JSON OptionFlag cannot add DISTINCT / TOP / OWNERACCESS that the .sql
'           : does not contain.
'---------------------------------------------------------------------------------------
Option Compare Database
Option Explicit
'@Folder("Utility")

' Internal structure fields populated by DecomposeSQL / LoadFromMSysQueries
Private m_lngQueryType As Long          ' 1=SELECT, 3=INSERT, 4=UPDATE, 5=DELETE
Private m_lngOption As Long             ' Bitmask: 1=AllFields, 2=DISTINCT, 4=OWNERACCESS, 8=DISTINCTROW, 16=TOP, 48=TOP PERCENT
Private m_strTargetTable As String      ' For action queries
Private m_strTargetDatabase As String   ' External database target for append/make-table queries
Private m_strSourceDatabase As String   ' External source database (FROM ... IN '<db>')
Private m_strWhere As String            ' WHERE clause (Access double-paren format)
Private m_strHaving As String           ' HAVING clause
Private m_colInputTables As Collection  ' Of Dictionary: name, alias
Private m_colOutputColumns As Collection ' Of Dictionary: expression, alias, targetName
Private m_colJoins As Collection        ' Of Dictionary: leftTable, rightTable, expression, flag
Private m_colOrderBy As Collection      ' Of Dictionary: expression, descending
Private m_colGroups As Collection       ' Of Dictionary: expression, groupLevel
Private m_strConnectString As String    ' For pass-through queries
Private m_blnDistinct As Boolean
Private m_lngTopN As Long
Private m_lngTopPercent As Long
Private m_strTransformAgg As String     ' TRANSFORM aggregate expression
Private m_strPivotField As String       ' PIVOT field
Private m_colParameters As Collection   ' Of Dictionary: name, type, flag (declared PARAMETERS)
Private m_strRawSql As String           ' Raw SQL (for pass-through/DDL/UNION)
Private m_blnDesignerCompatible As Boolean
Private m_blnIsPassThrough As Boolean
Private m_blnIsDDL As Boolean
Private m_blnRequiresDesignView As Boolean   ' True when SQL has shapes (e.g. multi-condition ON) that dbMemo "SQL" cannot represent
Private m_blnHasDerivedTable As Boolean      ' True when a FROM operand is a derived table (subquery)
Private m_colWarnings As Collection     ' Builder warnings captured for diagnostics
Private m_syntax As clsSqlSyntax        ' Pure SQL token/identifier parsing core
Private m_strContextLabel As String     ' Query name for export-path warning context
Private m_dParamTypes As Dictionary     ' DAO data type -> canonical PARAMETERS keyword
Private m_dParamFlags As Dictionary     ' PARAMETERS keyword -> DAO data type
' Option bits the last ReconstructSQL wrote into generated SQL. -1 means the caller
' must parse the SQL instead: either no reconstruction has run, or the query kept its
' raw Attribute 0 text, which can carry modifiers the option row never recorded.
Private m_lngReconstructedOptionFlag As Long

' Access does not store 0 for a declared parameter -- an untyped "Value" parameter is
' recorded as dbText -- but a zero flag is used as the fallback for an unknown type.
Private Const PARAM_TYPE_UNTYPED As Long = 0

' Attribute 3 bits that Access SQL text expresses on its own, so the .sql is the
' authority for every one of them: 1 Output All Fields / UNION ALL, 2 DISTINCT,
' 4 WITH OWNERACCESS OPTION, 8 DISTINCTROW, 16 TOP, 32 PERCENT.
Private Const OPTION_BITS_FROM_SQL As Long = 63


Private Sub Class_Initialize()
    Set m_syntax = New clsSqlSyntax
    Set m_colParameters = New Collection
    m_lngReconstructedOptionFlag = -1
End Sub


Private Sub Class_Terminate()
    Set m_syntax = Nothing
End Sub


'---------------------------------------------------------------------------------------
' Procedure : ContextLabel
' Author    : Adam Waller
' Date      : 7/27/2026
' Purpose   : Optional query/object name for diagnostics when m_strRawSql is unset
'           : (e.g. during ReconstructSQL on the export path).
'---------------------------------------------------------------------------------------
'
Public Property Let ContextLabel(ByVal strLabel As String)
    m_strContextLabel = strLabel
End Property


'---------------------------------------------------------------------------------------
' Procedure : ReconstructSQL
' Author    : Adam Waller
' Date      : 4/10/2026
' Purpose   : Builds an Access SQL string from MSysQueries attribute rows.
'           : Rows should be sorted by Attribute, then by ordinal position within
'           : each attribute group.
'           :
'           : For SQL View queries (identified by Attribute=0, which contains the raw
'           : SQL in Expression), returns the raw SQL directly.
'---------------------------------------------------------------------------------------
'
Public Function ReconstructSQL(colRows As Collection) As String

    If DebugMode(True) Then On Error GoTo 0 Else On Error Resume Next

    Set m_colWarnings = New Collection
    m_lngReconstructedOptionFlag = -1

    Dim dRow As Dictionary
    Dim dTbl As Dictionary
    Dim dFld As Dictionary
    Dim dJn As Dictionary
    Dim dGrp As Dictionary
    Dim dOrd As Dictionary
    Dim lngAttr As Long
    Dim lngFlag As Long
    Dim strExpr As String
    Dim strN1 As String
    Dim strN2 As String
    Dim cSql As New clsConcat
    Dim colFields As Collection
    Dim colTables As Collection
    Dim colJoinParts As Collection
    Dim colWhere As Collection
    Dim colHaving As Collection
    Dim colOrder As Collection
    Dim colGroup As Collection
    Dim lngOperation As Long
    Dim lngOption As Long
    Dim strTarget As String
    Dim strConnect As String
    Dim strRawSql As String
    Dim blnHasRawSql As Boolean
    Dim blnHasAttr1 As Boolean
    Dim strParams As String
    Dim blnDistinct As Boolean
    Dim blnDistinctRow As Boolean
    Dim lngTopN As Long
    Dim blnTopPercent As Boolean
    Dim strTargetDatabase As String
    Dim strTargetConnect As String
    Dim strSourceDatabase As String

    ' Initialize collections for each section
    Set colFields = New Collection
    Set colTables = New Collection
    Set colJoinParts = New Collection
    Set colWhere = New Collection
    Set colHaving = New Collection
    Set colOrder = New Collection
    Set colGroup = New Collection

    ' First pass: categorize rows by attribute
    For Each dRow In colRows
        lngAttr = CLng(dRow("Attribute"))
        lngFlag = CLng(Nz(dRow("Flag"), 0))
        strExpr = Nz(dRow("Expression"), vbNullString)
        strN1 = Nz(dRow("Name1"), vbNullString)
        strN2 = Nz(dRow("Name2"), vbNullString)

        Select Case lngAttr
            Case 0
                ' Raw SQL (SQL View) -- only when Expression is non-empty.
                ' Designed queries also have an Attribute 0 row with null Expression.
                If Len(strExpr) > 0 Then
                    strRawSql = strExpr
                    blnHasRawSql = True
                End If

            Case 1
                ' Operation type
                lngOperation = lngFlag
                strTarget = strN1
                strTargetDatabase = strN2
                blnHasAttr1 = True
                ' DDL (Flag=7) and pass-through (Flag=8=returns records,
                ' Flag=10=no records) store raw SQL in Expression
                If lngFlag = 7 Or lngFlag = 8 Or lngFlag = 10 Then
                    strRawSql = strExpr
                    blnHasRawSql = True
                ElseIf lngFlag = 2 Or lngFlag = 3 Then
                    ' A make-table or append target reached through a connect
                    ' string (`IN '' [ODBC;...]`) keeps it in Expression.
                    strTargetConnect = strExpr
                End If

            Case 2
                ' PARAMETERS
                AppendParameterDeclaration strParams, strExpr, strN1, lngFlag

            Case 3
                ' Options bitmask: 2=DISTINCT, 8=DISTINCTROW, 16=TOP, 32=PERCENT
                ' When TOP is set, Name1 holds the TOP n value.
                lngOption = lngFlag
                blnDistinct = (lngFlag And 2) <> 0
                blnDistinctRow = (lngFlag And 8) <> 0
                If (lngFlag And 16) <> 0 And Len(strN1) > 0 Then
                    lngTopN = CLng(strN1)
                    blnTopPercent = (lngFlag And 32) <> 0
                End If

            Case 4
                ' Source database: `FROM t IN '<path>'` keeps the path in
                ' Name1, `IN '' [<connect>]` keeps the connect string here.
                strSourceDatabase = strN1
                strConnect = strExpr

            Case 5
                ' Input table (also UNION segment when Expression contains SQL)
                Set dTbl = New Dictionary
                dTbl.Add "name", strN1
                dTbl.Add "alias", strN2
                dTbl.Add "expression", strExpr
                colTables.Add dTbl

            Case 6
                ' Output column (Flag differentiates crosstab roles:
                ' 0=aggregate/normal, 1=PIVOT column heading, 2=row heading)
                Set dFld = New Dictionary
                dFld.Add "expression", strExpr
                dFld.Add "alias", strN1
                dFld.Add "targetName", strN2
                dFld.Add "flag", lngFlag
                colFields.Add dFld

            Case 7
                ' Join
                Set dJn = New Dictionary
                dJn.Add "leftTable", strN1
                dJn.Add "rightTable", strN2
                dJn.Add "expression", strExpr
                dJn.Add "flag", lngFlag
                colJoinParts.Add dJn

            Case 8
                ' WHERE
                colWhere.Add strExpr

            Case 9
                ' GROUP BY
                Set dGrp = New Dictionary
                dGrp.Add "expression", strExpr
                dGrp.Add "groupLevel", lngFlag
                colGroup.Add dGrp

            Case 10
                ' HAVING
                colHaving.Add strExpr

            Case 11
                ' ORDER BY
                Set dOrd = New Dictionary
                dOrd.Add "expression", strExpr
                dOrd.Add "descending", (LCase$(strN1) = "d")
                colOrder.Add dOrd

            Case 255
                ' End of record marker - no action needed
        End Select
    Next dRow

    ' If raw SQL was found (SQL View or DDL/pass-through), return it.
    ' From 5.1.0, inject Attribute 3 modifiers that Access omitted from
    ' Attribute 0 so the emitted .sql is self-contained. Pass-through and
    ' DDL keep the stored Expression verbatim.
    If blnHasRawSql Then
        If Options.ExportFormatVersion >= EFV_5_1_0 _
            And lngOperation <> 7 And lngOperation <> 8 And lngOperation <> 10 Then
            strRawSql = ApplyOptionFlagToSql(strRawSql, lngOption, lngTopN, blnTopPercent)
        End If
        m_strRawSql = strRawSql
        ReconstructSQL = strRawSql
        GoTo CleanUp
    End If

    ' Default to SELECT when no Attribute 1 present (SQL View SELECT queries
    ' omit Attribute 1 Flag=1 and Attribute 3 Flag=0 as they are defaults)
    If Not blnHasAttr1 Then lngOperation = 1

    ' Check if this is a crosstab query (operation 6 = TRANSFORM)
    Dim blnIsCrosstab As Boolean
    blnIsCrosstab = (lngOperation = 6)
    m_lngReconstructedOptionFlag = ReconstructedOptionBits( _
        lngOperation, lngOption, lngTopN, blnTopPercent, colFields.Count)

    ' Build SQL from decomposed structure
    cSql.AppendOnAdd = vbNullString

    ' PARAMETERS
    If Len(strParams) > 0 Then
        cSql.Add "PARAMETERS " & strParams & ";" & vbCrLf
    End If

    ' TRANSFORM (crosstab queries) -- aggregate field is Attribute 6 Flag=0
    If blnIsCrosstab Then
        Dim dAggFld As Dictionary
        For Each dFld In colFields
            If CLng(dFld("flag")) = 0 Then
                Set dAggFld = dFld
                Exit For
            End If
        Next dFld
        If Not dAggFld Is Nothing Then
            cSql.Add "TRANSFORM " & CStr(dAggFld("expression"))
            If Len(dAggFld("alias")) > 0 Then
                cSql.Add " AS " & BracketIfNeeded(CStr(dAggFld("alias")))
            End If
            cSql.Add vbCrLf
        End If
    End If

    ' Build the SELECT keyword + DISTINCT/DISTINCTROW + TOP n [PERCENT] modifiers
    ' shared by SELECT, crosstab, Make-Table, and INSERT INTO ... SELECT.
    Dim strSelectModifiers As String
    strSelectModifiers = vbNullString
    If blnDistinctRow Then
        strSelectModifiers = strSelectModifiers & "DISTINCTROW "
    ElseIf blnDistinct Then
        strSelectModifiers = strSelectModifiers & "DISTINCT "
    End If
    If lngTopN > 0 Then
        strSelectModifiers = strSelectModifiers & "TOP " & CStr(lngTopN) & " "
        If blnTopPercent Then strSelectModifiers = strSelectModifiers & "PERCENT "
    End If

    ' Main query body based on operation type.
    ' blnHasFromSource: at least one input table or join exists. When
    ' true and the field list is empty, the SELECT-shaped operations
    ' emit `*` to match Access's canonical SELECT * / DELETE * shape.
    Dim blnHasFromSource As Boolean
    blnHasFromSource = (colTables.Count > 0) Or (colJoinParts.Count > 0)
    Select Case lngOperation
        Case 1, 6  ' SELECT / Crosstab row headings
            cSql.Add "SELECT " & strSelectModifiers
            ' For crosstab, only include row heading fields (Flag=2)
            If blnIsCrosstab Then
                Dim colRowFields As New Collection
                For Each dFld In colFields
                    If CLng(dFld("flag")) = 2 Then colRowFields.Add dFld
                Next dFld
                BuildFieldList cSql, colRowFields, blnHasFromSource
            Else
                BuildFieldList cSql, colFields, blnHasFromSource
                If colFields.Count > 0 And (lngOption And 1) <> 0 Then cSql.Add ", *"
            End If

        Case 2  ' Make-Table (SELECT...INTO)
            cSql.Add "SELECT " & strSelectModifiers
            BuildFieldList cSql, colFields, blnHasFromSource
            cSql.Add vbCrLf & "INTO " & BracketIfNeeded(strTarget)
            AppendExternalDatabaseTarget cSql, strTargetDatabase, strTargetConnect

        Case 3  ' INSERT INTO
            cSql.Add "INSERT INTO " & BracketIfNeeded(strTarget)
            ' Check if there are target field names
            Dim colTargetFields As New Collection
            Dim dF As Dictionary
            For Each dF In colFields
                If Len(dF("targetName")) > 0 Then
                    colTargetFields.Add dF("targetName")
                End If
            Next dF
            If colTargetFields.Count > 0 Then
                cSql.Add " ("
                Dim lngTF As Long
                For lngTF = 1 To colTargetFields.Count
                    If lngTF > 1 Then cSql.Add ", "
                    cSql.Add BracketIfNeeded(CStr(colTargetFields(lngTF)))
                Next lngTF
                cSql.Add ")"
            End If
            ' Access parses an external target only after the column list
            AppendExternalDatabaseTarget cSql, strTargetDatabase, strTargetConnect
            cSql.Add vbCrLf
            cSql.Add "SELECT " & strSelectModifiers
            BuildFieldList cSql, colFields, blnHasFromSource

        Case 4  ' UPDATE
            cSql.Add "UPDATE "
            If blnDistinctRow Then cSql.Add "DISTINCTROW "
            BuildFromClause cSql, colTables, colJoinParts
            AppendExternalDatabaseTarget cSql, strSourceDatabase, strConnect
            cSql.Add vbCrLf & "SET "
            BuildUpdateSetClause cSql, colFields

        Case 5  ' DELETE
            cSql.Add "DELETE "
            If blnDistinctRow Then cSql.Add "DISTINCTROW "
            BuildFieldList cSql, colFields, blnHasFromSource

        Case 9  ' UNION / UNION ALL
            Dim blnUnionAll As Boolean
            blnUnionAll = ((lngOption And 2) = 0)
            Dim lngSeg As Long
            For lngSeg = 1 To colTables.Count
                If lngSeg > 1 Then
                    If blnUnionAll Then
                        cSql.Add vbCrLf & vbCrLf & "UNION ALL "
                    Else
                        cSql.Add vbCrLf & vbCrLf & "UNION "
                    End If
                End If
                cSql.Add RTrim$(CStr(colTables(lngSeg)("expression")))
            Next lngSeg
            AppendOrderByClause cSql, colOrder
            cSql.Add ";" & vbCrLf
            ReconstructSQL = cSql.GetStr
            Exit Function
    End Select

    ' FROM clause (for SELECT, INSERT, DELETE, Make-Table -- UPDATE already has it).
    ' Table-less INSERT INTO ... SELECT literal values and empty SELECT queries use
    ' Access's native "FROM ;" syntax. Scalar no-table SELECTs omit FROM entirely.
    If lngOperation <> 4 And _
       (blnHasFromSource Or colFields.Count = 0 Or _
        (lngOperation = 3 And HasAppendValuesFields(colFields))) Then
        cSql.Add vbCrLf & "FROM "
        If colTables.Count > 0 Or colJoinParts.Count > 0 Then
            BuildFromClause cSql, colTables, colJoinParts
            AppendExternalDatabaseTarget cSql, strSourceDatabase, strConnect
        End If
    End If

    ' WHERE
    If colWhere.Count > 0 Then
        cSql.Add vbCrLf & "WHERE " & BuildConditionClause(colWhere)
    End If

    ' GROUP BY (for crosstab, skip PIVOT GROUP BY entries with Flag=1)
    If colGroup.Count > 0 Then
        cSql.Add vbCrLf & "GROUP BY "
        Dim lngG As Long
        Dim blnFirstGroup As Boolean
        blnFirstGroup = True
        For lngG = 1 To colGroup.Count
            If blnIsCrosstab And CLng(colGroup(lngG)("groupLevel")) = 1 Then
                ' Skip PIVOT column heading GROUP BY for crosstab
            Else
                If Not blnFirstGroup Then cSql.Add ", "
                cSql.Add CStr(colGroup(lngG)("expression"))
                blnFirstGroup = False
            End If
        Next lngG
    End If

    ' HAVING
    If colHaving.Count > 0 Then
        cSql.Add vbCrLf & "HAVING " & BuildConditionClause(colHaving)
    End If

    ' ORDER BY
    AppendOrderByClause cSql, colOrder

    ' PIVOT (crosstab) -- column heading field is Attribute 6 Flag=1
    If blnIsCrosstab Then
        For Each dFld In colFields
            If CLng(dFld("flag")) = 1 Then
                cSql.Add vbCrLf & "PIVOT " & CStr(dFld("expression"))
                Exit For
            End If
        Next dFld
    End If

    If (lngOption And 4) <> 0 Then
        cSql.Add vbCrLf & "WITH OWNERACCESS OPTION"
    End If

    ' Terminate with semicolon and newline
    cSql.Add ";" & vbCrLf

    m_strRawSql = cSql.GetStr
    ReconstructSQL = m_strRawSql

CleanUp:
    CatchAny eelError, "Error reconstructing SQL (" & colRows.Count & " rows). " & SqlSnippet(), _
        ModuleName(Me) & ".ReconstructSQL"

End Function


' Return the Attribute 3 bits that ReconstructSQL writes into generated SQL.
' Raw SQL keeps the -1 sentinel because it can contain modifiers not present in
' the MSysQueries option row and must still be parsed after reconstruction.
Private Function ReconstructedOptionBits(ByVal lngOperation As Long, _
                                         ByVal lngOption As Long, _
                                         ByVal lngTopN As Long, _
                                         ByVal blnTopPercent As Boolean, _
                                         ByVal lngFieldCount As Long) As Long

    Dim lngBits As Long

    Select Case lngOperation
        Case 1, 2, 3, 6
            If (lngOption And 8) <> 0 Then
                lngBits = lngBits Or 8
            ElseIf (lngOption And 2) <> 0 Then
                lngBits = lngBits Or 2
            End If
            If lngTopN > 0 Then
                lngBits = lngBits Or 16
                If blnTopPercent Then lngBits = lngBits Or 32
            End If
            ' ReconstructSQL emits an explicit `, *` only for SELECT queries
            ' that also have named output columns. A bare generated `*` is
            ' self-describing and is intentionally omitted from OptionFlag.
            If lngOperation = 1 And lngFieldCount > 0 And (lngOption And 1) <> 0 Then
                lngBits = lngBits Or 1
            End If

        Case 4, 5
            If (lngOption And 8) <> 0 Then lngBits = lngBits Or 8

        Case 9
            If (lngOption And 2) = 0 Then
                lngBits = 1
            Else
                lngBits = 3
            End If
    End Select

    If lngOperation <> 9 And (lngOption And 4) <> 0 Then lngBits = lngBits Or 4
    ReconstructedOptionBits = lngBits

End Function


'---------------------------------------------------------------------------------------
' Procedure : DecomposeSQL
' Author    : Adam Waller
' Date      : 4/10/2026
' Purpose   : Parses an Access SQL string into the internal structure used for .qdef
'           : generation. Sets m_blnDesignerCompatible to indicate whether the query
'           : can be represented in Design View format.
'           :
'           : Handles: SELECT, INSERT INTO, UPDATE, DELETE, TRANSFORM/PIVOT.
'           : UNION, pass-through, DDL, and complex subqueries set
'           : m_blnDesignerCompatible = False and store raw SQL only.
'---------------------------------------------------------------------------------------
'
Public Sub DecomposeSQL(strSql As String, Optional blnIsPassThrough As Boolean = False)

    If DebugMode(True) Then On Error GoTo 0 Else On Error Resume Next

    Dim strNorm As String
    Dim strUpper As String

    ' Reset internal state
    ResetState

    m_strRawSql = strSql
    m_blnIsPassThrough = blnIsPassThrough

    ' Pass-through queries are never designer-compatible
    If blnIsPassThrough Then
        m_blnDesignerCompatible = False
        GoTo CleanUp
    End If

    ' Normalize whitespace for parsing
    strNorm = NormalizeWhitespace(strSql)
    strUpper = UCase$(strNorm)

    ' DDL statements
    If IsDDLQuery(strUpper) Then
        m_blnIsDDL = True
        m_blnDesignerCompatible = False
        GoTo CleanUp
    End If

    ' Strip trailing semicolon and whitespace
    strNorm = TrimTrailingSemicolon(strNorm)
    strUpper = UCase$(strNorm)

    ' Check for WITH OWNERACCESS OPTION at the end
    Dim lngOwnerAccess As Long
    lngOwnerAccess = FindTopLevelWord(strUpper, "WITH OWNERACCESS OPTION")
    If lngOwnerAccess > 0 Then
        ' Verify it's at the very end
        If Len(Trim$(Mid$(strNorm, lngOwnerAccess + 23))) = 0 Then
            m_lngOption = m_lngOption Or 4
            strNorm = RTrim$(Left$(strNorm, lngOwnerAccess - 1))
            strUpper = UCase$(strNorm)
        End If
    End If

    ' UNION is not designer-compatible. Parse UNION vs UNION ALL (and any
    ' OWNERACCESS bit already collected) so OptionBitsFromSql can describe it.
    If IsUnionQuery(strUpper) Then
        m_blnDesignerCompatible = False
        m_lngQueryType = 9
        If IsUnionAllQuery(strUpper) Then
            m_lngOption = m_lngOption Or 1
        Else
            m_lngOption = m_lngOption Or 3
        End If
        GoTo CleanUp
    End If

    ' Parse PARAMETERS clause if present
    If Left$(strUpper, 11) = "PARAMETERS " Then
        ParseParametersClause strNorm
        strNorm = TrimLeadingWhitespace(strNorm)
        strUpper = UCase$(strNorm)
    End If

    ' Parse TRANSFORM/PIVOT (crosstab)
    Dim blnIsCrosstab As Boolean
    If Left$(strUpper, 10) = "TRANSFORM " Then
        ParseTransformClause strNorm
        strNorm = TrimLeadingWhitespace(strNorm)
        strUpper = UCase$(strNorm)
        blnIsCrosstab = True
    End If

    ' Determine query type and parse accordingly
    If Left$(strUpper, 7) = "SELECT " Then
        m_lngQueryType = IIf(blnIsCrosstab, 6, 1)
        ParseSelectQuery strNorm
    ElseIf Left$(strUpper, 12) = "INSERT INTO " Then
        m_lngQueryType = 3
        ParseInsertQuery strNorm
    ElseIf Left$(strUpper, 7) = "UPDATE " Then
        m_lngQueryType = 4
        ParseUpdateQuery strNorm
    ElseIf Left$(strUpper, 7) = "DELETE " Then
        m_lngQueryType = 5
        ParseDeleteQuery strNorm
    Else
        ' Unknown query type -- treat as raw SQL
        m_blnDesignerCompatible = False
        GoTo CleanUp
    End If

    ' Crosstabs are designer-compatible: EmitCrosstabOutputColumns supplies the
    ' Attribute 6 role markers Access requires for Operation =6. This holds even
    ' when the query is parameterized and its PIVOT names no headings -- that
    ' shape prompts in the Access designer, which has to run the query to
    ' discover its column headings, but LoadFromText never executes it.
    If Len(m_strTargetDatabase) > 0 Or Len(m_strSourceDatabase) > 0 Then
        ' External databases are preserved most faithfully in SQL View; the
        ' Design View qdef grammar for Attribute 1 Name2 and Attribute 4 is
        ' not documented.
        m_blnDesignerCompatible = False
    ElseIf HasSubqueries() Then
        m_blnDesignerCompatible = False
    Else
        m_blnDesignerCompatible = True
    End If

CleanUp:
    CatchAny eelError, "Error decomposing SQL. " & SqlSnippet(), _
        ModuleName(Me) & ".DecomposeSQL"

End Sub


'---------------------------------------------------------------------------------------
' Procedure : IsDesignerCompatible
' Author    : Adam Waller
' Date      : 4/10/2026
' Purpose   : Returns True if the SQL parsed by DecomposeSQL can be represented in
'           : Design View format (Operation/InputTables/OutputColumns/Joins/etc.)
'---------------------------------------------------------------------------------------
'
Public Function IsDesignerCompatible() As Boolean
    If DebugMode(True) Then On Error GoTo 0 Else On Error Resume Next
    IsDesignerCompatible = m_blnDesignerCompatible
    CatchAny eelError, "Error reading IsDesignerCompatible", _
        ModuleName(Me) & ".IsDesignerCompatible"
End Function


'---------------------------------------------------------------------------------------
' Procedure : RequiresDesignView
' Author    : Adam Waller
' Date      : 4/27/2026
' Purpose   : Returns True when the parsed SQL contains a shape that Access's
'           : dbMemo "SQL" field (SQL View qdef format) cannot represent and that
'           : therefore must be imported via a Design View qdef. Currently the only
'           : known case is multi-condition ON clauses (e.g. ON (a=b) AND (c=d)) --
'           : Access's LoadFromText rejects them inside dbMemo "SQL" but accepts
'           : them as separate Joins/Where rows in Design View format.
'           :
'           : Callers should use this in addition to a check for explicit
'           : DesignLayout metadata when deciding which view to emit:
'           :     blnDesignView = (Not dLayout Is Nothing) Or RequiresDesignView
'           : Together those preserve the original last-saved view (per
'           : MSysObjects.LvExtra) while still forcing Design View for the
'           : shapes that genuinely require it.
'---------------------------------------------------------------------------------------
'
Public Function RequiresDesignView() As Boolean
    If DebugMode(True) Then On Error GoTo 0 Else On Error Resume Next
    RequiresDesignView = m_blnRequiresDesignView
    CatchAny eelError, "Error reading RequiresDesignView", _
        ModuleName(Me) & ".RequiresDesignView"
End Function


'---------------------------------------------------------------------------------------
' Procedure : Warnings
' Author    : Adam Waller
' Date      : 4/29/2026
' Purpose   : Return warnings captured during the most recent compose/reconstruct run.
'           : The standard Log still receives these warnings; this collection lets
'           : diagnostics classify individual query results without scraping log text.
'---------------------------------------------------------------------------------------
'
Public Property Get Warnings() As Collection
    If m_colWarnings Is Nothing Then Set m_colWarnings = New Collection
    Set Warnings = m_colWarnings
End Property


Public Property Get WarningCount() As Long
    If m_colWarnings Is Nothing Then
        WarningCount = 0
    Else
        WarningCount = m_colWarnings.Count
    End If
End Property


'---------------------------------------------------------------------------------------
' Procedure : GenerateQdef
' Author    : Adam Waller
' Date      : 4/10/2026
' Purpose   : Generates .qdef text for LoadFromText.
'           :
'           : If blnDesignView is True and the query is designer-compatible, emits
'           : Design View format (Operation, InputTables, OutputColumns, Joins, etc.)
'           : plus the layout from dLayout. Otherwise emits SQL View format
'           : (dbMemo "SQL" = "...").
'           :
'           : dProperties: query properties (ReturnsRecords, ODBCTimeout, etc.)
'           : dColumns: column metadata (Name, AggregateType, ColumnWidth, etc.)
'           : dLayout: design layout from LvExtra parsing (or Nothing for SQL View)
'           : lngOptionFlag: JSON companion bits, used only to detect stale
'           : companions. Every SQL-representable modifier comes from the
'           : .sql, including Output All Fields (a bare `*` in the field
'           : list); a disagreeing OptionFlag is ignored and warned.
'---------------------------------------------------------------------------------------
'
Public Function GenerateQdef(blnDesignView As Boolean, _
                             dProperties As Dictionary, _
                             dColumns As Dictionary, _
                             Optional dLayout As Dictionary = Nothing, _
                             Optional lngOptionFlag As Long = -1) As String

    If DebugMode(True) Then On Error GoTo 0 Else On Error Resume Next

    Dim cOut As New clsConcat

    ReconcileOptionFlag lngOptionFlag

    If blnDesignView And m_blnDesignerCompatible Then
        EmitDesignViewQdef cOut, dProperties, dColumns, dLayout
    Else
        EmitSqlViewQdef cOut, dProperties, dColumns
    End If

    GenerateQdef = cOut.GetStr

CleanUp:
    CatchAny eelError, "Error generating qdef (DesignView=" & blnDesignView & "). " & SqlSnippet(), _
        ModuleName(Me) & ".GenerateQdef"

End Function


'---------------------------------------------------------------------------------------
' Procedure : ReconcileOptionFlag
' Author    : Adam Waller
' Date      : 9/8/2026
' Purpose   : SQL-derived modifiers are authoritative, so this never changes
'           : m_lngOption -- it only reports a companion that no longer
'           : matches its .sql. The comparison is symmetric: a bit the JSON
'           : claims and the SQL lacks, and a bit the SQL carries that the
'           : JSON dropped, are both stale companions.
'           : lngOptionFlag < 0 means the caller omitted the field, which is
'           : silent -- an absent OptionFlag makes no claim to contradict.
'---------------------------------------------------------------------------------------
'
Private Sub ReconcileOptionFlag(ByVal lngOptionFlag As Long)

    Dim lngSqlBits As Long
    Dim lngJsonBits As Long

    If lngOptionFlag < 0 Then Exit Sub

    lngSqlBits = m_lngOption And OPTION_BITS_FROM_SQL
    lngJsonBits = lngOptionFlag And OPTION_BITS_FROM_SQL

    ' A bare `SELECT *` sets bit 1 while storing no output columns. Access
    ' records that shape with Attribute 3 = 1, but exports omit the flag
    ' because the `*` already carries it, so both spellings agree here.
    If lngSqlBits <> lngJsonBits And IsImplicitOutputAllFields() Then
        lngSqlBits = lngSqlBits And Not 1
        lngJsonBits = lngJsonBits And Not 1
    End If

    If lngSqlBits <> lngJsonBits Then
        If m_colWarnings Is Nothing Then Set m_colWarnings = New Collection
        m_colWarnings.Add T("OptionFlag {0} disagrees with SQL modifiers {1}; using SQL", _
            var0:=CStr(lngJsonBits), var1:=CStr(lngSqlBits))
        Log.Add T("    OptionFlag {0} disagrees with SQL modifiers {1}; using SQL", _
            var0:=CStr(lngJsonBits), var1:=CStr(lngSqlBits))
    End If

End Sub


'---------------------------------------------------------------------------------------
' Procedure : IsImplicitOutputAllFields
' Author    : Adam Waller
' Date      : 9/9/2026
' Purpose   : True when bit 1 came from a bare `*` that is the entire field
'           : list, rather than from an explicit `*` alongside named output
'           : columns. UNION queries reuse bit 1 for UNION ALL and never
'           : populate output columns, so they are excluded.
'---------------------------------------------------------------------------------------
'
Private Function IsImplicitOutputAllFields() As Boolean
    If m_lngQueryType = 9 Then Exit Function
    If m_colOutputColumns Is Nothing Then Exit Function
    IsImplicitOutputAllFields = ((m_lngOption And 1) <> 0 And _
        m_colOutputColumns.Count = 0)
End Function


'---------------------------------------------------------------------------------------
' Procedure : ApplyOptionFlagToSql
' Author    : Adam Waller
' Date      : 9/8/2026
' Purpose   : Inject Attribute 3 modifiers that are missing from an Access
'           : SQL string, limited to what Jet can parse back. DISTINCT and
'           : TOP go only onto a SELECT-shaped statement (DISTINCTROW is
'           : also legal on UPDATE / DELETE); UNION vs UNION ALL is never
'           : rewritten, since that changes which rows the query returns;
'           : and Output All Fields is never injected, because the position
'           : of its bare `*` in the field list is not recoverable.
'---------------------------------------------------------------------------------------
'
Public Function ApplyOptionFlagToSql(ByVal strSql As String, ByVal lngOption As Long, _
    Optional ByVal lngTopN As Long = 0, Optional ByVal blnTopPercent As Boolean = False) As String

    If DebugMode(True) Then On Error GoTo 0 Else On Error Resume Next

    Dim strUpper As String
    Dim strWork As String

    ApplyOptionFlagToSql = strSql
    If Len(strSql) = 0 Then GoTo CleanUp
    If lngOption = 0 And lngTopN = 0 Then GoTo CleanUp

    strUpper = UCase$(NormalizeWhitespace(strSql))
    If IsDDLQuery(strUpper) Then GoTo CleanUp

    strWork = strSql
    If IsUnionQuery(strUpper) Then
        strWork = ApplyOwnerAccessOption(strWork, strUpper, lngOption)
    Else
        strWork = InjectDistinctAndTop(strWork, lngOption, lngTopN, blnTopPercent)
        strWork = ApplyOwnerAccessOption(strWork, strUpper, lngOption)
    End If
    ApplyOptionFlagToSql = strWork

CleanUp:
    CatchAny eelError, "Error applying option flag to SQL. " & SqlSnippet(), _
        ModuleName(Me) & ".ApplyOptionFlagToSql"
    If Len(ApplyOptionFlagToSql) = 0 Then ApplyOptionFlagToSql = strSql

End Function


'---------------------------------------------------------------------------------------
' Procedure : OptionBitsFromSql
' Author    : Adam Waller
' Date      : 9/8/2026
' Purpose   : Parse an Access SQL string and return the Attribute 3 mask
'           : implied by its modifiers. Uses a temporary composer so the
'           : caller's decomposed state is left unchanged.
'---------------------------------------------------------------------------------------
'
Public Function OptionBitsFromSql(ByVal strSql As String) As Long

    Dim cTemp As clsQueryComposer

    If DebugMode(True) Then On Error GoTo 0 Else On Error Resume Next

    Set cTemp = New clsQueryComposer
    cTemp.DecomposeSQL strSql
    OptionBitsFromSql = cTemp.ParsedOptionFlag

    CatchAny eelError, "Error reading option bits from SQL", _
        ModuleName(Me) & ".OptionBitsFromSql"

End Function


Private Function InjectDistinctAndTop(ByVal strSql As String, ByVal lngOption As Long, _
    ByVal lngTopN As Long, ByVal blnTopPercent As Boolean) As String

    Dim lngVerb As Long
    Dim strVerb As String
    Dim blnSelectShaped As Boolean
    Dim lngAfter As Long
    Dim lngDistinctPos As Long
    Dim lngTopPos As Long
    Dim strRest As String
    Dim blnHasDistinctRow As Boolean
    Dim blnHasDistinct As Boolean
    Dim blnHasTop As Boolean
    Dim strInsert As String

    InjectDistinctAndTop = strSql

    lngVerb = FindQueryVerb(strSql, strVerb, blnSelectShaped)
    If lngVerb = 0 Then Exit Function

    lngAfter = lngVerb + Len(strVerb)
    SkipSqlWhitespace strSql, lngAfter
    lngDistinctPos = lngAfter

    strRest = UCase$(Mid$(strSql, lngAfter))
    If StartsWithKeyword(strRest, "DISTINCTROW") Then
        blnHasDistinctRow = True
        lngAfter = lngAfter + Len("DISTINCTROW")
        SkipSqlWhitespace strSql, lngAfter
    ElseIf StartsWithKeyword(strRest, "DISTINCT") Then
        blnHasDistinct = True
        lngAfter = lngAfter + Len("DISTINCT")
        SkipSqlWhitespace strSql, lngAfter
    End If
    lngTopPos = lngAfter

    strRest = UCase$(Mid$(strSql, lngAfter))
    If StartsWithKeyword(strRest, "TOP") Then blnHasTop = True

    If Not blnHasDistinctRow And Not blnHasDistinct Then
        If (lngOption And 8) <> 0 Then
            strInsert = "DISTINCTROW "
        ElseIf (lngOption And 2) <> 0 And blnSelectShaped Then
            strInsert = "DISTINCT "
        End If
    End If

    ' Jet accepts TOP only on a SELECT-shaped statement. UPDATE and DELETE
    ' carry the bit in Attribute 3 without it ever being legal SQL text, so
    ' injecting it there would emit a .sql Access cannot parse back.
    If Not blnHasTop And blnSelectShaped And (lngOption And 16) <> 0 And lngTopN > 0 Then
        If blnHasDistinctRow Or blnHasDistinct Then
            ' TOP belongs after an existing DISTINCT / DISTINCTROW
            If blnTopPercent Or (lngOption And 32) <> 0 Then
                InjectDistinctAndTop = Left$(strSql, lngTopPos - 1) & _
                    "TOP " & CStr(lngTopN) & " PERCENT " & Mid$(strSql, lngTopPos)
            Else
                InjectDistinctAndTop = Left$(strSql, lngTopPos - 1) & _
                    "TOP " & CStr(lngTopN) & " " & Mid$(strSql, lngTopPos)
            End If
            If Len(strInsert) > 0 Then
                InjectDistinctAndTop = Left$(InjectDistinctAndTop, lngDistinctPos - 1) & _
                    strInsert & Mid$(InjectDistinctAndTop, lngDistinctPos)
            End If
            Exit Function
        Else
            If blnTopPercent Or (lngOption And 32) <> 0 Then
                strInsert = strInsert & "TOP " & CStr(lngTopN) & " PERCENT "
            Else
                strInsert = strInsert & "TOP " & CStr(lngTopN) & " "
            End If
        End If
    End If

    If Len(strInsert) > 0 Then
        InjectDistinctAndTop = Left$(strSql, lngDistinctPos - 1) & strInsert & Mid$(strSql, lngDistinctPos)
    End If

End Function


Private Function FindQueryVerb(ByVal strSql As String, ByRef strVerb As String, _
    ByRef blnSelectShaped As Boolean) As Long

    Dim strUpper As String
    Dim lngSelect As Long
    Dim lngUpdate As Long
    Dim lngDelete As Long
    Dim lngFirst As Long

    strUpper = UCase$(strSql)
    lngSelect = FindTopLevelWord(strUpper, "SELECT")
    lngUpdate = FindTopLevelWord(strUpper, "UPDATE")
    lngDelete = FindTopLevelWord(strUpper, "DELETE")

    ' The statement's first top-level query verb determines its shape. This
    ' still finds the SELECT in PARAMETERS / TRANSFORM / INSERT ... SELECT,
    ' while ignoring keywords inside literals and bracketed identifiers.
    If lngSelect > 0 Then
        lngFirst = lngSelect
        strVerb = "SELECT"
        blnSelectShaped = True
    End If
    If lngUpdate > 0 And (lngFirst = 0 Or lngUpdate < lngFirst) Then
        lngFirst = lngUpdate
        strVerb = "UPDATE"
        blnSelectShaped = False
    End If
    If lngDelete > 0 And (lngFirst = 0 Or lngDelete < lngFirst) Then
        lngFirst = lngDelete
        strVerb = "DELETE"
        blnSelectShaped = False
    End If

    FindQueryVerb = lngFirst

End Function


Private Function StartsWithKeyword(ByVal strUpper As String, ByVal strKeyword As String) As Boolean
    Dim strNext As String

    If Left$(strUpper, Len(strKeyword)) <> strKeyword Then Exit Function
    If Len(strUpper) = Len(strKeyword) Then
        StartsWithKeyword = True
        Exit Function
    End If
    strNext = Mid$(strUpper, Len(strKeyword) + 1, 1)
    StartsWithKeyword = (strNext = " " Or strNext = vbTab Or _
        strNext = vbCr Or strNext = vbLf Or strNext = "(")
End Function


Private Sub SkipSqlWhitespace(ByVal strSql As String, ByRef lngPos As Long)
    Do While lngPos <= Len(strSql)
        Select Case Mid$(strSql, lngPos, 1)
            Case " ", vbTab, vbCr, vbLf
                lngPos = lngPos + 1
            Case Else
                Exit Do
        End Select
    Loop
End Sub


' strUpperNorm is strSql uppercased with whitespace collapsed, so the clause is
' recognized however Access wrapped it across lines. The presence test is
' syntax-aware because the phrase is legal inside a literal or a field name,
' where it is data rather than the query's own OWNERACCESS clause.
Private Function ApplyOwnerAccessOption(ByVal strSql As String, ByVal strUpperNorm As String, _
    ByVal lngOption As Long) As String

    Dim strWork As String

    ApplyOwnerAccessOption = strSql
    If (lngOption And 4) = 0 Then Exit Function
    If FindTopLevelWord(strUpperNorm, "WITH OWNERACCESS OPTION") > 0 Then Exit Function

    strWork = RTrim$(strSql)
    Do While Right$(strWork, 1) = ";"
        strWork = RTrim$(Left$(strWork, Len(strWork) - 1))
    Loop
    ApplyOwnerAccessOption = strWork & vbCrLf & "WITH OWNERACCESS OPTION;" & vbCrLf
End Function


'=======================================================================================
' PRIVATE: SQL Reconstruction helpers
'=======================================================================================

Private Sub BuildFieldList(cSql As clsConcat, colFields As Collection, _
    Optional ByVal blnDefaultStarWhenEmpty As Boolean = False)
    ' Access stores `SELECT * FROM ...` (and `DELETE FROM ...`) queries with
    ' zero Attribute=6 rows in MSysQueries. When no output columns are
    ' provided AND the query has a FROM source, emit `*` to match Access's
    ' canonical SELECT * / DELETE * rendering. Callers pass
    ' blnDefaultStarWhenEmpty=True only when there is at least one input
    ' table or join -- pure no-table queries (e.g. `SELECT FROM ;`) keep
    ' the empty field list.
    If colFields.Count = 0 Then
        If blnDefaultStarWhenEmpty Then cSql.Add "*"
        Exit Sub
    End If

    Dim lngF As Long
    Dim dFld As Dictionary
    For lngF = 1 To colFields.Count
        If lngF > 1 Then cSql.Add ", "
        Set dFld = colFields(lngF)
        cSql.Add CStr(dFld("expression"))
        If Len(dFld("alias")) > 0 Then
            cSql.Add " AS " & BracketIfNeeded(CStr(dFld("alias")))
        End If
    Next lngF
End Sub


Private Function HasAppendValuesFields(colFields As Collection) As Boolean
    Dim dFld As Dictionary
    For Each dFld In colFields
        If CLng(dFld("flag")) = -32768 Then
            HasAppendValuesFields = True
            Exit Function
        End If
    Next dFld
End Function


Private Sub BuildUpdateSetClause(cSql As clsConcat, colFields As Collection)
    Dim lngF As Long
    Dim dFld As Dictionary
    For lngF = 1 To colFields.Count
        If lngF > 1 Then cSql.Add ", "
        Set dFld = colFields(lngF)
        cSql.Add m_syntax.FormatSetTarget(CStr(dFld("targetName")), _
            Options.ExportFormatVersion >= EFV_5_2_0)
        cSql.Add " = " & CStr(dFld("expression"))
    Next lngF
End Sub


Private Sub AppendOrderByClause(cSql As clsConcat, colOrder As Collection)
    If colOrder.Count = 0 Then Exit Sub

    cSql.Add vbCrLf & "ORDER BY "
    Dim lngO As Long
    For lngO = 1 To colOrder.Count
        If lngO > 1 Then cSql.Add ", "
        cSql.Add CStr(colOrder(lngO)("expression"))
        If colOrder(lngO)("descending") Then cSql.Add " DESC"
    Next lngO
End Sub


Private Sub AppendExternalDatabaseTarget(cSql As clsConcat, ByVal strDatabase As String, _
    ByVal strConnect As String)
    If Len(strDatabase) = 0 And Len(strConnect) = 0 Then Exit Sub
    cSql.Add " IN '" & Replace$(strDatabase, "'", "''") & "'"
    If Len(strConnect) > 0 Then cSql.Add " [" & strConnect & "]"
End Sub


Private Sub AppendParameterDeclaration(ByRef strParams As String, ByVal strExpression As String, _
    ByVal strName As String, ByVal lngFlag As Long)

    Dim strParam As String
    Dim strType As String

    If Len(strExpression) > 0 Then
        strParam = strExpression
    ElseIf Len(strName) > 0 Then
        ' Access stores parameter names as authored, so the wider designer word
        ' list would re-bracket a name that was declared bare.
        strParam = m_syntax.BracketIfNeeded(strName)
        strType = ParameterTypeSql(lngFlag)
        If Len(strType) > 0 Then strParam = strParam & " " & strType
    End If

    If Len(strParam) = 0 Then Exit Sub
    If Len(strParams) > 0 Then strParams = strParams & ", "
    strParams = strParams & strParam
End Sub


'---------------------------------------------------------------------------------------
' Procedure : EnsureParameterTypeTables
' Author    : Adam Waller
' Date      : 8/11/2026
' Purpose   : Build the lookup tables translating between a DAO data type and the type
'             keyword used in a SQL PARAMETERS clause.
'           : Both directions are generated from one list so they cannot drift. The
'             canonical keyword is the one we emit; the trailing aliases are only accepted
'             on the way back in. Where two DAO types claim the same keyword, the first
'             registration wins the reverse lookup.
'           : The keywords were verified against the ACE parser rather than assumed.
'             Several plausible spellings are rejected outright with error 3139 --
'             "Boolean", "Memo", "OLEObject" and "Decimal" among them -- so those are
'             import-only aliases that must never be emitted. Note also that a BigInt
'             parameter reports as dbNumeric, not dbBigInt, and that "Value" is simply a
'             spelling of dbText.
'---------------------------------------------------------------------------------------
'
Private Sub EnsureParameterTypeTables()

    If Not m_dParamTypes Is Nothing Then Exit Sub

    Set m_dParamTypes = New Dictionary
    Set m_dParamFlags = New Dictionary

    AddParameterType dbBoolean, "Bit", "yesno", "logical", "boolean"
    AddParameterType dbByte, "Byte"
    AddParameterType dbInteger, "Short", "smallint"
    AddParameterType dbLong, "Long", "integer", "int", "longinteger", "counter"
    AddParameterType dbCurrency, "Currency", "money"
    AddParameterType dbSingle, "Single", "ieeesingle", "real"
    AddParameterType dbDouble, "Double", "ieeedouble", "float", "number", "numeric"
    AddParameterType dbDate, "DateTime", "date", "time"
    AddParameterType dbBinary, "Binary", "varbinary"
    AddParameterType dbText, "Text ( 255 )", "char", "varchar", "string", "shorttext", "value"
    AddParameterType dbLongBinary, "LongBinary", "oleobject", "image"
    AddParameterType dbMemo, "LongText", "memo", "note"
    AddParameterType dbGUID, "GUID", "replicationid"
    AddParameterType dbNumeric, "BigInt", "largeint"

    ' Types Access will not parse in a PARAMETERS clause, kept so that a flag arriving
    ' from an older export or a hand-edited file still resolves to something.
    AddParameterType dbBigInt, "BigInt"
    AddParameterType dbDecimal, "Decimal"
    AddParameterType PARAM_TYPE_UNTYPED, "Value"

End Sub


Private Sub AddParameterType(ByVal lngType As Long, ByVal strCanonical As String, _
    ParamArray varAliases() As Variant)

    Dim varAlias As Variant

    m_dParamTypes(lngType) = strCanonical
    RegisterParameterKeyword ParameterTypeKey(strCanonical), lngType
    For Each varAlias In varAliases
        RegisterParameterKeyword ParameterTypeKey(CStr(varAlias)), lngType
    Next varAlias

End Sub


Private Sub RegisterParameterKeyword(ByVal strKey As String, ByVal lngType As Long)
    If Len(strKey) = 0 Then Exit Sub
    If Not m_dParamFlags.Exists(strKey) Then m_dParamFlags(strKey) = lngType
End Sub


Private Function ParameterTypeKey(ByVal strType As String) As String
    ' Normalize a type keyword for lookup: drop any size specifier "( n )", remove
    ' internal spaces, and lower-case it.
    Dim lngParen As Long

    strType = Trim$(strType)
    lngParen = InStr(1, strType, "(")
    If lngParen > 0 Then strType = Left$(strType, lngParen - 1)
    ParameterTypeKey = LCase$(Replace$(Trim$(strType), " ", vbNullString))

End Function


Private Function ParameterTypeSql(ByVal lngFlag As Long) As String
    EnsureParameterTypeTables
    If m_dParamTypes.Exists(lngFlag) Then ParameterTypeSql = m_dParamTypes(lngFlag)
End Function


Private Function ParameterFlagFromType(ByVal strType As String) As Long

    Dim strKey As String

    EnsureParameterTypeTables
    strKey = ParameterTypeKey(strType)

    ' No type given at all; Access records these as text.
    If Len(strKey) = 0 Then
        ParameterFlagFromType = PARAM_TYPE_UNTYPED
        Exit Function
    End If

    If m_dParamFlags.Exists(strKey) Then
        ParameterFlagFromType = m_dParamFlags(strKey)
    Else
        ParameterFlagFromType = PARAM_TYPE_UNTYPED
        AddBuilderWarning "Unrecognized parameter type '" & Trim$(strType) & _
            "'; defaulting to Value (flag 0). " & SqlSnippet(), _
            ModuleName(Me) & ".ParameterFlagFromType"
    End If

End Function


Private Sub SplitParameterToken(ByVal strToken As String, _
    ByRef strName As String, ByRef strType As String)
    ' Split one parameter declaration ("[Enter ID] Long" or "SKU Text ( 255 )")
    ' into its name (verbatim -- brackets preserved as authored) and type text.
    Dim lngClose As Long
    Dim lngSpace As Long

    strName = vbNullString
    strType = vbNullString
    strToken = Trim$(strToken)
    If Len(strToken) = 0 Then Exit Sub

    If Left$(strToken, 1) = "[" Then
        lngClose = InStr(1, strToken, "]")
        If lngClose > 0 Then
            strName = Left$(strToken, lngClose)
            strType = Trim$(Mid$(strToken, lngClose + 1))
        Else
            strName = strToken
        End If
    Else
        lngSpace = InStr(1, strToken, " ")
        If lngSpace > 0 Then
            strName = Left$(strToken, lngSpace - 1)
            strType = Trim$(Mid$(strToken, lngSpace + 1))
        Else
            strName = strToken
        End If
    End If
End Sub


'---------------------------------------------------------------------------------------
' Procedure : EmitParameters
' Author    : Adam Waller
' Date      : 8/11/2026
' Purpose   : Emit the Design View "Begin Parameters" block holding the query's declared
'             parameters (MSysQueries Attribute 2).
'           : Access writes all parameters as repeating Name/Flag pairs inside a single
'             block -- not one block per parameter -- and Flag is the DAO data type
'             constant. A parameter's size specifier (e.g. "Text ( 255 )") is not
'             represented here; it survives only in the SQL PARAMETERS clause.
'---------------------------------------------------------------------------------------
'
Private Sub EmitParameters(cOut As clsConcat)

    Dim dParam As Dictionary

    If DebugMode(True) Then On Error GoTo 0 Else On Error Resume Next

    If m_colParameters.Count = 0 Then GoTo CleanUp

    cOut.Add "Begin Parameters", vbCrLf
    For Each dParam In m_colParameters
        cOut.Add "    Name =""" & CStr(dParam("name")) & """", vbCrLf
        cOut.Add "    Flag =" & CStr(dParam("flag")), vbCrLf
    Next dParam
    cOut.Add "End", vbCrLf

CleanUp:
    CatchAny eelError, "Error emitting parameters block. " & SqlSnippet(), _
        ModuleName(Me) & ".EmitParameters"

End Sub


Private Sub BuildFromClause(cSql As clsConcat, colTables As Collection, colJoins As Collection)

    If DebugMode(True) Then On Error GoTo 0 Else On Error Resume Next

    Dim lngJ As Long
    Dim dJn As Dictionary
    Dim strJoinType As String
    Dim dTbl As Dictionary

    If colJoins.Count = 0 Then
        ' No joins -- list tables comma-separated (cartesian product)
        Dim lngT As Long
        For lngT = 1 To colTables.Count
            If lngT > 1 Then cSql.Add ", "
            Set dTbl = colTables(lngT)
            cSql.Add FormatInputTableName(dTbl)
            If Len(dTbl("alias")) > 0 Then
                cSql.Add " AS " & BracketIfNeeded(CStr(dTbl("alias")))
            End If
        Next lngT
    Else
        ' Consolidate multi-condition joins: Access stores each ON condition
        ' as a separate Attribute 7 row with potentially swapped Name1/Name2.
        Dim colConsolidated As Collection
        Set colConsolidated = ConsolidateJoins(colJoins)

        ' Legacy fallback: retained for diagnostics/fallback only. The primary
        ' path below builds a component-preserving join forest from the ordered
        ' Attribute 7 rows.
        Dim colOrdered As Collection
        Set colOrdered = Nothing

        ' Build table alias lookup for proper FROM clause formatting
        Dim dTableLookup As Dictionary
        Set dTableLookup = New Dictionary
        For Each dTbl In colTables
            Dim strRef As String
            If Len(dTbl("alias")) > 0 Then
                strRef = CStr(dTbl("alias"))
                If Not dTableLookup.Exists(strRef) Then
                    dTableLookup.Add strRef, FormatInputTableName(dTbl) & " AS " & BracketIfNeeded(strRef)
                End If
            Else
                strRef = CStr(dTbl("name"))
                If Not dTableLookup.Exists(strRef) Then
                    dTableLookup.Add strRef, FormatInputTableName(dTbl)
                End If
            End If
        Next dTbl

        Dim strJoinForest As String
        strJoinForest = BuildJoinForestSql(colConsolidated, colTables, dTableLookup)
        If Len(strJoinForest) > 0 Then
            cSql.Add strJoinForest
            GoTo CleanUp
        End If

        ' Defensive guard: if BuildJoinChain returned Nothing (its own
        ' cleanup errored in release mode) or an empty collection (cyclic
        ' graph plus a failed cleanup), fall back to a comma-separated
        ' table list so the FROM clause is at least syntactically valid.
        ' The original join conditions are lost in this branch -- callers
        ' must check the log.
        If colOrdered Is Nothing Then
            AddBuilderWarning "BuildJoinChain returned Nothing; falling " & _
                "back to cartesian table list. " & SqlSnippet(), _
                ModuleName(Me) & ".BuildFromClause"
            Set colOrdered = New Collection
        End If
        If colOrdered.Count = 0 Then
            AddBuilderWarning "Empty ordered join chain; falling back " & _
                "to cartesian table list. " & SqlSnippet(), _
                ModuleName(Me) & ".BuildFromClause"
            Dim lngTF As Long
            For lngTF = 1 To colTables.Count
                If lngTF > 1 Then cSql.Add ", "
                Set dTbl = colTables(lngTF)
                cSql.Add FormatInputTableName(dTbl)
                If Len(dTbl("alias")) > 0 Then
                    cSql.Add " AS " & BracketIfNeeded(CStr(dTbl("alias")))
                End If
            Next lngTF
            GoTo CleanUp
        End If

        ' Sequential accumulation: process the ordered joins one at a time,
        ' building the FROM clause string. Left-nests all join types.
        ' For wasRight joins, restores RIGHT JOIN syntax by placing the new
        ' table on the left and the accumulated subtree as the right operand.
        '
        ' Track which tables are already in strAccum (dInAccum). When a join's
        ' leftTable is new but rightTable is already in the accum (e.g. a join
        ' from a separate subtree that connects via a shared table), invert the
        ' join: put the new table on the left of the JOIN and the accum on the
        ' right. Without inversion the FROM clause would reference an undefined
        ' table on the ON side.
        '
        ' Use a multi-pass loop so colOrdered ordering doesn't matter -- joins
        ' that can't attach this pass (neither table in accum) get deferred to
        ' the next pass. Loop terminates when no more joins can attach.
        Dim strAccum As String
        Dim strRootRef As String
        strRootRef = CStr(colOrdered(1)("leftTable"))
        If dTableLookup.Exists(strRootRef) Then
            strAccum = CStr(dTableLookup(strRootRef))
        Else
            strAccum = BracketIfNeeded(strRootRef)
        End If

        Dim dInAccum As Dictionary
        Set dInAccum = New Dictionary
        dInAccum.Add strRootRef, True

        Dim colPending As Collection
        Set colPending = New Collection
        For lngJ = 1 To colOrdered.Count
            colPending.Add colOrdered(lngJ)
        Next lngJ

        Dim blnHasJoins As Boolean
        blnHasJoins = False

        Dim blnProgress As Boolean
        Do
            blnProgress = False

            Dim colNextPending As Collection
            Set colNextPending = New Collection

            Dim lngP As Long
            For lngP = 1 To colPending.Count
                Set dJn = colPending(lngP)

                Dim strLeftRef As String
                Dim strRightRef As String
                Dim strTableName As String
                Dim blnLeftIn As Boolean
                Dim blnRightIn As Boolean

                strLeftRef = CStr(dJn("leftTable"))
                strRightRef = CStr(dJn("rightTable"))
                blnLeftIn = dInAccum.Exists(strLeftRef)
                blnRightIn = dInAccum.Exists(strRightRef)

                If blnLeftIn And blnRightIn Then
                    ' Both tables already in accum: secondary ON condition that
                    ' ConsolidateJoins didn't merge. This should be rare after
                    ' Phase 2 expansion. Log a warning so we can investigate
                    ' any remaining cases.
                    AddBuilderWarning "Both join tables already in FROM " & _
                        "clause; condition not merged. left=" & strLeftRef & _
                        " right=" & strRightRef & " expr=" & _
                        CStr(dJn("expression")) & ". " & SqlSnippet(), _
                        ModuleName(Me) & ".BuildFromClause"
                    blnProgress = True
                ElseIf blnLeftIn Then
                    ' Forward join: accum on left, new (right) table on right.
                    Select Case CLng(dJn("flag"))
                        Case 1: strJoinType = " INNER JOIN "
                        Case 2: strJoinType = " LEFT JOIN "
                        Case 3: strJoinType = " RIGHT JOIN "
                        Case Else: strJoinType = " INNER JOIN "
                    End Select
                    If dTableLookup.Exists(strRightRef) Then
                        strTableName = CStr(dTableLookup(strRightRef))
                    Else
                        strTableName = BracketIfNeeded(strRightRef)
                    End If
                    If blnHasJoins Then
                        strAccum = "(" & strAccum & ")" & strJoinType & strTableName & _
                            " ON " & CStr(dJn("expression"))
                    Else
                        strAccum = strAccum & strJoinType & strTableName & _
                            " ON " & CStr(dJn("expression"))
                    End If
                    dInAccum.Add strRightRef, True
                    blnHasJoins = True
                    blnProgress = True
                ElseIf blnRightIn Then
                    ' Inverted join: new (left) table on left, accum on right.
                    ' This handles connecting joins from the disconnected-
                    ' component fallback in BuildJoinChain. The join type stays
                    ' the same -- the accum just expands the rightTable into a
                    ' larger subtree on the right side of the JOIN.
                    Select Case CLng(dJn("flag"))
                        Case 1: strJoinType = " INNER JOIN "
                        Case 2: strJoinType = " LEFT JOIN "
                        Case 3: strJoinType = " RIGHT JOIN "
                        Case Else: strJoinType = " INNER JOIN "
                    End Select
                    If dTableLookup.Exists(strLeftRef) Then
                        strTableName = CStr(dTableLookup(strLeftRef))
                    Else
                        strTableName = BracketIfNeeded(strLeftRef)
                    End If
                    If blnHasJoins Then
                        strAccum = strTableName & strJoinType & "(" & strAccum & _
                            ") ON " & CStr(dJn("expression"))
                    Else
                        strAccum = strTableName & strJoinType & strAccum & _
                            " ON " & CStr(dJn("expression"))
                    End If
                    dInAccum.Add strLeftRef, True
                    blnHasJoins = True
                    blnProgress = True
                Else
                    ' Neither in accum -- defer to next pass; another join may
                    ' bring one of these tables into the accum first.
                    colNextPending.Add dJn
                End If
            Next lngP

            Set colPending = colNextPending
        Loop While blnProgress And colPending.Count > 0

        ' Stranded joins: remaining pending joins represent a fully separate
        ' component (no shared table with the main tree). Append the missing
        ' tables comma-separated so the FROM clause stays syntactically valid
        ' (cartesian product). The ON conditions for stranded joins are LOST
        ' here -- callers must check the warning log. Rare in practice and
        ' indicates a structurally odd query that the multi-pass attachment
        ' loop couldn't merge.
        If colPending.Count > 0 Then
            Dim dStrandedTables As Dictionary
            Set dStrandedTables = New Dictionary
            Dim dStranded As Dictionary
            For Each dStranded In colPending
                Dim strSL As String
                Dim strSR As String
                strSL = CStr(dStranded("leftTable"))
                strSR = CStr(dStranded("rightTable"))
                If Not dInAccum.Exists(strSL) And Not dStrandedTables.Exists(strSL) Then
                    dStrandedTables.Add strSL, True
                End If
                If Not dInAccum.Exists(strSR) And Not dStrandedTables.Exists(strSR) Then
                    dStrandedTables.Add strSR, True
                End If
            Next dStranded

            Dim varST As Variant
            For Each varST In dStrandedTables.Keys
                If dTableLookup.Exists(CStr(varST)) Then
                    strAccum = strAccum & ", " & CStr(dTableLookup(CStr(varST)))
                Else
                    strAccum = strAccum & ", " & BracketIfNeeded(CStr(varST))
                End If
            Next varST

            AddBuilderWarning colPending.Count & " disconnected join(s) " & _
                "could not be attached; appended " & dStrandedTables.Count & _
                " stranded table(s) cartesian-style. " & SqlSnippet(), _
                ModuleName(Me) & ".BuildFromClause"
        End If

        ' Disconnected tables: tables in the FROM clause that don't
        ' participate in any join (cartesian product with the joined group).
        ' These appear as entries in colTables whose name/alias is not in
        ' dInAccum. Wrap the join tree in parens and append them comma-
        ' separated to produce valid Access SQL: (A JOIN B ON ...), C
        Dim lngDT As Long
        Dim strDTRef As String
        Dim blnHasDisconnected As Boolean
        blnHasDisconnected = False
        For lngDT = 1 To colTables.Count
            Set dTbl = colTables(lngDT)
            If Len(dTbl("alias")) > 0 Then
                strDTRef = CStr(dTbl("alias"))
            Else
                strDTRef = CStr(dTbl("name"))
            End If
            If Not dInAccum.Exists(strDTRef) Then
                If Not blnHasDisconnected Then
                    ' First disconnected table: wrap the existing join tree
                    cSql.Add "(" & strAccum & "), "
                    blnHasDisconnected = True
                Else
                    cSql.Add ", "
                End If
                If dTableLookup.Exists(strDTRef) Then
                    cSql.Add CStr(dTableLookup(strDTRef))
                Else
                    cSql.Add BracketIfNeeded(strDTRef)
                End If
            End If
        Next lngDT
        If blnHasDisconnected Then
            ' Already emitted via cSql.Add above
        Else
            cSql.Add strAccum
        End If
    End If

CleanUp:
    CatchAny eelError, "Error building FROM clause. " & SqlSnippet(), _
        ModuleName(Me) & ".BuildFromClause"
End Sub


Private Function BuildJoinForestSql(colJoins As Collection, colTables As Collection, _
    dTableLookup As Dictionary) As String

    If DebugMode(True) Then On Error GoTo 0 Else On Error Resume Next

    Dim colComponents As Collection
    Set colComponents = New Collection

    Dim dRefToComponent As Dictionary
    Set dRefToComponent = New Dictionary

    Dim dJn As Dictionary
    Dim strLeftRef As String
    Dim strRightRef As String
    Dim dLeftComp As Dictionary
    Dim dRightComp As Dictionary

    For Each dJn In colJoins
        strLeftRef = CStr(dJn("leftTable"))
        strRightRef = CStr(dJn("rightTable"))

        Set dLeftComp = ComponentForRef(dRefToComponent, strLeftRef)
        Set dRightComp = ComponentForRef(dRefToComponent, strRightRef)

        If dLeftComp Is Nothing And dRightComp Is Nothing Then
            Set dLeftComp = NewJoinComponent(strLeftRef, dTableLookup)
            colComponents.Add dLeftComp
            dRefToComponent.Add strLeftRef, dLeftComp
            AttachNewRightTable dLeftComp, strRightRef, dJn, dTableLookup, dRefToComponent
        ElseIf dLeftComp Is Nothing Then
            AttachNewLeftTable dRightComp, strLeftRef, dJn, dTableLookup, dRefToComponent
        ElseIf dRightComp Is Nothing Then
            AttachNewRightTable dLeftComp, strRightRef, dJn, dTableLookup, dRefToComponent
        ElseIf dLeftComp Is dRightComp Then
            AddBuilderWarning "Both join tables already in FROM clause; " & _
                "condition not merged. left=" & strLeftRef & _
                " right=" & strRightRef & " expr=" & CStr(dJn("expression")) & _
                ". " & SqlSnippet(), ModuleName(Me) & ".BuildJoinForestSql"
        Else
            MergeJoinComponents dLeftComp, dRightComp, dJn, dRefToComponent
        End If
    Next dJn

    Dim strResult As String
    Dim dComp As Dictionary
    For Each dComp In colComponents
        If CBool(dComp("active")) Then
            If Len(strResult) > 0 Then strResult = strResult & ", "
            strResult = strResult & CStr(dComp("sql"))
        End If
    Next dComp

    ' From export format 5.2.0, tables outside every join come first, in stored
    ' order, and the join groups follow unwrapped: FROM X, A INNER JOIN B ON ...
    ' That is how Access writes it. Earlier formats append them after the
    ' parenthesized join groups.
    Dim blnUnjoinedFirst As Boolean
    blnUnjoinedFirst = (Options.ExportFormatVersion >= EFV_5_2_0)

    Dim dTbl As Dictionary
    Dim strRef As String
    Dim strUnjoined As String
    Dim blnWrappedForDisconnected As Boolean
    For Each dTbl In colTables
        If Len(dTbl("alias")) > 0 Then
            strRef = CStr(dTbl("alias"))
        Else
            strRef = CStr(dTbl("name"))
        End If
        If Not dRefToComponent.Exists(strRef) Then
            If blnUnjoinedFirst Then
                If Len(strUnjoined) > 0 Then strUnjoined = strUnjoined & ", "
                strUnjoined = strUnjoined & InputTableSql(strRef, dTableLookup)
            Else
                If Len(strResult) > 0 Then
                    If Not blnWrappedForDisconnected Then
                        strResult = "(" & strResult & ")"
                        blnWrappedForDisconnected = True
                    End If
                    strResult = strResult & ", "
                End If
                strResult = strResult & InputTableSql(strRef, dTableLookup)
            End If
        End If
    Next dTbl

    If Len(strUnjoined) > 0 Then
        If Len(strResult) > 0 Then
            strResult = strUnjoined & ", " & strResult
        Else
            strResult = strUnjoined
        End If
    End If

    BuildJoinForestSql = strResult

    CatchAny eelError, "Error building join forest. " & SqlSnippet(), _
        ModuleName(Me) & ".BuildJoinForestSql"
End Function


Private Function ComponentForRef(dRefToComponent As Dictionary, ByVal strRef As String) As Dictionary
    If dRefToComponent.Exists(strRef) Then
        Set ComponentForRef = dRefToComponent(strRef)
    End If
End Function


Private Function NewJoinComponent(ByVal strRef As String, dTableLookup As Dictionary) As Dictionary
    Dim dComp As Dictionary
    Set dComp = New Dictionary
    dComp.Add "sql", InputTableSql(strRef, dTableLookup)
    dComp.Add "hasJoin", False
    dComp.Add "active", True

    Dim dRefs As Dictionary
    Set dRefs = New Dictionary
    dRefs.Add strRef, True
    dComp.Add "refs", dRefs

    Set NewJoinComponent = dComp
End Function


Private Sub AttachNewRightTable(dComp As Dictionary, ByVal strRightRef As String, _
    dJoin As Dictionary, dTableLookup As Dictionary, dRefToComponent As Dictionary)

    dComp("sql") = JoinedSql(CStr(dComp("sql")), CBool(dComp("hasJoin")), _
        InputTableSql(strRightRef, dTableLookup), False, CLng(dJoin("flag")), _
        CStr(dJoin("expression")))
    dComp("hasJoin") = True
    dComp("refs").Add strRightRef, True
    dRefToComponent.Add strRightRef, dComp
End Sub


Private Sub AttachNewLeftTable(dComp As Dictionary, ByVal strLeftRef As String, _
    dJoin As Dictionary, dTableLookup As Dictionary, dRefToComponent As Dictionary)

    dComp("sql") = JoinedSql(InputTableSql(strLeftRef, dTableLookup), False, _
        CStr(dComp("sql")), CBool(dComp("hasJoin")), CLng(dJoin("flag")), _
        CStr(dJoin("expression")))
    dComp("hasJoin") = True
    dComp("refs").Add strLeftRef, True
    dRefToComponent.Add strLeftRef, dComp
End Sub


Private Sub MergeJoinComponents(dLeftComp As Dictionary, dRightComp As Dictionary, _
    dJoin As Dictionary, dRefToComponent As Dictionary)

    dLeftComp("sql") = JoinedSql(CStr(dLeftComp("sql")), CBool(dLeftComp("hasJoin")), _
        CStr(dRightComp("sql")), CBool(dRightComp("hasJoin")), _
        CLng(dJoin("flag")), CStr(dJoin("expression")))
    dLeftComp("hasJoin") = True

    Dim varRef As Variant
    For Each varRef In dRightComp("refs").Keys
        If Not dLeftComp("refs").Exists(CStr(varRef)) Then
            dLeftComp("refs").Add CStr(varRef), True
        End If
        If dRefToComponent.Exists(CStr(varRef)) Then dRefToComponent.Remove CStr(varRef)
        dRefToComponent.Add CStr(varRef), dLeftComp
    Next varRef
    dRightComp("active") = False
End Sub


Private Function JoinedSql(ByVal strLeftSql As String, ByVal blnLeftHasJoin As Boolean, _
    ByVal strRightSql As String, ByVal blnRightHasJoin As Boolean, _
    ByVal lngFlag As Long, ByVal strExpression As String) As String

    JoinedSql = JoinOperandSql(strLeftSql, blnLeftHasJoin) & JoinKeyword(lngFlag) & _
        JoinOperandSql(strRightSql, blnRightHasJoin) & " ON " & strExpression
End Function


Private Function JoinOperandSql(ByVal strSql As String, ByVal blnHasJoin As Boolean) As String
    If blnHasJoin Then
        JoinOperandSql = "(" & strSql & ")"
    Else
        JoinOperandSql = strSql
    End If
End Function


Private Function JoinKeyword(ByVal lngFlag As Long) As String
    Select Case lngFlag
        Case 1: JoinKeyword = " INNER JOIN "
        Case 2: JoinKeyword = " LEFT JOIN "
        Case 3: JoinKeyword = " RIGHT JOIN "
        Case Else: JoinKeyword = " INNER JOIN "
    End Select
End Function


Private Function InputTableSql(ByVal strRef As String, dTableLookup As Dictionary) As String
    If dTableLookup.Exists(strRef) Then
        InputTableSql = CStr(dTableLookup(strRef))
    Else
        AddBuilderWarning "Join reference '" & strRef & "' not found in FROM " & _
            "table list; query may have corrupted MSysQueries storage. " & SqlSnippet(), _
            ModuleName(Me) & ".InputTableSql"
        InputTableSql = BracketIfNeeded(strRef)
    End If
End Function


Private Function ConsolidateJoins(colRawJoins As Collection) As Collection

    If DebugMode(True) Then On Error GoTo 0 Else On Error Resume Next

    ' Access stores each ON condition as a separate Attribute 7 row.
    ' Two issues can create invalid join graphs:
    '
    ' 1) Swapped Name1/Name2: ON (A.x = B.y) AND (B.z = A.w) produces
    '    rows with Name1/Name2 flipped based on expression column order.
    '    These share the same table pair and are grouped in Phase 1.
    '
    ' 2) Cross-table ON conditions: a single JOIN can have ON conditions
    '    referencing previously-joined tables, producing rows with DIFFERENT
    '    table pairs that create graph cycles. These are detected via
    '    Union-Find in Phase 2 and merged into the appropriate primary join.
    '
    ' NOTE: Phase 1 uses the first row's direction as the canonical left/right
    ' for each table pair. If MSysQueries row order is non-deterministic for
    ' multi-condition joins, the direction could vary between runs. If this
    ' causes issues, add a deterministic normalization rule (e.g. alphabetically
    ' lower table is always leftTable) after Phase 1.

    ' --- Phase 1: Group rows with the same (normalized) table pair ---
    Dim colGrouped As Collection
    Set colGrouped = New Collection

    Dim dGroupIndex As Dictionary
    Set dGroupIndex = New Dictionary

    Dim dJn As Dictionary
    Dim strLeft As String
    Dim strRight As String
    Dim strKey As String

    For Each dJn In colRawJoins
        strLeft = CStr(dJn("leftTable"))
        strRight = CStr(dJn("rightTable"))

        ' Normalize key: alphabetically lower name first
        If StrComp(strLeft, strRight, vbTextCompare) <= 0 Then
            strKey = strLeft & vbNullChar & strRight
        Else
            strKey = strRight & vbNullChar & strLeft
        End If

        If dGroupIndex.Exists(strKey) Then
            Dim dExisting As Dictionary
            Set dExisting = colGrouped(CLng(dGroupIndex(strKey)))
            dExisting("expression") = CStr(dExisting("expression")) & _
                ") AND (" & CStr(dJn("expression"))
            dExisting("merged") = True
        Else
            Dim dNew As Dictionary
            Set dNew = New Dictionary
            dNew.Add "leftTable", strLeft
            dNew.Add "rightTable", strRight
            dNew.Add "expression", CStr(dJn("expression"))
            dNew.Add "flag", CLng(dJn("flag"))
            colGrouped.Add dNew
            dGroupIndex.Add strKey, colGrouped.Count
        End If
    Next dJn

    ' Access's SQL View reads each top-level AND term of an ON as one join
    ' condition, and each term must name one table from each side: it rejects
    ' `ON (a.x = b.x) AND (b.y > 0)` with error 3296 but accepts
    ' `ON ((a.x = b.x) AND (b.y > 0))`. QueryDefs.SQL leaves the outer pair
    ' out. At 5.2.0, enclose each table pair's conditions as one term here;
    ' conditions on other pairs join below as separate terms, because one
    ' term naming two tables on the same side fails just the same.
    Dim blnGroupPairs As Boolean
    blnGroupPairs = (Options.ExportFormatVersion >= EFV_5_2_0)
    If blnGroupPairs Then
        For Each dJn In colGrouped
            If dJn.Exists("merged") Then
                dJn("expression") = "((" & CStr(dJn("expression")) & "))"
                dJn.Remove "merged"
            Else
                dJn("expression") = EncloseCompoundCondition(CStr(dJn("expression")))
            End If
        Next dJn
    End If

    ' --- Phase 2: Detect secondary conditions via Union-Find ---
    ' An edge where both endpoints are already connected is a secondary
    ' ON condition (it would create a cycle). Merge it immediately into
    ' the deepest primary join seen so far that shares one of its tables.
    '
    ' INVARIANT: Do this during the ordered walk, not after collecting all
    ' primary joins. SEC showed that deferring secondaries lets a later join
    ' steal a cross-subtree predicate simply because it shares the root table:
    ' (A JOIN (B JOIN C) ON A.x=B.x AND A.y=C.y) JOIN D ON A.z=D.z
    ' must attach A.x=B.x to the join with the B/C subtree, not to the later
    ' D join.
    Dim colPrimary As Collection
    Set colPrimary = New Collection
    Dim dUFParent As Dictionary
    Set dUFParent = New Dictionary
    Dim dSeenRef As Dictionary
    Set dSeenRef = New Dictionary
    Dim dIntroJoin As Dictionary
    Set dIntroJoin = New Dictionary
    Dim dIntroOrder As Dictionary
    Set dIntroOrder = New Dictionary

    Dim dItem As Dictionary
    Dim lngJoinOrder As Long
    For Each dItem In colGrouped
        lngJoinOrder = lngJoinOrder + 1
        strLeft = CStr(dItem("leftTable"))
        strRight = CStr(dItem("rightTable"))

        Dim strRootL As String
        Dim strRootR As String
        strRootL = UFFind(dUFParent, strLeft)
        strRootR = UFFind(dUFParent, strRight)

        If strRootL = strRootR Then
            MergeSecondaryJoinNow colPrimary, dItem, dIntroJoin, dIntroOrder, blnGroupPairs
        Else
            dUFParent(strRootL) = strRootR
            colPrimary.Add dItem
            TrackIntroducedJoin dSeenRef, dIntroJoin, dIntroOrder, dItem, lngJoinOrder
        End If
    Next dItem

    ' Wrap expressions that were assembled by merging multiple rows.
    ' Expressions that arrived already compound (single MSysQueries row)
    ' are left unchanged to avoid double-wrapping.
    For Each dItem In colPrimary
        If dItem.Exists("merged") Then
            dItem("expression") = "(" & CStr(dItem("expression")) & ")"
        End If
    Next dItem

    Set ConsolidateJoins = colPrimary

    CatchAny eelError, "Error consolidating joins. " & SqlSnippet(), _
        ModuleName(Me) & ".ConsolidateJoins"
End Function


'---------------------------------------------------------------------------------------
' Procedure : AppendSecondaryCondition
' Purpose   : Add a condition on another table pair to a primary join's ON.
'           : Below 5.2.0 the pieces are joined as `a) AND (b` and wrapped once
'           : at the end. At 5.2.0 each pair's conditions are already one term,
'           : so the result is `(a) AND (b)` built here and never re-wrapped.
'---------------------------------------------------------------------------------------
'
Private Sub AppendSecondaryCondition(dPrimary As Dictionary, dSec As Dictionary, _
    ByVal blnGroupPairs As Boolean)

    If Not blnGroupPairs Then
        dPrimary("expression") = CStr(dPrimary("expression")) & _
            ") AND (" & CStr(dSec("expression"))
        dPrimary("merged") = True
    ElseIf dPrimary.Exists("chained") Then
        dPrimary("expression") = CStr(dPrimary("expression")) & _
            " AND " & EnclosedTerm(CStr(dSec("expression")))
    Else
        dPrimary("expression") = EnclosedTerm(CStr(dPrimary("expression"))) & _
            " AND " & EnclosedTerm(CStr(dSec("expression")))
        dPrimary("chained") = True
    End If
End Sub


'---------------------------------------------------------------------------------------
' Procedure : EncloseCompoundCondition
' Purpose   : Wrap a condition with a top-level AND or OR in one pair of outer
'           : parentheses, unless a single pair already encloses all of it.
'           : `a = b AND (c > 0)` starts with no paren; `(a) AND (b)` starts
'           : with one that closes early. Both are wrapped.
'---------------------------------------------------------------------------------------
'
Private Function EncloseCompoundCondition(ByVal strExpr As String) As String
    strExpr = Trim$(strExpr)
    EncloseCompoundCondition = strExpr
    If Not m_syntax.HasTopLevelBoolean(strExpr) Then Exit Function
    EncloseCompoundCondition = EnclosedTerm(strExpr)
End Function


Private Function EnclosedTerm(ByVal strExpr As String) As String
    strExpr = Trim$(strExpr)
    If Left$(strExpr, 1) = "(" Then
        If m_syntax.FindMatchingParen(strExpr, 1) = Len(strExpr) Then
            EnclosedTerm = strExpr
            Exit Function
        End If
    End If
    EnclosedTerm = "(" & strExpr & ")"
End Function


'---------------------------------------------------------------------------------------
' Procedure : AndConditionLeaves
' Purpose   : Split a join expression into its individual conditions, descending
'           : into parenthesized AND groups: `((a) AND (b)) AND (c)` yields a, b, c.
'           : A condition with a top-level OR stays whole.
'---------------------------------------------------------------------------------------
'
Private Function AndConditionLeaves(ByVal strExpr As String) As Collection
    Dim colLeaves As New Collection
    AddAndConditionLeaves colLeaves, strExpr
    Set AndConditionLeaves = colLeaves
End Function


Private Sub AddAndConditionLeaves(colLeaves As Collection, ByVal strExpr As String)
    Dim asParts() As String
    Dim lngPart As Long

    strExpr = StripOuterParens(Trim$(strExpr))
    asParts = SplitTopLevel(strExpr, " AND ")
    If UBound(asParts) = LBound(asParts) Then
        colLeaves.Add strExpr
    Else
        For lngPart = LBound(asParts) To UBound(asParts)
            AddAndConditionLeaves colLeaves, asParts(lngPart)
        Next lngPart
    End If
End Sub


Private Sub TrackIntroducedJoin(dSeenRef As Dictionary, dIntroJoin As Dictionary, _
    dIntroOrder As Dictionary, dJoin As Dictionary, ByVal lngJoinOrder As Long)

    Dim strLeft As String
    Dim strRight As String
    Dim blnLeftSeen As Boolean
    Dim blnRightSeen As Boolean

    strLeft = CStr(dJoin("leftTable"))
    strRight = CStr(dJoin("rightTable"))
    blnLeftSeen = dSeenRef.Exists(strLeft)
    blnRightSeen = dSeenRef.Exists(strRight)

    If Not blnLeftSeen Then dSeenRef.Add strLeft, True
    If Not blnRightSeen Then dSeenRef.Add strRight, True

    If blnLeftSeen And Not blnRightSeen Then
        RememberIntroducedRef dIntroJoin, dIntroOrder, strRight, dJoin, lngJoinOrder
    ElseIf blnRightSeen And Not blnLeftSeen Then
        RememberIntroducedRef dIntroJoin, dIntroOrder, strLeft, dJoin, lngJoinOrder
    ElseIf Not blnLeftSeen And Not blnRightSeen Then
        ' Treat leftTable as the component root and rightTable as introduced.
        RememberIntroducedRef dIntroJoin, dIntroOrder, strRight, dJoin, lngJoinOrder
    End If
End Sub


Private Sub RememberIntroducedRef(dIntroJoin As Dictionary, dIntroOrder As Dictionary, _
    ByVal strRef As String, dJoin As Dictionary, ByVal lngJoinOrder As Long)

    If dIntroJoin.Exists(strRef) Then dIntroJoin.Remove strRef
    If dIntroOrder.Exists(strRef) Then dIntroOrder.Remove strRef
    dIntroJoin.Add strRef, dJoin
    dIntroOrder.Add strRef, lngJoinOrder
End Sub


Private Sub MergeSecondaryJoinNow(colPrimary As Collection, dSec As Dictionary, _
    dIntroJoin As Dictionary, dIntroOrder As Dictionary, ByVal blnGroupPairs As Boolean)
    Dim lngP As Long
    Dim strSecLeft As String
    Dim strSecRight As String

    strSecLeft = CStr(dSec("leftTable"))
    strSecRight = CStr(dSec("rightTable"))

    Dim dOwner As Dictionary
    Set dOwner = SecondaryOwnerByIntroducedRef(strSecLeft, strSecRight, dIntroJoin, dIntroOrder)
    If Not dOwner Is Nothing Then
        AppendSecondaryCondition dOwner, dSec, blnGroupPairs
        Exit Sub
    End If

    For lngP = colPrimary.Count To 1 Step -1
        Dim dPri As Dictionary
        Set dPri = colPrimary(lngP)
        If JoinSharesTable(dPri, strSecLeft, strSecRight) Then
            AppendSecondaryCondition dPri, dSec, blnGroupPairs
            Exit Sub
        End If
    Next lngP

    ' Defensive fallback for malformed input: preserve the predicate rather
    ' than dropping it, even though it may force a later warning.
    colPrimary.Add dSec
End Sub


Private Function SecondaryOwnerByIntroducedRef(ByVal strLeft As String, ByVal strRight As String, _
    dIntroJoin As Dictionary, dIntroOrder As Dictionary) As Dictionary

    Dim lngLeftOrder As Long
    Dim lngRightOrder As Long

    If dIntroOrder.Exists(strLeft) Then lngLeftOrder = CLng(dIntroOrder(strLeft))
    If dIntroOrder.Exists(strRight) Then lngRightOrder = CLng(dIntroOrder(strRight))

    If lngLeftOrder = 0 And lngRightOrder = 0 Then Exit Function
    If lngRightOrder >= lngLeftOrder Then
        Set SecondaryOwnerByIntroducedRef = dIntroJoin(strRight)
    Else
        Set SecondaryOwnerByIntroducedRef = dIntroJoin(strLeft)
    End If
End Function


Private Function JoinSharesTable(dJoin As Dictionary, ByVal strLeft As String, _
    ByVal strRight As String) As Boolean

    JoinSharesTable = _
        StrComp(CStr(dJoin("leftTable")), strLeft, vbTextCompare) = 0 Or _
        StrComp(CStr(dJoin("leftTable")), strRight, vbTextCompare) = 0 Or _
        StrComp(CStr(dJoin("rightTable")), strLeft, vbTextCompare) = 0 Or _
        StrComp(CStr(dJoin("rightTable")), strRight, vbTextCompare) = 0
End Function


Private Function UFFind(dParent As Dictionary, strNode As String) As String
    ' Union-Find with path compression
    If Not dParent.Exists(strNode) Then
        dParent.Add strNode, strNode
    End If
    Do While CStr(dParent(strNode)) <> strNode
        dParent(strNode) = CStr(dParent(CStr(dParent(strNode))))
        strNode = CStr(dParent(strNode))
    Loop
    UFFind = strNode
End Function


Private Function BuildJoinChain(colJoins As Collection) As Collection
    ' Orders joins into correct SQL nesting order by following the
    ' leftTable -> rightTable graph. Finds the root table (appears
    ' only as leftTable, never as rightTable) and traverses outward.
    ' Uses DFS so that child joins (e.g. tblListAction from
    ' qrySecFirstAction) are emitted immediately after their parent,
    ' matching Access's native join ordering.
    ' For star joins (multiple joins from the same leftTable),
    ' preserves the input order from MSysQueries (Attribute/[Order]).

    If DebugMode(True) Then On Error GoTo 0 Else On Error Resume Next

    Dim dJn As Dictionary
    Dim strLeft As String
    Dim strRight As String

    ' Collect all rightTable names
    Dim dRightTables As Dictionary
    Set dRightTables = New Dictionary
    For Each dJn In colJoins
        strRight = CStr(dJn("rightTable"))
        If Not dRightTables.Exists(strRight) Then
            dRightTables.Add strRight, True
        End If
    Next dJn

    ' Find root: a leftTable that never appears as a rightTable
    Dim strRoot As String
    Dim blnRootFound As Boolean
    blnRootFound = False
    For Each dJn In colJoins
        strLeft = CStr(dJn("leftTable"))
        If Not dRightTables.Exists(strLeft) Then
            strRoot = strLeft
            blnRootFound = True
            Exit For
        End If
    Next dJn

    ' Build multimap: leftTable -> Collection of joins from that table
    ' while preserving input order within each left-table group.
    Dim dJoinsByLeft As Dictionary
    Set dJoinsByLeft = New Dictionary
    For Each dJn In colJoins
        strLeft = CStr(dJn("leftTable"))
        If Not dJoinsByLeft.Exists(strLeft) Then
            dJoinsByLeft.Add strLeft, New Collection
        End If
        InsertJoinSorted dJoinsByLeft(strLeft), dJn
    Next dJn

    ' Cycle fallback: if no leftTable is graph-pure (every table appears as
    ' both left and right), the join graph is cyclic. Without a root the DFS
    ' would return an empty chain and BuildFromClause would crash on
    ' colOrdered(1). Pick the first join's leftTable as a fallback root so
    ' DFS can still walk the reachable subgraph; BuildFromClause will catch
    ' any joins that get stranded by the cycle.
    If Not blnRootFound Then
        strRoot = CStr(colJoins(1)("leftTable"))
        AddBuilderWarning "Cyclic join graph; using '" & strRoot & _
            "' as fallback root. " & SqlSnippet(), _
            ModuleName(Me) & ".BuildJoinChain"
    End If

    ' DFS from root to build ordered chain
    Dim colResult As Collection
    Set colResult = New Collection
    Dim dVisited As Dictionary
    Set dVisited = New Dictionary
    dVisited.Add strRoot, True

    DFSTraverse strRoot, dJoinsByLeft, dVisited, colResult

    ' Disconnected-component fallback: if DFS missed any joins (multiple
    ' graph roots, or a cycle stranded part of the graph), append the
    ' missing joins so the FROM clause stays self-consistent. This is rare
    ' and indicates a structurally odd query, but losing joins silently
    ' would produce SQL that quietly returns the wrong rows.
    '
    ' Use object identity (Is) instead of ObjPtr keys: ObjPtr on a Variant
    ' coerced from a Collection item can raise error 5 in some hosts, and
    ' Dictionary.Add with a duplicated key would raise 457. Identity scan is
    ' O(n*m) but join counts are small (typically <50) so cost is negligible.
    ' Wrap in Resume Next so a malformed join collection can never crash the
    ' surrounding export -- losing the cleanup is preferable to break mode.
    If colResult.Count < colJoins.Count Then
        Dim lngBefore As Long
        lngBefore = colResult.Count

        Dim lngI As Long
        Dim lngK As Long
        Dim blnAlreadyAdded As Boolean

        On Error Resume Next
        For lngI = 1 To colJoins.Count
            blnAlreadyAdded = False
            For lngK = 1 To colResult.Count
                If colResult(lngK) Is colJoins(lngI) Then
                    blnAlreadyAdded = True
                    Exit For
                End If
            Next lngK
            If Not blnAlreadyAdded Then colResult.Add colJoins(lngI)
        Next lngI
        Err.Clear
        If DebugMode(False) Then On Error GoTo 0

        AddBuilderWarning (colResult.Count - lngBefore) & _
            " join(s) appended out of order (disconnected or cyclic graph). " & _
            SqlSnippet(), ModuleName(Me) & ".BuildJoinChain"
    End If

    Set BuildJoinChain = colResult

CleanUp:
    CatchAny eelError, "Error building join chain. " & SqlSnippet(), _
        ModuleName(Me) & ".BuildJoinChain"
End Function


Private Sub DFSTraverse(strNode As String, dJoinsByLeft As Dictionary, _
                        dVisited As Dictionary, colResult As Collection)
    If Not dJoinsByLeft.Exists(strNode) Then Exit Sub
    Dim colFromNode As Collection
    Set colFromNode = dJoinsByLeft(strNode)
    Dim dJnItem As Dictionary
    For Each dJnItem In colFromNode
        colResult.Add dJnItem
        Dim strChild As String
        strChild = CStr(dJnItem("rightTable"))
        If Not dVisited.Exists(strChild) Then
            dVisited.Add strChild, True
            DFSTraverse strChild, dJoinsByLeft, dVisited, colResult
        End If
    Next dJnItem
End Sub


Private Sub InsertJoinSorted(colTarget As Collection, dJoin As Dictionary)
    ' Preserve input order: joins arrive from DecomposeSQL (parse order)
    ' or from MSysQueries (Attribute/[Order] order). Both orderings match
    ' the original SQL nesting, so re-sorting would swap join types
    ' (LEFT/RIGHT) or inner join order, producing structurally different SQL.
    colTarget.Add dJoin
End Sub


Private Function BuildConditionClause(colConditions As Collection) As String
    Dim lngC As Long
    Dim strResult As String
    For lngC = 1 To colConditions.Count
        If lngC > 1 Then strResult = strResult & " AND "
        strResult = strResult & CStr(colConditions(lngC))
    Next lngC
    BuildConditionClause = strResult
End Function


'---------------------------------------------------------------------------------------
' Procedure : SqlSnippet
' Author    : Adam Waller
' Date      : 4/20/2026
' Purpose   : Returns a truncated snippet of m_strRawSql for use in error messages.
'           : Avoids logging multi-thousand-character SQL strings while still giving
'           : enough context to identify which query failed.
'---------------------------------------------------------------------------------------
'
Private Function SqlSnippet() As String
    Const MAX_LEN As Long = 200
    If Len(m_strRawSql) = 0 Then
        If Len(m_strContextLabel) > 0 Then
            SqlSnippet = "Query: " & m_strContextLabel
        Else
            SqlSnippet = "(no SQL captured)"
        End If
    ElseIf Len(m_strRawSql) > MAX_LEN Then
        SqlSnippet = "SQL: " & Left$(m_strRawSql, MAX_LEN) & "..."
    Else
        SqlSnippet = "SQL: " & m_strRawSql
    End If
End Function


Private Sub AddBuilderWarning(ByVal strDescription As String, ByVal strSource As String)
    If m_colWarnings Is Nothing Then Set m_colWarnings = New Collection
    m_colWarnings.Add strDescription
    Log.Error eelWarning, strDescription, strSource
End Sub


' INVARIANT: An InputTable row whose Name1 is empty but whose Expression
' carries a SELECT statement is a derived table (subquery in FROM) -- Access
' uses Name2 for the synthetic alias (typically %$##@_Alias when generated
' by the query designer, but a user-named alias is also legal here). The
' FROM emitter must wrap the Expression in parens so the result is
' '(SELECT ...) AS [alias]'. Without this, the FROM clause emits an empty
' table reference and the alias alone, producing un-importable SQL.
' See: docs/access-query-storage.md, regression/qryRegressionFromSubquery
Private Function FormatInputTableName(dTbl As Dictionary) As String
    Dim strName As String
    Dim strExpr As String
    strName = CStr(dTbl("name"))
    If dTbl.Exists("expression") Then strExpr = CStr(dTbl("expression"))
    If Len(strName) = 0 And Len(strExpr) > 0 Then
        FormatInputTableName = "(" & strExpr & ")"
    Else
        FormatInputTableName = BracketIfNeeded(strName)
    End If
End Function


Private Function BracketIfNeeded(strName As String) As String
    BracketIfNeeded = m_syntax.BracketIfNeeded(strName, Options.ExportFormatVersion >= EFV_5_2_0)
End Function


Private Function HasNonIdentChars(strName As String) As Boolean
    HasNonIdentChars = m_syntax.HasNonIdentChars(strName)
End Function


Private Function IsAccessReservedWord(strWord As String) As Boolean
    IsAccessReservedWord = m_syntax.IsAccessReservedWord(strWord)
End Function


'=======================================================================================
' PRIVATE: SQL Decomposition (parsing)
'=======================================================================================

Private Sub ResetState()
    m_lngQueryType = 0
    m_lngOption = 0
    m_strTargetTable = vbNullString
    m_strTargetDatabase = vbNullString
    m_strSourceDatabase = vbNullString
    m_strWhere = vbNullString
    m_strHaving = vbNullString
    Set m_colInputTables = New Collection
    Set m_colOutputColumns = New Collection
    Set m_colJoins = New Collection
    Set m_colOrderBy = New Collection
    Set m_colGroups = New Collection
    m_strConnectString = vbNullString
    m_blnDistinct = False
    m_lngTopN = 0
    m_lngTopPercent = 0
    m_strTransformAgg = vbNullString
    m_strPivotField = vbNullString
    Set m_colParameters = New Collection
    m_strRawSql = vbNullString
    m_blnDesignerCompatible = False
    m_blnIsPassThrough = False
    m_blnIsDDL = False
    m_blnRequiresDesignView = False
    m_blnHasDerivedTable = False
    Set m_colWarnings = New Collection
    m_lngReconstructedOptionFlag = -1
End Sub


Private Function NormalizeWhitespace(strSql As String) As String
    Dim lngPos As Long
    Dim strChar As String
    Dim blnInDouble As Boolean
    Dim blnInSingle As Boolean
    Dim blnInBracket As Boolean
    Dim blnProtected As Boolean
    Dim blnLastWasSpace As Boolean

    ' Collapse whitespace only outside literals and bracketed identifiers.
    ' Replacing line breaks before scanning would alter literal content, so
    ' consume the original SQL one character at a time.
    Dim strOut As String
    strOut = vbNullString
    blnLastWasSpace = False

    For lngPos = 1 To Len(strSql)
        strChar = Mid$(strSql, lngPos, 1)

        Select Case strChar
            Case """"
                If Not blnInSingle And Not blnInBracket Then
                    blnInDouble = Not blnInDouble
                End If
            Case "'"
                If Not blnInDouble And Not blnInBracket Then
                    blnInSingle = Not blnInSingle
                End If
            Case "["
                If Not blnInDouble And Not blnInSingle Then blnInBracket = True
            Case "]"
                If Not blnInDouble And Not blnInSingle Then blnInBracket = False
        End Select

        blnProtected = blnInDouble Or blnInSingle Or blnInBracket
        If blnProtected Then
            strOut = strOut & strChar
            blnLastWasSpace = False
        Else
            If strChar = " " Or strChar = vbTab Or _
                strChar = vbCr Or strChar = vbLf Then
                If Not blnLastWasSpace Then
                    strOut = strOut & " "
                    blnLastWasSpace = True
                End If
            Else
                strOut = strOut & strChar
                blnLastWasSpace = False
            End If
        End If
    Next lngPos

    NormalizeWhitespace = Trim$(strOut)
End Function


Private Function TrimTrailingSemicolon(strSql As String) As String
    TrimTrailingSemicolon = RTrim$(strSql)
    If Right$(TrimTrailingSemicolon, 1) = ";" Then
        TrimTrailingSemicolon = RTrim$(Left$(TrimTrailingSemicolon, Len(TrimTrailingSemicolon) - 1))
    End If
End Function


Private Function TrimLeadingWhitespace(strSql As String) As String
    TrimLeadingWhitespace = LTrim$(strSql)
End Function


Private Function IsUnionQuery(strUpper As String) As Boolean
    IsUnionQuery = (FindTopLevelWord(strUpper, "UNION") > 0)
End Function


' True when every top-level UNION is UNION ALL. Mixed UNION / UNION ALL
' reports False so OptionFlag 3 (UNION) wins, matching ReconstructSQL.
Private Function IsUnionAllQuery(strUpper As String) As Boolean
    Dim lngPos As Long
    Dim blnFound As Boolean

    lngPos = FindTopLevelWord(strUpper, "UNION")
    Do While lngPos > 0
        blnFound = True
        ' Anything other than a match at this same position means this
        ' particular UNION is not spelled UNION ALL.
        If FindTopLevelWord(strUpper, "UNION ALL", lngPos) <> lngPos Then Exit Function
        lngPos = FindTopLevelWord(strUpper, "UNION", lngPos + Len("UNION"))
    Loop
    IsUnionAllQuery = blnFound
End Function


'---------------------------------------------------------------------------------------
' Procedure : FindTopLevelWord
' Author    : Adam Waller
' Date      : 9/9/2026
' Purpose   : Position of strWord (uppercase, single-spaced) as a whole word
'           : at parenthesis depth 0 and outside "double" quotes, 'single'
'           : quotes, and [bracketed identifiers]. Returns 0 when absent.
'           : A keyword inside a literal or a field name is not the query's
'           : keyword, so scanning for `InStr` alone reads UNION out of
'           : `WHERE Note = "UNION ALL"`.
'           : lngStart suppresses earlier matches without restarting the
'           : scan, so quote and bracket state stays correct while a caller
'           : walks every occurrence.
'---------------------------------------------------------------------------------------
'
Private Function FindTopLevelWord(ByVal strUpper As String, ByVal strWord As String, _
    Optional ByVal lngStart As Long = 1) As Long

    Dim lngPos As Long
    Dim lngLast As Long
    Dim lngWordLen As Long
    Dim blnInDouble As Boolean
    Dim blnInSingle As Boolean
    Dim blnInBracket As Boolean
    Dim lngDepth As Long

    lngWordLen = Len(strWord)
    If lngWordLen = 0 Then Exit Function
    lngLast = Len(strUpper) - lngWordLen + 1

    For lngPos = 1 To Len(strUpper)
        If lngPos >= lngStart And lngPos <= lngLast And lngDepth = 0 _
            And Not blnInDouble And Not blnInSingle And Not blnInBracket Then
            If Mid$(strUpper, lngPos, lngWordLen) = strWord Then
                If Not IsSqlWordChar(PrevSqlChar(strUpper, lngPos)) _
                    And Not IsSqlWordChar(Mid$(strUpper, lngPos + lngWordLen, 1)) Then
                    FindTopLevelWord = lngPos
                    Exit Function
                End If
            End If
        End If

        Select Case Mid$(strUpper, lngPos, 1)
            Case """"
                If Not blnInSingle And Not blnInBracket Then blnInDouble = Not blnInDouble
            Case "'"
                If Not blnInDouble And Not blnInBracket Then blnInSingle = Not blnInSingle
            Case "["
                If Not blnInDouble And Not blnInSingle Then blnInBracket = True
            Case "]"
                If Not blnInDouble And Not blnInSingle Then blnInBracket = False
            Case "("
                If Not blnInDouble And Not blnInSingle And Not blnInBracket Then
                    lngDepth = lngDepth + 1
                End If
            Case ")"
                If Not blnInDouble And Not blnInSingle And Not blnInBracket Then
                    lngDepth = lngDepth - 1
                End If
        End Select
    Next lngPos

End Function


Private Function PrevSqlChar(ByVal strText As String, ByVal lngPos As Long) As String
    If lngPos > 1 Then PrevSqlChar = Mid$(strText, lngPos - 1, 1)
End Function


Private Function IsSqlWordChar(ByVal strChar As String) As Boolean
    If Len(strChar) = 0 Then Exit Function
    IsSqlWordChar = (strChar Like "[A-Za-z0-9_]")
End Function


Private Function IsDDLQuery(strUpper As String) As Boolean
    If Left$(strUpper, 13) = "CREATE TABLE " Or _
       Left$(strUpper, 12) = "ALTER TABLE " Or _
       Left$(strUpper, 11) = "DROP TABLE " Or _
       Left$(strUpper, 13) = "CREATE INDEX " Or _
       Left$(strUpper, 11) = "DROP INDEX " Then
        IsDDLQuery = True
    End If
End Function


Private Function HasSubqueries() As Boolean
    ' Decided per operand in AddInputTable, while the operand still carries its
    ' brackets -- InputTables names are stored unbracketed, so they can no longer
    ' tell [Funds (Clients)] apart from a derived table.
    HasSubqueries = m_blnHasDerivedTable
End Function


'---------------------------------------------------------------------------------------
' Procedure : IsDerivedTableOperand
' Author    : Ricardo Hernandez (Notarnet)
' Date      : 10/9/2026
' Purpose   : Report whether a FROM operand is a derived table (subquery) rather
'           : than a table or query name.
'           : A single bracketed identifier is a name whatever it contains: Access
'           : allows parentheses and words like SELECT inside [Funds (Clients)].
'           : Access names cannot contain "]", so the operand is one identifier
'           : only when its first "]" is its last character; [db].[Table] or
'           : [T] [Alias] are not. Anything else keeps the original rule -- a
'           : parenthesis or SELECT in the name -- so it is classified as before.
'---------------------------------------------------------------------------------------
'
Private Function IsDerivedTableOperand(strTableExpr As String, strName As String) As Boolean

    Dim strRef As String
    Dim lngAs As Long

    strRef = Trim$(strTableExpr)
    lngAs = FindTopLevelKeyword(strRef, " AS ")
    If lngAs > 0 Then strRef = Trim$(Left$(strRef, lngAs - 1))
    If Left$(strRef, 1) = "[" And InStr(1, strRef, "]") = Len(strRef) Then Exit Function

    IsDerivedTableOperand = InStr(1, strName, "(") > 0 Or _
        InStr(1, strName, "SELECT ", vbTextCompare) > 0

End Function


'---------------------------------------------------------------------------------------
' Procedure : ParseParametersClause
' Author    : Adam Waller
' Date      : 8/11/2026
' Purpose   : Consume a leading "PARAMETERS ...;" clause, recording each declaration as a
'             {name, type, flag} entry in m_colParameters and stripping the clause from
'             strSql.
'           : Names are stored verbatim. Access records a parameter exactly as it was
'             declared, so "[Enter ID]" keeps its brackets while an unbracketed
'             "StatusFilter" stays unbracketed -- even though Access brackets the matching
'             reference inside the WHERE clause. Re-bracketing here would not round-trip.
'---------------------------------------------------------------------------------------
'
Private Sub ParseParametersClause(ByRef strSql As String)

    Dim lngEnd As Long
    Dim strClause As String
    Dim astrTokens() As String
    Dim lngI As Long
    Dim strName As String
    Dim strType As String
    Dim dParam As Dictionary

    lngEnd = InStr(1, strSql, ";")
    If lngEnd = 0 Then Exit Sub

    strClause = Trim$(Mid$(strSql, 12, lngEnd - 12))
    strSql = LTrim$(Mid$(strSql, lngEnd + 1))
    If Len(strClause) = 0 Then Exit Sub

    astrTokens = SplitTopLevel(strClause, ",")
    For lngI = LBound(astrTokens) To UBound(astrTokens)
        SplitParameterToken astrTokens(lngI), strName, strType
        If Len(strName) > 0 Then
            Set dParam = New Dictionary
            dParam.Add "name", strName
            dParam.Add "type", strType
            dParam.Add "flag", ParameterFlagFromType(strType)
            m_colParameters.Add dParam
        End If
    Next lngI

End Sub


Private Function ParseTargetDatabaseClause(ByRef strTarget As String) As Boolean
    Dim lngIn As Long
    Dim strDatabase As String

    lngIn = FindTopLevelKeyword(strTarget, " IN ")
    If lngIn = 0 Then Exit Function

    strDatabase = Trim$(Mid$(strTarget, lngIn + 4))
    strTarget = Trim$(Left$(strTarget, lngIn - 1))
    m_strTargetDatabase = UnquoteSqlString(strDatabase)
    ParseTargetDatabaseClause = True
End Function


'---------------------------------------------------------------------------------------
' Procedure : ReorderLegacyExternalAppend
' Author    : Adam Waller
' Date      : 11/19/2026
' Purpose   : Move the IN clause of `INSERT INTO t IN '<db>' (a, b) SELECT ...`
'           : after the column list, the only order Access parses. The rest of
'           : the text, PARAMETERS and layout included, is left as it was.
'---------------------------------------------------------------------------------------
'
Private Function ReorderLegacyExternalAppend(ByVal strSql As String) As String
    Dim lngStart As Long
    Dim lngOpen As Long
    Dim lngClose As Long
    Dim lngIn As Long
    Dim strHead As String

    ReorderLegacyExternalAppend = strSql
    lngStart = InStr(1, strSql, "INSERT INTO", vbTextCompare)
    If lngStart = 0 Then Exit Function
    lngStart = lngStart + Len("INSERT INTO")
    lngOpen = m_syntax.FindUnquotedChar(Mid$(strSql, lngStart), "(")
    If lngOpen = 0 Then Exit Function
    lngOpen = lngStart + lngOpen - 1
    lngClose = FindMatchingParen(strSql, lngOpen)
    If lngClose <= lngOpen Then Exit Function

    strHead = Mid$(strSql, lngStart, lngOpen - lngStart)
    lngIn = FindTopLevelKeyword(Replace(Replace(Replace(strHead, vbCr, " "), vbLf, " "), vbTab, " "), " IN ")
    If lngIn = 0 Then Exit Function

    ReorderLegacyExternalAppend = Left$(strSql, lngStart - 1) & RTrim$(Left$(strHead, lngIn - 1)) & " " & _
        Mid$(strSql, lngOpen, lngClose - lngOpen + 1) & " " & Trim$(Mid$(strHead, lngIn + 1)) & _
        Mid$(strSql, lngClose + 1)
End Function


Private Sub ParseTransformClause(ByRef strSql As String)
    Dim strUpper As String
    Dim lngSelectPos As Long
    strUpper = UCase$(strSql)
    lngSelectPos = FindKeyword(strUpper, "SELECT ", 11)
    If lngSelectPos > 0 Then
        m_strTransformAgg = Trim$(Mid$(strSql, 11, lngSelectPos - 11))
        strSql = Mid$(strSql, lngSelectPos)
    End If
End Sub


Private Sub ParseSelectQuery(strSql As String)

    If DebugMode(True) Then On Error GoTo 0 Else On Error Resume Next

    Dim strRemainder As String
    Dim strUpper As String
    Dim lngPos As Long

    strRemainder = Mid$(strSql, 8) ' Skip "SELECT "
    strUpper = UCase$(strRemainder)

    ' Check DISTINCTROW (must check before DISTINCT since it's a longer match)
    If Left$(strUpper, 12) = "DISTINCTROW " Then
        m_blnDistinct = True
        m_lngOption = m_lngOption Or 8
        strRemainder = Mid$(strRemainder, 13)
        strUpper = Mid$(strUpper, 13)
    ElseIf Left$(strUpper, 9) = "DISTINCT " Then
        m_blnDistinct = True
        m_lngOption = m_lngOption Or 2
        strRemainder = Mid$(strRemainder, 10)
        strUpper = Mid$(strUpper, 10)
    End If

    ' Check TOP N
    If Left$(strUpper, 4) = "TOP " Then
        ParseTopClause strRemainder
        strUpper = UCase$(strRemainder)
    End If

    ' Find FROM keyword to split fields from source
    lngPos = FindTopLevelKeyword(strRemainder, "FROM ")
    If lngPos > 0 Then
        Dim strFieldSection As String
        strFieldSection = Left$(strRemainder, lngPos - 1)

        ' Check for INTO clause (Make-Table query: SELECT ... INTO table FROM ...)
        Dim lngInto As Long
        Dim strTargetSpec As String
        lngInto = FindTopLevelKeyword(strFieldSection, " INTO ")
        If lngInto > 0 Then
            m_lngQueryType = 2
            strTargetSpec = Trim$(Mid$(strFieldSection, lngInto + 6))
            ParseTargetDatabaseClause strTargetSpec
            m_strTargetTable = UnBracket(strTargetSpec)
            strFieldSection = Left$(strFieldSection, lngInto - 1)
        End If

        ParseFieldList strFieldSection
        strRemainder = Mid$(strRemainder, lngPos + 5)
        ParseFromAndClauses strRemainder
    ElseIf Right$(UCase$(RTrim$(strRemainder)), 5) = " FROM" Then
        ' Bare FROM at end of string (table-less query). The trailing semicolon
        ' was already stripped, so "FROM ;" becomes just "FROM".
        ParseFieldList Left$(RTrim$(strRemainder), Len(RTrim$(strRemainder)) - 5)
    ElseIf UCase$(Trim$(strRemainder)) = "FROM" Then
        ' Empty SELECT (SELECT FROM ;) -- no output columns; leave field list empty.
    Else
        ' No FROM clause at all -- table-less scalar SELECT (form-control
        ' refs, literal/function expressions). Entire remainder is the
        ' output field list. Mirrors ParseInsertQuery's no-FROM handling.
        ParseFieldList strRemainder
    End If

    ' Parse PIVOT if present (for crosstab queries already stripped of TRANSFORM)
    If Len(m_strTransformAgg) > 0 Then
        ParsePivotFromOrderBy
    End If

    CatchAny eelError, "Error parsing SELECT query. " & SqlSnippet(), _
        ModuleName(Me) & ".ParseSelectQuery"
End Sub


Private Sub ParseInsertQuery(strSql As String)

    If DebugMode(True) Then On Error GoTo 0 Else On Error Resume Next

    Dim strRemainder As String
    Dim strUpper As String
    Dim lngSelectPos As Long
    Dim lngParenOpen As Long
    Dim lngParenClose As Long
    Dim asTargetFields() As String
    Dim blnHasTargetFields As Boolean
    Dim strTargetSpec As String

    strRemainder = Mid$(strSql, 13) ' Skip "INSERT INTO "

    ' Extract target table
    strUpper = UCase$(strRemainder)
    lngSelectPos = FindTopLevelKeyword(strRemainder, "SELECT ")
    lngParenOpen = m_syntax.FindUnquotedChar(strRemainder, "(")

    ' Check if there are explicit target field names before SELECT
    If lngParenOpen > 0 And (lngSelectPos = 0 Or lngParenOpen < lngSelectPos) Then
        strTargetSpec = Trim$(Left$(strRemainder, lngParenOpen - 1))
        ' 5.0 and 5.1 exported `INSERT INTO t IN '<db>' (a, b)`, which Access
        ' rejects; reorder the SQL View text so those files still import.
        If ParseTargetDatabaseClause(strTargetSpec) Then
            m_strRawSql = ReorderLegacyExternalAppend(m_strRawSql)
        End If
        m_strTargetTable = UnBracket(strTargetSpec)
        lngParenClose = FindMatchingParen(strRemainder, lngParenOpen)
        ' Extract the target field names between the parens
        Dim strTargetFieldList As String
        strTargetFieldList = Mid$(strRemainder, lngParenOpen + 1, lngParenClose - lngParenOpen - 1)
        asTargetFields = SplitTopLevel(Trim$(strTargetFieldList), ",")
        blnHasTargetFields = True
        strRemainder = Trim$(Mid$(strRemainder, lngParenClose + 1))
        ' Access's own order: INSERT INTO t (a, b) IN '<db>' SELECT ...
        If UCase$(Left$(strRemainder, 3)) = "IN " Then
            lngSelectPos = FindTopLevelKeyword(strRemainder, "SELECT ")
            If lngSelectPos = 0 Then lngSelectPos = Len(strRemainder) + 1
            m_strTargetDatabase = UnquoteSqlString(Trim$(Mid$(strRemainder, 4, lngSelectPos - 4)))
            strRemainder = Mid$(strRemainder, lngSelectPos)
        End If
    Else
        If lngSelectPos > 0 Then
            strTargetSpec = Trim$(Left$(strRemainder, lngSelectPos - 1))
            ParseTargetDatabaseClause strTargetSpec
            m_strTargetTable = UnBracket(strTargetSpec)
            strRemainder = Mid$(strRemainder, lngSelectPos)
        Else
            strTargetSpec = Trim$(strRemainder)
            ParseTargetDatabaseClause strTargetSpec
            m_strTargetTable = UnBracket(strTargetSpec)
            GoTo CleanUp
        End If
    End If

    ' Parse the SELECT portion
    strUpper = UCase$(strRemainder)
    If Left$(strUpper, 7) = "SELECT " Then
        strRemainder = Mid$(strRemainder, 8)
        strUpper = UCase$(strRemainder)
        ' Check DISTINCTROW before DISTINCT
        If Left$(strUpper, 12) = "DISTINCTROW " Then
            m_blnDistinct = True
            m_lngOption = m_lngOption Or 8
            strRemainder = Mid$(strRemainder, 13)
        ElseIf Left$(strUpper, 9) = "DISTINCT " Then
            m_blnDistinct = True
            m_lngOption = m_lngOption Or 2
            strRemainder = Mid$(strRemainder, 10)
        End If

        ' TOP n [PERCENT] follows any DISTINCT / DISTINCTROW, exactly as in a
        ' standalone SELECT. Without this the clause stays in the field list
        ' and `TOP` is parsed as the first output column's expression.
        strUpper = UCase$(strRemainder)
        If Left$(strUpper, 4) = "TOP " Then ParseTopClause strRemainder

        Dim lngFrom As Long
        lngFrom = FindTopLevelKeyword(strRemainder, "FROM ")
        If lngFrom > 0 Then
            ParseFieldList Left$(strRemainder, lngFrom - 1)
            strRemainder = Mid$(strRemainder, lngFrom + 5)
            ParseFromAndClauses strRemainder
        ElseIf Right$(UCase$(RTrim$(strRemainder)), 5) = " FROM" Then
            ' Bare FROM at end of string (VALUES-style query with no source
            ' tables). The trailing semicolon was already stripped, so "FROM ;"
            ' becomes just "FROM".
            ParseFieldList Left$(RTrim$(strRemainder), Len(RTrim$(strRemainder)) - 5)
        Else
            ' No FROM clause at all -- entire remainder is the field list
            ParseFieldList strRemainder
        End If
    End If

    ' Map INSERT target field names to output columns by position
    If blnHasTargetFields Then
        Dim lngCol As Long
        For lngCol = 1 To m_colOutputColumns.Count
            If lngCol - 1 <= UBound(asTargetFields) Then
                m_colOutputColumns(lngCol)("targetName") = UnBracket(Trim$(asTargetFields(lngCol - 1)))
            End If
        Next lngCol
    End If

CleanUp:
    CatchAny eelError, "Error parsing INSERT query. " & SqlSnippet(), _
        ModuleName(Me) & ".ParseInsertQuery"
End Sub


Private Sub ParseUpdateQuery(strSql As String)

    If DebugMode(True) Then On Error GoTo 0 Else On Error Resume Next

    Dim strRemainder As String
    Dim lngSet As Long

    strRemainder = Mid$(strSql, 8) ' Skip "UPDATE "
    If Left$(UCase$(strRemainder), 12) = "DISTINCTROW " Then
        m_lngOption = m_lngOption Or 8
        strRemainder = Mid$(strRemainder, 13)
    End If

    ' Find SET keyword
    lngSet = FindTopLevelKeyword(strRemainder, "SET ")
    If lngSet > 0 Then
        ' FROM clause is before SET
        ParseFromClause Left$(strRemainder, lngSet - 1)
        strRemainder = Mid$(strRemainder, lngSet + 4)

        ' Find WHERE
        Dim lngWhere As Long
        lngWhere = FindTopLevelKeyword(strRemainder, "WHERE ")
        If lngWhere > 0 Then
            ParseUpdateSetFields Left$(strRemainder, lngWhere - 1)
            m_strWhere = WrapAccessWhere(Trim$(Mid$(strRemainder, lngWhere + 6)))
        Else
            ParseUpdateSetFields strRemainder
        End If
    End If

    CatchAny eelError, "Error parsing UPDATE query. " & SqlSnippet(), _
        ModuleName(Me) & ".ParseUpdateQuery"
End Sub


Private Sub ParseDeleteQuery(strSql As String)

    If DebugMode(True) Then On Error GoTo 0 Else On Error Resume Next

    Dim strRemainder As String
    Dim lngFrom As Long

    strRemainder = Mid$(strSql, 8) ' Skip "DELETE "
    If Left$(UCase$(strRemainder), 12) = "DISTINCTROW " Then
        m_lngOption = m_lngOption Or 8
        strRemainder = Mid$(strRemainder, 13)
    End If

    lngFrom = FindTopLevelKeyword(strRemainder, "FROM ")
    If lngFrom > 0 Then
        ' Delete field list (typically "table.*")
        ParseFieldList Left$(strRemainder, lngFrom - 1)
        strRemainder = Mid$(strRemainder, lngFrom + 5)
        ParseFromAndClauses strRemainder
    End If

    CatchAny eelError, "Error parsing DELETE query. " & SqlSnippet(), _
        ModuleName(Me) & ".ParseDeleteQuery"
End Sub


Private Sub ParseFieldList(strFields As String)
    Dim asParts() As String
    Dim lngF As Long
    Dim strField As String
    Dim strAlias As String
    Dim lngAs As Long
    Dim dCol As Dictionary

    If Trim$(strFields) = "*" Then
        m_lngOption = m_lngOption Or 1
        Exit Sub
    End If

    asParts = SplitTopLevel(Trim$(strFields), ",")
    For lngF = 0 To UBound(asParts)
        strField = Trim$(asParts(lngF))
        If Len(strField) = 0 Then GoTo NextField

        ' A bare `*` in a multi-field list (e.g. `table.*, *`) maps to
        ' Option bit 1 (Output All Fields), not an OutputColumn row.
        If strField = "*" Then
            m_lngOption = m_lngOption Or 1
            GoTo NextField
        End If

        Set dCol = New Dictionary

        ' Check for AS alias
        lngAs = FindTopLevelKeyword(strField, " AS ")
        If lngAs > 0 Then
            strAlias = Trim$(Mid$(strField, lngAs + 4))
            strField = Trim$(Left$(strField, lngAs - 1))
            ' Remove brackets from alias if present
            If Left$(strAlias, 1) = "[" And Right$(strAlias, 1) = "]" Then
                strAlias = Mid$(strAlias, 2, Len(strAlias) - 2)
            End If
            dCol.Add "alias", strAlias
        Else
            dCol.Add "alias", vbNullString
        End If
        dCol.Add "expression", strField
        dCol.Add "targetName", vbNullString
        m_colOutputColumns.Add dCol
NextField:
    Next lngF
End Sub


Private Sub ParseUpdateSetFields(strSetClause As String)
    Dim asParts() As String
    Dim lngF As Long
    Dim strPart As String
    Dim lngEq As Long
    Dim dCol As Dictionary

    asParts = SplitTopLevel(Trim$(strSetClause), ",")
    For lngF = 0 To UBound(asParts)
        strPart = Trim$(asParts(lngF))
        lngEq = InStr(1, strPart, "=")
        If lngEq > 0 Then
            Set dCol = New Dictionary
            Dim strTargetField As String
            strTargetField = Trim$(Left$(strPart, lngEq - 1))
            ' Store the target as Access does: a qualified target the way the
            ' designer writes it (`[Order Lines].[Unit Cost]`, `tblCars.Price`),
            ' an unqualified one, which only SQL View produces, unbracketed.
            Dim strQualifier As String
            Dim strMember As String
            If m_syntax.SplitQualifiedName(strTargetField, strQualifier, strMember) Then
                dCol.Add "targetName", m_syntax.FormatSetTarget( _
                    UnBracket(strQualifier) & "." & UnBracket(strMember))
            Else
                dCol.Add "targetName", UnBracket(strTargetField)
            End If
            dCol.Add "expression", Trim$(Mid$(strPart, lngEq + 1))
            dCol.Add "alias", vbNullString
            m_colOutputColumns.Add dCol
        End If
    Next lngF
End Sub


Private Sub ParseFromClause(strFrom As String)
    ' Parse FROM clause into tables and joins
    Dim strClean As String
    strClean = Trim$(strFrom)
    ParseSourceDatabaseClause strClean
    ParseFromExpression strClean
End Sub


'---------------------------------------------------------------------------------------
' Procedure : ParseSourceDatabaseClause
' Author    : Adam Waller
' Date      : 11/19/2026
' Purpose   : Remove a trailing source database (`FROM t IN '<db>'` or
'           : `FROM t IN '' [ODBC;...]`) from a FROM clause and record it, so the
'           : table list parses and the query imports in SQL View. An `IN (` in a
'           : join condition is not a source database.
'---------------------------------------------------------------------------------------
'
Private Sub ParseSourceDatabaseClause(ByRef strFrom As String)
    Dim lngIn As Long
    Dim strNext As String

    lngIn = FindTopLevelKeyword(strFrom, " IN ")
    Do While lngIn > 0
        strNext = Left$(LTrim$(Mid$(strFrom, lngIn + 4)), 1)
        If strNext = "'" Or strNext = """" Then
            m_strSourceDatabase = Trim$(Mid$(strFrom, lngIn + 4))
            strFrom = Trim$(Left$(strFrom, lngIn - 1))
            Exit Sub
        End If
        lngIn = FindTopLevelKeywordFrom(strFrom, " IN ", lngIn + 4)
    Loop
End Sub


Private Sub ParseFromAndClauses(strAfterFrom As String)

    If DebugMode(True) Then On Error GoTo 0 Else On Error Resume Next

    Dim strUpper As String
    Dim lngWhere As Long
    Dim lngGroup As Long
    Dim lngHaving As Long
    Dim lngOrder As Long
    Dim lngPivot As Long
    Dim strFrom As String
    Dim strRemainder As String

    strUpper = UCase$(strAfterFrom)

    ' Find each clause boundary
    lngWhere = FindTopLevelKeyword(strAfterFrom, "WHERE ")
    lngGroup = FindTopLevelKeyword(strAfterFrom, "GROUP BY ")
    lngHaving = FindTopLevelKeyword(strAfterFrom, "HAVING ")
    lngOrder = FindTopLevelKeyword(strAfterFrom, "ORDER BY ")
    lngPivot = FindTopLevelKeyword(strAfterFrom, "PIVOT ")

    ' Find the end of the FROM clause
    Dim lngFromEnd As Long
    lngFromEnd = Len(strAfterFrom) + 1
    If lngWhere > 0 And lngWhere < lngFromEnd Then lngFromEnd = lngWhere
    If lngGroup > 0 And lngGroup < lngFromEnd Then lngFromEnd = lngGroup
    If lngHaving > 0 And lngHaving < lngFromEnd Then lngFromEnd = lngHaving
    If lngOrder > 0 And lngOrder < lngFromEnd Then lngFromEnd = lngOrder
    If lngPivot > 0 And lngPivot < lngFromEnd Then lngFromEnd = lngPivot

    strFrom = Trim$(Left$(strAfterFrom, lngFromEnd - 1))
    ParseSourceDatabaseClause strFrom
    ParseFromExpression strFrom

    ' WHERE
    If lngWhere > 0 Then
        Dim lngWhereEnd As Long
        lngWhereEnd = Len(strAfterFrom) + 1
        If lngGroup > lngWhere And lngGroup < lngWhereEnd Then lngWhereEnd = lngGroup
        If lngHaving > lngWhere And lngHaving < lngWhereEnd Then lngWhereEnd = lngHaving
        If lngOrder > lngWhere And lngOrder < lngWhereEnd Then lngWhereEnd = lngOrder
        If lngPivot > lngWhere And lngPivot < lngWhereEnd Then lngWhereEnd = lngPivot
        m_strWhere = WrapAccessWhere(Trim$(Mid$(strAfterFrom, lngWhere + 6, lngWhereEnd - lngWhere - 6)))
    End If

    ' GROUP BY
    If lngGroup > 0 Then
        Dim lngGroupEnd As Long
        lngGroupEnd = Len(strAfterFrom) + 1
        If lngHaving > lngGroup And lngHaving < lngGroupEnd Then lngGroupEnd = lngHaving
        If lngOrder > lngGroup And lngOrder < lngGroupEnd Then lngGroupEnd = lngOrder
        If lngPivot > lngGroup And lngPivot < lngGroupEnd Then lngGroupEnd = lngPivot
        ParseGroupByClause Trim$(Mid$(strAfterFrom, lngGroup + 9, lngGroupEnd - lngGroup - 9))
    End If

    ' HAVING
    If lngHaving > 0 Then
        Dim lngHavingEnd As Long
        lngHavingEnd = Len(strAfterFrom) + 1
        If lngOrder > lngHaving And lngOrder < lngHavingEnd Then lngHavingEnd = lngOrder
        If lngPivot > lngHaving And lngPivot < lngHavingEnd Then lngHavingEnd = lngPivot
        m_strHaving = WrapAccessWhere(Trim$(Mid$(strAfterFrom, lngHaving + 7, lngHavingEnd - lngHaving - 7)))
    End If

    ' ORDER BY
    If lngOrder > 0 Then
        Dim lngOrderEnd As Long
        lngOrderEnd = Len(strAfterFrom) + 1
        If lngPivot > lngOrder And lngPivot < lngOrderEnd Then lngOrderEnd = lngPivot
        ParseOrderByClause Trim$(Mid$(strAfterFrom, lngOrder + 9, lngOrderEnd - lngOrder - 9))
    End If

    ' PIVOT
    If lngPivot > 0 Then
        m_strPivotField = Trim$(Mid$(strAfterFrom, lngPivot + 6))
    End If

    CatchAny eelError, "Error parsing FROM/WHERE/GROUP/HAVING/ORDER/PIVOT clauses. " & SqlSnippet(), _
        ModuleName(Me) & ".ParseFromAndClauses"
End Sub


Private Sub ParseFromExpression(strFrom As String)
    ' Parse the FROM expression into tables and joins
    ' Handle Access-style nested parenthesized JOINs:
    '   FROM ((A INNER JOIN B ON ...) LEFT JOIN C ON ...)

    If DebugMode(True) Then On Error GoTo 0 Else On Error Resume Next

    Dim strWork As String
    Dim strUpper As String
    Dim lngJoinPos As Long
    Dim strJoinType As String
    Dim lngFlag As Long

    strWork = Trim$(strFrom)

    ' Strip trailing semicolons (Access emits "FROM ;" for table-less queries)
    Do While Right$(strWork, 1) = ";"
        strWork = RTrim$(Left$(strWork, Len(strWork) - 1))
    Loop

    ' Empty FROM clause means no source tables
    If Len(strWork) = 0 Then GoTo CleanUp

    ' Strip outer parentheses (Access wraps joins in multiple layers)
    Do While Left$(strWork, 1) = "(" And Right$(strWork, 1) = ")"
        If FindMatchingParen(strWork, 1) = Len(strWork) Then
            strWork = Mid$(strWork, 2, Len(strWork) - 2)
            strWork = Trim$(strWork)
        Else
            Exit Do
        End If
    Loop

    strUpper = UCase$(strWork)

    ' Top-level commas separate cartesian operands, and any operand may be a
    ' join group: "X, A INNER JOIN B ON ..." (how Access writes it) or
    ' "(A INNER JOIN B ON ...), X". Parse each operand on its own, in order.
    Dim asTables() As String
    Dim lngT As Long
    Dim strTblExpr As String
    Dim strInner As String
    asTables = SplitTopLevel(strWork, ",")
    For lngT = 0 To UBound(asTables)
        strTblExpr = Trim$(asTables(lngT))
        If Len(strTblExpr) > 0 Then
            strInner = StripOuterParens(strTblExpr)
            If StartsWithSelectKeyword(strInner) Then
                lngJoinPos = 0
            Else
                lngJoinPos = FindJoinKeyword(strInner, strJoinType, lngFlag)
            End If
            If lngJoinPos = 0 Then
                AddInputTable strTblExpr
            Else
                ParseJoinExpression strTblExpr
            End If
        End If
    Next lngT

CleanUp:
    CatchAny eelError, "Error parsing FROM expression. " & SqlSnippet(), _
        ModuleName(Me) & ".ParseFromExpression"
End Sub


Private Sub ParseJoinExpression(strExpr As String)
    ' Recursively parse join expressions

    If DebugMode(True) Then On Error GoTo 0 Else On Error Resume Next

    Dim strWork As String
    Dim strLeft As String
    Dim strRight As String
    Dim strOnExpr As String
    Dim strJoinType As String
    Dim lngFlag As Long
    Dim lngJoinPos As Long
    Dim lngOnPos As Long

    strWork = Trim$(strExpr)

    ' Strip outer parens
    Do While Left$(strWork, 1) = "(" And Right$(strWork, 1) = ")"
        If FindMatchingParen(strWork, 1) = Len(strWork) Then
            strWork = Mid$(strWork, 2, Len(strWork) - 2)
            strWork = Trim$(strWork)
        Else
            Exit Do
        End If
    Loop

    ' Find the LAST join at the top level (rightmost)
    lngJoinPos = FindLastJoinKeyword(strWork, strJoinType, lngFlag)

    If lngJoinPos = 0 Then
        ' Base case: single table
        AddInputTable strWork
        GoTo CleanUp
    End If

    ' Split at this join
    strLeft = Trim$(Left$(strWork, lngJoinPos - 1))
    strRight = Trim$(Mid$(strWork, lngJoinPos + Len(strJoinType)))

    ' Find ON clause in the right part
    lngOnPos = FindTopLevelKeyword(strRight, " ON ")
    If lngOnPos > 0 Then
        strOnExpr = Trim$(Mid$(strRight, lngOnPos + 4))
        strRight = Trim$(Left$(strRight, lngOnPos - 1))

        ' Detect multi-condition ON clauses (top-level AND/OR after stripping
        ' any single layer of outer parens). Access's dbMemo "SQL" field --
        ' the SQL View qdef -- cannot represent these; LoadFromText rejects
        ' them. We mark the composer so callers can force Design View for
        ' just this shape, even when no DesignLayout metadata is present.
        If HasTopLevelBoolean(strOnExpr) Then m_blnRequiresDesignView = True
    End If

    ' Recursively parse the left side (may have nested joins)
    ParseJoinExpression strLeft

    ' Recursively parse the right side (may also have nested joins
    ' in right-nested INNER JOIN chains)
    ParseJoinExpression strRight

    ' Record the join
    Dim dJoin As Dictionary
    Dim strLeftTable As String
    Dim strRightTable As String

    ' Try simple extraction from each side first. Whichever side is a plain
    ' table reference (no nested JOIN) is the authoritative source for that
    ' table name; the other (nested) side is then disambiguated from the ON
    ' clause by excluding the simple-extracted table. This handles all four
    ' combinations of simple/nested operands:
    '
    '   - Both simple: trivial -- use both directly.
    '   - Left simple, right nested: extract left from operand, use it to
    '     pick the OTHER ON-clause table as right (handles deep right-nested
    '     subtrees from cross-component connecting joins).
    '   - Left nested, right simple: extract right from operand, use it to
    '     pick the OTHER ON-clause table as left (handles standard left-
    '     nested chains thanks to FindLastJoinKeyword preferring rightmost).
    '   - Both nested: best-effort fallback to raw ON-clause ordering. Rare.
    '
    ' Multi-condition ON like "(B.x=A.y) AND (...)" is handled correctly here:
    ' the simple-side extraction is unaffected by ON-clause column order, and
    ' the disambiguation by exclusion yields the right table even if the
    ' first "=" sits on the wrong side.
    Dim strLeftSimple As String
    Dim strRightSimple As String
    Dim dJoinRefs As Dictionary
    strLeftSimple = TryExtractSimpleTable(strLeft)
    strRightSimple = TryExtractSimpleTable(strRight)
    Set dJoinRefs = BuildInputTableRefLookup()

    If Len(strLeftSimple) > 0 And Len(strRightSimple) > 0 Then
        strLeftTable = strLeftSimple
        strRightTable = strRightSimple
    ElseIf Len(strLeftSimple) > 0 Then
        strLeftTable = strLeftSimple
        strRightTable = OnClauseTableExcluding(strOnExpr, strLeftTable)
        ' Compound or expression ON clauses yield no extractable name for the
        ' nested side; recover a known InputTables ref rather than leaving it
        ' empty for the emitter.
        If Len(strRightTable) = 0 Then
            strRightTable = FindAlternateInputRefInCondition(strOnExpr, _
                dJoinRefs, strLeftTable)
        End If
    ElseIf Len(strRightSimple) > 0 Then
        strRightTable = strRightSimple
        strLeftTable = OnClauseTableExcluding(strOnExpr, strRightTable)
        If Len(strLeftTable) = 0 Then
            strLeftTable = FindAlternateInputRefInCondition(strOnExpr, _
                dJoinRefs, strRightTable)
        End If
    Else
        ' Both operands nested — resolve against known InputTables so a
        ' function-call operand cannot leave LeftTable/RightTable empty or
        ' filled with a garbage token from ExtractTableFromOnSide.
        ResolveConditionJoinTables strOnExpr, dJoinRefs, _
            vbNullString, vbNullString, strLeftTable, strRightTable
    End If

    Set dJoin = New Dictionary
    dJoin.Add "leftTable", strLeftTable
    dJoin.Add "rightTable", strRightTable
    dJoin.Add "expression", strOnExpr
    dJoin.Add "flag", lngFlag
    m_colJoins.Add dJoin

CleanUp:
    CatchAny eelError, "Error parsing JOIN expression. " & SqlSnippet(), _
        ModuleName(Me) & ".ParseJoinExpression"
End Sub


Private Sub AddInputTable(strTableExpr As String)
    Dim dTbl As Dictionary
    Dim strName As String
    Dim strAlias As String

    m_syntax.SplitTableRef strTableExpr, strName, strAlias
    If IsDerivedTableOperand(strTableExpr, strName) Then m_blnHasDerivedTable = True

    Set dTbl = New Dictionary
    dTbl.Add "name", strName
    dTbl.Add "alias", strAlias
    m_colInputTables.Add dTbl
End Sub


Private Sub ParseGroupByClause(strGroupBy As String)
    Dim asParts() As String
    Dim lngG As Long
    Dim dGrp As Dictionary

    asParts = SplitTopLevel(Trim$(strGroupBy), ",")
    For lngG = 0 To UBound(asParts)
        If Len(Trim$(asParts(lngG))) > 0 Then
            Set dGrp = New Dictionary
            dGrp.Add "expression", Trim$(asParts(lngG))
            dGrp.Add "groupLevel", 0
            m_colGroups.Add dGrp
        End If
    Next lngG
End Sub


Private Sub ParseOrderByClause(strOrderBy As String)
    Dim asParts() As String
    Dim lngO As Long
    Dim dOrd As Dictionary
    Dim strPart As String
    Dim blnDesc As Boolean

    asParts = SplitTopLevel(Trim$(strOrderBy), ",")
    For lngO = 0 To UBound(asParts)
        strPart = Trim$(asParts(lngO))
        If Len(strPart) > 0 Then
            blnDesc = False
            If Right$(UCase$(strPart), 5) = " DESC" Then
                blnDesc = True
                strPart = Trim$(Left$(strPart, Len(strPart) - 5))
            ElseIf Right$(UCase$(strPart), 4) = " ASC" Then
                strPart = Trim$(Left$(strPart, Len(strPart) - 4))
            End If
            Set dOrd = New Dictionary
            dOrd.Add "expression", strPart
            dOrd.Add "descending", blnDesc
            m_colOrderBy.Add dOrd
        End If
    Next lngO
End Sub


Private Sub ParsePivotFromOrderBy()
    ' For TRANSFORM queries, PIVOT comes after ORDER BY
    ' It may have already been parsed in ParseFromAndClauses
    ' No additional action needed here
End Sub


'=======================================================================================
' PRIVATE: Parsing utility functions (delegate to clsSqlSyntax)
'=======================================================================================

Private Function FindTopLevelKeyword(strSql As String, strKeyword As String) As Long
    FindTopLevelKeyword = m_syntax.FindTopLevelKeyword(strSql, strKeyword)
End Function


Private Function FindJoinKeyword(strExpr As String, ByRef strJoinType As String, ByRef lngFlag As Long) As Long
    FindJoinKeyword = m_syntax.FindJoinKeyword(strExpr, strJoinType, lngFlag)
End Function


Private Function FindLastJoinKeyword(strExpr As String, ByRef strJoinType As String, ByRef lngFlag As Long) As Long
    FindLastJoinKeyword = m_syntax.FindLastJoinKeyword(strExpr, strJoinType, lngFlag)
End Function


Private Function FindTopLevelKeywordFrom(strSql As String, strKeyword As String, lngStart As Long) As Long
    FindTopLevelKeywordFrom = m_syntax.FindTopLevelKeywordFrom(strSql, strKeyword, lngStart)
End Function


Private Function FindMatchingParen(strExpr As String, lngStart As Long) As Long
    FindMatchingParen = m_syntax.FindMatchingParen(strExpr, lngStart)
End Function


Private Function HasTopLevelBoolean(strExpr As String) As Boolean
    HasTopLevelBoolean = m_syntax.HasTopLevelBoolean(strExpr)
End Function


Private Function StripOuterParens(strExpr As String) As String
    StripOuterParens = m_syntax.StripOuterParens(strExpr)
End Function


Private Function StartsWithSelectKeyword(strExpr As String) As Boolean
    If UCase$(Left$(strExpr, 6)) <> "SELECT" Then Exit Function
    StartsWithSelectKeyword = Not m_syntax.IsIdentChar(Mid$(strExpr, 7, 1) & " ")
End Function


Private Function SplitTopLevel(strExpr As String, strDelim As String) As String()
    SplitTopLevel = m_syntax.SplitTopLevel(strExpr, strDelim)
End Function


Private Function UnBracket(strName As String) As String
    UnBracket = m_syntax.UnBracket(strName)
End Function


Private Function TryExtractSimpleTable(strTableExpr As String) As String
    TryExtractSimpleTable = m_syntax.TryExtractSimpleTable(strTableExpr)
End Function


Private Function OnClauseTableExcluding(strOnExpr As String, _
                                        strExcludeTable As String) As String
    OnClauseTableExcluding = m_syntax.OnClauseTableExcluding(strOnExpr, strExcludeTable)
End Function


Private Function ExtractTableFromOnSide(strOnExpr As String, blnLeftSide As Boolean) As String
    ExtractTableFromOnSide = m_syntax.ExtractTableFromOnSide(strOnExpr, blnLeftSide)
End Function


Private Function FindKeyword(strUpper As String, strKeyword As String, lngStart As Long) As Long
    ' Simple keyword find from a starting position
    FindKeyword = InStr(lngStart, strUpper, strKeyword, vbTextCompare)
End Function


Private Function UnquoteSqlString(strValue As String) As String
    strValue = Trim$(strValue)
    If Len(strValue) >= 2 Then
        If (Left$(strValue, 1) = "'" And Right$(strValue, 1) = "'") Or _
           (Left$(strValue, 1) = """" And Right$(strValue, 1) = """") Then
            strValue = Mid$(strValue, 2, Len(strValue) - 2)
        End If
    End If
    UnquoteSqlString = Replace$(strValue, "''", "'")
End Function


Private Function WrapAccessWhere(strCondition As String) As String
    ' Access wraps WHERE/HAVING in double parentheses: (((expr)))
    ' Compact the expression and wrap if not already wrapped.
    strCondition = CompactSql(Trim$(strCondition))
    If Left$(strCondition, 1) <> "(" Then
        WrapAccessWhere = "(((" & strCondition & ")))"
    Else
        WrapAccessWhere = strCondition
    End If
End Function


Private Function CompactSql(strExpr As String) As String
    ' Strip formatter-added spaces to match native .qdef compact formatting.
    ' Removes spaces after "(", before ")", and around operators
    ' (=, <>, <, >, <=, >=, *, +, -, /). Preserves spaces inside string
    ' literals and bracketed identifiers.
    Dim lngI As Long
    Dim lngLen As Long
    Dim strChar As String
    Dim cOut As New clsConcat
    Dim blnInDouble As Boolean
    Dim blnInSingle As Boolean
    Dim blnInBracket As Boolean

    lngLen = Len(strExpr)
    If lngLen = 0 Then Exit Function

    For lngI = 1 To lngLen
        strChar = Mid$(strExpr, lngI, 1)

        Select Case strChar
            Case """"
                If Not blnInSingle And Not blnInBracket Then
                    blnInDouble = Not blnInDouble
                End If
            Case "'"
                If Not blnInDouble And Not blnInBracket Then
                    blnInSingle = Not blnInSingle
                End If
            Case "["
                If Not blnInDouble And Not blnInSingle Then blnInBracket = True
            Case "]"
                If Not blnInDouble And Not blnInSingle Then blnInBracket = False
        End Select

        If blnInDouble Or blnInSingle Or blnInBracket Then
            cOut.Add strChar
        ElseIf strChar <> " " Then
            cOut.Add strChar
        Else
            ' This is a space outside a string literal.
            ' Check the surrounding characters to decide whether to keep it.
            Dim strPrev As String
            Dim strNext As String
            If lngI > 1 Then strPrev = Mid$(strExpr, lngI - 1, 1) Else strPrev = vbNullString
            If lngI < lngLen Then strNext = Mid$(strExpr, lngI + 1, 1) Else strNext = vbNullString

            If strPrev = "(" Or strNext = ")" Then
                ' Drop space after ( or before )
            ElseIf IsOperatorChar(strPrev) Or IsOperatorChar(strNext) Then
                ' Drop space adjacent to operators
            Else
                cOut.Add strChar
            End If
        End If
    Next lngI

    CompactSql = cOut.GetStr
End Function


Private Function IsOperatorChar(strCh As String) As Boolean
    IsOperatorChar = (strCh = "=" Or strCh = "<" Or strCh = ">" Or _
                      strCh = "*" Or strCh = "+" Or strCh = "-" Or strCh = "/")
End Function


Private Sub ParseTopClause(ByRef strRemainder As String)
    Dim lngSpace As Long
    Dim strTop As String

    strRemainder = Mid$(strRemainder, 5) ' Skip "TOP "
    lngSpace = InStr(1, strRemainder, " ")
    If lngSpace > 0 Then
        strTop = Left$(strRemainder, lngSpace - 1)
        strRemainder = Mid$(strRemainder, lngSpace + 1)
        If UCase$(Left$(strRemainder, 8)) = "PERCENT " Then
            m_lngTopPercent = CLng(strTop)
            m_lngOption = m_lngOption Or 48  ' TOP + PERCENT
            strRemainder = Mid$(strRemainder, 9)
        Else
            m_lngTopN = CLng(strTop)
            m_lngOption = m_lngOption Or 16  ' TOP
        End If
    End If
End Sub


'=======================================================================================
' PRIVATE: .qdef generation (Design View and SQL View formats)
'=======================================================================================

Private Sub EmitDesignViewQdef(cOut As clsConcat, dProperties As Dictionary, _
                               dColumns As Dictionary, dLayout As Dictionary)

    If DebugMode(True) Then On Error GoTo 0 Else On Error Resume Next

    ' Operation line
    cOut.Add "Operation =" & CStr(m_lngQueryType), vbCrLf

    ' Target table for action queries
    If Len(m_strTargetTable) > 0 Then
        cOut.Add "Name =""" & m_strTargetTable & """", vbCrLf
    End If

    ' Option
    cOut.Add "Option =" & CStr(m_lngOption), vbCrLf

    ' TOP N / TOP N PERCENT row count (Attribute 3 Name1 in MSysQueries)
    If m_lngTopN > 0 Then
        cOut.Add "RowCount =""" & CStr(m_lngTopN) & """", vbCrLf
    ElseIf m_lngTopPercent > 0 Then
        cOut.Add "RowCount =""" & CStr(m_lngTopPercent) & """", vbCrLf
    End If

    ' WHERE
    If Len(m_strWhere) > 0 Then
        EmitWrappedString cOut, "Where", m_strWhere
    End If

    ' HAVING
    If Len(m_strHaving) > 0 Then
        EmitWrappedString cOut, "Having", m_strHaving
    End If

    ' Input Tables (order preserved from SQL, which reflects MSysQueries.[Order])
    ' Each table emits a Name = line, optionally followed by an Alias = line
    ' when the SQL aliased it (e.g. "tbl AS tbl_1" in a self-join). Without
    ' the Alias line, Access stores both Attribute 5 rows with null Name2 and
    ' the Attribute 7 join rows collapse to leftTable == rightTable, which on
    ' the next export crashes BuildJoinChain (no graph root). Production
    ' validation found this affecting ~723 queries in a single database,
    ' across both SELECT and action query types.
    ' Always emit InputTables block (even when empty). Access SaveAsText does
    ' the same for Design View queries; omitting the empty block causes
    ' LoadFromText to silently drop OutputColumns on table-less SELECTs.
    cOut.Add "Begin InputTables", vbCrLf
    Dim dTbl As Dictionary
    For Each dTbl In m_colInputTables
        cOut.Add "    Name =""" & CStr(dTbl("name")) & """", vbCrLf
        If Len(Nz(dTbl("alias"), vbNullString)) > 0 Then
            cOut.Add "    Alias =""" & CStr(dTbl("alias")) & """", vbCrLf
        End If
    Next dTbl
    cOut.Add "End", vbCrLf

    ' Output Columns. A crosstab annotates each column with the role marker
    ' Access requires for Operation =6, so it gets its own emitter.
    If m_lngQueryType = 6 Then
        EmitCrosstabOutputColumns cOut
    ElseIf m_colOutputColumns.Count > 0 Then
        cOut.Add "Begin OutputColumns", vbCrLf
        Dim dCol As Dictionary
        For Each dCol In m_colOutputColumns
            If Len(dCol("alias")) > 0 Then
                cOut.Add "    Alias =""" & CStr(dCol("alias")) & """", vbCrLf
            End If
            If Len(dCol("targetName")) > 0 Then
                cOut.Add "    Name =""" & CStr(dCol("targetName")) & """", vbCrLf
            End If
            EmitWrappedString cOut, "    Expression", CompactSql(CStr(dCol("expression")))
        Next dCol
        cOut.Add "End", vbCrLf
    End If

    ' Parameters -- declared query parameters (MSysQueries Attribute 2). Access
    ' stores these in a Begin Parameters block immediately after the
    ' OutputColumns block for designer-built queries. LoadFromText rejects the
    ' block ("Expected: End of file. Found: Parameters.") when it appears after
    ' the Joins/OrderBy/Groups blocks, so it must be emitted here -- before
    ' Joins -- not merely before the properties. Omitting it entirely drops the
    ' PARAMETERS clause when a parameterized query takes the Design View path.
    EmitParameters cOut

    ' Joins — multi-condition ON clauses must be decomposed into separate
    ' rows because Access's Design View .qdef stores each condition as its
    ' own entry (separate Attribute 7 rows in MSysQueries).
    '
    ' Each split condition gets its own LeftTable/RightTable extracted from
    ' the condition expression, not the parent join's tables. Access stores
    ' each Attribute 7 row with the specific table pair that the condition
    ' references (e.g. ON (A.x = B.x) AND (A.x = C.x) becomes two rows:
    ' A-B and A-C). Reusing the parent join's tables for all conditions
    ' causes LoadFromText to create ambiguous internal references when one
    ' of the referenced tables is a saved query that internally uses a
    ' table also mentioned in another condition.
    If m_colJoins.Count > 0 Then
        cOut.Add "Begin Joins", vbCrLf
        Dim dJn As Dictionary
        Dim varCondition As Variant
        Dim strCondition As String
        Dim strCondLeft As String
        Dim strCondRight As String
        Dim dInputRefs As Dictionary
        Set dInputRefs = BuildInputTableRefLookup()
        For Each dJn In m_colJoins
            If HasTopLevelBoolean(CStr(dJn("expression"))) Then
                For Each varCondition In AndConditionLeaves(CStr(dJn("expression")))
                    strCondition = CStr(varCondition)
                    If Len(strCondition) > 0 Then
                        ResolveConditionJoinTables strCondition, dInputRefs, _
                            CStr(dJn("leftTable")), CStr(dJn("rightTable")), _
                            strCondLeft, strCondRight
                        WarnIfJoinRefMissing strCondLeft, dInputRefs
                        WarnIfJoinRefMissing strCondRight, dInputRefs
                        cOut.Add "    LeftTable =""" & strCondLeft & """", vbCrLf
                        cOut.Add "    RightTable =""" & strCondRight & """", vbCrLf
                        EmitWrappedString cOut, "    Expression", strCondition
                        cOut.Add "    Flag =" & CStr(dJn("flag")), vbCrLf
                    End If
                Next varCondition
            Else
                WarnIfJoinRefMissing CStr(dJn("leftTable")), dInputRefs
                WarnIfJoinRefMissing CStr(dJn("rightTable")), dInputRefs
                cOut.Add "    LeftTable =""" & CStr(dJn("leftTable")) & """", vbCrLf
                cOut.Add "    RightTable =""" & CStr(dJn("rightTable")) & """", vbCrLf
                EmitWrappedString cOut, "    Expression", CStr(dJn("expression"))
                cOut.Add "    Flag =" & CStr(dJn("flag")), vbCrLf
            End If
        Next dJn
        cOut.Add "End", vbCrLf
    End If

    ' ORDER BY
    If m_colOrderBy.Count > 0 Then
        cOut.Add "Begin OrderBy", vbCrLf
        Dim dOrd As Dictionary
        For Each dOrd In m_colOrderBy
            EmitWrappedString cOut, "    Expression", CStr(dOrd("expression"))
            If dOrd("descending") Then
                cOut.Add "    Flag =1", vbCrLf
            Else
                cOut.Add "    Flag =0", vbCrLf
            End If
        Next dOrd
        cOut.Add "End", vbCrLf
    End If

    ' GROUP BY
    If m_lngQueryType = 6 Then
        EmitCrosstabGroups cOut
    ElseIf m_colGroups.Count > 0 Then
        cOut.Add "Begin Groups", vbCrLf
        Dim dGrp As Dictionary
        For Each dGrp In m_colGroups
            EmitWrappedString cOut, "    Expression", CompactSql(CStr(dGrp("expression")))
            cOut.Add "    GroupLevel =" & CStr(dGrp("groupLevel")), vbCrLf
        Next dGrp
        cOut.Add "End", vbCrLf
    End If

    ' Properties -- these act as the delimiter between the query structure
    ' blocks and the Begin...End blocks (column metadata / layout).
    ' Always emit the full set of known properties with JSON overrides.
    EmitAllProperties cOut, dProperties

    ' Column metadata (synthesize from SQL if JSON doesn't have it)
    EmitColumnMetadata cOut, dColumns, True

    ' Layout
    If Not dLayout Is Nothing Then
        EmitDesignLayout cOut, dLayout
    End If

    CatchAny eelError, "Error emitting Design View qdef. " & SqlSnippet(), _
        ModuleName(Me) & ".EmitDesignViewQdef"

End Sub


'---------------------------------------------------------------------------------------
' Procedure : EmitCrosstabOutputColumns
' Author    : Adam Waller
' Date      : 8/12/2026
' Purpose   : Emit the Operation =6 OutputColumns block, where each column carries a
'           : GroupLevel marker naming its crosstab role.
'           :
'           : GroupLevel is a role, not a nesting depth: every row heading is 2 no
'           : matter how many there are, the single column heading is 1, and the
'           : aggregate carries none at all. The marker follows the expression it
'           : annotates. Order is fixed -- row headings in SELECT order, then the
'           : column heading, then the aggregate -- and the values match the
'           : Attribute 6 flags. Captured from Access; see the crosstab section of
'           : docs/access-query-storage.md.
'---------------------------------------------------------------------------------------
'
Private Sub EmitCrosstabOutputColumns(cOut As clsConcat)

    Dim dCol As Dictionary
    Dim strAgg As String
    Dim strAlias As String
    Dim lngAs As Long

    cOut.Add "Begin OutputColumns", vbCrLf

    ' Row headings -- for a crosstab the parsed SELECT list is exactly these.
    For Each dCol In m_colOutputColumns
        If Len(dCol("alias")) > 0 Then
            cOut.Add "    Alias =""" & CStr(dCol("alias")) & """", vbCrLf
        End If
        EmitWrappedString cOut, "    Expression", CompactSql(CStr(dCol("expression")))
        cOut.Add "    GroupLevel =2", vbCrLf
    Next dCol

    ' Column heading. A fixed heading list (PIVOT x In (1, 2, 3)) stays part of
    ' this expression; only the matching Groups row drops it.
    If Len(m_strPivotField) > 0 Then
        EmitWrappedString cOut, "    Expression", CompactSql(m_strPivotField)
        cOut.Add "    GroupLevel =1", vbCrLf
    End If

    ' Aggregate. Its alias is the TRANSFORM clause's own AS, which the parser
    ' leaves attached to the expression.
    strAgg = m_strTransformAgg
    lngAs = FindTopLevelKeyword(strAgg, " AS ")
    If lngAs > 0 Then
        strAlias = UnBracket(Trim$(Mid$(strAgg, lngAs + 4)))
        strAgg = Trim$(Left$(strAgg, lngAs - 1))
        cOut.Add "    Alias =""" & strAlias & """", vbCrLf
    End If
    If Len(strAgg) > 0 Then
        EmitWrappedString cOut, "    Expression", CompactSql(strAgg)
    End If

    cOut.Add "End", vbCrLf

End Sub


'---------------------------------------------------------------------------------------
' Procedure : EmitCrosstabGroups
' Author    : Adam Waller
' Date      : 8/12/2026
' Purpose   : Emit the Operation =6 Groups block, which repeats the same levels as
'           : OutputColumns. The GROUP BY entries are the row headings; the pivot
'           : field is appended even though it never appears in the SQL GROUP BY.
'---------------------------------------------------------------------------------------
'
Private Sub EmitCrosstabGroups(cOut As clsConcat)

    Dim dGrp As Dictionary

    If m_colGroups.Count = 0 And Len(m_strPivotField) = 0 Then Exit Sub

    cOut.Add "Begin Groups", vbCrLf

    For Each dGrp In m_colGroups
        EmitWrappedString cOut, "    Expression", CompactSql(CStr(dGrp("expression")))
        cOut.Add "    GroupLevel =2", vbCrLf
    Next dGrp

    If Len(m_strPivotField) > 0 Then
        EmitWrappedString cOut, "    Expression", CompactSql(PivotFieldWithoutHeadings())
        cOut.Add "    GroupLevel =1", vbCrLf
    End If

    cOut.Add "End", vbCrLf

End Sub


'---------------------------------------------------------------------------------------
' Procedure : PivotFieldWithoutHeadings
' Author    : Adam Waller
' Date      : 8/12/2026
' Purpose   : The pivot expression with any fixed heading list removed, which is the
'           : form the Groups block uses. `PIVOT x In (1, 2, 3)` groups on `x`.
'---------------------------------------------------------------------------------------
'
Private Function PivotFieldWithoutHeadings() As String

    Dim lngIn As Long

    PivotFieldWithoutHeadings = m_strPivotField
    lngIn = FindTopLevelKeyword(PivotFieldWithoutHeadings, " IN ")
    If lngIn > 0 Then
        PivotFieldWithoutHeadings = Trim$(Left$(PivotFieldWithoutHeadings, lngIn - 1))
    End If

End Function


Private Sub WarnIfJoinRefMissing(ByVal strRef As String, dInputRefs As Dictionary)
    If Len(strRef) = 0 Then Exit Sub
    If dInputRefs.Exists(strRef) Then Exit Sub
    AddBuilderWarning "Join reference '" & strRef & _
        "' not found in InputTables block; qdef may be rejected by LoadFromText. " & _
        SqlSnippet(), ModuleName(Me) & ".EmitDesignViewQdef"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : ResolveConditionJoinTables
' Author    : Adam Waller
' Date      : 8/10/2026
' Purpose   : Resolve LeftTable/RightTable for one ON condition. Candidates are
'           : whole pairs, ranked by whether they cover every InputTables ref
'           : named in the condition (the same invariant the round-trip harness
'           : checks):
'           :   1. Per-condition extraction, when both sides resolve to known
'           :      refs and the pair covers the condition. Required so a
'           :      cross-table condition wins over the parent pair.
'           :   2. The parent join's pair, when it covers the condition. Keeps
'           :      single-table predicates (tblB.ID > 0) and non-equi
'           :      conditions on the parent's orientation.
'           :   3. Extraction where available plus a ref named in the condition,
'           :      normalized to parent orientation when it is just a swap.
'           :      Outer-join Flag values (2=LEFT, 3=RIGHT) are orientation-
'           :      sensitive.
'           :   4. Neither covers: prefer the parent pair, else the mixed pair.
'---------------------------------------------------------------------------------------
'
Private Sub ResolveConditionJoinTables(ByVal strCondition As String, _
    ByVal dInputRefs As Dictionary, ByVal strParentLeft As String, _
    ByVal strParentRight As String, ByRef strLeft As String, ByRef strRight As String)

    Dim colRefs As Collection
    Dim strExtractLeft As String
    Dim strExtractRight As String
    Dim strMixedLeft As String
    Dim strMixedRight As String
    Dim blnParentPair As Boolean

    Set colRefs = CollectConditionInputRefs(strCondition, dInputRefs)
    strExtractLeft = ExtractedInputRef(strCondition, True, dInputRefs)
    strExtractRight = ExtractedInputRef(strCondition, False, dInputRefs)
    blnParentPair = (Len(strParentLeft) > 0 And Len(strParentRight) > 0)

    ' 1. Per-condition extraction
    If Len(strExtractLeft) > 0 And Len(strExtractRight) > 0 Then
        If PairCoversRefs(colRefs, strExtractLeft, strExtractRight) Then
            strLeft = strExtractLeft
            strRight = strExtractRight
            Exit Sub
        End If
    End If

    ' 2. Parent join pair
    If blnParentPair Then
        If PairCoversRefs(colRefs, strParentLeft, strParentRight) Then
            strLeft = strParentLeft
            strRight = strParentRight
            Exit Sub
        End If
    End If

    ' 3. Extraction plus a ref named in the condition
    strMixedLeft = strExtractLeft
    If Len(strMixedLeft) = 0 Then
        strMixedLeft = FirstRefExcluding(colRefs, strExtractRight)
    End If
    strMixedRight = strExtractRight
    If Len(strMixedRight) = 0 Then
        strMixedRight = FirstRefExcluding(colRefs, strMixedLeft)
    End If

    If Len(strMixedLeft) > 0 And Len(strMixedRight) > 0 Then
        If PairCoversRefs(colRefs, strMixedLeft, strMixedRight) Then
            If blnParentPair _
                And StrComp(strMixedLeft, strParentRight, vbTextCompare) = 0 _
                And StrComp(strMixedRight, strParentLeft, vbTextCompare) = 0 Then
                strLeft = strParentLeft
                strRight = strParentRight
            Else
                strLeft = strMixedLeft
                strRight = strMixedRight
            End If
            Exit Sub
        End If
    End If

    ' 4. Nothing covers the condition
    If blnParentPair Then
        strLeft = strParentLeft
        strRight = strParentRight
    Else
        strLeft = strMixedLeft
        strRight = strMixedRight
        If Len(strLeft) = 0 Then strLeft = strParentLeft
        If Len(strRight) = 0 Then strRight = strParentRight
    End If

End Sub


Private Function ExtractedInputRef(ByVal strCondition As String, _
    ByVal blnLeftSide As Boolean, ByVal dInputRefs As Dictionary) As String
    Dim strRef As String
    If dInputRefs Is Nothing Then Exit Function
    strRef = ExtractTableFromOnSide(strCondition, blnLeftSide)
    If Len(strRef) = 0 Then Exit Function
    If dInputRefs.Exists(strRef) Then ExtractedInputRef = strRef
End Function


Private Function PairCoversRefs(ByVal colRefs As Collection, _
    ByVal strLeft As String, ByVal strRight As String) As Boolean
    Dim varRef As Variant
    If colRefs Is Nothing Then
        PairCoversRefs = True
        Exit Function
    End If
    For Each varRef In colRefs
        If StrComp(CStr(varRef), strLeft, vbTextCompare) <> 0 _
            And StrComp(CStr(varRef), strRight, vbTextCompare) <> 0 Then
            Exit Function
        End If
    Next varRef
    PairCoversRefs = True
End Function


Private Function FirstRefExcluding(ByVal colRefs As Collection, _
    ByVal strExclude As String) As String
    Dim varRef As Variant
    If colRefs Is Nothing Then Exit Function
    For Each varRef In colRefs
        If Len(strExclude) = 0 _
            Or StrComp(CStr(varRef), strExclude, vbTextCompare) <> 0 Then
            FirstRefExcluding = CStr(varRef)
            Exit Function
        End If
    Next varRef
End Function


'---------------------------------------------------------------------------------------
' Procedure : FindAlternateInputRefInCondition
' Author    : Adam Waller
' Date      : 8/10/2026
' Purpose   : First InputTables ref named in strCondition other than strExclude.
'           : Used where a side could not be extracted (function-call operand)
'           : but the expression still names a known input table, e.g.
'           : DateAdd('yyyy', -1, cur.OrderDate).
'---------------------------------------------------------------------------------------
'
Private Function FindAlternateInputRefInCondition(ByVal strCondition As String, _
    ByVal dInputRefs As Dictionary, ByVal strExclude As String) As String
    FindAlternateInputRefInCondition = FirstRefExcluding( _
        CollectConditionInputRefs(strCondition, dInputRefs), strExclude)
End Function


'---------------------------------------------------------------------------------------
' Procedure : CollectConditionInputRefs
' Author    : Adam Waller
' Date      : 8/10/2026
' Purpose   : Distinct qualifiers of qualifier.field tokens in strCondition that
'           : exist in dInputRefs, in order of appearance. Bracketed qualifiers
'           : ([My Table].fld) are returned unbracketed.
'---------------------------------------------------------------------------------------
'
Private Function CollectConditionInputRefs(ByVal strCondition As String, _
    ByVal dInputRefs As Dictionary) As Collection

    Dim colRefs As New Collection
    Dim dSeen As New Dictionary
    Dim lngPos As Long
    Dim lngDot As Long
    Dim lngStart As Long
    Dim strTable As String
    Dim ch As String
    Dim lngBracket As Long

    Set CollectConditionInputRefs = colRefs
    If dInputRefs Is Nothing Then Exit Function
    dSeen.CompareMode = vbTextCompare

    lngPos = 1
    Do
        lngDot = InStr(lngPos, strCondition, ".")
        If lngDot = 0 Then Exit Do

        lngStart = lngDot - 1
        If lngStart >= 1 And Mid$(strCondition, lngStart, 1) = "]" Then
            lngBracket = InStrRev(strCondition, "[", lngStart)
            If lngBracket > 0 Then
                strTable = Mid$(strCondition, lngBracket + 1, lngStart - lngBracket - 1)
            Else
                strTable = vbNullString
            End If
        Else
            Do While lngStart >= 1
                ch = Mid$(strCondition, lngStart, 1)
                If ch Like "[A-Za-z0-9_]" Then
                    lngStart = lngStart - 1
                Else
                    Exit Do
                End If
            Loop
            strTable = Mid$(strCondition, lngStart + 1, lngDot - lngStart - 1)
        End If

        If Len(strTable) > 0 And Not IsNumeric(strTable) Then
            If dInputRefs.Exists(strTable) And Not dSeen.Exists(strTable) Then
                dSeen.Add strTable, True
                colRefs.Add strTable
            End If
        End If

        lngPos = lngDot + 1
    Loop

End Function


Private Function BuildInputTableRefLookup() As Dictionary
    Dim dTableRefs As New Dictionary
    Dim dTbl As Dictionary
    For Each dTbl In m_colInputTables
        If Len(CStr(dTbl("name"))) > 0 Then
            If Not dTableRefs.Exists(CStr(dTbl("name"))) Then dTableRefs.Add CStr(dTbl("name")), True
        End If
        If Len(Nz(dTbl("alias"), vbNullString)) > 0 Then
            If Not dTableRefs.Exists(CStr(dTbl("alias"))) Then dTableRefs.Add CStr(dTbl("alias")), True
        End If
    Next dTbl
    Set BuildInputTableRefLookup = dTableRefs
End Function


Private Sub EmitSqlViewQdef(cOut As clsConcat, dProperties As Dictionary, _
                            dColumns As Dictionary)

    If DebugMode(True) Then On Error GoTo 0 Else On Error Resume Next

    ' dbMemo "SQL" = "..." with line wrapping
    EmitDbMemoSql cOut, m_strRawSql

    ' Connect string (always present in SQL View, even if empty)
    cOut.Add "dbMemo ""Connect"" =""" & EscapeQdefString(m_strConnectString) & """", vbCrLf

    ' Properties
    EmitAllProperties cOut, dProperties

    ' Column metadata
    EmitColumnMetadata cOut, dColumns

    CatchAny eelError, "Error emitting SQL View qdef. " & SqlSnippet(), _
        ModuleName(Me) & ".EmitSqlViewQdef"

End Sub


Private Sub EmitDbMemoSql(cOut As clsConcat, strSql As String)

    If DebugMode(True) Then On Error GoTo 0 Else On Error Resume Next

    Dim strEscaped As String
    Dim lngPos As Long
    Dim lngLineLen As Long
    Dim strLine As String
    Dim blnFirst As Boolean

    ' Escape the SQL for .qdef format:
    ' - Escape backslashes as \\, double quotes as \", and tabs as \011
    '   (backslashes first, so escape markers added afterward stay single)
    ' - Replace CR+LF with \015\012 (added after escaping so the leading \ is literal)
    ' - Wrap in dbMemo "SQL" ="..." with continuation lines
    strEscaped = EscapeQdefString(strSql)
    strEscaped = Replace(strEscaped, vbCrLf, "\015\012")
    strEscaped = Replace(strEscaped, vbCr, "\015")
    strEscaped = Replace(strEscaped, vbLf, "\012")

    Const MAX_LINE As Long = 70
    blnFirst = True
    lngPos = 1

    Do While lngPos <= Len(strEscaped)
        If blnFirst Then
            lngLineLen = SafeBreak(strEscaped, lngPos, MAX_LINE)
            If lngPos + lngLineLen - 1 >= Len(strEscaped) Then
                strLine = Mid$(strEscaped, lngPos)
                cOut.Add "dbMemo ""SQL"" =""" & strLine & """", vbCrLf
                Exit Do
            Else
                strLine = Mid$(strEscaped, lngPos, lngLineLen)
                cOut.Add "dbMemo ""SQL"" =""" & strLine & """", vbCrLf
            End If
            blnFirst = False
        Else
            lngLineLen = SafeBreak(strEscaped, lngPos, MAX_LINE)
            If lngPos + lngLineLen - 1 >= Len(strEscaped) Then
                strLine = Mid$(strEscaped, lngPos)
                cOut.Add "    """ & strLine & """", vbCrLf
                Exit Do
            Else
                strLine = Mid$(strEscaped, lngPos, lngLineLen)
                cOut.Add "    """ & strLine & """", vbCrLf
            End If
        End If
        lngPos = lngPos + lngLineLen
    Loop

    CatchAny eelError, "Error emitting dbMemo SQL block. " & SqlSnippet(), _
        ModuleName(Me) & ".EmitDbMemoSql"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : SafeBreak
' Author    : Adam Waller
' Date      : 4/10/2026
' Purpose   : Returns a safe line length that does not split an escape sequence
'           : (\\, \011, \015, \012, \") across a line boundary. Access LoadFromText
'           : will misparse the file if a backslash escape spans two quoted
'           : segments.
'---------------------------------------------------------------------------------------
'
Private Function SafeBreak(strText As String, lngStart As Long, lngMaxLen As Long) As Long
    Dim lngEnd As Long
    Dim lngCheckPos As Long
    Dim lngI As Long
    Dim lngEscLen As Long

    lngEnd = lngStart + lngMaxLen - 1
    If lngEnd >= Len(strText) Then
        SafeBreak = Len(strText) - lngStart + 1
        Exit Function
    End If

    ' Scan backward from the break point looking for a backslash within
    ' the last 3 characters that could start an escape extending past
    ' the break. Escapes: \\ (2 chars), \" (2 chars), and \011/\015/\012 (4 chars).
    For lngI = 0 To 3
        lngCheckPos = lngEnd - lngI
        If lngCheckPos < lngStart Then Exit For

        If Mid$(strText, lngCheckPos, 1) = "\" Then
            lngEscLen = 1
            If lngCheckPos + 1 <= Len(strText) Then
                Dim strNext As String
                strNext = Mid$(strText, lngCheckPos + 1, 1)
                If strNext = """" Or strNext = "\" Then
                    lngEscLen = 2
                ElseIf lngCheckPos + 3 <= Len(strText) Then
                    Dim strSeq As String
                    strSeq = Mid$(strText, lngCheckPos + 1, 3)
                    If strSeq = "011" Or strSeq = "015" Or strSeq = "012" Then
                        lngEscLen = 4
                    End If
                End If
            End If

            If lngCheckPos + lngEscLen - 1 > lngEnd Then
                ' Escape extends past the break; move break before the backslash
                SafeBreak = lngCheckPos - lngStart
                If SafeBreak < 1 Then SafeBreak = lngMaxLen
                Exit Function
            Else
                Exit For
            End If
        End If
    Next lngI

    SafeBreak = lngMaxLen
End Function


Private Sub EmitAllProperties(cOut As clsConcat, dProperties As Dictionary)
    ' Emit the complete set of known query properties in native order.
    ' JSON values override defaults. Any extra JSON keys not in the
    ' known set are emitted afterward for future-proofing.

    If DebugMode(True) Then On Error GoTo 0 Else On Error Resume Next

    Dim dOverrides As Dictionary
    Set dOverrides = ResolvePropertyOverrides(dProperties)

    ' Emit known properties in native order with defaults
    EmitBoolProp cOut, "ReturnsRecords", GetPropOrDefault(dOverrides, "ReturnsRecords", "-1")
    cOut.Add "dbInteger ""ODBCTimeout"" =""" & GetPropOrDefault(dOverrides, "ODBCTimeout", "60") & """", vbCrLf

    ' Action queries get UseTransaction + FailOnError instead of the datasheet properties.
    ' Make-Table (type 2) is a hybrid: full datasheet set plus UseTransaction.
    If m_lngQueryType = 3 Or m_lngQueryType = 4 Or m_lngQueryType = 5 Then
        EmitBoolProp cOut, "UseTransaction", GetPropOrDefault(dOverrides, "UseTransaction", "-1")
        ' FailOnError only appears in native .qdef for UPDATE and DELETE, not INSERT
        If m_lngQueryType = 4 Or m_lngQueryType = 5 Then
            EmitBoolProp cOut, "FailOnError", GetPropOrDefault(dOverrides, "FailOnError", "0")
        Else
            GetPropOrDefault dOverrides, "FailOnError", vbNullString
        End If
        cOut.Add "dbByte ""Orientation"" =""" & GetPropOrDefault(dOverrides, "Orientation", "0") & """", vbCrLf
        ' These are optional for action queries; emit only if provided
        Dim strVal As String
        strVal = GetPropOrDefault(dOverrides, "OrderByOn", vbNullString)
        If Len(strVal) > 0 Then EmitBoolProp cOut, "OrderByOn", strVal
        strVal = GetPropOrDefault(dOverrides, "DefaultView", vbNullString)
        If Len(strVal) > 0 Then cOut.Add "dbByte ""DefaultView"" =""" & strVal & """", vbCrLf
        strVal = GetPropOrDefault(dOverrides, "FilterOnLoad", vbNullString)
        If Len(strVal) > 0 Then EmitBoolProp cOut, "FilterOnLoad", strVal
        strVal = GetPropOrDefault(dOverrides, "OrderByOnLoad", vbNullString)
        If Len(strVal) > 0 Then EmitBoolProp cOut, "OrderByOnLoad", strVal
        ' Consume datasheet-only properties that don't apply to action queries
        GetPropOrDefault dOverrides, "RecordsetType", vbNullString
        GetPropOrDefault dOverrides, "TotalsRow", vbNullString
    Else
        ' SELECT and Make-Table queries get the full datasheet property set
        cOut.Add "dbByte ""RecordsetType"" =""" & GetPropOrDefault(dOverrides, "RecordsetType", "0") & """", vbCrLf
        EmitBoolProp cOut, "OrderByOn", GetPropOrDefault(dOverrides, "OrderByOn", "0")
        cOut.Add "dbByte ""Orientation"" =""" & GetPropOrDefault(dOverrides, "Orientation", "0") & """", vbCrLf
        cOut.Add "dbByte ""DefaultView"" =""" & GetPropOrDefault(dOverrides, "DefaultView", "2") & """", vbCrLf
        EmitBoolProp cOut, "FilterOnLoad", GetPropOrDefault(dOverrides, "FilterOnLoad", "0")
        EmitBoolProp cOut, "OrderByOnLoad", GetPropOrDefault(dOverrides, "OrderByOnLoad", "-1")
        EmitBoolProp cOut, "TotalsRow", GetPropOrDefault(dOverrides, "TotalsRow", "0")
        ' Make-Table queries also get UseTransaction after the datasheet properties
        If m_lngQueryType = 2 Then
            EmitBoolProp cOut, "UseTransaction", GetPropOrDefault(dOverrides, "UseTransaction", "-1")
        End If
        ' Consume action-query-only properties
        GetPropOrDefault dOverrides, "UseTransaction", vbNullString
        GetPropOrDefault dOverrides, "FailOnError", vbNullString
    End If

    ' Emit non-default extras that aren't in the known set
    Dim varKey As Variant
    For Each varKey In dOverrides.Keys
        Select Case CStr(varKey)
            Case "ReturnsRecords", "ODBCTimeout", "RecordsetType", "OrderByOn", _
                 "Orientation", "DefaultView", "FilterOnLoad", "OrderByOnLoad", _
                 "TotalsRow", "UseTransaction", "FailOnError"
                ' Already emitted above
            Case "MaxRecords"
                cOut.Add "dbLong ""MaxRecords"" =""" & dOverrides(varKey) & """", vbCrLf
            Case "RecordLocks"
                ' SaveAsText does not write RecordLocks, but LoadFromText accepts this
                ' line and the property survives (measured with Access 16, 32-bit).
                cOut.Add "dbByte ""RecordLocks"" =""" & dOverrides(varKey) & """", vbCrLf
            Case "NoFormat"
                EmitBoolProp cOut, "NoFormat", dOverrides(varKey)
            Case "RowHeight"
                cOut.Add "dbInteger ""RowHeight"" =""" & dOverrides(varKey) & """", vbCrLf
            Case Else
                ' Unrecognized properties are typically LvProp-only datasheet
                ' styling (colors, themes, tints) that LoadFromText cannot
                ' reconstruct with correct types. Skip them to avoid type
                ' corruption on round-trip. Non-default values are preserved
                ' in the JSON for reference.
        End Select
    Next varKey

    CatchAny eelError, "Error emitting query properties. " & SqlSnippet(), _
        ModuleName(Me) & ".EmitAllProperties"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : EscapeQdefString
' Author    : Adam Waller
' Date      : 4/20/2026
' Purpose   : Escape a string value for inclusion inside a "..." segment of a
'           : .qdef text file. Doubles backslashes first (so `\` becomes `\\`),
'           : then escapes embedded double quotes (so `"` becomes `\"`) and tabs
'           : (as octal `\011`). The order matters -- escape markers added after
'           : the first replacement must remain single backslashes for LoadFromText.
'---------------------------------------------------------------------------------------
'
Private Function EscapeQdefString(strValue As String) As String
    Dim s As String
    s = Replace(strValue, "\", "\\")
    s = Replace(s, """", "\""")
    s = Replace(s, vbTab, "\011")
    EscapeQdefString = s
End Function


Private Function ResolvePropertyOverrides(dProperties As Dictionary) As Dictionary
    ' Flatten JSON property values: unwrap {Type, Value} dictionaries
    ' from LvProp parser into plain string values.
    Dim dResult As New Dictionary
    If dProperties Is Nothing Then
        Set ResolvePropertyOverrides = dResult
        Exit Function
    End If
    Dim varKey As Variant
    Dim varVal As Variant
    For Each varKey In dProperties.Keys
        If TypeOf dProperties(varKey) Is Dictionary Then
            varVal = dProperties(varKey)("Value")
        Else
            varVal = dProperties(varKey)
        End If
        ' Normalize boolean values to Access format
        Select Case CStr(varKey)
            Case "ReturnsRecords", "OrderByOn", "FilterOnLoad", "OrderByOnLoad", _
                 "TotalsRow", "UseTransaction", "FailOnError", "NoFormat"
                dResult.Add CStr(varKey), BoolToAccessStr(varVal)
            Case Else
                dResult.Add CStr(varKey), CStr(varVal)
        End Select
    Next varKey
    Set ResolvePropertyOverrides = dResult
End Function


Private Function BoolToAccessStr(varValue As Variant) As String
    If IsNumeric(varValue) Then
        If CLng(varValue) <> 0 Then BoolToAccessStr = "-1" Else BoolToAccessStr = "0"
    ElseIf VarType(varValue) = vbBoolean Then
        If CBool(varValue) Then BoolToAccessStr = "-1" Else BoolToAccessStr = "0"
    ElseIf VarType(varValue) = vbString Then
        If varValue = "-1" Or LCase$(varValue) = "true" Then
            BoolToAccessStr = "-1"
        Else
            BoolToAccessStr = "0"
        End If
    Else
        BoolToAccessStr = CStr(varValue)
    End If
End Function


Private Function GetPropOrDefault(dOverrides As Dictionary, strKey As String, strDefault As String) As String
    If dOverrides.Exists(strKey) Then
        GetPropOrDefault = dOverrides(strKey)
        dOverrides.Remove strKey
    Else
        GetPropOrDefault = strDefault
    End If
End Function


Private Sub EmitBoolProp(cOut As clsConcat, strName As String, varValue As Variant)
    Dim strVal As String
    If IsNumeric(varValue) Then
        If CLng(varValue) <> 0 Then strVal = "-1" Else strVal = "0"
    ElseIf VarType(varValue) = vbBoolean Then
        If CBool(varValue) Then strVal = "-1" Else strVal = "0"
    Else
        strVal = CStr(varValue)
    End If
    cOut.Add "dbBoolean """ & strName & """ =""" & strVal & """", vbCrLf
End Sub


Private Sub EmitColumnMetadata(cOut As clsConcat, dColumns As Dictionary, _
                               Optional blnSynthesize As Boolean = False)
    ' Column metadata block: required structural delimiter between properties
    ' and the layout block. If JSON Columns are available (from LvProp), use
    ' those. Otherwise, synthesize from the decomposed SQL structure when
    ' blnSynthesize is True (Design View only).

    If DebugMode(True) Then On Error GoTo 0 Else On Error Resume Next

    ' When we have JSON column data, use it as-is
    If Not dColumns Is Nothing Then
        If dColumns.Count > 0 Then
            EmitColumnBlock cOut, dColumns
            GoTo CleanUp
        End If
    End If

    ' For SQL View, only emit if we have JSON data (already handled above)
    If Not blnSynthesize Then GoTo CleanUp

    ' Synthesize column metadata from SQL structure (Design View)
    Dim dSynthesized As New Dictionary
    Dim dOutCol As Dictionary
    Dim strColName As String

    ' Add output columns
    For Each dOutCol In m_colOutputColumns
        ' UPDATE queries: use the qualified targetName (e.g., tblCarsPrice.Price)
        ' INSERT queries: use expression/alias + add targetTable.targetField
        ' SELECT/DELETE: use expression or alias
        If m_lngQueryType = 4 And Len(dOutCol("targetName")) > 0 Then
            strColName = CStr(dOutCol("targetName"))
        ElseIf Len(dOutCol("alias")) > 0 Then
            strColName = CStr(dOutCol("alias"))
        Else
            strColName = CStr(dOutCol("expression"))
        End If
        If Not dSynthesized.Exists(strColName) Then
            Dim dEntry As Dictionary
            Set dEntry = New Dictionary
            dEntry.Add "AggregateType", -1
            dSynthesized.Add strColName, dEntry
        End If
        ' For INSERT queries, also add qualified targetTable.targetField entry
        If m_lngQueryType = 3 And Len(m_strTargetTable) > 0 And Len(dOutCol("targetName")) > 0 Then
            Dim strTargetQual As String
            strTargetQual = m_strTargetTable & "." & CStr(dOutCol("targetName"))
            If Not dSynthesized.Exists(strTargetQual) Then
                Dim dTargetEntry As Dictionary
                Set dTargetEntry = New Dictionary
                dTargetEntry.Add "AggregateType", -1
                dSynthesized.Add strTargetQual, dTargetEntry
            End If
        End If
    Next dOutCol

    ' Add WHERE-referenced fields that aren't already in the output list
    If Len(m_strWhere) > 0 Then
        AddWhereFieldsToColumns dSynthesized
    End If

    ' Always emit the block (even if empty, it acts as a structural delimiter)
    EmitColumnBlock cOut, dSynthesized

CleanUp:
    CatchAny eelError, "Error emitting column metadata. " & SqlSnippet(), _
        ModuleName(Me) & ".EmitColumnMetadata"
End Sub


Private Sub EmitColumnBlock(cOut As clsConcat, dColumns As Dictionary)
    Dim varCol As Variant
    Dim varProp As Variant

    cOut.Add "Begin", vbCrLf
    For Each varCol In dColumns.Keys
        Dim dCol As Dictionary
        Set dCol = dColumns(varCol)
        cOut.Add "    Begin", vbCrLf
        cOut.Add "        dbText ""Name"" =""" & CStr(varCol) & """", vbCrLf

        ' Emit properties in stored order, holding AggregateType for last. Name order
        ' is safe here, unlike table fields: the query designer does not reset lookup
        ' properties created before DisplayControl (docs/access-query-storage.md).
        For Each varProp In dCol.Keys
            If varProp <> "AggregateType" Then
                EmitColumnProperty cOut, CStr(varProp), dCol(varProp)
            End If
        Next varProp

        cOut.Add "        dbLong ""AggregateType"" =""" & _
            CStr(Nz(dCol("AggregateType"), -1)) & """", vbCrLf
        cOut.Add "    End", vbCrLf
    Next varCol
    cOut.Add "End", vbCrLf
End Sub


Private Sub EmitColumnProperty(cOut As clsConcat, strName As String, varValue As Variant)
    Dim strType As String
    Dim strVal As String

    ' Determine the QDEF type prefix
    If IsObject(varValue) Then
        ' Custom property stored as {"Type": "dbMemo", "Value": ...}
        Dim dTyped As Dictionary
        Set dTyped = varValue
        strType = CStr(dTyped("Type"))
        strVal = CStr(Nz(dTyped("Value")))
    Else
        ' Known property — look up the type from the translation table
        strType = KnownColumnQdefType(strName)
        If Len(strType) = 0 Then strType = "dbMemo"
        strVal = CStr(Nz(varValue))
    End If

    ' Format and emit the value based on type
    Select Case strType
        Case "dbBoolean"
            cOut.Add "        dbBoolean """ & strName & """ =""" & _
                IIf(Val(strVal) <> 0, "-1", "0") & """", vbCrLf
        Case "dbMemo", "dbText"
            EmitWrappedString cOut, "        " & strType & " """ & strName & """", strVal
        Case Else
            cOut.Add "        " & strType & " """ & strName & """ =""" & strVal & """", vbCrLf
    End Select
End Sub


Private Function KnownColumnQdefType(strName As String) As String
    Select Case strName
        Case "AggregateType":    KnownColumnQdefType = "dbLong"
        Case "ColumnWidth":      KnownColumnQdefType = "dbInteger"
        Case "ColumnHidden":     KnownColumnQdefType = "dbBoolean"
        Case "ColumnOrder":      KnownColumnQdefType = "dbInteger"
        Case "Caption":          KnownColumnQdefType = "dbMemo"
        Case "Description":      KnownColumnQdefType = "dbMemo"
        Case "TextAlign":        KnownColumnQdefType = "dbByte"
        Case "DisplayControl":   KnownColumnQdefType = "dbInteger"
        Case "ResultType":       KnownColumnQdefType = "dbInteger"
        Case "CurrencyLCID":     KnownColumnQdefType = "dbLong"
        Case "ShowDatePicker":   KnownColumnQdefType = "dbInteger"
        Case "IMEMode":          KnownColumnQdefType = "dbInteger"
        Case "IMESentenceMode":  KnownColumnQdefType = "dbInteger"
    End Select
End Function


Private Sub AddWhereFieldsToColumns(dColumns As Dictionary)
    ' Extract table.field references from the WHERE clause and add them
    ' as columns if not already present.
    Dim strWhere As String
    Dim lngI As Long
    Dim lngLen As Long
    Dim lngStart As Long
    Dim strToken As String
    Dim blnInDouble As Boolean
    Dim blnInSingle As Boolean
    Dim blnInBracket As Boolean

    strWhere = m_strWhere
    lngLen = Len(strWhere)
    lngStart = 0

    For lngI = 1 To lngLen
        Dim strCh As String
        strCh = Mid$(strWhere, lngI, 1)
        ' A bracketed name is one piece of a token, spaces and parentheses included
        If blnInBracket Then
            If strCh = "]" Then blnInBracket = False
            GoTo NextChar
        End If
        If strCh = """" And Not blnInSingle Then
            blnInDouble = Not blnInDouble
        ElseIf strCh = "'" And Not blnInDouble Then
            blnInSingle = Not blnInSingle
        End If
        If blnInDouble Or blnInSingle Then GoTo NextChar

        ' Look for table.field patterns: word characters, bracketed names, and dots
        If strCh = "[" Then
            blnInBracket = True
            If lngStart = 0 Then lngStart = lngI
        ElseIf IsIdentChar(strCh) Or strCh = "." Then
            If lngStart = 0 Then lngStart = lngI
        Else
            If lngStart > 0 Then
                strToken = Mid$(strWhere, lngStart, lngI - lngStart)
                ' Only add if it looks like table.field (contains a dot)
                If InStr(1, strToken, ".") > 0 And Not IsNumeric(strToken) Then
                    If Not dColumns.Exists(strToken) Then
                        Dim dEntry As Dictionary
                        Set dEntry = New Dictionary
                        dEntry.Add "AggregateType", -1
                        dColumns.Add strToken, dEntry
                    End If
                End If
                lngStart = 0
            End If
        End If
NextChar:
    Next lngI

    ' Handle trailing token
    If lngStart > 0 Then
        strToken = Mid$(strWhere, lngStart)
        If InStr(1, strToken, ".") > 0 And Not IsNumeric(strToken) Then
            If Not dColumns.Exists(strToken) Then
                Dim dEntryFinal As Dictionary
                Set dEntryFinal = New Dictionary
                dEntryFinal.Add "AggregateType", -1
                dColumns.Add strToken, dEntryFinal
            End If
        End If
    End If
End Sub


Private Function IsIdentChar(strCh As String) As Boolean
    IsIdentChar = m_syntax.IsIdentChar(strCh)
End Function


Private Sub EmitDesignLayout(cOut As clsConcat, dLayout As Dictionary)
    ' Design View layout block

    If DebugMode(True) Then On Error GoTo 0 Else On Error Resume Next

    If dLayout Is Nothing Then GoTo CleanUp

    cOut.Add "Begin", vbCrLf

    ' Window rect
    If dLayout.Exists("state") Then
        cOut.Add "    State =" & CStr(dLayout("state")), vbCrLf
    Else
        cOut.Add "    State =0", vbCrLf
    End If

    ' Window coordinates
    If dLayout.Exists("window") Then
        Dim dWin As Dictionary
        Set dWin = dLayout("window")
        cOut.Add "    Left =" & CStr(dWin("left")), vbCrLf
        cOut.Add "    Top =" & CStr(dWin("top")), vbCrLf
        cOut.Add "    Right =" & CStr(dWin("right")), vbCrLf
        cOut.Add "    Bottom =" & CStr(dWin("bottom")), vbCrLf
    End If

    ' Designer pane coordinates
    If dLayout.Exists("designerPane") Then
        Dim dPane As Dictionary
        Set dPane = dLayout("designerPane")
        cOut.Add "    Left =" & CStr(dPane("left")), vbCrLf
        cOut.Add "    Top =" & CStr(dPane("top")), vbCrLf
        cOut.Add "    Right =" & CStr(dPane("right")), vbCrLf
        cOut.Add "    Bottom =" & CStr(dPane("bottom")), vbCrLf
    End If

    ' Grid origin. LoadFromText requires Left before Top here; emitting Top
    ' first fails the whole Design View import with "Expected: 'Left'".
    If dLayout.Exists("gridLeft") Then
        cOut.Add "    Left =" & CStr(dLayout("gridLeft")), vbCrLf
        cOut.Add "    Top =" & CStr(dLayout("gridTop")), vbCrLf
    End If

    ' Columns shown
    If dLayout.Exists("columnsShown") Then
        cOut.Add "    ColumnsShown =" & CStr(dLayout("columnsShown")), vbCrLf
    End If

    ' Table entries
    If dLayout.Exists("tables") Then
        Dim colTables As Collection
        Dim dTbl As Dictionary
        Set colTables = dLayout("tables")
        For Each dTbl In colTables
            cOut.Add "    Begin", vbCrLf
            cOut.Add "        Left =" & CStr(dTbl("left")), vbCrLf
            cOut.Add "        Top =" & CStr(dTbl("top")), vbCrLf
            cOut.Add "        Right =" & CStr(dTbl("right")), vbCrLf
            cOut.Add "        Bottom =" & CStr(dTbl("bottom")), vbCrLf
            cOut.Add "        Top =" & CStr(dTbl("scrollTop")), vbCrLf
            cOut.Add "        Name =""" & CStr(dTbl("name")) & """", vbCrLf
            cOut.Add "        Name =""" & Nz(dTbl("alias"), vbNullString) & """", vbCrLf
            cOut.Add "    End", vbCrLf
        Next dTbl
    End If

    cOut.Add "End", vbCrLf

CleanUp:
    CatchAny eelError, "Error emitting design layout. " & SqlSnippet(), _
        ModuleName(Me) & ".EmitDesignLayout"
End Sub


Private Sub EmitWrappedString(cOut As clsConcat, strTag As String, strValue As String)
    ' Emit a potentially long string value with .qdef line wrapping.
    ' Embedded backslashes are escaped as \\ and double quotes as \" so that
    ' Access LoadFromText reads back the original string. Backslashes must be
    ' escaped before quotes (otherwise the backslash from \" would be re-doubled).
    Const MAX_LINE As Long = 70
    Dim lngPos As Long
    Dim lngLineLen As Long
    Dim strLine As String
    Dim strEscaped As String

    strEscaped = EscapeQdefString(strValue)

    If Len(strEscaped) <= MAX_LINE Then
        cOut.Add strTag & " =""" & strEscaped & """", vbCrLf
    Else
        lngPos = 1
        lngLineLen = SafeBreak(strEscaped, lngPos, MAX_LINE)
        cOut.Add strTag & " =""" & Mid$(strEscaped, 1, lngLineLen) & """", vbCrLf
        lngPos = lngLineLen + 1
        Do While lngPos <= Len(strEscaped)
            lngLineLen = SafeBreak(strEscaped, lngPos, MAX_LINE)
            If lngPos + lngLineLen - 1 >= Len(strEscaped) Then
                strLine = Mid$(strEscaped, lngPos)
            Else
                strLine = Mid$(strEscaped, lngPos, lngLineLen)
            End If
            cOut.Add "    """ & strLine & """", vbCrLf
            lngPos = lngPos + lngLineLen
        Loop
    End If
End Sub


'=======================================================================================
' PUBLIC: Properties for accessing internal state after decomposition
'=======================================================================================

Public Property Get RawSQL() As String
    RawSQL = m_strRawSql
End Property

Public Property Let RawSQL(strValue As String)
    m_strRawSql = strValue
End Property

Public Property Get ConnectString() As String
    ConnectString = m_strConnectString
End Property

Public Property Let ConnectString(strValue As String)
    m_strConnectString = strValue
End Property

Public Property Get QueryType() As Long
    QueryType = m_lngQueryType
End Property

Public Property Get ParsedOptionFlag() As Long
    ParsedOptionFlag = m_lngOption
End Property

Public Property Get ReconstructedOptionFlag() As Long
    ReconstructedOptionFlag = m_lngReconstructedOptionFlag
End Property

Public Property Get OutputColumnCount() As Long
    If m_colOutputColumns Is Nothing Then
        OutputColumnCount = 0
    Else
        OutputColumnCount = m_colOutputColumns.Count
    End If
End Property

' Mask of the Attribute 3 bits that SQL text can express, so callers comparing a
' .json OptionFlag against a .sql use the same definition this class does.
Public Property Get SqlRepresentableOptionBits() As Long
    SqlRepresentableOptionBits = OPTION_BITS_FROM_SQL
End Property

' True when bit 1 of ParsedOptionFlag is an implicit bare `*` rather than an
' explicit `*` beside named columns. Exports drop the flag in that case.
Public Property Get ImplicitOutputAllFields() As Boolean
    ImplicitOutputAllFields = IsImplicitOutputAllFields()
End Property

' Declared query parameters, as a collection of {name, type, flag} dictionaries.
' Name and type are verbatim from the PARAMETERS clause; flag is the DAO data type.
Public Property Get Parameters() As Collection
    If m_colParameters Is Nothing Then Set m_colParameters = New Collection
    Set Parameters = m_colParameters
End Property

Public Property Get IsPassThrough() As Boolean
    IsPassThrough = m_blnIsPassThrough
End Property
