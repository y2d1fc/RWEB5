Attribute VB_Name = "DataAccess"
Option Explicit

Public Type Version
    Major As Integer
    Minor As Integer
End Type

Private Const SQL_DATE_FORMAT As String = "yyyyMMdd hh:mm:ss"
Private strSQL As String

Public Sub GenerateTableAndFieldNames(ByRef Table As ViewTable, ByRef Fields As XArrayDB)
        
    Dim strTableID As String
    With Table
        strSQL = "Insert Into TABLE_NAMES(TABLE_NAME, RWEB_ALIAS, USER_ALIAS, KEY_FIELD, ALIAS_FIELD) " & _
            "Values('" & .SQLTableName & "', '" & .TableAlias & "', NULL, '" & .KeyField & "', '" & .AliasField & "')"
        SQLConnectionQuery.Execute strSQL
    End With
    strTableID = GetTableIDByTableAlias(Table.TableAlias)
        
    Dim i As Integer, intMax As Integer
    intMax = Fields.UpperBound(1)
    For i = 0 To intMax
        With Fields
            strSQL = "Insert Into FIELD_NAMES(TABLE_ID, " & _
                "SEQUENCE, FIELD_NAME, RWEB_ALIAS, " & _
                "USER_ALIAS, DATA_TYPE, UNIT_GROUP, " & _
                "DEFAULT_FORMAT, NO_QUERY, FIELD_GROUP) " & _
                "Values('" & strTableID & "', " & _
                "0, '" & .Value(i, 0) & "', '" & .Value(i, 1) & "', " & _
                "NULL, " & .Value(i, 2) & ", " & .Value(i, 3) & ", " & _
                "'', " & IIf(.Value(i, 4) = True, "1", "0") & ", '" & .Value(i, 5) & "')"
            SQLConnectionQuery.Execute strSQL
        End With
    Next i
        
End Sub

Public Sub UpdateTableAndFieldNames(ByRef Table As ViewTable)

    strSQL = "Update TABLE_NAMES " & _
        "Set TABLE_NAME = '" & Table.SQLTableName & "', " & _
        "RWEB_ALIAS = '" & Table.TableAlias & "', " & _
        "USER_ALIAS = '" & Table.TableAlias & "', " & _
        "KEY_FIELD = '" & Table.KeyField & "', " & _
        "ALIAS_FIELD = '" & Table.AliasField & "' " & _
        "Where TABLE_ID = '" & Table.TableId & "'"
    SQLConnectionQuery.Execute strSQL

    Dim objFields As Collection
    Set objFields = Table.GetViewTableFields

    Dim objField As ViewTableField
    For Each objField In objFields
        With objField
            strSQL = "Update FIELD_NAMES " & _
                "SET FIELD_NAME = '" & .SQLFieldName & "', " & _
                "RWEB_ALIAS = '" & .FieldAlias & "', " & _
                "USER_ALIAS = '" & .FieldAlias & "', " & _
                "DATA_TYPE = '" & .DataType & "', " & _
                "UNIT_GROUP = " & CStr(.UnitGroup) & ", " & _
                "DEFAULT_FORMAT = '" & .FormatString & "', " & _
                "NO_QUERY = " & IIf(.IsNoQuery, "1", "0") & ", " & _
                "FIELD_GROUP = '" & .FieldGroup & "' " & _
                "WHERE FIELD_ID = '" & .FieldID & "'"
        End With
        SQLConnectionQuery.Execute strSQL
    Next objField

End Sub

Public Sub DeleteTableAndFieldNames(ByRef Table As ViewTable)
                
    On Error GoTo ErrorHandler
    
    'todo:
    '1. scan all templates
    '2. scan all links
    
    SQLConnectionQuery.BeginTrans
    strSQL = "Delete From FIELD_NAMES Where TABLE_ID = '" & Table.TableId & "'"
    SQLConnectionQuery.Execute strSQL
    strSQL = "Delete From TABLE_NAMES Where TABLE_ID = '" & Table.TableId & "'"
    SQLConnectionQuery.Execute strSQL
    SQLConnectionQuery.CommitTrans
    
    Exit Sub
    
ErrorHandler:
    
    SQLConnectionQuery.RollbackTrans
    Err.Raise Err.Number, Err.Source, Err.Description
    
End Sub

Public Function GetTableIDByTableAlias(ByVal TableAlias As String) As String
    
    Dim adr As ADODB.Recordset
    Set adr = New ADODB.Recordset
    
    strSQL = "Select TABLE_ID from TABLE_NAMES Where RWEB_ALIAS = '" & TableAlias & "'"
    adr.Open strSQL, SQLConnectionQuery, adOpenForwardOnly, adLockReadOnly
    
    If Not adr.EOF Then
        GetTableIDByTableAlias = adr(0)
    End If
    adr.Close
    
End Function

Public Function IsTableExist(ByRef Connection As ADODB.Connection, ByVal TableName As String) As Boolean
    
    Dim adr As ADODB.Recordset
    Set adr = New ADODB.Recordset
    
    strSQL = "Select * From SysObjects Where Name = '" & TableName & "' and XType = 'U'"
    adr.Open strSQL, Connection, adOpenStatic, adLockReadOnly
    
    IsTableExist = Not adr.EOF
    
    adr.Close
    Set adr = Nothing
    
End Function

Public Function GetTableNames(ByRef Connection As ADODB.Connection) As ADODB.Recordset

    Dim adr As ADODB.Recordset
    Set adr = New ADODB.Recordset
    adr.CursorLocation = adUseClient
    
    strSQL = "select name from sysobjects where xtype = 'U' order by name"
    adr.Open strSQL, SQLConnection, adOpenStatic, adLockReadOnly
    adr.ActiveConnection = Nothing
    
    Set GetTableNames = adr
    
End Function

Public Function GetQueryTableNames(ByRef Connection As ADODB.Connection) As ADODB.Recordset
    
    Dim adr As ADODB.Recordset
    Set adr = New ADODB.Recordset
    adr.CursorLocation = adUseClient
    
    strSQL = "Select * From TABLE_NAMES Order By RWEB_ALIAS"
    adr.Open strSQL, Connection, adOpenStatic, adLockReadOnly
    adr.ActiveConnection = Nothing
    
    Set GetQueryTableNames = adr
    
End Function

Public Function GetTableAliases() As ADODB.Recordset

    Dim adr As ADODB.Recordset
    Set adr = New ADODB.Recordset
    
    strSQL = "Select RWEB_ALIAS from TABLE_NAMES order by RWEB_ALIAS"
    adr.Open strSQL, SQLConnectionQuery, adOpenForwardOnly, adLockReadOnly
    
    Set GetTableAliases = adr
    
End Function

Public Function GetFieldNames(ByRef Connection As ADODB.Connection, ByVal TableName As String) As Fields
    
    Dim adr As ADODB.Recordset
    Set adr = New ADODB.Recordset
    adr.CursorLocation = adUseClient
    
    strSQL = "select * from " & TableName & " where  1=0"
    adr.Open strSQL, SQLConnection, adOpenStatic, adLockReadOnly
    adr.ActiveConnection = Nothing
    
    Set GetFieldNames = adr.Fields
    
End Function

Public Function GetExistingFieldNames(ByRef Connection As ADODB.Connection, ByVal TableAlias As String) As ADODB.Recordset
    
    Dim adr As ADODB.Recordset
    Set adr = New ADODB.Recordset
    adr.CursorLocation = adUseClient
    
    strSQL = "Select TABLE_NAMES.RWEB_ALIAS As TABLE_ALIAS, " & _
                            "TABLE_NAMES.KEY_FIELD As TABLE_KEY_FIELD, " & _
                            "TABLE_NAMES.ALIAS_FIELD As TABLE_ALIAS_FIELD, " & _
                            "FIELD_NAMES.SEQUENCE As FIELD_SEQUENCE, " & _
                            "FIELD_NAMES.FIELD_NAME As FIELD_NAME, " & _
                            "FIELD_NAMES.RWEB_ALIAS As FIELD_ALIAS, " & _
                            "FIELD_NAMES.DATA_TYPE As FIELD_DATA_TYPE, " & _
                            "FIELD_NAMES.UNIT_GROUP As FIELD_UNIT_GROUP, " & _
                            "FIELD_NAMES.DEFAULT_FORMAT As FIELD_DEFAULT_FORMAT, " & _
                            "FIELD_NAMES.FIELD_GROUP as FIELD_GROUP, " & _
                            "FIELD_NAMES.NO_QUERY as FIELD_NO_QUERY " & _
                            "From TABLE_NAMES Inner Join FIELD_NAMES " & _
                            "On TABLE_NAMES.TABLE_ID = FIELD_NAMES.TABLE_ID " & _
                            "Where TABLE_NAMES.RWEB_ALIAS = '" & TableAlias & "' " & _
                            "Order By FIELD_SEQUENCE, FIELD_GROUP, FIELD_ALIAS"
    adr.Open strSQL, Connection, adOpenStatic, adLockReadOnly
    adr.ActiveConnection = Nothing
    
    Set GetExistingFieldNames = adr
    
End Function

'Abstract   : Execute a script file againts a database
Public Sub ExecuteFile(adc As ADODB.Connection, FileName As String)
    
    If Dir$(App.Path & "\" & FileName) = "" Then
        Err.Raise 10, "ExecuteFile", "File " & FileName & " could not be found."
    End If
    
    Dim intFile As Integer
    intFile = FreeFile
    
    Open App.Path & "\" & FileName For Input As #intFile
    
    Dim strSQL As String, strLine As String
    While Not EOF(intFile)
        Line Input #intFile, strLine
        If strSQL <> "" Then
            strSQL = strSQL & vbCrLf
        End If
        strSQL = strSQL & strLine
    Wend
    
    adc.Execute strSQL
    
    Close #intFile
        
End Sub

Public Function GetUnitGroup(adc As ADODB.Connection, TableName As String, FieldName As String, adcRWeb As ADODB.Connection) As Integer
    
    Dim adr2 As ADODB.Recordset
    Set adr2 = New ADODB.Recordset
    
    Dim strSQL As String
    strSQL = "Select Unit_Cat_Id From tbl_Unit_Conversions Where TableName = '" & TableName & "' and FieldName = '" & FieldName & "'"
    adr2.Open strSQL, adcRWeb, adOpenStatic, adLockReadOnly
    
    If Not adr2.EOF Then
        GetUnitGroup = adr2(0)
    End If
    
    adr2.Close
            
End Function

Public Function GetNewTemplateID() As String
    
    Dim adr As ADODB.Recordset
    Set adr = New ADODB.Recordset
    
    strSQL = "Select * From QUERY_GROUPS Where GROUP_NAME = 'New Templates'"
    adr.Open strSQL, SQLConnectionQuery, adOpenForwardOnly, adLockReadOnly
    
    If Not adr.EOF Then
       GetNewTemplateID = adr("QRY_GROUPID")
    End If
    
End Function

'Abstract   : Return all ViewTableLinks available in Links.XML file (later from DB but we don't break anything)
Public Function GetAllViewTableLinks(ByRef Tables As Collection) As Collection
    
    Dim FileName As String
    FileName = App.Path & "\Links.XML"
    
    'load the xml into a parser
    Dim objParser As MSXML2.DOMDocument30
    Set objParser = New MSXML2.DOMDocument30
    
    If Not objParser.Load(FileName) Then
        Err.Raise vbObjectError + 900, "PopulateLinks", "XML for links could not be loaded." & vbCrLf & objParser.parseError.reason
    End If
    
    Dim objRoot As IXMLDOMNode, objNode As IXMLDOMNode, objChildNode As IXMLDOMNode
    Set objRoot = objParser.childNodes.Item(0)
    
    Dim objViewTableLinks As Collection
    Set objViewTableLinks = New Collection
    
    Dim objLinkNode As IXMLDOMNode, objLink As ViewTableLink
    Dim i As Integer, objArr As XArrayDB, obj As IXMLDOMNode, strKey As String, blnIsValid As Boolean
        
    'parsing root node and find each node element to define our view object
    For Each objNode In objRoot.childNodes
        If objNode.nodeName = "VIEW_TABLE_LINKS" Then
            For Each objLinkNode In objNode.childNodes
                Set objLink = New ViewTableLink
                blnIsValid = True
                For Each obj In objLinkNode.childNodes
                    Select Case obj.nodeName
                        Case "PrimaryTable"
                            If CollectionLib.IsKeyExist(Tables, obj.Text) Then
                                Set objLink.PrimaryTable = Tables(obj.Text)
                            Else
                                blnIsValid = False
                            End If
                        Case "PrimaryField"
                            objLink.PrimaryField = obj.Text
                        Case "PrimaryOuter"
                            objLink.PrimaryOuter = CBool(obj.Text)
                        Case "ForeignTable"
                            If CollectionLib.IsKeyExist(Tables, obj.Text) Then
                                Set objLink.ForeignTable = Tables(obj.Text)
                            Else
                                blnIsValid = False
                            End If
                        Case "ForeignField"
                            objLink.ForeignField = obj.Text
                        Case "ForeignOuter"
                            objLink.ForeignOuter = CBool(obj.Text)
                    End Select
                Next obj
                If blnIsValid Then
                    strKey = GetViewTableLinkKey(objLink)
                    objViewTableLinks.Add objLink, strKey
                End If
            Next objLinkNode
        End If
    Next objNode
    
    Set GetAllViewTableLinks = objViewTableLinks
    
End Function

Public Function GetViewTableLinkKey(ByRef Link As ViewTableLink) As String
    
    With Link
        GetViewTableLinkKey = .LinkID ' .PrimaryTable.TableAlias & .PrimaryField & .ForeignTable.TableAlias & .ForeignField
    End With
    
End Function

'Abstract   : Return all ViewTables defined in TABLE_NAMES table
Public Function GetTables() As Collection
    
    Dim objTables As Collection
    Set objTables = New Collection
    
    Dim adr As ADODB.Recordset
    Set adr = GetQueryTableNames(SQLConnectionQuery)
    
    Dim objTable As ViewTable
    Do While Not adr.EOF
        Set objTable = MakeViewTableFromRecordset(adr)
        objTables.Add objTable, objTable.TableAlias
        adr.MoveNext
    Loop
    
    adr.Close
    Set adr = Nothing
    
    Set GetTables = objTables
    
End Function

'Abstract   : Return all system templates
Public Function GetAllSystemTemplates(ByRef QueryExport As QueryExport) As Collection
    
    Dim objTemplateManager As TemplateManagerInterface
    Set objTemplateManager = QueryExport.GetTemplateManager()
    
    Dim objRoots As Collection
    Set objRoots = objTemplateManager.GetRootContents
    
    Dim objGroup As TemplateGroup, obj As Object
    For Each obj In objRoots
        If TypeOf obj Is TemplateGroup Then
            Set objGroup = obj
            If UCase$(Trim$(objGroup.GroupName)) = "NEW TEMPLATES" Then
                Exit For
            Else
                Set objGroup = Nothing
            End If
        End If
    Next obj
    Set objRoots = Nothing
    
    If Not objGroup Is Nothing Then
        Dim objContents As Collection
        Set objContents = objTemplateManager.GetTemplateGroupContents(objGroup)
    End If
    
    Set GetAllSystemTemplates = objContents
    
End Function

Public Sub DeleteAllLinks()
    
    strSQL = "Delete From TABLE_LINKS"
    SQLConnectionQuery.Execute strSQL
    
End Sub

Public Function GetTableLinks(ByRef Tables As Collection) As Collection
        
    Dim strSQL As String
    strSQL = "SELECT LINK_ID, TABLE_LINKS.SEQ As SEQ, TABLE_NAMES.RWEB_ALIAS AS PRIMARY_TABLE, FIELD_NAMES.FIELD_NAME AS PRIMARY_FIELD, " & _
        "TABLE_NAMES_1.RWEB_ALIAS AS FOREIGN_TABLE, FIELD_NAMES_1.FIELD_NAME AS FOREIGN_FIELD " & _
        "FROM FIELD_NAMES INNER JOIN TABLE_LINKS ON FIELD_NAMES.FIELD_ID = TABLE_LINKS.PRIMARY_FIELD_ID " & _
        "INNER JOIN TABLE_NAMES ON FIELD_NAMES.TABLE_ID = TABLE_NAMES.TABLE_ID " & _
        "INNER JOIN FIELD_NAMES FIELD_NAMES_1 ON TABLE_LINKS.FOREIGN_FIELD_ID = FIELD_NAMES_1.FIELD_ID " & _
        "INNER JOIN TABLE_NAMES TABLE_NAMES_1 ON FIELD_NAMES_1.TABLE_ID = TABLE_NAMES_1.TABLE_ID"
    Dim adrLinks As ADODB.Recordset
    Set adrLinks = New ADODB.Recordset
    adrLinks.Open strSQL, SQLConnectionQuery, adOpenForwardOnly, adLockReadOnly
    
    Dim objLinks As Collection
    Set objLinks = New Collection
    Dim objLink As ViewTableLink
    
    Do While Not adrLinks.EOF
        Set objLink = New ViewTableLink
        With objLink
            .Sequence = adrLinks("SEQ")
            .LinkID = adrLinks("LINK_ID")
            .PrimaryTable = Tables(adrLinks("PRIMARY_TABLE"))
            .PrimaryField = adrLinks("PRIMARY_FIELD")
            .ForeignTable = Tables(adrLinks("FOREIGN_TABLE"))
            .ForeignField = adrLinks("FOREIGN_FIELD")
        End With
        objLinks.Add objLink, GetViewTableLinkKey(objLink)
        
        adrLinks.MoveNext
    Loop
    
    adrLinks.Close
    Set adrLinks = Nothing
    
    Set GetTableLinks = objLinks
            
End Function

Public Function MakeViewTableFromRecordset(ByRef Data As ADODB.Recordset) As ViewTable
    
    Dim obj As ViewTable
    Set obj = New ViewTable
    With obj
        .TableId = CStr(Data("TABLE_ID"))
        .SQLTableName = CStr(Data("TABLE_NAME"))
        .TableAlias = CStr(Data("RWEB_ALIAS"))
        .KeyField = CStr(Data("KEY_FIELD"))
        .AliasField = CStr(Data("ALIAS_FIELD"))
        .IsWellSelector = False
    End With
    
    Dim adrNames As ADODB.Recordset
    Set adrNames = New ADODB.Recordset
    adrNames.CursorLocation = adUseClient
    
    Dim strSQL As String
    strSQL = "Select TABLE_NAMES.TABLE_NAME As TABLE_NAME, " & _
        "TABLE_NAMES.RWEB_ALIAS As TABLE_ALIAS, " & _
        "TABLE_NAMES.KEY_FIELD As TABLE_KEY_FIELD, " & _
        "TABLE_NAMES.ALIAS_FIELD As TABLE_ALIAS_FIELD, " & _
        "FIELD_NAMES.FIELD_ID As FIELD_ID, " & _
        "FIELD_NAMES.SEQUENCE As FIELD_SEQUENCE, " & _
        "FIELD_NAMES.FIELD_NAME As FIELD_NAME, " & _
        "FIELD_NAMES.RWEB_ALIAS As FIELD_ALIAS, " & _
        "FIELD_NAMES.DATA_TYPE As FIELD_DATA_TYPE, " & _
        "FIELD_NAMES.UNIT_GROUP As FIELD_UNIT_GROUP, " & _
        "FIELD_NAMES.DEFAULT_FORMAT As FIELD_DEFAULT_FORMAT, " & _
        "FIELD_NAMES.NO_QUERY As FIELD_NO_QUERY, " & _
        "FIELD_NAMES.FIELD_GROUP as FIELD_GROUP " & _
        "From TABLE_NAMES Inner Join FIELD_NAMES " & _
        "On TABLE_NAMES.TABLE_ID = FIELD_NAMES.TABLE_ID " & _
        "Where TABLE_NAMES.RWEB_ALIAS = '" & obj.TableAlias & "' " & _
        "Order By FIELD_SEQUENCE, FIELD_GROUP, FIELD_ALIAS"
    
    adrNames.Open strSQL, SQLConnectionQuery, adOpenStatic, adLockReadOnly
    adrNames.ActiveConnection = Nothing
    SetAttributeFromFieldsNode obj, adrNames, 1
        
    Set MakeViewTableFromRecordset = obj
    
End Function

'Abstract   : Set ViewTable attributes from a recordset
Private Sub SetAttributeFromFieldsNode(ByRef Table As ViewTable, ByRef Fields As ADODB.Recordset, ByRef FieldSequence As Integer)
            
    'define a collection
    Dim objFields As Collection
    Set objFields = New Collection
    
    'iterate through recordset and make a collection of fields
    Dim objField As ViewTableField, objViewTable As ViewTable
    Do While Not Fields.EOF
        
        'instantiate a ViewTableField object
        Set objField = New ViewTableField
        
        'in case there is problems with circular reference,
        'create one copy of viewtable object to avoid circular reference
'        Set objViewTable = New ViewTable
'        With objViewTable
'            .AliasField = Table.AliasField
'            .IsWellSelector = Table.IsWellSelector
'            .KeyField = Table.KeyField
'            .SQLTableName = Table.SQLTableName
'            .TableAlias = Table.TableAlias
'        End With
        
        With objField
            .FieldID = CStr(Fields("FIELD_ID"))
            .DefaultSequence = CInt(Fields("FIELD_SEQUENCE"))
            .Sequence = FieldSequence ' CInt(Fields("FIELD_SEQUENCE"))
            .SQLFieldName = Trim$(Fields("FIELD_NAME"))
            .FieldAlias = Trim$(Fields("FIELD_ALIAS"))
            .DataType = Fields("FIELD_DATA_TYPE")
            .IsNoQuery = CBool(Fields("FIELD_NO_QUERY"))
            .UnitGroup = Fields("FIELD_UNIT_GROUP")
            '.FormatString = Trim$(Fields("FIELD_DEFAULT_FORMAT") & "")
            If .DataType = DataTypeDate Then
                .FormatString = System.GetShortDateFormat
            ElseIf .DataType = DataTypeDecimal Or .DataType = DataTypeFloatingPoint Then
                .FormatString = System.GetNumericFormat
            Else
                .FormatString = ""
            End If
            .FieldGroup = Trim$(Fields("FIELD_GROUP") & "")
            .Table = Table
        End With
                                
        objFields.Add objField, objField.SQLFieldName
        FieldSequence = FieldSequence + 1
        
        Fields.MoveNext
    
    Loop
        
    'set collection of field object to table object
    Table.Init objFields
    
End Sub

Public Sub DownloadTableData(ByRef adc As ADODB.Connection, ByVal TableName As String)
    
    Dim adr As ADODB.Recordset
    Set adr = New ADODB.Recordset
    adr.CursorLocation = adUseClient
    
    Dim strSQL As String
    strSQL = "Select * From " & TableName
    
    adr.Open strSQL, adc, adOpenStatic, adLockReadOnly
    adr.ActiveConnection = Nothing
    
    Debug.Assert adr.RecordCount > 0
    
    Dim strFile As String
    strFile = App.Path & "\" & TableName & ".DAT"
        
    If Dir(strFile) <> "" Then
        Kill strFile
    End If
    
    adr.save strFile
    
    adr.Close
    Set adr = Nothing
    
End Sub

'Abstract   : Retrieve version from database when the field available
Public Function GetTemplateVersionFromDatabase() As Version
                
    On Error GoTo ErrorHandler
            
    Dim adr As ADODB.Recordset
    Set adr = New ADODB.Recordset
    adr.CursorLocation = adUseClient
    
    Dim strSQL As String
    strSQL = "Select name from syscolumns Where name = 'RexVer'"
    adr.Open strSQL, DBConnection.SQLConnection, adOpenStatic, adLockReadOnly
    
    If Not adr.EOF Then
        adr.Close
        strSQL = "Select RexVer From tblAdmin"
        adr.Open strSQL, DBConnection.SQLConnection, adOpenStatic, adLockReadOnly
        If Not adr.EOF Then
            If Not IsNull(adr("RexVer")) Then
                Dim strVersion As String
                strVersion = Format$(adr("RexVer"), "###.##0")
                Dim strSeparator As String
                strSeparator = System.GetDecimalSeparator
                Dim strVersions() As String
                strVersions = Split(strVersion, strSeparator)
                Dim typVersion As Version
                typVersion.Major = CInt(strVersions(0))
                typVersion.Minor = CInt(strVersions(1))
            End If
        End If
    End If
    adr.Close
    Set adr = Nothing
    
    GetTemplateVersionFromDatabase = typVersion
        
    Exit Function
    
ErrorHandler:
    
End Function
