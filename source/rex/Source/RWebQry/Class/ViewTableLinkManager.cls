VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ViewTableLinkManager"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Public Sub SaveLink(ByRef Link As ViewTableLink)
    
    Dim strPrimaryFieldID As String, strForeignFieldID As String
    strPrimaryFieldID = GetFieldID(Link.PrimaryTable.TableAlias, Link.PrimaryField)
    strForeignFieldID = GetFieldID(Link.ForeignTable.TableAlias, Link.ForeignField)
            
    Dim strSQL As String
    If Link.LinkID = "" Then
        strSQL = "Insert Into TABLE_LINKS(SEQ, Primary_Field_ID, Foreign_Field_ID) " & _
            "Values(" & CStr(Link.Sequence) & ", '" & strPrimaryFieldID & "', '" & strForeignFieldID & "')"
    Else
        strSQL = "Update TABLE_LINKS " & _
            "Set SEQ = " & CStr(Link.Sequence) & ", " & _
            "PRIMARY_FIELD_ID = '" & strPrimaryFieldID & "', " & _
            "FOREIGN_FIELD_ID = '" & strForeignFieldID & "' " & _
            "Where LINK_ID = '" & Link.LinkID & "'"
    End If
    SQLConnectionQuery.Execute strSQL
    
    If Link.LinkID = "" Then
    
        Dim adr As ADODB.Recordset
        Set adr = New ADODB.Recordset
        
        strSQL = "Select LINK_ID From TABLE_LINKS " & _
            "Where PRIMARY_FIELD_ID = '" & strPrimaryFieldID & "' " & _
            "And FOREIGN_FIELD_ID = '" & strForeignFieldID & "'"
        adr.Open strSQL, SQLConnectionQuery, adOpenForwardOnly, adLockReadOnly
        
        If Not adr.EOF Then
            Link.LinkID = adr(0)
        End If
        
        adr.Close
        Set adr = Nothing

    End If
    
End Sub

Private Function GetFieldID(ByVal TableAlias As String, ByVal FieldName As String) As String
    
    Dim strSQL As String
    strSQL = "Select FIELD_ID " & _
        "From TABLE_NAMES t Inner Join FIELD_NAMES f " & _
        "On t.TABLE_ID = f.TABLE_ID " & _
        "Where t.RWEB_ALIAS = '" & TableAlias & "' " & _
        "And f.FIELD_NAME = '" & FieldName & "'"
    Dim adr As ADODB.Recordset
    Set adr = New ADODB.Recordset
    adr.CursorLocation = adUseClient
    adr.Open strSQL, SQLConnectionQuery, adOpenStatic, adLockReadOnly
    
    Debug.Assert adr.RecordCount = 1
    
    If Not adr.EOF Then
        GetFieldID = adr(0)
    Else
        Err.Raise vbObjectError + 200, "GetFieldID", "Field ID could not be found."
    End If
    
End Function

Public Sub DeleteLink(ByVal Link As ViewTableLink)
    
    Dim strSQL As String
    strSQL = "Delete From TABLE_LINKS " & _
        "Where LINK_ID = '" & Link.LinkID & "'"
    SQLConnectionQuery.Execute strSQL
    
End Sub

'Abstract   : Return all TableLinks defined in database
Public Function GetTableLinks(Optional ByRef Tables As Collection = Nothing) As Collection
        
    Dim strSQL As String
    strSQL = "SELECT TABLE_LINKS.LINK_ID AS LINK_ID, TABLE_NAMES.RWEB_ALIAS AS PRIMARY_TABLE, FIELD_NAMES.FIELD_NAME AS PRIMARY_FIELD, " & _
        "TABLE_NAMES_1.RWEB_ALIAS AS FOREIGN_TABLE, FIELD_NAMES_1.FIELD_NAME AS FOREIGN_FIELD " & _
        "FROM FIELD_NAMES INNER JOIN TABLE_LINKS ON FIELD_NAMES.FIELD_ID = TABLE_LINKS.PRIMARY_FIELD_ID " & _
        "INNER JOIN TABLE_NAMES ON FIELD_NAMES.TABLE_ID = TABLE_NAMES.TABLE_ID " & _
        "INNER JOIN FIELD_NAMES FIELD_NAMES_1 ON TABLE_LINKS.FOREIGN_FIELD_ID = FIELD_NAMES_1.FIELD_ID " & _
        "INNER JOIN TABLE_NAMES TABLE_NAMES_1 ON FIELD_NAMES_1.TABLE_ID = TABLE_NAMES_1.TABLE_ID " & _
        "ORDER BY TABLE_LINKS.SEQ"
    Dim adrLinks As ADODB.Recordset
    Set adrLinks = New ADODB.Recordset
    adrLinks.Open strSQL, SQLConnectionQuery, adOpenForwardOnly, adLockReadOnly
    
    Dim objLinks As Collection
    Set objLinks = New Collection
    Dim objLink As ViewTableLink, blnProcess As Boolean
    
    Do While Not adrLinks.EOF
        blnProcess = True
        If Not Tables Is Nothing Then
            blnProcess = CollectionLib.IsKeyExist(Tables, adrLinks("PRIMARY_TABLE")) _
            And CollectionLib.IsKeyExist(Tables, adrLinks("FOREIGN_TABLE"))
        End If
        If blnProcess Then
            Set objLink = New ViewTableLink
            With objLink
                .LinkID = adrLinks("LINK_ID")
                .PrimaryTable = Tables(adrLinks("PRIMARY_TABLE"))
                .PrimaryField = adrLinks("PRIMARY_FIELD")
                .ForeignTable = Tables(adrLinks("FOREIGN_TABLE"))
                .ForeignField = adrLinks("FOREIGN_FIELD")
            End With
            objLinks.Add objLink, objLink.LinkID
        End If
        adrLinks.MoveNext
    Loop
    
    adrLinks.Close
    Set adrLinks = Nothing
    
    Set GetTableLinks = objLinks
            
End Function

