VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "TemplateManager"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"

'Class          : TemplateManager
'Abstract       : Manage template object including CRUD operations
'Author         : Dany Irawan
'Created        : June 08, 2005
'Dependency     : Template, TemplateManagerInterface, Unit
'Modifications  :
'

'EAN, 15 Jan 2016


Option Explicit

#If False Then
   Dim Count
#End If


Implements TemplateManagerInterface

Private Const ERROR_BASE As Long = 1500000

Private Const SQL_DATE_FORMAT As String = "yyyyMMdd hh:mm:ss"

Private Type Version
    Major As Integer
    Minor As Integer
End Type

'XML tag definition
Private Const XML_TAG_HEADER As String = "HEADER"                       'for Header
Private Const XML_TAG_TABLES As String = "TABLES"                       'for ViewTable collection
Private Const XML_TAG_TABLE As String = "TABLE"                         'for ViewTable
Private Const XML_TAG_FIELDS As String = "FIELDS"                       'for ViewTableField collection
Private Const XML_TAG_FIELD As String = "FIELD"                         'for ViewTableField
Private Const XML_TAG_VIEW_FIELDS As String = "VIEW_FIELDS"             'for ViewField collection
Private Const XML_TAG_VIEW_FIELD As String = "VIEW_FIELD"               'for ViewField
Private Const XML_TAG_FIELD_FILTERS As String = "FIELD_FILTERS"         'for FieldFilter collection
Private Const XML_TAG_FIELD_FILTER As String = "FIELD_FILTER"           'for FieldFilter
Private Const XML_TAG_WELL_FILTERS As String = "WELL_FILTERS"           'for well filter collection
Private Const XML_TAG_WELL_FILTER As String = "WELL_FILTER"             'for well filter
Private Const XML_TAG_SORTS As String = "SORTS"                         'for ViewSort collection
Private Const XML_TAG_SORT As String = "SORT"                           'for ViewSort
Private Const XML_TAG_VIEW_TABLE_LINKS As String = "TABLE_LINKS"        'for ViewTableLink collection
Private Const XML_TAG_VIEW_TABLE_LINK As String = "TABLE_LINK"          'for ViewTableLink
Private Const XML_TAG_GRAPH As String = "GRAPH"                         'for Graph settings
Private Const XML_TAG_X_AXIS As String = "X_AXIS"                       'for Graph settings
Private Const XML_TAG_Y_AXIS As String = "Y_AXIS"                       'for Graph settings
Private Const XML_TAG_GRAPH_GROUPING As String = "GRAPH_GROUPING"       'for Graph settings
Private Const XML_TAG_TEMPLATE_INFO As String = "TEMPLATE_INFO"
Private Const XML_TAG_SQL As String = "SQL"

Private Const XML_TAG_GRAPH_ATTRIBUTES As String = "ATTRIBUTES"         'for Graph control persistence
'

'Abstract   : Export a template to file
Private Sub TemplateManagerInterface_ExportTemplateToFile(ByVal Template As Template, ByVal FileName As String)
    
    Const ERROR_SOURCE As String = "TemplateManager.ExportTemplateToFile"
    
    On Error GoTo ErrorHandler
    
    'get xml file and load into a parser
    Dim strXML As String
    strXML = GetXMLFile(Template.TemplateID)
    Dim objXMLDocument As MSXML2.DOMDocument30
    Set objXMLDocument = New MSXML2.DOMDocument30
    If Not objXMLDocument.loadXML(strXML) Then
        Err.Raise vbObjectError + ERROR_BASE + 900, ERROR_SOURCE, "Template could not be loaded." & vbCrLf & objXMLDocument.parseError.reason
    End If
    
    'get group for this template
    Dim objGroup As TemplateGroup
    Set objGroup = TemplateManagerInterface_GetTemplateGroupByID(Template.GroupID)
    Template.Group = objGroup
    
    'create additional tag to xml to hold information from QRY_TEMPLATES table
    Dim objXMLTemplateInfo As IXMLDOMElement
    Set objXMLTemplateInfo = objXMLDocument.createElement(XML_TAG_TEMPLATE_INFO)
    With objXMLTemplateInfo
        .appendChild XMLElementWithContent(objXMLDocument, "TemplateID", Template.TemplateID)
        .appendChild XMLElementWithContent(objXMLDocument, "CustomName", Template.CustomName)
        .appendChild XMLElementWithContent(objXMLDocument, "Description", Template.Description)
        .appendChild XMLElementWithContent(objXMLDocument, "TemplateType", Template.TemplateType)
        .appendChild XMLElementWithContent(objXMLDocument, "GroupID", Template.GroupID)
        .appendChild XMLElementWithContent(objXMLDocument, "GroupName", Template.Group.GroupName)
        .appendChild XMLElementWithContent(objXMLDocument, "RecordType", Template.RecordType)
        .appendChild XMLElementWithContent(objXMLDocument, "ExportFormat", Template.ExportFormat)
        .appendChild XMLElementWithContent(objXMLDocument, "IsInternal", Template.IsInternal)
        .appendChild XMLElementWithContent(objXMLDocument, "IsPrivate", Template.IsPrivate)
        .appendChild XMLElementWithContent(objXMLDocument, "IsReadOnly", Template.IsReadOnly)
        .appendChild XMLElementWithContent(objXMLDocument, "CreatedBy", Template.CreatedBy)
        .appendChild XMLElementWithContent(objXMLDocument, "CreatedDate", Format$(Template.CreatedDate, "yyyyMMdd"))
        .appendChild XMLElementWithContent(objXMLDocument, "ModifiedBy", Template.ModifiedBy)
        .appendChild XMLElementWithContent(objXMLDocument, "ModifiedDate", Format$(Template.ModifiedDate, "yyyyMMdd"))
        .appendChild XMLElementWithContent(objXMLDocument, "ExportedBy", gstrUserID)
        .appendChild XMLElementWithContent(objXMLDocument, "ExportedDate", Format$(Date, "yyyyMMdd"))
    End With
    
    'append additional tag to document
    Dim objRoot As IXMLDOMElement
    Set objRoot = objXMLDocument.childNodes.Item(0)
    objRoot.appendChild objXMLTemplateInfo
    
    objXMLDocument.Save FileName
    
    'clean up
    Set Template = Nothing
    Set objXMLTemplateInfo = Nothing
    Set objRoot = Nothing
    Set objXMLDocument = Nothing
    
    Exit Sub
    
ErrorHandler:
    
    Err.Raise Err.Number, Err.Source, Err.Description, Err.HelpFile, Err.HelpContext
    
End Sub

'Abstract   : Return collection of template group contents (could be template and/or group)
Private Function TemplateManagerInterface_GetRootContents() As Collection

    Set TemplateManagerInterface_GetRootContents = TemplateManagerInterface_GetTemplateGroupContents(Nothing)

End Function

'Abstract   : Import template from an .XML file
Private Function TemplateManagerInterface_ImportTemplateFromFile( _
    ByVal FileName As String, _
    Optional ByVal TemplateGroupID As String = "", _
    Optional ByVal InsertToDatabase As Boolean = True _
    ) As Template
    
    Const ERROR_SOURCE As String = "TemplateManager.ImportTemplateFromFile"
    
    On Error GoTo ErrorHandler
    
    'open xml document
    Dim objXML As MSXML2.DOMDocument30
    Set objXML = New MSXML2.DOMDocument30
    If Not objXML.Load(FileName) Then
        Err.Raise vbObjectError + ERROR_BASE + 1400, ERROR_SOURCE, "Template could not be loaded." & vbCrLf & objXML.parseError.reason
    End If
                        
    'check version
    If GetTemplateVersionFromDatabase.Major <> GetTemplateVersionFromXMLNode(objXML.childNodes(0)).Major Then
        Err.Raise vbObjectError + ERROR_BASE + 1500, ERROR_SOURCE, "Invalid version, template could not be loaded."
    End If
    
    'construct template
    Dim objTemplate As Template
    Set objTemplate = MakeTemplateFromXMLNode(objXML.childNodes(0))
    
    If TemplateGroupID <> "" Then
        objTemplate.GroupID = TemplateGroupID
    End If
    
    'remove template info node from xml since it will be reproduced when user export it again
    Dim objNode As IXMLDOMNode
    Set objNode = objXML.selectSingleNode("//" & XML_TAG_TEMPLATE_INFO)
    If Not objNode Is Nothing Then
        objXML.childNodes(0).removeChild objNode
    End If
    
    'insert template into database
    If InsertToDatabase Then
        Dim strSQL As String
        With objTemplate
            strSQL = "INSERT INTO [QUERY_TEMPLATES]([QRY_TEMPLATEID], [QRY_GROUPID], [CUSTOM_NAME], [BASE_TYPE], [EXPORT_FORMAT], " & _
                "[DESCRIPTION], [INTERNAL], [PRIVATE], " & _
                "[XML_FILE], [RECORD_TYPE], [CREATED_BY], [CREATE_DATE], " & _
                "[MODIFIED_BY], [MODIFIED_DATE]) " & _
                "Values('" & .TemplateID & "', '" & .GroupID & "', '" & Replace(.CustomName, "'", "''") & "', '" & .TemplateType & "', '" & .ExportFormat & "', " & _
                "'" & Replace(.Description, "'", "''") & "', " & IIf(.IsInternal, "1", "0") & ", " & IIf(.IsPrivate, "1", "0") & ", " & _
                "'" & Replace(objXML.xml, "'", "''") & "', '" & .RecordType & "', '" & gstrUserID & "', '" & Format$(Now, SQL_DATE_FORMAT) & "', " & _
                "'" & gstrUserID & "', '" & Format$(Now, SQL_DATE_FORMAT) & "')"
        End With
        SQLConnectionQuery.Execute strSQL
    End If
    
    Set objXML = Nothing
        
    Set TemplateManagerInterface_ImportTemplateFromFile = objTemplate
        
    Exit Function
    
ErrorHandler:
    
    Err.Raise Err.Number, Err.Source, Err.Description, Err.HelpFile, Err.HelpContext
    
End Function

'Abstract   : Retrieve version from database when the field available
Private Function GetTemplateVersionFromDatabase() As Version
                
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

'Abstract   : Retrieve template version from xml template
Private Function GetTemplateVersionFromXMLNode(RootNode As IXMLDOMNode) As Version
    
    On Error GoTo ErrorHandler
    
    'parsing root node and find node that define template information
    Dim objNode As IXMLDOMNode, objNode2 As IXMLDOMNode
    For Each objNode In RootNode.childNodes
        If objNode.nodeName = XML_TAG_HEADER Then
            For Each objNode2 In objNode.childNodes
                If objNode2.nodeName = "VERSION" Then
                    GetTemplateVersionFromXMLNode.Major = CInt(objNode2.childNodes(0).Text)
                    GetTemplateVersionFromXMLNode.Minor = CInt(objNode2.childNodes(1).Text)
                    Exit Function
                End If
            Next objNode2
        End If
    Next objNode
        
    Exit Function
    
ErrorHandler:
        
End Function

'Abstract   : Insert a new record in QUERY_GROUPS table
Private Sub TemplateManagerInterface_SaveGroup(ByRef Group As TemplateGroup)
    
    Const ERROR_SOURCE As String = "TemplateManager.SaveGroup"
    
    On Error GoTo ErrorHandler
    
    If gblnIsReadOnly And Not (Group.GroupName = gstrUserName And Group.ParentGroup Is Nothing) Then
        Err.Raise vbObjectError + ERROR_BASE + 1900, ERROR_SOURCE, "You are not authorized to save a REX group/folder."
    End If
    
    If Group.ParentGroupID <> "" Then
        Dim objParent As TemplateGroup
        Set objParent = TemplateManagerInterface_GetTemplateGroupByID(Group.ParentGroupID)
        If objParent.IsPrivate And Not objParent.IsInternal Then
            Err.Raise vbObjectError + ERROR_BASE + 950, ERROR_SOURCE, "Could not save in a read only folder."
        End If
        Set objParent = Nothing
    End If
    
    'define query
    Dim strSQL As String
    With Group
        
        Dim strParentGroup As String
        If Trim$(.ParentGroupID) = "" Then
            strParentGroup = "NULL"
        Else
            strParentGroup = "'" & .ParentGroupID & "'"
        End If
        
        If Trim$(Group.GroupID <> "") Then
            strSQL = "Update [QUERY_GROUPS] " & _
                "Set GROUP_NAME = '" & Replace(.GroupName, "'", "''") & "', " & _
                "SEQ = " & CStr(.Sequence) & ", " & _
                "PARENT_GROUPID = " & strParentGroup & ", " & _
                "INTERNAL = " & IIf(.IsInternal, "1", "0") & ", " & _
                "USER_ID = '" & .UserID & "', " & _
                "PRIVATE = " & IIf(.IsPrivate, "1", "0") & " " & _
                "Where QRY_GROUPID = '" & .GroupID & "'"
        Else
            strSQL = "Insert Into " & _
                "[QUERY_GROUPS](GROUP_NAME, SEQ, PARENT_GROUPID, " & _
                "INTERNAL, USER_ID, PRIVATE) " & _
                "Values('" & Replace(.GroupName, "'", "''") & "', " & CStr(.Sequence) & ", " & strParentGroup & ", " & _
                IIf(.IsInternal, "1", "0") & ", '" & Group.UserID & "', " & IIf(.IsPrivate, "1", "0") & ")"
        End If
        
    End With
    
    'insert into database
    SQLConnectionQuery.Execute strSQL
    
    If Trim$(Group.GroupID) = "" Then
        
        Dim strGroupID As String
        strGroupID = GetTemplateGroupID(Group.ParentGroupID, Group.GroupName)
        
        If strGroupID <> "" Then
            Group.GroupID = strGroupID
        End If
    
    End If
            
    Exit Sub
    
ErrorHandler:
    
    If Err.Number = -2147217900 Then
        Err.Raise vbObjectError + ERROR_BASE + 1000, ERROR_SOURCE, "Group '" & Group.GroupName & "' already exists."
    Else
        Err.Raise Err.Number, Err.Source, Err.Description, Err.HelpFile, Err.HelpContext
    End If
    
End Sub

'Abstract   : Delete a record in QUERY_GROUPS table
Private Sub TemplateManagerInterface_DeleteGroup(ByVal Group As TemplateGroup)

    Const ERROR_SOURCE As String = "TemplateManager.DeleteGroup"
    
    If gblnIsReadOnly Then
        Err.Raise vbObjectError + ERROR_BASE + 2000, ERROR_SOURCE, "You are not authorized to delete a REX group/folder."
    End If
    
    'template group could not be deleted if it is private or the parent is private
    If Group.IsPrivate Then
        Err.Raise vbObjectError + ERROR_BASE + 50, ERROR_SOURCE, "Could not delete, folder is read only."
    End If
    
    If Group.ParentGroupID <> "" Then
        Dim objParent As TemplateGroup
        Set objParent = TemplateManagerInterface_GetTemplateGroupByID(Group.ParentGroupID)
        If objParent.IsPrivate And Not objParent.IsInternal Then
            Err.Raise vbObjectError + ERROR_BASE + 75, ERROR_SOURCE, "Could not delete, folder is in a read only folder."
        End If
        Set objParent = Nothing
    End If
        
    Dim strSQL As String, adr As ADODB.Recordset
    Set adr = New ADODB.Recordset
    
    'check whether the group has another group as it's member
    strSQL = "Select Count(*) From QUERY_GROUPS Where PARENT_GROUPID = '" & Group.GroupID & "'"
    adr.Open strSQL, SQLConnectionQuery, adOpenStatic, adLockReadOnly
    
    If adr.RecordCount > 0 Then
        If adr(0) > 0 Then
            Err.Raise vbObjectError + ERROR_BASE + 100, ERROR_SOURCE, "Only empty folders may be deleted."
        End If
    End If
    
    'clean up
    adr.Close
        
    'check whether the group has template as it's member
    strSQL = "Select Count(*) From QUERY_TEMPLATES Where QRY_GROUPID = '" & Group.GroupID & "'"
    adr.Open strSQL, SQLConnectionQuery, adOpenStatic, adLockReadOnly
    
    If adr.RecordCount > 0 Then
        If adr(0) > 0 Then
            Err.Raise vbObjectError + ERROR_BASE + 100, ERROR_SOURCE, "Unable to delete folder - please delete contents first."
        End If
    End If
            
    'clean up
    adr.Close
    Set adr = Nothing
        
    'delete group
    Dim lngRecAffected As Long
    strSQL = "Delete From [QUERY_GROUPS] Where [QRY_GROUPID] = '" & Group.GroupID & "'"
    SQLConnectionQuery.Execute strSQL, lngRecAffected
    
    If lngRecAffected = 0 Then
        Err.Raise vbObjectError + ERROR_BASE + 200, ERROR_SOURCE, "Could not delete, folder is not exist or already deleted by other user."
    End If
            
End Sub

'Abstract   : Return template group from an id
Private Function TemplateManagerInterface_GetTemplateGroupByID(ByVal TemplateGroupID As String) As TemplateGroup
    
    Const ERROR_SOURCE As String = "TemplateManager.GetTemplateGroupByID"
    
    'define SQL
    Dim strSQL As String
    strSQL = "Select * From [QUERY_GROUPS] Where [QRY_GROUPID] = '" & TemplateGroupID & "'"
    
    'retrieve data
    Dim adr As ADODB.Recordset
    Set adr = New ADODB.Recordset
    adr.Open strSQL, SQLConnectionQuery, adOpenForwardOnly, adLockReadOnly
    
    If adr.BOF And adr.EOF Then
        Err.Raise vbObjectError + ERROR_BASE + 300, ERROR_SOURCE, "Template group '" & Trim$(TemplateGroupID) & "' could not be found."
    End If
    
    'return value
    Set TemplateManagerInterface_GetTemplateGroupByID = GetTemplateGroup(adr)
    
    adr.Close
    Set adr = Nothing
    
End Function

'Abstract   : Update record in table QUERY_TEMPLATES
Private Sub TemplateManagerInterface_SaveTemplate(ByVal Template As Template)
        
   'if there is no GUID, throw an exception
    Const ERROR_SOURCE As String = "TemplateManager.SaveTemplate"
    
    If gblnIsReadOnly Then
        Err.Raise vbObjectError + ERROR_BASE + 1900, ERROR_SOURCE, "You are not authorized to save a REX template."
    End If
    
    If Template.GroupID <> "" Then
        Dim objParent As TemplateGroup
        Set objParent = TemplateManagerInterface_GetTemplateGroupByID(Template.GroupID)
        If objParent.IsPrivate And Not objParent.IsInternal Then
            Err.Raise vbObjectError + ERROR_BASE + 455, ERROR_SOURCE, "Could not save template in a read only folder."
        End If
        Set objParent = Nothing
    End If
    
    ValidateTemplateName Template.CustomName
    
    Dim strSQL As String
    If Trim$(Template.TemplateID) = "" Then
        
        With Template
            strSQL = "INSERT INTO QUERY_TEMPLATES(" & _
                "QRY_TEMPLATEID, QRY_GROUPID, CUSTOM_NAME, " & _
                "BASE_TYPE, EXPORT_FORMAT, DESCRIPTION, " & _
                "INTERNAL, PRIVATE, " & _
                "XML_FILE, " & _
                "RECORD_TYPE, " & _
                "CREATED_BY, CREATE_DATE, " & _
                "MODIFIED_BY, MODIFIED_DATE) " & _
                "(DEFAULT, '" & .GroupID & "', '" & Replace(.CustomName, "'", "''") & "', " & _
                "'" & Replace(.BaseTypeID, "'", "''") & "', '" & .ExportFormat & "', '" & Replace(.Description, "'", "''") & "', " & _
                IIf(.IsInternal, "1", "0") & ", " & IIf(.IsPrivate, "1", "0") & ", " & _
                "'" & Replace(GetXMLFile(Template.TemplateID), "'", "''") & "', '" & _
                "'" & .RecordType & "', " & _
                "'" & .UserID & "', '" & Format$(.CreatedDate, SQL_DATE_FORMAT) & "', " & _
                "'" & .ModifiedBy & "', '" & Format$(.ModifiedDate, SQL_DATE_FORMAT) & "')"
        End With
        
    Else
                
        With Template
            strSQL = "Update QUERY_TEMPLATES " & _
                "Set QRY_GROUPID = '" & .GroupID & "', " & _
                "CUSTOM_NAME = '" & Replace(.CustomName, "'", "''") & "', " & _
                "BASE_TYPE = '" & Replace(.BaseTypeID, "'", "''") & "', " & _
                "EXPORT_FORMAT = '" & Replace(.ExportFormat, "'", "''") & "', " & _
                "DESCRIPTION = '" & Replace(.Description, "'", "''") & "', " & _
                "INTERNAL = " & IIf(.IsInternal, "1", "0") & ", " & _
                "PRIVATE = " & IIf(.IsPrivate, "1", "0") & ", " & _
                "MODIFIED_BY = '" & .ModifiedBy & "', " & _
                "MODIFIED_DATE = '" & Format$(.ModifiedDate, SQL_DATE_FORMAT) & "' " & _
                "Where QRY_TEMPLATEID = '" & .TemplateID & "'"
        End With
    
    End If
    
    SQLConnectionQuery.Execute strSQL
    
End Sub

'Abstract   : Delete a record in table QUERY_TEMPLATES
Private Sub TemplateManagerInterface_DeleteTemplate(ByVal Template As Template)
    
    Const ERROR_SOURCE As String = "TemplateManager.DeleteTemplate"
    
    If gblnIsReadOnly Then
        Err.Raise vbObjectError + ERROR_BASE + 2100, ERROR_SOURCE, "You are not authorized to delete a REX template."
    End If
    
    'template could not be deleted if it is private or the folder in which it reside is private
    If Template.IsPrivate Then
        Err.Raise vbObjectError + ERROR_BASE + 450, ERROR_SOURCE, "Could not delete, template is read only."
    End If
    
    If Template.GroupID <> "" Then
        Dim objParent As TemplateGroup
        Set objParent = TemplateManagerInterface_GetTemplateGroupByID(Template.GroupID)
        If objParent.IsPrivate And Not objParent.IsInternal Then
            Err.Raise vbObjectError + ERROR_BASE + 455, ERROR_SOURCE, "Could not delete, template is in a read only folder."
        End If
        Set objParent = Nothing
    End If
    
    'check other template based on this template
    Dim strSQL As String, adr As ADODB.Recordset
    strSQL = "Select Count(*) From [QUERY_TEMPLATES] Where [BASE_TYPE] = '" & Template.TemplateID & "'"
    Set adr = New ADODB.Recordset
    adr.Open strSQL, SQLConnectionQuery, adOpenStatic, adLockReadOnly
    
    If adr.RecordCount > 0 Then
        If adr(0) > 0 Then
            Err.Raise vbObjectError + ERROR_BASE + 500, ERROR_SOURCE, "Could not delete, template still has content(s)."
        End If
    End If
    
    adr.Close
    Set adr = Nothing
        
    'delete template
    Dim lngRecAffected As Long
    strSQL = "Delete From [QUERY_TEMPLATES] Where [QRY_TEMPLATEID] = '" + Template.TemplateID + "'"
    SQLConnectionQuery.Execute strSQL, lngRecAffected
    
    If lngRecAffected = 0 Then
        Err.Raise vbObjectError + ERROR_BASE + 600, ERROR_SOURCE, "Could not delete, template is not exist or already deleted by other user."
    End If
    
End Sub

'Abstract   : Get template object from an ID
Private Function TemplateManagerInterface_GetTemplateByID(ByVal TemplateID As String) As Template

    Const ERROR_SOURCE As String = "TemplateManager.GetTemplateByID"
        
    'define SQL
    Dim strSQL As String
    strSQL = "Select * From [QUERY_TEMPLATES] Where [QRY_TEMPLATEID] = '" & TemplateID & "'"
    
    'retrieve data
    Dim adr As ADODB.Recordset
    Set adr = New ADODB.Recordset
    adr.Open strSQL, SQLConnectionQuery, adOpenForwardOnly, adLockReadOnly
    
    If adr.BOF And adr.EOF Then
        Err.Raise vbObjectError + ERROR_BASE + 700, ERROR_SOURCE, "Template '" & Trim$(TemplateID) & "' could not be found."
    End If
        
    'return value
    Set TemplateManagerInterface_GetTemplateByID = GetTemplate(adr)
        
    'clean up
    adr.Close
    Set adr = Nothing
    
End Function

'Abstract   : Return a collection of object belong to a template group
Private Function TemplateManagerInterface_GetTemplateGroupContents(ByVal Group As TemplateGroup) As Collection
    
    'define a collection for return value
    Dim objContents As Collection
    Set objContents = New Collection
    
    'get all group which belongs to this group
    Dim strSQL As String
    strSQL = "Select * From QUERY_GROUPS Where PARENT_GROUPID "
    
    If Group Is Nothing Then
        strSQL = strSQL & "Is Null"
    Else
        strSQL = strSQL & " = '" & Group.GroupID & "'"
    End If
    
    Dim adr As ADODB.Recordset
    Set adr = New ADODB.Recordset
    adr.Open strSQL, SQLConnectionQuery, adOpenForwardOnly, adLockReadOnly
    
    Do While Not adr.EOF
        objContents.Add GetTemplateGroup(adr, Group), adr("QRY_GROUPID")
        adr.MoveNext
    Loop
    
    adr.Close
    
    'get templates which belong to this group
    strSQL = "Select * From QUERY_TEMPLATES Where QRY_GROUPID "
    If Group Is Nothing Then
        strSQL = strSQL & "IS NULL"
    Else
        strSQL = strSQL & " = '" & Group.GroupID & "'"
    End If
    
    adr.Open strSQL, SQLConnectionQuery, adOpenForwardOnly, adLockReadOnly
    
    Do While Not adr.EOF
        objContents.Add GetTemplate(adr, Group), adr("QRY_TEMPLATEID")
        adr.MoveNext
    Loop
    
    adr.Close
    Set adr = Nothing
    
    'return value
    Set TemplateManagerInterface_GetTemplateGroupContents = objContents
    
End Function

'Abstract   : Return a view object from a template
Private Function TemplateManagerInterface_LoadView(ByVal Template As Template, Optional ByRef XMLTemplate As String) As View
    
    Const ERROR_SOURCE As String = "TemplateManager.LoadView"
    
    Dim strXML As String
    If XMLTemplate = "" Then
        strXML = GetXMLFile(Template.TemplateID)
    Else
        strXML = XMLTemplate
    End If

    'load the xml into a parser
    Dim objParser As MSXML2.DOMDocument30
    Set objParser = New MSXML2.DOMDocument30
    
    If Not objParser.loadXML(strXML) Then
        Err.Raise vbObjectError + ERROR_BASE + 900, ERROR_SOURCE, "Template could not be loaded." & vbCrLf & objParser.parseError.reason
    End If
    
    'get reference to root node and build View object
    Dim objRoot As IXMLDOMNode
    Set objRoot = objParser.childNodes.Item(0)
    Dim objView As View
    Set objView = MakeViewFromXMLNode(objRoot)
    
    With objView
        .TemplateSource = Template
        .IsDirty = False
        .HasProducedData = False
    End With
    
    'return value
    Set TemplateManagerInterface_LoadView = objView
    
End Function

'Abstract   : Create a View object from an XML node
Public Function MakeViewFromXMLNode(ByRef RootNode As IXMLDOMNode) As View
    
    Dim objView As View
    Set objView = New View
    'parsing root node and find each node element to define our view object
    Dim objNode As IXMLDOMNode
    For Each objNode In RootNode.childNodes
            
        Select Case objNode.nodeName

            Case XML_TAG_HEADER
                SetAttributeFromHeaderNode objView, objNode
                                                
            Case XML_TAG_TABLES
                SetAttributeFromTablesNode objView, objNode
                
            Case XML_TAG_WELL_FILTERS
                'Unremark the following code to persist well selection
                'SetAttributeFromWellFitersNode objView, objNode
                
            Case XML_TAG_FIELD_FILTERS
                SetAttributeFromFieldFiltersNode objView, objNode
                
            Case XML_TAG_GRAPH
                SetAttributeFromGraphNode objView, objNode
                
            Case XML_TAG_SORTS
                SetAttributeFromSortsNode objView, objNode
            
            Case XML_TAG_VIEW_FIELDS
                SetAttributeFromViewFieldsNode objView, objNode
                
            Case XML_TAG_VIEW_TABLE_LINKS
                SetAttributeFromTableLinksNode objView, objNode
                
            Case XML_TAG_SQL
                SetAttributeFromSQLNode objView, objNode
                                                                    
        End Select
    Next objNode
    
    Set MakeViewFromXMLNode = objView
    
End Function

'Abstract   : Create a View object from an XML node
Private Function MakeTemplateFromXMLNode(ByRef RootNode As IXMLDOMNode) As Template
    
    Dim objTemplate As Template
    Set objTemplate = New Template
    
    'parsing root node and find node that define template information
    Dim objNode As IXMLDOMNode
    For Each objNode In RootNode.childNodes
        If objNode.nodeName = XML_TAG_TEMPLATE_INFO Then
            SetAttributeFromTemplateNode objTemplate, objNode
            Exit For
        End If
    Next objNode
    
    Set MakeTemplateFromXMLNode = objTemplate
    
End Function

'Abstract   : Set View object attributes retrieved from <HEADER> tag
Private Sub SetAttributeFromHeaderNode(ByRef View As View, HeaderNode As IXMLDOMNode)
    
    Dim objNode As IXMLDOMNode, objNode2 As IXMLDOMNode
    For Each objNode In HeaderNode.childNodes
                    
        If objNode.nodeName = "SQLFromClause" Then
            'View.TemplateSource.SQLFromClause = objNode.Text
        ElseIf objNode.nodeName = "VERSION" Then
            For Each objNode2 In objNode.childNodes
                If objNode2.nodeName = "Major" Then
                    View.VersionMajor = CInt(objNode2.Text)
                ElseIf objNode2.nodeName = "Minor" Then
                    View.VersionMinor = CInt(objNode2.Text)
                End If
            Next objNode2
        ElseIf objNode.nodeName = "ExportFileName" Then
            View.ExportFileName = objNode.Text
        ElseIf objNode.nodeName = "LogicalFilterOperator" Then
            View.LogicalFilterOperator = CInt(objNode.Text)
        ElseIf objNode.nodeName = "IsHeader" Then
            View.IsHeader = CBool(objNode.Text)
        ElseIf objNode.nodeName = "IsUnit" Then
            View.IsUnit = CBool(objNode.Text)
        ElseIf objNode.nodeName = "Destination" Then
            View.Destination = objNode.Text
        ElseIf objNode.nodeName = "IsPivot" Then 'Add YFC 20250901 Variable Pivot
            View.IsPivot = objNode.Text
        End If
        
    Next objNode
    
End Sub

'Abstract   : Set View object attributes retrieved from <TABLES> tag
Private Sub SetAttributeFromTablesNode(ByRef View As View, TablesNode As IXMLDOMNode)
    
    'create collection to hold ViewTable objects
    Dim objTables As Collection
    Set objTables = New Collection
    'iterate through collection of table node
    Dim objTableNode As IXMLDOMNode, objNode As IXMLDOMNode
    Dim objTable As ViewTable, strSQL As String, adrNames As ADODB.Recordset
    'create object
    Set adrNames = New ADODB.Recordset
    adrNames.CursorLocation = adUseClient
    Dim intFieldSequence As Integer
    intFieldSequence = 1
    
                
    For Each objTableNode In TablesNode.childNodes
        If objTableNode.nodeName = XML_TAG_TABLE Then
        
            Set objTable = New ViewTable
            
            For Each objNode In objTableNode.childNodes
               
        
            
                Select Case objNode.nodeName
                    
                    Case "TableAlias"
                    
                        objTable.TableAlias = objNode.Text
                        
                        'get default info from database and store it in a disconnected recordset
                        strSQL = "Select TABLE_NAMES.TABLE_NAME As TABLE_NAME, " & _
                            "TABLE_NAMES.RWEB_ALIAS As TABLE_ALIAS, " & _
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
                            "From TABLE_NAMES Left Outer Join FIELD_NAMES " & _
                            "On TABLE_NAMES.TABLE_ID = FIELD_NAMES.TABLE_ID " & _
                            "Where TABLE_NAMES.RWEB_ALIAS = '" & objTable.TableAlias & "'" & _
                            "Order By FIELD_SEQUENCE, FIELD_GROUP, FIELD_ALIAS"
                        If adrNames.State = adStateOpen Then
                            adrNames.Close
                        End If
                        adrNames.Open strSQL, SQLConnectionQuery, adOpenStatic, adLockReadOnly
                        adrNames.ActiveConnection = Nothing
                        adrNames.Filter = adFilterNone
                        
                        'fill alias, KeyField, and AliasField attributes
                        With objTable
                            .SQLTableName = adrNames("TABLE_NAME")
                            .TableAlias = adrNames("TABLE_ALIAS")
                            .KeyField = adrNames("TABLE_KEY_FIELD")
                            .AliasField = adrNames("TABLE_ALIAS_FIELD")
                        End With
                        
                        SetAttributeFromFieldsNode objTable, adrNames, intFieldSequence
                                                                                        
                    Case "IsWellSelector"
                                            
                        objTable.IsWellSelector = CBool(objNode.Text)
                                            
                    Case XML_TAG_FIELDS
                    
                        SetAttributeFromFieldsNode2 objTable, objNode
                        
                End Select
                            
            Next objNode
                    
            'add one ViewTable object to collection using SQLTableName as indexer
            'objTables.Add objTable, objTable.SQLTableName
            objTable.Sequence = objTables.Count + 1
            objTables.Add objTable, objTable.TableAlias
            
        End If
        
    Next objTableNode
    
    'get all unit used by all fields
    Dim objUnit As Unit
    Set objUnit = New Unit
    
    objUnit.SetAllUnit objTables
    
    Set objUnit = Nothing
    
    'set ViewTable collection in View object
    View.Init objTables
    
End Sub

'Abstract   : Set ViewTable attributes from a recordset
Private Sub SetAttributeFromFieldsNode(ByRef Table As ViewTable, ByRef Fields As ADODB.Recordset, ByRef FieldSequence As Integer)
            
    'define a collection
    Dim objFields As Collection
    Set objFields = New Collection
    
    'iterate through recordset and make a collection of fields
    Dim objField As ViewTableField, objViewTable As ViewTable
    Fields.Filter = "FIELD_NO_QUERY = 0"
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
            .DefaultSequence = CInt(Fields("FIELD_SEQUENCE"))
            .Sequence = FieldSequence ' CInt(Fields("FIELD_SEQUENCE"))
            .SQLFieldName = Trim$(Fields("FIELD_NAME"))
            .FieldAlias = Trim$(Fields("FIELD_ALIAS"))
            .DataType = Fields("FIELD_DATA_TYPE")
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

Private Sub SetAttributeFromFieldsNode2(ByRef Table As ViewTable, ByRef FieldsNode As IXMLDOMNode)
        
    Dim objFieldNode As IXMLDOMNode, objViewTableFields As Collection
    Dim objNode As IXMLDOMNode, strFieldName As String
    
    Set objViewTableFields = Table.GetViewTableFields
    
    For Each objFieldNode In FieldsNode.childNodes
        
        If objFieldNode.nodeName = XML_TAG_FIELD Then
                    
            For Each objNode In objFieldNode.childNodes
                
                Select Case objNode.nodeName
                    
                    Case "SQLFieldName"
                        strFieldName = objNode.Text
                        
                    Case "Sequence"
                        'objViewTableFields(strFieldName).Sequence = CInt(objNode.Text)
                
                End Select
                
            Next objNode
            
        End If
        
    Next objFieldNode
    
    Table.Init objViewTableFields
    
End Sub

'Abstract   : Set View object attributes retrieved from <WELL_FILTERS> tag
Private Sub SetAttributeFromWellFitersNode(ByRef View As View, WellFiltersNode As IXMLDOMNode)
    
    Dim strWellFilters() As String
        
    'build an array of well filter
    Dim i As Integer, objWellFilterNode As IXMLDOMNode
    i = 0
    For Each objWellFilterNode In WellFiltersNode.childNodes
        
        ReDim Preserve strWellFilters(i)
        strWellFilters(i) = objWellFilterNode.Text
        
        i = i + 1
        
    Next objWellFilterNode
    
    If i > 0 Then
        View.SetWellFilters strWellFilters
    End If
    
End Sub

'Abstract   : Set View object attributes retrieved from <FIELD_FILTERS> tag
Private Sub SetAttributeFromFieldFiltersNode(ByRef View As View, FieldFiltersNode As IXMLDOMNode)
    
    'create collection for FieldFilter
    Dim objFieldFilters As Collection
    Set objFieldFilters = New Collection
        
    'build a collection of ViewFilter
    Dim objFilterNode As IXMLDOMNode, objFilter As ViewFilter
    Dim strTable As String, strField As String, objNode As IXMLDOMNode
    
    For Each objFilterNode In FieldFiltersNode.childNodes
        
        Set objFilter = New ViewFilter
        
        Select Case objFilterNode.nodeName
            Case XML_TAG_FIELD_FILTER
                For Each objNode In objFilterNode.childNodes
                    Select Case objNode.nodeName
                        Case "Operator"
                            objFilter.Operator = objNode.Text
                        Case "Value"
                            objFilter.value = objNode.Text
                        Case "SQLTableName"     'for backward compatibility
                            strTable = objNode.Text
                        Case "TableAlias"
                            strTable = objNode.Text
                        Case "SQLFieldName"
                            strField = objNode.Text
                            objFilter.Filter = View.GetViewTables(strTable).GetViewTableFields(strField)
                    End Select
                Next objNode
        End Select
        
        objFieldFilters.Add objFilter
        
    Next objFilterNode
    
    View.SetFieldFilters objFieldFilters
    
End Sub

'Abstract   : Set View object attributes retrieved from <SORTS> tag
Private Sub SetAttributeFromSortsNode(ByRef View As View, SortsNode As IXMLDOMNode)
    
    'create collection for FieldSort
    Dim objSorts As Collection
    Set objSorts = New Collection
        
    'build a collection of ViewSort
    Dim objSortNode As IXMLDOMNode, objSort As ViewSort
    Dim strTable As String, strField As String, objNode As IXMLDOMNode
    
    For Each objSortNode In SortsNode.childNodes
        
        Set objSort = New ViewSort
        
        For Each objNode In objSortNode.childNodes
            Select Case objNode.nodeName
                Case "IsAscending"
                    objSort.IsAscending = objNode.Text
                Case "Sequence"
                    objSort.Sequence = CInt(objNode.Text)
                Case "SQLTableName"     'for backward compatibility
                    strTable = objNode.Text
                Case "TableAlias"
                    strTable = objNode.Text
                Case "SQLFieldName"
                    strField = objNode.Text
                    objSort.SortField = View.GetViewTables(strTable).GetViewTableFields(strField)
            End Select
        Next objNode
        
        objSorts.Add objSort
        
    Next objSortNode
    
    View.SetSortFields objSorts
    
End Sub

'Abstract   : Set View object attributes retrieved from <GRAPH> tag
Private Sub SetAttributeFromGraphNode(ByRef View As View, ByRef GraphNode As IXMLDOMNode)
            
    Dim objNode As IXMLDOMNode
    With View
        For Each objNode In GraphNode.childNodes
            Select Case objNode.nodeName
                Case XML_TAG_X_AXIS
                    SetAttributeFromXAxisNode View, objNode
                Case XML_TAG_Y_AXIS
                    SetAttributeFromYAxisNode View, objNode
                Case XML_TAG_GRAPH_GROUPING
                    SetAttributeFromGraphGroupingNode View, objNode
            End Select
        Next objNode
    End With
    
End Sub

Private Sub SetAttributeFromXAxisNode(ByRef View As View, ByRef XAxisNode As IXMLDOMNode)
    
    Dim strTableAlias As String, strFieldName As String
    GetTableNameFieldNameFromXMLNode strTableAlias, strFieldName, XAxisNode
    Dim objViewField As ViewField
    Set objViewField = GetFirstViewField(View, strTableAlias, strFieldName)
    Dim objCol As Collection
    Set objCol = New Collection
    If Not objViewField Is Nothing Then
        objCol.Add objViewField
    End If
    View.SetAxesX objCol
    
End Sub

Private Sub SetAttributeFromYAxisNode(ByRef View As View, ByRef YAxisNode As IXMLDOMNode)
            
    Dim strTableAlias As String, strFieldName As String
    GetTableNameFieldNameFromXMLNode strTableAlias, strFieldName, YAxisNode
    Dim objViewField As ViewField
    Set objViewField = GetFirstViewField(View, strTableAlias, strFieldName)
    View.AxesY = objViewField
    
End Sub

Private Sub SetAttributeFromGraphGroupingNode(ByRef View As View, ByRef GraphGroupingNode As IXMLDOMNode)
    
    Dim strTableAlias As String, strFieldName As String
    GetTableNameFieldNameFromXMLNode strTableAlias, strFieldName, GraphGroupingNode
    Dim objViewField As ViewField
    Set objViewField = GetFirstViewField(View, strTableAlias, strFieldName)
    View.GraphGrouping = objViewField
    
End Sub

Private Sub GetTableNameFieldNameFromXMLNode(ByRef TableAlias, ByRef FieldName As String, ByRef XMLNode As IXMLDOMNode)
    
    Dim objNode As IXMLDOMNode
    For Each objNode In XMLNode.childNodes
        Select Case objNode.nodeName
            Case "TableAlias"
                TableAlias = objNode.Text
            Case "SQLFieldName"
                FieldName = objNode.Text
        End Select
    Next objNode
    
End Sub

Private Function GetFirstViewField(ByRef View As View, ByVal TableAlias As String, ByVal FieldName As String) As ViewField
    
    Dim objFields As Collection
    Set objFields = View.GetViewFields()
    
    If Not objFields Is Nothing Then
        Dim objField As ViewField, blnFound As Boolean
        For Each objField In objFields
            If objField.ViewTableField.Table.TableAlias = TableAlias Then
                If objField.ViewTableField.SQLFieldName = FieldName Then
                    blnFound = True
                    Exit For
                End If
            End If
        Next objField
    End If
    
    If blnFound Then
        Set GetFirstViewField = objField
    End If
    
End Function

'Abstract   : Set graphing activex attribute from XML template
Friend Sub SetGraphAttribute(ByVal Template As Template, ByRef GraphControl As PDSIGraph, ByRef AttributeChanges As Boolean)
            
    Const ERROR_SOURCE As String = "TemplateManager.SetGraphAttribute"
    
    Dim strXML As String
    strXML = GetXMLFile(Template.TemplateID)
    
    'load the xml into a parser
    Dim objParser As MSXML2.DOMDocument30
    Set objParser = New MSXML2.DOMDocument30
    
    If Not objParser.loadXML(strXML) Then
        Err.Raise vbObjectError + ERROR_BASE + 1700, ERROR_SOURCE, "Template could not be loaded." & vbCrLf & objParser.parseError.reason
    End If
    
    'get reference to root node and build View object
    Dim objRoot As IXMLDOMNode
    Set objRoot = objParser.childNodes.Item(0)
    Dim objNode As IXMLDOMNode
    For Each objNode In objRoot.childNodes
        If objNode.nodeName = XML_TAG_GRAPH Then
            AttributeChanges = False
            SetGraphAttributeFromGraphNode GraphControl, objNode, AttributeChanges
            Exit For
        End If
    Next objNode
    
    Set objParser = Nothing
    
End Sub

Private Sub SetGraphAttributeFromGraphNode(ByRef GraphControl As PDSIGraph, ByRef GraphNode As IXMLDOMNode, ByRef AttributeChanges As Boolean)
                
    Dim objNode As IXMLDOMNode
    For Each objNode In GraphNode.childNodes
        If objNode.nodeName = XML_TAG_GRAPH_ATTRIBUTES Then
            SetAttributeFromGraphAttributeNode GraphControl, objNode
            AttributeChanges = True
            Exit For
        End If
    Next objNode
    
End Sub

'Abstract   : Set View object attributes retrieved from <ATTRIBUTE> tag inside <GRAPH> tag
Private Sub SetAttributeFromGraphAttributeNode(ByRef GraphControl As PDSIGraph, ByRef GraphAttributeNode As IXMLDOMNode)
       
    With GraphControl
        Dim objNode As IXMLDOMNode
        For Each objNode In GraphAttributeNode.childNodes
            Select Case objNode.nodeName
                Case "AllowConfiguration"
                    .AllowConfiguration = CBool(objNode.Text)
                Case "AllowConfigurationSeries"
                    .AllowConfigurationSeries = CBool(objNode.Text)
                Case "Appearance"
                    .Appearance = CInt(objNode.Text)
                Case "BackColor"
                    .BackColor = CLng(objNode.Text)
                Case "BorderStyle"
                    .BorderStyle = CInt(objNode.Text)
                Case "ChartBackColor"
                    .ChartBackColor = CLng(objNode.Text)
                Case "ChartBorderColor"
                    .ChartBorderColor = CLng(objNode.Text)
                Case "ChartLabel"
                    SetAttributeFromGraphLabelNode .ChartLabel, objNode
                Case "GraphBottom"
                    'read only property
                Case "GraphLeft"
                    'read only property
                Case "GraphLegend"
                    SetAttributeFromGraphLegendNode .GraphLegend, objNode
                Case "GraphRight"
                    'read only property
                Case "GraphText"
                    SetAttributeFromGraphTextNode .GraphText, objNode
                Case "GraphTop"
                    'read only property
                Case "Height"
                    'read only property
                Case "InterceptFont"
                    SetAttributeFromFontNode .InterceptFont, objNode
                Case "InterceptUnits"
                    .InterceptUnits = CStr(objNode.Text)
                Case "LineObjects"
                    SetAttributeFromLineObjectsNode .LineObjects, objNode
                Case "Lines"
                    SetAttributeFromLinesNode .Lines, objNode
                Case "MultiScale"
                    .MultiScale = CBool(objNode.Text)
                Case "NoRightMargin"
                    .NoRightMargin = CBool(objNode.Text)
                Case "AllSeries"
                    SetAttributeFromAllSeriesNode .Series, objNode
                Case "ShowInterceptDepth"
                    .ShowInterceptDepth = CBool(objNode.Text)
                Case "ShowInterceptPoint"
                    .ShowInterceptPoint = CBool(objNode.Text)
                Case "Text_Author"
                    .Text_Author = CStr(objNode.Text)
                Case "Text_Created"
                    .Text_Created = CStr(objNode.Text)
                Case "Text_Modified"
                    .Text_Modified = CStr(objNode.Text)
                Case "Text_Suite"
                    .Text_Suite = CStr(objNode.Text)
                Case "Text_ViewTitle"
                    .Text_ViewTitle = CStr(objNode.Text)
                Case "Text_WellPath"
                    .Text_WellPath = CStr(objNode.Text)
                Case "TextObjects"
                    SetAttributeFromTextObjectsNode .TextObjects, objNode
                Case "TrackPoint"
                    SetAttributeFromSeriesPointNode .TrackPoint, objNode
                Case "Text_Suite"
                    .Text_Suite = CStr(objNode.Text)
                Case "TrendLabelContents"
                    .TrendLabelContents = CInt(objNode.Text)
                Case "TrendLabelUnits"
                    .TrendLabelUnits = CStr(objNode.Text)
                Case "Trends"
                    SetAttributeFromTrendsNode .Trends, objNode
                Case "XAxis"
                    SetAttributeFromGraphAxisNode .XAxis, objNode
                Case "XAxisLabel"
                    SetAttributeFromGraphLabelNode .XAxisLabel, objNode
                Case "YAxis"
                    SetAttributeFromGraphAxisNode .YAxis, objNode
                Case "YAxisLabel"
                    SetAttributeFromGraphLabelNode .YAxisLabel, objNode
                Case "ZoomXAxis"
                    SetAttributeFromGraphAxisNode .ZoomXAxis, objNode
                Case "ZoomYAxis"
                    SetAttributeFromGraphAxisNode .ZoomYAxis, objNode
            End Select
        Next objNode
    End With
    
End Sub

Private Sub SetAttributeFromGraphLabelNode(ByRef GraphLabel As CGraphLabel, ByRef GraphLabelNode As IXMLDOMNode)
    
    With GraphLabel
        Dim objNode As IXMLDOMNode
        For Each objNode In GraphLabelNode.childNodes
            Select Case objNode.nodeName
                Case "BackColor"
                    .BackColor = CLng(objNode.Text)
                Case "BorderColor"
                    .BorderColor = CLng(objNode.Text)
                Case "Caption"
                    .Caption = objNode.Text
                Case "Font"
                    SetAttributeFromFontNode .Font, objNode
                Case "Height"
                    .Height = CDbl(objNode.Text)
                Case "Leftx"
                    .Leftx = CDbl(objNode.Text)
                Case "OffsetX"
                    .OffsetX = CDbl(objNode.Text)
                Case "OffsetY"
                    .OffsetY = CDbl(objNode.Text)
                Case "Wide"
                    .Wide = CDbl(objNode.Text)
            End Select
        Next objNode
    End With
    
End Sub

Private Sub SetAttributeFromGraphLegendNode(ByRef GraphLegend As CLegend, ByRef GraphLegendNode As IXMLDOMNode)
        
    With GraphLegend
        Dim objNode As IXMLDOMNode
        For Each objNode In GraphLegendNode.childNodes
            Select Case objNode.nodeName
                Case "BackColor"
                    .BackColor = CLng(objNode.Text)
                Case "BorderColor"
                    .BorderColor = CLng(objNode.Text)
                Case "Font"
                    SetAttributeFromFontNode .Font, objNode
                Case "HAlign"
                    .HAlign = CInt(objNode.Text)
                Case "Height"
                    .Height = CDbl(objNode.Text)
                Case "OffsetX"
                    .OffsetX = CDbl(objNode.Text)
                Case "OffsetY"
                    .OffsetY = CDbl(objNode.Text)
                Case "VAlign"
                    .VAlign = CInt(objNode.Text)
                Case "Visible"
                    .Visible = CBool(objNode.Text)
                Case "Width"
                    .Width = CDbl(objNode.Text)
                Case "X"
                    .x = CDbl(objNode.Text)
                Case "Y"
                    .y = CDbl(objNode.Text)
            End Select
        Next objNode
    End With
    
End Sub

Private Sub SetAttributeFromGraphTextNode(ByRef GraphText As CText, ByRef GraphTextNode As IXMLDOMNode)
    
    With GraphText
        Dim objNode As IXMLDOMNode
        For Each objNode In GraphTextNode.childNodes
            Select Case objNode.nodeName
                Case "BackColor"
                    .BackColor = CLng(objNode.Text)
                Case "BorderColor"
                    .BorderColor = CLng(objNode.Text)
                Case "HAlign"
                    .HAlign = CInt(objNode.Text)
                Case "Height"
                    .Height = CDbl(objNode.Text)
                Case "OffsetX"
                    .OffsetX = CDbl(objNode.Text)
                Case "OffsetY"
                    .OffsetY = CDbl(objNode.Text)
                Case "SubTitle"
                    .SubTitle = CStr(objNode.Text)
                Case "SubTitleFont"
                    SetAttributeFromFontNode .SubTitleFont, objNode
                Case "SubTitleMask"
                    .SubTitleMask = CLng(objNode.Text)
                Case "Text"
                    .Text = CStr(objNode.Text)
                Case "TextFont"
                    SetAttributeFromFontNode .TextFont, objNode
                Case "TextMask"
                    .TextMask = CLng(objNode.Text)
                Case "Title"
                    .Title = CStr(objNode.Text)
                Case "TitleFont"
                    SetAttributeFromFontNode .TitleFont, objNode
                Case "TitleMask"
                    .TitleMask = CLng(objNode.Text)
                Case "VAlign"
                    .VAlign = CInt(objNode.Text)
                Case "Visible"
                    .Visible = CBool(objNode.Text)
                Case "Width"
                    .Width = CDbl(objNode.Text)
                Case "X"
                    .x = CDbl(objNode.Text)
                Case "Y"
                    .y = CDbl(objNode.Text)
            End Select
        Next objNode
    End With
        
End Sub

Private Sub SetAttributeFromAllSeriesNode(ByRef AllSeries As CSeriesCol, ByRef AllSeriesNode As IXMLDOMNode)
            
    With AllSeries
        Dim objNode As IXMLDOMNode, objSeries As CSeries
        For Each objNode In AllSeriesNode.childNodes
            Select Case objNode.nodeName
                Case "Series"
                    Set objSeries = .Add("", "")
                    SetAttributeFromSeriesNode objSeries, objNode
            End Select
        Next objNode
    End With
        
End Sub

Private Sub SetAttributeFromSeriesNode(ByRef Series As CSeries, ByRef SeriesNode As IXMLDOMNode)
    
    With Series
        Dim objNode As IXMLDOMNode
        For Each objNode In SeriesNode.childNodes
            Select Case objNode.nodeName
                Case "AllowLineStyle"
                    .AllowLineStyle = CBool(objNode.Text)
                Case "CanShift"
                    .CanShift = CBool(objNode.Text)
                Case "Created"
                    .Created = CBool(objNode.Text)
                Case "DataLabelContents"
                    .DataLabelContents = CInt(objNode.Text)
                Case "DataLabelFont"
                    SetAttributeFromFontNode .DataLabelFont, objNode
                Case "DataLabelHorizontalPos"
                    .DataLabelHorizontalPos = CInt(objNode.Text)
                Case "DataLabelVerticalPos"
                    .DataLabelVerticalPos = CInt(objNode.Text)
                Case "Deleted"
                    .Deleted = CBool(objNode.Text)
                Case "LineColor"
                    .LineColor = CLng(objNode.Text)
                Case "LineSize"
                    .LineSize = CSng(objNode.Text)
                Case "LineStyle"
                    .LineStyle = CInt(objNode.Text)
                Case "Locked"
                    .Locked = CBool(objNode.Text)
                Case "MarkerBorder"
                    .MarkerBorder = CBool(objNode.Text)
                Case "MarkerBorderColor"
                    .MarkerBorderColor = CLng(objNode.Text)
                Case "ScaleMaxX"
                    .ScaleMaxX = CDbl(objNode.Text)
                Case "ScaleMinX"
                    .ScaleMinX = CDbl(objNode.Text)
                Case "ScaleXReverse"
                    .ScaleXReverse = CBool(objNode.Text)
                Case "SeriesLabel"
                    .SeriesLabel = CStr(objNode.Text)
                Case "SeriesPoints"
                    '
                Case "SeriesShape"
                    .SeriesShape = CInt(objNode.Text)
                Case "SeriesShapeColor"
                    .SeriesShapeColor = CLng(objNode.Text)
                Case "SeriesShapeSize"
                    .SeriesShapeSize = CSng(objNode.Text)
                Case "ShiftDepth"
                    .ShiftDepth = CDbl(objNode.Text)
                Case "ShiftPressure"
                    .ShiftPressure = CDbl(objNode.Text)
                Case "ShowDataLabel"
                    .ShowDataLabel = CBool(objNode.Text)
                Case "ShowInLegend"
                    .ShowInLegend = CBool(objNode.Text)
                Case "ShowLine"
                    .ShowLine = CBool(objNode.Text)
                Case "ShowMarkers"
                    .ShowMarkers = CBool(objNode.Text)
                Case "ShowTrendline"
                    .ShowTrendline = CBool(objNode.Text)
                Case "SpecialSeries"
                    .SpecialSeries = CBool(objNode.Text)
                Case "TipOrderXY"
                    .TipOrderXY = CBool(objNode.Text)
                Case "TrendA"
                    SetAttributeFromSeriesPointNode .TrendA, objNode
                Case "TrendB"
                    SetAttributeFromSeriesPointNode .TrendB, objNode
                Case "TrendForecastBackward"
                    .TrendForecastBackward = CInt(objNode.Text)
                Case "TrendForecastForward"
                    .TrendForecastForward = CInt(objNode.Text)
                Case "TrendlineColor"
                    .TrendlineColor = CLng(objNode.Text)
                Case "TrendlineLabel"
                    .TrendlineLabel = objNode.Text
                Case "TrendlineSize"
                    .TrendlineSize = CInt(objNode.Text)
                Case "TrendLineStyle"
                    .TrendLineStyle = CInt(objNode.Text)
                Case "TrendPoints"
                    SetAttributeFromSeriesPointsNode .TrendPoints, objNode
                Case "Visible"
                    .Visible = CBool(objNode.Text)
                Case "XDecimals"
                    .XDecimals = CLng(objNode.Text)
                Case "XFormat"
                    .XFormat = objNode.Text
                Case "XLabel"
                    .XLabel = objNode.Text
                Case "XUOM"
                    .XUOM = objNode.Text
                Case "YDecimals"
                    .YDecimals = CLng(objNode.Text)
                Case "YFormat"
                    .YFormat = objNode.Text
                Case "YLabel"
                    .YLabel = objNode.Text
                Case "YUOM"
                    .YUOM = objNode.Text
            End Select
        Next objNode
    End With
    
End Sub

Private Sub SetAttributeFromSeriesPointsNode(ByRef SeriesPoints As CSeriesPoints, ByRef SeriesPointsNode As IXMLDOMNode)
    
    With SeriesPoints
        Dim objNode As IXMLDOMNode, objSeriesPoint As CSeriesPoint, obj As Object
        For Each objNode In SeriesPointsNode.childNodes
            Select Case objNode.nodeName
                Case "SeriesPoint", "Point"
                    Set obj = objNode.Attributes.getNamedItem("Key")
                    If obj Is Nothing Then
                        Set objSeriesPoint = .Add(0, 0)
                    Else
                        Set objSeriesPoint = .Add(0, 0, objNode.Attributes.getNamedItem("Key").Text)
                    End If
                    SetAttributeFromSeriesPointNode objSeriesPoint, objNode
            End Select
        Next objNode
    End With
    
End Sub

Private Sub SetAttributeFromSeriesPointNode(ByRef SeriesPoint As CSeriesPoint, ByRef SeriesPointNode As IXMLDOMNode)

    With SeriesPoint
        Dim objNode As IXMLDOMNode
        For Each objNode In SeriesPointNode.childNodes
            Select Case objNode.nodeName
                Case "Deleted"
                    .Deleted = CBool(objNode.Text)
                Case "IsNew"
                    .IsNew = CBool(objNode.Text)
                Case "RecID"
                    .RecID = objNode.Text
                Case "X"
                    .x = CDbl(objNode.Text)
                Case "Y"
                    .y = CDbl(objNode.Text)
                Case "Key"
                    .key = objNode.Text
            End Select
        Next objNode
    End With
    
End Sub

Private Sub SetAttributeFromLineObjectsNode(ByRef LineObjects As CLineObjCol, ByRef LineObjectsNode As IXMLDOMNode)
        
    Dim objNode As IXMLDOMNode, objLine As CLineObj
    With LineObjects
        Dim objPointA As CSeriesPoint, objPointB As CSeriesPoint, strKey As String
        For Each objNode In LineObjectsNode.childNodes
            Select Case objNode.nodeName
                Case "LineObject"
                    Set objPointA = New CSeriesPoint
                    Set objPointB = New CSeriesPoint
                    Set objLine = .Add(objPointA, objPointB, True, "", CStr(objNode.Attributes(0).Text))
                    SetAttributeFromLineObjectNode objLine, objNode
            End Select
        Next objNode
    End With
    
End Sub

Private Sub SetAttributeFromLineObjectNode(ByRef LineObject As CLineObj, ByRef LineObjectNode As IXMLDOMNode)
        
    Dim objNode As IXMLDOMNode
    With LineObject
        For Each objNode In LineObjectNode.childNodes
            Select Case objNode.nodeName
                Case "CaptionBackColor"
                    .CaptionBackColor = CLng(objNode.Text)
                Case "CaptionBorder"
                    .CaptionBorder = CBool(objNode.Text)
                Case "CaptionBorderColor"
                    .CaptionBorderColor = CLng(objNode.Text)
                Case "CaptionHeight"
                    .CaptionHeight = CDbl(objNode.Text)
                Case "CaptionHzAlign"
                    .CaptionHzAlign = CInt(objNode.Text)
                Case "CaptionOffsetX"
                    .CaptionOffsetX = CDbl(objNode.Text)
                Case "CaptionOffsetY"
                    .CaptionOffsetY = CDbl(objNode.Text)
                Case "CaptionTransparent"
                    .CaptionTransparent = CBool(objNode.Text)
                Case "CaptionVertAlign"
                    .CaptionVertAlign = CInt(objNode.Text)
                Case "CaptionWidth"
                    .CaptionWidth = CDbl(objNode.Text)
                Case "CaptionX"
                    .CaptionX = CDbl(objNode.Text)
                Case "CaptionY"
                    .CaptionY = CDbl(objNode.Text)
                Case "Color"
                    .Color = CLng(objNode.Text)
                Case "Deleted"
                    .Deleted = CBool(objNode.Text)
                Case "Enabled"
                    .Enabled = CBool(objNode.Text)
                Case "Font"
                    SetAttributeFromFontNode .Font, objNode
                Case "Key"
                    .key = objNode.Text
                Case "Label"
                    .Label = CStr(objNode.Text)
                Case "LineStyle"
                    .LineStyle = CInt(objNode.Text)
                Case "LineType"
                    .LineType = CInt(objNode.Text)
                Case "Moved"
                    .Moved = CBool(objNode.Text)
                Case "PointA"
                    SetAttributeFromSeriesPointNode .PointA, objNode
                Case "PointB"
                    SetAttributeFromSeriesPointNode .PointB, objNode
                Case "ShowLabel"
                    .ShowLabel = CBool(objNode.Text)
                Case "Size"
                    .Size = CInt(objNode.Text)
                Case "TagLineColor"
                    .TagLineColor = CLng(objNode.Text)
                Case "TagLineStyle"
                    .TagLineStyle = CInt(objNode.Text)
                Case "Visible"
                    .Visible = CBool(objNode.Text)
            End Select
        Next objNode
    End With
    
End Sub

Private Sub SetAttributeFromLinesNode(ByRef Lines As CLineCol, ByRef LinesNode As IXMLDOMNode)
    
    With Lines
        Dim objNode As IXMLDOMNode, objLine As CLine
        Dim objPtA As CSeriesPoint, objPtB As CSeriesPoint
        For Each objNode In LinesNode.childNodes
            Select Case objNode.nodeName
                Case "Line"
                    Set objPtA = New CSeriesPoint
                    Set objPtB = New CSeriesPoint
                    Set objLine = .Add("", 0, objPtA, objPtB)
                    SetAttributeFromLineNode objLine, objNode
            End Select
        Next objNode
    End With
    
End Sub

Private Sub SetAttributeFromLineNode(ByRef Line As CLine, ByRef LineNode As IXMLDOMNode)
    
    With Line
        Dim objNode As IXMLDOMNode
        For Each objNode In LineNode.childNodes
            Select Case objNode.nodeName
                Case "Caption"
                    .Caption = objNode.Text
                Case "Color"
                    .Color = CLng(objNode.Text)
                Case "Font"
                    SetAttributeFromFontNode .Font, objNode
                Case "Height"
                    .Height = CDbl(objNode.Text)
                Case "Label"
                    .Label = objNode.Text
                Case "LabelHorizontalPos"
                    .LabelHorizontalPos = CInt(objNode.Text)
                Case "LabelVerticalPos"
                    .LabelVerticalPos = CInt(objNode.Text)
                Case "LineStyle"
                    .LineStyle = CInt(objNode.Text)
                Case "PtA"
                    SetAttributeFromSeriesPointNode .PtA, objNode
                Case "PtB"
                    SetAttributeFromSeriesPointNode .PtB, objNode
                Case "Size"
                    .Size = CInt(objNode.Text)
                Case "TagLineColor"
                    .TagLineColor = CLng(objNode.Text)
                Case "TagLineSize"
                    .TagLineSize = CInt(objNode.Text)
                Case "TagLineStyle"
                    .TagLineStyle = CInt(objNode.Text)
                Case "TagLineVisible"
                    .TagLineVisible = CBool(objNode.Text)
                Case "Width"
                    .Width = CDbl(objNode.Text)
                Case "X"
                    .x = CDbl(objNode.Text)
                Case "Y"
                    .y = CDbl(objNode.Text)
            End Select
        Next objNode
    End With
    
End Sub

Private Sub SetAttributeFromTextObjectsNode(ByRef TextObjects As CTextObjCol, ByRef TextObjectsNode As IXMLDOMNode)
    
    With TextObjects
        Dim objNode As IXMLDOMNode, objTextObject As CTextObj
        For Each objNode In TextObjectsNode.childNodes
            Select Case objNode.nodeName
                Case "TextObject"
                    Set objTextObject = TextObjects.Add("")
                    SetAttributeFromTextObjectNode objTextObject, objNode
            End Select
        Next objNode
    End With
    
End Sub

Private Sub SetAttributeFromTextObjectNode(ByRef TextObject As CTextObj, ByRef TextObjectNode As IXMLDOMNode)
    
    With TextObject
        Dim objNode As IXMLDOMNode
        For Each objNode In TextObjectNode.childNodes
            Select Case objNode.nodeName
                Case "BackColor"
                    .BackColor = CLng(objNode.Text)
                Case "Border"
                    .Border = CBool(objNode.Text)
                Case "BorderColor"
                    .BorderColor = CLng(objNode.Text)
                Case "Caption"
                    .Caption = CStr(objNode.Text)
                Case "Deleted"
                    .Deleted = CBool(objNode.Text)
                Case "Font"
                    SetAttributeFromFontNode .Font, objNode
                Case "Height"
                    .Height = CDbl(objNode.Text)
                Case "IsNew"
                    .IsNew = CBool(objNode.Text)
                Case "Leftx"
                    .Leftx = CDbl(objNode.Text)
                Case "OffsetX"
                    .OffsetX = CDbl(objNode.Text)
                Case "OffsetY"
                    .OffsetY = CDbl(objNode.Text)
                Case "Top"
                    .Top = CDbl(objNode.Text)
                Case "Transparent"
                    .Transparent = CBool(objNode.Text)
                Case "Visible"
                    .Visible = CBool(objNode.Text)
                Case "Wide"
                    .Wide = CDbl(objNode.Text)
                Case "X"
                    .x = CDbl(objNode.Text)
                Case "Y"
                    .y = CDbl(objNode.Text)
            End Select
        Next objNode
    End With
    
End Sub

Private Sub SetAttributeFromTrendsNode(ByRef Trends As CTrendCol, ByRef TrendsNode As IXMLDOMNode)
    
    With Trends
        Dim objNode As IXMLDOMNode
        For Each objNode In TrendsNode.childNodes
            If objNode.nodeName = "Trend" Then
                Dim objTrend As CTrend
                Set objTrend = Trends.Add(Nothing, Nothing, True, "", "")
                SetAttributeFromTrendNode objTrend, objNode
            End If
        Next objNode
    End With
    
End Sub

Private Sub SetAttributeFromTrendNode(ByRef Trend As CTrend, ByRef TrendNode As IXMLDOMNode)
    
    With Trend
        Dim objNode As IXMLDOMNode
        For Each objNode In TrendNode.childNodes
            Select Case objNode.nodeName
                Case "Caption"
                    .Caption = objNode.Text
                Case "CaptionBackColor"
                    .CaptionBackColor = CLng(objNode.Text)
                Case "CaptionBorder"
                    .CaptionBorder = CBool(objNode.Text)
                Case "CaptionBorderColor"
                    .CaptionBorderColor = CLng(objNode.Text)
                Case "CaptionHeight"
                    .CaptionHeight = CDbl(objNode.Text)
                Case "CaptionOffsetX"
                    .CaptionOffsetX = CDbl(objNode.Text)
                Case "CaptionOffsetY"
                    .CaptionOffsetY = CDbl(objNode.Text)
                Case "CaptionTransparent"
                    .CaptionTransparent = CBool(objNode.Text)
                Case "CaptionWidth"
                    .CaptionWidth = CDbl(objNode.Text)
                Case "CaptionX"
                    .CaptionX = CDbl(objNode.Text)
                Case "CaptionY"
                    .CaptionY = CDbl(objNode.Text)
                Case "Color"
                    .Color = CLng(objNode.Text)
                Case "Deleted"
                    .Deleted = CBool(objNode.Text)
                Case "Enabled"
                    .Enabled = CBool(objNode.Text)
                Case "Font"
                    SetAttributeFromFontNode .Font, objNode
                Case "ForecastBackward"
                    .ForecastBackward = CInt(objNode.Text)
                Case "ForecastForward"
                    .ForecastForward = CInt(objNode.Text)
                Case "Gradient"
                    .Gradient = CDbl(objNode.Text)
                Case "KeepWithData"
                    .KeepWithData = CBool(objNode.Text)
                Case "LinearRegressionLine"
                    .LinearRegressionLine = CBool(objNode.Text)
                Case "LineStyle"
                    .LineStyle = CInt(objNode.Text)
                Case "Moved"
                    .Moved = CBool(objNode.Text)
                Case "NeedsRecalc"
                    .NeedsRecalc = CBool(objNode.Text)
                    .NeedsRecalc = True
                Case "PointA"
                    Dim objPointA As CSeriesPoint
                    Set objPointA = New CSeriesPoint
                    SetAttributeFromSeriesPointNode objPointA, objNode
                    Set .PointA = objPointA
                Case "PointB"
                    Dim objPointB As CSeriesPoint
                    Set objPointB = New CSeriesPoint
                    SetAttributeFromSeriesPointNode objPointB, objNode
                    Set .PointB = objPointB
                Case "Points"
                    SetAttributeFromSeriesPointsNode .Points, objNode
                Case "RegressionType"
                    .RegressionType = CInt(objNode.Text)
                Case "Rsquared"
                    .Rsquared = CDbl(objNode.Text)
                Case "ShowEquation"
                    .ShowEquation = CBool(objNode.Text)
                Case "ShowGradient"
                    .ShowGradient = CBool(objNode.Text)
                Case "ShowInLegend"
                    .ShowInLegend = CBool(objNode.Text)
                Case "ShowLabel"
                    .ShowLabel = CBool(objNode.Text)
                Case "ShowRSquared"
                    .ShowRSquared = CBool(objNode.Text)
                Case "Size"
                    .Size = CInt(objNode.Text)
                Case "Slope"
                    .Slope = CDbl(objNode.Text)
                Case "TagLineColor"
                    .TagLineColor = CLng(objNode.Text)
                Case "TagLineStyle"
                    .TagLineStyle = CInt(objNode.Text)
                Case "TrendLabel"
                    .TrendLabel = CStr(objNode.Text)
                Case "Visible"
                    .Visible = CBool(objNode.Text)
                Case "YSection"
                    .YSection = CDbl(objNode.Text)
            End Select
        Next objNode
    End With
    
End Sub

Private Sub SetAttributeFromGraphAxisNode(ByRef GraphAxis As CGraphAxis, ByRef GraphAxisNode As IXMLDOMNode)
    
    With GraphAxis
        Dim objNode As IXMLDOMNode
        For Each objNode In GraphAxisNode.childNodes
            Select Case objNode.nodeName
                Case "AxisColor"
                    .AxisColor = CLng(objNode.Text)
                Case "AxisLineStyle"
                    .AxisLineStyle = CInt(objNode.Text)
                Case "AxisTickMark"
                    .AxisTickMark = CInt(objNode.Text)
                Case "Decimals"
                    .Decimals = CInt(objNode.Text)
                Case "Font"
                    SetAttributeFromFontNode .Font, objNode
                Case "LogScale"
                    .LogScale = CBool(objNode.Text)
                Case "Max"
                    .Max = CDbl(objNode.Text)
                Case "Min"
                    .Min = CDbl(objNode.Text)
                Case "MinorAxisColor"
                    .MinorAxisColor = CLng(objNode.Text)
                Case "MinorAxisLineStyle"
                    .MinorAxisLineStyle = CInt(objNode.Text)
                Case "MinorAxisTickMark"
                    .MinorAxisTickMark = CInt(objNode.Text)
                Case "MinorUnit"
                    .MinorUnit = CDbl(objNode.Text)
                Case "Reverse"
                    .Reverse = CBool(objNode.Text)
                Case "ShowGridlines"
                    .ShowGridlines = CBool(objNode.Text)
                Case "ShowMinorGridlines"
                    .ShowMinorGridlines = CBool(objNode.Text)
                Case "ShowScale"
                    .ShowScale = CBool(objNode.Text)
                Case "Unit"
                    .Unit = CDbl(objNode.Text)
            End Select
        Next objNode
    End With
    
End Sub

Private Sub SetAttributeFromFontNode(ByRef Font As CFont, ByRef FontNode As IXMLDOMNode)
    
    Dim objNode As IXMLDOMNode
    With Font
        For Each objNode In FontNode.childNodes
            Select Case objNode.nodeName
                Case "Bold"
                    .Bold = CBool(objNode.Text)
                Case "Color"
                    .Color = CLng(objNode.Text)
                Case "FontName"
                    .FontName = CStr(objNode.Text)
                Case "Italic"
                    .Italic = CBool(objNode.Text)
                Case "Size"
                    .Size = CSng(objNode.Text)
                Case "Strikethru"
                    .Strikethru = CBool(objNode.Text)
                Case "Underline"
                    .Underline = CBool(objNode.Text)
            End Select
        Next objNode
    End With
    
End Sub

'Abstract   : Set View object attributes retrieved from <VIEW_FIELDS> tag
Private Sub SetAttributeFromViewFieldsNode(ByRef View As View, ByRef ViewFieldsNode As IXMLDOMNode)
    
    Dim objFields As Collection
    Set objFields = New Collection
        
    'build a collection of ViewField
    Dim objFieldNode As IXMLDOMNode, objField As ViewField
    Dim strTable As String, strField As String, objNode As IXMLDOMNode, strKey As String
    Dim intFieldSeq As Integer
    
    For Each objFieldNode In ViewFieldsNode.childNodes
        
        Set objField = New ViewField
        intFieldSeq = 0
        
        For Each objNode In objFieldNode.childNodes
            
            Select Case objNode.nodeName
                Case "FieldAlias"
                    objField.FieldAlias = objNode.Text
                Case "FormatString"
                    objField.FormatString = objNode.Text
                Case "MaxLength"
                    objField.MaxLength = CInt(objNode.Text)
                Case "StartInNewLine"
                    objField.StartInNewLine = CBool(objNode.Text)
                Case "Unit"
                    objField.Unit = objNode.Text
                Case "UnitName"
                    objField.UnitName = objNode.Text
                Case "ShowUnit"
                    objField.ShowUnit = CBool(objNode.Text)
                Case "SQLTableName"     'for backward compatibility
                    objField.ViewTable = View.GetViewTables(strTable)
                    strTable = objNode.Text
                Case "TableAlias"
                    strTable = objNode.Text
                    objField.ViewTable = View.GetViewTables(strTable)
                Case "SQLFieldName"
                    strField = objNode.Text
                    objField.ViewTableField = View.GetViewTables(strTable).GetViewTableFields(strField)
                Case "Sequence"
                    intFieldSeq = CInt(objNode.Text)
                Case "SuppressDuplicate"
                    objField.SuppressDuplicate = CBool(objNode.Text)
            End Select
                                    
        Next objNode
        
        If intFieldSeq > 0 Then
            objField.ViewTableField.Sequence = intFieldSeq
        End If
        
        strKey = objField.ViewTable.SQLTableName & "-" & objField.ViewTableField.SQLFieldName
        
        objFields.Add objField ', strKey
        
    Next objFieldNode
    
    View.SetViewFields objFields
    
End Sub

'Abstract   : Set View object attributes retrieved from <VIEW_LINKS> tag
Private Sub SetAttributeFromTableLinksNode(ByRef View As View, ByRef ViewTableLinksNode As IXMLDOMNode)
            
    Dim objLinkNode As IXMLDOMNode, objField As ViewField
    Dim objNode As IXMLDOMNode, objLink As ViewTableLink
            
    Dim objTables As Collection
    Set objTables = View.GetViewTables()
    
    'get collection of required link from database
    Dim objLinkManager As ViewTableLinkManager
    Set objLinkManager = New ViewTableLinkManager
    Dim objLinks As Collection
    Set objLinks = objLinkManager.GetTableLinks(objTables)
                        
    'build collection of additional link from XML
    Dim objAdditionalLinks As Collection
    Set objAdditionalLinks = New Collection
    
    For Each objLinkNode In ViewTableLinksNode.childNodes
        Set objLink = New ViewTableLink
        For Each objNode In objLinkNode.childNodes
            Select Case objNode.nodeName
                Case "PrimaryTable"
                    objLink.PrimaryTable = View.GetViewTables(objNode.Text)
                Case "PrimaryField"
                    objLink.PrimaryField = objNode.Text
                Case "PrimaryOuter"
                    objLink.PrimaryOuter = CBool(objNode.Text)
                Case "ForeignTable"
                    objLink.ForeignTable = View.GetViewTables(objNode.Text)
                Case "ForeignField"
                    objLink.ForeignField = objNode.Text
                Case "ForeignOuter"
                    objLink.ForeignOuter = CBool(objNode.Text)
            End Select
        Next objNode
        objAdditionalLinks.Add objLink
    Next objLinkNode
    
    'combine additional link to collection from DB
    For Each objLink In objLinks
        If IsAdditionalLink(objLink, objAdditionalLinks) Then
            objLinks.Remove objLink.LinkID
        End If
    Next objLink
            
    For Each objLink In objAdditionalLinks
        objLinks.Add objLink
    Next objLink
    
    'iterate through table collection to assign join type for each link
    Dim objTable As ViewTable, objDoneTables As Collection, objSurvivedLinks As Collection
    For Each objTable In objTables
        ProcessLinks objLinks, objTable, objDoneTables, objSurvivedLinks
    Next objTable
    Set objDoneTables = Nothing
    
    'anjing
    View.SetViewTableLinks objSurvivedLinks ' objLinks
    View.SetAdditionalViewTableLinks objSurvivedLinks
    
End Sub

'Abstract   : Find link connecting a table and collection of processed table and assign inner/outer attribute to it
Private Sub ProcessLinks(ByRef Links As Collection, ByRef Table As ViewTable, ByRef DoneTables As Collection, ByRef SurvivedLinks As Collection)
    
    Const ERROR_SOURCE As String = "TemplateManager.ProcessLinks"
    
    If DoneTables Is Nothing Then
        Set DoneTables = New Collection
        DoneTables.Add Table, Table.TableAlias
        Exit Sub
    End If
    
    If SurvivedLinks Is Nothing Then
        Set SurvivedLinks = New Collection
    End If
    
    Dim objLink As ViewTableLink, blnIsTableConnected As Boolean
    blnIsTableConnected = False
    For Each objLink In Links
        If IsLinkRequired(objLink, DoneTables) Then
            If IsLinkConnectedToTable(objLink, Table) Then
                If objLink.LinkID <> "" Then    'only process link from DB
                    If objLink.ForeignTable.TableAlias = Table.TableAlias Then
                        objLink.PrimaryOuter = False
                        objLink.ForeignOuter = False
                    Else
                        objLink.PrimaryOuter = False
                        objLink.ForeignOuter = True
                    End If
                End If
                SurvivedLinks.Add objLink
                DoneTables.Add Table, Table.TableAlias
                blnIsTableConnected = True
                Exit For
            End If
        End If
    Next objLink
                    
    If Not blnIsTableConnected Then
        Err.Raise vbObjectError + ERROR_BASE + 1600, ERROR_SOURCE, "Table " & Table.TableAlias & " is not in the right order."
    End If
    
End Sub

'Abstract   : Check whether a link is required (either primary table or foreign table exist in table collection)
Private Function IsLinkRequired(ByRef Link As ViewTableLink, ByRef Tables As Collection) As Boolean
    
    Dim intMax As Integer
    intMax = Tables.Count
    
    Dim i As Integer, objTable As ViewTable
    For i = 1 To intMax
        Set objTable = Tables(i)
        If IsLinkConnectedToTable(Link, objTable) Then
            Exit For
        End If
    Next i
    
    IsLinkRequired = (i <= intMax)
        
End Function

Private Function IsAdditionalLink(ByRef Link As ViewTableLink, ByRef AdditionalLinks As Collection)
    
    Dim intMax As Integer
    intMax = AdditionalLinks.Count
    
    Dim i As Integer, objLink As ViewTableLink
    For i = 1 To intMax
        Set objLink = AdditionalLinks(i)
        If IsLinksEqual(Link, objLink) Then
            Exit For
        End If
    Next i
    
    IsAdditionalLink = (i <= intMax)
                            
End Function

Private Function IsLinksEqual(ByRef Link1 As ViewTableLink, ByRef Link2 As ViewTableLink) As Boolean
    
    IsLinksEqual = Link1.PrimaryTable.TableAlias = Link2.PrimaryTable.TableAlias _
                    And Link1.PrimaryField = Link2.PrimaryField _
                    And Link1.ForeignTable.TableAlias = Link2.ForeignTable.TableAlias _
                    And Link1.ForeignField = Link2.ForeignField
            
End Function

Private Function IsLinkConnectedToTable(ByRef Link As ViewTableLink, ByRef Table As ViewTable) As Boolean
    
    IsLinkConnectedToTable = ((Table.TableAlias = Link.PrimaryTable.TableAlias) _
                            Or (Table.TableAlias = Link.ForeignTable.TableAlias))
                            
End Function

Private Sub RemoveNotRequiredLinks(ByRef Links As Collection, ByRef Tables As Collection)
    
    Dim intMax As Integer
    intMax = Links.Count
    
    Dim i As Integer
    For i = intMax To 1 Step -1
        If Not IsLinkRequired(Links(i), Tables) Then
            Links.Remove i
        End If
    Next i
            
End Sub

'Abstract   : Set View object attributes retrieved from <SQL> tag
Private Sub SetAttributeFromSQLNode(ByRef View As View, HeaderNode As IXMLDOMNode)
    
    Dim objNode As IXMLDOMNode
    Dim typSQL As SQL
    For Each objNode In HeaderNode.childNodes
        If objNode.nodeName = "Select" Then
            typSQL.Select = objNode.Text
        ElseIf objNode.nodeName = "From" Then
            typSQL.From = objNode.Text
        ElseIf objNode.nodeName = "Where" Then
            typSQL.Where = objNode.Text
        ElseIf objNode.nodeName = "Order" Then
            typSQL.Order = objNode.Text
        End If
    Next objNode
    View.SQL = typSQL
    
End Sub

'Abstract   : Set Template object attributes retrieved from <TEMPLATE_INFO> tag
Private Sub SetAttributeFromTemplateNode(ByRef Template As Template, TemplateNode As IXMLDOMNode)
    
    Dim objNode As IXMLDOMNode
    For Each objNode In TemplateNode.childNodes
        With Template
            Select Case objNode.nodeName
                Case "TemplateID"
                    .TemplateID = objNode.Text
                Case "CustomName"
                    .CustomName = objNode.Text
                Case "Description"
                    .Description = objNode.Text
                Case "TemplateType"
                    .TemplateType = objNode.Text
                Case "GroupID"
                    .GroupID = objNode.Text
                Case "RecordType"
                    .RecordType = objNode.Text
                Case "ExportFormat"
                    .ExportFormat = objNode.Text
                Case "IsInternal"
                    .IsInternal = CBool(objNode.Text)
                Case "IsPrivate"
                    .IsPrivate = CBool(objNode.Text)
                Case "IsReadOnly"
                    .IsReadOnly = CBool(objNode.Text)
                Case "CreatedBy"
                    .CreatedBy = objNode.Text
                Case "CreatedDate"
                    .CreatedDate = CDate(Left$(objNode.Text, 4) & "/" & Mid$(objNode.Text, 5, 2) & "/" & Right$(objNode.Text, 2))
                Case "ModifiedBy"
                    .ModifiedBy = objNode.Text
                Case "ModifiedDate"
                    .ModifiedDate = CDate(Left$(objNode.Text, 4) & "/" & Mid$(objNode.Text, 5, 2) & "/" & Right$(objNode.Text, 2))
            End Select
        End With
    Next objNode
    
End Sub
    
'Abstract   : Return TemplateGroup object for current line of recordset
Private Function GetTemplateGroup(ByRef Data As ADODB.Recordset, Optional Group As TemplateGroup = Nothing) As TemplateGroup
        
    Dim objGroup As TemplateGroup
    Set objGroup = New TemplateGroup
    
    With objGroup
        .GroupID = Data("QRY_GROUPID")
        .GroupName = Data("GROUP_NAME")
        .Sequence = Data("SEQ")
        .ParentGroupID = Trim$(Data("PARENT_GROUPID") & "")
        .ParentGroup = Group
        .IsInternal = IIf(Data("INTERNAL"), True, False)
        .IsPrivate = IIf(Data("PRIVATE"), True, False)
        .UserID = Trim$(Data("USER_ID") & "")
    End With
    
    'return value
    Set GetTemplateGroup = objGroup

End Function

'Abstract   : Return Template object for current line of recordset
Private Function GetTemplate(ByRef Data As ADODB.Recordset, Optional ByRef Group = Nothing) As Template
    
    Dim objTemplate As Template
    Set objTemplate = New Template
    
    With objTemplate
        .TemplateID = Data("QRY_TEMPLATEID")
        .GroupID = Data("QRY_GROUPID")
        .Group = Group
        .CustomName = Trim$(Data("CUSTOM_NAME") & "")
        .BaseTypeID = Trim$(Data("BASE_TYPE") & "")
        .BaseType = Nothing
        .TemplateType = Trim$(Data("BASE_TYPE") & "")
        .ExportFormat = Data("EXPORT_FORMAT")
        .Description = Data("DESCRIPTION")
        .IsInternal = Data("INTERNAL")
        .IsPrivate = Data("PRIVATE")
        .SQLFromClause = ""     'will be filled when load view invoked
        .UserID = Data("CREATED_BY")
        .RecordType = Trim$(Data("RECORD_TYPE") & "")
        .CreatedBy = Data("CREATED_BY")
        .CreatedDate = Data("CREATE_DATE")
        .ModifiedBy = Data("MODIFIED_BY")
        .ModifiedDate = Data("MODIFIED_DATE")
    End With
    
    Set GetTemplate = objTemplate
    
End Function

'Abstract   : Persist the view to database (whether as new record or just update the existing template)
Private Sub TemplateManagerInterface_SaveView(ByRef View As View, ByRef Template As Template)
    
    Const ERROR_SOURCE As String = "TemplateManager.SaveView"
    
    On Error GoTo ErrorHandler
    
    If gblnIsReadOnly Then
        Err.Raise vbObjectError + ERROR_BASE + 1900, ERROR_SOURCE, "You are not authorized to save a REX template."
    End If
    
    If Template.TemplateID <> "" Then
        If Template.IsPrivate Then
            Err.Raise vbObjectError + ERROR_BASE + 1200, ERROR_SOURCE, "Could not save, template is read only."
        End If
    End If
    
    If Template.GroupID <> "" Then
        Dim objParent As TemplateGroup
        Set objParent = TemplateManagerInterface_GetTemplateGroupByID(Template.GroupID)
        If objParent.IsPrivate And Not objParent.IsInternal Then
            Err.Raise vbObjectError + ERROR_BASE + 1300, ERROR_SOURCE, "Could not save, template is in a read only folder."
        End If
        Set objParent = Nothing
    End If
    
    ValidateTemplateName Template.CustomName
    
    Dim objXML As MSXML2.DOMDocument30
    Set objXML = New MSXML2.DOMDocument30
            
    'create root element
    Dim objRoot As IXMLDOMElement
    Set objRoot = objXML.createElement("ROOT")
    objXML.appendChild objRoot
    
    'add <HEADER>..</HEADER> element
    objRoot.appendChild XMLElementHeader(objXML, View)
    
    'add <TABLES>..</TABLES> element
    objRoot.appendChild XMLElementTables(objXML, View)
            
    'add <WELL_FILTERS>..</WELL_FILTERS> element
    'Unremark the following code to if well selection to be persisted
    'objRoot.appendChild XMLElementWellFilters(objXML, View)
    
    'create <FIELD_FILTERS>..</FIELD_FILTERS> element
    objRoot.appendChild XMLElementFilters(objXML, View)
    
    'create <SORTS>..</SORTS> element
    objRoot.appendChild XMLElementSorts(objXML, View)
            
    'create <VIEW_FIELDS>..</VIEW_FIELDS> element
    objRoot.appendChild XMLElementViewFields(objXML, View)
    
    'create <GRAPH>..</GRAPH> element
    objRoot.appendChild XMLElementGraph(objXML, View)
            
    'create <TABLE_LINKS>..</TABLE_LINKS> element
    objRoot.appendChild XMLElementViewTableLinks(objXML, View)
    
    'create <SQL>..</SQL> element
    objRoot.appendChild XMLElementSQL(objXML, View)
    
    'construct query and insert/update database
    Dim strSQL As String
    With Template
        If Trim$(Template.TemplateID) = "" Then
            .IsPrivate = False
            strSQL = "INSERT INTO [QUERY_TEMPLATES]([QRY_TEMPLATEID], [QRY_GROUPID], [CUSTOM_NAME], [BASE_TYPE], [EXPORT_FORMAT], " & _
                "[DESCRIPTION], [INTERNAL], [PRIVATE], " & _
                "[XML_FILE], [RECORD_TYPE], [CREATED_BY], [CREATE_DATE], " & _
                "[MODIFIED_BY], [MODIFIED_DATE]) " & _
                "Values(DEFAULT, '" & .GroupID & "', '" & Replace(.CustomName, "'", "''") & "', '" & .BaseTypeID & "', '" & .ExportFormat & "', " & _
                "'" & Replace(.Description, "'", "''") & "', " & IIf(.IsInternal, "1", "0") & ", " & IIf(.IsPrivate, "1", "0") & ", " & _
                "'" & Replace(objXML.xml, "'", "''") & "', '" & .RecordType & "', '" & .CreatedBy & "', '" & Format$(.CreatedDate, SQL_DATE_FORMAT) & "', " & _
                "'" & .ModifiedBy & "', '" & Format$(.ModifiedDate, SQL_DATE_FORMAT) & "')"
        Else
            strSQL = "Update QUERY_TEMPLATES " & _
                "Set BASE_TYPE = '" & .TemplateType & "', " & _
                "EXPORT_FORMAT = '" & .ExportFormat & "', " & _
                "XML_FILE = '" & Replace(objXML.xml, "'", "''") & "', " & _
                "DESCRIPTION = '" & Replace(.Description, "'", "''") & "', " & _
                "MODIFIED_BY = '" & .ModifiedBy & "', " & _
                "MODIFIED_DATE = '" & Format$(.ModifiedDate, SQL_DATE_FORMAT) & "' " & _
                "Where QRY_TEMPLATEID = '" & Template.TemplateID & "'"
        End If
    End With
    SQLConnectionQuery.Execute strSQL
            
    'populate template id for the template just inserted
    If Trim$(Template.TemplateID) = "" Then
        Dim strTemplateID As String
        strTemplateID = GetTemplateID(Template.GroupID, Template.CustomName)
        If strTemplateID <> "" Then
            Template.TemplateID = strTemplateID
        End If
    End If
    
    View.IsDirty = False
    
    Exit Sub
    
ErrorHandler:
    
    If Err.Number = -2147217873 Then
        Err.Raise vbObjectError + ERROR_BASE + 1100, ERROR_SOURCE, "A template with the name specified already exists."
    Else
        Err.Raise Err.Number, Err.Source, Err.Description, Err.HelpFile, Err.HelpContext
    End If
    
End Sub

'Abstract   : Return XML element for well filter collection
Private Function XMLElementHeader(ByRef XMLDocument As MSXML2.DOMDocument30, ByRef View As View) As IXMLDOMElement
    
    'create one element of xml
    Dim objXMLHeader As IXMLDOMElement
    Set objXMLHeader = XMLDocument.createElement(XML_TAG_HEADER)
    
    'versions
    Dim objXMLVersion As IXMLDOMElement
    Set objXMLVersion = XMLDocument.createElement("VERSION")
    objXMLVersion.appendChild XMLElementWithContent(XMLDocument, "Major", CStr(View.VersionMajor))
    objXMLVersion.appendChild XMLElementWithContent(XMLDocument, "Minor", CStr(View.VersionMinor))
    objXMLHeader.appendChild objXMLVersion
    
    objXMLHeader.appendChild XMLElementWithContent(XMLDocument, "SQLFromClause", View.TemplateSource.SQLFromClause)
    objXMLHeader.appendChild XMLElementWithContent(XMLDocument, "LogicalFilterOperator", View.LogicalFilterOperator)
    objXMLHeader.appendChild XMLElementWithContent(XMLDocument, "ExportFileName", View.ExportFileName)
    objXMLHeader.appendChild XMLElementWithContent(XMLDocument, "IsHeader", View.IsHeader)
    objXMLHeader.appendChild XMLElementWithContent(XMLDocument, "IsUnit", View.IsUnit)
    objXMLHeader.appendChild XMLElementWithContent(XMLDocument, "Destination", View.Destination)
            
    'return value
    Set XMLElementHeader = objXMLHeader
    
End Function

'Abstract   : Return XML element for ViewTable collection
Private Function XMLElementTables(ByRef XMLDocument As MSXML2.DOMDocument30, ByRef View As View) As IXMLDOMElement
    
    'create one element of xml
    Dim objXMLTables As IXMLDOMElement
    Set objXMLTables = XMLDocument.createElement(XML_TAG_TABLES)
                
    'iterate through table collection,
    'for each table object we create one element and append it to the TABLES element
    Dim objTables As Collection, objTable As ViewTable
    Dim objFields As Collection, objField As ViewTableField
    Dim objXMLTable As IXMLDOMElement, objXMLFields As IXMLDOMElement, objXMLField As IXMLDOMElement
    
    'get reference to ViewTable collection
    Set objTables = View.GetViewTables
    
    For Each objTable In objTables
                    
        'create TABLE element
        Set objXMLTable = XMLDocument.createElement(XML_TAG_TABLE)
        
        objXMLTable.appendChild XMLElementWithContent(XMLDocument, "TableAlias", objTable.TableAlias)
        objXMLTable.appendChild XMLElementWithContent(XMLDocument, "IsWellSelector", objTable.IsWellSelector)
                                
        'unremark the following to persist field information to xml template
'        'create FIELDS element
'        Set objXMLFields = XMLDocument.createElement(XML_TAG_FIELDS)
'
'        'iterate throuh field collection
'        Set objFields = objTable.GetViewTableFields
'
'        For Each objField In objFields
'
'            Set objXMLField = XMLDocument.createElement(XML_TAG_FIELD)
'            objXMLField.appendChild XMLElementWithContent(XMLDocument, "SQLFieldName", objField.SQLFieldName)
'            objXMLField.appendChild XMLElementWithContent(XMLDocument, "Sequence", objField.Sequence)
'
'            'append field to fields
'            objXMLFields.appendChild objXMLField
'
'        Next objField
'
'        'append fields to table
'        objXMLTable.appendChild objXMLFields
        
        'append table to tables
        objXMLTables.appendChild objXMLTable
        
    Next objTable
    
    'return value
    Set XMLElementTables = objXMLTables
    
End Function

'Abstract   : Return XML element for ViewFilter collection
Private Function XMLElementFilters(ByRef XMLDocument As MSXML2.DOMDocument30, ByRef View As View) As IXMLDOMElement
    
    'create one element of xml
    Dim objXMLFilters As IXMLDOMElement
    Set objXMLFilters = XMLDocument.createElement(XML_TAG_FIELD_FILTERS)
    
    'get reference to filter collection
    Dim objFilters As Collection
    Set objFilters = View.GetFieldFilters
    
    If Not objFilters Is Nothing Then
    
        'iterate through collection of filter and construct xml
        Dim objFilter As ViewFilter
        Dim objXMLFilter As IXMLDOMElement
        
        For Each objFilter In objFilters
                
            Set objXMLFilter = XMLDocument.createElement(XML_TAG_FIELD_FILTER)
            With objXMLFilter
                .appendChild XMLElementWithContent(XMLDocument, "Operator", objFilter.Operator)
                .appendChild XMLElementWithContent(XMLDocument, "Value", objFilter.value)
                .appendChild XMLElementWithContent(XMLDocument, "TableAlias", objFilter.Filter.Table.TableAlias)
                .appendChild XMLElementWithContent(XMLDocument, "SQLFieldName", objFilter.Filter.SQLFieldName)
            End With
            
            'append filter to filters
            objXMLFilters.appendChild objXMLFilter
            
        Next objFilter
    
    End If
    
    'return value
    Set XMLElementFilters = objXMLFilters
    
End Function

'Abstract   : Return XML element for well filter collection
Private Function XMLElementWellFilters(ByRef XMLDocument As MSXML2.DOMDocument30, ByRef View As View) As IXMLDOMElement
    
    'create one element of xml
    Dim objXMLFilters As IXMLDOMElement
    Set objXMLFilters = XMLDocument.createElement(XML_TAG_WELL_FILTERS)
    
    'get reference to filter collection
    Dim objFilters() As String
    objFilters = View.GetWellFilters
    
    'iterate through collection of filter and construct xml
    Dim objFilter As Variant
    
    For Each objFilter In objFilters
                       
        objXMLFilters.appendChild XMLElementWithContent(XMLDocument, XML_TAG_WELL_FILTER, CStr(objFilter))
                
    Next objFilter
    
    'return value
    Set XMLElementWellFilters = objXMLFilters
    
End Function

'Abstract   : Return XML element for ViewSort collection
Private Function XMLElementSorts(ByRef XMLDocument As MSXML2.DOMDocument30, ByRef View As View) As IXMLDOMElement
    
    'create one element of xml
    Dim objXMLSorts As IXMLDOMElement
    Set objXMLSorts = XMLDocument.createElement(XML_TAG_SORTS)
    
    'get reference to filter collection
    Dim objSorts As Collection
    Set objSorts = View.GetSortFields
    
    If Not objSorts Is Nothing Then
    
        'iterate through collection of filter and construct xml
        Dim objSort As ViewSort, objField As ViewTableField
        Dim objXMLSort As IXMLDOMElement
        
        For Each objSort In objSorts
                
            Set objXMLSort = XMLDocument.createElement(XML_TAG_SORT)
            With objXMLSort
                .appendChild XMLElementWithContent(XMLDocument, "TableAlias", objSort.SortField.Table.TableAlias)
                .appendChild XMLElementWithContent(XMLDocument, "SQLFieldName", objSort.SortField.SQLFieldName)
                .appendChild XMLElementWithContent(XMLDocument, "IsAscending", objSort.IsAscending)
            End With
            
            'append filter to filters
            objXMLSorts.appendChild objXMLSort
            
        Next objSort
    End If
    
    'return value
    Set XMLElementSorts = objXMLSorts
    
End Function

'Abstract   : Return XML element for ViewField collection
Private Function XMLElementViewFields(ByRef XMLDocument As MSXML2.DOMDocument30, ByRef View As View) As IXMLDOMElement
    
    'create one element of xml
    Dim objXMLFields As IXMLDOMElement
    Set objXMLFields = XMLDocument.createElement(XML_TAG_VIEW_FIELDS)
    
    'get reference to filter collection
    Dim objFields As Collection
    Set objFields = View.GetViewFields
    
    If Not objFields Is Nothing Then
    
        'iterate through collection of filter and construct xml
        Dim objField As ViewField
        Dim objXMLField As IXMLDOMElement
        
        For Each objField In objFields
                
            'construct one ViewField XML element
            Set objXMLField = XMLDocument.createElement(XML_TAG_VIEW_FIELD)
            With objXMLField
                .appendChild XMLElementWithContent(XMLDocument, "TableAlias", objField.ViewTable.TableAlias)
                .appendChild XMLElementWithContent(XMLDocument, "SQLFieldName", objField.ViewTableField.SQLFieldName)
                .appendChild XMLElementWithContent(XMLDocument, "FieldAlias", objField.FieldAlias)
                .appendChild XMLElementWithContent(XMLDocument, "FormatString", objField.FormatString)
                .appendChild XMLElementWithContent(XMLDocument, "MaxLength", objField.MaxLength)
                .appendChild XMLElementWithContent(XMLDocument, "StartInNewLine", objField.StartInNewLine)
                .appendChild XMLElementWithContent(XMLDocument, "UnitName", objField.UnitName)
                'EAN, 15 Jan 2016
                .appendChild XMLElementWithContent(XMLDocument, "ShowUnit", objField.ShowUnit)
                .appendChild XMLElementWithContent(XMLDocument, "SuppressDuplicate", objField.SuppressDuplicate)
            End With
            
            'append field to fields
            objXMLFields.appendChild objXMLField
            
        Next objField
    
    End If
    
    'return value
    Set XMLElementViewFields = objXMLFields
    
End Function

'Abstract   : Return XML element for ViewTableLink collection
Private Function XMLElementViewTableLinks(ByRef XMLDocument As MSXML2.DOMDocument30, ByRef View As View) As IXMLDOMElement
    
    Dim objXMLLinks As IXMLDOMElement
    Set objXMLLinks = XMLDocument.createElement(XML_TAG_VIEW_TABLE_LINKS)
    
    Dim objLinks As Collection
    
    'Set objLinks = View.GetAdditionalViewTableLinks()
    Set objLinks = View.GetViewTableLinks()
    CreateXMLElementForLink XMLDocument, objXMLLinks, objLinks
    
    'return value
    Set XMLElementViewTableLinks = objXMLLinks
    
End Function

'Abstract   : Return XML element for graph option
Private Function XMLElementGraph(ByRef XMLDocument As MSXML2.DOMDocument30, ByRef View As View) As IXMLDOMElement
    
    Dim objXMLGraph As IXMLDOMElement
    Set objXMLGraph = XMLDocument.createElement(XML_TAG_GRAPH)
    
    Dim objAxesX As Collection, objField As ViewField, objXMLAxes As IXMLDOMElement
    Set objAxesX = View.GetAxesX()
    If Not objAxesX Is Nothing Then
        For Each objField In objAxesX
            objXMLGraph.appendChild XMLElementViewTableField(XMLDocument, objField.ViewTableField, XML_TAG_X_AXIS)
        Next objField
    End If
    If Not View.AxesY Is Nothing Then
        objXMLGraph.appendChild XMLElementViewTableField(XMLDocument, View.AxesY.ViewTableField, XML_TAG_Y_AXIS)
    End If
    If Not View.GraphGrouping Is Nothing Then
        objXMLGraph.appendChild XMLElementViewTableField(XMLDocument, View.GraphGrouping.ViewTableField, XML_TAG_GRAPH_GROUPING)
    End If
    If Not View.GraphControl Is Nothing Then
        objXMLGraph.appendChild XMLElementGraphAttributes(XMLDocument, View.GraphControl)
    End If
    
    'return value
    Set XMLElementGraph = objXMLGraph
    
End Function

'Abstract   : Create a node element of graph tag
Private Function XMLElementViewTableField(ByRef XMLDocument As MSXML2.DOMDocument30, ByRef ViewTableField As ViewTableField, ByVal XMLTag As String) As IXMLDOMElement
    
    Dim objXMLElement As IXMLDOMElement
    Set objXMLElement = XMLDocument.createElement(XMLTag)
    
    With objXMLElement
        .appendChild XMLElementWithContent(XMLDocument, "TableAlias", ViewTableField.Table.TableAlias)
        .appendChild XMLElementWithContent(XMLDocument, "SQLFieldName", ViewTableField.SQLFieldName)
    End With
    
    Set XMLElementViewTableField = objXMLElement
    
End Function

'Abstract   : Create a node element of graph attributes
Private Function XMLElementGraphAttributes(ByRef XMLDocument As MSXML2.DOMDocument30, ByRef GraphControl As PDSIGraph) As IXMLDOMElement
    
    Dim objXMLElement As IXMLDOMElement
    Set objXMLElement = XMLDocument.createElement(XML_TAG_GRAPH_ATTRIBUTES)
    
    'graph main attributes
    With objXMLElement
        .appendChild XMLElementWithContent(XMLDocument, "AllowConfiguration", CStr(GraphControl.AllowConfiguration))
        .appendChild XMLElementWithContent(XMLDocument, "AllowConfigurationSeries", CStr(GraphControl.AllowConfigurationSeries))
        .appendChild XMLElementWithContent(XMLDocument, "Appearance", CStr(GraphControl.Appearance))
        .appendChild XMLElementWithContent(XMLDocument, "BackColor", CStr(GraphControl.BackColor))
        .appendChild XMLElementWithContent(XMLDocument, "BorderStyle", CStr(GraphControl.BorderStyle))
        .appendChild XMLElementWithContent(XMLDocument, "ChartBackColor", CStr(GraphControl.ChartBackColor))
        .appendChild XMLElementWithContent(XMLDocument, "ChartBorderColor", CStr(GraphControl.ChartBorderColor))
        .appendChild XMLElementGraphLabel(XMLDocument, GraphControl.ChartLabel, "ChartLabel")
        .appendChild XMLElementWithContent(XMLDocument, "GraphBottom", CStr(GraphControl.GraphBottom))
        .appendChild XMLElementWithContent(XMLDocument, "GraphLeft", CStr(GraphControl.GraphLeft))
        .appendChild XMLElementGraphLegend(XMLDocument, GraphControl.GraphLegend, "GraphLegend")
        .appendChild XMLElementWithContent(XMLDocument, "GraphRight", CStr(GraphControl.GraphRight))
        .appendChild XMLElementGraphText(XMLDocument, GraphControl.GraphText, "GraphText")
        .appendChild XMLElementWithContent(XMLDocument, "GraphTop", CStr(GraphControl.GraphTop))
        .appendChild XMLElementWithContent(XMLDocument, "Height", CStr(GraphControl.Height))
        .appendChild XMLElementFont(XMLDocument, GraphControl.InterceptFont, "InterceptFont")
        .appendChild XMLElementWithContent(XMLDocument, "InterceptUnits", CStr(GraphControl.InterceptUnits))
        .appendChild XMLElementLineObjects(XMLDocument, GraphControl.LineObjects, "LineObjects", "LineObject")
        .appendChild XMLElementLines(XMLDocument, GraphControl.Lines, "Lines", "Line")
        .appendChild XMLElementWithContent(XMLDocument, "MultiScale", CStr(GraphControl.MultiScale))
        .appendChild XMLElementWithContent(XMLDocument, "NoRightMargin", CStr(GraphControl.NoRightMargin))
        .appendChild XMLElementSeries(XMLDocument, GraphControl.Series, "AllSeries", "Series")
        .appendChild XMLElementWithContent(XMLDocument, "ShowInterceptDepth", CStr(GraphControl.ShowInterceptDepth))
        .appendChild XMLElementWithContent(XMLDocument, "ShowInterceptPoint", CStr(GraphControl.ShowInterceptPoint))
        .appendChild XMLElementWithContent(XMLDocument, "Text_Author", CStr(GraphControl.Text_Author))
        .appendChild XMLElementWithContent(XMLDocument, "Text_Created", CStr(GraphControl.Text_Created))
        .appendChild XMLElementWithContent(XMLDocument, "Text_Modified", CStr(GraphControl.Text_Modified))
        .appendChild XMLElementWithContent(XMLDocument, "Text_Suite", CStr(GraphControl.Text_Suite))
        .appendChild XMLElementWithContent(XMLDocument, "Text_ViewTitle", CStr(GraphControl.Text_ViewTitle))
        .appendChild XMLElementWithContent(XMLDocument, "Text_WellPath", CStr(GraphControl.Text_WellPath))
        .appendChild XMLElementTextObjects(XMLDocument, GraphControl.TextObjects, "TextObjects", "TextObject")
        .appendChild XMLElementSeriesPoint(XMLDocument, GraphControl.TrackPoint, "TrackPoint")
        .appendChild XMLElementSeries(XMLDocument, GraphControl.TrackSeries, "TrackSeries", "Series")
        .appendChild XMLElementTrends(XMLDocument, GraphControl.Trends, "Trends", "Trend")
        .appendChild XMLElementWithContent(XMLDocument, "TrendLabelContents", CStr(GraphControl.TrendLabelContents))
        .appendChild XMLElementWithContent(XMLDocument, "TrendLabelUnits", CStr(GraphControl.TrendLabelUnits))
        .appendChild XMLElementGraphAxis(XMLDocument, GraphControl.XAxis, "XAxis")
        .appendChild XMLElementGraphLabel(XMLDocument, GraphControl.XAxisLabel, "XAxisLabel")
        .appendChild XMLElementGraphAxis(XMLDocument, GraphControl.YAxis, "YAxis")
        .appendChild XMLElementGraphLabel(XMLDocument, GraphControl.YAxisLabel, "YAxisLabel")
        .appendChild XMLElementGraphAxis(XMLDocument, GraphControl.ZoomXAxis, "ZoomXAxis")
        .appendChild XMLElementGraphAxis(XMLDocument, GraphControl.ZoomYAxis, "ZoomYAxis")
    End With
    
    Set XMLElementGraphAttributes = objXMLElement
    
End Function

Private Function XMLElementGraphLabel(ByRef XMLDocument As MSXML2.DOMDocument30, ByRef ChartLabel As CGraphLabel, ByVal XMLTag As String) As IXMLDOMElement
    
    Dim objXMLElement As IXMLDOMElement
    Set objXMLElement = XMLDocument.createElement(XMLTag)
    
    With objXMLElement
        .appendChild XMLElementWithContent(XMLDocument, "BackColor", CStr(ChartLabel.BackColor))
        .appendChild XMLElementWithContent(XMLDocument, "BorderColor", CStr(ChartLabel.BorderColor))
        .appendChild XMLElementWithContent(XMLDocument, "Caption", ChartLabel.Caption)
        .appendChild XMLElementFont(XMLDocument, ChartLabel.Font, "Font")
        .appendChild XMLElementWithContent(XMLDocument, "Height", CStr(ChartLabel.Height))
        .appendChild XMLElementWithContent(XMLDocument, "Leftx", CStr(ChartLabel.Leftx))
        .appendChild XMLElementWithContent(XMLDocument, "OffsetX", CStr(ChartLabel.OffsetX))
        .appendChild XMLElementWithContent(XMLDocument, "OffsetY", CStr(ChartLabel.OffsetY))
        .appendChild XMLElementWithContent(XMLDocument, "Top", CStr(ChartLabel.Top))
        .appendChild XMLElementWithContent(XMLDocument, "Visible", CStr(ChartLabel.Visible))
        .appendChild XMLElementWithContent(XMLDocument, "Wide", CStr(ChartLabel.Wide))
    End With
    
    'return value
    Set XMLElementGraphLabel = objXMLElement
    
End Function

Private Function XMLElementGraphLegend(ByRef XMLDocument As MSXML2.DOMDocument30, ByRef GraphLegend As CLegend, ByVal XMLTag As String) As IXMLDOMElement
    
    Dim objXMLElement As IXMLDOMElement
    Set objXMLElement = XMLDocument.createElement(XMLTag)
    
    With objXMLElement
        .appendChild XMLElementWithContent(XMLDocument, "BackColor", CStr(GraphLegend.BackColor))
        .appendChild XMLElementWithContent(XMLDocument, "BorderColor", CStr(GraphLegend.BorderColor))
        .appendChild XMLElementFont(XMLDocument, GraphLegend.Font, "Font")
        .appendChild XMLElementWithContent(XMLDocument, "HAlign", CStr(GraphLegend.HAlign))
        .appendChild XMLElementWithContent(XMLDocument, "Height", CStr(GraphLegend.Height))
        .appendChild XMLElementWithContent(XMLDocument, "OffsetX", CStr(GraphLegend.OffsetX))
        .appendChild XMLElementWithContent(XMLDocument, "OffsetY", CStr(GraphLegend.OffsetY))
        .appendChild XMLElementWithContent(XMLDocument, "VAlign", CStr(GraphLegend.VAlign))
        .appendChild XMLElementWithContent(XMLDocument, "Visible", CStr(GraphLegend.Visible))
        .appendChild XMLElementWithContent(XMLDocument, "Width", CStr(GraphLegend.Width))
        .appendChild XMLElementWithContent(XMLDocument, "X", CStr(GraphLegend.x))
        .appendChild XMLElementWithContent(XMLDocument, "Y", CStr(GraphLegend.y))
    End With
    
    'return value
    Set XMLElementGraphLegend = objXMLElement
    
End Function

Private Function XMLElementGraphText(ByRef XMLDocument As MSXML2.DOMDocument30, ByRef GraphText As CText, ByVal XMLTag As String) As IXMLDOMElement
    
    Dim objXMLElement As IXMLDOMElement
    Set objXMLElement = XMLDocument.createElement(XMLTag)
    
    With objXMLElement
        .appendChild XMLElementWithContent(XMLDocument, "BackColor", CStr(GraphText.BackColor))
        .appendChild XMLElementWithContent(XMLDocument, "BorderColor", CStr(GraphText.BorderColor))
        .appendChild XMLElementWithContent(XMLDocument, "HAlign", CStr(GraphText.HAlign))
        .appendChild XMLElementWithContent(XMLDocument, "Height", CStr(GraphText.Height))
        .appendChild XMLElementWithContent(XMLDocument, "OffsetX", CStr(GraphText.OffsetX))
        .appendChild XMLElementWithContent(XMLDocument, "OffsetY", CStr(GraphText.OffsetY))
        .appendChild XMLElementWithContent(XMLDocument, "SubTitle", CStr(GraphText.SubTitle))
        .appendChild XMLElementFont(XMLDocument, GraphText.SubTitleFont, "SubTitleFont")
        .appendChild XMLElementWithContent(XMLDocument, "SubTitleMask", CStr(GraphText.SubTitleMask))
        .appendChild XMLElementWithContent(XMLDocument, "Text", CStr(GraphText.Text))
        .appendChild XMLElementFont(XMLDocument, GraphText.TextFont, "TextFont")
        .appendChild XMLElementWithContent(XMLDocument, "TextMask", CStr(GraphText.TextMask))
        .appendChild XMLElementWithContent(XMLDocument, "Title", CStr(GraphText.Title))
        .appendChild XMLElementFont(XMLDocument, GraphText.TitleFont, "TitleFont")
        .appendChild XMLElementWithContent(XMLDocument, "TitleMask", CStr(GraphText.TitleMask))
        .appendChild XMLElementWithContent(XMLDocument, "VAlign", CStr(GraphText.VAlign))
        .appendChild XMLElementWithContent(XMLDocument, "Visible", CStr(GraphText.Visible))
        .appendChild XMLElementWithContent(XMLDocument, "Width", CStr(GraphText.Width))
        .appendChild XMLElementWithContent(XMLDocument, "X", CStr(GraphText.x))
        .appendChild XMLElementWithContent(XMLDocument, "Y", CStr(GraphText.y))
    End With
    
    'return value
    Set XMLElementGraphText = objXMLElement
    
End Function

Private Function XMLElementLineObjects(ByRef XMLDocument As MSXML2.DOMDocument30, ByRef LineObjects As CLineObjCol, ByVal XMLTag As String, ByVal XMLTagChild As String) As IXMLDOMElement
    
    Dim objXMLElement As IXMLDOMElement
    Set objXMLElement = XMLDocument.createElement(XMLTag)
    
    Dim obj As CLineObj, objNode As IXMLDOMElement
    For Each obj In LineObjects
        Set objNode = XMLDocument.createElement(XMLTagChild)
        objNode.setAttribute "Key", obj.key
        With objNode
            .appendChild XMLElementWithContent(XMLDocument, "CaptionBackColor", CStr(obj.CaptionBackColor))
            .appendChild XMLElementWithContent(XMLDocument, "CaptionBorder", CStr(obj.CaptionBorder))
            .appendChild XMLElementWithContent(XMLDocument, "CaptionBorderColor", CStr(obj.CaptionBorderColor))
            .appendChild XMLElementWithContent(XMLDocument, "CaptionHeight", CStr(obj.CaptionHeight))
            .appendChild XMLElementWithContent(XMLDocument, "CaptionHzAlign", CStr(obj.CaptionHzAlign))
            .appendChild XMLElementWithContent(XMLDocument, "CaptionOffsetX", CStr(obj.CaptionOffsetX))
            .appendChild XMLElementWithContent(XMLDocument, "CaptionOffsetY", CStr(obj.CaptionOffsetY))
            .appendChild XMLElementWithContent(XMLDocument, "CaptionTransparent", CStr(obj.CaptionTransparent))
            .appendChild XMLElementWithContent(XMLDocument, "CaptionVertAlign", CStr(obj.CaptionVertAlign))
            .appendChild XMLElementWithContent(XMLDocument, "CaptionWidth", CStr(obj.CaptionWidth))
            .appendChild XMLElementWithContent(XMLDocument, "CaptionX", obj.CaptionX)
            .appendChild XMLElementWithContent(XMLDocument, "CaptionY", obj.CaptionY)
            .appendChild XMLElementWithContent(XMLDocument, "Color", CStr(obj.Color))
            .appendChild XMLElementWithContent(XMLDocument, "Deleted", CStr(obj.Deleted))
            .appendChild XMLElementWithContent(XMLDocument, "Enabled", CStr(obj.Enabled))
            .appendChild XMLElementFont(XMLDocument, obj.Font, "Font")
            .appendChild XMLElementWithContent(XMLDocument, "Key", CStr(obj.key))
            .appendChild XMLElementWithContent(XMLDocument, "Label", CStr(obj.Label))
            .appendChild XMLElementWithContent(XMLDocument, "LineStyle", CStr(obj.LineStyle))
            .appendChild XMLElementWithContent(XMLDocument, "LineType", CStr(obj.LineType))
            .appendChild XMLElementWithContent(XMLDocument, "Moved", CStr(obj.Moved))
            .appendChild XMLElementSeriesPoint(XMLDocument, obj.PointA, "PointA")
            .appendChild XMLElementSeriesPoint(XMLDocument, obj.PointB, "PointB")
            .appendChild XMLElementWithContent(XMLDocument, "ShowLabel", CStr(obj.ShowLabel))
            .appendChild XMLElementWithContent(XMLDocument, "Size", CStr(obj.Size))
            .appendChild XMLElementWithContent(XMLDocument, "TagLineColor", CStr(obj.TagLineColor))
            .appendChild XMLElementWithContent(XMLDocument, "TagLineStyle", CStr(obj.TagLineStyle))
            .appendChild XMLElementWithContent(XMLDocument, "Visible", CStr(obj.Visible))
        End With
        objXMLElement.appendChild objNode
    Next obj
        
    Set XMLElementLineObjects = objXMLElement
    
End Function

Private Function XMLElementLines(ByRef XMLDocument As MSXML2.DOMDocument30, ByRef Lines As CLineCol, ByVal XMLTag As String, ByVal XMLTagChild As String) As IXMLDOMElement
    
    Dim objXMLElement As IXMLDOMElement
    Set objXMLElement = XMLDocument.createElement(XMLTag)
    
    Dim obj As CLine, objNode As IXMLDOMElement
    For Each obj In Lines
        Set objNode = XMLDocument.createElement(XMLTagChild)
        With objNode
            .appendChild XMLElementWithContent(XMLDocument, "Caption", obj.Caption)
            .appendChild XMLElementWithContent(XMLDocument, "Color", CStr(obj.Color))
            .appendChild XMLElementFont(XMLDocument, obj.Font, "Font")
            .appendChild XMLElementWithContent(XMLDocument, "Height", CStr(obj.Height))
            .appendChild XMLElementWithContent(XMLDocument, "Label", obj.Label)
            .appendChild XMLElementWithContent(XMLDocument, "LabelHorizontalPos", CStr(obj.LabelHorizontalPos))
            .appendChild XMLElementWithContent(XMLDocument, "LabelVerticalPos", CStr(obj.LabelVerticalPos))
            .appendChild XMLElementWithContent(XMLDocument, "LineStyle", CStr(obj.LineStyle))
            .appendChild XMLElementSeriesPoint(XMLDocument, obj.PtA, "PtA")
            .appendChild XMLElementSeriesPoint(XMLDocument, obj.PtB, "PtB")
            .appendChild XMLElementWithContent(XMLDocument, "Size", CStr(obj.Size))
            .appendChild XMLElementWithContent(XMLDocument, "TagLineColor", CStr(obj.TagLineColor))
            .appendChild XMLElementWithContent(XMLDocument, "TagLineSize", CStr(obj.TagLineSize))
            .appendChild XMLElementWithContent(XMLDocument, "TagLineStyle", CStr(obj.TagLineStyle))
            .appendChild XMLElementWithContent(XMLDocument, "TagLineVisible", CStr(obj.TagLineVisible))
            .appendChild XMLElementWithContent(XMLDocument, "X", CStr(obj.x))
            .appendChild XMLElementWithContent(XMLDocument, "Y", CStr(obj.y))
        End With
        objXMLElement.appendChild objNode
    Next obj
        
    Set XMLElementLines = objXMLElement
    
End Function

Private Function XMLElementSeries(ByRef XMLDocument As MSXML2.DOMDocument30, ByRef Series As CSeriesCol, ByVal XMLTag As String, ByVal XMLTagChild As String) As IXMLDOMElement
    
    Dim objXMLElement As IXMLDOMElement
    Set objXMLElement = XMLDocument.createElement(XMLTag)
    
    Dim obj As CSeries, objNode As IXMLDOMElement
    If Not Series Is Nothing Then
    For Each obj In Series
        Set objNode = XMLDocument.createElement(XMLTagChild)
        objNode.setAttribute "Key", obj.key
        With objNode
            .appendChild XMLElementWithContent(XMLDocument, "AllowLineStyle", CStr(obj.AllowLineStyle))
            .appendChild XMLElementWithContent(XMLDocument, "CanShift", CStr(obj.CanShift))
            .appendChild XMLElementWithContent(XMLDocument, "Created", CStr(obj.Created))
            .appendChild XMLElementWithContent(XMLDocument, "DataLabelContents", CStr(obj.DataLabelContents))
            .appendChild XMLElementFont(XMLDocument, obj.DataLabelFont, "DataLabelFont")
            .appendChild XMLElementWithContent(XMLDocument, "DataLabelHorizontalPos", CStr(obj.DataLabelHorizontalPos))
            .appendChild XMLElementWithContent(XMLDocument, "DataLabelVerticalPos", CStr(obj.DataLabelVerticalPos))
            .appendChild XMLElementWithContent(XMLDocument, "Deleted", CStr(obj.Deleted))
            .appendChild XMLElementWithContent(XMLDocument, "Key", CStr(obj.key))
            .appendChild XMLElementWithContent(XMLDocument, "LineColor", CStr(obj.LineColor))
            .appendChild XMLElementWithContent(XMLDocument, "LineSize", CStr(obj.LineSize))
            .appendChild XMLElementWithContent(XMLDocument, "LineStyle", CStr(obj.LineStyle))
            .appendChild XMLElementWithContent(XMLDocument, "Locked", CStr(obj.Locked))
            .appendChild XMLElementWithContent(XMLDocument, "MarkerBorder", CStr(obj.MarkerBorder))
            .appendChild XMLElementWithContent(XMLDocument, "MarkerBorderColor", CStr(obj.MarkerBorderColor))
            .appendChild XMLElementWithContent(XMLDocument, "ScaleMaxX", CStr(obj.ScaleMaxX))
            .appendChild XMLElementWithContent(XMLDocument, "ScaleMinX", CStr(obj.ScaleMinX))
            .appendChild XMLElementWithContent(XMLDocument, "ScaleXReverse", CStr(obj.ScaleXReverse))
            .appendChild XMLElementWithContent(XMLDocument, "SeriesLabel", CStr(obj.SeriesLabel))
            .appendChild XMLElementWithContent(XMLDocument, "SeriesShape", CStr(obj.SeriesShape))
            .appendChild XMLElementWithContent(XMLDocument, "SeriesShapeColor", CStr(obj.SeriesShapeColor))
            .appendChild XMLElementWithContent(XMLDocument, "SeriesShapeSize", CStr(obj.SeriesShapeSize))
            .appendChild XMLElementWithContent(XMLDocument, "ShiftDepth", CStr(obj.ShiftDepth))
            .appendChild XMLElementWithContent(XMLDocument, "ShiftPressure", CStr(obj.ShiftPressure))
            .appendChild XMLElementWithContent(XMLDocument, "ShowDataLabel", CStr(obj.ShowDataLabel))
            .appendChild XMLElementWithContent(XMLDocument, "ShowInLegend", CStr(obj.ShowInLegend))
            .appendChild XMLElementWithContent(XMLDocument, "ShowLine", CStr(obj.ShowLine))
            .appendChild XMLElementWithContent(XMLDocument, "ShowMarkers", CStr(obj.ShowMarkers))
            .appendChild XMLElementWithContent(XMLDocument, "ShowTrendline", CStr(obj.ShowTrendline))
            .appendChild XMLElementWithContent(XMLDocument, "SpecialSeries", CStr(obj.SpecialSeries))
            .appendChild XMLElementWithContent(XMLDocument, "TipOrderXY", CStr(obj.TipOrderXY))
            .appendChild XMLElementSeriesPoint(XMLDocument, obj.TrendA, "TrendA")
            .appendChild XMLElementSeriesPoint(XMLDocument, obj.TrendB, "TrendB")
            .appendChild XMLElementWithContent(XMLDocument, "TrendForecastBackward", CStr(obj.TrendForecastBackward))
            .appendChild XMLElementWithContent(XMLDocument, "TrendForecastForward", CStr(obj.TrendForecastForward))
            .appendChild XMLElementWithContent(XMLDocument, "TrendlineColor", CStr(obj.TrendlineColor))
            .appendChild XMLElementWithContent(XMLDocument, "TrendlineLabel", CStr(obj.TrendlineLabel))
            .appendChild XMLElementWithContent(XMLDocument, "TrendlineSize", CStr(obj.TrendlineSize))
            .appendChild XMLElementWithContent(XMLDocument, "TrendLineStyle", CStr(obj.TrendLineStyle))
            .appendChild XMLElementSeriesPoints(XMLDocument, obj.TrendPoints, "TrendPoints", "TrendPoint")
            .appendChild XMLElementWithContent(XMLDocument, "Visible", CStr(obj.Visible))
            .appendChild XMLElementWithContent(XMLDocument, "XDecimals", CStr(obj.XDecimals))
            .appendChild XMLElementWithContent(XMLDocument, "XFormat", CStr(obj.XFormat))
            .appendChild XMLElementWithContent(XMLDocument, "XLabel", CStr(obj.XLabel))
            .appendChild XMLElementWithContent(XMLDocument, "XUOM", CStr(obj.XUOM))
            .appendChild XMLElementWithContent(XMLDocument, "YDecimals", CStr(obj.YDecimals))
            .appendChild XMLElementWithContent(XMLDocument, "YFormat", CStr(obj.YFormat))
            .appendChild XMLElementWithContent(XMLDocument, "YLabel", CStr(obj.YLabel))
            .appendChild XMLElementWithContent(XMLDocument, "YUOM", CStr(obj.YUOM))
        End With
        objXMLElement.appendChild objNode
    Next obj
    End If
    
    Set XMLElementSeries = objXMLElement
        
End Function

Private Function XMLElementTrends(ByRef XMLDocument As MSXML2.DOMDocument30, ByRef Trends As CTrendCol, ByVal XMLTag As String, ByVal XMLTagChild As String) As IXMLDOMElement
    
    Dim objXMLElement As IXMLDOMElement
    Set objXMLElement = XMLDocument.createElement(XMLTag)
    
    Dim obj As CTrend, objNode As IXMLDOMElement
    If Not Trends Is Nothing Then
        For Each obj In Trends
            Set objNode = XMLDocument.createElement(XMLTagChild)
            With objNode
                .setAttribute "Key", obj.key
                .appendChild XMLElementWithContent(XMLDocument, "Caption", obj.Caption)
                .appendChild XMLElementWithContent(XMLDocument, "CaptionBackColor", CStr(obj.CaptionBackColor))
                .appendChild XMLElementWithContent(XMLDocument, "CaptionBorder", CStr(obj.CaptionBorder))
                .appendChild XMLElementWithContent(XMLDocument, "CaptionBorderColor", CStr(obj.CaptionBorderColor))
                .appendChild XMLElementWithContent(XMLDocument, "CaptionHeight", CStr(obj.CaptionHeight))
                .appendChild XMLElementWithContent(XMLDocument, "CaptionOffsetX", CStr(obj.CaptionOffsetX))
                .appendChild XMLElementWithContent(XMLDocument, "CaptionOffsetY", CStr(obj.CaptionOffsetY))
                .appendChild XMLElementWithContent(XMLDocument, "CaptionTransparent", CStr(obj.CaptionTransparent))
                .appendChild XMLElementWithContent(XMLDocument, "CaptionWidth", CStr(obj.CaptionWidth))
                .appendChild XMLElementWithContent(XMLDocument, "CaptionX", CStr(obj.CaptionX))
                .appendChild XMLElementWithContent(XMLDocument, "CaptionY", CStr(obj.CaptionY))
                .appendChild XMLElementWithContent(XMLDocument, "Color", CStr(obj.Color))
                .appendChild XMLElementWithContent(XMLDocument, "Deleted", CStr(obj.Deleted))
                .appendChild XMLElementWithContent(XMLDocument, "Enabled", CStr(obj.Enabled))
                .appendChild XMLElementFont(XMLDocument, obj.Font, "Font")
                .appendChild XMLElementWithContent(XMLDocument, "ForecastBackward", CStr(obj.ForecastBackward))
                .appendChild XMLElementWithContent(XMLDocument, "ForecastForward", CStr(obj.ForecastForward))
                .appendChild XMLElementWithContent(XMLDocument, "Gradient", CStr(obj.Gradient))
                .appendChild XMLElementWithContent(XMLDocument, "KeepWithData", CStr(obj.KeepWithData))
                .appendChild XMLElementWithContent(XMLDocument, "LinearRegressionLine", CStr(obj.LinearRegressionLine))
                .appendChild XMLElementWithContent(XMLDocument, "LineStyle", CStr(obj.LineStyle))
                .appendChild XMLElementWithContent(XMLDocument, "Moved", CStr(obj.Moved))
                .appendChild XMLElementWithContent(XMLDocument, "NeedsRecalc", CStr(obj.NeedsRecalc))
                .appendChild XMLElementSeriesPoint(XMLDocument, obj.PointA, "PointA")
                .appendChild XMLElementSeriesPoint(XMLDocument, obj.PointB, "PointB")
                .appendChild XMLElementSeriesPoints(XMLDocument, obj.Points, "Points", "Point")
                .appendChild XMLElementWithContent(XMLDocument, "RegressionType", CStr(obj.RegressionType))
                .appendChild XMLElementWithContent(XMLDocument, "Rsquared", CStr(obj.Rsquared))
                .appendChild XMLElementWithContent(XMLDocument, "ShowEquation", CStr(obj.ShowEquation))
                .appendChild XMLElementWithContent(XMLDocument, "ShowGradient", CStr(obj.ShowGradient))
                .appendChild XMLElementWithContent(XMLDocument, "ShowInLegend", CStr(obj.ShowInLegend))
                .appendChild XMLElementWithContent(XMLDocument, "ShowLabel", CStr(obj.ShowLabel))
                .appendChild XMLElementWithContent(XMLDocument, "ShowRSquared", CStr(obj.ShowRSquared))
                .appendChild XMLElementWithContent(XMLDocument, "Size", CStr(obj.Size))
                .appendChild XMLElementWithContent(XMLDocument, "Slope", CStr(obj.Slope))
                .appendChild XMLElementWithContent(XMLDocument, "TagLineColor", CStr(obj.TagLineColor))
                .appendChild XMLElementWithContent(XMLDocument, "TagLineStyle", CStr(obj.TagLineStyle))
                .appendChild XMLElementWithContent(XMLDocument, "TrendLabel", CStr(obj.TrendLabel))
                .appendChild XMLElementWithContent(XMLDocument, "Visible", CStr(obj.Visible))
                .appendChild XMLElementWithContent(XMLDocument, "YSection", CStr(obj.YSection))
            End With
            objXMLElement.appendChild objNode
        Next obj
    End If
    
    Set XMLElementTrends = objXMLElement
        
End Function

Private Function XMLElementSeriesPoints(ByRef XMLDocument As MSXML2.DOMDocument30, ByRef SeriesPoints As CSeriesPoints, ByVal XMLTag As String, ByVal XMLTagChild) As IXMLDOMElement
    
    Dim objXMLElement As IXMLDOMElement
    Set objXMLElement = XMLDocument.createElement(XMLTag)
    
    Dim obj As CSeriesPoint
    For Each obj In SeriesPoints
        With objXMLElement
            .appendChild XMLElementSeriesPoint(XMLDocument, obj, XMLTagChild)
        End With
    Next obj
    
    Set XMLElementSeriesPoints = objXMLElement
    
End Function

Private Function XMLElementSeriesPoint(ByRef XMLDocument As MSXML2.DOMDocument30, ByRef SeriesPoint As CSeriesPoint, ByVal XMLTag As String) As IXMLDOMElement

    Dim objXMLElement As IXMLDOMElement
    Set objXMLElement = XMLDocument.createElement(XMLTag)
    If Not SeriesPoint Is Nothing Then
    With objXMLElement
        .setAttribute "Key", CStr(SeriesPoint.key)
        .appendChild XMLElementWithContent(XMLDocument, "Deleted", CStr(SeriesPoint.Deleted))
        .appendChild XMLElementWithContent(XMLDocument, "IsNew", CStr(SeriesPoint.IsNew))
        .appendChild XMLElementWithContent(XMLDocument, "Key", CStr(SeriesPoint.key))
        .appendChild XMLElementWithContent(XMLDocument, "RecID", CStr(SeriesPoint.RecID))
        .appendChild XMLElementWithContent(XMLDocument, "X", CStr(SeriesPoint.x))
        .appendChild XMLElementWithContent(XMLDocument, "Y", CStr(SeriesPoint.y))
        '.appendChild XMLElementWithContent(XMLDocument, "Key", CStr(SeriesPoint.Key))
    End With
    End If
    Set XMLElementSeriesPoint = objXMLElement
    
End Function

Private Function XMLElementTextObjects(ByRef XMLDocument As MSXML2.DOMDocument30, ByRef TextObjects As CTextObjCol, ByVal XMLTag As String, ByVal XMLTagChild As String) As IXMLDOMElement
    
    Dim objXMLElement As IXMLDOMElement
    Set objXMLElement = XMLDocument.createElement(XMLTag)
    
    Dim obj As CTextObj
    For Each obj In TextObjects
        objXMLElement.appendChild XMLElementTextObject(XMLDocument, obj, XMLTagChild)
    Next obj
    
    Set XMLElementTextObjects = objXMLElement
    
End Function

Private Function XMLElementTextObject(ByRef XMLDocument As MSXML2.DOMDocument30, ByRef TextObject As CTextObj, ByVal XMLTag As String) As IXMLDOMElement
    
    Dim objXMLElement As IXMLDOMElement
    Set objXMLElement = XMLDocument.createElement(XMLTag)
    
    With objXMLElement
        .setAttribute "Key", TextObject.key
        .appendChild XMLElementWithContent(XMLDocument, "BackColor", CStr(TextObject.BackColor))
        .appendChild XMLElementWithContent(XMLDocument, "Border", CStr(TextObject.Border))
        .appendChild XMLElementWithContent(XMLDocument, "BorderColor", CStr(TextObject.BorderColor))
        .appendChild XMLElementWithContent(XMLDocument, "Caption", TextObject.Caption)
        .appendChild XMLElementWithContent(XMLDocument, "Deleted", CStr(TextObject.Deleted))
        .appendChild XMLElementFont(XMLDocument, TextObject.Font, "Font")
        .appendChild XMLElementWithContent(XMLDocument, "Height", CStr(TextObject.Height))
        .appendChild XMLElementWithContent(XMLDocument, "IsNew", CStr(TextObject.IsNew))
        .appendChild XMLElementWithContent(XMLDocument, "Key", CStr(TextObject.key))
        .appendChild XMLElementWithContent(XMLDocument, "Leftx", CStr(TextObject.Leftx))
        .appendChild XMLElementWithContent(XMLDocument, "OffsetX", CStr(TextObject.OffsetX))
        .appendChild XMLElementWithContent(XMLDocument, "OffsetY", CStr(TextObject.OffsetY))
        .appendChild XMLElementWithContent(XMLDocument, "Top", CStr(TextObject.Top))
        .appendChild XMLElementWithContent(XMLDocument, "Transparent", CStr(TextObject.Transparent))
        .appendChild XMLElementWithContent(XMLDocument, "Visible", CStr(TextObject.Visible))
        .appendChild XMLElementWithContent(XMLDocument, "Wide", CStr(TextObject.Wide))
        .appendChild XMLElementWithContent(XMLDocument, "X", CStr(TextObject.x))
        .appendChild XMLElementWithContent(XMLDocument, "Y", CStr(TextObject.y))
    End With
    
    Set XMLElementTextObject = objXMLElement
    
End Function

Private Function XMLElementGraphAxis(ByRef XMLDocument As MSXML2.DOMDocument30, ByRef GraphAxis As CGraphAxis, ByVal XMLTag As String) As IXMLDOMElement
    
    Dim objXMLElement As IXMLDOMElement
    Set objXMLElement = XMLDocument.createElement(XMLTag)
    
    With objXMLElement
        .appendChild XMLElementWithContent(XMLDocument, "AxisColor", CStr(GraphAxis.AxisColor))
        .appendChild XMLElementWithContent(XMLDocument, "AxisLineStyle", CStr(GraphAxis.AxisLineStyle))
        .appendChild XMLElementWithContent(XMLDocument, "AxisTickMark", CStr(GraphAxis.AxisTickMark))
        .appendChild XMLElementWithContent(XMLDocument, "Decimals", CStr(GraphAxis.Decimals))
        .appendChild XMLElementFont(XMLDocument, GraphAxis.Font, "Font")
        .appendChild XMLElementWithContent(XMLDocument, "LogScale", CStr(GraphAxis.LogScale))
        .appendChild XMLElementWithContent(XMLDocument, "Max", CStr(GraphAxis.Max))
        .appendChild XMLElementWithContent(XMLDocument, "Min", CStr(GraphAxis.Min))
        .appendChild XMLElementWithContent(XMLDocument, "MinorAxisColor", CStr(GraphAxis.MinorAxisColor))
        .appendChild XMLElementWithContent(XMLDocument, "MinorAxisLineStyle", CStr(GraphAxis.MinorAxisLineStyle))
        .appendChild XMLElementWithContent(XMLDocument, "MinorAxisTickMark", CStr(GraphAxis.MinorAxisTickMark))
        .appendChild XMLElementWithContent(XMLDocument, "MinorUnit", CStr(GraphAxis.MinorUnit))
        .appendChild XMLElementWithContent(XMLDocument, "Reverse", CStr(GraphAxis.Reverse))
        .appendChild XMLElementWithContent(XMLDocument, "ShowGridlines", CStr(GraphAxis.ShowGridlines))
        .appendChild XMLElementWithContent(XMLDocument, "ShowMinorGridlines", CStr(GraphAxis.ShowMinorGridlines))
        .appendChild XMLElementWithContent(XMLDocument, "ShowScale", CStr(GraphAxis.ShowScale))
        .appendChild XMLElementWithContent(XMLDocument, "Unit", CStr(GraphAxis.Unit))
    End With
    
    Set XMLElementGraphAxis = objXMLElement
    
End Function

Private Function XMLElementFont(ByRef XMLDocument As MSXML2.DOMDocument30, ByRef Font As CFont, ByVal XMLTag As String) As IXMLDOMElement
    
    Dim objXMLElement As IXMLDOMElement
    Set objXMLElement = XMLDocument.createElement(XMLTag)
    
    With objXMLElement
        .appendChild XMLElementWithContent(XMLDocument, "Bold", CStr(Font.Bold))
        .appendChild XMLElementWithContent(XMLDocument, "Color", CStr(Font.Color))
        .appendChild XMLElementWithContent(XMLDocument, "FontName", Font.FontName)
        .appendChild XMLElementWithContent(XMLDocument, "Italic", CStr(Font.Italic))
        .appendChild XMLElementWithContent(XMLDocument, "Size", CStr(Font.Size))
        .appendChild XMLElementWithContent(XMLDocument, "Strikethru", CStr(Font.Strikethru))
        .appendChild XMLElementWithContent(XMLDocument, "Underline", CStr(Font.Underline))
    End With
    
    'return value
    Set XMLElementFont = objXMLElement
    
End Function

'Abstract   : Return XML element for SQL
Private Function XMLElementSQL(ByRef XMLDocument As MSXML2.DOMDocument30, ByRef View As View) As IXMLDOMElement
    
    Dim objXMLSQL As IXMLDOMElement
    Set objXMLSQL = XMLDocument.createElement(XML_TAG_SQL)
    
    With objXMLSQL
        .appendChild XMLElementWithContent(XMLDocument, "Select", View.SQL.Select)
        .appendChild XMLElementWithContent(XMLDocument, "From", View.SQL.From)
        .appendChild XMLElementWithContent(XMLDocument, "Where", View.SQL.Where)
        .appendChild XMLElementWithContent(XMLDocument, "Order", View.SQL.Order)
    End With
    
    'return value
    Set XMLElementSQL = objXMLSQL
    
End Function

Private Sub CreateXMLElementForLink(ByRef XMLDocument As MSXML2.DOMDocument30, ByRef LinksElement As IXMLDOMElement, ByRef Links As Collection)
    
    If Links Is Nothing Then
        Exit Sub
    End If
    
    'iterate through collection of filter and construct xml
    Dim objLink As ViewTableLink
    Dim objXMLLink As IXMLDOMElement
            
    For Each objLink In Links
            
        'construct one ViewField XML element
        Set objXMLLink = XMLDocument.createElement(XML_TAG_VIEW_TABLE_LINK)
        With objXMLLink
            .appendChild XMLElementWithContent(XMLDocument, "PrimaryTable", objLink.PrimaryTable.TableAlias)
            .appendChild XMLElementWithContent(XMLDocument, "PrimaryField", objLink.PrimaryField)
            .appendChild XMLElementWithContent(XMLDocument, "PrimaryOuter", objLink.PrimaryOuter)
            .appendChild XMLElementWithContent(XMLDocument, "ForeignTable", objLink.ForeignTable.TableAlias)
            .appendChild XMLElementWithContent(XMLDocument, "ForeignField", objLink.ForeignField)
            .appendChild XMLElementWithContent(XMLDocument, "ForeignOuter", objLink.ForeignOuter)
        End With
        
        'append field to fields
        LinksElement.appendChild objXMLLink
        
    Next objLink
    
End Sub

'Abstract   : Return an XML element with value (something like <TAG>Value</TAG>)
Private Function XMLElementWithContent(ByRef XMLDocument As MSXML2.DOMDocument30, ByVal Tag As String, ByVal Content As String) As IXMLDOMElement
    
    'create xml element
    Dim objElement As IXMLDOMElement
    Set objElement = XMLDocument.createElement(Tag)
        
    'set text
    objElement.Text = HTMLHelper.SafeString(Content)
    
    'return value
    Set XMLElementWithContent = objElement
    
End Function

Private Function GetXMLFile(ByVal TemplateID As String) As String
    
    Const ERROR_SOURCE As String = "TemplateManager.GetXMLFile"
    
    Dim strSQL As String
    strSQL = "Select XML_FILE from QUERY_TEMPLATES Where QRY_TEMPLATEID = '" & TemplateID & "'"
    
    Dim adr As ADODB.Recordset
    Set adr = New ADODB.Recordset
    
    adr.Open strSQL, SQLConnectionQuery, adOpenStatic, adLockReadOnly
    
    If adr.EOF Then
        Err.Raise vbObjectError + ERROR_BASE + 800, ERROR_SOURCE, "Template is not exist or has been deleted by other user."
    End If
    
    GetXMLFile = adr(0)
    
    adr.Close
    Set adr = Nothing
    
End Function

Private Function GetTemplateID(ByVal GroupID As String, ByVal TemplateName As String) As String
    
    Const ERROR_SOURCE As String = "TemplateManager.GetTemplateID"
    
    Dim strSQL As String
    strSQL = "Select QRY_TEMPLATEID From QUERY_TEMPLATES " & _
            "Where QRY_GROUPID = '" & GroupID & "' " & _
            "And CUSTOM_NAME = '" & Replace(TemplateName, "'", "''") & "'"
    
    Dim adr As ADODB.Recordset
    Set adr = New ADODB.Recordset
    adr.Open strSQL, SQLConnectionQuery, adOpenForwardOnly, adLockReadOnly
    
    If Not adr.EOF Then
        GetTemplateID = adr(0)
    End If
    
    adr.Close
    Set adr = Nothing
                
End Function

Private Function GetTemplateGroupID(ByVal ParentGroupID As String, ByVal GroupName As String) As String
    
    Const ERROR_SOURCE As String = "TemplateManager.GetTemplateGroupID"
    
    Dim strSQL As String
    If ParentGroupID = "" Then
        strSQL = "Select QRY_GROUPID From QUERY_GROUPS Where PARENT_GROUPID Is Null And GROUP_NAME = '" & Replace(GroupName, "'", "''") & "'"
    Else
    strSQL = "Select QRY_GROUPID From QUERY_GROUPS " & _
            "Where PARENT_GROUPID = '" & ParentGroupID & "' " & _
            "And GROUP_NAME = '" & Replace(GroupName, "'", "''") & "'"
    End If
    Dim adr As ADODB.Recordset
    Set adr = New ADODB.Recordset
    adr.Open strSQL, SQLConnectionQuery, adOpenForwardOnly, adLockReadOnly
    
    If Not adr.EOF Then
        GetTemplateGroupID = adr(0)
    End If
    
    adr.Close
    Set adr = Nothing
                
End Function

Private Sub ValidateTemplateName(ByVal TemplateName As String)
    
    Const ERROR_SOURCE As String = "TemplateManager.ValidateTemplateName"
    
    If InStr(TemplateName, "\") > 0 _
        Or InStr(TemplateName, "/") > 0 _
        Or InStr(TemplateName, ":") > 0 _
        Or InStr(TemplateName, "*") > 0 _
        Or InStr(TemplateName, "?") > 0 _
        Or InStr(TemplateName, """") > 0 _
        Or InStr(TemplateName, "<") > 0 _
        Or InStr(TemplateName, ">") > 0 _
        Or InStr(TemplateName, "|") > 0 Then
        
        Err.Raise vbObjectError + ERROR_BASE + 1800, ERROR_SOURCE, "A template name cannot contain any of the following characters:" & vbCrLf & "\/:*?""<>|"
    End If
        
End Sub
