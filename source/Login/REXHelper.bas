Attribute VB_Name = "REXHelper"
Option Explicit

Private Const SQL_CHANGE_TEMPLATE_GROUP_PARENT  As String = "Update QUERY_GROUPS Set GROUP_NAME = ?, PARENT_GROUPID = ?, USER_ID = ? Where QRY_GROUPID = ?"
Private Const SQL_CHANGE_TEMPLATE_PARENT As String = "Update QUERY_TEMPLATES Set QRY_GROUPID = ?, CUSTOM_NAME = ?, CREATED_BY = ?, MODIFIED_BY = ? Where QRY_TEMPLATEID = ?"
Private Const SQL_SELECT_TEMPLATE_GROUP_BY_SIMILAR_NAME As String = "Select GROUP_NAME From QUERY_GROUPS Where PARENT_GROUPID = ? And GROUP_NAME Like ?"
Private Const SQL_SELECT_TEMPLATE_BY_SIMILAR_NAME As String = "Select CUSTOM_NAME From QUERY_TEMPLATES Where QRY_GROUPID = ? And CUSTOM_NAME Like ?"
Private Const SQL_DELETE_TEMPLATE_BY_ID As String = "Delete From QUERY_TEMPLATES Where QRY_TEMPLATEID = ?"
Private Const SQL_DELETE_TEMPLATE_GROUP_BY_ID As String = "Delete From QUERY_GROUPS Where QRY_GROUPID = ?"
Private Const SQL_CREATE_USER_TEMPLATE As String = "Insert Into QUERY_GROUPS(GROUP_NAME, SEQ, PARENT_GROUPID, INTERNAL, USER_ID, PRIVATE) Values(?, 0, NULL, 1, ?, 0)"
'

Public Function DoesUserHaveRexTemplate(ByRef User As clsLogin) As Boolean
    
    'Assume doesn't have
    DoesUserHaveRexTemplate = False
    
    Dim objGroup As PDSIQry.TemplateGroup
    Set objGroup = GetUserTemplateFolder(User)
    
    If objGroup Is Nothing Then
        Exit Function
    End If
    
    Dim colGroupContents As Collection
    Set colGroupContents = GetTemplateGroupContents(User, objGroup)
    
    If colGroupContents Is Nothing Then
        Exit Function
    End If
    
    DoesUserHaveRexTemplate = (colGroupContents.Count > 0)
    
End Function

Private Sub CreateUserTemplate(ByRef User As clsLogin)
    
    'Initialize REX object
    Dim objQry As PDSIQry.QueryExport
    Set objQry = New PDSIQry.QueryExport
    objQry.Init Database.ConnectionString, Database.ConnectionString, User.UserID, UnitType.UnitTypeMetric
    
    'Get Template manager
    Dim objTemplateMngr As PDSIQry.TemplateManagerInterface
    Set objTemplateMngr = objQry.GetTemplateManager()
    
    Dim objGroup As PDSIQry.TemplateGroup
    Set objGroup = New PDSIQry.TemplateGroup
    objGroup.GroupName = User.User
    objGroup.IsInternal = True
    objGroup.IsPrivate = False
    objGroup.Sequence = 0
    objGroup.UserID = User.UserID
    
    objTemplateMngr.SaveGroup objGroup
    
'    Dim cmd As ADODB.Command
'    Set cmd = New ADODB.Command
'    cmd.CommandText = SQL_CREATE_USER_TEMPLATE
'    cmd.ActiveConnection = Database.Connection
'    cmd.Parameters.Append cmd.CreateParameter("GROUP_NAME", adChar, adParamInput, 40, User.User)
'    cmd.Parameters.Append cmd.CreateParameter("USER_ID", adGUID, adParamInput, 16, User.UserID)
'    cmd.Execute
    
End Sub

Public Function GetTemplateGroupContents(ByRef User As clsLogin, ByRef TemplateGroup As TemplateGroup) As Collection
    
    'Initialize REX object
    Dim objQry As PDSIQry.QueryExport
    Set objQry = New PDSIQry.QueryExport
    objQry.Init Database.ConnectionString, Database.ConnectionString, User.UserID, UnitType.UnitTypeMetric
    
    'Get Template manager
    Dim objTemplateMngr As PDSIQry.TemplateManagerInterface
    Set objTemplateMngr = objQry.GetTemplateManager()
    
    Dim colGroupContents As Collection
    Set colGroupContents = objTemplateMngr.GetTemplateGroupContents(TemplateGroup)
    Set GetTemplateGroupContents = colGroupContents
    
    Set objQry = Nothing
        
End Function

Public Function GetUserTemplateFolder(ByRef User As clsLogin) As PDSIQry.TemplateGroup
    
    'Initialize REX object
    Dim objQry As PDSIQry.QueryExport
    Set objQry = New PDSIQry.QueryExport
    objQry.Init Database.ConnectionString, Database.ConnectionString, User.UserID, UnitType.UnitTypeMetric
                 
    Dim objTemplateMngr As PDSIQry.TemplateManagerInterface
    Set objTemplateMngr = objQry.GetTemplateManager()
    Dim objContents As Collection
    Set objContents = objTemplateMngr.GetRootContents()
    
    If objContents Is Nothing Then
        Exit Function
    End If
    
    Dim lngCounter As Long, i As Long, objGroup As PDSIQry.TemplateGroup
    lngCounter = objContents.Count
    For i = 1 To lngCounter
        If TypeOf objContents.Item(i) Is TemplateGroup Then
            Set objGroup = objContents.Item(i)
            If UCase$(Trim$(objGroup.GroupName)) = UCase$(Trim$(User.User)) Then
                Exit For
            End If
        End If
    Next i
    
    If i <= lngCounter Then 'Found
        Set GetUserTemplateFolder = objContents(i)
    End If
    
    Set objQry = Nothing
    
End Function

Public Sub ChangeRexTemplateOwner(ByRef FromUser As clsLogin, ByRef ToUser As clsLogin)
    
    Dim objFromGroup As TemplateGroup
    Set objFromGroup = GetUserTemplateFolder(FromUser)
    
    If objFromGroup Is Nothing Then
        Exit Sub
    End If
    
    Dim objToGroup As TemplateGroup
    Set objToGroup = GetUserTemplateFolder(ToUser)
    
    If objToGroup Is Nothing Then
        CreateUserTemplate ToUser
        Set objToGroup = GetUserTemplateFolder(ToUser)
    End If
    
    'Get group contents
    Dim objContents As Collection
    Set objContents = GetTemplateGroupContents(FromUser, objFromGroup)
    
    If objContents Is Nothing Then
        Exit Sub
    End If
    
    Dim obj As Object
    For Each obj In objContents
        If TypeOf obj Is TemplateGroup Then
            ChangeTemplateGroupParent obj, objToGroup
        ElseIf TypeOf obj Is Template Then
            ChangeTemplateParent obj, objToGroup
        End If
    Next obj
        
End Sub

Private Sub ChangeTemplateGroupParent(ByRef TemplateGroup As TemplateGroup, ByRef NewParent As TemplateGroup)
    
    Dim cmd As ADODB.Command
    Set cmd = New ADODB.Command
    cmd.ActiveConnection = Database.Connection
    cmd.CommandText = SQL_CHANGE_TEMPLATE_GROUP_PARENT
    cmd.Parameters.Append cmd.CreateParameter("GROUP_NAME", adChar, adParamInput, 40, GetTemplateGroupNewName(TemplateGroup, NewParent))
    cmd.Parameters.Append cmd.CreateParameter("PARENT_GROUPID", adGUID, adParamInput, 16, NewParent.GroupID)
    cmd.Parameters.Append cmd.CreateParameter("USER_ID", adGUID, adParamInput, 16, TemplateGroup.UserID)
    cmd.Parameters.Append cmd.CreateParameter("QRY_GROUPID", adGUID, adParamInput, 16, TemplateGroup.GroupID)
    cmd.Execute
    
End Sub

Private Sub ChangeTemplateParent(ByRef Template As Template, ByRef NewParent As TemplateGroup)
    
    Dim cmd As ADODB.Command
    Set cmd = New ADODB.Command
    cmd.ActiveConnection = Database.Connection
    cmd.CommandText = SQL_CHANGE_TEMPLATE_PARENT
    cmd.Parameters.Append cmd.CreateParameter("QRY_GROUPID", adGUID, adParamInput, 16, NewParent.GroupID)
    cmd.Parameters.Append cmd.CreateParameter("CUSTOM_NAME", adChar, adParamInput, 40, GetTemplateNewName(Template, NewParent))
    cmd.Parameters.Append cmd.CreateParameter("CREATED_BY", adGUID, adParamInput, 16, NewParent.UserID)
    cmd.Parameters.Append cmd.CreateParameter("MODIFIED_BY", adGUID, adParamInput, 16, NewParent.UserID)
    cmd.Parameters.Append cmd.CreateParameter("QRY_TEMPLATEID", adGUID, adParamInput, 16, Template.TemplateID)
    cmd.Execute
    
End Sub

Private Function GetTemplateGroupNewName(ByRef TemplateGroup As TemplateGroup, ByRef NewParent As TemplateGroup) As String
    
    Dim cmd As Command
    Set cmd = New ADODB.Command
    cmd.CommandText = SQL_SELECT_TEMPLATE_GROUP_BY_SIMILAR_NAME
    cmd.ActiveConnection = Database.Connection
    cmd.Parameters.Append cmd.CreateParameter("PARENT_GROUPID", adGUID, adParamInput, 16, NewParent.GroupID)
    cmd.Parameters.Append cmd.CreateParameter("GROUP_NAME", adVarChar, adParamInput, 40, Trim$(TemplateGroup.GroupName) & "%")
    
    Dim adr As ADODB.Recordset
    Set adr = New ADODB.Recordset
    adr.CursorLocation = adUseClient
    adr.Open cmd, , adOpenStatic, adLockBatchOptimistic
    adr.ActiveConnection = Nothing
    
    Dim blnSameNameExist As Boolean, strName As String, i As Integer
    blnSameNameExist = True
    strName = TemplateGroup.GroupName
    While blnSameNameExist
        adr.Filter = "GROUP_NAME = '" & Replace(strName, "'", "''") & "'"
        If adr.RecordCount = 0 Then
            blnSameNameExist = False
        Else
            i = i + 1
            strName = Trim$(Left$(TemplateGroup.GroupName, 34)) & " (" & CStr(i) & ")"
        End If
    Wend
    
    adr.Close
    Set adr = Nothing
    Set cmd = Nothing
    
    GetTemplateGroupNewName = strName
    
End Function

Private Function GetTemplateNewName(ByRef Template As Template, ByRef NewParent As TemplateGroup) As String
    
    Dim cmd As Command
    Set cmd = New ADODB.Command
    cmd.CommandText = SQL_SELECT_TEMPLATE_BY_SIMILAR_NAME
    cmd.ActiveConnection = Database.Connection
    cmd.Parameters.Append cmd.CreateParameter("QRY_GROUPID", adGUID, adParamInput, 16, NewParent.GroupID)
    cmd.Parameters.Append cmd.CreateParameter("CUSTOM_NAME", adVarChar, adParamInput, 40, Trim$(Template.CustomName) & "%")
    
    Dim adr As ADODB.Recordset
    Set adr = New ADODB.Recordset
    adr.CursorLocation = adUseClient
    adr.Open cmd, , adOpenStatic, adLockBatchOptimistic
    adr.ActiveConnection = Nothing
    
    Dim blnSameNameExist As Boolean, strName As String, i As Integer
    blnSameNameExist = True
    strName = Template.CustomName
    While blnSameNameExist
        adr.Filter = "CUSTOM_NAME = '" & Replace(strName, "'", "''") & "'"
        If adr.RecordCount = 0 Then
            blnSameNameExist = False
        Else
            i = i + 1
            strName = Trim$(Left$(Template.CustomName, 34)) & " (" & CStr(i) & ")"
        End If
    Wend
    
    adr.Close
    Set adr = Nothing
    Set cmd = Nothing
    
    GetTemplateNewName = strName
    
End Function

Public Sub DeleteUserRexTemplate(ByRef User As clsLogin)
    
    Dim objGroup As TemplateGroup
    Set objGroup = GetUserTemplateFolder(User)
    
    If objGroup Is Nothing Then
        Exit Sub
    End If
    
    '// For now, just delete the template
    Dim colObjectsToDelete As Collection
    Set colObjectsToDelete = New Collection
    GetObjectsToDelete User, objGroup, colObjectsToDelete
    
    Dim obj As Object
    For Each obj In colObjectsToDelete
        If TypeOf obj Is Template Then
            DeleteTemplate obj
        ElseIf TypeOf obj Is TemplateGroup Then
            DeleteTemplateGroup obj
        End If
    Next obj
    
    DeleteTemplateGroup objGroup
    Set colObjectsToDelete = Nothing
    
End Sub

Private Sub GetObjectsToDelete(ByRef User As clsLogin, ByRef TemplateGroup As TemplateGroup, ByRef ObjectsToDelete As Collection)
         
    Dim col As Collection
    Set col = GetTemplateGroupContents(User, TemplateGroup)
    
    If Not col Is Nothing Then
        If col.Count > 0 Then
            Dim obj As Object
            For Each obj In col
                If TypeOf obj Is Template Then
                    ObjectsToDelete.Add obj
                ElseIf TypeOf obj Is TemplateGroup Then
                    GetObjectsToDelete User, obj, ObjectsToDelete
                End If
            Next obj
        End If
    End If
    
    ObjectsToDelete.Add TemplateGroup
    
End Sub

Public Sub DeleteTemplateGroup(ByRef TemplateGroup As TemplateGroup)
    
    Dim cmd As ADODB.Command
    Set cmd = New ADODB.Command
    cmd.ActiveConnection = Database.Connection
    cmd.CommandText = SQL_DELETE_TEMPLATE_GROUP_BY_ID
    cmd.Parameters.Append cmd.CreateParameter("QRY_GROUPID", adGUID, adParamInput, 16, TemplateGroup.GroupID)
    cmd.Execute
        
End Sub

Private Sub DeleteTemplate(ByRef Template As Template)
    
    Dim cmd As ADODB.Command
    Set cmd = New ADODB.Command
    cmd.ActiveConnection = Database.Connection
    cmd.CommandText = SQL_DELETE_TEMPLATE_BY_ID
    cmd.Parameters.Append cmd.CreateParameter("QRY_TEMPLATEID", adGUID, adParamInput, 16, Template.TemplateID)
    cmd.Execute
    
End Sub
