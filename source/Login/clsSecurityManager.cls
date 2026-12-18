VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsSecurityManager"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
'Abstract   : Represents a business object for R-WEB security.
'Author     : Dany Irawan

Option Explicit

Private Const ERROR_BASE As Long = 20000
Private Const ERROR_SOURCE As String = "SecurityManager"

Private Const SQL_SELECT_ALL_USERS As String = "Select * From tblSecurity_User Order By sec_UserName"
Private Const SQL_SELECT_USER_BY_NAME As String = "Select * From tblSecurity_User Where sec_UserName = ?"
Private Const SQL_INSERT_USER = "Insert Into tblSecurity_User(Sec_User, Sec_Type, sec_DateCreated, sec_UserName, sec_Level, sec_Password, sec_Remarks, sec_ADUsers, sec_Access, sec_RowCheckSum) Values(?, ?, ?, ?, ?, ?, ?, ?, ?, ?)"
Private Const SQL_UPDATE_USER = "Update tblSecurity_User Set Sec_Type = ?, sec_Level = ?, sec_Password = ?, sec_Remarks = ?, sec_ADUsers = ?, sec_Access = ?, sec_RowCheckSum = ? Where Sec_User = ?"
Private Const SQL_DELETE_USER = "Delete tblSecurity_User Where Sec_User = ?"
Private Const SQL_LOGIN As String = "Select Count(*) From tblSecurity_User Where sec_UserName = ? And sec_Password = ?"

'Private Const SQL_SELECT_WELL_SECURITY As String = "Select * From WELL_USER_SEC Where Well_User_ID = ? And Well_ID = ?"
Private Const SQL_SELECT_WELL_SECURITY_BY_USER As String = "Select * From WELL_USER_SEC Where Sec_User = ?"
Private Const SQL_INSERT_WELL_SECURITY As String = "Insert Into WELL_USER_SEC(Well_ID, Sec_User, Read_Access, Write_Access, RowCheckSum) Values(?, ?, ?, ?, ?)"
Private Const SQL_UPDATE_WELL_SECURITY As String = "Update WELL_USER_SEC Set Read_Access = ?, Write_Access = ?, RowCheckSum = ? Where Sec_User = ? And Well_ID = ?"
Private Const SQL_DELETE_WELL_SECURITY As String = "Delete WELL_USER_SEC Where Sec_User = ?"
Private Const SQL_DELETE_WELL_SECURITY_BY_WELL As String = "Delete WELL_USER_SEC Where Sec_User = ? And Well_ID = ?"

Private Const SQL_SELECT_DUPLICATED_WELL_SECURITY As String = "Select sec_User, Well_ID, Count(*) From Well_User_Sec Group By sec_User, Well_ID Having Count(*) > 1"
Private Const SQL_SELECT_DUPLICATED_USER As String = "Select sec_UserName, Count(*) From tblSecurity_User Group By sec_UserName Having Count(*) > 1"

Private Const SQL_SELECT_WELL_SECURITY_DEFAULT As String = _
    "Select tblSecurity_User.*, t.* From tblSecurity_User " + _
    "Left Outer Join (Select * From Well_User_Sec Where Well_User_Sec.Well_ID Is NULL) t " + _
    "On tblSecurity_User.Sec_User = t.Sec_User " + _
    "Where tblSecurity_User.Sec_User = ?"
Private Const SQL_INSERT_WELL_SECURITY_DEFAULT As String = "Insert Into WELL_USER_SEC(Well_ID, Sec_User, Read_Access, Write_Access, RowCheckSum) Values(NULL, ?, ?, ?, ?)"
Private Const SQL_UPDATE_WELL_SECURITY_DEFAULT As String = "Update WELL_USER_SEC Set Read_Access = ?, Write_Access = ?, RowCheckSum = ? Where Sec_User = ? And Well_ID Is NULL"
Private Const SQL_SELECT_WELL_SECURITY_DEFAULT_FOR_USER As String = "Select * from WELL_USER_SEC Where Sec_User = ? And Well_ID Is NULL"

'Private Const SQL_SELECT_REX_TEMPLATE_COUNT_BY_USER_ID As String = "Select Count(*) From "
Private Const SQL_CHANGE_REX_TEMPLATE_OWNER As String = ""

Private Const ADMINISTRATOR_LOGIN = "Administrator"
'

'Abstract   : Return all R-WEB users as a custom collection.
Public Function GetAllUsers() As clsLoginCol
    
    On Error GoTo ErrorHandler
    
    'Define command
    Dim cmd As ADODB.Command
    Set cmd = New ADODB.Command
    cmd.ActiveConnection = Database.Connection
    cmd.CommandText = SQL_SELECT_ALL_USERS
    
    'Execute command
    Dim adr As ADODB.Recordset
    Set adr = New ADODB.Recordset
    adr.CursorLocation = adUseClient
    adr.LockType = adLockBatchOptimistic
    Set adr = cmd.Execute()
    
    'Create collection of users from recordset
    Dim objUserCol As clsLoginCol
    Set objUserCol = New clsLoginCol
    Dim objUser As clsLogin, objSecLevel As clsSecurityLevel
    
    Do While Not adr.EOF
        Set objUser = CreateUserFromRecordset(adr)
        If Not objUser Is Nothing Then
            objUserCol.Add objUser, objUser.UserID
        End If
        adr.MoveNext
    Loop
    
    'Return value
    Set GetAllUsers = objUserCol
    
    'Clean up
    adr.Close
    Set adr = Nothing
    
    Exit Function
    
ErrorHandler:
    
    If Err.Number = -2147171404 Then '//duplicate users found in database
        Resume Next
    End If
    
End Function

'Abstract   : Create a new user or update an existing one.
Public Sub SaveOrUpdateUser(ByRef User As clsLogin)
    
    If User.SecurityLevel.SecurityLevel = Admin Then
        If Trim$(User.Password) = "" Then
            Err.Raise vbObjectError + ERROR_BASE + 800, ERROR_SOURCE, "You can't disable an Admin account."
        End If
    End If
    
    If Trim$(User.UserID) = "" Then
        SaveUser User
    Else
        UpdateUser User
    End If
    
End Sub

'Abstract   : Insert a new record of user to database.
Public Sub SaveUser(ByRef User As clsLogin)
    
    'validate whether user name is already exist
    Dim objUser As clsLogin
    Set objUser = GetUserByName(User.User)
    
    If Not objUser Is Nothing Then
        Err.Raise vbObjectError + ERROR_BASE + 500, ERROR_SOURCE, "User '" + User.User + "' is already exist."
    End If
    
    Dim strID As String
    strID = adoGUID.CreateGUID()
    Dim cmdInsert As ADODB.Command
    Set cmdInsert = New ADODB.Command
    cmdInsert.ActiveConnection = Database.Connection
    cmdInsert.CommandText = SQL_INSERT_USER
    cmdInsert.Parameters.Append cmdInsert.CreateParameter("Sec_User", adGUID, adParamInput, 16, strID)
    cmdInsert.Parameters.Append cmdInsert.CreateParameter("Sec_Type", adVarWChar, adParamInput, 20, User.SecurityLevel.LevelName)
    cmdInsert.Parameters.Append cmdInsert.CreateParameter("sec_DateCreated", adDate, adParamInput, , User.DateCreated)
    cmdInsert.Parameters.Append cmdInsert.CreateParameter("sec_UserName", adVarWChar, adParamInput, 20, User.User)
    cmdInsert.Parameters.Append cmdInsert.CreateParameter("sec_Level", adInteger, adParamInput, 4, User.SecurityLevel.SecurityLevel)
    cmdInsert.Parameters.Append cmdInsert.CreateParameter("sec_Password", adVarWChar, adParamInput, 8, objEncryption.EncryptDecryptSameSize(User.Password))
    cmdInsert.Parameters.Append cmdInsert.CreateParameter("sec_Remarks", adVarWChar, adParamInput, 50, User.Remarks)
    Dim strADUser As String, lngLength As Long
    strADUser = User.ActiveDirectoryUser.ToString
    lngLength = Len(strADUser)
    If lngLength = 0 Then lngLength = 1 'to avoid error, parameter can't have length equals zero (0).
    cmdInsert.Parameters.Append cmdInsert.CreateParameter("sec_ADUsers", adLongVarChar, adParamInput, lngLength, strADUser)
    cmdInsert.Parameters.Append cmdInsert.CreateParameter("sec_Access", adInteger, adParamInput, 4, User.UserAccess)
    cmdInsert.Parameters.Append cmdInsert.CreateParameter("sec_RowCheckSum", adInteger, adParamInput, 4, User.CheckSum) 'TODO:encrypt
    cmdInsert.Execute
    
    'Assign user id - this should be as late as possible coz it acts as insert/update flag
    User.UserID = strID
    
End Sub

'Abstract   : Update an existing user.
Public Sub UpdateUser(ByRef User As clsLogin)
        
    If Trim$(User.User) = ADMINISTRATOR_LOGIN Then
        If User.SecurityLevel.SecurityLevel <> Admin Then
            Err.Raise vbObjectError + ERROR_BASE + 400, ERROR_SOURCE, "You are not allowed to change security level for Administrator."
        End If
    End If
    
    Dim cmdUpdate As ADODB.Command
    Set cmdUpdate = New ADODB.Command
    cmdUpdate.ActiveConnection = Database.Connection
    cmdUpdate.CommandText = SQL_UPDATE_USER
    cmdUpdate.Parameters.Append cmdUpdate.CreateParameter("Sec_Type", adVarWChar, adParamInput, 20, User.SecurityLevel.LevelName)
    cmdUpdate.Parameters.Append cmdUpdate.CreateParameter("sec_Level", adInteger, adParamInput, 4, User.SecurityLevel.SecurityLevel)
    cmdUpdate.Parameters.Append cmdUpdate.CreateParameter("sec_Password", adVarWChar, adParamInput, 8, objEncryption.EncryptDecryptSameSize(User.Password))
    cmdUpdate.Parameters.Append cmdUpdate.CreateParameter("sec_Remarks", adVarWChar, adParamInput, 50, User.Remarks)
    Dim strADUser As String, lngLength As Long
    strADUser = User.ActiveDirectoryUser.ToString
    lngLength = Len(strADUser)
    If lngLength = 0 Then lngLength = 1
    cmdUpdate.Parameters.Append cmdUpdate.CreateParameter("sec_ADUsers", adLongVarChar, adParamInput, lngLength, strADUser)
    cmdUpdate.Parameters.Append cmdUpdate.CreateParameter("sec_Access", adInteger, adParamInput, 4, User.UserAccess)
    cmdUpdate.Parameters.Append cmdUpdate.CreateParameter("sec_RowCheckSum", adInteger, adParamInput, 4, User.CheckSum)
    cmdUpdate.Parameters.Append cmdUpdate.CreateParameter("Sec_User", adGUID, adParamInput, 16, User.UserID)
    cmdUpdate.Execute
    
End Sub

'Abstract   : Delete a user and all well permissions record from database.
Public Sub DeleteUser(ByRef User As clsLogin)
    
    'Built in  Administrator cannot be deleted
    If Trim$(User.User) = ADMINISTRATOR_LOGIN Then
        Err.Raise vbObjectError + ERROR_BASE + 300, ERROR_SOURCE, "You are not allowed to delete Administrator."
    End If
    
    On Error GoTo ErrorHandler
       
    'Create commands
    Dim cmdDeletePermission As ADODB.Command
    Set cmdDeletePermission = CreateDeleteWellPermissionCommand(User)
    Dim cmdDeleteUser As ADODB.Command
    Set cmdDeleteUser = CreateDeleteUserCommand(User)
    
    Database.Connection.BeginTrans
    
    'Delete pressure views belong to this user
    Dim objPressureMngr As clsPressureViewManager
    Set objPressureMngr = New clsPressureViewManager
    objPressureMngr.DeleteUserPressureView User
    REXHelper.DeleteUserRexTemplate User
    
    'Delete user and his well permissions
    cmdDeletePermission.Execute
    cmdDeleteUser.Execute
    
    Database.Connection.CommitTrans
    
    'Clean up
    Set cmdDeletePermission = Nothing
    Set cmdDeleteUser = Nothing
    
    Exit Sub
    
ErrorHandler:
    
    Database.Connection.RollbackTrans
    Err.Raise vbObjectError + ERROR_BASE + 200, ERROR_SOURCE, "User '" + User.User + "' cannot be deleted." + vbCrLf + Err.Description
    
End Sub

'Abstract   : Delete a user and all well permissions record from database and also change object ownership for that user.
Public Sub DeleteUserAndChangeObjectsOwnership(ByRef User As clsLogin, ByRef NewOwner As clsLogin)
    
    'Built in  Administrator cannot be deleted
    If Trim$(User.User) = ADMINISTRATOR_LOGIN Then
        Err.Raise vbObjectError + ERROR_BASE + 300, ERROR_SOURCE, "You are not allowed to delete Administrator."
    End If
    
    On Error GoTo ErrorHandler
        
    'Create commands
    Dim cmdDeletePermission As ADODB.Command
    Set cmdDeletePermission = CreateDeleteWellPermissionCommand(User)
    Dim cmdDeleteUser As ADODB.Command
    Set cmdDeleteUser = CreateDeleteUserCommand(User)
    
    Dim objTemplateGroup As TemplateGroup
    Set objTemplateGroup = REXHelper.GetUserTemplateFolder(User)
    
    Database.Connection.BeginTrans
    
    'Change object ownership
    Dim objViewMngr As clsPressureViewManager
    Set objViewMngr = New clsPressureViewManager
    objViewMngr.ChangePressureViewOwner User, NewOwner
    REXHelper.ChangeRexTemplateOwner User, NewOwner
    If Not objTemplateGroup Is Nothing Then
        REXHelper.DeleteTemplateGroup objTemplateGroup
    End If
    
    'Delete user and his well permissions
    cmdDeletePermission.Execute
    cmdDeleteUser.Execute
    
    Database.Connection.CommitTrans
    
    'Clean up
    Set cmdDeletePermission = Nothing
    Set cmdDeleteUser = Nothing
    
    Exit Sub
    
ErrorHandler:
    
    Database.Connection.RollbackTrans
    Err.Raise vbObjectError + ERROR_BASE + 200, ERROR_SOURCE, "User '" + User.User + "' cannot be deleted." + vbCrLf + Err.Description
    
End Sub

Private Function CreateDeleteWellPermissionCommand(ByRef User As clsLogin) As ADODB.Command
    
    Dim cmdDeletePermission As ADODB.Command
    Set cmdDeletePermission = New ADODB.Command
    cmdDeletePermission.ActiveConnection = Database.Connection
    cmdDeletePermission.CommandText = SQL_DELETE_WELL_SECURITY
    cmdDeletePermission.Parameters.Append cmdDeletePermission.CreateParameter("Sec_User", adGUID, adParamInput, 16, User.UserID)
    Set CreateDeleteWellPermissionCommand = cmdDeletePermission
    
End Function

Private Function CreateDeleteUserCommand(ByRef User As clsLogin) As ADODB.Command

    Dim cmdDeleteUser As ADODB.Command
    Set cmdDeleteUser = New ADODB.Command
    cmdDeleteUser.ActiveConnection = Database.Connection
    cmdDeleteUser.CommandText = SQL_DELETE_USER
    cmdDeleteUser.Parameters.Append cmdDeleteUser.CreateParameter("Sec_User", adGUID, adParamInput, 16, User.UserID)
    Set CreateDeleteUserCommand = cmdDeleteUser
    
End Function


'Abstract   : Get permission for all users and selected wells (will be added/updated to existing permissions).
Public Sub PopulateWellAccess(ByRef Users As clsLoginCol, ByRef WellID As Collection)
    
    'Do nothing if well collection is empty
    If WellID Is Nothing Then
        Exit Sub
    End If
    
    If WellID.Count = 0 Then
        Exit Sub
    End If
    
    Debug.Print "Select well permissions " + CStr(Now)
    
    Dim strSQL As String, strWellID As Variant, i As Long
    Dim cmd As ADODB.Command
    Set cmd = New ADODB.Command
    
    'Construct SQL
    strSQL = "Select * From Well_User_Sec"
    
    Debug.Print "Make well filter " + CStr(Now)
    Dim strWellFilter1 As String, strWellFilter2 As String
    For Each strWellID In WellID
        
        If Trim$(strWellID) = "" Then
            strWellFilter1 = "Well_ID is NULL"
        Else
            i = i + 1
            cmd.Parameters.Append cmd.CreateParameter("Well" + CStr(i), adGUID, adParamInput, 16, strWellID)
            
            If strWellFilter2 <> "" Then
                strWellFilter2 = strWellFilter2 + ", "
            Else
                strWellFilter2 = "Well_ID In ("
            End If
            strWellFilter2 = strWellFilter2 + "?"
        End If
    Next strWellID
    
    If strWellFilter2 <> "" Then
        strWellFilter2 = strWellFilter2 + ")"
    End If
    
    Debug.Print "Make well filter 2 " + CStr(Now)
    Dim strWellFilter As String
    If strWellFilter1 <> "" Or strWellFilter2 <> "" Then
        strWellFilter = "(" + strWellFilter1
        If strWellFilter1 <> "" And strWellFilter2 <> "" Then
            strWellFilter = strWellFilter + " OR "
        End If
        strWellFilter = strWellFilter + strWellFilter2 + ")"
    End If
    
    Debug.Print "Make user filter without circular " + CStr(Now)
    Dim strUserFilter As String, j As Long, k As Long, lngMax As Long, objUser As clsLogin
    For Each objUser In Users
        j = j + 1
        cmd.Parameters.Append cmd.CreateParameter("User" + CStr(j), adGUID, adParamInput, 16, objUser.UserID)
        If strUserFilter = "" Then
            strUserFilter = " Sec_User In(?"
        Else
            strUserFilter = strUserFilter + ", ?"
        End If
        
        For Each strWellID In WellID
            CreateDefaultWellAccess objUser, strWellID
        Next strWellID
        'Debug.Print "End creating default permissions " + CStr(Now)
    Next objUser
    strUserFilter = strUserFilter + ")"
    
    Debug.Print "Create connection " + CStr(Now)
    cmd.ActiveConnection = Database.Connection
    cmd.CommandText = strSQL + " Where " + strWellFilter + " AND " + strUserFilter
    
    Debug.Print "Get data " + CStr(Now)
    
    Dim adr As ADODB.Recordset
    Set adr = New ADODB.Recordset
    Set adr = cmd.Execute()
    
    Debug.Print "Populating" + CStr(Now)
    
    'TODO: May be just select all permissions and filter by well? Can it be faster?
    Do While Not adr.EOF
        Set objUser = Users.Item(adr("Sec_User"))
        UpdateModuleAccess adr, objUser
        adr.MoveNext
    Loop
    
    adr.Close
    Set adr = Nothing
    
    Debug.Print "End populating" + CStr(Now)
    
End Sub

'Abstract   : Get permission for selected user and all wells
Public Sub PopulateUserWellAccess(ByRef User As clsLogin)
    
    'Define command
    Dim cmd As ADODB.Command
    Set cmd = New ADODB.Command
    cmd.ActiveConnection = Database.Connection
    cmd.CommandText = SQL_SELECT_WELL_SECURITY_BY_USER
    cmd.Parameters.Append cmd.CreateParameter("Sec_User", adGUID, adParamInput, 16, User.UserID)
    
    'Execute command
    Dim adr As ADODB.Recordset
    Set adr = New ADODB.Recordset
    Set adr = cmd.Execute()
    
    Set User.WellModuleAccess = New Collection
    
    'Populate user with well permission
    Do While Not adr.EOF
        CreateDefaultWellAccess User, Trim$(adr("Well_ID") & "")
        UpdateModuleAccess adr, User
        adr.MoveNext
    Loop
    
    'Clean up
    adr.Close
    Set adr = Nothing
    
End Sub

'Abstract   : Create one instance of clsModuleAccessCol from given recordset.
Private Sub UpdateModuleAccess(ByRef Data As ADODB.Recordset, ByRef User As clsLogin)
    
    Dim obj As clsModuleAccessCol, strWellID As String
    strWellID = Trim$(Data("Well_ID") & "")
    Set obj = User.GetWellModuleAccess(strWellID)
    If obj Is Nothing Then
        Exit Sub
    End If
    
    Dim lngReadAccess As Long
    If Not IsNull(Data("Read_Access")) Then
        lngReadAccess = CLng(Data("Read_Access")) 'And obj.GetReadAccess()
    End If
    Dim lngWriteAccess As Long
    If Not IsNull(Data("Write_Access")) Then
        lngWriteAccess = CLng(Data("Write_Access")) 'And obj.GetWriteAccess()
    End If
    If obj.GetReadAccess <> 0 Or obj.GetWriteAccess <> 0 Then
        lngReadAccess = lngReadAccess And obj.GetReadAccess()
        lngWriteAccess = lngWriteAccess And obj.GetWriteAccess()
    End If
    obj.SetReadAccess lngReadAccess
    obj.SetWriteAccess lngWriteAccess
    obj.User = User
    
    'Validate check sum
    If Not IsNull(Data("RowCheckSum")) Then
        If CalculateWellPermissionCheckSum(Data) <> CLng(Data("RowCheckSum")) Then
            obj.SetReadAccess 0
            obj.SetWriteAccess 0
        End If
    Else
        obj.SetReadAccess 0
        obj.SetWriteAccess 0
    End If
    
End Sub

Private Sub CreateDefaultWellAccess(ByRef User As clsLogin, ByVal WellID As String)
    'Debug.Print CStr(Now) + " Default access start for " + User.User
    Dim obj As clsModuleAccessCol
    Set obj = New clsModuleAccessCol
    
    'TODO: Assign user to this collection somehow make thing slows..
    'Find a way to improve performance!!!
    With obj
        .WellID = WellID
'        .User = User
'        .SetAggregateReadAccess False
'        .SetAggregateWriteAccess False
    End With
    User.AddDefaultWellPermission WellID ' obj
'    If Trim$(WellID) <> "" Then
'        User.WellModuleAccess.Add obj, WellID
'    Else
'        User.WellModuleAccess.Add obj
'    End If
    
    'Debug.Print CStr(Now) + " Default access end."
End Sub

'Abstract   : Validate checksum for this row (a little bit risky???)
'Public Function IsCheckSumCorrect(ByRef Data As ADODB.Recordset, ByVal CheckSumColumn As String) As Boolean
'
'    'get existing check for that row
'    Dim lngExistingCheckSum  As Long
'    If Data.Fields(CheckSumColumn) Is Not Null Then
'        lngExistingCheckSum = CLng(Data.Fields(CheckSumColumn))
'    End If
'
'    'calculate again check sum
'    Dim i As Integer, strData As String
'    For i = 0 To Data.Fields.Count - 1
'        If Data.Fields(i).Name <> CheckSumColumn Then
'            strData = strData & Trim$(Data.Fields(i) & "")
'        End If
'    Next i
'
'    Dim lngCalculatedCheckSum As Long
'    lngCalculatedCheckSum = objEncryption.CalculateCheckSum(strData)
'
'    'check sum is correct only if both are equals
'    IsCheckSumCorrect = (lngExistingCheckSum = lngCalculatedCheckSum)
'
'End Function

'Abstract   : Get default access for each module
Public Function GetDefaultAccess(ByRef User As clsLogin) As clsModuleAccessCol
    
    'TODO:
    '1. More fine grained select
    '2. If checksum is not correct (null means correct?), set all access to false
    
    'Define command
    Dim cmd As ADODB.Command
    Set cmd = New ADODB.Command
    cmd.ActiveConnection = Database.Connection
    cmd.CommandText = SQL_SELECT_WELL_SECURITY_DEFAULT
    cmd.Parameters.Append cmd.CreateParameter("Sec_User", adGUID, adParamInput, 16, User.UserID)
    
    'Execute command
    Dim adr As ADODB.Recordset
    Set adr = New ADODB.Recordset
    adr.CursorLocation = adUseClient
    adr.LockType = adLockBatchOptimistic
    Set adr = cmd.Execute()
    
    'Convert to custom objects
    Dim objModuleAccessCol As clsModuleAccessCol
    Set objModuleAccessCol = New clsModuleAccessCol
    objModuleAccessCol.User = User
    
    If Not (adr.BOF And adr.EOF) Then
        Dim objModuleAccess As clsModuleAccess
        For Each objModuleAccess In objModuleAccessCol
            objModuleAccess.ID = Trim$(adr("Well_User_ID") & "")
            If Not IsNull(adr("Read_Access")) Then
                objModuleAccess.ReadAccess = IIf((CLng(adr("Read_Access")) And objModuleAccess.Module.ModuleId) = 0, False, True)
            End If
            If Not IsNull(adr("Write_Access")) Then
                objModuleAccess.WriteAccess = IIf((CLng(adr("Write_Access")) And objModuleAccess.Module.ModuleId) = 0, False, True)
            End If
        Next objModuleAccess
    End If

    'Return value
    Set GetDefaultAccess = objModuleAccessCol
    
    'Clean up
    adr.Close
    Set adr = Nothing
    Set cmd = Nothing
    
End Function

'Abstract   : Save module level security for this users and all selected wells
Public Sub SaveUserPermissions(ByRef User As clsLogin)
    
    On Error GoTo ErrorHandler
    
    Dim colPermissions As Collection
    Set colPermissions = User.WellModuleAccess
    
    Database.Connection.BeginTrans
    Dim objModuleAccessCol As clsModuleAccessCol
    For Each objModuleAccessCol In colPermissions
    
        'If user doesn't have any access to any module for a well, delete the record
        If objModuleAccessCol.GetReadAccess() = 0 And objModuleAccessCol.WellID <> "" Then
            DeleteModuleAccessCol objModuleAccessCol
        Else
            If Trim$(objModuleAccessCol.WellID) = "" Then ' this is default security settings
                SaveOrUpdateModuleAccessColDefault objModuleAccessCol
            Else
                SaveOrUpdateModuleAccessCol objModuleAccessCol
            End If
        End If
    Next objModuleAccessCol
    Database.Connection.CommitTrans
    
    Exit Sub
    
ErrorHandler:
    
    Database.Connection.RollbackTrans
    Err.Raise vbObjectError + ERROR_BASE + 100, ERROR_SOURCE, Err.Description
    
End Sub

Public Sub SavePermissions(ByRef Permissions As Collection)
    
    On Error GoTo ErrorHandler
    
    Database.Connection.BeginTrans
    Dim objModuleAccessCol As clsModuleAccessCol
    For Each objModuleAccessCol In Permissions
    
        'If user doesn't have any access to any module for a well, delete the record
        If objModuleAccessCol.GetReadAccess() = 0 And objModuleAccessCol.WellID <> "" Then
            DeleteModuleAccessCol objModuleAccessCol
        Else
            If Trim$(objModuleAccessCol.WellID) = "" Then ' this is default security settings
                SaveOrUpdateModuleAccessColDefault objModuleAccessCol
            Else
                SaveOrUpdateModuleAccessCol objModuleAccessCol
            End If
        End If
    Next objModuleAccessCol
    Database.Connection.CommitTrans
    
    Exit Sub
    
ErrorHandler:
    
    Database.Connection.RollbackTrans
    Err.Raise vbObjectError + ERROR_BASE + 100, ERROR_SOURCE, Err.Description
    
End Sub

'Abstract   : Save or update permissions for a well.
Public Sub SaveOrUpdateModuleAccessCol(ByRef ModuleAccessCol As clsModuleAccessCol)
    
    Dim cmdUpdate As ADODB.Command
    Set cmdUpdate = New ADODB.Command
    cmdUpdate.ActiveConnection = Database.Connection
    cmdUpdate.CommandText = SQL_UPDATE_WELL_SECURITY
    cmdUpdate.Parameters.Append cmdUpdate.CreateParameter("Read_Access", adInteger, adParamInput, 4, ModuleAccessCol.GetReadAccess())
    cmdUpdate.Parameters.Append cmdUpdate.CreateParameter("Write_Access", adInteger, adParamInput, 4, ModuleAccessCol.GetWriteAccess())
    cmdUpdate.Parameters.Append cmdUpdate.CreateParameter("RowCheckSum", adInteger, adParamInput, 4, ModuleAccessCol.CheckSum)
    cmdUpdate.Parameters.Append cmdUpdate.CreateParameter("User_ID", adGUID, adParamInput, 16, ModuleAccessCol.User.UserID)
    cmdUpdate.Parameters.Append cmdUpdate.CreateParameter("Well_ID", adGUID, adParamInput, 16, ModuleAccessCol.WellID)
    
    Dim lngAffected As Long
    cmdUpdate.Execute lngAffected
    
    If lngAffected = 0 Then
        
        Dim cmdInsert As ADODB.Command
        Set cmdInsert = New ADODB.Command
        cmdInsert.ActiveConnection = Database.Connection
        cmdInsert.CommandText = SQL_INSERT_WELL_SECURITY
        cmdInsert.Parameters.Append cmdInsert.CreateParameter("Well_ID", adGUID, adParamInput, 16, ModuleAccessCol.WellID)
        cmdInsert.Parameters.Append cmdInsert.CreateParameter("Sec_User", adGUID, adParamInput, 16, ModuleAccessCol.User.UserID)
        cmdInsert.Parameters.Append cmdInsert.CreateParameter("Read_Access", adInteger, adParamInput, 4, ModuleAccessCol.GetReadAccess())
        cmdInsert.Parameters.Append cmdInsert.CreateParameter("Write_Access", adInteger, adParamInput, 4, ModuleAccessCol.GetWriteAccess())
        cmdInsert.Parameters.Append cmdInsert.CreateParameter("RowCheckSum", adInteger, adParamInput, 4, ModuleAccessCol.CheckSum)
        cmdInsert.Execute
        
    End If
    
End Sub

'Abstract   : Delete well permissions record from database for a user.
Public Sub DeleteModuleAccessCol(ByRef ModuleAccessCol As clsModuleAccessCol)
    
    Dim cmdDelete As ADODB.Command
    Set cmdDelete = New ADODB.Command
    With cmdDelete
        .ActiveConnection = Database.Connection
        .CommandText = SQL_DELETE_WELL_SECURITY_BY_WELL
        .Parameters.Append .CreateParameter("Sec_User", adGUID, adParamInput, 16, ModuleAccessCol.User.UserID)
        .Parameters.Append .CreateParameter("Well_ID", adGUID, adParamInput, 16, ModuleAccessCol.WellID)
        .Execute
    End With
    
    Set cmdDelete = Nothing
    
End Sub

'Abstract   : Create a new instance of clsLogin from recordset
Private Function CreateUserFromRecordset(ByRef Data As ADODB.Recordset) As clsLogin
    
    Dim objUser As clsLogin, objSecLevel As clsSecurityLevel
    Set objUser = New clsLogin
    
    objUser.UserID = Data("sec_User")
    objUser.User = Trim$(Data("sec_UserName") & "")
    Set objSecLevel = New clsSecurityLevel
    objSecLevel.SecurityLevel = CInt(Data("sec_Level"))
    objUser.SecurityLevel = objSecLevel
    objUser.Remarks = Trim$(Data("sec_Remarks") & "")
    objUser.Password = objEncryption.EncryptDecryptSameSize(Trim$(Data("sec_Password") & ""))
    objUser.ActiveDirectoryUser.Init Trim$(Data("sec_ADUsers") & "")
    If Not IsNull(Data("sec_Access")) Then
        objUser.UserAccess = CLng(Data("sec_Access"))
    End If
    If Not IsNull(Data("sec_DateCreated")) Then
        objUser.DateCreated = CDate(Data("sec_DateCreated"))
    End If
    
    If IsNull(Data("sec_RowCheckSum")) Then
        objUser.IsDataCorrupted = True
    ElseIf objUser.CheckSum <> CLng(Data("sec_RowCheckSum")) Then
        objUser.IsDataCorrupted = True
    Else
        objUser.IsDataCorrupted = False
    End If
      
    Set CreateUserFromRecordset = objUser
    
End Function

'Abstract   : Save or update default permissions for new well.
Private Sub SaveOrUpdateModuleAccessColDefault(ByRef ModuleAccessCol As clsModuleAccessCol)
    
    Dim cmdUpdate As ADODB.Command
    Set cmdUpdate = New ADODB.Command
    cmdUpdate.ActiveConnection = Database.Connection
    cmdUpdate.CommandText = SQL_UPDATE_WELL_SECURITY_DEFAULT
    cmdUpdate.Parameters.Append cmdUpdate.CreateParameter("Read_Access", adInteger, adParamInput, 4, ModuleAccessCol.GetReadAccess())
    cmdUpdate.Parameters.Append cmdUpdate.CreateParameter("Write_Access", adInteger, adParamInput, 4, ModuleAccessCol.GetWriteAccess())
    cmdUpdate.Parameters.Append cmdUpdate.CreateParameter("RowCheckSum", adInteger, adParamInput, 4, ModuleAccessCol.CheckSum)
    cmdUpdate.Parameters.Append cmdUpdate.CreateParameter("Sec_User", adGUID, adParamInput, 16, ModuleAccessCol.User.UserID)
    
    Dim lngAffected As Long
    cmdUpdate.Execute lngAffected
    
    If lngAffected = 0 Then
        
        Dim cmdInsert As ADODB.Command
        Set cmdInsert = New ADODB.Command
        cmdInsert.ActiveConnection = Database.Connection
        cmdInsert.CommandText = SQL_INSERT_WELL_SECURITY_DEFAULT
        cmdInsert.Parameters.Append cmdInsert.CreateParameter("Sec_User", adGUID, adParamInput, 16, ModuleAccessCol.User.UserID)
        cmdInsert.Parameters.Append cmdInsert.CreateParameter("Read_Access", adInteger, adParamInput, 4, ModuleAccessCol.GetReadAccess())
        cmdInsert.Parameters.Append cmdInsert.CreateParameter("Write_Access", adInteger, adParamInput, 4, ModuleAccessCol.GetWriteAccess())
        cmdInsert.Parameters.Append cmdInsert.CreateParameter("RowCheckSum", adInteger, adParamInput, 4, ModuleAccessCol.CheckSum)
        cmdInsert.Execute
        
    End If
    
End Sub

'Abstract   : Check whether user name and password supplied correct.
Public Function IsLoginExist(ByVal UserName As String, ByVal Password As String) As Boolean
    
    Dim cmd As ADODB.Command, lngResult As Long
    Set cmd = New ADODB.Command
    cmd.CommandText = SQL_LOGIN
    cmd.ActiveConnection = Database.Connection
    cmd.Parameters.Append cmd.CreateParameter("sec_UserName", adChar, adParamInput, 16, UserName)
    cmd.Parameters.Append cmd.CreateParameter("sec_Password", adChar, adParamInput, 8, objEncryption.EncryptDecryptSameSize(Password))
    cmd.Execute lngResult
    Set cmd = Nothing
    
    IsLoginExist = (lngResult > 0)
    
End Function

'Abstract   : Return collection of R-WEB login for given windows user.
Public Function GetRWebLogin(ByVal WindowsLogon As String) As clsLoginCol
    
    Dim strSQL As String, adr As ADODB.Recordset
    strSQL = "Select * From tblSecurity_User Where sec_ADUsers Like '%<USER>" + Replace(WindowsLogon, "'", "''") + "</USER>%'"
    Set adr = New ADODB.Recordset
    adr.CursorLocation = adUseClient
    adr.Open strSQL, Database.Connection, adOpenStatic, adLockReadOnly
    adr.ActiveConnection = Nothing
    
    Dim objLoginCol As clsLoginCol, objLogin As clsLogin
    Set objLoginCol = New clsLoginCol
    
    Do While Not adr.EOF
        Set objLogin = CreateUserFromRecordset(adr)
        If Not objLogin Is Nothing Then
            If objLogin.CheckSum = CLng(adr("sec_RowCheckSum")) Then
                objLoginCol.Add objLogin, objLogin.UserID
            End If
        End If
        adr.MoveNext
    Loop
    
    Set GetRWebLogin = objLoginCol
    
End Function

'Abstract   : Return a clsLogin from it's name.
Public Function GetUserByName(ByVal UserName As String) As clsLogin
    
    'Define command
    Dim cmd As ADODB.Command
    Set cmd = New ADODB.Command
    cmd.ActiveConnection = Database.Connection
    cmd.CommandText = SQL_SELECT_USER_BY_NAME
    cmd.Parameters.Append cmd.CreateParameter("sec_UserName", adVarWChar, adParamInput, 20, UserName)
    
    'Execute command
    Dim adr As ADODB.Recordset
    Set adr = New ADODB.Recordset
    adr.CursorLocation = adUseClient
    adr.LockType = adLockBatchOptimistic
    Set adr = cmd.Execute()
    
    Dim objUser As clsLogin
    If Not (adr.EOF And adr.BOF) Then
        Set objUser = CreateUserFromRecordset(adr)
        If IsNull(adr("sec_RowCheckSum")) Then
            Err.Raise vbObjectError + ERROR_BASE + 600, ERROR_SOURCE, "User login data is corrupted."
        End If
        
        If objUser.CheckSum <> CLng(adr("sec_RowCheckSum")) Then
            Err.Raise vbObjectError + ERROR_BASE + 600, ERROR_SOURCE, "User login data is corrupted."
        End If
    End If
    
    'Return value
    Set GetUserByName = objUser
    
    'Clean up
    adr.Close
    Set adr = Nothing
    
End Function

'Abstract   : Encrypt all passwords
Public Sub EncryptAllPassword()
    
    EncryptDecryptAllPassword
    
End Sub

'Abstract   : Decrypt all passwords
Public Sub DecryptAllPassword()
    
    EncryptDecryptAllPassword
    
End Sub

Private Sub EncryptDecryptAllPassword()
    
    Dim adr As ADODB.Recordset
    Set adr = New ADODB.Recordset
    adr.Open "Select * from tblSecurity_User", Database.Connection, adOpenStatic, adLockOptimistic
    
    Do While Not adr.EOF
        adr("sec_Password") = objEncryption.EncryptDecryptSameSize(adr("sec_Password"))
        adr.Update
        adr.MoveNext
    Loop
    
    adr.Close
    Set adr = Nothing
    
End Sub

Public Function GetUserDefaultPermission(ByRef User As clsLogin) As clsModuleAccessCol
    
    'Define command
    Dim cmd As ADODB.Command
    Set cmd = New ADODB.Command
    cmd.ActiveConnection = Database.Connection
    cmd.CommandText = SQL_SELECT_WELL_SECURITY_DEFAULT_FOR_USER
    cmd.Parameters.Append cmd.CreateParameter("Sec_User", adGUID, adParamInput, 16, User.UserID)
    
    'Execute command
    Dim adr As ADODB.Recordset
    Set adr = New ADODB.Recordset
    adr.CursorLocation = adUseClient
    adr.LockType = adLockBatchOptimistic
    Set adr = cmd.Execute()
    
    'Convert to custom objects
    Dim objModuleAccessCol As clsModuleAccessCol
    If Not (adr.BOF And adr.EOF) Then
        Set objModuleAccessCol = New clsModuleAccessCol
        objModuleAccessCol.User = User
        If Not IsNull(adr("Read_Access")) Then
            objModuleAccessCol.SetReadAccess CLng(adr("Read_Access"))
        End If
        If Not IsNull(adr("Write_Access")) Then
            objModuleAccessCol.SetWriteAccess CLng(adr("Write_Access"))
        End If
    End If

    'Return value
    Set GetUserDefaultPermission = objModuleAccessCol
    
    'Clean up
    adr.Close
    Set adr = Nothing
    Set cmd = Nothing
    
End Function

'Abstract   : Create default permission for new well for all users.
Public Sub CreateUserDefaultPermissionForWell(ByVal WellID As String)
    
    On Error GoTo ErrorHandler
    
    'Get all users
    Dim objUsers As clsLoginCol
    Set objUsers = GetAllUsers()
    
    Database.Connection.BeginTrans
    
    'Iterate through users and assign default well access if any
    Dim objUser As clsLogin, objModuleAccessCol As clsModuleAccessCol
    For Each objUser In objUsers
        Set objModuleAccessCol = GetUserDefaultPermission(objUser)
        If Not objModuleAccessCol Is Nothing Then
            objModuleAccessCol.WellID = WellID
            SaveOrUpdateModuleAccessCol objModuleAccessCol
        End If
    Next objUser
    
    Database.Connection.CommitTrans
    
    Exit Sub
    
ErrorHandler:
    
    Database.Connection.RollbackTrans
    Err.Raise vbObjectError + ERROR_BASE + 700, ERROR_SOURCE, "Can't create default permission for new well."
    
End Sub

Public Function CreateUserObject() As clsLogin
    
    Dim obj As clsLogin
    Set obj = New clsLogin
    Set CreateUserObject = obj
    
End Function

Public Function CreateUserObjectByLevel(ByVal Level As SecurityLevel)
    
    Dim objLevel As clsSecurityLevel
    Set objLevel = New clsSecurityLevel
    objLevel.SecurityLevel = Level
    
    Dim objUser As clsLogin
    Set objUser = New clsLogin
    objUser.SecurityLevel = objLevel
    objUser.SetDefaultPermissions
    
    Set CreateUserObjectByLevel = objUser
    
End Function

Friend Function AnyDuplicatePermissions() As Boolean
    
    Dim adr As ADODB.Recordset
    Set adr = GetDuplicatedWellSecurity()
    AnyDuplicatePermissions = Not (adr.BOF And adr.EOF)

    'Clean up
    adr.Close
    Set adr = Nothing
    
End Function

Friend Sub CleanUpDuplicatePermissions()
    
    On Error GoTo ErrorHandler
    
    Database.Connection.BeginTrans
    
    Dim adr As ADODB.Recordset
    Set adr = GetDuplicatedWellSecurity()
    
    'First pass, remove invalid data
    Dim strSQL As String, adrPermissions As ADODB.Recordset
    Set adrPermissions = New ADODB.Recordset
    Do While Not adr.EOF
        strSQL = "Select * From WELL_USER_SEC Where sec_User = '" & adr("sec_User") & "' And Well_ID = '" & adr("Well_ID") & "'"
        If adrPermissions.State <> adStateClosed Then
            adrPermissions.Close
        End If
        adrPermissions.Open strSQL, Database.Connection, adOpenStatic, adLockOptimistic
        Do While Not adrPermissions.EOF
            If IsWellPermissionCheckSumWrong(adrPermissions) Then
                adrPermissions.Delete
            End If
            adrPermissions.MoveNext
        Loop
        adr.MoveNext
    Loop
    
    adr.Close
    Set adr = Nothing
    
    'Second pass, AND all of the bits
    Dim lngReadAccess As Long, lngWriteAccess As Long, blnFirst As Boolean, i As Long
    Set adr = GetDuplicatedWellSecurity()
    Do While Not adr.EOF
        strSQL = "Select * From WELL_USER_SEC Where sec_User = '" & adr("sec_User") & "' And Well_ID = '" & adr("Well_ID") & "'"
        If adrPermissions.State <> adStateClosed Then
            adrPermissions.Close
        End If
        
        adrPermissions.Open strSQL, Database.Connection, adOpenStatic, adLockOptimistic
        For i = 1 To adr(2)
            If i = 1 Then
                lngReadAccess = 0
                If Not IsNull(adrPermissions("Read_Access")) Then
                    lngReadAccess = adrPermissions("Read_Access")
                End If
                lngWriteAccess = 0
                If Not IsNull(adrPermissions("Write_Access")) Then
                    lngWriteAccess = adrPermissions("Write_Access")
                End If
            Else
                If Not IsNull(adrPermissions("Read_Access")) Then
                    lngReadAccess = (lngReadAccess And adrPermissions("Read_Access"))
                Else
                    lngReadAccess = 0
                End If
                If Not IsNull(adrPermissions("Write_Access")) Then
                    lngWriteAccess = (lngWriteAccess And adrPermissions("Write_Access"))
                Else
                    lngWriteAccess = 0
                End If
            End If
            If i < adr(2) Then
                adrPermissions.Delete
            Else
                adrPermissions("Read_Access") = lngReadAccess
                adrPermissions("Write_Access") = lngWriteAccess
                adrPermissions("RowCheckSum") = CalculateWellPermissionCheckSum(adrPermissions)
                adrPermissions.Update
            End If
            adrPermissions.MoveNext
        Next i
        
        adr.MoveNext
    Loop
    
    Database.Connection.CommitTrans
    
    Exit Sub
    
ErrorHandler:
    
    Database.Connection.RollbackTrans
    Err.Raise vbObjectError + ERROR_BASE + 500, "SecurityManager", "Clean up duplicate permissions was failed."
    
End Sub

Friend Function AreAllWellPermissionsCheckSumCorrect(ByRef User As clsLogin) As Boolean
    
    'Define command
    Dim cmd As ADODB.Command
    Set cmd = New ADODB.Command
    cmd.ActiveConnection = Database.Connection
    cmd.CommandText = SQL_SELECT_WELL_SECURITY_BY_USER
    cmd.Parameters.Append cmd.CreateParameter("Sec_User", adGUID, adParamInput, 16, User.UserID)
    
    'Execute command
    Dim adr As ADODB.Recordset
    Set adr = New ADODB.Recordset
    Set adr = cmd.Execute()
    
    'Set User.WellModuleAccess = New Collection
    
    'Populate user with well permission
    Do While Not adr.EOF
        If IsWellPermissionCheckSumWrong(adr) Then
            Exit Function
        End If
        adr.MoveNext
    Loop
    
    AreAllWellPermissionsCheckSumCorrect = True
    
    'Clean up
    adr.Close
    Set adr = Nothing
    
End Function

Private Function GetDuplicatedWellSecurity() As ADODB.Recordset
    
    Dim adr As ADODB.Recordset
    Set adr = New ADODB.Recordset
    adr.CursorLocation = adUseClient
    adr.Open SQL_SELECT_DUPLICATED_WELL_SECURITY, Database.Connection, adOpenStatic, adLockReadOnly
    Set GetDuplicatedWellSecurity = adr
    
End Function

Private Function GetDuplicatedUser() As ADODB.Recordset
    
    Dim adr As ADODB.Recordset
    Set adr = New ADODB.Recordset
    adr.CursorLocation = adUseClient
    adr.Open SQL_SELECT_DUPLICATED_USER, Database.Connection, adOpenStatic, adLockReadOnly
    Set GetDuplicatedUser = adr
    
End Function

Private Function IsWellPermissionCheckSumWrong(ByRef Data As ADODB.Recordset) As Boolean
    
    Dim lngCheckSum As Long
    lngCheckSum = CalculateWellPermissionCheckSum(Data)
    If IsNull(Data("RowCheckSum")) Then
        IsWellPermissionCheckSumWrong = True
    Else
        IsWellPermissionCheckSumWrong = (lngCheckSum <> CLng(Data("RowCheckSum")))
    End If
        
    
End Function

Private Function CalculateWellPermissionCheckSum(ByRef Data As ADODB.Recordset) As Long
    
    'This is hack, find a better way (utilize CheckSum method in the class)
    Dim strTemp As String
    strTemp = Trim$(Data("Well_ID") & "") + _
        Trim$(Data("Sec_User") & "") + _
        Trim$(Data("Read_Access") & "") + _
        Trim$(Data("Write_Access") & "")
    CalculateWellPermissionCheckSum = objEncryption.CalculateCheckSum(strTemp)
    
End Function
