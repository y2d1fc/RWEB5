Attribute VB_Name = "UpdateDB"
Option Explicit

Private Const SQL_ALTER_USER_TABLE As String = "Alter Table tblSecurity_user Add sec_ADUsers NTEXT NULL, sec_Access INT NULL, sec_RowCheckSum INT NULL"
Private Const SQL_ALTER_PERMISSION_TABLE As String = "Alter Table Well_User_Sec Add Read_Access INT NULL, Write_Access INT NULL, RowCheckSum INT NULL"
Private Const SQL_RESTORE_USER_TABLE As String = "Alter Table tblSecurity_user Drop Column sec_ADUsers, sec_Access, sec_RowCheckSum"
Private Const SQL_RESTORE_PERMISSION_TABLE As String = "Alter Table Well_User_Sec Drop Column Read_Access, Write_Access, RowCheckSum"
Private Const SQL_DELETE_DEFAULT_PERMISSION As String = "Delete From Well_User_Sec Where Well_ID Is NULL"
Private Const SQL_GET_USER_WELLS As String = "Select * from Well_User_Sec Where Sec_User = ?"
Private Const SQL_UPDATE_TBL_ADMIN As String = "Update tblAdmin Set DBVer_Minor = 11, DBVer_Build = 0"
Private Const SQL_ROLLBACK_TBL_ADMIN As String = "Update tblAdmin Set DBVer_Minor = 10, DBVer_Build = 3"
'

Public Sub Update(ByVal ConnectionString As String)
    
    UpdateSchema ConnectionString
    UpdateDBContents
    
End Sub

Public Sub UpdateSchema(ByVal ConnectionString As String)

    Dim adc As ADODB.Connection
    Set adc = New ADODB.Connection
    adc.Open ConnectionString
    
    'Alter table structure
    adc.Execute SQL_ALTER_USER_TABLE
    adc.Execute SQL_ALTER_PERMISSION_TABLE
    adc.Execute SQL_UPDATE_TBL_ADMIN
    adc.Close
    Set adc = Nothing
    
End Sub

Public Sub UpdateDBContents()
    
    Dim objSecMngr As clsSecurityManager
    Set objSecMngr = objFacade.GetSecurityManager()
    objSecMngr.EncryptAllPassword
    
    Dim objUser As clsLogin, objUsers As clsLoginCol
    Set objUsers = objSecMngr.GetAllUsers()
    
    Dim colWells As Collection
    Set colWells = New Collection
    Dim objWellData As clsWellData
    Set objWellData = objFacade.GetWellData()
    
    For Each objUser In objUsers
        Set colWells = GetUserWells(objUser.UserID)
        objUser.SetDefaultPermissions
        objUser.SetDefaultWellPermissions colWells
        objSecMngr.SaveOrUpdateUser objUser
        objSecMngr.SaveUserPermissions objUser
    Next objUser
    
End Sub

Public Function IsNeedUpdate(ByVal ConnectionString) As Boolean
    
    IsNeedUpdate = True
    
    Dim adc As ADODB.Connection
    Set adc = New ADODB.Connection
    adc.Open ConnectionString
    
    Dim strSQL As String
    strSQL = "Select * From tblSecurity_user Where  1 = 0"
    Dim adr As ADODB.Recordset
    Set adr = New ADODB.Recordset
    adr.Open strSQL, adc, adOpenStatic, adLockReadOnly
    
    Dim field As ADODB.field
    For Each field In adr.Fields
        If field.Name = "sec_ADUsers" Then
            IsNeedUpdate = False
            Exit For
        End If
    Next field
    
    adr.Close
    Set adr = Nothing
    
    adc.Close
    Set adc = Nothing
    
End Function

Public Function RollbackDatabase(ByVal ConnectionString As String)
    
    Dim objSecMngr As clsSecurityManager
    Set objSecMngr = objFacade.GetSecurityManager()
    objSecMngr.DecryptAllPassword
    
    Dim adc As ADODB.Connection
    Set adc = New ADODB.Connection
    adc.Open ConnectionString
    adc.Execute SQL_RESTORE_USER_TABLE
    adc.Execute SQL_DELETE_DEFAULT_PERMISSION
    adc.Execute SQL_RESTORE_PERMISSION_TABLE
    adc.Execute SQL_ROLLBACK_TBL_ADMIN
    adc.Close
    Set adc = Nothing
    
End Function

Private Function GetUserWells(ByVal UserID As String) As Collection
    
    Dim col As Collection
    Set col = New Collection
    
    Dim adc As ADODB.Connection
    Set adc = New ADODB.Connection
    adc.Open ConnectionString
    
    Dim cmd As ADODB.Command
    Set cmd = New ADODB.Command
    cmd.ActiveConnection = adc
    cmd.CommandText = SQL_GET_USER_WELLS
    cmd.Parameters.Append cmd.CreateParameter("Sec_User", adGUID, adParamInput, 16, UserID)
    
    Dim adr As ADODB.Recordset
    Set adr = New ADODB.Recordset
    adr.Open cmd, , adOpenStatic, adLockOptimistic
    
    If Not (adr.BOF And adr.EOF) Then
        Do While Not adr.EOF
            If Not IsWellPermissionExist(col, Trim$(adr("Well_ID") & "")) Then
                col.Add Trim$(adr("Well_ID") & "")
            Else
                adr.Delete 'remove duplicate security
            End If
            adr.MoveNext
        Loop
    End If
    
    Set GetUserWells = col
    
    adr.Close
    Set adr = Nothing
    Set cmd = Nothing
    adc.Close
    Set adc = Nothing
    
End Function

Private Function IsWellPermissionExist(ByRef Wells As Collection, ByVal WellID As String) As Boolean
    
    If Wells Is Nothing Then
        IsWellPermissionExist = False
        Exit Function
    End If
    
    Dim varWellID As Variant
    For Each varWellID In Wells
        If Trim$(varWellID) = WellID Then
            IsWellPermissionExist = True
            Exit Function
        End If
    Next varWellID
    
    IsWellPermissionExist = False
    
End Function
