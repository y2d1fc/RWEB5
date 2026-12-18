Attribute VB_Name = "DBUpdateTo5_11"
Option Explicit

Private Const SQL_ALTER_USER_TABLE As String = "Alter Table tblSecurity_user Add sec_ADUsers NTEXT NULL, sec_Access INT NULL, sec_RowCheckSum INT NULL"
Private Const SQL_ALTER_PERMISSION_TABLE As String = "Alter Table Well_User_Sec Add Read_Access INT NULL, Write_Access INT NULL, RowCheckSum INT NULL"
Private Const SQL_RESTORE_USER_TABLE As String = "Alter Table tblSecurity_user Drop Column sec_ADUsers, sec_Access, sec_RowCheckSum"
Private Const SQL_RESTORE_PERMISSION_TABLE As String = "Alter Table Well_User_Sec Drop Column Read_Access, Write_Access, RowCheckSum"
Private Const SQL_DELETE_DEFAULT_PERMISSION As String = "Delete From Well_User_Sec Where Well_ID Is NULL"
Private Const SQL_GET_USER_WELLS As String = "Select * from Well_User_Sec Where Sec_User = ?"
Private Const SQL_UPDATE_TBL_ADMIN As String = "Update tblAdmin Set DBVer_Minor = 11, DBVer_Build = 0 Where DBVer_Minor = 10"
Private Const SQL_ROLLBACK_TBL_ADMIN As String = "Update tblAdmin Set DBVer_Minor = 10, DBVer_Build = 3"
Private Const SQL_SELECT_ALL_USERS As String = "Select * From tblSecurity_user"
Private Const SQL_SELECT_ALL_WELL_SECURITY  As String = "Select * from Well_User_Sec"
'

Public Sub UpgradeDatabase(ByRef Server As SQLDMO.SQLServer2, ByRef Database As SQLDMO.Database2)

    'Get database version
    Dim ver As Version
    ver = RWEBDBUtility.GetRWEBDatabaseVersion(Database)
    
    If ver.Major = 5 Then
        If ver.Minor = 11 Then
            Err.Raise vbObjectError + 100, "UpgradeDatabase", "Database doesn't need an upgrade."
        End If
    End If
    
    If DMOHelper.IsReplicatedDatabase(Server, Database) Then
        Dim objRepDB As SQLDMO.ReplicationDatabase2
        Set objRepDB = DMOHelper.GetReplicationDatabase2(Server, Database.Name)
        UpgradeReplicatedDatabase objRepDB
    Else
        UpgradeNonReplicatedDatabase Database
    End If
    
    UpdateDatabaseContents Server, Database
    
    modMain.AddToStatus ("-- Upgraded to version 5.11.0 successfully -- ")
End Sub

Public Sub UpgradeReplicatedDatabase(ByRef Database As SQLDMO.ReplicationDatabase2)
    
    'Get reference to tblSecurity_User
    Dim objRepTable As ReplicationTable2
    Set objRepTable = DMOHelper.GetReplicationTable2(Database, "tblSecurity_User")
    
    'Add columns to tblSecurity_User
    If Not DMOHelper.IsColumnExistInReplicationTable(objRepTable, "sec_ADUsers") Then
        DMOHelper.AddReplicationColumn objRepTable, "sec_ADUsers", "NTEXT"
    End If
    If Not DMOHelper.IsColumnExistInReplicationTable(objRepTable, "sec_Access") Then
        DMOHelper.AddReplicationColumn objRepTable, "sec_Access", "INT"
    End If
    If Not DMOHelper.IsColumnExistInReplicationTable(objRepTable, "sec_RowCheckSum") Then
        DMOHelper.AddReplicationColumn objRepTable, "sec_RowCheckSum", "INT"
    End If
    
    'Get reference to Well_User_Sec
    Set objRepTable = DMOHelper.GetReplicationTable2(Database, "Well_User_Sec")
    If Not DMOHelper.IsColumnExistInReplicationTable(objRepTable, "Read_Access") Then
        DMOHelper.AddReplicationColumn objRepTable, "Read_Access", "INT"
    End If
    If Not DMOHelper.IsColumnExistInReplicationTable(objRepTable, "Write_Access") Then
        DMOHelper.AddReplicationColumn objRepTable, "Write_Access", "INT"
    End If
    If Not DMOHelper.IsColumnExistInReplicationTable(objRepTable, "RowCheckSum") Then
        DMOHelper.AddReplicationColumn objRepTable, "RowCheckSum", "INT"
    End If
    
End Sub

Public Sub UpgradeNonReplicatedDatabase(ByRef Database As SQLDMO.Database2)
    
    On Error Resume Next
    Database.ExecuteImmediate SQL_ALTER_USER_TABLE
    Database.ExecuteImmediate SQL_ALTER_PERMISSION_TABLE
    
End Sub

Public Sub UpdateDatabaseContents(ByRef Server As SQLDMO.SQLServer2, ByRef Database As SQLDMO.Database2)
    
    On Error GoTo ErrorHandler
    
    Dim adc As ADODB.Connection
    Set adc = CreateADOConnection(Server, Database)

    Dim objSecFacade As clsSecurityFacade, objSecMngr As clsSecurityManager, objEncryption As clsEncryption
    Set objSecFacade = New clsSecurityFacade
    objSecFacade.Init adc.ConnectionString
    Set objSecMngr = objSecFacade.GetSecurityManager()
    Set objEncryption = New clsEncryption
    
    adc.BeginTrans
    
    Dim adrUsers As ADODB.Recordset
    Set adrUsers = New ADODB.Recordset
    adrUsers.Open SQL_SELECT_ALL_USERS, adc, adOpenStatic, adLockOptimistic
    
    Dim adrWellSec As ADODB.Recordset
    Set adrWellSec = New ADODB.Recordset
    Dim objUser As clsLogin, strSQL As String, objWellPermission As clsModuleAccessCol
    
    Do While Not adrUsers.EOF
    
        Set objUser = objSecMngr.CreateUserObjectByLevel(adrUsers("sec_Level"))
        PopulateUserObject objUser, adrUsers
        
        'Encrypt password, set default user access, and update check sum
        adrUsers("sec_Password") = objEncryption.EncryptDecryptSameSize(Trim$(adrUsers("sec_Password") & ""))
        adrUsers("sec_Access") = objUser.UserPermissionAccessCol.GetAccess()
        adrUsers("sec_RowCheckSum") = objUser.CheckSum
        adrUsers.Update
        
        If adrWellSec.State <> adStateClosed Then
            adrWellSec.Close
        End If
        
        strSQL = SQL_SELECT_ALL_WELL_SECURITY + " Where Sec_User = '" + adrUsers("sec_User") + "'"
        adrWellSec.Open strSQL, adc, adOpenStatic, adLockOptimistic
        
        Do While Not adrWellSec.EOF
            Set objWellPermission = New clsModuleAccessCol
            objWellPermission.User = objUser
            objWellPermission.WellId = adrWellSec("Well_ID")
            objWellPermission.SetDefaultPermissions objUser.SecurityLevel
            
            adrWellSec("Read_Access") = objWellPermission.GetReadAccess()
            adrWellSec("Write_Access") = objWellPermission.GetWriteAccess()
            adrWellSec("RowCheckSum") = objWellPermission.CheckSum
            adrWellSec.Update
            adrWellSec.MoveNext
        Loop
        
        adrUsers.MoveNext
    Loop
    
    'Update REX template
    strSQL = "Update QUERY_TEMPLATES Set INTERNAL = 1 Where QRY_GROUPID = '{74467B74-1193-48A4-AA76-2B6477A175E6}'"
    adc.Execute strSQL
    
    Dim lngRecAffected As Long
    adc.Execute SQL_UPDATE_TBL_ADMIN, lngRecAffected
    
    If lngRecAffected = 0 Then
        Err.Raise vbObjectError + 100, "DBUpdate", "Database is up to date."
    End If
    adc.CommitTrans

    Exit Sub
    
ErrorHandler:
    
    adc.RollbackTrans
    Err.Raise Err.Number, Err.Source, Err.Description
    
End Sub

Private Sub PopulateUserObject(ByRef User As clsLogin, ByRef Data As ADODB.Recordset)
    
    User.UserID = Data("sec_User")
    User.User = Trim$(Data("sec_UserName") & "")
    User.Remarks = Trim$(Data("sec_Remarks") & "")
    User.Password = Trim$(Data("sec_Password") & "")
    User.ActiveDirectoryUser.Init Trim$(Data("sec_ADUsers") & "")
    If Not IsNull(Data("sec_DateCreated")) Then
        User.DateCreated = CDate(Data("sec_DateCreated"))
    End If
        
End Sub

Public Function CreateADOConnection(ByRef Server As SQLDMO.SQLServer2, Database As SQLDMO.Database2) As ADODB.Connection
    
    Dim strConnection As String
    strConnection = DMOHelper.MakeOleDBConnectionString(Server, Database)
    
    Dim adc As ADODB.Connection
    Set adc = New ADODB.Connection
    adc.CommandTimeout = 12000
    adc.Open strConnection
    
    Set CreateADOConnection = adc
    
End Function


