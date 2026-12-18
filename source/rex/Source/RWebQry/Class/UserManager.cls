VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "UserManager"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit
'

Public Function GetUserByName(ByVal UserName As String, ByVal Password As String) As User
    
    Dim strSQL As String
    strSQL = "Select * from tblSecurity_User " & _
        "Where sec_UserName = '" & Replace(Trim$(UserName), "'", "''") & "' " '& _
        '"And sec_Password = '" & Replace(Trim$(Password), "'", "''") & "'"
            
    Dim adr As ADODB.Recordset
    Set adr = New ADODB.Recordset
    adr.CursorLocation = adUseClient
    adr.Open strSQL, SQLConnection, adOpenStatic, adLockReadOnly
    
    If adr.EOF Then
                
        GoTo ExitFunction
        
    End If
    
    Set GetUserByName = MakeUserFromRecordset(adr)
            
ExitFunction:
    
    If Not adr Is Nothing Then
    
        If Not adr.State <> adStateClosed Then
            adr.Close
        End If
        Set adr = Nothing
        
    End If
    
End Function

Public Function GetUserByID(ByVal UserID As String) As User
    
    Dim strSQL As String
    strSQL = "Select * from tblSecurity_User " & _
        "Where sec_User = '" & Replace(Trim$(UserID), "'", "''") & "'"
            
    Dim adr As ADODB.Recordset
    Set adr = New ADODB.Recordset
    adr.CursorLocation = adUseClient
    adr.Open strSQL, SQLConnection, adOpenStatic, adLockReadOnly
    
    If adr.EOF Then
                
        GoTo ExitFunction
        
    End If
    
    Set GetUserByID = MakeUserFromRecordset(adr)
            
ExitFunction:
    
    If Not adr Is Nothing Then
    
        If Not adr.State <> adStateClosed Then
            adr.Close
        End If
        Set adr = Nothing
        
    End If
    
End Function

Private Function MakeUserFromRecordset(ByRef Data As Recordset) As User

    Dim objUser As User
    Set objUser = New User
    
    With objUser
        .UserGroup = Trim$(Data("sec_Type") & "")
        .UserID = Trim$(Data("sec_User") & "")
        .UserName = Trim$(Data("sec_UserName") & "")
        If Not IsNull(Data("sec_Access")) Then
            .IsReadOnly = ((CLng(Data("sec_Access")) And USER_PERMISSION_REX) <> USER_PERMISSION_REX)
        Else
            .IsReadOnly = True
        End If
    End With
    
    Set MakeUserFromRecordset = objUser
    
End Function
