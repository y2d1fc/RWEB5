VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsSecurityFacade"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Private Const ERROR_BASE As Long = 60000
Private Const ERROR_SOURCE As String = "SecurityFacade"

Private blnIsInitialized As Boolean
'

#If PE Then

Public Event FormClosed(ActionOK As Boolean, ActionApply As Boolean)

#End If

Public Sub Init(ByVal ConnectionString As String, Optional ByVal WellId As String, Optional ByVal UserID As String)

    Database.ConnectionString = ConnectionString
    Database.CloseConnection
    Set objEncryption = New clsEncryption
    blnIsInitialized = True
    
End Sub

Public Property Get ConnectionString() As String
    ConnectionString = Database.ConnectionString
End Property

Public Property Let ReportFolder(ByVal Value As String)

    gstrReportFolder = Trim$(Value)
    If Right$(gstrReportFolder, 1) <> "\" Then
        gstrReportFolder = gstrReportFolder & "\"
    End If
    
End Property

Public Property Get ReportFolder() As String
    ReportFolder = gstrReportFolder
End Property

Public Property Let RWebVersion(ByVal Value As String)
    gstrRWebVersion = Value
End Property

Public Property Get RWebVersion() As String
    RWebVersion = gstrRWebVersion
End Property

Public Sub ShowWellSecurityDialog()
    
    On Error GoTo ErrorHandler
    
    CheckInitialization
    ValidateUserCheckSum
    Dim frm As frmWellModuleSecurity
    Set frm = New frmWellModuleSecurity
    frm.Show vbModal
    
#If PE Then
    RaiseEvent FormClosed(frm.FormResultOK, frm.FormResultApply)
#End If
    
    Exit Sub
    
ErrorHandler:
    
    MsgBox Err.Description, vbCritical
    
End Sub

Public Function GetSecurityManager() As clsSecurityManager
    
    CheckInitialization
    Dim obj As clsSecurityManager
    Set obj = New clsSecurityManager
    Set GetSecurityManager = obj
    
End Function

Public Function GetWellData() As clsWellData
    
    CheckInitialization
    Dim obj As clsWellData
    Set obj = New clsWellData
    Set GetWellData = obj
    
End Function

Public Function Login(Optional ByVal LastUser As String) As clsLogin
    
    CheckInitialization
    
    Dim objUser As clsLogin
    Set objUser = New clsLogin
    objUser.User = LastUser
    objUser.Login
    
    If objUser.LoginSucceeded Then
        Set Login = objUser
    Else
        Err.Raise vbObjectError + ERROR_BASE + 200, ERROR_SOURCE, objUser.ErrorMsg
    End If

End Function

Private Sub CheckInitialization()
    
    If Not blnIsInitialized Then
        Err.Raise vbObjectError + ERROR_BASE + 100, ERROR_SOURCE, "Object has not been initialized."
    End If
    
End Sub

Private Sub ValidateUserCheckSum()
    
    Dim objSecMngr As clsSecurityManager
    Set objSecMngr = New clsSecurityManager
    
    Dim objUsers As clsLoginCol
    Set objUsers = objSecMngr.GetAllUsers()
    
    Dim objUser As clsLogin, blnIsDataCorrupted As Boolean, intResponse As VbMsgBoxResult, strUserName As String
    For Each objUser In objUsers
        blnIsDataCorrupted = False
        blnIsDataCorrupted = objUser.IsDataCorrupted()
        
        If Not blnIsDataCorrupted Then
            blnIsDataCorrupted = Not objSecMngr.AreAllWellPermissionsCheckSumCorrect(objUser)
        End If
        
        If blnIsDataCorrupted Then
            strUserName = objUser.User
            intResponse = MsgBox("Security Exception:" & vbNewLine & _
                "The following user account has had it's settings tampered with. Would you like to delete this account: " & strUserName & "?", _
                vbQuestion + vbOKCancel)
            If vbOK = intResponse Then
                objSecMngr.DeleteUser objUser
            Else
                Err.Raise vbObjectError + ERROR_BASE + 300, ERROR_SOURCE, "Operation has been cancelled by user."
            End If
        End If
    Next objUser
    
    Set objUsers = Nothing
    
    If objSecMngr.AnyDuplicatePermissions() Then
        If vbOK = MsgBox("Security Exception:" & vbNewLine & _
            "Duplicate permissions found in database. Clean up?", _
            vbQuestion + vbOKCancel) Then
            objSecMngr.CleanUpDuplicatePermissions
        Else
            Err.Raise vbObjectError + ERROR_BASE + 300, ERROR_SOURCE, "Operation has been cancelled by user."
        End If
    End If
    
    Set objSecMngr = Nothing
    
End Sub
