VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsADUser"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
'Abstract   : Represents an Active Directory user.
'Author     : Dany Irawan

Option Explicit

Private Const ERROR_BASE As Long = 40000
Private Const ERROR_SOURCE As String = "ADUser"
Private Const DELIMITER As String = "\"

Private mstrPDC As String
Private mstrUserName As String

Public Property Get UserName() As String
    UserName = mstrUserName
End Property

Public Property Let UserName(ByVal Value As String)

    If Trim$(Value) = "" Then
        Err.Raise vbObjectError + ERROR_BASE + 100, ERROR_SOURCE, "User name cannot be empty."
    End If
    ValidateInput Value
    mstrUserName = Trim$(Value)
    
End Property

Public Property Get PDC() As String
    PDC = mstrPDC
End Property

Public Property Let PDC(ByVal Value As String)

    If Trim$(Value) = "" Then
        Err.Raise vbObjectError + ERROR_BASE + 100, ERROR_SOURCE, "Domain name cannot be empty."
    End If
    ValidateInput Value
    mstrPDC = Trim$(Value)
    
End Property

Public Sub Init(ByVal UserInfo As String)
    
    Dim strUserInfo() As String
    strUserInfo = Split(UserInfo, DELIMITER)
    mstrPDC = strUserInfo(0)
    mstrUserName = strUserInfo(1)
    
End Sub

Public Function ToString() As String
    ToString = mstrPDC + DELIMITER + mstrUserName
End Function

'TODO: validate illegal characters like '\', etc..
Private Sub ValidateInput(ByVal InputString As String)
    
End Sub
