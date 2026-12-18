VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "AddUser"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Private mUserLevel As Integer
Private mConnectionString As String
Private mErrorNumber As Long
Private mErrorMsg As String


Public Sub AddUser()
    If Not (mUserLevel = 1 Or mUserLevel = 2) Then
        mErrorNumber = 1
        mErrorMsg = "Invalid UserLevel"
        Exit Sub
    Else
        Load frmAddUser
        frmAddUser.ConnectionString = mConnectionString
        frmAddUser.Initialise
        If frmAddUser.ErrorNumber <> 0 Then
            mErrorNumber = frmAddUser.ErrorNumber
            mErrorMsg = frmAddUser.ErrorMsg
        Else
            frmAddUser.Show vbModal
        End If
    End If
 
    Unload frmAddUser
  
End Sub


Public Property Let ConnectionString(ByVal vNewValue As String)
    mConnectionString = vNewValue
End Property


Public Property Let UserLevel(ByVal vNewValue As Integer)
    mUserLevel = vNewValue
End Property


Public Property Get ErrorMsg() As String
    ErrorMsg = mErrorMsg
End Property


Public Property Get ErrorNumber() As Integer
    ErrorNumber = mErrorNumber
End Property


Private Sub Class_Initialize()
    mUserLevel = 0
    mConnectionString = ""
    mErrorNumber = 0
    mErrorMsg = ""
End Sub
