VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "User"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit


Private mvarUserID As String
Private mvarUserName As String
Private mvarUserGroup As String
Private mblnIsReadOnly As Boolean

Public Property Let UserID(ByVal Value As String)
    mvarUserID = Value
End Property

Public Property Get UserID() As String
    UserID = mvarUserID
End Property

Public Property Let UserName(ByVal Value As String)
    mvarUserName = Value
End Property

Public Property Get UserName() As String
    UserName = mvarUserName
End Property

Public Property Let UserGroup(ByVal Value As String)
    mvarUserGroup = Value
End Property

Public Property Get UserGroup() As String
    UserGroup = mvarUserGroup
End Property

Public Property Get IsReadOnly() As Boolean
    IsReadOnly = mblnIsReadOnly
End Property

Public Property Let IsReadOnly(ByVal Value As Boolean)
    mblnIsReadOnly = Value
End Property
