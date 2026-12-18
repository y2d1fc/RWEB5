VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsUserPermissionAccess"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Private mobjUserPermission As clsUserPermission
Private mblnHasAccess As Boolean
'

Public Property Get UserPermission() As clsUserPermission
    Set UserPermission = mobjUserPermission
End Property

Public Property Set UserPermission(ByRef Value As clsUserPermission)
    Set mobjUserPermission = Value
End Property

Public Property Let UserPermission(ByRef Value As clsUserPermission)
    Set mobjUserPermission = Value
End Property

Public Property Get HasAccess() As Boolean
    HasAccess = mblnHasAccess
End Property

Public Property Let HasAccess(ByVal Value As Boolean)
    mblnHasAccess = Value
End Property

