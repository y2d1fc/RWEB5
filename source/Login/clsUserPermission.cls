VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsUserPermission"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Public Enum UserPermission
    AdminMenu = 1
    Lookups = 2
    REXAccess = 4
    REXTemplateSave = 8
    PressureTemplateSave = 16
    FWR = 32
    FWRTemplateSave = 64
    LessonsReport = 128
    WirelineMetrics = 256
    AddNewWell = 512
    DeleteWell = 1024
End Enum

Private mstrUserPermissionName As String
Private menmUserPermissionId As UserPermission
'

Public Property Get UserPermissionId() As UserPermission
    UserPermissionId = menmUserPermissionId
End Property

Public Property Let UserPermissionId(ByVal Value As UserPermission)
    menmUserPermissionId = Value
End Property

Public Property Get UserPermissionName() As String
    UserPermissionName = mstrUserPermissionName
End Property

Public Property Let UserPermissionName(ByVal Value As String)
    mstrUserPermissionName = Value
End Property
