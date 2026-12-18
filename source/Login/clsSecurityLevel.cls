VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsSecurityLevel"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Public Enum SecurityLevel
    Admin = 1
    Operations = 2
    Wellsite = 3
    General = 4
    DemoUser = 9
End Enum

Private menmSecurityLevel As SecurityLevel
Private mstrLevelName As String
Private mintLevel As Integer
'Private mlngAccessBitMask As Long
Private mintReadAccessMask As Integer
Private mintWriteAccessMask As Integer
Private mlngUserAccessMask As Long
'

Public Property Get SecurityLevel() As SecurityLevel
    SecurityLevel = menmSecurityLevel
End Property

'TODO: How to enable OPS to security
Public Property Let SecurityLevel(ByVal Value As SecurityLevel)
    
    menmSecurityLevel = Value
    Select Case menmSecurityLevel
        Case 1:
            mstrLevelName = "ADMIN"
            If IsExpress Then
              mintReadAccessMask = &H2613
            Else
              mintReadAccessMask = &H2FFF
            End If
            mintWriteAccessMask = &H2000
            mlngUserAccessMask = &H1
        Case 2:
            mstrLevelName = "OPS"
            If IsExpress Then
              mintReadAccessMask = &H5613
              mintWriteAccessMask = &H5613
            Else
              'Standard Ops
              mintReadAccessMask = &H5FFF
              mintWriteAccessMask = &H5FFF
            End If
            mlngUserAccessMask = &H6FE
        Case 3:
            mstrLevelName = "WELL SITE"
            If IsExpress Then
              mintReadAccessMask = &H5613
              mintWriteAccessMask = &H5613
            Else
              mintReadAccessMask = &H4FFF
              mintWriteAccessMask = &H4FFF
            End If
            mlngUserAccessMask = &HFC
        Case 4:
            mstrLevelName = "GENERAL"
            If IsExpress Then
              mintReadAccessMask = &H2613
            Else
              mintReadAccessMask = &HFFF
            End If
            mintWriteAccessMask = &H0
            mlngUserAccessMask = &HA4
        Case 9:
            '5.11.4: Not used?
            mstrLevelName = "DEMO USER"
            mintReadAccessMask = &H5FFF
            mintWriteAccessMask = &H0
            mlngUserAccessMask = &H6FE
    End Select
    
End Property

Public Property Get LevelName() As String
    LevelName = mstrLevelName
End Property

'Friend Property Get AccessBitMask() As Long
'    AccessBitMask = mlngAccessBitMask
'End Property

Public Function CanRead(ByRef Module As clsModule) As Boolean
    CanRead = ((mintReadAccessMask And Module.ModuleId) > 0)
End Function

Public Function CanWrite(ByRef Module As clsModule) As Boolean
    CanWrite = ((mintWriteAccessMask And Module.ModuleId) > 0)
End Function

Public Function CanAccess(ByRef UserPermission As clsUserPermission) As Boolean
    CanAccess = ((mlngUserAccessMask And UserPermission.UserPermissionId) > 0)
End Function
