VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsUserPermissionAccesCol"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Private mcolPermissions As Collection
Private mobjUser As clsLogin
Private checkSumPermission As Long

Private Sub Class_Initialize()
    
    Set mcolPermissions = New Collection
    
    Dim objUserPermissionCol As clsUserPermissionCol
    Set objUserPermissionCol = New clsUserPermissionCol
    
    Dim obj As clsUserPermission, objUserPermissionAccess As clsUserPermissionAccess
    For Each obj In objUserPermissionCol
        Set objUserPermissionAccess = New clsUserPermissionAccess
        objUserPermissionAccess.HasAccess = False
        objUserPermissionAccess.UserPermission = obj
        mcolPermissions.Add objUserPermissionAccess, objUserPermissionAccess.UserPermission.UserPermissionName
    Next obj
    
End Sub

Public Property Get User() As clsLogin
    Set User = mobjUser
End Property

Public Property Let User(ByRef User As clsLogin)
    Set mobjUser = User
End Property

Public Property Set User(ByRef User As clsLogin)
    Set mobjUser = User
End Property

Public Property Get Item(vntIndexKey As Variant) As clsUserPermissionAccess
    Set Item = mcolPermissions(vntIndexKey)
End Property

Public Property Get Count() As Long
    'used when retrieving the number of elements in the
    'collection. Syntax: Debug.Print x.Count
    Count = mcolPermissions.Count
End Property

Public Property Get NewEnum() As IUnknown
Attribute NewEnum.VB_UserMemId = -4
Attribute NewEnum.VB_MemberFlags = "40"
    'this property allows you to enumerate
    'this collection with the For...Each syntax
    Set NewEnum = mcolPermissions.[_NewEnum]
End Property

Public Sub SetAccess(ByVal Access As Long)
    
    Dim obj As clsUserPermissionAccess
    checkSumPermission = 0
    For Each obj In mcolPermissions
        obj.HasAccess = False
        If mobjUser.SecurityLevel.CanAccess(obj.UserPermission) Then
            obj.HasAccess = IIf((Access And obj.UserPermission.UserPermissionId) = obj.UserPermission.UserPermissionId, True, False)
        End If
        checkSumPermission = checkSumPermission + IIf((Access And obj.UserPermission.UserPermissionId) = obj.UserPermission.UserPermissionId, obj.UserPermission.UserPermissionId, 0)
    Next obj

End Sub

Public Function GetAccess() As Long

    Dim obj As clsUserPermissionAccess
    checkSumPermission = 0
    For Each obj In mcolPermissions
        If mobjUser.SecurityLevel.CanAccess(obj.UserPermission) Then
            GetAccess = GetAccess + IIf(obj.HasAccess, obj.UserPermission.UserPermissionId, 0)
        End If
        checkSumPermission = checkSumPermission + IIf((obj.HasAccess And obj.UserPermission.UserPermissionId) = obj.UserPermission.UserPermissionId, obj.UserPermission.UserPermissionId, 0)
    Next obj
    
End Function

Public Function GetCheckSumPermission() As Long
  GetCheckSumPermission = checkSumPermission
End Function

Public Function GetUserPermissionAccess(ByVal UserPermission As UserPermission) As Boolean
    
    Dim obj As clsUserPermissionAccess
    For Each obj In mcolPermissions
        If obj.UserPermission.UserPermissionId = UserPermission Then
            GetUserPermissionAccess = obj.HasAccess
            Exit Function
        End If
    Next obj
    
End Function

Private Sub Class_Terminate()
    Set mobjUser = Nothing
End Sub
