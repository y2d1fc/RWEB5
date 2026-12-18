VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsUserPermissionCol"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Private mcolUserPermission As Collection

Public Property Get Item(vntIndexKey As Variant) As clsUserPermission
    Set Item = mcolUserPermission(vntIndexKey)
End Property

Public Property Get Count() As Long
    'used when retrieving the number of elements in the
    'collection. Syntax: Debug.Print x.Count
    Count = mcolUserPermission.Count
End Property

Public Property Get NewEnum() As IUnknown
Attribute NewEnum.VB_UserMemId = -4
Attribute NewEnum.VB_MemberFlags = "40"
    'this property allows you to enumerate
    'this collection with the For...Each syntax
    Set NewEnum = mcolUserPermission.[_NewEnum]
End Property


Private Sub Class_Initialize()
    
    'creates the collection when this class is created
    Set mcolUserPermission = New Collection
    AddUserPermission CreateUserPermission(AdminMenu, "Admin Menu")
    AddUserPermission CreateUserPermission(Lookups, "Lookups")
    AddUserPermission CreateUserPermission(REXAccess, "REX Access")
    AddUserPermission CreateUserPermission(REXTemplateSave, "REX Template Save")
    AddUserPermission CreateUserPermission(PressureTemplateSave, "Pressure View Save")
    AddUserPermission CreateUserPermission(FWR, "Final Well Reports")
    AddUserPermission CreateUserPermission(FWRTemplateSave, "FWR Template Save")
    AddUserPermission CreateUserPermission(LessonsReport, "Lessons Report")
   ' AddUserPermission CreateUserPermission(WirelineMetrics, "Wireline Metrics")
    AddUserPermission CreateUserPermission(AddNewWell, "Add New Well")
    AddUserPermission CreateUserPermission(DeleteWell, "Delete Well")
            
End Sub

Private Sub Class_Terminate()
    
    'destroys collection when this class is terminated
    Set mcolUserPermission = Nothing
    
End Sub

'Abstract   : Create one instance of clsUserPermission for given Id and name.
Private Function CreateUserPermission(ByVal UserPermissionId As UserPermission, ByVal UserPermissionName As String) As clsUserPermission
    
    Dim objUserPermission As clsUserPermission
    Set objUserPermission = New clsUserPermission
    objUserPermission.UserPermissionId = UserPermissionId
    objUserPermission.UserPermissionName = UserPermissionName
    
    'return
    Set CreateUserPermission = objUserPermission
    
End Function

Private Sub AddUserPermission(ByRef UserPermission As clsUserPermission)
    
    mcolUserPermission.Add UserPermission, UserPermission.UserPermissionName
    
End Sub

Public Function GetUserPermission(ByVal UserPermission As UserPermission) As clsUserPermission
    
    Dim objUserPermission As clsUserPermission
    For Each objUserPermission In mcolUserPermission
        If objUserPermission.UserPermissionId = UserPermission Then
            Set GetUserPermission = objUserPermission
        End If
    Next objUserPermission
    
End Function

