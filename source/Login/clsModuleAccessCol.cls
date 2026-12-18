VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsModuleAccessCol"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
'TODO: we have circular reference here to clsLogin, find a workaround...

'Class      : clsModuleAccessCol
'Abstract   : Represents permissions for a user in one well.
'Author     : Dany Irawan

Option Explicit

Public Enum AggregateAccessStatus
    All = -1
    Mixed = 2
    None = 0
End Enum

Private Const ERROR_SOURCE = "ModuleAccessCol"
Private Const ERROR_BASE = 60000

Private mcolModuleAccess As Collection
Private mstrUserID As String
Private mstrWellID As String
Private mobjUser As clsLogin
Private mblnIsDefault As Boolean
Private mstrWellName As String   'This is required so permissions can be sorted by well
'

Private Sub Class_Initialize()
    
    mblnIsDefault = True
    Set mcolModuleAccess = New Collection
    
    Dim objModuleCol As clsModuleCol
    Set objModuleCol = New clsModuleCol
    
    Dim objModule As clsModule
    For Each objModule In objModuleCol
        mcolModuleAccess.Add CreateModuleAccess(objModule), objModule.ModuleName
    Next objModule
    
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

Public Property Get WellID() As String
    WellID = mstrWellID
End Property

Public Property Let WellID(ByVal Value As String)
    mstrWellID = Value
End Property

Public Property Get WellName() As String
   WellName = mstrWellName
End Property

Public Property Let WellName(ByVal Value As String)
   mstrWellName = Value
End Property

Public Property Get Item(vntIndexKey As Variant) As clsModuleAccess
    Set Item = mcolModuleAccess(vntIndexKey)
End Property

Public Property Get Count() As Long
    'used when retrieving the number of elements in the
    'collection. Syntax: Debug.Print x.Count
    Count = mcolModuleAccess.Count
End Property

Public Property Get CheckSum() As Long
    
    Dim strTemp As String
    strTemp = Trim$(mstrWellID) + _
        Trim$(User.UserID) + _
        CStr(GetReadAccess) + _
        CStr(GetWriteAccess)
    CheckSum = objEncryption.CalculateCheckSum(strTemp)
    
End Property

Public Property Get NewEnum() As IUnknown
Attribute NewEnum.VB_UserMemId = -4
Attribute NewEnum.VB_MemberFlags = "40"
    'this property allows you to enumerate
    'this collection with the For...Each syntax
    Set NewEnum = mcolModuleAccess.[_NewEnum]
End Property

Friend Property Get IsDefault() As Boolean
   IsDefault = mblnIsDefault
End Property

Public Function GetAggregateReadAccess() As AggregateAccessStatus
    
    Dim objModuleAccess As clsModuleAccess, i As Long, lngAccessibleModule As Long
    For Each objModuleAccess In mcolModuleAccess
        If mobjUser.SecurityLevel.CanRead(objModuleAccess.Module) Then
            lngAccessibleModule = lngAccessibleModule + 1
            If objModuleAccess.ReadAccess Then
                i = i + 1
            End If
        End If
    Next objModuleAccess
    
    GetAggregateReadAccess = Utility.GetAggregateStatus(lngAccessibleModule, i)
    
End Function

Public Function GetAggregateWriteAccess() As AggregateAccessStatus
    
    Dim objModuleAccess As clsModuleAccess, i As Long, lngAccessibleModule As Long
    For Each objModuleAccess In mcolModuleAccess
        If mobjUser.SecurityLevel.CanWrite(objModuleAccess.Module) Then
            lngAccessibleModule = lngAccessibleModule + 1
            If objModuleAccess.WriteAccess Then
                i = i + 1
            End If
        End If
    Next objModuleAccess
    
    GetAggregateWriteAccess = Utility.GetAggregateStatus(lngAccessibleModule, i)
    
End Function

Public Sub SetAggregateReadAccess(ByVal Access As Boolean)
    
    Dim objModuleAccess As clsModuleAccess
    For Each objModuleAccess In mcolModuleAccess
        If mobjUser.SecurityLevel.CanRead(objModuleAccess.Module) Then
            'Admin should always have access to security
            If Not IsSecurityRevokedForAdmin(objModuleAccess, Access) Then
                objModuleAccess.ReadAccess = Access
            End If
        End If
    Next objModuleAccess
    
End Sub

Public Sub SetAggregateWriteAccess(ByVal Access As Boolean)
    
    Dim objModuleAccess As clsModuleAccess
    For Each objModuleAccess In mcolModuleAccess
        If mobjUser.SecurityLevel.CanWrite(objModuleAccess.Module) Then
            If Not IsSecurityRevokedForAdmin(objModuleAccess, Access) Then
                objModuleAccess.WriteAccess = Access
            End If
        End If
    Next objModuleAccess
    
End Sub

Public Function GetModuleReadAccess(ByRef Module As clsModule) As Boolean

    Dim objModuleAccess As clsModuleAccess
    For Each objModuleAccess In mcolModuleAccess
        If objModuleAccess.Module.ModuleId = Module.ModuleId Then
            GetModuleReadAccess = objModuleAccess.ReadAccess
            Exit Function
        End If
    Next objModuleAccess
    
End Function

Public Function GetModuleWriteAccess(ByRef Module As clsModule) As Boolean

    Dim objModuleAccess As clsModuleAccess
    For Each objModuleAccess In mcolModuleAccess
        If objModuleAccess.Module.ModuleId = Module.ModuleId Then
            GetModuleWriteAccess = objModuleAccess.WriteAccess
            Exit Function
        End If
    Next objModuleAccess
    
End Function

Public Sub SetModuleReadAccess(ByRef Module As clsModule, ByVal Access As Boolean)
    
    Dim objModuleAccess As clsModuleAccess
    For Each objModuleAccess In mcolModuleAccess
        If objModuleAccess.Module.ModuleId = Module.ModuleId Then
            If IsSecurityRevokedForAdmin(objModuleAccess, Access) Then
                Err.Raise vbObjectError + ERROR_BASE + 100, ERROR_SOURCE, "You can't remove security access from an ADMIN."
            End If
            objModuleAccess.ReadAccess = Access
        End If
    Next objModuleAccess
    
End Sub

Public Sub SetModuleWriteAccess(ByRef Module As clsModule, ByVal Access As Boolean)

    Dim objModuleAccess As clsModuleAccess
    For Each objModuleAccess In mcolModuleAccess
        If objModuleAccess.Module.ModuleId = Module.ModuleId Then
            If IsSecurityRevokedForAdmin(objModuleAccess, Access) Then
                Err.Raise vbObjectError + ERROR_BASE + 100, ERROR_SOURCE, "You can't remove security access from an ADMIN."
            End If
            objModuleAccess.WriteAccess = Access
        End If
    Next objModuleAccess
    
End Sub

'Abstract   : Get bitwise representation of read access (in a long variable) for each module.
Public Function GetReadAccess() As Long
    
    Dim objModuleAccess As clsModuleAccess
    For Each objModuleAccess In mcolModuleAccess
        GetReadAccess = GetReadAccess + IIf(objModuleAccess.ReadAccess, objModuleAccess.Module.ModuleId, 0)
    Next objModuleAccess
    
End Function

'Abstract   : Get bitwise representation of write access (in a long variable) for each module.
Public Function GetWriteAccess() As Long
    
    Dim objModuleAccess As clsModuleAccess
    For Each objModuleAccess In mcolModuleAccess
        GetWriteAccess = GetWriteAccess + IIf(objModuleAccess.WriteAccess, objModuleAccess.Module.ModuleId, 0)
    Next objModuleAccess
    
End Function

'Abstract   : Set read access for each module using bit wise flags.
Public Sub SetReadAccess(ByVal ReadAccess As Long)
    
    Dim objModuleAccess As clsModuleAccess
    For Each objModuleAccess In mcolModuleAccess
        If User.SecurityLevel.CanRead(objModuleAccess.Module) Then
            objModuleAccess.ReadAccess = IIf((ReadAccess And objModuleAccess.Module.ModuleId) = objModuleAccess.Module.ModuleId, True, False)
        End If
    Next objModuleAccess
    
End Sub

'Abstract   : Set write access for each module using bit wise flags.
Public Sub SetWriteAccess(ByVal WriteAccess As Long)
    
    Dim objModuleAccess As clsModuleAccess
    For Each objModuleAccess In mcolModuleAccess
        If User.SecurityLevel.CanWrite(objModuleAccess.Module) Then
            objModuleAccess.WriteAccess = IIf((WriteAccess And objModuleAccess.Module.ModuleId) = objModuleAccess.Module.ModuleId, True, False)
        End If
    Next objModuleAccess
    
End Sub

Public Function IsDirty() As Boolean
    
    IsDirty = False
    
    Dim objModuleAccess As clsModuleAccess
    For Each objModuleAccess In mcolModuleAccess
        If objModuleAccess.IsDirty Then
            IsDirty = True
            Exit Function
        End If
    Next objModuleAccess

End Function

'Abstract   : Return a new instance of clsModuleAccess
Private Function CreateModuleAccess(ByRef Module As clsModule) As clsModuleAccess
    
    Dim objModuleAccess As clsModuleAccess
    Set objModuleAccess = New clsModuleAccess
    Set objModuleAccess.Module = Module
    objModuleAccess.ReadAccess = False
    objModuleAccess.WriteAccess = False
    
    Set CreateModuleAccess = objModuleAccess
    
End Function

Public Sub SetDefaultPermissions(ByRef SecurityLevel As clsSecurityLevel)
    
    Dim objModuleAccess As clsModuleAccess
    For Each objModuleAccess In mcolModuleAccess
        If Not SecurityLevel Is Nothing Then
            objModuleAccess.ReadAccess = SecurityLevel.CanRead(objModuleAccess.Module)
            objModuleAccess.WriteAccess = SecurityLevel.CanWrite(objModuleAccess.Module)
        Else
            objModuleAccess.ReadAccess = False
            objModuleAccess.WriteAccess = False
        End If
    Next objModuleAccess
    
End Sub

Private Function IsSecurityRevokedForAdmin(ByRef ModuleAccess As clsModuleAccess, ByVal Access As Boolean) As Boolean
    
    IsSecurityRevokedForAdmin = False
    
    If Access = True Then
        Exit Function
    End If
    
    If mobjUser.SecurityLevel.SecurityLevel = Admin Then
        If Access = False Then
            If ModuleAccess.Module.ModuleId = Security Then
                IsSecurityRevokedForAdmin = True
            End If
        End If
    End If
    
End Function

Private Sub Class_Terminate()

    Set mcolModuleAccess = Nothing
    Set mobjUser = Nothing
    
End Sub
