VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsLoginCol"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Private Const ERROR_BASE As Long = 50000
Private Const ERROR_SOURCE As String = "LoginCol"

'local variable to hold collection
Private mcol As Collection

Public Function Add(ByRef User As clsLogin, Optional sKey As String) As clsLogin
    
    Dim objUser As clsLogin
    For Each objUser In mcol
        If Trim$(UCase$(objUser.User)) = Trim$(UCase$(User.User)) Then
            Err.Raise vbObjectError + ERROR_BASE + 100, "LoginCol", "User '" + User.User + "' is already exist."
        End If
    Next objUser
    
    'set the properties passed into the method
    If Len(sKey) = 0 Then
        mcol.Add User
    Else
        mcol.Add User, sKey
    End If

    'return the object created
    Set Add = User

End Function

Public Property Get Item(vntIndexKey As Variant) As clsLogin
    'used when referencing an element in the collection
    'vntIndexKey contains either the Index or Key to the collection,
    'this is why it is declared as a Variant
    'Syntax: Set foo = x.Item(xyz) or Set foo = x.Item(5)
    Set Item = mcol(vntIndexKey)
End Property

Public Property Get Count() As Long
    'used when retrieving the number of elements in the
    'collection. Syntax: Debug.Print x.Count
    Count = mcol.Count
End Property

Public Sub Remove(vntIndexKey As Variant)
    'used when removing an element from the collection
    'vntIndexKey contains either the Index or Key, which is why
    'it is declared as a Variant
    'Syntax: x.Remove(xyz)


    mcol.Remove vntIndexKey
End Sub

Public Property Get NewEnum() As IUnknown
Attribute NewEnum.VB_UserMemId = -4
Attribute NewEnum.VB_MemberFlags = "440"
    'this property allows you to enumerate
    'this collection with the For...Each syntax
    Set NewEnum = mcol.[_NewEnum]
End Property

Private Sub Class_Initialize()
    'creates the collection when this class is created
    Set mcol = New Collection
End Sub

Private Sub Class_Terminate()
    'destroys collection when this class is terminated
    Set mcol = Nothing
End Sub

Public Function IsDirty() As Boolean
    
    IsDirty = False
    
    Dim objUser As clsLogin
    For Each objUser In mcol
        If objUser.IsDirty Then
            IsDirty = True
            Exit Function
        End If
    Next objUser
    
End Function

Public Function GetUserByName(ByVal UserName As String) As clsLogin
    
    Dim objUser As clsLogin
    For Each objUser In mcol
        If Trim$(UCase$(objUser.User)) = Trim$(UCase$(UserName)) Then
            Set GetUserByName = objUser
            Exit Function
        End If
    Next objUser
    
End Function
