VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsSecurityLevelCol"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Private mcolSecurityLevel As Collection

Public Property Get Item(vntIndexKey As Variant) As clsSecurityLevel
    Set Item = mcolSecurityLevel(UCase$(Trim$(vntIndexKey)))
End Property

Public Property Get Count() As Long
    'used when retrieving the number of elements in the
    'collection. Syntax: Debug.Print x.Count
    Count = mcolSecurityLevel.Count
End Property

Public Property Get NewEnum() As IUnknown
Attribute NewEnum.VB_UserMemId = -4
Attribute NewEnum.VB_MemberFlags = "40"
    'this property allows you to enumerate
    'this collection with the For...Each syntax
    Set NewEnum = mcolSecurityLevel.[_NewEnum]
End Property

Private Sub Class_Initialize()
    
    'creates the collection when this class is created
    Set mcolSecurityLevel = New Collection
    
    AddSecurityLevel Admin
    AddSecurityLevel Operations
    AddSecurityLevel Wellsite
    AddSecurityLevel General
            
End Sub

Private Sub Class_Terminate()
    
    'destroys collection when this class is terminated
    Set mcolSecurityLevel = Nothing
    
End Sub

Private Sub AddSecurityLevel(ByVal SecurityLevel As SecurityLevel)
    
    Dim objSecLevel As clsSecurityLevel
    Set objSecLevel = CreateSecurityLevel(SecurityLevel)
    mcolSecurityLevel.Add objSecLevel, objSecLevel.LevelName
    
End Sub

'Abstract   : Create one instance of clsModule for given Id and name.
Private Function CreateSecurityLevel(ByVal SecurityLevel As SecurityLevel) As clsSecurityLevel
    
    Dim objSecLevel As clsSecurityLevel
    Set objSecLevel = New clsSecurityLevel
    objSecLevel.SecurityLevel = SecurityLevel
    
    'return
    Set CreateSecurityLevel = objSecLevel
    
End Function

