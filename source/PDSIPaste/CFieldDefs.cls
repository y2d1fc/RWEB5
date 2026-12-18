VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CFieldDefs"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Collection" ,"CFieldDef"
Attribute VB_Ext_KEY = "Member0" ,"CFieldDef"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Option Explicit

'local variable to hold collection
Private mCol As Collection

Public Function AddItem(objNewMember As CFieldDef, Optional sKey As String)
   If Len(sKey) = 0 Then
      mCol.Add objNewMember
   Else
      mCol.Add objNewMember, sKey
   End If
End Function

Public Function Add(Heading As String, AltUnitName As String, UnitName As String, IsBoolean As Boolean, MaxTextLen As Long, HasUOM As Boolean, IsText As Boolean, IsDate As Boolean, MapColumnNo As Long, FriendlyName As String, DataName As String, Optional sKey As String) As CFieldDef
    'create a new object
    Dim objNewMember As CFieldDef
    Set objNewMember = New CFieldDef


    'set the properties passed into the method
    objNewMember.Heading = Heading
    objNewMember.AltUnitName = AltUnitName
    objNewMember.UnitName = UnitName
    objNewMember.IsBoolean = IsBoolean
    objNewMember.MaxTextLen = MaxTextLen
    objNewMember.HasUOM = HasUOM
    objNewMember.IsText = IsText
    objNewMember.IsDate = IsDate
    objNewMember.MapColumnNo = MapColumnNo
    objNewMember.FriendlyName = FriendlyName
    objNewMember.DataName = DataName
    If Len(sKey) = 0 Then
        mCol.Add objNewMember
    Else
        mCol.Add objNewMember, sKey
    End If


    'return the object created
    Set Add = objNewMember
    Set objNewMember = Nothing


End Function

Public Property Get Item(vntIndexKey As Variant) As CFieldDef
Attribute Item.VB_UserMemId = 0
    'used when referencing an element in the collection
    'vntIndexKey contains either the Index or Key to the collection,
    'this is why it is declared as a Variant
    'Syntax: Set foo = x.Item(xyz) or Set foo = x.Item(5)
  Set Item = mCol(vntIndexKey)
End Property



Public Property Get Count() As Long
    'used when retrieving the number of elements in the
    'collection. Syntax: Debug.Print x.Count
    Count = mCol.Count
End Property


Public Sub Remove(vntIndexKey As Variant)
    'used when removing an element from the collection
    'vntIndexKey contains either the Index or Key, which is why
    'it is declared as a Variant
    'Syntax: x.Remove(xyz)


    mCol.Remove vntIndexKey
End Sub


Public Property Get NewEnum() As IUnknown
Attribute NewEnum.VB_UserMemId = -4
Attribute NewEnum.VB_MemberFlags = "40"
    'this property allows you to enumerate
    'this collection with the For...Each syntax
    Set NewEnum = mCol.[_NewEnum]
End Property


Private Sub Class_Initialize()
    'creates the collection when this class is created
    Set mCol = New Collection
End Sub


Private Sub Class_Terminate()
    'destroys collection when this class is terminated
    Set mCol = Nothing
End Sub

