VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CCasings"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Collection" ,"CCasing"
Attribute VB_Ext_KEY = "Member0" ,"CCasing"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Option Explicit

'local variable to hold collection
Private mCol As Collection


Public Function AddItem(oCasing As CCasing)
    If Len(oCasing.Key) = 0 Then
        mCol.Add oCasing
    Else
        mCol.Add oCasing, oCasing.Key
    End If
End Function


Public Function Add(CasingID As String, HoleDepthTVDRT As Single, HoleDepth As Single, CasingThread As String, CasingGrade As String, ShoeDepthTVDRT As Single, HoleSize As Single, CasingOuterDepth As Single, CasingInnerDepth As Single, CasingString As String, Shoe As Single, Weight As Single, Optional sKey As String) As CCasing
Dim objNewMember As CCasing
    
    'create a new object
    Set objNewMember = New CCasing

    'set the properties passed into the method
    objNewMember.CasingID = CasingID
    objNewMember.HoleDepthTVDRT = HoleDepthTVDRT
    objNewMember.HoleDepth = HoleDepth
    objNewMember.CasingThread = CasingThread
    objNewMember.CasingGrade = CasingGrade
    objNewMember.ShoeDepthTVDRT = ShoeDepthTVDRT
    objNewMember.HoleSize = HoleSize
    objNewMember.CasingOuterDepth = CasingOuterDepth
    objNewMember.CasingInnerDepth = CasingInnerDepth
    objNewMember.CasingString = CasingString
    objNewMember.Shoe = Shoe
    objNewMember.Weight = Weight
    
    If Len(sKey) = 0 Then
        mCol.Add objNewMember
    Else
        objNewMember.Key = sKey
        mCol.Add objNewMember, sKey
    End If

    'return the object created
    Set Add = objNewMember
    Set objNewMember = Nothing
End Function


Public Property Get Item(vntIndexKey As Variant) As CCasing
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

