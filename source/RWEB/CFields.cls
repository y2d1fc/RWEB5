VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CFields"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Collection" ,"CField"
Attribute VB_Ext_KEY = "Member0" ,"CField"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Option Explicit

'local variable to hold collection
Private mCol As Collection

Public Function Add(Name As String, ColIndex As Integer, FieldSequence As Integer, _
                    Optional Caption As String = "", _
                    Optional List As String = "", _
                    Optional MaxLen As Integer = -1, _
                    Optional DispDataType As Integer = ftString, _
                    Optional AllowBlank As Boolean = True, _
                    Optional Merge As Boolean = False, _
                    Optional Properties As Integer = 0, _
                    Optional Width As Integer = 1500, _
                    Optional DependantField As String = "", _
                    Optional ParentField As String = "", _
                    Optional WhereVariable As String = "") As CField
    
    'create a new object
    Dim objNewMember As CField
    Set objNewMember = New CField
    
    objNewMember.Name = Name
    objNewMember.ColIndex = ColIndex
    objNewMember.Sequence = FieldSequence
    objNewMember.Caption = Caption
    objNewMember.List = List
    objNewMember.MaxLen = MaxLen
    objNewMember.DispDataType = DispDataType
    objNewMember.AllowBlank = AllowBlank
    objNewMember.Merge = IIf(Merge, dbgMergeFree, dbgMergeNone)
    objNewMember.Properties = Properties
    objNewMember.Width = Width
    objNewMember.DependantField = DependantField
    objNewMember.ParentField = ParentField
    objNewMember.WhereVariable = WhereVariable
    
    mCol.Add objNewMember, Name

    'return the object created
    Set Add = objNewMember
    Set objNewMember = Nothing

End Function

Public Property Get Item(vntIndexKey As Variant) As CField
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
    While mCol.Count > 0
        mCol.Remove 1
    Wend

    Set mCol = Nothing
End Sub

