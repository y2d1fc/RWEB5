VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CSurveyPts"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'ARS-20130405
'local variable to hold collection
Private mCol As Collection


Public Sub AddItem(oSurvey As CSurveyPt)
    If Len(oSurvey.Key) = 0 Then
        mCol.Add oSurvey
    Else
        mCol.Add oSurvey, oSurvey.Key
    End If
End Sub


Public Function Add(SurveyPointID As String, MeasuredDepth As Single, _
    Inclination As Single, DogLegSeverity As Single, Optional sKey As String) As CSurveyPt
Dim objNewMember As CSurveyPt
    
    'create a new object
    Set objNewMember = New CSurveyPt

    'set the properties passed into the method
    objNewMember.SurveyPointID = SurveyPointID
    objNewMember.MeasuredDepth = MeasuredDepth
    objNewMember.Inclination = Inclination
    objNewMember.DogLegSeverity = DogLegSeverity
    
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


Public Property Get Item(vntIndexKey As Variant) As CSurveyPt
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

