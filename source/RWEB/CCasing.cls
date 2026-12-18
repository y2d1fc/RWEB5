VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CCasing"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Option Explicit

'local variable(s) to hold property value(s)
Private mvarKey As String
Private mvarCasingString As String
Private mvarShoe As Single
Private mvarWeight As Single

Private mvarCasingID As String
Private mvarCasingInnerDepth As Single
Private mvarCasingOuterDepth As Single
Private mvarHoleSize As Single
Private mvarShoeDepthTVDRT As Single
Private mvarCasingGrade As String
Private mvarCasingThread As String
Private mvarHoleDepth As Single
Private mvarHoleDepthTVDRT As Single
Private mvarIntegrityTest As Single
Private mvarIntegrityTestDepth As Single
Private mvarTopDepth As Single
Private mvarTopDepthTVDRT As Single

Private mvarX As Single
Private mvarY As Single
Private mvarWidth As Single
Private mvarHeight As Single

'AS-20151015
Private mvarComments As String
Private mvarHoleComments As String


Public Property Let Weight(ByVal vData As Single)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Weight = 5
    mvarWeight = vData
End Property
Public Property Get Weight() As Single
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Weight
    Weight = mvarWeight
End Property


Public Property Let X(ByVal vData As Single)
    mvarX = vData
End Property
Public Property Get X() As Single
    X = mvarX
End Property

Public Property Let Y(ByVal vData As Single)
    mvarY = vData
End Property
Public Property Get Y() As Single
    Y = mvarY
End Property

Public Property Let Width(ByVal vData As Single)
    mvarWidth = vData
End Property
Public Property Get Width() As Single
    Width = mvarWidth
End Property

Public Property Let Height(ByVal vData As Single)
    mvarHeight = vData
End Property
Public Property Get Height() As Single
    Height = mvarHeight
End Property


Public Property Let Key(ByVal vData As String)
    mvarKey = vData
End Property
Public Property Get Key() As String
    Key = mvarKey
End Property


Public Property Let CasingID(ByVal vData As String)
    mvarCasingID = vData
End Property
Public Property Get CasingID() As String
    CasingID = mvarCasingID
End Property


Public Property Let Shoe(ByVal vData As Single)
    mvarShoe = vData
End Property
Public Property Get Shoe() As Single
    Shoe = mvarShoe
End Property


Public Property Let CasingString(ByVal vData As String)
    mvarCasingString = vData
End Property
Public Property Get CasingString() As String
    CasingString = mvarCasingString
End Property


Public Property Let CasingInnerDepth(ByVal vData As Single)
    mvarCasingInnerDepth = vData
End Property
Public Property Get CasingInnerDepth() As Single
    CasingInnerDepth = mvarCasingInnerDepth
End Property


Public Property Let CasingOuterDepth(ByVal vData As Single)
    mvarCasingOuterDepth = vData
End Property
Public Property Get CasingOuterDepth() As Single
    CasingOuterDepth = mvarCasingOuterDepth
End Property


Public Property Let HoleSize(ByVal vData As Single)
    mvarHoleSize = vData
End Property
Public Property Get HoleSize() As Single
    HoleSize = mvarHoleSize
End Property


Public Property Let ShoeDepthTVDRT(ByVal vData As Single)
    mvarShoeDepthTVDRT = vData
End Property
Public Property Get ShoeDepthTVDRT() As Single
    ShoeDepthTVDRT = mvarShoeDepthTVDRT
End Property


Public Property Let CasingGrade(ByVal vData As String)
    mvarCasingGrade = vData
End Property
Public Property Get CasingGrade() As String
    CasingGrade = mvarCasingGrade
End Property


Public Property Let CasingThread(ByVal vData As String)
    mvarCasingThread = vData
End Property
Public Property Get CasingThread() As String
    CasingThread = mvarCasingThread
End Property


Public Property Let HoleDepth(ByVal vData As Single)
    mvarHoleDepth = vData
End Property
Public Property Get HoleDepth() As Single
    HoleDepth = mvarHoleDepth
End Property


Public Property Let HoleDepthTVDRT(ByVal vData As Single)
    mvarHoleDepthTVDRT = vData
End Property
Public Property Get HoleDepthTVDRT() As Single
    HoleDepthTVDRT = mvarHoleDepthTVDRT
End Property


Public Property Let IntegrityTest(ByVal vData As Single)
    mvarIntegrityTest = vData
End Property
Public Property Get IntegrityTest() As Single
    IntegrityTest = mvarIntegrityTest
End Property


Public Property Let IntegrityTestDepth(ByVal vData As Single)
    mvarIntegrityTestDepth = vData
End Property
Public Property Get IntegrityTestDepth() As Single
    IntegrityTestDepth = mvarIntegrityTestDepth
End Property


Public Property Let TopDepth(ByVal vData As Single)
    mvarTopDepth = vData
End Property
Public Property Get TopDepth() As Single
    TopDepth = mvarTopDepth
End Property


Public Property Let TopDepthTVDRT(ByVal vData As Single)
    mvarTopDepthTVDRT = vData
End Property
Public Property Get TopDepthTVDRT() As Single
    TopDepthTVDRT = mvarTopDepthTVDRT
End Property


'AS-20151015
Public Property Let Comments(ByVal vData As String)
    mvarComments = vData
End Property
Public Property Get Comments() As String
    Comments = mvarComments
End Property

Public Property Let HoleComments(ByVal vData As String)
    mvarHoleComments = vData
End Property
Public Property Get HoleComments() As String
    HoleComments = mvarHoleComments
End Property
