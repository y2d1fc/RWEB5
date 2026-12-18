VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CLoggingSuite"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'local variable(s) to hold property value(s)
Private mvarKey As String
Private mvarMinDepth As Single
Private mvarMaxDepth As Single
Private mvarSuiteID As String
Private mvarSuiteNo As String
Private mvarThisHole As Boolean

Private mvarX As Single
Private mvarY As Single
Private mvarWidth As Single
Private mvarHeight As Single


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


Public Property Let MinDepth(ByVal vData As Single)
    mvarMinDepth = vData
End Property
Public Property Get MinDepth() As Single
    MinDepth = mvarMinDepth
End Property


Public Property Let MaxDepth(ByVal vData As Single)
    mvarMaxDepth = vData
End Property
Public Property Get MaxDepth() As Single
    MaxDepth = mvarMaxDepth
End Property


Public Property Let SuiteID(ByVal vData As String)
    mvarSuiteID = vData
End Property
Public Property Get SuiteID() As String
    SuiteID = mvarSuiteID
End Property


Public Property Let SuiteNo(ByVal vData As String)
    mvarSuiteNo = vData
End Property
Public Property Get SuiteNo() As String
    SuiteNo = mvarSuiteNo
End Property


Public Property Let ThisHole(ByVal vData As Boolean)
    mvarThisHole = vData
End Property
Public Property Get ThisHole() As Boolean
    ThisHole = mvarThisHole
End Property

