VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CCutting"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'local variable(s) to hold property value(s)
Private mvarKey As String
Private mvarCuttingID As String
Private mvarSampleInterval As Single
Private mvarIntervalTopDepth As Single
Private mvarIntervalBottomDepth As Single
Private mvarSummary As String
Private mvarFluro As Single
Private mvarThisHole As Boolean
Private mvarNoReturn As Boolean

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


Public Property Let CuttingID(ByVal vData As String)
    mvarCuttingID = vData
End Property
Public Property Get CuttingID() As String
    CuttingID = mvarCuttingID
End Property


Public Property Let SampleInterval(ByVal vData As Single)
    mvarSampleInterval = vData
End Property
Public Property Get SampleInterval() As Single
    SampleInterval = mvarSampleInterval
End Property


Public Property Let IntervalTopDepth(ByVal vData As Single)
    mvarIntervalTopDepth = vData
End Property
Public Property Get IntervalTopDepth() As Single
    IntervalTopDepth = mvarIntervalTopDepth
End Property


Public Property Let IntervalBottomDepth(ByVal vData As Single)
    mvarIntervalBottomDepth = vData
End Property
Public Property Get IntervalBottomDepth() As Single
    IntervalBottomDepth = mvarIntervalBottomDepth
End Property


Public Property Let Summary(ByVal vData As String)
    mvarSummary = vData
End Property
Public Property Get Summary() As String
    Summary = mvarSummary
End Property


Public Property Let Fluro(ByVal vData As Single)
    mvarFluro = vData
End Property
Public Property Get Fluro() As Single
    Fluro = mvarFluro
End Property


Public Property Let ThisHole(ByVal vData As Boolean)
    mvarThisHole = vData
End Property
Public Property Get ThisHole() As Boolean
    ThisHole = mvarThisHole
End Property


Public Property Let NoReturn(ByVal vData As Boolean)
    mvarNoReturn = vData
End Property
Public Property Get NoReturn() As Boolean
    NoReturn = mvarNoReturn
End Property

