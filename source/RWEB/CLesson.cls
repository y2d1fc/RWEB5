VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CLesson"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'local variable(s) to hold property value(s)
Private mvarKey As String
Private mvarLessonID As String
Private mvarProblemTitle As String
Private mvarDepth As Single
Private mvarSourceID As String
Private mvarSourceName As String
Private mvarSourceTitle As String
Private mvarSourceItem As String
Private mvarImpactOnOps As Integer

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


Public Property Let LessonID(ByVal vData As String)
    mvarLessonID = vData
End Property
Public Property Get LessonID() As String
    LessonID = mvarLessonID
End Property


Public Property Let ProblemTitle(ByVal vData As String)
    mvarProblemTitle = vData
End Property
Public Property Get ProblemTitle() As String
    ProblemTitle = mvarProblemTitle
End Property


Public Property Let Depth(ByVal vData As Single)
    mvarDepth = vData
End Property
Public Property Get Depth() As Single
    Depth = mvarDepth
End Property


Public Property Let SourceID(ByVal vData As String)
    mvarSourceID = vData
End Property
Public Property Get SourceID() As String
    SourceID = mvarSourceID
End Property


Public Property Let SourceName(ByVal vData As String)
    mvarSourceName = vData
End Property
Public Property Get SourceName() As String
    SourceName = mvarSourceName
End Property


Public Property Let SourceTitle(ByVal vData As String)
    mvarSourceTitle = vData
End Property
Public Property Get SourceTitle() As String
    SourceTitle = mvarSourceTitle
End Property


Public Property Let SourceItem(ByVal vData As String)
    mvarSourceItem = vData
End Property
Public Property Get SourceItem() As String
    SourceItem = mvarSourceItem
End Property


Public Property Let ImpactOnOps(ByVal vData As Integer)
    mvarImpactOnOps = vData
End Property
Public Property Get ImpactOnOps() As Integer
    ImpactOnOps = mvarImpactOnOps
End Property


