VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CFormation"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'local variable(s) to hold property value(s)
Private mvarKey As String
Private mvarFormationID As String
Private mvarFormationName As String
Private mvarDepthPrognosisMD As Single
Private mvarActualPrognosisMD As Single
Private mvarDepthPrognosisTVD As Single
Private mvarActualPrognosisTVD As Single
Private mvarShowFormationLabel As Boolean
Private mvarShowDepthLine As Boolean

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


Public Property Let FormationID(ByVal vData As String)
    mvarFormationID = vData
End Property
Public Property Get FormationID() As String
    FormationID = mvarFormationID
End Property


Public Property Let FormationName(ByVal vData As String)
    mvarFormationName = vData
End Property
Public Property Get FormationName() As String
    FormationName = mvarFormationName
End Property


Public Property Let DepthPrognosisMD(ByVal vData As Single)
    mvarDepthPrognosisMD = vData
End Property
Public Property Get DepthPrognosisMD() As Single
    DepthPrognosisMD = mvarDepthPrognosisMD
End Property


Public Property Let ActualPrognosisMD(ByVal vData As Single)
    mvarActualPrognosisMD = vData
End Property
Public Property Get ActualPrognosisMD() As Single
    ActualPrognosisMD = mvarActualPrognosisMD
End Property


Public Property Let DepthPrognosisTVD(ByVal vData As Single)
    mvarDepthPrognosisTVD = vData
End Property
Public Property Get DepthPrognosisTVD() As Single
    DepthPrognosisTVD = mvarDepthPrognosisTVD
End Property


Public Property Let ActualPrognosisTVD(ByVal vData As Single)
    mvarActualPrognosisTVD = vData
End Property
Public Property Get ActualPrognosisTVD() As Single
    ActualPrognosisTVD = mvarActualPrognosisTVD
End Property


Public Property Let ShowFormationLabel(ByVal vData As Boolean)
    mvarShowFormationLabel = vData
End Property
Public Property Get ShowFormationLabel() As Boolean
    ShowFormationLabel = mvarShowFormationLabel
End Property


Public Property Let ShowDepthLine(ByVal vData As Boolean)
    mvarShowDepthLine = vData
End Property
Public Property Get ShowDepthLine() As Boolean
    ShowDepthLine = mvarShowDepthLine
End Property

