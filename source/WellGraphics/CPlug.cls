VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CPlug"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'local variable(s) to hold property value(s)
Private mvarKey As String
Private mvarPlugID As String
Private mvarPlugNo As String
Private mvarPlugTop As Single
Private mvarPlugBottom As Single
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


Public Property Let PlugID(ByVal vData As String)
    mvarPlugID = vData
End Property
Public Property Get PlugID() As String
    PlugID = mvarPlugID
End Property


Public Property Let PlugNo(ByVal vData As String)
    mvarPlugNo = vData
End Property
Public Property Get PlugNo() As String
    PlugNo = mvarPlugNo
End Property


Public Property Let PlugTop(ByVal vData As Single)
    mvarPlugTop = vData
End Property
Public Property Get PlugTop() As Single
    PlugTop = mvarPlugTop
End Property


Public Property Let PlugBottom(ByVal vData As Single)
    mvarPlugBottom = vData
End Property
Public Property Get PlugBottom() As Single
    PlugBottom = mvarPlugBottom
End Property


Public Property Let ThisHole(ByVal vData As Boolean)
    mvarThisHole = vData
End Property
Public Property Get ThisHole() As Boolean
    ThisHole = mvarThisHole
End Property

