VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CLWD"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit


'local variable(s) to hold property value(s)
Private mvarKey As String
Private mvarDepthIn As Single
Private mvarDepthOut As Single
Private mvarLWDID As String
Private mvarRunNo As String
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


Public Property Let LWDID(ByVal vData As String)
    mvarLWDID = vData
End Property
Public Property Get LWDID() As String
    LWDID = mvarLWDID
End Property


Public Property Let RunNo(ByVal vData As String)
    mvarRunNo = vData
End Property
Public Property Get RunNo() As String
    RunNo = mvarRunNo
End Property


Public Property Let DepthIn(ByVal vData As Single)
    mvarDepthIn = vData
End Property
Public Property Get DepthIn() As Single
    DepthIn = mvarDepthIn
End Property


Public Property Let DepthOut(ByVal vData As Single)
    mvarDepthOut = vData
End Property
Public Property Get DepthOut() As Single
    DepthOut = mvarDepthOut
End Property


Public Property Let ThisHole(ByVal vData As Boolean)
    mvarThisHole = vData
End Property
Public Property Get ThisHole() As Boolean
    ThisHole = mvarThisHole
End Property


