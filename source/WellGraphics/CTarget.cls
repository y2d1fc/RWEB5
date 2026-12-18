VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CTarget"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'local variable(s) to hold property value(s)
Private mvarKey As String
Private mvarTargetID As String
Private mvarTargetName As String
Private mvarTargetMD As Single
Private mvarTargetTVD As Single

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


Public Property Let TargetID(ByVal vData As String)
    mvarTargetID = vData
End Property
Public Property Get TargetID() As String
    TargetID = mvarTargetID
End Property


Public Property Let TargetName(ByVal vData As String)
    mvarTargetName = vData
End Property
Public Property Get TargetName() As String
    TargetName = mvarTargetName
End Property


Public Property Let TargetMD(ByVal vData As Single)
    mvarTargetMD = vData
End Property
Public Property Get TargetMD() As Single
    TargetMD = mvarTargetMD
End Property


Public Property Let TargetTVD(ByVal vData As Single)
    mvarTargetTVD = vData
End Property
Public Property Get TargetTVD() As Single
    TargetTVD = mvarTargetTVD
End Property


