VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CSidetrack"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'local variable(s) to hold property value(s)
Private mvarKey As String
Private mvarSidetrackID As String
Private mvarParentHoleID As String
Private mvarWellID As String
Private mvarKickOffDepth As Single
Private mvarDrillerMD As Single
Private mvarSidetrack As Boolean
Private mvarWellType As String
Private mvarKickOffDate As Date
Private mvarTDDate As Date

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

Public Property Let y(ByVal vData As Single)
    mvarY = vData
End Property
Public Property Get y() As Single
    y = mvarY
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


Public Property Let SidetrackID(ByVal vData As String)
    mvarSidetrackID = vData
End Property
Public Property Get SidetrackID() As String
    SidetrackID = mvarSidetrackID
End Property


Public Property Let WellID(ByVal vData As String)
    mvarWellID = vData
End Property
Public Property Get WellID() As String
    WellID = mvarWellID
End Property


Public Property Let ParentHoleID(ByVal vData As String)
    mvarParentHoleID = vData
End Property
Public Property Get ParentHoleID() As String
    ParentHoleID = mvarParentHoleID
End Property


Public Property Let KickOffDepth(ByVal vData As Single)
    mvarKickOffDepth = vData
End Property
Public Property Get KickOffDepth() As Single
    KickOffDepth = mvarKickOffDepth
End Property


Public Property Let DrillerMD(ByVal vData As Single)
    mvarDrillerMD = vData
End Property
Public Property Get DrillerMD() As Single
    DrillerMD = mvarDrillerMD
End Property


Public Property Let Sidetrack(ByVal vData As Boolean)
    mvarSidetrack = vData
End Property
Public Property Get Sidetrack() As Boolean
    Sidetrack = mvarSidetrack
End Property


Public Property Let WellType(ByVal vData As String)
    mvarWellType = vData
End Property
Public Property Get WellType() As String
    WellType = mvarWellType
End Property


Public Property Let KickOffDate(ByVal vData As Date)
    mvarKickOffDate = vData
End Property
Public Property Get KickOffDate() As Date
    KickOffDate = mvarKickOffDate
End Property


Public Property Let TDDate(ByVal vData As Date)
    mvarTDDate = vData
End Property
Public Property Get TDDate() As Date
    TDDate = mvarTDDate
End Property


