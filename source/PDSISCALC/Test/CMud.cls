VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CMud"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'local variable(s) to hold property value(s)
'Private mvarKey As String
Private mvarComments As String
Private mvarMeasuredDepth As Single
Private mvarInclination As Single
Private mvarAzimuth As Single
Private mvarTVD As Single
Private mvarVerticalSection As Single
Private mvarNS As Single
Private mvarEW As Single
Private mvarDLS As Single
Private mvarBuildRate As Single
Private mvarWalkRate As Single
Private mvarNorthing As Single
Private mvarEasting As Single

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


Public Property Let MeasuredDepth(ByVal vData As Single)
    mvarMeasuredDepth = vData
End Property
Public Property Get MeasuredDepth() As Single
    MeasuredDepth = mvarMeasuredDepth
End Property


Public Property Let Inclination(ByVal vData As Single)
    mvarInclination = vData
End Property
Public Property Get Inclination() As Single
    Inclination = mvarInclination
End Property


Public Property Let Azimuth(ByVal vData As Single)
    mvarAzimuth = vData
End Property
Public Property Get Azimuth() As Single
    Azimuth = mvarAzimuth
End Property


Public Property Let TVD(ByVal vData As String)
    mvarTVD = vData
End Property
Public Property Get TVD() As String
    TVD = mvarTVD
End Property


Public Property Let VerticalSection(ByVal vData As Single)
    mvarVerticalSection = vData
End Property
Public Property Get VerticalSection() As Single
    VerticalSection = mvarVerticalSection
End Property


Public Property Let NS(ByVal vData As Single)
    mvarNS = vData
End Property
Public Property Get NS() As Single
    NS = mvarNS
End Property


Public Property Let EW(ByVal vData As Single)
    mvarEW = vData
End Property
Public Property Get EW() As Single
    EW = mvarEW
End Property


Public Property Let DLS(ByVal vData As Single)
    mvarDLS = vData
End Property
Public Property Get DLS() As Single
    DLS = mvarDLS
End Property


Public Property Let BuildRate(ByVal vData As Single)
    mvarBuildRate = vData
End Property
Public Property Get BuildRate() As Single
    BuildRate = mvarBuildRate
End Property


Public Property Let WalkRate(ByVal vData As Single)
    mvarWalkRate = vData
End Property
Public Property Get WalkRate() As Single
    WalkRate = mvarWalkRate
End Property


Public Property Let Northing(ByVal vData As Single)
    mvarNorthing = vData
End Property
Public Property Get Northing() As Single
    Northing = mvarNorthing
End Property


Public Property Let Easting(ByVal vData As Single)
    mvarEasting = vData
End Property
Public Property Get Easting() As Single
    Easting = mvarEasting
End Property


