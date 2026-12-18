VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CSurveyPt"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Option Explicit

'local variable(s) to hold property value(s)
Private mvarSurveyPointID As String
Private mvarMeasuredDepth As Double      'measured depth
Private mvarInclination As Double        'inclination angle
Private mvarAzimuth As Double            'azimuth
Private mvarTrueVerticalDepth As Double  'true vertical depth
Private mvarTrueVerticalDepthSS As Double  'true vertical depthSS
Private mvarVerticalSection              'vertical section
Private mvarNorthSouth As Double         'north-south departure
Private mvarEastWest As Double           'east-west departure
Private mvarTurnRate As Double           'turn rate
Private mvarBuildRate As Double          'build rate
Private mvarDogLegSeverity As Double     'dogleg severity
Private mvarNorthing As Double           'northing
Private mvarEasting As Double            'easting
Private mvarComments As String 'local copy
Private mvarKey As String

Private mvarX As Single
Private mvarY As Single
Private mvarWidth As Single
Private mvarHeight As Single

Public Property Let x(ByVal vData As Single)
    mvarX = vData
End Property
Public Property Get x() As Single
    x = mvarX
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


Public Property Get SurveyPointID() As String
    SurveyPointID = mvarSurveyPointID
End Property
Public Property Let SurveyPointID(ByVal vData As String)
    mvarSurveyPointID = vData
End Property

Public Property Get Comments() As String
    Comments = mvarComments
End Property
Public Property Let Comments(ByVal vData As String)
    mvarComments = vData
End Property

Property Get MeasuredDepth() As Double   'measured depth
   MeasuredDepth = mvarMeasuredDepth
End Property
Property Let MeasuredDepth(ByVal vData As Double)
   mvarMeasuredDepth = vData
End Property

Property Get Inclination() As Double     'inclination angle
   Inclination = mvarInclination
End Property
Property Let Inclination(ByVal vData As Double)
   mvarInclination = vData
End Property

Property Get Azimuth() As Double         'azimuth
   Azimuth = mvarAzimuth
End Property
Property Let Azimuth(ByVal vData As Double)
   mvarAzimuth = vData
End Property

Public Property Get TrueVerticalDepth() As Double   'true vertical depth
   TrueVerticalDepth = mvarTrueVerticalDepth
End Property
Public Property Let TrueVerticalDepth(ByVal vData As Double)
   mvarTrueVerticalDepth = vData
End Property

Public Property Get TrueVerticalDepthSS() As Double   'true vertical depthSS
   TrueVerticalDepthSS = mvarTrueVerticalDepthSS
End Property
Public Property Let TrueVerticalDepthSS(ByVal vData As Double)
   mvarTrueVerticalDepthSS = vData
End Property


Public Property Get VerticalSection() As Double    'vertical section
   VerticalSection = mvarVerticalSection
End Property
Public Property Let VerticalSection(ByVal vData As Double)
   mvarVerticalSection = vData
End Property

Public Property Get NorthSouth() As Double   'north-south departure
   NorthSouth = mvarNorthSouth
End Property
Public Property Let NorthSouth(ByVal vData As Double)
   mvarNorthSouth = vData
End Property

Public Property Get EastWest() As Double     'east-west departure
   EastWest = mvarEastWest
End Property
Public Property Let EastWest(ByVal vData As Double)
   mvarEastWest = vData
End Property

Public Property Get TurnRate() As Double     'turn rate
   TurnRate = mvarTurnRate
End Property
Public Property Let TurnRate(ByVal vData As Double)
   mvarTurnRate = vData
End Property

Public Property Get BuildRate() As Double    'build rate
   BuildRate = mvarBuildRate
End Property
Public Property Let BuildRate(ByVal vData As Double)
   mvarBuildRate = vData
End Property

Public Property Get DogLegSeverity() As Double   'dogleg severity
   DogLegSeverity = mvarDogLegSeverity
End Property
Public Property Let DogLegSeverity(ByVal vData As Double)
   mvarDogLegSeverity = vData
End Property

Public Property Get Northing() As Double    'northing
   Northing = mvarNorthing
End Property
Public Property Let Northing(ByVal vData As Double)
   mvarNorthing = vData
End Property

Public Property Get Easting() As Double     'easting
   Easting = mvarEasting
End Property
Public Property Let Easting(ByVal vData As Double)
   mvarEasting = vData
End Property

