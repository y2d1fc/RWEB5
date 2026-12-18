VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cSurveyPoint"
Attribute VB_GlobalNameSpace = True
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
'local variable(s) to hold property value(s)
Private mvarMeasuredDepth As Double      'measured depth
Private mvarInclination As Double        'inclination angle
Private mvarAzimuth As Double            'azimuth
Private mvarTrueVerticalDepth As Double  'true vertical depth
Private mvarVerticalSection              'vertical section
Private mvarNorthSouth As Double         'north-south departure
Private mvarEastWest As Double           'east-west departure
Private mvarTurnRate As Double           'turn rate
Private mvarBuildRate As Double          'build rate
Private mvarDogLegSeverity As Double     'dogleg severity
Private mvarNorthing As Double           'northing
Private mvarEasting As Double            'easting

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

