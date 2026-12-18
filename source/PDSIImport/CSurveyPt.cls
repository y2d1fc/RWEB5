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

'AS-20140430: Add Lat-Long
Private mvarLatDegree As Double            'Latitude degree
Private mvarLatMinute As Double            'Latitude minute
Private mvarLatSecond As Double            'Latitude second
Private mvarLatHemi As String            'Latitude hemisphere
Private mvarLongDegree As Double            'Longitude degree
Private mvarLongMinute As Double            'Longitude minute
Private mvarLongSecond As Double            'Longitude second
Private mvarLongHemi As String            'Longitude hemisphere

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


'AS-20140430: Add Lat-Long

Public Property Get LatDegree() As Double     'Latitude degree
   LatDegree = mvarLatDegree
End Property
Public Property Let LatDegree(ByVal vData As Double)
   mvarLatDegree = vData
End Property

Public Property Get LatMinute() As Double     'Latitude Minute
   LatMinute = mvarLatMinute
End Property
Public Property Let LatMinute(ByVal vData As Double)
   mvarLatMinute = vData
End Property

Public Property Get LatSecond() As Double     'Latitude Second
   LatSecond = mvarLatSecond
End Property
Public Property Let LatSecond(ByVal vData As Double)
   mvarLatSecond = vData
End Property

'Public Property Get LatHemi() As String     'Latitude hemisphere
'   LatHemi = mvarLatHemi
'End Property
'Public Property Let LatHemi(ByVal vData As String)
'   mvarLatHemi = vData
'End Property


Public Property Get LongDegree() As Double     'Longitude degree
   LongDegree = mvarLongDegree
End Property
Public Property Let LongDegree(ByVal vData As Double)
   mvarLongDegree = vData
End Property

Public Property Get LongMinute() As Double     'Longitude Minute
   LongMinute = mvarLongMinute
End Property
Public Property Let LongMinute(ByVal vData As Double)
   mvarLongMinute = vData
End Property

Public Property Get LongSecond() As Double     'Longitude Second
   LongSecond = mvarLongSecond
End Property
Public Property Let LongSecond(ByVal vData As Double)
   mvarLongSecond = vData
End Property

'Public Property Get LongHemi() As String     'Longitude hemisphere
'   LongHemi = mvarLongHemi
'End Property
'Public Property Let LongHemi(ByVal vData As String)
'   mvarLongHemi = vData
'End Property

'end of AS-20140430: Add Lat-Long

