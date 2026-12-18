VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cSurveyGlobals"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
'local variables to hold property values
Private mvarSurveyMethod As Integer
Private mvarVerticalSectionAzimuth As Double
Private mvarDogLegDistance As Double  '30 for deg/30m; 100 for deg/100ft
Private mvarDogLegUnit As Integer  '0--m, 1--ft

Public Property Get SurveyMethod() As Integer
SurveyMethod = mvarSurveyMethod
End Property

Public Property Let SurveyMethod(ByVal vDate As Integer)
mvarSurveyMethod = vDate
End Property

Public Property Get VerticalSectionAzimuth() As Double
VerticalSectionAzimuth = mvarVerticalSectionAzimuth
End Property

Public Property Let VerticalSectionAzimuth(ByVal vDate As Double)
mvarVerticalSectionAzimuth = vDate
End Property

Public Property Get DogLegUnit() As Integer
DogLegUnit = mvarDogLegUnit
End Property

Public Property Let DogLegUnit(ByVal vDate As Integer)
mvarDogLegUnit = vDate
End Property

Public Property Get DogLegDistance() As Double
DogLegDistance = mvarDogLegDistance
End Property

Public Property Let DogLegDistance(ByVal vDate As Double)
mvarDogLegDistance = vDate
End Property

