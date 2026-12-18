VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CWell"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'local variable(s) to hold property value(s)
Private mvarProjectName As String
Private mvarWellName As String
Private mvarWellID As String
Private mvarContractOperator As String
Private mvarLocation As String
Private mvarPermit As String
Private mvarSpudDate As Date
Private mvarStatus As String
Private mvarRigName As String
Private mvarLatDeg As Long
Private mvarLatMin As Long
Private mvarLatSec As Single
Private mvarLongDeg As Long
Private mvarLongMin As Long
Private mvarLongSec As Single
Private mvarEasting As Double
Private mvarNorthing As Double
Private mvarOffShore As Boolean
Private mvarUTMZone As String
Private mvarEllipsoid As String
Private mvarGeodeticDatum As String
Private mvarAFECostCode As String
Private mvarUserSet As String
Private mvarHasSpudDate As Boolean


Public Property Let WellID(ByVal vData As String)
    mvarWellID = vData
End Property
Public Property Get WellID() As String
    WellID = mvarWellID
End Property


Public Property Let WellName(ByVal vData As String)
    mvarWellName = vData
End Property
Public Property Get WellName() As String
    WellName = mvarWellName
End Property


Public Property Let ProjectName(ByVal vData As String)
    mvarProjectName = vData
End Property
Public Property Get ProjectName() As String
    ProjectName = mvarProjectName
End Property


Public Property Let ContractOperator(ByVal vData As String)
    mvarContractOperator = vData
End Property
Public Property Get ContractOperator() As String
    ContractOperator = mvarContractOperator
End Property


Public Property Let Location(ByVal vData As String)
    mvarLocation = vData
End Property
Public Property Get Location() As String
    Location = mvarLocation
End Property


Public Property Let Permit(ByVal vData As String)
    mvarPermit = vData
End Property
Public Property Get Permit() As String
    Permit = mvarPermit
End Property


Public Property Let SpudDate(ByVal vData As Date)
    mvarSpudDate = vData
End Property
Public Property Get SpudDate() As Date
    SpudDate = mvarSpudDate
End Property


Public Property Let Status(ByVal vData As String)
    mvarStatus = vData
End Property
Public Property Get Status() As String
    Status = mvarStatus
End Property


Public Property Let RigName(ByVal vData As String)
    mvarRigName = vData
End Property
Public Property Get RigName() As String
    RigName = mvarRigName
End Property


Public Property Let LatDeg(ByVal vData As Long)
    mvarLatDeg = vData
End Property
Public Property Get LatDeg() As Long
    LatDeg = mvarLatDeg
End Property


Public Property Let LatMin(ByVal vData As Long)
    mvarLatMin = vData
End Property
Public Property Get LatMin() As Long
    LatMin = mvarLatMin
End Property


Public Property Let LatSec(ByVal vData As Single)
    mvarLatSec = vData
End Property
Public Property Get LatSec() As Single
    LatSec = mvarLatSec
End Property


Public Property Let LongDeg(ByVal vData As Long)
    mvarLongDeg = vData
End Property
Public Property Get LongDeg() As Long
    LongDeg = mvarLongDeg
End Property


Public Property Let LongMin(ByVal vData As Long)
    mvarLongMin = vData
End Property
Public Property Get LongMin() As Long
    LongMin = mvarLongMin
End Property


Public Property Let LongSec(ByVal vData As Single)
    mvarLongSec = vData
End Property
Public Property Get LongSec() As Single
    LongSec = mvarLongSec
End Property


Public Property Let Easting(ByVal vData As Double)
    mvarEasting = vData
End Property
Public Property Get Easting() As Double
    Easting = mvarEasting
End Property


Public Property Let Northing(ByVal vData As Double)
    mvarNorthing = vData
End Property
Public Property Get Northing() As Double
    Northing = mvarNorthing
End Property


Public Property Let OffShore(ByVal vData As Boolean)
    mvarOffShore = vData
End Property
Public Property Get OffShore() As Boolean
    OffShore = mvarOffShore
End Property


Public Property Let UTMZone(ByVal vData As String)
    mvarUTMZone = vData
End Property
Public Property Get UTMZone() As String
    UTMZone = mvarUTMZone
End Property


Public Property Let Ellipsoid(ByVal vData As String)
    mvarEllipsoid = vData
End Property
Public Property Get Ellipsoid() As String
    Ellipsoid = mvarEllipsoid
End Property


Public Property Let GeodeticDatum(ByVal vData As String)
    mvarGeodeticDatum = vData
End Property
Public Property Get GeodeticDatum() As String
    GeodeticDatum = mvarGeodeticDatum
End Property


Public Property Let AFECostCode(ByVal vData As String)
    mvarAFECostCode = vData
End Property
Public Property Get AFECostCode() As String
    AFECostCode = mvarAFECostCode
End Property


Public Property Let UserSet(ByVal vData As String)
    mvarUserSet = vData
End Property
Public Property Get UserSet() As String
    UserSet = mvarUserSet
End Property


Public Property Let HasSpudDate(ByVal vData As Boolean)
    mvarHasSpudDate = vData
End Property
Public Property Get HasSpudDate() As Boolean
    HasSpudDate = mvarHasSpudDate
End Property

