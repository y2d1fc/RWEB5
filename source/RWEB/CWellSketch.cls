VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CWellSketch"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit


Private mvarWell As CWell

Private mcolSidetracks As CSidetracks

Private mcolCasings As CCasings
Private mcolLogSuites As CLoggingSuites
Private mcolCorings As CCorings
Private mcolGases As CGases
Private mcolMLGases As CGases
Private mcolCuttings As CCuttings
Private mcolFormations As CFormations
Private mcolLessons As CLessons
Private mcolPlugs As CPlugs
Private mcolTargets As CTargets
Private mcolBits As CBits
Private mcolFluros As CFluros
Private mcolLWDs As CLWDs
Private mcolMuds As CMuds

Private sglMaxCuttingInterval As Single
Private sglMaxTotalGas As Single
Private sglMinTotalGas As Single
Private sglMaxScaleGas As Single
Private sglMaxTotalMLGas As Single
Private sglMinTotalMLGas As Single
Private sglMaxScaleMLGas As Single

Private sglMaxTotalMud As Single
Private sglMinTotalMud As Single

'-- ARS-20130529
Private sglMaxDeviation As Single
Private sglMinDeviation As Single
Private sglMaxScaleDeviation As Single
'-- end of ARS-20130529

Private mvarWellDetailsBackColor As OLE_COLOR
Private mvarWellDetailsBorderColor As OLE_COLOR
Private mvarLegendBorderColor As OLE_COLOR
Private mvarLegendBackColor As OLE_COLOR

Private mvarRigColor As OLE_COLOR
Private mvarRigBorderColor As OLE_COLOR

Private mvarCoringColor As OLE_COLOR
Private mvarCoringSectionColor As OLE_COLOR
Private mvarCoringBackColor As OLE_COLOR

Private mvarLoggingColor As OLE_COLOR
Private mvarLoggingBackColor As OLE_COLOR

Private mvarCuttingColor As OLE_COLOR
Private mvarCuttingNoReturnColor As OLE_COLOR
Private mvarCuttingBackColor As OLE_COLOR

Private mvarGasPeakColor As OLE_COLOR
Private mvarGasTripColor As OLE_COLOR
Private mvarGasBackgroundColor As OLE_COLOR
Private mvarGasBackColor As OLE_COLOR

Private mvarFormationPrognosisColor As OLE_COLOR
Private mvarFormationActualColor As OLE_COLOR
Private mvarPlugColor As OLE_COLOR

Private mvarBitColor As OLE_COLOR
Private mvarBitBackColor As OLE_COLOR

Private mvarFluroColor As OLE_COLOR
Private mvarFluroBackColor As OLE_COLOR

Private mvarLWDBackColor As OLE_COLOR
Private mvarLWDColor As OLE_COLOR

Private mvarSurveyBackColor As OLE_COLOR

Private mvarMudBackColor As OLE_COLOR
Private mvarMudColor As OLE_COLOR

Private mvarTargetColor As OLE_COLOR
Private mvarTargetLineColor As OLE_COLOR
Private mvarTargetTextColor As OLE_COLOR

Private mvarSectionBorderColor As OLE_COLOR

Private mvarDeviationBackColor As OLE_COLOR     'ARS-20130405
Private mvarDeviationColor As OLE_COLOR         'ARS-20130405
Private mcolSurveyPoints As CSurveyPts          'ARS-20130405

Private mvarUseMeasureDepth As Boolean

'Lithologies and Minerals using Recordset because we need to perform sort and filtering
Private mvarLithologies As ADODB.Recordset
Private mvarMinerals As ADODB.Recordset

Public Property Set Well(ByVal vData As CWell)
    Set mvarWell = vData
End Property
Public Property Get Well() As CWell
    Set Well = mvarWell
End Property


'-- ARS-20130405
Public Property Set SurveyPoints(ByVal vData As CSurveyPts)
    Set mcolSurveyPoints = vData
End Property
Public Property Get SurveyPoints() As CSurveyPts
    Set SurveyPoints = mcolSurveyPoints
End Property
'-- end of ARS-20130405

'-- ARS-20130529
Public Property Let MinDeviation(ByVal vData As Single)
    sglMinDeviation = vData
End Property
Public Property Get MinDeviation() As Single
    MinDeviation = sglMinDeviation
End Property

Public Property Let MaxDeviation(ByVal vData As Single)
    sglMaxDeviation = vData
End Property
Public Property Get MaxDeviation() As Single
    MaxDeviation = sglMaxDeviation
End Property

Public Property Let MaxScaleDeviation(ByVal vData As Single)
    sglMaxScaleDeviation = vData
End Property
Public Property Get MaxScaleDeviation() As Single
    MaxScaleDeviation = sglMaxScaleDeviation
End Property
'-- end of ARS-20130529

'ARS-20140514
Public Property Set Lithologies(ByVal vData As ADODB.Recordset)
   Set mvarLithologies = vData
End Property

Public Property Get Lithologies() As ADODB.Recordset
   Set Lithologies = mvarLithologies
End Property

Public Property Set Minerals(ByVal vData As ADODB.Recordset)
   Set mvarMinerals = vData
End Property

Public Property Get Minerals() As ADODB.Recordset
   Set Minerals = mvarMinerals
End Property
'end of ARS-20140514

Public Property Set Sidetracks(ByVal vData As CSidetracks)
    Set mcolSidetracks = vData
End Property
Public Property Get Sidetracks() As CSidetracks
    Set Sidetracks = mcolSidetracks
End Property


Public Property Set Casings(ByVal vData As CCasings)
    Set mcolCasings = vData
End Property
Public Property Get Casings() As CCasings
    Set Casings = mcolCasings
End Property


Public Property Set LogSuites(ByVal vData As CLoggingSuites)
    Set mcolLogSuites = vData
End Property
Public Property Get LogSuites() As CLoggingSuites
    Set LogSuites = mcolLogSuites
End Property


Public Property Set Corings(ByVal vData As CCorings)
    Set mcolCorings = vData
End Property
Public Property Get Corings() As CCorings
    Set Corings = mcolCorings
End Property


Public Property Set Gases(ByVal vData As CGases)
    Set mcolGases = vData
End Property
Public Property Get Gases() As CGases
    Set Gases = mcolGases
End Property


Public Property Set MLGases(ByVal vData As CGases)
    Set mcolMLGases = vData
End Property
Public Property Get MLGases() As CGases
    Set MLGases = mcolMLGases
End Property


Public Property Set Cuttings(ByVal vData As CCuttings)
    Set mcolCuttings = vData
End Property
Public Property Get Cuttings() As CCuttings
    Set Cuttings = mcolCuttings
End Property


Public Property Set Formations(ByVal vData As CFormations)
    Set mcolFormations = vData
End Property
Public Property Get Formations() As CFormations
    Set Formations = mcolFormations
End Property


Public Property Set Lessons(ByVal vData As CLessons)
    Set mcolLessons = vData
End Property
Public Property Get Lessons() As CLessons
    Set Lessons = mcolLessons
End Property

Public Property Set Plugs(ByVal vData As CPlugs)
    Set mcolPlugs = vData
End Property
Public Property Get Plugs() As CPlugs
    Set Plugs = mcolPlugs
End Property


Public Property Set Targets(ByVal vData As CTargets)
    Set mcolTargets = vData
End Property
Public Property Get Targets() As CTargets
    Set Targets = mcolTargets
End Property


Public Property Set Bits(ByVal vData As CBits)
    Set mcolBits = vData
End Property
Public Property Get Bits() As CBits
    Set Bits = mcolBits
End Property


Public Property Set Fluros(ByVal vData As CFluros)
    Set mcolFluros = vData
End Property
Public Property Get Fluros() As CFluros
    Set Fluros = mcolFluros
End Property


Public Property Set LWDs(ByVal vData As CLWDs)
    Set mcolLWDs = vData
End Property
Public Property Get LWDs() As CLWDs
    Set LWDs = mcolLWDs
End Property


Public Property Set Muds(ByVal vData As CMuds)
    Set mcolMuds = vData
End Property
Public Property Get Muds() As CMuds
    Set Muds = mcolMuds
End Property


Public Property Let UseMeasureDepth(ByVal vData As Boolean)
    mvarUseMeasureDepth = vData
End Property
Public Property Get UseMeasureDepth() As Boolean
    UseMeasureDepth = mvarUseMeasureDepth
End Property


Public Property Let WellDetailsBackColor(ByVal vData As OLE_COLOR)
    mvarWellDetailsBackColor = vData
End Property
Public Property Get WellDetailsBackColor() As OLE_COLOR
    WellDetailsBackColor = mvarWellDetailsBackColor
End Property


Public Property Let WellDetailsBorderColor(ByVal vData As OLE_COLOR)
    mvarWellDetailsBorderColor = vData
End Property
Public Property Get WellDetailsBorderColor() As OLE_COLOR
    WellDetailsBorderColor = mvarWellDetailsBorderColor
End Property


Public Property Let LegendBorderColor(ByVal vData As OLE_COLOR)
    mvarLegendBorderColor = vData
End Property
Public Property Get LegendBorderColor() As OLE_COLOR
    LegendBorderColor = mvarLegendBorderColor
End Property


Public Property Let LegendBackColor(ByVal vData As OLE_COLOR)
    mvarLegendBackColor = vData
End Property
Public Property Get LegendBackColor() As OLE_COLOR
    LegendBackColor = mvarLegendBackColor
End Property


Public Property Let RigColor(ByVal vData As OLE_COLOR)
    mvarRigColor = vData
End Property
Public Property Get RigColor() As OLE_COLOR
    RigColor = mvarRigColor
End Property


Public Property Let RigBorderColor(ByVal vData As OLE_COLOR)
    mvarRigBorderColor = vData
End Property
Public Property Get RigBorderColor() As OLE_COLOR
    RigBorderColor = mvarRigBorderColor
End Property


Public Property Let CoringColor(ByVal vData As OLE_COLOR)
    mvarCoringColor = vData
End Property
Public Property Get CoringColor() As OLE_COLOR
    CoringColor = mvarCoringColor
End Property


Public Property Let CoringSectionColor(ByVal vData As OLE_COLOR)
    mvarCoringSectionColor = vData
End Property
Public Property Get CoringSectionColor() As OLE_COLOR
    CoringSectionColor = mvarCoringSectionColor
End Property


Public Property Let CoringBackColor(ByVal vData As OLE_COLOR)
    mvarCoringBackColor = vData
End Property
Public Property Get CoringBackColor() As OLE_COLOR
    CoringBackColor = mvarCoringBackColor
End Property


Public Property Let LoggingColor(ByVal vData As OLE_COLOR)
    mvarLoggingColor = vData
End Property
Public Property Get LoggingColor() As OLE_COLOR
    LoggingColor = mvarLoggingColor
End Property


Public Property Let LoggingBackColor(ByVal vData As OLE_COLOR)
    mvarLoggingBackColor = vData
End Property
Public Property Get LoggingBackColor() As OLE_COLOR
    LoggingBackColor = mvarLoggingBackColor
End Property


Public Property Let CuttingColor(ByVal vData As OLE_COLOR)
    mvarCuttingColor = vData
End Property
Public Property Get CuttingColor() As OLE_COLOR
    CuttingColor = mvarCuttingColor
End Property


Public Property Let CuttingNoReturnColor(ByVal vData As OLE_COLOR)
    mvarCuttingNoReturnColor = vData
End Property
Public Property Get CuttingNoReturnColor() As OLE_COLOR
    CuttingNoReturnColor = mvarCuttingNoReturnColor
End Property


Public Property Let CuttingBackColor(ByVal vData As OLE_COLOR)
    mvarCuttingBackColor = vData
End Property
Public Property Get CuttingBackColor() As OLE_COLOR
    CuttingBackColor = mvarCuttingBackColor
End Property


Public Property Let GasPeakColor(ByVal vData As OLE_COLOR)
    mvarGasPeakColor = vData
End Property
Public Property Get GasPeakColor() As OLE_COLOR
    GasPeakColor = mvarGasPeakColor
End Property


Public Property Let GasTripColor(ByVal vData As OLE_COLOR)
    mvarGasTripColor = vData
End Property
Public Property Get GasTripColor() As OLE_COLOR
    GasTripColor = mvarGasTripColor
End Property


Public Property Let GasBackgroundColor(ByVal vData As OLE_COLOR)
    mvarGasBackgroundColor = vData
End Property
Public Property Get GasBackgroundColor() As OLE_COLOR
    GasBackgroundColor = mvarGasBackgroundColor
End Property


Public Property Let GasBackColor(ByVal vData As OLE_COLOR)
    mvarGasBackColor = vData
End Property
Public Property Get GasBackColor() As OLE_COLOR
    GasBackColor = mvarGasBackColor
End Property


Public Property Let FormationPrognosisColor(ByVal vData As OLE_COLOR)
    mvarFormationPrognosisColor = vData
End Property
Public Property Get FormationPrognosisColor() As OLE_COLOR
    FormationPrognosisColor = mvarFormationPrognosisColor
End Property


Public Property Let FormationActualColor(ByVal vData As OLE_COLOR)
    mvarFormationActualColor = vData
End Property
Public Property Get FormationActualColor() As OLE_COLOR
    FormationActualColor = mvarFormationActualColor
End Property


Public Property Let PlugColor(ByVal vData As OLE_COLOR)
    mvarPlugColor = vData
End Property
Public Property Get PlugColor() As OLE_COLOR
    PlugColor = mvarPlugColor
End Property


Public Property Let BitColor(ByVal vData As OLE_COLOR)
    mvarBitColor = vData
End Property
Public Property Get BitColor() As OLE_COLOR
    BitColor = mvarBitColor
End Property


Public Property Let BitBackColor(ByVal vData As OLE_COLOR)
    mvarBitBackColor = vData
End Property
Public Property Get BitBackColor() As OLE_COLOR
    BitBackColor = mvarBitBackColor
End Property


Public Property Let FluroColor(ByVal vData As OLE_COLOR)
    mvarFluroColor = vData
End Property
Public Property Get FluroColor() As OLE_COLOR
    FluroColor = mvarFluroColor
End Property


Public Property Let FluroBackColor(ByVal vData As OLE_COLOR)
    mvarFluroBackColor = vData
End Property
Public Property Get FluroBackColor() As OLE_COLOR
    FluroBackColor = mvarFluroBackColor
End Property


Public Property Let LWDBackColor(ByVal vData As OLE_COLOR)
    mvarLWDBackColor = vData
End Property
Public Property Get LWDBackColor() As OLE_COLOR
    LWDBackColor = mvarLWDBackColor
End Property


Public Property Let LWDColor(ByVal vData As OLE_COLOR)
    mvarLWDColor = vData
End Property
Public Property Get LWDColor() As OLE_COLOR
    LWDColor = mvarLWDColor
End Property


Public Property Let SurveyBackColor(ByVal vData As OLE_COLOR)
    mvarSurveyBackColor = vData
End Property
Public Property Get SurveyBackColor() As OLE_COLOR
    SurveyBackColor = mvarSurveyBackColor
End Property


Public Property Let MudBackColor(ByVal vData As OLE_COLOR)
    mvarMudBackColor = vData
End Property
Public Property Get MudBackColor() As OLE_COLOR
    MudBackColor = mvarMudBackColor
End Property


Public Property Let MudColor(ByVal vData As OLE_COLOR)
    mvarMudColor = vData
End Property
Public Property Get MudColor() As OLE_COLOR
    MudColor = mvarMudColor
End Property


Public Property Let TargetColor(ByVal vData As OLE_COLOR)
    mvarTargetColor = vData
End Property
Public Property Get TargetColor() As OLE_COLOR
    TargetColor = mvarTargetColor
End Property


Public Property Let TargetLineColor(ByVal vData As OLE_COLOR)
    mvarTargetLineColor = vData
End Property
Public Property Get TargetLineColor() As OLE_COLOR
    TargetLineColor = mvarTargetLineColor
End Property


Public Property Let TargetTextColor(ByVal vData As OLE_COLOR)
    mvarTargetTextColor = vData
End Property
Public Property Get TargetTextColor() As OLE_COLOR
    TargetTextColor = mvarTargetTextColor
End Property


Public Property Let SectionBorderColor(ByVal vData As OLE_COLOR)
    mvarSectionBorderColor = vData
End Property
Public Property Get SectionBorderColor() As OLE_COLOR
    SectionBorderColor = mvarSectionBorderColor
End Property


Public Property Let MaxCuttingInterval(ByVal vData As Single)
    sglMaxCuttingInterval = vData
End Property
Public Property Get MaxCuttingInterval() As Single
    MaxCuttingInterval = sglMaxCuttingInterval
End Property


Public Property Let MinTotalGas(ByVal vData As Single)
    sglMinTotalGas = vData
End Property
Public Property Get MinTotalGas() As Single
    MinTotalGas = sglMinTotalGas
End Property

Public Property Let MaxTotalGas(ByVal vData As Single)
    sglMaxTotalGas = vData
End Property
Public Property Get MaxTotalGas() As Single
    MaxTotalGas = sglMaxTotalGas
End Property

Public Property Let MaxScaleGas(ByVal vData As Single)
    sglMaxScaleGas = vData
End Property
Public Property Get MaxScaleGas() As Single
    MaxScaleGas = sglMaxScaleGas
End Property

Public Property Let MinTotalMLGas(ByVal vData As Single)
    sglMinTotalMLGas = vData
End Property
Public Property Get MinTotalMLGas() As Single
    MinTotalMLGas = sglMinTotalMLGas
End Property

Public Property Let MaxTotalMLGas(ByVal vData As Single)
    sglMaxTotalMLGas = vData
End Property
Public Property Get MaxTotalMLGas() As Single
    MaxTotalMLGas = sglMaxTotalMLGas
End Property

Public Property Let MaxScaleMLGas(ByVal vData As Single)
    sglMaxScaleMLGas = vData
End Property
Public Property Get MaxScaleMLGas() As Single
    MaxScaleMLGas = sglMaxScaleMLGas
End Property


Public Property Let MaxTotalMud(ByVal vData As Single)
    sglMaxTotalMud = vData
End Property
Public Property Get MaxTotalMud() As Single
    MaxTotalMud = sglMaxTotalMud
End Property


Public Property Let MinTotalMud(ByVal vData As Single)
    sglMinTotalMud = vData
End Property
Public Property Get MinTotalMud() As Single
    MinTotalMud = sglMinTotalMud
End Property


Private Sub Class_Initialize()
   Set Well = New CWell
   Set mcolSidetracks = New CSidetracks

   Set mcolCasings = New CCasings
   Set mcolLogSuites = New CLoggingSuites
   Set mcolCorings = New CCorings
   Set mcolGases = New CGases
   Set mcolMLGases = New CGases
   Set mcolCuttings = New CCuttings
   Set mcolFormations = New CFormations
   Set mcolLessons = New CLessons
   Set mcolPlugs = New CPlugs
   Set mcolTargets = New CTargets
   Set mcolBits = New CBits
   Set mcolFluros = New CFluros
   Set mcolLWDs = New CLWDs
   Set mcolMuds = New CMuds
   
   mvarRigColor = vbBlue
   mvarRigBorderColor = vbBlack
   
   mvarLoggingColor = &H800080   'Purple
   mvarCoringColor = &HC000&     'Green
   mvarCoringSectionColor = vbBlack
   mvarCuttingColor = &HFFC0C0    '&HC00000   'Blue
   mvarCuttingNoReturnColor = &HFFECEC     '&HC00000   'Blue
   mvarGasBackgroundColor = &H4040FF '&H8080FF   '&HC0&      'Red     '&H4080&    'Deep Orange
   mvarGasPeakColor = vbBlack
   mvarGasTripColor = vbBlack
   mvarFormationActualColor = vbBlack
   mvarFormationPrognosisColor = vbRed
   mvarPlugColor = &HC0C0C0   'Grey
   mvarBitColor = &H8080&     'Yellow
   mvarFluroColor = vbBlack
   mvarLWDColor = &H8000&     'Green
   mvarMudColor = vbBlack
   
   mvarCoringBackColor = vbWhite
   mvarLoggingBackColor = vbWhite
   mvarCuttingBackColor = vbWhite
   mvarGasBackColor = vbWhite
   mvarBitBackColor = vbWhite
   mvarFluroBackColor = vbWhite
   mvarLWDBackColor = vbWhite
   mvarSurveyBackColor = vbWhite
   mvarMudBackColor = vbWhite
   
   mvarTargetColor = vbRed
   mvarTargetLineColor = vbBlack
   mvarTargetTextColor = vbBlack
   
   mvarSectionBorderColor = &H808080   'Grey

   mvarLegendBorderColor = &H808080   'Grey
   mvarLegendBackColor = vbWhite
   mvarWellDetailsBorderColor = &H808080   'Grey
   mvarWellDetailsBackColor = vbWhite

   mvarUseMeasureDepth = True

End Sub
