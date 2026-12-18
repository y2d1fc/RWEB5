VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CSeries"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Member0" ,"CSeriesPoints"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Option Explicit

Private mvarSeriesPoints As CSeriesPoints
Private mvarTrendPoints As CSeriesPoints


'local variable(s) to hold property value(s)
Private mvarSeriesLabel As String
Private mvarTrendlineLabel As String
Private mvarTrendlineColor As Long
Private mvarTrendlineSize As Integer
Private mvarSeriesShape As ShapeTypeConstants
Private mvarSeriesShapeColor As Long
Private mvarSeriesShapeSize As Single
Private mvarShowTrendline As Boolean
Private mvarTrendA As CSeriesPoint
Private mvarTrendB As CSeriesPoint
'local variable(s) to hold property value(s)
Private mvarKey As Variant 'local copy
Private mvarShowDataLabel As Boolean
Private mvarDataLabelContents As DataLabelConstants
Private mvarDataLabelFont As CFont
Private mvarDataLabelHorizontalPos As HPositionConstants
Private mvarDataLabelVerticalPos As VPositionConstants
Private mvarTrendForecastForward As Integer
Private mvarTrendForecastBackward As Integer
Private mvarTrendLineStyle As DrawStyleConstants
Private mvarShowInLegend As Boolean

Private mvarShowMarkers As Boolean
Private mvarShowLine As Boolean
Private mvarLineStyle As DrawStyleConstants
Private mvarLineColor As Long
Private mvarLineSize As Single

Private mvarMarkerBorder As Boolean
Private mvarMarkerBorderColor As Long

Private mvarLocked As Boolean
Private mvarScaleMinX As Double
Private mvarScaleMaxX As Double
Private mvarScaleXReverse As Boolean

Private mvarSpecialSeries As Boolean
Private mvarVisible As Boolean

Private mvarDeleted As Boolean
Private mvarCreated As Boolean

Private mvarShiftDepth As Double
Private mvarShiftPressure As Double
Private mvarCanShift As Boolean

Private mvarXLabel As String
Private mvarYLabel As String
Private mvarTipOrderXY As Boolean
Private mvarXUOM As String
Private mvarYUOM As String
Private mvarXDecimals As Long
Private mvarYDecimals As Long
Private mvarXFormat As String
Private mvarYFormat As String

Private mvarAllowLineStyle As Boolean

Public Property Let Key(ByVal vData As Variant)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Key = 5
    mvarKey = vData
End Property


Public Property Set Key(ByVal vData As Variant)
'used when assigning an Object to the property, on the left side of a Set statement.
'Syntax: Set x.Key = Form1
    Set mvarKey = vData
End Property



Public Property Get Key() As Variant
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Key
    If IsObject(mvarKey) Then
        Set Key = mvarKey
    Else
        Key = mvarKey
    End If
End Property





Public Property Let TrendlineLabel(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.TrendlineLabel = 5
    mvarTrendlineLabel = vData
End Property
Public Property Get TrendlineLabel() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.TrendlineLabel
   TrendlineLabel = mvarTrendlineLabel
End Property


Public Property Let SeriesLabel(ByVal vData As String)
    mvarSeriesLabel = vData
End Property
Public Property Get SeriesLabel() As String
    SeriesLabel = mvarSeriesLabel
End Property


Public Property Let ShowDataLabel(ByVal vData As Boolean)
    mvarShowDataLabel = vData
End Property
Public Property Get ShowDataLabel() As Boolean
    ShowDataLabel = mvarShowDataLabel
End Property


Public Property Let ShowInLegend(ByVal vData As Boolean)
    mvarShowInLegend = vData
End Property
Public Property Get ShowInLegend() As Boolean
    ShowInLegend = mvarShowInLegend
End Property


Public Property Let ShowMarkers(ByVal vData As Boolean)
    mvarShowMarkers = vData
End Property
Public Property Get ShowMarkers() As Boolean
    ShowMarkers = mvarShowMarkers
End Property

Public Property Let DataLabelContents(ByVal vData As DataLabelConstants)
    mvarDataLabelContents = vData
End Property
Public Property Get DataLabelContents() As DataLabelConstants
    DataLabelContents = mvarDataLabelContents
End Property


Public Property Let DataLabelHorizontalPos(ByVal vData As HPositionConstants)
    mvarDataLabelHorizontalPos = vData
End Property
Public Property Get DataLabelHorizontalPos() As HPositionConstants
    DataLabelHorizontalPos = mvarDataLabelHorizontalPos
End Property


Public Property Let DataLabelVerticalPos(ByVal vData As VPositionConstants)
    mvarDataLabelVerticalPos = vData
End Property
Public Property Get DataLabelVerticalPos() As VPositionConstants
    DataLabelVerticalPos = mvarDataLabelVerticalPos
End Property


Public Property Let TrendlineColor(ByVal vData As Long)
    mvarTrendlineColor = vData
End Property
Public Property Get TrendlineColor() As Long
    TrendlineColor = mvarTrendlineColor
End Property


Public Property Let TrendlineSize(ByVal vData As Integer)
    mvarTrendlineSize = vData
End Property
Public Property Get TrendlineSize() As Integer
    TrendlineSize = mvarTrendlineSize
End Property


Public Property Let SeriesShape(ByVal vData As ShapeTypeConstants)
    mvarSeriesShape = vData
End Property
Public Property Get SeriesShape() As ShapeTypeConstants
    SeriesShape = mvarSeriesShape
End Property


Public Property Let SeriesShapeColor(ByVal vData As Long)
    mvarSeriesShapeColor = vData
End Property
Public Property Get SeriesShapeColor() As Long
    SeriesShapeColor = mvarSeriesShapeColor
End Property


Public Property Let SeriesShapeSize(ByVal vData As Single)
    mvarSeriesShapeSize = vData
End Property
Public Property Get SeriesShapeSize() As Single
    SeriesShapeSize = mvarSeriesShapeSize
End Property


Public Property Let ShowTrendline(ByVal vData As Boolean)
    mvarShowTrendline = vData
End Property
Public Property Get ShowTrendline() As Boolean
    ShowTrendline = mvarShowTrendline
End Property


Public Property Let TrendForecastForward(ByVal vData As Integer)
    mvarTrendForecastForward = vData
End Property
Public Property Get TrendForecastForward() As Integer
    TrendForecastForward = mvarTrendForecastForward
End Property


Public Property Let TrendForecastBackward(ByVal vData As Integer)
    mvarTrendForecastBackward = vData
End Property
Public Property Get TrendForecastBackward() As Integer
    TrendForecastBackward = mvarTrendForecastBackward
End Property


Public Property Let TrendLineStyle(ByVal vData As DrawStyleConstants)
    mvarTrendLineStyle = vData
End Property
Public Property Get TrendLineStyle() As DrawStyleConstants
    TrendLineStyle = mvarTrendLineStyle
End Property


Public Property Let ShowLine(ByVal vData As Boolean)
    mvarShowLine = vData
End Property
Public Property Get ShowLine() As Boolean
    ShowLine = mvarShowLine
End Property

Public Property Let LineStyle(ByVal vData As DrawStyleConstants)
    mvarLineStyle = vData
End Property
Public Property Get LineStyle() As DrawStyleConstants
    LineStyle = mvarLineStyle
End Property

Public Property Let LineColor(ByVal vData As Long)
    mvarLineColor = vData
End Property
Public Property Get LineColor() As Long
    LineColor = mvarLineColor
End Property
   
Public Property Let LineSize(ByVal vData As Single)
    mvarLineSize = vData
End Property
Public Property Get LineSize() As Single
    LineSize = mvarLineSize
End Property

Public Property Let Locked(ByVal vData As Boolean)
    mvarLocked = vData
End Property
Public Property Get Locked() As Boolean
    Locked = mvarLocked
End Property

Public Property Let ScaleMinX(ByVal vData As Double)
    mvarScaleMinX = vData
End Property
Public Property Get ScaleMinX() As Double
    ScaleMinX = mvarScaleMinX
End Property

Public Property Let ScaleMaxX(ByVal vData As Double)
    mvarScaleMaxX = vData
End Property
Public Property Get ScaleMaxX() As Double
    ScaleMaxX = mvarScaleMaxX
End Property

Public Property Let ScaleXReverse(ByVal vData As Boolean)
    mvarScaleXReverse = vData
End Property
Public Property Get ScaleXReverse() As Boolean
    ScaleXReverse = mvarScaleXReverse
End Property

Public Property Let MarkerBorder(ByVal vData As Boolean)
    mvarMarkerBorder = vData
End Property
Public Property Get MarkerBorder() As Boolean
    MarkerBorder = mvarMarkerBorder
End Property

Public Property Let MarkerBorderColor(ByVal vData As Long)
    mvarMarkerBorderColor = vData
End Property
Public Property Get MarkerBorderColor() As Long
    MarkerBorderColor = mvarMarkerBorderColor
End Property

Public Property Let SpecialSeries(ByVal vData As Boolean)
    mvarSpecialSeries = vData
End Property
Public Property Get SpecialSeries() As Boolean
    SpecialSeries = mvarSpecialSeries
End Property

Public Property Let Visible(ByVal vData As Boolean)
    mvarVisible = vData
End Property
Public Property Get Visible() As Boolean
    Visible = mvarVisible
End Property

Public Property Get SeriesPoints() As CSeriesPoints
   If mvarSeriesPoints Is Nothing Then
      Set mvarSeriesPoints = New CSeriesPoints
   End If
   
   Set SeriesPoints = mvarSeriesPoints
End Property


Public Property Set SeriesPoints(vData As CSeriesPoints)
   Set mvarSeriesPoints = vData
End Property


Public Property Get TrendPoints() As CSeriesPoints
   If mvarTrendPoints Is Nothing Then
      Set mvarTrendPoints = New CSeriesPoints
   End If
   
   Set TrendPoints = mvarTrendPoints
End Property


Public Property Set TrendPoints(vData As CSeriesPoints)
   Set mvarTrendPoints = vData
End Property


Public Property Get TrendA() As CSeriesPoint
   If mvarTrendA Is Nothing Then
      Set mvarTrendA = New CSeriesPoint
   End If
   
   Set TrendA = mvarTrendA
End Property
Public Property Set TrendA(vData As CSeriesPoint)
   Set mvarTrendA = vData
End Property


Public Property Get TrendB() As CSeriesPoint
   If mvarTrendB Is Nothing Then
      Set mvarTrendB = New CSeriesPoint
   End If
   
   Set TrendB = mvarTrendB
End Property
Public Property Set TrendB(vData As CSeriesPoint)
   Set mvarTrendB = vData
End Property


Public Property Get DataLabelFont() As CFont
   If mvarDataLabelFont Is Nothing Then
      Set mvarDataLabelFont = New CFont
   End If
   
   Set DataLabelFont = mvarDataLabelFont
End Property
Public Property Set DataLabelFont(vData As CFont)
   Set mvarDataLabelFont = vData
End Property


Public Property Get Created() As Boolean
   Created = mvarCreated
End Property
Public Property Let Created(vData As Boolean)
   mvarCreated = vData
End Property


Public Property Get Deleted() As Boolean
   Deleted = mvarDeleted
End Property
Public Property Let Deleted(vData As Boolean)
   mvarDeleted = vData
End Property


Public Property Get ShiftDepth() As Double
   ShiftDepth = mvarShiftDepth
End Property
Public Property Let ShiftDepth(vData As Double)
   mvarShiftDepth = vData
End Property

Public Property Get ShiftPressure() As Double
   ShiftPressure = mvarShiftPressure
End Property
Public Property Let ShiftPressure(vData As Double)
   mvarShiftPressure = vData
End Property

Public Property Get CanShift() As Boolean
   CanShift = mvarCanShift
End Property
Public Property Let CanShift(vData As Boolean)
   mvarCanShift = vData
End Property


Public Property Get XLabel() As String
   XLabel = mvarXLabel
End Property
Public Property Let XLabel(vData As String)
   mvarXLabel = vData
End Property

Public Property Get YLabel() As String
   YLabel = mvarYLabel
End Property
Public Property Let YLabel(vData As String)
   mvarYLabel = vData
End Property

Public Property Get TipOrderXY() As Boolean
   TipOrderXY = mvarTipOrderXY
End Property
Public Property Let TipOrderXY(vData As Boolean)
   mvarTipOrderXY = vData
End Property

Public Property Get XUOM() As String
   XUOM = mvarXUOM
End Property
Public Property Let XUOM(vData As String)
   mvarXUOM = vData
End Property

Public Property Get YUOM() As String
   YUOM = mvarYUOM
End Property
Public Property Let YUOM(vData As String)
   mvarYUOM = vData
End Property

Public Property Get XDecimals() As Long
   XDecimals = mvarXDecimals
End Property
Public Property Let XDecimals(vData As Long)
   mvarXDecimals = vData
   mvarXFormat = "0"
   If mvarXDecimals > 0 Then
      mvarXFormat = mvarXFormat & "." & String$(mvarXDecimals, "0")
   End If
End Property

Public Property Get YDecimals() As Long
   YDecimals = mvarYDecimals
End Property
Public Property Let YDecimals(vData As Long)
   mvarYDecimals = vData
   mvarYFormat = "0"
   If mvarYDecimals > 0 Then
      mvarYFormat = mvarYFormat & "." & String$(mvarYDecimals, "0")
   End If
End Property

Public Property Get XFormat() As String
   XFormat = mvarXFormat
End Property
Public Property Let XFormat(vData As String)
   mvarXFormat = vData
End Property

Public Property Get YFormat() As String
   YFormat = mvarYFormat
End Property
Public Property Let YFormat(vData As String)
   mvarYFormat = vData
End Property

Public Property Get AllowLineStyle() As Boolean
   AllowLineStyle = mvarAllowLineStyle
End Property
Public Property Let AllowLineStyle(vData As Boolean)
   mvarAllowLineStyle = vData
End Property


Private Sub Class_Initialize()
   Set mvarSeriesPoints = New CSeriesPoints
   Set mvarTrendPoints = New CSeriesPoints
   
   Set mvarTrendA = New CSeriesPoint
   Set mvarTrendB = New CSeriesPoint
   
   Set mvarDataLabelFont = New CFont
   
   mvarTrendlineColor = vbBlack
   mvarTrendlineSize = 1
   mvarSeriesShape = stCircle
   mvarSeriesShapeColor = vbBlack
   mvarSeriesShapeSize = 3
   mvarShowTrendline = False
   mvarShowDataLabel = False
   mvarDataLabelContents = dlXValue
   mvarDataLabelHorizontalPos = hPositionRight
   mvarDataLabelVerticalPos = vPositionBelow

   mvarTrendForecastForward = 0
   mvarTrendForecastBackward = 0

   mvarTrendLineStyle = vbSolid

   'mvarTrendLabelContents = tlUser
   mvarShowInLegend = True
   mvarShowMarkers = True

   mvarShowLine = False
   mvarLineStyle = vbSolid
   mvarLineColor = vbBlack
   mvarLineSize = 1

   mvarLocked = True
   mvarScaleMinX = 0
   mvarScaleMaxX = 10
   mvarScaleXReverse = False
   
   mvarMarkerBorder = False
   mvarMarkerBorderColor = vbBlack

   mvarSpecialSeries = False
   mvarVisible = True
   mvarDeleted = False
   mvarCreated = True

   mvarShiftDepth = 0
   mvarShiftPressure = 0
   mvarCanShift = False

   mvarXLabel = "X"
   mvarYLabel = "Y"
   mvarTipOrderXY = True
   mvarXUOM = ""
   mvarYUOM = ""
   mvarXDecimals = 3
   mvarYDecimals = 3
   mvarXFormat = "0.000"
   mvarYFormat = "0.000"
   mvarAllowLineStyle = True
End Sub


Private Sub Class_Terminate()
    Set mvarSeriesPoints = Nothing
    Set mvarTrendPoints = Nothing
    Set mvarTrendA = Nothing
    Set mvarTrendB = Nothing
    Set mvarDataLabelFont = Nothing
End Sub

