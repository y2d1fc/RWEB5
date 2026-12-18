VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CLineObj"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Private mvarPointA As CSeriesPoint
Private mvarPointB As CSeriesPoint

'local variable(s) to hold property value(s)
Private mvarColor As Long
Private mvarSize As Integer
Private mvarVisible As Boolean
'Private mvarCaption As String
'Private mvarGradient As Double
Private mvarFont As CFont
Private mvarEnabled As Boolean
'Private mvarShowEquation As Boolean
'Private mvarShowRSquared As Boolean
'Private mvarForecastForward As Integer
'Private mvarForecastBackward As Integer
Private mvarLineStyle As DrawStyleConstants
'Private mvarSlope As Double
'Private mvarYSection As Double
'Private mvarRSquared As Double
'Private mvarLinearRegressionLine As Boolean
Private mvarMoved As Boolean
'Private mvarShowInLegend As Boolean
Private mvarLabel As String
'Private mvarShowGradient As Boolean
Private mvarShowLabel As Boolean
Private mvarLineType As LineTypeConstants
Private mvarDeleted As Boolean
'Private mvarNeedsRecalc As Boolean

'local variable(s) to hold property value(s)
Private mvarKey As Variant 'local copy

'Private mvarPoints As CSeriesPoints

Private mvarCaptionOffsetX As Double
Private mvarCaptionOffsetY As Double
Private mvarCaptionX As Double
Private mvarCaptionY As Double
Private mvarCaptionWidth As Double
Private mvarCaptionHeight As Double
Private mvarCaptionBorder As Boolean
Private mvarCaptionBackColor As Long
Private mvarCaptionBorderColor As Long
Private mvarCaptionTransparent As Boolean
Private mvarTagLineColor As Long
Private mvarTagLineStyle As DrawStyleConstants
Private mvarCaptionHzAlign As HAlignConstants
Private mvarCaptionVertAlign As VAlignConstants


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


Public Property Set Font(ByVal vData As CFont)
'used when assigning an Object to the property, on the left side of a Set statement.
'Syntax: Set x.Key = Form1
    Set mvarFont = vData
End Property
Public Property Get Font() As CFont
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.TrendlineLabel
   Set Font = mvarFont
End Property



'Public Property Let Caption(ByVal vData As String)
'    mvarCaption = vData
'End Property
'Public Property Get Caption() As String
'   Caption = mvarCaption
'End Property


'Public Property Let Gradient(ByVal vData As Double)
'    mvarGradient = vData
'End Property
'Public Property Get Gradient() As Double
'   Gradient = mvarGradient
'End Property


Public Property Let Color(ByVal vData As Long)
    mvarColor = vData
End Property
Public Property Get Color() As Long
   Color = mvarColor
End Property


Public Property Let Size(ByVal vData As Integer)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.TrendlineLabel = 5
    mvarSize = vData
End Property
Public Property Get Size() As Integer
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.TrendlineLabel
   Size = mvarSize
End Property


Public Property Let Visible(ByVal vData As Boolean)
    mvarVisible = vData
End Property
Public Property Get Visible() As Boolean
    Visible = mvarVisible
End Property


Public Property Get PointA() As CSeriesPoint
   If mvarPointA Is Nothing Then
      Set mvarPointA = New CSeriesPoint
   End If
   
   Set PointA = mvarPointA
End Property
Public Property Set PointA(vData As CSeriesPoint)
   Set mvarPointA = vData
End Property


Public Property Get PointB() As CSeriesPoint
   If mvarPointB Is Nothing Then
      Set mvarPointB = New CSeriesPoint
   End If
   
   Set PointB = mvarPointB
End Property
Public Property Set PointB(vData As CSeriesPoint)
   Set mvarPointB = vData
End Property


'Public Property Let ForecastForward(ByVal vData As Integer)
'    mvarForecastForward = vData
'End Property
'Public Property Get ForecastForward() As Integer
'    ForecastForward = mvarForecastForward
'End Property


'Public Property Let ForecastBackward(ByVal vData As Integer)
'    mvarForecastBackward = vData
'End Property
'Public Property Get ForecastBackward() As Integer
'    ForecastBackward = mvarForecastBackward
'End Property


Public Property Let LineStyle(ByVal vData As DrawStyleConstants)
    mvarLineStyle = vData
End Property
Public Property Get LineStyle() As DrawStyleConstants
    LineStyle = mvarLineStyle
End Property


Public Property Let Moved(ByVal vData As Boolean)
    mvarMoved = vData
End Property
Public Property Get Moved() As Boolean
   Moved = mvarMoved
End Property


Public Property Let Enabled(ByVal vData As Boolean)
    mvarEnabled = vData
End Property
Public Property Get Enabled() As Boolean
    Enabled = mvarEnabled
End Property


'Public Property Let ShowEquation(ByVal vData As Boolean)
'    mvarShowEquation = vData
'End Property
'Public Property Get ShowEquation() As Boolean
'    ShowEquation = mvarShowEquation
'End Property


'Public Property Let ShowRSquared(ByVal vData As Boolean)
'    mvarShowRSquared = vData
'End Property
'Public Property Get ShowRSquared() As Boolean
'    ShowRSquared = mvarShowRSquared
'End Property


'Public Property Let Slope(ByVal vData As Double)
'    mvarSlope = vData
'End Property
'Public Property Get Slope() As Double
'    Slope = mvarSlope
'End Property


'Public Property Let YSection(ByVal vData As Double)
'    mvarYSection = vData
'End Property
'Public Property Get YSection() As Double
'    YSection = mvarYSection
'End Property


'Public Property Let Rsquared(ByVal vData As Double)
'    mvarRSquared = vData
'End Property
'Public Property Get Rsquared() As Double
'    Rsquared = mvarRSquared
'End Property


'Public Property Let LinearRegressionLine(ByVal vData As Boolean)
'    mvarLinearRegressionLine = vData
'End Property
'Public Property Get LinearRegressionLine() As Boolean
'    LinearRegressionLine = mvarLinearRegressionLine
'End Property


'Public Property Let ShowInLegend(ByVal vData As Boolean)
'    mvarShowInLegend = vData
'End Property
'Public Property Get ShowInLegend() As Boolean
'    ShowInLegend = mvarShowInLegend
'End Property


Public Property Let Label(ByVal vData As String)
    mvarLabel = vData
End Property
Public Property Get Label() As String
    Label = mvarLabel
End Property


Public Property Get Deleted() As Boolean
   Deleted = mvarDeleted
End Property
Public Property Let Deleted(vData As Boolean)
   mvarDeleted = vData
End Property


'Public Property Get NeedsRecalc() As Boolean
'   NeedsRecalc = mvarNeedsRecalc
'End Property
'Public Property Let NeedsRecalc(vData As Boolean)
'   mvarNeedsRecalc = vData
'End Property


Public Property Get CaptionX() As Double
   CaptionX = mvarCaptionX
End Property
Public Property Let CaptionX(vData As Double)
   mvarCaptionX = vData
End Property
   
   
Public Property Get CaptionY() As Double
   CaptionY = mvarCaptionY
End Property
Public Property Let CaptionY(vData As Double)
   mvarCaptionY = vData
End Property


Public Property Get CaptionOffsetX() As Double
   CaptionOffsetX = mvarCaptionOffsetX
End Property
Public Property Let CaptionOffsetX(vData As Double)
   mvarCaptionOffsetX = vData
End Property
   
   
Public Property Get CaptionOffsetY() As Double
   CaptionOffsetY = mvarCaptionOffsetY
End Property
Public Property Let CaptionOffsetY(vData As Double)
   mvarCaptionOffsetY = vData
End Property
   
   
Public Property Get CaptionWidth() As Double
   CaptionWidth = mvarCaptionWidth
End Property
Public Property Let CaptionWidth(vData As Double)
   mvarCaptionWidth = vData
End Property
   
   
Public Property Get CaptionHeight() As Double
   CaptionHeight = mvarCaptionHeight
End Property
Public Property Let CaptionHeight(vData As Double)
   mvarCaptionHeight = vData
End Property
   
   
Public Property Get CaptionBorder() As Boolean
   CaptionBorder = mvarCaptionBorder
End Property
Public Property Let CaptionBorder(vData As Boolean)
   mvarCaptionBorder = vData
End Property


Public Property Get CaptionBackColor() As Long
   CaptionBackColor = mvarCaptionBackColor
End Property
Public Property Let CaptionBackColor(vData As Long)
   mvarCaptionBackColor = vData
End Property


Public Property Get CaptionBorderColor() As Long
   CaptionBorderColor = mvarCaptionBorderColor
End Property
Public Property Let CaptionBorderColor(vData As Long)
   mvarCaptionBorderColor = vData
End Property


Public Property Get CaptionTransparent() As Boolean
   CaptionTransparent = mvarCaptionTransparent
End Property
Public Property Let CaptionTransparent(vData As Boolean)
   mvarCaptionTransparent = vData
End Property


Public Property Let TagLineStyle(ByVal vData As DrawStyleConstants)
    mvarTagLineStyle = vData
End Property
Public Property Get TagLineStyle() As DrawStyleConstants
    TagLineStyle = mvarTagLineStyle
End Property

Public Property Let CaptionHzAlign(ByVal vData As HAlignConstants)
    mvarCaptionHzAlign = vData
End Property
Public Property Get CaptionHzAlign() As HAlignConstants
    CaptionHzAlign = mvarCaptionHzAlign
End Property

Public Property Let CaptionVertAlign(ByVal vData As VAlignConstants)
    mvarCaptionVertAlign = vData
End Property
Public Property Get CaptionVertAlign() As VAlignConstants
    CaptionVertAlign = mvarCaptionVertAlign
End Property

Public Property Let LineType(ByVal vData As LineTypeConstants)
    mvarLineType = vData
End Property
Public Property Get LineType() As LineTypeConstants
    LineType = mvarLineType
End Property


Public Property Let TagLineColor(ByVal vData As Long)
    mvarTagLineColor = vData
End Property
Public Property Get TagLineColor() As Long
    TagLineColor = mvarTagLineColor
End Property


Public Property Let ShowLabel(ByVal vData As Boolean)
    mvarShowLabel = vData
End Property
Public Property Get ShowLabel() As Boolean
    ShowLabel = mvarShowLabel
End Property

'Public Property Let ShowGradient(ByVal vData As Boolean)
'    mvarShowGradient = vData
'End Property
'Public Property Get ShowGradient() As Boolean
'    ShowGradient = mvarShowGradient
'End Property


'Public Property Get Points() As CSeriesPoints
'   If mvarPoints Is Nothing Then
'      Set mvarPoints = New CSeriesPoints
'   End If
'
'   Set Points = mvarPoints
'End Property
'Public Property Set Points(vData As CSeriesPoints)
'   Set mvarPoints = vData
'End Property


Private Sub Class_Initialize()
   Set mvarPointA = New CSeriesPoint
   Set mvarPointB = New CSeriesPoint
   
   mvarColor = vbBlack
   mvarSize = 1
   mvarVisible = False
   mvarEnabled = True
   mvarLabel = ""
'   mvarGradient = 0
   mvarLineType = ltHorizontal
   
'   mvarForecastForward = 0
'   mvarForecastBackward = 0
   mvarLineStyle = vbSolid
   
   mvarMoved = False
   
'   mvarShowEquation = False
'   mvarShowRSquared = False
'   mvarLinearRegressionLine = False
   
'   mvarShowInLegend = False
'   mvarTrendLabel = ""
   
   Set mvarFont = New CFont
   
   mvarDeleted = False
'   mvarNeedsRecalc = False
   
'   Set mvarPoints = New CSeriesPoints

   mvarCaptionX = 0
   mvarCaptionY = 0
   mvarCaptionOffsetX = 0
   mvarCaptionOffsetY = 0
   mvarCaptionWidth = 0
   mvarCaptionHeight = 0
   mvarCaptionBorder = True
   mvarCaptionBackColor = vbWhite
   mvarCaptionBorderColor = vbBlack
   mvarCaptionTransparent = False

   mvarCaptionHzAlign = hAlignRight
   mvarCaptionVertAlign = vAlignNone
   
   mvarTagLineColor = &H808080   'Grey
   mvarTagLineStyle = vbDash

'   mvarShowGradient = False
   mvarShowLabel = True
End Sub


Private Sub Class_Terminate()
   If Not (mvarPointA Is Nothing) Then
      Set mvarPointA = Nothing
   End If
   If Not (mvarPointB Is Nothing) Then
      Set mvarPointB = Nothing
   End If
    
   If Not (mvarFont Is Nothing) Then
      Set mvarFont = Nothing
   End If

'   If Not (mvarPoints Is Nothing) Then
'      Set mvarPoints = Nothing
'   End If

End Sub

