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

' ##MODULE_SUMMARY Describes a CLineObj object.

Private mvarPointA As CSeriesPoint
Private mvarPointB As CSeriesPoint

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

Private mvarKey As Variant 'local copy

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


' ##SUMMARY The Key property.
' ##RETURNS A Variant containing the key of the CLineObj object.
Public Property Get Key() As Variant
    If IsObject(mvarKey) Then
        Set Key = mvarKey
    Else
        Key = mvarKey
    End If
End Property
Public Property Set Key(ByVal vData As Variant)
    Set mvarKey = vData
End Property
Public Property Let Key(ByVal vData As Variant)
    mvarKey = vData
End Property


' ##SUMMARY The Font object
' ##RETURNS A %CFont Class:PDSIGraphing~CFont% instance that represents the GraphLabel font.
Public Property Get Font() As CFont
   Set Font = mvarFont
End Property
Public Property Set Font(ByVal vData As CFont)
    Set mvarFont = vData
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

' ##SUMMARY Gets or sets a value that indicates the color of the <STRONG>CLineObj</STRONG> object.
' ##RETURNS A Long indicating the color of the line.
Public Property Get Color() As Long
   Color = mvarColor
End Property
Public Property Let Color(ByVal vData As Long)
    mvarColor = vData
End Property


' ##SUMMARY Gets or sets a value that indicates the thickness of the <STRONG>CLineObj</STRONG> object.
' ##RETURNS An Integer indicating the thickness of the line.
Public Property Get Size() As Integer
   Size = mvarSize
End Property
Public Property Let Size(ByVal vData As Integer)
    mvarSize = vData
End Property


' ##SUMMARY Gets or sets a value that indicates the visibility status of the <STRONG>CLineObj</STRONG> object.
' ##RETURNS A Boolean indicating the visibility of the line.
Public Property Get Visible() As Boolean
    Visible = mvarVisible
End Property
Public Property Let Visible(ByVal vData As Boolean)
    mvarVisible = vData
End Property


' ##SUMMARY Gets or sets an object that indicates the starting position of the <STRONG>CLineObj</STRONG> object.
' ##RETURNS A CSeriesPoint indicating the starting position of the line.
Public Property Get PointA() As CSeriesPoint
   If mvarPointA Is Nothing Then
      Set mvarPointA = New CSeriesPoint
   End If
   
   Set PointA = mvarPointA
End Property
Public Property Set PointA(vData As CSeriesPoint)
   Set mvarPointA = vData
End Property


' ##SUMMARY Gets or sets an object that indicates the ending position of the <STRONG>CLineObj</STRONG> object.
' ##RETURNS A CSeriesPoint indicating the ending position of the line.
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


' ##SUMMARY Gets or sets a value that indicates the drawing style of the <STRONG>CLineObj</STRONG> object.
' ##RETURNS A DrawStyle constant indicating the rendering style of the line.
Public Property Get LineStyle() As DrawStyleConstants
    LineStyle = mvarLineStyle
End Property
Public Property Let LineStyle(ByVal vData As DrawStyleConstants)
    mvarLineStyle = vData
End Property


' ##SUMMARY Gets or sets an value that indicates whether the line has moved.
' ##RETURNS A Boolean indicating the line has been moved since created. This will be in response to the user dragging the line

Public Property Get Moved() As Boolean
   Moved = mvarMoved
End Property
Public Property Let Moved(ByVal vData As Boolean)
    mvarMoved = vData
End Property

' ##SUMMARY Gets or sets a value that indicates the enabled status of the <STRONG>CLineObj</STRONG> object.
' ##RETURNS A Boolean that represents the enabled state of the line.
Public Property Get Enabled() As Boolean
    Enabled = mvarEnabled
End Property
Public Property Let Enabled(ByVal vData As Boolean)
    mvarEnabled = vData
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


' ##SUMMARY Gets or sets a value that indicates the label of the <STRONG>CLineObj</STRONG> object.
' ##RETURNS A String that represents the enabled state of the line.
Public Property Get Label() As String
    Label = mvarLabel
End Property
Public Property Let Label(ByVal vData As String)
    mvarLabel = vData
End Property


' ##SUMMARY Gets or sets a value that indicates whether the line should be removed from its collection.
' ##RETURNS A Boolean that represents the deletion status of the line.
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


' ##SUMMARY Gets or sets a value that indicates the leftmost position of the caption for the <STRONG>CLineObj</STRONG> object.
' ##RETURNS A Double that represents the leftmost position of the caption associated with the line.
' ##REMARKS The CaptionX property will be calculated based on CaptionHzAlign property
Public Property Get CaptionX() As Double
   CaptionX = mvarCaptionX
End Property
Public Property Let CaptionX(vData As Double)
   mvarCaptionX = vData
End Property
   
   
' ##SUMMARY Gets or sets a value that indicates the topmost position of the caption for the <STRONG>CLineObj</STRONG> object.
' ##RETURNS A Double that represents the topmost position of the caption associated with the line.
' ##REMARKS The CaptionY property will be calculated based on CaptionVertAlign property
Public Property Get CaptionY() As Double
   CaptionY = mvarCaptionY
End Property
Public Property Let CaptionY(vData As Double)
   mvarCaptionY = vData
End Property


' ##SUMMARY Gets or sets a value that indicates the offset from the leftmost position of the caption for the <STRONG>CLineObj</STRONG> object.
' ##RETURNS A Double that represents the offset from the leftmost position where the caption will be rendered.
Public Property Get CaptionOffsetX() As Double
   CaptionOffsetX = mvarCaptionOffsetX
End Property
Public Property Let CaptionOffsetX(vData As Double)
   mvarCaptionOffsetX = vData
End Property
   
   
' ##SUMMARY Gets or sets a value that indicates the offset from the topmost position of the caption for the <STRONG>CLineObj</STRONG> object.
' ##RETURNS A Double that represents the offset from the topmost position where the caption will be rendered.
Public Property Get CaptionOffsetY() As Double
   CaptionOffsetY = mvarCaptionOffsetY
End Property
Public Property Let CaptionOffsetY(vData As Double)
   mvarCaptionOffsetY = vData
End Property
   
   
' ##SUMMARY Gets or sets a value that indicates the width of the caption for the <STRONG>CLineObj</STRONG> object.
' ##RETURNS A Double that represents the width of the caption.
Public Property Get CaptionWidth() As Double
   CaptionWidth = mvarCaptionWidth
End Property
Public Property Let CaptionWidth(vData As Double)
   mvarCaptionWidth = vData
End Property
   
   
' ##SUMMARY Gets or sets a value that indicates the height of the caption for the <STRONG>CLineObj</STRONG> object.
' ##RETURNS A Double that represents the height of the caption.
Public Property Get CaptionHeight() As Double
   CaptionHeight = mvarCaptionHeight
End Property
Public Property Let CaptionHeight(vData As Double)
   mvarCaptionHeight = vData
End Property
   
   
' ##SUMMARY Gets or sets a value that indicates if the caption should be rendered with a sourrounding border.
' ##RETURNS A Boolean that represents whether the caption should render with a border.
Public Property Get CaptionBorder() As Boolean
   CaptionBorder = mvarCaptionBorder
End Property
Public Property Let CaptionBorder(vData As Boolean)
   mvarCaptionBorder = vData
End Property


' ##SUMMARY Gets or sets a value that indicates the background color of the caption for the <STRONG>CLineObj</STRONG> object.
' ##RETURNS A Long that represents the backgound color of the caption.
Public Property Get CaptionBackColor() As Long
   CaptionBackColor = mvarCaptionBackColor
End Property
Public Property Let CaptionBackColor(vData As Long)
   mvarCaptionBackColor = vData
End Property


' ##SUMMARY Gets or sets a value that indicates the border color of the caption for the <STRONG>CLineObj</STRONG> object.
' ##RETURNS A Long that represents the border color of the caption.
Public Property Get CaptionBorderColor() As Long
   CaptionBorderColor = mvarCaptionBorderColor
End Property
Public Property Let CaptionBorderColor(vData As Long)
   mvarCaptionBorderColor = vData
End Property


' ##SUMMARY Gets or sets a value that indicates whether the background of the caption for the <STRONG>CLineObj</STRONG> object should be transparent.
' ##RETURNS A Boolean that represents the backgound of the caption transparency status.
Public Property Get CaptionTransparent() As Boolean
   CaptionTransparent = mvarCaptionTransparent
End Property
Public Property Let CaptionTransparent(vData As Boolean)
   mvarCaptionTransparent = vData
End Property


' ##SUMMARY Gets or sets a value that indicates the background color of the caption for the <STRONG>CLineObj</STRONG> object.
' ##RETURNS A DrawStyle constanst that represents the style of the tag line.
' ##REMARKS A Tag line will only display if the caption is offset from default alignment (ie usually this indicates user has dragged the caption).
Public Property Get TagLineStyle() As DrawStyleConstants
    TagLineStyle = mvarTagLineStyle
End Property
Public Property Let TagLineStyle(ByVal vData As DrawStyleConstants)
    mvarTagLineStyle = vData
End Property

' ##SUMMARY Gets or sets a value that indicates the horizontal alignment of the caption for the <STRONG>CLineObj</STRONG> object.
' ##RETURNS A HAlign constanst that represents the horizontal alignment of the caption to the line.
Public Property Get CaptionHzAlign() As HAlignConstants
    CaptionHzAlign = mvarCaptionHzAlign
End Property
Public Property Let CaptionHzAlign(ByVal vData As HAlignConstants)
    mvarCaptionHzAlign = vData
End Property

' ##SUMMARY Gets or sets a value that indicates the vertical alignment of the caption for the <STRONG>CLineObj</STRONG> object.
' ##RETURNS A VAlign constanst that represents the vertical alignment of the caption to the line.
Public Property Get CaptionVertAlign() As VAlignConstants
    CaptionVertAlign = mvarCaptionVertAlign
End Property
Public Property Let CaptionVertAlign(ByVal vData As VAlignConstants)
    mvarCaptionVertAlign = vData
End Property

' ##SUMMARY Gets or sets a value that indicates the type of <STRONG>CLineObj</STRONG> object.
' ##RETURNS A LineType constanst that represents the type of line.
Public Property Get LineType() As LineTypeConstants
    LineType = mvarLineType
End Property
Public Property Let LineType(ByVal vData As LineTypeConstants)
    mvarLineType = vData
End Property


' ##SUMMARY Gets or sets a value that indicates the color of the tag line linking the caption and line of the <STRONG>CLineObj</STRONG> object.
' ##RETURNS A Long that represents the color of the tag line.
Public Property Get TagLineColor() As Long
    TagLineColor = mvarTagLineColor
End Property
Public Property Let TagLineColor(ByVal vData As Long)
    mvarTagLineColor = vData
End Property


' ##SUMMARY Gets or sets a value that indicates whether the caption of the <STRONG>CLineObj</STRONG> object is rendered.
' ##RETURNS A Boolean that represents the visibility status of the line caption.
Public Property Get ShowLabel() As Boolean
    ShowLabel = mvarShowLabel
End Property
Public Property Let ShowLabel(ByVal vData As Boolean)
    mvarShowLabel = vData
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

