VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CLine"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_HelpID = 3004
Attribute VB_Description = "PDSIGraphing.CLine"
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Option Explicit

' ##MODULE_SUMMARY Describes a CLine object.

Private mvarCaption As String
Private mvarColor As Long
Private mvarPtA As CSeriesPoint
Private mvarPtB As CSeriesPoint
Private mvarFont As CFont
Private mvarLineStyle As DrawStyleConstants
Private mvarSize As Integer
Private mvarLabelHorizontalPos As HPositionConstants
Private mvarLabelVerticalPos As VPositionConstants
Private mvarLabel As CGraphLabel
Private mvarX As Double
Private mvarY As Double
Private mvarWidth As Double
Private mvarHeight As Double

Private mvarTagLineVisible As Boolean
Private mvarTagLineColor As Long
Private mvarTagLineStyle As DrawStyleConstants
Private mvarTagLineSize As Integer


' ##SUMMARY Gets or sets a CGraphLabel object for the <STRONG>CLine</STRONG> object.
' ##RETURNS A CGraphLabel object containing the label for the CLine object.
Public Property Get Label() As CGraphLabel
Attribute Label.VB_HelpID = 3006
    Set Label = mvarLabel
End Property
Public Property Set Label(ByVal vData As CGraphLabel)
    Set mvarLabel = vData
End Property


' ##SUMMARY Gets or sets a value that indicates the vertical positioning for the label of the <STRONG>CLine<STRONG>object.
' ##RETURNS A VPositionConstant that represents the vertical positioning of the label.
Public Property Get LabelVerticalPos() As VPositionConstants
Attribute LabelVerticalPos.VB_HelpID = 3008
    LabelVerticalPos = mvarLabelVerticalPos
End Property
Public Property Let LabelVerticalPos(ByVal vData As VPositionConstants)
    mvarLabelVerticalPos = vData
End Property


' ##SUMMARY Gets or sets a value that indicates the horizontal positioning for the label of the <STRONG>CLine<STRONG>object.
' ##RETURNS A HPositionConstant that represents the horizontal positioning of the label.
Public Property Get LabelHorizontalPos() As HPositionConstants
Attribute LabelHorizontalPos.VB_HelpID = 3010
    LabelHorizontalPos = mvarLabelHorizontalPos
End Property
Public Property Let LabelHorizontalPos(ByVal vData As HPositionConstants)
    mvarLabelHorizontalPos = vData
End Property


' ##SUMMARY Gets or sets a value that indicates the X positioning of the <STRONG>CLine<STRONG>object.
' ##RETURNS A Double that represents the X positioning.
Public Property Get X() As Double
Attribute X.VB_HelpID = 3012
    X = mvarX
End Property
Public Property Let X(ByVal vData As Double)
    mvarX = vData
End Property

' ##SUMMARY Gets or sets a value that indicates the Y positioning of the <STRONG>CLine<STRONG>object.
' ##RETURNS A Double that represents the Y positioning.
Public Property Get Y() As Double
Attribute Y.VB_HelpID = 3014
    Y = mvarY
End Property
Public Property Let Y(ByVal vData As Double)
    mvarY = vData
End Property

' ##SUMMARY Gets or sets a value that indicates the width of the <STRONG>CLine<STRONG>object.
' ##RETURNS A Double that represents the width.
Public Property Get Width() As Double
Attribute Width.VB_HelpID = 3016
    Width = mvarWidth
End Property
Public Property Let Width(ByVal vData As Double)
    mvarWidth = vData
End Property

' ##SUMMARY Gets or sets a value that indicates the height of the <STRONG>CLine<STRONG>object.
' ##RETURNS A Double that represents the height.
Public Property Get Height() As Double
Attribute Height.VB_HelpID = 3018
    Height = mvarHeight
End Property
Public Property Let Height(ByVal vData As Double)
    mvarHeight = vData
End Property


' ##SUMMARY Gets or sets a value that indicates the size of the <STRONG>CLine<STRONG>object.
' ##RETURNS An Integer that represents the size.
Public Property Get Size() As Integer
Attribute Size.VB_HelpID = 3020
    Size = mvarSize
End Property
Public Property Let Size(ByVal vData As Integer)
    mvarSize = vData
End Property


' ##SUMMARY Gets or sets a value that indicates the DrawStyle of the <STRONG>CLine<STRONG>object.
' ##RETURNS A DrawStyle constant that represents rendering style the line.
Public Property Get LineStyle() As DrawStyleConstants
Attribute LineStyle.VB_HelpID = 3022
    LineStyle = mvarLineStyle
End Property
Public Property Let LineStyle(ByVal vData As DrawStyleConstants)
    mvarLineStyle = vData
End Property


' ##SUMMARY Gets or sets a font object for the <STRONG>CLine</STRONG> object.
' ##RETURNS A %CFont Class:PDSIGraphing~CFont% instance that represents the line font.
Public Property Get Font() As CFont
Attribute Font.VB_HelpID = 3024
    Set Font = mvarFont
End Property
Public Property Set Font(ByVal vData As CFont)
    Set mvarFont = vData
End Property


' ##SUMMARY Gets or sets a point object for the end point of the <STRONG>CLine</STRONG> object.
' ##RETURNS A CSeriesPoint instance that represents the end point of the line.
Public Property Get PtB() As CSeriesPoint
Attribute PtB.VB_HelpID = 3026
    Set PtB = mvarPtB
End Property
Public Property Set PtB(ByVal vData As CSeriesPoint)
    Set mvarPtB = vData
End Property


' ##SUMMARY Gets or sets a point object for the start point of the <STRONG>CLine</STRONG> object.
' ##RETURNS A CSeriesPoint instance that represents the start point of the line.
Public Property Get PtA() As CSeriesPoint
Attribute PtA.VB_HelpID = 3028
    Set PtA = mvarPtA
End Property
Public Property Set PtA(ByVal vData As CSeriesPoint)
    Set mvarPtA = vData
End Property


' ##SUMMARY Gets or sets a value that indicates the color of the <STRONG>CLine<STRONG>object.
' ##RETURNS A Long that represents the color the line.
Public Property Get Color() As Long
Attribute Color.VB_HelpID = 3030
    Color = mvarColor
End Property
Public Property Let Color(ByVal vData As Long)
    mvarColor = vData
End Property


' ##SUMMARY Gets or sets a value that indicates the associated caption of the <STRONG>CLine<STRONG>object.
' ##RETURNS A String that represents the caption the line.
Public Property Get Caption() As String
Attribute Caption.VB_HelpID = 3032
    Caption = mvarCaption
End Property
Public Property Let Caption(ByVal vData As String)
    mvarCaption = vData
End Property


' ##SUMMARY Gets or sets a value that indicates the tag line visibility of the <STRONG>CLine<STRONG>object.
' ##RETURNS A Boolean that represents the visibility of the tag line.
Public Property Get TagLineVisible() As Boolean
Attribute TagLineVisible.VB_HelpID = 3034
    TagLineVisible = mvarTagLineVisible
End Property
Public Property Let TagLineVisible(ByVal vData As Boolean)
    mvarTagLineVisible = vData
End Property


' ##SUMMARY Gets or sets a value that indicates the color of the tag line of the <STRONG>CLine<STRONG>object.
' ##RETURNS A Long that represents the visibility of the tag line.
Public Property Get TagLineColor() As Long
Attribute TagLineColor.VB_HelpID = 3036
    TagLineColor = mvarTagLineColor
End Property
Public Property Let TagLineColor(ByVal vData As Long)
    mvarTagLineColor = vData
End Property


' ##SUMMARY Gets or sets a value that indicates the DrawStyle of the tag line of the <STRONG>CLine<STRONG>object.
' ##RETURNS A DrawStyle constant for rendering the tag line.
Public Property Get TagLineStyle() As DrawStyleConstants
Attribute TagLineStyle.VB_HelpID = 3038
    TagLineStyle = mvarTagLineStyle
End Property
Public Property Let TagLineStyle(ByVal vData As DrawStyleConstants)
    mvarTagLineStyle = vData
End Property


' ##SUMMARY Gets or sets a value that indicates the thickness of the tag line of the <STRONG>CLine<STRONG>object.
' ##RETURNS A Integer that represents the thickness of the tag line.
Public Property Get TagLineSize() As Integer
Attribute TagLineSize.VB_HelpID = 3040
    TagLineSize = mvarTagLineSize
End Property
Public Property Let TagLineSize(ByVal vData As Integer)
    mvarTagLineSize = vData
End Property


Private Sub Class_Initialize()
   Set mvarPtA = New CSeriesPoint
   Set mvarPtB = New CSeriesPoint
   
   mvarColor = vbBlack
   mvarCaption = ""
   mvarSize = 1
   
   mvarLineStyle = vbSolid
   
   Set mvarFont = New CFont
   Set mvarLabel = New CGraphLabel
   Set mvarLabel.Parent = Me
   mvarLabelHorizontalPos = hPositionLeft ' hPositionRight
   mvarLabelVerticalPos = vPositionBelow  'vPositionBelow
   
   mvarTagLineColor = &HC0C0C0
   mvarTagLineSize = 1
   mvarTagLineStyle = vbDot
   mvarTagLineVisible = False
End Sub


Private Sub Class_Terminate()
   If Not (mvarPtA Is Nothing) Then
      Set mvarPtA = Nothing
   End If
   If Not (mvarPtB Is Nothing) Then
      Set mvarPtB = Nothing
   End If
    
   If Not (mvarFont Is Nothing) Then
      Set mvarFont = Nothing
   End If
End Sub
