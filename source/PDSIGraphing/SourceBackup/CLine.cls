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
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Option Explicit

'local variable(s) to hold property value(s)
Private mvarCaption As String 'local copy
Private mvarColor As Long 'local copy
Private mvarPtA As CSeriesPoint 'local copy
Private mvarPtB As CSeriesPoint 'local copy
'local variable(s) to hold property value(s)
Private mvarFont As CFont 'local copy
'local variable(s) to hold property value(s)
Private mvarLineStyle As DrawStyleConstants 'local copy
'local variable(s) to hold property value(s)
Private mvarSize As Integer 'local copy
'local variable(s) to hold property value(s)
Private mvarLabelHorizontalPos As HPositionConstants 'local copy
Private mvarLabelVerticalPos As VPositionConstants 'local copy
'local variable(s) to hold property value(s)
Private mvarLabel As CGraphLabel 'local copy
Private mvarX As Double
Private mvarY As Double
Private mvarWidth As Double
Private mvarHeight As Double

Private mvarTagLineVisible As Boolean
Private mvarTagLineColor As Long
Private mvarTagLineStyle As DrawStyleConstants
Private mvarTagLineSize As Integer


Public Property Set Label(ByVal vData As CGraphLabel)
'used when assigning an Object to the property, on the left side of a Set statement.
'Syntax: Set x.Label = Form1
    Set mvarLabel = vData
End Property


Public Property Get Label() As CGraphLabel
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Label
    Set Label = mvarLabel
End Property





Public Property Let LabelVerticalPos(ByVal vData As VPositionConstants)
    mvarLabelVerticalPos = vData
End Property
Public Property Get LabelVerticalPos() As VPositionConstants
    LabelVerticalPos = mvarLabelVerticalPos
End Property


Public Property Let LabelHorizontalPos(ByVal vData As HPositionConstants)
    mvarLabelHorizontalPos = vData
End Property
Public Property Get LabelHorizontalPos() As HPositionConstants
    LabelHorizontalPos = mvarLabelHorizontalPos
End Property


Public Property Let X(ByVal vData As Double)
    mvarX = vData
End Property
Public Property Get X() As Double
    X = mvarX
End Property

Public Property Let Y(ByVal vData As Double)
    mvarY = vData
End Property
Public Property Get Y() As Double
    Y = mvarY
End Property

Public Property Let Width(ByVal vData As Double)
    mvarWidth = vData
End Property
Public Property Get Width() As Double
    Width = mvarWidth
End Property

Public Property Let Height(ByVal vData As Double)
    mvarHeight = vData
End Property
Public Property Get Height() As Double
    Height = mvarHeight
End Property


Public Property Let Size(ByVal vData As Integer)
    mvarSize = vData
End Property
Public Property Get Size() As Integer
    Size = mvarSize
End Property


Public Property Let LineStyle(ByVal vData As DrawStyleConstants)
    mvarLineStyle = vData
End Property
Public Property Get LineStyle() As DrawStyleConstants
    LineStyle = mvarLineStyle
End Property


Public Property Set Font(ByVal vData As CFont)
'used when assigning an Object to the property, on the left side of a Set statement.
'Syntax: Set x.Font = Form1
    Set mvarFont = vData
End Property
Public Property Get Font() As CFont
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Font
    Set Font = mvarFont
End Property


Public Property Set PtB(ByVal vData As CSeriesPoint)
'used when assigning an Object to the property, on the left side of a Set statement.
'Syntax: Set x.PtB = Form1
    Set mvarPtB = vData
End Property
Public Property Get PtB() As CSeriesPoint
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.PtB
    Set PtB = mvarPtB
End Property


Public Property Set PtA(ByVal vData As CSeriesPoint)
'used when assigning an Object to the property, on the left side of a Set statement.
'Syntax: Set x.PtA = Form1
    Set mvarPtA = vData
End Property
Public Property Get PtA() As CSeriesPoint
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.PtA
    Set PtA = mvarPtA
End Property



Public Property Let Color(ByVal vData As Long)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Color = 5
    mvarColor = vData
End Property
Public Property Get Color() As Long
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Color
    Color = mvarColor
End Property



Public Property Let Caption(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Caption = 5
    mvarCaption = vData
End Property


Public Property Get Caption() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Caption
    Caption = mvarCaption
End Property


Public Property Let TagLineVisible(ByVal vData As Boolean)
    mvarTagLineVisible = vData
End Property
Public Property Get TagLineVisible() As Boolean
    TagLineVisible = mvarTagLineVisible
End Property


Public Property Let TagLineColor(ByVal vData As Long)
    mvarTagLineColor = vData
End Property
Public Property Get TagLineColor() As Long
    TagLineColor = mvarTagLineColor
End Property


Public Property Let TagLineStyle(ByVal vData As DrawStyleConstants)
    mvarTagLineStyle = vData
End Property
Public Property Get TagLineStyle() As DrawStyleConstants
    TagLineStyle = mvarTagLineStyle
End Property


Public Property Let TagLineSize(ByVal vData As Integer)
    mvarTagLineSize = vData
End Property
Public Property Get TagLineSize() As Integer
    TagLineSize = mvarTagLineSize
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
