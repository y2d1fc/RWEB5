VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CLegend"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Private mvarFont As CFont 'local copy
Private mvarBackColor As Long
Private mvarBorderColor As Long
Private mvarVisible As Boolean
Private mvarX As Double
Private mvarY As Double
Private mvarWidth As Double
Private mvarHeight As Double
Private mvarHAlign As HAlignConstants
Private mvarVAlign As VAlignConstants
Private mvarOffsetX As Double
Private mvarOffsetY As Double


Public Property Let Y(ByVal vData As Double)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Y = 5
    mvarY = vData
End Property
Public Property Get Y() As Double
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Y
    Y = mvarY
End Property


Public Property Let X(ByVal vData As Double)
    mvarX = vData
End Property
Public Property Get X() As Double
    X = mvarX
End Property

Public Property Let OffsetX(ByVal vData As Double)
    mvarOffsetX = vData
End Property
Public Property Get OffsetX() As Double
    OffsetX = mvarOffsetX
End Property

Public Property Let OffsetY(ByVal vData As Double)
    mvarOffsetY = vData
End Property
Public Property Get OffsetY() As Double
    OffsetY = mvarOffsetY
End Property

Public Property Let Height(ByVal vData As Double)
    mvarHeight = vData
End Property
Public Property Get Height() As Double
    Height = mvarHeight
End Property


Public Property Let Width(ByVal vData As Double)
    mvarWidth = vData
End Property
Public Property Get Width() As Double
    Width = mvarWidth
End Property


Public Property Let HAlign(ByVal vData As HAlignConstants)
    mvarHAlign = vData
End Property
Public Property Get HAlign() As HAlignConstants
    HAlign = mvarHAlign
End Property


Public Property Let VAlign(ByVal vData As VAlignConstants)
    mvarVAlign = vData
End Property
Public Property Get VAlign() As VAlignConstants
    VAlign = mvarVAlign
End Property


Public Property Let Visible(ByVal vData As Boolean)
    mvarVisible = vData
End Property
Public Property Get Visible() As Boolean
    Visible = mvarVisible
End Property


Public Property Let BorderColor(ByVal vData As Long)
    mvarBorderColor = vData
End Property
Public Property Get BorderColor() As Long
    BorderColor = mvarBorderColor
End Property


Public Property Let BackColor(ByVal vData As Long)
    mvarBackColor = vData
End Property
Public Property Get BackColor() As Long
    BackColor = mvarBackColor
End Property


Public Property Set Font(ByVal vData As CFont)
    Set mvarFont = vData
End Property
Public Property Get Font() As CFont
    Set Font = mvarFont
End Property



Private Sub Class_Initialize()
   Set mvarFont = New CFont
   mvarBackColor = vbWhite
   mvarBorderColor = vbBlack
   
   HAlign = hAlignLeft   '0-None,1-left,2-center,3-right
   VAlign = vAlignTop   '0-None,1-top,2-bottom
End Sub

Private Sub Class_Terminate()
   If Not (mvarFont Is Nothing) Then
      Set mvarFont = Nothing
   End If
End Sub


