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
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private mvarFont As CFont 'local copy
Private mvarBackColor As Long 'local copy
Private mvarBorderColor As Long 'local copy
Private mvarVisible As Boolean 'local copy
Private mvarX As Single 'local copy
Private mvarY As Single 'local copy
Private mvarWidth As Single 'local copy
Private mvarHeight As Single 'local copy
Private mvarHAlign As enumHAlign  'local copy
Private mvarVAlign As enumVAlign  'local copy

Public Property Let Y(ByVal vData As Single)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Y = 5
    mvarY = vData
End Property
Public Property Get Y() As Single
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Y
    Y = mvarY
End Property


Public Property Let X(ByVal vData As Single)
    mvarX = vData
End Property
Public Property Get X() As Single
    X = mvarX
End Property


Public Property Let Height(ByVal vData As Single)
    mvarHeight = vData
End Property
Public Property Get Height() As Single
    Height = mvarHeight
End Property


Public Property Let Width(ByVal vData As Single)
    mvarWidth = vData
End Property
Public Property Get Width() As Single
    Width = mvarWidth
End Property


Public Property Let HAlign(ByVal vData As enumHAlign)
    mvarHAlign = vData
End Property
Public Property Get HAlign() As enumHAlign
    HAlign = mvarHAlign
End Property


Public Property Let VAlign(ByVal vData As enumVAlign)
    mvarVAlign = vData
End Property
Public Property Get VAlign() As enumVAlign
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


