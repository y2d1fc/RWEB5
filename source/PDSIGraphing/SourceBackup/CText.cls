VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CText"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Option Explicit

'Local member variables
Private mvarTextFont As CFont
Private mvarTitleFont As CFont
Private mvarSubTitleFont As CFont
Private mvarBackColor As Long
Private mvarBorderColor As Long
Private mvarText As String
Private mvarTitle As String
Private mvarSubTitle As String
Private mvarVisible As Boolean
Private mvarX As Double
Private mvarY As Double
Private mvarHeight As Double
Private mvarWidth As Double
Private mvarHAlign As HAlignConstants
Private mvarVAlign As VAlignConstants

Private mvarTitleMask As TextMaskConstants
Private mvarSubTitleMask As TextMaskConstants
Private mvarTextMask As TextMaskConstants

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


Public Property Let OffsetY(ByVal vData As Double)
    mvarOffsetY = vData
End Property
Public Property Get OffsetY() As Double
    OffsetY = mvarOffsetY
End Property


Public Property Let OffsetX(ByVal vData As Double)
    mvarOffsetX = vData
End Property
Public Property Get OffsetX() As Double
    OffsetX = mvarOffsetX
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


Public Property Let Text(ByVal vData As String)
    mvarText = vData
End Property
Public Property Get Text() As String
    Text = mvarText
End Property


Public Property Let Title(ByVal vData As String)
    mvarTitle = vData
End Property
Public Property Get Title() As String
    Title = mvarTitle
End Property


Public Property Let SubTitle(ByVal vData As String)
    mvarSubTitle = vData
End Property
Public Property Get SubTitle() As String
    SubTitle = mvarSubTitle
End Property


Public Property Let BackColor(ByVal vData As Long)
    mvarBackColor = vData
End Property
Public Property Get BackColor() As Long
    BackColor = mvarBackColor
End Property


Public Property Let BorderColor(ByVal vData As Long)
    mvarBorderColor = vData
End Property
Public Property Get BorderColor() As Long
    BorderColor = mvarBorderColor
End Property


Public Property Set TextFont(ByVal vData As CFont)
'used when assigning an Object to the property, on the left side of a Set statement.
'Syntax: Set x.Font = Form1
    Set mvarTextFont = vData
End Property
Public Property Get TextFont() As CFont
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Font
    Set TextFont = mvarTextFont
End Property


Public Property Set TitleFont(ByVal vData As CFont)
    Set mvarTitleFont = vData
End Property
Public Property Get TitleFont() As CFont
    Set TitleFont = mvarTitleFont
End Property


Public Property Set SubTitleFont(ByVal vData As CFont)
    Set mvarSubTitleFont = vData
End Property
Public Property Get SubTitleFont() As CFont
    Set SubTitleFont = mvarSubTitleFont
End Property


Public Property Let TitleMask(ByVal vData As TextMaskConstants)
    mvarTitleMask = vData
End Property
Public Property Get TitleMask() As TextMaskConstants
    TitleMask = mvarTitleMask
End Property

Public Property Let SubTitleMask(ByVal vData As TextMaskConstants)
    mvarSubTitleMask = vData
End Property
Public Property Get SubTitleMask() As TextMaskConstants
    SubTitleMask = mvarSubTitleMask
End Property

Public Property Let TextMask(ByVal vData As TextMaskConstants)
    mvarTextMask = vData
End Property
Public Property Get TextMask() As TextMaskConstants
    TextMask = mvarTextMask
End Property


Private Sub Class_Initialize()
   Set mvarTextFont = New CFont
   Set mvarTitleFont = New CFont
   Set mvarSubTitleFont = New CFont
   
   mvarBackColor = vbWhite
   mvarBorderColor = vbBlack
   mvarHAlign = hAlignLeft   '0-None,1-left,2-center,3-right
   mvarVAlign = vAlignTop   '0-None,1-top,2-bottom
   
   mvarTitleMask = tmUser
   mvarSubTitleMask = tmUser
   mvarTextMask = tmUser
End Sub


Private Sub Class_Terminate()
   If Not (mvarTextFont Is Nothing) Then
      Set mvarTextFont = Nothing
   End If
   If Not (mvarTitleFont Is Nothing) Then
      Set mvarTitleFont = Nothing
   End If
   If Not (mvarSubTitleFont Is Nothing) Then
      Set mvarSubTitleFont = Nothing
   End If
End Sub

