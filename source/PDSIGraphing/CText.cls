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

' ##MODULE_SUMMARY Describes the CText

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


' ##SUMMARY The Y property
' ##RETURNS A Double indicating the Y coordinate position of the CText object
Public Property Get Y() As Double
    Y = mvarY
End Property
Public Property Let Y(ByVal vData As Double)
    mvarY = vData
End Property


' ##SUMMARY The X property
' ##RETURNS A Double indicating the X coordinate position of the CText object
Public Property Get X() As Double
    X = mvarX
End Property
Public Property Let X(ByVal vData As Double)
    mvarX = vData
End Property


' ##SUMMARY The OffsetY property
' ##RETURNS A Double indicating the offset from the Y coordinate position of the CText object
Public Property Get OffsetY() As Double
    OffsetY = mvarOffsetY
End Property
Public Property Let OffsetY(ByVal vData As Double)
    mvarOffsetY = vData
End Property


' ##SUMMARY The OffsetX property
' ##RETURNS A Double indicating the offset from the X coordinate position of the CText object
Public Property Get OffsetX() As Double
    OffsetX = mvarOffsetX
End Property
Public Property Let OffsetX(ByVal vData As Double)
    mvarOffsetX = vData
End Property


' ##SUMMARY The Height property
' ##RETURNS A Double indicating the height of the CText object
Public Property Get Height() As Double
    Height = mvarHeight
End Property
Public Property Let Height(ByVal vData As Double)
    mvarHeight = vData
End Property


' ##SUMMARY The Width property
' ##RETURNS A Double indicating the width of the CText object
Public Property Get Width() As Double
    Width = mvarWidth
End Property
Public Property Let Width(ByVal vData As Double)
    mvarWidth = vData
End Property


' ##SUMMARY The HAlign property
' ##RETURNS A HAlignConstant indicating the horizontal alignment of the CText object
Public Property Get HAlign() As HAlignConstants
    HAlign = mvarHAlign
End Property
Public Property Let HAlign(ByVal vData As HAlignConstants)
    mvarHAlign = vData
End Property


' ##SUMMARY The VAlign property
' ##RETURNS A VAlignConstant indicating the vertical alignment of the CText object
Public Property Get VAlign() As VAlignConstants
    VAlign = mvarVAlign
End Property
Public Property Let VAlign(ByVal vData As VAlignConstants)
    mvarVAlign = vData
End Property


' ##SUMMARY The Visible property
' ##RETURNS A Boolean indicating the visibility status of the CText object
Public Property Get Visible() As Boolean
    Visible = mvarVisible
End Property
Public Property Let Visible(ByVal vData As Boolean)
    mvarVisible = vData
End Property


' ##SUMMARY The Text property
' ##RETURNS A String indicating the text display component of the CText object
Public Property Get Text() As String
    Text = mvarText
End Property
Public Property Let Text(ByVal vData As String)
    mvarText = vData
End Property


' ##SUMMARY The Title property
' ##RETURNS A String indicating the title display component of the CText object
Public Property Get Title() As String
    Title = mvarTitle
End Property
Public Property Let Title(ByVal vData As String)
    mvarTitle = vData
End Property


' ##SUMMARY The SubTitle property
' ##RETURNS A String indicating the sub title display component of the CText object
Public Property Get SubTitle() As String
    SubTitle = mvarSubTitle
End Property
Public Property Let SubTitle(ByVal vData As String)
    mvarSubTitle = vData
End Property


' ##SUMMARY The BackColor property
' ##RETURNS A Long indicating the background color of the CText object
Public Property Get BackColor() As Long
    BackColor = mvarBackColor
End Property
Public Property Let BackColor(ByVal vData As Long)
    mvarBackColor = vData
End Property


' ##SUMMARY The BorderColor property
' ##RETURNS A Long indicating the border color of the CText object
Public Property Get BorderColor() As Long
    BorderColor = mvarBorderColor
End Property
Public Property Let BorderColor(ByVal vData As Long)
    mvarBorderColor = vData
End Property


' ##SUMMARY The TextFont object
' ##RETURNS A %CFont Class:PDSIGraphing~CFont% instance that represents the font properties to be used for rendering %CText Class:PDSIGraphing~Text% property.
Public Property Get TextFont() As CFont
    Set TextFont = mvarTextFont
End Property
Public Property Set TextFont(ByVal vData As CFont)
    Set mvarTextFont = vData
End Property


' ##SUMMARY The TitleFont object
' ##RETURNS A %CFont Class:PDSIGraphing~CFont% instance that represents the font properties to be used for rendering %CText Class:PDSIGraphing~Title% property.
Public Property Get TitleFont() As CFont
    Set TitleFont = mvarTitleFont
End Property
Public Property Set TitleFont(ByVal vData As CFont)
    Set mvarTitleFont = vData
End Property


' ##SUMMARY The SubTitleFont object
' ##RETURNS A %CFont Class:PDSIGraphing~CFont% instance that represents the font properties to be used for rendering %CText Class:PDSIGraphing~SubTitle% property.
Public Property Get SubTitleFont() As CFont
    Set SubTitleFont = mvarSubTitleFont
End Property
Public Property Set SubTitleFont(ByVal vData As CFont)
    Set mvarSubTitleFont = vData
End Property


' ##SUMMARY The TitleMask property
' ##RETURNS A TextMaskConstants indicating special text to be displayed in the Title component.
Public Property Get TitleMask() As TextMaskConstants
    TitleMask = mvarTitleMask
End Property
Public Property Let TitleMask(ByVal vData As TextMaskConstants)
    mvarTitleMask = vData
End Property

' ##SUMMARY The SubTitleMask property
' ##RETURNS A TextMaskConstants indicating special text to be displayed in the SubTitle component.
Public Property Get SubTitleMask() As TextMaskConstants
    SubTitleMask = mvarSubTitleMask
End Property
Public Property Let SubTitleMask(ByVal vData As TextMaskConstants)
    mvarSubTitleMask = vData
End Property

' ##SUMMARY The TextMask property
' ##RETURNS A TextMaskConstants indicating special text to be displayed in the Text component.
Public Property Get TextMask() As TextMaskConstants
    TextMask = mvarTextMask
End Property
Public Property Let TextMask(ByVal vData As TextMaskConstants)
    mvarTextMask = vData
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

