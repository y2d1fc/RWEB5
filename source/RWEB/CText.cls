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
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Option Explicit

Private mvarTextFont As CFont 'local copy
Private mvarTitleFont As CFont 'local copy
Private mvarSubTitleFont As CFont 'local copy
Private mvarBackColor As Long 'local copy
Private mvarBorderColor As Long 'local copy
Private mvarText As String 'local copy
Private mvarTitle As String 'local copy
Private mvarSubTitle As String 'local copy
Private mvarVisible As Boolean 'local copy
Private mvarX As Single 'local copy
Private mvarY As Single 'local copy
Private mvarHeight As Single 'local copy
Private mvarWidth As Single 'local copy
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


Private Sub Class_Initialize()
   Set mvarTextFont = New CFont
   Set mvarTitleFont = New CFont
   Set mvarSubTitleFont = New CFont
   mvarBackColor = vbWhite
   mvarBorderColor = vbBlack
   HAlign = hAlignLeft   '0-None,1-left,2-center,3-right
   VAlign = vAlignTop   '0-None,1-top,2-bottom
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

