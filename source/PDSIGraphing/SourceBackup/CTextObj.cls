VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CTextObj"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

'local variable(s) to hold property value(s)
Private mvarVisible As Boolean 'local copy
Private mvarCaption As String 'local copy
Private mvarTop As Double 'local copy
Private mvarHeight As Double 'local copy
Private mvarWide As Double 'local copy
Private mvarLeftx As Double 'local copy
Private mvarFont As CFont 'local copy
Private mvarParent As Variant
Private mvarOffsetX As Double
Private mvarOffsetY As Double
Private mvarBackColor As Long 'local copy
Private mvarBorderColor As Long 'local copy
Private mvarBorder As Boolean
Private mvarTransparent As Boolean

Private mvarKey As Variant
Private mvarIsNew As Boolean
Private mvarDeleted As Boolean

Private mvarX As Double
Private mvarY As Double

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


Public Property Set Parent(ByVal vData As Variant)
'used when assigning an Object to the property, on the left side of a Set statement.
'Syntax: Set x.Font = Form1
    Set mvarParent = vData
End Property
Public Property Get Parent() As Variant
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Font
    Set Parent = mvarParent
End Property


Public Property Let Leftx(ByVal vData As Double)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Leftx = 5
    mvarLeftx = vData
End Property
Public Property Get Leftx() As Double
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Leftx
    Leftx = mvarLeftx
End Property


Public Property Let Wide(ByVal vData As Double)
    mvarWide = vData
End Property
Public Property Get Wide() As Double
    Wide = mvarWide
End Property


Public Property Let Height(ByVal vData As Double)
    mvarHeight = vData
End Property
Public Property Get Height() As Double
    Height = mvarHeight
End Property


Public Property Let Top(ByVal vData As Double)
    mvarTop = vData
End Property
Public Property Get Top() As Double
    Top = mvarTop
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


Public Property Let Caption(ByVal vData As String)
    mvarCaption = vData
End Property
Public Property Get Caption() As String
    Caption = mvarCaption
End Property


Public Property Let Visible(ByVal vData As Boolean)
    mvarVisible = vData
End Property
Public Property Get Visible() As Boolean
    Visible = mvarVisible
End Property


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


Public Property Let IsNew(ByVal vData As Boolean)
    mvarIsNew = vData
End Property
Public Property Get IsNew() As Boolean
    IsNew = mvarIsNew
End Property


Public Property Let Deleted(ByVal vData As Boolean)
    mvarDeleted = vData
End Property
Public Property Get Deleted() As Boolean
    Deleted = mvarDeleted
End Property


Public Property Let Border(ByVal vData As Boolean)
    mvarBorder = vData
End Property
Public Property Get Border() As Boolean
    Border = mvarBorder
End Property


Public Property Let Transparent(ByVal vData As Boolean)
    mvarTransparent = vData
End Property
Public Property Get Transparent() As Boolean
    Transparent = mvarTransparent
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

Private Sub Class_Initialize()
   Set mvarFont = New CFont
   Set mvarParent = Nothing
   
   mvarVisible = True
   mvarTransparent = False
   mvarBackColor = vbWhite
   mvarBorder = True
   mvarBorderColor = vbBlack
   
   mvarIsNew = True
   mvarDeleted = False

End Sub

Private Sub Class_Terminate()
   If Not (mvarFont Is Nothing) Then
      Set mvarFont = Nothing
   End If
End Sub

