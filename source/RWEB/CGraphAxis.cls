VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CGraphAxis"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Option Explicit

'local variable(s) to hold property value(s)
Private mvarMin As Single
Private mvarMax As Single
Private mvarUnit As Single
Private mvarReverse As Boolean
Private mvarDecimals As Integer
Private mvarLogScale As Boolean
Private mvarMinorUnit As Single
Private mvarFont As CFont
Private mvarAxisColor As Long
Private mvarMinorAxisColor As Long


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


Public Property Let MinorUnit(ByVal vData As Single)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.MinorUnit = 5
    mvarMinorUnit = vData
End Property
Public Property Get MinorUnit() As Single
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.MinorUnit
    MinorUnit = mvarMinorUnit
End Property


Public Property Let LogScale(ByVal vData As Boolean)
    mvarLogScale = vData
End Property
Public Property Get LogScale() As Boolean
    LogScale = mvarLogScale
End Property


Public Property Let Decimals(ByVal vData As Integer)
    mvarDecimals = vData
End Property
Public Property Get Decimals() As Integer
    Decimals = mvarDecimals
End Property


Public Property Let Reverse(ByVal vData As Boolean)
    mvarReverse = vData
End Property
Public Property Get Reverse() As Boolean
    Reverse = mvarReverse
End Property


Public Property Let Unit(ByVal vData As Single)
    mvarUnit = vData
End Property
Public Property Get Unit() As Single
    Unit = mvarUnit
End Property


Public Property Let Max(ByVal vData As Single)
    mvarMax = vData
End Property
Public Property Get Max() As Single
    Max = mvarMax
End Property


Public Property Let Min(ByVal vData As Single)
    mvarMin = vData
End Property
Public Property Get Min() As Single
    Min = mvarMin
End Property


Public Property Let AxisColor(ByVal vData As Long)
    mvarAxisColor = vData
End Property
Public Property Get AxisColor() As Long
    AxisColor = mvarAxisColor
End Property


Public Property Let MinorAxisColor(ByVal vData As Long)
    mvarMinorAxisColor = vData
End Property
Public Property Get MinorAxisColor() As Long
    MinorAxisColor = mvarMinorAxisColor
End Property


Private Sub Class_Initialize()
   mvarMin = 0
   mvarMax = 100
   mvarDecimals = 0
   mvarLogScale = False
   mvarMinorUnit = 0
   mvarReverse = False
   mvarUnit = 10
   
   mvarAxisColor = vbBlack
   mvarMinorAxisColor = vbBlack
   
   Set mvarFont = New CFont
End Sub

Private Sub Class_Terminate()
   If Not (mvarFont Is Nothing) Then
      Set mvarFont = Nothing
   End If
End Sub
