VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CTrend"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Option Explicit

Private mvarPointA As CSeriesPoint
Private mvarPointB As CSeriesPoint

'local variable(s) to hold property value(s)
Private mvarColor As Long
Private mvarSize As Integer
Private mvarVisible As Boolean
Private mvarCaption As String
Private mvarFont As CFont

'local variable(s) to hold property value(s)
Private mvarKey As Variant 'local copy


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


Public Property Set Font(ByVal vData As CFont)
'used when assigning an Object to the property, on the left side of a Set statement.
'Syntax: Set x.Key = Form1
    Set mvarFont = vData
End Property
Public Property Get Font() As CFont
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.TrendlineLabel
   Set Font = mvarFont
End Property



Public Property Let Caption(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.TrendlineLabel = 5
    mvarCaption = vData
End Property
Public Property Get Caption() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.TrendlineLabel
   Caption = mvarCaption
End Property


Public Property Let Color(ByVal vData As Long)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.TrendlineLabel = 5
    mvarColor = vData
End Property
Public Property Get Color() As Long
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.TrendlineLabel
   Color = mvarColor
End Property


Public Property Let Size(ByVal vData As Integer)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.TrendlineLabel = 5
    mvarSize = vData
End Property
Public Property Get Size() As Integer
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.TrendlineLabel
   Size = mvarSize
End Property


Public Property Let Visible(ByVal vData As Boolean)
    mvarVisible = vData
End Property
Public Property Get Visible() As Boolean
    Visible = mvarVisible
End Property


Public Property Get PointA() As CSeriesPoint
   If mvarPointA Is Nothing Then
      Set mvarPointA = New CSeriesPoint
   End If
   
   Set PointA = mvarPointA
End Property
Public Property Set PointA(vData As CSeriesPoint)
   Set mvarPointA = vData
End Property


Public Property Get PointB() As CSeriesPoint
   If mvarPointB Is Nothing Then
      Set mvarPointB = New CSeriesPoint
   End If
   
   Set PointB = mvarPointB
End Property
Public Property Set PointB(vData As CSeriesPoint)
   Set mvarPointB = vData
End Property


Private Sub Class_Initialize()
   Set mvarPointA = New CSeriesPoint
   Set mvarPointB = New CSeriesPoint
   
   mvarColor = vbBlack
   mvarSize = 1
   mvarVisible = False
   mvarCaption = ""
   
   Set mvarFont = New CFont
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

End Sub

