VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CSeries"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Member0" ,"CSeriesPoints"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Option Explicit

Private mvarSeriesPoints As CSeriesPoints
Private mvarTrendPoints As CSeriesPoints


'local variable(s) to hold property value(s)
Private mvarSeriesLabel As String
Private mvarTrendlineLabel As String
Private mvarTrendlineColor As Long
Private mvarTrendlineSize As Integer
Private mvarSeriesShape As ShapeType
Private mvarSeriesShapeColor As Long
Private mvarSeriesShapeSize As Integer
Private mvarShowTrendline As Boolean
Private mvarTrendA As CSeriesPoint
Private mvarTrendB As CSeriesPoint
'local variable(s) to hold property value(s)
Private mvarKey As Variant 'local copy
Private mvarShowDataLabel As Boolean
Private mvarDataLabelContents As enumDataLabelContents
Private mvarDataLabelFont As CFont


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





Public Property Let TrendlineLabel(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.TrendlineLabel = 5
    mvarTrendlineLabel = vData
End Property
Public Property Get TrendlineLabel() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.TrendlineLabel
   TrendlineLabel = mvarTrendlineLabel
End Property


Public Property Let SeriesLabel(ByVal vData As String)
    mvarSeriesLabel = vData
End Property
Public Property Get SeriesLabel() As String
    SeriesLabel = mvarSeriesLabel
End Property


Public Property Let ShowDataLabel(ByVal vData As Boolean)
    mvarShowDataLabel = vData
End Property
Public Property Get ShowDataLabel() As Boolean
    ShowDataLabel = mvarShowDataLabel
End Property


Public Property Let DataLabelContents(ByVal vData As enumDataLabelContents)
    mvarDataLabelContents = vData
End Property
Public Property Get DataLabelContents() As enumDataLabelContents
    DataLabelContents = mvarDataLabelContents
End Property


Public Property Let TrendlineColor(ByVal vData As Long)
    mvarTrendlineColor = vData
End Property
Public Property Get TrendlineColor() As Long
    TrendlineColor = mvarTrendlineColor
End Property


Public Property Let TrendlineSize(ByVal vData As Integer)
    mvarTrendlineSize = vData
End Property
Public Property Get TrendlineSize() As Integer
    TrendlineSize = mvarTrendlineSize
End Property


Public Property Let SeriesShape(ByVal vData As ShapeType)
    mvarSeriesShape = vData
End Property
Public Property Get SeriesShape() As ShapeType
    SeriesShape = mvarSeriesShape
End Property


Public Property Let SeriesShapeColor(ByVal vData As Long)
    mvarSeriesShapeColor = vData
End Property
Public Property Get SeriesShapeColor() As Long
    SeriesShapeColor = mvarSeriesShapeColor
End Property


Public Property Let SeriesShapeSize(ByVal vData As Integer)
    mvarSeriesShapeSize = vData
End Property
Public Property Get SeriesShapeSize() As Integer
    SeriesShapeSize = mvarSeriesShapeSize
End Property


Public Property Let ShowTrendline(ByVal vData As Boolean)
    mvarShowTrendline = vData
End Property
Public Property Get ShowTrendline() As Boolean
    ShowTrendline = mvarShowTrendline
End Property


Public Property Get SeriesPoints() As CSeriesPoints
   If mvarSeriesPoints Is Nothing Then
      Set mvarSeriesPoints = New CSeriesPoints
   End If
   
   Set SeriesPoints = mvarSeriesPoints
End Property


Public Property Set SeriesPoints(vData As CSeriesPoints)
   Set mvarSeriesPoints = vData
End Property


Public Property Get TrendPoints() As CSeriesPoints
   If mvarTrendPoints Is Nothing Then
      Set mvarTrendPoints = New CSeriesPoints
   End If
   
   Set TrendPoints = mvarTrendPoints
End Property


Public Property Set TrendPoints(vData As CSeriesPoints)
   Set mvarTrendPoints = vData
End Property


Public Property Get TrendA() As CSeriesPoint
   If mvarTrendA Is Nothing Then
      Set mvarTrendA = New CSeriesPoint
   End If
   
   Set TrendA = mvarTrendA
End Property
Public Property Set TrendA(vData As CSeriesPoint)
   Set mvarTrendA = vData
End Property


Public Property Get TrendB() As CSeriesPoint
   If mvarTrendB Is Nothing Then
      Set mvarTrendB = New CSeriesPoint
   End If
   
   Set TrendB = mvarTrendB
End Property
Public Property Set TrendB(vData As CSeriesPoint)
   Set mvarTrendB = vData
End Property


Public Property Get DataLabelFont() As CFont
   If mvarDataLabelFont Is Nothing Then
      Set mvarDataLabelFont = New CFont
   End If
   
   Set DataLabelFont = mvarDataLabelFont
End Property
Public Property Set DataLabelFont(vData As CFont)
   Set mvarDataLabelFont = vData
End Property


Private Sub Class_Initialize()
   Set mvarSeriesPoints = New CSeriesPoints
   Set mvarTrendPoints = New CSeriesPoints
   
   Set mvarTrendA = New CSeriesPoint
   Set mvarTrendB = New CSeriesPoint
   
   Set mvarDataLabelFont = New CFont
   
   mvarTrendlineColor = vbBlack
   mvarTrendlineSize = 1
   mvarSeriesShape = stCircle
   mvarSeriesShapeColor = vbBlack
   mvarSeriesShapeSize = 3
   mvarShowTrendline = False
   mvarShowDataLabel = False
   mvarDataLabelContents = dlXValue
End Sub


Private Sub Class_Terminate()
    Set mvarSeriesPoints = Nothing
    Set mvarTrendPoints = Nothing
    Set mvarTrendA = Nothing
    Set mvarTrendB = Nothing
    Set mvarDataLabelFont = Nothing
End Sub

