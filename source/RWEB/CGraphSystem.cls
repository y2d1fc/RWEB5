VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CGraphSystem"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Option Explicit

'local variable(s) to hold property value(s)
Private mvarChartLabel As CGraphLabel 'local copy
Private mvarXAxisLabel As CGraphLabel 'local copy
Private mvarYAxisLabel As CGraphLabel 'local copy

Private mvarBackColor As Long
Private mvarChartBackColor As Long
Private mvarChartBorderColor As Long

'To fire this event, use RaiseEvent with the following syntax:
'RaiseEvent Redraw[(arg1, arg2, ... , argn)]
Public Event Redraw()
'local variable(s) to hold property value(s)
Private mvarXAxis As CGraphAxis 'local copy
Private mvarYAxis As CGraphAxis 'local copy
'local variable(s) to hold property value(s)
Private mvarSeries As CSeriesCol 'local copy
Private mvarTrends As CTrendCol 'local copy

Private mvarDefTrend As CTrend
'local variable(s) to hold property value(s)
Private mvarGraphText As CText 'local copy
Private mvarGraphLegend As CLegend 'local copy


Public Property Set GraphText(ByVal vData As CText)
'used when assigning an Object to the property, on the left side of a Set statement.
'Syntax: Set x.GraphText = Form1
    Set mvarGraphText = vData
End Property
Public Property Get GraphText() As CText
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.GraphText
    Set GraphText = mvarGraphText
End Property


Public Property Set GraphLegend(ByVal vData As CLegend)
    Set mvarGraphLegend = vData
End Property
Public Property Get GraphLegend() As CLegend
    Set GraphLegend = mvarGraphLegend
End Property


Public Property Set Trends(ByVal vData As CTrendCol)
'used when assigning an Object to the property, on the left side of a Set statement.
'Syntax: Set x.Trends = Form1
    Set mvarTrends = vData
End Property
Public Property Get Trends() As CTrendCol
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Trends
    Set Trends = mvarTrends
End Property


Public Property Set DefaultTrend(ByVal vData As CTrend)
    Set mvarDefTrend = vData
End Property
Public Property Get DefaultTrend() As CTrend
    Set DefaultTrend = mvarDefTrend
End Property

Public Property Set Series(ByVal vData As CSeriesCol)
    Set mvarSeries = vData
End Property
Public Property Get Series() As CSeriesCol
    Set Series = mvarSeries
End Property


Public Property Set YAxis(ByVal vData As CGraphAxis)
    Set mvarYAxis = vData
End Property
Public Property Get YAxis() As CGraphAxis
    Set YAxis = mvarYAxis
End Property


Public Property Set XAxis(ByVal vData As CGraphAxis)
    Set mvarXAxis = vData
End Property
Public Property Get XAxis() As CGraphAxis
    Set XAxis = mvarXAxis
End Property


Public Property Set YAxisLabel(ByVal vData As CGraphLabel)
    Set mvarYAxisLabel = vData
End Property
Public Property Get YAxisLabel() As CGraphLabel
    Set YAxisLabel = mvarYAxisLabel
End Property


Public Property Set XAxisLabel(ByVal vData As CGraphLabel)
    Set mvarXAxisLabel = vData
End Property
Public Property Get XAxisLabel() As CGraphLabel
    Set XAxisLabel = mvarXAxisLabel
End Property


Public Property Set ChartLabel(ByVal vData As CGraphLabel)
    Set mvarChartLabel = vData
End Property
Public Property Get ChartLabel() As CGraphLabel
    Set ChartLabel = mvarChartLabel
End Property


Public Property Let BackColor(ByVal vData As Long)
    mvarBackColor = vData
End Property
Public Property Get BackColor() As Long
    BackColor = mvarBackColor
End Property


Public Property Let ChartBackColor(ByVal vData As Long)
    mvarChartBackColor = vData
End Property
Public Property Get ChartBackColor() As Long
    ChartBackColor = mvarChartBackColor
End Property


Public Property Let ChartBorderColor(ByVal vData As Long)
    mvarChartBorderColor = vData
End Property
Public Property Get ChartBorderColor() As Long
    ChartBorderColor = mvarChartBorderColor
End Property


Private Sub Class_Initialize()
   Set mvarChartLabel = New CGraphLabel
   Set mvarXAxisLabel = New CGraphLabel
   Set mvarYAxisLabel = New CGraphLabel
   
   Set mvarXAxis = New CGraphAxis
   Set mvarYAxis = New CGraphAxis
   
   Set mvarTrends = New CTrendCol
   Set mvarSeries = New CSeriesCol
   
   Set mvarDefTrend = New CTrend
   
   Set mvarGraphText = New CText
   Set mvarGraphLegend = New CLegend
   
   mvarBackColor = vbButtonFace
   mvarChartBackColor = vbWhite
   mvarChartBorderColor = vbBlack
End Sub


Private Sub Class_Terminate()
   If Not (mvarChartLabel Is Nothing) Then
      Set mvarChartLabel = Nothing
   End If
   If Not (mvarXAxisLabel Is Nothing) Then
      Set mvarXAxisLabel = Nothing
   End If
   If Not (mvarYAxisLabel Is Nothing) Then
      Set mvarYAxisLabel = Nothing
   End If
   If Not (mvarXAxis Is Nothing) Then
      Set mvarXAxis = Nothing
   End If
   If Not (mvarYAxis Is Nothing) Then
      Set mvarYAxis = Nothing
   End If
   If Not (mvarDefTrend Is Nothing) Then
      Set mvarDefTrend = Nothing
   End If
   If Not (mvarGraphText Is Nothing) Then
      Set mvarGraphText = Nothing
   End If

   If Not (mvarGraphLegend Is Nothing) Then
      Set mvarGraphLegend = Nothing
   End If

   If Not (mvarTrends Is Nothing) Then
      'Do While mvarTrends.Count > 0
      '   mvarTrends.Remove 0
      'Loop
      Set mvarTrends = Nothing
   End If
   If Not (mvarSeries Is Nothing) Then
      'Do While mvarSeries.Count > 0
      '   mvarSeries.Remove 0
      'Loop
      Set mvarSeries = Nothing
   End If
End Sub
