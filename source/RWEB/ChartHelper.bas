Attribute VB_Name = "ChartHelper"
Option Explicit

Public Sub SetChartAxisScale(ByRef axis As PDSIGraphing.CGraphAxis, ByVal minimum As Double, ByVal maximum As Double)
    
    If maximum <= minimum Or minimum < 0 Then
        If minimum < 0 Then
            minimum = 0
        End If
        
        If maximum <= minimum Then
            maximum = minimum + 10
        End If
    End If
    
    axis.Min = minimum
    axis.Max = maximum
    
    Dim unit As Long
    unit = GetAxisUnit(minimum, maximum)
    Dim diff As Double
    diff = maximum - minimum
    Dim temp As Integer
    temp = diff \ unit
    
    If temp <= 0 Then
        unit = 1
        axis.unit = diff \ unit
    Else
        axis.unit = unit
    End If
        
    axis.MinorUnit = axis.unit / 4
    
End Sub

Private Function GetAxisUnit(ByVal minimum As Double, ByVal maximum As Double) As Long
    
    Dim increment(11) As Long
    increment(0) = 10
    increment(1) = 20
    increment(2) = 50
    increment(3) = 100
    increment(4) = 200
    increment(5) = 500
    increment(6) = 1000
    increment(7) = 2000
    increment(8) = 5000
    increment(9) = 10000
    increment(10) = 20000
    increment(11) = 50000
    
    Dim diff As Double
    diff = maximum - minimum
    
    Dim i As Integer
    For i = 0 To 11
        If diff \ increment(i) < 8 Then
            GetAxisUnit = increment(i)
            Exit Function
        End If
    Next i
    
    GetAxisUnit = diff \ 8
    
End Function
