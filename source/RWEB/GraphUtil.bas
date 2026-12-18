Attribute VB_Name = "GraphUtil"
Option Explicit

Public Enum ShapeType
   stCircle = 1
   stBox = 2
   stDiamond = 3
   stCross = 4
   stTriangle = 5
End Enum

Public Enum enumDataLabelContents
   dlNothing = 0
   dlSeriesLabel = 1
   dlXValue = 2
   dlYValue = 4
End Enum

Public Enum enumHAlign
   hAlignNone = 0
   hAlignLeft
   hAlignCenter
   hAlignRight
End Enum

Public Enum enumVAlign
   vAlignNone = 0
   vAlignTop
   vAlignBottom
End Enum

Public Declare Function RoundRect Lib "GDI32" (ByVal hDC As Long, ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long, ByVal X3 As Long, ByVal Y3 As Long) As Long

Public Declare Function CreatePen Lib "GDI32" (ByVal nPenStyle As Long, ByVal nWidth As Long, ByVal crColor As Long) As Long
Public Declare Function CreateSolidBrush Lib "GDI32" (ByVal crColor As Long) As Long
Public Declare Function CreateBrushIndirect Lib "GDI32" (lpLogBrush As LOGBRUSH) As Long

Public Declare Function SetROP2 Lib "GDI32" (ByVal hDC As Long, ByVal nDrawMode As Long) As Long
Public Declare Function GetROP2 Lib "GDI32" (ByVal hDC As Long) As Long
Public Const R2_NOTXORPEN = 10

Public Type LOGBRUSH
   lbStyle As Long
   lbColor As Long
   lbHatch As Long
End Type

Public Const BS_NULL = 1
Public Const BS_HOLLOW = BS_NULL

Public Const PS_SOLID = 0
Public Const PS_DASH = 1
Public Const PS_DOT = 2

Public Const FW_NORMAL = 400
Public Const FW_BOLD = 700

Public Const OEM_CHARSET = 255
Public Const OUT_DEFAULT_PRECIS = 0
Public Const CLIP_DEFAULT_PRECIS = 0
Public Const DEFAULT_QUALITY = 0

Declare Function CreateFont Lib "GDI32" Alias "CreateFontA" (ByVal H As Long, ByVal W As Long, ByVal E As Long, ByVal O As Long, ByVal W As Long, ByVal i As Long, ByVal u As Long, ByVal s As Long, ByVal c As Long, ByVal OP As Long, ByVal CP As Long, ByVal Q As Long, ByVal PAF As Long, ByVal F As String) As Long
Declare Function TextOut Lib "GDI32" Alias "TextOutA" (ByVal hDC As Long, ByVal X As Long, ByVal Y As Long, ByVal lpString As String, ByVal nCount As Long) As Long

Declare Function DrawText Lib "USER32" Alias "DrawTextA" (ByVal hDC As Long, ByVal lpStr As String, ByVal nCount As Long, lpRect As RECT, ByVal wFormat As Long) As Long
'Declare Function DrawTextEx Lib "user32" Alias "DrawTextExA" (ByVal hDC As Long, ByVal lpsz As String, ByVal n As Long, lpRect As RECT, ByVal un As Long, lpDrawTextParams As DRAWTEXTPARAMS) As Long
Declare Function DrawTextEx Lib "USER32" Alias "DrawTextExA" (ByVal hDC As Long, ByVal lpsz As String, ByVal nCount As Long, lpRect As RECT, ByVal wFormat As Long, ByVal lpDrawTextParams As Long) As Long

Public Const DT_BOTTOM = &H8&
Public Const DT_CENTER = &H1&
Public Const DT_LEFT = &H0&
Public Const DT_RIGHT = &H2&
Public Const DT_TOP = &H0&
Public Const DT_VCENTER = &H4&
Public Const DT_WORDBREAK = &H10&
Public Const DT_NOPREFIX = &H800&
Public Const DT_END_ELLIPSIS = &H8000&   '32768
Public Const DT_WORD_ELLIPSIS = &H40000  '262144
Public Const DT_MODIFYSTRING = &H10000

Public Type DRAWTEXTPARAMS
   cbSize As Long
   iTabLength As Long
   iLeftMargin As Long
   iRightMargin As Long
   uiLengthDrawn As Long
End Type

Declare Function CreateFontIndirect Lib "GDI32" Alias "CreateFontIndirectA" (lpLogFont As LOGFONT) As Long
Declare Function SelectObject Lib "GDI32" (ByVal hDC As Long, ByVal hObject As Long) As Long
Declare Function DeleteObject Lib "GDI32" (ByVal hObject As Long) As Long

Private Const LF_FACESIZE = 32

Public Type LOGFONT
   lfHeight As Long
   lfWidth As Long
   lfEscapement As Long
   lfOrientation As Long
   lfWeight As Long
   lfItalic As Byte
   lfUnderline As Byte
   lfStrikeOut As Byte
   lfCharSet As Byte
   lfOutPrecision As Byte
   lfClipPrecision As Byte
   lfQuality As Byte
   lfPitchAndFamily As Byte
   lfFaceName As String * LF_FACESIZE
End Type


'Public Sub LinRegsngArr(ByRef sng_XArray!(), ByRef sng_YArray!(), ByVal lowLimInd&, ByVal uppLimInd&, ByRef Slope!, ByRef YSection!)
Public Sub LinRegsngArr(ByRef sng_XArray() As Double, ByRef sng_YArray() As Double, ByRef Slope As Double, ByRef YSection As Double)
    'this Code calculates a linear regression
    'using the points of two Arrays (X,Y)
    'and gives back slope and Y-intersection
    'of the straight line
    Dim sng_XSum As Double, sng_YSum As Double, sng_XQuad As Double, sng_YQuad As Double, sng_XYProd As Double, sng_Fract As Double
    Dim lng_Index As Long, ValuesCounts As Long, sng_Zaehler As Double
    Dim lowLimInd As Long, uppLimInd As Long
    

   lowLimInd = LBound(sng_XArray)
   uppLimInd = UBound(sng_XArray)
    
    ValuesCounts = uppLimInd - lowLimInd + 1
    
    For lng_Index = lowLimInd To uppLimInd
        sng_XSum = sng_XSum + sng_XArray(lng_Index)
        sng_YSum = sng_YSum + sng_YArray(lng_Index)
        sng_XQuad = sng_XQuad + sng_XArray(lng_Index) ^ 2
        sng_YQuad = sng_YQuad + sng_YArray(lng_Index) ^ 2
        sng_XYProd = sng_XYProd + sng_YArray(lng_Index) * sng_XArray(lng_Index)
    Next
    sng_Fract = ValuesCounts * sng_XQuad - sng_XSum ^ 2
    If sng_Fract <> 0 Then
      Slope = (ValuesCounts * sng_XYProd - sng_XSum * sng_YSum) / sng_Fract
      'YSection = (sng_YSum * sng_XQuad - sng_XSum * sng_XYProd) / sng_Fract
      YSection = (sng_YSum / ValuesCounts) - (Slope * (sng_XSum / ValuesCounts))
   Else
      Slope = 0
      YSection = 0
    End If
End Sub


'Sub doit()
'Dim sXArr() As Double
'Dim sYArr() As Double
'Dim sSlope As Double
'Dim sIntercept As Double
'
'   ReDim sXArr(1)
'   ReDim sYArr(1)
'
'   sXArr(0) = -1.46634!
'   sXArr(1) = -0.8348!
'
'   sYArr(0) = -113.45!
'   sYArr(1) = -118.814!
'
'   sIntercept = Intercept(sYArr(), sXArr(), sSlope)
'   Debug.Print sIntercept
'End Sub


Public Function Intercept(ByRef sng_YArray() As Double, ByRef sng_XArray() As Double, ByRef Slope As Double) As Double
'Calculates the point at which a line will intersect the y-axis by using
'existing x-values and y-values
'
'this Code calculates a linear regression using the points of two Arrays (Y,X)
'and gives back slope and Y-interception of the straight line
Dim sng_XSum As Double, sng_YSum As Double, sng_XQuadSum As Double   ', sng_YQuadSum as Double
Dim sng_XYProdSum As Double, sng_Fract As Double
Dim lng_Index As Long, ValuesCounts As Long, sng_Zaehler As Double
Dim lowLimInd As Long, uppLimInd As Long

   lowLimInd = LBound(sng_XArray)
   uppLimInd = UBound(sng_XArray)
    
   ValuesCounts = uppLimInd - lowLimInd + 1
    
   For lng_Index = lowLimInd To uppLimInd
      sng_XSum = sng_XSum + sng_XArray(lng_Index)
      sng_YSum = sng_YSum + sng_YArray(lng_Index)
      sng_XQuadSum = sng_XQuadSum + sng_XArray(lng_Index) ^ 2
      'sng_YQuadSum = sng_YQuadSum + sng_YArray(lng_Index) ^ 2
      sng_XYProdSum = sng_XYProdSum + sng_YArray(lng_Index) * sng_XArray(lng_Index)
   Next
   
   sng_Fract = ValuesCounts * sng_XQuadSum - (sng_XSum ^ 2)
   If sng_Fract <> 0 Then
      Slope = ((ValuesCounts * sng_XYProdSum) - (sng_XSum * sng_YSum)) / sng_Fract
   Else
      Slope = 0
   End If
   
   Intercept = (sng_YSum / ValuesCounts) - (Slope * (sng_XSum / ValuesCounts))
   
End Function


Function ShellCorrectedTemp(ByVal sFirstTemp As Double) As Double
Dim cu As PDSIUOM.UOM
Dim sUnit As String
Dim bUseDegF As Boolean

   Set cu = New PDSIUOM.UOM
   cu.ConnectionString = cnRweb.ConnectionString
   cu.Load cu.ConnectionString, Cur_DisplayUnit
   
   sUnit = cu.Label("Wireline_Run_Table", "Max_BHT")
   If sUnit = "°F" Or sUnit = "degF" Then
      bUseDegF = True
   End If
   
   If bUseDegF Then
      sFirstTemp = FahrenheitToCelcius(sFirstTemp)
   End If
   
   If sFirstTemp < 50 Then
      ShellCorrectedTemp = sFirstTemp + (sFirstTemp / 50 * 15)
   ElseIf sFirstTemp < 100 Then
      ShellCorrectedTemp = sFirstTemp + ((sFirstTemp - 50) / 50 * 15) + 15
   ElseIf sFirstTemp < 200 Then
      ShellCorrectedTemp = sFirstTemp + ((sFirstTemp - 100) / 50 * 5) + 30
   End If
   
   If bUseDegF Then
      ShellCorrectedTemp = CelciusToFahrenheit(ShellCorrectedTemp)
   End If
      
End Function


Public Function FahrenheitToCelcius(ByVal degF As Double) As Double
   FahrenheitToCelcius = (5 * (degF - 32)) / 9
End Function


Public Function CelciusToFahrenheit(ByVal degC As Double) As Double
   CelciusToFahrenheit = ((degC * 9) / 5) + 32
End Function


Public Function PntOnLine(ByVal Px As Double, ByVal Py As Double, ByVal qx As Double, ByVal qy As Double, ByVal tx As Double, ByVal ty As Double) As Integer

'
' given a line through P:(px,py) Q:(qx,qy) and T:(tx,ty)
' return 0 if T is not on the line through <--P--Q-->
' 1 if T is on the open ray ending at P: <--P
' 2 if T is on the closed interior along: P--Q
' 3 if T is on the open ray beginning at Q: Q-->
'
' Example: consider the line P = (3,2), Q = (17,7). A plot
' of the test points T(x,y) (with 0 mapped onto '.') yields:
'
' 8| . . . . . . . . . . . . . . . . . 3 3
' Y 7| . . . . . . . . . . . . . . 2 2 Q 3 3 Q = 2
' 6| . . . . . . . . . . . 2 2 2 2 2 . . .
' a 5| . . . . . . . . 2 2 2 2 2 2 . . . . .
' x 4| . . . . . 2 2 2 2 2 2 . . . . . . . .
' i 3| . . . 2 2 2 2 2 . . . . . . . . . . .
' s 2| 1 1 P 2 2 . . . . . . . . . . . . . . P = 2
' 1| 1 1 . . . . . . . . . . . . . . . . .
' +--------------------------------------
' 1 2 3 4 5 X-axis 10 15 19
'
' Point-Line distance is normalized with the Infinity Norm
' avoiding square-root code and tightening the test vs the
' Manhattan Norm. All math is done on the field of integers.
' The latter replaces the initial ">= MAX(...)" test with
' "> (ABS(qx-px) + ABS(qy-py))" loosening both inequality
' and norm, yielding a broader target line for selection.
' The tightest test is employed here for best discrimination
' in merging collinear (to grid coordinates) vertex chains
' into a larger, spanning vectors within the Lemming editor.
'

If (Abs((qy - Py) * (tx - Px) - (ty - Py) * (qx - Px)) >= (Max(Abs(qx - Px), Abs(qy - Py)))) Then
   Exit Function
End If


If (((qx < Px) And (Px < tx)) Or ((qy < Py) And (Py < ty))) Then PntOnLine = 1: Exit Function
If (((tx < Px) And (Px < qx)) Or ((ty < Py) And (Py < qy))) Then PntOnLine = 1: Exit Function
If (((Px < qx) And (qx < tx)) Or ((Py < qy) And (qy < ty))) Then PntOnLine = 3: Exit Function
If (((tx < qx) And (qx < Px)) Or ((ty < qy) And (qy < Py))) Then PntOnLine = 3: Exit Function

PntOnLine = 2

End Function


Public Function Max(ByVal dVar1 As Double, ByVal dVar2 As Double) As Double
   Max = IIf(dVar1 > dVar2, dVar1, dVar2)
End Function


Public Sub LinRegsngArr_RSQR(ByRef sng_XArray() As Double, ByRef sng_YArray() As Double, ByRef Slope As Double, ByRef YSection As Double, ByRef Rsquared As Double)
'this Code calculates a linear regression
'using the points of two Arrays (X,Y)
'and gives back slope and Y-intersection
'of the straight line
Dim sng_XSum As Double, sng_YSum As Double, sng_XQuad As Double, sng_YQuad As Double, sng_XYProd As Double, sng_Fract As Double
Dim lng_Index As Long, ValuesCounts As Long, sng_Zaehler As Double
Dim lowLimInd As Long, uppLimInd As Long
    

   lowLimInd = LBound(sng_XArray)
   uppLimInd = UBound(sng_XArray)
    
    ValuesCounts = uppLimInd - lowLimInd + 1
    
    For lng_Index = lowLimInd To uppLimInd
        sng_XSum = sng_XSum + sng_XArray(lng_Index)
        sng_YSum = sng_YSum + sng_YArray(lng_Index)
        sng_XQuad = sng_XQuad + sng_XArray(lng_Index) ^ 2
        sng_YQuad = sng_YQuad + sng_YArray(lng_Index) ^ 2
        sng_XYProd = sng_XYProd + sng_YArray(lng_Index) * sng_XArray(lng_Index)
    Next
    sng_Fract = ValuesCounts * sng_XQuad - sng_XSum ^ 2
    If sng_Fract <> 0 Then
      Slope = (ValuesCounts * sng_XYProd - sng_XSum * sng_YSum) / sng_Fract
      'YSection = (sng_YSum * sng_XQuad - sng_XSum * sng_XYProd) / sng_Fract
      YSection = (sng_YSum / ValuesCounts) - (Slope * (sng_XSum / ValuesCounts))
      Rsquared = (((ValuesCounts * sng_XYProd) - (sng_XSum * sng_YSum)) / (Sqr((ValuesCounts * sng_XQuad - (sng_XSum ^ 2))) * Sqr((ValuesCounts * sng_YQuad - (sng_YSum ^ 2))))) ^ 2
   Else
      Slope = 0
      YSection = 0
      Rsquared = 0
    End If
End Sub

