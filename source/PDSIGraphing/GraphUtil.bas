Attribute VB_Name = "GraphUtil"
Option Explicit


Public Const SRCCOPY = &HCC0020

Public Declare Function FormatMessage Lib "kernel32" Alias "FormatMessageA" (ByVal dwFlags As Long, lpSource As Any, ByVal dwMessageId As Long, ByVal dwLanguageId As Long, ByVal lpBuffer As String, ByVal nSize As Long, Arguments As Long) As Long

Public Declare Function GetLastError Lib "kernel32" () As Long


Public Declare Function BitBlt Lib "gdi32" (ByVal hDestDC As Long, ByVal X As Long, ByVal Y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal hSrcDC As Long, ByVal XSrc As Long, ByVal YSrc As Long, ByVal dwRop As Long) As Long
Public Declare Function GetDC Lib "user32" (ByVal hwnd As Long) As Long
Public Declare Function ReleaseDC Lib "user32" (ByVal hwnd As Long, ByVal hdc As Long) As Long
Public Declare Function CreateCompatibleDC Lib "gdi32" (ByVal hdc As Long) As Long
Public Declare Function DeleteDC Lib "GDI32.dll" (ByVal hdc As Long) As Long
'Public Declare Function SelectObject Lib "GDI32" (ByVal hDC As Long, ByVal hObject As Long) As Long
Public Declare Function ImageList_Replace Lib "comctl32.dll" (ByVal himl As Long, ByVal i As Long, ByVal hbmImage As Long, ByVal hbmMask As Long) As Long
Public Declare Function RoundRect Lib "gdi32" (ByVal hdc As Long, ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long, ByVal X3 As Long, ByVal Y3 As Long) As Long

Public Declare Function CreatePen Lib "gdi32" (ByVal nPenStyle As Long, ByVal nWidth As Long, ByVal crColor As Long) As Long
Public Declare Function CreateSolidBrush Lib "gdi32" (ByVal crColor As Long) As Long
Public Declare Function CreateBrushIndirect Lib "gdi32" (lpLogBrush As LOGBRUSH) As Long
Public Declare Function ExtCreatePen Lib "gdi32" (ByVal dwPenStyle As Long, ByVal dwWidth As Long, lplb As LOGBRUSH, ByVal dwStyleCount As Long, lpStyle As Long) As Long

Public Declare Function SetROP2 Lib "gdi32" (ByVal hdc As Long, ByVal nDrawMode As Long) As Long
Public Declare Function GetROP2 Lib "gdi32" (ByVal hdc As Long) As Long
Public Const R2_NOTXORPEN = 10

Public Type LOGBRUSH
   lbStyle As Long
   lbColor As Long
   lbHatch As Long
End Type

Public Const BS_NULL = 1
Public Const BS_HOLLOW = BS_NULL

Public Type POINTAPI
   X As Long
   Y As Long
End Type

'----------------
Public Const BS_SOLID = 0

Public Const PS_COSMETIC = &H0
Public Const PS_GEOMETRIC = &H10000

Public Const PS_SOLID = 0
Public Const PS_DASH = 1
Public Const PS_DOT = 2
Public Const PS_DASHDOT = 3
Public Const PS_DASHDOTDOT = 4
Public Const PS_USERSTYLE = 7

Public Const PS_ENDCAP_FLAT = &H200
Public Const PS_ENDCAP_MASK = &HF00
Public Const PS_ENDCAP_ROUND = &H0
Public Const PS_ENDCAP_SQUARE = &H100

Public Const PS_JOIN_BEVEL = &H1000
Public Const PS_JOIN_MASK = &HF000
Public Const PS_JOIN_MITER = &H2000
Public Const PS_JOIN_ROUND = &H0
'-----------------

Public Const FW_NORMAL = 400
Public Const FW_BOLD = 700

Public Const OEM_CHARSET = 255
Public Const OUT_DEFAULT_PRECIS = 0
Public Const CLIP_DEFAULT_PRECIS = 0
Public Const DEFAULT_QUALITY = 0

Declare Function CreateFont Lib "gdi32" Alias "CreateFontA" (ByVal H As Long, ByVal W As Long, ByVal E As Long, ByVal O As Long, ByVal W As Long, ByVal i As Long, ByVal U As Long, ByVal s As Long, ByVal c As Long, ByVal OP As Long, ByVal CP As Long, ByVal Q As Long, ByVal PAF As Long, ByVal F As String) As Long
Declare Function TextOut Lib "gdi32" Alias "TextOutA" (ByVal hdc As Long, ByVal X As Long, ByVal Y As Long, ByVal lpString As String, ByVal nCount As Long) As Long

Declare Function CreateFontIndirect Lib "gdi32" Alias "CreateFontIndirectA" (lpLogFont As LOGFONT) As Long
Declare Function SelectObject Lib "gdi32" (ByVal hdc As Long, ByVal hObject As Long) As Long
Declare Function DeleteObject Lib "gdi32" (ByVal hObject As Long) As Long

Public Declare Function LineTo Lib "gdi32" (ByVal hdc As Long, ByVal X As Long, ByVal Y As Long) As Long
Public Declare Function MoveToEx Lib "gdi32" (ByVal hdc As Long, ByVal X As Long, ByVal Y As Long, lpPoint As POINTAPI) As Long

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

Public Declare Function GetTextExtentPoint32 Lib "gdi32" Alias "GetTextExtentPoint32A" (ByVal hdc As Long, ByVal lpsz As String, ByVal cbString As Long, lpSize As Size) As Long

Public Type Size
   cx As Long
   cy As Long
End Type


'Public Sub LinRegsngArr(ByRef sng_XArray!(), ByRef sng_YArray!(), ByVal lowLimInd&, ByVal uppLimInd&, ByRef Slope!, ByRef YSection!)
Public Sub LinRegsngArr(ByRef sng_XArray() As Double, ByRef sng_YArray() As Double, ByRef Slope As Double, ByRef YSection As Double)
'this Code calculates a linear regression
'using the points of two Arrays (X,Y)
'and gives back slope and Y-intersection
'of the straight line
Dim sng_XSum As Double, sng_YSum As Double
Dim sng_XQuad As Double ', sng_YQuad As Double
Dim sng_XYProd As Double, sng_Fract As Double
Dim lng_Index As Long, ValuesCounts As Long ', sng_Zaehler As Double
Dim lowLimInd As Long, uppLimInd As Long

   lowLimInd = LBound(sng_XArray)
   uppLimInd = UBound(sng_XArray)
   
   ValuesCounts = uppLimInd - lowLimInd + 1
   
   For lng_Index = lowLimInd To uppLimInd
      sng_XSum = sng_XSum + sng_XArray(lng_Index)
      sng_YSum = sng_YSum + sng_YArray(lng_Index)
      sng_XQuad = sng_XQuad + sng_XArray(lng_Index) ^ 2
      'sng_YQuad = sng_YQuad + sng_YArray(lng_Index) ^ 2
      sng_XYProd = sng_XYProd + sng_YArray(lng_Index) * sng_XArray(lng_Index)
   Next
   sng_Fract = ValuesCounts * sng_XQuad - (sng_XSum ^ 2)
   If sng_Fract <> 0 Then
      Slope = ((ValuesCounts * sng_XYProd) - (sng_XSum * sng_YSum)) / sng_Fract
      'YSection = ((sng_YSum * sng_XQuad) - (sng_XSum * sng_XYProd)) / sng_Fract
      YSection = (sng_YSum / ValuesCounts) - Slope * (sng_XSum / ValuesCounts)
   Else
      Slope = 0
      YSection = 0
   End If
End Sub


Public Sub LinRegsngArr_RSQR(ByRef sng_XArray() As Double, ByRef sng_YArray() As Double, ByRef Slope As Double, ByRef YSection As Double, ByRef Rsquared As Double)
'this Code calculates a linear regression
'using the points of two Arrays (X,Y)
'and gives back slope and Y-intersection
'of the straight line
Dim sng_XSum As Double, sng_YSum As Double
Dim sng_XQuad As Double, sng_YQuad As Double
Dim sng_XYProd As Double, sng_Fract As Double
Dim lng_Index As Long, ValuesCounts As Long ', sng_Zaehler As Double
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

Sub doit()
Dim sXArr() As Single
Dim sYArr() As Single
Dim sSlope As Single
Dim sIntercept As Single

   ReDim sXArr(1)
   ReDim sYArr(1)
   
   sXArr(0) = -1.46634!
   sXArr(1) = -0.8348!
   
   sYArr(0) = -113.45!
   sYArr(1) = -118.814!
   
   sIntercept = Intercept(sYArr(), sXArr(), sSlope)
   Debug.Print sIntercept
End Sub


Public Function Intercept(ByRef sng_YArray() As Single, ByRef sng_XArray() As Single, ByRef Slope As Single) As Single
'Calculates the point at which a line will intersect the y-axis by using
'existing x-values and y-values
'
'this Code calculates a linear regression using the points of two Arrays (Y,X)
'and gives back slope and Y-interception of the straight line
Dim sng_XSum!, sng_YSum!, sng_XQuadSum! ', sng_YQuadSum!
Dim sng_XYProdSum!, sng_Fract!
Dim lng_Index&, ValuesCounts&, sng_Zaehler!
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


Function ShellCorrectedTemp(ByVal sFirstTemp As Single) As Single
   If sFirstTemp < 50 Then
      ShellCorrectedTemp = sFirstTemp + (sFirstTemp / 50 * 15)
   ElseIf sFirstTemp < 100 Then
      ShellCorrectedTemp = sFirstTemp + ((sFirstTemp - 50) / 50 * 15) + 15
   ElseIf sFirstTemp < 200 Then
      ShellCorrectedTemp = sFirstTemp + ((sFirstTemp - 100) / 50 * 5) + 30
   End If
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


Public Function Magnitude(ByVal X1 As Double, ByVal Y1 As Double, ByVal X2 As Double, ByVal Y2 As Double) As Double
Dim vX As Double
Dim vY As Double
   
   vX = X2 - X1
   vY = Y2 - Y1
   Magnitude = Sqr((vX * vX) + (vY * vY))

End Function

Public Function DistanceToLine(ByVal X1 As Double, ByVal Y1 As Double, ByVal X2 As Double, ByVal Y2 As Double, ByVal ptX As Double, ByVal ptY As Double, Distance As Double, intX As Double, intY As Double) As Double
Dim U As Double
'Dim intX As Double
'Dim intY As Double

Dim LineMag As Double

   Distance = 0
   intX = 0
   intY = 0
   
   LineMag = Magnitude(X1, Y1, X2, Y2)
   U = ((ptX - X1) * (X2 - X1))
   U = U + ((ptY - Y1) * (Y2 - Y1))
   If LineMag <> 0 Then
      U = U / (LineMag * LineMag)
   Else
      U = 0
   End If
   
   If U < 0# Or U > 1# Then   'closest point does not fall within line segment
      DistanceToLine = 0
      Exit Function
   End If
   
   intX = X1 + U * (X2 - X1)
   intY = Y1 + U * (Y2 - Y1)
   
   Distance = Magnitude(ptX, ptY, intX, intY)
   DistanceToLine = 1
End Function

Public Sub LineAPI(oCtrl, ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long, ByVal nWidth As Long, ByVal nColor As Long, ByVal lStyle As Long)
Dim lbLogBrush As LOGBRUSH
Dim hPen As Long
Dim hPenOld As Long
Dim ptOldPoint As POINTAPI
Dim lVar As Long
Dim lStyleArr() As Long
Dim nStyles As Long
Dim lDotFactor As Long
Dim lDashFactor As Long
Dim lFactor As Long

   If oCtrl.ScaleMode = vbTwips Then
      X1 = X1 / Screen.TwipsPerPixelX
      Y1 = Y1 / Screen.TwipsPerPixelY
      X2 = X2 / Screen.TwipsPerPixelX
      Y2 = Y2 / Screen.TwipsPerPixelY
   End If

'   If nWidth = 1 And lStyle = vbSolid Then
'      oCtrl.Line (CDbl(X1), CDbl(Y1))-(CDbl(X1), CDbl(Y1)), nColor
'      GoTo exit_sub
'   End If

   lbLogBrush.lbColor = nColor
   lbLogBrush.lbHatch = 0
   lbLogBrush.lbStyle = BS_SOLID
   
   ReDim lStyleArr(0)
   nStyles = 0
   
   If nWidth = 1 Or nWidth = 2 Then
      lDotFactor = 2
      'lDashFactor = 4
      'lFactor = 0
   Else
      lDotFactor = (nWidth - 1) * 2 '(nWidth - 2) * 2
   End If
   lDashFactor = lDotFactor * 2
   lFactor = lDotFactor + (lDashFactor - lDotFactor) / 2
   
   If lStyle = PS_SOLID Then
      hPen = ExtCreatePen((PS_GEOMETRIC Or lStyle Or PS_ENDCAP_FLAT), nWidth, lbLogBrush, 0, ByVal 0&)        'RGB(0, 255, 0));     'Create a green pen.
   Else
      If lStyle = PS_DOT Then
         nStyles = 2
         ReDim lStyleArr(1)
         lStyleArr(0) = lDotFactor '2 + lFactor 'lFactor
         lStyleArr(1) = lDotFactor '2 + lFactor 'lFactor
      ElseIf lStyle = PS_DASH Then
         nStyles = 2
         ReDim lStyleArr(1)
         lStyleArr(0) = lDashFactor '4 + lFactor
         lStyleArr(1) = lDashFactor '4 + lFactor
      ElseIf lStyle = PS_DASHDOT Then
         nStyles = 4
         ReDim lStyleArr(3)
         lStyleArr(0) = lDashFactor '4 + lFactor
         lStyleArr(1) = lFactor ' + (lDashFactor - lDotFactor) / 2 '3 + lFactor
         lStyleArr(2) = lDotFactor '2 + lFactor
         lStyleArr(3) = lFactor '+ (lDashFactor - lDotFactor) / 2 '3 + lFactor
      ElseIf lStyle = PS_DASHDOTDOT Then
         nStyles = 6
         ReDim lStyleArr(5)
         lStyleArr(0) = lDashFactor '4 + lFactor
         lStyleArr(1) = lFactor '+ (lDashFactor - lDotFactor) / 2 '3 + lFactor
         lStyleArr(2) = lDotFactor '2 + lFactor
         lStyleArr(3) = lFactor '+ (lDashFactor - lDotFactor) / 2 '3 + lFactor
         lStyleArr(4) = lDotFactor '2 + lFactor
         lStyleArr(5) = lFactor '+ (lDashFactor - lDotFactor) / 2 '3 + lFactor
      End If
   
      If nStyles <> 0 Then
         hPen = ExtCreatePen((PS_GEOMETRIC Or PS_USERSTYLE Or PS_ENDCAP_FLAT), nWidth, lbLogBrush, nStyles, lStyleArr(0))          'RGB(0, 255, 0));     'Create a green pen.
      Else
         hPen = ExtCreatePen((PS_GEOMETRIC Or lStyle Or PS_ENDCAP_FLAT), nWidth, lbLogBrush, 0, ByVal 0&)        'RGB(0, 255, 0));     'Create a green pen.
      End If
   End If
   
   hPenOld = SelectObject(oCtrl.hdc, hPen)     ' Select the new pen and draw
   
   lVar = MoveToEx(oCtrl.hdc, X1, Y1, ptOldPoint)
   lVar = LineTo(oCtrl.hdc, X2, Y2)
   
   'clean up
   lVar = SelectObject(oCtrl.hdc, hPenOld)
   lVar = DeleteObject(hPen)

exit_sub:
   Exit Sub
End Sub

