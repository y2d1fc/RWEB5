Attribute VB_Name = "modWellGraphicsGraphUtil"
Option Explicit

Declare Function DrawTextEx Lib "USER32" Alias "DrawTextExA" (ByVal hDC As Long, ByVal lpsz As String, ByVal nCount As Long, lpRect As RECT, ByVal wFormat As Long, ByVal lpDrawTextParams As Long) As Long
Declare Function CreateFontIndirect Lib "GDI32" Alias "CreateFontIndirectA" (lpLogFont As LOGFONT) As Long
Declare Function SelectObject Lib "GDI32" (ByVal hDC As Long, ByVal hObject As Long) As Long
Declare Function DeleteObject Lib "GDI32" (ByVal hObject As Long) As Long

Declare Function AppendMenu Lib "USER32" Alias "AppendMenuA" (ByVal hMenu As Long, ByVal wFlags As Long, ByVal wIDNewItem As Long, ByVal lpNewItem As String) As Long
Declare Function DestroyMenu Lib "USER32" (ByVal hMenu As Long) As Long
Declare Function TrackPopupMenu Lib "USER32" (ByVal hMenu As Long, ByVal wFlags As Long, ByVal X As Long, ByVal Y As Long, ByVal nReserved As Long, ByVal hwnd As Long, lprc As RECT) As Long
Declare Function GetCursorPos Lib "USER32" (lpPoint As POINTAPI) As Long

Declare Function CreatePopupMenu Lib "USER32" () As Long


Public Const DT_WORDBREAK = &H10&
Public Const DT_END_ELLIPSIS = &H8000&   '32768
Public Const DT_WORD_ELLIPSIS = &H40000  '262144
Public Const DT_MODIFYSTRING = &H10000

Public Const MF_UNCHECKED = &H0&
Public Const MF_CHECKED = &H8&
Public Const MF_USECHECKBITMAPS = &H200&
Public Const MF_DEFAULT = &H1000&
Public Const MF_SEPARATOR = &H800&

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

Type RECT
   Left As Long
   Top As Long
   Right As Long
   Bottom As Long
End Type

Type POINTAPI
    X As Long
    Y As Long
End Type





