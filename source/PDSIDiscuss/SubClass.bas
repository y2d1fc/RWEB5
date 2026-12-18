Attribute VB_Name = "SubClass"
Option Explicit

'Private Const HORNER_MIN_WIDTH = 10995
'Private Const HORNER_MIN_HEIGHT = 8205 '7455

Private lpPrevWndProc() As Long
Private hWndPrev() As Long

Private sglMinWidth() As Single
Private sglMinHeight() As Single

Public Type NMHDR
   hwndFrom As Long  'Window handle of control sending message
   idfrom As Long    'Identifier of control sending message
   code As Long      'Specifies the notification code
End Type

Private Const WM_NOTIFY = &H4E
Private Const WM_DESTROY = &H2
Private Const WM_SIZE = &H5
Private Const WM_SIZING = &H214

Private Const LVN_FIRST = -100&
Private Const LVN_BEGINDRAG = (LVN_FIRST - 9)


'wParam for WM_SIZING message
Private Const WMSZ_LEFT = 1
Private Const WMSZ_RIGHT = 2
Private Const WMSZ_TOP = 3
Private Const WMSZ_TOPLEFT = 4
Private Const WMSZ_TOPRIGHT = 5
Private Const WMSZ_BOTTOM = 6
Private Const WMSZ_BOTTOMLEFT = 7
Private Const WMSZ_BOTTOMRIGHT = 8

Private Type RECT
   Left As Long
   Top As Long
   Right As Long
   Bottom As Long
End Type

Private Declare Sub CopyMemory Lib "Kernel32" Alias "RtlMoveMemory" (hpvDest As Any, hpvSource As Any, ByVal cbCopy As Long)

Private Const GWL_WNDPROC = -4

Private Declare Function CallWindowProc Lib "USER32" Alias "CallWindowProcA" (ByVal lpPrevWndFunc As Long, ByVal hWnd As Long, ByVal Msg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function SetWindowLong Lib "USER32" Alias "SetWindowLongA" (ByVal hWnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long


Public Sub HookLimitSize(hWnd As Long, sglWidth, sglHeight)
Dim lCount As Long

   On Error Resume Next
   lCount = UBound(hWndPrev())
   If Err.Number <> 0 Then
      On Error GoTo 0
      ReDim hWndPrev(0)
      ReDim lpPrevWndProc(0)
      ReDim sglMinWidth(0)
      ReDim sglMinHeight(0)
   End If
   
   On Error GoTo 0
   
   lCount = UBound(hWndPrev())
 
   lCount = lCount + 1
   ReDim Preserve hWndPrev(lCount)
   ReDim Preserve lpPrevWndProc(lCount)
   ReDim Preserve sglMinWidth(lCount)
   ReDim Preserve sglMinHeight(lCount)
   
   hWndPrev(lCount) = hWnd
   sglMinWidth(lCount) = sglWidth
   sglMinHeight(lCount) = sglHeight
   
   lpPrevWndProc(lCount) = SetWindowLong(hWndPrev(lCount), GWL_WNDPROC, AddressOf WindowProcLimitSize)
End Sub


Public Sub HookListViewNoDrag(hWnd As Long)
Dim lCount As Long
   
   lCount = UBound(hWndPrev)
   
   hWndPrev(lCount) = hWnd
   
   lpPrevWndProc(lCount) = SetWindowLong(hWndPrev(lCount), GWL_WNDPROC, AddressOf WindowProcListViewNoDrag)
   
   lCount = lCount - 1
   ReDim Preserve hWndPrev(lCount)
   ReDim Preserve lpPrevWndProc(lCount)
   ReDim Preserve sglMinWidth(lCount)
   ReDim Preserve sglMinHeight(lCount)
   
End Sub


Public Sub Unhook()
Dim Temp As Long
Dim lCount As Long
   
   If App.LogMode Then
   
      lCount = UBound(hWndPrev)
      
      If lpPrevWndProc(lCount) Then
         Temp = SetWindowLong(hWndPrev(lCount), GWL_WNDPROC, lpPrevWndProc(lCount))
         lpPrevWndProc(lCount) = 0
      End If
      
      lCount = lCount - 1
      ReDim Preserve hWndPrev(lCount)
      ReDim Preserve lpPrevWndProc(lCount)
      ReDim Preserve sglMinWidth(lCount)
      ReDim Preserve sglMinHeight(lCount)
   End If
   
End Sub


Function WindowProcLimitSize(ByVal hw As Long, ByVal uMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Dim bForceMinDimension As Boolean
Dim rc As RECT
Dim lCount As Long
Dim lIdx As Long
Dim lVar As Long

   lCount = UBound(hWndPrev)
   
   For lVar = 1 To lCount
      If hw = hWndPrev(lVar) Then
         lIdx = lVar
         Exit For
      End If
   Next
   
'If lCount > 1 Then
'   Debug.Print hw, hWndPrev(1), hWndPrev(2)
'End If
   bForceMinDimension = False
   
   Select Case uMsg
   
      Case WM_SIZING
      
        'copy the RECT pointed to in
        'lParam into a RECT structure
         CopyMemory rc, ByVal lParam, LenB(rc)
               
         'Debug.Print rc.Bottom * Screen.TwipsPerPixelY, rc.Right * Screen.TwipsPerPixelY
         

         'wParam tells which one of the eight
         'possible resizing handles is being used.
         'Set the appropriate RECT member to the
         'size required to maintain aspect ratio,
         'and copy back into the RECT struct for
         'processing by Windows.
         Select Case wParam
         
            Case WMSZ_LEFT
               'Left
               If ((rc.Right - rc.Left) * Screen.TwipsPerPixelX) < sglMinWidth(lIdx) Then
                  rc.Left = ((rc.Right * Screen.TwipsPerPixelX) - sglMinWidth(lIdx)) / Screen.TwipsPerPixelX
                  bForceMinDimension = True
               End If
   
            Case WMSZ_RIGHT
               'Right
               If ((rc.Right - rc.Left) * Screen.TwipsPerPixelX) < sglMinWidth(lIdx) Then
                  rc.Right = ((rc.Left * Screen.TwipsPerPixelX) + sglMinWidth(lIdx)) / Screen.TwipsPerPixelX
                  bForceMinDimension = True
               End If
   
            Case WMSZ_TOP
               'Top
               If ((rc.Bottom - rc.Top) * Screen.TwipsPerPixelY) < sglMinHeight(lIdx) Then
                  rc.Top = ((rc.Bottom * Screen.TwipsPerPixelY) - sglMinHeight(lIdx)) / Screen.TwipsPerPixelY
                  bForceMinDimension = True
               End If
   
            Case WMSZ_BOTTOM
               'Bottom
               If ((rc.Bottom - rc.Top) * Screen.TwipsPerPixelY) < sglMinHeight(lIdx) Then
                  rc.Bottom = ((rc.Top * Screen.TwipsPerPixelY) + sglMinHeight(lIdx)) / Screen.TwipsPerPixelY
                  bForceMinDimension = True
               End If
   
            Case WMSZ_TOPLEFT
               'Top
               If ((rc.Bottom - rc.Top) * Screen.TwipsPerPixelY) < sglMinHeight(lIdx) Then
                  rc.Top = ((rc.Bottom * Screen.TwipsPerPixelY) - sglMinHeight(lIdx)) / Screen.TwipsPerPixelY
                  bForceMinDimension = True
               End If
               'Left
               If ((rc.Right - rc.Left) * Screen.TwipsPerPixelX) < sglMinWidth(lIdx) Then
                  rc.Left = ((rc.Right * Screen.TwipsPerPixelX) - sglMinWidth(lIdx)) / Screen.TwipsPerPixelX
                  bForceMinDimension = True
               End If
               
            Case WMSZ_TOPRIGHT
               'Top
               If ((rc.Bottom - rc.Top) * Screen.TwipsPerPixelY) < sglMinHeight(lIdx) Then
                  rc.Top = ((rc.Bottom * Screen.TwipsPerPixelY) - sglMinHeight(lIdx)) / Screen.TwipsPerPixelY
                  bForceMinDimension = True
               End If
               'Right
               If ((rc.Right - rc.Left) * Screen.TwipsPerPixelX) < sglMinWidth(lIdx) Then
                  rc.Right = ((rc.Left * Screen.TwipsPerPixelX) + sglMinWidth(lIdx)) / Screen.TwipsPerPixelX
                  bForceMinDimension = True
               End If
   
            Case WMSZ_BOTTOMLEFT
               'Bottom
               If ((rc.Bottom - rc.Top) * Screen.TwipsPerPixelY) < sglMinHeight(lIdx) Then
                  rc.Bottom = ((rc.Top * Screen.TwipsPerPixelY) + sglMinHeight(lIdx)) / Screen.TwipsPerPixelY
                  bForceMinDimension = True
               End If
               'Left
               If ((rc.Right - rc.Left) * Screen.TwipsPerPixelX) < sglMinWidth(lIdx) Then
                  rc.Left = ((rc.Right * Screen.TwipsPerPixelX) - sglMinWidth(lIdx)) / Screen.TwipsPerPixelX
                  bForceMinDimension = True
               End If
               
            Case WMSZ_BOTTOMRIGHT
               'Bottom
               If ((rc.Bottom - rc.Top) * Screen.TwipsPerPixelY) < sglMinHeight(lIdx) Then
                  rc.Bottom = ((rc.Top * Screen.TwipsPerPixelY) + sglMinHeight(lIdx)) / Screen.TwipsPerPixelY
                  bForceMinDimension = True
               End If
               'Right
               If ((rc.Right - rc.Left) * Screen.TwipsPerPixelX) < sglMinWidth(lIdx) Then
                  rc.Right = ((rc.Left * Screen.TwipsPerPixelX) + sglMinWidth(lIdx)) / Screen.TwipsPerPixelX
                  bForceMinDimension = True
               End If
   
            End Select
      
      Case WM_DESTROY:
        'kill subclassing if active
         If lpPrevWndProc(lIdx) <> 0 Then
            Call Unhook
         End If
      
   End Select
    
   If bForceMinDimension Then
      uMsg = WM_SIZE
      CopyMemory ByVal lParam, rc, LenB(rc)
      WindowProcLimitSize = 1
   End If
   
  'process windows messages
   WindowProcLimitSize = CallWindowProc(lpPrevWndProc(lIdx), hWndPrev(lIdx), uMsg, wParam, lParam)

End Function


Function WindowProcListViewNoDrag(ByVal hw As Long, ByVal uMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Dim nmh As NMHDR
Dim rc As RECT
Dim lCount As Long

'               Debug.Print " uMsg:" & uMsg;
'               Debug.Print " wParam:" & wParam;
'               Debug.Print " lParam:" & lParam;
   Select Case uMsg
   
      Case WM_NOTIFY
'               Debug.Print "WM_NOTIFY";
      
         CopyMemory nmh, ByVal lParam, Len(nmh)
         
         Select Case nmh.code
            Case LVN_BEGINDRAG
               'Notifies a list view control's
               'parent window that a dgar-and-drop
               'operation involving the left
               'mouse button is being initiated
               WindowProcListViewNoDrag = 1
'               Debug.Print "Nodrag";
               Exit Function
         End Select
   
      Case WM_DESTROY:
        'kill subclassing if active
         If lpPrevWndProc(lCount) <> 0 Then
            Call Unhook
         End If
   
   End Select  'uMsg
    
   'Pass message on to original window message handler
   WindowProcListViewNoDrag = CallWindowProc(lpPrevWndProc(lCount), hWndPrev(lCount), uMsg, wParam, lParam)
   
End Function


