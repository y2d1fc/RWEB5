Attribute VB_Name = "WinProc"
Option Explicit

Public Const WM_VSCROLL = &H115

Public objTextBox As TextBoxHelper

Public Function WndProc(ByVal hwnd As Long, ByVal Msg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
    
    
    If Msg = WM_VSCROLL Then
        
        objTextBox.RaiseScrollEvent wParam
        WndProc = CallWindowProc(objTextBox.PreviousHandler, hwnd, Msg, wParam, lParam)
    Else
        WndProc = CallWindowProc(objTextBox.PreviousHandler, hwnd, Msg, wParam, lParam)
    End If
    
    
End Function
