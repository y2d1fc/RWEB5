Attribute VB_Name = "TextBoxHelper2"
Option Explicit

Private Declare Function SendMessageByVal _
   Lib "user32" Alias "SendMessageA" _
   (ByVal Hwnd As Long, ByVal wMsg As _
   Long, ByVal wParam As Long, _
   ByVal lParam As Long) As Long
Private Declare Function SendMessageString _
   Lib "user32" Alias "SendMessageA" _
   (ByVal Hwnd As Long, ByVal wMsg As _
   Long, ByVal wParam As Long, _
   ByVal lParam As String) As Long
      
Private Const EM_GETLINECOUNT = &HBA
Private Const EM_SCROLL = &HB5
Private Const EM_LINESCROLL = &HB6
Private Const EM_LINEINDEX = &HBB
Private Const EM_LINELENGTH = &HC1


Public Function GetLineCount(ByRef TextBox As TextBox) As Long
    GetLineCount = SendMessageByVal(TextBox.Hwnd, EM_GETLINECOUNT, 0, 0)
End Function

Public Sub Scroll(ByRef TextBox As TextBox, ByVal Columns As Long, ByVal Lines As Long)
    SendMessageByVal TextBox.Hwnd, EM_LINESCROLL, Columns, Lines
End Sub

Public Function GetLineText(ByRef TextBox As TextBox, ByVal LineNumber As Long) As String
    
    Dim Index As Long, Length As Long
    Index = SendMessageByVal(TextBox.Hwnd, EM_LINEINDEX, LineNumber, 0)
    Length = SendMessageByVal(TextBox.Hwnd, EM_LINELENGTH, Index, 0)
    ' You can now extract the line
    ' (Index is zero-based)
    GetLineText = Mid$(TextBox.Text, Index + 1, Length)

End Function
