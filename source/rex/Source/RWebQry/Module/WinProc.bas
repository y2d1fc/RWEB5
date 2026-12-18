Attribute VB_Name = "WinProc"

'Module         : WinProc
'Abstract       : Subclass listview to trap WM_DROPFILES message
'Author         : Dany Irawan
'Created        : October 12, 2005
'Dependency     : WinAPI32.bas, Constant.Bas
'Modifications  : -

Option Explicit

Public Function WndProc(ByVal Hwnd As Long, ByVal msg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
    
    Dim n As Long, iLoop As Long, FileInfo As Long
    Dim Buffer As String * 256, tmp As String
    Dim length As Long
    'buffer = Space(256)
    
    If msg = WM_DROPFILES Then
        objDragDrop.ClearFileNames
        FileInfo = wParam
        n = DragQueryFile(FileInfo, -1&, vbNullString, 0)
        For iLoop = 0 To n - 1
            length = DragQueryFile(FileInfo, iLoop, ByVal Buffer, 256)
            Buffer = Trim(Buffer)
            objDragDrop.AddInFileNames Buffer
        Next
        
        objDragDrop.NowRaiseEvent
        
        DragFinish FileInfo 'wParam
        WndProc = 0
    Else
        WndProc = CallWindowProc(objDragDrop.PreviousHandler, Hwnd, msg, wParam, lParam)
    End If
    
    
End Function
