Attribute VB_Name = "COMUtility"
Option Explicit


' Win32 API functions
Private Declare Function GetProcAddress Lib "Kernel32" (ByVal hModule As Long, ByVal lpProcName As String) As Long
Private Declare Function FreeLibrary Lib "Kernel32" (ByVal hLibModule As Long) As Long
Private Declare Function LoadLibrary Lib "Kernel32" Alias "LoadLibraryA" (ByVal lpLibFileName As String) As Long
'Private Declare Function SetWindowsHook Lib "user32" Alias "SetWindowsHookA" (ByVal nFilterType As Long, ByVal pfnFilterProc As Long) As Long
Private Declare Function SetWindowsHookEx Lib "USER32" Alias "SetWindowsHookExA" (ByVal idHook As Long, ByVal lpfn As Long, ByVal hmod As Long, ByVal dwThreadId As Long) As Long
Private Declare Function UnhookWindowsHookEx Lib "USER32" (ByVal hHook As Long) As Long

Private Declare Function CallWindowProc Lib "USER32" Alias "CallWindowProcA" (ByVal lpPrevWndFunc As Long, ByVal hwnd As Long, ByVal Msg As Any, ByVal wParam As Any, ByVal lParam As Any) As Long

'Declare Function CallNextHookEx Lib "user32" (ByVal hHook As Long, ByVal ncode As Long, ByVal wParam As Long, lParam As Any) As Long
'Declare Function UnhookWindowsHookEx Lib "user32" (ByVal hHook As Long) As Long


' Win32 API constants
Private Const ERROR_SUCCESS = &H0
Private Const WH_SHELL = 10

' Custom enum
Enum REG_TYPE
   REGSVR = 0
   UNREGSVR = 1
End Enum

' Custom constants
Private Const PROC_REG = "DllRegisterServer"
Private Const PROC_UNREG = "DllUnregisterServer"

Public Sub RegisterComponent(ByVal FilePath As String)
    
    RegisterServer 0&, FilePath, True
    
End Sub

Private Function RegisterServer(hwnd As Long, DLLServerPath As String, bRegister As Boolean) As String
Dim strFile As String
Dim strText As String
Dim hLibrary As Long, hProcAddr As Long
Dim strErrorText As String
Dim lVar As Long

   On Error Resume Next
   
   If Dir(DLLServerPath) = "" Then
      GoTo exit_function
   End If

   ' Load server to enable procedure calls
'MsgBox "LoadLibrary(" & DLLServerPath & ")"
   hLibrary = LoadLibrary(DLLServerPath)
'MsgBox "Finished LoadLibrary"

   If hLibrary <> 0 Then
      If bRegister Then
         'Get Address of the DllRegisterServer Method
'MsgBox "GetProcAddress"
         hProcAddr = GetProcAddress(hLibrary, "DllRegisterServer")
'MsgBox "Finished GetProcAddress"
      Else
         'Get Address of the DllUnRegisterServer Method
         hProcAddr = GetProcAddress(hLibrary, "DllUnRegisterServer")
      End If
      
      If hProcAddr <> 0 Then
         'Get the File name without the path
         strFile = Mid$(DLLServerPath, InStrRev(DLLServerPath, "\") + 1, Len(DLLServerPath)) + " - "
         
         'Exec the Method using the Handle
'MsgBox "CallWinProc"
         lVar = CallWindowProc(hProcAddr, hwnd, ByVal 0&, ByVal 0&, ByVal 0&)
'MsgBox "Finished CallWinProc"
         
         'Update the Return Text
         If bRegister Then
            strText = strFile + IIf(hProcAddr > 0, "Registered", "Error")
         Else
            strText = strFile + IIf(hProcAddr > 0, "Unregistered", "Error")
         End If
         
         If lVar <> 0 Then
            If bRegister Then
               App.StartLogging "", vbLogToNT
               App.LogEvent "DllRegisterServer of " & DLLServerPath & " returned " & Format$(Hex(lVar)), vbLogEventTypeWarning
               App.StartLogging "", vbLogOff
            Else
               'App.StartLogging "", vbLogToNT
               'App.LogEvent "DllUnRegisterServer of " & DLLServerPath & " returned " & Format$(Hex(lVar)), vbLogEventTypeWarning
               'App.StartLogging "", vbLogOff
            End If
         End If
      Else
         App.StartLogging "", vbLogToNT
         App.LogEvent "Unable to GetProcAddress(" & IIf(bRegister, "DllRegisterServer", "DllUnRegisterServer") & ")", vbLogEventTypeWarning
         App.StartLogging "", vbLogOff
      End If
      'unmap the library's address
'MsgBox "FreeLibrary"
      Call FreeLibrary(hLibrary)
      
'MsgBox "Finished FreeLibrary"
   Else
      'LogError
      App.StartLogging "", vbLogToNT
      App.LogEvent "Unable to LoadLibrary(" & DLLServerPath & ")", vbLogEventTypeWarning
      App.StartLogging "", vbLogOff
   End If
   
exit_function:
   If App.LogMode <> vbLogOff Then
      App.StartLogging "", vbLogOff
   End If
   RegisterServer = strText
End Function
