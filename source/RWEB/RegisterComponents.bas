Attribute VB_Name = "RegisterComponents"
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

' Custom variables
Dim hModule As Long


Public Sub RegisterPDSIComponents()
Dim lResult As Long
Dim sComponent As String
Dim sCompPath As String

   'LogMode=0 - Source
   'LogMode=1 - EXE
   If App.LogMode = 0 Then
      Exit Sub
   End If
   
   'UnRegister obsolete components
   sComponent = String$(255, Chr$(0))
   sComponent = App.Path & "\Geol_UOM.dll" ' + Chr$(0)
'   lResult = REG_UNREG(sComponent, UNREGSVR)
'   If lResult = 0 Then
'      MsgBox "DLLUnRegisterServer failed for component '" & sComponent & "'"
'   End If
'   SCAN_RESULT lResult, UNREGSVR
'   MsgBox RegisterServer(0&, sComponent, False)
   
'Don't bother unregistering these anymore
'   RegisterServer 0&, sComponent, False
'
'   sComponent = App.Path & "\CGLocaleSettings.dll"
'   RegisterServer 0&, sComponent, False
   
   
   sComponent = App.Path & "\PDSIGraphing.ocx"
   RegisterServer 0&, sComponent, False
   

   'Register components
   
   sComponent = App.Path & "\PDSILocaleSettings.dll"
   RegisterServer 0&, sComponent, True
   
   sComponent = App.Path & "\PDSIUOM.dll"
   RegisterServer 0&, sComponent, True
   
   sComponent = App.Path & "\CRUFLUNITS.dll"
   RegisterServer 0&, sComponent, True
   
   sComponent = App.Path & "\CRUFLPDSI.dll"
   RegisterServer 0&, sComponent, True
   
   sComponent = App.Path & "\PDSISecurity2.dll"
   RegisterServer 0&, sComponent, True
   
   sComponent = App.Path & "\PDSIReport.dll"
   RegisterServer 0&, sComponent, True

   sComponent = App.Path & "\PDSIExport.dll"
   RegisterServer 0&, sComponent, True

   sComponent = App.Path & "\PDSIGraphing.ocx"
   RegisterServer 0&, sComponent, True

   sComponent = App.Path & "\PDSISCalc.dll"
   RegisterServer 0&, sComponent, True

   sComponent = App.Path & "\PDSIDiscuss.dll"
   RegisterServer 0&, sComponent, True
   
   sComponent = App.Path & "\PDSIImport.dll"
   RegisterServer 0&, sComponent, True

   sComponent = App.Path & "\PDSIPaste.dll"
   RegisterServer 0&, sComponent, True

   'sComponent = App.Path & "\RWebQry.dll"
   sComponent = App.Path & "\PDSIQry.dll"
   RegisterServer 0&, sComponent, True

End Sub


Public Function REG_UNREG(ByVal szServerFile As String, rgRegType As REG_TYPE) As Long
Dim RETCODE As Long
Dim PROCADDR As Long, PROCNAME As String

   ' Get the operation type to execute
   Select Case rgRegType
      Case REGSVR     ' Register server
         PROCNAME = PROC_REG
      Case UNREGSVR   ' Unregister server
         PROCNAME = PROC_UNREG
   End Select
   
   ' Load server to enable procedure calls
   hModule = LoadLibrary(szServerFile)
   
   ' Get the procedure address
   PROCADDR = GetProcAddress(hModule, PROCNAME)
   
   ' Call the procedure
   RETCODE = SetWindowsHookEx(WH_SHELL, PROCADDR, App.hInstance, App.ThreadID)
   
   REG_UNREG = RETCODE
End Function


Private Sub SCAN_RESULT(ByVal lResult As Long, ByVal rgMode As REG_TYPE)
Dim PROC As String
  
   Select Case rgMode
      Case REGSVR
         PROC = PROC_REG
      Case UNREGSVR
         PROC = PROC_UNREG
   End Select
   
   If lResult <> 0 Then
      'MsgBox PROC & " success", vbInformation ', "VBregsvr32"
   Else
      'MsgBox PROC & " failed", vbCritical ', "VBregsvr32"
   End If
   
   ' Unhook the proc to release the library
   Call UnhookWindowsHookEx(lResult)
   
   ' Unload server
   Call FreeLibrary(hModule)
End Sub



Private Function RegisterServer(hwnd As Long, DLLServerPath As String, bRegister As Boolean) As String
Dim strFile As String
Dim strText As String
Dim hLibrary As Long, hProcAddr As Long
Dim strErrorText As String
Dim lVar As Long

   On Error Resume Next
   
   If Not FileExist(DLLServerPath) Then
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
