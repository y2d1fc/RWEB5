Attribute VB_Name = "modProcessAPI"
Option Explicit
 
Private Declare Function OpenProcess Lib "Kernel32" ( _
    ByVal dwDesiredAccess As Long, ByVal bInheritHandle As Long, ByVal dwProcessId As Long) As Long
    
Private Declare Function CloseHandle Lib "Kernel32" ( _
    ByVal hObject As Long) As Long
 
Private Declare Function EnumProcesses Lib "PSAPI.DLL" ( _
   lpidProcess As Long, ByVal cb As Long, cbNeeded As Long) As Long
 
Private Declare Function EnumProcessModules Lib "PSAPI.DLL" ( _
    ByVal hProcess As Long, lphModule As Long, ByVal cb As Long, lpcbNeeded As Long) As Long
 
Private Declare Function GetModuleBaseName Lib "PSAPI.DLL" Alias "GetModuleBaseNameA" ( _
    ByVal hProcess As Long, ByVal hModule As Long, ByVal lpFileName As String, ByVal nSize As Long) As Long
 
Private Const PROCESS_VM_READ = &H10
Private Const PROCESS_QUERY_INFORMATION = &H400
'-------------------------------------------------------



'-------------------------------------------------------
 
Public Function IsProcessRunning(ByVal sProcess As String) As Boolean
   IsProcessRunning = IsProcessRunningWMI(sProcess)
End Function

Private Function IsProcessRunningWMI(ByVal sProcess As String) As Boolean
'check running process using WMI: get all running process and check if requested process is running

   Dim isExist As Boolean
   isExist = False
   
   'get all running process
   Dim Process As Object
   For Each Process In GetObject("winmgmts:").ExecQuery("Select * from Win32_Process")
       Debug.Print Process.Caption
       If UCase(Process.Caption) = UCase(sProcess) Then isExist = True
   Next

   IsProcessRunningWMI = isExist

End Function
 
Private Function IsProcessRunningAPI(ByVal sProcess As String) As Boolean
'check running process using API
    Const MAX_PATH As Long = 260
    Dim lProcesses() As Long, lModules() As Long, N As Long, lRet As Long, hProcess As Long
    Dim sName As String
    
    sProcess = UCase$(sProcess)
    
    ReDim lProcesses(1023) As Long
    If EnumProcesses(lProcesses(0), 1024 * 4, lRet) Then
        For N = 0 To (lRet \ 4) - 1
            hProcess = OpenProcess(PROCESS_QUERY_INFORMATION Or PROCESS_VM_READ, 0, lProcesses(N))
            If hProcess Then
                ReDim lModules(1023)
                If EnumProcessModules(hProcess, lModules(0), 1024 * 4, lRet) Then
                    sName = String$(MAX_PATH, vbNullChar)
                    GetModuleBaseName hProcess, lModules(0), sName, MAX_PATH
                    sName = Left$(sName, InStr(sName, vbNullChar) - 1)
                    If Len(sName) = Len(sProcess) Then
                        If sProcess = UCase$(sName) Then
                           IsProcessRunningAPI = True
                        End If
                    End If
                End If
            End If
            CloseHandle hProcess
            DoEvents
        Next N
    End If
End Function
 


