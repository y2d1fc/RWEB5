Attribute VB_Name = "modMain"
Option Explicit

Public objServer As SQLDMO.SQLServer
Public dmoApp As SQLDMO.Application

Private sStatusText As String

Public Enum optAction
    act_Null = 0
    act_Response = 1
    act_Computed = 2
    act_DBTasks = 99
    act_DBOption = 100
    act_User = 200
    act_Tbl = 300
    act_Bck = 400
    act_Login = 500
    act_SP = 600
    act_Tri = 700
    act_View = 800
    act_Roles = 900
    act_UDT = 1000
End Enum


Public Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, lParam As Any) As Long
Public Declare Function GetWindowLong Lib "user32" Alias "GetWindowLongA" (ByVal hWnd As Long, ByVal nIndex As Long) As Long
Public Declare Function SetWindowLong Lib "user32" Alias "SetWindowLongA" (ByVal hWnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
Public Declare Function SetWindowPos Lib "user32" (ByVal hWnd As Long, ByVal hWndInsertAfter As Long, ByVal x As Long, ByVal y As Long, ByVal cx As Long, ByVal cy As Long, ByVal wFlags As Long) As Long
Public Declare Function GetSysColor Lib "user32" (ByVal nIndex As Long) As Long

Public mgMulti   As Long


Public Declare Function GetComputerName Lib "kernel32" Alias "GetComputerNameA" (ByVal lpBuffer As String, nSize As Long) As Long


Public Const PROGRESS_CLASS = "msctls_progress32"

Declare Function CreateWindowEx Lib "user32" Alias "CreateWindowExA" _
                          (ByVal dwExStyle As Long, ByVal lpClassName As String, _
                           ByVal lpWindowName As String, ByVal dwStyle As Long, _
                           ByVal x As Long, ByVal y As Long, _
                           ByVal nWidth As Long, ByVal nHeight As Long, _
                           ByVal hWndParent As Long, ByVal hMenu As Long, _
                           ByVal hInstance As Long, lpParam As Any) As Long
' Styles
Public Const PBS_SMOOTH = &H1    ' IE3 and later
Public Const PBS_VERTICAL = &H4   ' IE3 and later
Public Const WS_VISIBLE = &H10000000
Public Const WS_CHILD = &H40000000

Declare Function DestroyWindow Lib "user32" (ByVal hWnd As Long) As Long

Declare Function IsWindow Lib "user32" (ByVal hWnd As Long) As Long

Declare Function MoveWindow Lib "user32" _
                              (ByVal hWnd As Long, _
                              ByVal x As Long, ByVal y As Long, _
                              ByVal nWidth As Long, ByVal nHeight As Long, _
                              ByVal bRepaint As Long) As Long

'Declare Function SendMessage Lib "user32" Alias "SendMessageA" _
                          (ByVal hwnd As Long, ByVal wMsg As Long, _
                          wParam As Any, lParam As Any) As Long

' =============================================
' Messages

Public Const WM_USER = &H400

' The PBM_SETRANGE message sets the minimum and maximum values
' for a progress bar and redraws the bar to reflect the new range.
' wParam = 0
' lParam =nMinRange Or (nMaxRange * &H10000)
' nMinRange = Minimum range value specified in the lParam low word.
'                     Default value is zero.
' nMaxRange = Maximum range value specified in the lParam high word.
'                      Default value is 100.
' Returns the previous range values if successful, or zero otherwise. The
' low-order word specifies the previous minimum value, and the high-order
' word specifies the previous maximum value.
Public Const PBM_SETRANGE = (WM_USER + 1)

' The PBM_SETPOS message sets the current position for a progress bar
' and redraws the bar to reflect the new position.
' wParam = New position.
' lParam = 0
' Returns the previous position.
Public Const PBM_SETPOS = (WM_USER + 2)

 'The PBM_DELTAPOS message advances the current position of a progress
' bar by a specified increment and redraws the bar to reflect the new position.
' wParam = Amount to advance the position.
' lParam = 0
' Returns the previous position.
Public Const PBM_DELTAPOS = (WM_USER + 3)

' The PBM_SETSTEP message specifies the step increment for a progress bar.
' The step increment is the amount by which the progress bar increases its
' current position whenever it receives a PBM_STEPIT message. By default, the
' step increment is set to 10.
' wParam = New step increment.
' lParam = 0
' Returns the previous step increment.
Public Const PBM_SETSTEP = (WM_USER + 4)

' The PBM_STEPIT message advances the current position for a progress bar by
' the step increment and redraws the bar to reflect the new position. An application
' sets the step increment by sending the PBM_SETSTEP message.
' wParam = 0
' lParam = 0
' Returns the previous position.
' When the position exceeds the maximum range value, this message resets the
' current position so that the progress indicator starts over again from the beginning.
Public Const PBM_STEPIT = (WM_USER + 5)

'====================================
' IE3 and later...

' The PBM_SETRANGE32 message sets the range of a progress bar control to
' a 32-bit value.
' wParam = A 32-bit value that represents the low limit to be set for the progress
'                 bar control.
' lParam = A 32-bit value that represents the high limit to be set for the progress
'               bar control.
' Returns a DWORD that holds the previous 16-bit low limit in its low word, and
' the previous 16-bit high limit in its high word. If the previous ranges were 32-bit
' values, the return value consists of the low words of both 32-bit limits.
' To retrieve the entire high and low 32-bit values, use the PBM_GETRANGE
' message.
Public Const PBM_SETRANGE32 = (WM_USER + 6)

' The PBM_GETRANGE message retrieves information about the current high
' and low limits of a given progress bar control.
' wParam = Flag value specifying which limit value is to be used as the message's
'                 return value.This parameter can be one of the following values.
'                 Value       Meaning
'                 TRUE       Return the low limit.
'                 FALSE     Return the high limit.
' lParam = Address of a PBRANGE structure that is to be filled with the high and
'               low limits of the progress bar control. If this parameter is set to NULL,
'               the control will return only the limit specified by wParam
' Returns an INT that represents the limit value specified by wParam. If
' lParam is not NULL, lParam must point to a PBRANGE structure that is to
' be filled with both limit values.
Public Const PBM_GETRANGE = (WM_USER + 7)

Type PPBRANGE
   iLow As Integer
   iHigh As Integer
End Type

' The PBM_GETPOS message retrieves the current position of the progress bar.
' wParam = 0
' lParam = 0
' Returns a UINT that represents the current position of the progress bar.
Public Const PBM_GETPOS = (WM_USER + 8)


Public Const TVS_HASLINES As Long = 2

Public Const TV_FIRST As Long = &H1100
Public Const TVM_SETBKCOLOR As Long = (TV_FIRST + 29)
Public Const TVM_GETBKCOLOR As Long = (TV_FIRST + 31)


Public Const COLOR_WINDOW As Long = 5
Public Const COLOR_BTNFACE = 15
Public Const COLOR_GRAYTEXT = 17
Public Const COLOR_WINDOWTEXT = 8
   
Public Const LVM_FIRST As Long = &H1000
Public Const LVM_SETCOLUMNWIDTH As Long = (LVM_FIRST + 30)
Public Const LVSCW_AUTOSIZE As Long = -1
Public Const LVSCW_AUTOSIZE_USEHEADER As Long = -2


'Private Const LVM_FIRST = &H1000
Public Const GWL_STYLE As Long = (-16)
Public Const LVM_GETHEADER = (LVM_FIRST + 31)

Public Const HDS_BUTTONS As Long = &H2

Public Const HDI_BITMAP = &H10
Public Const HDI_IMAGE = &H20
Public Const HDI_FORMAT = &H4
Public Const HDI_TEXT = &H2

Public Const HDF_BITMAP_ON_RIGHT = &H1000
Public Const HDF_BITMAP = &H2000
Public Const HDF_IMAGE = &H800
Public Const HDF_STRING = &H4000

Public Const HDM_FIRST = &H1200
Public Const HDM_SETITEM = (HDM_FIRST + 4)
Public Const HDM_SETIMAGELIST = (HDM_FIRST + 8)
Public Const HDM_GETIMAGELIST = (HDM_FIRST + 9)

Public Const SWP_DRAWFRAME As Long = &H20
Public Const SWP_NOMOVE As Long = &H2
Public Const SWP_NOSIZE As Long = &H1
Public Const SWP_NOZORDER As Long = &H4
Public Const SWP_FLAGS As Long = SWP_NOZORDER Or SWP_NOSIZE Or SWP_NOMOVE Or SWP_DRAWFRAME

Public Type HD_ITEM
    mask As Long
    cxy As Long
    pszText As String
    hbm As Long
    cchTextMax As Long
    fmt As Long
    lParam As Long
    iImage As Long
    iOrder As Long
End Type


Private Const ERROR_SUCCESS As Long = 0
Private Const MAX_PATH As Long = 260

Private Declare Function WNetGetConnection Lib "mpr.dll" _
   Alias "WNetGetConnectionA" _
  (ByVal lpszLocalName As String, _
   ByVal lpszRemoteName As String, _
   cbRemoteName As Long) As Long
   
Private Declare Function PathIsNetworkPath Lib "shlwapi.dll" _
   Alias "PathIsNetworkPathA" _
  (ByVal pszPath As String) As Long
  
Private Declare Function PathIsUNC Lib "shlwapi.dll" _
   Alias "PathIsUNCA" _
  (ByVal pszPath As String) As Long
  
Private Declare Function PathStripToRoot Lib "shlwapi.dll" _
   Alias "PathStripToRootA" _
  (ByVal pPath As String) As Long
  
Private Declare Function PathSkipRoot Lib "shlwapi.dll" _
   Alias "PathSkipRootA" _
  (ByVal pPath As String) As Long
  
Private Declare Function lstrlenW Lib "kernel32" _
  (ByVal lpString As Long) As Long

Private Declare Function lstrcpyA Lib "kernel32" _
  (ByVal RetVal As String, ByVal Ptr As Long) As Long
                        
Private Declare Function lstrlenA Lib "kernel32" _
  (ByVal Ptr As Any) As Long



' Declare for Registry functions

Const HKEY_CLASSES_ROOT = &H80000000
Const HKEY_CURRENT_USER = &H80000001
Const HKEY_LOCAL_MACHINE = &H80000002
Const HKEY_USERS = &H80000003
Const HKEY_PERFORMANCE_DATA = &H80000004
Const HKEY_CURRENT_CONFIG = &H80000005
Const HKEY_DYN_DATA = &H80000006

Private Declare Function RegCloseKey Lib "advapi32.dll" (ByVal hKey As Long) As _
    Long
Private Declare Function RegOpenKeyEx Lib "advapi32.dll" Alias "RegOpenKeyExA" _
    (ByVal hKey As Long, ByVal lpSubKey As String, ByVal ulOptions As Long, _
    ByVal samDesired As Long, phkResult As Long) As Long
Private Declare Function RegQueryValue Lib "advapi32.dll" Alias _
    "RegQueryValueA" (ByVal hKey As Long, ByVal lpSubKey As String, _
    ByVal lpValue As String, lpcbValue As Long) As Long

' Note that if you declare lpData as String, then it is necessary to pass it
' with ByVal
Private Declare Function RegQueryValueEx Lib "advapi32.dll" Alias _
    "RegQueryValueExA" (ByVal hKey As Long, ByVal lpValueName As String, _
    ByVal lpReserved As Long, lpType As Long, lpData As Any, _
    lpcbData As Long) As Long
Private Declare Function RegEnumKey Lib "advapi32.dll" Alias "RegEnumKeyA" _
    (ByVal hKey As Long, ByVal dwIndex As Long, ByVal lpName As String, _
    ByVal cbName As Long) As Long
Private Declare Function RegEnumValue Lib "advapi32.dll" Alias "RegEnumValueA" _
    (ByVal hKey As Long, ByVal dwIndex As Long, ByVal lpValueName As String, _
    lpcbValueName As Long, ByVal lpReserved As Long, lpType As Long, _
    ByVal lpData As String, lpcbData As Long) As Long
Private Declare Function RegOpenKey Lib "advapi32.dll" Alias "RegOpenKeyA" _
    (ByVal hKey As Long, ByVal lpSubKey As String, phkResult As Long) As Long
'Private Declare Function GetComputerName Lib "Kernel32" Alias _
    "GetComputerNameA" (ByVal lpBuffer As String, nSize As Long) As Long
'Private Declare Function WNetGetConnection Lib "mpr.dll" Alias _
    "WNetGetConnectionA" (ByVal lpszLocalName As String, _
    ByVal lpszRemoteName As String, cbRemoteName As Long) As Long

Public Const DEFAULT_USER_PWD As String = "Power1234"
Public Const DEFAULT_SA_PWD As String = "SQLpower5678"


Sub Main()
Dim My_frm_Login As frmLogin
Dim bLogin As Boolean
Dim sServerName As String
Dim sUserName As String
Dim sPassword As String
Dim frmPass As frmPassword

   Set My_frm_Login = New frmLogin
   
   My_frm_Login.Show vbModal
'MsgBox "Finished Login"
   bLogin = My_frm_Login.LoginSucceeded
   Unload My_frm_Login
   Set My_frm_Login = Nothing
    
   If bLogin Then
        
      sServerName = objServer.TrueName
      sUserName = objServer.Login
      sPassword = objServer.Password
      
      If (UCase(sUserName) <> "RWEB_LOGIN2") Then
'MsgBox "Creating RWEB_Login"
         Create_RWEB_Login
'MsgBox "Created RWEB_Login"
        
         objServer.Disconnect
      
         dmoApp.Quit
         
         Set dmoApp = New SQLDMO.Application
         Set objServer = New SQLDMO.SQLServer
         
         sPassword = DEFAULT_USER_PWD  '"power"
Try_RWEB_Login:
'MsgBox "Connecting with RWEB_Login"
         On Error Resume Next
         
         objServer.QuotedIdentifier = False
         objServer.Connect sServerName, "RWEB_Login", sPassword
         If Err.Number <> 0 Then
            'Enter the password for the RWEB_Login user
            Set frmPass = New frmPassword
            frmPass.Show vbModal
            
            If frmPass.DialogResult = True Then
               sPassword = frmPass.UserPassword
            Else
               GoTo end_program
            End If
            Unload frmPass
            ReleaseObject frmPass
            GoTo Try_RWEB_Login
         End If
      End If
      
'MsgBox "Connected using RWEB_Login"
      
      frmMain.Show 'vbModal
      GoTo exit_sub
   Else
      GoTo end_program
   End If

exit_sub:
   Unload frmPass
   ReleaseObject frmPass
   Exit Sub
   
end_program:
   End
   
err_handler:
   Resume end_program
End Sub


Public Sub ClearStatus()
    sStatusText = ""
    UpdateStatus
End Sub


Public Sub UpdateStatus()
    frmMain.txtStatus.Text = sStatusText
    DoEvents
End Sub


Public Sub AddToStatus(ByVal sTxt As String)
    sStatusText = sTxt & vbCrLf & sStatusText
    UpdateStatus
End Sub


Public Sub AddToStatusErr(ByVal lErrNo As Long, ByVal sErrDesc As String, ByVal sErrMod As String)
Dim sErrMsg As String

    sErrMsg = "Error '" & lErrNo & " (" & Hex(lErrNo) & ")': " & sErrDesc & vbCrLf & "Module: " & sErrMod
    sStatusText = sErrMsg & sStatusText
    UpdateStatus
End Sub


Public Sub ErrorMessage(ByVal lErrNo As Long, ByVal sErrDesc As String, ByVal sErrMod As String)
Dim sErrMsg As String

    sErrMsg = "Run-time error '" & lErrNo & " (" & Hex(lErrNo) & ")':" & vbCrLf & vbCrLf & sErrDesc & vbCrLf & vbCrLf & "Module: " & sErrMod
    MsgBox sErrMsg, vbInformation + vbOKOnly

End Sub


Public Function GetItem(ByVal sVal As String, cbo As ComboBox) As Integer

    Dim i As Integer
    sVal = UCase$(sVal)
    For i = 0 To cbo.ListCount - 1
        If sVal = UCase$(cbo.List(i)) Then
            GetItem = i
            Exit Function
        End If
    Next
    GetItem = -1
    
End Function


Public Sub ReleaseObject(obj)
    If Not (obj Is Nothing) Then
        Set obj = Nothing
    End If
End Sub


Public Sub SetTVBackColour(ByVal hwndTV As Long, ByVal clrref As Long)

'Dim hwndTV As Long
Dim style As Long

   'hwndTV = oTV.hWnd
   
  'Change the background
   Call SendMessage(hwndTV, TVM_SETBKCOLOR, 0, ByVal clrref)
   
  'reset the treeview style so the
  'tree lines appear properly
   style = GetWindowLong(hwndTV, GWL_STYLE)
   
  'if the treeview has lines, temporarily
  'remove them so the back repaints to the
  'selected colour, then restore
   If style And TVS_HASLINES Then
      Call SetWindowLong(hwndTV, GWL_STYLE, style Xor TVS_HASLINES)
      Call SetWindowLong(hwndTV, GWL_STYLE, style)
   End If
  
End Sub


Public Function GetTVBackColour(ByVal hwndTV As Long) As Long

Dim clrref As Long
'Dim hwndTV As Long
   
   'hwndTV = oTV.hWnd
   
  'try for the treeview backcolor
   clrref = SendMessage(hwndTV, TVM_GETBKCOLOR, 0, ByVal 0)
   
  'if clrref = -1, then the color is a system color.
  'In theory, system colors need to be Or'd with &HFFFFFF
  'to retrieve the actual RGB value, but not Or'ing
  'seems to work for me. The default system colour for
  'a treeview background is COLOR_WINDOW.
   If clrref = -1 Then
      clrref = GetSysColor(COLOR_WINDOW)  ' Or &HFFFFFF
   End If
   
  'one way or another, pass it back
   GetTVBackColour = clrref
   
End Function


Public Sub Create_RWEB_Login()
Dim objLogin As SQLDMO.Login
Dim objServerRole As SQLDMO.ServerRole
Dim sErrMsg As String
Dim sLoginName As String

    Screen.MousePointer = vbHourglass
    
   sLoginName = "RWEB_Login"
   
    Set objLogin = Nothing
    On Error Resume Next
    Set objLogin = objServer.Logins(sLoginName)
    If Not (objLogin Is Nothing) Then
        
        'MsgBox "The Login 'RWEB_Login' already exists"
        
        Set objServerRole = Nothing
        On Error Resume Next
        Set objServerRole = objServer.ServerRoles("sysadmin")
        If (objServerRole Is Nothing) Then
            MsgBox "System Administrator Role does not exist to add 'RWEB_Login' as a member.", vbExclamation
            GoTo exit_sub
        End If
        
        Err.Clear
        objServerRole.AddMember sLoginName
        If Err.Number <> 0 Then
            'AddToStatusErr Err.Number, Err.Description, "cmdRWeb_Login_Click"
            sErrMsg = "Unable to add login account '" & sLoginName & "' to 'SysAdmin' Server Role." & vbCrLf & vbCrLf & "Run-time error '" & Err.Number & " (" & Hex(Err.Number) & ")':" & vbCrLf & vbCrLf & Err.Description
            MsgBox sErrMsg, vbExclamation
            GoTo exit_sub
        End If
        
        GoTo exit_sub
    
    End If
    
    Set objLogin = New SQLDMO.Login
    objLogin.Name = sLoginName '"RWEB_Login"
    'objLogin.NTLoginAccessType = SQLDMONTAccess_NonNTLogin '99 - Standard SQL Server Login
    objLogin.Type = SQLDMOLogin_Standard
    objLogin.SetPassword "", DEFAULT_USER_PWD   '"power"
    
    Err.Clear
    objServer.Logins.Add objLogin
    If Err.Number <> 0 Then
        'AddToStatusErr Err.Number, Err.Description, "cmdRWeb_Login_Click"
        sErrMsg = "Unable to add login account '" & sLoginName & "'." & vbCrLf & vbCrLf & "Run-time error '" & Err.Number & " (" & Hex(Err.Number) & ")':" & vbCrLf & vbCrLf & Err.Description
        MsgBox sErrMsg, vbExclamation
        GoTo exit_sub
    End If
    
    Set objServerRole = Nothing
    On Error Resume Next
    Set objServerRole = objServer.ServerRoles("sysadmin")
    If (objServerRole Is Nothing) Then
        MsgBox "System Administrator Role does not exist to add '" & sLoginName & "' as a member.", vbExclamation
        GoTo exit_sub
    End If
    
    Err.Clear
    objServerRole.AddMember "RWEB_Login"
    If Err.Number <> 0 Then
        'AddToStatusErr Err.Number, Err.Description, "cmdRWeb_Login_Click"
        sErrMsg = "Unable to add login account '" & sLoginName & "' to 'SysAdmin' Server Role." & vbCrLf & vbCrLf & "Run-time error '" & Err.Number & " (" & Hex(Err.Number) & ")':" & vbCrLf & vbCrLf & Err.Description
        MsgBox sErrMsg, vbExclamation
        GoTo exit_sub
    End If
    
   
exit_sub:
    ReleaseObject objLogin
    ReleaseObject objServerRole
    Screen.MousePointer = vbDefault
    Exit Sub
End Sub



Public Function GetUncFromMappedDrive(sLocalName As String) As String

   Dim sLocalRoot As String
   Dim sRemoteName As String
   Dim cbRemoteName As Long
   
   sRemoteName = Space$(MAX_PATH)
   cbRemoteName = Len(sRemoteName)
   
  'get the drive letter
   sLocalRoot = StripPathToRoot(sLocalName)
   
  'if drive letter is a network share,
  'resolve the share UNC name
   If IsPathNetPath(sLocalRoot) Then
      If WNetGetConnection(sLocalRoot, _
                           sRemoteName, _
                           cbRemoteName) = ERROR_SUCCESS Then
         
        'this assures the retrieved name is in
        'fact a valid UNC path.
         If IsUNCPathValid(sRemoteName) Then
            GetUncFromMappedDrive = TrimNull(sRemoteName)
         End If
         
      End If
   End If
   
End Function


Public Function GetUncFullPathFromMappedDrive(sLocalName As String) As String

   Dim sLocalRoot As String
   Dim sRemoteName As String
   Dim sRemotePath As String
   Dim cbRemoteName As Long
   
   sRemoteName = Space$(MAX_PATH)
   cbRemoteName = Len(sRemoteName)
   
   sLocalRoot = StripPathToRoot(sLocalName)
   
  'modification to the GetUncFromMappedDrive()
  'routine. Save the path info to a variable for
  're-adding below.
   sRemotePath = StripRootFromPath(sLocalName)
   
   If IsPathNetPath(sLocalRoot) Then
      If WNetGetConnection(sLocalRoot, _
                           sRemoteName, _
                           cbRemoteName) = ERROR_SUCCESS Then
         
         sRemoteName = QualifyPath(TrimNull(sRemoteName)) & sRemotePath
         
         If IsUNCPathValid(sRemoteName) Then
            GetUncFullPathFromMappedDrive = sRemoteName
         End If
         
      End If
   End If
End Function


Private Function QualifyPath(spath As String) As String

  'add trailing slash if required
   If Right$(spath, 1) <> "\" Then
      QualifyPath = spath & "\"
   Else
      QualifyPath = spath
   End If
      
End Function


Public Function IsPathNetPath(ByVal spath As String) As Boolean

  'Determines whether a path represents network resource.
   IsPathNetPath = PathIsNetworkPath(spath) = 1

End Function


Public Function IsUNCPathValid(ByVal spath As String) As Boolean

  'Determines if string is a valid UNC
   IsUNCPathValid = PathIsUNC(spath) = 1
   
End Function


Private Function StripPathToRoot(ByVal spath As String) As String

  'Removes all of the path except for
  'the root information (ie drive. Also
  'removes any trailing slash.
   Dim pos As Integer
   
   Call PathStripToRoot(spath)
   
   pos = InStr(spath, Chr$(0))
   If pos Then
      StripPathToRoot = Left$(spath, pos - 2)
   Else
      StripPathToRoot = spath
   End If
      
End Function


Private Function TrimNull(startstr As String) As String

   TrimNull = Left$(startstr, lstrlenW(StrPtr(startstr)))
   
End Function


Private Function StripRootFromPath(ByVal spath As String) As String

  'Parses a path, ignoring the drive
  'letter or UNC server/share path parts
   StripRootFromPath = TrimNull(GetStrFromPtrA(PathSkipRoot(spath)))
   
End Function


Private Function GetStrFromPtrA(ByVal lpszA As Long) As String

  'Given a pointer to a string, return the string
   GetStrFromPtrA = String$(lstrlenA(ByVal lpszA), 0)
   Call lstrcpyA(ByVal GetStrFromPtrA, ByVal lpszA)
   
End Function


Public Function GetUNCNameNT(pathName As String) As String
    Dim hKey As Long
    Dim hKey2 As Long
    Dim exitFlag As Boolean
    Dim i As Double
    Dim ErrCode As Long
    Dim rootKey As String
    Dim key As String
    Dim computerName As String
    Dim lComputerName As Long
    Dim stPath As String
    Dim firstLoop As Boolean
    Dim ret As Boolean

    ' first, verify whether the disk is connected to the network
    If Mid(pathName, 2, 1) = ":" Then
        Dim UNCName As String
        Dim lenUNC As Long
        
        UNCName = String$(520, 0)
        lenUNC = 520
        ErrCode = WNetGetConnection(Left(pathName, 2), UNCName, lenUNC)

        If ErrCode = 0 Then
            UNCName = Trim(Left$(UNCName, InStr(UNCName, vbNullChar) - 1))
            GetUNCNameNT = UNCName & Mid(pathName, 3)
            Exit Function
        End If
    End If
    
    ' else, scan the registry looking for shared resources (NT version)
    computerName = String$(255, 0)
    lComputerName = Len(computerName)
    ErrCode = GetComputerName(computerName, lComputerName)
    If ErrCode <> 1 Then
        GetUNCNameNT = pathName
        Exit Function
    End If
    
    computerName = Trim(Left$(computerName, InStr(computerName, _
        vbNullChar) - 1))
    rootKey = "SYSTEM\CurrentControlSet\Services\LanmanServer\Shares"
    ErrCode = RegOpenKey(HKEY_LOCAL_MACHINE, rootKey, hKey)
    
    If ErrCode <> 0 Then
        GetUNCNameNT = pathName
        Exit Function
    End If
    
    firstLoop = True
    
    Do Until exitFlag
        Dim szValue As String
        Dim szValueName As String
        Dim cchValueName As Long
        Dim dwValueType As Long
        Dim dwValueSize As Long
                
        szValueName = String(1024, 0)
        cchValueName = Len(szValueName)
        szValue = String$(500, 0)
        dwValueSize = Len(szValue)
        
        ' loop on "i" to access all shared DLLs
        ' szValueName will receive the key that identifies an element
        ErrCode = RegEnumValue(hKey, i#, szValueName, cchValueName, 0, _
            dwValueType, szValue, dwValueSize)
        
        If ErrCode <> 0 Then
            If Not firstLoop Then
                exitFlag = True
            Else
                i = -1
                firstLoop = False
            End If
        Else
            stPath = GetPath(szValue)
            If firstLoop Then
                ret = (UCase(stPath) = UCase(pathName))
                stPath = ""
            Else
                ret = (UCase(stPath) = UCase(Left$(pathName, Len(stPath))))
                stPath = Mid$(pathName, Len(stPath))
            End If
            If ret Then
                exitFlag = True
                szValueName = Left$(szValueName, cchValueName)
                GetUNCNameNT = "\\" & computerName & "\" & szValueName & stPath
            End If
        End If
        i = i + 1
    Loop
    
    RegCloseKey hKey
    If GetUNCNameNT = "" Then GetUNCNameNT = pathName
End Function

' support routine

Private Function GetPath(st As String) As String
    Dim pos1 As Long, pos2 As Long, pos3 As Long
    Dim stPath As String

    pos1 = InStr(st, "Path")
    If pos1 > 0 Then
        pos2 = InStr(pos1, st, vbNullChar)
        stPath = Mid$(st, pos1, pos2 - pos1)
        pos3 = InStr(stPath, "=")
        If pos3 > 0 Then
            stPath = Mid$(stPath, pos3 + 1)
            GetPath = stPath
        End If
    End If
End Function




