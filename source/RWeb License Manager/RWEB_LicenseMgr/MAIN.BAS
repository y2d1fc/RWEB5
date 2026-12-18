Attribute VB_Name = "modMain"
Option Explicit

Global bUseCrypKey As Boolean
Global bInAuthorization As Boolean
Global bAuthorizedFull As Boolean
Global bAuthorizedDemo As Boolean
Global bAuthorizedExpress As Boolean


Global cControl As Boolean

Global bLoginOps As Boolean
Global bCheckCrypKey As Boolean
Global bAllDataSources As Boolean
Global bConfigUnits As Boolean
Global b6AM As Boolean
Global bAllowDelete As Boolean
Global bShowPublishedDatabases As Boolean
Global bUsingPlatform As Boolean

Global bSplashVisible As Boolean

'Public cCrypKey As New clsCrypKey
'
'Private Const AUTH_OK = 0
'Private Const AUTH_INIT_FAIL = -1
'Private Const AUTH_NOT_PRESENT = -4
'Private Const AUTH_TIME_RUNOUT = -10
'Private Const AUTH_RUNS_RESTR = -11
'Private Const AUTH_NETMAX_EXCEEDED = -18
'Private Const AUTH_NETWORK_NOT_ALLOWED = -19
'Private Const EXP_AUTH_ERR = 1            'GetAuthorization%() errcodes
'Private Const EXP_GET_SITECODE_ERR = 2    'GetSiteCode%() errcodes
'Private Const EXP_SAVE_SITEKEY_ERR = 3    'SaveSiteKey%() errcodes
'Private Const EXP_REG_ERR = 4             'RegisterTransfer%() errorcodes
'Private Const EXP_TO_ERR = 5              'TransferOut%() errorcodes
'Private Const EXP_TI_ERR = 6              'TransferIn%() errorcodes
'Private Const EXP_DT_ERR = 7              'DirectTransfer%() errorcodes
'Private Const EXP_INIT_ERR = 8            'InitCrypkey%() errorcodes
'Private Const EXP_RTT_ERR = 9             'ReadyToTry%() errorcodes
'Private Const EXP_KL_ERR = 10             'KillLicense%() errorcodes

' Public variables

Global DBVer_Major As Long
Global DBVer_Minor As Long
Global DBVer_Build As Long


Global Sec_Level As Integer         ' controls access to different modules.
Global gUserName As String
Global gUserID As String

Global g_LicenseServer As String

Public Const FILE_ONLY = 1          'parameters for ParsePath function
Public Const PATH_ONLY = 2          '
Public Const DRIVE_ONLY = 3         '
Public Const FILEEXT_ONLY = 4       '

Public Const General_User = 4              ' read-only access
Public Const Admin_User = 1                ' can set passwords but no other access
Public Const WellSite_User = 3             ' read and write, except reference and passwords
Public Const Ops_User = 2                  ' read and write, except passwords
Public Const Programmer = 99

Public bWriteOK As Boolean          ' user can write if Sec_Level <> 1 or 4

Public gblnWellAuthorisation        ' current well authorisation
Public Cur_DataSource As String     ' current data source for reference lookups
Public Cur_UserSet As Long          ' current user set of  formation tops
Public Cur_DisplayUnit As String    ' column in tbl_Unit_Conversions to use for output conversion
Public sProjectID As String         ' Current Project ID
Public WellID As String             ' Current Well ID
Public HoleId As String             ' Current Hole ID
Public sProjectName As String       ' Current Project Name
Public sWellName As String          ' Current Well name & sWellType
Public sWellType As String          ' Current Hole type
Public bWellOpen As Boolean         ' There is a current well
Public EditWell_Result As Integer   ' replaces frmEditWell.RetVal
Public bDeleteWell As Boolean       ' The well selected is to be deleted.
Public ParentHoles() As Variant     ' Array to make Parent hole data visible in a sidetrack well
Public frmCurLitho As Form          ' The currently open lithology form - cuttings, SWC, R-SWC, P_SWC
'Public sdbpathname As String       ' well.mdb pathname
'Global cnRweb As ADODB.Connection   ' R-Web database connection object
Global sDataSource As String        ' file path to client well.mdb on sql.PDSI server
Global sConflictPath As String      ' synchronization conflict log path
Global sDBPath As String            ' Sets path to the Reports Directory ( & well.mdb, previously)
'Global sDBFile As String            ' MDB File Name
'Public sDBAutoText As String        ' Autotext dbase pathname
Public sCurrPath As String          ' Our path
'Public dbAutoText As DAO.Database   ' Autotext database
Public bPEOpen As Boolean           ' Crystal Reports print engine open
Public sVersionNumber As String     ' Version Number of current Program.
Public lCurrentLoggingSuite As String ' Logging Suite Sequence Number.
Public lCurrentCore As Long         ' Currently Selected Core
Global bEditMorning As Boolean      ' Variable used in the morning report generation.
Global bExistingDate As Boolean     ' Is there an existing date for the Morning report
Global bExistingReportNo As Double  ' Report_Number.
Global bNewReportNumber As Double   '
Global bDefaultSurvey As Double     ' Default Survey_Header_File to use for calculating TVD's
Global MaxRow As Long               ' Used by TrueDBGrid for unbound extended mode
Global MaxCol As Integer            ' Used by TrueDBGrid for unbound extended mode
Global CuttingsHeader_bEdit As Boolean   'Form initialisation parameter for calling
Global CuttingsHeader_bShows             'from main menu, or morning reports
'--------------------------------------------------------------------------------------------
'Public Const abs_Start = 0         ' Absolute Position of first record in DAO recordsets
Public Const abs_Start = 1          ' Absolute Position of first record in ADO recordsets
                                    ' This constant is used by TrueDBGrid to reference recordsets
                                    ' in unbound extended mode.
'Note for ADO Conversion:  need to change data type for DAO recordset parameter in function
' Get_AfterDelete_BM(Rs As DAO.Recordset) ==> Get_AfterDelete_BM(Rs As ADO.Recordset)
'---------------------------------------------------------------------------------------------
Public Const sDEMO = True      ' If distributing as a demo only allow Example Wells
Public Const DEBUGGING = False  'Testing ?
Public Const DOLOAD = True     ' PreLoading forms?
Public Const DOUNLOAD = True   ' UnLoading forms?
Public Const DOBEEP = True      ' Beeping on field fulls?
Public Const EMPTYGRIDPROMPT = True
                                ' Prompt to add record for empty grids?
Public Const WELLLIMIT = 1500      ' Database is limited to a predetermined number of wells.
Public Const TIMEBOMB = False    ' Program timebombed?
Public Const StartDate = "01/08/1998"
Public Const DAYLIMIT = 30      ' How many days?
Public Const sTBFileName = "geois.tmb"
Public Const SPLASHPREDELAY = 200
Public Const SPLASHDELAY = 1000 ' in milliseconds
Public Const DISPLAYNOT100MSG = False
                                ' Confirm not 100%?
Public Const sDEFAULTSTATUS = "Ready"   ' Default status line
Public Const ok = 0
Public Const NOTOK = 1
Public Const NEW_WELL = 3
Public Const Cancel = -1
Public Const NOTCHECKED = 0     ' Checkbox constants
Public Const CHECKED = 1
Public Const GRAYED = 2

'Geological Report Style
Public Const GENERICREPORT = False
'Public Const sDBFileName = "well.mdb"
'Public Const sDBAutoTextFileName = "autotext.mdb"
Public Const sAppName = "Petroleum Exploration Reporting Tool"
Public Const sAppShortName = "R-WEB SQL"
Public Const sShortName = "R-WEB"    ' "P.E.R.T."
Public Const sEmptyMemo = ""        ' Put in every empty memo field
                                        ' to get around that stoopid bug
' Preview Window constants

Global Const WS_MINIMIZE = &H20000000
Global Const WS_VISIBLE = &H10000000
Global Const WS_DISABLED = &H8000000
Global Const WS_CLIPSIBLINGS = &H4000000
Global Const WS_CLIPCHILDREN = &H2000000
Global Const WS_MAXIMIZE = &H1000000
Global Const WS_CAPTION = &HC00000
Global Const WS_BORDER = &H800000
Global Const WS_DLGFRAME = &H400000
Global Const WS_VSCROLL = &H200000
Global Const WS_HSCROLL = &H100000
Global Const WS_SYSMENU = &H80000
Global Const WS_THICKFRAME = &H40000
Global Const WS_MINIMIZEBOX = &H20000
Global Const WS_MAXIMIZEBOX = &H10000
Global Const CW_USEDEFAULT = &H8000
Global Const EDIT_BACKCOLOUR = &H80000005
Global Const NOEDIT_BACKCOLOUR = &H8000000F
Global Const sDATETIMEFORMAT = "dd-Mmm-yyyy hh:mm AM/PM"
Global Const sDATEFORMAT = "dd-Mmm-yyyy"

Global sdbpathname As String        'DeleteMe

Public Const SRCCOPY = &HCC0020

Public Declare Function BitBlt Lib "GDI32" (ByVal hDestDC As Long, ByVal X As Long, ByVal Y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal hSrcDC As Long, ByVal XSrc As Long, ByVal YSrc As Long, ByVal dwRop As Long) As Long

Declare Sub CopyMemory Lib "Kernel32" Alias "RtlMoveMemory" (hpvDest As Any, hpvSource As Any, ByVal cbCopy As Long)

Declare Function CallWindowProc Lib "USER32" Alias "CallWindowProcA" (ByVal lpPrevWndFunc As Long, ByVal hwnd As Long, ByVal Msg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Declare Function SetWindowLong Lib "USER32" Alias "SetWindowLongA" (ByVal hwnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long

Private Const GWL_EXSTYLE = (-20)
Private Const WS_EX_LAYERED = &H80000
Private Const WS_EX_TRANSPARENT = &H20&
Private Const LWA_ALPHA = &H2&

Private Declare Function FindWindow Lib "USER32" Alias "FindWindowA" (ByVal lpClassName As String, ByVal lpWindowName As String) As Long
Private Declare Function GetWindowLong Lib "USER32" Alias "GetWindowLongA" (ByVal hwnd As Long, ByVal nIndex As Long) As Long
'Private Declare Function SetWindowLong Lib "user32" Alias "SetWindowLongA" (ByVal hWnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
Private Declare Function SetLayeredWindowAttributes Lib "USER32" (ByVal hwnd As Long, ByVal crey As Byte, ByVal bAlpha As Byte, ByVal dwFlags As Long) As Long
Private Declare Sub Sleep Lib "Kernel32" (ByVal dwMilliseconds As Long)

Private Const HWND_TOPMOST = -1
Private Const HWND_NOTOPMOST = -2
Private Const HWND_TOP = 0

Public Const SWP_NOMOVE = &H2
Public Const SWP_NOSIZE = &H1
Private Declare Function SetWindowPos Lib "USER32" (ByVal hwnd As Long, ByVal hWndInsertAfter As Long, ByVal X As Long, ByVal Y As Long, ByVal cx As Long, ByVal cy As Long, ByVal wFlags As Long) As Long

'Create a new project and add this code to Form1
Const FORMAT_MESSAGE_ALLOCATE_BUFFER = &H100
Const FORMAT_MESSAGE_FROM_SYSTEM = &H1000
Const LANG_NEUTRAL = &H0
Const SUBLANG_DEFAULT = &H1
Const ERROR_BAD_USERNAME = 2202&
Private Declare Function GetLastError Lib "Kernel32" () As Long
Private Declare Sub SetLastError Lib "Kernel32" (ByVal dwErrCode As Long)
Private Declare Function FormatMessage Lib "Kernel32" Alias "FormatMessageA" (ByVal dwFlags As Long, lpSource As Any, ByVal dwMessageId As Long, ByVal dwLanguageId As Long, ByVal lpBuffer As String, ByVal nSize As Long, Arguments As Long) As Long
 
'Declare the HTML HELP API Function
Declare Function HtmlHelp Lib "hhctrl.ocx" Alias "HtmlHelpA" _
   (ByVal hwndCaller As Long, _
   ByVal pszFile As String, _
   ByVal uCommand As Long, _
   dwData As Any) As Long
   
Declare Function HTMLHelpCallSearch Lib "hhctrl.ocx" Alias "HtmlHelpA" _
   (ByVal hwnd As Long, _
   ByVal lpHelpFile As String, _
   ByVal wCommand As Long, _
   ByRef dwData As tagHH_FTS_QUERY) As Long
   
Public Const HH_DISPLAY_TOPIC = &H0
Public Const HH_DISPLAY_TOC = &H1
Public Const HH_DISPLAY_INDEX = &H2
Public Const HH_DISPLAY_SEARCH = &H3
Public Const HH_HELP_CONTEXT = &HF

' UDT for accessing the Search tab
Public Type tagHH_FTS_QUERY
  cbStruct          As Long
  fUniCodeStrings   As Long
  pszSearchQuery    As String
  iProximity        As Long
  fStemmedSearch    As Long
  fTitleOnly        As Long
  fExecute          As Long
  pszWindow         As String
End Type


Public Const GWL_WNDPROC = -4
'Global lpPrevWndProc As Long
Global gHW As Long

Global Const WM_DESTROY = &H2
Global Const WM_SIZE = &H5
Global Const WM_SIZING = &H214

'wParam for WM_SIZING message
Global Const WMSZ_LEFT = 1
Global Const WMSZ_RIGHT = 2
Global Const WMSZ_TOP = 3
Global Const WMSZ_TOPLEFT = 4
Global Const WMSZ_TOPRIGHT = 5
Global Const WMSZ_BOTTOM = 6
Global Const WMSZ_BOTTOMLEFT = 7
Global Const WMSZ_BOTTOMRIGHT = 8

Type RECT
   Left As Long
   Top As Long
   Right As Long
   Bottom As Long
End Type


Declare Function ShellExecute Lib "shell32" _
    Alias "ShellExecuteA" _
   (ByVal hwnd As Long, _
    ByVal lpOperation As String, _
    ByVal lpFile As String, _
    ByVal lpParameters As String, _
    ByVal lpDirectory As String, _
    ByVal nShowCmd As Long) As Long
    
Global Const SW_SHOWNORMAL As Long = 1
Global Const SW_SHOWMAXIMIZED As Long = 3
Global Const SW_SHOWDEFAULT As Long = 10
Global Const SE_ERR_NOASSOC As Long = 31
Global Const SE_ERR_MAX As Long = 32

Declare Function GetActiveWindow Lib "USER32" () As Integer
Declare Function IsWindow Lib "USER32" (ByVal hwnd As Integer) As Integer
Declare Function GetDesktopWindow Lib "USER32" () As Long


Declare Function GetTempPath Lib "Kernel32" Alias "GetTempPathA" (ByVal nBufferLength As Long, ByVal lpBuffer As String) As Long
Declare Function GetTempFileName Lib "Kernel32" Alias "GetTempFileNameA" (ByVal lpszPath As String, ByVal lpPrefixString As String, ByVal wUnique As Long, ByVal lpTempFileName As String) As Long

Public Const BLOCK_SIZE = 16384


Public objFSO As Scripting.FileSystemObject
Public objTextStream As Scripting.TextStream


Private lNavErrNo As Long
Private sNavErrSrc As String
Private sNavErrDesc As String
Private sNavErrHelpFile As String
Private lNavErrCtx As Long

Public sNavText As String

Public bReplSubscription As Boolean


Private Declare Function FindFirstFile Lib "Kernel32" Alias "FindFirstFileA" _
    (ByVal lpFileName As String, lpFindFileData As WIN32_FIND_DATA) As Long
Private Declare Function FindNextFile Lib "Kernel32" Alias "FindNextFileA" _
    (ByVal hFindFile As Long, lpFindFileData As WIN32_FIND_DATA) As Long
Private Declare Function FindClose Lib "Kernel32" (ByVal hFindFile As Long) As _
    Long
Private Declare Function FileTimeToLocalFileTime Lib "Kernel32" (lpFILETIME As _
    FILETIME, lpLocalFileTime As FILETIME) As Long
Private Declare Function FileTimeToSystemTime Lib "Kernel32" (lpFILETIME As _
    FILETIME, lpSystemTime As SYSTEMTIME) As Long

Const MAX_PATH = 260

Private Type FILETIME
    dwLowDateTime As Long
    dwHighDateTime As Long
End Type
Private Type WIN32_FIND_DATA
    dwFileAttributes As Long
    ftCreationTime As FILETIME
    ftLastAccessTime As FILETIME
    ftLastWriteTime As FILETIME
    nFileSizeHigh As Long
    nFileSizeLow As Long
    dwReserved0 As Long
    dwReserved1 As Long
    cFileName As String * MAX_PATH
    cAlternate As String * 14
End Type

Private Type SYSTEMTIME
    wYear As Integer
    wMonth As Integer
    wDayOfWeek As Integer
    wDay As Integer
    wHour As Integer
    wMinute As Integer
    wSecond As Integer
    wMilliseconds As Integer
End Type

Const FILE_ATTRIBUTE_COMPRESSED = &H800
Const FILE_ATTRIBUTE_TEMPORARY = &H100

Private Type SHFILEINFO
    hIcon As Long
    iIcon As Long
    dwAttributes As Long
    szDisplayName As String * MAX_PATH
    szTypeName As String * 80
End Type

Private Declare Function SHGetFileInfo Lib "shell32" Alias "SHGetFileInfoA" _
    (ByVal pszPath As Any, ByVal dwFileAttributes As Long, psfi As SHFILEINFO, _
    ByVal cbFileInfo As Long, ByVal uFlags As Long) As Long
    
Const VER_PLATFORM_WIN32s = 0               'Win32s on Windows 3.1
Const VER_PLATFORM_WIN32_WINDOWS = 1        'Win32 on Windows 95
Const VER_PLATFORM_WIN32_NT = 2             'Win32 on Windows NT

Type OSVERSIONINFO
    dwOSVersionInfoSize As Long
    dwMajorVersion As Long
    dwMinorVersion As Long
    dwBuildNumber As Long
    dwPlatformId As Long
    szCSDVersion As String * 128
End Type
Private Declare Function GetVersionEx Lib "Kernel32" Alias "GetVersionExA" _
    (lpVersionInformation As OSVERSIONINFO) As Long

' Declare for Registry functions
Const HKEY_CLASSES_ROOT = &H80000000
Const HKEY_CURRENT_USER = &H80000001
Const HKEY_LOCAL_MACHINE = &H80000002
Const HKEY_USERS = &H80000003
Const HKEY_PERFORMANCE_DATA = &H80000004
Const HKEY_CURRENT_CONFIG = &H80000005
Const HKEY_DYN_DATA = &H80000006

Private Declare Function RegCloseKey Lib "advapi32.dll" (ByVal hKey As Long) As Long
Private Declare Function RegOpenKeyEx Lib "advapi32.dll" Alias "RegOpenKeyExA" _
    (ByVal hKey As Long, ByVal lpSubKey As String, ByVal ulOptions As Long, ByVal samDesired As Long, phkResult As Long) As Long
Private Declare Function RegQueryValue Lib "advapi32.dll" Alias "RegQueryValueA" (ByVal hKey As Long, ByVal lpSubKey As String, _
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
Private Declare Function GetComputerName Lib "Kernel32" Alias _
    "GetComputerNameA" (ByVal lpBuffer As String, nSize As Long) As Long
Private Declare Function WNetGetConnection Lib "mpr.dll" Alias _
    "WNetGetConnectionA" (ByVal lpszLocalName As String, _
    ByVal lpszRemoteName As String, cbRemoteName As Long) As Long

'What to do with the different GridFields fields in terms of converting them.
Public Const C_PROPERTY_NONE = 0
Public Const C_PROPERTY_UOM = 1 'Convert UOM
Public Const C_PROPERTY_SQL = 2  'Build valuelist from SQL
Public Const C_PROPERTY_BOOL_LIST = 4 'Build boolean list (false(0) and true(-1) display values)
Public Const C_PROPERTY_MERGE = 8 'Merge data in theis column if same text
Public Const C_PROPERTY_LONGTEXT = 16 'Allow editing of comments (long text boxes)
Public Const C_PROPERTY_DATE = 32 'Use date picker control on column
Public Const C_PROPERTY_DROPDOWN = 64 'Build a True DB DropDown List using SQL Filtering on 'Parent Field Value'
Public Const C_PROPERTY_LESSONLOOKUP = 128 'GridField that opens Lessons learnt
Public Const C_PROPERTY_DOCLOOKUP = 256 'GridField that opens document linking
Public Const C_PROPERTY_TOOLFAILLOOKUP = 512


'Declare Function DllRegisterServer Lib "ComCtl32.OCX" () As Long
'Declare Function DllUnregisterServer Lib "ComCtl32.OCX" () As Long
'Private Declare Function LoadLibraryEx Lib "Kernel32" Alias "LoadLibraryExA" _
'   (ByVal lpLibFileName As String, _
'   ByVal hFile As Long, _
'   ByVal dwFlags As Long) As Integer
Public Declare Function LoadLibrary Lib "Kernel32" Alias "LoadLibraryA" (ByVal lpLibFileName As String) As Long
Public Declare Function FreeLibrary Lib "Kernel32" (ByVal hLibModule As Long) As Long


Declare Function OpenIcon Lib "USER32" (ByVal hwnd As Long) As Long
'Declare Function FindWindow Lib "USER32" Alias "FindWindowA" (ByVal lpClassName As String, ByVal lpWindowName As String) As Long
Declare Function GetWindow Lib "USER32" (ByVal hwnd As Long, ByVal wCmd As Long) As Long
Declare Function SetForegroundWindow Lib "USER32" (ByVal hwnd As Long) As Long

Public Const GW_HWNDPREV = 3

Private Const S_OK = &H0                ' Success
Private Const S_FALSE = &H1             ' The Folder is valid, but does not exist
Private Const E_INVALIDARG = &H80070057 ' Invalid CSIDL Value

Private Const CSIDL_LOCAL_APPDATA = &H1C&
Private Const CSIDL_FLAG_CREATE = &H8000&

Private Const SHGFP_TYPE_CURRENT = 0
Private Const SHGFP_TYPE_DEFAULT = 1
'Private Const MAX_PATH = 260

Enum Folders
 Desktop = &H0
 Internet = &H1
 Programs = &H2
 ControlsFolder = &H3
 Printers = &H4
 Personal = &H5
 Favorites = &H6
 Startup = &H7
 Recent = &H8
 SendTo = &H9
 RecycleBin = &HA
 StartMenu = &HB
 DesktopDirectory = &H10
 Drives = &H11
 Network = &H12
 Nethood = &H13
 Fonts = &H14
 Templates = &H15
 Common_StartMenu = &H16
 Common_Programs = &H17
 Common_StartUp = &H18
 Common_DesktopDirectory = &H19
 ApplicationData = &H1A
 PrintHood = &H1B
 AltStartUp = &H1D
 Common_AltStartUp = &H1E
 Common_Favorites = &H1F
 InternetCache = &H20
 Cookies = &H21
 History = &H22
End Enum

'Enum for the Flags of the BrowseForFolder API function
Enum BrowseForFolderFlags
    ReturnOnlyFileSystemFolders = &H1
    DontGoBelowDomain = &H2
    IncludeStatusText = &H4
    ReturnFileSystemAncestors = &H8
    IncludeTextBox = &H10
    Validate = &H20
    NewDialogStyle = &H40
    BrowseIncludeURLs = &H80
    UAHint = &H100
    NoNewFolderButton = &H200
    BrowseForComputer = &H1000
    BrowseForPrinter = &H2000
    BrowseIncludeFiles = &H4000
    Shareable = &H8000
End Enum

 
'BrowseInfo is a type used with the SHBrowseForFolder API call
Private Type BrowseInfo
     hwndOwner As Long
     pidlroot As Long
     pszDisplayName As Long
     lpszTitle As Long
     ulFlags As Long
     lpfnCallback As Long
     lParam As Long
     iImage As Long
End Type

Private Declare Function SHGetFolderPath Lib "shfolder" _
    Alias "SHGetFolderPathA" _
    (ByVal hwndOwner As Long, ByVal nFolder As Long, _
    ByVal hToken As Long, ByVal dwFlags As Long, _
    ByVal pszPath As String) As Long

Private Declare Function lstrcat Lib "Kernel32" Alias "lstrcatA" (ByVal lpString1 As String, ByVal lpString2 As String) As Long
Private Declare Function SHBrowseForFolder Lib "shell32" (lpbi As BrowseInfo) As Long
Private Declare Function SHGetPathFromIDList Lib "shell32" (ByVal pidList As Long, ByVal lpBuffer As String) As Long
Private Declare Function SHGetFolderLocation Lib "shell32" (hwnd As Long, nFolder As Long, hToken As Long, dwReserved As Long, ppidl As Long) As Long

'Public Declare Function OpenPrinter Lib "winspool.drv" _
'    Alias "OpenPrinterA" (ByVal pPrinterName As String, _
'    phPrinter As Long, ByVal pDefault As Long) As Long
'
'Public Declare Function ClosePrinter Lib "winspool.drv" _
'    (ByVal hPrinter As Long) As Long
'
'Public Declare Function DocumentProperties Lib "winspool.drv" _
'    Alias "DocumentPropertiesA" (ByVal hwnd As Long, _
'    ByVal hPrinter As Long, ByVal pDeviceName As String, _
'    pDevModeOutput As Any, pDevModeInput As Any, ByVal fMode As Long) _
'    As Long
'
'Public Declare Function ResetDC Lib "gdi32" Alias "ResetDCA" _
'    (ByVal hdc As Long, lpInitData As Any) As Long
'
''Public Declare Sub CopyMemory Lib "KERNEL32" Alias "RtlMoveMemory" _
'    (hpvDest As Any, hpvSource As Any, ByVal cbCopy As Long)
'
'Public Declare Function lstrcpy Lib "KERNEL32" Alias "lstrcpyA" _
'    (ByVal lpString1 As String, ByRef lpString2 As Long) As Long
'
'' Optional functions not used in this sample, but may be useful.
'Public Declare Function GetForm Lib "winspool.drv" Alias "GetFormA" _
'    (ByVal hPrinter As Long, ByVal pFormName As String, _
'    ByVal Level As Long, pForm As Byte, ByVal cbBuf As Long, _
'    pcbNeeded As Long) As Long
'
'Public Declare Function SetForm Lib "winspool.drv" Alias "SetFormA" _
'    (ByVal hPrinter As Long, ByVal pFormName As String, _
'    ByVal Level As Long, pForm As Byte) As Long
'
'Public Const PRINTER_ALL_ACCESS = (STANDARD_RIGHTS_REQUIRED Or _
'  PRINTER_ACCESS_ADMINISTER Or PRINTER_ACCESS_USE)
''Private Declare Function ResetDC Lib "gdi32" Alias "ResetDCA" _
'          (ByVal hdc As Long, lpInitData As Any) As Long
'Public Declare Function CreateDC Lib "gdi32" Alias "CreateDCA" _
'   (ByVal lpDriverName As String, ByVal lpDeviceName As String, _
'   ByVal lpOutput As Long, ByVal lpInitData As Long) As Long
'Public Declare Function DeleteDC Lib "gdi32" (ByVal hdc As Long) _
'   As Long
    
    
Public Function FileExist(pathName As String) As Boolean
Dim fn As Integer
    
    On Error Resume Next
    fn = FreeFile
    Err.Number = 0
    Open pathName For Input As fn
    If Err.Number = 53 Then
        FileExist = False
        Err.Number = 0
    Else
        FileExist = True
        Err.Number = 0
    End If
    Close fn
    On Error GoTo 0
    
End Function


Public Sub Goodbye()
Dim lCnt As Long
Dim bFormLoaded As Boolean
    
   EndCrypKey
   
   If Not (objTextStream Is Nothing) Then
      On Error Resume Next
      objTextStream.Close
   End If
   
   ReleaseObject objTextStream
   ReleaseObject objFSO
   
   On Error Resume Next
   
   bFormLoaded = False
   
   For lCnt = Forms.Count - 1 To 0 Step -1
      'If Forms(lCnt).Name = sFormName Then
      '   bFormLoaded = True
      '   Exit For
      'End If
   Unload Forms(lCnt).Name
   ReleaseObject Forms(lCnt)
   Next lCnt
   
   ReleaseObject objLicense
   ReleaseObject objLicenseManager
   
   End
End Sub



'//ARS-Modified for activeX
Public Sub Main()
   
Dim sMsg As String
Dim i As Integer
Dim bBomb As Boolean
Dim dExpire As Date
Dim sLogPath As String
Dim lLogMode As Long
Dim strConn As String
Dim ModuleName As String
Dim sSQL As String
Dim TempSetting As Variant
Dim sCommand As String
Dim hInst As Long

    On Error GoTo err_handler
    ModuleName = "Main"
   
    'Prevent multiple instances running
    If App.PrevInstance Then
        ActivatePrevInstance sAppShortName 'Name
        End
    End If
      
   Screen.MousePointer = vbArrowHourglass
    
    sLogPath = App.Path & "\Error.log"
    lLogMode = vbLogToFile 'Or vbLogOverwrite
    
    Set objFSO = New Scripting.FileSystemObject
    Set objTextStream = objFSO.OpenTextFile(sLogPath, ForAppending, True)
    
'   App.Title = sAppShortName    ' "R-Web SQL"
   sCurrPath = App.Path & "\"
        

    bUseCrypKey = True
    bAuthorizedFull = False
    bAuthorizedDemo = False
    bInAuthorization = False
    bAuthorizedExpress = False
    
    'LogMode=0 - Source
    'LogMode=1 - EXE
'    If App.LogMode = 0 Then
'       If bCheckCrypKey Then
'         If MsgBox("Use CrypKey Authorization?", vbQuestion + vbYesNo) = vbNo Then
'             bUseCrypKey = False
'             bAuthorizedFull = True
'         End If
'       Else
'         bUseCrypKey = False
'         bAuthorizedFull = True
'       End If
'    End If
    
    bUseCrypKey = True
    If bUseCrypKey Then
        
        
        If Not FileExist(App.Path & "\" + sAppExeName) Then
           'Try creating a dummy RWEB.exe
           Dim fn As Integer
        
           On Error Resume Next
           fn = FreeFile
           Err.Number = 0
           Open App.Path & "\" + sAppExeName For Output As fn
           'If Err.Number = 53 Then
           '    'FileExist = False
           '    Err.Number = 0
           'Else
           '    'FileExist = True
           '    Err.Number = 0
           'End If
           Close fn
           On Error GoTo err_handler
           
        End If
        
        '//ARS
        'this is a flag for Authorize.bas that make LicenseManager object
        'acts as a LicenseManager for LicenseServer
'            g_IsRWebLicenseServer = True
        '//-end of ARS
        
        'if failed to initialize rweblicensemanager
        If Not InitializeCrypKey Then
           EndCrypKey
           End
        End If
      
      
        Set objLicense = objLicenseManager.GetLicense
        
        If Not RWebAuthorized Then
            If objLicenseManager.AuthorizationCancelled Then GoTo exit_sub
                
            If Not RWebAuthorized Then
                EndCrypKey
                End
            End If
        End If
        
        Set objLicense = objLicenseManager.GetLicense
        
        If objLicense.LevelType = levFull Then
            bAuthorizedFull = True
        ElseIf objLicense.LevelType = levExpress Then
            bAuthorizedExpress = True
        Else
            bAuthorizedDemo = True
            MsgBox "This copy of R-WEB is licensed for Evaluation usage only.", vbInformation
        End If
    End If
    
   Screen.MousePointer = vbHourglass

   Load frmLicenseMan
   frmLicenseMan.Show

'           sMsg = "There is no connection established for the R-WEB database." & vbCr & vbCr _
'             & "The following form will prompt for connection details " & vbCr _
'             & "and to locate the directory where the Crystal Report files are installed."
'         sMsg = "There is no connection established for the R-WEB database." & vbCr & vbCr _
'           & "The following form will prompt for connection details " & vbCr _
'           & "and to locate the directory where the Crystal Report files are installed."
'          sMsg = "There is a problem connecting to the R-WEB database." & vbCr & vbCr _
'            & "The following form will prompt for connection details " & vbCr _
'            & "and to locate the directory where the Crystal Report files are installed."
'        sMsg = "The R-WEB database version you have connected to is not compatible with this version of the R-WEB software." & vbCr & vbCr _
'          & vbTab & "Database Version: " & vbTab & Format(DBVer_Major) & "." & Format(DBVer_Minor) & vbCr _
'          & vbTab & "R-WEB Version: " & vbTab & Format(App.Major) & "." & Format(App.Minor) & "." & Format(App.Revision) & vbCr & vbCr _
'          & "Do you want to set up a new connection?"
''   sSQL = "SELECT sec_User, sec_Level, sec_UserName, sec_Password " _
'        & " FROM tblSecurity_User " _
'        & " WHERE sec_Username = " & sqlchar("Operations") _
'        & " AND sec_Password = " & sqlchar("ops")
'    sSQL = "SELECT UserSetID FROM LU_UserSet " _
'        & " Where DataSourceID = " & SqlGUID(Cur_DataSource)
'            sMsg = "The trial period for this program has expired." & vbCr & _
'                "Please contact Peter Boothby & Associates Pty Ltd" & vbCr & _
'                "for an updated version." & vbCr & _
'                "Phone   +61 8 9386 4712" & vbCr & _
'                "Fax     +61 8 9386 4328" & vbCr & _
'                "email   pboothby@ozemail.com.au"
'            sMsg = "This Program is Time Limited" & vbCr & _
'                "and will expire on " & dExpire & vbCr & _
'                "You Have " & DateDiff("d", Date, dExpire) & " Day(s) Left.  Enjoy."
exit_sub:
   
   EndCrypKey
   Screen.MousePointer = vbDefault
   
   Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, ModuleName, 1
    Resume Next
    End
  
End Sub


Public Sub LogError(ErrNo As Long, ErrDesc As String, ModuleName As String, Optional ErrSeverity As Integer)
Dim Msg As String
  
   If Not IsMissing(ErrSeverity) Then
      Select Case ErrSeverity
         Case 1
            Msg = "Please contact Petroleum Data Systems International Pty Ltd." & vbCrLf & "A fatal error has occurred.  This application will close." _
               & vbCr & vbCr & "Error " & ErrNo & " from " & ModuleName & ": " & ErrDesc
            MsgBox Msg, vbCritical + vbOKOnly, "Unexpected Error"
         Case Else
            Msg = "Please contact Petroleum Data Systems International Pty Ltd." & vbCrLf & "Error " & ErrNo & " from " & ModuleName & ": " & ErrDesc
            MsgBox Msg, vbOKOnly, "Unexpected Error"
      End Select
   Else
      Msg = "Please contact Petroleum Data Systems International Pty Ltd." & vbCrLf & "Error " & ErrNo & " from " & ModuleName & ": " & ErrDesc
      MsgBox Msg, vbOKOnly, "Unexpected Error"
   End If
      
   If Not (objTextStream Is Nothing) Then
      Msg = Format$(Now(), "dd-Mmm-yyyy Hh:nn:ss") & " Error: " & ErrNo & " from " & ModuleName & ": " & ErrDesc
      objTextStream.WriteLine Msg
   End If
    
   Screen.MousePointer = vbDefault

End Sub


Public Sub SelectText(TextBox As Object)
    
   On Error Resume Next

   If Len(TextBox.Text) > 0 Then
      TextBox.SelStart = 0
      TextBox.SelLength = Len(TextBox.Text)
   End If

End Sub


'Public Sub RWEB_Open()
'    If cnRweb.State <> adStateOpen Then
'        cnRweb.Open
'    End If
'End Sub
'
'
'Public Sub RWEB_Close()
'    If cnRweb.State <> adStateClosed Then
'        cnRweb.Close
'    End If
'End Sub


Public Sub ReleaseObject(obj)
    If Not (obj Is Nothing) Then
        Set obj = Nothing
    End If
End Sub



Sub ActivatePrevInstance(ByVal sWindowName As String)
Dim OldTitle As String
Dim PrevHndl As Long
Dim Result As Long

    'Save the title of the application.
    OldTitle = sWindowName 'App.Title
    
    'Rename the title of this application so FindWindow
    'will not find this application instance.
    App.Title = "unwanted instance"

    'PrevHndl = FindWindow("ThunderRTMain", OldTitle)       'VB4 class name
    'PrevHndl = FindWindow("ThunderRT5Main", OldTitle)      'VB5 class name
    PrevHndl = FindWindow("ThunderRT6Main", OldTitle)       'VB6 class name

    'Check if found
    If PrevHndl = 0 Then
        Exit Sub    'No previous instance found.
    End If

    PrevHndl = GetWindow(PrevHndl, GW_HWNDPREV) 'Get handle to previous window.
    Result = OpenIcon(PrevHndl)                 'Restore minimzed program.
    Result = SetForegroundWindow(PrevHndl)      'Activate the application.

    End     'End the application.

End Sub



Public Function BrowseForFolder(hwndOwner As Long, Optional Title As String = "", Optional Flags As BrowseForFolderFlags, Optional StartUpSpecialFolder As Folders) As String

    'Variables for use:
     Dim iNull As Integer
     Dim IDList As Long
     Dim Result As Long
     Dim Path As String
     Dim bi As BrowseInfo
     Dim Ret As String
     If Flags = 0 Then Flags = ReturnOnlyFileSystemFolders 'BIF_RETURNONLYFSDIRS
     
    'Type Settings
     With bi
        Ret = CheckFolderID(StartUpSpecialFolder) 'Check if the special folder exists
        If Ret <> "" Then .pidlroot = StartUpSpecialFolder 'If there is any valid ID use it
        .hwndOwner = hwndOwner 'Set Owner Window
        .ulFlags = Flags 'Set flags (if any)
        .lpszTitle = lstrcat(Title, Chr(0)) 'Append title string to a long value
        '.lpszTitle = String(300, 0)
        '.lpszTitle = Title + Chr$(0)
     End With

    'Execute the BrowseForFolder shell API and display the dialog
     IDList = SHBrowseForFolder(bi) 'Return ID List (selected path in a long value)
     
    'Get the info out of the dialog
     If IDList Then
        Path = String$(300, 0)
        Result = SHGetPathFromIDList(IDList, Path) 'Convert ID list to a string
        iNull = InStr(Path, vbNullChar) 'Get the position of the null character
        If iNull Then Path = Left$(Path, iNull - 1) 'Remove the null character
     End If

    'If Cancel button was clicked, error occured or Non File System Folder was selected then Path = ""
     BrowseForFolder = Path
End Function


'Check special folder locations through API, returns their path if they exist
Function CheckFolderID(Folder As Folders) As String
Dim sPath As String
Dim Retval As Long

' Fill our string buffer
sPath = String(MAX_PATH, 0)

Retval = SHGetFolderPath(0, Folder Or CSIDL_FLAG_CREATE, 0, SHGFP_TYPE_CURRENT, sPath)

Select Case Retval
    Case S_OK
        ' We retrieved the folder successfully
        
        ' All C strings are null terminated
        ' So we need to return the string upto the first null character
        sPath = Left(sPath, InStr(1, sPath, Chr(0)) - 1)
        CheckFolderID = sPath
    Case S_FALSE
        ' The CSIDL in nFolder is valid, but the folder does not exist.
        ' Use CSIDL_FLAG_CREATE to have it created automatically
        CheckFolderID = ""
    Case E_INVALIDARG
        ' nFolder is invalid
        CheckFolderID = ""
End Select
End Function


