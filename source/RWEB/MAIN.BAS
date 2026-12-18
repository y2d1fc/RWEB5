Attribute VB_Name = "modMain"
Option Explicit

'Fix case changing by IDE
#If False Then
   Dim value
   Dim shell32
   Dim ID
   Dim USER32
   Dim SQLDMO
   Dim f
#End If

'20151014 - Erwin
'Add Checkbox at grid

'20151014 - Erwin
'Add if condition

'20151019 - Erwin
'Add button at grid

'20151008 - Erwin
'Rounded for calculate TVDRT


'Public Enum LinkModuleConstants
'   None = 0
'   MainWell = 1   'WellEdit
'   Logging = 2
'   LWD = 3
'   Cuttings = 4
'   Pretest = 5
'   SidewallCore = 6
'   RotarySidwallCore = 7
'   Coring = 8
'   BitRunData = 9
'   DGR = 10
'   Survey = 11
'   FormationTops = 12
'   Targets = 13
'   Casing = 14
'   Plugs = 15
'   Personnel = 16
'   Contractors = 17
'End Enum

Private Const CSIDL_COMMONAPPDATA = &H23 '//Common App Data
      
      
Public Declare Function BringWindowToTop Lib "USER32" (ByVal _
         hwnd As Long) As Long
         
Global gObjLithoDict As LithoDictionary
Global gIsUseLithograph As Boolean
Global gInterpretiveLithoVisibility As Boolean 'ARS-20130718

Global bInDebugger As Boolean

Global bUseCrypKey As Boolean
Global bInAuthorization As Boolean
Global bAuthorizedFull As Boolean
Global bAuthorizedDemo As Boolean
Global bAuthorizedExpress As Boolean
Global lTimeLicenseConnect As Long
Global gQryDB As String

Global cControl As Boolean

Global bLoginOps As Boolean
Global bLoginGeneral As Boolean
Global bCheckCrypKey As Boolean
Global bAllDataSources As Boolean
Global bConfigUnits As Boolean
Global b6AM As Boolean
Global bAllowDelete As Boolean
Global bShowPublishedDatabases As Boolean
'Global bUsingSurvey As Boolean
Global bUseAppPath As Boolean
Global bNoDMO As Boolean

Global bUseDMOforReplication As Boolean

Global bSplashVisible As Boolean

'AS-20140428
'Locked state. Interpretive Litho can only be locked/unlocked by Ops user.
'if Locked then only Ops user can make changes to Interpretive, else all user can do it
Global bInterpretiveLithologyLocked As Boolean
'Skip lock checking for Ops user. So Ops user always can make changes to Interpretive even in Locked mode
Global bInterpretiveLockCheck As Boolean


'ML  July 2010
'These globals have been introduced to track when the application has
'been invoked just to produce image files.
'No user interaction is expected in this mode.
'This is for the .Net Active Reporter and should not be necessary once
'the main application is .Net as well
Global bFileGenerationMode As Boolean
Global sHoleID_Override As String
Global sSketchFile As String
Global sTimeDepthFile As String
Global sHornerChartFile As String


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

Global g_InterpolateError As String

Global DefaultPathReport As String 'YFC20250115 Default Path Reporting Directory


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

' ## Module level user security
Public blnWriteBitData As Boolean
Public blnWriteCoring As Boolean
Public blnWriteCuttings As Boolean
Public blnWriteDiscussions As Boolean
Public blnWriteLessons As Boolean
Public blnWriteLWD As Boolean
Public blnWriteMorningReport As Boolean
Public blnWritePSWC As Boolean
Public blnWriteRSWC As Boolean
Public blnWriteSurveys As Boolean
Public blnWriteWellMaint As Boolean
Public blnWriteLogging As Boolean
Public blnWritePressure As Boolean
Public blnWriteLinkedDocument As Boolean
Public blnReadDiscussions As Boolean
Public blnReadLessons As Boolean
Public blnReadPSWC As Boolean
Public blnReadMorningReport As Boolean
Public blnReadLinkedDocument As Boolean

Public gblnWellAuthorisation        ' current well authorisation
Public Cur_DataSource As String     ' current data source for reference lookups
Public Cur_UserSet As Long          ' current user set of  formation tops
Public Cur_DisplayUnit As String    ' column in tbl_Unit_Conversions to use for output conversion
''Public sProjectID As String         ' Current Project ID
''Public sWellID As String             ' Current Well ID
''Public sHoleID As String             ' Current Hole ID
''Public sElevationCode As String

''Public sProjectName As String       ' Current Project Name
''Public sWellName As String          ' Current Well name & Current.Well.Type
''Public sWellType As String          ' Current Hole type
Public bWellOpen As Boolean         ' There is a current well
Public EditWell_Result As Integer   ' replaces frmEditWell.RetVal
Public bDeleteWell As Boolean       ' The well selected is to be deleted.
Public ParentHoles() As Variant     ' Array to make Parent hole data visible in a sidetrack well
Public frmCurLitho As Form          ' The currently open lithology form - cuttings, SWC, R-SWC, P_SWC
'Public sdbpathname As String       ' well.mdb pathname
Global cnRweb As ADODB.Connection   ' R-Web database connection object
Global sDataSource As String        ' file path to client well.mdb on sql.PDSI server
Global sConflictPath As String      ' synchronization conflict log path
Global sDBPath As String            ' Sets path to the Reports Directory ( & well.mdb, previously)
'Global sDBFile As String            ' MDB File Name
Global sLithoDictFile As String     'ARS-20130414
'Public sDBAutoText As String        ' Autotext dbase pathname
Public sCurrPath As String          ' Our path
Public sLocalPath As String         ' User\Application Data
Public sCommonPath As String        ' Common Application Data, can be accessed by all users  'ARS-20130626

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
Public Const sDEMO = True           ' If distributing as a demo only allow Example Wells
Public Const DEBUGGING = False      'Testing ?
Public Const DOLOAD = True          ' PreLoading forms?
Public Const DOUNLOAD = True        ' UnLoading forms?
Public Const DOBEEP = True          ' Beeping on field fulls?
Public Const EMPTYGRIDPROMPT = True ' Prompt to add record for empty grids?
'Public Const WELLLIMIT = 1500      ' Database is limited to a predetermined number of wells.
'Public Const TIMEBOMB = False      ' Program timebombed?
'Public Const StartDate = "01/08/1998"
'Public Const DAYLIMIT = 30         ' How many days?
'Public Const sTBFileName = "geois.tmb"
Public Const SPLASHPREDELAY = 200
Public Const SPLASHDELAY = 1000     ' in milliseconds
Public Const DISPLAYNOT100MSG = False ' Confirm not 100%?
Public Const sDEFAULTSTATUS = "Ready" ' Default status line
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
Public Const sAppName = "R-WEB" 'Petroleum Exploration Reporting Tool"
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

'Public Declare Function GetUserName Lib "advapi32.dll" Alias "GetUserNameA" (ByVal lpBuffer As String, nSize As Long) As Long


'20151008 Erwin - Add
'20151008 Erwin - Modify


Public Type ShortItemId
   cb As Long
   abID As Byte
End Type

Public Type ITEMIDLIST
   mkid As ShortItemId
End Type


Global Const CSIDL_LOCAL_APPDATA = &H1C
Global Const CSIDL_APPDATA = &H1A
Global Const CSIDL_COMMON_APPDATA = &H23  'ARS-20130608

'Public Declare Function SHGetSpecialFolderLocation Lib "shell32.dll" (ByVal hwnd As Long, ByVal folderid As Long, shidl As ITEMIDLIST) As Long
Public Declare Function SHGetSpecialFolderLocation Lib "Shell32.dll" (ByVal hwndOwner As Long, ByVal nFolder As Long, pidl As ITEMIDLIST) As Long

'Public Declare Function SHGetPathFromIDList Lib "shell32.dll" Alias "SHGetPathFromIDListA" (ByVal shidl As Long, ByVal shPath As String) As Long
Public Declare Function SHGetPathFromIDList Lib "Shell32.dll" (ByVal pidl As Long, ByVal pszPath As String) As Long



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
Private Const HWND_BOTTOM = 1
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
'Global gHW As Long

Public Type NMHDR
   hwndFrom As Long  'Window handle of control sending message
   idfrom As Long    'Identifier of control sending message
   code As Long      'Specifies the notification code
End Type

Global Const WM_NOTIFY = &H4E
Global Const WM_DESTROY = &H2
Global Const WM_SIZE = &H5
Global Const WM_SIZING = &H214

Global Const LVN_FIRST = -100&
Global Const LVN_BEGINDRAG = (LVN_FIRST - 9)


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
    
Type SHELLEXECUTEINFO
   cbSize As Long
   fMask As Long
   hwnd As Long
   lpVerb As String
   lpFile As String
   lpParameters As String
   lpDirectory As String
   nShow As Long
   hInstApp As Long
   lpIDList As Long
   lpClass As String
   hkeyClass As Long
   dwHotKey As Long
   hIcon As Long
   hProcess As Long
End Type

Declare Function ShellExecuteEx Lib "Shell32.dll" Alias "ShellExecuteExA" (lpExecInfo As _
   SHELLEXECUTEINFO) As Long
    
Global Const SW_SHOWNORMAL As Long = 1
Global Const SW_SHOWMAXIMIZED As Long = 3
Global Const SW_SHOWMINIMIZED As Long = 6
Global Const SW_SHOWDEFAULT As Long = 10
Global Const SE_ERR_NOASSOC As Long = 31
Global Const SE_ERR_MAX As Long = 32

Declare Function ShowWindow Lib "USER32" (ByVal hwnd As Long, ByVal nCmdShow As Long) As Long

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
Public objBag As PropertyBag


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

Private Declare Sub GetLocalTime Lib "Kernel32" (lpSystemTime As SYSTEMTIME)  'ARS-20130701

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

'20151014 - Erwin
'Add Const
Public Const C_PROPERTY_CHECKBOX = 1024
Public Const C_PROPERTY_CHECKBOX_READONLY = 2048
Public Const C_PROPERTY_BUTTON = 4096

'Declare Function DllRegisterServer Lib "ComCtl32.OCX" () As Long
'Declare Function DllUnregisterServer Lib "ComCtl32.OCX" () As Long
'Private Declare Function LoadLibraryEx Lib "Kernel32" Alias "LoadLibraryExA" _
'   (ByVal lpLibFileName As String, _
'   ByVal hFile As Long, _
'   ByVal dwFlags As Long) As Integer
Public Declare Function LoadLibrary Lib "Kernel32" Alias "LoadLibraryA" (ByVal lpLibFileName As String) As Long
Public Declare Function FreeLibrary Lib "Kernel32" (ByVal hLibModule As Long) As Long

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
'' Constants for DEVMODE
'Public Const CCHFORMNAME = 32
'Public Const CCHDEVICENAME = 32
'Public Const DM_FORMNAME As Long = &H10000
'Public Const DM_ORIENTATION = &H1&
'Public Const DM_COLOR = &H800&
'
'' Constants for PRINTER_DEFAULTS.DesiredAccess
'Public Const PRINTER_ACCESS_ADMINISTER = &H4
'Public Const PRINTER_ACCESS_USE = &H8
'Public Const STANDARD_RIGHTS_REQUIRED = &HF0000
'Public Const PRINTER_ALL_ACCESS = (STANDARD_RIGHTS_REQUIRED Or _
'  PRINTER_ACCESS_ADMINISTER Or PRINTER_ACCESS_USE)
'
'' Constants for DocumentProperties() call
'Public Const DM_MODIFY = 8
'Public Const DM_IN_BUFFER = DM_MODIFY
'Public Const DM_COPY = 2
'Public Const DM_OUT_BUFFER = DM_COPY
'
'
'Public Type DEVMODE
'        dmDeviceName As String * CCHDEVICENAME
'        dmSpecVersion As Integer
'        dmDriverVersion As Integer
'        dmSize As Integer
'        dmDriverExtra As Integer
'        dmFields As Long
'        dmOrientation As Integer
'        dmPaperSize As Integer
'        dmPaperLength As Integer
'        dmPaperWidth As Integer
'        dmScale As Integer
'        dmCopies As Integer
'        dmDefaultSource As Integer
'        dmPrintQuality As Integer
'        dmColor As Integer
'        dmDuplex As Integer
'        dmYResolution As Integer
'        dmTTOption As Integer
'        dmCollate As Integer
'        dmFormName As String * CCHFORMNAME
'        dmUnusedPadding As Integer
'        dmBitsPerPel As Long
'        dmPelsWidth As Long
'        dmPelsHeight As Long
'        dmDisplayFlags As Long
'        dmDisplayFrequency As Long
'End Type
'
'
''Private Declare Function ResetDC Lib "gdi32" Alias "ResetDCA" _
'          (ByVal hdc As Long, lpInitData As Any) As Long
'
'Public Declare Function CreateDC Lib "gdi32" Alias "CreateDCA" _
'   (ByVal lpDriverName As String, ByVal lpDeviceName As String, _
'   ByVal lpOutput As Long, ByVal lpInitData As Long) As Long
'
'Public Declare Function DeleteDC Lib "gdi32" (ByVal hdc As Long) _
'   As Long

Declare Function MessageBox Lib "USER32" Alias "MessageBoxA" (ByVal hwnd As Long, ByVal lpText As String, ByVal lpCaption As String, ByVal wType As Long) As Long

  
Public objCurrentUser As clsLogin
'Private sAuthLogPath As String
Private objConverter As UOM


Public Sub CheckReplicationSubscriber()
Dim objServer As Object 'SQLDMO.SQLServer
Dim sServer As String
Dim sSubscriberDB As String
'Dim sJobID As String
Dim sLogin As String
Dim sPassword As String
Dim sSql As String
Dim ors As ADODB.Recordset

   bReplSubscription = False

   On Error GoTo err_handler
    
   If bUseDMOforReplication Then
      'Thorough (but slow) way to determine if database is subscriber
   '   is this an Access database?
       If cnRweb.Properties("Data Provider") = "Microsoft.Jet.OLEDB.4.0" Then Exit Sub
       If InStr(1, UCase(cnRweb.Properties("Data Provider")), "ORA") > 0 Then Exit Sub
       
       On Error Resume Next
       Set objServer = CreateObject("SQLDMO.SQLServer") 'New SQLDMO.SQLServer
       On Error GoTo err_handler
       
       If Not (objServer Is Nothing) Then
           sServer = cnRweb.Properties("Data Source")
           sSubscriberDB = cnRweb.Properties("Initial Catalog")
           
           If InStr(1, UCase(cnRweb.connectionString), "JET.OLEDB") = 0 Then
               sLogin = cnRweb.Properties("User ID").value         ' "RWEB_Login"
               sPassword = cnRweb.Properties("Password").value     ' "power"
           End If
           
           'objServer.Connect sServer, "RWEB_Login", "power"
           objServer.Connect sServer, sLogin, sPassword
           
           If objServer.Replication.ReplicationDatabases(sSubscriberDB).MergePullSubscriptions.Count <= 0 Then
               bReplSubscription = False
           Else
               bReplSubscription = True
               'MsgBox "This Database does not a Subscriber in a Replication strategy.", vbInformation
               'GoTo exit_sub
           End If
       End If
   Else
      'Quick way to determine if database is subscriber
      sSubscriberDB = cnRweb.Properties("Initial Catalog")
      sSql = "SELECT * FROM sysmergesubscriptions "
      sSql = sSql & " WHERE db_name='" & sSubscriberDB & "'"
      sSql = sSql & " and subid <> pubid"
      RWEB_Open
      Set ors = Nothing
      On Error Resume Next
      Set ors = cnRweb.Execute(sSql)
      If Not (ors Is Nothing) Then
         If Not ors.EOF Then
            bReplSubscription = True
         End If
      End If
   End If
   
exit_sub:
   RWEB_Close
   ReleaseObject objServer
   Exit Sub
    
err_handler:
   MsgBox "Unexpected error during [CheckReplicationSubscriber]" & vbCrLf & vbCrLf & Err.Description, vbExclamation
   Resume exit_sub
    
End Sub

'Public Sub Centre(frm As Form)
    'frm.Left = mdiGeois.Left + (mdiGeois.Width - frm.Width) / 2
    'frm.Top = mdiGeois.Top + (mdiGeois.Height - frm.Height) / 2
'End Sub


Public Sub GetFormations(Xformation As XArrayDB, cu As UOM, Optional sHoleID As String = "", Optional ColumnOrder As Integer = 0, Optional QueryOrder As Integer = 0)
   
    Dim rs_formations As ADODB.Recordset
    Dim sSql As String, i As Long

    On Error GoTo err_handler
    
    'If no HoleID passed in use Global variable
    If sHoleID = "" Then sHoleID = Current.Well.HoleID
    
   'retrieve formations xarray:-
    'sSQL = "SELECT T.FTAuto, F.Formation_Name, T.HoleId, U.UserSetId, U.UserSetName, T.Actual_Prognosis_MD, " _
        & " T.Actual_Prognosis_TVD, T.Picks_Based_On, T.Comments " _
        & " FROM Well_Formation_Tops_Table T " _
        & "      INNER JOIN LU_Formations F INNER JOIN LU_Basins B ON F.DataSourceID = B.DataSourceID AND F.BasinID = B.BasinID " _
        & "      ON T.BasinID = F.BasinID AND T.FormationID = F.FormationID " _
        & "      INNER JOIN LU_UserSet U ON T.UserSetID = U.UserSetID" _
        & " WHERE T.HoleId = " & SqlChar(sHoleId) & " And F.DataSourceID = " & SqlChar(Cur_DataSource) _
        & " ORDER BY T.Seq"

    If QueryOrder = 0 Then
      sSql = "SELECT T.FTAuto, F.Formation_Name, T.HoleId, U.UserSetId, U.UserSetName, T.Actual_Prognosis_MD, " _
        & " T.Actual_Prognosis_TVD, T.Picks_Based_On, T.Comments " _
        & " FROM ((Well_Formation_Tops_Table T " _
        & "      INNER JOIN LU_Formations F ON T.BasinID = F.BasinID AND T.FormationID = F.FormationID) " _
        & "      INNER JOIN LU_Basins B ON F.DataSourceID = B.DataSourceID AND F.BasinID = B.BasinID) " _
        & "      INNER JOIN LU_UserSet U ON T.UserSetID = U.UserSetID" _
        & " WHERE T.HoleId = " & SqlChar(sHoleID) _
        & " AND F.DataSourceID = " & SqlChar(Cur_DataSource) & " And U.UserSetID = " & Cur_UserSet _
        & " ORDER BY T.Seq"
    Else
      sSql = "SELECT T.FTAuto, F.Formation_Name, T.HoleId, U.UserSetId, U.UserSetName, T.Actual_Prognosis_MD, " _
        & " T.Actual_Prognosis_TVD, T.Picks_Based_On, T.Comments " _
        & " FROM ((Well_Formation_Tops_Table T " _
        & "      INNER JOIN LU_Formations F ON T.BasinID = F.BasinID AND T.FormationID = F.FormationID) " _
        & "      INNER JOIN LU_Basins B ON F.DataSourceID = B.DataSourceID AND F.BasinID = B.BasinID) " _
        & "      INNER JOIN LU_UserSet U ON T.UserSetID = U.UserSetID" _
        & " WHERE T.HoleId = " & SqlChar(sHoleID) _
        & " AND F.DataSourceID = " & SqlChar(Cur_DataSource) & " And U.UserSetID = " & Cur_UserSet _
        & " ORDER BY T.Actual_Prognosis_MD, F.Formation_Name, U.UserSetName"
    End If
    

   'Set rs_Formations = db.OpenRecordset(sSQL, dbOpenForwardOnly)
    Set rs_formations = New ADODB.Recordset
    rs_formations.CursorLocation = adUseClient
    RWEB_Open
    rs_formations.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
    Set rs_formations.ActiveConnection = Nothing
    RWEB_Close

    Set Xformation = New XArrayDB
    Xformation.ReDim 1, 1, 0, 7
    If rs_formations.State = adStateOpen Then
      Xformation.ReDim 1, rs_formations.RecordCount + 1, 0, 7
    End If
    
    Xformation(1, 1) = "<None>"
    i = 2
    
    If rs_formations.State = adStateOpen Then
      Do While Not rs_formations.EOF
        
        Select Case ColumnOrder
            
            Case 0
                Xformation(i, 0) = rs_formations.Fields("FTAuto").value
                Xformation(i, 1) = rs_formations.Fields("Formation_Name").value
                Xformation(i, 2) = cu.getX("Well_Formation_Tops_Table", "Actual_Prognosis_MD", rs_formations.Fields("Actual_Prognosis_MD").value)
                Xformation(i, 3) = cu.getX("Well_Formation_Tops_Table", "Actual_Prognosis_TVD", rs_formations.Fields("Actual_Prognosis_TVD").value)
                Xformation(i, 4) = rs_formations.Fields("Picks_Based_On").value
                Xformation(i, 5) = rs_formations.Fields("Comments").value
                Xformation(i, 6) = rs_formations.Fields("UserSetName").value
                Xformation(i, 7) = rs_formations.Fields("UserSetId").value
                
            Case 1 ' User wants to display in a drop down (can't change display order of columns)
                Xformation(i, 0) = rs_formations.Fields("FTAuto").value
                Xformation(i, 1) = rs_formations.Fields("Formation_Name").value
                Xformation(i, 2) = rs_formations.Fields("UserSetId").value
                Xformation(i, 3) = rs_formations.Fields("UserSetName").value
                Xformation(i, 4) = cu.getX("Well_Formation_Tops_Table", "Actual_Prognosis_MD", rs_formations.Fields("Actual_Prognosis_MD").value)
                Xformation(i, 5) = cu.getX("Well_Formation_Tops_Table", "Actual_Prognosis_TVD", rs_formations.Fields("Actual_Prognosis_TVD").value)
                Xformation(i, 6) = rs_formations.Fields("Picks_Based_On").value
                Xformation(i, 7) = rs_formations.Fields("Comments").value
        
        End Select
        
        i = i + 1
       
        rs_formations.MoveNext
      Loop
    End If
    If rs_formations.State <> adStateClosed Then
      rs_formations.Close
    End If
    Set rs_formations = Nothing
    
exit_sub:
    Exit Sub

err_handler:
    LogError Err.Number, Err.Description, "Main.GetFormations"
    Resume Next 'exit_sub

End Sub


Public Function GetRandom() As Variant
    Randomize Int(Timer * 100)
    Randomize Rnd * 2 ^ 30 + 1
    GetRandom = (2147483647# - (-2147483648#) + 1#) * Rnd + (-2147483648#)
End Function


Private Function CheckDependencies()
   
Dim bFine As Boolean
Dim AllFiles As Variant
Dim AllCRFiles As Variant
Dim i As Integer
Dim j As Integer
Dim sMsg As String
 
    On Error Resume Next
 
    AllFiles = Array("WLpressures.xls", "Horner.xls")
    AllCRFiles = Array("LQC.rpt", "CoreDesc.rpt", "cuttings.rpt", "DGR.rpt", _
        "diary.rpt", "OpsDiary.rpt", "swcdescp.rpt", "SWCShots.rpt", "Tops.rpt", _
        "WLPressures.rpt", "DGR.DOT")
    ' "LQCMud.rpt","LQCMudo.rpt","MR Calcimetry.rpt","MR Lithology.rpt","MR Shows.rpt","Tops_B.rpt",
    ' "MR Gas.rpt",
 
    bFine = True
    For i = 0 To 1
        If Not FileExist(sDBPath & AllFiles(i)) Then
            j = MsgBox("Couldn't find " & AllFiles(i) & ".  Reinstall this application", _
                vbOKOnly + vbExclamation, "Missing Distribution File")
            bFine = False
            Exit For
        End If
    Next i
    
    For i = 0 To 10
        If Not FileExist(sDBPath & AllCRFiles(i)) Then
            j = MsgBox("Couldn't find " & AllCRFiles(i) & " on " & sDBPath & ". Reinstall this application", _
                vbOKOnly + vbExclamation, "Missing Distribution File")
            bFine = False
            Exit For
        End If
    Next i
 

    If Not (bFine) Then
        sMsg = sMsg & vbCr & "Re-install " & sShortName & " and try again."
        i = MsgBox(sMsg, vbOKOnly + vbExclamation, sAppName)
        Goodbye sMsg
    End If

    
End Function

Public Sub DisableMenus()
    ' Disables all of the menus
    On Error Resume Next
    mdiGeois.mnuFile.Enabled = False
    mdiGeois.mnuEdit.Enabled = False
    mdiGeois.mnuReport.Enabled = False
    mdiGeois.mnuUnits.Enabled = False
    mdiGeois.mnuHelp.Enabled = False
End Sub


Public Sub EnableMenus()
    ' enables all of the menus
    On Error Resume Next
    mdiGeois.mnuFile.Enabled = True
    mdiGeois.mnuEdit.Enabled = True
    mdiGeois.mnuReport.Enabled = True
    mdiGeois.mnuUnits.Enabled = True
    mdiGeois.mnuHelp.Enabled = True
End Sub


Public Function FileExist(pathName As String) As Boolean
Dim fn As Integer
    'MsgBox ("Mulai: " + pathName) 'YFC 20211001 TEST
    
    On Error Resume Next
    fn = FreeFile
    Err.Number = 0
    Open pathName For Input As fn
    If Err.Number = 53 Or Err.Number = 76 Then
        FileExist = False
        Err.Number = 0
    Else
        FileExist = True
        Err.Number = 0
    End If
    Close fn
    On Error GoTo 0
    
End Function


Public Function FileExistPath(pathName As String) As Boolean
   Dim fn As Integer
    'MsgBox ("Mulai: " + pathName) 'YFC 20211001 TEST
    
    On Error GoTo AA:
    'MsgBox ("Test 0 : " + CStr(FreeFile))
    
    fn = CInt(FreeFile)
    
    'MsgBox ("Test 1 : " + CStr(FreeFile))
    'Err.Number = 0
    Open pathName For Input As fn
    
    'MsgBox ("Test 2 : " + FreeFile)
    If Err.Number = 53 Or Err.Number = 76 Then
        FileExistPath = False
        'Err.Number = 0
    Else
        FileExistPath = True
        'Err.Number = 0
    End If
    Close fn
    'On Error GoTo 0
    
    Exit Function
AA:
    MsgBox ("Error : " + Err.Number + ", " + Err.Description)
End Function


Public Function Get_AfterDelete_BM(rs As ADODB.Recordset) As Variant
'
' Finds nearest bookmark immediately above current record, to position to, after current record is deleted.
' This routine does not perform the deletion.
'
Dim bm_current As Variant
  
    On Error GoTo err_handler
  
    Get_AfterDelete_BM = Null
    bm_current = rs.Bookmark
  
    'searching up...
    Do While Not rs.BOF
        rs.MovePrevious
        If rs.BOF = False Then
            Get_AfterDelete_BM = rs.Bookmark
            rs.Bookmark = bm_current
            Exit Function
        End If
    Loop
  
    'none found, search down...
    rs.Bookmark = bm_current
    Do While Not rs.EOF
        rs.MoveNext
        If rs.EOF = False Then
            Get_AfterDelete_BM = rs.Bookmark
            rs.Bookmark = bm_current
            Exit Function
        End If
    Loop
  
    rs.Bookmark = bm_current
    
exit_function:
    Exit Function
    
err_handler:
    LogError Err.Number, Err.Description, "modMain.Get_AfterDelete_BM"
    Resume exit_function
    
End Function
                
                
Public Sub Goodbye(Reason As String)
Static bInHere As Boolean

   If bInHere Then
      Exit Sub
   End If
   
   bInHere = True
   
    EndCrypKey
    
    If Not (objTextStream Is Nothing) Then
        objTextStream.WriteLine "Goodbye: " & Reason
        On Error Resume Next
        objTextStream.Close
    End If
    
    ReleaseObject objTextStream
    ReleaseObject objFSO
    
    On Error Resume Next
    If Not mdiGeois.rsWell Is Nothing Then
      If mdiGeois.rsWell.State <> adStateClosed Then
        mdiGeois.rsWell.Close
      End If
    End If
    
    ReleaseObject mdiGeois.rsWell
    
    
    
Dim lCnt As Long
Dim bFormLoaded As Boolean

    bFormLoaded = False
    If IsFormLoaded("frmWellSketch") Then
        Unload frmWellSketch
    End If
    For lCnt = Forms.Count - 1 To 0 Step -1
        'If Forms(lCnt).Name = sFormName Then
        '   bFormLoaded = True
        '   Exit For
        'End If
        Unload Forms(lCnt) '.Name
        
        On Error Resume Next
        ReleaseObject Forms(lCnt)
    Next lCnt
    
    'mdiGeois.Hide
    RWEB_Close
    ReleaseObject cnRweb
    
    'ARS-20130122
    'If gUserName <> "" Then AgileModule.CloseAuthLogRecords
    If gUserName <> "" Then
        If Left(g_LicenseServer, 2) <> "\\" Then
            AuthenticationLog.CloseAuthLogRecords sCommonPath, gUserName
        Else
            AuthenticationLog.CloseAuthLogRecords g_LicenseServer, gUserName
        End If
    End If
    'end of: ARS-20130122
    
    End
   bInHere = False
   
End Sub


Public Function GetRelativeBookmark(Bookmark As Variant, OffSet As Long) As Variant
' GetRelativeBookmark is used to get a bookmark for a
' row that is a specified number of rows away from the
' given row. Offset specifies the number of rows to
' move. A positive Offset indicates that the desired
' row is after the one referred to by Bookmark, and a
' negative Offset means it is before the one referred
' to by Bookmark.
    
    Dim index As Long
    
' Compute the row index for the desired row
    index = IndexFromBookmark(Bookmark, OffSet)

    If index < abs_Start Or index >= MaxRow + abs_Start Then
        ' Index refers to a row before the first or after
        ' the last, so just return Null.
        GetRelativeBookmark = Null
    Else
        GetRelativeBookmark = MakeBookmark(index)
    End If
End Function


Public Function Grid_DataChanged(fld As ADODB.Field, dbgValue As Variant) As Boolean
  Grid_DataChanged = False
  If Not IsNull(fld.value) And Not IsNull(dbgValue) Then
    Grid_DataChanged = fld.value <> dbgValue
  ElseIf Not (IsNull(fld.value) And IsNull(dbgValue)) Then
    Grid_DataChanged = True
  End If
End Function
Public Function IndexFromBookmark(Bookmark As Variant, OffSet As Long) As Long
' This support function is used only by the remaining
' (tdbg) support functions. It is not used directly by the
' unbound events.

' IndexFromBookmark computes the row index that
' corresponds to a row that is (Offset) rows from the
' row specified by the Bookmark parameter. For example,
' if Bookmark refers to the index 50 of the dataset
' array and Offset = -10, then IndexFromBookmark will
' return 50 + (-10), or 40. Thus to get the index of
' the row specified by the bookmark itself, call
' IndexFromBookmark with an Offset of 0. If the given
' Bookmark is Null, it refers to BOF or EOF. If
' Offset < 0, the grid is requesting rows before the
' row specified by Bookmark, and so we must be at EOF
' because prior rows do not exist for BOF. Conversely,
' if Offset > 0, we are at BOF.
    
    Dim index As Long
    
    If IsNull(Bookmark) Then
        If OffSet < 0 Then
            ' Bookmark refers to EOF. Since (MaxRow - 1)
            ' is the index of the last record, we can use
            ' an index of (MaxRow) to represent EOF.
            index = MaxRow + OffSet + abs_Start
        Else
            ' Bookmark refers to BOF. Since 0 is the index
            ' of the first record, we can use an index of
            ' -1 to represent BOF.
            index = -1 + OffSet + abs_Start
        End If
    Else
        ' Convert string to long integer
        index = val(Bookmark) + OffSet
    End If
    

' Check to see if the row index is valid:
'   (0 <= Index < MaxRow).
' If not, set it to a large negative number to
' indicate that it is invalid.
    If index >= abs_Start And index < MaxRow + abs_Start Then
       IndexFromBookmark = index
    Else
       IndexFromBookmark = -9999
    End If
End Function


'Private Function IsTimeBombed() As Boolean
'On Error Resume Next
'
'    ' If current date >= 1/1/1997 then bomb
'    If (Date >= StartDate) And (Date <= DateAdd("d", DAYLIMIT, StartDate)) Then
'        IsTimeBombed = False
'    Else
'        IsTimeBombed = True
'    End If
'
'End Function


Private Sub AppNotReadOnly()
Dim sPath As String
Dim theFileAttrib As VbFileAttribute
Dim theNewFileAttrib As VbFileAttribute
      
   On Error GoTo err_handler
   'sPath = App.Path & "\RWEB.EXE"
   'sPath = "D:\Development\RWEB-5_PDSI\RWEB_SQL\Source" & "\RWEB.EXE"

   sPath = App.Path & "\" & App.EXEName & ".EXE"
    
    If Dir(sPath) <> "" Then
       theFileAttrib = GetAttr(sPath)
       
       If (theFileAttrib And vbReadOnly) = vbReadOnly Then
          theFileAttrib = (theFileAttrib And (Not vbReadOnly))
          
          theNewFileAttrib = vbNormal
          If (theFileAttrib And vbArchive) = vbArchive Then
             theNewFileAttrib = theNewFileAttrib Or vbArchive
          End If
    '      If (theFileAttrib And vbAlias) = vbAlias Then
    '         theNewFileAttrib = theNewFileAttrib Or vbAlias
    '      End If
          If (theFileAttrib And vbHidden) = vbHidden Then
             theNewFileAttrib = theNewFileAttrib Or vbHidden
          End If
          If (theFileAttrib And vbSystem) = vbSystem Then
             theNewFileAttrib = theNewFileAttrib Or vbSystem
          End If
    '      If (theFileAttrib And vbVolume) = vbVolume Then
    '         theNewFileAttrib = theNewFileAttrib Or vbVolume
    '      End If
          
          SetAttr sPath, theNewFileAttrib 'vbNormal '+ 'theFileAttrib
       End If
    End If
    
exit_sub:
   Exit Sub
   
err_handler:
   Resume exit_sub
End Sub

Private Sub DetermineDebuggerStatus()
    On Error Resume Next
    Debug.Print 1 / 0
    bInDebugger = (Err.Number > 0)
    Err.Clear
End Sub


Public Sub Main()

   modCustom.Customization_Init  '//ARS-20120210
   Logger.Init

Regional.InitializeRegionalSetting
   
DetermineDebuggerStatus
   
Dim sMsg As String
Dim i As Integer
Dim bBomb As Boolean
Dim dExpire As Date
Dim sLogPath As String
Dim lLogMode As Long
Dim strConn As String
Dim LoginUser As clsLogin
Dim ModuleName As String
Dim sSql As String
Dim rs As ADODB.Recordset
Dim TempSetting As Variant
Dim f_Settings As frmSetupOptionsNew

Dim cn As ADODB.Connection
Dim objDataLinks As MSDASC.DataLinks

Dim hInst As Long
Dim sMsgConnect As String

   'If Now > DateSerial(2011, 6, 30) Then End

   On Error GoTo err_handler
   Screen.MousePointer = vbHourglass
   DoEvents
   ShowStatus "App Start"
   ParseCommandString
   
   If Not bFileGenerationMode Then
      ShowStatus "Not File Mode"

        'Not using single if statement with an And because we don't need to
        'make the app look for another instance at all if we are in File Gen Mode
        If App.PrevInstance Then
            ShowStatus "PrevInstanceFound " & sAppShortName
            ActivatePrevInstance sAppShortName 'Name
            End
        End If
    Else
       ShowStatus "File Mode"
    End If
   
   
   modCustom.Customization_ExpiryValidation   '//ARS-20120210
   
   
   '----------------------------------------'
   ' Make sure application is not read only '
   '----------------------------------------'
       ShowStatus "Checking Read Only"
    AppNotReadOnly
     ShowStatus "Readonly Check done"

   
    ShowSplashScreen vbModeless
    ShowStatus "Splash screen done"
    'frmSplash.Visible = False
    frmSplash.StartupStatus "Starting Application"
    
    ModuleName = "Main"
   
      
      
   ShowStatus "About to check chm"
   If FileExist(App.Path & "\RWEB-5.chm") Then
      App.HelpFile = App.Path & "\RWEB-5.chm"
   Else
      App.HelpFile = ""
   End If
      
'MsgBox "Register"
   frmSplash.StartupStatus "Registering Components"
   
    ShowStatus "About to register components"
   RegisterPDSIComponents
'MsgBox "RinishedRegister"
    ShowStatus "register done"
   
    ReDim ParentHoles(1 To 5, 0)
      
   'hInst = LoadLibrary("D:\Development\Utilities\PDSIReport\PDSIReport.dll")
'   hInst = LoadLibrary("PDSIReport.dll")
'   If hInst > 32 Then
''      MsgBox "LoadLibrary success"
'      hInst = FreeLibrary(hInst)
'   Else
'      MsgBox "LoadLibrary error " + Format$(hInst)
'   End If
   
   
   frmSplash.StartupStatus "About to find settings"
         
   frmSplash.StartupStatus "Locating Application Settings"
         
   sLocalPath = App.Path & "\"
   'Debug.Print "Get Special Folder"
   'If FileExist(sLocalPath & "Settings.adtg") Then
      If Not bUseAppPath Then
         'MsgBox "SpecialFolder         "
         sLocalPath = GetSpecialFolder(CSIDL_APPDATA)
      End If
   'End If
   
   'ARS-20130608
   'Create Common Application Data Path for RWeb in location that can be accessed by all users
   'Auth Log.txt will be placed in this folder if using Local License
   'and in License folder if using Floating License
   sCommonPath = GetSpecialFolder(CSIDL_COMMON_APPDATA)
   
   'create sCommonPath if not exist
   If Dir(sCommonPath) = "" Then
      FileSystem.MkDir sCommonPath
   End If
   
   
   'MsgBox "OpenSettingsRS   "
   'Debug.Print "Get Initial settings"
   App.Title = sAppShortName
   OpenSettingsRS sLocalPath
   UpdateSettingInRS App.Title, "Settings", "Application", sLocalPath
   SaveSettingsRS
   CloseSettingsRS
   
   ShowStatus "Settings found"
      
   'sLogPath = App.Path & "\Error.log"
   sLogPath = sLocalPath & "Error.log"
   lLogMode = vbLogToFile 'Or vbLogOverwrite
   'App.StartLogging sLogPath, lLogMode
   'MsgBox "Log Path: " & App.LogPath & vbCrLf & "Log Mode: " & App.LogMode
    
    Set objFSO = New Scripting.FileSystemObject
    
    'There is probably an instance of R-Web already running if we are in
    'File Gen mode and it will have the error file locked so we need to
    'use a different file. Just choose a temporay one
    If bFileGenerationMode Then
        sLogPath = objFSO.GetSpecialFolder(2).Path & "\" & objFSO.GetTempName
'        Set objTextStream = objFSO.GetSpecialFolder(2).CreateTextFile(objFSO.GetTempName)
'        sLogPath = objTextStream.fil
'    Else
    End If
    Set objTextStream = objFSO.OpenTextFile(sLogPath, ForAppending, True)
    
   App.Title = sAppShortName    ' "R-Web SQL"
   'sCurrPath = App.Path & "\"
   sCurrPath = sLocalPath

    bUseCrypKey = True
    bAuthorizedFull = False
    bAuthorizedDemo = False
    bAuthorizedExpress = False
    bInAuthorization = False
    
    'TODO: Unremark this line to remove license
    If modCustom.Customization_IsNeedCrypkey Then    '//ARS-20120210
        If SkipCrypkey Then
            bUseCrypKey = False
        End If
    Else
        bUseCrypKey = False
    End If
    
    'MsgBox "LogMode:" & App.LogMode
    
    'LogMode=0 - Source
    'LogMode=1 - EXE

frmSplash.StartupStatus "Getting License Information"
    
'   If InStr(sCommand, "/NoLic") > 0 Then
'      bUseCrypKey = False
'      bAuthorizedFull = True
'   Else
      If App.LogMode = 0 Then
         If bCheckCrypKey Then
'         If MsgBox("Use CrypKey Authorization?", vbQuestion + vbYesNo) = vbNo Then
'             bUseCrypKey = False
'             bAuthorizedFull = True
'         End If
         Else
            bUseCrypKey = False
            bAuthorizedFull = True
         End If
      End If
'    End If
'MsgBox "CrypKey"
    
    'AgileModule.SetUseCrypKey      '//ARS-20120210 remarked. this line caused rweb always use crypkey
    bUseCrypKey = modCustom.Customization_IsNeedCrypkey '//ARS-20120210, override variable value based on custom module setting
    
    If bUseCrypKey Then
        
        
    'Use for example only
    'sUserKey = "D050 815C D1A2 A79D B103"
    'sMasterKey = "2A5D 57C4 1B4C 135B F09E 17F7 600B 2D70 79E8 F275 C36A"
    
'Dim CrypReturn As Integer
'    cCrypKey.UserKeyGE = "D4AA 92B4 37F9 95C3 A1" ' "D050 815C D1A2 A79D B1"
'    cCrypKey.MasterKeyGE = "FA8D 57C4 024B F67B E819 155B DB7B 2855 D666 2855 A2C5" '2A5D 57C4 1B4C 135B F09E 17F7 600B 2D70 79E8 F275 C36A"
'    cCrypKey.FileNameGE = App.Path & "\RWEB.EXE"
'    cCrypKey.NetworkMaxCheckTimeGE = 1800 '30 Minutes in Seconds
'    cCrypKey.NumOptions = 3
'
'    cCrypKey.InitCrypkeyGE
'    CrypReturn = cCrypKey.GetAuthorizationGE
'
'    Select Case CrypReturn
'        Case AUTH_OK
'            'All is well so keep on going
'            frmMain.Show
'        Case AUTH_NOT_PRESENT
'            Call NoAuthorization
'        Case AUTH_NETMAX_EXCEEDED
'            'Call WaitForSeat
'        Case AUTH_TIME_RUNOUT
'            Call AuthorizationExpired
'        Case AUTH_RUNS_RESTR
'            Call AuthorizationExpired
'        Case Else
'            cCrypKey.ShowCrypKeyError EXP_AUTH_ERR, CrypReturn
'    End Select
        
        
''''''//ARS 20110819 - remarked by arnold
'''''
'''''         OpenSettingsRS sLocalPath
'''''         g_LicenseServer = GetSettingFromRS(App.Title, "Settings", "LicenseServer", "")
'''''
''''''MsgBox "InitializeCrypKey"
'''''         If Not InitializeCrypKey Then
'''''            EndCrypKey
'''''            End
'''''         End If
''''''MsgBox "Finished InitializeCrypKey"
'''''
'''''         UpdateSettingInRS App.Title, "Settings", "LicenseServer", g_LicenseServer
'''''         SaveSettingsRS
'''''         'CloseSettingsRS
'''''
'''''         If Not RWebAuthorized Then
'''''            'objLicenseManager.g
'''''            objLicenseManager.Authorize
'''''
'''''            'Dim frmAuth As frmCrypKeyAuthorize
'''''            'Set frmAuth = New frmCrypKeyAuthorize
'''''
'''''            'frmAuth.Show vbModal
'''''
'''''            'ReleaseObject frmAuth
'''''
'''''            OpenSettingsRS sLocalPath
'''''            'g_LicenseServer = GetSettingFromRS(App.Title, "Settings", "LicenseServer", "")
'''''            UpdateSettingInRS App.Title, "Settings", "LicenseServer", g_LicenseServer
'''''            SaveSettingsRS
'''''
'''''            If Not InitializeCrypKey Then
'''''               EndCrypKey
'''''               End
'''''            End If
'''''
'''''            'If Not RWebAuthorized Then
'''''
'''''            If objLicenseManager.GetAuthorization(0) <> CKAuthOk Then    'Use 0 as decrement
'''''               EndCrypKey
'''''               End
'''''            Else
'''''               RWebAuthorized
'''''            End If
'''''
'''''         End If
'''''
''''''//end of remarked ARS 20110819
        
        
'***************************************************************************
'//ARS 20110819 - new code
    
        'get saved LicenseServer path from RWebSetting
        OpenSettingsRS sLocalPath
        g_LicenseServer = Trim(GetSettingFromRS(App.Title, "Settings", "LicenseServer", ""))
    
        
        'initialize License Manager
        If Not InitializeCrypKey Then
            MsgBox "Failed to initialize License Manager, application will be closed.", vbInformation
            EndCrypKey
            End
        End If
        
        'do authorization check
        'RWebAuthorized selalu menggunakan 0 sebagai decrement, agar aman untuk diexecute berkali2
        'jika RWebAuthorized menggunakan 1 sebagai decrement, akan selalu mengurangi limit jika LimitType = Limit by Run
        If Not RWebAuthorized Then
            'MsgBox "no license available for this application, application will be closed.", vbInformation
            EndCrypKey
            End
        End If
        
        'if authorization success, do decrement license
        'proses decrement dilakukan manual
        Dim lntAuth As Long
        lntAuth = objLicenseManager.GetAuthorization(1)
            
        
            
        'call GetLicense everytime we need current license information
        Set objLicense = objLicenseManager.GetLicense

        'initialize = OK, save LicenseServer path to RWebSetting
        UpdateSettingInRS App.Title, "Settings", "LicenseServer", Trim(objLicense.LicenseFolder)
        SaveSettingsRS


'//end of ARS 20110819 - new code
'***************************************************************************
        
        
        
        
        If objLicense.LevelType = 1 Then
            bAuthorizedFull = True
        Else
          If objLicense.LevelType = 0 Then
            bAuthorizedDemo = True
            mdiGeois.StatusBar1.Panels("pnlVersion").Text = mdiGeois.StatusBar1.Panels("pnlVersion").Text & " Demo "
            mdiGeois.StatusBar1.Panels("pnlVersion").AutoSize = sbrContents
            MsgBox "This copy of R-WEB is licensed for Evaluation usage only.", vbInformation
          Else
            If objLicense.LevelType = 2 Then
              bAuthorizedExpress = True
              mdiGeois.StatusBar1.Panels("pnlVersion").Text = mdiGeois.StatusBar1.Panels("pnlVersion").Text & " Express "
              mdiGeois.StatusBar1.Panels("pnlVersion").AutoSize = sbrContents
            End If
          End If
        End If
        PDSISecurity2.IsExpress = bAuthorizedExpress
        
    End If

'MsgBox "FinishedCrypKey"
    
   'ShowStatus ("Welcome to " & sAppName)    'Not loaded yet so don't show
   Screen.MousePointer = vbHourglass

   If bUseCrypKey Then
      frmSplash.ShowCrypKeyStatus
   End If

'Moved this to top of application
'   ShowSplashScreen vbModeless
   Screen.MousePointer = vbHourglass
   DoEvents
   
   
'   sCurrPath = App.Path & "\"
'  Get database connection string.  Can build a connection string here, if not found.
'MsgBox "Set cnRweb = New ADODB.Connection"
   Set cnRweb = New ADODB.Connection
'MsgBox "cnRweb.CursorLocation = adUseClient"
   cnRweb.CursorLocation = adUseClient
'   cnRweb.ConnectionTimeout = 60
   
'MsgBox "Load mdiGeois"
'Debug.Print "Load MDI"
   Load mdiGeois
frmSplash.ZOrder
DoEvents

frmSplash.StartupStatus "Connecting To Database"

   OpenSettingsRS sLocalPath
   
   strConn = GetSettingFromRS(App.Title, "Settings", "Connection String", "")
   sDBPath = GetSettingFromRS(App.Title, "Settings", "Crystal Reports", "")
   sLithoDictFile = GetSettingFromRS(App.Title, "Settings", "Lithology Dictionary", "") 'ARS-20130414

   'if no litho dictionary file setting in adtg file, set default
   If Trim(sLithoDictFile) = "" Then
      sLithoDictFile = sCommonPath & DEFAULT_LITHODICTIONARY_FILENAME
      UpdateSettingInRS App.Title, "Settings", "Lithology Dictionary", sLithoDictFile
      SaveSettingsRS
   End If

   If sDBPath = "" Then
      '---------------------------------------------------------------------------------------
      'YFC 20250102 Jika data baru maka isi dengan path default reporting in installer rweb
      '---------------------------------------------------------------------------------------
      'Dim defaultPath As String
      'YFC20250115 Add Variable Global For Default Path Reporting Directory
      DefaultPathReport = fGetSpecialFolder(CSIDL_COMMONAPPDATA) & "\RWEB\Reports\"
      UpdateSettingInRS App.Title, "Settings", "Crystal Reports", DefaultPathReport
      SaveSettingsRS
      '---------------------------------------------------------------------------------------
      'UpdateSettingInRS App.Title, "Settings", "Crystal Reports", App.Path & "\Reports\"
      'SaveSettingsRS
   Else
      DefaultPathReport = sDBPath
   End If
   
   If strConn = "" Then
      If Dir(App.Path & "\RWEBDemo.mdb") <> "" Then
         
         strConn = "Provider=MSDataShape.1;"
         strConn = strConn & "Data Source=" & App.Path & "\RWEBDemo.mdb" & ";"
         strConn = strConn & "Data Provider=Microsoft.Jet.OLEDB.4.0;"
         strConn = strConn & "Persist Security Info=True;"
         strConn = strConn & "Jet OLEDB:Database Password=power;"
         RWEB_Close
         cnRweb.connectionString = strConn
         On Error Resume Next
         RWEB_Open
         If Err.Number <> 0 Then
           'YFC20250115 Update Remark -- Hilangkan Kalimat Crystall
           sMsg = "There is no connection established for the R-WEB database." & vbCr & vbCr _
             & "The following form will prompt for connection details " & vbCr _
             & "and to locate the directory where the Report files are installed."
           
           MsgBox sMsg, vbInformation + vbOKOnly, "Startup Settings Missing (4)"
           
           CloseSettingsRS
           Set f_Settings = New frmSetupOptionsNew
           f_Settings.Show vbModal
           'frmSetupOptions.Show vbModal    'Connection will be established by form.
                                           'Form will close application if not established.
           Set f_Settings = Nothing
         Else
            UpdateSettingInRS App.Title, "Settings", "Connection String", cnRweb.connectionString
            UpdateSettingInRS App.Title, "Settings", "Current Well", Current.Well.ID
            UpdateSettingInRS App.Title, "Settings", "Current Hole", Current.Well.HoleID
            SaveSettingsRS
            Current.Well.ID = ""
            Current.Well.HoleID = ""
            
            Set rs = New ADODB.Recordset
            rs.open "SELECT Seq FROM Well_Table WHERE Well LIKE " & SqlChar("%EXAMPLE WELL%"), cnRweb, adOpenStatic, adLockReadOnly, adCmdText
            If rs.State <> adStateClosed Then
               If Not rs.EOF Then
                  Current.Well.ID = rs.Fields("Seq").value
               End If
            End If
            If Current.Well.ID <> "" Then
               Set rs = New ADODB.Recordset
               rs.open "SELECT HoleID FROM tblSidetrack WHERE WellID=" & SqlChar(Current.Well.ID) & " AND WellType=" & SqlChar("Main"), cnRweb, adOpenStatic, adLockReadOnly, adCmdText
               If rs.State <> adStateClosed Then
                  If Not rs.EOF Then
                     Current.Well.HoleID = rs.Fields("HoleID").value
                  End If
               End If
            End If
            UpdateSettingInRS App.Title, "Settings", "Current Well", Current.Well.ID
            UpdateSettingInRS App.Title, "Settings", "Current Hole", Current.Well.HoleID
            SaveSettingsRS
            
            RWEB_Close
         End If
      Else
         'YFC20250115 Update Remark -- Hilangkan Kalimat Crystall
         sMsg = "There is no connection established for the R-WEB database." & vbCr & vbCr _
           & "The following form will prompt for connection details " & vbCr _
           & "and to locate the directory where the Report files are installed."
         
         MsgBox sMsg, vbInformation + vbOKOnly, "Startup Settings Missing (5)"
         
         CloseSettingsRS
         Set f_Settings = New frmSetupOptionsNew
         f_Settings.Show vbModal
         'frmSetupOptions.Show vbModal    'Connection will be established by form.
                                         'Form will close application if not established.
         Set f_Settings = Nothing
      End If
   Else
        RWEB_Close

'Any routine that get connection string from Settings file needs this code
'.dll's , UOM, CRUFLUNITS.dll etc
'Encrypt/Decrypt
'        strConn = DecryptString(strConn)
        cnRweb.connectionString = strConn
        On Error Resume Next
        RWEB_Open
'Encrypt/Decrypt
'        If Err.Number <> 0 Then
'            'Setting possibly not yet encrypted (undo decrypt and try again)
'            If Err.Number = -2147467259 Then
'               strConn = EncryptString(strConn)
'               On Error Resume Next
'               cnRweb.ConnectionString = strConn
'               RWEB_Open
'            End If
'        End If
        If Err.Number <> 0 Then
          'UpdateSettingInRS App.Title, "Settings", "Connection String", ""
          'SaveSettingsRS
          If cnRweb.Properties("Data Provider").value = "SQLOLEDB" Then
             
          End If
          'YFC20250115 Update Remark -- Hilangkan Kalimat Crystall
          sMsg = "There is a problem connecting to the R-WEB database." & vbCr & vbCr _
            & "The following form will prompt for connection details " & vbCr _
            & "and to locate the directory where the Report files are installed."
          MsgBox sMsg, vbInformation + vbOKOnly, "Startup Settings Missing (6)"
          CloseSettingsRS
          'frmSetupOptions.Show vbModal  'Connection will be established by form
          frmSetupOptionsNew.Show vbModal   'ARS-20130414
                                        'Form will close application if not established.
        Else
          RWEB_Close
        End If
   End If
   
   'Increase the Timeout
   cnRweb.ConnectionTimeout = 60       'Default is 15
   'Increase the Timeout
   cnRweb.CommandTimeout = 120      'Default is 30
   
   On Error Resume Next
   CloseSettingsRS
   On Error GoTo err_handler
        
'  Get Crystal Reports directory.  Can prompt here, if not found.
   OpenSettingsRS sLocalPath
   sDBPath = GetSettingFromRS(App.Title, "Settings", "Crystal Reports", "")
   
   'AS-20130809
   If Trim(sDBPath) <> "" Then
      If Right(sDBPath, 1) <> "\" Then
         sDBPath = sDBPath & "\"
      End If
   End If
   
   If sDBPath = "" Then
      UpdateSettingInRS App.Title, "Settings", "Crystal Reports", App.Path & "\Reports\"
      SaveSettingsRS
   End If
        
'   OpenSettingsRS sLocalPath
   sLithoDictFile = GetSettingFromRS(App.Title, "Settings", "Lithology Dictionary", "")
'   If sLithoDictFile = "" Then
'      UpdateSettingInRS App.Title, "Settings", "Crystal Reports", App.Path & "\Reports\"
'      SaveSettingsRS
'   End If
    
        
'Debug.Print "Database connected"
        
Dim bContinue As Boolean
Dim bKeepChecking As Boolean

    bContinue = CheckDBVersion
'Debug.Print "CheckDBVersion finished"
    
    bKeepChecking = True
    
    Do While (bContinue = False) And (bKeepChecking = True)
        sMsg = "The R-WEB database version you have connected to is not compatible with this version of the R-WEB software." & vbCr & vbCr _
          & vbTab & "Database Version: " & vbTab & Format(DBVer_Major) & "." & Format(DBVer_Minor) & "." & Format(DBVer_Build) & vbCr _
          & vbTab & "R-WEB Version: " & vbTab & Format(App.Major) & "." & Format(App.Minor) & "." & Format(App.Revision) & vbCr & vbCr _
          & "Do you want to set up a new connection?"
        
        If MsgBox(sMsg, vbQuestion + vbYesNo, "Incompatible Database Version") = vbNo Then
            CheckReplicationSubscriber
            If bReplSubscription = True Then
               If MsgBox("Do you want to synchronize the R-WEB database now?", vbQuestion + vbYesNo, "Incompatible Database Version") = vbNo Then
                  bKeepChecking = False
               Else
                  DoSynchronize
                  bContinue = CheckDBVersion
               End If
            Else
               bKeepChecking = False
            End If
        Else
            CloseSettingsRS
            Set f_Settings = New frmSetupOptionsNew
            f_Settings.Show vbModal
            'frmSetupOptions.Show vbModal    'Connection will be established by form.
                                            'Form will close application if not established.
            Set f_Settings = Nothing
                    
            bContinue = CheckDBVersion
        End If
        
    Loop
    
    If bKeepChecking = False Then
        EndCrypKey
        End
    End If
        
   
'Encrypt/Decrypt
'Save Database connection details
'   OpenSettingsRS sLocalPath
'   UpdateSettingInRS App.Title, "Settings", "Connection String", EncryptString(strConn)
'   SaveSettingsRS
'   CloseSettingsRS

   
'No longer compulsory
'=====================
'   If sDBPath = "" Then
'      MsgBox "Please locate the Crystal Reports directory and click on any file", vbOKOnly
'      With mdiGeois.CommonDialog1
'        .Filter = "Crystal Reports (*.rpt)|*.rpt|"
'        .DialogTitle = "Locate R-Web Crystal Reports Directory and select any file"
'        '.FilterIndex = 2
'        .Flags = cdlOFNHideReadOnly
'        .Flags = cdlOFNLongNames
'        'Display the Open dialog box.
'        .ShowOpen
'        If Len(.FileName) = 0 Then
'           MsgBox "Application cannot start without this directory. Program will terminate", vbOKOnly + vbExclamation, "Error"
'           End
'        Else
'           sDBPath = .FileName
'           i = InStrRev(.FileName, "\", -1)
'           If i > 0 Then sDBPath = Mid(.FileName, 1, i)
'           UpdateSettingInRS App.Title, "Settings", "Crystal Reports", sDBPath
'        End If
'      End With
'   End If
   
   'Check Schema
'Debug.Print "Check Schema"
   
   ShowStatus "Checking Database Schema"
   Call CheckSchema
'Debug.Print "Chek Schema finished"
   Screen.MousePointer = vbHourglass
   
   If InStr(1, UCase(cnRweb.connectionString), "JET.OLEDB") <> 0 Then
      Dim oJRO As Object 'JRO.JetEngine
      Dim sDBFile As String
      Dim sTempDBFile As String
      

         Screen.MousePointer = vbHourglass
         
         On Error Resume Next
         
         Set oJRO = CreateObject("JRO.JetEngine")
         If Err.Number <> 0 Then
            On Error GoTo err_handler
            GoTo User_Log_In
         End If
         
         sDBFile = cnRweb.Properties("Data Source").value
         sTempDBFile = sDBFile & "XX"
         
         If Dir(sTempDBFile) <> "" Then
            Kill sTempDBFile
         End If
      
         ' Compact the database
         'On Error GoTo 0
         On Error Resume Next
         Dim sSrcCon As String
         Dim sDstCon As String
         
         'strConn = "Provider=MSDataShape.1;"
         'strConn = strConn & "Data Source=" & App.Path & "\RWEBDemo.mdb" & ";"
         'strConn = strConn & "Data Provider=Microsoft.Jet.OLEDB.4.0;"
         'strConn = strConn & "Persist Security Info=True;"
         'strConn = strConn & "Jet OLEDB:Database Password=power;"
         
         sSrcCon = "Provider=MSDataShape.1;"
         'Persist Security Info=True;Jet OLEDB:Database Password=power;"
         sSrcCon = sSrcCon & "Data Provider=Microsoft.Jet.OLEDB.4.0;"
         
         sSrcCon = "Provider=Microsoft.Jet.OLEDB.4.0;"
         sSrcCon = sSrcCon & "Data Source=" & sDBFile & ";"
         sSrcCon = sSrcCon & "Persist Security Info=False;"
         'sSrcCon = sSrcCon & "Jet OLEDB:Database Password=power;"
         'sSrcCon = sSrcCon & "Extended Properties=" & Chr$(34) & "Jet OLEDB:Database Password=power;" & Chr$(34)
         sSrcCon = sSrcCon & "Jet OLEDB:Database Password=power"
         
         sDstCon = "Provider=MSDataShape.1;"
         'Persist Security Info=True;Jet OLEDB:Database Password=power;"
         sDstCon = sDstCon & "Data Provider=Microsoft.Jet.OLEDB.4.0;"
         sDstCon = "Provider=Microsoft.Jet.OLEDB.4.0;"
         sDstCon = sDstCon & "Data Source=" & sTempDBFile & ";"
         sDstCon = "Data Source=" & sTempDBFile & ";"
         'sDstCon = sDstCon & "Persist Security Info=False;"
         'sDstCon = sDstCon & "Extended Properties=" & Chr$(34) & "Jet OLEDB:Database Password=power;" & Chr$(34)
         'sDstCon = sDstCon & "Jet OLEDB:Database Password=power"
         
         oJRO.CompactDatabase sSrcCon, sDstCon
         
         ' Delete the original database
         If Dir(sTempDBFile) <> "" Then
            Kill sDBFile
         End If
         
         ' Rename the file back to the original name
         Name sTempDBFile As sDBFile
         On Error GoTo err_handler
   End If
   
User_Log_In:
   'Log in!
   '========
   ShowStatus "Application Log In"
   Screen.MousePointer = vbDefault
   On Error Resume Next
   'Set LoginUser = New clsLogin
   If Err.Number <> 0 Then
      MsgBox "Unable to Login." & vbCr & vbCr & "Please contact Petroleum Data Systems International Pty Ltd.", vbExclamation + vbOKOnly, "Login Error"
      EndCrypKey
      End
   End If
   
   Screen.MousePointer = vbHourglass
   
   On Error GoTo err_handler
   OpenSettingsRS sLocalPath
   gUserName = GetSettingFromRS(App.Title, "Settings", "UserName", "")
   CloseSettingsRS
   
    'bAuthorizedDemo = True
    'bAuthorizedFull = False
    
   If bAuthorizedDemo Or bLoginGeneral Then  'login as general using command argument
      gUserName = "General"
      Sec_Level = General_User
      gUserID = CreateGUID '"Unknown"
      
      sSql = "SELECT Sec_User FROM tblSecurity_User WHERE Sec_UserName='General'"
      Set rs = New ADODB.Recordset
      rs.CursorLocation = adUseClient
      RWEB_Open
      rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set rs.ActiveConnection = Nothing
      RWEB_Close
      If rs.RecordCount <> 0 Then
          gUserID = rs.Fields("Sec_User").value
      End If
        
    ElseIf bLoginOps Then   'login as operations using command argument
      gUserName = "Operations"
      Sec_Level = Ops_User
      gUserID = CreateGUID '"Unknown"
      
      sSql = "SELECT Sec_User FROM tblSecurity_User WHERE Sec_UserName='Operations'"
      Set rs = New ADODB.Recordset
      rs.CursorLocation = adUseClient
      RWEB_Open
      rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
      Set rs.ActiveConnection = Nothing
      RWEB_Close
      If rs.RecordCount <> 0 Then
          gUserID = rs.Fields("Sec_User").value
      End If
    Else
        
        'LoginUser.ConnectionString = cnRweb.ConnectionString
        'LoginUser.User = gUserName
        Dim strLoginResult As String
        If objCurrentUser Is Nothing Then
          Screen.MousePointer = vbDefault
          strLoginResult = DoLogin()
        End If
        'LoginUser.Login
'        Screen.MousePointer = vbHourglass
        
'   sSQL = "SELECT sec_User, sec_Level, sec_UserName, sec_Password " _
        & " FROM tblSecurity_User " _
        & " WHERE sec_Username = " & sqlchar("Operations") _
        & " AND sec_Password = " & sqlchar("ops")
           
'    Set rs = New ADODB.Recordset
'    rs.CursorLocation = adUseClient
'    RWEB_Open
'    rs.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
'    Set rs.ActiveConnection = Nothing
'    RWEB_Close
'    If rs.RecordCount = 0 Then
'        Err.Raise vbObjectError, , "tblDatasource is empty"
'    End If
'
        
        'strLoginResult = DoLogin()
        
'        If strLoginResult <> "" Or objCurrentUser Is Nothing Then
'            Sec_Level = objCurrentUser.SecurityLevel.SecurityLevel
'            gUserName = objCurrentUser.User ' LoginUser.User
'            gUserID = objCurrentUser.UserID ' LoginUser.UserID

        'Login failed
        If strLoginResult <> "" Or objCurrentUser Is Nothing Then
            
            MsgBox strLoginResult ' LoginUser.errorMsg
            EndCrypKey
            'RemoveSplashScreen
            Unload frmSplash
            
            
            
            DoEvents
'MsgBox "unload splash"
            Goodbye strLoginResult
            End
        End If
        
        Screen.MousePointer = vbHourglass
    End If
    
    If objCurrentUser Is Nothing Then 'should be from demo or bypassing login form
    
        Dim objSecFacade As clsSecurityFacade, objSecMngr As clsSecurityManager
        Set objSecFacade = New clsSecurityFacade
        objSecFacade.Init cnRweb.connectionString
        Set objSecMngr = objSecFacade.GetSecurityManager()
        Set objCurrentUser = objSecMngr.GetUserByName(gUserName)
        
    End If
    
    'ARS-20130122
'    AgileModule.CloseAuthLogRecords
'    AgileModule.CreateAuthLogRecord
    If Left(g_LicenseServer, 2) <> "\\" Then
        AuthenticationLog.CloseAuthLogRecords sCommonPath, gUserName
        AuthenticationLog.CreateAuthLogRecord sCommonPath, gUserName
    Else
        AuthenticationLog.CloseAuthLogRecords g_LicenseServer, gUserName
        AuthenticationLog.CreateAuthLogRecord g_LicenseServer, gUserName
    End If
    'end of: ARS-20130122
    
    
ShowStatus "Set Up Security"
    objCurrentUser.GetPermissionsForAllWells
    mdiGeois.StatusBar1.Panels("pnlLogin").Text = gUserName
    
    bWriteOK = Sec_Level <> General_User And Sec_Level <> Admin_User
    mdiGeois.mnuAddUser.Enabled = (Sec_Level = Admin_User) 'Or (Sec_Level = Ops_User) ' Modified by PB 28-11-2005
    mdiGeois.mnuWellSecurity.Enabled = (Sec_Level = Admin_User) 'Or (Sec_Level = Ops_User)  'Modified by PB 28-11-2005
    mdiGeois.mnuDailyReportPeriod.Enabled = (Sec_Level = Ops_User)
    mdiGeois.mnuUnitsOfMeasure.Enabled = (Sec_Level = Ops_User)
    mdiGeois.mnuLookup.Enabled = (Sec_Level = Ops_User)
    mdiGeois.mnuAdminLogo.Enabled = (Sec_Level = Ops_User) 'Or (Sec_Level = WellSite_User)  'Modified by PB 28-11-2005
    mdiGeois.mnuNewProject.Enabled = (Sec_Level = Admin_User) Or (Sec_Level = Ops_User)
    mdiGeois.mnuEditProject.Enabled = (Sec_Level = Admin_User) Or (Sec_Level = Ops_User)
    mdiGeois.mnuNewPlatform.Enabled = (Sec_Level = Admin_User) Or (Sec_Level = Ops_User)
    'mdiGeois.mnuEditPlatform.Enabled = (Sec_Level = Admin_User) Or (Sec_Level = Ops_User)
    'mdiGeois.mnuEditSurvey.Enabled = (Sec_Level = Admin_User) Or (Sec_Level = Ops_User)

   'AS-20140428
   CheckInterpretiveLithology
   

'If Not bUsingSurvey Then
'   mdiGeois.mnuNewPlatform.Enabled = False
'   mdiGeois.mnuEditSurvey.Enabled = False
'   mdiGeois.mnuNewPlatform.Visible = False
'   mdiGeois.mnuEditPlatform.Visible = False
'End If

    ReleaseObject LoginUser
'Debug.Print "Release LoginUser"
    
   OpenSettingsRS sLocalPath
    
    If Not bAuthorizedDemo Then
        UpdateSettingInRS App.Title, "Settings", "UserName", gUserName
        'CloseSettingsRS
    End If
    
    'Set to Super user - Bypass security
    '====================================
    'Sec_Level = "UPDATE_SEC"
    
    'set to read-only
    '================
    'bWriteOK = False
    '
    '## comment out when debugged!
    
    ' ## This message box is no longer required with the introduction of module level
    ' ## security at the user level. Commenting out. (Rob 15 June 2006)
    'If Not bWriteOK Then MsgBox "You have restricted access to this application.", vbInformation
  
    'App.StartLogging App.Path & "\Error.log", vbLogToFile Or vbLogOverwrite
    
   If Not (objTextStream Is Nothing) Then
      sMsgConnect = Format$(Now(), "dd-Mmm-yyyy Hh:nn:ss") & " R-WEB version " & App.Major & "." & App.Minor & "." & App.Revision & " connected"
      If bUseCrypKey Then
         sMsgConnect = sMsgConnect & ", CrypKey V " & Format$(7, "0.0") & ", Time: " & Format$(lTimeLicenseConnect / 1000, "0.0") & "s"
'         'sMsg = Format$(Now(), "dd-Mmm-yyyy Hh:nn:ss") & " CrypKey Version: " & Format$(CKey.CrypKeyVersion / 10, "0.0") & ", Time: " & Format$((lEnd - lStart) / 1000, "0.0") & " secs"
'         'objTextStream.WriteLine sMsg
      End If
      objTextStream.WriteLine sMsgConnect
   End If
    
    'sConflictPath = App.Path & "\Well_Conflict.log"
    sConflictPath = sLocalPath & "Well_Conflict.log"

       
    'Check for dependent excel and word files
    'CheckDependencies
  
  
    'Retrieve last well and sidetrack accessed
    ShowStatus "Retreived Last Used Details"

    If bFileGenerationMode Then
        'In File Gen Mode the desired hole id has been passed through to us so
        'set up with it now
        Set rs = New ADODB.Recordset
        rs.CursorLocation = adUseClient
        RWEB_Open
        rs.open "SELECT WellID, HoleID FROM tblSidetrack WHERE HoleID=" & SqlGUID(sHoleID_Override), cnRweb, adOpenStatic, adLockReadOnly, adCmdText
        Set rs.ActiveConnection = Nothing
        RWEB_Close
        If rs.State <> adStateClosed Then
            If Not rs.EOF Then
                Current.Well.HoleID = rs.Fields("HoleID").value
                Current.Well.ID = rs.Fields("WellID").value
            End If
        End If
    Else
        Current.Well.ID = GetSettingFromRS(App.Title, "Settings", "Current Well", "")
        Current.Well.HoleID = GetSettingFromRS(App.Title, "Settings", "Current Hole", "")
    End If
    
  ' Get current output units display setting
    Cur_DisplayUnit = GetSettingFromRS(App.Title, "Settings", "UnitsOfMeasure", "")
    If Cur_DisplayUnit = "" Then
        Cur_DisplayUnit = "MetricUnits_Id"
        UpdateSettingInRS App.Title, "Settings", "UnitsOfMeasure", "MetricUnits_Id"
    End If
    
    UpdateUnitsMenu
    
    

        
    
   
  ' Retrieve current reference datasource
    Cur_DataSource = GetSettingFromRS(App.Title, "Settings", "DataSource", "")
    sSql = "Select DataSourceID from tblDataSource"
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    RWEB_Open
    rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
    Set rs.ActiveConnection = Nothing
    RWEB_Close
    If rs.RecordCount = 0 Then
        Err.Raise vbObjectError, , "tblDatasource is empty"
    End If
    If Cur_DataSource <> "" Then
        On Error Resume Next
        rs.Filter = "[DataSourceID]=" & SqlChar(Cur_DataSource)
        If Err.Number = 0 Then
            If rs.RecordCount = 0 Then
                rs.Filter = ""
                Cur_DataSource = rs!DataSourceID
                UpdateSettingInRS App.Title, "Settings", "DataSource", Cur_DataSource
            End If
         Else
            Cur_DataSource = rs!DataSourceID
            UpdateSettingInRS App.Title, "Settings", "DataSource", Cur_DataSource
         End If
        On Error GoTo err_handler
        
    Else
        Cur_DataSource = rs!DataSourceID
        UpdateSettingInRS App.Title, "Settings", "DataSource", Cur_DataSource
    End If
    rs.Close
    Set rs = Nothing
    
   
'  Retrieve current formation tops dataset
    TempSetting = GetSettingFromRS(App.Title, "Settings", "UserSet", "")
    sSql = "SELECT UserSetID FROM LU_UserSet " _
        & " Where DataSourceID = " & SqlGUID(Cur_DataSource)
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    RWEB_Open
    rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
    Set rs.ActiveConnection = Nothing
    RWEB_Close
    If rs.RecordCount = 0 Then
        Err.Raise vbObjectError, , "Table LU_UserSet is empty"
    End If
   
    If TempSetting <> "" Then
        rs.Filter = "[UserSetID]=" & TempSetting
        If rs.RecordCount = 0 Then
            rs.Filter = ""
            Cur_UserSet = rs!UserSetID
            UpdateSettingInRS App.Title, "Settings", "UserSet", Trim(Str(Cur_UserSet))
        Else
            Cur_UserSet = TempSetting
        End If
    Else
        Cur_UserSet = rs!UserSetID
        UpdateSettingInRS App.Title, "Settings", "UserSet", Trim(Str(Cur_UserSet))
    End If
   
   
   rs.Close
   Set rs = Nothing
   
   SaveSettingsRS
   CloseSettingsRS
   
  
   bPEOpen = True
   bWellOpen = False
   bDeleteWell = False
           
'x   Load mdiGeois
       
       
   'Set location of the Help File
   'mdiGeois.CommonDialog1.HelpFile = App.Path & "\RWEB-5.CHM"
    
'Debug.Print "Check repl"
'ShowStatus "Check Replication Strategy"
'   CheckReplicationSubscriber

'Debug.Print "Check repl finished"
    
'Debug.Print "WellSelected"
ShowStatus "Initialise Toolbars and Menus"

   mdiGeois.WellSelected (False)
   
ShowStatus "Initialise Query Template Menus"
   mdiGeois.GenerateTemplateMenu

'Debug.Print "WellSelected finished"
        
'   If (TIMEBOMB = True) Then
'        If (IsTimeBombed = True) Then
'            'Program has timebombed
'            ShowStatus ("Trial period has expired.")
'            sMsg = "The trial period for this program has expired." & vbCr & _
'                "Please contact Peter Boothby & Associates Pty Ltd" & vbCr & _
'                "for an updated version." & vbCr & _
'                "Phone   +61 8 9386 4712" & vbCr & _
'                "Fax     +61 8 9386 4328" & vbCr & _
'                "email   pboothby@ozemail.com.au"
'            i = MsgBox(sMsg, vbExclamation + vbOKOnly, sAppName)
'            ShowStatus ("")
'            Goodbye
'            Exit Sub
'        Else
'            'Program is not TimeBombed
'            dExpire = DateAdd("d", DAYLIMIT, StartDate)
'            sMsg = "This Program is Time Limited" & vbCr & _
'                "and will expire on " & dExpire & vbCr & _
'                "You Have " & DateDiff("d", Date, dExpire) & " Day(s) Left.  Enjoy."
'            i = MsgBox(sMsg, vbExclamation + vbOKOnly, sAppName)
'        End If
'    End If
   
    'frmSplash.ZOrder
    Call SetWindowPos(frmSplash.hwnd, HWND_TOPMOST, 0, 0, 0, 0, SWP_NOMOVE Or SWP_NOSIZE)
    bSplashVisible = True
    DoEvents
   
'    TranslucencyInit mdiGeois.hwnd
    'TranslucencyPercent mdiGeois.hWnd, 100
    mdiGeois.Show vbModeless
    
    frmSplash.ZOrder
    DoEvents
'    TranslucencyPercent mdiGeois.hwnd, 50
    
    ShowDBServer
    
    ShowStatus ("")
     
     
   Screen.MousePointer = vbHourglass
   ShowStatus "Loading Wells"
   mdiGeois.mnuFileOpen_Click
   frmSplash.ZOrder
   DoEvents
   
   RefreshLithoDictionary
   
   Screen.MousePointer = vbHourglass
   ShowStatus "Loading Well Sketch"
   mdiGeois.mnuFileViewWellSketch_Click
   frmSplash.ZOrder
   DoEvents
   
   'FadeForm mdiGeois.hWnd, True, True
   'TranslucencyPercent mdiGeois.hWnd, 10
'   TranslucencyTerminate mdiGeois.hwnd
   
   
   Screen.MousePointer = vbHourglass
   
    If bFileGenerationMode Then
        If Len(sSketchFile) > 0 Then
            frmWellSketch.SaveSketchToFile (sSketchFile)
        End If
        If Len(sTimeDepthFile) > 0 Then
            frmTimeDepthChart.SaveGraphToFile (sTimeDepthFile)
        End If
'        If Len(sHornerChartFile) > 0 Then
'            Load frmLoggingSuite
'            frmLoggingSuite.AddHornerChartsToPropertyBag
'            Unload frmLoggingSuite
'
'            'frmWellSketch.SaveSketchToFile (sSketchFile)
'        End If
    End If
   
   
   'RemoveSplashScreen
   Unload frmSplash
   
   
   
   ReleaseObject frmSplash
   bSplashVisible = False

   Screen.MousePointer = vbDefault
   
  ' mdiGeois.mnuWellSecurity.Enabled = True
    
exit_sub:
   RWEB_Close
   mdiGeois.Enabled = True
   mdiGeois.ZOrder
   
   If bUseCrypKey Then
      If objLicense.LicenseType = licNetwork Then
         mdiGeois.TimerPollCrypKey.Enabled = True
      Else
         mdiGeois.TimerPollCrypKey.Enabled = False
      End If
   Else
      mdiGeois.TimerPollCrypKey.Enabled = False
   End If
   ShowStatus ""
    If bFileGenerationMode Then
        Goodbye "File Generation Mode"
        If Right$(sLogPath, 3) = "tmp" Then
            FileSystem.Kill sLogPath
        End If
    End If
   Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, ModuleName, 1
    Resume Next
    End
    
LoginError:
    
    MsgBox Err.Description, vbExclamation, ModuleName, 1
    

End Sub

Public Sub RefreshLithoDictionary()
'dictionary object located in module, and will be loaded when
'the application loaded.
   gIsUseLithograph = PrepareLithoDictionary()
End Sub

Private Function PrepareLithoDictionary() As Boolean
'ARS-20130405
'Lithology
Dim strDictFile As String

'    If IsFormLoaded("frmSplash") Then
'      frmSplash.Hide
'    End If

    Set gObjLithoDict = New LithoDictionary
    
    strDictFile = sLithoDictFile 'App.Path & "\default.ltd"
    If Dir(strDictFile) = "" Then
    
'         If IsFormLoaded("frmSplash") Then
'           frmSplash.Hide
'         End If
         
        Exit Function
    End If
    
    With gObjLithoDict
        .connectionString = cnRweb.connectionString
        PrepareLithoDictionary = .LoadFromFile(strDictFile)
    End With
    
    'prepareLithoDictionary = True
End Function

Sub ParseCommandString()
    Dim sCommand As String
    Dim lStart As Long
    Dim lOfs As Long

    
'Get Command-Line arguments
'---------------------------
    bConfigUnits = False
    'b6AM = False
    bAllowDelete = False
    bShowPublishedDatabases = False
    bAllDataSources = False
    bLoginOps = False
    bUseAppPath = False
    'bUsingSurvey = False
    bUseDMOforReplication = False
    
    sCommand = Command()
    
    'MsgBox sCommand
    
   'LogMode=0 - Source
   'LogMode=1 - EXE
   If App.LogMode = 0 Then
      If InStr(1, sCommand, "/LoginOps", vbTextCompare) > 0 Then
         bLoginOps = True
      End If
      If InStr(1, sCommand, "/LoginGeneral", vbTextCompare) > 0 Then
         bLoginGeneral = True
      End If
   End If
    
   'If InStr(sCommand, "/UseSurvey") > 0 Then
   '   bUsingSurvey = True
   'End If
    
    If InStr(1, sCommand, "/ConfigUnits", vbTextCompare) > 0 Then
        'MsgBox "You can configure units!"
        bConfigUnits = True
    End If
      
    If InStr(1, sCommand, "/AppPath", vbTextCompare) > 0 Then
        bUseAppPath = True
    End If
    
    'If InStr(sCommand, "/6AM") > 0 Then
    '    b6AM = True
    'End If
      
    If InStr(1, sCommand, "/AllowDelete", vbTextCompare) > 0 Then
        bAllowDelete = True
    End If
      
    If InStr(1, sCommand, "/ShowPublish", vbTextCompare) > 0 Then
        bShowPublishedDatabases = True
    End If
      
    If InStr(1, sCommand, "/AllDataSources", vbTextCompare) > 0 Then
        bAllDataSources = True
    End If
      
    If InStr(1, sCommand, "/CrypKey", vbTextCompare) > 0 Then
        bCheckCrypKey = True
    End If
    
    'TODO: Unremark this line to remove license
'    If SkipCrypkey Then
'        bCheckCrypKey = False
'    End If
      
    'bCheckCrypKey = False
    'bCheckCrypKey = True        ' tested by wahyu
      
    'If InStr(sCommand, "/NoLic") > 0 Then
    '    bCheckCrypKey = False
    'End If
      
    sHoleID_Override = GetCommandValue(sCommand, "Hole")
    sSketchFile = GetCommandValue(sCommand, "SketchFile")
    sTimeDepthFile = GetCommandValue(sCommand, "TimeDepthFile")
    'Hmmm Horner is actually a series of charts - how are we going to do that?
    'We are not doing it for now
    'sHornerChartFile = GetCommandValue(sCommand, "HornerChartFile")
    
    If Len(sHoleID_Override) > 0 And Len(sSketchFile) + Len(sTimeDepthFile) + Len(sHornerChartFile) > 0 Then
        bFileGenerationMode = True
        bCheckCrypKey = False
        bLoginOps = True
    End If
        
    If InStr(1, sCommand, "/SubDMO", vbTextCompare) > 0 Then
        bUseDMOforReplication = True
    End If
      
    If InStr(1, sCommand, "/NoDMO", vbTextCompare) > 0 Then
        bNoDMO = True
    End If
         
    If InStr(1, sCommand, "/Qry=", vbTextCompare) > 0 Then
      lStart = InStr(1, sCommand, "/Qry=", vbTextCompare)
      lOfs = InStr(lStart, sCommand, " ", vbTextCompare)
      If lOfs > 0 Then
         gQryDB = Mid$(sCommand, lStart + 5, lOfs - (lStart + 5))
         gQryDB = Trim$(gQryDB)
      Else
         gQryDB = Mid$(sCommand, lStart + 5)
      End If
    End If
    
End Sub

Function GetCommandValue(CommandString As String, ParameterName As String) As String
    Dim ParamString As String
    
    On Error GoTo Error_Hand
    
    ParamString = "/" & Replace(Replace(ParameterName, "/", ""), ":", "") & ":"
    If InStr(1, CommandString, ParamString, vbTextCompare) > 0 Then
        Dim TempStr As String
        Dim StartPos As Integer
        Dim ValueLength As Integer
        
        TempStr = Trim$(Mid$(CommandString, InStr(1, CommandString, ParamString) + Len(ParamString)))
        If Left$(TempStr, 1) = """" Then
            StartPos = 2
            ValueLength = InStr(2, TempStr, """") - 2
        Else
            StartPos = 1
            ValueLength = InStr(1, TempStr, " ")
            If ValueLength = 0 Then
                ValueLength = Len(TempStr)
            End If
        End If
        
        GetCommandValue = Trim$(Mid$(TempStr, StartPos, ValueLength))
    End If

End_Sub:
    Exit Function

Error_Hand:
    Resume End_Sub

End Function


'Abstract   : Login to R-WEB.
Public Function DoLogin(Optional ByVal DefaultUser As String) As String
    
    On Error GoTo ErrorHandler
    
    Dim objFacade As clsSecurityFacade
    Set objFacade = New clsSecurityFacade
    objFacade.Init cnRweb.connectionString
    Set objCurrentUser = objFacade.Login(gUserName)
    Sec_Level = objCurrentUser.SecurityLevel.SecurityLevel
    gUserName = objCurrentUser.User ' LoginUser.User
    gUserID = objCurrentUser.userId ' LoginUser.UserID
    DoLogin = ""
    
    Exit Function
    
ErrorHandler:
    
    If Err.Description = "User login data is corrupted." Then
        MsgBox "Security Exception: " & vbNewLine & _
            "The security settings for user account have been modified by a third party. R-WEB will now close.", _
            vbCritical + vbOKOnly
        End
    Else
        DoLogin = Err.Description
    End If
    
End Function

Private Function SkipCrypkey() As Boolean
   
    SkipCrypkey = False
    
    '//ARS-20120327 - now rweb always use crypkey, we don't use rweb.lic anymore
    Exit Function
    
    If System.IsWindows64Bit() Then
        If modLicenseReader.IsLicenseStillValid() Then
            SkipCrypkey = True
        Else
            '//ARS-TaskR7 - remarked by arnold
            '//because old version of Crypkey doesn't support 64bit Windows,
            '//so close app when .lic file not found
            '//But now Crypkey7 is already support for 64bit Windows,
            '//and therefore, check if there is any valid license on .lic file, if fail, check license using Crypkey7 component
          'End
        End If
    End If
   
End Function

Public Sub Trace(sTraceMsg As String, sModName As String)
Dim sMsg As String

   If Not (objTextStream Is Nothing) Then
      sMsg = sModName & ": " & sTraceMsg
      objTextStream.WriteLine sMsg
   End If
End Sub


Public Sub LogError(err_no As Long, err_desc As String, module_name As String, Optional err_severity As Integer)
Dim Msg As String
  
   If bSplashVisible Then
      Call SetWindowPos(frmSplash.hwnd, HWND_NOTOPMOST, 0, 0, 0, 0, SWP_NOMOVE Or SWP_NOSIZE)
      frmSplash.ZOrder
   End If
   
    If Not IsMissing(err_severity) Then
        Select Case err_severity
            Case 1
                Msg = "Please contact Petroleum Data Systems International Pty Ltd." & vbCrLf & "A fatal error has occurred.  This application will close." _
                    & vbCr & vbCr & "Error " & err_no & " from " & module_name & ": " & err_desc
                MsgBox Msg, vbCritical + vbOKOnly, "Unexpected Error"
            Case Else
                Msg = "Please contact Petroleum Data Systems International Pty Ltd." & vbCrLf & "Error " & err_no & " from " & module_name & ": " & err_desc
                MsgBox Msg, vbOKOnly, "Unexpected Error"
        End Select
    Else
        Msg = "Please contact Petroleum Data Systems International Pty Ltd." & vbCrLf & "Error " & err_no & " from " & module_name & ": " & err_desc
        MsgBox Msg, vbOKOnly, "Unexpected Error"
    End If
    
    'App.LogEvent Now() & " Error: " & err_no & " from " & module_name & ": " & err_desc
    If Not (objTextStream Is Nothing) Then
        Msg = Format$(Now(), "dd-Mmm-yyyy Hh:nn:ss") & " Error: " & err_no & " from " & module_name & ": " & err_desc
        objTextStream.WriteLine Msg
    End If
    
   If bSplashVisible Then
      Call SetWindowPos(frmSplash.hwnd, HWND_TOPMOST, 0, 0, 0, 0, SWP_NOMOVE Or SWP_NOSIZE)
   End If
    
   Screen.MousePointer = vbDefault

  Exit Sub
  
  
End Sub


Public Function LogErrorResult(err_no As Long, err_desc As String, module_name As String, Optional err_severity As Integer) As VbMsgBoxResult
Dim Msg As String
Dim iResult As VbMsgBoxResult

   Msg = "Please contact Petroleum Data Systems International Pty Ltd." & vbCrLf
   
   If bSplashVisible Then
      Call SetWindowPos(frmSplash.hwnd, HWND_NOTOPMOST, 0, 0, 0, 0, SWP_NOMOVE Or SWP_NOSIZE)
      frmSplash.ZOrder
   End If
   
   If Not IsMissing(err_severity) Then
      Select Case err_severity
         Case 1
            Msg = Msg & "A fatal error has occurred.  This application will close." _
               & vbCr & vbCr & "Error " & err_no & " from " & module_name & ": " & err_desc
             iResult = MsgBox(Msg, vbCritical + vbOKCancel, "Unexpected Error")
         Case Else
             Msg = Msg & "Error " & err_no & " from " & module_name & ": " & err_desc
             iResult = MsgBox(Msg, vbOKCancel, "Unexpected Error")
      End Select
   Else
       Msg = Msg & "Error " & err_no & " from " & module_name & ": " & err_desc
       iResult = MsgBox(Msg, vbOKCancel, "Unexpected Error")
   End If
   
   'App.LogEvent Now() & " Error: " & err_no & " from " & module_name & ": " & err_desc
   If Not (objTextStream Is Nothing) Then
       Msg = Format$(Now(), "dd-Mmm-yyyy Hh:nn:ss") & " Error: " & err_no & " from " & module_name & ": " & err_desc
       objTextStream.WriteLine Msg
   End If
    
   If bSplashVisible Then
      Call SetWindowPos(frmSplash.hwnd, HWND_TOPMOST, 0, 0, 0, 0, SWP_NOMOVE Or SWP_NOSIZE)
   End If
    
   Screen.MousePointer = vbDefault

   LogErrorResult = iResult
   Exit Function
  
End Function


Public Function MakeBookmark(index As Long) As Variant

' This support function is used only by the tdbgrid
' support functions. It is not used directly by the
' unbound events. It is a good idea to create a
' MakeBookmark function such that all bookmarks can be
' created in the same way. Thus the method by which
' bookmarks are created is consistent and easy to
' modify. This function creates a bookmark when given
' an array row index.

' Since we have data stored in an array, we will just
' use the array index as our bookmark. We will convert

' it to a string first, using the CStr function.
     
    MakeBookmark = CStr(index)
End Function


Public Sub SetLitho_Dictionary(rsLitho_Dictionary As ADODB.Recordset)
' Fetch lithology and Lithology_Qualifiers, to populate combo boxes
'   Note:-  combo lists hold descriptions;  itemvalues hold Litho_Id codes
'           The database stores codes
'
'   Litho_Type_Id:  38 = rock qualifier;  40 = rock type
'
Dim sSql As String
  
    On Error GoTo err_handler
  
    sSql = "SELECT LD.Long_Desc, LD.Short_Desc, LD.Litho_Id, LD.Litho_Type_Id " _
        & " FROM (LU_Litho_Dictionary LD INNER JOIN LU_LithoType LT ON LD.Litho_Type_Id = LT.Litho_Type_Id " _
        & " AND LD.DataSourceID = LT.DataSourceID) " _
        & " WHERE (LD.Litho_Type_Id=4 OR LD.Litho_Type_Id=38 OR LD.Litho_Type_Id=40 " _
        & " OR LD.Litho_Type_Id=48) " _
        & " AND LD.DataSourceID = " & SqlChar(Cur_DataSource) _
        & " ORDER BY LD.Long_Desc"
        'LD.Litho_Type_Id, LD.Long_Desc"

    Set rsLitho_Dictionary = New ADODB.Recordset
    RWEB_Open
    rsLitho_Dictionary.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
    Set rsLitho_Dictionary.ActiveConnection = Nothing
    RWEB_Close
  
exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, "Main.SetLithoDictionary"
    Resume exit_sub
  
End Sub


Public Sub ShowStatus(sMsg As String)

   On Error Resume Next
   'here
   'MsgBox sMsg
   If Len(sMsg) > 0 Then
      mdiGeois.StatusBar1.Panels("pnlStatus").Text = sMsg
      mdiGeois.StatusBar1.Refresh
   Else
      mdiGeois.StatusBar1.Panels("pnlStatus").Text = sDEFAULTSTATUS
   End If
   
   If IsFormLoaded("frmSplash") Then
      frmSplash.StartupStatus sMsg
   End If
End Sub


Public Function StandardCancelHandler() As Integer
Dim iInt As Integer
Dim sMsg As String
    
    On Error Resume Next
    StandardCancelHandler = 100
    sMsg = "Use File|Exit to close this window"
    iInt = MsgBox(sMsg, vbOKOnly + vbExclamation, "Close not available")

End Function


Public Sub SelectText(TextBox As Object)
    
    On Error Resume Next

    If Len(TextBox.Text) > 0 Then
        TextBox.SelStart = 0
        TextBox.SelLength = Len(TextBox.Text)
    End If

End Sub


'Public Sub CommsReplicate()
'
'On Error GoTo err_handler
'
' Dim dbsWell As DAO.Database
' Dim dbsAuto As DAO.Database
' Dim recPath As DAO.Recordset
'
' Dim strSummary As String
' Dim strReplication As String
' Dim SyncType As String
'
' On Error GoTo err_handler
'
' Screen.MousePointer = vbHourglass
' ShowStatus ("Please wait:  synchronizing database...")
'
'
' CloseDatabases
'
' Set dbsWell = OpenDatabase(sdbpathname, True) 'open exclusively
' Set dbsAuto = OpenDatabase(sDBAutoText, True) 'open exclusively
' Set recPath = dbsAuto.OpenRecordset("SELECT * " _
'                   & "FROM [tblsync] WHERE [Well Sequence] = " _
'                   & Str$(WellID))
'
' strReplication = recPath.Fields("syncpath")
'
' Parse syncpath to deduce direct or indirect synchronization.
' We are looking for a Web URL in the syncpath:-
 'If InStr(strReplication, "http://") > 0 Then
 '  SyncType = "Indirect"
 'Else
 '  SyncType = "Direct"
 'End If
 '
  
' Synchronise databases
 'If SyncType = "Direct" Then
 '  If recPath.Fields("twoway") = True Then
 '    dbsWell.SYNCHRONIZE strReplication, dbRepImpExpChanges
 '  Else
 '    If recPath.Fields("import") = True Then
 '      dbsWell.SYNCHRONIZE strReplication, dbRepImportChanges
 '    Else
 '      dbsWell.SYNCHRONIZE strReplication, dbRepExportChanges
 '    End If
 '  End If
 'Else  'indirect synchronization via web
 '  If recPath.Fields("twoway") = True Then
 '    dbsWell.SYNCHRONIZE strReplication, _
 '      dbRepImpExpChanges Or dbRepSyncInternet
 '  Else
 '    If recPath.Fields("import") = True Then
 '      dbsWell.SYNCHRONIZE strReplication, _
 '        dbRepImportChanges Or dbRepSyncInternet
 '    Else
 '      dbsWell.SYNCHRONIZE strReplication, _
 '        dbRepExportChanges Or dbRepSyncInternet
 '    End If
 '  End If
 'End If
  
'CloseDatabases

'frmReplication3.Hide
'Unload frmReplication3

'MsgBox "Replication Suceeded!", 64
    
'    Screen.MousePointer = vbDefault
'  ShowStatus ("Ready")


'exit_sub:
'  Exit Sub
  
'err_handler:
'  MsgBox "Please contact PDSI.  Error " & Err.Number & " from modMain.CommsReplicate: " & Err.Description, vbOKOnly, "Unexpected Error"
'  App.LogEvent Now() & ":  Error " & Err.Number & " from modMain.CommsReplicate: " & Err.Description
'  Resume exit_sub

'End Sub

'Sub JRO_Replicate()
'On Error GoTo err_handler
'
 ' Dim dbsWell As DAO.Database
'  Dim dbsAuto As DAO.Database
'  Dim recPath As DAO.Recordset
'
'  Dim strSummary As String
'  Dim strReplication As String
'  Dim SyncType As String
'  Dim bTwoWay As Boolean
'  Dim bImport As Boolean
'
'
'  Dim repMaster As JRO.Replica
'  Dim cn_Replica As ADODB.Connection
'  Dim rsConflicts As ADODB.Recordset
'  Dim ssql As String

  
'  Screen.MousePointer = vbHourglass
'  ShowStatus ("Please wait:  synchronizing database...")
   
  
'  Set dbsWell = OpenDatabase(sdbpathname)
'  Set dbsAuto = OpenDatabase(sDBAutoText)
'  Set recPath = dbsAuto.OpenRecordset("SELECT * " _
'                    & "FROM [tblsync] WHERE [Well Sequence] = " _
                    & Str$(WellID))
'
'  strReplication = recPath.Fields("syncpath")

' Parse syncpath to deduce direct or internet synchronization.
'  If InStr(strReplication, "http://") > 0 Then
'    SyncType = "Internet"
'  Else
'    SyncType = "Direct"
'  End If
  
'  bTwoWay = recPath.Fields("twoway")
'  bImport = recPath.Fields("import")
  
'  CloseDatabases
'  Set dbsWell = Nothing
'  Set dbsAuto = Nothing
'  Set recPath = Nothing
'
  
'  Set repMaster = New JRO.Replica
'  repMaster.ActiveConnection = sdbpathname
'  Set cn_Replica = New ADODB.Connection
  
  
' Synchronise databases
'  If SyncType = "Direct" Then
'    cn_Replica.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;" & _
'       "Data Source=" & strReplication & _
'       ";Persist Security Info=False"
'    If bTwoWay Then
'       JRO_Synch repMaster, cn_Replica, strReplication, jrSyncTypeImpExp, jrSyncModeDirect
'    Else
'      If bImport Then
'        JRO_Synch repMaster, cn_Replica, strReplication, jrSyncTypeImport, jrSyncModeDirect
'      Else
'        JRO_Synch repMaster, cn_Replica, strReplication, jrSyncTypeExport, jrSyncModeDirect
'      End If
'    End If
'  Else  'synchronization via web
'    cn_Replica.ConnectionString = "Provider=MS Remote;" & _
'      "Data Source =" & sDataSource & _
'      ";Remote Server=http://sql.pdsint.com.au;" & _
'      "Remote Provider=Microsoft.Jet.OLEDB.4.0"
'    If bTwoWay Then
'      JRO_Synch repMaster, cn_Replica, strReplication, jrSyncTypeImpExp, jrSyncModeInternet
'    Else
'      If bImport Then
'        JRO_Synch repMaster, cn_Replica, strReplication, jrSyncTypeImport, jrSyncModeInternet
'      Else
'        JRO_Synch repMaster, cn_Replica, strReplication, jrSyncTypeExport, jrSyncModeInternet
'      End If
'    End If
'  End If
'
  
  
'  frmReplication3.Hide
'  Unload frmReplication3'



'exit_sub:
'  Screen.MousePointer = vbDefault
'  ShowStatus ("Ready")
'  Exit Sub
  
'err_handler:
'  MsgBox "Please contact PDSI.  Error " & Err.Number & " from modMain.JRO_Replicate: " & Err.Description, vbOKOnly, "Unexpected Error"
'  App.LogEvent Now() & ":  Error " & Err.Number & " from modMain.JRO_Replicate: " & Err.Description
'  Resume exit_sub
'End Sub

'Sub JRO_Synch(repMaster As JRO.Replica, cn_Replica As ADODB.Connection, strReplication As String, _
'  SyncType As Long, SyncMode As Long)
'
'  Dim rsConflicts As ADODB.Recordset
'  Dim ssql As String, msg As String
'  Dim iresp As Long
'
'  Dim fld As field
'  Dim pid As Long
'
'  Dim sql_cmd As String
'  Dim ist As Long, Last As Long
'''
'
'  On Error GoTo err_handler
'
  
 ' repMaster.SYNCHRONIZE strReplication, SyncType, SyncMode
 '
 ' If repMaster.ConflictTables.EOF And repMaster.ConflictTables.BOF Then
 '   MsgBox "Synchronization successful.  No conflicts."
 ''   Set repMaster = Nothing
 '   Set cn_Replica = Nothing
 ' Else
 '   On Error Resume Next
 '   Close #1
  '  On Error GoTo err_handler
 '   Open sConflictPath For Output As #1
  ''  Print #1, Now()
  '  Print #1, "The following records failed to update because of conflicts:-"
  '  Set rsConflicts = New ADODB.Recordset
  '  sql_cmd = ""
  '  Do While Not repMaster.ConflictTables.EOF
  '    Print #1,
  '    Print #1, "Table: " & repMaster.ConflictTables(1)
  '    Print #1, "Record Details:-"
  '    ssql = "select * from [" & repMaster.ConflictTables(1) & "]"
  '
'     generate batch command to clean up server conflict tables
  '    sql_cmd = sql_cmd & "delete * from [" & repMaster.ConflictTables(1) & "];"
  '
  '    rsConflicts.Open ssql, repMaster.ActiveConnection, adOpenKeyset, _
      adLockOptimistic, adCmdText
  '    Do While Not rsConflicts.EOF
  '      For Each fld In rsConflicts.Fields
  '        If fld.Name <> "s_GUID" And _
  '          fld.Name <> "s_Generation" And _
  '          fld.Name <> "s_Lineage" And _
  ''          fld.Name <> "s_ColLineage" And _
   '         fld.Name <> "ConflictRowGuid" Then
   '         Print #1, Left(fld.Name & Space(100), 40), fld.Value
    '      End If
    '    Next
    '    rsConflicts.Delete
    '    rsConflicts.MoveNext
    '  Loop
    '  rsConflicts.Close
    '  On Error Resume Next
    '  repMaster.ConflictTables.MoveNext
    ''  If Err.Number <> 0 Then Exit Do
    'Loop
    '
    'On Error GoTo err_handler
    'Set rsConflicts = Nothing
    'Set repMaster = Nothing
    
   ' cn_Replica.Open
   '' ist = 1
    'Last = 0
   ' Do While ist < Len(sql_cmd)
   '   Last = InStr(ist, sql_cmd, ";")
   '   If Last > 0 Then
   '     ssql = Mid(sql_cmd, ist, Last - ist)
   '     cn_Replica.Execute ssql
   '   End If
   '   ist = Last + 1
   ' Loop''
'
'    Close #1
'    msg = "Conflicts were encountered and resolved automatically. " & vbCr _
'        & "The failed updates have been saved to the following log file: " & vbCr _
'        & sConflictPath & vbCr & vbCr _
'        & "Do you wish to view this log? "
'    iresp = MsgBox(msg, vbQuestion + vbYesNo, "Conflict Message")
'    If iresp = vbYes Then
'    pid = Shell("Notepad.exe " & sConflictPath, vbNormalFocus)
'        If pid <> 0 Then
'            WaitForTermination pid
'        End If
'    End If
'  End If
'
'
'exit_sub:
'  Screen.MousePointer = vbDefault
'  ShowStatus ("Ready")
'  Exit Sub
'
'err_handler:
'  MsgBox "Please contact PDSI.  Error " & Err.Number & " from modMain.JRO_Synch: " & Err.Description, vbOKOnly, "Unexpected Error"
'  App.LogEvent Now() & ":  Error " & Err.Number & " from modMain.JRO_Synch: " & Err.Description
'  Resume Next 'exit_sub'
'
'End Sub


'Format a string value for SQL Server by
'enclosing in single quotes (') and replacing
'any embedded single quotes (') with two single quotes ('')
Public Function SqlChar(ByVal sTxt As String) As String
    
   If cnRweb.Properties("Data Provider") = "Microsoft.Jet.OLEDB.4.0" Then
      If Left$(sTxt, 1) = "{" And Right$(sTxt, 1) = "}" Then
         SqlChar = sTxt
      Else
         SqlChar = "'" & Replace(sTxt, "'", "''") & "'"
      End If
   Else
      SqlChar = "'" & Replace(sTxt, "'", "''") & "'"
   End If
End Function


'Format a string value for SQL Server by
'enclosing in single quotes (') and replacing
'any embedded single quotes (') with two single quotes ('')
Public Function SqlReportChar(ByVal sTxt As String) As String
'   If cnRweb.Properties("Data Provider") = "Microsoft.Jet.OLEDB.4.0" Then
'      If Left$(sTxt, 1) = "{" And Right$(sTxt, 1) = "}" Then
'        sTxt = Replace(sTxt, "{", "")
'        SqlReportChar = "'" & Replace(sTxt, "}", "") & "'"
'      Else
'         SqlReportChar = "'" & Replace(sTxt, "'", "''") & "'"
'      End If
'   Else
      SqlReportChar = "'" & Replace(sTxt, "'", "''") & "'"
'   End If
End Function


'Format a GUID value for SQL Server by
'enclosing in single quotes (') and removing
'any leading & trailing braces {}
Public Function SqlGUID(ByVal sTxt As String) As String
    If cnRweb.Properties("Data Provider") = "Microsoft.Jet.OLEDB.4.0" Then
        SqlGUID = sTxt
    ElseIf InStr(1, UCase(cnRweb.Properties("Data Provider")), "ORA") > 0 Then
        SqlGUID = sTxt
    Else
        sTxt = Replace(sTxt, "'", "''") 'YFC
        sTxt = Replace(sTxt, "{", "")
        SqlGUID = "'" & Replace(sTxt, "}", "") & "'"
    End If
End Function


Public Function GetHoleType(guiHoleId As String) As String
  Dim i As Long
  GetHoleType = "Main"
  For i = 1 To UBound(ParentHoles, 2)
 '  Debug.Print guiHoleId; ParentHoles(3, i), ParentHoles(5, i)
    If guiHoleId = ParentHoles(3, i) Then
      GetHoleType = ParentHoles(5, i)
      Exit For
    End If
  Next
  
End Function

Public Sub UpdateParentHoles()
Dim iHoles As Long, i As Long
Dim sSql As String
Dim rs_RelatedHoles As ADODB.Recordset
Dim cu As PDSIUOM.UOM
Dim fld As ADODB.Field
    
   On Error GoTo 0
   'i = 3 / 0
'Trace "Set cu = New PDSIUOM.UOM", "Main.UpdateParentHoles"
   Set cu = New PDSIUOM.UOM
'Trace "cu.ConnectionString=" & cnRweb.ConnectionString, "Main.UpdateParentHoles"
   cu.connectionString = cnRweb.connectionString
'Trace "cu.Load", "Main.UpdateParentHoles"
   cu.Load cu.connectionString, Cur_DisplayUnit

    'build array to be used for creating parent hole filter
    ShowStatus ("Looking for related holes...")
    RWEB_Open
    iHoles = 0
    ReDim ParentHoles(1 To 5, iHoles)
    sSql = "SELECT HoleID, ParentHoleID, ko_depth, td_drillermd, WellType,Sidetrack From tblSideTrack"
    Set rs_RelatedHoles = New ADODB.Recordset
    rs_RelatedHoles.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
    Set rs_RelatedHoles.ActiveConnection = Nothing
    RWEB_Close
    
    If rs_RelatedHoles.RecordCount > 0 Then
        rs_RelatedHoles.MoveFirst
        If InStr(1, UCase(cnRweb.Properties("Data Provider")), "ORA") > 0 Then
            rs_RelatedHoles.Find "HoleId =" & SqlGUID(Current.Well.HoleID)
        Else
            rs_RelatedHoles.Find "HoleId =" & SqlChar(Current.Well.HoleID)
        End If
        
        Do While True
            If rs_RelatedHoles.EOF Then Exit Do
            
            If Not IsNull(rs_RelatedHoles!ParentHoleID) Then
                iHoles = iHoles + 1
                ReDim Preserve ParentHoles(1 To 5, iHoles)
                ParentHoles(1, iHoles) = rs_RelatedHoles!ParentHoleID & ""
                Set fld = rs_RelatedHoles.Fields("KO_Depth")
                ParentHoles(2, iHoles) = cu.getX("tblSideTrack", fld.Name, fld.value)
                ParentHoles(3, iHoles) = rs_RelatedHoles!HoleID
                Set fld = rs_RelatedHoles.Fields("td_drillermd")
                ParentHoles(4, iHoles) = cu.getX("tblSideTrack", fld.Name, fld.value)
                ParentHoles(5, iHoles) = rs_RelatedHoles!WellType
            '   Debug.Print iHoles; ParentHoles(1, iHoles); ParentHoles(2, iHoles); _
                  ParentHoles(3, iHoles); ParentHoles(5, iHoles)
                rs_RelatedHoles.MoveFirst
                rs_RelatedHoles.Find "HoleID = " & SqlChar(ParentHoles(1, iHoles))
                
                If rs_RelatedHoles.EOF Then Exit Do
                
                'This only occurs if Sidetrack linked to itself
                If rs_RelatedHoles.Fields("ParentHoleID").value = rs_RelatedHoles.Fields("HoleID") Then
                     Exit Do
                End If
            Else
                    Exit Do
            End If
        Loop
        rs_RelatedHoles.Close
        Set rs_RelatedHoles = Nothing
    End If
    
exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, "Main.UpdateParentHoles"
    Resume Next 'exit_sub
    
End Sub


Public Function CreateTempFile(sPrefix As String) As String
Dim sTmpPath As String * 512
Dim sTmpName As String * 576
Dim nRet As Long

    nRet = GetTempPath(512, sTmpPath)
    If (nRet > 0 And nRet < 512) Then
        nRet = GetTempFileName(sTmpPath, sPrefix, 0, sTmpName)
        If nRet <> 0 Then
            CreateTempFile = VBA.Left$(sTmpName, InStr(sTmpName, vbNullChar) - 1)
        End If
    End If
End Function


Public Sub BlobToFile(fld As ADODB.Field, fNAME As String, Optional FieldSize As Long = -1, Optional Threshold As Long = 1048576)
'
' Assumes file does not exist
' Data cannot exceed approx. 2Gb in size
'
Dim f As Long, bData() As Byte, sData As String
    
    If fNAME = "" Then
        fNAME = CreateTempFile("STN")
    End If
    
    f = FreeFile
    Open fNAME For Binary As #f
    Select Case fld.Type
        Case adLongVarBinary
            If FieldSize = -1 Then   ' blob field is of unknown size
                WriteFromUnsizedBinary f, fld
            Else                     ' blob field is of known size
                If FieldSize > Threshold Then   ' very large actual data
                    WriteFromBinary f, fld, FieldSize
                Else                            ' smallish actual data
                    bData = fld.value
                    Put #f, , bData  ' PUT tacks on overhead if use fld.Value
                End If
            End If
        
        Case adLongVarChar, adLongVarWChar
            If FieldSize = -1 Then
                WriteFromUnsizedText f, fld
            Else
                If FieldSize > Threshold Then
                    WriteFromText f, fld, FieldSize
                Else
                    sData = fld.value
                    Put #f, , sData  ' PUT tacks on overhead if use fld.Value
                End If
            End If
    End Select
    Close #f
End Sub


Public Sub UpdateUnitsMenu()
  On Error GoTo err_handler
  
    Select Case Cur_DisplayUnit
        Case "MetricUnits_Id"
            mdiGeois.StatusBar1.Panels("pnlUnits").Text = "Metric Units"
            mdiGeois.mnuMetric.CHECKED = True
            mdiGeois.mnuImperial.CHECKED = False
            mdiGeois.mnuAPI.CHECKED = False
            mdiGeois.mnuCustom.CHECKED = False
        Case "ImperialUnits_Id"
            mdiGeois.StatusBar1.Panels("pnlUnits").Text = "Imperial Units"
            mdiGeois.mnuMetric.CHECKED = False
            mdiGeois.mnuImperial.CHECKED = True
            mdiGeois.mnuAPI.CHECKED = False
            mdiGeois.mnuCustom.CHECKED = False
        Case "API_Units_Id"
            mdiGeois.StatusBar1.Panels("pnlUnits").Text = "API Units"
            mdiGeois.mnuMetric.CHECKED = False
            mdiGeois.mnuImperial.CHECKED = False
            mdiGeois.mnuAPI.CHECKED = True
            mdiGeois.mnuCustom.CHECKED = False
        Case "CustomUnits_Id"
            mdiGeois.StatusBar1.Panels("pnlUnits").Text = "Custom Units"
            mdiGeois.mnuMetric.CHECKED = False
            mdiGeois.mnuImperial.CHECKED = False
            mdiGeois.mnuAPI.CHECKED = False
            mdiGeois.mnuCustom.CHECKED = True
    End Select
    
exit_sub:
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, "Main.UpdateUnitsMenu"
    Resume exit_sub
    
End Sub

Private Sub WriteFromBinary(ByVal f As Long, fld As ADODB.Field, ByVal FieldSize As Long)
Dim Data() As Byte, BytesRead As Long
    Do While FieldSize <> BytesRead
        If FieldSize - BytesRead < BLOCK_SIZE Then
            Data = fld.GetChunk(FieldSize - BLOCK_SIZE)
            BytesRead = FieldSize
        Else
            Data = fld.GetChunk(BLOCK_SIZE)
            BytesRead = BytesRead + BLOCK_SIZE
        End If
        Put #f, , Data
    Loop
End Sub


Private Sub WriteFromUnsizedBinary(ByVal f As Long, fld As ADODB.Field)
Dim Data() As Byte, temp As Variant
  
    Do
        temp = fld.GetChunk(BLOCK_SIZE)
        If IsNull(temp) Then Exit Do
        Data = temp
        Put #f, , Data
    Loop While LenB(temp) = BLOCK_SIZE
End Sub


Private Sub WriteFromText(ByVal f As Long, fld As ADODB.Field, ByVal FieldSize As Long)
Dim Data As String, CharsRead As Long
  
    Do While FieldSize <> CharsRead
        If FieldSize - CharsRead < BLOCK_SIZE Then
            Data = fld.GetChunk(FieldSize - BLOCK_SIZE)
            CharsRead = FieldSize
        Else
            Data = fld.GetChunk(BLOCK_SIZE)
            CharsRead = CharsRead + BLOCK_SIZE
        End If
        Put #f, , Data
    Loop
End Sub


Private Sub WriteFromUnsizedText(ByVal f As Long, fld As ADODB.Field)
Dim Data As String, temp As Variant

    Do
        temp = fld.GetChunk(BLOCK_SIZE)
        If IsNull(temp) Then Exit Do
        Data = temp
        Put #f, , Data
    Loop While Len(temp) = BLOCK_SIZE
End Sub


Public Sub FileToBlob(ByVal fNAME As String, fld As ADODB.Field, Optional Threshold As Long = 1048576)
' Assumes file exists
' Assumes calling routine does the UPDATE
' File cannot exceed approx. 2Gb in size
Dim f As Long, Data() As Byte, FileSize As Long
    
    f = FreeFile
    Open fNAME For Binary As #f
    FileSize = LOF(f)
    Select Case fld.Type
        Case adLongVarBinary
            If FileSize > Threshold Then
                ReadToBinary f, fld, FileSize
            Else
                Data = InputB(FileSize, f)
                fld.value = Data
            End If
        
        Case adLongVarChar, adLongVarWChar
            If FileSize > Threshold Then
                ReadToText f, fld, FileSize
            Else
                fld.value = Input(FileSize, f)
            End If
    End Select
    
    Close #f
End Sub


Private Sub ReadToBinary(ByVal f As Long, fld As ADODB.Field, ByVal FileSize As Long)
Dim Data() As Byte, BytesRead As Long
    Do While FileSize <> BytesRead
        If FileSize - BytesRead < BLOCK_SIZE Then
            Data = InputB(FileSize - BytesRead, f)
            BytesRead = FileSize
        Else
            Data = InputB(BLOCK_SIZE, f)
            BytesRead = BytesRead + BLOCK_SIZE
        End If
        fld.AppendChunk Data
    Loop
End Sub


Private Sub ReadToText(ByVal f As Long, fld As ADODB.Field, ByVal FileSize As Long)
Dim Data As String, CharsRead As Long
  
    Do While FileSize <> CharsRead
        If FileSize - CharsRead < BLOCK_SIZE Then
            Data = Input(FileSize - CharsRead, f)
            CharsRead = FileSize
        Else
            Data = Input(BLOCK_SIZE, f)
            CharsRead = CharsRead + BLOCK_SIZE
        End If
        fld.AppendChunk Data
    Loop
End Sub


Public Sub InitGridCombo(dbGrid As Object)
Dim objColumn As TrueDBGrid80.Column
Dim viColumn As TrueDBGrid80.ValueItems
    
    With dbGrid
        .ColumnHeaders = False
        .AllowColMove = False
        .AllowColSelect = False
        .AllowRowSizing = False
        
        .TabAction = dbgControlNavigation
        
        'Setup read-write security
        .AllowAddNew = False
        .AllowDelete = False 'bWriteOK
        .AllowUpdate = bWriteOK
        
        Do While .Columns.Count > 0 '1
            .Columns.Remove 0 '1
        Loop
        Set objColumn = .Columns.Add(.Columns.Count)
        
        objColumn.Visible = True
        objColumn.Locked = False 'Not .Visible
        objColumn.AllowSizing = False
        
        .Splits(0).ScrollBars = dbgNone
        .RowHeight = .Height - (Screen.TwipsPerPixelY * 3)
        .Columns(0).Width = .Width - (Screen.TwipsPerPixelX * 3)
        .RecordSelectors = False
        
        .Columns(0).DropDownList = True
        Set viColumn = .Columns(0).ValueItems
        
        viColumn.Presentation = dbgComboBox
        viColumn.Translate = True
        viColumn.MaxComboItems = 10
        viColumn.Clear
    
        .ScrollBars = dbgNone
    End With

End Sub


Public Sub RWEB_Open()
    If cnRweb.State <> adStateOpen Then
        cnRweb.open
    End If
End Sub


Public Sub RWEB_Close()
On Error Resume Next
    If cnRweb.State <> adStateClosed Then
        cnRweb.Close
    End If
End Sub


Public Sub ReleaseObject(obj)
   If Not (obj Is Nothing) Then
'      If StrComp(TypeName(obj), "Recordset", vbTextCompare) = 0 Then
'         If obj.State <> adStateClosed Then
'            obj.Close
'         End If
'      End If
      Set obj = Nothing
   End If
End Sub


Public Sub CloseObject(obj)
   If Not (obj Is Nothing) Then
      
      If StrComp(TypeName(obj), "Recordset", vbTextCompare) = 0 Then
         If obj.State <> adStateClosed Then
            obj.Close
         End If
      ElseIf StrComp(TypeName(obj), "Connection", vbTextCompare) = 0 Then
         If obj.State <> adStateClosed Then
            obj.Close
         End If
      End If
   
   End If
End Sub

Public Function ParsePath(strPath As String, _
                   lngPart As Long) As String

   ' This procedure takes a file path and returns
   ' the path (everything but the file name), the drive letter,
   ' or the file extension,
   ' depending on which constant was passed in.
   
   Dim lngPos            As Long
   Dim strPart           As String
   Dim blnIncludesFile   As Boolean
   
   ' Check that this is a file path.
   ' Find the last path separator.
   lngPos = InStrRev(strPath, "\")
   ' Determine whether portion of string after last backslash
   ' contains a period.
   blnIncludesFile = InStrRev(strPath, ".") > lngPos
   
   If lngPos > 0 Then
      Select Case lngPart
         ' Return file name.
         Case FILE_ONLY
            If blnIncludesFile Then
               strPart = Right$(strPath, Len(strPath) - lngPos)
            Else
               strPart = ""
            End If
         ' Return path.
         Case PATH_ONLY
            If blnIncludesFile Then
               strPart = Left$(strPath, lngPos)
            Else
               strPart = strPath
            End If
         ' Return drive.
         Case DRIVE_ONLY
            strPart = Left$(strPath, 3)
         ' Return file extension.
         Case FILEEXT_ONLY
            If blnIncludesFile Then
               ' Take three characters after period.
               strPart = Mid(strPath, InStrRev(strPath, ".") + 1, 3)
            Else
               strPart = ""
            End If
         Case Else
            strPart = ""
      End Select
   End If
   ParsePath = strPart

ParsePath_End:
   Exit Function
End Function



Public Sub ShowDBServer()
Dim sDatabase As String
Dim sServer As String
    
    With mdiGeois.StatusBar1
        If Not (cnRweb Is Nothing) Then
            If cnRweb.Properties("Data Provider") = "Microsoft.Jet.OLEDB.4.0" Then
              sServer = "Access"
              sDatabase = ParsePath(cnRweb.Properties("Data Source"), FILE_ONLY)
            Else
              RWEB_Open
              Dim rsX As New ADODB.Recordset
              Dim ServerDBVersion As String
              rsX.open "SELECT SERVERPROPERTY('productversion'), SERVERPROPERTY ('productlevel'), SERVERPROPERTY ('edition')", cnRweb, adOpenStatic, adLockReadOnly, adCmdText
              If rsX.State <> adStateClosed Then
                 If Not rsX.EOF Then
                    ServerDBVersion = rsX.Fields(0) & " " & rsX.Fields(1) & " " & rsX.Fields(2)
                 End If
              End If
              RWEB_Close
              sServer = cnRweb.Properties("Data Source") & " (" & ServerDBVersion & ")"
              sDatabase = cnRweb.Properties("Initial Catalog")
            End If
            .Panels("pnlServer").Text = sServer
            .Panels("pnlDatabase").Text = sDatabase
        End If
    End With
    
End Sub

Public Sub RefreshToolbarAndMenuPermissions()
    
    mdiGeois.ManageMenuPermission
    mdiGeois.ManageToolbarPermission
    
End Sub

Sub NavDeleteForeignKey(ByVal sTableName As String, ByVal RefColVal As String, Optional ByVal iLevel = 0, Optional ByVal bNoDel = True, Optional ByVal bDelMe = True) ', ByVal sRootKey As String)
Dim sRefTable As String, sRefCol As String
Dim FKTable As String, FKCol As String
Dim rs As ADODB.Recordset
Dim sSql As String
Dim sTxt As String
Dim rsData As ADODB.Recordset
Dim sKeyField As String
Dim sItemKey As String
Dim sItemTxt As String
Dim sDelTxt As String
Dim iFieldType As Long

    On Error GoTo err_handler
    
    If iLevel = 0 Then
        lNavErrNo = 0
        sNavErrSrc = ""
        sNavErrDesc = ""
        sNavErrHelpFile = ""
        lNavErrCtx = 0
    End If
    
    RWEB_Open
    
    sSql = "SELECT pt.name,fkt.name,ptc.name,fktc.name " _
        & " FROM sysobjects pt,sysforeignkeys fk,sysobjects fkt,syscolumns ptc,syscolumns fktc " _
        & " WHERE pt.id = fk.rkeyid " _
        & " AND fkt.id=fk.fkeyid " _
        & " AND (ptc.id=fk.rkeyid AND ptc.colid=fk.rkey) " _
        & " AND (fktc.id=fk.fkeyid AND fktc.colid=fk.fkey) " _
        & " AND pt.name = " & SqlChar(sTableName)

    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    rs.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
    Set rs.ActiveConnection = Nothing
    
    Do While Not rs.EOF
        
        FKTable = rs.Fields(1).value
        FKCol = rs.Fields(3).value
        
        If FKTable = "Well_Planning" Then
         Dim strTest As String
         strTest = FKTable
        End If
        
        If RefColVal <> "" Then
        
            sSql = "SELECT c.Name,c.type " _
                & " FROM sysindexes i, sysobjects o, syscolumns c " _
                & " WHERE o.Name = " & SqlChar(FKTable) _
                & " AND (i.status & 0x800) = 0x800 " _
                & " AND o.ID = i.ID " _
                & " AND o.ID = c.ID " _
                & " AND c.Name=index_col (o.Name, i.IndID, 1)"
            Set rsData = New ADODB.Recordset
            rsData.CursorLocation = adUseClient
            rsData.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
            Set rsData.ActiveConnection = Nothing
            If Not rsData.EOF Then
                sKeyField = rsData.Fields(0).value
                iFieldType = rsData.Fields(1).value
                
                sSql = "SELECT " & sKeyField & " FROM " & FKTable & " WHERE " & FKCol & " = "
                If (iFieldType = 35) Or (iFieldType = 36) Or (iFieldType = 37) Or (iFieldType = 39) Or (iFieldType = 47) Then
                    sSql = sSql & SqlChar(RefColVal)
                Else
                    sSql = sSql & RefColVal
                End If
                
                Set rsData = New ADODB.Recordset
                If StrComp(FKTable, "tblMLData", vbTextCompare) <> 0 And (StrComp(FKTable, "tblMLGasData", vbTextCompare) <> 0) Then
                  rsData.CursorLocation = adUseClient
                  rsData.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
                  Set rsData.ActiveConnection = Nothing
                Else
                  sSql = "DELETE FROM " & FKTable & " WHERE " & FKCol & " = "
                  If (iFieldType = 35) Or (iFieldType = 36) Or (iFieldType = 37) Or (iFieldType = 39) Or (iFieldType = 47) Then
                      sSql = sSql & SqlChar(RefColVal)
                  Else
                      sSql = sSql & RefColVal
                  End If
                    If bNoDel = 1 Then
                        sNavText = sNavText & vbCrLf & sSql
                    Else
                        cnRweb.Execute sSql
                    End If
                End If
                If rsData.State <> adStateClosed Then
                  Do While Not rsData.EOF
                    
                    NavDeleteForeignKey FKTable, rsData.Fields(0).value, iLevel + 1, bNoDel, bDelMe ', sItemKey
                    
                    sDelTxt = "DELETE FROM " & FKTable & " WHERE " & sKeyField & "="
                    If (iFieldType = 35) Or (iFieldType = 36) Or (iFieldType = 37) Or (iFieldType = 39) Or (iFieldType = 47) Then
                        sDelTxt = sDelTxt & SqlChar(rsData.Fields(0).value)
                    Else
                        sDelTxt = sDelTxt & rsData.Fields(0).value
                    End If
                    
                    If bNoDel = 1 Then
                        sNavText = sNavText & vbCrLf & sDelTxt
                    Else
                        cnRweb.Execute sDelTxt
                    End If
                    
                    rsData.MoveNext
                  Loop
                End If
            End If
        
        End If

        rs.MoveNext
    Loop
    
    If iLevel = 0 Then
        If bDelMe = True Then
            sSql = "SELECT c.Name, c.type " _
                & " FROM sysindexes i, sysobjects o, syscolumns c " _
                & " WHERE o.Name = " & SqlChar(sTableName) _
                & " AND (i.status & 0x800) = 0x800 " _
                & " AND o.ID = i.ID " _
                & " AND o.ID = c.ID " _
                & " AND c.Name=index_col (o.Name, i.IndID, 1)"
            Set rsData = New ADODB.Recordset
            rsData.CursorLocation = adUseClient
            rsData.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
            Set rsData.ActiveConnection = Nothing
            If Not rsData.EOF Then
                sKeyField = rsData.Fields(0).value
                iFieldType = rsData.Fields(1).value
                sDelTxt = "DELETE FROM " & sTableName & " WHERE " & sKeyField & "="
                If (iFieldType = 35) Or (iFieldType = 36) Or (iFieldType = 37) Or (iFieldType = 39) Or (iFieldType = 47) Then
                    sDelTxt = sDelTxt & SqlChar(RefColVal)
                Else
                    sDelTxt = sDelTxt & RefColVal
                End If
                If bNoDel = 1 Then
                    sNavText = sNavText & vbCrLf & sDelTxt
                Else
                    cnRweb.Execute sDelTxt
                End If
            End If
        End If
    End If
    
    If Not (rs Is Nothing) Then
        Set rs = Nothing
    End If
    
exit_sub:
    ReleaseObject rsData
    ReleaseObject rs
    Exit Sub

err_handler:
    lNavErrNo = Err.Number
    sNavErrSrc = Err.Source
    sNavErrDesc = Err.Description
    sNavErrHelpFile = Err.HelpFile
    lNavErrCtx = Err.HelpContext

    ReleaseObject rsData
    ReleaseObject rs
    If iLevel = 0 Then
        Err.Raise lNavErrNo, sNavErrSrc, sNavErrDesc, sNavErrHelpFile, lNavErrCtx
    End If
    Resume exit_sub

End Sub


Function ReferenceMe(ByVal sTableName As String, ByVal RefColVal As String) As Boolean
Dim sRefTable As String, sRefCol As String
Dim FKTable As String, FKCol As String
Dim rs As ADODB.Recordset
Dim sSql As String
Dim sTxt As String
Dim rsData As ADODB.Recordset
Dim sKeyField As String
Dim sItemKey As String
Dim sItemTxt As String
Dim iFieldType As Long
Dim bReferenceFound As Boolean

Dim oKey As ADOX.Key
Dim oCat As ADOX.Catalog
Dim oTable As ADOX.Table

   On Error GoTo err_handler
    
   Screen.MousePointer = vbHourglass
    
   bReferenceFound = False
   
   RWEB_Open
   
   If InStr(1, UCase(cnRweb.connectionString), "JET.OLEDB") <> 0 Then
   
      Set oCat = New ADOX.Catalog
      oCat.ActiveConnection = cnRweb.connectionString
      For Each oTable In oCat.Tables
         For Each oKey In oTable.Keys
            If oKey.Type = adKeyForeign Then
               If oKey.RelatedTable = sTableName Then
                  sSql = "SELECT * FROM " & oTable.Name & " WHERE " & oKey.Columns(0).Name & "=" & SqlChar(RefColVal)
               
                  Set rsData = New ADODB.Recordset
                  rsData.CursorLocation = adUseClient
                  rsData.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
                  Set rsData.ActiveConnection = Nothing
                  If Not rsData.EOF Then
                     
                     bReferenceFound = True
                     Exit For
                  End If
               End If   'If oKey.RelatedTable = sTableName Then
            End If   'If oKey.Type = adKeyForeign Then
         Next  'For Each oKey In oTable.Keys
         
         If bReferenceFound Then Exit For
      Next
      
      GoTo exit_sub
   End If
   
   'If bReferenceFound Then
   '   GoTo exit_sub
   'End If
   
   sSql = "SELECT pt.name,fkt.name,ptc.name,fktc.name " _
      & " FROM sysobjects pt,sysforeignkeys fk,sysobjects fkt,syscolumns ptc,syscolumns fktc " _
      & " WHERE pt.id = fk.rkeyid " _
      & " AND fkt.id=fk.fkeyid " _
      & " AND (ptc.id=fk.rkeyid AND ptc.colid=fk.rkey) " _
      & " AND (fktc.id=fk.fkeyid AND fktc.colid=fk.fkey) " _
      & " AND pt.name = " & SqlChar(sTableName)

   Set rs = New ADODB.Recordset
   rs.CursorLocation = adUseClient
   rs.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   
   Do While Not rs.EOF
        
      FKTable = rs.Fields(1).value
      FKCol = rs.Fields(3).value
        
      If RefColVal <> "" Then
        
         sSql = "SELECT c.Name,c.type " _
            & " FROM sysindexes i, sysobjects o, syscolumns c " _
            & " WHERE o.Name = " & SqlChar(FKTable) _
            & " AND (i.status & 0x800) = 0x800 " _
            & " AND o.ID = i.ID " _
            & " AND o.ID = c.ID " _
            & " AND c.Name=index_col (o.Name, i.IndID, 1)"
         Set rsData = New ADODB.Recordset
         rsData.CursorLocation = adUseClient
         rsData.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
         Set rsData.ActiveConnection = Nothing
         If Not rsData.EOF Then
            sKeyField = rsData.Fields(0).value
            iFieldType = rsData.Fields(1).value
            
            sSql = "SELECT " & sKeyField & " FROM " & FKTable & " WHERE " & FKCol & " = "
            If (iFieldType = 35) Or (iFieldType = 36) Or (iFieldType = 37) Or (iFieldType = 39) Or (iFieldType = 47) Then
               sSql = sSql & SqlChar(RefColVal)
            Else
               sSql = sSql & RefColVal
            End If
            
            Set rsData = New ADODB.Recordset
            rsData.CursorLocation = adUseClient
            rsData.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
            Set rsData.ActiveConnection = Nothing
            If Not rsData.EOF Then
               bReferenceFound = True
               Exit Do
            End If
         End If
        
      End If

      rs.MoveNext
   Loop
    
exit_sub:
   ReleaseObject rsData
   ReleaseObject rs
   ReferenceMe = bReferenceFound
   Screen.MousePointer = vbDefault
   Exit Function

err_handler:
   LogError Err.Number, Err.Description, "modMain.ReferenceMe"
   Resume exit_sub

End Function


Public Sub GetWellElevationCode(ByVal szWellID As String)
Dim ors As ADODB.Recordset
Dim sSql As String

   On Error GoTo exit_sub
   
   Current.Well.ElevationCode = "SS"
   sSql = "SELECT Elevation_Code "
   sSql = sSql & " FROM Well_Table, LU_Well_Elevations"
   sSql = sSql & " WHERE Well_Table.WEAuto = LU_Well_Elevations.WEAuto"
   sSql = sSql & " AND Seq=" & SqlChar(szWellID)
   Set ors = New ADODB.Recordset
   RWEB_Open
   ors.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set ors.ActiveConnection = Nothing
   RWEB_Close
   If ors.State = adStateOpen Then
      If Not ors.EOF Then
         If Not IsNull(ors.Fields("Elevation_Code").value) Then
            Current.Well.ElevationCode = ors.Fields("Elevation_Code").value
         End If
      End If
   End If
   ReleaseObject ors
   
exit_sub:
   ReleaseObject ors
   RWEB_Close
End Sub


Public Sub ShowWellPanel()
    
     GetWellElevationCode Current.Well.ID
     
    If Current.Well.HoleID = "" Then
        Call mdiGeois.WellSelected(False)
        Exit Sub
    End If
        
    mdiGeois.rsWell.Filter = "Hole_ID=" & SqlChar(Current.Well.HoleID)
    
    RWEB_Open
    Set mdiGeois.rsWell.ActiveConnection = cnRweb
    If mdiGeois.rsWell.State <> adStateClosed Then
        mdiGeois.rsWell.Close
    End If
    mdiGeois.rsWell.open
    Set mdiGeois.rsWell.ActiveConnection = Nothing
    RWEB_Close
    If Not mdiGeois.rsWell.EOF Then
        Current.Well.Name = mdiGeois.rsWell.Fields("WellName")
        If mdiGeois.rsWell.Fields("Type") Then
            Current.Well.Name = Current.Well.Name & " " & mdiGeois.rsWell.Fields("Hole")
        Else
            If UCase(mdiGeois.rsWell!Hole) <> "MAIN" Then
               Current.Well.Name = Current.Well.Name & " " & mdiGeois.rsWell!Hole
            End If
        End If
        Current.Well.Type = mdiGeois.rsWell.Fields("Hole").value & ""
        mdiGeois.StatusBar1.Panels("pnlWell").Text = Current.Well.Name
    Else
        Call mdiGeois.WellSelected(False)
        'mdiGeois.StatusBar1.Panels("pnlWell").Text = "No well selected"
    End If
    
    mdiGeois.rsWell.Filter = ""
End Sub


Public Sub InitControls(aFrm As VB.Form)
Dim aCtrl As VB.Control
    On Error Resume Next
    For Each aCtrl In aFrm.Controls
        aCtrl.DataChanged = False
    Next
End Sub

Public Sub ControlsChanged(aFrm As VB.Form, ByVal bChanged As Boolean)
Dim aCtrl As VB.Control


' NOTE: You cant set TDBGrid to false without losing ALL current row values!

  On Error Resume Next 'GoTo err_handler
    
  For Each aCtrl In aFrm.Controls
      
    Select Case TypeName(aCtrl)
            
        Case "Calendar", "CheckBox", "ComboBox", "DTPicker", "Label", _
             "MaskEdBox", "RichTextBox", "TextBox"
              
              aCtrl.DataChanged = bChanged
              
        Case Else
              '
      End Select
      
      If Err.Number <> 0 Then
      '  Debug.Print aCtrl.Name, TypeName(aCtrl), Err.Number
        Err.Clear
      Else
      '  Debug.Print aCtrl.Name, TypeName(aCtrl)
      End If
      
    Next
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, "modMain.ControlsChanged"
  Resume exit_sub
  
End Sub


Public Function RunShellExecute(sTopic As String, _
                           sFile As Variant, _
                           sParams As Variant, _
                           sDirectory As Variant, _
                           nShowCmd As Long) As Boolean

   Dim hWndDesk As Long
   Dim success As Long
  
    On Error GoTo err_handler
Dim sVar As String
Dim lVar As Long
Dim sNewFile As String
Dim lErrCode As Long
Dim sShare As String

   RunShellExecute = False
  
  'get the active window handle
  'default for error messages
   hWndDesk = GetActiveWindow()
  
  'execute the passed operation
   success = ShellExecute(hWndDesk, sTopic, sFile, sParams, sDirectory, nShowCmd)
    
    If success = 2 Then 'File Not found
        If Left$(sFile, 2) = "\\" Then
            sNewFile = Mid(sFile, 3)
                
            sVar = String$(255, 0) 'computerName
            lVar = Len(sVar) 'lComputerName
            lErrCode = GetComputerName(sVar, lVar)
            If lErrCode <> 1 Then
                'Unable to find computer network name or networked drive path
                Exit Function
            End If
            
            
            sVar = Trim(Left$(sVar, InStr(sVar, vbNullChar) - 1))
            If InStr(1, sNewFile, sVar) = 1 Then
                sNewFile = Mid$(sNewFile, Len(sVar) + 2)
                
                lVar = InStr(1, sNewFile, "\")
                If lVar > 0 Then
                    sShare = Left$(sNewFile, lVar - 1)
                    sNewFile = Mid$(sNewFile, lVar)
Dim sRootKey As String
Dim hKey As Long
Dim bExitFlag As Boolean
Dim szValue As String
Dim szValueName As String
Dim cchValueName As Long
Dim dwValueType As Long
Dim dwValueSize As Long
Dim i As Double
Dim bFirstLoop As Boolean
Dim stPath As String
Dim sRet As String
Dim sLocalPath As String
Dim bRet As Boolean

                    sLocalPath = ""

                    sRootKey = "SYSTEM\CurrentControlSet\Services\LanmanServer\Shares"
                    lVar = RegOpenKey(HKEY_LOCAL_MACHINE, sRootKey, hKey)
                    If lVar <> 0 Then
                        Exit Function
                    
                    End If
                    
                    bFirstLoop = True
                    bExitFlag = False
                    Do Until bExitFlag
                        szValueName = String$(1024, 0)
                        cchValueName = Len(szValueName)
                        szValue = String$(500, 0)
                        dwValueSize = Len(szValue)
                        
                        lVar = RegEnumValue(hKey, i#, szValueName, cchValueName, 0, dwValueType, szValue, dwValueSize)
                        If lVar <> 0 Then
                            If Not bFirstLoop Then
                                bExitFlag = True
                            Else
                                i = -1
                                bFirstLoop = False
                            End If
                        Else
                            If UCase(Left$(szValueName, cchValueName)) = UCase(sShare) Then
                                sLocalPath = GetPath(szValue)
                                bRet = True
                                bExitFlag = True
                            End If
                            
                            i = i + 1
                        End If
                    Loop
                    
                    If sLocalPath <> "" Then
                        sLocalPath = sLocalPath & sNewFile
                        'execute the passed operation
                         success = ShellExecute(hWndDesk, sTopic, sLocalPath, sParams, sDirectory, nShowCmd)
                    End If
                End If
            End If
        End If
    End If
  
  'This is optional. Uncomment the three lines
  'below to have the "Open With.." dialog appear
  'when the ShellExecute API call fails
  If success = SE_ERR_NOASSOC Then
     Call Shell("rundll32.exe shell32.dll,OpenAs_RunDLL " & sFile, vbNormalFocus)
     RunShellExecute = True
  Else
     If success > SE_ERR_MAX Then RunShellExecute = True
  End If
  
exit_function:
    Exit Function
    
err_handler:
    LogError Err.Number, Err.Description, "modMain.RunShellExecute"
    Resume exit_function
End Function



Function GetFilesInfo(ByVal Path As String, Optional ByVal IncludeDirs As Boolean) As Variant()

' Returns a bi-dimensional variant array containing the files (or directories)
' located in the specified path
'
' the format of the returned array is as follows
'   arr(0,n) = the name of the N-th file (String)
'   arr(1,n) = file length (Double)
'   arr(2,n) = creation time (Date)
'   arr(3,n) = last access time (Date)
'   arr(4,n) = last write time (Date)
'   arr(5,n) = attributes (string)
'           can contain one or more of the following characters
'           (A)rchive, (R)eadonly, (S)ystem, (H)idden, (C)ompressed, (T)emporary
'   arr(6,n) = short 8.3 filename (string)
'
' the Path argument can contain wildcards, e.g. "C:\*.doc")
    Dim lRet As Long
    Dim handle As Long
    Dim FindData As WIN32_FIND_DATA
    Dim FileName As String
    Dim FileCount As Long
    Dim ok As Boolean
    Dim tmpCurrency As Currency
    Dim attributes As String
    Dim ft As FILETIME
    Dim st As SYSTEMTIME
    
    ReDim res(7, 0) As Variant
    
    ' start the searching, exit if no file matches the spec
    handle = FindFirstFile(Path, FindData)
    If handle < 0 Then
        GetFilesInfo = res()
        Exit Function
    End If
        
    Do
        ' get this entry's name
        FileName = Left$(FindData.cFileName, InStr(FindData.cFileName, _
            vbNullChar) - 1)
        
        If (FindData.dwFileAttributes And vbDirectory) = 0 Then
            ' this is a file
            ok = Not IncludeDirs
        ElseIf FileName <> "." And FileName <> ".." Then
            ' this is a directory, but not a ./.. entry
            ok = IncludeDirs
        Else
            ' this is a ./.. entry
            ok = False
        End If
            
        If ok Then
            ' add this entry to the result
            FileCount = FileCount + 1
            If FileCount > UBound(res, 2) Then
                ' make room in the array if necessary
                ReDim Preserve res(7, FileCount + 100) As Variant
            End If
            ' move data into the array
            res(0, FileCount) = FileName
            ' get the size as a currency value and convert to a double
            CopyMemory tmpCurrency, FindData.nFileSizeLow, 4
            CopyMemory ByVal VarPtr(tmpCurrency) + 4, FindData.nFileSizeHigh, 4
            res(1, FileCount) = CDbl(tmpCurrency) * 10000#
            ' convert creation time
            FileTimeToLocalFileTime FindData.ftCreationTime, ft
            FileTimeToSystemTime ft, st
            res(2, FileCount) = DateSerial(st.wYear, st.wMonth, _
                st.wDay) + TimeSerial(st.wHour, st.wMinute, _
                st.wSecond) + (st.wMilliseconds / 86400000)
            ' convert last access time
            FileTimeToLocalFileTime FindData.ftLastAccessTime, ft
            FileTimeToSystemTime ft, st
            res(3, FileCount) = DateSerial(st.wYear, st.wMonth, _
                st.wDay) + TimeSerial(st.wHour, st.wMinute, _
                st.wSecond) + (st.wMilliseconds / 86400000)
            ' convert last write time
            FileTimeToLocalFileTime FindData.ftLastWriteTime, ft
            FileTimeToSystemTime ft, st
            res(4, FileCount) = DateSerial(st.wYear, st.wMonth, _
                st.wDay) + TimeSerial(st.wHour, st.wMinute, _
                st.wSecond) + (st.wMilliseconds / 86400000)
            ' convert attributes into a readable string
            attributes = Space$(6)
            If FindData.dwFileAttributes And vbArchive Then Mid$(attributes, 1, _
                1) = "A"
            If FindData.dwFileAttributes And vbReadOnly Then Mid$(attributes, 2, _
                1) = "R"
            If FindData.dwFileAttributes And vbHidden Then Mid$(attributes, 3, _
                1) = "H"
            If FindData.dwFileAttributes And vbSystem Then Mid$(attributes, 4, _
                1) = "S"
            If FindData.dwFileAttributes And FILE_ATTRIBUTE_COMPRESSED Then _
                Mid$(attributes, 5, 1) = "C"
            If FindData.dwFileAttributes And FILE_ATTRIBUTE_TEMPORARY Then Mid$ _
                (attributes, 6, 1) = "T"
            res(5, FileCount) = attributes
            ' get short 8.3 filename
            res(6, FileCount) = Left$(FindData.cAlternate, _
                InStr(FindData.cAlternate, vbNullChar) - 1)
            res(7, FileCount) = GetFileDescription(FileName)
        End If
        ' read the next file, returns zero when there are no more files
        lRet = FindNextFile(handle, FindData)
    Loop While lRet

    ' stop enumeration
    FindClose handle
    
    ' discard unused array items and return to caller
    ReDim Preserve res(7, 0 To FileCount) As Variant
    GetFilesInfo = res
End Function

Function GetFileDescription(ByVal sPath As String) As String
' Returns the description of the specified file/folder
'  (for example "Folder", "Executable file", "Bmp Image" and so on)
    
    Const SHGFI_TYPENAME = &H400
    
    Dim FInfo As SHFILEINFO
    
    ' retrieve the item's attributes
    SHGetFileInfo sPath, 0, FInfo, Len(FInfo), SHGFI_TYPENAME
    ' read the szTypeName field
    GetFileDescription = Left$(FInfo.szTypeName, InStr(FInfo.szTypeName & _
        vbNullChar, vbNullChar) - 1)
End Function



Public Function GetUNCName(OldPathName As String, newPathName As String) As Boolean
' Converts a reference to a file in the standard Windows
' format (e.g. "H:\ServerDir\Filename.ext") in the corresponding UNC
' format (e.g. "\\ServerName\ExportedDir\ServerDir\FileName.txt")
'
' It turns to be very useful when a program running on a workstation
' has to pass a file reference to another app running on another workstation
' or when the file reference should be stored in a database for use from
' every application on the network.
'
'0 on success
'1, 2, 4 -  Given Path is not a network drive or is not a shared local drive.
'

    Dim os As OSVERSIONINFO
    
    ' determine if we're running under Windows 9x or NT
    os.dwOSVersionInfoSize = Len(os)
    GetVersionEx os
    
    If (os.dwPlatformId = VER_PLATFORM_WIN32_WINDOWS) Then
        ' runnning under Windows 9x
        GetUNCName = GetUNCName95(OldPathName, newPathName)
    ElseIf (os.dwPlatformId = VER_PLATFORM_WIN32_NT) Then
        ' running under Windows NT
        GetUNCName = GetUNCNameNT(OldPathName, newPathName)
    End If
        
End Function

' Private function that does the work under Windows 95

Private Function GetUNCName95(OldPathName As String, newPathName As String) As Boolean
    Dim hKey As Long
    Dim hKey2 As Long
    Dim exitFlag As Boolean
    Dim i As Double
    Dim errcode As Long
    Dim rootKey As String
    Dim Key As String
    Dim ComputerName As String
    Dim lComputerName As Long
    Dim UNCName As String
    Dim lenUNC As Long
    
    GetUNCName95 = False
    
    ' First of all, verify whether the disk is networked
    If Mid(OldPathName, 2, 1) = ":" Then
        UNCName = String$(260, 0)
        lenUNC = 260
    
        errcode = WNetGetConnection(Left(OldPathName, 2), UNCName, lenUNC)

        If errcode = 0 Then
            UNCName = Trim(Left$(UNCName, InStr(UNCName, vbNullChar) - 1))
            newPathName = UNCName & Mid(OldPathName, 3)
            GetUNCName95 = True
            Exit Function
        End If
    End If
    
    ' Else, scan the registry looking for shared resources (Win9x version)
    ComputerName = String$(255, 0)
    lComputerName = Len(ComputerName)
    errcode = GetComputerName(ComputerName, lComputerName)
    If errcode <> 1 Then
        'Unable to find computer network name or networked drive path
        Exit Function
    End If
    
    
    ComputerName = Trim(Left$(ComputerName, InStr(ComputerName, _
        vbNullChar) - 1))
    rootKey = "SOFTWARE\Microsoft\Windows\CurrentVersion\Network\Lanman"
    errcode = RegOpenKey(HKEY_LOCAL_MACHINE, rootKey, hKey)
    If errcode <> 0 Then
        'Unable to find any shares to build UNC path up
        Exit Function
    End If
    
    i = 0
    Do Until exitFlag
        Dim szValue As String
        Dim szValueName As String
        Dim cchValueName As Long
        Dim szResourceName As String
        Dim cchResourceName As Long
        Dim dwValueType As Long
        Dim dwValueSize As Long
        Dim exitw As Boolean
        Dim Path As String
        Dim j As Double
        
        szResourceName = String(1024, 0)
        cchResourceName = Len(szResourceName)
        
        ' loop on all shared resources
        errcode = RegEnumKey(hKey, i, szResourceName, cchResourceName)
                                           
        If errcode <> 0 Then
            'Not the correct share
            exitFlag = True
        Else
            ' for each shared resource, read the value looking for PATH
            szResourceName = Trim(Left$(szResourceName, InStr(szResourceName, _
                vbNullChar) - 1))
            Key = rootKey & "\" & szResourceName
            RegOpenKey HKEY_LOCAL_MACHINE, Key, hKey2
            
            j = 0
            Do Until exitw
                szValue = String$(260, 0)
                dwValueSize = Len(szValue)
                szValueName = String(1024, 0)
                cchValueName = Len(szValueName)
        
                errcode = RegEnumValue(hKey2, j, szValueName, cchValueName, 0, _
                    dwValueType, szValue, dwValueSize)
                If errcode <> 0 Then
                    exitw = True
                Else
                    szValueName = Trim(Left$(szValueName, InStr(szValueName, _
                        vbNullChar) - 1))
                    If UCase(szValueName) = "PATH" Then
                        ' we found the path the corresponds to the shared
                        ' resource
                        Path = Trim(Left$(szValue, InStr(szValue, _
                            vbNullChar) - 1))
                        If UCase(Path) = UCase(Left(OldPathName, Len(Path))) Then
                            newPathName = "\\" & ComputerName & "\" & _
                                szResourceName & Mid$(OldPathName, Len(Path))
                            exitFlag = True
                        End If
                        exitw = True
                    End If
                End If
                j = j + 1
            Loop
            exitw = False
            RegCloseKey hKey2
        End If
        i = i + 1
    Loop
    
    RegCloseKey hKey
    
    'Given Path is not a network drive or is not a shared local drive.
    If newPathName <> "" Then GetUNCName95 = True
    
End Function

' Private function that does the work under Windows NT

Private Function GetUNCNameNT(OldPathName As String, newPathName As String) As Boolean
    Dim hKey As Long
    Dim hKey2 As Long
    Dim exitFlag As Boolean
    Dim i As Double
    Dim errcode As Long
    Dim rootKey As String
    Dim Key As String
    Dim ComputerName As String
    Dim lComputerName As Long
    Dim stPath As String
    Dim firstLoop As Boolean
    Dim ret As Boolean

    GetUNCNameNT = False
    
    'first, verify whether the disk is connected to the network
    If Mid(OldPathName, 2, 1) = ":" Then
        Dim UNCName As String
        Dim lenUNC As Long
        
        UNCName = String$(520, 0)
        lenUNC = 520
        errcode = WNetGetConnection(Left(OldPathName, 2), UNCName, lenUNC)

        If errcode = 0 Then
            UNCName = Trim(Left$(UNCName, InStr(UNCName, vbNullChar) - 1))
            newPathName = UNCName & Mid(OldPathName, 3)
            GetUNCNameNT = True
            Exit Function
        End If
    End If
    
    'else, scan the registry looking for shared resources (NT version)
    ComputerName = String$(255, 0)
    lComputerName = Len(ComputerName)
    errcode = GetComputerName(ComputerName, lComputerName)
    If errcode <> 1 Then
        Exit Function
    End If
    
    ComputerName = Trim(Left$(ComputerName, InStr(ComputerName, _
        vbNullChar) - 1))
    rootKey = "SYSTEM\CurrentControlSet\Services\LanmanServer\Shares"
    errcode = RegOpenKey(HKEY_LOCAL_MACHINE, rootKey, hKey)
    
    If errcode <> 0 Then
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
        errcode = RegEnumValue(hKey, i#, szValueName, cchValueName, 0, _
            dwValueType, szValue, dwValueSize)
        
        If errcode <> 0 Then
            If Not firstLoop Then
                exitFlag = True
            Else
                i = -1
                firstLoop = False
            End If
        Else
            stPath = GetPath(szValue)
            If firstLoop Then
                ret = (UCase(stPath) = UCase(OldPathName))
                stPath = ""
            Else
                ret = (UCase(stPath) = UCase(Left$(OldPathName, Len(stPath))))
                stPath = Mid$(OldPathName, IIf(Right(stPath, 1) = "\", Len(stPath), Len(stPath) + 1), Len(OldPathName))
            End If
            If ret Then
                exitFlag = True
                szValueName = Left$(szValueName, cchValueName)
                newPathName = "\\" & ComputerName & "\" & szValueName & stPath
            End If
        End If
        i = i + 1
    Loop
    
    RegCloseKey hKey
    If newPathName <> "" Then GetUNCNameNT = True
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

'Public Sub SetupGridColumns(Cols As TrueOleDBGrid80.Columns, GridFields As CFields, rs_grid As ADODB.Recordset, rs_dropdown As ADODB.Recordset, DropDown1 As TrueOleDBGrid80.TDBDropDown, DropDown2 As TrueOleDBGrid80.TDBDropDown, cu As PDSIUOM.UOM)
'
'    Dim F As CField
'    Dim objColumn As TrueOleDBGrid80.Column
'    Dim objColumnChk As TrueOleDBGrid80.Column
'    'On Error GoTo err_handler
'
'    'Add a column for each visible field in the recordset
'
'    For Each F In GridFields
'
'        Set objColumn = Cols.Add(Cols.Count)
'        BuildGridColumn objColumn, rs_grid, F, rs_dropdown, DropDown1, DropDown2, cu
'
'    Next F
'
'exit_sub:
'    RWEB_Close
'    Exit Sub
'
'err_handler:
'
'    LogError Err.Number, Err.Description, ".SetupGridColumns"
'    Resume exit_sub
'End Sub

'Public Sub BuildGridColumn(Col As TrueOleDBGrid80.Column, rs_grid As ADODB.Recordset, F As CField, rs_dropdown As ADODB.Recordset, DropDown1 As TrueOleDBGrid80.TDBDropDown, DropDown2 As TrueOleDBGrid80.TDBDropDown, cu As PDSIUOM.UOM)
'    Dim fld As ADODB.Field
'    Dim rsTmp As ADODB.Recordset
'    Dim cItem As TrueOleDBGrid80.ValueItem
'    Dim tmparray() As String
'    Dim sSql As String
'
'    'On Error GoTo err_handler
'
'    'Rebuilds an existing column in the grid
'    '20151014 - Erwin
'    'Add if condition
'    If Not (F.Properties = C_PROPERTY_BUTTON) Then
'       Set fld = rs_grid.fields(F.Name)
'    End If
'
'    With Col
'        .Visible = True
'        .Locked = False
'        .AllowSizing = True
'        '20151014 - Erwin
'        'Add if condition
'        If (F.Properties = C_PROPERTY_BUTTON) Then
'           .DataWidth = F.Width
'        Else
'           .DataWidth = fld.DefinedSize
'        End If
'        .Width = F.Width
'        If F.Width = 0 Then
'            .Visible = False
'            .Locked = True
'            .AllowSizing = False
'        End If
'        .Merge = F.Merge
'
'        'Convert necessary Column names before assigning to column
'        If F.Properties And C_PROPERTY_UOM Then
'            F.Caption = Mid(F.Caption, 1, InStr(F.Caption, "(x")) & _
'                cu.Label(fld.Properties("BASETABLENAME").value, F.Name) & Mid(F.Caption, InStr(F.Caption, "(x") + 2)
'        End If
'
'        .Caption = F.Caption
'
'
'        'Convert SQL into LIST
'        If (F.Properties And C_PROPERTY_SQL) Or (F.Properties And C_PROPERTY_DROPDOWN) Then
'
'
'            If F.Properties And C_PROPERTY_DROPDOWN Then
'
''                .DropDown = DropDown.Name
''                .DropDownList = True
''                .Button = True
'
'                Set rs_dropdown = Nothing
'                Set rs_dropdown = New ADODB.Recordset
'                RWEB_Open
'                sSql = F.List
'                rs_dropdown.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
'                rs_dropdown.Properties("Update Criteria") = adCriteriaKey
'                Set rs_dropdown.ActiveConnection = Nothing
'                RWEB_Close
'
'
'                If F.Name = "LWDClassId" Then
'                  .DropDown = DropDown1.Name
'                  .DropDownList = True
'                  .Button = True
'
'                   DropDown1.Width = .Width
'                   DropDown1.Columns(0).Caption = rs_dropdown.fields(0).Name
'                   DropDown1.Columns(0).DataField = rs_dropdown.fields(0).Name
'                   DropDown1.Columns(0).Visible = False
'                   DropDown1.Columns(1).Caption = rs_dropdown.fields(1).Name
'                   DropDown1.Columns(1).DataField = rs_dropdown.fields(1).Name
'                   DropDown1.Columns(1).Visible = True
'                   DropDown1.Columns(1).Width = .Width
'
'                   Set DropDown1.dataSource = rs_dropdown
'
'                ElseIf F.Name = "LWDSubClassId" Then
'                   .DropDown = DropDown2.Name
'                   .DropDownList = True
'                   .Button = True
'
'                   DropDown2.Width = .Width
'                   DropDown2.Columns(0).Caption = rs_dropdown.fields(0).Name
'                   DropDown2.Columns(0).DataField = rs_dropdown.fields(0).Name
'                   DropDown2.Columns(0).Visible = False
'                   DropDown2.Columns(1).Caption = rs_dropdown.fields(1).Name
'                   DropDown2.Columns(1).DataField = rs_dropdown.fields(1).Name
'                   DropDown2.Columns(1).Visible = True
'                   DropDown2.Columns(1).Width = .Width
'
'                   Set DropDown2.dataSource = rs_dropdown
'                End If
'
'
''                DropDown.Width = .Width
''                DropDown.Columns(0).Caption = rs_dropdown.fields(0).Name
''                DropDown.Columns(0).DataField = rs_dropdown.fields(0).Name
''                DropDown.Columns(0).Visible = False
''                DropDown.Columns(1).Caption = rs_dropdown.fields(1).Name
''                DropDown.Columns(1).DataField = rs_dropdown.fields(1).Name
''                DropDown.Columns(1).Visible = True
''                DropDown.Columns(1).Width = .Width
''
''
''                Set DropDown.dataSource = rs_dropdown
'
'            End If
'
'            Set rsTmp = New ADODB.Recordset
'            RWEB_Open
'            sSql = F.List
'            rsTmp.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
'            Set rsTmp.ActiveConnection = Nothing
'            RWEB_Close
'
'            .ValueItems.Clear
'            .ValueItems.Translate = True
'            .ValueItems.Presentation = dbgSortedComboBox
'            .DropDownList = True
'            '.Button = True
'
'            If Not rsTmp.EOF Then
'                While Not rsTmp.EOF
'                    Set cItem = New TrueOleDBGrid80.ValueItem
'                    cItem.DisplayValue = rsTmp.fields(1).value
'                    cItem.value = rsTmp.fields(0).value
'                    .ValueItems.Add cItem
'                    rsTmp.MoveNext
'                Wend
'            End If
'
'            Set rsTmp = Nothing
'        End If
'
'        'Convert to a BOOLEAN LIST (2 options)
'        If F.Properties And C_PROPERTY_BOOL_LIST Then
'            tmparray = Split(F.List, ",")
'            .ValueItems.Clear
'            .ValueItems.Translate = True
'            .ValueItems.Presentation = dbgComboBox
'            .DropDownList = True
'            Set cItem = New TrueOleDBGrid80.ValueItem
'            cItem.DisplayValue = tmparray(0)
'            cItem.value = 0
'            .ValueItems.Add cItem
'            Set cItem = New TrueOleDBGrid80.ValueItem
'            cItem.DisplayValue = tmparray(1)
'            cItem.value = -1
'            .ValueItems.Add cItem
'        End If
'
'        If F.Properties And C_PROPERTY_LONGTEXT Then
'            .Button = False     'True   - MM 30/10/02
'        End If
'
'        If F.Properties And C_PROPERTY_DATE Then
'            .AllowSizing = True
'        End If
'
'        If F.Properties And C_PROPERTY_TOOLFAILLOOKUP Then
'            .Width = 21 * Screen.TwipsPerPixelX
'            .HeadingStyle.ForegroundPicture = mdiGeois.imgStatus.ListImages("ToolFailure").Picture
'            .HeadingStyle.ForegroundPicturePosition = dbgFPPictureOnly
'            .HeadingStyle.TransparentForegroundPicture = False
'            .Locked = True
'            .FetchStyle = dbgFetchCellStyleColumn
'            .AllowFocus = False
'            '.OwnerDraw = True
'            '.EditorStyle. = 1
'
'        End If
'
'        If F.Properties And C_PROPERTY_DOCLOOKUP Then
'            .Width = 21 * Screen.TwipsPerPixelX
'            .HeadingStyle.ForegroundPicture = mdiGeois.imgStatus.ListImages("Document").Picture
'            .HeadingStyle.ForegroundPicturePosition = dbgFPPictureOnly
'            .HeadingStyle.TransparentForegroundPicture = True
'            .Locked = True
'            .FetchStyle = dbgFetchCellStyleColumn
'            '.AllowFocus = False
'        End If
'
'        If F.Properties And C_PROPERTY_LESSONLOOKUP Then
'            .Width = 21 * Screen.TwipsPerPixelX
'            .HeadingStyle.ForegroundPicture = mdiGeois.imgStatus.ListImages("Lesson").Picture
'            .HeadingStyle.ForegroundPicturePosition = dbgFPPictureOnly
'            .HeadingStyle.TransparentForegroundPicture = True
'            .Locked = True
'            .FetchStyle = dbgFetchCellStyleColumn
'            '.AllowFocus = False
'        End If
'        '20151014 - Erwin
'        'Add Checkbox at grid
'        If F.Properties And C_PROPERTY_CHECKBOX Then
'            .Locked = False
'            .ValueItems.Clear
'            .ValueItems.Translate = True
'            .ValueItems.Presentation = dbgCheckBox
'            .Alignment = dbgCenter
'        End If
'
'        If F.Properties And C_PROPERTY_CHECKBOX_READONLY Then
'            .Locked = True
'            .ValueItems.Clear
'            .ValueItems.Translate = True
'            .ValueItems.Presentation = dbgCheckBox
'            .Alignment = dbgCenter
'        End If
'
'        '20151019 - Erwin
'        'Add button at grid
'        If F.Properties And C_PROPERTY_BUTTON Then
'            .Locked = False
'            '.Button = True
'            '.ButtonAlways = True
'            .FilterButton = False
'
'            .ButtonText = True
'            .FetchStyle = dbgFetchCellStyleColumn
'            '.Alignment = dbgLeft
'        End If
'
'    End With
'
'exit_sub:
'    Set cItem = Nothing
'    Set rsTmp = Nothing
'    RWEB_Close
'    Exit Sub
'
'err_handler:
'
'    LogError Err.Number, Err.Description, ".BuildGridColumn"
'    Resume exit_sub
'
'End Sub

Public Sub SetupGridColumns(cols As TrueOleDBGrid80.Columns, GridFields As CFields, rs_grid As ADODB.Recordset, rs_dropdown As ADODB.Recordset, DropDown As TrueOleDBGrid80.TDBDropDown, cu As PDSIUOM.UOM)
                            
    Dim f As CField
    Dim objColumn As TrueOleDBGrid80.Column
    Dim objColumnChk As TrueOleDBGrid80.Column
    'On Error GoTo err_handler
    
    'Add a column for each visible field in the recordset
    
    For Each f In GridFields
        
        Set objColumn = cols.Add(cols.Count)
        BuildGridColumn objColumn, rs_grid, f, rs_dropdown, DropDown, cu
        
    Next f

exit_sub:
    RWEB_Close
    Exit Sub
    
err_handler:
    
    LogError Err.Number, Err.Description, ".SetupGridColumns"
    Resume exit_sub
End Sub

Public Sub BuildGridColumn(Col As TrueOleDBGrid80.Column, rs_grid As ADODB.Recordset, f As CField, rs_dropdown As ADODB.Recordset, DropDown As TrueOleDBGrid80.TDBDropDown, cu As PDSIUOM.UOM)
    Dim fld As ADODB.Field
    Dim rsTmp As ADODB.Recordset
    Dim cItem As TrueOleDBGrid80.ValueItem
    Dim tmparray() As String
    Dim sSql As String
    
    'On Error GoTo err_handler
    
    'Rebuilds an existing column in the grid
    '20151014 - Erwin
    'Add if condition
    If Not (f.Properties = C_PROPERTY_BUTTON) Then
       Set fld = rs_grid.Fields(f.Name)
    End If
    
    With Col
        .Visible = True
        .Locked = False
        .AllowSizing = True
        '20151014 - Erwin
        'Add if condition
        If (f.Properties = C_PROPERTY_BUTTON) Then
           .DataWidth = f.Width
        Else
           .DataWidth = fld.DefinedSize
        End If
        .Width = f.Width
        If f.Width = 0 Then
            .Visible = False
            .Locked = True
            .AllowSizing = False
        End If
        .Merge = f.Merge
                
        'Convert necessary Column names before assigning to column
        If f.Properties And C_PROPERTY_UOM Then
            f.Caption = Mid(f.Caption, 1, InStr(f.Caption, "(x")) & _
                cu.Label(fld.Properties("BASETABLENAME").value, f.Name) & Mid(f.Caption, InStr(f.Caption, "(x") + 2)
        End If
                                                
        .Caption = f.Caption
                                                
                                                
        'Convert SQL into LIST
        If (f.Properties And C_PROPERTY_SQL) Or (f.Properties And C_PROPERTY_DROPDOWN) Then
            
            
            If f.Properties And C_PROPERTY_DROPDOWN Then
                
                .DropDown = DropDown.Name
                .DropDownList = True
                .Button = True
                
                Set rs_dropdown = Nothing
                Set rs_dropdown = New ADODB.Recordset
                RWEB_Open
                sSql = f.List
                rs_dropdown.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
                rs_dropdown.Properties("Update Criteria") = adCriteriaKey
                Set rs_dropdown.ActiveConnection = Nothing
                RWEB_Close
                
                DropDown.Width = .Width
                DropDown.Columns(0).Caption = rs_dropdown.Fields(0).Name
                DropDown.Columns(0).DataField = rs_dropdown.Fields(0).Name
                DropDown.Columns(0).Visible = False
                DropDown.Columns(1).Caption = rs_dropdown.Fields(1).Name
                DropDown.Columns(1).DataField = rs_dropdown.Fields(1).Name
                DropDown.Columns(1).Visible = True
                DropDown.Columns(1).Width = .Width


                Set DropDown.dataSource = rs_dropdown
                
            End If
            
            Set rsTmp = New ADODB.Recordset
            RWEB_Open
            sSql = f.List
            rsTmp.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
            Set rsTmp.ActiveConnection = Nothing
            RWEB_Close

            .ValueItems.Clear
            .ValueItems.Translate = True
            .ValueItems.Presentation = dbgSortedComboBox
            .DropDownList = True
            '.Button = True
            
            If Not rsTmp.EOF Then
                While Not rsTmp.EOF
                    Set cItem = New TrueOleDBGrid80.ValueItem
                    cItem.DisplayValue = rsTmp.Fields(1).value
                    cItem.value = rsTmp.Fields(0).value
                    .ValueItems.Add cItem
                    rsTmp.MoveNext
                Wend
            End If
                    
            Set rsTmp = Nothing
        End If
                
        'Convert to a BOOLEAN LIST (2 options)
        If f.Properties And C_PROPERTY_BOOL_LIST Then
            tmparray = Split(f.List, ",")
            .ValueItems.Clear
            .ValueItems.Translate = True
            .ValueItems.Presentation = dbgComboBox
            .DropDownList = True
            Set cItem = New TrueOleDBGrid80.ValueItem
            cItem.DisplayValue = tmparray(0)
            cItem.value = 0
            .ValueItems.Add cItem
            Set cItem = New TrueOleDBGrid80.ValueItem
            cItem.DisplayValue = tmparray(1)
            cItem.value = -1
            .ValueItems.Add cItem
        End If
                
        If f.Properties And C_PROPERTY_LONGTEXT Then
            .Button = False     'True   - MM 30/10/02
        End If

        If f.Properties And C_PROPERTY_DATE Then
            .AllowSizing = True
        End If
        
        If f.Properties And C_PROPERTY_TOOLFAILLOOKUP Then
            .Width = 21 * Screen.TwipsPerPixelX
            .HeadingStyle.ForegroundPicture = mdiGeois.imgStatus.ListImages("ToolFailure").Picture
            .HeadingStyle.ForegroundPicturePosition = dbgFPPictureOnly
            .HeadingStyle.TransparentForegroundPicture = False
            .Locked = True
            .FetchStyle = dbgFetchCellStyleColumn
            .AllowFocus = False
            '.OwnerDraw = True
            '.EditorStyle. = 1
            
        End If

        If f.Properties And C_PROPERTY_DOCLOOKUP Then
            .Width = 21 * Screen.TwipsPerPixelX
            .HeadingStyle.ForegroundPicture = mdiGeois.imgStatus.ListImages("Document").Picture
            .HeadingStyle.ForegroundPicturePosition = dbgFPPictureOnly
            .HeadingStyle.TransparentForegroundPicture = True
            .Locked = True
            .FetchStyle = dbgFetchCellStyleColumn
            '.AllowFocus = False
        End If
        
        If f.Properties And C_PROPERTY_LESSONLOOKUP Then
            .Width = 21 * Screen.TwipsPerPixelX
            .HeadingStyle.ForegroundPicture = mdiGeois.imgStatus.ListImages("Lesson").Picture
            .HeadingStyle.ForegroundPicturePosition = dbgFPPictureOnly
            .HeadingStyle.TransparentForegroundPicture = True
            .Locked = True
            .FetchStyle = dbgFetchCellStyleColumn
            '.AllowFocus = False
        End If
        '20151014 - Erwin
        'Add Checkbox at grid
        If f.Properties And C_PROPERTY_CHECKBOX Then
            .Locked = False
            .ValueItems.Clear
            .ValueItems.Translate = True
            .ValueItems.Presentation = dbgCheckBox
            .Alignment = dbgCenter
        End If

        If f.Properties And C_PROPERTY_CHECKBOX_READONLY Then
            .Locked = True
            .ValueItems.Clear
            .ValueItems.Translate = True
            .ValueItems.Presentation = dbgCheckBox
            .Alignment = dbgCenter
        End If
        
        '20151019 - Erwin
        'Add button at grid
        If f.Properties And C_PROPERTY_BUTTON Then
            .Locked = False
            '.Button = True
            '.ButtonAlways = True
            .FilterButton = False
            
            .ButtonText = True
            .FetchStyle = dbgFetchCellStyleColumn
            '.Alignment = dbgLeft
        End If

    End With
    
exit_sub:
    Set cItem = Nothing
    Set rsTmp = Nothing
    RWEB_Close
    Exit Sub
    
err_handler:
    
    LogError Err.Number, Err.Description, ".BuildGridColumn"
    Resume exit_sub
    
End Sub

Public Sub SetupGridLWDColumns(cols As TrueOleDBGrid80.Columns, GridFields As CFields, rs_grid As ADODB.Recordset, rs_dropdownLWDClass As ADODB.Recordset, rs_dropdownLWDSubClass As ADODB.Recordset, DropDownLWDClass As TrueOleDBGrid80.TDBDropDown, DropDownLWDSubClass As TrueOleDBGrid80.TDBDropDown, cu As PDSIUOM.UOM)
                            
    Dim f As CField
    Dim objColumn As TrueOleDBGrid80.Column
    Dim objColumnChk As TrueOleDBGrid80.Column
    'On Error GoTo err_handler
    
    'Add a column for each visible field in the recordset
    
    For Each f In GridFields
        
        Set objColumn = cols.Add(cols.Count)
        BuildGridLWDColumn objColumn, rs_grid, f, rs_dropdownLWDClass, rs_dropdownLWDSubClass, DropDownLWDClass, DropDownLWDSubClass, cu
        
    Next f

exit_sub:
    RWEB_Close
    Exit Sub
    
err_handler:
    
    LogError Err.Number, Err.Description, ".SetupGridColumns"
    Resume exit_sub
End Sub

Public Sub BuildGridLWDColumn(Col As TrueOleDBGrid80.Column, rs_grid As ADODB.Recordset, f As CField, rs_dropdownLWDClass As ADODB.Recordset, rs_dropdownLWDSubClass As ADODB.Recordset, DropDownLWDClass As TrueOleDBGrid80.TDBDropDown, DropDownLWDSubClass As TrueOleDBGrid80.TDBDropDown, cu As PDSIUOM.UOM)
    Dim fld As ADODB.Field
    Dim rsTmp As ADODB.Recordset
    Dim cItem As TrueOleDBGrid80.ValueItem
    Dim tmparray() As String
    Dim sSql As String
    
    'On Error GoTo err_handler
    
    'Rebuilds an existing column in the grid
    '20151014 - Erwin
    'Add if condition
    If Not (f.Properties = C_PROPERTY_BUTTON) Then
       Set fld = rs_grid.Fields(f.Name)
    End If
    
    With Col
        .Visible = True
        .Locked = False
        .AllowSizing = True
        '20151014 - Erwin
        'Add if condition
        If (f.Properties = C_PROPERTY_BUTTON) Then
           .DataWidth = f.Width
        Else
           .DataWidth = fld.DefinedSize
        End If
        .Width = f.Width
        If f.Width = 0 Then
            .Visible = False
            .Locked = True
            .AllowSizing = False
        End If
        .Merge = f.Merge
                
        'Convert necessary Column names before assigning to column
        If f.Properties And C_PROPERTY_UOM Then
            f.Caption = Mid(f.Caption, 1, InStr(f.Caption, "(x")) & _
                cu.Label(fld.Properties("BASETABLENAME").value, f.Name) & Mid(f.Caption, InStr(f.Caption, "(x") + 2)
        End If
                                                
        .Caption = f.Caption
                                                
                                                
        'Convert SQL into LIST
        If (f.Properties And C_PROPERTY_SQL) Or (f.Properties And C_PROPERTY_DROPDOWN) Then
            
            
            If f.Properties And C_PROPERTY_DROPDOWN Then
                
                If f.Name = "LWDClassId" Then
                   .DropDown = DropDownLWDClass.Name
                   .DropDownList = True
                   .Button = True
                   
                   Set rs_dropdownLWDClass = Nothing
                   Set rs_dropdownLWDClass = New ADODB.Recordset
                   RWEB_Open
                   sSql = f.List
                   rs_dropdownLWDClass.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
                   rs_dropdownLWDClass.Properties("Update Criteria") = adCriteriaKey
                   Set rs_dropdownLWDClass.ActiveConnection = Nothing
                   RWEB_Close
                   
                   DropDownLWDClass.Width = .Width
                   DropDownLWDClass.Columns(0).Caption = rs_dropdownLWDClass.Fields(0).Name
                   DropDownLWDClass.Columns(0).DataField = rs_dropdownLWDClass.Fields(0).Name
                   DropDownLWDClass.Columns(0).Visible = False
                   DropDownLWDClass.Columns(1).Caption = rs_dropdownLWDClass.Fields(1).Name
                   DropDownLWDClass.Columns(1).DataField = rs_dropdownLWDClass.Fields(1).Name
                   DropDownLWDClass.Columns(1).Visible = True
                   DropDownLWDClass.Columns(1).Width = .Width
   
   
                   Set DropDownLWDClass.dataSource = rs_dropdownLWDClass
                   
                ElseIf f.Name = "LWDSubClassId" Then
                   Set rs_dropdownLWDSubClass = Nothing
                   Set rs_dropdownLWDSubClass = New ADODB.Recordset
                   RWEB_Open
                   sSql = f.List
                   rs_dropdownLWDSubClass.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
                   rs_dropdownLWDSubClass.Properties("Update Criteria") = adCriteriaKey
                   Set rs_dropdownLWDSubClass.ActiveConnection = Nothing
                   RWEB_Close
                   
                   DropDownLWDSubClass.Width = .Width
                   DropDownLWDSubClass.Columns(0).Caption = rs_dropdownLWDSubClass.Fields(0).Name
                   DropDownLWDSubClass.Columns(0).DataField = rs_dropdownLWDSubClass.Fields(0).Name
                   DropDownLWDSubClass.Columns(0).Visible = False
                   DropDownLWDSubClass.Columns(1).Caption = rs_dropdownLWDSubClass.Fields(1).Name
                   DropDownLWDSubClass.Columns(1).DataField = rs_dropdownLWDSubClass.Fields(1).Name
                   DropDownLWDSubClass.Columns(1).Visible = True
                   DropDownLWDSubClass.Columns(1).Width = .Width
   
   
                   Set DropDownLWDSubClass.dataSource = rs_dropdownLWDSubClass
                End If
                
                
                
                
                
                
            End If
            
            Set rsTmp = New ADODB.Recordset
            RWEB_Open
            sSql = f.List
            rsTmp.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
            Set rsTmp.ActiveConnection = Nothing
            RWEB_Close

            .ValueItems.Clear
            .ValueItems.Translate = True
            .ValueItems.Presentation = dbgSortedComboBox
            .DropDownList = True
            '.Button = True
            
            If Not rsTmp.EOF Then
                While Not rsTmp.EOF
                    Set cItem = New TrueOleDBGrid80.ValueItem
                    cItem.DisplayValue = rsTmp.Fields(1).value
                    cItem.value = rsTmp.Fields(0).value
                    .ValueItems.Add cItem
                    rsTmp.MoveNext
                Wend
            End If
                    
            Set rsTmp = Nothing
        End If
                
        'Convert to a BOOLEAN LIST (2 options)
        If f.Properties And C_PROPERTY_BOOL_LIST Then
            tmparray = Split(f.List, ",")
            .ValueItems.Clear
            .ValueItems.Translate = True
            .ValueItems.Presentation = dbgComboBox
            .DropDownList = True
            Set cItem = New TrueOleDBGrid80.ValueItem
            cItem.DisplayValue = tmparray(0)
            cItem.value = 0
            .ValueItems.Add cItem
            Set cItem = New TrueOleDBGrid80.ValueItem
            cItem.DisplayValue = tmparray(1)
            cItem.value = -1
            .ValueItems.Add cItem
        End If
                
        If f.Properties And C_PROPERTY_LONGTEXT Then
            .Button = False     'True   - MM 30/10/02
        End If

        If f.Properties And C_PROPERTY_DATE Then
            .AllowSizing = True
        End If
        
        If f.Properties And C_PROPERTY_TOOLFAILLOOKUP Then
            .Width = 21 * Screen.TwipsPerPixelX
            .HeadingStyle.ForegroundPicture = mdiGeois.imgStatus.ListImages("ToolFailure").Picture
            .HeadingStyle.ForegroundPicturePosition = dbgFPPictureOnly
            .HeadingStyle.TransparentForegroundPicture = False
            .Locked = True
            .FetchStyle = dbgFetchCellStyleColumn
            .AllowFocus = False
            '.OwnerDraw = True
            '.EditorStyle. = 1
            
        End If

        If f.Properties And C_PROPERTY_DOCLOOKUP Then
            .Width = 21 * Screen.TwipsPerPixelX
            .HeadingStyle.ForegroundPicture = mdiGeois.imgStatus.ListImages("Document").Picture
            .HeadingStyle.ForegroundPicturePosition = dbgFPPictureOnly
            .HeadingStyle.TransparentForegroundPicture = True
            .Locked = True
            .FetchStyle = dbgFetchCellStyleColumn
            '.AllowFocus = False
        End If
        
        If f.Properties And C_PROPERTY_LESSONLOOKUP Then
            .Width = 21 * Screen.TwipsPerPixelX
            .HeadingStyle.ForegroundPicture = mdiGeois.imgStatus.ListImages("Lesson").Picture
            .HeadingStyle.ForegroundPicturePosition = dbgFPPictureOnly
            .HeadingStyle.TransparentForegroundPicture = True
            .Locked = True
            .FetchStyle = dbgFetchCellStyleColumn
            '.AllowFocus = False
        End If
        '20151014 - Erwin
        'Add Checkbox at grid
        If f.Properties And C_PROPERTY_CHECKBOX Then
            .Locked = False
            .ValueItems.Clear
            .ValueItems.Translate = True
            .ValueItems.Presentation = dbgCheckBox
            .Alignment = dbgCenter
        End If

        If f.Properties And C_PROPERTY_CHECKBOX_READONLY Then
            .Locked = True
            .ValueItems.Clear
            .ValueItems.Translate = True
            .ValueItems.Presentation = dbgCheckBox
            .Alignment = dbgCenter
        End If
        
        '20151019 - Erwin
        'Add button at grid
        If f.Properties And C_PROPERTY_BUTTON Then
            .Locked = False
            '.Button = True
            '.ButtonAlways = True
            .FilterButton = False
            
            .ButtonText = True
            .FetchStyle = dbgFetchCellStyleColumn
            '.Alignment = dbgLeft
        End If

    End With
    
exit_sub:
    Set cItem = Nothing
    Set rsTmp = Nothing
    RWEB_Close
    Exit Sub
    
err_handler:
    
    LogError Err.Number, Err.Description, ".BuildGridColumn"
    Resume exit_sub
    
End Sub

Public Function GetFormattedValue(fld As ADODB.Field) As Variant

    Select Case fld.Type
    
        Case adDate, adDBDate, adDBTime, adDBTimeStamp
            GetFormattedValue = Format(fld.value, "DD-Mmm-YYYY HH:mm") 'AM/PM
        
        Case adInteger, adSmallInt, adTinyInt, adUnsignedBigInt, adUnsignedInt, adUnsignedSmallInt, adUnsignedTinyInt
            GetFormattedValue = fld.value
            
        Case adDecimal, adDouble, adNumeric, adSingle
            GetFormattedValue = Format(fld.value, "0.00")
        
        Case adLongVarChar, adLongVarWChar, adVarChar, adVarWChar, adChar, adWChar
            GetFormattedValue = fld.value
            
        Case Else
            GetFormattedValue = fld.value
            
    End Select
    
End Function



Public Function IsFormLoaded(ByVal sFormName As String) As Boolean
Dim lCnt As Long
Dim bFormLoaded As Boolean

   bFormLoaded = False
   
   For lCnt = 0 To Forms.Count - 1
      If Forms(lCnt).Name = sFormName Then
         bFormLoaded = True
         Exit For
      End If
   Next lCnt
   
   IsFormLoaded = bFormLoaded
End Function


Public Function CheckDBVersion() As Boolean
Dim sSql As String
Dim rs As ADODB.Recordset

    On Error GoTo err_handler
    
    CheckDBVersion = False
    
    DBVer_Major = 0
    DBVer_Minor = 0
    DBVer_Build = 0
    
    sSql = "SELECT DBVer_Major, DBVer_Minor, DBVer_Build " _
        & " FROM tblAdmin "
    Set rs = New ADODB.Recordset
    RWEB_Open
    
    rs.CursorLocation = adUseClient
    rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
    If rs.State <> adStateClosed Then
        If Not rs.EOF Then
            If Not IsNull(rs.Fields("DBVer_Major").value) Then
                DBVer_Major = rs.Fields("DBVer_Major").value
            End If
            If Not IsNull(rs.Fields("DBVer_Minor").value) Then
                DBVer_Minor = rs.Fields("DBVer_Minor").value
            End If
            If Not IsNull(rs.Fields("DBVer_Build").value) Then
                DBVer_Build = rs.Fields("DBVer_Build").value
            End If
        End If
    End If
    
    If DBVer_Major = App.Major Then
        If DBVer_Minor = App.Minor Then
            'YFC 20251020 Check Version Become Build or Revision
            If Left(DBVer_Build, 1) = Left(App.Revision, 1) Then
                CheckDBVersion = True
                
                'If DBVer_Build < 1 Then
                '    bContinue = True
                'End If
            Else
                'If cnRweb.ConnectionString = "" Then
                If InStr(1, UCase(cnRweb.connectionString), "JET.OLEDB") <> 0 Then
                   If DBVer_Minor = 4 And App.Minor = 5 Then
                      CheckDBVersion = True
                   End If
                End If
            End If
        End If
    End If
    
exit_function:
    ReleaseObject rs
    RWEB_Close
    Exit Function
    
err_handler:
    LogError Err.Number, Err.Description, "modMain.CheckDBVersion"
    Resume exit_function
    
End Function


Public Sub DoSynchronize()
Dim objServer As SQLDMO.SQLServer
Dim sServer As String
Dim sSubscriberDB As String
Dim sJobID As String
Dim sLogin As String
Dim sPassword As String

    Set objServer = CreateObject("SQLDMO.SQLServer") 'New SQLDMO.SQLServer
    sServer = cnRweb.Properties("Data Source")
    sSubscriberDB = cnRweb.Properties("Initial Catalog")
    
    sLogin = cnRweb.Properties("User ID").value         ' "RWEB_Login"
    sPassword = cnRweb.Properties("Password").value     ' "power"
    
    'objServer.Connect sServer, "RWEB_Login", "power"
    objServer.Connect sServer, sLogin, sPassword
    
    If objServer.Replication.ReplicationDatabases(sSubscriberDB).MergePullSubscriptions.Count <= 0 Then
        MsgBox "This Database is not a Subscriber in a Replication strategy.", vbInformation
        GoTo exit_sub
    End If
    
    Screen.MousePointer = vbHourglass
    'ShowStatus ("Loading Synchronization Form...")
    Load frmSync
    'frmDetailedCuttings.InitialiseAdd
    Screen.MousePointer = vbDefault
    'ShowStatus ("Ready")
    frmSync.Show vbModal ', Me

exit_sub:
    ReleaseObject objServer
    Screen.MousePointer = vbDefault
    DoEvents
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, "modMain.DoSynchronize"
    Resume exit_sub

End Sub


Public Sub CheckSchema()
Dim sSql As String
Dim sUnitSQL As String
Dim rs As ADODB.Recordset
Dim bContinue As Boolean
Dim lUnitID As Long
Dim lUnitCatID As Long
Dim lLUID As Long
Dim ors As ADODB.Recordset
'Dim oKey As SQLDMO.Key
'Dim oTable As SQLDMO.Table
'Dim oDB As SQLDMO.Database
'Dim oSrv As SQLDMO.SQLServer
'Dim lVar As Long
'Dim lnTables As Long
Dim lObjectID As Long
Dim bRebuildConstraint As Boolean
Dim bBuildIndex As Boolean

   On Error GoTo err_handler
    
   RWEB_Open
   
   'sSQL = "DROP INDEX tblMLData.tblMLData1"
   'cnRweb.Execute sSQL
   sSql = "CREATE NONCLUSTERED INDEX tblMLData1 ON tblMLData (HoleID ASC, DepthMD ASC)"
'   cnRweb.Execute sSQL

   'sSQL = "DROP INDEX tblMLGasData.tblMLGasData3"
   'cnRweb.Execute sSQL
   
   ShowStatus "Checking Indexes"
   
   'Index for WellSketch - MudGasData
   bBuildIndex = True
   Set ors = Nothing
   sSql = "SELECT id FROM sysindexes WHERE NAME='tblMLGasData1'"
   Set ors = cnRweb.Execute(sSql)
   If Not (ors Is Nothing) Then
      If Not ors.EOF Then
         If Not IsNull(ors.Fields(0).value) Then
            bBuildIndex = False
         End If
      End If
   End If
   
   If bBuildIndex Then
      sSql = "CREATE NONCLUSTERED INDEX tblMLGasData1 ON tblMLGasData (HoleID ASC,LagDepthMD ASC,TotalGas ASC,C1 ASC,C2 ASC,C3 ASC,iC4 ASC,nC4 ASC,iC5 ASC,nC5 ASC)"
      'cnRweb.Execute sSQL
   End If
   
   'sSQL = "CREATE NONCLUSTERED INDEX tblMLGasData3 ON tblMLGasData (HoleID ASC, LagDepthMD ASC)"
   
'CREATE NONCLUSTERED INDEX [tblMLGasData3] ON [dbo].[tblMLGasData] ([HoleID] ASC, [LagDepthMD] ASC, [TotalGas] ASC, [GDAuto] ASC, [C1] ASC, [C2] ASC, [C3] ASC, [iC4] ASC, [nC4] ASC, [iC5] ASC, [nC5] ASC )
'CREATE CLUSTERED INDEX [tblMLData1] ON [dbo].[tblMLData] ([HoleID] ASC, [DepthMD] ASC )
   
   
'   If App.Major = 5 And App.Minor >= 2 Then
'      sSQL = "ALTER TABLE Wireline_Run_Table ADD CONSTRAINT DF_Wireline_Run_Table_Seq DEFAULT 0 FOR Seq"
'      cnRweb.Execute sSQL
'   End If
    
'   If App.Major = 5 And App.Minor >= 4 Then
'      sSQL = "UPDATE tbl_Unit_Conversions SET InternalUnits_Id=698,MetricUnits_Id=698,ImperialUnits_Id=709,API_Units_Id=709,CustomUnits_Id=709,Unit_Cat_Id=105,HasNoUnits=0 "
'      sSQL = sSQL & " WHERE TableName='tblMLData' AND FieldName='Bitm'"
'      sSQL = sSQL & " AND (Unit_Cat_Id=0 OR Unit_Cat_Id IS NULL)"
'      cnRweb.Execute sSQL
'
'      sSQL = "UPDATE tbl_Unit_Conversions SET InternalUnits_Id=1451,MetricUnits_Id=1451,ImperialUnits_Id=1451,API_Units_Id=1451,CustomUnits_Id=1451,Unit_Cat_Id=238,HasNoUnits=0 "
'      sSQL = sSQL & " WHERE TableName='tblMLData' AND FieldName='BitRevs'"
'      sSQL = sSQL & " AND (Unit_Cat_Id=0 OR Unit_Cat_Id IS NULL)"
'      cnRweb.Execute sSQL
'
'      sSQL = "UPDATE tbl_Unit_Conversions SET InternalUnits_Id=698,MetricUnits_Id=698,ImperialUnits_Id=709,API_Units_Id=709,CustomUnits_Id=709,Unit_Cat_Id=105,HasNoUnits=0 "
'      sSQL = sSQL & " WHERE TableName='tblMLData' AND FieldName='DepthMD'"
'      sSQL = sSQL & " AND (Unit_Cat_Id=0 OR Unit_Cat_Id IS NULL)"
'      cnRweb.Execute sSQL
'
'      sSQL = "UPDATE tbl_Unit_Conversions SET InternalUnits_Id=1390,MetricUnits_Id=1396,ImperialUnits_Id=1396,API_Units_Id=1396,CustomUnits_Id=1396,Unit_Cat_Id=229,HasNoUnits=0 "
'      sSQL = sSQL & " WHERE TableName='tblMLData' AND FieldName='DrillHrs'"
'      sSQL = sSQL & " AND (Unit_Cat_Id=0 OR Unit_Cat_Id IS NULL)"
'      cnRweb.Execute sSQL
'
'      sSQL = "UPDATE tbl_Unit_Conversions SET InternalUnits_Id=1451,MetricUnits_Id=1451,ImperialUnits_Id=1451,API_Units_Id=1451,CustomUnits_Id=1451,Unit_Cat_Id=238,HasNoUnits=0 "
'      sSQL = sSQL & " WHERE TableName='tblMLData' AND FieldName='Dxc'"
'      sSQL = sSQL & " AND (Unit_Cat_Id=0 OR Unit_Cat_Id IS NULL)"
'      cnRweb.Execute sSQL
'
'      sSQL = "UPDATE tbl_Unit_Conversions SET InternalUnits_Id=542,MetricUnits_Id=545,ImperialUnits_Id=552,API_Units_Id=552,CustomUnits_Id=552,Unit_Cat_Id=82,HasNoUnits=0 "
'      sSQL = sSQL & " WHERE TableName='tblMLData' AND FieldName='FlowRate'"
'      sSQL = sSQL & " AND (Unit_Cat_Id=0 OR Unit_Cat_Id IS NULL)"
'      cnRweb.Execute sSQL
'
'      sSQL = "UPDATE tbl_Unit_Conversions SET InternalUnits_Id=309,MetricUnits_Id=1634,ImperialUnits_Id=310,API_Units_Id=310,CustomUnits_Id=1634,Unit_Cat_Id=48,HasNoUnits=0 "
'      sSQL = sSQL & " WHERE TableName='tblMLData' AND FieldName='MWIn'"
'      sSQL = sSQL & " AND (Unit_Cat_Id=0 OR Unit_Cat_Id IS NULL)"
'      cnRweb.Execute sSQL
'
'      sSQL = "UPDATE tbl_Unit_Conversions SET InternalUnits_Id=309,MetricUnits_Id=1634,ImperialUnits_Id=310,API_Units_Id=310,CustomUnits_Id=1634,Unit_Cat_Id=48,HasNoUnits=0 "
'      sSQL = sSQL & " WHERE TableName='tblMLData' AND FieldName='MWOut'"
'      sSQL = sSQL & " AND (Unit_Cat_Id=0 OR Unit_Cat_Id IS NULL)"
'      cnRweb.Execute sSQL
'
'      sSQL = "UPDATE tbl_Unit_Conversions SET InternalUnits_Id=1483,MetricUnits_Id=1483,ImperialUnits_Id=1488,API_Units_Id=1488,CustomUnits_Id=1488,Unit_Cat_Id=242,HasNoUnits=0 "
'      sSQL = sSQL & " WHERE TableName='tblMLData' AND FieldName='PVT'"
'      sSQL = sSQL & " AND (Unit_Cat_Id=0 OR Unit_Cat_Id IS NULL)"
'      cnRweb.Execute sSQL
'
'      sSQL = "UPDATE tbl_Unit_Conversions SET InternalUnits_Id=1183,MetricUnits_Id=1184,ImperialUnits_Id=1186,API_Units_Id=1186,CustomUnits_Id=1186,Unit_Cat_Id=198,HasNoUnits=0 "
'      sSQL = sSQL & " WHERE TableName='tblMLData' AND FieldName='ROP'"
'      sSQL = sSQL & " AND (Unit_Cat_Id=0 OR Unit_Cat_Id IS NULL)"
'      cnRweb.Execute sSQL
'
'      sSQL = "UPDATE tbl_Unit_Conversions SET InternalUnits_Id=1390,MetricUnits_Id=1396,ImperialUnits_Id=1396,API_Units_Id=1396,CustomUnits_Id=1396,Unit_Cat_Id=229,HasNoUnits=0 "
'      sSQL = sSQL & " WHERE TableName='tblMLData' AND FieldName='RotatingHrs'"
'      sSQL = sSQL & " AND (Unit_Cat_Id=0 OR Unit_Cat_Id IS NULL)"
'      cnRweb.Execute sSQL
'
'      sSQL = "UPDATE tbl_Unit_Conversions SET InternalUnits_Id=1142,MetricUnits_Id=1145,ImperialUnits_Id=1145,API_Units_Id=1145,CustomUnits_Id=1145,Unit_Cat_Id=191,HasNoUnits=0 "
'      sSQL = sSQL & " WHERE TableName='tblMLData' AND FieldName='RPM'"
'      sSQL = sSQL & " AND (Unit_Cat_Id=0 OR Unit_Cat_Id IS NULL)"
'      cnRweb.Execute sSQL
'
'      sSQL = "UPDATE tbl_Unit_Conversions SET InternalUnits_Id=1024,MetricUnits_Id=1028,ImperialUnits_Id=1026,API_Units_Id=1026,CustomUnits_Id=1026,Unit_Cat_Id=169,HasNoUnits=0 "
'      sSQL = sSQL & " WHERE TableName='tblMLData' AND FieldName='SPP'"
'      sSQL = sSQL & " AND (Unit_Cat_Id=0 OR Unit_Cat_Id IS NULL)"
'      cnRweb.Execute sSQL
'
'      sSQL = "UPDATE tbl_Unit_Conversions SET InternalUnits_Id=1364,MetricUnits_Id=1640,ImperialUnits_Id=1641,API_Units_Id=1641,CustomUnits_Id=1641,Unit_Cat_Id=225,HasNoUnits=0 "
'      sSQL = sSQL & " WHERE TableName='tblMLData' AND FieldName='TempIn'"
'      sSQL = sSQL & " AND (Unit_Cat_Id=0 OR Unit_Cat_Id IS NULL)"
'      cnRweb.Execute sSQL
'
'      sSQL = "UPDATE tbl_Unit_Conversions SET InternalUnits_Id=1364,MetricUnits_Id=1640,ImperialUnits_Id=1641,API_Units_Id=1641,CustomUnits_Id=1641,Unit_Cat_Id=225,HasNoUnits=0 "
'      sSQL = sSQL & " WHERE TableName='tblMLData' AND FieldName='TempOut'"
'      sSQL = sSQL & " AND (Unit_Cat_Id=0 OR Unit_Cat_Id IS NULL)"
'      cnRweb.Execute sSQL
'
'      sSQL = "UPDATE tbl_Unit_Conversions SET InternalUnits_Id=1424,MetricUnits_Id=1430,ImperialUnits_Id=1427,API_Units_Id=1427,CustomUnits_Id=1427,Unit_Cat_Id=234,HasNoUnits=0 "
'      sSQL = sSQL & " WHERE TableName='tblMLData' AND FieldName='Torque'"
'      sSQL = sSQL & " AND (Unit_Cat_Id=0 OR Unit_Cat_Id IS NULL)"
'      cnRweb.Execute sSQL
'
'      sSQL = "UPDATE tbl_Unit_Conversions SET InternalUnits_Id=565,MetricUnits_Id=568,ImperialUnits_Id=569,API_Units_Id=569,CustomUnits_Id=569,Unit_Cat_Id=85,HasNoUnits=0 "
'      sSQL = sSQL & " WHERE TableName='tblMLData' AND FieldName='WOB'"
'      sSQL = sSQL & " AND (Unit_Cat_Id=0 OR Unit_Cat_Id IS NULL)"
'      cnRweb.Execute sSQL
'
'   End If
   
'   If App.Major = 5 And App.Minor >= 4 Then
'
'         bContinue = False
'         sSQL = "SELECT Unit_Id FROM Posc_conv WHERE ref_customary_unit_of_measure='klbf'"
'         Set rs = New ADODB.Recordset
'         rs.Open sSQL, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
'         If rs.State = adStateOpen Then
'            If rs.EOF Then
'               bContinue = True
'            End If
'         End If
'         ReleaseObject rs
'
'         '/* Add reference unit */
'         If bContinue Then
'            bContinue = False
'            sSQL = "SELECT MAX(unit_id) FROM posc_conv"
'            Set rs = New ADODB.Recordset
'            rs.Open sSQL, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
'            If rs.State = adStateOpen Then
'               If Not rs.EOF Then
'                  If Not IsNull(rs.Fields(0).Value) Then
'                     lUnitID = rs.Fields(0).Value + 1
'                     bContinue = True
'                  End If
'               End If
'            End If
'            ReleaseObject rs
'         End If
'
'         If bContinue Then
'            bContinue = False
'            sSQL = "INSERT INTO Posc_conv "
'            sSQL = sSQL & " (ref_customary_unit_of_measure,ref_si_unit_of_measure,factor_a,factor_b,factor_c,factor_d,Unit_Id)"
'            sSQL = sSQL & " VALUES ('klbf','N',0,4.44822,0.001,0.0," & lUnitID & ")"
'            cnRweb.Execute sSQL
'            bContinue = True
'         End If
'
'         '/* Find Category */
'         If bContinue Then
'            bContinue = False
'            sSQL = "SELECT Unit_Cat_Id FROM LU_Unit_Categories "
'            sSQL = sSQL & " WHERE Unit_Cat_Name='force'"
'            Set rs = New ADODB.Recordset
'            rs.Open sSQL, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
'            If rs.State = adStateOpen Then
'               If Not rs.EOF Then
'                  If Not IsNull(rs.Fields(0).Value) Then
'                     lUnitCatID = rs.Fields(0).Value
'                     bContinue = True
'                  End If
'               End If
'            End If
'            ReleaseObject rs
'         End If
'
'
'         '/* Assign Unit to Category */
'         If bContinue Then
'            bContinue = False
'            sSQL = "SELECT MAX(LU_Id) FROM LU_Units"
'            Set rs = New ADODB.Recordset
'            rs.Open sSQL, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
'            If rs.State = adStateOpen Then
'               If Not rs.EOF Then
'                  If Not IsNull(rs.Fields(0).Value) Then
'                     lLUID = rs.Fields(0).Value + 1
'                     bContinue = True
'                  End If
'               End If
'            End If
'            ReleaseObject rs
'         End If
'
'         If bContinue Then
'            bContinue = False
'            sSQL = "INSERT INTO LU_Units "
'            sSQL = sSQL & " (LU_Id,Unit_Id,Unit_Cat_Id,Unit_Name,Unit_LongName,SI_Flag) "
'            sSQL = sSQL & " VALUES (" & lLUID & "," & lUnitID & "," & lUnitCatID & ",'klbf','kilo pounds force',0) "
'            cnRweb.Execute sSQL
'            bContinue = True
'         End If
'
'         '/* Set Field Units */
'         If bContinue Then
'            bContinue = False
'            sSQL = "UPDATE tbl_Unit_Conversions "
'            sSQL = sSQL & " SET ImperialUnits_Id=" & lLUID & ",API_Units_Id=" & lLUID & ",CustomUnits_Id=" & lLUID
'            sSQL = sSQL & " WHERE (TableName='BitRunData'"
'            sSQL = sSQL & " AND (FieldName='Min_WOB'"
'            sSQL = sSQL & "    OR FieldName='Max_WOB'"
'            sSQL = sSQL & "    OR FieldName='Avg_WOB' ))"
'            sSQL = sSQL & " OR (TableName='tblMLData' AND FieldName='WOB')"
'            cnRweb.Execute sSQL
'            bContinue = True
'         End If
'   End If
   
'   If App.Major = 5 And App.Minor >= 6 Then
'      sSQL = "ALTER TABLE Well_Table ADD " _
'         & " CONSTRAINT FK_Well_Table_Well_Projects FOREIGN KEY (Project_ID) " _
'         & "  REFERENCES Well_Projects (Project_ID) NOT FOR REPLICATION"
'      cnRweb.Execute sSQL
'   End If
'
'   If App.Major = 5 And App.Minor >= 6 Then
'      sSQL = "ALTER TABLE Well_Table ADD " _
'         & " CONSTRAINT FK_Well_Table_Well_Projects FOREIGN KEY (Project_ID) " _
'         & "  REFERENCES Well_Projects (Project_ID) NOT FOR REPLICATION"
'      cnRweb.Execute sSQL
'
'      sSQL = "ALTER TABLE LWD_HOLE_DATA WITH NOCHECK ADD " _
'         & " CONSTRAINT FK_LWD_HOLE_DATA_LWD_HEADER FOREIGN KEY (LWDHeader_ID) " _
'         & "  REFERENCES LWD_HEADER (LWDHeader_ID) NOT FOR REPLICATION"
'      cnRweb.Execute sSQL
'      sSQL = "ALTER TABLE LWD_TIME_DATA WITH NOCHECK ADD " _
'         & " CONSTRAINT FK_LWD_TIME_DATA_LWD_HEADER FOREIGN KEY (LWDHeader_ID) " _
'         & "  REFERENCES LWD_HEADER (LWDHeader_ID) NOT FOR REPLICATION"
'      cnRweb.Execute sSQL
'      sSQL = "ALTER TABLE LWD_TELEMETRY WITH NOCHECK ADD " _
'         & " CONSTRAINT FK_LWD_TELEMETRY_LWD_HEADER FOREIGN KEY (LWDHeader_ID) " _
'         & "  REFERENCES LWD_HEADER (LWDHeader_ID) NOT FOR REPLICATION"
'      cnRweb.Execute sSQL
'      sSQL = "ALTER TABLE LWD_OPS WITH NOCHECK ADD " _
'         & " CONSTRAINT FK_LWD_OPS_LWD_HEADER FOREIGN KEY (LWDHeader_ID) " _
'         & "  REFERENCES LWD_HEADER (LWDHeader_ID) NOT FOR REPLICATION"
'      cnRweb.Execute sSQL
'      sSQL = "ALTER TABLE LWD_TOOLS WITH NOCHECK ADD " _
'         & " CONSTRAINT FK_LWD_TOOLS_LWD_HEADER FOREIGN KEY (LWDHeader_ID) " _
'         & "  REFERENCES LWD_HEADER (LWDHeader_ID) NOT FOR REPLICATION"
'      cnRweb.Execute sSQL
'
'      sSQL = "ALTER TABLE LWD_DATA_ACQUISITION WITH NOCHECK ADD " _
'         & " CONSTRAINT FK_DATA_ACQUISITION_LWD_TOOLS FOREIGN KEY (Tool_ID) " _
'         & "  REFERENCES LWD_TOOLS (Tool_ID) NOT FOR REPLICATION"
'      cnRweb.Execute sSQL
'      sSQL = "ALTER TABLE LWD_TOOL_FAILURE WITH NOCHECK ADD " _
'         & " CONSTRAINT FK_TOOL_FAILURE_LWD_TOOLS FOREIGN KEY (Tool_ID) " _
'         & "  REFERENCES LWD_TOOLS (Tool_ID) NOT FOR REPLICATION"
'      cnRweb.Execute sSQL
'   End If
   
  
'Clean up points
'Dim sCurPVGAuto As String
'Dim sCurPointID As String
'
'   sSQL = "SELECT PVGAuto,PointID"
'   sSQL = sSQL & " FROM WLPView_GradientPoints"
'   sSQL = sSQL & " ORDER BY PVGAuto,PointID"
'
'   Set ors = New ADODB.Recordset
'   RWEB_Open
'   ors.Open sSQL, cnRweb, adOpenForwardOnly, adLockBatchOptimistic, adCmdText
'   If ors.State = adStateOpen Then
'      Do While Not ors.EOF
'         If ors.Fields("PVGAuto").Value <> sCurPVGAuto Then
'            sCurPVGAuto = ors.Fields("PVGAuto").Value
'            sCurPointID = ""
'         End If
'
'         If ors.Fields("PointID").Value <> sCurPointID Then
'            sCurPointID = ors.Fields("PointID").Value
'         Else
'            ors.Delete
'         End If
'
'         ors.MoveNext
'      Loop
'   End If
'   ors.UpdateBatch

   

   'ShowStatus "Checking Constraints"
   ShowStatus "Checking Constraints"
'   'Fixing invalid Replication setting for constraints on LWD_HEADER
   On Error Resume Next
'   Set oSrv = New SQLDMO.SQLServer
'   If Err.Number <> 0 Then
'      GoTo FinishedLWDKeys
'   End If
'
'   'Time lag connecting to server
'   On Error Resume Next
'   oSrv.Connect cnRweb.Properties("Data Source").Value, cnRweb.Properties("User ID").Value, cnRweb.Properties("Password").Value
'   If Err.Number <> 0 Then
'      GoTo FinishedLWDKeys
'   End If
'
'   'Time lag to get database
'   Err.Clear
'   Set oDB = oSrv.Databases(cnRweb.Properties("Initial Catalog").Value)
'   If Err.Number <> 0 Then
'      GoTo FinishedLWDKeys
'   End If
'
'   On Error Resume Next
'   Set oTable = Nothing
'   lnTables = oDB.Tables.Count
'   For Each oTable In oDB.Tables
'      If oTable.Name = "LWD_HEADER" Then
'         Exit For
'      End If
'   Next
'   Set oTable = oDB.Tables("LWD_Header")
'   If Not (oTable Is Nothing) Then
'      'oTable.Refresh
'      Set oKey = Nothing
'      lnTables = oTable.Keys.Count
'      For Each oKey In oTable.Keys
'         If oKey.Name = "FK_LWD_HEADER_MUD_DATA" Then
'            Exit For
'         End If
'      Next
'      Set oKey = oTable.Keys("FK_LWD_HEADER_MUD_DATA")
'      If Not (oKey Is Nothing) Then
'         If oKey.ExcludeReplication <> True Then
'            'oKey.ExcludeReplication = True
            
            bRebuildConstraint = True

            lObjectID = 0
            Set ors = Nothing
            sSql = "SELECT id FROM sysobjects WHERE NAME='FK_LWD_HEADER_MUD_DATA'"
            Set ors = cnRweb.Execute(sSql)
            If Not (ors Is Nothing) Then
               If Not ors.EOF Then
                  If Not IsNull(ors.Fields(0).value) Then
                     lObjectID = ors.Fields(0).value
                  End If
               End If
            End If
            
            If lObjectID <> 0 Then
               Set ors = Nothing
               sSql = "SELECT OBJECTPROPERTY(" & lObjectID & ",'CnstIsNotRepl')"
               Set ors = cnRweb.Execute(sSql)
               If Not (ors Is Nothing) Then
                  If Not ors.EOF Then
                     If Not IsNull(ors.Fields(0).value) Then
                        If ors.Fields(0).value = 1 Then
                           bRebuildConstraint = False    'Constraint is OK
                        End If
                     End If
                  End If
               End If
            End If
            Set ors = Nothing
            
            If bRebuildConstraint And lObjectID <> 0 Then
               sSql = "ALTER TABLE LWD_HEADER DROP CONSTRAINT FK_LWD_HEADER_MUD_DATA"
               cnRweb.Execute sSql
         
               sSql = " ALTER TABLE LWD_HEADER WITH NOCHECK ADD CONSTRAINT"
               sSql = sSql & "    FK_LWD_HEADER_MUD_DATA FOREIGN KEY"
               sSql = sSql & "    ("
               sSql = sSql & "    MudData_ID"
               sSql = sSql & "    ) REFERENCES MUD_DATA"
               sSql = sSql & "    ("
               sSql = sSql & "    MudData_ID"
               sSql = sSql & "    ) NOT FOR REPLICATION"
               cnRweb.Execute sSql
            End If
            
            
'         End If
'      End If
'
'      Set oKey = Nothing
'      Set oKey = oTable.Keys("FK_LWD_HEADER_tblSideTrack")
'      If Not (oKey Is Nothing) Then
'         If oKey.ExcludeReplication <> True Then
'            'oKey.ExcludeReplication = True
            
            bRebuildConstraint = True
            lObjectID = 0
            Set ors = Nothing
            sSql = "SELECT id FROM sysobjects WHERE NAME='FK_LWD_HEADER_tblSideTrack'"
            Set ors = cnRweb.Execute(sSql)
            If Not (ors Is Nothing) Then
               If Not ors.EOF Then
                  If Not IsNull(ors.Fields(0).value) Then
                     lObjectID = ors.Fields(0).value
                  End If
               End If
            End If
            
            If lObjectID <> 0 Then
               Set ors = Nothing
               sSql = "SELECT OBJECTPROPERTY(" & lObjectID & ",'CnstIsNotRepl')"
               Set ors = cnRweb.Execute(sSql)
               If Not (ors Is Nothing) Then
                  If Not ors.EOF Then
                     If Not IsNull(ors.Fields(0).value) Then
                        If ors.Fields(0).value = 1 Then
                           bRebuildConstraint = False    'Constraint is OK
                        End If
                     End If
                  End If
               End If
            End If
            Set ors = Nothing

            If bRebuildConstraint And lObjectID <> 0 Then
               sSql = "ALTER TABLE LWD_HEADER DROP CONSTRAINT FK_LWD_HEADER_tblSideTrack"
               cnRweb.Execute sSql
         
               sSql = " ALTER TABLE LWD_HEADER WITH NOCHECK ADD CONSTRAINT"
               sSql = sSql & "    FK_LWD_HEADER_tblSideTrack FOREIGN KEY"
               sSql = sSql & "    ("
               sSql = sSql & "    Hole_ID"
               sSql = sSql & "    ) REFERENCES tblSideTrack"
               sSql = sSql & "    ("
               sSql = sSql & "    HoleID"
               sSql = sSql & "    ) NOT FOR REPLICATION"
               cnRweb.Execute sSql
            End If

'         End If
'      End If
'   End If
   
'   'Check for duplication of constraints on LWD_TOOL_FAILURE
'   On Error Resume Next
'   Set oTable = Nothing
'   Set oTable = oDB.Tables("LWD_TOOL_FAILURE")
'   If Not (oTable Is Nothing) Then
'      Set oKey = Nothing
'      Set oKey = oTable.Keys("FK_LWD_TOOL_FAILURE_LWD_TOOLS")
'      If Not (oKey Is Nothing) Then
'         Set oKey = Nothing
'         Set oKey = oTable.Keys("FK_TOOL_FAILURE_LWD_TOOLS")
'         If Not (oKey Is Nothing) Then
            'sSQL = "ALTER TABLE " & oTable.Name & " DROP CONSTRAINT " & oKey.Name
            sSql = "ALTER TABLE LWD_TOOL_FAILURE DROP CONSTRAINT FK_LWD_TOOL_FAILURE_LWD_TOOLS"
            cnRweb.Execute sSql
'         End If
'      End If
'   End If
'
'   oSrv.Disconnect

FinishedLWDKeys:
   
   On Error GoTo err_handler
   

ShowStatus "Checking Replication Strategy"
   CheckReplicationSubscriber

'   If Not bReplSubscription Then
'      sSQL = "if exists (select * from dbo.sysobjects where id = object_id(N'[dbo].[WLPView_Plot]') and OBJECTPROPERTY(id, N'IsUserTable') = 1) "
'      sSQL = sSQL & " ALTER TABLE dbo.WLPView_Plot ADD "
'      sSQL = sSQL & "   LegendOffsetX float(53) NULL,"
'      sSQL = sSQL & "   LegendOffsetY float(53) NULL,"
'      sSQL = sSQL & "   LabelOffsetX float(53) NULL,"
'      sSQL = sSQL & "   LabelOffsetY float(53) NULL"
'      cnRweb.Execute sSQL
'   End If
'
'   If App.Major = 5 And App.Minor >= 8 Then
'
'      sSQL = "ALTER TABLE WLPView ADD " _
'         & " CONSTRAINT FK_WLPView_Wireline_Run_Table FOREIGN KEY (WRAuto) " _
'         & "  REFERENCES Wireline_Run_Table (WRAuto) NOT FOR REPLICATION"
'      cnRweb.Execute sSQL
'
'      sSQL = "ALTER TABLE WLPView_Plot ADD " _
'         & " CONSTRAINT FK_WLPView_Plot_WLPView FOREIGN KEY (PVAuto) " _
'         & "  REFERENCES WLPView (PVAuto) NOT FOR REPLICATION"
'      cnRweb.Execute sSQL
'
'      sSQL = "ALTER TABLE WLPView_PlotAxis ADD " _
'         & " CONSTRAINT FK_WLPView_Plot_Axis_WLPView_Plot FOREIGN KEY (PVPAuto) " _
'         & "  REFERENCES WLPView_Plot (PVPAuto) NOT FOR REPLICATION"
'      cnRweb.Execute sSQL
'
'      sSQL = "ALTER TABLE WLPView_PlotSeries ADD " _
'         & " CONSTRAINT FK_WLPView_Plot_Series_WLPView_Plot FOREIGN KEY (PVPAuto) " _
'         & "  REFERENCES WLPView_Plot (PVPAuto) NOT FOR REPLICATION"
'      cnRweb.Execute sSQL
'
'      sSQL = "ALTER TABLE WLPView_Fonts ADD " _
'         & " CONSTRAINT FK_WLPView_Fonts_WLPView FOREIGN KEY (PVAuto) " _
'         & "  REFERENCES WLPView (PVAuto) NOT FOR REPLICATION"
'      cnRweb.Execute sSQL
'
'      sSQL = "ALTER TABLE WLPView_Line ADD " _
'         & " CONSTRAINT FK_WLPView_Line_WLPView FOREIGN KEY (PVAuto) " _
'         & "  REFERENCES WLPView (PVAuto) NOT FOR REPLICATION"
'      cnRweb.Execute sSQL
'
'      sSQL = "ALTER TABLE WLPView_Text ADD " _
'         & " CONSTRAINT FK_WLPView_Text_WLPView FOREIGN KEY (PVAuto) " _
'         & "  REFERENCES WLPView (PVAuto) NOT FOR REPLICATION"
'      cnRweb.Execute sSQL
'
'      sSQL = "ALTER TABLE WLPView_DataRun ADD " _
'         & " CONSTRAINT FK_WLPView_DataRun_WLPView FOREIGN KEY (PVAuto) " _
'         & "  REFERENCES WLPView (PVAuto) NOT FOR REPLICATION"
'      cnRweb.Execute sSQL
'
'      sSQL = "ALTER TABLE WLPView_Gradient ADD " _
'         & " CONSTRAINT FK_WLPView_Gradient_WLPView FOREIGN KEY (PVAuto) " _
'         & "  REFERENCES WLPView (PVAuto) NOT FOR REPLICATION"
'      cnRweb.Execute sSQL
'
'      sSQL = "ALTER TABLE WLPView_GradientPoints ADD " _
'         & " CONSTRAINT FK_WLPView_GradientPoints_WLPView_Gradient FOREIGN KEY (PVGAuto) " _
'         & "  REFERENCES WLPView_Gradient (PVGAuto) NOT FOR REPLICATION"
'      cnRweb.Execute sSQL
'
'      sSQL = "ALTER TABLE Discuss ADD " _
'         & " CONSTRAINT FK_Discuss_tblSideTrack FOREIGN KEY (HoleID) " _
'         & "  REFERENCES tblSideTrack (HoleID) NOT FOR REPLICATION"
'      cnRweb.Execute sSQL
   
   
'   End If
'   If Not bReplSubscription Then
'      If Not UnitExists("Dir_Survey_Hdr", "CL_For_DogLeg") Then
'         sUnitSQL = "INSERT INTO tbl_Unit_Conversions (TableName,FieldName,InternalUnits_Id,MetricUnits_Id,ImperialUnits_Id,API_Units_Id,CustomUnits_Id,Unit_Cat_Id,HasNoUnits) VALUES"
'         sSQL = sUnitSQL & " ('Dir_Survey_Hdr','CL_For_DogLeg',698,698,709,709,698,105,0)"
'         cnRweb.Execute sSQL
'      End If
'
'      'Execute sSQL & " ('Dir_Survey_Header','Top_Depth_MD',698,698,709,709,698,105,0)"
'      If Not UnitExists("Dir_Survey_Hdr", "Top_Depth_MD") Then
'         sUnitSQL = "INSERT INTO tbl_Unit_Conversions (TableName,FieldName,InternalUnits_Id,MetricUnits_Id,ImperialUnits_Id,API_Units_Id,CustomUnits_Id,Unit_Cat_Id,HasNoUnits) VALUES"
'         sSQL = sUnitSQL & " ('Dir_Survey_Hdr','Top_Depth_MD',698,698,709,709,698,105,0)"
'         cnRweb.Execute sSQL
'      End If
'      'Execute sSQL & " ('Dir_Survey_Header','Base_Depth_MD',698,698,709,709,698,105,0)"
'      If Not UnitExists("Dir_Survey_Hdr", "Base_Depth_MD") Then
'         sUnitSQL = "INSERT INTO tbl_Unit_Conversions (TableName,FieldName,InternalUnits_Id,MetricUnits_Id,ImperialUnits_Id,API_Units_Id,CustomUnits_Id,Unit_Cat_Id,HasNoUnits) VALUES"
'         sSQL = sUnitSQL & " ('Dir_Survey_Hdr','Base_Depth_MD',698,698,709,709,698,105,0)"
'         cnRweb.Execute sSQL
'      End If
'      'Execute sSQL & " ('Dir_Survey_Header','Top_Depth_TVDRT',698,698,709,709,698,105,0)"
'      If Not UnitExists("Dir_Survey_Hdr", "Top_Depth_TVDRT") Then
'         sUnitSQL = "INSERT INTO tbl_Unit_Conversions (TableName,FieldName,InternalUnits_Id,MetricUnits_Id,ImperialUnits_Id,API_Units_Id,CustomUnits_Id,Unit_Cat_Id,HasNoUnits) VALUES"
'         sSQL = sUnitSQL & " ('Dir_Survey_Hdr','Top_Depth_TVDRT',698,698,709,709,698,105,0)"
'         cnRweb.Execute sSQL
'      End If
'      'Execute sSQL & " ('Dir_Survey_Header','Base_Depth_TVDRT',698,698,709,709,698,105,0)"
'      If Not UnitExists("Dir_Survey_Hdr", "Base_Depth_TVDRT") Then
'         sUnitSQL = "INSERT INTO tbl_Unit_Conversions (TableName,FieldName,InternalUnits_Id,MetricUnits_Id,ImperialUnits_Id,API_Units_Id,CustomUnits_Id,Unit_Cat_Id,HasNoUnits) VALUES"
'         sSQL = sUnitSQL & " ('Dir_Survey_Hdr','Base_Depth_TVDRT',698,698,709,709,698,105,0)"
'         cnRweb.Execute sSQL
'      End If
'      'Execute sSQL & " ('Dir_Survey_Header','Tie_Point_MD',698,698,709,709,698,105,0)"
'      If Not UnitExists("Dir_Survey_Hdr", "Tie_Point_MD") Then
'         sUnitSQL = "INSERT INTO tbl_Unit_Conversions (TableName,FieldName,InternalUnits_Id,MetricUnits_Id,ImperialUnits_Id,API_Units_Id,CustomUnits_Id,Unit_Cat_Id,HasNoUnits) VALUES"
'         sSQL = sUnitSQL & " ('Dir_Survey_Hdr','Tie_Point_MD',698,698,709,709,698,105,0)"
'         cnRweb.Execute sSQL
'      End If
'      'Execute sSQL & " ('Dir_Survey_Header','Tie_Point_TVD',698,698,709,709,698,105,0)"
'      If Not UnitExists("Dir_Survey_Hdr", "Tie_Point_TVD") Then
'         sUnitSQL = "INSERT INTO tbl_Unit_Conversions (TableName,FieldName,InternalUnits_Id,MetricUnits_Id,ImperialUnits_Id,API_Units_Id,CustomUnits_Id,Unit_Cat_Id,HasNoUnits) VALUES"
'         sSQL = sUnitSQL & " ('Dir_Survey_Hdr','Tie_Point_TVD',698,698,709,709,698,105,0)"
'         cnRweb.Execute sSQL
'      End If
'      'Execute sSQL & " ('Dir_Survey_Header','Tie_Point_X_Offset',698,698,709,709,698,105,0)"
'      If Not UnitExists("Dir_Survey_Hdr", "Tie_Point_X_Offset") Then
'         sUnitSQL = "INSERT INTO tbl_Unit_Conversions (TableName,FieldName,InternalUnits_Id,MetricUnits_Id,ImperialUnits_Id,API_Units_Id,CustomUnits_Id,Unit_Cat_Id,HasNoUnits) VALUES"
'         sSQL = sUnitSQL & " ('Dir_Survey_Hdr','Tie_Point_X_Offset',698,698,709,709,698,105,0)"
'         cnRweb.Execute sSQL
'      End If
'      'Execute sSQL & " ('Dir_Survey_Header','Tie_Point_Y_Offset',698,698,709,709,698,105,0)"
'      If Not UnitExists("Dir_Survey_Hdr", "Tie_Point_Y_Offset") Then
'         sUnitSQL = "INSERT INTO tbl_Unit_Conversions (TableName,FieldName,InternalUnits_Id,MetricUnits_Id,ImperialUnits_Id,API_Units_Id,CustomUnits_Id,Unit_Cat_Id,HasNoUnits) VALUES"
'         sSQL = sUnitSQL & " ('Dir_Survey_Hdr','Tie_Point_Y_Offset',698,698,709,709,698,105,0)"
'         cnRweb.Execute sSQL
'      End If
'      'Execute sSQL & " ('Dir_Survey_Header','Tie_Point_Incl',698,698,709,709,698,105,0)"
'      If Not UnitExists("Dir_Survey_Hdr", "Tie_Point_Incl") Then
'         sUnitSQL = "INSERT INTO tbl_Unit_Conversions (TableName,FieldName,InternalUnits_Id,MetricUnits_Id,ImperialUnits_Id,API_Units_Id,CustomUnits_Id,Unit_Cat_Id,HasNoUnits) VALUES"
'         sSQL = sUnitSQL & " ('Dir_Survey_Hdr','Tie_Point_Incl',983,1639,1639,1639,1639,165,0)"
'         cnRweb.Execute sSQL
'      End If
'      If Not UnitExists("Dir_Survey_Hdr", "Tie_Point_Azim") Then
'         sUnitSQL = "INSERT INTO tbl_Unit_Conversions (TableName,FieldName,InternalUnits_Id,MetricUnits_Id,ImperialUnits_Id,API_Units_Id,CustomUnits_Id,Unit_Cat_Id,HasNoUnits) VALUES"
'         sSQL = sUnitSQL & " ('Dir_Survey_Hdr','Tie_Point_Azim',983,1639,1639,1639,1639,165,0)"
'         cnRweb.Execute sSQL
'      End If
'      If Not UnitExists("Dir_Survey_Hdr", "Magnetic_Decl") Then
'         sUnitSQL = "INSERT INTO tbl_Unit_Conversions (TableName,FieldName,InternalUnits_Id,MetricUnits_Id,ImperialUnits_Id,API_Units_Id,CustomUnits_Id,Unit_Cat_Id,HasNoUnits) VALUES"
'         sSQL = sUnitSQL & " ('Dir_Survey_Hdr','Magnetic_Decl',983,1639,1639,1639,1639,165,0)"
'         cnRweb.Execute sSQL
'      End If
'      If Not UnitExists("Dir_Survey_Hdr", "Vert_Sect_Plane") Then
'         sUnitSQL = "INSERT INTO tbl_Unit_Conversions (TableName,FieldName,InternalUnits_Id,MetricUnits_Id,ImperialUnits_Id,API_Units_Id,CustomUnits_Id,Unit_Cat_Id,HasNoUnits) VALUES"
'         sSQL = sUnitSQL & " ('Dir_Survey_Hdr','Vert_Sect_Plane',983,1639,1639,1639,1639,165,0)"
'         cnRweb.Execute sSQL
'      End If
'
'
'      'Dir_Survey_Station
'      '===================
'      If Not UnitExists("Dir_Survey_Station", "Survey_Depth") Then
'         sUnitSQL = "INSERT INTO tbl_Unit_Conversions (TableName,FieldName,InternalUnits_Id,MetricUnits_Id,ImperialUnits_Id,API_Units_Id,CustomUnits_Id,Unit_Cat_Id,HasNoUnits) VALUES"
'         sSQL = sUnitSQL & " ('Dir_Survey_Station','Survey_Depth',698,698,709,709,698,105,0)"
'         cnRweb.Execute sSQL
'      End If
'      'Execute sSQL & " ('Dir_Survey_Station','TVDRT',698,698,709,709,698,105,0)"
'      If Not UnitExists("Dir_Survey_Station", "TVDRT") Then
'         sUnitSQL = "INSERT INTO tbl_Unit_Conversions (TableName,FieldName,InternalUnits_Id,MetricUnits_Id,ImperialUnits_Id,API_Units_Id,CustomUnits_Id,Unit_Cat_Id,HasNoUnits) VALUES"
'         sSQL = sUnitSQL & " ('Dir_Survey_Station','TVDRT',698,698,709,709,698,105,0)"
'         cnRweb.Execute sSQL
'      End If
'      'Execute sSQL & " ('Dir_Survey_Station','TVDSS',698,698,709,709,698,105,0)"
'      If Not UnitExists("Dir_Survey_Station", "TVDSS") Then
'         sUnitSQL = "INSERT INTO tbl_Unit_Conversions (TableName,FieldName,InternalUnits_Id,MetricUnits_Id,ImperialUnits_Id,API_Units_Id,CustomUnits_Id,Unit_Cat_Id,HasNoUnits) VALUES"
'         sSQL = sUnitSQL & " ('Dir_Survey_Station','TVDSS',698,698,709,709,698,105,0)"
'         cnRweb.Execute sSQL
'      End If
'      'Execute sSQL & " ('Dir_Survey_Station','Local_X',698,698,709,709,698,105,0)"
'      If Not UnitExists("Dir_Survey_Station", "Local_X") Then
'         sUnitSQL = "INSERT INTO tbl_Unit_Conversions (TableName,FieldName,InternalUnits_Id,MetricUnits_Id,ImperialUnits_Id,API_Units_Id,CustomUnits_Id,Unit_Cat_Id,HasNoUnits) VALUES"
'         sSQL = sUnitSQL & " ('Dir_Survey_Station','Local_X',698,698,709,709,698,105,0)"
'         cnRweb.Execute sSQL
'      End If
'      'Execute sSQL & " ('Dir_Survey_Station','Local_Y',698,698,709,709,698,105,0)"
'      If Not UnitExists("Dir_Survey_Station", "Local_Y") Then
'         sUnitSQL = "INSERT INTO tbl_Unit_Conversions (TableName,FieldName,InternalUnits_Id,MetricUnits_Id,ImperialUnits_Id,API_Units_Id,CustomUnits_Id,Unit_Cat_Id,HasNoUnits) VALUES"
'         sSQL = sUnitSQL & " ('Dir_Survey_Station','Local_Y',698,698,709,709,698,105,0)"
'         cnRweb.Execute sSQL
'      End If
'
'      'Execute sSQL & " ('Dir_Survey_Station','Inclination',983,1639,1639,1639,1639,165,0)"
'      If Not UnitExists("Dir_Survey_Station", "Inclination") Then
'         sUnitSQL = "INSERT INTO tbl_Unit_Conversions (TableName,FieldName,InternalUnits_Id,MetricUnits_Id,ImperialUnits_Id,API_Units_Id,CustomUnits_Id,Unit_Cat_Id,HasNoUnits) VALUES"
'         sSQL = sUnitSQL & " ('Dir_Survey_Station','Inclination',983,1639,1639,1639,1639,165,0)"
'         cnRweb.Execute sSQL
'      End If
'      'Execute sSQL & " ('Dir_Survey_Station','Azimuth',983,1639,1639,1639,1639,165,0)"
'      If Not UnitExists("Dir_Survey_Station", "Azimuth") Then
'         sUnitSQL = "INSERT INTO tbl_Unit_Conversions (TableName,FieldName,InternalUnits_Id,MetricUnits_Id,ImperialUnits_Id,API_Units_Id,CustomUnits_Id,Unit_Cat_Id,HasNoUnits) VALUES"
'         sSQL = sUnitSQL & " ('Dir_Survey_Station','Azimuth',983,1639,1639,1639,1639,165,0)"
'         cnRweb.Execute sSQL
'      End If
'      'Execute sSQL & " ('Dir_Survey_Station','Vert_Section',983,1639,1639,1639,1639,165,0)"
'      If Not UnitExists("Dir_Survey_Station", "Vert_Section") Then
'         sUnitSQL = "INSERT INTO tbl_Unit_Conversions (TableName,FieldName,InternalUnits_Id,MetricUnits_Id,ImperialUnits_Id,API_Units_Id,CustomUnits_Id,Unit_Cat_Id,HasNoUnits) VALUES"
'         sSQL = sUnitSQL & " ('Dir_Survey_Station','Vert_Section',698,698,709,709,698,105,0)"
'         cnRweb.Execute sSQL
'      End If
'
'      If Not UnitExists("Dir_Survey_Station", "Build_Rate") Then
'         sUnitSQL = "INSERT INTO tbl_Unit_Conversions (TableName,FieldName,InternalUnits_Id,MetricUnits_Id,ImperialUnits_Id,API_Units_Id,CustomUnits_Id,Unit_Cat_Id,HasNoUnits) VALUES"
'         sSQL = sUnitSQL & " ('Dir_Survey_Station','Build_Rate',275,276,277,277,276,42,0)"
'         cnRweb.Execute sSQL
'      End If
'      If Not UnitExists("Dir_Survey_Station", "Walk_Rate") Then
'         sUnitSQL = "INSERT INTO tbl_Unit_Conversions (TableName,FieldName,InternalUnits_Id,MetricUnits_Id,ImperialUnits_Id,API_Units_Id,CustomUnits_Id,Unit_Cat_Id,HasNoUnits) VALUES"
'         sSQL = sUnitSQL & " ('Dir_Survey_Station','Walk_Rate',275,276,277,277,276,42,0)"
'         cnRweb.Execute sSQL
'      End If
'      If Not UnitExists("Dir_Survey_Station", "DLS") Then
'         sUnitSQL = "INSERT INTO tbl_Unit_Conversions (TableName,FieldName,InternalUnits_Id,MetricUnits_Id,ImperialUnits_Id,API_Units_Id,CustomUnits_Id,Unit_Cat_Id,HasNoUnits) VALUES"
'         sSQL = sUnitSQL & " ('Dir_Survey_Station','DLS',275,276,277,277,276,42,0)"
'         cnRweb.Execute sSQL
'      End If
'   End If
   
   
'   sSQL = "ALTER TABLE Well_Table ADD CONSTRAINT Well_Table_Sequence_PK PRIMARY KEY nonclustered (Seq)"
'   cnRweb.Execute sSQL
'
'   sSQL = "ALTER TABLE tblSidetrack ADD CONSTRAINT tblSidetrack_HoleID_PK PRIMARY KEY nonclustered (HoleID)"
'   cnRweb.Execute sSQL
'
'   sSQL = "alter table tblSideTrack "
'   sSQL = sSQL & " add constraint Well_Table_tblSideTrack_FK1 foreign key (WellID) "
'   sSQL = sSQL & "  References Well_Table(Seq)  ON DELETE CASCADE"
'   cnRweb.Execute sSQL
exit_sub:
    'ReleaseObject rs
'   ReleaseObject oKey
'   ReleaseObject oTable
'   ReleaseObject oDB
'   ReleaseObject oSrv
   
    ReleaseObject ors
    RWEB_Close
    Exit Sub
    
err_handler:
    'LogError Err.Number, Err.Description, "modMain.CheckSchema"
   If Err.Number = &H80040E14 Then
      'DEFAULT already exists
      'Object already named
      Resume Next
   End If
   
   If Err.Number = &H80040E2F Then
      'Conflicted with foreign key constraint
      Resume Next
   End If
   
MsgBox "Unexpected Error: " & Err.Number & vbCrLf & vbCrLf & Err.Description, vbOKOnly, "Check Schema"
   Resume exit_sub
 Resume
End Sub


Private Function UnitExists(sTableName As String, sFieldName As String) As Boolean
Dim sSql As String
Dim ors As ADODB.Recordset

   UnitExists = False
   
   On Error GoTo err_handler
   
   RWEB_Open
   sSql = "SELECT InternalUnits_Id FROM tbl_Unit_Conversions WHERE TableName=" & SqlChar(sTableName) & " AND FieldName=" & SqlChar(sFieldName)
   Set ors = New ADODB.Recordset
   ors.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
   If ors.State = adStateOpen Then
      If Not ors.EOF Then
         UnitExists = True
      End If
   End If
   
exit_function:
   ReleaseObject ors
   Exit Function
   
err_handler:
   GoTo exit_function
End Function


Public Sub TranslucencyInit(hwnd As Long)
Dim NormalWindowStyle As Long
Dim lRes As Long
Dim bool As Boolean

Exit Sub
   GetWindowsVersion bool
   If Not bool Then Exit Sub
   
   NormalWindowStyle = GetWindowLong(hwnd, GWL_EXSTYLE)    'FrmTrans.hWnd
   lRes = SetWindowLong(hwnd, GWL_EXSTYLE, NormalWindowStyle Or WS_EX_LAYERED) 'FrmTrans.hWnd
   
   
   'NormalWindowStyle = GetWindowLong(hWnd, GWL_EXSTYLE)    'FrmTrans.hWnd
   'If (NormalWindowStyle And WS_EX_LAYERED) = WS_EX_LAYERED Then
   '   'IsLayeredWindow = True
   'Else
   '   MsgBox "Not Layered Window"
   'End If
   'sets the transparency level
   'SetLayeredWindowAttributes hWnd, 0, 255 * (1 - (Val(TransSlider.Value) / 100)), LWA_ALPHA 'FrmTrans.hWnd
   
   Dim lError As Long
Dim buffer As String

    If lRes = 0 Then
      
      lError = GetLastError()
      'Create a string buffer
      buffer = Space(200)
      'Set the error number
'      SetLastError ERROR_BAD_USERNAME
      'Format the message string
      FormatMessage FORMAT_MESSAGE_FROM_SYSTEM, ByVal 0&, lError, LANG_NEUTRAL, buffer, 200, ByVal 0&
      'Show the message
      If lError <> 0 Then
         MsgBox buffer
      End If
    End If

End Sub


Public Sub TranslucencyTerminate(hwnd As Long)
Dim bool As Boolean

Exit Sub
   GetWindowsVersion bool
   If Not bool Then Exit Sub
   
    SetWindowLong hwnd, GWL_EXSTYLE, GetWindowLong(hwnd, GWL_EXSTYLE) And Not (WS_EX_LAYERED)
End Sub


Public Sub TranslucencyPercent(hwnd As Long, iPercent As Integer)
'this is the scroller thing. its set to _Scroll rather than _Change so
'that you see the effect instantly. if you don't want that (less processor
'usage) then just use _Change.
Dim lRes As Long
Dim lError As Long
Dim buffer As String
DoEvents
    
Exit Sub
    'sets the transparency level
    lRes = SetLayeredWindowAttributes(hwnd, 0, CByte(255 * (1 - (iPercent / 100))), LWA_ALPHA)  'FrmTrans.hWnd
    If lRes = 0 Then
      
      lError = GetLastError()
      'Create a string buffer
      buffer = Space(200)
      'Set the error number
'      SetLastError ERROR_BAD_USERNAME
      'Format the message string
      FormatMessage FORMAT_MESSAGE_FROM_SYSTEM, ByVal 0&, lError, LANG_NEUTRAL, buffer, 200, ByVal 0&
      'Show the message
      If lError <> 0 Then
         MsgBox buffer
      End If
    End If
End Sub


Public Sub ShowSplashScreen(Modal, Optional OwnerForm)
'Dim iTansVal As Integer
'Dim iTimerVal As Integer
'
'   iTansVal = 100
   If App.LogMode <> 0 Then
'      TranslucencyInit frmSplash.hwnd     'Don't set if in source
   End If
'   TranslucencyPercent frmSplash.hWnd, iTansVal
If Not bFileGenerationMode Then
   If Modal = vbModal Then
      frmSplash.Show vbModal, OwnerForm
   Else
      frmSplash.Show vbModeless
   End If
   DoEvents
End If
'   Do While iTansVal > 0
'      iTansVal = iTansVal - 1
'      TranslucencyPercent frmSplash.hWnd, CInt(iTansVal)
'
'      iTimerVal = 500
'      Do While iTimerVal > 0
'         iTimerVal = iTimerVal - 1
'         DoEvents
'      Loop
'   Loop
'   TranslucencyTerminate frmSplash.hWnd
End Sub


Public Sub RemoveSplashScreen()
Dim iTansVal As Integer
Dim iTimerVal As Integer

Exit Sub
   iTansVal = 0
   'TranslucencyInit frmSplash.hWnd
   TranslucencyPercent frmSplash.hwnd, iTansVal

   Do While iTansVal < 100
      iTansVal = iTansVal + 1
      TranslucencyPercent frmSplash.hwnd, iTansVal
      
      iTimerVal = 500
      Do While iTimerVal > 0
         iTimerVal = iTimerVal - 1
         DoEvents
      Loop
   Loop
   
   'TranslucencyTerminate frmSplash.hWnd
   'Unload frmSplash
End Sub


Public Sub FadeForm(hwnd As Long, ByVal bFadeIn As Boolean, Optional ByVal bQuick As Boolean = False)
Dim iTansVal As Integer
Dim iTimerVal As Integer
Dim lRes As Long
Dim WinInfo As Long

Exit Sub
   If bFadeIn Then
   iTansVal = 100
      WinInfo = GetWindowLong(hwnd, GWL_EXSTYLE)     'FrmTrans.hWnd
      If Not ((WinInfo And WS_EX_LAYERED) = WS_EX_LAYERED) Then
         Exit Sub
      End If
      
      TranslucencyPercent hwnd, iTansVal
      TranslucencyInit hwnd


'   If Modal = vbModal Then
'      frmSplash.Show vbModal, OwnerForm
'   Else
'      frmSplash.Show vbModeless
'   End If
'   DoEvents
   
      Do While iTansVal > 0
         TranslucencyPercent hwnd, iTansVal
         iTansVal = iTansVal - 3
   
         If Not bQuick Then
            'Sleep 10
            'iTimerVal = 500
            'Do While iTimerVal > 0
            '   iTimerVal = iTimerVal - 1
            '   DoEvents
            'Loop
         End If
      Loop
      'TranslucencyTerminate frmSplash.hWnd
   Else
      WinInfo = GetWindowLong(hwnd, GWL_EXSTYLE)     'FrmTrans.hWnd
      If Not ((WinInfo And WS_EX_LAYERED) = WS_EX_LAYERED) Then
         Exit Sub
      End If
      
      iTansVal = 0
      'TranslucencyInit frmSplash.hWnd
      TranslucencyPercent hwnd, iTansVal
   
      Do While iTansVal < 100
         TranslucencyPercent hwnd, iTansVal
         iTansVal = iTansVal + 3
         
         If Not bQuick Then
            'Sleep 10
            'iTimerVal = 500
            'Do While iTimerVal > 0
            '   iTimerVal = iTimerVal - 1
            '   DoEvents
            'Loop
         End If
      Loop
      
   End If
End Sub


Public Function GetWindowsVersion(ByRef IsWin2000 As Boolean) As String
Dim TheOS As OSVERSIONINFO
Dim strCSDVersion As String

    TheOS.dwOSVersionInfoSize = Len(TheOS)
    GetVersionEx TheOS
    Select Case TheOS.dwPlatformId
    Case VER_PLATFORM_WIN32_WINDOWS
        If TheOS.dwMinorVersion >= 10 Then
            GetWindowsVersion = "Windows 98 version: "
        Else
            GetWindowsVersion = "Windows 95 version: "
        End If
    Case VER_PLATFORM_WIN32_NT
        GetWindowsVersion = "Windows NT version: "
    End Select
   'Extract the Additional Version Information from the string with null char terminator
    If InStr(TheOS.szCSDVersion, Chr(0)) <> 0 Then
        strCSDVersion = ": " & Left(TheOS.szCSDVersion, InStr(TheOS.szCSDVersion, Chr(0)) - 1)
    Else
        strCSDVersion = ""
    End If
    GetWindowsVersion = GetWindowsVersion & TheOS.dwMajorVersion & "." & _
        TheOS.dwMinorVersion & " (Build " & TheOS.dwBuildNumber & strCSDVersion & ")"
    'Set ByRef Parameter
    If TheOS.dwMajorVersion = 5 Then IsWin2000 = True Else IsWin2000 = False

End Function


Public Function SlotInUse(ByVal SlotID As String) As Boolean
Dim sSql As String
Dim rs As ADODB.Recordset

   On Error GoTo err_handler
   sSql = "SELECT COUNT(*) " _
      & " FROM Well_Table " _
      & " WHERE Slot_ID = " & SqlChar(SlotID)
   Set rs = New ADODB.Recordset
   rs.CursorLocation = adUseClient
   RWEB_Open
   rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   If rs.State = adStateOpen Then
      If Not rs.EOF Then
         If Not IsNull(rs.Fields(0).value) Then
            If rs.Fields(0).value > 0 Then
               SlotInUse = True
            End If
         End If
      End If
   End If
   
exit_function:
   ReleaseObject rs
   RWEB_Close
   Exit Function
   
err_handler:
   LogError Err.Number, Err.Description, "modMain" & ".SlotInUse()"
   Resume exit_function
End Function


Public Function InterpolatePoint(ByVal dblDepth As Double, Optional ByVal szSurveyID As String = "", Optional ByVal bBypassMessages As Boolean = False, Optional ByVal decDigit As Byte = 2) As cSurveyPoint
Dim dblDepth_baseUOM As Double
Dim ors As ADODB.Recordset
Dim sSql As String

Dim oPointAbove As PDSISCALC.cSurveyPoint
Dim oPointBelow As PDSISCALC.cSurveyPoint
Dim oNewPoint As PDSISCALC.cSurveyPoint

Dim sDefinitiveID As String
Dim dblVertSectionAzimuth As Double
Dim dblDogLegDistance As Double
Dim oUOM As PDSIUOM.UOM
Dim sngNorthingFactor As Single

   On Error GoTo err_handler

   g_InterpolateError = ""
   
   Set oUOM = New PDSIUOM.UOM
   oUOM.connectionString = cnRweb.connectionString
   oUOM.Load oUOM.connectionString, Cur_DisplayUnit
   '20151008 - Erwin
   'Rounded for calculate TVDRT
   'dblDepth_baseUOM = oUOM.storeY("Dir_Survey_Station", "Survey_Depth", dblDepth)
   dblDepth_baseUOM = Round(oUOM.storeY("Dir_Survey_Station", "Survey_Depth", dblDepth), decDigit)
   
   sSql = "SELECT Dir_Survey_ID,Survey_Name,Survey_Date,Definitive_Survey,CL_for_DogLeg,Vert_Sect_Plane"
   sSql = sSql & " FROM Dir_Survey_Hdr "
   sSql = sSql & " WHERE Well_ID = " & SqlChar(Current.Well.ID)
   sSql = sSql & " AND Hole_ID = " & SqlChar(Current.Well.HoleID)
   If szSurveyID <> "" Then
      sSql = sSql & " AND Dir_Survey_ID=" & SqlChar(szSurveyID)
   Else
      sSql = sSql & " AND Definitive_Survey <> 0"
      sSql = sSql & " AND Definitive_Survey IS NOT NULL"
   End If
   
   Set ors = New ADODB.Recordset
   RWEB_Open
   ors.open sSql, cnRweb
   Set ors.ActiveConnection = Nothing
   RWEB_Close
   
   If ors.State <> adStateOpen Then
      If szSurveyID <> "" Then
         g_InterpolateError = "Survey not found"
         'If Not bBypassMessages Then
            MsgBox g_InterpolateError
         'End If
      Else
         g_InterpolateError = "Definitive Survey not found"
         'If Not bBypassMessages Then
            MsgBox g_InterpolateError
         'End If
      End If
      g_InterpolateError = "FATAL"
      Set InterpolatePoint = Nothing
      GoTo exit_function
   End If
   
   If ors.EOF And ors.BOF Then
      If szSurveyID <> "" Then
         g_InterpolateError = "Survey not found"
         'If Not bBypassMessages Then
            MsgBox g_InterpolateError
         'End If
      Else
         g_InterpolateError = "Definitive Survey not found"
         'If Not bBypassMessages Then
            MsgBox g_InterpolateError
         'End If
      End If
      g_InterpolateError = "FATAL"
      Set InterpolatePoint = Nothing
      GoTo exit_function
   End If
   
   sDefinitiveID = ors.Fields("Dir_Survey_ID").value
   If Not IsNull(ors.Fields("Vert_Sect_Plane").value) Then
      dblVertSectionAzimuth = oUOM.getX("Dir_Survey_Hdr", "Vert_Sect_Plane", ors.Fields("Vert_Sect_Plane").value)
   End If
   If Not IsNull(ors.Fields("CL_for_DogLeg").value) Then
      dblDogLegDistance = oUOM.getX("Dir_Survey_Hdr", "CL_for_DogLeg", ors.Fields("CL_for_DogLeg").value)
   End If

   'Perubahan add field survey depth decimal
   'Add YFC 20140128
   
   '20151008 Erwin
   'sSql = "SELECT Survey_Depth_Dec = convert(decimal(18,6),Survey_Depth), * FROM Dir_Survey_Station "
   sSql = "SELECT Survey_Depth_Dec = convert(decimal(18," & decDigit & "),Survey_Depth), * FROM Dir_Survey_Station "
   sSql = sSql & " WHERE Dir_Survey_ID = " & SqlChar(sDefinitiveID)
   sSql = sSql & " AND (Survey_Point_Type_ID <> " & SqlChar("Int")
   sSql = sSql & " OR Survey_Point_Type_ID IS NULL)"
   sSql = sSql & " ORDER BY Survey_Depth"
   Set ors = New ADODB.Recordset
   RWEB_Open
   ors.open sSql, cnRweb
   Set ors.ActiveConnection = Nothing
   RWEB_Close
   
   Set PDSISCALC.globals = New PDSISCALC.cSurveyGlobals
   Set oPointAbove = New PDSISCALC.cSurveyPoint
   Set oPointBelow = New PDSISCALC.cSurveyPoint
   Set oNewPoint = New PDSISCALC.cSurveyPoint
   
   With PDSISCALC.globals
      .SurveyMethod = 0   'Minimum Curvature
      .VerticalSectionAzimuth = dblVertSectionAzimuth
      '.DogLegDistance = 0 '30
      .DogLegDistance = dblDogLegDistance
      
      .DogLegUnit = 0   'm
      If oUOM.Label("Dir_Survey_Hdr", "CL_For_DogLeg") <> "m" Then
         .DogLegUnit = 1   'ft
         .DogLegDistance = 100
      Else
         .DogLegDistance = 30
      End If
   End With
   
   
   
   'Point Below
   '20151008 Erwin
   'Add
   ors.MoveFirst
   ors.Find "Survey_Depth_Dec> " & dblDepth_baseUOM, , adSearchForward
   If (Not ors.BOF) And (Not ors.EOF) Then
      '20151008 Erwin - Modify
      'oPointBelow.MeasuredDepth = Round(oUOM.getX("Dir_Survey_Station", "Survey_Depth", ors.fields("Survey_Depth").value), 2)
      ''oPointBelow.MeasuredDepth = Round(oUOM.getX("Dir_Survey_Station", "Survey_Depth", ors.fields("Survey_Depth_dec").Value), decDigit)
      oPointBelow.MeasuredDepth = Round(oUOM.getX("Dir_Survey_Station", "Survey_Depth", ors.Fields("Survey_Depth").value), decDigit)
      oPointBelow.Inclination = oUOM.getX("Dir_Survey_Station", "Inclination", ors.Fields("Inclination").value)
      oPointBelow.Azimuth = oUOM.getX("Dir_Survey_Station", "Azimuth", ors.Fields("Azimuth").value)
      If Not IsNull(ors.Fields("TVDRT").value) Then
         oPointBelow.TrueVerticalDepth = oUOM.getX("Dir_Survey_Station", "TVDRT", ors.Fields("TVDRT").value)
      End If
      If Not IsNull(ors.Fields("Vert_Section").value) Then
         oPointBelow.VerticalSection = oUOM.getX("Dir_Survey_Station", "Vert_Section", ors.Fields("Vert_Section").value)
      End If
      
      If Not IsNull(ors.Fields("Local_Y").value) Then
         oPointBelow.NorthSouth = oUOM.getX("Dir_Survey_Station", "Local_Y", ors.Fields("Local_Y").value)
      End If
      If Not IsNull(ors.Fields("Local_X").value) Then
         oPointBelow.EastWest = oUOM.getX("Dir_Survey_Station", "Local_X", ors.Fields("Local_X").value)
      End If
      If Not IsNull(ors.Fields("Walk_Rate").value) Then
         oPointBelow.TurnRate = oUOM.getX("Dir_Survey_Station", "Walk_Rate", ors.Fields("Walk_Rate").value)
      End If
      If Not IsNull(ors.Fields("Build_Rate").value) Then
         oPointBelow.BuildRate = oUOM.getX("Dir_Survey_Station", "Build_Rate", ors.Fields("Build_Rate").value)
      End If
      If Not IsNull(ors.Fields("DLS").value) Then
         oPointBelow.DogLegSeverity = oUOM.getX("Dir_Survey_Station", "DLS", ors.Fields("DLS").value)
      End If
      If Not IsNull(ors.Fields("UTM_Y").value) Then
         oPointBelow.Northing = ors.Fields("UTM_Y").value
         If oPointBelow.Northing < 0 Then
            oPointBelow.Northing = Abs(oPointBelow.Northing)
            sngNorthingFactor = -1
         Else
            sngNorthingFactor = 1
         End If
      End If
      If Not IsNull(ors.Fields("UTM_X").value) Then
         oPointBelow.Easting = ors.Fields("UTM_X").value
      End If
   Else
      '20151008 Erwin - Add
      'Point Below or Equal
      ors.MoveFirst
      ors.Find "Survey_Depth_Dec >=" & dblDepth_baseUOM, , adSearchForward
      If (Not ors.BOF) And (Not ors.EOF) Then
         ''oPointBelow.MeasuredDepth = Round(oUOM.getX("Dir_Survey_Station", "Survey_Depth", ors.fields("Survey_Depth_dec").Value), decDigit)
         oPointBelow.MeasuredDepth = Round(oUOM.getX("Dir_Survey_Station", "Survey_Depth", ors.Fields("Survey_Depth").value), decDigit)
         oPointBelow.Inclination = oUOM.getX("Dir_Survey_Station", "Inclination", ors.Fields("Inclination").value)
         oPointBelow.Azimuth = oUOM.getX("Dir_Survey_Station", "Azimuth", ors.Fields("Azimuth").value)
         If Not IsNull(ors.Fields("TVDRT").value) Then
            oPointBelow.TrueVerticalDepth = oUOM.getX("Dir_Survey_Station", "TVDRT", ors.Fields("TVDRT").value)
         End If
         If Not IsNull(ors.Fields("Vert_Section").value) Then
            oPointBelow.VerticalSection = oUOM.getX("Dir_Survey_Station", "Vert_Section", ors.Fields("Vert_Section").value)
         End If
         
         If Not IsNull(ors.Fields("Local_Y").value) Then
            oPointBelow.NorthSouth = oUOM.getX("Dir_Survey_Station", "Local_Y", ors.Fields("Local_Y").value)
         End If
         If Not IsNull(ors.Fields("Local_X").value) Then
            oPointBelow.EastWest = oUOM.getX("Dir_Survey_Station", "Local_X", ors.Fields("Local_X").value)
         End If
         If Not IsNull(ors.Fields("Walk_Rate").value) Then
            oPointBelow.TurnRate = oUOM.getX("Dir_Survey_Station", "Walk_Rate", ors.Fields("Walk_Rate").value)
         End If
         If Not IsNull(ors.Fields("Build_Rate").value) Then
            oPointBelow.BuildRate = oUOM.getX("Dir_Survey_Station", "Build_Rate", ors.Fields("Build_Rate").value)
         End If
         If Not IsNull(ors.Fields("DLS").value) Then
            oPointBelow.DogLegSeverity = oUOM.getX("Dir_Survey_Station", "DLS", ors.Fields("DLS").value)
         End If
         If Not IsNull(ors.Fields("UTM_Y").value) Then
            oPointBelow.Northing = ors.Fields("UTM_Y").value
            If oPointBelow.Northing < 0 Then
               oPointBelow.Northing = Abs(oPointBelow.Northing)
               sngNorthingFactor = -1
            Else
               sngNorthingFactor = 1
            End If
         End If
         If Not IsNull(ors.Fields("UTM_X").value) Then
            oPointBelow.Easting = ors.Fields("UTM_X").value
         End If
      End If
   End If
   
   'Point Above
   'ors.MoveFirst    ''no need to move cursor to first record, because we will do backward search
   ors.Find "Survey_Depth_Dec<" & dblDepth_baseUOM, , adSearchBackward
   If (Not ors.BOF) And (Not ors.EOF) Then
      '20151008 Erwin - Modify
      'oPointAbove.MeasuredDepth = Round(oUOM.getX("Dir_Survey_Station", "Survey_Depth", ors.fields("Survey_Depth").value), 2)
      ''oPointAbove.MeasuredDepth = Round(oUOM.getX("Dir_Survey_Station", "Survey_Depth", ors.fields("Survey_Depth_dec").Value), decDigit)
      oPointAbove.MeasuredDepth = Round(oUOM.getX("Dir_Survey_Station", "Survey_Depth", ors.Fields("Survey_Depth").value), decDigit)
      oPointAbove.Inclination = oUOM.getX("Dir_Survey_Station", "Inclination", ors.Fields("Inclination").value)
      oPointAbove.Azimuth = oUOM.getX("Dir_Survey_Station", "Azimuth", ors.Fields("Azimuth").value)
      If Not IsNull(ors.Fields("TVDRT").value) Then
         oPointAbove.TrueVerticalDepth = oUOM.getX("Dir_Survey_Station", "TVDRT", ors.Fields("TVDRT").value)
      End If
      If Not IsNull(ors.Fields("Vert_Section").value) Then
         oPointAbove.VerticalSection = oUOM.getX("Dir_Survey_Station", "Vert_Section", ors.Fields("Vert_Section").value)
      End If
      
      If Not IsNull(ors.Fields("Local_Y").value) Then
         oPointAbove.NorthSouth = oUOM.getX("Dir_Survey_Station", "Local_Y", ors.Fields("Local_Y").value)
      End If
      If Not IsNull(ors.Fields("Local_X").value) Then
         oPointAbove.EastWest = oUOM.getX("Dir_Survey_Station", "Local_X", ors.Fields("Local_X").value)
      End If
      If Not IsNull(ors.Fields("Walk_Rate").value) Then
         oPointAbove.TurnRate = oUOM.getX("Dir_Survey_Station", "Walk_Rate", ors.Fields("Walk_Rate").value)
      End If
      If Not IsNull(ors.Fields("Build_Rate").value) Then
         oPointAbove.BuildRate = oUOM.getX("Dir_Survey_Station", "Build_Rate", ors.Fields("Build_Rate").value)
      End If
      If Not IsNull(ors.Fields("DLS").value) Then
         oPointAbove.DogLegSeverity = oUOM.getX("Dir_Survey_Station", "DLS", ors.Fields("DLS").value)
      End If
      If Not IsNull(ors.Fields("UTM_Y").value) Then
         oPointAbove.Northing = ors.Fields("UTM_Y").value
         If oPointAbove.Northing < 0 Then
            oPointAbove.Northing = Abs(oPointAbove.Northing)
            sngNorthingFactor = -1
         Else
            sngNorthingFactor = 1
         End If
      End If
      If Not IsNull(ors.Fields("UTM_X").value) Then
         oPointAbove.Easting = ors.Fields("UTM_X").value
      End If
   Else
      'Point Above or Equal
      '20151008 Erwin - Add
      'ors.MoveFirst       ''no need to move cursor to first record, because we will do backward search
      ors.Find "Survey_Depth_Dec<=" & dblDepth_baseUOM, , adSearchBackward
      If (Not ors.BOF) And (Not ors.EOF) Then
         ''oPointAbove.MeasuredDepth = Round(oUOM.getX("Dir_Survey_Station", "Survey_Depth", ors.fields("Survey_Depth_dec").Value), decDigit)
         oPointAbove.MeasuredDepth = Round(oUOM.getX("Dir_Survey_Station", "Survey_Depth", ors.Fields("Survey_Depth").value), decDigit)
         oPointAbove.Inclination = oUOM.getX("Dir_Survey_Station", "Inclination", ors.Fields("Inclination").value)
         oPointAbove.Azimuth = oUOM.getX("Dir_Survey_Station", "Azimuth", ors.Fields("Azimuth").value)
         If Not IsNull(ors.Fields("TVDRT").value) Then
            oPointAbove.TrueVerticalDepth = oUOM.getX("Dir_Survey_Station", "TVDRT", ors.Fields("TVDRT").value)
         End If
         If Not IsNull(ors.Fields("Vert_Section").value) Then
            oPointAbove.VerticalSection = oUOM.getX("Dir_Survey_Station", "Vert_Section", ors.Fields("Vert_Section").value)
         End If
         
         If Not IsNull(ors.Fields("Local_Y").value) Then
            oPointAbove.NorthSouth = oUOM.getX("Dir_Survey_Station", "Local_Y", ors.Fields("Local_Y").value)
         End If
         If Not IsNull(ors.Fields("Local_X").value) Then
            oPointAbove.EastWest = oUOM.getX("Dir_Survey_Station", "Local_X", ors.Fields("Local_X").value)
         End If
         If Not IsNull(ors.Fields("Walk_Rate").value) Then
            oPointAbove.TurnRate = oUOM.getX("Dir_Survey_Station", "Walk_Rate", ors.Fields("Walk_Rate").value)
         End If
         If Not IsNull(ors.Fields("Build_Rate").value) Then
            oPointAbove.BuildRate = oUOM.getX("Dir_Survey_Station", "Build_Rate", ors.Fields("Build_Rate").value)
         End If
         If Not IsNull(ors.Fields("DLS").value) Then
            oPointAbove.DogLegSeverity = oUOM.getX("Dir_Survey_Station", "DLS", ors.Fields("DLS").value)
         End If
         If Not IsNull(ors.Fields("UTM_Y").value) Then
            oPointAbove.Northing = ors.Fields("UTM_Y").value
            If oPointAbove.Northing < 0 Then
               oPointAbove.Northing = Abs(oPointAbove.Northing)
               sngNorthingFactor = -1
            Else
               sngNorthingFactor = 1
            End If
         End If
         If Not IsNull(ors.Fields("UTM_X").value) Then
            oPointAbove.Easting = ors.Fields("UTM_X").value
         End If
      End If
   End If
   
   If Interpolate(dblDepth, 0, oPointAbove, oPointBelow, oNewPoint) <> 0 Then
      g_InterpolateError = "Not able to calculate TVD from entered MD"
      If Not bBypassMessages Then
         MsgBox g_InterpolateError
      End If
      Set InterpolatePoint = Nothing
   Else
      oNewPoint.Northing = oNewPoint.Northing * sngNorthingFactor
      Set InterpolatePoint = oNewPoint
   End If
   
'   'The following code Interpolates MD using TVD
'   If oPointAbove.TrueVerticalDepth < oPointBelow.TrueVerticalDepth Then
'      If Interpolate(dblDepth, 1, oPointAbove, oPointBelow, oNewPoint) <> 0 Then
'         g_InterpolateError = "Not able to calculate TVD from entered MD"
'         If Not bBypassMessages Then
'            MsgBox g_InterpolateError
'         End If
'         Set InterpolatePoint = Nothing
'      Else
'         Set InterpolatePoint = oNewPoint
'      End If
'   Else
'      If Interpolate(dblDepth, 1, oPointBelow, oPointAbove, oNewPoint) <> 0 Then
'         g_InterpolateError = "Not able to calculate TVD from entered MD"
'         If Not bBypassMessages Then
'            MsgBox g_InterpolateError
'         End If
'         Set InterpolatePoint = Nothing
'      Else
'         Set InterpolatePoint = oNewPoint
'      End If
'   End If
   
   
exit_function:
   ReleaseObject ors
   ReleaseObject oUOM
   Exit Function
   
err_handler:
   'LogError Err.Number, Err.Description, Me.Name & ".InterpolatePoint"
   g_InterpolateError = "FATAL"
   LogError Err.Number, Err.Description, "InterpolatePoint"
   Resume exit_function
Resume

End Function


Function GetSpecialFolder(CSIDL As Long) As String

Dim idlstr As Long
Dim sPath As String
Dim IDL As ITEMIDLIST
Dim sReturnFolder As String

Const NOERROR = 0
Const MAX_LENGTH = 260

   On Error GoTo err_handler

   sReturnFolder = App.Path & "\"
   
   ' Fill the idl structure with the specified folder item.
   idlstr = SHGetSpecialFolderLocation(0&, CSIDL, IDL)

   If idlstr = NOERROR Then

      ' Get the path from the idl list, and return
      ' the folder with a slash at the end.
      sPath = Space$(MAX_LENGTH)
      idlstr = SHGetPathFromIDList(ByVal IDL.mkid.cb, ByVal sPath)

      If idlstr Then
         sReturnFolder = Left$(sPath, InStr(sPath, Chr$(0)) - 1) & "\"
         sReturnFolder = sReturnFolder & "RWEB\"   '"R-WEB Limited\R-WEB\"
      End If
      
   End If

exit_function:
   GetSpecialFolder = sReturnFolder
   Exit Function
           
err_handler:
   MsgBox Err.Description, vbCritical Or vbOKOnly
   LogError Err.Number, Err.Description, "modMain.GetSpecialFolder()"
   Resume exit_function

End Function


Public Sub Discussions(ByVal LinkTo As LinkModuleConstants) ', ByVal hOwner)
Dim oDiscuss As PDSIDiscuss.StdFunctions

    On Error GoTo 0
   'On Error GoTo err_handler
   Screen.MousePointer = vbHourglass
   
   Set oDiscuss = New PDSIDiscuss.StdFunctions
   With oDiscuss
      .connectionString = cnRweb.connectionString
      .WellID = Current.Well.ID
      .HoleID = Current.Well.HoleID
      .UserSet = Cur_UserSet

      .RWEB_Path = sLocalPath 'App.Path & "\"
      .WriteOK = modMain.blnWriteDiscussions 'bWriteOK And
      .Sec_Level = Sec_Level   'ops_user
      .userId = gUserID
      .UserName = gUserName
      .SetHelp App.HelpFile ' "D:\Development\RWEB-5_PDSI\RWEB_SQL\Source\RWEB-5.chm"
      
      Screen.MousePointer = vbDefault
      .ShowDiscussion LinkTo ', mdiGeois.hWnd   'hOwner
   End With

exit_sub:
   ReleaseObject oDiscuss
   Screen.MousePointer = vbDefault
   ShowStatus ("Ready")
   Exit Sub
  
err_handler:
   LogError Err.Number, Err.Description, "modMain.Discussions()"
   Resume exit_sub
End Sub


Public Function EncryptString(ByVal sTxt As String) As String
Dim sRet As String
Dim lVar As Long
Dim sCodeChar As String
Dim lCodeChar As Long

   For lVar = 1 To Len(sTxt)
      sCodeChar = Mid$(sTxt, lVar, 1)
      lCodeChar = Asc(sCodeChar)
      lCodeChar = lCodeChar - 20
      lCodeChar = lCodeChar Xor 100
      sCodeChar = Chr$(lCodeChar)
      sRet = sRet & sCodeChar
   Next
   EncryptString = sRet
End Function

Public Function DecryptString(ByVal sTxt As String) As String
Dim sRet As String
Dim lVar As Long
Dim sCodeChar As String
Dim lCodeChar As Long

   For lVar = 1 To Len(sTxt)
      sCodeChar = Mid$(sTxt, lVar, 1)
      lCodeChar = Asc(sCodeChar)
      lCodeChar = lCodeChar Xor 100
      lCodeChar = lCodeChar + 20
      sCodeChar = Chr$(lCodeChar)
      sRet = sRet & sCodeChar
   Next
   DecryptString = sRet

End Function


Public Sub FontFormControls(ByVal oForm As Form)
Dim oCtrl As VB.Control
Dim oGridCtrl As TrueDBGrid80.TDBGrid
Dim oDropDown As TDBDropDown
Dim oOLEDropDown As TrueOleDBGrid80.TDBDropDown
Dim oStyle As TrueDBGrid80.Style
Dim oColumn As TrueDBGrid80.Column

   On Error Resume Next
   oForm.FontName = "Tahoma"
   
   On Error GoTo err_handler
   
   For Each oCtrl In oForm.Controls
      
      Select Case TypeName(oCtrl)
            
         Case "TDBGrid"
            Set oGridCtrl = oCtrl
            oGridCtrl.Font.Name = "Tahoma"
            For Each oStyle In oGridCtrl.Styles
               oStyle.Font.Name = "Tahoma"
               If oStyle.Name = "Heading" Then
                  oStyle.Font.Bold = False
               End If
            Next
            
            With oGridCtrl.Splits(0)
               .CaptionStyle.Font.Name = "Tahoma"
               .EditorStyle.Font.Name = "Tahoma"
               .EvenRowStyle.Font.Name = "Tahoma"
               .Font.Name = "Tahoma"
               .FooterFont.Name = "Tahoma"
               .FooterStyle.Font.Name = "Tahoma"
               .HeadFont.Name = "Tahoma"
               .HeadFont.Bold = False
               
               .HeadingStyle.Font.Name = "Tahoma"
               .HeadingStyle.Font.Bold = False
               .HighlightRowStyle.Font.Name = "Tahoma"
               .InactiveStyle.Font.Name = "Tahoma"
               .OddRowStyle.Font.Name = "Tahoma"
               .SelectedStyle.Font.Name = "Tahoma"
               .Style.Font.Name = "Tahoma"
            
               For Each oColumn In .Columns
                  With oColumn
                     'oColumn.CaptionStyle.Font.Name = "Tahoma"
                     .EditorStyle.Font.Name = "Tahoma"
                     'oColumn.EvenRowStyle.Font.Name = "Tahoma"
                     .Font.Name = "Tahoma"
                     .FooterFont.Name = "Tahoma"
                     .FooterStyle.Font.Name = "Tahoma"
                     .HeadFont.Name = "Tahoma"
                     .HeadFont.Bold = False
                     .HeadingStyle.Font.Name = "Tahoma"
                     .HeadingStyle.Font.Bold = False
                     'oColumn.HighlightRowStyle.Font.Name = "Tahoma"
                     'oColumn.InactiveStyle.Font.Name = "Tahoma"
                     'oColumn.OddRowStyle.Font.Name = "Tahoma"
                     'oColumn.SelectedStyle.Font.Name = "Tahoma"
                     .Style.Font.Name = "Tahoma"
                  End With
               Next
            End With
            
            With oGridCtrl
               .CaptionStyle.Font.Name = "Tahoma"
               .EditorStyle.Font.Name = "Tahoma"
               .EvenRowStyle.Font.Name = "Tahoma"
               .Font.Name = "Tahoma"
               .FooterFont.Name = "Tahoma"
               .FooterStyle.Font.Name = "Tahoma"
               .HeadFont.Name = "Tahoma"
               .HeadFont.Bold = False
               .HeadingStyle.Font.Name = "Tahoma"
               .HeadingStyle.Font.Bold = False
               .HighlightRowStyle.Font.Name = "Tahoma"
               .InactiveStyle.Font.Name = "Tahoma"
               .OddRowStyle.Font.Name = "Tahoma"
               .SelectedStyle.Font.Name = "Tahoma"
               .Style.Font.Name = "Tahoma"
            End With
         
         Case "TDBDropDown"
            On Error Resume Next
            Set oDropDown = oCtrl
            If Err.Number = 0 Then
               oDropDown.Font.Name = "Tahoma"
               
               For Each oStyle In oDropDown.Styles
                  oStyle.Font.Name = "Tahoma"
               Next
               With oDropDown
                  .EvenRowStyle.Font.Name = "Tahoma"
                  .Font.Name = "Tahoma"
                  .FooterFont.Name = "Tahoma"
                  .FooterStyle.Font.Name = "Tahoma"
                  .HeadFont.Name = "Tahoma"
                  .HeadingStyle.Font.Name = "Tahoma"
                  .HighlightRowStyle.Font.Name = "Tahoma"
                  'oDropDown.InactiveStyle.Font.Name = "Tahoma"
                  .OddRowStyle.Font.Name = "Tahoma"
                  'oDropDown.SelectedStyle.Font.Name = "Tahoma"
                  .Style.Font.Name = "Tahoma"
               End With
            Else
               Set oOLEDropDown = oCtrl
               oDropDown.Font.Name = "Tahoma"
               
               For Each oStyle In oDropDown.Styles
                  oStyle.Font.Name = "Tahoma"
               Next
               With oDropDown
                  .EvenRowStyle.Font.Name = "Tahoma"
                  .Font.Name = "Tahoma"
                  .FooterFont.Name = "Tahoma"
                  .FooterStyle.Font.Name = "Tahoma"
                  .HeadFont.Name = "Tahoma"
                  .HeadingStyle.Font.Name = "Tahoma"
                  .HighlightRowStyle.Font.Name = "Tahoma"
                  'oDropDown.InactiveStyle.Font.Name = "Tahoma"
                  .OddRowStyle.Font.Name = "Tahoma"
                  'oDropDown.SelectedStyle.Font.Name = "Tahoma"
                  .Style.Font.Name = "Tahoma"
               End With
            End If
            
         Case "Frame", "TextBox", "ComboBox", "Label", "PictureBox", "CommandButton", "OptionButton", "CheckBox"
            oCtrl.FontName = "Tahoma"
      
         Case "RichTextBox"
            oCtrl.SelFontName = "Tahoma"
         
         Case "MaskEdBox"
            oCtrl.Font.Name = "Tahoma"
         Case "TreeView", "StatusBar"
            oCtrl.Font.Name = "Tahoma"
         Case "DTPicker"
               'oCtrl.Enabled = False
               oCtrl.Font.Name = "Tahoma"
         Case "SSTab", "Toolbar", "CommonDialog", "CoolBar", "ImageList", "Timer", "Menu"
               'Do nothing
         
         Case Else
            
            If TypeName(oCtrl) = "TDBGrid" Then
            ElseIf TypeName(oCtrl) = "ProgressBar" Or TypeName(oCtrl) = "Line" Or TypeName(oCtrl) = "Animation" Then
               'Do nothing
            ElseIf TypeName(oCtrl) = "PDSIGraph" Or TypeName(oCtrl) = "Image" Or TypeName(oCtrl) = "VScrollBar" Or TypeName(oCtrl) = "UpDown" Then
               'Do nothing
            ElseIf TypeName(oCtrl) = "ListView" Or TypeName(oCtrl) = "ListBox" Or TypeName(oCtrl) = "FileListBox" Or TypeName(oCtrl) = "MonthView" Then
               oCtrl.Font.Name = "Tahoma"
            ElseIf TypeName(oCtrl) = "Shape" Then
               'Do nothing
            Else
               Debug.Print TypeName(oCtrl), oCtrl.Name
               oCtrl.Font = "Tahoma"
               oCtrl.FontName = "Tahoma"
            End If
      End Select
      
'      If Err.Number <> 0 Then
'      '  Debug.Print aCtrl.Name, TypeName(aCtrl), Err.Number
'         Err.Clear
'      Else
'      '  Debug.Print aCtrl.Name, TypeName(aCtrl)
'      End If
      
   Next
    
exit_sub:
   Exit Sub
  
err_handler:
   'LogError Err.Number, Err.Description, "modMain.FontFormControls"
   Resume Next
   Resume exit_sub
Resume

End Sub


Public Sub LockFormControls(ByVal oForm As Form, Optional ByVal strModule As String = "")
Dim oCtrl As VB.Control
Dim oButton As MSComctlLib.Button
Dim blnWrite2ThisModuleAllowed As Boolean

    ' ## Initialize the module Boolean
    blnWrite2ThisModuleAllowed = True
    
    ' ## Set the generic Boolean value if a module name has been specified in the parameters.
    If strModule <> "" Then
        Select Case UCase(strModule)
        Case "BITDATA": blnWrite2ThisModuleAllowed = modMain.blnWriteBitData
        Case "CORING": blnWrite2ThisModuleAllowed = modMain.blnWriteCoring
        Case "CUTTINGS": blnWrite2ThisModuleAllowed = modMain.blnWriteCuttings
        Case "DISCUSSIONS": blnWrite2ThisModuleAllowed = modMain.blnWriteDiscussions
        Case "EDITWELL":  blnWrite2ThisModuleAllowed = modMain.blnWriteWellMaint
        Case "LESSONS": blnWrite2ThisModuleAllowed = modMain.blnWriteLessons
        Case "LOGGING": blnWrite2ThisModuleAllowed = modMain.blnWriteLogging
        Case "LWD": blnWrite2ThisModuleAllowed = modMain.blnWriteLWD
        Case "MORNINGREPORT": blnWrite2ThisModuleAllowed = modMain.blnWriteMorningReport
        Case "PRESSURE": blnWrite2ThisModuleAllowed = modMain.blnWritePressure
        Case "PSWC": blnWrite2ThisModuleAllowed = modMain.blnWritePSWC
        Case "RSWC": blnWrite2ThisModuleAllowed = modMain.blnWriteRSWC
        Case "SURVEYS": blnWrite2ThisModuleAllowed = modMain.blnWriteSurveys
        End Select
    End If
    
    
   If bWriteOK And blnWrite2ThisModuleAllowed Then GoTo exit_sub

' NOTE: You cant set TDBGrid to false without losing ALL current row values!

   'On Error Resume Next 'GoTo err_handler
   On Error GoTo err_handler
    
   
   For Each oCtrl In oForm.Controls
      
      Select Case TypeName(oCtrl)
            
      '   Case "Calendar", "CheckBox", "ComboBox", "DTPicker", "Label", "MaskEdBox", "RichTextBox", "TextBox"
         Case "TextBox"
            oCtrl.Locked = True
            oCtrl.BackColor = vb3DFace
              
         Case "CommandButton", "CheckBox", "OptionButton", "DTPicker"
            oCtrl.Enabled = False
         Case "Frame", "Label", "PictureBox"
            'Do Nothing
         Case "Toolbar"
            For Each oButton In oCtrl.Buttons
               oButton.Enabled = False
            Next
         Case "ComboBox"
            oCtrl.Enabled = False   'Locked for Combo still allows dropdown
            oCtrl.BackColor = vb3DFace
         Case "TDBGrid"
            oCtrl.AllowUpdate = False
            oCtrl.AllowDelete = False
            oCtrl.AllowAddNew = False
            oCtrl.BackColor = vb3DFace
         
         Case Else
              '
            If TypeName(oCtrl) = "CommandButton" Then
            ElseIf TypeName(oCtrl) = "ProgressBar" Or TypeName(oCtrl) = "Line" Or TypeName(oCtrl) = "CommonDialog" Then
               'Do nothing
            ElseIf TypeName(oCtrl) = "PDSIGraph" Or TypeName(oCtrl) = "Image" Or TypeName(oCtrl) = "ImageList" Then
               'Do nothing
            ElseIf TypeName(oCtrl) = "SSTab" Then
               oCtrl.Enabled = False
            ElseIf TypeName(oCtrl) = "ListBox" Or TypeName(oCtrl) = "ListView" Or TypeName(oCtrl) = "TreeView" Then
               oCtrl.Enabled = False
            ElseIf TypeName(oCtrl) = "TDBDropDown" Then
               oCtrl.Enabled = False
            Else
               Debug.Print TypeName(oCtrl), oCtrl.Name
               oCtrl.Locked = True
               oCtrl.BackColor = vb3DFace
            End If
      End Select
      
'      If Err.Number <> 0 Then
'      '  Debug.Print aCtrl.Name, TypeName(aCtrl), Err.Number
'         Err.Clear
'      Else
'      '  Debug.Print aCtrl.Name, TypeName(aCtrl)
'      End If
      
   Next
    
exit_sub:
   Exit Sub
  
err_handler:
   'LogError Err.Number, Err.Description, "modMain.LockFormControls"
   Resume Next
   Resume exit_sub
Resume
End Sub


Public Function CountFileMatch(sPathMatch As String) As Long
Dim lCount As Long
Dim sFile As String

   On Error GoTo err_handler
   
   sPathMatch = Replace(sPathMatch, "\\", "\")  'remove double '//'
   If Left(sPathMatch, 1) = "\" Then sPathMatch = "\" & sPathMatch

   lCount = 0
   sFile = Dir(sPathMatch)
   If UCase(sFile) = "DGR_RWEB.DOT" Then
      sFile = Dir()  'try again
   End If
   
   If sFile <> "" Then
      Do While sFile <> ""
         lCount = lCount + 1
         sFile = Dir()
         If UCase(sFile) = "DGR_RWEB.DOT" Then
            sFile = Dir()  'try again
         End If
      Loop
   End If
   
exit_function:
   CountFileMatch = lCount
   Exit Function
   
err_handler:
   Resume exit_function
   Resume Next
End Function


Private Sub DoCopySidetrackParent(frmParams As frmCopyParentHole, rsSidetrack As ADODB.Recordset, ByVal NewSidetrackID As String)
Dim sSql As String
Dim MySideTrackID As String
Dim NewSideTrackParentID As String
Dim bCopyParent As Boolean
Dim MyParentID As String
Dim rsTemp As ADODB.Recordset

    On Error GoTo err_handler

    If (frmParams.chkPartners.value = vbChecked) Or (frmParams.chkContractors.value = vbChecked) _
        Or (frmParams.chkCasing.value = vbChecked) Or (frmParams.chkFormations.value = vbChecked) _
        Or (frmParams.chkTargets.value = vbChecked) Then
    
        RWEB_Open
        
'        Set rsSideTrack.ActiveConnection = cnRweb
'        rsSideTrack.UpdateBatch
'        Set rsSideTrack.ActiveConnection = Nothing
        
        bCopyParent = True
        cnRweb.BeginTrans
    Else
        bCopyParent = False
    End If
    

    MySideTrackID = NewSidetrackID
    MySideTrackID = Mid(MySideTrackID, 2, Len(MySideTrackID) - 2)
    NewSideTrackParentID = rsSidetrack![ParentHoleID]
    MyParentID = NewSideTrackParentID
    MyParentID = Mid(MyParentID, 2, Len(MyParentID) - 2)
    
   'Copy Partner Details from Parent
   '=================================
   If frmParams.chkPartners.value = vbChecked Then
         
      If InStr(1, UCase(cnRweb.connectionString), "JET.OLEDB") = 0 Then
         sSql = "INSERT INTO Well_Partner_Table " _
            & "    (HoleID,Partner,Block_Interest,Participating_Interest) " _
            & " SELECT " & SqlChar(MySideTrackID) & ",Partner,Block_Interest,Participating_Interest " _
            & " FROM Well_Partner_Table " _
            & " WHERE HoleID = " & SqlChar(MyParentID)
         cnRweb.Execute sSql
      Else
         Set rsTemp = New ADODB.Recordset
         sSql = "SELECT Partner,Block_Interest,Participating_Interest FROM Well_Partner_Table WHERE HoleID=" & SqlChar(MyParentID)
         rsTemp.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
         If rsTemp.State = adStateOpen Then
            Do While Not rsTemp.EOF
               sSql = "INSERT INTO Well_Partner_Table " _
                  & "    (WPAuto,HoleID,Partner,Block_Interest,Participating_Interest) " _
                  & " VALUES (" & SqlChar(CreateGUID) & "," & SqlChar(MySideTrackID) _
                  & " ," & SqlChar(rsTemp.Fields("Partner").value) _
                  & " ," & rsTemp.Fields("Block_Interest").value _
                  & " ," & rsTemp.Fields("Participating_Interest").value _
                  & " ) "
               cnRweb.Execute sSql
               rsTemp.MoveNext
            Loop
         End If
      End If
   End If
    
    
   'Copy Contractor Details from Parent
   '====================================
   If frmParams.chkContractors.value = vbChecked Then
      If InStr(1, UCase(cnRweb.connectionString), "JET.OLEDB") = 0 Then
         sSql = "INSERT INTO Contractors_Table " _
            & "    (HoleID,Seq,ContractorTypeLinkID,Equipment_Name,Equipment_Number ) " _
            & " SELECT " & SqlChar(MySideTrackID) & ",Seq,ContractorTypeLinkID, " _
            & "     Equipment_Name,Equipment_Number " _
            & " FROM Contractors_Table " _
            & " WHERE HoleID = " & SqlChar(MyParentID) _
            & " ORDER BY Seq"
         cnRweb.Execute sSql
      Else
         Set rsTemp = New ADODB.Recordset
         sSql = "SELECT Seq,ContractorTypeLinkID,Equipment_Name,Equipment_Number " _
            & " FROM Contractors_Table " _
            & " WHERE HoleID=" & SqlChar(MyParentID) _
            & " ORDER BY Seq"
         rsTemp.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
         If rsTemp.State = adStateOpen Then
            Do While Not rsTemp.EOF
               sSql = "INSERT INTO Contractors_Table " _
                  & "    (WCAuto,HoleID,Seq,ContractorTypeLinkID,Equipment_Name,Equipment_Number) " _
                  & " VALUES (" & SqlChar(CreateGUID) & "," & SqlChar(MySideTrackID) _
                  & " ," & rsTemp.Fields("Seq").value _
                  & " ," & SqlChar(rsTemp.Fields("ContractorTypeLinkID").value) _
                  & " ," & SqlChar(rsTemp.Fields("Equipment_Name").value) _
                  & " ," & SqlChar(rsTemp.Fields("Equipment_Number").value) _
                  & " ) "
               cnRweb.Execute sSql
               rsTemp.MoveNext
            Loop
         End If
      End If
   End If
    
    
    'Copy Well Casing Details from Parent
    '=====================================
'    If frmCopyParentHole.chkCasing.Value = vbChecked Then
'        sSQL = "INSERT INTO Well_Casing_Table " _
'            & "    (HoleID,Seq,String,Shoe,Weight,Casing_ID,Casing_OD,Hole_Size,Shoe_Depth_TVDRT, " _
'            & "     Casing_Grade,Casing_Thread,Hole_Depth,Integrity_Test,Test_Type_Code,Test_Depth, " _
'            & "     TestDateTime,CsgSetDateTime) " _
'            & " SELECT " & SqlChar(MySideTrackID) & ",Seq,String,Shoe,Weight,Casing_ID,Casing_OD, " _
'            & "     Hole_Size,Shoe_Depth_TVDRT,Casing_Grade,Casing_Thread,Hole_Depth,Integrity_Test, " _
'            & "     Test_Type_Code,Test_Depth,TestDateTime,CsgSetDateTime " _
'            & " FROM Well_Casing_Table " _
'            & " WHERE HoleID = " & SqlChar(MyParentID) & "" _
'            & " AND Shoe > " & rsSideTrack.Fields("ko_depth").Value _
'            & " ORDER BY Seq"
'        cnRweb.Execute sSQL
'    End If
    
    
   'Copy Formations Details from Parent
   '====================================
   If frmParams.chkFormations.value = vbChecked Then
      If InStr(1, UCase(cnRweb.connectionString), "JET.OLEDB") = 0 Then
         sSql = "INSERT INTO Well_Formation_Tops_Table " _
            & "    (HoleID,UserSetID,Seq,BasinID,FmAge,TWT,SeismicEvent,FormationID,Depth_Prognosis_MD, " _
            & "     Depth_Prognosis_TVD,Actual_Prognosis_MD,Actual_Prognosis_TVD,ThicknessTVT,ThicknessMD, " _
            & "     Picks_Based_On,Comments) " _
            & " SELECT " & SqlChar(MySideTrackID) & ",UserSetID,Seq,BasinID,FmAge,TWT,SeismicEvent,FormationID, " _
            & "     Depth_Prognosis_MD, Depth_Prognosis_TVD,Actual_Prognosis_MD,Actual_Prognosis_TVD,ThicknessTVT, " _
            & "     ThicknessMD, Picks_Based_On,Comments " _
            & " FROM Well_Formation_Tops_Table " _
            & " WHERE HoleID = " & SqlChar(MyParentID) _
            & " AND   (Actual_Prognosis_MD > " & rsSidetrack.Fields("ko_depth").value _
            & "   OR   Depth_Prognosis_MD > " & rsSidetrack.Fields("ko_depth").value & ") " _
            & " ORDER BY Seq"
         cnRweb.Execute sSql
      Else
         Set rsTemp = New ADODB.Recordset
         sSql = "SELECT UserSetID,Seq,BasinID,FmAge,TWT,SeismicEvent,FormationID, " _
            & "     Depth_Prognosis_MD, Depth_Prognosis_TVD,Actual_Prognosis_MD,Actual_Prognosis_TVD,ThicknessTVT, " _
            & "     ThicknessMD, Picks_Based_On,Comments " _
            & " FROM Well_Formation_Tops_Table " _
            & " WHERE HoleID=" & SqlChar(MyParentID) _
            & " AND   (Actual_Prognosis_MD > " & rsSidetrack.Fields("ko_depth").value _
            & "   OR   Depth_Prognosis_MD > " & rsSidetrack.Fields("ko_depth").value & ") " _
            & " ORDER BY Seq"
         rsTemp.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
         If rsTemp.State = adStateOpen Then
            Do While Not rsTemp.EOF
               sSql = "INSERT INTO Well_Formation_Tops_Table " _
                  & "    (FTAuto,HoleID,UserSetID,Seq,BasinID,FmAge,TWT,SeismicEvent,FormationID,Depth_Prognosis_MD, " _
                  & "     Depth_Prognosis_TVD,Actual_Prognosis_MD,Actual_Prognosis_TVD,ThicknessTVT,ThicknessMD, " _
                  & "     Picks_Based_On,Comments) " _
                  & " VALUES (" & SqlChar(CreateGUID) & "," & SqlChar(MySideTrackID) _
                  & " ," & rsTemp.Fields("UserSetID").value _
                  & " ," & rsTemp.Fields("Seq").value
               sSql = sSql & " ," & rsTemp.Fields("BasinID").value
               If IsNull(rsTemp.Fields("FmAge").value) Then
                  sSql = sSql & ",NULL"
               Else
                  sSql = sSql & " ," & SqlChar(rsTemp.Fields("FmAge"))
               End If
               sSql = sSql & " ," & IIf(IsNull(rsTemp.Fields("TWT").value), "NULL", rsTemp.Fields("TWT").value)
               If IsNull(rsTemp.Fields("SeismicEvent").value) Then
                  sSql = sSql & ",NULL"
               Else
                  sSql = sSql & " ," & SqlChar(rsTemp.Fields("SeismicEvent"))
               End If
               sSql = sSql & " ," & rsTemp.Fields("FormationID").value
               sSql = sSql & " ," & IIf(IsNull(rsTemp.Fields("Depth_Prognosis_MD").value), "NULL", rsTemp.Fields("Depth_Prognosis_MD").value)
               sSql = sSql & " ," & IIf(IsNull(rsTemp.Fields("Depth_Prognosis_TVD").value), "NULL", rsTemp.Fields("Depth_Prognosis_TVD").value)
               sSql = sSql & " ," & IIf(IsNull(rsTemp.Fields("Actual_Prognosis_MD").value), "NULL", rsTemp.Fields("Actual_Prognosis_MD").value)
               sSql = sSql & " ," & IIf(IsNull(rsTemp.Fields("Actual_Prognosis_TVD").value), "NULL", rsTemp.Fields("Actual_Prognosis_TVD").value)
               sSql = sSql & " ," & IIf(IsNull(rsTemp.Fields("ThicknessTVT").value), "NULL", rsTemp.Fields("ThicknessTVT").value)
               sSql = sSql & " ," & IIf(IsNull(rsTemp.Fields("ThicknessMD").value), "NULL", rsTemp.Fields("ThicknessMD").value)
               If IsNull(rsTemp.Fields("Picks_Based_On").value) Then
                  sSql = sSql & ",NULL"
               Else
                  sSql = sSql & " ," & SqlChar(rsTemp.Fields("Picks_Based_On"))
               End If
               If IsNull(rsTemp.Fields("Comments").value) Then
                  sSql = sSql & ",NULL"
               Else
                  sSql = sSql & " ," & SqlChar(rsTemp.Fields("Comments"))
               End If
               sSql = sSql & " ) "
               cnRweb.Execute sSql
               rsTemp.MoveNext
            Loop
         End If
      End If
   End If
    
    
   'Copy Targets Details from Parent
   '=================================
   If frmParams.chkTargets.value = vbChecked Then
      'If Not IsNull(rsSideTrack.Fields("ko_tvd").Value) Then
         If InStr(1, UCase(cnRweb.connectionString), "JET.OLEDB") = 0 Then
            sSql = "INSERT INTO Well_Targets_Table " _
               & "    (HoleID, Seq, Type, Target_Name, Angle, " _
               & "     GeometryTypeCode, Tolerance, Target_tvd, Easting, Northing, " _
               & "     Intersect_Easting, Intersect_Northing, Seismic_Reference, " _
               & "     lat_deg, lat_min, lat_sec, long_deg, long_min, long_sec,target_md) " _
               & " SELECT " & SqlChar(MySideTrackID) & ",Seq, Type, Target_Name, Angle, " _
               & "     GeometryTypeCode, Tolerance, Target_tvd, Easting, Northing, " _
               & "     Intersect_Easting, Intersect_Northing, Seismic_Reference, " _
               & "     lat_deg, lat_min, lat_sec, long_deg, long_min, long_sec, target_md" _
               & " FROM Well_Targets_Table " _
               & " WHERE HoleID = " & SqlChar(MyParentID)
               '& " AND   (Target_tvd > " & rsSideTrack.Fields("ko_tvd").Value & " OR Target_md > " & rsSideTrack.Fields("ko_depth").Value & ") " _
               & " ORDER BY Seq"
            If Not IsNull(rsSidetrack.Fields("ko_tvd").value) Then
               sSql = sSql & " AND   ( Target_tvd > " & rsSidetrack.Fields("ko_tvd").value
               If Not IsNull(rsSidetrack.Fields("ko_depth").value) Then
                  sSql = sSql & "   OR   Target_MD > " & rsSidetrack.Fields("ko_depth").value
               End If
               sSql = sSql & ") "
            Else
               If Not IsNull(rsSidetrack.Fields("ko_depth").value) Then
                  sSql = sSql & "   AND   Target_MD > " & rsSidetrack.Fields("ko_depth").value
               End If
            End If
            
            sSql = sSql & " ORDER BY Seq"
            cnRweb.Execute sSql
         Else
            Set rsTemp = New ADODB.Recordset
            sSql = "SELECT Seq, Type, Target_Name, Angle, " _
               & "     GeometryTypeCode, Tolerance, Target_tvd, Easting, Northing, " _
               & "     Intersect_Easting, Intersect_Northing, Seismic_Reference, " _
               & "     lat_deg, lat_min, lat_sec, long_deg, long_min, long_sec,Target_md" _
               & " FROM Well_Targets_Table " _
               & " WHERE HoleID=" & SqlChar(MyParentID)
            
            If Not IsNull(rsSidetrack.Fields("ko_tvd").value) Then
               sSql = sSql & " AND   ( Target_tvd > " & rsSidetrack.Fields("ko_tvd").value
               sSql = sSql & ") "
            End If
            If Not IsNull(rsSidetrack.Fields("ko_depth").value) Then
               sSql = sSql & "   OR   Target_MD > " & rsSidetrack.Fields("ko_depth").value
            End If
            
            sSql = sSql & " ORDER BY Seq"
            rsTemp.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
            If rsTemp.State = adStateOpen Then
               Do While Not rsTemp.EOF
                  sSql = "INSERT INTO Well_Targets_Table " _
                     & "    (WTAuto,HoleID,Seq, Type, Target_Name, Angle, " _
                     & "     GeometryTypeCode, Tolerance, Target_tvd, Easting, Northing, " _
                     & "     Intersect_Easting, Intersect_Northing, Seismic_Reference, " _
                     & "     lat_deg, lat_min, lat_sec, long_deg, long_min, long_sec,target_md) " _
                     & " VALUES (" & SqlChar(CreateGUID) & "," & SqlChar(MySideTrackID) _
                     & " ," & rsTemp.Fields("Seq").value
                  If IsNull(rsTemp.Fields("Type").value) Then
                     sSql = sSql & ",NULL"
                  Else
                     sSql = sSql & " ," & SqlChar(rsTemp.Fields("Type"))
                  End If
                  If IsNull(rsTemp.Fields("Target_Name").value) Then
                     sSql = sSql & ",NULL"
                  Else
                     sSql = sSql & " ," & SqlChar(rsTemp.Fields("Target_Name"))
                  End If
                  sSql = sSql & " ," & IIf(IsNull(rsTemp.Fields("Angle").value), "NULL", rsTemp.Fields("Angle").value)
                  sSql = sSql & " ," & IIf(IsNull(rsTemp.Fields("GeometryTypeCode").value), "NULL", rsTemp.Fields("GeometryTypeCode").value)
                  If IsNull(rsTemp.Fields("Tolerance").value) Then
                     sSql = sSql & ",NULL"
                  Else
                     sSql = sSql & " ," & SqlChar(rsTemp.Fields("Tolerance"))
                  End If
                  sSql = sSql & " ," & IIf(IsNull(rsTemp.Fields("Target_tvd").value), "NULL", rsTemp.Fields("Target_tvd").value)
                  sSql = sSql & " ," & IIf(IsNull(rsTemp.Fields("Easting").value), "NULL", rsTemp.Fields("Easting").value)
                  sSql = sSql & " ," & IIf(IsNull(rsTemp.Fields("Northing").value), "NULL", rsTemp.Fields("Northing").value)
                  sSql = sSql & " ," & IIf(IsNull(rsTemp.Fields("Intersect_Easting").value), "NULL", rsTemp.Fields("Intersect_Easting").value)
                  sSql = sSql & " ," & IIf(IsNull(rsTemp.Fields("Intersect_Northing").value), "NULL", rsTemp.Fields("Intersect_Northing").value)
                  If IsNull(rsTemp.Fields("Seismic_Reference").value) Then
                     sSql = sSql & ",NULL"
                  Else
                     sSql = sSql & " ," & SqlChar(rsTemp.Fields("Seismic_Reference"))
                  End If
                  sSql = sSql & " ," & IIf(IsNull(rsTemp.Fields("lat_deg").value), "NULL", rsTemp.Fields("lat_deg").value)
                  sSql = sSql & " ," & IIf(IsNull(rsTemp.Fields("lat_min").value), "NULL", rsTemp.Fields("lat_min").value)
                  sSql = sSql & " ," & IIf(IsNull(rsTemp.Fields("lat_sec").value), "NULL", rsTemp.Fields("lat_sec").value)
                  sSql = sSql & " ," & IIf(IsNull(rsTemp.Fields("long_deg").value), "NULL", rsTemp.Fields("long_deg").value)
                  sSql = sSql & " ," & IIf(IsNull(rsTemp.Fields("long_min").value), "NULL", rsTemp.Fields("long_min").value)
                  sSql = sSql & " ," & IIf(IsNull(rsTemp.Fields("long_sec").value), "NULL", rsTemp.Fields("long_sec").value)
                  sSql = sSql & " ," & IIf(IsNull(rsTemp.Fields("Target_md").value), "NULL", rsTemp.Fields("target_md").value)
                  sSql = sSql & " ) "
                  
                  cnRweb.Execute sSql
                  rsTemp.MoveNext
               Loop
            End If
         End If
      'End If
   End If
 
    
   If bCopyParent Then
      cnRweb.CommitTrans
   End If
   
   bCopyParent = False
   'CheckCopyParent = False
    
exit_function:
   ReleaseObject rsTemp
   RWEB_Close
   
   Exit Sub
    
    
err_handler:
   If bCopyParent Then
      cnRweb.RollbackTrans
   End If
   LogError Err.Number, Err.Description, "modMain.DoCopySidetrackParent"
   
   Resume exit_function
Resume

End Sub


Public Sub DoCheckCopySidetrackParent(rsSidetrack As ADODB.Recordset, ByVal NewSidetrackID As String)
Dim frmParams As frmCopyParentHole

   On Error GoTo err_handler

'   tdbgSideTrack.Enabled = False
'   fraSidetrack.Enabled = False
       
   Set frmParams = New frmCopyParentHole
   'Load frmCopyParentHole
   'frmCopyParentHole.Show vbModal
   frmParams.Show vbModal
     
   'If frmCopyParentHole.ReturnValue = vbOK Then
   If frmParams.ReturnValue = vbOK Then
      Call DoCopySidetrackParent(frmParams, rsSidetrack, NewSidetrackID)
   Else
      'cmdCancel_Click
   End If
     
   'ReleaseObject frmCopyParentHole
   ReleaseObject frmParams
'     fraSideTrack.Enabled = True
'     tdbgSideTrack.Enabled = True
'     tdbgSideTrack.SetFocus
     
exit_sub:
   Exit Sub
    
err_handler:
   LogError Err.Number, Err.Description, "modMain.DoCheckCopy"
   Resume Next 'exit_sub
    
End Sub


Public Function IsXML3_Installed() As Boolean
Dim oXML As MSXML2.DOMDocument30
Dim bInstalled As Boolean

   bInstalled = False
   
   On Error Resume Next
   Set oXML = New MSXML2.DOMDocument30
   If (oXML Is Nothing) Then
      'MsgBox "This feature requires MSXML3 to be installed.", vbExclamation + vbOKOnly, "MSXML3 not installed"
      GoTo exit_function
   End If
   bInstalled = True

exit_function:
   ReleaseObject oXML
   IsXML3_Installed = bInstalled

End Function


' Open the default browser on a given URL
' Returns True if successful, False otherwise

Public Function OpenBrowser(ByVal URL As String) As Boolean
    Dim res As Long
    
    ' it is mandatory that the URL is prefixed with http:// or https://
    If InStr(1, URL, "http", vbTextCompare) <> 1 Then
        URL = "http://" & URL
    End If
    
    res = ShellExecute(0&, "open", URL, vbNullString, vbNullString, _
        vbNormalFocus)
    OpenBrowser = (res > 32)
    
End Function

Public Function MailTo(UrlMailto As String) As Boolean 'sends email via default email client
   
   If InStr(1, UrlMailto, "mailto", vbTextCompare) <> 1 Then
      UrlMailto = "mailto:" & UrlMailto
   End If
   
   MailTo = ShellExecute(0&, "open", UrlMailto, vbNullString, vbNullString, vbNormalFocus)
   
End Function


Public Sub SendFormToBack(frm As Form)
       Call SetWindowPos(frm.hwnd, HWND_BOTTOM, 0, 0, 0, 0, SWP_NOMOVE Or SWP_NOSIZE)
End Sub



Public Sub DebugPrintTime(Msg As String)
   Dim MyTime As SYSTEMTIME
   GetLocalTime MyTime
   Debug.Print Msg & ": " & MyTime.wHour & ":" & MyTime.wMinute & ":" & MyTime.wSecond & "." & MyTime.wMilliseconds
End Sub

Public Sub FreezeApp(Condition As Boolean)
   mdiGeois.tbrMain.Enabled = Not Condition
   
   If IsFormLoaded("frmSelectWell") Then
      If frmSelectWell.Visible Then
         frmSelectWell.Enabled = Not Condition
         DoEvents
      End If
   End If
   
   If IsFormLoaded("frmWellSketch") Then
      frmWellSketch.Enabled = Not Condition
      DoEvents
   End If
End Sub

Public Sub CheckInterpretiveLithology()
'AS-20140428
   Dim sSql As String
   Dim rs As ADODB.Recordset
   
   sSql = "SELECT * from Interpretive_Lithology_State"
   Set rs = New ADODB.Recordset
   rs.CursorLocation = adUseClient
   RWEB_Open
   rs.open sSql, cnRweb, adOpenKeyset, adLockOptimistic, adCmdText
   
   If (rs.RecordCount = 0) Then  'has not been set
      rs.AddNew
      rs("ILAuto") = CreateGUID
      rs("IsLocked") = False
      rs("LockedBy") = gUserID
      rs.Update
   End If
   
   bInterpretiveLithologyLocked = rs("IsLocked")
   bInterpretiveLockCheck = Not (Sec_Level = Ops_User)   'allow all action for Ops user
   
   Set rs.ActiveConnection = Nothing
   RWEB_Close
   
   
   mdiGeois.mnuLockInterpretation.Visible = (Sec_Level = Ops_User)   'visible only for Ops user
   If (bInterpretiveLithologyLocked) Then
      mdiGeois.mnuLockInterpretation.Caption = "Unlock Interpretation"
   Else
      mdiGeois.mnuLockInterpretation.Caption = "Lock Interpretation"
   End If
End Sub

'AS-20151007
Public Function FractionToDouble(X As String) As Double
Dim p As Integer, N As Double, num As Double, den As Double
         
   X = Trim$(X)
   p = InStr(X, "/")
   If p = 0 Then
      N = val(X)
   Else
      den = val(Mid$(X, p + 1))
      If den = 0 Then Error 11    ' Divide by zero
      X = Trim$(Left$(X, p - 1))
      p = InStr(X, " ")
      If p = 0 Then
         num = val(X)
      Else
         num = val(Mid$(X, p + 1))
         N = val(Left$(X, p - 1))
      End If
   End If
   If den <> 0 Then
      If N < 0 Then
         N = -1 * (Abs(N) + Abs(num / den))
      Else
         N = N + num / den
      End If
   End If
   FractionToDouble = N
End Function

'AS-20151007
Public Function DoubleToFraction(d As Double) As String
  Dim LargestDenominator As Long
  Dim bShowDash As Boolean
  
   Dim GCD As Long
   Dim TopNumber As Long
   Dim Remainder As Long
   Dim WholeNumber As Long
   Dim Numerator As Long
   Dim Denominator As Long
  
  
   LargestDenominator = 64 '9
   bShowDash = False
   
   If IsNumeric(d) Then
   
      d = CDbl(d)
      WholeNumber = Fix(d)
      Denominator = LargestDenominator
      Numerator = Format(Denominator * _
                           Abs(d - WholeNumber), "0")
                           
      If Numerator Then
      
         GCD = LargestDenominator
         TopNumber = Numerator
         
         Do
         
            Remainder = (GCD Mod TopNumber)
            GCD = TopNumber
            TopNumber = Remainder
            
         Loop Until Remainder = 0
         
         Numerator = Numerator \ GCD
         Denominator = Denominator \ GCD
         
         If WholeNumber = 0 Then
            DoubleToFraction = CStr(Numerator) & "/" & _
                        CStr(Denominator)
         Else
            DoubleToFraction = CStr(WholeNumber) & _
                           IIf(bShowDash, "-", " ") & _
                           CStr(Numerator) & "/" & _
                           CStr(Denominator)
         End If
      Else
      
        DoubleToFraction = CStr(WholeNumber)
        
      End If
      
   Else
   
     'Input wasn't a number, handle error here
     
   End If
End Function


Public Sub DrawCustomLine(p As PictureBox, X1 As Single, Y1 As Single, X2 As Single, Y2 As Single, c As ColorConstants, Optional startWithDown As Boolean = True)
Dim rangex As Single
Dim randomY As Single
Dim lastY As Single
Dim bDown As Boolean

   'unremark 2 lines below to draw normal line
   '------------------------------------------
'   p.Line (x1, y1)-(x2, y2), c
'   Exit Sub
   '------------------------------------------
   
   If startWithDown Then
      rangex = 50
   Else
      rangex = -50
   End If
   Randomize
   
   lastY = Y1
   randomY = 0
   bDown = startWithDown
   
   Do While lastY + randomY < Y2
      
      randomY = Rnd * 120 + 20
      
      If bDown Then
         p.Line (X1 - rangex, lastY)-(X2, lastY + randomY), c
      Else
         p.Line (X1, lastY)-(X2 - rangex, lastY + randomY), c
      End If
   
      lastY = lastY + randomY
      bDown = Not bDown
   Loop
   
   If bDown Then
      p.Line (X1 - rangex, lastY)-(X2, Y2), c
   Else
      p.Line (X1, lastY)-(X2 - rangex, Y2), c
   End If
   
End Sub


Public Function GetPreDillingCost() As Currency
   Dim sSql As String
   Dim rs_Recordset As ADODB.Recordset
   
   Set rs_Recordset = Nothing
   sSql = "select top 1 PreDrilling_Cost from Well_Table where Seq = " & SqlGUID(Current.Well.ID) & " "
   RWEB_Open
   Set rs_Recordset = New ADODB.Recordset
   rs_Recordset.CursorLocation = adUseClient
   rs_Recordset.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
   Set rs_Recordset.ActiveConnection = Nothing
   RWEB_Close
   
   If (rs_Recordset.RecordCount > 0 And Not IsNull(rs_Recordset!PreDrilling_Cost)) Then
       GetPreDillingCost = rs_Recordset!PreDrilling_Cost
   Else
       GetPreDillingCost = 0
   End If
End Function

Public Function GetPostDillingCost() As Currency
   Dim sSql As String
   Dim rs_Recordset As ADODB.Recordset
   
   Set rs_Recordset = Nothing
   sSql = "select top 1 PostDrilling_Cost from Well_Table where Seq = " & SqlGUID(Current.Well.ID) & " "
   RWEB_Open
   Set rs_Recordset = New ADODB.Recordset
   rs_Recordset.CursorLocation = adUseClient
   rs_Recordset.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
   Set rs_Recordset.ActiveConnection = Nothing
   RWEB_Close
   
   If (rs_Recordset.RecordCount > 0 And Not IsNull(rs_Recordset!PostDrilling_Cost)) Then
       GetPostDillingCost = rs_Recordset!PostDrilling_Cost
   Else
       GetPostDillingCost = 0
   End If
End Function

Public Function FormatCurrency(ByVal value As Currency) As String
   FormatCurrency = Format$(value, "Currency")
End Function

Public Function TryGetCurrency(ByVal InputBox As Control, ByRef value As Currency) As Boolean
   On Error GoTo ErrorHandler
   
   'Default value
   value = 0
   
   If Trim$(InputBox.Text) = "" Then
      TryGetCurrency = False
      Exit Function
   End If
   
   value = CCur(InputBox.Text)
   TryGetCurrency = True
   
   Exit Function
ErrorHandler:
   TryGetCurrency = False
End Function

Public Function GetMessageBoxTitle(ByVal ModuleName As String, ByVal MethodName As String) As String
   GetMessageBoxTitle = ModuleName & "." & MethodName
End Function

'Abstract   : Convert a SI value to selected unit value
'Parameters :
'  TableName   - A table name
'  Column      - An ADODB.Field that contains the value to convert
'Returns    : Value in selected unit
Public Function ConvertToDisplayUnit(ByVal TableName As String, ByVal Column As ADODB.Field) As Double
   If objConverter Is Nothing Then
      Set objConverter = New UOM
      objConverter.connectionString = modMain.cnRweb.connectionString
      objConverter.Load objConverter.connectionString, modMain.Cur_DisplayUnit
   End If
   
   ConvertToDisplayUnit = objConverter.getX(TableName, Column.Name, Column.value)
End Function



Public Sub ConvertGridToExcel(ByVal oForm As Form, ByVal oGrid As Object, ByVal pPath As String, ByVal pFileName As String)
   Dim userResponse As VbMsgBoxResult
   Dim FDateTimeForExportExcel As String
   FDateTimeForExportExcel = Format(Now, "yyyyMMddhhmmss")
   
   userResponse = MsgBox("Data will be exported to " & vbCr & vbLf & pPath & pFileName & ".xls", vbYesNo + vbQuestion, "Export To HTML")
   
   ' Check the user's response
   If userResponse = vbYes Then
      oForm.MousePointer = vbHourglass
      pFileName = pFileName & "_" & FDateTimeForExportExcel
      oGrid.ExportToFile pPath & "" & pFileName & ".html", False
      ConvertHtmlCheckboxesToExcel pPath & "" & pFileName & ".html", pPath & "" & pFileName & ".xlsx"
      Kill pPath & "" & pFileName & ".html"
      oForm.MousePointer = vbDefault
   End If
End Sub

Private Sub ConvertHtmlCheckboxesToExcel(ByVal htmlPath As String, ByVal filePath As String)
    Dim htmlDoc As New MSHTML.HTMLDocument
    Dim excelApp As Excel.Application
    Dim excelWB As Excel.Workbook
    Dim excelWS As Excel.Worksheet
    Dim inputElements As MSHTML.IHTMLElementCollection
    Dim element As MSHTML.IHTMLElement
    Dim intRow As Integer
    Dim intCol As Integer
    
    Dim tblHTML As MSHTML.IHTMLElement
    Dim rowHTML As MSHTML.IHTMLElement
    Dim cellHTML As MSHTML.IHTMLElement

    ' --- Membaca file HTML ---
    Dim htmlText As String
    htmlText = LoadFile(htmlPath)
    htmlDoc.body.innerHTML = htmlText

    ' --- Membuat file Excel baru ---
    Set excelApp = New Excel.Application
    Set excelWB = excelApp.Workbooks.Add
    Set excelWS = excelWB.Sheets(1)

    
    Set tblHTML = htmlDoc.getElementsByTagName("table")(0)
    If Not tblHTML Is Nothing Then
        intRow = 1
        ' Loop through rows
        For Each rowHTML In tblHTML.getElementsByTagName("tr")
            Debug.Print "Row: " & intRow
            intCol = 1
            ' Loop through cells (columns) in each row
            For Each cellHTML In rowHTML.getElementsByTagName("td")
                Debug.Print cellHTML.innerText ' Or use cell.innerHTML
                If intRow = 2 Then
                  excelWS.Cells(intRow - 1, intCol).value = LTrim(RTrim(cellHTML.innerText))
                End If
                
                If intRow > 2 Then
                  ' --- Mencari semua elemen checkbox ---
                  Set inputElements = cellHTML.getElementsByTagName("input")
                  If inputElements.length > 0 Then
                     For Each element In inputElements
                        If LCase(element.getAttribute("type")) = "checkbox" Then
                           If element.getAttribute("checked") = True Then
                               excelWS.Cells(intRow - 1, intCol).value = "TRUE"
                           Else
                               excelWS.Cells(intRow - 1, intCol).value = "FALSE"
                           End If
                        Else
                           excelWS.Cells(intRow - 1, intCol).value = LTrim(RTrim(cellHTML.innerText))
                        End If
                     Next element
                  Else
                     excelWS.Cells(intRow - 1, intCol).value = LTrim(RTrim(cellHTML.innerText))
                  End If
                End If
                intCol = intCol + 1
            Next cellHTML
            intRow = intRow + 1
        Next rowHTML
    End If
    
'    For Each element In inputElements
'        If LCase(element.getAttribute("type")) = "checkbox" Then
'            excelWS.Cells(row, 1).value = element.getAttribute("name")
'
'            If element.getAttribute("checked") = True Then
'                excelWS.Cells(row, 2).value = "TRUE"
'            Else
'                excelWS.Cells(row, 2).value = "FALSE"
'            End If
'
'            row = row + 1
'        End If
'    Next element

    ' --- Menyimpan file Excel ---
    'filePath = "C:\path\to\output.xlsx"
    excelWB.SaveAs filePath, 51 ' 51 = format .xlsx (xlOpenXMLWorkbook)
    excelWB.Close False
    excelApp.Quit

    MsgBox "File Saved in: " & filePath

    ' --- Bersihkan memory ---
    Set excelWS = Nothing
    Set excelWB = Nothing
    Set excelApp = Nothing
    Set htmlDoc = Nothing
End Sub

Private Function LoadFile(FileName As String) As String
    Dim f As Integer
    Dim content As String
    f = FreeFile
    Open FileName For Input As #f
    content = Input$(LOF(f), f)
    Close #f
    LoadFile = content
End Function

'
'Public Sub ConvertHTMLCheckboxToExcel(ByVal htmlPath As String, ByVal outputPath As String)
'    On Error GoTo errhandler
'
'    Dim fso As Object
'    Dim ts As Object
'    Dim htmlContent As String
'    Dim matches As Object
'    Dim regex As Object
'    Dim excelApp As Object
'    Dim wb As Object
'    Dim ws As Object
'    Dim i As Long
'
'    ' --- Baca file HTML ---
'    Set fso = CreateObject("Scripting.FileSystemObject")
'    Set ts = fso.OpenTextFile(htmlPath, 1, False, -1)  ' -1 = Unicode
'    htmlContent = ts.ReadAll
'    ts.Close
'
'    ' --- Cari checkbox menggunakan RegExp ---
'    Set regex = CreateObject("VBScript.RegExp")
'    regex.Global = True
'    regex.IgnoreCase = True
'    regex.Pattern = "<input[^>]*type\s*=\s*[""']?checkbox[""']?[^>]*>"
'
'    Set matches = regex.Execute(htmlContent)
'
'    ' --- Buat Excel baru ---
'    Set excelApp = CreateObject("Excel.Application")
'    excelApp.Visible = False
'
'    Set wb = excelApp.Workbooks.Add
'    Set ws = wb.Sheets(1)
'
'    ' --- Header ---
'    ws.Cells(1, 1).value = "Checkbox Name"
'    ws.Cells(1, 2).value = "Value"
'    ws.Cells(1, 3).value = "Checked?"
'
'    ' --- Loop hasil regex ---
'    Dim m As Object
'    Dim nameVal As String, valVal As String, checkedVal As String
'    i = 2
'
'    For Each m In matches
'        nameVal = GetAttrValue(m.value, "name")
'        valVal = GetAttrValue(m.value, "value")
'        If InStr(1, m.value, "checked", vbTextCompare) > 0 Then
'            checkedVal = "Yes"
'        Else
'            checkedVal = "No"
'        End If
'
'        ws.Cells(i, 1).value = nameVal
'        ws.Cells(i, 2).value = valVal
'        ws.Cells(i, 3).value = checkedVal
'
'        i = i + 1
'    Next
'
'    ' --- Simpan ke file .xlsx ---
'    wb.SaveAs outputPath, 51  ' 51 = xlOpenXMLWorkbook (.xlsx)
'    wb.Close False
'    excelApp.Quit
'
'    MsgBox "Konversi selesai. File disimpan di: " & outputPath, vbInformation
'
'    Exit Sub
'
'errhandler:
'    MsgBox "Terjadi error: " & Err.Description, vbCritical
'End Sub
'
'' --- Fungsi bantu untuk mengambil atribut dari tag HTML ---
'Private Function GetAttrValue(ByVal tag As String, ByVal attrName As String) As String
'    Dim reg As Object
'    Dim m As Object
'    Set reg = CreateObject("VBScript.RegExp")
'    reg.IgnoreCase = True
'    reg.Global = False
'    reg.Pattern = attrName & "\s*=\s*[""']?([^""'>\s]+)"
'
'    If reg.test(tag) Then
'        Set m = reg.Execute(tag)(0)
'        GetAttrValue = m.SubMatches(0)
'    Else
'        GetAttrValue = ""
'    End If
'End Function

'Public Sub ConvertHtmlToXlsx(ByVal htmlFilePath As String, ByVal outputFilePath As String)
'    Dim fso As Object
'    Dim ts As Object
'    Dim htmlText As String
'    Dim excelApp As Object
'    Dim wb As Object
'    Dim ws As Object
'    Dim rows() As String
'    Dim cols() As String
'    Dim i As Long, j As Long
'    Dim cellValue As String
'
'    ' Baca file HTML
'    Set fso = CreateObject("Scripting.FileSystemObject")
'    Set ts = fso.OpenTextFile(htmlFilePath, 1, False, -1)
'    htmlText = ts.ReadAll
'    ts.Close
'
'    ' Bersihkan teks HTML dasar
'    htmlText = Replace(htmlText, vbCr, "")
'    htmlText = Replace(htmlText, vbLf, "")
'    htmlText = Replace(htmlText, "</td>", "</td>|") ' Pemisah antar kolom
'    htmlText = Replace(htmlText, "</tr>", "</tr>~") ' Pemisah antar baris
'
'    ' Ubah checkbox ke simbol
'    htmlText = Replace(htmlText, "<input type=""checkbox"" checked>", "?")
'    htmlText = Replace(htmlText, "<input type='checkbox' checked>", "?")
'    htmlText = Replace(htmlText, "<input type=""checkbox"">", "?")
'    htmlText = Replace(htmlText, "<input type='checkbox'>", "?")
'
'    ' Ambil hanya bagian tabel
'    Dim tableStart As Long, tableEnd As Long
'    tableStart = InStr(1, htmlText, "<table", vbTextCompare)
'    tableEnd = InStrRev(htmlText, "</table>", -1, vbTextCompare)
'    If tableStart > 0 And tableEnd > 0 Then
'        htmlText = Mid(htmlText, tableStart, tableEnd - tableStart)
'    End If
'
'    ' Pisahkan baris tabel
'    rows = Split(htmlText, "~")
'
'    ' Buka Excel
'    Set excelApp = CreateObject("Excel.Application")
'    excelApp.Visible = False
'    Set wb = excelApp.Workbooks.Add
'    Set ws = wb.Sheets(1)
'
'    ' Loop tiap baris dan kolom
'    For i = 0 To UBound(rows)
'        If InStr(rows(i), "<tr") > 0 Then
'            ' Pisahkan kolom
'            cols = Split(rows(i), "|")
'            For j = 0 To UBound(cols)
'                If InStr(cols(j), "<td") > 0 Then
'                    cellValue = RemoveHtmlTags(cols(j))
'                    ws.Cells(i + 1, j + 1).value = Trim(cellValue)
'                End If
'            Next j
'        End If
'    Next i
'
'    ' Simpan sebagai .xlsx
'    wb.SaveAs outputFilePath, 51  ' 51 = xlOpenXMLWorkbook (.xlsx)
'    wb.Close False
'    excelApp.Quit
'
'    ' Bersihkan objek
'    Set ws = Nothing
'    Set wb = Nothing
'    Set excelApp = Nothing
'    Set ts = Nothing
'    Set fso = Nothing
'
'    MsgBox "Konversi selesai! File disimpan di: " & outputFilePath, vbInformation
'End Sub
'
'' =========================
'' Fungsi bantu hapus tag HTML
'' =========================
'Private Function RemoveHtmlTags(ByVal html As String) As String
'    Dim regex As Object
'    Set regex = CreateObject("VBScript.RegExp")
'    regex.Pattern = "<[^>]+>"
'    regex.Global = True
'    RemoveHtmlTags = regex.Replace(html, "")
'    Set regex = Nothing
'End Function

'Private Sub ConvertHTMLToExcel(ByVal htmlFilePath As String, ByVal excelFilePath As String)
'    Dim xlApp As Object
'    Dim xlWorkbook As Object
'    Dim xlWorksheet As Object
'
'
'    ' Create Excel Application
'    Set xlApp = CreateObject("Excel.Application")
'    xlApp.Visible = False ' Set to True if you want to see the process
'
'    ' Open the HTML file in Excel
'    Set xlWorkbook = xlApp.Workbooks.open(htmlFilePath)
'    Set xlWorksheet = xlWorkbook.Sheets(1)
'
'    ' OPTIONAL: Process Checkboxes (if present in the HTML)
'    Dim shp As Object
'    For Each shp In xlWorksheet.Shapes
'        If shp.Type = 8 Then ' Type 8 corresponds to a checkbox
'            Debug.Print "Checkbox Found: " & shp.Name
'            ' Example: Set checkbox value to TRUE
'            shp.OLEFormat.Object.value = True
'        End If
'    Next shp
'
'    ' Save the file as .xlsx
'    xlWorkbook.SaveAs excelFilePath, 51 ' 51 = xlOpenXMLWorkbook (.xlsx)
'
'    ' Clean up
'    xlWorkbook.Close False
'    xlApp.Quit
'    Set xlWorksheet = Nothing
'    Set xlWorkbook = Nothing
'    Set xlApp = Nothing
'
'    MsgBox "HTML file successfully converted to Excel (.xlsx)!", vbInformation
'End Sub

'Private Sub ConvertHtmlToXlsx(ByVal htmlFilePath As String, ByVal xlsxFilePath As String)
'    Dim objExcel As Object
'    Dim objWorkbook As Object
'
'    On Error GoTo ErrorHandler
'
'    ' Create an Excel Application object
'    Set objExcel = CreateObject("Excel.Application")
'    objExcel.Visible = False ' Keep Excel invisible during the process
'
'    ' Open the HTML file
'    Set objWorkbook = objExcel.Workbooks.open(htmlFilePath)
'
'    ' Save the workbook as XLSX
'    objWorkbook.SaveAs FileName:=xlsxFilePath, FileFormat:=51 ' xlOpenXMLWorkbook for .xlsx format
'
'    ' Close the workbook and quit Excel
'    objWorkbook.Close SaveChanges:=False
'    objExcel.Quit
'
'    MsgBox "Export file successfully!", vbInformation
'    Exit Sub
'
'ErrorHandler:
'    MsgBox "Error converting HTML to XLSX: " & Err.Description, vbCritical
'    If Not objWorkbook Is Nothing Then objWorkbook.Close SaveChanges:=False
'    If Not objExcel Is Nothing Then objExcel.Quit
'End Sub
