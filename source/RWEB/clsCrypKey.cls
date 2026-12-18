VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsCrypKey"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'The clsCrypKey was written and is maintained by GE Capital Consulting.
'For information regarding this routine or for enhancement suggestions, please
'contact Gary Galloway: gary.galloway@gectms.ge.com

Option Explicit
Private mUserKey As String 'local copy
Private mMasterKey As String 'local copy
Private mSiteKey As String 'local copy
Private mCrypKeyVersion As Long 'local copy
Private mSiteCode As String 'local copy
Private mFileName As String 'local copy
Private mNetworkMaxCheckTime As Integer 'local copy
Private mNumOptions As Integer

'CrypKey SLAPI

Private Declare Function CKChallenge% Lib "CRP32DLL.DLL" (ByVal random1%, ByVal random2%)
Private Declare Function crypkeyVersion& Lib "CRP32DLL.DLL" ()
Private Declare Function DirectTransfer& Lib "CRP32DLL.DLL" (ByVal Directory$)
Private Declare Sub EndCrypKey Lib "CRP32DLL.DLL" ()
Private Declare Sub ExplainErr2 Lib "CRP32DLL.DLL" (ByVal FunctionCode&, ByVal errcode&, ByVal buffer$)
Private Declare Function Get1RestInfo& Lib "CRP32DLL.DLL" (ByVal which&)
Private Declare Function GetAuthorization& Lib "CRP32DLL.DLL" (oplevel&, ByVal decrement&)

Private Declare Function GetAuthorization2& Lib "CRP32DLL.DLL" (ByVal decrement&)
Private Declare Function GetLevel& Lib "CRP32DLL.DLL" (ByVal numDefineOpts&)
Private Declare Function GetNetHandle& Lib "CRP32DLL.DLL" ()
Private Declare Function GetNumCopies& Lib "CRP32DLL.DLL" ()
Private Declare Function GetNumMultiUsers& Lib "CRP32DLL.DLL" ()
Private Declare Function GetOption& Lib "CRP32DLL.DLL" (ByVal numDefineOpts&, ByVal optnum&)
Private Declare Function GetRestrictionInfo& Lib "CRP32DLL.DLL" (authopt&, start_date&, num_allowed&, num_used&)
Private Declare Function GetSiteCode& Lib "CRP32DLL.DLL" (ByVal sitecode$)
Private Declare Function InitCrypkey& Lib "CRP32DLL.DLL" (ByVal filepath$, ByVal masterkey$, ByVal userkey$, ByVal floppy&, ByVal checktime&)
Private Declare Function KillLicense& Lib "CRP32DLL.DLL" (ByVal ConfirmCode$)
Private Declare Function ReadyToTry& Lib "CRP32DLL.DLL" (ByVal oplevel&, ByVal NumDays&)
Private Declare Function readyToTryDays& Lib "CRP32DLL.DLL" (ByVal oplevel&, ByVal NumDays&, ByVal Version&, ByVal copies&)
Private Declare Function readyToTryRuns& Lib "CRP32DLL.DLL" (ByVal oplevel&, ByVal NumRuns&, ByVal Version&, ByVal copies&)
Private Declare Function RegisterTransfer& Lib "CRP32DLL.DLL" (ByVal Directory$)
Private Declare Function SaveSiteKey& Lib "CRP32DLL.DLL" (ByVal SiteKey$)
Private Declare Function TransferIn& Lib "CRP32DLL.DLL" (ByVal Directory$)
Private Declare Function TransferOut& Lib "CRP32DLL.DLL" (ByVal Directory$)
Private Declare Sub SetNetHandle Lib "CRP32DLL.DLL" (ByVal net_handle&)


'Private Constants
'** restriction types **
Private Const RESTR_NONE = 0
Private Const RESTR_TIME = 1
Private Const RESTR_RUNS = 2


'** general error return codes ***'
'--NOTE: These errors can come from any function listed below
Private Const FILE_INFO_FAIL = -100
Private Const NETWORK_DISCONNECTED = -101
Private Const NETWORK_NO_CKSERVE = -102
Private Const NETWORK_BAD_REPLY = -103
' currently only checked on Win32, DOS and Windows will add this saftey check later
Private Const INIT_NOT_SUCCEEDED = -104
Private Const THUNK_FAILURE = -105       '' only on Win32



'** return codes for InitCrypkey&() **'
Private Const INIT_OK = 0
Private Const INIT_FILE_NOT_FOUND = -1
Private Const INIT_MASTERKEY_CRC_FAILURE = -2
Private Const INIT_BAD_PRODUCT_NAME = -3
Private Const INIT_KEYFILE_CREATION_FAIL = -4
Private Const INIT_NETWORK_NOT_PURCHASED = -5
Private Const INIT_NT_NOT_PURCHASED = -6
Private Const INIT_NT32BIT_NOT_PURCHASED = -7
Private Const INIT_WIN95_NOT_PURCHASED = -8
Private Const INIT_WIN32S_NOT_PURCHASED = -9
' currently only checked on Win32, DOS and Windows will add this saftey check later
Private Const INIT_MULTIPLE_CALL_TO_INIT = -10
Private Const INIT_THUNK_LIB_NOT_FOUND = -11    '' only on Win32



'** return codes for GetAuthorization&() **'
Private Const AUTH_OK = 0
Private Const AUTH_INIT_FAIL = -1
Private Const AUTH_DISALLOW_FLOPPY = -2
Private Const AUTH_BAD_PATH = -3
Private Const AUTH_NOT_PRESENT = -4
Private Const AUTH_DIFFERENT = -5
Private Const AUTH_BAD_MASTERKEY = -6
Private Const AUTH_SITEKEY_CRC = -7
Private Const AUTH_TIME_TOO_EARLY = -8
Private Const AUTH_TIME_SETBACK = -9
Private Const AUTH_TIME_RUNOUT = -10
Private Const AUTH_RUNS_RESTR = -11
Private Const AUTH_NOT_ENOUGH_RUNS = -12
Private Const MISSING_RST_FILE = -13
Private Const AUTH_MISSING_RST_FILE = -13
Private Const RST_BAD_CRC = -14
Private Const AUTH_RST_BAD_CRC = -14
Private Const RST_BAD_LOCATION = -15
Private Const AUTH_RST_BAD_LOCATION = -15
Private Const ENTRY_CHECK_FAIL = -16
Private Const AUTH_ENTRY_CHECK_FAIL = -16
Private Const AUTH_NETTABLEFILE_FAIL = -17
Private Const AUTH_NETMAX_EXCEEDED = -18
Private Const AUTH_NETWORK_NOT_ALLOWED = -19

'** return codes for GetSiteCode&() **'
Private Const GSC_OK = 0
Private Const GSC_CRYPKEY_NOT_INITIALIZED = -1
Private Const GSC_ENTRY_FILEOPEN_FAIL = -2

'** return codes for SaveSiteKey&() **'
Private Const SITE_KEY_OK = 0
Private Const SITE_KEY_ENTRY_CHECK_FAIL = -1
Private Const SITE_KEY_ENTRY_CRC_FAIL = -2
Private Const SITE_KEY_FILEWRITE_FAILURE = -3

'** return codes for RegisterTransfer&() **'
Private Const REG_OK = 0
Private Const REG_THIS_ALREADY_AUTHORIZED = -1
Private Const REG_COULDNOT_OPEN_TARGET_REGFILE = -2
Private Const REG_TARGET_ALREADY_REGISTERED = -3
Private Const REG_SOURCE_ALREADY_REGISTERED = -4
Private Const REG_CANNOT_OPEN_REGFILE = -5
Private Const REG_CANNOT_WRITE_REGFILE = -6

'** return codes for TransferOut&() **'
Private Const TO_OK = 0
Private Const TO_THIS_NOT_AUTHORIZED = -1
Private Const TO_REGFILE_NOT_FOUND = -2
Private Const TO_REGFILE_CRC_FAILURE = -3
Private Const TO_DIFFERENT_APPLICATION = -4
Private Const TO_TARGET_ALREADY_HAS_LICENSE = -5
Private Const TO_SITEKEYFILE_NOT_FOUND = -6
Private Const TO_COULDNOT_WRITE_SITEKEYFILE = -7
Private Const TO_RSTKEYFILE_NOT_FOUND = -8
Private Const TO_COULDNOT_WRITE_RSTKEYFILE = -9
Private Const TO_COULDNOT_WRITE_REGKEYFILE = -10
Private Const TO_SOURCE_WRITE_PROTECTED = -11

'** return codes for TransferIn&() **'
Private Const TI_OK = 0
Private Const TI_THIS_ALREADY_AUTHORIZED = -1
Private Const TI_HARDDISK_REGFILE_NOT_FOUND = -2
Private Const TI_HARDDISK_REGFILE_CRC_FAILURE = -3
Private Const TI_REGFILE_NOT_FOUND = -4
Private Const TI_REGFILE_CRC_FAILURE = -5
Private Const TI_HARDDISK_REGFILE_MOVED = -6
Private Const TI_REG_FILES_DONT_MATCH = -7
Private Const TI_SOURCE_HAS_NO_LICENSE = -8
Private Const TI_SITEKEYFILE_NOT_FOUND = -9
Private Const TI_DIFFERENT_SITEKEY = -10
Private Const TI_COULDNOT_WRITE_SITEKEYFILE = -11
Private Const TI_RSTKEYFILE_NOT_FOUND = -12
Private Const TI_DIFFERENT_RSTFILE = -13
Private Const TI_COULDNOT_WRITE_RSTKEYFILE = -14

'** return codes for DirectTransfer&() **'
Private Const DT_OK = 0
Private Const DT_THIS_NOT_AUTHORIZED = -1
Private Const DT_TARGET_APP_NOT_FOUND = -2
Private Const DT_FLOPPY_NOT_ALLOWED = -3
Private Const DT_SITEKEYFILE_NOT_FOUND = -4
Private Const DT_RSTKEYFILE_NOT_FOUND = -5
Private Const DT_COULDNOT_WRITE_SITEKEYFILE = -6
Private Const DT_SOURCE_WRITE_PROTECTED = -7
Private Const DT_SOURCE_SAME_AS_TARGET = -8

'** return codes for ReadyToTry&() **'
'**Note - Most of these error codes will never be seen - they are only given
         'so that you can report them to us if they occur. The only code you
         'may be interested in is RTT_DONE_THIS, which will come up often,
         'and signifies the trial license has already been given.
         'If you get any other error, report it to us. **'
Private Const RTT_OK = 0
Private Const RTT_COULD_NOT_GET_SITE_CODE = -1
Private Const RTT_COULD_NOT_GET_SITE_KEY = -2
Private Const RTT_COULD_NOT_SAVE_SITE_KEY = -3
Private Const RTT_RESERVED_4 = -4
Private Const RTT_BAD_DOS = -5
Private Const RTT_BAD_TRUENAME = -6
Private Const RTT_NO_REDIRECT = -7
Private Const RTT_NO_DPB = -8
Private Const RTT_NO_MEM = -9
Private Const RTT_CANT_GET_CLUSTER = -10
Private Const RTT_BAD_STAT = -11
Private Const RTT_NO_ROOM = -12
Private Const RTT_BAD_SECTOR_READ = -13
Private Const RTT_BAD_SECTOR_WRITE = -14
Private Const RTT_FILE_SEARCH = -15
Private Const RTT_FILE_ACCESS = -16
Private Const RTT_FILE_NOT_FOUND = -17
Private Const RTT_FILE_OPEN = -18
Private Const RTT_DONE_THIS = -19
Private Const RTT_NO_SIG = -20
Private Const RTT_NO_LISTFILE = -21
Private Const RTT_CANT_FIND_DRIVE = -22
Private Const RTT_NO_GOOD_PUTS = -23
Private Const RTT_NO_REAL_DRIVE = -24
Private Const RTT_32BIT_FILE_ACCESS = -25
Private Const RTT_CLOSE_ALL_FILES = -26

'** return codes for KillLicense&() **'
Private Const KL_OK = 0
Private Const KL_CRYPKEY_NOT_INITIALIZED = -1
Private Const KL_CRYPKEY_NOT_AUTHORIZED = -2
Private Const KL_LICENSE_WRITE_PROTECTED = -3

'** function codes for Get1RestInfo&() **'
Private Const G1_OUT_OF_RANGE = -1

'** function codes for GetNumCopies&() **'
Private Const GNC_CRYPKEY_NOT_INITIALIZED = -1

'** function codes for GetOption&() **'
Private Const OPTION_ON = 1
Private Const OPTION_OFF = 0
Private Const OPTION_UNAUTHORIZED = -1

'** function codes for GetRestrictionInfo&() **'
Private Const GRI_OK = 0
Private Const GRI_INVALID = -1

'** function codes for ExplainErr&() **'
Private Const EXP_AUTH_ERR = 1            'GetAuthorization&() errcodes
Private Const EXP_GET_SITECODE_ERR = 2    'GetSiteCode&() errcodes
Private Const EXP_SAVE_SITEKEY_ERR = 3    'SaveSiteKey&() errcodes
Private Const EXP_REG_ERR = 4             'RegisterTransfer&() errorcodes
Private Const EXP_TO_ERR = 5              'TransferOut&() errorcodes
Private Const EXP_TI_ERR = 6              'TransferIn&() errorcodes
Private Const EXP_DT_ERR = 7              'DirectTransfer&() errorcodes
Private Const EXP_INIT_ERR = 8            'InitCrypkey&() errorcodes
Private Const EXP_RTT_ERR = 9             'ReadyToTry&() errorcodes
Private Const EXP_KL_ERR = 10             'KillLicense&() errorcodes
Public Property Get DaysRestrictedGE() As Boolean
Dim AuthOptions As Long
Dim StartDate As Long
Dim NumAllowed As Long
Dim NumUsed As Long
Dim CrypResult As Long

    CrypResult = GetRestrictionInfo(AuthOptions, StartDate, NumAllowed, NumUsed)

    Select Case AuthOptions
        Case RESTR_NONE
            DaysRestrictedGE = False
        Case RESTR_TIME
            DaysRestrictedGE = True
        Case RESTR_RUNS
            DaysRestrictedGE = False
    End Select
End Property

Public Property Get GetNumCurrentNetUsersGE() As Integer
'Function Net Available
    GetNumCurrentNetUsersGE = 0
End Property

Public Function KillLicenseGE() As String
Dim ConfirmCode As String * 80
    KillLicense ConfirmCode
    KillLicenseGE = Trim(ConfirmCode)
End Function


Public Sub ReadyToTryDaysGE()
Dim CrypKeyResult As Integer
Dim numOpts As Integer
Dim NumDays As Integer
Dim numVersion As Integer
Dim NumCopies As Integer
    numOpts = 0
    NumDays = 14
    numVersion = 2
    NumCopies = 1
    CrypKeyResult = readyToTryDays(numOpts, NumDays, numVersion, NumCopies)
    
End Sub

Public Property Get UnlimitedGE() As Boolean
Dim AuthOptions As Long
Dim StartDate As Long
Dim NumAllowed As Long
Dim NumUsed As Long
Dim CrypResult As Long

    CrypResult = GetRestrictionInfo(AuthOptions, StartDate, NumAllowed, NumUsed)

    Select Case AuthOptions
        Case RESTR_NONE
            UnlimitedGE = True
        Case RESTR_TIME
            UnlimitedGE = False
        Case RESTR_RUNS
            UnlimitedGE = False
    End Select
End Property

Public Function OptionValidGE(OptionCheck As Integer) As Boolean
    OptionValidGE = GetOption(mNumOptions, OptionCheck)
End Function

Public Property Get RunsRestrictedGE() As Boolean
Dim AuthOptions As Long
Dim StartDate As Long
Dim NumAllowed As Long
Dim NumUsed As Long
Dim CrypResult As Long
    CrypResult = GetRestrictionInfo(AuthOptions, StartDate, NumAllowed, NumUsed)

    Select Case AuthOptions
        Case RESTR_NONE
            RunsRestrictedGE = False
        Case RESTR_TIME
            RunsRestrictedGE = False
        Case RESTR_RUNS
            RunsRestrictedGE = True
    End Select
End Property
Public Property Get StartDateofAuthorizationGE() As Date
Dim AuthOptions As Long
Dim StartDate As Long
Dim NumAllowed As Long
Dim NumUsed As Long
Dim CrypResult As Long
    CrypResult = GetRestrictionInfo(AuthOptions, StartDate, NumAllowed, NumUsed)
    
    StartDateofAuthorizationGE = Date 'Process(StartDate)
    
End Property
Public Property Get NumberOfDaysRunsUsedGE() As Integer
Dim AuthOptions As Long
Dim StartDate As Long
Dim NumAllowed As Long
Dim NumUsed As Long
Dim CrypResult As Long
    CrypResult = GetRestrictionInfo(AuthOptions, StartDate, NumAllowed, NumUsed)

    NumberOfDaysRunsUsedGE = NumUsed
End Property
Public Property Get NumberOfDaysRunsAllowedGE() As Long
Dim AuthOptions As Long
Dim StartDate As Long
Dim NumAllowed As Long
Dim NumUsed As Long
Dim CrypResult As Long
    CrypResult = GetRestrictionInfo(AuthOptions, StartDate, NumAllowed, NumUsed)

    NumberOfDaysRunsAllowedGE = NumAllowed
End Property
Public Property Let FileNameGE(vData As String)
    mFileName = vData
End Property

Public Property Get GetNumMultiUsersGE() As Integer
    GetNumMultiUsersGE = GetNumMultiUsers()
End Property

Public Property Get GetNumCopiesGE() As Integer
    GetNumCopiesGE = GetNumCopies()
End Property

Public Property Get GetSiteCodeGE() As String
Dim SiteCodeText As String * 30
    GetSiteCodeGE = GetSiteCode(SiteCodeText)
    GetSiteCodeGE = Trim(SiteCodeText)
End Property
Public Property Get FileNameGE() As String
    FileNameGE = mFileName
End Property

Public Property Get GetLevelGE() As Integer
    GetLevelGE = GetLevel(mNumOptions)
End Property
Public Property Let NumOptions(vData As Integer)
    mNumOptions = vData
End Property

Public Property Get GetOptionGE(OptionNumber As Integer) As Integer
    GetOptionGE = GetOption(mNumOptions, OptionNumber)
End Property

Public Property Let NetworkMaxCheckTimeGE(vData As Integer)
    mNetworkMaxCheckTime = vData
End Property

Public Property Get NetworkMaxCheckTimeGE() As Integer
    NetworkMaxCheckTimeGE = mNetworkMaxCheckTime
End Property

Public Sub SaveSiteKeyGE(ByVal SiteKey As String)
Dim CrypReturn As Integer
    CrypReturn = SaveSiteKey(SiteKey)
    If CrypReturn <> 0 Then
        ShowCrypKeyError EXP_SAVE_SITEKEY_ERR, CrypReturn
    End If
End Sub

Public Property Let SiteCodeGE(ByVal vData As String)
    mSiteCode = vData
End Property


Public Property Get SiteCodeGE() As String
    SiteCodeGE = mSiteCode
End Property



Public Property Get GetAuthorizationGE() As Integer
    GetAuthorizationGE = GetAuthorization2(1)
End Property

Public Sub InitCrypkeyGE()
Dim CrypKeyError As Integer
    CrypKeyError = InitCrypkey(mFileName, mMasterKey, mUserKey, 0, mNetworkMaxCheckTime)
    
    If CrypKeyError <> 0 Then
        Call ShowCrypKeyError(FunctionCode:=EXP_INIT_ERR, ErrorCode:=CrypKeyError)
    End If
End Sub

Public Sub ShowCrypKeyError(FunctionCode As Integer, ErrorCode As Integer)
Dim ErrorText As String * 80
Dim Msg As String
    Call ExplainErr2(FunctionCode, ErrorCode, ErrorText)
    Msg = "An error has occured in the licensing protection software. Please note the following error:" & vbCrLf & vbCrLf
    Msg = Msg & "   Error Code: " & ErrorCode & vbCrLf
    Msg = Msg & "   Error Text: " & Trim(ErrorText)
    MsgBox Msg, vbInformation, "Licensing Protection Error"
End Sub
    
Private Function GetCrypKeyError(FunctionCode As Integer, ErrorCode As Integer) As String
Dim ErrorText As String * 80
Dim Msg As String
    Call ExplainErr2(FunctionCode, ErrorCode, ErrorText)
    GetCrypKeyError = Trim(ErrorText)
End Function

Public Sub EndCrypKeyGE()
    EndCrypKey
End Sub



Public Property Get CrypKeyVersionGE() As String
Dim CrypKeyResult As Integer
    CrypKeyResult = crypkeyVersion
    CrypKeyVersionGE = Left$(CStr(CrypKeyResult), 1) & "." & Right$(CStr(CrypKeyResult), 1)
End Property



Public Property Let SiteKeyGE(ByVal vData As String)
    mSiteKey = vData
End Property


Public Property Get SiteKeyGE() As String
    SiteKeyGE = mSiteKey
End Property



Public Property Let MasterKeyGE(ByVal vData As String)
    mMasterKey = vData
End Property


Public Property Get MasterKeyGE() As String
    MasterKeyGE = mMasterKey
End Property


Public Property Let UserKeyGE(ByVal vData As String)
    mUserKey = vData
End Property


Public Property Get UserKeyGE() As String
    UserKeyGE = mUserKey
End Property



Private Sub Class_Terminate()
'Let License Manager know we are leaving
'    cCrypKey.EndCrypKeyGE
End Sub

