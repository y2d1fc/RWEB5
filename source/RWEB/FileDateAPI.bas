Attribute VB_Name = "FileDateAPI"
Option Explicit

Public Const OFS_MAXPATHNAME = 260
Public Const OF_READWRITE = &H2

Type OFSTRUCT
  cBytes As Byte
  fFixedDisk As Byte
  nErrCode As Integer
  Reserved1 As Integer
  Reserved2 As Integer
  szPathName(OFS_MAXPATHNAME) As Byte
End Type

Public Type FILETIME
  dwLowDateTime As Long
  dwHighDateTime As Long
End Type

Public Type SYSTEMTIME
  wYear As Integer
  wMonth As Integer
  wDayOfWeek As Integer
  wDay As Integer
  wHour As Integer
  wMinute As Integer
  wSecond As Integer
  wMilliseconds As Long
End Type

Public Type TIME_ZONE_INFORMATION
  Bias As Long
  StandardName(32) As Integer
  StandardDate As SYSTEMTIME
  StandardBias As Long
  DaylightName(32) As Integer
  DaylightDate As SYSTEMTIME
  DaylightBias As Long
End Type

Public Declare Sub GetLocalTime Lib "kernel32" (lpSystemTime As SYSTEMTIME)

Public Declare Function GetFileTime Lib "kernel32" _
  (ByVal hFile As Long, lpCreationTime As FILETIME, lpLastAccessTime _
  As FILETIME, lpLastWriteTime As FILETIME) As Long

Public Declare Function SetFileTime Lib "kernel32" (ByVal hFile As Long, _
  lpCreationTime As FILETIME, lpLastAccessTime As FILETIME, lpLastWriteTime _
  As FILETIME) As Long

Public Declare Function FileTimeToSystemTime Lib "kernel32" (lpFileTime _
  As FILETIME, lpSystemTime As SYSTEMTIME) As Long
  
Public Declare Function FileTimeToLocalFileTime Lib "kernel32" (lpFileTime _
  As FILETIME, lpLocalFileTime As FILETIME) As Long

Public Declare Function SystemTimeToFileTime Lib "kernel32" (lpSystemTime _
  As SYSTEMTIME, lpFileTime As FILETIME) As Long

Public Declare Function OpenFile Lib "kernel32" (ByVal lpFileName As _
  String, lpReOpenBuff As OFSTRUCT, ByVal wStyle As Long) As Long

Public Declare Function CloseHandle Lib "kernel32" (ByVal hFile As Long) As Long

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

Public Const SEE_MASK_INVOKEIDLIST = &HC
Public Const SEE_MASK_NOCLOSEPROCESS = &H40
Public Const SEE_MASK_FLAG_NO_UI = &H400

Declare Function ShellExecuteEX Lib "shell32.dll" Alias _
"ShellExecuteEx" (SEI As SHELLEXECUTEINFO) As Long

Public Function GetFileDateString(CT As FILETIME) As String

  Dim ST As SYSTEMTIME
  Dim LT As FILETIME
  Dim r As Long
  Dim ds As Single

' convert the System FILETIME into a local FILETIME
  r = FileTimeToLocalFileTime(CT, LT)

' convert the local FILETIME to a
' valid SYSTEMTIME format for display
  r = FileTimeToSystemTime(LT, ST)
  If r Then
    ds = DateSerial(ST.wYear, ST.wMonth, ST.wDay)
    GetFileDateString = Format$(ds, "DDDD MMMM D, YYYY")
  Else: GetFileDateString = ""
  End If
End Function
Public Function GetFileDateTimeString(CT As FILETIME) As String
  Dim ST As SYSTEMTIME
  Dim r As Long
  Dim ds As Single

' convert the passed FILETIME to a
' valid SYSTEMTIME format for display

  r = FileTimeToSystemTime(CT, ST)
  If r Then
    ds = DateSerial(ST.wYear, ST.wMonth, ST.wDay)
    GetFileDateTimeString = Format$(ds, "dd-Mmm-yyyy") _
     & " " & ST.wHour & ":" & ST.wMinute & ":" & ST.wSecond
  Else: GetFileDateTimeString = ""
  End If
End Function
Public Function GetLocalFileDateTime(CT As FILETIME) As Variant
  
  Dim ST As SYSTEMTIME
  Dim LT As FILETIME
  Dim r As Long
  Dim dv As Variant
  Dim tv As Variant
   
' convert the System FILETIME into a local FILETIME
  r = FileTimeToLocalFileTime(CT, LT)

' convert the local FILETIME to a
' valid SYSTEMTIME format for display
  r = FileTimeToSystemTime(LT, ST)
  
  If r Then
    dv = DateSerial(ST.wYear, ST.wMonth, ST.wDay)
    tv = TimeSerial(ST.wHour, ST.wMinute, ST.wSecond)
    GetLocalFileDateTime = dv + tv
  End If
  
End Function
Public Function GetSystemDateString(ST As SYSTEMTIME) As String
  Dim r As Long
  Dim ds As Single
  
  ds = DateSerial(ST.wYear, ST.wMonth, ST.wDay)
  If ds Then
    GetSystemDateString = Format$(ds, "DDDD MMMM D, YYYY")
  Else
    GetSystemDateString = "error!"
  End If
End Function

