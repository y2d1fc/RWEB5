Attribute VB_Name = "Setting"
Option Explicit

'api declaration
Private Declare Function GetPrivateProfileString Lib "kernel32" Alias _
    "GetPrivateProfileStringA" (ByVal lpApplicationName As String, ByVal lpKeyName As Any, _
    ByVal lpDefault As String, ByVal lpReturnedString As String, ByVal nSize As Long, _
    ByVal lpFileName As String) As Long
Private Declare Function WritePrivateProfileString Lib "kernel32" Alias _
    "WritePrivateProfileStringA" (ByVal lpApplicationName As String, ByVal lpKeyName As Any, _
    ByVal lpString As Any, ByVal lpFileName As String) As Long
Private Declare Function WritePrivateProfileSection Lib "kernel32" Alias _
    "WritePrivateProfileSectionA" (ByVal lpAppName As String, ByVal lpString As String, _
    ByVal lpFileName As String) As Long
Private Declare Function GetPrivateProfileSection Lib "kernel32" Alias _
    "GetPrivateProfileSectionA" (ByVal lpAppName As String, ByVal lpReturnedString As String, _
    ByVal nSize As Long, ByVal lpFileName As String) As Long

Public Function GetKeyValue(ByVal FileName As String, ByVal Section As String, ByVal Key As String) As String
    On Error Resume Next
    Dim lngTemp As Long
    Dim strTemp As String * 255
    lngTemp = GetPrivateProfileString(ByVal Section & Chr$(0), ByVal Key & Chr$(0), _
        "", ByVal strTemp, Len(strTemp), ByVal FileName & Chr$(0))
    GetKeyValue = Left(strTemp, lngTemp)
End Function

Public Function WriteKeyValue(ByVal FileName As String, ByVal Section As String, ByVal Key As String, ByVal Value As String) As Long
    Dim lngTemp As Long
    On Error Resume Next
    lngTemp = WritePrivateProfileString(ByVal Section & Chr$(0), ByVal Key & Chr$(0), _
         ByVal Value & Chr$(0), ByVal FileName & Chr$(0))
    WriteKeyValue = lngTemp
End Function


