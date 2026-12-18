VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "RWebLicense"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Public Enum LicenseTypeEnum
    licStandalone
    licNetwork
End Enum

Public Enum LimitTypeEnum
    limUnlimited
    limDays
    limRuns
End Enum

Public Enum LevelTypeEnum
    levFull = 1
    levExpress = 2
    levEvaluation
End Enum

Private Const maxOption As Integer = 20
Private Const minOption As Integer = 1

Public Type LicenseOptionType
    Options(minOption To maxOption) As Boolean
End Type

Private eLicenseType As LicenseTypeEnum
Private eLimitType As LimitTypeEnum
Private eLevelType As LevelTypeEnum
Private lngLicenseConsumed As Long
Private lngLicenseRemaining As Long
Private lngMaxUsers As Long
Private lngMaxLimit As Long
Private lngLimitRemaining As Long
Private lngLimitUsed As Long
Private lStartDate As Long

Private bLicenseOption As LicenseOptionType
Private strLicenseFolder As String

'StartDate
Friend Property Let StartDate(value As Long)
    lStartDate = value
End Property

Public Property Get StartDate() As Long
    StartDate = lStartDate
End Property

'LevelType
Friend Property Let LevelType(value As LevelTypeEnum)
    eLevelType = value
End Property

Public Property Get LevelType() As LevelTypeEnum
    LevelType = eLevelType
End Property


'LicenseType
Friend Property Let LicenseType(value As LicenseTypeEnum)
    eLicenseType = value
End Property

Public Property Get LicenseType() As LicenseTypeEnum
    LicenseType = eLicenseType
End Property

'LimitType
Friend Property Let LimitType(value As LimitTypeEnum)
    eLimitType = value
End Property

Public Property Get LimitType() As LimitTypeEnum
    LimitType = eLimitType
End Property


'LicenseConsumed
Friend Property Let LicenseConsumed(value As Long)
    lngLicenseConsumed = value
End Property

Public Property Get LicenseConsumed() As Long
    LicenseConsumed = lngLicenseConsumed
End Property


'LicenseRemaining
Friend Property Let LicenseRemaining(value As Long)
    lngLicenseRemaining = value
End Property

Public Property Get LicenseRemaining() As Long
    LicenseRemaining = lngLicenseRemaining
End Property

'MaxUsers
Friend Property Let MaxUsers(value As Long)
    lngMaxUsers = value
End Property

Public Property Get MaxUsers() As Long
    MaxUsers = lngMaxUsers
End Property


'MaxLimit
Friend Property Let MaxLimit(value As Long)
    lngMaxLimit = value
End Property

Public Property Get MaxLimit() As Long
    MaxLimit = lngMaxLimit
End Property


'LimitRemaining
Friend Property Let LimitRemaining(value As Long)
    lngLimitRemaining = value
End Property

Public Property Get LimitRemaining() As Long
    LimitRemaining = lngLimitRemaining
End Property

'LimitUsed
Friend Property Let LimitUsed(value As Long)
    lngLimitUsed = value
End Property

Public Property Get LimitUsed() As Long
    LimitUsed = lngLimitUsed
End Property


'LicenseOption
Public Property Get LicenseOption() As LicenseOptionType
    LicenseOption = bLicenseOption
End Property

Friend Property Let LicenseOption(value As LicenseOptionType)
    bLicenseOption = value
End Property


'LicenseFolder
Public Property Get LicenseFolder() As String
    LicenseFolder = strLicenseFolder
End Property

Friend Property Let LicenseFolder(value As String)
    strLicenseFolder = value
End Property

'public function
Public Function GetLicenseTypeString() As String
    GetLicenseTypeString = GetLicenseTypeToString(eLicenseType)
End Function

Public Function GetLimitTypeString() As String
    GetLimitTypeString = GetLimitTypeToString(eLimitType)
End Function

Public Function GetLevelTypeString() As String
    GetLevelTypeString = GetLevelTypeToString(eLevelType)
End Function



