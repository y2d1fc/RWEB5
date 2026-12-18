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

Implements IRWebLicense2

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


'---------- Implementation of RWebLicense2

Private Function IRWebLicense2_GetLevelTypeString() As String
   IRWebLicense2_GetLevelTypeString = Me.GetLevelTypeString()
End Function

Private Function IRWebLicense2_GetLicenseOptionString() As String
   IRWebLicense2_GetLicenseOptionString = GetLicenseOptionToString(Me.LicenseOption)
End Function

Private Function IRWebLicense2_GetLicenseTypeString() As String
   IRWebLicense2_GetLicenseTypeString = Me.GetLicenseTypeString()
End Function

Private Function IRWebLicense2_GetLimitTypeString() As String
   IRWebLicense2_GetLimitTypeString = Me.GetLimitTypeString()
End Function

Private Property Get IRWebLicense2_LevelType() As LevelTypeEnum
   IRWebLicense2_LevelType = Me.LevelType
End Property

Private Property Get IRWebLicense2_LicenseConsumed() As Long
   IRWebLicense2_LicenseConsumed = Me.LicenseConsumed
End Property

Private Property Get IRWebLicense2_LicenseFolder() As String
   IRWebLicense2_LicenseFolder = Me.LicenseFolder
End Property

Private Property Get IRWebLicense2_LicenseOption() As LicenseOptionType
   IRWebLicense2_LicenseOption = Me.LicenseOption
End Property

Private Property Get IRWebLicense2_LicenseRemaining() As Long
   IRWebLicense2_LicenseRemaining = Me.LicenseRemaining
End Property

Private Property Get IRWebLicense2_LicenseType() As LicenseTypeEnum
   IRWebLicense2_LicenseType = Me.LicenseType
End Property

Private Property Get IRWebLicense2_LimitRemaining() As Long
   IRWebLicense2_LimitRemaining = Me.LimitRemaining
End Property

Private Property Get IRWebLicense2_LimitType() As LimitTypeEnum
   IRWebLicense2_LimitType = Me.LimitType
End Property

Private Property Get IRWebLicense2_LimitUsed() As Long
   IRWebLicense2_LimitUsed = Me.LimitUsed
End Property

Private Property Get IRWebLicense2_MaxLimit() As Long
   IRWebLicense2_MaxLimit = Me.MaxLimit
End Property

Private Property Get IRWebLicense2_MaxUsers() As Long
   IRWebLicense2_MaxUsers = Me.MaxUsers
End Property

Private Property Get IRWebLicense2_StartDate() As Long
   IRWebLicense2_StartDate = Me.StartDate
End Property
