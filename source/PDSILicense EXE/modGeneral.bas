Attribute VB_Name = "modGeneral"
Option Explicit

'FOR DEVELOPMENT TEST
'Public Const cblnIsUsingCrypkey7Key As Boolean = True
'Public Const cblnIsUsingExampleExe As Boolean = False



#If PE Then

    'change this block for PE license manager
    Public Const cstrAppName As String = "PE.LIC"
    Public Const cstrUserKey7 As String = "D4AA92B437F995"
    Public Const cstrMasterKey7 As String = "e07478aa03e829578782900e16f1c327ea7e4be3cf243f23efb534018d1d4886b9432c5fa65a2dea95a7d22cde8e4641ee52d3a1bdc01bd37c803eb7a5fe8d602261d633f0d65ee8565947a65c481eebbdd27ec34fd9a60d6bef67866edacf670d0ece037761dea2d5f426f946c7053a20f7a8bacd4ad4f2fb593f6e1c2aee86"

    '//ARS-20120416
    Public Const AuthCaption As String = "Pressure Explorer Authorization"

#Else

    '//ARS-20120416
    Public Const AuthCaption As String = "R-WEB Authorization"

    'Const
    'Public Const cstrAppNameEXAMPLE As String = "example.exe"
    'Public Const cstrAppNameRWEB As String = "RWEB.EXE"
    Public Const cstrAppName As String = "RWEB.EXE"
    
    'Crypkey7 example key
    'Public Const cstrUserKey7 As String = "D050 815C D1A2 A79D B1"
    'Public Const cstrMasterKey7 As String = "6a6167abf35cb0253b91761971cfcecfe79b6935d6e77905f5b29a45badd3a4f21315cee18798f96ef1861455c0f18643746f1183580caa6a3f5ef6d8e3dd7e15da0f3ab21414b8fbe549d385552f816406b15040070d636ab2153d715e71c6c2eeda08f58503f64ce9183759075949ff249013d045b55907aa6924c5d707546"
    
    'Crypkey7 PDSI key
    'Company Number: 79562
    'Pwd Number: 1812540346
    Public Const cstrUserKey7 As String = "D4AA92B437F995C3A1"
    Public Const cstrMasterKey7 As String = "c397405b20de79590a3123c19300a2b51023adff67ada1755a06bb31e09d6874bedbad5a906d0fd32b4b13cec060b3fa24ad4ef3107ac1237d19a3cc95dbdb269de4850081b595f26f6d6b645b0b6aaca231fdd2d7ca0ee60d379113304273098ab4ec3afec1e1a99a717564cc657cf5e1a76afdff1197770e6384166673aaea"
    
    'Crypkey6 key
    'Public Const cstrUserKey6 As String = "D4AA 92B4 37F9 95C3 A1"
    'Public Const cstrMasterKey6 As String = "1ce74739c412bf4b385ec3f7f42223b1eeef33d3b6fb961211f6e680aa7de1c9d595d29407834d6cedbec602142b373db33dad3acc4e52e682830a74ec760590fa013cb0bd898c07bb0fe9f4ffe4e1821f6a19d470959fe5fec81a033c106dabea0ed367b45f1a1237bb3268bf84ffa071db08b0aa095cd80e21fa0a51ff0e73"

#End If

Public Const lngAllowFloppy As Boolean = 0
Public Const lngTimeOut As Long = 300
Public Const CUSTOM_FUNCTION_CODE = -999
Public Const CUSTOM_ERROR_CODE = -999

'Public strAppTitle As String
Public strPrevLicenseFolder As String   'ARS-20120823 ex ARS-20120430
Public strLicenseFolder As String
Public blnIsServerLicenseManager As Boolean
Public strLocalExeFolder As String

Public strAppName As String
Public strUserKey As String
Public strMasterKey As String
Public strSectionSetting As String

Public blnShowRetryForm As Boolean

Public objManager As RWebLicenseManager
Public intObjectCount As Integer

'Public frmAuth As New frmCrypKeyAuthorize
'Public frmRetry As New frmCrypKeyRetry

Public Function GetLicenseTypeToString(LicenseType As LicenseTypeEnum) As String
Dim strReturn As String
    Select Case LicenseType
        Case licStandalone
            strReturn = "Standalone"
        Case licNetwork
            strReturn = "Network"
    End Select
    GetLicenseTypeToString = strReturn
End Function

Public Function GetLimitTypeToString(LimitType As LimitTypeEnum) As String
Dim strReturn As String
    Select Case LimitType
        Case limUnlimited
            strReturn = "Unlimited"
        Case limDays
            strReturn = "Limit by Days"
        Case limRuns
            strReturn = "Limit by Runs"
    End Select
    GetLimitTypeToString = strReturn
End Function

Public Function GetLevelTypeToString(LevelType As LevelTypeEnum) As String
Dim strReturn As String
    Select Case LevelType
        Case levEvaluation
            strReturn = "Evaluation License"
        Case levExpress
            strReturn = "Express License"
        Case levFull
            strReturn = "Full License"
        Case Else
            strReturn = "Evaluation License"
    End Select
    GetLevelTypeToString = strReturn
End Function

Public Sub ReleaseObject(obj)
    If Not (obj Is Nothing) Then
        Set obj = Nothing
    End If
End Sub

Public Function GetRWebLicenseError(lngFunctionCode As Long, lngErrorNumber As Long, Optional pCustomMessage As String) As RWebLicenseError
'use these tag in pCustomMessage to be replaced
'{NUM} -> for error number
'{FUNC} -> for function code
'{EXP} -> for explanation
Dim strMsgTemplate As String
Dim oErr As RWebLicenseError
Dim oCKey As CrypKeySDK7

    strMsgTemplate = "An error has occured, please note the following error: " & vbCrLf & vbCrLf & _
                "Error Code: {NUM}" & vbCrLf & "{EXP}"

    If Trim(pCustomMessage) <> "" Then
        strMsgTemplate = pCustomMessage
    End If
    
    Set oCKey = New CrypKeySDK7
    
    strMsgTemplate = Replace(strMsgTemplate, "{NUM}", lngErrorNumber)
    strMsgTemplate = Replace(strMsgTemplate, "{FUNC}", lngFunctionCode)
    'strMsgTemplate = Replace(strMsgTemplate, "{EXP}", objManager.CrypkeyObject.ExplainErr(lngFunctionCode, lngErrorNumber))
    strMsgTemplate = Replace(strMsgTemplate, "{EXP}", oCKey.ExplainErr(lngFunctionCode, lngErrorNumber))
    
    Set oErr = New RWebLicenseError
    With oErr
        .FunctionCode = lngFunctionCode
        .ErrorCode = lngErrorNumber
        .Description = strMsgTemplate
    End With
    
    Set GetRWebLicenseError = oErr
End Function

'Public Function CreateEmptyLicense() As RWebLicense
'Dim obj As RWebLicense
'    Set obj = New RWebLicense
'
'    Set CreateEmptyLicense = obj
'End Function

Public Sub FontFormControls(obj As Object)
    'dummy sub
End Sub

'Public Sub SaveAppInfo(key As String, value As String)
'    SaveSetting App.Title, strSectionSetting, key, value
'End Sub
'
'Public Function GetAppInfo(key As String) As Variant
'    GetAppInfo = GetSetting(App.Title, strSectionSetting, key)
'End Function

'Public Sub ShowMessage(msg As String)
'    MsgBox msg, vbOKOnly + vbInformation, "Message"
'End Sub


'//ARS 20111023
Public Function CreateCrypkeyObject(sLicenseFolder As String, Optional ByRef lResult_out As Long) As CrypKeySDK7
Dim oCKey As New CrypKeySDK7

    lResult_out = oCKey.InitCrypKey(sLicenseFolder & "\" & strAppName, strMasterKey, strUserKey, lngAllowFloppy, lngTimeOut)
    
    Set CreateCrypkeyObject = oCKey
    
End Function


Public Function GetLicenseOptionToString(LicenseOption As LicenseOptionType) As String
    Dim i As Integer
    Dim Result As String
    For i = LBound(LicenseOption.Options) To UBound(LicenseOption.Options)
        If LicenseOption.Options(i) = True Then
            Result = Result & "1"
        Else
            Result = Result & "0"
        End If
    Next
    
    GetLicenseOptionToString = Result
End Function
