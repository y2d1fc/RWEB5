Attribute VB_Name = "Authorize"
Option Explicit

Global CKey As CrypKeyCOM7Lib.CrypKeySDK7

Dim rInit As CKInitErrorEnum
'Global sMasterKey As String * 56
'Global sUserKey As String * 24

Global sMasterKey6 As String    ' * 256
Global sUserKey6 As String      ' * 24
Global bUsingCrypKey6 As Boolean

Dim sSiteCode As String
'Dim nOptionResult As CKOptionErrorEnum
Dim nOptions As Long
Dim nOption As Long
Dim nOptLevel As Long
'Dim nCodeResult As CKCodeErrorEnum

Public objLicenseManager As RWebLicenseManager

Public objLicense As RWebLicense

Public Function InitializeCrypKey() As Boolean
    
    Dim szLicServerFixed As String
    Dim nPathLen As Long
    Dim blnReinitialized As Boolean

    On Error GoTo ErrorHandler
    
    'Assume failed
    InitializeCrypKey = False
    blnReinitialized = False
    
ReInitialize:
    
    'Define license directory
    If g_LicenseServer = "" Then
        g_LicenseServer = App.Path
    End If
    
        '//ARS 20110823
        g_LicenseServer = Trim(g_LicenseServer)
        If Right(g_LicenseServer, 1) = "\" Then
            'remove '\' sign from the last character
            g_LicenseServer = Left(g_LicenseServer, Len(g_LicenseServer) - 1)
        End If
        
        If Right(UCase(g_LicenseServer), 9) = "\RWEB.EXE" Then
            g_LicenseServer = Left(g_LicenseServer, Len(g_LicenseServer) - 9)
        End If
        
        szLicServerFixed = g_LicenseServer
        '//end of ARS 20110823
    
    
'    nPathLen = Len(g_LicenseServer + "\RWEB.EXE") + 1
'    If nPathLen < 255 Then
'        szLicServerFixed = g_LicenseServer + "\RWEB.EXE"    ' + Chr$(0)
'    End If
'
'    'Check for license
'    'New API doesn't need file name
'    szLicServerFixed = Trim$(szLicServerFixed)
'    If Right$(UCase$(szLicServerFixed), 9) = "\RWEB.EXE" Then
'        szLicServerFixed = Left$(szLicServerFixed, Len(szLicServerFixed) - 9)
'    End If
    
    '**********************************************************
    '//ARS 20110819
    'new API code
        Dim sMsg As String
        Set objLicenseManager = New RWebLicenseManager
        
        Dim lngInit As Long
        objLicenseManager.LocalExeFolder = App.Path
        lngInit = objLicenseManager.Init(LicenseManagerTypeEnum.lmtClient, szLicServerFixed)
        
        If lngInit <> CKInitOk Then
            If lngInit = -1 Then
                'just make sure, if no license tag, we try to get a license from local folder
                If blnReinitialized Then Exit Function
                
                g_LicenseServer = ""
                blnReinitialized = True
                GoTo ReInitialize
            Else
                sMsg = objLicenseManager.LastErrorMessage
                
                'show custom error message for these condition below
                If lngInit = -209 Or lngInit = -27 Then
                    sMsg = sMsg & vbCr & vbCr & "Make sure the crp32002.ngn file is located in your license directory."
                End If
                
                If lngInit = -21 Then
                    sMsg = sMsg & vbCr & vbCr & "Obtain a newer License Manager program."
                End If
                
                
                'MsgBox "An error has occured in the licensing protection software. Please note the following error:" & vbCrLf & vbCrLf & "Error Code: " & rInit & vbCrLf & sMsg, vbInformation
                MsgBox sMsg, vbInformation
                Exit Function
            End If
        End If
        
        '
        g_LicenseServer = szLicServerFixed
        
        'objLicense is not nothing tidak dapat digunakan sebagai patokan sukses/tidak
        'karena License selalu terbentuk GetLicense diexecute
        'Set objLicense = objLicenseManager.GetLicense()
        'Success
    
    '//-end of ARS 20110819
    '**********************************************************
    
    InitializeCrypKey = True
    
    Exit Function
    
ErrorHandler:
    
    'Clean up
    If Not objLicenseManager Is Nothing Then objLicenseManager.Dispose  '//ARS
    Set objLicenseManager = Nothing
    Set objLicense = Nothing
    
End Function


Public Function RWebAuthorized() As Boolean
Dim sMsg As String
Dim nAuthResult As CKAuthErrorEnum
'Dim nReadyToTryResult As CKTryErrorEnum
'Dim nKillLicenseResult As CKKillErrorEnum
'Dim sKillConfirmCode As String

    RWebAuthorized = False
    
'''   '//ARS
'''RetryAuthorization:
'''   nAuthResult = objLicenseManager.GetAuthorization(1) ' CKey.GetAuthorization2(1)   'Use 1 as decrement
'''
'''   If nAuthResult <> 0 Then
'''        If nAuthResult < CKAuthOk Then
'''             nAuthResult = objLicenseManager.Authorize
'''             If nAuthResult <> 0 Then Exit Function
'''        Else
'''            Exit Function
'''         End If
'''    End If
'''
'''
'''Set objLicense = objLicenseManager.GetLicense()
'''   '//end of ARS

   '//ARS 20110819
   '//RWebAuthorized selalu menggunakan 0 saat GetAuthorization karena
   '//kemungkinan dapat dipanggil bbrp kali, sehingga akan selalu mengurangi limit terutama bila
   '//Limit Type = Limit by Run
   On Error GoTo err_handler

    Dim objErr As RWebLicenseError

   nAuthResult = objLicenseManager.GetAuthorization(0)   'Use 0 as decrement

   If nAuthResult <> CKAuthOk Then
        If objLicenseManager.AuthorizationCancelled Then GoTo exit_function
   
        Set objErr = objLicenseManager.LastError
        If nAuthResult = CKAuthNotPresent Then
        Else
           If nAuthResult > CKAuthOk Then   'queue for license
                RWebAuthorized = False
           
           ElseIf nAuthResult = CKAuthNetworkNotAllowed Then
                sMsg = "A network license has not been issued or network privileges have not been granted to the license server that you are attempting to connect to."
                'LogError CLng(nAuthResult), sMsg, "RWebAuthorized"
                MsgBox "Authorization Failure" & vbCrLf & vbCrLf & sMsg, vbInformation, "R-WEB Authorization"
           
           Else
                If (Not objErr Is Nothing) Then
                    sMsg = objErr.Description
                    
                    'LogError nAuthResult, CKey.GetLastError, "RWebAuthorized"
                    'LogError CLng(nAuthResult), sMsg, "RWebAuthorized"
                    
                    MsgBox "Authorization Failure" & vbCrLf & vbCrLf & sMsg, vbInformation, "R-WEB Authorization"
                End If
           End If
        End If
        GoTo exit_function

    End If
   '//end of ARS 20110819
   
   RWebAuthorized = True

exit_function:
    'ReleaseObject nAuthResult
    Exit Function

err_handler:
    If Err.Number = 429 Then
        MsgBox "Authorization not installed properly."
    Else
        LogError Err.Number, Err.Description, "RWebAuthorized"
    End If
    Resume exit_function

End Function

Public Sub EndCrypKey()
   
    If Not objLicense Is Nothing Then
        Set objLicense = Nothing
    End If
    
    '//ARS
    If Not objLicenseManager Is Nothing Then
        objLicenseManager.Dispose
        Set objLicenseManager = Nothing
    End If
    
End Sub
