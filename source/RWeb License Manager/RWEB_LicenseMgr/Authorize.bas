Attribute VB_Name = "Authorize"
Option Explicit

#If PE Then
    Global Const sAppExeName As String = "PE.LIC"
#Else
    Global Const sAppExeName As String = "RWEB.EXE"
#End If

Global objLicenseManager As RWebLicenseManager
Global objLicense As RWebLicense
'Global g_IsRWebLicenseServer As Boolean

Public Function InitializeCrypKey() As Boolean
Dim sMsg As String
Dim szLicServerFixed As String * 255
Dim nPathLen As Long
Dim rInit As Long


    On Error GoTo err_handler

    InitializeCrypKey = False

    'disconnect it first for re-initialization
    If Not (objLicenseManager Is Nothing) Then
        ReleaseObject objLicenseManager
    End If
    
    On Error Resume Next
    
    Set objLicenseManager = New RWebLicenseManager
    objLicenseManager.LocalExeFolder = App.Path '//ARS-20111026 - this line to give additional info to the new version of PDSILicense.dll
    
    're-check if failed to create instance
    If (objLicenseManager Is Nothing) Then
        MsgBox "Authorization not installed properly." & vbCrLf & vbCrLf & "Please contact Petroleum Data Systems International Pty Ltd.", vbCritical + vbOKOnly, "Unexpected Error"
        Exit Function
    End If
    
    On Error GoTo err_handler
    
    
    '//ARS
    'Please set g_IsRWebLicenseServer in sub Main, so this module can be used
    'as shared module in RWeb and RWeb_LicenseMgr
'        If g_IsRWebLicenseServer Then
'            'RWeb LicenseMgr
            rInit = objLicenseManager.Init(lmtLicenseServer, App.Path)
'        Else
'            'RWeb Client
'            rInit = objLicenseManager.Init(lmtClient, g_LicenseServer)
'        End If
    '//-end of ARS

    If rInit <> CKInitOk Then
        sMsg = objLicenseManager.LastErrorMessage
        
        'show custom error message for these condition below
        If rInit = -209 Or rInit = -27 Then
            sMsg = sMsg & vbCr & vbCr & "Make sure the crp32002.ngn file is located in your license directory."
        End If
        
        If rInit = -21 Then
            sMsg = sMsg & vbCr & vbCr & "Obtain a newer License Manager program."
        End If
        
        'MsgBox "An error has occured in the licensing protection software. Please note the following error:" & vbCrLf & vbCrLf & "Error Code: " & rInit & vbCrLf & sMsg, vbInformation
        MsgBox sMsg, vbInformation
        Exit Function
    End If

    InitializeCrypKey = True

exit_function:
   Exit Function

err_handler:
   InitializeCrypKey = False
   Resume exit_function

End Function


Public Function RWebAuthorized() As Boolean
Dim sMsg As String
Dim nAuthResult As Long     'CKAuthErrorEnum
Dim nReadyToTryResult As Long 'CKTryErrorEnum
Dim nKillLicenseResult As Long  'CKKillErrorEnum
Dim sKillConfirmCode As String
Dim objErr As RWebLicenseError

    RWebAuthorized = False

On Error GoTo err_handler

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
    ReleaseObject objLicense
    If Not objLicenseManager Is Nothing Then objLicenseManager.Dispose
    ReleaseObject objLicenseManager
End Sub

