VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "RWebLicenseManager"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Implements IRWebLicenseManager2

Const DECREMENT_FLAG_ASYNC As Integer = -99
Const DECREMENT_FLAG_SILENT As Integer = -98

'****************** FOR ASYNC PROCESSING **************************

' Implements Runnable interface, a free type lib from Microsoft codeflow
' This has only one method in it, Runnable_Start which is fired when the timer starts
Implements Runnable

' Sleep API Declaration
Private Declare Sub SleepAPI Lib "kernel32" Alias "Sleep" ( _
    ByVal dwMilliseconds As Long)
    
' Public Events
Public Event Complete(Result As Long)
'Public Event Cancelled()
'Public Event Status(ByVal i As Long, ByRef Cancel As Boolean)

Private m_lInterval As Long
Private m_bRunning As Boolean

'****************** end of FOR ASYNC PROCESSING **************************

Public Enum LicenseManagerTypeEnum
    lmtClient
    lmtLicenseServer
End Enum

'Crypkey Object
Private CKey As CrypKeySDK7

'Flag
Private blnIsInitialized As Boolean

'Local variable
Private eLicenseType As LicenseTypeEnum
Private eLimitType As LimitTypeEnum
Private eLicenseManagerType As LicenseManagerTypeEnum
'Private strLicenseServerFolder As String
Private strErrMsg As String
Private blnAuthorizationChanged As Boolean
Private blnAuthorizationCancelled As Boolean

'Error related variable
Private strLastErrorMessage As String
Private objLastError As RWebLicenseError

Private myInstanceId As Integer

Friend Property Set LastError(value As RWebLicenseError)
    Set objLastError = value
End Property

Public Property Get LastError() As RWebLicenseError
    Set LastError = objLastError
End Property

Public Property Get LastErrorMessage() As String
    LastErrorMessage = objLastError.Description     'strLastErrorMessage
End Property

Public Property Get AuthorizationChanged() As Boolean
    AuthorizationChanged = blnAuthorizationChanged
End Property

Public Property Get AuthorizationCancelled() As Boolean
    AuthorizationCancelled = blnAuthorizationCancelled
End Property

Public Property Let LocalExeFolder(value As String)
    strLocalExeFolder = value
End Property

Public Property Get LocalExeFolder() As String
    LocalExeFolder = strLocalExeFolder
End Property

Friend Property Get CrypkeyObject() As CrypKeySDK7
    Set CrypkeyObject = CKey
End Property

Public Function Init(ByVal eType As LicenseManagerTypeEnum, ByVal sLicenseFolder As String) As Long
Dim lInit As Long
    
    eLicenseManagerType = eType
    If eLicenseManagerType = lmtLicenseServer Then
        blnIsServerLicenseManager = True
        strLocalExeFolder = sLicenseFolder
    Else
        blnIsServerLicenseManager = False
    End If
    
    strLicenseFolder = Trim(sLicenseFolder)
    strPrevLicenseFolder = ""
    
    getDefaultSetting
    blnShowRetryForm = True
    
    If CKey Is Nothing Then
        On Error Resume Next
        
        Set CKey = New CrypKeySDK7
        
        If CKey Is Nothing Then
            lInit = vbObjectError + 1000
            
            strErrMsg = "Authorization not installed properly." & vbCrLf & vbCrLf & "Please contact Petroleum Data Systems International Pty Ltd."
        
            setLastError 0, lInit, strErrMsg
            
            
            Init = lInit
            Exit Function
        End If
    End If
    

    blnIsInitialized = True
    lInit = initializeCrypKey
    If objManager Is Nothing Then
        Set objManager = Me
    End If
    
'    Do While lInit = CKInitFileNotFound And Not blnAuthorizationCancelled
'        Authorize
'    Loop
    
    Init = lInit
End Function

Private Function isCrypKeyInitialized() As Boolean
Dim lCheck As Long

    If CKey Is Nothing Then
        Set CKey = New CrypKeySDK7
        initializeCrypKey
    End If

    lCheck = CKey.CrypKeyVersion
    If lCheck < 0 Then
        If lCheck = -111 Then
            isCrypKeyInitialized = False
        End If
        Exit Function
    End If
    
    isCrypKeyInitialized = True
End Function

Private Function initializeCrypKey() As Long
    Dim lInit As Long
    Dim strHeader As String
    
    'If isCrypKeyInitialized Then Exit Function
    
    If CKey Is Nothing Then
        Set CKey = New CrypKeySDK7
    End If
    
    If strPrevLicenseFolder <> strLicenseFolder Then
    
        CKey.EndCrypKey
        'lInit = CKey.InitCrypKey(strLicenseFolder & "\" & strAppName, strMasterKey, strUserKey, lngAllowFloppy, lngTimeOut)
        
        Set CKey = CreateCrypkeyObject(strLicenseFolder, lInit)
        
        If lInit <> CKInitOk Then
            strErrMsg = "An error has occured in the licensing protection software. Please note the following error:" & vbCrLf & vbCrLf & "Error Code: {NUM}" & vbCrLf & "{EXP}"
            
            If lInit = -1 Then
                strErrMsg = "License not found, please check again your license location." & vbCrLf & vbCrLf & "Error Code: {NUM}" & vbCrLf & "{EXP}"
            End If
            
            If lInit = -209 Or lInit = -27 Then
                strErrMsg = "Make sure the crp32002.ngn file is located in your license directory." & vbCrLf & vbCrLf & "Error Code: {NUM}" & vbCrLf & "{EXP}"
            End If
            
            setLastError CKExplainEnum.CKInitializeError, lInit, strErrMsg
        End If
        
        strPrevLicenseFolder = strLicenseFolder 'ARS-20120823 ex ARS-20120430
    
    End If
    
    initializeCrypKey = lInit
End Function

Public Function GetAuthorization(Optional nDecrement As Long = 0) As Long
Dim lInit As Long
Dim lAuth As Long
Dim lAuthKey As Long

Dim bRetryRetryAuthorize As Boolean
Dim bRetryRetry As Boolean
Dim bRetryCancelled As Boolean
Dim bRetryAuthorizedSuccess As Boolean

'Dim bAuthChanged As Boolean
'Dim bAuthCancelled As Boolean

Dim lForm As Long


    If nDecrement = DECREMENT_FLAG_ASYNC Then
        'ARS-20121129
        'this process is license checking with 0 decrement
        If Not m_bRunning Then
            m_bRunning = True
            mStart.Start Me
        End If
        Exit Function
    End If

    lInit = initializeCrypKey
    
'    If blnIsServerLicenseManager Then
'        Dim oLicense As RWebLicense
'        Set oLicense = GetLicense
'        If Not oLicense Is Nothing Then
'            If oLicense.LimitType = LimitTypeEnum.limDays Then
'                CKey.GetAuthorization2 1
'            End If
'        End If
'    End If
    
    Dim oLic As New RWebLicense
    
    lAuth = CKey.GetAuthorization2(nDecrement)
    
    If (nDecrement = DECREMENT_FLAG_SILENT) Then
      'jika silent, maka return hasil authorization (fail/success) tanpa memunculkan sitecode
      'meskipun failed
      GoTo exit_function
    End If
    
    If lAuth <> CKAuthOk Then
        If lAuth = CKAuthNotPresent Or _
            lAuth < CKAuthOk Then
        
            clearLastError
            
            blnAuthorizationCancelled = False
            
            Do While ((lAuth < CKAuthOk) And (Not blnAuthorizationCancelled))
            
                If lAuth = -17 Then
                    MsgBox "Cannot open network usertable file, please check license folder privileges.", vbInformation, AuthCaption    '"R-WEB Authorization"
                End If
                
                lAuth = showAuthorizationForm(blnAuthorizationChanged, blnAuthorizationCancelled)
                If blnAuthorizationCancelled Then GoTo exit_function
            
            Loop
            
            If lAuth <> CKAuthOk Then
                Debug.Print "Error authorization"
            End If

        Else
            strErrMsg = "An error has occured in the licensing protection software. Please note the following error:" & vbCrLf & vbCrLf & "Error Code: {NUM}" & vbCrLf & "{EXP}"
            setLastError CKExplainEnum.CKAuthError, lAuth, strErrMsg
            
            If lAuth > 0 Then
            
                'if waiting for license,
                'default error message has wrong spelled word "QUEUE", overwrite it?
                strErrMsg = "{EXP}"
                setLastError CKExplainEnum.CKAuthError, lAuth, strErrMsg
RetryAuthorization:
                
                If blnShowRetryForm Then
                    
                    showRetryForm bRetryRetry, bRetryRetryAuthorize, bRetryCancelled, bRetryAuthorizedSuccess
                
                    If bRetryAuthorizedSuccess Then
                        lAuth = CKey.GetAuthorization2(nDecrement)
                        GoTo exit_function
                
                    ElseIf bRetryRetryAuthorize Then

                        showAuthorizationForm blnAuthorizationChanged, blnAuthorizationCancelled
                        If blnAuthorizationCancelled Then GoTo exit_function
                        lAuth = CKey.GetAuthorization2(nDecrement)
                        
                    ElseIf bRetryRetry Then
                        GoTo RetryAuthorization
                    
                    ElseIf bRetryCancelled Then
                        If frmCrypKeyAuthorize.Visible Then
                            showAuthorizationForm blnAuthorizationChanged, blnAuthorizationCancelled
                            If blnAuthorizationCancelled Then GoTo exit_function
                        Else
                            GoTo exit_function
                        End If
                    End If
                
                End If
            End If
        End If
    End If
    
exit_function:
    GetAuthorization = lAuth
End Function

Public Function GetLicense() As RWebLicense
'this function always return RWebLicense object
'to check invalid license -> MaxUsers = -1
Dim objRWebLicense As RWebLicense
Dim lInit As Long
Dim lAuth As Long

    Set objRWebLicense = New RWebLicense
    
    If Not blnIsInitialized Then
        strErrMsg = "RWebLicenseManager is not initialized"
        setLastError 0, 0, strErrMsg
        
        GoTo exit_function
    End If
    
    getDefaultSetting
    
    lInit = initializeCrypKey
    
    If lInit = CKInitOk Then
        'lAuth = CKey.GetAuthorization2(0)
        fillLicense objRWebLicense
        
'        If lAuth = CKAuthOk Then
'            'Set objRWebLicense = New RWebLicense
'        Else
'            strErrMsg = "An error has occured in the licensing protection software. Please note the following error:" & vbCrLf & vbCrLf & "Error Code: {NUM}" & vbCrLf & "{EXP}"
'            setLastError CKExplainEnum.CKAuthError, lAuth, strErrMsg
'        End If
'    Else
'        strErrMsg = "An error has occured in the licensing protection software. Please note the following error:" & vbCrLf & vbCrLf & "Error Code: {NUM}" & vbCrLf & "{EXP}"
'
'        setLastError CKExplainEnum.CKInitializeError, lInit, strErrMsg
    End If
    
exit_function:
    Set GetLicense = objRWebLicense
    
End Function


Private Function showAuthorizationForm(ByRef bAuthChanged_out As Boolean, ByRef bCancelled_out As Boolean) As Long
'Dim frm As frmCrypKeyAuthorize
Dim lAuth As Long

'    If objManager Is Nothing Then Set objManager = Me
    
    lAuth = frmCrypKeyAuthorize.showAuthorizationForm
    
    'global var
    blnAuthorizationChanged = frmCrypKeyAuthorize.bAuthorizationChanged
    blnAuthorizationCancelled = frmCrypKeyAuthorize.bAuthorizationCancelled
    
    
    'return parameter
    bAuthChanged_out = frmCrypKeyAuthorize.bAuthorizationChanged
    bCancelled_out = frmCrypKeyAuthorize.bAuthorizationCancelled
    
    Unload frmCrypKeyAuthorize
    Set frmCrypKeyAuthorize = Nothing
    
    'showAuthorizationForm = IIf(objLicense Is Nothing, -1, 0)
    initializeCrypKey
    showAuthorizationForm = CKey.GetAuthorization2(0)
End Function

Private Function showRetryForm(ByRef bRetry_out As Boolean, ByRef bRetryAuthorize_out As Boolean, ByRef bCancel_out As Boolean, ByRef bAuthorizeSuccess_out) As Long
'Dim frm As frmCrypKeyRetry

    frmCrypKeyRetry.Show vbModal
    
    bRetry_out = frmCrypKeyRetry.bRetry
    bRetryAuthorize_out = frmCrypKeyRetry.bRetryAuthorize
    bCancel_out = frmCrypKeyRetry.bCancel
    bAuthorizeSuccess_out = frmCrypKeyRetry.bAuthorizeSuccess
    
    Unload frmCrypKeyRetry
    Set frmCrypKeyRetry = Nothing
    
    showRetryForm = 0
End Function


Public Function Authorize() As Long
Dim lInit As Long
Dim bAuthChanged As Boolean
Dim bAuthCancelled As Boolean

Dim strOldLicenseFolder As String

    strOldLicenseFolder = strLicenseFolder
    showAuthorizationForm blnAuthorizationChanged, blnAuthorizationCancelled
    
    If blnAuthorizationCancelled Then
        If strOldLicenseFolder <> strLicenseFolder Then
            strLicenseFolder = strOldLicenseFolder
            lInit = initializeCrypKey
        End If
        Exit Function
    End If
    
    Exit Function


    lInit = initializeCrypKey

'    If objManager Is Nothing Then
'        Set objManager = Me
'    End If

    blnAuthorizationChanged = False
    blnAuthorizationCancelled = False

    If lInit = CKInitOk Then
        Load frmCrypKeyAuthorize
        frmCrypKeyAuthorize.showAuthorizationForm
        
        blnAuthorizationChanged = frmCrypKeyAuthorize.bAuthorizationChanged
        blnAuthorizationCancelled = frmCrypKeyAuthorize.bAuthorizationCancelled
    End If
    
    Unload frmCrypKeyAuthorize
    ReleaseObject frmCrypKeyAuthorize
    
    Authorize = GetAuthorization
End Function


Public Function GetLevel(nNumberOfOptions As Long) As Long
    GetLevel = CKey.GetLevel(nNumberOfOptions)
End Function


Public Function GetOption(nNumberOfOptions As Long, nOptionNumber As Long) As Long
    GetOption = CLng(CKey.GetOption(nNumberOfOptions, nOptionNumber))
End Function


Public Function GetSiteCode() As String
Dim strSiteCode As String

'Dim oCKey As New CrypKeySDK7
'Dim lInit As Long
'    lInit = oCKey.InitCrypKey(App.Path & "\" & strAppName, cstrMasterKey7, cstrUserKey7, lngAllowFloppy, lngTimeOut)
'    If lInit = 0 Then
'        oCKey.GetSiteCode strSiteCode
'    End If
'
'    GetSiteCode = strSiteCode
    
'    If Not CKey Is Nothing Then
'        CKey.GetSiteCode strSiteCode
'        GetSiteCode = strSiteCode
'    End If

Dim oCKey As CrypKeySDK7
Dim lInit As Long
    'to get a sitecode, always initialize crypkey against localexefolder
    'after that, re-init against licensefolder
    'no matter any different crypkey object (CKey, oCKey), they always refere to the same object in memory
    'initializing 1 crypkey object will initialize all instance of crypkey object
    Set oCKey = CreateCrypkeyObject(strLocalExeFolder, lInit)
    If lInit = 0 Then
        oCKey.GetSiteCode strSiteCode
        GetSiteCode = strSiteCode
    Else
        strErrMsg = "An error has occured in the licensing protection software. Please note the following error:" & vbCrLf & vbCrLf & "Error Code: {NUM}" & vbCrLf & "{EXP}"
        setLastError CKExplainEnum.CKSiteCodeError, lInit, strErrMsg
    End If
    Set oCKey = CreateCrypkeyObject(strLicenseFolder, lInit)
    
    'oCKey.EndCrypKey
    Set oCKey = Nothing
End Function




Friend Function AuthorizeKey(ByVal sSiteKey As String) As Long
Dim lKey As CKKeyErrorEnum

    If Not blnIsInitialized Then
        strErrMsg = "RWebLicenseManager is not initialized"
        setLastError 0, 0, strErrMsg
        Exit Function
    End If


    On Error GoTo errhandler
    
'    Dim oCKey As CrypKeySDK7
'    Dim lInit As Long
'    Set oCKey = CreateCrypkeyObject(strLocalExeFolder, lInit)
    
    Dim strSiteCode As String
    CKey.GetSiteCode strSiteCode
    
    lKey = CKey.SaveSiteKey(sSiteKey & Chr$(0))
    
    If lKey <> CKKeyOk Then
        strErrMsg = "An error has occured in the licensing protection software. Please note the following error:" & vbCrLf & vbCrLf & "Error Code: {NUM}" & vbCrLf & "{EXP}"
        setLastError CKExplainEnum.CKSaveSiteKeyError, lKey, strErrMsg
    End If

'    oCKey.EndCrypKey
'    Set oCKey = Nothing
    
    AuthorizeKey = lKey
    
errhandler:
End Function

Public Function RemoveAuthorization() As Long
Dim lKill As CKKeyErrorEnum
Dim lInit As Long
Dim strConfirm As String

    If Not blnIsInitialized Then
        strErrMsg = "RWebLicenseManager is not initialized"
        setLastError 0, 0, strErrMsg
        Exit Function
    End If
    
    lInit = initializeCrypKey
    
    If lInit = 0 Then
    
        lKill = CKey.KillLicense(strConfirm)
    
        If lKill <> CKKeyOk Then
            If lKill = -2 Then
                RemoveAuthorization = 0
                Exit Function
            Else
                strErrMsg = "An error has occured in the licensing protection software. Please note the following error:" & vbCrLf & vbCrLf & "Error Code: {NUM}" & vbCrLf & "{EXP}"
                setLastError CKExplainEnum.CKKillLicenseError, lKill, strErrMsg
            End If
        
        Else
        
            RemoveAuthorization = 0
            Exit Function
            
        End If
        
    Else
    
        RemoveAuthorization = lInit
    
    End If
    
    'RemoveAuthorization = (lInit = 0 Or lErrEnum = -2)
    
End Function

Private Sub ShowLicenseForm()
        
        '//ARS-Test
        'just for test
'        Set frmCrypKeyRetry.CKey = CKey
'        frmCrypKeyRetry.Show
End Sub




'-------- private method

Private Sub getDefaultSetting()
    strAppName = cstrAppName
    strUserKey = cstrUserKey7 + Chr$(0)
    strMasterKey = cstrMasterKey7 + Chr$(0)
End Sub


Friend Function FloatingLicenseTakeSnapshot(pnEntries As Long) As Long
    FloatingLicenseTakeSnapshot = CKey.FloatingLicenseTakeSnapshot(pnEntries)
End Function

Friend Function FloatingLicenseGetRecord(nRecord As Long, pRecord As CrypKeySDK7FloatRecord) As Long
    FloatingLicenseGetRecord = CKey.FloatingLicenseGetRecord(nRecord, pRecord)
End Function

Friend Function CKTimeString(pbstrTimeString As String, cktime As Long) As Long
    CKTimeString = CKey.CKTimeString(pbstrTimeString, cktime)
End Function



Private Sub setLastError(lngFunctionCode As Long, lngErrorNumber As Long, Optional pCustomMessage As String)
''use these tag in pCustomMessage to be replaced
''{NUM} -> for error number
''{FUNC} -> for function code
''{EXP} -> for explanation
'Dim strMsgTemplate As String
'
'    strMsgTemplate = "An error has occured, please note the following error: " & vbCrLf & vbCrLf & _
'                "Error Code: {NUM}" & vbCrLf & "{EXP}"
'
'    If Trim(pCustomMessage) <> "" Then
'        strMsgTemplate = pCustomMessage
'    End If
'
'    strMsgTemplate = Replace(strMsgTemplate, "{NUM}", lngErrorNumber)
'    strMsgTemplate = Replace(strMsgTemplate, "{FUNC}", lngFunctionCode)
'    strMsgTemplate = Replace(strMsgTemplate, "{EXP}", CKey.ExplainErr(lngFunctionCode, lngErrorNumber))
'
'
'    Set objLastError = New RWebLicenseError
'    With objLastError
'        .FunctionCode = lngFunctionCode
'        .ErrorCode = lngErrorNumber
'        .Description = strMsgTemplate
'    End With
'
'    strLastErrorMessage = strMsgTemplate


    Set objLastError = GetRWebLicenseError(lngFunctionCode, lngErrorNumber, pCustomMessage)
    
End Sub

Private Sub clearLastError()
    Set objLastError = Nothing
    strLastErrorMessage = ""
End Sub

Private Sub fillLicense(ByRef obj As RWebLicense)
Dim lErrNum As Long
Dim lTry As Long

Dim nAuthOpt As Long
Dim nStartDate As Long
Dim nNumberAllowed As Long
Dim nNumberUsed As Long
Dim nConsumed As Long

Dim uLicenseOptions As LicenseOptionType
    
    If Not obj Is Nothing Then
    
        lErrNum = CKey.GetRestrictionInfo(nAuthOpt, nStartDate, nNumberAllowed, nNumberUsed)
        CKey.FloatingLicenseTakeSnapshot nConsumed
    
        eLicenseType = IIf(CKey.GetNumMultiUsers > 0, licNetwork, licStandalone)
    
        Select Case nAuthOpt
            Case 0
                eLimitType = limUnlimited
            Case 1
                eLimitType = limDays
            Case 2
                eLimitType = limRuns
        End Select
    
    
        With obj
            'custom property
            .LicenseType = eLicenseType
            .LimitType = eLimitType
            .LevelType = CKey.GetLevel(20)
            
            'users
            .MaxUsers = CKey.GetNumMultiUsers
            .LicenseConsumed = nConsumed
            .LicenseRemaining = .MaxUsers - .LicenseConsumed
            
            'limitation
            .MaxLimit = nNumberAllowed
            .LimitRemaining = nNumberAllowed - nNumberUsed
            .LimitUsed = nNumberUsed
            
            'date
            .StartDate = nStartDate
            .LicenseFolder = strLicenseFolder
            
            'LicenseOptions
            Dim i As Integer
            For i = LBound(uLicenseOptions.Options) To UBound(uLicenseOptions.Options)
                uLicenseOptions.Options(i) = CKey.GetOption(UBound(uLicenseOptions.Options), i)
            Next
            obj.LicenseOption = uLicenseOptions
            
        End With
    
    End If
End Sub



Private Sub Class_Initialize()
'
    'untuk cleanup apabila sebelumnya rweb crash dan masih ada object RWebLicenseManager
    'yang tersisa di memory
    If Not objManager Is Nothing Then
        objManager.Dispose
        ReleaseObject objManager
    End If

    intObjectCount = intObjectCount + 1
    myInstanceId = intObjectCount
    Debug.Print "RWebLicenseManager instance #" & myInstanceId & " created (" & Now() & ")"
    
End Sub

Private Sub Class_Terminate()
'    If CKey Is Nothing Then
'        Set CKey = New CrypKeySDK7
'    End If
'
'    CKey.EndCrypKey
'    ReleaseObject objManager
'    ReleaseObject CKey

    If intObjectCount = 1 Then
        If CKey Is Nothing Then
            Set CKey = New CrypKeySDK7
        End If
        
        CKey.EndCrypKey
        
        ReleaseObject CKey
        
        ReleaseObject objManager
        
    End If
    
    Debug.Print "RWebLicenseManager instance #" & myInstanceId & " terminated (" & Now() & ")"
    intObjectCount = intObjectCount - 1
    
End Sub

Public Sub Dispose()

    If intObjectCount = 1 Then
        If CKey Is Nothing Then
            Set CKey = New CrypKeySDK7
        End If
        
        CKey.EndCrypKey
            
        ReleaseObject CKey
        ReleaseObject objManager
        
    End If
    
    
    
    On Error Resume Next
Dim lCnt As Long
    For lCnt = Forms.Count - 1 To 0 Step -1
        Unload Forms(lCnt).Name
        ReleaseObject Forms(lCnt)
    Next lCnt
    

    
End Sub



'****************** Implementation of IRWebLicenseManager2 **************************

Private Property Get IRWebLicenseManager2_AuthorizationCancelled() As Boolean
   IRWebLicenseManager2_AuthorizationCancelled = Me.AuthorizationCancelled()
End Property

Private Property Get IRWebLicenseManager2_AuthorizationChanged() As Boolean
   IRWebLicenseManager2_AuthorizationChanged = Me.AuthorizationChanged()
End Property

Private Function IRWebLicenseManager2_Authorize() As Long
   IRWebLicenseManager2_Authorize = Me.Authorize()
End Function

Private Sub IRWebLicenseManager2_Dispose()
   Me.Dispose
End Sub

Private Function IRWebLicenseManager2_GetAuthorization(Optional nDecrement As Long = 0&) As Long
   IRWebLicenseManager2_GetAuthorization = Me.GetAuthorization(nDecrement)
End Function

Private Function IRWebLicenseManager2_GetAuthorizationAsync() As Long
   IRWebLicenseManager2_GetAuthorizationAsync = Me.GetAuthorization(DECREMENT_FLAG_ASYNC)
End Function

Private Function IRWebLicenseManager2_GetAuthorizationSilent() As Long
   IRWebLicenseManager2_GetAuthorizationSilent = Me.GetAuthorization(DECREMENT_FLAG_SILENT)
End Function

Private Function IRWebLicenseManager2_GetLevel(nNumberOfOptions As Long) As Long
   IRWebLicenseManager2_GetLevel = GetLevel(nNumberOfOptions)
End Function

Private Function IRWebLicenseManager2_GetLicense() As RWebLicense
   IRWebLicenseManager2_GetLicense = Me.GetLicense()
End Function

Private Function IRWebLicenseManager2_GetOption(nNumberOfOptions As Long, nOptionNumber As Long) As Long
   IRWebLicenseManager2_GetOption = Me.GetOption(nNumberOfOptions, nOptionNumber)
End Function

Private Function IRWebLicenseManager2_GetSiteCode() As String
   IRWebLicenseManager2_GetSiteCode = Me.GetSiteCode()
End Function

Private Function IRWebLicenseManager2_Init(ByVal eType As Integer, ByVal sLicenseFolder As String) As Long
   IRWebLicenseManager2_Init = Me.Init(eType, sLicenseFolder)
End Function

Private Property Get IRWebLicenseManager2_LastError() As RWebLicenseError
   IRWebLicenseManager2_LastError = Me.LastError
End Property

Private Property Get IRWebLicenseManager2_LastErrorMessage() As String
   IRWebLicenseManager2_LastErrorMessage = Me.LastErrorMessage
End Property

Private Property Let IRWebLicenseManager2_LocalExeFolder(RHS As String)
   Me.LocalExeFolder = RHS
End Property

Private Property Get IRWebLicenseManager2_LocalExeFolder() As String
   IRWebLicenseManager2_LocalExeFolder = Me.LocalExeFolder
End Property

Private Function IRWebLicenseManager2_RemoveAuthorization() As Long
   IRWebLicenseManager2_RemoveAuthorization = Me.RemoveAuthorization()
End Function




'****************** FOR ASYNC PROCESSING **************************
'ARS-20121129

'Public Property Get Interval() As Long
'   Interval = m_lInterval
'End Property
'
'Public Property Let Interval(ByVal lInterval As Long)
'   m_lInterval = lInterval
'End Property


'Friend Sub Start()
'   If Not m_bRunning Then
'      m_bRunning = True
'      ' Call the mStart module.  This uses a timer to
'      ' fire the Runnable_Start() implementation,
'      ' which ensures we yield control back to the
'      ' caller before the processing starts.  This
'      ' ensures that the processing runs asynchronously
'      ' to the client.  Easy!!!
'      mStart.Start Me
'   Else
'      ' Just checking....
'      Err.Raise 32540, App.EXEName & ".RWebLicenseManager", "Already running."
'   End If
'End Sub

'Friend Sub StartNonAsync()
'   ' Just here to demonstrate what happens if
'   ' you call a normal AX EXE method
'   Runnable_Start
'End Sub

Private Sub Runnable_Start()
'will be an async call if executed via mStart.Start
Dim lAuth As Long
   
   lAuth = Me.GetAuthorization(0)
   
   ' Completion status:
   RaiseEvent Complete(lAuth)
      
   
   ' All done:
   m_bRunning = False
   
End Sub

