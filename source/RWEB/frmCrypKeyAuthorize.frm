VERSION 5.00
Begin VB.Form frmCrypKeyAuthorize 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "R-WEB Authorization"
   ClientHeight    =   6300
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   6135
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   HelpContextID   =   27
   Icon            =   "frmCrypKeyAuthorize.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6300
   ScaleWidth      =   6135
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdAquire 
      Caption         =   "Aquire"
      Enabled         =   0   'False
      Height          =   345
      Left            =   90
      TabIndex        =   7
      Top             =   5790
      Visible         =   0   'False
      Width           =   705
   End
   Begin VB.OptionButton optLicenseType 
      Caption         =   "Use a floating license:"
      Height          =   315
      Index           =   1
      Left            =   150
      TabIndex        =   4
      Top             =   4290
      Width           =   2025
   End
   Begin VB.OptionButton optLicenseType 
      Caption         =   "License this machine:"
      Height          =   315
      Index           =   0
      Left            =   150
      TabIndex        =   0
      Top             =   1980
      Value           =   -1  'True
      Width           =   2025
   End
   Begin VB.Frame fraLicenseServer 
      Caption         =   "Enter the path to the Floating License server: "
      Height          =   885
      Left            =   150
      TabIndex        =   18
      Top             =   4650
      Width           =   5835
      Begin VB.CommandButton Command1 
         Caption         =   "..."
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   5280
         TabIndex        =   6
         TabStop         =   0   'False
         ToolTipText     =   "Browse directories"
         Top             =   300
         UseMaskColor    =   -1  'True
         Width           =   345
      End
      Begin VB.TextBox txtLicenseServer 
         Height          =   315
         Left            =   150
         TabIndex        =   5
         Top             =   300
         Width           =   5085
      End
   End
   Begin VB.PictureBox Picture1 
      BackColor       =   &H00C0FFFF&
      Height          =   1785
      Left            =   120
      ScaleHeight     =   1725
      ScaleWidth      =   5820
      TabIndex        =   12
      Top             =   120
      Width           =   5880
      Begin VB.Label Label6 
         BackStyle       =   0  'Transparent
         Caption         =   "Provide your company details, site code (below), and license requirements (Full or Evaluation)."
         Height          =   435
         Left            =   60
         TabIndex        =   17
         Top             =   1140
         Width           =   5670
      End
      Begin VB.Label Label5 
         BackStyle       =   0  'Transparent
         Caption         =   "support@r-web.com"
         Height          =   195
         Left            =   300
         TabIndex        =   16
         Top             =   810
         Width           =   1890
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "+61 8 9260 9777"
         Height          =   195
         Left            =   270
         TabIndex        =   15
         Top             =   600
         Width           =   1395
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   "R-WEB Limited"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   270
         TabIndex        =   14
         Top             =   360
         Width           =   3315
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "For R-WEB Authorization, contact us at:"
         Height          =   195
         Left            =   30
         TabIndex        =   13
         Top             =   30
         Width           =   3210
      End
   End
   Begin VB.CommandButton cmdClose 
      Cancel          =   -1  'True
      Caption         =   "Close"
      Height          =   465
      Left            =   3225
      TabIndex        =   9
      Top             =   5700
      Width           =   1935
   End
   Begin VB.CommandButton cmdAuthorize 
      Caption         =   "Process Authorization"
      Height          =   465
      Left            =   900
      TabIndex        =   8
      Top             =   5700
      Width           =   1935
   End
   Begin VB.Frame fraAuthorization 
      Caption         =   "Please enter your authorization: "
      Height          =   885
      Left            =   150
      TabIndex        =   11
      Top             =   3210
      Width           =   5835
      Begin VB.TextBox txtAuthorizationKey 
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Left            =   150
         TabIndex        =   3
         Text            =   "D635 A0C9 D7C9 305E C6BD C6E3 43"
         Top             =   300
         Width           =   5505
      End
   End
   Begin VB.Frame fraSiteCode 
      Caption         =   "Your Site code is: "
      Height          =   855
      Left            =   150
      TabIndex        =   10
      Top             =   2310
      Width           =   5835
      Begin VB.CommandButton cmdCopySiteCode 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   5310
         Picture         =   "frmCrypKeyAuthorize.frx":0442
         Style           =   1  'Graphical
         TabIndex        =   2
         TabStop         =   0   'False
         ToolTipText     =   "Copy the site code to the clipboard"
         Top             =   300
         UseMaskColor    =   -1  'True
         Width           =   405
      End
      Begin VB.TextBox txtSiteCode 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Left            =   150
         Locked          =   -1  'True
         TabIndex        =   1
         TabStop         =   0   'False
         Text            =   "DE42 B2B4 2CCB 2693 22"
         Top             =   300
         Width           =   5085
      End
   End
End
Attribute VB_Name = "frmCrypKeyAuthorize"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public bAuthorizationChanged As Boolean
Public bAuthorizationCancelled As Boolean
Public bRetry As Boolean

Private objLicense As RWebLicense
Private lAuthErr As Long

Public Function showAuthorizationForm() As Long
    
    Me.Visible = False
    lAuthErr = 0
    Me.Show vbModal
    Set objLicense = New RWebLicense
    
    showAuthorizationForm = lAuthErr
End Function

Private Sub cmdAuthorize_Click()
Dim bRegistered As Boolean
Dim lAuth As Long
Dim bAuthorize As Boolean
Dim bRetry As Boolean
Dim bCancel As Boolean

Dim oldShowRetryForm As Boolean

    oldShowRetryForm = blnShowRetryForm

    If optLicenseType(0).value Then
        If Not objManager Is Nothing Then objManager.Dispose
        ReleaseObject objManager
        Set objManager = New RWebLicenseManager
        objManager.Init lmtClient, strLicenseFolder
        
        'blnShowRetryForm = oldShowRetryForm
        
        bRegistered = (objManager.AuthorizeKey(txtAuthorizationKey.Text) = 0)
        If bRegistered Then
           bAuthorizationChanged = True
           'SaveApplicationSetting
           Set objLicense = objManager.GetLicense()
           Unload Me
        Else
            MsgBox objManager.LastErrorMessage, vbInformation, "R-WEB Authorization"
        End If
    Else
        
        If Not objManager Is Nothing Then objManager.Dispose
        ReleaseObject objManager
        Set objManager = New RWebLicenseManager
        
        Dim lInit As Long
        lInit = objManager.Init(lmtClient, txtLicenseServer.Text)
        
        'blnShowRetryForm = oldShowRetryForm
        If lInit <> CKInitOk Then
            If lInit = -1 Then
                MsgBox "Cannot authorize specified Floating License server path, please check again.", vbInformation, "R-WEB Authorization"
                Exit Sub
            End If
            Exit Sub
        End If
        
        lAuth = objManager.GetAuthorization
        
        'try it twice
        If lAuth = -4 Then
            ReleaseObject objManager
            Set objManager = New RWebLicenseManager
            objManager.Init lmtClient, txtLicenseServer.Text
            lAuth = objManager.GetAuthorization
        End If
        
        If lAuth = 0 Then
            Set objLicense = objManager.GetLicense()
            If Not objLicense Is Nothing Then
                bAuthorizationChanged = True
                'SaveApplicationSetting
                'Set objLicense = objManager.GetLicense()
                Unload Me
'            Else
'                MsgBox objManager.LastErrorMessage, vbInformation
            End If
        ElseIf lAuth < 0 Then
            If lAuth = -111 Then    '
                MsgBox "Cannot authorize specified Floating License server path, please check again.", vbInformation, "R-WEB Authorization"
                Exit Sub
            Else
                MsgBox objManager.LastErrorMessage, vbInformation, "R-WEB Authorization"
            End If
        ElseIf lAuth > 0 Then
            If Not blnShowRetryForm Then
                Unload Me
            End If
            
'            If blnShowRetryForm Then
'
'                Me.Hide
'                Load frmCrypKeyRetry
'                frmCrypKeyRetry.ShowRetryForm False
'
'                bAuthorize = frmCrypKeyRetry.bAuthorize
'                bRetry = frmCrypKeyRetry.bRetry
'                bCancel = frmCrypKeyRetry.bCancel
'
'                Unload frmCrypKeyRetry
'                Set frmCrypKeyRetry = Nothing
'
'                If bAuthorize Then
'                    'objManager.Dispose
'
'                ElseIf bRetry Then
''                    objManager.Dispose
'                    cmdAuthorize_Click
'
'                ElseIf bCancel Then
''                    objManager.Dispose
'                    'cmdClose_Click
'                End If
'            Else
'                MsgBox objManager.LastErrorMessage, vbInformation
'            End If
        End If
    End If
    

''Dim nKeyResult As CKKeyErrorEnum
''Dim sMsg As String
''Dim sAuthorizationKey As String
''Dim sLicenseServer As String
''Dim rInit As CKInitErrorEnum
''Dim rAuth As CKAuthErrorEnum
''Dim szLicServerFixed As String * 255
''Dim szLicServerVar As String
''Dim nPathLen As Long
'
'    'If CKey Is Nothing Then
'    '    Exit Sub
'    'End If
'
''If Len(txtLicenseServer.Text) <> 0 Then
'
'bInAuthorization = True
'
'EndCrypKey
'
'If optLicenseType(1).Value = True Then    'Floating license
'   sLicenseServer = Trim$(txtLicenseServer.Text)
'   'sLicenseServer = sLicenseServer & "\RWEB.EXE"
'   'ReleaseObject CKey
'   'EndCrypKey
'   If Not (m_CKey Is Nothing) Then
'      m_CKey.EndCrypKey
'   End If
'   ReleaseObject m_CKey
'
'   'Set CKey = New CRYPKEYCOMLib.CrypKeySDK
'   'Set m_CKey = New CRYPKEYCOMLib.CrypKeySDK
''   If Not bUsingCrypKey6 Then
''      Set m_CKey = CreateObject("CrypKey.SDK")
''   Else
''      Set m_CKey = CreateObject("CrypKey.SDK6")
''   End If
'   Set m_CKey = CreateObject("CRYPKEYCOMLib.CrypKeySDK")
'
'   ' If (CKey Is Nothing) Then
'   If (m_CKey Is Nothing) Then
'      MsgBox "Authorization not installed properly." & vbCrLf & vbCrLf & "Please contact Petroleum Data Systems International Pty Ltd.", vbCritical + vbOKOnly, "Unexpected Error"
'      Exit Sub
'   End If
'   'rInit = m_CKey.InitCrypKey(sLicenseServer & "\RWEB.EXE", "FA8D 57C4 024B F67B E819 155B DB7B 2855 D666 2855 A2C5", "D4AA 92B4 37F9 95C3 A1", 0, 300)
'
'   nPathLen = Len(sLicenseServer + "\RWEB.EXE") + 1
'   If nPathLen < 255 Then
'      szLicServerFixed = sLicenseServer + "\RWEB.EXE" + Chr$(0)
'      szLicServerVar = sLicenseServer + "\RWEB.EXE" + Chr$(0)
'   End If
'
''   If Not bUsingCrypKey6 Then
''      If nPathLen < 255 Then
''         rInit = m_CKey.InitCrypKey(szLicServerVar, sMasterKey, sUserKey, 0, 300)
''      Else
''         rInit = m_CKey.InitCrypKey(sLicenseServer & "\RWEB.EXE", sMasterKey, sUserKey, 0, 300)
''      End If
''   Else
'      If nPathLen < 255 Then
'         rInit = m_CKey.InitCrypKey(szLicServerVar, sMasterKey6, sUserKey6, 0, 300)
'      Else
'         rInit = m_CKey.InitCrypKey(sLicenseServer & "\RWEB.EXE", sMasterKey6, sUserKey6, 0, 300)
'      End If
''   End If
'
'   If rInit <> CKInitOk Then
'      'MsgBox CKey.GetLastError
'      'LogError CLng(rInit), CKey.GetLastError, "RWebAuthorized"
'      sMsg = m_CKey.ExplainErr(CKInitializeError, rInit)   'CKInitializeError=8
'      'MsgBox "Authorization not installed properly." & vbCrLf & vbCrLf & "Please contact Petroleum Data Systems International Pty Ltd.", vbCritical + vbOKOnly, "Unexpected Error"
'      MsgBox "An error has occured in the licensing protection software. Please note the following error:" & vbCrLf & vbCrLf & "Error Code: " & rInit & vbCrLf & sMsg, vbInformation
'      'Exit Function
'   End If
'
'   rAuth = m_CKey.GetAuthorization2(0) < CKAuthOk   'Use 0 as decrement
'   If rAuth < CKAuthOk Then   'Use 0 as decrement
'      sMsg = m_CKey.ExplainErr(CKAuthError, rAuth)
'      MsgBox "An error has occured in the licensing protection software. Please note the following error:" & vbCrLf & vbCrLf & "Error Code: " & rAuth & vbCrLf & sMsg, vbInformation
'      If Not (m_CKey Is Nothing) Then
'         m_CKey.EndCrypKey
'      End If
'
'      ReleaseObject m_CKey
'      EndCrypKey
'      End
'   Else
'
'      'Save sLicenseServer
'      OpenSettingsRS sLocalPath
'      UpdateSettingInRS App.Title, "Settings", "LicenseServer", sLicenseServer
'      SaveSettingsRS
'      CloseSettingsRS
'
'       'RWebAuthorized
'
'      If Not (m_CKey Is Nothing) Then
'         m_CKey.EndCrypKey
'      End If
'
'      ReleaseObject m_CKey
'
'    g_LicenseServer = sLicenseServer
'    ReStartCrypKey
'    bAuthorizationChanged = True
'
'    Unload Me
'
'   End If
'
'   Exit Sub
'Else
'
'   sAuthorizationKey = txtAuthorizationKey.Text
'
'   sLicenseServer = App.Path
'   'EndCrypKey
'   If Not (m_CKey Is Nothing) Then
'      m_CKey.EndCrypKey
'   End If
'   ReleaseObject m_CKey
'
'   'Set m_CKey = New CRYPKEYCOMLib.CrypKeySDK
''   If Not bUsingCrypKey6 Then
''      Set m_CKey = CreateObject("CrypKey.SDK")
''   Else
''      Set m_CKey = CreateObject("CrypKey.SDK6")
''   End If
'   Set m_CKey = New CRYPKEYCOMLib.CrypKeySDK
'
'   If (m_CKey Is Nothing) Then
'      MsgBox "Authorization not installed properly." & vbCrLf & vbCrLf & "Please contact Petroleum Data Systems International Pty Ltd.", vbCritical + vbOKOnly, "Unexpected Error"
'      Exit Sub
'   End If
'
'   nPathLen = Len(sLicenseServer + "\RWEB.EXE" + Chr$(0))
'   If nPathLen < 255 Then
'      szLicServerFixed = sLicenseServer + "\RWEB.EXE" + Chr$(0)
'   End If
'
'   'rInit = m_CKey.InitCrypKey(sLicenseServer & "\RWEB.EXE", "FA8D 57C4 024B F67B E819 155B DB7B 2855 D666 2855 A2C5", "D4AA 92B4 37F9 95C3 A1", 0, 300)
''   If Not bUsingCrypKey6 Then
''      If nPathLen < 255 Then
''         rInit = m_CKey.InitCrypKey(szLicServerFixed, sMasterKey, sUserKey, 0, 300)
''      Else
''         rInit = m_CKey.InitCrypKey(sLicenseServer & "\RWEB.EXE", sMasterKey, sUserKey, 0, 300)
''      End If
''   Else
'      If nPathLen < 255 Then
'         rInit = m_CKey.InitCrypKey(szLicServerFixed, sMasterKey6, sUserKey6, 0, 300)
'      Else
'         rInit = m_CKey.InitCrypKey(sLicenseServer & "\RWEB.EXE", sMasterKey6, sUserKey6, 0, 300)
'      End If
''   End If
'
'   If rInit = CKInitOk Then
'
'      nKeyResult = m_CKey.SaveSiteKey(sAuthorizationKey)
'      If nKeyResult <> CKKeyOk Then
'         sMsg = m_CKey.ExplainErr(CKSaveSiteKeyError, nKeyResult) 'CKSaveSiteKeyError=3
'         MsgBox "An error has occured in the licensing protection software. Please note the following error:" & vbCrLf & vbCrLf & "Error Code: " & nKeyResult & vbCrLf & sMsg, vbInformation
'         txtAuthorizationKey.SetFocus
'         Exit Sub
'      End If
'
'      OpenSettingsRS sLocalPath
'      UpdateSettingInRS App.Title, "Settings", "LicenseServer", sLicenseServer
'      SaveSettingsRS
'      CloseSettingsRS
'
'      bAuthorizationChanged = True
'
'      Unload Me
'   Else
'      sMsg = m_CKey.ExplainErr(CKInitializeError, rInit)  'CKInitializeError=8
'      MsgBox "An error has occured in the licensing protection software. Please note the following error:" & vbCrLf & vbCrLf & "Error Code: " & rInit & vbCrLf & sMsg, vbInformation
'   End If
'End If

End Sub


Private Sub cmdAuthorize_GotFocus()
    txtAuthorizationKey.SelStart = 0
    txtAuthorizationKey.SelLength = Len(txtAuthorizationKey.Text)

End Sub


Private Sub cmdClose_Click()
   'ReStartCrypKey
   bAuthorizationCancelled = True
   Unload Me
End Sub


Private Sub cmdCopySiteCode_Click()
   Clipboard.Clear
   Clipboard.SetText txtSiteCode.Text
   txtAuthorizationKey.SetFocus
End Sub


Private Sub Command1_Click()

   'With CommonDialog1
   '   .Flags = .Flags Or cdlOFNPathMustExist Or cdlOFNNoChangeDir Or cdlOFNExplorer
   '   CommonDialog1.ShowOpen
   '   CommonDialog1.p
   'End With

   txtLicenseServer.Text = BrowseForFolder(Me.hwnd, "Select path to Floating License Server:", NewDialogStyle + NoNewFolderButton + ReturnOnlyFileSystemFolders)

    'MsgBox "Please put folder-selection function here. [RWebLicensing.frmCrypkeyAuthorize.Command1_Click]", vbExclamation
End Sub

Private Sub SetFormAppearance()
    optLicenseType(0).Visible = Not blnIsServerLicenseManager
    optLicenseType(1).Visible = Not blnIsServerLicenseManager
    fraLicenseServer.Visible = Not blnIsServerLicenseManager
    Command1.Visible = Not blnIsServerLicenseManager
    txtLicenseServer.Visible = Not blnIsServerLicenseManager
        
    If blnIsServerLicenseManager Then
        cmdAuthorize.Top = 4260
        cmdClose.Top = 4260
        Me.Height = 5300
    End If
End Sub




Private Sub Form_Activate()
    bAuthorizationCancelled = False
    bAuthorizationChanged = False
End Sub

Private Sub Form_Load()

    
    FontFormControls Me


    bAuthorizationChanged = False
    Screen.MousePointer = vbHourglass
    

    txtSiteCode.Text = objManager.GetSiteCode
    txtAuthorizationKey.Text = ""
    txtLicenseServer.Text = strLicenseFolder    'g_LicenseServer

    
    optLicenseType(0).value = True
    Call optLicenseType_Click(0)

    SetFormAppearance
    

   Screen.MousePointer = vbDefault

End Sub



Private Sub Form_Unload(Cancel As Integer)
'
End Sub


Private Sub optLicenseType_Click(Index As Integer)

   If optLicenseType(0).value = True Then
      fraSiteCode.Enabled = True
      txtSiteCode.Enabled = True
      cmdCopySiteCode.Enabled = True

      fraAuthorization.Enabled = True
      txtAuthorizationKey.Enabled = True

      fraLicenseServer.Enabled = False
      txtLicenseServer.Enabled = False
      Command1.Enabled = False
   Else
      fraLicenseServer.Enabled = True
      txtLicenseServer.Enabled = True
      Command1.Enabled = True

      fraSiteCode.Enabled = False
      txtSiteCode.Enabled = False
      cmdCopySiteCode.Enabled = False

      fraAuthorization.Enabled = False
      txtAuthorizationKey.Enabled = False
   End If

End Sub

Private Sub txtAuthorizationKey_Change()
   If Len(txtAuthorizationKey.Text) <> 0 Then
      cmdAuthorize.Enabled = True
   Else
      cmdAuthorize.Enabled = False
   End If
End Sub

Private Sub txtAuthorizationKey_KeyPress(KeyAscii As Integer)
   If KeyAscii >= 97 And KeyAscii <= 112 Then
      KeyAscii = Asc(UCase$(Chr$(KeyAscii)))
   End If
End Sub

Private Sub txtLicenseServer_Change()
   If Len(txtLicenseServer.Text) <> 0 Then
      cmdAuthorize.Enabled = True
   Else
      cmdAuthorize.Enabled = False
   End If
End Sub



