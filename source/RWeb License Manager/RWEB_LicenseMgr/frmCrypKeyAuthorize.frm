VERSION 5.00
Begin VB.Form frmCrypKeyAuthorize 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "R-WEB Authorization"
   ClientHeight    =   4635
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   6360
   ControlBox      =   0   'False
   Icon            =   "frmCrypKeyAuthorize.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4635
   ScaleWidth      =   6360
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdClose 
      Cancel          =   -1  'True
      Caption         =   "Close"
      Height          =   465
      Left            =   3540
      TabIndex        =   6
      Top             =   3990
      Width           =   1935
   End
   Begin VB.CommandButton cmdAuthorize 
      Caption         =   "Process Authorization"
      Height          =   465
      Left            =   900
      TabIndex        =   5
      Top             =   3990
      Width           =   1935
   End
   Begin VB.OptionButton optLicenseType 
      Caption         =   "Use a floating license:"
      Enabled         =   0   'False
      Height          =   315
      Index           =   1
      Left            =   150
      TabIndex        =   17
      Top             =   4290
      Visible         =   0   'False
      Width           =   2025
   End
   Begin VB.OptionButton optLicenseType 
      Caption         =   "License this machine:"
      Enabled         =   0   'False
      Height          =   315
      Index           =   0
      Left            =   150
      TabIndex        =   16
      Top             =   1980
      Value           =   -1  'True
      Visible         =   0   'False
      Width           =   2025
   End
   Begin VB.Frame fraLicenseServer 
      Caption         =   "Enter the path to the Floating License server: "
      Enabled         =   0   'False
      Height          =   885
      Left            =   420
      TabIndex        =   13
      Top             =   4650
      Visible         =   0   'False
      Width           =   5835
      Begin VB.CommandButton Command1 
         Caption         =   "..."
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   5280
         TabIndex        =   15
         TabStop         =   0   'False
         ToolTipText     =   "Browse directories"
         Top             =   300
         UseMaskColor    =   -1  'True
         Visible         =   0   'False
         Width           =   345
      End
      Begin VB.TextBox txtLicenseServer 
         Enabled         =   0   'False
         Height          =   315
         Left            =   150
         TabIndex        =   14
         Top             =   300
         Visible         =   0   'False
         Width           =   5085
      End
   End
   Begin VB.PictureBox Picture1 
      BackColor       =   &H00C0FFFF&
      Height          =   1785
      Left            =   120
      ScaleHeight     =   1725
      ScaleWidth      =   6045
      TabIndex        =   7
      Top             =   120
      Width           =   6105
      Begin VB.Label Label6 
         BackStyle       =   0  'Transparent
         Caption         =   "Provide your company details, site code (below), and license requirements (Full or Evaluation)."
         Height          =   435
         Left            =   60
         TabIndex        =   12
         Top             =   1140
         Width           =   5670
      End
      Begin VB.Label Label5 
         BackStyle       =   0  'Transparent
         Caption         =   "support@r-web.com"
         Height          =   195
         Left            =   300
         TabIndex        =   11
         Top             =   810
         Width           =   1890
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "+61 8 9386 1744"
         Height          =   195
         Left            =   270
         TabIndex        =   10
         Top             =   600
         Width           =   1395
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   "R-WEB Limited"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   270
         TabIndex        =   9
         Top             =   360
         Width           =   3315
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "For R-WEB Authorization, contact us at:"
         Height          =   195
         Left            =   30
         TabIndex        =   8
         Top             =   30
         Width           =   3210
      End
   End
   Begin VB.Frame fraAuthorization 
      Caption         =   "Please enter your authorization: "
      Height          =   885
      Left            =   120
      TabIndex        =   3
      Top             =   2940
      Width           =   6135
      Begin VB.TextBox txtAuthorizationKey 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Left            =   150
         TabIndex        =   4
         Text            =   "D635 A0C9 D7C9 305E C6BD C6E3 43"
         Top             =   300
         Width           =   5835
      End
   End
   Begin VB.Frame fraSiteCode 
      Caption         =   "Your Site code is: "
      Height          =   855
      Left            =   120
      TabIndex        =   0
      Top             =   2040
      Width           =   6135
      Begin VB.CommandButton cmdCopySiteCode 
         Height          =   405
         Left            =   5580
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
            Name            =   "MS Sans Serif"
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
         Width           =   5385
      End
   End
End
Attribute VB_Name = "frmCrypKeyAuthorize"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Option Explicit
'
'Public bAuthorizationChanged As Boolean
'
''Private m_CKey As CrypKeySDK7
'
'
'Private Sub cmdAuthorize_Click()
'Dim nKeyResult As Boolean  'CKKeyErrorEnum
'Dim sMsg As String
'Dim sAuthorizationKey As String
'Dim sLicenseServer As String
''Dim rInit As CrypKeyCOM7Lib.CKInitErrorEnum
'Dim rAuth As Long   'CKAuthErrorEnum
'Dim szLicServerFixed As String * 255
'Dim szLicServerVar As String
'Dim nPathLen As Long
'
'
'    Screen.MousePointer = vbDefault
'
'    bInAuthorization = True
'
'    Screen.MousePointer = vbHourglass
'
'    sAuthorizationKey = txtAuthorizationKey.Text + Chr$(0)
'
'    sLicenseServer = App.Path
'
'    If objLicenseManager Is Nothing Then
'        If Not InitializeCrypKey Then
'            Unload Me
'        End If
'    End If
'
'
'    If Not objLicenseManager.Register(txtSiteCode.Text, sAuthorizationKey) Then
'
'        sMsg = objLicenseManager.GetLastErrorMessage()
'        MsgBox sMsg, vbInformation
'
'        txtAuthorizationKey.SetFocus
'        Screen.MousePointer = vbDefault
'
'        Exit Sub
'    End If
'
'    bAuthorizationChanged = True
'
'    Screen.MousePointer = vbDefault
'    Unload Me
'
'End Sub
'
'
'Private Sub cmdAuthorize_GotFocus()
'    txtAuthorizationKey.SelStart = 0
'    txtAuthorizationKey.SelLength = Len(txtAuthorizationKey.Text)
'End Sub
'
'
'Private Sub cmdClose_Click()
'   Unload Me
'End Sub
'
'Private Sub cmdCopySiteCode_Click()
'   Clipboard.Clear
'   Clipboard.SetText txtSiteCode.Text
'   txtAuthorizationKey.SetFocus
'End Sub
'
'
'Private Sub Form_Load()
'Dim sSiteCode As String
'Dim nCodeResult As Long     'CKCodeErrorEnum
'Dim sMsg As String
'Dim rInit As Long   'CrypKeyCOM7Lib.CKInitErrorEnum
'Dim szLicServerFixed As String * 255
'Dim szLicServerVar As String
'Dim nPathLen As Long
'
'    bInAuthorization = True
'
'    If objLicenseManager Is Nothing Then
'        If Not InitializeCrypKey Then
'            Unload Me
'        End If
'    End If
'
'    bAuthorizationChanged = False
'
'    txtSiteCode.Text = ""
'    txtAuthorizationKey.Text = ""
'    txtLicenseServer.Text = g_LicenseServer
'
'    optLicenseType(0).Value = True
'    Call optLicenseType_Click(0)
'
'    cmdAuthorize.Enabled = False
'
'    sSiteCode = objLicenseManager.GetSiteCode()
'
'    If Trim(sSiteCode) = "" Then
'        sMsg = objLicenseManager.GetLastErrorMessage()
'        MsgBox sMsg, vbInformation
'    Else
'        txtSiteCode.Text = sSiteCode
'    End If
'
'
'    bInAuthorization = False
'
'    Screen.MousePointer = vbDefault
'End Sub
'
'Private Sub Form_Resize()
'   'cmdRefresh.Top = Me.ScaleHeight - cmdRefresh.Height - (Screen.TwipsPerPixelY * 6)
'   cmdAuthorize.Left = (Me.ScaleWidth - cmdAuthorize.Width - cmdClose.Width - (Screen.TwipsPerPixelX * 8)) / 2
'
'   cmdClose.Top = cmdAuthorize.Top
'   cmdClose.Left = cmdAuthorize.Left + cmdAuthorize.Width + (Screen.TwipsPerPixelX * 8)
'End Sub
'
'
'Private Sub Form_Unload(Cancel As Integer)
'
'   EndCrypKey
'   bInAuthorization = False
'
'End Sub
'
'
'Private Sub optLicenseType_Click(Index As Integer)
'
'   If optLicenseType(0).Value = True Then
'      fraSiteCode.Enabled = True
'      txtSiteCode.Enabled = True
'      cmdCopySiteCode.Enabled = True
'
'      fraAuthorization.Enabled = True
'      txtAuthorizationKey.Enabled = True
'
'      fraLicenseServer.Enabled = False
'      txtLicenseServer.Enabled = False
'      Command1.Enabled = False
'   Else
'      fraLicenseServer.Enabled = True
'      txtLicenseServer.Enabled = True
'      Command1.Enabled = True
'
'      fraSiteCode.Enabled = False
'      txtSiteCode.Enabled = False
'      cmdCopySiteCode.Enabled = False
'
'      fraAuthorization.Enabled = False
'      txtAuthorizationKey.Enabled = False
'   End If
'
'End Sub
'
'Private Sub txtAuthorizationKey_Change()
'    If Len(txtAuthorizationKey.Text) <> 0 Then
'        cmdAuthorize.Enabled = True
'    Else
'        cmdAuthorize.Enabled = False
'    End If
'End Sub
'
'Private Sub txtAuthorizationKey_KeyPress(KeyAscii As Integer)
'   If KeyAscii >= 97 And KeyAscii <= 122 Then
'      KeyAscii = Asc(UCase(Chr$(KeyAscii)))
'   End If
'End Sub
'
'Private Sub txtLicenseServer_Change()
'    If Len(txtLicenseServer.Text) <> 0 Then
'        cmdAuthorize.Enabled = True
'    Else
'        cmdAuthorize.Enabled = False
'    End If
'End Sub
