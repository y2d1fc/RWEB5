VERSION 5.00
Begin VB.Form frmSplash 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   5640
   ClientLeft      =   1245
   ClientTop       =   1620
   ClientWidth     =   9195
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   FillColor       =   &H00FF0000&
   FillStyle       =   3  'Vertical Line
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   Picture         =   "Splash.frx":0000
   ScaleHeight     =   5640
   ScaleWidth      =   9195
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Visible         =   0   'False
   Begin VB.CommandButton btnSplashOK 
      Caption         =   "OK"
      Height          =   375
      Left            =   7860
      Picture         =   "Splash.frx":12AAB
      TabIndex        =   0
      Top             =   5160
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.Label lblCustomLicense 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Apache License"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00626262&
      Height          =   615
      Left            =   1350
      TabIndex        =   20
      Top             =   4065
      Visible         =   0   'False
      Width           =   5865
   End
   Begin VB.Label lblSupport 
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "Support: support@r-web.com"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00626262&
      Height          =   255
      Left            =   1350
      MouseIcon       =   "Splash.frx":163651
      TabIndex        =   19
      Top             =   3180
      Width           =   2355
   End
   Begin VB.Label lblWebsite 
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "Website: www.r-web.com"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00BFBF00&
      Height          =   255
      Left            =   1350
      MouseIcon       =   "Splash.frx":16400B
      TabIndex        =   18
      Top             =   3570
      Width           =   2655
   End
   Begin VB.Label lblLicenseDetail 
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "Your license details are below:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00626262&
      Height          =   255
      Left            =   1350
      TabIndex        =   17
      Top             =   4110
      Width           =   2355
   End
   Begin VB.Label Label5 
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "For further information please contact"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00626262&
      Height          =   255
      Left            =   1350
      TabIndex        =   16
      Top             =   2940
      Width           =   2955
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "R-WEB software and Trademarks are Copyright of R-WEB Limited © "
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00626262&
      Height          =   255
      Left            =   1350
      TabIndex        =   15
      Top             =   2610
      Width           =   5865
   End
   Begin VB.Label lblStatus 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Status"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00626262&
      Height          =   825
      Left            =   5730
      TabIndex        =   14
      Top             =   4710
      Width           =   3255
   End
   Begin VB.Label lblAdditionalComments 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "Survey module developed with the assistance of the University of New South Wales"
      ForeColor       =   &H80000008&
      Height          =   615
      Left            =   510
      TabIndex        =   13
      Top             =   210
      Visible         =   0   'False
      Width           =   3255
   End
   Begin VB.Label lblNetworkLicenses 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   "1 License"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00626262&
      Height          =   285
      Left            =   1350
      TabIndex        =   12
      Top             =   5250
      Width           =   3255
   End
   Begin VB.Label lblRestriction 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Restricted Days"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00626262&
      Height          =   285
      Left            =   1350
      TabIndex        =   11
      Top             =   4710
      Width           =   3255
   End
   Begin VB.Label lblRemain 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   "100 Days Remaining"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00626262&
      Height          =   285
      Left            =   1350
      TabIndex        =   10
      Top             =   4980
      Width           =   3255
   End
   Begin VB.Label lblLicenseType 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Full License"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00626262&
      Height          =   285
      Left            =   1350
      TabIndex        =   9
      Top             =   4440
      Width           =   3255
   End
   Begin VB.Label lblVersion 
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "Version"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00626262&
      Height          =   255
      Left            =   1350
      TabIndex        =   8
      Top             =   2190
      Width           =   2205
   End
   Begin VB.Label lblSplash2 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Copyright © 2002-2006 Petroleum Data Systems International Pty Ltd"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   630
      Left            =   3540
      TabIndex        =   7
      Top             =   30
      Visible         =   0   'False
      Width           =   2250
   End
   Begin VB.Label Label11 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Support: support@r-web.com"
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   3450
      TabIndex        =   6
      Top             =   780
      Visible         =   0   'False
      Width           =   2355
   End
   Begin VB.Label Label7 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Mobile phone: 0428 127 726"
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   5730
      TabIndex        =   5
      Top             =   1230
      Visible         =   0   'False
      Width           =   3255
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Fax: +61 8 9386 1633"
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   5730
      TabIndex        =   4
      Top             =   1020
      Visible         =   0   'False
      Width           =   3255
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Phone: +61 8 9386 1744"
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   5730
      TabIndex        =   3
      Top             =   810
      Visible         =   0   'False
      Width           =   3255
   End
   Begin VB.Label Label9 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Suite 22, 18 Stirling Hwy, NEDLANDS WA"
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   5730
      TabIndex        =   2
      Top             =   540
      Visible         =   0   'False
      Width           =   3255
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Petroleum Data Systems International Pty Ltd"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   6000
      TabIndex        =   1
      Top             =   30
      Visible         =   0   'False
      Width           =   2715
   End
End
Attribute VB_Name = "frmSplash"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private bFirstTime As Boolean

Const SERIALNUMBER = 9707001


Private Sub btnSplashOK_Click()
    Unload Me
End Sub


Public Sub StartupStatus(ByVal sStatus As String)
   sStatus = Trim$(sStatus)
   If Right$(sStatus, 3) <> "..." Then
      sStatus = sStatus & "..."
   End If
   lblStatus.Caption = sStatus
   DoEvents
End Sub


Private Sub Form_Activate()
Dim iTansVal As Integer
Dim iTimerVal As Integer
Static bBeenHere As Boolean

   If bBeenHere = True Then
      Exit Sub
   End If
   
   bBeenHere = True
   
   FadeForm Me.hwnd, True
   Exit Sub
   
'   iTansVal = 100
'   'TranslucencyInit frmSplash.hWnd
'   'TranslucencyPercent frmSplash.hWnd, iTansVal
'
'   Do While iTansVal > 0
'      iTansVal = iTansVal - 1
'      TranslucencyPercent Me.hwnd, iTansVal
'
'      iTimerVal = 500
'      Do While iTimerVal > 0
'         iTimerVal = iTimerVal - 1
'         DoEvents
'      Loop
'   Loop
'   'TranslucencyTerminate Me.hWnd
End Sub

'Private Sub btnSplashOK_Click()
'    Hide
'End Sub


Public Sub ShowCrypKeyStatus()
Dim nRestrictInfo As Long
Dim nAuthOpt As Long
Dim nStartDate As Long
Dim nNumberAllowed As Long
Dim nNumberUsed As Long
Dim sngStartDate As Single
Dim dFix As Double
Dim dSecPerDay As Double
Dim sDate As Date
Dim nRemain As Long
Dim nFloatingCopies As Long
Dim sLicenseType As String
Dim sRestriction As String
Dim sRemain As String

    On Error Resume Next

   
   If bUseCrypKey Then
      lblLicenseDetail.Visible = True
      If bAuthorizedDemo Then
         sLicenseType = "Evaluation License"
      ElseIf bAuthorizedExpress Then
         sLicenseType = "Express License"
      Else
         sLicenseType = "Full License"
      End If
        
      'nRestrictInfo = CKey.GetRestrictionInfo(nAuthOpt, nStartDate, nNumberAllowed, nNumberUsed)
      nStartDate = objLicense.StartDate
        nNumberAllowed = objLicense.MaxLimit
        nNumberUsed = objLicense.LimitUsed
        'nAuthOpt = objLicense.LimitType
      nRemain = nNumberAllowed - nNumberUsed

        
      If objLicense.LimitType = limUnlimited Then
         sRestriction = "Unrestricted "
      ElseIf objLicense.LimitType = limDays Then
         sRestriction = "Limited Days"
         sRemain = Format(nRemain) & " Day(s) remaining"
      Else
         sRestriction = "Limited Runs"
         sRemain = Format(nRemain) & " Run(s) remaining"
      End If
      
      dSecPerDay = CDbl(86400)
      dFix = CDbl(4263431269#)
      sngStartDate = (CDbl(nStartDate) + dFix) / dSecPerDay
      sDate = DateAdd("d", sngStartDate, "01-01-1900")
      
      lblLicenseType.Caption = sLicenseType
      lblRestriction.Caption = sRestriction
      
      'If nAuthOpt = 0 Then
      If objLicense.LimitType = limUnlimited Then   '//ARS 20110819
         lblRemain.Visible = False
      Else
         lblRemain.Caption = sRemain
         lblRemain.Visible = True
      End If
      
      'Number of concurrent users available with this license
      'nFloatingCopies = objLicense.MaxUsers ' CKey.GetNumMultiUsers()
      
      If objLicense.LicenseType = licStandalone Then
         lblNetworkLicenses.Caption = "Licensed for this machine only"
      ElseIf nFloatingCopies = 1 Then
         lblNetworkLicenses.Caption = "Licensed for " & Format$(objLicense.MaxUsers) & " Concurrent Network User"
      Else
         lblNetworkLicenses.Caption = "Licensed for " & Format$(objLicense.MaxUsers) & " Concurrent Network Users"
      End If
      
      lblLicenseType.Visible = True
      lblRestriction.Visible = True
      'lblRemain.Visible = True
      lblNetworkLicenses.Visible = True

   Else
      lblLicenseDetail.Visible = False
      lblLicenseType.Visible = False
      lblRestriction.Visible = False
      lblRemain.Visible = False
      lblNetworkLicenses.Visible = False
   End If
   DoEvents
End Sub

Private Sub Form_Load()

    
    'SetAppHelp Me.hWnd
    'imgLogo.Picture = LoadPicture(sCurrPath & "pba.bmp")
    'imgSplash.Picture = LoadPicture(sCurrPath & "bloke.bmp")
    'Left = (Screen.Width - Width) / 2
    'Top = (Screen.Height - Height) / 2
    bFirstTime = True
    lblVersion.Caption = "Version " & App.Major & "." & App.Minor & "." & App.Revision
    
   lblStatus.BorderStyle = 0
   lblStatus.Caption = ""
   lblLicenseType.BorderStyle = 0
   lblRestriction.BorderStyle = 0
   lblRemain.BorderStyle = 0
   lblNetworkLicenses.BorderStyle = 0

    ShowCrypKeyStatus
    
    '//ARS-20120210
    modCustom.Customization_CustomizeSplashScreen Me
    
    Me.Visible = False
End Sub


Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    On Error Resume Next
    
    ' Block the user's cancel
    If (UnloadMode = vbFormControlMenu) Then
        Cancel = StandardCancelHandler
    End If
End Sub


Private Sub timSplash_Timer()
'    On Error Resume Next
'    If bFirstTime Then
'        bFirstTime = False
'        timSplash.Interval = SPLASHDELAY - SPLASHPREDELAY
'        timSplash.Enabled = True
'        'PerformDatabaseCompaction
'    Else
'        timSplash.Interval = 0
'        timSplash.Enabled = False
'        Hide
'    End If
End Sub


Sub Form_Unload(Cancel As Integer)
    'QuitHelp
   'RemoveSplashScreen
   FadeForm Me.hwnd, False
End Sub

Private Sub lblSupport_Click()

   On Error GoTo ErrorHandler
   
   MailTo "support@r-web.com"
   
   Exit Sub
   
ErrorHandler:
   
End Sub

Private Sub lblWebsite_Click()
   On Error GoTo ErrorHandler
   
   OpenBrowser "http://www.r-web.com"
   
   Exit Sub
   
ErrorHandler:

End Sub
