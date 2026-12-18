VERSION 5.00
Begin VB.Form frmLicenseMan 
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
   Picture         =   "frmLicenseMan.frx":0000
   ScaleHeight     =   5640
   ScaleWidth      =   9195
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Visible         =   0   'False
   Begin VB.CommandButton cmdExit 
      Appearance      =   0  'Flat
      BackColor       =   &H00E0E0E0&
      Caption         =   "Exit"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   7920
      Style           =   1  'Graphical
      TabIndex        =   19
      Top             =   5160
      Width           =   1125
   End
   Begin VB.CommandButton cmdAlterLicense 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Alter License"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   6600
      Style           =   1  'Graphical
      TabIndex        =   18
      Top             =   5160
      Width           =   1245
   End
   Begin VB.CommandButton cmdRefresh 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Refresh"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   5280
      Style           =   1  'Graphical
      TabIndex        =   17
      Top             =   5160
      Width           =   1245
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
      MouseIcon       =   "frmLicenseMan.frx":12AAB
      TabIndex        =   16
      Top             =   2940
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
      MouseIcon       =   "frmLicenseMan.frx":13465
      TabIndex        =   15
      Top             =   3330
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
      TabIndex        =   14
      Top             =   4200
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
      TabIndex        =   13
      Top             =   2700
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
      TabIndex        =   12
      Top             =   2370
      Width           =   5865
   End
   Begin VB.Label lblAdditionalComments 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "Survey module developed with the assistance of the University of New South Wales"
      ForeColor       =   &H80000008&
      Height          =   615
      Left            =   510
      TabIndex        =   11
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
      TabIndex        =   10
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
      TabIndex        =   9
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
      TabIndex        =   8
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
      TabIndex        =   7
      Top             =   4440
      Width           =   3255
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
      TabIndex        =   6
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
      TabIndex        =   5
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
      TabIndex        =   4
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
      TabIndex        =   3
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
      TabIndex        =   2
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
      TabIndex        =   1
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
      TabIndex        =   0
      Top             =   30
      Visible         =   0   'False
      Width           =   2715
   End
End
Attribute VB_Name = "frmLicenseMan"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim bInDrag As Boolean
Dim startX As Double
Dim startY As Double

Private Sub cmdAlterLicense_Click()
'Dim frmAuth As frmCrypKeyAuthorize
Dim bAuthChange As Boolean

Dim lAuth As Long
Dim lRet As VbMsgBoxResult

   Screen.MousePointer = vbHourglass

    If Not InitializeCrypKey Then
       Goodbye
       End
    End If

    lAuth = objLicenseManager.Authorize
    
    If lAuth = 0 Then
        bAuthChange = objLicenseManager.AuthorizationChanged
    End If

    EndCrypKey
    
    If bAuthChange Then
        cmdRefresh_Click
    End If

    Screen.MousePointer = vbDefault

    Exit Sub


''   Set frmAuth = New frmCrypKeyAuthorize
''
''   frmAuth.Show vbModal
''   bAuthChange = frmAuth.bAuthorizationChanged
''
''   ReleaseObject frmAuth
''
'   DoEvents
'
'   Screen.MousePointer = vbHourglass
'
'   If bAuthChange Then
'      'MsgBox "This application will now close.  Please restart and log in."
'      EndCrypKey
'      'End
'
'      If Not InitializeCrypKey Then
'         Goodbye
'         End
'      End If
'
'      If Not RWebAuthorized Then
'         'Dim frmAuth As frmCrypKeyAuthorize
'         Set frmAuth = New frmCrypKeyAuthorize
'
'         frmAuth.Show vbModal
'
'         ReleaseObject frmAuth
'
'         If Not InitializeCrypKey Then
'            Goodbye
'            End
'         End If
'
'         'If Not RWebAuthorized Then
'         If objLicenseManager.GetAuthorization <> 0 Then   'Use 0 as decrement
'            Goodbye
'            End
'         Else
'            RWebAuthorized
'         End If
'
'      End If
'
'
'        Set objLicense = objLicenseManager.GetLicense()
'        If objLicense.LevelType = levFull Then
'            bAuthorizedFull = True
'        ElseIf objLicense.LevelType = levExpress Then
'            bAuthorizedExpress = True
'        Else
'            bAuthorizedDemo = True
'            MsgBox "This copy of R-WEB is licensed for Evaluation usage only.", vbInformation
'        End If
'
''      If objLicenseManager.GetLevel(20) = 1 Then
''         bAuthorizedFull = True
''      ElseIf objLicenseManager.GetLevel(20) = 2 Then
''         bAuthorizedExpress = True
''      Else
''         bAuthorizedDemo = True
''         MsgBox "This copy of R-WEB is licensed for Evaluation usage only.", vbInformation
''      End If
'
'      ShowLicenseDetails
'   End If
'
'   EndCrypKey
'
'   Screen.MousePointer = vbDefault

End Sub

Private Sub cmdExit_Click()
    Unload Me
End Sub

Private Sub cmdRefresh_Click()
'Dim frmAuth As frmCrypKeyAuthorize

   Screen.MousePointer = vbHourglass

   If Not InitializeCrypKey Then
      Goodbye
   End If


   If Not RWebAuthorized Then

'      Set frmAuth = New frmCrypKeyAuthorize
'
'      frmAuth.Show vbModal
'      ReleaseObject frmAuth
    
        If objLicenseManager Is Nothing Then
           Goodbye
        End If
        
        If objLicenseManager.GetAuthorization <> 0 Then   'Use 0 as decrement
           Goodbye
        Else
           RWebAuthorized
        End If

    End If

    Set objLicense = objLicenseManager.GetLicense()
    If objLicense.LevelType = levFull Then
        bAuthorizedFull = True
    ElseIf objLicense.LevelType = levExpress Then
        bAuthorizedExpress = True
    Else
        bAuthorizedDemo = True
        MsgBox "This copy of R-WEB is licensed for Evaluation usage only.", vbInformation
    End If

    EndCrypKey
    
   ShowLicenseDetails

   

   Screen.MousePointer = vbDefault
End Sub


Private Sub Form_Load()
   Screen.MousePointer = vbArrowHourglass
   DoEvents

   ShowLicenseDetails

   Screen.MousePointer = vbDefault
End Sub


Private Sub Form_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
   If Button = vbLeftButton Then
      If Not bInDrag Then
         bInDrag = True
         startX = X
         startY = Y
      End If
   End If
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
   If Button = vbLeftButton Then
      If bInDrag Then
         Me.Move Me.Left + (X - startX), Me.Top + (Y - startY)
      End If
   End If
End Sub

Private Sub Form_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
   If Button = vbLeftButton Then
      bInDrag = False
   End If
End Sub

Private Sub Form_Resize()
   'cmdRefresh.Top = Me.ScaleHeight - cmdRefresh.Height - (Screen.TwipsPerPixelY * 6)
   'cmdRefresh.Left = (Me.ScaleWidth - cmdRefresh.Width - cmdAlterLicense.Width - (Screen.TwipsPerPixelX * 8)) / 2

   'cmdAlterLicense.Top = cmdRefresh.Top
   'cmdAlterLicense.Left = cmdRefresh.Left + cmdRefresh.Width + (Screen.TwipsPerPixelX * 8)

End Sub


Private Sub Form_Unload(Cancel As Integer)
   Goodbye
End Sub


Private Sub ShowLicenseDetails()
'Dim nRestrictInfo As Long
'Dim nAuthOpt As Long
Dim nStartDate As Long
'Dim nNumberAllowed As Long
'Dim nNumberUsed As Long
Dim sngStartDate As Single
Dim dFix As Double
Dim dSecPerDay As Double
Dim sDate As Date
Dim nRemain As Long
'Dim nFloatingCopies As Long
Dim sLicenseType As String
Dim sRestriction As String
Dim sRemain As String
'Dim nRes As CKRestrictionErrorEnum
Dim sMsg As String

    On Error Resume Next

    lblLicenseType.BorderStyle = 0
    lblRestriction.BorderStyle = 0
    lblRemain.BorderStyle = 0
    lblNetworkLicenses.BorderStyle = 0

    If objLicenseManager Is Nothing Then
        If Not InitializeCrypKey Then
            EndCrypKey
            End
        End If
    End If

    Set objLicense = objLicenseManager.GetLicense()

    sLicenseType = objLicense.GetLevelTypeString()

    'nAuthOpt = objLicense.LimitType
    nRemain = objLicense.LimitRemaining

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

    If objLicense.LimitType = limUnlimited Then
        lblRemain.Visible = False
    Else
        lblRemain.Caption = sRemain
    End If

    'Number of concurrent users available with this license

    If objLicense.MaxUsers = 0 Then
       lblNetworkLicenses.Caption = "Licensed for this machine only"
    ElseIf objLicense.MaxUsers = 1 Then
       lblNetworkLicenses.Caption = "Licensed for " & Format$(objLicense.MaxUsers) & " Concurrent Network User"
    Else
       lblNetworkLicenses.Caption = "Licensed for " & Format$(objLicense.MaxUsers) & " Concurrent Network Users"
    End If
    
    EndCrypKey
End Sub
