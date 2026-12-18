VERSION 5.00
Begin VB.Form frmSurveyDecimals 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Survey Decimal Places"
   ClientHeight    =   5190
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   6030
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   HelpContextID   =   2
   Icon            =   "frmSurveyDecimals.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5190
   ScaleWidth      =   6030
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtDecimals 
      Height          =   315
      Index           =   12
      Left            =   2280
      MaxLength       =   1
      TabIndex        =   26
      Top             =   4440
      Width           =   525
   End
   Begin VB.TextBox txtDecimals 
      Height          =   315
      Index           =   11
      Left            =   2280
      MaxLength       =   1
      TabIndex        =   24
      Top             =   4080
      Width           =   525
   End
   Begin VB.TextBox txtDecimals 
      Height          =   315
      Index           =   10
      Left            =   2280
      MaxLength       =   1
      TabIndex        =   22
      Top             =   3720
      Width           =   525
   End
   Begin VB.TextBox txtDecimals 
      Height          =   315
      Index           =   9
      Left            =   2280
      MaxLength       =   1
      TabIndex        =   20
      Top             =   3360
      Width           =   525
   End
   Begin VB.TextBox txtDecimals 
      Height          =   315
      Index           =   8
      Left            =   2280
      MaxLength       =   1
      TabIndex        =   18
      Top             =   3000
      Width           =   525
   End
   Begin VB.TextBox txtDecimals 
      Height          =   315
      Index           =   7
      Left            =   2280
      MaxLength       =   1
      TabIndex        =   16
      Top             =   2640
      Width           =   525
   End
   Begin VB.TextBox txtDecimals 
      Height          =   315
      Index           =   6
      Left            =   2280
      MaxLength       =   1
      TabIndex        =   14
      Top             =   2280
      Width           =   525
   End
   Begin VB.TextBox txtDecimals 
      Height          =   315
      Index           =   5
      Left            =   2280
      MaxLength       =   1
      TabIndex        =   12
      Top             =   1920
      Width           =   525
   End
   Begin VB.TextBox txtDecimals 
      Height          =   315
      Index           =   4
      Left            =   2280
      MaxLength       =   1
      TabIndex        =   10
      Top             =   1560
      Width           =   525
   End
   Begin VB.TextBox txtDecimals 
      Height          =   315
      Index           =   3
      Left            =   2280
      MaxLength       =   1
      TabIndex        =   8
      Top             =   1200
      Width           =   525
   End
   Begin VB.TextBox txtDecimals 
      Height          =   315
      Index           =   2
      Left            =   2280
      MaxLength       =   1
      TabIndex        =   6
      Top             =   840
      Width           =   525
   End
   Begin VB.TextBox txtDecimals 
      Height          =   315
      Index           =   1
      Left            =   2280
      MaxLength       =   1
      TabIndex        =   4
      Top             =   480
      Width           =   525
   End
   Begin VB.TextBox txtDecimals 
      Height          =   315
      Index           =   0
      Left            =   2280
      MaxLength       =   1
      TabIndex        =   2
      Top             =   120
      Width           =   525
   End
   Begin VB.CommandButton CancelButton 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   375
      Left            =   4680
      TabIndex        =   1
      Top             =   600
      Width           =   1215
   End
   Begin VB.CommandButton OKButton 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   4680
      TabIndex        =   0
      Top             =   120
      Width           =   1215
   End
   Begin VB.Label lblDecimals 
      Caption         =   "Vertical Section"
      Height          =   255
      Index           =   12
      Left            =   240
      TabIndex        =   27
      Top             =   4500
      Width           =   1965
   End
   Begin VB.Label lblDecimals 
      Caption         =   "Dog Log Severity"
      Height          =   255
      Index           =   11
      Left            =   240
      TabIndex        =   25
      Top             =   4140
      Width           =   1965
   End
   Begin VB.Label lblDecimals 
      Caption         =   "Easting"
      Height          =   255
      Index           =   10
      Left            =   240
      TabIndex        =   23
      Top             =   3780
      Width           =   1965
   End
   Begin VB.Label lblDecimals 
      Caption         =   "Northing"
      Height          =   255
      Index           =   9
      Left            =   240
      TabIndex        =   21
      Top             =   3420
      Width           =   1965
   End
   Begin VB.Label lblDecimals 
      Caption         =   "Walk Rate"
      Height          =   255
      Index           =   8
      Left            =   240
      TabIndex        =   19
      Top             =   3060
      Width           =   1965
   End
   Begin VB.Label lblDecimals 
      Caption         =   "Build Rate"
      Height          =   255
      Index           =   7
      Left            =   240
      TabIndex        =   17
      Top             =   2700
      Width           =   1965
   End
   Begin VB.Label lblDecimals 
      Caption         =   "East/West"
      Height          =   255
      Index           =   6
      Left            =   240
      TabIndex        =   15
      Top             =   2340
      Width           =   1965
   End
   Begin VB.Label lblDecimals 
      Caption         =   "North/South"
      Height          =   255
      Index           =   5
      Left            =   240
      TabIndex        =   13
      Top             =   1980
      Width           =   1965
   End
   Begin VB.Label lblDecimals 
      Caption         =   "True Vertical Depth (SS)"
      Height          =   255
      Index           =   4
      Left            =   240
      TabIndex        =   11
      Top             =   1620
      Width           =   1965
   End
   Begin VB.Label lblDecimals 
      Caption         =   "True Vertical Depth (RT)"
      Height          =   255
      Index           =   3
      Left            =   240
      TabIndex        =   9
      Top             =   1260
      Width           =   1965
   End
   Begin VB.Label lblDecimals 
      Caption         =   "Azimuth"
      Height          =   255
      Index           =   2
      Left            =   240
      TabIndex        =   7
      Top             =   900
      Width           =   1965
   End
   Begin VB.Label lblDecimals 
      Caption         =   "Inclination"
      Height          =   255
      Index           =   1
      Left            =   240
      TabIndex        =   5
      Top             =   540
      Width           =   1965
   End
   Begin VB.Label lblDecimals 
      Caption         =   "Measured Depth"
      Height          =   255
      Index           =   0
      Left            =   240
      TabIndex        =   3
      Top             =   180
      Width           =   1965
   End
End
Attribute VB_Name = "frmSurveyDecimals"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit


Public nDecMD As Integer
Public nDecInc As Integer
Public nDecAz As Integer
Public nDecTVD As Integer
Public nDecTVDSS As Integer
Public nDecNS As Integer
Public nDecEW As Integer
Public nDecBuild As Integer
Public nDecTurn As Integer
Public nDecNorth As Integer
Public nDecEast As Integer
Public nDecDL As Integer
Public nDecVS As Integer

Public bOK As Boolean

Private Sub CancelButton_Click()
   bOK = False
   Unload Me
End Sub

Private Sub Form_Load()
   bOK = False
End Sub


Public Sub InitForm()
   txtDecimals(0).Text = CStr(nDecMD)
   txtDecimals(1).Text = CStr(nDecInc)
   txtDecimals(2).Text = CStr(nDecAz)
   txtDecimals(3).Text = CStr(nDecTVD)
   txtDecimals(4).Text = CStr(nDecTVDSS)
   txtDecimals(5).Text = CStr(nDecNS)
   txtDecimals(6).Text = CStr(nDecEW)
   txtDecimals(7).Text = CStr(nDecBuild)
   txtDecimals(8).Text = CStr(nDecTurn)
   txtDecimals(9).Text = CStr(nDecNorth)
   txtDecimals(10).Text = CStr(nDecEast)
   txtDecimals(11).Text = CStr(nDecDL)
   txtDecimals(12).Text = CStr(nDecVS)
End Sub


Private Sub OKButton_Click()
   nDecMD = Val(txtDecimals(0).Text)
   nDecInc = Val(txtDecimals(1).Text)
   nDecAz = Val(txtDecimals(2).Text)
   nDecTVD = Val(txtDecimals(3).Text)
   nDecTVDSS = Val(txtDecimals(4).Text)
   nDecNS = Val(txtDecimals(5).Text)
   nDecEW = Val(txtDecimals(6).Text)
   nDecBuild = Val(txtDecimals(7).Text)
   nDecTurn = Val(txtDecimals(8).Text)
   nDecNorth = Val(txtDecimals(9).Text)
   nDecEast = Val(txtDecimals(10).Text)
   nDecDL = Val(txtDecimals(11).Text)
   nDecVS = Val(txtDecimals(12).Text)

   bOK = True
   Unload Me
End Sub


Private Sub txtDecimals_GotFocus(Index As Integer)
   txtDecimals(Index).SelStart = 0
   txtDecimals(Index).SelLength = Len(txtDecimals(Index).Text)
End Sub


Private Sub txtDecimals_KeyPress(Index As Integer, KeyAscii As Integer)
   If KeyAscii < vbKey0 Or KeyAscii > vbKey9 Then
      KeyAscii = 0
      Exit Sub
   End If
End Sub
