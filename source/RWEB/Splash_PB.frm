VERSION 5.00
Begin VB.Form frmSplash 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   4860
   ClientLeft      =   1275
   ClientTop       =   1650
   ClientWidth     =   7665
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   FillColor       =   &H00FF0000&
   FillStyle       =   3  'Vertical Line
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   Picture         =   "Splash.frx":0000
   ScaleHeight     =   85.725
   ScaleMode       =   6  'Millimeter
   ScaleWidth      =   135.202
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton btnSplashOK 
      Caption         =   "OK"
      Height          =   375
      Left            =   6690
      Picture         =   "Splash.frx":10084C
      TabIndex        =   0
      Top             =   4440
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.Label lblVersion 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "Label5"
      Height          =   255
      Left            =   2850
      TabIndex        =   1
      Top             =   5790
      Width           =   3975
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

'Private Sub btnSplashOK_Click()
'    Hide
'End Sub
Private Sub Form_Load()
On Error Resume Next
    'SetAppHelp Me.hWnd
    'imgLogo.Picture = LoadPicture(sCurrPath & "pba.bmp")
    'imgSplash.Picture = LoadPicture(sCurrPath & "bloke.bmp")
    Left = (Screen.Width - Width) / 2
    Top = (Screen.Height - Height) / 2
    bFirstTime = True
    lblVersion.Caption = "Version - " & App.Major & "." & App.Minor & "." & App.Revision
End Sub
Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
On Error Resume Next
    ' Block the user's cancel
    If (UnloadMode = vbFormControlMenu) Then
        Cancel = StandardCancelHandler
    End If
End Sub

Private Sub Label4_Click()
    On Error Resume Next
    Dim I As Integer
    Dim s As String
    s = ""
    's = s & "Programming by Blue Line Consulting" & Chr$(13)
    's = s & "  ph. 0417 348 399" & Chr$(13)
    'i = MsgBox(s, vbOKOnly + vbInformation, "Supplementary Credits")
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
End Sub
