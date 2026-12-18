VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmSetupAccessConnection 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Connect to database"
   ClientHeight    =   1755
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
   Icon            =   "frmSetupAccessConnection.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1755
   ScaleWidth      =   6030
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   5010
      Top             =   1140
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.CommandButton cmdBrowse 
      Caption         =   "Browse"
      Height          =   375
      Left            =   5010
      TabIndex        =   2
      Top             =   180
      Width           =   855
   End
   Begin VB.TextBox txtDatabase 
      BackColor       =   &H80000018&
      Height          =   585
      IMEMode         =   3  'DISABLE
      Left            =   1140
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   180
      Width           =   3765
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "OK"
      Enabled         =   0   'False
      Height          =   375
      Left            =   1530
      TabIndex        =   3
      Top             =   1110
      Width           =   1395
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   3240
      TabIndex        =   4
      Top             =   1110
      Width           =   1395
   End
   Begin VB.Label Label4 
      Caption         =   "Database"
      Height          =   195
      Left            =   150
      TabIndex        =   0
      Top             =   210
      Width           =   840
   End
End
Attribute VB_Name = "frmSetupAccessConnection"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public DatabaseName As String
Public bOK As Boolean


Private Sub cmdBrowse_Click()
    'CommonDialog1.InitDir = txtDatabase.Text
    CommonDialog1.FileName = txtDatabase.Text
    
    CommonDialog1.Filter = "Microsoft Access Files (*.mdb)|*.mdb"
    CommonDialog1.DialogTitle = "Locate The Database that you want to create a link to."
    CommonDialog1.Flags = cdlOFNHideReadOnly Or cdlOFNPathMustExist Or cdlOFNLongNames
    
    'Display the Open dialog box.
    CommonDialog1.ShowOpen
    If Len(CommonDialog1.FileName) > 0 Then
        'txtDatabase.Text = CommonDialog1.FileTitle
        txtDatabase.Text = CommonDialog1.FileName
        cmdOK.Enabled = True
    Else
      cmdOK.Enabled = False
    End If

End Sub


Private Sub cmdCancel_Click()
   DatabaseName = ""
   bOK = False
   Unload Me
End Sub


Private Sub cmdOk_Click()
   DatabaseName = txtDatabase.Text
   
   bOK = True
   Unload Me

End Sub


Private Sub Form_Load()
   'DatabaseName = ""
   txtDatabase.Text = DatabaseName
   'txtDatabase.MultiLine = True
   bOK = False
End Sub
