VERSION 5.00
Begin VB.Form frmDlgSQL 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "SQL Statement"
   ClientHeight    =   3750
   ClientLeft      =   4005
   ClientTop       =   4575
   ClientWidth     =   7980
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmDlgSQL.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3750
   ScaleWidth      =   7980
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      Default         =   -1  'True
      Height          =   345
      Left            =   3390
      TabIndex        =   1
      Top             =   3270
      Width           =   1185
   End
   Begin VB.TextBox txtSQL 
      BackColor       =   &H8000000F&
      Height          =   3105
      Left            =   60
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   0
      Top             =   60
      Width           =   7845
   End
End
Attribute VB_Name = "frmDlgSQL"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdOK_Click()
    Unload Me
End Sub
