VERSION 5.00
Begin VB.Form frmCuttingsImages 
   Caption         =   "Cuttings Image"
   ClientHeight    =   8535
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8565
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   NegotiateMenus  =   0   'False
   ScaleHeight     =   8535
   ScaleWidth      =   8565
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton BtnClose 
      Caption         =   "Close"
      Height          =   375
      Left            =   7320
      TabIndex        =   1
      Top             =   8040
      Width           =   1095
   End
   Begin VB.Frame Frame1 
      Caption         =   "Digital Image"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   7815
      Left            =   240
      TabIndex        =   0
      Top             =   120
      Width           =   8175
      Begin VB.Image Image1 
         Height          =   7200
         Left            =   240
         Picture         =   "Cuttings Images.frx":0000
         Stretch         =   -1  'True
         Top             =   240
         Width           =   7680
      End
   End
End
Attribute VB_Name = "frmCuttingsImages"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BtnClose_Click()
    Hide
End Sub

Private Sub Form_Load()
    Centre Me
End Sub

