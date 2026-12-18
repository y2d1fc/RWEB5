VERSION 5.00
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.1#0"; "COMCTL32.OCX"
Begin VB.Form frmProgress 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Progress"
   ClientHeight    =   1455
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4605
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1455
   ScaleWidth      =   4605
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1095
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   4335
      Begin ComctlLib.ProgressBar ProgressBar1 
         Height          =   255
         Left            =   240
         TabIndex        =   1
         Top             =   480
         Width           =   3855
         _ExtentX        =   6800
         _ExtentY        =   450
         _Version        =   327680
         Appearance      =   1
         MouseIcon       =   "Progress.frx":0000
      End
      Begin VB.Label Label3 
         Caption         =   "100"
         Height          =   255
         Left            =   3840
         TabIndex        =   4
         Top             =   720
         Width           =   375
      End
      Begin VB.Label Label2 
         Caption         =   "0"
         Height          =   255
         Left            =   240
         TabIndex        =   3
         Top             =   720
         Width           =   255
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         Height          =   255
         Left            =   1440
         TabIndex        =   2
         Top             =   240
         Width           =   1095
      End
   End
End
Attribute VB_Name = "frmProgress"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
