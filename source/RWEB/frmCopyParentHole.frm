VERSION 5.00
Begin VB.Form frmCopyParentHole 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Parent Hole Data Options"
   ClientHeight    =   3195
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   4725
   HelpContextID   =   11
   Icon            =   "frmCopyParentHole.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3195
   ScaleWidth      =   4725
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame fraParent 
      Caption         =   "Parent Hole data to copy into new sidetrack"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1485
      Left            =   180
      TabIndex        =   0
      Top             =   120
      Width           =   4275
      Begin VB.CheckBox chkPartners 
         Caption         =   "Partners"
         Height          =   255
         Left            =   510
         TabIndex        =   1
         Top             =   480
         Width           =   1095
      End
      Begin VB.CheckBox chkContractors 
         Caption         =   "Contractors"
         Height          =   255
         Left            =   510
         TabIndex        =   2
         Top             =   840
         Width           =   1215
      End
      Begin VB.CheckBox chkCasing 
         Caption         =   "Casing"
         Enabled         =   0   'False
         Height          =   255
         Left            =   3390
         TabIndex        =   8
         Top             =   480
         Visible         =   0   'False
         Width           =   975
      End
      Begin VB.CheckBox chkFormations 
         Caption         =   "Formations"
         Height          =   255
         Left            =   2550
         TabIndex        =   4
         Top             =   840
         Width           =   1215
      End
      Begin VB.CheckBox chkTargets 
         Caption         =   "Targets"
         Height          =   255
         Left            =   2550
         TabIndex        =   3
         Top             =   480
         Width           =   945
      End
   End
   Begin VB.CommandButton CancelButton 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   2610
      TabIndex        =   7
      Top             =   2760
      Width           =   1215
   End
   Begin VB.CommandButton OKButton 
      Caption         =   "OK"
      Height          =   375
      Left            =   960
      TabIndex        =   6
      Top             =   2760
      Width           =   1215
   End
   Begin VB.Label Label1 
      Caption         =   $"frmCopyParentHole.frx":000C
      Height          =   675
      Left            =   180
      TabIndex        =   5
      Top             =   1860
      Width           =   4275
   End
End
Attribute VB_Name = "frmCopyParentHole"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_HelpID = 11

Option Explicit
Public ReturnValue As Integer


Private Sub CancelButton_Click()
  ReturnValue = vbCancel
  Me.Hide
End Sub

Private Sub Form_Load()
   FontFormControls Me
End Sub

Private Sub OKButton_Click()
  ReturnValue = vbOK
  Me.Hide
End Sub
