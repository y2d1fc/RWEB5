VERSION 5.00
Begin VB.Form frmDlgFolder 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Select Folder"
   ClientHeight    =   4785
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4890
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmDlgFolder.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4785
   ScaleWidth      =   4890
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.DriveListBox drvDrive 
      Height          =   315
      Left            =   60
      TabIndex        =   3
      Top             =   60
      Width           =   4755
   End
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "&Cancel"
      Height          =   345
      Left            =   3630
      TabIndex        =   2
      Top             =   4320
      Width           =   1185
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      Default         =   -1  'True
      Height          =   345
      Left            =   2400
      TabIndex        =   1
      Top             =   4320
      Width           =   1185
   End
   Begin VB.DirListBox dirFolder 
      Height          =   3690
      Left            =   60
      TabIndex        =   0
      Top             =   480
      Width           =   4755
   End
End
Attribute VB_Name = "frmDlgFolder"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mvarIsCancel As Boolean
Private mvarSelectedFolder As String

Public Sub Init(ByVal Drive As String, ByVal Folder As String)
    
    drvDrive.Drive = Drive
    dirFolder.Path = Drive
    mvarIsCancel = True
    
End Sub

Public Property Get IsCancel() As Boolean
    IsCancel = mvarIsCancel
End Property

Public Property Get SelectedFolder() As String
    SelectedFolder = mvarSelectedFolder
End Property

Private Sub cmdCancel_Click()
    Unload Me
End Sub

Private Sub cmdOK_Click()
    
    mvarIsCancel = False
    mvarSelectedFolder = dirFolder.Path
    Unload Me
    
End Sub

Private Sub drvDrive_Change()
    dirFolder.Path = drvDrive.Drive
End Sub
