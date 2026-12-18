VERSION 5.00
Begin VB.Form frmFolderDlg 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Select Folder"
   ClientHeight    =   5145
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
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5145
   ScaleWidth      =   6030
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.DirListBox Dir1 
      Height          =   3915
      Left            =   90
      TabIndex        =   3
      Top             =   600
      Width           =   5805
   End
   Begin VB.DriveListBox Drive1 
      Height          =   315
      Left            =   1110
      TabIndex        =   2
      Top             =   150
      Width           =   4785
   End
   Begin VB.CommandButton CancelButton 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   4680
      TabIndex        =   1
      Top             =   4650
      Width           =   1215
   End
   Begin VB.CommandButton OKButton 
      Caption         =   "OK"
      Height          =   375
      Left            =   3390
      TabIndex        =   0
      Top             =   4650
      Width           =   1215
   End
   Begin VB.Label Label1 
      Caption         =   "Drive:"
      Height          =   285
      Left            =   150
      TabIndex        =   4
      Top             =   180
      Width           =   795
   End
End
Attribute VB_Name = "frmFolderDlg"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Private mblnCancel As Boolean
Private mstrSelectedFolder As String
'

Public Property Get SelectedFolder() As String
   SelectedFolder = mstrSelectedFolder
End Property

Public Property Get Cancel() As Boolean
   Cancel = mblnCancel
End Property

Private Sub CancelButton_Click()
   mblnCancel = True
   Unload Me
End Sub

Private Sub Drive1_Change()

   On Error GoTo ErrorHandler
   
   Dir1.Path = Drive1.Drive
   
   Exit Sub
   
ErrorHandler:
   
   MsgBox Err.Description, vbCritical
   
End Sub

Private Sub OKButton_Click()

   mblnCancel = False
   mstrSelectedFolder = Dir1.Path
   Unload Me
   
End Sub
