VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmImportSelectFile 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Import Wizard"
   ClientHeight    =   5610
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   8490
   Icon            =   "frmImportSelectFile.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5610
   ScaleWidth      =   8490
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.PictureBox picInfo 
      Align           =   1  'Align Top
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   885
      Left            =   0
      ScaleHeight     =   885
      ScaleWidth      =   8490
      TabIndex        =   5
      TabStop         =   0   'False
      Top             =   0
      Width           =   8490
      Begin VB.Label lblExportInfo 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Select the source data file for the import process."
         Height          =   195
         Left            =   690
         TabIndex        =   7
         Top             =   420
         Width           =   3450
      End
      Begin VB.Label lblExportStep 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Select Import File"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   360
         TabIndex        =   6
         Top             =   180
         Width           =   1500
      End
   End
   Begin VB.CommandButton cmdNext 
      Caption         =   "Next >"
      Height          =   345
      Left            =   3120
      TabIndex        =   4
      Top             =   5100
      Width           =   1125
   End
   Begin VB.CommandButton cmdBack 
      Caption         =   "< Back"
      Height          =   345
      Left            =   2010
      TabIndex        =   3
      Top             =   5100
      Width           =   1125
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   345
      Left            =   4410
      TabIndex        =   2
      Top             =   5100
      Width           =   1125
   End
   Begin VB.CommandButton cmdSelectFile 
      Caption         =   "..."
      Height          =   315
      Left            =   7980
      TabIndex        =   1
      Top             =   2190
      Width           =   345
   End
   Begin VB.TextBox txtImportFile 
      Height          =   315
      Left            =   1110
      TabIndex        =   0
      Top             =   2190
      Width           =   6795
   End
   Begin MSComDlg.CommonDialog dlgFile 
      Left            =   3210
      Top             =   3060
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Label Label1 
      Caption         =   "Import File"
      Height          =   195
      Left            =   210
      TabIndex        =   8
      Top             =   2250
      Width           =   795
   End
End
Attribute VB_Name = "frmImportSelectFile"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public State As WizStateConstants
Public StdFuncs As PDSIImport.StdFunctions


Private Sub cmdBack_Click()
   State = wzBack
   Unload Me
End Sub


Private Sub cmdCancel_Click()
   State = wzCancel
   Unload Me
End Sub


Private Sub cmdNext_Click()
   State = wzNext
   StdFuncs.ImportFileName = txtImportFile.Text
   Unload Me
End Sub


Private Sub cmdSelectFile_Click()
   dlgFile.FileName = txtImportFile.Text
   dlgFile.Filter = "Import Files (*.txt,*.csv,*.las)|*.txt;*.csv;*.las|Text Files (*.txt,*.csv)|*.txt;*.csv|LAS Files (*.las)|*.las|All Files (*.*)|*.*"
'   dlgFile.DefaultExt = "txt"
   dlgFile.FilterIndex = 1 '3-LAS
   
'   dlgFile.Filter = "LAS Files (*.las)|*.las"
'   dlgFile.DefaultExt = "txt"
'   dlgFile.FilterIndex = 1
   
   dlgFile.DialogTitle = "Open Import Data File"
   dlgFile.ShowOpen
   txtImportFile.Text = dlgFile.FileName
   
   'cmdNext.Caption = "Finish"
   cmdNext.Enabled = (Len(Trim$(txtImportFile.Text)) > 0) 'True
End Sub


Private Sub Form_Load()
'Width=7440
'Height=5910

   Me.AutoRedraw = True
   
   Me.Line (Me.ScaleLeft, picInfo.Top + picInfo.Height)-(Me.ScaleWidth, picInfo.Top + picInfo.Height + Screen.TwipsPerPixelY), vb3DHighlight, BF
   Me.Line (Me.ScaleLeft, picInfo.Top + picInfo.Height)-(Me.ScaleWidth - Screen.TwipsPerPixelX, picInfo.Top + picInfo.Height), vb3DShadow
   
   cmdCancel.Top = Me.ScaleHeight - cmdCancel.Height - (Screen.TwipsPerPixelY * 10)
   cmdCancel.Left = Me.ScaleWidth - cmdCancel.Width - (Screen.TwipsPerPixelX * 10)
   
   cmdNext.Left = cmdCancel.Left - cmdNext.Width - (Screen.TwipsPerPixelX * 10)
   cmdNext.Top = cmdCancel.Top
   
   cmdBack.Left = cmdNext.Left - cmdBack.Width
   cmdBack.Top = cmdCancel.Top
  
   Me.Line (Me.ScaleLeft, cmdCancel.Top - (Screen.TwipsPerPixelY * 13))-(Me.ScaleWidth, cmdCancel.Top - (Screen.TwipsPerPixelY * 14)), vb3DHighlight, BF
   Me.Line (Me.ScaleLeft, cmdCancel.Top - (Screen.TwipsPerPixelY * 14))-(Me.ScaleWidth - (Screen.TwipsPerPixelX * 1), cmdCancel.Top - (Screen.TwipsPerPixelY * 14)), vb3DShadow
   
   State = wzCancel
   
   If Trim$(StdFuncs.ImportFileName) <> "" Then
      txtImportFile.Text = StdFuncs.ImportFileName
   End If

   cmdBack.Enabled = False
   cmdNext.Enabled = (Len(Trim$(txtImportFile.Text)) > 0) 'True
End Sub



