VERSION 5.00
Begin VB.Form frmBkupRestoreHelp 
   BackColor       =   &H80000018&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Backup / Restore Help"
   ClientHeight    =   3195
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   6030
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3195
   ScaleWidth      =   6030
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton OKButton 
      Caption         =   "OK"
      Height          =   375
      Left            =   4680
      TabIndex        =   0
      Top             =   2760
      Width           =   1215
   End
   Begin VB.Label Label1 
      BackColor       =   &H80000018&
      Caption         =   "Label1"
      Height          =   2535
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   5775
   End
End
Attribute VB_Name = "frmBkupRestoreHelp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Private Sub Form_Load()
  Dim msg As String
  
  msg = "An automatic backup is created each time the program is started.  " _
    & "As part of this process, the current well.mdb database is compacted.  " _
    & "Backup files are named as Well.nnn, where nnn is a sequential number " _
    & "from 001 to 010.  When 10 files have been written, the oldest backups " _
    & "are then overwritten.  The backup files are listed in Last Modified " _
    & "order.  " & Chr(13) & Chr(13) _
    & "In the event that the Well.mdb data file is corrupted, you may optionally " _
    & "restore it from the selected automatic backups.  This is the default, first " _
    & "Option.  " & Chr(13) & Chr(13) _
    & "Alternatively, you may browse to another existing Well.mdb file to " _
    & "restore from, which is the middle option.  This file can be created by using " _
    & "the last option, where you can enter a new or existing file to backup to, " _
    & "via the file dialog box."
   
  Label1.Caption = msg
  
End Sub

Private Sub OKButton_Click()
  Unload Me
End Sub
