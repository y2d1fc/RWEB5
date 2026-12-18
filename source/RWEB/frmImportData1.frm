VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmImportData1 
   Appearance      =   0  'Flat
   BackColor       =   &H80000016&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Import data"
   ClientHeight    =   2160
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4710
   Icon            =   "frmImportData1.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2160
   ScaleWidth      =   4710
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      Caption         =   "Select Document Style"
      Height          =   1815
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   4455
      Begin VB.CommandButton cmdCancel 
         Caption         =   "Close"
         Height          =   375
         Left            =   2760
         TabIndex        =   4
         Top             =   1080
         Width           =   1335
      End
      Begin VB.CommandButton cmdImport 
         Caption         =   "Import..."
         Height          =   375
         Left            =   2760
         TabIndex        =   3
         Top             =   480
         Width           =   1335
      End
      Begin VB.OptionButton optSelectDocument 
         Caption         =   "Excel Document"
         Height          =   375
         Index           =   1
         Left            =   360
         TabIndex        =   2
         Top             =   840
         Width           =   1575
      End
      Begin VB.OptionButton optSelectDocument 
         Caption         =   "Word Document"
         Height          =   375
         Index           =   0
         Left            =   360
         TabIndex        =   1
         Top             =   480
         Width           =   1575
      End
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   0
      Top             =   5880
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      DefaultExt      =   "doc"
      DialogTitle     =   "Select Document"
      Filter          =   "*.doc; *.xls"
      InitDir         =   "C:\My Documents"
   End
End
Attribute VB_Name = "frmImportData1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public fname As String
Private Sub cmdCancel_Click()
Unload Me
End Sub

Private Sub cmdImport_Click()
'lets the user select the document style to open / import.
' Set CancelError is True
CommonDialog1.CancelError = True
On Error GoTo ErrHandler
' Set flags
CommonDialog1.Flags = cdlOFNHideReadOnly
' Set filters
If optSelectDocument(0).Value = True Then
      CommonDialog1.Filter = "All Files (*.*)|*.*|Text Files" & _
      "(*.txt)|*.txt|Word Files (*.doc)|*.doc"
Else
      CommonDialog1.Filter = "All Files (*.*)|*.*|Text Files" & _
      "(*.txt)|*.txt|Excel Files (*.xls)|*.xls"
End If
' Specify default filter
CommonDialog1.FilterIndex = 3
' Display the Open dialog box
CommonDialog1.ShowOpen
' Display name of selected file
'MsgBox CommonDialog1.FileName
fname = CommonDialog1.FileName
Screen.MousePointer = vbHourglass
ShowStatus ("Loading Document...")
Load frmImportData2
frmImportData2.Show vbModal
Screen.MousePointer = vbDefault
ShowStatus ("Ready")
Exit Sub
  
ErrHandler:
  'User pressed the Cancel button
  Exit Sub

End Sub
