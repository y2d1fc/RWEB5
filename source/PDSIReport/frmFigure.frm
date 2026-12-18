VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmFigure 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Figure Properties"
   ClientHeight    =   1830
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   5910
   Icon            =   "frmFigure.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1830
   ScaleWidth      =   5910
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdDocs 
      Caption         =   "Linked Docs..."
      Height          =   375
      Left            =   180
      TabIndex        =   7
      Top             =   1290
      Width           =   1215
   End
   Begin VB.TextBox txtCaption 
      Height          =   315
      Left            =   1380
      TabIndex        =   4
      Top             =   750
      Width           =   4395
   End
   Begin VB.CommandButton cmdBrowseFigure 
      Caption         =   "..."
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   5460
      TabIndex        =   2
      TabStop         =   0   'False
      Top             =   330
      Width           =   315
   End
   Begin VB.TextBox txtFigure 
      BackColor       =   &H8000000F&
      Height          =   315
      Left            =   1380
      Locked          =   -1  'True
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   330
      Width           =   4035
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   0
      Top             =   1140
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.CommandButton CancelButton 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   4560
      TabIndex        =   6
      Top             =   1290
      Width           =   1215
   End
   Begin VB.CommandButton OKButton 
      Caption         =   "OK"
      Height          =   375
      Left            =   3210
      TabIndex        =   5
      Top             =   1290
      Width           =   1215
   End
   Begin VB.Label Label2 
      Caption         =   "Caption"
      Height          =   315
      Left            =   210
      TabIndex        =   3
      Top             =   780
      Width           =   1065
   End
   Begin VB.Label Label1 
      Caption         =   "Figure"
      Height          =   315
      Left            =   210
      TabIndex        =   0
      Top             =   360
      Width           =   1065
   End
End
Attribute VB_Name = "frmFigure"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public bOK As Boolean
Public sFileLocation As String
Public sFileCaption As String

Public OperationMode As InsertModeFlags

Public Enum InsertModeFlags
   InsertFigure = 0
   InsertFile = 1
End Enum


Private Sub CancelButton_Click()
   bOK = False
   Unload Me
End Sub


Private Sub cmdBrowseFigure_Click()
Dim sNewPath As String

   With CommonDialog1
      '.FileName = txtFigure.Text
      
      If OperationMode = InsertFigure Then
         .Filter = "All Picture Files (*.wmf;*.bmp;*.jpg;*.jpeg;*.gif)|*.wmf; *.bmp; *.jpg; *.jpeg; *.gif"
         .Filter = .Filter & "|Windows Metafile (*.wmf)|*.wmf"
         .Filter = .Filter & "|Windows Bitmap (*.bmp)|*.bmp"
         .Filter = .Filter & "|JPEG File Interchange Format (*.jpg;*.jpeg)|*.jpg;*.jpeg"
         .Filter = .Filter & "|Graphics Interchange Format (*.gif)|*.gif"
         .FilterIndex = 1
      Else
         .Filter = "All Files (*.*)|*.*"
         .Filter = .Filter & "|Word Documents (*.doc)|*.doc"
         .Filter = .Filter & "|Web Pages (*.htm;*.html)|*.htm;*.html"
         .Filter = .Filter & "|Rich Text Format (*.rtf)|*.rtf"
         .Filter = .Filter & "|Text Files (*.txt)|*.txt"
         .FilterIndex = 2
      End If
      .ShowOpen
      
      
      txtFigure.Text = .FileName
   
      If Not GetUNCName(txtFigure.Text, sNewPath) Then
          'MsgBox "Either the Path entered is not a network drive or the linked document is not in a shared local path."
          'chkLock.Value = False
          'txtPath.SetFocus
          'txtPath.SelStart = 1
          'txtPath.SelLength = Len(txtPath.Text)
          'GoTo exit_sub
      Else
          txtFigure.Text = sNewPath
      End If
   
   End With
End Sub


Private Sub cmdDocs_Click()
Dim frmDocs As frmDocLinks
   
   On Error GoTo err_handler
   
   Screen.MousePointer = vbHourglass
   'ShowStatus ("Loading Linked Documents Form...")
   
   Set frmDocLinks = New frmDocLinks
   frmDocLinks.Well = g_WellID
   frmDocLinks.Hole = g_HoleID
   frmDocLinks.Show vbModal, Me
   
   If frmDocLinks.PassBack Then
      txtFigure.Text = frmDocLinks.DocPath
   End If
   
   Screen.MousePointer = vbDefault
   
   'ShowStatus ("Ready")
   
exit_sub:
   ReleaseObject frmDocLinks
   Exit Sub
   
err_handler:
'   ThisModule = Me.Name & ".mnuEdit_LinkedDocs_Click"
'   LogError Err.Number, Err.Description, ThisModule
   Resume exit_sub


End Sub


Private Sub Form_Load()
   
   txtCaption.Text = sFileCaption
   txtFigure.Text = sFileLocation
   If OperationMode = InsertFigure Then
      Me.Caption = "Insert Figure Properies"
      Label1.Caption = "Figure"
   Else
      Me.Caption = "Insert File Properies"
      Label1.Caption = "File"
      'txtCaption.Enabled = False
      'txtCaption.Visible = False
      'Label2.Enabled = False
      'Label2.Visible = False
   End If
   bOK = False
End Sub


Private Sub OKButton_Click()
Dim sNewPath As String

   sFileCaption = txtCaption.Text
   sFileLocation = txtFigure.Text
   
   If Not GetUNCName(sFileLocation, sNewPath) Then
       'MsgBox "Either the Path entered is not a network drive or the linked document is not in a shared local path."
       'chkLock.Value = False
       'txtPath.SetFocus
       'txtPath.SelStart = 1
       'txtPath.SelLength = Len(txtPath.Text)
       'GoTo exit_sub
   Else
       sFileLocation = sNewPath
   End If
   
   bOK = True
   Unload Me
End Sub
