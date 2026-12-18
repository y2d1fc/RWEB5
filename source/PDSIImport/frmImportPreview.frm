VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmImportPreview 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Import Wizard"
   ClientHeight    =   5610
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   8490
   Icon            =   "frmImportPreview.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5610
   ScaleWidth      =   8490
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin MSFlexGridLib.MSFlexGrid flxPreview 
      Height          =   3015
      Left            =   210
      TabIndex        =   6
      Top             =   1110
      Width           =   7965
      _ExtentX        =   14049
      _ExtentY        =   5318
      _Version        =   393216
      FixedRows       =   0
      BackColor       =   -2147483633
      GridLines       =   0
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   345
      Left            =   3450
      TabIndex        =   5
      Top             =   4290
      Width           =   1125
   End
   Begin VB.CommandButton cmdBack 
      Caption         =   "< Back"
      Height          =   345
      Left            =   1050
      TabIndex        =   4
      Top             =   4290
      Width           =   1125
   End
   Begin VB.CommandButton cmdNext 
      Caption         =   "Next >"
      Height          =   345
      Left            =   2160
      TabIndex        =   3
      Top             =   4290
      Width           =   1125
   End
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
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   0
      Width           =   8490
      Begin VB.Label lblExportStep 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Preview The Import File"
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
         TabIndex        =   2
         Top             =   180
         Width           =   2025
      End
      Begin VB.Label lblExportInfo 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "View the import data file."
         Height          =   195
         Left            =   690
         TabIndex        =   1
         Top             =   420
         Width           =   1725
      End
   End
End
Attribute VB_Name = "frmImportPreview"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public State As WizStateConstants
Public StdFuncs As PDSIImport.StdFunctions

Private Sub cmdBack_Click()
StdFuncs.TraceMsg "--Preview <Back>"
   State = wzBack
   Unload Me
End Sub


Private Sub cmdCancel_Click()
StdFuncs.TraceMsg "--Preview <Cancel>"
   State = wzCancel
   Unload Me
End Sub


Private Sub cmdNext_Click()
StdFuncs.TraceMsg "--Preview <Next>"
   State = wzNext
   Unload Me
End Sub

Private Sub Form_Load()
StdFuncs.TraceMsg "--Preview form loading"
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

   flxPreview.Left = (Screen.TwipsPerPixelX * 8)
   flxPreview.Width = Me.ScaleWidth - ((Screen.TwipsPerPixelX * 8) * 2)
   flxPreview.Top = (picInfo.Top + picInfo.Height) + (Screen.TwipsPerPixelY * 8)
   flxPreview.Height = cmdCancel.Top - (Screen.TwipsPerPixelY * 13) - (Screen.TwipsPerPixelY * 8) - flxPreview.Top

   ShowPreview
StdFuncs.TraceMsg "--Preview form loaded"
End Sub


Private Sub ShowPreview()
Dim oFS As Scripting.FileSystemObject
Dim oTS As Scripting.TextStream
Dim lRow As Long
Dim sTxt As String
Dim lErr As Long, sErr As String

   On Error GoTo err_handler
StdFuncs.TraceMsg "--ShowPreview"
   
   flxPreview.Clear
   flxPreview.Cols = 2
   flxPreview.Rows = 0
   
   flxPreview.ColWidth(0) = (Screen.TwipsPerPixelX * 20)
   flxPreview.ColAlignment(0) = flexAlignLeftCenter
   flxPreview.ColWidth(1) = flxPreview.Width - flxPreview.ColWidth(0) - (Screen.TwipsPerPixelX * 16)
   flxPreview.ColAlignment(1) = flexAlignLeftCenter
   
   flxPreview.ScrollBars = flexScrollBarBoth
'   flxPreview.
   Set oFS = New Scripting.FileSystemObject
   Set oTS = oFS.OpenTextFile(StdFuncs.ImportFileName, ForReading)

   'flxPreview.Cols = 1
   
   lRow = 0
   Do While Not oTS.AtEndOfStream
      sTxt = oTS.ReadLine
      flxPreview.Rows = flxPreview.Rows + 1
      flxPreview.Col = 0
      flxPreview.Row = flxPreview.Rows - 1
      flxPreview.Text = lRow + 1
      
      flxPreview.Col = 1
      flxPreview.Text = sTxt
      
      lRow = lRow + 1
      
      If lRow >= 100 Then
         Exit Do
      End If
   Loop

   'Set height of all rows
   flxPreview.RowHeight(-1) = (Screen.TwipsPerPixelY * 15)

exit_sub:
StdFuncs.TraceMsg "--ShowPreview finished"
   ReleaseObject oTS
   ReleaseObject oFS
   Exit Sub
   
err_handler:
   lErr = Err.Number
   sErr = Err.Description

   LogError lErr, sErr, App.EXEName & "\" & Me.Name & ".ShowPreview()"
StdFuncs.TraceMsg "--ShowPreview error: " & lErr & ": " & sErr
   Resume exit_sub
Resume
End Sub
