VERSION 5.00
Begin VB.Form frmExportSection 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Export Wizard"
   ClientHeight    =   5610
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   8490
   Icon            =   "frmExportSection.frx":0000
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
      TabIndex        =   4
      Top             =   0
      Width           =   8490
      Begin VB.Label lblExportInfo 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Select the module to be exported."
         Height          =   195
         Left            =   690
         TabIndex        =   6
         Top             =   420
         Width           =   2385
      End
      Begin VB.Label lblExportStep 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Select Module"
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
         TabIndex        =   5
         Top             =   180
         Width           =   1230
      End
   End
   Begin VB.ListBox lstSection 
      Height          =   2010
      Left            =   1020
      TabIndex        =   3
      Top             =   1980
      Width           =   3405
   End
   Begin VB.CommandButton cmdNext 
      Caption         =   "Next >"
      Height          =   345
      Left            =   2160
      TabIndex        =   1
      Top             =   4290
      Width           =   1125
   End
   Begin VB.CommandButton cmdBack 
      Caption         =   "< Back"
      Enabled         =   0   'False
      Height          =   345
      Left            =   1050
      TabIndex        =   2
      Top             =   4290
      Width           =   1125
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   345
      Left            =   3450
      TabIndex        =   0
      Top             =   4290
      Width           =   1125
   End
End
Attribute VB_Name = "frmExportSection"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public State As WizStateConstants
Public StdFuncs As PDSIExport.StdFunctions


Private Sub cmdCancel_Click()
   State = wzCancel
   Unload Me
End Sub


Private Sub cmdNext_Click()
   StdFuncs.ExportModule = lstSection.ItemData(lstSection.ListIndex)
   State = wzNext
   Unload Me
End Sub


Private Sub Form_Load()
'Width=7440
'Height=5910
Dim lVar As Long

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
   
   cmdBack.Enabled = False
   cmdNext.Enabled = False
   
   With lstSection
      .Clear
      .AddItem "Wireline Pressures"
      .ItemData(.NewIndex) = wzWirelinePressure
      .AddItem "Sidewall Coring"
      .ItemData(.NewIndex) = wzSidewallCoring
      .AddItem "Rotary Sidewall Coring"
      .ItemData(.NewIndex) = wzRotarySidewallCoring
      .AddItem "Formation Tops"
      .ItemData(.NewIndex) = wzFormationTops
      .AddItem "Casing"
      .ItemData(.NewIndex) = wzCasing
      .AddItem "Coring"
      .ItemData(.NewIndex) = wzCoring
      .AddItem "Coring Descriptions"
      .ItemData(.NewIndex) = wzCoringDescriptions
      .AddItem "Cuttings Descriptions"
      .ItemData(.NewIndex) = wzCuttingsDescriptions
      '.AddItem "Survey"
      '.ItemData(.NewIndex) = wzSurvey
      
      If StdFuncs.ExportModule <> wzNoModule Then
         For lVar = 0 To .ListCount
            If .ItemData(lVar) = StdFuncs.ExportModule Then
               .ListIndex = lVar
               cmdNext.Enabled = True
               Exit For
            End If
         Next lVar
      End If
   End With
   
End Sub

Private Sub lstSection_Click()
   If lstSection.ListIndex <> -1 Then
      cmdNext.Enabled = True
   Else
      cmdNext.Enabled = False
   End If
End Sub
