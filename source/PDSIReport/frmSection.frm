VERSION 5.00
Begin VB.Form frmSection 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Section Break Properties"
   ClientHeight    =   4140
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   5565
   Icon            =   "frmSection.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4140
   ScaleWidth      =   5565
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame fraMargins 
      Caption         =   "Margins"
      Height          =   1335
      Left            =   120
      TabIndex        =   8
      Top             =   1020
      Width           =   5325
      Begin VB.TextBox txtMarginRight 
         Height          =   285
         Left            =   2820
         TabIndex        =   18
         Top             =   900
         Width           =   765
      End
      Begin VB.TextBox txtMarginBottom 
         Height          =   285
         Left            =   2820
         TabIndex        =   16
         Top             =   570
         Width           =   765
      End
      Begin VB.TextBox txtMarginLeft 
         Height          =   285
         Left            =   900
         TabIndex        =   14
         Top             =   900
         Width           =   765
      End
      Begin VB.TextBox txtMarginTop 
         Height          =   285
         Left            =   900
         TabIndex        =   12
         Top             =   570
         Width           =   765
      End
      Begin VB.OptionButton optMarginUnit 
         Caption         =   "Inches"
         Height          =   315
         Index           =   1
         Left            =   1500
         TabIndex        =   10
         Top             =   210
         Width           =   1215
      End
      Begin VB.OptionButton optMarginUnit 
         Caption         =   "Centimeters"
         Height          =   315
         Index           =   0
         Left            =   180
         TabIndex        =   9
         Top             =   210
         Width           =   1215
      End
      Begin VB.Label lblMargin 
         Caption         =   "Right"
         Height          =   195
         Index           =   3
         Left            =   2130
         TabIndex        =   17
         Top             =   960
         Width           =   615
      End
      Begin VB.Label lblMargin 
         Caption         =   "Bottom"
         Height          =   195
         Index           =   2
         Left            =   2130
         TabIndex        =   15
         Top             =   630
         Width           =   615
      End
      Begin VB.Label lblMargin 
         Caption         =   "Left"
         Height          =   195
         Index           =   1
         Left            =   210
         TabIndex        =   13
         Top             =   960
         Width           =   615
      End
      Begin VB.Label lblMargin 
         Caption         =   "Top"
         Height          =   195
         Index           =   0
         Left            =   210
         TabIndex        =   11
         Top             =   630
         Width           =   615
      End
   End
   Begin VB.Frame fraOrientation 
      Caption         =   "Orientation"
      Height          =   615
      Left            =   120
      TabIndex        =   3
      Top             =   2670
      Width           =   5325
      Begin VB.OptionButton optOrientation 
         Caption         =   "Landscape"
         Height          =   315
         Index           =   1
         Left            =   1500
         TabIndex        =   5
         Top             =   240
         Width           =   1275
      End
      Begin VB.OptionButton optOrientation 
         Caption         =   "Portrait"
         Height          =   315
         Index           =   0
         Left            =   180
         TabIndex        =   4
         Top             =   240
         Width           =   975
      End
   End
   Begin VB.CheckBox chkNewPage 
      Alignment       =   1  'Right Justify
      Caption         =   "Start New Page"
      Height          =   525
      Left            =   90
      TabIndex        =   2
      Top             =   540
      Width           =   1515
   End
   Begin VB.CommandButton OKButton 
      Caption         =   "OK"
      Height          =   375
      Left            =   2880
      TabIndex        =   6
      Top             =   3540
      Width           =   1215
   End
   Begin VB.CommandButton CancelButton 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   4230
      TabIndex        =   7
      Top             =   3540
      Width           =   1215
   End
   Begin VB.TextBox txtSectionName 
      Height          =   315
      Left            =   1410
      TabIndex        =   1
      Top             =   150
      Width           =   4035
   End
   Begin VB.Label lblName 
      Caption         =   "Name"
      Height          =   315
      Left            =   120
      TabIndex        =   0
      Top             =   210
      Width           =   1065
   End
End
Attribute VB_Name = "frmSection"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public bOK As Boolean
'Public sSectionName As String
'Public bStartNewPage As Boolean
'Public bOrientationLandscape As Long
Public Properties As CSection
Public OperationMode As SectionModeFlags

Public Enum SectionModeFlags
   SectionBreak = 0
   DocumentMargin = 1
End Enum


Private Sub CancelButton_Click()
   bOK = False
   Unload Me
End Sub


Private Sub Form_Initialize()
   Set Properties = New CSection
End Sub

Public Sub Initialise()
   With Properties
      txtSectionName.Text = .SectionName
      If .StartNewPage Then
         chkNewPage.Value = vbChecked
      Else
         chkNewPage.Value = vbUnchecked
      End If
      
      If .OrientationLandscape Then
         optOrientation(1).Value = True
      Else
         optOrientation(0).Value = True
      End If
      
      If .Unit = 0 Then
         optMarginUnit(0).Value = True
      Else
         optMarginUnit(1).Value = True
      End If
      
      txtMarginTop.Text = Format(.MarginTop, "0.00")
      txtMarginLeft.Text = Format(.MarginLeft, "0.00")
      txtMarginBottom.Text = Format(.MarginBottom, "0.00")
      txtMarginRight.Text = Format(.MarginRight, "0.00")
   End With
   
   If OperationMode = DocumentMargin Then
      lblName.Enabled = False
      lblName.Visible = False
      txtSectionName.Enabled = False
      txtSectionName.Visible = False
      chkNewPage.Enabled = False
      chkNewPage.Visible = False
      
      Me.Caption = "Document Margins"
   End If
   
   bOK = False
End Sub


Private Sub OKButton_Click()
   With Properties
      .SectionName = txtSectionName.Text
      .StartNewPage = (chkNewPage.Value = vbChecked)
      .OrientationLandscape = (optOrientation(1).Value)
      If optMarginUnit(0).Value = True Then
         .Unit = 0   'Centimeters
      Else
         .Unit = 1   'Inches
      End If
   
      .MarginTop = Format(Val(txtMarginTop.Text), "0.00")
      .MarginLeft = Format(Val(txtMarginLeft.Text), "0.00")
      .MarginBottom = Format(Val(txtMarginBottom.Text), "0.00")
      .MarginRight = Format(Val(txtMarginRight.Text), "0.00")
   End With
   
   bOK = True
   Unload Me
End Sub

Private Sub optOrientation_Click(Index As Integer)
Dim sTemp As String

   If Index = 0 Then
      'Portrait
      sTemp = txtMarginTop.Text
      
      txtMarginTop.Text = txtMarginRight.Text
      txtMarginRight.Text = txtMarginBottom.Text
      txtMarginBottom.Text = txtMarginLeft.Text
      txtMarginLeft.Text = sTemp
      
   ElseIf Index = 1 Then
      'Landscape
      sTemp = txtMarginTop.Text
         
      txtMarginTop.Text = txtMarginLeft.Text
      txtMarginLeft.Text = txtMarginBottom.Text
      txtMarginBottom.Text = txtMarginRight.Text
      txtMarginRight.Text = sTemp
   End If
End Sub
