VERSION 5.00
Begin VB.Form frmWLPressureProperties 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Pressure Graph Properties"
   ClientHeight    =   3945
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   4530
   ControlBox      =   0   'False
   Icon            =   "frmWLPressureProperties.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3945
   ScaleWidth      =   4530
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame fraAxisY 
      Caption         =   "Y Axis"
      Height          =   1605
      Left            =   120
      TabIndex        =   10
      Top             =   2190
      Width           =   2775
      Begin VB.TextBox txtMinY 
         Height          =   285
         Left            =   1290
         TabIndex        =   12
         Top             =   210
         Width           =   1245
      End
      Begin VB.TextBox txtMaxY 
         Height          =   285
         Left            =   1290
         TabIndex        =   14
         Top             =   540
         Width           =   1245
      End
      Begin VB.TextBox txtMajorY 
         Height          =   285
         Left            =   1290
         TabIndex        =   16
         Top             =   870
         Width           =   1245
      End
      Begin VB.TextBox txtMinorY 
         Height          =   285
         Left            =   1290
         TabIndex        =   18
         Top             =   1200
         Width           =   1245
      End
      Begin VB.Label lblMinY 
         Caption         =   "Minimum"
         Height          =   285
         Left            =   120
         TabIndex        =   11
         Top             =   270
         Width           =   1245
      End
      Begin VB.Label lblMaxY 
         Caption         =   "Maximum"
         Height          =   285
         Left            =   120
         TabIndex        =   13
         Top             =   600
         Width           =   1245
      End
      Begin VB.Label lblMajorY 
         Caption         =   "Major Unit"
         Height          =   285
         Left            =   120
         TabIndex        =   15
         Top             =   930
         Width           =   1245
      End
      Begin VB.Label lblMinorY 
         Caption         =   "Minor Unit"
         Height          =   285
         Left            =   120
         TabIndex        =   17
         Top             =   1260
         Width           =   1245
      End
   End
   Begin VB.Frame fraAxisX 
      Caption         =   "X Axis"
      Height          =   1605
      Left            =   120
      TabIndex        =   1
      Top             =   510
      Width           =   2775
      Begin VB.TextBox txtMinorX 
         Height          =   285
         Left            =   1290
         TabIndex        =   9
         Top             =   1200
         Width           =   1245
      End
      Begin VB.TextBox txtMajorX 
         Height          =   285
         Left            =   1290
         TabIndex        =   7
         Top             =   870
         Width           =   1245
      End
      Begin VB.TextBox txtMaxX 
         Height          =   285
         Left            =   1290
         TabIndex        =   5
         Top             =   540
         Width           =   1245
      End
      Begin VB.TextBox txtMinX 
         Height          =   285
         Left            =   1290
         TabIndex        =   3
         Top             =   210
         Width           =   1245
      End
      Begin VB.Label lblMinorX 
         Caption         =   "Minor Unit"
         Height          =   285
         Left            =   120
         TabIndex        =   8
         Top             =   1260
         Width           =   1245
      End
      Begin VB.Label lblMajorX 
         Caption         =   "Major Unit"
         Height          =   285
         Left            =   120
         TabIndex        =   6
         Top             =   930
         Width           =   1245
      End
      Begin VB.Label lblMaxX 
         Caption         =   "Maximum"
         Height          =   285
         Left            =   120
         TabIndex        =   4
         Top             =   600
         Width           =   1245
      End
      Begin VB.Label lblMinX 
         Caption         =   "Minimum"
         Height          =   285
         Left            =   120
         TabIndex        =   2
         Top             =   270
         Width           =   1245
      End
   End
   Begin VB.CheckBox chkAutoScale 
      Alignment       =   1  'Right Justify
      Caption         =   "Auto Scale"
      Height          =   255
      Left            =   150
      TabIndex        =   0
      Top             =   150
      Width           =   1305
   End
   Begin VB.CommandButton CancelButton 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   3150
      TabIndex        =   20
      Top             =   600
      Width           =   1215
   End
   Begin VB.CommandButton OKButton 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   3150
      TabIndex        =   19
      Top             =   120
      Width           =   1215
   End
End
Attribute VB_Name = "frmWLPressureProperties"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Public ReturnOK As Boolean
Public AutoScale As Boolean

Public XAxisMin As Long
Public XAxisMax As Long
Public XAxisMajorUnit As Long
Public XAxisMinorUnit As Long

Public YAxisMin As Long
Public YAxisMax As Long
Public YAxisMajorUnit As Long
Public YAxisMinorUnit As Long


Private Sub CancelButton_Click()
   ReturnOK = False
   Unload Me
End Sub

Private Sub chkAutoScale_Click()
Dim bEnabled As Boolean

   bEnabled = (chkAutoScale.Value <> vbChecked)
   
   fraAxisX.Enabled = bEnabled
   lblMinX.Enabled = bEnabled
   txtMinX.Enabled = bEnabled
   lblMaxX.Enabled = bEnabled
   txtMaxX.Enabled = bEnabled
   lblMajorX.Enabled = bEnabled
   txtMajorX.Enabled = bEnabled
   lblMinorX.Enabled = bEnabled
   txtMinorX.Enabled = bEnabled
   
   fraAxisY.Enabled = bEnabled
   lblMinY.Enabled = bEnabled
   txtMinY.Enabled = bEnabled
   lblMaxY.Enabled = bEnabled
   txtMaxY.Enabled = bEnabled
   lblMajorY.Enabled = bEnabled
   txtMajorY.Enabled = bEnabled
   lblMinorY.Enabled = bEnabled
   txtMinorY.Enabled = bEnabled
   
End Sub


Public Sub Initialise()
   
   ReturnOK = False
   
   If AutoScale Then
      chkAutoScale.Value = vbChecked
   Else
      chkAutoScale.Value = vbUnchecked
   End If
   
   txtMinX.Text = CStr(XAxisMin)
   txtMaxX.Text = CStr(XAxisMax)
   txtMajorX.Text = CStr(XAxisMajorUnit)
   txtMinorX.Text = CStr(XAxisMinorUnit)

   txtMinY.Text = CStr(YAxisMin)
   txtMaxY.Text = CStr(YAxisMax)
   txtMajorY.Text = CStr(YAxisMajorUnit)
   txtMinorY.Text = CStr(YAxisMinorUnit)
End Sub


Private Sub Form_Load()
   FontFormControls Me
End Sub

Private Sub OKButton_Click()
   AutoScale = (chkAutoScale.Value = vbChecked)
   
   XAxisMin = CLng(Val(txtMinX.Text))
   XAxisMax = CLng(Val(txtMaxX.Text))
   XAxisMajorUnit = CLng(Val(txtMajorX.Text))
   XAxisMinorUnit = CLng(Val(txtMinorX.Text))

   YAxisMin = CLng(Val(txtMinY.Text))
   YAxisMax = CLng(Val(txtMaxY.Text))
   YAxisMajorUnit = CLng(Val(txtMajorY.Text))
   YAxisMinorUnit = CLng(Val(txtMinorY.Text))
   
   ReturnOK = True
   Unload Me
End Sub
