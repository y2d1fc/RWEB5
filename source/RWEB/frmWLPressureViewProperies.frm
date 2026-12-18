VERSION 5.00
Begin VB.Form frmWLPressureViewProperies 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Pressure View Properties"
   ClientHeight    =   3195
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   4275
   HelpContextID   =   75
   Icon            =   "frmWLPressureViewProperies.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3195
   ScaleWidth      =   4275
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CheckBox chkDefinitive 
      Alignment       =   1  'Right Justify
      Caption         =   "Definitive"
      Height          =   195
      Left            =   150
      TabIndex        =   4
      Top             =   750
      Width           =   1185
   End
   Begin VB.TextBox txtDesc 
      Height          =   315
      Left            =   1140
      TabIndex        =   3
      Top             =   360
      Width           =   2985
   End
   Begin VB.CommandButton CancelButton 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   375
      Left            =   2940
      TabIndex        =   1
      Top             =   2730
      Width           =   1215
   End
   Begin VB.CommandButton OKButton 
      Caption         =   "OK"
      Height          =   375
      Left            =   1620
      TabIndex        =   0
      Top             =   2730
      Width           =   1215
   End
   Begin VB.Label Label5 
      Caption         =   "Modified"
      Height          =   195
      Left            =   180
      TabIndex        =   10
      Top             =   1890
      Width           =   885
   End
   Begin VB.Label lblDateModified 
      BorderStyle     =   1  'Fixed Single
      Height          =   315
      Left            =   1140
      TabIndex        =   9
      Top             =   1830
      Width           =   1725
   End
   Begin VB.Label lblUserCreated 
      BorderStyle     =   1  'Fixed Single
      Height          =   315
      Left            =   1140
      TabIndex        =   8
      Top             =   1470
      Width           =   1725
   End
   Begin VB.Label Label3 
      Caption         =   "Creator"
      Height          =   195
      Left            =   180
      TabIndex        =   7
      Top             =   1530
      Width           =   855
   End
   Begin VB.Label lblDateCreated 
      BorderStyle     =   1  'Fixed Single
      Height          =   315
      Left            =   1140
      TabIndex        =   6
      Top             =   1110
      Width           =   1725
   End
   Begin VB.Label Label2 
      Caption         =   "Created"
      Height          =   195
      Left            =   180
      TabIndex        =   5
      Top             =   1170
      Width           =   855
   End
   Begin VB.Label Label1 
      Caption         =   "Description"
      Height          =   195
      Left            =   180
      TabIndex        =   2
      Top             =   420
      Width           =   1005
   End
End
Attribute VB_Name = "frmWLPressureViewProperies"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public ReturnOK As Boolean

Public Description As String
Public Definitive As Boolean
Public DateCreated As String
Public UserCreated As String
Public DateModified As String


Private Sub CancelButton_Click()
   ReturnOK = False
   Unload Me
End Sub


Private Sub Form_Load()
   FontFormControls Me
   ReturnOK = False
   InitForm
   
   'Security
   LockFormControls Me
   CancelButton.Enabled = True
   
   Screen.MousePointer = vbDefault

End Sub


Private Sub OKButton_Click()
   Description = txtDesc.Text
   Definitive = (chkDefinitive.Value = vbChecked)
   
   ReturnOK = True
   Unload Me
End Sub

Private Sub InitForm()
   txtDesc.Text = Description
   chkDefinitive.Value = IIf(Definitive, vbChecked, vbUnchecked)
   If Sec_Level <> Ops_User Then
      chkDefinitive.Enabled = False
   End If

   lblDateCreated.Caption = DateCreated
   lblUserCreated.Caption = UserCreated
   lblDateModified.Caption = DateModified
End Sub

Public Property Get Title() As String
  Title = Caption
End Property

Public Property Let Title(NewTitle As String)
  Caption = NewTitle
End Property

Public Property Get UseDefinitive() As Boolean
  UseDefinitive = chkDefinitive.Enabled
End Property

Public Property Let UseDefinitive(Value As Boolean)
  chkDefinitive.Enabled = Value
End Property
