VERSION 5.00
Begin VB.Form frmAbbrAE 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Add / Edit Abbreviation"
   ClientHeight    =   2280
   ClientLeft      =   2535
   ClientTop       =   3255
   ClientWidth     =   5055
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   NegotiateMenus  =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   2280
   ScaleWidth      =   5055
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnCancel 
      Cancel          =   -1  'True
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   2640
      TabIndex        =   6
      Top             =   1800
      Width           =   1095
   End
   Begin VB.CommandButton btnAddAbb 
      Caption         =   "&Add"
      Height          =   375
      Left            =   1320
      TabIndex        =   5
      Top             =   1800
      Width           =   1095
   End
   Begin VB.TextBox txtExpansion 
      Height          =   375
      Left            =   1680
      TabIndex        =   2
      Top             =   960
      Width           =   3015
   End
   Begin VB.Frame Frame1 
      Caption         =   "Abbreviations"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1575
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   4815
      Begin VB.TextBox txtShortcut 
         Height          =   375
         Left            =   1560
         TabIndex        =   1
         Top             =   360
         Width           =   3015
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Expansion Text"
         Height          =   375
         Left            =   90
         TabIndex        =   4
         Top             =   960
         Width           =   1365
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Short Cut Text"
         Height          =   375
         Left            =   90
         TabIndex        =   3
         Top             =   480
         Width           =   1365
      End
   End
End
Attribute VB_Name = "frmAbbrAE"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim isAdd As Boolean
Dim iActionx As Integer

Public Retval As Integer

' Abbreviation Variables
Public sShortcut As String
Public sExpansion As String

Private Sub btnAddAbb_Click()
    sShortcut = Trim(txtShortcut.Text)
    sExpansion = Trim(txtExpansion.Text)
    
    If Len(sShortcut) > 0 And Len(sExpansion) > 0 Then
        Retval = ok
    Else
        Retval = Cancel
        MsgBox "Shortcut and Expansion must not be empty." _
            & vbCr & "Operation cancelled.", vbOKOnly
    End If
    
    Hide
End Sub


Private Sub btnCancel_Click()
    Retval = Cancel
    Hide
End Sub



Private Sub Form_Activate()
  txtShortcut.SetFocus
End Sub

Public Sub InitialiseAdd()
    Retval = ok
    isAdd = True
    btnAddAbb.Caption = "Add"
    frmAbbrAE.Caption = "Add Abbreviation"
    txtShortcut.Text = ""
    txtExpansion.Text = ""
    ControlsChanged Me, True
    'xCentre Me
End Sub

Public Sub InitialiseEdit()
    On Error Resume Next
    ' We're editing an existing Abbreviation
    Retval = ok
    isAdd = False
    btnAddAbb.Caption = "OK"
    frmAbbrAE.Caption = "Edit Existing Abbreviation"
    txtShortcut.Text = sShortcut
    txtExpansion.Text = sExpansion
    ControlsChanged Me, False
    'xCentre Me

   LockFormControls Me
   btnCancel.Enabled = True
End Sub

Private Sub Form_Load()
   FontFormControls Me
End Sub

Private Sub txtExpansion_GotFocus()

    Call SelectText(txtExpansion)

End Sub


Private Sub txtShortcut_GotFocus()
    
    Call SelectText(txtShortcut)

End Sub


