VERSION 5.00
Begin VB.Form frmWarning 
   BackColor       =   &H000000FF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   " WARNING"
   ClientHeight    =   4140
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5610
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   NegotiateMenus  =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   4140
   ScaleWidth      =   5610
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton btnCancel 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   3240
      TabIndex        =   2
      Top             =   3600
      Width           =   1215
   End
   Begin VB.CommandButton btnProceed 
      BackColor       =   &H00008000&
      Caption         =   "Proceed"
      Height          =   375
      Left            =   1680
      TabIndex        =   1
      Top             =   3600
      Width           =   1215
   End
   Begin VB.TextBox txtWarning 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      Height          =   3375
      Left            =   120
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      TabIndex        =   0
      TabStop         =   0   'False
      Text            =   "Warning.frx":0000
      Top             =   120
      Width           =   5415
   End
End
Attribute VB_Name = "frmWarning"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnCancel_Click()
    Proceed = False
    Hide
End Sub
Private Sub btnProceed_Click()
    Proceed = True
    Hide
End Sub
Private Sub Form_Activate()
    btnCancel.SetFocus
End Sub
Private Sub Form_Load()
Proceed = False
Centre Me
End Sub
