VERSION 5.00
Begin VB.Form frmCompact 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Compacting and Backing Up Database..."
   ClientHeight    =   1656
   ClientLeft      =   4476
   ClientTop       =   9588
   ClientWidth     =   6468
   ControlBox      =   0   'False
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1656
   ScaleWidth      =   6468
   ShowInTaskbar   =   0   'False
   Begin VB.TextBox txtBkupWell 
      Height          =   495
      Left            =   240
      Locked          =   -1  'True
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   600
      Width           =   5775
   End
   Begin VB.Label Label1 
      Caption         =   "Well.mdb is being backed up to:-"
      Height          =   255
      Left            =   240
      TabIndex        =   1
      Top             =   240
      Width           =   3015
   End
End
Attribute VB_Name = "frmCompact"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit



Private Sub Form_Activate()
  CompactDatabase txtBkupWell
End Sub








