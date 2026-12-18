VERSION 5.00
Begin VB.Form frmHeading 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Heading Properties"
   ClientHeight    =   1590
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   6030
   Icon            =   "frmHeading.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1590
   ScaleWidth      =   6030
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtHeadingCaption 
      Height          =   315
      Left            =   1560
      TabIndex        =   1
      Top             =   210
      Width           =   4035
   End
   Begin VB.CommandButton CancelButton 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   4710
      TabIndex        =   3
      Top             =   990
      Width           =   1215
   End
   Begin VB.CommandButton OKButton 
      Caption         =   "OK"
      Height          =   375
      Left            =   3360
      TabIndex        =   2
      Top             =   990
      Width           =   1215
   End
   Begin VB.Label Label2 
      Caption         =   "Heading Caption"
      Height          =   315
      Left            =   210
      TabIndex        =   0
      Top             =   240
      Width           =   1245
   End
End
Attribute VB_Name = "frmHeading"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public bOK As Boolean
Public sHeadingCaption As String


Private Sub CancelButton_Click()
   bOK = False
   Unload Me
End Sub


Private Sub Form_Load()
   txtHeadingCaption.Text = sHeadingCaption
   bOK = False
End Sub


Private Sub OKButton_Click()
   sHeadingCaption = txtHeadingCaption.Text
   
   bOK = True
   Unload Me
End Sub


