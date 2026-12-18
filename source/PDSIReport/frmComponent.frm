VERSION 5.00
Begin VB.Form frmComponent 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Component Properties"
   ClientHeight    =   6420
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   6105
   Icon            =   "frmComponent.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6420
   ScaleWidth      =   6105
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      Caption         =   "Formatting"
      Height          =   1515
      Left            =   240
      TabIndex        =   10
      Top             =   3330
      Width           =   5655
      Begin VB.Label Label2 
         Caption         =   "Numeric Format"
         Height          =   315
         Left            =   720
         TabIndex        =   12
         Top             =   660
         Width           =   1455
      End
      Begin VB.Label Label1 
         Caption         =   "Date Format"
         Height          =   345
         Left            =   720
         TabIndex        =   11
         Top             =   390
         Width           =   1365
      End
   End
   Begin VB.OptionButton optDGRPeriod 
      Caption         =   "DGR Period"
      Height          =   255
      Left            =   810
      TabIndex        =   9
      Top             =   2730
      Width           =   1245
   End
   Begin VB.OptionButton optDGRDate 
      Caption         =   "DGR Date"
      Height          =   255
      Left            =   810
      TabIndex        =   8
      Top             =   2430
      Width           =   1245
   End
   Begin VB.OptionButton optWaterDepth 
      Caption         =   "Water Depth"
      Height          =   255
      Left            =   810
      TabIndex        =   7
      Top             =   1860
      Width           =   1245
   End
   Begin VB.OptionButton optRigRT 
      Caption         =   "Rig RT"
      Height          =   255
      Left            =   810
      TabIndex        =   6
      Top             =   1560
      Width           =   1245
   End
   Begin VB.OptionButton optRigName 
      Caption         =   "Rig Name"
      Height          =   255
      Left            =   810
      TabIndex        =   5
      Top             =   1260
      Width           =   1245
   End
   Begin VB.OptionButton optWellName 
      Caption         =   "Well Name"
      Height          =   255
      Left            =   810
      TabIndex        =   4
      Top             =   960
      Width           =   1245
   End
   Begin VB.TextBox txtText 
      Height          =   285
      Left            =   2400
      TabIndex        =   3
      Top             =   600
      Width           =   3375
   End
   Begin VB.OptionButton optText 
      Caption         =   "Text"
      Height          =   255
      Left            =   810
      TabIndex        =   2
      Top             =   630
      Value           =   -1  'True
      Width           =   1245
   End
   Begin VB.CommandButton btnCancel 
      Cancel          =   -1  'True
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   4800
      TabIndex        =   1
      Top             =   5970
      Width           =   1215
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "&OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   3480
      TabIndex        =   0
      Top             =   5970
      Width           =   1215
   End
End
Attribute VB_Name = "frmComponent"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public DialogResultOK As Boolean

Private Sub btnCancel_Click()
   DialogResultOK = False
   Unload Me
End Sub

Private Sub btnOK_Click()
   DialogResultOK = True
   Me.Hide
End Sub

Private Sub Form_Load()
   DialogResultOK = False
   
End Sub
