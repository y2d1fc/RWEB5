VERSION 5.00
Begin VB.Form frmMockupInterpretiveAE 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Lithology Information - Add/Edit"
   ClientHeight    =   3885
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5775
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3885
   ScaleWidth      =   5775
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraDetail 
      Caption         =   "Interpretive Lithology Information"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3255
      Left            =   0
      TabIndex        =   3
      Top             =   0
      Width           =   5775
      Begin VB.TextBox txtBottom 
         Height          =   315
         Left            =   1695
         MaxLength       =   10
         TabIndex        =   8
         Top             =   765
         Width           =   1245
      End
      Begin VB.TextBox txtTop 
         Height          =   315
         Left            =   1695
         MaxLength       =   10
         TabIndex        =   7
         Top             =   405
         Width           =   1260
      End
      Begin VB.ComboBox cboLitho 
         Height          =   315
         Left            =   1695
         Style           =   2  'Dropdown List
         TabIndex        =   6
         Top             =   1125
         Width           =   1815
      End
      Begin VB.PictureBox picPreview 
         AutoRedraw      =   -1  'True
         AutoSize        =   -1  'True
         Height          =   660
         Left            =   1695
         ScaleHeight     =   40
         ScaleMode       =   3  'Pixel
         ScaleWidth      =   78
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   1635
         Width           =   1230
      End
      Begin VB.CheckBox chkVisible 
         Alignment       =   1  'Right Justify
         Caption         =   "Visible"
         Height          =   255
         Left            =   1110
         TabIndex        =   4
         Top             =   2445
         Visible         =   0   'False
         Width           =   795
      End
      Begin VB.Label lblLithology 
         Alignment       =   1  'Right Justify
         Caption         =   "Lithology"
         Height          =   255
         Left            =   90
         TabIndex        =   12
         Top             =   1185
         Width           =   1530
      End
      Begin VB.Label lblBottomDepth 
         Alignment       =   1  'Right Justify
         Caption         =   "Bottom Depth (x)"
         Height          =   255
         Left            =   90
         TabIndex        =   11
         Top             =   795
         Width           =   1530
      End
      Begin VB.Label lblTopDepth 
         Alignment       =   1  'Right Justify
         Caption         =   "Top Depth (x)"
         Height          =   255
         Left            =   90
         TabIndex        =   10
         Top             =   465
         Width           =   1530
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Preview"
         Height          =   255
         Left            =   90
         TabIndex        =   9
         Top             =   1605
         Width           =   1530
      End
   End
   Begin VB.PictureBox Picture1 
      Align           =   2  'Align Bottom
      BorderStyle     =   0  'None
      Height          =   600
      Left            =   0
      ScaleHeight     =   600
      ScaleWidth      =   5775
      TabIndex        =   0
      Top             =   3285
      Width           =   5775
      Begin VB.CommandButton cmdOK 
         Caption         =   "&OK"
         Height          =   375
         Left            =   1545
         TabIndex        =   2
         Top             =   165
         Width           =   1215
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "&Cancel"
         Height          =   375
         Left            =   2985
         TabIndex        =   1
         Top             =   165
         Width           =   1215
      End
   End
End
Attribute VB_Name = "frmMockupInterpretiveAE"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

