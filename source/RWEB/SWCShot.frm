VERSION 5.00
Begin VB.Form frmSWCShotSummary 
   Caption         =   "SWC - Shot Summay"
   ClientHeight    =   5370
   ClientLeft      =   225
   ClientTop       =   1500
   ClientWidth     =   9480
   ControlBox      =   0   'False
   MaxButton       =   0   'False
   MinButton       =   0   'False
   NegotiateMenus  =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   5370
   ScaleWidth      =   9480
   Begin VB.Data dsSWCShots 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   "C:\MYDOCU~1\GEOIS\WELL.MDB"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   300
      Left            =   4320
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "SWC Shot Table"
      Top             =   4800
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.Frame Frame2 
      Caption         =   "Printing"
      Height          =   1695
      Left            =   7920
      TabIndex        =   7
      Top             =   120
      Width           =   1455
      Begin VB.CommandButton Command7 
         Caption         =   "Print"
         Height          =   375
         Left            =   120
         TabIndex        =   9
         Top             =   960
         Width           =   1215
      End
      Begin VB.CommandButton Command6 
         Caption         =   "Preview"
         Height          =   375
         Left            =   120
         TabIndex        =   8
         Top             =   360
         Width           =   1215
      End
   End
   Begin VB.CommandButton Command5 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   8040
      TabIndex        =   6
      Top             =   4320
      Width           =   1215
   End
   Begin VB.CommandButton Command4 
      Caption         =   "OK"
      Height          =   375
      Left            =   8040
      TabIndex        =   5
      Top             =   4800
      Width           =   1215
   End
   Begin VB.CommandButton Command3 
      Caption         =   "Delete..."
      Height          =   375
      Left            =   3000
      TabIndex        =   4
      Top             =   4800
      Width           =   1215
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Edit..."
      Height          =   375
      Left            =   1560
      TabIndex        =   3
      Top             =   4800
      Width           =   1215
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Add..."
      Height          =   375
      Left            =   240
      TabIndex        =   2
      Top             =   4800
      Width           =   1095
   End
   Begin VB.Frame Frame1 
      Caption         =   "SWC Shot Summary"
      Height          =   4575
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   7695
      Begin VB.PictureBox dbgSWCShots 
         Height          =   3975
         Left            =   120
         ScaleHeight     =   3915
         ScaleWidth      =   7395
         TabIndex        =   1
         Tag             =   "SWC Shot Summary Grid"
         Top             =   360
         Width           =   7455
      End
   End
End
Attribute VB_Name = "frmSWCShotSummary"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

