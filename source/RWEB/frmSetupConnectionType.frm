VERSION 5.00
Begin VB.Form frmSetupConnectionType 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Database Type"
   ClientHeight    =   2550
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   4890
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmSetupConnectionType.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2550
   ScaleWidth      =   4890
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      Height          =   1485
      Left            =   180
      TabIndex        =   0
      Top             =   180
      Width           =   4515
      Begin VB.OptionButton optDatabaseType 
         Caption         =   "Oracle"
         Enabled         =   0   'False
         Height          =   375
         Index           =   2
         Left            =   1170
         TabIndex        =   2
         Top             =   570
         Visible         =   0   'False
         Width           =   2205
      End
      Begin VB.OptionButton optDatabaseType 
         Caption         =   "Microsoft Access"
         Height          =   375
         Index           =   1
         Left            =   1170
         TabIndex        =   3
         Top             =   900
         Width           =   2205
      End
      Begin VB.OptionButton optDatabaseType 
         Caption         =   "Microsoft SQL Server"
         Height          =   375
         Index           =   0
         Left            =   1170
         TabIndex        =   1
         Top             =   240
         Value           =   -1  'True
         Width           =   2205
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   2550
      TabIndex        =   5
      Top             =   1860
      Width           =   1395
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "OK"
      Height          =   375
      Left            =   840
      TabIndex        =   4
      Top             =   1860
      Width           =   1395
   End
End
Attribute VB_Name = "frmSetupConnectionType"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Public DatabaseName As String
Public bOK As Boolean

Public bMSAccess As Boolean
Public bSQLServer As Boolean
Public bOracle As Boolean


Private Sub cmdCancel_Click()
   bOK = False
   Unload Me
End Sub


Private Sub cmdOk_Click()
   If optDatabaseType(0).Value = True Then
      bSQLServer = True
   End If
   
   If optDatabaseType(1).Value = True Then
      bMSAccess = True
   End If
   
   If optDatabaseType(2).Value = True Then
      bOracle = True
   End If
   
   bOK = True
   Unload Me
End Sub


Private Sub Form_Load()
   bMSAccess = False
   bSQLServer = False
   bOracle = False
   
   bOK = False
   
   If bAllDataSources = True Then
      optDatabaseType(2).Visible = True
      optDatabaseType(2).Enabled = True
   End If
End Sub
