VERSION 5.00
Begin VB.Form frmReportSelect 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Print Reports"
   ClientHeight    =   1830
   ClientLeft      =   2040
   ClientTop       =   3465
   ClientWidth     =   4500
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   1830
   ScaleWidth      =   4500
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnCancel 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   3240
      TabIndex        =   5
      Top             =   720
      Width           =   1095
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "OK"
      Height          =   375
      Left            =   3240
      TabIndex        =   4
      Top             =   240
      Width           =   1095
   End
   Begin VB.Frame Frame1 
      Caption         =   "Select Reports to Print"
      BeginProperty Font 
         Name            =   "Tahoma"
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
      Width           =   2895
      Begin VB.CheckBox chkTops 
         Caption         =   "Formation Tops Report"
         Height          =   375
         Left            =   360
         TabIndex        =   3
         Top             =   1080
         Width           =   2415
      End
      Begin VB.CheckBox chkDaily 
         Caption         =   "Daily Geological Report"
         Height          =   375
         Left            =   360
         TabIndex        =   2
         Top             =   720
         Width           =   2415
      End
      Begin VB.CheckBox chkSummary 
         Caption         =   "Geological Summary Report"
         Height          =   375
         Left            =   360
         TabIndex        =   1
         Top             =   360
         Width           =   2415
      End
   End
End
Attribute VB_Name = "frmReportSelect"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Retval As Integer


Public Sub Initialise()
    chkSummary.Value = CHECKED
    chkDaily.Value = CHECKED
    chkTops.Value = NOTCHECKED
    'xCentre Me
End Sub


Private Sub btnCancel_Click()
    Retval = Cancel
    Hide
End Sub


Private Sub btnOK_Click()
    Retval = ok
    Hide
End Sub
