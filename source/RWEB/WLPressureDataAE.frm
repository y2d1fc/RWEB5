VERSION 5.00
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.1#0"; "COMCTL32.OCX"
Begin VB.Form frmPressureDataAE 
   Caption         =   "Formation Pressure Data Entry Form"
   ClientHeight    =   7095
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11115
   LinkTopic       =   "Form1"
   ScaleHeight     =   7095
   ScaleWidth      =   11115
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Caption         =   "Frame1"
      Height          =   5790
      Left            =   105
      TabIndex        =   0
      Top             =   60
      Width           =   10860
      Begin ComctlLib.ListView ListView1 
         Height          =   4935
         Left            =   2400
         TabIndex        =   2
         Top             =   360
         Width           =   3495
         _ExtentX        =   6165
         _ExtentY        =   8705
         LabelWrap       =   -1  'True
         HideSelection   =   -1  'True
         _Version        =   327680
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         BorderStyle     =   1
         Appearance      =   1
         MouseIcon       =   "WLPressureDataAE.frx":0000
         NumItems        =   0
      End
      Begin ComctlLib.TreeView TreeView1 
         Height          =   4935
         Left            =   240
         TabIndex        =   1
         Top             =   360
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   8705
         _Version        =   327680
         Style           =   7
         Appearance      =   1
         MouseIcon       =   "WLPressureDataAE.frx":001C
      End
   End
End
Attribute VB_Name = "frmPressureDataAE"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
