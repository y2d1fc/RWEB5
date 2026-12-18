VERSION 5.00
Begin VB.Form frmTestLogin 
   Caption         =   "Form1"
   ClientHeight    =   2496
   ClientLeft      =   48
   ClientTop       =   336
   ClientWidth     =   3744
   LinkTopic       =   "Form1"
   ScaleHeight     =   2496
   ScaleWidth      =   3744
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command1 
      Caption         =   "Login"
      Height          =   612
      Left            =   1680
      TabIndex        =   0
      Top             =   1440
      Width           =   1572
   End
End
Attribute VB_Name = "frmTestLogin"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Command1_Click()
  Login_Geol_MSSQL.Login
End Sub
