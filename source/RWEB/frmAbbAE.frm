VERSION 4.00
Begin VB.Form frmAbbrAE 
   Caption         =   "Add New Abbreviation"
   ClientHeight    =   2655
   ClientLeft      =   3540
   ClientTop       =   3450
   ClientWidth     =   6870
   ControlBox      =   0   'False
   Height          =   3060
   Left            =   3480
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   NegotiateMenus  =   0   'False
   ScaleHeight     =   2655
   ScaleWidth      =   6870
   ShowInTaskbar   =   0   'False
   Top             =   3105
   Width           =   6990
   Begin VB.CommandButton Command2 
      Caption         =   "Cancel"
      Height          =   495
      Left            =   5280
      TabIndex        =   6
      Top             =   1560
      Width           =   1335
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Add"
      Height          =   495
      Left            =   5280
      TabIndex        =   5
      Top             =   840
      Width           =   1335
   End
   Begin VB.TextBox Text1 
      Height          =   495
      Index           =   1
      Left            =   2400
      TabIndex        =   2
      Text            =   "Text1"
      Top             =   1440
      Width           =   1935
   End
   Begin VB.Frame Frame1 
      Caption         =   "New Abbreviation"
      Height          =   2055
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   4815
      Begin VB.TextBox Text1 
         Height          =   495
         Index           =   0
         Left            =   2160
         TabIndex        =   1
         Text            =   "Text1"
         Top             =   480
         Width           =   1935
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Enter Expansion Text"
         Height          =   495
         Left            =   120
         TabIndex        =   4
         Top             =   1200
         Width           =   1935
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Enter Short cut text"
         Height          =   495
         Left            =   120
         TabIndex        =   3
         Top             =   480
         Width           =   1935
      End
   End
End
Attribute VB_Name = "frmAbbrAE"
Attribute VB_Creatable = False
Attribute VB_Exposed = False
