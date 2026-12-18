VERSION 4.00
Begin VB.Form frmAbbreviations 
   Caption         =   "Abbreviations List"
   ClientHeight    =   5730
   ClientLeft      =   1110
   ClientTop       =   1455
   ClientWidth     =   5880
   ControlBox      =   0   'False
   Height          =   6135
   Left            =   1050
   LinkTopic       =   "Form1"
   MinButton       =   0   'False
   NegotiateMenus  =   0   'False
   ScaleHeight     =   5730
   ScaleWidth      =   5880
   Top             =   1110
   Width           =   6000
   Begin VB.CommandButton Command4 
      Caption         =   "Delete"
      Height          =   375
      Left            =   4200
      TabIndex        =   4
      Top             =   1800
      Width           =   1455
   End
   Begin VB.Data dsAbbreviations 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   ""
      Exclusive       =   0   'False
      Height          =   375
      Left            =   4200
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   ""
      Top             =   3000
      Width           =   1215
   End
   Begin VB.CommandButton Command3 
      Caption         =   "OK"
      Height          =   375
      Left            =   4320
      TabIndex        =   3
      Top             =   4920
      Width           =   1335
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Edit"
      Height          =   375
      Left            =   4200
      TabIndex        =   2
      Top             =   1200
      Width           =   1455
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Add"
      Height          =   375
      Left            =   4200
      TabIndex        =   1
      Top             =   600
      Width           =   1455
   End
   Begin TrueDBGridStd.TDBGridS dbgAbbreviations 
      Bindings        =   "FRMABBRE.frx":0000
      Height          =   4935
      Left            =   240
      OleObjectBlob   =   "FRMABBRE.frx":0018
      TabIndex        =   0
      Top             =   240
      Width           =   3495
   End
End
Attribute VB_Name = "frmAbbreviations"
Attribute VB_Creatable = False
Attribute VB_Exposed = False
