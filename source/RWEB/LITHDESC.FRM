VERSION 4.00
Begin VB.Form frmLithDesc 
   HelpContextID   =  1490
   Caption         =   "Edit Lithology Descriptions"
   ClientHeight    =   6105
   ClientLeft      =   3015
   ClientTop       =   2835
   ClientWidth     =   6690
   ControlBox      =   0   'False
   Height          =   6510
   Left            =   2955
   LinkTopic       =   "Form1"
   ScaleHeight     =   6105
   ScaleWidth      =   6690
   Top             =   2490
   Width           =   6810
   Begin VB.Frame Frame3 
      Caption         =   "Options"
      BeginProperty Font 
         name            =   "MS Sans Serif"
         charset         =   1
         weight          =   700
         size            =   8.25
         underline       =   0   'False
         italic          =   0   'False
         strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   120
      TabIndex        =   7
      Top             =   5160
      Width           =   4935
      Begin VB.CheckBox chkAutoText 
         Caption         =   "AutoText"
         Height          =   495
         Left            =   240
         TabIndex        =   8
         Top             =   240
         Value           =   1  'Checked
         Width           =   975
      End
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "OK"
      Height          =   375
      Left            =   5280
      TabIndex        =   4
      Top             =   5280
      Width           =   1215
   End
   Begin VB.Frame Frame2 
      Caption         =   "Fluorescence for this Lithology"
      BeginProperty Font 
         name            =   "MS Sans Serif"
         charset         =   1
         weight          =   700
         size            =   8.25
         underline       =   0   'False
         italic          =   0   'False
         strikethrough   =   0   'False
      EndProperty
      Height          =   2175
      Left            =   120
      TabIndex        =   2
      Top             =   2880
      Width           =   6375
      Begin VB.TextBox txtFluorescence 
         Height          =   1575
         Left            =   240
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   3
         Top             =   360
         Width           =   5895
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Description for this Lithology"
      BeginProperty Font 
         name            =   "MS Sans Serif"
         charset         =   1
         weight          =   700
         size            =   8.25
         underline       =   0   'False
         italic          =   0   'False
         strikethrough   =   0   'False
      EndProperty
      Height          =   2055
      Left            =   120
      TabIndex        =   0
      Top             =   720
      Width           =   6375
      Begin VB.TextBox txtDescription 
         Height          =   1455
         Left            =   240
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   1
         Top             =   360
         Width           =   5895
      End
   End
   Begin VB.Label lblThisLithology 
      Height          =   375
      Left            =   1200
      TabIndex        =   6
      Top             =   240
      Width           =   5295
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Lithology : "
      Height          =   375
      Left            =   120
      TabIndex        =   5
      Top             =   240
      Width           =   975
   End
End
Attribute VB_Name = "frmLithDesc"
Attribute VB_Creatable = False
Attribute VB_Exposed = False
Option Explicit



Private Sub btnOK_Click()
    Hide
End Sub


Private Sub Form_QueryUnload(Cancel As Integer, unloadmode As Integer)

    ' Block the user's cancel
    
    If (unloadmode = vbFormControlMenu) Then
        Cancel = StandardCancelHandler
    End If


End Sub

