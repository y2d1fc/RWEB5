VERSION 4.00
Begin VB.Form frmAbbrAE 
   Caption         =   "Add / Edit Abbreviation"
   ClientHeight    =   2655
   ClientLeft      =   1410
   ClientTop       =   3645
   ClientWidth     =   6870
   ControlBox      =   0   'False
   Height          =   3060
   Left            =   1350
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   NegotiateMenus  =   0   'False
   ScaleHeight     =   2655
   ScaleWidth      =   6870
   ShowInTaskbar   =   0   'False
   Top             =   3300
   Width           =   6990
   Begin VB.CommandButton btnOK 
      Caption         =   "OK"
      Height          =   375
      Left            =   5400
      TabIndex        =   7
      Top             =   1920
      Width           =   1095
   End
   Begin VB.CommandButton btnCancel 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   5400
      TabIndex        =   6
      Top             =   1920
      Width           =   1095
   End
   Begin VB.CommandButton btnAddAbb 
      Caption         =   "Add"
      Height          =   375
      Left            =   5400
      TabIndex        =   5
      Top             =   1440
      Width           =   1095
   End
   Begin VB.TextBox txtExpansion 
      Height          =   375
      Left            =   2400
      TabIndex        =   2
      Top             =   1440
      Width           =   2415
   End
   Begin VB.Frame Frame1 
      Caption         =   "Abbreviations"
      Height          =   2055
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   4815
      Begin VB.TextBox txtShortcut 
         Height          =   375
         Left            =   2160
         TabIndex        =   1
         Top             =   480
         Width           =   2415
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Expansion Text"
         Height          =   375
         Left            =   120
         TabIndex        =   4
         Top             =   1200
         Width           =   1935
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Short Cut Text"
         Height          =   375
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
Option Explicit

Dim isadd As Boolean
Dim iActionX As Integer


' Public
' Return value = {OK,CANCEL}
Public RetVal As Integer

' Casing information
Public sShortcut As String
Public sExpansion As String



Private Sub btnAddAbb_Click()


    sShortcut = Trim(txtShortcut.Text)
    sExpansion = Trim(txtExpansion.Text)
    RetVal = OK
    Hide
End Sub


Private Sub btnCancel_Click()
    
    RetVal = Cancel
    Hide
End Sub

Private Sub Form_Activate()
    txtShortcut.SetFocus
End Sub

Private Sub Form_Load()

End Sub



Public Sub InitialiseAdd()

    RetVal = OK
    isadd = True
    btnOK.Enable = False
    btnOK.Visible = False
    btnAddAbb.Enable = True
    btnAddAbb.Visible = True
    btnAddAbb.Caption = "Add"
    frmAbbrAE.Caption = "Add Abbreviation"
    txtShortcut.Text = ""
    txtExpansion.Text = ""
    Centre Me
End Sub
