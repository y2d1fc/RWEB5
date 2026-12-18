VERSION 5.00
Begin VB.Form frmDlgSelectUser 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Select User"
   ClientHeight    =   2250
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   4680
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   HelpContextID   =   103
   Icon            =   "frmDlgSelectUser.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2250
   ScaleWidth      =   4680
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.ComboBox cboUsers 
      Height          =   315
      Left            =   300
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   780
      Width           =   4065
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "OK"
      Default         =   -1  'True
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   2340
      TabIndex        =   1
      Top             =   1740
      Width           =   1065
   End
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   3495
      TabIndex        =   2
      Top             =   1740
      Width           =   1065
   End
   Begin VB.Label Label1 
      Caption         =   "Please select the new owner:"
      Height          =   255
      Left            =   330
      TabIndex        =   3
      Top             =   420
      Width           =   3975
   End
End
Attribute VB_Name = "frmDlgSelectUser"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public SelectedUser As clsLogin
Public IsCancel As Boolean
Private mobjUsers As clsLoginCol
Private mobjExceptionalUser As clsLogin

Public Sub Init(ByRef Users As clsLoginCol, Optional ByRef ExceptionalUser As clsLogin = Nothing)
    
    Set mobjUsers = Users
    Set mobjExceptionalUser = ExceptionalUser
    
End Sub

Private Sub Form_Load()
    
    IsCancel = True
    
    'Populate user combo box
    Dim objUser As clsLogin, blnAdd As Boolean
    cboUsers.Clear
    For Each objUser In mobjUsers
        blnAdd = True
        If Not mobjExceptionalUser Is Nothing Then
            If objUser.UserID = mobjExceptionalUser.UserID Or objUser.SecurityLevel.SecurityLevel = General Or objUser.SecurityLevel.SecurityLevel = Admin Then
                blnAdd = False
            End If
        End If
        If blnAdd Then
            cboUsers.AddItem objUser.User
        End If
    Next objUser
    
    If cboUsers.ListCount > 0 Then
        cboUsers.ListIndex = 0
    End If
    
End Sub

Private Sub cmdOK_Click()
    
    'Set selected user and unload
    IsCancel = False
    Set SelectedUser = mobjUsers.GetUserByName(cboUsers.Text)
    Unload Me
    
End Sub

Private Sub cmdCancel_Click()
    Unload Me
End Sub




