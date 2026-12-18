VERSION 5.00
Begin VB.Form frmDlgADUser 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Windows Account"
   ClientHeight    =   1800
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   4560
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   HelpContextID   =   102
   Icon            =   "frmDlgADUser.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1800
   ScaleWidth      =   4560
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   360
      Left            =   3285
      TabIndex        =   5
      Top             =   1230
      Width           =   1065
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   360
      Left            =   2130
      TabIndex        =   4
      Top             =   1230
      Width           =   1065
   End
   Begin VB.TextBox txtUserName 
      Height          =   285
      Left            =   1980
      TabIndex        =   0
      Top             =   390
      Width           =   2355
   End
   Begin VB.TextBox txtDomain 
      Height          =   285
      Left            =   1980
      TabIndex        =   1
      Top             =   720
      Width           =   2355
   End
   Begin VB.Label Label2 
      Caption         =   "User Name:"
      Height          =   255
      Left            =   210
      TabIndex        =   3
      Top             =   420
      Width           =   1635
   End
   Begin VB.Label Label1 
      Caption         =   "Domain:"
      Height          =   255
      Left            =   210
      TabIndex        =   2
      Top             =   750
      Width           =   1635
   End
End
Attribute VB_Name = "frmDlgADUser"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mblnIsCancel As Boolean
Private objUser As clsADUser
'

Private Sub Form_Initialize()
    Set objUser = New clsADUser
End Sub

Public Property Get IsCancel() As Boolean
    IsCancel = mblnIsCancel
End Property

Public Property Get User() As clsADUser
    Set User = objUser
End Property

Private Sub cmdCancel_Click()
    
    mblnIsCancel = True
    Unload Me
    
End Sub

Private Function IsInputValid() As Boolean
    
    IsInputValid = False
    
    If Trim$(txtDomain.Text) = "" Then
        MsgBox "Please enter a domain name.", vbExclamation
        txtDomain.SetFocus
        Exit Function
    End If
    
    If Trim$(txtUserName.Text) = "" Then
        MsgBox "Please enter a user name.", vbExclamation
        txtUserName.SetFocus
        Exit Function
    End If
    
    IsInputValid = True
    
End Function

Private Sub cmdOK_Click()
        
    On Error GoTo ErrorHandler
    
    If Not IsInputValid Then
        Exit Sub
    End If
        
    objUser.UserName = Trim$(txtUserName.Text)
    objUser.PDC = Trim$(txtDomain.Text)
    mblnIsCancel = False
    Unload Me
    
    Exit Sub
    
ErrorHandler:
    
    MsgBox Err.Description, vbExclamation
    
End Sub

Private Sub Form_Load()

    mblnIsCancel = True
    txtUserName.Text = ActiveDirectoryLib.GetCurrentUser
    txtDomain.Text = ActiveDirectoryLib.GetCurrentDomain
    
End Sub

Private Sub txtDomain_GotFocus()
    UIHelper.HilightTextBox txtDomain
End Sub

Private Sub txtUserName_GotFocus()
    UIHelper.HilightTextBox txtUserName
End Sub
