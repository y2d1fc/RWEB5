VERSION 5.00
Object = "{00028CDA-0000-0000-0000-000000000046}#6.0#0"; "tdbg6.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmDlgUser 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "User"
   ClientHeight    =   5400
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   5670
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmDlgUser.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5400
   ScaleWidth      =   5670
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame fraAdvanced 
      Height          =   4185
      Left            =   210
      TabIndex        =   15
      Top             =   510
      Width           =   5235
      Begin VB.CommandButton cmdRemove 
         Caption         =   "&Remove"
         Height          =   360
         Left            =   1320
         TabIndex        =   19
         Top             =   3630
         Width           =   1065
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "&Add..."
         Height          =   360
         Left            =   150
         TabIndex        =   18
         Top             =   3630
         Width           =   1065
      End
      Begin TrueDBGrid60.TDBGrid tdgADUsers 
         Height          =   2925
         Left            =   150
         OleObjectBlob   =   "frmDlgUser.frx":000C
         TabIndex        =   16
         Top             =   510
         Width           =   4905
      End
      Begin VB.Label Label2 
         Caption         =   "Active Directory Accounts:"
         Height          =   225
         Left            =   150
         TabIndex        =   17
         Top             =   210
         Width           =   2235
      End
   End
   Begin VB.Frame fraGeneral 
      Height          =   4185
      Left            =   210
      TabIndex        =   9
      Top             =   510
      Width           =   5235
      Begin VB.TextBox txtDateCreated 
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
         Height          =   285
         IMEMode         =   3  'DISABLE
         Left            =   1770
         Locked          =   -1  'True
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   1440
         Width           =   3285
      End
      Begin VB.TextBox txtPassword2 
         Height          =   285
         IMEMode         =   3  'DISABLE
         Left            =   1770
         MaxLength       =   8
         PasswordChar    =   "*"
         TabIndex        =   5
         Top             =   2670
         Width           =   3285
      End
      Begin VB.TextBox txtRemark 
         Height          =   285
         Left            =   1770
         MaxLength       =   50
         TabIndex        =   2
         Top             =   1050
         Width           =   3285
      End
      Begin VB.ComboBox cboLevel 
         Height          =   315
         Left            =   1770
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   690
         Width           =   3285
      End
      Begin VB.TextBox txtPassword 
         Height          =   285
         IMEMode         =   3  'DISABLE
         Left            =   1770
         MaxLength       =   8
         PasswordChar    =   "*"
         TabIndex        =   4
         Top             =   2340
         Width           =   3285
      End
      Begin VB.TextBox txtUserName 
         Height          =   285
         Left            =   1770
         MaxLength       =   16
         TabIndex        =   0
         Top             =   360
         Width           =   3285
      End
      Begin VB.Label Label1 
         Caption         =   "Date Created:"
         Height          =   225
         Index           =   5
         Left            =   120
         TabIndex        =   20
         Top             =   1440
         Width           =   1485
      End
      Begin VB.Line Line1 
         BorderColor     =   &H00808080&
         BorderStyle     =   6  'Inside Solid
         Index           =   1
         X1              =   120
         X2              =   5070
         Y1              =   2100
         Y2              =   2100
      End
      Begin VB.Label Label1 
         Caption         =   "Confirm Password:"
         Height          =   225
         Index           =   4
         Left            =   120
         TabIndex        =   14
         Top             =   2700
         Width           =   1485
      End
      Begin VB.Label Label1 
         Caption         =   "Description:"
         Height          =   225
         Index           =   3
         Left            =   120
         TabIndex        =   13
         Top             =   1080
         Width           =   1485
      End
      Begin VB.Label Label1 
         Caption         =   "Level:"
         Height          =   225
         Index           =   2
         Left            =   120
         TabIndex        =   12
         Top             =   720
         Width           =   1485
      End
      Begin VB.Label Label1 
         Caption         =   "Password:"
         Height          =   225
         Index           =   1
         Left            =   120
         TabIndex        =   11
         Top             =   2370
         Width           =   1485
      End
      Begin VB.Label Label1 
         Caption         =   "User Name:"
         Height          =   225
         Index           =   0
         Left            =   120
         TabIndex        =   10
         Top             =   390
         Width           =   1485
      End
      Begin VB.Line Line1 
         BorderColor     =   &H00FFFFFF&
         BorderWidth     =   2
         Index           =   0
         X1              =   165
         X2              =   5070
         Y1              =   2115
         Y2              =   2100
      End
   End
   Begin MSComctlLib.TabStrip tabMain 
      Height          =   4755
      Left            =   90
      TabIndex        =   8
      Top             =   90
      Width           =   5505
      _ExtentX        =   9710
      _ExtentY        =   8387
      TabWidthStyle   =   2
      TabFixedWidth   =   1764
      TabMinWidth     =   1235
      _Version        =   393216
      BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
         NumTabs         =   2
         BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "General"
            Key             =   "General"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab2 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Advanced"
            Key             =   "Advanced"
            ImageVarType    =   2
         EndProperty
      EndProperty
   End
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "&Cancel"
      Height          =   360
      Left            =   4335
      TabIndex        =   7
      Top             =   4950
      Width           =   1245
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      Height          =   360
      Left            =   2970
      TabIndex        =   6
      Top             =   4950
      Width           =   1245
   End
End
Attribute VB_Name = "frmDlgUser"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private objLevels As clsSecurityLevelCol
Private mobjUser As clsLogin
Private mblnIsCancel As Boolean
'

Private Sub Form_Initialize()
    
    Set objLevels = New clsSecurityLevelCol
    
End Sub

Public Property Get IsCancel() As Boolean
    IsCancel = mblnIsCancel
End Property

Public Sub Init(ByRef User As clsLogin)
    
    Set mobjUser = User
    If mobjUser.User <> "" Then
        Caption = "Properties of " + User.User
        txtUserName.Locked = True
    Else
        Caption = "New User"
        txtUserName.Locked = False
    End If
    
End Sub

Private Sub cmdCancel_Click()
    
    mblnIsCancel = True
    Unload Me
    
End Sub

Private Sub cmdOK_Click()
    
    On Error GoTo ErrorHandler
    
    If Not IsInputValid Then
        Exit Sub
    End If
    
    GetUserInfo
    
    Dim objSecurityManager As clsSecurityManager
    Set objSecurityManager = New clsSecurityManager
    objSecurityManager.SaveOrUpdateUser mobjUser
    
    Unload Me
    
    Exit Sub
    
ErrorHandler:
    
    MsgBox Err.Description, vbExclamation
    
End Sub

Private Sub Form_Load()
    
    PopulateSecurityLevel
    ShowUserInfo
    
End Sub

Private Sub ShowUserInfo()
    
    txtUserName.Text = mobjUser.User
    If Not mobjUser.SecurityLevel Is Nothing Then
        UIHelper.SelectComboBoxMemberByText cboLevel, mobjUser.SecurityLevel.LevelName
    End If
    txtRemark.Text = mobjUser.Remarks
    txtDateCreated.Text = FormatDateTime(mobjUser.DateCreated, vbLongDate)
    txtPassword.Text = mobjUser.Password
    txtPassword2.Text = mobjUser.Password
    ShowActiveDirectoryUsers mobjUser.ActiveDirectoryUser
    
End Sub

Private Sub GetUserInfo()
    
    mobjUser.User = txtUserName.Text
    mobjUser.SecurityLevel = objLevels.Item(cboLevel.Text)
    mobjUser.Remarks = txtRemark.Text
    mobjUser.Password = txtPassword.Text
    
End Sub

'TODO: display active directories users
Private Sub ShowActiveDirectoryUsers(ByRef ActiveDirectoryUsers As clsADUserCol)
    
    Dim objADUser As clsAddUser
    For Each objADUser In mobjUser.ActiveDirectoryUser
        
    Next objADUser
    
End Sub

Private Sub PopulateSecurityLevel()
    
    Dim objLevel As clsSecurityLevel
    For Each objLevel In objLevels
        cboLevel.AddItem objLevel.LevelName
    Next objLevel
    
End Sub

Private Function IsInputValid() As Boolean
    
    IsInputValid = False
    
    If Trim$(txtUserName.Text) = "" Then
        MsgBox "Please enter user name.", vbExclamation
        txtUserName.SetFocus
        Exit Function
    End If
    
    If cboLevel.ListIndex = -1 Then
        MsgBox "Please enter security level for this user.", vbExclamation
        cboLevel.SetFocus
        Exit Function
    End If
    
    If Trim$(txtPassword.Text) = "" Then
        MsgBox "Please enter password.", vbExclamation
        txtPassword.SetFocus
        Exit Function
    End If
    
    If Trim$(txtPassword.Text) <> Trim$(txtPassword2.Text) Then
        MsgBox "The password was not correctly confirmed. Please ensure that the password and confirmation match exactly.", vbExclamation
        txtPassword.SetFocus
        Exit Function
    End If
    
    IsInputValid = True
    
End Function

Private Sub tabMain_Click()
    
    fraGeneral.Visible = (tabMain.SelectedItem.Key = "General")
    fraAdvanced.Visible = (tabMain.SelectedItem.Key = "Advanced")
    
End Sub
