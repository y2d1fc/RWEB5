VERSION 5.00
Begin VB.Form frmGeol_Security 
   Caption         =   "test Geol_Security"
   ClientHeight    =   5250
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4035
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
   ScaleHeight     =   5250
   ScaleWidth      =   4035
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdEncryptAllPwd 
      Caption         =   "Encrypt all password"
      Height          =   372
      Left            =   6840
      TabIndex        =   24
      Top             =   4680
      Width           =   2115
   End
   Begin VB.CommandButton cmdUserList 
      Caption         =   "User List..."
      Height          =   372
      Left            =   5010
      TabIndex        =   23
      Top             =   4710
      Width           =   1572
   End
   Begin VB.TextBox txtComment 
      Height          =   315
      IMEMode         =   3  'DISABLE
      Left            =   6960
      TabIndex        =   22
      Top             =   1290
      Width           =   2145
   End
   Begin VB.TextBox txtPassword 
      Height          =   315
      IMEMode         =   3  'DISABLE
      Left            =   6960
      PasswordChar    =   "*"
      TabIndex        =   19
      Top             =   570
      Width           =   2145
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "&Save"
      Height          =   372
      Left            =   5040
      TabIndex        =   18
      Top             =   4230
      Width           =   1572
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "+"
      Height          =   315
      Left            =   5040
      TabIndex        =   17
      Top             =   2460
      Width           =   615
   End
   Begin VB.ListBox lstADUsers 
      Height          =   1230
      Left            =   5040
      TabIndex        =   16
      Top             =   2850
      Width           =   4125
   End
   Begin VB.ComboBox cboLevel 
      Height          =   315
      ItemData        =   "frmGeol_Security.frx":0000
      Left            =   6960
      List            =   "frmGeol_Security.frx":0010
      TabIndex        =   12
      Top             =   930
      Width           =   2145
   End
   Begin VB.TextBox txtADUser 
      Height          =   315
      Left            =   6960
      TabIndex        =   11
      Top             =   2070
      Width           =   2145
   End
   Begin VB.TextBox txtUserName 
      Height          =   315
      Left            =   6960
      TabIndex        =   10
      Top             =   210
      Width           =   2145
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Default Access..."
      Height          =   390
      Left            =   960
      TabIndex        =   9
      Top             =   3000
      Width           =   1575
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Special Test"
      Height          =   390
      Left            =   960
      TabIndex        =   8
      Top             =   2490
      Width           =   1575
   End
   Begin VB.TextBox txtPwd2 
      Height          =   345
      Left            =   1935
      TabIndex        =   7
      Text            =   "PASSWORD"
      Top             =   4665
      Width           =   1710
   End
   Begin VB.TextBox txtPwd1 
      Height          =   345
      Left            =   1935
      TabIndex        =   6
      Text            =   "PASSWORD"
      Top             =   4230
      Width           =   1710
   End
   Begin VB.CommandButton cmdDecrypt 
      Caption         =   "Decrypt Test"
      Height          =   375
      Left            =   210
      TabIndex        =   5
      Top             =   4665
      Width           =   1545
   End
   Begin VB.CommandButton cmdEncrypt 
      Caption         =   "Encrypt Test"
      Height          =   375
      Left            =   210
      TabIndex        =   4
      Top             =   4200
      Width           =   1545
   End
   Begin VB.CommandButton cmdWellSecurity 
      Caption         =   "Well Security"
      Enabled         =   0   'False
      Height          =   372
      Left            =   960
      TabIndex        =   3
      Top             =   2040
      Width           =   1572
   End
   Begin VB.CommandButton cmdAddUser 
      Caption         =   "Add User"
      Enabled         =   0   'False
      Height          =   372
      Left            =   960
      TabIndex        =   1
      Top             =   1440
      Width           =   1572
   End
   Begin VB.CommandButton cmdLogin 
      Caption         =   "Login"
      Height          =   372
      Left            =   960
      TabIndex        =   0
      Top             =   840
      Width           =   1572
   End
   Begin VB.Label Label6 
      Caption         =   "Comment:"
      Height          =   225
      Left            =   5070
      TabIndex        =   21
      Top             =   1350
      Width           =   1785
   End
   Begin VB.Label Label5 
      Caption         =   "Password:"
      Height          =   225
      Left            =   5070
      TabIndex        =   20
      Top             =   600
      Width           =   1785
   End
   Begin VB.Label Label4 
      Caption         =   "AD Users:"
      Height          =   225
      Left            =   5070
      TabIndex        =   15
      Top             =   2130
      Width           =   1785
   End
   Begin VB.Label Label3 
      Caption         =   "Level:"
      Height          =   225
      Left            =   5070
      TabIndex        =   14
      Top             =   960
      Width           =   1785
   End
   Begin VB.Label Label2 
      Caption         =   "User Name:"
      Height          =   225
      Left            =   5070
      TabIndex        =   13
      Top             =   240
      Width           =   1785
   End
   Begin VB.Line Line1 
      X1              =   135
      X2              =   3600
      Y1              =   3975
      Y2              =   3975
   End
   Begin VB.Label Label1 
      Caption         =   "Login first before testing other functions..."
      Height          =   375
      Left            =   240
      TabIndex        =   2
      Top             =   240
      Width           =   3375
   End
End
Attribute VB_Name = "frmGeol_Security"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim cnn As ADODB.Connection
Dim UserLevel As Integer

Private Const ConnectionString As String = "Provider=SQLOLEDB.1;Integrated Security=SSPI;" _
        & "Persist Security Info=false;User ID=sa;pwd=casper;Initial Catalog=RWEB;" _
        & "Data Source=(local)"
Private Const DefaultWell As String = "{EB7773D2-B17D-11D5-A285-000039DC3080}"
'


Private Sub cmdAddUser_Click()
  Dim objAddUser As clsAddUser
  
  Set objAddUser = New clsAddUser
  objAddUser.ConnectionString = cnn.ConnectionString
  objAddUser.UserLevel = UserLevel
  objAddUser.AddUser
  
  If objAddUser.ErrorNumber <> 0 Then
    MsgBox "result from adduser: " & objAddUser.ErrorMsg
  End If
  
  Set objAddUser = Nothing
  
End Sub

Private Sub cmdDecrypt_Click()
Dim objEncrypt As New clsEncryption

    'MsgBox objEncrypt.Decrypt("373531393436")
    Debug.Print objEncrypt.DecryptBit("{93597951-2BB0-462A-856D-CADA11E148B7}", "READ", "414139373139")
    Debug.Print "Decrypting... " & txtPwd2.Text & " --> " & objEncrypt.EncryptDecryptSameSize(txtPwd2.Text)
    txtPwd1.Text = objEncrypt.EncryptDecryptSameSize(txtPwd2.Text)
End Sub

Private Sub cmdEncrypt_Click()
    Dim objEncrypt As New clsEncryption
    '6E224CC4-765E-49A5-8EA4-04C75EACAE59
    '6......4.........5.........7.......9
    '64579
    'MsgBox objEncrypt.Encrypt("645791")
    Debug.Print objEncrypt.EncryptBit("{93597951-2BB0-462A-856D-CADA11E148B7}", 1, "READ")
    Debug.Print "Encrypting... " & txtPwd1.Text & " --> " & objEncrypt.EncryptDecryptSameSize(txtPwd1.Text)
    txtPwd2.Text = objEncrypt.EncryptDecryptSameSize(txtPwd1.Text)
End Sub

Private Sub cmdEncryptAllPwd_Click()
    
    Dim obj As clsSecurityFacade
    Set obj = New clsSecurityFacade
    obj.Init ConnectionString, DefaultWell
    'obj.EncryptAllPassword
    
End Sub

Private Sub cmdLogin_Click()
  Dim lg As New clsLogin
  
  Set cnn = New ADODB.Connection
  cnn.ConnectionString = ConnectionString
    'cnn.ConnectionString = "Provider=sqloledb;Data Source=(local);Initial Catalog=RWEB5;User Id=sa;Password=sa;"
    
  lg.ConnectionString = cnn.ConnectionString
  lg.User = "Administrator"
  lg.Login
  cnn.Open
  cnn.Close
  
  If lg.LoginSucceeded Then
  '  MsgBox lg.User & Chr(13) & lg.UserLevel, vbOKOnly, "Login Result"
     UserLevel = lg.UserLevel
     Me.cmdAddUser.Enabled = True
     Me.cmdWellSecurity.Enabled = True
  Else
    MsgBox lg.ErrorMsg, vbOKOnly, "Login Result"
  End If
  
  Set lg = Nothing
  
End Sub



Private Sub cmdSave_Click()
    
    Dim objSec As clsSecurityFacade
    Set objSec = New clsSecurityFacade
    objSec.Init "Provider=SQLOLEDB.1;Integrated Security=SSPI;" _
        & "Persist Security Info=false;User ID=sa;pwd=casper;Initial Catalog=RWEB;" _
        & "Data Source=(local)", "{EB7773D2-B17D-11D5-A285-000039DC3080}"
    Dim objMngr As clsSecurityManager
    'Set objMngr = New clsSecurityManager
    
    Dim objUser As clsLogin
    Set objUser = New clsLogin
    objUser.User = txtUserName.Text
    objUser.Password = txtPassword.Text
    objUser.Remarks = txtComment.Text
    
    Dim objLevels As clsSecurityLevelCol
    Set objLevels = New clsSecurityLevelCol
    Dim objLevel As clsSecurityLevel
    Set objLevel = objLevels.Item(cboLevel.Text)
    
    objUser.SecurityLevel = objLevel
    
    objMngr.SaveUser objUser
    
End Sub

Private Sub cmdUserList_Click()
    
'    Dim obj As clsSecurityFacade
'    Set obj = New clsSecurityFacade
'    obj.Init ConnectionString, DefaultWell
'    obj.ShowUserList
    
End Sub

Private Sub cmdWellSecurity_Click()
Dim WS As clsWellSecurity
    
    'set the actual WellSecurity object to an instance
    Set WS = New clsWellSecurity
     
     'initialize the WellSecurity object
    WS.ConnectionString = cnn.ConnectionString
    WS.UserLevel = UserLevel
    
    'Display the Well Security form with users and treeview
    WS.WellSecurity
    
    'Check for any errors and display them
    If WS.ErrorNumber <> 0 Then
       MsgBox "Error number: " & WS.ErrorNumber & vbCrLf & WS.ErrorMsg, , Me.Name & ".btnWellSecurity"
    End If
    
    
    Set WS = Nothing

End Sub

Private Sub Command1_Click()
'Dim objMU As New clsModuleUser
'Dim blnResult As Boolean
'
'    'User GUID does not exist! (For test purpose)
'    objMU.OpenModuleSecuritySettings "{77020A66-1DD5-11DB-8AF6-B622A1EF5492}", "{E31D8F12-0A64-4E75-9EA1-8A7A801BAF3E}", cnn.ConnectionString
'
'    blnResult = objMU.GetStatusByID("{B2C14E76-486A-47BD-A5D7-40961A551D1C}", "READ")
'
'    objMU.CloseModuleSecuritySettings
End Sub

Private Sub Command2_Click()
        
    Dim obj As clsSecurityFacade
    Set obj = New clsSecurityFacade
    obj.Init "Provider=SQLOLEDB.1;Integrated Security=SSPI;" _
        & "Persist Security Info=false;User ID=sa;pwd=casper;Initial Catalog=RWEB;" _
        & "Data Source=(local)", "{EB7773D2-B17D-11D5-A285-000039DC3080}"
    obj.ShowWellSecurityDialog
    
End Sub
