VERSION 5.00
Begin VB.Form frmSecurityTest 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Utility"
   ClientHeight    =   3195
   ClientLeft      =   5220
   ClientTop       =   5625
   ClientWidth     =   2820
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmSecurityTest.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3195
   ScaleWidth      =   2820
   Begin VB.CommandButton cmdUpgrade 
      Caption         =   "&Upgrade Database"
      Height          =   405
      Left            =   510
      TabIndex        =   4
      Top             =   390
      Width           =   1815
   End
   Begin VB.CommandButton cmdRollback 
      Caption         =   "&Rollback DB Changes"
      Height          =   405
      Left            =   510
      TabIndex        =   3
      Top             =   870
      Width           =   1815
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "E&xit"
      Height          =   405
      Left            =   510
      TabIndex        =   2
      Top             =   2370
      Width           =   1815
   End
   Begin VB.CommandButton cmdWellSecurity 
      Caption         =   "Show Well &Security"
      Height          =   405
      Left            =   510
      TabIndex        =   1
      Top             =   1830
      Width           =   1815
   End
   Begin VB.CommandButton cmdLogin 
      Caption         =   "Show &Login Window"
      Height          =   405
      Left            =   510
      TabIndex        =   0
      Top             =   1350
      Width           =   1815
   End
End
Attribute VB_Name = "frmSecurityTest"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdExit_Click()
    Unload Me
End Sub

Private Sub cmdLogin_Click()
    
    On Error GoTo ErrorHandler
    
    Dim objUser As clsLogin
    Set objUser = objFacade.Login
    
    If Not objUser Is Nothing Then
        MsgBox "Login succeeded as " + objUser.User, vbInformation
    End If
    
    Exit Sub
    
ErrorHandler:
    
    If Err.Description = "User login data is corrupted." Then
        MsgBox "Security Exception: " & vbNewLine & _
            "The security settings for user account have been modified by a third party. R-WEB will now close.", _
            vbCritical + vbOKOnly
        End
    Else
        MsgBox Err.Description, vbExclamation
    End If
    
'
'    Dim objUser As clsLogin
'    Set objUser = New clsLogin
'    objUser.Login
'
'    If objUser.LoginSucceeded Then
'        MsgBox "Login succeeded as " + objUser.User, vbInformation
'    Else
'        MsgBox objUser.ErrorMsg
'    End If
    
End Sub

Private Sub cmdRollback_Click()

    On Error GoTo ErrorHandler
    
    UpdateDB.RollbackDatabase ConnectionString
    cmdLogin.Enabled = False
    cmdWellSecurity.Enabled = False
    cmdRollback.Enabled = False
    
    MsgBox "Your database has been restored to it's original state and application will be closed.", vbInformation
    Unload Me
    
    Exit Sub
    
ErrorHandler:
    
    MsgBox Err.Description, vbExclamation
    
End Sub

Private Sub cmdUpgrade_Click()
        
    On Error GoTo ErrorHandler
    
    MousePointer = vbHourglass
    UpdateDB.Update ConnectionString
    MsgBox "Database has been upgraded.", vbInformation
    ManageButtons
    MousePointer = vbDefault
    
    Exit Sub
    
ErrorHandler:
    
    MousePointer = vbDefault
    MsgBox Err.Description, vbExclamation
    
End Sub

Private Sub cmdWellSecurity_Click()
    
    On Error GoTo ErrorHandler
    
    objFacade.ShowWellSecurityDialog
    
    Exit Sub
    
ErrorHandler:
    
    MsgBox Err.Description, vbCritical
    
End Sub

Private Sub Form_Load()
    
    ManageButtons
    
End Sub

Private Sub ManageButtons()
    
    Dim blnNeedUpgrade As Boolean
    blnNeedUpgrade = UpdateDB.IsNeedUpdate(ConnectionString)
    cmdUpgrade.Enabled = blnNeedUpgrade
    cmdRollback.Enabled = Not blnNeedUpgrade
    cmdLogin.Enabled = Not blnNeedUpgrade
    cmdWellSecurity.Enabled = Not blnNeedUpgrade
    
End Sub
