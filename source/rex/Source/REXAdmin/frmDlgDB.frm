VERSION 5.00
Begin VB.Form frmDlgDB 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Logon to REX Admin"
   ClientHeight    =   4530
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5220
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmDlgDB.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4530
   ScaleWidth      =   5220
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   3885
      Left            =   60
      TabIndex        =   7
      Top             =   0
      Width           =   5085
      Begin VB.TextBox txtRWebPassword 
         Height          =   315
         IMEMode         =   3  'DISABLE
         Left            =   2070
         PasswordChar    =   "*"
         TabIndex        =   16
         Text            =   "admin"
         Top             =   3060
         Width           =   2835
      End
      Begin VB.TextBox txtRWebUser 
         Height          =   315
         IMEMode         =   3  'DISABLE
         Left            =   2070
         TabIndex        =   14
         Text            =   "administrator"
         Top             =   2700
         Width           =   2835
      End
      Begin VB.ComboBox cboRWebDB 
         Height          =   315
         Left            =   2070
         TabIndex        =   12
         Top             =   1980
         Width           =   2835
      End
      Begin VB.ComboBox cboServer 
         Height          =   315
         Left            =   2070
         TabIndex        =   1
         Top             =   540
         Width           =   2835
      End
      Begin VB.TextBox txtUserID 
         Height          =   315
         Left            =   2070
         TabIndex        =   3
         Top             =   1260
         Width           =   2835
      End
      Begin VB.TextBox txtPassword 
         Height          =   315
         IMEMode         =   3  'DISABLE
         Left            =   2070
         PasswordChar    =   "*"
         TabIndex        =   4
         Top             =   1620
         Width           =   2835
      End
      Begin VB.CheckBox chkNTAuthentication 
         Caption         =   "Use Windows NT authentication"
         Height          =   255
         Left            =   2100
         TabIndex        =   2
         Top             =   930
         Width           =   2805
      End
      Begin VB.ComboBox cboQueryDB 
         Height          =   315
         Left            =   2070
         TabIndex        =   5
         Top             =   2340
         Width           =   2835
      End
      Begin VB.Label Label1 
         Caption         =   "R-Web Password:"
         Height          =   255
         Index           =   7
         Left            =   180
         TabIndex        =   17
         Top             =   3090
         Width           =   1845
      End
      Begin VB.Label Label1 
         Caption         =   "R-Web User Name:"
         Height          =   255
         Index           =   6
         Left            =   180
         TabIndex        =   15
         Top             =   2730
         Width           =   1845
      End
      Begin VB.Label Label1 
         Caption         =   "R-Web Database:"
         Height          =   255
         Index           =   4
         Left            =   180
         TabIndex        =   13
         Top             =   2040
         Width           =   1845
      End
      Begin VB.Label Label1 
         Caption         =   "SQL Server Name:"
         Height          =   255
         Index           =   0
         Left            =   180
         TabIndex        =   11
         Top             =   570
         Width           =   1845
      End
      Begin VB.Label Label1 
         Caption         =   "User ID:"
         Height          =   255
         Index           =   1
         Left            =   180
         TabIndex        =   10
         Top             =   1290
         Width           =   1845
      End
      Begin VB.Label Label1 
         Caption         =   "Password:"
         Height          =   255
         Index           =   2
         Left            =   180
         TabIndex        =   9
         Top             =   1650
         Width           =   1845
      End
      Begin VB.Label Label1 
         Caption         =   "R-Web Query Database:"
         Height          =   255
         Index           =   3
         Left            =   180
         TabIndex        =   8
         Top             =   2400
         Width           =   1845
      End
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      Height          =   345
      Left            =   2640
      TabIndex        =   0
      Top             =   4050
      Width           =   1185
   End
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "&Cancel"
      Height          =   345
      Left            =   3930
      TabIndex        =   6
      Top             =   4050
      Width           =   1185
   End
End
Attribute VB_Name = "frmDlgDB"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const FILE_NAME_INF As String = "RWebQry.inf"

Private SQLServer As sqldmo.SQLServer
Private mvarIsCancel As Boolean
Private adrWell As ADODB.Recordset
Private strPathAndFileNameForInf As String

Public Property Get IsCancel() As Boolean
    IsCancel = mvarIsCancel
End Property

Private Sub PopulateDatabase()
    
    On Error GoTo ErrorHandler
        
    cboQueryDB.Clear
    
    If Trim$(cboServer.Text) = "" Then
        Exit Sub
    End If
    
    If chkNTAuthentication.Value <> vbChecked Then
        If Trim$(txtUserID.Text) = "" Then
            Exit Sub
        End If
    End If
    
    Set SQLServer = New sqldmo.SQLServer
    SQLServer.LoginTimeout = 10
    
    MousePointer = vbHourglass
    
    If chkNTAuthentication.Value = vbChecked Then
        ' integrated NT security
        SQLServer.LoginSecure = True
        SQLServer.Connect cboServer.Text
    Else
        ' SQL Server security
        SQLServer.Connect cboServer.Text, Trim$(txtUserID.Text), Trim$(txtPassword.Text)
    End If
            
    DBCollectionToComboBox cboQueryDB
    DBCollectionToComboBox cboRWebDB

    MousePointer = vbDefault
    
    Exit Sub
    
ErrorHandler:
    
    MousePointer = vbDefault
    MsgBox Err.Description, vbExclamation, MESSAGE_BOX_CAPTION
    
End Sub

Private Sub DBCollectionToComboBox(ByRef ComboBox As ComboBox)
    
    Dim db As sqldmo.Database
    ComboBox.Clear
    For Each db In SQLServer.Databases
        If Not db.SystemObject Then
            ComboBox.AddItem db.Name
        End If
    Next

End Sub

Private Sub cboServer_LostFocus()
    PopulateDatabase
End Sub

Private Sub chkNTAuthentication_Click()
    
    If chkNTAuthentication.Value = vbChecked Then
        
        txtUserID.Enabled = False
        txtPassword.Enabled = False
        
        txtUserID.BackColor = vbButtonFace
        txtPassword.BackColor = vbButtonFace
                
    Else
    
        txtUserID.Enabled = True
        txtPassword.Enabled = True
        
        txtUserID.BackColor = vbWindowBackground
        txtPassword.BackColor = vbWindowBackground
        
    End If
    
    PopulateDatabase
    
End Sub

Private Sub PopulateServer()
    
    Dim i As Integer
    Dim oNames As sqldmo.NameList, oSQLApp As sqldmo.Application
    
    Set oSQLApp = New sqldmo.Application
    Set oNames = oSQLApp.ListAvailableSQLServers()
    
    cboServer.Clear
    For i = 1 To oNames.Count
        cboServer.AddItem oNames.Item(i)
    Next i
    
    Set oSQLApp = Nothing
    Set oNames = Nothing
    
End Sub

Private Function BuildRWebConnectionString()

    If chkNTAuthentication.Value = vbChecked Then
        BuildRWebConnectionString = "Provider=SQLOLEDB;" & _
                                    "Data Source=" & cboServer.Text & ";" & _
                                    "Initial Catalog=" & cboRWebDB.Text & ";" & _
                                    "Integrated Security=SSPI"
    Else
        BuildRWebConnectionString = "Provider=SQLOLEDB;" & _
                                    "Data Source=" & cboServer.Text & ";" & _
                                    "Initial Catalog=" & cboRWebDB.Text & ";" & _
                                    "User ID=" & txtUserID.Text & ";" & _
                                    "Password=" & txtPassword.Text
    End If

End Function

Private Function BuildRWebQueryConnectionString()

    If chkNTAuthentication.Value = vbChecked Then
        BuildRWebQueryConnectionString = "Provider=SQLOLEDB;" & _
                                        "Data Source=" & cboServer.Text & ";" & _
                                        "Initial Catalog=" & cboQueryDB.Text & ";" & _
                                        "Integrated Security=SSPI"
    Else
        BuildRWebQueryConnectionString = "Provider=SQLOLEDB;" & _
                                        "Data Source=" & cboServer.Text & ";" & _
                                        "Initial Catalog=" & cboQueryDB.Text & ";" & _
                                        "User ID=" & txtUserID.Text & ";" & _
                                        "Password=" & txtPassword.Text
    End If

End Function

Private Sub cmdCancel_Click()
    mvarIsCancel = True
    Unload Me
End Sub



Private Sub cmdOK_Click()
    
    On Error GoTo ErrorHandler
    
    If Trim$(cboServer.Text) = "" Then
        MsgBox "Please enter SQL Server Name.", vbExclamation, MESSAGE_BOX_CAPTION
        cboServer.SetFocus
        Exit Sub
    End If
    
    If chkNTAuthentication.Value <> vbChecked Then
        If Trim$(txtUserID.Text) = "" Then
            MsgBox "Please enter User ID.", vbExclamation, MESSAGE_BOX_CAPTION
            txtUserID.SetFocus
            Exit Sub
        End If
    End If
    
    If Trim$(cboQueryDB.Text) = "" Then
        MsgBox "Please enter R-Web Query Database name.", vbExclamation, MESSAGE_BOX_CAPTION
        cboQueryDB.SetFocus
        Exit Sub
    End If
    
    gstrConnectionString = BuildRWebConnectionString
    gstrQueryConnectionString = BuildRWebQueryConnectionString
    
    Dim obj As PDSIQry.QueryExport
    Set obj = New PDSIQry.QueryExport
    obj.Init gstrConnectionString, gstrQueryConnectionString, "{EB7773D4-B17D-11D5-A285-000039DC3080}", UnitTypeMetric
    
    If Trim$(txtRWebUser.Text) = "" Then
        MsgBox "Please enter user ID.", vbExclamation, MESSAGE_BOX_CAPTION
        txtRWebUser.SetFocus
        Exit Sub
    End If
    
    If Not IsValidUser(txtRWebUser.Text, txtRWebPassword.Text) Then
        MsgBox "Invalid user ID or password.", vbExclamation, MESSAGE_BOX_CAPTION
        txtRWebUser.SetFocus
        Exit Sub
    End If
    
  
    
    mvarIsCancel = False
    WriteSetting
    Unload Me
    
    Exit Sub
    
ErrorHandler:
    
    MsgBox Err.Description, vbExclamation, MESSAGE_BOX_CAPTION
    
End Sub

Private Sub Form_Load()
    
    mvarIsCancel = True
    strPathAndFileNameForInf = App.Path & "\" & FILE_NAME_INF
    PopulateServer
    GetSetting
    
End Sub

Private Sub txtPassword_LostFocus()
    PopulateDatabase
End Sub

Private Sub txtUserID_LostFocus()
    PopulateDatabase
End Sub

Private Sub WriteSetting()
    
    WriteKeyValue strPathAndFileNameForInf, "Connection", "Server", cboServer.Text
    WriteKeyValue strPathAndFileNameForInf, "Connection", "RWeb Database", cboRWebDB.Text
    WriteKeyValue strPathAndFileNameForInf, "Connection", "RWeb Query Database", cboQueryDB.Text
    WriteKeyValue strPathAndFileNameForInf, "Connection", "NT Authentication", IIf(chkNTAuthentication.Value = vbChecked, "Yes", "No")
    
End Sub

Private Sub GetSetting()
    
    cboServer.Text = GetKeyValue(strPathAndFileNameForInf, "Connection", "Server")
    chkNTAuthentication.Value = IIf(GetKeyValue(strPathAndFileNameForInf, "Connection", "NT Authentication") = "Yes", vbChecked, vbUnchecked)
    cboRWebDB.Text = GetKeyValue(strPathAndFileNameForInf, "Connection", "RWeb Database")
    cboQueryDB.Text = GetKeyValue(strPathAndFileNameForInf, "Connection", "RWeb Query Database")
    
End Sub

