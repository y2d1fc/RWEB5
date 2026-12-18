VERSION 5.00
Begin VB.Form frmDlgDB 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Update REX Database"
   ClientHeight    =   3435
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
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3435
   ScaleWidth      =   5220
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   2835
      Left            =   60
      TabIndex        =   7
      Top             =   0
      Width           =   5085
      Begin VB.ComboBox cboRWebDB 
         Height          =   315
         Left            =   2070
         TabIndex        =   12
         Top             =   2910
         Visible         =   0   'False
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
         Top             =   1980
         Width           =   2835
      End
      Begin VB.Label Label1 
         Caption         =   "R-Web Database:"
         Height          =   255
         Index           =   4
         Left            =   360
         TabIndex        =   13
         Top             =   2880
         Visible         =   0   'False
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
         Top             =   2040
         Width           =   1845
      End
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      Height          =   345
      Left            =   2670
      TabIndex        =   0
      Top             =   3000
      Width           =   1185
   End
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "&Cancel"
      Height          =   345
      Left            =   3960
      TabIndex        =   6
      Top             =   3000
      Width           =   1185
   End
End
Attribute VB_Name = "frmDlgDB"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private SQLServer As SQLDMO.SQLServer
Private mvarIsCancel As Boolean
Private adrWell As ADODB.Recordset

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
    
    Set SQLServer = New SQLDMO.SQLServer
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
    
    Dim db As SQLDMO.Database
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
    Dim oNames As SQLDMO.NameList, oSQLApp As SQLDMO.Application
    
    Set oSQLApp = New SQLDMO.Application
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
    
    mvarIsCancel = False
    
    'gstrConnectionString = BuildRWebConnectionString
    gstrQueryConnectionString = BuildRWebQueryConnectionString
    
    MousePointer = vbHourglass
    
    Dim adc As ADODB.Connection
    Set adc = New ADODB.Connection
    
    adc.Open gstrQueryConnectionString
    Dim adcRWeb As ADODB.Connection
    Set adcRWeb = New ADODB.Connection
    
    'create tables
    SQLServer.Databases(cboQueryDB.Text).ExecuteImmediate GetStringFromFile("REXSchema.SQL")

    'populate tables
    PopulateTableNames adc, "TABLE_NAMES.DAT"
    PopulateFieldNames adc, "FIELD_NAMES.DAT"
    PopulateQueryGroup adc, "QUERY_GROUPS.DAT"
    PopulateQueryTemplate adc, "QUERY_TEMPLATES.DAT"
    PopulateTableLinks adc, "TABLE_LINKS.DAT"
    
    MousePointer = vbDefault
    MsgBox "Process completed.", vbInformation, MESSAGE_BOX_CAPTION
    
    WriteSetting
        
    Unload Me
    
    Exit Sub
    
ErrorHandler:
    
    MousePointer = vbDefault
    MsgBox Err.Description, vbExclamation, MESSAGE_BOX_CAPTION
    
End Sub

Private Sub WriteSetting()
    
    WriteKeyValue App.Path & "\RWebQry.inf", "Connection", "Server", cboServer.Text
    WriteKeyValue App.Path & "\RWebQry.inf", "Connection", "RWeb Database", cboRWebDB.Text
    WriteKeyValue App.Path & "\RWebQry.inf", "Connection", "RWeb Query Database", cboQueryDB.Text
    WriteKeyValue App.Path & "\RWebQry.inf", "Connection", "NT Authentication", IIf(chkNTAuthentication.Value = vbChecked, "Yes", "No")
    
End Sub

Private Sub GetSetting()
    
    cboServer.Text = GetKeyValue(App.Path & "\RWebQry.inf", "Connection", "Server")
    chkNTAuthentication.Value = IIf(GetKeyValue(App.Path & "\RWebQry.inf", "Connection", "NT Authentication") = "Yes", vbChecked, vbUnchecked)
    cboQueryDB.Text = GetKeyValue(App.Path & "\RWebQry.inf", "Connection", "RWeb Query Database")
    cboRWebDB.Text = GetKeyValue(App.Path & "\RWebQry.inf", "Connection", "RWeb Database")
    
End Sub

Private Sub Form_Load()
    
    mvarIsCancel = True
    PopulateServer
    GetSetting
    
End Sub

Private Sub txtPassword_LostFocus()
    PopulateDatabase
End Sub

Private Sub txtUserID_LostFocus()
    'PopulateDatabase
End Sub

