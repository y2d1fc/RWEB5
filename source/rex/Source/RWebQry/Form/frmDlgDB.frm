VERSION 5.00
Begin VB.Form frmDlgDB 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Connect to R-Web Database"
   ClientHeight    =   5400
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
   ScaleHeight     =   5400
   ScaleWidth      =   5220
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraRWebDefault 
      Height          =   1125
      Left            =   60
      TabIndex        =   19
      Top             =   3750
      Width           =   5085
      Begin VB.ComboBox cboWell 
         Height          =   315
         Left            =   2070
         Style           =   2  'Dropdown List
         TabIndex        =   21
         Top             =   270
         Width           =   2835
      End
      Begin VB.ComboBox cboUnitSystem 
         Height          =   315
         ItemData        =   "frmDlgDB.frx":000C
         Left            =   2070
         List            =   "frmDlgDB.frx":001C
         Style           =   2  'Dropdown List
         TabIndex        =   20
         Top             =   630
         Width           =   2835
      End
      Begin VB.Label Label1 
         Caption         =   "Select Well:"
         Height          =   255
         Index           =   5
         Left            =   180
         TabIndex        =   23
         Top             =   360
         Width           =   1845
      End
      Begin VB.Label Label1 
         Caption         =   "Unit System:"
         Height          =   255
         Index           =   8
         Left            =   180
         TabIndex        =   22
         Top             =   690
         Width           =   1845
      End
   End
   Begin VB.Frame fraRWebUser 
      Height          =   1125
      Left            =   60
      TabIndex        =   16
      Top             =   2610
      Width           =   5085
      Begin VB.TextBox txtRWebPassword 
         Height          =   315
         IMEMode         =   3  'DISABLE
         Left            =   2070
         PasswordChar    =   "*"
         TabIndex        =   8
         Text            =   "Ops"
         Top             =   630
         Width           =   2835
      End
      Begin VB.TextBox txtRWebUser 
         Height          =   315
         IMEMode         =   3  'DISABLE
         Left            =   2070
         TabIndex        =   7
         Text            =   "Operations"
         Top             =   270
         Width           =   2835
      End
      Begin VB.Label Label1 
         Caption         =   "R-Web Password:"
         Height          =   255
         Index           =   7
         Left            =   180
         TabIndex        =   18
         Top             =   660
         Width           =   1845
      End
      Begin VB.Label Label1 
         Caption         =   "R-Web User Name:"
         Height          =   255
         Index           =   6
         Left            =   180
         TabIndex        =   17
         Top             =   300
         Width           =   1845
      End
   End
   Begin VB.Frame fraServer 
      Height          =   2565
      Left            =   60
      TabIndex        =   10
      Top             =   30
      Width           =   5085
      Begin VB.ComboBox cboServer 
         Height          =   315
         Left            =   2070
         TabIndex        =   1
         Top             =   270
         Width           =   2835
      End
      Begin VB.TextBox txtUserID 
         Height          =   315
         Left            =   2070
         TabIndex        =   3
         Text            =   "RWEB_Login"
         Top             =   990
         Width           =   2835
      End
      Begin VB.TextBox txtPassword 
         Height          =   315
         IMEMode         =   3  'DISABLE
         Left            =   2070
         PasswordChar    =   "*"
         TabIndex        =   4
         Text            =   "Power"
         Top             =   1350
         Width           =   2835
      End
      Begin VB.CheckBox chkNTAuthentication 
         Caption         =   "Use Windows NT authentication"
         Height          =   255
         Left            =   2100
         TabIndex        =   2
         Top             =   660
         Width           =   2805
      End
      Begin VB.ComboBox cboRWebDB 
         Height          =   315
         Left            =   2070
         TabIndex        =   5
         Top             =   1710
         Width           =   2835
      End
      Begin VB.ComboBox cboQueryDB 
         Height          =   315
         Left            =   2070
         TabIndex        =   6
         Top             =   2070
         Width           =   2835
      End
      Begin VB.Label Label1 
         Caption         =   "SQL Server Name:"
         Height          =   255
         Index           =   0
         Left            =   180
         TabIndex        =   15
         Top             =   300
         Width           =   1845
      End
      Begin VB.Label Label1 
         Caption         =   "User ID:"
         Height          =   255
         Index           =   1
         Left            =   180
         TabIndex        =   14
         Top             =   1020
         Width           =   1845
      End
      Begin VB.Label Label1 
         Caption         =   "Password:"
         Height          =   255
         Index           =   2
         Left            =   180
         TabIndex        =   13
         Top             =   1380
         Width           =   1845
      End
      Begin VB.Label Label1 
         Caption         =   "R-Web Database:"
         Height          =   255
         Index           =   3
         Left            =   180
         TabIndex        =   12
         Top             =   1740
         Width           =   1845
      End
      Begin VB.Label Label1 
         Caption         =   "R-Web Query Database:"
         Height          =   255
         Index           =   4
         Left            =   180
         TabIndex        =   11
         Top             =   2100
         Width           =   1845
      End
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      Default         =   -1  'True
      Height          =   345
      Left            =   2670
      TabIndex        =   0
      Top             =   4980
      Width           =   1185
   End
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "&Cancel"
      Height          =   345
      Left            =   3960
      TabIndex        =   9
      Top             =   4980
      Width           =   1185
   End
End
Attribute VB_Name = "frmDlgDB"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

'Form           : frmDlgDB
'Abstract       : Dialog to input connection information
'Author         : Dany Irawan
'Created        : July 19, 2005
'Dependency     : SQLDMO, ADO
'Modifications  :

Option Explicit

Private Const FILE_NAME_INF As String = "RWebQry.inf"

Private mvarRWebConnectionString As String
Private mvarREXConnectionString As String
Private mvarIsCancel As Boolean
Private mvarUserName As String
Private mvarPassword As String
Private mvarCurrentWell As String
Private mvarUnitType As UnitType
Private mvarShowRWebDefault As Boolean

Private SQLServer As SQLDMO.SQLServer
Private adrWell As Object
Private strPathAndFileNameForInf As String

Public Property Get IsCancel() As Boolean
    IsCancel = mvarIsCancel
End Property

Public Property Get RWebConnectionString() As String
    RWebConnectionString = mvarRWebConnectionString
End Property

Public Property Get REXConnectionString() As String
    REXConnectionString = mvarREXConnectionString
End Property

Public Property Get UserName() As String
    UserName = mvarUserName
End Property

Public Property Get Password() As String
    Password = mvarPassword
End Property

Public Property Get CurrentWell() As String
    CurrentWell = mvarCurrentWell
End Property

Public Property Get UnitType() As PDSIQry.UnitType
    UnitType = mvarUnitType
End Property

Public Property Let ShowRWebDefault(ByVal Value As Boolean)
    mvarShowRWebDefault = Value
    fraRWebDefault.Visible = Value
End Property

Private Sub PopulateDatabase()
    
    On Error GoTo ErrorHandler
        
    Dim strRWebOldEntry As String, strQueryOldEntry As String
    strRWebOldEntry = Trim$(cboRWebDB.Text)
    strQueryOldEntry = Trim$(cboQueryDB.Text)
    
    cboRWebDB.Clear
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
            
    DBCollectionToComboBox cboRWebDB
    DBCollectionToComboBox cboQueryDB
    
    cboRWebDB.Text = strRWebOldEntry
    cboQueryDB.Text = strQueryOldEntry
    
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

Private Sub cboWell_GotFocus()
    
    On Error GoTo ErrorHandler
    
    Dim adc As Object
    Set adc = GetRWebConnection
    
    cboWell.Clear
    cboWell.AddItem "<None>"
    
    If Not adc Is Nothing Then
            
        Dim adr As Object
        Set adr = CreateObject("ADODB.Recordset")
        
        Dim strSQL As String
        strSQL = "Select * From SysObjects Where Name = 'Well_Table' And XType = 'U'"
        adr.Open strSQL, adc, adOpenStatic, adLockReadOnly
        
        If adr.EOF Then
            adc.Close
            Set adc = Nothing
            Exit Sub
        End If
        
        Set adrWell = New ADODB.Recordset
        adrWell.CursorLocation = adUseClient
                
        strSQL = "Select Well_Table.Seq, Well_Table.Well, tblSideTrack.HoleID, tblSideTrack.WellType " & _
            "From Well_Table Inner Join tblSideTrack On Well_Table.Seq = tblSideTrack.WellID " & _
            "Order By Well"
        adrWell.Open strSQL, adc, adOpenStatic, adLockReadOnly
        Set adrWell.ActiveConnection = Nothing
        
        Dim strItem As String
        Do While Not adrWell.EOF
            strItem = Trim$(adrWell("Well") & "")
            If UCase$(Trim$(adrWell("WellType") & "")) <> "MAIN" Then
                strItem = strItem & " " & Trim$(adrWell("WellType") & "")
            End If
            cboWell.AddItem strItem
            adrWell.MoveNext
        Loop
        
        adc.Close
        Set adc = Nothing
    
    End If
               
    Exit Sub
    
ErrorHandler:
    
    MsgBox Err.Description, vbExclamation, MESSAGE_BOX_CAPTION
    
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

Private Function GetRWebConnection() As Object
    
    On Error GoTo ErrorHandler
    
    If Trim$(cboRWebDB.Text) = "" Then
        Exit Function
    End If
    
    Dim adc As Object
    Set adc = CreateObject("ADODB.Connection")
    adc.Open BuildRWebConnectionString
    Set GetRWebConnection = adc
    
    Exit Function
    
ErrorHandler:
    
    Set GetRWebConnection = Nothing
    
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
    
    If Trim$(cboRWebDB.Text) = "" Then
        MsgBox "Please enter R-Web Database name.", vbExclamation, MESSAGE_BOX_CAPTION
        cboRWebDB.SetFocus
        Exit Sub
    End If
    
    If Trim$(cboQueryDB.Text) = "" Then
        MsgBox "Please enter R-Web Query Database name.", vbExclamation, MESSAGE_BOX_CAPTION
        cboQueryDB.SetFocus
        Exit Sub
    End If
    
    If fraRWebDefault.Visible Then
        If cboUnitSystem.ListIndex = -1 Then
            MsgBox "Please select a unit system from list.", vbExclamation, MESSAGE_BOX_CAPTION
            cboUnitSystem.SetFocus
            Exit Sub
        End If
    Else
        mvarUnitType = cboUnitSystem.ListIndex
    End If
    
    mvarUserName = txtRWebUser.Text
    mvarPassword = txtRWebPassword.Text
    mvarRWebConnectionString = BuildRWebConnectionString
    mvarREXConnectionString = BuildRWebQueryConnectionString
    
    mvarCurrentWell = ""
    If cboWell.ListIndex > 0 Then
        If Not adrWell Is Nothing Then
            If adrWell.State <> adStateClosed Then
                adrWell.AbsolutePosition = cboWell.ListIndex
                mvarCurrentWell = adrWell("HoleID")
            End If
        End If
    End If
        
    mvarIsCancel = False
    
    WriteSetting
    Unload Me
    
    Exit Sub
    
ErrorHandler:
    
    MsgBox Err.Description, vbExclamation, MESSAGE_BOX_CAPTION
    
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

Private Sub Form_Load()
    
    If Not mvarShowRWebDefault Then
        cmdOK.Top = fraRWebDefault.Top + 100
        cmdCancel.Top = fraRWebDefault.Top + 100
        Height = 4750
    End If
    
    mvarIsCancel = True
    strPathAndFileNameForInf = App.Path & "\" & FILE_NAME_INF
    PopulateServer
    GetSetting
    
End Sub

Private Sub txtPassword_LostFocus()
    PopulateDatabase
End Sub

Private Sub txtRWebPassword_GotFocus()
    HilightTextBox txtRWebPassword
End Sub

Private Sub txtRWebUser_GotFocus()
    HilightTextBox txtRWebUser
End Sub

Private Sub txtUserID_GotFocus()
    HilightTextBox txtUserID
End Sub

Private Sub HilightTextBox(ByRef TextBox As TextBox)
    
    TextBox.SelStart = 0
    TextBox.SelLength = Len(TextBox.Text)
    
End Sub
