VERSION 5.00
Begin VB.Form Form1 
   Caption         =   "Form1"
   ClientHeight    =   4050
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   4050
   ScaleWidth      =   4680
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command3 
      Caption         =   "Import Survey Data"
      Height          =   405
      Left            =   930
      TabIndex        =   10
      Top             =   3480
      Width           =   2805
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Import Drilling Data"
      Height          =   405
      Left            =   930
      TabIndex        =   9
      Top             =   2910
      Width           =   2805
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Import Gas Data"
      Height          =   405
      Left            =   930
      TabIndex        =   8
      Top             =   2340
      Width           =   2805
   End
   Begin VB.TextBox txtServer 
      Height          =   315
      Left            =   2040
      TabIndex        =   1
      Text            =   "(local)"
      Top             =   270
      Width           =   1665
   End
   Begin VB.TextBox txtDatabase 
      Height          =   315
      Left            =   2040
      TabIndex        =   3
      Text            =   "RWEB_Office"
      Top             =   600
      Width           =   1665
   End
   Begin VB.TextBox txtWell 
      Height          =   315
      Left            =   2040
      TabIndex        =   5
      Text            =   "BU-W08"
      Top             =   1020
      Width           =   1665
   End
   Begin VB.TextBox txtHole 
      Height          =   315
      Left            =   2040
      TabIndex        =   7
      Text            =   "Main"
      Top             =   1380
      Width           =   1665
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Server:"
      Height          =   195
      Index           =   0
      Left            =   870
      TabIndex        =   0
      Top             =   330
      Width           =   510
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Database:"
      Height          =   195
      Index           =   1
      Left            =   870
      TabIndex        =   2
      Top             =   660
      Width           =   735
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Well:"
      Height          =   195
      Index           =   2
      Left            =   870
      TabIndex        =   4
      Top             =   1080
      Width           =   360
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Hole:"
      Height          =   195
      Index           =   3
      Left            =   870
      TabIndex        =   6
      Top             =   1440
      Width           =   375
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim sCon As String
Dim sWellID As String
Dim sHoleID As String
Dim oConn As ADODB.Connection
Dim oRS As ADODB.Recordset
Dim ssql As String
Dim sUserID As String
Dim sUserName As String
Dim sWellName As String


Private Sub ResolveRWEBParams()
   sCon = "Provider=MSDataShape.1;Persist Security Info=True;Data Source=" & txtServer.Text & ";"
   sCon = sCon & "User ID=RWEB_Login;Password=power;"
   sCon = sCon & "Initial Catalog=" & txtDatabase.Text & ";"
   sCon = sCon & "Data Provider=SQLOLEDB"

   Set oConn = New ADODB.Connection
   oConn.Open sCon

   'Set oRS = New ADODB.Recordset
   'ssql = "SELECT Seq FROM Well_Table WHERE Well like '" & txtWell.Text & "%'"
   'oRS.Open ssql, oConn
   'If Not oRS.EOF Then
   '   sWellID = oRS.Fields("Seq").Value
      
      ssql = "select well_table.seq,well,holeid,sidetrack "
      ssql = ssql & " from well_table inner join tblsidetrack on well_table.seq=tblsidetrack.wellid "
      ssql = ssql & " where well like '" & txtWell.Text & "%' and sidetrack=0"
      Set oRS = New ADODB.Recordset
      'ssql = "SELECT HoleID FROM tblSidetrack WHERE WellID='" & sWellID & "'"
      'ssql = ssql & " AND Sidetrack=0"
      oRS.Open ssql, oConn
      If Not oRS.EOF Then
         sWellID = oRS.Fields("Seq").Value
         sHoleID = oRS.Fields("HoleID").Value
         sWellName = oRS.Fields("Well").Value
      Else
         MsgBox "Main Sidetrack Hole not found.", vbExclamation
         Exit Sub
      End If
   
      ssql = "select HoleID "
      ssql = ssql & " from tblsidetrack "
      ssql = ssql & " where WellID='" & sWellID & "'"
      ssql = ssql & " AND wellType like '" & txtHole.Text & "%'"
      Set oRS = New ADODB.Recordset
      'ssql = "SELECT HoleID FROM tblSidetrack WHERE WellID='" & sWellID & "'"
      'ssql = ssql & " AND Sidetrack=0"
      oRS.Open ssql, oConn
      If Not oRS.EOF Then
      '   sWellID = oRS.Fields("Seq").Value
         sHoleID = oRS.Fields("HoleID").Value
      'Else
      '   MsgBox "Main Sidetrack Hole not found.", vbExclamation
      '   Exit Sub
      End If
   
   'Else
   '   MsgBox "Well not found.", vbExclamation
   '   Exit Sub
   'End If
   
'      gUserName = "Operations"
'      Sec_Level = Ops_User
'      gUserID = CreateGUID '"Unknown"
      
      ssql = "SELECT Sec_User,Sec_UserName FROM tblSecurity_User "
      ssql = ssql & " WHERE Sec_Level=2" 'Sec_UserName='Operations'"
      Set oRS = New ADODB.Recordset
      oRS.CursorLocation = adUseClient
      'RWEB_Open
      oRS.Open ssql, oConn, adOpenForwardOnly, adLockReadOnly, adCmdText
      'Set oRS.ActiveConnection = Nothing
      'RWEB_Close
      If oRS.RecordCount <> 0 Then
          sUserID = oRS.Fields("Sec_User").Value
          sUserName = oRS.Fields("Sec_UserName").Value
      End If
End Sub


Private Sub Command1_Click()
Dim oImport As PDSIImport.StdFunctions

   ResolveRWEBParams
   
   Set oImport = New PDSIImport.StdFunctions
   With oImport
      .ConnectionString = sCon
      .WellID = sWellID
      .WellName = sWellName
      .HoleID = sHoleID
      .UserSet = 1

      .RWEB_Path = App.Path & "\"
      '.RWEB_Path = "D:\"
      .WriteOK = True
      .Sec_Level = 2 'ops_user
      .UserID = sUserID
      .UserName = sUserName
      .SetHelp "D:\Development\RWEB-5_PDSI\RWEB_SQL\Source\RWEB-5.chm"
      
      .Import wzGasData
   End With
End Sub

Private Sub Command2_Click()
Dim oImport As PDSIImport.StdFunctions

   ResolveRWEBParams
   
   Set oImport = New PDSIImport.StdFunctions
   With oImport
      .ConnectionString = sCon
      .WellID = sWellID
      .WellName = sWellName
      .HoleID = sHoleID
      .UserSet = 1

      .RWEB_Path = App.Path & "\"
      '.RWEB_Path = "D:\"
      .WriteOK = True
      .Sec_Level = 2 'ops_user
      .UserID = sUserID
      .UserName = sUserName
      .SetHelp "D:\Development\RWEB-5_PDSI\RWEB_SQL\Source\RWEB-5.chm"
      
      .Import wzDrillingData
   End With
End Sub

Private Sub Command3_Click()
'{6D5D0F2F-9376-445D-9B93-17203D8E19AE}
Dim oImport As PDSIImport.StdFunctions

   ResolveRWEBParams
   
   Set oImport = New PDSIImport.StdFunctions
   With oImport
      .ConnectionString = sCon
      .WellID = sWellID
      .WellName = sWellName
      .HoleID = sHoleID
      .UserSet = 1

      .RWEB_Path = App.Path & "\"
      '.RWEB_Path = "D:\"
      .WriteOK = True
      .Sec_Level = 2 'ops_user
      .UserID = sUserID
      .UserName = sUserName
      .SetHelp "D:\Development\RWEB-5_PDSI\RWEB_SQL\Source\RWEB-5.chm"
      .SurveyID = "{6D5D0F2F-9376-445D-9B93-17203D8E19AE}"
      .SurveyID = "{BCD689DA-DD9A-4536-AA28-A3DCDCC83B95}" 'Belanak-A04 Test   B-A04 Imp
      .SurveyTypeID = "{91510F91-BAC5-4064-B073-BAD4AB042B7E}"
      .SurveyTypeID = "{A8DD41C7-298F-40C2-B91F-35FFE174C6C8}" 'Combined

      .Import wzSurveyData
   End With
End Sub

Private Sub Form_Load()
   txtServer.Text = "(local)"
   txtDatabase.Text = "RWEB_Office"
   txtWell.Text = "BU-W08"
   txtHole.Text = "Main"
   
   txtDatabase.Text = "RWEB_Master"
   txtWell.Text = "Example"
   
   txtServer.Text = "DESKTOP01"
   txtDatabase.Text = "RWEB5"
   txtWell.Text = "MOE"
   txtHole.Text = "ST1"
   
   txtServer.Text = "DESKTOP02"
   txtDatabase.Text = "RWEB_DEMO"
   txtWell.Text = "MALONG"
   txtHole.Text = "/HZ"
   
   txtServer.Text = "SERVER"
   txtDatabase.Text = "RWEB_JKT"
   txtWell.Text = "EXAMPLE WELL - 1"
   txtHole.Text = "/HZ"
   
   txtServer.Text = "TOSHIBA"
   txtDatabase.Text = "RWEB_DEMO_NEW"
   txtWell.Text = "EXAMPLE WELL - 1"
   txtHole.Text = "/HZ"
   
   txtServer.Text = "DESKTOP02"
   txtDatabase.Text = "RWEB_DEMO"
   txtWell.Text = "EXAMPLE WELL - 1"
   txtHole.Text = "/HZ"
   
   txtServer.Text = "PDSISUPPORT"
   txtDatabase.Text = "RWEB_DEMO"
   txtWell.Text = "NEW"
   txtHole.Text = "/HZ"
   
End Sub



