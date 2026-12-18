VERSION 5.00
Begin VB.Form Form1 
   Caption         =   "Form1"
   ClientHeight    =   3090
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   ScaleHeight     =   3090
   ScaleWidth      =   4680
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command1 
      Caption         =   "Command1"
      Default         =   -1  'True
      Height          =   525
      Left            =   1770
      TabIndex        =   8
      Top             =   2280
      Width           =   1245
   End
   Begin VB.TextBox txtServer 
      Height          =   315
      Left            =   1980
      TabIndex        =   1
      Text            =   "(local)"
      Top             =   210
      Width           =   1665
   End
   Begin VB.TextBox txtDatabase 
      Height          =   315
      Left            =   1980
      TabIndex        =   3
      Text            =   "RWEB_Office"
      Top             =   570
      Width           =   1665
   End
   Begin VB.TextBox txtWell 
      Height          =   315
      Left            =   1980
      TabIndex        =   5
      Text            =   "BU-W08"
      Top             =   960
      Width           =   1665
   End
   Begin VB.TextBox txtHole 
      Height          =   315
      Left            =   1980
      TabIndex        =   7
      Text            =   "Main"
      Top             =   1320
      Width           =   1665
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Server:"
      Height          =   195
      Index           =   0
      Left            =   810
      TabIndex        =   0
      Top             =   270
      Width           =   510
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Database:"
      Height          =   195
      Index           =   1
      Left            =   810
      TabIndex        =   2
      Top             =   600
      Width           =   735
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Well:"
      Height          =   195
      Index           =   2
      Left            =   810
      TabIndex        =   4
      Top             =   1020
      Width           =   360
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Hole:"
      Height          =   195
      Index           =   3
      Left            =   810
      TabIndex        =   6
      Top             =   1380
      Width           =   375
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Command1_Click()
Dim oDiscuss As PDSIDiscuss.StdFunctions
Dim sCon As String
Dim sWellID As String
Dim sHoleID As String
Dim oConn As ADODB.Connection
Dim oRS As ADODB.Recordset
Dim ssql As String
Dim sUserID As String
Dim sUserName As String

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
   
   Set oDiscuss = New PDSIDiscuss.StdFunctions
   With oDiscuss
      '.ConnectionString = "Provider=MSDataShape.1;Persist Security Info=True;Data Source=DESKTOP02;User ID=RWEB_Login;Password=power;Initial Catalog=RWEB_JKT;Data Provider=SQLOLEDB"
      '.ConnectionString = "Provider=MSDataShape.1;Persist Security Info=True;Data Source=(local);User ID=RWEB_Login;Password=power;Initial Catalog=RWEB_JKT;Data Provider=SQLOLEDB"
      .ConnectionString = sCon
      '.WellID = "{A55B8C2D-6D70-46FF-827E-AC99C160A258}"
      '.HoleID = "{AEE2299E-22D6-434C-ADE9-78ED67845FFE}"
      .WellID = sWellID
      '.HoleID = "{AEE2299E-22D6-434C-ADE9-78ED67845FFE}"
      .HoleID = sHoleID
      .UserSet = 1

      .RWEB_Path = App.Path & "\"
      '.RWEB_Path = "D:\"
      .WriteOK = True
      .Sec_Level = 2 'ops_user
      .UserID = sUserID
      .UserName = sUserName
      .SetHelp "D:\Development\RWEB-5_PDSI\RWEB_SQL\Source\RWEB-5.chm"
      
      .ShowDiscussion Cuttings, Me
      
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
   
   txtServer.Text = "DESKTOP02"
   txtDatabase.Text = "RWEB_TEST_SUB"
   txtWell.Text = "NEW WELL"
   txtHole.Text = "/HZ"
   
End Sub

