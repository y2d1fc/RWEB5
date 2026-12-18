VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "mscomctl.OCX"
Begin VB.Form frmWLPressureSelectWell 
   Caption         =   "Wireline - Select Logging Run"
   ClientHeight    =   9135
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   11400
   HelpContextID   =   75
   Icon            =   "frmWLPressureSelectWell.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   9135
   ScaleWidth      =   11400
   StartUpPosition =   1  'CenterOwner
   Begin VB.PictureBox picGroupFilter 
      Height          =   375
      Left            =   3180
      ScaleHeight     =   315
      ScaleWidth      =   10035
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   6810
      Width           =   10095
      Begin VB.OptionButton optSplit 
         Alignment       =   1  'Right Justify
         Caption         =   "Well"
         Height          =   315
         Index           =   0
         Left            =   1620
         TabIndex        =   3
         Top             =   30
         Width           =   675
      End
      Begin VB.OptionButton optSplit 
         Alignment       =   1  'Right Justify
         Caption         =   "Hole"
         Height          =   315
         Index           =   1
         Left            =   2550
         TabIndex        =   4
         Top             =   30
         Value           =   -1  'True
         Width           =   675
      End
      Begin VB.OptionButton optSplit 
         Alignment       =   1  'Right Justify
         Caption         =   "Suite"
         Height          =   315
         Index           =   2
         Left            =   3480
         TabIndex        =   5
         Top             =   30
         Width           =   705
      End
      Begin VB.OptionButton optSplit 
         Alignment       =   1  'Right Justify
         Caption         =   "Run"
         Height          =   315
         Index           =   3
         Left            =   4440
         TabIndex        =   6
         Top             =   30
         Width           =   645
      End
      Begin VB.ComboBox cboStatus 
         Height          =   315
         Left            =   7080
         Style           =   2  'Dropdown List
         TabIndex        =   8
         Top             =   0
         Width           =   2295
      End
      Begin VB.Label Label1 
         Caption         =   "Series Grouping:"
         Height          =   225
         Left            =   120
         TabIndex        =   2
         Top             =   75
         Width           =   1245
      End
      Begin VB.Label Label2 
         Caption         =   "Status Filter:"
         Height          =   285
         Left            =   5970
         TabIndex        =   7
         Top             =   60
         Width           =   975
      End
   End
   Begin MSComctlLib.ListView ListView1 
      Height          =   5445
      Left            =   3210
      TabIndex        =   9
      Top             =   90
      Width           =   9825
      _ExtentX        =   17330
      _ExtentY        =   9604
      LabelWrap       =   -1  'True
      HideSelection   =   -1  'True
      _Version        =   393217
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      Appearance      =   1
      NumItems        =   0
   End
   Begin VB.PictureBox Picture1 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      ScaleHeight     =   315
      ScaleWidth      =   11340
      TabIndex        =   10
      TabStop         =   0   'False
      Top             =   8760
      Width           =   11400
      Begin VB.CommandButton btnClose 
         Caption         =   "&Cancel"
         Height          =   375
         Left            =   1500
         TabIndex        =   12
         Top             =   0
         Width           =   1215
      End
      Begin VB.CommandButton btnOK 
         Caption         =   "&OK"
         Height          =   375
         Left            =   0
         TabIndex        =   11
         Top             =   0
         Width           =   1005
      End
   End
   Begin MSComctlLib.TreeView TreeView1 
      Height          =   5355
      Left            =   30
      TabIndex        =   0
      Top             =   0
      Width           =   2835
      _ExtentX        =   5001
      _ExtentY        =   9446
      _Version        =   393217
      Indentation     =   353
      Style           =   7
      Checkboxes      =   -1  'True
      Appearance      =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   1320
      Top             =   5790
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   16711935
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   11
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmWLPressureSelectWell.frx":000C
            Key             =   "PClosed"
            Object.Tag             =   "PClosed"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmWLPressureSelectWell.frx":011E
            Key             =   "wireline"
            Object.Tag             =   "wireline"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmWLPressureSelectWell.frx":0721
            Key             =   "lwd"
            Object.Tag             =   "lwd"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmWLPressureSelectWell.frx":0D08
            Key             =   "selected_open"
            Object.Tag             =   "selected_open"
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmWLPressureSelectWell.frx":105A
            Key             =   "POpen"
            Object.Tag             =   "POpen"
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmWLPressureSelectWell.frx":116C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmWLPressureSelectWell.frx":127E
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmWLPressureSelectWell.frx":1390
            Key             =   "selected_closed"
            Object.Tag             =   "selected_closed"
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmWLPressureSelectWell.frx":16E2
            Key             =   "open"
            Object.Tag             =   "open"
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmWLPressureSelectWell.frx":17F4
            Key             =   "closed"
            Object.Tag             =   "closed"
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmWLPressureSelectWell.frx":1906
            Key             =   "noEntry"
            Object.Tag             =   "noEntry"
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "frmWLPressureSelectWell"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim mblnSkipCheckNode As Boolean
Dim mrs_Projects As ADODB.Recordset
Dim mrs_Well As ADODB.Recordset
Dim mrs_WellSecurity As ADODB.Recordset

Dim nodX As Node
Dim nodY As Node
Dim SelectedNode As Node

Dim ThisModule As String


Public ok As Boolean
Public SelectID As String
Public sMustSelectID As String
Public sStatusFilter As String
Public GroupSeries As Integer

Dim szSelectID() As String


Public Sub ReLoad()
  
Dim sSql As String, sMsg As String, sItem As String
Dim i As Long, j As Long, k As Long
Dim rs_clone As ADODB.Recordset
Dim NodeKey As String
Dim NodeKeySumber As String
Dim NodeKeySuite As String
Dim sHoleName As String
Dim mnuOK As Boolean

Dim rs_Recordset As ADODB.Recordset
  
Dim sThisProjectID As String
Dim sThisWellID As String
Dim sThisHoleID As String
Dim sThisSuiteID As String
Dim sThisRunID As String
Dim sThisSumber As String

Dim sOldProjectID As String
Dim sOldWellID As String
Dim sOldHoleID As String
Dim sOldSuiteID As String
Dim sOldRunID As String
Dim sOldSumber As String
Dim lVar As Long
Dim intSumberId As Integer

   On Error GoTo err_handler
   
   Set SelectedNode = Nothing
   Set nodY = Nothing
   gblnWellAuthorisation = False
   mblnSkipCheckNode = False
   mnuOK = False
    
  If Not mrs_Well Is Nothing Then
    If mrs_Well.State = adStateOpen Then
      mrs_Well.Close
      Set mrs_Well = Nothing
      Set mrs_Well = New ADODB.Recordset
    End If
  Else
    Set mrs_Well = New ADODB.Recordset
  End If
   
  RWEB_Open
  
'''  sSQL = "SELECT     Well_Table.Well AS WellName, " _
''   & "               tblSideTrack.Sidetrack AS Type, " _
''   & "               tblSideTrack.WellType AS Hole, " _
''   & "               tblSideTrack.WellID AS Well_Id, " _
''   & "               tblSideTrack.HoleID AS Hole_Id, " _
''   & "               tblSideTrack.ParentHoleId AS Parent_Id " _
''   & "    FROM       tblSideTrack " _
''   & "INNER JOIN     Well_Table " _
''   & "ON             tblSideTrack.WellID = Well_Table.Seq " _
''   & "ORDER BY       Well_Table.Well, tblSideTrack.WellType"
''  sSQL = "SELECT     Well_Table.Well AS WellName, " _
''   & "               tblSideTrack.Sidetrack AS Type, " _
''   & "               tblSideTrack.WellType AS Hole, " _
''   & "               tblSideTrack.WellID AS Well_Id, " _
''   & "               tblSideTrack.HoleID AS Hole_Id, " _
''   & "               tblSideTrack.ParentHoleId AS Parent_Id, " _
''   & "               Well_Table.Project_Id " _
''   & " FROM       tblSideTrack,Well_Table " _
''   & " WHERE      tblSideTrack.WellID = Well_Table.Seq " _
''   & " ORDER BY       Well_Table.Well, tblSideTrack.WellType"
   
   
   Me.Caption = "Select Logging Run"
   
   sSql = sSql & "SELECT * FROM ("
   sSql = sSql & " (SELECT 'Wireline' AS Sumber, WP.Project_Name,W.Well, WH.Dates, WH.Suite, WR.Run_Number, WR.Tool_String,"
   sSql = sSql & " WH.WHAuto, WR.WRAuto, W.Seq, ST.HoleID, ST.ParentHoleId,ST.WellType,ST.Sidetrack,W.Project_ID"
   sSql = sSql & " FROM Wireline_Header_Table WH INNER JOIN Wireline_Run_Table WR ON WH.WHAuto = WR.WHAuto "
   sSql = sSql & "   INNER JOIN Wireline_Pressure_Data_Table WPD ON WPD.WRAuto = WR.WRAuto "
   sSql = sSql & "   INNER JOIN tblSideTrack ST ON WH.HoleID = ST.HoleID "
   sSql = sSql & "   INNER JOIN Well_Table W ON ST.WellID = W.Seq "
   sSql = sSql & "   INNER JOIN Well_Projects WP ON W.Project_ID = WP.Project_ID"
   sSql = sSql & " INNER JOIN Well_User_Sec"
   sSql = sSql & " ON W.Seq = Well_User_Sec.Well_ID"
   sSql = sSql & " WHERE (Well_User_Sec.Sec_User = '" & modMain.gUserID & "')"
   sSql = sSql & " GROUP BY WP.Project_Name,W.Well, WH.Dates, WH.Suite, WR.Seq,WR.Run_Number, WR.Tool_String, WH.WHAuto, WR.WRAuto,"
   sSql = sSql & "   W.Seq , ST.HoleId, ST.ParentHoleID, ST.WellType, ST.Sidetrack, W.Project_ID"
   sSql = sSql & " ) "
   
   sSql = sSql & " UNION  "
   
   sSql = sSql & " (SELECT 'LWD' AS Sumber, WP.Project_Name, W.Well, WH.ServiceDate as Dates, 'None' as Suite, convert(nvarchar(10),WH.RunNo) as Run_Number, WH.ToolString_Desc as Tool_String,  "
   sSql = sSql & " WH.LWDHeader_ID as WHAuto, WPD.WRAuto, W.Seq, ST.HoleID, ST.ParentHoleId,ST.WellType,ST.Sidetrack,W.Project_ID "
   sSql = sSql & " FROM LWD_Header WH "
   sSql = sSql & "   INNER JOIN Wireline_Pressure_Data_Table WPD ON WH.LWDHeader_ID = WPD.WRAuto "
   sSql = sSql & "   INNER JOIN tblSideTrack ST ON WH.Hole_ID = ST.HoleID "
   sSql = sSql & "   INNER JOIN Well_Table W ON ST.WellID = W.Seq "
   sSql = sSql & "   INNER JOIN Well_Projects WP ON W.Project_ID = WP.Project_ID"
   sSql = sSql & " INNER JOIN Well_User_Sec"
   sSql = sSql & " ON W.Seq = Well_User_Sec.Well_ID"
   sSql = sSql & " WHERE (Well_User_Sec.Sec_User = '" & modMain.gUserID & "')"
   sSql = sSql & " GROUP BY WP.Project_Name,W.Well, WH.ServiceDate, WH.Well_ID, WH.RunNo, WH.ToolString_Desc, WH.LWDHeader_ID, WPD.WRAuto,"
   sSql = sSql & " W.Seq , ST.HoleId, ST.ParentHoleID, ST.WellType, ST.Sidetrack, W.Project_ID "
   sSql = sSql & " )) T Order By Project_Name, Sumber Desc, Well   "

   
'If frmWLPressureData.CurrentType = "WIRELINEP" Then
'   Me.Caption = "Wireline - Select Logging Run"
'
'   sSql = " SELECT  WP.Project_Name,W.Well, WH.Dates, WH.Suite, WR.Seq,WR.Run_Number, WR.Tool_String,"
'   sSql = sSql & " WH.WHAuto, WR.WRAuto, W.Seq, ST.HoleID, ST.ParentHoleId,ST.WellType,ST.Sidetrack,W.Project_ID"
'   sSql = sSql & " FROM Wireline_Header_Table WH INNER JOIN Wireline_Run_Table WR ON WH.WHAuto = WR.WHAuto "
'   sSql = sSql & "   INNER JOIN Wireline_Pressure_Data_Table WPD ON WPD.WRAuto = WR.WRAuto "
'   sSql = sSql & "   INNER JOIN tblSideTrack ST ON WH.HoleID = ST.HoleID "
'   sSql = sSql & "   INNER JOIN Well_Table W ON ST.WellID = W.Seq "
'   sSql = sSql & "   INNER JOIN Well_Projects WP ON W.Project_ID = WP.Project_ID"
'
'   ' ## Adding this filter for security purposes to prevent users from having access
'   ' ## to wells that they are not authorized to view. (Rob Francis May 25, 2006)
'   sSql = sSql & " INNER JOIN Well_User_Sec"
'   sSql = sSql & " ON W.Seq = Well_User_Sec.Well_ID"
'   sSql = sSql & " WHERE (Well_User_Sec.Sec_User = '" & modMain.gUserID & "')"
'
'   sSql = sSql & " GROUP BY WP.Project_Name,W.Well, WH.Dates, WH.Suite, WR.Seq,WR.Run_Number, WR.Tool_String, WH.WHAuto, WR.WRAuto,"
'   sSql = sSql & "   W.Seq , ST.HoleId, ST.ParentHoleID, ST.WellType, ST.Sidetrack, W.Project_ID"
'   sSql = sSql & " ORDER BY WP.Project_Name,W.Well,ST.HoleID,WH.Suite, WR.Seq, WR.Run_Number"
'
'ElseIf frmWLPressureData.CurrentType = "LWDP" Then
'   Me.Caption = "LWD - Select Logging Run"
'
'   sSql = " SELECT  WP.Project_Name, W.Well, WH.ServiceDate as Dates, Null as Suite, WH.Well_ID as Seq, WH.RunNo as Run_Number, WH.ToolString_Desc as Tool_String,  "
'   sSql = sSql & " WH.LWDHeader_ID as WHAuto, WPD.WRAuto, W.Seq, ST.HoleID, ST.ParentHoleId,ST.WellType,ST.Sidetrack,W.Project_ID "
'   sSql = sSql & " FROM LWD_Header WH "
'   sSql = sSql & "   INNER JOIN Wireline_Pressure_Data_Table WPD ON WH.LWDHeader_ID = WPD.WRAuto "
'   sSql = sSql & "   INNER JOIN tblSideTrack ST ON WH.Hole_ID = ST.HoleID "
'   sSql = sSql & "   INNER JOIN Well_Table W ON ST.WellID = W.Seq "
'   sSql = sSql & "   INNER JOIN Well_Projects WP ON W.Project_ID = WP.Project_ID"
'
'   ' ## Adding this filter for security purposes to prevent users from having access
'   ' ## to wells that they are not authorized to view. (Rob Francis May 25, 2006)
'   sSql = sSql & " INNER JOIN Well_User_Sec"
'   sSql = sSql & " ON W.Seq = Well_User_Sec.Well_ID"
'   sSql = sSql & " WHERE (Well_User_Sec.Sec_User = '" & modMain.gUserID & "')"
'
'   sSql = sSql & " GROUP BY WP.Project_Name,W.Well, WH.ServiceDate, WH.Well_ID, WH.RunNo, WH.ToolString_Desc, WH.LWDHeader_ID, WPD.WRAuto,"
'   sSql = sSql & " W.Seq , ST.HoleId, ST.ParentHoleID, ST.WellType, ST.Sidetrack, W.Project_ID "
'   sSql = sSql & " ORDER BY WP.Project_Name,W.Well,ST.HoleID, WH.Well_ID, WH.RunNo "
'End If
   

   
  mrs_Well.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly
  Set mrs_Well.ActiveConnection = Nothing
  RWEB_Close

  Set rs_clone = mrs_Well.Clone
  
  'wyn 31/07/2003
  'Set mrs_Well = Nothing
  'Set mrs_Well = mdiGeois.rsWell.Clone
   
  TreeView1.Nodes.Clear
  Set nodX = TreeView1.Nodes.Add(, , "root", "Projects", "PClosed")
  nodX.ExpandedImage = "POpen"
  nodX.Expanded = False
  
  db_Load_Projects
  db_Load_WellSecurity

' populate all nodes at root
   intSumberId = 1
   
   Do While Not mrs_Well.EOF
      sThisSumber = mrs_Well.fields("Sumber").value
      sThisWellID = mrs_Well.fields("Seq").value
      sThisHoleID = mrs_Well.fields("HoleID").value
      sThisSuiteID = mrs_Well.fields("WHAuto").value
      sThisRunID = mrs_Well.fields("WRAuto").value

      If sOldHoleID <> sThisHoleID Then   'mrs_Well.Fields("Seq").Value Then
         'Add complete path

         NodeKey = "Z" & CStr(sThisHoleID)  'mrs_Well.Fields("HoleID").Value)

         If mrs_Well.fields("Sidetrack").value Then
            sHoleName = mrs_Well.fields("WellType").value & ""
            Set nodX = TreeView1.Nodes.Add("root", tvwChild, NodeKey, sHoleName, "closed")
            nodX.Tag = "ST"
         Else
            If UCase(mrs_Well.fields("WellType").value & "") = "MAIN" Then
               Set nodX = TreeView1.Nodes.Add("root", tvwChild, NodeKey, mrs_Well.fields("Well").value, "closed")
            Else
               Set nodX = TreeView1.Nodes.Add("root", tvwChild, NodeKey, mrs_Well.fields("Well").value & " " & mrs_Well.fields("WellType").value, "closed")
            End If
            nodX.Tag = "Main"
         End If
         nodX.EnsureVisible
         sOldSumber = ""
      End If

      If sOldSumber <> sThisSumber Then
         NodeKeySumber = "S" & sThisSumber & CStr(sThisHoleID)
         If sThisSumber = "Wireline" Then
            Set nodX = TreeView1.Nodes.Add(NodeKey, tvwChild, NodeKeySumber, sThisSumber, "wireline")
         Else
            Set nodX = TreeView1.Nodes.Add(NodeKey, tvwChild, NodeKeySumber, sThisSumber, "lwd")
         End If
         nodX.Tag = "Sumber"
         sOldSumber = sThisSumber
      End If
         
         
      If sOldSuiteID <> sThisSuiteID Then
         If mrs_Well.fields("Suite").value <> "None" Then
            NodeKeySuite = "S" & CStr(sThisSuiteID)
            If sThisSumber = "Wireline" Then
               Set nodX = TreeView1.Nodes.Add(NodeKeySumber, tvwChild, NodeKeySuite, "Suite " & mrs_Well.fields("Suite").value, "wireline")
            Else
               Set nodX = TreeView1.Nodes.Add(NodeKeySumber, tvwChild, NodeKeySuite, "Suite " & mrs_Well.fields("Suite").value, "lwd")
            End If
            nodX.Tag = "Suite"
            sOldSuiteID = sThisSuiteID
         Else
            If sOldRunID <> sThisRunID Then
               If sThisSumber = "Wireline" Then
                  Set nodX = TreeView1.Nodes.Add(NodeKeySumber, tvwChild, "R" & CStr(sThisRunID), "Run " & mrs_Well.fields("Run_Number").value, "wireline")
               Else
                  Set nodX = TreeView1.Nodes.Add(NodeKeySumber, tvwChild, "R" & CStr(sThisRunID), "Run " & mrs_Well.fields("Run_Number").value, "lwd")
               End If
               nodX.Tag = "Run"
               sOldRunID = sThisRunID
            End If
         End If
      End If

      If mrs_Well.fields("Suite").value <> "None" Then
         If sOldRunID <> sThisRunID Then
            If sThisSumber = "Wireline" Then
               Set nodX = TreeView1.Nodes.Add(NodeKeySuite, tvwChild, "R" & CStr(sThisRunID), "Run " & mrs_Well.fields("Run_Number").value, "wireline")
            Else
               Set nodX = TreeView1.Nodes.Add(NodeKeySuite, tvwChild, "R" & CStr(sThisRunID), "Run " & mrs_Well.fields("Run_Number").value, "lwd")
            End If
            nodX.Tag = "Run"
            sOldRunID = sThisRunID
         End If
      End If
      
      
'   If mrs_Well.fields("Suite").value <> "None" Then
'      If sOldRunID <> sThisRunID Then
'            Set nodX = TreeView1.Nodes.Add(NodeKeySuite, tvwChild, "R" & CStr(sThisRunID), "Run " & mrs_Well.fields("Run_Number").value, "closed")
'            nodX.Tag = "Run"
'            sOldRunID = sThisRunID
'      End If
'   End If
      
      

'      If sOldSuiteID <> sThisSuiteID Then
'         On Error Resume Next
'         Set nodX = TreeView1.Nodes.Add(NodeKey, tvwChild, "S" & CStr(sThisSuiteID), "Suite " & mrs_Well.fields("Suite").value, "closed")
'
'         If Err.Number <> 0 Then
'            Set nodX = TreeView1.Nodes("S" & CStr(sThisSuiteID))
'         End If
'         On Error GoTo err_handler
'         nodX.Tag = "Suite"
'         sOldSuiteID = sThisSuiteID
'      End If
'
'      If sOldRunID <> sThisRunID Then
'         Set nodX = TreeView1.Nodes.Add("S" & CStr(sThisSuiteID), tvwChild, "R" & CStr(sThisRunID), "Run " & mrs_Well.fields("Run_Number").value, "closed")
'         nodX.Tag = "Run"
'         sOldRunID = sThisRunID
'      End If

      
      sOldWellID = sThisWellID
      sOldHoleID = sThisHoleID
      
      

      intSumberId = intSumberId + 1

    mrs_Well.MoveNext
  Loop
   
   
   
'   Do While Not mrs_Well.EOF
'      sThisSumber = mrs_Well.fields("Sumber").value
'      sThisWellID = mrs_Well.fields("Seq").value
'      sThisHoleID = mrs_Well.fields("HoleID").value
'
''      MsgBox (mrs_Well.fields("Run_Number").value & " " & mrs_Well.fields("Suite").value)
''      If frmWLPressureData.CurrentType = "WIRELINEP" Then
''         sThisSuiteID = mrs_Well.fields("WHAuto").value
''      End If
'
'      sThisSuiteID = mrs_Well.fields("WHAuto").value
'      sThisRunID = mrs_Well.fields("WRAuto").value
'
''      If sOldWellID <> sThisWellID Then 'mrs_Well.Fields("Seq").Value Then
''         'Add complete path
''
''         NodeKey = "Z" & CStr(sThisHoleID) 'mrs_Well.Fields("HoleID").Value)
''         If UCase(mrs_Well.Fields("WellType").Value & "") = "MAIN" Then
''            Set nodX = TreeView1.Nodes.Add("root", tvwChild, NodeKey, mrs_Well.Fields("Well").Value, "closed")
''         Else
''            Set nodX = TreeView1.Nodes.Add("root", tvwChild, NodeKey, mrs_Well.Fields("Well").Value & " " & mrs_Well.Fields("WellType").Value, "closed")
''         End If
''         nodX.Tag = "Main"
''
''         'nodX.EnsureVisible
''      End If
'
'
'
'      'MsgBox ("Hole ID" & CStr(sThisHoleID))
'      If sOldHoleID <> sThisHoleID Then   'mrs_Well.Fields("Seq").Value Then
'         'Add complete path
'
'         NodeKey = "Z" & CStr(sThisHoleID)  'mrs_Well.Fields("HoleID").Value)
'
'         If mrs_Well.fields("Sidetrack").value Then
'            sHoleName = mrs_Well.fields("WellType").value & ""
'            Set nodX = TreeView1.Nodes.Add("root", tvwChild, NodeKey, sHoleName, "closed")
'            nodX.Tag = "ST"
'         Else
'            If UCase(mrs_Well.fields("WellType").value & "") = "MAIN" Then
'               Set nodX = TreeView1.Nodes.Add("root", tvwChild, NodeKey, mrs_Well.fields("Well").value, "closed")
'            Else
'               Set nodX = TreeView1.Nodes.Add("root", tvwChild, NodeKey, mrs_Well.fields("Well").value & " " & mrs_Well.fields("WellType").value, "closed")
'            End If
'            nodX.Tag = "Main"
'         End If
'         nodX.EnsureVisible
'         'sOldHoleID = sThisHoleID
'
'         If sOldSumber <> sThisSumber Then
'            NodeKey = "S" & CStr(sThisSumber) & CStr(intSumberId)   'mrs_Well.Fields("HoleID").Value)
'            Set nodX = TreeView1.Nodes.Add("root", tvwChild, NodeKey, sThisSumber, "closed")
'         End If
'      End If
'
'
'
'
'      'MsgBox ("Suite")
'      If sOldSuiteID <> sThisSuiteID Then
'         'NodeKey = "Z" & CStr(sThisSuiteID)
'         On Error Resume Next
'         Set nodX = TreeView1.Nodes.Add(NodeKey, tvwChild, "S" & CStr(sThisSuiteID), "Suite " & mrs_Well.fields("Suite").value, "closed")
'
'         If Err.Number <> 0 Then
'            Set nodX = TreeView1.Nodes("S" & CStr(sThisSuiteID))
'         End If
'         On Error GoTo err_handler
'         nodX.Tag = "Suite"
'         'nodX.EnsureVisible
'         sOldSuiteID = sThisSuiteID
'      End If
'
'      'MsgBox ("Run ID")
'      If sOldRunID <> sThisRunID Then
'         Set nodX = TreeView1.Nodes.Add("S" & CStr(sThisSuiteID), tvwChild, "R" & CStr(sThisRunID), "Run " & mrs_Well.fields("Run_Number").value, "closed")
'         nodX.Tag = "Run"
'         'nodX.EnsureVisible
'         sOldRunID = sThisRunID
'      End If
'
''      If frmWLPressureData.CurrentType = "WIRELINEP" Then
''         If sOldSuiteID <> sThisSuiteID Then
''            'NodeKey = "Z" & CStr(sThisSuiteID)
''            On Error Resume Next
''            Set nodX = TreeView1.Nodes.Add(NodeKey, tvwChild, "S" & CStr(sThisSuiteID), "Suite " & mrs_Well.fields("Suite").value, "closed")
''            If Err.Number <> 0 Then
''               Set nodX = TreeView1.Nodes("S" & CStr(sThisSuiteID))
''            End If
''            On Error GoTo err_handler
''            nodX.Tag = "Suite"
''            'nodX.EnsureVisible
''            sOldSuiteID = sThisSuiteID
''         End If
''
''         If sOldRunID <> sThisRunID Then
''            Set nodX = TreeView1.Nodes.Add("S" & CStr(sThisSuiteID), tvwChild, "R" & CStr(sThisRunID), "Run " & mrs_Well.fields("Run_Number").value, "closed")
''            nodX.Tag = "Run"
''            'nodX.EnsureVisible
''            sOldRunID = sThisRunID
''         End If
''
''      ElseIf frmWLPressureData.CurrentType = "LWDP" Then
''         If sOldRunID <> sThisRunID Then
''            On Error Resume Next
''            Set nodX = TreeView1.Nodes.Add(NodeKey, tvwChild, "R" & CStr(sThisRunID), "Run " & mrs_Well.fields("Run_Number").value, "closed")
''            If Err.Number <> 0 Then
''               Set nodX = TreeView1.Nodes("R" & CStr(sThisRunID))
''            End If
''            On Error GoTo err_handler
''            nodX.Tag = "Run"
''            sOldRunID = sThisRunID
''         End If
''      End If
'
'
'
'
'      sOldWellID = sThisWellID
'      sOldHoleID = sThisHoleID
'      sOldSumber = sThisSumber
'
'      intSumberId = intSumberId + 1
'
''This puts well in
'''''''    NodeKey = "Z" & CStr(mrs_Well.Fields("HoleID").Value)
''''''''   if hole type is sidetrack node label is sidetrack name
''''''''   if main hole, label has well name
'''''''    If mrs_Well.Fields("Sidetrack").Value Then
'''''''      sHoleName = mrs_Well.Fields("WellType").Value & ""
'''''''      Set nodX = TreeView1.Nodes.Add("root", tvwChild, NodeKey, sHoleName, "closed")
'''''''      nodX.Tag = "ST"
'''''''      'Debug.Print "Root Node: " & sHoleName & " NodeKey: " & NodeKey
'''''''    Else
'''''''      If UCase(mrs_Well.Fields("WellType").Value & "") = "MAIN" Then
'''''''         Set nodX = TreeView1.Nodes.Add("root", tvwChild, NodeKey, mrs_Well.Fields("Well").Value, "closed")
'''''''      Else
'''''''         Set nodX = TreeView1.Nodes.Add("root", tvwChild, NodeKey, mrs_Well.Fields("Well").Value & " " & mrs_Well.Fields("WellType").Value, "closed")
'''''''      End If
'''''''      nodX.Tag = "Main"
'''''''
'''''''      'Debug.Print "Root Node: " & mdiGeois.rsWell!WellName & " NodeKey: " & NodeKey
'''''''    End If
'    'wyn 11/08/2003
'    'nodX.ExpandedImage = "open"
'
'    'nodX.EnsureVisible
'
''''    If WellAuthorisation(mrs_Well.Fields("Seq").Value) = True Then
''''      If WellID = mrs_Well.Fields("Seq").Value And HoleId = mrs_Well.Fields("HoleID").Value Then
''''          nodX.Selected = True
'''''          Current.Well.Name = mrs_Well!WellName
''''          If bAuthorizedDemo Then
''''              If UCase(Left(Current.Well.Name, 12)) = "EXAMPLE WELL" Then
''''                  bWriteOK = True
''''              Else
''''                  bWriteOK = False
''''              End If
''''          End If
'''''          If mrs_Well!Type Then
'''''              Current.Well.Name = Current.Well.Name & " " & sHoleName
'''''          End If
'''''          Set mdiGeois.CurrentNode = nodX
''''          mnuOK = True
'''''          UpdateParentHoles
''''      End If
''''    End If
'    mrs_Well.MoveNext
'  Loop
 
 
 
 
 
  'wyn 30/07/2003
  Set rs_Recordset = mrs_Well.Clone
  ProjectChildNodes rs_Recordset
  
  'MsgBox ("Lolos 1")
  
' assign sidetracks as child nodes
  mrs_Well.Filter = "Sidetrack=True"
  Do While Not mrs_Well.EOF
    If Not IsNull(mrs_Well.fields("ParentHoleId").value) Then
      rs_clone.Filter = "HoleId=" & SqlChar(mrs_Well.fields("ParentHoleId").value)
      If Not rs_clone.EOF Then
        mblnSkipCheckNode = True
        NodeKey = "Z" & CStr(mrs_Well.fields("HoleId").value)
        Set nodX = TreeView1.Nodes(NodeKey)
        NodeKey = "Z" & CStr(rs_clone.fields("HoleId").value)
        Set nodX.parent = TreeView1.Nodes(NodeKey)
        nodX.parent.Sorted = True
        If WellAuthorisation(mrs_Well.fields("Seq").value) = True Then
            If Mid$(nodX.Key, 2) = CStr(Current.Well.HoleID) Then
              nodX.EnsureVisible
              nodX.Selected = True
'              Set mdiGeois.CurrentNode = nodX
            End If
        End If
  '     If nodX.Children = 0 Then nodX.Image = "leaf"
         mblnSkipCheckNode = False
      End If
    End If
    mrs_Well.MoveNext
  Loop
  mrs_Well.Filter = ""
  
  'MsgBox ("Lolos 2")
  
'  If mdiGeois.CurrentNode.Key = "root" Then
'    mdiGeois.mnuFileDelete.Enabled = False
'    mdiGeois.mnuDeleteSideTrack.Enabled = False
' '  mdiGeois.mnuEditSideTrack.Enabled = False
' '  mdiGeois.mnuNewSideTrack.Enabled = False
'    btnOK.Enabled = False
'  Else
'    mdiGeois.mnuNewSideTrack.Enabled = bWriteOK 'True
'    If mdiGeois.CurrentNode.Tag = "Main" Then
'      mdiGeois.mnuFileDelete.Enabled = bWriteOK 'True
'      mdiGeois.mnuDeleteSideTrack.Enabled = False
'    Else
'      mdiGeois.mnuFileDelete.Enabled = False
'      mdiGeois.mnuDeleteSideTrack.Enabled = bWriteOK 'True
'    End If
    btnOK.Enabled = True
'  End If
  Screen.MousePointer = vbDefault
'  mdiGeois.tbr Main.Buttons("btnOpenWell").Value = tbrPressed
'  mdiGeois.tbr Main.Buttons("btnOpenWell").Image = "imgClosedFldr" 'mdiGeois.tbr Main.i
  TreeView1.Nodes("root").Expanded = True
  
  Set SelectedNode = Nothing


   szSelectID = Split(SelectID, ",")
   For lVar = LBound(szSelectID) To UBound(szSelectID)
      
      On Error Resume Next 'Ignore errors if runs not exist
      TreeView1.Nodes("R" & szSelectID(lVar)).CHECKED = True
      TreeView1.Nodes("R" & szSelectID(lVar)).EnsureVisible
      
      On Error GoTo err_handler
      
      'If rs_LoggingSuite.Fields("WRAuto").Value = szSelectID(lVar) Then
      '   AA(nSelect, 2) = True
      '   Exit For
      'Else
      '   AA(nSelect, 2) = False
      'End If
   Next

'  ChangeSelectedNode TreeView1.SelectedItem
  'wyn 31/07/03
'  CurrentProject
'  AssignWellSecurity
  
  
  On Error Resume Next
  TreeView1.SetFocus
    On Error GoTo 0
  

 ' If mdiGeois.rsWell.RecordCount > 0 Then
 '
 '       Set rsHole = mdiGeois.rsWell.Fields("Hole").Value
 '       SelectWell_Result = OK
 '       lstSelectWell.Clear
 '       k = 0
 '       For i = 1 To mdiGeois.rsWell.RecordCount
 '         For j = 1 To rsHole.RecordCount
 '           sItem = Trim(mdiGeois.rsWell!Well)
 '           If rsHole!WellType <> "Main" Then sItem = sItem & " " & rsHole!WellType
 '           lstSelectWell.AddItem sItem, k
 '           If WellID = mdiGeois.rsWell!Seq And HoleId = rsHole!HoleId Then
 '             lstSelectWell.Selected(k) = True
 '           End If
 '           k = k + 1
 '           ReDim Preserve wid(4, k)
 '           wid(1, k) = mdiGeois.rsWell!Seq
 '           wid(2, k) = rsHole!HoleId
 '           wid(3, k) = IIf(rsHole!WellType = "Main", 1, 0)
 '           wid(4, k) = rsHole!WellType
 '           rsHole.MoveNext
 '         Next
 '         mdiGeois.rsWell.MoveNext
 '       Next
 '   End If

 '   btnOK.Enabled = lstSelectWell.ListIndex >= 0
 
     
'Dim sMsg As String
'Dim i As Integer
Dim bNothing As Boolean
  
'    bNothing = True
'    If Not mrs_Well Is Nothing Then
'        If mrs_Well.State = adStateOpen Then
'            If mrs_Well.RecordCount > 0 Then
'                bNothing = False
'            End If
'        End If
'    End If
'
'    If bNothing Then
'        Screen.MousePointer = vbDefault
'
'        mdiGeois.mnuNewSideTrack.Enabled = False
'
'        If bWriteOK Then
'            sMsg = "No wells in database.  Do you wish to create one now?"
'            i = MsgBox(sMsg, vbYesNo + vbQuestion, "No wells in database")
'            If i = vbYes Then
'                mdiGeois.mnuFileNew_Click
'            End If
'        End If
'    Else
'        mdiGeois.mnuNewSideTrack.Enabled = bWriteOK
'    End If
    
    
'    mdiGeois.StatusBar1.Panels("pnlWell").Text = Current.Well.Name
'    Call ShowWellPanel
'    mdiGeois.WellSelected (mnuOK)

exit_sub:
    ReleaseObject rs_clone
    RWEB_Close
    Screen.MousePointer = vbDefault
    Exit Sub
  
err_handler:
    ThisModule = Me.Name & ".ReLoad"
    LogError Err.Number, Err.Description, ThisModule
    'Resume exit_sub
Resume Next
End Sub

Private Sub ChangeSelectedNode(newnode As Node)

   If Not SelectedNode Is Nothing Then
      If SelectedNode.Tag <> "P" Then
         Set nodY = SelectedNode
         SelectedNode.Image = "closed"
         SelectedNode.ExpandedImage = "open"
         nodY.Image = "closed"
         nodY.ExpandedImage = "open"
      Else
         SelectedNode.Image = "PClosed"
         SelectedNode.ExpandedImage = "POpen"
      End If
   End If
   
   Set SelectedNode = newnode
   
   If Not SelectedNode Is Nothing Then
      If SelectedNode.Tag <> "P" Then
         If Not nodY Is Nothing Then
            nodY.Image = "closed"
            nodY.ExpandedImage = "open"
         End If
         SelectedNode.Image = "selected_closed"
         SelectedNode.ExpandedImage = "selected_open"
      Else
         SelectedNode.Image = "PClosed"
         SelectedNode.ExpandedImage = "POpen"
         If Not nodY Is Nothing Then
            If nodY.Tag <> "P" Then
               nodY.Image = "selected_closed"
               nodY.ExpandedImage = "selected_open"
            End If
         End If
      End If
    End If
    
End Sub

Private Sub btnClose_Click()
   Unload Me
End Sub

Private Sub btnOK_Click()

Dim lVar As Long
Dim nNodes As Long
Dim oNode As MSComctlLib.Node

   On Error GoTo err_handler
   
   SelectID = ""
    
   nNodes = TreeView1.Nodes.Count
   For Each oNode In TreeView1.Nodes
      If oNode.CHECKED Or oNode.Key = "R" & sMustSelectID Then
         If oNode.Tag = "Run" Then
            If Not Len(SelectID) = 0 Then
               SelectID = SelectID & ","
            End If
            SelectID = SelectID & Mid$(oNode.Key, 2)
         End If
      End If
      
   Next
   
   ok = True
   
   If optSplit(0).value Then GroupSeries = 0    'Well
   If optSplit(1).value Then GroupSeries = 1    'Hole
   
   If optSplit(2).value Then GroupSeries = 2    'Suite
   If optSplit(3).value Then GroupSeries = 3    'Run

   sStatusFilter = cboStatus.Text

exit_sub:
   ReleaseObject oNode
   Unload Me
   Exit Sub

err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".btnOK_Click"
   Resume exit_sub
      
'
'On Error GoTo err_handler
'
'
'Dim iResponse, iCheck As Integer
'Dim bMain As Boolean
'Dim sSQL As String
'Dim sSetting As String
'
'    If InStr(1, UCase(cnRweb.Properties("Data Provider")), "ORA") > 0 Then
'      mrs_Well.Filter = "[Hole_ID]=" & SqlGUID(Mid$(mdiGeois.CurrentNode.Key, 2))
'    Else
'      mdiGeois.rsWell.Filter = "[Hole_ID]=" & SqlChar(Mid$(mdiGeois.CurrentNode.Key, 2))
'    End If
'
'   If mdiGeois.CurrentNode.Tag <> "P" Then
'
'       'wyn 05/08/2003 - Well authorisation
'       If WellAuthorisation(mdiGeois.rsWell![Well_ID]) = False Then
'         MsgBox "You are not authorised!" & vbNewLine & "Please consult with your Administrator or Operations Geologist.", vbOKOnly + vbExclamation, "Well Security"
'         'mdiGeois.mnuFileCopyWell.Enabled = False 'bWriteOK
'         Exit Sub
'       End If
'
'       ShowStatus ("Setting current Well...")
'
'       WellID = mdiGeois.rsWell![Well_ID]
'       HoleId = mdiGeois.rsWell![Hole_ID]
'       Current.Well.Name = mdiGeois.rsWell!WellName
'
'
'      If bAuthorizedDemo Then
'          If UCase(Left$(Current.Well.Name, 12)) <> "EXAMPLE WELL" Then
'              bWriteOK = False
'          Else
'              bWriteOK = True
'          End If
'      End If
'
'      mdiGeois.mnuFileCopyWell.Enabled = bWriteOK
'
'       If mdiGeois.rsWell!Type Then
'           Current.Well.Name = Current.Well.Name & " " & mdiGeois.rsWell!Hole
'       Else
'           If UCase(mdiGeois.rsWell!Hole) <> "MAIN" Then
'               Current.Well.Name = Current.Well.Name & " " & mdiGeois.rsWell!Hole
'           End If
'       End If
'
'
'     ' mdiGeois.StatusBar1.Panels("pnlWell").Text = Current.Well.Name
'       Current.Well.Type = mdiGeois.rsWell!Hole & ""
'       bWellOpen = True
'
'       OpenSettingsRS sLocalPath
'       UpdateSettingInRS App.Title, "Settings", "Current Well", WellID
'       UpdateSettingInRS App.Title, "Settings", "Current Hole", HoleId
'
'      'OpenSettingsRS
'      sSetting = GetSettingFromRS(App.Title, "WellSketchGasCurve", HoleId, "0")
'      If Val(sSetting) = 1 Then
'         UpdateSettingInRS App.Title, "WellSketchGasCurve", HoleId, "1"
'         mdiGeois.mnuFileWellSketchShowGas.CHECKED = False
'         mdiGeois.mnuFileWellSketchShowMLGas.CHECKED = True
'      Else
'         UpdateSettingInRS App.Title, "WellSketchGasCurve", HoleId, "0"
'         mdiGeois.mnuFileWellSketchShowGas.CHECKED = True
'         mdiGeois.mnuFileWellSketchShowMLGas.CHECKED = False
'      End If
'
'       SaveSettingsRS
'       CloseSettingsRS
'
'       UpdateParentHoles
'       mdiGeois.WellSelected (True)
'
'       ChangeSelectedNode TreeView1.SelectedItem
'
'       'MsgBox "" & Trim(Current.Well.Name) & " has been activated."
'
'       ShowStatus ("")
'       TreeView1.SetFocus
'
'      'Update Well Sketch
'      If Not IsFormLoaded("frmWellSketch") Then
'         If MsgBox("The Well Sketch is not open. Would you like to open the Well Sketch window now?", vbYesNoCancel, "Well Sketch") <> vbYes Then
'            GoTo exit_sub
'         End If
'      End If
'
'      Screen.MousePointer = vbHourglass
'      ShowStatus ("Updating Well Sketch...")
'      'If IsFormLoaded("frmWellSketch") Then
'         With frmWellSketch
'            .GetWellData
'            .GetFormationData
'            .GetCasingData
'            .GetPlugData
'            .GetTargetData
'
'            .GetLoggingData
'            .GetCoringData
'            .GetCuttingsData
'            .GetGasData
'            .GetBitRunData
'            .GetLWDData
'
'            .GetMudData
'
'            .GetLessonData
'
'            .DetermineDepthScale
'
'            .DrawSketch .picSketch
'         End With
'      'End If
'   Else
'      'wyn 30/07/2003
'      ChangeSelectedNode TreeView1.SelectedItem
'   End If
'
'   'wyn 31/07/03
'   CurrentProject
'
'exit_sub:
'   Screen.MousePointer = vbDefault
'   ShowStatus ("Ready")
'  Exit Sub
'
'err_handler:
'    ThisModule = Me.Name & ".btnOK_Click"
'    LogError Err.Number, Err.Description, ThisModule
'    Resume Next 'exit_sub
'
End Sub



Private Sub Form_DblClick()
'DoEvents
'Unload Me
'Exit Sub

End Sub

Private Sub Form_Initialize()
    Set SelectedNode = Nothing
End Sub


Private Sub Form_Load()
   On Error GoTo err_handler
    
   FontFormControls Me
   
   Me.Icon = mdiGeois.Icon
    
   ok = False
   optSplit(GroupSeries).value = True

'   btnOK.Move (Screen.TwipsPerPixelX * 2), 0, btnOK.Width, Picture1.ScaleHeight 'Me.Height - 760 ' Picture1.Top + (Screen.TwipsPerPixelY * 3) ', btnOK.Width, btnOK.Height
    
    'Me.Move 0, 0, mdiGeois.ScaleWidth / 5, _
        mdiGeois.Height - mdiGeois.StatusBar1.Height - mdiGeois.picToolBar.Height - 600
'   If (mdiGeois.ScaleWidth / 5) > 2505 Then
'      Me.Move 0, 0, 2505, mdiGeois.ScaleHeight
'   Else
'      Me.Move 0, 0, mdiGeois.ScaleWidth / 5, mdiGeois.ScaleHeight
'   End If
  
    ' mdiGeois.scmdOpenWell.Enabled = False
    ' mdiGeois.tbr Main.Buttons("btnOpenWell").Enabled = False

   With cboStatus
      .Clear
      .AddItem "<Not Filtered>"
      .AddItem "Valid"
      .AddItem "Tight"
      .AddItem "Dry"
      .AddItem "Seal Failure"
      .AddItem "Aborted"
      .AddItem "Super Charged"
   End With
   
   On Error Resume Next
   If sStatusFilter <> "" Then
      cboStatus.Text = sStatusFilter
   End If
   
   If cboStatus.ListIndex = -1 Then
      cboStatus.ListIndex = 0
   End If
   
   TreeView1.HideSelection = False
   Set TreeView1.ImageList = ImageList1
   
   Set SelectedNode = Nothing
    
   ReLoad

    
exit_sub:
   Exit Sub
    
err_handler:
   'ThisModule = Me.Name & ".Form_Load"
   LogError Err.Number, Err.Description, Me.Name & ".Form_Load"
   Resume exit_sub
Resume
End Sub

Private Sub Form_Resize()
   If WindowState <> vbMinimized Then
      'TreeView1.Move 0, 0, Me.Width, Me.Height - Picture1.Height - 375
      'btnOK.Move 30, Me.Height - 760, btnOK.Width, btnOK.Height
      'TreeView1.Move 0, 0, Me.ScaleWidth, Me.ScaleHeight - Picture1.Height  '- 375
      TreeView1.Move 0, 0, ListView1.Left, Me.ScaleHeight - Picture1.Height  '- 375
      'btnOK.Move 30, Me.ScaleHeight - 760, btnOK.Width, btnOK.Height
      
      picGroupFilter.Top = 0
      picGroupFilter.Left = ListView1.Left
      
      'ListView1.Move ListView1.Left, 0, Me.ScaleWidth, Me.ScaleHeight - Picture1.Height    '- 375
      ListView1.Move ListView1.Left, picGroupFilter.Height, Me.ScaleWidth - ListView1.Left, Me.ScaleHeight - picGroupFilter.Height - Picture1.Height     '- 375
      picGroupFilter.Width = ListView1.Width
   
   End If
  
End Sub

Private Sub Form_Unload(Cancel As Integer)
'Dim sSQL As String
  
'    mdiGeois.tbr Main.Buttons("btnOpenWell").Value = tbrUnpressed
'    mdiGeois.tbr Main.Buttons("btnOpenWell").Image = "imgOpenFldr"
    On Error Resume Next
  
 '  mdiGeois.scmdOpenWell.Enabled = True
 '  mdiGeois.tbrMain.Buttons("btnOpenWell").Enabled = True
  
End Sub



Private Sub ListView1_DblClick()
'ReLoad
End Sub

Private Sub TreeView1_AfterLabelEdit(Cancel As Integer, NewString As String)
   Cancel = True
End Sub

Private Sub TreeView1_BeforeLabelEdit(Cancel As Integer)
   Cancel = True
End Sub

Private Sub TreeView1_Collapse(ByVal Node As MSComctlLib.Node)
   'wyn 06/08/2003
   TreeView1_NodeClick Node
End Sub

Private Sub TreeView1_DblClick()
'    If TreeView1.SelectedItem.Key <> "root" Then
'        btnOK_Click
'    End If
End Sub

Private Sub TreeView1_Expand(ByVal Node As MSComctlLib.Node)
   
   TreeView1_NodeClick Node
   
   'wyn 30/07/2003
   If Node.Tag = "P" Then
      ChangeSelectedNode Node
   End If
   
   'TreeView1_NodeClick Node
End Sub

Private Sub TreeView1_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
   TreeView1_BeforeLabelEdit Cancel
End Sub

Private Sub TreeView1_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
   TreeView1_BeforeLabelEdit Cancel
On Error Resume Next
   TreeView1.Nodes("R" & sMustSelectID).CHECKED = True
'   TreeView1.Nodes(1).e
On Error GoTo 0
End Sub


Private Sub TreeView1_NodeCheck(ByVal Node As MSComctlLib.Node)
Dim oNode As MSComctlLib.Node
Dim colNodes As Collection
Static bInHere As Boolean

   If bInHere Then
      Exit Sub
   End If
   
   DoEvents
   
   bInHere = True
   
   On Error GoTo err_handler
   
   If Node.Key = "R" & sMustSelectID Then
      If Node.CHECKED = False Then
         Node.CHECKED = True
         GoTo exit_sub
      End If
   End If
   
   If Node.Key = "root" Then
      For Each oNode In TreeView1.Nodes
         oNode.CHECKED = Node.CHECKED
         If oNode.Key = "R" & sMustSelectID Then
            If oNode.CHECKED = False Then
               oNode.CHECKED = True
            End If
         End If
      Next
   Else
      'Traverse the nodes
      'oNode.CHECKED = Node.CHECKED
      Set colNodes = New Collection
      
      Set oNode = Node 'Me.tvwReport.Nodes("DOCROOT")
      
      Do While (Not oNode Is Nothing)
         
         oNode.CHECKED = Node.CHECKED
         If oNode.Key = "R" & sMustSelectID Then
            If oNode.CHECKED = False Then
               oNode.CHECKED = True
            End If
         End If
         
         If Not (oNode.Child Is Nothing) Then
            colNodes.Add oNode.Key
            Set oNode = oNode.Child
         ElseIf Not (oNode.Next Is Nothing) And (oNode <> Node) Then
            Set oNode = oNode.Next
         Else
            If colNodes.Count > 0 Then
               Do While colNodes.Count > 0
                  'If colNodes.Count > 0 Then
                     Set oNode = TreeView1.Nodes(colNodes(colNodes.Count))
                     colNodes.Remove colNodes.Count
                     If oNode = Node Then
                        Set oNode = Nothing
                     Else
                        If Not (oNode.Next Is Nothing) Then
                           Set oNode = oNode.Next
                           Exit Do
                        Else
                           Set oNode = Nothing
                        End If
                     End If
                  'Else
                  '   Set oNode = Nothing
                  'End If
               Loop
            Else
               Set oNode = Nothing
            End If
         End If
         
         'iLevel = colNodes.Count
         
      Loop
   
   End If

exit_sub:
   On Error Resume Next
   TreeView1.Nodes("R" & sMustSelectID).CHECKED = True
   TreeView1.Refresh
   bInHere = False
   TreeView1.Nodes("R" & sMustSelectID).CHECKED = True
   Exit Sub
   
err_handler:
   Resume exit_sub
End Sub


Private Sub TreeView1_NodeClick(ByVal Node As MSComctlLib.Node)
  
'  Set mdiGeois.CurrentNode = Node
  
  If Node.Key = "root" Then
'    mdiGeois.mnuFileDelete.Enabled = False
'    mdiGeois.mnuDeleteSideTrack.Enabled = False
  ' mdiGeois.mnuEdit.Enabled = False
  ' mdiGeois.mnuEditSideTrack.Enabled = False
'    mdiGeois.mnuNewSideTrack.Enabled = False
  ' mdiGeois.mnuFileCopyWell.Enabled = False
    
    'btnOK.Enabled = False
  ElseIf Node.Tag = "P" Then
   'wyn 31/07/2003
'   mdiGeois.mnuFileDelete.Enabled = False
'   mdiGeois.mnuDeleteSideTrack.Enabled = False
  Else
      'wyn 06/08/2003 - Well authorisation
'      If mblnSkipCheckNode = False Then
'         'WellSecurity_CheckNode
'         WellSecurity_CheckNode Node
'         If gblnWellAuthorisation = False Then
'            'MsgBox "You are not authorised!" & vbNewLine & "Please consult with your Administrator or Operations Geologist.", vbOKOnly + vbExclamation, "Well Security"
'            mdiGeois.mnuFileDelete.Enabled = False
'            mdiGeois.mnuDeleteSideTrack.Enabled = False
'            Node.Image = "noEntry"
'            mdiGeois.mnuFileExport.Enabled = False
'            mdiGeois.mnuEditDrillData.Enabled = False
'            mdiGeois.mnuEditGasData.Enabled = False
'            mdiGeois.mnuEditLWD.Enabled = False
'
''            mdiGeois.mnuFileCopyWell.Enabled = False
'
'            'Exit Sub
'         End If
'      End If
      
'    If gblnWellAuthorisation = True Then
'      mdiGeois.mnuNewSideTrack.Enabled = bWriteOK 'True
'      If Node.Tag = "Main" Then
'        mdiGeois.mnuFileDelete.Enabled = bWriteOK 'True
'        mdiGeois.mnuDeleteSideTrack.Enabled = False
'      Else
'        mdiGeois.mnuFileDelete.Enabled = False
'        mdiGeois.mnuDeleteSideTrack.Enabled = bWriteOK 'True
'      End If
'      btnOK.Enabled = True
'      mdiGeois.mnuFileExport.Enabled = True
'      mdiGeois.mnuEditDrillData.Enabled = True
'      mdiGeois.mnuEditGasData.Enabled = True
'      mdiGeois.mnuEditLWD.Enabled = True
''      mdiGeois.mnuFileCopyWell.Enabled = bWriteOK
'   End If
  End If
  
  ' mdiGeois.mnuDeleteSideTrack.Enabled = True
  ' mdiGeois.mnuNewSideTrack.Enabled = True
  ' mdiGeois.mnuEdit.Enabled = True
  ' mdiGeois.mnuEditSideTrack.Enabled = True
  
'   If Mid$(Node.Key, 2) = HoleId Then
'     mdiGeois.WellSelected True
'   Else
'     mdiGeois.WellSelected False
'   End If
   
Dim objColHeader As MSComctlLib.ColumnHeader
Dim objListItem As MSComctlLib.ListItem
Dim sSql As String
Dim ors As ADODB.Recordset
Dim objListSubItem As MSComctlLib.ListSubItem
Dim oCU As PDSIUOM.UOM

        'ListView1.ColumnHeaderIcons = 'imgSort
        ListView1.ColumnHeaders.Clear
        ListView1.ListItems.Clear
        ListView1.Visible = True
        
        ListView1.View = lvwReport ''vwDatabase
        'If ListView1.View = lvwIcon Then
            ListView1.Sorted = False
        'Else
        '    ListView1.Sorted = True
        'End If
        ListView1.Arrange = lvwAutoTop
        ListView1.LabelWrap = True 'False
        ListView1.ToolTipText = "" 'Fart"
        Set objColHeader = ListView1.ColumnHeaders.Add(, , "Pretest Number", , lvwColumnLeft)
        'ListView1.ColumnHeaders.Add , , ""  'Empty one
        
        ListView1.ColumnHeaders.Add , , "TVDSS", , lvwColumnRight ', "imgTable"
        ListView1.ColumnHeaders.Add , , "FSIP", , lvwColumnRight ', "imgTable"
        ListView1.ColumnHeaders.Add , , "Hydrostatic", , lvwColumnRight ', "imgTable"
        
        DoEvents
        
      If Left$(Node.Key, 1) = "R" Then
         
         Set oCU = New PDSIUOM.UOM
         
         oCU.Load cnRweb.connectionString, Cur_DisplayUnit
         
         'R{8D0107DA-527F-4CC3-B8D8-CCE816B21979}
         sSql = "SELECT * FROM Wireline_Pressure_Data_Table"
         sSql = sSql & " WHERE WRAuto = " & SqlChar(Mid$(Node.Key, 2))
         sSql = sSql & " ORDER BY Pretest_Number "
         Set ors = New ADODB.Recordset
         RWEB_Open
         ors.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
         Set ors.ActiveConnection = Nothing
         RWEB_Close
   
   
           
           'If (objParentNode.ForeColor = lPubColr) Then
           '    bDBPublished = True
           '    Set objMrgArticles = aRep.ReplicationDatabases(sDatabase).MergePublications(sDatabase & "_Pub").MergeArticles
           'End If
           
         Do While Not ors.EOF
           'For Each objTable In objServer.Databases(sDatabase).Tables
            
            'Set objListItem = ListView1.ListItems.Add() ',  objTable.Name, objTable.Name, "imgTable", "imgTable")
            If Not IsNull(ors.fields("Pretest_Number").value) Then
               Set objListItem = ListView1.ListItems.Add(, , ors.fields("Pretest_Number").value) ',  objTable.Name, objTable.Name, "imgTable", "imgTable")
            Else
               Set objListItem = ListView1.ListItems.Add()
            End If
   '         If bDBPublished = True Then
   '             Set objMrgArticle = Nothing
   '             On Error Resume Next
   '             Set objMrgArticle = objMrgArticles(objTable.Name)
   '             On Error GoTo 0
   '             If Not (objMrgArticle Is Nothing) Then
   '                 objListItem.Icon = "imgTableShared"
   '                 objListItem.SmallIcon = "imgTableShared"
   '             End If
   '         End If
            
            Set objListSubItem = objListItem.ListSubItems.Add(, , Format$(oCU.getX("Wireline_Pressure_Data_Table", "Pretest_Depth_TVDSS", ors.fields("Pretest_Depth_TVDSS").value), "0.00")) '""'objTable.Owner)
            Set objListSubItem = objListItem.ListSubItems.Add(, , Format$(oCU.getX("Wireline_Pressure_Data_Table", "FSIP_psia", ors.fields("FSIP_psia").value), "0.00"))
            Set objListSubItem = objListItem.ListSubItems.Add(, , Format$(oCU.getX("Wireline_Pressure_Data_Table", "Hydrostatic_After_psia", ors.fields("Hydrostatic_After_psia").value), "0.00"))
            
            ors.MoveNext
         Loop
      End If
      
'        ListView1.Arrange = lvwNone
'        Dim style As Long
'        style = GetWindowLong(ListView1.hWnd, GWL_STYLE)
'        style = style And Not (128 + 4)
'        style = &H52100248
'        Call SetWindowLong(ListView1.hWnd, GWL_STYLE, style)
'
'
'        Call lvAutosizeControl(ListView1)
  
End Sub


Private Sub db_Load_Projects()
'==============================================================================
'Description: Load Projects from the database
'
'Date             Programmer     Comments
'30/07/2003       Wei Nang       Initial Creation
'==============================================================================

Dim NodeKey As String
Dim sProject_Name As String
Dim sSql As String
Dim rs_Recordset As ADODB.Recordset
Dim rs_Well As ADODB.Recordset

On Error GoTo err_handler
    
   'Clear Recordset if it is already set
   Set rs_Recordset = Nothing
  
   'sSQL = "Select Project_ID, Project_Name "

   sSql = "Select * " _
         & "From Well_Projects " _
         & "order by Project_Name"
  
   RWEB_Open
   Set rs_Recordset = Nothing
   Set rs_Recordset = New ADODB.Recordset
   rs_Recordset.CursorLocation = adUseClient
   rs_Recordset.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
   'rs_Recordset.Open sSQL, cnRweb, adOpenStatic, adLockOptimistic, adCmdText
   Set rs_Recordset.ActiveConnection = Nothing
   RWEB_Close
   
   Set mrs_Projects = Nothing
   Set mrs_Projects = rs_Recordset.Clone
   
   Set rs_Well = Nothing
  
   sSql = "Select *  " _
         & "From Well_Table "
  
   RWEB_Open
   Set rs_Well = Nothing
   Set rs_Well = New ADODB.Recordset
   rs_Well.CursorLocation = adUseClient
   rs_Well.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
   Set rs_Well.ActiveConnection = Nothing
   RWEB_Close

   rs_Recordset.MoveFirst
   Do While Not rs_Recordset.EOF
       NodeKey = "Z" & rs_Recordset.fields("Project_ID").value
       sProject_Name = rs_Recordset.fields("Project_Name").value
       rs_Well.Filter = adFilterNone
       rs_Well.Filter = "Project_ID =" & SqlChar(rs_Recordset.fields("Project_ID").value)
       If Not (rs_Well.EOF And rs_Well.BOF) Then
         Set nodX = TreeView1.Nodes.Add("root", tvwChild, NodeKey, sProject_Name, "POpen")
       Else
         Set nodX = TreeView1.Nodes.Add("root", tvwChild, NodeKey, sProject_Name, "PClosed")
       End If
       rs_Well.Filter = adFilterNone
       nodX.Tag = "P"
       'Debug.Print "Project_Name: " & sProject_Name & " Project_ID: " & NodeKey
       rs_Recordset.MoveNext
   Loop

   Set rs_Recordset = Nothing
   
exit_sub:
    RWEB_Close
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".db_Load_Projects"
    Resume exit_sub

End Sub

Private Sub ProjectChildNodes(prs_recordset As ADODB.Recordset)
'==============================================================================
'Description: Assigned Well and sidetrack to project nodes.
'
'Date             Programmer     Comments
'30/07/2003       Wei Nang       Initial Creation
'==============================================================================

Dim NodeKey As String

On Error GoTo err_handler


   prs_recordset.MoveFirst
   Do While Not prs_recordset.EOF
      
      'Debug.Print prs_recordset.Fields("WellName").Value
      If Not IsNull(prs_recordset.fields("Project_ID").value) Then
         'Well with assigned to project.
         NodeKey = "Z" & CStr(prs_recordset.fields("HoleID").value)
         Set nodX = TreeView1.Nodes(NodeKey)
         NodeKey = "Z" & CStr(prs_recordset.fields("Project_ID").value)
         Set nodX.parent = TreeView1.Nodes(NodeKey)
         
         nodX.parent.Sorted = True
         If WellAuthorisation(prs_recordset.fields("Seq").value) = True Then
            If Mid$(nodX.Key, 2) = CStr(Current.Well.HoleID) Then
               nodX.EnsureVisible
               nodX.Selected = True
'               Set mdiGeois.CurrentNode = nodX
            End If
         End If
         'nodX.ExpandedImage = "open"
     End If
     'Debug.Print "Well Name: " & prs_recordset.Fields("WellName").Value & " Nodekey: " & NodeKey
     prs_recordset.MoveNext
   Loop
   

exit_sub:
    'RWEB_Close
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".db_Load_Projects"
    Resume exit_sub
Resume Next
End Sub

Private Sub CurrentProject()
'==============================================================================
'Description: Current Project setting
'
'Date             Programmer     Comments
'1/08/2003        Wei Nang       Initial Creation
'==============================================================================

On Error GoTo err_handler

   gblnWellAuthorisation = False
  'wyn 31/07/03
  If Not SelectedNode Is Nothing Then
'      If TreeView1.SelectedItem.Tag = "P" Then
'         sProjectID = Right(TreeView1.SelectedItem.Key, Len(TreeView1.SelectedItem.Key) - 1)
'         sProjectName = TreeView1.SelectedItem.Text
'         Debug.Print "Current Project Name/ReLoad tag P: " & sProjectName
'      Else
      If TreeView1.SelectedItem.Tag <> "P" Then
         'From HoleID get current ProjectID
         mrs_Well.Filter = adFilterNone
         mrs_Well.Filter = "Hole_ID =" & SqlChar(Right(TreeView1.SelectedItem.Key, Len(TreeView1.SelectedItem.Key) - 1))
         
         If Not IsNull(mrs_Well.fields("Project_ID").value) Then
            Current.Project.ID = mrs_Well.fields("Project_ID").value
            mrs_Projects.Filter = adFilterNone
            mrs_Projects.Filter = "Project_ID =" & SqlChar(Current.Project.ID)
            Current.Project.Name = mrs_Projects.fields("Project_Name").value
            Cur_DisplayUnit = mrs_Projects.fields("Project_Units_ID").value
            mrs_Projects.Filter = adFilterNone
            
            ' Get current output units display setting
            'Cur_DisplayUnit = GetSettingFromRS(App.Title, "Settings", "UnitsOfMeasure", "")
            If Cur_DisplayUnit = "" Then
               Cur_DisplayUnit = "MetricUnits_Id"
               UpdateSettingInRS App.Title, "Settings", "UnitsOfMeasure", "MetricUnits_Id"
            End If
    
            UpdateUnitsMenu
            UpdateUOM_Setting
    
            'Debug.Print "Current Project Name/ReLoad: " & sProjectName
         Else
            MsgBox "Unexpected error.  Invalid data.  Please contact Petroleum Data Systems International Pty Ltd.", vbExclamation + vbOKOnly, "Error"
            Current.Project.ID = ""
            Current.Project.Name = ""
         End If
         
         gblnWellAuthorisation = WellAuthorisation(mrs_Well!Well_ID)
         
         mrs_Well.Filter = adFilterNone
      End If
   End If
exit_sub:
    mrs_Well.Filter = adFilterNone
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".CurrentProject"
    Resume exit_sub

End Sub

Private Sub UpdateUOM_Setting()
    OpenSettingsRS sLocalPath
    UpdateSettingInRS App.Title, "Settings", "UnitsOfMeasure", Cur_DisplayUnit
    SaveSettingsRS
    CloseSettingsRS

    UpdateParentHoles

   'Update Well Sketch
   Screen.MousePointer = vbHourglass
   ShowStatus ("Updating Well Sketch...")
   If IsFormLoaded("frmWellSketch") Then
      With frmWellSketch
         .GetWellData
         .GetFormationData
         .GetCasingData
         .GetPlugData
         .GetTargetData
         
         .GetBitRunData
         .GetLoggingData
         .GetCoringData
         .GetCuttingsData
         .GetLithoData 'ARS-20131007
         .GetFTIRData   'ARS-20140514
         .GetGasData
         .GetLWDData
         .GetMudData
         
         .GetLessonData
         
         
         .DetermineDepthScale
         
         .DrawSketch .picSketch
      End With
   End If
   Screen.MousePointer = vbDefault
   ShowStatus ("Ready")

End Sub


Private Function WellAuthorisation(ps_WellID As String) As Boolean
'==============================================================================
'Description: check for well authorisation
'
'Returns:   true - if user has been assigned to the well.
'Date             Programmer     Comments
'5/08/2003        Wei Nang       Initial Creation
'==============================================================================

Dim rs_Recordset As ADODB.Recordset
Dim lbln_Return As Boolean

On Error GoTo err_handler
    
   lbln_Return = False
   Set rs_Recordset = Nothing
   Set rs_Recordset = mrs_WellSecurity.Clone
   rs_Recordset.Filter = adFilterNone
   rs_Recordset.Filter = "Sec_User = " & SqlChar(gUserID) & " AND " & "Well_ID = " & SqlChar(ps_WellID)
   
   If Not (rs_Recordset.EOF And rs_Recordset.BOF) Then
      lbln_Return = True
   End If
    
   rs_Recordset.Filter = adFilterNone
   WellAuthorisation = lbln_Return
   
exit_function:
    Set rs_Recordset = Nothing
    RWEB_Close
    Exit Function
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".WellAuthorsation"
    WellAuthorisation = False
    Resume exit_function

End Function

Private Sub db_Load_WellSecurity()
'==============================================================================
'Description: Load Well Security information
'
'Date             Programmer     Comments
'04/08/2003       Wei Nang       Initial Creation
'==============================================================================

Dim sSql As String
Dim rs_Recordset As ADODB.Recordset

On Error GoTo err_handler
    
   'Clear Recordset if it is already set
   Set rs_Recordset = Nothing
  
   sSql = "select Well_User_ID, Well_ID, Sec_User " _
         & "from Well_User_Sec "

   RWEB_Open
   Set rs_Recordset = Nothing
   Set rs_Recordset = New ADODB.Recordset
   rs_Recordset.CursorLocation = adUseClient
   rs_Recordset.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
   'rs_Recordset.Open sSQL, cnRweb, adOpenStatic, adLockOptimistic, adCmdText
   Set rs_Recordset.ActiveConnection = Nothing
   RWEB_Close
   
   Set mrs_WellSecurity = rs_Recordset.Clone
   
exit_sub:
    Set rs_Recordset = Nothing
    RWEB_Close
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".db_Load_WellSecurity"
    Resume exit_sub

End Sub


Private Sub WellSecurity_CheckNode(pNode As Node)
'==============================================================================
'Description: Check well security for current selected node
'
'Date             Programmer     Comments
'6/08/2003        Wei Nang       Initial Creation
'11/08/2003       Wei Nang       added pNode parameter
'==============================================================================

On Error GoTo err_handler

   gblnWellAuthorisation = False
   
  'wyn 31/07/03
  If mdiGeois.CurrentNode.Tag <> "P" Then
      'From HoleID get current WellID
      mrs_Well.Filter = adFilterNone
      'mrs_Well.Filter = "Hole_ID =" & SqlChar(Right(TreeView1.SelectedItem.Key, Len(TreeView1.SelectedItem.Key) - 1))
      mrs_Well.Filter = "Hole_ID =" & SqlChar(Right(pNode.Key, Len(pNode.Key) - 1))
      
      gblnWellAuthorisation = WellAuthorisation(mrs_Well!Well_ID)
      
      mrs_Well.Filter = adFilterNone
   End If

exit_sub:
    mrs_Well.Filter = adFilterNone
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".WellSecurity_CheckNode"
    Resume exit_sub

End Sub

Private Sub AssignWellSecurity()
'==============================================================================
'Description: set up the well bmp on the tree diagram with no entry sign
'
'Date             Programmer     Comments
'11/08/2003        Wei Nang       Initial Creation
'==============================================================================

Dim li_NodeCount As Integer
Dim li_NodeIndex As Integer
Dim li_Count As Integer

Dim ls_Nodekey As String
Dim lnod_X As Node

Dim ls_GUID As String
Dim sSql As String

On Error GoTo err_handler
   
   'loop tree to update changes
   li_NodeCount = TreeView1.Nodes.Count
   For li_Count = 1 To li_NodeCount
   
      Set lnod_X = TreeView1.Nodes(li_Count)
      
      If lnod_X.Tag <> "" Then
         If lnod_X.Tag <> "P" Then
            ls_Nodekey = lnod_X.Key
            ls_Nodekey = Right(ls_Nodekey, Len(ls_Nodekey) - 1)
            
            'From HoleID get current WellID
            mrs_Well.Filter = adFilterNone
            mrs_Well.Filter = "Hole_ID =" & SqlChar(ls_Nodekey)
         
            If WellAuthorisation(mrs_Well!Well_ID) = False Then
               'user is not assigned to Well
               lnod_X.Image = "noEntry"
   '         Else
   '            'user is assigned to Well
   '            lnod_X.Image = "closed"
            End If
         End If
      End If
      
      mrs_Well.Filter = adFilterNone
      'Debug.Print "lnod_X.Node = " & lnod_X.Index & ":" & lnod_X.Text & ":" & lnod_X.Tag & ":" & lnod_X.Image
   Next


exit_sub:
   mrs_Well.Filter = adFilterNone
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".AssignWellSecurity"
  Resume exit_sub

End Sub




