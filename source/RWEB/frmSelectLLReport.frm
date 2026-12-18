VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "mscomctl.OCX"
Begin VB.Form frmSelectLLReport 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Select Lessons Learned Reports"
   ClientHeight    =   5265
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   6030
   Icon            =   "frmSelectLLReport.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5265
   ScaleWidth      =   6030
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CheckBox chkFilterCategory 
      Caption         =   "Filter Category"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   270
      TabIndex        =   5
      Top             =   4860
      Visible         =   0   'False
      Width           =   1395
   End
   Begin VB.CommandButton btnPreview 
      Caption         =   "Preview"
      Height          =   375
      Left            =   4815
      TabIndex        =   14
      Top             =   315
      Width           =   1095
   End
   Begin VB.Frame Frame1 
      Caption         =   "Select Report Type"
      Height          =   4545
      Left            =   120
      TabIndex        =   1
      Top             =   210
      Width           =   4455
      Begin MSComctlLib.TreeView trvWells 
         Height          =   3405
         Left            =   120
         TabIndex        =   2
         Top             =   270
         Width           =   4215
         _ExtentX        =   7435
         _ExtentY        =   6006
         _Version        =   393217
         Indentation     =   441
         LabelEdit       =   1
         Style           =   7
         Checkboxes      =   -1  'True
         ImageList       =   "ImageList1"
         Appearance      =   1
      End
      Begin VB.OptionButton optPrint 
         Caption         =   "Print Lessons by FORMATION for Selected Wells"
         Height          =   375
         Index           =   3
         Left            =   150
         TabIndex        =   4
         Top             =   4050
         Width           =   4095
      End
      Begin VB.OptionButton optPrint 
         Caption         =   "Print Lessons by CATEGORY for Selected Wells"
         Height          =   375
         Index           =   2
         Left            =   150
         TabIndex        =   3
         Top             =   3690
         Width           =   4095
      End
   End
   Begin VB.CommandButton btnClose 
      Caption         =   "Close"
      Height          =   375
      Left            =   4800
      TabIndex        =   0
      Top             =   4380
      Width           =   1095
   End
   Begin MSComctlLib.ProgressBar prgBar 
      Height          =   255
      Left            =   135
      TabIndex        =   13
      Top             =   4950
      Visible         =   0   'False
      Width           =   5775
      _ExtentX        =   10186
      _ExtentY        =   450
      _Version        =   393216
      Appearance      =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   4800
      Top             =   3480
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      MaskColor       =   16711935
      UseMaskColor    =   0   'False
      _Version        =   393216
   End
   Begin VB.Frame fraCategoryFilter 
      Height          =   1485
      Left            =   120
      TabIndex        =   6
      Top             =   4890
      Visible         =   0   'False
      Width           =   5775
      Begin VB.ComboBox cboMinor 
         Height          =   315
         Left            =   1710
         Style           =   2  'Dropdown List
         TabIndex        =   12
         Top             =   1020
         Width           =   3915
      End
      Begin VB.ComboBox cboMain 
         Height          =   315
         Left            =   1710
         Style           =   2  'Dropdown List
         TabIndex        =   10
         Top             =   660
         Width           =   3915
      End
      Begin VB.ComboBox cboPrimary 
         Height          =   315
         Left            =   1710
         Style           =   2  'Dropdown List
         TabIndex        =   8
         Top             =   300
         Width           =   3915
      End
      Begin VB.Label lblMinor 
         Caption         =   "Minor Category"
         Height          =   195
         Left            =   150
         TabIndex        =   11
         Top             =   1080
         Width           =   1545
      End
      Begin VB.Label lblMain 
         Caption         =   "Main Category"
         Height          =   195
         Left            =   150
         TabIndex        =   9
         Top             =   720
         Width           =   1545
      End
      Begin VB.Label lblPrimary 
         Caption         =   "Primary Category"
         Height          =   195
         Left            =   150
         TabIndex        =   7
         Top             =   360
         Width           =   1545
      End
   End
End
Attribute VB_Name = "frmSelectLLReport"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Dim ThisModule As String
Dim nodX As Node
Dim oNode As MSComctlLib.Node
Dim SelectedNode As Node

Dim colPrimary As Collection
Dim colMain As Collection
Dim colMinor As Collection


'========================================================================
'btnClose_Click
'
'Desc: Closes the report form
'Pre Nov 18, 2005: Created by Mike
'Dec 5, 2005: Documentation (Rob)
'========================================================================
Private Sub btnClose_Click()

    On Error GoTo err_handler
    Unload Me

exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".btnClose_Click"
  Resume exit_sub
End Sub


'========================================================================
'btnPreview_Click
'
'Desc: Creates a preview
'Pre Nov 18, 2005: Created by Mike
'Dec 5, 2005: Documentation (Rob)
'========================================================================
Private Function SplitConnectionString(ByVal connectionString As String, ByVal Key As String) As String
    Dim keyLocation As Integer
    Dim valueLocation As Integer
    Dim semicolonLocation As Integer
    
    keyLocation = InStr(connectionString, Key)
    valueLocation = InStr(keyLocation, connectionString, "=") + 1
    semicolonLocation = InStr(valueLocation, connectionString, ";")
    SplitConnectionString = Mid(connectionString, valueLocation, semicolonLocation - valueLocation)
End Function

Private Sub btnPreview_Click()
   Dim rwebReportingPath As String
   Dim dataSource As String
   Dim initialCatalog As String
   Dim userId As String
   Dim password As String
   Dim startTime As Date
   Dim strWaitMessage As String
   Dim i As Integer
   Dim holeIdMulti As String
   
   i = 1
   holeIdMulti = ""
   For Each oNode In trvWells.Nodes
        'Don't add the node for "All Wells" as this does not correspond directly to a well
        'in the database
        If Not oNode.Text = "All Wells" Then
            If oNode.CHECKED Then
                If i = 1 Then
                    'holeIdMulti = " " & SqlReportChar(oNode.Key) & ""
                    holeIdMulti = "" & Replace(Replace(SqlReportChar(oNode.Key), "'", ""), "'", "") & ""
                Else
                    'holeIdMulti = holeIdMulti & "|" & SqlReportChar(oNode.Key) & " "
                    holeIdMulti = holeIdMulti & "|" & Replace(Replace(SqlReportChar(oNode.Key), "'", ""), "'", "") & ""
                End If
                i = i + 1
            End If
        End If
    Next
   
   dataSource = SplitConnectionString(cnRweb.connectionString, "Data Source")
   initialCatalog = SplitConnectionString(cnRweb.connectionString, "Initial Catalog")
   userId = SplitConnectionString(cnRweb.connectionString, "User ID")
   password = SplitConnectionString(cnRweb.connectionString, "Password")
   
   If optPrint(2).value = True Then
      rwebReportingPath = GetReporterPath & " ""DataSource=" & dataSource & """ ""Database=" & initialCatalog & """ ""UserID=" & userId & """ ""Password=" & password & """ ""UserLogin=" & objCurrentUser.User & """ ""HoleID=" & LCase(Current.Well.HoleID) & """ ""WellID=" & LCase(Current.Well.ID) & """ ""HoleIdMulti=" & LCase(holeIdMulti) & """ ""DefaultReport=Default_Lessons_Learned_by_Category.rwx"" ""CategoryTemplate=RWEB5"" ""SourceDefaultTemplate=LessonsLearnedCategory"" ""LastUomFromRWeb5=" & Cur_DisplayUnit & """ "
   ElseIf optPrint(3).value = True Then
      rwebReportingPath = GetReporterPath & " ""DataSource=" & dataSource & """ ""Database=" & initialCatalog & """ ""UserID=" & userId & """ ""Password=" & password & """ ""UserLogin=" & objCurrentUser.User & """ ""HoleID=" & LCase(Current.Well.HoleID) & """ ""WellID=" & LCase(Current.Well.ID) & """ ""HoleIdMulti=" & LCase(holeIdMulti) & """ ""DefaultReport=Default_Lessons_Learned_By_Formation.rwx"" ""CategoryTemplate=RWEB5"" ""SourceDefaultTemplate=LessonsLearnedFormation"" ""LastUomFromRWeb5=" & Cur_DisplayUnit & """ "
   End If
   
   rwebReportingPath = Replace(rwebReportingPath, "{", "")
   rwebReportingPath = Replace(rwebReportingPath, "}", "")
   
   Shell rwebReportingPath, vbNormalFocus
   startTime = Now
   
   strWaitMessage = WaitUntilWindowIsOpen("R-WEB Reporting", 30)
   
   Screen.MousePointer = vbDefault
   

'    'show the progress bar
'    prgBar.Visible = True
'    prgBar.value = 10
'
'    'create the appropriate preview
'    If optPrint(2).value = True Then PreviewByCategory
'    If optPrint(3).value = True Then PreviewByFormation
'
'    ReleaseObject frmCRViewer
End Sub


Private Sub cboMain_Click()
   GetMinorCategory
End Sub


Private Sub cboPrimary_Click()
   GetMainCategory
End Sub



Private Sub chkFilterCategory_Click()
Dim bVal As Boolean

   bVal = chkFilterCategory.value = vbChecked
   
   fraCategoryFilter.Enabled = bVal
   
   lblPrimary.Enabled = bVal
   lblMain.Enabled = bVal
   lblMinor.Enabled = bVal
   
   cboPrimary.Enabled = bVal
   cboMain.Enabled = bVal
   cboMinor.Enabled = bVal
   
End Sub



'========================================================================
'Form_Load
'
'Desc: When the form loads, initialises all the necessary parameters,
'      including determining which wells are to be shown and adding them
'      to a tree view as individual nodes.
'Pre Nov 18, 2005: Created by Mike
'Dec 2, 2005: Added WHERE clause to limit wells shown to match security (Rob)
'Dec 5, 2005: Documentation (Rob)
'========================================================================
Private Sub Form_Load()
  Dim sSql As String, sMsg As String, sItem As String
  Dim i As Long, j As Long, k As Long
  Dim rs_clone As ADODB.Recordset
  Dim NodeKey As String
  Dim sHoleName As String
  Dim mnuOK As Boolean
  
  'set the fonts for this form
  modMain.FontFormControls Me
  
  mnuOK = False
    
  'Set option to default value
  optPrint(2).value = True
  
  'Make sure the recordset is not set to anything
  If Not mdiGeois.rsWell Is Nothing Then
    'Close the recordset gracefully if it is open
    If mdiGeois.rsWell.State = adStateOpen Then
      mdiGeois.rsWell.Close
      Set mdiGeois.rsWell = Nothing
    End If
  End If
  
  'Create a new recordset
  Set mdiGeois.rsWell = New ADODB.Recordset
  
  'Check that the database connection state is open and otherwise opens it
  modMain.RWEB_Open
  
  'Set the SQL statement to extract all wells that the user has security access to
  'Note that because we are relying on the results being unique, the DISTINCT keyword
  'is used within the statement. This will slow down the result when thousands of wells
  'are contained within a single database but should otherwise be almost unnoticeable.
  sSql = "SELECT DISTINCT    Well_Table.Well AS WellName, " _
   & "               tblSideTrack.Sidetrack AS Type, " _
   & "               tblSideTrack.WellType AS Hole, " _
   & "               tblSideTrack.WellID AS Well_Id, " _
   & "               tblSideTrack.HoleID AS Hole_Id, " _
   & "               tblSideTrack.ParentHoleId AS Parent_Id " _
   & "    FROM       (tblSideTrack " _
   & "INNER JOIN     Well_Table " _
   & "ON             tblSideTrack.WellID = Well_Table.Seq " _
   & "INNER JOIN     Well_User_Sec " _
   & "ON             Well_Table.Seq = Well_User_Sec.Well_ID) " _
   & "WHERE          (Well_User_Sec.Sec_User = '" & modMain.gUserID & "') " _
   & "ORDER BY       Well_Table.Well, tblSideTrack.WellType"
  
  'Populate the recordset based on our SQL statement
  mdiGeois.rsWell.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly
  Set mdiGeois.rsWell.ActiveConnection = Nothing
  
  'Check that the database connection state is closed and otherwise closes it
  modMain.RWEB_Close

  'Create a working copy of the recordset
  Set rs_clone = mdiGeois.rsWell.Clone
    
  'Initialise the tree view to be used in the form display
  trvWells.Nodes.Clear
  Set nodX = trvWells.Nodes.Add(, , "root", "All Wells")
  nodX.Expanded = False
  
  'set the current node to point to the "All Wells" top level node
  Set mdiGeois.CurrentNode = nodX
  
  
  'Loop through all the entries in the recordset and add them
  'as individual nodes in the tree view
  Do While Not mdiGeois.rsWell.EOF
    NodeKey = mdiGeois.rsWell!Hole_ID
'   if hole type is sidetrack, then node label is sidetrack name
'   if main hole, label has well name

    'set the hole name
    If IsNull(mdiGeois.rsWell.fields("Hole").value) Then
        sHoleName = ""
    Else
        sHoleName = mdiGeois.rsWell.fields("Hole").value
    End If

    If mdiGeois.rsWell!Type Then
      Set nodX = trvWells.Nodes.Add("root", tvwChild, NodeKey, sHoleName)
      nodX.Tag = "ST"
    Else
      If UCase(mdiGeois.rsWell.fields("Hole").value) = "MAIN" Then
         'Add the node as a main well
         Set nodX = trvWells.Nodes.Add("root", tvwChild, NodeKey, mdiGeois.rsWell!WellName)
      Else
         'Add the node as a sidetrack(?)
         Set nodX = trvWells.Nodes.Add("root", tvwChild, NodeKey, mdiGeois.rsWell!WellName & " " & sHoleName)
      End If
      nodX.Tag = "Main"
    End If
    'nodX.ExpandedImage = "open"
    'nodX.EnsureVisible
    If Current.Well.ID = mdiGeois.rsWell!Well_ID And Current.Well.HoleID = mdiGeois.rsWell!Hole_ID Then
      nodX.Selected = True
      Current.Well.Name = mdiGeois.rsWell!WellName
      If mdiGeois.rsWell!Type Then
        Current.Well.Name = Current.Well.Name & " " & sHoleName
      End If
      Set mdiGeois.CurrentNode = nodX
      mnuOK = True
      modMain.UpdateParentHoles
    End If
    mdiGeois.rsWell.MoveNext
  Loop
 
   
  
' assign sidetracks as child nodes
  mdiGeois.rsWell.Filter = "Type=True"
  Do While Not mdiGeois.rsWell.EOF
    If Not IsNull(mdiGeois.rsWell!Parent_Id) Then
      rs_clone.Filter = "Hole_Id=" & SqlChar(mdiGeois.rsWell!Parent_Id)
      If Not rs_clone.EOF Then
        NodeKey = mdiGeois.rsWell!Hole_ID
        Set nodX = trvWells.Nodes(NodeKey)
        NodeKey = rs_clone!Hole_ID
        Set nodX.parent = trvWells.Nodes(NodeKey)
        nodX.parent.Sorted = True
        If nodX.Key = Current.Well.HoleID Then
          nodX.EnsureVisible
          nodX.Selected = True
          Set mdiGeois.CurrentNode = nodX
          
        End If
        
  '     If nodX.Children = 0 Then nodX.Image = "leaf"
      End If
    End If
    mdiGeois.rsWell.MoveNext
  Loop
  mdiGeois.rsWell.Filter = ""
    

  Screen.MousePointer = vbDefault
  trvWells.Nodes("root").Expanded = True
  
  Set SelectedNode = Nothing
  ChangeSelectedNode trvWells.SelectedItem
  
  On Error Resume Next
  trvWells.SetFocus
    On Error GoTo 0
  

   GetPrimaryCategory

exit_sub:
    
   chkFilterCategory.value = vbUnchecked
   chkFilterCategory_Click
   
    ReleaseObject rs_clone
    RWEB_Close
    Screen.MousePointer = vbDefault
    Exit Sub
  
err_handler:
    ThisModule = Me.Name & ".Form.Load"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub
End Sub



Private Sub ChangeSelectedNode(newnode As Node)
    If Not SelectedNode Is Nothing Then
        SelectedNode.Image = "closed"
        SelectedNode.ExpandedImage = "open"
    End If
    Set SelectedNode = newnode
    If Not SelectedNode Is Nothing Then
        'SelectedNode.Image = "selected_closed"
        'SelectedNode.ExpandedImage = "selected_open"
    End If
End Sub

Private Sub trvWells_BeforeLabelEdit(Cancel As Integer)
   Cancel = True
End Sub

Private Sub trvWells_Click()
'    Set SelectedNode = trvWells.SelectedItem
End Sub

Private Sub trvWells_NodeCheck(ByVal Node As MSComctlLib.Node)
    If Node.Key = "root" Then
        'If trvWells.Nodes("root").CHECKED = True Then
            For Each oNode In trvWells.Nodes
                oNode.CHECKED = Node.CHECKED
            Next
        'ElseIf trvWells.Nodes("root").CHECKED = False Then
        '    For Each oNode In trvWells.Nodes
        '        oNode.CHECKED = False
        '    Next
        'End If
    End If
End Sub


Private Sub GetPrimaryCategory()
Dim rs As ADODB.Recordset
Dim sSql As String
Dim lOldCursor As Long

   lOldCursor = Screen.MousePointer
   
   cboPrimary.Clear
   cboMain.Clear
   cboMinor.Clear
   
   Set colPrimary = New Collection
   
   sSql = "SELECT CatID,CatName "
   sSql = sSql & " FROM LU_Cat_Primary "
   sSql = sSql & " ORDER BY CatSeqNo "
   
   Set rs = New ADODB.Recordset
   RWEB_Open
   rs.CursorLocation = adUseClient
   rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   RWEB_Close
   
   If rs.State = adStateOpen Then
      Do While Not rs.EOF
         cboPrimary.AddItem rs.fields("CatName").value
         colPrimary.Add rs.fields("CatID").value
         rs.MoveNext
      Loop
   End If
   
exit_sub:
   ReleaseObject rs
   RWEB_Close
   Screen.MousePointer = lOldCursor
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".GetPrimaryCategory"
   Resume exit_sub
   
End Sub


Private Sub GetMainCategory()
Dim rs As ADODB.Recordset
Dim sSql As String
Dim lOldCursor As Long

   lOldCursor = Screen.MousePointer
   
   cboMain.Clear
   cboMinor.Clear
   
   Set colMain = New Collection
   Set colMinor = New Collection
   
   If cboPrimary.ListIndex < 0 Then
      GoTo exit_sub
   End If
   
   sSql = "SELECT CatMainID,CatMainName "
   sSql = sSql & " FROM LU_Cat_Main "
   sSql = sSql & " WHERE CatID = " & SqlGUID(colPrimary(cboPrimary.ListIndex + 1))
   sSql = sSql & " ORDER BY CatMainSeqNo "
   
   Set rs = New ADODB.Recordset
   RWEB_Open
   rs.CursorLocation = adUseClient
   rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   RWEB_Close
   
   If rs.State = adStateOpen Then
      Do While Not rs.EOF
         cboMain.AddItem rs.fields("CatMainName").value
         colMain.Add rs.fields("CatMainID").value
         rs.MoveNext
      Loop
   End If
   
exit_sub:
   ReleaseObject rs
   RWEB_Close
   Screen.MousePointer = lOldCursor
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".GetMainCategory"
   Resume exit_sub
   
End Sub


Private Sub GetMinorCategory()
Dim rs As ADODB.Recordset
Dim sSql As String
Dim lOldCursor As Long

   lOldCursor = Screen.MousePointer
   
   cboMinor.Clear
   
   Set colMinor = New Collection
   
   If cboMain.ListIndex < 0 Then
      GoTo exit_sub
   End If
   
   
   sSql = "SELECT CatMinorID,CatMinorName "
   sSql = sSql & " FROM LU_Cat_Minor "
   sSql = sSql & " WHERE CatMainID =" & SqlGUID(colMain(cboMain.ListIndex + 1))
   sSql = sSql & " ORDER BY CatMinorSeqNo "
   
   Set rs = New ADODB.Recordset
   RWEB_Open
   rs.CursorLocation = adUseClient
   rs.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   RWEB_Close
   
   If rs.State = adStateOpen Then
      Do While Not rs.EOF
         cboMinor.AddItem rs.fields("CatMinorName").value
         colMinor.Add rs.fields("CatMinorID").value
         rs.MoveNext
      Loop
   End If
   
exit_sub:
   ReleaseObject rs
   RWEB_Close
   Screen.MousePointer = lOldCursor
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".GetMinorCategory"
   Resume exit_sub
   
End Sub


'========================================================================
'PreviewByFormation
'
'Desc: Creates the preview report based on formation
'Dec 5, 2005: Created by Rob by breaking a huge procedure into several
'smaller subroutines that are more easily digestable(able to be followed).
'========================================================================
Private Sub PreviewByFormation()
Dim i As Integer
Dim icount As Integer
Dim sMsg As String
Dim sSql As String

    'Print Lessons Learned for Selected Wells by Formation
    prgBar.Visible = True
    prgBar.value = 10
    ShowStatus ("Loading Lessons Learned Report...")
    Screen.MousePointer = vbHourglass
    sSql = ""
    prgBar.value = 30
    i = 1
    icount = 0
    For Each oNode In trvWells.Nodes
        If oNode.CHECKED Then
            icount = icount + 1
        End If
    Next
        
        'The following condition is commented out due to the security hole it represents. Users could
        'previously generate a report and access information on wells to which they have no security
        'rights. (Rob Francis)
'        If trvWells.Nodes("root").CHECKED = True Then
'            sSQL = ""
'        Else
    For Each oNode In trvWells.Nodes
        'Don't add the node for "All Wells" as this does not correspond directly to a well
        'in the database
        If Not oNode.Text = "All Wells" Then
            If oNode.CHECKED Then
                If i = 1 Then
                    sSql = "({tblSidetrack.HoleID}=" & SqlReportChar(oNode.Key) & ") "
                Else
                    sSql = sSql & "OR ({tblSidetrack.HoleID}=" & SqlReportChar(oNode.Key) & ") "
                End If
                i = i + 1
            End If
        End If
    Next
'        End If

    If cboMinor.ListIndex > -1 Then
       If sSql <> "" Then sSql = sSql & " AND "
       sSql = sSql & " {LU_Cat_Minor.CatMinorID}=" & SqlReportChar(colMinor(cboMinor.ListIndex + 1))
    ElseIf cboMain.ListIndex > -1 Then
       If sSql <> "" Then sSql = sSql & " AND "
       sSql = sSql & " {LU_Cat_Main.CatMainID}=" & SqlReportChar(colMain(cboMain.ListIndex + 1))
    ElseIf cboPrimary.ListIndex > -1 Then
       If sSql <> "" Then sSql = sSql & " AND "
       sSql = sSql & " {LU_Cat_Primary.CatID}=" & SqlReportChar(colPrimary(cboPrimary.ListIndex + 1))
    End If

    frmSelectLLReport.Enabled = False
    frmCRViewer.ReportName = "Lessons_Learned_04.rpt"
    frmCRViewer.RecordSelectionFormula = sSql
    prgBar.value = 50
    Load frmCRViewer
    frmCRViewer.Caption = "Crystal Reports - Lessons Learned Report - By FORMATION"
    prgBar.value = 90
    If frmCRViewer.Retval = ok Then
        prgBar.value = 100
        frmCRViewer.Show vbModal
    End If
    ShowStatus ("Ready")
    Screen.MousePointer = vbDefault
    Unload frmCRViewer
    frmSelectLLReport.Enabled = True
    prgBar.Visible = False
End Sub



'========================================================================
'PreviewByCategory
'
'Desc: Creates the preview report based on category
'Dec 5, 2005: Created by Rob by breaking a huge procedure into several
'smaller subroutines that are more easily digestable(able to be followed).
'========================================================================
Private Sub PreviewByCategory()
Dim i As Integer
Dim sMsg As String
Dim sSql As String
    'Print Lessons Learned for All Wells By CATEGORY
    prgBar.Visible = True
    prgBar.value = 10
    ShowStatus ("Loading Lessons Learned Report...")
    Screen.MousePointer = vbHourglass
    sSql = ""
    prgBar.value = 30
    i = 1
                
    'The following condition is commented out due to the security hole it represents. Users could
    'previously generate a report and access information on wells to which they have no security
    'rights. (Rob Francis)
'        If trvWells.Nodes("root").CHECKED = True Then
'            sSQL = ""
'        Else
    For Each oNode In trvWells.Nodes
        'Don't add the node for "All Wells" as this does not correspond directly to a well
        'in the database
        If Not oNode.Text = "All Wells" Then
            If oNode.CHECKED Then
                If i = 1 Then
                    sSql = "({tblSidetrack.HoleID}=" & SqlReportChar(oNode.Key) & ") "
                Else
                    sSql = sSql & "OR ({tblSidetrack.HoleID}=" & SqlReportChar(oNode.Key) & ") "
                End If
                i = i + 1
            End If
        End If
    Next
'        End If

    If sSql <> "" Then sSql = " ( " & sSql & " ) "

    If cboMinor.ListIndex > -1 Then
       If sSql <> "" Then sSql = sSql & " AND "
       sSql = sSql & " {LU_Cat_Minor.CatMinorID}=" & SqlReportChar(colMinor(cboMinor.ListIndex + 1))
    ElseIf cboMain.ListIndex > -1 Then
       If sSql <> "" Then sSql = sSql & " AND "
       sSql = sSql & " {LU_Cat_Main.CatMainID}=" & SqlReportChar(colMain(cboMain.ListIndex + 1))
    ElseIf cboPrimary.ListIndex > -1 Then
       If sSql <> "" Then sSql = sSql & " AND "
       sSql = sSql & " {LU_Cat_Primary.CatID}=" & SqlReportChar(colPrimary(cboPrimary.ListIndex + 1))
    End If

    frmSelectLLReport.Enabled = False
    frmCRViewer.ReportName = "Lessons_Learned_02.rpt"
    frmCRViewer.RecordSelectionFormula = sSql
    prgBar.value = 50
    Load frmCRViewer
    frmCRViewer.Caption = "Crystal Reports - Lessons Learned Report - By CATEGORY"
    prgBar.value = 90
    If frmCRViewer.Retval = ok Then
        prgBar.value = 100
        frmCRViewer.Show vbModal
    End If
    ShowStatus ("Ready")
    Screen.MousePointer = vbDefault
    Unload frmCRViewer
    frmSelectLLReport.Enabled = True
    prgBar.Visible = False
End Sub
