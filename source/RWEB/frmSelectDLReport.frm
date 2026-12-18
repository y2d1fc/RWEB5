VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "mscomctl.OCX"
Begin VB.Form frmSelectDLReport 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Select Document Linking Report"
   ClientHeight    =   5460
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   5985
   HelpContextID   =   16
   Icon            =   "frmSelectDLReport.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5460
   ScaleWidth      =   5985
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      Caption         =   "Select Report Type"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4545
      Left            =   90
      TabIndex        =   3
      Top             =   240
      Width           =   4455
      Begin VB.OptionButton optPrint 
         Caption         =   "Print Documents by CATEGORY for Selected Wells"
         Height          =   375
         Index           =   2
         Left            =   150
         TabIndex        =   6
         Top             =   3690
         Width           =   4095
      End
      Begin VB.OptionButton optPrint 
         Caption         =   "Print Documents by Selected Wells"
         Height          =   375
         Index           =   3
         Left            =   150
         TabIndex        =   5
         Top             =   4050
         Width           =   4095
      End
      Begin MSComctlLib.TreeView trvWells 
         Height          =   3405
         Left            =   120
         TabIndex        =   4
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
   End
   Begin VB.CommandButton btnClose 
      Caption         =   "Close"
      Height          =   375
      Left            =   4770
      TabIndex        =   1
      Top             =   4680
      Width           =   1095
   End
   Begin VB.CommandButton btnPreview 
      Caption         =   "Preview"
      Height          =   375
      Left            =   4650
      TabIndex        =   0
      Top             =   330
      Width           =   1095
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   4740
      Top             =   4020
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      MaskColor       =   16711935
      UseMaskColor    =   0   'False
      _Version        =   393216
   End
   Begin MSComctlLib.ProgressBar prgBar 
      Height          =   255
      Left            =   60
      TabIndex        =   2
      Top             =   5130
      Visible         =   0   'False
      Width           =   5775
      _ExtentX        =   10186
      _ExtentY        =   450
      _Version        =   393216
      Appearance      =   1
   End
End
Attribute VB_Name = "frmSelectDLReport"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Dim ThisModule As String
Dim nodX As Node
Dim oNode As MSComctlLib.Node
Dim SelectedNode As Node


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
Private Sub btnPreview_Click()
    'show the progress bar
    prgBar.Visible = True
    prgBar.value = 10
    
    'create the appropriate preview
    If optPrint(2).value = True Then PreviewByCategory
    If optPrint(3).value = True Then PreviewByWell
    
    ReleaseObject frmCRViewer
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
  
  
  
' populate all nodes at root
  Do While Not mdiGeois.rsWell.EOF
    NodeKey = mdiGeois.rsWell!Hole_ID
'   if hole type is sidetrack node label is sidetrack name
'   if main hole, label has well name
    If mdiGeois.rsWell!Type Then
        sHoleName = mdiGeois.rsWell.fields("Hole").value & ""
      Set nodX = trvWells.Nodes.Add("root", tvwChild, NodeKey, sHoleName)
      nodX.Tag = "ST"
    Else
      If UCase(mdiGeois.rsWell.fields("Hole").value) = "MAIN" Then
         Set nodX = trvWells.Nodes.Add("root", tvwChild, NodeKey, mdiGeois.rsWell!WellName)
      Else
         Set nodX = trvWells.Nodes.Add("root", tvwChild, NodeKey, mdiGeois.rsWell!WellName & " " & mdiGeois.rsWell.fields("Hole").value)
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
      UpdateParentHoles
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

exit_sub:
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
End Sub


Private Sub trvWells_BeforeLabelEdit(Cancel As Integer)
   Cancel = True
End Sub


Private Sub trvWells_NodeCheck(ByVal Node As MSComctlLib.Node)
    If Node.Key = "root" Then
            For Each oNode In trvWells.Nodes
                oNode.CHECKED = Node.CHECKED
            Next
    End If
End Sub



'========================================================================
'PreviewByWell
'
'Desc: Creates the preview report based on formation
'Dec 5, 2005: Created by Rob by breaking a huge procedure into several
'smaller subroutines that are more easily digestable(able to be followed).
'========================================================================
Private Sub PreviewByWell()
Dim i As Integer
Dim sMsg As String
Dim sSql As String

    'Print Linked Documents for all selected Wells grouped by WELL
    prgBar.Visible = True
    prgBar.value = 10
    ShowStatus ("Loading Linked Documents Report...")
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
'    End If
    
    frmSelectDLReport.Enabled = False
    frmCRViewer.ReportName = "Linked_Documents_02.rpt"
    frmCRViewer.RecordSelectionFormula = sSql
    prgBar.value = 50
    Load frmCRViewer
    frmCRViewer.Caption = "Crystal Reports - Linked Documents Report grouped by WELL"
    prgBar.value = 90
    If frmCRViewer.Retval = ok Then
        prgBar.value = 100
        frmCRViewer.Show vbModal
    End If
    ShowStatus ("Ready")
    Screen.MousePointer = vbDefault
    Unload frmCRViewer
    frmSelectDLReport.Enabled = True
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
Dim icount As Integer
Dim sMsg As String
Dim sSql As String
'Print Lessons Learned for All Wells By CATEGORY
        prgBar.Visible = True
        prgBar.value = 10
        ShowStatus ("Loading Document Linking Report...")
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

    frmSelectDLReport.Enabled = False
    frmCRViewer.ReportName = "Linked_Documents_01.rpt"
    frmCRViewer.RecordSelectionFormula = sSql
    prgBar.value = 50
    Load frmCRViewer
    frmCRViewer.Caption = "Crystal Reports - Linked Documents Report - By CATEGORY"
    prgBar.value = 90
    If frmCRViewer.Retval = ok Then
        prgBar.value = 100
        frmCRViewer.Show vbModal
    End If
    ShowStatus ("Ready")
    Screen.MousePointer = vbDefault
    Unload frmCRViewer
    frmSelectDLReport.Enabled = True
    prgBar.Visible = False
End Sub
