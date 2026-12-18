VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "mscomctl.OCX"
Begin VB.Form frmSelectLoggingMetrics 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Logging Metrics Form"
   ClientHeight    =   7020
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   6120
   Icon            =   "frmSelectLoggingMetrics.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7020
   ScaleWidth      =   6120
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.FileListBox lstLMReports 
      Height          =   1260
      Left            =   150
      Pattern         =   "LM*.rpt"
      TabIndex        =   4
      Top             =   5130
      Width           =   5805
   End
   Begin VB.CommandButton btnClose 
      Caption         =   "Close"
      Height          =   375
      Left            =   4800
      TabIndex        =   3
      Top             =   4470
      Width           =   1095
   End
   Begin VB.CommandButton btnPreview 
      Caption         =   "Preview"
      Height          =   375
      Left            =   4710
      TabIndex        =   2
      Top             =   210
      Width           =   1095
   End
   Begin VB.Frame Frame1 
      Caption         =   "Select Report Type"
      Height          =   4545
      Left            =   150
      TabIndex        =   0
      Top             =   210
      Width           =   4455
      Begin MSComctlLib.TreeView trvWells 
         Height          =   4155
         Left            =   120
         TabIndex        =   1
         Top             =   270
         Width           =   4215
         _ExtentX        =   7435
         _ExtentY        =   7329
         _Version        =   393217
         Indentation     =   441
         Style           =   7
         Checkboxes      =   -1  'True
         Appearance      =   1
      End
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   5310
      Top             =   4260
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      MaskColor       =   16711935
      UseMaskColor    =   0   'False
      _Version        =   393216
   End
   Begin MSComctlLib.ProgressBar prgBar 
      Height          =   255
      Left            =   180
      TabIndex        =   6
      Top             =   6570
      Visible         =   0   'False
      Width           =   5775
      _ExtentX        =   10186
      _ExtentY        =   450
      _Version        =   393216
      Appearance      =   1
   End
   Begin VB.Label Label1 
      Caption         =   "Select Report to Preview"
      Height          =   285
      Left            =   150
      TabIndex        =   5
      Top             =   4920
      Width           =   2925
   End
End
Attribute VB_Name = "frmSelectLoggingMetrics"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim ThisModule As String
Dim nodX As Node
Dim oNode As MSComctlLib.Node
Dim SelectedNode As Node

Private Sub btnClose_Click()
    On Error GoTo err_handler
    Unload Me

exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".btnClose_Click"
  Resume exit_sub

End Sub

Private Sub btnPreview_Click()
Dim i As Integer
Dim icount As Integer
Dim sMsg As String
Dim sSql As String

On Error GoTo err_handler

i = 1
icount = 0
For Each oNode In trvWells.Nodes
    If oNode.CHECKED Then
        icount = icount + 1
    End If
Next
If icount = 0 Then
    MsgBox "No Wells are selected to preview"
    Exit Sub
End If

If Len(lstLMReports.FileName) = 0 Then
    MsgBox "Select a Report to Preview"
    Exit Sub
End If


If lstLMReports.ListCount <> 0 And Len(lstLMReports.FileName) > 0 And icount > 0 Then
    prgBar.Visible = True
    prgBar.value = 10
    'Print Selected Report
    prgBar.Visible = True
    prgBar.value = 10
    ShowStatus ("Loading Lessons Learned Report...")
    Screen.MousePointer = vbHourglass
    sSql = ""
    prgBar.value = 30
    If trvWells.Nodes("root").CHECKED = True Then
        sSql = ""
    Else
        For Each oNode In trvWells.Nodes
            If oNode.CHECKED Then
                If i = 1 Then
                    sSql = "({tblSidetrack.HoleID}=" & SqlReportChar(oNode.Key) & ") "
                Else
                    sSql = sSql & "OR ({tblSidetrack.HoleID}=" & SqlReportChar(oNode.Key) & ") "
                End If
                i = i + 1
            End If
        Next
    End If
     
  If sSql <> "" Then sSql = " ( " & sSql & " ) "
  
    frmSelectLoggingMetrics.Enabled = False
    frmCRViewer.ReportName = lstLMReports.FileName
    frmCRViewer.RecordSelectionFormula = sSql
    prgBar.value = 50
    Load frmCRViewer
    frmCRViewer.Caption = "Crystal Reports - Logging Metrics Report"
    prgBar.value = 90
    If frmCRViewer.Retval = ok Then
        prgBar.value = 100
        frmCRViewer.Show vbModal
    End If
    ShowStatus ("Ready")
    Screen.MousePointer = vbDefault
    Unload frmCRViewer
    frmSelectLoggingMetrics.Enabled = True
    prgBar.Visible = False
End If
ReleaseObject frmCRViewer

exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".btnClose_Click"
  Resume exit_sub

End Sub

Private Sub Form_Load()
  Dim sSql As String, sMsg As String, sItem As String
  Dim i As Long, j As Long, k As Long
  Dim rs_clone As ADODB.Recordset
  Dim NodeKey As String
  Dim sHoleName As String
  Dim mnuOK As Boolean
  
  FontFormControls Me
  mnuOK = False
    
  If Not mdiGeois.rsWell Is Nothing Then
    If mdiGeois.rsWell.State = adStateOpen Then
      mdiGeois.rsWell.Close
      Set mdiGeois.rsWell = Nothing
      Set mdiGeois.rsWell = New ADODB.Recordset
    End If
  Else
    Set mdiGeois.rsWell = New ADODB.Recordset
  End If
   
  RWEB_Open
  
  sSql = "SELECT     Well_Table.Well AS WellName, " _
   & "               tblSideTrack.Sidetrack AS Type, " _
   & "               tblSideTrack.WellType AS Hole, " _
   & "               tblSideTrack.WellID AS Well_Id, " _
   & "               tblSideTrack.HoleID AS Hole_Id, " _
   & "               tblSideTrack.ParentHoleId AS Parent_Id " _
   & "    FROM       (tblSideTrack " _
   & "INNER JOIN     Well_Table " _
   & "ON             tblSideTrack.WellID = Well_Table.Seq) " _
   & "ORDER BY       Well_Table.Well, tblSideTrack.WellType"
  
  mdiGeois.rsWell.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly
  Set mdiGeois.rsWell.ActiveConnection = Nothing
  RWEB_Close

  Set rs_clone = mdiGeois.rsWell.Clone

    
  trvWells.Nodes.Clear
  Set nodX = trvWells.Nodes.Add(, , "root", "All Wells")
  'nodX.ExpandedImage = "open"
  nodX.Expanded = False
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
      If UCase(mdiGeois.rsWell.fields("Hole").value & "") = "MAIN" Then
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
'    btnOK.Enabled = True
'  End If
  Screen.MousePointer = vbDefault
'  mdiGeois.tbr Main.Buttons("btnOpenWell").Value = tbrPressed
'  mdiGeois.tbr Main.Buttons("btnOpenWell").Image = "imgClosedFldr" 'mdiGeois.tbr Main.i
  trvWells.Nodes("root").Expanded = True
  
  Set SelectedNode = Nothing
  ChangeSelectedNode trvWells.SelectedItem
  
  On Error Resume Next
  trvWells.SetFocus
    On Error GoTo 0
  
  'Setup the FileListBox Control
  lstLMReports.Path = sDBPath
  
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

Private Sub trvWells_BeforeLabelEdit(Cancel As Integer)
   Cancel = True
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
