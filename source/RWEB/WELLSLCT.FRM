VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "mscomctl.OCX"
Begin VB.Form frmSelectWell 
   BorderStyle     =   5  'Sizable ToolWindow
   Caption         =   "Select Well"
   ClientHeight    =   6135
   ClientLeft      =   2895
   ClientTop       =   4335
   ClientWidth     =   3165
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   6135
   ScaleWidth      =   3165
   ShowInTaskbar   =   0   'False
   Begin MSComctlLib.TreeView TreeView1 
      Height          =   5355
      Left            =   30
      TabIndex        =   1
      Top             =   30
      Width           =   2835
      _ExtentX        =   5001
      _ExtentY        =   9446
      _Version        =   393217
      Indentation     =   353
      Style           =   7
      Appearance      =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   0
      Top             =   5280
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   16711935
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   9
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "WELLSLCT.frx":0000
            Key             =   "PClosed"
            Object.Tag             =   "PClosed"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "WELLSLCT.frx":0112
            Key             =   "selected_open"
            Object.Tag             =   "selected_open"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "WELLSLCT.frx":0464
            Key             =   "POpen"
            Object.Tag             =   "POpen"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "WELLSLCT.frx":0576
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "WELLSLCT.frx":0688
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "WELLSLCT.frx":079A
            Key             =   "selected_closed"
            Object.Tag             =   "selected_closed"
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "WELLSLCT.frx":0AEC
            Key             =   "open"
            Object.Tag             =   "open"
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "WELLSLCT.frx":0BFE
            Key             =   "closed"
            Object.Tag             =   "closed"
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "WELLSLCT.frx":0D10
            Key             =   "noEntry"
            Object.Tag             =   "noEntry"
         EndProperty
      EndProperty
   End
   Begin VB.PictureBox Picture1 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      ScaleHeight     =   315
      ScaleWidth      =   3105
      TabIndex        =   0
      Top             =   5760
      Width           =   3165
      Begin VB.CommandButton cmdCollapseAll 
         Caption         =   "-"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1920
         TabIndex        =   4
         Top             =   0
         Width           =   495
      End
      Begin VB.CommandButton cmdExpandAll 
         Caption         =   "+"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1320
         TabIndex        =   3
         Top             =   0
         Width           =   495
      End
      Begin VB.CommandButton btnOK 
         Caption         =   "&Set Current"
         Height          =   375
         Left            =   0
         TabIndex        =   2
         Top             =   0
         Width           =   1005
      End
   End
End
Attribute VB_Name = "frmSelectWell"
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

#If False Then
   Dim btnOk
   Dim Value
#End If


'========================================================================
'ReLoad
'
'Desc: Closes the report form
'Pre Nov 18, 2005: Created by Mike
'Dec 5, 2005: Documentation (Rob)
'Dec 5, 2005: Modified to prevent being fully expanded initially (Rob)
'========================================================================

'ER-20140925-1.  Enable setting for ROP Calculation selection at menu , save to config file
'                       Get Setting from config file

Public Sub ReLoad()
  
  Dim sSql As String, sMsg As String, sItem As String
  Dim i As Long, j As Long, k As Long
  Dim rs_clone As ADODB.Recordset
  Dim NodeKey As String
  Dim sHoleName As String
  Dim mnuOK As Boolean
  
  Dim rs_Recordset As ADODB.Recordset
Dim sErr As String
Dim lErr As Long

   On Error GoTo 0
   
  Set SelectedNode = Nothing
  Set nodY = Nothing
  gblnWellAuthorisation = False
  mblnSkipCheckNode = False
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
   & "               tblSideTrack.ParentHoleId AS Parent_Id, " _
   & "               Well_Table.Project_Id " _
   & " FROM       tblSideTrack,Well_Table " _
   & " WHERE      tblSideTrack.WellID = Well_Table.Seq " _
   & " ORDER BY       Well_Table.Well, tblSideTrack.WellType"
   
  mdiGeois.rsWell.open sSql, cnRweb, adOpenForwardOnly, adLockReadOnly
  Set mdiGeois.rsWell.ActiveConnection = Nothing
  RWEB_Close

  Set rs_clone = mdiGeois.rsWell.Clone
  
  'wyn 31/07/2003
  Set mrs_Well = Nothing
  Set mrs_Well = mdiGeois.rsWell.Clone
   
  TreeView1.Nodes.Clear
  Set nodX = TreeView1.Nodes.Add(, , "root", "Projects", "PClosed")
  nodX.ExpandedImage = "POpen"
  nodX.Expanded = False
  Set mdiGeois.CurrentNode = nodX
  
  'wyn 30/07/2003 load Project Nodes
  db_Load_Projects
  db_Load_WellSecurity
  
' populate all nodes at root
  Do While Not mdiGeois.rsWell.EOF
    NodeKey = "Z" & CStr(mdiGeois.rsWell!Hole_ID)
'   if hole type is sidetrack node label is sidetrack name
'   if main hole, label has well name
    If mdiGeois.rsWell!Type Then
      sHoleName = mdiGeois.rsWell.fields("Hole").Value & ""
      Set nodX = TreeView1.Nodes.Add("root", tvwChild, NodeKey, sHoleName, "closed")
      nodX.Tag = "ST"
      'Debug.Print "Root Node: " & sHoleName & " NodeKey: " & NodeKey
        Else
      If UCase(mdiGeois.rsWell.fields("Hole").Value & "") = "MAIN" Then
         Set nodX = TreeView1.Nodes.Add("root", tvwChild, NodeKey, mdiGeois.rsWell!WellName, "closed")
      Else
         Set nodX = TreeView1.Nodes.Add("root", tvwChild, NodeKey, mdiGeois.rsWell!WellName & " " & mdiGeois.rsWell.fields("Hole").Value, "closed")
      End If
      nodX.Tag = "Main"
      'Debug.Print "Root Node: " & mdiGeois.rsWell!WellName & " NodeKey: " & NodeKey
    End If
    'wyn 11/08/2003
    'nodX.ExpandedImage = "open"
    
    'nodX.EnsureVisible
    
    If WellAuthorisation(mdiGeois.rsWell!Well_ID) = True Then
      If Current.Well.ID = mdiGeois.rsWell!Well_ID And Current.Well.HoleID = mdiGeois.rsWell!Hole_ID Then
          nodX.Selected = True
          Current.Well.Name = mdiGeois.rsWell!WellName
          If bAuthorizedDemo Then
              If UCase(Left(Current.Well.Name, 12)) = "EXAMPLE WELL" Then
                  bWriteOK = True
              Else
                  bWriteOK = False
              End If
          End If
          If mdiGeois.rsWell!Type Then
              Current.Well.Name = Current.Well.Name & " " & sHoleName
          End If
          Set mdiGeois.CurrentNode = nodX
          mnuOK = True
          UpdateParentHoles
      End If
    End If
    
    mdiGeois.rsWell.MoveNext
  Loop
 
  'wyn 30/07/2003
  Set rs_Recordset = mdiGeois.rsWell.Clone
  ProjectChildNodes rs_Recordset
  
' assign sidetracks as child nodes
  mdiGeois.rsWell.Filter = "Type=True"
  Do While Not mdiGeois.rsWell.EOF
    If Not IsNull(mdiGeois.rsWell!Parent_Id) Then
      rs_clone.Filter = "Hole_Id=" & SqlChar(mdiGeois.rsWell!Parent_Id)
      If Not rs_clone.EOF Then
        mblnSkipCheckNode = True
        NodeKey = "Z" & CStr(mdiGeois.rsWell!Hole_ID)
        Set nodX = TreeView1.Nodes(NodeKey)
        NodeKey = "Z" & CStr(rs_clone!Hole_ID)
        Set nodX.parent = TreeView1.Nodes(NodeKey)
        nodX.parent.Sorted = True
        If WellAuthorisation(mdiGeois.rsWell!Well_ID) = True Then
            If Mid$(nodX.Key, 2) = CStr(Current.Well.HoleID) Then
              nodX.EnsureVisible
              nodX.Selected = True
              Set mdiGeois.CurrentNode = nodX
            End If
        End If
  '     If nodX.Children = 0 Then nodX.Image = "leaf"
         mblnSkipCheckNode = False
      End If
    End If
    mdiGeois.rsWell.MoveNext
  Loop
  mdiGeois.rsWell.Filter = ""
  
  If mdiGeois.CurrentNode.Key = "root" Then
    mdiGeois.mnuFileDelete.Enabled = False
    mdiGeois.mnuDeleteSideTrack.Enabled = False
 '  mdiGeois.mnuEditSideTrack.Enabled = False
 '  mdiGeois.mnuNewSideTrack.Enabled = False
    btnOk.Enabled = False
  Else
    mdiGeois.mnuNewSideTrack.Enabled = bWriteOK 'True
    
    If mdiGeois.CurrentNode.Tag = "P" Then   'currently on Project ?
      mdiGeois.mnuFileDelete.Enabled = False
      mdiGeois.mnuDeleteSideTrack.Enabled = False
      mdiGeois.mnuNewSideTrack.Enabled = False
    
    ElseIf mdiGeois.CurrentNode.Tag = "Main" Then  'currently on Well ?
      mdiGeois.mnuFileDelete.Enabled = bWriteOK 'True
      mdiGeois.mnuDeleteSideTrack.Enabled = False
    
    Else    'currently on sidetrack ?
      mdiGeois.mnuFileDelete.Enabled = False
      mdiGeois.mnuDeleteSideTrack.Enabled = bWriteOK 'True
    End If
    btnOk.Enabled = True
  End If
'  Screen.MousePointer = vbDefault
  mdiGeois.tbrMain.Buttons("btnOpenWell").Value = tbrPressed
  mdiGeois.tbrMain.Buttons("btnOpenWell").Image = "imgClosedFldr" 'mdiGeois.tbrMain.i
  
  TreeView1.Nodes("root").Expanded = True
  
  Set SelectedNode = Nothing

  'If Not mdiGeois.CurrentNode Is Nothing Then
    ChangeSelectedNode TreeView1.SelectedItem
  'End If
  
  'collapse unselected nodes
  'Dec 7, 2005 Rob
  MinimalView
    
  'wyn 31/07/03
  CurrentProject
  AssignWellSecurity
  
  
   'Update Well Sketch
''   Screen.MousePointer = vbHourglass
''   ShowStatus ("Updating Well Sketch...")
''   If IsFormLoaded("frmWellSketch") Then
''      With frmWellSketch
''         .GetWellData
''         .GetFormationData
''         .GetCasingData
''         .GetPlugData
''         .GetTargetData
''
''         .GetBitRunData
''         .GetLoggingData
''         .GetCoringData
''         .GetCuttingsData
''         .GetGasData
''         .GetLWDData
''         .GetMudData
''
''         .GetLessonData
''
''         .DetermineDepthScale
''
''         .DrawSketch .picSketch
''      End With
''   End If
''   Screen.MousePointer = vbDefault
''   ShowStatus ("Ready")
  
  
  On Error Resume Next
  TreeView1.SetFocus
  'TODO: focus to current well
  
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
  
    bNothing = True
    If Not mdiGeois.rsWell Is Nothing Then
        If mdiGeois.rsWell.State = adStateOpen Then
            If mdiGeois.rsWell.RecordCount > 0 Then
                bNothing = False
            End If
        End If
    End If
    
    If bNothing Then
        Screen.MousePointer = vbDefault
        
        mdiGeois.mnuNewSideTrack.Enabled = False
        
        If bWriteOK Then
            sMsg = "No wells in database.  Do you wish to create one now?"
            i = MsgBox(sMsg, vbYesNo + vbQuestion, "No wells in database")
            If i = vbYes Then
                mdiGeois.mnuFileNew_Click
            End If
        End If
    Else
        'don't know what this line was here for????
        'mdiGeois.mnuNewSideTrack.Enabled = bWriteOK
    End If
    
    
    
    mdiGeois.StatusBar1.Panels("pnlWell").Text = Current.Well.Name
    Call ShowWellPanel
    mdiGeois.WellSelected (mnuOK)
    
    
    

exit_sub:
    ReleaseObject rs_clone
    RWEB_Close
    Screen.MousePointer = vbDefault
    Exit Sub
  
err_handler:
   ThisModule = Me.Name & ".ReLoad"
   sErr = Err.Description
   lErr = Err.Number
   
   If lErr = 35614 Then
      If Not (nodX Is Nothing) Then
         sErr = sErr & vbCrLf & vbCrLf & "Sidetrack '" & nodX.Text & "' possibly linked to itself."
      End If
   End If

   LogError lErr, sErr, ThisModule
   Resume exit_sub
Resume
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
      'SelectedNode.Selected = True
    End If
    
End Sub

Private Sub btnOK_Click()

On Error GoTo err_handler
 
Me.Enabled = False

Dim iResponse, iCheck As Integer
Dim bMain As Boolean
Dim sSql As String
Dim sSetting As String

    If InStr(1, UCase(cnRweb.Properties("Data Provider")), "ORA") > 0 Then
      mdiGeois.rsWell.Filter = "[Hole_ID]=" & SqlGUID(Mid$(mdiGeois.CurrentNode.Key, 2))
    Else
      mdiGeois.rsWell.Filter = "[Hole_ID]=" & SqlChar(Mid$(mdiGeois.CurrentNode.Key, 2))
    End If
    
   If mdiGeois.CurrentNode.Tag <> "P" Then
   
       'wyn 05/08/2003 - Well authorisation
       If WellAuthorisation(mdiGeois.rsWell![Well_ID]) = False Then
         MsgBox "You are not authorised!" & vbNewLine & "Please consult with your Administrator.", vbOKOnly + vbExclamation, "Well Security"
         'mdiGeois.mnuFileCopyWell.Enabled = False 'bWriteOK
         Me.Enabled = True
         Exit Sub
       End If
       
       ShowStatus ("Setting current Well...")
       
       Current.Well.ID = mdiGeois.rsWell![Well_ID]
       Current.Well.HoleID = mdiGeois.rsWell![Hole_ID]
       Current.Well.Name = mdiGeois.rsWell!WellName
         
      
       
      If bAuthorizedDemo Then
          If UCase(Left$(Current.Well.Name, 12)) <> "EXAMPLE WELL" Then
              bWriteOK = False
          Else
              bWriteOK = True
          End If
      End If
   
      mdiGeois.mnuFileCopyWell.Enabled = bWriteOK
      mdiGeois.mnuFileBatchCopyWell.Enabled = bWriteOK
   
       If mdiGeois.rsWell!Type Then
           Current.Well.Name = Current.Well.Name & " " & mdiGeois.rsWell!Hole
       Else
           If UCase(mdiGeois.rsWell!Hole) <> "MAIN" Then
               Current.Well.Name = Current.Well.Name & " " & mdiGeois.rsWell!Hole
           End If
       End If
   
   
     ' mdiGeois.StatusBar1.Panels("pnlWell").Text = Current.Well.Name
       Current.Well.Type = mdiGeois.rsWell!Hole & ""
       bWellOpen = True
       
       OpenSettingsRS sLocalPath
       UpdateSettingInRS App.Title, "Settings", "Current Well", Current.Well.ID
       UpdateSettingInRS App.Title, "Settings", "Current Hole", Current.Well.HoleID
       
      'OpenSettingsRS
      sSetting = GetSettingFromRS(App.Title, "WellSketchGasCurve", Current.Well.HoleID, "0")
      If val(sSetting) = 1 Then
         UpdateSettingInRS App.Title, "WellSketchGasCurve", Current.Well.HoleID, "1"
         mdiGeois.mnuFileWellSketchShowGas.CHECKED = False
         mdiGeois.mnuFileWellSketchShowMLGas.CHECKED = True
      Else
         UpdateSettingInRS App.Title, "WellSketchGasCurve", Current.Well.HoleID, "0"
         mdiGeois.mnuFileWellSketchShowGas.CHECKED = True
         mdiGeois.mnuFileWellSketchShowMLGas.CHECKED = False
      End If
       
'AS-20151015
   sSetting = GetSettingFromRS(App.Title, "HoleSizeText", Current.Well.HoleID, "0")
   If val(sSetting) = 1 Then
      mdiGeois.mnuFileWellSketchShowHoleComments.CHECKED = True
      mdiGeois.mnuFileWellSketchShowHoleSize.CHECKED = False
   Else
      mdiGeois.mnuFileWellSketchShowHoleComments.CHECKED = False
      mdiGeois.mnuFileWellSketchShowHoleSize.CHECKED = True
   End If
   
'-------------------------------------------------------------------------------
'  Modify by Erwin , 25 September 2014  - ER 230914
'  Base on request at Workshop , 21 Sep 2014
'ER-20140925-1.  Enable setting for ROP Calculation selection at menu , save to config file
'                       Get Setting from config file
'-------------------------------------------------------------------------------
    
   sSetting = GetSettingFromRS(App.Title, "ROP Calculation", Current.Well.HoleID, "0")
   If val(sSetting) = 1 Then
      UpdateSettingInRS App.Title, "ROP Calculation", Current.Well.HoleID, "1"
      mdiGeois.mnuFileROPStandard.CHECKED = False
      mdiGeois.mnuFileROPOvertime.CHECKED = True
   Else
      UpdateSettingInRS App.Title, "ROP Calculation", Current.Well.HoleID, "0"
      mdiGeois.mnuFileROPStandard.CHECKED = True
      mdiGeois.mnuFileROPOvertime.CHECKED = False
   End If
       
      'AS-20130719
      'gInterpretiveLithoVisibility = GetSettingFromRS(App.Title, "Lithology Overlay Visibility", Current.Well.HoleID, "1") = "1"
      'gInterpretiveLithoVisibility = GetSettingFromRS(App.Title, "Lithology Overlay Visibility", Current.Well.HoleID, "0")
      
      gInterpretiveLithoVisibility = LithoVisibility(GetSettingFromRS(App.Title, "Lithology Overlay Visibility", Current.Well.HoleID, "0"))
      
      If gInterpretiveLithoVisibility Then
         UpdateSettingInRS App.Title, "Lithology Overlay Visibility", Current.Well.HoleID, "1"
         mdiGeois.mnuFileWellSketchInterpretiveLithology.CHECKED = True
      Else
         UpdateSettingInRS App.Title, "Lithology Overlay Visibility", Current.Well.HoleID, "0"
         mdiGeois.mnuFileWellSketchInterpretiveLithology.CHECKED = False
      End If
      
      SaveSettingsRS
      CloseSettingsRS
       
       UpdateParentHoles
       mdiGeois.WellSelected (True)
       
       ChangeSelectedNode TreeView1.SelectedItem
       
       'MsgBox "" & Trim(Current.Well.Name) & " has been activated."
       
       ShowStatus ("")
       Me.Enabled = True
       TreeView1.SetFocus
       Me.Enabled = False
   
'      'Update Well Sketch
'      If Not IsFormLoaded("frmWellSketch") Then
'         If MsgBox("The Well Sketch is not open. Would you like to open the Well Sketch window now?", vbYesNoCancel, "Well Sketch") <> vbYes Then
'            GoTo exit_sub
'         Else
'            Screen.MousePointer = vbHourglass
'            Call mdiGeois.mnuFileViewWellSketch_Click
'         End If
'      Else
'         Screen.MousePointer = vbHourglass
'         ShowStatus ("Updating Well Sketch...")
'         'If IsFormLoaded("frmWellSketch") Then
'            With frmWellSketch
'               .GetWellData
'               .GetFormationData
'               .GetCasingData
'               .GetPlugData
'               .GetTargetData
'
'               .GetLoggingData
'               .GetCoringData
'               .GetCuttingsData
'               .GetGasData
'               .GetBitRunData
'               .GetLWDData
'
'               .GetMudData
'
'               .GetLessonData
'
'               .DetermineDepthScale
'
'               .DrawSketch .picSketch
'            End With
'         'End If
'      End If
   Else
      'wyn 30/07/2003
      ChangeSelectedNode TreeView1.SelectedItem
   End If

   'wyn 31/07/03
   CurrentProject

   If mdiGeois.CurrentNode.Tag <> "P" Then
      'Update Well Sketch
      If Not IsFormLoaded("frmWellSketch") Then
'         If MsgBox("The Well Sketch is not open. Would you like to open the Well Sketch window now?", vbYesNoCancel, "Well Sketch") <> vbYes Then
'            GoTo exit_sub
'         Else
            Screen.MousePointer = vbHourglass
            Call mdiGeois.mnuFileViewWellSketch_Click
'         End If
      Else
         Screen.MousePointer = vbHourglass
         ShowStatus ("Updating Well Sketch...")
         'If IsFormLoaded("frmWellSketch") Then
            With frmWellSketch
               .GetWellData
               .GetFormationData
               .GetCasingData
               .GetPlugData
               .GetTargetData
               
               .GetLoggingData
               .GetCoringData
               .GetCuttingsData
               .GetLithoData        'ARS-20130411
               .GetFTIRData         'ARS-20140514
               .GetGasData
               .GetBitRunData
               .GetLWDData
               .GetDeviationData    'ARS-20130411
               .GetMudData
               
               .GetLessonData
               
               .DetermineDepthScale
               
               .DrawSketch .picSketch
            End With
         'End If
      End If
   End If

exit_sub:
   Screen.MousePointer = vbDefault
   Me.Enabled = True
   ShowStatus ("Ready")
   Exit Sub
  
err_handler:
    ThisModule = Me.Name & ".btnOK_Click"
    LogError Err.Number, Err.Description, ThisModule
    Resume Next 'exit_sub

End Sub



'========================================================================
'cmdCollapseAll_Click
'
'Desc: Button for collapsing all nodes
'Dec 5, 2005: Created (Rob)
'========================================================================
Private Sub cmdCollapseAll_Click()
    ExpandCollapseAllNodes False
End Sub

'========================================================================
'cmdExpandAll_Click
'
'Desc: Button for expanding all nodes
'Dec 5, 2005: Created (Rob)
'========================================================================
Private Sub cmdExpandAll_Click()
    ExpandCollapseAllNodes True
End Sub



'========================================================================
'ExpandCollapseAllNodes
'
'Desc: Loop through all the nodes and collapse or expand them unless
'      it is the "Projects" node
'Dec 5, 2005: Created (Rob)
'========================================================================
Private Sub ExpandCollapseAllNodes(ByVal blnExpand As Boolean)
Dim intCount As Integer

    'Loop through all the nodes and collapse them unless it is the project node or the selected node
    For intCount = 1 To TreeView1.Nodes.Count
        If Not TreeView1.Nodes.Item(intCount).Text = "Projects" Then
        TreeView1.Nodes.Item(intCount).Expanded = blnExpand
        End If
    Next
End Sub

Private Sub Form_Activate()
  
Dim sMsg As String
Dim i As Integer
Dim bNothing As Boolean
  
Exit Sub

    bNothing = True
    If Not mdiGeois.rsWell Is Nothing Then
        If mdiGeois.rsWell.State = adStateOpen Then
            If mdiGeois.rsWell.RecordCount > 0 Then
                bNothing = False
            End If
        End If
    End If
    
    If bNothing Then
        Screen.MousePointer = vbDefault
        sMsg = "No wells in database.  Do you wish to create one now?"
        i = MsgBox(sMsg, vbYesNo + vbQuestion, "No wells in database")
        If i = vbYes Then
            mdiGeois.mnuFileNew_Click
        End If
    End If
  

End Sub


Private Sub Form_Initialize()
    Set SelectedNode = Nothing
End Sub



'==============================================================================
'Form_Load
'==============================================================================
Private Sub Form_Load()
    On Error GoTo err_handler
    
   FontFormControls Me
   
   'set the button positions at the base of the well selection form
   btnOk.Move (Screen.TwipsPerPixelX * 2), 0, btnOk.Width, Picture1.ScaleHeight 'Me.Height - 760 ' Picture1.Top + (Screen.TwipsPerPixelY * 3) ', btnOK.Width, btnOK.Height
   cmdExpandAll.Move btnOk.Left + btnOk.Width
   cmdExpandAll.Height = btnOk.Height
   cmdCollapseAll.Move cmdExpandAll.Left + cmdExpandAll.Width
   cmdCollapseAll.Height = btnOk.Height
   
    'Me.Move 0, 0, mdiGeois.ScaleWidth / 5, _
        mdiGeois.Height - mdiGeois.StatusBar1.Height - mdiGeois.picToolBar.Height - 600
   If (mdiGeois.ScaleWidth / 5) > 2505 Then
      Me.Move 0, 0, 2505, mdiGeois.ScaleHeight
   Else
      Me.Move 0, 0, mdiGeois.ScaleWidth / 5, mdiGeois.ScaleHeight
   End If
  
    ' mdiGeois.scmdOpenWell.Enabled = False
    ' mdiGeois.tbrMain.Buttons("btnOpenWell").Enabled = False

    TreeView1.HideSelection = False
    Set TreeView1.ImageList = ImageList1
    
    Set SelectedNode = Nothing
    
    
exit_sub:
    Exit Sub
    
err_handler:
    ThisModule = Me.Name & ".Form_Load"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub
  
End Sub



'==============================================================================
'Form_Resize
'==============================================================================
Private Sub Form_Resize()
On Error GoTo ErrorHandler
   If WindowState <> vbMinimized Then
      'TreeView1.Move 0, 0, Me.Width, Me.Height - Picture1.Height - 375
      'btnOK.Move 30, Me.Height - 760, btnOK.Width, btnOK.Height
      TreeView1.Move 0, 0, Me.ScaleWidth, Me.ScaleHeight - Picture1.Height '- 375
      'btnOK.Move 30, Me.ScaleHeight - 760, btnOK.Width, btnOK.Height
   End If
  
ErrorHandler:
  
End Sub

Private Sub Form_Unload(Cancel As Integer)
  Dim sSql As String
  
    mdiGeois.tbrMain.Buttons("btnOpenWell").Value = tbrUnpressed
    mdiGeois.tbrMain.Buttons("btnOpenWell").Image = "imgOpenFldr"
    On Error Resume Next
  
 '  mdiGeois.scmdOpenWell.Enabled = True
 '  mdiGeois.tbrMain.Buttons("btnOpenWell").Enabled = True
  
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
    If TreeView1.SelectedItem.Key <> "root" Then
        btnOK_Click
    End If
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
End Sub

Private Sub TreeView1_NodeClick(ByVal Node As MSComctlLib.Node)
   
  Set mdiGeois.CurrentNode = Node
  
  If Node.Key = "root" Then
    mdiGeois.mnuFileDelete.Enabled = False
    mdiGeois.mnuDeleteSideTrack.Enabled = False
  ' mdiGeois.mnuEdit.Enabled = False
  ' mdiGeois.mnuEditSideTrack.Enabled = False
    mdiGeois.mnuNewSideTrack.Enabled = False
'    mdiGeois.mnuFileCopyWell.Enabled = False
    
    btnOk.Enabled = False
  ElseIf Node.Tag = "P" Then
   'wyn 31/07/2003
   mdiGeois.mnuFileDelete.Enabled = False
   mdiGeois.mnuDeleteSideTrack.Enabled = False
  Else
      'wyn 06/08/2003 - Well authorisation
      If mblnSkipCheckNode = False Then
         'WellSecurity_CheckNode
         WellSecurity_CheckNode Node
         If gblnWellAuthorisation = False Then
            'MsgBox "You are not authorised!" & vbNewLine & "Please consult with your Administrator or Operations Geologist.", vbOKOnly + vbExclamation, "Well Security"
            mdiGeois.mnuFileDelete.Enabled = False
            mdiGeois.mnuDeleteSideTrack.Enabled = False
            Node.Image = "noEntry"
            mdiGeois.mnuFileExport.Enabled = False
            mdiGeois.mnuFileExport.Visible = False
            
            mdiGeois.mnuFileQueryExport.Enabled = False
            
            mdiGeois.mnuEditDrillData.Enabled = False
            mdiGeois.mnuEditGasData.Enabled = False
            mdiGeois.mnuEditLWD.Enabled = False
            
'            mdiGeois.mnuFileCopyWell.Enabled = False
            
            'Exit Sub
         End If
      End If
      
    If gblnWellAuthorisation = True Then
      mdiGeois.mnuNewSideTrack.Enabled = bWriteOK 'True
      If Node.Tag = "Main" Then
        mdiGeois.mnuFileDelete.Enabled = bWriteOK 'True
        mdiGeois.mnuDeleteSideTrack.Enabled = False
      Else
        mdiGeois.mnuFileDelete.Enabled = False
        mdiGeois.mnuDeleteSideTrack.Enabled = bWriteOK 'True
      End If
      btnOk.Enabled = True
      mdiGeois.mnuFileExport.Enabled = False
      mdiGeois.mnuFileExport.Visible = False
      mdiGeois.mnuFileQueryExport.Enabled = True
      
      mdiGeois.mnuEditDrillData.Enabled = True
      mdiGeois.mnuEditGasData.Enabled = True
      mdiGeois.mnuEditLWD.Enabled = True
'      mdiGeois.mnuFileCopyWell.Enabled = bWriteOK
   End If
  End If
  
  ' mdiGeois.mnuDeleteSideTrack.Enabled = True
  ' mdiGeois.mnuNewSideTrack.Enabled = True
  ' mdiGeois.mnuEdit.Enabled = True
  ' mdiGeois.mnuEditSideTrack.Enabled = True
  
   If Mid$(Node.Key, 2) = Current.Well.HoleID Then
     mdiGeois.WellSelected True
   Else
     mdiGeois.WellSelected False
   End If
   
  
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
       NodeKey = "Z" & rs_Recordset.fields("Project_ID").Value
       sProject_Name = rs_Recordset.fields("Project_Name").Value
       rs_Well.Filter = adFilterNone
       rs_Well.Filter = "Project_ID =" & SqlChar(rs_Recordset.fields("Project_ID").Value)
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
      If Not IsNull(prs_recordset.fields("Project_ID").Value) Then
         'Well with assigned to project.
         NodeKey = "Z" & CStr(prs_recordset.fields("HOLE_ID").Value)
         Set nodX = TreeView1.Nodes(NodeKey)
         NodeKey = "Z" & CStr(prs_recordset.fields("Project_ID").Value)
         Set nodX.parent = TreeView1.Nodes(NodeKey)
         
         nodX.parent.Sorted = True
         If WellAuthorisation(prs_recordset!Well_ID) = True Then
            If Mid$(nodX.Key, 2) = CStr(Current.Well.HoleID) Then
               nodX.EnsureVisible
               nodX.Selected = True
               Set mdiGeois.CurrentNode = nodX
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

End Sub

Private Sub CurrentProject()
'==============================================================================
'Description: Current Project setting
'
'Date             Programmer     Comments
'1/08/2003        Wei Nang       Initial Creation
'==============================================================================
Dim bUpdateUOM As Boolean

On Error GoTo err_handler

   bUpdateUOM = False
   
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
         
         If Not IsNull(mrs_Well.fields("Project_ID").Value) Then
            Current.Project.ID = mrs_Well.fields("Project_ID").Value
            mrs_Projects.Filter = adFilterNone
            mrs_Projects.Filter = "Project_ID =" & SqlChar(Current.Project.ID)
            Current.Project.Name = mrs_Projects.fields("Project_Name").Value
            Current.Project.UTMZone = IIf(IsNull(mrs_Projects.fields("UTMZone").Value), True, mrs_Projects.fields("UTMZone").Value)
            Current.Project.GridName = "" & mrs_Projects.fields("GridName").Value
            If Cur_DisplayUnit <> mrs_Projects.fields("Project_Units_ID").Value Then
               
               Cur_DisplayUnit = mrs_Projects.fields("Project_Units_ID").Value
               bUpdateUOM = True
            End If
            mrs_Projects.Filter = adFilterNone
            
            
            'AS-20150819
            'change current well's project into Current variable
            Dim strPSql As String
            Dim adrProject As ADODB.Recordset
            
            strPSql = "select * from Well_Projects where Project_ID = " & SqlChar(Current.Project.ID)
            
            Set adrProject = New ADODB.Recordset
            adrProject.CursorLocation = adUseClient
            
            RWEB_Open
            
            adrProject.open strPSql, cnRweb, adOpenStatic, adLockReadOnly
            If adrProject.RecordCount > 0 Then
               Current.Project.UTMZone = IIf(IsNull(adrProject("UTMZone")), True, adrProject("UTMZone"))
               Current.Project.GridName = "" & adrProject("GridName")
            End If
            adrProject.Close
            Set adrProject = Nothing
            
            RWEB_Close
            'end of AS-20150819
            
            ' Get current output units display setting
            'Cur_DisplayUnit = GetSettingFromRS(App.Title, "Settings", "UnitsOfMeasure", "")
            If Cur_DisplayUnit = "" Then
               Cur_DisplayUnit = "MetricUnits_Id"
               bUpdateUOM = True
               'UpdateSettingInRS App.Title, "Settings", "UnitsOfMeasure", "MetricUnits_Id"
            End If
    
            If bUpdateUOM Then
               UpdateUnitsMenu
            End If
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

'   'Update Well Sketch
'   Screen.MousePointer = vbHourglass
'   ShowStatus ("Updating Well Sketch...")
'   If IsFormLoaded("frmWellSketch") Then
'      With frmWellSketch
'         .GetWellData
'         .GetFormationData
'         .GetCasingData
'         .GetPlugData
'         .GetTargetData
'
'         .GetBitRunData
'         .GetLoggingData
'         .GetCoringData
'         .GetCuttingsData
'         .GetGasData
'         .GetLWDData
'         .GetMudData
'
'         .GetLessonData
'
'
'         .DetermineDepthScale
'
'         .DrawSketch .picSketch
'      End With
'   End If
'   Screen.MousePointer = vbDefault
'   ShowStatus ("Ready")

End Sub


Private Function WellAuthorisation(ps_WellID As String) As Boolean
'==============================================================================
'Description: check for well authorisation
'
'Returns:   true - if user has been assigned to the well.
'Date             Programmer     Comments
'5/08/2003        Wei Nang       Initial Creation
'==============================================================================
    
    On Error GoTo err_handler
    
    'If Not objCurrentUser Is Nothing Then
        Dim objPermission As clsModuleAccessCol
        Set objPermission = objCurrentUser.GetWellModuleAccess(ps_WellID)
        If objPermission Is Nothing Then
            Exit Function
        End If
        WellAuthorisation = (objCurrentUser.GetWellModuleAccess(ps_WellID).GetReadAccess > 0)
        Exit Function
    'End If
    
    'The following was remarked by DI because of new security scheme in RWEB 5.11
'Dim rs_Recordset As ADODB.Recordset
'Dim lbln_Return As Boolean
'
'On Error GoTo err_handler
'
'   'Admin users can see all
'   'If Sec_Level = Admin_User Then  ' changed by PB on the 28-11-2005
'   '   WellAuthorisation = True
'   '   GoTo exit_function
'   'End If
'
'   lbln_Return = False
'   Set rs_Recordset = Nothing
'   Set rs_Recordset = mrs_WellSecurity.Clone
'   rs_Recordset.Filter = adFilterNone
'   rs_Recordset.Filter = "Sec_User = " & SqlChar(gUserID) & " AND " & "Well_ID = " & SqlChar(ps_WellID)
'
'   If Not (rs_Recordset.EOF And rs_Recordset.BOF) Then
'      lbln_Return = True
'   End If
'
'   rs_Recordset.Filter = adFilterNone
'   WellAuthorisation = lbln_Return
'
'exit_function:
'    Set rs_Recordset = Nothing
'    RWEB_Close
'    Exit Function
'
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".WellAuthorsation"
    WellAuthorisation = False
'    Resume exit_function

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


'========================================================================
'MinimalView
'
'Desc: Loop through all the nodes and collapse them unless it is the project
'      node or the selected node (and its parent)
'Dec 5, 2005: Created (Rob)
'Dec 20, 2006 (Dany):
'1. Fix wrong logic
'2. Add error handling
'========================================================================
Private Sub MinimalView()
    
    On Error GoTo ErrorHandler
    
    'Collapse all nodes
    Dim i As Long, lngNodeCount As Long
    lngNodeCount = TreeView1.Nodes.Count
    For i = 1 To lngNodeCount
        TreeView1.Nodes(i).Expanded = False
    Next i
    
    'Focus to selected well and ensure it in visible area
    If Not SelectedNode Is Nothing Then
        SelectedNode.Selected = True
        SelectedNode.EnsureVisible
        If SelectedNode.Tag <> "P" Then
            mdiGeois.WellSelected True
            'SelectedNode.Selected = True
        End If
        
        'Set mdiGeois.CurrentNode = SelectedNode
    Else
        TreeView1.Nodes("root").Expanded = True
        'Set mdiGeois.CurrentNode = Nothing
    End If

    Exit Sub
    
ErrorHandler:
    
    
    
'Dim intCount As Integer
'Dim intParent As Integer
'Dim blnCollapse As Boolean
'
'    'Loop through all the nodes and collapse them unless it is the project node or the selected node
'    For intCount = 1 To TreeView1.Nodes.Count
'        'initialise the boolean
'        blnCollapse = True
'
'        If TreeView1.Nodes.Item(intCount).Text = "Projects" Then blnCollapse = False
'        If (SelectedNode Is Nothing = False) Then
'            If TreeView1.Nodes.Item(intCount) = SelectedNode Then
'                blnCollapse = False
'                intParent = TreeView1.Nodes.Item(intCount).parent.Index
'                TreeView1.Nodes.Item(intParent).Expanded = True
'                TreeView1.Nodes.Item(intCount).Selected = True
'                'gblnWellAuthorisation = WellAuthorisation()
'            End If
'        End If
'
'        'collapse the node
'        If blnCollapse Then TreeView1.Nodes.Item(intCount).Expanded = False
'    Next
End Sub

