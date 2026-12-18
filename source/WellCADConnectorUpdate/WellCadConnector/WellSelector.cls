VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "WellSelector"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit
'
Private objWellSelectorTree As TreeView


Dim mblnSkipCheckNode As Boolean
Dim mrs_Projects As ADODB.Recordset
Dim mrs_Well As ADODB.Recordset
Dim mrs_WellSecurity As ADODB.Recordset

Dim nodX As Node
Dim nodY As Node
Dim SelectedNode As Node
Dim WellID As String, HoleId As String, sWellName As String
Dim ThisModule As String, sProjectID  As String, sProjectName As String
Dim CurrentNode As Node
''
'

Dim gblnWellAuthorisation As Boolean

Private WithEvents mobjWellSelectorTree As TreeView
Attribute mobjWellSelectorTree.VB_VarHelpID = -1

Private mobjConnection As ADODB.Connection

Public Sub Init(ByVal ConnectionString As String, ByVal WellSelectorTree As Object, Optional ByVal SelectedHoleId As String)

    Set mobjWellSelectorTree = WellSelectorTree
    Set mobjConnection = New Connection
    mobjConnection.ConnectionString = ConnectionString
    mobjConnection.Open

    HoleId = SelectedHoleId
    
    WellID = GetWellId()
    
    ReLoad
    
End Sub

Public Property Get SelectedHoleId() As String
    SelectedHoleId = HoleId
End Property

'========================================================================
'Abstract   : Populate treeview
'ReLoad
'
'Desc: Closes the report form
'Pre Nov 18, 2005: Created by Mike
'Dec 5, 2005: Documentation (Rob)
'Dec 5, 2005: Modified to prevent being fully expanded initially (Rob)
'========================================================================
Public Sub ReLoad()

    Dim sSQL As String, sMsg As String, sItem As String
    Dim i As Long, j As Long, k As Long
    Dim rs_clone As ADODB.Recordset
    Dim NodeKey As String
    Dim sHoleName As String
    Dim mnuOK As Boolean

    Dim rs_Recordset As ADODB.Recordset
    Dim sErr As String
    Dim lErr As Long

    On Error GoTo err_handler

    Set SelectedNode = Nothing
    Set nodY = Nothing
    gblnWellAuthorisation = False
    mblnSkipCheckNode = False
    mnuOK = False

  'RWEB_Open


    'Get well data
    sSQL = "SELECT     Well_Table.Well AS WellName, " _
        & "               tblSideTrack.Sidetrack AS Type, " _
        & "               tblSideTrack.WellType AS Hole, " _
        & "               tblSideTrack.WellID AS Well_Id, " _
        & "               tblSideTrack.HoleID AS Hole_Id, " _
        & "               tblSideTrack.ParentHoleId AS Parent_Id, " _
        & "               Well_Table.Project_Id " _
        & " FROM       tblSideTrack,Well_Table " _
        & " WHERE      tblSideTrack.WellID = Well_Table.Seq " _
        & " ORDER BY       Well_Table.Well, tblSideTrack.WellType"

    Dim adrWell As ADODB.Recordset
    Set adrWell = SqlUtil.GetRecordset(mobjConnection, sSQL)

'    mdiGeois.rsWell.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly
'    Set mdiGeois.rsWell.ActiveConnection = Nothing
'    RWEB_Close

    Set rs_clone = adrWell.Clone()

  'wyn 31/07/2003
    Set mrs_Well = Nothing
    Set mrs_Well = adrWell.Clone

    mobjWellSelectorTree.Nodes.Clear
    Set nodX = mobjWellSelectorTree.Nodes.Add(, , "root", "Projects", "PClosed")
    nodX.ExpandedImage = "POpen"
    nodX.Expanded = False
'    Set mdiGeois.CurrentNode = nodX
    Set CurrentNode = nodX
    'wyn 30/07/2003 load Project Nodes
    db_Load_Projects
    db_Load_WellSecurity

    ' populate all nodes at root
    Do While Not adrWell.EOF
        NodeKey = "Z" & CStr(adrWell!Hole_ID)
        '   if hole type is sidetrack node label is sidetrack name
        '   if main hole, label has well name
        If adrWell!Type Then
            sHoleName = adrWell.Fields("Hole").Value & ""
            Set nodX = mobjWellSelectorTree.Nodes.Add("root", tvwChild, NodeKey, sHoleName, "closed")
            nodX.Tag = "ST"
          'Debug.Print "Root Node: " & sHoleName & " NodeKey: " & NodeKey
        Else
            If UCase(adrWell.Fields("Hole").Value & "") = "MAIN" Then
               Set nodX = mobjWellSelectorTree.Nodes.Add("root", tvwChild, NodeKey, adrWell!WellName, "closed")
            Else
               Set nodX = mobjWellSelectorTree.Nodes.Add("root", tvwChild, NodeKey, adrWell!WellName & " " & adrWell.Fields("Hole").Value, "closed")
            End If
            nodX.Tag = "Main"
            'Debug.Print "Root Node: " & mdiGeois.rsWell!WellName & " NodeKey: " & NodeKey
        End If
      'wyn 11/08/2003
      'nodX.ExpandedImage = "open"

      'nodX.EnsureVisible

        If WellAuthorisation(adrWell!Well_ID) = True Then
            If WellID = adrWell!Well_ID And HoleId = adrWell!Hole_ID Then
                nodX.Selected = True
                sWellName = adrWell!WellName
                If adrWell!Type Then
                    sWellName = sWellName & " " & sHoleName
                End If
                Set CurrentNode = nodX
                mnuOK = True
'                UpdateParentHoles
            End If
        End If
        
        adrWell.MoveNext
    Loop

    'wyn 30/07/2003
    Set rs_Recordset = adrWell.Clone
    ProjectChildNodes rs_Recordset

    ' assign sidetracks as child nodes
    adrWell.Filter = "Type=True"
    Do While Not adrWell.EOF
        If Not IsNull(adrWell!Parent_Id) Then
            rs_clone.Filter = "Hole_Id='" & adrWell!Parent_Id & "'"
            If Not rs_clone.EOF Then
                mblnSkipCheckNode = True
                NodeKey = "Z" & CStr(adrWell!Hole_ID)
                Set nodX = mobjWellSelectorTree.Nodes(NodeKey)
                NodeKey = "Z" & CStr(rs_clone!Hole_ID)
                Set nodX.Parent = mobjWellSelectorTree.Nodes(NodeKey)
                nodX.Parent.Sorted = True
                If WellAuthorisation(adrWell!Well_ID) = True Then
                    If Mid$(nodX.Key, 2) = CStr(HoleId) Then
                      nodX.EnsureVisible
                      nodX.Selected = True
                      'Set mdiGeois.CurrentNode = nodX
                    End If
                End If
                '     If nodX.Children = 0 Then nodX.Image = "leaf"
                 mblnSkipCheckNode = False
            End If
        End If
        adrWell.MoveNext
    Loop
    adrWell.Filter = ""



    mobjWellSelectorTree.Nodes("root").Expanded = True

    Set SelectedNode = Nothing

  'If Not mdiGeois.CurrentNode Is Nothing Then
    ChangeSelectedNode mobjWellSelectorTree.SelectedItem
  'End If

    'collapse unselected nodes
    'Dec 7, 2005 Rob
    MinimalView

    'wyn 31/07/03
    CurrentProject
    AssignWellSecurity


    On Error Resume Next
    mobjWellSelectorTree.SetFocus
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



exit_sub:
    SqlUtil.DestroyRecordset rs_clone
    Screen.MousePointer = vbDefault
    Exit Sub

err_handler:
   ThisModule = ".ReLoad"
   sErr = Err.Description
   lErr = Err.Number

   If lErr = 35614 Then
      If Not (nodX Is Nothing) Then
         sErr = sErr & vbCrLf & vbCrLf & "Sidetrack '" & nodX.Text & "' possibly linked to itself."
      End If
   End If

   'LogError lErr, sErr, ThisModule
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


Dim iResponse, iCheck As Integer
Dim bMain As Boolean
Dim sSQL As String
Dim sSetting As String
Dim CurrentNode As Node
Set CurrentNode = mobjWellSelectorTree.SelectedItem
'
'    If InStr(1, UCase(cnRweb.Properties("Data Provider")), "ORA") > 0 Then
'        mrs_Well.Filter = "[Hole_ID]=" & SqlGUID(Mid$(mdiGeois.CurrentNode.Key, 2))
'    Else
        mrs_Well.Filter = "[Hole_ID]='" & Mid$(CurrentNode.Key, 2) & "'"
'    End If

   If CurrentNode.Tag <> "P" Then

       'wyn 05/08/2003 - Well authorisation
       If WellAuthorisation(mrs_Well![Well_ID]) = False Then
         MsgBox "You are not authorised!" & vbNewLine & "Please consult with your Administrator.", vbOKOnly + vbExclamation, "Well Security"
         'mdiGeois.mnuFileCopyWell.Enabled = False 'bWriteOK
         Exit Sub
       End If

      
       WellID = mrs_Well![Well_ID]
       HoleId = mrs_Well![Hole_ID]
       sWellName = mrs_Well!WellName

       If mrs_Well!Type Then
           sWellName = sWellName & " " & mrs_Well!Hole
       Else
           If UCase(mrs_Well!Hole) <> "MAIN" Then
               sWellName = sWellName & " " & mrs_Well!Hole
           End If
       End If


     ' mdiGeois.StatusBar1.Panels("pnlWell").Text = sWellName
'       sWellType = mrs_Well!Hole & ""
'       bWellOpen = True



       ChangeSelectedNode mobjWellSelectorTree.SelectedItem

       'MsgBox "" & Trim(sWellName) & " has been activated."

       mobjWellSelectorTree.SetFocus

   Else
      'wyn 30/07/2003
      ChangeSelectedNode mobjWellSelectorTree.SelectedItem
   End If

   'wyn 31/07/03
   CurrentProject

exit_sub:
   Screen.MousePointer = vbDefault
   
   Exit Sub

err_handler:
    ThisModule = ".btnOK_Click"
   ' LogError Err.Number, Err.Description, ThisModule
    Resume Next 'exit_sub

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
    For intCount = 1 To mobjWellSelectorTree.Nodes.Count
        If Not mobjWellSelectorTree.Nodes.Item(intCount).Text = "Projects" Then
        mobjWellSelectorTree.Nodes.Item(intCount).Expanded = blnExpand
        End If
    Next
End Sub

'==============================================================================
'Description: Load Projects from the database
'
'Date             Programmer     Comments
'30/07/2003       Wei Nang       Initial Creation
'==============================================================================
Private Sub db_Load_Projects()

    Dim sProject_Name As String
    Dim sSQL As String
    Dim rs_Recordset As ADODB.Recordset
    Dim rs_Well As ADODB.Recordset
    
    On Error GoTo err_handler

    sSQL = "Select * " _
          & "From Well_Projects " _
          & "order by Project_Name"
    Set rs_Recordset = SqlUtil.GetRecordset(mobjConnection, sSQL)

   
    Set mrs_Projects = rs_Recordset.Clone


    sSQL = "Select *  " _
         & "From Well_Table "
    Set rs_Well = SqlUtil.GetRecordset(mobjConnection, sSQL)
    

    Dim NodeKey As String
    Do While Not rs_Recordset.EOF
        NodeKey = "Z" & rs_Recordset.Fields("Project_ID").Value
        sProject_Name = rs_Recordset.Fields("Project_Name").Value
        rs_Well.Filter = adFilterNone
        rs_Well.Filter = "Project_ID ='" & rs_Recordset.Fields("Project_ID").Value & "'"
        If Not (rs_Well.EOF And rs_Well.BOF) Then
          Set nodX = mobjWellSelectorTree.Nodes.Add("root", tvwChild, NodeKey, sProject_Name, "POpen")
        Else
          Set nodX = mobjWellSelectorTree.Nodes.Add("root", tvwChild, NodeKey, sProject_Name, "PClosed")
        End If
        rs_Well.Filter = adFilterNone
        nodX.Tag = "P"
        'Debug.Print "Project_Name: " & sProject_Name & " Project_ID: " & NodeKey
        rs_Recordset.MoveNext
    Loop

    rs_Recordset.Close
    Set rs_Recordset = Nothing

exit_sub:
    
    Exit Sub

err_handler:
'    LogError Err.Number, Err.Description, ".db_Load_Projects"
    Resume exit_sub

End Sub

'==============================================================================
'Description: Assigned Well and sidetrack to project nodes.
'
'Date             Programmer     Comments
'30/07/2003       Wei Nang       Initial Creation
'==============================================================================
Private Sub ProjectChildNodes(prs_recordset As ADODB.Recordset)

Dim NodeKey As String

On Error GoTo err_handler


   prs_recordset.MoveFirst
   Do While Not prs_recordset.EOF

      'Debug.Print prs_recordset.Fields("WellName").Value
      If Not IsNull(prs_recordset.Fields("Project_ID").Value) Then
         'Well with assigned to project.
         NodeKey = "Z" & CStr(prs_recordset.Fields("HOLE_ID").Value)
         Set nodX = mobjWellSelectorTree.Nodes(NodeKey)
         NodeKey = "Z" & CStr(prs_recordset.Fields("Project_ID").Value)
         Set nodX.Parent = mobjWellSelectorTree.Nodes(NodeKey)

         nodX.Parent.Sorted = True
         If WellAuthorisation(prs_recordset!Well_ID) = True Then
            If Mid$(nodX.Key, 2) = CStr(HoleId) Then
               nodX.EnsureVisible
               nodX.Selected = True
               Set CurrentNode = nodX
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
'    LogError Err.Number, Err.Description, Me.Name & ".db_Load_Projects"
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
    '      If mobjWellSelectorTree.SelectedItem.Tag = "P" Then
    '         sProjectID = Right(mobjWellSelectorTree.SelectedItem.Key, Len(mobjWellSelectorTree.SelectedItem.Key) - 1)
    '         sProjectName = mobjWellSelectorTree.SelectedItem.Text
    '         Debug.Print "Current Project Name/ReLoad tag P: " & sProjectName
    '      Else
        If mobjWellSelectorTree.SelectedItem.Tag <> "P" Then
           'From HoleID get current ProjectID
           mrs_Well.Filter = adFilterNone
           mrs_Well.Filter = "Hole_ID =" & SqlChar(Right(mobjWellSelectorTree.SelectedItem.Key, Len(mobjWellSelectorTree.SelectedItem.Key) - 1))
    
           If Not IsNull(mrs_Well.Fields("Project_ID").Value) Then
              sProjectID = mrs_Well.Fields("Project_ID").Value
              mrs_Projects.Filter = adFilterNone
              mrs_Projects.Filter = "Project_ID =" & SqlChar(sProjectID)
              sProjectName = mrs_Projects.Fields("Project_Name").Value
'              If Cur_DisplayUnit <> mrs_Projects.Fields("Project_Units_ID").Value Then
'
'                 Cur_DisplayUnit = mrs_Projects.Fields("Project_Units_ID").Value
'                 bUpdateUOM = True
'              End If
              mrs_Projects.Filter = adFilterNone
    
              ' Get current output units display setting
              'Cur_DisplayUnit = GetSettingFromRS(App.Title, "Settings", "UnitsOfMeasure", "")
'              If Cur_DisplayUnit = "" Then
'                 Cur_DisplayUnit = "MetricUnits_Id"
'                 bUpdateUOM = True
'                 'UpdateSettingInRS App.Title, "Settings", "UnitsOfMeasure", "MetricUnits_Id"
'              End If
'
'              If bUpdateUOM Then
'                 UpdateUnitsMenu
'              End If
'              UpdateUOM_Setting
              'Debug.Print "Current Project Name/ReLoad: " & sProjectName
           Else
              MsgBox "Unexpected error.  Invalid data.  Please contact Petroleum Data Systems International Pty Ltd.", vbExclamation + vbOKOnly, "Error"
              sProjectID = ""
              sProjectName = ""
           End If
    
           gblnWellAuthorisation = WellAuthorisation(mrs_Well!Well_ID)
    
           mrs_Well.Filter = adFilterNone
        End If
     End If
exit_sub:
    mrs_Well.Filter = adFilterNone
    Exit Sub

err_handler:
'    LogError Err.Number, Err.Description, Me.Name & ".CurrentProject"
    Resume exit_sub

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

    WellAuthorisation = True
    Exit Function
    'TODO: implement this
''    If Not objCurrentUser Is Nothing Then
'        Dim objPermission As clsModuleAccessCol
'        Set objPermission = objCurrentUser.GetWellModuleAccess(ps_WellID)
'        If objPermission Is Nothing Then
'            Exit Function
'        End If
'        WellAuthorisation = (objCurrentUser.GetWellModuleAccess(ps_WellID).GetReadAccess > 0)
'        Exit Function
''    End If

err_handler:
'    LogError Err.Number, Err.Description, Me.Name & ".WellAuthorsation"
    WellAuthorisation = False
'    Resume exit_function

End Function

'==============================================================================
'Description: Load Well Security information
'
'Date             Programmer     Comments
'04/08/2003       Wei Nang       Initial Creation
'==============================================================================
Private Sub db_Load_WellSecurity()

Dim sSQL As String
Dim rs_Recordset As ADODB.Recordset

On Error GoTo err_handler

   'Clear Recordset if it is already set
'   Set rs_Recordset = Nothing

   sSQL = "select Well_User_ID, Well_ID, Sec_User " _
         & "from Well_User_Sec "

'   RWEB_Open
'   Set rs_Recordset = Nothing
'   Set rs_Recordset = New ADODB.Recordset
'   rs_Recordset.CursorLocation = adUseClient
'   rs_Recordset.Open sSQL, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
'   'rs_Recordset.Open sSQL, cnRweb, adOpenStatic, adLockOptimistic, adCmdText
'   Set rs_Recordset.ActiveConnection = Nothing
'   RWEB_Close

    Set rs_Recordset = SqlUtil.GetRecordset(mobjConnection, sSQL)
   Set mrs_WellSecurity = rs_Recordset.Clone

exit_sub:
    Set rs_Recordset = Nothing
'    RWEB_Close
    Exit Sub

err_handler:
'    LogError Err.Number, Err.Description, Me.Name & ".db_Load_WellSecurity"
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
  If CurrentNode.Tag <> "P" Then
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
'    LogError Err.Number, Err.Description, Me.Name & ".WellSecurity_CheckNode"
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
Dim sSQL As String

On Error GoTo err_handler

   'loop tree to update changes
   li_NodeCount = mobjWellSelectorTree.Nodes.Count
   For li_Count = 1 To li_NodeCount

      Set lnod_X = mobjWellSelectorTree.Nodes(li_Count)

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
'  LogError Err.Number, Err.Description, Me.Name & ".AssignWellSecurity"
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
    lngNodeCount = mobjWellSelectorTree.Nodes.Count
    For i = 1 To lngNodeCount
        mobjWellSelectorTree.Nodes(i).Expanded = False
    Next i

    'Focus to selected well and ensure it in visible area
    If Not SelectedNode Is Nothing Then
        SelectedNode.Selected = True
        SelectedNode.EnsureVisible
'        If SelectedNode.Tag <> "P" Then
'            mdiGeois.WellSelected True
'            'SelectedNode.Selected = True
'        End If

        'Set mdiGeois.CurrentNode = SelectedNode
    Else
        mobjWellSelectorTree.Nodes("root").Expanded = True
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

Private Sub Class_Terminate()
    SqlUtil.DestroyConnection mobjConnection
End Sub

Private Sub mobjWellSelectorTree_AfterLabelEdit(Cancel As Integer, NewString As String)
    Cancel = True
End Sub

Private Sub mobjWellSelectorTree_BeforeLabelEdit(Cancel As Integer)
    Cancel = True
End Sub

Private Sub mobjWellSelectorTree_Collapse(ByVal Node As MSComctlLib.Node)
    mobjWellSelectorTree_NodeClick Node
End Sub

Private Sub mobjWellSelectorTree_DblClick()

    If mobjWellSelectorTree.SelectedItem.Key <> "root" Then
        btnOK_Click
    End If
    
End Sub

Private Sub mobjWellSelectorTree_Expand(ByVal Node As MSComctlLib.Node)

   mobjWellSelectorTree_NodeClick Node

   'wyn 30/07/2003
   If Node.Tag = "P" Then
      ChangeSelectedNode Node
   End If
   
End Sub

Private Sub mobjWellSelectorTree_MouseDown(Button As Integer, Shift As Integer, X As Single, y As Single)
    mobjWellSelectorTree_BeforeLabelEdit -1
End Sub

Private Sub mobjWellSelectorTree_MouseUp(Button As Integer, Shift As Integer, X As Single, y As Single)
    mobjWellSelectorTree_BeforeLabelEdit -1
End Sub

Private Sub mobjWellSelectorTree_NodeClick(ByVal Node As MSComctlLib.Node)
' Set mdiGeois.CurrentNode = Node
'
'  If Node.Key = "root" Then
'    mdiGeois.mnuFileDelete.Enabled = False
'    mdiGeois.mnuDeleteSideTrack.Enabled = False
'  ' mdiGeois.mnuEdit.Enabled = False
'  ' mdiGeois.mnuEditSideTrack.Enabled = False
'    mdiGeois.mnuNewSideTrack.Enabled = False
''    mdiGeois.mnuFileCopyWell.Enabled = False
'
'    btnOK.Enabled = False
'  ElseIf Node.Tag = "P" Then
'   'wyn 31/07/2003
'   mdiGeois.mnuFileDelete.Enabled = False
'   mdiGeois.mnuDeleteSideTrack.Enabled = False
'  Else
'      'wyn 06/08/2003 - Well authorisation
'      If mblnSkipCheckNode = False Then
'         'WellSecurity_CheckNode
'         WellSecurity_CheckNode Node
'         If gblnWellAuthorisation = False Then
'            'MsgBox "You are not authorised!" & vbNewLine & "Please consult with your Administrator or Operations Geologist.", vbOKOnly + vbExclamation, "Well Security"
'            mdiGeois.mnuFileDelete.Enabled = False
'            mdiGeois.mnuDeleteSideTrack.Enabled = False
'            Node.Image = "noEntry"
'            mdiGeois.mnuFileExport.Enabled = False
'            mdiGeois.mnuFileExport.Visible = False
'
'            mdiGeois.mnuFileQueryExport.Enabled = False
'
'            mdiGeois.mnuEditDrillData.Enabled = False
'            mdiGeois.mnuEditGasData.Enabled = False
'            mdiGeois.mnuEditLWD.Enabled = False
'
''            mdiGeois.mnuFileCopyWell.Enabled = False
'
'            'Exit Sub
'         End If
'      End If
'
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
'      mdiGeois.mnuFileExport.Enabled = False
'      mdiGeois.mnuFileExport.Visible = False
'      mdiGeois.mnuFileQueryExport.Enabled = True
'
'      mdiGeois.mnuEditDrillData.Enabled = True
'      mdiGeois.mnuEditGasData.Enabled = True
'      mdiGeois.mnuEditLWD.Enabled = True
''      mdiGeois.mnuFileCopyWell.Enabled = bWriteOK
'   End If
'  End If

  ' mdiGeois.mnuDeleteSideTrack.Enabled = True
  ' mdiGeois.mnuNewSideTrack.Enabled = True
  ' mdiGeois.mnuEdit.Enabled = True
  ' mdiGeois.mnuEditSideTrack.Enabled = True

'   If Mid$(Node.Key, 2) = HoleID Then
'        mdiGeois.WellSelected True
'    Else
'        mdiGeois.WellSelected False
'   End If
End Sub

Private Function GetWellId() As String
    
    If Trim$(HoleId) = "" Then
        Exit Function
    End If
    
    On Error GoTo ErrorHandler
    
    Dim strSql As String
    strSql = "Select WellId From tblSideTrack Where HoleId = '" + SqlUtil.SqlSafe(HoleId) + "'"
    
    Dim adr As ADODB.Recordset
    Set adr = SqlUtil.GetRecordset(mobjConnection, strSql)
    
    If SqlUtil.IsRecordsetNullOrEmpty(adr) Then
        Exit Function
    End If
    
    GetWellId = Trim$(adr("WellId"))
    
    Exit Function
    
ErrorHandler:
    
End Function
