Attribute VB_Name = "UIHelper"
Option Explicit


Public Const MESSAGE_ID_CLICK As Long = 1
Public Const MESSAGE_ID_HEADER_CLICK As Long = 2
'


'==============================================================================
'Description: Sets up the tree view with well security.
'
'Date             Programmer     Comments
'1/08/2003        Wei Nang       Initial Creation
'==============================================================================
Public Sub PopulateWellTree(ByRef tvwWellSecurity As TreeView, ByRef ImageList1 As ImageList, ByRef ProjectsData As ADODB.Recordset)
Dim lnod_X As Node
Dim ls_ProjectNodeKey As String
Dim ls_ProjectName As String
Dim ls_PrevProjectName As String
Dim ls_WellNodeKey As String
Dim ls_WellName As String
Dim rs_Recordset As ADODB.Recordset
  
On Error GoTo err_handler
   
   If DEBUG_ON Then Debug.Print "SetupTreeView started"

   'Setup tree
   Set tvwWellSecurity.ImageList = ImageList1
   tvwWellSecurity.Nodes.Clear
   
   'Add a Root Node
   Set lnod_X = tvwWellSecurity.Nodes.Add(, , "root", "Projects", "POpen")
   lnod_X.Tag = "root"
   lnod_X.Expanded = True
   
   If DEBUG_ON Then Debug.Print "node:" & lnod_X.Text & "nodeTag:" & lnod_X.Tag & "nodekey: " & lnod_X.Key
         
   Set rs_Recordset = ProjectsData

   If Not (rs_Recordset.EOF And rs_Recordset.BOF) Then
      'Add nodes to tree
      rs_Recordset.MoveFirst
      ls_ProjectNodeKey = rs_Recordset.Fields("Project_ID").Value
      ls_ProjectName = rs_Recordset.Fields("Project_Name").Value
      ls_PrevProjectName = ""
      
      While Not rs_Recordset.EOF
         If StrComp(UCase(ls_PrevProjectName), UCase(ls_ProjectName)) <> 0 Then
            '====================
            'Add Projects to root
            '====================
            If Not IsNull(rs_Recordset.Fields("Well_ID").Value) Then
              Set lnod_X = tvwWellSecurity.Nodes.Add("root", tvwChild, ls_ProjectNodeKey, ls_ProjectName, "POpen")
              'ls_WellNodeKey = "Z" & rs_Recordset.Fields("Well_ID").Value
              ls_WellNodeKey = rs_Recordset.Fields("Well_ID").Value
              ls_WellName = rs_Recordset.Fields("Well_Name").Value
              lnod_X.Tag = "P"
              lnod_X.Expanded = True
              If DEBUG_ON Then Debug.Print "Add Project node:" & lnod_X.Text & " nodeTag:" & lnod_X.Tag & " nodekey: " & lnod_X.Key
              
              '====================
              'Add first Wells to Project
              '====================
              Set lnod_X = tvwWellSecurity.Nodes.Add(ls_ProjectNodeKey, tvwChild, ls_WellNodeKey, ls_WellName, "closed")
              lnod_X.Tag = "W"
              If DEBUG_ON Then Debug.Print "node:" & lnod_X.Text & " nodeTag:" & lnod_X.Tag & " nodekey: " & lnod_X.Key
            Else
              Set lnod_X = tvwWellSecurity.Nodes.Add("root", tvwChild, ls_ProjectNodeKey, ls_ProjectName, "PClosed")
              lnod_X.Tag = "P"
              If DEBUG_ON Then Debug.Print "node:" & lnod_X.Text & " nodeTag:" & lnod_X.Tag & " nodekey: " & lnod_X.Key
            End If
            
         Else
            '====================
            'Add subsequent Wells to Project
            '====================
            'ls_WellNodeKey = rs_Recordset.Fields("Well_ID").Value
            'ls_WellName = rs_Recordset.Fields("Well_Name").Value
            Set lnod_X = tvwWellSecurity.Nodes.Add(ls_ProjectNodeKey, tvwChild, ls_WellNodeKey, ls_WellName, "closed")
            lnod_X.Tag = "W"
            If DEBUG_ON Then Debug.Print "Add Subsequent Well node:" & lnod_X.Text & " nodeTag:" & lnod_X.Tag & " nodekey: " & lnod_X.Key
         End If
         
         ls_PrevProjectName = rs_Recordset.Fields("Project_Name").Value
         rs_Recordset.MoveNext
         If Not (rs_Recordset.EOF) Then
            ls_ProjectNodeKey = rs_Recordset.Fields("Project_ID").Value
            ls_ProjectName = rs_Recordset.Fields("Project_Name").Value
            If Not IsNull(rs_Recordset.Fields("Well_ID").Value) Then
               ls_WellNodeKey = rs_Recordset.Fields("Well_ID").Value
               ls_WellName = rs_Recordset.Fields("Well_Name").Value
            End If
         End If
   
      Wend
    
   End If
   
exit_sub:
   ' RWEB_Close
    If DEBUG_ON Then Debug.Print "Exiting SetupTreeView"
    Set lnod_X = Nothing
    Exit Sub
    
err_handler:
    'LogError Err.Number, Err.Description, Me.name & ".SetupTreeView"
    Resume Next 'exit_sub

End Sub

Public Sub CheckAllNodes(ByRef TreeView As TreeView)
    
    Dim objNode As Node
    For Each objNode In TreeView.Nodes
        objNode.Checked = True
    Next objNode
    
End Sub

Public Sub UncheckAllNodes(ByRef TreeView As TreeView)
    
    Dim objNode As Node
    For Each objNode In TreeView.Nodes
        objNode.Checked = False
    Next objNode
    
End Sub

Public Function GetSelectedWells(ByRef TreeView As TreeView) As Collection
    
    Dim objNode As Node, colWells As Collection
    Set colWells = New Collection
    
    For Each objNode In TreeView.Nodes
        If objNode.Checked Then
            If objNode.Tag = "W" Then
                colWells.Add objNode.Key
            End If
        End If
    Next objNode
    
    Set GetSelectedWells = colWells
    
End Function

Public Function GetNextCheckBoxStatus(ByVal Status As AggregateAccessStatus) As AggregateAccessStatus
    
    If Status = None Then
        GetNextCheckBoxStatus = All
    ElseIf Status = All Then
        GetNextCheckBoxStatus = None
    ElseIf Status = Mixed Then
        GetNextCheckBoxStatus = All
    End If
            
End Function

Public Sub SelectComboBoxMemberByText(ByRef ComboBox As ComboBox, ByVal SelectedValue As String)
    
    Dim i As Long
    For i = 0 To ComboBox.ListCount - 1
        If ComboBox.List(i) = SelectedValue Then
            Exit For
        End If
    Next i
    
    If i < ComboBox.ListCount Then
        ComboBox.ListIndex = i
    Else
        ComboBox.ListIndex = -1
    End If
    
End Sub

Public Sub HilightTextBox(ByRef TextBox As TextBox)
        
    On Error GoTo ErrorHandler
    
    TextBox.SelStart = 0
    TextBox.SelLength = Len(TextBox.Text)
    
    Exit Sub
    
ErrorHandler:
    
End Sub

Public Sub DisableTextBox(ByRef TextBox As TextBox)
    
    TextBox.Locked = True
    TextBox.BackColor = vbButtonFace
    
End Sub

Public Sub EnableTextBox(ByRef TextBox As TextBox)
    
    TextBox.Locked = False
    TextBox.BackColor = vbWindowBackground
    
End Sub
