VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form frmReport 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Reporting"
   ClientHeight    =   8895
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   10785
   Icon            =   "frmReport.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8895
   ScaleWidth      =   10785
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdAddFigure 
      Caption         =   "Add Figure"
      Height          =   375
      Left            =   1620
      TabIndex        =   13
      Top             =   8400
      Width           =   1335
   End
   Begin VB.CommandButton cmdAddDoc 
      Caption         =   "Add Document"
      Height          =   375
      Left            =   150
      TabIndex        =   12
      Top             =   8400
      Width           =   1335
   End
   Begin VB.TextBox txtPreparedBy 
      Height          =   315
      Left            =   6090
      TabIndex        =   10
      Top             =   120
      Width           =   3225
   End
   Begin VB.CommandButton cmdAddSection 
      Caption         =   "Add Section"
      Height          =   375
      Left            =   150
      TabIndex        =   9
      Top             =   7920
      Width           =   1335
   End
   Begin VB.CommandButton cmdRemove 
      Caption         =   "Remove"
      Height          =   375
      Left            =   9540
      TabIndex        =   8
      Top             =   3750
      Width           =   1095
   End
   Begin VB.CommandButton cmdMoveDown 
      Height          =   345
      Left            =   9780
      MaskColor       =   &H00FF00FF&
      Picture         =   "frmReport.frx":000C
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   3180
      UseMaskColor    =   -1  'True
      Width           =   465
   End
   Begin VB.CommandButton cmdMoveUp 
      Height          =   345
      Left            =   9780
      MaskColor       =   &H00FF00FF&
      Picture         =   "frmReport.frx":010E
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   2760
      UseMaskColor    =   -1  'True
      Width           =   465
   End
   Begin MSComctlLib.TreeView tvwReport 
      Height          =   7185
      Left            =   5010
      TabIndex        =   5
      Top             =   570
      Width           =   4305
      _ExtentX        =   7594
      _ExtentY        =   12674
      _Version        =   393217
      HideSelection   =   0   'False
      Indentation     =   265
      LineStyle       =   1
      Style           =   7
      FullRowSelect   =   -1  'True
      Appearance      =   1
   End
   Begin MSComctlLib.ListView lvwSections 
      Height          =   7185
      Left            =   120
      TabIndex        =   4
      Top             =   570
      Width           =   4635
      _ExtentX        =   8176
      _ExtentY        =   12674
      LabelWrap       =   -1  'True
      HideSelection   =   0   'False
      FullRowSelect   =   -1  'True
      _Version        =   393217
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      Appearance      =   1
      NumItems        =   0
   End
   Begin VB.TextBox txtReportTitle 
      Height          =   315
      Left            =   1230
      TabIndex        =   2
      Top             =   120
      Width           =   3495
   End
   Begin VB.CommandButton CancelButton 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   5040
      TabIndex        =   1
      Top             =   7920
      Width           =   1215
   End
   Begin VB.CommandButton OKButton 
      Caption         =   "Generate"
      Height          =   375
      Left            =   3480
      TabIndex        =   0
      Top             =   7920
      Width           =   1215
   End
   Begin VB.Label Label2 
      Caption         =   "Prepared By"
      Height          =   195
      Left            =   5010
      TabIndex        =   11
      Top             =   240
      Width           =   1065
   End
   Begin VB.Label Label1 
      Caption         =   "Report Title"
      Height          =   195
      Left            =   150
      TabIndex        =   3
      Top             =   180
      Width           =   945
   End
End
Attribute VB_Name = "frmReport"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit



Dim bUseTOC As Boolean
Dim bUseTOF As Boolean
Dim bUseTitlePage As Boolean

Dim bOkToDrag As Boolean
Dim bDragging As Boolean

Dim mfX As Single
Dim mfY As Single
Dim moNode As Node
Dim m_iScrollDir As Integer 'Which way to scroll
Dim mbFlag As Boolean





Private Sub CancelButton_Click()
   Unload Me
End Sub


Private Sub chkWellCompletionDetails_Click()

End Sub


Private Sub cmdAddDoc_Click()
Dim oItem As MSComctlLib.ListItem
Dim oNode As MSComctlLib.Node
Dim dtDateTime As Date
Dim sKey As String

   dtDateTime = Now
   
   sKey = "DOCHDR-"
   
   sKey = sKey & DateSerial(Year(dtDateTime), Month(dtDateTime), Day(dtDateTime))
   sKey = sKey & TimeSerial(Hour(dtDateTime), Minute(dtDateTime), Second(dtDateTime))
   
   On Error Resume Next
   Set oNode = tvwReport.Nodes.Add("DOCROOT", tvwChild, sKey, "DOCHDR")
   On Error GoTo 0

End Sub

Private Sub cmdAddFigure_Click()
Dim oItem As MSComctlLib.ListItem
Dim oNode As MSComctlLib.Node
Dim dtDateTime As Date
Dim sKey As String

   dtDateTime = Now
   
   sKey = "FIGHDR-"
   
   sKey = sKey & DateSerial(Year(dtDateTime), Month(dtDateTime), Day(dtDateTime))
   sKey = sKey & TimeSerial(Hour(dtDateTime), Minute(dtDateTime), Second(dtDateTime))
   
   On Error Resume Next
   Set oNode = tvwReport.Nodes.Add("DOCROOT", tvwChild, sKey, "FIGHDR")
   On Error GoTo 0
End Sub


Private Sub cmdAddSection_Click()
Dim oItem As MSComctlLib.ListItem
Dim oNode As MSComctlLib.Node
Dim dtDateTime As Date
Dim sKey As String

   dtDateTime = Now
   
   sKey = "SECTHDR-"
   
   sKey = sKey & DateSerial(Year(dtDateTime), Month(dtDateTime), Day(dtDateTime))
   sKey = sKey & TimeSerial(Hour(dtDateTime), Minute(dtDateTime), Second(dtDateTime))
   
   On Error Resume Next
   Set oNode = tvwReport.Nodes.Add("DOCROOT", tvwChild, sKey, "SECTHDR")
   On Error GoTo 0

End Sub




Private Sub cmdMoveDown_Click()
'Dim oNode As MSComctlLib.Node
'Dim oNextNode As MSComctlLib.Node
'Dim oMoveNode As MSComctlLib.Node
'
'   Set oMoveNode = tvwReport.SelectedItem
'   Set oNextNode = oMoveNode.Next
'
'   If Not (oNextNode Is Nothing) Then
'      tvwReport.Nodes.Remove tvwReport.SelectedItem.Index
'
'      Set oNode = tvwReport.Nodes.Add(oNextNode, tvwNext, oMoveNode.Key, oMoveNode.Text)
'
'      oNode.Selected = True
'      'tvwReport.SelectedItem = oNode
'   End If
'
Dim oNode As MSComctlLib.Node
Dim oNextNode As MSComctlLib.Node
Dim oMoveNode As MSComctlLib.Node
Dim sMoveNodeKey As String
Dim colNodes As Collection
Dim colChild As Collection
Dim bChild As Boolean
Dim sRemoveNodeKey As String

   
   Set oMoveNode = tvwReport.SelectedItem
   sMoveNodeKey = oMoveNode.Key
   oMoveNode.Key = "*" & oMoveNode.Key
   sRemoveNodeKey = oMoveNode.Key
   
   Set oNextNode = oMoveNode.Next
   
   If Not (oNextNode Is Nothing) Then
      
      Set oNode = tvwReport.Nodes.Add(oNextNode.Key, tvwNext, sMoveNodeKey, oMoveNode.Text)
      
      'Set oMoveNode.Previous = oPrevNode.Previous
      Set colNodes = New Collection
      Set colChild = New Collection
      
      If oMoveNode.Children > 0 Then
         Do While (Not oMoveNode Is Nothing)
            
            'Debug.Print oNode.Text
            bChild = False
            
            If Not (oMoveNode.Child Is Nothing) Then
               colNodes.Add oMoveNode.Key
               Set oMoveNode = oMoveNode.Child
               bChild = True
            ElseIf Not (oMoveNode.Next Is Nothing) Then
               Set oMoveNode = oMoveNode.Next
            Else
               Set oMoveNode = Nothing
               Do While colNodes.Count > 0
                  'If colNodes.Count > 0 Then
                     'Set oMoveNode = tvwReport.Nodes(Mid(colNodes(colNodes.Count), 2))
                     Set oMoveNode = tvwReport.Nodes(colNodes(colNodes.Count))
                     'Set oMoveNode = tvwReport.Nodes("*" & oMoveNode.Key)
                     colNodes.Remove colNodes.Count
                     If colNodes.Count = 0 Then
                        Set oMoveNode = Nothing
                     Else
                        If Not (oMoveNode.Next Is Nothing) Then
                           Set oMoveNode = oMoveNode.Next
                           Exit Do
                        Else
                           Set oMoveNode = Nothing
                        End If
                     End If
                  'Else
                  '   Set oNode = Nothing
                  'End If
               Loop
            End If
            
            If Not (oMoveNode Is Nothing) Then
               sMoveNodeKey = oMoveNode.Key
               oMoveNode.Key = "*" & oMoveNode.Key
               If bChild Then
                  Set oNode = tvwReport.Nodes.Add(Mid(colNodes(colNodes.Count), 2), tvwChild, sMoveNodeKey, oMoveNode.Text)
                  oNode.Expanded = True
                  oNode.EnsureVisible
               Else
                  Set oNode = tvwReport.Nodes.Add(Mid(oMoveNode.Previous.Key, 2), tvwNext, sMoveNodeKey, oMoveNode.Text)
               End If
            End If
         
         Loop
      End If
      'oNode.Selected = True
      'tvwReport.SelectedItem = oNode
   
      tvwReport.Nodes.Remove sRemoveNodeKey
      tvwReport.Nodes(Mid(sRemoveNodeKey, 2)).Selected = True
   
   End If
End Sub

Private Sub cmdMoveUp_Click()
Dim oNode As MSComctlLib.Node
Dim oPrevNode As MSComctlLib.Node
Dim oMoveNode As MSComctlLib.Node
Dim sMoveNodeKey As String
Dim colNodes As Collection
Dim colChild As Collection
Dim bChild As Boolean
Dim sRemoveNodeKey As String

   
   Set oMoveNode = tvwReport.SelectedItem
   sMoveNodeKey = oMoveNode.Key
   oMoveNode.Key = "*" & oMoveNode.Key
   sRemoveNodeKey = oMoveNode.Key
   
   Set oPrevNode = oMoveNode.Previous
   
   If Not (oPrevNode Is Nothing) Then
      
      Set oNode = tvwReport.Nodes.Add(oPrevNode.Key, tvwPrevious, sMoveNodeKey, oMoveNode.Text)
      
      'Set oMoveNode.Previous = oPrevNode.Previous
      Set colNodes = New Collection
      Set colChild = New Collection
      
      If oMoveNode.Children > 0 Then
         Do While (Not oMoveNode Is Nothing)
            
            'Debug.Print oNode.Text
            bChild = False
            
            If Not (oMoveNode.Child Is Nothing) Then
               colNodes.Add oMoveNode.Key
               Set oMoveNode = oMoveNode.Child
               bChild = True
            ElseIf Not (oMoveNode.Next Is Nothing) Then
               Set oMoveNode = oMoveNode.Next
            Else
               Set oMoveNode = Nothing
               Do While colNodes.Count > 0
                  'If colNodes.Count > 0 Then
                     'Set oMoveNode = tvwReport.Nodes(Mid(colNodes(colNodes.Count), 2))
                     Set oMoveNode = tvwReport.Nodes(colNodes(colNodes.Count))
                     'Set oMoveNode = tvwReport.Nodes("*" & oMoveNode.Key)
                     colNodes.Remove colNodes.Count
                     If colNodes.Count = 0 Then
                        Set oMoveNode = Nothing
                     Else
                        If Not (oMoveNode.Next Is Nothing) Then
                           Set oMoveNode = oMoveNode.Next
                           Exit Do
                        Else
                           Set oMoveNode = Nothing
                        End If
                     End If
                  'Else
                  '   Set oNode = Nothing
                  'End If
               Loop
            End If
            
            If Not (oMoveNode Is Nothing) Then
               sMoveNodeKey = oMoveNode.Key
               oMoveNode.Key = "*" & oMoveNode.Key
               If bChild Then
                  Set oNode = tvwReport.Nodes.Add(Mid(colNodes(colNodes.Count), 2), tvwChild, sMoveNodeKey, oMoveNode.Text)
                  oNode.Expanded = True
                  oNode.EnsureVisible
               Else
                  Set oNode = tvwReport.Nodes.Add(Mid(oMoveNode.Previous.Key, 2), tvwNext, sMoveNodeKey, oMoveNode.Text)
               End If
            End If
         
         Loop
      End If
      'oNode.Selected = True
      'tvwReport.SelectedItem = oNode
   
      tvwReport.Nodes.Remove sRemoveNodeKey
      tvwReport.Nodes(Mid(sRemoveNodeKey, 2)).Selected = True
   
   End If
End Sub


Private Sub cmdRemove_Click()
   
   If Not (tvwReport.SelectedItem Is Nothing) Then
      If Not (tvwReport.SelectedItem.Key = "DOCROOT") Then
         If tvwReport.SelectedItem.Children = 0 Then
            tvwReport.Nodes.Remove tvwReport.SelectedItem.Key
         End If
      End If
   End If
            
End Sub


Private Sub Form_Load()
Dim oListItem As ListItem

   lvwSections.View = lvwReport 'lvwList 'lvwSmallIcon 'lvwReport 'lvwList
   
   Set oListItem = lvwSections.ListItems.Add(, "Title", "Title")
   
   lvwSections.ColumnHeaders.Add , , "Available Sections", lvwSections.Width - (Screen.TwipsPerPixelX * 4)
   lvwSections.FullRowSelect = True
   lvwSections.HideColumnHeaders = True
   
'   oListItem.ListSubItems.Add , "Title", "Title"
'   oListItem.ListSubItems.Add , "Table_Of_Contents", "Table Of Contents"
'   oListItem.ListSubItems.Add , "Location_Details", "Location Details"
'   oListItem.ListSubItems.Add , "Participating_Interests", "Participating Interests"
'   oListItem.ListSubItems.Add , "Primary_Dates", "Primary Dates"
'   oListItem.ListSubItems.Add , "Well_Section_Dates", "Well Section Dates"
'   oListItem.ListSubItems.Add , "Well_Status", "Well Status"
'   oListItem.ListSubItems.Add , "Casing_Summary", "Casing Summary"
'   oListItem.ListSubItems.Add , "Hole_Summary", "Hole Summary"
'   oListItem.ListSubItems.Add , "Well_Completion_Details", "Well Completion Details"
'   oListItem.ListSubItems.Add , "Formation_Tops", "Formation Tops"
'   oListItem.ListSubItems.Add , "Wireline_Logging_Temperature_Summary", "Wireline Logging / Temperature Summary"
'   oListItem.ListSubItems.Add , "Wireline_Pressure_Summary", "Wireline Pressure Summary"
'   oListItem.ListSubItems.Add , "Sidewall_Core_Shot_Summary", "Sidewall Core Shot Summary"
'   oListItem.ListSubItems.Add , "Sidewall_Core_Recovery_Tabular_Summary", "Sidewall Core Recovery Tabular Summary"
'   oListItem.ListSubItems.Add , "Rotary_Coring_Summary", "Rotary Coring Summary"
'   oListItem.ListSubItems.Add , "Rotary_Core_Recovery_Tabular_Summary", "Rotary Core Recovery Tabular Summary"
'   oListItem.ListSubItems.Add , "LWD_Summary", "LWD Summary"
'   oListItem.ListSubItems.Add , "Coring_Summary", "Coring Summary"
'   oListItem.ListSubItems.Add , "Geological_Summary", "Geological Summary"
'   oListItem.ListSubItems.Add , "Drilling_Summary", "Drilling Summary"
   
   'o.ListSubItems.Add
   
   lvwSections.ListItems.Add , "Table_Of_Contents", "Table Of Contents"
   lvwSections.ListItems.Add , "Table_Of_Figures", "Table Of Figures"
   lvwSections.ListItems.Add , "Location_Details", "Location Details"
   lvwSections.ListItems.Add , "Participating_Interests", "Participating Interests"
   lvwSections.ListItems.Add , "Primary_Dates", "Primary Dates"
   lvwSections.ListItems.Add , "Well_Section_Dates", "Well Section Dates"
   lvwSections.ListItems.Add , "Well_Status", "Well Status"
   lvwSections.ListItems.Add , "Casing_Summary", "Casing Summary"
   lvwSections.ListItems.Add , "Hole_Summary", "Hole Summary"
   lvwSections.ListItems.Add , "Well_Completion_Details", "Well Completion Details"
   lvwSections.ListItems.Add , "Formation_Tops", "Formation Tops"
   lvwSections.ListItems.Add , "Wireline_Logging_Temperature_Summary", "Wireline Logging / Temperature Summary"
   lvwSections.ListItems.Add , "Wireline_Pressure_Summary", "Wireline Pressure Summary"
   lvwSections.ListItems.Add , "Sidewall_Core_Shot_Summary", "Sidewall Core Shot Summary"
   lvwSections.ListItems.Add , "Sidewall_Core_Recovery_Tabular_Summary", "Sidewall Core Recovery Tabular Summary"
   lvwSections.ListItems.Add , "Rotary_Coring_Summary", "Rotary Coring Summary"
   lvwSections.ListItems.Add , "Rotary_Core_Recovery_Tabular_Summary", "Rotary Core Recovery Tabular Summary"
   lvwSections.ListItems.Add , "LWD_Summary", "LWD Summary"
   lvwSections.ListItems.Add , "Coring_Summary", "Coring Summary"
   lvwSections.ListItems.Add , "Geological_Summary", "Geological Summary"
   lvwSections.ListItems.Add , "Drilling_Summary", "Drilling Summary"

   tvwReport.Nodes.Clear
   
   tvwReport.Nodes.Add , , "DOCROOT", "Document"
   
End Sub


Private Sub lvwSections_BeforeLabelEdit(Cancel As Integer)
   Cancel = True
End Sub


Private Sub lvwSections_DblClick()
Dim oItem As MSComctlLib.ListItem
Dim oNode As MSComctlLib.Node

   If (lvwSections.SelectedItem Is Nothing) Then
      Exit Sub
   End If
   
   Set oItem = lvwSections.SelectedItem
   
   oItem.EnsureVisible
   
   On Error Resume Next
   Set oNode = tvwReport.Nodes.Add("DOCROOT", tvwChild, oItem.Key, oItem.Text)
   oNode.EnsureVisible
   On Error GoTo 0
End Sub


Private Sub lvwSections_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
   If Button = vbLeftButton Then
      If Not bDragging Then
         If Not (lvwSections.SelectedItem Is Nothing) Then
            lvwSections.DragIcon = lvwSections.SelectedItem.CreateDragImage
            bDragging = True
            lvwSections.Drag vbBeginDrag
         End If
      End If
   End If

End Sub

Private Sub OKButton_Click()
      
   Load frmReportGenerate
   
   frmReportGenerate.sReportName = txtReportTitle.Text
   frmReportGenerate.sPreparedBy = txtPreparedBy
   
   frmReportGenerate.Show vbModal
   
   ReleaseObject frmReportGenerate
   
End Sub


Private Sub tvwReport_BeforeLabelEdit(Cancel As Integer)

   If Left$(tvwReport.SelectedItem.Key, 8) = "SECTHDR-" Then
   ElseIf Left$(tvwReport.SelectedItem.Key, 7) = "DOCHDR-" Then
   Else
      Cancel = True
   End If
End Sub


Private Sub tvwReport_DragDrop(Source As Control, X As Single, Y As Single)
Dim oItem As MSComctlLib.ListItem
Dim oNode As MSComctlLib.Node
Dim oPrevNode As MSComctlLib.Node
Dim oMoveNode As MSComctlLib.Node
Dim sKey As String

'   'MsgBox "Drop"
'   Call tvwReport_Click
'
'   'tvwReport.Drag vbEndDrag
   
   bDragging = False
   
'MsgBox Source.Name
   If Source.Name = "lvwSections" Then
      On Error Resume Next
      Set oItem = Source.SelectedItem
      If Not (oItem Is Nothing) Then
         'oItem.Ghosted = True
         'lvwSections.ListItems(oItem.Key).Ghosted = True
         On Error Resume Next
         Set oNode = tvwReport.Nodes.Add("DOCROOT", tvwChild, oItem.Key, oItem.Text)
         oNode.EnsureVisible
      End If
      On Error GoTo 0
      Exit Sub
   End If
   
        If Not (tvwReport.DropHighlight Is Nothing) Then
        
         If moNode.Key = tvwReport.DropHighlight.Key Then
            GoTo exit_sub
         End If
          'Debug.Print moNode.Text & " was dropped on " & _
          tvwReport.DropHighlight.Text
        

         Set oPrevNode = tvwReport.DropHighlight
         Set oMoveNode = moNode
         
         sKey = oMoveNode.Key
         'oMoveNode.Key = "IAmMoving"
         
         'Set oPrevNode = oMoveNode.Previous
         
         If Not (oPrevNode Is Nothing) Then
            
            Set oMoveNode.parent = oPrevNode
'            Set oNode = tvwReport.Nodes.Add(oPrevNode, tvwChild, sKey, oMoveNode.Text)
'            tvwReport.Nodes.Remove oMoveNode.Index 'tvwReport.SelectedItem.Index
            
            'oNode.Selected = True
            'tvwReport.SelectedItem = oNode
         End If
        
        End If
        
exit_sub:
        Set tvwReport.DropHighlight = Nothing
        Set moNode = Nothing
   
End Sub



Private Sub tvwReport_DragOver(Source As Control, X As Single, Y As Single, State As Integer)
        Set tvwReport.DropHighlight = tvwReport.HitTest(X, Y)
        mfX = X
        mfY = Y
        If Y > 0 And Y < 100 Then 'scroll up
          m_iScrollDir = -1
          'Timer1.Enabled = True
        ElseIf Y > (tvwReport.Height - 200) And Y < tvwReport.Height Then
        'scroll down
          m_iScrollDir = 1
          'Timer1.Enabled = True
        Else
          'Timer1.Enabled = False
        End If
End Sub

Private Sub tvwReport_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
'   If Button = vbLeftButton Then
'      bOkToDrag = True
'   Else
'      bOkToDrag = False
'   End If
       tvwReport.DropHighlight = tvwReport.HitTest(X, Y)
       'Make sure we are over a Node
       If Not tvwReport.DropHighlight Is Nothing Then
          tvwReport.SelectedItem = tvwReport.HitTest(X, Y)
          Set moNode = tvwReport.SelectedItem ' Set the item being dragged.
       End If
       Set tvwReport.DropHighlight = Nothing
End Sub

Private Sub tvwReport_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
'   If bOkToDrag Then
'   'If Button = vbLeftButton Then
'      tvwReport.Drag vbBeginDrag
'   End If
   If Button = vbLeftButton Then
      If Not bDragging Then
         If Not (tvwReport.SelectedItem Is Nothing) Then
            tvwReport.DragIcon = tvwReport.SelectedItem.CreateDragImage
            bDragging = True
            tvwReport.Drag vbBeginDrag
         End If
      End If
   End If
End Sub

Private Sub tvwReport_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
'   bOkToDrag = False
'   tvwReport.Drag vbEndDrag
   If bDragging Then
      bDragging = False
   End If
End Sub

