VERSION 5.00
Object = "{00028CDA-0000-0000-0000-000000000046}#6.0#0"; "tdbg6.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmWellSecurity 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Well Security"
   ClientHeight    =   6150
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9135
   HelpContextID   =   19
   Icon            =   "frmWellSecurity.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6150
   ScaleWidth      =   9135
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnDuplicate 
      Caption         =   "&Duplicate Security"
      Height          =   375
      Left            =   5970
      TabIndex        =   6
      Top             =   5595
      Width           =   1470
   End
   Begin VB.CommandButton btnModuleSecurity 
      Caption         =   "&Module Security"
      Height          =   375
      Left            =   7560
      TabIndex        =   5
      Top             =   5595
      Width           =   1470
   End
   Begin TrueDBGrid60.TDBGrid dbgWellSecurity 
      Height          =   4785
      Left            =   150
      OleObjectBlob   =   "frmWellSecurity.frx":08CA
      TabIndex        =   0
      Top             =   390
      Width           =   4125
   End
   Begin VB.Frame Frame1 
      Caption         =   "Set Well Security"
      Height          =   5295
      Left            =   30
      TabIndex        =   3
      Top             =   90
      Width           =   9015
      Begin MSComctlLib.ImageList ImageList1 
         Left            =   8310
         Top             =   4590
         _ExtentX        =   1005
         _ExtentY        =   1005
         BackColor       =   -2147483643
         ImageWidth      =   16
         ImageHeight     =   16
         MaskColor       =   16711935
         _Version        =   393216
         BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
            NumListImages   =   8
            BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frmWellSecurity.frx":2FDF
               Key             =   "PClosed"
               Object.Tag             =   "PClosed"
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frmWellSecurity.frx":30F1
               Key             =   "selected_open"
               Object.Tag             =   "selected_open"
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frmWellSecurity.frx":3443
               Key             =   "POpen"
               Object.Tag             =   "POpen"
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frmWellSecurity.frx":3555
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frmWellSecurity.frx":3667
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frmWellSecurity.frx":3779
               Key             =   "selected_closed"
               Object.Tag             =   "selected_closed"
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frmWellSecurity.frx":3ACB
               Key             =   "open"
               Object.Tag             =   "open"
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frmWellSecurity.frx":3BDD
               Key             =   "closed"
               Object.Tag             =   "closed"
            EndProperty
         EndProperty
      End
      Begin MSComctlLib.TreeView tvwWellSecurity 
         Height          =   4815
         Left            =   4710
         TabIndex        =   1
         Top             =   270
         Width           =   4155
         _ExtentX        =   7329
         _ExtentY        =   8493
         _Version        =   393217
         Indentation     =   353
         LabelEdit       =   1
         Style           =   7
         Checkboxes      =   -1  'True
         Appearance      =   1
      End
   End
   Begin VB.CommandButton btnCancel 
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   4380
      TabIndex        =   4
      Top             =   5595
      Width           =   1470
   End
   Begin VB.CommandButton btnOk 
      Caption         =   "&OK"
      Height          =   375
      Left            =   2790
      TabIndex        =   2
      Top             =   5595
      Width           =   1470
   End
End
Attribute VB_Name = "frmWellSecurity"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False



Option Explicit

' ## Public declarations
Public ConnectionString As String
Public mstrCurrentWell As String               ' ## The currently selected well (in R-WEB)
Public mstrCurrentWellID As String             ' ## The currently selected well ID (in R-WEB)
Public ErrorNumber As Long
Public ErrorMsg As String
Public gblnRefreshWellSecurity As Boolean


' ## Private declarations
Private mrs_Projects As ADODB.Recordset
Private mrs_Users As ADODB.Recordset
Private mrs_WellSecurity As ADODB.Recordset
Private mi_ProjectNodeCount As Integer
Private ms_UserID As String
Private DataChanged As Boolean
Private mblnNoTreeRefresh As Boolean




Private Sub btnDuplicate_Click()
'    ' ## Flag the tree view to not be recreated
'    mblnNoTreeRefresh = True
'
'    ' ## Show the duplicate well security form
'    Load frmDuplicateWell
'    frmDuplicateWell.mstrDatabaseConnection = Me.ConnectionString
'    frmDuplicateWell.Show vbModal, Me
'
'    ' ## As database security settings may now have changed we reload our recordsets.
'    db_Load_WellSecurity
'    mblnNoTreeRefresh = False
End Sub

'==============================================================================
'btnModuleSecurity_Click
'==============================================================================
Private Sub btnModuleSecurity_Click()
    ' ## Flag the tree view to not be recreated
    mblnNoTreeRefresh = True
    
    ' ## Initialize important settings first
    frmModuleSecurity.mstrDatabaseConnection = Me.ConnectionString
    frmModuleSecurity.mstrCurrentWell = Me.mstrCurrentWell
    frmModuleSecurity.mstrCurrentWellID = Me.mstrCurrentWellID
    frmModuleSecurity.SetCurrentUser dbgWellSecurity.Columns.item(1).Text
    frmModuleSecurity.SetLoggedInUserID ms_UserID
    
    ' ## Actually display the form to the user
    frmModuleSecurity.Show vbModal, Me
End Sub







'==============================================================================
'Form_Load
'==============================================================================
Private Sub Form_Load()
    If modMain.DEBUG_ON Then Debug.Print "Form Load started"
    
    'ShowStatus ("Ready")
    Screen.MousePointer = vbDefault

    ' ## Set the width of the second column to fill out the allotted box.
    ' ## Continue on error as this is merely visually pleasing not essential.
    On Error Resume Next
    Me.dbgWellSecurity.Columns.item(1).Width = Me.dbgWellSecurity.Width - Me.dbgWellSecurity.Columns.item(0).Width - 500
    
    ' ## Initialize the tree view to be created
    mblnNoTreeRefresh = False
End Sub


'==============================================================================
'Form_Activate
'==============================================================================
Private Sub Form_Activate()

    If DEBUG_ON Then Debug.Print "Form Activate started"

    ' ## Only setup the tree view once
    If Not mblnNoTreeRefresh Then
        SetupTreeView
        mblnNoTreeRefresh = True
    End If

End Sub


'==============================================================================
'Initialise
' ## This is called right after Form_Load event
'==============================================================================
Public Sub Initialise()
On Error GoTo err_handler
    
    If DEBUG_ON Then Debug.Print "Initialise started"
    
    Set cnRweb = New ADODB.Connection
    cnRweb.ConnectionString = ConnectionString
    cnRweb.Open
    
    DataChanged = False
    
    db_Load_WellUsers
    db_Load_Projects
    db_Load_WellSecurity

exit_sub:
  
  RWEB_Close
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.name & ".Initialise"
  Resume exit_sub

End Sub




'==============================================================================
' ## btnCancel_Click
' ## Modified by: Rob Francis
' ## Modification Date: 19 June 2006
' ## Modifications: No longer prompts user unless a change has occurred.
'==============================================================================
Private Sub btnCancel_Click()
Dim sMsg As String
Dim iReturn As Integer
    
On Error Resume Next
    If DataChanged = True Then
        sMsg = "Current changes made will be lost" & vbCrLf & "Proceed?"
        iReturn = MsgBox(sMsg, vbExclamation + vbYesNo, "Confirm Cancel?")
        If (iReturn = vbYes) Then
          Unload Me
        End If
    Else
        Unload Me
    End If
End Sub


'==============================================================================
'btnOK_Click
'==============================================================================
Private Sub btnOK_Click()
On Error GoTo err_handler

   If DataChanged = True Then
      saveWellSecurity ms_UserID
      'reload well select form.
      gblnRefreshWellSecurity = True
      DataChanged = False
   End If
   
   Unload Me

exit_sub:
   
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.name & ".btnOK_Click"
  Resume exit_sub
End Sub


'==============================================================================
'dbgWellSecurity_RowColChange
'==============================================================================
Private Sub dbgWellSecurity_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
Dim rpos As Long
Dim ls_UserID As String
  
    On Error GoTo err_handler
    
    If DEBUG_ON Then Debug.Print "dbgWellSecurity_RowColChange started"
    ls_UserID = mrs_Users.Fields("Sec_User").Value
    ms_UserID = ls_UserID
    If DataChanged = True Then
      saveWellSecurity ms_UserID
      'reload well select form.
      gblnRefreshWellSecurity = True
      DataChanged = False
    End If
    
    rpos = IndexFromBookmark(dbgWellSecurity.GetBookmark(0), 0)
    
    If rpos >= abs_start Then _
      mrs_Users.AbsolutePosition = rpos
      
    ls_UserID = mrs_Users.Fields("Sec_User").Value
    ms_UserID = ls_UserID
    SetWellSecurity ls_UserID
    
exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.name & ".dbgWellSecurity_RowColChange"
  Resume exit_sub
End Sub


'==============================================================================
'dbgWellSecurity_UnboundReadDataEx
'==============================================================================
Private Sub dbgWellSecurity_UnboundReadDataEx(ByVal RowBuf As TrueDBGrid60.RowBuffer, StartLocation As Variant, ByVal OffSet As Long, ApproximatePosition As Long)
    Dim ColIndex As Integer, j As Integer
    Dim RowsFetched As Integer, i As Long
    Dim NewPosition As Long, Bookmark As Variant

    On Error GoTo err_handler

    RowsFetched = 0
    
    For i = 0 To RowBuf.RowCount - 1
        ' Get the bookmark of the next available row
        Bookmark = GetRelativeBookmark(StartLocation, _
                   OffSet + i)
    
        ' If the next row is BOF or EOF, then stop fetching
        ' and return any rows fetched up to this point.
        If IsNull(Bookmark) Then Exit For
    
        ' Place the record data into the row buffer

        For j = 0 To RowBuf.ColumnCount - 1
            ColIndex = RowBuf.ColumnIndex(i, j)
            RowBuf.Value(i, j) = GetUserData(Bookmark, _
                                 ColIndex)
        Next j
    
        ' Set the bookmark for the row
        RowBuf.Bookmark(i) = Bookmark
    
        ' Increment the count of fetched rows
        RowsFetched = RowsFetched + 1
    Next i
    
' Tell the grid how many rows were fetched
    RowBuf.RowCount = RowsFetched

    
' Set the approximate scroll bar position. Only
' nonnegative values of IndexFromBookmark() are valid.
    NewPosition = IndexFromBookmark(StartLocation, OffSet)
    If NewPosition >= 0 Then _
              ApproximatePosition = NewPosition
    
    dbgWellSecurity.ApproxCount = MaxRow

exit_sub:
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.name & ".dbgWellSecurity_UnboundReadDataEx"
  Resume exit_sub

End Sub




'==============================================================================
'tvwWellSecurity_Collapse
'==============================================================================
Private Sub tvwWellSecurity_Collapse(ByVal Node As MSComctlLib.Node)
   Node.Selected = True
   
   ChangeSelectedNode Node
End Sub


'==============================================================================
'ChangeSelectedNode
'==============================================================================
Private Sub ChangeSelectedNode(newnode As Node)
   newnode.Selected = True
   If newnode.Tag = "root" Or newnode.Tag = "P" Then
      If newnode.Image = "PClosed" Then
         newnode.Image = "POpen"
      Else
         newnode.Image = "PClosed"
      End If
   End If
   
End Sub


'==============================================================================
'tvwWellSecurity_Expand
'==============================================================================
Private Sub tvwWellSecurity_Expand(ByVal Node As MSComctlLib.Node)
   Node.Selected = True
   ChangeSelectedNode Node
End Sub


'==============================================================================
'tvwWellSecurity_NodeCheck
'==============================================================================
Private Sub tvwWellSecurity_NodeCheck(ByVal Node As MSComctlLib.Node)
Dim lbln_SetCheckedbox As Boolean
Dim li_NodeCount As Integer
Dim li_NodeIndex As Integer
Dim li_CheckedCount As Integer
Dim li_Count As Integer
Dim lnod_X As Node

   DataChanged = True
   Node.Selected = True
   Set lnod_X = Node
   
   If lnod_X.Tag = "root" Then
      li_NodeCount = tvwWellSecurity.Nodes.Count
      For li_Count = 1 To li_NodeCount
         tvwWellSecurity.Nodes.item(li_Count).Checked = lnod_X.Checked
      Next
      
      ' ## Indicate how many child nodes there are now
      If lnod_X.Checked = False Then
         mi_ProjectNodeCount = 0
      Else
         mi_ProjectNodeCount = tvwWellSecurity.Nodes(1).Children
      End If
      
   ElseIf lnod_X.Tag = "P" Then
      li_NodeIndex = tvwWellSecurity.SelectedItem.Index
      li_NodeCount = tvwWellSecurity.SelectedItem.Children
      
      For li_Count = (li_NodeIndex + 1) To (li_NodeIndex + li_NodeCount)
         tvwWellSecurity.Nodes.item(li_Count).Checked = lnod_X.Checked
      Next
      'Project Node
      If lnod_X.Checked = False Then
         mi_ProjectNodeCount = mi_ProjectNodeCount - 1
      Else
         mi_ProjectNodeCount = mi_ProjectNodeCount + 1
      End If
   Else
      'if all child/well node is checked set Project node to checked
      li_NodeIndex = tvwWellSecurity.SelectedItem.Parent.Index
      li_NodeCount = tvwWellSecurity.SelectedItem.Parent.Children
      li_CheckedCount = 0
      For li_Count = (li_NodeIndex + 1) To (li_NodeIndex + li_NodeCount)
         If tvwWellSecurity.Nodes.item(li_Count).Checked = True Then
            li_CheckedCount = li_CheckedCount + 1
         End If
         If (li_CheckedCount = li_NodeCount) Then
            tvwWellSecurity.Nodes.item(li_NodeIndex).Checked = True
            mi_ProjectNodeCount = mi_ProjectNodeCount + 1
         Else
           'Project Node
            If tvwWellSecurity.Nodes.item(li_NodeIndex).Checked = True Then
               mi_ProjectNodeCount = mi_ProjectNodeCount - 1
            End If
            tvwWellSecurity.Nodes.item(li_NodeIndex).Checked = False
         End If
      Next
      
   End If
   
   'Debug.Print "Project Node Count:" & mi_ProjectNodeCount
   If mi_ProjectNodeCount = tvwWellSecurity.Nodes(1).Children Then
      tvwWellSecurity.Nodes(1).Checked = True
   Else
      tvwWellSecurity.Nodes(1).Checked = False
   End If
   
End Sub


'==============================================================================
'Description: Load Projects from the database
'
'Date             Programmer     Comments
'1/08/2003        Wei Nang       Initial Creation
'==============================================================================
Private Sub db_Load_Projects()
Dim sSQL As String
Dim rs_Recordset As ADODB.Recordset

On Error GoTo err_handler
    
   'Clear Recordset if it is already set
   Set rs_Recordset = Nothing
  
'   sSQL = "Select b.Project_ID, b.Project_Name, " _
'         & "a.seq as Well_ID, a.well as Well_Name " _
'         & "From Well_Table a right join Well_Projects b " _
'         & "on a.Project_ID = b.Project_ID " _
'         & "order by b.Project_Name, a.Well"
  
    sSQL = "SELECT     dbo.Well_Projects.Project_ID, dbo.Well_Projects.Project_Name, " _
            & "dbo.Well_Table.Well AS Well_Name, dbo.Well_Table.Seq AS Well_Id " _
            & "FROM dbo.Well_Projects INNER JOIN " _
            & "dbo.Well_Table ON dbo.Well_Projects.Project_ID = dbo.Well_Table.Project_ID " _
            & "ORDER BY dbo.Well_Projects.Project_Name, dbo.Well_Table.Well"
  
  
   RWEB_Open
   Set rs_Recordset = Nothing
   Set rs_Recordset = New ADODB.Recordset
   rs_Recordset.CursorLocation = adUseClient
   rs_Recordset.Open sSQL, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
   'rs_Recordset.Open sSQL, cnRweb, adOpenStatic, adLockOptimistic, adCmdText
   Set rs_Recordset.ActiveConnection = Nothing
   RWEB_Close

    If DEBUG_ON Then Debug.Print "db_Load_Projects: " & rs_Recordset.RecordCount & " records"
   Set mrs_Projects = rs_Recordset.Clone
   Set rs_Recordset = Nothing
   
exit_sub:
    RWEB_Close
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.name & ".db_Load_Projects"
    Resume exit_sub

End Sub


'==============================================================================
'Description: Sets up the tree view with well security.
'
'Date             Programmer     Comments
'1/08/2003        Wei Nang       Initial Creation
'==============================================================================
Private Sub SetupTreeView()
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
         
   Set rs_Recordset = mrs_Projects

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
    RWEB_Close
    If DEBUG_ON Then Debug.Print "Exiting SetupTreeView"
    Set lnod_X = Nothing
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.name & ".SetupTreeView"
    Resume Next 'exit_sub

End Sub


'==============================================================================
'Description: Load Well user information
'
'Date             Programmer     Comments
'01/08/2003       Wei Nang       Initial Creation
'==============================================================================
Private Sub db_Load_WellUsers()
Dim sSQL As String
Dim rs_Recordset As ADODB.Recordset

On Error GoTo err_handler

    If DEBUG_ON Then Debug.Print "db_Load_WellUsers started"
    
   'Clear Recordset if it is already set
   Set rs_Recordset = Nothing
   
   'new SQL query created by Rob Francis 14/02/2006
   sSQL = "SELECT dbo.tblSecurity_User.Sec_User, dbo.tblSecurity_User.Sec_Type, " _
            & "dbo.tblSecurity_User.sec_UserName, dbo.tblSecurity_User.sec_Level, " _
            & "dbo.LU_sec_UserType.Sec_Label " _
            & "FROM dbo.tblSecurity_User " _
            & "INNER JOIN dbo.LU_sec_UserType " _
            & "ON dbo.tblSecurity_User.Sec_Type = dbo.LU_sec_UserType.sec_Type " _
            & "ORDER BY dbo.tblSecurity_User.sec_level, dbo.tblSecurity_User.Sec_UserName"
  
  'Previous SQL queries by Wei Nang now obsolete
'   sSQL = "select a.Sec_User, a.Sec_Type, a.Sec_UserName, a.Sec_level, c.Sec_label " _
'         & "from tblSecurity_User a inner join LU_SEC_UserType c " _
'         & "on a.Sec_type = c.sec_type " _
'         & "order by a.sec_level, a.Sec_UserName"
         
   'sSQL = "select a.Sec_User, a.Sec_Type, c.Sec_label, a.Sec_UserName, " _
        & "a.Sec_Level, b.Well_ID " _
        & "from tblSecurity_User a Left join Well_User_Sec b " _
        & "on a.Sec_User = b.Sec_User " _
        & "inner join LU_SEC_UserType c " _
        & "on a.Sec_type = c.sec_type " _
        & "order by a.sec_level, a.Sec_UserName"

   modMain.RWEB_Open
   Set rs_Recordset = Nothing
   Set rs_Recordset = New ADODB.Recordset
   rs_Recordset.CursorLocation = adUseClient
   rs_Recordset.Open sSQL, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
   'rs_Recordset.Open sSQL, cnRweb, adOpenStatic, adLockOptimistic, adCmdText
   Set rs_Recordset.ActiveConnection = Nothing
   modMain.RWEB_Close

   ' setup grid using global variables
   modMain.MaxRow = rs_Recordset.RecordCount
   modMain.MaxCol = 2
   
   If DEBUG_ON Then Debug.Print "WellUsers: " & modMain.MaxRow & " records"
   
   Set mrs_Users = rs_Recordset.Clone
   
   dbgWellSecurity.ReBind
   If MaxRow > 0 Then _
     dbgWellSecurity.Bookmark = MakeBookmark(rs_Recordset.AbsolutePosition)
   
   
   
   
exit_sub:
    Set rs_Recordset = Nothing
    modMain.RWEB_Close
    If DEBUG_ON Then Debug.Print "db_Load_WellUsers exiting"
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.name & ".db_Load_WellUsers"
    Resume exit_sub

End Sub


'==============================================================================
'Description: Load Well Security information
'
'Date             Programmer     Comments
'04/08/2003       Wei Nang       Initial Creation
'==============================================================================
Private Sub db_Load_WellSecurity()
Dim sSQL As String
Dim rs_Recordset As ADODB.Recordset

Dim lv_Bmk As Variant

On Error GoTo err_handler
    
   'Clear Recordset if it is already set
   Set rs_Recordset = Nothing
  
   sSQL = "select Well_User_ID, Well_ID, Sec_User " _
         & "from Well_User_Sec "

   'sSQL = "select a.Sec_User, a.Sec_Type, a.Sec_UserName, " _
        & "a.Sec_Level, b.Well_ID " _
        & "from tblSecurity_User a Left join Well_User_Sec b " _
        & "on a.Sec_User = b.Sec_User " _
        & "order by a.sec_level, a.Sec_UserName"

   RWEB_Open
   Set rs_Recordset = Nothing
   Set rs_Recordset = New ADODB.Recordset
   rs_Recordset.CursorLocation = adUseClient
   rs_Recordset.Open sSQL, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
   'rs_Recordset.Open sSQL, cnRweb, adOpenStatic, adLockOptimistic, adCmdText
   Set rs_Recordset.ActiveConnection = Nothing
   RWEB_Close

   
   Set mrs_WellSecurity = rs_Recordset.Clone
   
   
exit_sub:
    Set rs_Recordset = Nothing
    RWEB_Close
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.name & ".db_Load_WellSecurity"
    Resume exit_sub

End Sub



'==============================================================================
'GetUserData
'==============================================================================
Private Function GetUserData(Bookmark As Variant, Col As Integer) As Variant
    Dim Index As Long, savebm As Variant
    Dim x As Variant

  

    On Error GoTo err_handler
        
'   Figure out which recordset row the bookmark refers to
    Index = IndexFromBookmark(Bookmark, 0)

    
    If Index < abs_start Or Index >= MaxRow + abs_start Or _
        Col < 0 Or Col >= MaxCol Then
        ' Cell position is invalid, so just return null to
        ' indicate failure
        GetUserData = Null
    Else
        
        On Error Resume Next
        savebm = mrs_Users.Bookmark
        On Error GoTo err_handler
        
        mrs_Users.AbsolutePosition = Index
        
        Select Case Col
            Case 0
              GetUserData = mrs_Users![sec_label]
            Case 1
              GetUserData = mrs_Users![Sec_UserName]
'            Case 2
'              GetUserData = mrs_Users!Run_Number
'            Case 3
'              GetUserData = mrs_Users!Tool_String
'            Case 4
'              Set fld = mrs_Users.Fields("Log_From_Depth")
'              X = cu.getX(stbl, fld.Name, fld.Value)
'              GetUserData = IIf(IsNull(X), Null, Format(X, "0.0"))
'            Case 5
'              Set fld = mrs_Users.Fields("Log_To_Depth")
'              X = cu.getX(stbl, fld.Name, fld.Value)
'              GetUserData = IIf(IsNull(X), Null, Format(X, "0.0"))
            Case Else
              'this should not have happened!
        End Select
    End If
    
    On Error Resume Next
    mrs_Users.Bookmark = savebm
    
exit_function:
  Exit Function
  
err_handler:
  LogError Err.Number, Err.Description, Me.name & ".GetUserData"
  Resume exit_function
  
End Function



'==============================================================================
'SetWellSecurity
'Description: Set the well security for each user
'Creation Date: 4/08/2003
'Created By: Wei Nang
'Modified: 14/02/2006
'Modified By: Rob Francis
'Modification Desc: Added ByVal for clarity. Improved comments for clarity.
'==============================================================================
Private Sub SetWellSecurity(ByVal ps_UserID As String)
Dim li_NodeCount As Integer
Dim li_NodeIndex As Integer
Dim li_Count As Integer
Dim lnod_X As MSComctlLib.Node
Dim ls_Nodekey As String

On Error GoTo err_handler

    If DEBUG_ON Then Debug.Print "SetWellSecurity started"

    'mrs_WellSecurity is an ADODB.Recordset global variable
    mrs_WellSecurity.Filter = adFilterNone
    mrs_WellSecurity.Filter = "Sec_User = '" & ps_UserID & "'"
    
    If DEBUG_ON Then Debug.Print "WS Filter: " & mrs_WellSecurity.Filter
    'If DEBUG_ON Then Debug.Print "Num rows: " & mrs_WellSecurity.GetRows
    
    'check nodes in tree view
    If (mrs_WellSecurity.EOF And mrs_WellSecurity.BOF) Then
        'user is not assigned to any well.
        tvwWellSecurity.Nodes(1).Selected = True
        tvwWellSecurity.Nodes(1).Checked = False
        If DEBUG_ON Then Debug.Print "Node Selected: " & tvwWellSecurity.Nodes.item(1).Text
        Set lnod_X = tvwWellSecurity.SelectedItem
        tvwWellSecurity_NodeCheck lnod_X
    Else
      'Set Well user not assigned to.
      li_NodeCount = tvwWellSecurity.Nodes.Count
      For li_Count = 1 To li_NodeCount
         Set lnod_X = tvwWellSecurity.Nodes(li_Count)
         If lnod_X.Tag = "W" Then
            lnod_X.Checked = False
            tvwWellSecurity_NodeCheck lnod_X
         ElseIf lnod_X.Tag = "P" Then
            'If tvwWellSecurity.SelectedItem.Children = 0 Then
            If lnod_X.Children = 0 Then
               lnod_X.Checked = False
               tvwWellSecurity_NodeCheck lnod_X
            End If
         End If
      Next
      
      'check well which user is assigned to.
      mrs_WellSecurity.MoveFirst
      While Not mrs_WellSecurity.EOF
         'Debug.Print "Well: " & mrs_WellSecurity!Well_ID
         ls_Nodekey = mrs_WellSecurity!Well_ID
         
         If SafeTreeViewNodeKey(ls_Nodekey) Then
            Set lnod_X = tvwWellSecurity.Nodes(ls_Nodekey)
            lnod_X.Checked = True
            tvwWellSecurity_NodeCheck lnod_X
         End If
         mrs_WellSecurity.MoveNext
      Wend
    End If
    
    DataChanged = False
exit_sub:
    'exit the subroutine
    mrs_WellSecurity.Filter = adFilterNone
    If DEBUG_ON Then Debug.Print "SetWellSecurity exiting"
    Exit Sub
  
err_handler:
    'An error has occurred so log the error and exit the subroutine
    modMain.LogError Err.Number, Err.Description, Me.name & ".SetWellSecurity"
    If DEBUG_ON Then Debug.Print "Error " & Err.Number & " " & Err.Description & " ... " & Me.name & ".SetWellSecurity"
    Resume exit_sub
End Sub



Private Function SafeTreeViewNodeKey(ByVal strKey As String) As Boolean
On Error GoTo err_handler
    If Not tvwWellSecurity.Nodes(strKey) Is Nothing Then strKey = strKey
    SafeTreeViewNodeKey = True
    Exit Function
err_handler:
    SafeTreeViewNodeKey = False
End Function



'==============================================================================
'Description: save the well security for each user
'
'Date             Programmer     Comments
'4/08/2003        Wei Nang       Initial Creation
'==============================================================================
Private Sub saveWellSecurity(ps_UserID As String)
Dim li_NodeCount As Integer
Dim li_NodeIndex As Integer
Dim li_Count As Integer
Dim ls_Nodekey As String
Dim lnod_X As Node
Dim ls_GUID As String
Dim sSQL As String

On Error GoTo err_handler
   
   'loop tree to update changes
   If Not (mrs_WellSecurity.EOF And mrs_WellSecurity.BOF) Then
      RWEB_Open
      cnRweb.BeginTrans
      mrs_WellSecurity.MoveFirst
      li_NodeCount = tvwWellSecurity.Nodes.Count
      For li_Count = 1 To li_NodeCount
      
         Set lnod_X = tvwWellSecurity.Nodes(li_Count)
         
         If lnod_X.Tag = "W" Then
            ls_Nodekey = lnod_X.Key
            mrs_WellSecurity.Filter = adFilterNone
            mrs_WellSecurity.Filter = "Sec_User = " & SqlChar(ps_UserID) & " AND " & "Well_ID = " & SqlChar(ls_Nodekey)
            If lnod_X.Checked = True Then
               'if already in the recordset do nothing
               If (mrs_WellSecurity.EOF And mrs_WellSecurity.BOF) Then
                  'Add to recordset
                  'Debug.Print "Add: Sec_User = " & SqlChar(ps_UserID) & " AND " & "Well_ID = " & SqlChar(ls_Nodekey)
                     'Get new key for project
                  ls_GUID = CreateGUID
                  sSQL = "Insert into Well_User_Sec " _
                        & "(Well_User_ID, Well_ID, Sec_User) " _
                        & "Values (" _
                        & SqlChar(ls_GUID) & ", " _
                        & SqlChar(ls_Nodekey) & ", " _
                        & SqlChar(ps_UserID) & ")"
                  'RWEB_Open
                  cnRweb.Execute sSQL
                  'RWEB_Close
               'Else
                  'already set in recordset
                  'Debug.Print "Exist: Sec_User = " & SqlChar(ps_UserID) & " AND " & "Well_ID = " & SqlChar(ls_Nodekey)
               End If
            Else
               'unassigned user from well
               If Not (mrs_WellSecurity.EOF And mrs_WellSecurity.BOF) Then
                  sSQL = "Delete from Well_User_Sec Where Well_User_ID = " & SqlChar(mrs_WellSecurity!Well_User_ID)
                  'RWEB_Open
                  cnRweb.Execute sSQL
                  'RWEB_Close
               End If
            End If
            mrs_WellSecurity.Filter = adFilterNone
            tvwWellSecurity.Nodes.item(li_Count).Checked = lnod_X.Checked
         End If
      Next
      cnRweb.CommitTrans
      RWEB_Close
      db_Load_WellSecurity
   End If


exit_sub:
  mrs_WellSecurity.Filter = adFilterNone
  RWEB_Close
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.name & ".saveWellSecurity"
  cnRweb.RollbackTrans
  Resume exit_sub

End Sub





