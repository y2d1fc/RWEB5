VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form frmSelectWell 
   Caption         =   "Select Well"
   ClientHeight    =   5670
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   ScaleHeight     =   5670
   ScaleWidth      =   4680
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton btnOK 
      Caption         =   "OK"
      Height          =   405
      Left            =   668
      TabIndex        =   2
      Top             =   5115
      Width           =   1605
   End
   Begin VB.CommandButton btnCancel 
      Caption         =   "Cancel"
      Height          =   405
      Left            =   2408
      TabIndex        =   1
      Top             =   5115
      Width           =   1605
   End
   Begin MSComctlLib.TreeView tvwWells 
      Height          =   4815
      Left            =   263
      TabIndex        =   0
      Top             =   105
      Width           =   4155
      _ExtentX        =   7329
      _ExtentY        =   8493
      _Version        =   393217
      HideSelection   =   0   'False
      Indentation     =   353
      LabelEdit       =   1
      Style           =   7
      Appearance      =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   4095
      Top             =   5055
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
            Picture         =   "frmSelectWell.frx":0000
            Key             =   "PClosed"
            Object.Tag             =   "PClosed"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSelectWell.frx":0112
            Key             =   "selected_open"
            Object.Tag             =   "selected_open"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSelectWell.frx":0464
            Key             =   "POpen"
            Object.Tag             =   "POpen"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSelectWell.frx":0576
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSelectWell.frx":0688
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSelectWell.frx":079A
            Key             =   "selected_closed"
            Object.Tag             =   "selected_closed"
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSelectWell.frx":0AEC
            Key             =   "open"
            Object.Tag             =   "open"
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmSelectWell.frx":0BFE
            Key             =   "closed"
            Object.Tag             =   "closed"
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "frmSelectWell"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

' ##MODULE_SUMMARY This form displays a list of wells in a tree view that the user can select from.
' ##MODULE_EXAMPLEINTRO Load frmSelectWell
' ##MODULE_EXAMPLEINTRO frmSelectWell.mstrDatabaseConnection = Me.mstrDatabaseConnection
' ##MODULE_EXAMPLEINTRO frmSelectWell.Show vbModal, Me
' ##MODULE_REMARKS TODO: There are many functions in this form that are the same or similar to those
' ##MODULE_REMARKS in frmWellSecurity. At some point in the future, it would be good to combine all
' ##MODULE_REMARKS of the similar code into a class or module in one place.

Option Explicit


' ## Public variables
Public mstrDatabaseConnection As String
Public ErrorNumber As Long
Public ErrorMsg As String
Public gblnRefreshWellSecurity As Boolean

' ## Private variables
Private mblnNoTreeRefresh As Boolean
Private mrs_Projects As ADODB.Recordset
Private mi_ProjectNodeCount As Integer
Private ms_UserID As String


' ##SUMMARY Cancel button pressed
' ##RETURNS Nothing
' ##REMARKS The form that called this Select Well form needs some indication of whether a well
' ##REMARKS selection was made or not. A global Boolean variable stored in modMain is used for
' ##REMARKS this purpose.
Private Sub btnCancel_Click()
    ' ## Set flag to indicate that selection was cancelled
    modMain.blnSelectedWellSuccess = False
    
    ' ## Close the form
    Unload Me
End Sub


' ##SUMMARY OK button pressed
' ##RETURNS Nothing
' ##REMARKS Firstly check for a valid well selection before continuing.
' ##REMARKS The form that called this Select Well form needs some indication of whether a well
' ##REMARKS selection was made or not. A global Boolean variable stored in modMain is used for
' ##REMARKS this purpose. Also the actual well name and ID need to be indicated too.
Private Sub btnOK_Click()
    ' ## First check that a selection has been made
    If tvwWells.SelectedItem Is Nothing Then
        MsgBox "Please select a well first.", vbInformation, "No Well Selected"
        Exit Sub
    End If
    
    ' ## Next check that the selection is a valid well
    If (tvwWells.SelectedItem.Image = "POpen") Or (tvwWells.SelectedItem.Image = "PClosed") Then
        MsgBox "Please select a well rather than a project.", vbInformation, "No Well Selected"
        Exit Sub
    End If
    
    ' ## Save the selection information
    modMain.strSelectedWell = tvwWells.SelectedItem
    modMain.strSelectedWellID = tvwWells.SelectedItem.Key
    modMain.blnSelectedWellSuccess = True
    
    ' ## Close the form
    Unload Me
End Sub


' ##SUMMARY Prepares the form whenever it is activated.
' ##RETURNS Nothing
' ##REMARKS None.
Private Sub Form_Activate()
    ' ## Load in the information from the database
    Initialise
    
    ' ## Prepare the tree view on the form
    SetupTreeView
End Sub


' ##SUMMARY Sets the icon when the form loads.
' ##RETURNS Nothing
' ##REMARKS None.
Private Sub Form_Load()
    ' ## Set the icon (doesn't use bitmap data until runtime making dll size smaller)
    Me.Icon = frmModuleSecurity.Icon
End Sub


' ##SUMMARY Prepares the treeview by populating all the projects and wells.
' ##RETURNS Nothing
' ##REMARKS This subroutine relies on the projects and wells already to be loaded.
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

   ' ## Setup tree
   Set tvwWells.ImageList = ImageList1
   tvwWells.Nodes.Clear
   
   ' ## Add a Root Node
   Set lnod_X = tvwWells.Nodes.Add(, , "root", "Projects", "POpen")
   lnod_X.Tag = "root"
   lnod_X.Expanded = True
   
   If DEBUG_ON Then Debug.Print "node:" & lnod_X.Text & "    nodeTag:" & lnod_X.Tag & "    nodekey: " & lnod_X.Key
         
   Set rs_Recordset = mrs_Projects

   If Not (rs_Recordset.EOF And rs_Recordset.BOF) Then
      ' ## Add nodes to tree
      rs_Recordset.MoveFirst
      ls_ProjectNodeKey = rs_Recordset.Fields("Project_ID").Value
      ls_ProjectName = rs_Recordset.Fields("Project_Name").Value
      ls_PrevProjectName = ""
      
      While Not rs_Recordset.EOF
         If StrComp(UCase(ls_PrevProjectName), UCase(ls_ProjectName)) <> 0 Then
            ' ## ====================
            ' ## Add Projects to root
            ' ## ====================
            If Not IsNull(rs_Recordset.Fields("Well_ID").Value) Then
              Set lnod_X = tvwWells.Nodes.Add("root", tvwChild, ls_ProjectNodeKey, ls_ProjectName, "POpen")
              'ls_WellNodeKey = "Z" & rs_Recordset.Fields("Well_ID").Value
              ls_WellNodeKey = rs_Recordset.Fields("Well_ID").Value
              ls_WellName = rs_Recordset.Fields("Well_Name").Value
              lnod_X.Tag = "P"
              lnod_X.Expanded = True
              If DEBUG_ON Then Debug.Print "Add Project node:" & lnod_X.Text & " nodeTag:" & lnod_X.Tag & " nodekey: " & lnod_X.Key
              
              ' ## ====================
              ' ## Add first Wells to Project
              ' ## ====================
              Set lnod_X = tvwWells.Nodes.Add(ls_ProjectNodeKey, tvwChild, ls_WellNodeKey, ls_WellName, "closed")
              lnod_X.Tag = "W"
              If DEBUG_ON Then Debug.Print "node:" & lnod_X.Text & " nodeTag:" & lnod_X.Tag & " nodekey: " & lnod_X.Key
            Else
              Set lnod_X = tvwWells.Nodes.Add("root", tvwChild, ls_ProjectNodeKey, ls_ProjectName, "PClosed")
              lnod_X.Tag = "P"
              If DEBUG_ON Then Debug.Print "node:" & lnod_X.Text & " nodeTag:" & lnod_X.Tag & " nodekey: " & lnod_X.Key
            End If
            
         Else
            ' ## ====================
            ' ## Add subsequent Wells to Project
            ' ## ====================
            Set lnod_X = tvwWells.Nodes.Add(ls_ProjectNodeKey, tvwChild, ls_WellNodeKey, ls_WellName, "closed")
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
    LogError Err.Number, Err.Description, Me.Name & ".SetupTreeView"
    If modMain.blnExitErrorLoop Then
        modMain.blnExitErrorLoop = False
        modMain.RWEB_Close
        Unload Me
    Else
        Resume Next
    End If

End Sub


' ##SUMMARY Load Projects from the database.
' ##RETURNS Nothing
' ##REMARKS When the form is activated this subroutine is called.
Public Sub Initialise()
On Error GoTo err_handler

    If DEBUG_ON Then Debug.Print "Initialise started"
    
    ' ## Set the database connection
    Set cnRweb = New ADODB.Connection
    cnRweb.ConnectionString = mstrDatabaseConnection
    cnRweb.Open
    
    ' ## Load Projects from the database.
    db_Load_Projects

exit_sub:
  
  RWEB_Close
  Exit Sub
  
err_handler:
  LogError Err.Number, Err.Description, Me.Name & ".Initialise"
  Resume exit_sub

End Sub


' ##SUMMARY Load Projects from the database.
' ##RETURNS Nothing
' ##REMARKS None
Private Sub db_Load_Projects()
Dim sSQL As String
Dim rs_Recordset As ADODB.Recordset

On Error GoTo err_handler

    ' ## Prepare the SQL query
    sSQL = "SELECT     dbo.Well_Projects.Project_ID, dbo.Well_Projects.Project_Name, " _
            & "dbo.Well_Table.Well AS Well_Name, dbo.Well_Table.Seq AS Well_Id " _
            & "FROM dbo.Well_Projects INNER JOIN " _
            & "dbo.Well_Table ON dbo.Well_Projects.Project_ID = dbo.Well_Table.Project_ID " _
            & "ORDER BY dbo.Well_Projects.Project_Name, dbo.Well_Table.Well"
    
    ' ## Store the results of the SQL query in a recordset
    RWEB_Open
    Set rs_Recordset = New ADODB.Recordset
    rs_Recordset.CursorLocation = adUseClient
    rs_Recordset.Open sSQL, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
    Set rs_Recordset.ActiveConnection = Nothing
    RWEB_Close

    If DEBUG_ON Then Debug.Print "db_Load_Projects: " & rs_Recordset.RecordCount & " records"
    
    ' ## Store the projects and wells in a form scope global variable
    Set mrs_Projects = rs_Recordset.Clone
    
    ' ## Clean up resources
    Set rs_Recordset = Nothing
   
exit_sub:
    RWEB_Close
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".db_Load_Projects"
    Resume exit_sub

End Sub



