VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "mscomctl.OCX"
Begin VB.Form frmPlatformSlots 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Platform Slots"
   ClientHeight    =   7920
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   4680
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   HelpContextID   =   14
   Icon            =   "frmPlatformSlots.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7920
   ScaleWidth      =   4680
   StartUpPosition =   1  'CenterOwner
   Begin VB.CheckBox chkNoPlatformSlot 
      Alignment       =   1  'Right Justify
      Caption         =   "Not Using Platform / Slot"
      Height          =   255
      Left            =   240
      TabIndex        =   2
      Top             =   120
      Width           =   2175
   End
   Begin VB.CommandButton btnCancel 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   2430
      TabIndex        =   1
      Top             =   7440
      Width           =   1305
   End
   Begin VB.CommandButton btnOk 
      Caption         =   "Ok"
      Height          =   375
      Left            =   1050
      TabIndex        =   0
      Top             =   7440
      Width           =   1305
   End
   Begin MSComctlLib.TreeView tvwPlatforms 
      Height          =   6915
      Left            =   240
      TabIndex        =   3
      Top             =   420
      Width           =   4155
      _ExtentX        =   7329
      _ExtentY        =   12197
      _Version        =   393217
      HideSelection   =   0   'False
      Indentation     =   353
      LabelEdit       =   1
      Style           =   7
      Appearance      =   1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   210
      Top             =   7320
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   16711935
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   17
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmPlatformSlots.frx":000C
            Key             =   "PClosed"
            Object.Tag             =   "PClosed"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmPlatformSlots.frx":011E
            Key             =   "selected_open"
            Object.Tag             =   "selected_open"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmPlatformSlots.frx":0470
            Key             =   "POpen"
            Object.Tag             =   "POpen"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmPlatformSlots.frx":0582
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmPlatformSlots.frx":0694
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmPlatformSlots.frx":07A6
            Key             =   "primary"
            Object.Tag             =   "selected_closed"
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmPlatformSlots.frx":0AF8
            Key             =   "platform"
            Object.Tag             =   "platform"
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmPlatformSlots.frx":0C0A
            Key             =   "used"
            Object.Tag             =   "xopen"
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmPlatformSlots.frx":0D1C
            Key             =   "closed"
            Object.Tag             =   "closed"
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmPlatformSlots.frx":0E2E
            Key             =   "slot"
            Object.Tag             =   "slot"
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmPlatformSlots.frx":0F40
            Key             =   "slot_in_use"
            Object.Tag             =   "slot_in_use"
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmPlatformSlots.frx":1052
            Key             =   "slot_primary"
            Object.Tag             =   "slot_primary"
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmPlatformSlots.frx":1164
            Key             =   "slot_primary_in_use"
            Object.Tag             =   "slot_primary_in_use"
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmPlatformSlots.frx":1276
            Key             =   "slot_reference_primary"
            Object.Tag             =   "slot_reference_primary"
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmPlatformSlots.frx":1388
            Key             =   "slot_reference_primary_in_use"
            Object.Tag             =   "slot_reference_primary_in_use"
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmPlatformSlots.frx":149A
            Key             =   "slot_reference"
            Object.Tag             =   "slot_reference"
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmPlatformSlots.frx":15AC
            Key             =   "slot_reference_in_use"
            Object.Tag             =   "slot_reference_in_use"
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "frmPlatformSlots"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_HelpID = 14
Option Explicit

Dim mrs_Main As ADODB.Recordset
Dim mnod_Current As MSComctlLib.Node
Dim mnod_Selected As MSComctlLib.Node

Dim ms_loadThisNode As String

Public ProjectID As String

'Modification
' ER-20141002-01  remark by Erwin
' ER-20141002-02  Change Legend slot


Private Sub btnCancel_Click()
   Let SelectedNode = Nothing
   Unload Me
End Sub


Private Sub btnOK_Click()
   
   If chkNoPlatformSlot.Value = CHECKED Then
      ReleaseObject mnod_Selected
      Unload Me
      Exit Sub
   End If
   
   If mnod_Current.Tag <> "S" Then
      MsgBox "Please select a platform slot.", vbOKOnly + vbExclamation, "Select Platform Slot"
   Else
      'send platform and slot (name and ID back to well edit form)
      Let SelectedNode = mnod_Current
      Me.Hide
   End If
End Sub

Private Sub ChangeSelectedNode(newnode As Node)
'==============================================================================
'Description: Load Platforms from the database
'
'Date             Programmer     Comments
'13/08/2003        Wei Nang       Initial Creation
'==============================================================================
   
On Error GoTo err_handler

   newnode.Selected = True
   If newnode.Tag = "root" Or newnode.Tag = "P" Then
      If newnode.Image = "PClosed" Then
         newnode.Image = "POpen"
      Else
         newnode.Image = "PClosed"
      End If
   End If

exit_sub:
   Exit Sub
    
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".ChangeSelectedNode"
   Resume exit_sub
   
End Sub

Private Sub db_Load_Main()
'==============================================================================
'Description: Load Platforms from the database
'
'Date             Programmer     Comments
'13/08/2003        Wei Nang       Initial Creation
'==============================================================================


Dim sSql As String
Dim lrs_Recordset As ADODB.Recordset

Dim strWhere As String  'AS-20140526

On Error GoTo err_handler
    
   'Clear Recordset if it is already set
   Set lrs_Recordset = Nothing
  
   If Trim(ProjectID) = "" Then
      ProjectID = Current.Project.ID   'if ProjectID is empty, we use global variable projectId as filter
   End If
  
   'AS-20140526
   If bUseSlotReference Then
      strWhere = " where Slot_Number >= 0 "
   End If
  
   sSql = "Select a.Platform_ID, a.Platform_Name, a.Platform_Code, " _
         & "a.Platform_Size, a.Block_No, a.Country_ID, a.Water_Depth, " _
         & "a.Total_Slots, a.Primary_Slot_ID, " _
         & "b.slot_ID, b.Slot_Name, b.Slot_Number, b.Offset_X, b.Offset_Y, " _
         & "b.Primary_Slot , b.Slot_Type, " _
         & "b.Northing, b.Easting, " _
         & "b.Lat_Deg, b.Lat_Min, b.Lat_Sec, b.Long_Deg, b.Long_Min, b.Long_Sec, " _
         & "b.Ref_Geoid_ID, b.Ref_Speroid_ID, b.Central_Meridian, b.UTM_Zone " _
         & "from Platforms a left join Platform_Slots b on a.Platform_ID = b.Platform_ID " _
         & "inner join Well_Projects c on a.Project_ID = c.Project_ID " _
         & strWhere _
         & "and a.Project_ID = " & SqlChar(ProjectID) & " " _
         & "order by a.Platform_Name, b.Slot_Number"
  
  'AS-20150819
  'add: inner join Well_Projects c on a.Project_ID = c.Project_ID
  
   RWEB_Open
   Set lrs_Recordset = Nothing
   Set lrs_Recordset = New ADODB.Recordset
   lrs_Recordset.CursorLocation = adUseClient
   lrs_Recordset.open sSql, cnRweb, adOpenStatic, adLockReadOnly, adCmdText
   'lrs_Recordset.Open sSQL, cnRweb, adOpenStatic, adLockOptimistic, adCmdText
   Set lrs_Recordset.ActiveConnection = Nothing
   RWEB_Close

   Set mrs_Main = lrs_Recordset.Clone
   Set lrs_Recordset = Nothing
   
exit_sub:
    RWEB_Close
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".db_Load_Platform"
    Resume exit_sub

End Sub


Private Sub chkNoPlatformSlot_Click()
   If chkNoPlatformSlot.Value = vbChecked Then
      tvwPlatforms.HideSelection = True
   Else
      tvwPlatforms.HideSelection = False
   End If
   'tvwPlatforms.Refresh
End Sub


Private Sub Form_Activate()
Dim li_Return As Integer
Dim ls_Msg As String
Dim ls_UOM As String

   SetupTreeView
   
   'no records in the database, create one?
   If (mrs_Main.EOF And mrs_Main.BOF) Then
      'ls_Msg = "There are no Platforms in the database."
      ls_Msg = "There are no Platforms in the database or no associated platform for current Project."
      MsgBox ls_Msg, vbInformation + vbOKOnly, "Select Plaform Slot?"
   End If
   
   If Len(ms_loadThisNode) <> 0 Then
      WhichNode ms_loadThisNode
   Else
      'WhichNode "FIRST"
      chkNoPlatformSlot.Value = vbChecked
   End If
   
End Sub

Private Sub Form_Initialize()
'   db_Load_Main
End Sub

Private Sub Form_Load()
   db_Load_Main
   ShowStatus ("Ready")
   Screen.MousePointer = vbDefault
End Sub
Private Sub SetupTreeView()
'==============================================================================
'Description: Sets up the tree view with platform and slots
'
'Date             Programmer     Comments
'13/08/2003        Wei Nang       Initial Creation
'==============================================================================

Dim lnod_X As Node
Dim ls_PlatformNodeKey As String
Dim ls_PlatformName As String
Dim ls_PrevPlatformName As String

Dim ls_SlotNodeKey As String
Dim ls_SlotName As String
Dim ls_SlotNumber As String
Dim ls_SlotNodeLabel As String
Dim sImage As String

Dim lrs_Recordset As ADODB.Recordset
  
On Error GoTo err_handler
   
   'Setup tree
   Set tvwPlatforms.ImageList = ImageList1
   tvwPlatforms.Nodes.Clear
   Set mnod_Current = Nothing
   
   'Add a Root Node
   Set lnod_X = tvwPlatforms.Nodes.add(, , "root", "Platforms", "platform") '"POpen")
   lnod_X.Tag = "root"
   lnod_X.Expanded = True
   
   'Debug.Print "node:" & lnod_X.Text & "nodeTag:" & lnod_X.Tag & "nodekey: " & lnod_X.Key
         
   Set lrs_Recordset = mrs_Main

   If Not (lrs_Recordset.EOF And lrs_Recordset.BOF) Then
      'Add nodes to tree
      lrs_Recordset.MoveFirst
      ls_PlatformNodeKey = lrs_Recordset.fields("Platform_ID").Value
      ls_PlatformName = lrs_Recordset.fields("Platform_Name").Value
      ls_PrevPlatformName = ""
      
      While Not lrs_Recordset.EOF
         If StrComp(UCase(ls_PrevPlatformName), UCase(ls_PlatformName)) <> 0 Then
            '====================
            'Add Platforms to root
            '====================
            If Not IsNull(lrs_Recordset.fields("Slot_ID").Value) Then
              Set lnod_X = tvwPlatforms.Nodes.add("root", tvwChild, ls_PlatformNodeKey, ls_PlatformName, "platform")  '"POpen")
              ls_SlotNodeKey = lrs_Recordset.fields("Slot_ID").Value
              ls_SlotName = lrs_Recordset.fields("Slot_Name").Value
              ls_SlotNumber = lrs_Recordset.fields("Slot_Number").Value
              ls_SlotNodeLabel = "Slot-" & ls_SlotNumber & " - " & ls_SlotName
              lnod_X.Tag = "P"
              lnod_X.Expanded = True
              'Debug.Print "node:" & lnod_X.Text & "nodeTag:" & lnod_X.Tag & "nodekey: " & lnod_X.Key
              
              'ER-20141002-01 Erwin remark
              '====================
              'Add first slot to Platform
              '====================
'              If lrs_Recordset.fields("Primary_Slot").value <> 0 Then
'                  sImage = "slot_primary"
'              Else
'                  sImage = "slot"
'              End If
'              If SlotInUse(lrs_Recordset.fields("Slot_ID").value) Then
'                  sImage = sImage & "_in_use"
'              End If
              
              'ER-20141002-02   Change legend
              'Change legend
              '====================
              'Add first slot to Platform
              '====================
              sImage = "slot"
              If (lrs_Recordset.fields("Slot_Number").Value = -1) Then
                  sImage = sImage & "_reference"
              End If
              If lrs_Recordset.fields("Primary_Slot").Value = True Then
                  sImage = sImage & "_primary"
              End If
              If SlotInUse(lrs_Recordset.fields("Slot_ID").Value) Then
                  sImage = sImage & "_in_use"
              End If
              
              
              
              Set lnod_X = tvwPlatforms.Nodes.add(ls_PlatformNodeKey, tvwChild, ls_SlotNodeKey, ls_SlotNodeLabel, sImage)
              lnod_X.Tag = "S"
              'Debug.Print "node:" & lnod_X.Text & "nodeTag:" & lnod_X.Tag & "nodekey: " & lnod_X.Key
            Else
              Set lnod_X = tvwPlatforms.Nodes.add("root", tvwChild, ls_PlatformNodeKey, ls_PlatformName, "platform") '"PClosed")
              lnod_X.Tag = "P"
              'Debug.Print "node:" & lnod_X.Text & "nodeTag:" & lnod_X.Tag & "nodekey: " & lnod_X.Key
            End If
            
         Else
            '====================
            'Add subsequent slots to Platform
            '====================
            If lrs_Recordset.fields("Primary_Slot").Value <> 0 Then
               sImage = "slot_primary"
            Else
               sImage = "slot"
            End If
            If SlotInUse(lrs_Recordset.fields("Slot_ID").Value) Then
               sImage = sImage & "_in_use"
            End If
            Set lnod_X = tvwPlatforms.Nodes.add(ls_PlatformNodeKey, tvwChild, ls_SlotNodeKey, ls_SlotNodeLabel, sImage)
            lnod_X.Tag = "S"
            'Debug.Print "node:" & lnod_X.Text & "nodeTag:" & lnod_X.Tag & "nodekey: " & lnod_X.Key
         End If
         
         ls_PrevPlatformName = lrs_Recordset.fields("Platform_Name").Value
         lrs_Recordset.MoveNext
         If Not (lrs_Recordset.EOF) Then
            ls_PlatformNodeKey = lrs_Recordset.fields("Platform_ID").Value
            ls_PlatformName = lrs_Recordset.fields("Platform_Name").Value
            If Not IsNull(lrs_Recordset.fields("Slot_ID").Value) Then
               ls_SlotNodeKey = lrs_Recordset.fields("Slot_ID").Value
               ls_SlotName = lrs_Recordset.fields("Slot_Name").Value
               ls_SlotNumber = lrs_Recordset.fields("Slot_Number").Value
               ls_SlotNodeLabel = "Slot-" & ls_SlotNumber & " - " & ls_SlotName
            End If
         End If
      Wend
   End If
   
exit_sub:
    RWEB_Close
    
    Set lnod_X = Nothing
    Exit Sub
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".SetupTreeView"
    Resume exit_sub

End Sub
Public Function InitForm(Optional psNodeKey As String) As Boolean
'==============================================================================
'Description: Sets up and initialises the form.
'
'Date             Programmer     Comments
'01/09/2003        Wei Nang       Initial Creation
'==============================================================================


Dim bAllOK As Boolean

On Error GoTo err_handler
    
    ms_loadThisNode = psNodeKey
    

    bAllOK = True
exit_sub:
    InitForm = bAllOK
    
    Exit Function
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".InitForm"
    bAllOK = False
    Resume exit_sub

End Function

Private Sub WhichNode(Optional psThisNode As String)
'==============================================================================
'Description: Goto to a node on the tree
'
'Date             Programmer     Comments
'14/08/2003        Wei Nang       Initial Creation
'==============================================================================

Dim lrs_Recordset As ADODB.Recordset
Dim lnod_X As MSComctlLib.Node

Dim ls_Nodekey As String

On Error GoTo err_handler

   Set lrs_Recordset = mrs_Main.Clone
   If Not (lrs_Recordset.EOF And lrs_Recordset.BOF) Then
   'If Not (mrs_Main.EOF And mrs_Main.BOF) Then
      Select Case UCase(psThisNode)
         Case "FIRST"
            'Default to first node.
            lrs_Recordset.MoveFirst
            ls_Nodekey = lrs_Recordset.fields("Platform_ID").Value
            Set lnod_X = tvwPlatforms.Nodes(ls_Nodekey)
            tvwPlatforms.SelectedItem = lnod_X
            tvwPlatforms_NodeClick lnod_X
         Case Else
            'the Platform ID / Slot ID
            ls_Nodekey = psThisNode
            Set lnod_X = tvwPlatforms.Nodes(ls_Nodekey)
            tvwPlatforms.SelectedItem = lnod_X
            tvwPlatforms_NodeClick lnod_X
      End Select
   Else
      'platform node
      ls_Nodekey = psThisNode
      Set lnod_X = tvwPlatforms.Nodes(ls_Nodekey)
      tvwPlatforms_NodeClick lnod_X
   End If

exit_sub:
    ReleaseObject lnod_X
    Exit Sub
    
err_handler:
    If Err.Number = 35601 Then   'Element not found   'AS-20150819
      chkNoPlatformSlot.Value = vbChecked
    Else
      LogError Err.Number, Err.Description, Me.Name & ".WhichNode"
    End If
    
    Resume exit_sub

End Sub


Public Property Get SelectedNode() As MSComctlLib.Node
   Set SelectedNode = mnod_Selected
End Property

Public Property Let SelectedNode(ByVal Node As MSComctlLib.Node)
   Set mnod_Selected = Node
End Property


Private Sub Form_Resize()
   btnOK.Top = Me.ScaleHeight - btnOK.Height - (Screen.TwipsPerPixelY * 6)
   btnOK.Left = (Me.ScaleWidth - btnOK.Width - btnCancel.Width - (Screen.TwipsPerPixelX * 8)) / 2
   
   btnCancel.Top = btnOK.Top
   btnCancel.Left = btnOK.Left + btnOK.Width + (Screen.TwipsPerPixelX * 8)
   
   chkNoPlatformSlot.Top = (Screen.TwipsPerPixelY * 6)
   chkNoPlatformSlot.Left = (Screen.TwipsPerPixelX * 6)
   
   tvwPlatforms.Top = chkNoPlatformSlot.Top + chkNoPlatformSlot.Height + (Screen.TwipsPerPixelY * 8)
   tvwPlatforms.Left = (Screen.TwipsPerPixelX * 6)
   tvwPlatforms.Width = Me.ScaleWidth - (Screen.TwipsPerPixelX * 12)
   
   tvwPlatforms.Height = btnOK.Top - tvwPlatforms.Top - (Screen.TwipsPerPixelY * 8)
 End Sub


Private Sub tvwPlatforms_Collapse(ByVal Node As MSComctlLib.Node)
   Node.Selected = True
   ChangeSelectedNode Node
   tvwPlatforms_NodeClick Node
End Sub


Private Sub tvwPlatforms_Expand(ByVal Node As MSComctlLib.Node)
   Node.Selected = True
   ChangeSelectedNode Node
   tvwPlatforms_NodeClick Node
End Sub

Private Sub tvwPlatforms_NodeClick(ByVal Node As MSComctlLib.Node)
'==============================================================================
'Description: Loads up the current record everytime a node is clicked.
'
'Date             Programmer     Comments
'1/09/2003        Wei Nang       Initial Creation
'==============================================================================

Dim lnod_X As Node
Dim li_Index As Integer
Dim ls_Nodekey As String

On Error GoTo err_handler
   
   tvwPlatforms.HideSelection = False
   chkNoPlatformSlot.Value = vbUnchecked
   
'   If Not mnod_Current Is Nothing Then
'      mnod_Current.BackColor = vbWindowBackground  '&H80000005
'   End If
'
   Set lnod_X = Node
   lnod_X.Selected = True
'
   ls_Nodekey = lnod_X.Key
'   ms_Tag = lnod_X.Tag
'   lnod_X.BackColor = vbButtonFace  '&H8000000F
   Set mnod_Current = lnod_X

exit_sub:
   Set lnod_X = Nothing
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".tvwPlatforms_NodeClick"
   Resume exit_sub

End Sub
