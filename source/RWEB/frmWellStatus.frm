VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "mscomctl.OCX"
Begin VB.Form frmWellStatus 
   Caption         =   "Well Status"
   ClientHeight    =   8340
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9960
   Icon            =   "frmWellStatus.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   8340
   ScaleWidth      =   9960
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdClose 
      Caption         =   "Close"
      Height          =   405
      Left            =   8670
      TabIndex        =   2
      Top             =   7830
      Width           =   1155
   End
   Begin MSComctlLib.ListView lvwDB 
      Height          =   7425
      Left            =   3390
      TabIndex        =   1
      Top             =   300
      Width           =   6495
      _ExtentX        =   11456
      _ExtentY        =   13097
      MultiSelect     =   -1  'True
      LabelWrap       =   -1  'True
      HideSelection   =   0   'False
      Checkboxes      =   -1  'True
      GridLines       =   -1  'True
      HotTracking     =   -1  'True
      HoverSelection  =   -1  'True
      _Version        =   393217
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      BorderStyle     =   1
      Appearance      =   1
      NumItems        =   0
   End
   Begin MSComctlLib.TreeView tvwDB 
      Height          =   7425
      Left            =   60
      TabIndex        =   0
      Top             =   300
      Width           =   3255
      _ExtentX        =   5741
      _ExtentY        =   13097
      _Version        =   393217
      Indentation     =   441
      Style           =   7
      ImageList       =   "imlSmallIcons"
      Appearance      =   1
   End
   Begin MSComctlLib.ImageList imlSmallIcons 
      Left            =   7920
      Top             =   7770
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   13
      ImageHeight     =   13
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   9
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmWellStatus.frx":0442
            Key             =   "closed"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmWellStatus.frx":05B4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmWellStatus.frx":0E90
            Key             =   "Cross"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmWellStatus.frx":0F8C
            Key             =   "Tick"
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmWellStatus.frx":1088
            Key             =   "cylinder"
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmWellStatus.frx":11FA
            Key             =   "leaf"
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmWellStatus.frx":136C
            Key             =   "open"
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmWellStatus.frx":14DE
            Key             =   "smlBook"
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmWellStatus.frx":1790
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Label lblNodeValue 
      Caption         =   "Label1"
      Height          =   285
      Left            =   210
      TabIndex        =   3
      Top             =   7830
      Width           =   8265
   End
End
Attribute VB_Name = "frmWellStatus"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'''Option Explicit
''''Dim Cu As UOM
'''Dim aTable As ADOX.Table
'''Dim aColumn As ADOX.Column
'''Dim rs As ADODB.Recordset
'''Dim aFld As ADODB.field
'''Dim aCat As ADOX.Catalog
'''Dim ThisModule As String
'''Private NewCU As UOM
'''Private mNode As Node ' Module-level Node variable.
'''Private mItem As ListItem ' Module-level ListItem variable.
'''Private EventFlag As Integer ' To signal which event has occurred.
'''Private mCurrentIndex As Integer ' Flag to assure this node wasn't already clicked.
'''Private Sub cmdClose_Click()
'''    If Not (aTable Is Nothing) Then
'''        Set aTable = Nothing
'''    End If
'''
'''    If Not (aColumn Is Nothing) Then
'''        Set aColumn = Nothing
'''    End If
'''
'''    If Not (aCat Is Nothing) Then
'''        Set aCat = Nothing
'''    End If
'''
'''    RWEB_Close
'''    Unload Me
'''End Sub
'''
'''Private Sub Form_Load()
'''Dim sName As String
'''Dim intIndex As Integer
'''Dim intTables As Integer
'''Dim sSQL As String
'''Dim intRecord As Integer
'''Dim intField As Integer
'''Dim NodeName As String
'''' Open the global Connection object first.
'''On Error GoTo err_handler
'''FontFormControls me
'''RWEB_Open
'''' Configure TreeView
'''With tvwDB
'''    .Sorted = True
'''    Set mNode = .Nodes.Add()
'''    .LabelEdit = False
'''    .LineStyle = tvwRootLines
'''End With
'''
'''With mNode ' Add first node.
'''    .Text = Current.Well.Name
'''    .Tag = "Tables"
'''    .Image = "closed"
'''End With
'''intTables = 0
''''Get the tables collection
'''Set aCat = New ADOX.Catalog
'''Set aCat.ActiveConnection = cnRweb
'''aCat.Tables.Refresh
'''    For Each aTable In aCat.Tables
'''        DoEvents
'''        If (aTable.Type <> "SYSTEM TABLE") And (aTable.Type <> "SYSTEM VIEW") Then
'''            'sNewName = sName    'Default Same
'''            'Add Tablename Node
'''            sName = aTable.Name
'''            Select Case sName
'''            Case "Well_Table"
'''                intTables = intTables + 1
'''                Set rs = New ADODB.Recordset
'''                RWEB_Open
'''                sSQL = "SELECT * FROM Well_Table " _
'''                    & " WHERE Seq = " & SqlChar(WellID)
'''                'CreateNodes sSQL, NodeName
'''                rs.Open sSQL, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
'''                Set mNode = tvwDB.Nodes.Add(1, tvwChild, sName, sName, "cylinder")
'''                mNode.Tag = sName ' Identifies the table.
'''                intIndex = mNode.Index
'''                For Each aFld In rs.Fields
'''                    If IsNull(aFld.Value) Then
'''                        sName = aFld.Name
'''                        Set mNode = tvwDB.Nodes.Add(intIndex, tvwChild, , "??" & sName, "Cross")
'''                        mNode.Tag = sName
'''                        DoEvents
'''                    Else
'''                        sName = aFld.Name
'''                        Set mNode = tvwDB.Nodes.Add(intIndex, tvwChild, , sName, "Tick")
'''                        mNode.Tag = sName
'''                        DoEvents
'''                    End If
'''                Next
'''            Case "tblSideTrack"
'''                sSQL = "SELECT * FROM tblSidetrack " _
'''                    & " WHERE WellID = " & SqlChar(WellID)
'''                NodeName = "WellType"
'''                CreateNodes sSQL, NodeName, sName
'''            Case "Well_Casing_Table"
'''                sSQL = "SELECT WCAuto, HoleID, Seq, String, Shoe, Weight, Casing_ID, " _
'''                  & "Casing_OD, Hole_Size, Shoe_Depth_TVDRT, Casing_Grade, " _
'''                  & "Casing_Thread, Hole_Depth, Hole_Depth_TVDRT, Integrity_Test, Test_Type_Code, " _
'''                  & "Test_Depth, TestDateTime, CsgSetDateTime FROM Well_Casing_Table " _
'''                  & "WHERE HoleID = " & SqlChar(HoleId)
'''                NodeName = "String"
'''                CreateNodes sSQL, NodeName, sName
'''            End Select
'''        End If
'''    Next
'''    'Set rs = Nothing
'''exit_sub:
'''    Exit Sub
'''
'''err_handler:
'''    If Err = -2147467259 Then
'''        RWEB_Close 'cn = Nothing
'''        RWEB_Open
'''        Resume Next
'''    ElseIf Err <> 0 Then ' another error
'''        ThisModule = Me.Name & ".CreateNodes"
'''        LogError Err.Number, Err.Description, ThisModule
'''        Resume exit_sub
'''    End If
'''End Sub
'''
'''Private Sub Form_Resize()
'''On Error GoTo err_handler
'''  If Me.WindowState <> vbMinimized And Me.Visible = True Then
'''    cmdClose.Move Me.Width - (Me.Width * 0.1), Me.Height - (Me.Height * 0.13), Me.Width * 0.075, Me.Height * 0.05
'''    lblNodeValue.Move Me.Width - (Me.Width * 0.99), Me.Height - (Me.Height * 0.13), Me.Width * 0.5, Me.Height * 0.95
'''    tvwDB.Move Me.Width - (Me.Width * 0.99), Me.Height - (Me.Height * 0.99), Me.Width * 0.3, Me.Height * 0.85
'''    lvwDB.Move Me.Width - (Me.Width * 0.685), Me.Height - (Me.Height * 0.99), Me.Width * 0.66, Me.Height * 0.85
'''  End If
'''
'''exit_sub:
'''    Exit Sub
'''
'''err_handler:
'''    ThisModule = Me.Name & ".CreateNodes"
'''    LogError Err.Number, Err.Description, ThisModule
'''    Resume exit_sub
'''End Sub
'''
'''Private Sub Form_Unload(Cancel As Integer)
'''Set rs = Nothing
'''RWEB_Close
'''Set NewCU = Nothing
'''End Sub
'''
'''Private Sub lvwDB_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
'''lvwDB.SetFocus
'''lvwDB.SelectedItem.Selected = True
'''End Sub
'''
'''Private Sub tvwDB_Expand(ByVal Node As MSComctlLib.Node)
'''If Node.Key = "Well_Table" Then
'''End If
'''End Sub
'''
'''Private Sub tvwDB_NodeClick(ByVal Node As MSComctlLib.Node)
'''
'''Set NewCU = New UOM
'''NewCU.ConnectionString = cnRweb.ConnectionString
'''NewCU.Load NewCU.ConnectionString, Cur_DisplayUnit
'''On Error GoTo err_handler
'''If Not Node.Index = 1 Then
'''    If Node.Key = "Well_Table" Or Node.parent = "Well_Table" Then
'''        LoadWellData Node
'''    End If
'''End If
'''Set NewCU = Nothing
'''exit_sub:
'''    Exit Sub
'''err_handler:
'''    ThisModule = Me.Name & ".NodeClick"
'''    LogError Err.Number, Err.Description, ThisModule
'''    Resume exit_sub
'''End Sub
'''
'''Private Sub LoadWellData(ByRef Node As MSComctlLib.Node)
'''Dim sSQL As String
'''Dim xItem As ListItem
'''Dim X As Variant
'''Dim mNode As String
'''    'Set view style of the List view
'''    mNode = Node.Tag
'''    lvwDB.View = lvwReport
'''    If Not lvwDB.ColumnHeaders.Count >= rs.Fields.Count Then
'''        lvwDB.ColumnHeaders.Clear
'''        lvwDB.ColumnHeaders.Add , , "Well"
'''        For Each aFld In rs.Fields
'''            lvwDB.ColumnHeaders.Add , , aFld.Name
'''        Next
'''    End If
'''    'Add the listindex items
'''    If rs.RecordCount > 0 Then
'''        If Not rs.RecordCount = lvwDB.ListItems.Count Then
'''            rs.MoveFirst
'''            Set xItem = lvwDB.ListItems.Add(, , "Well Table")
'''            Do While Not rs.EOF
'''                rs.MoveFirst
'''                For Each aFld In rs.Fields
'''                    If IsNull(aFld.Value) Then
'''                        xItem.ListSubItems.Add , , "Null Value"
'''                    Else
'''                        If IsNumeric(aFld.Value) Then
'''                            On Error Resume Next
'''                            If Len(Node.Key) = 0 Then
'''                                X = NewCU.getX(Node.parent, aFld.Name, aFld.Value)
'''                            Else
'''                                X = NewCU.getX(Node.Key, aFld.Name, aFld.Value)
'''                            End If
'''                            If Err.Number = -2147220814 Then
'''                                xItem.ListSubItems.Add , aFld.Name, aFld.Value
'''                                xItem.Tag = aFld.Name
'''                            Else
'''                                xItem.ListSubItems.Add , aFld.Name, X
'''                                xItem.Tag = aFld.Name
'''                            End If
'''                        Else
'''                            xItem.ListSubItems.Add , aFld.Name, aFld.Value
'''                            xItem.Tag = aFld.Name
'''                        End If
'''                    End If
'''                Next
'''                rs.MoveNext
'''            Loop
'''        End If
'''    End If
'''    rs.MoveFirst
'''    If Node.parent = "Well_Table" Then
'''        If IsNumeric(rs.Fields(Node.Tag)) Then
'''            On Error Resume Next
'''            sSQL = mNode & ": " & NewCU.getX(Node.parent.Key, mNode, rs.Fields(Node.Tag))
'''            If Err.Number = -2147220814 Then
'''                lblNodeValue.Caption = mNode & ": " & rs.Fields(Node.Tag)
'''            Else
'''                lblNodeValue.Caption = sSQL
'''            End If
'''        Else
'''            lblNodeValue.Caption = mNode & ": " & rs.Fields(Node.Tag)
'''        End If
'''    Else
'''        lblNodeValue.Caption = ""
'''    End If
'''    'Set rs = Nothing
'''exit_sub:
'''    Exit Sub
'''err_handler:
'''    ThisModule = Me.Name & ".CreateNodes"
'''    LogError Err.Number, Err.Description, ThisModule
'''    Resume exit_sub
'''
'''End Sub
'''
'''Private Sub CreateNodes(ByRef sSQL As String, ByRef NodeName As String, ByRef TableName)
'''Dim sName As String
'''Dim intIndex As Integer
'''Dim intTables As Integer
''''Dim sSQL As String
'''Dim intRecord As Integer
'''Dim intField As Integer
'''On Error GoTo err_handler
'''Set rs = New ADODB.Recordset
'''intTables = intTables + 1
'''RWEB_Open
'''rs.Open sSQL, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
'''Set mNode = tvwDB.Nodes.Add(1, tvwChild, TableName, TableName, "cylinder")
'''mNode.Tag = sName ' Identifies the table.
'''intRecord = mNode.Index
'''rs.MoveFirst
'''Do While Not rs.EOF
'''    Set mNode = tvwDB.Nodes.Add(intRecord, tvwChild, , rs.Fields(NodeName), "smlBook")
'''    'rs.MoveNext
'''    intIndex = mNode.Index
'''    For Each aFld In rs.Fields
'''        If IsNull(aFld.Value) Then
'''            sName = aFld.Name
'''            Set mNode = tvwDB.Nodes.Add(intIndex, tvwChild, , sName, "Cross")
'''            mNode.Tag = sName
'''            DoEvents
'''        Else
'''            sName = aFld.Name
'''            Set mNode = tvwDB.Nodes.Add(intIndex, tvwChild, , sName, "Tick")
'''            mNode.Tag = sName
'''            DoEvents
'''        End If
'''    Next
'''    On Error Resume Next
'''    rs.MoveNext
'''
'''Loop
'''exit_sub:
'''    Exit Sub
'''err_handler:
'''    ThisModule = Me.Name & ".CreateNodes"
'''    LogError Err.Number, Err.Description, ThisModule
'''    Resume exit_sub
'''End Sub
Private Sub Form_Load()

End Sub
