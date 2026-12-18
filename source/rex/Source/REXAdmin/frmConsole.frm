VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmConsole 
   Caption         =   "REX Admin"
   ClientHeight    =   9390
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   13590
   Icon            =   "frmConsole.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   9390
   ScaleWidth      =   13590
   StartUpPosition =   3  'Windows Default
   Begin MSComctlLib.StatusBar stbMain 
      Align           =   2  'Align Bottom
      Height          =   315
      Left            =   0
      TabIndex        =   3
      Top             =   9075
      Width           =   13590
      _ExtentX        =   23971
      _ExtentY        =   556
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   4
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   1
            Object.Width           =   15769
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   2
            Key             =   "Machine"
            Object.ToolTipText     =   "Server Name"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   2
            Key             =   "Database"
            Object.ToolTipText     =   "Database Name"
         EndProperty
         BeginProperty Panel4 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   2
            Key             =   "RowCount"
            Object.ToolTipText     =   "Number of Items"
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.ImageList imlSmallIcon 
      Left            =   0
      Top             =   0
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   65280
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   5
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmConsole.frx":0442
            Key             =   "ClosedFolder"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmConsole.frx":0794
            Key             =   "Database"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmConsole.frx":0AE6
            Key             =   "Link"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmConsole.frx":0E38
            Key             =   "Table"
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmConsole.frx":118A
            Key             =   "Template"
         EndProperty
      EndProperty
   End
   Begin VB.PictureBox picSplitterWell 
      BorderStyle     =   0  'None
      Height          =   1185
      Left            =   3420
      MousePointer    =   9  'Size W E
      ScaleHeight     =   1185
      ScaleWidth      =   45
      TabIndex        =   2
      Tag             =   "0"
      Top             =   30
      Width           =   50
   End
   Begin MSComctlLib.ListView lvwContent 
      Height          =   5775
      Left            =   3750
      TabIndex        =   1
      Top             =   30
      Width           =   3555
      _ExtentX        =   6271
      _ExtentY        =   10186
      View            =   3
      Sorted          =   -1  'True
      LabelWrap       =   -1  'True
      HideSelection   =   -1  'True
      _Version        =   393217
      Icons           =   "imlSmallIcon"
      SmallIcons      =   "imlSmallIcon"
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      BorderStyle     =   1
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
      NumItems        =   0
   End
   Begin MSComctlLib.TreeView tvwSelector 
      Height          =   5865
      Left            =   0
      TabIndex        =   0
      Top             =   30
      Width           =   3705
      _ExtentX        =   6535
      _ExtentY        =   10345
      _Version        =   393217
      Indentation     =   530
      LineStyle       =   1
      Style           =   7
      ImageList       =   "imlSmallIcon"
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
End
Attribute VB_Name = "frmConsole"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const SPLT_WDTH As Long = 50&
Private Const CTRL_OFFSET As Long = 5&
Private Const MIN_VERT_BUFFER As Integer = 20
Private Const MIN_HORZ_BUFFER As Integer = 13
Private Const CURSOR_DEDUCT As Integer = 10

Private objQry As PDSIQry.QueryExport
Private VerticalRect As RECT
Private blnInitiateDrag As Boolean

Private objTables As Collection
Private objLinks As Collection
Private objTemplates As Collection
Private objFolders As Collection

Private objCommandLink As ContextMenuLink
Private objCommandTable As ContextMenuTable
Private objCommandFolder As ContextMenuFolder
Private objCommandTemplate As ContextMenuTemplate

Public Property Let QueryExport(ByRef Value As QueryExport)
    Set objQry = Value
End Property

Private Sub Form_Load()
                
    InitializeObject
    PopulateTreeView
    PopulateListViewWithRootContents
    RefreshStatusBar
            
End Sub

Private Sub InitializeObject()
    
    'Set obj = Nothing
    Set objTables = GetTables()
    Set objLinks = GetTableLinks(objTables)
    Set objTemplates = GetSystemTemplates()
    
    Set objCommandLink = New ContextMenuLink
    objCommandLink.Init objQry, lvwContent, objLinks, objTables
    Set objCommandTable = New ContextMenuTable
    objCommandTable.Init lvwContent, objTables
    Set objCommandFolder = New ContextMenuFolder
    objCommandFolder.Init objQry, lvwContent, objFolders
    Set objCommandTemplate = New ContextMenuTemplate
    objCommandTemplate.Init objQry, lvwContent, objTemplates, objLinks, objTables
    
End Sub

Private Sub RefreshStatusBar()
    
    On Error Resume Next
    stbMain.Panels("Machine").Text = DBConnection.SQLConnectionQuery.Properties("Data Source").Value
    stbMain.Panels("Database").Text = DBConnection.SQLConnectionQuery.Properties("Initial Catalog").Value
    
End Sub

Private Sub Form_Resize()
    
    If WindowState = vbMinimized Then
        Exit Sub
    End If
    
    On Error Resume Next
    Dim lngWidth As Long
    With tvwSelector
        lngWidth = picSplitterWell.Left '- picSplitterWell.Width
        If lngWidth <= 100 Then
            lngWidth = 100
        End If
        .Move .Left, .Top, lngWidth, ScaleHeight - .Top - stbMain.Height  '- 200
    End With
    With lvwContent
        lngWidth = ((ScaleWidth - (picSplitterWell.Left + picSplitterWell.Width)) - CTRL_OFFSET) + 2
        If lngWidth <= 100 Then
            lngWidth = 100
        End If
        .Move (picSplitterWell.Left + picSplitterWell.Width), .Top, lngWidth, ScaleHeight - .Top - stbMain.Height  '- 200
    End With
    
    picSplitterWell.Height = ScaleHeight - stbMain.Height
    
    With VerticalRect
        .Left = GetScreenPoint(Me.Hwnd, tvwSelector.Left + MIN_VERT_BUFFER, tvwSelector.Top, True)
        .Top = GetScreenPoint(Me.Hwnd, tvwSelector.Left, tvwSelector.Top + CURSOR_DEDUCT, False)
        .Right = GetScreenPoint(Me.Hwnd, (lvwContent.Left + lvwContent.Width) - MIN_VERT_BUFFER, lvwContent.Top, True)
        .Bottom = GetScreenPoint(Me.Hwnd, tvwSelector.Left, (tvwSelector.Top + tvwSelector.Height) - CURSOR_DEDUCT, False)
    End With
    
End Sub

Private Sub Form_Unload(Cancel As Integer)
    
    Set objCommandLink = Nothing
    
End Sub

Private Sub lvwContent_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
    
    On Error Resume Next
    lvwContent.SortKey = ColumnHeader.Index - 1
    lvwContent.SortOrder = IIf(lvwContent.SortOrder = lvwAscending, lvwDescending, lvwAscending)
    
End Sub

Private Sub lvwContent_DblClick()
    
    If lvwContent.SelectedItem Is Nothing Then
        Exit Sub
    End If
    
    If lvwContent.Tag = ITEM_KEY_DATABASE Then
        RefreshContent lvwContent.SelectedItem.Key
    End If
    
End Sub

Private Sub lvwContent_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
        
    If Button = vbRightButton Then
        If lvwContent.Tag <> ITEM_KEY_DATABASE Then
            Dim objItem As ListItem
            Set objItem = lvwContent.HitTest(x, y)
            If Not objItem Is Nothing Then
                objItem.Selected = True
            Else
                If Not lvwContent.SelectedItem Is Nothing Then
                    lvwContent.SelectedItem.Selected = False
                End If
            End If
            ShowContextMenu lvwContent.Left + x, y
        End If
    End If
    
End Sub

Private Sub ShowContextMenu(ByVal x As Single, ByVal y As Single)

    Dim frm As frmContextMenu
    Set frm = New frmContextMenu
                
    Select Case lvwContent.Tag
        Case ITEM_KEY_LINK
            frm.Init objCommandLink
        Case ITEM_KEY_TABLE
            frm.Init objCommandTable
        Case ITEM_KEY_FOLDER
            frm.Init objCommandFolder
        Case ITEM_KEY_TEMPLATE
            frm.Init objCommandTemplate
    End Select
    
    PopupMenu frm.mnuAction, , x, y
    Unload frm
    Set frm = Nothing
    
End Sub

Private Sub picSplitterWell_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
    
    If Button = vbLeftButton Then
        blnInitiateDrag = True
    End If
    
End Sub

Private Sub picSplitterWell_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    
    If Not blnInitiateDrag Then
        Exit Sub
    End If
    
    With picSplitterWell
      ' if the left button is down then we want to move the splitter
        If Button = vbLeftButton Then ' if the Tag is false then we need to set the splitter
            If .Tag = False Then ' in the correct location and clip the cursor.
                .BackColor = vbButtonShadow '<- set the "dragging" color here
                ClipCursor VerticalRect
                .ZOrder
                .Tag = True
            End If
            Dim lngLeft As Long
            lngLeft = (.Left + x) - (SPLT_WDTH \ 3)
            If lngLeft < 1000 Then
                lngLeft = 1000
            ElseIf lngLeft > lvwContent.Left + lvwContent.Width - 1000 Then
                lngLeft = lvwContent.Left + lvwContent.Width - 1000
            End If
            .Left = lngLeft ' (.Left + x) - (SPLT_WDTH \ 3)
        End If
    End With
    
End Sub

Private Sub picSplitterWell_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
    
    If Button = vbLeftButton Then
        With picSplitterWell
            .Tag = False
            blnInitiateDrag = False
            Call ClipCursor(ByVal 0&)
            .BackColor = vbButtonFace
        End With
        Form_Resize
    End If
    
End Sub

Private Sub tvwSelector_BeforeLabelEdit(Cancel As Integer)
    Cancel = 1
End Sub

Private Sub tvwSelector_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
    
    'TODO:
    Exit Sub
    If Button = vbRightButton Then
        Dim objNode As MSComctlLib.Node
        Set objNode = tvwSelector.HitTest(x, y)
        
        If Not objNode Is Nothing Then
            objNode.Selected = True
            If objNode.Key <> ITEM_KEY_DATABASE Then
                Dim objSelectedItem As ListItem
                Set objSelectedItem = lvwContent.SelectedItem
                If Not objSelectedItem Is Nothing Then
                    objSelectedItem.Selected = False
                End If
                ShowContextMenu tvwSelector.Left + x, y
'                If Not objSelectedItem Is Nothing Then
'                    objSelectedItem.Selected = True
'                End If
                
            End If
        End If
    End If
    
End Sub

Private Sub tvwSelector_NodeClick(ByVal Node As MSComctlLib.Node)
    
    If lvwContent.Tag <> Node.Key Then
        RefreshContent Node.Key
    End If
    
End Sub

Private Sub RefreshContent(ByVal NodeType As String)
    
    lvwContent.ListItems.Clear
    Select Case NodeType
        Case ITEM_KEY_DATABASE
            PopulateListViewWithRootContents
        Case ITEM_KEY_TEMPLATE
            PopulateListViewWithTemplates
        Case ITEM_KEY_FOLDER
            PopulateListViewWithFolders
        Case ITEM_KEY_TABLE
            PopulateListViewWithTables
        Case ITEM_KEY_LINK
            PopulateListViewWithLinks
    End Select
    stbMain.Panels("RowCount").Text = CStr(lvwContent.ListItems.Count) & " item(s)"
    
End Sub

Private Sub PopulateTreeView()
    
    With tvwSelector
        .Nodes.Add , , ITEM_KEY_DATABASE, SQLConnectionQuery.DefaultDatabase, ICON_KEY_DATABASE
        .Nodes.Add ITEM_KEY_DATABASE, tvwChild, ITEM_KEY_TABLE, "Tables", ICON_KEY_TABLE
        .Nodes.Add ITEM_KEY_DATABASE, tvwChild, ITEM_KEY_FOLDER, "Folders", ICON_KEY_FOLDER
        .Nodes.Add ITEM_KEY_DATABASE, tvwChild, ITEM_KEY_TEMPLATE, "Templates", ICON_KEY_TEMPLATE
        .Nodes.Add ITEM_KEY_DATABASE, tvwChild, ITEM_KEY_LINK, "Links", ICON_KEY_LINK
    End With
    tvwSelector.Nodes(ITEM_KEY_DATABASE).Expanded = True
    tvwSelector.Nodes(ITEM_KEY_DATABASE).Selected = True
    
End Sub

Private Sub PopulateListViewWithRootContents()
    
    With lvwContent
        .ColumnHeaders.Clear
        .ColumnHeaders.Add , , "Name", 1500
        .Tag = ITEM_KEY_DATABASE
    End With
    
    Dim objItem As ListItem
    Set objItem = lvwContent.ListItems.Add(, ITEM_KEY_TABLE, "Tables", , ICON_KEY_TABLE)
    Set objItem = lvwContent.ListItems.Add(, ITEM_KEY_FOLDER, "Folders", , ICON_KEY_FOLDER)
    Set objItem = lvwContent.ListItems.Add(, ITEM_KEY_TEMPLATE, "Templates", , ICON_KEY_TEMPLATE)
    Set objItem = lvwContent.ListItems.Add(, ITEM_KEY_LINK, "Links", , ICON_KEY_LINK)
    
End Sub

Private Sub PopulateListViewWithTables()

    objCommandTable.Refresh
    
End Sub

Private Sub PopulateListViewWithFolders()

    objCommandFolder.Refresh
    
End Sub

Private Sub PopulateListViewWithLinks()
    
    objCommandLink.Refresh
    
End Sub

Private Function GetSystemTemplates() As Collection

    Dim objTemplateManager As TemplateManagerInterface
    Set objTemplateManager = objQry.GetTemplateManager
    
    Dim objContents As Collection
    Set objContents = objTemplateManager.GetRootContents()
    
    Dim obj As Object, objGroup As TemplateGroup
    For Each obj In objContents
        If TypeOf obj Is TemplateGroup Then
            Set objGroup = obj
            If objGroup.GroupName = FOLDER_NAME_NEW_EXPORT Then
                Exit For
            Else
                Set objGroup = Nothing
            End If
        End If
    Next obj
    
    If Not objGroup Is Nothing Then
        Set objContents = objTemplateManager.GetTemplateGroupContents(objGroup)
        Set GetSystemTemplates = objContents
    End If
    
    Set objTemplateManager = Nothing
    
End Function

Private Sub PopulateListViewWithTemplates()
    
    objCommandTemplate.Refresh
    
End Sub


