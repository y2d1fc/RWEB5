VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ContextMenuLink"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private mvarLinks As Collection
Private mvarListView As ListView
Private mvarTables As Collection
Private mvarQueryExport As QueryExport

Private blnHasColumns As Boolean
Private ColumnWidth() As Double

Public Sub Init(ByRef QueryExport As QueryExport, ByRef ListView As ListView, ByRef Links As Collection, ByRef Tables As Collection)
            
    Set mvarQueryExport = QueryExport
    Set mvarListView = ListView
    Set mvarLinks = Links
    Set mvarTables = Tables
            
End Sub

Public Function GetAvailableCommandCaption() As String()
    
    Dim CommandCaption() As String
    If IsItemSelected Then
        ReDim CommandCaption(7)
        CommandCaption(0) = "New Link..."
        CommandCaption(1) = "-"
        CommandCaption(2) = "Delete"
        CommandCaption(3) = "-"
        CommandCaption(4) = "Download Data"
        CommandCaption(5) = "Refresh"
        CommandCaption(6) = "-"
        CommandCaption(7) = "Properties"
    Else
        ReDim CommandCaption(3)
        CommandCaption(0) = "New Link..."
        CommandCaption(1) = "-"
        CommandCaption(2) = "Download Data"
        CommandCaption(3) = "Refresh"
    End If
    
    GetAvailableCommandCaption = CommandCaption
        
End Function

Public Function GetAvailableCommandName() As String()
    
    Dim CommandName() As String
    If IsItemSelected Then
        ReDim CommandName(7)
        CommandName(0) = "NewLink"
        CommandName(1) = ""
        CommandName(2) = "Delete"
        CommandName(3) = "-"
        CommandName(4) = "DownloadData"
        CommandName(5) = "Refresh"
        CommandName(6) = "-"
        CommandName(7) = "Properties"
    Else
        ReDim CommandName(3)
        CommandName(0) = "NewLink"
        CommandName(1) = ""
        CommandName(2) = "DownloadData"
        CommandName(3) = "Refresh"
    End If
    
    GetAvailableCommandName = CommandName
        
End Function

Private Function IsItemSelected() As Boolean
            
    IsItemSelected = False
    If mvarListView.SelectedItem Is Nothing Then
        Exit Function
    End If
    
    IsItemSelected = mvarListView.SelectedItem.Selected
    
End Function

Public Sub NewLink()
    
    Dim objLink As ViewTableLink
    Set objLink = New ViewTableLink
    
    ShowLinkDialog objLink, True
    
End Sub

Public Sub Delete()
    
    If vbYes <> MsgBox("Delete this link?", vbQuestion + vbYesNoCancel, MESSAGE_BOX_CAPTION) Then
        Exit Sub
    End If
    
    Dim intCount As Integer
    intCount = mvarListView.ListItems.Count
    
    Dim objLinkMngr As ViewTableLinkManager
    Set objLinkMngr = mvarQueryExport.GetViewTableLinkManager()
    objLinkMngr.DeleteLink mvarLinks(mvarListView.SelectedItem.Key)
    mvarLinks.Remove mvarListView.SelectedItem.Key
    mvarListView.ListItems.Remove mvarListView.SelectedItem.Key
    
    Debug.Assert mvarListView.ListItems.Count = intCount - 1
    
End Sub

Public Sub DownloadData()
    
    DownloadTableData DBConnection.SQLConnectionQuery, "TABLE_LINKS"
    MsgBox "Link data has been saved in file " & App.Path & "\TABLE_LINKS.DAT", vbInformation, MESSAGE_BOX_CAPTION
    
End Sub

Public Sub Refresh()
    
    If blnHasColumns And mvarListView.Tag = ITEM_KEY_LINK Then
        ColumnWidth = UIHelper.GetListViewColumnWidth(mvarListView)
    ElseIf Not blnHasColumns Or mvarListView.Tag <> ITEM_KEY_LINK Then
        With mvarListView
            .ColumnHeaders.Clear
            .ColumnHeaders.Add , , "Seq."
            .ColumnHeaders.Add , , "Primary Table"
            .ColumnHeaders.Add , , "Primary Field"
            .ColumnHeaders.Add , , "Foreign Table"
            .ColumnHeaders.Add , , "Foreign Field"
        End With
        ColumnWidth = UIHelper.GetListViewColumnWidth(mvarListView)
        blnHasColumns = True
    End If
    SetListViewColumnWidth mvarListView, ColumnWidth
    Set mvarLinks = GetTableLinks(mvarTables)
    mvarListView.ListItems.Clear
    Dim objLink As ViewTableLink, strKey As String
    For Each objLink In mvarLinks
        AddLinkToListView objLink
    Next objLink
    
    mvarListView.Tag = ITEM_KEY_LINK
    
End Sub

Public Sub Properties()
        
    Dim objLink As ViewTableLink
    Set objLink = mvarLinks(mvarListView.SelectedItem.Key)
    Debug.Assert Not objLink Is Nothing
    ShowLinkDialog objLink, False
    
End Sub

Private Sub ShowLinkDialog(ByRef Link As ViewTableLink, ByVal AddItem As Boolean)
    
    Dim frm As frmDlgLink
    Set frm = New frmDlgLink
    
    With frm
        .Init mvarQueryExport, Link, mvarTables
        .Show vbModal
        If Not .IsCancel Then
            If AddItem Then
                mvarLinks.Add Link, Link.LinkID
                AddLinkToListView Link
            Else
                UpdateLinkToListView Link
            End If
        End If
    End With
    
    Unload frm
    Set frm = Nothing
    
End Sub

Private Sub AddLinkToListView(ByRef Link As ViewTableLink)
    
    Dim objItem As ListItem
    Set objItem = mvarListView.ListItems.Add(, Link.LinkID, CStr(Link.Sequence), , ICON_KEY_LINK)
    objItem.ListSubItems.Add , , Link.PrimaryTable.TableAlias
    objItem.ListSubItems.Add , , Link.PrimaryField
    objItem.ListSubItems.Add , , Link.ForeignTable.TableAlias
    objItem.ListSubItems.Add , , Link.ForeignField
    objItem.Tag = ITEM_KEY_LINK
    
End Sub

Private Sub UpdateLinkToListView(ByRef Link As ViewTableLink)
    
    Dim objItem As ListItem
    Set objItem = mvarListView.ListItems(Link.LinkID)
    With objItem
        .Text = CStr(Link.Sequence)
        .ListSubItems(1).Text = Link.PrimaryTable.TableAlias
        .ListSubItems(2).Text = Link.PrimaryField
        .ListSubItems(3).Text = Link.ForeignTable.TableAlias
        .ListSubItems(4).Text = Link.ForeignField
    End With
    
End Sub

