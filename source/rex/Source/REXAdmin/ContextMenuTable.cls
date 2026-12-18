VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ContextMenuTable"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private WithEvents mvarListView As ListView
Attribute mvarListView.VB_VarHelpID = -1
Private mvarTables As Collection

Private blnHasColumns As Boolean
Private ColumnWidth() As Double

Public Sub Init(ByRef ListView As ListView, ByRef Tables As Collection)
        
    Set mvarListView = ListView
    Set mvarTables = Tables
    
End Sub

Public Function GetAvailableCommandCaption() As String()
    
    Dim CommandCaption() As String
    If IsItemSelected Then
        ReDim CommandCaption(8)
        CommandCaption(0) = "New Table..."
        CommandCaption(1) = "-"
        CommandCaption(2) = "Delete"
        CommandCaption(3) = "Rename"
        CommandCaption(4) = "-"
        CommandCaption(5) = "Download Data"
        CommandCaption(6) = "Refresh"
        CommandCaption(7) = "-"
        CommandCaption(8) = "Properties"
    Else
        ReDim CommandCaption(3)
        CommandCaption(0) = "New Table..."
        CommandCaption(1) = "-"
        CommandCaption(2) = "Download Data"
        CommandCaption(3) = "Refresh"
    End If
    GetAvailableCommandCaption = CommandCaption
        
End Function

Public Function GetAvailableCommandName() As String()
    
    Dim CommandName() As String
    If IsItemSelected Then
        ReDim CommandName(8)
        CommandName(0) = "NewTable"
        CommandName(1) = "-"
        CommandName(2) = "Delete"
        CommandName(3) = "Rename"
        CommandName(4) = "-"
        CommandName(5) = "DownloadData"
        CommandName(6) = "Refresh"
        CommandName(7) = "-"
        CommandName(8) = "Properties"
    Else
        ReDim CommandName(3)
        CommandName(0) = "NewTable"
        CommandName(1) = "-"
        CommandName(2) = "DownloadData"
        CommandName(3) = "Refresh"
    End If
    
    GetAvailableCommandName = CommandName
        
End Function

Public Sub NewTable()
    
    Dim frm As frmDlgTable
    Set frm = New frmDlgTable
    With frm
        Dim objTable As ViewTable
        Set objTable = New ViewTable
        .Init objTable
        .Show vbModal
        If Not .IsCancel Then
            mvarTables.Add objTable, objTable.TableAlias
            AddTableToListView objTable
        End If
    End With
    
End Sub

Public Sub Delete()
    
    If vbYes <> MsgBox("Delete this table?", vbQuestion + vbYesNoCancel, MESSAGE_BOX_CAPTION) Then
        Exit Sub
    End If
    
    Dim intCount As Integer
    intCount = mvarListView.ListItems.Count
    
    DataAccess.DeleteTableAndFieldNames mvarTables(mvarListView.SelectedItem.Key)
    mvarTables.Remove mvarListView.SelectedItem.Key
    mvarListView.ListItems.Remove mvarListView.SelectedItem.Key
    
    Debug.Assert mvarListView.ListItems.Count = intCount - 1
    
End Sub

Public Sub Rename()
    
    mvarListView.StartLabelEdit
    
End Sub

Public Sub DownloadData()
    
    DownloadTableData DBConnection.SQLConnectionQuery, "TABLE_NAMES"
    DownloadTableData DBConnection.SQLConnectionQuery, "FIELD_NAMES"
    MsgBox "Data have been exported to file TABLE_NAMES.DAT and FIELD_NAMES.DAT in folder " & App.Path, vbInformation, MESSAGE_BOX_CAPTION
    
End Sub

Public Sub Refresh()
    
    If blnHasColumns And mvarListView.Tag = ITEM_KEY_TABLE Then
        ColumnWidth = UIHelper.GetListViewColumnWidth(mvarListView)
    ElseIf Not blnHasColumns Or mvarListView.Tag <> ITEM_KEY_TABLE Then
        With mvarListView
            .ColumnHeaders.Clear
            .ColumnHeaders.Add , , "Table Alias", 1500
            .ColumnHeaders.Add , , "SQL Table Name", 1500
        End With
        ColumnWidth = UIHelper.GetListViewColumnWidth(mvarListView)
        blnHasColumns = True
    End If
    SetListViewColumnWidth mvarListView, ColumnWidth
    
    mvarListView.ListItems.Clear
    Set mvarTables = DataAccess.GetTables()
    Dim objTable As ViewTable
    For Each objTable In mvarTables
        AddTableToListView objTable
    Next objTable
    mvarListView.Tag = ITEM_KEY_TABLE
    
End Sub

Private Sub AddTableToListView(ByRef Table As ViewTable)

    Dim objItem As ListItem
    Set objItem = mvarListView.ListItems.Add(, Table.TableAlias, Table.TableAlias, , ICON_KEY_TABLE)
    objItem.ListSubItems.Add , , Table.SQLTableName
    objItem.Tag = ITEM_KEY_TABLE
    
End Sub

Public Sub Properties()
    
    Dim frm As frmDlgTable
    Set frm = New frmDlgTable
    With frm
        Dim objTable As ViewTable
        Set objTable = mvarTables(mvarListView.SelectedItem.Key)
        .Init objTable
        .Show vbModal
        If Not .IsCancel Then
            'TODO: refresh
        End If
    End With
    
End Sub

Private Sub mvarListView_AfterLabelEdit(Cancel As Integer, NewString As String)
    
    '
    
End Sub

Private Function IsItemSelected() As Boolean
            
    IsItemSelected = False
    If mvarListView.SelectedItem Is Nothing Then
        Exit Function
    End If
    IsItemSelected = mvarListView.SelectedItem.Selected
    
End Function
