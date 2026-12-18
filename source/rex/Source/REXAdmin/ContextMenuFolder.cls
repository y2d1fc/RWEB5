VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ContextMenuFolder"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private mvarFolders As Collection
Private WithEvents mvarListView As ListView
Attribute mvarListView.VB_VarHelpID = -1
Private mvarTables As Collection
Private mvarQueryExport As QueryExport

Private blnHasColumns As Boolean
Private ColumnWidth() As Double

Private objTemplateManager As TemplateManagerInterface

Public Sub Init(ByRef QueryExport As QueryExport, ByRef ListView As ListView, ByRef Folders As Collection)
            
    Set mvarQueryExport = QueryExport
    Set mvarListView = ListView
    Set mvarFolders = Folders
    Set objTemplateManager = mvarQueryExport.GetTemplateManager()
    
End Sub

Public Function GetAvailableCommandCaption() As String()
    
    Dim CommandCaption() As String
    If IsItemSelected Then
        ReDim CommandCaption(6)
        CommandCaption(0) = "New Folder..."
        CommandCaption(1) = "-"
        CommandCaption(2) = "Delete"
        CommandCaption(3) = "Rename"
        CommandCaption(4) = "-"
        CommandCaption(5) = "Download Data"
        CommandCaption(6) = "Refresh"
        'CommandCaption(7) = "-"
        'CommandCaption(8) = "Properties"
    Else
        ReDim CommandCaption(3)
        CommandCaption(0) = "New Folder..."
        CommandCaption(1) = "-"
        CommandCaption(2) = "Download Data"
        CommandCaption(3) = "Refresh"
    End If
    GetAvailableCommandCaption = CommandCaption
        
End Function

Public Function GetAvailableCommandName() As String()
    
    Dim CommandName() As String
    If IsItemSelected Then
        ReDim CommandName(6)
        CommandName(0) = "NewFolder"
        CommandName(1) = "-"
        CommandName(2) = "Delete"
        CommandName(3) = "Rename"
        CommandName(4) = "-"
        CommandName(5) = "DownloadData"
        CommandName(6) = "Refresh"
        'CommandName(7) = "-"
        'CommandName(8) = "Properties"
    Else
        ReDim CommandName(3)
        CommandName(0) = "NewFolder"
        CommandName(1) = "-"
        CommandName(2) = "DownloadData"
        CommandName(3) = "Refresh"
    End If
    GetAvailableCommandName = CommandName
        
End Function

Public Sub NewFolder()
    
    Dim frm As frmDlgNewGroup
    Set frm = New frmDlgNewGroup
    With frm
        .ParentGroupID = ""
        .TemplateManager = objTemplateManager
        .Show vbModal
        If Not .IsCancel Then
            Dim objGroup As TemplateGroup
            Set objGroup = New TemplateGroup
            With objGroup
                .GroupName = frm.GroupName
                .IsInternal = True
                .IsPrivate = False
                .ParentGroupID = ""
                .UserID = gstrUserID
            End With
            objTemplateManager.SaveGroup objGroup
            mvarFolders.Add objGroup, objGroup.GroupID
            AddFolderToListView objGroup
        End If
    End With
    
End Sub

Public Sub Delete()

    On Error GoTo ErrorHandler
    
    If vbYes <> MsgBox("Delete this folder?", vbQuestion + vbYesNoCancel, MESSAGE_BOX_CAPTION) Then
        Exit Sub
    End If
    
    objTemplateManager.DeleteGroup mvarFolders(mvarListView.SelectedItem.Key)
    mvarListView.ListItems.Remove mvarListView.SelectedItem.Key
    
    Exit Sub
    
ErrorHandler:
    
    MsgBox Err.Description, vbExclamation, MESSAGE_BOX_CAPTION
    
End Sub

Public Sub Rename()

    mvarListView.StartLabelEdit
    
End Sub

Public Sub DownloadData()

    DownloadTableData DBConnection.SQLConnectionQuery, "QUERY_GROUPS"
    MsgBox "Folder data has been saved in file " & App.Path & "\QUERY_GROUPS.DAT", vbInformation, MESSAGE_BOX_CAPTION
    
End Sub

Public Sub Refresh()
    
    If blnHasColumns And mvarListView.Tag = ITEM_KEY_FOLDER Then
        ColumnWidth = UIHelper.GetListViewColumnWidth(mvarListView)
    ElseIf Not blnHasColumns Or mvarListView.Tag <> ITEM_KEY_FOLDER Then
        With mvarListView
            .ColumnHeaders.Clear
            .ColumnHeaders.Add , , "Name"
        End With
        ColumnWidth = UIHelper.GetListViewColumnWidth(mvarListView)
        blnHasColumns = True
    End If
    SetListViewColumnWidth mvarListView, ColumnWidth
    
    Dim objTemplateManager As TemplateManagerInterface
    Set objTemplateManager = mvarQueryExport.GetTemplateManager()
    Set mvarFolders = objTemplateManager.GetRootContents()
    mvarListView.ListItems.Clear
    Dim obj As Object
    For Each obj In mvarFolders
        If TypeOf obj Is TemplateGroup Then
            AddFolderToListView obj
        End If
    Next obj
    mvarListView.Tag = ITEM_KEY_FOLDER
    Set objTemplateManager = Nothing
    
End Sub

Private Sub AddFolderToListView(ByRef Group As TemplateGroup)
        
    Dim objItem As ListItem
    Set objItem = mvarListView.ListItems.Add(, Group.GroupID, Group.GroupName, , ICON_KEY_FOLDER)
    objItem.Tag = ITEM_KEY_FOLDER
    
End Sub

Public Sub Properties()
    
'    Dim frm As frmDlgProperty
'    Set frm = New frmDlgProperty
'    With frm
'        .SelectedItem = mvarFolders(mvarListView.SelectedItem.Key)
'        .TemplateManager = objTemplateManager
'        .Show vbModal
'        If Not .IsCancel Then
'            'UpdateTemplateToListView mvarTemplates(mvarListView.SelectedItem.Key)
'        End If
'    End With
    
End Sub

Private Function IsItemSelected() As Boolean
            
    IsItemSelected = False
    If mvarListView.SelectedItem Is Nothing Then
        Exit Function
    End If
    
    IsItemSelected = mvarListView.SelectedItem.Selected
    
End Function

Private Sub Class_Terminate()
    
    Set objTemplateManager = Nothing
    
End Sub

Private Sub mvarListView_AfterLabelEdit(Cancel As Integer, NewString As String)
    
    If mvarListView.Tag <> ITEM_KEY_FOLDER Then
        Exit Sub
    End If
        
    If Trim$(NewString) = "" Then
        Cancel = 1
        MsgBox "Folder name could not be empty.", vbExclamation, MESSAGE_BOX_CAPTION
        Exit Sub
    End If
    mvarFolders(mvarListView.SelectedItem.Key).GroupName = NewString
    objTemplateManager.SaveGroup mvarFolders(mvarListView.SelectedItem.Key)
    
End Sub

