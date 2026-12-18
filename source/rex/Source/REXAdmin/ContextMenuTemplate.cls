VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ContextMenuTemplate"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private mvarLinks As Collection
Private WithEvents mvarListView As ListView
Attribute mvarListView.VB_VarHelpID = -1
Private mvarTables As Collection
Private mvarTemplates As Collection
Private mvarQueryExport As QueryExport

Private blnHasColumns As Boolean
Private ColumnWidth() As Double
Private objTemplateManager As TemplateManagerInterface

Public Sub Init(ByRef QueryExport As QueryExport, ByRef ListView As ListView, ByRef Templates As Collection, ByRef Links As Collection, ByRef Tables As Collection)
            
    Set mvarQueryExport = QueryExport
    Set mvarListView = ListView
    Set mvarLinks = Links
    Set mvarTables = Tables
    Set mvarTemplates = Templates
    Set objTemplateManager = mvarQueryExport.GetTemplateManager()
    
End Sub

Public Function GetAvailableCommandCaption() As String()
    
    Dim CommandCaption() As String
    If IsItemSelected Then
        ReDim CommandCaption(13)
        CommandCaption(0) = "New Template..."
        CommandCaption(1) = "Design Template..."
        CommandCaption(2) = "Design Template Based on This Template..."
        CommandCaption(3) = "-"
        CommandCaption(4) = "Return All Rows"
        CommandCaption(5) = "Return Top..."
        CommandCaption(6) = "-"
        CommandCaption(7) = "Show XML..."
        CommandCaption(8) = "-"
        CommandCaption(9) = "Delete"
        CommandCaption(10) = "Rename"
        CommandCaption(11) = "-"
        CommandCaption(12) = "Download Data"
        CommandCaption(13) = "Refresh"
        'CommandCaption(14) = "-"
        'CommandCaption(15) = "Properties"
    Else
        ReDim CommandCaption(3)
        CommandCaption(0) = "New Template..."
        CommandCaption(1) = "-"
        CommandCaption(2) = "Download Data"
        CommandCaption(3) = "Refresh"
    End If
    GetAvailableCommandCaption = CommandCaption
        
End Function

Public Function GetAvailableCommandName() As String()
    
    Dim CommandName() As String
    If IsItemSelected Then
        ReDim CommandName(13)
        CommandName(0) = "NewTemplate"
        CommandName(1) = "DesignTemplate"
        CommandName(2) = "DesignTemplateBasedOn"
        CommandName(3) = ""
        CommandName(4) = "ReturnAllRows"
        CommandName(5) = "ReturnTop"
        CommandName(6) = ""
        CommandName(7) = "ShowXML"
        CommandName(8) = ""
        CommandName(9) = "Delete"
        CommandName(10) = "Rename"
        CommandName(11) = ""
        CommandName(12) = "DownloadData"
        CommandName(13) = "Refresh"
        'CommandName(14) = ""
        'CommandName(15) = "Properties"
    Else
        ReDim CommandName(3)
        CommandName(0) = "NewTemplate"
        CommandName(1) = ""
        CommandName(2) = "DownloadData"
        CommandName(3) = "Refresh"
    End If
    
    GetAvailableCommandName = CommandName
        
End Function

Public Sub NewTemplate()
    
    Dim objTemplate As Template
    Set objTemplate = New Template
    ShowTemplateDialog objTemplate, True
    
End Sub

Public Sub DesignTemplate()
    
    Dim objTemplate As Template
    Set objTemplate = objTemplateManager.GetTemplateByID(mvarListView.SelectedItem.Key)
    ShowTemplateDialog objTemplate, False
    
End Sub

Public Sub DesignTemplateBasedOn()
    
    Dim objTemplate As Template
    Set objTemplate = objTemplateManager.GetTemplateByID(mvarListView.SelectedItem.Key)
    ShowTemplateDialog objTemplate, True, True
    
End Sub

Public Sub ReturnAllRows()
    
'    Dim objTemplateManager As TemplateManagerInterface
'    Set objTemplateManager = New TemplateManager
'    Dim objTemplate As Template
'    Set objTemplate = objTemplateManager.GetTemplateByID(mvarListView.SelectedItem.Key)
'    Dim objView As View
'    Set objView = objTemplateManager.LoadView(objTemplate)
'
'    Dim frm As frmPreview
'    Set frm = New frmPreview
'    With frm
'        .Init objView, 0
'        .Show
'    End With
'    Unload frm
'    Set frm = Nothing
'    Set objTemplateManager = Nothing
'    Set objTemplate = Nothing
'    objView.Terminate
'    Set objView = Nothing
    
End Sub

Public Sub ReturnTop()
    
'    Dim strTop As String
'    strTop = InputBox("", "Input Top")
'
'    If Not IsNumeric(strTop) Then
'        Exit Sub
'    End If
    
End Sub

Public Sub ShowXML()
    
    Dim objTemplate As Template
    Set objTemplate = mvarTemplates(mvarListView.SelectedItem.Key)
    
    Dim strFileName As String
    strFileName = App.Path & "\" & objTemplate.CustomName & ".XML"
    objTemplateManager.ExportTemplateToFile objTemplate, App.Path & "\" & objTemplate.CustomName & ".XML"
    On Error Resume Next
    ShellExecute 0&, vbNullString, strFileName, vbNullString, "", SW_SHOWNORMAL
    
End Sub

Public Sub Delete()
    
    On Error GoTo ErrorHandler
    
    If vbYes <> MsgBox("Delete this template?", vbQuestion + vbYesNoCancel, MESSAGE_BOX_CAPTION) Then
        Exit Sub
    End If
    
    objTemplateManager.DeleteTemplate mvarTemplates(mvarListView.SelectedItem.Key)
    mvarListView.ListItems.Remove mvarListView.SelectedItem.Key
    
    Exit Sub
    
ErrorHandler:
    
    MsgBox Err.Description, vbExclamation, MESSAGE_BOX_CAPTION
    
End Sub

Public Sub Rename()
        
    mvarListView.StartLabelEdit
    
End Sub

Public Sub DownloadData()
    
    DownloadTableData DBConnection.SQLConnectionQuery, "QUERY_TEMPLATES"
    MsgBox "Template data has been saved in file " & App.Path & "\QUERY_TEMPLATES.DAT", vbInformation, MESSAGE_BOX_CAPTION
    
End Sub

Public Sub Refresh()
            
    If blnHasColumns And mvarListView.Tag = ITEM_KEY_TEMPLATE Then
        ColumnWidth = UIHelper.GetListViewColumnWidth(mvarListView)
    ElseIf Not blnHasColumns Or mvarListView.Tag <> ITEM_KEY_TEMPLATE Then
        With mvarListView
            .ColumnHeaders.Clear
            .ColumnHeaders.Add , , "Name"
            .ColumnHeaders.Add , , "Description"
            .ColumnHeaders.Add , , "Template Type"
        End With
        ColumnWidth = UIHelper.GetListViewColumnWidth(mvarListView)
        blnHasColumns = True
    End If
    SetListViewColumnWidth mvarListView, ColumnWidth
    
    Set mvarTemplates = GetAllSystemTemplates(mvarQueryExport)
    
    mvarListView.ListItems.Clear
    Dim obj As Object, objTemplate As Template, objItem As ListItem
    For Each obj In mvarTemplates
        If TypeOf obj Is Template Then
            Set objTemplate = obj
            AddTemplateToListView objTemplate
        End If
    Next obj
    
    mvarListView.Tag = ITEM_KEY_TEMPLATE
    
End Sub

Private Sub ShowTemplateDialog(ByRef Template As Template, ByVal AddItem As Boolean, Optional ByVal Copy As Boolean = False)
    
    Dim frmDlg As Form
    If gintDialogTemplateType = 0 Then
        Set frmDlg = New frmDlgTemplate
    ElseIf gintDialogTemplateType = 1 Then
        Set frmDlg = New frmDlgTemplate2
    ElseIf gintDialogTemplateType = 2 Then
        Set frmDlg = New frmDlgTemplate3
    End If
    
    With frmDlg
        .Init mvarQueryExport, mvarTables, mvarLinks, Template, Copy
        .Show vbModal
        If Not .IsCancel Then
            If AddItem Or Copy Then
                mvarTemplates.Add Template, Template.TemplateID
                AddTemplateToListView Template
            Else
                UpdateTemplateToListView Template
            End If
        End If
    End With
    
End Sub

Private Sub AddTemplateToListView(ByRef Template As Template)
    
    Dim objItem As ListItem
    Set objItem = mvarListView.ListItems.Add(, Template.TemplateID, Template.CustomName, , ICON_KEY_TEMPLATE)
    objItem.ListSubItems.Add , , Template.Description
    objItem.ListSubItems.Add , , Template.TemplateType
    objItem.Tag = ITEM_KEY_TEMPLATE
    
End Sub

Private Sub UpdateTemplateToListView(ByRef Template As Template)
    
    Dim objItem As ListItem
    Set objItem = mvarListView.ListItems(Template.TemplateID)
    With objItem
        .Text = Template.CustomName
        .ListSubItems(1).Text = Template.Description
        .ListSubItems(2).Text = Template.TemplateType
    End With
        
End Sub

Private Function IsItemSelected() As Boolean
            
    IsItemSelected = False
    If mvarListView.SelectedItem Is Nothing Then
        Exit Function
    End If
    
    IsItemSelected = mvarListView.SelectedItem.Selected
    
End Function

Public Sub Properties()
    
'    Dim frm As frmDlgProperty
'    Set frm = New frmDlgProperty
'    With frm
'        .SelectedItem = mvarTemplates(mvarListView.SelectedItem.Key)
'        .TemplateManager = objTemplateManager
'        .Show vbModal
'        If Not .IsCancel Then
'            UpdateTemplateToListView mvarTemplates(mvarListView.SelectedItem.Key)
'        End If
'    End With
    
End Sub

Private Sub Class_Terminate()

    Set objTemplateManager = Nothing
    
End Sub

Private Sub mvarListView_AfterLabelEdit(Cancel As Integer, NewString As String)
    
    If mvarListView.Tag <> ITEM_KEY_TEMPLATE Then
        Exit Sub
    End If
    
    If Trim$(NewString) = "" Then
        Cancel = 1
        MsgBox "Template name could not be empty.", vbExclamation, MESSAGE_BOX_CAPTION
        Exit Sub
    End If
    mvarTemplates(mvarListView.SelectedItem.Key).CustomName = NewString
    objTemplateManager.SaveTemplate mvarTemplates(mvarListView.SelectedItem.Key)
    
End Sub

