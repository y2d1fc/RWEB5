VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "QueryExport"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True

'Class          : QueryExport
'Abstract       : Act as invoker to this module
'Author         : Dany Irawan
'Created        : June 15, 2005
'Dependency     : -
'Modifications  :
'

Option Explicit

Private Const ERROR_BASE As Long = 1200000

Public Enum UnitType
    UnitTypeImperial = 0
    UnitTypeMetric = 1
    UnitTypeAPI = 2
    UnitTypeCustom = 3
End Enum

Public Enum DialogMode
    DialogStart = 0     'first shown (all system folder shown)
    DialogOpen = 1      'open template (only my exports and my shared shown)
    DialogSave = 2      'save template (only my exports and my shared shown)
    DialogNew = 3       'new template (only new folder shown)
End Enum

Public Enum FormMode
    FormModeNew
    FormModeOpen
End Enum

Private mvarIsInitialized As Boolean

'Abstract   : Initialization routine for this .dll, should be called before calling any other methods
Public Sub Init( _
    ByVal RWebConnectionString As String, _
    ByVal QueryConnectionString As String, _
    ByVal UserID As String, _
    ByVal UnitSystem As UnitType, _
    Optional ByVal CurrentWell As String _
    )
Attribute Init.VB_Description = "Initialization routine for this component, should be called before calling any other methods"
    
    Const ERROR_SOURCE As String = "QueryExport.Init"
    
    On Error GoTo ErrorHandler
    
    gstrConnectionString = RWebConnectionString
    gstrQueryConnectionString = QueryConnectionString
    gstrUserID = UserID
    genmUnitType = UnitSystem
    
    Dim objUser As User, objUserManager As UserManager
    Set objUserManager = New UserManager
    Set objUser = objUserManager.GetUserByID(UserID)
    Set objUserManager = Nothing
    
    If objUser Is Nothing Then
        Err.Raise vbObjectError + ERROR_BASE + 100, ERROR_SOURCE, "Invalid user ID."
    End If
        
    gstrUserName = objUser.UserName
    gstrUserGroup = objUser.UserGroup
    gstrCurrentWell = CurrentWell
    gblnIsReadOnly = objUser.IsReadOnly
    
    'assign help file
    If Dir(App.Path & "\" & HELP_FILE) <> "" Then
        App.HelpFile = App.Path & "\" & HELP_FILE
    Else
        App.HelpFile = ""
    End If
    
    Set objUser = Nothing
    mvarIsInitialized = True
    
    Exit Sub
    
ErrorHandler:
    
    Err.Raise Err.Number, Err.Source, Err.Description, Err.HelpFile, Err.HelpContext
    
End Sub

'Abstract   : Initialization routine for this .dll, should be called before calling any other methods
Public Sub InitByUserName( _
    ByVal RWebConnectionString As String, _
    ByVal QueryConnectionString As String, _
    ByVal UserName As String, _
    ByVal Password As String, _
    ByVal UnitSystem As UnitType, _
    Optional ByVal CurrentWell As String _
    )
    
    Const ERROR_SOURCE As String = "QueryExport.InitByUserName"
    
    On Error GoTo ErrorHandler
    
    gstrConnectionString = RWebConnectionString
    gstrQueryConnectionString = QueryConnectionString
    
    'validate user
    Dim objUser As User, objUserManager As UserManager
    Set objUserManager = New UserManager
    Set objUser = objUserManager.GetUserByName(UserName, Password)
    If objUser Is Nothing Then
        Err.Raise vbObjectError + ERROR_BASE + 100, ERROR_SOURCE, "Invalid user ID."
    End If
        
    gstrUserID = objUser.UserID
    genmUnitType = UnitSystem
    gstrUserName = objUser.UserName
    gstrUserGroup = objUser.UserGroup
    gstrCurrentWell = CurrentWell
    gblnIsReadOnly = objUser.IsReadOnly
    
    Set objUser = Nothing
    Set objUserManager = Nothing
    
    mvarIsInitialized = True
    
    Exit Sub
    
ErrorHandler:
    
    Err.Raise Err.Number, Err.Source, Err.Description, Err.HelpFile, Err.HelpContext
    
End Sub

'Abstract   : Start query export in template open dialog
Public Sub ShowExport(Optional ByVal DialogMode As DialogMode = DialogNew)
Attribute ShowExport.VB_Description = "Start query export in template open dialog"
    
    Const ERROR_SOURCE = "QueryExport.ShowExportByConnectionString"
    
    On Error GoTo ErrorHandler
    
    If Not mvarIsInitialized Then
        Err.Raise vbObjectError + ERROR_BASE + 400, ERROR_SOURCE, "Query Export has not been initialized."
    End If
                            
    ShowOpenTemplateDialog DialogMode
    
    Exit Sub
    
ErrorHandler:
    
    Err.Raise Err.Number, Err.Source, Err.Description, Err.HelpFile, Err.HelpContext
    
End Sub

Private Sub ShowOpenTemplateDialog(Optional ByVal DialogMode As DialogMode = DialogStart, Optional ContinueToREX As Boolean = True)
    
    Dim frmDialog As frmDlgOpenSave
    Set frmDialog = New frmDlgOpenSave
    
    With frmDialog
        .DialogMode = DialogMode
        .RecordType = RECORD_TYPE
        .Show vbModal
        If Not .IsCancel Then
            Screen.MousePointer = vbHourglass
            Dim objTemplate As Template
            Set objTemplate = frmDialog.Template
            Dim intFormMode As FormMode
            If .SelectedFolderType = NewFolder Then
                intFormMode = FormModeNew
            Else
                intFormMode = FormModeOpen
            End If
            If ContinueToREX Then
              ShowQueryExportForm objTemplate, intFormMode
            End If
            Screen.MousePointer = vbDefault
        End If
    End With
    
    Set frmDialog = Nothing
    
End Sub

Public Function OpenTemplateDialog(Optional ByVal DialogMode As DialogMode = DialogOpen) As Template
    Dim frmDialog As frmDlgOpenSave
    Set frmDialog = New frmDlgOpenSave
    Dim objTemplate As Template
    Set objTemplate = Nothing
    
    With frmDialog
        .DialogMode = DialogMode
        .RecordType = RECORD_TYPE
        .Show vbModal
        If Not .IsCancel Then
           Set objTemplate = frmDialog.Template
        End If
    End With
    
    Set frmDialog = Nothing
    
    Set OpenTemplateDialog = objTemplate
End Function


'Abstract   : Start query export in main form
Public Sub ShowExportByTemplateID(ByVal TemplateID As String)
    
    Const ERROR_SOURCE As String = "QueryExport.ShowExportByTemplateID"
    
    On Error GoTo ErrorHandler
    
    If Not mvarIsInitialized Then
        Err.Raise vbObjectError + ERROR_BASE + 400, ERROR_SOURCE, "Query Export has not been initialized."
    End If
    
    Dim objTemplateManager As TemplateManagerInterface, objTemplate As Template
    Set objTemplateManager = New TemplateManager
    Set objTemplate = objTemplateManager.GetTemplateByID(TemplateID)
    Set objTemplateManager = Nothing
    
    ShowQueryExportForm objTemplate, FormModeOpen
    
    Exit Sub
    
ErrorHandler:
    
    Err.Raise Err.Number, Err.Source, Err.Description, Err.HelpFile, Err.HelpContext
    
End Sub

'Abstract   : Show main form of REX by passing a form
Public Sub ShowExportByCurrentForm(ByVal CurrentForm As Object)
    
    Const ERROR_SOURCE As String = "QueryExport.ShowExportByCurrentForm"
    
    On Error GoTo ErrorHandler
    
    If Not mvarIsInitialized Then
        Err.Raise vbObjectError + ERROR_BASE + 400, ERROR_SOURCE, "Query Export has not been initialized."
    End If
                                
    Dim objTemplate As Template
    Set objTemplate = GetTemplateByName(CurrentForm.Name)
    ShowQueryExportForm objTemplate, FormModeOpen
            
    Exit Sub
    
ErrorHandler:
    
    If Err.Number = vbObjectError + ERROR_BASE + 600 Then   'template could not be found
        MsgBox Err.Description, vbExclamation, MESSAGE_BOX_CAPTION
        ShowOpenTemplateDialog DialogOpen
    Else
        Err.Raise Err.Number, Err.Source, Err.Description, Err.HelpFile, Err.HelpContext
    End If
    
End Sub

Public Sub ShowExportByTemplateName(ByVal TemplateName As String)
    
    Const ERROR_SOURCE As String = "QueryExport.ShowExportByTemplateName"
    
    On Error GoTo ErrorHandler
    
    If Not mvarIsInitialized Then
        Err.Raise vbObjectError + ERROR_BASE + 400, ERROR_SOURCE, "Query Export has not been initialized."
    End If
                                
    Dim objTemplate As Template
    Set objTemplate = GetTemplateByName(TemplateName)
    ShowQueryExportForm objTemplate, FormModeOpen
            
    Exit Sub
    
ErrorHandler:
    
    If Err.Number = vbObjectError + ERROR_BASE + 600 Then   'template could not be found
        MsgBox Err.Description, vbExclamation, MESSAGE_BOX_CAPTION
        ShowOpenTemplateDialog DialogOpen
    Else
        Err.Raise Err.Number, Err.Source, Err.Description, Err.HelpFile, Err.HelpContext
    End If
    
End Sub

Public Function GetDataFromTemplateName(ByVal TemplateName As String) As Object
    
    Const ERROR_SOURCE As String = "QueryExport.GetDataFromTemplateName"
    
    On Error GoTo ErrorHandler
    
    Dim objTemplate As Template
    Set objTemplate = GetTemplateByName(TemplateName)
    
    Dim objTemplateManager As TemplateManagerInterface
    Set objTemplateManager = New TemplateManager
    Dim objView As View
    Set objView = objTemplateManager.LoadView(objTemplate)
    
    Dim SelectedWell(0) As String
    SelectedWell(0) = gstrCurrentWell
    objView.SetWellFilters SelectedWell
    
    Dim objDataLoader As DataLoader
    Set objDataLoader = New DataLoader
    Set GetDataFromTemplateName = objDataLoader.GetDataSet(objView)
        
    Set objTemplate = Nothing
    Set objTemplateManager = Nothing
    objView.Terminate
    Set objView = Nothing
    Set objDataLoader = Nothing
    
    Exit Function
    
ErrorHandler:
    
    Err.Raise Err.Number, Err.Source, Err.Description, Err.HelpFile, Err.HelpContext
    
End Function

Public Sub InsertREXTemplateIntoWord(ByRef WordObject As Object, ByVal Template As Template, ByVal WellID As String)
  Dim objTemplateManager As TemplateManagerInterface
  Set objTemplateManager = New TemplateManager
    
 
  'define export object
  Dim objExport As Export
  Set objExport = New Export
  Dim objFactory As ExportFormatFactory
  Set objFactory = New ExportFormatFactory
  Dim objDataLoader As DataLoader
  Set objDataLoader = New DataLoader
  Dim objFactoryWriter As ExportWriterFactory
  Set objFactoryWriter = New ExportWriterFactory
  
  Dim objView As View
  Set objView = objTemplateManager.LoadView(Template)
  
  If objView.IsByWell Then
    
    Dim strWellFilters() As String
    strWellFilters = objView.GetWellFilters
      
    AddStringToArray strWellFilters, WellID
      
    objView.SetWellFilters strWellFilters
  End If
    
  Dim adr As ADODB.Recordset, lngRecCount As Long
  Set adr = objDataLoader.GetDataSet(objView, , lngRecCount)
    
  With objExport
    .Init adr, objView, objView.IsHeader, objView.IsUnit
        
    'define formatter
    Dim objExporter As ExportFormatInterface
    Set objExporter = objFactory.GetFormatterObject(FORMAT_TAB_DELIMITED)
    .SetExportFormat objExporter
    
    'define writer
    Dim objWriter As New ExportWordWriter
    Set objWriter = objFactoryWriter.GetWriterObject(WRITER_WORD)
    objWriter.DocumentWriter = WordObject
    'set default header row count to 2 for rex template
    objWriter.HeaderRowCount = 2
    
    'objWriter.FileName = txtFileName.Text
    .SetExportWriter objWriter
    
    'do export
    .Export
        
    End With
    
    Set adr = Nothing
        
End Sub

'Abstract   : Export a template to a destination
Public Sub ProcessTemplate(ByVal TemplateName As String)
    Const ERROR_SOURCE As String = "QueryExport.ProcessTemplate"
    
    On Error GoTo ErrorHandler
    
    Dim objTemplate As Template
    Set objTemplate = GetTemplateByName(TemplateName)
    
    ProcessTemplateObject objTemplate
    Exit Sub
    
ErrorHandler:
    
    Err.Raise Err.Number, Err.Source, Err.Description, Err.HelpFile, Err.HelpContext
End Sub

Public Sub ProcessTemplateObject(ByVal Template As Template)
    Dim objTemplateManager As TemplateManagerInterface
    Set objTemplateManager = New TemplateManager
    Dim objView As View
    Set objView = objTemplateManager.LoadView(Template)
    Set objTemplateManager = Nothing
    
    Dim SelectedWell(0) As String
    SelectedWell(0) = gstrCurrentWell
    objView.SetWellFilters SelectedWell
    
    Dim objDataLoader As DataLoader
    Set objDataLoader = New DataLoader
    Dim objData As ADODB.Recordset
    Set objData = objDataLoader.GetDataSet(objView)
    Set objDataLoader = Nothing
    
    Dim objFormatFactory As ExportFormatFactory
    Set objFormatFactory = New ExportFormatFactory
    Dim objFormatter As ExportFormatInterface
    Set objFormatter = objFormatFactory.GetFormatterObject(Template.ExportFormat)
    Set objFormatFactory = Nothing
    
    Dim objWriterFactory As ExportWriterFactory
    Set objWriterFactory = New ExportWriterFactory
    Dim objWriter As ExportWriterInterface
    Set objWriter = objWriterFactory.GetWriterObject(objView.Destination)
    Set objWriterFactory = Nothing
    objWriter.FileName = objView.ExportFileName
    
    Dim objExport As Export
    Set objExport = New Export
    With objExport
        .Init objData, objView, objView.IsHeader, objView.IsUnit
        .SetExportFormat objFormatter
        .SetExportWriter objWriter
        .Export
    End With
    Set objData = Nothing
    Set objFormatter = Nothing
    Set objWriter = Nothing
    Set objExport = Nothing
    objView.Terminate
    Set objView = Nothing
    
    Exit Sub
    
ErrorHandler:
    
    Err.Raise Err.Number, Err.Source, Err.Description, Err.HelpFile, Err.HelpContext
    
End Sub

Private Sub ShowQueryExportForm(ByRef Template As Template, ByVal FormMode As FormMode)
        
    Dim frmExport As frmMain
    Set frmExport = New frmMain
    
    With frmExport
        .FormMode = FormMode
        .Template = Template
        .Show
    End With
    
    Set frmExport = Nothing
    
End Sub

'Abstract   : Return a Template object inside NAMED_TEMPLATE folder from it's name
Private Function GetTemplateByName(ByVal TemplateName As String) As Template
    
    Const ERROR_SOURCE As String = "QueryExport.GetTemplateByName"
    
    Dim objTemplateManager As TemplateManagerInterface
    Set objTemplateManager = New TemplateManager
    Dim objContents As Collection
    Set objContents = objTemplateManager.GetRootContents
    
    If objContents Is Nothing Then
        Err.Raise vbObjectError + ERROR_BASE + 800, ERROR_SOURCE, "Root contents is empty."
    End If
    
    Dim obj As Object, blnFound As Boolean, objGroup As TemplateGroup
    For Each obj In objContents
        If TypeOf obj Is TemplateGroup Then
            Set objGroup = obj
            If objGroup.GroupName = FOLDER_NAME_NAMED_TEMPLATES Then
                blnFound = True
                Exit For
            End If
        End If
    Next obj
            
    If Not blnFound Then
        Err.Raise vbObjectError + ERROR_BASE + 600, ERROR_SOURCE, "Template '" & TemplateName & "' could not be found."
    End If
                
    Set objContents = objTemplateManager.GetTemplateGroupContents(objGroup)
    If objContents Is Nothing Then
        Err.Raise vbObjectError + ERROR_BASE + 600, ERROR_SOURCE, "Template could not be found."
    End If
    Set objTemplateManager = Nothing
        
    Dim objTemplate As Template
    blnFound = False
    For Each obj In objContents
        If TypeOf obj Is Template Then
            Set objTemplate = obj
            If objTemplate.CustomName = TemplateName Then
                blnFound = True
                Exit For
            End If
        End If
    Next obj
    Set objContents = Nothing
    
    If Not blnFound Then
        Err.Raise vbObjectError + ERROR_BASE + 600, ERROR_SOURCE, "Template '" & TemplateName & "' could not be found."
    End If
    
    Set GetTemplateByName = objTemplate
        
End Function

'Abstract   : Return one based array of string of all system templates
Public Function GetSystemTemplates(Optional ByVal FolderName As String) As String()
            
    Const ERROR_SOURCE As String = "QueryExport.GetSystemTemplates"
    
    On Error GoTo ErrorHandler
    
    If Not mvarIsInitialized Then
        Err.Raise vbObjectError + ERROR_BASE + 400, ERROR_SOURCE, "Query Export has not been initialized."
    End If
    
    'get root contents
    Dim objTemplateManager As TemplateManagerInterface
    Set objTemplateManager = New TemplateManager
    Dim objContents As Collection
    Set objContents = objTemplateManager.GetRootContents
    
    If objContents Is Nothing Then
        Err.Raise vbObjectError + ERROR_BASE + 700, ERROR_SOURCE, "Contents could not be found, please contact your software vendor."
    End If
            
    'iterate through root contents and find a folder named new export
    Dim lngMax As Long
    lngMax = objContents.Count
    
    Dim strFolder As String
    strFolder = IIf(FolderName = "", FOLDER_NAME_NEW_EXPORT, FolderName)
    If strFolder = FOLDER_NAME_MY_EXPORT Then
        strFolder = gstrUserName
    End If
    
    Dim i As Long, objGroup As TemplateGroup
    For i = 1 To lngMax
        If TypeOf objContents.Item(i) Is TemplateGroup Then
            Set objGroup = objContents.Item(i)
            If objGroup.GroupName = strFolder Then
                Exit For
            End If
        End If
    Next i
    
    'get all template's names inside selected folder and store them in array
    If i <= lngMax Then
        Set objContents = objTemplateManager.GetTemplateGroupContents(objGroup)
        lngMax = objContents.Count
        Dim SystemTemplates() As String, objTemplate As Template
        For i = 1 To lngMax
            If TypeOf objContents.Item(i) Is Template Then
                Set objTemplate = objContents.Item(i)
                ReDim Preserve SystemTemplates(1 To i)
                SystemTemplates(i) = objTemplate.CustomName
            End If
        Next i
    Else
        Err.Raise vbObjectError + ERROR_BASE + 200, ERROR_SOURCE, "Folder could not be found, please contact your software vendor."
    End If
    Set objTemplateManager = Nothing
    
    GetSystemTemplates = SystemTemplates
    
    Exit Function
    
ErrorHandler:
    
    Err.Raise Err.Number, Err.Source, Err.Description, Err.HelpFile, Err.HelpContext
    
End Function

'Abstract   : Return DataLoader object
Public Function GetDataLoader() As DataLoader
    
    Const ERROR_SOURCE As String = "QueryExport.GetDataLoader"
    
    On Error GoTo ErrorHandler
    
    If Not mvarIsInitialized Then
        Err.Raise vbObjectError + ERROR_BASE + 400, ERROR_SOURCE, "Query Export has not been initialized."
    End If
    
    Set GetDataLoader = New DataLoader
    
    Exit Function
    
ErrorHandler:
    
    Err.Raise Err.Number, Err.Source, Err.Description, Err.HelpFile, Err.HelpContext
    
End Function

'Abstract   : Return TemplateManager object
Public Function GetTemplateManager() As TemplateManagerInterface
    
    Const ERROR_SOURCE As String = "QueryExport.GetTemplateManager"
    
    On Error GoTo ErrorHandler
    
    If Not mvarIsInitialized Then
        Err.Raise vbObjectError + ERROR_BASE + 400, ERROR_SOURCE, "Query Export has not been initialized."
    End If
    
    Set GetTemplateManager = New TemplateManager
    
    Exit Function
    
ErrorHandler:
    
    Err.Raise Err.Number, Err.Source, Err.Description, Err.HelpFile, Err.HelpContext
    
End Function

'Abstract   : Return ViewTableLinkManager object
Public Function GetViewTableLinkManager() As ViewTableLinkManager
    
    Const ERROR_SOURCE As String = "QueryExport.GetViewTableLinkManager"
    
    On Error GoTo ErrorHandler
    
    If Not mvarIsInitialized Then
        Err.Raise vbObjectError + ERROR_BASE + 400, ERROR_SOURCE, "Query Export has not been initialized."
    End If
    
    Set GetViewTableLinkManager = New ViewTableLinkManager
    
    Exit Function
    
ErrorHandler:
    
    Err.Raise Err.Number, Err.Source, Err.Description, Err.HelpFile, Err.HelpContext
    
End Function

'Abstract   : Return UserManager object
Public Function GetUserManager() As UserManager
    
    Const ERROR_SOURCE As String = "QueryExport.GetUserManager"
    
    On Error GoTo ErrorHandler
    
    If Not mvarIsInitialized Then
        Err.Raise vbObjectError + ERROR_BASE + 400, ERROR_SOURCE, "Query Export has not been initialized."
    End If
    
    Set GetUserManager = New UserManager
    
    Exit Function
    
ErrorHandler:
    
    Err.Raise Err.Number, Err.Source, Err.Description, Err.HelpFile, Err.HelpContext
    
End Function
