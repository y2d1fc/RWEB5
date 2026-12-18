VERSION 5.00
Object = "{0D6234D1-DBA2-11D1-B5DF-0060976089D0}#6.0#0"; "todg6.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmDlgTemplate 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Template Generator Wizard"
   ClientHeight    =   6990
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   11130
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmDlgTemplate.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   6990
   ScaleWidth      =   11130
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.PictureBox picWizard 
      BorderStyle     =   0  'None
      Height          =   5985
      Index           =   3
      Left            =   0
      ScaleHeight     =   5985
      ScaleWidth      =   13125
      TabIndex        =   15
      Top             =   0
      Width           =   13125
      Begin VB.PictureBox picInstruction 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   1035
         Index           =   2
         Left            =   -30
         ScaleHeight     =   1005
         ScaleWidth      =   13470
         TabIndex        =   21
         Top             =   -30
         Width           =   13500
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            Caption         =   "Specify Additional Links"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   6
            Left            =   480
            TabIndex        =   22
            Top             =   180
            Width           =   2685
         End
      End
      Begin TrueOleDBGrid60.TDBGrid tdgAddLink 
         Height          =   2175
         Left            =   210
         OleObjectBlob   =   "frmDlgTemplate.frx":000C
         TabIndex        =   25
         Top             =   3390
         Width           =   10725
      End
      Begin TrueOleDBGrid60.TDBGrid tdgExistingLink 
         Height          =   2025
         Left            =   210
         OleObjectBlob   =   "frmDlgTemplate.frx":44E7
         TabIndex        =   42
         Top             =   1260
         Width           =   10725
      End
   End
   Begin VB.PictureBox picWizard 
      BorderStyle     =   0  'None
      Height          =   5985
      Index           =   0
      Left            =   0
      ScaleHeight     =   5985
      ScaleWidth      =   13125
      TabIndex        =   6
      Top             =   0
      Width           =   13125
      Begin VB.PictureBox picInstruction 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   1035
         Index           =   0
         Left            =   -30
         ScaleHeight     =   1005
         ScaleWidth      =   13470
         TabIndex        =   17
         Top             =   -30
         Width           =   13500
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            Caption         =   "Specify Template Information"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   4
            Left            =   480
            TabIndex        =   18
            Top             =   180
            Width           =   2985
         End
      End
      Begin VB.CheckBox chkIsInternal 
         Caption         =   "Internal"
         Enabled         =   0   'False
         Height          =   255
         Left            =   8130
         TabIndex        =   3
         Top             =   4650
         Value           =   1  'Checked
         Width           =   1065
      End
      Begin VB.TextBox txtTemplateName 
         Height          =   315
         Left            =   3120
         TabIndex        =   0
         Top             =   1500
         Width           =   6075
      End
      Begin VB.TextBox txtBaseType 
         Height          =   315
         Left            =   3120
         TabIndex        =   2
         Top             =   4230
         Width           =   6075
      End
      Begin VB.TextBox txtDescription 
         Height          =   2265
         Left            =   3120
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   1
         Top             =   1890
         Width           =   6075
      End
      Begin VB.Label Label1 
         Caption         =   "Template Type:"
         Height          =   255
         Index           =   1
         Left            =   810
         TabIndex        =   9
         Top             =   4290
         Width           =   2115
      End
      Begin VB.Label Label1 
         Caption         =   "Description:"
         Height          =   255
         Index           =   0
         Left            =   810
         TabIndex        =   8
         Top             =   1950
         Width           =   2115
      End
      Begin VB.Label Label1 
         Caption         =   "Template Name:"
         Height          =   255
         Index           =   2
         Left            =   810
         TabIndex        =   7
         Top             =   1560
         Width           =   2115
      End
   End
   Begin MSComDlg.CommonDialog cdgFileName 
      Left            =   0
      Top             =   0
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.PictureBox picWizard 
      BorderStyle     =   0  'None
      Height          =   5985
      Index           =   4
      Left            =   -30
      ScaleHeight     =   5985
      ScaleWidth      =   13125
      TabIndex        =   16
      Top             =   -30
      Width           =   13125
      Begin VB.Frame fraOptions 
         Caption         =   "Options"
         Height          =   1605
         Left            =   480
         TabIndex        =   33
         Top             =   2460
         Width           =   10035
         Begin VB.CheckBox chkOpenFile 
            Caption         =   "&Open the File on Completion"
            Height          =   255
            Left            =   510
            TabIndex        =   36
            Top             =   1080
            Value           =   1  'Checked
            Width           =   2805
         End
         Begin VB.CheckBox chkShowUnit 
            Caption         =   "Include Units Line"
            Height          =   255
            Left            =   510
            TabIndex        =   35
            Top             =   720
            Value           =   1  'Checked
            Width           =   1815
         End
         Begin VB.CheckBox chkShowHeader 
            Caption         =   "Include Header Line"
            Height          =   255
            Left            =   510
            TabIndex        =   34
            Top             =   360
            Value           =   1  'Checked
            Width           =   1815
         End
      End
      Begin VB.Frame fraFileName 
         Caption         =   "File Name"
         Height          =   975
         Left            =   480
         TabIndex        =   30
         Top             =   4170
         Width           =   10035
         Begin VB.CommandButton cmdFileName 
            Caption         =   "..."
            Height          =   315
            Left            =   9450
            TabIndex        =   32
            Top             =   360
            Width           =   345
         End
         Begin VB.TextBox txtFileName 
            Height          =   315
            Left            =   180
            TabIndex        =   31
            Top             =   360
            Width           =   9255
         End
      End
      Begin VB.ComboBox cboDestination 
         Height          =   315
         Left            =   1680
         Style           =   2  'Dropdown List
         TabIndex        =   27
         Top             =   1380
         Width           =   3465
      End
      Begin VB.ComboBox cboFormat 
         Height          =   315
         Left            =   1680
         Style           =   2  'Dropdown List
         TabIndex        =   26
         Top             =   1740
         Width           =   3465
      End
      Begin VB.PictureBox picInstruction 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   1035
         Index           =   3
         Left            =   -30
         ScaleHeight     =   1005
         ScaleWidth      =   13470
         TabIndex        =   23
         Top             =   -30
         Width           =   13500
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            Caption         =   "Specify Export Options"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   7
            Left            =   480
            TabIndex        =   24
            Top             =   180
            Width           =   2685
         End
      End
      Begin VB.Label Label1 
         Caption         =   "Destination:"
         Height          =   255
         Index           =   9
         Left            =   600
         TabIndex        =   29
         Top             =   1440
         Width           =   945
      End
      Begin VB.Label Label1 
         Caption         =   "Format:"
         Height          =   255
         Index           =   8
         Left            =   600
         TabIndex        =   28
         Top             =   1800
         Width           =   1215
      End
   End
   Begin VB.PictureBox picWizard 
      BorderStyle     =   0  'None
      Height          =   5985
      Index           =   2
      Left            =   0
      ScaleHeight     =   5985
      ScaleWidth      =   13125
      TabIndex        =   37
      Top             =   0
      Width           =   13125
      Begin VB.PictureBox picInstruction 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   1035
         Index           =   4
         Left            =   -30
         ScaleHeight     =   1005
         ScaleWidth      =   13470
         TabIndex        =   40
         Top             =   -30
         Width           =   13500
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            Caption         =   "Specify Columns"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   3
            Left            =   480
            TabIndex        =   41
            Top             =   180
            Width           =   2685
         End
      End
      Begin MSComctlLib.TreeView tvwColumns 
         Height          =   4485
         Left            =   210
         TabIndex        =   38
         Top             =   1260
         Width           =   3615
         _ExtentX        =   6376
         _ExtentY        =   7911
         _Version        =   393217
         Indentation     =   706
         LabelEdit       =   1
         LineStyle       =   1
         Style           =   7
         BorderStyle     =   1
         Appearance      =   1
      End
      Begin MSComctlLib.ListView lvwSelectedColumn 
         Height          =   4485
         Left            =   3870
         TabIndex        =   39
         Top             =   1260
         Width           =   7035
         _ExtentX        =   12409
         _ExtentY        =   7911
         View            =   3
         LabelEdit       =   1
         LabelWrap       =   -1  'True
         HideSelection   =   0   'False
         FullRowSelect   =   -1  'True
         _Version        =   393217
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         BorderStyle     =   1
         Appearance      =   1
         NumItems        =   0
      End
   End
   Begin VB.PictureBox picWizard 
      BorderStyle     =   0  'None
      Height          =   5985
      Index           =   1
      Left            =   0
      ScaleHeight     =   5985
      ScaleWidth      =   13125
      TabIndex        =   10
      Top             =   0
      Width           =   13125
      Begin VB.CommandButton cmdAddTable 
         Caption         =   "Add &Table..."
         Height          =   375
         Left            =   9480
         MaskColor       =   &H0000FF00&
         TabIndex        =   13
         ToolTipText     =   "Move column down"
         Top             =   5430
         UseMaskColor    =   -1  'True
         Width           =   1395
      End
      Begin VB.PictureBox picInstruction 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   1035
         Index           =   1
         Left            =   -30
         ScaleHeight     =   1005
         ScaleWidth      =   13470
         TabIndex        =   19
         Top             =   -30
         Width           =   13500
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            Caption         =   "Specify Table"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   5
            Left            =   480
            TabIndex        =   20
            Top             =   180
            Width           =   1605
         End
      End
      Begin VB.CommandButton cmdDeleteTable 
         Caption         =   "x"
         Height          =   285
         Left            =   12750
         MaskColor       =   &H0000FF00&
         Style           =   1  'Graphical
         TabIndex        =   12
         ToolTipText     =   "Delete Links"
         Top             =   2670
         UseMaskColor    =   -1  'True
         Width           =   285
      End
      Begin TrueOleDBGrid60.TDBGrid tdgTable 
         Height          =   4065
         Left            =   210
         OleObjectBlob   =   "frmDlgTemplate.frx":89C7
         TabIndex        =   11
         Top             =   1260
         Width           =   10665
      End
   End
   Begin VB.CommandButton cmdNext 
      Caption         =   "&Next"
      Height          =   375
      Left            =   7920
      TabIndex        =   14
      Top             =   6480
      Width           =   1215
   End
   Begin VB.CommandButton cmdBack 
      Caption         =   "&Back"
      Enabled         =   0   'False
      Height          =   375
      Left            =   6690
      TabIndex        =   5
      Top             =   6480
      Width           =   1215
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   9660
      TabIndex        =   4
      Top             =   6480
      Width           =   1215
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00808080&
      BorderStyle     =   6  'Inside Solid
      Index           =   1
      X1              =   0
      X2              =   13200
      Y1              =   6330
      Y2              =   6330
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00FFFFFF&
      BorderWidth     =   2
      Index           =   0
      X1              =   15
      X2              =   13200
      Y1              =   6345
      Y2              =   6345
   End
End
Attribute VB_Name = "frmDlgTemplate"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MAX_STEP As Integer = 4

Private intCurrentStep As Integer

Private strSQL As String
Private adrTemplate As ADODB.Recordset
Private objTemplateManager As TemplateManagerInterface

Private mvarTemplate As Template
Private mvarTables As Collection
Private mvarLinks As Collection
Private mvarCopy As Boolean
Private mvarIsCancel As Boolean
Private mvarQueryExport As QueryExport
Private objSelectedTables As Collection
Private objSelectedLinks As Collection
Private objSelectedFields As Collection
Private objAdditionalLinks As Collection
Private objAllLinks As Collection
Private objView As View

Private objCheckedNode As Node

Public Sub Init(ByRef QueryExport As QueryExport, ByRef Tables As Collection, ByRef Links As Collection, ByRef Template As Template, ByVal Copy As Boolean)
    
    Set mvarQueryExport = QueryExport
    Set mvarTables = Tables
    Set mvarLinks = Links
    Set mvarTemplate = Template
    mvarIsCancel = True
    mvarCopy = Copy
    intCurrentStep = -1
            
    Set objTemplateManager = mvarQueryExport.GetTemplateManager()
    
    If mvarTemplate.CustomName = "" Then
        Set objView = New View
        Set objSelectedTables = New Collection
        Set objAdditionalLinks = New Collection
        Set objSelectedFields = New Collection
        Caption = Caption & " - New Template"
    Else
        Set objView = objTemplateManager.LoadView(mvarTemplate)
        Set objSelectedTables = objView.GetViewTables()
        Set objAdditionalLinks = objView.GetAdditionalViewTableLinks()
        Set objSelectedFields = objView.GetViewFields()
        Caption = Caption & " - " & mvarTemplate.CustomName
    End If
    
End Sub

Public Property Get IsCancel() As Boolean
    IsCancel = mvarIsCancel
End Property

Private Sub ShowStep(ByVal Step As Integer)
    
    If intCurrentStep = Step Then
        Exit Sub
    End If
    
    Dim i As Integer
    For i = 0 To MAX_STEP
        picWizard(i).Visible = False
    Next i
    picWizard(Step).Visible = True
    RefreshUI Step
    intCurrentStep = Step
    
End Sub

Private Sub RefreshUI(ByVal Step As Integer)
        
    Select Case Step
        Case 0
            txtTemplateName.Text = mvarTemplate.CustomName
            txtDescription.Text = mvarTemplate.Description
            txtBaseType.Text = mvarTemplate.TemplateType
        Case 2
            
            lvwSelectedColumn.ListItems.Clear
            PopulateColumns
            SetViewFields
        Case 3
            PopulateSelectedLinks
        Case 4
            cboDestination.ListIndex = GetComboBoxListIndexByValue(cboDestination, objView.Destination)
            cboFormat.ListIndex = GetComboBoxListIndexByValue(cboFormat, mvarTemplate.ExportFormat)
            If cboFormat.ListIndex = -1 Then
                cboFormat.ListIndex = 0
            End If
            chkShowHeader.Value = IIf(objView.IsHeader, vbChecked, vbUnchecked)
            chkShowUnit.Value = IIf(objView.IsUnit, vbChecked, vbUnchecked)
            txtFileName.Text = objView.ExportFileName
    End Select
    
End Sub

Private Sub cmdAddTable_Click()
    
    Dim frm As frmDlgAddTable
    Set frm = New frmDlgAddTable
    frm.Init mvarTables, objSelectedTables, mvarLinks
    frm.Show vbModal
    If Not frm.IsCancel Then
        Dim objTable As ViewTable
        For Each objTable In frm.SelectedTables
            If Not CollectionLib.IsKeyExist(objSelectedTables, objTable.TableAlias) Then
                objTable.IsWellSelector = IsWellSelector(objTable)
                objSelectedTables.Add objTable, objTable.TableAlias
            End If
        Next objTable
        ClearDataGrid tdgTable
        CollectionOfTableToDataGrid objSelectedTables, tdgTable
    End If
    Unload frm
    Set frm = Nothing
            
End Sub

Private Function IsWellSelector(ByRef Table As ViewTable) As Boolean
    
    IsWellSelector = (Table.SQLTableName = "Well_Table" Or Table.SQLTableName = "Well_Projects" Or Table.SQLTableName = "tblSideTrack")
    
End Function

Private Sub cmdBack_Click()
    
    Dim intPrevStep As Integer
    intPrevStep = intCurrentStep - 1
    ShowStep intPrevStep
    cmdBack.Enabled = (intPrevStep > 0)
    cmdNext.Caption = "&Next"
    
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdDeleteTable_Click()
    
    Dim i As Integer, intMax As Integer
    intMax = tdgTable.SelBookmarks.Count
    
    If intMax = 0 Then
        Exit Sub
    End If
    
    Dim intRow As Integer
    For i = (intMax - 1) To 0 Step -1
        intRow = tdgTable.SelBookmarks(i)
        objSelectedTables.Remove intRow + 1
    Next i
                
    ClearDataGrid tdgTable
    CollectionOfTableToDataGrid objSelectedTables, tdgTable
    
    If intRow > 0 Then
       ' tdgTable.Row = intRow - 1
    End If
    
End Sub

Private Sub cmdDown_Click()
    MoveTableGridRow 1
End Sub

Private Sub cmdFirst_Click()
    
    Dim intCount As Integer
    intCount = tdgTable.SelBookmarks.Count
    
    If intCount = 0 Then
        MsgBox "Please select one or more row(s) to move.", vbExclamation, MESSAGE_BOX_CAPTION
        Exit Sub
    End If
    
    MoveTableGridRow -CInt(tdgTable.SelBookmarks(0))
    
End Sub

Private Sub CreatePredefinedTemplateGroups()
    
    Dim objTemplateGroup As TemplateGroup
    
    Set objTemplateGroup = GetTemplateGroup(FOLDER_NAME_NEW_EXPORT)
    objTemplateManager.SaveGroup objTemplateGroup
    Set objTemplateGroup = GetTemplateGroup(FOLDER_NAME_SHARED_FOLDER)
    objTemplateManager.SaveGroup objTemplateGroup
    
End Sub

Private Function GetTemplateGroup(ByVal TemplateName As String) As TemplateGroup

    Dim objTemplateGroup As TemplateGroup
    Set objTemplateGroup = New TemplateGroup
    
    With objTemplateGroup
        .GroupName = TemplateName
        .IsInternal = True
        .IsPrivate = False
        .UserID = gstrUserID
    End With
    
    Set GetTemplateGroup = objTemplateGroup
    
End Function

Private Sub cmdLast_Click()
    
    'move last
    
End Sub

Private Sub cmdUp_Click()

    MoveTableGridRow -1
    
End Sub

Private Sub cmdFileName_Click()

    On Error GoTo ErrorHandler
    
    'define formatter
    Dim objFactory As ExportFormatFactory
    Set objFactory = New ExportFormatFactory
    Dim objExporter As ExportFormatInterface
    Set objExporter = objFactory.GetFormatterObject(cboFormat.Text)
    
    'define dialog filter
    cdgFileName.FileName = Trim$(txtFileName.Text)
    cdgFileName.Filter = "Recommended extension (" & objExporter.RecommendedExtension & ")|" & objExporter.RecommendedExtension
    If objExporter.RecommendedExtension <> "*.txt" Then
        cdgFileName.Filter = cdgFileName.Filter & "|Text Files (*.txt)|*.txt"
    End If
    cdgFileName.Filter = cdgFileName.Filter & "|All Files (*.*)|*.*"
    cdgFileName.ShowSave
                
    If Trim$(cdgFileName.FileName) <> "" Then
        txtFileName.Text = cdgFileName.FileName
    End If
    txtFileName.SetFocus
    
    Set objExporter = Nothing
    
    Exit Sub

ErrorHandler:
    
    MsgBox Err.Description, vbExclamation, MESSAGE_BOX_CAPTION
    
End Sub

Private Sub cmdNext_Click()
    
    If Not IsValidStep() Then
        Exit Sub
    End If
    UIToObject
    
    If intCurrentStep < MAX_STEP Then
        Dim intNextStep As Integer
        intNextStep = intCurrentStep + 1
        ShowStep intNextStep
        cmdNext.Caption = IIf(intNextStep = MAX_STEP, "&Finish", "&Next")
        cmdBack.Enabled = True
    Else
        GenerateTemplate
        mvarIsCancel = False
    End If
    
End Sub

Private Function IsValidStep() As Boolean
                    
    IsValidStep = False
    
    Select Case intCurrentStep
        Case 0
            If Trim$(txtTemplateName.Text) = "" Then
                MsgBox "Please enter template name.", vbExclamation, MESSAGE_BOX_CAPTION
                txtTemplateName.SetFocus
                Exit Function
            End If
            If Trim$(txtBaseType.Text) = "" Then
                MsgBox "Please enter base type.", vbExclamation, MESSAGE_BOX_CAPTION
                txtBaseType.SetFocus
                Exit Function
            End If
        Case 1
            If objSelectedTables Is Nothing Then
                MsgBox "Please select tables for this template.", vbExclamation, MESSAGE_BOX_CAPTION
                cmdAddTable.SetFocus
                Exit Function
            End If
            If objSelectedTables.Count = 0 Then
                MsgBox "Please select tables for this template.", vbExclamation, MESSAGE_BOX_CAPTION
                cmdAddTable.SetFocus
                Exit Function
            End If
    End Select
        
    IsValidStep = True
    
End Function

Private Sub GenerateTemplate()

    On Error GoTo ErrorHandler
        
    If Not IsTableExist(SQLConnectionQuery, "QUERY_GROUPS") Then
        ExecuteFile SQLConnectionQuery, "QUERY_GROUPS.SQL"
        CreatePredefinedTemplateGroups
    End If
    
    Dim strNewTemplateID As String
    strNewTemplateID = GetNewTemplateID
            
    If strNewTemplateID = "" Then
        Dim objTemplateGroup As TemplateGroup
        Set objTemplateGroup = GetTemplateGroup(FOLDER_NAME_NEW_EXPORT)
        objTemplateManager.SaveGroup objTemplateGroup
        strNewTemplateID = GetNewTemplateID
    End If
                
    If Not IsTableExist(SQLConnectionQuery, "QUERY_TEMPLATES") Then
        ExecuteFile SQLConnectionQuery, "QUERY_TEMPLATES.SQL"
    End If
    
    With mvarTemplate
        .GroupID = strNewTemplateID
        .IsPrivate = False
        .RecordType = RECORD_TYPE
        .CreatedBy = gstrUserID
        .CreatedDate = Date
        .ModifiedBy = gstrUserID
        .ModifiedDate = Date
    End With
    
    If mvarCopy Then
        mvarTemplate.TemplateID = ""
    End If
    Debug.Assert Not objTemplateManager Is Nothing
    Set objView.TemplateSource = mvarTemplate
    objTemplateManager.SaveView objView, mvarTemplate
    objTemplateManager.SaveTemplate mvarTemplate
    
    MsgBox "Template was saved.", vbInformation, MESSAGE_BOX_CAPTION
    Unload Me
    
    Exit Sub

ErrorHandler:
    
    MsgBox Err.Description, vbExclamation, MESSAGE_BOX_CAPTION
    
End Sub

Private Sub UIToObject()
    
    Dim intMax As Integer, objArr As XArrayDB
    Dim objLink As ViewTableLink, i As Integer
        
    Select Case intCurrentStep
        Case 0
            With mvarTemplate
                .CustomName = Trim$(txtTemplateName.Text)
                .Description = Trim$(txtDescription.Text)
                .TemplateType = Trim$(txtBaseType.Text)
                .BaseTypeID = Trim$(txtBaseType.Text)
            End With
        Case 1
            Dim objOldView As View
            Set objOldView = objView
            Set objView = New View
            With objView
                .Destination = objOldView.Destination
                .ExportFileName = objOldView.ExportFileName
                .IsHeader = objOldView.IsHeader
                .IsUnit = objOldView.IsUnit
                .Init objSelectedTables
            End With
            
        Case 2  'columns
            objView.SetViewFields objSelectedFields
        Case 3
            Set objArr = tdgAddLink.Array
            intMax = objArr.UpperBound(1)
            Set objAdditionalLinks = New Collection
            For i = 0 To intMax
                Set objLink = New ViewTableLink
                With objLink
                    .PrimaryTable = objSelectedTables(objArr.Value(i, 0))
                    .PrimaryField = CStr(objArr.Value(i, 1))
                    .PrimaryOuter = CBool(objArr.Value(i, 2))
                   .ForeignTable = objSelectedTables(objArr.Value(i, 3))
                    .ForeignField = CStr(objArr.Value(i, 4))
                    .ForeignOuter = CBool(objArr.Value(i, 5))
                End With
                objAdditionalLinks.Add objLink ', objLink.LinkID
            Next i
            Set objArr = Nothing
            objView.SetAdditionalViewTableLinks objAdditionalLinks
        Case 4
            mvarTemplate.ExportFormat = Trim$(cboFormat.Text)
            With objView
                .Destination = Trim$(cboDestination.Text)
                .IsHeader = (chkShowHeader.Value = vbChecked)
                .IsUnit = (chkShowUnit.Value = vbChecked)
                .ExportFileName = Trim$(txtFileName.Text)
            End With
    End Select
            
End Sub

Private Sub Form_Load()
    
    ConstructDataGrid
    MakeListViewColumn
    SetTreeViewStyle tvwColumns
    PopulateExportFormat
    PopulateDestination
    
    CollectionOfTableToDataGrid objSelectedTables, tdgTable
    CollectionOfLinkToDataGrid objAdditionalLinks, tdgAddLink
    ShowStep 0
    
End Sub

Private Sub ConstructDataGrid()
    
    With tdgAddLink
        .Columns(2).ValueItems.Presentation = dbgCheckBox
        .Columns(2).Alignment = dbgCenter
        .Columns(5).ValueItems.Presentation = dbgCheckBox
        .Columns(5).Alignment = dbgCenter
    End With
    
End Sub

Private Sub PopulateExportFormat()

    Dim objFactory As ExportFormatFactory
    Set objFactory = New ExportFormatFactory
    ArrayOfStringToComboBox objFactory.GetAllFormats, cboFormat
    Set objFactory = Nothing
    cboFormat.ListIndex = 0
    
End Sub

Private Sub PopulateDestination()
            
    Dim objFactoryWriter As ExportWriterFactory
    Set objFactoryWriter = New ExportWriterFactory
    ArrayOfStringToComboBox objFactoryWriter.GetAllWriters, cboDestination
    Set objFactoryWriter = Nothing
    
End Sub

Private Sub MoveTableGridRow(ByVal Offset As Integer)
    
    Dim intCount As Integer
    intCount = tdgTable.SelBookmarks.Count
    
    If intCount = 0 Then
        MsgBox "Please select one or more row(s) to move.", vbExclamation, MESSAGE_BOX_CAPTION
        Exit Sub
    End If
                                
    If Offset = -1 Then
        If tdgTable.SelBookmarks(0) = 0 Then
            Exit Sub
        End If
    End If
    
    Dim objArr As XArrayDB
    Set objArr = tdgTable.Array
    
    If Offset = 1 Then
        If tdgTable.SelBookmarks(intCount - 1) = objArr.UpperBound(1) Then
            Exit Sub
        End If
    End If
            
    Dim objBookmarks As Collection
    Set objBookmarks = New Collection
    
    Dim i As Integer, j As Integer
    Dim intTo As Integer, intFrom As Integer, varTemp As Variant
    For i = 0 To intCount - 1
                                                                                    
        If Offset < 0 Then
            intFrom = CInt(tdgTable.SelBookmarks(i))
            intTo = intFrom + Offset
            objArr.InsertRows intTo
            'intFrom = intFrom + 1
        Else
            intFrom = CInt(tdgTable.SelBookmarks(intCount - 1 - i))
            intTo = intFrom + Offset
            objArr.InsertRows intTo + 1
            'intTo = intTo + 1
        End If
                        
        For j = 0 To tdgTable.Columns.Count - 1
            If Offset < 0 Then
                objArr.Value(intTo, j) = objArr.Value(intFrom + 1, j)
            Else
                objArr.Value(intTo + 1, j) = objArr.Value(intFrom, j)
            End If
        Next j
        
        If Offset < 0 Then
            objArr.DeleteRows intFrom + 1
        Else
            objArr.DeleteRows intFrom
        End If
        
        objBookmarks.Add intTo
                
    Next i
            
    tdgTable.Array = objArr
    tdgTable.ReBind
    
    For i = 1 To intCount
        If Offset < 0 Then
            tdgTable.SelBookmarks.Add objBookmarks(i)
        Else
            tdgTable.SelBookmarks.Add objBookmarks(intCount + 1 - i)
        End If
    Next i
        
End Sub

Private Sub Form_Unload(Cancel As Integer)
        
    Set objTemplateManager = Nothing
    If Not objView Is Nothing Then
        objView.Terminate
        Set objView = Nothing
    End If
    
End Sub

Private Sub tdgAddLink_BeforeInsert(Cancel As Integer)
    '
End Sub

Private Sub tdgAddLink_BeforeUpdate(Cancel As Integer)

    If Trim(tdgAddLink.Columns(0).Value) = "" _
        Or Trim(tdgAddLink.Columns(1).Value) = "" _
        Or Trim(tdgAddLink.Columns(3).Value) = "" _
        Or Trim(tdgAddLink.Columns(4).Value) = "" Then
        'MsgBox "Please enter all required data.", vbExclamation, MESSAGE_BOX_CAPTION
        Cancel = 1
        
    End If
    
End Sub

Private Sub tdgAddLink_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
    
    Dim Item As ValueItem
    Select Case tdgAddLink.col
        
        Case 0, 3
            SetCellWithButton tdgAddLink.Columns(tdgAddLink.col)
            tdgAddLink.Columns(tdgAddLink.col).ValueItems.Clear
            Dim obj As ViewTable
            For Each obj In objSelectedTables
                Set Item = GetValueItem(obj.TableAlias, obj.TableAlias)
                tdgAddLink.Columns(tdgAddLink.col).ValueItems.Add Item
            Next
        Case 1, 4
            Dim intIndexForTable As Integer
            intIndexForTable = tdgAddLink.col - 1
            Dim strTableAlias As String
            strTableAlias = Trim$(tdgAddLink.Columns(intIndexForTable).Value & "")
            Dim adrFields As ADODB.Recordset
            Set adrFields = GetExistingFieldNames(SQLConnectionQuery, strTableAlias)
            
            SetCellWithButton tdgAddLink.Columns(tdgAddLink.col)
            Do While Not adrFields.EOF
                Set Item = GetValueItem(adrFields("FIELD_NAME"), adrFields("FIELD_NAME"))
                tdgAddLink.Columns(tdgAddLink.col).ValueItems.Add Item
                adrFields.MoveNext
            Loop
            
            adrFields.Close
            Set adrFields = Nothing
            
    End Select
    
End Sub

Private Sub SetCellWithButton(ByRef Column As TrueOleDBGrid60.Column)
    
    If Column Is Nothing Then
        Exit Sub
    End If
    
    With Column
        .Button = True
        .ValueItems.Clear
        .ValueItems.Presentation = 2
        .ValueItems.Validate = True
        .Locked = False
    End With
    
End Sub

Public Function GetValueItem(ByVal Value As Variant, DisplayValue As Variant) As ValueItem
    
    Dim objItem As ValueItem
    Set objItem = New ValueItem
    
    With objItem
        .Value = Value
        .DisplayValue = DisplayValue
    End With
    
    Set GetValueItem = objItem
    
End Function

Private Sub tdgAddLink_SelChange(Cancel As Integer)
    tdgAddLink.SetFocus
End Sub

Private Sub tdgTable_BeforeDelete(Cancel As Integer)
    
    Dim intMax As Integer, i As Integer
    intMax = tdgTable.SelBookmarks.Count
    
    If intMax = 0 Then
        Exit Sub
    End If
    
    Dim objArr As XArrayDB
    Set objArr = tdgTable.Array
    
    For i = intMax - 1 To 0 Step -1
        objSelectedTables.Remove objArr.Value(tdgTable.SelBookmarks(i), 0)
    Next i
    
    Set objArr = Nothing
    
End Sub

Private Sub tdgTable_SelChange(Cancel As Integer)
    tdgTable.SetFocus
End Sub

Private Sub PopulateSelectedLinks()
    
    Dim objSelectedLinks As Collection
    Set objSelectedLinks = New Collection
           
    Dim objTable As ViewTable, objLink As ViewTableLink, intCounter As Integer
    For Each objLink In mvarLinks
        intCounter = 0
        For Each objTable In objSelectedTables
            If objTable.TableAlias = objLink.PrimaryTable.TableAlias Then
                intCounter = intCounter + 1
            ElseIf objTable.TableAlias = objLink.ForeignTable.TableAlias Then
                intCounter = intCounter + 1
            End If
        Next objTable
        If intCounter > 1 Then
            objSelectedLinks.Add objLink
        End If
    Next objLink
        
    ClearDataGrid tdgExistingLink
    CollectionOfLinkToDataGrid objSelectedLinks, tdgExistingLink
    
End Sub

'Abstract   : Populate tree view for column selector
Private Sub PopulateColumns()
        
    Dim objTable As ViewTable, objNode As Node
    Dim objFields As Collection, objField As ViewTableField
    
    Dim strNodeKey As String, blnShowNode As Boolean
    tvwColumns.Nodes.Clear
    
    Dim objSelectedtableselectors As Collection, objSelectedtableselector As ViewTable
    Set objSelectedtableselectors = New Collection
    
    Dim strArrayGroup() As String
    
    Dim objAllFields As Collection
    Set objAllFields = New Collection
    
    For Each objTable In objSelectedTables
                       
        Dim i As Integer, intMax As Integer, strParentKey As String, j As Integer
        Set objFields = objTable.GetViewTableFields
        
        For Each objField In objFields
            intMax = objAllFields.Count
            If objAllFields.Count > 0 Then
                
                For i = 1 To intMax
                    
                    'If objAllFields(i).Table.TableAlias > objField.Table.TableAlias Then
                        If objAllFields(i).FieldGroup > objField.FieldGroup Then
                            objAllFields.Add objField, , i
                            Exit For
                        End If
                    'End If
                    
                Next i
            
                If i > intMax Then
                    objAllFields.Add objField
                End If
            Else
                objAllFields.Add objField
            End If
            
        Next objField
        
    Next objTable
    
    For Each objField In objAllFields
                
        With objField
            
            If Trim$(.FieldGroup) <> "" Then
                strArrayGroup = Split(.FieldGroup, "/")
                intMax = UBound(strArrayGroup)
                
                For i = 0 To intMax
                    
                    strParentKey = ""
                    For j = 0 To i - 1
                        strParentKey = strParentKey & strArrayGroup(j)
                    Next j
                    
                    If GetTreeViewNodeByKey(tvwColumns, strParentKey & strArrayGroup(i)) Is Nothing Then
                        If i = 0 Then
                            Set objNode = tvwColumns.Nodes.Add(, , strParentKey & strArrayGroup(i), strArrayGroup(i))
                        Else
                            Set objNode = tvwColumns.Nodes.Add(strParentKey, tvwChild, strParentKey & strArrayGroup(i), strArrayGroup(i))
                        End If
                    End If
                    
                Next i
                
                '20040923
                'strNodeKey = .Table.SQLTableName + "-" + .SQLFieldName
                strNodeKey = .Table.TableAlias + "-" + .SQLFieldName
                Set objNode = tvwColumns.Nodes.Add(strParentKey & strArrayGroup(intMax), tvwChild, strNodeKey, .FieldAlias)
            End If
        End With
        
    Next objField
    
    Set objAllFields = Nothing
    Set objFields = Nothing
        
End Sub

Private Sub SetTreeViewStyle(ByRef TreeView As TreeView)
    
    Dim lngStyle As Long, lngResult As Long
    lngStyle = GetWindowLong(TreeView.hwnd, GWL_STYLE)
    lngResult = SetWindowLong(TreeView.hwnd, GWL_STYLE, lngStyle Or TVS_CHECKBOXES)
    
End Sub

Private Sub tvwColumns_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
    
    Dim tvhti As TVHITTESTINFO

    If (Button = vbLeftButton) Then
        ' determine if the mouse pointer is being depressed over the Node's
        ' checkbox (assumes that the Form's ScaleMode is set to vbTwips).
        tvhti.pt.x = x / Screen.TwipsPerPixelX
        tvhti.pt.y = y / Screen.TwipsPerPixelY
        If (SendMessage(tvwColumns.hwnd, TVM_HITTEST, 0, tvhti)) Then
        
            If (tvhti.flags And TVHT_ONITEMSTATEICON) Then
                ' the value of the Node's Checked property will be toggled
                ' *after* this procedure finishes execution.
                Set objCheckedNode = tvwColumns.HitTest(x, y)
            End If
        
        End If   ' TVM_HITTEST
    End If   ' (Button = vbLeftButton)

End Sub

Private Sub tvwColumns_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
    
    On Error GoTo ErrorHandler
    
    If (objCheckedNode Is Nothing) = False Then

      ' You didn't get a NodeCheck event (the variable is still set),
      ' the mouse pointer is *not* over the Node whose checkbox
      ' state has been toggled. Explicitly call the event procedure.
        CheckNode objCheckedNode, objCheckedNode.Checked
        
        Set objCheckedNode = Nothing
        
    End If

    Exit Sub

ErrorHandler:
    
    MsgBox Err.Description, vbExclamation, MESSAGE_BOX_CAPTION
    
End Sub

Private Sub MakeListViewColumn()
    
    With lvwSelectedColumn
        .ColumnHeaders.Clear
        .ColumnHeaders.Add , , "Field Group", 2500
        .ColumnHeaders.Add , , "Column", 2000
        .ColumnHeaders.Add , , "Type", 800
    End With

End Sub

'Abstract   : Check/uncheck one node and all of it's child node
Private Sub CheckNode(ByVal Node As MSComctlLib.Node, ByVal Checked As Boolean)
    
    'check the selected node
    Node.Checked = Checked
    
    'if node contains child nodes, check them also
    If Node.children > 0 Then
        
        Set Node = Node.Child
        CheckNode Node, Checked
                
        While Not Node Is Nothing
            Set Node = Node.Next
            If Not Node Is Nothing Then
                CheckNode Node, Checked
            End If
        Wend
    
    Else
                                        
        UpdateViewFields Node
        
    End If
            
End Sub

Private Sub UpdateViewFields(ByRef Node As MSComctlLib.Node)
                
    'get reference to view table field
    Dim objField As ViewTableField
    Set objField = GetViewTableFieldFromTreeViewNode(Node)
    
    'get key of the node
    Dim strKey() As String
    strKey = Split(Node.Key, "-")
    
    Dim objViewField As ViewField, i As Integer, intMaxCount As Integer
    Dim blnIsExist As Boolean
    
    intMaxCount = objSelectedFields.Count
    
    'if checked and has not been in collection, add node
    If Node.Checked Then   'add to collection
                                                                                                
        For i = 1 To intMaxCount
            '20050923
            'If objViewFields(i).ViewTable.SQLTableName = strKey(0) Then
            If objSelectedFields(i).ViewTable.TableAlias = strKey(0) Then
                If objSelectedFields(i).ViewTableField.SQLFieldName = strKey(1) Then
                    blnIsExist = True
                    Exit For
                End If
            End If
        Next i
        
        If Not blnIsExist Then
        
            Dim objTable As ViewTable
            Set objTable = objSelectedTables(strKey(0))
                    
            Set objViewField = New ViewField
            With objViewField
                .Sequence = objSelectedFields.Count + 1
                .FieldAlias = objField.FieldAlias
                .ViewTableField = objField
                .ViewTable = objTable
            End With
            
            objSelectedFields.Add objViewField ',  CStr(objViewField.Sequence)  ' Node.Key
            
            'add to list
            AddViewFieldToList objViewField
            
        End If
        
    'if exist in collection, remove it
    Else    'remove from collection
        For i = intMaxCount To 1 Step -1
            Set objViewField = objSelectedFields(i)
            If objViewField.ViewTable.TableAlias = strKey(0) Then
                If objViewField.ViewTableField.SQLFieldName = strKey(1) Then
                    objSelectedFields.Remove i
                    lvwSelectedColumn.ListItems.Remove i
                End If
            End If
        Next i
    End If
    
End Sub

Private Function GetViewTableFieldFromTreeViewNode(ByRef Node As MSComctlLib.Node) As ViewTableField
    
    'get key of the node
    Dim strKey() As String
    strKey = Split(Node.Key, "-")
        
    Set GetViewTableFieldFromTreeViewNode = objSelectedTables(strKey(0)).GetViewTableFields(strKey(1))
    
End Function

Private Sub AddViewFieldToList(ByRef ViewField As ViewField)
            
    'Dim strListItemKey As String
    'strListItemKey = ViewField.Table.SQLTableName & "-" & ViewField.SQLFieldName
    
    'If GetListViewItemByKey(lvwSelectedColumn, strListItemKey) Is Nothing Then
                                                                
        Dim Item As ListItem
        Set Item = lvwSelectedColumn.ListItems.Add(, , ViewField.ViewTableField.FieldGroup)
        With Item
            .ListSubItems.Add , , ViewField.FieldAlias
            '.ListSubItems.Add , , GetDataTypeName(ViewField.ViewTableField.DataType)
            .Tag = ViewField.ViewTableField.Sequence
            .EnsureVisible
            .Selected = True
        End With
                
    'End If

End Sub

'Abstract   : Check selected ViewTableField in tree view
Private Sub SetViewFields()
    
    Dim objNode As MSComctlLib.Node
    Dim objViewField As ViewField, strKey As String
    
    For Each objViewField In objSelectedFields
        
        strKey = GetColumnTreeViewKey(objViewField)
        Set objNode = GetTreeViewNodeByKey(tvwColumns, strKey)
        
        If Not objNode Is Nothing Then
            objNode.Checked = True
            If Not objNode.Parent.Expanded Then
                objNode.Parent.Expanded = True
            End If
        End If
        
        AddViewFieldToList objViewField
                    
    Next objViewField
                    
End Sub

Private Function GetColumnTreeViewKey(ByRef ViewField As ViewField) As String
    
    GetColumnTreeViewKey = ViewField.ViewTable.TableAlias & "-" & ViewField.ViewTableField.SQLFieldName
    
End Function
