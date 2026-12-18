VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmDlgTemplate3 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Template Generator Wizard"
   ClientHeight    =   8115
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   12390
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmDlgTemplate3.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   8115
   ScaleWidth      =   12390
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.PictureBox picWizard 
      BorderStyle     =   0  'None
      Height          =   7305
      Index           =   1
      Left            =   0
      ScaleHeight     =   7305
      ScaleWidth      =   12405
      TabIndex        =   5
      Top             =   0
      Width           =   12405
      Begin VB.CommandButton cmdRemoveLookUpTable 
         Height          =   285
         Left            =   6000
         MaskColor       =   &H0000FF00&
         Picture         =   "frmDlgTemplate3.frx":000C
         Style           =   1  'Graphical
         TabIndex        =   57
         Top             =   3900
         UseMaskColor    =   -1  'True
         Width           =   375
      End
      Begin VB.CommandButton cmdAddLookUpTable 
         Height          =   285
         Left            =   6000
         MaskColor       =   &H0000FF00&
         Picture         =   "frmDlgTemplate3.frx":034E
         Style           =   1  'Graphical
         TabIndex        =   52
         Top             =   3540
         UseMaskColor    =   -1  'True
         Width           =   375
      End
      Begin VB.Frame Frame5 
         Caption         =   "Selected Tables"
         Height          =   5745
         Left            =   120
         TabIndex        =   29
         Top             =   1140
         Width           =   5685
         Begin MSComctlLib.ListView lvwAllTables 
            Height          =   5235
            Left            =   150
            TabIndex        =   50
            Top             =   300
            Width           =   5355
            _ExtentX        =   9446
            _ExtentY        =   9234
            View            =   3
            LabelEdit       =   1
            LabelWrap       =   -1  'True
            HideSelection   =   0   'False
            FullRowSelect   =   -1  'True
            GridLines       =   -1  'True
            _Version        =   393217
            ForeColor       =   -2147483640
            BackColor       =   -2147483643
            BorderStyle     =   1
            Appearance      =   1
            NumItems        =   0
         End
      End
      Begin VB.Frame Frame4 
         Caption         =   "Look Up Tables"
         Height          =   5745
         Left            =   6570
         TabIndex        =   27
         Top             =   1140
         Width           =   5685
         Begin VB.CommandButton cmdAddLookUpLink 
            Caption         =   "Add &Link..."
            Height          =   375
            Left            =   4080
            MaskColor       =   &H0000FF00&
            TabIndex        =   28
            ToolTipText     =   "Move column down"
            Top             =   5250
            UseMaskColor    =   -1  'True
            Width           =   1395
         End
         Begin MSComctlLib.ListView lvwLookUpTables 
            Height          =   4935
            Left            =   150
            TabIndex        =   51
            Top             =   300
            Width           =   5355
            _ExtentX        =   9446
            _ExtentY        =   8705
            View            =   3
            LabelEdit       =   1
            LabelWrap       =   -1  'True
            HideSelection   =   0   'False
            FullRowSelect   =   -1  'True
            GridLines       =   -1  'True
            _Version        =   393217
            ForeColor       =   -2147483640
            BackColor       =   -2147483643
            BorderStyle     =   1
            Appearance      =   1
            NumItems        =   0
         End
      End
      Begin VB.PictureBox picInstruction 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   1035
         Index           =   2
         Left            =   -30
         ScaleHeight     =   1005
         ScaleWidth      =   13470
         TabIndex        =   9
         Top             =   -30
         Width           =   13500
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            Caption         =   "Specify Look Up Tables"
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
            TabIndex        =   10
            Top             =   180
            Width           =   2685
         End
      End
   End
   Begin VB.PictureBox picWizard 
      BorderStyle     =   0  'None
      Height          =   7305
      Index           =   3
      Left            =   0
      ScaleHeight     =   7305
      ScaleWidth      =   12405
      TabIndex        =   6
      Top             =   0
      Width           =   12405
      Begin VB.TextBox txtVersionMinor 
         Height          =   315
         Left            =   3630
         MaxLength       =   3
         TabIndex        =   45
         Top             =   5910
         Width           =   555
      End
      Begin VB.TextBox txtVersionMajor 
         Height          =   315
         Left            =   2880
         MaxLength       =   3
         TabIndex        =   44
         Top             =   5910
         Width           =   555
      End
      Begin VB.Frame Frame6 
         BorderStyle     =   0  'None
         Height          =   1065
         Left            =   2850
         TabIndex        =   46
         Top             =   4770
         Width           =   3495
         Begin VB.CheckBox chkShowHeader 
            Caption         =   "Include Header Line"
            Height          =   255
            Left            =   30
            TabIndex        =   41
            Top             =   30
            Value           =   1  'Checked
            Width           =   1815
         End
         Begin VB.CheckBox chkShowUnit 
            Caption         =   "Include Units Line"
            Height          =   255
            Left            =   30
            TabIndex        =   42
            Top             =   390
            Value           =   1  'Checked
            Width           =   1815
         End
         Begin VB.CheckBox chkOpenFile 
            Caption         =   "&Open the File on Completion"
            Height          =   255
            Left            =   30
            TabIndex        =   43
            Top             =   750
            Value           =   1  'Checked
            Width           =   2805
         End
      End
      Begin VB.TextBox txtFileName 
         Height          =   315
         Left            =   2880
         TabIndex        =   39
         Top             =   4380
         Width           =   6825
      End
      Begin VB.CommandButton cmdFileName 
         Caption         =   "..."
         Height          =   315
         Left            =   9720
         TabIndex        =   40
         Top             =   4380
         Width           =   345
      End
      Begin VB.TextBox txtDescription 
         Height          =   1155
         Left            =   2880
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   31
         Top             =   1590
         Width           =   7185
      End
      Begin VB.TextBox txtBaseType 
         Height          =   315
         Left            =   2880
         TabIndex        =   32
         Top             =   2790
         Width           =   7185
      End
      Begin VB.TextBox txtTemplateName 
         Height          =   315
         Left            =   2880
         TabIndex        =   30
         Top             =   1230
         Width           =   7185
      End
      Begin VB.CheckBox chkIsInternal 
         Caption         =   "Internal"
         Enabled         =   0   'False
         Height          =   255
         Left            =   2880
         TabIndex        =   34
         Top             =   3210
         Value           =   1  'Checked
         Width           =   1065
      End
      Begin VB.ComboBox cboDestination 
         Height          =   315
         Left            =   2880
         Style           =   2  'Dropdown List
         TabIndex        =   36
         Top             =   3660
         Width           =   3465
      End
      Begin VB.ComboBox cboFormat 
         Height          =   315
         Left            =   2880
         Style           =   2  'Dropdown List
         TabIndex        =   38
         Top             =   4020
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
         TabIndex        =   11
         Top             =   -30
         Width           =   13500
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            Caption         =   "Specify Template Information and Export Options"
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
            TabIndex        =   12
            Top             =   180
            Width           =   5145
         End
      End
      Begin VB.Label Label1 
         Caption         =   "."
         Height          =   255
         Index           =   13
         Left            =   3510
         TabIndex        =   59
         Top             =   5970
         Width           =   75
      End
      Begin VB.Label Label1 
         Caption         =   "Version:"
         Height          =   255
         Index           =   12
         Left            =   570
         TabIndex        =   58
         Top             =   5940
         Width           =   1215
      End
      Begin VB.Label Label1 
         Caption         =   "Export File Name:"
         Height          =   255
         Index           =   11
         Left            =   570
         TabIndex        =   49
         Top             =   4440
         Width           =   2295
      End
      Begin VB.Label Label1 
         Caption         =   "Export Options:"
         Height          =   255
         Index           =   10
         Left            =   570
         TabIndex        =   48
         Top             =   4830
         Width           =   1215
      End
      Begin VB.Label Label1 
         Caption         =   "Format:"
         Height          =   255
         Index           =   4
         Left            =   0
         TabIndex        =   47
         Top             =   0
         Width           =   1215
      End
      Begin VB.Label Label1 
         Caption         =   "Template Name:"
         Height          =   255
         Index           =   2
         Left            =   570
         TabIndex        =   37
         Top             =   1260
         Width           =   2115
      End
      Begin VB.Label Label1 
         Caption         =   "Description:"
         Height          =   255
         Index           =   0
         Left            =   570
         TabIndex        =   35
         Top             =   1680
         Width           =   2115
      End
      Begin VB.Label Label1 
         Caption         =   "Template Type:"
         Height          =   255
         Index           =   1
         Left            =   570
         TabIndex        =   33
         Top             =   2850
         Width           =   2115
      End
      Begin VB.Label Label1 
         Caption         =   "Export Destination:"
         Height          =   255
         Index           =   9
         Left            =   570
         TabIndex        =   14
         Top             =   3720
         Width           =   1875
      End
      Begin VB.Label Label1 
         Caption         =   "Format:"
         Height          =   255
         Index           =   8
         Left            =   570
         TabIndex        =   13
         Top             =   4080
         Width           =   1215
      End
   End
   Begin VB.PictureBox picWizard 
      BorderStyle     =   0  'None
      Height          =   7305
      Index           =   0
      Left            =   0
      ScaleHeight     =   7305
      ScaleWidth      =   12405
      TabIndex        =   3
      Top             =   0
      Width           =   12405
      Begin VB.Frame Frame1 
         Caption         =   "One To Many Tables"
         Height          =   5745
         Left            =   6570
         TabIndex        =   20
         Top             =   1140
         Width           =   5685
         Begin VB.CommandButton cmdAddOne2ManyLink 
            Caption         =   "Add Link..."
            Height          =   375
            Left            =   4080
            MaskColor       =   &H0000FF00&
            TabIndex        =   21
            ToolTipText     =   "Move column down"
            Top             =   5250
            UseMaskColor    =   -1  'True
            Width           =   1395
         End
         Begin MSComctlLib.ListView lvwOne2ManyTables 
            Height          =   4935
            Left            =   150
            TabIndex        =   54
            Top             =   300
            Width           =   5355
            _ExtentX        =   9446
            _ExtentY        =   8705
            View            =   3
            LabelEdit       =   1
            LabelWrap       =   -1  'True
            HideSelection   =   0   'False
            FullRowSelect   =   -1  'True
            GridLines       =   -1  'True
            _Version        =   393217
            ForeColor       =   -2147483640
            BackColor       =   -2147483643
            BorderStyle     =   1
            Appearance      =   1
            NumItems        =   0
         End
      End
      Begin VB.CommandButton cmdRemovePrimaryTable 
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   6000
         MaskColor       =   &H0000FF00&
         Picture         =   "frmDlgTemplate3.frx":0690
         Style           =   1  'Graphical
         TabIndex        =   56
         ToolTipText     =   "Move column down"
         Top             =   3900
         UseMaskColor    =   -1  'True
         Width           =   375
      End
      Begin VB.CommandButton cmdAddMany2One 
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   6000
         MaskColor       =   &H0000FF00&
         Picture         =   "frmDlgTemplate3.frx":09D2
         Style           =   1  'Graphical
         TabIndex        =   26
         ToolTipText     =   "Move column down"
         Top             =   5520
         UseMaskColor    =   -1  'True
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.CommandButton cmdAddOne2ManyTable 
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   6000
         MaskColor       =   &H0000FF00&
         Picture         =   "frmDlgTemplate3.frx":0D14
         Style           =   1  'Graphical
         TabIndex        =   25
         ToolTipText     =   "Move column down"
         Top             =   3540
         UseMaskColor    =   -1  'True
         Width           =   375
      End
      Begin VB.Frame Frame3 
         Caption         =   "Many To One Tables"
         Height          =   2835
         Left            =   6600
         TabIndex        =   23
         Top             =   4080
         Visible         =   0   'False
         Width           =   5655
         Begin VB.CommandButton cmdAddMany2OneTable 
            Caption         =   "Add Link..."
            Height          =   375
            Left            =   4080
            MaskColor       =   &H0000FF00&
            TabIndex        =   24
            ToolTipText     =   "Move column down"
            Top             =   2340
            UseMaskColor    =   -1  'True
            Width           =   1395
         End
         Begin MSComctlLib.ListView lvwMany2OneTables 
            Height          =   2025
            Left            =   150
            TabIndex        =   55
            Top             =   300
            Width           =   5355
            _ExtentX        =   9446
            _ExtentY        =   3572
            View            =   3
            LabelEdit       =   1
            LabelWrap       =   -1  'True
            HideSelection   =   0   'False
            FullRowSelect   =   -1  'True
            GridLines       =   -1  'True
            _Version        =   393217
            ForeColor       =   -2147483640
            BackColor       =   -2147483643
            BorderStyle     =   1
            Appearance      =   1
            NumItems        =   0
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Primary Tables"
         Height          =   5745
         Left            =   120
         TabIndex        =   22
         Top             =   1140
         Width           =   5685
         Begin MSComctlLib.ListView lvwPrimaryTables 
            Height          =   5235
            Left            =   150
            TabIndex        =   53
            Top             =   300
            Width           =   5355
            _ExtentX        =   9446
            _ExtentY        =   9234
            View            =   3
            LabelEdit       =   1
            LabelWrap       =   -1  'True
            HideSelection   =   0   'False
            FullRowSelect   =   -1  'True
            GridLines       =   -1  'True
            _Version        =   393217
            ForeColor       =   -2147483640
            BackColor       =   -2147483643
            BorderStyle     =   1
            Appearance      =   1
            NumItems        =   0
         End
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
         TabIndex        =   7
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
            TabIndex        =   8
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
         TabIndex        =   4
         ToolTipText     =   "Delete Links"
         Top             =   2670
         UseMaskColor    =   -1  'True
         Width           =   285
      End
   End
   Begin VB.PictureBox picWizard 
      BorderStyle     =   0  'None
      Height          =   7305
      Index           =   2
      Left            =   0
      ScaleHeight     =   7305
      ScaleWidth      =   12405
      TabIndex        =   15
      Top             =   0
      Width           =   12405
      Begin VB.PictureBox picInstruction 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   1035
         Index           =   4
         Left            =   -30
         ScaleHeight     =   1005
         ScaleWidth      =   13470
         TabIndex        =   18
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
            TabIndex        =   19
            Top             =   180
            Width           =   2685
         End
      End
      Begin MSComctlLib.TreeView tvwColumns 
         Height          =   5835
         Left            =   120
         TabIndex        =   16
         Top             =   1140
         Width           =   4335
         _ExtentX        =   7646
         _ExtentY        =   10292
         _Version        =   393217
         Indentation     =   706
         LabelEdit       =   1
         LineStyle       =   1
         Style           =   7
         BorderStyle     =   1
         Appearance      =   1
      End
      Begin MSComctlLib.ListView lvwSelectedColumn 
         Height          =   5835
         Left            =   4470
         TabIndex        =   17
         Top             =   1140
         Width           =   7785
         _ExtentX        =   13732
         _ExtentY        =   10292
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
   Begin MSComDlg.CommonDialog cdgFileName 
      Left            =   0
      Top             =   0
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.CommandButton cmdNext 
      Caption         =   "&Next"
      Height          =   375
      Left            =   9270
      TabIndex        =   0
      Top             =   7620
      Width           =   1215
   End
   Begin VB.CommandButton cmdBack 
      Caption         =   "&Back"
      Enabled         =   0   'False
      Height          =   375
      Left            =   8040
      TabIndex        =   2
      Top             =   7620
      Width           =   1215
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   11010
      TabIndex        =   1
      Top             =   7620
      Width           =   1215
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00808080&
      BorderStyle     =   6  'Inside Solid
      Index           =   1
      X1              =   0
      X2              =   13200
      Y1              =   7470
      Y2              =   7470
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00FFFFFF&
      BorderWidth     =   2
      Index           =   0
      X1              =   15
      X2              =   13200
      Y1              =   7485
      Y2              =   7485
   End
End
Attribute VB_Name = "frmDlgTemplate3"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MAX_STEP As Integer = 3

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

Private objPrimaryTables As Collection
Private objLookUpTables As Collection
Private objAllSelectedTables As Collection
Private objSelectedLinks As Collection
Private objSelectedFields As Collection
Private objExtensibleTables As Collection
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
                
    Set mvarTables = GetTables()
    Set mvarLinks = GetTableLinks(mvarTables)
    
    Set objTemplateManager = mvarQueryExport.GetTemplateManager()
    Set objExtensibleTables = New Collection
    If mvarTemplate.CustomName = "" Then
        Set objView = New View
        Dim typVersion As Version
        typVersion = DataAccess.GetTemplateVersionFromDatabase()
        objView.VersionMajor = typVersion.Major
        objView.VersionMinor = typVersion.Minor
        Set objAllSelectedTables = New Collection
        Set objPrimaryTables = New Collection
        Set objLookUpTables = New Collection
        Set objSelectedFields = New Collection
        Caption = Caption & " - New Template"
    Else
        Set objView = objTemplateManager.LoadView(mvarTemplate)
        Set objAllSelectedTables = objView.GetViewTables()
        Set objPrimaryTables = objView.GetPrimaryTables()
        Set objLookUpTables = objView.GetLookUpTables()
        Set objSelectedFields = objView.GetViewFields()
        Caption = Caption & " - " & mvarTemplate.CustomName
        objExtensibleTables.Add objPrimaryTables(objPrimaryTables.Count), objPrimaryTables(objPrimaryTables.Count).TableAlias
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
            ShowWizard0
        Case 1
            ShowWizard1
        Case 2
            ShowWizard2
        Case 3
            ShowWizard3
    End Select
    
End Sub

Private Sub ShowWizard0()
    
    If Not objPrimaryTables Is Nothing Then
        If objPrimaryTables.Count > 0 Then
            CollectionOfTableToListView objPrimaryTables, lvwPrimaryTables, , True
            CollectionOfTableToListView objExtensibleTables, lvwPrimaryTables, False
            lvwPrimaryTables.ListItems(lvwPrimaryTables.ListItems.Count).Selected = True
            Dim objTable As ViewTable
            Set objTable = mvarTables(lvwPrimaryTables.SelectedItem.Key)
            Dim objOneToManyTables As Collection
            Set objOneToManyTables = GetOneToManyTables(objTable, objPrimaryTables)
            CollectionOfTableToListView objOneToManyTables, lvwOne2ManyTables
            Dim objManyToOneTables As Collection
            Set objManyToOneTables = GetManyToOneTables(objTable, UnionOfCollectionOfTables(objPrimaryTables, objLookUpTables))
            CollectionOfTableToListView objManyToOneTables, lvwMany2OneTables
        Else
            CollectionOfTableToListView mvarTables, lvwMany2OneTables
            CollectionOfTableToListView mvarTables, lvwOne2ManyTables
        End If
    End If
    
End Sub

Private Function GetOneToManyTables(ByRef Table As ViewTable, ByRef Tables As Collection) As Collection
    
    Dim objTables As Collection
    Set objTables = New Collection
    
    Dim objTable As ViewTable
    Set objTable = Table
    'For Each objTable In objExtensibleTables
        Dim objLink As ViewTableLink
        For Each objLink In mvarLinks
            If objLink.PrimaryTable.TableAlias = objTable.TableAlias Then
                If Not CollectionLib.IsKeyExist(Tables, objLink.ForeignTable.TableAlias) Then
                    objTables.Add objLink.ForeignTable, objLink.ForeignTable.TableAlias
                End If
            End If
        Next objLink
    'Next objTable
    Set GetOneToManyTables = objTables
    
End Function

Private Function GetManyToOneTables(ByRef Table As ViewTable, ByRef Tables As Collection) As Collection
    
    Dim objTables As Collection
    Set objTables = New Collection
    
    Dim objLink As ViewTableLink
    For Each objLink In mvarLinks
        If objLink.ForeignTable.TableAlias = Table.TableAlias Then
            If Not CollectionLib.IsKeyExist(Tables, objLink.PrimaryTable.TableAlias) Then
                objTables.Add objLink.PrimaryTable, objLink.PrimaryTable.TableAlias
            End If
        End If
    Next objLink
    
    Set GetManyToOneTables = objTables
    
End Function

Private Sub cmdAddLookUpTable_Click()
    
    If lvwLookUpTables.SelectedItem Is Nothing Then
        Exit Sub
    End If
    Dim strTableAlias As String
    strTableAlias = lvwLookUpTables.SelectedItem.Key
    Dim objTable As ViewTable
    Set objTable = mvarTables(strTableAlias)
    lvwLookUpTables.ListItems.Remove strTableAlias
    TableToListViewItem objTable, lvwAllTables
    
    Dim objFirstExtensibleTable As ViewTable
    Set objFirstExtensibleTable = objExtensibleTables(1)
    If IsTableConnected(objTable, objFirstExtensibleTable) Then
        objExtensibleTables.Add objTable, objTable.TableAlias
    Else
        objLookUpTables.Add objTable, objTable.TableAlias
    End If
    
End Sub

Private Function IsTableConnected(ByRef PrimaryTable As ViewTable, ByRef ForeignTable As ViewTable) As Boolean
    
    Dim objLink As ViewTableLink, intCounter As Integer
    For Each objLink In mvarLinks
        If objLink.PrimaryTable.TableAlias = PrimaryTable.TableAlias Then
            If objLink.ForeignTable.TableAlias = ForeignTable.TableAlias Then
                IsTableConnected = True
                Exit For
            End If
        End If
    Next objLink
        
End Function

Private Sub cmdAddLookUpLink_Click()
    
    If lvwAllTables.SelectedItem Is Nothing Then
        Exit Sub
    End If
    Dim strTableAlias As String
    strTableAlias = lvwAllTables.SelectedItem.Key
    Dim objViewTable As ViewTable
    Set objViewTable = mvarTables(strTableAlias)
    
    Dim frm As frmDlgLink
    Set frm = New frmDlgLink
    Dim objLink As ViewTableLink
    Set objLink = New ViewTableLink
    With frm
        .Init mvarQueryExport, objLink, mvarTables, , objViewTable
        .Show vbModal
        If Not .IsCancel Then
            mvarLinks.Add objLink, objLink.LinkID
            RefreshLookUpTables strTableAlias
            lvwAllTables.ListItems(strTableAlias).Selected = True
        End If
    End With
    
End Sub

Private Sub cmdAddMany2One_Click()

    If lvwMany2OneTables.SelectedItem Is Nothing Then
        Exit Sub
    End If
    
    Dim strTableAlias As String, objTable As ViewTable
    strTableAlias = lvwMany2OneTables.SelectedItem.Key
    Set objTable = mvarTables(strTableAlias)
    objPrimaryTables.Add objTable, objTable.TableAlias
    TableToListViewItem objTable, lvwPrimaryTables
    RefreshManyToOneTables objTable
    RefreshManyToOneTables objTable
    
End Sub

Private Sub cmdAddMany2OneTable_Click()
    
    On Error GoTo ErrorHandler
    
    If objPrimaryTables.Count = 0 Then
        Exit Sub
    End If
        
    Dim objTable As ViewTable
    Set objTable = objPrimaryTables(objPrimaryTables.Count)
    Dim objLink As ViewTableLink
    Set objLink = New ViewTableLink
    
    Dim frm As frmDlgLink
    Set frm = New frmDlgLink
    With frm
        .Init mvarQueryExport, objLink, mvarTables, , objTable
        .Show vbModal
        If Not .IsCancel Then
            mvarLinks.Add objLink, objLink.LinkID
            RefreshManyToOneTables objTable
        End If
    End With
       
    Exit Sub
    
ErrorHandler:
    
    MsgBox Err.Description, vbExclamation, MESSAGE_BOX_CAPTION
    
End Sub

Private Sub cmdAddOne2ManyTable_Click()
    
    On Error GoTo ErrorHandler
    
    If lvwOne2ManyTables.SelectedItem Is Nothing Then
        Exit Sub
    End If
        
    'if selected table in the left list is not a primary table, make it primary
    If lvwPrimaryTables.ListItems.Count > 0 Then
        Dim strSelectedTableAlias As String, objSelectedTable As ViewTable, objTable As ViewTable
        strSelectedTableAlias = lvwPrimaryTables.SelectedItem.Key
        If Not CollectionLib.IsKeyExist(objPrimaryTables, strSelectedTableAlias) Then
            Set objSelectedTable = mvarTables(strSelectedTableAlias)
            objPrimaryTables.Add objSelectedTable, objSelectedTable.TableAlias
        End If
        objExtensibleTables.Remove strSelectedTableAlias
        For Each objTable In objExtensibleTables
            objLookUpTables.Add objTable, objTable.TableAlias
        Next objTable
    End If
    
    'add selected table in the right list to primary table collection
    Dim strTableAlias As String
    strTableAlias = lvwOne2ManyTables.SelectedItem.Key
    Set objTable = mvarTables(strTableAlias)
    objPrimaryTables.Add objTable, objTable.TableAlias
    CollectionOfTableToListView objPrimaryTables, lvwPrimaryTables, , True
    'TableToListViewItem objTable, lvwPrimaryTables
            
    'reset extensible tables collection
    Set objExtensibleTables = New Collection
    objExtensibleTables.Add objTable, objTable.TableAlias
    lvwPrimaryTables.ListItems(objTable.TableAlias).Selected = True
    RefreshOneToManyTables objTable
            
    Exit Sub
    
ErrorHandler:
    
    MsgBox Err.Description, vbExclamation, MESSAGE_BOX_CAPTION
    
End Sub

Private Sub RefreshOneToManyTables(ByRef Table As ViewTable)
    
    Dim objTables As Collection
    Set objTables = GetOneToManyTables(Table, objPrimaryTables)
    CollectionOfTableToListView objTables, lvwOne2ManyTables
    
End Sub

Private Sub RefreshManyToOneTables(ByRef Table As ViewTable)
    
    Dim objTables As Collection
    Set objTables = GetManyToOneTables(Table, UnionOfCollectionOfTables(objPrimaryTables, objLookUpTables))
    CollectionOfTableToListView objTables, lvwMany2OneTables
    
End Sub

Private Sub ShowWizard1()
        
    CollectionOfTableToListView objPrimaryTables, lvwAllTables, , True
    CollectionOfTableToListView objLookUpTables, lvwAllTables, False
    CollectionOfTableToListView objExtensibleTables, lvwAllTables, False
    
End Sub

Private Sub CollectionOfTableToListView( _
    ByRef Tables As Collection, _
    ByRef ListView As ListView, _
    Optional ByVal Reset As Boolean = True, _
    Optional ByVal FontBold As Boolean = False, _
    Optional ByVal ShowForeignKey As Boolean = False _
    )
               
    If Reset Then
        ListView.ListItems.Clear
    End If
    
    Dim objTable As ViewTable
    For Each objTable In Tables
        TableToListViewItem objTable, ListView, ShowForeignKey, FontBold
    Next objTable
    
End Sub

Private Sub TableToListViewItem( _
    ByRef Table As ViewTable, _
    ByRef ListView As ListView, _
    Optional ByVal ShowForeignKey As Boolean = False, _
    Optional ByVal FontBold As Boolean = False _
    )
    
    On Error Resume Next
    Dim objItem As ListItem, objSubItem As ListSubItem
    Set objItem = ListView.ListItems.Add(, Table.TableAlias, Table.TableAlias)
    objItem.Bold = FontBold
    Set objSubItem = objItem.ListSubItems.Add(, , Table.SQLTableName)
    objSubItem.ForeColor = ForeColor
    objSubItem.Bold = FontBold
    If ShowForeignKey Then
        Dim objLink As ViewTableLink
        Set objLink = GetLinkToForeignTable(Table)
        Set objSubItem = objItem.ListSubItems.Add(, , objLink.ForeignField)
        objSubItem.Bold = FontBold
        objItem.ToolTipText = Table.TableAlias
    End If
        
End Sub

Private Sub ShowWizard2()
    
    If objSelectedFields.Count > 0 Then
        Dim objField As ViewField, i As Integer, intMax As Integer
        intMax = objSelectedFields.Count
        For i = intMax To 1 Step -1
            Set objField = objSelectedFields(i)
            If Not (CollectionLib.IsKeyExist(objPrimaryTables, objField.ViewTable.TableAlias) _
                Or CollectionLib.IsKeyExist(objLookUpTables, objField.ViewTable.TableAlias)) Then
                objSelectedFields.Remove objField.Sequence
            End If
        Next i
    End If
    lvwSelectedColumn.ListItems.Clear
    PopulateColumns
    SetViewFields
    
End Sub

Private Sub ShowWizard3()
    
    txtTemplateName.Text = mvarTemplate.CustomName
    txtDescription.Text = mvarTemplate.Description
    txtBaseType.Text = mvarTemplate.TemplateType
    
    cboDestination.ListIndex = GetComboBoxListIndexByValue(cboDestination, objView.Destination)
    cboFormat.ListIndex = GetComboBoxListIndexByValue(cboFormat, mvarTemplate.ExportFormat)
    If cboFormat.ListIndex = -1 Then
        cboFormat.ListIndex = 0
    End If
    chkShowHeader.Value = IIf(objView.IsHeader, vbChecked, vbUnchecked)
    chkShowUnit.Value = IIf(objView.IsUnit, vbChecked, vbUnchecked)
    txtFileName.Text = objView.ExportFileName
    txtVersionMajor.Text = CStr(objView.VersionMajor)
    txtVersionMinor.Text = CStr(objView.VersionMinor)
    
End Sub

Private Function IsWellSelector(ByRef Table As ViewTable) As Boolean
    
    IsWellSelector = (Table.SQLTableName = "Well_Table" Or Table.SQLTableName = "Well_Projects" Or Table.SQLTableName = "tblSideTrack")
    
End Function

Private Sub cmdAddOne2ManyLink_Click()
    
    If objPrimaryTables.Count = 0 Then
        Exit Sub
    End If
        
    Dim objTable As ViewTable
    Set objTable = objPrimaryTables(objPrimaryTables.Count)
    Dim objLink As ViewTableLink
    Set objLink = New ViewTableLink
    
    Dim frm As frmDlgLink
    Set frm = New frmDlgLink
    With frm
        .Init mvarQueryExport, objLink, mvarTables, objTable
        .Show vbModal
        If Not .IsCancel Then
            mvarLinks.Add objLink, objLink.LinkID
            RefreshOneToManyTables objTable
        End If
    End With
    
End Sub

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
            If objPrimaryTables.Count = 0 Then
                MsgBox "Please select tables for this template.", vbExclamation, MESSAGE_BOX_CAPTION
                Exit Function
            End If
        Case 1
            'no validation
        Case 2
        
        Case 3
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
            If Not IsNumeric(txtVersionMajor.Text) Then
                MsgBox "Please enter a numeric value.", vbExclamation, MESSAGE_BOX_CAPTION
                txtVersionMajor.SetFocus
                Exit Function
            End If
            If Not IsNumeric(txtVersionMinor.Text) Then
                MsgBox "Please enter a numeric value.", vbExclamation, MESSAGE_BOX_CAPTION
                txtVersionMinor.SetFocus
                Exit Function
            End If
    End Select
        
    IsValidStep = True
    
End Function

Private Sub GenerateTemplate()

    On Error GoTo ErrorHandler
        
    Dim strNewTemplateID As String
    strNewTemplateID = GetNewTemplateID
            
    If strNewTemplateID = "" Then
        Dim objTemplateGroup As TemplateGroup
        Set objTemplateGroup = GetTemplateGroup(FOLDER_NAME_NEW_EXPORT)
        objTemplateManager.SaveGroup objTemplateGroup
        strNewTemplateID = GetNewTemplateID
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
    objView.VersionMajor = CInt(txtVersionMajor.Text)
    objView.VersionMinor = CInt(txtVersionMinor.Text)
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
    
    Select Case intCurrentStep
        Case 0
            'do nothing
        Case 1
            Dim objOldView As View
            Set objOldView = objView
            Set objView = New View
            Dim objSelectedTables As Collection
            Set objSelectedTables = New Collection
            
            Dim i As Integer, objTable As ViewTable
            For i = 1 To lvwAllTables.ListItems.Count
                Set objTable = mvarTables(lvwAllTables.ListItems(i).Key)
                objTable.IsWellSelector = IsWellSelector(objTable)
                objSelectedTables.Add objTable, objTable.TableAlias
            Next i
            With objView
                .Destination = objOldView.Destination
                .ExportFileName = objOldView.ExportFileName
                .IsHeader = objOldView.IsHeader
                .IsUnit = objOldView.IsUnit
                .VersionMajor = objOldView.VersionMajor
                .VersionMinor = objOldView.VersionMinor
                .Init objSelectedTables
            End With
        Case 2  'columns
            objView.SetViewFields objSelectedFields
        Case 3
            With mvarTemplate
                .CustomName = Trim$(txtTemplateName.Text)
                .Description = Trim$(txtDescription.Text)
                .TemplateType = Trim$(txtBaseType.Text)
                .BaseTypeID = Trim$(txtBaseType.Text)
                .ExportFormat = Trim$(cboFormat.Text)
            End With
            With objView
                .Destination = Trim$(cboDestination.Text)
                .IsHeader = (chkShowHeader.Value = vbChecked)
                .IsUnit = (chkShowUnit.Value = vbChecked)
                .ExportFileName = Trim$(txtFileName.Text)
            End With
    End Select
            
End Sub

Private Sub cmdRemovePrimaryTable_Click()

    If lvwPrimaryTables.ListItems.Count = 0 Then
        Exit Sub
    End If
    If lvwPrimaryTables.SelectedItem.Index < lvwPrimaryTables.ListItems.Count Then
        MsgBox "You could only delete the bottom most table.", vbExclamation, MESSAGE_BOX_CAPTION
        Exit Sub
    End If
        
    'delete table from collection
    Dim strTableAlias As String
    strTableAlias = lvwPrimaryTables.SelectedItem.Key
    If lvwPrimaryTables.ListItems.Count > 1 Then
        Dim objTable As ViewTable
        Set objTable = mvarTables(strTableAlias)
        RemoveLookUpTables objLookUpTables, objTable, objPrimaryTables
        objExtensibleTables.Remove strTableAlias
        If CollectionLib.IsKeyExist(objPrimaryTables, strTableAlias) Then   'normal way
            objPrimaryTables.Remove strTableAlias
        End If
        lvwPrimaryTables.ListItems.Remove strTableAlias
        If objExtensibleTables.Count = 0 Then
            strTableAlias = lvwPrimaryTables.ListItems(lvwPrimaryTables.ListItems.Count).Key
            objExtensibleTables.Add mvarTables(strTableAlias), strTableAlias
        End If
        Set objTable = objExtensibleTables(objExtensibleTables.Count)
        lvwPrimaryTables.ListItems(lvwPrimaryTables.ListItems.Count).Selected = True
        RefreshOneToManyTables objTable
    Else
        lvwPrimaryTables.ListItems.Remove strTableAlias
        Set objExtensibleTables = New Collection
        Set objPrimaryTables = New Collection
        CollectionOfTableToListView mvarTables, lvwOne2ManyTables
        CollectionOfTableToListView mvarTables, lvwMany2OneTables
        Set objLookUpTables = New Collection
    End If
    
End Sub

Private Sub cmdRemoveLookUpTable_Click()
    
    If lvwAllTables.ListItems.Count = 0 Then
        Exit Sub
    End If
    If lvwAllTables.SelectedItem Is Nothing Then
        Exit Sub
    End If
    Dim strTableAlias As String
    strTableAlias = lvwAllTables.SelectedItem.Key
    If CollectionLib.IsKeyExist(objPrimaryTables, strTableAlias) Then
        MsgBox "You could not delete a primary table.", vbExclamation, MESSAGE_BOX_CAPTION
        Exit Sub
    End If
    
    Dim objTable As ViewTable
    Set objTable = mvarTables(strTableAlias)
    RemoveLookUpTables objLookUpTables, objTable
    If CollectionLib.IsKeyExist(objExtensibleTables, objTable.TableAlias) Then
        objExtensibleTables.Remove objTable.TableAlias
    End If
    ShowWizard1
    
End Sub

Private Sub RemoveLookUpTables(ByRef LookUpTables As Collection, ByRef Table As ViewTable, Optional ByRef PrimaryTables As Collection = Nothing)
        
    Dim objMany2OneTables As Collection
    Set objMany2OneTables = GetManyToOneTables(Table, PrimaryTables)
    
    If objMany2OneTables.Count > 0 Then
        Dim objTable As ViewTable
        For Each objTable In objMany2OneTables
            RemoveLookUpTables LookUpTables, objTable
        Next objTable
    End If
    If CollectionLib.IsKeyExist(LookUpTables, Table.TableAlias) Then
        LookUpTables.Remove Table.TableAlias
    End If
    
End Sub

Private Sub Form_Load()
    
    MakeListViewColumn
    SetTreeViewStyle tvwColumns
    PopulateExportFormat
    PopulateDestination
    
    ShowStep 0
    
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

Private Sub Form_Unload(Cancel As Integer)
        
    Set objTemplateManager = Nothing
    If Not objView Is Nothing Then
        objView.Terminate
        Set objView = Nothing
    End If
    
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

Private Sub lvwAllTables_DblClick()
    cmdRemoveLookUpTable_Click
End Sub

Private Sub lvwAllTables_ItemClick(ByVal Item As MSComctlLib.ListItem)
    
    Dim strTableAlias As String
    strTableAlias = Item.Key
    RefreshLookUpTables strTableAlias
    
End Sub

Private Sub RefreshLookUpTables(ByVal TableAlias As String)
    
    Dim objTable As ViewTable
    Set objTable = mvarTables(TableAlias)
    Dim objAllTables As Collection
    Set objAllTables = UnionOfCollectionOfTables(objPrimaryTables, objLookUpTables)
    Set objAllTables = UnionOfCollectionOfTables(objAllTables, objExtensibleTables)
    Dim objManyToOneTables As Collection
    Set objManyToOneTables = GetManyToOneTables(objTable, objAllTables)
    CollectionOfTableToListView objManyToOneTables, lvwLookUpTables, , , True
    
End Sub

'Abstract   : Populate tree view for column selector
Private Sub PopulateColumns()
            
            
    Dim objTable As ViewTable, objNode As Node
    Dim objFields As Collection, objField As ViewTableField
    
    Dim strNodeKey As String, blnShowNode As Boolean
    tvwColumns.Nodes.Clear
            
    'sort the fields
    'Dim objAllSelectedTables As Collection
    Set objAllSelectedTables = UnionOfCollectionOfTables(objPrimaryTables, objLookUpTables)
    Set objAllSelectedTables = UnionOfCollectionOfTables(objAllSelectedTables, objExtensibleTables)
    Dim objAllFields As Collection
    Set objAllFields = New Collection
    
    Dim i As Integer, intMax As Integer, strParentKey As String, j As Integer
    Dim strArrayGroup() As String
    For Each objTable In objAllSelectedTables
        Set objFields = objTable.GetViewTableFields
        For Each objField In objFields
            intMax = objAllFields.Count
            If objAllFields.Count > 0 Then
                For i = 1 To intMax
                    If objAllFields(i).FieldGroup > objField.FieldGroup Then
                        objAllFields.Add objField, , i
                        Exit For
                    End If
                Next i
                If i > intMax Then
                    objAllFields.Add objField
                End If
            Else
                objAllFields.Add objField
            End If
        Next objField
    Next objTable
    
    'display fields to treeview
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
    lngStyle = GetWindowLong(TreeView.Hwnd, GWL_STYLE)
    lngResult = SetWindowLong(TreeView.Hwnd, GWL_STYLE, lngStyle Or TVS_CHECKBOXES)
    
End Sub

Private Sub lvwLookUpTables_DblClick()
    cmdAddLookUpTable_Click
End Sub

Private Sub lvwMany2OneTables_DblClick()
    cmdAddMany2One_Click
End Sub

Private Sub lvwOne2ManyTables_DblClick()
    cmdAddOne2ManyTable_Click
End Sub

Private Sub lvwPrimaryTables_DblClick()
    cmdRemovePrimaryTable_Click
End Sub

Private Sub lvwPrimaryTables_ItemClick(ByVal Item As MSComctlLib.ListItem)
    
    Dim strTableAlias As String
    strTableAlias = Item.Key
    If CollectionLib.IsKeyExist(objExtensibleTables, strTableAlias) Then
        Dim objTable As ViewTable
        Set objTable = mvarTables(strTableAlias)
        RefreshOneToManyTables objTable
    Else
        lvwOne2ManyTables.ListItems.Clear
    End If
    
End Sub

Private Sub tvwColumns_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
    
    Dim tvhti As TVHITTESTINFO

    If (Button = vbLeftButton) Then
        ' determine if the mouse pointer is being depressed over the Node's
        ' checkbox (assumes that the Form's ScaleMode is set to vbTwips).
        tvhti.pt.x = x / Screen.TwipsPerPixelX
        tvhti.pt.y = y / Screen.TwipsPerPixelY
        If (SendMessage(tvwColumns.Hwnd, TVM_HITTEST, 0, tvhti)) Then
        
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
        
    MakeListViewColumnForTable lvwAllTables
    
    MakeListViewColumnForTable lvwMany2OneTables
    MakeListViewColumnForTable lvwOne2ManyTables
    MakeListViewColumnForTable lvwPrimaryTables
    
    With lvwSelectedColumn
        .ColumnHeaders.Clear
        .ColumnHeaders.Add , , "Field Group", 2500
        .ColumnHeaders.Add , , "Column", 2000
        .ColumnHeaders.Add , , "Type", 800
    End With
    With lvwLookUpTables
        .ColumnHeaders.Clear
        .ColumnHeaders.Add , , "Table Alias"
        .ColumnHeaders.Add , , "SQL Table Name"
        .ColumnHeaders.Add , , "Foreign Field"
    End With

End Sub

Private Sub MakeListViewColumnForTable(ByRef ListView As ListView)
    
    With ListView
        .ColumnHeaders.Add , , "Table Alias", 2500
        .ColumnHeaders.Add , , "SQL Table Name", 2500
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
            Set objTable = mvarTables(strKey(0))
                    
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
        
    Set GetViewTableFieldFromTreeViewNode = objAllSelectedTables(strKey(0)).GetViewTableFields(strKey(1))
    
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

Private Function UnionOfCollectionOfTables(ByRef Tables1 As Collection, ByRef Tables2 As Collection) As Collection
    
    Dim objNewCollection As Collection
    Set objNewCollection = New Collection
    
    Dim obj As ViewTable
    For Each obj In Tables1
        If Not CollectionLib.IsKeyExist(objNewCollection, obj.TableAlias) Then
            objNewCollection.Add obj, obj.TableAlias
        End If
    Next obj
    For Each obj In Tables2
        If Not CollectionLib.IsKeyExist(objNewCollection, obj.TableAlias) Then
            objNewCollection.Add obj, obj.TableAlias
        End If
    Next obj
    Set UnionOfCollectionOfTables = objNewCollection
    
End Function

Public Function IsPrimaryTable(ByRef Table As ViewTable) As Boolean
    
    Dim obj As ViewTable
    For Each obj In objPrimaryTables
        If obj.TableAlias = Table.TableAlias Then
            IsPrimaryTable = True
            Exit For
        End If
    Next obj
    
End Function

Private Function GetLinkToForeignTable(ByRef Table As ViewTable) As ViewTableLink

    Dim objLink As ViewTableLink
    For Each objLink In mvarLinks
        If objLink.PrimaryTable.TableAlias = Table.TableAlias Then
            Set GetLinkToForeignTable = objLink
            Exit For
        End If
    Next objLink
            
End Function
