VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmDlgOpenSave 
   Caption         =   "R-Web Query/Export"
   ClientHeight    =   5400
   ClientLeft      =   135
   ClientTop       =   2760
   ClientWidth     =   9075
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   HelpContextID   =   2
   Icon            =   "frmDlgOpenSave.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5400
   ScaleWidth      =   9075
   StartUpPosition =   1  'CenterOwner
   Begin VB.PictureBox picSettingType 
      BorderStyle     =   0  'None
      Height          =   315
      Left            =   1500
      ScaleHeight     =   315
      ScaleWidth      =   1395
      TabIndex        =   19
      Top             =   4980
      Width           =   1395
      Begin VB.Label lblSettingType 
         Caption         =   "Templates of Type:"
         Height          =   285
         Left            =   0
         TabIndex        =   20
         Top             =   30
         Width           =   1425
      End
   End
   Begin MSComctlLib.ImageList imlToolbarDisabled 
      Left            =   3840
      Top             =   1740
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   65280
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   9
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDlgOpenSave.frx":0442
            Key             =   "Copy"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDlgOpenSave.frx":0794
            Key             =   "View"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDlgOpenSave.frx":0AE6
            Key             =   "Delete2"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDlgOpenSave.frx":0E38
            Key             =   "NewFolder"
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDlgOpenSave.frx":118A
            Key             =   "Paste"
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDlgOpenSave.frx":14DC
            Key             =   "Properties"
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDlgOpenSave.frx":182E
            Key             =   "Up"
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDlgOpenSave.frx":1B80
            Key             =   "Cut"
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDlgOpenSave.frx":1ED2
            Key             =   "Delete"
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.ImageList imlToolbarEnabled 
      Left            =   6540
      Top             =   3060
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   65280
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   9
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDlgOpenSave.frx":2224
            Key             =   "Copy"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDlgOpenSave.frx":2576
            Key             =   "View"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDlgOpenSave.frx":28C8
            Key             =   "Delete2"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDlgOpenSave.frx":2C1A
            Key             =   "NewFolder"
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDlgOpenSave.frx":2F6C
            Key             =   "Paste"
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDlgOpenSave.frx":32BE
            Key             =   "Properties"
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDlgOpenSave.frx":3610
            Key             =   "Up"
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDlgOpenSave.frx":3962
            Key             =   "Cut"
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDlgOpenSave.frx":3CB4
            Key             =   "Delete"
         EndProperty
      EndProperty
   End
   Begin VB.ComboBox cboType 
      Height          =   315
      Left            =   3030
      Style           =   2  'Dropdown List
      TabIndex        =   13
      Top             =   4950
      Width           =   4665
   End
   Begin VB.PictureBox picLeftMenu 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   5025
      Left            =   60
      ScaleHeight     =   333
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   88
      TabIndex        =   6
      Top             =   360
      Width           =   1350
      Begin VB.PictureBox picLeftButton 
         Appearance      =   0  'Flat
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   1005
         Index           =   2
         Left            =   -30
         ScaleHeight     =   67
         ScaleMode       =   3  'Pixel
         ScaleWidth      =   93
         TabIndex        =   9
         Top             =   1920
         Width           =   1395
         Begin VB.Label lblLeftButton 
            BackStyle       =   0  'Transparent
            Caption         =   "Templates"
            Height          =   315
            Index           =   3
            Left            =   300
            TabIndex        =   18
            Top             =   750
            Width           =   1365
         End
         Begin VB.Label lblLeftButton 
            BackStyle       =   0  'Transparent
            Caption         =   "Shared"
            Height          =   165
            Index           =   2
            Left            =   390
            TabIndex        =   14
            Top             =   570
            Width           =   1365
         End
         Begin VB.Image imgLeftButton 
            Height          =   480
            Index           =   2
            Left            =   420
            Picture         =   "frmDlgOpenSave.frx":4006
            Top             =   60
            Width           =   480
         End
      End
      Begin VB.PictureBox picLeftButton 
         Appearance      =   0  'Flat
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   1005
         Index           =   1
         Left            =   -30
         ScaleHeight     =   67
         ScaleMode       =   3  'Pixel
         ScaleWidth      =   93
         TabIndex        =   8
         Top             =   945
         Width           =   1395
         Begin VB.Label lblLeftButton 
            BackStyle       =   0  'Transparent
            Caption         =   "My Templates"
            Height          =   225
            Index           =   1
            Left            =   180
            TabIndex        =   11
            Top             =   630
            Width           =   1005
         End
         Begin VB.Image imgLeftButton 
            Height          =   480
            Index           =   1
            Left            =   420
            Picture         =   "frmDlgOpenSave.frx":45AD
            Top             =   60
            Width           =   480
         End
      End
      Begin VB.PictureBox picLeftButton 
         Appearance      =   0  'Flat
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   1005
         Index           =   0
         Left            =   -30
         ScaleHeight     =   67
         ScaleMode       =   3  'Pixel
         ScaleWidth      =   93
         TabIndex        =   7
         Top             =   -30
         Width           =   1395
         Begin VB.Label lblLeftButton 
            BackStyle       =   0  'Transparent
            Caption         =   "New Templates"
            Height          =   225
            Index           =   0
            Left            =   120
            TabIndex        =   10
            Top             =   600
            Width           =   1095
         End
         Begin VB.Image imgLeftButton 
            Height          =   480
            Index           =   0
            Left            =   420
            Picture         =   "frmDlgOpenSave.frx":4A2C
            Top             =   60
            Width           =   480
         End
      End
   End
   Begin MSComctlLib.ImageList imlBigIcon 
      Left            =   4380
      Top             =   3210
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   65280
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   2
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDlgOpenSave.frx":4C3D
            Key             =   "Template"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDlgOpenSave.frx":588F
            Key             =   "ClosedFolder"
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.ImageList imlSmallIcon 
      Left            =   5550
      Top             =   2880
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   16777215
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   3
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDlgOpenSave.frx":64E1
            Key             =   "OpenFolder"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDlgOpenSave.frx":6833
            Key             =   "Template"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDlgOpenSave.frx":6B85
            Key             =   "ClosedFolder"
         EndProperty
      EndProperty
   End
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "&Cancel"
      Height          =   345
      Left            =   7740
      TabIndex        =   4
      Top             =   4950
      Width           =   1185
   End
   Begin VB.CommandButton cmdOpen 
      Caption         =   "&Open"
      Default         =   -1  'True
      Height          =   345
      Left            =   7740
      TabIndex        =   3
      Top             =   4560
      Width           =   1185
   End
   Begin VB.ComboBox cboSettingName 
      Height          =   315
      Left            =   3030
      TabIndex        =   2
      Top             =   4560
      Width           =   4665
   End
   Begin MSComctlLib.ListView lvwFolder 
      Height          =   4155
      Left            =   1470
      TabIndex        =   0
      Top             =   360
      Width           =   7455
      _ExtentX        =   13150
      _ExtentY        =   7329
      View            =   3
      Sorted          =   -1  'True
      LabelWrap       =   -1  'True
      HideSelection   =   0   'False
      AllowReorder    =   -1  'True
      _Version        =   393217
      Icons           =   "imlBigIcon"
      SmallIcons      =   "imlSmallIcon"
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      BorderStyle     =   1
      Appearance      =   0
      NumItems        =   2
      BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         Object.Width           =   2540
      EndProperty
      BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   1
         Object.Width           =   2540
      EndProperty
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   315
      Left            =   0
      TabIndex        =   5
      Top             =   5085
      Width           =   9075
      _ExtentX        =   16007
      _ExtentY        =   556
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
      EndProperty
   End
   Begin MSComctlLib.Toolbar tlbSave 
      Align           =   1  'Align Top
      Height          =   330
      Left            =   0
      TabIndex        =   12
      Top             =   0
      Width           =   9075
      _ExtentX        =   16007
      _ExtentY        =   582
      ButtonWidth     =   609
      ButtonHeight    =   582
      AllowCustomize  =   0   'False
      Wrappable       =   0   'False
      Style           =   1
      ImageList       =   "imlToolbarEnabled"
      DisabledImageList=   "imlToolbarDisabled"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   12
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "Label"
            Style           =   4
            Object.Width           =   1500
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "ComboBox"
            Style           =   4
            Object.Width           =   4000
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "Up"
            Object.ToolTipText     =   "Up One Level"
            ImageKey        =   "Up"
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "NewFolder"
            Object.ToolTipText     =   "Create New Folder"
            ImageKey        =   "NewFolder"
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "Cut"
            Object.ToolTipText     =   "Cut"
            ImageKey        =   "Cut"
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "Copy"
            Object.ToolTipText     =   "Copy"
            ImageKey        =   "Copy"
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "Paste"
            Object.ToolTipText     =   "Paste"
            ImageKey        =   "Paste"
         EndProperty
         BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "Delete"
            Object.ToolTipText     =   "Delete"
            ImageKey        =   "Delete"
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "Property"
            Object.ToolTipText     =   "Properties"
            ImageKey        =   "Properties"
         EndProperty
         BeginProperty Button12 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "View"
            Object.ToolTipText     =   "Views"
            ImageKey        =   "View"
            Style           =   5
            BeginProperty ButtonMenus {66833FEC-8583-11D1-B16A-00C0F0283628} 
               NumButtonMenus  =   4
               BeginProperty ButtonMenu1 {66833FEE-8583-11D1-B16A-00C0F0283628} 
                  Key             =   "IconView"
                  Text            =   "Large Icons"
               EndProperty
               BeginProperty ButtonMenu2 {66833FEE-8583-11D1-B16A-00C0F0283628} 
                  Key             =   "SmallIconView"
                  Text            =   "Small Icons"
               EndProperty
               BeginProperty ButtonMenu3 {66833FEE-8583-11D1-B16A-00C0F0283628} 
                  Key             =   "ReportView"
                  Text            =   "Details"
               EndProperty
               BeginProperty ButtonMenu4 {66833FEE-8583-11D1-B16A-00C0F0283628} 
                  Key             =   "ListView"
                  Text            =   "List"
               EndProperty
            EndProperty
         EndProperty
      EndProperty
      Begin MSComctlLib.ImageCombo cboGroup 
         Height          =   330
         Left            =   1470
         TabIndex        =   17
         Top             =   0
         Width           =   1785
         _ExtentX        =   3149
         _ExtentY        =   582
         _Version        =   393216
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         Locked          =   -1  'True
         Text            =   "ImageCombo1"
         ImageList       =   "imlSmallIcon"
      End
      Begin VB.PictureBox Picture1 
         BorderStyle     =   0  'None
         Height          =   315
         Left            =   30
         ScaleHeight     =   315
         ScaleWidth      =   1305
         TabIndex        =   15
         Top             =   0
         Width           =   1305
         Begin VB.Label lblGroup 
            Caption         =   "Look &in:"
            Height          =   225
            Left            =   360
            TabIndex        =   16
            Top             =   30
            Width           =   765
         End
      End
   End
   Begin VB.Label lblSettingName 
      Caption         =   "Template Name:"
      Height          =   285
      Left            =   1500
      TabIndex        =   1
      Top             =   4590
      Width           =   1305
   End
End
Attribute VB_Name = "frmDlgOpenSave"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Form           : frmSave
'Abstract       : Dialog to open/save template
'Author         : Dany Irawan
'Created        : July 21, 2005
'Dependency     : View, Template
'Modifications  :

Option Explicit

Public Enum FolderType
    NewFolder = 0
    MyFolder = 1
    SharedFolder = 2
End Enum

Private Const ICON_KEY_FOLDER As String = "ClosedFolder"
Private Const ICON_KEY_TEMPLATE As String = "Template"

Private Const LIST_ITEM_DATE_FORMAT As String = "dd MMM yyyy hh:mm:ss"
Private Const LIST_ITEM_TYPE_GROUP As String = "Group"
Private Const LIST_ITEM_TYPE_TEMPLATE As String = "Template"

Private Const TOOLBAR_KEY_UP As String = "Up"
Private Const TOOLBAR_KEY_NEW_FOLDER As String = "NewFolder"
Private Const TOOLBAR_KEY_VIEW As String = "View"
Private Const TOOLBAR_KEY_VIEW_ICON As String = "IconView"
Private Const TOOLBAR_KEY_VIEW_LIST As String = "ListView"
Private Const TOOLBAR_KEY_VIEW_REPORT As String = "ReportView"
Private Const TOOLBAR_KEY_VIEW_SMALL_ICON As String = "SmallIconView"
Private Const TOOLBAR_KEY_COPY As String = "Copy"
Private Const TOOLBAR_KEY_CUT As String = "Cut"
Private Const TOOLBAR_KEY_PASTE As String = "Paste"
Private Const TOOLBAR_KEY_DELETE As String = "Delete"
Private Const TOOLBAR_KEY_PROPERTY As String = "Property"

Private Const MAXIMUM_COUNT_MRU_FILES As Integer = 15

Private Const FORM_SIZE_MIN_WIDTH As Long = 9200
Private Const FORM_SIZE_MIN_HEIGHT As Long = 5800

Private Const FORM_CAPTION_OPEN = "Open Template from Database"
Private Const FORM_CAPTION_SAVE = "Save Template to Database"
Private Const FORM_CAPTION_START = "Open Template from Database"
Private Const FORM_CAPTION_NEW = "New"
Private Const LABEL_CAPTION_OPEN = "Look in:"
Private Const LABEL_CAPTION_SAVE = "Save in:"

Private objTemplateManager As TemplateManagerInterface

Private objSelectionHistory As Collection   'keep history of opened folder (useful for move up)
Private objSelectedItems As Collection      'keep selected items for multiple selection
Private intLastSelectedOption As Integer    'keep last selected option (the buttons on the left)
Private intLastButtonIndex As Integer
Private objSelectedNames As Collection

Private strTopMostLevelName As String
Private objCurrentItem As ListItem
Private blnIsCut As Boolean
Private objCopiedItem As ListItem
Private objTopMostParent As TemplateGroup

Private mvarTemplate As Template
Private mvarSelectedFolderType As FolderType
Private mvarLastView As ListViewConstants
Private mvarDialogMode As DialogMode
Private mvarIsCancel As Boolean
Private mvarSelectedName As String
Private mvarSelectedGroupID As String
Private mvarIsOverWrite As Boolean
Private mvarSelectedTemplateID As String
Private mvarRecordType As String

Private WithEvents objDragDrop As DragDrop
Attribute objDragDrop.VB_VarHelpID = -1

Public Property Get Template() As Template
    Set Template = mvarTemplate
End Property

Public Property Get SelectedFolderType() As FolderType
    SelectedFolderType = mvarSelectedFolderType
End Property

Public Property Let DialogMode(ByVal Value As String)
    mvarDialogMode = Value
End Property

Public Property Get IsCancel() As Boolean
    IsCancel = mvarIsCancel
End Property

Public Property Let SelectedGroupID(ByVal Value As String)
    mvarSelectedGroupID = Value
End Property

Public Property Get SelectedGroupID() As String
    SelectedGroupID = mvarSelectedGroupID
End Property

Public Property Get IsOverWrite() As Boolean
    IsOverWrite = mvarIsOverWrite
End Property

Public Property Let RecordType(ByVal Value As String)
    mvarRecordType = Value
End Property

'Abstract   : User select a folder from drop down, construct stack from selected to topmost node
Private Sub cboGroup_Click()
    
    On Error GoTo ErrorHandler
    
    OpenGroup cboGroup.SelectedItem
    
    Set objSelectionHistory = Nothing
    Set objSelectionHistory = New Collection
    
    If cboGroup.SelectedItem.Index >= 1 Then
    
        'move from selected to root
        Dim objGroup As TemplateGroup, objItem As ListItem
        Set objGroup = objTemplateManager.GetTemplateGroupByID(cboGroup.SelectedItem.Key)
        
        Dim blnKeepGoing As Boolean
        blnKeepGoing = True
        While blnKeepGoing
            
            If objSelectionHistory.Count > 0 Then
                objSelectionHistory.Add objGroup, objGroup.GroupID, 1
            Else
                objSelectionHistory.Add objGroup, objGroup.GroupID
            End If
            
            If objGroup.ParentGroupID = "" Then
                blnKeepGoing = False
            Else
                Set objGroup = objTemplateManager.GetTemplateGroupByID(objGroup.ParentGroupID)
            End If
                                        
        Wend
                
    End If
        
    Exit Sub
    
ErrorHandler:
    
    MsgBox Err.Description, vbExclamation, MESSAGE_BOX_CAPTION
    
End Sub

Private Sub cboSettingName_Change()

    If mvarDialogMode = DialogSave Then
        If mvarSelectedFolderType <> NewFolder Then
            cmdOpen.Enabled = (Trim$(cboSettingName.Text) <> "")
        End If
    End If
    
End Sub

Private Sub cboSettingName_GotFocus()
        
    If mvarDialogMode = DialogSave Then
        cmdOpen.Caption = "&Save"
    End If
    
End Sub

Private Sub cboType_Click()
    
    'refresh list
    PopulateListViewWithFolderContents GetParentID
    
    If cboType.ListIndex = 0 Then
        Exit Sub
    End If
    
    Dim i As Integer, intMax As Integer
    intMax = lvwFolder.ListItems.Count
    
    Dim Item As ListItem
    For i = intMax To 1 Step -1
                    
        Set Item = lvwFolder.ListItems(i)
        If Item.ListSubItems.Item(1) <> "Folder" Then
            If Item.ListSubItems.Item(1) <> cboType.Text Then
                lvwFolder.ListItems.Remove i
            End If
        End If
    
    Next i
    
End Sub

Private Sub cmdCancel_Click()

    mvarIsCancel = True
    Unload Me
    
End Sub

Private Sub cmdOpen_Click()
    
    'MousePointer = vbHourglass
    OpenItem
    'MousePointer = vbDefault
        
End Sub

Private Sub OpenItem()
    
    On Error GoTo ErrorHandler
    
    Dim objListItem As ListItem
    mvarIsOverWrite = False
    If mvarDialogMode = DialogSave Then
        If objCurrentItem Is Nothing Then
            If Trim$(cboSettingName.Text) = "" Then
                Exit Sub
            End If
            
            Set objListItem = GetListViewItemByText(lvwFolder, Trim$(cboSettingName.Text))
            If Not objListItem Is Nothing Then
                If vbYes <> MsgBox("The template " & Trim$(cboSettingName.Text) & " already exists. Do you want to replace existing template?", _
                    vbQuestion + vbYesNo, _
                    MESSAGE_BOX_CAPTION) Then
                    
                    Exit Sub
                End If
                
                Set mvarTemplate = objTemplateManager.GetTemplateByID(objListItem.Key)
                mvarIsOverWrite = True
            Else
                Set mvarTemplate = New Template
                With mvarTemplate
                    .CustomName = Trim$(cboSettingName.Text)
                    .GroupID = GetParentID
                End With
            End If
            
            mvarIsCancel = False
            Unload Me
        Else
            If objCurrentItem.Tag = LIST_ITEM_TYPE_GROUP Then
                OpenGroup objCurrentItem
                Set objCurrentItem = Nothing ' lvwFolder.SelectedItem
            Else
                If Trim$(cboSettingName.Text) = "" Then
                    Exit Sub
                End If
                
                Set objListItem = GetListViewItemByText(lvwFolder, Trim$(cboSettingName.Text))
                If Not objListItem Is Nothing Then
                    If vbYes <> MsgBox("The template " & Trim$(cboSettingName.Text) & " already exists. Do you want to replace existing template?", _
                        vbQuestion + vbYesNo, _
                        MESSAGE_BOX_CAPTION) Then
                        
                        Exit Sub
                    End If
                    Set mvarTemplate = objTemplateManager.GetTemplateByID(objListItem.Key)
                    mvarIsOverWrite = True
                Else
                    Set mvarTemplate = New Template
                    mvarTemplate.CustomName = cboSettingName.Text
                    mvarTemplate.GroupID = GetParentID
                End If
                                
                mvarIsCancel = False
                Unload Me
            End If
        End If
    Else
        If objCurrentItem Is Nothing Then
            Exit Sub
        End If
        MousePointer = vbHourglass
        If objCurrentItem.Tag = LIST_ITEM_TYPE_GROUP Then
            OpenGroup objCurrentItem
            Set objCurrentItem = lvwFolder.SelectedItem
            MousePointer = vbDefault
        Else
            'add used setting's name to history
            Dim strSelectedName As String
            strSelectedName = CStr(objCurrentItem.Text)
            cboSettingName.AddItem strSelectedName, 0
            
            If cboSettingName.ListCount > MAXIMUM_COUNT_MRU_FILES Then
                Dim intMax As Integer
                intMax = cboSettingName.ListCount - 1
                cboSettingName.RemoveItem intMax
            End If
                                                           
            Set mvarTemplate = objTemplateManager.GetTemplateByID(objCurrentItem.Key)
            mvarIsCancel = False
            MousePointer = vbDefault
            Unload Me
        End If
    End If
    
    Exit Sub
    
ErrorHandler:
    
    MousePointer = vbDefault
    MsgBox Err.Description, vbExclamation, MESSAGE_BOX_CAPTION
    
End Sub

Private Sub Form_Load()
    
  If mvarDialogMode = DialogOpen Then
    imgLeftButton(0).Enabled = False
    lblLeftButton(0).Enabled = False
    picLeftButton(0).Enabled = False
  Else
    imgLeftButton(0).Enabled = True
    lblLeftButton(0).Enabled = True
    picLeftButton(0).Enabled = True
  End If
    
    On Error GoTo ErrorHandler
    
    'create objects
    Set objTemplateManager = New TemplateManager
    Set objDragDrop = New DragDrop
    objDragDrop.Init lvwFolder.Hwnd
    
    'prepare UI
    With cboGroup
        .ZOrder vbBringToFront
        .Width = tlbSave.Buttons("ComboBox").Width
        .Top = tlbSave.Buttons("ComboBox").Top
        .Left = tlbSave.Buttons("ComboBox").Left
    End With
    MakeListViewColumn
    PopulateTemplateType
    PopulateOpenedTemplate
    If Not objSelectionHistory Is Nothing And mvarDialogMode <> DialogNew And GetFolderName <> FOLDER_NAME_NEW_EXPORT Then
        Dim strSelectedGroupID As String
        strSelectedGroupID = objSelectionHistory.Item(objSelectionHistory.Count).GroupID
        ShowFolderStructure
        cboGroup.ComboItems.Item(strSelectedGroupID).Selected = True
        PopulateListViewWithFolderContents strSelectedGroupID
        intLastButtonIndex = IIf(GetFolderName = FOLDER_NAME_SHARED_FOLDER, 2, 1)
        HilightPictureBoxMenu picLeftButton(intLastButtonIndex)
        SetToolbar
    Else
        Set objSelectionHistory = New Collection
        SetActiveFolder
    End If
    SetCaption
    cboSettingName.Enabled = (mvarDialogMode = DialogSave)
    mvarIsCancel = True
    
    Exit Sub
    
ErrorHandler:
    
    MsgBox Err.Description, vbExclamation, MESSAGE_BOX_CAPTION
    
End Sub

Private Sub MakeListViewColumn()
    
    With lvwFolder
        .ColumnHeaders.Clear
        .ColumnHeaders.Add , , "Name", 2800
        .ColumnHeaders.Add , , "Type", 2000
        .ColumnHeaders.Add , , "Export Type", 2000
        .ColumnHeaders.Add , , "Modified"
        .ColumnHeaders.Add , , "Created"
        .ColumnHeaders.Add , , "Read Only"
        .ColumnHeaders.Add , , "Description", 2000
    End With

End Sub

'Abstract   : Populate combo box with available template types
Private Sub PopulateTemplateType()
            
    cboType.AddItem "All Template Types"
    
    Dim objContents As Collection
    Set objContents = objTemplateManager.GetRootContents
    
    Dim obj As Object
    For Each obj In objContents
        If TypeOf obj Is TemplateGroup Then
            If obj.GroupName = FOLDER_NAME_NEW_EXPORT Then
                Exit For
            End If
        End If
    Next obj
            
    Set objContents = objTemplateManager.GetTemplateGroupContents(obj)
    For Each obj In objContents
        If TypeOf obj Is Template Then
            If GetComboBoxListIndexByValue(cboType, obj.TemplateType) = -1 Then
                cboType.AddItem obj.TemplateType
            End If
        End If
    Next obj
    
    cboType.ListIndex = 0
    
End Sub

Private Sub SetActiveFolder()

    If mvarDialogMode <> DialogNew Then
        Select Case mvarSelectedFolderType
            Case NewFolder, MyFolder
                picLeftButton_Click 1
            Case SharedFolder
                picLeftButton_Click 2
        End Select
    Else
        picLeftButton_Click 0
    End If
    
End Sub

Private Sub SetCaption()
    
    Select Case mvarDialogMode
        Case DialogOpen
            Caption = FORM_CAPTION_OPEN
            lblGroup.Caption = LABEL_CAPTION_OPEN
            cmdOpen.Caption = "&Open"
        Case DialogSave
            Caption = FORM_CAPTION_SAVE
            lblGroup.Caption = LABEL_CAPTION_SAVE
            cmdOpen.Caption = "&Save"
        Case DialogStart
            Caption = FORM_CAPTION_START
            lblGroup.Caption = LABEL_CAPTION_OPEN
            cmdOpen.Caption = "&Open"
        Case DialogNew
            Caption = FORM_CAPTION_NEW
            lblGroup.Caption = LABEL_CAPTION_OPEN
            cmdOpen.Caption = "&Open" '"&Use"
    End Select
    
End Sub

Private Sub PopulateOpenedTemplate()
    
    If Not objSelectedNames Is Nothing Then
        
        Dim intMax As Integer, i As Integer
        intMax = objSelectedNames.Count
        
        cboSettingName.Clear
        For i = 1 To intMax
            cboSettingName.AddItem objSelectedNames(i)
        Next i
        
    End If
        
End Sub

'Abstract   : Manage enable/disabled of toolbar
Private Sub SetToolbar()
        
    Dim strStatus As String
    strStatus = "1|"
    Select Case mvarSelectedFolderType
    
        Case NewFolder
            strStatus = strStatus & IIf(objSelectionHistory.Count > 1, "1", "0") & "0|0100"
            If objCurrentItem Is Nothing Then
                strStatus = strStatus & "|01"
            Else
                strStatus = strStatus & "|11"
            End If
        
        Case MyFolder, SharedFolder
            strStatus = strStatus & IIf(objSelectionHistory.Count > 1, "1", "0") & "1|"   '1111|1"
            If objCurrentItem Is Nothing Then
                strStatus = strStatus & "00"
                If objCopiedItem Is Nothing Then
                    strStatus = strStatus & "0"
                Else
                    strStatus = strStatus & "1"
                End If
                strStatus = strStatus & "0|01"
            Else
                strStatus = strStatus & "11"
                If objCopiedItem Is Nothing Then
                    strStatus = strStatus & "0"
                Else
                    strStatus = strStatus & "1"
                End If
                strStatus = strStatus & "1|11"
            End If
            
    End Select
    
    SetToolbarButtonStatus tlbSave, strStatus
    
End Sub

Private Sub PopulateListViewWithFolderContents(Optional ByVal GroupID As String = "")
    
    Dim objGroups As Collection
    Dim Item As ListItem, objTemplate As Template, objGroup As TemplateGroup
        
    If GroupID = "" Then
        Set objGroups = objTemplateManager.GetRootContents
    Else
        Set objGroup = objTemplateManager.GetTemplateGroupByID(GroupID)
        Set objGroups = objTemplateManager.GetTemplateGroupContents(objGroup)
    End If
    
    lvwFolder.ListItems.Clear
    cmdOpen.Enabled = False
    If objGroups Is Nothing Then
        Exit Sub
    End If
    If objGroups.Count = 0 Then
        Exit Sub
    End If
        
    Dim blnAddItem As Boolean, lngCount As Long, i As Long, obj As Object
    lngCount = objGroups.Count
    For i = 1 To lngCount
        Set obj = objGroups(i)
        If TypeOf obj Is TemplateGroup Then
            Set objGroup = obj
            If GroupID <> "" _
                Or (objGroup.GroupName <> FOLDER_NAME_NEW_EXPORT _
                And objGroup.GroupName <> FOLDER_NAME_SHARED_FOLDER) Then
                
                AddGroupItem objGroup.GroupID, objGroup.GroupName, objGroup.IsPrivate, ICON_KEY_FOLDER, ICON_KEY_FOLDER
            End If
        ElseIf TypeOf obj Is Template And GroupID <> "" Then
            Set objTemplate = obj
            If objTemplate.RecordType = mvarRecordType Then
                With objTemplate
                    If .TemplateType = cboType.Text Or cboType.ListIndex = 0 Then
                        AddTemplateItem .TemplateID, .CustomName, .TemplateType, .ModifiedDate, .CreatedDate, _
                                                        .ExportFormat, .Description, .IsPrivate, ICON_KEY_TEMPLATE, ICON_KEY_TEMPLATE
                    End If
                End With
            End If
        End If
    Next i
    
    Set objGroups = Nothing
    
    'start with no row selected
    If Not lvwFolder.SelectedItem Is Nothing Then
        lvwFolder.SelectedItem.Selected = False
        'Set objCurrentItem = lvwFolder.SelectedItem
    End If
    
    
End Sub

Private Function AddGroupItem(ByRef GroupID As String, ByRef GroupName As String, ByVal ReadOnly As Boolean, ByRef Icon, ByRef SmallIcon) As ListItem
            
    Dim Item  As ListItem
    Set Item = lvwFolder.ListItems.Add(, GroupID, GroupName, Icon, SmallIcon)
            
    With Item
        .ListSubItems.Add , , "Folder"
        .ListSubItems.Add , , ""
        .ListSubItems.Add , , ""
        .ListSubItems.Add , , ""
        .ListSubItems.Add , , IIf(ReadOnly, "Yes", "No")
        .Tag = LIST_ITEM_TYPE_GROUP
    End With
    
    Set AddGroupItem = Item
            
End Function

Private Function AddTemplateItem(ByVal TemplateID As String, _
    ByVal TemplateName As String, _
    ByVal TemplateType As String, _
    ByVal ModifiedDate As Date, _
    ByVal CreatedDate As Date, _
    ByVal ExportType As String, _
    ByVal Description As String, _
    ByVal ReadOnly As Boolean, _
    ByRef Icon, _
    ByRef SmallIcon _
    ) As ListItem
            
    Dim Item  As ListItem
    Set Item = lvwFolder.ListItems.Add(, TemplateID, TemplateName, Icon, SmallIcon)
            
    With Item
        .ListSubItems.Add , , TemplateType
        .ListSubItems.Add , , ExportType
        .ListSubItems.Add , , Format$(ModifiedDate, LIST_ITEM_DATE_FORMAT)
        .ListSubItems.Add , , Format$(CreatedDate, LIST_ITEM_DATE_FORMAT)
        .ListSubItems.Add , , IIf(ReadOnly, "Yes", "No")
        .ListSubItems.Add , , Description
        .Tag = LIST_ITEM_TYPE_TEMPLATE
    End With
                
    Set AddTemplateItem = Item
    
End Function

Private Sub Form_Resize()
    
    On Error Resume Next
    
    If WindowState = vbMinimized Then
        Exit Sub
    End If
    
    If Width < FORM_SIZE_MIN_WIDTH Then
        Width = FORM_SIZE_MIN_WIDTH
    End If
    
    If Height < FORM_SIZE_MIN_HEIGHT Then
        Height = FORM_SIZE_MIN_HEIGHT
    End If
    
    With picLeftMenu
        .Height = ScaleHeight - .Top - 100
    End With
    
    With lvwFolder
        .Move .Left, .Top, ScaleWidth - .Left - picLeftMenu.Left, ScaleHeight - .Top - 900
    End With
             
    With lblSettingName
        .Move .Left, ScaleHeight - 800
    End With
    
    With picSettingType ' lblSettingType
        .Move .Left, lblSettingName.Top + lblSettingName.Height + 90
    End With
    
    With cboSettingName
        .Move .Left, ScaleHeight - 820, ScaleWidth - 4500
    End With
    
    With cboType
        .Move .Left, cboSettingName.Top + cboSettingName.Height + 80, ScaleWidth - 4500
    End With
    
    With cmdOpen
        .Move ScaleWidth - 1300, ScaleHeight - 820
    End With
    
    With cmdCancel
        .Move ScaleWidth - 1300, cmdOpen.Top + cmdOpen.Height + 30
    End With
    
End Sub

Private Sub Form_Unload(Cancel As Integer)
    
    objDragDrop.StopDrag
    Set objDragDrop = Nothing
    
    Set objSelectedNames = New Collection
    Dim i As Integer
    For i = 0 To cboSettingName.ListCount - 1
        objSelectedNames.Add cboSettingName.List(i)
    Next i
    
End Sub

Private Sub imgLeftButton_Click(Index As Integer)
  If mvarDialogMode = DialogOpen And Index = 0 Then
    Exit Sub
  End If
  
    picLeftButton_Click Index
    
End Sub

Private Sub lblLeftButton_Click(Index As Integer)
  If mvarDialogMode = DialogOpen And Index = 0 Then
    Exit Sub
  End If
    
    If Index < 3 Then
        picLeftButton_Click Index
    End If
    
End Sub

Private Sub lvwFolder_AfterLabelEdit(Cancel As Integer, NewString As String)
    
    On Error GoTo ErrorHandler
    
    If Trim$(NewString) = "" Then
        MsgBox "You must type a name.", vbExclamation, MESSAGE_BOX_CAPTION
        Cancel = 1
        Exit Sub
    End If
    
    If Len(NewString) > 40 Then
        MsgBox "Maximum length for template name is 40 characters.", vbExclamation, MESSAGE_BOX_CAPTION
        Cancel = 1
        Exit Sub
    End If
    
    Select Case lvwFolder.SelectedItem.Tag
        
        Case LIST_ITEM_TYPE_GROUP
            
            Dim objGroup As TemplateGroup
            Set objGroup = objTemplateManager.GetTemplateGroupByID(lvwFolder.SelectedItem.Key)
            If objGroup.IsPrivate Then
                MsgBox "You could not rename a read only folder.", vbExclamation, MESSAGE_BOX_CAPTION
                Cancel = 1
                Exit Sub
            End If
            objGroup.GroupName = NewString
            objTemplateManager.SaveGroup objGroup
            
            cboGroup.ComboItems(objGroup.GroupID).Text = NewString
            
        Case LIST_ITEM_TYPE_TEMPLATE
            
            Dim objTemplate As Template
            Set objTemplate = objTemplateManager.GetTemplateByID(lvwFolder.SelectedItem.Key)
            
            If objTemplate.IsInternal Then
                MsgBox "You could not rename a system template.", vbExclamation, MESSAGE_BOX_CAPTION
                Cancel = 1
                Exit Sub
            End If
            
            If objTemplate.IsPrivate Then
                MsgBox "You could not rename a read only template.", vbExclamation, MESSAGE_BOX_CAPTION
                Cancel = 1
                Exit Sub
            End If
                
            objTemplate.CustomName = NewString
            objTemplateManager.SaveTemplate objTemplate
            
    End Select
    
    Exit Sub
    
ErrorHandler:
            
    Cancel = 1
    MsgBox Err.Description, vbExclamation, MESSAGE_BOX_CAPTION
    
End Sub

Private Sub lvwFolder_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
    
    On Error Resume Next
    lvwFolder.SortKey = ColumnHeader.Index - 1
    lvwFolder.SortOrder = IIf(lvwFolder.SortOrder = lvwAscending, lvwDescending, lvwAscending)

End Sub

Private Sub lvwFolder_DblClick()
                           
    If cmdOpen.Enabled Then
        OpenItem
    End If
    
End Sub

Private Sub OpenGroup(ByVal Item As Object)
        
    On Error GoTo ErrorHandler
    
    PopulateListViewWithFolderContents Item.Key
    Dim objGroup As TemplateGroup
    Set objGroup = objTemplateManager.GetTemplateGroupByID(Item.Key)
    objSelectionHistory.Add objGroup
    cboGroup.ComboItems(Item.Key).Selected = True
    Set objCurrentItem = Nothing
    SetToolbar
    
    Exit Sub
    
ErrorHandler:
    
    MsgBox Err.Description, vbExclamation, MESSAGE_BOX_CAPTION
    
End Sub

'Abstract   : Go up one level higher, return true if there is still upper level, otherwise return false
Private Function GoUpOneLevel() As Boolean
    
    Dim strPreviousGroup As String
    strPreviousGroup = GetParentID
    
    If strPreviousGroup = "" Then
        Exit Function
    End If
            
    If objSelectionHistory.Count = 1 Then
        Exit Function
    Else
        GoUpOneLevel = (objSelectionHistory.Count > 2)
    End If
    
    Dim objGroup As TemplateGroup
    Set objGroup = objTemplateManager.GetTemplateGroupByID(strPreviousGroup)
    PopulateListViewWithFolderContents objGroup.ParentGroupID
    
    cboGroup.Text = objGroup.GroupName
        
    objSelectionHistory.Remove objSelectionHistory.Count
                
    Dim strParentID As String
    strParentID = GetParentID
    
    If strParentID <> "" Then
        Set cboGroup.SelectedItem = cboGroup.ComboItems(GetParentID)
    Else
        Set cboGroup.SelectedItem = cboGroup.ComboItems(1)
    End If
    
    Dim objParent As ListItem
    Set objParent = GetListViewItemByKey(lvwFolder, strPreviousGroup)
    If Not objParent Is Nothing Then
        'objParent.Selected = True
        objParent.EnsureVisible
    End If

    Set objCurrentItem = Nothing
    
End Function

Private Sub lvwFolder_ItemClick(ByVal Item As MSComctlLib.ListItem)
    
    cmdOpen.Enabled = True
    Set objCurrentItem = Item
    SetToolbar
    If mvarDialogMode = DialogSave Then
        If Item.Tag = LIST_ITEM_TYPE_TEMPLATE Then
            cboSettingName.Text = Item.Text
            cmdOpen.Caption = "&Save"
        Else
            cmdOpen.Caption = "&Open"
        End If
    End If
    
End Sub

Private Sub lvwFolder_KeyDown(KeyCode As Integer, Shift As Integer)
    
    On Error GoTo ErrorHandler
    
    If Shift And vbCtrlMask = vbCtrlMask Then
        Select Case UCase$(Chr(KeyCode))
            Case "C"
                If tlbSave.Buttons(TOOLBAR_KEY_COPY).Enabled Then
                    CopyItem
                End If
            Case "V"
                If tlbSave.Buttons(TOOLBAR_KEY_PASTE).Enabled Then
                    PasteItem
                End If
            Case "X"
                If tlbSave.Buttons(TOOLBAR_KEY_CUT).Enabled Then
                    CutItem
                End If
            Case "E"    'export
                ExportItem
        End Select
    Else
        If KeyCode = vbKeyDelete Then
            If tlbSave.Buttons(TOOLBAR_KEY_DELETE).Enabled Then
                DeleteItem
            End If
        End If
    End If
    
    Exit Sub

ErrorHandler:

    MsgBox Err.Description, vbExclamation, MESSAGE_BOX_CAPTION
    
End Sub

Private Sub objDragDrop_FilesDroped(FileNames() As String)
    
    On Error GoTo ErrorHandler
    
    Dim intMax As Integer, i As Integer
    Dim objTemplate As Template
    intMax = UBound(FileNames)
    For i = 0 To intMax
        Set objTemplate = objTemplateManager.ImportTemplateFromFile(FileNames(i), GetParentID)
        With objTemplate
            If .TemplateType = cboType.Text Or cboType.ListIndex = 0 Then
                AddTemplateItem .TemplateID, .CustomName, .TemplateType, .ModifiedDate, .CreatedDate, _
                                    .ExportFormat, .Description, .IsPrivate, ICON_KEY_TEMPLATE, ICON_KEY_TEMPLATE
            End If
        End With
    Next i
    
    Exit Sub
    
ErrorHandler:
    
    MsgBox Err.Description, vbExclamation, MESSAGE_BOX_CAPTION
    
End Sub

'Abstract   : Manage UI when user click buttons (new templates, my templates, or shared templates) to the left of dialog
Private Sub picLeftButton_Click(Index As Integer)
  If mvarDialogMode = DialogOpen And Index = 0 Then
    Exit Sub
  End If
  
    If intLastButtonIndex <> Index Then
        Set objSelectionHistory = Nothing
        Set objSelectionHistory = New Collection
        
        picLeftButton(intLastButtonIndex).BorderStyle = 0
        picLeftButton(intLastButtonIndex).BackColor = vbButtonFace
    End If
        
    Select Case Index
        Case 0
            mvarSelectedFolderType = NewFolder
            cmdOpen.Enabled = ((mvarDialogMode = DialogNew) Or (mvarDialogMode = DialogStart) Or (mvarDialogMode = DialogOpen))
            cboSettingName.Enabled = False
        Case 1
            mvarSelectedFolderType = MyFolder
            cmdOpen.Enabled = True ' ((mvarDialogMode = DialogSave) Or (mvarDialogMode = DialogStart) Or (mvarDialogMode = DialogOpen))
            cboSettingName.Enabled = (mvarDialogMode = DialogSave)
        Case 2
            mvarSelectedFolderType = SharedFolder
            cmdOpen.Enabled = True ' ((mvarDialogMode = DialogSave) Or (mvarDialogMode = DialogStart) Or (mvarDialogMode = DialogOpen))
            cboSettingName.Enabled = (mvarDialogMode = DialogSave)
    End Select
    
    PopulateListViewWithSystemFolder
    ShowFolderStructure
    ResetSelectedFolder
    Set objCurrentItem = Nothing
    
    SetToolbar
    HilightPictureBoxMenu picLeftButton(Index)
    intLastButtonIndex = Index
    
End Sub

Private Sub HilightPictureBoxMenu(ByRef PictureBox As PictureBox)
    
    With PictureBox
        .BorderStyle = 1
        .BackColor = &HD2BDB6
        .ZOrder vbBringToFront
    End With
    
End Sub

Private Sub tlbSave_ButtonClick(ByVal Button As MSComctlLib.Button)
    
    On Error GoTo ErrorHandler
            
    Select Case Button.Key
        
        Case TOOLBAR_KEY_UP
            
            Button.Enabled = GoUpOneLevel
            
        Case TOOLBAR_KEY_NEW_FOLDER
                                                        
            NewGroup
                            
        Case TOOLBAR_KEY_CUT
            
            CutItem
                        
        Case TOOLBAR_KEY_COPY
            
            CopyItem
        
        Case TOOLBAR_KEY_PASTE
            
            PasteItem
            
        Case TOOLBAR_KEY_DELETE
            
            If objCurrentItem Is Nothing Then
                Exit Sub
            End If
            
            DeleteItem
            
        Case TOOLBAR_KEY_PROPERTY
                            
            If objCurrentItem Is Nothing Then
                Exit Sub
            End If
            
            Dim frm As frmDlgProperty
            Set frm = New frmDlgProperty
            
            With frm
                .Location = GetLocationPath
                .TemplateManager = objTemplateManager
                .SelectedItem = GetCurrentObject
                .Show vbModal, Me
                
                If Not .IsCancel Then
                    RefreshListView
                End If
                
            End With
            
            Set frm = Nothing
                                            
    End Select
    
    Exit Sub
    
ErrorHandler:
    
    MousePointer = vbDefault
    MsgBox Err.Description, vbExclamation, MESSAGE_BOX_CAPTION
    
End Sub

Private Sub RefreshListView()
    
    PopulateListViewWithFolderContents GetParentID
        
End Sub

Private Sub tlbSave_ButtonMenuClick(ByVal ButtonMenu As MSComctlLib.ButtonMenu)
    
    Select Case ButtonMenu.Key
    
        Case TOOLBAR_KEY_VIEW_ICON
            lvwFolder.View = lvwIcon
            
        Case TOOLBAR_KEY_VIEW_LIST
            lvwFolder.View = lvwList
        
        Case TOOLBAR_KEY_VIEW_REPORT
            lvwFolder.View = lvwReport
        
        Case TOOLBAR_KEY_VIEW_SMALL_ICON
            lvwFolder.View = lvwSmallIcon
            
    End Select
    
End Sub

Private Sub NewGroup()
    
    Dim frm As frmDlgNewGroup
    
    'ask user a group name, create new group, and refresh the list
    Set frm = New frmDlgNewGroup
    With frm
        .TemplateManager = objTemplateManager
        .ParentGroupID = GetParentID
        .Show vbModal, Me
    End With
    
    If Not frm.IsCancel Then
                                        
        CreateGroup frm.GroupName, frm.IsPrivate, GetParentID
        RefreshListView
        
        Dim objItem As ListItem
        Set objItem = GetListViewItemByText(lvwFolder, frm.GroupName)
                
        If Not objItem Is Nothing Then
                                    
            ShowFolderStructure
            cboGroup.ComboItems(cboGroup.ComboItems.Count).Selected = True
            OpenGroup objItem
                        
        End If
                                                            
    End If
    
    Set frm = Nothing
            
End Sub

Private Sub CopyItem()
    
    blnIsCut = False
    Set objCopiedItem = objCurrentItem
    objCurrentItem.Ghosted = False
    SetToolbar
    
End Sub

Private Sub CutItem()
        
    If IsCurrentFolderReadOnly Then
        Exit Sub
    End If
    
    blnIsCut = True
    Set objCopiedItem = objCurrentItem
    objCurrentItem.Ghosted = True
    SetToolbar
    
End Sub

Private Sub PasteItem()
                    
    If objCopiedItem Is Nothing Then
        Exit Sub
    End If
        
    'get reference to copied item
    If objCopiedItem.Tag = LIST_ITEM_TYPE_GROUP Then
        
        Dim objGroup As TemplateGroup
        Set objGroup = objTemplateManager.GetTemplateGroupByID(objCopiedItem.Key)
                
        If blnIsCut Then
                                                
            'Todo: for cut operation, could not paste to current folder or subfolders
            objGroup.ParentGroupID = GetParentID
            objTemplateManager.SaveGroup objGroup
            
            blnIsCut = False
            
        Else
            
            'If objGroup.ParentGroupID <> GetParentID Then
                objGroup.GroupID = ""
                objGroup.ParentGroupID = GetParentID
                objTemplateManager.SaveGroup objGroup
            'Else
                'TODO : construct name using copy of <name> 999
            'End If
            
        End If
        
        With objGroup
            Set objCurrentItem = AddGroupItem(.GroupID, .GroupName, .IsInternal, ICON_KEY_FOLDER, ICON_KEY_FOLDER)
        End With
        
        ShowFolderStructure
        cboGroup.ComboItems(objCurrentItem.Key).Selected = True
        
    Else
        
        Dim objTemplate As Template
        Set objTemplate = objTemplateManager.GetTemplateByID(objCopiedItem.Key)
        objTemplate.IsInternal = False
        
        If blnIsCut Then
            
            objTemplate.GroupID = GetParentID
            objTemplateManager.SaveTemplate objTemplate
            
            blnIsCut = False
            
        Else
            
            'If objTemplate.GroupID <> GetParentID Then
                
                Dim objView As View
                Set objView = objTemplateManager.LoadView(objTemplate)
                
                objTemplate.TemplateID = ""
                objTemplate.CreatedBy = gstrUserID
                objTemplate.CreatedDate = Now
                objTemplate.GroupID = GetParentID
                
                objTemplateManager.SaveView objView, objTemplate
                
                objView.Terminate
                Set objView = Nothing
                                            
            'Else
            
            'End If
                    
        End If
        
        With objTemplate
            If .TemplateType = cboType.Text Or cboType.ListIndex = 0 Then
                Set objCurrentItem = AddTemplateItem(.TemplateID, .CustomName, .TemplateType, .ModifiedDate, .CreatedDate, _
                                                    .ExportFormat, .Description, .IsPrivate, ICON_KEY_TEMPLATE, ICON_KEY_TEMPLATE)
            End If
        End With
                        
    End If
    
    If Not objCurrentItem Is Nothing Then
        objCurrentItem.Selected = True
    End If
            
    SetToolbar
                    
End Sub

Private Sub DeleteItem()
                
    If objCurrentItem.Tag = LIST_ITEM_TYPE_GROUP Then
        
        Dim objGroup As TemplateGroup
        Set objGroup = objTemplateManager.GetTemplateGroupByID(objCurrentItem.Key)
        If objGroup.IsPrivate Then
            MsgBox "Could not delete, folder is read only.", vbExclamation, MESSAGE_BOX_CAPTION
            Exit Sub
        End If
        If vbYes <> MsgBox("Are you sure you want to delete '" & objCurrentItem.Text & "'?", vbQuestion + vbYesNoCancel, MESSAGE_BOX_CAPTION) Then
            Exit Sub
        End If
        objTemplateManager.DeleteGroup objGroup
        cboGroup.ComboItems.Remove objCurrentItem.Key
        
    Else
        
        Dim objTemplate As Template
        Set objTemplate = objTemplateManager.GetTemplateByID(objCurrentItem.Key)
        If objTemplate.IsPrivate Then
            MsgBox "Could not delete, template is read only.", vbExclamation, MESSAGE_BOX_CAPTION
            Exit Sub
        End If
        If vbYes <> MsgBox("Are you sure you want to delete '" & objCurrentItem.Text & "'?", vbQuestion + vbYesNoCancel, MESSAGE_BOX_CAPTION) Then
            Exit Sub
        End If
        objTemplateManager.DeleteTemplate objTemplate
        
    End If
    
    'remove from list
    lvwFolder.ListItems.Remove objCurrentItem.Key
    Set objCurrentItem = Nothing
    SetToolbar
    
End Sub

Private Sub ExportItem()
    
    On Error GoTo ErrorHandler
    
    If objCurrentItem.Tag = LIST_ITEM_TYPE_TEMPLATE Then
        Dim objTemplate As Template
        Set objTemplate = objTemplateManager.GetTemplateByID(objCurrentItem.Key)
        objTemplateManager.ExportTemplateToFile objTemplate, App.Path & "\" & objTemplate.CustomName & ".XML"
        Set objTemplate = Nothing
    End If
    
    Exit Sub
    
ErrorHandler:
    
End Sub

Private Sub CreateGroup(ByVal GroupName As String, ByVal IsPrivate As Boolean, Optional ByVal ParentGroupID As String = "")
    
    Dim objGroup As TemplateGroup
    Set objGroup = New TemplateGroup
    
    With objGroup
        .GroupName = GroupName
        .IsPrivate = IsPrivate
        .UserID = gstrUserID
        .ParentGroupID = ParentGroupID
    End With
    
    objTemplateManager.SaveGroup objGroup
    
    Set objGroup = Nothing
    
End Sub

Private Function GetParentID() As String
    
    Dim strParentID As String
    If Not objSelectionHistory Is Nothing Then
        If objSelectionHistory.Count > 0 Then
            If TypeOf objSelectionHistory.Item(objSelectionHistory.Count) Is TemplateGroup Then
                strParentID = objSelectionHistory.Item(objSelectionHistory.Count).GroupID
            End If
        End If
    End If
    
    GetParentID = strParentID
    
End Function

'Abstract   : Populate list view with selected system folder and create My Folder if it's not exist yet
Private Sub PopulateListViewWithSystemFolder()
    
    Dim FolderName As String
    FolderName = GetFolderName
    
    Dim objContents As Collection
    Set objContents = objTemplateManager.GetRootContents
    
    If objContents Is Nothing Then
        MsgBox "Contents could not be found, please contact your software vendor.", vbExclamation, MESSAGE_BOX_CAPTION
        Exit Sub
    End If
    
    Dim lngCounter As Long
    lngCounter = objContents.Count
    
    Dim i As Long, objGroup As TemplateGroup
    For i = 1 To lngCounter
        If TypeOf objContents.Item(i) Is TemplateGroup Then
            Set objGroup = objContents.Item(i)
            If UCase$(Trim$(objGroup.GroupName)) = UCase$(Trim$(FolderName)) Then
                Exit For
            End If
        End If
    Next i
    
    If i <= lngCounter Then
        PopulateListViewWithFolderContents objGroup.GroupID
    Else
        Set objGroup = New TemplateGroup
        With objGroup
            .GroupName = FolderName
            .IsInternal = True
            .IsPrivate = False
            .ParentGroupID = ""
            .UserID = gstrUserID
        End With
        objTemplateManager.SaveGroup objGroup
        PopulateListViewWithFolderContents objGroup.GroupID
    End If
    
End Sub

'Abstract   : Return current selected item as a template or group
Private Function GetCurrentObject() As Object
    
    If objCurrentItem.Tag = LIST_ITEM_TYPE_GROUP Then
        Set GetCurrentObject = objTemplateManager.GetTemplateGroupByID(objCurrentItem.Key)
    ElseIf objCurrentItem.Tag = LIST_ITEM_TYPE_TEMPLATE Then
        Set GetCurrentObject = objTemplateManager.GetTemplateByID(objCurrentItem.Key)
    End If
    
End Function

'Abstract   : Show folder structure for system folder to combo image
Private Sub ShowFolderStructure()
        
    Dim FolderName As String
    FolderName = GetFolderName
    
    Dim objContents As Collection
    Dim obj As TemplateGroup
        
    Set obj = GetSystemFolder(FolderName)
    
    If obj Is Nothing Then
        Exit Sub
    End If
    
    Set objContents = New Collection
    objContents.Add obj
    
    cboGroup.ComboItems.Clear
    PopulateComboBoxItem objContents, 0
    
    'for my export, logical name and physical name is different
    If mvarSelectedFolderType = MyFolder Then
        cboGroup.ComboItems.Item(1).Text = FOLDER_NAME_MY_EXPORT
    End If
                
    Set objContents = Nothing
    
End Sub

Private Sub ResetSelectedFolder()
    
    Set cboGroup.SelectedItem = cboGroup.ComboItems.Item(1)
    Set objSelectionHistory = Nothing
    Set objSelectionHistory = New Collection
    Dim objGroup As TemplateGroup
    Set objGroup = objTemplateManager.GetTemplateGroupByID(cboGroup.ComboItems.Item(1).Key)
    objSelectionHistory.Add objGroup
    
End Sub

'Abstract   : Populate combo box with folder structure
Private Sub PopulateComboBoxItem(ByRef Data As Collection, ByVal Indentation As Integer)
    
    Dim obj As Object, objItem As ComboItem
    Dim objChildren As Collection, objGroup As TemplateGroup, blnIsPopulate As Boolean
    
    For Each obj In Data
        
        If TypeOf obj Is TemplateGroup Then
            
            Set objGroup = obj
                        
            If objGroup.GroupID <> "" Then
                blnIsPopulate = True
            Else
                blnIsPopulate = (objGroup.GroupName <> FOLDER_NAME_NEW_EXPORT And objGroup.GroupName <> FOLDER_NAME_SHARED_FOLDER)
            End If
                        
            If blnIsPopulate Then
                
                Set objItem = cboGroup.ComboItems.Add(, objGroup.GroupID, objGroup.GroupName, ICON_KEY_FOLDER, , Indentation)
                
                If objGroup.GroupID <> "" Then
                    Set objChildren = objTemplateManager.GetTemplateGroupContents(obj)
                Else
                    Set objChildren = objTemplateManager.GetRootContents
                End If
                
                If Not objChildren Is Nothing Then
                    PopulateComboBoxItem objChildren, Indentation + 1
                End If
                
            End If
            
        End If
        
    Next obj
    
End Sub

'Abstract   : Return system defined folder (Shared, New, or My Exports)
Private Function GetSystemFolder(ByVal FolderName As String) As TemplateGroup
    
    Dim objContents As Collection
    Set objContents = objTemplateManager.GetRootContents
    
    Dim obj As Object
    For Each obj In objContents
        
        If TypeOf obj Is TemplateGroup Then
            If UCase$(Trim$(obj.GroupName)) = UCase$(Trim$(FolderName)) Then
                Set GetSystemFolder = obj
                Exit Function
            End If
        End If
    
    Next obj
    
End Function

'Abstract   : Return active folder group (new, shared, or my exports)
Private Function GetFolderName() As String
    
    Select Case mvarSelectedFolderType
        
        Case MyFolder
            GetFolderName = gstrUserName
        
        Case NewFolder
            GetFolderName = FOLDER_NAME_NEW_EXPORT
            
        Case SharedFolder
            GetFolderName = FOLDER_NAME_SHARED_FOLDER
            
    End Select
    
End Function

'Abstract   : Return location path for current object
Private Function GetLocationPath() As String
    
    On Error GoTo ErrorHandler
    
    Dim strReturn As String
    
    If Not objSelectionHistory Is Nothing Then
    
        Dim intMax As Integer
        intMax = objSelectionHistory.Count
        
        If intMax > 0 Then
            
            Dim i As Integer
            For i = intMax To 1 Step -1
                
                If strReturn <> "" Then
                    strReturn = "\" & strReturn
                End If
                
                If TypeOf objSelectionHistory.Item(i) Is TemplateGroup Then
                    If intLastButtonIndex = 1 And i = 1 Then
                        strReturn = FOLDER_NAME_MY_EXPORT & strReturn
                    Else
                        strReturn = objSelectionHistory.Item(i).GroupName & strReturn
                    End If
                End If
                
            Next i
        End If
    End If
            
    GetLocationPath = strReturn
    
    Exit Function

ErrorHandler:
    
    GetLocationPath = ""
    
End Function

Private Function IsCurrentFolderReadOnly() As Boolean
    
    Dim strGroupID As String
    strGroupID = GetParentID
    
    Dim objGroup As TemplateGroup
    Set objGroup = objTemplateManager.GetTemplateGroupByID(strGroupID)
    
    If Not objGroup Is Nothing Then
        If objGroup.IsPrivate Then
            IsCurrentFolderReadOnly = True
        End If
    End If
    
End Function
