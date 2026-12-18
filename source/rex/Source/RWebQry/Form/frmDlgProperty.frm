VERSION 5.00
Begin VB.Form frmDlgProperty 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Property"
   ClientHeight    =   5910
   ClientLeft      =   8205
   ClientTop       =   6345
   ClientWidth     =   5025
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmDlgProperty.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5910
   ScaleWidth      =   5025
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtLocation 
      BackColor       =   &H8000000F&
      BorderStyle     =   0  'None
      Height          =   255
      Left            =   1470
      Locked          =   -1  'True
      TabIndex        =   20
      Top             =   1500
      Width           =   3375
   End
   Begin VB.CommandButton cmdApply 
      Cancel          =   -1  'True
      Caption         =   "&Apply"
      Height          =   345
      Left            =   3750
      TabIndex        =   6
      Top             =   5490
      Width           =   1185
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      Default         =   -1  'True
      Height          =   345
      Left            =   1200
      TabIndex        =   5
      Top             =   5490
      Width           =   1185
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "&Cancel"
      Height          =   345
      Left            =   2490
      TabIndex        =   4
      Top             =   5490
      Width           =   1185
   End
   Begin VB.TextBox txtType 
      BackColor       =   &H8000000F&
      BorderStyle     =   0  'None
      Height          =   255
      Left            =   1470
      Locked          =   -1  'True
      TabIndex        =   3
      Top             =   1170
      Width           =   3375
   End
   Begin VB.TextBox txtItemName 
      Height          =   315
      Left            =   1470
      MaxLength       =   40
      TabIndex        =   1
      Top             =   450
      Width           =   3375
   End
   Begin VB.PictureBox picTemplate 
      BorderStyle     =   0  'None
      Height          =   3105
      Left            =   0
      ScaleHeight     =   3105
      ScaleWidth      =   5025
      TabIndex        =   7
      Top             =   2130
      Width           =   5025
      Begin VB.TextBox txtTemplateModifiedBy 
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
         Height          =   255
         Left            =   1470
         Locked          =   -1  'True
         TabIndex        =   24
         Text            =   "N/A"
         Top             =   960
         Width           =   3165
      End
      Begin VB.TextBox txtTemplateCreatedBy 
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
         Height          =   255
         Left            =   1470
         Locked          =   -1  'True
         TabIndex        =   22
         Text            =   "N/A"
         Top             =   300
         Width           =   3165
      End
      Begin VB.CheckBox chkReadOnly 
         Caption         =   "Read Only"
         Height          =   225
         Left            =   1470
         TabIndex        =   16
         Top             =   2790
         Visible         =   0   'False
         Width           =   1935
      End
      Begin VB.CheckBox chkPrivate 
         Caption         =   "&Read Only"
         Height          =   225
         Left            =   1470
         TabIndex        =   15
         Top             =   2460
         Width           =   1245
      End
      Begin VB.TextBox txtTemplateDesc 
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
         Height          =   765
         Left            =   1470
         Locked          =   -1  'True
         MaxLength       =   250
         MultiLine       =   -1  'True
         TabIndex        =   14
         Text            =   "frmDlgProperty.frx":000C
         Top             =   1290
         Width           =   3375
      End
      Begin VB.TextBox txtTemplateModified 
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
         Height          =   255
         Left            =   1470
         Locked          =   -1  'True
         TabIndex        =   11
         Text            =   "N/A"
         Top             =   630
         Width           =   3165
      End
      Begin VB.TextBox txtTemplateCreated 
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
         Height          =   255
         Left            =   1470
         Locked          =   -1  'True
         TabIndex        =   9
         Text            =   "N/A"
         Top             =   0
         Width           =   3165
      End
      Begin VB.Label Label1 
         Caption         =   "Modified By:"
         Height          =   255
         Index           =   8
         Left            =   180
         TabIndex        =   25
         Top             =   960
         Width           =   1155
      End
      Begin VB.Label Label1 
         Caption         =   "Created By:"
         Height          =   255
         Index           =   6
         Left            =   180
         TabIndex        =   23
         Top             =   300
         Width           =   1155
      End
      Begin VB.Label Label1 
         Caption         =   "Description:"
         Height          =   255
         Index           =   5
         Left            =   180
         TabIndex        =   13
         Top             =   1290
         Width           =   1155
      End
      Begin VB.Label lblAttribute 
         Caption         =   "Attribute:"
         Height          =   255
         Left            =   180
         TabIndex        =   12
         Top             =   2460
         Width           =   1425
      End
      Begin VB.Line Line1 
         BorderColor     =   &H00808080&
         BorderStyle     =   6  'Inside Solid
         Index           =   4
         X1              =   150
         X2              =   4790
         Y1              =   2220
         Y2              =   2220
      End
      Begin VB.Label Label1 
         Caption         =   "Modified:"
         Height          =   255
         Index           =   3
         Left            =   180
         TabIndex        =   10
         Top             =   630
         Width           =   1155
      End
      Begin VB.Label Label1 
         Caption         =   "Created:"
         Height          =   255
         Index           =   2
         Left            =   180
         TabIndex        =   8
         Top             =   0
         Width           =   1155
      End
      Begin VB.Line Line1 
         BorderColor     =   &H00FFFFFF&
         BorderWidth     =   2
         Index           =   5
         X1              =   165
         X2              =   4790
         Y1              =   2235
         Y2              =   2235
      End
   End
   Begin VB.PictureBox picGroup 
      BorderStyle     =   0  'None
      Height          =   3105
      Left            =   0
      ScaleHeight     =   3105
      ScaleWidth      =   5025
      TabIndex        =   17
      Top             =   2130
      Width           =   5025
      Begin VB.TextBox txtGroupCreatedBy 
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
         Height          =   255
         Left            =   1470
         Locked          =   -1  'True
         TabIndex        =   26
         Text            =   "abc"
         Top             =   0
         Width           =   3165
      End
      Begin VB.CheckBox chkPrivateGroup 
         Caption         =   "&Read Only"
         Height          =   225
         Left            =   1440
         TabIndex        =   18
         Top             =   690
         Width           =   1245
      End
      Begin VB.Label Label1 
         Caption         =   "Created By:"
         Height          =   255
         Index           =   9
         Left            =   180
         TabIndex        =   27
         Top             =   0
         Width           =   1425
      End
      Begin VB.Line Line1 
         BorderColor     =   &H00808080&
         BorderStyle     =   6  'Inside Solid
         Index           =   6
         X1              =   150
         X2              =   4790
         Y1              =   420
         Y2              =   420
      End
      Begin VB.Label Label1 
         Caption         =   "Attribute:"
         Height          =   255
         Index           =   7
         Left            =   180
         TabIndex        =   19
         Top             =   690
         Width           =   1425
      End
      Begin VB.Line Line1 
         BorderColor     =   &H00FFFFFF&
         BorderWidth     =   2
         Index           =   7
         X1              =   165
         X2              =   4790
         Y1              =   435
         Y2              =   435
      End
   End
   Begin VB.Label Label1 
      Caption         =   "Location:"
      Height          =   255
      Index           =   4
      Left            =   180
      TabIndex        =   21
      Top             =   1500
      Width           =   1125
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00808080&
      BorderStyle     =   6  'Inside Solid
      Index           =   2
      X1              =   180
      X2              =   4820
      Y1              =   1950
      Y2              =   1950
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00808080&
      BorderStyle     =   6  'Inside Solid
      Index           =   1
      X1              =   180
      X2              =   4820
      Y1              =   930
      Y2              =   930
   End
   Begin VB.Label Label1 
      Caption         =   "Type:"
      Height          =   255
      Index           =   1
      Left            =   180
      TabIndex        =   2
      Top             =   1170
      Width           =   1125
   End
   Begin VB.Label Label1 
      Caption         =   "Item Name:"
      Height          =   255
      Index           =   0
      Left            =   180
      TabIndex        =   0
      Top             =   480
      Width           =   1125
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00FFFFFF&
      BorderWidth     =   2
      Index           =   0
      X1              =   195
      X2              =   4820
      Y1              =   945
      Y2              =   945
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00FFFFFF&
      BorderWidth     =   2
      Index           =   3
      X1              =   195
      X2              =   4820
      Y1              =   1965
      Y2              =   1965
   End
End
Attribute VB_Name = "frmDlgProperty"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const FORMAT_DATE As String = "dddd, MMMM dd, yyyy hh:mm:ss"

Private mvarTemplateManager As TemplateManagerInterface
Private mvarSelectedItem As Object
Private mvarIsCancel As Boolean
Private mvarLocation As String

Private blnIsViewOnly As Boolean

Public Property Let SelectedItem(ByVal Value As Object)
    Set mvarSelectedItem = Value
End Property

Public Property Let TemplateManager(ByRef Value As TemplateManagerInterface)
    Set mvarTemplateManager = Value
End Property

Public Property Get IsCancel() As Boolean
    IsCancel = mvarIsCancel
End Property

Public Property Let Location(ByVal Value As String)
    mvarLocation = Value
End Property

Private Sub chkPrivate_Click()
    cmdApply.Enabled = True
End Sub

Private Sub chkPrivateGroup_Click()
    cmdApply.Enabled = True
End Sub

Private Sub chkReadOnly_Click()
    cmdApply.Enabled = True
End Sub

Private Sub cmdApply_Click()
    
    On Error GoTo ErrorHandler
    
    If EntryIsValid Then
        SaveItem
        cmdApply.Enabled = False
    End If
    
    Exit Sub
    
ErrorHandler:
    
    MsgBox Err.Description, vbExclamation, MESSAGE_BOX_CAPTION
    
End Sub

Private Sub SaveItem()
    
    If TypeOf mvarSelectedItem Is Template Then
        
        Dim objTemplate As Template
        Set objTemplate = mvarSelectedItem
        
        objTemplate.CustomName = Trim$(txtItemName.Text)
        objTemplate.IsPrivate = (chkPrivate.Value = vbChecked)
        objTemplate.IsReadOnly = (chkReadOnly.Value = vbChecked)
        objTemplate.Description = Trim$(txtTemplateDesc.Text)
        objTemplate.ModifiedBy = gstrUserID
        objTemplate.ModifiedDate = Now
        
        mvarTemplateManager.SaveTemplate objTemplate
        
    ElseIf TypeOf mvarSelectedItem Is TemplateGroup Then
        
        Dim objGroup As TemplateGroup
        Set objGroup = mvarSelectedItem
        
        objGroup.GroupName = Trim$(txtItemName.Text)
        objGroup.IsPrivate = (chkPrivateGroup.Value = vbChecked)
        
        mvarTemplateManager.SaveGroup objGroup
        
    End If
    
End Sub

Private Sub cmdCancel_Click()
    
    mvarIsCancel = True
    Unload Me
    
End Sub

Private Sub cmdOK_Click()
                
    On Error GoTo ErrorHandler
    
    If blnIsViewOnly Then
        Unload Me
    Else
        If EntryIsValid Then
            mvarIsCancel = False
            SaveItem
            Unload Me
        End If
    End If
    
    Exit Sub

ErrorHandler:

    MsgBox Err.Description, vbExclamation, MESSAGE_BOX_CAPTION
    
End Sub

Private Function EntryIsValid() As Boolean
            
    EntryIsValid = False
    
    If Trim$(txtItemName.Text) = "" Then
        MsgBox "Please enter a name.", vbExclamation, MESSAGE_BOX_CAPTION
        txtItemName.SetFocus
        Exit Function
    End If
    
    EntryIsValid = True
    
End Function

Private Sub Form_Load()
    
    mvarIsCancel = True
    txtLocation.Text = mvarLocation
    
    If TypeOf mvarSelectedItem Is Template Then
            
        Caption = mvarSelectedItem.CustomName & " " & "Properties"
        picTemplate.Visible = True
        picGroup.Visible = False
        ShowTemplate
        
    ElseIf TypeOf mvarSelectedItem Is TemplateGroup Then
        
        Caption = mvarSelectedItem.GroupName & " " & "Properties"
        picTemplate.Visible = False
        picGroup.Visible = True
        ShowTemplateGroup
        
    End If
    
    cmdApply.Enabled = Not blnIsViewOnly
    
End Sub

'Abstract   : Show selected template to UI
Private Sub ShowTemplate()

    Dim objTemplate As Template
    Set objTemplate = mvarSelectedItem
    
    Dim objUserManager As UserManager
    Set objUserManager = New UserManager
    
    With objTemplate
        
        txtItemName.Text = .CustomName
        txtType.Text = .TemplateType ' "Template"
        txtTemplateCreated.Text = Format$(.CreatedDate, FORMAT_DATE)
        txtTemplateModified.Text = Format$(.ModifiedDate, FORMAT_DATE)
        chkPrivate.Value = IIf(.IsPrivate, vbChecked, vbUnchecked)
        txtTemplateDesc.Text = .Description
                
        'show user name
        Dim objUser As User
        If Not objUser Is Nothing Then
            Set objUser = objUserManager.GetUserByID(.CreatedBy)
            txtTemplateCreatedBy.Text = objUser.UserName
        End If
        Set objUser = objUserManager.GetUserByID(.ModifiedBy)
        If Not objUser Is Nothing Then
            txtTemplateModifiedBy.Text = objUser.UserName
            Set objUser = Nothing
        End If
        
        lblAttribute.Visible = Not .IsInternal
        chkPrivate.Visible = Not .IsInternal
        chkPrivate.Enabled = (gstrUserID = .CreatedBy)
        
        If .IsInternal Or .IsPrivate Then
            SetTextBoxReadOnly txtItemName
            SetTextBoxReadOnly txtTemplateDesc
        Else
            SetTextBoxReadWrite txtItemName
            SetTextBoxReadWrite txtTemplateDesc
        End If
        
        blnIsViewOnly = (.IsInternal) Or ((.IsPrivate) And (gstrUserID <> .CreatedBy))
        
    End With
    
    Set objUserManager = Nothing
    Set objTemplate = Nothing
    
End Sub

'Abstract   : Show selected template group to UI
Private Sub ShowTemplateGroup()
    
    Dim objGroup As TemplateGroup
    Set objGroup = mvarSelectedItem
        
    Dim objUserManager As UserManager
    Set objUserManager = New UserManager
    
    With objGroup
    
        txtItemName.Text = .GroupName
        txtType.Text = "Folder"
        chkPrivateGroup.Value = IIf(.IsPrivate, vbChecked, vbUnchecked)
        Dim objUser As User
        Set objUser = objUserManager.GetUserByID(.UserID)
        If Not objUser Is Nothing Then
            txtGroupCreatedBy.Text = objUser.UserName
            Set objUser = Nothing
        End If
        
        If .IsInternal Or .IsPrivate Then
            SetTextBoxReadOnly txtItemName
        Else
            SetTextBoxReadWrite txtItemName
        End If
        
        chkPrivateGroup.Enabled = (gstrUserID = .UserID)
        blnIsViewOnly = (.IsInternal) Or ((.IsPrivate) And (gstrUserID <> .UserID))
        
    End With
    
    Set objUserManager = Nothing
    
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Set mvarSelectedItem = Nothing
End Sub

Private Sub txtItemName_Change()
    If Not blnIsViewOnly Then
        cmdApply.Enabled = True
    End If
End Sub


