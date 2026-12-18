VERSION 5.00
Begin VB.Form frmDlgNewGroup 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "New Folder"
   ClientHeight    =   1215
   ClientLeft      =   7515
   ClientTop       =   3075
   ClientWidth     =   7200
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   HelpContextID   =   1
   Icon            =   "frmDlgNewGroup.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1215
   ScaleWidth      =   7200
   ShowInTaskbar   =   0   'False
   Begin VB.CheckBox chkPrivate 
      Caption         =   "For &Private Use Only"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   420
      TabIndex        =   4
      Top             =   2040
      Visible         =   0   'False
      Width           =   2295
   End
   Begin VB.TextBox txtGroupName 
      Height          =   315
      Left            =   1350
      MaxLength       =   40
      TabIndex        =   1
      Top             =   600
      Width           =   4245
   End
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "&Cancel"
      Height          =   345
      Left            =   5760
      TabIndex        =   3
      Top             =   600
      Width           =   1185
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      Default         =   -1  'True
      Height          =   345
      Left            =   5760
      TabIndex        =   2
      Top             =   180
      Width           =   1185
   End
   Begin VB.Label Label1 
      Caption         =   "&Name:"
      Height          =   255
      Index           =   0
      Left            =   240
      TabIndex        =   0
      Top             =   630
      Width           =   1035
   End
End
Attribute VB_Name = "frmDlgNewGroup"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


'Form           : frmNewGroup
'Abstract       : Dialog to input new template group's name
'Author         : Dany Irawan
'Created        : July 11, 2005
'Dependency     : TemplateManager
'Modifications  :

Option Explicit


Private mvarGroupName As String
Private mvarIsPrivate As Boolean
Private mvarIsCancel As Boolean
Private mvarParentGroupID As String

Private mvarTemplateManager As TemplateManagerInterface

Public Property Let TemplateManager(ByVal Value As TemplateManagerInterface)
    Set mvarTemplateManager = Value
End Property

Public Property Get GroupName() As String
    GroupName = mvarGroupName
End Property

Public Property Get IsPrivate() As Boolean
    IsPrivate = mvarIsPrivate
End Property

Public Property Get IsCancel() As Boolean
    IsCancel = mvarIsCancel
End Property

Public Property Get ParentGroupID() As String
    ParentGroupID = mvarParentGroupID
End Property

Public Property Let ParentGroupID(ByVal Value As String)
    mvarParentGroupID = Value
End Property

Private Sub cmdCancel_Click()
    mvarIsCancel = True
    Unload Me
End Sub

Private Sub cmdOK_Click()
        
    If Trim$(txtGroupName.Text) = "" Then
        
        If vbOK <> MsgBox("Please enter a group name.", vbInformation + vbOKCancel, MESSAGE_BOX_CAPTION) Then
            Unload Me
            Exit Sub
        End If
        
        txtGroupName.SetFocus
        Exit Sub
        
    End If
    
    Dim objChildren As Collection
    If mvarParentGroupID <> "" Then
    
        Dim objGroup As TemplateGroup
        Set objGroup = mvarTemplateManager.GetTemplateGroupByID(mvarParentGroupID)
        Set objChildren = mvarTemplateManager.GetTemplateGroupContents(objGroup)
        Set objGroup = Nothing
        
    Else
        
        Set objChildren = mvarTemplateManager.GetRootContents
        
    End If
    
    Dim lngCount As Long
    lngCount = objChildren.Count
    
    Dim i As Long
    For i = 1 To lngCount
        
        If TypeOf objChildren.Item(i) Is TemplateGroup Then
            
            If UCase$(Trim$(objChildren.Item(i).GroupName)) = UCase$(Trim$(txtGroupName.Text)) Then
                If vbOK <> MsgBox("A folder named '" & txtGroupName.Text & "' already exists. Type another name for the folder.", vbInformation + vbOKCancel, MESSAGE_BOX_CAPTION) Then
                    Unload Me
                Else
                    txtGroupName.SetFocus
                End If
                Exit Sub
            End If
                                    
        End If
        
    Next i
            
    mvarIsCancel = False
    mvarGroupName = Trim$(txtGroupName.Text)
    mvarIsPrivate = (chkPrivate.Value = vbChecked)
    
    Set objChildren = Nothing
    
    Unload Me
    
End Sub

Private Sub Form_Load()
    mvarIsCancel = True
End Sub


