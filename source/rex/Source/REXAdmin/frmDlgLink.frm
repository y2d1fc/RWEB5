VERSION 5.00
Begin VB.Form frmDlgLink 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Link Properties"
   ClientHeight    =   3165
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6345
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmDlgLink.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3165
   ScaleWidth      =   6345
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtSeq 
      Height          =   315
      Left            =   2220
      TabIndex        =   0
      Text            =   "1"
      Top             =   420
      Width           =   675
   End
   Begin VB.ComboBox cboForeignField 
      Height          =   315
      Left            =   2220
      Style           =   2  'Dropdown List
      TabIndex        =   9
      Top             =   1860
      Width           =   3465
   End
   Begin VB.ComboBox cboPrimaryField 
      Height          =   315
      Left            =   2220
      Style           =   2  'Dropdown List
      TabIndex        =   7
      Top             =   1140
      Width           =   3465
   End
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "&Cancel"
      Height          =   345
      Left            =   4890
      TabIndex        =   6
      Top             =   2640
      Width           =   1185
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      Height          =   345
      Left            =   3600
      TabIndex        =   5
      Top             =   2640
      Width           =   1185
   End
   Begin VB.ComboBox cboForeignTable 
      Height          =   315
      Left            =   2220
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   1500
      Width           =   3465
   End
   Begin VB.ComboBox cboPrimaryTable 
      Height          =   315
      Left            =   2220
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   780
      Width           =   3465
   End
   Begin VB.Label Label1 
      Caption         =   "Sequence:"
      Height          =   255
      Index           =   4
      Left            =   720
      TabIndex        =   11
      Top             =   450
      Width           =   1305
   End
   Begin VB.Label Label1 
      Caption         =   "Foreign Field:"
      Height          =   255
      Index           =   3
      Left            =   720
      TabIndex        =   10
      Top             =   1890
      Width           =   1305
   End
   Begin VB.Label Label1 
      Caption         =   "Primary Field:"
      Height          =   255
      Index           =   2
      Left            =   720
      TabIndex        =   8
      Top             =   1170
      Width           =   1305
   End
   Begin VB.Label Label1 
      Caption         =   "Foreign Table:"
      Height          =   255
      Index           =   1
      Left            =   720
      TabIndex        =   3
      Top             =   1530
      Width           =   1305
   End
   Begin VB.Label Label1 
      Caption         =   "Primary Table:"
      Height          =   255
      Index           =   0
      Left            =   720
      TabIndex        =   2
      Top             =   810
      Width           =   1305
   End
End
Attribute VB_Name = "frmDlgLink"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mvarTables As Collection
Private mvarIsCancel As Boolean
Private mvarLink As ViewTableLink
Private mvarPrimaryTable As ViewTable
Private mvarForeignTable As ViewTable
Private mvarQueryExport As QueryExport

Private objLinkMngr As ViewTableLinkManager

Public Sub Init(ByRef QueryExport As QueryExport, ByRef Link As ViewTableLink, ByRef Tables As Collection, Optional ByRef PrimaryTable As ViewTable, Optional ByRef ForeignTable As ViewTable)
    
    Set mvarQueryExport = QueryExport
    Set mvarLink = Link
    Set mvarTables = Tables
    Set objLinkMngr = mvarQueryExport.GetViewTableLinkManager()
    Set mvarPrimaryTable = PrimaryTable
    Set mvarForeignTable = ForeignTable
    
End Sub

Public Property Get IsCancel() As Boolean
    IsCancel = mvarIsCancel
End Property

Public Property Get Link() As ViewTableLink
    Set Link = mvarLink
End Property

Private Sub cboForeignTable_Click()
    CollectionOfFieldToComboBox mvarTables(cboForeignTable.List(cboForeignTable.ListIndex)).GetViewTableFields, cboForeignField
End Sub

Private Sub cboPrimaryTable_Click()
    CollectionOfFieldToComboBox mvarTables(cboPrimaryTable.List(cboPrimaryTable.ListIndex)).GetViewTableFields, cboPrimaryField
End Sub

Private Sub cmdCancel_Click()
    Unload Me
End Sub

Private Sub cmdOK_Click()
    
    On Error GoTo ErrorHandler
    
    If Trim$(txtSeq.Text) = "" Then
        MsgBox "Please enter sequence.", vbExclamation, MESSAGE_BOX_CAPTION
        txtSeq.SetFocus
        Exit Sub
    End If
    
    If Not IsNumeric(txtSeq.Text) Then
        MsgBox "Sequence should be numeric.", vbExclamation, MESSAGE_BOX_CAPTION
        txtSeq.SetFocus
        Exit Sub
    End If
    
    If cboPrimaryTable.ListIndex = -1 Then
        MsgBox "Please enter primary table.", vbExclamation, MESSAGE_BOX_CAPTION
        cboPrimaryTable.SetFocus
        Exit Sub
    End If
    
    If cboPrimaryField.ListIndex = -1 Then
        MsgBox "Please enter primary field.", vbExclamation, MESSAGE_BOX_CAPTION
        cboPrimaryField.SetFocus
        Exit Sub
    End If
    
    If cboForeignTable.ListIndex = -1 Then
        MsgBox "Please enter foreign table.", vbExclamation, MESSAGE_BOX_CAPTION
        cboForeignTable.SetFocus
        Exit Sub
    End If
    
    If cboForeignField.ListIndex = -1 Then
        MsgBox "Please enter foreign field.", vbExclamation, MESSAGE_BOX_CAPTION
        cboForeignField.SetFocus
        Exit Sub
    End If
        
    With mvarLink
        .Sequence = CInt(txtSeq.Text)
        .PrimaryTable = mvarTables(cboPrimaryTable.Text)
        .PrimaryField = cboPrimaryField.Text
        .ForeignTable = mvarTables(cboForeignTable.Text)
        .ForeignField = cboForeignField.Text
    End With
        
    objLinkMngr.SaveLink mvarLink
    
    mvarIsCancel = False
    Unload Me
            
    Exit Sub
    
ErrorHandler:
    
    MsgBox Err.Description, vbExclamation, MESSAGE_BOX_CAPTION
    
End Sub

Private Sub Form_Load()
        
    mvarIsCancel = True
    CollectionOfTableToComboBox mvarTables, cboPrimaryTable
    CollectionOfTableToComboBox mvarTables, cboForeignTable
    
    If mvarLink.LinkID <> "" Then
        txtSeq.Text = mvarLink.Sequence
        cboPrimaryTable.ListIndex = GetComboBoxListIndexByValue(cboPrimaryTable, mvarLink.PrimaryTable.TableAlias)
        CollectionOfFieldToComboBox mvarLink.PrimaryTable.GetViewTableFields, cboPrimaryField
        cboPrimaryField.ListIndex = GetComboBoxListIndexByValue(cboPrimaryField, mvarLink.PrimaryField)
        cboForeignTable.ListIndex = GetComboBoxListIndexByValue(cboForeignTable, mvarLink.ForeignTable.TableAlias)
        CollectionOfFieldToComboBox mvarLink.ForeignTable.GetViewTableFields, cboForeignField
        cboForeignField.ListIndex = GetComboBoxListIndexByValue(cboForeignField, mvarLink.ForeignField)
    Else
        If Not mvarPrimaryTable Is Nothing Then
            cboPrimaryTable.ListIndex = GetComboBoxListIndexByValue(cboPrimaryTable, mvarPrimaryTable.TableAlias)
            CollectionOfFieldToComboBox mvarPrimaryTable.GetViewTableFields, cboPrimaryField
            cboPrimaryField.ListIndex = GetComboBoxListIndexByValue(cboPrimaryField, mvarPrimaryTable.KeyField)
            cboPrimaryTable.Enabled = False
        ElseIf Not mvarForeignTable Is Nothing Then
            cboForeignTable.ListIndex = GetComboBoxListIndexByValue(cboForeignTable, mvarForeignTable.TableAlias)
            CollectionOfFieldToComboBox mvarForeignTable.GetViewTableFields, cboForeignField
            'cboForeignField.ListIndex = GetComboBoxListIndexByValue(cboForeignField, mvarForeignTable.KeyField)
            cboForeignTable.Enabled = False
        Else
            cboPrimaryTable.ListIndex = -1
            cboPrimaryField.ListIndex = -1
            cboForeignTable.ListIndex = -1
            cboForeignField.ListIndex = -1
        End If
        
        Caption = Caption & " - New Link"
    End If
    
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Set objLinkMngr = Nothing
End Sub
