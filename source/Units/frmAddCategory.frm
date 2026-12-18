VERSION 5.00
Object = "{0D6234D1-DBA2-11D1-B5DF-0060976089D0}#6.0#0"; "todg6.ocx"
Begin VB.Form frmAddCategory 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Unit Of Measure Categories"
   ClientHeight    =   6090
   ClientLeft      =   30
   ClientTop       =   330
   ClientWidth     =   4185
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmAddCategory.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6090
   ScaleWidth      =   4185
   StartUpPosition =   2  'CenterScreen
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
   Begin VB.PictureBox Picture1 
      Align           =   1  'Align Top
      Height          =   390
      Left            =   0
      ScaleHeight     =   330
      ScaleWidth      =   4125
      TabIndex        =   1
      Top             =   0
      Width           =   4185
      Begin VB.CommandButton cmdDelete 
         Caption         =   "Delete"
         Height          =   345
         Left            =   1530
         TabIndex        =   3
         Top             =   0
         Width           =   612
      End
      Begin VB.CommandButton cmdClose 
         Caption         =   "Close"
         Height          =   345
         Left            =   3510
         TabIndex        =   2
         Top             =   0
         Width           =   612
      End
   End
   Begin TrueOleDBGrid60.TDBGrid TDBGUnits 
      Align           =   1  'Align Top
      Height          =   6015
      Left            =   0
      OleObjectBlob   =   "frmAddCategory.frx":0442
      TabIndex        =   0
      Top             =   390
      Width           =   4185
   End
End
Attribute VB_Name = "frmAddCategory"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim bDataChanged As Boolean
Dim mNextId As Long
Dim rs_Clone As ADODB.Recordset

Private Function NextId() As Long
  NextId = mNextId + 1
End Function


Private Sub cmdCancel_Click()
  Unload Me
End Sub

Private Sub cmdClose_Click()
  Unload Me
End Sub

Private Sub cmdDelete_Click()
  frmSetCategoryUnits.rs_shape.Delete
  With frmSetCategoryUnits
      .cnn.Open
      .rs_shape.ActiveConnection = .cnn
      .rs_shape.UpdateBatch
      .cnn.Close
      Set .rs_shape.ActiveConnection = Nothing
      .RefetchData
      Set rs_Clone = .rs_shape.Clone
      tdbgUnits.DataSource = .rs_shape
  End With
  bDataChanged = False
End Sub

Private Sub Form_Load()
  Dim rs As ADODB.Recordset
  Dim cn As ADODB.Connection
  Dim ssql As String
  
  ssql = "Select Max([Unit_Cat_Id]) as MaxOfId from LU_Unit_Categories"
  
  Set rs = New ADODB.Recordset
  Set cn = New ADODB.Connection
  
  Set cn = frmSetCategoryUnits.cnn
  cn.Open
  rs.Open ssql, cn, adOpenForwardOnly, adLockReadOnly, adCmdText
  
  If rs.EOF Then mNextId = 0
  If IsNull(rs![MaxOfId]) Then
    mNextId = 0
  Else
    mNextId = rs![MaxOfId]
  End If
  
 'TDBGUnits.Columns(0) = NextId
  
  Set rs.ActiveConnection = Nothing
  Set rs = Nothing
  cn.Close
  Set cn = Nothing
  
  Set rs_Clone = New ADODB.Recordset
  Set rs_Clone = frmSetCategoryUnits.rs_shape.Clone
  
  tdbgUnits.DataSource = frmSetCategoryUnits.rs_shape
     
    
End Sub

Private Sub Form_Resize()
  If WindowState <> vbMinimized Then
    tdbgUnits.Move 0, Picture1.Height, _
      Me.ScaleWidth, Me.ScaleHeight - Picture1.Height
  End If
End Sub





Private Sub Form_Unload(Cancel As Integer)
  If bDataChanged Then
    With frmSetCategoryUnits
      .cnn.Open
      .rs_shape.ActiveConnection = .cnn
      .rs_shape.UpdateBatch
      .cnn.Close
      Set .rs_shape.ActiveConnection = Nothing
      .RefetchData
    End With
  End If
End Sub

Private Sub tdbgUnits_BeforeColUpdate(ByVal ColIndex As Integer, OldValue As Variant, Cancel As Integer)
   Dim rs As ADODB.Recordset
   
   If ColIndex <> 1 Then Exit Sub
   
   If tdbgUnits.AddNewMode = dbgAddNewPending Then
     
     
     With frmSetCategoryUnits
       rs_Clone.Filter = "[Unit_Cat_Name]='" & tdbgUnits.Columns(ColIndex) & "'"
       If Not rs_Clone.EOF Then
         MsgBox "This category already exists.", vbOKOnly, "Can't Create Record"
         Cancel = False
         tdbgUnits.Columns(1).Value = OldValue
       Else
         tdbgUnits.Columns(0).Value = NextId() ' create new primary key
         .rs_shape![Unit_Cat_Id] = tdbgUnits.Columns(0).Value
         .rs_shape![Unit_Cat_Name] = tdbgUnits.Columns(1)
         .rs_shape.Update
         bDataChanged = True
       End If
     End With
   Else
     If Len(Trim(tdbgUnits.Columns(1).Text)) = 0 Then
       MsgBox "Category must not be empty.", vbOKOnly, "Can't Create Record"
       Cancel = False
       tdbgUnits.Columns(1).Value = OldValue
     ElseIf frmSetCategoryUnits.rs_shape![Unit_Cat_Id] = 0 Then
       MsgBox "You cannot edit this category.", vbOKOnly, "Validation Error"
       Cancel = False
       tdbgUnits.Columns(1).Value = OldValue
     Else
       With frmSetCategoryUnits
         rs_Clone.Filter = "[Unit_Cat_Name]='" & tdbgUnits.Columns(ColIndex) & "'"
         If Not rs_Clone.EOF Then
           If rs_Clone![LU_Id] = tdbgUnits.Columns(0).Value Then
             rs_Clone.Filter = "[Unit_Cat_Name]='" & tdbgUnits.Columns(ColIndex) & "'"
             If Not rs_Clone.EOF Then
               MsgBox "This category already exists.", vbOKOnly, "Can't Create Record"
               Cancel = False
               tdbgUnits.Columns(1).Value = OldValue
             End If
           End If
         Else
           .rs_shape![Unit_Cat_Name] = tdbgUnits.Columns(1)
           .rs_shape.Update
           bDataChanged = True
         End If
         Set rs = Nothing
       End With
     End If
   End If
      
End Sub



Private Sub TDBGUnits_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
' test if delete buttons can be enabled
 '  are there any units assigned to category?
    With frmSetCategoryUnits
      Set .rs_unit = .rs_shape.Fields("Units").Value
      cmdDelete.Enabled = .rs_unit.RecordCount = 0 And _
      .rs_shape![Unit_Cat_Id] <> 0
    End With
  
    
End Sub

Private Sub TDBGUnits_SelChange(Cancel As Integer)
  tdbgUnits.SetFocus
End Sub

