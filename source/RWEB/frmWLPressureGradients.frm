VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmWLPressureGradients 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Gradients"
   ClientHeight    =   6210
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   9600
   HelpContextID   =   75
   Icon            =   "frmWLPressureGradients.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6210
   ScaleWidth      =   9600
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton btnDelete 
      Caption         =   "&Delete..."
      Height          =   375
      Left            =   90
      TabIndex        =   2
      Top             =   5730
      Width           =   1095
   End
   Begin VB.CommandButton CancelButton 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   8280
      TabIndex        =   1
      Top             =   5730
      Width           =   1215
   End
   Begin VB.CommandButton OKButton 
      Caption         =   "OK"
      Height          =   375
      Left            =   6960
      TabIndex        =   0
      Top             =   5730
      Width           =   1215
   End
   Begin MSComctlLib.ListView lvwGradients 
      Height          =   5535
      Left            =   90
      TabIndex        =   3
      Top             =   90
      Width           =   9405
      _ExtentX        =   16589
      _ExtentY        =   9763
      LabelEdit       =   1
      LabelWrap       =   -1  'True
      HideSelection   =   0   'False
      Checkboxes      =   -1  'True
      FullRowSelect   =   -1  'True
      _Version        =   393217
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      Appearance      =   1
      NumItems        =   0
   End
End
Attribute VB_Name = "frmWLPressureGradients"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Public ReturnOK As Boolean
Public oOrigTrends As PDSIGraphing.CTrendCol

Private colDeleted As Collection



Private Sub btnDelete_Click()
Dim sMsg As String
Dim i As Integer
Dim rpos As Long
  
   On Error GoTo err_handler
  
   sMsg = "Delete this Pressure Gradient?"
   If (MsgBox(sMsg, vbOKCancel, "Gradient Delete") = vbOK) Then
      colDeleted.Add (val(Mid$(lvwGradients.SelectedItem.Key, 2)))
      lvwGradients.ListItems.Remove lvwGradients.SelectedItem.index
   End If
   
exit_sub:
   Exit Sub

err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".btnDelete_Click"
   Resume exit_sub
              
End Sub

Private Sub CancelButton_Click()
   ReturnOK = False
   Unload Me
End Sub

Private Sub Form_Load()
   
   FontFormControls Me
   
   ReturnOK = False
   Set colDeleted = New Collection
   
End Sub

Private Sub OKButton_Click()
Dim oListItem As ListItem
Dim lVar As Long
Dim lItemNo As Long

   On Error GoTo err_handler
   
   'Set visibility
   For Each oListItem In lvwGradients.ListItems
      lItemNo = val(Mid$(oListItem.Key, 2))
      oOrigTrends.Item(lItemNo).Visible = oListItem.CHECKED
   Next
   
   For lVar = 1 To colDeleted.Count  '- 1
      lItemNo = colDeleted(lVar)
      oOrigTrends.Item(lItemNo).Deleted = True
      oOrigTrends.Item(lItemNo).Visible = False
   Next
   
   ReturnOK = True
   Unload Me

   
exit_sub:
   Exit Sub

err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".btnDelete_Click"
   Resume exit_sub
Resume
End Sub


Public Sub InitForm()
Dim oTrend As CTrend
Dim oListItem As ListItem
Dim oSubItem As ListSubItem
Dim oColHeader As ColumnHeader
Dim lVar As Long

   On Error GoTo err_handler
   
   Set colDeleted = New Collection

   'ListView1.ColumnHeaderIcons = 'imgSort
   lvwGradients.ColumnHeaders.Clear
   lvwGradients.ListItems.Clear
   lvwGradients.Visible = True
   
   lvwGradients.View = lvwReport ''vwDatabase
   'If ListView1.View = lvwIcon Then
       lvwGradients.Sorted = False
   'Else
   '    ListView1.Sorted = True
   'End If
   lvwGradients.Arrange = lvwAutoTop
   lvwGradients.LabelWrap = True 'False
   lvwGradients.ToolTipText = "" 'Fart"
   Set oColHeader = lvwGradients.ColumnHeaders.Add(, , "Visible", , lvwColumnLeft)
   'ListView1.ColumnHeaders.Add , , ""  'Empty one
   oColHeader.Width = 645
   
   lvwGradients.ColumnHeaders.Add , , "Label", , lvwColumnLeft  ', "imgTable"
   lvwGradients.ColumnHeaders.Add , , "Top Depth", , lvwColumnRight ', "imgTable"
   lvwGradients.ColumnHeaders.Add , , "Bottom Depth", , lvwColumnRight ', "imgTable"
   lvwGradients.ColumnHeaders.Add , , "Pressure Start", , lvwColumnRight ', "imgTable"
   lvwGradients.ColumnHeaders.Add , , "Pressure End", , lvwColumnRight ', "imgTable"
   lvwGradients.ColumnHeaders.Add , , "Gradient", , lvwColumnRight ', "imgTable"
        

   For lVar = 1 To oOrigTrends.Count
      Set oTrend = oOrigTrends.Item(lVar)
      If Not oTrend.Deleted Then
         Set oListItem = lvwGradients.ListItems.Add(, "Z" & CStr(lVar))
      
         Set oSubItem = oListItem.ListSubItems.Add(, , Format$(oTrend.TrendLabel, "0.00"))
         Set oSubItem = oListItem.ListSubItems.Add(, , Format$(oTrend.PointA.Y, "0.00"))   'Top Depth
         Set oSubItem = oListItem.ListSubItems.Add(, , Format$(oTrend.PointB.Y, "0.00"))    'Bottom Depth
         Set oSubItem = oListItem.ListSubItems.Add(, , Format$(oTrend.PointA.X, "0.00"))    'Pressure Start
         Set oSubItem = oListItem.ListSubItems.Add(, , Format$(oTrend.PointB.X, "0.00"))    'Pressure End
         Set oSubItem = oListItem.ListSubItems.Add(, , Format$(oTrend.Gradient, "0.000"))   'Gradient
      
         oListItem.CHECKED = oTrend.Visible
      End If
   Next
   
exit_sub:
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".InitForm()"
   Resume exit_sub
End Sub
