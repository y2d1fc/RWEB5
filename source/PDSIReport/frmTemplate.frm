VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmTemplate 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Report Templates"
   ClientHeight    =   6465
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   4305
   Icon            =   "frmTemplate.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6465
   ScaleWidth      =   4305
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdDelete 
      Caption         =   "Delete"
      Height          =   375
      Left            =   750
      TabIndex        =   2
      Top             =   5760
      Width           =   1215
   End
   Begin MSComctlLib.ListView lvwTemplates 
      Height          =   4725
      Left            =   150
      TabIndex        =   0
      Top             =   240
      Width           =   3915
      _ExtentX        =   6906
      _ExtentY        =   8334
      LabelWrap       =   -1  'True
      HideSelection   =   -1  'True
      FullRowSelect   =   -1  'True
      _Version        =   393217
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      Appearance      =   1
      NumItems        =   0
   End
   Begin VB.CommandButton CancelButton 
      Cancel          =   -1  'True
      Caption         =   "Close"
      Height          =   375
      Left            =   2700
      TabIndex        =   3
      Top             =   5250
      Width           =   1215
   End
   Begin VB.CommandButton OKButton 
      Caption         =   "Open"
      Height          =   375
      Left            =   750
      TabIndex        =   1
      Top             =   5340
      Width           =   1215
   End
End
Attribute VB_Name = "frmTemplate"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Enum TemplateModeFlags
   tmOpen = 0
   tmDelete = 1
End Enum


Public bOK As Boolean
Public sTemplateID As String
Public iMode As TemplateModeFlags
Public bCurrentGone As Boolean

Dim mMouseDownX As Single
Dim mMouseDownY As Single


Private Sub CancelButton_Click()
   Unload Me
End Sub


Private Sub cmdDelete_Click()
Dim sDeleteID As String
Dim bInTrans As Boolean
Dim idx As Long

   
   On Error GoTo err_handler
   
   If MsgBox("Do you really want to delete the template '" & lvwTemplates.SelectedItem.Text & "'?", vbQuestion + vbYesNo, "Confirm Template Deletion") = vbNo Then
      GoTo exit_sub
   End If
   
   Screen.MousePointer = vbHourglass
   
   sDeleteID = lvwTemplates.SelectedItem.Key
   idx = lvwTemplates.SelectedItem.Index
   
   RWEB_Open
   g_Conn.BeginTrans
   bInTrans = True
      
   If sDeleteID <> "" Then
      If InStr(1, UCase(g_Conn.ConnectionString), "JET.OLEDB") = 0 Then
         NavDeleteForeignKey "RPT_Template", sDeleteID, 0, False, True
      Else
         RWEB_Open
         g_Conn.Execute "DELETE FROM RPT_Template WHERE TemplateID=" & SqlChar(sDeleteID)
         RWEB_Close
      End If
   End If

   RWEB_Open
   g_Conn.CommitTrans
   bInTrans = False
   
   If sDeleteID = sTemplateID Then
      bCurrentGone = True
   End If
   
   lvwTemplates.ListItems.Remove idx 'lvwTemplates.SelectedItem.Index
   
   If lvwTemplates.ListItems.Count = 0 Then
      cmdDelete.Enabled = False
   Else
      If idx > lvwTemplates.ListItems.Count Then
         idx = idx - 1
      End If
      lvwTemplates.ListItems(idx).Selected = True
   End If
   
exit_sub:
   RWEB_Close
   Screen.MousePointer = vbDefault
   Exit Sub
   
err_handler:
   If bInTrans Then
      RWEB_Open
      g_Conn.RollbackTrans
   End If
   Resume exit_sub
End Sub


Private Sub Form_Load()
Dim sSQL As String
Dim oRS As ADODB.Recordset
Dim oListItem As MSComctlLib.ListItem

   bOK = False
   bCurrentGone = False
   
   If iMode = tmOpen Then
      Me.Caption = "Open Report Template"
   ElseIf iMode = tmDelete Then
      Me.Caption = "Delete Report Template"
   End If
   
   With lvwTemplates
      .Appearance = cc3D
      .FullRowSelect = True
      .HideSelection = False
   
      '.View = lvwList
      '.View = lvwIcon
      .View = lvwReport
      .HideColumnHeaders = True
      .ColumnHeaders.Add , , "Available Templates", .Width - (Screen.TwipsPerPixelX * 4)
   End With
   
   RWEB_Open
   
   sSQL = "SELECT TemplateID,TemplateName,ReportTitle "
   sSQL = sSQL & " FROM RPT_Template ORDER BY TemplateName"
   
   Set oRS = New ADODB.Recordset
   oRS.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
   
   If oRS.State = adStateOpen Then
      Do While Not oRS.EOF
         Set oListItem = lvwTemplates.ListItems.Add(, oRS.Fields("TemplateID").Value, oRS.Fields("TemplateName").Value)
         oRS.MoveNext
      Loop
   End If
   
   OKButton.Enabled = False
   OKButton.Visible = False
   cmdDelete.Enabled = False
   cmdDelete.Visible = False
   
   If lvwTemplates.ListItems.Count > 0 Then
      If iMode = tmOpen Then
         lvwTemplates.ListItems(1).Selected = True
         OKButton.Enabled = True
         OKButton.Visible = True
      ElseIf iMode = tmDelete Then
         On Error Resume Next
         lvwTemplates.ListItems(sTemplateID).Selected = True
         If Err.Number <> 0 Then
            lvwTemplates.ListItems(1).Selected = True
         End If
         cmdDelete.Enabled = True
         cmdDelete.Visible = True
      End If
'   Else
'      OKButton.Enabled = False
'      cmdDelete.Enabled = False
   End If
   
   RWEB_Close
   
End Sub


Private Sub Form_Resize()
'   OKButton.Top = (Screen.TwipsPerPixelY * 8)
'   OKButton.Left = Me.ScaleWidth - OKButton.Width - (Screen.TwipsPerPixelX * 8)
'
'   CancelButton.Left = OKButton.Left
'   CancelButton.Top = OKButton.Top + OKButton.Height + (Screen.TwipsPerPixelY * 7)

   CancelButton.Left = Me.ScaleWidth - CancelButton.Width - (Screen.TwipsPerPixelX * 7)
   CancelButton.Top = Me.ScaleHeight - CancelButton.Height - (Screen.TwipsPerPixelY * 7)
   
   With OKButton
      .Move (CancelButton.Left - OKButton.Width - (Screen.TwipsPerPixelX * 7)), CancelButton.Top
      cmdDelete.Move .Left, .Top, .Width, .Height
   End With
   
   lvwTemplates.Left = (Screen.TwipsPerPixelX * 7)
   lvwTemplates.Top = (Screen.TwipsPerPixelY * 7)
   lvwTemplates.Width = Me.ScaleWidth - lvwTemplates.Left - (Screen.TwipsPerPixelY * 7)
   lvwTemplates.Height = OKButton.Top - lvwTemplates.Top - (Screen.TwipsPerPixelY * 7)
   
   lvwTemplates.ColumnHeaders(1).Width = lvwTemplates.Width - (Screen.TwipsPerPixelX * 6)

End Sub


Private Sub lvwTemplates_BeforeLabelEdit(Cancel As Integer)
   Cancel = True
End Sub


Private Sub lvwTemplates_DblClick()

   If iMode <> tmOpen Then
      Exit Sub
   End If
   
   lvwTemplates.DropHighlight = lvwTemplates.HitTest(mMouseDownX, mMouseDownY)
       
   'Make sure we are over a Node
   If Not lvwTemplates.DropHighlight Is Nothing Then
      lvwTemplates.SelectedItem = lvwTemplates.HitTest(mMouseDownX, mMouseDownY)
   
      bOK = True
      sTemplateID = lvwTemplates.SelectedItem.Key
      
      Unload Me
   
   End If
End Sub


Private Sub lvwTemplates_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
   mMouseDownX = x
   mMouseDownY = y
End Sub


Private Sub OKButton_Click()
   bOK = True
   sTemplateID = lvwTemplates.SelectedItem.Key
   
   Unload Me
End Sub
