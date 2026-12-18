VERSION 5.00
Object = "{00028CDA-0000-0000-0000-000000000046}#6.0#0"; "tdbg6.ocx"
Begin VB.Form frmExport 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Export Wizard"
   ClientHeight    =   6510
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   8490
   Icon            =   "frmExport.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6510
   ScaleWidth      =   8490
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CheckBox chkSingleRow 
      Alignment       =   1  'Right Justify
      Caption         =   "Single Row Lithology"
      Height          =   315
      Left            =   4440
      TabIndex        =   22
      Top             =   1920
      Width           =   1935
   End
   Begin VB.CommandButton cmdRemove 
      Caption         =   "<<"
      Height          =   345
      Left            =   4050
      TabIndex        =   21
      ToolTipText     =   "Remove from export"
      Top             =   4080
      Width           =   375
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   ">>"
      Height          =   345
      Left            =   4050
      TabIndex        =   20
      ToolTipText     =   "Add to export"
      Top             =   3600
      Width           =   375
   End
   Begin VB.PictureBox picInfo 
      Align           =   1  'Align Top
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   885
      Left            =   0
      ScaleHeight     =   885
      ScaleWidth      =   8490
      TabIndex        =   17
      Top             =   0
      Width           =   8490
      Begin VB.Label lblExportStep 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Select Export Options"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   360
         TabIndex        =   19
         Top             =   180
         Width           =   1860
      End
      Begin VB.Label lblExportInfo 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Select the export options."
         Height          =   195
         Left            =   690
         TabIndex        =   18
         Top             =   420
         Width           =   1800
      End
   End
   Begin VB.CommandButton cmdNext 
      Caption         =   "Next >"
      Height          =   345
      Left            =   5670
      TabIndex        =   1
      Top             =   6000
      Width           =   1125
   End
   Begin VB.CheckBox chkUnits 
      Alignment       =   1  'Right Justify
      Caption         =   "Include Units"
      Height          =   315
      Left            =   4440
      TabIndex        =   16
      Top             =   1650
      Width           =   1935
   End
   Begin VB.CheckBox chkHeader 
      Alignment       =   1  'Right Justify
      Caption         =   "Include Header"
      Height          =   315
      Left            =   4440
      TabIndex        =   15
      Top             =   1380
      Value           =   1  'Checked
      Width           =   1935
   End
   Begin TrueDBGrid60.TDBGrid dbgColumnExport 
      Height          =   3135
      Left            =   4470
      OleObjectBlob   =   "frmExport.frx":000C
      TabIndex        =   12
      Top             =   2520
      Width           =   3885
   End
   Begin TrueDBGrid60.TDBGrid dbgColumnAvailable 
      Height          =   3135
      Left            =   120
      OleObjectBlob   =   "frmExport.frx":1DE5
      TabIndex        =   11
      Top             =   2520
      Width           =   3885
   End
   Begin VB.ComboBox cboDepthColumn 
      Height          =   315
      Left            =   1260
      Style           =   2  'Dropdown List
      TabIndex        =   9
      Top             =   1080
      Width           =   2925
   End
   Begin VB.ComboBox cboDelimiter 
      Height          =   315
      Left            =   6150
      Style           =   2  'Dropdown List
      TabIndex        =   7
      Top             =   1050
      Width           =   1635
   End
   Begin VB.TextBox txtDepth 
      Height          =   315
      Index           =   1
      Left            =   1260
      TabIndex        =   6
      Top             =   1800
      Width           =   1605
   End
   Begin VB.TextBox txtDepth 
      Height          =   315
      Index           =   0
      Left            =   1260
      TabIndex        =   4
      Top             =   1440
      Width           =   1605
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   345
      Left            =   6930
      TabIndex        =   2
      Top             =   6000
      Width           =   1125
   End
   Begin VB.CommandButton cmdBack 
      Caption         =   "< Back"
      Height          =   345
      Left            =   4560
      TabIndex        =   0
      Top             =   6000
      Width           =   1125
   End
   Begin VB.Label Label2 
      Caption         =   "Export Fields"
      Height          =   195
      Left            =   4470
      TabIndex        =   14
      Top             =   2280
      Width           =   960
   End
   Begin VB.Label Label1 
      Caption         =   "Available Fields"
      Height          =   195
      Left            =   120
      TabIndex        =   13
      Top             =   2280
      Width           =   1155
   End
   Begin VB.Label lblDepthColumn 
      Caption         =   "Depth Column"
      Height          =   195
      Left            =   120
      TabIndex        =   10
      Top             =   1140
      Width           =   1005
   End
   Begin VB.Label lblDelimiter 
      Caption         =   "Delimiter"
      Height          =   195
      Left            =   4470
      TabIndex        =   8
      Top             =   1110
      Width           =   765
   End
   Begin VB.Label lblDepth 
      Caption         =   "Bottom Depth"
      Height          =   195
      Index           =   1
      Left            =   120
      TabIndex        =   5
      Top             =   1830
      Width           =   975
   End
   Begin VB.Label lblDepth 
      Caption         =   "Top Depth"
      Height          =   195
      Index           =   0
      Left            =   120
      TabIndex        =   3
      Top             =   1470
      Width           =   765
   End
End
Attribute VB_Name = "frmExport"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public State As WizStateConstants
Public StdFuncs As PDSIExport.StdFunctions

Public sTableName As String
Public sKeyField As String
Public sKeyValue As String


Public DepthColumns As Collection
Public AvailableExportColumns As Collection

Private xAvail As XArrayDBObject.XArrayDB
Private xExport As XArrayDBObject.XArrayDB


Private Sub cboDepthColumn_Click()
   On Error GoTo exit_sub
   
   If xExport.UpperBound(1) < 0 Then
      xExport.AppendRows
   End If
   xExport.Value(0, 0) = StdFuncs.AvailFields(cboDepthColumn.ItemData(cboDepthColumn.ListIndex)).DisplayName
   xExport.Value(0, 1) = cboDepthColumn.ItemData(cboDepthColumn.ListIndex)
   dbgColumnExport.ReBind

exit_sub:
   On Error GoTo 0
End Sub


Private Sub cmdAdd_Click()
Dim lVar As Long
Dim bFound As Boolean
Dim lSelVar As Long
   
Dim sTxt As String
Dim lCollectionIdx As Long

   If dbgColumnAvailable.SelBookmarks.Count > 0 Then
      
      For lSelVar = 0 To dbgColumnAvailable.SelBookmarks.Count - 1
         lCollectionIdx = xAvail.Value(dbgColumnAvailable.SelBookmarks(lSelVar), 1)
         sTxt = dbgColumnAvailable.Columns(0).CellValue(dbgColumnAvailable.SelBookmarks(lSelVar))
      
         bFound = False
         
         'Check to see if already selected
         For lVar = 0 To xExport.UpperBound(1)
            If xExport.Value(lVar, 1) = lCollectionIdx Then
               bFound = True
            End If
         Next lVar
         
         If Not bFound Then
            xExport.AppendRows 1
            xExport.Value(xExport.UpperBound(1), 0) = sTxt
            xExport.Value(xExport.UpperBound(1), 1) = lCollectionIdx
            
            dbgColumnExport.ReBind
         End If
      Next lSelVar
   Else
      bFound = False
      
      sTxt = dbgColumnAvailable.Columns(0).Value
      lCollectionIdx = xAvail.Value(dbgColumnAvailable.Bookmark, 1)
      
      'Check to see if already selected
      For lVar = 0 To xExport.UpperBound(1)
         'If xExport.Value(lVar, 1) = xAvail.Value(dbgColumnAvailable.Bookmark, 1) Then
         If xExport.Value(lVar, 1) = lCollectionIdx Then
            bFound = True
         End If
      Next lVar
      
      If Not bFound Then
         xExport.AppendRows 1
         'xExport.Value(xExport.UpperBound(1), 0) = dbgColumnAvailable.Columns(0).Value
         xExport.Value(xExport.UpperBound(1), 0) = sTxt 'dbgColumnAvailable.Columns(0).Value
         xExport.Value(xExport.UpperBound(1), 1) = lCollectionIdx 'xAvail.Value(dbgColumnAvailable.Bookmark, 1)
         
         dbgColumnExport.ReBind
      End If
   End If
End Sub


Private Sub cmdBack_Click()
   State = wzBack
   Unload Me
End Sub


Private Sub cmdCancel_Click()
   State = wzCancel
   Unload Me
End Sub


Private Sub cmdNext_Click()
Dim lVar As Long

   StdFuncs.ExportDepthField = StdFuncs.AvailFields.Item(cboDepthColumn.ItemData(cboDepthColumn.ListIndex)).DataField
   StdFuncs.ExportDepthFrom = CSng(txtDepth(0))
   StdFuncs.ExportDepthTo = CSng(txtDepth(1))
   If StdFuncs.ExportDepthFrom < 0 Then
      StdFuncs.ExportDepthFrom = 0
   End If
   If StdFuncs.ExportDepthTo < 0 Then
      StdFuncs.ExportDepthTo = 0
   End If
   
   
   Set StdFuncs.ExportFields = New Collection
   
   For lVar = 0 To xExport.UpperBound(1)
      StdFuncs.ExportFields.Add xExport.Value(lVar, 1)
   Next lVar
   
   StdFuncs.ExportHeader = (chkHeader.Value = vbChecked)
   StdFuncs.ExportUnits = (chkUnits.Value = vbChecked)
   StdFuncs.ExportSingleRow = (chkSingleRow.Value = vbChecked)
   
   StdFuncs.Delimeter = " "
   If cboDelimiter.Text = "SPACE" Then
      StdFuncs.Delimeter = " "
   ElseIf cboDelimiter.Text = "TAB" Then
      StdFuncs.Delimeter = vbTab
   ElseIf cboDelimiter.Text = "COMMA" Then
      StdFuncs.Delimeter = ","
   Else

   End If
   
   State = wzNext
   Unload Me
   'If cmdNext.Caption = "Finish" Then
   '   ExportData
   '   Unload Me
   'End If

End Sub


Private Sub cmdRemove_Click()
Dim objCol As Collection
Dim lVar As Long
Dim lExportVar As Long

   If dbgColumnExport.SelBookmarks.Count > 0 Then
      Set objCol = New Collection
      For lVar = 0 To dbgColumnExport.SelBookmarks.Count - 1
         If dbgColumnExport.SelBookmarks(lVar) <> 0 Then
            objCol.Add xExport.Value(dbgColumnExport.SelBookmarks(lVar), 1)
            'dbgColumnExport.Bookmark = dbgColumnExport.SelBookmarks(lVar)
            'dbgColumnExport.Delete
         End If
      Next lVar
      'Exit Sub
      
      'Check to see if already selected
      For lVar = 1 To objCol.Count
         
         For lExportVar = 0 To xExport.UpperBound(1)
            If xExport.Value(lExportVar, 1) = objCol(lVar) Then
               xExport.DeleteRows lExportVar
               'xExport.Delete
               Exit For
            End If
         Next lExportVar
      
      Next lVar
      
Dim tarr As XArrayDB
    Set tarr = New XArrayDB
      Set dbgColumnExport.Array = tarr
      Set dbgColumnExport.Array = xExport
      DoEvents
      dbgColumnExport.ReBind
      dbgColumnExport.SetFocus
      
'      dbgColumnExport.Refresh
'      dbgColumnExport.RefetchRow 0
      
      'dbgColumnExport.
'   Else
      If dbgColumnExport.Bookmark <> 0 Then
         dbgColumnExport.Delete
      End If
   End If
   
   ReleaseObject objCol
End Sub

Private Sub dbgColumnAvailable_DblClick()
Dim lVar As Long
Dim bFound As Boolean

   bFound = False
   
   'Check to see if already selected
   For lVar = 0 To xExport.UpperBound(1)
      If xExport.Value(lVar, 1) = xAvail.Value(dbgColumnAvailable.Bookmark, 1) Then
         bFound = True
      End If
   Next lVar
   
   If Not bFound Then
      xExport.AppendRows 1
      'xExport.Value(xExport.UpperBound(1), 0) = dbgColumnAvailable.Columns(0).Value
      xExport.Value(xExport.UpperBound(1), 0) = dbgColumnAvailable.Columns(0).Value
      xExport.Value(xExport.UpperBound(1), 1) = xAvail.Value(dbgColumnAvailable.Bookmark, 1)
      
      dbgColumnExport.ReBind
   End If
End Sub


Private Sub dbgColumnExport_DblClick()
   If dbgColumnExport.Bookmark <> 0 Then
      dbgColumnExport.Delete
   End If

End Sub


Private Sub Form_Initialize()
   Set DepthColumns = New Collection
   Set AvailableExportColumns = New Collection
   State = wzCancel
End Sub


Private Sub Form_Load()
Dim oObj As Object
Dim vVar As Variant
Dim objColumn As TrueDBGrid60.Column
Dim oField As CField
Dim nFields As Long
Dim lVar As Long


   'Set DepthColumns = New Collection
   'Set AvailableExportColumns = New Collection
   
   Me.AutoRedraw = True
   
   Me.Line (Me.ScaleLeft, picInfo.Top + picInfo.Height)-(Me.ScaleWidth, picInfo.Top + picInfo.Height + Screen.TwipsPerPixelY), vb3DHighlight, BF
   Me.Line (Me.ScaleLeft, picInfo.Top + picInfo.Height)-(Me.ScaleWidth - Screen.TwipsPerPixelX, picInfo.Top + picInfo.Height), vb3DShadow
   
   cmdCancel.Top = Me.ScaleHeight - cmdCancel.Height - (Screen.TwipsPerPixelY * 10)
   cmdCancel.Left = Me.ScaleWidth - cmdCancel.Width - (Screen.TwipsPerPixelX * 10)
   
   cmdNext.Left = cmdCancel.Left - cmdNext.Width - (Screen.TwipsPerPixelX * 10)
   cmdNext.Top = cmdCancel.Top
   
   cmdBack.Left = cmdNext.Left - cmdBack.Width
   cmdBack.Top = cmdCancel.Top
   
   
   Me.Line (Me.ScaleLeft, cmdCancel.Top - (Screen.TwipsPerPixelY * 13))-(Me.ScaleWidth, cmdCancel.Top - (Screen.TwipsPerPixelY * 14)), vb3DHighlight, BF
   Me.Line (Me.ScaleLeft, cmdCancel.Top - (Screen.TwipsPerPixelY * 14))-(Me.ScaleWidth - (Screen.TwipsPerPixelX * 1), cmdCancel.Top - (Screen.TwipsPerPixelY * 14)), vb3DShadow
   
   
   Set g_CU = New PDSIUOM.uom
   g_CU.ConnectionString = g_ConnectionString
   g_CU.Load g_ConnectionString, g_UnitStr
   
   
   'With cboDepthColumn
   '   .Clear
   '   For Each vVar In DepthColumns
   '      .AddItem vVar
   '   Next
   '   If .ListCount > 0 Then
   '      .ListIndex = 0
   '   End If
   'End With
   
   With cboDelimiter
      .Clear
      .AddItem "SPACE"
      .ListIndex = .NewIndex
      If StdFuncs.Delimeter = " " Then
         .ListIndex = .NewIndex
      End If
      .AddItem "TAB"
      If StdFuncs.Delimeter = vbTab Then
         .ListIndex = .NewIndex
      End If
      .AddItem "COMMA"
      If StdFuncs.Delimeter = "," Then
         .ListIndex = .NewIndex
      End If
   End With
   

  
   If StdFuncs.ExportHeader Then
      chkHeader.Value = vbChecked
   Else
      chkHeader.Value = vbUnchecked
   End If
   
   If StdFuncs.ExportUnits Then
      chkUnits.Value = vbChecked
   Else
      chkUnits.Value = vbUnchecked
   End If
   
   If StdFuncs.ExportSingleRow Then
      chkSingleRow.Value = vbChecked
   Else
      chkSingleRow.Value = vbUnchecked
   End If
   
   If StdFuncs.ExportLithologiesAvailable Then
      chkSingleRow.Enabled = True
   Else
      chkSingleRow.Enabled = False
   End If
   
   txtDepth(0).Text = Format(StdFuncs.ExportDepthFrom, "0.00")
   txtDepth(1).Text = Format(StdFuncs.ExportDepthTo, "0.00")

   
   Set xAvail = New XArrayDBObject.XArrayDB
   xAvail.ReDim 0, 0, 0, 1
   Do While xAvail.Count(1) > 0
      xAvail.DeleteRows 0
   Loop
   
   'For Each vVar In AvailableExportColumns
   '   xAvail.AppendRows 1
   '   xAvail.Value(xAvail.UpperBound(1), 0) = vVar
   'Next
   
   'For Each oField In stdFuncs.CFields
   nFields = StdFuncs.AvailFields.Count
   For lVar = 1 To nFields
      Set oField = StdFuncs.AvailFields(lVar)
      xAvail.AppendRows 1
      xAvail.Value(xAvail.UpperBound(1), 0) = oField.DisplayName
      xAvail.Value(xAvail.UpperBound(1), 1) = lVar
      If oField.IsDepth Then
         cboDepthColumn.AddItem oField.DisplayName
         cboDepthColumn.ItemData(cboDepthColumn.NewIndex) = lVar
      
         If oField.DataField = StdFuncs.ExportDepthField Then
            cboDepthColumn.ListIndex = cboDepthColumn.NewIndex
         End If
      End If
   Next
   
   If cboDepthColumn.ListCount > 0 Then
      If cboDepthColumn.ListIndex < 0 Then
         cboDepthColumn.ListIndex = 0
      End If
   End If
   
   With dbgColumnAvailable
      '.Styles(0).BackColor = vbWindowBackground
      .MarqueeStyle = dbgHighlightRow
      .RowDividerStyle = dbgNoDividers
      .DeadAreaBackColor = vbWindowBackground
   End With
   
   Set objColumn = dbgColumnAvailable.Columns.Add(dbgColumnAvailable.Columns.Count)
   objColumn.Visible = True
   dbgColumnAvailable.Columns(0).Visible = True
   
   Set dbgColumnAvailable.Array = xAvail
   dbgColumnAvailable.ReBind
   
   
   Set xExport = New XArrayDBObject.XArrayDB
   xExport.ReDim 0, 0, 0, 1
   Do While xExport.Count(1) > 0
      xExport.DeleteRows 0
   Loop
   
   With dbgColumnExport
      '.Styles(0).BackColor = vbWindowBackground
      .MarqueeStyle = dbgHighlightRow
      .RowDividerStyle = dbgNoDividers
      .DeadAreaBackColor = vbWindowBackground
   End With
   
   Set objColumn = dbgColumnExport.Columns.Add(dbgColumnExport.Columns.Count)
   objColumn.Visible = True
   dbgColumnExport.Columns(0).Visible = True
   
   Set dbgColumnExport.Array = xExport
   dbgColumnExport.ReBind
   
   If StdFuncs.ExportFields Is Nothing Then
      Set StdFuncs.ExportFields = New Collection
   End If
   
   If StdFuncs.ExportFields.Count <= 0 Then
      If xExport.UpperBound(1) < 0 Then
         xExport.AppendRows
      End If
      xExport.Value(0, 0) = StdFuncs.AvailFields(cboDepthColumn.ItemData(cboDepthColumn.ListIndex)).DisplayName
      xExport.Value(0, 1) = cboDepthColumn.ItemData(cboDepthColumn.ListIndex)
      dbgColumnExport.ReBind
   Else
      For lVar = 1 To (StdFuncs.ExportFields.Count)
         xExport.AppendRows
         xExport.Value(xExport.UpperBound(1), 0) = StdFuncs.AvailFields(StdFuncs.ExportFields(lVar)).DisplayName
         xExport.Value(xExport.UpperBound(1), 1) = StdFuncs.ExportFields(lVar)
         'StdFuncs.ExportFields.Add xExport.Value(lVar, 1)
      Next lVar
      dbgColumnExport.ReBind
   End If
End Sub


Private Sub txtDepth_Validate(Index As Integer, Cancel As Boolean)
   If Trim$(txtDepth(Index)) = "" Then
      txtDepth(Index) = 0
   End If
   If Not IsNumeric(txtDepth(Index).Text) Then
      MsgBox "Expected a numeric value", vbOKOnly, "Input Error"
      Cancel = True
   End If
End Sub
