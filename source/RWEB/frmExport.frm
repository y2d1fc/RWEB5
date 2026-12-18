VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmExport 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Form1"
   ClientHeight    =   7785
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   8220
   Icon            =   "frmExport.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7785
   ScaleWidth      =   8220
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CheckBox chkUnits 
      Alignment       =   1  'Right Justify
      Caption         =   "Include Units"
      Height          =   315
      Left            =   150
      TabIndex        =   18
      Top             =   1830
      Width           =   1575
   End
   Begin VB.CheckBox chkHeader 
      Alignment       =   1  'Right Justify
      Caption         =   "Include Header"
      Height          =   315
      Left            =   150
      TabIndex        =   17
      Top             =   1530
      Value           =   1  'Checked
      Width           =   1575
   End
   Begin VB.CommandButton cmdSelectFile 
      Caption         =   "..."
      Height          =   315
      Left            =   3600
      TabIndex        =   16
      Top             =   6360
      Width           =   345
   End
   Begin VB.TextBox txtExportFile 
      Height          =   315
      Left            =   180
      TabIndex        =   15
      Top             =   6360
      Width           =   3405
   End
   Begin MSComDlg.CommonDialog dlgFile 
      Left            =   4590
      Top             =   6330
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin TrueDBGrid80.TDBGrid dbgColumnExport 
      Height          =   3375
      Left            =   3810
      OleObjectBlob   =   "frmExport.frx":000C
      TabIndex        =   12
      Top             =   2550
      Width           =   2985
   End
   Begin TrueDBGrid80.TDBGrid dbgColumnAvailable 
      Height          =   3375
      Left            =   180
      OleObjectBlob   =   "frmExport.frx":1DE5
      TabIndex        =   11
      Top             =   2550
      Width           =   2955
   End
   Begin VB.ComboBox cboDepthColumn 
      Height          =   315
      Left            =   1530
      Style           =   2  'Dropdown List
      TabIndex        =   9
      Top             =   120
      Width           =   3135
   End
   Begin VB.ComboBox cboDelimiter 
      Height          =   315
      Left            =   1530
      Style           =   2  'Dropdown List
      TabIndex        =   7
      Top             =   1200
      Width           =   1635
   End
   Begin VB.TextBox txtDepth 
      Height          =   315
      Index           =   1
      Left            =   1530
      TabIndex        =   6
      Top             =   840
      Width           =   1605
   End
   Begin VB.TextBox txtDepth 
      Height          =   315
      Index           =   0
      Left            =   1530
      TabIndex        =   4
      Top             =   480
      Width           =   1605
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   435
      Left            =   6930
      TabIndex        =   2
      Top             =   7230
      Width           =   1095
   End
   Begin VB.CommandButton cmdNext 
      Caption         =   "Next >>"
      Height          =   435
      Left            =   5730
      TabIndex        =   1
      Top             =   7230
      Width           =   1065
   End
   Begin VB.CommandButton cmdBack 
      Caption         =   "<< Back"
      Enabled         =   0   'False
      Height          =   435
      Left            =   4440
      TabIndex        =   0
      Top             =   7230
      Width           =   1155
   End
   Begin VB.Label Label2 
      Caption         =   "Export Fields"
      Height          =   195
      Left            =   3810
      TabIndex        =   14
      Top             =   2310
      Width           =   960
   End
   Begin VB.Label Label1 
      Caption         =   "Available Fields"
      Height          =   195
      Left            =   180
      TabIndex        =   13
      Top             =   2310
      Width           =   1155
   End
   Begin VB.Label lblDepthColumn 
      Caption         =   "Depth Column"
      Height          =   195
      Left            =   180
      TabIndex        =   10
      Top             =   180
      Width           =   1005
   End
   Begin VB.Label lblDelimiter 
      Caption         =   "Delimiter"
      Height          =   195
      Left            =   180
      TabIndex        =   8
      Top             =   1260
      Width           =   765
   End
   Begin VB.Label lblDepth 
      Caption         =   "Bottom Depth"
      Height          =   195
      Index           =   1
      Left            =   180
      TabIndex        =   5
      Top             =   870
      Width           =   975
   End
   Begin VB.Label lblDepth 
      Caption         =   "Top Depth"
      Height          =   195
      Index           =   0
      Left            =   180
      TabIndex        =   3
      Top             =   510
      Width           =   765
   End
End
Attribute VB_Name = "frmExport"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public sTableName As String
Public sKeyField As String
Public sKeyValue As String


Public DepthColumns As Collection
Public AvailableExportColumns As Collection

Private xAvail As XArrayDBObject.XArrayDB
Private xExport As XArrayDBObject.XArrayDB


Private CU As Geol_UOM.UOM


Private Sub cmdCancel_Click()
   Unload Me
End Sub


Private Sub cmdNext_Click()
   
   If cmdNext.Caption = "Finish" Then
      ExportData
      Unload Me
   End If

End Sub


Private Sub cmdSelectFile_Click()
   
   dlgFile.FileName = txtExportFile
   dlgFile.Filter = "Text Files (*.txt,*.csv)|*.txt;*.csv|All files (*.*)|*.*"
   dlgFile.ShowSave
   txtExportFile = dlgFile.FileName
   
   cmdNext.Caption = "Finish"
   cmdNext.Enabled = True
   
   'frmExportFile.Show vbModal, Me
End Sub


Private Sub dbgColumnAvailable_DblClick()
   
   xExport.AppendRows 1
   xExport.Value(xExport.UpperBound(1), 0) = dbgColumnAvailable.Columns(0).Value
   
   dbgColumnExport.Rebind
End Sub


Private Sub dbgColumnExport_DblClick()
   'xExport.AppendRows 1
   'xExport.Value(xExport.UpperBound(1), 0) = dbgColumnAvailable.Columns(0).Value
   
   dbgColumnExport.Delete

End Sub


Private Sub Form_Initialize()
   Set DepthColumns = New Collection
   Set AvailableExportColumns = New Collection

End Sub


Private Sub Form_Load()
Dim oObj As Object
Dim vVar As Variant
Dim objColumn As TrueDBGrid80.Column

   'Set DepthColumns = New Collection
   'Set AvailableExportColumns = New Collection
   
   Set CU = New Geol_UOM.UOM
   CU.ConnectionString = cnRweb.ConnectionString
   CU.Load
   
   With cboDepthColumn
      .Clear
      For Each vVar In DepthColumns
         .AddItem vVar
      Next
      If .ListCount > 0 Then
         .ListIndex = 0
      End If
   End With
   
   With cboDelimiter
      .Clear
      .AddItem "SPACE"
      .AddItem "TAB"
      .AddItem "COMMA"
      If .ListCount > 0 Then
         .ListIndex = 0
      End If
   End With
   

   Set xAvail = New XArrayDBObject.XArrayDB
   xAvail.ReDim 0, 0, 0, 0 '1
   Do While xAvail.Count(1) > 0
      xAvail.DeleteRows 0
   Loop
   
   For Each vVar In AvailableExportColumns
      xAvail.AppendRows 1
      xAvail.Value(xAvail.UpperBound(1), 0) = vVar
   Next
   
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
   dbgColumnAvailable.Rebind
   
   
   Set xExport = New XArrayDBObject.XArrayDB
   xExport.ReDim 0, 0, 0, 0 '1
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
   dbgColumnExport.Rebind
   
End Sub


Private Sub ExportData()
Dim rs As ADODB.Recordset
Dim sSQL As String
Dim iVar As Long
Dim sTxt As String
Dim oField As ADODB.field
Dim bDoneOne As Boolean
Dim sDelim As String
Dim oFS As Scripting.FileSystemObject
Dim oTS As Scripting.TextStream

   sDelim = " "
   If cboDelimiter.Text = "SPACE" Then
      sDelim = " "
   ElseIf cboDelimiter.Text = "TAB" Then
      sDelim = vbTab
   ElseIf cboDelimiter.Text = "COMMA" Then
      sDelim = ","
   Else

   End If
   
   sSQL = "SELECT " & cboDepthColumn.Text
   
   For iVar = 0 To xExport.UpperBound(1)
      sSQL = sSQL & "," & xExport.Value(iVar, 0)
   Next iVar
   
   sSQL = sSQL & " FROM " & sTableName
   If Trim$(sKeyField) <> "" And Trim$(CStr(sKeyValue)) <> "" Then
      sSQL = sSQL & " WHERE " & sKeyField & "=" & sKeyValue
   End If
   sSQL = sSQL & " ORDER BY " & cboDepthColumn.Text
   
   Set rs = New ADODB.Recordset
   rs.CursorLocation = adUseClient
   RWEB_Open
   rs.Open sSQL, cnRweb, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   RWEB_Close
   
   If Not rs.EOF Then
      
      Set oFS = New Scripting.FileSystemObject
      Set oTS = oFS.CreateTextFile(txtExportFile.Text, True)
            
      'Header
      '-------
      If chkHeader.Value = vbChecked Then
         bDoneOne = False
         For Each oField In rs.Fields
            If Not bDoneOne Then
               sTxt = ""
               bDoneOne = True
            Else
               sTxt = sTxt & sDelim
            End If
            
            sTxt = sTxt & oField.Name
         Next
         oTS.WriteLine sTxt
      End If
      
      'Units
      '-------
      If chkUnits.Value = vbChecked Then
         bDoneOne = False
         For Each oField In rs.Fields
            If Not bDoneOne Then
               sTxt = ""
               bDoneOne = True
            Else
               sTxt = sTxt & sDelim
            End If
            
            On Error Resume Next
            Err.Clear
            sTxt = sTxt & CU.Label(sTableName, oField.Name)
            If Err.Number <> 0 Then
               sTxt = sTxt & ""
            End If
            On Error GoTo 0
         Next
         oTS.WriteLine sTxt
      End If
      
      'Data
      '-----
      Do While Not rs.EOF
         bDoneOne = False
         For Each oField In rs.Fields
            If Not bDoneOne Then
               sTxt = ""
               bDoneOne = True
            Else
               sTxt = sTxt & sDelim
            End If
            
            If Not IsNull(oField.Value) Then
               On Error Resume Next
               Err.Clear
               sTxt = sTxt & Format$(CU.getX(sTableName, oField.Name, oField.Value), "0.000")
               If Err.Number <> 0 Then
                  If (oField.Type = adChar) Or (oField.Type = adLongVarChar) Or (oField.Type = adLongVarWChar) Or (oField.Type = adVarChar) Or (oField.Type = adVarWChar) Or (oField.Type = adWChar) Then
                     sTxt = sTxt & Chr$(34) & oField.Value & Chr$(34)
                  ElseIf oField.Type = adBoolean Then
                     sTxt = sTxt & IIf(oField.Value, 1, 0)
                  Else
                     sTxt = sTxt & oField.Value
                  End If
               End If
               On Error GoTo 0
            Else
               sTxt = sTxt & ""
            End If
         Next
         
         oTS.WriteLine sTxt
         
         rs.MoveNext
         
      Loop
      
      oTS.Close
   End If
   
   ReleaseObject oTS
   ReleaseObject oFS
   ReleaseObject rs
   
   MsgBox "Export completed successfully.", vbInformation
End Sub

