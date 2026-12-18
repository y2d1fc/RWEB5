VERSION 5.00
Object = "{0D6234D1-DBA2-11D1-B5DF-0060976089D0}#6.0#0"; "todg6.ocx"
Begin VB.Form frmImportGas 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Import Gas"
   ClientHeight    =   6690
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   9570
   ControlBox      =   0   'False
   Icon            =   "frmImportGas.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6690
   ScaleWidth      =   9570
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdAutoMatch 
      Caption         =   "Auto Match"
      Height          =   555
      Left            =   8010
      TabIndex        =   25
      Top             =   3480
      Width           =   1395
   End
   Begin VB.Frame Frame2 
      Caption         =   "Data Matching"
      Enabled         =   0   'False
      Height          =   3225
      Left            =   120
      TabIndex        =   21
      Top             =   2760
      Width           =   7725
      Begin TrueOleDBGrid60.TDBDropDown tdbddLASCurve 
         Height          =   2715
         Left            =   60
         OleObjectBlob   =   "frmImportGas.frx":000C
         TabIndex        =   22
         Top             =   540
         Width           =   3945
      End
      Begin TrueOleDBGrid60.TDBGrid dbgLASImport 
         Height          =   2805
         Left            =   150
         OleObjectBlob   =   "frmImportGas.frx":3DC6
         TabIndex        =   23
         Top             =   270
         Width           =   7425
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Import Parameters"
      Height          =   1905
      Left            =   120
      TabIndex        =   7
      Top             =   570
      Width           =   7725
      Begin VB.CheckBox chkDropAll 
         Alignment       =   1  'Right Justify
         Caption         =   "Delete Existing Data:"
         Height          =   405
         Left            =   3450
         TabIndex        =   24
         Top             =   990
         Width           =   2235
      End
      Begin VB.ComboBox cboDelimiter 
         Height          =   315
         Left            =   5490
         Style           =   2  'Dropdown List
         TabIndex        =   14
         Top             =   300
         Width           =   1755
      End
      Begin VB.TextBox txtHeaderLine 
         Height          =   315
         Left            =   2100
         TabIndex        =   13
         Top             =   300
         Width           =   945
      End
      Begin VB.TextBox txtUnitsLine 
         Height          =   315
         Left            =   2100
         TabIndex        =   12
         Top             =   660
         Width           =   945
      End
      Begin VB.TextBox txtFirstData 
         Height          =   315
         Left            =   2100
         TabIndex        =   11
         Top             =   1020
         Width           =   945
      End
      Begin VB.TextBox txtNull 
         Height          =   315
         Left            =   5490
         TabIndex        =   10
         Top             =   660
         Width           =   945
      End
      Begin VB.CheckBox chkOverwrite 
         Alignment       =   1  'Right Justify
         Caption         =   "Overwrite Existing Data:"
         Height          =   405
         Left            =   3450
         TabIndex        =   9
         Top             =   1350
         Width           =   2235
      End
      Begin VB.TextBox txtLastDepth 
         Height          =   315
         Left            =   2100
         TabIndex        =   8
         Top             =   1380
         Width           =   945
      End
      Begin VB.Label Label1 
         Caption         =   "Column Delimiter:"
         Height          =   195
         Left            =   3480
         TabIndex        =   20
         Top             =   300
         Width           =   1215
      End
      Begin VB.Label Label2 
         Caption         =   "Column Header Line"
         Height          =   345
         Left            =   150
         TabIndex        =   19
         Top             =   300
         Width           =   1575
      End
      Begin VB.Label Label3 
         Caption         =   "Units Line"
         Height          =   345
         Left            =   150
         TabIndex        =   18
         Top             =   660
         Width           =   1575
      End
      Begin VB.Label Label4 
         Caption         =   "First Data Line"
         Height          =   345
         Left            =   150
         TabIndex        =   17
         Top             =   1020
         Width           =   1575
      End
      Begin VB.Label Label5 
         Caption         =   "Null Values"
         Height          =   345
         Left            =   3480
         TabIndex        =   16
         Top             =   660
         Width           =   1575
      End
      Begin VB.Label Label6 
         Caption         =   "Last Depth Processed"
         Height          =   345
         Left            =   150
         TabIndex        =   15
         Top             =   1410
         Width           =   1575
      End
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Get Import Columns"
      Enabled         =   0   'False
      Height          =   555
      Left            =   8010
      TabIndex        =   6
      Top             =   1170
      Width           =   1395
   End
   Begin VB.TextBox txtImportFile 
      Height          =   315
      Left            =   1020
      Locked          =   -1  'True
      TabIndex        =   5
      Top             =   120
      Width           =   7935
   End
   Begin VB.CommandButton cmdGasFile 
      Caption         =   "..."
      BeginProperty Font 
         Name            =   "System"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   9060
      TabIndex        =   2
      Top             =   120
      Width           =   345
   End
   Begin VB.CommandButton CancelButton 
      Caption         =   "Close"
      Height          =   375
      Left            =   8010
      TabIndex        =   1
      Top             =   6180
      Width           =   1395
   End
   Begin VB.CommandButton OKButton 
      Caption         =   "Import"
      Enabled         =   0   'False
      Height          =   375
      Left            =   6450
      TabIndex        =   0
      Top             =   6180
      Width           =   1395
   End
   Begin VB.Label lblImport 
      Caption         =   "Import File:"
      Height          =   195
      Left            =   120
      TabIndex        =   4
      Top             =   180
      Width           =   1065
   End
   Begin VB.Label lblProcess 
      BackColor       =   &H00000000&
      BorderStyle     =   1  'Fixed Single
      ForeColor       =   &H0000FF00&
      Height          =   285
      Left            =   900
      TabIndex        =   3
      Top             =   6210
      Width           =   4455
   End
End
Attribute VB_Name = "frmImportGas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public bDataProcessed As Boolean

Dim sFileName As String

Dim bOverwrite As Boolean
Dim lNumOverwrite As Long
Dim lNumAppended As Long

Private xLASImport As XArrayDB
Private xLAS As XArrayDB

Dim sArrColumns() As String
Dim sArrUnits() As String

Dim sColNames() As String
Dim sColDesc() As String
Dim sColFieldNames() As String
Dim sColUnits() As String


Private Sub CancelButton_Click()
   RWEB_Close
   Unload Me
End Sub


Private Sub cmdAutoMatch_Click()
Dim lVar As Long
Dim lValues As Long
Dim lValue As Long

   For lVar = 1 To 8
      For lValues = 0 To dbgLASImport.Columns(2).ValueItems.Count - 1
         If StrComp(dbgLASImport.Columns(0).CellValue(lVar), Trim$(dbgLASImport.Columns(2).ValueItems(lValues).DisplayValue), vbTextCompare) = 0 Then
            dbgLASImport.Bookmark = lVar
            lValue = dbgLASImport.Columns(2).ValueItems(lValues).Value
            dbgLASImport.Columns(2).Value = dbgLASImport.Columns(2).ValueItems(lValues).Value
            
            dbgLASImport.Columns(3).Value = xLAS(lValue - 1, 2)
            If xLAS(lValue - 1, 2) = sColUnits(dbgLASImport.Row + 1) Then
               dbgLASImport.Columns(4).Value = 1
            Else
               dbgLASImport.Columns(4).Value = 0
            End If
            
            Exit For
         End If
      Next
   Next
End Sub


Private Sub cmdGasFile_Click()
   
'   Command1.Enabled = False
'   MakeReadOnly True
'   OKButton.Enabled = False
'   cmdAutoMatch.Enabled = False
'
'   mdiGeois.CommonDialog1.DefaultExt = "*.*"
'   mdiGeois.CommonDialog1.Filter = "All Files (*.*)|*.*"
'   mdiGeois.CommonDialog1.ShowOpen
'
'   sFileName = mdiGeois.CommonDialog1.FileName
'   txtImportFile.Text = sFileName
'
'   If Trim$(sFileName) <> "" Then
'      Command1.Enabled = True
'   End If
End Sub


Private Sub Command1_Click()
Dim oFSO As Scripting.FileSystemObject
Dim oTS As Scripting.TextStream
Dim sHeader As String, sUnits As String
Dim sTxt As String, sBuf As String
Dim lOfs As Long

Dim sDelimiter As String

Dim rs As ADODB.Recordset
Dim sngMaxDepth As Single

Dim sColDesc As String
Dim nElements As Long
Dim iLoop As Long
Dim cItems As TrueOleDBGrid60.ValueItem
   
Dim lHeaderLine As Long, lUnitsLine As Long, lCurLine As Long
Dim bHaveHeader As Boolean, bHaveUnits As Boolean

   OKButton.Enabled = False
   Frame2.Enabled = False
   cmdAutoMatch.Enabled = False
   MakeReadOnly True
   
   If Trim$(sFileName) = "" Then
      Exit Sub
   End If

   'lblProcess.Caption = "Getting columns..."
   Screen.MousePointer = vbHourglass
   
   On Error GoTo err_handler
   
   Screen.MousePointer = vbHourglass
   
   sDelimiter = " "
   If cboDelimiter.Text = "SPACE" Then
      sDelimiter = " "
   ElseIf cboDelimiter.Text = "TAB" Then
      sDelimiter = vbTab
   ElseIf cboDelimiter.Text = "COMMA" Then
      sDelimiter = ","
   End If
   
   
   Set oFSO = New Scripting.FileSystemObject
   Set oTS = oFSO.OpenTextFile(sFileName, ForReading, False)
   
   ReDim sArrColumns(0)
   ReDim sArrUnits(0)
   
   lHeaderLine = -1
   lUnitsLine = -1
   lCurLine = 0
   
   On Error Resume Next
   
   If IsNumeric(txtHeaderLine.Text) Then
      lHeaderLine = CLng(txtHeaderLine.Text)
   End If
   If IsNumeric(txtUnitsLine.Text) Then
      lUnitsLine = CLng(txtUnitsLine.Text)
   End If
   
   If lHeaderLine <= 0 Or lUnitsLine <= 0 Then
      MsgBox "Import file must have a Header line and a Units line", vbExclamation ', "Import File Format"
      Screen.MousePointer = vbDefault
      Exit Sub
   End If
   
   bHaveHeader = False
   bHaveUnits = False
   
   
   'Skip Header
   'Do While lCurLine < lHeader And Not (oTS.AtEndOfStream)
   Do While (Not oTS.AtEndOfStream) And Not ((bHaveHeader = True) And (bHaveUnits = True))
      sTxt = oTS.ReadLine
      lCurLine = lCurLine + 1
      
      If lHeaderLine = lCurLine Then
         sHeader = sTxt
         bHaveHeader = True
      End If
   
      If lUnitsLine = lCurLine Then
         sUnits = sTxt
         bHaveUnits = True
      End If
   Loop
   
   
   'Column headings
   If Not bHaveHeader Then
      MsgBox "Header line not found in Import file", vbExclamation ', "Import File Format"
      Screen.MousePointer = vbDefault
      Exit Sub
   Else
      sBuf = sHeader
      
      lOfs = InStr(1, sBuf, sDelimiter)
      Do While lOfs > 0
         If lOfs > 0 Then
            sColDesc = Mid$(sBuf, 1, lOfs - 1)
            sBuf = Mid$(sBuf, lOfs + 1)
         Else
            sColDesc = sBuf
            sBuf = ""
         End If
         ReDim Preserve sArrColumns(UBound(sArrColumns) + 1)
         sArrColumns(UBound(sArrColumns)) = sColDesc
         lOfs = InStr(1, sBuf, sDelimiter)
      Loop
      
      If sBuf <> "" Then
         sColDesc = sBuf
         sBuf = ""
         ReDim Preserve sArrColumns(UBound(sArrColumns) + 1)
         sArrColumns(UBound(sArrColumns)) = sColDesc
      End If
   End If
   
   'Column units
   If Not bHaveUnits Then
      MsgBox "Units line not found in Import file", vbExclamation ', "Import File Format"
      Screen.MousePointer = vbDefault
      Exit Sub
   Else
      sBuf = sUnits
      
      lOfs = InStr(1, sBuf, sDelimiter)
      Do While lOfs > 0
         If lOfs > 0 Then
            sColDesc = Mid$(sBuf, 1, lOfs - 1)
            sBuf = Mid$(sBuf, lOfs + 1)
         Else
            sColDesc = sBuf
            sBuf = ""
         End If
         ReDim Preserve sArrUnits(UBound(sArrUnits) + 1)
         sArrUnits(UBound(sArrUnits)) = sColDesc
         lOfs = InStr(1, sBuf, sDelimiter)
      Loop
      
      If sBuf <> "" Then
         sColDesc = sBuf
         sBuf = ""
         ReDim Preserve sArrUnits(UBound(sArrUnits) + 1)
         sArrUnits(UBound(sArrUnits)) = sColDesc
      End If
   End If
   
   nElements = UBound(sArrColumns)
   If nElements > 0 Then
   
      Set xLAS = New XArrayDB
      xLAS.ReDim 0, nElements - 1, 0, 2 '4
      
      For iLoop = 1 To nElements
         xLAS.Value(iLoop - 1, 0) = iLoop
         xLAS.Value(iLoop - 1, 1) = sArrColumns(iLoop) ' CurveMNEM(iLoop)
         
         On Error Resume Next
         xLAS.Value(iLoop - 1, 2) = sArrUnits(iLoop) 'CurveUNIT(iLoop)
         On Error GoTo err_handler
         
         'xLAS.Value(iLoop - 1, 3) = CurveAPI(iLoop)
         'xLAS.Value(iLoop - 1, 4) = CurveDesc(iLoop)
      Next
      
      'dbgLASCurve.Array = xLAS
      'dbgLASCurve.Rebind
      
      tdbddLASCurve.Array = xLAS
      tdbddLASCurve.ReBind
      
      dbgLASImport.Columns(2).DropDownList = True
      dbgLASImport.Columns(2).Button = True
      
      dbgLASImport.Columns(2).ValueItems.Clear
      dbgLASImport.Columns(2).ValueItems.Translate = True
      dbgLASImport.Columns(2).ValueItems.Presentation = dbgComboBox

      Set cItems = New TrueOleDBGrid60.ValueItem
      For iLoop = 0 To xLAS.UpperBound(1)
        cItems.DisplayValue = xLAS(iLoop, 1)
        cItems.Value = xLAS(iLoop, 0)
        dbgLASImport.Columns(2).ValueItems.Add cItems
      Next
      'tdbddLASCurve.DataField = 0
      'tdbddLASCurve.ListField = 1
      dbgLASImport.Columns(2).DropDownList = True
      
      dbgLASImport.Splits(0).Columns(2).Visible = True
      dbgLASImport.Splits(0).Columns(3).Visible = True
      'dbgLASImport.Splits(0).Columns(4).Visible = True
         
      dbgLASImport.AnchorRightColumn = True
         
      'OKButton.Enabled = True
      dbgLASImport.Enabled = True
      
      dbgLASImport.Row = 0
      If nElements > 0 Then
         dbgLASImport.Columns(2).Value = 1
      End If
      dbgLASImport_ComboSelect (2)
   
      OKButton.Enabled = True
      Frame2.Enabled = True
      cmdAutoMatch.Enabled = True
      MakeReadOnly False
   End If
   
   
exit_sub:

   ReleaseObject oTS
   ReleaseObject oFSO
   Screen.MousePointer = vbDefault
   Exit Sub
   
err_handler:
   LogError Err.Number, Err.Description, Me.Name & ".OKButton_Click()"
   Resume Next 'exit_sub
End Sub



Private Sub dbgLASImport_ComboSelect(ByVal ColIndex As Integer)
Dim lValue As Long

   On Error Resume Next
   lValue = dbgLASImport.Columns(ColIndex).Value '- 1
   On Error GoTo 0
   dbgLASImport.RefetchCol (ColIndex)
   
   If lValue <> 0 Then
      dbgLASImport.Columns(3).Value = xLAS(lValue - 1, 2)
      If xLAS(lValue - 1, 2) = sColUnits(dbgLASImport.Row + 1) Then
         dbgLASImport.Columns(4).Value = 1
      Else
         dbgLASImport.Columns(4).Value = 0
      End If
   Else
      dbgLASImport.Columns(3).Value = ""
      dbgLASImport.Columns(4).Value = 0
   End If

End Sub


Private Sub Form_Load()
Dim rs As ADODB.Recordset
Dim sngMaxDepth As Single
Dim sSQL As String
Dim cu As PDSIUOM.uom
Dim oColumn As TrueOleDBGrid60.Column
Dim iArrCnt As Long
Dim lVar As Long

   bDataProcessed = False
   
   Set g_CU = New PDSIUOM.uom
   g_CU.ConnectionString = g_Conn.ConnectionString
   g_CU.Load g_CU.ConnectionString, g_UnitStr
   
   dbgLASImport.MarqueeStyle = dbgHighlightRow
   
   bOverwrite = False
   
   txtFirstData.Text = 3
   txtHeaderLine.Text = 1
   txtUnitsLine.Text = 2
   
   RWEB_Open
   Set rs = New ADODB.Recordset
   sSQL = "SELECT MAX(LagDepthMD) FROM tblMLGasData WHERE HoleID=" & SqlChar(g_HoleID)
   rs.Open sSQL, g_Conn, adOpenStatic, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   RWEB_Close
   
   sngMaxDepth = 0
   If rs.State = adStateOpen Then
      If Not rs.EOF Then
         If Not IsNull(rs.Fields(0).Value) Then
            sngMaxDepth = cu.getX("tblMLGasData", "LagDepthMD", rs.Fields(0).Value)
         End If
      End If
   End If
   
   txtLastDepth.Text = Format(sngMaxDepth, "0.00")
   txtNull.Text = "-999.25"
   
   With cboDelimiter
      .Clear
      .AddItem "SPACE"
      .AddItem "TAB"
      .ListIndex = .NewIndex
      .AddItem "COMMA"
   End With
   

   
   ReDim sColNames(9)
   ReDim sColDesc(UBound(sColNames))
   ReDim sColFieldNames(UBound(sColNames))
   ReDim sColUnits(UBound(sColNames))
   
   'LagDepthMD
   sColNames(1) = "Depth"
   sColFieldNames(1) = "LagDepthMD"
   'TotalGas
   sColNames(2) = "Total Gas"
   sColFieldNames(2) = "TotalGas"
   'C1
   sColNames(3) = "C1"
   sColFieldNames(3) = "C1"
   'C2
   sColNames(4) = "C2"
   sColFieldNames(4) = "C2"
   'C3
   sColNames(5) = "C3"
   sColFieldNames(5) = "C3"
   'iC4
   sColNames(6) = "iC4"
   sColFieldNames(6) = "iC4"
   'nC4
   sColNames(7) = "nC4"
   sColFieldNames(7) = "nC4"
   'iC5
   sColNames(8) = "iC5"
   sColFieldNames(8) = "iC5"
   'nC5
   sColNames(9) = "nC5"
   sColFieldNames(9) = "nC5"
   
   For lVar = 1 To UBound(sColFieldNames)
      sColUnits(lVar) = cu.Label("tblMLGasData", sColFieldNames(lVar))
      sColDesc(lVar) = sColNames(lVar) & " (" & sColUnits(lVar) & ")"
   Next

   
   iArrCnt = UBound(sColNames)
   Set xLASImport = New XArrayDB
   xLASImport.ReDim 0, iArrCnt - 1, 0, 4

   On Error Resume Next
   For lVar = 0 To iArrCnt - 1
      xLASImport.Value(lVar, 0) = sColNames(lVar + 1)
      xLASImport.Value(lVar, 1) = sColDesc(lVar + 1)
      xLASImport.Value(lVar, 4) = 0
   Next lVar
   
   dbgLASImport.AnchorRightColumn = False
   dbgLASImport.Splits(0).AnchorRightColumn = False
   
   dbgLASImport.Array = xLASImport
   dbgLASImport.ReBind
   
   Screen.MousePointer = vbDefault
   
   MakeReadOnly True
End Sub


Private Sub OKButton_Click()
Dim oFSO As Scripting.FileSystemObject
Dim oTS As Scripting.TextStream
Dim sTxt As String
Dim sBuf As String
Dim lOfs As Long

Dim sDepth As String
Dim sDelimiter As String
Dim sSQL As String
Dim cu As PDSIUOM.uom

Dim rs As ADODB.Recordset
Dim sngMaxDepth As Double 'Single

Dim sColData() As String

Dim sngNull As Double 'Single
Dim lHeader As Long
Dim lUnits As Long
Dim lFirstData As Long
Dim lCurLine As Long
Dim sColBuf As String
Dim bSavedData As Boolean
Dim bImportDataSelected As Boolean
Dim iRow As Long
Dim sImportUnit As String
Dim sStoreUnit As String
Dim bUnload As Boolean

Dim colGasAdd As CGases
'Dim colGasUpdate As CGases
Dim oGas As CGas
Dim bAddIt As Boolean
Dim bOverwriteIt As Boolean
Dim lVar As Long

Dim sngVal As Double 'Single
Dim bFound As Boolean
Dim bCancelFind As Boolean

Dim sngMaxDepthStored As Double

'Dim dtStart As Date
'Dim dtEnd As Date

Dim colMap(8) As Long

'   dtStart = Now()
   
   bUnload = False
   
   bSavedData = False
   lNumOverwrite = 0
   lNumAppended = 0
   
   Set g_CU = New PDSIUOM.uom
   g_CU.ConnectionString = g_Conn.ConnectionString
   g_CU.Load g_CU.ConnectionString, g_UnitStr
   
   
   'Check if items selected
   bImportDataSelected = False
   For iRow = 0 To xLASImport.UpperBound(1)
      'If dbgLASImport.Columns(2).CellValue(dbgLASImport.RowBookmark(iRow)) <> "" Then
      If dbgLASImport.Columns(2).CellValue(iRow) <> "" Then
         bImportDataSelected = True
         Exit For
      End If
   Next
   
   If Not bImportDataSelected Then
      MsgBox "No information has been selected to import.", vbExclamation
      Exit Sub
   End If

   
   'Check for matched units
   For lVar = 0 To 8
      sImportUnit = "": sStoreUnit = ""
      'If dbgLASImport.Columns(2).CellValue(dbgLASImport.RowBookmark(LvAR)) <> "" Then
      If dbgLASImport.Columns(2).CellValue(lVar) <> "" Then
         If dbgLASImport.Columns(4).CellValue(lVar) <> -1 Then
            sImportUnit = dbgLASImport.Columns(3).CellValue(lVar)  'sArrUnits(dbgLASImport.Columns(2).CellValue(dbgLASImport.RowBookmark(0)))
            If sColFieldNames(lVar + 1) <> "" Then
               sStoreUnit = cu.Label("tblMLGasData", sColFieldNames(lVar + 1))
            End If
            If sImportUnit <> sStoreUnit Then
               MsgBox sColNames(lVar + 1) & " measure units mismatched.  If you feel the units are the same then check 'Unit Match'.", vbExclamation
               dbgLASImport.Row = lVar
               dbgLASImport.SetFocus
               Exit Sub
            End If
         End If
      End If
   Next

   
   Me.Enabled = False
   
   bOverwrite = (chkOverwrite.Value = vbChecked)
   If IsNumeric(txtNull.Text) Then
      sngNull = CDbl(txtNull.Text)
   End If
   
   lHeader = -1
   lUnits = -1
   lFirstData = -1
   lCurLine = 0
   
   If IsNumeric(txtHeaderLine.Text) Then
      lHeader = CLng(txtHeaderLine.Text)
   End If
   If IsNumeric(txtUnitsLine.Text) Then
      lUnits = CLng(txtUnitsLine.Text)
   End If
   If IsNumeric(txtFirstData.Text) Then
      lFirstData = CLng(txtFirstData.Text)
   End If
   
   lblProcess.Caption = "Processing..."
   
   On Error GoTo err_handler
   
   
   Screen.MousePointer = vbHourglass
'   RWEB_Open
'
'   Set rs = New ADODB.Recordset
'   sSQL = "SELECT MAX(LagDepthMD) FROM tblMLGasData WHERE HoleID=" & SqlChar(HoleId)
'   rs.Open sSQL, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
'   Set rs.ActiveConnection = Nothing
'   RWEB_Close
'
'   sngMaxDepth = 0
'   If rs.State = adStateOpen Then
'      If Not rs.EOF Then
'         If Not IsNull(rs.Fields(0).Value) Then
'            sngMaxDepth = rs.Fields(0).Value
'         End If
'      End If
'   End If
'
'   sngMaxDepth = cu.getX("tblMLGasData", "LagDepthMD", sngMaxDepth)
   
   'Get column mappings
   For lVar = 1 To 8
      If dbgLASImport.Columns(2).CellValue(lVar) <> "" Then
         colMap(lVar) = dbgLASImport.Columns(2).CellValue(lVar)
      Else
         colMap(lVar) = -1
      End If
   Next
   
   sngMaxDepth = CDbl(txtLastDepth.Text)
   
   sDelimiter = " "
   If cboDelimiter.Text = "SPACE" Then
      sDelimiter = " "
   ElseIf cboDelimiter.Text = "TAB" Then
      sDelimiter = vbTab
   ElseIf cboDelimiter.Text = "COMMA" Then
      sDelimiter = ","
   Else

   End If
   
   If chkDropAll.Value = vbChecked Then
      RWEB_Open
      sSQL = "DELETE FROM tblMLGasData WHERE HoleID=" & SqlChar(g_HoleID)
      g_Conn.Execute sSQL
      RWEB_Close
   End If
   
   sngMaxDepthStored = 0
   Set rs = New ADODB.Recordset
   sSQL = "SELECT MAX(LagDepthMD) FROM tblMLGasData WHERE HoleID=" & SqlChar(g_HoleID)
   RWEB_Open
   'rs.Open sSQL, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
   rs.Open sSQL, g_Conn, adOpenDynamic, adLockOptimistic, adCmdText
   If rs.State = adStateOpen Then
      If Not rs.EOF Then
         If Not IsNull(rs.Fields(0).Value) Then
            sngMaxDepthStored = Format(cu.getX("tblMLGasData", "LagDepthMD", rs.Fields(0).Value), "0.000")
         End If
      End If
   End If
   RWEB_Close
   
   
   Set rs = New ADODB.Recordset
   sSQL = "SELECT * FROM tblMLGasData WHERE HoleID=" & SqlChar(g_HoleID) & " ORDER BY LagDepthMD "
   RWEB_Open
   'rs.Open sSQL, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
   rs.Open sSQL, g_Conn, adOpenDynamic, adLockOptimistic, adCmdText
   Set rs.ActiveConnection = Nothing
   RWEB_Close
   
   Set oFSO = New Scripting.FileSystemObject
   
   Set oTS = oFSO.OpenTextFile(sFileName, ForReading, False)
   
   
   lCurLine = 1
   
   'Skip Header
   Do While lCurLine < lHeader And Not (oTS.AtEndOfStream)
      sTxt = oTS.ReadLine
      lCurLine = lCurLine + 1
   Loop
   
   'Skip Units
   Do While lCurLine < lUnits And Not (oTS.AtEndOfStream)
      sTxt = oTS.ReadLine
      lCurLine = lCurLine + 1
   Loop
   
   'Find first data line
   Do While lCurLine < lFirstData And Not (oTS.AtEndOfStream)
      sTxt = oTS.ReadLine
      lCurLine = lCurLine + 1
   Loop


   Set colGasAdd = New CGases
'   Set colGasUpdate = New CGases

   Do While Not oTS.AtEndOfStream
      sTxt = oTS.ReadLine
      If sTxt = "" Then
         GoTo GetNextImportRecord
      End If
      
'      sColData = Split("" & sDelimiter & sTxt, sDelimiter)
      sBuf = sTxt

      ReDim sColData(0)

      lOfs = InStr(1, sBuf, sDelimiter)
      Do While lOfs > 0
         If lOfs > 0 Then
            sColBuf = Mid$(sBuf, 1, lOfs - 1)
            sBuf = Mid$(sBuf, lOfs + 1)
         Else
            sColBuf = sBuf
            sBuf = ""
         End If
         ReDim Preserve sColData(UBound(sColData) + 1)
         sColData(UBound(sColData)) = sColBuf
         lOfs = InStr(1, sBuf, sDelimiter)
      Loop

      If sBuf <> "" Then
         sColBuf = sBuf
         sBuf = ""
         ReDim Preserve sColData(UBound(sColData) + 1)
         sColData(UBound(sColData)) = sColBuf
      End If
   'Loop
      
      If UBound(sColData) <> UBound(sArrColumns) Then
         If MsgBox("The amount of column data found does not match the column headers.  This import record will be skipped" & vbCrLf & vbCrLf & "Do you want to continue the import process?", vbQuestion + vbYesNo, "File Import") = vbNo Then
            bUnload = True
            GoTo exit_sub
         End If
         GoTo GetNextImportRecord
      End If
      
      'sDepth = sColData(xLASImport.Value(0, 2))
      sDepth = 0
      'If IsNumeric(sColData(dbgLASImport.Columns(2).CellValue(dbgLASImport.RowBookmark(0)))) Then
      If IsNumeric(sColData(dbgLASImport.Columns(2).CellValue(0))) Then
         'sDepth = sColData(dbgLASImport.Columns(2).CellValue(dbgLASImport.RowBookmark(0)))
         sDepth = sColData(dbgLASImport.Columns(2).CellValue(0))
      End If
         
      lblProcess.Caption = "Fetching Depth " & sDepth
      DoEvents
      
      '
      If CDbl(sDepth) > sngMaxDepth Then
         With rs
            bAddIt = False
            bOverwriteIt = False
            bFound = False
            bCancelFind = False
            sngVal = 0
            
            If CDbl(sDepth) <= sngMaxDepthStored Then 'Check if bypass for overwrite
               '.Find "LagDepthMD=" & Format(cu.storeY("tblMLGasData", "LagDepthMD", CDbl(sDepth)), "0.000")
               
               .Find "LagDepthMD>=" & cu.storeY("tblMLGasData", "LagDepthMD", CDbl(sDepth))
               If .EOF = False Then
                  sngVal = Format(cu.getX("tblMLGasData", "LagDepthMD", rs.Fields("LagDepthMD").Value), "0.000")
                  'sngVal = CSng(sngVal)
                  'sngVal = CDbl(sngVal)
                  
                  If sngVal = CDbl(sDepth) Then
                     bFound = True
                  End If
               Else
                  sngVal = CDbl(sDepth) + 1
               End If
                  
               If Not bFound Then
                  If sDepth < sngVal Then
                     Do While Not .BOF And Not bFound And Not bCancelFind
                        .MovePrevious
                        If Not .BOF Then
                           sngVal = Format(cu.getX("tblMLGasData", "LagDepthMD", rs.Fields("LagDepthMD").Value), "0.000")
                           'sngVal = CSng(sngVal)
                           'sngVal = CDbl(sngVal)
                           If sngVal = CDbl(sDepth) Then
                              bFound = True
                           Else
                              If sngVal > CDbl(sDepth) Then
                                 bCancelFind = True
                              End If
                           End If
                        End If
                     Loop
                  Else
                     Do While Not .EOF And Not bFound And Not bCancelFind
                        .MoveNext
                        If Not .EOF Then
                           sngVal = Format(cu.getX("tblMLGasData", "LagDepthMD", rs.Fields("LagDepthMD").Value), "0.000")
                           'sngVal = CSng(sngVal)
                           'sngVal = CDbl(sngVal)
                           If sngVal = CDbl(sDepth) Then
                              bFound = True
                           Else
                              If sngVal < CDbl(sDepth) Then
                                 bCancelFind = True
                              End If
                           End If
                        End If
                     Loop
                  End If
               End If
            
               'If .EOF = True Or .BOF = True Then 'Doesn't exist
               If Not bFound Then 'Doesn't exist
                  bAddIt = True
                  'Set oGas = New CGas
               Else
                  If bOverwrite Then
                     bOverwriteIt = True
                     'Set oGas = New CGas
                  End If
               End If
            Else
               bAddIt = True
            End If   'If CDbl(sDepth) <= sngMaxDepthStored Then 'Check if bypass for overwrite
            

            If bOverwriteIt Or bAddIt Then
               Set oGas = New CGas
               With oGas
                  If bOverwriteIt Then
                     .GasID = rs.Fields("GDAuto").Value
                  End If
                  .LagDepthMD = CDbl(sDepth)

'                  For lVar = 1 To 8
'                     sngVal = sngNull
'
''                     'If dbgLASImport.Columns(2).CellValue(dbgLASImport.RowBookmark(LvAR)) <> "" Then
''                     If dbgLASImport.Columns(2).CellValue(lVar) <> "" Then
''                        'If IsNumeric(sColData(dbgLASImport.Columns(2).CellValue(dbgLASImport.RowBookmark(LvAR)))) Then
''                        If IsNumeric(sColData(dbgLASImport.Columns(2).CellValue(lVar))) Then
''                           'sngVal = CDbl(sColData(dbgLASImport.Columns(2).CellValue(dbgLASImport.RowBookmark(LvAR))))
''                           sngVal = CDbl(sColData(dbgLASImport.Columns(2).CellValue(lVar)))
''                        End If
''                     End If
'                     If colMap(lVar) <> -1 Then
'                        'If IsNumeric(sColData(dbgLASImport.Columns(2).CellValue(dbgLASImport.RowBookmark(LvAR)))) Then
'                        If IsNumeric(sColData(colMap(lVar))) Then
'                           'sngVal = CDbl(sColData(dbgLASImport.Columns(2).CellValue(dbgLASImport.RowBookmark(LvAR))))
'                           sngVal = CDbl(sColData(colMap(lVar)))
'                        End If
'                     End If
'                     Select Case lVar
'                        Case 1: .TotalGas = sngVal
'                        Case 2: .C1 = sngVal
'                        Case 3: .C2 = sngVal
'                        Case 4: .C3 = sngVal
'                        Case 5: .iC4 = sngVal
'                        Case 6: .nC4 = sngVal
'                        Case 7: .iC5 = sngVal
'                        Case 8: .nC5 = sngVal
'                     End Select
'                  Next
                     
                     'TotalGas
                     If colMap(1) <> -1 Then
                        If IsNumeric(sColData(colMap(1))) Then
                           .TotalGas = CDbl(sColData(colMap(1)))
                        Else
                           .TotalGas = sngNull
                        End If
                     Else
                        .TotalGas = sngNull
                     End If
                     
                     'C1
                     If colMap(2) <> -1 Then
                        If IsNumeric(sColData(colMap(2))) Then
                           .C1 = CDbl(sColData(colMap(2)))
                        Else
                           .C1 = sngNull
                        End If
                     Else
                        .C1 = sngNull
                     End If
                     
                     'C2
                     If colMap(3) <> -1 Then
                        If IsNumeric(sColData(colMap(3))) Then
                           .C2 = CDbl(sColData(colMap(3)))
                        Else
                           .C2 = sngNull
                        End If
                     Else
                        .C2 = sngNull
                     End If
                     
                     'C3
                     If colMap(4) <> -1 Then
                        If IsNumeric(sColData(colMap(4))) Then
                           .C3 = CDbl(sColData(colMap(4)))
                        Else
                           .C3 = sngNull
                        End If
                     Else
                        .C3 = sngNull
                     End If
                     
                     'iC4
                     If colMap(5) <> -1 Then
                        If IsNumeric(sColData(colMap(5))) Then
                           .iC4 = CDbl(sColData(colMap(5)))
                        Else
                           .iC4 = sngNull
                        End If
                     Else
                        .iC4 = sngNull
                     End If
                     
                     'nC4
                     If colMap(6) <> -1 Then
                        If IsNumeric(sColData(colMap(6))) Then
                           .nC4 = CDbl(sColData(colMap(6)))
                        Else
                           .nC4 = sngNull
                        End If
                     Else
                        .nC4 = sngNull
                     End If
                     
                     'iC5
                     If colMap(7) <> -1 Then
                        If IsNumeric(sColData(colMap(7))) Then
                           .iC5 = CDbl(sColData(colMap(7)))
                        Else
                           .iC5 = sngNull
                        End If
                     Else
                        .iC5 = sngNull
                     End If
                     
                     'nC5
                     If colMap(8) <> -1 Then
                        If IsNumeric(sColData(colMap(8))) Then
                           .nC5 = CDbl(sColData(colMap(8)))
                        Else
                           .nC5 = sngNull
                        End If
                     Else
                        .nC5 = sngNull
                     End If
                     
               End With
               
               colGasAdd.AddItem oGas
            End If
         End With
      End If
'      cnRweb.Execute sSQL
      'RWEB_Close
      
GetNextImportRecord:
   Loop
   
   lblProcess.Caption = "Processing Depth " & sDepth
   DoEvents
   
   
   RWEB_Close
   
   If colMap(1) <> -1 Then
      For Each oGas In colGasAdd
         With oGas
            If (.TotalGas <> sngNull) And (.TotalGas <> 0) Then
               lblProcess.Caption = "Processing Depth " & .LagDepthMD & " - Total Gas Conversion"
               DoEvents
               .TotalGas = cu.storeY("tblMLGasData", "TotalGas", .TotalGas)
            End If
         End With
      Next
   End If
   
   If colMap(2) <> -1 Then
      For Each oGas In colGasAdd
         With oGas
            If (.C1 <> sngNull) And (.C1 <> 0) Then
               lblProcess.Caption = "Processing Depth " & .LagDepthMD & " - C1 Conversion"
               DoEvents
               .C1 = cu.storeY("tblMLGasData", "C1", .C1)
            End If
         End With
      Next
   End If
   
   If colMap(3) <> -1 Then
      For Each oGas In colGasAdd
         With oGas
            If (.C2 <> sngNull) And (.C2 <> 0) Then
               lblProcess.Caption = "Processing Depth " & .LagDepthMD & " - C2 Conversion"
               DoEvents
               .C2 = cu.storeY("tblMLGasData", "C2", .C2)
            End If
         End With
      Next
   End If
   
   If colMap(4) <> -1 Then
      For Each oGas In colGasAdd
         With oGas
            If (.C3 <> sngNull) And (.C3 <> 0) Then
               lblProcess.Caption = "Processing Depth " & .LagDepthMD & " - C3 Conversion"
               DoEvents
               .C3 = cu.storeY("tblMLGasData", "C3", .C3)
            End If
         End With
      Next
   End If
   
   If colMap(5) <> -1 Then
      For Each oGas In colGasAdd
         With oGas
            If (.iC4 <> sngNull) And (.iC4 <> 0) Then
               lblProcess.Caption = "Processing Depth " & .LagDepthMD & " - iC4 Conversion"
               DoEvents
               .iC4 = cu.storeY("tblMLGasData", "iC4", .iC4)
            End If
         End With
      Next
   End If
   
   If colMap(6) <> -1 Then
      For Each oGas In colGasAdd
         With oGas
            If (.nC4 <> sngNull) And (.nC4 <> 0) Then
               lblProcess.Caption = "Processing Depth " & .LagDepthMD & " - nC4 Conversion"
               DoEvents
               .nC4 = cu.storeY("tblMLGasData", "nC4", .nC4)
            End If
         End With
      Next
   End If
   
   If colMap(7) <> -1 Then
      For Each oGas In colGasAdd
         With oGas
            If (.iC5 <> sngNull) And (.iC5 <> 0) Then
               lblProcess.Caption = "Processing Depth " & .LagDepthMD & " - iC5 Conversion"
               DoEvents
               .iC5 = cu.storeY("tblMLGasData", "iC5", .iC5)
            End If
         End With
      Next
   End If
   
   If colMap(8) <> -1 Then
      For Each oGas In colGasAdd
         With oGas
            If (.nC5 <> sngNull) And (.nC5 <> 0) Then
               lblProcess.Caption = "Processing Depth " & .LagDepthMD & " - nC5 Conversion"
               DoEvents
               .nC5 = cu.storeY("tblMLGasData", "nC5", .nC5)
            End If
         End With
      Next
   End If
   
   If colGasAdd.Count > 0 Or chkDropAll.Value = vbChecked Then
      bDataProcessed = True
   End If
   
   RWEB_Open
   Set rs.ActiveConnection = g_Conn
   For Each oGas In colGasAdd
      
      lblProcess.Caption = "Saving Depth " & oGas.LagDepthMD
      DoEvents
      
      If oGas.GasID = "" Then
         rs.AddNew
      Else
         'oGas.GasID = Replace(oGas.GasID, "{", "")
         'oGas.GasID = Replace(oGas.GasID, "}", "")
         
         'rs.Find "GDAuto=" & SqlChar(oGas.GasID)
         rs.Close
         sSQL = "SELECT * FROM tblMLGasData WHERE HoleID=" & SqlChar(g_HoleID) & " AND GDAuto=" & SqlChar(oGas.GasID)
         rs.Open sSQL, g_Conn, adOpenDynamic, adLockOptimistic, adCmdText
         
         If rs.BOF Or rs.EOF Then
            rs.Close
            sSQL = "SELECT * FROM tblMLGasData WHERE HoleID=" & SqlChar(g_HoleID)
            RWEB_Open
            'rs.Open sSQL, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
            rs.Open sSQL, g_Conn, adOpenDynamic, adLockOptimistic, adCmdText
            rs.Find "GDAuto=" & SqlChar(oGas.GasID)
            If rs.BOF Or rs.EOF Then
               GoTo TryNext
            End If
         End If
      End If
      
      If oGas.GasID = "" Then
         rs.Fields("HoleID").Value = g_HoleID
      
         'Final conversion
         oGas.LagDepthMD = cu.storeY("tblMLGasData", "LagDepthMD", oGas.LagDepthMD)
      
         rs.Fields("LagDepthMD").Value = oGas.LagDepthMD
      End If
      
   'End If
   
      If colMap(1) <> -1 Then
         If oGas.TotalGas <> sngNull Then
            rs.Fields("TotalGas").Value = oGas.TotalGas
         Else
            rs.Fields("TotalGas").Value = Null
         End If
      End If
      
      If colMap(2) <> -1 Then
         If oGas.C1 <> sngNull Then
            rs.Fields("C1").Value = oGas.C1
         Else
            rs.Fields("C1").Value = Null
         End If
      End If
      
      If colMap(3) <> -1 Then
         If oGas.C2 <> sngNull Then
            rs.Fields("C2").Value = oGas.C2
         Else
            rs.Fields("C2").Value = Null
         End If
      End If
      
      If colMap(4) <> -1 Then
         If oGas.C3 <> sngNull Then
            rs.Fields("C3").Value = oGas.C3
         Else
            rs.Fields("C3").Value = Null
         End If
      End If
      
      If colMap(5) <> -1 Then
         If oGas.iC4 <> sngNull Then
            rs.Fields("iC4").Value = oGas.iC4
         Else
            rs.Fields("iC4").Value = Null
         End If
      End If
      
      If colMap(6) <> -1 Then
         If oGas.nC4 <> sngNull Then
            rs.Fields("nC4").Value = oGas.nC4
         Else
            rs.Fields("nC4").Value = Null
         End If
      End If
      
      If colMap(7) <> -1 Then
         If oGas.iC5 <> sngNull Then
            rs.Fields("iC5").Value = oGas.iC5
         Else
            rs.Fields("iC5").Value = Null
         End If
      End If
      
      If colMap(8) <> -1 Then
         If oGas.nC5 <> sngNull Then
            rs.Fields("nC5").Value = oGas.nC5
         Else
            rs.Fields("nC5").Value = Null
         End If
      End If
      
      rs.Update
      'rs.UpdateBatch
TryNext:
   Next
   RWEB_Close
   
'   dtEnd = Now()
   
   MsgBox "Import completed", vbInformation
'MsgBox "Time: " & DateDiff("s", dtStart, dtEnd)

   bUnload = True
   
exit_sub:

   RWEB_Close
   
   ReleaseObject oGas
'   ReleaseObject colGasUpdate
   ReleaseObject colGasAdd
   
   ReleaseObject oTS
   ReleaseObject oFSO
   Screen.MousePointer = vbDefault
   Me.Enabled = True
   
   If bUnload Then
      Unload Me
   End If
   Exit Sub
   
err_handler:
   Me.Enabled = True
   LogError Err.Number, Err.Description, Me.Name & ".OKButton_Click()"
   Resume Next 'exit_sub
End Sub


Private Sub MakeReadOnly(ByVal bSelectReadOnly As Boolean) ', ByVal bPreviewReadOnly As Boolean)

   'dbgLASImportPreview.AllowColSelect = False
   If bSelectReadOnly Then
      dbgLASImport.MarqueeStyle = dbgNoMarquee
      dbgLASImport.HeadingStyle.ForeColor = vbGrayText
      dbgLASImport.Style.ForeColor = vbGrayText
      'dbgLASImport.Refresh
      dbgLASImport.Enabled = False
   Else
      dbgLASImport.MarqueeStyle = dbgHighlightRow
      dbgLASImport.HeadingStyle.ForeColor = vbButtonText
      dbgLASImport.Style.ForeColor = vbWindowText
      'dbgLASImport.Refresh
      dbgLASImport.Enabled = True
   End If
End Sub
