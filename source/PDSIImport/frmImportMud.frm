VERSION 5.00
Object = "{0D6234D1-DBA2-11D1-B5DF-0060976089D0}#6.0#0"; "todg6.ocx"
Begin VB.Form frmImportMud 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Import Mud"
   ClientHeight    =   8400
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   9570
   Icon            =   "frmImportMud.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8400
   ScaleWidth      =   9570
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdAutoMatch 
      Caption         =   "Auto Match"
      Height          =   555
      Left            =   8010
      TabIndex        =   28
      Top             =   3270
      Width           =   1395
   End
   Begin VB.PictureBox picProcessHolder 
      BackColor       =   &H00000000&
      ForeColor       =   &H0000FF00&
      Height          =   285
      Left            =   900
      ScaleHeight     =   225
      ScaleWidth      =   4695
      TabIndex        =   24
      Top             =   7740
      Width           =   4755
      Begin VB.Label lblProcessSection 
         Caption         =   "- Mud Weight Out Conversion"
         Height          =   195
         Left            =   2280
         TabIndex        =   27
         Top             =   0
         Width           =   2340
      End
      Begin VB.Label lblProcessDepth 
         Caption         =   "999999999"
         Height          =   195
         Left            =   1350
         TabIndex        =   26
         Top             =   0
         Width           =   930
      End
      Begin VB.Label lblProcess 
         Caption         =   "Processing Depth"
         Height          =   195
         Left            =   30
         TabIndex        =   25
         Top             =   0
         Width           =   1320
      End
   End
   Begin VB.CommandButton OKButton 
      Caption         =   "Import"
      Enabled         =   0   'False
      Height          =   375
      Left            =   6450
      TabIndex        =   22
      Top             =   7710
      Width           =   1395
   End
   Begin VB.CommandButton CancelButton 
      Caption         =   "Close"
      Height          =   375
      Left            =   8010
      TabIndex        =   21
      Top             =   7710
      Width           =   1395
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
      TabIndex        =   20
      Top             =   120
      Width           =   345
   End
   Begin VB.TextBox txtImportFile 
      Height          =   315
      Left            =   1020
      Locked          =   -1  'True
      TabIndex        =   19
      Top             =   120
      Width           =   7935
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Get Import Columns"
      Enabled         =   0   'False
      Height          =   555
      Left            =   8010
      TabIndex        =   18
      Top             =   1170
      Width           =   1395
   End
   Begin VB.Frame Frame1 
      Caption         =   "Import Parameters"
      Height          =   1905
      Left            =   120
      TabIndex        =   3
      Top             =   570
      Width           =   7725
      Begin VB.TextBox txtLastDepth 
         Height          =   315
         Left            =   2100
         TabIndex        =   11
         Top             =   1380
         Width           =   945
      End
      Begin VB.CheckBox chkOverwrite 
         Alignment       =   1  'Right Justify
         Caption         =   "Overwrite Existing Data:"
         Height          =   405
         Left            =   3450
         TabIndex        =   10
         Top             =   1350
         Width           =   2235
      End
      Begin VB.TextBox txtNull 
         Height          =   315
         Left            =   5490
         TabIndex        =   9
         Top             =   660
         Width           =   945
      End
      Begin VB.TextBox txtFirstData 
         Height          =   315
         Left            =   2100
         TabIndex        =   8
         Top             =   1020
         Width           =   945
      End
      Begin VB.TextBox txtUnitsLine 
         Height          =   315
         Left            =   2100
         TabIndex        =   7
         Top             =   660
         Width           =   945
      End
      Begin VB.TextBox txtHeaderLine 
         Height          =   315
         Left            =   2100
         TabIndex        =   6
         Top             =   300
         Width           =   945
      End
      Begin VB.ComboBox cboDelimiter 
         Height          =   315
         Left            =   5490
         Style           =   2  'Dropdown List
         TabIndex        =   5
         Top             =   300
         Width           =   1755
      End
      Begin VB.CheckBox chkDropAll 
         Alignment       =   1  'Right Justify
         Caption         =   "Delete Existing Data:"
         Height          =   405
         Left            =   3450
         TabIndex        =   4
         Top             =   990
         Width           =   2235
      End
      Begin VB.Label Label6 
         Caption         =   "Last Depth Processed"
         Height          =   345
         Left            =   150
         TabIndex        =   17
         Top             =   1410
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
      Begin VB.Label Label4 
         Caption         =   "First Data Line"
         Height          =   345
         Left            =   150
         TabIndex        =   15
         Top             =   1020
         Width           =   1575
      End
      Begin VB.Label Label3 
         Caption         =   "Units Line"
         Height          =   345
         Left            =   150
         TabIndex        =   14
         Top             =   660
         Width           =   1575
      End
      Begin VB.Label Label2 
         Caption         =   "Column Header Line"
         Height          =   345
         Left            =   150
         TabIndex        =   13
         Top             =   300
         Width           =   1575
      End
      Begin VB.Label Label1 
         Caption         =   "Column Delimiter:"
         Height          =   195
         Left            =   3480
         TabIndex        =   12
         Top             =   300
         Width           =   1215
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Data Matching"
      Enabled         =   0   'False
      Height          =   5295
      Left            =   120
      TabIndex        =   0
      Top             =   2550
      Width           =   7725
      Begin TrueOleDBGrid60.TDBDropDown tdbddLASCurve 
         Height          =   2715
         Left            =   60
         OleObjectBlob   =   "frmImportMud.frx":000C
         TabIndex        =   1
         Top             =   540
         Width           =   3945
      End
      Begin TrueOleDBGrid60.TDBGrid dbgLASImport 
         Height          =   2805
         Left            =   150
         OleObjectBlob   =   "frmImportMud.frx":3DC6
         TabIndex        =   2
         Top             =   270
         Width           =   7425
      End
   End
   Begin VB.Label lblImport 
      Caption         =   "Import File:"
      Height          =   195
      Left            =   120
      TabIndex        =   23
      Top             =   180
      Width           =   1065
   End
End
Attribute VB_Name = "frmImportMud"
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

Private xLASImport As Variant 'XArrayDB
Private xLAS As Variant 'XArrayDB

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

   On Error GoTo err_handler
   
   Screen.MousePointer = vbHourglass

   For lVar = 1 To 16 '7
      For lValues = 0 To dbgLASImport.Columns(2).ValueItems.Count - 1
         If StrComp(dbgLASImport.Columns(0).CellValue(lVar), Trim$(dbgLASImport.Columns(2).ValueItems(lValues).DisplayValue), vbTextCompare) = 0 Then
            dbgLASImport.Bookmark = lVar
            lValue = dbgLASImport.Columns(2).ValueItems(lValues).Value
            dbgLASImport.Columns(2).Value = dbgLASImport.Columns(2).ValueItems(lValues).Value
            
            dbgLASImport.Columns(3).Value = xLAS(lValue - 1, 2)
            If StrComp(xLAS(lValue - 1, 2), sColUnits(dbgLASImport.Row + 1), vbTextCompare) = 0 Then
               dbgLASImport.Columns(4).Value = 1
            Else
               dbgLASImport.Columns(4).Value = 0
            End If
            
            Exit For
         End If
      Next
   Next

exit_sub:
   Screen.MousePointer = vbDefault
   Exit Sub
   
err_handler:
   Resume exit_sub
End Sub


Private Sub cmdGasFile_Click()
   
'   Command1.Enabled = False
'   MakeReadOnly True
'   OKButton.Enabled = False
'   cmdAutoMatch.Enabled = False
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
      'dbgLASImport.Columns(2).ValueItems.Validate = True
      dbgLASImport.Columns(2).ValueItems.Presentation = dbgComboBox
      
      
      Set cItems = New TrueOleDBGrid60.ValueItem
      For iLoop = 0 To xLAS.UpperBound(1)
        cItems.DisplayValue = xLAS(iLoop, 1)
        cItems.Value = xLAS(iLoop, 0)
        dbgLASImport.Columns(2).ValueItems.Add cItems
      Next
      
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
   LogError Err.Number, Err.Description, Me.Name & ".Command1_Click()"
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
      'If xLAS(lValue - 1, 2) = sColUnits(dbgLASImport.row + 1) Then
      If xLAS(lValue - 1, 2) = sColUnits(dbgLASImport.FirstRow + dbgLASImport.Row + 1) Then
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
'Dim ocol As TrueOleDBGrid60.Column

   bDataProcessed = False
   
   lblProcessDepth.Left = lblProcess.Left + lblProcess.Width
   lblProcessSection.Left = lblProcessDepth.Left + lblProcessDepth.Width
   
   lblProcess.Caption = ""
   lblProcessDepth.Caption = ""
   lblProcessSection.Caption = ""
   
   lblProcess.BackColor = picProcessHolder.BackColor
   lblProcess.ForeColor = picProcessHolder.ForeColor
   lblProcessDepth.BackColor = picProcessHolder.BackColor
   lblProcessDepth.ForeColor = picProcessHolder.ForeColor
   lblProcessSection.BackColor = picProcessHolder.BackColor
   lblProcessSection.ForeColor = picProcessHolder.ForeColor
   
   Set cu = New PDSIUOM.uom
   cu.ConnectionString = g_Conn.ConnectionString
   cu.Load cu.ConnectionString, g_UnitStr
   
   dbgLASImport.MarqueeStyle = dbgHighlightRow
   
   bOverwrite = False
   
   txtFirstData.Text = 3
   txtHeaderLine.Text = 1
   txtUnitsLine.Text = 2
   
   RWEB_Open
   Set rs = New ADODB.Recordset
   sSQL = "SELECT MAX(DepthMD) FROM tblMLData WHERE HoleID=" & SqlChar(g_HoleID)
   rs.Open sSQL, g_Conn, adOpenStatic, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   RWEB_Close
   
   sngMaxDepth = 0
   If rs.State = adStateOpen Then
      If Not rs.EOF Then
         If Not IsNull(rs.Fields(0).Value) Then
            sngMaxDepth = cu.getX("tblMLData", "DepthMD", rs.Fields(0).Value)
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
   

   ReDim sColNames(17)
   ReDim sColDesc(UBound(sColNames))
   ReDim sColFieldNames(UBound(sColNames))
   ReDim sColUnits(UBound(sColNames))
   
   
   'DepthMD
   sColNames(1) = "Depth"
   sColFieldNames(1) = "DepthMD"
   'ROP
   sColNames(2) = "ROP"
   sColFieldNames(2) = "ROP"
   'Torque
   sColNames(3) = "Torque"
   sColFieldNames(3) = "Torque"
   'WOB
   sColNames(4) = "WOB"
   sColFieldNames(4) = "WOB"
   'MWIn
   sColNames(5) = "MW In"
   sColFieldNames(5) = "MWIn"
   'MWOut
   sColNames(6) = "MW Out"
   sColFieldNames(6) = "MWOut"
   'TempIn
   sColNames(7) = "Temp In"
   sColFieldNames(7) = "TempIn"
   'TempOut
   sColNames(8) = "Temp Out"
   sColFieldNames(8) = "TempOut"
   'Dxc
   sColNames(9) = "Dxc"
   sColFieldNames(9) = "Dxc"
   'RPM
   sColNames(10) = "RPM"
   sColFieldNames(10) = "RPM"
   'SPP
   sColNames(11) = "SPP"
   sColFieldNames(11) = "SPP"
   'FlowRate
   sColNames(12) = "FlowRate"
   sColFieldNames(12) = "FlowRate"
   'RotatingHrs
   sColNames(13) = "RotatingHrs"
   sColFieldNames(13) = "RotatingHrs"
   'DrillHrs
   sColNames(14) = "DrillHrs"
   sColFieldNames(14) = "DrillHrs"
   'Bitm
   sColNames(15) = "Bitm"
   sColFieldNames(15) = "Bitm"
   'BitRevs
   sColNames(16) = "BitRevs"
   sColFieldNames(16) = "BitRevs"
   'PVT
   sColNames(17) = "PVT"
   sColFieldNames(17) = "PVT"
   
   For lVar = 1 To UBound(sColFieldNames)
      On Error Resume Next
      sColUnits(lVar) = cu.Label("tblMLData", sColFieldNames(lVar))
      On Error GoTo 0
      If sColUnits(lVar) <> "" And sColUnits(lVar) <> "unitless" Then
         sColDesc(lVar) = sColNames(lVar) & " (" & sColUnits(lVar) & ")"
      Else
         sColDesc(lVar) = sColNames(lVar)
      End If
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


Private Sub Form_Resize()
   CancelButton.Top = Me.ScaleHeight - CancelButton.Height - (Screen.TwipsPerPixelY * 9)
   OKButton.Top = CancelButton.Top
   picProcessHolder.Top = Me.ScaleHeight - picProcessHolder.Height - (Screen.TwipsPerPixelY * 11)
   
   Frame2.Height = OKButton.Top - Frame2.Top - (Screen.TwipsPerPixelY * 9)
   dbgLASImport.Height = Frame2.Height - dbgLASImport.Top - (Screen.TwipsPerPixelY * 10)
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

Dim colMud As CMuds
Dim oMud As CMud
Dim bAddIt As Boolean
Dim bOverwriteIt As Boolean
Dim lVar As Long
Dim nCols As Long
Dim sngVal As Double 'Single
Dim bFound As Boolean
Dim bCancelFind As Boolean
'Dim dt1 As Date, dt2 As Date, dt3 As Date

Dim sngMaxDepthStored As Double
Dim colMap() As Long
'Dim dtStart As Date
'Dim dtEnd As Date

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


'xLASImport.Value(irow,4)=1

   'Check for matched units
   For lVar = 0 To 16
      sImportUnit = "": sStoreUnit = ""
      'If dbgLASImport.Columns(2).CellValue(dbgLASImport.RowBookmark(LvAR)) <> "" Then
      If dbgLASImport.Columns(2).CellValue(lVar) <> "" Then
         If dbgLASImport.Columns(4).CellValue(lVar) <> -1 Then
            sImportUnit = dbgLASImport.Columns(3).CellValue(lVar)  'sArrUnits(dbgLASImport.Columns(2).CellValue(dbgLASImport.RowBookmark(0)))
            sStoreUnit = sColUnits(lVar + 1)
            
            If sImportUnit <> sStoreUnit And (sStoreUnit <> "" And sStoreUnit <> "unitless") Then
               MsgBox sColNames(lVar + 1) & " measure units mismatched.", vbExclamation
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
   
   'Get column mappings
   ReDim colMap(16)
   For lVar = 1 To 16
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
      sSQL = "DELETE FROM tblMLData WHERE HoleID=" & SqlChar(g_HoleID)
      g_Conn.Execute sSQL
      RWEB_Close
   End If
   
   sngMaxDepthStored = 0
   Set rs = New ADODB.Recordset
   sSQL = "SELECT MAX(DepthMD) FROM tblMLData WHERE HoleID=" & SqlChar(g_HoleID)
   RWEB_Open
   rs.Open sSQL, g_Conn, adOpenDynamic, adLockOptimistic, adCmdText
   If rs.State = adStateOpen Then
      If Not rs.EOF Then
         If Not IsNull(rs.Fields(0).Value) Then
            sngMaxDepthStored = Format(cu.getX("tblMLData", "DepthMD", rs.Fields(0).Value), "0.000")
         End If
      End If
   End If
   RWEB_Close
   
   Set rs = New ADODB.Recordset
   sSQL = "SELECT * FROM tblMLData WHERE HoleID=" & SqlChar(g_HoleID) & " ORDER BY DepthMD"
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


   Set colMud = New CMuds
'   Set colGasUpdate = New CGases

   lblProcess.Caption = "Fetching Depth"
   lblProcessDepth.Caption = ""
   lblProcessSection.Caption = ""
   DoEvents
   
   Do While Not oTS.AtEndOfStream
      sTxt = oTS.ReadLine
      sBuf = sTxt
      
      ReDim sColData(0)
      nCols = 0
      
      If sTxt = "" Then
         GoTo GetNextImportRecord
      End If
     
      'If nCols <> 0 Then
      '   dt1 = Now
         lOfs = InStr(1, sBuf, sDelimiter)
         Do While lOfs > 0
            If lOfs > 0 Then
               sColBuf = Mid$(sBuf, 1, lOfs - 1)
               sBuf = Mid$(sBuf, lOfs + 1)
            Else
               sColBuf = sBuf
               sBuf = ""
            End If
            
            ReDim Preserve sColData(nCols)
            sColData(nCols) = sColBuf
            lOfs = InStr(1, sBuf, sDelimiter)
            nCols = nCols + 1
         Loop
         
         If sBuf <> "" Then
            'sColBuf = sBuf
            'sBuf = ""
            ReDim Preserve sColData(nCols)
            sColData(nCols) = sBuf
            nCols = nCols + 1
         End If
      '   dt2 = Now
      'Else
      '   sColData = Split(sTxt, sDelimiter)
      '   nCols = UBound(sColData) + 1
      '   dt3 = Now
      'End If
     

   'Loop
      
      If nCols <> UBound(sArrColumns) Then
         'MsgBox "The amount of column data found does not match the column headers.  This import record will be skipped", vbExclamation
         If MsgBox("The amount of column data found does not match the column headers.  This import record will be skipped" & vbCrLf & vbCrLf & "Do you want to continue the import process?", vbQuestion + vbYesNo, "File Import") = vbNo Then
            bUnload = True
            GoTo exit_sub
         End If
         GoTo GetNextImportRecord
      End If
      
      'sDepth = sColData(xLASImport.Value(0, 2))
      'sDepth = 0
      'If IsNumeric(sColData(dbgLASImport.Columns(2).CellValue(dbgLASImport.RowBookmark(0)))) Then
      If IsNumeric(sColData(dbgLASImport.Columns(2).CellValue(0) - 1)) Then
         'sDepth = sColData(dbgLASImport.Columns(2).CellValue(dbgLASImport.RowBookmark(0)))
         sDepth = sColData(dbgLASImport.Columns(2).CellValue(0) - 1)
      Else
         sDepth = 0
      End If
         
      'lblProcess.Caption = "Fetching Depth " & sDepth
      lblProcessDepth.Caption = sDepth
      DoEvents
      
      '
      If CDbl(sDepth) > sngMaxDepth Then
         With rs
            bAddIt = False
            bOverwriteIt = False
            bFound = False
            bCancelFind = False
            sngVal = 0
            
            If CDbl(sDepth) <= sngMaxDepthStored Then
               .Find "DepthMD>=" & cu.storeY("tblMLData", "DepthMD", CDbl(sDepth))
               If .EOF = False Then
                  sngVal = Format(cu.getX("tblMLData", "DepthMD", rs.Fields("DepthMD").Value), "0.000")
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
                           sngVal = Format(cu.getX("tblMLData", "DepthMD", rs.Fields("DepthMD").Value), "0.000")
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
                           sngVal = Format(cu.getX("tblMLData", "DepthMD", rs.Fields("DepthMD").Value), "0.000")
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
               Else
                  If bOverwrite Then
                     bOverwriteIt = True
                  End If
               End If
            Else
               bAddIt = True
            End If
            
            If bOverwriteIt Or bAddIt Then
               Set oMud = New CMud
               
               With oMud
                  If bOverwriteIt Then
                     .MudID = rs.Fields("MLDAuto").Value
                  End If
                  .DepthMD = CDbl(sDepth)

                  For lVar = 1 To 16
                     sngVal = sngNull
                     
'                     'If dbgLASImport.Columns(2).CellValue(dbgLASImport.RowBookmark(LvAR)) <> "" Then
'                     If dbgLASImport.Columns(2).CellValue(lVar) <> "" Then
'                        'If IsNumeric(sColData(dbgLASImport.Columns(2).CellValue(dbgLASImport.RowBookmark(LvAR)))) Then
'                        If IsNumeric(sColData(dbgLASImport.Columns(2).CellValue(lVar) - 1)) Then
'                           'sngVal = CDbl(sColData(dbgLASImport.Columns(2).CellValue(dbgLASImport.RowBookmark(LvAR))))
'                           sngVal = CDbl(sColData(dbgLASImport.Columns(2).CellValue(lVar) - 1))
'                        End If
'                     End If
                     
                     If colMap(lVar) <> -1 Then
                        If IsNumeric(sColData(colMap(lVar) - 1)) Then
                           sngVal = CDbl(sColData(colMap(lVar) - 1))
                        End If
                     
                        Select Case lVar
                           Case 1: .ROP = sngVal
                           Case 2: .Torque = sngVal
                           Case 3: .WOB = sngVal
                           Case 4: .MudWeightIn = sngVal
                           Case 5: .MudWeightOut = sngVal
                           Case 6: .TempIn = sngVal
                           Case 7: .TempOut = sngVal
                           Case 8: .DXC = sngVal
                           Case 9: .RPM = sngVal
                           Case 10: .SPP = sngVal
                           Case 11: .FlowRate = sngVal
                           Case 12: .RotatingHrs = sngVal
                           Case 13: .DrillHrs = sngVal
                           Case 14: .Bitm = sngVal
                           Case 15: .BitRevs = sngVal
                           Case 16: .PVT = sngVal
                        End Select
                     End If
                  Next
               End With
               
               colMud.AddItem oMud
            End If
         
         End With
      End If
   
GetNextImportRecord:
   Loop
   
   lblProcess.Caption = "Processing Depth" ' & sDepth
   lblProcessDepth.Caption = ""
   lblProcessSection.Caption = ""
   DoEvents
   
   
   RWEB_Close
   
   'Conversions
   '============
   
   If colMap(1) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- ROP Conversion"
      For Each oMud In colMud
         With oMud
            If (.ROP <> sngNull) And (.ROP <> 0) Then
               'lblProcess.Caption = "Processing Depth " & .DepthMD & " - ROP Conversion"
               lblProcessDepth.Caption = .DepthMD
               DoEvents
               .ROP = cu.storeY("tblMLData", "ROP", .ROP)
            End If
         End With
      Next
   End If
   
   If colMap(2) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- Torque Conversion"
      For Each oMud In colMud
         With oMud
            If (.Torque <> sngNull) And (.Torque <> 0) Then
               lblProcessDepth.Caption = .DepthMD
               DoEvents
               .Torque = cu.storeY("tblMLData", "Torque", .Torque)
            End If
         End With
      Next
   End If
   
   If colMap(3) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- WOB Conversion"
      For Each oMud In colMud
         With oMud
            If (.WOB <> sngNull) And (.WOB <> 0) Then
               lblProcessDepth.Caption = .DepthMD
               DoEvents
               .WOB = cu.storeY("tblMLData", "WOB", .WOB)
            End If
         End With
      Next
   End If
   
   If colMap(4) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- Mud Weight In Conversion"
      For Each oMud In colMud
         With oMud
            If (.MudWeightIn <> sngNull) And (.MudWeightIn <> 0) Then
               lblProcessDepth.Caption = .DepthMD
               DoEvents
               .MudWeightIn = cu.storeY("tblMLData", "MWIn", .MudWeightIn)
            End If
         End With
      Next
   End If
   
   If colMap(5) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- Mud Weight Out Conversion"
      For Each oMud In colMud
         With oMud
            If (.MudWeightOut <> sngNull) And (.MudWeightOut <> 0) Then
               lblProcessDepth.Caption = .DepthMD
               DoEvents
               .MudWeightOut = cu.storeY("tblMLData", "MWOut", .MudWeightOut)
            End If
         End With
      Next
   End If
   
   If colMap(6) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- TempIn Conversion"
      For Each oMud In colMud
         With oMud
            If (.TempIn <> sngNull) And (.TempIn <> 0) Then
               lblProcessDepth.Caption = .DepthMD
               DoEvents
               .TempIn = cu.storeY("tblMLData", "TempIn", .TempIn)
            End If
         End With
      Next
   End If
   
   If colMap(7) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- TempOut Conversion"
      For Each oMud In colMud
         With oMud
            If (.TempOut <> sngNull) And (.TempOut <> 0) Then
               lblProcessDepth.Caption = .DepthMD
               DoEvents
               .TempOut = cu.storeY("tblMLData", "TempOut", .TempOut)
            End If
         End With
      Next
   End If
   
   'If colMap(8) <> -1 Then
      '.DXC = Unitless
      'For Each oMud In colMud
      '   With oMud
      '      If (.DXC <> sngNull) And (.DXC <> 0) Then
      '         lblProcess.Caption = "Processing Depth " & .DepthMD & " - DXC Conversion"
      '         DoEvents
      '         .DXC = cu.storeY("tblMLData", "DXC", .DXC)
      '      End If
      '   End With
      'Next
   'End If
   
   If colMap(9) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- RPM Conversion"
      For Each oMud In colMud
         With oMud
            If (.RPM <> sngNull) And (.RPM <> 0) Then
               lblProcessDepth.Caption = .DepthMD
               DoEvents
               .RPM = cu.storeY("tblMLData", "RPM", .RPM)
            End If
         End With
      Next
   End If
   
   If colMap(10) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- SPP Conversion"
      For Each oMud In colMud
         With oMud
            If (.SPP <> sngNull) And (.SPP <> 0) Then
               lblProcessDepth.Caption = .DepthMD
               DoEvents
               .SPP = cu.storeY("tblMLData", "SPP", .SPP)
            End If
         End With
      Next
   End If
   
   If colMap(11) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- FlowRate Conversion"
      For Each oMud In colMud
         With oMud
            If (.FlowRate <> sngNull) And (.FlowRate <> 0) Then
               lblProcessDepth.Caption = .DepthMD
               DoEvents
               .FlowRate = cu.storeY("tblMLData", "FlowRate", .FlowRate)
            End If
         End With
      Next
   End If
   
   If colMap(12) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- RotatingHrs Conversion"
      For Each oMud In colMud
         With oMud
            If (.RotatingHrs <> sngNull) And (.RotatingHrs <> 0) Then
               lblProcessDepth.Caption = .DepthMD
               DoEvents
               .RotatingHrs = cu.storeY("tblMLData", "RotatingHrs", .RotatingHrs)
            End If
         End With
      Next
   End If
   
   If colMap(13) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- DrillHrs Conversion"
      For Each oMud In colMud
         With oMud
            If (.DrillHrs <> sngNull) And (.DrillHrs <> 0) Then
               lblProcessDepth.Caption = .DepthMD
               DoEvents
               .DrillHrs = cu.storeY("tblMLData", "DrillHrs", .DrillHrs)
            End If
         End With
      Next
   End If
   
   If colMap(14) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- Bitm Conversion"
      For Each oMud In colMud
         With oMud
            If (.Bitm <> sngNull) And (.Bitm <> 0) Then
               lblProcessDepth.Caption = .DepthMD
               DoEvents
               .Bitm = cu.storeY("tblMLData", "Bitm", .Bitm)
            End If
         End With
      Next
   End If
   
   'If colMap(15) <> -1 Then
      '.BitRevs = Unitless
      'For Each oMud In colMud
      '   With oMud
      '      If (.BitRevs <> sngNull) And (.BitRevs <> 0) Then
      '         lblProcess.Caption = "Processing Depth " & .DepthMD & " - BitRevs Conversion"
      '         DoEvents
      '         .BitRevs = cu.storeY("tblMLData", "BitRevs", .BitRevs)
      '      End If
      '   End With
      'Next
   'End If
   
   If colMap(16) <> -1 Then
      lblProcessDepth.Caption = ""
      lblProcessSection.Caption = "- PVT Conversion"
      For Each oMud In colMud
         With oMud
            If (.PVT <> sngNull) And (.PVT <> 0) Then
               lblProcessDepth.Caption = .DepthMD
               DoEvents
               .PVT = cu.storeY("tblMLData", "PVT", .PVT)
            End If
         End With
      Next
   End If
   
   If colMud.Count > 0 Or chkDropAll.Value = vbChecked Then
      bDataProcessed = True
   End If
   
   lblProcess.Caption = "Saving Depth" ' & oMud.DepthMD
   lblProcessDepth.Caption = ""
   lblProcessSection.Caption = ""

   RWEB_Open
   Set rs.ActiveConnection = g_Conn
   For Each oMud In colMud
      
      'lblProcess.Caption = "Saving Depth " & oMud.DepthMD
      lblProcessDepth.Caption = oMud.DepthMD
      DoEvents
      
      If oMud.MudID = "" Then
         rs.AddNew
      Else
         
         'rs.Find "MLDAuto=" & SqlChar(oMud.MudID)
         rs.Close
         sSQL = "SELECT * FROM tblMLData WHERE HoleID=" & SqlChar(g_HoleID) & " AND MLDAuto=" & SqlChar(oMud.MudID)
         rs.Open sSQL, g_Conn, adOpenDynamic, adLockOptimistic, adCmdText
         
         If rs.BOF Or rs.EOF Then
            rs.Close
            sSQL = "SELECT * FROM tblMLData WHERE HoleID=" & SqlChar(g_HoleID)
            RWEB_Open
            'rs.Open sSQL, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
            rs.Open sSQL, g_Conn, adOpenDynamic, adLockOptimistic, adCmdText
            rs.Find "MLDAuto=" & SqlChar(oMud.MudID)
            If rs.BOF Or rs.EOF Then
               GoTo TryNext
            End If
         End If
      End If
      
      If oMud.MudID = "" Then
         rs.Fields("HoleID").Value = g_HoleID
      
         'Final conversion
         oMud.DepthMD = cu.storeY("tblMLData", "DepthMD", oMud.DepthMD)
      
         rs.Fields("DepthMD").Value = oMud.DepthMD
      End If
      
   
      If colMap(1) <> -1 Then
         If oMud.ROP <> sngNull Then
            rs.Fields("ROP").Value = oMud.ROP
         Else
            rs.Fields("ROP").Value = Null
         End If
      End If
   
      If colMap(2) <> -1 Then
         If oMud.Torque <> sngNull Then
            rs.Fields("Torque").Value = oMud.Torque
         Else
            rs.Fields("Torque").Value = Null
         End If
      End If
   
      If colMap(3) <> -1 Then
         If oMud.WOB <> sngNull Then
            rs.Fields("WOB").Value = oMud.WOB
         Else
            rs.Fields("WOB").Value = Null
         End If
      End If
   
      If colMap(4) <> -1 Then
         If oMud.MudWeightIn <> sngNull Then
            rs.Fields("MWIn").Value = oMud.MudWeightIn
         Else
            rs.Fields("MWIn").Value = Null
         End If
      End If
   
      If colMap(5) <> -1 Then
         If oMud.MudWeightOut <> sngNull Then
            rs.Fields("MWOut").Value = oMud.MudWeightOut
         Else
            rs.Fields("MWOut").Value = Null
         End If
      End If
   
      If colMap(6) <> -1 Then
         If oMud.TempIn <> sngNull Then
            rs.Fields("TempIn").Value = oMud.TempIn
         Else
            rs.Fields("TempIn").Value = Null
         End If
      End If
   
      If colMap(7) <> -1 Then
         If oMud.TempOut <> sngNull Then
            rs.Fields("TempOut").Value = oMud.TempOut
         Else
            rs.Fields("TempOut").Value = Null
         End If
      End If
   
      If colMap(8) <> -1 Then
         If oMud.DXC <> sngNull Then
            rs.Fields("DXC").Value = oMud.DXC
         Else
            rs.Fields("DXC").Value = Null
         End If
      End If
   
      If colMap(9) <> -1 Then
         If oMud.RPM <> sngNull Then
            rs.Fields("RPM").Value = oMud.RPM
         Else
            rs.Fields("RPM").Value = Null
         End If
      End If
   
      If colMap(10) <> -1 Then
         If oMud.SPP <> sngNull Then
            rs.Fields("SPP").Value = oMud.SPP
         Else
            rs.Fields("SPP").Value = Null
         End If
      End If
   
      If colMap(11) <> -1 Then
         If oMud.FlowRate <> sngNull Then
            rs.Fields("FlowRate").Value = oMud.FlowRate
         Else
            rs.Fields("FlowRate").Value = Null
         End If
      End If
   
      If colMap(12) <> -1 Then
         If oMud.RotatingHrs <> sngNull Then
            rs.Fields("RotatingHrs").Value = oMud.RotatingHrs
         Else
            rs.Fields("RotatingHrs").Value = Null
         End If
      End If
   
      If colMap(13) <> -1 Then
         If oMud.DrillHrs <> sngNull Then
            rs.Fields("DrillHrs").Value = oMud.DrillHrs
         Else
            rs.Fields("DrillHrs").Value = Null
         End If
      End If
   
      If colMap(14) <> -1 Then
         If oMud.Bitm <> sngNull Then
            rs.Fields("Bitm").Value = oMud.Bitm
         Else
            rs.Fields("Bitm").Value = Null
         End If
      End If
   
      If colMap(15) <> -1 Then
         If oMud.BitRevs <> sngNull Then
            rs.Fields("BitRevs").Value = oMud.BitRevs
         Else
            rs.Fields("BitRevs").Value = Null
         End If
      End If
   
      If colMap(16) <> -1 Then
         If oMud.PVT <> sngNull Then
            rs.Fields("PVT").Value = oMud.PVT
         Else
            rs.Fields("PVT").Value = Null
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
   
   ReleaseObject oMud
   ReleaseObject colMud
   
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

