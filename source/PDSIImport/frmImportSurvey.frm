VERSION 5.00
Object = "{0D6234D1-DBA2-11D1-B5DF-0060976089D0}#6.0#0"; "todg6.ocx"
Object = "{00028CDA-0000-0000-0000-000000000046}#6.0#0"; "tdbg6.ocx"
Begin VB.Form frmImportSurvey 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Import Survey"
   ClientHeight    =   7170
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   10140
   Icon            =   "frmImportSurvey.frx":0000
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7170
   ScaleWidth      =   10140
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdAutoMatch 
      Caption         =   "Auto Match"
      Height          =   555
      Left            =   8070
      TabIndex        =   24
      Top             =   3780
      Width           =   1395
   End
   Begin VB.Frame Frame2 
      Caption         =   "Data Matching"
      Enabled         =   0   'False
      Height          =   3225
      Left            =   180
      TabIndex        =   21
      Top             =   3060
      Width           =   7725
      Begin TrueOleDBGrid60.TDBDropDown tdbddLASCurve 
         Height          =   2715
         Left            =   60
         OleObjectBlob   =   "frmImportSurvey.frx":000C
         TabIndex        =   23
         TabStop         =   0   'False
         Top             =   540
         Width           =   3945
      End
      Begin TrueOleDBGrid60.TDBGrid dbgLASImport 
         Height          =   2805
         Left            =   150
         OleObjectBlob   =   "frmImportSurvey.frx":3DC6
         TabIndex        =   22
         Top             =   270
         Width           =   7425
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Import Parameters"
      Height          =   2025
      Left            =   180
      TabIndex        =   3
      Top             =   870
      Width           =   7725
      Begin TrueDBGrid60.TDBGrid dbSurveyType 
         Height          =   315
         Left            =   2100
         OleObjectBlob   =   "frmImportSurvey.frx":96FB
         TabIndex        =   13
         Top             =   1620
         Width           =   1785
      End
      Begin VB.CheckBox chkDropAll 
         Alignment       =   1  'Right Justify
         Caption         =   "Delete Existing Data:"
         Height          =   345
         Left            =   3450
         TabIndex        =   18
         Top             =   960
         Width           =   2235
      End
      Begin VB.ComboBox cboDelimiter 
         Height          =   315
         Left            =   5490
         Style           =   2  'Dropdown List
         TabIndex        =   15
         Top             =   300
         Width           =   1755
      End
      Begin VB.TextBox txtHeaderLine 
         Height          =   315
         Left            =   2100
         TabIndex        =   5
         Top             =   300
         Width           =   945
      End
      Begin VB.TextBox txtUnitsLine 
         Height          =   315
         Left            =   2100
         TabIndex        =   7
         Top             =   630
         Width           =   945
      End
      Begin VB.TextBox txtFirstData 
         Height          =   315
         Left            =   2100
         TabIndex        =   9
         Top             =   960
         Width           =   945
      End
      Begin VB.TextBox txtNull 
         Height          =   315
         Left            =   5490
         TabIndex        =   17
         Top             =   630
         Width           =   945
      End
      Begin VB.CheckBox chkOverwrite 
         Alignment       =   1  'Right Justify
         Caption         =   "Overwrite Existing Data:"
         Height          =   345
         Left            =   3450
         TabIndex        =   19
         Top             =   1320
         Width           =   2235
      End
      Begin VB.TextBox txtLastDepth 
         Height          =   315
         Left            =   2100
         TabIndex        =   11
         Top             =   1290
         Width           =   945
      End
      Begin VB.Label Label7 
         Caption         =   "Survey Type"
         Height          =   255
         Left            =   150
         TabIndex        =   12
         Top             =   1680
         Width           =   1305
      End
      Begin VB.Label Label1 
         Caption         =   "Column Delimiter:"
         Height          =   195
         Left            =   3480
         TabIndex        =   14
         Top             =   330
         Width           =   1215
      End
      Begin VB.Label Label2 
         Caption         =   "Column Header Line"
         Height          =   345
         Left            =   150
         TabIndex        =   4
         Top             =   330
         Width           =   1575
      End
      Begin VB.Label Label3 
         Caption         =   "Units Line"
         Height          =   345
         Left            =   150
         TabIndex        =   6
         Top             =   660
         Width           =   1575
      End
      Begin VB.Label Label4 
         Caption         =   "First Data Line"
         Height          =   345
         Left            =   150
         TabIndex        =   8
         Top             =   990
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
         TabIndex        =   10
         Top             =   1350
         Width           =   1575
      End
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Get Import Columns"
      Enabled         =   0   'False
      Height          =   555
      Left            =   8070
      TabIndex        =   20
      Top             =   1470
      Width           =   1395
   End
   Begin VB.TextBox txtImportFile 
      Height          =   315
      Left            =   1080
      Locked          =   -1  'True
      TabIndex        =   1
      Top             =   420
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
      Left            =   9120
      TabIndex        =   2
      Top             =   420
      Width           =   345
   End
   Begin VB.CommandButton CancelButton 
      Caption         =   "Close"
      Height          =   375
      Left            =   8070
      TabIndex        =   26
      Top             =   6480
      Width           =   1395
   End
   Begin VB.CommandButton OKButton 
      Caption         =   "Import"
      Enabled         =   0   'False
      Height          =   375
      Left            =   6510
      TabIndex        =   25
      Top             =   6480
      Width           =   1395
   End
   Begin VB.PictureBox picProcessHolder 
      BackColor       =   &H00000000&
      ForeColor       =   &H0000FF00&
      Height          =   285
      Left            =   960
      ScaleHeight     =   225
      ScaleWidth      =   4695
      TabIndex        =   27
      TabStop         =   0   'False
      Top             =   6510
      Width           =   4755
      Begin VB.Label lblProcess 
         Caption         =   "Processing Depth"
         Height          =   195
         Left            =   30
         TabIndex        =   30
         Top             =   0
         Width           =   1320
      End
      Begin VB.Label lblProcessDepth 
         Caption         =   "999999999"
         Height          =   195
         Left            =   1350
         TabIndex        =   29
         Top             =   0
         Width           =   930
      End
      Begin VB.Label lblProcessSection 
         Caption         =   "- Mud Weight Out Conversion"
         Height          =   195
         Left            =   2280
         TabIndex        =   28
         Top             =   0
         Width           =   2340
      End
   End
   Begin VB.Label lblImport 
      Caption         =   "Import File:"
      Height          =   195
      Left            =   180
      TabIndex        =   0
      Top             =   480
      Width           =   1065
   End
End
Attribute VB_Name = "frmImportSurvey"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public bDataProcessed As Boolean
Public sSurveyID As String
Public sSurveyTypeID As String

Dim sFileName As String

Dim bOverwrite As Boolean
Dim lNumOverwrite As Long
Dim lNumAppended As Long

Private xSurveyType As XArrayDB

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

   For lVar = 0 To 13 ' '16 '7
            dbgLASImport.Bookmark = lVar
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
'
'   Command1.Enabled = False
'   MakeReadOnly True
'   OKButton.Enabled = False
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
         
         'Clean up the unit
         sColDesc = Replace(sColDesc, "(", "")
         sColDesc = Trim$(Replace(sColDesc, ")", ""))
         
         sArrUnits(UBound(sArrUnits)) = sColDesc
         lOfs = InStr(1, sBuf, sDelimiter)
      Loop
      
      If sBuf <> "" Then
         sColDesc = sBuf
         sBuf = ""
         ReDim Preserve sArrUnits(UBound(sArrUnits) + 1)
         
         'Clean up the unit
         sColDesc = Replace(sColDesc, "(", "")
         sColDesc = Trim$(Replace(sColDesc, ")", ""))
         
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
'      If nElements > 0 Then
'         dbgLASImport.Columns(2).Value = 1
'      End If
'      dbgLASImport_ComboSelect (2)
   
      OKButton.Enabled = True
      Frame2.Enabled = True
      MakeReadOnly False
   End If
   
   
exit_sub:

   ReleaseObject oTS
   ReleaseObject oFSO
   Screen.MousePointer = vbDefault
   Exit Sub
   
err_handler:
   'LogError Err.Number, Err.Description, Me.Name & ".Command1_Click()"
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
Dim oColumn As TrueDBGrid60.Column
Dim iArrCnt As Long
Dim lVar As Long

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
   
'   Set g_CU = New PDSIUOM.uom
'   cu.ConnectionString = g_Conn.ConnectionString
'   cu.Load g_CU.ConnectionString, g_UnitStr
   
   dbgLASImport.MarqueeStyle = dbgHighlightRow
   
   bOverwrite = False
   
   txtHeaderLine.Text = 1
   txtUnitsLine.Text = 2
   txtFirstData.Text = 3
   
   RWEB_Open
   Set rs = New ADODB.Recordset
   'sSQL = "SELECT MAX(MeasuredDepth) FROM tblSurveyData WHERE WellID='" & txtWellID.Text & "'"
   sSQL = "SELECT MAX(Survey_Depth) FROM Dir_Survey_Station WHERE Dir_Survey_ID=" & SqlChar(sSurveyID) 'txtWellID.Text & "'"
   rs.Open sSQL, g_Conn, adOpenStatic, adLockReadOnly, adCmdText
   Set rs.ActiveConnection = Nothing
   RWEB_Close

   sngMaxDepth = 0
   If rs.State = adStateOpen Then
      If Not rs.EOF Then
         If Not IsNull(rs.Fields(0).Value) Then
            sngMaxDepth = cu.getX("Dir_Survey_Station", "Survey_Depth", rs.Fields(0).Value)
         End If
      End If
   End If
   
   txtLastDepth.Text = Format(sngMaxDepth, "0.00")
   txtNull.Text = "-999.25"
   
   LoadSurveyTypeData
   
   Set xSurveyType = New XArrayDB
   xSurveyType.ReDim 0, 0, 0, 0
   xSurveyType(0, 0) = sSurveyTypeID 'IIf(IsNull(rs.Fields("Survey_Type_ID").Value), "", rs.Fields("Survey_Type_ID").Value)
   Set dbSurveyType.Array = xSurveyType
   dbSurveyType.ReBind
'   dbSurveyType_DataChanged = False
   
   With cboDelimiter
      .Clear
      .AddItem "SPACE"
      .AddItem "TAB"
      .AddItem "COMMA"
      .ListIndex = .NewIndex
   End With
   

   ReDim sColNames(14)
   ReDim sColDesc(UBound(sColNames))
   ReDim sColFieldNames(UBound(sColNames))
   ReDim sColUnits(UBound(sColNames))
   
   
   'Comments
   sColNames(1) = "Comments"
   sColFieldNames(1) = "Comments"
'   sColUnits(1) = ""
   'Depth
   sColNames(2) = "Measured Depth"
   sColFieldNames(2) = "Survey_Depth"
'   sColUnits(2) = "ft"
   'Inclination
   sColNames(3) = "Inclination"
   sColFieldNames(3) = "Inclination"
'   sColUnits(3) = "Deg"
   'Azimuth
   sColNames(4) = "Azimuth"
   sColFieldNames(4) = "Azimuth"
'   sColUnits(4) = "Deg"
   'TVDRT
   sColNames(5) = "TVDRT"
   sColFieldNames(5) = "TVDRT"
   'TVDSS
   sColNames(6) = "TVDSS"
   sColFieldNames(6) = "TVDSS"
'   sColUnits(5) = "ft"
   'Vertical Section
   sColNames(7) = "Vertical Section"
   sColFieldNames(7) = "Vert_Section"
'   sColUnits(6) = "ft"
   'NS
   sColNames(8) = "North/South"
   sColFieldNames(8) = "Local_Y"
'   sColUnits(7) = "ft"
   'EW
   sColNames(9) = "East/West"
   sColFieldNames(9) = "Local_X"
'   sColUnits(8) = "ft"
   'DLS
   sColNames(10) = "DLS"
   sColFieldNames(10) = "DLS"
'   sColUnits(9) = "deg/100ft"
   'Build Rate
   sColNames(11) = "Build Rate"
   sColFieldNames(11) = "Build_Rate"
'   sColUnits(10) = "deg/100ft"
   'Walk Rate
   sColNames(12) = "Walk Rate"
   sColFieldNames(12) = "Walk_Rate"
'   sColUnits(11) = "deg/100ft"
   'Northing
   sColNames(13) = "Northing" '(m)"
   sColFieldNames(13) = "UTM_Y"
'   sColUnits(12) = "m"
   'Easting
   sColNames(14) = "Easting" '(m)"
   sColFieldNames(14) = "UTM_X"
'   sColUnits(13) = "m"
   
   For lVar = 1 To UBound(sColFieldNames)
      On Error Resume Next
      sColUnits(lVar) = cu.Label("Dir_Survey_Station", sColFieldNames(lVar))
      On Error GoTo 0
      If lVar = 13 Or lVar = 14 Then
         sColUnits(lVar) = "m"
      End If
      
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
   
   ReleaseObject cu
   ReleaseObject rs
   ReleaseObject oColumn
   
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

Dim colSurvey As Collection 'CMuds
Dim oSurveyPoint As CSurveyPt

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
'Dim sSurveyID As String
Dim lSurveySeq As Long
Dim sTxtVal As String

'Dim dtStart As Date
'Dim dtEnd As Date

'   dtStart = Now()

   If dbSurveyType.Columns(0).Value <> "" Then ''CDbl(txtSurvey(15).Text)
      sSurveyTypeID = dbSurveyType.Columns(0).Value     ''CDbl(txtSurvey(15).Text)
   Else
      MsgBox "Survey Type must be selected", vbInformation, "Import Survey"
      dbSurveyType.SetFocus
      Exit Sub
   End If


   bUnload = False
   
   bSavedData = False
   lNumOverwrite = 0
   lNumAppended = 0
   
'   Set cu = New PDSIUOM.uom
'   cu.ConnectionString = cnRweb.ConnectionString
'   cu.Load cu.ConnectionString, Cur_DisplayUnit
   
   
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
   For lVar = 0 To 13 '6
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
   For lVar = 0 To 16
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
      sSQL = "DELETE FROM Dir_Survey_Station WHERE Dir_Survey_ID=" & SqlChar(sSurveyID)
      g_Conn.Execute sSQL
      RWEB_Close
   End If
   
   sngMaxDepthStored = 0
   Set rs = New ADODB.Recordset
   sSQL = "SELECT MAX(Survey_Depth) FROM Dir_Survey_Station WHERE Dir_Survey_ID=" & SqlChar(sSurveyID)
   RWEB_Open
   rs.Open sSQL, g_Conn, adOpenDynamic, adLockOptimistic, adCmdText
   If rs.State = adStateOpen Then
      If Not rs.EOF Then
         If Not IsNull(rs.Fields(0).Value) Then
            sngMaxDepthStored = Format(cu.getX("Dir_Survey_Station", "Survey_Depth", rs.Fields(0).Value), "0.000")
         End If
      End If
   End If
   RWEB_Close
   
   Set rs = New ADODB.Recordset
   sSQL = "SELECT * FROM Dir_Survey_Station " 'WHERE WellID=" & Form1.Combo1.Text & "'" & " ORDER BY MeasuredDepth"
   sSQL = sSQL & " WHERE Dir_Survey_ID=" & SqlChar(sSurveyID)
   sSQL = sSQL & " ORDER BY Survey_Depth "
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


   Set colSurvey = New Collection  'CMuds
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
         If MsgBox("The amount of column data found does not match the column headers.  This import record will be skipped" & vbCrLf & vbCrLf & "Do you want to continue the import process?", vbQuestion + vbYesNo, "File Import") = vbNo Then
            'bUnload = True
            GoTo NoMoreData
         End If
         GoTo GetNextImportRecord
      End If
      
      'sDepth = sColData(xLASImport.Value(0, 2))
      'sDepth = 0
      'If IsNumeric(sColData(dbgLASImport.Columns(2).CellValue(dbgLASImport.RowBookmark(0)))) Then
      If IsNumeric(sColData(dbgLASImport.Columns(2).CellValue(1) - 1)) Then
         'sDepth = sColData(dbgLASImport.Columns(2).CellValue(dbgLASImport.RowBookmark(0)))
         sDepth = sColData(dbgLASImport.Columns(2).CellValue(1) - 1)
      Else
         sDepth = 0
      End If
         
      'lblProcess.Caption = "Fetching Depth " & sDepth
      lblProcessDepth.Caption = sDepth
      DoEvents
      
      '
      If CDbl(sDepth) >= sngMaxDepth Then
         With rs
            bAddIt = False
            bOverwriteIt = False
            bFound = False
            bCancelFind = False
            sngVal = 0
            
            
            If CDbl(sDepth) <= sngMaxDepthStored Then
               .Find "Survey_Depth>=" & cu.storeY("Dir_Survey_Station", "Survey_Depth", CDbl(sDepth))
               If .EOF = False Then
                  sngVal = Format(cu.getX("Dir_Survey_Station", "Survey_Depth", rs.Fields("Survey_Depth").Value), "0.000")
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
                           sngVal = Format(cu.getX("Dir_Survey_Station", "Survey_Depth", rs.Fields("Survey_Depth").Value), "0.000")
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
                           sngVal = Format(cu.getX("Dir_Survey_Station", "Survey_Depth", rs.Fields("Survey_Depth").Value), "0.000")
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
               Set oSurveyPoint = New CSurveyPt
               
               With oSurveyPoint
                  If bOverwriteIt Then
                     .SurveyPointID = rs.Fields("Station_ID").Value
                     
                  End If
                  .MeasuredDepth = CDbl(sDepth)

                  For lVar = 0 To 13
                     sngVal = sngNull
                     sTxtVal = ""
'                     'If dbgLASImport.Columns(2).CellValue(dbgLASImport.RowBookmark(LvAR)) <> "" Then
'                     If dbgLASImport.Columns(2).CellValue(lVar) <> "" Then
'                        'If IsNumeric(sColData(dbgLASImport.Columns(2).CellValue(dbgLASImport.RowBookmark(LvAR)))) Then
'                        If IsNumeric(sColData(dbgLASImport.Columns(2).CellValue(lVar) - 1)) Then
'                           'sngVal = CDbl(sColData(dbgLASImport.Columns(2).CellValue(dbgLASImport.RowBookmark(LvAR))))
'                           sngVal = CDbl(sColData(dbgLASImport.Columns(2).CellValue(lVar) - 1))
'                        End If
'                     End If
                     
                     If colMap(lVar) <> -1 Then
                        If lVar <> 0 Then
                           If IsNumeric(sColData(colMap(lVar) - 1)) Then
                              sngVal = CDbl(sColData(colMap(lVar) - 1))
                           End If
                        Else
                           'If lVar = 0 Then
                              sTxtVal = sColData(colMap(lVar) - 1)
                           'End If
                        End If
                        
                     End If
                     
                     Select Case lVar
                        Case 1: .MeasuredDepth = sngVal
                        Case 2: .Inclination = sngVal
                        Case 3: .Azimuth = sngVal
                        Case 4: .TrueVerticalDepth = sngVal
                        Case 5: .TrueVerticalDepthSS = sngVal
                        Case 6: .VerticalSection = sngVal
                        Case 7: .NorthSouth = sngVal
                        Case 8: .EastWest = sngVal
                        Case 9: .DogLegSeverity = sngVal
                        Case 10: .BuildRate = sngVal
                        Case 11: .TurnRate = sngVal
                        Case 12: .Northing = sngVal
                        Case 13: .Easting = sngVal
                        Case 0: .Comments = sTxtVal
                     End Select
                  Next
               End With
               
               colSurvey.Add oSurveyPoint
            End If
         
         End With
      End If
   
GetNextImportRecord:
   Loop
   
NoMoreData:
   lblProcess.Caption = "Processing Depth" ' & sDepth
   lblProcessDepth.Caption = ""
   lblProcessSection.Caption = ""
   DoEvents
   
   
   RWEB_Close
   
   lblProcessDepth.Caption = ""
   lblProcessSection.Caption = "- Inclination Conversion"
   For Each oSurveyPoint In colSurvey
      With oSurveyPoint
         If (.Inclination <> sngNull) And (.Inclination <> 0) Then
            'lblProcess.Caption = "Processing Depth " & .DepthMD & " - ROP Conversion"
            lblProcessDepth.Caption = .MeasuredDepth
            DoEvents
            .Inclination = cu.storeY("Dir_Survey_Station", "Inclination", .Inclination)
         End If
      End With
   Next
   
   lblProcessDepth.Caption = ""
   lblProcessSection.Caption = "- Azimuth Conversion"
   For Each oSurveyPoint In colSurvey
      With oSurveyPoint
         If (.Azimuth <> sngNull) And (.Azimuth <> 0) Then
            lblProcessDepth.Caption = .MeasuredDepth
            DoEvents
            .Azimuth = cu.storeY("Dir_Survey_Station", "Azimuth", .Azimuth)
         End If
      End With
   Next
                        
   lblProcessDepth.Caption = ""
   lblProcessSection.Caption = "- TVD Conversion"
   For Each oSurveyPoint In colSurvey
      With oSurveyPoint
         If (.TrueVerticalDepth <> sngNull) And (.TrueVerticalDepth <> 0) Then
            lblProcessDepth.Caption = .MeasuredDepth
            DoEvents
            .TrueVerticalDepth = cu.storeY("Dir_Survey_Station", "TVDRT", .TrueVerticalDepth)
         End If
      End With
   Next
   
   lblProcessDepth.Caption = ""
   lblProcessSection.Caption = "- Vertical Section Conversion"
   For Each oSurveyPoint In colSurvey
      With oSurveyPoint
         If (.VerticalSection <> sngNull) And (.VerticalSection <> 0) Then
            lblProcessDepth.Caption = .MeasuredDepth
            DoEvents
            .VerticalSection = cu.storeY("Dir_Survey_Station", "Vert_Section", .VerticalSection)
         End If
      End With
   Next
   
   lblProcessDepth.Caption = ""
   lblProcessSection.Caption = "- NS Conversion"
   For Each oSurveyPoint In colSurvey
      With oSurveyPoint
         If (.NorthSouth <> sngNull) And (.NorthSouth <> 0) Then
            lblProcessDepth.Caption = .MeasuredDepth
            DoEvents
            .NorthSouth = cu.storeY("Dir_Survey_Station", "Local_Y", .NorthSouth)
         End If
      End With
   Next
   
   lblProcessDepth.Caption = ""
   lblProcessSection.Caption = "- EW Conversion"
   For Each oSurveyPoint In colSurvey
      With oSurveyPoint
         If (.EastWest <> sngNull) And (.EastWest <> 0) Then
            lblProcessDepth.Caption = .MeasuredDepth
            DoEvents
            .EastWest = cu.storeY("Dir_Survey_Station", "Local_X", .EastWest)
         End If
      End With
   Next
   
   lblProcessDepth.Caption = ""
   lblProcessSection.Caption = "- DLS Conversion"
   For Each oSurveyPoint In colSurvey
      With oSurveyPoint
         If (.DogLegSeverity <> sngNull) And (.DogLegSeverity <> 0) Then
            lblProcessDepth.Caption = .MeasuredDepth
            DoEvents
            .DogLegSeverity = cu.storeY("Dir_Survey_Station", "DLS", .DogLegSeverity)
         End If
      End With
   Next
   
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
   
   lblProcessDepth.Caption = ""
   lblProcessSection.Caption = "- BuildRate Conversion"
   For Each oSurveyPoint In colSurvey
      With oSurveyPoint
         If (.BuildRate <> sngNull) And (.BuildRate <> 0) Then
            lblProcessDepth.Caption = .MeasuredDepth
            DoEvents
            .BuildRate = cu.storeY("Dir_Survey_Station", "Build_Rate", .BuildRate)
         End If
      End With
   Next
   
   lblProcessDepth.Caption = ""
   lblProcessSection.Caption = "- WalkRate Conversion"
   For Each oSurveyPoint In colSurvey
      With oSurveyPoint
         If (.TurnRate <> sngNull) And (.TurnRate <> 0) Then
            lblProcessDepth.Caption = .MeasuredDepth
            DoEvents
            .TurnRate = cu.storeY("Dir_Survey_Station", "Walk_Rate", .TurnRate)
         End If
      End With
   Next
   
   lblProcessDepth.Caption = ""
   lblProcessSection.Caption = "- Northing Conversion"
   For Each oSurveyPoint In colSurvey
      With oSurveyPoint
         If (.Northing <> sngNull) And (.Northing <> 0) Then
            lblProcessDepth.Caption = .MeasuredDepth
            DoEvents
            '.FlowRate = cu.storeY("tblMLData", "FlowRate", .FlowRate)
         End If
      End With
   Next
   
   lblProcessDepth.Caption = ""
   lblProcessSection.Caption = "- Easting Conversion"
   For Each oSurveyPoint In colSurvey
      With oSurveyPoint
         If (.Easting <> sngNull) And (.Easting <> 0) Then
            lblProcessDepth.Caption = .MeasuredDepth
            DoEvents
            '.RotatingHrs = cu.storeY("tblMLData", "RotatingHrs", .RotatingHrs)
         End If
      End With
   Next
   
   
   If colSurvey.Count > 0 Or chkDropAll.Value = vbChecked Then
      bDataProcessed = True
   End If
   
   lblProcess.Caption = "Saving Depth" ' & oMud.DepthMD
   lblProcessDepth.Caption = ""
   lblProcessSection.Caption = ""

   RWEB_Open
   
   Set rs.ActiveConnection = g_Conn
   'rs.DataSource
   lSurveySeq = 0
   
   For Each oSurveyPoint In colSurvey
      
      'lblProcess.Caption = "Saving Depth " & oMud.DepthMD
      lblProcessDepth.Caption = oSurveyPoint.MeasuredDepth
      DoEvents
      
      If oSurveyPoint.SurveyPointID = "" Then
         rs.AddNew
         lSurveySeq = lSurveySeq + 1
      
         rs.Fields("Dir_Survey_ID").Value = sSurveyID
         rs.Fields("Station_Seq").Value = lSurveySeq
      Else
         
         'rs.Find "MLDAuto=" & SqlChar(oMud.MudID)
         rs.Close
         sSQL = "SELECT * FROM Dir_Survey_Station WHERE Station_ID=" & SqlChar(oSurveyPoint.SurveyPointID)
         rs.Open sSQL, g_Conn, adOpenDynamic, adLockOptimistic, adCmdText
         
         If rs.BOF Or rs.EOF Then
'            rs.Close
'            sSQL = "SELECT * FROM Dir_Survey_Station WHERE HoleID=" & SqlChar(HoleId)
'            RWEB_Open
'            'rs.Open sSQL, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
'            rs.Open sSQL, cnRweb, adOpenDynamic, adLockOptimistic, adCmdText
'            rs.Find "Station_ID=" & SqlChar(oSurveyPoint.SurveyPointID)
'            If rs.BOF Or rs.EOF Then
               GoTo TryNext
'            End If
         End If
      End If
      
         rs.Fields("Survey_Entry_Type").Value = "Imp"
         rs.Fields("Survey_Point_Type_ID").Value = "Nml"
      
      If oSurveyPoint.SurveyPointID = "" Then
         'Final conversion
         oSurveyPoint.MeasuredDepth = cu.storeY("Dir_Survey_Station", "Survey_Depth", oSurveyPoint.MeasuredDepth)
      
         rs.Fields("Survey_Depth").Value = oSurveyPoint.MeasuredDepth
      End If
      
      If oSurveyPoint.Inclination <> sngNull Then
         rs.Fields("Inclination").Value = oSurveyPoint.Inclination
      Else
         rs.Fields("Inclination").Value = Null
      End If
      If oSurveyPoint.Azimuth <> sngNull Then
         rs.Fields("Azimuth").Value = oSurveyPoint.Azimuth
      Else
         rs.Fields("Azimuth").Value = Null
      End If
      If oSurveyPoint.TrueVerticalDepth <> sngNull Then
         rs.Fields("TVDRT").Value = oSurveyPoint.TrueVerticalDepth
      Else
         rs.Fields("TVDRT").Value = Null
      End If
      If oSurveyPoint.TrueVerticalDepthSS <> sngNull Then
         rs.Fields("TVDSS").Value = oSurveyPoint.TrueVerticalDepthSS
      Else
         rs.Fields("TVDSS").Value = Null
      End If
      
      If oSurveyPoint.VerticalSection <> sngNull Then
         rs.Fields("Vert_Section").Value = oSurveyPoint.VerticalSection
      Else
         rs.Fields("Vert_Section").Value = Null
      End If
      If oSurveyPoint.NorthSouth <> sngNull Then
         rs.Fields("Local_Y").Value = oSurveyPoint.NorthSouth
      Else
         rs.Fields("Local_Y").Value = Null
      End If
      If oSurveyPoint.EastWest <> sngNull Then
         rs.Fields("Local_X").Value = oSurveyPoint.EastWest
      Else
         rs.Fields("Local_X").Value = Null
      End If
      If oSurveyPoint.DogLegSeverity <> sngNull Then
         rs.Fields("DLS").Value = oSurveyPoint.DogLegSeverity
      Else
         rs.Fields("DLS").Value = Null
      End If
      If oSurveyPoint.BuildRate <> sngNull Then
         rs.Fields("Build_Rate").Value = oSurveyPoint.BuildRate
      Else
         rs.Fields("Build_Rate").Value = Null
      End If
      If oSurveyPoint.TurnRate <> sngNull Then
         rs.Fields("Walk_Rate").Value = oSurveyPoint.TurnRate
      Else
         rs.Fields("Walk_Rate").Value = Null
      End If
      If oSurveyPoint.Northing <> sngNull Then
         rs.Fields("UTM_Y").Value = oSurveyPoint.Northing
      Else
         rs.Fields("UTM_Y").Value = Null
      End If
      If oSurveyPoint.Easting <> sngNull Then
         rs.Fields("UTM_X").Value = oSurveyPoint.Easting
      Else
         rs.Fields("UTM_X").Value = Null
      End If
      
      If oSurveyPoint.Comments <> CStr(sngNull) Then
         rs.Fields("Comments").Value = oSurveyPoint.Comments
      Else
         rs.Fields("Comments").Value = Null
      End If
      
      rs.Fields("Survey_Type_ID").Value = sSurveyTypeID
      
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
   
   ReleaseObject oSurveyPoint
   ReleaseObject colSurvey
   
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
   'LogError Err.Number, Err.Description, Me.Name & ".OKButton_Click()"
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


Public Sub InitForm()
   On Error GoTo err_handler

   Set xSurveyType = New XArrayDB
   xSurveyType.ReDim 0, 0, 0, 0
   xSurveyType(0, 0) = sSurveyTypeID
   Set dbSurveyType.Array = xSurveyType
   dbSurveyType.ReBind
'   dbSurveyType_DataChanged = False

exit_sub:
   RWEB_Close
   Exit Sub
    
err_handler:
    
   LogError Err.Number, Err.Description, Me.Name & ".InitForm()"
   Resume exit_sub

End Sub


Private Sub LoadSurveyTypeData()
Dim rs_SurveyTypes As ADODB.Recordset
Dim sSQL As String
Dim cItem As TrueDBGrid60.ValueItem
    
   On Error GoTo err_handler
   
   'Set up the header
   InitGridCombo dbSurveyType
   dbSurveyType.Columns(0).ValueItems.Clear
    
   sSQL = "SELECT Survey_Type_ID, Survey_Type_Desc " _
       & " FROM LU_Srvy_Types " _
       & " ORDER BY Survey_Type_Desc "
    
   Set rs_SurveyTypes = New ADODB.Recordset
   rs_SurveyTypes.CursorLocation = adUseClient
   RWEB_Open
   rs_SurveyTypes.Open sSQL, g_Conn, adOpenForwardOnly, adLockReadOnly, adCmdText
   Set rs_SurveyTypes.ActiveConnection = Nothing
   RWEB_Close
    
   Set cItem = New TrueDBGrid60.ValueItem
   If rs_SurveyTypes.RecordCount > 0 Then
      rs_SurveyTypes.MoveFirst
      While Not rs_SurveyTypes.EOF
         cItem.Value = rs_SurveyTypes.Fields("Survey_Type_ID").Value
         cItem.DisplayValue = rs_SurveyTypes("Survey_Type_Desc").Value
         dbSurveyType.Columns(0).ValueItems.Add cItem
         rs_SurveyTypes.MoveNext
      Wend
   End If

exit_sub:
   ReleaseObject rs_SurveyTypes
   RWEB_Close
   Exit Sub
    
err_handler:
    
   LogError Err.Number, Err.Description, Me.Name & ".LoadSurveyTypeData()"
   Resume exit_sub
  
End Sub


